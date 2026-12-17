# ==================== TRO监控 - 四列紧凑版（带扫描搜索） ==================== 
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8 
$OutputEncoding = [System.Text.Encoding]::UTF8 
chcp 65001 > $null 

Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.Windows.Forms;
using System.Net;
using System.Text;
using System.Data.Odbc;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Linq;

namespace ScannerMonitor {
    public class QueryResult {
        public string TRO_NO { get; set; }
        public string L46ADR { get; set; }
        public string UNAME { get; set; }
        public string L48BOXID { get; set; }
        public string ECARRNO { get; set; }
        public string SHORTR08 { get; set; }
        public string STATO40 { get; set; }
        
        // 新增属性用于排序
        public int STATO40_INT {
            get {
                int val;
                int.TryParse(STATO40, out val);
                return val;
            }
        }
    }

    public static class Program {
        public static List<QueryResult> LastQueryResults = new List<QueryResult>();
        public static DateTime LastQueryTime = DateTime.MinValue;
        public static string SearchKey = "";

        private static readonly string OdbcConnStr = "DSN=AST085;UID=KAZHA4;PWD=REDACTED;";
        private static readonly string SqlBase = @"
            SELECT DISTINCT 
                TD.TRO_NO, TD.L46ADR, TD.UNAME, TD.L48BOXID, 
                TRIM(TD.ECARRNO) AS ECARRNO, TD.SHORTR08, O40.STATO40 
            FROM KAZHA4.TRO_DATA TD 
            LEFT JOIN AST085.ASTRO_VIEW_CNT_O40X O40 ON TD.ECARRNO = O40.ECARRNO 
            WHERE TD.ECARRNO IS NOT NULL ";

        private static string BuildSql() {
            string sql = SqlBase;
            if (!string.IsNullOrWhiteSpace(SearchKey)) {
                string s = SearchKey.Trim();
                if (s.Length == 3) {
                    sql += " AND TD.TRO_NO = '" + s.Replace("'", "''") + "'";
                } else if (s.Length > 3 && s.Length < 18) {
                    sql += " AND TD.SHORTR08 = '" + s.Replace("'", "''") + "'";
                }
            }
            sql += " ORDER BY O40.STATO40";
            return sql;
        }

        public static void Main() {
            Console.Title = "TRO监控 - 四列二维码版";
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("╔════════════════════════════════════════════╗");
            Console.WriteLine("║        TRO监控 - 紧凑四列二维码版        ║");
            Console.WriteLine("║     每分钟自动查询 ECARRNO不为空数据      ║");
            Console.WriteLine("║       支持扫描枪搜索车号/行程号           ║");
            Console.WriteLine("╚════════════════════════════════════════════╝");
            Console.ResetColor();
            Console.WriteLine();

            Thread serverThread = new Thread(StartWebServer);
            serverThread.IsBackground = true;
            serverThread.Start();

            QueryDatabase();

            Thread queryThread = new Thread(QueryLoop);
            queryThread.IsBackground = true;
            queryThread.Start();

            try {
                Process.Start(new ProcessStartInfo("http://localhost:8082") { UseShellExecute = true });
            } catch { }

            Console.WriteLine("✅ 服务已启动 → http://localhost:8082");
            Console.WriteLine("   按 Ctrl+C 退出程序...");
            while (true) {
                Thread.Sleep(1000);
            }
        }

        private static void QueryLoop() {
            while (true) {
                Thread.Sleep(60000);
                QueryDatabase();
            }
        }

        public static void QueryDatabase() {
            var results = new List<QueryResult>();
            try {
                using (OdbcConnection conn = new OdbcConnection(OdbcConnStr)) {
                    conn.Open();
                    string sql = BuildSql();
                    using (OdbcCommand cmd = new OdbcCommand(sql, conn)) {
                        using (OdbcDataReader reader = cmd.ExecuteReader()) {
                            while (reader.Read()) {
                                QueryResult qr = new QueryResult();
                                qr.TRO_NO = reader["TRO_NO"] != DBNull.Value ? reader["TRO_NO"].ToString() : "";
                                qr.L46ADR = reader["L46ADR"] != DBNull.Value ? reader["L46ADR"].ToString() : "";
                                qr.UNAME = reader["UNAME"] != DBNull.Value ? reader["UNAME"].ToString() : "";
                                qr.L48BOXID = reader["L48BOXID"] != DBNull.Value ? reader["L48BOXID"].ToString() : "";
                                qr.ECARRNO = reader["ECARRNO"] != DBNull.Value ? reader["ECARRNO"].ToString() : "";
                                qr.SHORTR08 = reader["SHORTR08"] != DBNull.Value ? reader["SHORTR08"].ToString() : "";
                                qr.STATO40 = reader["STATO40"] != DBNull.Value ? reader["STATO40"].ToString() : "";
                                results.Add(qr);
                            }
                        }
                    }
                }

                var sortedResults = results
                    .OrderBy(r => r.STATO40_INT)
                    .ToList();

                LastQueryResults.Clear();
                LastQueryResults.AddRange(sortedResults);
                LastQueryTime = DateTime.Now;

                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("[{0}] ✅ 查询成功：{1} 条 | 搜索：{2}", 
                    DateTime.Now.ToString("HH:mm:ss"), sortedResults.Count, 
                    string.IsNullOrWhiteSpace(SearchKey) ? "无" : SearchKey);
                Console.ResetColor();
            } catch (Exception ex) {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine("[{0}] ❌ 查询失败：{1}", DateTime.Now.ToString("HH:mm:ss"), ex.Message);
                Console.ResetColor();
            }
        }

        private static void StartWebServer() {
            try {
                HttpListener listener = new HttpListener();
                listener.Prefixes.Add("http://localhost:8082/");
                listener.Start();
                while (true) {
                    HttpListenerContext ctx = listener.GetContext();
                    HttpListenerRequest req = ctx.Request;
                    HttpListenerResponse resp = ctx.Response;

                    if (req.Url.AbsolutePath == "/search") {
                        SearchKey = req.QueryString["q"] ?? "";
                        QueryDatabase();
                        byte[] ok = Encoding.UTF8.GetBytes("ok");
                        resp.ContentLength64 = ok.Length;
                        resp.OutputStream.Write(ok, 0, ok.Length);
                        resp.Close();
                        continue;
                    }

                    string html = BuildHtml();
                    byte[] buffer = Encoding.UTF8.GetBytes(html);
                    resp.ContentType = "text/html; charset=utf-8";
                    resp.ContentLength64 = buffer.Length;
                    resp.OutputStream.Write(buffer, 0, buffer.Length);
                    resp.Close();
                }
            } catch { }
        }

private static string BuildHtml() {
    StringBuilder sb = new StringBuilder();

    // 动态获取第一条记录的 UNAME 作为拣货人显示
    string uname = LastQueryResults.Count > 0 ? (LastQueryResults[0].UNAME ?? "") : "";
    string titleText = "🚀 包裹清单 - 拣货人：" + WebUtility.HtmlEncode(uname);

    sb.Append(@"<!DOCTYPE html>
<html>
<head>
<meta charset='UTF-8'>
<title>TRO监控</title>
<style>
body{margin:0;padding:10px;background:#f0f2f5;font-family:Microsoft YaHei;}
.container{max-width:1300px;margin:0 auto;}
.header{
    display:flex;
    align-items:center;
    justify-content:space-between;
    padding:12px 20px;
    background:white;
    border-radius:8px;
    box-shadow:0 2px 8px rgba(0,0,0,0.1);
    margin-bottom:20px;
}
.header h1{margin:0;font-size:22px;color:#1976d2;}
.search-area{display:flex;align-items:center;gap:8px;}
.search-area label{font-size:14px;color:#333;}
.search-area input{
    padding:6px 10px;
    font-size:14px;
    border:1px solid #ddd;
    border-radius:4px;
    width:220px;
}
.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:18px;justify-items:center;}
.item{
    background:white;
    padding:12px;
    border-radius:12px;
    width:260px;
    text-align:center;
    display:flex;
    flex-direction:column;
    align-items:center;
    box-shadow:0 4px 12px rgba(0,0,0,0.1);
}
.qr-wrapper {
    padding: 8px;
    border-radius: 8px;
    margin-bottom: 8px;
}
.qr-container{
    width:200px;
    height:200px;
    display:flex;
    justify-content:center;
    align-items:center;
}
.ecarrno-last8 {
    font-size: 18px;
    font-weight: bold;
    color: #000000;
    margin: 6px 0 8px 0;
    letter-spacing: 1px;
}
.boxid{font-size:20px;margin-top:6px;font-weight:bold;}
.gray-text{color:#999;}
</style>
<script src='https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js'></script>
</head>
<body>
<div class='container'>
<div class='header'>
    <h1>" + titleText + @"</h1>
    <div class='search-area'>
        <label>请输入车号或行程号：</label>
        <input type='text' id='search' placeholder='扫描枪直接输入'>
    </div>
    <div>最后更新：" + LastQueryTime.ToString("yyyy-MM-dd HH:mm:ss") + @"</div>
</div>");

    if (LastQueryResults.Count == 0) {
        sb.Append("<p style='text-align:center;padding:40px;color:#666;font-size:16px;'>暂无符合条件记录</p>");
    } else {
        sb.Append("<div class='grid'>");
        
        var positionMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            {"A", 0},  {"E", 1},  {"I", 2},  {"M", 3},
            {"B", 4},  {"F", 5},  {"J", 6},  {"N", 7},
            {"C", 8},  {"G", 9},  {"K",10},  {"O",11},
            {"D",12},  {"H",13},  {"L",14},  {"P",15}
        };

        var gridItems = new QueryResult[16];

        foreach (var r in LastQueryResults) {
            string box = (r.L48BOXID ?? "").Trim().ToUpper();
            if (positionMap.ContainsKey(box)) {
                int pos = positionMap[box];
                gridItems[pos] = r;
            }
        }

        for (int i = 0; i < 16; i++) {
            var r = gridItems[i];
            if (r == null) {
                sb.Append(@"
                <div class='item' style='visibility:hidden; box-shadow:none;'>
                    <div style='width:260px;height:280px;'></div>
                </div>");
                continue;
            }

            string ec = r.ECARRNO ?? "";
            string box = r.L48BOXID ?? "无箱号";
            string id = "qr_" + ec.Replace("=", "").Replace("&", "").Replace("'", "");
            
            int stato40 = 0;
            bool isNumber = int.TryParse(r.STATO40, out stato40);
            string borderColor = (isNumber && stato40 > 65) ? "#28a745" : "#dc3545";
            string statusText = "";
            string statusClass = "";
            
            if (isNumber) {
                switch (stato40) {
                    case 70: statusText = "已包装"; statusClass = "gray-text"; break;
                    case 85: statusText = "已装载"; statusClass = "gray-text"; break;
                    case 90: statusText = "已交接"; statusClass = "gray-text"; break;
                }
            }

            // ECARRNO 最后8位
            string ecLast8 = !string.IsNullOrEmpty(ec) && ec.Length >= 8 
                ? ec.Substring(ec.Length - 8) 
                : ec;

            string boxLine = string.Format("<div class='boxid {0}'>{1} {2}</div>", 
                statusClass, WebUtility.HtmlEncode(box), statusText);

            // 修改后的二维码容器（去掉内联script）
            sb.AppendFormat(@"
            <div class='item'>
                {0}
                <div class='ecarrno-last8'>{1}</div>
                <div class='qr-wrapper' style='border: 6px solid {2};'>
                    <div class='qr-container' id='{3}' data-ecarrno='{4}'></div>
                </div>
            </div>", 
                boxLine, 
                WebUtility.HtmlEncode(ecLast8),
                borderColor,
                id, 
                WebUtility.HtmlEncode(ec.Replace("'", "\\'")));
        }
        sb.Append("</div>");
    }

    // 页面底部统一脚本
    sb.Append(@"
</div>
<script>
    let inp = document.getElementById('search');
    inp.addEventListener('input', function(){
        let v = this.value.trim();
        if(v.length > 0) {
            fetch('/search?q='+encodeURIComponent(v)).then(()=> {
                setTimeout(()=>location.reload(), 300);
            });
        }
    });

    setTimeout(()=>inp.focus(), 300);

    // 统一生成所有二维码（解决空白和串号问题）
    function generateAllQRCodes() {
        document.querySelectorAll('.qr-container').forEach(function(div) {
            const ecarrno = div.getAttribute('data-ecarrno');
            if (ecarrno && ecarrno.trim() !== '') {
                div.innerHTML = ''; // 清空防止重复生成
                new QRCode(div, {
                    text: ecarrno,
                    width: 200,
                    height: 200,
                    correctLevel: QRCode.CorrectLevel.H
                });
            }
        });
    }

    // 页面加载完成后生成二维码
    window.addEventListener('load', function() {
        setTimeout(generateAllQRCodes, 80);   // 轻微延迟，更稳定
    });

    // 每分钟自动刷新
    setInterval(()=>location.reload(), 60000);
</script>
</body>
</html>");

    return sb.ToString();
}
    }
}
'@ -ReferencedAssemblies "System.Windows.Forms", "System.Net", "System.Data", "System.Core"

[ScannerMonitor.Program]::Main()
