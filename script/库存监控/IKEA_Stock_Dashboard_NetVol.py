# -*- coding: utf-8 -*-
"""IKEA Warehouse NetVol Dashboard v5.
Run with Python 3.9+. Oracle driver installs automatically if absent.
Uses a loopback-only HTTP server for real database refresh (not a static HTML reload).
Credentials: hardcoded USER / PASSWORD reused from the original supplied script.
WARNING: this file contains a plaintext database password; restrict access and do not share publicly.
Optional: IKEA_DB_HOST, IKEA_DB_SERVICE, IKEA_DB_PORT, ORACLE_CLIENT_LIB_DIR.
Refresh success is atomic; query failure retains the previous browser snapshot.
Keep this Python process running; press Ctrl+C to stop.
"""
import sys, os, subprocess, importlib, json, datetime, webbrowser, traceback, socket, math
import threading, secrets, time, getpass, io, zipfile
from xml.sax.saxutils import escape as xml_escape
from pathlib import Path
from decimal import Decimal
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
HOST = os.environ.get('IKEA_DB_HOST', 'dscn085-lx2310.ikea.com')
SERVICE = os.environ.get('IKEA_DB_SERVICE', 'acd085db.ikea.com')
PORT = int(os.environ.get('IKEA_DB_PORT', '1521'))
# Database credentials (plaintext; keep this script private).
USER = 'SHABO1'
PASSWORD = 'REDACTED'
STATE = []
DRIVER = None
MODE_LOCK = threading.Lock()
QUERY_LOCK = threading.Lock()
TOKEN = secrets.token_urlsafe(32)

SQL_VOL = 'WITH pal_info AS\n(\n\tSELECT  a.shortl62\n\t       ,a.carrno\n\t       ,a.ecarrno\n\t       ,a.ldct\n\t       ,a.mha\n\t       ,f.MA_GROUP\n\t       ,CASE WHEN f.MA_GROUP IN (\'245\',\'246\',\'255\',\'256\',\'265\',\'266\') THEN \'PICKING\'\n\t             WHEN f.MA_GROUP IN (\'247\',\'257\',\'267\') THEN \'BUFFER_LB\'\n\t             WHEN a.MHA = \'SILO\' THEN \'BUFFER_SILO\'  ELSE \'BUFFER_OTHERs\' END AS AreaTYPE\n\t       ,a.rack\n\t       ,CASE WHEN g.CARRNO IS NOT NULL THEN \'STORETURN\'  ELSE \'INBOUND\' END   AS INBOUNDTYPE\n\t       ,CASE WHEN a.RACK IN (\'409\',\'410\',\'411\',\'505\',\'506\',\'507\',\'508\',\'509\',\'510\',\'511\',\'512\',\'513\',\'514\',\'515\',\'516\',\'601\',\'602\',\'603\',\'604\',\'605\',\'606\',\'607\',\'608\',\'609\',\'610\',\'611\',\'612\',\'613\',\'614\',\'620\') THEN \'Contract_Area\'\n\t             WHEN a.RACK IN (\'404\',\'405\',\'406\',\'407\',\'408\') THEN \'LB_Backup_Area_M4\'\n\t             WHEN a.RACK IN (\'501\',\'502\',\'503\',\'504\') THEN \'LB_Backup_Area_M5\'\n\t             WHEN a.MHA = \'SILO\' THEN \'SILO\'  ELSE \'OTHERS\' END               AS RENTALTYPE\n\t       ,a.amooncr\n\t       ,a.carrvol\n\t       ,a.depth\n\t       ,a.width\n\t       ,a.height\n\t       ,a.g08pdate\n\t       ,a.shortg07\n\t       ,b.partno\n\t       ,b.partrev\n\t       ,c.shortdwp\n\t       ,d.fpacdate\n\tFROM ast085.Astro_VIEW_CNT_G08T1 a\n\tLEFT JOIN ast085.l62t1 b\n\tON a.shortl62 = b.shortl62\n\tLEFT JOIN ast085.g08t90 c\n\tON a.carrno = c.carrno\n\tLEFT JOIN ast085.DWPKEY d\n\tON c.shortdwp = d.shortdwp\n\tLEFT JOIN ast085.W08T1 e\n\tON a.mha = e.member\n\tLEFT JOIN AST085.ASTRO_VIEW_CNT_W08T1 f\n\tON a.mha = f.TABLEREF\n\tLEFT JOIN KAZHA4.STO_RETURN g\n\tON a.carrno = g.carrno\n\tWHERE a.carrtype <> 6\n\tAND a.carrstat = 6\n\tAND a.amooncr <> 0 \n)\n, artscnetvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) \n, pmha_range AS\n(\n\tSELECT  partno\n\t       ,pmha\n\t       ,CASE WHEN pmha IN (\'24PA\',\'25PA\',\'26PA\',\'24PF\',\'26PF\') THEN \'Parcel\'  ELSE \'Truck\' END "_Range Type"\n\t       ,partdsc1\n\tFROM\n\t(\n\t\tSELECT  partno\n\t\t       ,pmha\n\t\t       ,partdsc1\n\t\t       ,ROW_NUMBER() over(PARTITION BY partno ORDER BY  pmha) AS rn\n\t\tFROM ast085.l62t1\n\t)\n\tWHERE rn = 1 \n) \nSELECT  distinct a.carrno\n       ,a.shortl62\n       ,a.ecarrno\n       ,a.ldct\n       ,a.mha\n       ,a.MA_GROUP\n       ,a.AreaTYPE\n       ,a.rack\n       ,a.INBOUNDTYPE\n       ,a.RENTALTYPE\n       ,a.amooncr\n       ,a.carrvol\n       ,a.partno\n       ,a.partrev\n       ,b.singlenetvolm3\n       ,a.amooncr*b.singlenetvolm3 "_Pal net vol"\n\t   ,c."_Range Type"\n       ,c.partdsc1\nFROM pal_info a\nLEFT JOIN artscnetvol b\nON a.partno = b.itemno AND a.partrev = b.bucodsup\nleft join pmha_range c\non a.partno = c.partno'
SQL_WEEK = 'WITH picking_rec AS\n(\n\tSELECT  partno\n\t       ,l16qty\n\t       ,ordno\n\t       ,shortl62\n\tFROM ast085.l16t3\n\tWHERE l16lcode = 4\n\tAND datreg < trunc(sysdate + 8/24)\n\tAND datreg > trunc(sysdate + 8/24) - 35 \n) , weekly_picking AS\n(\n\tSELECT  partno\n\t       ,SUM(l16qty)/5 weekly_picking_pcs\n\tFROM picking_rec\n\tGROUP BY  partno\n) , stock_general_info AS\n(\n\tSELECT  partno\n\t       ,partrev\n\t       ,SUM(amooncr)      AS stock_qty\n\t       ,SUM(carrvol/1000) AS stock_gro_vol\n\tFROM ast085.astro_view_cnt_g08t1\n\tWHERE carrtype <> 6\n\tAND carrstat = 6\n\tAND amooncr <> 0\n\tGROUP BY  partno\n\t         ,partrev\n) , artscnetvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) , stock_info AS\n(\n\tSELECT  a.partno\n\t       ,a.partrev\n\t       ,a.stock_qty\n\t       ,a.stock_gro_vol\n\t       ,b.singlenetvolm3\n\t       ,a.stock_qty * b.singlenetvolm3 AS stock_net_vol\n\tFROM stock_general_info a\n\tLEFT JOIN artscnetvol b\n\tON a.partno = b.itemno AND a.partrev = b.bucodsup\n) , stock_info_summary AS\n(\n\tSELECT  a.partno\n\t       ,SUM(a.stock_gro_vol) stock_gro_vol_m3\n\t       ,SUM(a.stock_net_vol) stock_net_vol_m3\n\t       ,SUM(a.stock_qty) stock_pcs\n\tFROM stock_info a\n\tGROUP BY  a.partno\n) , pmha_range AS\n(\n\tSELECT  partno\n\t       ,pmha\n\t       ,CASE WHEN pmha IN (\'24PA\',\'25PA\',\'26PA\',\'24PF\',\'26PF\') THEN \'Parcel\'  ELSE \'Truck\' END "_Range Type"\n\t       ,partdsc1\n\tFROM\n\t(\n\t\tSELECT  partno\n\t\t       ,pmha\n\t\t       ,partdsc1\n\t\t       ,ROW_NUMBER() over(PARTITION BY partno ORDER BY  pmha) AS rn\n\t\tFROM ast085.l62t1\n\t)\n\tWHERE rn = 1 \n) , main AS\n(\n\tSELECT  a.partno\n\t       ,c.partdsc1\n\t       ,c."_Range Type"\n\t       ,a.stock_gro_vol_m3\n\t       ,a.stock_net_vol_m3\n\t       ,a.stock_pcs\n\t       ,CASE WHEN b.weekly_picking_pcs is null THEN 0  ELSE b.weekly_picking_pcs END AS weekly_avg_picking_pcs\n\tFROM stock_info_summary a\n\tLEFT JOIN weekly_picking b\n\tON a.partno = b.partno\n\tLEFT JOIN pmha_range c\n\tON a.partno = c.partno\n)\nSELECT  partno\n       ,partdsc1\n       ,"_Range Type"\n       ,stock_gro_vol_m3\n       ,stock_net_vol_m3\n       ,stock_pcs\n       ,weekly_avg_picking_pcs\n       ,CASE WHEN weekly_avg_picking_pcs = 0 THEN 999999999  ELSE round(stock_pcs/weekly_avg_picking_pcs,2) END AS weeks_of_stock\nFROM main'
HTML_TPL = '<!doctype html>\n<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>IKEA · Warehouse NetVol</title>\n<script src="https://cdn.tailwindcss.com"></script><script src="https://g.alicdn.com/code/lib/echarts/5.4.3/echarts.min.js"></script>\n<style>\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-400.latin.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-700.latin.woff2") format("woff2");font-weight:700}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Regular.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Bold.woff2") format("woff2");font-weight:700}\nbody{font-family:"Noto IKEA","Noto IKEA Chinese",sans-serif;background:#f1f5f9;color:#172554;margin:0}.card{background:white;border:1px solid #e2e8f0;border-radius:18px;padding:22px;box-shadow:0 4px 16px #0f172a05}.chart{height:320px}.btn{border-radius:10px;padding:10px 16px;background:#0058a3;color:white;cursor:pointer;border:0}.btn:disabled{opacity:.5;cursor:wait}.secondary{background:#e2e8f0;color:#172554}select,input{border:1px solid #cbd5e1;border-radius:9px;padding:9px;background:white;max-width:100%}label{font-size:12px;color:#475569;display:block;margin-bottom:5px}.tabs button{padding:12px 20px;border-radius:10px}.tabs .active{background:#0058a3;color:white}.hidden{display:none!important}th,td{padding:12px;border-bottom:1px solid #e2e8f0;white-space:nowrap;text-align:left}th{background:#f8fafc;cursor:pointer;position:sticky;top:0}tr:hover td{background:#f0f9ff}.value{font-size:30px;font-weight:700;color:#0058a3}.badge{background:#dbeafe;border-radius:999px;padding:5px 12px;color:#1e40af;font-size:12px;cursor:pointer}button:focus-visible,select:focus-visible,input:focus-visible{outline:3px solid #facc15;outline-offset:2px}.hint{color:#64748b;font-size:12px}.title{font-weight:700;margin-bottom:8px}\n</style></head><body>\n<header class="bg-[#0058a3] text-white px-5 md:px-10 py-6"><div class="max-w-screen-2xl mx-auto flex flex-wrap items-center justify-between gap-4"><div><span class="inline-block bg-[#ffda1a] text-[#0058a3] font-bold px-4 py-1 rounded-lg mb-2">IKEA</span><h1 class="text-2xl font-bold">Warehouse Stock · NetVol</h1><p class="text-blue-100 text-sm mt-1">净库存体积 · 区域钻取 · 库存周数 · 实时查询</p></div><div class="text-right"><div class="flex gap-2 justify-end"><label class="text-white flex items-center gap-2"><input id="auto" type="checkbox" checked>每 5 分钟自动刷新</label><button id="refresh" class="btn !bg-[#ffda1a] !text-[#0058a3] font-bold" onclick="refreshData()">强制刷新</button></div><div id="timing" class="text-sm mt-3 text-blue-100" aria-live="polite">等待首次查询…</div></div></div></header>\n<main class="max-w-screen-2xl mx-auto p-4 md:p-8 space-y-5">\n<div id="status" role="status" aria-live="polite" class="card text-sm">正在连接数据库…</div>\n<section class="card"><div class="flex justify-between gap-3 mb-4"><h2 class="font-bold">筛选与钻取</h2><button class="text-blue-700 text-sm" onclick="resetFilters()">重置全部</button></div><div id="filters" class="grid grid-cols-2 md:grid-cols-4 xl:grid-cols-8 gap-3"></div><div class="flex flex-wrap gap-2 mt-4 items-center"><input id="search" class="flex-1 min-w-[220px]" placeholder="搜索货号 / 名称 / 托盘号 / MHA / RACK" aria-label="搜索库存"><div id="chips" class="flex flex-wrap gap-2"></div></div><p class="hint mt-3">点击图表可筛选，再次点击相同类别可取消。所有 KPI、图表、明细与导出联动；类别为原 SQL 的 RangeType / AreaTYPE（非 HFB）。</p></section>\n<section id="kpis" class="grid grid-cols-2 lg:grid-cols-4 gap-4"></section>\n<nav class="tabs flex flex-wrap gap-2" aria-label="页面切换"><button class="active" data-tab="overview" onclick="tab(\'overview\')">库存总览</button><button data-tab="weeks" onclick="tab(\'weeks\')">库存周数</button><button data-tab="details" onclick="tab(\'details\')">库存明细</button></nav>\n<section id="overview" class="grid grid-cols-1 lg:grid-cols-2 gap-5"><div class="card"><h2 class="title">租赁区域 · NetVol (m³)</h2><div id="rental" class="chart"></div></div><div class="card"><h2 class="title">RACK 排名 · NetVol (m³)</h2><p class="hint">前 30 个；其他 RACK 可使用筛选框或明细查询。</p><div id="rack" class="chart"></div></div><div class="card"><h2 class="title">区域类型 · NetVol (m³)</h2><div id="area" class="chart"></div></div><div class="card"><h2 class="title">入库类型 · NetVol (m³)</h2><div id="inbound" class="chart"></div></div></section>\n<section id="weeks" class="hidden space-y-5"><div class="card text-sm bg-blue-50">库存周数 = 全仓商品库存件数 ÷ 最近 35 天周均拣货件数。区域筛选仅改变净体积，不重新解释全仓库存周数。Concrete Stock 表示无历史拣货，不等同于已确认滞销。</div><div class="grid grid-cols-1 lg:grid-cols-2 gap-5"><div class="card"><h2 class="title">库存周数分布 · NetVol (m³)</h2><div id="weekchart" class="chart"></div></div><div class="card"><h2 class="title">RangeType · NetVol (m³)</h2><div id="rangechart" class="chart"></div></div></div><div class="card overflow-auto"><h2 class="title">RangeType × 库存周数 · NetVol (m³)</h2><table id="matrix" class="w-full text-sm"></table></div></section>\n<section id="details" class="hidden card"><div class="flex flex-wrap justify-between gap-3 mb-4"><div><h2 class="title">库存明细</h2><p class="hint">点击列头排序；导出当前筛选的全部记录（不限当前页）。</p></div><button class="btn" onclick="exportExcel()">导出筛选 Excel</button></div><div class="overflow-auto max-h-[600px]"><table class="w-full text-sm"><thead id="thead"></thead><tbody id="tbody"></tbody></table></div><div class="flex flex-wrap justify-between items-center mt-5 gap-3"><span id="pageinfo" class="hint"></span><div class="flex gap-2 items-center"><select id="pagesize" aria-label="每页行数"><option>50</option><option>100</option><option>200</option></select><button id="prev" class="btn secondary" onclick="page--;renderTable()">上一页</button><button id="next" class="btn secondary" onclick="page++;renderTable()">下一页</button></div></div></section>\n<footer class="hint pb-6">NetVol = AMOONCR × (SCNETVOL ÷ 1000)，单位 m³。缺失净体积保持为空，不以毛体积或零伪装；汇总为已知净体积。托盘按 ECARRNO（缺失时 CARRNO）去重。关闭 Python 程序后刷新服务停止。</footer>\n</main><script>\nconst TOKEN=__TOKEN__;\nconst dims=[[\'RENTALTYPE\',\'租赁区域\'],[\'AreaTYPE\',\'区域类型\'],[\'mha\',\'MHA\'],[\'rack\',\'RACK\'],[\'INBOUNDTYPE\',\'入库类型\'],[\'RangeType\',\'RangeType\'],[\'Category\',\'库存周数\'],[\'quality\',\'数据质量\']];\nconst cats=[\'(,1]\',\'(1,4]\',\'(4,13]\',\'(13,26]\',\'(26,52]\',\'(52,)\',\'Concrete Stock\',\'(空白)\'];\nconst cols=[[\'partno\',\'货号\'],[\'partdsc1\',\'商品名称\'],[\'ecarrno\',\'托盘号\'],[\'RENTALTYPE\',\'租赁区域\'],[\'AreaTYPE\',\'区域类型\'],[\'mha\',\'MHA\'],[\'rack\',\'RACK\'],[\'RangeType\',\'RangeType\'],[\'INBOUNDTYPE\',\'入库类型\'],[\'amooncr\',\'库存件数\'],[\'netvol\',\'NetVol (m³)\'],[\'Category\',\'库存周数类别\'],[\'weeks_of_stock\',\'全仓库存周数\']];\nlet raw=[],filtered=[],filters={},busy=false,hasData=false,lastSuccess=null,lastAttempt=null,nextAuto=Date.now()+300000,page=1,sortKey=\'netvol\',sortDir=-1,activeTab=\'overview\',charts={};\nconst $=id=>document.getElementById(id),esc=v=>String(v==null?\'\':v).replace(/[&<>"\']/g,c=>({\'&\':\'&amp;\',\'<\':\'&lt;\',\'>\':\'&gt;\',\'"\':\'&quot;\',"\'":\'&#39;\'}[c])),val=(r,k)=>String(r[k]==null||r[k]===\'\'?\'未知\':r[k]),fmt=n=>Number(n).toLocaleString(\'zh-CN\',{maximumFractionDigits:3}),sum=rows=>rows.reduce((a,r)=>a+(r.netvol==null?0:r.netvol),0);\n$(\'filters\').innerHTML=dims.map(([k,l])=>`<div><label for="f-${k}">${l}</label><select id="f-${k}" class="w-full"><option value="">全部</option></select></div>`).join(\'\');\ndims.forEach(([k])=>$(\'f-\'+k).onchange=e=>{filters[k]=e.target.value;page=1;render();});\nlet debounce;$(\'search\').oninput=()=>{clearTimeout(debounce);debounce=setTimeout(()=>{page=1;render();},200);};$(\'pagesize\').onchange=()=>{page=1;renderTable();};$(\'auto\').onchange=()=>{nextAuto=Date.now()+300000;tick();};\nfunction updateOptions(){dims.forEach(([k])=>{let values=[...new Set(raw.map(r=>val(r,k)))].sort();if(filters[k]&&!values.includes(filters[k]))values.push(filters[k]);$(\'f-\'+k).innerHTML=\'<option value="">全部</option>\'+values.map(v=>`<option value="${esc(v)}">${esc(v)}</option>`).join(\'\');$(\'f-\'+k).value=filters[k]||\'\';});}\nfunction select(k,v){filters[k]=filters[k]===String(v)?\'\':String(v);$(\'f-\'+k).value=filters[k];page=1;render();}\nfunction resetFilters(){filters={};$(\'search\').value=\'\';dims.forEach(([k])=>$(\'f-\'+k).value=\'\');page=1;render();}\nfunction tab(t){activeTab=t;[\'overview\',\'weeks\',\'details\'].forEach(x=>$(x).classList.toggle(\'hidden\',x!==t));document.querySelectorAll(\'[data-tab]\').forEach(b=>b.classList.toggle(\'active\',b.dataset.tab===t));draw();}\nfunction group(k){let m=new Map();filtered.forEach(r=>{let n=val(r,k);m.set(n,(m.get(n)||0)+(r.netvol==null?0:r.netvol));});return [...m].map(([name,value])=>({name,value})).sort((a,b)=>b.value-a.value);}\nfunction plot(id,k,type){if(typeof echarts===\'undefined\'){$(id).textContent=\'图表组件未加载，筛选/表格/导出仍可使用。请检查 CDN 访问。\';return;}let c=charts[id]||(charts[id]=echarts.init($(id)));let data=group(k);let o={color:[\'#0058a3\',\'#ffda1a\',\'#38bdf8\',\'#0d9488\',\'#818cf8\',\'#fb923c\'],textStyle:{fontFamily:\'Noto IKEA, Noto IKEA Chinese\'},tooltip:{trigger:\'item\',formatter:p=>esc(p.name)+\'<br>NetVol: \'+fmt(p.value)+\' m³\'},series:[]};if(type===\'bar\'){data=data.slice(0,30).reverse();o.grid={left:90,right:20,top:15,bottom:40};o.xAxis={type:\'value\',name:\'m³\'};o.yAxis={type:\'category\',data:data.map(d=>d.name)};o.dataZoom=[{type:\'inside\',yAxisIndex:0}];o.series=[{type:\'bar\',data:data.map(d=>d.value),itemStyle:{borderRadius:[0,5,5,0]}}];}else if(type===\'treemap\'){o.series=[{type,roam:false,nodeClick:false,breadcrumb:{show:false},data:data.filter(d=>d.value>0),label:{formatter:p=>p.name+\'\\n\'+fmt(p.value)+\' m³\'}}];}else{o.legend={bottom:0,type:\'scroll\'};o.series=[{type:\'pie\',radius:[\'38%\',\'65%\'],center:[\'50%\',\'43%\'],data:data.filter(d=>d.value>0),label:{formatter:\'{b}: {d}%\'}}];}c.setOption(o,true);c.off(\'click\');c.on(\'click\',p=>select(k,p.name));c.resize();}\nfunction draw(){if(activeTab===\'overview\'){plot(\'rental\',\'RENTALTYPE\',\'treemap\');plot(\'rack\',\'rack\',\'bar\');plot(\'area\',\'AreaTYPE\',\'pie\');plot(\'inbound\',\'INBOUNDTYPE\',\'pie\');}else if(activeTab===\'weeks\'){plot(\'weekchart\',\'Category\',\'bar\');plot(\'rangechart\',\'RangeType\',\'pie\');let rs=group(\'RangeType\').map(x=>x.name),m=new Map();filtered.forEach(r=>{let key=val(r,\'RangeType\')+\'\\u0000\'+val(r,\'Category\');m.set(key,(m.get(key)||0)+(r.netvol||0));});let h=\'<thead><tr><th>RangeType</th>\'+cats.map(c=>\'<th>\'+esc(c)+\'</th>\').join(\'\')+\'<th>合计</th></tr></thead><tbody>\';rs.forEach(r=>{let t=0;h+=\'<tr><td>\'+esc(r)+\'</td>\';cats.forEach(c=>{let v=m.get(r+\'\\u0000\'+c)||0;t+=v;h+=`<td><button class="text-blue-700" data-range="${esc(r)}" data-cat="${esc(c)}">${fmt(v)}</button></td>`;});h+=\'<td>\'+fmt(t)+\'</td></tr>\';});h+=\'<tr><td>合计</td>\'+cats.map(c=>\'<td>\'+fmt(sum(filtered.filter(r=>val(r,\'Category\')===c)))+\'</td>\').join(\'\')+\'<td>\'+fmt(sum(filtered))+\'</td></tr></tbody>\';$(\'matrix\').innerHTML=h;$(\'matrix\').querySelectorAll(\'button\').forEach(b=>b.onclick=()=>{filters.RangeType=b.dataset.range;filters.Category=b.dataset.cat;updateOptions();page=1;render();});}else renderTable();}\nfunction render(){let q=$(\'search\').value.trim().toLowerCase();filtered=raw.filter(r=>dims.every(([k])=>!filters[k]||val(r,k)===filters[k])&&(!q||[\'partno\',\'partdsc1\',\'ecarrno\',\'mha\',\'rack\'].some(k=>String(r[k]||\'\').toLowerCase().includes(q))));let pallets=new Set(filtered.map(r=>r.ecarrno||r.carrno).filter(x=>x!=null&&x!==\'\')),missing=filtered.filter(r=>r.netvol==null).length;let k=[[\'已知净库存体积\',fmt(sum(filtered))+\' m³\',\'总量 \'+fmt(sum(raw))+\' m³\'],[\'托盘数 / 载具数\',fmt(pallets.size),\'按载具标识去重；无标识不计入\'],[\'商品数\',fmt(new Set(filtered.map(r=>r.partno).filter(x=>x!=null)).size),\'当前筛选 \'+fmt(filtered.length)+\' 条记录\'],[\'缺失 NetVol 记录\',fmt(missing),missing?\'当前总量不含这些记录，请补齐净体积主数据\':\'当前筛选净体积字段完整\']];$(\'kpis\').innerHTML=k.map(([t,v,h])=>`<div class="card"><label>${t}</label><div class="value">${v}</div><p class="hint mt-2">${h}</p></div>`).join(\'\');$(\'chips\').innerHTML=dims.filter(([k])=>filters[k]).map(([k,l])=>`<button class="badge" data-key="${k}">${l}: ${esc(filters[k])} ×</button>`).join(\'\');$(\'chips\').querySelectorAll(\'button\').forEach(b=>b.onclick=()=>select(b.dataset.key,filters[b.dataset.key]));draw();}\nfunction sorted(){return [...filtered].sort((a,b)=>{let av=a[sortKey],bv=b[sortKey];if(av==null)return bv==null?0:1;if(bv==null)return -1;return sortDir*(typeof av===\'number\'&&typeof bv===\'number\'?av-bv:String(av).localeCompare(String(bv),\'zh-CN\',{numeric:true}));});}\nfunction display(r,k){if(k===\'weeks_of_stock\'&&r.Category===\'Concrete Stock\')return \'无拣货\';let v=r[k];return v==null?\'—\':typeof v===\'number\'?fmt(v):String(v);}\nfunction renderTable(){let size=Number($(\'pagesize\').value),pages=Math.max(1,Math.ceil(filtered.length/size));page=Math.max(1,Math.min(page,pages));$(\'thead\').innerHTML=\'<tr>\'+cols.map(([k,l])=>`<th data-key="${k}">${esc(l)} ${k===sortKey?(sortDir===1?\'↑\':\'↓\'):\'\'}</th>`).join(\'\')+\'</tr>\';$(\'thead\').querySelectorAll(\'th\').forEach(th=>th.onclick=()=>{sortDir=sortKey===th.dataset.key?-sortDir:1;sortKey=th.dataset.key;renderTable();});$(\'tbody\').innerHTML=sorted().slice((page-1)*size,page*size).map(r=>\'<tr>\'+cols.map(([k])=>\'<td>\'+esc(display(r,k))+\'</td>\').join(\'\')+\'</tr>\').join(\'\')||`<tr><td colspan="${cols.length}">暂无匹配记录</td></tr>`;$(\'pageinfo\').textContent=`共 ${filtered.length} 条 · 第 ${page} / ${pages} 页`;$(\'prev\').disabled=page<=1;$(\'next\').disabled=page>=pages;}\nasync function exportExcel(){\nlet button=document.querySelector(\'[onclick="exportExcel()"]\');button.disabled=true;button.textContent=\'正在生成 Excel…\';\ntry{\nlet rows=sorted().map(r=>cols.map(([k])=>k===\'weeks_of_stock\'&&r.Category===\'Concrete Stock\'?\'无拣货\':(r[k]==null?null:r[k])));\nlet response=await fetch(\'/api/export\',{method:\'POST\',headers:{\'X-Dashboard-Token\':TOKEN,\'Content-Type\':\'application/json\'},body:JSON.stringify({headers:cols.map(c=>c[1]),rows:rows}),cache:\'no-store\'});\nif(!response.ok){let error=await response.json();throw new Error(error.error||\'Excel 导出失败\');}\nlet u=URL.createObjectURL(await response.blob()),a=document.createElement(\'a\');a.href=u;a.download=\'IKEA_NetVol_\'+new Date().toISOString().replace(/[:.]/g,\'-\')+\'.xlsx\';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);\n}catch(e){$(\'status\').textContent=\'Excel 导出失败：\'+e.message+\'；请确认 Python 服务仍在运行。\';}\nfinally{button.disabled=false;button.textContent=\'导出筛选 Excel\';}\n}\nasync function refreshData(){if(busy)return;busy=true;lastAttempt=new Date();$(\'refresh\').disabled=true;$(\'refresh\').textContent=\'查询中…\';$(\'status\').textContent=hasData?\'正在重新查询数据库；保留上次成功数据…\':\'正在执行首次数据库查询…\';let controller=new AbortController(),timer=setTimeout(()=>controller.abort(),660000);try{let response=await fetch(\'/api/refresh\',{method:\'POST\',headers:{\'X-Dashboard-Token\':TOKEN},cache:\'no-store\',signal:controller.signal});let payload=await response.json();if(!response.ok||!payload.ok)throw new Error(payload.error||\'查询失败\');raw=payload.rows;lastSuccess=payload.updated_at;hasData=true;updateOptions();render();$(\'status\').className=\'card text-sm border-l-4 border-green-500\';$(\'status\').textContent=`查询成功 · ${payload.count} 条库存记录 · 耗时 ${payload.duration_seconds} 秒 · 全仓 Stock SQL 与 Week SQL 已重新执行`; }catch(e){$(\'status\').className=\'card text-sm border-l-4 border-red-500\';$(\'status\').textContent=\'刷新失败：\'+(e.name===\'AbortError\'?\'等待超时。后台查询可能仍在执行，请稍后重试。\':e.message)+(hasData?\'；当前仍显示上次成功数据。\':\'；目前没有可用库存数据。\');}finally{clearTimeout(timer);busy=false;$(\'refresh\').disabled=false;$(\'refresh\').textContent=\'强制刷新\';nextAuto=Date.now()+300000;tick();}}\nfunction tick(){let auto=$(\'auto\').checked,seconds=Math.max(0,Math.ceil((nextAuto-Date.now())/1000));$(\'timing\').textContent=\'成功刷新: \'+(lastSuccess?new Date(lastSuccess).toLocaleString(\'zh-CN\'):\'尚未成功\')+\' ｜ \'+(busy?\'正在查询…\':auto?\'下次刷新 \'+Math.floor(seconds/60)+\':\'+String(seconds%60).padStart(2,\'0\'):\'自动刷新已暂停\')+(lastAttempt?\' ｜ 最近尝试 \'+lastAttempt.toLocaleTimeString(\'zh-CN\'):\'\');if(auto&&!busy&&seconds===0)refreshData();}\nwindow.addEventListener(\'resize\',()=>Object.values(charts).forEach(c=>c.resize()));window.addEventListener(\'error\',e=>{$(\'status\').textContent=\'页面错误: \'+e.message;});setInterval(tick,1000);render();refreshData();\n</script></body></html>'

def log(msg):
    STATE.append(str(msg))
    try: print(msg, flush=True)
    except Exception: pass

def install_driver():
    try: return importlib.import_module('oracledb')
    except ImportError:
        log('安装 Oracle 驱动，请稍候（需访问配置的 pip 软件源）...')
        exe=Path(sys.executable)
        if exe.name.lower()=='pythonw.exe': exe=exe.with_name('python.exe')
        p=subprocess.run([str(exe),'-m','pip','install','oracledb','--disable-pip-version-check'],capture_output=True,text=True,errors='replace',timeout=300)
        if p.returncode: raise RuntimeError('驱动安装失败：'+p.stdout+'\n'+p.stderr)
        importlib.invalidate_caches()
        return importlib.import_module('oracledb')

def connect(driver):
    kwargs=dict(user=USER,password=PASSWORD,host=HOST,port=PORT,service_name=SERVICE,tcp_connect_timeout=20,retry_count=0)
    lib=os.environ.get('ORACLE_CLIENT_LIB_DIR')
    if lib and driver.is_thin_mode(): driver.init_oracle_client(lib_dir=lib)
    try: return driver.connect(**kwargs)
    except Exception as exc:
        # Only retry driver-mode compatibility errors, never authentication/SQL errors.
        if not lib and any(c in str(exc) for c in ('DPY-3010','DPY-3015','DPY-3001')):
            log('Thin 模式兼容问题；尝试已安装的 Oracle Client...')
            try: driver.init_oracle_client()
            except Exception as ce:
                raise RuntimeError('原始连接错误：'+str(exc)+'\nOracle Client 加载错误：'+str(ce)+'\n需要 IT 提供匹配 Python 位数的 Oracle Instant Client，并配置 ORACLE_CLIENT_LIB_DIR。') from exc
            return driver.connect(**kwargs)
        raise

def clean(v):
    if isinstance(v,Decimal): v=float(v)
    if isinstance(v,float) and not math.isfinite(v): return None
    if isinstance(v,(datetime.datetime,datetime.date)): return v.isoformat()
    return v

def query(conn,sql,required):
    with conn.cursor() as cur:
        cur.arraysize=2000
        cur.execute(sql.strip().rstrip(';'))
        names=[str(x[0]).strip().lower() for x in cur.description]
        mapping={'_pal net vol':'netvol','_range type':'RangeType','areatype':'AreaTYPE','rentaltype':'RENTALTYPE','inboundtype':'INBOUNDTYPE'}
        names=[mapping.get(n,n) for n in names]
        missing=set(required)-set(names)
        if missing: raise RuntimeError('SQL 返回字段缺失：'+str(sorted(missing))+'；实际字段：'+str(names))
        rows=[]
        while True:
            batch=cur.fetchmany()
            if not batch: break
            rows.extend(dict(zip(names,map(clean,row))) for row in batch)
        return rows

def category(row):
    # Screenshot does not specify DAX. Use explicit intervals, and SQL sentinel for no picking.
    w=row.get('weeks_of_stock')
    if not row.get('weekly_avg_picking_pcs') or (w is not None and w>=999999999): return 'Concrete Stock'
    if w is None: return '(空白)'
    for limit,name in [(1,'(,1]'),(4,'(1,4]'),(13,'(4,13]'),(26,'(13,26]'),(52,'(26,52]')]:
        if w<=limit: return name
    return '(52,)'

def diagnosis(error):
    text=str(error)
    if 'ORA-01017' in text: return '账号/密码验证失败，不是 VPN 判断。请核实凭据。'
    if any(x in text for x in ['ORA-28000','ORA-28001']): return '数据库账号被锁定或密码过期，请联系数据库管理员。'
    if any(x in text for x in ['ORA-00942','ORA-01031']): return 'SQL 对象不存在或账号缺少查询权限，请让 DBA 核实对象授权。'
    if any(x in text for x in ['ORA-12514','DPY-6001']): return '监听器不识别服务名，请让 DBA 核实 service_name。'
    if any(x in text for x in ['DPY-3010','DPY-3015','DPY-3001','DPI-1047']): return 'Oracle 驱动模式或客户端兼容问题，详见原始错误。'
    if isinstance(error,socket.gaierror): return '内部域名 DNS 解析失败；VPN 已连接并不表示此域名一定能解析。'
    return '尚不能确定原因；请依据下面的原始错误和执行阶段排查，不应仅归因于 VPN。'

def credentials():
    """Validate hardcoded settings without any interactive prompt."""
    if not USER or not PASSWORD:
        raise RuntimeError("请在代码顶部设置 USER 和 PASSWORD。")

def enrich(v, w):
    lookup = {str(r['partno']).strip(): r for r in w}
    for row in v:
        # Normalize before filters, charts, table and export use the data.
        if str(row.get('mha') or '').strip().upper() == 'SILO':
            row['rack'] = 'SILO'
        # Trust the supplied SQL net-volume expression, never substitute CARRVOL.
        nv = row.get('netvol')
        row['netvol'] = None if nv is None else float(nv)
        row['quality'] = '缺失 NetVol' if nv is None else ('负 NetVol' if nv < 0 else '净体积完整')
        weekly = lookup.get(str(row.get('partno', '')).strip())
        row['Category'] = category(weekly) if weekly else '(空白)'
        row['weeks_of_stock'] = weekly.get('weeks_of_stock') if weekly else None
        if not row.get('partdsc1') and weekly:
            row['partdsc1'] = weekly.get('partdsc1')
    return v

def load_snapshot():
    started = time.monotonic()
    # Serialize mode switching/queries, including requests from multiple browser tabs.
    with MODE_LOCK:
        conn = connect(DRIVER)
    with conn:
        conn.call_timeout = 300000
        # Both SELECTs see one Oracle read-only transaction snapshot.
        with conn.cursor() as cur:
            cur.execute('SET TRANSACTION READ ONLY')
        v = query(conn, SQL_VOL, ['netvol', 'ecarrno', 'partno', 'AreaTYPE', 'RENTALTYPE', 'INBOUNDTYPE', 'rack', 'RangeType'])
        w = query(conn, SQL_WEEK, ['partno', 'weeks_of_stock', 'weekly_avg_picking_pcs', 'stock_net_vol_m3', 'RangeType'])
    rows = enrich(v, w)
    return dict(ok=True, rows=rows, count=len(rows),
                updated_at=datetime.datetime.now().astimezone().isoformat(timespec='seconds'),
                duration_seconds=round(time.monotonic()-started, 2))


def make_xlsx(headers, rows):
    """Create real OOXML .xlsx using only the Python standard library.
    Identifiers stay strings; numbers stay numeric; strings never become formulas.
    """
    if not isinstance(headers, list) or not headers or len(headers) > 100:
        raise ValueError('导出表头格式无效（最多 100 列）。')
    if not isinstance(rows, list) or len(rows) > 1048575:
        raise ValueError('导出记录数超过 Excel 单工作表上限。请缩小筛选范围。')
    if any(not isinstance(row, list) or len(row) != len(headers) for row in rows):
        raise ValueError('导出记录与表头列数不一致。')
    def column(n):
        result = ''
        while n:
            n, r = divmod(n - 1, 26); result = chr(65 + r) + result
        return result
    def text(value):
        # XML 1.0 legal character set; Excel cell text limit.
        value = str(value)
        if len(value) > 32767:
            raise ValueError('单元格内容超过 Excel 的 32767 字符上限。')
        value = ''.join(c for c in value if c in '\t\n\r' or 0x20 <= ord(c) <= 0xD7FF or 0xE000 <= ord(c) <= 0xFFFD or 0x10000 <= ord(c) <= 0x10FFFF)
        return xml_escape(value)
    def cell(value, ref, heading=False):
        style = '1' if heading else '0'
        if value is None:
            return '<c r="' + ref + '"/>'
        if not heading and isinstance(value, (int, float)) and not isinstance(value, bool):
            if not math.isfinite(value): return '<c r="' + ref + '"/>'
            return '<c r="' + ref + '" s="2"><v>' + str(value) + '</v></c>'
        return '<c r="' + ref + '" s="' + style + '" t="inlineStr"><is><t xml:space="preserve">' + text(value) + '</t></is></c>'
    end = column(len(headers)) + str(len(rows) + 1)
    worksheet = io.StringIO()
    worksheet.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:' + end + '"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>')
    for i, h in enumerate(headers, 1):
        width = 36 if '名称' in str(h) else 22
        worksheet.write(f'<col min="{i}" max="{i}" width="{width}" customWidth="1"/>')
    worksheet.write('</cols><sheetData><row r="1">')
    worksheet.write(''.join(cell(h, column(i)+'1', True) for i, h in enumerate(headers, 1)))
    worksheet.write('</row>')
    for rn, row in enumerate(rows, 2):
        worksheet.write(f'<row r="{rn}">')
        worksheet.write(''.join(cell(v, column(i)+str(rn)) for i, v in enumerate(row, 1)))
        worksheet.write('</row>')
    worksheet.write('</sheetData><autoFilter ref="A1:' + end + '"/></worksheet>')
    ns = 'http://schemas.openxmlformats.org/'
    parts = {
        '[Content_Types].xml': '<?xml version="1.0"?><Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        '_rels/.rels': '<?xml version="1.0"?><Relationships xmlns="'+ns+'package/2006/relationships"><Relationship Id="rId1" Type="'+ns+'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        'xl/workbook.xml': '<?xml version="1.0"?><workbook xmlns="'+ns+'spreadsheetml/2006/main" xmlns:r="'+ns+'officeDocument/2006/relationships"><sheets><sheet name="筛选库存" sheetId="1" r:id="rId1"/></sheets></workbook>',
        'xl/_rels/workbook.xml.rels': '<?xml version="1.0"?><Relationships xmlns="'+ns+'package/2006/relationships"><Relationship Id="rId1" Type="'+ns+'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+ns+'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        'xl/styles.xml': '<?xml version="1.0"?><styleSheet xmlns="'+ns+'spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.###"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0058A3"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFill="1" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        'xl/worksheets/sheet1.xml': worksheet.getvalue()
    }
    output = io.BytesIO()
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
        for path, data in parts.items(): archive.writestr(path, data.encode('utf-8'))
    return output.getvalue()

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        log(fmt % args)

    def send_bytes(self, code, body, kind):
        self.send_response(code)
        self.send_header('Content-Type', kind)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'DENY')
        self.send_header('Referrer-Policy', 'no-referrer')
        self.end_headers()
        try: self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError): pass

    def reply(self, code, obj):
        self.send_bytes(code, json.dumps(obj, ensure_ascii=False, allow_nan=False).encode('utf-8'), 'application/json; charset=utf-8')

    def local_request(self):
        return self.headers.get('Host') == '127.0.0.1:' + str(self.server.server_port)

    def do_GET(self):
        if not self.local_request():
            self.reply(403, {'ok': False, 'error': '仅允许本机访问'}); return
        if self.path == '/':
            page = HTML_TPL.replace('__TOKEN__', json.dumps(TOKEN))
            self.send_bytes(200, page.encode('utf-8'), 'text/html; charset=utf-8')
        elif self.path == '/favicon.ico':
            self.send_bytes(204, b'', 'image/x-icon')
        else:
            self.reply(404, {'ok': False, 'error': 'Not found'})

    def do_POST(self):
        origin = self.headers.get('Origin')
        expected = 'http://127.0.0.1:' + str(self.server.server_port)
        if not self.local_request() or self.headers.get('X-Dashboard-Token') != TOKEN or (origin and origin != expected):
            self.reply(403, {'ok': False, 'error': '本机请求验证失败'}); return
        if self.path == '/api/export':
            try:
                length = int(self.headers.get('Content-Length', '0'))
                if length <= 0 or length > 100 * 1024 * 1024:
                    self.reply(413, {'ok': False, 'error': '导出请求为空或超过 100 MB，请缩小筛选范围。'}); return
                self.connection.settimeout(60)
                payload = json.loads(self.rfile.read(length).decode('utf-8'))
                if not isinstance(payload, dict): raise ValueError('导出请求格式无效。')
                body = make_xlsx(payload.get('headers'), payload.get('rows'))
                self.send_bytes(200, body, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            except Exception as exc:
                detail = str(exc)
                if PASSWORD: detail = detail.replace(PASSWORD, '[密码已隐藏]')
                self.reply(400, {'ok': False, 'error': detail})
            return
        if self.path != '/api/refresh':
            self.reply(404, {'ok': False, 'error': 'Not found'}); return
        if not QUERY_LOCK.acquire(blocking=False):
            self.reply(409, {'ok': False, 'error': '已有数据库查询运行，请等待完成后重试'}); return
        try:
            self.reply(200, load_snapshot())
        except Exception as exc:
            detail = diagnosis(exc) + '\n' + str(exc)
            if PASSWORD: detail = detail.replace(PASSWORD, '[密码已隐藏]')
            log(detail)
            self.reply(500, {'ok': False, 'error': detail})
        finally:
            QUERY_LOCK.release()

def main():
    global DRIVER
    credentials()
    DRIVER = install_driver()
    server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
    server.daemon_threads = True
    url = 'http://127.0.0.1:' + str(server.server_port) + '/'
    log('Dashboard 已启动：' + url)
    log('保持此程序运行；关闭程序将停止刷新。Ctrl+C 退出。')
    threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        log('Dashboard 已停止。')
    finally:
        server.server_close()

if __name__ == '__main__':
    try:
        main()
    except Exception:
        message = traceback.format_exc()
        if PASSWORD: message = message.replace(PASSWORD, '[密码已隐藏]')
        try:
            import tkinter.messagebox
            tkinter.messagebox.showerror('Dashboard 启动失败', message)
        except Exception:
            print(message)
            try: input('按回车退出…')
            except Exception: pass
