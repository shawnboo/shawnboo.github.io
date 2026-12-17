# -*- coding: utf-8 -*-
import threading,time,traceback,webbrowser
from datetime import datetime, timedelta
import re
import pandas as pd
from flask import Flask,jsonify,render_template_string,request,send_file
from io import BytesIO
try: import oracledb
except Exception: oracledb=None
DB_DSN="dscn085-lx2310.ikea.com:1521/acd085db.ikea.com"; DB_USER="SHABO1"; DB_PASSWORD="REDACTED"; REFRESH_SECONDS=180; HOST="127.0.0.1"; PORT=8058
SQL="""WITH ordinfo AS (SELECT a.ordno,a.ordstat,a.ordtype,a.deldate,a.deladr,b.shorto08,b.shortl62,b.partno,b.partdsc1,b.reqquant,b.mha,b.shortr08,CASE WHEN b.mha IN ('26PF','24PF') THEN 1 ELSE 0 END AS art_flatpack1ornot0,c.idvalue,CASE WHEN c.idvalue LIKE '549%' THEN 'DTC' WHEN c.idvalue LIKE '618%' THEN 'TMALL' WHEN c.idvalue LIKE '1228%' THEN 'JD' WHEN c.idvalue LIKE '1365%' THEN 'DY' ELSE 'STO' END ordersource FROM ast085.O04T1 a LEFT JOIN ast085.O08T1 b ON a.shorto04=b.shorto04 LEFT JOIN ast085.ASTRO_VIEW_TBL_OEPARTY c ON a.shorto04=c.sysshort WHERE a.ordstat<>0 AND trunc(a.deldate) between trunc(sysdate+8/24-13) and trunc(sysdate+8/24+1) AND c.roletype='508') SELECT a.ordno,a.ordstat,a.ordtype,a.deldate,a.deladr,a.shorto08,a.shortl62,a.partno,a.partdsc1,a.reqquant,a.mha,a.shortr08,a.art_flatpack1ornot0,a.idvalue,a.ordersource,b.oppdate,b.routeno,b.tripno,b.tripstat,b.statdate FROM ordinfo a LEFT JOIN ast085.R08T1 b ON a.shortr08=b.shortr08"""
ORDSTAT_MAP={0:"Cancelled",1:"Received",2:"Released",4:"Being Picked",6:"Reported Back",7:"Packed",9:"Delivered",22:"Planned"}; ORDTYPE_MAP={11:"Truck 顾客订单",12:"Parcel 顾客订单"}
app=Flask(__name__); state={"df":pd.DataFrame(),"last_refresh":None,"error":"starting","refreshing":False}
def prepare(df):
    df.columns=[c.lower() for c in df.columns]
    
    
    if df.empty:
        df['day_label'] = None
        return df
    df['deldate_dt'] = pd.to_datetime(df['deldate'])
    now_utc8 = datetime.utcnow() + timedelta(hours=8)
    today_date = now_utc8.date()
    tomorrow_date = today_date + timedelta(days=1)

    def get_day_label(d):
        dt = d.date()
        if dt == today_date: return "Today"
        if dt == tomorrow_date: return "Tomorrow"
        return dt.strftime('%Y-%m-%d')
    df['day_label'] = df['deldate_dt'].apply(get_day_label)


    for c in ["ordno","shortl62","ordersource","mha"]: df[c]=df[c].astype(str).str.strip().fillna("")
    df["order_line_key"]=df["ordno"].astype(str).str.strip()+"|"+df["shortl62"].astype(str).str.strip()
    df["ordstat_label"]=df["ordstat"].apply(lambda x:ORDSTAT_MAP.get(int(x),str(x)) if pd.notna(x) else "Unknown")
    df["ordtype_label"]=df["ordtype"].apply(lambda x:ORDTYPE_MAP.get(int(x),str(x)) if pd.notna(x) else "Unknown")
    df["mha_norm"]=df["mha"].astype(str).str.upper().str.extract(r"(24PF|26PF)", expand=False).fillna("")
    df["is_flatpack_item"]=df["mha_norm"].isin(["24PF","26PF"])
    # correct order-level FlatPack: first aggregate each distinct order line. A line is FP if any record in that ordno+shortl62 has mha 24PF/26PF.
    line_base=df.groupby(["ordno","order_line_key"],as_index=False).agg(line_is_flatpack=("is_flatpack_item","max"))
    om=line_base.groupby("ordno").agg(order_line_count=("order_line_key","nunique"),flatpack_line_count=("line_is_flatpack","sum")).reset_index()
    om["OLS属性"]=om["order_line_count"].apply(lambda n:"Single OLS订单" if n==1 else "Multi OLS订单")
    def fp(r):
        if int(r.flatpack_line_count)==0: return "非 Flat Pack 订单"
        if int(r.flatpack_line_count)==int(r.order_line_count): return "纯 Flat Pack 订单"
        return "含FlatPack的混合订单"
    om["WithFPORNot"]=om.apply(fp,axis=1)
    df=df.merge(om,on="ordno",how="left")
    line_flag=line_base[["ordno","order_line_key","line_is_flatpack"]]
    df=df.merge(line_flag,on=["ordno","order_line_key"],how="left")
    df["货物FlatPack属性"]=df["line_is_flatpack"].apply(lambda v:"Flat Pack 货物" if bool(v) else "非 Flat Pack 货物")
    return df
def fetch_data():
    if oracledb is None: raise RuntimeError("缺少 oracledb，请运行：python -m pip install oracledb")
    with oracledb.connect(user=DB_USER,password=DB_PASSWORD,dsn=DB_DSN) as conn: return prepare(pd.read_sql(SQL,conn))
def refresh():
    if state["refreshing"]: return
    state["refreshing"]=True
    try: state["df"]=fetch_data(); state["last_refresh"]=datetime.now().strftime("%Y-%m-%d %H:%M:%S"); state["error"]=""
    except Exception as e: state["error"]=str(e); print(traceback.format_exc())
    state["refreshing"]=False
def loop():
    # First refresh is now handled synchronously in __main__
    while True:
        time.sleep(REFRESH_SECONDS)
        refresh()
FILTER_COLS=["ordstat_label","ordtype_label","ordersource","WithFPORNot","OLS属性"]
def filt_old(df): pass
def filt(df):
    day = request.args.get('day', 'Today')
    if 'day_label' in df.columns:
        df = df[df['day_label'] == day]
    for col in FILTER_COLS:
        vals=request.args.getlist(col)
        if vals: df=df[df[col].astype(str).isin(vals)]
    return df
def original_filt_skipped(df):
    for col in FILTER_COLS:
        vals=request.args.getlist(col)
        if vals: df=df[df[col].astype(str).isin(vals)]
    return df
def agg(df,dim):
    if df.empty: return []
    return sorted([{"name":str(k),"orders":int(x.ordno.nunique()),"lines":int(x.order_line_key.nunique())} for k,x in df.groupby(dim,dropna=False)],key=lambda r:r["orders"],reverse=True)
def stack(df,dim):
    if df.empty: return {"dims":[],"statuses":[],"orders":[]}
    dims=list(map(str,df[dim].dropna().unique())); sts=list(map(str,df.ordstat_label.dropna().unique()))
    return {"dims":dims,"statuses":sts,"orders":[[int(df[(df[dim].astype(str)==d)&(df.ordstat_label.astype(str)==s)].ordno.nunique()) for d in dims] for s in sts]}

def stack_lines(df,dim):
    if df.empty: return {"dims":[],"statuses":[],"orders":[]}
    dims=list(map(str,df[dim].dropna().unique())); sts=list(map(str,df.ordstat_label.dropna().unique()))
    return {"dims":dims,"statuses":sts,"orders":[[int(df[(df[dim].astype(str)==d)&(df.ordstat_label.astype(str)==s)].order_line_key.nunique()) for d in dims] for s in sts]}

@app.route('/api/options')
def options():
    df=state["df"]
    return jsonify({c:[] if df.empty else sorted(map(str,df[c].dropna().unique())) for c in FILTER_COLS})
@app.route('/api/data')
def api_data():
    raw=state["df"]; df=filt(raw.copy()) if not raw.empty else raw; e=df.empty
    return jsonify({"last_refresh":state["last_refresh"],"error":state["error"],"total_orders":0 if e else int(df.ordno.nunique()),"total_lines":0 if e else int(df.order_line_key.nunique()),"profile":0 if e else round(df.order_line_key.nunique()/df.ordno.nunique(),2),"source":agg(df,"ordersource"),"status":agg(df,"ordstat_label"),"ols":agg(df.drop_duplicates(['ordno','OLS属性']) if not e else df,"OLS属性"),"fp":agg(df.drop_duplicates(['ordno','WithFPORNot']) if not e else df,"WithFPORNot"),"otype":agg(df,"ordtype_label"),"line_source":agg(df.drop_duplicates(['order_line_key','ordersource']) if not e else df,"ordersource"),"line_status":agg(df.drop_duplicates(['order_line_key','ordstat_label']) if not e else df,"ordstat_label"),"line_ols":agg(df.drop_duplicates(['order_line_key','OLS属性']) if not e else df,"OLS属性"),"fp_orders":agg(df.drop_duplicates(['ordno','WithFPORNot']) if not e else df,"WithFPORNot"),"line_fp_orders":agg(df.drop_duplicates(['order_line_key','WithFPORNot']) if not e else df,"WithFPORNot"),"goods_fp_orders":agg(df.drop_duplicates(['ordno','货物FlatPack属性']) if not e else df,"货物FlatPack属性"),"line_goods_fp":agg(df.drop_duplicates(['order_line_key','货物FlatPack属性']) if not e else df,"货物FlatPack属性"),"line_order_fp":agg(df.drop_duplicates(['order_line_key','WithFPORNot']) if not e else df,"WithFPORNot"),"line_otype":agg(df.drop_duplicates(['order_line_key','ordtype_label']) if not e else df,"ordtype_label"),"line_source_status":stack_lines(df,"ordersource"),"line_fp_status":stack_lines(df,"WithFPORNot"),"fp_status":stack(df,"WithFPORNot"),"source_status":stack(df,"ordersource")})

@app.route('/api/trends')
def trends():
    df = state["df"]
    if df.empty: return jsonify({"dates":[], "series_orders":[], "series_lines":[], "total_orders":[], "total_lines":[], "all_categories":[]})
    trend_dims = ['ordersource', 'ordtype_label', 'WithFPORNot', 'OLS属性']
    dim = request.args.get('dim', 'ordersource')
    if dim not in trend_dims:
        dim = 'ordersource'
    # 保留旧 value 参数兼容；新界面按维度分别传递筛选值。
    val = request.args.get('value', '')
    dfc = df.copy()
    dfc['dt'] = dfc['deldate_dt'].dt.strftime('%Y-%m-%d')
    dates = sorted(dfc['dt'].unique())
    res = {"dates": dates, "series_orders": [], "series_lines": [], "all_categories": sorted(dfc[dim].unique().astype(str).tolist())}
    def get_data(sub):
        o = sub.groupby('dt')['ordno'].nunique().reindex(dates, fill_value=0).tolist()
        l = sub.groupby('dt')['order_line_key'].nunique().reindex(dates, fill_value=0).tolist()
        return o, l
    # 全量总趋势始终在筛选前计算，保持原统计口径和日期范围。
    to, tl = get_data(dfc)
    res["total_orders"] = to
    res["total_lines"] = tl
    filtered = dfc
    for col in trend_dims:
        vals = request.args.getlist(col)
        if vals:
            filtered = filtered[filtered[col].astype(str).isin(vals)]
    if val:
        filtered = filtered[filtered[dim].astype(str) == val]
    selected_categories = request.args.getlist(dim)
    categories = [val] if val else (sorted(set(selected_categories)) if selected_categories else sorted(filtered[dim].astype(str).unique()))
    for v in categories:
        o, l = get_data(filtered[filtered[dim].astype(str) == v])
        res["series_orders"].append({"name": str(v), "data": o})
        res["series_lines"].append({"name": str(v), "data": l})
    return jsonify(res)

@app.route('/api/detail')
def detail():
    raw=state["df"]; df=filt(raw.copy()) if not raw.empty else raw
    cols=[c for c in ["ordno","ordstat_label","ordtype_label","ordersource","OLS属性","WithFPORNot","货物FlatPack属性","mha_norm","order_line_count","flatpack_line_count","deldate","deladr","partno","partdsc1","reqquant","mha","routeno","tripno","tripstat"] if c in df]
    return jsonify([] if df.empty else df[cols].head(500).astype(str).to_dict('records'))
HTML="""<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><title>Today Should Dispatch Orders Statistics</title><script src='https://cdn.tailwindcss.com'></script><script src='https://g.alicdn.com/code/lib/echarts/5.4.3/echarts.min.js'></script>
   <style>
   @font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-400.latin.woff2") format("woff2");font-weight:400}
   @font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-700.latin.woff2") format("woff2");font-weight:700}
   @font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Regular.woff2") format("woff2");font-weight:400}
   @font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Bold.woff2") format("woff2");font-weight:700}
   body{font-family:"Noto IKEA","Noto IKEA Chinese",sans-serif}
   </style>
</head><body class='bg-white text-slate-800'><div class='max-w-[1500px] mx-auto px-5'>
<div class='flex gap-6 border-b mb-6 sticky-tabs'>
    <button id='tabDashboard' onclick='switchTab("dashboard")' class='pb-2 px-1 border-b-2 border-emerald-600 text-emerald-600 font-bold'>指定日期看板</button>
    <button id='tabTrend' onclick='switchTab("trend")' class='pb-2 px-1 border-b-2 border-transparent text-slate-500 hover:text-emerald-600'>历史订单趋势统计看板</button>
</div>
<div id='dashboardView'>
<div class='flex justify-between items-center border-b pb-3 mb-4 sticky-dash-header'><div class='flex items-center gap-4 flex-wrap'>
    <h1 id='pageTitle' class='text-xl font-bold'>Today Should Dispatch Orders Statistics</h1>
    <div class='flex bg-slate-100 p-1 rounded-lg'>
        <button id='btnToday' onclick='setDay("Today")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all bg-white shadow-sm text-emerald-700'>今日应发</button>
        <button id='btnTomorrow' onclick='setDay("Tomorrow")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600 hover:text-emerald-600'>次日应发</button>
    </div>
    <div class='flex items-center gap-2 text-sm'>
        <span class='text-slate-500'>历史13天:</span>
        <select id='histSelect' onchange='setDay(this.value)' class='border rounded px-2 py-1 bg-white outline-none focus:ring-2 focus:ring-emerald-500'>
            <option value=''>选择历史日期...</option>
        </select>
    </div>
    </div>
    <div class='flex items-center gap-2'>
        <button onclick='clearFilters()' class='px-3 py-2 border rounded'>清除筛选</button>
        <button id='refreshBtn' onclick='manualRefresh()' class='px-3 py-2 bg-emerald-600 text-white rounded'>刷新</button><span id='refreshTime' style='margin-left:10px;font-size:12px;color:#b91c1c;vertical-align:middle;'></span>
    </div>
</div><div class='grid grid-cols-4 gap-4'><aside class='col-span-1 sticky-sidebar self-start'><div id='slicers' class='space-y-4'></div></aside><main class='col-span-3'><div id='chips' class='flex flex-wrap gap-2 mb-3'></div><div class='grid grid-cols-3 gap-4 mb-4'><div class='card'><div id='k1' class='kpi'></div><div>订单数</div></div><div class='card'><div id='k2' class='kpi'></div><div>订单行数</div></div><div class='card'><div id='k3' class='kpi'></div><div>OrderProfile</div></div></div><div id='err' class='hidden mb-3 p-3 bg-red-100 text-red-700 rounded'></div><div class='space-y-4'><div class='card'><h2>按订单类型 / OrderType</h2><div><h2>订单数/订单行数(按订单类型)</h2><div id='otype' style='height:320px'></div></div></div><div class='card'><h2>按订单来源 / OrderSource</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 OrderSource)</h2><div id='source' style='height:280px'></div><div id='sourceLabels' class='pie-label-box'></div></div><div><h2>订单行数(按 OrderSource)</h2><div id='lineSource' style='height:280px'></div><div id='lineSourceLabels' class='pie-label-box'></div></div></div></div><div class='card'><h2>按订单状态 / OrderStatus</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 OrderStatus)</h2><div id='status' style='height:280px'></div><div id='statusLabels' class='pie-label-box'></div></div><div><h2>订单行数(按 OrderStatus)</h2><div id='lineStatus' style='height:280px'></div><div id='lineStatusLabels' class='pie-label-box'></div></div></div></div><div class='card'><h2>按订单来源和状态 / OrderSource × OrderStatus</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 OrderSource 和 OrderStatus)</h2><div class='text-xs text-slate-500 mb-1'>长分段显示数值；短分段请鼠标悬停查看准确数值和合计</div><div id='sourceStatus' style='height:360px'></div></div><div><h2>订单行数(按 OrderSource 和 OrderStatus)</h2><div class='text-xs text-slate-500 mb-1'>长分段显示订单行数；短分段请鼠标悬停查看准确数值和合计</div><div id='lineSourceStatus' style='height:360px'></div></div></div></div><div class='card'><h2>按单/多订单行订单 / OLS属性</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 OLS属性)</h2><div id='ols' style='height:280px'></div><div id='olsLabels' class='pie-label-box'></div></div><div><h2>订单行数(按 OLS属性)</h2><div id='lineOls' style='height:280px'></div><div id='lineOlsLabels' class='pie-label-box'></div></div></div></div><div class='card'><h2>按订单FlatPack属性 / WithFPORNot</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 WithFPORNot)</h2><div id='fpOrders' style='height:280px'></div><div id='fpOrdersLabels' class='pie-label-box'></div></div><div><h2>订单行数(按 WithFPORNot)</h2><div id='lineFpOrders' style='height:280px'></div><div id='lineFpOrdersLabels' class='pie-label-box'></div></div></div></div><div class='card'><h2>按订单FlatPack属性和状态 / WithFPORNot × OrderStatus</h2><div class='grid grid-cols-2 gap-4'><div><h2>订单数(按 WithFPORNot 和 OrderStatus)</h2><div class='text-xs text-slate-500 mb-1'>长分段显示数值；短分段请鼠标悬停查看准确数值和合计</div><div id='fpStatus' style='height:420px'></div></div><div><h2>订单行数(按 WithFPORNot 和 OrderStatus)</h2><div class='text-xs text-slate-500 mb-1'>长分段显示订单行数；短分段请鼠标悬停查看准确数值和合计</div><div id='lineFpStatus' style='height:420px'></div></div></div></div></div><div class='card mt-4'><div class='flex justify-between items-center mb-2'><h2>当前筛选明细</h2><button onclick='exportExcel()' class='px-3 py-2 bg-blue-600 text-white rounded'>导出Excel</button></div><div class='overflow-auto max-h-[500px] border rounded-lg shadow-inner'><table id='detail' class='min-w-full text-xs border-collapse'></table></div></div></main></div></div>
<div id='trendView' class='hidden'>
    <div class='grid grid-cols-2 gap-6 mb-6'>
        <div class='card'>
            <div class='flex justify-between items-center mb-4'>
                <h2 class='text-lg font-bold text-emerald-700'>总订单量日趋势 (历史14天)</h2>
            </div>
            <div id='chartTotalTrendOrders' style='height:300px'></div>
        </div>
        <div class='card'>
            <div class='flex justify-between items-center mb-4'>
                <h2 class='text-lg font-bold text-blue-700'>总订单行量日趋势 (历史14天)</h2>
            </div>
            <div id='chartTotalTrendLines' style='height:300px'></div>
        </div>
    </div>
    <div class='flex flex-wrap gap-4 mb-6 items-center'>
        <div class='flex bg-slate-100 p-1 rounded-lg'>
            <button id='tDim_ordersource' onclick='setTrendDim("ordersource")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all bg-white shadow-sm text-emerald-700'>OrderSource</button>
            <button id='tDim_ordtype_label' onclick='setTrendDim("ordtype_label")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600'>OrderType</button>
            <button id='tDim_WithFPORNot' onclick='setTrendDim("WithFPORNot")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600'>WithFPORNot</button>
            <button id='tDim_OLS属性' onclick='setTrendDim("OLS属性")' class='px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600'>OLS属性</button>
        </div>
        <div id='trendSubFilters' class='flex flex-wrap gap-2'></div>
    </div>
    <div id='trendFilterChips' class='flex flex-wrap gap-2 mb-4 items-center'></div>
    <div class='grid grid-cols-1 gap-6'>
        <div class='card'>
            <div class='flex justify-between items-center mb-4'>
                <h2 class='text-lg font-bold'>历史趋势 - 订单量 (按分类)</h2>
                <div class='text-xs text-slate-400'>显示各分类唯一订单数 (ordno)</div>
            </div>
            <div id='chartTrendOrders' style='height:400px'></div>
        </div>
        <div class='card'>
            <div class='flex justify-between items-center mb-4'>
                <h2 class='text-lg font-bold'>历史趋势 - 订单行量 (按分类)</h2>
                <div class='text-xs text-slate-400'>显示各分类唯一订单行数 (order_line_key)</div>
            </div>
            <div id='chartTrendLines' style='height:400px'></div>
        </div>
    </div>
</div>
<style>.card{border:1px solid #eee;background:#fff;padding:14px}.card h2{font-weight:700;margin-bottom:8px}.kpi{font-size:34px;font-weight:700}.slicer{border:1px solid #eee;padding:10px}.slicer label{display:block;margin:5px 0}.chip{background:#0f766e;color:white;border-radius:999px;padding:4px 10px}.pie-label-box{font-size:12px;margin-top:4px;display:grid;grid-template-columns:1fr 1fr;gap:2px 12px}.pie-label-item{white-space:nowrap}.pie-label-name{font-weight:600}.pie-label-val{color:#475569}
/* Added for Sticky Layout */
.sticky-tabs { position: sticky; top: 0; z-index: 100; background: white; padding-top: 20px; }
.sticky-dash-header { position: sticky; top: 60px; z-index: 90; background: white; padding-bottom: 12px; border-bottom: 1px solid #eee; margin-bottom: 16px; }
.sticky-sidebar { position: sticky; top: 140px; height: calc(100vh - 160px); overflow-y: auto; padding-right: 10px; }
.sticky-sidebar::-webkit-scrollbar { width: 4px; }
.sticky-sidebar::-webkit-scrollbar-thumb { background: #e2e8f0; border-radius: 4px; }</style><script>

let DATA={},FILTERS={};

let TREND_DIM = 'ordersource', TREND_FILTERS = {}, TREND_REQUEST_ID = 0;
function switchTab(t){
    const d = document.getElementById('dashboardView'), tr = document.getElementById('trendView');
    const td = document.getElementById('tabDashboard'), tt = document.getElementById('tabTrend');
    if(t==='dashboard'){
        d.classList.remove('hidden'); tr.classList.add('hidden');
        td.className = 'pb-2 px-1 border-b-2 border-emerald-600 text-emerald-600 font-bold';
        tt.className = 'pb-2 px-1 border-b-2 border-transparent text-slate-500 hover:text-emerald-600';
    } else {
        d.classList.add('hidden'); tr.classList.remove('hidden');
        tt.className = 'pb-2 px-1 border-b-2 border-emerald-600 text-emerald-600 font-bold';
        td.className = 'pb-2 px-1 border-b-2 border-transparent text-slate-500 hover:text-emerald-600';
        loadTrend();
    }
}
function setTrendDim(dim){
    TREND_DIM = dim; // 切换分类时保留其他维度及当前维度的筛选。
    ['ordersource','ordtype_label','WithFPORNot','OLS属性'].forEach(d => {
        const b = document.getElementById('tDim_'+d);
        if(!b) return;
        if(d===dim){ b.className='px-4 py-1.5 rounded-md text-sm font-medium transition-all bg-white shadow-sm text-emerald-700'; }
        else { b.className='px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600'; }
    });
    loadTrend();
}
async function loadTrend(){
    const requestId = ++TREND_REQUEST_ID;
    const dim = TREND_DIM;
    const params = new URLSearchParams({dim: dim});
    Object.entries(TREND_FILTERS).forEach(([key, values]) => values.forEach(value => params.append(key, value)));
    let res = await (await fetch('/api/trends?' + params.toString())).json();
    // 防止连续切换筛选时较早请求覆盖最新结果。
    if(requestId !== TREND_REQUEST_ID) return;
    renderTrendSubFilters(res.all_categories);
    renderTrendFilterChips();
    renderTrendChart('chartTotalTrendOrders', '总订单量', res.dates, [{name:'总计', data:res.total_orders, areaStyle:{opacity:0.2}, itemStyle:{color:'#059669'}}]);
    renderTrendChart('chartTotalTrendLines', '总订单行量', res.dates, [{name:'总计', data:res.total_lines, areaStyle:{opacity:0.2}, itemStyle:{color:'#2563eb'}}]);
    renderTrendChart('chartTrendOrders', '订单量 (分类)', res.dates, res.series_orders);
    renderTrendChart('chartTrendLines', '订单行量 (分类)', res.dates, res.series_lines);
}
function setTrendValue(value){
    if(value === '') delete TREND_FILTERS[TREND_DIM];
    else TREND_FILTERS[TREND_DIM] = [value];
    loadTrend();
}
function renderTrendSubFilters(names){
    const container = document.getElementById('trendSubFilters');
    container.replaceChildren();
    const selected = TREND_FILTERS[TREND_DIM] || [];
    ['', ...names].forEach(n => {
        const button = document.createElement('button');
        button.textContent = n === '' ? '全部' : n;
        const active = n === '' ? !selected.length : selected.includes(n);
        button.className = 'px-3 py-1 rounded-full text-xs ' + (active ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-600');
        button.onclick = () => setTrendValue(n);
        container.appendChild(button);
    });
}
function renderTrendFilterChips(){
    const container = document.getElementById('trendFilterChips');
    container.replaceChildren();
    const labels = {ordersource:'OrderSource', ordtype_label:'OrderType', WithFPORNot:'WithFPORNot', 'OLS属性':'OLS属性'};
    const hint = document.createElement('span');
    hint.className = 'text-xs text-slate-500';
    hint.textContent = '分类切换保留已选条件；不同维度按“且”交叉筛选。“全部”仅清除当前维度。';
    container.appendChild(hint);
    Object.entries(TREND_FILTERS).forEach(([key, values]) => {
        const button = document.createElement('button');
        button.className = 'chip text-xs';
        button.textContent = labels[key] + ': ' + values.join(' / ') + ' ×';
        button.onclick = () => { delete TREND_FILTERS[key]; loadTrend(); };
        container.appendChild(button);
    });
    if(Object.keys(TREND_FILTERS).length){
        const clear = document.createElement('button');
        clear.className = 'px-3 py-1 rounded-full text-xs bg-slate-100 text-slate-600';
        clear.textContent = '清除全部趋势筛选';
        clear.onclick = () => { TREND_FILTERS = {}; loadTrend(); };
        container.appendChild(clear);
    }
}
function renderTrendChart(id, title, dates, series){
    let c = ec(id);
    c.setOption({
        tooltip: { trigger: 'axis' },
        legend: { top: 0, type: 'scroll' },
        grid: { left: '3%', right: '4%', bottom: '3%', containLabel: true },
        xAxis: { type: 'category', boundaryGap: false, data: dates },
        yAxis: { type: 'value' },
        series: series.map(s => ({
            name: s.name, type: 'line', smooth: true, areaStyle: { opacity: 0.1 },
            data: s.data, symbol: 'circle', symbolSize: 6
        }))
    }, {notMerge: true});
}

async function setDay(day){
    if(!day) return;
    CURRENT_DAY = day;
    const isSpecial = (day === 'Today' || day === 'Tomorrow');
    document.getElementById('pageTitle').innerText = (day === 'Today' ? 'Today' : (day === 'Tomorrow' ? 'Tomorrow' : day)) + ' Should Dispatch Orders Statistics';

    // Update Buttons
    const btnT = document.getElementById('btnToday');
    const btnTm = document.getElementById('btnTomorrow');
    const sel = document.getElementById('histSelect');

    if(day === 'Today'){
        btnT.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all bg-white shadow-sm text-emerald-700';
        btnTm.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600 hover:text-emerald-600';
        sel.value = '';
    } else if(day === 'Tomorrow'){
        btnT.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600 hover:text-emerald-600';
        btnTm.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all bg-white shadow-sm text-emerald-700';
        sel.value = '';
    } else {
        btnT.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600 hover:text-emerald-600';
        btnTm.className = 'px-4 py-1.5 rounded-md text-sm font-medium transition-all text-slate-600 hover:text-emerald-600';
        sel.value = day;
    }

    FILTERS = {}; 
    loadHistoryDates(); loadOptions().then(loadData);
}

async function loadHistoryDates(){
    const dates = await (await fetch('/api/dates')).json();
    const sel = document.getElementById('histSelect');
    // Keep first option
    sel.innerHTML = '<option value="">选择历史日期...</option>';
    dates.reverse().forEach(d => {
        const opt = document.createElement('option');
        opt.value = d;
        opt.innerText = d;
        sel.appendChild(opt);
    });
}

const dims=[['ordtype_label','OrderType'],['ordersource','OrderSource'],['ordstat_label','OrderStatus'],['OLS属性','OLS属性'],['WithFPORNot','WithFPORNot']];let CURRENT_DAY='Today';
function qs(){let p=new URLSearchParams();p.append('day', CURRENT_DAY);Object.entries(FILTERS).forEach(([k,a])=>a.forEach(v=>p.append(k,v)));return p.toString()}function exportExcel(){let url='/api/export?'+qs();window.open(url,'_blank')}function renderLinePieLabels(id,arr){document.getElementById(id).innerHTML=arr.map(x=>`<div class='pie-label-item'><span class='pie-label-name'>${x.name}</span>: <span class='pie-label-val'>${x.lines}</span></div>`).join('')}function renderPieLabels(id,arr){let total=arr.reduce((s,x)=>s+(Number(x.orders)||0),0);document.getElementById(id).innerHTML=arr.map(x=>{let pct=total?((Number(x.orders)||0)*100/total).toFixed(2):'0.00';return `<div class='pie-label-item'><span class='pie-label-name'>${x.name}</span>: <span class='pie-label-val'>${x.orders}</span></div>`}).join('')}function toggle(k,v,checked){FILTERS[k]=FILTERS[k]||[];if(checked){if(!FILTERS[k].includes(v))FILTERS[k].push(v)}else FILTERS[k]=FILTERS[k].filter(x=>x!=v);if(!FILTERS[k].length)delete FILTERS[k];loadData()}function addFilter(k,v){FILTERS[k]=[v];loadOptions().then(loadData)}function clearFilters(){FILTERS={};loadOptions().then(loadData)}function renderChips(){let h='';Object.entries(FILTERS).forEach(([k,a])=>a.forEach(v=>h+=`<span class='chip'>${k}: ${v} <button onclick="FILTERS['${k}']=FILTERS['${k}'].filter(x=>x!='${v}');if(!FILTERS['${k}'].length)delete FILTERS['${k}'];loadOptions().then(loadData)">×</button></span>`));chips.innerHTML=h}
function updateRefreshTime(){
    const now = new Date();
    const Y = now.getFullYear();
    const M = String(now.getMonth() + 1).padStart(2, '0');
    const D = String(now.getDate()).padStart(2, '0');
    const h = String(now.getHours()).padStart(2, '0');
    const m = String(now.getMinutes()).padStart(2, '0');
    const s = String(now.getSeconds()).padStart(2, '0');
    const ts = `${Y}-${M}-${D} ${h}:${m}:${s}`;
    const el = document.getElementById('refreshTime');
    if(el) el.innerText = '最近刷新: ' + ts;
}

async function manualRefresh(){let b=document.getElementById('refreshBtn');let old=b.innerText;b.disabled=true;b.innerText='刷新中...';try{await fetch('/api/refresh',{method:'POST'});await loadOptions();await loadData()}finally{b.disabled=false;b.innerText=old}}async function loadOptions(){let o=await(await fetch('/api/options')).json();slicers.innerHTML=dims.filter(([d,title])=>d!='货物FlatPack属性').map(([d,title])=>`<div class='slicer'><b>${title}</b>${(o[d]||[]).map(x=>`<label><input type='checkbox' ${((FILTERS[d]||[]).includes(x))?'checked':''} onchange="toggle('${d}','${x}',this.checked)"> ${x}</label>`).join('')}</div>`).join('')}function ec(id){let el=document.getElementById(id);echarts.dispose(el);return echarts.init(el)}function pie(id,arr,dim){let c=ec(id);c.setOption({tooltip:{trigger:'item',formatter:function(p){return p.marker+p.name+'<br/>占比: '+p.percent+'%<br/>订单数: '+p.value}},legend:{right:0,type:'scroll'},series:[{type:'pie',radius:'70%',center:['40%','50%'],label:{show:true,formatter:'{d}%',fontSize:11},data:arr.map(x=>({name:x.name,value:x.orders}))}]});c.on('click',p=>addFilter(dim,p.name))}function pieLine(id,arr,dim){let c=ec(id);c.setOption({tooltip:{trigger:'item',formatter:function(p){return p.marker+p.name+'<br/>占比: '+p.percent+'%<br/>订单行数: '+p.value}},legend:{right:0,type:'scroll'},series:[{type:'pie',radius:'70%',center:['40%','50%'],label:{show:true,formatter:'{d}%',fontSize:11},data:arr.map(x=>({name:x.name,value:x.lines}))}]});c.on('click',p=>addFilter(dim,p.name))}function barLine(id,arr,dim){let c=ec(id);c.setOption({tooltip:{trigger:'axis'},legend:{},grid:{left:60,right:20,bottom:45},xAxis:{type:'category',data:arr.map(x=>x.name)},yAxis:{type:'value'},series:[{name:'订单行数',type:'bar',label:{show:true,position:'top'},data:arr.map(x=>x.lines)}]});c.on('click',p=>addFilter(dim,p.name))}function bar(id,arr,dim){
    let c=ec(id);
    const colors = ['#0058a3', '#ffdb00']; // IKEA Blue and Yellow
    c.setOption({
        tooltip: {
            trigger: 'axis',
            axisPointer: { type: 'shadow' },
            backgroundColor: 'rgba(255, 255, 255, 0.9)',
            borderWidth: 0,
            textStyle: { color: '#333' },
            shadowBlur: 10,
            shadowColor: 'rgba(0,0,0,0.1)'
        },
        legend: { top: '5%', textStyle: { color: '#666' } },
        grid: { left: '3%', right: '4%', bottom: '3%', containLabel: true },
        xAxis: { 
            type: 'category', 
            data: arr.map(x=>x.name),
            axisLine: { lineStyle: { color: '#eee' } },
            axisLabel: { color: '#666', fontSize: 11 }
        },
        yAxis: { 
            type: 'value',
            splitLine: { lineStyle: { type: 'dashed', color: '#f0f0f0' } },
            axisLabel: { color: '#999' }
        },
        series: [
            {
                name: '订单数',
                type: 'bar',
                barMaxWidth: 30,
                itemStyle: { 
                    borderRadius: [4, 4, 0, 0],
                    color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                        { offset: 0, color: '#0058a3' },
                        { offset: 1, color: '#004785' }
                    ])
                },
                data: arr.map(x=>x.orders),
                label: { show: true, position: 'top', color: '#0058a3', fontWeight: 'bold' }
            },
            {
                name: '订单行数',
                type: 'bar',
                barMaxWidth: 30,
                itemStyle: { 
                    borderRadius: [4, 4, 0, 0],
                    color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                        { offset: 0, color: '#ffdb00' },
                        { offset: 1, color: '#f2cf00' }
                    ])
                },
                data: arr.map(x=>x.lines),
                label: { show: true, position: 'top', color: '#d4b600', fontWeight: 'bold' }
            }
        ]
    });
    c.on('click',p=>addFilter(dim,p.name))
}function stacked(id,obj,dim){let c=ec(id);c.setOption({tooltip:{trigger:'axis',axisPointer:{type:'shadow'},formatter:function(params){let total=params.reduce((s,p)=>s+(Number(p.value)||0),0);let lines=[params[0].axisValue+' 合计: '+total];params.filter(p=>p.value>0).sort((a,b)=>b.value-a.value).forEach(p=>lines.push(p.marker+p.seriesName+': '+p.value));return lines.join('<br/>')}},legend:{type:'scroll'},grid:{left:190,right:30,bottom:40,top:70,containLabel:false},xAxis:{type:'value'},yAxis:{type:'category',data:obj.dims,axisLabel:{interval:0,width:130,overflow:'break'}},series:obj.statuses.map((s,i)=>({name:s,type:'bar',stack:'t',label:{show:true,position:'inside',color:'#fff',fontSize:10,fontWeight:'bold',formatter:function(p){try{let max=Math.max.apply(null,obj.orders.flat());let width=p.value/max*260;let text=String(p.value);return (p.value>0 && width>text.length*9+14)?text:''}catch(e){return ''}}},data:obj.orders[i]}))});c.on('click',p=>addFilter(dim,p.name))}async function loadData(){renderChips();let d=await(await fetch('/api/data?'+qs())).json();DATA=d;k1.innerText=(d.total_orders/1000).toFixed(3)+' 千';k2.innerText=(d.total_lines/1000).toFixed(3)+' 千';k3.innerText=d.profile||0;let e=err;d.error?(e.classList.remove('hidden'),e.innerText=d.error):e.classList.add('hidden');pie('status',d.status,'ordstat_label');renderPieLabels('statusLabels',d.status);pie('source',d.source,'ordersource');renderPieLabels('sourceLabels',d.source);stacked('sourceStatus',d.source_status,'ordersource');stacked('fpStatus',d.fp_status,'WithFPORNot');pie('ols',d.ols,'OLS属性');renderPieLabels('olsLabels',d.ols);pieLine('lineOls',d.line_ols,'OLS属性');renderLinePieLabels('lineOlsLabels',d.line_ols);pie('fpOrders',d.fp_orders,'WithFPORNot');renderPieLabels('fpOrdersLabels',d.fp_orders);bar('otype',d.otype,'ordtype_label');pieLine('lineSource',d.line_source,'ordersource');renderLinePieLabels('lineSourceLabels',d.line_source);pieLine('lineStatus',d.line_status,'ordstat_label');renderLinePieLabels('lineStatusLabels',d.line_status);pieLine('lineFpOrders',d.line_fp_orders,'WithFPORNot');renderLinePieLabels('lineFpOrdersLabels',d.line_fp_orders);stacked('lineSourceStatus',d.line_source_status,'ordersource');stacked('lineFpStatus',d.line_fp_status,'WithFPORNot');loadDetail();updateRefreshTime()}async function loadDetail(){let rows=await(await fetch('/api/detail?'+qs())).json();if(!rows.length){detail.innerHTML='<tr><td>无数据</td></tr>';return}let cols=Object.keys(rows[0]);detail.innerHTML='<thead><tr>'+cols.map(c=>`<th class='sticky top-0 bg-slate-100 border p-2 z-10 shadow-sm'>${c}</th>`).join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr>'+cols.map(c=>`<td class='border p-2 whitespace-nowrap text-slate-600'>${r[c]}</td>`).join('')+'</tr>').join('')+'</tbody>'}loadHistoryDates(); loadOptions().then(loadData);setInterval(loadData,180000)</script></body></html>"""





@app.route('/api/export')
def export_excel():
    import tempfile, os
    try:
        raw=state["df"]
        df=filt(raw.copy()) if not raw.empty else raw
        cols=[c for c in ["ordno","ordstat_label","ordtype_label","ordersource","OLS属性","WithFPORNot","货物FlatPack属性","mha_norm","order_line_count","flatpack_line_count","deldate","deladr","partno","partdsc1","reqquant","mha","routeno","tripno","tripstat"] if c in df]
        export_df=df[cols].copy() if not df.empty else pd.DataFrame(columns=cols)
        ts=datetime.now().strftime('%Y%m%d_%H%M%S')
        path=os.path.join(tempfile.gettempdir(), f"orders_dashboard_export_{ts}.xlsx")
        export_df.to_excel(path, index=False, sheet_name="Filtered_Detail", engine="openpyxl")
        return send_file(path, as_attachment=True, download_name=f"orders_dashboard_export_{ts}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", max_age=0)
    except Exception as e:
        ts=datetime.now().strftime('%Y%m%d_%H%M%S')
        path=os.path.join(tempfile.gettempdir(), f"orders_dashboard_export_error_{ts}.xlsx")
        pd.DataFrame([{"error":str(e),"solution":"请确认 openpyxl 可用，并查看运行窗口错误信息"}]).to_excel(path, index=False, sheet_name="Export_Error", engine="openpyxl")
        return send_file(path, as_attachment=True, download_name="export_error.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", max_age=0)

@app.route('/api/refresh', methods=['POST'])
def manual_refresh():
    refresh()
    return jsonify({
        "ok": state["error"] == "",
        "last_refresh": state["last_refresh"],
        "error": state["error"]
    })

@app.route('/api/validation')
def validation():
    df=state["df"]
    if df.empty: return jsonify({"rows":0,"distinct_orders":0,"distinct_order_lines":0,"flatpack_goods_rows":0})
    return jsonify({
        "rows": int(len(df)),
        "distinct_orders_by_ordno": int(df["ordno"].nunique()),
        "distinct_order_lines_by_ordno_shortl62": int(df["order_line_key"].nunique()),
        "flatpack_goods_rows_mha_24pf_26pf": int(df["is_flatpack_item"].sum()),
        "pure_flatpack_orders": int(df[df["WithFPORNot"]=="纯 Flat Pack 订单"]["ordno"].nunique()),
        "non_flatpack_orders": int(df[df["WithFPORNot"]=="非 Flat Pack 订单"]["ordno"].nunique()),
        "mixed_flatpack_orders": int(df[df["WithFPORNot"]=="含FlatPack的混合订单"]["ordno"].nunique())
    })


@app.route('/api/dates')
def get_dates():
    df = state["df"]
    if df.empty: return jsonify([])
    # We want a list of dates excluding Today and Tomorrow
    all_dates = sorted(df['day_label'].unique())
    # Identify which ones are date strings (historical)
    hist = [d for d in all_dates if re.match(r'\d{4}-\d{2}-\d{2}', d)]
    return jsonify(hist)

@app.route('/')
def index(): return render_template_string(HTML)
if __name__=='__main__':
    print("正在初始化数据，请稍候...")
    # 在启动 Web 服务和打开浏览器前，先同步执行一次数据刷新，确保首屏加载时已有数据
    refresh()
    if state["error"]:
        print(f"首次数据加载出错: {state['error']}")
    else:
        print(f"数据初始化完成。上次刷新时间: {state['last_refresh']}")

    # 启动后台定时刷新线程
    threading.Thread(target=loop, daemon=True).start()

    url = f"http://{HOST}:{PORT}"
    # 设置一个定时器，在 Flask 启动后打开浏览器
    threading.Timer(1.5, lambda: webbrowser.open(url)).start()

    print(f'正在启动仪表盘服务: {url}')
    # 启动 Flask 服务（阻塞调用）
    app.run(host=HOST, port=PORT, debug=False)