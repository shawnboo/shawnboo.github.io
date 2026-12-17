# -*- coding: utf-8 -*-
# Python 3.10+。双击启动；首次自动安装依赖。密码仅在网页输入。
import os, sys, subprocess, socket, time, webbrowser, traceback
from pathlib import Path
from datetime import datetime, date, timedelta
ENDS=[510]+list(range(540,1441,30))
LABELS=['00:00–08:30']+[f'{(x-30)//60:02d}:{(x-30)%60:02d}–{x//60:02d}:{x%60:02d}' for x in ENDS[1:]]

def routes_for_type(pairs, order_type):
    """根据数据库实际的 (ordtype, deladr) 组合构建联动选项。"""
    allowed={11,12} if order_type=='全部' else ({11} if order_type.startswith('Truck') else {12})
    values=set()
    for code, route in pairs:
        try: code=int(str(code).strip())
        except (ValueError,TypeError): continue
        if code in allowed:values.add(route)
    return sorted(values,key=lambda value:(value is None,'' if value is None else str(value)))

def launch():
    if sys.version_info<(3,10): raise RuntimeError('请安装 Python 3.10 或更新版本')
    root=Path(os.environ.get('LOCALAPPDATA',str(Path.home())))/'WMSDropMonitor'
    root.mkdir(parents=True,exist_ok=True)
    v=root/'venv'; py=v/('Scripts/python.exe' if os.name=='nt' else 'bin/python')
    if not py.exists(): subprocess.check_call([sys.executable,'-m','venv',str(v)])
    test=subprocess.run([str(py),'-c','import streamlit,oracledb,pandas,openpyxl;assert hasattr(streamlit,"fragment")'],capture_output=True)
    if test.returncode:
        print('首次安装依赖，请稍候……',flush=True)
        subprocess.check_call([str(py),'-m','pip','install','streamlit>=1.37,<2','oracledb>=2,<5','pandas>=2,<3','openpyxl>=3.1,<4'])
    with socket.socket() as sock:
        sock.bind(('127.0.0.1',0)); port=sock.getsockname()[1]
    env=os.environ.copy();env['WMS_CHILD']='1'
    logpath=root/('server_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.log')
    with logpath.open('w',encoding='utf-8') as log:
        p=subprocess.Popen([str(py),'-m','streamlit','run',str(Path(__file__).resolve()),'--server.address=127.0.0.1',f'--server.port={port}','--server.headless=true','--browser.gatherUsageStats=false'],env=env,stdout=log,stderr=log)
        try:
            for _ in range(120):
                if p.poll() is not None: raise RuntimeError(f'启动失败，请检查 {logpath}')
                try:
                    with socket.create_connection(('127.0.0.1',port),timeout=.5): break
                except OSError: time.sleep(.5)
            else: raise RuntimeError(f'启动超时，请检查 {logpath}')
            url=f'http://127.0.0.1:{port}';webbrowser.open(url)
            print(f'网页：{url}\n请保持窗口开启。Ctrl+C 停止服务。日志：{logpath}',flush=True)
            p.wait()
        finally:
            if p.poll() is None:p.terminate()

def app():
    import streamlit as st
    import streamlit.components.v1 as components
    import pandas as pd
    import oracledb
    import json,io
    st.set_page_config(page_title='WMS 跌单监控',page_icon='📦',layout='wide')
    st.markdown('<style>@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-400.latin.woff2")}@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Regular.woff2")}body{font-family:"Noto IKEA","Noto IKEA Chinese",sans-serif}div[data-testid="stMetric"]{background:#edf5ff;border-radius:14px;padding:18px}</style>',unsafe_allow_html=True)
    st.title('📦 WMS 订单跌单监控')
    st.caption('SQL1 时间段 · 可选数据库时间口径 · 历史基准不包含当天 · 优化版 v6 · 固定近28天基准')
    with st.sidebar:
        st.header('连接与统计设置')
        dsn=st.text_input('数据库地址',os.getenv('WMS_DB_DSN','dscn085-lx2310.ikea.com:1521/acd085db.ikea.com'))
        user=st.text_input('用户名','')
        password=st.text_input('密码（仅会话内使用）',os.getenv('WMS_DB_PASSWORD',''),type='password')
        client=st.text_input('Oracle Instant Client 目录（可选）',os.getenv('WMS_ORACLE_CLIENT',''),help='旧数据库/旧密码验证器可尝试 Thick 模式。切换模式需重启工具。')
        login_clicked=st.button('连接/登录',type='primary',use_container_width=True)
        wh=st.text_input('仓库 divcode','085').strip()
        clock=st.selectbox('数据库时间口径',['原 SQL：SYSDATE + 8/24','显式北京时间：SYSTIMESTAMP +08:00','数据库原始时间：SYSDATE'],help='默认恢复原 SQL 时间口径。请结合诊断中的三个时间确认，不能盲目重复加8小时。')
        diagnostics=st.checkbox('显示连接与查询诊断',True)
        st.caption('历史窗口固定：昨天为第1天，往前共28个自然日；今天不参与基准。')
        ongoing=st.checkbox('正在进行的时段也参与预警',False,help='直接比较整段均值，不按已过时间折算；默认仅已结束时段预警，避免误报。')
        interval=st.selectbox('自动刷新秒数',[0,60,300,600],index=2,format_func=lambda x:'关闭' if not x else str(x))
        st.info('未来时段显示 0 且不预警；缺单日、缺单时段补零参与平均。')
    # 只有明确点击连接/登录才验证凭证并开启查询；输入框变化不会隐式登录。
    identity=(dsn,user,password,client,wh,clock)
    if st.session_state.get('wms_login_identity') != identity:
        st.session_state.pop('wms_login_identity',None)
        st.session_state.pop('wms_route_options',None)
    if login_clicked:
        st.session_state.pop('wms_login_identity',None)
        if not dsn.strip() or not user.strip() or not password:
            st.sidebar.error('请填写数据库地址、用户名和密码。')
        else:
            try:
                with st.spinner('正在连接数据库并读取运输线路……'):
                    if client and oracledb.is_thin_mode():oracledb.init_oracle_client(lib_dir=client)
                    with oracledb.connect(user=user,password=password,dsn=dsn) as login_con:
                        login_con.call_timeout=120000
                        login_cur=login_con.cursor()
                        clock_sql='SYSDATE+8/24' if clock.startswith('原 SQL') else ("CAST(SYSTIMESTAMP AT TIME ZONE '+08:00' AS DATE)" if clock.startswith('显式') else 'SYSDATE')
                        login_cur.execute(f'SELECT {clock_sql} FROM dual')
                        login_now=login_cur.fetchone()[0]
                        login_start=datetime.combine(login_now.date()-timedelta(days=28),datetime.min.time())
                        login_cur.execute('SELECT DISTINCT ordtype, RTRIM(deladr) FROM Ast085.o04T1 WHERE RTRIM(divcode)=:wh AND ordtype IN (11,12) AND regdate>=:begin AND regdate<=:cut ORDER BY 1,2',wh=wh,begin=login_start,cut=login_now)
                        routes=[tuple(row) for row in login_cur.fetchall()]
                    st.session_state['wms_route_options']=routes
                    st.session_state['wms_login_identity']=identity
                    st.session_state.pop('wms_route_selection',None)
            except Exception as login_error:
                st.session_state.pop('wms_route_options',None)
                st.sidebar.error('连接/登录失败。')
                st.error(str(login_error).replace(password,'***'))
                st.info('检查公司网络/VPN及数据库权限；旧密码验证器可填写 Instant Client 目录后重启。')
    logged_in=st.session_state.get('wms_login_identity')==identity
    if logged_in:st.sidebar.success('已连接/登录')
    else:st.sidebar.caption('尚未连接；修改连接配置后请重新点击连接/登录。')
    # 主页面筛选栏；线路选项取当前仓库最近28天及今天的 Truck/Parcel 数据。
    filter_type,filter_route,filter_baseline=st.columns(3)
    with filter_type:
        typ=st.selectbox('订单类型',['全部','Truck (11)','Parcel (12)'])
    linked_routes=routes_for_type(st.session_state.get('wms_route_options',[]),typ)
    route_options=[('all',None)]+[('value',r) if r is not None else ('null',None) for r in linked_routes]
    def route_label(option):
        if option[0]=='all':return '全部运输线路'
        if option[0]=='null':return '（未填写运输线路）'
        return str(option[1])
    # 切换订单类型后，旧线路若不属于新类型，自动恢复全部；共同线路则保留。
    if st.session_state.get('wms_route_selection',route_options[0]) not in route_options:
        st.session_state.pop('wms_route_selection',None)
    with filter_route:
        route=st.selectbox('运输线路',route_options,format_func=route_label,key='wms_route_selection',disabled=not logged_in)
    with filter_baseline:
        mode=st.selectbox('预警基准',['历史近28天同时段平均','近4周同星期几同时段平均','近7天同时段平均'])
    if not logged_in:
        st.button('立即刷新',disabled=True,help='请先点击左侧连接/登录。')
        st.info('请在左侧填写用户名和密码，并点击「连接/登录」。登录成功后才显示结果；「立即刷新」仅更新已登录的数据。')
        return
    types='11,12' if typ=='全部' else ('11' if typ.startswith('Truck') else '12')
    cond=f'ordtype IN ({types})'
    route_binds={}
    if route[0]=='value':
        cond+=' AND RTRIM(deladr)=:route_value'
        route_binds['route_value']=route[1]
    elif route[0]=='null':
        cond+=' AND RTRIM(deladr) IS NULL'
    case='CASE '+' '.join(f'WHEN regdate<=TRUNC(regdate)+{m}/1440 THEN {i}' for i,m in enumerate(ENDS[:-1]))+' ELSE 31 END'
    measure='COUNT(DISTINCT ordno)'
    @st.fragment(run_every=interval or None)
    def panel():
        st.button('立即刷新',help='重新读取当前筛选条件下的最新订单数据，不执行登录。')
        try:
            if client and oracledb.is_thin_mode():oracledb.init_oracle_client(lib_dir=client)
            with oracledb.connect(user=user,password=password,dsn=dsn) as con:
                con.call_timeout=120000
                cur=con.cursor();cur.arraysize=5000
                cur.execute("SELECT SYSDATE, SYSDATE+8/24, CAST(SYSTIMESTAMP AT TIME ZONE '+08:00' AS DATE), SYS_CONTEXT('USERENV','DB_NAME'), SYS_CONTEXT('USERENV','SERVICE_NAME'), SYS_CONTEXT('USERENV','SESSION_USER') FROM dual")
                sysnow,originalnow,beijingnow,dbname,service,sessionuser=cur.fetchone()
                now=originalnow if clock.startswith('原 SQL') else (beijingnow if clock.startswith('显式') else sysnow)
                today=now.date()
                # 每次刷新同步数据库实际类型/线路组合；变化时重绘主页面筛选栏。
                route_start=datetime.combine(today-timedelta(days=28),datetime.min.time())
                cur.execute('SELECT DISTINCT ordtype, RTRIM(deladr) FROM Ast085.o04T1 WHERE RTRIM(divcode)=:wh AND ordtype IN (11,12) AND regdate>=:begin AND regdate<=:cut ORDER BY 1,2',wh=wh,begin=route_start,cut=now)
                refreshed_pairs=[tuple(row) for row in cur.fetchall()]
                if refreshed_pairs!=st.session_state.get('wms_route_options',[]):
                    st.session_state['wms_route_options']=refreshed_pairs
                    st.rerun(scope='app')
                # 避免 CHAR 列的尾部补空格与 VARCHAR2 绑定参数直接比较造成不匹配。
                # 仅去尾部空格，保留仓库代码前导零；所有用户输入仍使用绑定参数。
                wh_pred='RTRIM(divcode)=:wh'
                cur.execute(f'SELECT COUNT(*), MIN(regdate), MAX(regdate), MIN(CASE WHEN regdate<=:cut THEN TRUNC(regdate) END) FROM Ast085.o04T1 WHERE {wh_pred} AND {cond}',wh=wh,cut=now,**route_binds)
                matched,minreg,maxreg,first=cur.fetchone()
                if diagnostics or first is None:
                    with st.expander('连接与查询诊断（可复制用于排查）',expanded=first is None):
                        info={'数据库':dbname,'服务':service,'登录用户':sessionuser,'仓库参数':repr(wh),'订单类型':types,'运输线路':route_label(route),'数据库 SYSDATE':str(sysnow),'原 SQL SYSDATE+8/24':str(originalnow),'显式北京时间':str(beijingnow),'本次采用时间':str(now),'去尾空格后匹配记录数（不限制日期）':int(matched),'最早 regdate':str(minreg),'最新 regdate':str(maxreg),'本次截止前最早日期':str(first)}
                        # 原版绑定条件与修复条件的直接对照，不自动更换仓库或订单类型。
                        try:
                            cur.execute(f'SELECT COUNT(*) FROM Ast085.o04T1 WHERE divcode=:wh AND {cond}',wh=wh,**route_binds)
                            oldcount=cur.fetchone()[0];info['旧版直接绑定匹配记录数']=int(oldcount)
                            if oldcount==0 and matched>0:st.success('已定位：直接绑定仓库参数匹配不到记录，去除数据库列尾部空格后已恢复匹配。')
                        except Exception as diagnostic_error:
                            info['绑定对照查询错误']=str(diagnostic_error).replace(password,'***')
                        st.json(info)
                        # 元数据为诊断信息，不作为必要条件，权限不足时主查询仍可继续。
                        try:
                            cur.execute("SELECT COLUMN_NAME,DATA_TYPE,DATA_LENGTH FROM ALL_TAB_COLUMNS WHERE OWNER='AST085' AND TABLE_NAME='O04T1' AND COLUMN_NAME IN ('DIVCODE','ORDTYPE','REGDATE') ORDER BY COLUMN_ID")
                            st.dataframe(pd.DataFrame(cur.fetchall(),columns=['字段','数据类型','长度']),hide_index=True)
                        except Exception:st.caption('字段元数据不可读取，不影响主查询。')
                        if not matched:
                            # 有限样本避免无条件全表扫描；不是完整仓库列表。
                            cur.execute('SELECT divcode,ordtype,regdate FROM Ast085.o04T1 WHERE ROWNUM<=30')
                            preview=cur.fetchall()
                            st.caption('表中最多30条样本，仅用于确认仓库和订单类型，不代表最新数据或完整列表。')
                            st.dataframe(pd.DataFrame([[repr(a),repr(b),c] for a,b,c in preview],columns=['divcode 原始表示','ordtype 原始表示','regdate']),hide_index=True)
                if first is None:
                    if matched:
                        st.error('匹配到订单，但所有有效 regdate 都晚于当前采用的截止时间，或 regdate 全为空。请查看诊断并确认时间口径；未自动移动截止时间。')
                    else:
                        st.error('连接成功，但指定仓库、订单类型与运输线路没有匹配记录。请查看数据库/服务、字段类型和样本。未自动切换仓库，避免展示错误数据。')
                    return
                available=first.date();start=today-timedelta(days=28)
                # 固定自然日窗口，不能由最早记录日决定样本长度。
                # 保留零单日期，因此28天、4天、7天基准样本数保持稳定。
                if start>today:st.error('统计起始日不能晚于今天。');return
                cur.execute(f'SELECT TRUNC(regdate), {case}, {measure} FROM Ast085.o04T1 WHERE {wh_pred} AND {cond} AND regdate>=:begin AND regdate<=:cut GROUP BY TRUNC(regdate), {case}',wh=wh,begin=datetime.combine(start,datetime.min.time()),cut=now,**route_binds)
                rows=cur.fetchall()
            raw=pd.DataFrame(rows,columns=['day','slot','qty']);days=pd.date_range(start,today)
            if raw.empty:grid=pd.DataFrame(0,index=days,columns=range(32))
            else:
                raw['day']=pd.to_datetime(raw['day'])
                grid=raw.pivot(index='day',columns='slot',values='qty').reindex(index=days,columns=range(32)).fillna(0).astype('int64')
            hist=grid.loc[grid.index<pd.Timestamp(today)];sample=hist;expected=28
            if mode.startswith('近4'):
                sample=hist.loc[(hist.index>=pd.Timestamp(today-timedelta(days=28)))&(hist.index.dayofweek==today.weekday())];expected=4
            elif mode.startswith('近7'):
                sample=hist.loc[hist.index>=pd.Timestamp(today-timedelta(days=7))];expected=7
            avg=sample.mean() if len(sample) else pd.Series(float('nan'),index=range(32))
            if expected and len(sample)<expected:st.warning(f'历史不足：基准实际 {len(sample)} 天，目标 {expected} 天。请检查历史数据覆盖情况。')
            sec=now.hour*3600+now.minute*60+now.second
            values=grid.loc[pd.Timestamp(today)].copy();result=[];colors=[]
            palette={'红色预警':'#ef4444','黄色预警':'#eab308','绿色正常':'#22c55e','进行中，不预警':'#60a5fa','未开始':'#94a3b8','无历史基准':'#94a3b8'}
            for i,end in enumerate(ENDS):
                begin=0 if i==0 else ENDS[i-1]*60
                future=(i>0 and sec<=begin);done=sec>=end*60
                phase='未开始' if future else ('已结束' if done else '进行中')
                n=0 if future else int(values[i]);values[i]=n;b=avg[i]
                ratio=n/b if pd.notna(b) and b>0 else None
                if future:status='未开始'
                elif not done and not ongoing:status='进行中，不预警'
                elif pd.isna(b):status='无历史基准'
                elif ratio is not None and ratio<.6:status='红色预警'
                elif ratio is not None and ratio<.8:status='黄色预警'
                else:status='绿色正常'
                result.append([LABELS[i],phase,n,round(b,2) if pd.notna(b) else None,f'{ratio:.1%}' if ratio is not None else '—',status]);colors.append(palette[status])
            df=pd.DataFrame(result,columns=['时段','时段状态','今日跌单量','历史平均','达成率','预警'])
            st.caption(f'数据截止 {now:%Y-%m-%d %H:%M:%S} | 时间口径：{clock} | 最早可用日 {available} | 本次起始日 {start} | 运输线路：{route_label(route)} | 基准 {len(sample)} 天')
            a,b,c,d=st.columns(4);a.metric('今日跌单量',f'{int(values.sum()):,}');b.metric('红色预警',int((df['预警']=='红色预警').sum()));c.metric('黄色预警',int((df['预警']=='黄色预警').sum()));d.metric('基准天数',len(sample))
            opt={'textStyle':{'fontFamily':'Noto IKEA'},'tooltip':{'trigger':'axis'},'legend':{'data':['今日跌单量','历史平均']},'grid':{'left':60,'right':20,'bottom':95},'xAxis':{'type':'category','data':LABELS,'axisLabel':{'rotate':50}},'yAxis':{'type':'value'},'series':[{'name':'今日跌单量','type':'bar','data':[{'value':int(v),'itemStyle':{'color':colors[i]}} for i,v in enumerate(values)]},{'name':'历史平均','type':'bar','data':[round(float(v),2) if pd.notna(v) else None for v in avg],'itemStyle':{'color':'#9ca3af'}}]}
            components.html('<script src="https://g.alicdn.com/code/lib/echarts/5.4.3/echarts.min.js"></script><div id="c" style="height:390px"></div><script>if(window.echarts){let c=echarts.init(document.getElementById("c"));c.setOption('+json.dumps(opt,ensure_ascii=False)+');window.addEventListener("resize",()=>c.resize());}else{document.getElementById("c").textContent="图表资源加载失败，请查看数据表"}</script>',height=410)
            t1,t2,t3=st.tabs(['今日监控','历史查询','说明与 Excel 导出'])
            with t1:
                bg={'红色预警':'#fee2e2','黄色预警':'#fef9c3','绿色正常':'#dcfce7','进行中，不预警':'#dbeafe'}
                st.dataframe(df.style.apply(lambda r:['background-color:'+bg.get(r['预警'],'#f1f5f9')+';color:#0f172a']*len(r),axis=1).format({'历史平均':'{:.0f}'},na_rep='—'),hide_index=True,use_container_width=True,height=650)
            with t2:
                l,r=st.columns(2)
                with l:hs=st.date_input('查看起日',max(start,today-timedelta(days=28)),min_value=start,max_value=today,key=f'hs_{start}_{today}')
                with r:he=st.date_input('查看止日',today,min_value=start,max_value=today,key=f'he_{start}_{today}')
                if hs>he:st.warning('起日不能晚于止日');selected=grid.iloc[0:0].copy()
                else:selected=grid.loc[pd.Timestamp(hs):pd.Timestamp(he)].copy()
                def export_table(x):
                    x=x.copy();x.columns=LABELS;x.insert(0,'每日合计',x.sum(axis=1));x.index=x.index.strftime('%Y-%m-%d');x.index.name='跌单日期';return x
                selected=export_table(selected)
                st.dataframe(selected,use_container_width=True,height=600)
            with t3:
                st.markdown('- 红色：<60%；黄色：≥60% 且 <80%；绿色：≥80%。基准为 0 时不预警。无历史为灰色。\n- 默认仅已结束时段预警；未来时段固定 0，不预警。进行中预警可选，直接比较整段均值，不折算。\n- 近28天：昨天为第1天，至前28天，共28个自然日；近7天：昨天起往前7个自然日；近4周：前7、14、21、28天。今天不参与基准。\n- 28天窗口内缺单日期和时段补0参与平均；更早的残留记录不参与统计。请确认最近28天数据完整。\n- 默认恢复原 SQL 的 SYSDATE+8/24；也可选择显式北京时间或数据库原始时间。regdate 必须与所选截止时间处于同一时间口径，如实际存 UTC 请确认并调整。\n- 首段包含00:00至08:30，之后为左开右闭；08:30:00属于首段、09:00:00属于上一段。32段按 SQL1 时间顺序。\n- 同订单跨时段分别计数。运输线路筛选同时作用于今日数据、历史数据和历史平均值；全部线路不限制 deladr。\n- 刷新直接重查数据库，失败不展示旧结果冒充新数据；密码不写入脚本。')
                buf=io.BytesIO()
                with pd.ExcelWriter(buf,engine='openpyxl') as writer:
                    df.to_excel(writer,index=False,sheet_name='今日监控');selected.to_excel(writer,sheet_name='所选历史');export_table(grid).to_excel(writer,sheet_name='全部已加载历史');pd.DataFrame({'样本日期':sample.index.strftime('%Y-%m-%d')}).to_excel(writer,index=False,sheet_name='基准样本')
                st.download_button('下载 Excel',buf.getvalue(),file_name=f'WMS_{today}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        except Exception as e:
            st.error('本次刷新失败，未生成有效监控数据。');st.code(str(e).replace(password,'***'))
            st.info('检查公司网络/VPN、数据库地址和权限。DPY-3015 或旧数据库请安装 Oracle Instant Client，填写目录并重启。查询超时为120秒，统计窗口已限制为近28天；如仍超时请联系 DBA 优化索引。')
    panel()

if __name__=='__main__':
    if os.getenv('WMS_CHILD')=='1':app()
    else:
        try:launch()
        except KeyboardInterrupt:pass
        except Exception:
            traceback.print_exc()
            try:input('启动失败，按回车退出……')
            except (EOFError,OSError):pass
