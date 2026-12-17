# -*- coding: utf-8 -*-
"""Oracle / MySQL / MariaDB 元数据与 SQL 综合工具（单文件）
主基础：用户原附件 oracle_metadata_sql_tool_chinese.py。
保留：点击钻取、Owner/表统计、完整716条Astro别名、双向外键、候选关系、
SELECT/WITH查询、限制/全量行数、CSV/XLSX、可复用SQL历史、环境配置与双击启动。
融合：表/视图/物化视图/同义词/序列/索引/触发器/过程/函数/包/类型，
多Schema批量元数据、COMMENT与来源标记、关键词检索、原始DDL优先与降级、Markdown导出。
安全：本机服务、会话连接、不持久化密码、不跨用户共享连接、历史默认内存。
历史SQLite持久化为用户主动启用的运行时操作，可选兼容原历史数据库。
限制：ALL_*仅覆盖账号可见对象；业务别名非数据库验证；候选关联非真实外键。
SQL校验与READ ONLY事务不保证自治事务/用户函数/外部副作用安全，请使用最小权限账号。
优化：Owner仅基本清单；字段/约束/索引/依赖按当前对象和当前标签页加载；
关键词检索按需查询命中项；导出只补齐所选对象，批量上限900个名称。
分页：25/50/100/所有，显示总页数、当前页与对象范围，缩小结果后自动纠正页码。
别名：删除无效的Schema选择控件，静态716条字典不变，业务解释默认仅用于AST085。
需要Python3.10+与Streamlit1.55+。双击（Python关联）或 python 本脚本.py。
也可 python -m streamlit run 本脚本.py；手动安装：
pip install "streamlit>=1.55,<2" pandas "oracledb>=2.5,<5" python-dotenv openpyxl
关闭浏览器不停止服务；关闭启动终端/Ctrl+C停止。

新增数据库：MySQL 5.7/8.x、MariaDB 10.3+（目标版本，部署权限/版本差异需实测）。
MySQL/MariaDB 使用 PyMySQL[rsa]；OWNER=数据库/Schema，原生 INFORMATION_SCHEMA/SHOW CREATE。
不模拟 Oracle 的物化视图、同义词、包、类型体等不存在的原生对象。
MySQL 索引以 [表名,索引名] 唯一标识；SHOW CREATE TABLE 是完整索引选项的原始来源。
MySQL 默认 TLS/CA/主机名校验；无 TLS 环境须显式关闭，不自动降级。
数据库连接、SQL 方言、LIMIT、:name JSON绑定变量和只读事务按数据库分派。
Oracle 原功能、按需加载、双按钮业务说明、分页、历史与自动/手动刷新保留。
安装新增依赖：pip install "PyMySQL[rsa]>=1.1,<2"。不同数据库 SQL 不自动翻译。
"""


# 双击启动入口：放在业务依赖导入之前，避免普通 Python 直接执行 Streamlit 页面。
import sys
from pathlib import Path

def _inside_streamlit():
    if "--oracle-web-child" in sys.argv:
        return True
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx(suppress_warning=True) is not None
    except ImportError:
        return False

def _launch_web():
    import importlib.util
    import socket
    import subprocess
    import threading
    import time
    import webbrowser
    import http.client

    if sys.version_info < (3, 10):
        raise RuntimeError("请使用 Python 3.10 或更高版本。")
    app = Path(__file__).resolve()
    missing = [name for name in ("streamlit", "pandas", "oracledb", "dotenv", "openpyxl", "pymysql")
               if importlib.util.find_spec(name) is None]
    from importlib.metadata import version
    for package, minimum in (("streamlit", (1, 55)), ("oracledb", (2, 5)), ("PyMySQL", (1, 1))):
        if ("pymysql" if package=="PyMySQL" else package) not in missing:
            try:
                numbers=tuple(int(x) for x in __import__("re").findall(r"\d+", version(package))[:2])
                if numbers < minimum: missing.append("pymysql" if package=="PyMySQL" else package)
            except Exception: pass
    if importlib.util.find_spec("cryptography") is None and "pymysql" not in missing:
        missing.append("pymysql")  # Install the rsa extra, not credentials.
    if missing:
        packages = {"dotenv": "python-dotenv"}
        message = "首次启动需安装依赖：" + ", ".join(missing) + "。是否允许通过当前 Python 环境的 pip 安装？"
        try:
            import tkinter as tk
            from tkinter import messagebox
            root=tk.Tk();root.withdraw(); consent=messagebox.askyesno("安装依赖",message);root.destroy()
        except Exception:
            consent=input(message+" [y/N] ").lower()=="y"
        if not consent: return 1
        executable = sys.executable
        if executable.lower().endswith("pythonw.exe"):
            executable = str(Path(executable).with_name("python.exe"))
        specs = {"streamlit":"streamlit>=1.55,<2", "oracledb":"oracledb>=2.5,<5", "pymysql":"PyMySQL[rsa]>=1.1,<2"}
        subprocess.check_call([executable,"-m","pip","install"]+[specs.get(n,packages.get(n,n)) for n in missing])

    # 从 8501 起寻找空闲端口；不接管其他应用的服务。
    port = None
    for candidate in range(8501, 8601):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            try:
                sock.bind(("127.0.0.1", candidate))
                port = candidate
                break
            except OSError:
                continue
    if port is None:
        print("8501–8600 端口均被占用，请关闭不必要的服务后重试。")
        return 1
    url = f"http://127.0.0.1:{port}"
    executable=sys.executable
    if executable.lower().endswith("pythonw.exe"):
        executable=str(Path(executable).with_name("python.exe"))
    command = [executable, "-m", "streamlit", "run", str(app),
               "--server.address=127.0.0.1", f"--server.port={port}",
               "--server.headless=true", "--server.fileWatcherType=none", "--browser.gatherUsageStats=false",
               "--", "--oracle-web-child"]
    print("正在启动数据库网页工具……")
    print("网页地址：", url)
    print("请保留此窗口；按 Ctrl+C 停止服务。关闭浏览器标签页不会停止服务。")
    env = dict(__import__("os").environ, STREAMLIT_BROWSER_GATHER_USAGE_STATS="false", PYTHONDONTWRITEBYTECODE="1")
    child = subprocess.Popen(command, env=env)

    def open_when_ready():
        deadline = time.monotonic() + 90
        while child.poll() is None and time.monotonic() < deadline:
            conn = http.client.HTTPConnection("127.0.0.1", port, timeout=1)
            try:
                conn.request("GET", "/_stcore/health")
                response = conn.getresponse()
                if response.status == 200 and response.read().strip() == b"ok":
                    try:
                        opened = webbrowser.open(url, new=2)
                    except Exception:
                        opened = False
                    if not opened:
                        print("未能自动打开浏览器，请手动访问：", url)
                    return
            except (OSError, http.client.HTTPException):
                pass
            finally:
                conn.close()
            time.sleep(0.4)
        if child.poll() is None:
            print("服务启动较慢，请查看窗口中的日志，稍后手动访问：", url)

    threading.Thread(target=open_when_ready, daemon=True).start()
    try:
        return child.wait()
    except KeyboardInterrupt:
        print("正在停止服务……")
        return 0
    finally:
        if child.poll() is None:
            child.terminate()
            try:
                child.wait(timeout=8)
            except subprocess.TimeoutExpired:
                child.kill()
                child.wait()

if __name__ == "__main__" and not _inside_streamlit():
    try:
        raise SystemExit(_launch_web())
    except Exception as exc:
        print("启动失败：", exc)
        try:
            input("按回车键退出……")
        except (EOFError, RuntimeError):
            pass
        raise SystemExit(1)



import os,re,sqlite3,json,math,hashlib,time
from datetime import datetime,timezone,timedelta
from collections import defaultdict,Counter
from io import BytesIO
import pandas as pd
import streamlit as st
import oracledb
from dotenv import load_dotenv
load_dotenv(dotenv_path=Path(__file__).resolve().with_name('.env'),override=False)
DEFAULT_HOST=os.getenv('ORACLE_HOST','dscn085-lx2310.ikea.com')
try:DEFAULT_PORT=int(os.getenv('ORACLE_PORT','1521'))
except ValueError:DEFAULT_PORT=1521
DEFAULT_SERVICE_NAME=os.getenv('ORACLE_SERVICE_NAME','acd085db.ikea.com')
DEFAULT_USER=os.getenv('ORACLE_USER','')
DEFAULT_MAX_ROWS=1000


def _oracle_alias_for_table(owner,table_name):
    # The alias page is a static dictionary. Apply meanings only to AST085,
    # not to unrelated schemas with coincidentally identical table names.
    return AST085_TABLE_ALIAS.get(str(table_name).upper(),'') if owner=='AST085' else ''



def add_table_alias(df,owner_col='OWNER',table_col='TABLE_NAME'):
    if df is None or df.empty or table_col not in df.columns:return df
    result=df.copy();result['TABLE_ALIAS']=[alias_for_table(r.get(owner_col,''),r[table_col]) for r in result.to_dict('records')]
    cols=list(result.columns);cols.remove('TABLE_ALIAS');cols.insert(cols.index(table_col)+1,'TABLE_ALIAS')
    return result[cols]


def get_connection():
    if 'conn' not in st.session_state:raise RuntimeError('请先登录数据库。')
    return st.session_state['conn']


def run_query(sql,params=None):
    with get_connection().cursor() as c:
        c.arraysize=1000;c.execute(sql,params or {})
        names=[d[0] for d in c.description]
        values=[[v.read() if hasattr(v,'read') else v for v in row] for row in c]
        return pd.DataFrame(values,columns=names)


def memo_query(key,function,*args):
    cache=st.session_state.setdefault('detail_cache',{})
    if key not in cache:cache[key]=function(*args)
    return cache[key]


def safe_spreadsheet_value(value):
    if isinstance(value,str):
        value=re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',value)
        if value.lstrip().startswith(('=','+','-','@')):return "'"+value
    if isinstance(value,(bytes,bytearray)):return bytes(value).hex()
    if isinstance(value,(dict,list,tuple)):return json.dumps(value,ensure_ascii=False,default=str)
    return value


def prepare_export_df(df):
    result=df.copy()
    for column in result.columns:
        result[column]=result[column].map(safe_spreadsheet_value)
        if isinstance(result[column].dtype,pd.DatetimeTZDtype):result[column]=result[column].astype(str)
    result.columns=[safe_spreadsheet_value(str(c)) for c in result.columns]
    return result


def dataframe_to_xlsx_bytes(df,sheet_name='Sheet1'):
    safe=prepare_export_df(df)
    for column in safe.columns:
        if any(isinstance(v,str) and len(v)>32767 for v in safe[column]):raise ValueError('单元格超过 Excel 32767 字符限制，请下载 CSV；XLSX 不会静默截断。')
    if len(safe.columns)>16384:raise ValueError('列数超过 Excel 限制，请使用 CSV。')
    output=BytesIO();base=re.sub(r'[\[\]:*?/\\]','_',str(sheet_name))[:25] or 'Result';chunk=1048575
    with pd.ExcelWriter(output,engine='openpyxl') as writer:
        for i in range(max(1,math.ceil(len(safe)/chunk))):
            name=(base if len(safe)<=chunk else f'{base}_{i+1}')[:31]
            safe.iloc[i*chunk:(i+1)*chunk].to_excel(writer,index=False,sheet_name=name)
    return output.getvalue()


def download_df_button(df,filename,label='下载',key=None):
    base=filename.rsplit('.',1)[0] if '.' in filename else filename;key=key or base
    export=prepare_export_df(df);left,right=st.columns(2)
    left.download_button(label+' CSV',export.to_csv(index=False).encode('utf-8-sig'),file_name=base+'.csv',mime='text/csv',key=key+'_csv')
    signature=(key,len(df),tuple(map(str,df.columns)),int(pd.util.hash_pandas_object(df.astype(str),index=True).sum()))
    cache=st.session_state.setdefault('xlsx_cache',{})
    if right.button('生成 '+label+' XLSX',key=key+'_make_xlsx'):
        try:cache[key]=(signature,dataframe_to_xlsx_bytes(df,base))
        except Exception as e:right.warning(str(e))
    if key in cache and cache[key][0]==signature:right.download_button(label+' XLSX',cache[key][1],file_name=base+'.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=key+'_xlsx')


def display_df(df,name,key):
    if df.empty:st.caption('无可见记录（也可能没有相应对象或权限）。')
    st.dataframe(df,use_container_width=True,hide_index=True);download_df_button(df,name,key=key)


def select_row(df,key,id_col):
    if df.empty:st.info('没有匹配记录。');return None
    signature=hashlib.sha256(df.astype(str).to_csv(index=False).encode()).hexdigest()[:12]
    event=st.dataframe(df,use_container_width=True,hide_index=True,height=350,on_select='rerun',selection_mode='single-row',key=key+'_'+signature)
    if event.selection.rows:return df.iloc[event.selection.rows[0]].to_dict()
    return None


def sql_tokens(sql):
    result=[];i=0;n=len(sql)
    while i<n:
        start=i;ch=sql[i]
        if ch.isspace():i+=1;continue
        if sql.startswith('--',i):
            end=sql.find('\n',i);i=n if end<0 else end+1;continue
        if sql.startswith('/*',i):
            end=sql.find('*/',i+2)
            if end<0:raise ValueError('块注释未闭合。')
            i=end+2;continue
        if ch in 'qQ' and i+2<n and sql[i+1]=="'":
            delimiter=sql[i+2];closer={'[':']','{':'}','(':')','<':'>'}.get(delimiter,delimiter)
            end=sql.find(closer+"'",i+3)
            if end<0:raise ValueError('Oracle q 引号字符串未闭合。')
            i=end+2;result.append(('STRING',sql[start:i],start,i));continue
        if ch in ('\'', '"'):
            quote=ch;i+=1;value=''
            while i<n:
                if sql[i]==quote:
                    if i+1<n and sql[i+1]==quote:value+=quote;i+=2;continue
                    i+=1;break
                value+=sql[i];i+=1
            else:raise ValueError('字符串或标识符引号未闭合。')
            result.append(('STRING' if quote=="'" else 'IDENT',value,start,i));continue
        if ch.isalpha() or ch in '_$#':
            i+=1
            while i<n and (sql[i].isalnum() or sql[i] in '_$#'):i+=1
            result.append(('WORD',sql[start:i].upper(),start,i));continue
        result.append(('SYMBOL',ch,start,i+1));i+=1
    return result


def _oracle_validate_sql(sql):
    try:tokens=sql_tokens(sql)
    except ValueError as e:return False,str(e),''
    if not tokens:return False,'SQL 为空。',''
    if tokens[0][0]!='WORD' or tokens[0][1] not in ('SELECT','WITH'):return False,'仅允许 SELECT 或 WITH ... SELECT 查询。',''
    semis=[i for i,t in enumerate(tokens) if t[0]=='SYMBOL' and t[1]==';']
    if semis and semis!=[len(tokens)-1]:return False,'不允许多语句或内嵌 PL/SQL。',''
    forbidden={'INSERT','UPDATE','DELETE','DROP','ALTER','TRUNCATE','MERGE','CREATE','GRANT','REVOKE','COMMIT','ROLLBACK','EXECUTE','EXEC','CALL','BEGIN','DECLARE','FUNCTION','PROCEDURE','LOCK','INTO','SAVEPOINT','SET','PRAGMA'}
    for kind,value,_,_ in tokens:
        upper=value.upper()
        if kind=='WORD' and upper in forbidden:return False,f'不允许关键字 {upper}。',''
        if kind in ('WORD','IDENT') and (upper in ('NEXTVAL','CURRVAL') or upper.startswith(('DBMS_','UTL_'))):return False,f'不允许序列状态访问或系统包调用：{upper}。',''
    if not any(t[0]=='WORD' and t[1]=='SELECT' for t in tokens):return False,'WITH 后必须包含 SELECT。',''
    normalized=sql
    if semis:
        pos=tokens[-1][2];normalized=sql[:pos]+sql[pos+1:]
    return True,'OK',normalized.strip()


def is_safe_select(sql):
    ok,msg,_=validate_sql(sql);return ok,msg


def add_rownum_limit(sql,max_rows):return f'SELECT * FROM (\n{sql}\n) WHERE ROWNUM <= {int(max_rows)}'


def unique_column_names(description):
    used=set();result=[]
    for d in description:
        base=str(d[0]);name=base;i=2
        while name in used:name=f'{base}_{i}';i+=1
        used.add(name);result.append(name)
    return result


def _oracle_execute_user_sql(sql,limit,progress):
    conn=get_connection();frames=[];count=0;started=time.monotonic();conn.rollback()
    try:
        with conn.cursor() as c:
            c.execute('SET TRANSACTION READ ONLY');c.arraysize=1000
            c.execute(add_rownum_limit(sql,limit) if limit else sql,st.session_state.get('run_binds',{}))
            names=unique_column_names(c.description)
            while True:
                batch=c.fetchmany(1000)
                if not batch:break
                converted=[[v.read() if hasattr(v,'read') else bytes(v).hex() if isinstance(v,(bytes,bytearray)) else v for v in row] for row in batch]
                frames.append(pd.DataFrame(converted,columns=names));count+=len(batch)
                progress.caption(f'已读取 {count:,} 行 · {time.monotonic()-started:.1f} 秒')
            df=pd.concat(frames,ignore_index=True) if frames else pd.DataFrame(columns=names)
        return df,time.monotonic()-started
    finally:conn.rollback()


def history_path():return Path(st.session_state.get('history_path',str(Path.home()/'.oracle_metadata_tool'/'query_history.db'))).expanduser()


def init_history_db():
    path=history_path();path.parent.mkdir(parents=True,exist_ok=True)
    with sqlite3.connect(str(path)) as conn:
        conn.execute('CREATE TABLE IF NOT EXISTS query_history (id INTEGER PRIMARY KEY AUTOINCREMENT,executed_at TEXT NOT NULL,connection_user TEXT,sql_text TEXT NOT NULL,success INTEGER NOT NULL,row_count INTEGER,error_message TEXT)')
        existing={r[1] for r in conn.execute('PRAGMA table_info(query_history)')}
        for column in ('connection_user','connection_dsn','result_mode'):
            if column not in existing:conn.execute('ALTER TABLE query_history ADD COLUMN '+column+' TEXT')


def save_query_history(sql_text,success,row_count=None,error_message=None,result_mode=''):
    info=st.session_state.get('info',{})
    record={'executed_at':datetime.now().astimezone().isoformat(timespec='seconds'),'connection_user':info.get('user',''),'connection_dsn':info.get('dsn',''),'sql_text':sql_text,'success':int(success),'row_count':row_count,'error_message':error_message,'result_mode':result_mode}
    records=st.session_state.setdefault('history',[]);record['id']=max([r['id'] for r in records],default=0)+1;records.append(record)
    if st.session_state.get('persist_history'):
        try:
            init_history_db()
            with sqlite3.connect(str(history_path())) as conn:
                cols=[c for c in record if c!='id'];conn.execute('INSERT INTO query_history ('+','.join(cols)+') VALUES ('+','.join('?' for c in cols)+')',[record[c] for c in cols])
        except Exception as e:st.warning('历史已保存在会话，但磁盘保存失败：'+str(e))


def load_query_history(limit=200):
    if st.session_state.get('persist_history'):
        init_history_db()
        with sqlite3.connect(str(history_path())) as conn:return pd.read_sql_query('SELECT * FROM query_history ORDER BY id DESC LIMIT ?',conn,params=(int(limit),))
    return pd.DataFrame(list(reversed(st.session_state.get('history',[])))[:int(limit)])


def _oracle_schema_summary():
    return run_query("SELECT O.OWNER,NVL(T.TABLE_COUNT,0) TABLE_COUNT,O.VIEW_COUNT,O.MVIEW_COUNT,O.OBJECT_COUNT FROM (SELECT OWNER,SUM(CASE WHEN OBJECT_TYPE='VIEW' THEN 1 ELSE 0 END) VIEW_COUNT,SUM(CASE WHEN OBJECT_TYPE='MATERIALIZED VIEW' THEN 1 ELSE 0 END) MVIEW_COUNT,COUNT(*) OBJECT_COUNT FROM ALL_OBJECTS WHERE SUBOBJECT_NAME IS NULL GROUP BY OWNER) O LEFT JOIN (SELECT OWNER,COUNT(*) TABLE_COUNT FROM ALL_TABLES GROUP BY OWNER) T ON O.OWNER=T.OWNER ORDER BY O.OWNER")


def jump_sql(sql):
    st.session_state['pending_sql']=sql;st.session_state['pending_nav_page']='SQL 查询';st.rerun()


def reset_connection():
    conn=st.session_state.get('conn')
    if conn:
        try:conn.close()
        except Exception:pass
    for key in list(st.session_state):
        if key not in ('history','persist_history','history_path'):del st.session_state[key]


def load_snapshot(owners):
    data=load_catalog(get_connection(),owners,st.progress(0.0))
    for owner in owners:
        try:stats={r['TABLE_NAME']:r for r in get_tables(owner).to_dict('records')}
        except Exception as e:stats={};data['warnings'].append(f'{owner} 表统计未获取：{e}')
        for key,o in data['objects'].items():
            if key[0]!=owner:continue
            o['COLUMN_COUNT']=sum(c.get('HIDDEN_COLUMN')!='YES' for c in o['columns'])
            row=stats.get(o['OBJECT_NAME'],{})
            o['NUM_ROWS']=row.get('NUM_ROWS') if o['OBJECT_TYPE'] in ('TABLE','MATERIALIZED VIEW') else None
            o['LAST_ANALYZED']=row.get('LAST_ANALYZED') if o['OBJECT_TYPE'] in ('TABLE','MATERIALIZED VIEW') else None
    st.session_state['catalog']=data;st.session_state['catalog_owners']=list(owners)
    st.session_state['detail_cache']={};st.session_state['xlsx_cache']={};st.session_state.pop('md_export',None)
    return data



def _oracle_get_incoming_schema(owner):
    return run_query("SELECT fk.owner CHILD_OWNER,fk.table_name CHILD_TABLE,fk.constraint_name FK_CONSTRAINT_NAME,fc.column_name CHILD_COLUMN,p.owner PARENT_OWNER,p.table_name PARENT_TABLE,pc.column_name PARENT_COLUMN,fc.position,fk.status FROM all_constraints fk JOIN all_cons_columns fc ON fk.owner=fc.owner AND fk.constraint_name=fc.constraint_name AND fk.table_name=fc.table_name JOIN all_constraints p ON fk.r_owner=p.owner AND fk.r_constraint_name=p.constraint_name JOIN all_cons_columns pc ON p.owner=pc.owner AND p.constraint_name=pc.constraint_name AND p.table_name=pc.table_name AND fc.position=pc.position WHERE fk.constraint_type='R' AND p.owner=:owner ORDER BY p.table_name,fk.owner,fk.table_name,fk.constraint_name,fc.position",{'owner':owner})


def df_markdown(df):
    return '\n'.join(['| '+' | '.join(cell(c) for c in df.columns)+' |','|'+'|'.join('---' for c in df.columns)+'|']+['| '+' | '.join(cell(v) for v in r)+' |' for r in df.itertuples(index=False,name=None)])

AST085_TABLE_ALIAS = {
    "A01T1": "Return Station",
    "A03T1": "Static Ret Load Carr",
    "A04T1": "Return Errand",
    "A08T1": "Return Line",
    "A12T1": "Return Line Code",
    "A16T1": "Return Log",
    "A40T1": "Shipped Package",
    "A41T1": "Shipped Package Id",
    "A42T1": "Shipped Package Cont",
    "A60T1": "Return Code",
    "ATIMET1": "Time tracking act.",
    "ATIMET5": "Time tracking usrgrp",
    "ATIMET6": "Time tracking ugrpm",
    "ATIMET7": "Time tracking ugrpsv",
    "ATIMETS4": "Time record",
    "AUTORC": "Auto Reason Code",
    "AVWEBINT": "Web Interface",
    "B00T1": "Box calc. group",
    "B00T2": "Box calc opt. params",
    "B00T3": "Box calc dim. check",
    "B02T1": "Box calc. areas",
    "B02T2": "Package type cand.",
    "B04T1": "Box calc. sessions",
    "B06T1": "ConsCriterion Groups",
    "B08T1": "Consolid. Criteria",
    "BUADD": "Business Address",
    "BUCONV": "CustnoToBuInfoConv",
    "BUFLOW": "Buss. Info to FlowID",
    "BUSTEER": "Conditions for print",
    "BUUNI": "Business unit names",
    "C01T1": "Cycle count period",
    "CBMT90": "Carton build stat",
    "CCSBATCHCONTENT": "Boxes in CCS Batch",
    "CCSPARK": "CCS Park Area",
    "CCSPRGRP": "CCS Prod Group",
    "CCSQUEUE": "CCS Queue + ParkArea",
    "CHASET1": "Queues for chase",
    "CHASET2": "Search order for grp",
    "CHASET3": "Chase groups defin.",
    "CONSBUPM": "Setup merge BOX BUPM",
    "CONSDRPP": "Setup cons. drppoint",
    "CONSPGGR": "Cons of PG groups",
    "D01T1": "Owner",
    "D02T1": "Division group",
    "D10T1": "Party",
    "D10T90": "Application Party",
    "D11T1": "Party Id",
    "D11T90": "Party Id complement",
    "D12T1": "Party Roles Allowed",
    "D13T1": "Party Relation",
    "D14T1": "Party Contact",
    "D15T1": "Contact Com Channel",
    "D50T1": "Address",
    "D50T90": "Adress complement",
    "D51T1": "Owner/Address",
    "D78T1": "Document",
    "D78T2": "Document,DataRequest",
    "D79T1": "Document Trigger",
    "D80T1": "Document request",
    "D81T1": "Document result",
    "DESTTRIP": "Internet trips",
    "DIVBUMAP": "Div/Butype setup",
    "DNOTET90": "Delnote Snd tracker",
    "DWPACT": "DWP Actual Main",
    "DWPACTCP": "DWP Consumer Pack.",
    "DWPACTHM": "DWP Handl. Material",
    "DWPACTMP": "DWP Multipackage",
    "DWPACTPK": "DWP Package",
    "DWPACTPM": "DWP Pack. Material",
    "DWPACTST": "DWP Shelf Tray",
    "DWPACTUL": "DWP Unit Load",
    "DWPKEY": "DWP key",
    "E01MISH1": "TMR Misha Transtypes",
    "E01T1": "Events",
    "E01T12": "Event, Reports",
    "E01T2": "Event, Data Requests",
    "E01T20": "EventDataReq Process",
    "E01T21": "Event DataReq, Trans",
    "E01T22": "Event DataReq, Mess",
    "E01T3": "Event Actions by Div",
    "E02T1": "Event Subcr.",
    "E02T20": "Ext. Event Subcr.",
    "E02T21": "Ext. Event Subr. Opt",
    "E04T1": "Reason Code Events",
    "E04T2": "ReasonCodes on Event",
    "E10T1": "Reason Code",
    "F00T1": "Production unit",
    "F02T1": "ProdUnit to MHA Link",
    "F02T90": "Setup Produnit MHA",
    "F04T1": "Production order",
    "F04T90": "ProductionOrderType",
    "F06T1": "Production operation",
    "F08T1": "Operation line",
    "F12T1": "OperLine consume",
    "F20T1": "Prod article replen.",
    "F54T1": "Production Reference",
    "FIXDIVBU": "Ref for parlogic",
    "FLOWSEQ": "Alternative flow seq",
    "FLYZONE": "Fly zones",
    "FORDER": "Fallback orderlines",
    "FZBLOCK": "FlyZone Block",
    "G00T1": "In-order heads",
    "G02T1": "In-order lines",
    "G04T1": "Consignment",
    "G04T90": "Consignment Compl",
    "G07T1": "Production lot",
    "G07T99": "Block requests",
    "G08T1": "Storage unit",
    "G08T2": "StUnit block text",
    "G08T4": "StUnit Allocations",
    "G08T90": "Pallet complement",
    "G08XT90": "Pallet external ref",
    "G09T1": "Serial number batch",
    "G10T1": "Serial number",
    "G12T1": "Inventory Audit",
    "G13T1": "Container unit",
    "G13T2": "Container unit logs",
    "G30T1": "Transport/Receipt",
    "G30T90": "Transport ID",
    "G30T91": "Transport/Trip ref.",
    "G30T93": "Transport Complement",
    "G32T1": "Shipment",
    "G32T90": "Shipment Complement",
    "G36T1": "Shipment line",
    "G36T90": "Shipment Line Compl.",
    "G36T91": "Shipment Line Extra",
    "G37T1": "Lot / shipment line",
    "G39T2": "Discrepancy",
    "G50T2": "Supplier",
    "G51T1": "Supplier/Address",
    "G62T1": "Account Codes",
    "G62T2": "AccountCode/Division",
    "G62T90": "Account complement",
    "G62T91": "Account corresponds",
    "G62T92": "Account code compl.",
    "G62T93": "Account code group",
    "G62T94": "Acc.Code Group Acc.",
    "G62T95": "Acc.Code.Compl.Multi",
    "G62T96": "Acc.cod combinations",
    "G62T97": "Account Code Access",
    "G62T99": "Acc to Deviation",
    "G63T1": "Article/Supplier",
    "G63T90": "Art.Supp. complement",
    "G70T1": "Workflow Goods",
    "G72T1": "Workflow Actions",
    "G80T1": "Remarks",
    "HITCNT1": "Hit counter",
    "HITCNT2": "Hit Counter Activate",
    "HMCONS": "HM on Consignment",
    "I10T1": "Issue Category",
    "I11T1": "Issue Type",
    "I16T1": "Issue Worklog",
    "I54T1": "Issue",
    "I54T2": "Issue Comment",
    "I90T1": "Issue UserGroup",
    "I90T2": "Issue UserGroup/User",
    "ITEMDEF": "Item Definition",
    "ITEMLANG": "Item Language",
    "ITEMPRAR": "Item Product Area",
    "ITEMSER": "Item serialnumber",
    "ITEMSERO": "Item serialno output",
    "K06T1": "Multi-cycle",
    "K07T1": "Cycle definitions",
    "K08T1": "Multi-cycle Lines",
    "K09T1": "Distance as secs",
    "K09T2": "Time Zone per MHA",
    "K09T3": "K09 log",
    "K10T1": "Action/location",
    "K12T1": "Flow Functions",
    "K12T90": "AGV Move ass.",
    "K14T1": "Alt Search Logic",
    "K15T1": "Storing Redirection",
    "K15T90": "Transit Holding MHA",
    "K16T1": "Cross References",
    "K18T1": "Barcode reading",
    "K18T95": "Palletmagazine compl",
    "K24T1": "Selection Rule",
    "K30T1": "Pick MHA by Customer",
    "K30T90": "Pick MHA by customer",
    "K30T91": "MHA by type",
    "K32T1": "Reversed Replenishm",
    "KEYC1": "Key codes",
    "L00PACKMTRLMHA": "MHA to Pack mtrl MHA",
    "L00T1": "Material Handl Area",
    "L00T3D": "WH3D Area",
    "L00T4": "Utility station",
    "L00T90": "Ldcttypes in deepstk",
    "L00T91": "MHA Complement",
    "L00T92": "Extended mha data",
    "L00T94": "MHA Flow",
    "L07T1": "Current Rack",
    "L08T1": "Rack group",
    "L09T1": "Rack pick group",
    "L10T1": "Rack",
    "L10T11": "Rack block",
    "L10T3D": "WH3D Rack",
    "L10T90": "Chain Driven Conv",
    "L10T91": "Sub system Compl.",
    "L11T3D": "WH3D Frame",
    "L12T1": "Slotting zones",
    "L13MHAREPLEXCEP": "Zone Exception",
    "L13T1": "Alternative zones",
    "L13T90": "MIB - Zone setup",
    "L14T1": "Location type",
    "L15T1": "LocTypeSettings/LdCT",
    "L16T08": "StUnit Block log",
    "L16T10": "Operational log Rack",
    "L16T11": "Production lot oplog",
    "L16T18": "PG Optimization Log",
    "L16T19": "Pick Quantity Log",
    "L16T3": "Operational log",
    "L16T30": "Operational log Loc",
    "L16T40": "Operational Op log",
    "L16T41": "Operational K32 log",
    "L16T43": "Audit logging",
    "L16T5": "Pick route operation",
    "L16T50": "Operational Prod log",
    "L16T7": "BalanceChange Note",
    "L16T80": "Operational DT",
    "L16T91": "MIB - Inbnd history",
    "L16T92": "MIB - Outbnd history",
    "L16T93": "Operational log comp",
    "L16T94": "DBIT Statistics",
    "L17T1": "Max Weight / LocType",
    "L20T1": "GeoCode",
    "L21T1": "Alternative GeoCode",
    "L23T1": "PalletPool Event Log",
    "L24T1": "PalPoolEventOutcome",
    "L25T1": "Process to process",
    "L26T2": "Section",
    "L26T3D": "WH3D Bay",
    "L28T1": "Beam",
    "L28T3D": "WH3D Beam",
    "L29FILECOLUMNS": "Forecast File Column",
    "L29FORECASTSRC": "Forecast Source",
    "L29FOREFILEPROP": "Forecast File Prop.",
    "L30T1": "Location",
    "L30T11": "Location block",
    "L30T3D": "WH3D Location",
    "L30T8": "Location conversion",
    "L30T90": "Location converter",
    "L30T91": "Blocked by SubSystem",
    "L30T92": "Cranelocs to block",
    "L30T94": "STK Location Header",
    "L30T95": "STK Location Line",
    "L30T96": "STK Location Part",
    "L30T97": "TrainStn Connections",
    "L31T1": "Deep stacking rack",
    "L32T1": "Free Locations",
    "L34T1": "Contents of location",
    "L35T1": "Booked locations",
    "L37T1": "MHA Monitor",
    "L38T1": "Operative locking",
    "L38T10": "MultiQueue Locking",
    "L40T1": "FlowRack Link Out-in",
    "L41T4": "Dense Pick Queue Grp",
    "L42PACKMTRLPICK": "Queue Pack Mtrl Pick",
    "L42T1": "Assignment Queues",
    "L42T2": "Pickround trig point",
    "L42T3": "Assignment Queues DG",
    "L42T4": "Dense Pick Queue",
    "L42T90": "LDCT queue update",
    "L44T1": "Queue/Day",
    "L46T90": "RFID chambers",
    "L47T1": "Mobile Unit",
    "L47T21": "Mobile AWC Params",
    "L47T3": "Prep pickround link",
    "L47T31": "Mob Unit Check List",
    "L47T32": "Mob Unit Maintenance",
    "L47T4": "Time Tracker",
    "L47T5": "Available queues",
    "L47T90": "Unit groups",
    "L47T91": "Unit group/Unit",
    "L47T92": "Unit group step",
    "L47T93": "U-G distr param.",
    "L47T94": "U-G distr points",
    "L47T95": "Mobile AWC Params 2",
    "L48SIM": "L48 sim setup",
    "L48SIMLOG": "L48SIM Log",
    "L48T1": "Mobile unit job",
    "L48T90": "PS line picking type",
    "L49T1": "Boxes / Mobile unit",
    "L50T1": "Sub system",
    "L52T2": "Shuttle unit",
    "L52T3": "Shuttle batch",
    "L52T4": "Pick Table Priority",
    "L52T5": "ShuttleAssignm.Count",
    "L52T6": "PickingTableLocation",
    "L52T7": "Shuttle opening stat",
    "L53T1": "Automation Equipment",
    "L53T2": "Crane Area",
    "L53T3": "CraneAction",
    "L53T4": "CraneRack",
    "L53T5": "CraneReaction",
    "L53T6": "CraneCode",
    "L53T7": "CraneLog",
    "L53T8": "CraneTest",
    "L53T9": "Crane Area Compl",
    "L53T90": "CraneTempRecords",
    "L53T91": "Crane Pick Station",
    "L53T92": "Crane Pickstat. Loc",
    "L53T93": "CraneTest Extended",
    "L53T94": "CranePickTime",
    "L53T95": "External pickassignm",
    "L53T96": "CraneCode Compl",
    "L53T97": "Pickstation picklocs",
    "L53T98": "Crane Alt Center Loc",
    "L53T99": "Zone pick proc req",
    "L54SORTORDER": "Assignm. sort order",
    "L54T1": "Assignments",
    "L54T10": "Assignment sorting",
    "L54T2": "Problem assignments",
    "L54T3": "L54HOLD box types",
    "L54T7": "External BBP lineid",
    "L54T8": "BBP PickListId Ref",
    "L54T90": "AssignmentList Point",
    "L54T91": "Assnmt points - Unit",
    "L54T92": "Repl. asm qty left",
    "L55CONFIG": "Replenish MHA config",
    "L55T1": "ReplAnalyseRec",
    "L56T1": "Stock switch trigger",
    "L56T90": "Stock switch setup",
    "L56T91": "Stock switch order",
    "L56T92": "Stock switch pallet",
    "L57T1": "Work Round",
    "L58T90": "PS distr group",
    "L58T91": "PS distr step",
    "L58T92": "PS distr point",
    "L58T93": "Pick station rules",
    "L58T94": "PS Category Prio",
    "L58T95": "Active PS Categories",
    "L61T1": "Unit of Measure",
    "L62EXCBOXDIMCHK": "Art. excl. dim. chk.",
    "L62FORECASTQTY": "Article Forec. Data",
    "L62INCBOXDIMCHK": "Art. incl. dim. chk.",
    "L62LASTFORECAST": "Last Forecast Articl",
    "L62MHAREPL": "Repl. Art. Exception",
    "L62PACKMTRLMHA": "Art. Pack mtrl MHA",
    "L62T1": "Article",
    "L62T10": "Art Standard Mapping",
    "L62T100": "Article supplier",
    "L62T11": "Art Standard Values",
    "L62T2": "Article Media",
    "L62T4": "Article/DG",
    "L62T80": "Pickvol cod interval",
    "L62T91": "Article compl matrix",
    "L62T92": "Pickvol code Matrix",
    "L62T93": "Strapp info",
    "L62T94": "Effort Groups",
    "L62T95": "Ext owner buffers",
    "L62T96": "Article per GeoCode",
    "L62T97": "Alt. Part Flow ref.",
    "L62T98": "Article lang desc",
    "L62T99": "Article Complement",
    "L63T1": "Main article table",
    "L64T1": "Article, UOM",
    "L64T2": "UOM dimension",
    "L64T90": "Sales figures",
    "L65T1": "Distribution term",
    "L66T1": "Article/UOM version",
    "L66T90": "DWP",
    "L66T91": "DWP/CP",
    "L66T92": "DWP/HM",
    "L66T95": "FireClass Conversion",
    "L67T1": "Analyze Number",
    "L68T1": "BOM Bill of Material",
    "L69T1": "BOM Operation",
    "L70T1": "BOM Operation Line",
    "L71DENSEPICKOPT": "Optimization Result",
    "L71T1": "Optimization Session",
    "L74T1": "Load Carrier Types",
    "L74T2": "LdCT/Division",
    "L74T90": "Ldct setup",
    "L74T91": "Ldct override setup",
    "L74T99": "LdCT Characteristics",
    "L75T1": "LdCT Settings by MHA",
    "L76T1": "LdCTs stopped/Mobile",
    "L76T2": "Pktyp stopped/Mobile",
    "L77T1": "LdCTs Allowed/Mobile",
    "L79T1": "Transactions",
    "L79T90": "Transaction crossref",
    "L80T1": "Mail data",
    "L80T2": "Transaction data",
    "L80T3": "TransactionProperty",
    "L80T4": "Event Transactions",
    "L81T1": "Transaction handling",
    "L82T1": "Transaction ref.",
    "L82T2": "Trans. message Id",
    "L83T1": "Transaction def.",
    "L84T1": "Mail group",
    "L84T2": "Mail group members",
    "L85T1": "Integration",
    "L85T2": "Active integration",
    "L86T1": "Integration content",
    "L88T1": "URL, cross reference",
    "L89T1": "Event Outbox",
    "L89T2": "Mess Broker Com Prop",
    "LABELRPT": "Label RePrint",
    "LK100T1": "User filter",
    "LK100T2": "User main queues",
    "LK100T3": "TaskInterleave speed",
    "LK100T4": "Task interleave time",
    "LK150T1": "AMC - Equipment type",
    "LK150T2": "AMC - Height Times",
    "LK150T3": "AMC - Mobile unit",
    "LK250T1": "Dashboard values",
    "LK250T11": "Dashboard serie vals",
    "LK250T12": "Serie definition",
    "LK250T2": "Gauge defintion",
    "LK250T22": "Value definition",
    "LK250T3": "Kpi - trends",
    "LOGIMT90": "Logimat ToLocSelect",
    "LOGIMT91": "Logimat PickCalc 1",
    "O04T1": "Order",
    "O04T2": "DispatchOrderAddress",
    "O04T90": "Extended order data",
    "O04T91": "Extended order data2",
    "O04T93": "Order source ref",
    "O04T94": "Setup OrderPreNote",
    "O04XREF": "X order ref table",
    "O06T1": "Sub Order",
    "O06T90": "Sub Order Complement",
    "O08T1": "Order Line",
    "O08T2": "Order Line Appl Data",
    "O08T3": "Order Line Dangerous",
    "O08T90": "Order Complement",
    "O08T91": "Order Line Lock",
    "O08T92": "Order Line flow ID",
    "O08T94": "Manual Order",
    "O08T95": "OrderL Suppl Switch",
    "O09T1": "Order line charges",
    "O10T1": "Remote Pick List",
    "O11T1": "Remote PickList Line",
    "O12T1": "Order line pick",
    "O16T1": "Cust for ManualOrder",
    "O39T90": "RFID scans",
    "O39T91": "RFID scan results",
    "O40T2": "Transport Package",
    "O40T9": "Box calculation",
    "O40T90": "Pallet Complement.",
    "O40T92": "Store tracking data",
    "O40T93": "Trip/Package",
    "O40T94": "Label images",
    "O40T95": "Packaging data",
    "O40T96": "Package switch logic",
    "O41T2": "Package type",
    "O41T4": "Package type mtrl",
    "O41T5": "PackageType/Division",
    "O41T90": "TrType CartonMachine",
    "O42T10": "TrPac Content blocks",
    "O42T2": "Package Content",
    "O42T90": "Package Content Comp",
    "O42T91": "RFID scanned pkgs",
    "O43T1": "Last package",
    "O44T1": "Scanned Trade Units",
    "O45T1": "Serial number",
    "O45T90": "RFID tags",
    "O46T1": "Sub order additions",
    "O48T1": "Order line additions",
    "O50T1": "Customer",
    "O50T4": "OE O50T1 O04T1 Link",
    "O51T1": "Customer/Address",
    "O54T1": "Assignm Processing",
    "O70T1": "Cust Order Priority",
    "O72T1": "Diff Order Priority",
    "O74T1": "Ship lock codes",
    "ODIRCV": "ODI Receive",
    "ODISND": "ODI Send",
    "OUTFOREC": "Outflow Forecast",
    "P00T1": "PlanCalc group",
    "P04T1": "PlanCalcSession",
    "P06T1": "PlanCalc request",
    "P06T91": "PlanCalc request",
    "P06T92": "PlanCalc request seq",
    "P08T9": "PlanCalc",
    "P10T90": "Planning group",
    "P10T91": "Planning sequence",
    "P11T90": "Planning order",
    "P11T91": "Planning Order seq",
    "P12T90": "Planning GeoCode",
    "P12T91": "Planning GeoCode seq",
    "P54T1": "Planning queue",
    "P54T90": "Planning queue compl",
    "P55T1": "Planning content",
    "P60T90": "Planning owners",
    "PANUM": "Set OrdL Aggregation",
    "PRINTLBLSEARCH": "Auto print setup",
    "PUDT1": "PUD mha setup",
    "PUDT2": "PUD pkg.type setup",
    "Q16T1": "Sql log",
    "R00T1": "City code",
    "R00T90": "Order Placing",
    "R00T91": "Zip code intervals",
    "R02T1": "Carrier",
    "R02T2": "Carrier/Address",
    "R02T80": "Pick up address",
    "R02T90": "Routes",
    "R02T91": "Route / DelPoints",
    "R02T92": "Gate/Parcel",
    "R03T1": "Route",
    "R04T1": "Route definitions",
    "R04T100": "Ext Owner Receiver",
    "R04T90": "Settings by Bu-unit",
    "R04T91": "Store del date",
    "R04T92": "Steeringcode auto",
    "R04T93": "Dests on route",
    "R04T94": "AutoPrint Definition",
    "R04T95": "Trip requirements",
    "R04T96": "PM code group",
    "R04T97": "Steering Code Group",
    "R04T98": "Steeringcode On Own",
    "R04T99": "Route def complement",
    "R05T1": "DispAreaGr./Building",
    "R06T1": "Re-routing def.",
    "R06T2": "Re-routing except.",
    "R06T3": "Re-routing history",
    "R07T1": "Alt Disp Area Groups",
    "R08T1": "Outbound Load Spec",
    "R08T2": "Critical trips",
    "R08T90": "Transport booking",
    "R08T91": "Trip User text",
    "R10T1": "Dispatch Unit",
    "R16T1": "Trip, Drop point",
    "R22T1": "Drop point",
    "R22T90": "Drop point owner",
    "R23T1": "Outbound consignment",
    "R23T90": "TransportConsignment",
    "R24T1": "Vehicle",
    "R24T90": "App vechile",
    "R25T1": "Dispatch area",
    "R26T1": "Trip, Dispatch Area",
    "R27T1": "Consolidation Loc.",
    "R28T1": "Driver",
    "R2FORML": "Form View Layout",
    "R2MODDET": "Module ow / details",
    "R2MODOW": "Module ow",
    "R2MODUL": "Module setup (web)",
    "R2NAV": "Nav main (web)",
    "R2NAVCI": "Nav column info",
    "R2NAVLI": "Nav level info",
    "R2VIEW": "View main",
    "R2VIEWOD": "View Detail info",
    "R30T1": "Trip, Group",
    "R32T1": "Transp. Information",
    "R32T2": "Add On Service",
    "R32T3": "OE Transp Info Tmpl",
    "R40T90": "DelPoints",
    "R40T91": "TransitDelPoint",
    "R40T92": "Loads",
    "R40T93": "Load sequence",
    "R40T94": "DelPoint Address",
    "R41T90": "Transports",
    "RCODES": "Fallbackorder reason",
    "S01T2": "System Parameters",
    "S01T6": "System Par log",
    "S05T1": "License Keys",
    "S05T2": "License Key Actions",
    "S07T1": "Message Texts",
    "S07T22": "Truck CheckListTexts",
    "S0801A": "O2 Std Module Setup",
    "S0801B": "O2 Std Module Setup",
    "S0801C": "O2 Std Module Setup",
    "S0801D": "O2 Std Module Setup",
    "S0807A": "Std Menu couplings",
    "S0807B": "Proj. Menu couplings",
    "S0807D": "Pro Menu couplings",
    "S0808A": "Std Menus",
    "S0808B": "Std Menus",
    "S0808C": "Site Menus",
    "S0808D": "Std Menus",
    "S0809A": "Std menu items",
    "S0809B": "Std menu items",
    "S0809D": "Std menu items",
    "S08X11": "User Views/Filters",
    "S08X14": "Unit translation",
    "S08X15": "MA default colours",
    "S08X16": "Client activity",
    "S08X5": "Term colours",
    "S08Y10": "M2 Query Definition",
    "S08Y11": "M2 Navigator config",
    "S08Y12": "M2 AdvNavigator conf",
    "S08Y13A": "m2 sql params",
    "S08Y14A": "Client Report, Std",
    "S08Y14B": "Client Report, Proj",
    "S08Y15": "Mail group",
    "S08Y16": "Mail group members",
    "S08Y17C": "M2 Site Hide tabs",
    "S08Y18C": "Client site config.",
    "S08Y1A": "M2 Std mod. setup",
    "S08Y1B": "M2 Proj mod. setup",
    "S08Y1C": "M2 Site mod. setup",
    "S08Y1D": "M2 Pro. setup table",
    "S08Y20": "Graphic viewer type",
    "S08Y21": "Graphic viewer map",
    "S08Y22": "Graph. viewer member",
    "S08Y2A": "Std translation",
    "S08Y2B": "M2 transl, Proj.",
    "S08Y2C": "M2 transl, Site",
    "S08Y2D": "Std proj. transl.",
    "S08Y3": "Auto relations",
    "S08Y3A": "Click relation",
    "S08Y3B": "Click relation",
    "S08Y3C": "Click relation",
    "S08Y3D": "Click relation",
    "S08Y4": "M2 Filter",
    "S08Y4A": "M2 Filter Definition",
    "S08Y5A": "M2 std term def",
    "S08Y5B": "M2 proj. term def",
    "S08Y5C": "M2 site. term def",
    "S08Y5D": "M2 proj D term def",
    "S08Y6A": "Std term codes",
    "S08Y6B": "Proje. term codes",
    "S08Y6C": "Site term codes",
    "S08Y6D": "Proje. D term codes",
    "S08Y7A": "Std Menu couplings",
    "S08Y7B": "Proj. Menu couplings",
    "S08Y7D": "Pro Menu couplings",
    "S08Y8A": "Std Menus",
    "S08Y8B": "Project Menus",
    "S08Y8C": "Site Menus",
    "S08Y8D": "Pro Menus",
    "S08Y9A": "Std menu items",
    "S08Y9B": "Project menu items",
    "S08Y9D": "Pro. mnu items",
    "S09T1": "Number Generators",
    "S16T2": "System Log",
    "S17T1": "Exception Log",
    "S18T1": "DB Last Access Info",
    "S18T2": "Client Data Info Log",
    "S20T1": "Reports (RPG)",
    "S21T1": "Report post-process",
    "S22T1": "Print Form",
    "S24T1": "Printer definition",
    "S24T90": "Centiro printertypes",
    "S25T1": "Printer, cross ref.",
    "S28T1": "Background programs",
    "S29T1": "Background Programs",
    "S30T1": "Night jobs",
    "S31T1": "Error functions",
    "S38T1": "Database Log",
    "S38T91": "Database Zard Global",
    "S39T1": "Database Log by Term",
    "S41T1": "AccessProf-RptGroup",
    "S56T1": "Calendar",
    "S70T1": "Message system",
    "S75T1": "Media",
    "S80T1": "Free text",
    "S85T1": "Table class",
    "S86T1": "Class definitions",
    "S90T1": "User Information",
    "S90T1SCIMGRP": "User's AD groups",
    "S90T1WBS": "User list for",
    "S90T1XREF": "User X-ref",
    "S91T1": "User-Access Profiles",
    "S93T1": "Object Access",
    "S94T1": "Voice user setup",
    "S95T1": "AD groups known",
    "S95T2": "AD grp - Access prof",
    "S99T90": "Upg Servs Executed",
    "SALESST": "Sales Stoped",
    "SCALEDEV": "Scale setup",
    "SERCHGAC": "Serial Changed AccNo",
    "SERMISH1": "Serial nbrs Misha 1",
    "SILOT1": "Silo loc convert.",
    "SILOT4": "Silo Sys Upload info",
    "SILOT5": "Transfer loc. state",
    "SSCCDEF1": "SSCC Setup",
    "STOCKHE": "Stock report header",
    "STOCKSTA": "Stock Status",
    "STOCKSTU": "Stock Report StUnit",
    "T01T1": "Tracking",
    "TMSCONF": "TMS configuration",
    "TMSCONFL": "TMS Local config",
    "TSCONFRM": "TripSpec Confirm",
    "TSPLAN1": "TripSpec MoveOrdTrip",
    "TSPLAN2": "TripSpec MvOrdToTrip",
    "W00T1": "Building",
    "W04T1": "Group",
    "W08T1": "Member",
    "W08T2": "Member Trip refs",
    "W09T1": "Schedule",
    "W10T1": "YMM Link",
    "W12T1": "Booking",
    "W16T1": "Member link",
    "W50T90": "GeoCalc steps",
    "W52T91": "GeoCode step Cust",
    "W52T92": "GeoCode step OrderIn",
    "W52T94": "GeoCalc step Balance",
    "W52T96": "Geocalc Step Article",
    "W52T98": "GeoCode Step SameAs",
    "W58T90": "GeoCalc Working",
    "WORKLOADAREA": "Work Load Area",
    "WORKPACKAGE": "Work Package",
    "X04T2": "Monthly Statistics",
    "X08T3": "Balance history",
    "X12T2": "Daily statistics",
    "X16T1": "Service-call-log",
    "X28T1": "Trip statistics",
    "X30T1": "Lead time transport",
    "X32T1": "Queue Statistics",
    "X36T1": "Division statistics",
    "X40T1": "Packages statistics",
    "X44T1": "Statistics",
    "X44T2": "Stat. working data",
    "X44T4": "Activity statistics",
    "X45T1": "Setup of Statistics",
    "X48T1": "Lead time",
    "X52T1": "Simulation table",
    "X60T1": "Planning table",
    "XDOCPOOL": "Cross Dock Pool",
    "Y01T1": "KPI Definitions",
    "Y04T1": "KPI Log",
    "Y04T2": "KPI Log Weekly",
    "Y04T3": "KPI Log Monthly",
    "Y08T1": "KPI Transport Matrix",
    "Y16T1": "Y16T1-log"
}



def normalize_columns(df):
    df = df.copy()
    df.columns = [str(c).upper() for c in df.columns]
    return df

def _oracle_get_owner_overview(owner):
    # Four scalar aggregates in one database round trip; no business rows/details.
    df=run_query("SELECT (SELECT COUNT(*) FROM ALL_TABLES WHERE OWNER=:owner) TABLE_COUNT, (SELECT COUNT(*) FROM ALL_TAB_COLUMNS WHERE OWNER=:owner) COLUMN_COUNT, (SELECT COUNT(*) FROM ALL_CONSTRAINTS WHERE OWNER=:owner AND CONSTRAINT_TYPE='P') PK_COUNT, (SELECT COUNT(*) FROM ALL_CONSTRAINTS WHERE OWNER=:owner AND CONSTRAINT_TYPE='R') FK_COUNT FROM DUAL",{'owner':owner})
    return tuple(int(df.iloc[0,i]) for i in range(4))


def _oracle_get_tables(owner, keyword=None):
    params = {"owner": owner}
    extra = ""
    if keyword:
        extra = "AND table_name LIKE :kw"
        params["kw"] = f"%{keyword.upper()}%"
    return add_table_alias(normalize_columns(run_query(
        f"""
        SELECT owner, table_name, num_rows, last_analyzed
        FROM all_tables
        WHERE owner = :owner {extra}
        ORDER BY table_name
        """,
        params=params,
    )))



def _oracle_get_foreign_keys_from_table(owner, table_name):
    return normalize_columns(run_query(
        """
        SELECT fk.owner AS fk_owner, fk.table_name AS fk_table, fk.constraint_name AS fk_constraint_name,
               fk_col.column_name AS fk_column,
               pk.owner AS pk_owner, pk.table_name AS pk_table, pk.constraint_name AS pk_constraint_name,
               pk_col.column_name AS pk_column,
               fk_col.position, fk.status
        FROM all_constraints fk
        JOIN all_cons_columns fk_col ON fk.owner = fk_col.owner AND fk.constraint_name = fk_col.constraint_name
        JOIN all_constraints pk ON fk.r_owner = pk.owner AND fk.r_constraint_name = pk.constraint_name
        JOIN all_cons_columns pk_col ON pk.owner = pk_col.owner AND pk.constraint_name = pk_col.constraint_name AND fk_col.position = pk_col.position
        WHERE fk.constraint_type = 'R'
          AND fk.owner = :owner
          AND fk.table_name = :table_name
        ORDER BY fk.constraint_name, fk_col.position
        """,
        params={"owner": owner, "table_name": table_name},
    ))

def _oracle_get_foreign_keys_to_table(owner, table_name):
    return normalize_columns(run_query(
        """
        SELECT fk.owner AS child_owner, fk.table_name AS child_table, fk.constraint_name AS fk_constraint_name,
               fk_col.column_name AS child_column,
               pk.owner AS parent_owner, pk.table_name AS parent_table, pk.constraint_name AS parent_constraint_name,
               pk_col.column_name AS parent_column,
               fk_col.position, fk.status
        FROM all_constraints fk
        JOIN all_cons_columns fk_col ON fk.owner = fk_col.owner AND fk.constraint_name = fk_col.constraint_name
        JOIN all_constraints pk ON fk.r_owner = pk.owner AND fk.r_constraint_name = pk.constraint_name
        JOIN all_cons_columns pk_col ON pk.owner = pk_col.owner AND pk.constraint_name = pk_col.constraint_name AND fk_col.position = pk_col.position
        WHERE fk.constraint_type = 'R'
          AND pk.owner = :owner
          AND pk.table_name = :table_name
        ORDER BY fk.owner, fk.table_name, fk.constraint_name, fk_col.position
        """,
        params={"owner": owner, "table_name": table_name},
    ))



def _oracle_get_possible_relations(owner, table_name):
    return normalize_columns(run_query(
        """
        SELECT a.owner, a.table_name AS selected_table, a.column_name AS key_column, a.data_type,
               b.table_name AS possible_related_table, b.column_name AS possible_related_column
        FROM all_tab_columns a
        JOIN all_tab_columns b
          ON a.owner = b.owner
         AND a.column_name = b.column_name
         AND a.table_name <> b.table_name
         AND a.data_type = b.data_type AND a.data_length = b.data_length
        WHERE a.owner = :owner
          AND a.table_name = :table_name
          AND (
                a.column_name LIKE '%ID'
             OR a.column_name LIKE '%CODE'
             OR a.column_name LIKE '%NO'
             OR a.column_name LIKE '%KEY'
             OR a.column_name IN ('ID', 'UUID', 'GUID')
          )
        ORDER BY a.column_name, b.table_name
        """,
        params={"owner": owner, "table_name": table_name},
    ))
def _oracle_qname(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'

def read_lob(value):
    if value is None:
        return None
    if hasattr(value, 'read'):
        return value.read()
    return str(value)

def normalize_default(value):
    value = read_lob(value)
    if value is None:
        return None
    value = value.strip()
    return value or None

def _oracle_oracle_type(row: dict) -> str:
    dt = str(row['DATA_TYPE']).upper()
    data_length = row.get('DATA_LENGTH')
    char_length = row.get('CHAR_LENGTH')
    char_used = row.get('CHAR_USED')
    data_precision = row.get('DATA_PRECISION')
    data_scale = row.get('DATA_SCALE')
    if dt in ('NCHAR', 'NVARCHAR2'):
        return f'{dt}({char_length or data_length})'
    if dt in ('CHAR', 'VARCHAR2'):
        if char_used == 'C':
            return f'{dt}({char_length} CHAR)'
        if char_used == 'B':
            return f'{dt}({data_length} BYTE)'
        return f'{dt}({char_length or data_length})'
    if dt == 'NUMBER':
        if data_precision is None and data_scale is None:
            return 'NUMBER'
        if data_precision is not None and data_scale is None:
            return f'NUMBER({data_precision})'
        if data_precision is not None and data_scale is not None:
            return f'NUMBER({data_precision},{data_scale})'
        return f'NUMBER(*,{data_scale})' if data_scale is not None else 'NUMBER'
    if dt == 'FLOAT':
        return f'FLOAT({data_precision})' if data_precision is not None else 'FLOAT'
    if dt == 'RAW':
        return f'RAW({data_length})'
    if dt == 'TIMESTAMP':
        return f'TIMESTAMP({data_scale})' if data_scale is not None else 'TIMESTAMP'
    if dt == 'TIMESTAMP WITH TIME ZONE':
        return f'TIMESTAMP({data_scale}) WITH TIME ZONE' if data_scale is not None else dt
    if dt == 'TIMESTAMP WITH LOCAL TIME ZONE':
        return f'TIMESTAMP({data_scale}) WITH LOCAL TIME ZONE' if data_scale is not None else dt
    return dt

def fetch_all_dicts(cursor, sql, params=None):
    cursor.execute(sql, params or {})
    cols = [d[0] for d in cursor.description]
    return [dict(zip(cols, [v.read() if hasattr(v, 'read') else v for v in r])) for r in cursor]

def column_exists(cursor, owner, table_name, column_name):
    cache=st.session_state.setdefault('detail_cache',{})
    cache_key=('dictionary_column',owner,table_name,column_name)
    if cache_key in cache:return cache[cache_key]
    cursor.execute('\n        SELECT COUNT(*)\n        FROM ALL_TAB_COLUMNS\n        WHERE OWNER = :owner\n          AND TABLE_NAME = :table_name\n          AND COLUMN_NAME = :column_name\n    ', owner=owner, table_name=table_name, column_name=column_name)
    cache[cache_key]=cursor.fetchone()[0] > 0
    return cache[cache_key]



def meta_get_columns(cursor, schema, table_name=None):
    has_hidden = column_exists(cursor, 'SYS', 'ALL_TAB_COLS', 'HIDDEN_COLUMN')
    has_virtual = column_exists(cursor, 'SYS', 'ALL_TAB_COLS', 'VIRTUAL_COLUMN')
    hidden_expr = 'HIDDEN_COLUMN' if has_hidden else "'NO' AS HIDDEN_COLUMN"
    virtual_expr = 'VIRTUAL_COLUMN' if has_virtual else "'NO' AS VIRTUAL_COLUMN"
    params={'schema':schema}
    table_filter=object_name_predicate('TABLE_NAME',table_name,params)
    sql = f'\n        SELECT OWNER, TABLE_NAME, COLUMN_ID, COLUMN_NAME, DATA_TYPE,\n               DATA_LENGTH, CHAR_LENGTH, CHAR_USED, DATA_PRECISION,\n               DATA_SCALE, NULLABLE, DATA_DEFAULT,\n               {hidden_expr},\n               {virtual_expr}\n        FROM ALL_TAB_COLS\n        WHERE OWNER = :schema\n          {table_filter}\n        ORDER BY TABLE_NAME, COLUMN_ID\n    '
    return fetch_all_dicts(cursor, sql, params)

def meta_get_constraints(cursor,schema,table_name=None):
    sql="\n        SELECT C.OWNER, C.TABLE_NAME, C.CONSTRAINT_NAME, C.CONSTRAINT_TYPE,\n               C.SEARCH_CONDITION, C.R_OWNER, C.R_CONSTRAINT_NAME,\n               C.DELETE_RULE, C.STATUS, C.DEFERRABLE, C.DEFERRED, C.VALIDATED, C.INDEX_NAME, CC.COLUMN_NAME, CC.POSITION\n        FROM ALL_CONSTRAINTS C\n        LEFT JOIN ALL_CONS_COLUMNS CC\n          ON C.OWNER = CC.OWNER\n         AND C.CONSTRAINT_NAME = CC.CONSTRAINT_NAME\n         AND C.TABLE_NAME = CC.TABLE_NAME\n        WHERE C.OWNER = :schema\n          AND C.CONSTRAINT_TYPE IN ('P', 'U', 'R', 'C')\n        ORDER BY C.TABLE_NAME, C.CONSTRAINT_NAME, CC.POSITION\n    "
    params={'schema':schema}
    extra=object_name_predicate('C.TABLE_NAME',table_name,params)
    sql=sql.replace('C.OWNER = :schema','C.OWNER = :schema'+extra)
    return fetch_all_dicts(cursor,sql,params)

def meta_get_indexes(cursor,schema,table_name=None):
    sql='\n        SELECT I.OWNER, I.TABLE_OWNER, I.TABLE_NAME, I.INDEX_NAME, I.UNIQUENESS,\n               I.INDEX_TYPE, IC.COLUMN_NAME, IC.COLUMN_POSITION, IC.DESCEND\n        FROM ALL_INDEXES I\n        JOIN ALL_IND_COLUMNS IC\n          ON I.OWNER = IC.INDEX_OWNER\n         AND I.INDEX_NAME = IC.INDEX_NAME\n        WHERE I.TABLE_OWNER = :schema\n        ORDER BY I.TABLE_NAME, I.INDEX_NAME, IC.COLUMN_POSITION\n    '
    params={'schema':schema}
    extra=object_name_predicate('I.TABLE_NAME',table_name,params)
    sql=sql.replace('I.TABLE_OWNER = :schema','I.TABLE_OWNER = :schema'+extra)
    return fetch_all_dicts(cursor,sql,params)

def get_referenced_constraint_map(constraint_rows):
    mapping = defaultdict(list)
    for r in constraint_rows:
        if r['CONSTRAINT_TYPE'] in ('P', 'U') and r['COLUMN_NAME']:
            mapping[r['OWNER'], r['CONSTRAINT_NAME']].append((r['POSITION'] or 0, r['TABLE_NAME'], r['COLUMN_NAME']))
    result = {}
    for key, values in mapping.items():
        values = sorted(values, key=lambda x: x[0])
        result[key] = {'table_name': values[0][1], 'columns': [v[2] for v in values]}
    return result

def build_table_ddl(schema, table_name, columns_by_table, constraints_by_table, ref_map):
    definitions = []
    for col in columns_by_table.get(table_name, []):
        if col.get('HIDDEN_COLUMN') == 'YES':
            continue
        definition = f"  {qname(col['COLUMN_NAME'])} {oracle_type(col)}"
        default = normalize_default(col.get('DATA_DEFAULT'))
        if col.get('VIRTUAL_COLUMN') == 'YES':
            if default:
                definition += f' GENERATED ALWAYS AS ({default}) VIRTUAL'
        else:
            if default is not None:
                definition += f' DEFAULT {default}'
            if col['NULLABLE'] == 'N':
                definition += ' NOT NULL'
        definitions.append(definition)
    grouped = defaultdict(list)
    for c in constraints_by_table.get(table_name, []):
        grouped[c['CONSTRAINT_NAME']].append(c)
    for cname, rows in grouped.items():
        first = rows[0]
        ctype = first['CONSTRAINT_TYPE']
        if ctype == 'C':
            cond = read_lob(first.get('SEARCH_CONDITION')) or ''
            if re.fullmatch('\\s*"[^"\\n]+"\\s+IS\\s+NOT\\s+NULL\\s*', cond, re.I):
                continue
        rows_sorted = sorted(rows, key=lambda x: x['POSITION'] or 0)
        cols = [qname(r['COLUMN_NAME']) for r in rows_sorted if r['COLUMN_NAME']]
        if ctype == 'P':
            definitions.append(f"  CONSTRAINT {qname(cname)} PRIMARY KEY ({', '.join(cols)})")
        elif ctype == 'U':
            definitions.append(f"  CONSTRAINT {qname(cname)} UNIQUE ({', '.join(cols)})")
        elif ctype == 'R':
            ref = ref_map.get((first['R_OWNER'], first['R_CONSTRAINT_NAME']))
            if ref:
                ref_cols = [qname(c) for c in ref['columns']]
                line = f"  CONSTRAINT {qname(cname)} FOREIGN KEY ({', '.join(cols)}) REFERENCES {qname(first['R_OWNER'])}.{qname(ref['table_name'])} ({', '.join(ref_cols)})"
                if first.get('DELETE_RULE') == 'CASCADE':
                    line += ' ON DELETE CASCADE'
                elif first.get('DELETE_RULE') == 'SET NULL':
                    line += ' ON DELETE SET NULL'
                definitions.append(line)
        elif ctype == 'C':
            cond = read_lob(first.get('SEARCH_CONDITION'))
            if cond:
                definitions.append(f'  CONSTRAINT {qname(cname)} CHECK ({cond.strip()})')
    return f'CREATE TABLE {qname(schema)}.{qname(table_name)} (\n' + ',\n'.join(definitions) + '\n);'


def build_view_ddl(schema, view_name, text):
    view_sql = read_lob(text) or ''
    view_sql = view_sql.strip()
    if view_sql.endswith(';'):
        view_sql = view_sql[:-1]
    return f'CREATE OR REPLACE VIEW {qname(schema)}.{qname(view_name)} AS\n{view_sql};'

def safe_query(conn, sql, params, label, warnings, required=False):
    try:
        with conn.cursor() as c:
            c.arraysize = 500
            return fetch_all_dicts(c, sql, params)
    except Exception as e:
        if required:
            raise
        warnings.append(f'{label} 未获取：{e}')
        return []

def _oracle_load_catalog(conn, owners, progress):
    data = {'objects': {}, 'warnings': [], 'loaded': datetime.now().astimezone().isoformat(timespec='seconds')}
    warnings = data['warnings']
    for n, owner in enumerate(owners):
        progress.progress(n / max(1, len(owners)), text=f'批量读取 {owner} 的数据字典…')
        params = {'schema': owner}

        def query(sql, label, required=False):
            return safe_query(conn, sql, params, label, warnings, required)
        objects = query('SELECT OWNER, OBJECT_NAME, OBJECT_TYPE, STATUS FROM ALL_OBJECTS WHERE OWNER=:schema AND SUBOBJECT_NAME IS NULL ORDER BY OBJECT_TYPE, OBJECT_NAME', '对象清单', True)
        rows = {}
        for o in objects:
            if o['OBJECT_TYPE'] not in SUPPORTED:
                continue
            key = (owner, o['OBJECT_TYPE'], o['OBJECT_NAME'])
            rows[key] = dict(o, columns=[], constraints=[], indexes=[], dependencies=[], comment='', source='', ddl=None, ddl_note='')
        tc = query('SELECT TABLE_NAME, COMMENTS FROM ALL_TAB_COMMENTS WHERE OWNER=:schema', '表/视图注释')
        cc = query('SELECT TABLE_NAME, COLUMN_NAME, COMMENTS FROM ALL_COL_COMMENTS WHERE OWNER=:schema', '列注释')
        table_comments = {r['TABLE_NAME']: r['COMMENTS'] or '' for r in tc}
        col_comments = {(r['TABLE_NAME'], r['COLUMN_NAME']): r['COMMENTS'] or '' for r in cc}
        with conn.cursor() as c:
            c.arraysize = 500
            try:
                columns = meta_get_columns(c, owner)
            except Exception as e:
                warnings.append(f'{owner} ALL_TAB_COLS 读取失败，回退普通列：{e}')
                columns = query('SELECT OWNER,TABLE_NAME,COLUMN_ID,COLUMN_NAME,DATA_TYPE,DATA_LENGTH,CHAR_LENGTH,CHAR_USED,DATA_PRECISION,DATA_SCALE,NULLABLE,DATA_DEFAULT FROM ALL_TAB_COLUMNS WHERE OWNER=:schema ORDER BY TABLE_NAME,COLUMN_ID', '列信息')
            try:
                constraints = meta_get_constraints(c, owner)
            except Exception as e:
                constraints = []
                warnings.append(f'{owner} 约束读取失败：{e}')
            try:
                indexes = meta_get_indexes(c, owner)
            except Exception as e:
                indexes = []
                warnings.append(f'{owner} 索引读取失败：{e}')
        refs = query("SELECT R.OWNER,R.TABLE_NAME,R.CONSTRAINT_NAME,R.CONSTRAINT_TYPE,RC.COLUMN_NAME,RC.POSITION\n            FROM ALL_CONSTRAINTS R JOIN ALL_CONS_COLUMNS RC ON R.OWNER=RC.OWNER AND R.CONSTRAINT_NAME=RC.CONSTRAINT_NAME AND R.TABLE_NAME=RC.TABLE_NAME\n            WHERE EXISTS (SELECT 1 FROM ALL_CONSTRAINTS C WHERE C.OWNER=:schema AND C.CONSTRAINT_TYPE='R' AND C.R_OWNER=R.OWNER AND C.R_CONSTRAINT_NAME=R.CONSTRAINT_NAME)", '跨 Schema 外键目标')
        ref_map = get_referenced_constraint_map(constraints + refs)
        for ref in ref_map.values():
            ref['columns'] = list(dict.fromkeys(ref['columns']))
        cb, kb, ib = (defaultdict(list), defaultdict(list), defaultdict(list))
        for r in columns:
            r['COMMENTS'] = col_comments.get((r['TABLE_NAME'], r['COLUMN_NAME']), '')
            cb[r['TABLE_NAME']].append(r)
        for r in constraints:
            kb[r['TABLE_NAME']].append(r)
        for r in indexes:
            ib[r['TABLE_NAME']].append(r)
        deps = query('SELECT NAME,TYPE,REFERENCED_OWNER,REFERENCED_NAME,REFERENCED_TYPE,REFERENCED_LINK_NAME FROM ALL_DEPENDENCIES WHERE OWNER=:schema', '对象依赖')
        db = defaultdict(list)
        for r in deps:
            db[r['TYPE'], r['NAME']].append(r)
        views = query('SELECT VIEW_NAME,TEXT FROM ALL_VIEWS WHERE OWNER=:schema', '视图 SQL')
        vb = {r['VIEW_NAME']: r['TEXT'] or '' for r in views}
        synonyms = query('SELECT SYNONYM_NAME,TABLE_OWNER,TABLE_NAME,DB_LINK FROM ALL_SYNONYMS WHERE OWNER=:schema', '同义词')
        sb = {r['SYNONYM_NAME']: r for r in synonyms}
        seq = query('SELECT SEQUENCE_NAME,MIN_VALUE,MAX_VALUE,INCREMENT_BY,CYCLE_FLAG,ORDER_FLAG,CACHE_SIZE,LAST_NUMBER FROM ALL_SEQUENCES WHERE SEQUENCE_OWNER=:schema', '序列')
        qb = {r['SEQUENCE_NAME']: r for r in seq}
        for key, o in rows.items():
            name, typ = (o['OBJECT_NAME'], o['OBJECT_TYPE'])
            o.update(columns=cb[name] if typ in ('TABLE', 'VIEW', 'MATERIALIZED VIEW') else [], constraints=kb[name] if typ in ('TABLE', 'VIEW', 'MATERIALIZED VIEW') else [], indexes=ib[name] if typ in ('TABLE', 'MATERIALIZED VIEW') else [], comment=table_comments.get(name, ''), dependencies=db[typ, name], ref_map=ref_map)
            if typ == 'VIEW':
                o['source'] = vb.get(name, '')
            if typ == 'SYNONYM':
                o['target'] = sb.get(name, {})
            if typ == 'SEQUENCE':
                o['sequence'] = qb.get(name, {})
            data['objects'][key] = o
    progress.progress(1.0, text=f"读取完成：{len(data['objects']):,} 个可见对象")
    return data

def _oracle_get_ddl(conn, o):
    if o['ddl'] is not None:
        return (o['ddl'], o['ddl_note'])
    typ, owner, name = (o['OBJECT_TYPE'], o['OWNER'], o['OBJECT_NAME'])
    metadata_type = {'MATERIALIZED VIEW': 'MATERIALIZED_VIEW', 'PACKAGE BODY': 'PACKAGE_BODY', 'TYPE BODY': 'TYPE_BODY'}.get(typ, typ)
    try:
        with conn.cursor() as c:
            c.execute('SELECT DBMS_METADATA.GET_DDL(:typ,:name,:owner) FROM DUAL', typ=metadata_type, name=name, owner=owner)
            ddl = read_lob(c.fetchone()[0]) or ''
        note = 'Oracle DBMS_METADATA 原始 DDL（可能包含存储属性；不是完整数据库备份）'
    except Exception as e:
        note = f'DBMS_METADATA 不可用：{e}。以下仅为结构/源码参考，不保证可执行或完整还原。'
        ddl = ''
        if typ == 'TABLE':
            ensure_object_parts(conn,o,['columns','constraints','refs'])
            ddl = build_table_ddl(owner, name, {name: o['columns']}, {name: o['constraints']}, o['ref_map'])
        elif typ == 'VIEW':
            ensure_object_parts(conn,o,['source'])
            if o['source']:
                ddl = build_view_ddl(owner, name, o['source'])
        elif typ == 'SYNONYM':
            ensure_object_parts(conn,o,['target'])
            if o.get('target'):
                t = o['target']
                ddl = f"CREATE SYNONYM {qname(owner)}.{qname(name)} FOR {qname(t['TABLE_OWNER'])}.{qname(t['TABLE_NAME'])}" + ('@' + t['DB_LINK'] if t['DB_LINK'] else '') + ';'
        elif typ in ('PROCEDURE', 'FUNCTION', 'PACKAGE', 'PACKAGE BODY', 'TRIGGER', 'TYPE', 'TYPE BODY'):
            w = []
            rs = safe_query(conn, 'SELECT TEXT FROM ALL_SOURCE WHERE OWNER=:owner AND NAME=:name AND TYPE=:typ ORDER BY LINE', {'owner': owner, 'name': name, 'typ': typ}, '源码', w)
            ddl = ''.join((str(r['TEXT'] or '') for r in rs))
            if w:
                note += ' ' + ' '.join(w)
        if not ddl:
            ddl = '-- 未取得 DDL；请参考本节可见的列、依赖或序列属性。'
    o['ddl'], o['ddl_note'] = (ddl, note)
    return (ddl, note)

def cell(value):
    return str('' if value is None else value).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('|', '&#124;').replace('`', '&#96;').replace('\r', '').replace('\n', '<br>')

def meaning(o, column, annotations):
    manual = annotations.get((o['OWNER'], o['OBJECT_NAME'], column), '')
    native = o['comment'] if not column else next((c.get('COMMENTS', '') for c in o['columns'] if c['COLUMN_NAME'] == column), '')
    parts = []
    alias = alias_for_table(o['OWNER'], o['OBJECT_NAME']) if not column else ''
    if alias:
        parts.append('[AST085 专属 Astro 业务备注：原附件映射，非数据库验证] ' + alias)
    if native:
        parts.append('[数据库 COMMENT] ' + native)
    if manual:
        parts.append('[用户补充，未由数据库验证] ' + manual)
    return '；'.join(parts) or '未提供业务说明（不推断）'

def filter_objects(objects, query, types, annotations, expand=True, mode='任一', include_sql=False):
    tokens = [t.casefold() for t in re.split('[,，\\s]+', query.strip()) if t]
    if not tokens:
        result=[k for k,o in objects.items() if o['OBJECT_TYPE'] in types]
        return result,{k:'' for k in result}
    result, reasons = ([], {})
    for key, o in objects.items():
        if o['OBJECT_TYPE'] not in types:
            continue
        fields = [('对象名', o['OWNER'] + '.' + o['OBJECT_NAME']), ('对象说明', meaning(o, '', annotations))]
        for c in o['columns']:
            fields.extend([(f"列 {c['COLUMN_NAME']}", c['COLUMN_NAME']), (f"列说明 {c['COLUMN_NAME']}", meaning(o, c['COLUMN_NAME'], annotations))])
        fields.extend((('依赖', r['REFERENCED_OWNER'] + '.' + r['REFERENCED_NAME']) for r in o['dependencies']))
        if o.get('target'):
            fields.append(('同义词目标', str(o['target'])))
        if include_sql:
            fields.append(('视图 SQL/已获取 DDL', o['source'] + ' ' + (o['ddl'] or '')))
        hits, labels = ([], [])
        for token in tokens:
            words = ALIASES.get(token, (token,)) if expand else (token,)
            found = [label for label, text in fields if any((word in str(text).casefold() for word in words))]
            hits.append(bool(found))
            labels.extend(found)
        if not tokens or (all(hits) if mode == '全部' else any(hits)):
            result.append(key)
            reasons[key] = '、'.join(dict.fromkeys(labels))[:300]
    return (result, reasons)

def _oracle_object_markdown(conn, o, annotations, include_ddl=True, include_indexes=True):
    ensure_object_parts(conn,o,['columns','constraints','refs','dependencies','source','target','sequence']+(['indexes'] if include_indexes else []))
    owner, name, typ = (o['OWNER'], o['OBJECT_NAME'], o['OBJECT_TYPE'])
    lines = [f'## `{cell(owner)}.{cell(name)}` — {typ}', '', f"- 状态：{cell(o['STATUS'])}", f"- 业务说明：{cell(meaning(o, '', annotations))}", '']
    if o['columns']:
        lines += ['### 列信息', '', '| 序号 | 列名 | Oracle 类型 | 可空 | 默认值/虚拟表达式 | 键标记 | 业务说明及来源 |', '|---|---|---|---|---|---|---|']
        for c in o['columns']:
            if c.get('HIDDEN_COLUMN') == 'YES':
                continue
            flags = sorted(set((r['CONSTRAINT_TYPE'] for r in o['constraints'] if r['COLUMN_NAME'] == c['COLUMN_NAME'])))
            values = [c.get('COLUMN_ID'), c['COLUMN_NAME'], oracle_type(c), c['NULLABLE'], c.get('DATA_DEFAULT'), '/'.join(flags), meaning(o, c['COLUMN_NAME'], annotations)]
            if c.get('VIRTUAL_COLUMN') == 'YES':
                values[4] = '虚拟列：' + str(values[4] or '')
            lines.append('| ' + ' | '.join((cell(v) for v in values)) + ' |')
        lines += ['', '键标记：P=主键，U=唯一约束，R=外键，C=检查约束。', '']
    grouped = defaultdict(list)
    for r in o['constraints']:
        grouped[r['CONSTRAINT_NAME']].append(r)
    if grouped:
        lines += ['### 约束与关联', '']
        for cname, rows in grouped.items():
            r = rows[0]
            cols = [x['COLUMN_NAME'] for x in sorted(rows, key=lambda x: x['POSITION'] or 0) if x['COLUMN_NAME']]
            desc = f"{r['CONSTRAINT_TYPE']} ({', '.join(cols)})；状态={r.get('STATUS')}；验证={r.get('VALIDATED')}；延迟={r.get('DEFERRABLE')}/{r.get('DEFERRED')}"
            if r['CONSTRAINT_TYPE'] == 'R':
                target = o['ref_map'].get((r['R_OWNER'], r['R_CONSTRAINT_NAME']))
                desc += f"；引用 {r['R_OWNER']}." + (target['table_name'] + ' (' + ', '.join(target['columns']) + ')' if target else f"[不可见约束 {r['R_CONSTRAINT_NAME']}]，目标列未知") + f"；删除规则={r['DELETE_RULE']}"
            if r['CONSTRAINT_TYPE'] == 'C':
                desc += '；CHECK=' + str(r.get('SEARCH_CONDITION') or '[不可见]')
            lines.append(f'- `{cell(cname)}`：{cell(desc)}')
        lines.append('')
    if o['dependencies']:
        lines += ['### 数据字典声明的依赖（不是自动推断的业务 JOIN）', '']
        for r in o['dependencies']:
            lines.append(f"- `{cell(r['REFERENCED_OWNER'])}.{cell(r['REFERENCED_NAME'])}` ({cell(r['REFERENCED_TYPE'])})" + (' @' + cell(r['REFERENCED_LINK_NAME']) if r['REFERENCED_LINK_NAME'] else ''))
        lines.append('')
    if o.get('target'):
        lines += ['### 同义词目标', '', cell(o['target']), '']
    if o.get('sequence'):
        lines += ['### 序列属性', '', cell(o['sequence']), '', '> LAST_NUMBER 可能是缓存边界，并非精确的下一值；不调用 NEXTVAL。', '']
    if include_indexes and o['indexes']:
        lines += ['### 索引（数据字典列信息；函数索引的隐藏列不能当作表达式）', '']
        ig = defaultdict(list)
        for r in o['indexes']:
            ig[r['OWNER'], r['INDEX_NAME']].append(r)
        for (io, ix), rs in ig.items():
            lines.append(f"- `{cell(io)}.{cell(ix)}`：{cell(rs[0]['INDEX_TYPE'])} / {cell(rs[0]['UNIQUENESS'])}；" + cell(', '.join((r['COLUMN_NAME'] + ' ' + str(r['DESCEND'] or '') for r in sorted(rs, key=lambda x: x['COLUMN_POSITION'] or 0)))))
        lines.append('')
    if include_ddl:
        ddl, note = get_ddl(conn, o)
        fence = '`' * max(3, max((len(x) for x in re.findall('`+', ddl)), default=0) + 1)
        lines += ['### DDL / 源码参考', '', '> ' + cell(note), '', fence + 'sql', ddl, fence, '']
    elif o['source']:
        fence = '`' * max(3, max((len(x) for x in re.findall('`+', o['source'])), default=0) + 1)
        lines += ['### 视图定义', '', fence + 'sql', o['source'], fence, '']
    return '\n'.join(lines)

def _oracle_export_markdown(conn, data, keys, annotations, info, include_ddl, include_indexes, progress):
    prior_warning_count=len(data['warnings'])
    if len(keys)>=8:prepare_export_parts(conn,data,keys,include_indexes,progress)
    counts = Counter((data['objects'][k]['OBJECT_TYPE'] for k in keys))
    lines = ['# Oracle 数据库结构与业务说明', '', f"- 导出时间：{datetime.now().astimezone().isoformat(timespec='seconds')}", f"- 数据源：{cell(info['dsn'])}", f"- 登录用户：{cell(info['user'])}", f"- Schema 范围：{cell(', '.join(info['owners']))}", f'- 本次导出：{len(keys)} 个对象；' + cell(dict(counts)), f"- 数据字典读取时间：{data['loaded']}", '', '> 本文用于辅助 SQL 编写，不是可执行的迁移/恢复脚本。仅覆盖当前账号在指定 Schema 中可见的受支持对象；权限不足不代表对象不存在。', '> 业务说明来自数据库 COMMENT 或明确标记的用户补充。无说明的列不会凭缩写被解释为已确认业务意义。', '> 未读取业务记录、状态码字典或业务文档；未取得的枚举意义需要另行核实。同名列、视图依赖不等于合法 JOIN 关系。', '> 不包含对象授权、完整分区/存储备份、数据库链接密码等；DDL 可能包含业务逻辑或默认值，请遵守公司数据分享规则。', '']
    if data['warnings']:
        lines += ['## 获取范围及警告', ''] + ['- ' + cell(w) for w in data['warnings']] + ['']
    warnings_in_header=len(data['warnings'])
    for i, k in enumerate(keys):
        progress.progress(i / max(1, len(keys)), text=f'生成 {i + 1}/{len(keys)}：{k[0]}.{k[2]}')
        lines.append(object_markdown(conn, data['objects'][k], annotations, include_ddl, include_indexes))
    if len(data['warnings'])>warnings_in_header:
        lines += ['## 导出过程中获取警告',''] + ['- '+cell(w) for w in data['warnings'][warnings_in_header:]] + ['']
    progress.progress(1.0, text='Markdown 已生成')
    return '\n'.join(lines)
SUPPORTED = ('TABLE', 'VIEW', 'MATERIALIZED VIEW', 'SYNONYM', 'SEQUENCE', 'INDEX', 'TRIGGER', 'PROCEDURE', 'FUNCTION', 'PACKAGE', 'PACKAGE BODY', 'TYPE', 'TYPE BODY')
ALIASES = {'order': ('order', 'ordno', 'ordline', 'ordseq', 'eorderid', '订单'), '订单': ('order', 'ordno', 'ordline', 'ordseq', 'eorderid', '订单'), '库存': ('库存', 'stock', 'inventory'), '商品': ('商品', 'article', 'partno', 'product'), '拣货': ('拣货', 'pick', 'picking'), '收货': ('收货', 'receipt', 'receiving')}


def metadata_detail(o):
    owner, name, typ = (o['OWNER'], o['OBJECT_NAME'], o['OBJECT_TYPE'])
    key = (owner, typ, name)
    st.subheader(f'对象详情：{owner}.{name} [{typ}]')
    st.info(meaning(o, '', st.session_state['annotations']))
    metrics = get_object_metrics(o)
    for col, label, value in zip(st.columns(5), ['字段数', '主键约束数', '外键约束数', '全部约束数', '索引数'], metrics):
        col.metric(label, value)
    tabs = st.tabs(['字段与注释', '主键', '外键关系', '约束', '索引', '可能关系', 'DDL / 依赖', '查询 SQL', '业务说明补充'], key='detail_tabs_' + repr(key), on_change='rerun')
    if tab_is_selected(tabs[0]):
        with tabs[0]:
            ensure_object_parts(get_connection(), o, ['columns'])
            rows = []
            for c in o['columns']:
                if c.get('HIDDEN_COLUMN') == 'YES':
                    continue
                row = dict(c)
                row['DB_TYPE' if is_mysql_family() else 'ORACLE_TYPE'] = oracle_type(c)
                row['BUSINESS_MEANING'] = meaning(o, c['COLUMN_NAME'], st.session_state['annotations'])
                rows.append(row)
            display_df(pd.DataFrame(rows), f'{owner}_{name}_columns', 'columns_' + repr(key))
    if tab_is_selected(tabs[1]):
        with tabs[1]:
            ensure_object_parts(get_connection(), o, ['constraints'])
            display_df(pd.DataFrame([r for r in o['constraints'] if r['CONSTRAINT_TYPE'] == 'P']), f'{owner}_{name}_primary_keys', 'pk_' + repr(key))
    if tab_is_selected(tabs[2]):
        with tabs[2]:
            st.markdown('#### 当前对象引用其他对象（真实外键）')
            try:
                display_df(memo_query(('fk_from', key), get_foreign_keys_from_table, owner, name), f'{owner}_{name}_fk_from', 'fkfrom_' + repr(key))
            except Exception as e:
                st.warning('外键获取失败：' + str(e))
            st.markdown('#### 其他对象引用当前对象（真实外键，含可见跨 Schema 引用）')
            try:
                display_df(memo_query(('fk_to', key), get_foreign_keys_to_table, owner, name), f'{owner}_{name}_fk_to', 'fkto_' + repr(key))
            except Exception as e:
                st.warning('反向外键获取失败：' + str(e))
    if tab_is_selected(tabs[3]):
        with tabs[3]:
            ensure_object_parts(get_connection(), o, ['constraints'])
            display_df(pd.DataFrame(o['constraints']), f'{owner}_{name}_constraints', 'constraints_' + repr(key))
    if tab_is_selected(tabs[4]):
        with tabs[4]:
            ensure_object_parts(get_connection(), o, ['indexes'])
            st.caption('MySQL/MariaDB 索引属于具体表；INDEX 对象名以 [表名,索引名] 标识避免 PRIMARY 等重名。完整原始索引选项以对应表 SHOW CREATE 为准。' if is_mysql_family() else '按 TABLE_OWNER 查询索引；函数索引隐藏列不能当作表达式。原始索引 DDL 请选择 INDEX 对象查看/导出。')
            display_df(pd.DataFrame(o['indexes']), f'{owner}_{name}_indexes', 'indexes_' + repr(key))
    if tab_is_selected(tabs[5]):
        with tabs[5]:
            st.warning('仅为未验证候选：同 Schema、同名 ID / CODE / NO / KEY 字段，且类型/长度一致。需进一步验证粒度、唯一性、复合键及业务上下文，不能据此认定 JOIN 正确。')
            if st.button('查找可能关系（按需查询）', key='rel_load_' + repr(key)):
                try:
                    df = get_possible_relations(owner, name)
                    if not df.empty:
                        df['SELECTED_TABLE_ALIAS'] = df['SELECTED_TABLE'].map(lambda x: alias_for_table(owner, x))
                        df['POSSIBLE_RELATED_TABLE_ALIAS'] = df['POSSIBLE_RELATED_TABLE'].map(lambda x: alias_for_table(owner, x))
                    st.session_state['detail_cache']['possible', key] = df
                except Exception as e:
                    st.warning('候选关系获取失败：' + str(e))
            if ('possible', key) in st.session_state['detail_cache']:
                display_df(st.session_state['detail_cache']['possible', key], f'{owner}_{name}_possible_relations', 'possible_' + repr(key))
    if tab_is_selected(tabs[6]):
        with tabs[6]:
            ensure_object_parts(get_connection(), o, ['dependencies', 'source', 'target', 'sequence'])
            st.markdown('#### 数据字典依赖（不等同于业务关联）')
            display_df(pd.DataFrame(o['dependencies']), f'{owner}_{name}_dependencies', 'deps_' + repr(key))
            if st.button('获取 / 查看原始 DDL', key='ddl_' + repr(key)):
                try:
                    get_ddl(get_connection(), o)
                except Exception as e:
                    st.error(str(e))
            if o['ddl'] is not None:
                st.caption(o['ddl_note'])
                st.code(o['ddl'], language='sql')
            elif o['source']:
                st.code(o['source'], language='sql')
            if is_mysql_family() and o.get('native_parameters'):st.dataframe(pd.DataFrame(o['native_parameters']),use_container_width=True,hide_index=True)
            if o.get('sequence'):
                st.json(o['sequence'])
                st.caption('LAST_NUMBER 可能是缓存边界，不调用 NEXTVAL。')
            if o.get('target'):
                st.json(o['target'])
    if tab_is_selected(tabs[7]):
        with tabs[7]:
            if typ in ('TABLE', 'VIEW', 'MATERIALIZED VIEW', 'SYNONYM'):
                sql = f'SELECT *\nFROM {qname(owner)}.{qname(name)}'
                st.code(sql + ('\nLIMIT 100' if is_mysql_family() else '\nWHERE ROWNUM <= 100'), language='sql')
                if st.button('跳转至 SQL 查询页', type='primary', key='goto_' + repr(key)):
                    jump_sql(sql)
            else:
                st.caption('此类型不是可直接 SELECT 的表/视图对象。')
    if tab_is_selected(tabs[8]):
        with tabs[8]:
            ensure_object_parts(get_connection(), o, ['columns'])
            fields = [''] + [c['COLUMN_NAME'] for c in o['columns'] if c.get('HIDDEN_COLUMN') != 'YES']
            field = st.selectbox('对象整体 / 列', fields, format_func=lambda x: x or '对象整体', key='annfield_' + repr(key))
            ak = (owner, name, field)
            editor_key = 'ann_' + repr(ak)
            if editor_key not in st.session_state:
                st.session_state[editor_key] = st.session_state['annotations'].get(ak, '')
            text = st.text_area('已确认的业务说明（不修改数据库，仅存在当前会话）', key=editor_key)
            save_col, clear_col = st.columns(2)
            save_col.button('保存补充说明', key='annsave_' + repr(ak), on_click=save_annotation, args=(ak, editor_key))
            clear_col.button('清除补充说明', key='annclear_' + repr(ak), on_click=clear_annotation, args=(ak, editor_key))
            feedback = st.session_state.pop('ann_feedback_' + repr(ak), None)
            if feedback:
                level, message = feedback
                if level == 'success':
                    st.success(message)
                elif level == 'warning':
                    st.warning(message)
                else:
                    st.info(message)
            st.caption('导出时标记“用户补充，未由数据库验证”；断开会话后不保留。')


def metadata_page():
    st.header('数据字典查询与 Markdown 导出')
    st.info('保留原钻取路径：单击 Schema 行 → Owner 概览与对象清单 → 单击对象行 → 详情。可批量读取多个 Schema，所有 Markdown 导出共用本页入口。')
    if st.button('刷新 Schema 统计 / 清除查询缓存'):
        st.session_state.pop('summary',None);st.session_state['detail_cache']={};st.session_state['xlsx_cache']={}
        st.session_state.pop('catalog',None);st.session_state.pop('catalog_owners',None);st.session_state.pop('md_export',None)
    try:
        if 'summary' not in st.session_state:st.session_state['summary']=schema_summary()
        summary=st.session_state['summary']
    except Exception as e:st.error('统计读取失败：'+str(e));return
    st.subheader('1. Schema 数量统计（账号可见范围）')
    row=select_row(summary,'schema_rows','OWNER');download_df_button(summary,'schema_summary',key='schema_summary')
    if row:st.session_state['selected_owner']=row['OWNER']
    if 'selected_owner' not in st.session_state:
        default='AST085' if 'AST085' in summary['OWNER'].tolist() else st.session_state['info']['user']
        if default in summary['OWNER'].tolist():st.session_state['selected_owner']=default
    owner=st.session_state.get('selected_owner')
    if not owner:st.info('请选择上方一个 Schema。');return
    st.subheader('2. Owner 详情：'+owner)
    try:
        values=memo_query(('overview',owner),get_owner_overview,owner)
        for col,label,value in zip(st.columns(4),['表数量','字段数量（含视图列）','主键约束','外键约束'],values):col.metric(label,f'{value:,}')
    except Exception as e:st.warning('Owner 概览获取失败：'+str(e))
    try:render_owner_object_summary(owner)
    except Exception as e:st.warning('Owner 对象类型统计获取失败：'+str(e))
    render_astro_schema_remark(owner)
    with st.expander('批量读取 / 多 Schema 范围',expanded='catalog' not in st.session_state):
        defaults=st.session_state.get('catalog_owners',[owner])
        scopes=st.multiselect('读取哪些可见 Schema',summary['OWNER'].tolist(),default=defaults,key='bulk_scopes')
        st.caption('INFORMATION_SCHEMA 仅返回账号可见元数据；OWNER 表示数据库/Schema，不保证覆盖服务器全部对象。' if is_mysql_family() else 'ALL_* 仅返回账号可见元数据；不保证覆盖整个数据库。')
        if st.button('读取 / 刷新所选 Schema 的全部元数据',type='primary'):
            if scopes:
                try:load_snapshot(scopes)
                except Exception as e:st.error('读取失败，保留之前快照：'+str(e))
            else:st.warning('至少选择一个 Schema。')
    try:ensure_owner_listing(owner)
    except Exception as e:st.error('基本清单读取失败，可刷新或重试：'+str(e));return
    if 'catalog' not in st.session_state:return
    data=st.session_state['catalog'];st.caption('当前快照：'+', '.join(st.session_state['catalog_owners'])+' · '+data['loaded'])
    if data['warnings']:
        with st.expander(f"元数据获取警告（{len(data['warnings'])}）"):
            for w in data['warnings']:st.warning(w)
    st.subheader('3. 对象检索与清单')
    view_scope=st.radio('展示范围',['当前 Owner','全部已读取 Schema'],horizontal=True)
    objects={k:o for k,o in data['objects'].items() if view_scope.startswith('全部') or k[0]==owner}
    available=list(dict.fromkeys(o['OBJECT_TYPE'] for o in objects.values()))
    types=st.multiselect('对象类型',available,default=[t for t in ('TABLE','VIEW','MATERIALIZED VIEW','SYNONYM','SEQUENCE') if t in available],key='types_'+owner+'_'+view_scope)
    a,b,c=st.columns(3)
    name_kw=a.text_input('按对象名搜索（原表名搜索）',key='table_keyword');alias_kw=b.text_input('按 TABLE_ALIAS 搜索',key='alias_keyword');column_kw=c.text_input('按字段名搜索对象',key='column_keyword')
    query=st.text_input('综合业务关键词（名称、别名、列、COMMENT、用户说明及依赖）',placeholder='order、订单、stock、PARTNO')
    a,b,c=st.columns(3);expand=a.checkbox('启用业务搜索别名',True);mode=b.selectbox('多个综合关键词',['任一','全部']);search_sql=c.checkbox('搜索视图 SQL / 已获取 DDL',False)
    st.caption('名称/别名/字段专项条件之间为 AND；均为字面包含搜索，非正则。综合搜索别名仅用于召回，不证明字段业务意义。')
    # First apply inexpensive name/type/alias filters, then ask Oracle for matching
    # column/dependency rows only if those search fields are actually needed.
    candidates={k:o for k,o in objects.items() if o['OBJECT_TYPE'] in types and (not name_kw or name_kw.casefold() in k[2].casefold()) and (not alias_kw or alias_kw.casefold() in alias_for_table(k[0],k[2]).casefold())}
    projected=search_projection(candidates,query,column_kw,search_sql,expand,st.session_state['annotations'])
    keys,reasons=filter_objects(projected,query,types,st.session_state['annotations'],expand,mode,search_sql)
    if column_kw:keys=[k for k in keys if any(column_kw.casefold() in c['COLUMN_NAME'].casefold() for c in projected[k]['columns'])]
    records=[]
    for k in keys:
        o=objects[k];r=o
        records.append({'KEY':repr(k),'OWNER':k[0],'OBJECT_TYPE':k[1],'TABLE_NAME':k[2],'TABLE_ALIAS':alias_for_table(k[0],k[2]),'COLUMN_COUNT':o.get('COLUMN_COUNT',sum(c.get('HIDDEN_COLUMN')!='YES' for c in o['columns'])),'NUM_ROWS':r.get('NUM_ROWS'),'LAST_ANALYZED':r.get('LAST_ANALYZED'),'COMMENT':o['comment'],'MATCH_REASON':reasons[k]})
    frame=pd.DataFrame(records);st.write(f'匹配 **{len(keys):,}** 个对象；NUM_ROWS 为优化器统计，非当前精确行数。')
    if is_mysql_family():st.caption('MySQL/MariaDB 的 NUM_ROWS 来自 TABLE_ROWS，部分引擎仅为估计值；未提供 LAST_ANALYZED，不使用 UPDATE_TIME 冒充分析时间。')
    page_size=st.selectbox('每页对象数',[25,50,100,'所有'],index=1)
    pages,_,_,_=pagination_bounds(len(keys),page_size)
    paging_key='object_page_'+str(page_size)
    # Clamp before the widget is instantiated if filtering reduces total pages.
    current=min(max(1,int(st.session_state.get(paging_key,1))),pages)
    st.session_state[paging_key]=current
    page=st.number_input('页码',min_value=1,max_value=pages,step=1,key=paging_key,disabled=page_size=='所有')
    pages,page,start,end=pagination_bounds(len(keys),page_size,page)
    st.caption(f'共 {pages} 页 · 当前第 {page} 页 · 匹配 {len(keys):,} 个对象'+(f' · 展示第 {start+1}–{end} 个' if keys else ''))
    shown=keys[start:end];page_frame=frame.iloc[start:end] if not frame.empty else frame
    selected=select_row(page_frame,'object_rows','KEY');download_df_button(frame,'filtered_objects',key='filtered_objects')
    chosen=next((k for k in shown if selected and repr(k)==selected['KEY']),None)
    if chosen:st.session_state['selected_object']=chosen
    chosen=st.session_state.get('selected_object')
    if chosen in shown:metadata_detail(objects[chosen])
    else:st.info('单击对象行展开原脚本各项详情。')
    st.divider();st.subheader('4. Markdown 导出（统一入口）')
    scope=st.radio('导出范围',['当前筛选结果（所有页）','当前页','当前查看对象','全部已读取 Schema 的受支持对象'],horizontal=True)
    include_ddl=st.checkbox('包含 DDL（优先原始 DDL，失败时标记降级）',True);include_indexes=st.checkbox('包含表/物化视图的索引字典信息',True)
    include_incoming=st.checkbox('包含反向外键（按 Schema 批量额外查询）',True);include_possible=st.checkbox('包含已点击获取的未验证候选关系（不自动扫描全库）',False)
    st.caption('完整索引 DDL 需勾选 INDEX 或导出全部对象；数千对象原始 DDL 逐对象读取，可能较慢。')
    export_keys=keys if scope.startswith('当前筛选') else shown if scope=='当前页' else ([chosen] if chosen in objects else []) if scope=='当前查看对象' else list(data['objects'])
    if st.button(f'生成 Markdown：{len(export_keys):,} 个对象',disabled=not export_keys):
        try:
            content=export_markdown(get_connection(),data,export_keys,st.session_state['annotations'],dict(st.session_state['info'],owners=st.session_state['catalog_owners']),include_ddl,include_indexes,st.progress(0.0));append=[]
            if include_incoming:
                for own in dict.fromkeys(k[0] for k in export_keys):
                    try:
                        df=get_incoming_schema(own);wanted={(k[0],k[2]) for k in export_keys}
                        if not df.empty:df=df[[ (r['PARENT_OWNER'],r['PARENT_TABLE']) in wanted for r in df.to_dict('records') ]]
                        if not df.empty:append+=['## 反向外键关系：'+cell(own),'',df_markdown(df),'']
                    except Exception as e:append+=['> 反向外键关系未取得：'+cell(e),'']
            if include_possible:
                for k in export_keys:
                    df=st.session_state['detail_cache'].get(('possible',k))
                    if df is not None and not df.empty:append+=['## 未验证候选关系：'+cell(k[0]+'.'+k[2]),'', '> 同名/同类型/同长度只是候选证据，不代表正确 JOIN。','',df_markdown(df),'']
            content+='\n\n'+'\n'.join(append);stamp=datetime.now().strftime('%Y%m%d_%H%M%S')
            st.session_state['md_export']={'bytes':content.encode('utf-8'),'filename':f'oracle_metadata_{stamp}.md','count':len(export_keys),'scope':scope,'stamp':stamp}
        except Exception as e:st.error('生成失败：'+str(e))
    if 'md_export' in st.session_state:
        e=st.session_state['md_export'];st.info(f"已生成快照：{e['count']:,} 个对象 · {e['scope']} · {e['stamp']}；改变筛选/设置后请重新生成。")
        st.download_button('下载 Markdown',e['bytes'],file_name=e['filename'],mime='text/markdown; charset=utf-8')


def sql_page():
    st.header('SQL 查询');st.warning('仅接受单条 SELECT / WITH，屏蔽常见写入、系统包和序列访问，并使用 READ ONLY 事务。但不能保证用户函数、自治事务或外部副作用绝对安全；请使用 DBA 授权的最小权限只读账号，不执行不可信 SQL。')
    sql=st.text_area('请输入 SQL',height=300,key='sql_editor')
    with st.expander('绑定变量（JSON 对象，不写入历史）'):bind_text=st.text_area('例如 {"order_no":"123"} 对应 :order_no',value='{}',key='bind_json')
    left,right=st.columns(2);mode=left.radio('结果行数模式',['限制行数','显示并导出全部结果行']);limit=int(right.number_input('最大返回行数',1,1000000,DEFAULT_MAX_ROWS,100)) if mode=='限制行数' else None;confirm=True
    if not limit:
        st.warning('全量模式分批读取但仍需保存在内存；结果及 CSV/XLSX 导出可能占用大量内存，请确认规模或主动过滤 SQL。');confirm=st.checkbox('我确认需要加载全部结果行')
    if st.button('运行 SQL',type='primary',disabled=not confirm):
        ok,msg,normalized=validate_sql(sql);st.session_state.pop('query_result',None)
        if not ok:st.error(msg);save_query_history(sql,False,error_message=msg,result_mode=mode)
        else:
            try:
                binds=json.loads(bind_text)
                if not isinstance(binds,dict):raise ValueError('绑定变量必须为 JSON 对象。')
                st.session_state['run_binds']=binds;df,elapsed=execute_user_sql(normalized,limit,st.empty())
                st.session_state['query_result']={'df':df,'sql':sql,'elapsed':elapsed,'mode':mode,'limit':limit};save_query_history(sql,True,len(df),result_mode=mode)
            except Exception as e:st.error('SQL 执行失败：'+str(e));save_query_history(sql,False,error_message=str(e),result_mode=mode)
            finally:st.session_state.pop('run_binds',None)
    if 'query_result' in st.session_state:
        result=st.session_state['query_result'];df=result['df'];st.success(f"已执行快照：{len(df):,} 行 · {result['elapsed']:.2f} 秒 · {result['mode']}")
        if sql!=result['sql']:st.info('编辑器已改变；以下仍是上一次执行结果，请重新运行更新。')
        st.dataframe(df,use_container_width=True);download_df_button(df,'query_result',key='query_result')
        st.caption('可能触发电子表格公式的文本会加前缀保护；超过 Excel 行数拆分工作表，超长单元格提示改用 CSV，不静默截断。')


def history_page():
    st.header('SQL 历史记录');st.caption('默认会话内存；可明确开启 SQLite 持久化。只记录 SQL、状态、行数、连接标识，不记录密码、绑定变量或结果。SQL 字面量可能敏感，请谨慎开启。')
    st.checkbox('启用本机 SQLite 历史持久化（运行时可能创建数据库文件）',key='persist_history')
    if st.session_state['persist_history']:st.text_input('历史数据库路径（可指向原脚本已有数据库）',key='history_path')
    limit=st.number_input('读取最近条数',1,10000,200)
    try:df=load_query_history(limit)
    except Exception as e:st.error('历史读取失败：'+str(e));return
    if df.empty:st.info('暂无记录。');return
    keyword=st.text_input('按 SQL 内容搜索')
    if keyword:df=df[df['sql_text'].fillna('').str.contains(keyword,case=False,regex=False)]
    display_df(df,'sql_history','sql_history')
    if not df.empty:
        selected=st.selectbox('选择历史 SQL',df['id'].tolist());record=df[df['id']==selected].iloc[0];st.code(record['sql_text'],language='sql')
        if st.button('加载并跳转 SQL 查询页',type='primary'):jump_sql(record['sql_text'])
    with st.expander('清除历史'):
        confirmed=st.checkbox('确认删除会话历史及当前启用的数据库内历史记录')
        if st.button('清空历史',disabled=not confirmed):
            try:
                if st.session_state['persist_history']:
                    init_history_db()
                    with sqlite3.connect(str(history_path())) as conn:conn.execute('DELETE FROM query_history')
                st.session_state['history']=[];st.rerun()
            except Exception as e:st.error(str(e))


def alias_page(owner=None):
    owner=owner if owner is not None else st.session_state.get('selected_owner')
    if not astro_schema_scope(owner):return
    st.caption('专属备注范围：dscn085-lx2310.ikea.com:1521/acd085db.ikea.com → AST085；不适用于其他数据库或 Schema。')
    st.header('Astro 业务别名表');st.caption(f'完整保留原附件 {len(AST085_TABLE_ALIAS)} 条别名；原脚本来源标注 tables_alias.xlsx，不是数据库 COMMENT，也不是推断的列意义。')
    keyword=st.text_input('搜索表名 / 英文业务别名');df=pd.DataFrame([{'ALIAS_SCOPE':'Astro（指定 Oracle 服务的 AST085 专属备注）','TABLE_NAME':k,'TABLE_ALIAS':v} for k,v in sorted(AST085_TABLE_ALIAS.items())])
    if keyword:df=df[df['TABLE_NAME'].str.contains(keyword,case=False,regex=False)|df['TABLE_ALIAS'].str.contains(keyword,case=False,regex=False)]
    display_df(df,'Astro_table_alias','Astro_table_alias')


def app():
    if not hasattr(st,'tabs') or tuple(int(x) for x in re.findall(r'\d+',st.__version__)[:2])<(1,55):
        st.error('此版按需标签页需要 Streamlit 1.55 或更高版本。请关闭服务后双击脚本并同意升级，或执行 pip install "streamlit>=1.55,<2"。');return
    st.set_page_config(page_title=database_kind()+' 元数据与 SQL 综合工具',page_icon='🗄️',layout='wide')
    st.markdown('<style>.stApp{background:#f5f7fb}h1,h2,h3{color:#12365a}[data-testid=stSidebar]{background:#eaf0f7}.block-container{padding-top:1.5rem}div.stButton>button{border-radius:9px}</style>',unsafe_allow_html=True)
    st.title('🗄️ '+database_kind()+' 元数据与 SQL 综合工具');st.caption('原附件钻取/SQL 工具为主 · 业务别名 · 表/视图等元数据 · Markdown/CSV/XLSX · SQL 查询与历史')
    defaults={'annotations':{},'history':[],'persist_history':False,'history_path':str(Path.home()/'.oracle_metadata_tool'/'query_history.db'),'sql_editor':'SELECT *\nFROM your_owner.your_table_name','nav_page':'数据字典与导出'}
    for key,value in defaults.items():st.session_state.setdefault(key,value)
    if st.session_state.pop('clear_password',False):st.session_state.pop('login_password',None)
    if 'pending_sql' in st.session_state:st.session_state['sql_editor']=st.session_state.pop('pending_sql')
    if 'pending_nav_page' in st.session_state:st.session_state['nav_page']=st.session_state.pop('pending_nav_page')
    if st.session_state.get('nav_page')=='Astro 业务别名':st.session_state['nav_page']='数据字典与导出'
    if st.session_state.get('login_error'):st.error(st.session_state.pop('login_error'))
    if 'conn' in st.session_state:process_metadata_refresh_request()
    with st.sidebar:
        st.header('数据库连接 / 登录')
        if 'conn' not in st.session_state:
            login_db=st.selectbox('数据库类型',['Oracle','MySQL','MariaDB'],key='login_database_type',on_change=clear_login_password_on_database_change)
            with st.form('login_form'):
                if login_db=='Oracle':
                    style=st.radio('连接输入方式',['Host / Port / Service','完整 DSN']);host=st.text_input('Host',DEFAULT_HOST);port=st.number_input('Port',1,65535,min(65535,max(1,DEFAULT_PORT)));service=st.text_input('Service Name',DEFAULT_SERVICE_NAME)
                    dsn=st.text_input('完整 DSN（仅完整 DSN 模式使用）',f'{DEFAULT_HOST}:{DEFAULT_PORT}/{DEFAULT_SERVICE_NAME}');user=st.text_input('Username',DEFAULT_USER);pwd=st.text_input('Password',type='password',key='login_password')
                    mode=st.selectbox('驱动',['Thin（默认）','Thick（需 Oracle Client）']);client=st.text_input('Thick Client 目录（可空）');timeout=st.number_input('连接 / 单次数据库调用超时（秒）',10,600,120);login=st.form_submit_button('连接',type='primary')
                else:
                    style=st.radio('连接输入方式',['Host / Port / Database','完整 DSN'])
                    host=st.text_input('Host',os.getenv('MYSQL_HOST','127.0.0.1'),key='mysql_login_host')
                    try:default_mysql_port=int(os.getenv('MYSQL_PORT','3306'))
                    except ValueError:default_mysql_port=3306
                    port=st.number_input('Port',1,65535,min(65535,max(1,default_mysql_port)),key='mysql_login_port')
                    service=st.text_input('Database / Schema（可空）',os.getenv('MYSQL_DATABASE',''),key='mysql_login_database')
                    dsn=st.text_input('完整 DSN（仅完整 DSN 模式使用）','127.0.0.1:3306/',key='mysql_login_dsn')
                    user=st.text_input('Username',os.getenv('MYSQL_USER',''),key='mysql_login_user')
                    pwd=st.text_input('Password',type='password',key='login_password')
                    tls=st.checkbox('启用 TLS 并验证证书/主机名',True,key='mysql_login_tls')
                    ca_file=st.text_input('CA 证书路径（可空，默认系统信任库）',key='mysql_login_ca')
                    mode='MySQL 原生驱动';client=''
                    timeout=st.number_input('连接 / 单次数据库调用超时（秒）',10,600,120)
                    login=st.form_submit_button('连接',type='primary')
            st.caption('兼容环境变量和已有 .env 的主机/端口/服务/用户配置；不自动读取 ORACLE_PASSWORD。密码不写入磁盘或全局缓存。' if login_db=='Oracle' else '支持 MYSQL_HOST/PORT/DATABASE/USER 环境配置；密码独立输入、不持久化。TLS 默认校验 CA 和主机名；仅在符合公司安全要求的可信环境中考虑关闭。')
            if login:
                conn=None
                try:
                    if not user.strip() or not pwd:raise ValueError('请输入用户名与密码。')
                    if login_db=='Oracle':
                        if mode.startswith('Thick'):oracledb.init_oracle_client(lib_dir=client.strip() or None)
                        actual=oracledb.makedsn(host.strip(),int(port),service_name=service.strip()) if style.startswith('Host') else dsn.strip();conn=oracledb.connect(user=user.strip(),password=pwd,dsn=actual,tcp_connect_timeout=float(timeout));conn.call_timeout=int(timeout*1000)
                        with conn.cursor() as c:c.execute("SELECT SYS_CONTEXT('USERENV','SESSION_USER') FROM DUAL");actual_user=c.fetchone()[0]
                        st.session_state['conn']=conn;st.session_state['info']={'user':actual_user,'dsn':f'{host.strip()}:{int(port)}/{service.strip()}' if style.startswith('Host') else dsn.strip()}
                    else:
                        if style=='完整 DSN':host,port,service=parse_mysql_dsn(dsn)
                        conn,native_info=connect_mysql_family(host.strip(),int(port),service.strip(),user.strip(),pwd,timeout,tls,ca_file.strip(),login_db)
                        st.session_state['conn']=conn;st.session_state['info']=native_info
                except Exception as e:
                    if conn:
                        try:conn.close()
                        except Exception:pass
                    st.session_state['login_error']='登录失败：'+str(e)+('。检查公司网络/VPN、服务名和账号；旧版/加密问题请与 DBA 核实 Thick 模式。' if login_db=='Oracle' else '。检查主机/端口、数据库、权限、认证插件与 TLS/CA；不会静默降级为未验证连接。')
                finally:st.session_state['clear_password']=True;pwd=None
                st.rerun()
        else:
            st.success('已连接：'+st.session_state['info']['user']);st.caption(st.session_state['info']['dsn'])
            if is_mysql_family():st.caption('数据库类型：'+database_kind()+' · 版本：'+st.session_state['info'].get('version','')+' · TLS：'+('已加密' if st.session_state['info'].get('tls') else '未启用'))
            if st.button('连接检测'):
                try:get_connection().ping();st.success('连接正常')
                except Exception as e:st.error('连接已失效，请断开重新登录：'+str(e))
            if st.button('断开 / 清空连接会话'):reset_connection();st.rerun()
            render_metadata_refresh_controls()
        st.caption('连接不采用跨浏览器共享缓存。MySQL/MariaDB 使用原生驱动与本数据库 SQL 方言。' if is_mysql_family() else 'Thin/Thick 初始化后不能随意切换，请关闭服务重启。连接不采用跨浏览器共享缓存。');st.divider()
        page=st.radio('功能菜单',['数据字典与导出','SQL 查询','SQL 历史记录'],key='nav_page')
    if 'conn' not in st.session_state:
        st.info('请左侧登录。双击关联到 Python 的本文件即可启动一个本机网页服务。')
        with st.expander('使用说明 / 功能范围',expanded=True):
            st.markdown('- 保留 Schema → 对象钻取、概览、行数统计、字段、主键、双向外键、约束、索引及未验证候选关系。\n- 扩展表、视图、物化视图、同义词、序列、索引、触发器、过程/函数、包、类型；多 Schema 元数据和 Markdown 导出。\n- 数据库 COMMENT 和用户补充说明分开标记，未知字段不猜测。\n- SQL 行数限制/全量结果、绑定变量、结果保留、CSV/XLSX 与可复用历史。\n- 只交付本 Python 脚本；运行时下载和可选历史持久化由用户操作。\n- Python 3.10+；需能访问公司数据库。关闭浏览器不会停止服务，请关闭启动终端或 Ctrl+C。\n- ALL_* 取决于账号权限；DDL 不是完整备份。')
        return
    try:
        if page=='数据字典与导出':metadata_page()
        elif page=='SQL 查询':sql_page()
        elif page=='SQL 历史记录':history_page()
    except Exception as e:st.error('页面操作失败：'+str(e)+'。可刷新元数据、检测连接或断开重连。')
    st.caption('仅监听 127.0.0.1。请遵守公司权限与数据分享规则，勿将未经批准的结构、SQL 或业务记录上传外部 AI。')



# ------------------------------------------------------------------
# 按需求分层读取：对象清单 -> 搜索命中项 -> 单对象/当前标签页 -> 导出范围。
# 不在选择 Owner 时读取全 Schema 的 DATA_DEFAULT/LONG、约束、索引、视图 SQL。
# ------------------------------------------------------------------
def catalog_warnings():
    return st.session_state.setdefault('catalog', {'objects':{}, 'warnings':[], 'loaded':datetime.now().astimezone().isoformat(timespec='seconds')})['warnings']


def light_query(conn,sql,params,label,required=False):
    return safe_query(conn,sql,params,label,catalog_warnings(),required)


def _oracle_load_owner_listing(owner):
    conn=get_connection();params={'owner':owner}
    objects=light_query(conn,
        'SELECT OWNER,OBJECT_NAME,OBJECT_TYPE,STATUS FROM ALL_OBJECTS WHERE OWNER=:owner AND SUBOBJECT_NAME IS NULL ORDER BY OBJECT_TYPE,OBJECT_NAME',
        params,'对象基本清单',True)
    comments=light_query(conn,'SELECT TABLE_NAME,COMMENTS FROM ALL_TAB_COMMENTS WHERE OWNER=:owner',params,'对象注释')
    stats=light_query(conn,'SELECT TABLE_NAME,NUM_ROWS,LAST_ANALYZED FROM ALL_TABLES WHERE OWNER=:owner',params,'表统计')
    # Only aggregates are transferred; no column names, defaults, LOBs, constraints or source.
    counts=light_query(conn,'SELECT TABLE_NAME,COUNT(*) COLUMN_COUNT FROM ALL_TAB_COLUMNS WHERE OWNER=:owner GROUP BY TABLE_NAME',params,'对象字段数')
    cm={r['TABLE_NAME']:r['COMMENTS'] or '' for r in comments}
    sm={r['TABLE_NAME']:r for r in stats};nm={r['TABLE_NAME']:int(r['COLUMN_COUNT']) for r in counts}
    listing={}
    for row in objects:
        if row['OBJECT_TYPE'] not in SUPPORTED:continue
        name,typ=row['OBJECT_NAME'],row['OBJECT_TYPE'];sr=sm.get(name,{})
        listing[(owner,typ,name)]=dict(row,columns=[],constraints=[],indexes=[],dependencies=[],comment=cm.get(name,''),
            source='',ddl=None,ddl_note='',ref_map={},_parts=set(),_light=True,
            COLUMN_COUNT=nm.get(name,0) if typ in ('TABLE','VIEW','MATERIALIZED VIEW') else 0,
            NUM_ROWS=sr.get('NUM_ROWS') if typ in ('TABLE','MATERIALIZED VIEW') else None,
            LAST_ANALYZED=sr.get('LAST_ANALYZED') if typ in ('TABLE','MATERIALIZED VIEW') else None)
    return listing


def ensure_owner_listing(owner):
    existing=st.session_state.get('catalog')
    if existing and owner in st.session_state.get('catalog_owners',[]):return existing
    # Do not discard or reread other owners when switching selection.
    previous=existing or {'objects':{},'warnings':[],'loaded':datetime.now().astimezone().isoformat(timespec='seconds')}
    st.session_state['catalog']=previous
    with st.spinner('读取所选 Owner 的对象基本清单…'):
        listing=load_owner_listing(owner)
    previous['objects'].update(listing)
    previous['loaded']=datetime.now().astimezone().isoformat(timespec='seconds')
    previous.setdefault('owner_loaded',{})[owner]=previous['loaded']
    st.session_state['catalog_owners']=list(dict.fromkeys(st.session_state.get('catalog_owners',[])+[owner]))
    st.session_state.setdefault('detail_cache',{})
    st.session_state.setdefault('xlsx_cache',{})
    st.session_state.pop('md_export',None)
    return previous


def _oracle_ensure_object_parts(conn,o,parts):
    # Full snapshots created by the explicit bulk button remain compatible.
    if not o.get('_light',False):return o
    loaded=o.setdefault('_parts',set());owner,name,typ=o['OWNER'],o['OBJECT_NAME'],o['OBJECT_TYPE']
    params={'owner':owner,'name':name}
    def query(sql,label):return light_query(conn,sql,params,f'{owner}.{name} {label}')
    for part in parts:
        if part in loaded:continue
        if part=='columns':
            if typ in ('TABLE','VIEW','MATERIALIZED VIEW'):
                try:
                    with conn.cursor() as c:
                        c.arraysize=500
                        rows=meta_get_columns(c,owner,name)
                except Exception as e:
                    catalog_warnings().append(f'{owner}.{name} ALL_TAB_COLS 读取失败，回退普通列：{e}')
                    rows=query('SELECT OWNER,TABLE_NAME,COLUMN_ID,COLUMN_NAME,DATA_TYPE,DATA_LENGTH,CHAR_LENGTH,CHAR_USED,DATA_PRECISION,DATA_SCALE,NULLABLE,DATA_DEFAULT FROM ALL_TAB_COLUMNS WHERE OWNER=:owner AND TABLE_NAME=:name ORDER BY COLUMN_ID','普通列')
                comments=query('SELECT COLUMN_NAME,COMMENTS FROM ALL_COL_COMMENTS WHERE OWNER=:owner AND TABLE_NAME=:name','列注释')
                cm={r['COLUMN_NAME']:r['COMMENTS'] or '' for r in comments}
                for row in rows:row['COMMENTS']=cm.get(row['COLUMN_NAME'],'')
                o['columns']=rows
                o['COLUMN_COUNT']=sum(r.get('HIDDEN_COLUMN')!='YES' for r in rows)
        elif part=='constraints':
            if typ in ('TABLE','VIEW','MATERIALIZED VIEW'):
                try:
                    with conn.cursor() as c:o['constraints']=meta_get_constraints(c,owner,name)
                except Exception as e:catalog_warnings().append(f'{owner}.{name} 约束读取失败：{e}')
        elif part=='indexes':
            if typ in ('TABLE','MATERIALIZED VIEW'):
                try:
                    with conn.cursor() as c:o['indexes']=meta_get_indexes(c,owner,name)
                except Exception as e:catalog_warnings().append(f'{owner}.{name} 索引读取失败：{e}')
        elif part=='refs':
            ensure_object_parts(conn,o,['constraints'])
            rows=query("SELECT R.OWNER,R.TABLE_NAME,R.CONSTRAINT_NAME,R.CONSTRAINT_TYPE,RC.COLUMN_NAME,RC.POSITION FROM ALL_CONSTRAINTS R JOIN ALL_CONS_COLUMNS RC ON R.OWNER=RC.OWNER AND R.CONSTRAINT_NAME=RC.CONSTRAINT_NAME AND R.TABLE_NAME=RC.TABLE_NAME WHERE EXISTS (SELECT 1 FROM ALL_CONSTRAINTS C WHERE C.OWNER=:owner AND C.TABLE_NAME=:name AND C.CONSTRAINT_TYPE='R' AND C.R_OWNER=R.OWNER AND C.R_CONSTRAINT_NAME=R.CONSTRAINT_NAME)",'外键目标') if typ in ('TABLE','VIEW','MATERIALIZED VIEW') else []
            o['ref_map']=get_referenced_constraint_map(o['constraints']+rows)
            for target in o['ref_map'].values():target['columns']=list(dict.fromkeys(target['columns']))
        elif part=='dependencies':
            o['dependencies']=light_query(conn,'SELECT NAME,TYPE,REFERENCED_OWNER,REFERENCED_NAME,REFERENCED_TYPE,REFERENCED_LINK_NAME FROM ALL_DEPENDENCIES WHERE OWNER=:owner AND NAME=:name AND TYPE=:typ',dict(params,typ=typ),f'{owner}.{name} 依赖')
        elif part=='source':
            if typ=='VIEW':
                rows=query('SELECT TEXT FROM ALL_VIEWS WHERE OWNER=:owner AND VIEW_NAME=:name','视图 SQL')
                o['source']=rows[0]['TEXT'] or '' if rows else ''
        elif part=='target':
            if typ=='SYNONYM':
                rows=query('SELECT SYNONYM_NAME,TABLE_OWNER,TABLE_NAME,DB_LINK FROM ALL_SYNONYMS WHERE OWNER=:owner AND SYNONYM_NAME=:name','同义词目标')
                o['target']=rows[0] if rows else {}
        elif part=='sequence':
            if typ=='SEQUENCE':
                rows=query('SELECT SEQUENCE_NAME,MIN_VALUE,MAX_VALUE,INCREMENT_BY,CYCLE_FLAG,ORDER_FLAG,CACHE_SIZE,LAST_NUMBER FROM ALL_SEQUENCES WHERE SEQUENCE_OWNER=:owner AND SEQUENCE_NAME=:name','序列属性')
                o['sequence']=rows[0] if rows else {}
        loaded.add(part)
    return o


def _oracle_get_object_metrics(o):
    if not o.get('_light',False):
        return [sum(c.get('HIDDEN_COLUMN')!='YES' for c in o['columns']),
                len({r['CONSTRAINT_NAME'] for r in o['constraints'] if r['CONSTRAINT_TYPE']=='P'}),
                len({r['CONSTRAINT_NAME'] for r in o['constraints'] if r['CONSTRAINT_TYPE']=='R'}),
                len({r['CONSTRAINT_NAME'] for r in o['constraints']}),len({(r['OWNER'],r['INDEX_NAME']) for r in o['indexes']})]
    key=('object_metrics',o['OWNER'],o['OBJECT_TYPE'],o['OBJECT_NAME'])
    cache=st.session_state.setdefault('detail_cache',{})
    if key not in cache:
        counts={};ix=0
        if o['OBJECT_TYPE'] in ('TABLE','VIEW','MATERIALIZED VIEW'):
            params={'owner':o['OWNER'],'name':o['OBJECT_NAME']}
            rows=light_query(get_connection(),'SELECT CONSTRAINT_TYPE,COUNT(*) CNT FROM ALL_CONSTRAINTS WHERE OWNER=:owner AND TABLE_NAME=:name GROUP BY CONSTRAINT_TYPE',params,'当前对象约束数量')
            counts={r['CONSTRAINT_TYPE']:int(r['CNT']) for r in rows}
            if o['OBJECT_TYPE'] in ('TABLE','MATERIALIZED VIEW'):
                rows=light_query(get_connection(),'SELECT COUNT(*) CNT FROM ALL_INDEXES WHERE TABLE_OWNER=:owner AND TABLE_NAME=:name',params,'当前对象索引数量')
                ix=int(rows[0]['CNT']) if rows else 0
        cache[key]=[o.get('COLUMN_COUNT',0),counts.get('P',0),counts.get('R',0),sum(counts.values()),ix]
    return cache[key]


def named_query_chunks(owner,names,sql_prefix,match_sql,match_params,label,name_column):
    rows=[]
    for offset in range(0,len(names),900):
        chunk=names[offset:offset+900];params=dict(match_params,owner=owner)
        binds=[]
        for i,name in enumerate(chunk):params['n'+str(i)]=name;binds.append(':n'+str(i))
        sql=sql_prefix+' AND '+name_column+' IN ('+','.join(binds)+') AND ('+match_sql+')'
        cache_key=('search',sql,tuple(sorted((k,str(v)) for k,v in params.items())))
        rows.extend(memo_query(cache_key,light_query,get_connection(),sql,params,label))
    return rows


def _oracle_search_projection(objects,query,column_keyword,include_sql,expand,annotations):
    # Query only matching names/comments/dependencies; never load DATA_DEFAULT or constraints.
    tokens=[t.casefold() for t in re.split(r'[,，\s]+',query.strip()) if t]
    words=list(dict.fromkeys(w for token in tokens for w in (ALIASES.get(token,(token,)) if expand else (token,))))
    if not tokens and not column_keyword:return objects
    projected={k:dict(o,columns=list(o['columns']),dependencies=list(o['dependencies'])) for k,o in objects.items()}
    by_owner=defaultdict(list)
    for k in objects:by_owner[k[0]].append(k)
    for owner,keys in by_owner.items():
        names=list(dict.fromkeys(k[2] for k in keys));lookup=defaultdict(list)
        for k in keys:lookup[k[2]].append(k)
        cwords=list(words)
        if column_keyword:cwords.append(column_keyword.casefold())
        if cwords:
            params={'w'+str(i):w for i,w in enumerate(dict.fromkeys(cwords))}
            matching=' OR '.join(f'INSTR(LOWER(C.COLUMN_NAME),:w{i})>0 OR INSTR(LOWER(NVL(CC.COMMENTS,\' \')),:w{i})>0' for i in range(len(params)))
            sql='SELECT C.TABLE_NAME,C.COLUMN_NAME,CC.COMMENTS FROM ALL_TAB_COLUMNS C LEFT JOIN ALL_COL_COMMENTS CC ON C.OWNER=CC.OWNER AND C.TABLE_NAME=CC.TABLE_NAME AND C.COLUMN_NAME=CC.COLUMN_NAME WHERE C.OWNER=:owner'
            rows=named_query_chunks(owner,names,sql,matching,params,'搜索命中列名/注释','C.TABLE_NAME')
            for r in rows:
                for k in lookup[r['TABLE_NAME']]:
                    if k[1] not in ('TABLE','VIEW','MATERIALIZED VIEW'):continue
                    cols=projected[k]['columns']
                    if not any(c['COLUMN_NAME']==r['COLUMN_NAME'] for c in cols):cols.append({'COLUMN_NAME':r['COLUMN_NAME'],'COMMENTS':r['COMMENTS'] or ''})
        if words:
            params={'w'+str(i):w for i,w in enumerate(words)}
            matching=' OR '.join(f'INSTR(LOWER(REFERENCED_OWNER||\'.\'||REFERENCED_NAME),:w{i})>0' for i in range(len(words)))
            rows=named_query_chunks(owner,names,'SELECT NAME,TYPE,REFERENCED_OWNER,REFERENCED_NAME,REFERENCED_TYPE,REFERENCED_LINK_NAME FROM ALL_DEPENDENCIES WHERE OWNER=:owner',matching,params,'搜索命中依赖','NAME')
            for r in rows:
                for k in lookup[r['NAME']]:
                    if k[1]==r['TYPE'] and r not in projected[k]['dependencies']:projected[k]['dependencies'].append(r)
            syn_names=list(dict.fromkeys(k[2] for k in keys if k[1]=='SYNONYM'))
            if syn_names:
                matching=' OR '.join(f'INSTR(LOWER(TABLE_OWNER||\'.\'||TABLE_NAME||NVL(DB_LINK,\' \')),:w{i})>0' for i in range(len(words)))
                rows=named_query_chunks(owner,syn_names,'SELECT SYNONYM_NAME,TABLE_OWNER,TABLE_NAME,DB_LINK FROM ALL_SYNONYMS WHERE OWNER=:owner',matching,params,'搜索同义词目标','SYNONYM_NAME')
                for r in rows:
                    for k in lookup[r['SYNONYM_NAME']]:
                        if k[1]=='SYNONYM':projected[k]['target']=r
        if include_sql and tokens:
            # Oracle ALL_VIEWS.TEXT is LONG: retrieve definitions only for candidate views,
            # and only after user explicitly opts into SQL text searching.
            for k in keys:
                if k[1]=='VIEW':
                    ensure_object_parts(get_connection(),objects[k],['source'])
                    projected[k]['source']=objects[k]['source']
    # User annotations on not-yet-loaded columns must remain searchable.
    for (owner,name,column),text in annotations.items():
        if not column:continue
        for k,p in projected.items():
            if k[0]==owner and k[2]==name and k[1] in ('TABLE','VIEW','MATERIALIZED VIEW') and not any(c['COLUMN_NAME']==column for c in p['columns']):
                p['columns'].append({'COLUMN_NAME':column,'COMMENTS':''})
    return projected


def pagination_bounds(total,page_size,page=1):
    if page_size=='所有':return 1,1,0,total
    size=max(1,int(page_size));pages=max(1,math.ceil(total/size));page=min(max(1,int(page)),pages)
    return pages,page,(page-1)*size,min(total,page*size)


def tab_is_selected(tab):
    # Native Streamlit tab state preserves the original layout while skipping hidden bodies.
    return bool(tab.open)




def object_name_predicate(field,names,params):
    if names is None:return ''
    if isinstance(names,str):params['table_name']=names;return ' AND '+field+' = :table_name'
    values=list(names)
    if not values:return ' AND 1=0'
    if len(values)>900:raise ValueError('内部对象名查询批次不得超过 900。')
    binds=[]
    for i,value in enumerate(values):params['obj'+str(i)]=value;binds.append(':obj'+str(i))
    return ' AND '+field+' IN ('+','.join(binds)+')'


def _oracle_prepare_export_parts(conn,data,keys,include_indexes,progress):
    # Batch only the objects selected for export, instead of N objects x N round trips.
    wanted=['columns','constraints','refs','dependencies','source','target','sequence']+(['indexes'] if include_indexes else [])
    by_owner=defaultdict(list)
    for k in keys:
        o=data['objects'][k]
        if o.get('_light',False):by_owner[k[0]].append(o)
    for owner,all_objects in by_owner.items():
        progress.progress(0.0,text=f'按导出范围批量补齐 {owner} 元数据…')
        for part in wanted:
            group=[o for o in all_objects if part not in o.setdefault('_parts',set())]
            if not group:continue
            applicable={'columns':('TABLE','VIEW','MATERIALIZED VIEW'),'constraints':('TABLE','VIEW','MATERIALIZED VIEW'),
                        'refs':('TABLE','VIEW','MATERIALIZED VIEW'),'indexes':('TABLE','MATERIALIZED VIEW'),
                        'source':('VIEW',),'target':('SYNONYM',),'sequence':('SEQUENCE',)}
            active=[o for o in group if o['OBJECT_TYPE'] in applicable.get(part,SUPPORTED)]
            names=list(dict.fromkeys(o['OBJECT_NAME'] for o in active));result=[]
            for offset in range(0,len(names),900):
                batch=names[offset:offset+900];params={'owner':owner}
                def sql_rows(prefix,field):
                    p=dict(params);extra=object_name_predicate(field,batch,p)
                    return light_query(conn,prefix+extra,p,f'{owner} 导出范围 {part}')
                if part in ('columns','constraints','indexes'):
                    try:
                        with conn.cursor() as c:
                            c.arraysize=500
                            getter={'columns':meta_get_columns,'constraints':meta_get_constraints,'indexes':meta_get_indexes}[part]
                            result.extend(getter(c,owner,batch))
                    except Exception as e:
                        data['warnings'].append(f'{owner} 导出范围 {part} 批量读取失败：{e}')
                        if part=='columns':result.extend(sql_rows('SELECT OWNER,TABLE_NAME,COLUMN_ID,COLUMN_NAME,DATA_TYPE,DATA_LENGTH,CHAR_LENGTH,CHAR_USED,DATA_PRECISION,DATA_SCALE,NULLABLE,DATA_DEFAULT FROM ALL_TAB_COLUMNS WHERE OWNER=:owner','TABLE_NAME'))
                elif part=='dependencies':
                    result.extend(sql_rows('SELECT NAME,TYPE,REFERENCED_OWNER,REFERENCED_NAME,REFERENCED_TYPE,REFERENCED_LINK_NAME FROM ALL_DEPENDENCIES WHERE OWNER=:owner','NAME'))
                elif part=='source':result.extend(sql_rows('SELECT VIEW_NAME,TEXT FROM ALL_VIEWS WHERE OWNER=:owner','VIEW_NAME'))
                elif part=='target':result.extend(sql_rows('SELECT SYNONYM_NAME,TABLE_OWNER,TABLE_NAME,DB_LINK FROM ALL_SYNONYMS WHERE OWNER=:owner','SYNONYM_NAME'))
                elif part=='sequence':result.extend(sql_rows('SELECT SEQUENCE_NAME,MIN_VALUE,MAX_VALUE,INCREMENT_BY,CYCLE_FLAG,ORDER_FLAG,CACHE_SIZE,LAST_NUMBER FROM ALL_SEQUENCES WHERE SEQUENCE_OWNER=:owner','SEQUENCE_NAME'))
                elif part=='refs':
                    p=dict(params);extra=object_name_predicate('C.TABLE_NAME',batch,p)
                    sql="SELECT R.OWNER,R.TABLE_NAME,R.CONSTRAINT_NAME,R.CONSTRAINT_TYPE,RC.COLUMN_NAME,RC.POSITION FROM ALL_CONSTRAINTS R JOIN ALL_CONS_COLUMNS RC ON R.OWNER=RC.OWNER AND R.CONSTRAINT_NAME=RC.CONSTRAINT_NAME AND R.TABLE_NAME=RC.TABLE_NAME WHERE EXISTS (SELECT 1 FROM ALL_CONSTRAINTS C WHERE C.OWNER=:owner AND C.CONSTRAINT_TYPE='R' AND C.R_OWNER=R.OWNER AND C.R_CONSTRAINT_NAME=R.CONSTRAINT_NAME"+extra+')'
                    result.extend(light_query(conn,sql,p,f'{owner} 导出范围外键目标'))
            if part=='columns':
                comments=[]
                for offset in range(0,len(names),900):
                    p={'owner':owner};extra=object_name_predicate('TABLE_NAME',names[offset:offset+900],p)
                    comments.extend(light_query(conn,'SELECT TABLE_NAME,COLUMN_NAME,COMMENTS FROM ALL_COL_COMMENTS WHERE OWNER=:owner'+extra,p,f'{owner} 导出范围列注释'))
                cm={(r['TABLE_NAME'],r['COLUMN_NAME']):r['COMMENTS'] or '' for r in comments}
                for r in result:r['COMMENTS']=cm.get((r['TABLE_NAME'],r['COLUMN_NAME']),'')
            grouped=defaultdict(list)
            if part=='refs':
                crows=[r for o in active for r in o['constraints']]
                targets=get_referenced_constraint_map(crows+result)
                for target in targets.values():target['columns']=list(dict.fromkeys(target['columns']))
            else:
                field={'columns':'TABLE_NAME','constraints':'TABLE_NAME','indexes':'TABLE_NAME','dependencies':'NAME','source':'VIEW_NAME','target':'SYNONYM_NAME','sequence':'SEQUENCE_NAME'}[part]
                for r in result:grouped[(r['TYPE'],r[field]) if part=='dependencies' else r[field]].append(r)
            for o in active:
                name=o['OBJECT_NAME'];rows=grouped.get((o['OBJECT_TYPE'],name) if part=='dependencies' else name,[])
                if part in ('columns','constraints','indexes','dependencies'):o[part]=rows
                elif part=='source':o['source']=rows[0]['TEXT'] or '' if rows else ''
                elif part in ('target','sequence'):o[part]=rows[0] if rows else {}
                elif part=='refs':o['ref_map']=targets
            for o in group:o['_parts'].add(part)




def _oracle_get_owner_object_type_counts(owner):
    # One compact GROUP BY result, no object details, defaults, DDL or business rows.
    return run_query("""
        SELECT OBJECT_TYPE,
               COUNT(*) OBJECT_COUNT,
               SUM(CASE WHEN STATUS='VALID' THEN 1 ELSE 0 END) VALID_COUNT,
               SUM(CASE WHEN STATUS='INVALID' THEN 1 ELSE 0 END) INVALID_COUNT,
               SUM(CASE WHEN STATUS IS NULL OR STATUS NOT IN ('VALID','INVALID')
                        THEN 1 ELSE 0 END) OTHER_STATUS_COUNT
        FROM ALL_OBJECTS
        WHERE OWNER=:owner AND SUBOBJECT_NAME IS NULL
        GROUP BY OBJECT_TYPE
        ORDER BY OBJECT_TYPE
    """, {'owner':owner})


def owner_object_count_details(counts):
    # Keep all supported types visible, including zeros; never hide additional types
    # that Oracle reports but this tool does not support browsing/exporting.
    labels={
        'TABLE':'表','VIEW':'视图','MATERIALIZED VIEW':'物化视图',
        'SYNONYM':'同义词','SEQUENCE':'序列','INDEX':'索引','TRIGGER':'触发器',
        'PROCEDURE':'存储过程','FUNCTION':'函数','PACKAGE':'包定义',
        'PACKAGE BODY':'包体','TYPE':'类型定义','TYPE BODY':'类型体',**({'EVENT':'事件'} if is_mysql_family() else {}),
    }
    rows={}
    def integer(value):
        return 0 if value is None or pd.isna(value) else int(value)
    for row in counts.to_dict('records'):
        typ=str(row['OBJECT_TYPE'])
        rows[typ]={c:integer(row.get(c)) for c in
                   ('OBJECT_COUNT','VALID_COUNT','INVALID_COUNT','OTHER_STATUS_COUNT')}
    native_types=mysql_native_types() if is_mysql_family() else SUPPORTED
    types=list(SUPPORTED)+sorted(set(rows)-set(SUPPORTED))
    if is_mysql_family() and 'EVENT' not in types:types.append('EVENT')
    records=[]
    for typ in types:
        row=rows.get(typ,{})
        records.append({
            '对象类别':labels.get(typ,'其他对象类型'),
            'OBJECT_TYPE':typ,
            '数量':row.get('OBJECT_COUNT',0),
            'VALID 数量':row.get('VALID_COUNT',0),
            'INVALID 数量':row.get('INVALID_COUNT',0),
            '其他/未提供状态数量':row.get('OTHER_STATUS_COUNT',0),
            '支持对象浏览/DDL 导出':'是' if typ in native_types else '否（非原生类型或仅统计）' if is_mysql_family() else '否（仅统计）',
        })
    return pd.DataFrame(records)


def render_owner_object_summary(owner):
    counts=memo_query(('overview_object_types_v1',owner),get_owner_object_type_counts,owner)
    details=owner_object_count_details(counts)
    lookup={r['OBJECT_TYPE']:int(r['数量']) for r in details.to_dict('records')}
    supported=mysql_native_types() if is_mysql_family() else SUPPORTED
    other_supported=sum(lookup.get(t,0) for t in supported
                        if t not in ('TABLE','VIEW','MATERIALIZED VIEW'))
    values=[lookup.get('VIEW',0),lookup.get('MATERIALIZED VIEW',0),
            other_supported,sum(lookup.values())]
    labels=['视图数量','物化视图数量','其他支持类型对象','对象总数（可见）']
    for col,label,value in zip(st.columns(4),labels,values):
        col.metric(label,f'{value:,}')
    with st.expander('对象类型数量及状态明细',expanded=False):
        st.caption('包含所有受支持对象类型（无对象时显示 0），以及账号可见的其他对象类型。其他支持类型对象不包含表、视图和物化视图。')
        display_df(details,f'{owner}_object_type_counts','owner_type_counts_'+owner)
        supported_total=sum(lookup.get(t,0) for t in supported)
        unsupported_total=sum(lookup.values())-supported_total
        invalid_total=int(details['INVALID 数量'].sum())
        st.caption(f'支持浏览/DDL 导出的对象记录：{supported_total:,}；其他仅统计的对象记录：{unsupported_total:,}；INVALID 对象记录：{invalid_total:,}。')
        st.caption('统计口径：OWNER 为数据库/Schema，基于 INFORMATION_SCHEMA；索引按表和索引名计数，事件另计。MySQL/MariaDB 不提供 Oracle 式 VALID/INVALID 状态，未提供状态不表示对象无效；事件调度状态另行展示。物化视图、同义词、包等非原生类型不模拟。' if is_mysql_family() else '统计口径：仅当前 OWNER 的账号可见对象，按 ALL_OBJECTS 对象类型计数，排除 SUBOBJECT_NAME 非空的子对象。包与包体、类型定义与类型体分别统计。上方原有“表数量”仍沿用 ALL_TABLES，不能与不同字典口径直接混算；此处状态为数据库对象状态，不是业务启用状态。')




def save_annotation(annotation_key,editor_key):
    """Button callback: save the latest editor value before the page reruns.
    Empty input must not implicitly clear an existing annotation.
    """
    annotations=st.session_state.setdefault('annotations',{})
    text=str(st.session_state.get(editor_key,'') or '').strip()
    feedback_key='ann_feedback_'+repr(annotation_key)
    if not text:
        st.session_state[feedback_key]=('warning','补充说明为空，未保存；已有说明保持不变。如需删除，请点击“清除补充说明”。')
        return
    annotations[annotation_key]=text
    # Callback runs before widget instantiation: synchronizing the trimmed value
    # avoids stale text without modifying an already instantiated widget.
    st.session_state[editor_key]=text
    st.session_state.pop('md_export',None)
    st.session_state[feedback_key]=('success','已保存当前对象/列的补充说明（仅当前会话）。')


def clear_annotation(annotation_key,editor_key):
    """Button callback: clear only the selected annotation and its editor."""
    annotations=st.session_state.setdefault('annotations',{})
    existed=annotation_key in annotations
    annotations.pop(annotation_key,None)
    st.session_state[editor_key]=''
    st.session_state.pop('md_export',None)
    feedback_key='ann_feedback_'+repr(annotation_key)
    st.session_state[feedback_key]=(
        'success' if existed else 'info',
        '已清除当前对象/列的补充说明，输入框已清空。' if existed else
        '当前对象/列没有已保存的补充说明；输入框已清空。'
    )




# Metadata refresh uses the existing session connection and lightweight listing
# queries. No background thread, shared connection, business-row query, or full
# metadata prefetch is introduced.
def metadata_refresh_interval():
    try:return min(86400,max(10,int(st.session_state.get('metadata_refresh_interval_seconds',60))))
    except (TypeError,ValueError):return 60


def configure_metadata_refresh_schedule():
    if st.session_state.get('metadata_auto_refresh_enabled',False) and 'conn' in st.session_state:
        st.session_state['metadata_refresh_next_due']=time.monotonic()+metadata_refresh_interval()
    else:
        st.session_state.pop('metadata_refresh_next_due',None)
        if st.session_state.get('metadata_refresh_request')=='auto':
            st.session_state.pop('metadata_refresh_request',None)


def request_manual_metadata_refresh():
    if 'conn' in st.session_state:
        st.session_state['metadata_refresh_request']='manual'


def metadata_refresh_tick():
    # A timer only requests an app rerun. Database work happens once, at the
    # start of the full app run, not in a concurrent timer/background thread.
    if 'conn' not in st.session_state or not st.session_state.get('metadata_auto_refresh_enabled',False):
        return False
    if st.session_state.get('metadata_refresh_busy',False):return False
    now=time.monotonic()
    due=st.session_state.get('metadata_refresh_next_due')
    if due is None:
        st.session_state['metadata_refresh_next_due']=now+metadata_refresh_interval()
        return False
    if now<float(due):return False
    if st.session_state.get('metadata_refresh_request')!='manual':
        st.session_state['metadata_refresh_request']='auto'
    # Advance immediately to avoid repeated requests before a full rerun starts.
    st.session_state['metadata_refresh_next_due']=now+metadata_refresh_interval()
    return True


def process_metadata_refresh_request():
    reason=st.session_state.get('metadata_refresh_request')
    if not reason or 'conn' not in st.session_state or st.session_state.get('metadata_refresh_busy',False):
        return False
    st.session_state.pop('metadata_refresh_request',None)
    st.session_state['metadata_refresh_busy']=True
    # Restore the last valid snapshot if any required query fails. Never erase
    # annotations, editor drafts, search widgets, SQL results, or SQL history.
    cache_keys=('summary','catalog','catalog_owners','detail_cache','md_export')
    previous={key:st.session_state[key] for key in cache_keys if key in st.session_state}
    try:
        with st.spinner('正在强制刷新元数据…' if reason=='manual' else '正在自动刷新元数据…'):
            fresh_summary=schema_summary()  # Direct query: deliberately bypass memo cache.
            visible_owners=fresh_summary['OWNER'].tolist()
            requested=list(st.session_state.get('catalog_owners',[]))
            selected_owner=st.session_state.get('selected_owner')
            if selected_owner:requested.append(selected_owner)
            owners=[owner for owner in dict.fromkeys(requested) if owner in visible_owners]
            stamp=datetime.now().astimezone().isoformat(timespec='seconds')
            fresh_catalog={'objects':{},'warnings':[],'loaded':stamp,'owner_loaded':{}}
            # light_query writes retrieval warnings to the current catalog.
            # Stage a new one, retaining old references for all-or-nothing restore.
            st.session_state['catalog']=fresh_catalog
            for owner in owners:
                fresh_catalog['objects'].update(load_owner_listing(owner))
                fresh_catalog['owner_loaded'][owner]=stamp
            # Publish the new snapshot only after all required queries succeed.
            st.session_state['summary']=fresh_summary
            if owners:
                st.session_state['catalog']=fresh_catalog
                st.session_state['catalog_owners']=owners
            else:
                st.session_state.pop('catalog',None)
                st.session_state.pop('catalog_owners',None)
            st.session_state['detail_cache']={}
            st.session_state.pop('md_export',None)
            # XLSX entries are already validated by dataframe content signatures.
            # Keep them so existing SQL-result/history downloads are unaffected.
            if selected_owner and selected_owner not in visible_owners:
                fallback='AST085' if 'AST085' in visible_owners else (st.session_state.get('info',{}).get('user') if st.session_state.get('info',{}).get('user') in visible_owners else None)
                if fallback:st.session_state['selected_owner']=fallback
                else:st.session_state.pop('selected_owner',None)
            selected_object=st.session_state.get('selected_object')
            if selected_object is not None and selected_object not in fresh_catalog['objects']:
                st.session_state.pop('selected_object',None)
            st.session_state['metadata_refresh_status']={
                'ok':True,'reason':reason,'time':stamp,'owners':owners,
                'object_count':len(fresh_catalog['objects']),
                'warning_count':len(fresh_catalog['warnings']),
            }
        return True
    except Exception as exc:
        for key in cache_keys:
            if key in previous:st.session_state[key]=previous[key]
            else:st.session_state.pop(key,None)
        st.session_state['metadata_refresh_status']={
            'ok':False,'reason':reason,
            'time':datetime.now().astimezone().isoformat(timespec='seconds'),
            'error':str(exc),
        }
        return False
    finally:
        st.session_state['metadata_refresh_busy']=False
        # Success and failure both rearm the timer, preventing a retry loop.
        configure_metadata_refresh_schedule()


def render_metadata_refresh_controls():
    if 'conn' not in st.session_state:return
    st.session_state.setdefault('metadata_auto_refresh_enabled',False)
    st.session_state.setdefault('metadata_refresh_interval_seconds',60)
    with st.expander('元数据刷新',expanded=False):
        st.checkbox('定时自动刷新',key='metadata_auto_refresh_enabled',on_change=configure_metadata_refresh_schedule)
        st.number_input('自动刷新间隔（秒）',min_value=10,max_value=86400,step=10,
                        key='metadata_refresh_interval_seconds',
                        disabled=not st.session_state['metadata_auto_refresh_enabled'],
                        on_change=configure_metadata_refresh_schedule)
        st.button('手动强制刷新',key='metadata_force_refresh_button',
                  on_click=request_manual_metadata_refresh,use_container_width=True)
        st.caption('刷新 Schema 统计和已读取 Owner 的基本清单；对象详情仍按需读取。保留登录、补充说明、当前输入和 SQL 结果，不重新执行 SQL。')
        enabled=st.session_state['metadata_auto_refresh_enabled']
        if enabled and 'metadata_refresh_next_due' not in st.session_state:
            configure_metadata_refresh_schedule()
        interval=metadata_refresh_interval() if enabled else None

        @st.fragment(run_every=interval)
        def metadata_refresh_timer():
            if metadata_refresh_tick():
                st.rerun(scope='app')
                return
            status=st.session_state.get('metadata_refresh_status')
            if status:
                label='手动' if status['reason']=='manual' else '自动'
                if status['ok']:
                    st.caption(f"最近{label}刷新：{status['time']} · {len(status['owners'])} 个 Owner · {status['object_count']:,} 个对象")
                    if status['warning_count']:
                        st.caption('部分辅助信息未取得，详见数据字典页面的元数据获取警告。')
                else:
                    st.warning(f"最近{label}刷新失败（保留原快照）：{status['error']}")
            if st.session_state.get('metadata_auto_refresh_enabled',False):
                st.caption(f'自动刷新已开启：每 {metadata_refresh_interval()} 秒；页面会话活跃时生效。')
            else:
                st.caption('自动刷新未开启；可随时手动强制刷新。')
        # Caller is already inside `with st.sidebar`; fragment renders in place.
        metadata_refresh_timer()



# ----------------------------------------------------------------------
# MySQL / MariaDB adapter. Oracle remains the default and retains its code path.
# Same UI/state shape; OWNER means database/schema for MySQL-family servers.
# ----------------------------------------------------------------------
def database_kind():
    return st.session_state.get('info',{}).get('db_type','Oracle')


def is_mysql_family():return database_kind() in ('MySQL','MariaDB')


def mysql_native_types():
    types=('TABLE','VIEW','INDEX','TRIGGER','PROCEDURE','FUNCTION','EVENT')
    return types+('SEQUENCE',) if database_kind()=='MariaDB' else types


def database_quote(name):
    if is_mysql_family():return '`'+str(name).replace('`','``')+'`'
    return '"'+str(name).replace('"','""')+'"'


def mysql_warning(message):
    warnings=catalog_warnings()
    if message not in warnings:warnings.append(message)


def mysql_lex(sql,sql_mode=''):
    """MySQL-aware lexing; preserve literal/comment offsets for :name binding.
    Executable/version comments are rejected rather than treated as harmless.
    """
    modes={x.strip().upper() for x in str(sql_mode).split(',')}
    backslash='NO_BACKSLASH_ESCAPES' not in modes;ansi='ANSI_QUOTES' in modes
    result=[];i=0;n=len(sql)
    while i<n:
        start=i;c=sql[i]
        if c.isspace():i+=1;continue
        if sql.startswith(('/*!','/*M!','/*m!'),i):raise ValueError('不允许 MySQL/MariaDB 可执行版本注释。')
        if c=='#' or (sql.startswith('--',i) and (i+2==n or sql[i+2].isspace())):
            end=sql.find('\n',i);i=n if end<0 else end+1;continue
        if sql.startswith('/*',i):
            end=sql.find('*/',i+2)
            if end<0:raise ValueError('块注释未闭合。')
            i=end+2;continue
        if c in "'\"`":
            quote=c;ident=quote=='`' or (quote=='"' and ansi);i+=1;value=''
            while i<n:
                if sql[i]==quote:
                    if i+1<n and sql[i+1]==quote:value+=quote;i+=2;continue
                    i+=1;break
                if backslash and not ident and sql[i]=='\\':
                    if i+1>=n:raise ValueError('字符串转义未闭合。')
                    value+=sql[i:i+2];i+=2;continue
                value+=sql[i];i+=1
            else:raise ValueError('字符串或标识符引号未闭合。')
            result.append(('IDENT' if ident else 'STRING',value,start,i));continue
        if c==':' and i+1<n and (sql[i+1].isalpha() or sql[i+1]=='_'):
            i+=2
            while i<n and (sql[i].isalnum() or sql[i]=='_'):i+=1
            result.append(('BIND',sql[start+1:i],start,i));continue
        if c.isdigit():
            i+=1
            while i<n and sql[i].isdigit():i+=1
            result.append(('NUMBER',sql[start:i],start,i));continue
        if c.isalpha() or c in '_$':
            i+=1
            while i<n and (sql[i].isalnum() or sql[i] in '_$'):i+=1
            result.append(('WORD',sql[start:i].upper(),start,i));continue
        result.append(('SYMBOL',c,start,i+1));i+=1
    return result


def mysql_compile(sql,params=None,sql_mode=''):
    params=params or {};tokens=mysql_lex(sql,sql_mode);bindings=[t for t in tokens if t[0]=='BIND']
    if not bindings:return sql,None
    values=[];chunks=[];position=0
    for _,name,start,end in bindings:
        if name not in params:raise ValueError('缺少绑定变量：'+name)
        chunks.append(sql[position:start].replace('%','%%'));chunks.append('%s')
        values.append(params[name]);position=end
    chunks.append(sql[position:].replace('%','%%'))
    return ''.join(chunks),tuple(values)


class MySQLCursorAdapter:
    def __init__(self,raw,connection):self.raw=raw;self.connection=connection;self.arraysize=1000
    @property
    def description(self):return self.raw.description
    def execute(self,sql,params=None,**kwargs):
        compiled,values=mysql_compile(sql,kwargs or params,self.connection.sql_mode)
        return self.raw.execute(compiled,values) if values is not None else self.raw.execute(compiled)
    def fetchone(self):return self.raw.fetchone()
    def fetchmany(self,size=None):return self.raw.fetchmany(size or self.arraysize)
    def fetchall(self):return self.raw.fetchall()
    def __iter__(self):return iter(self.raw)
    def close(self):self.raw.close()
    def __enter__(self):return self
    def __exit__(self,*args):self.close();return False


class MySQLConnectionAdapter:
    def __init__(self,raw,sql_mode='',kind='MySQL'):
        self.raw=raw;self.sql_mode=sql_mode;self.kind=kind
    def cursor(self,stream=False):
        if stream:
            import pymysql
            return MySQLCursorAdapter(self.raw.cursor(pymysql.cursors.SSCursor),self)
        return MySQLCursorAdapter(self.raw.cursor(),self)
    def rollback(self):return self.raw.rollback()
    def close(self):return self.raw.close()
    def ping(self):return self.raw.ping(reconnect=False)


def connect_mysql_family(host,port,database,user,password,timeout,tls=True,ca_file='',kind='MySQL'):
    import pymysql
    import ssl
    kwargs=dict(host=host,port=int(port),database=database or None,user=user,password=password,
                charset='utf8mb4',autocommit=True,connect_timeout=min(31536000,int(timeout)),
                read_timeout=int(timeout),write_timeout=int(timeout),local_infile=False)
    if tls:
        context=ssl.create_default_context(cafile=ca_file or None)
        context.check_hostname=True;context.verify_mode=ssl.CERT_REQUIRED
        kwargs['ssl']=context
    else:kwargs['ssl_disabled']=True
    raw=pymysql.connect(**kwargs)
    try:
        with raw.cursor() as c:
            c.execute('SELECT CURRENT_USER(), VERSION(), @@SESSION.sql_mode, DATABASE()')
            actual_user,version,mode,current_db=c.fetchone()
            c.execute("SHOW SESSION STATUS LIKE 'Ssl_cipher'")
            ssl_row=c.fetchone();cipher=ssl_row[1] if ssl_row else ''
        if tls and not cipher:raise RuntimeError('已要求 TLS，但服务器未建立加密连接；拒绝继续。')
        detected='MariaDB' if 'mariadb' in str(version).lower() else 'MySQL'
        if kind=='MariaDB' and detected!='MariaDB':raise ValueError('所选为 MariaDB，但服务器报告为 MySQL；请选择正确类型。')
        return MySQLConnectionAdapter(raw,mode,detected),{
            'user':actual_user,'dsn':('mariadb' if detected=='MariaDB' else 'mysql')+f'://{host}:{int(port)}/'+(database or ''),
            'db_type':detected,'version':str(version),'database':current_db or '',
            'tls':bool(cipher),'sql_mode':mode,
        }
    except Exception:
        raw.close();raise


def mysql_validate_sql(sql):
    try:tokens=mysql_lex(sql,getattr(get_connection(),'sql_mode',''))
    except (ValueError,RuntimeError) as e:return False,str(e),''
    if not tokens:return False,'SQL 为空。',''
    if tokens[0][0]!='WORD' or tokens[0][1] not in ('SELECT','WITH'):return False,'仅允许 SELECT 或 WITH ... SELECT 查询。',''
    semis=[i for i,t in enumerate(tokens) if t[0]=='SYMBOL' and t[1]==';']
    if semis and semis!=[len(tokens)-1]:return False,'不允许多条语句或内嵌程序。',''
    forbidden={'INSERT','UPDATE','DELETE','REPLACE','DROP','ALTER','TRUNCATE','MERGE','CREATE','GRANT','REVOKE',
               'COMMIT','ROLLBACK','EXECUTE','EXEC','CALL','BEGIN','DECLARE','FUNCTION','PROCEDURE','LOCK',
               'UNLOCK','SHARE','LAST_INSERT_ID','INTO','OUTFILE','DUMPFILE','LOAD','HANDLER','SET','DO','PREPARE','DEALLOCATE',
               'INSTALL','UNINSTALL','SHUTDOWN','RESET','FLUSH','KILL','NEXTVAL','LASTVAL','SETVAL',
               'NEXT','PREVIOUS','GET_LOCK','RELEASE_LOCK','RELEASE_ALL_LOCKS','SLEEP','BENCHMARK','LOAD_FILE'}
    for kind,value,_,_ in tokens:
        if kind in ('WORD','IDENT') and value.upper() in forbidden:
            return False,'不允许关键字/高风险调用：'+value.upper(),''
        if kind=='SYMBOL' and value=='@':return False,'不允许用户变量、系统变量或变量赋值。',''
        if kind=='SYMBOL' and value==':':return False,'不允许变量赋值或不受支持的绑定形式。',''
    if not any(k=='WORD' and v=='SELECT' for k,v,_,_ in tokens):return False,'WITH 后必须有 SELECT。',''
    normalized=sql
    if semis:pos=tokens[-1][2];normalized=sql[:pos]+sql[pos+1:]
    return True,'OK',normalized.strip()


def mysql_limit_sql(sql,limit):
    tokens=mysql_lex(sql,getattr(get_connection(),'sql_mode',''));depth=0;lim=None
    for i,(kind,value,_,_) in enumerate(tokens):
        if kind=='SYMBOL' and value=='(':depth+=1
        elif kind=='SYMBOL' and value==')':depth-=1
        elif depth==0 and kind=='WORD' and value=='LIMIT':lim=i
    if lim is None:return sql+'\nLIMIT '+str(int(limit))
    tail=tokens[lim+1:]
    if not tail:return sql
    # MySQL LIMIT count, LIMIT offset,count, LIMIT count OFFSET offset.
    count=tail[2] if len(tail)>=3 and tail[1][0]=='SYMBOL' and tail[1][1]==',' else tail[0]
    value=None
    if count[0]=='NUMBER':value=int(count[1])
    elif count[0]=='BIND':
        raw=st.session_state.get('run_binds',{}).get(count[1])
        if isinstance(raw,int) and not isinstance(raw,bool):value=raw
    if value is None or value<0:return sql
    return sql[:count[2]]+str(min(int(limit),value))+sql[count[3]:]


def mysql_execute_user_sql(sql,limit,progress):
    conn=get_connection();conn.rollback();frames=[];count=0;started=time.monotonic()
    try:
        with conn.cursor(stream=True) as c:
            c.execute('START TRANSACTION READ ONLY')
            c.execute(mysql_limit_sql(sql,limit) if limit else sql,st.session_state.get('run_binds',{}))
            names=unique_column_names(c.description)
            while True:
                if limit and count>=int(limit):break
                batch=c.fetchmany(min(1000,int(limit)-count) if limit else 1000)
                if not batch:break
                values=[[bytes(v).hex() if isinstance(v,(bytes,bytearray)) else v for v in row] for row in batch]
                frames.append(pd.DataFrame(values,columns=names));count+=len(batch)
                progress.caption(f'已读取 {count:,} 行 · {time.monotonic()-started:.1f} 秒')
            return (pd.concat(frames,ignore_index=True) if frames else pd.DataFrame(columns=names),time.monotonic()-started)
    finally:conn.rollback()



class MySQLMetadata:
    def rows(self,sql,params=None,label='MySQL 元数据',required=False):
        return safe_query(get_connection(),sql,params or {},label,catalog_warnings(),required)

    def columns_of(self,table):
        cache=st.session_state.setdefault('detail_cache',{});key=('mysql_dictionary_columns',table)
        if key not in cache:
            rows=self.rows('SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=\'information_schema\' AND LOWER(TABLE_NAME)=LOWER(:table)',{'table':table},'字典能力检测')
            cache[key]={str(r['COLUMN_NAME']).upper() for r in rows}
        return cache[key]

    def names_filter(self,field,names,params):
        return object_name_predicate(field,names,params)

    def schema_counts(self):
        schemas=self.rows('SELECT SCHEMA_NAME AS OWNER FROM INFORMATION_SCHEMA.SCHEMATA ORDER BY SCHEMA_NAME',required=True)
        counts={r['OWNER']:Counter() for r in schemas}
        queries=[
            "SELECT TABLE_SCHEMA AS OWNER,CASE WHEN TABLE_TYPE IN ('VIEW','SYSTEM VIEW') THEN 'VIEW' WHEN TABLE_TYPE='SEQUENCE' THEN 'SEQUENCE' ELSE 'TABLE' END AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.TABLES GROUP BY TABLE_SCHEMA,OBJECT_TYPE",
            "SELECT TABLE_SCHEMA AS OWNER,'INDEX' AS OBJECT_TYPE,COUNT(*) AS CNT FROM (SELECT DISTINCT TABLE_SCHEMA,TABLE_NAME,INDEX_NAME FROM INFORMATION_SCHEMA.STATISTICS) I GROUP BY TABLE_SCHEMA",
            "SELECT ROUTINE_SCHEMA AS OWNER,ROUTINE_TYPE AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.ROUTINES GROUP BY ROUTINE_SCHEMA,ROUTINE_TYPE",
            "SELECT TRIGGER_SCHEMA AS OWNER,'TRIGGER' AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.TRIGGERS GROUP BY TRIGGER_SCHEMA",
            "SELECT EVENT_SCHEMA AS OWNER,'EVENT' AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.EVENTS GROUP BY EVENT_SCHEMA",
        ]
        for sql in queries:
            for r in self.rows(sql,label='Schema 对象统计'):
                counts.setdefault(r['OWNER'],Counter())[r['OBJECT_TYPE']]+=int(r['CNT'])
        return pd.DataFrame([{'OWNER':owner,'TABLE_COUNT':ct['TABLE'],'VIEW_COUNT':ct['VIEW'],
                              'MVIEW_COUNT':0,'OBJECT_COUNT':sum(ct.values())} for owner,ct in sorted(counts.items())],
                            columns=['OWNER','TABLE_COUNT','VIEW_COUNT','MVIEW_COUNT','OBJECT_COUNT'])

    def entries(self,owner):
        p={'owner':owner};entries=[]
        tables=self.rows('SELECT TABLE_NAME,TABLE_TYPE,TABLE_COMMENT,TABLE_ROWS,UPDATE_TIME,ENGINE FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=:owner ORDER BY TABLE_NAME',p,'对象基本清单',True)
        counts=self.rows('SELECT TABLE_NAME,COUNT(*) AS COLUMN_COUNT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=:owner GROUP BY TABLE_NAME',p,'字段数量汇总')
        cm={r['TABLE_NAME']:int(r['COLUMN_COUNT']) for r in counts}
        for r in tables:
            typ='VIEW' if r['TABLE_TYPE'] in ('VIEW','SYSTEM VIEW') else 'SEQUENCE' if r['TABLE_TYPE']=='SEQUENCE' else 'TABLE'
            entries.append(self.object(owner,typ,r['TABLE_NAME'],comment=r['TABLE_COMMENT'] or '',
                COLUMN_COUNT=cm.get(r['TABLE_NAME'],0),NUM_ROWS=r['TABLE_ROWS'],LAST_ANALYZED=None,
                TABLE_UPDATE_TIME=r['UPDATE_TIME'],TABLE_ENGINE=r['ENGINE'],NATIVE_TABLE_TYPE=r['TABLE_TYPE']))
        indexes=self.rows('SELECT DISTINCT TABLE_NAME,INDEX_NAME FROM INFORMATION_SCHEMA.STATISTICS WHERE TABLE_SCHEMA=:owner ORDER BY TABLE_NAME,INDEX_NAME',p,'索引基本清单')
        for r in indexes:
            identity=json.dumps([r['TABLE_NAME'],r['INDEX_NAME']],ensure_ascii=False,separators=(',',':'))
            entries.append(self.object(owner,'INDEX',identity,INDEX_TABLE=r['TABLE_NAME'],INDEX_NATIVE_NAME=r['INDEX_NAME']))
        routines=self.rows('SELECT ROUTINE_NAME,ROUTINE_TYPE,ROUTINE_COMMENT FROM INFORMATION_SCHEMA.ROUTINES WHERE ROUTINE_SCHEMA=:owner ORDER BY ROUTINE_TYPE,ROUTINE_NAME',p,'程序基本清单')
        for r in routines:entries.append(self.object(owner,r['ROUTINE_TYPE'],r['ROUTINE_NAME'],comment=r['ROUTINE_COMMENT'] or ''))
        triggers=self.rows('SELECT TRIGGER_NAME,EVENT_OBJECT_TABLE FROM INFORMATION_SCHEMA.TRIGGERS WHERE TRIGGER_SCHEMA=:owner ORDER BY TRIGGER_NAME',p,'触发器基本清单')
        for r in triggers:entries.append(self.object(owner,'TRIGGER',r['TRIGGER_NAME'],TRIGGER_TABLE=r['EVENT_OBJECT_TABLE']))
        events=self.rows('SELECT EVENT_NAME,EVENT_COMMENT,STATUS FROM INFORMATION_SCHEMA.EVENTS WHERE EVENT_SCHEMA=:owner ORDER BY EVENT_NAME',p,'事件基本清单')
        for r in events:entries.append(self.object(owner,'EVENT',r['EVENT_NAME'],comment=r['EVENT_COMMENT'] or '',SCHEDULER_STATUS=r['STATUS']))
        return {(o['OWNER'],o['OBJECT_TYPE'],o['OBJECT_NAME']):o for o in entries}

    def object(self,owner,typ,name,**extra):
        return dict(OWNER=owner,OBJECT_TYPE=typ,OBJECT_NAME=name,STATUS='NOT PROVIDED',
                    columns=[],constraints=[],indexes=[],dependencies=[],comment='',source='',ddl=None,
                    ddl_note='',ref_map={},_parts=set(),_light=True,COLUMN_COUNT=0,NUM_ROWS=None,
                    LAST_ANALYZED=None,**{k:v for k,v in extra.items() if k not in ('comment','COLUMN_COUNT','NUM_ROWS','LAST_ANALYZED')}) | {k:v for k,v in extra.items() if k in ('comment','COLUMN_COUNT','NUM_ROWS','LAST_ANALYZED')}

    def columns(self,owner,names):
        p={'owner':owner};extra=self.names_filter('TABLE_NAME',names,p)
        rows=self.rows('SELECT TABLE_NAME,ORDINAL_POSITION AS COLUMN_ID,COLUMN_NAME,DATA_TYPE,COLUMN_TYPE,IS_NULLABLE,COLUMN_DEFAULT,CHARACTER_MAXIMUM_LENGTH,CHARACTER_OCTET_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE,DATETIME_PRECISION,CHARACTER_SET_NAME,COLLATION_NAME,COLUMN_COMMENT,EXTRA,GENERATION_EXPRESSION FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=:owner'+extra+' ORDER BY TABLE_NAME,ORDINAL_POSITION',p,'导出/字段详情')
        result=[]
        for r in rows:
            generated=r.get('GENERATION_EXPRESSION') or ''
            result.append(dict(OWNER=owner,TABLE_NAME=r['TABLE_NAME'],COLUMN_ID=r['COLUMN_ID'],COLUMN_NAME=r['COLUMN_NAME'],
                DATA_TYPE=r['DATA_TYPE'],NATIVE_TYPE=r['COLUMN_TYPE'],DATA_LENGTH=r.get('CHARACTER_OCTET_LENGTH'),
                CHAR_LENGTH=r.get('CHARACTER_MAXIMUM_LENGTH'),CHAR_USED=None,DATA_PRECISION=r.get('NUMERIC_PRECISION'),
                DATA_SCALE=r.get('NUMERIC_SCALE'),DATETIME_PRECISION=r.get('DATETIME_PRECISION'),
                NULLABLE='Y' if r['IS_NULLABLE']=='YES' else 'N',DATA_DEFAULT=('存储生成列：'+generated if generated and 'STORED' in str(r['EXTRA']).upper() else generated or r['COLUMN_DEFAULT']),
                COMMENTS=r['COLUMN_COMMENT'] or '',HIDDEN_COLUMN='NO',VIRTUAL_COLUMN='YES' if generated and 'VIRTUAL' in str(r['EXTRA']).upper() else 'NO',
                CHARACTER_SET_NAME=r.get('CHARACTER_SET_NAME'),COLLATION_NAME=r.get('COLLATION_NAME'),
                MYSQL_EXTRA=r['EXTRA'],GENERATION_EXPRESSION=generated))
        return result

    def constraints(self,owner,names):
        p={'owner':owner};extra=self.names_filter('TC.TABLE_NAME',names,p)
        enforced='TC.ENFORCED' if 'ENFORCED' in self.columns_of('TABLE_CONSTRAINTS') else 'NULL'
        sql=f"SELECT TC.TABLE_NAME,TC.CONSTRAINT_NAME,TC.CONSTRAINT_TYPE,K.COLUMN_NAME,K.ORDINAL_POSITION,K.REFERENCED_TABLE_SCHEMA,K.REFERENCED_TABLE_NAME,K.REFERENCED_COLUMN_NAME,R.UNIQUE_CONSTRAINT_NAME,R.DELETE_RULE,R.UPDATE_RULE,{enforced} AS NATIVE_ENFORCED FROM INFORMATION_SCHEMA.TABLE_CONSTRAINTS TC LEFT JOIN INFORMATION_SCHEMA.KEY_COLUMN_USAGE K ON TC.CONSTRAINT_SCHEMA=K.CONSTRAINT_SCHEMA AND TC.TABLE_NAME=K.TABLE_NAME AND TC.CONSTRAINT_NAME=K.CONSTRAINT_NAME LEFT JOIN INFORMATION_SCHEMA.REFERENTIAL_CONSTRAINTS R ON TC.CONSTRAINT_SCHEMA=R.CONSTRAINT_SCHEMA AND TC.TABLE_NAME=R.TABLE_NAME AND TC.CONSTRAINT_NAME=R.CONSTRAINT_NAME WHERE TC.CONSTRAINT_SCHEMA=:owner"+extra+' ORDER BY TC.TABLE_NAME,TC.CONSTRAINT_NAME,K.ORDINAL_POSITION'
        rows=self.rows(sql,p,'约束详情');checks={}
        checkcols=self.columns_of('CHECK_CONSTRAINTS')
        if checkcols and any(r['CONSTRAINT_TYPE']=='CHECK' for r in rows):
            selected_checks=list(dict.fromkeys(r['CONSTRAINT_NAME'] for r in rows if r['CONSTRAINT_TYPE']=='CHECK'))
            for offset in range(0,len(selected_checks),500):
                cp={'owner':owner};cf=self.names_filter('CONSTRAINT_NAME',selected_checks[offset:offset+500],cp)
                for r in self.rows('SELECT * FROM INFORMATION_SCHEMA.CHECK_CONSTRAINTS WHERE CONSTRAINT_SCHEMA=:owner'+cf,cp,'CHECK 表达式'):
                    checks[(r.get('TABLE_NAME'),r['CONSTRAINT_NAME'])]=r.get('CHECK_CLAUSE')
        result=[]
        for r in rows:
            kind={'PRIMARY KEY':'P','UNIQUE':'U','FOREIGN KEY':'R','CHECK':'C'}.get(r['CONSTRAINT_TYPE'],r['CONSTRAINT_TYPE'])
            refowner=r.get('REFERENCED_TABLE_SCHEMA');reftable=r.get('REFERENCED_TABLE_NAME')
            refid=json.dumps([reftable,r.get('UNIQUE_CONSTRAINT_NAME')],ensure_ascii=False,separators=(',',':')) if reftable else None
            result.append(dict(OWNER=owner,TABLE_NAME=r['TABLE_NAME'],CONSTRAINT_NAME=r['CONSTRAINT_NAME'],CONSTRAINT_TYPE=kind,
                COLUMN_NAME=r.get('COLUMN_NAME'),POSITION=r.get('ORDINAL_POSITION'),
                SEARCH_CONDITION=checks.get((r['TABLE_NAME'],r['CONSTRAINT_NAME']),checks.get((None,r['CONSTRAINT_NAME']))),
                R_OWNER=refowner,R_CONSTRAINT_NAME=refid,DELETE_RULE=r.get('DELETE_RULE'),UPDATE_RULE=r.get('UPDATE_RULE'),
                STATUS=r.get('NATIVE_ENFORCED') or 'NOT PROVIDED',VALIDATED='NOT PROVIDED',DEFERRABLE='NOT PROVIDED',DEFERRED='NOT PROVIDED',
                INDEX_NAME=r['CONSTRAINT_NAME'] if kind in ('P','U') else None,
                REFERENCED_TABLE_NAME=reftable,REFERENCED_COLUMN_NAME=r.get('REFERENCED_COLUMN_NAME'),REFERENCE_NATIVE_KEY=r.get('UNIQUE_CONSTRAINT_NAME')))
        return result

    def indexes(self,owner,names):
        p={'owner':owner};extra=self.names_filter('TABLE_NAME',names,p)
        expression='EXPRESSION' if 'EXPRESSION' in self.columns_of('STATISTICS') else 'NULL'
        rows=self.rows(f'SELECT TABLE_NAME,INDEX_NAME,NON_UNIQUE,SEQ_IN_INDEX,COLUMN_NAME,COLLATION,INDEX_TYPE,SUB_PART,{expression} AS COLUMN_EXPRESSION FROM INFORMATION_SCHEMA.STATISTICS WHERE TABLE_SCHEMA=:owner'+extra+' ORDER BY TABLE_NAME,INDEX_NAME,SEQ_IN_INDEX',p,'索引详情')
        return [dict(OWNER=owner,TABLE_OWNER=owner,TABLE_NAME=r['TABLE_NAME'],INDEX_NAME=r['INDEX_NAME'],
            UNIQUENESS='UNIQUE' if int(r['NON_UNIQUE'])==0 else 'NONUNIQUE',INDEX_TYPE=r['INDEX_TYPE'],
            COLUMN_NAME=r['COLUMN_NAME'] or ('EXPRESSION: '+str(r['COLUMN_EXPRESSION']) if r['COLUMN_EXPRESSION'] else '[表达式不可见]'),
            COLUMN_EXPRESSION=r['COLUMN_EXPRESSION'],COLUMN_POSITION=r['SEQ_IN_INDEX'],DESCEND='DESC' if r['COLLATION']=='D' else 'ASC' if r['COLLATION']=='A' else '',SUB_PART=r['SUB_PART']) for r in rows]

    def references(self,constraints):
        targets={}
        for r in constraints:
            if r['CONSTRAINT_TYPE']!='R' or not r.get('REFERENCED_TABLE_NAME'):continue
            key=(r['R_OWNER'],r['R_CONSTRAINT_NAME']);t=targets.setdefault(key,{'table_name':r['REFERENCED_TABLE_NAME'],'columns':[]})
            if r.get('REFERENCED_COLUMN_NAME') and r['REFERENCED_COLUMN_NAME'] not in t['columns']:t['columns'].append(r['REFERENCED_COLUMN_NAME'])
        return targets

    def dependencies(self,owner,objects):
        result=defaultdict(list);views=[o['OBJECT_NAME'] for o in objects if o['OBJECT_TYPE']=='VIEW']
        if views:
            if self.columns_of('VIEW_TABLE_USAGE'):
                p={'owner':owner};extra=self.names_filter('VIEW_NAME',views,p)
                rows=self.rows('SELECT VIEW_NAME,TABLE_SCHEMA,TABLE_NAME FROM INFORMATION_SCHEMA.VIEW_TABLE_USAGE WHERE VIEW_SCHEMA=:owner'+extra,p,'视图声明依赖')
                for r in rows:result[('VIEW',r['VIEW_NAME'])].append(dict(NAME=r['VIEW_NAME'],TYPE='VIEW',REFERENCED_OWNER=r['TABLE_SCHEMA'],REFERENCED_NAME=r['TABLE_NAME'],REFERENCED_TYPE='TABLE/VIEW（原字典未区分）',REFERENCED_LINK_NAME=None))
            else:mysql_warning('当前服务器未提供可访问的 VIEW_TABLE_USAGE；视图依赖未取得，不根据 SQL 文本猜测关联。')
        if any(o['OBJECT_TYPE'] in ('TRIGGER','PROCEDURE','FUNCTION','EVENT') for o in objects):
            mysql_warning('MySQL/MariaDB 不提供与 Oracle ALL_DEPENDENCIES 等价的完整程序依赖字典；未解析源码推断 JOIN。')
        return result

    def ensure(self,objects,parts):
        by_owner=defaultdict(list)
        for o in objects:by_owner[o['OWNER']].append(o)
        for owner,owner_objects in by_owner.items():
            for part in parts:
                todo=[o for o in owner_objects if part not in o.setdefault('_parts',set())]
                if not todo:continue
                if part=='refs':
                    self.ensure(todo,['constraints'])
                    for o in todo:o['ref_map']=self.references(o['constraints'])
                elif part in ('columns','constraints','indexes'):
                    native=('TABLE','VIEW') if part!='indexes' else ('TABLE','INDEX')
                    active=[o for o in todo if o['OBJECT_TYPE'] in native]
                    names=list(dict.fromkeys(o.get('INDEX_TABLE',o['OBJECT_NAME']) for o in active));result=[]
                    for offset in range(0,len(names),500):result.extend(getattr(self,part)(owner,names[offset:offset+500]))
                    grouped=defaultdict(list)
                    for r in result:grouped[r['TABLE_NAME']].append(r)
                    for o in active:
                        o[part]=grouped.get(o.get('INDEX_TABLE',o['OBJECT_NAME']),[])
                        if o['OBJECT_TYPE']=='INDEX':o[part]=[r for r in o[part] if r['INDEX_NAME']==o['INDEX_NATIVE_NAME']]
                elif part=='dependencies':
                    for offset in range(0,len(todo),500):
                        chunk=todo[offset:offset+500];deps=self.dependencies(owner,chunk)
                        for o in chunk:o['dependencies']=deps.get((o['OBJECT_TYPE'],o['OBJECT_NAME']),[])
                elif part=='source':
                    for o in todo:
                        p={'owner':owner,'name':o['OBJECT_NAME']};typ=o['OBJECT_TYPE'];rows=[]
                        if typ=='VIEW':rows=self.rows('SELECT VIEW_DEFINITION AS SOURCE FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_SCHEMA=:owner AND TABLE_NAME=:name',p,'视图定义')
                        elif typ in ('PROCEDURE','FUNCTION'):rows=self.rows('SELECT ROUTINE_DEFINITION AS SOURCE FROM INFORMATION_SCHEMA.ROUTINES WHERE ROUTINE_SCHEMA=:owner AND ROUTINE_NAME=:name AND ROUTINE_TYPE=:typ',dict(p,typ=typ),'程序定义')
                        elif typ=='TRIGGER':rows=self.rows('SELECT ACTION_STATEMENT AS SOURCE FROM INFORMATION_SCHEMA.TRIGGERS WHERE TRIGGER_SCHEMA=:owner AND TRIGGER_NAME=:name',p,'触发器定义')
                        elif typ=='EVENT':rows=self.rows('SELECT EVENT_DEFINITION AS SOURCE FROM INFORMATION_SCHEMA.EVENTS WHERE EVENT_SCHEMA=:owner AND EVENT_NAME=:name',p,'事件定义')
                        o['source']=(rows[0]['SOURCE'] or '') if rows else ''
                        if typ in ('PROCEDURE','FUNCTION'):
                            o['native_parameters']=self.rows('SELECT SPECIFIC_NAME,ORDINAL_POSITION,PARAMETER_MODE,PARAMETER_NAME,DTD_IDENTIFIER FROM INFORMATION_SCHEMA.PARAMETERS WHERE SPECIFIC_SCHEMA=:owner AND SPECIFIC_NAME=:name AND ROUTINE_TYPE=:typ ORDER BY ORDINAL_POSITION',dict(p,typ=typ),'程序参数')
                        if rows and rows[0]['SOURCE'] is None:mysql_warning(f'{owner}.{o["OBJECT_NAME"]} 定义不可见，可能权限不足。')
                elif part=='sequence':
                    if any(o['OBJECT_TYPE']=='SEQUENCE' for o in todo):mysql_warning('MariaDB 序列定义通过 SHOW CREATE SEQUENCE 按需获取；不读取序列值或调用 NEXTVAL。')
                # Synonyms/materialized views/packages/type bodies have no native
                # MySQL equivalent; no synthetic objects or invented metadata.
                for o in todo:o['_parts'].add(part)
        return objects

    def ddl(self,o):
        if o['ddl'] is not None:return o['ddl'],o['ddl_note']
        typ,owner,name=o['OBJECT_TYPE'],o['OWNER'],o['OBJECT_NAME'];quote=database_quote
        if typ=='INDEX':
            self.ensure([o],['indexes'])
            rows=o['indexes'];parts=[]
            for r in rows:
                part='('+r['COLUMN_EXPRESSION']+')' if r.get('COLUMN_EXPRESSION') else quote(r['COLUMN_NAME'])
                if r.get('SUB_PART') is not None:part+='('+str(r['SUB_PART'])+')'
                if r['DESCEND']:part+=' '+r['DESCEND']
                parts.append(part)
            if rows:
                native=rows[0]['INDEX_TYPE'];prefix='FULLTEXT ' if native=='FULLTEXT' else 'SPATIAL ' if native=='SPATIAL' else 'UNIQUE ' if rows[0]['UNIQUENESS']=='UNIQUE' else ''
                if o['INDEX_NATIVE_NAME']=='PRIMARY':ddl=f'ALTER TABLE {quote(owner)}.{quote(o["INDEX_TABLE"])} ADD PRIMARY KEY ('+', '.join(parts)+');'
                else:ddl=f'CREATE {prefix}INDEX {quote(o["INDEX_NATIVE_NAME"])} ON {quote(owner)}.{quote(o["INDEX_TABLE"])} ('+', '.join(parts)+');'
            else:ddl='-- 索引定义不可见。'
            note='索引 DDL 为 STATISTICS 结构参考，不是原始 SHOW CREATE 语句；前缀/函数表达式/排序按可见信息展示，其他选项可能缺失。完整原始索引选项请导出对应表的 SHOW CREATE TABLE。'
        else:
            try:
                if typ not in ('TABLE','VIEW','TRIGGER','PROCEDURE','FUNCTION','EVENT','SEQUENCE'):raise ValueError('此数据库不支持该原生对象类型。')
                rows=self.rows(f'SHOW CREATE {typ} {quote(owner)}.{quote(name)}',label='原始 DDL',required=True)
                candidates=[v for k,v in rows[0].items() if (str(k).lower().startswith('create ') or str(k).lower()=='sql original statement') and v is not None] if rows else []
                if not candidates:raise ValueError('SHOW CREATE 未返回可见的 CREATE 定义（可能权限不足）。')
                ddl=str(candidates[0]);note=f'{database_kind()} SHOW CREATE 原始 DDL（可能包含 DEFINER/业务逻辑；不是完整数据库备份）。'
            except Exception as e:
                self.ensure([o],['columns','constraints','refs','source'])
                note=f'SHOW CREATE 不可用：{e}。以下仅为可见结构或源码参考，不保证可执行或完整还原。'
                if typ=='VIEW' and o['source']:ddl=f'CREATE VIEW {quote(owner)}.{quote(name)} AS\n'+o['source']+';'
                elif typ=='TABLE':ddl=f'CREATE TABLE {quote(owner)}.{quote(name)} (\n'+',\n'.join('  '+quote(c['COLUMN_NAME'])+' '+c['NATIVE_TYPE']+(' NOT NULL' if c['NULLABLE']=='N' else '') for c in o['columns'])+'\n);\n-- 默认值、生成列、键、存储属性等请参考本节元数据；此处不构造完整重建脚本。'
                else:ddl=o['source'] or '-- 未取得定义；权限不足不表示对象不存在。'
        o['ddl'],o['ddl_note']=ddl,note;return ddl,note


def mysql_metadata():return MySQLMetadata()



def mysql_owner_overview(owner):
    rows=mysql_metadata().rows("SELECT (SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=:owner AND TABLE_TYPE='BASE TABLE') AS TABLE_COUNT,(SELECT COUNT(*) FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=:owner) AS COLUMN_COUNT,(SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLE_CONSTRAINTS WHERE CONSTRAINT_SCHEMA=:owner AND CONSTRAINT_TYPE='PRIMARY KEY') AS PK_COUNT,(SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLE_CONSTRAINTS WHERE CONSTRAINT_SCHEMA=:owner AND CONSTRAINT_TYPE='FOREIGN KEY') AS FK_COUNT",{'owner':owner},'Owner 概览',True)
    return tuple(int(rows[0][k]) for k in ('TABLE_COUNT','COLUMN_COUNT','PK_COUNT','FK_COUNT'))


def mysql_type_counts(owner):
    md=mysql_metadata();p={'owner':owner};counts=Counter()
    queries=[
        "SELECT CASE WHEN TABLE_TYPE IN ('VIEW','SYSTEM VIEW') THEN 'VIEW' WHEN TABLE_TYPE='SEQUENCE' THEN 'SEQUENCE' ELSE 'TABLE' END AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=:owner GROUP BY OBJECT_TYPE",
        "SELECT 'INDEX' AS OBJECT_TYPE,COUNT(*) AS CNT FROM (SELECT DISTINCT TABLE_NAME,INDEX_NAME FROM INFORMATION_SCHEMA.STATISTICS WHERE TABLE_SCHEMA=:owner) I",
        "SELECT ROUTINE_TYPE AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.ROUTINES WHERE ROUTINE_SCHEMA=:owner GROUP BY ROUTINE_TYPE",
        "SELECT 'TRIGGER' AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.TRIGGERS WHERE TRIGGER_SCHEMA=:owner",
        "SELECT 'EVENT' AS OBJECT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.EVENTS WHERE EVENT_SCHEMA=:owner",
    ]
    for sql in queries:
        for r in md.rows(sql,p,'Owner 对象类型数量'):counts[r['OBJECT_TYPE']]+=int(r['CNT'])
    return pd.DataFrame([{'OBJECT_TYPE':t,'OBJECT_COUNT':v,'VALID_COUNT':0,'INVALID_COUNT':0,'OTHER_STATUS_COUNT':v} for t,v in counts.items()],columns=['OBJECT_TYPE','OBJECT_COUNT','VALID_COUNT','INVALID_COUNT','OTHER_STATUS_COUNT'])


def mysql_tables(owner,keyword=None):
    p={'owner':owner};extra=''
    if keyword:extra=' AND LOCATE(LOWER(:keyword),LOWER(TABLE_NAME))>0';p['keyword']=keyword
    rows=mysql_metadata().rows("SELECT TABLE_SCHEMA AS OWNER,TABLE_NAME,TABLE_ROWS AS NUM_ROWS,NULL AS LAST_ANALYZED,UPDATE_TIME AS TABLE_UPDATE_TIME,ENGINE FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA=:owner AND TABLE_TYPE='BASE TABLE'"+extra+' ORDER BY TABLE_NAME',p,'表统计')
    return add_table_alias(pd.DataFrame(rows,columns=['OWNER','TABLE_NAME','NUM_ROWS','LAST_ANALYZED','TABLE_UPDATE_TIME','ENGINE']))


def mysql_foreign_keys(owner,table_name=None,incoming=False):
    p={'owner':owner};prefix='K.REFERENCED_TABLE_SCHEMA' if incoming else 'K.TABLE_SCHEMA';extra=''
    if table_name is not None:
        p['name']=table_name;extra=' AND '+('K.REFERENCED_TABLE_NAME' if incoming else 'K.TABLE_NAME')+'=:name'
    sql='SELECT K.TABLE_SCHEMA,K.TABLE_NAME,K.CONSTRAINT_NAME,K.COLUMN_NAME,K.REFERENCED_TABLE_SCHEMA,K.REFERENCED_TABLE_NAME,K.REFERENCED_COLUMN_NAME,K.ORDINAL_POSITION,R.UNIQUE_CONSTRAINT_NAME,R.DELETE_RULE,R.UPDATE_RULE FROM INFORMATION_SCHEMA.KEY_COLUMN_USAGE K LEFT JOIN INFORMATION_SCHEMA.REFERENTIAL_CONSTRAINTS R ON K.CONSTRAINT_SCHEMA=R.CONSTRAINT_SCHEMA AND K.TABLE_NAME=R.TABLE_NAME AND K.CONSTRAINT_NAME=R.CONSTRAINT_NAME WHERE K.REFERENCED_TABLE_NAME IS NOT NULL AND '+prefix+'=:owner'+extra+' ORDER BY K.TABLE_SCHEMA,K.TABLE_NAME,K.CONSTRAINT_NAME,K.ORDINAL_POSITION'
    raw=mysql_metadata().rows(sql,p,'双向外键关系');result=[]
    for r in raw:
        if incoming:
            result.append({'CHILD_OWNER':r['TABLE_SCHEMA'],'CHILD_TABLE':r['TABLE_NAME'],'FK_CONSTRAINT_NAME':r['CONSTRAINT_NAME'],'CHILD_COLUMN':r['COLUMN_NAME'],'PARENT_OWNER':r['REFERENCED_TABLE_SCHEMA'],'PARENT_TABLE':r['REFERENCED_TABLE_NAME'],'PARENT_CONSTRAINT_NAME':r['UNIQUE_CONSTRAINT_NAME'],'PARENT_COLUMN':r['REFERENCED_COLUMN_NAME'],'POSITION':r['ORDINAL_POSITION'],'STATUS':'NOT PROVIDED','DELETE_RULE':r['DELETE_RULE'],'UPDATE_RULE':r['UPDATE_RULE']})
        else:
            result.append({'FK_OWNER':r['TABLE_SCHEMA'],'FK_TABLE':r['TABLE_NAME'],'FK_CONSTRAINT_NAME':r['CONSTRAINT_NAME'],'FK_COLUMN':r['COLUMN_NAME'],'PK_OWNER':r['REFERENCED_TABLE_SCHEMA'],'PK_TABLE':r['REFERENCED_TABLE_NAME'],'PK_CONSTRAINT_NAME':r['UNIQUE_CONSTRAINT_NAME'],'PK_COLUMN':r['REFERENCED_COLUMN_NAME'],'POSITION':r['ORDINAL_POSITION'],'STATUS':'NOT PROVIDED','DELETE_RULE':r['DELETE_RULE'],'UPDATE_RULE':r['UPDATE_RULE']})
    columns=['CHILD_OWNER','CHILD_TABLE','FK_CONSTRAINT_NAME','CHILD_COLUMN','PARENT_OWNER','PARENT_TABLE','PARENT_CONSTRAINT_NAME','PARENT_COLUMN','POSITION','STATUS','DELETE_RULE','UPDATE_RULE'] if incoming else ['FK_OWNER','FK_TABLE','FK_CONSTRAINT_NAME','FK_COLUMN','PK_OWNER','PK_TABLE','PK_CONSTRAINT_NAME','PK_COLUMN','POSITION','STATUS','DELETE_RULE','UPDATE_RULE']
    return pd.DataFrame(result,columns=columns)


def mysql_possible_relations(owner,table_name):
    rows=mysql_metadata().rows("SELECT A.TABLE_SCHEMA AS OWNER,A.TABLE_NAME AS SELECTED_TABLE,A.COLUMN_NAME AS KEY_COLUMN,A.COLUMN_TYPE AS DATA_TYPE,B.TABLE_NAME AS POSSIBLE_RELATED_TABLE,B.COLUMN_NAME AS POSSIBLE_RELATED_COLUMN FROM INFORMATION_SCHEMA.COLUMNS A JOIN INFORMATION_SCHEMA.COLUMNS B ON A.TABLE_SCHEMA=B.TABLE_SCHEMA AND A.COLUMN_NAME=B.COLUMN_NAME AND A.TABLE_NAME<>B.TABLE_NAME AND A.COLUMN_TYPE=B.COLUMN_TYPE AND COALESCE(A.COLLATION_NAME,'')=COALESCE(B.COLLATION_NAME,'') WHERE A.TABLE_SCHEMA=:owner AND A.TABLE_NAME=:name AND (UPPER(A.COLUMN_NAME) LIKE '%ID' OR UPPER(A.COLUMN_NAME) LIKE '%CODE' OR UPPER(A.COLUMN_NAME) LIKE '%NO' OR UPPER(A.COLUMN_NAME) LIKE '%KEY' OR UPPER(A.COLUMN_NAME) IN ('ID','UUID','GUID')) ORDER BY A.COLUMN_NAME,B.TABLE_NAME",{'owner':owner,'name':table_name},'未验证候选关系')
    return pd.DataFrame(rows,columns=['OWNER','SELECTED_TABLE','KEY_COLUMN','DATA_TYPE','POSSIBLE_RELATED_TABLE','POSSIBLE_RELATED_COLUMN'])


def mysql_metrics(o):
    key=('mysql_object_metrics',o['OWNER'],o['OBJECT_TYPE'],o['OBJECT_NAME'])
    cache=st.session_state.setdefault('detail_cache',{})
    if key in cache:return cache[key]
    constraints={};indexes=1 if o['OBJECT_TYPE']=='INDEX' else 0
    if o['OBJECT_TYPE']=='TABLE':
        p={'owner':o['OWNER'],'name':o['OBJECT_NAME']}
        rows=mysql_metadata().rows('SELECT CONSTRAINT_TYPE,COUNT(*) AS CNT FROM INFORMATION_SCHEMA.TABLE_CONSTRAINTS WHERE CONSTRAINT_SCHEMA=:owner AND TABLE_NAME=:name GROUP BY CONSTRAINT_TYPE',p,'当前对象约束数量')
        constraints={r['CONSTRAINT_TYPE']:int(r['CNT']) for r in rows}
        rows=mysql_metadata().rows('SELECT COUNT(DISTINCT INDEX_NAME) AS CNT FROM INFORMATION_SCHEMA.STATISTICS WHERE TABLE_SCHEMA=:owner AND TABLE_NAME=:name',p,'当前对象索引数量')
        indexes=int(rows[0]['CNT']) if rows else 0
    cache[key]=[o.get('COLUMN_COUNT',0),constraints.get('PRIMARY KEY',0),constraints.get('FOREIGN KEY',0),sum(constraints.values()),indexes]
    return cache[key]


def mysql_search_projection(objects,query,column_keyword,include_sql,expand,annotations):
    tokens=[t.casefold() for t in re.split(r'[,，\s]+',query.strip()) if t]
    words=list(dict.fromkeys(w for t in tokens for w in (ALIASES.get(t,(t,)) if expand else (t,))))
    if not words and not column_keyword:return objects
    result={k:dict(o,columns=list(o['columns']),dependencies=list(o['dependencies'])) for k,o in objects.items()}
    by_owner=defaultdict(list)
    for k in objects:by_owner[k[0]].append(k)
    md=mysql_metadata()
    for owner,keys in by_owner.items():
        names=list(dict.fromkeys(k[2] for k in keys if k[1] in ('TABLE','VIEW')))
        search_words=list(dict.fromkeys(words+([column_keyword.casefold()] if column_keyword else [])))
        for offset in range(0,len(names),500):
            p={'owner':owner};extra=md.names_filter('TABLE_NAME',names[offset:offset+500],p)
            match=[]
            for i,w in enumerate(search_words):p['w'+str(i)]=w;match.append(f'LOCATE(:w{i},LOWER(COLUMN_NAME))>0 OR LOCATE(:w{i},LOWER(COLUMN_COMMENT))>0')
            sql='SELECT TABLE_NAME,COLUMN_NAME,COLUMN_COMMENT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA=:owner'+extra+' AND ('+' OR '.join(match)+')'
            rows=memo_query(('mysql_search',sql,tuple(sorted((k,str(v)) for k,v in p.items()))),md.rows,sql,p,'搜索命中列/注释')
            for r in rows:
                for k in keys:
                    if k[1] in ('TABLE','VIEW') and k[2]==r['TABLE_NAME'] and not any(c['COLUMN_NAME']==r['COLUMN_NAME'] for c in result[k]['columns']):result[k]['columns'].append({'COLUMN_NAME':r['COLUMN_NAME'],'COMMENTS':r['COLUMN_COMMENT'] or ''})
        if words:
            views=[objects[k] for k in keys if k[1]=='VIEW']
            md.ensure(views,['dependencies'])
            for o in views:result[(o['OWNER'],o['OBJECT_TYPE'],o['OBJECT_NAME'])]['dependencies']=list(o['dependencies'])
        if include_sql and tokens:
            views=[objects[k] for k in keys if k[1]=='VIEW'];md.ensure(views,['source'])
            for o in views:result[(o['OWNER'],o['OBJECT_TYPE'],o['OBJECT_NAME'])]['source']=o['source']
    for (owner,name,column),meaning_text in annotations.items():
        if column:
            for k,o in result.items():
                if k[0]==owner and k[2]==name and k[1] in ('TABLE','VIEW') and not any(c['COLUMN_NAME']==column for c in o['columns']):o['columns'].append({'COLUMN_NAME':column,'COMMENTS':''})
    return result


def mysql_full_catalog(conn,owners,progress):
    data={'objects':{},'warnings':[],'loaded':datetime.now().astimezone().isoformat(timespec='seconds')}
    previous=st.session_state.get('catalog');st.session_state['catalog']=data
    try:
        for i,owner in enumerate(owners):
            progress.progress(i/max(1,len(owners)),text='读取 '+owner+' 原生元数据…')
            entries=mysql_metadata().entries(owner);data['objects'].update(entries)
            mysql_metadata().ensure(list(entries.values()),['columns','constraints','refs','indexes','dependencies','source','target','sequence'])
        progress.progress(1.0,text='元数据读取完成');return data
    finally:
        if previous is not None:st.session_state['catalog']=previous
        else:st.session_state.pop('catalog',None)


def mysql_prepare_export(conn,data,keys,include_indexes,progress):
    progress.progress(0.0,text='按导出范围补齐 '+database_kind()+' 原生元数据…')
    mysql_metadata().ensure([data['objects'][k] for k in keys],['columns','constraints','refs','dependencies','source','target','sequence']+(['indexes'] if include_indexes else []))



def schema_summary():
    return mysql_metadata().schema_counts() if is_mysql_family() else _oracle_schema_summary()

def get_owner_overview(owner):
    return mysql_owner_overview(owner) if is_mysql_family() else _oracle_get_owner_overview(owner)

def get_owner_object_type_counts(owner):
    return mysql_type_counts(owner) if is_mysql_family() else _oracle_get_owner_object_type_counts(owner)

def get_tables(owner,keyword=None):
    return mysql_tables(owner,keyword) if is_mysql_family() else _oracle_get_tables(owner,keyword)

def get_foreign_keys_from_table(owner,table_name):
    return mysql_foreign_keys(owner,table_name,False) if is_mysql_family() else _oracle_get_foreign_keys_from_table(owner,table_name)

def get_foreign_keys_to_table(owner,table_name):
    return mysql_foreign_keys(owner,table_name,True) if is_mysql_family() else _oracle_get_foreign_keys_to_table(owner,table_name)

def get_incoming_schema(owner):
    return mysql_foreign_keys(owner,None,True) if is_mysql_family() else _oracle_get_incoming_schema(owner)

def get_possible_relations(owner,table_name):
    return mysql_possible_relations(owner,table_name) if is_mysql_family() else _oracle_get_possible_relations(owner,table_name)

def load_owner_listing(owner):
    return mysql_metadata().entries(owner) if is_mysql_family() else _oracle_load_owner_listing(owner)

def ensure_object_parts(conn,o,parts):
    if is_mysql_family():mysql_metadata().ensure([o],parts);return o
    return _oracle_ensure_object_parts(conn,o,parts)

def get_object_metrics(o):
    return mysql_metrics(o) if is_mysql_family() else _oracle_get_object_metrics(o)

def get_ddl(conn,o):
    return mysql_metadata().ddl(o) if is_mysql_family() else _oracle_get_ddl(conn,o)

def search_projection(objects,query,column_keyword,include_sql,expand,annotations):
    if is_mysql_family():return mysql_search_projection(objects,query,column_keyword,include_sql,expand,annotations)
    return _oracle_search_projection(objects,query,column_keyword,include_sql,expand,annotations)

def load_catalog(conn,owners,progress):
    return mysql_full_catalog(conn,owners,progress) if is_mysql_family() else _oracle_load_catalog(conn,owners,progress)

def prepare_export_parts(conn,data,keys,include_indexes,progress):
    if is_mysql_family():return mysql_prepare_export(conn,data,keys,include_indexes,progress)
    return _oracle_prepare_export_parts(conn,data,keys,include_indexes,progress)

def validate_sql(sql):
    return mysql_validate_sql(sql) if is_mysql_family() else _oracle_validate_sql(sql)

def execute_user_sql(sql,limit,progress):
    return mysql_execute_user_sql(sql,limit,progress) if is_mysql_family() else _oracle_execute_user_sql(sql,limit,progress)

def qname(name):return database_quote(name)

def oracle_type(row):
    return str(row['NATIVE_TYPE']) if is_mysql_family() and row.get('NATIVE_TYPE') else _oracle_oracle_type(row)

def alias_for_table(owner,table_name):
    if not astro_schema_scope(owner):return ''
    return _oracle_alias_for_table(ASTRO_REMARK_SCHEMA,table_name)


def object_markdown(conn,o,annotations,include_ddl=True,include_indexes=True):
    text=_oracle_object_markdown(conn,o,annotations,include_ddl,include_indexes)
    if is_mysql_family():
        text=text.replace('Oracle 类型',database_kind()+' 原生类型').replace('### 视图定义','### 对象定义 / 源码参考')
        text=text.replace('### 索引（数据字典列信息；函数索引的隐藏列不能当作表达式）','### 索引（原生类型、前缀长度与函数表达式详见索引详情；完整选项以表 SHOW CREATE 为准）')
        text+='\n> 状态 NOT PROVIDED 表示原生字典未提供 Oracle 式 VALID/INVALID 状态，不意味着对象无效。\n'
        native={k:o[k] for k in ('INDEX_TABLE','INDEX_NATIVE_NAME','TABLE_ENGINE','TABLE_UPDATE_TIME','SCHEDULER_STATUS') if k in o and o[k] is not None}
        if native:text+='\n### 原生补充信息\n\n'+cell(native)+'\n'
        if o.get('native_parameters'):text+='\n### 程序参数（原生字典）\n\n'+df_markdown(pd.DataFrame(o['native_parameters']))+'\n'
        for r in o['constraints']:
            if r['CONSTRAINT_TYPE']=='R':text+='\n- 外键 '+cell(r['CONSTRAINT_NAME'])+' 更新规则：'+cell(r.get('UPDATE_RULE'))+'\n'
    return text

def export_markdown(conn,data,keys,annotations,info,include_ddl,include_indexes,progress):
    text=_oracle_export_markdown(conn,data,keys,annotations,info,include_ddl,include_indexes,progress)
    if is_mysql_family():
        text=text.replace('# Oracle 数据库结构与业务说明','# '+database_kind()+' 数据库结构与业务说明',1)
        text+='\n> OWNER 在此表示数据库/Schema；元数据来自 INFORMATION_SCHEMA 和 SHOW CREATE。数据库不支持的 Oracle 原生类型不伪造，未取得的定义/依赖会标记。SQL 使用本数据库方言，不自动将 Oracle SQL 翻译为 MySQL SQL。\n'
    return text


def clear_login_password_on_database_change():
    st.session_state.pop('login_password',None)


def parse_mysql_dsn(dsn):
    from urllib.parse import urlsplit,unquote
    value=dsn.strip();parts=urlsplit(value if '://' in value else 'mysql://'+value)
    if parts.scheme not in ('mysql','mariadb'):raise ValueError('DSN 仅支持 host:port/database 或 mysql://、mariadb:// 格式。')
    if parts.username is not None or parts.password is not None:raise ValueError('DSN 不应包含账号或密码，请使用独立输入框。')
    if parts.query or parts.fragment:raise ValueError('DSN 不支持查询参数，请使用页面 TLS 等选项。')
    if not parts.hostname:raise ValueError('请输入有效主机名。')
    return parts.hostname,parts.port or 3306,unquote(parts.path.lstrip('/'))




# The Astro mapping is a user-provided remark for this ONE Oracle service/schema.
# It is not a global database dictionary and is never a substitute for COMMENT.
ASTRO_REMARK_HOST='dscn085-lx2310.ikea.com'
ASTRO_REMARK_PORT=1521
ASTRO_REMARK_SERVICE='acd085db.ikea.com'
ASTRO_REMARK_SCHEMA='AST085'


def astro_connection_target(dsn):
    """Parse a DSN locally; do not connect, resolve DNS, query data, or guess.
    Unknown aliases, SID-only DSNs, and ambiguous multi-endpoint DSNs opt out.
    """
    try:
        params=oracledb.ConnectParams()
        params.parse_connect_string(str(dsn).strip())
        canonical=params.get_connect_string() or ''
        fields={}
        for key in ('HOST','PORT','SERVICE_NAME'):
            values=re.findall(r'\(\s*'+key+r'\s*=\s*([^()]*)\)',canonical,re.I)
            # Never match one target hidden inside a descriptor with alternatives.
            if len(values)!=1:return None
            fields[key]=values[0].strip().strip('"').strip()
        if not fields['HOST'] or not fields['SERVICE_NAME']:return None
        return (fields['HOST'].rstrip('.').casefold(),int(fields['PORT']),
                fields['SERVICE_NAME'].rstrip('.').casefold())
    except Exception:
        return None


def astro_connection_scope():
    if 'conn' not in st.session_state or database_kind()!='Oracle':return False
    info=st.session_state.get('info',{});dsn=info.get('dsn','')
    cache=st.session_state.get('_astro_connection_scope_cache')
    if cache is None or cache.get('dsn')!=dsn:
        target=astro_connection_target(dsn)
        expected=(ASTRO_REMARK_HOST.casefold(),ASTRO_REMARK_PORT,ASTRO_REMARK_SERVICE.casefold())
        cache={'dsn':dsn,'matches':target==expected}
        st.session_state['_astro_connection_scope_cache']=cache
    return bool(cache['matches'])


def astro_schema_scope(owner):
    return str(owner or '').strip().upper()==ASTRO_REMARK_SCHEMA and astro_connection_scope()


def render_astro_schema_remark(owner):
    if not astro_schema_scope(owner):return
    with st.expander('Astro 业务别名（AST085 专属备注）',expanded=False):
        alias_page(owner)


if __name__=='__main__' or _inside_streamlit():app()
