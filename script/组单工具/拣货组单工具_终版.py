# -*- coding: utf-8 -*-
"""单文件拣货组单工具。双击本文件启动，无需 bat、SQL 或其他脚本。
首次运行需安装依赖（需网络和 pip 权限）；Python 建议 3.10–3.12。
启动失败显示错误窗口和日志位置；启动成功后不要关闭终端。
"""
import os, sys, subprocess, importlib.util
from pathlib import Path

def _notice(title,message,error=False):
    try:
        import tkinter as tk
        from tkinter import messagebox
        root=tk.Tk();root.withdraw();root.attributes('-topmost',True)
        (messagebox.showerror if error else messagebox.showinfo)(title,message,parent=root)
        root.destroy()
    except Exception:
        try:print(title+'\n'+message,flush=True)
        except Exception:pass

def _launch():
    import socket,time,tempfile,webbrowser,http.client,traceback
    from datetime import datetime
    logdir=Path(tempfile.gettempdir())/'picking_batcher_logs';logdir.mkdir(parents=True,exist_ok=True)
    logfile=logdir/('startup_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.log')
    child=None
    def say(msg):
        try:print(msg,flush=True)
        except Exception:pass
    try:
        if sys.version_info<(3,10):raise RuntimeError('请安装 Python 3.10 或更高版本（建议 3.12），再双击此脚本。')
        executable=Path(sys.executable)
        if os.name=='nt' and executable.name.lower()=='pythonw.exe':
            console=executable.with_name('python.exe')
            if console.exists():executable=console
        env=os.environ.copy();env['PYTHONIOENCODING']='utf-8';env['PYTHONUNBUFFERED']='1'
        env['STREAMLIT_BROWSER_GATHER_USAGE_STATS']='false'
        requirements={'streamlit':'streamlit>=1.40,<2','pandas':'pandas>=2.2,<3','numpy':'numpy>=1.26,<3','openpyxl':'openpyxl>=3.1,<4'}
        missing=[spec for module,spec in requirements.items() if importlib.util.find_spec(module) is None]
        with logfile.open('a',encoding='utf-8') as log:
            log.write('Python: '+sys.version+'\nExecutable: '+str(executable)+'\nScript: '+str(Path(__file__).resolve())+'\n');log.flush()
            if missing:
                say('首次运行正在安装依赖，请耐心等待。日志：'+str(logfile))
                if sys.stdout is None:_notice('首次启动','正在安装网页工具依赖，可能需要几分钟。\n需可访问 Python 软件包源；失败会另行提示。')
                check=subprocess.run([str(executable),'-m','pip','--version'],stdout=log,stderr=subprocess.STDOUT,env=env)
                if check.returncode:
                    repair=subprocess.run([str(executable),'-m','ensurepip','--upgrade'],stdout=log,stderr=subprocess.STDOUT,env=env)
                    if repair.returncode:raise RuntimeError('pip 不可用。请使用包含 pip 的 Python 安装程序修复安装。')
                commands=[[str(executable),'-m','pip','install','--disable-pip-version-check',*missing],
                          [str(executable),'-m','pip','install','--user','--disable-pip-version-check',*missing]]
                for command in commands:
                    install=subprocess.run(command,stdout=log,stderr=subprocess.STDOUT,env=env)
                    if install.returncode==0:break
                else:raise RuntimeError('依赖安装失败，可能是公司代理、网络或安装权限限制。请将启动日志发给 IT 检查。')
            probe=subprocess.run([str(executable),'-c','import streamlit,pandas,numpy,openpyxl; from streamlit import session_state'],stdout=log,stderr=subprocess.STDOUT,env=env)
            if probe.returncode:raise RuntimeError('已有依赖无法导入或损坏，请查看日志修复 Python 环境。')
            # 不依赖 streamlit/pip 命令的 PATH；动态端口避免常见端口占用。
            with socket.socket() as sock:
                sock.bind(('127.0.0.1',0));port=sock.getsockname()[1]
            url=f'http://127.0.0.1:{port}'
            command=[str(executable),'-m','streamlit','run',str(Path(__file__).resolve()),
                     '--server.address=127.0.0.1',f'--server.port={port}',
                     '--server.headless=true','--browser.gatherUsageStats=false',
                     '--server.fileWatcherType=none','--','--web-ui']
            child=subprocess.Popen(command,stdout=log,stderr=subprocess.STDOUT,env=env,cwd=str(Path(__file__).resolve().parent))
            say('正在启动网页服务…')
            ready=False;deadline=time.monotonic()+90
            while time.monotonic()<deadline:
                if child.poll() is not None:raise RuntimeError('网页服务提前退出，退出码 '+str(child.returncode)+'。')
                conn=None
                try:
                    conn=http.client.HTTPConnection('127.0.0.1',port,timeout=1)
                    conn.request('GET','/_stcore/health');response=conn.getresponse()
                    ready=response.status==200;response.read()
                except (OSError,http.client.HTTPException):pass
                finally:
                    if conn:conn.close()
                if ready:break
                time.sleep(.3)
            if not ready:raise RuntimeError('90秒内未能启动本地网页服务。可能被安全软件拦截，请检查日志。')
            say('启动成功：'+url+'\n请保持此终端打开；关闭终端/按 Ctrl+C 可停止。\n启动日志：'+str(logfile))
            try:opened=webbrowser.open(url,new=2)
            except Exception:opened=False
            if not opened or sys.stdout is None:_notice('拣货组单工具已启动','浏览器地址：\n'+url+'\n\n若未自动打开，请复制到浏览器。\n关闭启动进程可停止服务。')
            rc=child.wait()
            if rc:raise RuntimeError('网页服务停止，退出码 '+str(rc)+'。')
    except KeyboardInterrupt:
        say('正在停止工具…')
    except Exception as exc:
        with logfile.open('a',encoding='utf-8') as log:log.write(traceback.format_exc())
        try:tail=logfile.read_text(encoding='utf-8',errors='replace')[-2200:]
        except Exception:tail=''
        _notice('组单工具启动失败',str(exc)+'\n\n日志位置：'+str(logfile)+'\n\n日志末尾：\n'+tail,True)
    finally:
        if child and child.poll() is None:
            child.terminate()
            try:child.wait(timeout=5)
            except subprocess.TimeoutExpired:child.kill()

if __name__=='__main__' and '--web-ui' not in sys.argv and '--self-test' not in sys.argv:
    _launch()
    sys.exit()

import numpy as np
import pandas as pd
from datetime import datetime
from io import BytesIO
import re, time
COORDS=['start_aisle','end_aisle','start_rack_no','end_rack_no']
CAPS={'Multi OLs Order':8,'Single OL Order':16}
REQUIRED=['ordno','eorderid','deldate','regdate','ordersource','ord_flat_type','ord_ols_type','ord_normal_ols_type','pcs',*COORDS,'aisle_qty','rack_no_qty','module_range']
def normalize(df):
    df=df.copy(); df.columns=[str(c).lower().strip() for c in df.columns]
    missing=set(REQUIRED)-set(df.columns)
    if missing: raise ValueError('缺少字段: '+', '.join(sorted(missing)))
    for c in ['ordno','eorderid']:
        df[c]=df[c].astype('string').str.strip()
    for c in ['deldate','regdate']: df[c]=pd.to_datetime(df[c],errors='coerce')
    for c in COORDS+['pcs']: df[c]=pd.to_numeric(df[c],errors='coerce')
    return df.reset_index(drop=True)
def validate(df):
    d=df.copy(); reasons=pd.Series('',index=d.index)
    def flag(mask,msg):
        nonlocal reasons
        reasons.loc[mask]=reasons.loc[mask]+msg+'; '
    flag(d.ordno.isna()|d.ordno.eq(''),'内部订单号为空')
    flag(d.ordno.duplicated(keep=False),'内部订单号重复（全部隔离，避免重复组单）')
    flag(~d.ord_normal_ols_type.isin(CAPS),'非FlatPack行类型无法识别')
    flag(d.ord_flat_type.eq('Pure Flatpack Order'),'纯FlatPack不适用本工具')
    flag(~np.isfinite(d[COORDS].to_numpy(dtype=float)).all(axis=1),'范围为空或非有限数字')
    flag((d[COORDS]<0).any(axis=1),'范围为负数')
    flag((d.start_aisle>d.end_aisle)|(d.start_rack_no>d.end_rack_no),'范围起止倒置')
    flag(d.pcs.isna()|(d.pcs<0),'件数为空或为负')
    d['exception_reason']=reasons
    return d[reasons.eq('')].drop(columns='exception_reason').reset_index(drop=True),d[reasons.ne('')].reset_index(drop=True)
def parse_ids(text): return list(dict.fromkeys(x for x in re.split(r'[\s,;，；]+',text.strip()) if x))
def bounds(a,ids):
    z=a[ids]; return np.array([z[:,0].min(),z[:,1].max(),z[:,2].min(),z[:,3].max()])
def cost(b,objective='perimeter',wx=1.,wy=1.):
    x=(b[...,1]-b[...,0]+1)*wx; y=(b[...,3]-b[...,2]+1)*wy
    return x*y if objective=='area' else 2*(x+y)
def total(a,groups,obj,wx,wy): return float(sum(cost(bounds(a,g),obj,wx,wy) for g in groups))
def optimize_pool(a,cap,obj,wx,wy,seconds,starts):
    n=len(a)
    if not n:return [],0.,0.
    # 原始输入顺序作为可核对基线，容量固定。
    baseline=[list(range(i,min(i+cap,n))) for i in range(0,n,cap)]
    best=[g[:] for g in baseline]; base=total(a,best,obj,wx,wy); bestval=base
    deadline=time.monotonic()+seconds
    for start in range(starts):
        if start and time.monotonic()>deadline:break
        axis=start%4
        orders=np.lexsort((np.arange(n),a[:,(axis+2)%4],a[:,axis]))
        active=np.ones(n,dtype=bool); groups=[]
        for seed in orders:
            if not active[seed]: continue
            g=[int(seed)]; active[seed]=False; b=a[seed].copy()
            while len(g)<cap and active.any():
                ids=np.flatnonzero(active); z=a[ids]
                unions=np.column_stack([np.minimum(b[0],z[:,0]),np.maximum(b[1],z[:,1]),np.minimum(b[2],z[:,2]),np.maximum(b[3],z[:,3])])
                delta=cost(unions,obj,wx,wy)-cost(b,obj,wx,wy)
                # 同增量时优先选择自身范围小的订单，稳定确定性结果。
                j=np.lexsort((ids,cost(z,obj,wx,wy),delta))[0]
                idx=int(ids[j]); g.append(idx); active[idx]=False; b=unions[j]
            groups.append(g)
        val=total(a,groups,obj,wx,wy)
        if val<bestval-1e-9: best,bestval=groups,val
    # 有界局部交换：始终保持每组原有订单数量不变，且只接受目标严格下降。
    if len(best)>1:
        changed=True
        while changed and time.monotonic()<deadline:
            changed=False
            boxes=np.array([bounds(a,g) for g in best]); centers=(boxes[:,[0,2]]+boxes[:,[1,3]])/2
            for i in range(len(best)):
                if time.monotonic()>deadline: break
                distance=((centers-centers[i])*[wx,wy])**2
                near=np.argsort(distance.sum(axis=1),kind='stable')[1:13]
                for j in near:
                    if j<=i:continue
                    gi,gj=best[i],best[j]; old=float(cost(bounds(a,gi),obj,wx,wy)+cost(bounds(a,gj),obj,wx,wy))
                    gain=0.; choice=None
                    for u in range(len(gi)):
                        for v in range(len(gj)):
                            if time.monotonic()>deadline:break
                            ni=gi.copy();nj=gj.copy();ni[u],nj[v]=gj[v],gi[u]
                            nv=float(cost(bounds(a,ni),obj,wx,wy)+cost(bounds(a,nj),obj,wx,wy))
                            if old-nv>gain+1e-9:gain=old-nv;choice=(ni,nj)
                        if time.monotonic()>deadline:break
                    if choice:
                        best[i],best[j]=choice; changed=True
                        break
    return best,base,total(a,best,obj,wx,wy)
def batch_orders(df,objective='perimeter',wx=1.,wy=1.,tail='hold',separate=(),seconds=20,starts=4):
    valid,bad=validate(normalize(df)); valid=valid.sort_values('ordno',kind='stable').reset_index(drop=True)
    keys=['ord_normal_ols_type',*separate]; details=[];summary=[];tails=[];base_sum=0.;final_sum=0.
    pools=list(valid.groupby(keys,dropna=False,sort=True)); run=datetime.now().strftime('%Y%m%d_%H%M%S_%f');counter=0
    for key,pool in pools:
        pool=pool.reset_index(drop=True); typ=pool.ord_normal_ols_type.iloc[0];cap=CAPS[typ]
        a=pool[COORDS].to_numpy(float)
        groups,base,optimized=optimize_pool(a,cap,objective,wx,wy,max(1,seconds/max(len(pools),1)),starts)
        base_sum+=base;final_sum+=optimized
        for g in groups:
            part=pool.iloc[g].copy();b=bounds(a,g);counter+=1
            if len(g)<cap and tail=='hold':
                part['exception_reason']=f'不足整批：{len(g)}/{cap}，待下轮组单';tails.append(part);continue
            bid=f'{run}_{"M" if cap==8 else "S"}{counter:05d}'
            part['batch_id']=bid;part['batch_order_count']=len(g);part['batch_capacity']=cap
            part['batch_status']='FULL' if len(g)==cap else 'PARTIAL'
            for c,v in zip(COORDS,b):part['batch_'+c]=v
            part['batch_objective']=float(cost(b,objective,wx,wy));details.append(part)
            row={'batch_id':bid,'order_type':typ,'order_count':len(g),'capacity':cap,'status':part.batch_status.iloc[0], 'pcs':float(part.pcs.sum())}
            row.update(dict(zip(COORDS,b)));row.update({'area_index':float(cost(b,'area',wx,wy)),'perimeter_index':float(cost(b,'perimeter',wx,wy)),'objective_value':float(cost(b,objective,wx,wy))})
            for c in separate:row[c]=str(part[c].iloc[0])
            summary.append(row)
    detail=pd.concat(details,ignore_index=True) if details else pd.DataFrame(columns=REQUIRED+['batch_id'])
    taildf=pd.concat(tails,ignore_index=True) if tails else pd.DataFrame(columns=REQUIRED+['exception_reason'])
    assert len(detail)+len(taildf)+len(bad)==len(df)
    assert not detail.ordno.duplicated().any()
    stats={'run_id':run,'input_orders':len(df),'valid_orders':len(valid),'batched_orders':len(detail),'held_orders':len(taildf),'invalid_orders':len(bad),'batch_count':len(summary),'objective':objective,'aisle_weight':wx,'rack_weight':wy,'tail_policy':tail,'baseline_all_groups':base_sum,'optimized_all_groups_including_held':final_sum,'improvement_pct':100*(base_sum-final_sum)/base_sum if base_sum else 0,'emitted_objective':sum(r['objective_value'] for r in summary),'comparison_note':'基线与优化均包括尾组；正式输出指标仅含已发放批次；不代表实际距离'}
    return detail,pd.DataFrame(summary),taildf,bad,stats
def excel_export(result,filters,missing):
    detail,summary,tail,bad,stats=result; stream=BytesIO()
    sheets={'订单明细':detail,'批次汇总':summary,'待组单尾单':tail,'异常订单':bad,'未匹配订单号':pd.DataFrame({'requested_id':missing}),'运行参数':pd.DataFrame([{'parameter':k,'value':str(v)} for k,v in {**stats,**filters}.items()])}
    with pd.ExcelWriter(stream,engine='openpyxl') as writer:
        for name,data in sheets.items():
            data.to_excel(writer,sheet_name=name,index=False);ws=writer.sheets[name];ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
            from openpyxl.styles import Font,PatternFill
            for cell in ws[1]:cell.font=Font(color='FFFFFF',bold=True);cell.fill=PatternFill('solid',fgColor='0058A3')
            from openpyxl.utils import get_column_letter
            for i,col in enumerate(data.columns,1):ws.column_dimensions[get_column_letter(i)].width=min(45,max(16,len(str(col))+2))
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value,str):cell.data_type='s' # IDs as text, prevent Excel formula injection
    return stream.getvalue()


if '--self-test' in sys.argv:
    import ast
    rng=np.random.default_rng(42);rows=[]
    for i in range(107):
        x=int(rng.integers(1,60));y=int(rng.integers(1,16))
        typ='Multi OLs Order' if i<43 else 'Single OL Order'
        rows.append(dict(ordno=f'{i:08d}',eorderid=f'EXT{i}',deldate='2026-11-03',regdate='2026-11-02',ordersource='JD',ord_flat_type='Normal Order',ord_ols_type=typ,ord_normal_ols_type=typ,pcs=2,start_aisle=x,end_aisle=x+2,start_rack_no=y,end_rack_no=y+1,aisle_qty=3,rack_no_qty=2,module_range='M6'))
    df=pd.DataFrame(rows)
    for policy in ['hold','partial']:
        r=batch_orders(df,tail=policy,seconds=1,starts=2)
        d,s,h,b,stats=r
        assert len(d)+len(h)+len(b)==107
        assert (s.order_count<=s.capacity).all()
        if policy=='hold':assert (s.order_count==s.capacity).all()
        assert stats['optimized_all_groups_including_held']<=stats['baseline_all_groups']+1e-8
        from openpyxl import load_workbook
        workbook=load_workbook(BytesIO(excel_export(r,{},[])))
        assert len(workbook.sheetnames)==6
        assert workbook['订单明细']['A2'].data_type=='s'
        print(policy,'PASS',len(d),'batched',len(h),'held',len(s),'batches')
    bad=df.copy();bad.loc[0,'start_aisle']=np.nan;bad.loc[1,'ordno']=bad.loc[2,'ordno']
    assert len(batch_orders(bad,seconds=1,starts=1)[3])==3
    assert len(batch_orders(df.iloc[:0])[0])==0
    print('异常、空输入、Excel文本ID测试 PASS；不连接真实 Oracle。')
    sys.exit()


# 写入仅允许固定表；不执行任意SQL或DDL。默认凭据按用户要求内置，支持网页修改/环境变量覆盖。
WRITE_DSN='dscn085-lx2310.ikea.com:1521/acd085db.ikea.com'
WRITE_OWNER='SHABO1'
WRITE_TABLE='ORDER_BATCH_DATA'
DETAIL_COLUMNS=REQUIRED+['batch_id','batch_order_count','batch_capacity','batch_status','batch_start_aisle','batch_end_aisle','batch_start_rack_no','batch_end_rack_no','batch_objective']
def _db_value(value,metadata,column):
    from decimal import Decimal,InvalidOperation,localcontext
    if pd.isna(value):
        if metadata[7]=='N':raise ValueError(f'{column} 不允许为空')
        return None
    dtype=metadata[1].upper()
    if dtype in ('VARCHAR2','NVARCHAR2','CHAR','NCHAR','CLOB','NCLOB'):
        if isinstance(value,(pd.Timestamp,datetime)):return value.isoformat(sep=' ')
        return str(value)
    if dtype in ('NUMBER','FLOAT','BINARY_FLOAT','BINARY_DOUBLE'):
        try:number=Decimal(str(value))
        except InvalidOperation:raise ValueError(f'{column} 不是有效数值：{value}')
        if not number.is_finite():raise ValueError(f'{column} 数值非有限')
        precision,scale=metadata[5],metadata[6]
        if dtype=='NUMBER' and scale is not None:
            with localcontext() as ctx:
                ctx.prec=max(80,len(number.as_tuple().digits)+abs(int(scale))+20)
                quantum=Decimal(1).scaleb(-int(scale))
                if number.quantize(quantum)!=number:raise ValueError(f'{column} 数值 {value} 超出 NUMBER 小数精度({precision},{scale})，拒绝静默舍入')
                if precision is not None and abs(number)>=Decimal(10)**(int(precision)-int(scale)):
                    raise ValueError(f'{column} 数值超出 NUMBER({precision},{scale})')
        return float(number) if dtype.startswith('BINARY_') else number
    if dtype=='DATE' or dtype.startswith('TIMESTAMP'):
        stamp=pd.Timestamp(value)
        if stamp.tzinfo is not None:raise ValueError(f'{column} 包含时区，需统一为仓库本地无时区时间')
        if dtype=='DATE' and stamp.microsecond:raise ValueError(f'{column} 包含毫秒但目标是 DATE，请使用 TIMESTAMP 或先统一时间精度')
        return stamp.to_pydatetime()
    raise ValueError(f'{column} 暂不支持目标类型 {dtype}')
def replace_order_batch_data(detail,password,thick=False,client=''):
    try:import oracledb
    except ImportError:raise RuntimeError('请先在侧栏安装 Oracle 驱动后重试写入。')
    if not password:raise ValueError('请在侧栏填写 SHABO1 写入密码（不会写入Excel）。')
    if thick and oracledb.is_thin_mode():oracledb.init_oracle_client(lib_dir=client or None)
    if not thick and not oracledb.is_thin_mode():raise ValueError('切回 Thin 模式需要关闭并重新启动工具。')
    if detail.empty:
        # 零行结果也按用户要求替换为空；仍需校验目标结构再执行DELETE。
        data=detail.reindex(columns=DETAIL_COLUMNS)
    else:
        missing=set(DETAIL_COLUMNS)-set(detail.columns)
        if missing:raise ValueError('订单明细缺少列：'+','.join(sorted(missing)))
        data=detail.copy()
    connection=oracledb.connect(user=WRITE_OWNER,password=password,dsn=WRITE_DSN)
    commit_started=False
    try:
        connection.autocommit=False;connection.call_timeout=300000
        with connection.cursor() as cursor:
            cursor.execute('SELECT temporary, duration FROM all_tables WHERE owner=:1 AND table_name=:2',[WRITE_OWNER,WRITE_TABLE])
            table=cursor.fetchone()
            if table is None:raise ValueError('目标表不存在或无权访问 SHABO1.ORDER_BATCH_DATA')
            if table[0]=='Y':raise ValueError('目标是 Oracle GLOBAL TEMPORARY TABLE，数据仅属于当前会话/事务，提交或断开后不能被其他工具持久读取。请让DBA创建普通结果中间表；本次未清空或写入。')
            cursor.execute('SELECT column_name,data_type,data_length,char_length,char_used,data_precision,data_scale,nullable,default_length FROM all_tab_columns WHERE owner=:1 AND table_name=:2 ORDER BY column_id',[WRITE_OWNER,WRITE_TABLE])
            columns=cursor.fetchall();lookup={m[0].lower():m for m in columns}
            missing=set(data.columns)-set(lookup)
            if missing:raise ValueError('目标表缺少订单明细字段：'+','.join(sorted(missing))+'；请先调整表结构，本次未清空。')
            for name,m in lookup.items():
                if name not in data.columns and m[7]=='N' and not m[8]:raise ValueError('目标表额外必填列 '+name+' 没有默认值，本次未清空。')
            names=list(data.columns);metadata=[lookup[n] for n in names]
            binds=[]
            for rowno,row in enumerate(data.itertuples(index=False,name=None),1):
                try:binds.append(tuple(_db_value(v,m,n) for v,m,n in zip(row,metadata,names)))
                except Exception as e:raise ValueError(f'明细第{rowno}行校验失败：{e}') from e
            # 数据库列名只来自字典，并双引号转义，值使用绑定变量。
            sql_columns=','.join('"'+m[0].replace('"','""')+'"' for m in metadata)
            insert='INSERT INTO SHABO1.ORDER_BATCH_DATA ('+sql_columns+') VALUES ('+','.join(':'+str(i+1) for i in range(len(names)))+')'
            cursor.execute('LOCK TABLE SHABO1.ORDER_BATCH_DATA IN EXCLUSIVE MODE NOWAIT')
            cursor.execute('DELETE FROM SHABO1.ORDER_BATCH_DATA');deleted=cursor.rowcount
            if binds:
                sizes=[]
                for m in metadata:
                    t=m[1].upper()
                    if t in ('CLOB','NCLOB'):sizes.append(oracledb.DB_TYPE_NCLOB if t=='NCLOB' else oracledb.DB_TYPE_CLOB)
                    elif t in ('NVARCHAR2','NCHAR'):sizes.append(oracledb.DB_TYPE_NVARCHAR)
                    elif t in ('VARCHAR2','CHAR'):sizes.append(max(int(m[2] or 1),int(m[3] or 1)))
                    elif t=='DATE':sizes.append(oracledb.DB_TYPE_DATE)
                    elif t.startswith('TIMESTAMP'):sizes.append(oracledb.DB_TYPE_TIMESTAMP)
                    elif t=='BINARY_FLOAT':sizes.append(oracledb.DB_TYPE_BINARY_FLOAT)
                    elif t=='BINARY_DOUBLE':sizes.append(oracledb.DB_TYPE_BINARY_DOUBLE)
                    else:sizes.append(oracledb.DB_TYPE_NUMBER)
                cursor.setinputsizes(*sizes)
                for offset in range(0,len(binds),1000):cursor.executemany(insert,binds[offset:offset+1000],batcherrors=False)
            cursor.execute('SELECT COUNT(*) FROM SHABO1.ORDER_BATCH_DATA');written=cursor.fetchone()[0]
            if written!=len(data):raise RuntimeError(f'写入行数校验失败：期望{len(data)}，实际{written}')
            commit_started=True;connection.commit()
            return {'state':'success','deleted':deleted,'written':written,'at':datetime.now().isoformat(timespec='seconds')}
    except Exception as e:
        try:connection.rollback()
        except Exception:pass
        if commit_started:raise RuntimeError('提交时连接发生异常，数据库提交结果不确定。请先核对目标表再重试。原始错误：'+str(e)) from e
        raise RuntimeError('数据库替换失败：未提交，并已尝试回滚；请检查表结构、权限、锁或网络。'+str(e)) from e
    finally:connection.close()

import streamlit as st
import pandas as pd
import json,hashlib
from io import BytesIO
SQL = "/*Target Server: dscn085-lx2310.ikea.com:1521/acd085db.ikea.com\nusername: `SHABO1`\npassword: [由网页输入，不嵌入脚本]\n*/\nWITH rack_aisle_mapping AS\n( -- Pre-calculate aisle AND rack mapping for storage units, deduplicating by shortl6 2\n\tSELECT  shortl62\n\t       ,aisle\n\t       ,rack_no\n\tFROM\n\t(\n\t\tSELECT  shortl62\n\t\t       ,CASE WHEN rack = '612' THEN 1\n\t\t             WHEN rack BETWEEN '601' AND '610' THEN CASE\n\t\t             WHEN horcoor BETWEEN 66 AND 70 THEN 1\n\t\t             WHEN horcoor BETWEEN 56 AND 65 THEN 2\n\t\t             WHEN horcoor BETWEEN 48 AND 55 THEN 3\n\t\t             WHEN horcoor BETWEEN 40 AND 47 THEN 4\n\t\t             WHEN horcoor BETWEEN 30 AND 39 THEN 5\n\t\t             WHEN horcoor BETWEEN 20 AND 29 THEN 6\n\t\t             WHEN horcoor BETWEEN 12 AND 19 THEN 7\n\t\t             WHEN horcoor BETWEEN 4 AND 11 THEN 8\n\t\t             WHEN horcoor BETWEEN 0 AND 3 THEN 9  ELSE null END\n\t\t             WHEN rack IN ('614','613') THEN 9\n\t\t             WHEN rack BETWEEN '501' AND '516' THEN CASE\n\t\t             WHEN horcoor BETWEEN 0 AND 36 THEN 9\n\t\t             WHEN horcoor BETWEEN 37 AND 70 THEN 10  ELSE null END\n\t\t             WHEN rack BETWEEN '408' AND '411' THEN CASE\n\t\t             WHEN horcoor BETWEEN 0 AND 36 THEN 9\n\t\t             WHEN horcoor BETWEEN 37 AND 70 THEN 10  ELSE null END  ELSE NULL END AS aisle\n\t\t       ,CASE WHEN rack IN ('609','610') or (rack = '613' AND horcoor BETWEEN 324 AND 369 ) THEN 1\n\t\t             WHEN rack IN ('608','607') or (rack = '613' AND horcoor BETWEEN 228 AND 323 ) or (rack = '612' AND horcoor BETWEEN 359 AND 448 ) THEN 2\n\t\t             WHEN rack IN ('606','605') or (rack = '613' AND horcoor BETWEEN 135 AND 227 ) or (rack = '612' AND horcoor BETWEEN 221 AND 358 ) THEN 3\n\t\t             WHEN rack IN ('604','603') or (rack = '613' AND horcoor BETWEEN 046 AND 134 ) or (rack = '612' AND horcoor BETWEEN 064 AND 220 ) THEN 4\n\t\t             WHEN rack IN ('602','601','614') or (rack = '613' AND horcoor BETWEEN 001 AND 045 ) or (rack = '612' AND horcoor BETWEEN 001 AND 063 ) THEN 5\n\t\t             WHEN rack IN ('516','515') THEN 6\n\t\t             WHEN rack IN ('514','513') THEN 7\n\t\t             WHEN rack IN ('512','511') THEN 8\n\t\t             WHEN rack IN ('510','509') THEN 9\n\t\t             WHEN rack IN ('508','507') THEN 10\n\t\t             WHEN rack IN ('506','505') THEN 11\n\t\t             WHEN rack IN ('504','503') THEN 12\n\t\t             WHEN rack IN ('502','501') THEN 13\n\t\t             WHEN rack IN ('411','410') THEN 14\n\t\t             WHEN rack IN ('409','408') THEN 15\n\t\t             WHEN rack IN ('407','406') THEN 16\n\t\t             WHEN rack IN ('405','404') THEN 17\n\t\t             WHEN rack IN ('403','402') THEN 18  ELSE null END                    AS rack_no\n\t\t       ,ROW_NUMBER() OVER(PARTITION BY shortl62 ORDER BY  ecarrno)                AS rn\n\t\tFROM ast085.G08T1\n\t\tWHERE carrstat = 6\n\t\tAND carrtype <> 6\n\t\tAND mha IN ('24PA', '25PA', '26PA', '24PF', '26PF') \n\t)\n\tWHERE rn = 1 \n), order_base AS\n( -- Consolidate order header AND line details, calculating order-level metrics USING window function s\n\tSELECT  a.ordno\n\t       ,a.eorderid\n\t       ,a.deldate\n\t       ,a.regdate\n\t       ,b.shortl62\n\t       ,b.reqquant\n\t       ,b.mha\n\t       ,CASE WHEN c.idvalue LIKE '%549%' THEN 'DTC'\n\t             WHEN c.idvalue LIKE '%618%' THEN 'TMALL'\n\t             WHEN c.idvalue LIKE '%1228%' THEN 'JD'\n\t             WHEN c.idvalue LIKE '%1365%' THEN 'DY'  ELSE 'STO' END                                              AS ordersource -- Window functions to determine order types\n\t       ,COUNT(*) OVER(PARTITION BY a.ordno)                                                                      AS total_lines\n\t       ,SUM(CASE WHEN b.mha IN ('26PF','24PF') THEN 1 ELSE 0 END) OVER(PARTITION BY a.ordno)                     AS flatpack_lines\n\t       ,COUNT(DISTINCT b.shortl62) OVER(PARTITION BY a.ordno)                                                    AS total_ols\n\t       ,COUNT(DISTINCT CASE WHEN b.mha IN ('26PA','25PA','24PA') THEN b.shortl62 END) OVER(PARTITION BY a.ordno) AS normal_ols\n\tFROM ast085.O04T1 a\n\tJOIN ast085.O08T1 b\n\tON a.shorto04 = b.shorto04\n\tJOIN ast085.ASTRO_VIEW_TBL_OEPARTY c\n\tON a.shorto04 = c.sysshort\n\tWHERE a.ordstat = 1\n\tAND a.ordtype = 12\n\tAND a.deladr LIKE '%1314%'\n\tAND c.roletype = '508' /* -- Optional filters\n\tFROM original SQL: -- AND trunc(a.deldate) + @('D-1 1', #NUM[1]'0') = TRUNC(SYSDATE+8/24) + @('D+1 1', #NUM[1]'0')\n\n\t-- AND a.regdate BETWEEN @('drop_from_datetime', #DATETIME) AND @('drop_to_datetime', #DATETIME)\n\t-- AND a.eorderid IN ()\n\t-- AND (c.idvalue LIKE '%618%' or c.idvalue LIKE '%1228%' or c.idvalue LIKE '%1365%')\n */\n)\nSELECT  ordno\n       ,eorderid\n       ,deldate\n       ,regdate\n       ,ordersource\n-- Classify Order Types\n       ,CASE WHEN flatpack_lines = 0 THEN 'Normal Order'\n             WHEN flatpack_lines = total_lines THEN 'Pure Flatpack Order'  ELSE 'Mixed Order' END AS ord_flat_type\n       ,CASE WHEN total_ols = 1 THEN 'Single OL Order'  ELSE 'Multi OLs Order' END                AS ord_ols_type\n       ,CASE WHEN normal_ols = 1 THEN 'Single OL Order'  ELSE 'Multi OLs Order' END               AS ord_normal_ols_type\n-- Aggregated metrics for normal lines\n       ,SUM(reqquant)                                                                             AS pcs\n       ,MIN(aisle)                                                                                AS start_aisle\n       ,MAX(aisle)                                                                                AS end_aisle\n       ,MAX(aisle) - MIN(aisle) + 1                                                               AS aisle_qty\n       ,MIN(rack_no)                                                                              AS start_rack_no\n       ,MAX(rack_no)                                                                              AS end_rack_no\n       ,MAX(rack_no) - MIN(rack_no) + 1                                                           AS rack_no_qty\n-- Simplified module range logic\n       ,CASE WHEN MAX(rack_no) <= 5 THEN 'M6'\n             WHEN MIN(rack_no) > 13 THEN 'M4'\n             WHEN MIN(rack_no) >= 6 AND MAX(rack_no) <= 13 THEN 'M5'\n             WHEN MIN(rack_no) <= 5 AND MAX(rack_no) <= 13 THEN 'M5~M6'\n             WHEN MIN(rack_no) <= 5 AND MAX(rack_no) > 13 THEN 'M4_M6'\n             WHEN MIN(rack_no) >= 6 AND MAX(rack_no) > 13 THEN 'M4_M5'  ELSE NULL END             AS module_range\nFROM order_base a\nLEFT JOIN rack_aisle_mapping b\nON a.shortl62 = b.shortl62\nWHERE a.mha IN ('26PA', '25PA', '24PA')\nGROUP BY  ordno\n         ,eorderid\n         ,deldate\n         ,regdate\n         ,ordersource\n         ,flatpack_lines\n         ,total_lines\n         ,total_ols\n         ,normal_ols"
def oracle_query(dsn,user,password,thick,client):
    try:
        import oracledb
    except ImportError:
        raise RuntimeError('Oracle 驱动尚未安装，请点击侧栏安装按钮，然后重新查询。')
    if thick and oracledb.is_thin_mode():oracledb.init_oracle_client(lib_dir=client or None)
    if not thick and not oracledb.is_thin_mode():raise ValueError('切回 Thin 模式需关闭并重新启动工具')
    # 查询仍仅执行嵌入SQL；写入由固定目标表函数单独处理。
    with oracledb.connect(user=user,password=password,dsn=dsn) as connection:
        connection.call_timeout=300000
        with connection.cursor() as cursor:
            cursor.arraysize=2000;cursor.execute(SQL.strip().rstrip(';'))
            columns=[d[0].lower() for d in cursor.description];rows=[]
            while True:
                chunk=cursor.fetchmany(2000)
                if not chunk:break
                rows.extend(chunk)
            return normalize(pd.DataFrame(rows,columns=columns))
st.set_page_config(page_title='空间优化组单',layout='wide')
st.markdown('<style>.stApp{background:#f4f7fb}h1,h2,h3{color:#0058a3}.stButton>button{border-radius:10px}</style>',unsafe_allow_html=True)
st.title('📦 空间优化 · 拣货组单工具')
st.caption('Multi 固定 8 单 / Single 固定 16 单；仅拣非 FlatPack 部分；结果保留 Excel 导出，并自动替换写入 SHABO1.ORDER_BATCH_DATA。')
with st.expander('重要：SQL 数据口径与距离代理',expanded=False):
    st.warning('附件 SQL 最终仅保留 24PA/25PA/26PA，因此纯 FlatPack 订单不返回；Mixed Order 仅优化普通货物部分。横通道编号含 59→101→201 等跳号，不一定是连续物理坐标，不能把本工具范围指标当成实际米数。默认保持原 SQL 完整不修改。')
    st.write('SQL 对同一 shortl62 按 ecarrno 选一个库存位置，并不是实际任务分配位置；渠道关联若一单存在多条 roletype=508 记录，可能重复累计行和件数；部分货架 aisle 没映射，聚合 MIN/MAX 会忽略空值。上线前应由 WMS/DBA 核验实际货位与完整映射。')
    st.code(SQL,language='sql')
with st.sidebar:
    st.header('1 · 获取订单')
    source=st.radio('来源',['Oracle 查询','上传 Excel / CSV'])
    if importlib.util.find_spec('oracledb') is None:
        st.info('首次连接 Oracle 需安装数据库驱动；上传文件不需要。')
        if st.button('安装 Oracle 驱动'):
            try:
                with st.spinner('安装数据库驱动…'):
                    exe=Path(sys.executable)
                    if os.name=='nt' and exe.name.lower()=='pythonw.exe':exe=exe.with_name('python.exe')
                    cmd=[str(exe),'-m','pip','install','--disable-pip-version-check','oracledb>=2.5,<4']
                    proc=subprocess.run(cmd,capture_output=True,text=True,encoding='utf-8',errors='replace')
                    if proc.returncode:
                        proc=subprocess.run(cmd[:4]+['--user']+cmd[4:],capture_output=True,text=True,encoding='utf-8',errors='replace')
                    if proc.returncode:raise RuntimeError(proc.stderr[-1800:] or proc.stdout[-1800:])
                    importlib.invalidate_caches()
                st.success('安装完成，请填写连接信息并执行查询。')
            except Exception as e:st.error('驱动安装失败：'+str(e))
    if source=='Oracle 查询':
        with st.form('connection'):
            dsn=st.text_input('DSN',value=os.environ.get('WMS_ORACLE_DSN','dscn085-lx2310.ikea.com:1521/acd085db.ikea.com'))
            user=st.text_input('用户名',value=os.environ.get('WMS_ORACLE_USER') or 'SHABO1')
            password=st.text_input('密码',type='password',value=os.environ.get('WMS_ORACLE_PASSWORD') or 'REDACTED')
            thick=st.checkbox('使用 Thick 模式（需 Oracle Client）');client=st.text_input('Oracle Client 目录（可选）')
            query=st.form_submit_button('连接并执行附件 SQL')
        if query:
            try:
                with st.spinner('执行只读查询…'):st.session_state.raw=oracle_query(dsn,user,password,thick,client)
                st.session_state.pop('result',None);st.success('查询完成')
            except Exception as e:st.error('查询失败（检查权限、VPN、版本和客户端）: '+str(e))
    else:
        upload=st.file_uploader('SQL 查询结果',type=['csv','xlsx'])
        if upload:
            digest=hashlib.sha256(upload.getvalue()).hexdigest()
            if digest!=st.session_state.get('upload_digest'):
                try:
                    data=pd.read_csv(BytesIO(upload.getvalue()),dtype=str) if upload.name.lower().endswith('.csv') else pd.read_excel(BytesIO(upload.getvalue()),dtype=str)
                    st.session_state.raw=normalize(data);st.session_state.upload_digest=digest;st.session_state.pop('result',None)
                except Exception as e:st.error(str(e))
with st.sidebar:
    st.divider();st.header('数据库结果写入')
    auto_write=st.checkbox('开始组单后自动替换结果表',value=True,key='auto_write')
    st.caption('固定目标：SHABO1.ORDER_BATCH_DATA；账号：SHABO1。已预填默认密码，可修改；脚本含明文凭据，请勿外传。')
    write_password=st.text_input('SHABO1 写入密码',type='password',value=os.environ.get('WMS_BATCH_WRITE_PASSWORD') or 'REDACTED',key='write_password')
    write_thick=st.checkbox('写入使用 Thick 模式',value=bool(locals().get('thick',False)),key='write_thick')
    write_client=st.text_input('写入 Oracle Client 目录（可选）',value=locals().get('client',''),key='write_client')
    st.warning('每次点击开始组单会覆盖整张目标表；零行订单明细也会清空。多用户操作最后一次成功写入为准。')
    st.caption('“临时表”须是普通中间结果表。真正的 Oracle GLOBAL TEMPORARY TABLE 会被拒绝，以免误报数据已持久保存。')
if 'raw' not in st.session_state:
    st.info('先连接 Oracle 执行查询，或上传 SQL 导出的数据。数据库凭据不写入配置和导出文件。');st.stop()
raw=st.session_state.raw
st.success(f'已获取 {len(raw):,} 行；筛选在本次查询快照上执行。')
st.header('2 · 框定组单范围')
filtered=raw.copy();settings={}
cols=st.columns(3)
for i,c in enumerate(['ordersource','ord_flat_type','ord_normal_ols_type','module_range']):
    options=sorted(raw[c].dropna().astype(str).unique().tolist())
    selected=cols[i%3].multiselect(c,options,default=options,key='filter_'+c)
    include_null=cols[i%3].checkbox(c+' 包含空值',value=True,key='null_'+c)
    filtered=filtered[filtered[c].isin(selected)|(filtered[c].isna()&include_null)]
    settings[c]={'selected':selected,'include_null':include_null}
for col in ['deldate','regdate']:
    with st.expander(col+' 日期/时间筛选'):
        enable_col,mode_col=st.columns([1,2])
        enabled=enable_col.checkbox('启用 '+col)
        date_mode=mode_col.radio('筛选方式',['包含','排除'],horizontal=True,key=col+'_filter_mode',label_visibility='collapsed')
        settings[col+'_filter_mode']=date_mode
        if enabled:
            good=raw[col].dropna()
            if good.empty:
                st.warning('此字段没有有效日期')
                if date_mode=='包含':filtered=filtered.iloc[0:0]
            else:
                c1,c2=st.columns(2)
                begin=c1.date_input('开始日期',value=good.min().date(),key=col+'begin')
                bt=c1.time_input('开始时间',value=__import__('datetime').time(0,0),key=col+'bt')
                end=c2.date_input('结束日期',value=good.max().date(),key=col+'end')
                et=c2.time_input('结束时间',value=__import__('datetime').time(23,59,59),key=col+'et')
                lo=pd.Timestamp.combine(begin,bt);hi=pd.Timestamp.combine(end,et)
                if lo>hi:st.error('开始必须早于结束');filtered=filtered.iloc[0:0]
                else:
                    date_mask=filtered[col].between(lo,hi,inclusive='both').fillna(False)
                    filtered=filtered[date_mask if date_mode=='包含' else ~date_mask]
                settings[col]=[str(lo),str(hi)]
id_col,id_mode_col=st.columns([2,1])
idfield=id_col.selectbox('特定订单匹配字段',['eorderid','ordno'])
id_mode=id_mode_col.radio('订单匹配方式',['包含','排除'],horizontal=True,key='id_filter_mode')
text=st.text_area(('仅组这些订单' if id_mode=='包含' else '排除这些订单')+'（留空=不限制；支持换行/逗号/空格，严格精确匹配）',key='specific_order_text')
idfile=st.file_uploader('或上传订单清单 TXT / CSV / Excel（CSV/Excel 须有所选字段列）',type=['txt','csv','xlsx'],key='ids_upload')
requested=parse_ids(text)
if idfile:
    try:
        if idfile.name.lower().endswith('.txt'):requested+=parse_ids(idfile.getvalue().decode('utf-8-sig'))
        else:
            iddf=pd.read_csv(BytesIO(idfile.getvalue()),dtype=str) if idfile.name.lower().endswith('.csv') else pd.read_excel(BytesIO(idfile.getvalue()),dtype=str)
            iddf.columns=[str(c).strip().lower() for c in iddf.columns]
            if idfield not in iddf:raise ValueError('清单缺少列 '+idfield)
            requested+=iddf[idfield].dropna().str.strip().tolist()
    except Exception as e:st.error(str(e));st.stop()
requested=list(dict.fromkeys(requested));missing=[]
if requested:
    missing=sorted(set(requested)-set(filtered[idfield].dropna()))
    id_mask=filtered[idfield].isin(requested)
    before=len(filtered)
    filtered=filtered[id_mask if id_mode=='包含' else ~id_mask]
    if id_mode=='包含':
        st.info(f'指定 {len(requested)} 个 ID；当前筛选范围中未匹配 {len(missing)} 个。其他订单不会参与本次组单。')
    else:
        st.info(f'指定排除 {len(requested)} 个 ID；已从当前范围移除 {before-len(filtered)} 行；未匹配 {len(missing)} 个 ID。')
settings.update({'id_field':idfield,'requested_ids':requested,'id_filter_mode':id_mode})
st.write(f'当前范围：**{len(filtered):,} 行**');st.dataframe(filtered,use_container_width=True)
st.header('3 · 优化与尾单规则')
a,b,c=st.columns(3)
objective=a.selectbox('优化目标',['perimeter','area'],format_func=lambda x:'总加权周长（范围代理）' if x=='perimeter' else '总加权面积（范围代理）')
wx=b.number_input('横通道单位权重',min_value=0.01,value=1.0);wy=c.number_input('纵通道单位权重',min_value=0.01,value=1.0)
tail=st.radio('尾单处理',['hold','partial'],format_func=lambda x:'严格整批：不足 8/16 单留待下轮（默认）' if x=='hold' else '允许最后不足整批（不超容量，须业务允许）')
separate=st.multiselect('额外禁止混批字段（默认仅按非FlatPack行类型拆池）',['ordersource','ord_flat_type','deldate','regdate','module_range'])
st.caption('选择日期字段禁止混批时使用完整时间值；会显著增加尾单。容量不可修改、Single/Multi 不混批。')
seconds=st.slider('局部优化时间预算（秒；初始化可能超时，不会截断订单）',5,120,20)
starts=st.select_slider('初始化方案数',options=[1,2,4],value=4)
settings.update({'objective':objective,'wx':wx,'wy':wy,'tail':tail,'separate':separate,'seconds':seconds,'starts':starts})
fingerprint=hashlib.sha256((filtered.to_json(date_format='iso')+json.dumps(settings,ensure_ascii=False,sort_keys=True)).encode()).hexdigest()
if st.button('开始组单',type='primary',disabled=filtered.empty):
    try:
        with st.spinner('增量范围组单、多起点与批次间交换优化…'):
            result=batch_orders(filtered,objective,wx,wy,tail,separate,seconds,starts)
            export=excel_export(result,settings,missing)
        st.session_state.result=(fingerprint,result,export)
        st.session_state.write_status={'state':'disabled'}
        if auto_write:
            try:
                with st.spinner('替换写入 Oracle 结果表（事务清空后批量写入）…'):
                    st.session_state.write_status=replace_order_batch_data(result[0],write_password,write_thick,write_client)
            except Exception as e:
                st.session_state.write_status={'state':'failed','message':str(e)}
    except Exception as e:st.error('组单失败: '+str(e))
if 'result' in st.session_state:
    old,result,export=st.session_state.result
    if old!=fingerprint:st.warning('筛选或参数已变化，请重新组单。为避免误用，旧下载已隐藏。')
    else:
        detail,summary,held,bad,stats=result
        st.header('4 · 结果')
        status=st.session_state.get('write_status',{'state':'disabled'})
        if status['state']=='success':
            st.success(f"Oracle 写入成功：清除 {status['deleted']} 行，写入 {status['written']} 行。时间：{status['at']}。目标：SHABO1.ORDER_BATCH_DATA")
        elif status['state']=='failed':
            st.error('组单及 Excel 已生成，但数据库写入失败：'+status['message'])
        else:st.info('本次未自动写入数据库；网页结果及 Excel 可正常使用。')
        if status['state']!='success' and st.button('将当前订单明细重试写入数据库',key='retry_write'):
            try:
                with st.spinner('重试替换写入…'):
                    st.session_state.write_status=replace_order_batch_data(detail,write_password,write_thick,write_client)
                st.rerun()
            except Exception as e:
                st.session_state.write_status={'state':'failed','message':str(e)}
                st.error('写入失败：'+str(e))
        cards=st.columns(4)
        for col,label,value in zip(cards,['已组订单','批次数','待组尾单','异常订单'],[len(detail),len(summary),len(held),len(bad)]):col.metric(label,value)
        st.info(f'含尾组的范围指标相对内部订单号排序基线下降 {stats["improvement_pct"]:.2f}%；这是启发式结果，不保证全局最优，也不是实际行走距离。')
        for name,data in [('批次汇总',summary),('订单明细',detail),('待组尾单',held),('异常订单',bad),('未匹配ID',pd.DataFrame({'ID':missing}))]:
            with st.expander(name):st.dataframe(data,use_container_width=True)
        st.download_button('下载组单结果 Excel',export,file_name='picking_batches_'+stats['run_id']+'.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
