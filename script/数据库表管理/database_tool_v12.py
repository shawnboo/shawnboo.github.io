# -*- coding: utf-8 -*-
# Python 3.10+；首次启动需要联网安装依赖。仅供本机使用。
# v12：仅增加候选列表Excel模板下载/上传，输入框仍是原候选数据源，其余逻辑保持不变。
# 保留v8数据库类型选择和三个模块，其余业务逻辑不变。
# MySQL采用InnoDB事务、主键/非空唯一键定位，Procedure+Event Scheduler；不宣称支持MariaDB/PostgreSQL/SQL Server。
# 新功能只生成通用格式：业务 SQL、对象名称、时区与调度计划由用户填写。
# Procedure 仅创建/编译；Job 默认停用；不自动运行过程，不依赖任何附件实例。
# 多列组合精确筛选（行内 AND、行间 OR），支持筛选条件模板下载/上传。
# 用户名默认空白；Schema 默认使用数据库返回的 CURRENT_SCHEMA。
# 板块一=更新/新增/删除；板块二=上传样本建表（可选导入）。
# 更新/删除按 ROWID 定位，提交前比较支持字段并锁行；DML 整批提交。
# Oracle DDL 隐式提交，建表不能回滚；导入失败保留已创建表。
# 文件中的空白：更新=跳过，新增=使用默认值，建表样本导入=NULL。
# <NULL>=明确NULL；<TEXT>前缀=字面文字。请先用测试库验证并备份。
# 支持 xlsx/csv；旧式 .xls、LOB/RAW/对象/带时区字段更新不支持。
import os, sys

def launch():
    import importlib.util, subprocess, socket, threading, time, webbrowser
    deps = {'streamlit':'streamlit>=1.40,<2','oracledb':'oracledb>=3.4,<4','pandas':'pandas>=2.2,<3','openpyxl':'openpyxl>=3.1,<4','jinja2':'jinja2>=3.1,<4','pymysql':'PyMySQL[rsa]>=1.1,<2'}
    if sys.version_info < (3,10): raise RuntimeError('需要 Python 3.10 或以上')
    from importlib.metadata import version
    minimum={'streamlit':(1,40),'oracledb':(3,4),'pandas':(2,2),'openpyxl':(3,1),'jinja2':(3,1),'pymysql':(1,1)}
    missing=[]
    for k,v in deps.items():
        if importlib.util.find_spec(k) is None: missing.append(v)
        else:
            try: installed=tuple(int(x) for x in version(k).split('.')[:2])
            except Exception: installed=(0,0)
            if installed<minimum[k]: missing.append(v)
    if importlib.util.find_spec('cryptography') is None and deps['pymysql'] not in missing: missing.append(deps['pymysql'])
    if missing:
        print('需要安装：', ', '.join(missing))
        if input('允许安装？[y/N] ').strip().lower() != 'y': return
        subprocess.check_call([sys.executable,'-m','pip','install',*missing])
    with socket.socket() as s:
        s.bind(('127.0.0.1',0)); port=s.getsockname()[1]
    env=os.environ.copy(); env['ORACLE_UPDATE_APP']='1'
    p=subprocess.Popen([sys.executable,'-m','streamlit','run',os.path.abspath(__file__),
        '--server.address=127.0.0.1',f'--server.port={port}','--server.headless=true',
        '--browser.gatherUsageStats=false','--server.maxUploadSize=20'],env=env)
    url=f'http://127.0.0.1:{port}'
    def browser():
        for _ in range(120):
            if p.poll() is not None: return
            try:
                with socket.create_connection(('127.0.0.1',port),timeout=.5):
                    webbrowser.open(url); return
            except OSError: time.sleep(.5)
    threading.Thread(target=browser,daemon=True).start()
    print(url,'\n关闭此窗口或按 Ctrl+C 停止工具。')
    try: p.wait()
    except KeyboardInterrupt: p.terminate(); p.wait()


# 模拟生成引擎只本地运算；写入仅由预览确认后的独立事务回调执行。
def _sim_nullable(meta):
    return str(meta.get('nullable','')).upper() in {'Y','YES','TRUE'}

def _sim_category(database,meta):
    import re
    t=str(meta['type']).upper()
    if t.startswith('TIMESTAMP') and 'TIME ZONE' not in t:return 'date'
    if t in {'DATE','DATETIME'}:return 'date'
    if t=='TIME':return 'time'
    if t in {'NUMBER','FLOAT','BINARY_FLOAT','BINARY_DOUBLE','TINYINT','SMALLINT','MEDIUMINT','INT','INTEGER','BIGINT','DECIMAL','NUMERIC','DOUBLE','REAL','YEAR'}:return 'number'
    return 'text'

def _sim_enum(meta):
    import re
    text=str(meta.get('column_type',''))
    if not text.lower().startswith(('enum(','set(')):return []
    values=[]
    for match in re.finditer(r"'((?:\\.|''|[^'])*)'",text):
        value=match.group(1).replace("''", "'")
        escapes={'0':'\x00','b':'\b','n':'\n','r':'\r','t':'\t','Z':'\x1a'}
        value=re.sub(r'\\(.)',lambda m:escapes.get(m.group(1),m.group(1)),value)
        values.append(value)
    return values

def _sim_precision(database,meta):
    import re
    t=str(meta['type']).upper()
    if t=='DATE':return 0
    if meta.get('fsp') is not None:return min(6,max(0,int(meta['fsp'])))
    match=re.search(r'TIMESTAMP\((\d+)\)',t)
    return min(6,int(match.group(1))) if match else 6

def _sim_normalize(value,database,meta):
    import unicodedata
    if isinstance(value,str):
        if str(meta['type']).upper()=='CHAR' or database=='MySQL':value=value.rstrip(' ')
        if database=='MySQL':value=''.join(c for c in unicodedata.normalize('NFKD',value.casefold()) if not unicodedata.combining(c))
    return value

def _sim_encode(value,database):
    import datetime,decimal
    if value is None:return '<NULL>'
    if isinstance(value,str):
        if value=='':return '<EMPTY>' if database=='MySQL' else '<NULL>'
        if value in {'<NULL>','<EMPTY>'} or value.startswith('<TEXT>'):return '<TEXT>'+value
        return value
    if isinstance(value,datetime.datetime):return value.isoformat(sep=' ',timespec='microseconds')
    if isinstance(value,datetime.date):return value.isoformat()
    if isinstance(value,datetime.timedelta):
        duration=abs(value);h,rest=divmod(duration.days*86400+duration.seconds,3600);m,s=divmod(rest,60)
        return ('-' if value.total_seconds()<0 else '')+f'{h:02d}:{m:02d}:{s:02d}'+(f'.{duration.microseconds:06d}' if duration.microseconds else '')
    if isinstance(value,decimal.Decimal):return format(value,'f')
    return str(value)


def _sim_step_sampler(spec,rng,quantum=None):
    import decimal,re
    D=decimal.Decimal
    def number(v,label):
        try:n=D(str(v).strip())
        except Exception as e:raise ValueError(label+'不是有效数值') from e
        if not n.is_finite():raise ValueError(label+'不能是NaN/Infinity')
        return n
    def check(v):
        if quantum is not None and v%D(str(quantum))!=0:raise ValueError('步长 '+str(v)+' 超出字段可表示精度（单位 '+str(quantum)+'）')
        return v
    mode=spec.get('step_mode','fixed')
    if mode=='fixed':
        v=check(number(spec.get('step','1'),'固定步长/偏移'));return lambda:v
    if mode!='random':raise ValueError('未知步长方式')
    source=spec.get('step_source','range')
    if source=='list':
        pool=[check(number(v,'随机步长列表')) for v in re.split(r'[,，;；\n]+',str(spec.get('step_values',''))) if v.strip()]
        if not pool:raise ValueError('随机步长列表不能为空，每行或逗号分隔一个数值')
        return lambda:rng.choice(pool)
    if source!='range':raise ValueError('未知随机步长来源')
    lower=number(spec.get('step_min','1'),'步长下限');upper=number(spec.get('step_max','10'),'步长上限')
    if lower>upper:raise ValueError('随机步长下限大于上限')
    places=int(spec.get('step_decimals',0))
    if not -84<=places<=127:raise ValueError('步长小数位须在-84到127之间')
    unit=D(1).scaleb(-places)
    if quantum is not None and unit<D(str(quantum)):raise ValueError('随机步长小数位超过字段精度，请减少小数位')
    lo=int((lower/unit).to_integral_value(rounding=decimal.ROUND_CEILING));hi=int((upper/unit).to_integral_value(rounding=decimal.ROUND_FLOOR))
    if lo>hi:raise ValueError('步长范围内没有满足精度的值')
    return lambda:check(D(rng.randrange(lo,hi+1))*unit)

def _sim_step_series(first,spec,count,rng,quantum=None):
    import decimal
    value=decimal.Decimal(str(first));draw=_sim_step_sampler(spec,rng,quantum);values=[value]
    for i in range(1,count):value+=draw();values.append(value)
    return values

def _sim_comparable(value,category):
    import datetime,decimal
    if category=='number':return decimal.Decimal(str(value))
    if category=='date' and isinstance(value,datetime.date) and not isinstance(value,datetime.datetime):return datetime.datetime.combine(value,datetime.time())
    return value

def _sim_add_offset(value,amount,unit,category):
    import datetime,decimal
    amount=decimal.Decimal(str(amount))
    if category=='text':
        if amount!=0:raise ValueError('文本关系只能比较/复制文本，不支持数值偏移')
        return value
    if category=='number':
        if unit!='value':raise ValueError('数值关系须使用数值单位')
        return decimal.Decimal(str(value))+amount
    if unit not in {'seconds','days'}:raise ValueError('时间关系请选择秒或天')
    micros=amount*(86400 if unit=='days' else 1)*1000000
    if micros!=int(micros):raise ValueError('时间偏移最多精确到微秒，不舍入')
    if category=='date':value=_sim_comparable(value,'date')
    return value+datetime.timedelta(microseconds=int(micros))

def _sim_prepare_relations(database,meta,settings,relations,rng):
    import decimal
    if len(relations)>50:raise ValueError('最多50条字段关系')
    md={m['name']:m for m in meta};active={c for c,cfg in settings.items() if cfg['mode']!='default'}
    checks=[];derived={}
    for i,raw in enumerate(relations,1):
        if not raw.get('enabled',True):continue
        r=dict(raw);r['label']='关系'+str(i)+'（'+str(r.get('left'))+' → '+str(r.get('right'))+'）'
        left,right=r.get('left'),r.get('right')
        if left not in active or right not in active or left not in md or right not in md:raise ValueError(r['label']+'必须引用实际生成的字段，不能引用省略/默认/自动字段')
        lc,rc=_sim_category(database,md[left]),_sim_category(database,md[right])
        if lc!=rc:raise ValueError(r['label']+'字段类型不兼容；只比较同类数值、日期、TIME或文本')
        r['category']=lc;r['mode']=r.get('mode','check');r['null_policy']=r.get('null_policy','skip')
        if r['null_policy'] not in {'skip','error'}:raise ValueError('未知NULL关系规则')
        r['unit']=r.get('unit','value' if lc in {'number','text'} else 'seconds')
        if r['unit'] not in ({'value'} if lc in {'number','text'} else {'seconds','days'}):raise ValueError(r['label']+'偏移单位与字段类型不兼容')
        if r['mode']=='check':
            r['op']='==' if r.get('op','<')=='=' else r.get('op','<')
            if r['op'] not in {'<','<=','>','>=','==','!='}:raise ValueError('未知关系运算符')
            if lc=='text' and r['op'] not in {'==','!='}:raise ValueError('文本仅支持相等/不等，不使用数据库排序规则推断大小')
            try:r['offset']=decimal.Decimal(str(r.get('offset','0')))
            except Exception as e:raise ValueError(r['label']+'偏移量不是有效数字') from e
            if not r['offset'].is_finite():raise ValueError('关系偏移不能为NaN/Infinity')
            if lc=='text' and r['offset']!=0:raise ValueError('文本比较不支持偏移')
            checks.append(r)
        elif r['mode']=='derive':
            if left==right:raise ValueError(r['label']+'派生右字段不能引用自身')
            if right in derived:raise ValueError(right+'不能被多条派生规则重复赋值')
            spec=dict(r.get('offset_spec',{'step_mode':'fixed','step':'0'}))
            if lc=='text' and (spec.get('step_mode','fixed')!='fixed' or decimal.Decimal(str(spec.get('step','0')))!=0):raise ValueError('文本派生仅支持复制，不支持随机偏移')
            if lc=='text':quantum=None
            elif lc=='number':
                scale=md[right].get('scale');quantum=decimal.Decimal(1).scaleb(-int(scale)) if scale is not None else None
                if str(md[right]['type']).upper() in {'INT','INTEGER','TINYINT','SMALLINT','MEDIUMINT','BIGINT','YEAR'}:quantum=decimal.Decimal(1)
            elif database=='MySQL' and str(md[right]['type']).upper()=='DATE':quantum=decimal.Decimal(1) if r['unit']=='days' else decimal.Decimal(86400)
            else:quantum=decimal.Decimal(1).scaleb(-_sim_precision(database,md[right])) if r['unit']=='seconds' else None
            r['draw_offset']=_sim_step_sampler(spec,rng,quantum);r['random_offset']=spec.get('step_mode','fixed')=='random';derived[right]=r
        else:raise ValueError('未知关系处理方式')
    ordered=[];visiting=set();done=set()
    def visit(column):
        if column in done:return
        if column in visiting:raise ValueError('派生关系形成循环；至少保留一个独立生成的来源字段')
        visiting.add(column);r=derived[column]
        if r['left'] in derived:visit(r['left'])
        visiting.remove(column);done.add(column);ordered.append(r)
    for column in derived:visit(column)
    # 仅对零偏移大小条件做明确的逻辑矛盾检测，不求解任意表达式。
    edges={};strict=[]
    for r in checks:
        if r['offset']!=0:continue
        a,b=r['left'],r['right'];op=r['op']
        if a==b and op in {'<','>','!='}:raise ValueError(r['label']+'同一字段不能严格小于/大于/不等于自身')
        if op in {'>','>='}:a,b=b,a
        if op in {'<','<=','>','>='}:
            edges.setdefault(a,set()).add(b)
            if op in {'<','>'}:strict.append((a,b))
    for a,b in strict:
        pending=[b];seen=set()
        while pending:
            node=pending.pop()
            if node==a:raise ValueError('字段严格大小关系形成矛盾循环，例如A<B且B<=A')
            if node not in seen:seen.add(node);pending.extend(edges.get(node,()))
    return checks,derived,ordered

def _sim_derived_value(database,value,meta,cfg,parse_value):
    import datetime,decimal,uuid
    category=_sim_category(database,meta)
    if category=='date' and isinstance(value,datetime.datetime):
        if value.microsecond%(10**(6-_sim_precision(database,meta))):raise ValueError('派生时间精度超过目标字段定义')
    encoded=_sim_encode(value,database);actual=parse_value(encoded,meta)
    if value is not None and category=='number' and decimal.Decimal(str(actual))!=decimal.Decimal(str(value)):raise ValueError('派生数值类型转换发生舍入，请调整偏移/字段类型')
    if actual is None:return actual
    mode=cfg['mode']
    if mode=='null':raise ValueError('右字段的全部NULL配置与非空派生值冲突')
    if mode=='fixed' and actual!=parse_value(str(cfg.get('value','')),meta):raise ValueError('派生值与该字段固定值配置冲突')
    if mode=='choices':
        pool=[parse_value(v,meta) for v in str(cfg.get('choices','')).splitlines() if v.strip()]
        if actual not in pool:raise ValueError('派生值不在字段候选列表内')
    if mode in {'number_random','number_sequence'}:
        lo,hi=decimal.Decimal(str(cfg['min'])),decimal.Decimal(str(cfg['max']));v=decimal.Decimal(str(actual))
        if not lo<=v<=hi:raise ValueError('派生数值超出该字段最小/最大范围')
        if mode=='number_random':
            unit=decimal.Decimal(1).scaleb(-int(cfg.get('decimals',0)))
            if v%unit:raise ValueError('派生值不满足该字段配置的小数位')
    if mode in {'date_random','date_sequence','time_random','time_sequence'}:
        lo=parse_value(str(cfg['min']),meta);hi=parse_value(str(cfg['max']),meta)
        if not lo<=actual<=hi:raise ValueError('派生时间超出该字段区间')
    if mode in {'text_random','text_sequence','uuid'}:
        prefix=str(cfg.get('prefix',''));suffix=str(cfg.get('suffix',''))
        if not actual.startswith(prefix) or (suffix and not actual.endswith(suffix)):raise ValueError('派生文本不满足前/后缀')
        core=actual[len(prefix):len(actual)-len(suffix) if suffix else None]
        if mode=='text_random' and (len(core)!=int(cfg.get('length',12)) or any(ch not in str(cfg.get('alphabet','ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789')) for ch in core)):raise ValueError('派生文本不满足长度/字符集')
        if mode=='uuid':
            if len(core)!=36:raise ValueError('派生UUID必须为36字符带连字符格式')
            try:uuid.UUID(core)
            except Exception as e:raise ValueError('派生文本不是有效UUID') from e
    return actual

def _sim_relation_row(database,base,settings,md,checks,derived,ordered,parse_value,retry,unique_checks,attempt_limit=2000):
    import decimal
    def roots(columns):
        result=set();random=False;seen=set()
        def collect(c):
            nonlocal random
            if c in seen:return
            seen.add(c)
            if c in derived:random=random or derived[c]['random_offset'];collect(derived[c]['left'])
            else:result.add(c)
        for c in columns:collect(c)
        return result,random
    message='字段关系无法满足';involved=set(base)
    for attempt in range(attempt_limit):
        row=dict(base);problem=None
        for r in ordered:
            left,right=r['left'],r['right']
            if row[left] is None and (r['null_policy']=='error' or not _sim_nullable(md[right])):raise ValueError(r['label']+'来源NULL不能用于当前派生配置；请调整空值规则/概率')
            try:
                source=row[left]
                if source is None:
                    if r['null_policy']=='error':raise ValueError('派生关系不允许NULL来源')
                    if not _sim_nullable(md[right]):raise ValueError('NULL来源同步到非空右字段，请调整来源空值概率')
                    value=None
                else:value=_sim_add_offset(source,r['draw_offset'](),r['unit'],r['category'])
                row[right]=_sim_derived_value(database,value,md[right],settings[right],parse_value)
            except Exception as e:problem=(r['label']+'：'+str(e),{left,right});break
        if problem is None:
            for r in checks:
                a,b=row[r['left']],row[r['right']]
                if a is None or b is None:
                    if r['null_policy']=='skip':continue
                    raise ValueError(r['label']+'出现NULL；请选择跳过或调整空值配置')
                a=_sim_comparable(a,r['category']);b=_sim_add_offset(b,r['offset'],r['unit'],r['category']);b=_sim_comparable(b,r['category'])
                op=r['op'];good=(a<b if op=='<' else a<=b if op=='<=' else a>b if op=='>' else a>=b if op=='>=' else a==b if op=='==' else a!=b)
                if not good:problem=(r['label']+'不满足 '+r['left']+' '+op+' ('+r['right']+' + 偏移)',{r['left'],r['right']});break
        keys=[]
        if problem is None:
            for group,columns,seen in unique_checks:
                key=tuple(_sim_normalize(row[c],database,md[c]) for c in columns)
                if all(v is None for v in key):keys.append(None);continue
                keys.append(key)
                if key in seen:problem=('无法满足本批唯一约束 '+group['name'],set(columns));break
        if problem is None:return row,keys
        message,involved=problem;columns,has_random_offset=roots(involved);changed=False
        for c in sorted(columns):
            if c in retry and base.get(c) is not None:base[c]=retry[c]();changed=True
        if not changed and not has_random_offset:raise ValueError(message+'；固定/序列值不可自动改写，请调整起点/范围，或使用派生关系')
    raise ValueError(message+'；在限定重采样次数内无解，请扩大范围、改用派生或减少唯一值需求')

def _sim_step_controls(st,key,label,default,integer=False,precision=0,cumulative=True):
    import decimal
    selected=st.selectbox(label+'方式',['固定','随机'],index=0,key='sim_step_kind_'+key)
    if selected=='固定':return {'step_mode':'fixed','step':st.text_input(label,value=default,key='sim_step_'+key)}
    source=st.selectbox('随机步长来源' if cumulative else '随机偏移来源',['随机范围','随机列表'],key='sim_step_source_'+key)
    cfg={'step_mode':'random','step_source':'range' if source=='随机范围' else 'list'}
    with decimal.localcontext(decimal.Context(prec=256)):
        first=decimal.Decimal(str(default));larger=first*10
        low,high=min(first,larger),max(first,larger)
        choices='\n'.join(format(first*n,'f') for n in [1,2,5])
    if source=='随机范围':
        cfg['step_min']=st.text_input('随机步长下限',value=format(low,'f'),key='sim_step_low_'+key)
        cfg['step_max']=st.text_input('随机步长上限',value=format(high,'f'),key='sim_step_high_'+key)
        cfg['step_decimals']=0 if integer else int(st.number_input('随机步长小数位',min_value=-84,max_value=max(0,min(127,int(precision))),value=max(-84,min(-first.as_tuple().exponent,int(precision))),step=1,key='sim_step_decimal_'+key))
    else:cfg['step_values']=st.text_area('随机步长列表（每行或逗号分隔；重复值可作为权重）',value=choices,key='sim_step_values_'+key)
    st.caption('每个相邻行间隔独立抽样并累计，第一行仍为起点；NULL行仍占用序列位置。严格递增请全部填正值；0/负值可能造成重复或逆序。' if cumulative else '偏移按每行独立抽样，不跨行累计；正偏移通常使右字段晚于/大于左字段，0或负值需结合关系校验。')
    return cfg

def _sim_relationship_controls(st,scope,database,meta,cfg):
    rules=[];md={m['name']:m for m in meta};fields=[c for c in cfg if cfg[c]['mode']!='default']
    enabled=st.checkbox('启用字段间关系限制（可选）',value=False,key='sim_relation_enabled_'+scope)
    if not enabled:return rules
    if len(fields)<2:st.warning('字段关系至少需要两个实际生成的字段，不能使用省略/默认/自动字段');return rules
    st.info('仅比较：保留字段配置，必要时随机重采样，不自动改写固定/序列值。派生：右字段=左字段+偏移，可稳定生成时间链；右字段不再按独立抽样/序列/空值概率生成，但仍检查类型、区间、候选、长度、精度及唯一性。')
    count=int(st.number_input('关系条数（0–50，可定义多个时间/数量关系）',min_value=0,max_value=50,value=1,step=1,key='sim_relation_count_'+scope))
    dates=[c for c in fields if _sim_category(database,md[c])=='date']
    for i in range(count):
        key=scope+'_relation_'+str(i);preferred=dates if len(dates)>=2 else fields
        left_default=preferred[min(i,len(preferred)-2)];right_default=preferred[min(i+1,len(preferred)-1)]
        with st.expander('字段关系 '+str(i+1),expanded=True):
            active=st.checkbox('使用本条关系',value=True,key=key+'_enabled')
            mode=st.selectbox('关系处理方式',['仅比较 / 随机重采样','派生右字段 = 左字段 + 偏移'],key=key+'_mode')
            left=st.selectbox('左字段 / 来源字段',fields,index=fields.index(left_default),key=key+'_left')
            right=st.selectbox('右字段 / 目标字段',fields,index=fields.index(right_default),key=key+'_right')
            category=_sim_category(database,md[left]);target_category=_sim_category(database,md[right])
            if category!=target_category:st.warning('两字段类型不兼容；生成时会明确拒绝')
            units=['无偏移（文本）'] if category=='text' else ['数值'] if category=='number' else ['天'] if database=='MySQL' and str(md[right]['type']).upper()=='DATE' else ['秒','天']
            unit_label=st.selectbox('偏移单位',units,key=key+'_unit');unit={'数值':'value','无偏移（文本）':'value','秒':'seconds','天':'days'}[unit_label]
            null=st.selectbox('含NULL时的关系规则',['跳过（派生时右字段同步NULL，须允许NULL）','报错，要求两字段非空'],key=key+'_null')
            rule={'enabled':active,'mode':'check' if mode.startswith('仅') else 'derive','left':left,'right':right,'unit':unit,'null_policy':'skip' if null.startswith('跳过') else 'error'}
            if rule['mode']=='check':
                ops=['=','!='] if category=='text' else ['<','<=','>','>=','=','!=']
                op=st.selectbox('比较关系：左字段 运算符（右字段 + 偏移）',ops,key=key+'_op');rule['op']='==' if op=='=' else op
                rule['offset']='0' if category=='text' else st.text_input('右侧固定偏移量（直接比较大小填0）',value='0',key=key+'_offset')
                st.caption('示例：下单时间 < 跌单时间；已发数量 <= 订单数量。文本只按字符串相等/不等判断。窄时间差或等值条件建议用派生。')
            else:
                if category=='text':rule['offset_spec']={'step_mode':'fixed','step':'0'};st.caption('文本派生复制来源字符串，不支持数值偏移；仍须满足右字段字符限制。')
                else:
                    integer=(database=='MySQL' and str(md[right]['type']).upper()=='DATE') or (category=='number' and str(md[right]['type']).upper() in {'INT','INTEGER','TINYINT','SMALLINT','MEDIUMINT','BIGINT','YEAR'})
                    precision=(6 if unit=='days' and not integer else _sim_precision(database,md[right])) if category in {'date','time'} else int(md[right].get('scale') or 0)
                    default='1' if unit in {'value','days'} else '60'
                    rule['offset_spec']=_sim_step_controls(st,key+'_offset_spec','派生偏移',default,integer,precision,cumulative=False)
                    st.caption('偏移按每行独立抽样，不跨行累计。例如：跌单=下单+60秒；发货=跌单+随机300–900秒；妥投=发货+随机1–3天。')
            rules.append(rule)
    return rules

def _sim_generate(database,meta,settings,count,seed,unique_groups,parse_value,relations=None):
    import random,decimal,datetime,uuid,sys
    if database not in {'Oracle','MySQL'}:raise ValueError('未知数据库类型')
    if not 1<=int(count)<=5000:raise ValueError('生成行数必须为1–5000')
    count=int(count);rng=random.Random(int(seed));md={m['name']:m for m in meta}
    if not settings or len(settings)>200:raise ValueError('请配置1–200个可生成字段')
    unknown=set(settings)-set(md)
    if unknown:raise ValueError('未知字段：'+','.join(unknown))
    active=[m for m in meta if m['name'] in settings and settings[m['name']]['mode']!='default']
    if not active:raise ValueError('至少生成一个字段；全行使用默认值无法通过现有新增上传流程')
    for m in active:
        if not m.get('editable'):raise ValueError(m['name']+'为自动/虚拟/不支持字段，不能生成')
    for m in meta:
        default=m.get('default')
        hasdefault=default is not None if database=='MySQL' else bool(str(default).strip()) if default is not None else False
        auto=(str(m.get('identity','NO')).upper() not in {'NO','N',''} or 'auto_increment' in str(m.get('extra','')).lower() or bool(m.get('generation')) or str(m.get('virtual','NO')).upper()!='NO')
        if not _sim_nullable(m) and not hasdefault and not auto and m['name'] not in [x['name'] for x in active]:raise ValueError('必填且无默认值字段未生成：'+m['name'])
    def draw_unique(span,size):
        if span<size:raise ValueError('可用不重复值不足：需'+str(size)+'个，范围只有'+str(span)+'个')
        if span<=sys.maxsize:return rng.sample(range(span),size)
        selected=set();result=[]
        for j in range(span-size,span):
            t=rng.randrange(j+1);v=j if t in selected else t;selected.add(v);result.append(v)
        rng.shuffle(result);return result
    def canonical(raw,m):
        if isinstance(raw,str) and len(raw)>32767:raise ValueError('模拟值超过Excel单元格32767字符')
        return parse_value(_sim_encode(raw,database),m)
    def decimal_value(raw,label):
        try:value=decimal.Decimal(str(raw).strip())
        except Exception as e:raise ValueError(label+'不是有效数字') from e
        if not value.is_finite():raise ValueError(label+'不能是NaN/Infinity')
        return value
    data={};retry={};warnings=[];relations=relations or [];relations_enabled=any(r.get('enabled',True) for r in relations);null_skips={}
    with decimal.localcontext(decimal.Context(prec=256)):
        relation_checks,derived,derived_order=_sim_prepare_relations(database,meta,settings,relations,rng)
        for m in active:
            if m['name'] in derived:
                data[m['name']]=[None]*count
                continue
            c=m['name'];cfg=settings[c];mode=cfg['mode'];category=_sim_category(database,m)
            nullpct=float(cfg.get('null_pct',0))
            if not 0<=nullpct<=100:raise ValueError(c+'空值概率须0–100')
            if nullpct and not _sim_nullable(m):raise ValueError(c+'不允许NULL')
            mask=[rng.random()<nullpct/100 for _ in range(count)] if nullpct else [False]*count
            if mode=='null':
                if not _sim_nullable(m):raise ValueError(c+'不允许NULL')
                data[c]=[canonical(None,m)]*count;continue
            required=[i for i in range(count) if not mask[i]];values=[None]*count
            if not required:data[c]=values;continue
            unique=bool(cfg.get('unique',False));factory=None;precomputed=None
            try:
                if mode=='fixed':
                    # 固定值/候选文本遵循现有上传标记规则，不解释表达式或执行代码。
                    value=parse_value(str(cfg.get('value','')),m);precomputed=[value]*len(required)
                elif mode=='choices':
                    lines=[line for line in str(cfg.get('choices','')).splitlines() if line.strip()]
                    if not lines:raise ValueError('候选列表不能为空，每行一个值')
                    pool=[];seen=set()
                    for line in lines:
                        v=parse_value(line,m);key=_sim_normalize(v,database,m)
                        if key not in seen:seen.add(key);pool.append(v)
                    if unique and any(v is None for v in pool):raise ValueError('候选含NULL时不要同时要求唯一，请用“空值概率”配置NULL')
                    if unique:
                        precomputed=[pool[i] for i in draw_unique(len(pool),len(required))]
                        if relations_enabled:factory=lambda pool=pool:rng.choice(pool)
                    else:factory=lambda pool=pool:rng.choice(pool)
                elif mode in {'number_random','number_sequence'}:
                    if category!='number':raise ValueError('该字段不是数值类型')
                    lower=decimal_value(cfg['min'],'最小值');upper=decimal_value(cfg['max'],'最大值')
                    if lower>upper:raise ValueError('最小值大于最大值')
                    if mode=='number_sequence':
                        first=decimal_value(cfg['start'],'起点')
                        if cfg.get('step_mode','fixed')=='fixed':
                            step=decimal_value(cfg['step'],'步长')
                            if unique and step==0 and len(required)>1:raise ValueError('唯一数列步长不能为0')
                            raw=[first+step*i for i in required]
                        else:
                            scale=m.get('scale');quantum=decimal.Decimal(1).scaleb(-int(scale)) if scale is not None else None
                            if str(m['type']).upper() in {'INT','INTEGER','TINYINT','SMALLINT','MEDIUMINT','BIGINT','YEAR'}:quantum=decimal.Decimal(1)
                            sequence=_sim_step_series(first,cfg,count,rng,quantum);raw=[sequence[i] for i in required]
                        if any(v<lower or v>upper for v in raw):raise ValueError('数列超出最小/最大范围，请调整起点、步长或行数')
                        precomputed=[canonical(v,m) for v in raw]
                    else:
                        places=int(cfg.get('decimals',0))
                        if not -84<=places<=127:raise ValueError('小数位须在-84到127之间')
                        unit=decimal.Decimal(1).scaleb(-places)
                        low=int((lower/unit).to_integral_value(rounding=decimal.ROUND_CEILING));high=int((upper/unit).to_integral_value(rounding=decimal.ROUND_FLOOR))
                        if low>high:raise ValueError('范围内没有符合小数位的值')
                        def pick_number(k=None,low=low,high=high,unit=unit,m=m,lower=lower,upper=upper):
                            raw=decimal.Decimal(rng.randrange(low,high+1) if k is None else low+k)*unit;v=canonical(raw,m)
                            converted=decimal.Decimal(str(v))
                            if converted<lower or converted>upper:raise ValueError('数据库浮点转换后超界，请调整范围/精度')
                            return v
                        if unique:
                            precomputed=[pick_number(i) for i in draw_unique(high-low+1,len(required))]
                            if relations_enabled:factory=pick_number
                        else:factory=pick_number
                elif mode in {'date_random','date_sequence','time_random','time_sequence'}:
                    if category not in {'date','time'}:raise ValueError('该字段不是日期/时间类型')
                    lo=parse_value(str(cfg['min']),m);hi=parse_value(str(cfg['max']),m)
                    precision=_sim_precision(database,m);unit=10**(6-precision)
                    is_date=category=='date' and isinstance(lo,datetime.date) and not isinstance(lo,datetime.datetime)
                    if is_date:
                        low,high=lo.toordinal(),hi.toordinal();convert=lambda k,m=m:canonical(datetime.date.fromordinal(k),m)
                    else:
                        if category=='time':origin=datetime.timedelta()
                        else:origin=datetime.datetime(1,1,1)
                        def tick(v,origin=origin,unit=unit):
                            diff=v-origin;total=diff.days*86400000000+diff.seconds*1000000+diff.microseconds
                            if total%unit:raise ValueError('区间/起点小数精度超过表定义，请调整时间值')
                            return total//unit
                        low,high=tick(lo),tick(hi)
                        convert=lambda k,m=m,origin=origin,unit=unit:canonical(origin+datetime.timedelta(microseconds=k*unit),m)
                    if low>high:raise ValueError('时间下限大于上限')
                    if mode.endswith('sequence'):
                        first=parse_value(str(cfg['start']),m)
                        if cfg.get('step_mode','fixed')=='fixed':
                            if is_date:
                                step=decimal_value(cfg['step'],'步长（天）')
                                if step!=int(step):raise ValueError('DATE按整数天递增')
                                beginning,step=first.toordinal(),int(step)
                            else:
                                seconds=decimal_value(cfg['step'],'步长（秒）');ticks=seconds*1000000/unit
                                if ticks!=int(ticks):raise ValueError('步长精度超出时间字段定义')
                                beginning,step=tick(first),int(ticks)
                            if unique and step==0 and len(required)>1:raise ValueError('唯一时间序列步长不能为0')
                            indices=[beginning+step*i for i in required]
                        else:
                            quantum=decimal.Decimal(1) if is_date else decimal.Decimal(unit)/1000000
                            offsets=_sim_step_series(0,cfg,count,rng,quantum)
                            beginning=first.toordinal() if is_date else tick(first)
                            indices=[beginning+int(offsets[i]/quantum) for i in required]
                        if any(k<low or k>high for k in indices):raise ValueError('时间序列超界，请扩大范围或减少行数')
                        precomputed=[convert(k) for k in indices]
                    elif unique:
                        precomputed=[convert(low+k) for k in draw_unique(high-low+1,len(required))]
                        if relations_enabled:factory=lambda low=low,high=high,convert=convert:convert(rng.randrange(low,high+1))
                    else:factory=lambda low=low,high=high,convert=convert:convert(rng.randrange(low,high+1))
                elif mode in {'text_random','text_sequence','uuid'}:
                    if category!='text':raise ValueError('该字段不是字符类型')
                    prefix=str(cfg.get('prefix',''));suffix=str(cfg.get('suffix',''));limit=int(m.get('char_length') or 32767)
                    if mode=='uuid':
                        factory=lambda m=m,prefix=prefix,suffix=suffix:canonical(prefix+str(uuid.UUID(int=rng.getrandbits(128),version=4))+suffix,m)
                    elif mode=='text_sequence':
                        first=int(str(cfg.get('start','1')));width=int(cfg.get('width',1))
                        if not 1<=width<=1000:raise ValueError('序号补零宽度须1–1000')
                        if cfg.get('step_mode','fixed')=='fixed':
                            step=int(str(cfg.get('step','1')));serials=[first+step*i for i in required]
                        else:
                            sequence=_sim_step_series(first,cfg,count,rng,decimal.Decimal(1));serials=[int(sequence[i]) for i in required]
                        precomputed=[canonical(prefix+str(serial).zfill(width)+suffix,m) for serial in serials]
                    else:
                        length=int(cfg.get('length',12));alphabet=str(cfg.get('alphabet','ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'))
                        if length<0 or length>32767 or length+len(prefix)+len(suffix)>limit:raise ValueError('生成长度+前后缀超过字段长度')
                        if length==0 and database=='Oracle':raise ValueError('Oracle空字符串等于NULL，请用空值配置')
                        if not alphabet:raise ValueError('字符集不能为空')
                        alphabet=''.join(dict.fromkeys(alphabet))
                        if unique:
                            base=len(alphabet);indices=draw_unique(base**length,len(required));precomputed=[]
                            for index in indices:
                                chars=[]
                                for j in range(length):index,digit=divmod(index,base);chars.append(alphabet[digit])
                                precomputed.append(canonical(prefix+''.join(reversed(chars))+suffix,m))
                            if relations_enabled:factory=lambda m=m,length=length,alphabet=alphabet,prefix=prefix,suffix=suffix:canonical(prefix+''.join(rng.choice(alphabet) for _ in range(length))+suffix,m)
                        else:factory=lambda m=m,length=length,alphabet=alphabet,prefix=prefix,suffix=suffix:canonical(prefix+''.join(rng.choice(alphabet) for _ in range(length))+suffix,m)
                else:raise ValueError('未知生成方式')
                if precomputed is not None:
                    for i,v in zip(required,precomputed):values[i]=v
                else:
                    observed=set()
                    for i in required:
                        for attempt in range(2000):
                            v=factory();key=_sim_normalize(v,database,m)
                            if not unique or v is None or key not in observed:break
                        else:raise ValueError('唯一值空间不足，请扩大范围/候选/字符长度')
                        if v is not None:observed.add(key)
                        values[i]=v
                    if not unique:retry[c]=factory
                if relations_enabled and factory is not None:retry[c]=factory
                if unique:
                    observed=set()
                    for v in values:
                        if v is None:continue
                        key=_sim_normalize(v,database,m)
                        if key in observed:raise ValueError('转换后出现重复值，无法满足本批唯一限制')
                        observed.add(key)
                data[c]=values
            except Exception as e:raise ValueError(c+'：'+str(e)) from e
        generated=set(data);checks=[]
        for group in unique_groups:
            columns=tuple(group['columns'])
            if set(columns)<=generated:checks.append((group,columns,set()))
            else:warnings.append('唯一约束 '+group['name']+' 含未生成/自动/默认字段，须由数据库最终检查')
        if relations_enabled:
            for c,cfg in settings.items():
                if c in generated and cfg.get('unique'):checks.append(({'name':'字段本批唯一 '+c},(c,),set()))
        result=[];total_bytes=0
        for index in range(count):
            row={c:data[c][index] for c in data}
            if relations_enabled:
                try:row,keys=_sim_relation_row(database,row,settings,md,relation_checks,derived,derived_order,parse_value,retry,checks)
                except Exception as e:raise ValueError('第'+str(index+1)+'行：'+str(e)) from e
                for r in relation_checks+derived_order:
                    if row[r['left']] is None or row[r['right']] is None:
                        if r['null_policy']=='skip':null_skips[r['label']]=null_skips.get(r['label'],0)+1
            else:
                for attempt in range(2000):
                    conflict=None;keys=[]
                    for group,columns,seen in checks:
                        key=tuple(_sim_normalize(row[c],database,md[c]) for c in columns)
                        if all(v is None for v in key):keys.append(None);continue
                        keys.append(key)
                        if key in seen:conflict=group;break
                    if conflict is None:break
                    changed=False
                    for c in conflict['columns']:
                        if c in retry and row[c] is not None:row[c]=retry[c]();changed=True
                    if not changed:raise ValueError('第'+str(index+1)+'行无法满足唯一约束 '+conflict['name']+'；固定值/序列/范围不足')
                else:raise ValueError('唯一组合空间不足：'+conflict['name']+'，请扩大范围或减少行数')
            for (group,columns,seen),key in zip(checks,keys):
                if key is not None:seen.add(key)
            encoded={c:_sim_encode(v,database) for c,v in row.items()}
            total_bytes+=sum(len(v.encode('utf-8')) for v in encoded.values())
            if total_bytes>20*1024*1024:raise ValueError('生成文本超过20MB，请减少行数/文本长度')
            result.append(encoded)
    warnings.extend(label+' 因NULL跳过 '+str(n)+' 行' for label,n in null_skips.items())
    return result,sorted(set(warnings))



def _insert_meta_fingerprint(meta):
    import hashlib,json
    return hashlib.sha256(json.dumps(meta,default=str,sort_keys=True,ensure_ascii=True,separators=(',',':')).encode()).hexdigest()

def _insert_linked_template(payload,database,target,meta):
    import io,json
    from openpyxl import load_workbook
    wb=load_workbook(io.BytesIO(payload));ws=wb.create_sheet('_新增模板关联')
    ws['A1']='DATABASE_TOOL_INSERT_TEMPLATE_V1'
    ws['B1']=json.dumps({'database':database,'target':target,'schema_hash':_insert_meta_fingerprint(meta)},ensure_ascii=True,separators=(',',':'))
    for row in ws:
        for cell in row:cell.data_type='s';cell.number_format='@'
    ws.sheet_state='veryHidden';out=io.BytesIO();wb.save(out);wb.close();return out.getvalue()

def _insert_validate_template(upload,database,target,meta):
    # 新下载的Excel与当前类型/Schema/表/结构联动；普通旧文件和CSV仍沿用原字段校验。
    import io,json,zipfile
    from openpyxl import load_workbook
    if upload.name.lower().endswith('.csv'):return
    payload=upload.getvalue()
    if len(payload)>20*1024*1024:raise ValueError('文件超过20MB')
    with zipfile.ZipFile(io.BytesIO(payload)) as z:
        if sum(i.file_size for i in z.infolist())>100*1024*1024:raise ValueError('Excel解压超过100MB')
    wb=load_workbook(io.BytesIO(payload),read_only=True,data_only=False)
    try:
        if '_新增模板关联' not in wb.sheetnames:return
        ws=wb['_新增模板关联']
        if ws['A1'].value!='DATABASE_TOOL_INSERT_TEMPLATE_V1':return
        raw=ws['B1'].value
        if not isinstance(raw,str) or len(raw)>10000:raise ValueError('模板关联标记损坏，请重新下载模板')
        record=json.loads(raw)
        if not isinstance(record,dict):raise ValueError('模板关联标记无效，请重新下载')
        if record.get('database')!=database or record.get('target')!=target:raise ValueError('该新增模板不是当前数据库类型/Schema/目标表的模板，请选对目标或重新下载')
        if record.get('schema_hash')!=_insert_meta_fingerprint(meta):raise ValueError('表结构已变化，请重新下载新增行模板并填写')
    finally:wb.close()

def _sim_insert_batch_from_frame(database,frame,meta,parse_value):
    if not 1<=len(frame)<=5000:raise ValueError('直接新增须有1–5000行')
    if not 1<=len(frame.columns)<=200 or len(set(frame.columns))!=len(frame.columns):raise ValueError('字段数量或表头重复不合法')
    md={m['name']:m for m in meta}
    if any(c not in md or not md[c].get('editable') for c in frame.columns):raise ValueError('模拟预览含未知/自动/不可插入字段，请重新生成')
    batch=[]
    for i,row in enumerate(frame.to_dict('records'),1):
        edits={}
        for c,v in row.items():
            if v is None or v=='':continue
            if not isinstance(v,str):raise ValueError('模拟预览状态已改变，请重新生成，不接受未经校验的值')
            try:edits[c]=parse_value(v,md[c])
            except Exception as e:raise ValueError(f'第{i}行 {c}：{e}') from e
        if not edits:raise ValueError(f'第{i}行至少填写一个值')
        for m in meta:
            default=m.get('default');hasdefault=default is not None if database=='MySQL' else bool(str(default).strip()) if default is not None else False
            auto=(str(m.get('identity','NO')).upper() not in {'NO','N',''} or 'auto_increment' in str(m.get('extra','')).lower() or bool(m.get('generation')) or str(m.get('virtual','NO')).upper()!='NO')
            if not _sim_nullable(m) and not hasdefault and not auto and m['name'] not in edits:raise ValueError(f'第{i}行缺少必填字段 '+m['name'])
        batch.append(edits)
    return batch

def _sim_insert_transaction(database,frame,expected_meta,fetch_meta,parse_value,insert_rows,connection):
    # 不重新生成随机值：提交的就是当前预览帧；复用原生insert_batch及同一个批次事务。
    try:
        current=fetch_meta()
        if _insert_meta_fingerprint(current)!=_insert_meta_fingerprint(expected_meta):raise ValueError('表结构已变化，不能提交旧预览，请重新生成')
        batch=_sim_insert_batch_from_frame(database,frame,current,parse_value)
    except Exception as e:return {'status':'failed','message':'新增前校验失败，未执行本批插入：'+str(e),'diff':[]}
    try:connection.rollback()
    except Exception as e:return {'status':'failed','message':'连接事务准备失败，尚未执行本批插入，请重新连接：'+str(e),'diff':[]}
    committing=False
    try:
        diff=insert_rows(current,batch)
        committing=True;connection.commit()
        return {'status':'committed','message':f'成功新增 {len(batch)} 行模拟数据，已提交。','diff':diff}
    except Exception as e:
        rollback_ok=True
        try:connection.rollback()
        except Exception:rollback_ok=False
        if committing or not rollback_ok:return {'status':'uncertain','message':'模拟数据新增结果未确认：提交/连接/回滚阶段异常，可能已写入。请重新连接查询核对，勿直接重试同一批：'+str(e),'diff':[]}
        return {'status':'failed','message':'模拟数据新增失败，已尝试整批回滚：'+str(e),'diff':[]}



def _sim_invalidate_insert_preview(state,database,target):
    work=state.get('synthetic_workbench',{})
    if work.get('database')!=database or work.get('target')!=target:return
    for key in ['frame','xlsx','csv','warnings','status','message','batch_token','payload_hash']:work.pop(key,None)
    work['notice']='模板区已成功新增数据，当前模拟预览已失效；请重新生成并预览后再新增。'


def _sim_candidate_template(database,target,meta,export_excel):
    import io,json
    import pandas as pd
    from openpyxl import load_workbook
    from openpyxl.comments import Comment
    payload=export_excel(pd.DataFrame([{meta['name']:''}]))
    wb=load_workbook(io.BytesIO(payload));ws=wb.active;ws.title='候选值'
    ws['A1'].comment=Comment('第一行是表头，第二行起每行一个候选。建议使用文本格式，保护前导零、大整数和时间精度。空白行忽略；<NULL>表示空值；<TEXT><NULL>表示字面文字。MySQL空字符串用<EMPTY>。不接受候选列公式，请先粘贴为值。','数据库工具')
    extra=wb.create_sheet('_候选模板关联');extra['A1']='DATABASE_TOOL_CANDIDATES_V1'
    extra['B1']=json.dumps({'database':database,'target':target,'field':meta['name'],'field_hash':_insert_meta_fingerprint([meta])},ensure_ascii=True,separators=(',',':'))
    for row in extra:
        for cell in row:cell.data_type='s';cell.number_format='@'
    extra.sheet_state='veryHidden';out=io.BytesIO();wb.save(out);wb.close();return out.getvalue()

def _sim_read_candidate_excel(payload,database,target,meta,parse_value,select_sheet=None,select_column=None):
    import io,json,zipfile
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    if len(payload)>20*1024*1024:raise ValueError('候选Excel文件超过20MB')
    with zipfile.ZipFile(io.BytesIO(payload)) as archive:
        if sum(item.file_size for item in archive.infolist())>100*1024*1024:raise ValueError('候选Excel解压超过100MB')
    wb=load_workbook(io.BytesIO(payload),read_only=True,data_only=False)
    try:
        if '_候选模板关联' in wb.sheetnames:
            marker=wb['_候选模板关联']
            if marker['A1'].value=='DATABASE_TOOL_CANDIDATES_V1':
                text=marker['B1'].value
                if not isinstance(text,str) or len(text)>10000:raise ValueError('候选模板关联标记损坏，请重新下载')
                record=json.loads(text)
                if not isinstance(record,dict):raise ValueError('候选模板标记无效')
                if record.get('database')!=database or record.get('target')!=target or record.get('field')!=meta['name']:raise ValueError('此候选模板属于其他数据库类型/目标表/字段，请选择正确文件或重新下载')
                if record.get('field_hash')!=_insert_meta_fingerprint([meta]):raise ValueError('字段定义已变化，请重新下载候选模板')
        sheets=[name for name in wb.sheetnames if not name.startswith('_')]
        if not sheets:raise ValueError('没有可选数据工作表，请使用候选模板')
        default=sheets.index('候选值') if '候选值' in sheets else 0
        sheet=select_sheet(sheets,default) if len(sheets)>1 and select_sheet else sheets[default]
        if sheet not in sheets:raise ValueError('候选工作表无效')
        ws=wb[sheet]
        if ws.max_row>5001 or ws.max_column>200:raise ValueError('最多5000行候选数据、200列；请清除多余格式区域')
        first=next(ws.iter_rows(min_row=1,max_row=1),())
        headers=[]
        for index,cell in enumerate(first):
            if cell.data_type=='f':raise ValueError('候选表头不能使用公式')
            value='' if cell.value is None else str(cell.value)
            if value.strip():headers.append((index,value))
        if not headers:raise ValueError('第一行须有表头，建议用下载的模板')
        if len({name for index,name in headers})!=len(headers):raise ValueError('候选工作表表头重复，无法确定候选列')
        preferred=next((i for i,(index,name) in enumerate(headers) if name==meta['name']),None)
        if preferred is None:preferred=next((i for i,(index,name) in enumerate(headers) if name.strip()==meta['name']),0)
        labels=[name+'（列'+get_column_letter(index+1)+'）' for index,name in headers]
        selected=select_column(labels,preferred) if select_column and (len(headers)>1 or headers[preferred][1]!=meta['name']) else labels[preferred]
        if selected not in labels:raise ValueError('候选列无效')
        index,header=headers[labels.index(selected)]
        values=[];bytes_total=0
        for row_number,cells in enumerate(ws.iter_rows(min_row=2),2):
            if row_number>5001:raise ValueError('每次最多5000行候选')
            if index>=len(cells):continue
            cell=cells[index]
            if cell.data_type=='f':raise ValueError(f'第{row_number}行候选值是公式，请先粘贴为值')
            if cell.data_type=='e':raise ValueError(f'第{row_number}行候选值为Excel错误，请更正为有效值')
            if cell.value is None:continue
            raw=cell.value if isinstance(cell.value,str) else _sim_encode(cell.value,database)
            if not raw.strip():continue
            if any(ch in raw for ch in '\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029'):raise ValueError(f'第{row_number}行候选含内嵌换行，不符合每行一个值的格式')
            if len(raw)>32767:raise ValueError('候选值超过Excel单元格长度限制')
            try:
                parsed=parse_value(raw,meta)
                if parsed is not None and hasattr(parsed,'microsecond') and _sim_category(database,meta) in {'date','time'}:
                    if parsed.microsecond%(10**(6-_sim_precision(database,meta))):raise ValueError('时间小数精度超过字段定义，不能隐式截断')
            except Exception as e:raise ValueError(f'第{row_number}行字段 {meta["name"]} 候选值不符合类型/长度/空值/精度规则：{e}') from e
            bytes_total+=len(raw.encode('utf-8'))+1
            if bytes_total>20*1024*1024:raise ValueError('所选候选列文本超过20MB，请分批/减少候选')
            values.append(raw)
        if not values:raise ValueError('所选列没有候选值；第一行为表头，第二行起填写，空白行会忽略')
        return {'text':'\n'.join(values),'count':len(values),'sheet':sheet,'column':header}
    finally:wb.close()

def _sim_candidate_choices_control(st,state,database,target,meta,parse_value,export_excel,key,initial):
    import hashlib,json,re
    text_key='sim_choices_'+key;import_key='sim_candidate_import_'+key
    had_text=text_key in state
    if not had_text:state[text_key]=initial
    filename=re.sub(r'[^\w.-]+','_',meta['name'],flags=re.UNICODE)[:100] or 'field'
    st.download_button('下载此字段候选值Excel模板',_sim_candidate_template(database,target,meta,export_excel),filename+'_candidates.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='sim_candidate_download_'+key)
    upload=st.file_uploader('上传候选值Excel模板（可选）',type=['xlsx'],key='sim_candidate_upload_'+key)
    error=None
    if upload is not None:
        try:
            payload=upload.getvalue()
            result=_sim_read_candidate_excel(payload,database,target,meta,parse_value,
                lambda names,index:st.selectbox('候选值工作表',names,index=index,key='sim_candidate_sheet_'+key),
                lambda columns,index:st.selectbox('选择候选值列（将用于当前字段 '+meta['name']+'）',columns,index=index,key='sim_candidate_column_'+key))
            fingerprint=hashlib.sha256(payload+json.dumps([result['sheet'],result['column'],result['text']],ensure_ascii=True).encode()).hexdigest()
            if state.get(import_key)!=fingerprint or not had_text:
                state[text_key]=result['text'];state[import_key]=fingerprint
                st.success(f'已导入 {result["count"]} 个候选值并填入下方输入框，可继续编辑。')
            else:st.caption(f'当前附件含 {result["count"]} 个候选值；已导入，不会反复覆盖手工修改，生成以当前输入框文字为准。')
        except Exception as e:
            error=str(e);st.error('候选Excel校验失败：'+error)
            st.info('请修正或移除该附件后再生成；不会用旧模拟预览绕过无效上传。')
    else:state.pop(import_key,None)
    text=st.text_area('候选值（每行一个；日期/数字按字段类型校验）',key=text_key)
    st.caption('模板第一行是表头。空白候选忽略；<NULL>表示空值，字面文字用<TEXT>转义；MySQL空字符串用<EMPTY>。Excel前导零/大整数/微秒日期建议使用文本单元格，已丢失的精度无法恢复。')
    st.caption('附件只提供当前字段的候选值；多列文件可选择候选列，不自动把Excel同一行作为跨字段组合。字段联动仍在字段间关系中配置。')
    st.caption('仅将所选列导入为当前字段的候选；Excel同一行的多列不自动构成跨字段联动，字段关系仍使用原关系配置。')
    return text,error

def _simulation_workbench(st,state,database,target,meta,parse_value,export_excel,constraint_reader,submit_callback=None):
    import hashlib,json,datetime,decimal,io,uuid
    import pandas as pd
    from openpyxl import load_workbook
    epoch=state.get('connection_epoch',0) if database=='Oracle' else state.get('my_connection_epoch',0)
    identity=(database,target,epoch,[(m['name'],m['type'],m.get('nullable'),m.get('char_length'),m.get('precision'),m.get('scale'),m.get('extra'),m.get('identity'),m.get('default'),m.get('editable'),m.get('fsp'),m.get('column_type'),m.get('generation'),m.get('virtual')) for m in meta])
    scope=hashlib.sha256(json.dumps(identity,default=str,ensure_ascii=True).encode()).hexdigest()
    if st.button('按照表结构生成模拟数据并预览',key='sim_open_'+scope):
        state['synthetic_workbench']={'scope':scope,'open':True,'database':database,'target':target}
    work=state.get('synthetic_workbench',{})
    if work.get('scope')!=scope or not work.get('open'):return
    with st.expander('模拟数据配置 → 生成并预览 → 直接新增行',expanded=True):
        st.caption('当前模拟新增目标：'+target)
        if work.get('notice'):st.info(work['notice'])
        st.info('此功能区独立使用生成的模拟数据：先配置并生成预览，再点击本区“新增行”直接写入当前目标表。不需要下载后再Upload；第一功能区已上传的文件不会参与此处新增。')
        st.warning('所有值均为合成样本。仅检查字段类型、范围、本批唯一限制；不保证与数据库已有行不冲突。外键、CHECK、触发器、业务关联须配置合法候选/字段关系；必要时可下载调整后使用第一功能区上传，最终仍由原插入引擎及数据库检查。')
        editable=[m['name'] for m in meta if m.get('editable')]
        if not editable:st.error('无可自动生成的支持字段');return
        selected=st.multiselect('选择要生成的字段（自动生成/虚拟列已排除）',editable,default=editable,key='sim_fields_'+scope)
        count=int(st.number_input('生成行数（1–5000）',min_value=1,max_value=5000,value=100,step=1,key='sim_count_'+scope))
        seed=int(st.number_input('随机种子（相同结构/配置/种子可复现）',min_value=0,max_value=2147483647,value=42,step=1,key='sim_seed_'+scope))
        groups=[];hints=[]
        try:groups,hints=constraint_reader()
        except Exception as e:st.warning('无法完整读取主键/唯一约束提示；仅检查手动配置的本批唯一限制，不认定数据库没有约束：'+str(e))
        if groups:
            st.caption('已识别主键/唯一组合：'+'；'.join(g['name']+' ('+', '.join(g['columns'])+')' for g in groups))
        if hints:st.caption('需自行满足的限制：'+'；'.join(hints))
        single={g['columns'][0] for g in groups if len(g['columns'])==1}
        primary={c for g in groups if g.get('primary') for c in g['columns']}
        cfg={};candidate_errors=[];today=datetime.date.today()
        labels={'number_random':'随机数（范围/小数位）','number_sequence':'递增数列（起点/步长）','text_random':'随机文本（字符集/长度）','text_sequence':'顺序文本（前后缀/序号）',
                'uuid':'UUID（36字符，可复现）','date_random':'随机日期时间（区间）','date_sequence':'递增日期时间（起点/步长）','time_random':'随机 TIME（区间）','time_sequence':'递增 TIME（起点/步长）',
                'fixed':'固定值','choices':'候选列表（每行一个值）','null':'全部 NULL','default':'使用数据库默认值（不生成该列）'}
        for m in meta:
            c=m['name']
            if c not in selected:continue
            category=_sim_category(database,m);nullable=_sim_nullable(m);limit=int(m.get('char_length') or 1000)
            enums=_sim_enum(m) if database=='MySQL' else []
            is_primary=c in primary
            if category=='number':modes=['number_random','number_sequence','fixed','choices'];default='number_sequence' if is_primary else 'number_random'
            elif category=='date':modes=['date_random','date_sequence','fixed','choices'];default='date_sequence' if is_primary else 'date_random'
            elif category=='time':modes=['time_random','time_sequence','fixed','choices'];default='time_random'
            else:
                modes=['text_random','text_sequence','fixed','choices']+(['uuid'] if limit>=36 else [])
                default='choices' if enums else 'text_sequence' if is_primary and limit>=len(str(count)) else 'text_random'
            if nullable:modes.append('null')
            modes.append('default')
            fk=scope+'_'+hashlib.sha256(c.encode()).hexdigest()
            with st.expander(c+' · '+str(m['type'])+' · '+('允许NULL' if nullable else '不允许NULL'),expanded=False):
                st.caption('表定义：字符长度='+str(m.get('char_length') or '—')+'；数值精度='+str(m.get('precision') if m.get('precision') is not None else '—')+'；小数位='+str(m.get('scale') if m.get('scale') is not None else '—')+'；'+('主键字段' if is_primary else '普通/唯一字段'))
                selected_mode=st.selectbox('生成方式',[labels[k] for k in modes],index=modes.index(default),key='sim_mode_'+fk)
                mode=next(k for k in modes if labels[k]==selected_mode)
                unique=st.checkbox('非空值在本批次中不重复',value=c in single,key='sim_unique_'+fk)
                nullpct=float(st.number_input('空值概率 %（不是精确占比）',min_value=0.0,max_value=100.0,value=0.0,step=1.0,key='sim_null_'+fk)) if nullable and mode not in {'null','default'} else 0.0
                rule={'mode':mode,'unique':unique,'null_pct':nullpct}
                if mode in {'number_random','number_sequence'}:
                    t=str(m['type']).upper();scale=m.get('scale');places=int(scale) if scale is not None else 2 if t in {'FLOAT','BINARY_FLOAT','BINARY_DOUBLE','DOUBLE','REAL'} else 0
                    places=max(-84,min(127,places))
                    with decimal.localcontext(decimal.Context(prec=256)):
                        unit=decimal.Decimal(1).scaleb(-places);upper=decimal.Decimal(1000)
                        if m.get('precision') is not None and scale is not None:upper=min(upper,decimal.Decimal(10)**(int(m['precision'])-int(scale))-unit)
                        if t=='TINYINT':upper=min(upper,decimal.Decimal(255 if 'unsigned' in str(m.get('column_type','')).lower() else 127))
                        lower=decimal.Decimal(1901) if t=='YEAR' else decimal.Decimal(0)
                        if t=='YEAR':upper=decimal.Decimal(min(today.year+10,2155));places=0;unit=decimal.Decimal(1)
                    rule['min']=st.text_input('最小值',value=format(lower,'f'),key='sim_min_'+fk)
                    rule['max']=st.text_input('最大值',value=format(upper,'f'),key='sim_max_'+fk)
                    if mode=='number_random':rule['decimals']=int(st.number_input('小数位（负数表示按10/100等步长取整）',min_value=-84,max_value=127,value=places,step=1,key='sim_decimals_'+fk))
                    else:
                        first=lower if t=='YEAR' else unit
                        rule['start']=st.text_input('数列起点（请避开数据库已有键值）',value=format(first,'f'),key='sim_start_'+fk)
                        integer=t in {'INT','INTEGER','TINYINT','SMALLINT','MEDIUMINT','BIGINT','YEAR'}
                        rule.update(_sim_step_controls(st,fk,'数列步长',format(unit,'f'),integer,places))
                elif mode in {'date_random','date_sequence','time_random','time_sequence'}:
                    mysql_date=database=='MySQL' and str(m['type']).upper()=='DATE';is_time=category=='time'
                    lo='00:00:00' if is_time else today.isoformat() if mysql_date else today.isoformat()+' 00:00:00'
                    hi='23:59:59' if is_time else (today+datetime.timedelta(days=365)).isoformat() if mysql_date else (today+datetime.timedelta(days=365)).isoformat()+' 23:59:59'
                    rule['min']=st.text_input('时间区间下限',value=lo,key='sim_min_'+fk);rule['max']=st.text_input('时间区间上限',value=hi,key='sim_max_'+fk)
                    st.caption('精度按当前表定义；MySQL DATE按天，Oracle DATE保留到秒，无时区时间戳最多6位小数。')
                    if mode.endswith('sequence'):
                        rule['start']=st.text_input('时间序列起点',value=lo,key='sim_start_'+fk)
                        rule.update(_sim_step_controls(st,fk,'步长（天）' if mysql_date else '步长（秒，可用小数）','1' if mysql_date else '60' if is_time else '3600',mysql_date,_sim_precision(database,m)))
                elif mode in {'text_random','text_sequence','uuid'}:
                    prefix='SIM_' if mode=='text_sequence' and limit>=10 else ''
                    rule['prefix']=st.text_input('文本前缀',value=prefix,key='sim_prefix_'+fk);rule['suffix']=st.text_input('文本后缀',value='',key='sim_suffix_'+fk)
                    if mode=='text_random':
                        rule['length']=int(st.number_input('随机部分字符长度（不含前后缀）',min_value=0 if database=='MySQL' else 1,max_value=min(32767,limit),value=min(12,limit),step=1,key='sim_length_'+fk))
                        rule['alphabet']=st.text_input('随机字符集（按字符抽样，可自定义）',value='ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789',key='sim_alphabet_'+fk)
                    elif mode=='text_sequence':
                        rule['start']=st.text_input('序号起点',value='1',key='sim_start_'+fk)
                        rule.update(_sim_step_controls(st,fk,'序号步长','1',True,0))
                        rule['width']=int(st.number_input('序号最小补零宽度',min_value=1,max_value=1000,value=min(6,max(1,limit-len(prefix))),step=1,key='sim_width_'+fk))
                    else:st.caption('UUID本体36字符；加前后缀后仍须满足字段长度。')
                elif mode=='choices':
                    initial='\n'.join(_sim_encode(x,database) for x in enums) if enums else ''
                    rule['choices'],candidate_error=_sim_candidate_choices_control(st,state,database,target,m,parse_value,export_excel,fk,initial)
                    if candidate_error:candidate_errors.append(c+'：'+candidate_error)
                    st.caption('可填合法渠道/状态/外键值；不自动读取真实业务数据。复合外键需核对正确组合；无法直接满足时，可下载调整后使用第一功能区上传。')
                elif mode=='fixed':
                    value='0' if category=='number' else today.isoformat() if category=='date' and database=='MySQL' and str(m['type']).upper()=='DATE' else today.isoformat()+' 00:00:00' if category=='date' else '00:00:00' if category=='time' else _sim_encode(enums[0],database) if enums else 'SIM'
                    rule['value']=st.text_input('固定值（沿用上传的<NULL>/<TEXT>规则）',value=value,key='sim_value_'+fk)
                elif mode=='default':st.caption('该字段不出现在生成文件中，由原新增流程和数据库处理默认值；无默认值的必填字段不能省略。')
                cfg[c]=rule
        relations=_sim_relationship_controls(st,scope,database,meta,cfg)
        signature=hashlib.sha256(json.dumps(['direct_insert_v11',identity,cfg,count,seed,groups,relations,candidate_errors],default=str,sort_keys=True,ensure_ascii=True).encode()).hexdigest()
        if work.get('signature')!=signature:
            for key in ['frame','xlsx','csv','warnings','status','message','batch_token','payload_hash']:work.pop(key,None)
        if st.button('生成模拟数据并预览',type='primary',key='sim_generate_'+scope,disabled=bool(candidate_errors)):
            work.pop('notice',None)
            for key in ['frame','xlsx','csv','warnings','status','message','batch_token','payload_hash']:work.pop(key,None)
            try:
                with st.spinner('按字段配置生成并检查全部模拟记录…'):
                    if candidate_errors:raise ValueError('候选Excel无效：'+'；'.join(candidate_errors))
                    records,warnings=_sim_generate(database,meta,cfg,count,seed,groups,parse_value,relations)
                    frame=pd.DataFrame(records)
                    xlsx=export_excel(frame)
                    wb=load_workbook(io.BytesIO(xlsx));wb.active.title='模拟数据';out=io.BytesIO();wb.save(out);wb.close();xlsx=out.getvalue()
                    csv=frame.to_csv(index=False,lineterminator='\n').encode('utf-8-sig')
                    if len(xlsx)>20*1024*1024 or len(csv)>20*1024*1024:raise ValueError('生成文件超过原Upload的20MB限制，请减少行数/字段/文本长度')
                    payload_hash=hashlib.sha256(csv).hexdigest();ledger_key=scope+':'+payload_hash
                    prior=state.get('simulation_insert_ledger',{}).get(ledger_key,{})
                    status='uncertain' if prior.get('status') in {'submitting','uncertain'} else 'ready'
                    work.update(signature=signature,frame=frame,xlsx=xlsx,csv=csv,warnings=warnings,status=status,batch_token=uuid.uuid4().hex,payload_hash=payload_hash,message=prior.get('message','') if status=='uncertain' else '')
            except Exception as e:st.error('模拟数据生成失败：'+str(e))
        if 'frame' in work:
            status=work.get('status','ready')
            if status=='committed':st.success(work.get('message','本批模拟数据已新增并提交。')+' 同一预览不能重复提交；如需新批次请重新生成。')
            elif status in {'uncertain','submitting'}:st.error(work.get('message') or '上次执行未确认结束，请重新连接查询核对，勿直接重试本批。')
            elif status=='failed':st.error(work.get('message','新增失败，请核对后重新生成预览。'))
            else:st.success(f'已生成 {len(work["frame"])} 行、{len(work["frame"].columns)} 个字段；待新增，尚未写入数据库。')
            st.dataframe(work['frame'].head(100),hide_index=True)
            if len(work['frame'])>100:st.caption('只预览前100行；下载文件包含全部生成行。')
            for warning in work.get('warnings',[]):st.warning(warning)
            label=target.replace('"','').replace('`','').replace('/','_').replace('\\','_')
            st.download_button('下载模拟数据 Excel（可选备份）',work['xlsx'],label+'_simulation.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='sim_excel_'+scope)
            st.download_button('下载模拟数据 CSV（可选备份，UTF-8）',work['csv'],label+'_simulation.csv','text/csv',key='sim_csv_'+scope)
            st.caption('以上预览默认展示前100行；“新增行”会新增本批全部 '+str(len(work['frame']))+' 行。Excel/CSV仅为可选备份，不是新增所需步骤。')
            if submit_callback is None:
                st.info('当前视图未接入写入回调，仅供预览/下载。')
            else:
                ledger_key=scope+':'+work['payload_hash']
                ledger=state.setdefault('simulation_insert_ledger',{})
                if ledger.get(ledger_key,{}).get('status') in {'submitting','uncertain'} and work.get('status')!='committed':
                    work['status']='uncertain';status='uncertain'
                    st.warning('同一批数据上次提交结果不确定。重新生成相同内容也不会解除保护；请重新连接并查询核对实际数据后再操作。')
                approved=st.checkbox('已核对当前目标表和本批模拟数据，确认直接新增全部行',value=False,key='sim_direct_approve_'+work['batch_token'])
                clicked=st.button('新增行',type='primary',key='sim_direct_insert_'+scope,disabled=not approved or status!='ready')
                if clicked and approved and work.get('status')=='ready':
                    if work.get('signature')!=signature:st.error('配置已变化，请重新生成预览');return
                    actual_hash=hashlib.sha256(work['frame'].to_csv(index=False,lineterminator='\n').encode('utf-8-sig')).hexdigest()
                    if actual_hash!=work.get('payload_hash'):
                        work['status']='failed';work['message']='模拟预览数据已变化，请重新生成，不能提交未预览的数据';st.error(work['message']);return
                    work['status']='submitting';ledger[ledger_key]={'status':'submitting','message':'执行结果尚未确认，请查询目标数据库核对。'}
                    with st.spinner('按当前预览批量新增，全部成功后提交…'):
                        try:result=submit_callback(work['frame'].copy(deep=True))
                        except Exception as e:result={'status':'uncertain','message':'执行结果未确认，请查询数据库核对，勿直接重试：'+str(e),'diff':[]}
                        if not isinstance(result,dict) or result.get('status') not in {'committed','failed','uncertain'}:result={'status':'uncertain','message':'新增返回状态未确认，请查询数据库核对。'}
                        work['status']=result['status'];work['message']=result.get('message','')
                        if result['status']=='uncertain':ledger[ledger_key]={'status':'uncertain','message':work['message']}
                        else:ledger.pop(ledger_key,None)
                    st.rerun()


def oracle_app():
    import io, uuid, hashlib, decimal, datetime
    import pandas as pd
    import streamlit as st
    import oracledb
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill, Font
    st.title('Oracle 数据维护与建表工具')
    st.warning('请先在测试库验证并备份。支持更新、新增、删除及建表；仅本机访问。密码不会写入文件。')
    with st.expander('使用说明与限制'):
        st.markdown('''
**板块一：表数据维护**
- 更新：选择单列/多列筛选 → 手输条件或上传筛选模板 → 查询已有行 → 下载 Excel 更新模板 → 修改并上传 → 选择行/列 → 预览 → 确认提交。
- 新增：下载字段模板 → 填写新行 → 上传 Excel/CSV → 勾选新增行 → 预览 → 确认提交。
- 删除：筛选已有行 → 下载字段快照 → 勾选待删除行 → 预览 → 输入完整表名并确认删除。

**板块二：创建表**
选择目标 Schema → 输入新表名 → 上传包含表头和样本的 Excel/CSV → 确认字段类型、长度、精度和主键 → 预览 SQL → 确认创建。可选导入样本，默认只建空表。
**板块三：表任务**
独立选择目标表 Schema 和已有表（也包含新建表），再选择创建 Procedure / Job。Procedure 与 Job 可在有权限的其他 Schema 下创建。工具检查可见的依赖、目标表标记和任务调用；已有对应有效 Procedure 不再创建，所选 Procedure 已有 Job 不再建重复任务。动态 SQL、数据库链接和不可见对象需结合 DBA 人工核对。Procedure 仍只创建/编译，Job 仍默认停用；无参数模板、预览、调度与启用流程保持不变。

**输入规则**
- 多列筛选：每行一组条件，同一行各列同时满足（AND），任意一行条件满足即可（OR）。按显示的筛选列顺序输入值；可用空格或 Tab 分隔，带空格的值请用双引号包住。
- 可下载含已选筛选列的筛选模板，每行填写一组条件；上传后自动填入输入框，仍可手工编辑。每个字段都要填，空值填 `<NULL>`，不允许空白忽略该列。单列输入方式不变。
- 空白：更新时跳过；新增时省略列并使用默认值；建表样本导入时为 NULL。
- `<NULL>` 为明确空值；要保存文字 `<NULL>`，填写 `<TEXT><NULL>`。
- Excel 大整数、编号、前导零等请使用文本单元格。已被 Excel 四舍五入的数据无法恢复。
- 日期示例：`2026-11-22 00:00:00.000`；TIMESTAMP 最多 6 位小数，DATE 只能精确到秒。
- 新表和新字段名自动转大写；使用英文、数字、_、$、#，字母开头，最多 30 字符。中文表头可映射成英文目标字段。

**权限与安全**
工具不提升数据库权限。需要对应 SELECT、INSERT、UPDATE、DELETE 权限；建表还需要建表权限与配额。不要将本机服务暴露到公网。删除可能触发级联或触发器；目标表字段快照不是完整备份。提交阶段网络断开可能导致结果不确定，请重新查询核对，勿直接重试。
''')
    S=st.session_state
    def schema_default(options):
        # 以 Oracle 当前默认 Schema 优先；缺失时退回实际登录身份。
        for candidate in (S.get('current_schema'),S.get('login')):
            if candidate and candidate in options: return options.index(candidate)
        return 0
    def reset():
        for k in ['snapshot','plan','result','insert_plan','delete_plan','create_plan','insert_result']: S.pop(k,None)
        S['epoch']=S.get('epoch',0)+1
    def q(n): return '"'+n.replace('"','""')+'"'
    def query(sql,b=None):
        with S.conn.cursor() as c:
            c.execute(sql,b or {}); return c.fetchall()
    def txt(v):
        if v is None: return '<NULL>'
        if isinstance(v,datetime.datetime): return v.isoformat(sep=' ',timespec='microseconds')
        return str(v)
    def typ(t): return 'TIMESTAMP' if t.startswith('TIMESTAMP') and 'TIME ZONE' not in t else t
    supported={'CHAR','VARCHAR2','NCHAR','NVARCHAR2','NUMBER','FLOAT','BINARY_FLOAT','BINARY_DOUBLE','DATE','TIMESTAMP'}
    def parse(v,m):
        if v=='<NULL>':
            if m['nullable']!='Y': raise ValueError(m['name']+' 不允许 NULL')
            return None
        if v.startswith('<TEXT>'): v=v[6:]
        t=typ(m['type'])
        if t in {'NUMBER','FLOAT','BINARY_FLOAT','BINARY_DOUBLE'}:
            n=decimal.Decimal(v.strip())
            if not n.is_finite(): raise ValueError('数字必须有限')
            if m.get('precision') is not None and m.get('scale') is not None and t=='NUMBER':
                precision=int(m['precision']); scale=int(m['scale'])
                rounded=n.quantize(decimal.Decimal(1).scaleb(-scale),context=decimal.Context(prec=160))
                if rounded!=n: raise ValueError(m['name']+' 小数位超出字段定义；不会自动舍入')
                if n.copy_abs()>=decimal.Decimal(10)**(precision-scale): raise ValueError(m['name']+' 数值超出字段精度')
            if t.startswith('BINARY'):
                import math, struct
                f=float(n)
                if t=='BINARY_FLOAT':
                    try: f=struct.unpack('!f',struct.pack('!f',f))[0]
                    except OverflowError: raise ValueError('BINARY_FLOAT 数值溢出')
                if not math.isfinite(f): raise ValueError('浮点数值溢出')
                return f
            return n
        if t in {'DATE','TIMESTAMP'}:
            import re
            fraction=re.search(r'\.(\d+)',v.strip())
            if fraction and len(fraction.group(1))>6: raise ValueError('时间戳最多 6 位小数；不会静默截断')
            d=datetime.datetime.fromisoformat(v.strip())
            if d.tzinfo or (t=='DATE' and d.microsecond): raise ValueError('不支持时区；DATE 只能精确到秒')
            return d
        if v=='': raise ValueError('Oracle 空字符串为 NULL，请明确填写 <NULL>')
        if m.get('char_length') and len(v)>int(m['char_length']): raise ValueError(m['name']+' 超过字段字符长度')
        return v
    def equal_value(a,b,m):
        if typ(m['type']) in {'CHAR','NCHAR'} and isinstance(a,str) and isinstance(b,str):
            return a.rstrip(' ')==b.rstrip(' ')
        return a==b
    def excel(frame,token=None,meta=None):
        w=Workbook(); s=w.active; s.title='更新数据' if token else '更新结果'
        s.append(list(frame.columns))
        for row in frame.itertuples(index=False,name=None): s.append([str(v) for v in row])
        for row in s:
            for c in row: c.data_type='s'; c.number_format='@'
        for c in s[1]: c.fill=PatternFill('solid',fgColor='0058A3'); c.font=Font(color='FFFFFF',bold=True)
        s.freeze_panes='B2'; s.auto_filter.ref=s.dimensions
        for col in s.columns: s.column_dimensions[col[0].column_letter].width=28
        if token:
            ms=w.create_sheet('_元数据'); ms.append(['token',token]); ms.sheet_state='veryHidden'
            ins=w.create_sheet('字段说明'); ins.append(['字段','类型','允许NULL','可更新'])
            for m in meta: ins.append([m['name'],m['type'],m['nullable'],str(m['editable'])])
            ins.append(['规则','空白=跳过；<NULL>=置空；<TEXT>前缀=按文字；不要修改 __ROWID__'])
        else:
            for row in s.iter_rows(min_row=2):
                for c in row: c.fill=PatternFill('solid',fgColor='FFF2CC')
        out=io.BytesIO(); w.save(out); return out.getvalue()

    def notice_result(key):
        record=S.get(key)
        if not record: return
        if record['ok']: st.success(record['message'])
        else: st.error(record['message'])
        if record.get('diff'):
            df=show(record['diff'])
            st.download_button('下载操作结果',excel(df),'operation_result.xlsx',key=key+'_download')
    def show(diff):
        df=pd.DataFrame(diff)
        st.dataframe(df.style.set_properties(subset=['原值'],**{'background-color':'#ffe4e6','color':'#9f1239'}).set_properties(subset=['更新后值'],**{'background-color':'#dcfce7','color':'#166534'}),hide_index=True)
        return df
    def read_sheet(upload,key):
        import zipfile
        if len(upload.getvalue())>20*1024*1024: raise ValueError('文件超过 20 MB')
        if upload.name.lower().endswith('.csv'):
            raw=upload.getvalue()
            try: decoded=raw.decode('utf-8-sig')
            except UnicodeDecodeError: decoded=raw.decode('gb18030')
            import csv
            matrix=list(csv.reader(io.StringIO(decoded)))
            if len(matrix)>5001: raise ValueError('每次最多 5000 行数据')
        else:
            with zipfile.ZipFile(io.BytesIO(upload.getvalue())) as z:
                if sum(i.file_size for i in z.infolist())>100*1024*1024: raise ValueError('Excel 解压大小超过 100 MB')
            w=load_workbook(io.BytesIO(upload.getvalue()),read_only=True,data_only=False)
            sheets=[n for n in w.sheetnames if not n.startswith('_') and n!='字段说明']
            if not sheets: w.close(); raise ValueError('没有数据工作表')
            selected=st.selectbox('选择数据工作表',sheets,key=key+'_sheet')
            ws=w[selected]
            if ws.max_row>5001 or ws.max_column>200: w.close(); raise ValueError('最多 5000 行、200 列；请清除多余格式区域')
            matrix=[]
            for index,row in enumerate(ws.iter_rows(),start=1):
                if index>5001 or len(row)>200: w.close(); raise ValueError('最多 5000 行数据和 200 列')
                if any(c.data_type=='f' for c in row): w.close(); raise ValueError('文件含公式，请先粘贴为值')
                matrix.append(['' if c.value is None else txt(c.value) for c in row])
            w.close()
        if not matrix: raise ValueError('空文件')
        headers=[str(v).strip() for v in matrix[0]]
        if not headers or len(headers)>200 or any(not h for h in headers) or len(set(headers))!=len(headers): raise ValueError('表头必须非空且唯一，最多 200 列')
        data=[]
        for number,row in enumerate(matrix[1:],start=2):
            if not any(v!='' for v in row): continue
            if len(row)!=len(headers): raise ValueError(f'第 {number} 行列数与表头不一致')
            data.append(dict(zip(headers,row)))
        return headers,data

    def filter_template(columns):
        # 与更新模板一样将单元格设为文本，防止前导零/大整数损失及公式执行。
        from openpyxl.comments import Comment
        payload=excel(pd.DataFrame([{n:'' for n in columns}]))
        wb=load_workbook(io.BytesIO(payload))
        sheet=wb.active; sheet.title='筛选条件'
        for cell in sheet[1]:
            cell.comment=Comment('一行是一组条件。同一行各列用 AND，不同行用 OR。每个字段必须填写；<NULL> 匹配空值。不能把空白作为忽略该列。','Oracle 数据工具')
        out=io.BytesIO(); wb.save(out); return out.getvalue()
    def filter_rows_from_text(raw,columns):
        import csv, shlex
        if not columns: raise ValueError('请至少选择一个筛选列')
        if len(raw.encode('utf-8'))>2*1024*1024: raise ValueError('筛选文本超过 2 MB，请分批操作')
        rows=[]
        for lineno,line in enumerate(raw.splitlines(),start=1):
            if not line.strip(): continue
            try:
                if len(columns)==1:
                    # 兼容原单列输入：整行作为一个值，日期中的空格不拆开。
                    values=[line if line.startswith('<TEXT>') else line.strip()]
                elif '\t' in line:
                    values=next(csv.reader([line],delimiter='\t',strict=True))
                else:
                    # 空格分隔时用双引号包住带空格的值；单引号/反斜杠保留为字面字符。
                    lexer=shlex.shlex(line,posix=True)
                    lexer.whitespace_split=True; lexer.commenters=''; lexer.quotes='"'; lexer.escape=''
                    values=list(lexer)
            except (ValueError,csv.Error) as e:
                raise ValueError(f'第 {lineno} 行格式错误：{e}。带空格的值请用双引号包住，或使用模板/Tab 分隔。') from e
            if len(values)!=len(columns):
                raise ValueError(f'第 {lineno} 行有 {len(values)} 个值，但已选 {len(columns)} 列。值的顺序为：'+ ' → '.join(columns)+'；带空格的日期请加双引号，或使用模板。')
            if any(v=='' for v in values):
                raise ValueError(f'第 {lineno} 行存在空白条件；每列必须填写，匹配空值请填 <NULL>，不允许省略列。')
            rows.append(values)
            if len(rows)>5000: raise ValueError('每次最多 5000 组筛选条件，请分批操作')
        if not rows: raise ValueError('请输入至少一组筛选条件，禁止无条件全表更新/删除')
        return rows
    def filter_text_from_sheet(columns,headers,records):
        import csv
        if len(headers)!=len(columns) or set(headers)!=set(columns):
            raise ValueError('筛选模板表头必须与已选筛选列完全一致。当前选择：'+ '、'.join(columns))
        if not records: raise ValueError('筛选模板没有填写条件')
        if len(records)>5000: raise ValueError('每次最多 5000 组筛选条件')
        ordered=[]
        for index,row in enumerate(records,start=2):
            values=[row[n] for n in columns]
            for n,v in zip(columns,values):
                if v=='': raise ValueError(f'模板第 {index} 行 {n} 为空；请填值或 <NULL>，不允许忽略该列')
                if any(ch in v for ch in '\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029'): raise ValueError(f'模板第 {index} 行 {n} 含换行；筛选值不支持内嵌换行')
            ordered.append(values)
        if len(columns)==1:
            # 用 <TEXT> 保留单列文本两端的空格；数字/日期仍由字段类型解析。
            return '\n'.join(v[0] if v[0].startswith('<TEXT>') or v[0].strip()==v[0] else '<TEXT>'+v[0] for v in ordered)
        out=io.StringIO()
        writer=csv.writer(out,delimiter='\t',lineterminator='\n')
        writer.writerows(ordered)
        return out.getvalue().rstrip('\n')
    def filter_predicate(columns,rows,md):
        if not columns or len(set(columns))!=len(columns): raise ValueError('筛选列不能为空或重复')
        if any(n not in md or typ(md[n]['type']) not in supported for n in columns): raise ValueError('包含未知或不支持的筛选列')
        if not rows or len(rows)>5000: raise ValueError('请输入 1–5000 组筛选条件')
        clauses=[]; binds={}; bindsmeta={}; seen=set()
        for lineno,row in enumerate(rows,start=1):
            if len(row)!=len(columns) or any(v=='' for v in row): raise ValueError(f'第 {lineno} 组条件不完整；不能忽略任何已选列')
            signature=tuple(row)
            if signature in seen: continue
            seen.add(signature); terms=[]
            for j,(n,rawvalue) in enumerate(zip(columns,row)):
                if rawvalue=='<NULL>': terms.append(q(n)+' IS NULL')
                else:
                    try: value=parse(rawvalue,md[n])
                    except Exception as e: raise ValueError(f'第 {lineno} 组条件的 {n} 值无效：{e}') from e
                    bindname=f'f{len(clauses)}_{j}'
                    terms.append(q(n)+f'=:{bindname}'); binds[bindname]=value; bindsmeta[bindname]=md[n]
            clauses.append('('+' AND '.join(terms)+')')
            if len(binds)>50000: raise ValueError('筛选条件总参数超过 50000，请减少条件或分批查询')
        where='('+' OR '.join(clauses)+')'
        if len(where.encode('utf-8'))>2*1024*1024: raise ValueError('组合筛选 SQL 过大，请分批查询')
        return where,binds,bindsmeta,len(clauses)

    def bind_types(cur,bindmeta):
        types={}
        for name,m in bindmeta.items():
            t=typ(m['type'])
            if t=='TIMESTAMP': types[name]=oracledb.DB_TYPE_TIMESTAMP
            elif t=='DATE': types[name]=oracledb.DB_TYPE_DATE
            elif t in {'NUMBER','FLOAT'}: types[name]=oracledb.DB_TYPE_NUMBER
            elif t=='NVARCHAR2': types[name]=oracledb.DB_TYPE_NVARCHAR
            elif t=='NCHAR': types[name]=oracledb.DB_TYPE_NCHAR
            elif t=='BINARY_FLOAT': types[name]=oracledb.DB_TYPE_BINARY_FLOAT
            elif t=='BINARY_DOUBLE': types[name]=oracledb.DB_TYPE_BINARY_DOUBLE
        if types: cur.setinputsizes(**types)
    def read_current(cur,full,scalar,rid,lock=False):
        sql='SELECT '+','.join(q(n) for n in scalar)+f' FROM {full} WHERE ROWID=CHARTOROWID(:rid)'
        if lock: sql+=' FOR UPDATE WAIT 5'
        cur.execute(sql,{'rid':rid},fetch_decimals=True)
        row=cur.fetchone()
        if row is None: raise ValueError('目标行不存在或已移动；请重新查询')
        return dict(zip(scalar,row))
    def insert_batch(full,meta,batch):
        scalar=[m['name'] for m in meta if typ(m['type']) in supported]
        md={m['name']:m for m in meta}
        result=[]
        # 不在这里提交：调用者决定事务边界。
        with S.conn.cursor() as c:
            for index,edits in enumerate(batch,start=1):
                try:
                    out=c.var(oracledb.DB_TYPE_ROWID)
                    binds={'newrid':out}; bindsmeta={}; names=list(edits)
                    if not names: raise ValueError('一行必须至少填写一个可插入字段')
                    for i,n in enumerate(names): binds[f'v{i}']=edits[n]; bindsmeta[f'v{i}']=md[n]
                    bind_types(c,bindsmeta)
                    sql=f'INSERT INTO {full} ('+','.join(q(n) for n in names)+') VALUES ('+','.join(f':v{i}' for i in range(len(names)))+') RETURNING ROWID INTO :newrid'
                    c.execute(sql,binds)
                    if c.rowcount!=1: raise ValueError('插入行数不是 1')
                    value=out.getvalue(); rid=value[0] if isinstance(value,list) else value
                    actual=read_current(c,full,scalar,rid)
                    for n,v in edits.items():
                        if not equal_value(actual[n],v,md[n]): raise ValueError(f'{n} 实际值与输入不符（触发器或精度），停止')
                    for n in scalar: result.append({'行号':index,'ROWID':rid,'字段':n,'原值':'[行不存在]','更新后值':txt(actual[n]),'状态':'已新增'})
                except Exception as e: raise ValueError(f'第 {index} 个选中行插入失败：{e}') from e
        return result
    def identifier(value):
        import re
        n=value.strip().upper()
        if not re.fullmatch(r'[A-Z][A-Z0-9_$#]{0,29}',n) or n in {'ROWID','__ROWID__'}:
            raise ValueError('表名/字段名使用字母开头的英文、数字、_、$、#，最长 30 字符；不能为 ROWID')
        return n
    def inference(values):
        import re
        filled=[v for v in values if v not in ('','<NULL>')]
        if not filled: return ('VARCHAR2',100,38,0)
        numbers=[]
        numeric=True
        for v in filled:
            if v.startswith('<TEXT>') or re.fullmatch(r'[+-]?0\d+(?:\.\d+)?',v): numeric=False; break
            try:
                x=decimal.Decimal(v)
                if not x.is_finite(): numeric=False; break
                numbers.append(x)
            except decimal.InvalidOperation: numeric=False; break
        if numeric:
            scale=max(max(0,-x.as_tuple().exponent) for x in numbers)
            integer=max(max(0,len(x.as_tuple().digits)+x.as_tuple().exponent) for x in numbers)
            precision=max(1,integer+scale)
            if precision<=38 and scale<=38: return ('NUMBER',100,min(38,precision+2),scale)
        dates=[]
        for v in filled:
            if not re.fullmatch(r'\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}:\d{2}(?:\.\d{1,6})?)?',v): break
            try: dates.append(datetime.datetime.fromisoformat(v))
            except ValueError: break
        if len(dates)==len(filled):
            return ('TIMESTAMP' if any(d.microsecond for d in dates) else 'DATE',100,38,0)
        length=max(len(v[6:] if v.startswith('<TEXT>') else v) for v in filled)
        return ('VARCHAR2',min(1000,max(50,length+max(10,length//4))),38,0)
    def upload_add_panel(full,meta):
        st.subheader('按新增行模板上传数据新增行')
        st.info('空白单元格=省略该列，使用数据库默认值；<NULL>=明确插入 NULL。自动生成列、虚拟列不出现在模板中。全部插入成功才提交；任一行失败整批回滚。')
        editable=[m['name'] for m in meta if m['editable']]
        if not editable: st.error('没有可插入字段'); return
        md={m['name']:m for m in meta}
        st.download_button('下载新增行模板',_insert_linked_template(excel(pd.DataFrame([{n:'' for n in editable}])),'Oracle',full,meta),
            full.replace('"','')+'_insert.xlsx',key='insert_template')

        st.caption('下载当前表模板 → 填写 → 使用本区Upload上传。新Excel模板携带目标/结构标记；普通旧文件和CSV仍按原字段规则校验。')
        upload=st.file_uploader('上传新增行数据',type=['xlsx','csv'],key='insert_upload_'+str(S.get('epoch',0)))
        if not upload: return
        try:
            _insert_validate_template(upload,'Oracle',full,meta)
            headers,records=read_sheet(upload,'insert')
            if not records: raise ValueError('没有数据行')
            if any(n not in editable for n in headers): raise ValueError('表头必须与可插入字段名完全一致，不支持新增字段/自动生成列')
            digest=hashlib.sha256(upload.getvalue()).hexdigest()
            frame=pd.DataFrame(records); frame.insert(0,'选择新增',True)
            selected=st.data_editor(frame,disabled=headers,hide_index=True,key='insert_rows_'+digest+full)
            records=selected[selected['选择新增']].to_dict('records')
            signature=(full,digest,tuple(headers),tuple(tuple(r[n] for n in headers) for r in records))
            if S.get('insert_plan',{}).get('signature')!=signature: S.pop('insert_plan',None)
            if st.button('校验并预览新增行'):
                if not records: raise ValueError('请至少选择一行')
                batch=[]; diff=[]
                for index,row in enumerate(records,start=1):
                    edits={}
                    for n in headers:
                        if row[n]!='': edits[n]=parse(row[n],md[n])
                    if not edits: raise ValueError(f'第 {index} 行为空；至少填写一个字段')
                    for m in meta:
                        if m['nullable']=='N' and m['virtual']=='NO' and m['identity']=='NO' and not (m.get('default') or '').strip() and m['name'] not in edits:
                            raise ValueError(f'第 {index} 行缺少必填字段 {m["name"]}；如果由触发器填充，请显式提供值或在数据库端确认默认策略')
                    batch.append(edits)
                    for n in editable: diff.append({'行号':index,'字段':n,'原值':'[行不存在]','更新后值':txt(edits[n]) if n in edits else '[使用数据库默认值]','状态':'待新增'})
                S.insert_plan={'signature':signature,'batch':batch,'diff':diff}
            if 'insert_plan' not in S: return
            plan=S.insert_plan; show(plan['diff'])
            sig=hashlib.sha256(repr(signature).encode()).hexdigest()
            approved=st.checkbox('已核对数据和目标表，确认新增',key='insert_ok_'+sig)
            if st.button('新增行（提交）',type='primary',disabled=not approved):
                committing=False
                try:
                    diff=insert_batch(full,meta,plan['batch'])
                    committing=True; S.conn.commit()
                    S.insert_result={'ok':True,'message':f'成功新增 {len(plan["batch"])} 行，已提交。','diff':diff}
                    S.pop('insert_plan',None); S['epoch']=S.get('epoch',0)+1
                    _sim_invalidate_insert_preview(S,'Oracle',full)
                    st.rerun()
                except Exception as e:
                    try: S.conn.rollback()
                    except Exception: pass
                    if committing: st.error('提交阶段异常，结果可能不确定；重新查询核对后再操作：'+str(e))
                    else: st.error('插入失败，已尝试整批回滚：'+str(e))
        except Exception as e: st.error('新增校验失败：'+str(e))

    def add_panel(full,meta):
        st.subheader('新增行')
        st.caption('两个独立小功能区：按模板上传新增，或按表结构生成模拟数据并预览后直接新增。')
        if S.get('insert_result'):
            with st.expander('最近一次新增结果',expanded=True):notice_result('insert_result')
        upload_area,simulation_area=st.tabs(['① 按新增行模板上传数据新增行','② 按表结构生成模拟数据新增行'])
        with upload_area:
            upload_add_panel(full,meta)
        with simulation_area:
            import re
            match=re.fullmatch(r'"((?:""|[^"])*)"\."((?:""|[^"])*)"',full)
            if not match:st.error('无法解析已选表的Schema/名称');return
            owner,table=(v.replace('""','"') for v in match.groups())
            def current_meta():
                try:
                    rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,IDENTITY_COLUMN,CHAR_LENGTH,DATA_PRECISION,DATA_SCALE,DATA_DEFAULT FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",{'o':owner,'t':table})
                except oracledb.DatabaseError:
                    rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,'NO',CHAR_LENGTH,DATA_PRECISION,DATA_SCALE,DATA_DEFAULT FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",{'o':owner,'t':table})
                fresh=[dict(zip(['name','type','nullable','virtual','identity','char_length','precision','scale','default'],r)) for r in rows]
                for m in fresh:m['editable']=typ(m['type']) in supported and m['virtual']=='NO' and m['identity']=='NO'
                if not fresh:raise ValueError('目标表不存在或当前账号不可见')
                return fresh
            def constraints():
                rows=query("SELECT C.CONSTRAINT_NAME,C.CONSTRAINT_TYPE,K.COLUMN_NAME FROM ALL_CONSTRAINTS C JOIN ALL_CONS_COLUMNS K ON C.OWNER=K.OWNER AND C.CONSTRAINT_NAME=K.CONSTRAINT_NAME WHERE C.OWNER=:o AND C.TABLE_NAME=:t AND C.STATUS='ENABLED' AND C.CONSTRAINT_TYPE IN ('P','U') ORDER BY C.CONSTRAINT_NAME,K.POSITION",{'o':owner,'t':table})
                groups={}
                for n,t,c in rows:groups.setdefault(n,{'name':n,'primary':t=='P','columns':[]})['columns'].append(c)
                rows=query("SELECT CONSTRAINT_NAME,CONSTRAINT_TYPE FROM ALL_CONSTRAINTS WHERE OWNER=:o AND TABLE_NAME=:t AND STATUS='ENABLED' AND CONSTRAINT_TYPE IN ('R','C') ORDER BY CONSTRAINT_NAME",{'o':owner,'t':table})
                return list(groups.values()),[('外键 ' if t=='R' else 'CHECK/非空约束 ')+n for n,t in rows]
            def submit_simulation(frame):
                result=_sim_insert_transaction('Oracle',frame,meta,current_meta,parse,lambda fresh,batch:insert_batch(full,fresh,batch),S.conn)
                if result['status']=='committed':
                    S.insert_result={'ok':True,'message':result['message'],'diff':result['diff']}
                    S.pop('insert_plan',None);S['epoch']=S.get('epoch',0)+1
                else:S.insert_result={'ok':False,'message':result['message'],'diff':[]}
                return result
            _simulation_workbench(st,S,'Oracle',full,meta,parse,excel,constraints,submit_simulation)

    def delete_panel(full,scalar,snap):
        st.subheader('删除指定行')
        st.error('删除是破坏性操作。按 ROWID 定位，只删除下方勾选行；不会执行 DELETE 全表或 TRUNCATE。请先下载备份。')
        st.warning('外键 ON DELETE CASCADE、触发器可能影响其他表；本工具结果只展示目标表，不保证没有间接影响。')
        frame=snap['frame'].copy(); frame.insert(0,'选择删除',False)
        chosen=st.data_editor(frame,disabled=list(snap['frame'].columns),hide_index=True,key='delete_rows_'+snap['token'])
        rids=chosen.loc[chosen['选择删除'],'__ROWID__'].tolist()
        signature=(snap['token'],tuple(rids))
        if S.get('delete_plan',{}).get('signature')!=signature: S.pop('delete_plan',None)
        if st.button('预览删除差异'):
            if not rids: st.error('请先勾选待删除行'); return
            diff=[{'ROWID':rid,'字段':n,'原值':txt(snap['original'][rid][n]),'更新后值':'[行已删除]','状态':'待删除'} for rid in rids for n in scalar]
            S.delete_plan={'signature':signature,'rids':rids,'diff':diff}
        if 'delete_plan' not in S: return
        plan=S.delete_plan; show(plan['diff'])
        st.write(f'将删除 **{len(plan["rids"])} 行**。')
        sig=hashlib.sha256(repr(signature).encode()).hexdigest()
        text=st.text_input('输入目标表完整名称以确认，例如 '+full.replace('"',''),key='delete_text_'+sig)
        approved=st.checkbox('已备份，并了解删除及外键/触发器影响',key='delete_ok_'+sig)
        if st.button('删除选中行（提交）',type='primary',disabled=not (approved and text.strip()==full.replace('"',''))):
            committing=False
            try:
                with S.conn.cursor() as c:
                    for rid in sorted(plan['rids']):
                        current=read_current(c,full,scalar,rid,True)
                        if any(current[n]!=snap['original'][rid][n] for n in scalar): raise ValueError('原值已变化，请重新查询，禁止按旧快照删除')
                    for rid in sorted(plan['rids']):
                        c.execute(f'DELETE FROM {full} WHERE ROWID=CHARTOROWID(:rid)',{'rid':rid})
                        if c.rowcount!=1: raise ValueError('删除行数不是 1')
                    for rid in plan['rids']:
                        c.execute(f'SELECT COUNT(*) FROM {full} WHERE ROWID=CHARTOROWID(:rid)',{'rid':rid})
                        if c.fetchone()[0]!=0: raise ValueError('删除后目标行仍存在')
                committing=True; S.conn.commit()
                diff=[dict(r,状态='已删除') for r in plan['diff']]
                reset(); S.result=diff
                st.rerun()
            except Exception as e:
                try: S.conn.rollback()
                except Exception: pass
                if committing: st.error('提交阶段异常，结果可能不确定；重新查询确认：'+str(e))
                else: st.error('删除失败，已尝试整批回滚：'+str(e))

    def post_name(value,label):
        try: return identifier(value)
        except Exception as e: raise ValueError(label+' 必须非空、字母开头，仅使用英文/数字/_/$/#，最长 30 字符，且不能为 ROWID') from e
    def post_literal(value):
        text=str(value)
        if '\x00' in text: raise ValueError('输入中不能包含 NUL 字符')
        return "'"+text.replace("'","''")+"'"
    def post_sql_piece(text,label):
        import re
        text=text.replace('\r\n','\n').strip()
        if not text: raise ValueError(label+' 不能为空')
        if len(text.encode('utf-8'))>1024*1024: raise ValueError(label+' 超过 1 MB，请缩小代码')
        if '\x00' in text: raise ValueError(label+' 含 NUL 字符')
        if any(re.match(r'^\s*(?:/\s*$|(?:SPOOL|PROMPT|WHENEVER|DISCONNECT)\b|SET\s+(?:SERVEROUTPUT|DEFINE|ECHO|FEEDBACK|HEADING|LINESIZE|PAGESIZE|TERMOUT|VERIFY|SQLBLANKLINES)\b|SHOW\s+ERRORS\b)',line,re.I) for line in text.splitlines()):
            raise ValueError(label+' 仅填写业务 SQL/PLSQL，不要包含 SQL*Plus 的 /、SET、SPOOL 等客户端命令')
        return text
    def post_select_piece(text):
        # 只接收一个 SELECT/WITH；字符串、引用标识符、q 引用和注释中的分号不当作语句分隔。
        import re
        text=post_sql_piece(text,'查询 SQL')
        mask=list(text); i=0
        while i<len(text):
            if text.startswith('--',i):
                j=text.find('\n',i); j=len(text) if j<0 else j
                for k in range(i,j): mask[k]=' '
                i=j; continue
            if text.startswith('/*',i):
                j=text.find('*/',i+2)
                if j<0: raise ValueError('查询 SQL 存在未闭合的块注释')
                for k in range(i,j+2): mask[k]=' '
                i=j+2; continue
            if i+2<len(text) and text[i].lower()=='q' and text[i+1]=="'":
                opener=text[i+2]; closer={'[':']','(':')','{':'}','<':'>'}.get(opener,opener)
                j=text.find(closer+"'",i+3)
                if j<0: raise ValueError('查询 SQL 存在未闭合的 q 引用')
                for k in range(i,j+2): mask[k]=' '
                i=j+2; continue
            if text[i] in ("'",'"'):
                quote=text[i]; start=i; i+=1
                while i<len(text):
                    if text[i]==quote:
                        if i+1<len(text) and text[i+1]==quote: i+=2; continue
                        i+=1; break
                    i+=1
                else: raise ValueError('查询 SQL 存在未闭合的引号')
                for k in range(start,i): mask[k]=' '
                continue
            i+=1
        plain=''.join(mask)
        if not re.match(r'^\s*(SELECT|WITH)\b',plain,re.I): raise ValueError('查询 SQL 须以 SELECT 或 WITH 开始；INSERT INTO 和外层过程语法由工具生成')
        semis=[i for i,c in enumerate(plain) if c==';']
        if semis:
            if len(semis)!=1 or plain[semis[0]+1:].strip(): raise ValueError('查询 SQL 只能有一条 SELECT/WITH，不允许多个语句')
            pos=semis[0]; text=text[:pos]+text[pos+1:]
        return text
    def post_make_procedure(context,name,mode,columns,content,declarations,commit_work,replace):
        name=post_name(name,'Procedure 名称'); owner=context['owner']; full=q(owner)+'.'+q(name)
        if mode=='插入查询结果（INSERT ... SELECT）':
            available=[m['name'] for m in context['meta'] if m['editable']]
            if not columns or len(set(columns))!=len(columns) or any(c not in available for c in columns): raise ValueError('请至少选择一个有效且不重复的目标字段')
            fragment=post_select_piece(content)
            body='INSERT INTO '+q(context.get('table_owner',owner))+'.'+q(context['table'])+' ('+', '.join(q(c) for c in columns)+')\n'+fragment+'\n;'
        else: body=post_sql_piece(content,'过程执行内容')
        declarations=declarations.strip()
        if declarations: declarations=post_sql_piece(declarations,'变量声明')
        # 只创建过程，绝不自动调用；事务控制由用户明确选择。
        lines=[('CREATE OR REPLACE PROCEDURE ' if replace else 'CREATE PROCEDURE ')+full,
               'AUTHID DEFINER','AS',task_marker(context.get('table_owner',owner),context['table'])]
        if declarations: lines.append(declarations)
        lines+=['BEGIN',body]
        if commit_work: lines+=['  COMMIT;','EXCEPTION','  WHEN OTHERS THEN','    ROLLBACK;','    RAISE;']
        lines+=['END '+q(name)+';']
        return {'owner':owner,'name':name,'full':full,'sql':'\n'.join(lines),'replace':replace,'table_owner':context.get('table_owner',owner),'table_name':context['table'],'association_ack':context.get('association_ack',False),'insert_mode':mode=='插入查询结果（INSERT ... SELECT）'}
    def post_object(owner,name):
        return query('SELECT OBJECT_TYPE, STATUS FROM ALL_OBJECTS WHERE OWNER=:o AND OBJECT_NAME=:n AND SUBOBJECT_NAME IS NULL',{'o':owner,'n':name})
    def post_procedure_check(plan):
        task_no_procedure(plan)
        objects=post_object(plan['owner'],plan['name'])
        if objects and (not plan['replace'] or any(t!='PROCEDURE' or status!='INVALID' for t,status in objects)):
            raise ValueError('已有同名有效/其他类型对象，禁止覆盖；仅允许明确修复同名 INVALID Procedure')
        need='CREATE PROCEDURE' if plan['owner']==S.get('login') else 'CREATE ANY PROCEDURE'
        privileges={r[0] for r in query('SELECT PRIVILEGE FROM SESSION_PRIVS')}
        if need not in privileges: raise ValueError('当前账号缺少 '+need+'，请联系 DBA')
    def post_compilation(owner,name):
        objects=post_object(owner,name)
        status=next((status for kind,status in objects if kind=='PROCEDURE'),None)
        errors=query("SELECT LINE,POSITION,TEXT FROM ALL_ERRORS WHERE OWNER=:o AND NAME=:n AND TYPE='PROCEDURE' AND ATTRIBUTE='ERROR' ORDER BY SEQUENCE",{'o':owner,'n':name})
        return status,errors
    def post_procedure_panel(context,scope):
        st.subheader('创建存储过程 - Procedure（可选）')
        st.caption('通用的无参数独立 Procedure 模板；自动生成 CREATE、AUTHID DEFINER、AS、BEGIN、END。只创建和编译，不运行过程。')
        record=context.get('procedure_result')
        if record:
            (st.success if record['ok'] else st.error)(record['message'])
            if record.get('errors'): st.dataframe(pd.DataFrame(record['errors'],columns=['代码行','列位置','编译错误']),hide_index=True)
        pname=st.text_input('Procedure 名称（英文，自动转大写）',value=('P_'+context['table'])[:30],key=scope+'_pname')
        mode=st.selectbox('Procedure 模板类型',['插入查询结果（INSERT ... SELECT）','自定义 SQL / PL/SQL（固定外层模板）'],key=scope+'_pmode')
        declarations=st.text_area('变量声明（可选，仅填写 AS 与 BEGIN 之间的声明）',key=scope+'_pdecl',height=80,help='例如 v_count NUMBER := 0;。不要粘贴 CREATE、AS 或外层 BEGIN/END。')
        columns=[]
        if mode.startswith('插入'):
            fields=[m['name'] for m in context['meta'] if m['editable']]
            columns=st.multiselect('INSERT 目标字段（按此顺序对应查询结果）',fields,default=fields,key=scope+'_pcols')
            seed='-- 无数据示例：请改成实际来源表和业务查询。\nSELECT '+', '.join('NULL AS '+q(n) for n in columns)+'\nFROM DUAL\nWHERE 1 = 0'
            content=st.text_area('自定义查询 SQL（SELECT / WITH；不填写 INSERT INTO）',value=seed,height=240,key=scope+'_pquery_'+hashlib.sha256(repr(columns).encode()).hexdigest())
            st.info('工具只固定 INSERT 的目标表和目标列，不会自动推断来源表、关联条件或增量规则。查询结果列数、顺序和类型须与目标字段对应；如需避免重复数据，请在业务查询中设计完整规则。')
        else:
            content=st.text_area('自定义过程执行内容（仅 BEGIN 与 END 之间的业务语句）',value='-- 在这里填写业务 SQL / PL/SQL，每条语句以分号结束。\nNULL;',height=240,key=scope+'_pbody')
        commit_work=st.checkbox('过程成功时 COMMIT；异常时 ROLLBACK 并重新抛出（影响调用会话事务）',value=True,key=scope+'_pcommit')
        replace=st.checkbox('修复同名 INVALID Procedure（须无 Job；不覆盖有效流程）',value=False,key=scope+'_preplace')
        st.warning('预填示例为空操作/空结果，须替换为自己的业务逻辑。创建 Procedure 是 DDL，不能回滚；编译失败可能保留 INVALID 对象。仅允许无 Job 的同名 INVALID 过程修复；已有有效流程禁止覆盖。静态 SQL 引用其他 Schema 时通常需要对象权限直接授予过程所有者，不能只依赖角色。')
        signature=(context['token'],context['owner'],context.get('table_owner'),context.get('association_ack',False),pname,mode,tuple(columns),content,declarations,commit_work,replace)
        if S.get('post_procedure_plan',{}).get('signature')!=signature: S.pop('post_procedure_plan',None)
        if st.button('校验并预览 Procedure SQL',key=scope+'_ppreview'):
            try:
                plan=post_make_procedure(context,pname,mode,columns,content,declarations,commit_work,replace)
                post_procedure_check(plan); plan['signature']=signature; S.post_procedure_plan=plan
            except Exception as e: st.error('Procedure 校验失败：'+str(e))
        plan=S.get('post_procedure_plan')
        if not plan: return
        st.code(plan['sql'],language='sql')
        st.download_button('下载 Procedure SQL 模板',(plan['sql']+'\n/\n').encode('utf-8'),plan['name']+'.sql','application/sql',key=scope+'_pdownload')
        sig=hashlib.sha256(repr(signature).encode()).hexdigest()
        typed=st.text_input('输入 Procedure 完整名称以确认：'+plan['full'].replace('"',''),key=scope+'_pconfirm_'+sig)
        approved=st.checkbox('确认业务代码、DDL 和事务风险，仅创建，不立即执行',key=scope+'_papprove_'+sig)
        if st.button('创建 Procedure（不运行）',type='primary',key=scope+'_pcreate',disabled=not (approved and typed.strip()==plan['full'].replace('"',''))):
            attempted=False
            try:
                post_procedure_check(plan); S.conn.rollback()
                attempted=True
                S.setdefault('task_procedure_registry',{})[(plan['owner'],plan['name'])]=(plan['table_owner'],plan['table_name'])
                with S.conn.cursor() as c: c.execute(plan['sql'])
                status,errors=post_compilation(plan['owner'],plan['name'])
                good=status=='VALID' and not errors
                context['procedure_result']={'ok':good,'owner':plan['owner'],'name':plan['name'],'sql':plan['sql'],'errors':errors,
                    'message':('Procedure 已创建并编译有效，尚未运行：' if good else 'Procedure 未编译有效，可能已保留 INVALID 对象；修正后选择修复同名 INVALID 过程：')+plan['full'].replace('"','')}
                S.pop('post_procedure_plan',None); S.pop('post_job_plan',None); st.rerun()
            except Exception as e:
                errors=[]; status=None
                if attempted:
                    try: status,errors=post_compilation(plan['owner'],plan['name'])
                    except Exception: pass
                context['procedure_result']={'ok':False,'owner':plan['owner'],'name':plan['name'],'sql':plan['sql'],'errors':errors,
                    'message':'Procedure 创建未确认成功：'+str(e)+('。DDL 可能已生效，请检查对象状态；不会自动删除或回滚。' if attempted else '')}
                S.pop('post_procedure_plan',None)
                st.error(context['procedure_result']['message'])
                if errors: st.dataframe(pd.DataFrame(errors,columns=['代码行','列位置','编译错误']),hide_index=True)
    def post_calendar(kind,interval,run_time,weekdays,custom):
        interval=int(interval)
        if not 1<=interval<=99: raise ValueError('执行间隔须在 1–99 之间')
        at=f';BYHOUR={run_time.hour};BYMINUTE={run_time.minute};BYSECOND={run_time.second}'
        if kind=='每天固定时刻': return f'FREQ=DAILY;INTERVAL={interval}'+at
        if kind=='每周固定日期':
            if not weekdays: raise ValueError('每周计划须至少选择一个星期')
            if any(x not in ['MON','TUE','WED','THU','FRI','SAT','SUN'] for x in weekdays): raise ValueError('星期值无效')
            return f'FREQ=WEEKLY;INTERVAL={interval};BYDAY='+','.join(weekdays)+at
        if kind=='每 N 小时': return f'FREQ=HOURLY;INTERVAL={interval}'
        if kind=='每 N 分钟': return f'FREQ=MINUTELY;INTERVAL={interval}'
        custom=custom.strip()
        if not custom or len(custom)>4000: raise ValueError('自定义日历表达式须非空且不超过 4000 字符')
        return custom
    def post_timestamp(start_text,timezone):
        import re
        start_text=start_text.strip(); timezone=timezone.strip()
        if not re.fullmatch(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}',start_text): raise ValueError('首次执行时间请填写 YYYY-MM-DD HH:MM:SS')
        datetime.datetime.strptime(start_text,'%Y-%m-%d %H:%M:%S')
        if not timezone or len(timezone)>100 or not re.fullmatch(r'[A-Za-z0-9_+:/.-]+',timezone): raise ValueError('时区请使用数据库支持的地区名或偏移，如 Asia/Shanghai 或 +08:00')
        fmt='YYYY-MM-DD HH24:MI:SS '+('TZH:TZM' if re.fullmatch(r'[+-]\d{2}:\d{2}',timezone) else 'TZR')
        return start_text+' '+timezone,fmt
    def post_calendar_preview(stamp,fmt,calendar,future_only=True):
        # 交给 Oracle 解释时区/夏令时与 Scheduler 日历，不用 Python 猜测运行时间。
        block='DECLARE\n  v_start TIMESTAMP WITH TIME ZONE := TO_TIMESTAMP_TZ(:stamp,:fmt);\n  v_after TIMESTAMP WITH TIME ZONE;\n  v_next TIMESTAMP WITH TIME ZONE;\nBEGIN\n'
        if future_only: block+="  IF v_start <= SYSTIMESTAMP THEN RAISE_APPLICATION_ERROR(-20001, 'Start date must be in the future'); END IF;\n"
        block+="  v_after := v_start - INTERVAL '1' SECOND;\n  IF v_after < SYSTIMESTAMP THEN v_after := SYSTIMESTAMP; END IF;\n"
        for index in range(1,6):
            block+='  DBMS_SCHEDULER.EVALUATE_CALENDAR_STRING(calendar_string => :calendar, start_date => v_start, return_date_after => v_after, next_run_date => v_next);\n'
            block+="  IF v_next IS NULL THEN RAISE_APPLICATION_ERROR(-20002, 'No future run date'); END IF;\n"
            block+=f"  :out{index} := TO_CHAR(v_next, 'YYYY-MM-DD HH24:MI:SS TZR TZH:TZM');\n  v_after := v_next;\n"
        block+='END;'
        with S.conn.cursor() as c:
            binds={'stamp':stamp,'fmt':fmt,'calendar':calendar}
            outputs=[c.var(str,size=200) for _ in range(5)]
            for i,v in enumerate(outputs,1): binds[f'out{i}']=v
            c.execute(block,binds)
            return [v.getvalue() for v in outputs]
    def post_job_check(owner,name,procedure,procedure_owner=None):
        procedure_owner=procedure_owner or owner
        task_no_job(procedure_owner,procedure)
        name=post_name(name,'Job 名称')
        # 无参、有效、独立过程；不把函数/包/带参数过程误当成可调度对象。
        objects=post_object(procedure_owner,procedure)
        if not any(t=='PROCEDURE' and status=='VALID' for t,status in objects): raise ValueError('目标 Procedure 不存在或不是 VALID')
        args=query('SELECT COUNT(*) FROM ALL_ARGUMENTS WHERE OWNER=:o AND OBJECT_NAME=:n AND PACKAGE_NAME IS NULL AND POSITION>0 AND DATA_LEVEL=0',{'o':procedure_owner,'n':procedure})[0][0]
        if args: raise ValueError('当前 Job 模板仅支持无参数独立 Procedure；不能选择带参数过程')
        existing=query('SELECT COUNT(*) FROM ALL_SCHEDULER_JOBS WHERE OWNER=:o AND JOB_NAME=:n',{'o':owner,'n':name})[0][0]
        if existing or post_object(owner,name): raise ValueError('已有同名 Job/对象，禁止覆盖或自动删除')
        if not task_direct_priv(owner,procedure_owner,procedure,'EXECUTE'): raise ValueError('Job 所有者未确认具备所选 Procedure 的直接 EXECUTE 权限；请由 DBA 授权')
        needed='CREATE JOB' if owner==S.get('login') else 'CREATE ANY JOB'
        privileges={r[0] for r in query('SELECT PRIVILEGE FROM SESSION_PRIVS')}
        if needed not in privileges: raise ValueError('当前账号缺少 '+needed+'，请联系 DBA')
    def post_make_job(owner,name,procedure,stamp,fmt,calendar,comments,enable,procedure_owner=None):
        name=post_name(name,'Job 名称')
        if not isinstance(procedure,str) or not procedure or '\x00' in procedure: raise ValueError('Procedure 名称无效')
        procedure_owner=procedure_owner or owner
        jobfull=q(owner)+'.'+q(name); pfull=q(procedure_owner)+'.'+q(procedure)
        sql='\n'.join(['DECLARE','  v_start TIMESTAMP WITH TIME ZONE := TO_TIMESTAMP_TZ('+post_literal(stamp)+', '+post_literal(fmt)+');','BEGIN',
            "  IF v_start <= SYSTIMESTAMP THEN RAISE_APPLICATION_ERROR(-20001, 'Start date must be in the future'); END IF;",
            '  DBMS_SCHEDULER.CREATE_JOB(',
            '    job_name => '+post_literal(jobfull)+',',
            "    job_type => 'STORED_PROCEDURE',",
            '    job_action => '+post_literal(pfull)+',',
            '    number_of_arguments => 0,','    start_date => v_start,',
            '    repeat_interval => '+post_literal(calendar)+',',
            '    enabled => FALSE,','    auto_drop => FALSE,',
            '    comments => '+post_literal(comments)+');','END;'])
        enablesql='\n'.join(['DECLARE', '  v_start TIMESTAMP WITH TIME ZONE := TO_TIMESTAMP_TZ('+post_literal(stamp)+', '+post_literal(fmt)+');', 'BEGIN', "  IF v_start <= SYSTIMESTAMP THEN RAISE_APPLICATION_ERROR(-20001, 'Start date must be in the future'); END IF;", '  DBMS_SCHEDULER.ENABLE('+post_literal(jobfull)+');', 'END;'])
        return {'owner':owner,'name':name,'full':jobfull,'procedure':procedure,'procedure_owner':procedure_owner,'stamp':stamp,'fmt':fmt,'calendar':calendar,'sql':sql,'enable':enable,'enable_sql':enablesql}
    def post_job_state(owner,name):
        rows=query("SELECT ENABLED,STATE,JOB_TYPE,JOB_ACTION,REPEAT_INTERVAL,TO_CHAR(START_DATE,'YYYY-MM-DD HH24:MI:SS TZR TZH:TZM'),TO_CHAR(NEXT_RUN_DATE,'YYYY-MM-DD HH24:MI:SS TZR TZH:TZM'),RUN_COUNT,FAILURE_COUNT FROM ALL_SCHEDULER_JOBS WHERE OWNER=:o AND JOB_NAME=:n",{'o':owner,'n':name})
        return rows[0] if rows else None
    def post_job_matches(state,plan):
        return bool(state and state[2]=='STORED_PROCEDURE' and state[3]==q(plan.get('procedure_owner',plan['owner']))+'.'+q(plan['procedure']) and state[4]==plan['calendar'])
    def post_create_job(plan):
        # CREATE_JOB / ENABLE 不视为可回滚事务；先创建停用对象并核对，再按用户选择启用。
        created=False; phase='创建前校验'
        try:
            post_job_check(plan['owner'],plan['name'],plan['procedure'],plan.get('procedure_owner'))
            post_calendar_preview(plan['stamp'],plan['fmt'],plan['calendar'])
            S.conn.rollback(); phase='CREATE_JOB（停用）'
            with S.conn.cursor() as c: c.execute(plan['sql'])
            created=True
            state=post_job_state(plan['owner'],plan['name'])
            if not post_job_matches(state,plan) or state[0]!='FALSE': raise ValueError('创建后读回 Job 配置与预期不一致，停止启用')
            if plan['enable']:
                phase='ENABLE（按计划启用）'
                post_calendar_preview(plan['stamp'],plan['fmt'],plan['calendar'])
                with S.conn.cursor() as c: c.execute(plan['enable_sql'])
                state=post_job_state(plan['owner'],plan['name'])
                if not post_job_matches(state,plan) or state[0]!='TRUE': raise ValueError('未能确认 Job 已启用，请查询实际状态')
            return {'ok':True,'owner':plan['owner'],'name':plan['name'],'plan':plan,'state':state,
                'message':'Job 已创建'+('并按计划启用（不是立即运行）。' if plan['enable'] else '，保持停用，尚不执行。')+plan['full'].replace('"','')}
        except Exception as e:
            state=None
            try: state=post_job_state(plan['owner'],plan['name'])
            except Exception: pass
            return {'ok':False,'owner':plan['owner'],'name':plan['name'],'plan':plan,'state':state,
                'message':'Job 操作未确认成功；阶段：'+phase+'；'+str(e)+('。对象可能已存在，请核对状态，未自动删除/回滚。' if created or phase!='创建前校验' else '')}
    def post_show_job_record(context,scope):
        record=context.get('job_result')
        if not record: return
        (st.success if record['ok'] else st.error)(record['message'])
        state=record.get('state')
        headers=['启用','状态','类型','过程','重复计划','首次时间','下次时间','运行次数','失败次数']
        if state: st.dataframe(pd.DataFrame([state],columns=headers),hide_index=True)
        if st.button('刷新 Job 状态与最近运行记录',key=scope+'_jrefresh'):
            try:
                record['state']=post_job_state(record['owner'],record['name'])
                if record['state']: st.dataframe(pd.DataFrame([record['state']],columns=headers),hide_index=True)
                runs=query("SELECT * FROM (SELECT TO_CHAR(LOG_DATE,'YYYY-MM-DD HH24:MI:SS TZR TZH:TZM'),STATUS,ERROR#,ADDITIONAL_INFO FROM ALL_SCHEDULER_JOB_RUN_DETAILS WHERE OWNER=:o AND JOB_NAME=:n ORDER BY LOG_DATE DESC) WHERE ROWNUM<=10",{'o':record['owner'],'n':record['name']})
                if runs: st.dataframe(pd.DataFrame(runs,columns=['记录时间','执行状态','错误码','补充信息']),hide_index=True)
                else: st.info('暂无可见运行记录。创建/启用成功不等于过程业务逻辑运行成功。')
            except Exception as e: st.error('无法读取 Job 状态/记录：'+str(e))
        if state and state[0]=='FALSE' and record.get('plan'):
            plan=record['plan']; approved=st.checkbox('确认启用刚创建的 Job（必须仍有有效的未来首次时间）',key=scope+'_enable_ok')
            if st.button('启用刚创建的 Job（不立即运行）',key=scope+'_enable_existing',disabled=not approved):
                try:
                    current=post_job_state(plan['owner'],plan['name'])
                    if not post_job_matches(current,plan) or current[0]!='FALSE': raise ValueError('对象配置已变化或已启用，请刷新核对')
                    post_calendar_preview(plan['stamp'],plan['fmt'],plan['calendar'])
                    with S.conn.cursor() as c: c.execute(plan['enable_sql'])
                    record['state']=post_job_state(plan['owner'],plan['name'])
                    if not post_job_matches(record['state'],plan) or record['state'][0]!='TRUE': raise ValueError('启用结果未确认')
                    record['ok']=True; record['message']='Job 已按计划启用，不是立即执行。'; st.rerun()
                except Exception as e: st.error('启用未确认成功：'+str(e)+'。请查询实际状态；若首次时间已过，请联系 DBA 调整计划。')
    def post_job_panel(context,scope):
        st.subheader('创建定时任务 - Job（可选）')
        st.caption('采用 DBMS_SCHEDULER；通用无参数 Procedure 调用模板。创建时固定停用，核对后才按用户选择启用；不硬编码 Job 编号、不立即调用业务过程。')
        post_show_job_record(context,scope)
        method=st.selectbox('Procedure 关联选择方式',['目标表的已检出关联 Procedure','手动选择已有 Procedure（动态 SQL 等需人工确认）'],key=scope+'_jmethod')
        try:
            if method.startswith('目标表'):
                pairs=[(item['Schema'],item['Procedure']) for item in task_table_procedures(context.get('table_owner',context['owner']),context['table']) if item['状态']=='VALID']
            else:
                schemas=S.get('schemas',[context['owner']])
                chosen=st.selectbox('已有 Procedure 所属 Schema',schemas,index=schemas.index(context['owner']) if context['owner'] in schemas else 0,key=scope+'_existing_pschema')
                rows=query("SELECT O.OBJECT_NAME FROM ALL_OBJECTS O WHERE O.OWNER=:o AND O.OBJECT_TYPE='PROCEDURE' AND O.STATUS='VALID' AND O.SUBOBJECT_NAME IS NULL AND NOT EXISTS (SELECT 1 FROM ALL_ARGUMENTS A WHERE A.OWNER=O.OWNER AND A.OBJECT_NAME=O.OBJECT_NAME AND A.PACKAGE_NAME IS NULL AND A.POSITION>0 AND A.DATA_LEVEL=0) ORDER BY O.OBJECT_NAME",{'o':chosen})
                pairs=[(chosen,r[0]) for r in rows]
            available=[]; existing_jobs=[]
            for po,pn in sorted(set(pairs)):
                args=query('SELECT COUNT(*) FROM ALL_ARGUMENTS WHERE OWNER=:o AND OBJECT_NAME=:n AND PACKAGE_NAME IS NULL AND POSITION>0 AND DATA_LEVEL=0',{'o':po,'n':pn})[0][0]
                if args:continue
                linked,issues=task_procedure_jobs(po,pn)
                if issues:raise ValueError('关联检查不完整：'+'；'.join(issues[:5]))
                if linked:
                    for row in linked:existing_jobs.append(dict(row,Procedure=po+'.'+pn))
                else:available.append((po,pn))
            if existing_jobs:
                st.info('以下已有 Job 的 Procedure 不可用于新建重复任务（停用任务也算）：');st.dataframe(pd.DataFrame(existing_jobs),hide_index=True)
            if not available:st.info('没有可用的有效无参数 Procedure：可能尚未创建、存在参数、或已有 Job。需要时可人工选择动态 SQL 关联的已有过程。');S.pop('post_job_plan',None);return
        except Exception as e:st.error('检查可调度 Procedure / Job 失败：'+str(e));S.pop('post_job_plan',None);return
        labels=[po+'.'+pn for po,pn in available]
        last_record=context.get('procedure_result',{});last=last_record.get('owner',context['owner'])+'.'+last_record.get('name','')
        selected=st.selectbox('Job 调用的 Procedure（仅显示没有 Job 的有效过程）',labels,index=labels.index(last) if last in labels else 0,key=scope+'_jproc_'+hashlib.sha256(repr(available).encode()).hexdigest())
        procedure_owner,procedure=available[labels.index(selected)]
        manual_ok=True
        if method.startswith('手动'):
            manual_ok=st.checkbox('确认所选 Procedure 的业务逻辑确实服务当前目标表，且已核对动态/不可见任务无重复',value=False,key=scope+'_manual_relation_'+hashlib.sha256(selected.encode()).hexdigest())
        schemas=S.get('schemas',[procedure_owner])
        if procedure_owner not in schemas:schemas=sorted(set(schemas)|{procedure_owner})
        job_owner=st.selectbox('创建 Job 的 Schema（可与 Procedure Schema 不同）',schemas,index=schemas.index(procedure_owner),key=scope+'_job_schema_'+hashlib.sha256(selected.encode()).hexdigest())
        jname=st.text_input('Job 名称（英文，自动转大写）',value=('JOB_'+context['table'])[:30],key=scope+'_jname')
        if 'clock_seed' not in context:
            try:
                zone,current=query("SELECT SESSIONTIMEZONE, TO_CHAR(CURRENT_TIMESTAMP,'YYYY-MM-DD HH24:MI:SS') FROM DUAL")[0]
                now=datetime.datetime.strptime(current,'%Y-%m-%d %H:%M:%S')
                context['clock_seed']={'timezone':zone,'date':(now+datetime.timedelta(days=1)).strftime('%Y-%m-%d')}
            except Exception as e: st.error('读取数据库会话时区/时间失败：'+str(e)); return
        timezone=st.text_input('调度时区（地区名或偏移）',value=context['clock_seed']['timezone'],key=scope+'_jtz')
        start_text=st.text_input('首次执行时间 YYYY-MM-DD HH:MM:SS（所选时区，须在未来）',value=context['clock_seed']['date']+' 21:30:00',key=scope+'_jstart')
        kind=st.selectbox('重复执行计划',['每天固定时刻','每周固定日期','每 N 小时','每 N 分钟','自定义 Scheduler 日历'],key=scope+'_jkind')
        interval=int(st.number_input('间隔 N',1,99,1,key=scope+'_jinterval'))
        at=datetime.time(21,30); weekdays=[]; custom=''
        if kind in ['每天固定时刻','每周固定日期']: at=st.time_input('每天/每周的执行时刻（所选时区）',value=at,key=scope+'_jtime')
        if kind=='每周固定日期': weekdays=st.multiselect('星期（可多选）',['MON','TUE','WED','THU','FRI','SAT','SUN'],default=['MON'],key=scope+'_jweek')
        if kind=='自定义 Scheduler 日历': custom=st.text_area('自定义 repeat_interval（日历语法，不是 SQL）',value='FREQ=DAILY;BYHOUR=21;BYMINUTE=30;BYSECOND=0',key=scope+'_jcustom')
        comments=st.text_input('Job 说明（可选）',value='Scheduled procedure for '+context.get('table_owner',context['owner'])+'.'+context['table'],key=scope+'_jcomments')
        enable=st.checkbox('创建后按计划启用 Job（默认不勾选；不立即运行）',value=False,key=scope+'_jactivate')
        st.warning('必须确保 Procedure 自己的增量/去重、COMMIT、异常及权限策略正确。启用后数据库会按计划自动写入；避免重复 Job 调用同一过程造成重复数据。时区/夏令时按 Oracle 日历解释。过程和 Job 创建是独立步骤，失败不会撤销已建表或已创建对象。')
        signature=(context['token'],context.get('association_ack',False),job_owner,procedure_owner,manual_ok,jname,procedure,timezone,start_text,kind,interval,str(at),tuple(weekdays),custom,comments,enable)
        if S.get('post_job_plan',{}).get('signature')!=signature: S.pop('post_job_plan',None)
        if st.button('校验并预览 Job SQL / 未来 5 次时间',key=scope+'_jpreview'):
            try:
                if not manual_ok:raise ValueError('请确认手动选择 Procedure 与目标表的关联')
                stamp,fmt=post_timestamp(start_text,timezone)
                calendar=post_calendar(kind,interval,at,weekdays,custom)
                if len(comments)>4000: raise ValueError('Job 说明最多 4000 字符')
                plan=post_make_job(job_owner,jname,procedure,stamp,fmt,calendar,comments,enable,procedure_owner)
                post_job_check(plan['owner'],plan['name'],plan['procedure'],plan.get('procedure_owner'))
                plan['next_runs']=post_calendar_preview(stamp,fmt,calendar); plan['signature']=signature; S.post_job_plan=plan
            except Exception as e: st.error('Job 校验失败：'+str(e))
        plan=S.get('post_job_plan')
        if not plan: return
        st.code(plan['sql'],language='sql')
        if plan['enable']: st.code('-- 创建停用对象并核对后，另执行以下启用语句：\n'+plan['enable_sql'],language='sql')
        st.dataframe(pd.DataFrame({'预计未来执行时间（数据库计算）':plan['next_runs']}),hide_index=True)
        sqlfile=plan['sql']+'\n/\n'+(plan['enable_sql']+'\n/\n' if plan['enable'] else '-- 当前选择：保持停用，不执行 ENABLE。\n')
        st.download_button('下载 Job SQL 模板',sqlfile.encode('utf-8'),plan['name']+'.sql','application/sql',key=scope+'_jdownload')
        sig=hashlib.sha256(repr(signature).encode()).hexdigest()
        typed=st.text_input('输入 Job 完整名称以确认：'+plan['full'].replace('"',''),key=scope+'_jconfirm_'+sig)
        approved=st.checkbox('已核对 Procedure、时区、未来执行时间及自动运行风险',key=scope+'_japprove_'+sig)
        if st.button('创建 Job'+('并按计划启用' if enable else '（保持停用）'),type='primary',key=scope+'_jcreate',disabled=not (approved and typed.strip()==plan['full'].replace('"',''))):
            context['job_result']=post_create_job(plan); S.pop('post_job_plan',None); st.rerun()

    def task_catalog(all_view):
        # 只使用白名单字典视图。无 DBA 可见性时使用 ALL_*，不把查询异常当作“没有对象”。
        allowed={'ALL_DEPENDENCIES','ALL_SOURCE','ALL_SCHEDULER_JOBS','ALL_SCHEDULER_PROGRAMS','ALL_SCHEDULER_CHAIN_STEPS','ALL_JOBS','ALL_TAB_PRIVS'}
        if all_view not in allowed: raise ValueError('未知字典视图')
        cache=S.setdefault('task_catalog_cache',{})
        if all_view in cache: return cache[all_view]
        dba='DBA_'+all_view[4:]
        try:
            query('SELECT 1 FROM '+dba+' WHERE ROWNUM<=1'); chosen=dba
        except oracledb.DatabaseError as e:
            detail=e.args[0] if e.args else None
            if getattr(detail,'code',None) not in (942,1031): raise
            query('SELECT 1 FROM '+all_view+' WHERE ROWNUM<=1'); chosen=all_view
        cache[all_view]=chosen
        return chosen
    def task_rows(sql,binds=None,maximum=20000):
        rows=query('SELECT * FROM ('+sql+') WHERE ROWNUM<=:task_cap',dict(binds or {},task_cap=maximum+1))
        if len(rows)>maximum: raise ValueError('关联检查结果超出安全规模；请联系 DBA 细化检查，不能据此认定不存在关联')
        return rows
    def task_marker(owner,table):
        import base64,json
        payload=json.dumps([owner,table],ensure_ascii=True,separators=(',',':')).encode('utf-8')
        return '-- ORACLE_TABLE_TASK_V1:'+base64.urlsafe_b64encode(payload).decode('ascii')+':END'
    def task_reverse(owner,name,kind='TABLE'):
        view=task_catalog('ALL_DEPENDENCIES')
        pending={(owner,name,kind)}; seen=set(); found={}
        for depth in range(25):
            frontier=pending-seen
            if not frontier: return found
            if len(seen)+len(frontier)>2000: raise ValueError('依赖链对象过多，关联检查未完成；请联系 DBA')
            seen.update(frontier); pending=set(); items=sorted(frontier)
            for start in range(0,len(items),150):
                predicates=[]; binds={}
                for i,(o,n,t) in enumerate(items[start:start+150]):
                    predicates.append(f'(REFERENCED_OWNER=:o{i} AND REFERENCED_NAME=:n{i} AND REFERENCED_TYPE=:t{i})')
                    binds.update({f'o{i}':o,f'n{i}':n,f't{i}':t})
                rows=task_rows('SELECT OWNER,NAME,TYPE FROM '+view+' WHERE REFERENCED_LINK_NAME IS NULL AND ('+' OR '.join(predicates)+')',binds,5000)
                for o,n,t in rows:
                    key=(o,n,t); found[key]='直接依赖' if depth==0 else '间接依赖'
                    pending.add(key)
                    if t=='PACKAGE BODY': pending.add((o,n,'PACKAGE'))
        if pending-seen: raise ValueError('依赖链超过 25 层，不能确认无关联；请联系 DBA')
        return found
    def task_table_procedures(owner,table):
        refs=task_reverse(owner,table)
        candidates={(o,n):why for (o,n,t),why in refs.items() if t=='PROCEDURE'}
        view=task_catalog('ALL_SOURCE'); marker=task_marker(owner,table)
        for o,n in task_rows('SELECT DISTINCT OWNER,NAME FROM '+view+" WHERE TYPE='PROCEDURE' AND INSTR(TEXT,:marker)>0",{'marker':marker},5000):
            candidates[(o,n)]='工具记录的目标表关联'
        for pair,target in S.get('task_procedure_registry',{}).items():
            if target==(owner,table) and pair not in candidates: candidates[pair]='本会话创建记录'
        result=[]
        for (o,n),why in sorted(candidates.items()):
            objects=post_object(o,n)
            status=next((status for typ_,status in objects if typ_=='PROCEDURE'),None)
            # DBA_DEPENDENCIES 可见但 ALL_OBJECTS 不可见时仍视为已有，不能以不可见为由新增。
            if status is None:
                if why=='本会话创建记录': continue
                status='当前账号不可读取状态'
            result.append({'Schema':o,'Procedure':n,'状态':status,'关联依据':why})
        return result
    def task_tokens(text):
        # 去掉注释、字符串字面量及 q 引用，保留双引号标识符；避免名称出现在日志文字中造成误判。
        import re
        text=str(text or ''); out=[]; i=0
        while i<len(text):
            if text.startswith('--',i):
                j=text.find('\n',i); i=len(text) if j<0 else j; continue
            if text.startswith('/*',i):
                j=text.find('*/',i+2); i=len(text) if j<0 else j+2; continue
            if i+2<len(text) and text[i].lower()=='q' and text[i+1]=="'":
                close={'[':']','(':')','{':'}','<':'>'}.get(text[i+2],text[i+2]);j=text.find(close+"'",i+3);i=len(text) if j<0 else j+2;continue
            if text[i]=="'":
                i+=1
                while i<len(text):
                    if text[i]=="'":
                        if i+1<len(text) and text[i+1]=="'": i+=2;continue
                        i+=1;break
                    i+=1
                continue
            match=re.match(r'"(?:""|[^"])*"|[A-Za-z][A-Za-z0-9_$#]*|\.',text[i:])
            if match:
                token=match.group();out.append(token[1:-1].replace('""','"') if token.startswith('"') else token.upper());i+=len(token)
            else:i+=1
        return out
    def task_calls(action,default_owner,owner,name,package=False):
        tokens=task_tokens(action)
        for i,token in enumerate(tokens):
            prev=tokens[i-1] if i else None
            if token==owner and i+2<len(tokens) and tokens[i+1]=='.' and tokens[i+2]==name and prev!='.':
                if package or i+3==len(tokens) or tokens[i+3]!='.': return True
            if token==name and default_owner==owner and prev!='.':
                if package or i+1==len(tokens) or tokens[i+1]!='.': return True
        return False
    def task_qualified(action,default_owner):
        tokens=task_tokens(action)
        if len(tokens)==1:return (default_owner,tokens[0])
        if len(tokens)==3 and tokens[1]=='.':return (tokens[0],tokens[2])
        return None
    def task_procedure_jobs(owner,name):
        # 同时检查所有可见 Schema 的 Scheduler（含 Program/Chain）和旧 DBMS_JOB；停用任务也算已有。
        related=task_reverse(owner,name,'PROCEDURE')
        targets={(owner,name,False)}
        for o,n,t in related:
            if t=='PROCEDURE':targets.add((o,n,False))
            elif t in ('PACKAGE','PACKAGE BODY'):targets.add((o,n,True))
        jobs_view=task_catalog('ALL_SCHEDULER_JOBS')
        jobs=task_rows('SELECT OWNER,JOB_NAME,JOB_TYPE,JOB_ACTION,PROGRAM_OWNER,PROGRAM_NAME,ENABLED,STATE FROM '+jobs_view)
        programs={}; chains={}; warnings=[]
        if any(row[5] for row in jobs):
            view=task_catalog('ALL_SCHEDULER_PROGRAMS')
            programs={(o,n):(typ_,action) for o,n,typ_,action in task_rows('SELECT OWNER,PROGRAM_NAME,PROGRAM_TYPE,PROGRAM_ACTION FROM '+view)}
        if any(row[2]=='CHAIN' for row in jobs):
            view=task_catalog('ALL_SCHEDULER_CHAIN_STEPS')
            steps=task_rows('SELECT OWNER,CHAIN_NAME,STEP_TYPE,PROGRAM_OWNER,PROGRAM_NAME FROM '+view)
            for o,n,t,po,pn in steps:chains.setdefault((o,n),[]).append((t,po,pn))
            if not programs:
                view=task_catalog('ALL_SCHEDULER_PROGRAMS')
                programs={(o,n):(typ_,action) for o,n,typ_,action in task_rows('SELECT OWNER,PROGRAM_NAME,PROGRAM_TYPE,PROGRAM_ACTION FROM '+view)}
        def action_matches(action,default_owner):
            return any(task_calls(action,default_owner,o,n,pkg) for o,n,pkg in targets)
        def program_matches(pair):
            value=programs.get(pair)
            if value is None:
                warnings.append('存在不可读取的 Scheduler Program：'+'.'.join(pair));return False
            typ_,action=value
            return action_matches(action,pair[0]) if typ_ in ('STORED_PROCEDURE','PLSQL_BLOCK') else False
        def chain_matches(pair,path=()):
            if pair in path: return False
            if len(path)>=20:raise ValueError('Scheduler Chain 超过 20 层，检查未完成')
            if pair not in chains:
                warnings.append('存在不可读取的 Scheduler Chain：'+'.'.join(pair));return False
            for typ_,po,pn in chains[pair]:
                if not pn:continue
                target=(po or pair[0],pn)
                if typ_=='SUBCHAIN' and chain_matches(target,path+(pair,)):return True
                if typ_=='PROGRAM' and program_matches(target):return True
            return False
        found=[]
        for jo,jn,jt,ja,po,pn,enabled,state in jobs:
            hit=False; reason=''
            if pn:hit=program_matches((po or jo,pn));reason='Scheduler Program 调用'
            elif jt in ('STORED_PROCEDURE','PLSQL_BLOCK'):hit=action_matches(ja,jo);reason='直接/包装过程调用'
            elif jt=='CHAIN':
                pair=task_qualified(ja,jo)
                if pair:hit=chain_matches(pair);reason='Scheduler Chain 调用'
                else:warnings.append('无法解析 Scheduler Chain：'+jo+'.'+jn)
            if hit:found.append({'类型':'Scheduler','Schema':jo,'Job':jn,'启用/状态':str(enabled)+' / '+str(state),'关联依据':reason})
        legacy_view=task_catalog('ALL_JOBS')
        for jid,schema,priv_user,what,broken in task_rows('SELECT JOB,SCHEMA_USER,PRIV_USER,WHAT,BROKEN FROM '+legacy_view):
            if action_matches(what,schema or priv_user):found.append({'类型':'DBMS_JOB','Schema':schema or priv_user,'Job':str(jid),'启用/状态':'BROKEN='+str(broken),'关联依据':'WHAT 调用'})
        return found,sorted(set(warnings))
    def task_direct_priv(user,owner,name,privilege):
        if user==owner:return True
        view=task_catalog('ALL_TAB_PRIVS');ownercol='OWNER' if view.startswith('DBA_') else 'TABLE_SCHEMA'
        count=query('SELECT COUNT(*) FROM '+view+' WHERE '+ownercol+'=:o AND TABLE_NAME=:n AND PRIVILEGE=:p AND (GRANTEE=:u OR GRANTEE=\'PUBLIC\')',{'o':owner,'n':name,'p':privilege,'u':user})[0][0]
        if count:return True
        anypriv={'INSERT':'INSERT ANY TABLE','EXECUTE':'EXECUTE ANY PROCEDURE'}.get(privilege)
        if not anypriv:return False
        try:
            count=query("SELECT COUNT(*) FROM DBA_SYS_PRIVS WHERE (GRANTEE=:u OR GRANTEE='PUBLIC') AND PRIVILEGE=:p",{'u':user,'p':anypriv})[0][0]
            return bool(count)
        except oracledb.DatabaseError as e:
            detail=e.args[0] if e.args else None
            if getattr(detail,'code',None) not in (942,1031):raise
            if user==S.get('login'):return bool(query('SELECT COUNT(*) FROM USER_SYS_PRIVS WHERE PRIVILEGE=:p',{'p':anypriv})[0][0])
            return False
    def task_no_procedure(plan):
        if not plan.get('association_ack'):raise ValueError('请先人工核对并确认关联检查范围，不能将“不可见”认定为“没有”')
        owner=plan['table_owner'];table=plan['table_name']
        if not query('SELECT COUNT(*) FROM ALL_TABLES WHERE OWNER=:o AND TABLE_NAME=:n',{'o':owner,'n':table})[0][0]:raise ValueError('目标表已不存在或当前账号不可见，请重新选择')
        existing=task_table_procedures(owner,table)
        if not existing and plan['replace'] and post_object(plan['owner'],plan['name']): raise ValueError('同名 INVALID 对象未关联当前目标表，禁止覆盖其他表的流程')
        if existing:
            same=len(existing)==1 and existing[0]['Schema']==plan['owner'] and existing[0]['Procedure']==plan['name'] and existing[0]['状态']=='INVALID'
            if not (same and plan['replace']):raise ValueError('目标表已有对应 Procedure，禁止再建或覆盖有效流程；请在 Job 功能中使用已有过程')
            jobs,issues=task_procedure_jobs(plan['owner'],plan['name'])
            if jobs or issues:raise ValueError('修复 INVALID Procedure 前须确认没有对应 Job，且关联检查完整')
        if plan.get('insert_mode') and not task_direct_priv(plan['owner'],owner,table,'INSERT'):raise ValueError('过程所有者未确认具备目标表的直接 INSERT 权限；请由 DBA 直接授权或选择合适的 Procedure Schema')
    def task_no_job(procedure_owner,procedure):
        context=S.get('table_task_context',{})
        if not context.get('association_ack'):raise ValueError('请先核对并确认没有重复关联 Job')
        jobs,issues=task_procedure_jobs(procedure_owner,procedure)
        if jobs:raise ValueError('所选 Procedure 已有对应 Job（含停用/旧 DBMS_JOB），禁止再建不同名称的重复任务')
        if issues:raise ValueError('Job 关联检查不完整：'+'；'.join(issues[:5])+'。请联系 DBA，不能按“无 Job”继续')
    def table_tasks_panel():
        st.header('表任务')
        st.caption('独立选择已有表，创建其 Procedure / Job；不再依赖本会话刚刚建表。权限仍由 Oracle 控制。')
        if st.button('刷新表任务对象与关联状态',key='task_refresh'):
            S.tables=query("SELECT OWNER,TABLE_NAME FROM ALL_TABLES WHERE TEMPORARY='N' ORDER BY OWNER,TABLE_NAME")
            S.pop('task_catalog_cache',None);S.pop('post_procedure_plan',None);S.pop('post_job_plan',None);st.rerun()
        preferred=S.get('current_schema') or S.get('login')
        owners=sorted({o for o,t in S.tables}|({preferred} if preferred else set()))
        if not owners:st.info('当前账号没有可见表');return
        epoch=str(S.get('connection_epoch',0))
        table_owner=st.selectbox('目标表 Schema',owners,index=schema_default(owners),key='task_table_schema_'+epoch)
        tables=[t for o,t in S.tables if o==table_owner]
        if not tables:st.info('所选 Schema 没有可见普通表，请选择其他 Schema');return
        recent=S.get('post_create_context',{})
        default=recent.get('table') if recent.get('owner')==table_owner else None
        table=st.selectbox('目标表（已有表 / 新建表，可输入搜索）',tables,index=tables.index(default) if default in tables else 0,key='task_table_'+epoch+'_'+table_owner)
        schemas=sorted(set(S.get('schemas',owners))|{table_owner,S.get('login',table_owner)})
        procedure_owner=st.selectbox('创建 Procedure 的 Schema（可与目标表 Schema 不同）',schemas,index=schemas.index(table_owner),key='task_proc_schema_'+epoch+'_'+table_owner+'_'+table)
        context_key=(S.get('connection_epoch'),table_owner,table,procedure_owner)
        context=S.get('table_task_context')
        if not context or context.get('selection')!=context_key:
            try:
                binds={'o':table_owner,'t':table}
                try:rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,IDENTITY_COLUMN FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",binds)
                except oracledb.DatabaseError:rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,'NO' FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",binds)
                meta=[dict(zip(['name','type','nullable','virtual','identity'],r)) for r in rows]
                for m in meta:m['editable']=typ(m['type']) in supported and m['virtual']=='NO' and m['identity']=='NO'
                if not meta:raise ValueError('无法读取目标表字段')
                context={'owner':procedure_owner,'table_owner':table_owner,'table':table,'meta':meta,'token':uuid.uuid4().hex,'selection':context_key,'connection_epoch':S.get('connection_epoch')}
                S.table_task_context=context;S.pop('post_procedure_plan',None);S.pop('post_job_plan',None)
            except Exception as e:st.error('读取表任务字段失败：'+str(e));return
        scope='task_'+context['token']
        st.info('目标表：'+table_owner+'.'+table+'；拟创建 Procedure Schema：'+procedure_owner+'。跨 Schema 须具备相应创建及直接对象权限。')
        with st.expander('目标表字段结构'):st.dataframe(pd.DataFrame(context['meta']),hide_index=True)
        try:
            associated=task_table_procedures(table_owner,table);context['associated']=associated
        except Exception as e:
            st.error('Procedure 关联检查未完成，暂不允许创建任务：'+str(e));S.pop('post_procedure_plan',None);S.pop('post_job_plan',None);return
        if associated:st.dataframe(pd.DataFrame(associated),hide_index=True)
        else:st.info('在本次可见依赖关系/工具关联标记中未找到对应 Procedure；这不是全库绝对不存在的证明。')
        st.caption('关联检查优先使用可授权读取的 DBA_*，否则使用 ALL_*；直接/间接依赖和本工具目标标记均算关联，不靠 P_表名 或 Job 名字判断。只读依赖也可能被保守认定为关联。')
        st.warning('动态 SQL、拼接名称、数据库链接及不可见对象无法被可靠自动穷尽。请结合 DBA/业务方确认关联关系；不要将“未检出”当成“没有”。检测到既有对象会禁止重复创建，提交前会再次检查；仍须避免多人同时为同一对象建任务。')
        context['association_ack']=st.checkbox('我已结合 DBA/业务方核对可见范围与动态 SQL，确认本次创建不会重复已有表过程或过程任务',value=False,key=scope+'_association_ack')
        if not context['association_ack']:S.pop('post_procedure_plan',None);S.pop('post_job_plan',None)
        repair=len(associated)==1 and associated[0]['状态']=='INVALID' and associated[0]['Schema']==procedure_owner
        blocked=bool(associated) and not repair
        if blocked:st.info('目标表已有对应 Procedure，不能再创建新的过程；可在下方为没有 Job 的已有过程创建 Job。')
        if repair:st.info('只允许修复同名 INVALID Procedure，且必须没有 Job；不能替换有效流程或创建另一个对应过程。')
        if st.checkbox('创建存储过程 - Procedure',value=False,disabled=blocked,key=scope+'_want_p'):
            with st.expander('Procedure 固定格式与自定义内容',expanded=True):post_procedure_panel(context,scope)
        if st.checkbox('创建定时任务 - Job',value=False,key=scope+'_want_j'):
            with st.expander('Job 固定格式与自定义内容',expanded=True):post_job_panel(context,scope)

    def create_panel():
        st.subheader('创建表 · 上传字段名称及样本')
        st.warning('Oracle CREATE TABLE 属于 DDL，会隐式提交，不能靠 ROLLBACK 撤销。默认只建空表；如同时导入样本失败，新表仍保留，不会自动 DROP。')
        st.caption('样本仅用于建议字段类型；必须人工确认。支持 Excel / CSV、最多 5000 行和 200 列。不会自动创建 Schema、不会替换已有表。')
        notice_result('create_result')
        if st.button('清除上次建表结果'): S.pop('create_result',None); st.rerun()
        schemas=S.get('schemas',[])
        if not schemas: st.error('没有可选 Schema'); return
        login=S.get('login','')
        target=st.selectbox('目标 Database-Schema（Database 为当前连接）',schemas,index=schema_default(schemas),key='create_schema_'+str(S.get('connection_epoch',0)))
        st.caption('显示可查询到的 Schema 不代表有建表权限；Oracle 将检查 CREATE TABLE / CREATE ANY TABLE 以及表空间配额。')
        name=st.text_input('新表名称（英文，自动转大写）',key='create_name')
        upload=st.file_uploader('上传表格：第一行为字段名称，其余为样本',type=['xlsx','csv'],key='create_upload_'+str(S.get('connection_epoch',0)))
        if not upload: return
        try:
            headers,records=read_sheet(upload,'create')
            digest=hashlib.sha256(upload.getvalue()).hexdigest()
            st.write(f'字段 {len(headers)} 个，样本 {len(records)} 行')
            st.dataframe(pd.DataFrame(records,columns=headers).head(30),hide_index=True)
            config=[]
            for i,h in enumerate(headers):
                t,length,p,s=inference([r[h] for r in records])
                try: proposed=identifier(h)
                except ValueError: proposed=f'COL_{i+1:03d}'
                config.append({'源字段':h,'目标字段':proposed,'类型':t,'字符长度':length,'数字精度':p,'小数位':s,'允许NULL':True,'主键':False})
            st.info('请确认/调整字段定义。字符长度仅用于 VARCHAR2/NVARCHAR2，精度和小数位仅用于 NUMBER；主键可多选形成联合主键。带前导零的数字建议保持字符型。')
            edited=st.data_editor(pd.DataFrame(config),disabled=['源字段'],hide_index=True,
                column_config={'目标字段':st.column_config.TextColumn(required=True),
                    '允许NULL':st.column_config.CheckboxColumn(required=True),
                    '主键':st.column_config.CheckboxColumn(required=True),
                    '类型':st.column_config.SelectboxColumn(options=['VARCHAR2','NVARCHAR2','NUMBER','DATE','TIMESTAMP'],required=True),
                    '字符长度':st.column_config.NumberColumn(min_value=1,max_value=1000,step=1,required=True),
                    '数字精度':st.column_config.NumberColumn(min_value=1,max_value=38,step=1,required=True),
                    '小数位':st.column_config.NumberColumn(min_value=0,max_value=38,step=1,required=True)},key='create_def_'+digest)
            do_import=st.checkbox('建表后将所有上传样本导入新表（默认不导入）',value=False,key='create_import')
            definitions=edited.to_dict('records')
            signature=(target,name,digest,tuple(tuple(r.values()) for r in definitions),do_import)
            if S.get('create_plan',{}).get('signature')!=signature: S.pop('create_plan',None)
            if st.button('校验字段并预览建表 SQL'):
                table_name=identifier(name); columns=[]; finalmeta=[]; primary=[]; used=set()
                for definition in definitions:
                    n=identifier(definition['目标字段']); t=definition['类型']
                    if n in used: raise ValueError('目标字段名称重复：'+n)
                    used.add(n)
                    if t not in {'VARCHAR2','NVARCHAR2','NUMBER','DATE','TIMESTAMP'}: raise ValueError('不支持的类型')
                    nullable=bool(definition['允许NULL']) and not bool(definition['主键'])
                    m={'name':n,'type':t,'nullable':'Y' if nullable else 'N','virtual':'NO','identity':'NO','editable':True,'default':None}
                    if t in {'VARCHAR2','NVARCHAR2'}:
                        length=int(definition['字符长度'])
                        if not 1<=length<=1000: raise ValueError('字符长度须在 1–1000 之间')
                        ddltype=f'VARCHAR2({length} CHAR)' if t=='VARCHAR2' else f'NVARCHAR2({length})'
                        m['char_length']=length
                    elif t=='NUMBER':
                        precision=int(definition['数字精度']); scale=int(definition['小数位'])
                        if not 1<=precision<=38 or not 0<=scale<=precision: raise ValueError('数字精度须为 1–38，小数位不能超过精度')
                        ddltype=f'NUMBER({precision},{scale})'; m['precision']=precision; m['scale']=scale
                    else: ddltype='TIMESTAMP(6)' if t=='TIMESTAMP' else 'DATE'
                    columns.append(q(n)+' '+ddltype+('' if nullable else ' NOT NULL'))
                    if definition['主键']: primary.append(n)
                    finalmeta.append(m)
                if primary: columns.append('PRIMARY KEY ('+','.join(q(n) for n in primary)+')')
                full=q(target)+'.'+q(table_name)
                ddl='CREATE TABLE '+full+' (\n  '+',\n  '.join(columns)+'\n)'
                exists=query('SELECT COUNT(*) FROM ALL_OBJECTS WHERE OWNER=:o AND OBJECT_NAME=:n',{'o':target,'n':table_name})[0][0]
                if exists: raise ValueError('该 Schema 下已有同名对象，禁止覆盖')
                privileges={r[0] for r in query('SELECT PRIVILEGE FROM SESSION_PRIVS')}
                need='CREATE TABLE' if target==login else 'CREATE ANY TABLE'
                if need not in privileges: raise ValueError('当前账号缺少 '+need+' 权限；请联系 DBA')
                batch=[]
                if do_import:
                    if not records: raise ValueError('没有样本可导入；请关闭导入选项')
                    seen_pk=set()
                    for index,row in enumerate(records,start=1):
                        data={}
                        for definition,m in zip(definitions,finalmeta):
                            raw=row[definition['源字段']]
                            v=parse(raw if raw!='' else '<NULL>',m)
                            if isinstance(v,str) and 'char_length' in m and len(v)>m['char_length']: raise ValueError(f'第 {index} 行字段 {m["name"]} 超过字符长度')
                            if isinstance(v,decimal.Decimal):
                                rounded=v.quantize(decimal.Decimal(1).scaleb(-m['scale']),context=decimal.Context(prec=100))
                                if rounded!=v: raise ValueError(f'第 {index} 行字段 {m["name"]} 小数位超出定义；不会自动舍入')
                                if v.copy_abs()>=decimal.Decimal(10)**(m['precision']-m['scale']): raise ValueError(f'第 {index} 行字段 {m["name"]} 数值超出 NUMBER 精度')
                            data[m['name']]=v
                        if primary:
                            pk=tuple(data[n] for n in primary)
                            if pk in seen_pk: raise ValueError(f'第 {index} 行主键重复')
                            seen_pk.add(pk)
                        batch.append(data)
                S.create_plan={'signature':signature,'ddl':ddl,'full':full,'table':table_name,'owner':target,'meta':finalmeta,'batch':batch}
            if 'create_plan' not in S: return
            plan=S.create_plan
            st.code(plan['ddl']+';',language='sql')
            st.write('样本导入：'+(f'是，{len(plan["batch"])} 行' if do_import else '否，仅创建空表'))
            sig=hashlib.sha256(repr(signature).encode()).hexdigest()
            typed=st.text_input('输入完整名称以确认：'+plan['full'].replace('"',''),key='create_confirm_'+sig)
            approved=st.checkbox('确认字段定义，了解 DDL 不可回滚及表空间配额要求',key='create_approved_'+sig)
            if st.button('创建表'+('并导入样本' if do_import else ''),type='primary',disabled=not (approved and typed.strip()==plan['full'].replace('"',''))):
                created=False; committing=False; phase='建表前检查'
                try:
                    S.conn.rollback()  # 明确清理本工具可能遗留的事务；DDL 后不能回滚建表。
                    exists=query('SELECT COUNT(*) FROM ALL_OBJECTS WHERE OWNER=:o AND OBJECT_NAME=:n',{'o':plan['owner'],'n':plan['table']})[0][0]
                    if exists: raise ValueError('目标名称已存在，禁止重复建表')
                    phase='执行 CREATE TABLE'
                    with S.conn.cursor() as c: c.execute(plan['ddl'])
                    created=True
                    S.post_create_context={'owner':plan['owner'],'table':plan['table'],'meta':plan['meta'],
                        'token':uuid.uuid4().hex,'connection_epoch':S.get('connection_epoch',0)}
                    S.pop('post_procedure_plan',None); S.pop('post_job_plan',None)
                    diff=[]
                    if plan['batch']:
                        phase='导入样本'; diff=insert_batch(plan['full'],plan['meta'],plan['batch'])
                        phase='提交样本'; committing=True; S.conn.commit()
                    S.create_result={'ok':True,'message':'已创建 '+plan['full'].replace('"','')+(f'，导入 {len(plan["batch"])} 行样本并提交。' if plan['batch'] else '，未导入样本。'),'diff':diff}
                    reset(); S.pop('create_plan',None)
                    S.tables=query("SELECT OWNER,TABLE_NAME FROM ALL_TABLES WHERE TEMPORARY='N' ORDER BY OWNER,TABLE_NAME")
                    st.rerun()
                except Exception as e:
                    try: S.conn.rollback()
                    except Exception: pass
                    if created:
                        message='新表已创建并保留；样本导入失败，已尝试回滚样本。请到数据维护板块重新导入。'
                        if committing: message='新表已创建；样本提交结果可能不确定，请查询核对，不要重复导入。'
                    else: message='建表未确认成功；如执行 DDL 时连接中断，请重新连接核对表是否已创建。'
                    S.create_result={'ok':False,'message':message+' 阶段：'+phase+'；错误：'+str(e),'diff':[]}
                    S.pop('create_plan',None)
                    if created:
                        try: S.tables=query("SELECT OWNER,TABLE_NAME FROM ALL_TABLES WHERE TEMPORARY='N' ORDER BY OWNER,TABLE_NAME")
                        except Exception: pass
                    notice_result('create_result')
        except Exception as e: st.error('建表校验失败：'+str(e))

    with st.sidebar:
        with st.form('connect'):
            dsn=st.text_input('主机名:端口/服务名','dscn085-lx2310.ikea.com:1521/acd085db.ikea.com')
            user=st.text_input('用户名',''); pwd=st.text_input('密码',type='password')
            client=st.text_input('可选 Oracle Client 目录',help='旧数据库可能需要 Thick 模式；切换模式需重启')
            go=st.form_submit_button('连接 / 重新连接')
        if go:
            old=S.pop('conn',None)
            if old:
                try: old.close()
                except Exception: pass
            reset(); S.pop('tables',None); S.pop('schemas',None); S.pop('create_result',None); S.pop('create_locked_signature',None); S.pop('login',None); S.pop('current_schema',None); S.pop('post_create_context',None); S.pop('post_procedure_plan',None); S.pop('post_job_plan',None); S.pop('table_task_context',None); S.pop('task_catalog_cache',None); S.pop('task_procedure_registry',None)
            try:
                if client.strip() and oracledb.is_thin_mode(): oracledb.init_oracle_client(lib_dir=client.strip())
                S.conn=oracledb.connect(user=user.strip(),password=pwd,dsn=dsn.strip())
                S.conn.autocommit=False; S.conn.call_timeout=30000
                S.tables=query("SELECT OWNER,TABLE_NAME FROM ALL_TABLES WHERE TEMPORARY='N' ORDER BY OWNER,TABLE_NAME")
                # 从数据库读取实际登录身份和默认 Schema，不假定输入用户名等于 Schema。
                S.login,S.current_schema=query("SELECT SYS_CONTEXT('USERENV','SESSION_USER'), SYS_CONTEXT('USERENV','CURRENT_SCHEMA') FROM DUAL")[0]
                S.current_schema=S.current_schema or S.login
                try: S.schemas=[r[0] for r in query('SELECT USERNAME FROM ALL_USERS ORDER BY USERNAME')]
                except oracledb.DatabaseError: S.schemas=sorted({S.login}|{r[0] for r in S.tables})
                S.schemas=sorted(set(S.schemas)|{S.current_schema,S.login})
                S['connection_epoch']=S.get('connection_epoch',0)+1
                st.success('已连接')
            except Exception as e: st.error(str(e))
    if 'tables' not in S: st.info('先连接数据库'); return
    panel=st.radio('选择功能板块',['① 表数据维护（更新 / 新增 / 删除）','② 创建表（上传字段及样本）','③ 表任务'],horizontal=True,key='main_panel')
    panel_context=(panel,S.get('connection_epoch',0))
    if S.get('panel_context')!=panel_context: reset(); S.panel_context=panel_context
    if panel.startswith('②'):
        create_panel()
        return
    if panel.startswith('③'):
        table_tasks_panel()
        return
    if st.button('刷新可见表列表'):
        S.tables=query("SELECT OWNER,TABLE_NAME FROM ALL_TABLES WHERE TEMPORARY='N' ORDER BY OWNER,TABLE_NAME"); reset(); st.rerun()
    preferred_schema=S.get('current_schema') or S.get('login')
    owners=sorted({r[0] for r in S.tables}|({preferred_schema} if preferred_schema else set()))
    if not owners: st.info('没有可见 Schema；可切换到创建表板块。'); return
    owner=st.selectbox('Schema',owners,index=schema_default(owners),key='maintenance_schema_'+str(S.get('connection_epoch',0)))
    tables=[t for o,t in S.tables if o==owner]
    if not tables: st.info('该 Schema 下没有当前账号可见的普通表。请选择其他 Schema，或切换到创建表板块。'); return
    table=st.selectbox('目标表（可输入搜索）',tables,index=tables.index('MIP_INBOUND_DAILY') if 'MIP_INBOUND_DAILY' in tables else 0)
    full=q(owner)+'.'+q(table)
    try:
        rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,IDENTITY_COLUMN,CHAR_LENGTH,DATA_PRECISION,DATA_SCALE,DATA_DEFAULT FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",{'o':owner,'t':table})
    except oracledb.DatabaseError:
        rows=query("SELECT COLUMN_NAME,DATA_TYPE,NULLABLE,VIRTUAL_COLUMN,'NO',CHAR_LENGTH,DATA_PRECISION,DATA_SCALE,DATA_DEFAULT FROM ALL_TAB_COLS WHERE OWNER=:o AND TABLE_NAME=:t AND HIDDEN_COLUMN='NO' ORDER BY COLUMN_ID",{'o':owner,'t':table})
    meta=[dict(zip(['name','type','nullable','virtual','identity','char_length','precision','scale','default'],r)) for r in rows]
    for m in meta: m['editable']=typ(m['type']) in supported and m['virtual']=='NO' and m['identity']=='NO'
    md={m['name']:m for m in meta}; names=list(md); scalar=[m['name'] for m in meta if typ(m['type']) in supported]
    if '__ROWID__' in names or not scalar: st.error('保留列名冲突或没有支持字段'); return
    with st.expander('字段结构'): st.dataframe(pd.DataFrame(meta),hide_index=True)
    st.caption('支持常用文字、数字、DATE、无时区 TIMESTAMP；LOB、RAW、对象、带时区类型等不支持读写。并发原值校验仅覆盖支持字段。列表为账号可见表，不含视图。')
    mode=st.radio('数据维护操作',['更新行内容','新增行','删除指定行'],horizontal=True,key='maintenance_mode')
    table_context=(full,mode)
    if S.get('table_context')!=table_context: reset(); S.table_context=table_context
    if mode=='新增行': add_panel(full,meta); return
    filter_columns=st.multiselect('筛选列',scalar,
        default=['DT'] if 'DT' in scalar else [scalar[0]],max_selections=200,
        key='filter_columns_'+str(S.get('connection_epoch',0))+'_'+full+'_'+mode)
    if not filter_columns:
        reset(); st.info('请至少选择一个筛选列。多列时，同一行各列需同时满足，不同行条件满足任意一组即可。'); return
    filter_scope=hashlib.sha256(repr((S.get('connection_epoch',0),full,mode,tuple(filter_columns))).encode('utf-8')).hexdigest()
    text_key='filter_text_'+filter_scope
    import_key='filter_import_'+filter_scope
    if text_key not in S:
        S[text_key]='2026-11-22 00:00:00.000\n2026-11-15 00:00:00.000' if filter_columns==['DT'] else ''
    st.caption('输入值的列顺序：'+' → '.join(filter_columns)+'。同一行按 AND 匹配，不同行按 OR 匹配，不会将各列值任意交叉组合。')
    st.download_button('下载筛选条件模板（已选筛选列）',filter_template(filter_columns),
        table+'_filter.xlsx',key='filter_download_'+filter_scope)
    filter_upload=st.file_uploader('上传筛选条件模板（Excel / CSV，可选）',type=['xlsx','csv'],key='filter_upload_'+filter_scope)
    filter_import_error=None
    if filter_upload is not None:
        try:
            input_headers,input_records=read_sheet(filter_upload,'filter_sheet_'+filter_scope)
            imported_text=filter_text_from_sheet(filter_columns,input_headers,input_records)
            # 上传的值先按字段类型验证；失败时拒绝使用旧条件查询。
            imported_rows=filter_rows_from_text(imported_text,filter_columns)
            filter_predicate(filter_columns,imported_rows,md)
            imported_fingerprint=hashlib.sha256(filter_upload.getvalue()+repr((input_headers,input_records)).encode('utf-8')).hexdigest()
            if S.get(import_key)!=imported_fingerprint:
                # 必须在 text_area 创建之前写入状态；查询/勾选等重运行不会反复覆盖手工编辑。
                S[text_key]=imported_text; S[import_key]=imported_fingerprint
            st.success(f'已载入 {len(input_records)} 组筛选条件，并自动填入下方输入框。可继续手工编辑后查询。')
        except Exception as e:
            filter_import_error=str(e); st.error('筛选模板校验失败：'+filter_import_error)
    else:
        S.pop(import_key,None)
    raw=st.text_area('精确匹配值：每行一个；<NULL> 匹配空值',key=text_key,
        help='每行一组条件，值的顺序与已选筛选列一致。多列可用空格或 Tab 分隔；带空格的值用双引号包住，或直接使用模板。单列仍将整行作为一个值。上传后可以继续编辑。')
    st.caption('每次最多 5000 组条件。筛选模板每个已选字段都必须填写；匹配空值填 <NULL>，空白不会被当作忽略该列。')
    limit=int(st.number_input('最多载入行数（超出则拒绝）',1,5000,500))
    context=(full,mode,tuple(filter_columns),raw,limit,filter_import_error)
    if S.get('context')!=context: reset(); S.context=context
    if filter_import_error is not None:
        reset(); st.info('请修正或移除无效筛选模板后再查询；不会使用之前的筛选快照执行操作。'); return
    if st.button('查询目标行 / 生成新快照',type='primary'):
        reset()
        try:
            condition_rows=filter_rows_from_text(raw,filter_columns)
            where,binds,bindsmeta,condition_count=filter_predicate(filter_columns,condition_rows,md)
            binds['lim']=limit+1
            sql=f'SELECT ROWIDTOCHAR(ROWID),'+','.join(q(n) for n in scalar)+f' FROM {full} WHERE '+where+' AND ROWNUM<=:lim'
            with S.conn.cursor() as c:
                bind_types(c,bindsmeta)
                c.execute(sql,binds,fetch_decimals=True); found=c.fetchall()
            if not found: raise ValueError('没有匹配行')
            if len(found)>limit: raise ValueError('超过行数上限，请缩小筛选范围')
            original={r[0]:dict(zip(scalar,r[1:])) for r in found}
            if len(original)!=len(found): raise ValueError('行标识不唯一')
            def template_text(v):
                s=txt(v)
                return '<TEXT>'+s if isinstance(v,str) and (s=='<NULL>' or s.startswith('<TEXT>')) else s
            frame=pd.DataFrame([{'__ROWID__':rid,**{n:template_text(vals[n]) if n in vals else '[不支持类型]' for n in names}} for rid,vals in original.items()])
            token=uuid.uuid4().hex
            S.snapshot={'original':original,'frame':frame,'token':token,'xlsx':excel(frame,token,meta)}
            st.caption(f'本次按 {condition_count} 组不同条件查询；每组内所有列均需满足。')
        except Exception as e: st.error('查询失败：'+str(e))
    if 'result' in S:
        st.success('操作已提交；以下为目标表实际差异。下一批请重新查询。')
        result=show(S.result)
        st.download_button('下载更新结果',excel(result),'update_result.xlsx')
    if 'snapshot' not in S: return
    snap=S.snapshot
    st.success(f'匹配 {len(snap["original"])} 行；按 ROWID 精确定位，筛选值重复也不会误定位。')
    st.dataframe(snap['frame'],hide_index=True)
    if mode=='删除指定行':
        st.download_button('下载选中范围的字段快照（非完整数据库备份）',snap['xlsx'],table+'_before_delete.xlsx')
        st.caption('该文件仅包含支持字段；复杂类型以占位标记显示。完整备份需使用数据库备份/导出工具。')
        delete_panel(full,scalar,snap); return
    st.download_button('下载 Excel 更新模板',snap['xlsx'],table+'_update.xlsx')
    st.info('仅改需要更新的单元格。空白=不修改；<NULL>=置空；<TEXT><NULL>=字面文字 <NULL>。不可改表头或 ROWID，允许删除不需要的行。模板仅在本次连接和快照有效。')
    upload=st.file_uploader('上传模板',type=['xlsx'],key=f'upload_{S.get("epoch",0)}')
    if upload is None: return
    try:
        payload=upload.getvalue()
        if len(payload)>20*1024*1024: raise ValueError('超过 20MB')
        import zipfile
        with zipfile.ZipFile(io.BytesIO(payload)) as archive:
            if sum(info.file_size for info in archive.infolist())>100*1024*1024: raise ValueError('Excel 解压大小超过 100MB')
        w=load_workbook(io.BytesIO(payload),read_only=True,data_only=False)
        if '_元数据' not in w.sheetnames or w['_元数据']['B1'].value!=snap['token']: raise ValueError('不是当前快照模板，请重新下载')
        ws=w['更新数据']
        if ws.max_row>len(snap['original'])+1 or ws.max_column>len(names)+1: raise ValueError('模板新增行列或多余格式，请清除')
        matrix=list(ws.iter_rows()); headers=[c.value for c in matrix[0]]
        if headers!=['__ROWID__']+names: raise ValueError('不能修改表头/列顺序')
        records=[]; seen=set()
        for cells in matrix[1:]:
            if all(c.value is None for c in cells): continue
            if any(c.data_type=='f' for c in cells): raise ValueError('不接受公式，请粘贴为值')
            vals=['' if c.value is None else txt(c.value) for c in cells]; rid=vals[0]
            if rid not in snap['original'] or rid in seen: raise ValueError('未知或重复 ROWID')
            seen.add(rid); records.append(dict(zip(headers,vals)))
        w.close()
        if not records: raise ValueError('没有数据行')
        digest=hashlib.sha256(payload).hexdigest()
        frame=pd.DataFrame(records); chooser=frame.copy(); chooser.insert(0,'选择更新',True)
        chosen=st.data_editor(chooser,disabled=list(frame.columns),hide_index=True,key='choose_'+digest+snap['token'])
        cols=st.multiselect('选择待更新列',[m['name'] for m in meta if m['editable']])
        selected=chosen[chosen['选择更新']].to_dict('records')
        signature=(snap['token'],digest,tuple(cols),tuple(r['__ROWID__'] for r in selected))
        if S.get('plan',{}).get('signature')!=signature: S.pop('plan',None)
        if st.button('校验并预览差异'):
            if not selected or not cols: raise ValueError('至少选一行和一列')
            changes={}; diff=[]
            for row in selected:
                rid=row['__ROWID__']; edits={}
                for n in cols:
                    if row[n]=='': continue
                    new=parse(row[n],md[n]); old=snap['original'][rid][n]
                    if not equal_value(old,new,md[n]):
                        edits[n]=new; diff.append({'ROWID':rid,'字段':n,'原值':txt(old),'更新后值':txt(new),'状态':'待提交'})
                if edits: changes[rid]=edits
            if not diff: raise ValueError('没有实际差异')
            S.plan={'signature':signature,'changes':changes,'diff':diff}
    except Exception as e: st.error('模板校验失败：'+str(e)); return
    if 'plan' not in S: return
    plan=S.plan; show(plan['diff'])
    st.caption(f'将修改 {len(plan["changes"])} 行、{len(plan["diff"])} 个单元格。提交前锁行并校验原值，全部成功才提交。')
    confirmed=st.checkbox('已核对目标数据库、表、行和差异，确认写入',key='confirm_'+hashlib.sha256(repr(signature).encode()).hexdigest())
    if st.button('更新（提交数据库）',type='primary',disabled=not confirmed):
        committing=False
        try:
            result=[]; columns=','.join(q(n) for n in scalar)
            with S.conn.cursor() as c:
                # 先按固定顺序锁住所有待更新行，防止并发覆盖。
                locked={}
                for rid in sorted(plan['changes']):
                    c.execute(f'SELECT {columns} FROM {full} WHERE ROWID=CHARTOROWID(:rid) FOR UPDATE WAIT 5',{'rid':rid},fetch_decimals=True)
                    row=c.fetchone()
                    if row is None: raise ValueError('行已删除或移动，请重新查询')
                    current=dict(zip(scalar,row))
                    if any(current[n]!=snap['original'][rid][n] for n in scalar): raise ValueError('已支持字段的原值被其他操作修改，请重新查询并下载模板')
                    locked[rid]=current
                for rid in sorted(plan['changes']):
                    edits=plan['changes'][rid]; binds={'rid':rid}; sets=[]
                    for i,(n,v) in enumerate(edits.items()): sets.append(q(n)+f'=:v{i}'); binds[f'v{i}']=v
                    bind_types(c,{f'v{i}':md[n] for i,n in enumerate(edits)})
                    c.execute(f'UPDATE {full} SET '+','.join(sets)+' WHERE ROWID=CHARTOROWID(:rid)',binds)
                    if c.rowcount!=1: raise ValueError('更新行数不是 1，停止')
                for rid,edits in plan['changes'].items():
                    c.execute(f'SELECT {columns} FROM {full} WHERE ROWID=CHARTOROWID(:rid)',{'rid':rid},fetch_decimals=True)
                    row=c.fetchone()
                    if row is None: raise ValueError('更新后目标行不存在')
                    actual=dict(zip(scalar,row))
                    if any(not equal_value(actual[n],v,md[n]) for n,v in edits.items()): raise ValueError('写入结果与预期不同（精度或触发器等），回滚')
                    for n in scalar:
                        if locked[rid][n]!=actual[n]: result.append({'ROWID':rid,'字段':n,'原值':txt(locked[rid][n]),'更新后值':txt(actual[n]),'状态':'已提交' if n in edits else '已提交（额外变化）'})
            committing=True; S.conn.commit()
            S.result=result; S.pop('snapshot',None); S.pop('plan',None)
            st.rerun()
        except Exception as e:
            try: S.conn.rollback()
            except Exception: pass
            if committing: st.error('提交阶段异常，结果可能不确定。请重新连接查询核对，不要直接重试：'+str(e))
            else: st.error('更新失败，已尝试整批回滚：'+str(e))


def mysql_app():
    import io,uuid,hashlib,decimal,datetime,json,re,math,struct
    import pandas as pd
    import streamlit as st
    import pymysql
    from openpyxl import Workbook,load_workbook
    from openpyxl.styles import PatternFill,Font
    S=st.session_state
    st.title('数据库数据维护与建表工具')
    st.warning('MySQL 通道：请先在测试库验证并备份。三个模块和原工作流程不变，底层使用 MySQL 原生语法。')
    with st.expander('MySQL 使用说明与差异'):
        st.markdown('''
- Schema 就是数据库，不等于用户名；连接时指定默认数据库或连接后手动选择。
- 更新/删除使用主键或完整非空唯一索引定位。模板 __ROWID__ 是会话令牌，不是物理 ROWID。
- 仅允许 InnoDB 表的数据写入；触发器对其他表的副作用须另行核对。无稳定唯一键不能更新/删除。
- 空白：更新跳过、新增使用默认值、样本导入为 NULL。字符字段填 <EMPTY> 可明确写入空字符串。
- Procedure 使用 MySQL 语法，不支持直接粘贴 Oracle PL/SQL，不自动 DROP/替换已有过程。
- Job 使用 MySQL Event Scheduler，默认 DISABLE；须明确确认才启用，服务器 event_scheduler 必须 ON。工具不修改全局开关。
- MySQL 依赖检查不等于 Oracle 依赖字典；依据标记和可见 SQL 引用，动态SQL/不可见定义需DBA核对。
- Event状态可查看，MySQL没有统一Job运行历史/可靠NEXT_RUN字段；错误需DBA查服务器日志。
- DDL不能作为可回滚数据更新；样本导入失败保留新表。没有可回读唯一键的新增结果会明确标记为输入记录。
''')
    supported={'CHAR','VARCHAR','TINYTEXT','TEXT','MEDIUMTEXT','LONGTEXT','ENUM','SET','TINYINT','SMALLINT','MEDIUMINT','INT','INTEGER','BIGINT','DECIMAL','NUMERIC','FLOAT','DOUBLE','REAL','DATE','DATETIME','TIMESTAMP','TIME','YEAR'}
    def typ(t):return str(t).upper()
    def q(n):return '`'+str(n).replace('`','``')+'`'
    def full(o,t):return q(o)+'.'+q(t)
    def reset():
        for k in ['my_snapshot','my_plan','my_result','my_insert_plan','my_proc_plan','my_job_plan','my_create_plan']:S.pop(k,None)
        S['my_epoch']=S.get('my_epoch',0)+1
    def query(sql,params=None,cap=20000):
        with S.mysql_conn.cursor() as c:
            c.execute(sql,params);rows=c.fetchmany(cap+1)
            if len(rows)>cap:raise ValueError('查询超出安全规模，检查未完成，不能认定无关联')
            return rows
    def execute(sql,params=None):
        with S.mysql_conn.cursor() as c:c.execute(sql,params);return c.rowcount
    def literal(v):return S.mysql_conn.escape(v)
    def name(v,label):
        n=v.strip().upper()
        if not re.fullmatch(r'[A-Z][A-Z0-9_$#]{0,63}',n) or n in {'__ROWID__','ROWID'}:raise ValueError(label+'须非空、字母开头，仅英文/数字/_/$/#，最长64字符')
        return n
    def parse(v,m):
        v=str(v);t=typ(m['type'])
        if v=='<NULL>':
            if m['nullable']!='YES':raise ValueError(m['name']+'不允许NULL')
            return None
        if v=='<EMPTY>' and t in {'CHAR','VARCHAR','TINYTEXT','TEXT','MEDIUMTEXT','LONGTEXT','ENUM','SET'}:return ''
        if v.startswith('<TEXT>'):v=v[6:]
        ranges={'TINYINT':8,'SMALLINT':16,'MEDIUMINT':24,'INT':32,'INTEGER':32,'BIGINT':64}
        if t in ranges:
            n=decimal.Decimal(v.strip())
            if not n.is_finite() or n!=n.to_integral_value():raise ValueError('字段要求整数')
            n=int(n);bits=ranges[t];unsigned='unsigned' in m.get('column_type','').lower()
            low,high=(0,2**bits-1) if unsigned else (-2**(bits-1),2**(bits-1)-1)
            if not low<=n<=high:raise ValueError('整数超出字段范围')
            return n
        if t in {'DECIMAL','NUMERIC','FLOAT','DOUBLE','REAL'}:
            n=decimal.Decimal(v.strip())
            if not n.is_finite():raise ValueError('不接受NaN/Infinity')
            if t in {'FLOAT','DOUBLE','REAL'}:
                f=float(n)
                if t=='FLOAT':
                    try:f=struct.unpack('!f',struct.pack('!f',f))[0]
                    except OverflowError:raise ValueError('FLOAT溢出')
                if not math.isfinite(f):raise ValueError('浮点溢出')
                return f
            p,s=m.get('precision'),m.get('scale')
            if p is not None and s is not None:
                p,s=int(p),int(s)
                if n.quantize(decimal.Decimal(1).scaleb(-s),context=decimal.Context(prec=180))!=n:raise ValueError('小数位超出定义，不舍入')
                if n.copy_abs()>=decimal.Decimal(10)**(p-s):raise ValueError('精度溢出')
            if 'unsigned' in m.get('column_type','').lower() and n<0:raise ValueError('UNSIGNED不能为负数')
            return n
        if t in {'DATE','DATETIME','TIMESTAMP'}:
            fraction=re.search(r'\.(\d+)',v)
            if fraction and len(fraction.group(1))>6:raise ValueError('时间最多6位小数')
            d=datetime.datetime.fromisoformat(v.strip())
            if d.tzinfo:raise ValueError('请按会话时区填写无时区值')
            if d.year<1000:raise ValueError('MySQL日期须在1000–9999年范围，TIMESTAMP另受服务器范围限制')
            if t=='DATE':
                if any([d.hour,d.minute,d.second,d.microsecond]):raise ValueError('MySQL DATE只保存日期；含时间用DATETIME/TIMESTAMP')
                return d.date()
            fsp=int(m.get('fsp') if m.get('fsp') is not None else 6)
            if d.microsecond%(10**(6-fsp)):raise ValueError('时间精度超出定义')
            return d
        if t=='TIME':
            match=re.fullmatch(r'(-)?(\d{1,3}):(\d{2}):(\d{2})(?:\.(\d{1,6}))?',v.strip())
            if not match:raise ValueError('TIME使用[-]HH:MM:SS[.ffffff]')
            sign,h,mi,se,fr=match.groups();h,mi,se=int(h),int(mi),int(se)
            if h>838 or mi>59 or se>59:raise ValueError('TIME超出范围')
            micro=int((fr or '').ljust(6,'0') or '0');fsp=int(m.get('fsp') or 0)
            if micro%(10**(6-fsp)):raise ValueError('TIME精度超出定义')
            return datetime.timedelta(hours=h,minutes=mi,seconds=se,microseconds=micro)*(-1 if sign else 1)
        if t=='YEAR':
            y=int(v)
            if y!=0 and not 1901<=y<=2155:raise ValueError('YEAR须0或1901–2155')
            return y
        if m.get('char_length') and len(v)>int(m['char_length']):raise ValueError('字符长度超限')
        if v=='':raise ValueError('明确空字符串请填<EMPTY>')
        return v
    def equal(a,b,m):
        if typ(m['type'])=='CHAR' and isinstance(a,str) and isinstance(b,str):return a.rstrip(' ')==b.rstrip(' ')
        return a==b
    def cell_text(v):
        if v=='':return '<EMPTY>'
        if isinstance(v,str) and (v in {'<NULL>','<EMPTY>'} or v.startswith('<TEXT>')):return '<TEXT>'+v
        if isinstance(v,datetime.timedelta):
            total=abs(v);seconds=total.days*86400+total.seconds;h,rem=divmod(seconds,3600);mi,se=divmod(rem,60)
            return ('-' if v.total_seconds()<0 else '')+f'{h:02d}:{mi:02d}:{se:02d}'+(f'.{total.microseconds:06d}' if total.microseconds else '')
        return txt(v)
    def tables_refresh():
        S.my_tables=query("SELECT TABLE_SCHEMA,TABLE_NAME FROM information_schema.TABLES WHERE TABLE_TYPE='BASE TABLE' ORDER BY TABLE_SCHEMA,TABLE_NAME")
        S.my_schemas=[r[0] for r in query('SHOW DATABASES')]
    def metadata(owner,table):
        rows=query('SELECT COLUMN_NAME,DATA_TYPE,IS_NULLABLE,EXTRA,CHARACTER_MAXIMUM_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE,DATETIME_PRECISION,COLUMN_DEFAULT,COLUMN_TYPE,GENERATION_EXPRESSION FROM information_schema.COLUMNS WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY ORDINAL_POSITION',(owner,table))
        meta=[dict(zip(['name','type','nullable','extra','char_length','precision','scale','fsp','default','column_type','generation'],r)) for r in rows]
        for m in meta:m['editable']=typ(m['type']) in supported and not m['generation'] and 'auto_increment' not in m['extra'].lower()
        if not meta:raise ValueError('表不存在或不可见')
        indexes=query('SELECT INDEX_NAME,NON_UNIQUE,SEQ_IN_INDEX,COLUMN_NAME,SUB_PART FROM information_schema.STATISTICS WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY INDEX_NAME,SEQ_IN_INDEX',(owner,table))
        groups={};md={m['name']:m for m in meta}
        for index,non_unique,seq,col,prefix in indexes:groups.setdefault(index,[]).append((non_unique,col,prefix))
        usable=[]
        for index,parts in groups.items():
            if all(not non and col in md and prefix is None and md[col]['nullable']=='NO' and typ(md[col]['type']) in supported for non,col,prefix in parts):usable.append((index,[col for non,col,prefix in parts]))
        usable.sort(key=lambda pair:(pair[0]!='PRIMARY',pair[0]));key=usable[0][1] if usable else []
        engine=query('SELECT ENGINE FROM information_schema.TABLES WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s',(owner,table))[0][0]
        return meta,key,engine
    def safe_table(owner,table,need_key=False):
        meta,key,engine=metadata(owner,table)
        if str(engine).upper()!='INNODB':raise ValueError('仅允许InnoDB表写入，避免无法回滚')
        if need_key and not key:raise ValueError('更新/删除要求主键或完整非空唯一索引，请DBA建立稳定唯一键')
        return meta,key
    def where_key(key,values):return ' AND '.join(q(c)+'=%s' for c in key),tuple(values[c] for c in key)
    def read_row(owner,table,key,values,scalar,lock=False):
        cond,params=where_key(key,values)
        rows=query('SELECT '+','.join(q(c) for c in scalar)+' FROM '+full(owner,table)+' WHERE '+cond+(' FOR UPDATE' if lock else ''),params,2)
        if len(rows)!=1:raise ValueError('行已删除、键改变或定位不唯一，请重新查询')
        return dict(zip(scalar,rows[0]))
    def filter_sql(columns,rows,md):
        if not columns or len(set(columns))!=len(columns) or any(c not in md or typ(md[c]['type']) not in supported for c in columns):raise ValueError('筛选列无效')
        if not rows or len(rows)>5000:raise ValueError('须填写1–5000组条件')
        clauses=[];params=[];seen=set()
        for index,row in enumerate(rows,1):
            if len(row)!=len(columns) or any(v=='' for v in row):raise ValueError('筛选条件不完整')
            if tuple(row) in seen:continue
            seen.add(tuple(row));terms=[]
            for c,v in zip(columns,row):
                if v=='<NULL>':terms.append(q(c)+' IS NULL')
                else:terms.append(q(c)+'=%s');params.append(parse(v,md[c]))
            clauses.append('('+' AND '.join(terms)+')')
        sql='('+' OR '.join(clauses)+')'
        if len(params)>50000 or len(sql.encode('utf-8'))>2*1024*1024:raise ValueError('组合条件过大，请分批')
        return sql,tuple(params)
    def inspect_definition(meta,key):return [(m['name'],m['column_type'],m['nullable'],m['extra']) for m in meta],tuple(key)
    def write_changes(snap,changes,delete=False):
        owner,table=snap['owner'],snap['table'];meta,key=safe_table(owner,table,True)
        if inspect_definition(meta,key)!=snap['definition']:raise ValueError('结构或唯一键变化，请重新查询')
        md={m['name']:m for m in meta};scalar=snap['scalar'];committing=False;S.mysql_conn.rollback()
        try:
            locked={}
            for token in sorted(changes):
                old=snap['original'][token];current=read_row(owner,table,key,old,scalar,True)
                if any(not equal(current[c],old[c],md[c]) for c in scalar):raise ValueError('原值被其他操作修改，请重新查询')
                locked[token]=current
            result=[]
            for token in sorted(changes):
                old=locked[token];cond,params=where_key(key,old)
                if delete:
                    if execute('DELETE FROM '+full(owner,table)+' WHERE '+cond,params)!=1:raise ValueError('删除行数不是1')
                    if query('SELECT COUNT(*) FROM '+full(owner,table)+' WHERE '+cond,params)[0][0]:raise ValueError('行仍存在')
                    for c in scalar:result.append({'ROWID':token,'字段':c,'原值':txt(old[c]),'更新后值':'[行已删除]','状态':'已删除'})
                else:
                    edits=changes[token]
                    if any(c not in md or not md[c]['editable'] for c in edits):raise ValueError('不可更新字段')
                    sql='UPDATE '+full(owner,table)+' SET '+','.join(q(c)+'=%s' for c in edits)+' WHERE '+cond
                    if execute(sql,tuple(edits.values())+params)!=1:raise ValueError('更新行数不是1')
                    actual=read_row(owner,table,key,dict(old,**edits),scalar)
                    if any(not equal(actual[c],v,md[c]) for c,v in edits.items()):raise ValueError('实际写入与预期不同，回滚')
                    for c in scalar:
                        if not equal(old[c],actual[c],md[c]):result.append({'ROWID':token,'字段':c,'原值':txt(old[c]),'更新后值':txt(actual[c]),'状态':'已更新' if c in edits else '已更新（额外变化）'})
            committing=True;S.mysql_conn.commit();return result
        except Exception as e:
            try:S.mysql_conn.rollback()
            except Exception:pass
            raise ValueError(('提交结果可能不确定，查询核对，勿直接重试：' if committing else '已尝试整批回滚：')+str(e)) from e
    def insert_batch(owner,table,batch,meta=None):
        meta,key=safe_table(owner,table);md={m['name']:m for m in meta};scalar=[m['name'] for m in meta if typ(m['type']) in supported];result=[]
        for index,edits in enumerate(batch,1):
            if not edits or any(c not in md or not md[c]['editable'] for c in edits):raise ValueError('每行至少填一个可插入字段')
            sql='INSERT INTO '+full(owner,table)+' ('+','.join(q(c) for c in edits)+') VALUES ('+','.join(['%s']*len(edits))+')'
            with S.mysql_conn.cursor() as cur:
                cur.execute(sql,tuple(edits.values()))
                if cur.rowcount!=1:raise ValueError('插入行数不是1')
                autoid=cur.lastrowid
            locator=dict(edits)
            for c in key:
                if c not in locator and 'auto_increment' in md[c]['extra'].lower() and autoid:locator[c]=autoid
            actual=read_row(owner,table,key,locator,scalar) if key and all(c in locator and locator[c] is not None for c in key) else None
            if actual is not None:
                if any(not equal(actual[c],v,md[c]) for c,v in edits.items()):raise ValueError('插入实际值与预期不符')
                for c in scalar:result.append({'行号':index,'字段':c,'原值':'[行不存在]','更新后值':txt(actual[c]),'状态':'已新增（实际读回）'})
            else:
                for c in scalar:result.append({'行号':index,'字段':c,'原值':'[行不存在]','更新后值':txt(edits[c]) if c in edits else '[数据库默认值，未逐行回读]','状态':'已新增（输入记录，未回读）'})
        return result

    def txt(v):
        if v is None: return '<NULL>'
        if isinstance(v,datetime.datetime): return v.isoformat(sep=' ',timespec='microseconds')
        return str(v)

    def excel(frame,token=None,meta=None):
        if any(len(str(v))>32767 for row in frame.itertuples(index=False,name=None) for v in row): raise ValueError("Excel单元格超过32767字符，拒绝截断导出；请由DBA使用专用导出工具")
        w=Workbook(); s=w.active; s.title='更新数据' if token else '更新结果'
        s.append(list(frame.columns))
        for row in frame.itertuples(index=False,name=None): s.append([str(v) for v in row])
        for row in s:
            for c in row: c.data_type='s'; c.number_format='@'
        for c in s[1]: c.fill=PatternFill('solid',fgColor='0058A3'); c.font=Font(color='FFFFFF',bold=True)
        s.freeze_panes='B2'; s.auto_filter.ref=s.dimensions
        for col in s.columns: s.column_dimensions[col[0].column_letter].width=28
        if token:
            ms=w.create_sheet('_元数据'); ms.append(['token',token]); ms.sheet_state='veryHidden'
            ins=w.create_sheet('字段说明'); ins.append(['字段','类型','允许NULL','可更新'])
            for m in meta: ins.append([m['name'],m['type'],m['nullable'],str(m['editable'])])
            ins.append(['规则','空白=跳过；<NULL>=置空；<TEXT>前缀=按文字；不要修改 __ROWID__'])
        else:
            for row in s.iter_rows(min_row=2):
                for c in row: c.fill=PatternFill('solid',fgColor='FFF2CC')
        out=io.BytesIO(); w.save(out); return out.getvalue()

    def show(diff):
        df=pd.DataFrame(diff)
        st.dataframe(df.style.set_properties(subset=['原值'],**{'background-color':'#ffe4e6','color':'#9f1239'}).set_properties(subset=['更新后值'],**{'background-color':'#dcfce7','color':'#166534'}),hide_index=True)
        return df

    def read_sheet(upload,key):
        import zipfile
        if len(upload.getvalue())>20*1024*1024: raise ValueError('文件超过 20 MB')
        if upload.name.lower().endswith('.csv'):
            raw=upload.getvalue()
            try: decoded=raw.decode('utf-8-sig')
            except UnicodeDecodeError: decoded=raw.decode('gb18030')
            import csv
            matrix=list(csv.reader(io.StringIO(decoded)))
            if len(matrix)>5001: raise ValueError('每次最多 5000 行数据')
        else:
            with zipfile.ZipFile(io.BytesIO(upload.getvalue())) as z:
                if sum(i.file_size for i in z.infolist())>100*1024*1024: raise ValueError('Excel 解压大小超过 100 MB')
            w=load_workbook(io.BytesIO(upload.getvalue()),read_only=True,data_only=False)
            sheets=[n for n in w.sheetnames if not n.startswith('_') and n!='字段说明']
            if not sheets: w.close(); raise ValueError('没有数据工作表')
            selected=st.selectbox('选择数据工作表',sheets,key=key+'_sheet')
            ws=w[selected]
            if ws.max_row>5001 or ws.max_column>200: w.close(); raise ValueError('最多 5000 行、200 列；请清除多余格式区域')
            matrix=[]
            for index,row in enumerate(ws.iter_rows(),start=1):
                if index>5001 or len(row)>200: w.close(); raise ValueError('最多 5000 行数据和 200 列')
                if any(c.data_type=='f' for c in row): w.close(); raise ValueError('文件含公式，请先粘贴为值')
                matrix.append(['' if c.value is None else txt(c.value) for c in row])
            w.close()
        if not matrix: raise ValueError('空文件')
        headers=[str(v).strip() for v in matrix[0]]
        if not headers or len(headers)>200 or any(not h for h in headers) or len(set(headers))!=len(headers): raise ValueError('表头必须非空且唯一，最多 200 列')
        data=[]
        for number,row in enumerate(matrix[1:],start=2):
            if not any(v!='' for v in row): continue
            if len(row)!=len(headers): raise ValueError(f'第 {number} 行列数与表头不一致')
            data.append(dict(zip(headers,row)))
        return headers,data

    def filter_template(columns):
        # 与更新模板一样将单元格设为文本，防止前导零/大整数损失及公式执行。
        from openpyxl.comments import Comment
        payload=excel(pd.DataFrame([{n:'' for n in columns}]))
        wb=load_workbook(io.BytesIO(payload))
        sheet=wb.active; sheet.title='筛选条件'
        for cell in sheet[1]:
            cell.comment=Comment('一行是一组条件。同一行各列用 AND，不同行用 OR。每个字段必须填写；<NULL> 匹配空值。不能把空白作为忽略该列。','Oracle 数据工具')
        out=io.BytesIO(); wb.save(out); return out.getvalue()

    def filter_rows_from_text(raw,columns):
        import csv, shlex
        if not columns: raise ValueError('请至少选择一个筛选列')
        if len(raw.encode('utf-8'))>2*1024*1024: raise ValueError('筛选文本超过 2 MB，请分批操作')
        rows=[]
        for lineno,line in enumerate(raw.splitlines(),start=1):
            if not line.strip(): continue
            try:
                if len(columns)==1:
                    # 兼容原单列输入：整行作为一个值，日期中的空格不拆开。
                    values=[line if line.startswith('<TEXT>') else line.strip()]
                elif '\t' in line:
                    values=next(csv.reader([line],delimiter='\t',strict=True))
                else:
                    # 空格分隔时用双引号包住带空格的值；单引号/反斜杠保留为字面字符。
                    lexer=shlex.shlex(line,posix=True)
                    lexer.whitespace_split=True; lexer.commenters=''; lexer.quotes='"'; lexer.escape=''
                    values=list(lexer)
            except (ValueError,csv.Error) as e:
                raise ValueError(f'第 {lineno} 行格式错误：{e}。带空格的值请用双引号包住，或使用模板/Tab 分隔。') from e
            if len(values)!=len(columns):
                raise ValueError(f'第 {lineno} 行有 {len(values)} 个值，但已选 {len(columns)} 列。值的顺序为：'+ ' → '.join(columns)+'；带空格的日期请加双引号，或使用模板。')
            if any(v=='' for v in values):
                raise ValueError(f'第 {lineno} 行存在空白条件；每列必须填写，匹配空值请填 <NULL>，不允许省略列。')
            rows.append(values)
            if len(rows)>5000: raise ValueError('每次最多 5000 组筛选条件，请分批操作')
        if not rows: raise ValueError('请输入至少一组筛选条件，禁止无条件全表更新/删除')
        return rows

    def filter_text_from_sheet(columns,headers,records):
        import csv
        if len(headers)!=len(columns) or set(headers)!=set(columns):
            raise ValueError('筛选模板表头必须与已选筛选列完全一致。当前选择：'+ '、'.join(columns))
        if not records: raise ValueError('筛选模板没有填写条件')
        if len(records)>5000: raise ValueError('每次最多 5000 组筛选条件')
        ordered=[]
        for index,row in enumerate(records,start=2):
            values=[row[n] for n in columns]
            for n,v in zip(columns,values):
                if v=='': raise ValueError(f'模板第 {index} 行 {n} 为空；请填值或 <NULL>，不允许忽略该列')
                if any(ch in v for ch in '\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029'): raise ValueError(f'模板第 {index} 行 {n} 含换行；筛选值不支持内嵌换行')
            ordered.append(values)
        if len(columns)==1:
            # 用 <TEXT> 保留单列文本两端的空格；数字/日期仍由字段类型解析。
            return '\n'.join(v[0] if v[0].startswith('<TEXT>') or v[0].strip()==v[0] else '<TEXT>'+v[0] for v in ordered)
        out=io.StringIO()
        writer=csv.writer(out,delimiter='\t',lineterminator='\n')
        writer.writerows(ordered)
        return out.getvalue().rstrip('\n')

    def inference(values):
        import re
        filled=[v for v in values if v not in ('','<NULL>')]
        if not filled: return ('VARCHAR2',100,38,0)
        numbers=[]
        numeric=True
        for v in filled:
            if v.startswith('<TEXT>') or re.fullmatch(r'[+-]?0\d+(?:\.\d+)?',v): numeric=False; break
            try:
                x=decimal.Decimal(v)
                if not x.is_finite(): numeric=False; break
                numbers.append(x)
            except decimal.InvalidOperation: numeric=False; break
        if numeric:
            scale=max(max(0,-x.as_tuple().exponent) for x in numbers)
            integer=max(max(0,len(x.as_tuple().digits)+x.as_tuple().exponent) for x in numbers)
            precision=max(1,integer+scale)
            if precision<=38 and scale<=38: return ('NUMBER',100,min(38,precision+2),scale)
        dates=[]
        for v in filled:
            if not re.fullmatch(r'\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}:\d{2}(?:\.\d{1,6})?)?',v): break
            try: dates.append(datetime.datetime.fromisoformat(v))
            except ValueError: break
        if len(dates)==len(filled):
            return ('TIMESTAMP' if any(d.microsecond for d in dates) else 'DATE',100,38,0)
        length=max(len(v[6:] if v.startswith('<TEXT>') else v) for v in filled)
        return ('VARCHAR2',min(1000,max(50,length+max(10,length//4))),38,0)

    def post_sql_piece(text,label):
        import re
        text=text.replace('\r\n','\n').strip()
        if not text: raise ValueError(label+' 不能为空')
        if len(text.encode('utf-8'))>1024*1024: raise ValueError(label+' 超过 1 MB，请缩小代码')
        if '\x00' in text: raise ValueError(label+' 含 NUL 字符')
        if any(re.match(r'^\s*(?:/\s*$|(?:SPOOL|PROMPT|WHENEVER|DISCONNECT)\b|SET\s+(?:SERVEROUTPUT|DEFINE|ECHO|FEEDBACK|HEADING|LINESIZE|PAGESIZE|TERMOUT|VERIFY|SQLBLANKLINES)\b|SHOW\s+ERRORS\b)',line,re.I) for line in text.splitlines()):
            raise ValueError(label+' 仅填写业务 SQL/PLSQL，不要包含 SQL*Plus 的 /、SET、SPOOL 等客户端命令')
        return text

    def post_select_piece(text):
        # 只接收一个 SELECT/WITH；字符串、引用标识符、q 引用和注释中的分号不当作语句分隔。
        import re
        text=post_sql_piece(text,'查询 SQL')
        mask=list(text); i=0
        while i<len(text):
            if text.startswith('--',i):
                j=text.find('\n',i); j=len(text) if j<0 else j
                for k in range(i,j): mask[k]=' '
                i=j; continue
            if text.startswith('/*',i):
                j=text.find('*/',i+2)
                if j<0: raise ValueError('查询 SQL 存在未闭合的块注释')
                for k in range(i,j+2): mask[k]=' '
                i=j+2; continue
            if i+2<len(text) and text[i].lower()=='q' and text[i+1]=="'":
                opener=text[i+2]; closer={'[':']','(':')','{':'}','<':'>'}.get(opener,opener)
                j=text.find(closer+"'",i+3)
                if j<0: raise ValueError('查询 SQL 存在未闭合的 q 引用')
                for k in range(i,j+2): mask[k]=' '
                i=j+2; continue
            if text[i] in ("'",'"'):
                quote=text[i]; start=i; i+=1
                while i<len(text):
                    if text[i]==quote:
                        if i+1<len(text) and text[i+1]==quote: i+=2; continue
                        i+=1; break
                    i+=1
                else: raise ValueError('查询 SQL 存在未闭合的引号')
                for k in range(start,i): mask[k]=' '
                continue
            i+=1
        plain=''.join(mask)
        if not re.match(r'^\s*(SELECT|WITH)\b',plain,re.I): raise ValueError('查询 SQL 须以 SELECT 或 WITH 开始；INSERT INTO 和外层过程语法由工具生成')
        semis=[i for i,c in enumerate(plain) if c==';']
        if semis:
            if len(semis)!=1 or plain[semis[0]+1:].strip(): raise ValueError('查询 SQL 只能有一条 SELECT/WITH，不允许多个语句')
            pos=semis[0]; text=text[:pos]+text[pos+1:]
        return text

    def result_panel():
        if 'my_result' in S:
            st.success('操作已提交；以下记录的“状态”区分实际回读与仅输入记录。下一批重新查询。')
            df=show(S.my_result);st.download_button('下载操作结果',excel(df),'operation_result.xlsx',key='my_result_dl')
    def upload_add_panel(owner,table,meta):
        st.subheader('按新增行模板上传数据新增行')
        fields=[m['name'] for m in meta if m['editable']];md={m['name']:m for m in meta}
        st.info('空白省略列并使用默认值；<NULL>明确置空，<EMPTY>明确空字符串。任一失败整批回滚。缺少可回读唯一键时，结果只展示输入记录并明确标记。')
        st.download_button('下载新增行模板',_insert_linked_template(excel(pd.DataFrame([{c:'' for c in fields}])),'MySQL',full(owner,table),meta),table+'_insert.xlsx')

        st.caption('下载当前表模板 → 填写 → 使用本区Upload上传。新Excel模板携带目标/结构标记；普通旧文件和CSV仍按原字段规则校验。')
        upload=st.file_uploader('上传新增行数据',type=['xlsx','csv'],key='my_insert_upload_'+str(S.get('my_epoch',0)))
        if not upload:return
        try:
            _insert_validate_template(upload,'MySQL',full(owner,table),meta)
            headers,records=read_sheet(upload,'my_insert_sheet')
            if not records or any(c not in fields for c in headers):raise ValueError('须有数据，表头必须为可插入字段')
            digest=hashlib.sha256(upload.getvalue()).hexdigest();df=pd.DataFrame(records);df.insert(0,'选择新增',True)
            chosen=st.data_editor(df,disabled=headers,hide_index=True,key='my_insert_choose_'+digest)
            selected=chosen[chosen['选择新增']].to_dict('records');sig=(owner,table,digest,repr(selected))
            if S.get('my_insert_plan',{}).get('sig')!=sig:S.pop('my_insert_plan',None)
            if st.button('校验并预览新增行'):
                batch=[];diff=[]
                for i,row in enumerate(selected,1):
                    edits={c:parse(row[c],md[c]) for c in headers if row[c]!=''}
                    if not edits:raise ValueError('每行至少一个值')
                    for m in meta:
                        if m['nullable']=='NO' and m['default'] is None and not m['generation'] and 'auto_increment' not in m['extra'].lower() and m['name'] not in edits:raise ValueError('缺少必填字段'+m['name'])
                    batch.append(edits)
                    for c in fields:diff.append({'行号':i,'字段':c,'原值':'[行不存在]','更新后值':txt(edits[c]) if c in edits else '[数据库默认值]','状态':'待新增'})
                if not batch:raise ValueError('至少选择一行')
                S.my_insert_plan={'sig':sig,'batch':batch,'diff':diff}
            plan=S.get('my_insert_plan')
            if not plan:return
            show(plan['diff']);ok=st.checkbox('已核对目标表及新行，确认新增',key='my_insert_ok_'+hashlib.sha256(repr(sig).encode()).hexdigest())
            if st.button('新增行（提交）',type='primary',disabled=not ok):
                committing=False;S.mysql_conn.rollback()
                try:
                    results=insert_batch(owner,table,plan['batch']);committing=True;S.mysql_conn.commit();reset();S.my_result=results;_sim_invalidate_insert_preview(S,'MySQL',full(owner,table));st.rerun()
                except Exception as e:
                    try:S.mysql_conn.rollback()
                    except Exception:pass
                    st.error(('提交结果可能不确定，先查询核对，勿重试：' if committing else '新增失败，已尝试整批回滚：')+str(e))
        except Exception as e:st.error('新增校验失败：'+str(e))

    def add_panel(owner,table,meta):
        st.subheader('新增行')
        st.caption('两个独立小功能区：按模板上传新增，或按表结构生成模拟数据并预览后直接新增。')
        if S.get('my_result'):
            with st.expander('最近一次新增结果',expanded=True):result_panel()
        upload_area,simulation_area=st.tabs(['① 按新增行模板上传数据新增行','② 按表结构生成模拟数据新增行'])
        with upload_area:
            upload_add_panel(owner,table,meta)
        with simulation_area:
            def constraints():
                rows=query('SELECT INDEX_NAME,SEQ_IN_INDEX,COLUMN_NAME,SUB_PART FROM information_schema.STATISTICS WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s AND NON_UNIQUE=0 ORDER BY INDEX_NAME,SEQ_IN_INDEX',(owner,table))
                groups={};skip=set();hints=[]
                for n,position,c,prefix in rows:
                    if c is None or prefix is not None:skip.add(n)
                    groups.setdefault(n,{'name':n,'primary':n=='PRIMARY','columns':[]})['columns'].append(c)
                hints.extend('函数/前缀唯一索引 '+n+' 由数据库最终校验' for n in sorted(skip))
                other=query("SELECT CONSTRAINT_NAME,CONSTRAINT_TYPE FROM information_schema.TABLE_CONSTRAINTS WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s AND CONSTRAINT_TYPE IN ('FOREIGN KEY','CHECK') ORDER BY CONSTRAINT_NAME",(owner,table))
                hints.extend(t+' '+n for n,t in other)
                return [g for n,g in groups.items() if n not in skip],hints
            def current_meta():return safe_table(owner,table)[0]
            def submit_simulation(frame):
                S.pop('my_result',None)
                result=_sim_insert_transaction('MySQL',frame,meta,current_meta,parse,lambda fresh,batch:insert_batch(owner,table,batch),S.mysql_conn)
                if result['status']=='committed':reset();S.my_result=result['diff']
                return result
            _simulation_workbench(st,S,'MySQL',full(owner,table),meta,parse,excel,constraints,submit_simulation)

    def maintenance():
        if st.button('刷新可见表列表'):tables_refresh();reset();st.rerun()
        schemas=S.my_schemas
        if not schemas:st.info('没有可见数据库');return
        default=S.get('my_database');owner=st.selectbox('Schema',schemas,index=schemas.index(default) if default in schemas else 0,key='my_owner')
        names=[t for o,t in S.my_tables if o==owner]
        if not names:st.info('所选数据库没有可见普通表');return
        table=st.selectbox('目标表（可输入搜索）',names,key='my_table_'+owner)
        meta,key,engine=metadata(owner,table);md={m['name']:m for m in meta};scalar=[m['name'] for m in meta if typ(m['type']) in supported]
        with st.expander('字段结构'):st.dataframe(pd.DataFrame(meta),hide_index=True)
        st.caption('引擎：'+str(engine)+'；稳定定位键：'+(', '.join(key) if key else '无')+'。复杂类型未参与回读/并发比较。')
        mode=st.radio('数据维护操作',['更新行内容','新增行','删除指定行'],horizontal=True,key='my_mode')
        identity=(owner,table,mode)
        if S.get('my_identity')!=identity:reset();S.my_identity=identity
        if mode=='新增行':add_panel(owner,table,meta);return
        if not scalar:st.error('无支持字段');return
        columns=st.multiselect('筛选列',scalar,default=['DT'] if 'DT' in scalar else [scalar[0]],key='my_filters_'+owner+'.'+table+mode)
        if not columns:reset();st.info('至少选择一个筛选列');return
        scope=hashlib.sha256(repr((owner,table,mode,columns)).encode()).hexdigest();textkey='my_filter_text_'+scope
        if textkey not in S:S[textkey]=''
        st.caption('输入值的列顺序：'+' → '.join(columns)+'。同一行 AND，不同行 OR。含空格值用双引号或Tab/模板。')
        st.download_button('下载筛选条件模板（已选筛选列）',filter_template(columns),table+'_filter.xlsx')
        upload=st.file_uploader('上传筛选条件模板（Excel / CSV，可选）',type=['xlsx','csv'],key='my_filter_up_'+scope)
        error=None
        if upload:
            try:
                headers,records=read_sheet(upload,'my_filter_sheet_'+scope);text=filter_text_from_sheet(columns,headers,records);filter_sql(columns,filter_rows_from_text(text,columns),md)
                digest=hashlib.sha256(upload.getvalue()+repr(records).encode()).hexdigest()
                if S.get('my_import_'+scope)!=digest:S[textkey]=text;S['my_import_'+scope]=digest
                st.success('筛选模板已填入输入框，可继续编辑')
            except Exception as e:error=str(e);st.error(error)
        else:S.pop('my_import_'+scope,None)
        raw=st.text_area('精确匹配值：每行一个；<NULL> 匹配空值',key=textkey)
        limit=int(st.number_input('最多载入行数（超出则拒绝）',1,5000,500))
        context=(identity,tuple(columns),raw,limit,error)
        if S.get('my_context')!=context:reset();S.my_context=context
        if error:reset();return
        if st.button('查询目标行 / 生成新快照',type='primary'):
            reset()
            try:
                meta,key=safe_table(owner,table,True);md={m['name']:m for m in meta}
                where,params=filter_sql(columns,filter_rows_from_text(raw,columns),md)
                rows=query('SELECT '+','.join(q(c) for c in scalar)+' FROM '+full(owner,table)+' WHERE '+where+' LIMIT %s',params+(limit+1,),limit+1)
                if not rows:raise ValueError('没有匹配行')
                if len(rows)>limit:raise ValueError('超出行数上限，请缩小筛选范围')
                original={uuid.uuid4().hex:dict(zip(scalar,row)) for row in rows}
                frame=pd.DataFrame([{'__ROWID__':token,**{m['name']:cell_text(vals[m['name']]) if m['name'] in vals else '[不支持类型]' for m in meta}} for token,vals in original.items()])
                token=uuid.uuid4().hex
                S.my_snapshot={'owner':owner,'table':table,'original':original,'scalar':scalar,'key':key,'definition':inspect_definition(meta,key),'frame':frame,'token':token,'xlsx':excel(frame,token,meta)}
            except Exception as e:st.error('查询失败：'+str(e))
        result_panel();snap=S.get('my_snapshot')
        if not snap:return
        st.success(f'匹配 {len(snap["original"])} 行');st.dataframe(snap['frame'],hide_index=True)
        if mode=='删除指定行':
            st.error('删除前备份；级联和触发器可能影响其他表。字段快照不是完整备份。')
            st.download_button('下载选中范围字段快照（非完整备份）',snap['xlsx'],table+'_before_delete.xlsx')
            df=snap['frame'].copy();df.insert(0,'选择删除',False)
            chosen=st.data_editor(df,disabled=list(snap['frame'].columns),hide_index=True,key='my_delete_'+snap['token'])
            tokens=chosen[chosen['选择删除']]['__ROWID__'].tolist();sig=(snap['token'],tuple(tokens))
            if S.get('my_plan',{}).get('sig')!=sig:S.pop('my_plan',None)
            if st.button('预览删除差异'):
                if not tokens:st.error('至少选择一行');return
                diff=[{'ROWID':token,'字段':c,'原值':txt(snap['original'][token][c]),'更新后值':'[行已删除]','状态':'待删除'} for token in tokens for c in scalar]
                S.my_plan={'sig':sig,'changes':dict.fromkeys(tokens,{}),'diff':diff}
        else:
            st.download_button('下载 Excel 更新模板',snap['xlsx'],table+'_update.xlsx')
            st.info('不得修改表头、顺序、__ROWID__、元数据或新增行。空白跳过；<NULL>置空；<EMPTY>写入空字符串。')
            upload=st.file_uploader('上传模板',type=['xlsx'],key='my_update_up_'+str(S.get('my_epoch',0)))
            if not upload:return
            try:
                import zipfile
                payload=upload.getvalue()
                if len(payload)>20*1024*1024:raise ValueError('文件超过20MB')
                with zipfile.ZipFile(io.BytesIO(payload)) as z:
                    if sum(v.file_size for v in z.infolist())>100*1024*1024:raise ValueError('Excel解压超过100MB')
                wb=load_workbook(io.BytesIO(payload),read_only=True,data_only=False)
                if '_元数据' not in wb.sheetnames or wb['_元数据']['B1'].value!=snap['token']:raise ValueError('不是当前快照模板')
                ws=wb['更新数据'];headers=['__ROWID__']+[m['name'] for m in meta]
                if ws.max_row>len(snap['original'])+1 or ws.max_column!=len(headers):raise ValueError('模板新增行列或多余格式')
                matrix=list(ws.iter_rows())
                if [c.value for c in matrix[0]]!=headers:raise ValueError('表头或顺序已修改')
                seen=set();records=[]
                for cells in matrix[1:]:
                    if all(c.value is None for c in cells):continue
                    if any(c.data_type=='f' for c in cells):raise ValueError('不能有公式')
                    values=['' if c.value is None else txt(c.value) for c in cells];token=values[0]
                    if token not in snap['original'] or token in seen:raise ValueError('未知或重复令牌')
                    seen.add(token);records.append(dict(zip(headers,values)))
                wb.close()
                if not records:raise ValueError('无数据行')
                digest=hashlib.sha256(payload).hexdigest();df=pd.DataFrame(records);df.insert(0,'选择更新',True)
                chosen=st.data_editor(df,disabled=headers,hide_index=True,key='my_choose_'+digest+snap['token'])
                cols=st.multiselect('选择待更新列',[m['name'] for m in meta if m['editable']])
                selected=chosen[chosen['选择更新']].to_dict('records');sig=(snap['token'],digest,tuple(cols),tuple(r['__ROWID__'] for r in selected))
                if S.get('my_plan',{}).get('sig')!=sig:S.pop('my_plan',None)
                if st.button('校验并预览差异'):
                    changes={};diff=[]
                    for row in selected:
                        token=row['__ROWID__'];edits={}
                        for c in cols:
                            if row[c]=='':continue
                            value=parse(row[c],md[c]);old=snap['original'][token][c]
                            if not equal(old,value,md[c]):edits[c]=value;diff.append({'ROWID':token,'字段':c,'原值':txt(old),'更新后值':txt(value),'状态':'待更新'})
                        if edits:changes[token]=edits
                    if not changes:raise ValueError('没有实际差异')
                    S.my_plan={'sig':sig,'changes':changes,'diff':diff}
            except Exception as e:st.error('模板校验失败：'+str(e));return
        plan=S.get('my_plan')
        if not plan:return
        show(plan['diff']);scope=hashlib.sha256(repr(plan['sig']).encode()).hexdigest()
        typed=st.text_input('输入完整表名确认删除：'+owner+'.'+table,key='my_delete_name_'+scope) if mode=='删除指定行' else owner+'.'+table
        approved=st.checkbox('已核对目标、差异及风险，确认提交',key='my_approve_'+scope)
        if st.button('删除选中行（提交）' if mode=='删除指定行' else '更新（提交数据库）',type='primary',disabled=not(approved and typed==owner+'.'+table)):
            try:results=write_changes(snap,plan['changes'],mode=='删除指定行');reset();S.my_result=results;st.rerun()
            except Exception as e:st.error(str(e))
    def create_panel():
        st.subheader('创建表 · 上传字段名称及样本')
        st.warning('MySQL CREATE TABLE是DDL，不能通过回滚撤销。默认建空表；样本导入失败保留表，禁止覆盖同名对象。')
        if S.get('my_create_result'):st.info(S.my_create_result)
        if S.get('my_create_diff'):
            df=show(S.my_create_diff);st.download_button('下载样本导入结果',excel(df),'sample_import_result.xlsx')
        schemas=S.my_schemas
        if not schemas:st.info('没有可见数据库');return
        default=S.get('my_database');owner=st.selectbox('目标 Database-Schema',schemas,index=schemas.index(default) if default in schemas else 0,key='my_create_owner')
        tname=st.text_input('新表名称（英文，自动转大写）',key='my_create_name')
        upload=st.file_uploader('上传表格：第一行为字段名称，其余为样本',type=['xlsx','csv'],key='my_create_upload')
        if not upload:return
        try:
            headers,records=read_sheet(upload,'my_create_sheet');digest=hashlib.sha256(upload.getvalue()).hexdigest()
            st.dataframe(pd.DataFrame(records,columns=headers).head(30),hide_index=True)
            config=[]
            for i,h in enumerate(headers):
                t,length,p,s=inference([r[h] for r in records]);t={'VARCHAR2':'VARCHAR','NUMBER':'DECIMAL','TIMESTAMP':'DATETIME'}.get(t,t)
                if t=='DATE' and any(' ' in r[h] or 'T' in r[h] for r in records):t='DATETIME'
                try:target=name(h,'字段名')
                except ValueError:target=f'COL_{i+1:03d}'
                config.append({'源字段':h,'目标字段':target,'类型':t,'字符长度':length,'数字精度':p,'小数位':min(s,30),'允许NULL':True,'主键':False})
            edited=st.data_editor(pd.DataFrame(config),disabled=['源字段'],hide_index=True,key='my_definition_'+digest,
                column_config={'类型':st.column_config.SelectboxColumn(options=['VARCHAR','TEXT','BIGINT','DECIMAL','DATE','DATETIME','TIMESTAMP','TIME'],required=True),
                    '字符长度':st.column_config.NumberColumn(min_value=1,max_value=1000,step=1),'数字精度':st.column_config.NumberColumn(min_value=1,max_value=65,step=1),'小数位':st.column_config.NumberColumn(min_value=0,max_value=30,step=1)})
            st.caption('主键可多选形成联合主键。没有主键/非空唯一索引的表可以新增，但不能用本工具安全更新/删除。MySQL类型与Oracle不同。')
            do_import=st.checkbox('建表后将所有上传样本导入新表（默认不导入）',value=False)
            definitions=edited.to_dict('records');sig=(owner,tname,digest,repr(definitions),do_import)
            if S.get('my_create_plan',{}).get('sig')!=sig:S.pop('my_create_plan',None)
            if st.button('校验字段并预览建表 SQL'):
                target=name(tname,'表名');pieces=[];meta=[];primary=[];used=set()
                for d in definitions:
                    c=name(d['目标字段'],'字段名');t=d['类型']
                    if c in used:raise ValueError('重复字段')
                    used.add(c);nullable=bool(d['允许NULL']) and not bool(d['主键'])
                    m={'name':c,'type':t,'nullable':'YES' if nullable else 'NO','char_length':None,'precision':None,'scale':None,'fsp':6,'extra':'','generation':'','default':None,'editable':True}
                    if t=='VARCHAR':
                        length=int(d['字符长度'])
                        if not 1<=length<=1000:raise ValueError('字符长度1–1000')
                        ddltype=f'VARCHAR({length})';m['char_length']=length
                    elif t=='DECIMAL':
                        p,s=int(d['数字精度']),int(d['小数位'])
                        if not 1<=p<=65 or not 0<=s<=min(p,30):raise ValueError('DECIMAL精度1–65，小数位不超过30或精度')
                        ddltype=f'DECIMAL({p},{s})';m.update(precision=p,scale=s)
                    elif t in {'DATETIME','TIMESTAMP','TIME'}:ddltype=t+'(6)'
                    elif t in {'TEXT','BIGINT','DATE'}:ddltype=t
                    else:raise ValueError('未知类型')
                    m['column_type']=ddltype;meta.append(m);pieces.append(q(c)+' '+ddltype+(' NULL' if nullable else ' NOT NULL'))
                    if d['主键']:primary.append(c)
                if primary:pieces.append('PRIMARY KEY ('+','.join(q(c) for c in primary)+')')
                ddl='CREATE TABLE '+full(owner,target)+' (\n  '+',\n  '.join(pieces)+'\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4'
                if query('SELECT COUNT(*) FROM information_schema.TABLES WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s',(owner,target))[0][0]:raise ValueError('已有同名表/视图')
                batch=[];seen=set()
                if do_import:
                    if not records:raise ValueError('没有样本可导入')
                    for row in records:
                        edits={m['name']:parse(row[d['源字段']] if row[d['源字段']]!='' else '<NULL>',m) for d,m in zip(definitions,meta)}
                        if primary:
                            key=tuple(edits[c] for c in primary)
                            if key in seen:raise ValueError('样本主键重复')
                            seen.add(key)
                        batch.append(edits)
                S.my_create_plan={'sig':sig,'ddl':ddl,'owner':owner,'table':target,'batch':batch}
            plan=S.get('my_create_plan')
            if not plan:return
            st.code(plan['ddl']+';',language='sql');typed=st.text_input('输入完整表名以确认：'+owner+'.'+plan['table'],key='my_newtable_confirm_'+hashlib.sha256(repr(sig).encode()).hexdigest())
            approved=st.checkbox('确认字段、DDL不可回滚及目标数据库',key='my_newtable_ok_'+hashlib.sha256(repr(sig).encode()).hexdigest())
            if st.button('创建表并导入样本' if do_import else '创建表',type='primary',disabled=not(approved and typed==owner+'.'+plan['table'])):
                created=False;committing=False
                S.pop('my_create_result',None);S.pop('my_create_diff',None)
                try:
                    S.mysql_conn.rollback();execute(plan['ddl']);created=True
                    if plan['batch']:
                        result=insert_batch(owner,plan['table'],plan['batch']);committing=True;S.mysql_conn.commit();S.my_create_diff=result
                    S.my_create_result='表已创建：'+owner+'.'+plan['table']+(f'；导入{len(plan["batch"])}行。' if plan['batch'] else '；未导入样本。')
                    S.pop('my_create_plan',None);tables_refresh();st.rerun()
                except Exception as e:
                    try:S.mysql_conn.rollback()
                    except Exception:pass
                    st.error(('表已创建并保留；样本提交结果可能不确定，先查询核对：' if created and committing else '表已创建并保留；样本失败已尝试回滚：' if created else '建表未确认成功，请核对是否已创建：')+str(e))
        except Exception as e:st.error('建表校验失败：'+str(e))


    def tag(kind,owner,name):return 'TT8_'+kind+'_'+hashlib.sha256(json.dumps([owner,name],ensure_ascii=True).encode()).hexdigest()[:40]
    def tokens(text):
        text=str(text or '');out=[];i=0
        while i<len(text):
            if text.startswith('--',i) or text.startswith('#',i):
                j=text.find('\n',i);i=len(text) if j<0 else j;continue
            if text.startswith('/*',i):
                j=text.find('*/',i+2);i=len(text) if j<0 else j+2;continue
            if text[i] in "'\"":
                quote=text[i];i+=1
                while i<len(text):
                    if text[i]=='\\':i+=2;continue
                    if text[i]==quote:
                        if i+1<len(text) and text[i+1]==quote:i+=2;continue
                        i+=1;break
                    i+=1
                continue
            match=re.match(r'`(?:``|[^`])*`|[A-Za-z_][A-Za-z0-9_$]*|\.',text[i:])
            if match:
                v=match.group();out.append((v[1:-1].replace('``','`') if v.startswith('`') else v).casefold());i+=len(v)
            else:i+=1
        return out
    def references(text,default,owner,name):
        ts=tokens(text);owner,name,default=owner.casefold(),name.casefold(),default.casefold()
        for i,t in enumerate(ts):
            prev=ts[i-1] if i else None
            if t==owner and i+2<len(ts) and ts[i+1]=='.' and ts[i+2]==name and prev!='.':return True
            if t==name and default==owner and prev!='.' and (i+1==len(ts) or ts[i+1]!='.'):return True
        return False
    def routines():return query('SELECT ROUTINE_SCHEMA,ROUTINE_NAME,ROUTINE_TYPE,ROUTINE_DEFINITION,ROUTINE_COMMENT FROM information_schema.ROUTINES')
    def events():return query('SELECT EVENT_SCHEMA,EVENT_NAME,EVENT_DEFINITION,EVENT_COMMENT,STATUS FROM information_schema.EVENTS')
    def associated(owner,table):
        rs=routines();targets={(owner,table)};views=query('SELECT TABLE_SCHEMA,TABLE_NAME,VIEW_DEFINITION FROM information_schema.VIEWS')
        hidden=sum(v[2] is None for v in views)+sum(r[3] is None for r in rs)
        for _ in range(25):
            previous=len(targets)
            for o,n,definition in views:
                if definition and any(references(definition,o,to,tn) for to,tn in list(targets)):targets.add((o,n))
            if len(targets)==previous:break
        else:raise ValueError('视图依赖超过25层，需DBA核对')
        matched=set()
        for _ in range(25):
            previous=len(matched)
            for o,n,t,body,comment in rs:
                if comment==tag('TABLE',owner,table) or (body and any(references(body,o,to,tn) for to,tn in targets|matched)):matched.add((o,n))
            if len(matched)==previous:break
        else:raise ValueError('过程依赖超过25层，需DBA核对')
        return [(o,n) for o,n,t,body,comment in rs if t=='PROCEDURE' and (o,n) in matched],hidden
    def linked_events(owner,procedure):
        rs=routines();targets={(owner,procedure)}
        for _ in range(25):
            previous=len(targets)
            for o,n,t,body,comment in rs:
                if t=='PROCEDURE' and body and any(references(body,o,to,tn) for to,tn in list(targets)):targets.add((o,n))
            if len(targets)==previous:break
        else:raise ValueError('调用链超过25层')
        rows=events();found=[(o,n,status) for o,n,body,comment,status in rows if comment==tag('PROC',owner,procedure) or (body and any(references(body,o,to,tn) for to,tn in targets))]
        hidden=sum(body is None for o,n,body,comment,status in rows)
        return found,hidden
    def noargs(owner,proc):return query('SELECT COUNT(*) FROM information_schema.PARAMETERS WHERE SPECIFIC_SCHEMA=%s AND SPECIFIC_NAME=%s AND ORDINAL_POSITION>0',(owner,proc))[0][0]==0
    def proc_exists(owner,proc):return bool(query("SELECT COUNT(*) FROM information_schema.ROUTINES WHERE ROUTINE_SCHEMA=%s AND ROUTINE_NAME=%s AND ROUTINE_TYPE='PROCEDURE'",(owner,proc))[0][0])
    def procedure_sql(table_owner,table,proc_owner,pname,mode,fields,body,decl,commit):
        pname=name(pname,'Procedure名称')
        if re.search(r'^\s*DELIMITER\b',body,re.I|re.M) or re.search(r'^\s*DELIMITER\b',decl,re.I|re.M):raise ValueError('只填业务内容，不包含DELIMITER客户端指令')
        if mode.startswith('插入'):
            meta,key,engine=metadata(table_owner,table);valid={m['name'] for m in meta if m['editable']}
            if not fields or any(c not in valid for c in fields):raise ValueError('目标字段无效')
            fragment=post_select_piece(body);content='INSERT INTO '+full(table_owner,table)+' ('+','.join(q(c) for c in fields)+')\n'+fragment+'\n;'
        else:content=post_sql_piece(body,'MySQL业务内容')
        lines=['CREATE PROCEDURE '+full(proc_owner,pname)+'()','SQL SECURITY DEFINER','COMMENT '+literal(tag('TABLE',table_owner,table)),'BEGIN']
        if decl.strip():lines.append(post_sql_piece(decl,'DECLARE声明'))
        if commit:lines+=['DECLARE EXIT HANDLER FOR SQLEXCEPTION','BEGIN','  ROLLBACK;','  RESIGNAL;','END;']
        lines.append(content)
        if commit:lines.append('COMMIT;')
        lines.append('END')
        return '\n'.join(lines),pname
    def with_zone(zone,fn):
        if not zone or len(zone)>100:raise ValueError('时区无效')
        old=query('SELECT @@session.time_zone')[0][0]
        try:execute('SET time_zone=%s',(zone,));return fn()
        finally:execute('SET time_zone=%s',(old,))
    def event_schedule(start,kind,n,at,weekdays,unit,zone):
        n=int(n)
        if not 1<=n<=99:raise ValueError('间隔1–99')
        if not re.fullmatch(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}',start.strip()):raise ValueError('首次时间用YYYY-MM-DD HH:MM:SS')
        first=datetime.datetime.strptime(start.strip(),'%Y-%m-%d %H:%M:%S');guard=''
        if kind in ['每天固定时刻','每周固定日期']:
            candidate=datetime.datetime.combine(first.date(),at)
            if candidate<first:candidate+=datetime.timedelta(days=1)
            first=candidate
        if kind=='每周固定日期':
            if not weekdays:raise ValueError('至少一个星期')
            if any(x not in range(7) for x in weekdays):raise ValueError('星期无效')
            guard='WEEKDAY(CURRENT_DATE()) IN ('+','.join(map(str,weekdays))+') AND MOD(FLOOR(DATEDIFF(CURRENT_DATE(),'+literal(first.date().isoformat())+')/7),'+str(n)+')=0'
            count,period=1,'DAY'
        else:count,period=(n,{'每天固定时刻':'DAY','每 N 小时':'HOUR','每 N 分钟':'MINUTE'}.get(kind,unit))
        if period not in ['SECOND','MINUTE','HOUR','DAY','WEEK','MONTH','YEAR']:raise ValueError('周期单位无效')
        stamp=first.strftime('%Y-%m-%d %H:%M:%S')
        def evaluate():
            now=query('SELECT NOW()')[0][0]
            if first<=now:raise ValueError('首次执行时间必须在未来（所选服务器时区）')
            runs=[]
            if kind=='每周固定日期':
                for base in range(0,5000,250):
                    pieces=[];params=[]
                    for i in range(base,base+250):pieces.append('SELECT DATE_ADD(CAST(%s AS DATETIME),INTERVAL %s DAY) AS T');params.extend([stamp,i])
                    dates=query('SELECT T,WEEKDAY(T),DATEDIFF(T,CAST(%s AS DATETIME)) FROM ('+' UNION ALL '.join(pieces)+') X',tuple([stamp]+params))
                    for dt,weekday,days in dates:
                        if weekday in weekdays and (days//7)%n==0:runs.append(dt)
                        if len(runs)==5:break
                    if len(runs)==5:break
                if len(runs)<5:raise ValueError('预览超出范围')
            else:
                for i in range(5):runs.append(query('SELECT DATE_ADD(CAST(%s AS DATETIME),INTERVAL %s '+period+')',(stamp,i*count))[0][0])
            return runs
        return {'start':stamp,'zone':zone,'count':count,'period':period,'guard':guard,'runs':with_zone(zone,evaluate)}
    def event_sql(job_owner,jname,proc_owner,proc,schedule,comment):
        jname=name(jname,'Job/Event名称')
        body='CALL '+full(proc_owner,proc)+'();'
        if schedule['guard']:body='IF '+schedule['guard']+' THEN\n'+body+'\nEND IF;'
        note='-- '+comment.replace('\n',' ').replace('\r',' ')[:500]
        sql='\n'.join(['CREATE EVENT '+full(job_owner,jname),f'ON SCHEDULE EVERY {schedule["count"]} {schedule["period"]} STARTS '+literal(schedule['start']),
            'ON COMPLETION PRESERVE','DISABLE','COMMENT '+literal(tag('PROC',proc_owner,proc)),'DO','BEGIN',note,body,'END'])
        return sql,jname
    def job_state(owner,event):
        rows=query('SELECT EVENT_SCHEMA,EVENT_NAME,STATUS,TIME_ZONE,STARTS,INTERVAL_VALUE,INTERVAL_FIELD,LAST_EXECUTED,DEFINER FROM information_schema.EVENTS WHERE EVENT_SCHEMA=%s AND EVENT_NAME=%s',(owner,event))
        return rows[0] if rows else None
    def tasks_panel():
        st.header('表任务');st.caption('独立服务已有表与不同数据库；Procedure/Job分别采用MySQL语法。不能自动判定所有动态依赖。')
        if st.button('刷新表任务对象与关联状态'):tables_refresh();S.pop('my_task_context',None);S.pop('my_proc_plan',None);S.pop('my_job_plan',None);st.rerun()
        schemas=S.my_schemas
        if not schemas:st.info('无可见数据库');return
        default=S.get('my_database');to=st.selectbox('目标表 Schema',schemas,index=schemas.index(default) if default in schemas else 0,key='my_task_owner')
        tables=[t for o,t in S.my_tables if o==to]
        if not tables:st.info('无可见普通表');return
        table=st.selectbox('目标表（已有表 / 新建表）',tables,key='my_task_table_'+to)
        po=st.selectbox('创建 Procedure 的 Schema（可与目标表不同）',schemas,index=schemas.index(to),key='my_proc_owner_'+to+'.'+table)
        selection=(to,table,po)
        if S.get('my_task_context',{}).get('selection')!=selection:
            S.my_task_context={'selection':selection,'token':uuid.uuid4().hex};S.pop('my_proc_plan',None);S.pop('my_job_plan',None)
        ctx=S.my_task_context;scope=ctx['token'];meta,key,engine=metadata(to,table)
        pairs,hidden=associated(to,table)
        if pairs:st.dataframe(pd.DataFrame(pairs,columns=['Schema','已有对应Procedure']),hide_index=True)
        else:st.info('可见定义/目标标记中未检出对应过程，不等于全库不存在')
        st.warning(f'可见范围中有{hidden}个视图/过程定义不可读取。动态SQL、外部调度、不可见对象无法穷尽。需DBA核对；MySQL无Oracle式完整依赖关系视图，不按名称猜测。')
        ack=st.checkbox('我已结合DBA/业务方核对可见范围、动态SQL及外部调度，不会重复创建',key='my_task_ack_'+scope)
        if not ack:S.pop('my_proc_plan',None);S.pop('my_job_plan',None)
        if st.checkbox('创建存储过程 - Procedure',disabled=bool(pairs),key='my_want_proc_'+scope):
            with st.expander('Procedure固定格式与自定义内容',expanded=True):
                pname=st.text_input('Procedure名称（英文，自动转大写）',value=('P_'+table)[:64],key='my_pname_'+scope)
                mode=st.selectbox('Procedure模板类型',['插入查询结果（INSERT ... SELECT）','自定义 SQL（固定外层模板）'],key='my_pmode_'+scope)
                fields=st.multiselect('INSERT目标字段',[m['name'] for m in meta if m['editable']],default=[m['name'] for m in meta if m['editable']],key='my_pcols_'+scope) if mode.startswith('插入') else []
                seed='-- 请替换无数据示例为实际查询\nSELECT '+','.join('NULL AS '+q(c) for c in fields)+'\nWHERE 1=0' if mode.startswith('插入') else '-- 填写MySQL业务语句，不要粘贴外层CREATE或DELIMITER\nDO 0;'
                body=st.text_area('自定义查询SQL（SELECT/WITH）' if mode.startswith('插入') else '自定义MySQL执行内容',value=seed,height=220,key='my_pbody_'+scope+hashlib.sha256(repr(fields).encode()).hexdigest())
                decl=st.text_area('DECLARE声明（可选；每条声明写完整DECLARE ...;）',key='my_pdecl_'+scope)
                commit=st.checkbox('过程成功COMMIT；异常ROLLBACK并RESIGNAL',value=True,key='my_pcommit_'+scope)
                st.warning('只创建，不运行。MySQL没有Oracle INVALID修复流程；已有过程禁止DROP/替换。创建成功不保证业务引用、权限和运行结果正确，须在测试库验证。')
                sig=(selection,pname,mode,tuple(fields),body,decl,commit,ack)
                if S.get('my_proc_plan',{}).get('sig')!=sig:S.pop('my_proc_plan',None)
                if st.button('校验并预览 Procedure SQL'):
                    try:
                        if not ack:raise ValueError('先确认关联核对')
                        if associated(to,table)[0]:raise ValueError('表已有对应Procedure')
                        sql,p=procedure_sql(to,table,po,pname,mode,fields,body,decl,commit)
                        if query('SELECT COUNT(*) FROM information_schema.ROUTINES WHERE ROUTINE_SCHEMA=%s AND ROUTINE_NAME=%s',(po,p))[0][0]:raise ValueError('同名过程/函数已存在')
                        S.my_proc_plan={'sig':sig,'sql':sql,'name':p}
                    except Exception as e:st.error(str(e))
                plan=S.get('my_proc_plan')
                if plan:
                    st.code(plan['sql'],language='sql')
                    st.download_button('下载 Procedure SQL 模板',('DELIMITER $$\n'+plan['sql']+'$$\nDELIMITER ;\n').encode(),plan['name']+'.sql')
                    typed=st.text_input('输入Procedure完整名称确认：'+po+'.'+plan['name'],key='my_pconfirm_'+hashlib.sha256(repr(sig).encode()).hexdigest());approved=st.checkbox('确认DDL及业务代码，仅创建不运行',key='my_pok_'+hashlib.sha256(repr(sig).encode()).hexdigest())
                    if st.button('创建 Procedure（不运行）',type='primary',disabled=not(approved and typed==po+'.'+plan['name'])):
                        try:
                            if not ack or associated(to,table)[0] or proc_exists(po,plan['name']):raise ValueError('关联对象已变化或已经存在，请刷新')
                            S.mysql_conn.rollback();execute(plan['sql'])
                            if not proc_exists(po,plan['name']):raise ValueError('未确认创建结果')
                            ctx['proc_result']=po+'.'+plan['name'];S.pop('my_proc_plan',None);st.rerun()
                        except Exception as e:st.error('创建未确认成功，DDL可能已生效，请核对：'+str(e))
                if ctx.get('proc_result'):st.success('Procedure已创建，未运行：'+ctx['proc_result'])
        if st.checkbox('创建定时任务 - Job',key='my_want_job_'+scope):
            with st.expander('Job / MySQL Event固定格式与自定义内容',expanded=True):
                if ctx.get('job_result'):
                    jr=ctx['job_result'];st.info(jr['message']);state=job_state(jr['owner'],jr['name'])
                    if state:st.dataframe(pd.DataFrame([state],columns=['数据库','Event','状态','时区','首次时间','周期数','周期单位','最近执行','Definer']),hide_index=True)
                    if st.button('刷新Job状态'):
                        state=job_state(jr['owner'],jr['name'])
                        if state:st.dataframe(pd.DataFrame([state]),hide_index=True)
                        st.info('MySQL Event错误/运行细节需DBA查服务器日志；此工具不伪造运行历史。')
                    if state and state[2]=='DISABLED':
                        enable_ok=st.checkbox('确认启用刚创建Event，不立即运行',key='my_enable_existing_'+scope)
                        if st.button('启用刚创建的Job',disabled=not enable_ok):
                            try:
                                def enable_existing():
                                    if query('SELECT @@global.event_scheduler')[0][0]!='ON':raise ValueError('event_scheduler未ON，请DBA启用')
                                    if datetime.datetime.strptime(jr['start'],'%Y-%m-%d %H:%M:%S')<=query('SELECT NOW()')[0][0]:raise ValueError('首次时间已过，请DBA调整计划')
                                    definitions=query('SELECT EVENT_DEFINITION,EVENT_COMMENT FROM information_schema.EVENTS WHERE EVENT_SCHEMA=%s AND EVENT_NAME=%s',(jr['owner'],jr['name']))
                                    if not definitions or tuple(definitions[0])!=tuple(jr['definition']):raise ValueError('Event定义已变化，请刷新核对，不自动启用')
                                    if any((eo,en)!=(jr['owner'],jr['name']) for eo,en,status in linked_events(jr['procedure_owner'],jr['procedure'])[0]):raise ValueError('已出现其他对应Event，禁止重复启用')
                                    execute('ALTER EVENT '+full(jr['owner'],jr['name'])+' ENABLE')
                                with_zone(jr['zone'],enable_existing);st.rerun()
                            except Exception as e:st.error('启用未确认，需查询状态：'+str(e))
                method=st.selectbox('Procedure关联选择方式',['目标表已检出关联Procedure','手动选择已有Procedure（须人工确认）'],key='my_jmethod_'+scope)
                if method.startswith('手动'):
                    pso=st.selectbox('已有Procedure所属Schema',schemas,key='my_existing_proc_owner_'+scope);candidate=[(o,n) for o,n,t,b,c in routines() if o==pso and t=='PROCEDURE']
                else:candidate=associated(to,table)[0]
                available=[];existing=[];unknown_events=0
                for o,p in candidate:
                    if not noargs(o,p):continue
                    jobs,hidden_jobs=linked_events(o,p);unknown_events=max(unknown_events,hidden_jobs)
                    if jobs:existing.extend([(o+'.'+p,jo,jn,status) for jo,jn,status in jobs])
                    else:available.append((o,p))
                if unknown_events:st.warning(f'{unknown_events}个Event定义不可读取，请DBA核对；未检出不等于没有对应任务。')
                if existing:st.dataframe(pd.DataFrame(existing,columns=['Procedure','已有Event库','Event','状态']),hide_index=True)
                if not available:st.info('没有无Job的有效无参数Procedure；可先创建或手动确认关联');S.pop('my_job_plan',None);return
                labels=[o+'.'+p for o,p in available];label=st.selectbox('Job调用的Procedure（没有对应Event）',labels,key='my_jproc_'+scope+hashlib.sha256(repr(available).encode()).hexdigest());pso,p=available[labels.index(label)]
                manual_ok=st.checkbox('确认手动所选Procedure服务当前目标表',key='my_jmanual_'+scope+label) if method.startswith('手动') else True
                jo=st.selectbox('创建Job的Schema（可与Procedure不同）',schemas,index=schemas.index(pso) if pso in schemas else 0,key='my_job_owner_'+scope+label)
                jname=st.text_input('Job名称（MySQL Event，英文自动大写）',value=('JOB_'+table)[:64],key='my_jname_'+scope)
                zone=st.text_input('调度时区（地区名须服务器已加载时区表）',value='+00:00',key='my_jzone_'+scope)
                tomorrow=(query('SELECT NOW()')[0][0]+datetime.timedelta(days=1)).strftime('%Y-%m-%d')
                start=st.text_input('首次执行时间 YYYY-MM-DD HH:MM:SS（所选时区，须未来）',value=tomorrow+' 21:30:00',key='my_jstart_'+scope)
                kind=st.selectbox('重复执行计划',['每天固定时刻','每周固定日期','每 N 小时','每 N 分钟','自定义 Event 周期'],key='my_jkind_'+scope)
                n=int(st.number_input('间隔N',1,99,1,key='my_jn_'+scope));at=datetime.time(21,30);days=[];unit='DAY'
                if kind in ['每天固定时刻','每周固定日期']:at=st.time_input('每天/每周执行时刻',value=at,key='my_jat_'+scope)
                if kind=='每周固定日期':days=st.multiselect('星期（0=MON ... 6=SUN）',list(range(7)),default=[0],key='my_jdays_'+scope)
                if kind=='自定义 Event 周期':unit=st.selectbox('周期单位（MySQL原生单位，不是Oracle日历字符串）',['SECOND','MINUTE','HOUR','DAY','WEEK','MONTH','YEAR'],key='my_junit_'+scope)
                comment=st.text_input('Job说明（可选）',key='my_jcomment_'+scope);enable=st.checkbox('创建后按计划启用Job（默认停用）',value=False,key='my_jactive_'+scope)
                scheduler=query('SELECT @@global.event_scheduler')[0][0];st.caption('服务器event_scheduler='+str(scheduler)+'；工具不修改全局开关。每周计划用每日Event+星期/周间隔守卫，代码会明确展示。')
                st.warning('核对增量/去重、权限和事务策略。Job创建/启用不等于业务运行成功；默认只创建停用Event。不提供NEXT_RUN实际字段，预览仅为服务器计算的预计业务执行时间。')
                sig=(selection,jo,jname,pso,p,start,kind,n,str(at),tuple(days),unit,zone,comment,enable,ack,manual_ok)
                if S.get('my_job_plan',{}).get('sig')!=sig:S.pop('my_job_plan',None)
                if st.button('校验并预览 Job SQL / 未来5次时间'):
                    try:
                        if not ack or not manual_ok:raise ValueError('先确认关联核对')
                        if linked_events(pso,p)[0]:raise ValueError('Procedure已有Event，禁止重复')
                        if not proc_exists(pso,p) or not noargs(pso,p):raise ValueError('所选过程不适合调度')
                        schedule=event_schedule(start,kind,n,at,days,unit,zone);sql,jn=event_sql(jo,jname,pso,p,schedule,comment)
                        if query('SELECT COUNT(*) FROM information_schema.EVENTS WHERE EVENT_SCHEMA=%s AND EVENT_NAME=%s',(jo,jn))[0][0]:raise ValueError('同名Event已存在')
                        S.my_job_plan={'sig':sig,'sql':sql,'name':jn,'schedule':schedule}
                    except Exception as e:st.error(str(e))
                plan=S.get('my_job_plan')
                if plan:
                    st.code(plan['sql'],language='sql');st.dataframe(pd.DataFrame({'服务器计算的预计业务执行时间':plan['schedule']['runs']}),hide_index=True)
                    exported='SET time_zone='+literal(zone)+';\nDELIMITER $$\n'+plan['sql']+'$$\nDELIMITER ;\n'+('ALTER EVENT '+full(jo,plan['name'])+' ENABLE;\n' if enable else '-- 默认保持DISABLE\n')
                    st.download_button('下载 Job SQL 模板',exported.encode(),plan['name']+'.sql')
                    typed=st.text_input('输入Job完整名称确认：'+jo+'.'+plan['name'],key='my_jconfirm_'+hashlib.sha256(repr(sig).encode()).hexdigest());approved=st.checkbox('确认过程、时区、计划及自动运行风险',key='my_jok_'+hashlib.sha256(repr(sig).encode()).hexdigest())
                    if st.button('创建Job并按计划启用' if enable else '创建Job（保持停用）',type='primary',disabled=not(approved and typed==jo+'.'+plan['name'])):
                        created=False
                        try:
                            if not ack or not manual_ok or linked_events(pso,p)[0]:raise ValueError('重复关联或未确认')
                            if enable and query('SELECT @@global.event_scheduler')[0][0]!='ON':raise ValueError('请DBA先启用服务器event_scheduler；可取消启用选项只建停用Event')
                            event_schedule(start,kind,n,at,days,unit,zone)
                            S.mysql_conn.rollback();with_zone(zone,lambda:execute(plan['sql']));created=True
                            state=job_state(jo,plan['name'])
                            if not state or state[2]!='DISABLED':raise ValueError('未确认停用创建状态')
                            if enable:
                                def enable_new():
                                    if datetime.datetime.strptime(plan['schedule']['start'],'%Y-%m-%d %H:%M:%S')<=query('SELECT NOW()')[0][0]:raise ValueError('首次时间已过，请更新计划')
                                    if any((eo,en)!=(jo,plan['name']) for eo,en,status in linked_events(pso,p)[0]):raise ValueError('出现其他对应Event，停止启用')
                                    execute('ALTER EVENT '+full(jo,plan['name'])+' ENABLE')
                                with_zone(zone,enable_new)
                            state=job_state(jo,plan['name'])
                            if not state or state[2]!=('ENABLED' if enable else 'DISABLED'):raise ValueError('启用结果未确认')
                            ctx['job_result']={'owner':jo,'name':plan['name'],'procedure_owner':pso,'procedure':p,'definition':query('SELECT EVENT_DEFINITION,EVENT_COMMENT FROM information_schema.EVENTS WHERE EVENT_SCHEMA=%s AND EVENT_NAME=%s',(jo,plan['name']))[0],'zone':zone,'start':plan['schedule']['start'],'message':'Job/Event已创建'+('并按计划启用' if enable else '，保持停用')+'，不立即运行。'}
                            S.pop('my_job_plan',None);st.rerun()
                        except Exception as e:st.error(('Event可能已创建并保留，未自动删除：' if created else '创建未确认，先核对对象是否存在：')+str(e))


    with st.sidebar:
        with st.form('my_connect'):
            host=st.text_input('主机名','localhost');port=int(st.number_input('端口',1,65535,3306));database=st.text_input('默认数据库 / Schema（可选）','')
            user=st.text_input('用户名','');password=st.text_input('密码',type='password')
            tls=st.checkbox('使用TLS并验证证书及主机名（建议）',value=True);ca=st.text_input('可选TLS CA证书路径（留空用系统CA）')
            connect=st.form_submit_button('连接 / 重新连接')
        if not tls:st.warning('未启用TLS，请仅在获批准的可信网络使用；密码不会写入脚本，但连接可能未加密。')
        if connect:
            old=S.pop('mysql_conn',None)
            if old:
                try:old.close()
                except Exception:pass
            reset()
            for k in ['my_tables','my_schemas','my_database','my_task_context','my_create_plan','my_create_result','my_create_diff']:S.pop(k,None)
            newconn=None
            try:
                kwargs={'host':host.strip(),'port':port,'user':user.strip(),'password':password,'database':database.strip() or None,'charset':'utf8mb4','autocommit':False,'connect_timeout':15,'read_timeout':30,'write_timeout':30}
                if tls:kwargs.update(ssl_ca=ca.strip() or None,ssl_verify_cert=True,ssl_verify_identity=True)
                newconn=pymysql.connect(**kwargs);S.mysql_conn=newconn
                version=query('SELECT VERSION()')[0][0]
                if 'mariadb' in version.lower() or int(version.split('.')[0])<8:raise ValueError('当前通道适配MySQL 8.0+；未宣称兼容MariaDB/旧版MySQL')
                modes=query('SELECT @@session.sql_mode')[0][0].split(',')
                if 'STRICT_TRANS_TABLES' not in modes:modes.append('STRICT_TRANS_TABLES')
                execute('SET SESSION sql_mode=%s',(','.join(m for m in modes if m),));execute("SET time_zone='+00:00'");execute('SET SESSION innodb_lock_wait_timeout=5')
                tables_refresh();S.my_database=query('SELECT DATABASE()')[0][0] or database.strip();S.my_login=query('SELECT CURRENT_USER()')[0][0]
                S.my_connection_epoch=S.get('my_connection_epoch',0)+1;st.success('已连接 MySQL '+version)
            except Exception as e:
                if newconn:
                    try:newconn.close()
                    except Exception:pass
                for k in ['mysql_conn','my_tables','my_schemas']:S.pop(k,None)
                st.error('连接失败：'+str(e))
    if 'mysql_conn' not in S or 'my_tables' not in S:st.info('先连接MySQL数据库');return
    panel=st.radio('选择功能板块',['① 表数据维护（更新 / 新增 / 删除）','② 创建表（上传字段及样本）','③ 表任务'],horizontal=True,key='my_main_panel')
    context=(panel,S.get('my_connection_epoch'))
    if S.get('my_panel_context')!=context:reset();S.my_panel_context=context
    try:
        if panel.startswith('①'):maintenance()
        elif panel.startswith('②'):create_panel()
        else:tasks_panel()
    except Exception as e:st.error('操作未确认成功；请核对数据库实际状态：'+str(e))

def app():
    import streamlit as st
    st.set_page_config(page_title='数据库数据维护与建表工具',layout='wide')
    kind=st.sidebar.selectbox('数据库类型',['Oracle','MySQL'],key='database_kind_v8')
    S=st.session_state
    if S.get('_active_database_kind')!=kind:
        for key in ['conn','mysql_conn']:
            conn=S.get(key)
            if conn:
                try:conn.close()
                except Exception:pass
        for key in list(S):
            if key not in ['database_kind_v8','_active_database_kind']:S.pop(key,None)
        S['_active_database_kind']=kind
    if kind=='Oracle':oracle_app()
    else:mysql_app()


if __name__=='__main__':
    if os.environ.get('ORACLE_UPDATE_APP')=='1': app()
    else:
        try: launch()
        except Exception as e:
            print('启动失败：',e)
            input('请检查 Python、pip、网络；按 Enter 退出…')
