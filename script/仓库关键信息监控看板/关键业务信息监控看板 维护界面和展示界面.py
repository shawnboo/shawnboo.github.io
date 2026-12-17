#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""运作看板 · 单文件。Python 3.10+。
双击或 python 本脚本；首次运行如缺少 oracledb，会征求同意后 pip 安装。
预安装：python -m pip install oracledb "openpyxl>=3.1.5,<4" "defusedxml>=0.7.1,<1"
服务器：python 本脚本 --host 0.0.0.0 --port 8501 --no-browser
无页面访问口令；对外部署仅限受控内网，建议通过网络层限制访问。
Docker 单副本：挂载 /data，设置 DASHBOARD_DATA_DIR=/data。
SQLite 内含历史数据，必须挂载持久卷并备份；请勿运行多个实例共享数据库。
SQL/原始凭据嵌入本文件，不返回浏览器；连接信息直接取自内嵌SQL注释，无需用户输入；请限制脚本文件权限。
Oracle 老版本需要 Thick：设置 ORACLE_CLIENT_LIB_DIR 指向已安装 Instant Client。
业务时区固定 UTC+8；ISO 周一至周日。快照在周日20:00触发新查询；
20:00–21:00内首次成功可迟到补录并标记延迟；错过窗口不伪造历史库存。
DC SQL 原附件截止当日00:00，默认修正截止当日24:00，以便今日跟进。
--original-dc-window 保留原附件窗口。SUM NULL 保留为缺失，不自行转成0。
DC Gross Inv Diff Goal 原文0.02有歧义：本实现默认0.02%（百分数输入）；
若实际为比例0.02=2%，设置 DC_DIFF_GOAL_PERCENT=2。
出勤按日独立存储；旧周出勤保留在manual/audit中，不自动摊分为日数据。
单文件双页面：/ 或 /dashboard 展示；/maintenance 填写、补录和审计，共用数据库。
页面分流不是身份认证或角色权限隔离；仍仅限受控内网。
展示默认最近7日（含当天）/最近5周（含本周），录入日期或周与查看范围互相独立。
人工库存补录仅限已过周日20:00的历史周；标记来源、保留修改审计，不能覆盖自动快照。
三类审计历史保留原表，按需筛选分页读取，中文展示前后值；姓名为自填标签。
展示表格支持XLSX下载；维护5类模块支持XLSX模板校验预览及原子导入。
SQL刷新采用最多4条并行、按完成顺序发布、只读连接池/预取及批量缓存。
刷新进度使用轻量状态接口，不每2秒重传全历史或重绘全图；数据变化才读取，周期仍15分钟。
可设置DASHBOARD_SQL_POOL=0回退直连，DASHBOARD_SQL_WORKERS=1..4调整并发；不改SQL/查询范围/原超时。
预测更新入口兼容Forecast.xlsx八列；显式确认后直接在Oracle SHABO1.FORECAST执行DELETE+INSERT单事务。
关键业务数据入口读取FY27 DC/CDC报表的已保存公式缓存；A列周序从配置的2026/36跨年。
通过连接更新：由Python运行账号只读检索固定共享目录两份报表，DC/CDC统一事务写入。
每周一北京时间08:45自动连接更新两份FY27报表；起始2026/36，系统人员标签自动记录。
同周成功仅执行一次，成功标记与业务同事务；失败周一当天约5分钟重试，重启有保护租约。
北京时间周日20:00检查本周Safety Issues/near miss/incident & accident，三项全部空才补0；任一已填整组保持不变。
DC质量/CDC质量/安全、DC效率/CDC效率独立更新周和人员；周日20点后当天重启可补检查一次，周一不再执行旧归零任务。旧历史保留。
Windows直接访问内嵌UNC；Linux/Docker先挂载共享目录并设置CRITICAL_REPORT_DIR。
库存差异比例乘100存为看板百分数；只更新有效来源指标，保留Safety和其他业务字段；AD为Packing Parcel。
预测替换前备份八字段到SQLite；不使用TRUNCATE。旧库存快照冻结预测不改，当前预测缓存全量同步。
上传最多5MB/2000行；新增版本0，已有记录必须带当前版本，任意行失败整批不写入。
库存差值=实际-预测；预测为0或缺失时达成率为N/A，不进行按日折算。
无需浏览器打开即可调度，但进程必须运行、电脑不可睡眠、数据库网络须可达。
"""
import os, sys, re, json, math, sqlite3, threading, time, webbrowser, argparse, traceback
from pathlib import Path
from datetime import datetime, date, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit, parse_qs
from concurrent.futures import ThreadPoolExecutor, as_completed, wait
from decimal import Decimal
from contextlib import contextmanager

SQL_FILES = {'CDC Blocked Article.sql': '/* \nHost&Port&Database:`dscn085-lx2310.ikea.com:1521/acd085db.ikea.com` , \nUsername:`SHABO1` , \nPassword:`REDACTED` \n*/\n\n\nWITH artscnetvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) , main AS\n(\n\tSELECT  a.partno\n\t       ,a.partrev\n\t       ,a.amooncr\n\t       ,b.singlenetvolm3\n\t       ,a.amooncr * b.singlenetvolm3 AS blocked_net_m3\n\tFROM ast085.ASTRO_VIEW_CNT_G08T1 a\n\tLEFT JOIN artscnetvol b\n\tON a.partno = b.itemno AND a.partrev = b.bucodsup\n\tWHERE a.lockcode IN (443, 445)\n\tAND a.carrstat = 6\n\tAND a.carrtype <> 6 \n)\nSELECT  SUM(blocked_net_m3) "MFU blocked article (m3)"\n       ,COUNT(distinct partno) "MFU blocked article (qty)"\nFROM main', 'CDC Current Stock.sql': '/* \nHost&Port&Database:`dscn085-lx2310.ikea.com:1521/acd085db.ikea.com` , \nUsername:`SHABO1` , \nPassword:`REDACTED` \n*/\n\nWITH stock_general_info AS\n(\n\tSELECT  partno\n\t       ,partrev\n\t       ,SUM(amooncr)      AS stock_qty\n\t       ,SUM(carrvol/1000) AS stock_gro_vol\n\tFROM ast085.astro_view_cnt_g08t1\n\tWHERE carrtype <> 6\n\tAND carrstat = 6\n\tAND amooncr <> 0\n\tGROUP BY  partno\n\t         ,partrev\n) , artscnetvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) , stock_info AS\n(\n\tSELECT  a.partno\n\t       ,a.partrev\n\t       ,a.stock_qty\n\t       ,a.stock_gro_vol\n\t       ,b.singlenetvolm3\n\t       ,a.stock_qty * b.singlenetvolm3 AS stock_net_vol\n\tFROM stock_general_info a\n\tLEFT JOIN artscnetvol b\n\tON a.partno = b.itemno AND a.partrev = b.bucodsup\n) , stock_info_summary AS\n(\n\tSELECT  a.partno\n\t       ,SUM(a.stock_gro_vol) stock_gro_vol_m3\n\t       ,SUM(a.stock_net_vol) stock_net_vol_m3\n\t       ,SUM(a.stock_qty) stock_pcs\n\tFROM stock_info a\n\tGROUP BY  a.partno\n) , pmha_range AS\n(\n\tSELECT  partno\n\t       ,pmha\n\t       ,CASE WHEN pmha IN (\'24PA\',\'25PA\',\'26PA\',\'24PF\',\'26PF\') THEN \'Parcel\'  ELSE \'Truck\' END "_Range Type"\n\t       ,partdsc1\n\tFROM\n\t(\n\t\tSELECT  partno\n\t\t       ,pmha\n\t\t       ,partdsc1\n\t\t       ,ROW_NUMBER() over(PARTITION BY partno ORDER BY  pmha) AS rn\n\t\tFROM ast085.l62t1\n\t)\n\tWHERE rn = 1 \n) , main AS\n(\n\tSELECT  a.partno\n\t       ,c.partdsc1\n\t       ,c."_Range Type"\n\t       ,a.stock_gro_vol_m3\n\t       ,a.stock_net_vol_m3\n\t       ,a.stock_pcs\n\tFROM stock_info_summary a\n\tLEFT JOIN pmha_range c\n\tON a.partno = c.partno\n)\nSELECT  "_Range Type"\n       ,SUM(stock_net_vol_m3) "_MFU TJ Stock (m3)"\nFROM main\nGROUP BY  "_Range Type"', 'CDC MIP Inbound.sql': '/* \nHost&Port&Database:`dscn085-lx2310.ikea.com:1521/acd085db.ikea.com` ,\nUsername:`SHABO1` ,\nPassword: `REDACTED` \n*/\n\nWITH artvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) , oplogs AS\n(\n\tSELECT  divbumap.divcode buc\n\t       ,divbumap.butype but\n\t       ,g32t90.butypecr\n\t       ,g32t90.bucodecr\n\t       ,l16t3.datreg dat\n\t       ,l16t3.l16lcode lcode\n\t       ,l16t3.partno art\n\t       ,l16t3.partrev supp\n\t       ,l16t3.carrno\n\t       ,l16t3.ecarrno\n\t       ,l16t3.l16qty qty\n\t       ,l16t3.l54movet mt\n\t       ,l16t3.l16destc repl\n\t       ,l16t3.g08stort stype\n\t       ,l16t3.carrtype\n\t       ,l16t3.l16delid csm\n\t       ,X08T3.x08rcode\n\t       ,artvol.singlenetvolm3\n\t       ,l16t3.l16qty*artvol.singlenetvolm3 netvolm3\n\tFROM ast085.l16t3\n\tLEFT JOIN ast085.g32t90\n\tON l16t3.SHORTG32 = G32T90.SHORTG32\n\tLEFT JOIN ast085.divbumap\n\tON l16t3.divcode = divbumap.divcode\n\tLEFT JOIN ast085.X08T3\n\tON ast085.l16t3.x08seqno = ast085.X08T3.x08seqno\n\tLEFT JOIN artvol\n\tON ast085.l16t3.partno = artvol.itemno AND ast085.l16t3.partrev = artvol.bucodsup\n\tWHERE ast085.l16t3.l16lcode IN (\'1\', \'3\', \'7\')\n\tAND ast085.l16t3.partrev <> \'10000\'\n\tAND ast085.l16t3.datreg > trunc(sysdate + 8/24)-36\n\tAND ast085.l16t3.datreg < trunc(sysdate + 8/24) + 1 \n) , main AS\n(\n\tSELECT  oplogs.buc "_BU Code"\n\t       ,oplogs.but "_BU Type"\n\t       ,to_char(oplogs.dat,\'yyyy/mm/dd\') "_Date"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'SUP\' THEN oplogs.qty else 0 end) "_CDC Inbound DD pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'DT\' AND oplogs.bucodecr = \'012\' THEN oplogs.qty else 0 end) "_CDC Inbound HF pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'DT\' AND oplogs.bucodecr IN (\'294\',\'319\') THEN oplogs.qty else 0 end) "_CDC Inbound LF pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'LSC\' AND oplogs.bucodecr IN (\'2940\',\'1314\') THEN oplogs.qty else 0 end) "_CDC Inbound Parcel INTERNAL RETURN pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'LSC\' AND oplogs.bucodecr NOT IN (\'2940\',\'1314\') THEN oplogs.qty else 0 end) "_CDC Inbound Truck INTERNAL RETURN pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND (oplogs.csm is null or trim(oplogs.butypecr) NOT IN (\'SUP\',\'DT\',\'LSC\')) AND oplogs.x08rcode IN (\'220\',\'240\') THEN oplogs.qty else 0 end) "_CDC Inbound Store Return pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND (oplogs.csm is null or trim(oplogs.butypecr) NOT IN (\'SUP\',\'DT\',\'LSC\')) AND oplogs.x08rcode <> \'240\' THEN oplogs.qty else 0 end) "_CDC Created Other pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'3\' AND oplogs.mt IN (\'3\',\'5\') AND oplogs.repl IN (\'3\',\'4\') THEN oplogs.qty else 0 end) "_Repl pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'7\' AND oplogs.qty > \'0\' THEN oplogs.qty else 0 end) "_Man Repl pcs"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'SUP\' THEN oplogs.netvolm3 else 0 end) "_CDC Inbound DD vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'DT\' AND oplogs.bucodecr = \'012\' THEN oplogs.netvolm3 else 0 end) "_CDC Inbound HF vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'DT\' AND oplogs.bucodecr IN (\'294\',\'319\') THEN oplogs.netvolm3 else 0 end) "_CDC Inbound LF vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'LSC\' AND oplogs.bucodecr IN (\'2940\',\'1314\') THEN oplogs.netvolm3 else 0 end) "_CDC Inbound Parcel INTERNAL RETURN vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND trim(oplogs.butypecr) = \'LSC\' AND oplogs.bucodecr NOT IN (\'2940\',\'1314\') THEN oplogs.netvolm3 else 0 end) "_CDC Inbound Truck INTERNAL RETURN vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND (oplogs.csm is null or trim(oplogs.butypecr) NOT IN (\'SUP\',\'DT\',\'LSC\')) AND oplogs.x08rcode IN (\'220\',\'240\') THEN oplogs.netvolm3 else 0 end) "_CDC Inbound Store Return vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'1\' AND (oplogs.csm is null or trim(oplogs.butypecr) NOT IN (\'SUP\',\'DT\',\'LSC\')) AND oplogs.x08rcode <> \'240\' THEN oplogs.netvolm3 else 0 end) "_CDC Created Other vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'3\' AND oplogs.mt IN (\'3\',\'5\') AND oplogs.repl IN (\'3\',\'4\') THEN oplogs.netvolm3 else 0 end) "_Repl vol"\n\t       ,SUM(case WHEN oplogs.but = \'CDC\' AND oplogs.lcode = \'7\' AND oplogs.netvolm3 > \'0\' THEN oplogs.netvolm3 else 0 end) "_Man Repl vol"\n\tFROM oplogs\n\tGROUP BY  oplogs.buc\n\t         ,oplogs.but\n\t         ,to_char(oplogs.dat,\'yyyy/mm/dd\')\n)\nSELECT  "_Date"\n       ,"_CDC Inbound DD vol" + "_CDC Inbound HF vol" + "_CDC Inbound LF vol" + "_CDC Inbound Parcel INTERNAL RETURN vol" + "_CDC Inbound Truck INTERNAL RETURN vol" + "_CDC Inbound Store Return vol" AS "_MFU TJ Inbound (m3)"\nFROM main\nORDER BY "_Date" asc', 'CDC MIP Outbound.sql': '/* \nHost&Port&Database:`dscn085-lx2310.ikea.com:1521/acd085db.ikea.com` , \nUsername:`SHABO1` , \nPassword:`REDACTED` \n*/\n\nWITH delivered AS\n(\n\tSELECT  l16t3.datreg datestamp\n\t       ,divbumap.divcode buc\n\t       ,divbumap.butype but\n\t       ,l16t3.l16lcode lcode\n\t       ,l62t1.partno art\n\t       ,l62t1.partrev sup\n\t       ,l16t3.ordtype ot\n\t       ,l16t3.ocarrno ocarrno\n\t       ,o42t2.shorto42 shorto42\n\t       ,o42t2.ocquant qty\n\t       ,o42t2.shorto06 shorto06\n\t       ,o42t2.shorto08 shorto08\n\t       ,o06t1.ordno ordno\n\t       ,o06t1.shorto04 shorto04\n\tFROM ast085.l16t3\n\tLEFT JOIN ast085.o42t2 --Package Content \n\tON ast085.l16t3.ocarrno = ast085.o42t2.ocarrno\n\tLEFT JOIN ast085.l62t1\n\tON ast085.o42t2.shortl62 = ast085.l62t1.shortl62\n\tLEFT JOIN ast085.divbumap\n\tON ast085.l16t3.divcode = ast085.divbumap.divcode\n\tLEFT JOIN ast085.o06t1\n\tON ast085.o42t2.shorto06 = ast085.o06t1.shorto06\n\tWHERE ast085.l16t3.l16lcode = \'52\'\n\tAND ast085.l16t3.datreg BETWEEN trunc(sysdate + 8/24) - 36 AND trunc(sysdate + 8/24)+1 \n) , picked AS\n(\n\tSELECT  l16lcode\n\t       ,ocarrno\n\tFROM ast085.l16t3\n\tWHERE l16lcode IN (\'16\', \'18\')\n\tAND ast085.l16t3.datreg between trunc(sysdate + 8/24) -43 and trunc(sysdate + 8/24) + 1 \n) , opinfo AS\n(\n\tSELECT  delivered.datestamp datestamp\n\t       ,delivered.buc buc\n\t       ,delivered.but but\n\t       ,delivered.lcode lcode\n\t       ,delivered.art art\n\t       ,delivered.sup sup\n\t       ,delivered.ot ot\n\t       ,delivered.ocarrno\n\t       ,delivered.shorto42 o42\n\t       ,delivered.qty\n\t       ,delivered.shorto06 o06\n\t       ,delivered.shorto08 o08\n\t       ,delivered.ordno ordno\n\t       ,delivered.shorto04 o04\n\t       ,picked.l16lcode picktype\n\tFROM delivered -- TrPac Delivered pallets AND content \n\tLEFT JOIN picked\n\tON delivered.ocarrno = picked.ocarrno -- picked full/pick \n) , artscnetvol AS\n(\n\tSELECT  itemno\n\t       ,bucodsup\n\t       ,scnetvol/1000 singlenetvolm3\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,fpacdate\n\t\t       ,scnetvol\n\t\t       ,scgrovol\n\t\t       ,scpalvol\n\t\t       ,ROW_NUMBER() over(PARTITION BY itemno,bucodsup ORDER BY  fpacdate DESC) rowno\n\t\tFROM ast085.DWPACT\n\t)\n\tWHERE rowno = 1 \n) , ordsource AS\n(\n\tSELECT  roletype\n\t       ,idvalue\n\t       ,sysshort\n\tFROM ast085.ASTRO_VIEW_TBL_OEPARTY\n\tWHERE roletype = \'508\' \n) , tmp AS\n(\n\tSELECT  opinfo.datestamp\n\t       ,opinfo.buc\n\t       ,opinfo.but\n\t       ,opinfo.lcode\n\t       ,opinfo.art\n\t       ,opinfo.sup\n\t       ,opinfo.ot\n\t       ,opinfo.ocarrno\n\t       ,opinfo.o42\n\t       ,opinfo.qty\n\t       ,opinfo.ordno\n\t       ,opinfo.o06\n\t       ,opinfo.o08\n\t       ,opinfo.picktype\n\t       ,artscnetvol.singlenetvolm3\n\t       ,artscnetvol.singlenetvolm3*opinfo.qty netvolm3\n\t       ,ordsource.idvalue\n\t       ,CASE WHEN ordsource.idvalue LIKE \'549%\' THEN \'DTC\'\n\t             WHEN ordsource.idvalue LIKE \'618%\' THEN \'TMALL\'\n\t             WHEN ordsource.idvalue LIKE \'1228%\' THEN \'JD\'\n\t             WHEN ordsource.idvalue LIKE \'1365%\' THEN \'DY\'  ELSE \'STO\' END ordersource\n\tFROM opinfo\n\tLEFT JOIN artscnetvol\n\tON opinfo.art = artscnetvol.itemno AND opinfo.sup = artscnetvol.bucodsup\n\tLEFT JOIN ordsource\n\tON opinfo.o04 = ordsource.sysshort\n) , main AS\n(\n\tSELECT  tmp.buc "_BU Code"\n\t       ,tmp.but "_BU Type"\n\t       ,to_char( tmp.datestamp,\'yyyy/mm/dd\') "_Date" \n\t\t   -------总 \n\t       ,COUNT(distinct CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered"\n\t       ,COUNT(distinct CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered"\n\t       ,COUNT(distinct CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered"\n\t       ,COUNT(distinct CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered" \n\t\t   ,COUNT(distinct CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Customer Order delivered" \n\t\t   -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered"\n\t       ,COUNT(distinct (CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered"\n\t\t   ,COUNT(distinct (CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Customer Orderlines_art delivered"\n\t       ,SUM(CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered"\n\t       ,SUM(CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered"\n\t       ,SUM(CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered"\n\t       ,SUM(CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered" \n\t\t   ,SUM(CASE WHEN tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck Customer vol delivered" \n\t\t   -------分DTC \n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered DTC"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered DTC"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered DTC"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered DTC" \n\t\t   -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered DTC"\n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered DTC"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered DTC"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered DTC"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered DTC"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DTC\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered DTC" \n\t\t   -------分TMALL \n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered TMALL"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered TMALL"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered TMALL"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered TMALL" -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered TMALL"\n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered TMALL"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered TMALL"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered TMALL"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered TMALL"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'TMALL\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered TMALL" \n\t\t   -------分STO \n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered STO"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered STO"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered STO"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered STO" -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered STO"\n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered STO"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered STO"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered STO"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered STO"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'STO\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered STO" \n\t\t   -------分JD \n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered JD"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered JD"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered JD"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered JD" -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered JD"\n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered JD"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered JD"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered JD"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered JD"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'JD\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered JD" \n\t\t   -------分DY \n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ocarrno else NULL end) "_CDC Parcel CDU delivered DY"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ocarrno else NULL end) "_CDC Truck CDU delivered DY"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.ordno else NULL end) "_CDC Parcel Order delivered DY"\n\t       ,COUNT(distinct CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.ordno else NULL end) "_CDC Truck Order delivered DY" -- 按order和article去重统计ol \n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Parcel Orderlines_art delivered DY"\n\t       ,COUNT(distinct (CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.o06 || tmp.art || tmp.sup else NULL end)) "_CDC Truck Orderlines_art delivered DY"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.qty else 0 end) "_CDC Parcel pcs delivered DY"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.qty else 0 end) "_CDC Truck pcs delivered DY"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot = \'12\' THEN tmp.netvolm3 else 0 end) "_CDC Parcel vol delivered DY"\n\t       ,SUM(CASE WHEN tmp.ordersource = \'DY\' AND tmp.lcode = \'52\' AND tmp.but = \'CDC\' AND tmp.ot IN (\'11\',\'22\',\'23\',\'24\') THEN tmp.netvolm3 else 0 end) "_CDC Truck vol delivered DY"\n\tFROM tmp\n\tGROUP BY  tmp.buc\n\t         ,tmp.but\n\t         ,to_char(tmp.datestamp,\'yyyy/mm/dd\')\n)\nSELECT  "_Date"\n       --,"_CDC Truck Customer Order delivered"           AS "_Truck Outbound (Customer Order)"\n\t   ,"_CDC Truck Order delivered"           AS "_Truck Outbound (Order)"\n       ,"_CDC Parcel Order delivered"          AS "_Parcel Outbound (Order)"\n       --,"_CDC Truck Customer Orderlines_art delivered"  AS "_Truck Outbound (Customer Orderlines)"\n\t   ,"_CDC Truck Orderlines_art delivered"  AS "_Truck Outbound (Orderlines)"\n       ,"_CDC Parcel Orderlines_art delivered" AS "_Parcel Outbound (Orderlines)"\n\t   --,"_CDC Truck Customer vol delivered" AS "_Truck Outbound (Customer m3)"\n\t   ,"_CDC Truck vol delivered"  AS "_Truck Outbound (m3)"\n\t   ,"_CDC Parcel vol delivered" AS "_Parcel Outbound (m3)"\nFROM main\nORDER BY "_Date" asc', 'DC Current Stock.sql': '/* \nHost&Port&Database:`dscn012-lx2210.ikea.com:1521/AST012DB.IKEA.COM` ,\nUsername:`LOGTJ2` ,\nPassword:`GTJLO2_123` \n*/\n\nWITH DWP AS\n(\n\tSELECT  *\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,ROW_NUMBER()OVER(PARTITION BY TRIM(ITEMNO)||TRIM(BUCODSUP)ORDER BY  FPACDATE DESC) RW\n\t\t       ,scnetvol\n\t\tFROM AST012.ASTRO_VIEW_CNT_dwpact\n\t)\n\tWHERE RW = 1 \n), NET AS\n(\n\tSELECT  partno\n\t       ,partrev\n\t       ,shortl62\n\t       ,partvol\n\t       ,scnetvol\n\t       ,parttype\n\t       ,divcode\n\tFROM AST012.L62T1\n\tLEFT JOIN DWP\n\tON TRIM(ITEMNO) = TRIM(PARTNO) AND TRIM(BUCODSUP) = TRIM(PARTREV)\n\tWHERE DIVCODE = \'012\' \n)\nSELECT  ROUND(SUM(vol),2) "_DC Stock (m3)"\n       --,ROUND(SUM(case WHEN mha = \'13R1\' THEN VOL ELSE 0 END),2) SILO\n       --,ROUND(SUM(case WHEN mha <> \'13R1\' THEN VOL ELSE 0 END),2) LB\nFROM\n(\n\tSELECT  g08t1.shortl62\n\t       ,mha\n\t       ,amooncr\n\t       ,parttype\n\t       ,partvol\n\t       ,divcode\n\t       ,amooncr* scnetvol/1000 vol\n\tFROM AST012.g08t1\n\tLEFT JOIN NET\n\tON AST012.g08t1.shortl62 = NET.SHORTL62\n\tWHERE AST012.G08T1.CARRSTAT = 6 \n)\nWHERE DIVCODE = \'012\'\nAND PARTTYPE = 1', 'DC MIP.sql': '/* \nHost&Port&Database:`dscn012-lx2210.ikea.com:1521/AST012DB.IKEA.COM` , \nUsername:`LOGTJ2` , \nPassword:`GTJLO2_123` \n*/\n\nWITH DWP AS\n(\n\tSELECT  *\n\tFROM\n\t(\n\t\tSELECT  itemno\n\t\t       ,bucodsup\n\t\t       ,ROW_NUMBER()OVER(PARTITION BY TRIM(ITEMNO)||TRIM(BUCODSUP)ORDER BY  FPACDATE DESC) RW\n\t\t       ,scnetvol\n\t\tFROM ast012.ASTRO_VIEW_CNT_dwpact\n\t)\n\tWHERE RW = 1 \n), NET AS\n(\n\tSELECT  partno\n\t       ,partrev\n\t       ,partvol\n\tFROM ast012.L62T1\n\tWHERE DIVCODE = \'012\' \n), BASE AS\n(\n\tSELECT  distinct(to_char(datreg,\'yyyy/mm/dd\')) "_Date"\n\tFROM ast012.l16t3\n\tWHERE datreg BETWEEN trunc(sysdate+8/24)-36 AND trunc(sysdate+8/24)+1\n\tORDER BY to_char(datreg, \'yyyy/mm/dd\') \n), IB AS\n(\n\tSELECT  oplogs.buc "_BU Code"\n\t       ,oplogs.but "_BU Type"\n\t       ,to_char(oplogs.dat,\'yyyy/mm\') "_Month"\n\t       ,to_char(oplogs.dat,\'yyiw\') "_Week"\n\t       ,to_char(oplogs.dat,\'yyyy/mm/dd\') "_Date"\n\t       ,oplogs.art "_Article"\n\t       ,oplogs.supp "_Supplier"\n\t       ,partvol\n\t       ,scnetvol --CASE WHEN scnetvol IS NOT NULL THEN scnetvol ELSE partvol END "_NetVol", \n\t       ,SUM(case WHEN oplogs.but = \'DT\' AND oplogs.lcode = \'1\' AND oplogs.stype IN (2101,2102,2103,2401,2402,2403,2701,2702,2703,21,24,27) THEN oplogs.qty else 0 end) "_DC Inbound Reg"\n\t       ,SUM(case WHEN oplogs.but = \'DT\' AND oplogs.lcode = \'1\' AND oplogs.stype IN (2201,2202,2203,2501,2502,2503,2801,2802,2803,22,25,28) THEN oplogs.qty else 0 end) "_DC Inbound Tran"\n\t       ,SUM(case WHEN oplogs.lcode = \'3\' AND oplogs.mt IN (\'3\',\'5\') AND oplogs.repl IN (\'3\',\'4\') THEN oplogs.qty else 0 end) "_Repl"\n\t       ,sum (case WHEN oplogs.lcode = \'7\' AND oplogs.qty > \'0\' THEN oplogs.qty else 0 end) "_Man Repl"\n\tFROM\n\t(\n\t\tSELECT  divbumap.divcode buc\n\t\t       ,divbumap.butype but\n\t\t       ,ast012.l16t3.datreg dat\n\t\t       ,ast012.l16t3.l16lcode lcode\n\t\t       ,ast012.l16t3.partno art\n\t\t       ,ast012.l16t3.partrev supp\n\t\t       ,ast012.l16t3.carrno\n\t\t       ,ast012.l16t3.ecarrno\n\t\t       ,ast012.l16t3.l16qty qty\n\t\t       ,ast012.l16t3.l54movet mt\n\t\t       ,ast012.l16t3.l16destc repl\n\t\t       ,ast012.l16t3.g08stort stype\n\t\t       ,ast012.l16t3.carrtype\n\t\t       ,ast012.l16t3.l16delid csm\n\t\tFROM ast012.l16t3\n\t\tLEFT JOIN ast012.g32t90\n\t\tON ast012.l16t3.SHORTG32 = ast012.G32T90.SHORTG32\n\t\tLEFT JOIN ast012.divbumap\n\t\tON ast012.l16t3.divcode = ast012.divbumap.divcode\n\t\tWHERE ast012.l16t3.l16lcode IN (\'1\', \'3\', \'7\')\n\t\tAND ast012.l16t3.partrev <> \'10000\'\n\t\tAND ast012.l16t3.partrev <> \'20000\'\n\t\tAND ast012.l16t3.divcode = \'012\'\n\t\tAND ast012.l16t3.datreg BETWEEN trunc(sysdate+8/24)-36 AND trunc(sysdate+8/24)+1\n\t) oplogs\n\tLEFT JOIN DWP\n\tON TRIM(oplogs.art) = TRIM(DWP.itemno) AND TRIM(oplogs.supp) = TRIM(DWP.bucodsup)\n\tLEFT JOIN NET\n\tON TRIM(oplogs.art) = TRIM(NET.partno) AND TRIM(oplogs.supp) = TRIM(NET.partrev)\n\tGROUP BY  oplogs.buc\n\t         ,oplogs.but\n\t         ,oplogs.dat\n\t         ,oplogs.art\n\t         ,oplogs.supp\n\t         ,partvol\n\t         ,scnetvol\n), IBVOL AS\n(\n\tSELECT  "_BU Code"\n\t       ,"_BU Type"\n\t       ,"_Month"\n\t       ,"_Week"\n\t       ,"_Date"\n\t       ,ROUND(SUM("_DC Inbound Reg"*scnetvol)/1000,2) "_DC Inbound Reg Vol"\n\t       ,ROUND(SUM("_DC Inbound Tran"*scnetvol)/1000,2) "_DC Inbound Tran Vol"\n\t       ,ROUND(SUM("_Repl"*scnetvol)/1000,2) "_Repl Vol"\n\t       ,ROUND(SUM("_Man Repl"*scnetvol)/1000,2) "_Man Repl"\n\tFROM IB\n\tGROUP BY  "_BU Code"\n\t         ,"_BU Type"\n\t         ,"_Month"\n\t         ,"_Week"\n\t         ,"_Date"\n\tORDER BY  "_Date"\n), OB AS\n(\n\tSELECT  to_char(loaded.datestamp,\'yyyy/mm/dd\') "_Date"\n\t       ,loaded.buc buc\n\t       ,loaded.but but\n\t       ,loaded.lcode lcode\n\t       ,loaded.art art\n\t       ,loaded.sup sup\n\t       ,scnetvol\n\t       ,loaded.ot ot\n\t       ,loaded.ocarrno\n\t       ,loaded.shorto42 o42\n\t       ,loaded.qty qty\n\t       ,loaded.ordno ordno\n\t       ,loaded.shorto06 o06\n\t       ,loaded.shorto08 o08\n\t       ,picked.l16lcode picktype\n\tFROM\n\t(\n\t\tSELECT  ast012.l16t3.datreg datestamp\n\t\t       ,ast012.divbumap.divcode buc\n\t\t       ,ast012.divbumap.butype but\n\t\t       ,ast012.l16t3.l16lcode lcode\n\t\t       ,ast012.l62t1.partno art\n\t\t       ,ast012.l62t1.partrev sup\n\t\t       ,ast012.l16t3.ordtype ot\n\t\t       ,ast012.l16t3.ocarrno ocarrno\n\t\t       ,ast012.o42t2.shorto42 shorto42\n\t\t       ,ast012.o42t2.ocquant qty\n\t\t       ,ast012.o42t2.shorto06 shorto06\n\t\t       ,ast012.o42t2.shorto08 shorto08\n\t\t       ,ast012.o06t1.ordno ordno\n\t\tFROM ast012.l16t3\n\t\tLEFT JOIN ast012.o42t2\n\t\tON ast012.l16t3.ocarrno = ast012.o42t2.ocarrno\n\t\tLEFT JOIN ast012.l62t1\n\t\tON ast012.o42t2.shortl62 = ast012.l62t1.shortl62\n\t\tLEFT JOIN ast012.divbumap\n\t\tON ast012.l16t3.divcode = ast012.divbumap.divcode\n\t\tLEFT JOIN ast012.o06t1\n\t\tON ast012.o42t2.shorto06 = ast012.o06t1.shorto06\n\t\tWHERE ast012.l16t3.l16lcode IN (\'52\')\n\t\tAND ast012.l16t3.divcode = \'012\'\n\t\tAND ast012.l16t3.datreg BETWEEN trunc(sysdate+8/24)-36 AND trunc(sysdate+8/24) +1\n\t) loaded -- loaded pallets AND content \n\tLEFT JOIN\n\t(\n\t\tSELECT  l16lcode\n\t\t       ,ocarrno\n\t\tFROM ast012.l16t3\n\t\tWHERE ast012.l16t3.l16lcode IN (\'16\', \'18\')\n\t\tAND ast012.l16t3.datreg BETWEEN trunc(sysdate+8/24)-36 AND trunc(sysdate+8/24) +1\n\t) picked\n\tON loaded.ocarrno = picked.ocarrno -- picked full/pick \n\tLEFT JOIN DWP\n\tON TRIM(loaded.art) = TRIM(DWP.itemno) AND TRIM(loaded.sup) = TRIM(DWP.bucodsup)\n\tLEFT JOIN NET\n\tON TRIM(loaded.art) = TRIM(NET.partno) AND TRIM(loaded.sup) = TRIM(NET.partrev)\n\tORDER BY to_char(loaded.datestamp, \'yyyy/mm/dd\')\n), OBVOL AS\n(\n\tSELECT  "_Date"\n\t       ,ROUND(SUM("_DC FP pcs loaded"*scnetvol)/1000,2) "_DC FP pcs loaded" --ROUND(sum("_DC FP pcs unloaded"*partvol)/1000, 2) "_DC FP pcs unloaded", \n\t       ,ROUND(SUM("_DC PP pcs loaded"*scnetvol)/1000,2) "_DC PP pcs loaded" --ROUND(sum("_DC PP pcs unloaded"*partvol)/1000, 2) "_DC PP pcs unloaded", \n\t       ,ROUND(SUM("_DC TR pcs loaded"*scnetvol)/1000,2) "_DC TR pcs loaded" --ROUND(sum("_DC TR pcs unloaded"*partvol)/1000, 2) "_DC TR pcs unloaded" \n\tFROM\n\t(\n\t\tSELECT  "_Date"\n\t\t       ,art "_Article"\n\t\t       ,sup "_Supplier"\n\t\t       ,scnetvol\n\t\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\',\'15\',\'17\') THEN qty else 0 end) "_DC FP pcs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\', \'15\', \'17\') THEN qty else 0 end) "_DC FP pcs unloaded", \n\t\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\',\'15\',\'17\') THEN qty else 0 end) "_DC PP pcs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\', \'15\', \'17\') THEN qty else 0 end) "_DC PP pcs unloaded", \n\t\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND ot = \'14\' THEN qty else 0 end) "_DC TR pcs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND ot = \'14\' THEN qty else 0 end) "_DC TR pcs unloaded" \n\t\tFROM OB\n\t\tGROUP BY  "_Date"\n\t\t         ,art\n\t\t         ,sup\n\t\t         ,scnetvol\n\t)\n\tGROUP BY  "_Date"\n), OBOL AS\n(\n\tSELECT  "_Date"\n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\',\'15\',\'17\') THEN cdus else 0 end) "_DC FP CDUs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\', \'15\', \'17\') THEN cdus else 0 end) "_DC FP CDUs unloaded", \n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\',\'15\',\'17\') THEN cdus else 0 end) "_DC PP CDUs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\', \'15\', \'17\') THEN cdus else 0 end) "_DC PP CDUs unloaded", \n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND ot = \'14\' THEN cdus else 0 end) "_DC TR CDUs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND ot = \'14\' THEN cdus else 0 end) "_DC TR CDUs unloaded", \n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\',\'15\',\'17\') THEN ols else 0 end) "_DC FP OLs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'18\' AND ot IN (\'1\', \'15\', \'17\') THEN ols else 0 end) "_DC FP OLs unloaded", \n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\',\'15\',\'17\') THEN ols else 0 end) "_DC PP OLs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND picktype = \'16\' AND ot IN (\'1\', \'15\', \'17\') THEN ols else 0 end) "_DC PP OLs unloaded", \n\t       ,SUM(case WHEN lcode = \'52\' AND but = \'DT\' AND ot = \'14\' THEN ols else 0 end) "_DC TR OLs loaded" --sum(case WHEN lcode = \'41\' AND but = \'DT\' AND ot = \'14\' THEN ols else 0 end) "_DC TR OLs unloaded" \n\tFROM\n\t(\n\t\tSELECT  "_Date"\n\t\t       ,buc buc\n\t\t       ,but but\n\t\t       ,lcode lcode\n\t\t       ,ot ot\n\t\t       ,picktype picktype\n\t\t       ,COUNT(distinct ocarrno) cdus\n\t\t       ,COUNT(distinct ordno) orders\n\t\t       ,COUNT(distinct o08) ols\n\t\tFROM OB\n\t\tGROUP BY  "_Date"\n\t\t         ,buc\n\t\t         ,but\n\t\t         ,lcode\n\t\t         ,ot\n\t\t         ,picktype\n\t)\n\tGROUP BY  "_Date"\n)\nSELECT  BASE."_Date"\n--, "_DC Inbound Reg Vol"\n--, "_DC Inbound Tran Vol" \n       ,"_DC Inbound Reg Vol" + "_DC Inbound Tran Vol"                                                                                               AS "_DC Inbound (m3)"\n--, "_Repl Vol"\n--, "_Man Repl"\n--, "_DC FP pcs loaded" "_DC FP Vol"\n--, "_DC PP pcs loaded" "_DC PP Vol"\n--, "_DC TR pcs loaded" "_DC TR Vol" \n       ,"_DC FP pcs loaded" + "_DC PP pcs loaded" + "_DC TR pcs loaded"                                                                              AS "_DC Outbound (m3)"\n       ,"_DC Inbound Reg Vol" + "_DC Inbound Tran Vol" + "_Repl Vol" + "_Man Repl" + "_DC FP pcs loaded" + "_DC PP pcs loaded" + "_DC TR pcs loaded" AS "_DC Handling(m3)"\n--"_DC FP CDUs loaded" - "_DC FP CDUs unloaded" "_DC FP Plts",\n--"_DC PP CDUs loaded" - "_DC PP CDUs unloaded" "_DC PP Plts",\n--"_DC TR CDUs loaded" - "_DC TR CDUs unloaded" "_DC TR Plts",\n--, "_DC FP OLs loaded" "_DC FP OLs"\n--, "_DC PP OLs loaded" "_DC PP OLs"\n--, "_DC TR OLs loaded" "_DC TR OLs" \nFROM BASE\nLEFT JOIN IBVOL\nON BASE."_Date" = IBVOL."_Date"\nLEFT JOIN OBVOL\nON BASE."_Date" = OBVOL."_Date"\nLEFT JOIN OBOL\nON BASE."_Date" = OBOL."_Date"\nORDER BY BASE."_Date" asc', 'FORECAST.sql': '/* \nHost&Port&Database:`dscn085-lx2310.ikea.com:1521/acd085db.ikea.com` , \nUsername:`SHABO1` , \nPassword:`REDACTED` \n*/\n\nSELECT  YEAR_WEEK\n       ,DC_Total_Handled_Flow\n       ,Total_Picked_Order_Truck\n       ,Total_Picked_Order_Parcel\n       ,DC_Stock\n       ,MFU_Total_Stock\n       ,MFU_Stock_Truck\n       ,MFU_Stock_Parcel\nFROM SHABO1.FORECAST'}
FIELDS = [['placement', 'notes', '本周人员安置信息更新', None, 'text'], ['quality', 'dc_diff', 'DC Gross Inv Diff %', 0.02, 'percent'], ['quality', 'dc_damage', 'DC Gross Internal Damages (EUR/m3)', 0.1, 'number'], ['quality', 'cdc_diff', 'CDC Gross Inv Diff %', 0.02, 'percent'], ['quality', 'cdc_damage', 'CDC Gross Internal Damages (EUR/m3)', 0.21, 'number'], ['quality', 'safety', 'Safety Issues 个数', None, 'count'], ['quality', 'near_miss', 'near miss case 个数', None, 'count'], ['quality', 'incident', 'incident & accident 个数', None, 'count'], ['performance', 'dc_eff', 'DC Full Pallet Efficiency (m3/h)', 11.3, 'number'], ['performance', 'goods_in', 'CDC Truck Goods in Productivity', 4.6, 'number'], ['performance', 'pick_truck', 'CDC Truck Picking Truck Productivity', 40, 'number'], ['performance', 'pick_parcel', 'CDC Parcel Picking Parcel Productivity', 60, 'number'], ['performance', 'pack_parcel', 'CDC Parcel Packing Parcel Productivity', 19.5, 'number'], ['headcount', 'dc_truck', 'DC&truck Onboard headcount', None, 'count'], ['headcount', 'parcel_ikea', 'Parcel-Onboard headcount - IKEA', None, 'count'], ['headcount', 'parcel_esp', 'Parcel-Onboard headcount - ESP', None, 'count']]
QUALITY_PARTS={'dc':('dc_diff','dc_damage'),'cdc':('cdc_diff','cdc_damage'),'safety':('safety','near_miss','incident')}
PERFORMANCE_PARTS={'dc':('dc_eff',),'cdc':('goods_in','pick_truck','pick_parcel','pack_parcel')}
PERFORMANCE_PART_LABELS={'dc':'DC效率','cdc':'CDC效率'}

QUALITY_PART_LABELS={'dc':'DC质量','cdc':'CDC质量','safety':'安全'}
SAFETY_AUTOFILL_EDITOR='系统自动补零（周日20:00）'

TZ=timezone(timedelta(hours=8))
ROOT=Path(os.environ.get('DASHBOARD_DATA_DIR', str(Path(__file__).resolve().parent / 'operation_data')))
DB=ROOT/'operations.sqlite3'
LOCK=threading.Lock()
STATUS={'busy':False,'last_attempt':None,'sources':{}}
ARGS=None
DRIVER=None

def now(): return datetime.now(TZ)
def stamp(): return now().isoformat(timespec='seconds')
def week_of(d):
    y,w,_=d.isocalendar(); return f'{y}-W{w:02d}'
def week_parse(value):
    s=str(value).strip().upper()
    if s.endswith('.0'): s=s[:-2]
    m=re.fullmatch(r'(\d{4})[-_/ ]?W?[-_/ ]?(\d{1,2})',s)
    if not m:
        m=re.fullmatch(r'(\d{2})(\d{2})',s)
        if m: m=(str(2000+int(m[1])),m[2])
        else: raise ValueError('YEAR_WEEK 无法识别: '+s)
        y,w=map(int,m)
    else: y,w=int(m[1]),int(m[2])
    date.fromisocalendar(y,w,1)
    return f'{y}-W{w:02d}'
def week_start(w):
    w=week_parse(w); return date.fromisocalendar(int(w[:4]),int(w[-2:]),1)
def norm(k):
    key=str(k).strip().lstrip('_').casefold()
    aliases={'cdc blocked article (m3)':'mfu blocked article (m3)','cdc blocked article (qty)':'mfu blocked article (qty)','cdc tj stock (m3)':'mfu tj stock (m3)','cdc tj inbound (m3)':'mfu tj inbound (m3)'}
    return aliases.get(key,key)
def num(v):
    if v is None:return None
    v=float(v)
    if not math.isfinite(v): raise ValueError('数据不是有限数值')
    return v

def clean_rows(rows):
    result=[]
    for row in rows:
        d={}
        for k,v in row.items():
            if isinstance(v,(datetime,date)):v=v.isoformat()
            if isinstance(v,Decimal):v=float(v)
            d[norm(k)]=v
        result.append(d)
    return result

@contextmanager
def db():
    c=sqlite3.connect(str(DB),timeout=30)
    c.row_factory=sqlite3.Row
    try:
        yield c
        c.commit()
    except:
        c.rollback(); raise
    finally:c.close()

def init_db():
    ROOT.mkdir(parents=True,exist_ok=True)
    with db() as c:
        c.execute('PRAGMA journal_mode=WAL')
        c.executescript("""
        CREATE TABLE IF NOT EXISTS attendance(day TEXT, category TEXT, revision INTEGER NOT NULL, value INTEGER NOT NULL, updated_at TEXT NOT NULL, editor TEXT NOT NULL, PRIMARY KEY(day,category));
        CREATE TABLE IF NOT EXISTS attendance_audit(id INTEGER PRIMARY KEY AUTOINCREMENT, day TEXT, category TEXT, revision INTEGER, value INTEGER, updated_at TEXT, editor TEXT);
        CREATE TABLE IF NOT EXISTS snapshot_audit(id INTEGER PRIMARY KEY AUTOINCREMENT, week TEXT, revision INTEGER, data TEXT, forecast TEXT, updated_at TEXT, editor TEXT);
        CREATE TABLE IF NOT EXISTS xlsx_import_jobs(token TEXT PRIMARY KEY,kind TEXT NOT NULL,payload TEXT NOT NULL,created_at TEXT NOT NULL,expires_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS forecast_upload_jobs(token TEXT PRIMARY KEY,payload TEXT NOT NULL,editor TEXT NOT NULL,baseline TEXT NOT NULL,schema_json TEXT NOT NULL,created_at TEXT NOT NULL,expires_at TEXT NOT NULL,status TEXT NOT NULL DEFAULT 'pending');
        CREATE TABLE IF NOT EXISTS forecast_upload_history(id INTEGER PRIMARY KEY AUTOINCREMENT,token TEXT UNIQUE NOT NULL,editor TEXT NOT NULL,updated_at TEXT NOT NULL,old_count INTEGER NOT NULL,new_count INTEGER NOT NULL,status TEXT NOT NULL,message TEXT NOT NULL,old_rows TEXT NOT NULL,new_rows TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS critical_upload_jobs(token TEXT PRIMARY KEY,part TEXT NOT NULL,payload TEXT NOT NULL,editor TEXT NOT NULL,created_at TEXT NOT NULL,expires_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS critical_upload_history(id INTEGER PRIMARY KEY AUTOINCREMENT,part TEXT NOT NULL,editor TEXT NOT NULL,updated_at TEXT NOT NULL,week_count INTEGER NOT NULL,record_count INTEGER NOT NULL,metric_count INTEGER NOT NULL,skipped_count INTEGER NOT NULL,source_json TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS safety_reset_runs(week TEXT PRIMARY KEY,target_at TEXT NOT NULL,executed_at TEXT NOT NULL,previous_values TEXT NOT NULL,new_values TEXT NOT NULL,revision INTEGER NOT NULL,delayed INTEGER NOT NULL);
        CREATE TABLE IF NOT EXISTS quality_part_meta(week TEXT NOT NULL,part TEXT NOT NULL,revision INTEGER NOT NULL,editor TEXT NOT NULL,updated_at TEXT NOT NULL,legacy INTEGER NOT NULL DEFAULT 0,PRIMARY KEY(week,part));
        CREATE TABLE IF NOT EXISTS dashboard_meta(key TEXT PRIMARY KEY,value TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS safety_fill_runs(week TEXT PRIMARY KEY,target_at TEXT NOT NULL,executed_at TEXT NOT NULL,previous_values TEXT NOT NULL,new_values TEXT NOT NULL,revision INTEGER,status TEXT NOT NULL,delayed INTEGER NOT NULL);
        CREATE TABLE IF NOT EXISTS critical_auto_runs(task_week TEXT PRIMARY KEY,target_at TEXT NOT NULL,started_at TEXT,finished_at TEXT,status TEXT NOT NULL,attempts INTEGER NOT NULL,last_error TEXT NOT NULL,result_json TEXT NOT NULL,next_retry_at TEXT,attempt_token TEXT,lease_until TEXT);
        CREATE TABLE IF NOT EXISTS performance_part_meta(week TEXT NOT NULL,part TEXT NOT NULL,revision INTEGER NOT NULL,editor TEXT NOT NULL,updated_at TEXT NOT NULL,legacy INTEGER NOT NULL DEFAULT 0,PRIMARY KEY(week,part));
        CREATE TABLE IF NOT EXISTS cache(source TEXT PRIMARY KEY, rows_json TEXT NOT NULL, fetched_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS daily(source TEXT, day TEXT, rows_json TEXT NOT NULL, fetched_at TEXT NOT NULL, PRIMARY KEY(source,day));
        CREATE TABLE IF NOT EXISTS forecast(week TEXT PRIMARY KEY, data TEXT NOT NULL, fetched_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS snapshots(week TEXT PRIMARY KEY, target_at TEXT, captured_at TEXT, data TEXT, forecast TEXT, delayed INTEGER);
        CREATE TABLE IF NOT EXISTS manual(week TEXT, section TEXT, revision INTEGER, data TEXT, updated_at TEXT, editor TEXT, PRIMARY KEY(week,section));
        CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY AUTOINCREMENT, week TEXT, section TEXT, revision INTEGER, data TEXT, updated_at TEXT, editor TEXT);
        """)
        c.executescript('        CREATE INDEX IF NOT EXISTS idx_audit_record ON audit(week,section,revision,id);\n        CREATE INDEX IF NOT EXISTS idx_audit_updated ON audit(updated_at);\n        CREATE INDEX IF NOT EXISTS idx_attendance_audit_record ON attendance_audit(day,category,revision,id);\n        CREATE INDEX IF NOT EXISTS idx_attendance_audit_updated ON attendance_audit(updated_at);\n        CREATE INDEX IF NOT EXISTS idx_snapshot_audit_record ON snapshot_audit(week,revision,id);\n        CREATE INDEX IF NOT EXISTS idx_snapshot_audit_updated ON snapshot_audit(updated_at);\n')
        columns={r[1] for r in c.execute('PRAGMA table_info(snapshots)')}
        for name,definition in [('source',"TEXT NOT NULL DEFAULT 'automatic'"),('editor',"TEXT NOT NULL DEFAULT ''"),('revision','INTEGER NOT NULL DEFAULT 1')]:
            if name not in columns:c.execute('ALTER TABLE snapshots ADD COLUMN '+name+' '+definition)
        if not c.execute("SELECT 1 FROM dashboard_meta WHERE key='quality_parts_v1'").fetchone():
            if not c.in_transaction:c.execute('BEGIN IMMEDIATE')
            for record in c.execute("SELECT * FROM manual WHERE section='quality'").fetchall():
                values=json.loads(record['data'])
                for part,keys in QUALITY_PARTS.items():
                    if any(values.get(key) not in (None,'') for key in keys):
                        c.execute('INSERT OR IGNORE INTO quality_part_meta VALUES(?,?,?,?,?,?)',(record['week'],part,record['revision'],record['editor'],record['updated_at'],1))
            c.execute("INSERT INTO dashboard_meta VALUES('quality_parts_v1','1')")
        if not c.execute("SELECT 1 FROM dashboard_meta WHERE key='performance_parts_v1'").fetchone():
            if not c.in_transaction:c.execute('BEGIN IMMEDIATE')
            for record in c.execute("SELECT * FROM manual WHERE section='performance'").fetchall():
                values=json.loads(record['data'])
                for part,keys in PERFORMANCE_PARTS.items():
                    if any(values.get(key) not in (None,'') for key in keys):c.execute('INSERT OR IGNORE INTO performance_part_meta VALUES(?,?,?,?,?,?)',(record['week'],part,record['revision'],record['editor'],record['updated_at'],1))
            c.execute("INSERT INTO dashboard_meta VALUES('performance_parts_v1','1')")
    for f in FIELDS:
        if f[1]=='dc_diff':f[3]=float(os.environ.get('DC_DIFF_GOAL_PERCENT','0.02'))

SPECS = {'DC Current Stock.sql': ['DC Stock (m3)'], 'DC MIP.sql': ['Date', 'DC Inbound (m3)', 'DC Outbound (m3)', 'DC Handling(m3)'], 'CDC Current Stock.sql': ['Range Type', 'MFU TJ Stock (m3)'], 'CDC MIP Inbound.sql': ['Date', 'MFU TJ Inbound (m3)'], 'CDC MIP Outbound.sql': ['Date', 'Truck Outbound (Order)', 'Parcel Outbound (Order)', 'Truck Outbound (Orderlines)', 'Parcel Outbound (Orderlines)', 'Truck Outbound (m3)', 'Parcel Outbound (m3)'], 'CDC Blocked Article.sql': ['MFU blocked article (m3)', 'MFU blocked article (qty)'], 'FORECAST.sql': ['YEAR_WEEK', 'DC_Total_Handled_Flow', 'Total_Picked_Order_Truck', 'Total_Picked_Order_Parcel', 'DC_Stock', 'MFU_Total_Stock', 'MFU_Stock_Truck', 'MFU_Stock_Parcel']}


_REFRESH_STATUS_LOCK=threading.RLock()
_SQL_RUNTIME_LOCK=threading.Lock()
_SQL_POOLS={}
_SQL_EXECUTOR=None

def sql_worker_count():
    try:return min(4,max(1,int(os.environ.get('DASHBOARD_SQL_WORKERS','4'))))
    except ValueError:return 4

def sql_connection_config(source):
    text=SQL_FILES[source]
    return tuple(re.search(pattern,text)[1] for pattern in (r'Username:\s*`([^`]+)`',r'Password:\s*`([^`]+)`',r'Host&Port&Database:\s*`([^`]+)`'))

def get_sql_executor():
    global _SQL_EXECUTOR
    with _SQL_RUNTIME_LOCK:
        if _SQL_EXECUTOR is None:_SQL_EXECUTOR=ThreadPoolExecutor(max_workers=sql_worker_count(),thread_name_prefix='dashboard-sql')
        return _SQL_EXECUTOR

def sql_read_pool(source):
    if DRIVER is None:raise RuntimeError('Oracle驱动未安装，请执行 python -m pip install oracledb 后重启')
    if os.environ.get('DASHBOARD_SQL_POOL','1')=='0' or not hasattr(DRIVER,'create_pool'):return None
    config=sql_connection_config(source);key=(id(DRIVER),)+config
    with _SQL_RUNTIME_LOCK:entry=_SQL_POOLS.setdefault(key,{'lock':threading.Lock(),'pool':None,'disabled':False})
    with entry['lock']:
        if entry['disabled']:return None
        if entry['pool'] is None:
            count=0
            for name in SQL_FILES:
                try:count+=int(sql_connection_config(name)==config)
                except Exception:pass
            user,password,dsn=config
            params=dict(user=user,password=password,dsn=dsn,min=0,max=min(sql_worker_count(),max(1,count)),increment=1,timeout=1800,ping_interval=60,tcp_connect_timeout=15)
            mode=getattr(DRIVER,'POOL_GETMODE_TIMEDWAIT',None)
            if mode is not None:params.update(getmode=mode,wait_timeout=180000)
            try:entry['pool']=DRIVER.create_pool(**params)
            except (TypeError,AttributeError):
                entry['disabled']=True;print('当前Oracle驱动不支持连接池参数，已回退原直连模式。');return None
        return entry['pool']

@contextmanager
def sql_read_connection(source,timing):
    pool=sql_read_pool(source);timing['pooled']=pool is not None
    if pool is not None:
        with pool.acquire() as conn:yield conn
    else:
        user,password,dsn=sql_connection_config(source)
        with DRIVER.connect(user=user,password=password,dsn=dsn,tcp_connect_timeout=15) as conn:yield conn

def refresh_status_snapshot():
    with _REFRESH_STATUS_LOCK:result={**STATUS,'sources':{s:{**v,'timing':dict(v.get('timing') or {})} for s,v in STATUS['sources'].items()}}
    clock=time.perf_counter()
    if result.get('busy') or result.get('pending'):result['elapsed_ms']=round((clock-result.get('_started_mono',clock))*1000,3)
    for entry in result['sources'].values():
        if entry.get('phase') in ('queued','connecting','querying','fetching','validating','persisting'):entry['phase_elapsed_ms']=round((clock-entry.get('_phase_mono',clock))*1000,3)
    result.pop('_started_mono',None)
    for entry in result['sources'].values():entry.pop('_phase_mono',None)
    return result

def set_sql_phase(source,phase,run_id=None,timing=None,**fields):
    with _REFRESH_STATUS_LOCK:
        if run_id is not None and STATUS.get('refresh_id')!=run_id:return
        previous=STATUS['sources'].get(source,{})
        STATUS['sources'][source]={**previous,'phase':phase,'_phase_mono':time.perf_counter(),'timing':dict(previous.get('timing') or {}) if timing is None else dict(timing),**fields}

def safe_sql_error(e):
    text=str(e)
    for sql in SQL_FILES.values():
        for secret in re.findall(r'(?:Password|Username):\s*`([^`]+)`',sql):text=text.replace(secret,'***')
    for key,value in os.environ.items():
        if 'PASSWORD' in key and value:text=text.replace(value,'***')
    return text[:700]

@contextmanager
def sql_stage(timing,key,source,phase,run_id):
    set_sql_phase(source,phase,run_id,timing);started=time.perf_counter()
    try:yield
    finally:timing[key]=round((time.perf_counter()-started)*1000,3)

def sql_query_task(source,run_id,enqueued):
    timing={'queue_ms':round((time.perf_counter()-enqueued)*1000,3)}
    set_sql_phase(source,'connecting',run_id,timing,mode='sql')
    try:
        rows,at=query(source,_timing=timing,_run_id=run_id);return {'rows':rows,'at':at,'timing':timing,'error':None}
    except Exception as e:return {'rows':None,'at':None,'timing':timing,'error':safe_sql_error(e)}

def mark_data_updated():
    with _REFRESH_STATUS_LOCK:STATUS['data_version']=STATUS.get('data_version',0)+1


def query(source,_timing=None,_run_id=None):
    timing={} if _timing is None else _timing
    started=time.perf_counter();text=SQL_FILES[source]
    q=re.sub(r'/\*.*?\*/','',text,flags=re.S).strip().rstrip(';')
    if source=='DC MIP.sql' and not ARGS.original_dc_window:
        q=re.sub(r'(BETWEEN\s+trunc\(sysdate\+8/24\)-30\s+AND\s+trunc\(sysdate\+8/24\))(?!\s*\+)',r'\1+1',q,flags=re.I)
    if DRIVER is None:raise RuntimeError('Oracle驱动未安装，请执行 python -m pip install oracledb 后重启')
    try:
        with sql_stage(timing,'connect_ms',source,'connecting',_run_id):context=sql_read_connection(source,timing);conn=context.__enter__()
        try:
            conn.call_timeout=180000
            with conn.cursor() as cur:
                cur.arraysize=1000;cur.prefetchrows=1001
                with sql_stage(timing,'execute_ms',source,'querying',_run_id):cur.execute(q)
                keys=[norm(v[0]) for v in cur.description]
                missing=[k for k in SPECS[source] if norm(k) not in keys]
                if missing:raise ValueError('SQL字段缺失: '+', '.join(missing))
                with sql_stage(timing,'fetch_ms',source,'fetching',_run_id):rows=clean_rows([dict(zip(keys,r)) for r in cur.fetchall()])
        finally:context.__exit__(None,None,None)
        with sql_stage(timing,'validate_ms',source,'validating',_run_id):
            if source in ('DC Current Stock.sql','CDC Blocked Article.sql') and len(rows)!=1:
                raise ValueError('库存/锁定汇总应返回一行')
            if source=='CDC Current Stock.sql':
                ranges=[str(r.get(norm('Range Type'))).strip() for r in rows]
                if sorted(ranges)!=['Parcel','Truck']:raise ValueError('Range必须恰为 Truck 和 Parcel 两行，空或未知 Range 不计入快照')
            if source=='FORECAST.sql':
                seen=set()
                for r in rows:
                    w=week_parse(r[norm('YEAR_WEEK')]);r['week']=w
                    if w in seen:raise ValueError('FORECAST存在重复周: '+w)
                    seen.add(w)
            if 'Date' in SPECS[source]:
                for r in rows:
                    r['day']=date.fromisoformat(str(r['date']).replace('/','-')[:10]).isoformat()
            # 确认数值字段，保留SQL NULL；不得把空值伪装成0。
            for r in rows:
                for k in SPECS[source]:
                    if k not in ('Date','Range Type','YEAR_WEEK'):r[norm(k)]=num(r[norm(k)])
        return rows,stamp()
    finally:timing['query_ms']=round((time.perf_counter()-started)*1000,3)


def persist(source,rows,at):
    payload=json.dumps(rows,ensure_ascii=False);groups={}
    if 'Date' in SPECS[source]:
        for row in rows:groups.setdefault(row['day'],[]).append(row)
    daily_rows=[(source,day,json.dumps(rs,ensure_ascii=False),at) for day,rs in groups.items()]
    forecast_rows=[(r['week'],json.dumps(r,ensure_ascii=False),at) for r in rows] if source=='FORECAST.sql' else []
    with db() as c:
        c.execute('INSERT OR REPLACE INTO cache VALUES(?,?,?)',(source,payload,at))
        if groups:c.execute('DELETE FROM daily WHERE source=? AND day BETWEEN ? AND ?',(source,min(groups),max(groups)))
        if daily_rows:c.executemany('INSERT OR REPLACE INTO daily VALUES(?,?,?,?)',daily_rows)
        if forecast_rows:c.executemany('INSERT OR REPLACE INTO forecast VALUES(?,?,?)',forecast_rows)


def stock_values(data):
    dc=data['DC Current Stock.sql'][0][norm('DC Stock (m3)')]
    ranges={str(r[norm('Range Type')]).strip():r[norm('MFU TJ Stock (m3)')] for r in data['CDC Current Stock.sql']}
    truck,parcel=ranges.get('Truck'),ranges.get('Parcel')
    b=data['CDC Blocked Article.sql'][0]
    return {'DC_Stock':dc,'MFU_Total_Stock':None if truck is None or parcel is None else truck+parcel,'MFU_Stock_Truck':truck,'MFU_Stock_Parcel':parcel,'blocked_m3':b[norm('MFU blocked article (m3)')],'blocked_qty':b[norm('MFU blocked article (qty)')]}

def maybe_snapshot(fresh,start):
    end=now()
    if start.weekday()!=6 or start.hour!=20:return
    required=['DC Current Stock.sql','CDC Current Stock.sql','CDC Blocked Article.sql']
    if not all(s in fresh for s in required):return
    if end.date()!=start.date() or end.hour!=20:return
    values=stock_values({s:fresh[s][0] for s in required})
    if any(v is None for v in values.values()):return
    values['source_times']={s:fresh[s][1] for s in required}
    w=week_of(start.date());target=start.replace(hour=20,minute=0,second=0,microsecond=0)
    with db() as c:
        f=c.execute('SELECT data FROM forecast WHERE week=?',(w,)).fetchone()
        c.execute('INSERT OR IGNORE INTO snapshots(week,target_at,captured_at,data,forecast,delayed) VALUES(?,?,?,?,?,?)',(w,target.isoformat(),end.isoformat(),json.dumps(values),f['data'] if f else '{}',int((end-target).total_seconds()>120)))

def refresh():
    with _REFRESH_STATUS_LOCK:
        if STATUS.get('busy') or STATUS.get('pending'):return False
        STATUS['pending']=True;STATUS['last_attempt']=stamp();STATUS['_started_mono']=time.perf_counter();STATUS['refresh_id']=STATUS.get('refresh_id',0)+1
        run_id=STATUS['refresh_id'];STATUS['completed']=0;STATUS['total']=len(SQL_FILES);STATUS['last_error']=None
        for source in SQL_FILES:
            old=STATUS['sources'].get(source,{})
            STATUS['sources'][source]={**old,'phase':'queued','mode':'sql','ok':None,'error':None,'timing':{},'_phase_mono':time.perf_counter()}
    acquired=False;futures={};fresh={};start=now()
    try:
        lock_started=time.perf_counter();acquired=LOCK.acquire(timeout=180)
        if not acquired:raise RuntimeError('等待其他数据库操作完成超时，本次未执行SQL，原缓存保留')
        with _REFRESH_STATUS_LOCK:STATUS['pending']=False;STATUS['busy']=True;STATUS['lock_wait_ms']=round((time.perf_counter()-lock_started)*1000,3)
        pool=get_sql_executor()
        for source in SQL_FILES:futures[pool.submit(sql_query_task,source,run_id,time.perf_counter())]=source
        for future in as_completed(futures):
            source=futures[future];timing={}
            try:
                outcome=future.result();timing=outcome['timing']
                if outcome['error']:raise RuntimeError(outcome['error'])
                rows,at=outcome['rows'],outcome['at'];set_sql_phase(source,'persisting',run_id,timing)
                written=time.perf_counter()
                try:persist(source,rows,at)
                finally:timing['persist_ms']=round((time.perf_counter()-written)*1000,3)
                fresh[source]=(rows,at);mark_data_updated();set_sql_phase(source,'done',run_id,timing,ok=True,error=None,at=at,last_success_at=at)
                print('SQL完成：',source,'连接 %.2fs 执行/首批 %.2fs 取余数 %.2fs 本地保存 %.2fs'%tuple(timing.get(k,0)/1000 for k in ('connect_ms','execute_ms','fetch_ms','persist_ms')))
            except Exception as e:
                error=safe_sql_error(e);set_sql_phase(source,'failed',run_id,timing,ok=False,at=stamp(),error=error);print('SQL失败：',source,error)
            finally:
                with _REFRESH_STATUS_LOCK:STATUS['completed']+=1
        maybe_snapshot(fresh,start);return True
    except Exception as e:
        error=safe_sql_error(e)
        with _REFRESH_STATUS_LOCK:STATUS['last_error']=error
        for source in SQL_FILES:
            if STATUS['sources'].get(source,{}).get('phase') in ('queued','connecting','querying','fetching','validating','persisting'):set_sql_phase(source,'failed',run_id,error=error,ok=False)
        print('刷新批次异常：',error);return False
    finally:
        if futures:wait(list(futures))
        with _REFRESH_STATUS_LOCK:
            STATUS['elapsed_ms']=round((time.perf_counter()-STATUS.get('_started_mono',time.perf_counter()))*1000,3);STATUS['busy']=False;STATUS['pending']=False
        if acquired:LOCK.release()



SAFETY_RESET_KEYS=('safety','near_miss','incident')
SAFETY_RESET_EDITOR='系统自动归零（周一01:00）'

def auto_fill_current_week_safety(at=None):
    at=now() if at is None else at
    if at.tzinfo is None:at=at.replace(tzinfo=TZ)
    else:at=at.astimezone(TZ)
    # Sunday evening only; never run the former Monday previous-week reset.
    if at.weekday()!=6 or at.hour<20:return False
    week=week_of(at.date());target=at.replace(hour=20,minute=0,second=0,microsecond=0)
    with db() as c:
        if c.execute('SELECT 1 FROM safety_fill_runs WHERE week=?',(week,)).fetchone():return False
        c.execute('BEGIN IMMEDIATE')
        if c.execute('SELECT 1 FROM safety_fill_runs WHERE week=?',(week,)).fetchone():return False
        record=c.execute("SELECT revision,data FROM manual WHERE week=? AND section='quality'",(week,)).fetchone();current=json.loads(record['data']) if record else {}
        before={k:current.get(k) for k in SAFETY_RESET_KEYS}
        entirely_empty=all(value is None or value=='' for value in before.values())
        if entirely_empty:
            merged={f[1]:current.get(f[1]) for f in FIELDS if f[0]=='quality'};merged.update({k:0 for k in SAFETY_RESET_KEYS})
            saved=save_manual({'week':week,'section':'quality','editor':SAFETY_AUTOFILL_EDITOR,'revision':record['revision'] if record else 0,'data':merged},_connection=c,_quality_parts=['safety'])
            after={k:0 for k in SAFETY_RESET_KEYS};revision=saved['revision'];status='filled_empty'
        else:
            after=before.copy();revision=record['revision'] if record else None;status='kept_existing'
        c.execute('INSERT INTO safety_fill_runs VALUES(?,?,?,?,?,?,?,?)',(week,target.isoformat(timespec='seconds'),at.isoformat(timespec='seconds'),json.dumps(before,ensure_ascii=False),json.dumps(after,ensure_ascii=False),revision,status,int((at-target).total_seconds()>120)))
    print('安全周末自动检查：',week,'；三项全空已补0。' if entirely_empty else '已有填写值，整组保持不变。')
    return True

def safety_fill_safe():
    try:return auto_fill_current_week_safety()
    except Exception as e:
        print('安全自动补零失败，周日20点后当天将重试：',str(e)[:400])
        return False

def safety_reset_history():
    # Preserve legacy Monday reset history, but it cannot trigger the new Sunday policy.
    with db() as c:
        total=c.execute('SELECT COUNT(*) FROM safety_fill_runs').fetchone()[0]+c.execute('SELECT COUNT(*) FROM safety_reset_runs').fetchone()[0]
        rows=[dict(r) for r in c.execute('SELECT * FROM safety_fill_runs ORDER BY executed_at DESC LIMIT 50')]
        for row in rows:row['policy']='周日20:00：本周三项全空才补0'
        legacy=[dict(r) for r in c.execute('SELECT * FROM safety_reset_runs ORDER BY executed_at DESC LIMIT 50')]
        for row in legacy:row.update({'status':'legacy_reset','policy':'旧策略历史（已停用）'})
    rows=sorted(rows+legacy,key=lambda r:r['executed_at'],reverse=True)[:50]
    for row in rows:row['previous_values']=json.loads(row['previous_values']);row['new_values']=json.loads(row['new_values'])
    return {'total':total,'rows':rows,'schedule':'北京时间周日20:00检查本周；三项全部空才补0，任一已填（含0）整组保留；周日20点后当天可补检查一次'}


def scheduler():
    threading.Thread(target=refresh,daemon=True).start()
    threading.Thread(target=safety_fill_safe,daemon=True).start()
    threading.Thread(target=critical_auto_safe,daemon=True).start()
    initial=now();last=initial.strftime('%Y%m%d%H')+':'+str(initial.minute//15);last_critical_minute=None
    while True:
        time.sleep(1)
        t=now();h=t.strftime('%Y%m%d%H')+':'+str(t.minute//15)
        if h!=last:
            last=h;threading.Thread(target=refresh,daemon=True).start();threading.Thread(target=safety_fill_safe,daemon=True).start()
        minute=t.strftime('%Y%m%d%H%M')
        if minute!=last_critical_minute:
            last_critical_minute=minute
            if t.weekday()==0 and (t.hour,t.minute)>=(8,45):threading.Thread(target=critical_auto_safe,daemon=True).start()
        if t.weekday()==6 and t.hour>=20 and t.second==0:
            threading.Thread(target=safety_fill_safe,daemon=True).start()
        # 20点失败后每分钟重试库存（整批），仅窗口内，不回填跨周数据。
        if t.weekday()==6 and t.hour==20 and t.second==0:
            with db() as c: exists=c.execute('SELECT 1 FROM snapshots WHERE week=?',(week_of(t.date()),)).fetchone()
            if not exists:threading.Thread(target=refresh,daemon=True).start()

def state():
    status=refresh_status_snapshot()
    with db() as c:
        c.execute('BEGIN')
        caches={r['source']:{'rows':json.loads(r['rows_json']),'at':r['fetched_at']} for r in c.execute('SELECT * FROM cache')}
        daily=[{'source':r['source'],'day':r['day'],'rows':json.loads(r['rows_json']),'at':r['fetched_at']} for r in c.execute('SELECT * FROM daily ORDER BY day')]
        forecasts={r['week']:json.loads(r['data']) for r in c.execute('SELECT * FROM forecast')}
        manuals={}
        for r in c.execute('SELECT * FROM manual'):
            manuals.setdefault(r['week'],{})[r['section']]={'revision':r['revision'],'data':json.loads(r['data']),'at':r['updated_at'],'editor':r['editor']}
        snaps=[]
        for r in c.execute('SELECT * FROM snapshots ORDER BY week'):
            x=dict(r);x['data']=json.loads(x['data']);x['forecast']=json.loads(x['forecast']);snaps.append(x)
        quality_parts={}
        for r in c.execute('SELECT * FROM quality_part_meta'):
            quality_parts.setdefault(r['week'],{})[r['part']]={'revision':r['revision'],'editor':r['editor'],'at':r['updated_at'],'legacy':bool(r['legacy'])}
        performance_parts={}
        for r in c.execute('SELECT * FROM performance_part_meta'):
            performance_parts.setdefault(r['week'],{})[r['part']]={'revision':r['revision'],'editor':r['editor'],'at':r['updated_at'],'legacy':bool(r['legacy'])}
        attendance={}
        for r in c.execute('SELECT * FROM attendance ORDER BY day'):
            attendance.setdefault(r['day'],{})[r['category']]=dict(r)
    current=None
    try:current=stock_values({s:v['rows'] for s,v in caches.items()})
    except (KeyError,IndexError):pass
    return {'performance_parts':performance_parts,'quality_parts':quality_parts,'attendance':attendance,'today':now().date().isoformat(),'week':week_of(now().date()),'server_time':stamp(),'status':status,'cache':caches,'daily':daily,'forecast':forecasts,'manual':manuals,'snapshots':snaps,'current':current,'fields':FIELDS,'dc_window_corrected':not ARGS.original_dc_window}

class Conflict(Exception):pass

@contextmanager
def excel_write_connection(existing=None):
    if existing is None:
        with db() as c:yield c
    else:yield existing



def save_manual(p, _connection=None, _quality_parts=None, _performance_parts=None):
    w=week_parse(p.get('week',''));section=p.get('section');editor=str(p.get('editor','')).strip()
    fs=[f for f in FIELDS if f[0]==section]
    if section not in ('placement','quality','performance') or not fs:raise ValueError('未知录入模块')
    if not editor or len(editor)>80:raise ValueError('请填写录入人（1–80字符）')
    data=p.get('data')
    if not isinstance(data,dict) or set(data)!={f[1] for f in fs}:raise ValueError('字段不匹配')
    cleaned={}
    for _,k,label,goal,kind in fs:
        v=data[k]
        if kind=='text':
            if not isinstance(v,str) or len(v)>4000:raise ValueError(label+'须为文本，最多4000字符')
        elif v is not None:
            if isinstance(v,bool):raise ValueError('非法数值')
            v=num(v)
            if v<0 or (kind=='count' and v!=int(v)):raise ValueError(label+'须为非负'+('整数' if kind=='count' else '数值'))
            if kind=='percent' and v>100:raise ValueError('百分数不能大于100')
            if kind=='count':v=int(v)
        cleaned[k]=v
    with excel_write_connection(_connection) as c:
        if not c.in_transaction:c.execute('BEGIN IMMEDIATE')
        old=c.execute('SELECT revision FROM manual WHERE week=? AND section=?',(w,section)).fetchone()
        rev=old['revision'] if old else 0
        if p.get('revision')!=rev:raise Conflict('其他用户已修改该周本模块，请重新加载后再保存；你的未保存内容仍保留')
        if section=='placement' and old:
            previous=c.execute('SELECT data FROM manual WHERE week=? AND section=?',(w,section)).fetchone()
            legacy=json.loads(previous['data'])
            for key in PLACEMENT_LEGACY_LABELS:
                if key in legacy:cleaned[key]=legacy[key]
        scopes=[]
        if section=='quality':
            scopes=list(QUALITY_PARTS) if _quality_parts is None else list(_quality_parts)
            if not scopes or len(set(scopes))!=len(scopes) or any(part not in QUALITY_PARTS for part in scopes):raise ValueError('质量安全分组范围无效')
            previous=c.execute('SELECT data FROM manual WHERE week=? AND section=?',(w,section)).fetchone()
            previous_data=json.loads(previous['data']) if previous else {}
            for part,keys in QUALITY_PARTS.items():
                if part not in scopes and any(cleaned.get(k)!=previous_data.get(k) for k in keys):raise ValueError('不能修改所选分组之外的质量安全数据')
        performance_scopes=[]
        if section=='performance':
            performance_scopes=list(PERFORMANCE_PARTS) if _performance_parts is None else list(_performance_parts)
            if not performance_scopes or len(set(performance_scopes))!=len(performance_scopes) or any(part not in PERFORMANCE_PARTS for part in performance_scopes):raise ValueError('效率分组范围无效')
            previous=c.execute('SELECT data FROM manual WHERE week=? AND section=?',(w,section)).fetchone();previous_data=json.loads(previous['data']) if previous else {}
            for part,keys in PERFORMANCE_PARTS.items():
                if part not in performance_scopes and any(cleaned.get(k)!=previous_data.get(k) for k in keys):raise ValueError('不能修改所选分组之外的效率数据')
        at=stamp();payload=json.dumps(cleaned,ensure_ascii=False)
        c.execute('INSERT OR REPLACE INTO manual VALUES(?,?,?,?,?,?)',(w,section,rev+1,payload,at,editor))
        c.execute('INSERT INTO audit(week,section,revision,data,updated_at,editor) VALUES(?,?,?,?,?,?)',(w,section,rev+1,payload,at,editor))
        for part in scopes:
            meta=c.execute('SELECT revision FROM quality_part_meta WHERE week=? AND part=?',(w,part)).fetchone()
            part_revision=meta['revision']+1 if meta else 1
            c.execute('INSERT OR REPLACE INTO quality_part_meta VALUES(?,?,?,?,?,?)',(w,part,part_revision,editor,at,0))
        for part in performance_scopes:
            meta=c.execute('SELECT revision FROM performance_part_meta WHERE week=? AND part=?',(w,part)).fetchone()
            part_revision=meta['revision']+1 if meta else 1
            c.execute('INSERT OR REPLACE INTO performance_part_meta VALUES(?,?,?,?,?,?)',(w,part,part_revision,editor,at,0))
    return {'ok':True,'revision':rev+1}

def save_attendance(p, _connection=None):
    day=date.fromisoformat(str(p.get('day',''))).isoformat()
    category=p.get('category')
    if category not in ('dc_truck','parcel_ikea','parcel_esp'):raise ValueError('未知出勤类别')
    editor=str(p.get('editor','')).strip()
    if not editor or len(editor)>80:raise ValueError('更新人员姓名须为1–80字符')
    value=p.get('value')
    if value is None or isinstance(value,bool):raise ValueError('请填写人数')
    value=num(value)
    if value<0 or value!=int(value):raise ValueError('人数须为非负整数')
    with excel_write_connection(_connection) as c:
        if not c.in_transaction:c.execute('BEGIN IMMEDIATE')
        old=c.execute('SELECT revision FROM attendance WHERE day=? AND category=?',(day,category)).fetchone()
        revision=old['revision'] if old else 0
        if p.get('revision')!=revision:raise Conflict('其他用户已修改该日期此项出勤，请先复制未保存内容，再点击重新加载后更新')
        at=stamp()
        c.execute('INSERT OR REPLACE INTO attendance VALUES(?,?,?,?,?,?)',(day,category,revision+1,int(value),at,editor))
        c.execute('INSERT INTO attendance_audit(day,category,revision,value,updated_at,editor) VALUES(?,?,?,?,?,?)',(day,category,revision+1,int(value),at,editor))
    return {'ok':True,'revision':revision+1}

SNAPSHOT_KEYS=('DC_Stock','MFU_Total_Stock','MFU_Stock_Truck','MFU_Stock_Parcel','blocked_m3','blocked_qty')

def save_snapshot(p, _connection=None):
    w=week_parse(p.get('week',''))
    target=datetime.combine(week_start(w)+timedelta(days=6),datetime.min.time(),tzinfo=TZ).replace(hour=20)
    if target>now():raise ValueError('仅可补录已过周日20:00采集时间的历史周；不能填写尚未到时间的周末库存')
    editor=str(p.get('editor','')).strip()
    if not editor or len(editor)>80:raise ValueError('更新人员姓名须为1–80字符')
    data=p.get('data')
    if not isinstance(data,dict) or set(data)!=set(SNAPSHOT_KEYS):raise ValueError('请填写全部六项库存及锁定信息')
    values={}
    for k in SNAPSHOT_KEYS:
        v=data[k]
        if v is None or isinstance(v,bool):raise ValueError('全部六项均须填写，0代表明确为0')
        v=num(v)
        if v<0:raise ValueError('库存及锁定信息不能为负数')
        if k=='blocked_qty':
            if v!=int(v) or v>9223372036854775807:raise ValueError('锁定货号数须为非负整数')
            v=int(v)
        values[k]=v
    with excel_write_connection(_connection) as c:
        if not c.in_transaction:c.execute('BEGIN IMMEDIATE')
        old=c.execute('SELECT * FROM snapshots WHERE week=?',(w,)).fetchone()
        if old and old['source']!='manual':raise ValueError('该周已有自动采集快照；为保留真实采集记录，不允许用人工补录覆盖')
        rev=old['revision'] if old else 0
        if p.get('revision')!=rev:raise Conflict('其他用户已更新该周库存；请先复制输入，再重新加载后确认更新')
        at=stamp()
        if old:forecast=old['forecast']
        else:
            f=c.execute('SELECT data FROM forecast WHERE week=?',(w,)).fetchone()
            forecast=f['data'] if f else '{}'
        payload=json.dumps(values,ensure_ascii=False)
        c.execute('INSERT INTO snapshots(week,target_at,captured_at,data,forecast,delayed,source,editor,revision) VALUES(?,?,?,?,?,?,?,?,?) ON CONFLICT(week) DO UPDATE SET captured_at=excluded.captured_at,data=excluded.data,forecast=excluded.forecast,delayed=excluded.delayed,source=excluded.source,editor=excluded.editor,revision=excluded.revision',(w,target.isoformat(),at,payload,forecast,0,'manual',editor,rev+1))
        c.execute('INSERT INTO snapshot_audit(week,revision,data,forecast,updated_at,editor) VALUES(?,?,?,?,?,?)',(w,rev+1,payload,forecast,at,editor))
    return {'ok':True,'revision':rev+1}


AUDIT_CONFIG={
    'weekly':('audit','week',('week','section')),
    'attendance':('attendance_audit','day',('day','category')),
    'snapshot':('snapshot_audit','week',('week',))
}
AUDIT_SECTION_NAMES={'placement':'人员安置','quality':'质量与安全','performance':'操作绩效','headcount':'旧版每周出勤（历史保留）'}
PLACEMENT_LEGACY_LABELS={'open_jobs':'开放岗位个数（历史停用）','mobility':'员工 mobility 个数（历史停用）','transferred':'成功转移员工个数（历史停用）'}
AUDIT_VALUE_NAMES={f[1]:f[2] for f in FIELDS}
AUDIT_VALUE_NAMES.update(PLACEMENT_LEGACY_LABELS)
AUDIT_VALUE_NAMES.update({'DC_Stock':'DC Stock m³','MFU_Total_Stock':'CDC Total Stock m³','MFU_Stock_Truck':'CDC Truck Stock m³','MFU_Stock_Parcel':'CDC Parcel Stock m³','blocked_m3':'CDC blocked article m³','blocked_qty':'CDC blocked article 货号数'})
AUDIT_ATT_NAMES={'dc_truck':'DC&Truck每日出勤','parcel_ikea':'Parcel IKEA每日出勤','parcel_esp':'Parcel ESP每日出勤'}

def audit_time(value):
    if not value:return ''
    try:
        d=datetime.fromisoformat(str(value).replace('Z','+00:00'))
        if d.tzinfo is None:d=d.replace(tzinfo=TZ)
        return d.astimezone(TZ).strftime('%Y-%m-%d %H:%M:%S')
    except ValueError:return str(value).replace('T',' ').split('+')[0]

def audit_page(params):
    def param(k,default=''):
        v=params.get(k,[default])
        if isinstance(v,list):v=v[0] if v else default
        return str(v).strip()
    kind=param('kind','weekly')
    if kind not in AUDIT_CONFIG:raise ValueError('未知审计分类')
    table,period_col,identity=AUDIT_CONFIG[kind]
    page=max(1,int(param('page','1')));size=int(param('size','20'))
    if size not in (10,20,50,100):raise ValueError('分页大小须为10、20、50或100')
    clauses=[];args=[]
    business=[];updates=[]
    for p,op in [('business_from','>='),('business_to','<=')]:
        v=param(p)
        if v:
            v=date.fromisoformat(v).isoformat() if kind=='attendance' else week_parse(v)
            business.append((p,v));clauses.append(period_col+op+'?');args.append(v)
    if len(business)==2 and business[0][1]>business[1][1]:raise ValueError('业务范围起始不得晚于截止')
    for p,op in [('updated_from','>='),('updated_to','<=')]:
        v=param(p)
        if v:
            v=date.fromisoformat(v).isoformat();updates.append((p,v))
            clauses.append("date(updated_at, '+8 hours')"+op+'?');args.append(v)
    if len(updates)==2 and updates[0][1]>updates[1][1]:raise ValueError('更新时间范围起始不得晚于截止')
    editor=param('editor')
    if len(editor)>80:raise ValueError('更新人员姓名筛选不能超过80字符')
    if editor:
        # Literal substring matching avoids treating user text as a LIKE pattern.
        clauses.append('instr(editor, ?) > 0');args.append(editor)
    section=param('section')
    if section:
        allowed=AUDIT_SECTION_NAMES if kind=='weekly' else AUDIT_ATT_NAMES if kind=='attendance' else {}
        if section not in allowed:raise ValueError('分类筛选无效')
        clauses.append(('section' if kind=='weekly' else 'category')+'=?');args.append(section)
    where=' WHERE '+' AND '.join(clauses) if clauses else ''
    with db() as c:
        c.execute('BEGIN')
        total=c.execute('SELECT COUNT(*) FROM '+table+where,args).fetchone()[0]
        pages=max(1,(total+size-1)//size);page=min(page,pages)
        records=c.execute('SELECT * FROM '+table+where+' ORDER BY updated_at DESC,id DESC LIMIT ? OFFSET ?',args+[size,(page-1)*size]).fetchall()
        rows=[]
        for r in records:
            match=' AND '.join(k+'=?' for k in identity)
            old=c.execute('SELECT * FROM '+table+' WHERE '+match+' AND revision<? ORDER BY revision DESC,id DESC LIMIT 1',[r[k] for k in identity]+[r['revision']]).fetchone()
            values={'headcount':r['value']} if kind=='attendance' else json.loads(r['data'])
            prior=({'headcount':old['value']} if kind=='attendance' else json.loads(old['data'])) if old else None
            continuous=(r['revision']==1 and old is None) or (old is not None and old['revision']==r['revision']-1)
            if old is None and r['revision']==1:action='新增'
            elif not continuous:action='保存（历史不完整）'
            elif prior==values:action='保存（值未变化）'
            else:action='修改'
            fields=[]
            for k in dict.fromkeys(list(values)+list(prior or {})):
                fields.append({'key':k,'label':'该日人数' if kind=='attendance' else AUDIT_VALUE_NAMES.get(k,k),'before':prior.get(k) if prior else None,'after':values.get(k),'changed':prior is None or prior.get(k)!=values.get(k) or ((k in prior)!=(k in values)),'before_present':prior is not None and k in prior,'before_known':old is not None,'after_present':k in values})
            rows.append({'id':r['id'],'kind':kind,'period':r[period_col],'category':AUDIT_SECTION_NAMES.get(r['section'],r['section']) if kind=='weekly' else AUDIT_ATT_NAMES.get(r['category'],r['category']) if kind=='attendance' else '历史周末库存人工更新','revision':r['revision'],'previous_revision':old['revision'] if old else None,'editor':r['editor'],'updated_at':audit_time(r['updated_at']),'action':action,'history_complete':continuous,'fields':fields})
    return {'kind':kind,'rows':rows,'total':total,'page':page,'size':size,'pages':pages}


# Excel export/import: no uploaded file is written to the database directory.
XLSX_MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
MAX_XLSX_BYTES=5*1024*1024
MAX_IMPORT_ROWS=2000
EXCEL_KINDS=('attendance','placement','quality','performance','snapshot')
EXCEL_TITLES={'attendance':'每日出勤','placement':'每周人员安置','quality':'每周质量安全','performance':'每周操作绩效','snapshot':'历史周末库存'}
EXCEL_ATT={'DC&truck Onboard headcount':'dc_truck','Parcel-Onboard headcount - IKEA':'parcel_ikea','Parcel-Onboard headcount - ESP':'parcel_esp'}
EXCEL_STOCK_LABELS={'DC_Stock': 'DC Stock m³', 'MFU_Total_Stock': 'CDC Total Stock m³', 'MFU_Stock_Truck': 'CDC Truck Stock m³', 'MFU_Stock_Parcel': 'CDC Parcel Stock m³', 'blocked_m3': 'CDC blocked article m³', 'blocked_qty': 'CDC blocked article 货号数'}

def ensure_excel():
    try:
        import defusedxml
        import openpyxl
    except ImportError as e:raise ValueError('Excel功能需要依赖，请运行：python -m pip install "openpyxl>=3.1.5,<4" "defusedxml>=0.7.1,<1"，然后重启脚本') from e
    if tuple(int(x) for x in re.findall(r'\d+',openpyxl.__version__)[:3]) < (3,1,5):raise ValueError('Excel功能需要依赖，请运行：python -m pip install "openpyxl>=3.1.5,<4" "defusedxml>=0.7.1,<1"，然后重启脚本')
    return openpyxl

def excel_columns(kind):
    if kind not in EXCEL_KINDS:raise ValueError('未知Excel更新模块')
    if kind=='attendance':return ['更新日期','出勤类别','人数','更新人员姓名','版本号（新增填0）']
    labels=list(EXCEL_STOCK_LABELS.values()) if kind=='snapshot' else [f[2] for f in FIELDS if f[0]==kind]
    return ['更新周','更新人员姓名',*labels,'版本号（新增填0）']

def safe_excel_cell(cell,value):
    if value is None:return
    if isinstance(value,(str,int,float)) and not isinstance(value,bool):
        if isinstance(value,float) and not math.isfinite(value):raise ValueError('Excel导出包含非法数值')
        cell.value=value
        # Leading =,+,-,@ in user text must be literal, never an Excel formula.
        if isinstance(value,str):
            if len(value)>32767:raise ValueError('Excel单元格文本过长')
            cell.data_type='s'
    else:raise ValueError('Excel单元格数据类型不支持')

def display_ui_text(value):
    return re.sub('MFU','CDC',str(value),flags=re.I)

def forecast_header_key(value):
    key=str(value or '').strip().lstrip('\ufeff').upper()
    aliases={'CDC_TOTAL_STOCK':'MFU_TOTAL_STOCK','CDC_STOCK_TRUCK':'MFU_STOCK_TRUCK','CDC_STOCK_PARCEL':'MFU_STOCK_PARCEL'}
    return aliases.get(key,key)

def xlsx_bytes(headers,rows,notes=None,template_kind=None):
    op=ensure_excel()
    from io import BytesIO
    from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    wb=op.Workbook();ws=wb.active;ws.title='数据'
    for i,h in enumerate(headers,1):safe_excel_cell(ws.cell(1,i),display_ui_text(h))
    for rindex,row in enumerate(rows,2):
        for cindex,value in enumerate(row,1):safe_excel_cell(ws.cell(rindex,cindex),value)
    ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
    ws.sheet_view.showGridLines=False;ws.row_dimensions[1].height=32
    edge=Side(style='hair',color='E2E8F0')
    for cells in ws.iter_rows():
        for cell in cells:
            cell.font=Font(name='Noto IKEA',size=11,color='0F172A')
            cell.alignment=Alignment(vertical='center',wrap_text=True)
            cell.border=Border(bottom=edge)
            if cell.row==1:
                cell.fill=PatternFill('solid',fgColor='0058A3');cell.font=Font(name='Noto IKEA',size=11,bold=True,color='FFFFFF')
            elif cell.row%2==0:cell.fill=PatternFill('solid',fgColor='F1F5F9')
            if isinstance(cell.value,(int,float)):cell.number_format='0.##########'
    for index,h in enumerate(headers,1):
        maxlen=max([len(str(h))*1.3]+[len(str(row[index-1])) for row in rows[:100] if index<=len(row) and row[index-1] is not None])
        ws.column_dimensions[get_column_letter(index)].width=min(46,max(18,maxlen+3))
    if template_kind:
        if template_kind=='attendance':
            v=DataValidation(type='list',formula1='"'+','.join(EXCEL_ATT)+'"',allow_blank=False)
            v.errorTitle='请选择有效出勤类别';v.error='请使用下拉列表中的类别';v.showErrorMessage=True
            ws.add_data_validation(v);v.add('B2:B2001')
        numeric_columns=[3,5] if template_kind=='attendance' else list(range(3,len(headers)+1))
        for idx in numeric_columns:
            if template_kind not in ('attendance','snapshot'):
                field_index=idx-3;fs=[f for f in FIELDS if f[0]==template_kind]
                if field_index<len(fs) and fs[field_index][4]=='text':continue
            dv=DataValidation(type='decimal',operator='greaterThanOrEqual',formula1=0,allow_blank=True)
            dv.errorTitle='数值要求';dv.error='请输入非负数，人数/货号数/版本号必须为整数';dv.showErrorMessage=True
            ws.add_data_validation(dv);dv.add(f'{get_column_letter(idx)}2:{get_column_letter(idx)}2001')
        # Blank entry row has no sample values that could be imported by mistake.
        if not rows:
            for col in range(1,len(headers)+1):ws.cell(2,col).alignment=Alignment(vertical='center',wrap_text=True)
        ws.auto_filter.ref=f'A1:{get_column_letter(len(headers))}{max(2,len(rows)+1)}'
    info=wb.create_sheet('填写说明' if template_kind else '导出说明')
    for i,note in enumerate(notes or [],1):
        safe_excel_cell(info.cell(i,1),display_ui_text(note));info.cell(i,1).font=Font(name='Noto IKEA',size=11);info.cell(i,1).alignment=Alignment(wrap_text=True,vertical='top');info.row_dimensions[i].height=36
    info.column_dimensions['A'].width=110
    buf=BytesIO();wb.save(buf);wb.close();return buf.getvalue()

def export_xlsx(p):
    headers=p.get('headers');rows=p.get('rows')
    if not isinstance(headers,list) or not headers or len(headers)>100:raise ValueError('Excel导出表头无效')
    if not isinstance(rows,list) or len(rows)>10000:raise ValueError('最多导出10000行')
    if len(rows)*len(headers)>200000:raise ValueError('导出表格超过200000单元格，请缩小查看范围')
    if any(not isinstance(r,list) or len(r)!=len(headers) for r in rows):raise ValueError('Excel导出列数不一致')
    title=str(p.get('title','看板表格'))[:150];scope=str(p.get('scope',''))[:250]
    notes=['表格：'+title,'查看范围：'+scope,'导出时间（北京时间）：'+now().strftime('%Y-%m-%d %H:%M:%S'),'数据按下载时网页表格显示内容导出。保留“已知部分”、N/A、缺失值及人工来源标记；不把缺失值当作0。','此文件用于查看；如需更新，请到维护页下载对应上传模板。']
    result=xlsx_bytes([str(h) for h in headers],rows,notes)
    formats=p.get('formats')
    if formats is not None:
        if not isinstance(formats,list) or len(formats)!=len(rows) or any(not isinstance(r,list) or len(r)!=len(headers) for r in formats):raise ValueError('导出格式与数据尺寸不一致')
        if any(fmt not in (None,'0','0.00') for row in formats for fmt in row):raise ValueError('导出数字格式不支持')
        from io import BytesIO
        op=ensure_excel();wb=op.load_workbook(BytesIO(result));ws=wb['数据']
        for i,row_formats in enumerate(formats,2):
            for j,fmt in enumerate(row_formats,1):
                if fmt not in (None,'0','0.00'):raise ValueError('导出数字格式不支持')
                if fmt and isinstance(ws.cell(i,j).value,(int,float)):ws.cell(i,j).number_format=fmt
        buf=BytesIO();wb.save(buf);wb.close();result=buf.getvalue()
    return result

def excel_template(kind,prefill=False,business_from='',business_to=''):
    headers=excel_columns(kind);rows=[]
    if business_from:business_from=date.fromisoformat(business_from).isoformat() if kind=='attendance' else week_parse(business_from)
    if business_to:business_to=date.fromisoformat(business_to).isoformat() if kind=='attendance' else week_parse(business_to)
    if business_from and business_to and business_from>business_to:raise ValueError('模板业务范围无效')
    if prefill:
        with db() as c:
            c.execute('BEGIN')
            if kind=='attendance':table='attendance';period='day';clause=[];params=[]
            elif kind=='snapshot':table='snapshots';period='week';clause=["source='manual'"];params=[]
            else:table='manual';period='week';clause=['section=?'];params=[kind]
            if business_from:clause.append(period+'>=?');params.append(business_from)
            if business_to:clause.append(period+'<=?');params.append(business_to)
            query='SELECT * FROM '+table+(' WHERE '+' AND '.join(clause) if clause else '')+' ORDER BY '+period
            records=c.execute(query,params).fetchall()
            if len(records)>MAX_IMPORT_ROWS:raise ValueError('现有数据超过2000行，请缩小模板业务范围')
            for r in records:
                if kind=='attendance':
                    label=next(k for k,v in EXCEL_ATT.items() if v==r['category']);rows.append([r['day'],label,r['value'],r['editor'],r['revision']])
                else:
                    data=json.loads(r['data']);keys=list(EXCEL_STOCK_LABELS) if kind=='snapshot' else [f[1] for f in FIELDS if f[0]==kind]
                    rows.append([r['week'],'' if (kind=='quality' and r['editor'] in (SAFETY_RESET_EDITOR,SAFETY_AUTOFILL_EDITOR) or kind in ('quality','performance') and r['editor']==CRITICAL_AUTO_EDITOR) else r['editor'],*[data.get(k) for k in keys],r['revision']])
    notes=['模板模块：'+EXCEL_TITLES[kind],'在“数据”工作表填写；请勿修改列名、增加列或使用Excel公式。','日期用YYYY-MM-DD，周用YYYY-Www（例如2026-W50）；也接受年份周数202650。','版本号：新增填0；更新已有记录必须填写其当前版本号。可下载“现有数据模板”自动带出已选业务日期/周的数据及版本。','每行独立填写更新人员姓名；一次最多2000行。先上传校验预览，再点击“确认导入”。','同一文件不得重复同一业务记录。任一行错误/版本冲突，整批不写入；确认时再次检查版本，避免覆盖其他人的更新。','空白数值字段表示未填（保存NULL）；0表示明确为0。每行按完整模块保存，不是只更新非空字段。','百分数直接填数字，例如0.02表示0.02%，不要使用Excel的百分比单元格格式。','每日出勤的日期、类别、人数、姓名必填；库存的六项、更新周、姓名必填。本周人员安置信息更新可以留空。','库存仅补录已过周日20:00的历史周，不能覆盖自动快照；CDC总库存与Truck+Parcel不一致会提示警告。','下载“现有数据模板”只带所选日期/周中已存在的记录；库存只带人工补录记录，不带自动快照。未存在的记录可自行新增并填版本0。']
    return xlsx_bytes(headers,rows,notes,kind)

def read_import_rows(kind,content):
    from io import BytesIO
    from zipfile import ZipFile,BadZipFile
    op=ensure_excel();headers=excel_columns(kind)
    if not content or len(content)>MAX_XLSX_BYTES:raise ValueError('仅支持不超过5MB的.xlsx文件')
    try:
        with ZipFile(BytesIO(content)) as z:
            entries=z.infolist()
            if len(entries)>500 or sum(i.file_size for i in entries)>40*1024*1024:raise ValueError('Excel文件内容过大')
            names=[i.filename for i in entries]
            if any('vbaproject' in n.lower() or 'externallinks/' in n.lower() for n in names):raise ValueError('上传文件不能包含宏或外部工作簿链接')
            if '[Content_Types].xml' not in names or 'xl/workbook.xml' not in names:raise ValueError('文件不是有效的.xlsx工作簿')
    except BadZipFile as e:raise ValueError('文件不是有效的.xlsx，请不要上传.xls/.csv或仅修改后缀') from e
    try:wb=op.load_workbook(BytesIO(content),read_only=True,data_only=False,keep_links=False)
    except Exception as e:raise ValueError('Excel文件损坏或结构不支持，请重新下载模板填写') from e
    try:
        if '数据' not in wb.sheetnames:raise ValueError('找不到“数据”工作表，请使用本模块下载的模板')
        if any(s not in ('数据','填写说明') for s in wb.sheetnames):raise ValueError('请使用维护页模板，只保留“数据”和“填写说明”工作表')
        ws=wb['数据']
        if ws.max_row>MAX_IMPORT_ROWS+20:raise ValueError('一次最多2000行，请清除多余数据行后分批上传')
        if ws.max_column>len(headers):raise ValueError('模板包含额外列，请勿修改模板结构')
        first=next(ws.iter_rows(min_row=1,max_row=1,max_col=len(headers)))
        if [display_ui_text(str(c.value or '').strip()) for c in first]!=[display_ui_text(h) for h in headers]:raise ValueError('表头与当前模块模板不一致，请重新下载对应模板')
        result=[]
        for number,cells in enumerate(ws.iter_rows(min_row=2,max_col=len(headers)),2):
            if all(c.value is None or c.value=='' for c in cells):continue
            if len(result)>=MAX_IMPORT_ROWS:raise ValueError('一次最多2000条记录')
            errors=[];values=[]
            for cell in cells:
                if cell.data_type in ('f','e'):errors.append('不允许公式或Excel错误值')
                if isinstance(cell.value,(int,float)) and '%' in str(cell.number_format):errors.append('请直接填写百分数数值，不要使用Excel百分比格式')
                values.append(cell.value)
            result.append((number,values,'；'.join(dict.fromkeys(errors))))
        if not result:raise ValueError('模板没有数据行，请在“数据”工作表填写后上传')
        return result
    finally:wb.close()

def import_date(value):
    if isinstance(value,datetime):return value.date().isoformat()
    if isinstance(value,date):return value.isoformat()
    return date.fromisoformat(str(value).strip()).isoformat()

def import_number(value):
    if value is None or value=='':return None
    if isinstance(value,bool):raise ValueError('不能用TRUE/FALSE表示数值')
    if isinstance(value,str):value=value.strip()
    return num(value)

def import_payload(kind,values):
    revision=0 if values[-1] is None or values[-1]=='' else import_number(values[-1])
    if revision is None or revision<0 or revision!=int(revision):raise ValueError('版本号须为非负整数，新增填0')
    revision=int(revision)
    if kind=='attendance':
        label=str(values[1] or '').strip()
        if label not in EXCEL_ATT:raise ValueError('出勤类别须使用模板中的下拉选项')
        return {'day':import_date(values[0]),'category':EXCEL_ATT[label],'value':import_number(values[2]),'editor':str(values[3] or '').strip(),'revision':revision}
    w=week_parse(values[0]);editor=str(values[1] or '').strip();data={}
    if kind=='snapshot':data={key:import_number(value) for key,value in zip(EXCEL_STOCK_LABELS,values[2:-1])}
    else:
        for f,value in zip([f for f in FIELDS if f[0]==kind],values[2:-1]):
            if f[4]=='text':data[f[1]]='' if value is None else str(value)
            else:data[f[1]]=import_number(value)
    p={'week':w,'editor':editor,'revision':revision,'data':data}
    if kind!='snapshot':p['section']=kind
    return p

def import_identity(kind,p):return (p['day'],p['category']) if kind=='attendance' else (p['week'],kind)

def save_import_payload(kind,p,c):
    return save_attendance(p,_connection=c) if kind=='attendance' else save_snapshot(p,_connection=c) if kind=='snapshot' else save_manual(p,_connection=c)

def preview_import(kind,content):
    if kind not in EXCEL_KINDS:raise ValueError('未知上传模块')
    rows=read_import_rows(kind,content);errors=[];warnings=[];jobs=[];seen=set();summary=[]
    with db() as c:
        c.execute('BEGIN IMMEDIATE');c.execute('SAVEPOINT xlsx_preview')
        try:
            for rownumber,values,cellerror in rows:
                c.execute('SAVEPOINT xlsx_row')
                try:
                    if cellerror:raise ValueError(cellerror)
                    p=import_payload(kind,values);identity=import_identity(kind,p)
                    if identity in seen:raise ValueError('文件中同一日期/类别或同一周重复；请合并为一行')
                    seen.add(identity);save_import_payload(kind,p,c)
                    jobs.append({'row':rownumber,'payload':p})
                    summary.append({'row':rownumber,'period':p.get('day',p.get('week')),'category':next((k for k,v in EXCEL_ATT.items() if v==p.get('category')),EXCEL_TITLES[kind]),'editor':p['editor'],'action':'新增' if p['revision']==0 else '更新','revision':p['revision']})
                    if kind=='snapshot':
                        d=p['data'];diff=d['MFU_Total_Stock']-d['MFU_Stock_Truck']-d['MFU_Stock_Parcel']
                        if abs(diff)>0.01:warnings.append({'row':rownumber,'message':'CDC总库存与Truck+Parcel之和不一致，差值 '+str(round(diff,4))+' m³'})
                except Exception as e:
                    c.execute('ROLLBACK TO xlsx_row');errors.append({'row':rownumber,'message':str(e)[:500]})
                finally:c.execute('RELEASE xlsx_row')
        finally:c.execute('ROLLBACK TO xlsx_preview');c.execute('RELEASE xlsx_preview')
        if errors:return {'ok':False,'kind':kind,'total':len(rows),'valid':len(jobs),'errors':errors,'warnings':warnings,'summary':summary,'message':'存在错误，整批未写入。请修正模板后重新上传。'}
        import secrets
        token=secrets.token_urlsafe(24);created=stamp();expiry=(now()+timedelta(minutes=15)).isoformat(timespec='seconds')
        c.execute('DELETE FROM xlsx_import_jobs WHERE expires_at<?',(created,))
        c.execute('INSERT INTO xlsx_import_jobs VALUES(?,?,?,?,?)',(token,kind,json.dumps(jobs,ensure_ascii=False),created,expiry))
    return {'ok':True,'kind':kind,'token':token,'total':len(jobs),'errors':[],'warnings':warnings,'summary':summary,'expires_at':expiry,'message':'校验通过。尚未写入，请确认导入。'}

def confirm_import(p):
    token=str(p.get('token',''));kind=p.get('kind')
    if kind not in EXCEL_KINDS or not token or len(token)>100:raise ValueError('导入确认信息无效')
    with db() as c:
        c.execute('BEGIN IMMEDIATE')
        job=c.execute('SELECT * FROM xlsx_import_jobs WHERE token=? AND kind=?',(token,kind)).fetchone()
        if not job:raise Conflict('该预览已失效或已导入，请重新上传校验')
        if datetime.fromisoformat(job['expires_at'])<now():raise Conflict('预览已超过15分钟，请重新上传校验')
        jobs=json.loads(job['payload'])
        for item in jobs:
            try:save_import_payload(kind,item['payload'],c)
            except Exception as e:raise Conflict('第'+str(item['row'])+'行确认失败：'+str(e)+'；整批未写入，请重新下载现有数据模板后上传') from e
        c.execute('DELETE FROM xlsx_import_jobs WHERE token=?',(token,))
    return {'ok':True,'kind':kind,'count':len(jobs),'message':'全部记录已更新，并按原规则保存人工修改历史'}


# Forecast writes are separate from local metric uploads. Never TRUNCATE.
FORECAST_TABLE='SHABO1.FORECAST'
FORECAST_COLUMNS=['YEAR_WEEK','DC_Total_Handled_Flow','Total_Picked_Order_Truck','Total_Picked_Order_Parcel','DC_Stock','MFU_Total_Stock','MFU_Stock_Truck','MFU_Stock_Parcel']
FORECAST_DB_COLUMNS=[c.upper() for c in FORECAST_COLUMNS]
FORECAST_NUMBER_TYPES={'NUMBER','FLOAT','BINARY_FLOAT','BINARY_DOUBLE'}
FORECAST_TEXT_TYPES={'CHAR','VARCHAR2','NCHAR','NVARCHAR2'}

@contextmanager
def forecast_connection():
    if DRIVER is None:raise ValueError('缺少Oracle驱动，请安装oracledb后重启')
    text=SQL_FILES['FORECAST.sql']
    dsn=re.search(r'Host&Port&Database:\s*`([^`]+)`',text)[1]
    user=re.search(r'Username:\s*`([^`]+)`',text)[1]
    password=re.search(r'Password:\s*`([^`]+)`',text)[1]
    with DRIVER.connect(user=user,password=password,dsn=dsn,tcp_connect_timeout=15) as conn:
        conn.autocommit=False;conn.call_timeout=180000;yield conn

def forecast_error(exc):
    message=str(exc)
    for text in SQL_FILES.values():
        for secret in re.findall(r'(?:Password|Username):\s*`([^`]+)`',text):message=message.replace(secret,'***')
    return message[:600]

def forecast_schema(conn):
    with conn.cursor() as cur:
        cur.execute('SELECT COLUMN_NAME,DATA_TYPE,DATA_LENGTH,DATA_PRECISION,DATA_SCALE,CHAR_LENGTH,NULLABLE FROM ALL_TAB_COLUMNS WHERE OWNER=:1 AND TABLE_NAME=:2 ORDER BY COLUMN_ID',('SHABO1','FORECAST'));data=cur.fetchall()
    fields=['name','type','length','precision','scale','char_length','nullable']
    schema={str(row[0]).upper():dict(zip(fields,row)) for row in data}
    missing=[c for c in FORECAST_DB_COLUMNS if c not in schema]
    if missing:raise ValueError('Oracle目标表字段不可见或缺失：'+', '.join(missing)+'；请确认表存在并已授予访问权限')
    return {c:schema[c] for c in FORECAST_DB_COLUMNS}

def forecast_decimal(value):
    from decimal import InvalidOperation
    if value is None or value=='' or isinstance(value,bool):raise ValueError('预测数值均须填写，0表示明确为0')
    try:v=Decimal(str(value).strip())
    except InvalidOperation as e:raise ValueError('预测数值须为有效数字') from e
    if not v.is_finite() or v<0:raise ValueError('预测数值须为非负有限数字')
    return v

def forecast_number_text(value):
    d=value if isinstance(value,Decimal) else Decimal(str(value))
    if d==0:return '0'
    text=format(d,'f');return text.rstrip('0').rstrip('.') if '.' in text else text

def validate_forecast_number(value,meta,label):
    from decimal import localcontext
    dtype=str(meta['type']).upper()
    if dtype in FORECAST_NUMBER_TYPES:
        if value and (abs(value)>=Decimal('1e126') or abs(value)<Decimal('1e-130')):raise ValueError(label+'超出Oracle数值范围')
        if dtype=='NUMBER':
            with localcontext() as context:
                context.prec=100;precision=meta.get('precision');scale=meta.get('scale')
                if scale is not None and value!=value.quantize(Decimal(1).scaleb(-int(scale))):raise ValueError(label+'小数位不符合数据库精度，禁止静默四舍五入')
                if precision is not None and scale is not None and abs(value)>=Decimal(10)**(int(precision)-int(scale)):raise ValueError(label+'超过数据库字段精度')
                if precision is None and len(''.join(str(d) for d in value.as_tuple().digits).rstrip('0'))>38:raise ValueError(label+'有效数字超过Oracle NUMBER精度')
        return
    if dtype in FORECAST_TEXT_TYPES:
        limit=int(meta.get('char_length') or meta.get('length') or 0)
        if limit and len(forecast_number_text(value))>limit:raise ValueError(label+'超过数据库字段长度')
        return
    raise ValueError(label+'数据库类型不支持：'+dtype)

def forecast_db_values(rows,schema):
    result=[]
    for row in rows:
        w=week_parse(row['YEAR_WEEK']);year=int(w[:4]);week=int(w[-2:]);m=schema['YEAR_WEEK'];dtype=str(m['type']).upper()
        if dtype in FORECAST_NUMBER_TYPES:
            yearweek=year*100+week;validate_forecast_number(Decimal(yearweek),m,'YEAR_WEEK')
        elif dtype in FORECAST_TEXT_TYPES:
            limit=int(m.get('char_length') or m.get('length') or 0)
            if limit and limit<6:raise ValueError('YEAR_WEEK字段长度不足以保存年份周数')
            yearweek=f'{year:04d}-{week:02d}' if not limit or limit>=7 else f'{year:04d}{week:02d}'
        else:raise ValueError('YEAR_WEEK数据库类型不支持：'+dtype)
        values=[yearweek]
        for c in FORECAST_COLUMNS[1:]:
            value=forecast_decimal(row[c]);meta=schema[c.upper()];validate_forecast_number(value,meta,c)
            values.append(forecast_number_text(value) if str(meta['type']).upper() in FORECAST_TEXT_TYPES else value)
        result.append(tuple(values))
    return result

def read_forecast_database(conn,schema):
    selects=[]
    for c in FORECAST_DB_COLUMNS:
        if str(schema[c]['type']).upper() in FORECAST_NUMBER_TYPES:selects.append("TO_CHAR("+c+", 'TM9', 'NLS_NUMERIC_CHARACTERS=''.,''') AS "+c)
        elif str(schema[c]['type']).upper() in FORECAST_TEXT_TYPES:selects.append(c)
        else:raise ValueError(c+'目标字段类型不支持')
    with conn.cursor() as cur:
        cur.arraysize=1000;cur.execute('SELECT '+','.join(selects)+' FROM '+FORECAST_TABLE);rows=cur.fetchall()
    if len(rows)>50000:raise ValueError('目标表超过50000行，请由管理员检查后再使用整表上传')
    return [dict(zip(FORECAST_COLUMNS,[None if v is None else str(v) for v in r])) for r in rows]

def forecast_semantic(rows):
    normalized=[]
    for r in rows:
        try:w=week_parse(r['YEAR_WEEK'])
        except Exception:w='INVALID:'+str(r.get('YEAR_WEEK'))
        values=[w]
        for c in FORECAST_COLUMNS[1:]:
            v=r.get(c)
            if v is None:values.append(None)
            else:
                try:values.append(forecast_number_text(v))
                except Exception:values.append('INVALID:'+str(v))
        normalized.append(values)
    return sorted(normalized,key=lambda v:json.dumps(v,ensure_ascii=False))

def forecast_fingerprint(rows):
    import hashlib
    return hashlib.sha256(json.dumps(forecast_semantic(rows),ensure_ascii=False,separators=(',',':')).encode()).hexdigest()

def read_forecast_upload(content):
    from io import BytesIO
    from zipfile import ZipFile,BadZipFile
    op=ensure_excel()
    if not content or len(content)>MAX_XLSX_BYTES:raise ValueError('仅支持5MB以内的.xlsx预测文件')
    try:
        with ZipFile(BytesIO(content)) as z:
            items=z.infolist()
            if len(items)>500 or sum(i.file_size for i in items)>40*1024*1024:raise ValueError('预测工作簿内容过大')
            if any('vbaproject' in i.filename.lower() or 'externallinks/' in i.filename.lower() for i in items):raise ValueError('预测文件不能包含宏或外部工作簿链接')
            if 'xl/workbook.xml' not in z.namelist():raise ValueError('预测文件不是有效.xlsx')
    except BadZipFile as e:raise ValueError('预测文件不是有效.xlsx，不能仅修改文件后缀') from e
    try:wb=op.load_workbook(BytesIO(content),read_only=True,data_only=False,keep_links=False)
    except Exception as e:raise ValueError('无法读取预测工作簿，请重新下载模板填写') from e
    try:
        matches=[]
        for ws in wb.worksheets:
            header=[forecast_header_key(c.value) for c in next(ws.iter_rows(min_row=1,max_row=1,max_col=8))]
            if header==FORECAST_DB_COLUMNS:matches.append(ws)
        if len(matches)!=1:raise ValueError('必须仅有一个工作表首行匹配模板8列表头；表头大小写/首尾空格可自动识别')
        ws=matches[0]
        if ws.max_column>8:raise ValueError('预测模板只能包含8列，请清除额外列')
        if ws.max_row>MAX_IMPORT_ROWS+20:raise ValueError('预测上传一次最多2000行')
        rows=[];errors=[];warnings=[];seen=set();nonempty=0
        for number,cells in enumerate(ws.iter_rows(min_row=2,max_col=8),2):
            if all(c.value is None or c.value=='' for c in cells):continue
            nonempty+=1
            if nonempty>MAX_IMPORT_ROWS:raise ValueError('预测上传一次最多2000条记录')
            try:
                if any(c.data_type in ('f','e') for c in cells):raise ValueError('不允许Excel公式或错误值，请粘贴为数值')
                if any('%' in str(c.number_format) for c in cells[1:]):raise ValueError('预测字段不能使用Excel百分比格式')
                week=week_parse(cells[0].value)
                if week in seen:raise ValueError('同一年份周数重复：'+week)
                seen.add(week);r={'YEAR_WEEK':week}
                for c,cell in zip(FORECAST_COLUMNS[1:],cells[1:]):
                    v=forecast_decimal(cell.value)
                    if c in ('Total_Picked_Order_Truck','Total_Picked_Order_Parcel') and v!=v.to_integral_value():raise ValueError(c+'订单数须为整数')
                    r[c]=forecast_number_text(v)
                rows.append({'excel_row':number,'data':r})
                diff=forecast_decimal(r['MFU_Total_Stock'])-forecast_decimal(r['MFU_Stock_Truck'])-forecast_decimal(r['MFU_Stock_Parcel'])
                if abs(diff)>Decimal('0.01'):warnings.append({'row':number,'message':'CDC总库存与Truck+Parcel之和不一致，差值 '+forecast_number_text(diff)+' m³'})
            except Exception as e:errors.append({'row':number,'message':forecast_error(e)})
        if not nonempty:raise ValueError('预测文件没有数据行；禁止用空文件清空Oracle预测表')
        return rows,errors,warnings,nonempty
    finally:wb.close()

def forecast_template(prefill=False):
    rows=[]
    if prefill:
        with forecast_connection() as conn:
            schema=forecast_schema(conn);existing=read_forecast_database(conn,schema)
        if len(existing)>MAX_IMPORT_ROWS:raise ValueError('当前预测超过2000行，请由管理员检查后导出')
        rows=[[r.get(c) for c in FORECAST_COLUMNS] for r in existing]
    notes=['与用户提供Forecast.xlsx的8字段一致；表头尾部空格会自动去除。 界面及模板使用CDC名称；Oracle原MFU列名保留，上传会自动映射，新CDC与旧MFU表头均兼容。','YEAR_WEEK可写2026-43、2026-W43或202643；其他7列为非负数，Truck/Parcel订单数为整数。','更新人员姓名在网页填写，不需要增加Excel列。禁止公式、百分比及宏。','危险操作：确认后清空SHABO1.FORECAST现有全部数据，再插入本文件全部有效行；未包含的周也会被删除。','先预览，再输入SHABO1.FORECAST并勾选全量覆盖确认。预览有效期15分钟，确认时再次检查原表有无变化。','采用DELETE+INSERT同一事务；不使用TRUNCATE。替换前8字段备份保存在工具SQLite中，可下载。','内嵌FORECAST.sql账号须具备目标表SELECT、DELETE、INSERT及锁表所需权限。','提交成功后替换本地当前预测缓存；历史库存快照及其冻结预测值保持不变。']
    from io import BytesIO
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter
    op=ensure_excel();wb=op.load_workbook(BytesIO(xlsx_bytes(FORECAST_COLUMNS,rows,notes)));ws=wb['数据'];wb['导出说明'].title='填写说明'
    for col in range(2,9):
        dv=DataValidation(type='whole' if col in (3,4) else 'decimal',operator='greaterThanOrEqual',formula1=0,allow_blank=False)
        dv.showErrorMessage=True;dv.error='预测须为非负数，订单数须为整数';ws.add_data_validation(dv);dv.add(f'{get_column_letter(col)}2:{get_column_letter(col)}2001')
    for row in range(2,max(2,len(rows)+1)+1):ws.cell(row,1).number_format='@'
    ws.auto_filter.ref=f'A1:H{max(2,len(rows)+1)}';buf=BytesIO();wb.save(buf);wb.close();return buf.getvalue()

def preview_forecast(content,editor):
    editor=str(editor).strip()
    if not editor or len(editor)>80:raise ValueError('请填写更新人员姓名（1–80字符）')
    parsed,errors,warnings,total=read_forecast_upload(content)
    if errors:return {'ok':False,'total':total,'errors':errors,'warnings':warnings,'rows':[r['data'] for r in parsed],'message':'存在错误，尚未写入Oracle；请修正后重新上传'}
    try:
        with forecast_connection() as conn:
            schema=forecast_schema(conn);old=read_forecast_database(conn,schema)
        for item in parsed:
            try:forecast_db_values([item['data']],schema)
            except Exception as e:errors.append({'row':item['excel_row'],'message':forecast_error(e)})
    except Exception as e:raise ValueError('校验需要连接Oracle目标表：'+forecast_error(e)) from e
    if errors:return {'ok':False,'total':total,'errors':errors,'warnings':warnings,'rows':[r['data'] for r in parsed],'message':'预测值不符合数据库字段要求，尚未写入Oracle'}
    import secrets
    token=secrets.token_urlsafe(24);created=stamp();expires=(now()+timedelta(minutes=15)).isoformat(timespec='seconds');payload={'rows':[r['data'] for r in parsed],'old_rows':old}
    with db() as c:
        c.execute("DELETE FROM forecast_upload_jobs WHERE expires_at<? AND status='pending'",(created,))
        c.execute('INSERT INTO forecast_upload_jobs(token,payload,editor,baseline,schema_json,created_at,expires_at,status) VALUES(?,?,?,?,?,?,?,?)',(token,json.dumps(payload,ensure_ascii=False),editor,forecast_fingerprint(old),json.dumps(schema,ensure_ascii=False),created,expires,'pending'))
    oldweeks=set()
    for r in old:
        try:oldweeks.add(week_parse(r['YEAR_WEEK']))
        except Exception:pass
    return {'ok':True,'token':token,'total':total,'old_count':len(old),'removed_weeks':sorted(oldweeks-{r['data']['YEAR_WEEK'] for r in parsed}),'editor':editor,'rows':payload['rows'],'errors':[],'warnings':warnings,'expires_at':expires,'message':'校验通过，尚未更新Oracle；确认后整表替换'}

def sync_forecast_cache(rows):
    at=stamp();normalized=[]
    for r in rows:
        item={norm(c):(r[c] if c=='YEAR_WEEK' else num(r[c])) for c in FORECAST_COLUMNS};item['week']=week_parse(r['YEAR_WEEK']);normalized.append(item)
    with db() as c:
        c.execute('BEGIN IMMEDIATE');c.execute('DELETE FROM forecast')
        for r in normalized:c.execute('INSERT INTO forecast VALUES(?,?,?)',(r['week'],json.dumps(r,ensure_ascii=False),at))
        c.execute('INSERT OR REPLACE INTO cache VALUES(?,?,?)',('FORECAST.sql',json.dumps(normalized,ensure_ascii=False),at))
    set_sql_phase('FORECAST.sql','done',None,timing={},ok=True,at=at,last_success_at=at,error=None,mode='upload')
    mark_data_updated()

def mark_forecast_job(token,status,message,history_id=None):
    with db() as c:
        c.execute('UPDATE forecast_upload_jobs SET status=? WHERE token=?',(status,token))
        if history_id is not None:c.execute('UPDATE forecast_upload_history SET status=?,message=?,updated_at=? WHERE id=?',(status,message,stamp(),history_id))

def confirm_forecast(p):
    token=str(p.get('token',''))
    if not token or len(token)>100 or str(p.get('confirmation','')).strip().upper()!=FORECAST_TABLE or p.get('acknowledge') is not True:raise ValueError('请输入SHABO1.FORECAST并勾选全量覆盖确认')
    if not LOCK.acquire(timeout=180):raise Conflict('SQL刷新正在进行，请稍后再次确认')
    claimed=False;history_id=None;committed=False;commit_attempted=False;rollback_failed=False;new_rows=[]
    try:
        with db() as c:
            c.execute('BEGIN IMMEDIATE');job=c.execute('SELECT * FROM forecast_upload_jobs WHERE token=?',(token,)).fetchone()
            if not job or job['status']!='pending':raise Conflict('该预测预览已使用或失效，请重新上传，勿重复覆盖')
            if datetime.fromisoformat(job['expires_at'])<now():raise Conflict('预测预览超过15分钟，请重新上传校验')
            c.execute("UPDATE forecast_upload_jobs SET status='processing' WHERE token=?",(token,));claimed=True
        new_rows=json.loads(job['payload'])['rows']
        if not new_rows:raise ValueError('禁止用空数据替换预测表')
        with forecast_connection() as conn:
            try:
                schema=forecast_schema(conn)
                if schema!=json.loads(job['schema_json']):raise Conflict('目标表结构已改变，请重新上传校验')
                values=forecast_db_values(new_rows,schema)
                with conn.cursor() as cur:cur.execute('LOCK TABLE '+FORECAST_TABLE+' IN EXCLUSIVE MODE NOWAIT')
                old=read_forecast_database(conn,schema)
                if forecast_fingerprint(old)!=job['baseline']:raise Conflict('预览后Oracle预测表已被他人修改，必须重新上传校验')
                # Backup is committed to SQLite before any Oracle DELETE is executed.
                with db() as c:
                    cursor=c.execute('INSERT INTO forecast_upload_history(token,editor,updated_at,old_count,new_count,status,message,old_rows,new_rows) VALUES(?,?,?,?,?,?,?,?,?)',(token,job['editor'],stamp(),len(old),len(new_rows),'processing','替换前备份已保存，准备事务写入',json.dumps(old,ensure_ascii=False),json.dumps(new_rows,ensure_ascii=False)));history_id=cursor.lastrowid
                insert='INSERT INTO '+FORECAST_TABLE+' ('+','.join(FORECAST_DB_COLUMNS)+') VALUES ('+','.join(':'+str(i) for i in range(1,9))+')'
                with conn.cursor() as cur:
                    cur.execute('DELETE FROM '+FORECAST_TABLE);cur.executemany(insert,values)
                verified=read_forecast_database(conn,schema)
                if len(verified)!=len(new_rows) or forecast_semantic(verified)!=forecast_semantic(new_rows):raise ValueError('插入后数据核对不一致，禁止提交')
                commit_attempted=True;conn.commit();committed=True
            except Exception:
                try:conn.rollback()
                except Exception:rollback_failed=True
                raise
        message='Oracle预测表已全量更新，替换前8字段备份已保存';warning=''
        try:sync_forecast_cache(verified)
        except Exception as e:warning='Oracle已提交，本地缓存同步失败，请刷新SQL核实：'+forecast_error(e)
        try:mark_forecast_job(token,'success',message+('；'+warning if warning else ''),history_id)
        except Exception as e:warning+=(('；' if warning else '')+'Oracle已提交，记录写入异常：'+forecast_error(e))
        return {'ok':True,'count':len(new_rows),'history_id':history_id,'message':message,'warning':warning}
    except Exception as e:
        if committed:
            message='Oracle已提交，后续本地处理异常，请刷新SQL核实，勿重复使用该预览：'+forecast_error(e)
            try:mark_forecast_job(token,'success',message,history_id)
            except Exception:pass
            return {'ok':True,'count':len(new_rows),'history_id':history_id,'message':message,'warning':message}
        uncertain=commit_attempted or rollback_failed
        message=('提交/回滚结果无法确认，可能已提交；请刷新SQL并由管理员核实，禁止重复使用该预览。' if uncertain else '整表更新未成功，Oracle事务已回滚或尚未修改数据。')+forecast_error(e)
        if claimed:
            try:mark_forecast_job(token,'unknown' if uncertain else 'failed',message,history_id)
            except Exception:pass
        raise Conflict(message) from e
    finally:LOCK.release()

def forecast_history():
    with db() as c:
        total=c.execute('SELECT COUNT(*) FROM forecast_upload_history').fetchone()[0]
        rows=[dict(r) for r in c.execute('SELECT id,editor,updated_at,old_count,new_count,status,message FROM forecast_upload_history ORDER BY id DESC LIMIT 50')]
    return {'rows':rows,'total':total}

def forecast_backup(token='',history_id=None):
    with db() as c:
        if history_id is not None:
            r=c.execute('SELECT old_rows,editor,updated_at FROM forecast_upload_history WHERE id=?',(int(history_id),)).fetchone()
            if not r:raise ValueError('预测更新记录不存在')
            rows=json.loads(r['old_rows']);editor=r['editor'];created=r['updated_at']
        else:
            r=c.execute('SELECT payload,editor,created_at FROM forecast_upload_jobs WHERE token=?',(token,)).fetchone()
            if not r:raise ValueError('预测预览不存在，请重新上传')
            rows=json.loads(r['payload'])['old_rows'];editor=r['editor'];created=r['created_at']
    notes=['SHABO1.FORECAST替换前8个预测字段备份。','操作人员：'+editor,'记录时间（UTC+8）：'+created,'数值以文本保存以保护精度；上传时可识别。','备份可能含原表NULL或重复周；重新上传前须补齐/整理。']
    return xlsx_bytes(FORECAST_COLUMNS,[[r.get(c) for c in FORECAST_COLUMNS] for r in rows],notes)

# Critical operating-report uploads: read saved formula results, patch only named local KPIs.
CRITICAL_PROFILES={
'dc':[
 ('quality','dc_diff','Adaptations','L','Gross Inv Diff %'),
 ('quality','dc_damage','Adaptations','P','Gross Internal Damages (EUR/m3)'),
 ('performance','dc_eff','Hours','V','Full Pallet Efficiency (m3/h)')],
'cdc':[
 ('quality','cdc_diff','Adaptations','P','Gross Inv Diff %'),
 ('quality','cdc_damage','Adaptations','S','Gross Internal Damages (EUR/m3)'),
 ('performance','goods_in','Hours','Z','Goods in Productivity'),
 ('performance','pick_truck','Hours','AA','Picking Truck Productivity'),
 ('performance','pick_parcel','Hours','AB','Picking Parcel Productivity'),
 ('performance','pack_parcel','Hours','AD','Packing Parcel Productivity')]
}
CRITICAL_LABELS={f[1]:f[2] for f in FIELDS}

def critical_header(value):
    return re.sub(r'\s+','',str(value or '').strip().casefold().replace('³','3'))

def critical_week_rows(cells,start_year,start_week,sheet):
    expected_year=int(start_year);expected_week=int(start_week)
    date.fromisocalendar(expected_year,expected_week,1)
    mapping={};started=False
    for rownumber in sorted(k for k in cells if k>=3):
        value=cells[rownumber][0].value
        if value is None or value=='':continue
        marker=re.sub(r'\s+','',str(value).upper())
        if marker in ('WK-YTD','WKYTD','YTD','TOTAL','MIPMONTHLYREPORTING'):break
        try:
            number=float(value)
            if not math.isfinite(number) or number!=int(number):raise ValueError()
            week=int(number)
        except (ValueError,TypeError):raise ValueError(sheet+'!A'+str(rownumber)+'不是有效周数；不能猜测对应年份')
        if week!=expected_week:raise ValueError(sheet+'!A'+str(rownumber)+'周数为'+str(week)+'，根据起始设置及顺序应为'+str(expected_week)+'；请检查报表或起始年份/周')
        day=date.fromisocalendar(expected_year,week,1);mapping[rownumber]=week_of(day);started=True
        last_week=date(expected_year,12,28).isocalendar()[1]
        if week==last_week:expected_year+=1;expected_week=1
        else:expected_week=week+1
    if not started:raise ValueError(sheet+'没有从第3行开始的周数据')
    return mapping

def critical_cell_number(value,key):
    if isinstance(value,bool):raise ValueError('不接受TRUE/FALSE作为指标数值')
    text=str(value).strip();explicit_percent=text.endswith('%')
    if explicit_percent:text=text[:-1].strip()
    try:v=Decimal(text)
    except Exception as e:raise ValueError('源值不是有效数值') from e
    if not v.is_finite() or v<0:raise ValueError('源值必须为非负有限数值')
    if key in ('dc_diff','cdc_diff'):
        if not explicit_percent:v*=100
        if v>100:raise ValueError('库存差异百分数超过100%，请检查源值单位')
    elif explicit_percent:raise ValueError('此指标不能使用百分比值')
    result=float(v)
    if not math.isfinite(result):raise ValueError('数值超出允许范围')
    return result

def read_critical_report(part,content,start_year=2026,start_week=36):
    from io import BytesIO
    from zipfile import ZipFile,BadZipFile
    from openpyxl.utils import column_index_from_string
    op=ensure_excel()
    if part not in CRITICAL_PROFILES:raise ValueError('关键业务数据类型须为DC或CDC')
    start_year=int(start_year);start_week=int(start_week)
    if not 1900<=start_year<=9998 or not 1<=start_week<=53:raise ValueError('起始年份/周设置无效')
    date.fromisocalendar(start_year,start_week,1)
    if not content or len(content)>MAX_XLSX_BYTES:raise ValueError('仅支持5MB以内的.xlsx周运营报表')
    external=False
    try:
        with ZipFile(BytesIO(content)) as z:
            items=z.infolist()
            if len(items)>1000 or sum(i.file_size for i in items)>60*1024*1024:raise ValueError('报表内容过大')
            if any('vbaproject' in i.filename.lower() for i in items):raise ValueError('请上传无宏的.xlsx报表')
            external=any('externallinks/' in i.filename.lower() for i in items)
            if 'xl/workbook.xml' not in z.namelist():raise ValueError('不是有效.xlsx报表')
    except BadZipFile as e:raise ValueError('不是有效.xlsx文件，不能仅修改后缀') from e
    raw=None;cache=None
    try:
        raw=op.load_workbook(BytesIO(content),read_only=True,data_only=False,keep_links=False)
        cache=op.load_workbook(BytesIO(content),read_only=True,data_only=True,keep_links=False)
    except Exception as e:
        if raw is not None:raw.close()
        raise ValueError('无法读取周运营报表，请在Excel中打开、重新计算并保存后上传') from e
    try:
        profile=CRITICAL_PROFILES[part];sheets={p[2] for p in profile};rawrows={};cachedrows={};weeks={}
        for sheet in sorted(sheets):
            if sheet not in raw.sheetnames or sheet not in cache.sheetnames:raise ValueError('报表缺少工作表：'+sheet)
            maxcol=max(column_index_from_string(p[3]) for p in profile if p[2]==sheet)
            if raw[sheet].max_row>2000:raise ValueError(sheet+'超过2000行，请使用原年度周运营报表')
            rawrows[sheet]={i:tuple(row) for i,row in enumerate(raw[sheet].iter_rows(min_row=1,max_col=maxcol),1)}
            cachedrows[sheet]={i:tuple(row) for i,row in enumerate(cache[sheet].iter_rows(min_row=1,max_col=maxcol),1)}
            if 2 not in rawrows[sheet]:raise ValueError(sheet+'缺少第2行指标表头')
            for section,key,_,letter,label in [p for p in profile if p[2]==sheet]:
                header=rawrows[sheet][2][column_index_from_string(letter)-1].value
                if critical_header(header)!=critical_header(label):raise ValueError(sheet+'!'+letter+'2 表头为“'+str(header)+'”，本模块应为“'+label+'”；请确认上传了正确DC/CDC报表')
            weeks[sheet]=critical_week_rows(cachedrows[sheet],start_year,start_week,sheet)
        groups={};details=[];skipped=[];errors=[]
        for section,key,sheet,letter,label in profile:
            column=column_index_from_string(letter)-1
            for rownumber,week in weeks[sheet].items():
                cell=cachedrows[sheet][rownumber][column];original=rawrows[sheet][rownumber][column]
                value=cell.value;location=sheet+'!'+letter+str(rownumber)
                item={'week':week,'section':section,'key':key,'label':CRITICAL_LABELS[key],'source':location,'source_value':None if value is None else str(value)}
                if value is None or value=='':
                    skipped.append({**item,'reason':'公式无已保存缓存，请在Excel重算后保存' if original.data_type=='f' else '空值，保留原数据'});continue
                if cell.data_type=='e' or isinstance(value,str) and value.strip().startswith('#'):
                    skipped.append({**item,'reason':'Excel错误值 '+str(value)+'，保留原数据'});continue
                try:number=critical_cell_number(value,key)
                except ValueError as e:errors.append({**item,'message':str(e)});continue
                item['value']=number;details.append(item)
                group=groups.setdefault((week,section),{'week':week,'section':section,'patch':{},'sources':[]})
                if key in group['patch']:raise ValueError('报表对同一周同一指标存在重复来源：'+key)
                group['patch'][key]=number;group['sources'].append(item)
        identified=sorted({w for mapping in weeks.values() for w in mapping.values()})
        warnings=[]
        if external:warnings.append('工作簿含外部链接；仅读取已保存的数值缓存，不访问外部文件，也不执行公式。')
        if set(weeks['Adaptations'].values())!=set(weeks['Hours'].values()):warnings.append('Adaptations与Hours的周数范围不同，分别按A列映射，不按行号互相套用。')
        if part=='cdc':warnings.append('附件Hours!AD2为Packing Parcel Productivity：AD更新Packing Parcel；AB更新Picking Parcel，两个指标不互相覆盖。')
        return {'groups':sorted(groups.values(),key=lambda g:(g['week'],g['section'])),'details':details,'skipped':skipped,'errors':errors,'weeks':identified,'warnings':warnings,'start_year':start_year,'start_week':start_week}
    finally:raw.close();cache.close()

def critical_merged_record(group,record):
    current=json.loads(record['data']) if record else {}
    values={f[1]:current.get(f[1]) for f in FIELDS if f[0]==group['section']}
    values.update(group['patch'])
    return values,current,record['revision'] if record else 0

def preview_critical_report(part,content,editor,start_year=2026,start_week=36):
    editor=str(editor).strip()
    if not editor or len(editor)>80:raise ValueError('请填写更新人员姓名（1–80字符）')
    parsed=read_critical_report(part,content,start_year,start_week)
    if parsed['errors'] or not parsed['groups']:
        return {'ok':False,'part':part,'metric_count':len(parsed['details']),'record_count':len(parsed['groups']),'week_count':len({g['week'] for g in parsed['groups']}),'identified_weeks':parsed['weeks'],'details':parsed['details'],'skipped':parsed['skipped'],'errors':parsed['errors'],'warnings':parsed['warnings'],'message':'存在非法数值，未写入；请修正报表后重传。' if parsed['errors'] else '没有可导入的有效数值。请在Excel重新计算并保存；空值/错误值不会覆盖原数据。'}
    jobs=[];errors=[];summary=[]
    with db() as c:
        c.execute('BEGIN IMMEDIATE');c.execute('SAVEPOINT critical_preview')
        try:
            for group in parsed['groups']:
                record=c.execute('SELECT revision,data FROM manual WHERE week=? AND section=?',(group['week'],group['section'])).fetchone()
                merged,current,revision=critical_merged_record(group,record)
                baseline={key:current.get(key) for key in group['patch']}
                job={**group,'baseline':baseline,'revision':revision};jobs.append(job)
                try:save_manual({'week':group['week'],'section':group['section'],'editor':editor,'revision':revision,'data':merged},_connection=c,_quality_parts=[part] if group['section']=='quality' else None,_performance_parts=[part] if group['section']=='performance' else None)
                except Exception as e:errors.append({'week':group['week'],'message':str(e)})
                for source in group['sources']:
                    summary.append({**source,'before':current.get(source['key']),'revision':revision,'action':'值未变化' if current.get(source['key'])==source['value'] else '新增' if current.get(source['key']) is None else '更新'})
        finally:c.execute('ROLLBACK TO critical_preview');c.execute('RELEASE critical_preview')
        if errors:return {'ok':False,'part':part,'errors':errors,'skipped':parsed['skipped'],'details':summary,'warnings':parsed['warnings'],'message':'原表单校验未通过，整批未写入。'}
        import secrets
        token=secrets.token_urlsafe(24);created=stamp();expires=(now()+timedelta(minutes=15)).isoformat(timespec='seconds')
        c.execute('DELETE FROM critical_upload_jobs WHERE expires_at<?',(created,))
        payload={'groups':jobs,'metric_count':len(summary),'week_count':len({g['week'] for g in jobs}),'skipped':parsed['skipped'],'start_year':parsed['start_year'],'start_week':parsed['start_week']}
        c.execute('INSERT INTO critical_upload_jobs VALUES(?,?,?,?,?,?)',(token,part,json.dumps(payload,ensure_ascii=False),editor,created,expires))
    return {'ok':True,'part':part,'token':token,'editor':editor,'metric_count':len(summary),'record_count':len(jobs),'week_count':payload['week_count'],'identified_weeks':parsed['weeks'],'details':summary,'skipped':parsed['skipped'],'errors':[],'warnings':parsed['warnings'],'expires_at':expires,'message':'校验通过，尚未写入；确认后只更新有效来源指标，其他字段保持原值。'}

def confirm_critical_report(p):
    token=str(p.get('token',''));part=p.get('part')
    if not token or len(token)>100 or part not in CRITICAL_PROFILES:raise ValueError('关键业务数据确认信息无效')
    with db() as c:
        c.execute('BEGIN IMMEDIATE');job=c.execute('SELECT * FROM critical_upload_jobs WHERE token=? AND part=?',(token,part)).fetchone()
        if not job:raise Conflict('该预览已使用或失效，请重新上传校验')
        if datetime.fromisoformat(job['expires_at'])<now():raise Conflict('预览已超过15分钟，请重新上传校验')
        payload=json.loads(job['payload']);groups=payload['groups']
        for group in groups:
            record=c.execute('SELECT revision,data FROM manual WHERE week=? AND section=?',(group['week'],group['section'])).fetchone()
            merged,current,revision=critical_merged_record(group,record)
            for key,oldvalue in group['baseline'].items():
                if current.get(key)!=oldvalue:raise Conflict(group['week']+' '+CRITICAL_LABELS[key]+'在预览后被他人修改，整批未写入；请重新上传校验')
            save_manual({'week':group['week'],'section':group['section'],'editor':job['editor'],'revision':revision,'data':merged},_connection=c,_quality_parts=[part] if group['section']=='quality' else None,_performance_parts=[part] if group['section']=='performance' else None)
        c.execute('INSERT INTO critical_upload_history(part,editor,updated_at,week_count,record_count,metric_count,skipped_count,source_json) VALUES(?,?,?,?,?,?,?,?)',(part,job['editor'],stamp(),payload['week_count'],len(groups),payload['metric_count'],len(payload['skipped']),json.dumps(payload,ensure_ascii=False)))
        c.execute('DELETE FROM critical_upload_jobs WHERE token=?',(token,))
    return {'ok':True,'part':part,'week_count':payload['week_count'],'record_count':len(groups),'metric_count':payload['metric_count'],'skipped_count':len(payload['skipped']),'message':'已按有效来源指标更新对应周的质量安全和操作绩效，其他指标与Safety数据保持原值'}

def critical_history():
    with db() as c:
        total=c.execute('SELECT COUNT(*) FROM critical_upload_history').fetchone()[0]
        rows=[dict(r) for r in c.execute('SELECT id,part,editor,updated_at,week_count,record_count,metric_count,skipped_count FROM critical_upload_history ORDER BY id DESC LIMIT 50')]
    return {'total':total,'rows':rows}

CRITICAL_REPORT_DEFAULT = '\\\\DSCN012-FS0001.ikea.com\\Common_E\\DSAP DC CDC Tianjin\\20. Weekly Operation Meeting\\FY27'

# Read-only file-share access uses the identity of the Python process, never browser credentials.
CRITICAL_REPORT_FILENAMES={'dc':'DCTJ Weekly Operation Report FY27.xlsx','cdc':'CDCTJ Weekly Operation Report FY27.xlsx'}

def critical_connection_info():
    return {'directory':os.environ.get('CRITICAL_REPORT_DIR',CRITICAL_REPORT_DEFAULT).strip(),'files':CRITICAL_REPORT_FILENAMES,'reader':'运行Python脚本的电脑/服务器','mode':'只读共享文件；全部有效指标通过同一SQLite事务更新'}

def find_critical_shared_files():
    directory=critical_connection_info()['directory']
    if not directory:raise ValueError('共享目录未配置，尚未更新任何数据')
    if os.name!='nt' and directory.startswith(chr(92)*2):raise ValueError('当前为Linux/Docker环境，不能直接读取Windows UNC目录；请先挂载共享文件夹，并设置CRITICAL_REPORT_DIR为本机挂载路径。尚未更新任何数据。')
    base=Path(directory).expanduser()
    try:
        if not base.is_dir():raise ValueError('共享目录不存在或无法访问：'+directory+'。请确认运行Python进程的账号具有该目录读取权限；尚未更新任何数据。')
        entries=list(base.iterdir())
        found={}
        for part,filename in CRITICAL_REPORT_FILENAMES.items():
            matches=[p for p in entries if p.name.casefold()==filename.casefold() and p.is_file() and not p.is_symlink()]
            if len(matches)>1:raise ValueError('发现多个同名报表，不能自动选择：'+filename)
            if matches:found[part]=matches[0]
        # Direct-child matches take priority; missing files are searched up to three subdirectory levels.
        missing=set(CRITICAL_REPORT_FILENAMES)-set(found)
        if missing:
            candidates={part:[] for part in missing};visited=0;examined=0
            for folder,dirs,files_here in os.walk(base,followlinks=False):
                visited+=1
                if visited>200:raise ValueError('共享目录检索超过200个文件夹，请将两个指定报表放在FY27目录或配置更精确的CRITICAL_REPORT_DIR')
                relative=Path(folder).relative_to(base)
                dirs[:]=[d for d in dirs if not d.startswith('~$') and not (Path(folder)/d).is_symlink()]
                if len(relative.parts)>=3:dirs[:]=[]
                for name in files_here:
                    examined+=1
                    if examined>10000:raise ValueError('目录文件过多，请将报表放在FY27目录或配置更精确的共享目录')
                    if name.startswith('~$'):continue
                    for part in missing:
                        if name.casefold()==CRITICAL_REPORT_FILENAMES[part].casefold():
                            p=Path(folder)/name
                            if not p.is_symlink():candidates[part].append(p)
            for part,paths in candidates.items():
                if not paths:raise ValueError('未找到指定报表：'+CRITICAL_REPORT_FILENAMES[part]+'；DC和CDC均未更新')
                if len(paths)>1:raise ValueError('子目录存在多个同名报表，无法判断应读取哪份：'+CRITICAL_REPORT_FILENAMES[part]+'；请将正式文件放在FY27目录，均未更新')
                found[part]=paths[0]
        return base,found
    except PermissionError as e:raise ValueError('共享目录访问被拒绝；请授予运行Python进程的账号读取权限。尚未更新任何数据。') from e
    except OSError as e:raise ValueError('共享目录读取失败：'+str(e)[:400]+'；请检查网络、VPN和文件读取权限，尚未更新任何数据。') from e

def read_stable_critical_file(part,path):
    import hashlib
    try:
        before=path.stat()
        if not path.is_file() or before.st_size<=0 or before.st_size>MAX_XLSX_BYTES:raise ValueError('共享报表为空或超过5MB：'+path.name+'；两类数据均未更新')
        with path.open('rb') as stream:
            opened=os.fstat(stream.fileno());content=stream.read(MAX_XLSX_BYTES+1);finished=os.fstat(stream.fileno())
        after=path.stat()
        def signature(info):return (info.st_size,info.st_mtime_ns,getattr(info,'st_ino',0))
        if len(content)!=before.st_size or signature(before)!=signature(opened) or signature(opened)!=signature(finished) or signature(finished)!=signature(after):raise ValueError('读取时共享报表正在被保存或替换：'+path.name+'；请稍后重试，两类数据均未更新')
        source={'part':part,'name':path.name,'path':str(path),'size':len(content),'modified_at':datetime.fromtimestamp(after.st_mtime,TZ).isoformat(timespec='seconds'),'sha256':hashlib.sha256(content).hexdigest()}
        return content,source
    except PermissionError as e:raise ValueError('无法读取共享报表：'+path.name+'；请检查读取权限或文件独占锁。两类数据均未更新。') from e
    except OSError as e:raise ValueError('共享报表读取失败：'+path.name+'；'+str(e)[:300]+'。两类数据均未更新。') from e

def verify_critical_shared_files(paths,sources):
    for part in ('dc','cdc'):
        _,latest=read_stable_critical_file(part,paths[part])
        if latest['sha256']!=sources[part]['sha256'] or latest['size']!=sources[part]['size'] or latest['modified_at']!=sources[part]['modified_at']:raise ValueError('校验过程中共享报表已被他人修改：'+paths[part].name+'；请重新通过连接更新，DC和CDC均未写入')

def confirm_shared_critical_jobs(tokens,sources,directory,_auto_run=None):
    results={}
    with db() as c:
        c.execute('BEGIN IMMEDIATE');items=[]
        if _auto_run:
            run=c.execute('SELECT status,attempt_token FROM critical_auto_runs WHERE task_week=?',(_auto_run['task_week'],)).fetchone()
            if not run or run['status']!='running' or run['attempt_token']!=_auto_run['attempt_token']:raise Conflict('自动任务已失效，禁止旧任务写入')
            if now().date()!=datetime.fromisoformat(_auto_run['target_at']).date() or now()<datetime.fromisoformat(_auto_run['target_at']):raise Conflict('周一自动更新窗口已结束，未写入；可使用人工连接更新')
        for part in ('dc','cdc'):
            job=c.execute('SELECT * FROM critical_upload_jobs WHERE token=? AND part=?',(tokens[part],part)).fetchone()
            if not job or datetime.fromisoformat(job['expires_at'])<now():raise Conflict('连接读取预览失效，DC和CDC均未更新，请重试')
            payload=json.loads(job['payload']);items.append((part,job,payload))
        # DC + CDC are in one transaction: failure in either part rolls back both.
        for part,job,payload in items:
            for group in payload['groups']:
                record=c.execute('SELECT revision,data FROM manual WHERE week=? AND section=?',(group['week'],group['section'])).fetchone()
                merged,current,revision=critical_merged_record(group,record)
                for key,oldvalue in group['baseline'].items():
                    if current.get(key)!=oldvalue:raise Conflict(group['week']+' '+CRITICAL_LABELS[key]+'在连接校验期间被他人修改；两类数据均未写入，请重新操作')
                save_manual({'week':group['week'],'section':group['section'],'editor':job['editor'],'revision':revision,'data':merged},_connection=c,_quality_parts=[part] if group['section']=='quality' else None,_performance_parts=[part] if group['section']=='performance' else None)
            payload['source_mode']='scheduled_shared_connection' if _auto_run else 'shared_connection';payload['source_directory']=str(directory);payload['source_file']=sources[part]
            c.execute('INSERT INTO critical_upload_history(part,editor,updated_at,week_count,record_count,metric_count,skipped_count,source_json) VALUES(?,?,?,?,?,?,?,?)',(part,job['editor'],stamp(),payload['week_count'],len(payload['groups']),payload['metric_count'],len(payload['skipped']),json.dumps(payload,ensure_ascii=False)))
            c.execute('DELETE FROM critical_upload_jobs WHERE token=?',(tokens[part],))
            results[part]={'week_count':payload['week_count'],'record_count':len(payload['groups']),'metric_count':payload['metric_count'],'skipped_count':len(payload['skipped'])}
        if _auto_run:
            result={'results':results,'sources':sources,'directory':str(directory),'editor':CRITICAL_AUTO_EDITOR}
            completed=c.execute("UPDATE critical_auto_runs SET status='success',finished_at=?,last_error='',result_json=?,next_retry_at=NULL,lease_until=NULL WHERE task_week=? AND attempt_token=?",(stamp(),json.dumps(result,ensure_ascii=False),_auto_run['task_week'],_auto_run['attempt_token']))
            if completed.rowcount!=1:raise Conflict('自动成功标记未完成，整批未写入')
    return results

def update_critical_from_connection(p,_auto_run=None):
    editor=str(p.get('editor','')).strip()
    if not editor or len(editor)>80:raise ValueError('请填写连接更新人员姓名（1–80字符）')
    year=int(p.get('start_year',2026));week=int(p.get('start_week',36))
    base,paths=find_critical_shared_files();sources={};contents={};tokens={};previews={}
    try:
        # Read both workbooks before validating/writing; files are never modified by the tool.
        for part in ('dc','cdc'):contents[part],sources[part]=read_stable_critical_file(part,paths[part])
        for part in ('dc','cdc'):
            previews[part]=preview_critical_report(part,contents[part],editor,year,week)
            if previews[part].get('token'):tokens[part]=previews[part]['token']
        sanitized={part:{key:value for key,value in r.items() if key!='token'} for part,r in previews.items()}
        if not all(previews[part].get('ok') for part in ('dc','cdc')):
            return {'ok':False,'source_directory':str(base),'sources':sources,'previews':sanitized,'message':'共享文件已读取，但至少一份报表校验未通过；DC和CDC均未更新。请检查错误/公式缓存后再试。'}
        verify_critical_shared_files(paths,sources)
        results=confirm_shared_critical_jobs(tokens,sources,base,_auto_run=_auto_run)
        return {'ok':True,'editor':editor,'updated_at':stamp(),'source_directory':str(base),'sources':sources,'results':results,'previews':sanitized,'message':'已通过连接读取两份报表并更新全部有效指标；保留其他指标与Safety数据'}
    finally:
        # Remove only temporary previews generated by this request, not other users' uploads.
        if tokens:
            try:
                with db() as c:
                    for token in tokens.values():c.execute('DELETE FROM critical_upload_jobs WHERE token=?',(token,))
            except Exception:pass


def save_quality_part(p):
    part=p.get('part');week=week_parse(p.get('week',''));editor=str(p.get('editor','')).strip()
    if part not in QUALITY_PARTS:raise ValueError('质量安全分组无效')
    if not editor or len(editor)>80:raise ValueError('请填写本组更新人员姓名（1–80字符）')
    data=p.get('data');keys=QUALITY_PARTS[part]
    if not isinstance(data,dict) or set(data)!=set(keys):raise ValueError('请只提交本组完整字段')
    expected=p.get('revision')
    if isinstance(expected,bool) or not isinstance(expected,int) or expected<0:raise ValueError('本组版本号无效')
    with db() as c:
        c.execute('BEGIN IMMEDIATE')
        meta=c.execute('SELECT revision FROM quality_part_meta WHERE week=? AND part=?',(week,part)).fetchone();revision=meta['revision'] if meta else 0
        if expected!=revision:raise Conflict('其他用户已修改该周'+QUALITY_PART_LABELS[part]+'，请重新加载本组后保存；其他组未受影响')
        record=c.execute("SELECT revision,data FROM manual WHERE week=? AND section='quality'",(week,)).fetchone();current=json.loads(record['data']) if record else {}
        baseline=p.get('baseline')
        if baseline is not None:
            if not isinstance(baseline,dict) or set(baseline)!=set(keys):raise ValueError('本组原值校验信息无效')
            if any(current.get(k)!=baseline[k] for k in keys):raise Conflict('该周'+QUALITY_PART_LABELS[part]+'原值已改变，请重新加载本组；未覆盖任何数据')
        merged={f[1]:current.get(f[1]) for f in FIELDS if f[0]=='quality'};merged.update(data)
        saved=save_manual({'week':week,'section':'quality','editor':editor,'revision':record['revision'] if record else 0,'data':merged},_connection=c,_quality_parts=[part])
        result=c.execute('SELECT revision FROM quality_part_meta WHERE week=? AND part=?',(week,part)).fetchone()
    return {'ok':True,'part':part,'revision':result['revision'],'quality_revision':saved['revision']}


CRITICAL_AUTO_EDITOR='系统自动更新（周一08:45）'
CRITICAL_AUTO_START_YEAR=2026
CRITICAL_AUTO_START_WEEK=36
CRITICAL_AUTO_LOCK=threading.Lock()

def auto_update_critical_reports(at=None):
    at=now() if at is None else at
    if at.tzinfo is None:at=at.replace(tzinfo=TZ)
    else:at=at.astimezone(TZ)
    if at.weekday()!=0 or (at.hour,at.minute)<(8,45):return False
    if not CRITICAL_AUTO_LOCK.acquire(blocking=False):return False
    task_week=week_of(at.date());target=at.replace(hour=8,minute=45,second=0,microsecond=0);token=None
    try:
        import secrets
        with db() as c:
            c.execute('BEGIN IMMEDIATE');row=c.execute('SELECT * FROM critical_auto_runs WHERE task_week=?',(task_week,)).fetchone()
            if row and row['status']=='success':return False
            if row and row['status']=='running' and row['lease_until'] and datetime.fromisoformat(row['lease_until'])>at:return False
            if row and row['status']=='failed' and row['next_retry_at'] and datetime.fromisoformat(row['next_retry_at'])>at:return False
            token=secrets.token_urlsafe(24);attempts=row['attempts']+1 if row else 1;lease=(at+timedelta(minutes=30)).isoformat(timespec='seconds')
            c.execute('INSERT OR REPLACE INTO critical_auto_runs VALUES(?,?,?,?,?,?,?,?,?,?,?)',(task_week,target.isoformat(timespec='seconds'),at.isoformat(timespec='seconds'),None,'running',attempts,'','{}',None,token,lease))
        context={'task_week':task_week,'target_at':target.isoformat(timespec='seconds'),'attempt_token':token}
        result=update_critical_from_connection({'editor':CRITICAL_AUTO_EDITOR,'start_year':CRITICAL_AUTO_START_YEAR,'start_week':CRITICAL_AUTO_START_WEEK},_auto_run=context)
        if not result.get('ok'):
            details='；'.join(part.upper()+': '+str(preview.get('message','校验失败')) for part,preview in result.get('previews',{}).items() if not preview.get('ok'))
            raise ValueError(result.get('message','自动共享报表校验未通过，两份报表均未更新')+('；'+details if details else ''))
        print('周一08:45关键业务数据自动更新完成：',task_week,'；DC/CDC共同事务提交，已记录来源及审计。')
        return True
    except Exception as e:
        message=str(e)[:1000]
        try:
            with db() as c:
                c.execute('BEGIN IMMEDIATE');row=c.execute('SELECT status,attempt_token FROM critical_auto_runs WHERE task_week=?',(task_week,)).fetchone()
                # If the source updates and success marker committed, a later error must never cause replay.
                if row and row['status']=='success' and row['attempt_token']==token:return True
                if row and row['status']=='running' and row['attempt_token']==token:
                    finished=now();retry=(finished+timedelta(minutes=5)).isoformat(timespec='seconds')
                    c.execute("UPDATE critical_auto_runs SET status='failed',finished_at=?,last_error=?,next_retry_at=?,lease_until=NULL WHERE task_week=? AND attempt_token=?",(finished.isoformat(timespec='seconds'),message,retry,task_week,token))
        except Exception as log_error:print('自动更新记录写入失败：',str(log_error)[:300])
        print('关键业务数据自动更新未完成，周一当天约5分钟后重试：',message)
        return False
    finally:CRITICAL_AUTO_LOCK.release()

def critical_auto_safe():
    try:return auto_update_critical_reports()
    except Exception as e:
        print('关键业务数据自动任务异常：',str(e)[:500]);return False

def critical_auto_status():
    t=now();monday=t.date()-timedelta(days=t.weekday());target=datetime.combine(monday,datetime.min.time(),tzinfo=TZ).replace(hour=8,minute=45)
    current_week=week_of(t.date())
    with db() as c:
        current=c.execute('SELECT * FROM critical_auto_runs WHERE task_week=?',(current_week,)).fetchone()
        total=c.execute('SELECT COUNT(*) FROM critical_auto_runs').fetchone()[0]
        rows=[dict(r) for r in c.execute('SELECT task_week,target_at,started_at,finished_at,status,attempts,last_error,result_json,next_retry_at,lease_until FROM critical_auto_runs ORDER BY task_week DESC LIMIT 20')]
    for r in rows:
        r['result']=json.loads(r.pop('result_json'))
    current_status=current['status'] if current else 'not_started'
    next_target=target
    if current_status=='success' or t>target and t.weekday()!=0:next_target=target+timedelta(days=7)
    return {'schedule':'北京时间每周一08:45','current_week':current_week,'current_status':current_status,'retry_after_at':current['next_retry_at'] if current else None,'protection_until':current['lease_until'] if current else None,'next_target_at':next_target.isoformat(timespec='seconds'),'editor':CRITICAL_AUTO_EDITOR,'directory':critical_connection_info()['directory'],'start_year':CRITICAL_AUTO_START_YEAR,'start_week':CRITICAL_AUTO_START_WEEK,'total':total,'rows':rows}

def save_performance_part(p):
    part=p.get('part');week=week_parse(p.get('week',''));editor=str(p.get('editor','')).strip()
    if part not in PERFORMANCE_PARTS:raise ValueError('效率分组无效')
    if not editor or len(editor)>80:raise ValueError('请填写本组更新人员姓名（1–80字符）')
    data=p.get('data');keys=PERFORMANCE_PARTS[part]
    if not isinstance(data,dict) or set(data)!=set(keys):raise ValueError('请只提交本组完整字段')
    expected=p.get('revision')
    if isinstance(expected,bool) or not isinstance(expected,int) or expected<0:raise ValueError('本组版本号无效')
    with db() as c:
        c.execute('BEGIN IMMEDIATE')
        meta=c.execute('SELECT revision FROM performance_part_meta WHERE week=? AND part=?',(week,part)).fetchone();revision=meta['revision'] if meta else 0
        if expected!=revision:raise Conflict('其他用户已修改该周'+PERFORMANCE_PART_LABELS[part]+'，请重新加载本组后保存；其他组未受影响')
        record=c.execute("SELECT revision,data FROM manual WHERE week=? AND section='performance'",(week,)).fetchone();current=json.loads(record['data']) if record else {}
        baseline=p.get('baseline')
        if baseline is not None:
            if not isinstance(baseline,dict) or set(baseline)!=set(keys):raise ValueError('本组原值校验信息无效')
            if any(current.get(k)!=baseline[k] for k in keys):raise Conflict('该周'+PERFORMANCE_PART_LABELS[part]+'原值已改变，请重新加载本组；未覆盖任何数据')
        merged={f[1]:current.get(f[1]) for f in FIELDS if f[0]=='performance'};merged.update(data)
        saved=save_manual({'week':week,'section':'performance','editor':editor,'revision':record['revision'] if record else 0,'data':merged},_connection=c,_performance_parts=[part])
        result=c.execute('SELECT revision FROM performance_part_meta WHERE week=? AND part=?',(week,part)).fetchone()
    return {'ok':True,'part':part,'revision':result['revision'],'performance_revision':saved['revision']}

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):pass
    def reply(self,obj,code=200,html=False):
        b=obj.encode('utf-8') if html else json.dumps(obj,ensure_ascii=False,allow_nan=False).encode('utf-8')
        self.send_response(code);self.send_header('Content-Type','text/html; charset=utf-8' if html else 'application/json; charset=utf-8')
        self.send_header('Content-Length',str(len(b)));self.send_header('Cache-Control','no-store')
        self.send_header('X-Content-Type-Options','nosniff');self.send_header('X-Frame-Options','DENY');self.end_headers();self.wfile.write(b)
    def reply_xlsx(self,content,filename='dashboard.xlsx'):
        self.send_response(200);self.send_header('Content-Type',XLSX_MIME)
        self.send_header('Content-Disposition','attachment; filename="'+filename+'"')
        self.send_header('Content-Length',str(len(content)));self.send_header('Cache-Control','no-store')
        self.send_header('X-Content-Type-Options','nosniff');self.end_headers();self.wfile.write(content)
    def do_GET(self):
        path=urlsplit(self.path).path
        if path in ('/','/dashboard','/dashboard/'):return self.reply(HTML,html=True)
        if path in ('/maintenance','/maintenance/'):return self.reply(HTML_MAINTENANCE,html=True)
        if path=='/api/state':return self.reply(state())
        if path=='/api/refresh/status':return self.reply({'status':refresh_status_snapshot(),'server_time':stamp()})
        if path=='/api/critical/auto/status':
            try:return self.reply(critical_auto_status())
            except Exception as e:return self.reply({'error':'自动更新状态查询失败：'+str(e)[:300]},500)
        if path=='/api/safety/reset-history':
            try:return self.reply(safety_reset_history())
            except Exception as e:return self.reply({'error':'安全归零记录查询失败：'+str(e)[:300]},500)
        if path=='/api/critical/connection/info':return self.reply(critical_connection_info())
        if path=='/api/critical/history':
            try:return self.reply(critical_history())
            except Exception as e:return self.reply({'error':'关键业务记录查询失败：'+str(e)[:300]},500)
        if path in ('/api/forecast/template','/api/forecast/history','/api/forecast/backup'):
            try:
                p=parse_qs(urlsplit(self.path).query)
                if path=='/api/forecast/history':return self.reply(forecast_history())
                if path=='/api/forecast/template':return self.reply_xlsx(forecast_template(p.get('prefill',['0'])[0]=='1'),'Forecast.xlsx')
                return self.reply_xlsx(forecast_backup(p.get('token',[''])[0],p.get('id',[None])[0]),'Forecast_backup.xlsx')
            except (ValueError,TypeError,KeyError) as e:return self.reply({'error':forecast_error(e)},400)
            except Exception as e:return self.reply({'error':'预测功能失败：'+forecast_error(e)},500)
        if path=='/api/xlsx/template':
            try:
                p=parse_qs(urlsplit(self.path).query);kind=p.get('kind',[''])[0]
                return self.reply_xlsx(excel_template(kind,p.get('prefill',['0'])[0]=='1',p.get('business_from',[''])[0],p.get('business_to',[''])[0]),'template_'+kind+'.xlsx')
            except (ValueError,TypeError,KeyError) as e:return self.reply({'error':str(e)},400)
            except Exception:
                traceback.print_exc();return self.reply({'error':'模板生成失败，请查看终端日志'},500)
        if path=='/api/audit':
            try:return self.reply(audit_page(parse_qs(urlsplit(self.path).query)))
            except (ValueError,TypeError,KeyError) as e:return self.reply({'error':str(e)},400)
            except Exception:
                traceback.print_exc();return self.reply({'error':'审计查询失败，请检查服务端日志'},500)
        self.reply({'error':'Not found'},404)
    def do_POST(self):
        origin=self.headers.get('Origin')
        if origin and urlsplit(origin).netloc!=self.headers.get('Host'):return self.reply({'error':'禁止跨站请求'},403)
        if self.headers.get('X-Requested-With')!='dashboard':return self.reply({'error':'请求校验失败'},403)
        try:
            size=int(self.headers.get('Content-Length','0'))
            path=urlsplit(self.path).path
            limit=MAX_XLSX_BYTES if path.startswith('/api/xlsx/') or path in ('/api/forecast/preview','/api/critical/preview') else 65536
            if size<0 or size>limit:raise ValueError('请求大小超限，Excel文件或导出数据最多5MB')
            content=self.rfile.read(size)
            if path=='/api/critical/preview':
                settings=parse_qs(urlsplit(self.path).query)
                return self.reply(preview_critical_report(settings.get('part',[''])[0],content,settings.get('editor',[''])[0],int(settings.get('start_year',['2026'])[0]),int(settings.get('start_week',['36'])[0])))
            if path=='/api/forecast/preview':
                return self.reply(preview_forecast(content,parse_qs(urlsplit(self.path).query).get('editor',[''])[0]))
            if path=='/api/xlsx/import/preview':
                return self.reply(preview_import(parse_qs(urlsplit(self.path).query).get('kind',[''])[0],content))
            p=json.loads(content or b'{}')
            if path=='/api/critical/connection/update':return self.reply(update_critical_from_connection(p))
            if path=='/api/critical/confirm':return self.reply(confirm_critical_report(p))
            if path=='/api/forecast/confirm':return self.reply(confirm_forecast(p))
            if path=='/api/xlsx/export':return self.reply_xlsx(export_xlsx(p),'dashboard_table.xlsx')
            if path=='/api/xlsx/import/confirm':return self.reply(confirm_import(p))
            if path=='/api/refresh':
                status=refresh_status_snapshot();running=bool(status.get('busy') or status.get('pending'));baseline=status.get('refresh_id',0)
                if not running:threading.Thread(target=refresh,daemon=True).start()
                return self.reply({'ok':True,'already_running':running,'baseline_refresh_id':baseline})
            if path=='/api/performance/part':return self.reply(save_performance_part(p))
            if path=='/api/quality/part':return self.reply(save_quality_part(p))
            if path=='/api/manual':return self.reply(save_manual(p))
            if path=='/api/attendance':return self.reply(save_attendance(p))
            if path=='/api/snapshot':return self.reply(save_snapshot(p))
            self.reply({'error':'Not found'},404)
        except Conflict as e:self.reply({'error':str(e)},409)
        except (ValueError,TypeError,KeyError) as e:self.reply({'error':str(e)},400)
        except Exception:self.reply({'error':'内部错误，请查看终端日志'},500);traceback.print_exc()















def shutdown_sql_runtime():
    global _SQL_EXECUTOR
    executor=_SQL_EXECUTOR;_SQL_EXECUTOR=None
    if executor is not None:
        try:executor.shutdown(wait=False,cancel_futures=True)
        except Exception:pass
    for entry in list(_SQL_POOLS.values()):
        pool=entry.get('pool')
        if pool is not None:
            try:pool.close(force=True)
            except Exception:pass
    _SQL_POOLS.clear()



HTML='<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>DC / CDC 运作看板</title><script src="https://cdn.tailwindcss.com"></script><script src="https://g.alicdn.com/code/lib/echarts/5.4.3/echarts.min.js"></script><style>\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-400.latin.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-700.latin.woff2") format("woff2");font-weight:700}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Regular.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Bold.woff2") format("woff2");font-weight:700}\nbody{font-family:"Noto IKEA","Noto IKEA Chinese",sans-serif;background:#f1f5f9;color:#0f172a;margin:0} .card{background:white;border:1px solid #e2e8f0;border-radius:18px;padding:24px;margin-bottom:24px;box-shadow:0 4px 15px #0f172a05} h2{font-size:21px!important;font-weight:700!important;margin-bottom:12px!important}input,select,textarea{border:1px solid #cbd5e1;border-radius:8px;padding:8px;background:white;color:#0f172a}button{cursor:pointer;border-radius:8px;padding:9px 16px;background:#0058a3;color:white}button:disabled{opacity:.5}table{width:100%;border-collapse:collapse;font-size:13px}th,td{text-align:left;padding:11px;border-bottom:1px solid #e2e8f0;white-space:nowrap}th{background:#f8fafc;color:#475569}.scroll{overflow:auto;max-height:430px}.muted{color:#64748b;font-size:13px}.badge{display:inline-block;border-radius:6px;background:#e0f2fe;color:#075985;padding:3px 7px;font-size:12px}.good{color:#15803d}.bad{color:#dc2626}.kpi{background:#f8fafc;border-radius:12px;padding:18px}.kpi strong{display:block;font-size:25px;color:#0058a3}.chart{height:290px;width:100%}a{color:#0058a3}label{display:block;font-size:13px;color:#475569;margin-bottom:6px}#toast{position:fixed;bottom:24px;right:24px;max-width:500px;background:#0f172a;color:white;padding:16px;border-radius:12px;z-index:30;display:none}details{margin:14px 0}summary{cursor:pointer;color:#0058a3;font-weight:bold}\nhtml{scroll-behavior:smooth}section{scroll-margin-top:85px}.directory{position:sticky;top:0;z-index:20;background:#fff;border:1px solid #dbeafe;border-radius:14px;padding:12px;box-shadow:0 6px 15px #0f172a09}.range-controls{display:flex;flex-wrap:wrap;gap:12px;align-items:end;background:#f8fafc;border-radius:12px;padding:14px;margin:12px 0 20px}.back-top{position:fixed;right:16px;bottom:20px;z-index:22}.section-hidden{display:none}.form-panel{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:18px;margin-top:15px}.form-panel input{width:100%}@media(min-width:1600px){.directory{position:fixed;left:18px;top:135px;width:180px;display:flex;flex-direction:column}}\n\n/* Inspired by Material Design/GOV.UK button hierarchy; colours encode action type. */\nbutton{background:#475569!important;color:#fff!important;border:1px solid transparent!important;box-shadow:0 2px 4px #0f172a12;transition:background .16s,box-shadow .16s,transform .16s;font-weight:700;font-size:13px;line-height:1.4;min-height:40px}\nbutton:hover:not(:disabled){filter:brightness(.95);box-shadow:0 5px 12px #0f172a20;transform:translateY(-1px)}button:active:not(:disabled){transform:translateY(0)}button:focus-visible{outline:3px solid #facc15;outline-offset:3px}button:disabled{opacity:.5;cursor:not-allowed;filter:grayscale(.2)}\nbutton[onclick^="save"]{background:#15803d!important;color:#fff!important}\nbutton[onclick^="reload"]{background:#e2e8f0!important;color:#334155!important;border-color:#cbd5e1!important}\nbutton[onclick^="applyRange"]{background:#0058a3!important;color:#fff!important}\nbutton[onclick^="resetRange"]{background:#fef3c7!important;color:#92400e!important;border-color:#fde68a!important}\nbutton[onclick^="only"]{background:#ede9fe!important;color:#5b21b6!important;border-color:#ddd6fe!important}\nbutton[onclick^="connect"]{background:#e0f2fe!important;color:#075985!important;border-color:#bae6fd!important}\nbutton[onclick^="refreshSQL"]{background:#ffda1a!important;color:#17365d!important;border-color:#f6c900!important}\nbutton[onclick^="showAll"]{background:#ccfbf1!important;color:#115e59!important;border-color:#99f6e4!important}\nbutton.back-top{background:#334155!important;color:white!important}\n\n.audit-group{border:1px solid #e2e8f0;border-radius:12px;padding:16px;margin:16px 0}.audit-group>summary{display:flex;align-items:center;flex-wrap:wrap;gap:8px;font-size:16px}.audit-diff{white-space:normal;min-width:260px;max-width:650px}.audit-diff table td,.audit-diff table th{white-space:pre-wrap;overflow-wrap:anywhere}.audit-diff details{margin:5px 0}.audit-diff summary{font-size:12px}.audit-group .range-controls label{font-size:12px}\nbutton[onclick^="applyAudit"]{background:#0058a3!important;color:white!important}button[onclick^="resetAudit"]{background:#fef3c7!important;color:#92400e!important}button[onclick^="allAudit"]{background:#ccfbf1!important;color:#115e59!important}button[onclick^="auditMove"]{background:#e2e8f0!important;color:#334155!important}\n\n.page-link{display:inline-flex;align-items:center;min-height:40px;padding:9px 16px;border-radius:8px;background:#fff;color:#075985;border:1px solid #bae6fd;font-weight:700;font-size:13px;box-shadow:0 2px 4px #0f172a12;transition:background .16s,transform .16s}.page-link:hover{background:#e0f2fe;transform:translateY(-1px)}.page-link:focus-visible{outline:3px solid #facc15;outline-offset:3px}.maintenance-note{background:#eff6ff;border:1px solid #bfdbfe;color:#1e3a8a;border-radius:12px;padding:16px;font-size:13px}.maintenance-panel{scroll-margin-top:85px}\n\n/* Unified action-control geometry: match the two page-switch links. */\nbutton,\na.page-link {\n  box-sizing: border-box !important;\n  display: inline-flex !important;\n  align-items: center !important;\n  justify-content: center !important;\n  vertical-align: middle !important;\n  gap: 8px !important;\n  min-height: 40px !important;\n  padding: 9px 16px !important;\n  border-width: 1px !important;\n  border-style: solid !important;\n  border-radius: 8px !important;\n  font-family: "Noto IKEA", "Noto IKEA Chinese", sans-serif !important;\n  font-size: 13px !important;\n  font-weight: 700 !important;\n  font-style: normal !important;\n  line-height: 20px !important;\n  letter-spacing: normal !important;\n  text-align: center !important;\n  text-transform: none !important;\n  text-decoration: none !important;\n  white-space: nowrap !important;\n  cursor: pointer;\n  box-shadow: 0 2px 4px #0f172a12;\n  transition: background-color .16s ease, border-color .16s ease,\n              box-shadow .16s ease, transform .16s ease, filter .16s ease;\n}\nbutton:not(:disabled):hover,\na.page-link:hover {\n  box-shadow: 0 5px 12px #0f172a20;\n  transform: translateY(-1px);\n}\nbutton:not(:disabled):active,\na.page-link:active {\n  box-shadow: 0 1px 3px #0f172a12;\n  transform: translateY(0);\n}\nbutton:focus-visible,\na.page-link:focus-visible {\n  outline: 3px solid #facc15;\n  outline-offset: 3px;\n}\nbutton:disabled {\n  cursor: not-allowed;\n  opacity: .5;\n  transform: none;\n}\n@media (prefers-reduced-motion: reduce) {\n  button,\n  a.page-link {\n    transition: none !important;\n    transform: none !important;\n  }\n}\n\n.xlsx-table-wrap{width:100%;min-width:0}.xlsx-table-actions{display:flex;justify-content:flex-end;padding:6px 2px 10px;position:sticky;left:0}.xlsx-import-box{border-top:1px solid #e2e8f0;padding-top:16px;margin-top:20px}.xlsx-import-box>summary{font-size:15px}.xlsx-import-box input[type=file]{width:auto;max-width:100%;background:white}.xlsx-import-box .scroll{max-height:320px}.xlsx-import-box .form-panel{background:#f8fafc}\nbutton[onclick^="download"]{background:#e0e7ff!important;color:#3730a3!important;border-color:#c7d2fe!important}button[onclick^="previewExcel"]{background:#0058a3!important;color:#fff!important}button[onclick^="confirmExcel"]{background:#15803d!important;color:#fff!important}button[onclick^="cancelExcel"]{background:#e2e8f0!important;color:#334155!important}\n\n#placementDisplay td:nth-child(3){white-space:pre-wrap;overflow-wrap:anywhere;min-width:260px;max-width:840px}\n\n/* Each table has a dedicated viewport: headers remain visible while its rows scroll. */\n.table-scroll {\n  width: 100%;\n  max-height: 430px;\n  overflow: auto;\n  position: relative;\n  z-index: 0;\n  isolation: isolate;\n  overscroll-behavior: contain;\n}\n.table-scroll > table {\n  border-collapse: separate;\n  border-spacing: 0;\n}\n.table-scroll > table > thead > tr > th {\n  position: sticky;\n  top: 0;\n  z-index: 2;\n  background: #f8fafc;\n  box-shadow: 0 1px 0 #cbd5e1;\n  background-clip: padding-box;\n}\n/* Legacy hosts must not create a second scrolling viewport around the table. */\n.scroll {\n  overflow: visible;\n  max-height: none;\n}\n.xlsx-table-wrap > .table-scroll {\n  max-height: 374px;\n}\n/* Keep the existing combined 320px preview area for Excel errors/warnings/results. */\n.xlsx-import-box .scroll {\n  overflow: auto;\n  max-height: 320px;\n  position: relative;\n}\n.xlsx-import-box .table-scroll {\n  overflow: visible;\n  max-height: none;\n}\n/* Nested audit detail tables cannot paint over the outer audit table\'s header. */\n.audit-diff .table-scroll {\n  max-height: 300px;\n}\n\n/* Subtle visual refinement; control dimensions, layout, colours and scroll behaviour remain unchanged. */\nbody{background:linear-gradient(180deg,#f1f5f9 0%,#f8fafc 100%)}.card{border-color:#dbe5ef;box-shadow:0 6px 20px rgba(15,23,42,.035)}.range-controls{box-shadow:inset 0 0 0 1px #edf2f7}.directory{box-shadow:0 5px 16px rgba(15,23,42,.06)}.chart{border-radius:10px}.history-range-toggle{background:#ccfbf1!important;color:#115e59!important;border-color:#99f6e4!important}\n\n:root{--app-header-height:150px;--app-toolbar-height:90px;--app-nav-height:80px}\n.app-header{position:sticky;top:0;z-index:60;box-shadow:0 4px 14px rgba(15,23,42,.12)}.app-toolbar{position:sticky;top:var(--app-header-height);z-index:50;background:#fff!important;box-shadow:0 5px 16px rgba(15,23,42,.06)}.directory{position:sticky;top:calc(var(--app-header-height) + var(--app-toolbar-height) + 8px);z-index:40}\nsection,.maintenance-panel{scroll-margin-top:calc(var(--app-header-height) + var(--app-toolbar-height) + var(--app-nav-height) + 28px)!important}\n.logic-note{border:1px solid #e2e8f0;border-radius:10px;background:#f8fafc;padding:10px 14px;margin:12px 0 18px}.logic-note>summary{font-size:13px}.logic-note[open]>summary{margin-bottom:10px}.logic-note p{margin-bottom:0!important}.app-toolbar .logic-note{padding:0;margin:4px 0 0;border:0;background:transparent}.app-toolbar .logic-note>summary{font-size:12px}.app-toolbar .logic-note p{font-size:12px}\n@media(min-width:1600px){.directory{position:fixed;left:18px;top:calc(var(--app-header-height) + var(--app-toolbar-height) + 16px);width:min(180px,calc((100vw - 1280px)/2 - 36px));max-height:calc(100vh - var(--app-header-height) - var(--app-toolbar-height) - 32px);overflow:auto}}\n\n.kpi-state{display:inline-flex;align-items:center;gap:8px;white-space:nowrap;font-weight:700}.kpi-state-dot{display:inline-block;width:10px;height:10px;border-radius:50%;flex:none}.kpi-state-dot-green{background:#16a34a;box-shadow:0 0 0 3px rgba(22,163,74,.12),0 0 7px rgba(22,163,74,.28)}.kpi-state-dot-red{background:#dc2626;box-shadow:0 0 0 3px rgba(220,38,38,.12),0 0 7px rgba(220,38,38,.25)}#qualityHistory{margin-top:18px}\n\n#currentStock .kpi{border:1px solid transparent;box-shadow:0 3px 10px rgba(15,23,42,.035)}#currentStock .stock-card-dc{background:#eff6ff;border-color:#bfdbfe;border-left:4px solid #3b82f6}#currentStock .stock-card-dc strong{color:#075985}#currentStock .stock-card-cdc{background:#f0fdfa;border-color:#99f6e4;border-left:4px solid #14b8a6}#currentStock .stock-card-cdc strong{color:#0f766e}#currentStock .stock-card-blocked{background:#fffbeb;border-color:#fde68a;border-left:4px solid #f59e0b}#currentStock .stock-card-blocked strong{color:#92400e}\n.comparison-state{display:inline-flex;align-items:center;gap:8px;white-space:nowrap;color:#0f172a}.comparison-number{color:#0f172a;font-variant-numeric:tabular-nums}.comparison-dot-red{background:#dc2626;box-shadow:0 0 0 3px rgba(220,38,38,.12)}.comparison-dot-yellow{background:#f59e0b;box-shadow:0 0 0 3px rgba(245,158,11,.16)}.comparison-dot-green{background:#16a34a;box-shadow:0 0 0 3px rgba(22,163,74,.12)}.comparison-dot-neutral{background:#94a3b8;box-shadow:0 0 0 3px rgba(148,163,184,.14)}.comparison-sr-only{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0}.comparison-legend{display:flex;flex-wrap:wrap;gap:18px;align-items:center;font-size:12px;color:#475569;margin:16px 0 10px}.comparison-legend>span{display:inline-flex;align-items:center;gap:8px}.legend-dot{display:inline-block;width:8px;height:8px;border-radius:50%}.current-week-row>td{background:#eff6ff}\n</style></head><body id="top"><header class="app-header bg-[#0058a3] text-white px-6 py-7"><div class="max-w-7xl mx-auto flex flex-wrap gap-5 items-center justify-between"><div><span class="text-xs font-bold tracking-widest text-yellow-300">OPERATIONS • TJ</span><h1 class="text-3xl font-bold mt-1">DC / CDC 运作看板</h1><p class="text-blue-100 text-sm mt-2">每日跟进 · 周度预测 · 人员与质量安全</p></div><div class="flex flex-wrap gap-3 items-center"><a class="page-link" href="/maintenance" target="_self">打开维护页面</a><button onclick="connect()" class="bg-white text-blue-900">同步页面</button><button id="refresh" onclick="refreshSQL()" class="bg-yellow-300 text-blue-950 font-bold">刷新 SQL</button></div></div></header>\n<main class="max-w-7xl mx-auto p-4 md:p-7"><div class="card app-toolbar flex flex-wrap gap-4 items-center"><div><p id="time" class="text-sm text-slate-500">连接中…</p><details class="logic-note"><summary>刷新与使用说明</summary><p class="muted">后端每整点自动刷新；页面每15秒同步 · 各模块查看范围独立 · 填写与补录请前往维护页面</p></details></div><button class="ml-auto" onclick="showAll()">显示全部模块</button></div><div id="error" class="hidden p-4 mb-5 rounded-xl bg-red-50 text-red-700"></div><div id="status" class="card"></div>\n<nav class="directory flex flex-wrap gap-3 mb-6 text-sm"><strong class="w-full">目录 / 快速跳转</strong><a href="#daily" onclick="jump(\'daily\')">01 每日跟进</a><a href="#weekly" onclick="jump(\'weekly\')">02 实际 / 预测</a><a href="#stocks" onclick="jump(\'stocks\')">03 库存</a><a href="#placement" onclick="jump(\'placement\')">04 人员安置</a><a href="#quality" onclick="jump(\'quality\')">05 质量安全</a><a href="#performance" onclick="jump(\'performance\')">06 操作绩效</a><button onclick="showAll()" class="text-xs">显示全部</button></nav>\n<section class="card" id="daily"><h2>01 / 每日数据跟进</h2><div class="range-controls"><div><label>查看起始日期</label><input id="dailyStart" type="date"></div><div><label>查看截止日期</label><input id="dailyEnd" type="date"></div><button onclick="applyRange(\'daily\')">查看</button><button onclick="resetRange(\'daily\')">恢复默认范围</button><button onclick="only(\'daily\')">仅看本模块</button><span id="dailyRangeLabel" class="muted"></span></div><details class="logic-note"><summary>查看口径 / 使用说明</summary><p class="muted mb-4">出勤为对应日期单独填写值；未填写显示 —，三项人数齐全时才计算 Total Operation headcount。旧版周出勤保留历史，但不会自动转成日出勤。</p></details><div class="grid grid-cols-1 xl:grid-cols-2 gap-5 mb-5"><div class="rounded-xl border border-slate-200 bg-slate-50 p-3"><div id="dailyDCVolumeChart" class="chart"></div></div><div class="rounded-xl border border-slate-200 bg-slate-50 p-3"><div id="dailyCDCVolumeChart" class="chart"></div></div><div class="rounded-xl border border-slate-200 bg-slate-50 p-3 xl:col-span-2"><div id="dailyOrderChart" class="chart"></div></div></div><div class="scroll" id="dailyTable"></div></section>\n<section class="card" id="weekly"><h2>02 / 每周实际操作值 vs 预测</h2><div class="range-controls"><div><label>查看起始周</label><input id="weeklyStart" type="week"></div><div><label>查看截止周</label><input id="weeklyEnd" type="week"></div><button onclick="applyRange(\'weekly\')">查看</button><button onclick="resetRange(\'weekly\')">恢复默认范围</button><button onclick="only(\'weekly\')">仅看本模块</button><span id="weeklyRangeLabel" class="muted"></span></div><details class="logic-note"><summary>查看口径 / 使用说明</summary><p class="muted mb-4">达成率 = 当前累计实际 ÷ 整周预测 × 100%；本周为截至当前的累计值。数据覆盖情况见“有数据的天数”。实际或预测缺失、或预测为0时显示N/A。</p><p class="muted">本周仍展示实际值、预测值和Goal，不展示比例、库存差值或达标结果；历史周结果按页面显示的两位小数数值比较。</p><div class="comparison-legend"><span><i class="legend-dot comparison-dot-red"></i>＜80%</span><span><i class="legend-dot comparison-dot-yellow"></i>80%–＜95%</span><span><i class="legend-dot comparison-dot-green"></i>≥95%</span><span class="muted">按显示值判断；本周不比较</span></div></details><div class="grid md:grid-cols-3 gap-4 mt-4"><div id="flowChart" class="chart"></div><div id="truckChart" class="chart"></div><div id="parcelChart" class="chart"></div></div><div id="weeklyTable" class="scroll"></div></section>\n<section class="card" id="stocks"><h2>03 / 当前库存与周末库存快照</h2><div class="range-controls"><div><label>查看起始周</label><input id="stocksStart" type="week"></div><div><label>查看截止周</label><input id="stocksEnd" type="week"></div><button onclick="applyRange(\'stocks\')">查看</button><button onclick="resetRange(\'stocks\')">恢复默认范围</button><button onclick="only(\'stocks\')">仅看本模块</button><span id="stocksRangeLabel" class="muted"></span></div><details class="logic-note"><summary>查看库存 / 快照记录说明</summary><div class="rounded-xl bg-amber-50 text-amber-900 p-4 text-sm mb-5">北京时间周日20:00开始新查询，库存并非数据库同一事务的原子快照。20:00–21:00内首次成功可延迟补录；错过窗口留空。进程必须持续运行，不能从实时库存回推历史。缺失的历史周可在维护页面人工补录，并明确标记为人工来源；补录时间不代表当时实际采集时间。当前库存保留上次成功值，务必结合下方源时间和错误标记。</div><div class="comparison-legend"><span><i class="legend-dot comparison-dot-red"></i>实际＞预测</span><span><i class="legend-dot comparison-dot-green"></i>实际＜预测</span><span><i class="legend-dot comparison-dot-neutral"></i>显示差值为0</span><span class="muted">本周不比较</span></div><p class="muted">卡片底色仅区分类别：DC库存浅蓝、CDC三项库存浅青、锁定体积及货号数浅黄，不表示风险等级。差值灯另按显示值判断。</p></details><div id="currentStock" class="grid grid-cols-2 md:grid-cols-3 gap-3 mb-5"></div><div id="snapshotSelected"></div><div id="stockChart" class="chart"></div><details><summary>查看范围内周末快照（预测值在快照时冻结）</summary><div id="snapshotTable" class="scroll"></div></details></section>\n<section class="card" id="placement"><h2>04 / 每周人员安置</h2><div class="range-controls"><div><label>查看起始周</label><input id="placementStart" type="week"></div><div><label>查看截止周</label><input id="placementEnd" type="week"></div><button onclick="applyRange(\'placement\')">查看</button><button onclick="resetRange(\'placement\')">恢复默认范围</button><button onclick="only(\'placement\')">仅看本模块</button><span id="placementRangeLabel" class="muted"></span></div><div id="placementDisplay"></div></section>\n<section class="card" id="quality"><h2>05 / 每周质量与安全</h2><div class="range-controls"><div><label>查看起始周</label><input id="qualityStart" type="week"></div><div><label>查看截止周</label><input id="qualityEnd" type="week"></div><button onclick="applyRange(\'quality\')">查看</button><button onclick="resetRange(\'quality\')">恢复默认范围</button><button onclick="only(\'quality\')">仅看本模块</button><span id="qualityRangeLabel" class="muted"></span></div><details class="logic-note"><summary>查看口径 / 使用说明</summary><p class="muted mb-4">质量指标越低越好，达标为 ≤ Goal。百分数直接输入，例如0.02代表0.02%，不是比例0.02。DC原要求未带%单位，默认按0.02%解释，可用环境变量调整；Safety仅显示个数，不自行设置目标。</p></details><div id="qualityDisplay"></div><div id="qualityHistory" class="scroll"></div></section>\n<section class="card" id="performance"><h2>06 / 每周 Operation performance</h2><div class="range-controls"><div><label>查看起始周</label><input id="performanceStart" type="week"></div><div><label>查看截止周</label><input id="performanceEnd" type="week"></div><button onclick="applyRange(\'performance\')">查看</button><button onclick="resetRange(\'performance\')">恢复默认范围</button><button onclick="only(\'performance\')">仅看本模块</button><span id="performanceRangeLabel" class="muted"></span></div><details class="logic-note"><summary>查看口径 / 使用说明</summary><p class="muted mb-4">生产效率越高越好，达标为 ≥ Goal。</p></details><div id="performanceDisplay"></div><div id="performanceChart" class="chart"></div><div id="performanceHistory" class="scroll"></div></section>\n<footer class="text-center text-sm text-slate-500 py-5">无页面访问认证，仅限受控内网 · 本地历史请定期备份 · CDN加载失败不影响数据表和录入</footer></main><div id="toast"></div>\n\n<button class="back-top" onclick="window.scrollTo({top:0,behavior:\'smooth\'})">↑ 目录 / 顶部</button>\n<script>let S=null,charts={},ranges={},initialized=false;\nconst $=id=>document.getElementById(id),esc=x=>String(x??\'\').replace(/[&<>"\']/g,c=>({\'&\':\'&amp;\',\'<\':\'&lt;\',\'>\':\'&gt;\',\'"\':\'&quot;\',"\'":\'&#39;\'}[c])),key=x=>x.toLowerCase(),val=x=>formatDisplayNumber(x);\nconst attendanceFields=[[\'dc_truck\',\'DC&truck Onboard headcount更新\'],[\'parcel_ikea\',\'Parcel-Onboard headcount - IKEA更新\'],[\'parcel_esp\',\'Parcel-Onboard headcount - ESP更新\']];\nconst stockKeys=[[\'DC_Stock\',\'DC Stock m³\'],[\'MFU_Total_Stock\',\'CDC Total Stock m³\'],[\'MFU_Stock_Truck\',\'CDC Truck Stock m³\'],[\'MFU_Stock_Parcel\',\'CDC Parcel Stock m³\'],[\'blocked_m3\',\'CDC blocked article m³\'],[\'blocked_qty\',\'CDC blocked article 货号数\']];\nconst moduleIds=[\'daily\',\'weekly\',\'stocks\',\'placement\',\'quality\',\'performance\'];\nconst seriesSpecs=[[\'DC Handling(m3)\',\'DC MIP.sql\',\'DC_Total_Handled_Flow\',\'m³\'],[\'Truck Outbound (Order)\',\'CDC MIP Outbound.sql\',\'Total_Picked_Order_Truck\',\'订单\'],[\'Parcel Outbound (Order)\',\'CDC MIP Outbound.sql\',\'Total_Picked_Order_Parcel\',\'订单\']];\nfunction bjTime(value){if(!value)return \'—\';let raw=String(value).trim(),d=new Date(raw);if(Number.isNaN(+d))return raw.replace(\'T\',\' \').replace(/(?:\\.\\d+)?(?:\\+08:00|Z)$/,\'\');let parts=new Intl.DateTimeFormat(\'en-GB\',{timeZone:\'Asia/Shanghai\',year:\'numeric\',month:\'2-digit\',day:\'2-digit\',hour:\'2-digit\',minute:\'2-digit\',second:\'2-digit\',hourCycle:\'h23\'}).formatToParts(d);let p=Object.fromEntries(parts.map(x=>[x.type,x.value]));return `${p.year}-${p.month}-${p.day} ${p.hour}:${p.minute}:${p.second}`}\nfunction toast(msg){$(\'toast\').textContent=msg;$(\'toast\').style.display=\'block\';setTimeout(()=>$(\'toast\').style.display=\'none\',7000)}\n\nfunction displayUiText(value){return String(value??\'\').replace(/MFU/gi,\'CDC\')}\nfunction translateDisplayedAliases(root){if(!root)return;let change=node=>{let parent=node.parentElement;if(parent?.closest(\'script,style,noscript,textarea,[contenteditable=true]\'))return;let text=node.nodeValue;if(text&&/MFU/i.test(text))node.nodeValue=displayUiText(text)};if(root.nodeType===3){change(root);return}if(root.nodeType!==1||root.matches?.(\'script,style,noscript,textarea\'))return;if(document.createTreeWalker){let walker=document.createTreeWalker(root,4),node;while((node=walker.nextNode()))change(node)}let elements=[root,...Array.from(root.querySelectorAll?.(\'[title],[placeholder],[aria-label],[alt]\')||[])];for(let el of elements)for(let attr of [\'title\',\'placeholder\',\'aria-label\',\'alt\']){let value=el.getAttribute?.(attr);if(value&&/MFU/i.test(value))el.setAttribute(attr,displayUiText(value))}}\nfunction initDisplayAliases(){if(!document.body)return;translateDisplayedAliases(document.body);if(window.MutationObserver){let observer=new window.MutationObserver(records=>{for(let record of records)if(record.type===\'characterData\')translateDisplayedAliases(record.target);else if(record.type===\'attributes\')translateDisplayedAliases(record.target);else for(let node of record.addedNodes)translateDisplayedAliases(node)});observer.observe(document.body,{childList:true,subtree:true,characterData:true,attributes:true,attributeFilter:[\'title\',\'placeholder\',\'aria-label\',\'alt\']})}}\n\nfunction table(headers,rows){return \'<div class="xlsx-table-wrap"><div class="xlsx-table-actions"><button type="button" onclick="downloadTable(this)">下载 Excel (.xlsx)</button></div><div class="table-scroll"><table><thead><tr>\'+headers.map(h=>\'<th>\'+esc(displayUiText(h))+\'</th>\').join(\'\')+\'</tr></thead><tbody>\'+rows.map(r=>\'<tr\'+(headers[0]===\'周\'&&currentWeekRow(r[0])?\' class="current-week-row" title="本周尚未结束，比较结果暂不展示"\':\'\')+\'>\'+r.map(v=>\'<td>\'+v+\'</td>\').join(\'\')+\'</tr>\').join(\'\')+\'</tbody></table></div></div>\'+(rows.length?\'\':\'<p class="muted p-3">此查看范围暂无记录</p>\')}\nasync function api(path,p){let r=await fetch(path,{method:p?\'POST\':\'GET\',headers:{\'Content-Type\':\'application/json\',\'X-Requested-With\':\'dashboard\'},body:p?JSON.stringify(p):undefined});let j=await r.json();if(!r.ok)throw Error(j.error||\'请求失败\');return j}\nfunction addDays(d,n){let x=new Date(d+\'T00:00:00Z\');x.setUTCDate(x.getUTCDate()+n);return x.toISOString().slice(0,10)}\nfunction isoWeek(d){let x=new Date(d+\'T00:00:00Z\');x.setUTCDate(x.getUTCDate()+4-(x.getUTCDay()||7));let y=x.getUTCFullYear(),st=new Date(Date.UTC(y,0,1));return y+\'-W\'+String(Math.ceil(((x-st)/86400000+1)/7)).padStart(2,\'0\')}\nfunction days(w){let y=Number(w.slice(0,4)),n=Number(w.slice(-2)),x=new Date(Date.UTC(y,0,4));x.setUTCDate(x.getUTCDate()-(x.getUTCDay()||7)+1+(n-1)*7);return Array.from({length:7},(_,i)=>new Date(+x+i*86400000).toISOString().slice(0,10))}\nfunction validWeek(w){return /^\\d{4}-W\\d{2}$/.test(w)&&isoWeek(days(w)[0])===w}\nfunction weeksBetween(a,b){let out=[],end=days(b)[0];for(let d=days(a)[0];d<=end;d=addDays(d,7)){out.push(isoWeek(d));if(out.length>520)throw Error(\'最多查看520周\')}return out}\nfunction defaultRange(sec){let monday=days(S.week)[0];return sec===\'daily\'?[addDays(S.today,-6),S.today]:[isoWeek(addDays(monday,-28)),S.week]}\nfunction sum(v){return v.length&&v.every(x=>x!=null)?v.reduce((a,b)=>a+Number(b),0):null}\nfunction rangeWeeks(sec){return weeksBetween(ranges[sec][0],ranges[sec][1])}\nfunction resetRange(sec){let r=defaultRange(sec);$(sec+\'Start\').value=r[0];$(sec+\'End\').value=r[1];applyRange(sec)}\nfunction applyRange(sec){let a=$(sec+\'Start\').value,b=$(sec+\'End\').value;try{if(!a||!b||a>b)throw Error(\'请选择有效范围，起始不得晚于截止\');if(sec!==\'daily\'&&(!validWeek(a)||!validWeek(b)))throw Error(\'周格式无效\');if(sec===\'daily\'&&(new Date(b)-new Date(a))/86400000>730)throw Error(\'最多查看731天\');if(sec!==\'daily\')weeksBetween(a,b);ranges[sec]=[a,b];renderModule(sec)}catch(e){toast(e.message)}}\nfunction manual(w,sec){return S.manual[w]?.[sec]?.data||{}}\nlet indexedDailyRows=null,indexedDailyVersion=null,dailyLookup=new Map();\nfunction dailyValue(source,day,field){let rows=S?.daily||[],version=S?.status?.data_version;if(rows!==indexedDailyRows||version!==indexedDailyVersion){indexedDailyRows=rows;indexedDailyVersion=version;dailyLookup=new Map();for(let row of rows){let k=row.source+\'|\'+row.day;if(!dailyLookup.has(k))dailyLookup.set(k,row)}}let r=dailyLookup.get(source+\'|\'+day);return r?sum(r.rows.map(x=>x[key(field)])):null}\nfunction actual(w,sp){let ds=days(w).filter(d=>d<=S.today),v=ds.map(d=>dailyValue(sp[1],d,sp[0])),valid=v.filter(x=>x!=null);return {value:valid.length?valid.reduce((a,b)=>a+b,0):null,count:valid.length,coverage:valid.length+\'/\'+ds.length,complete:ds.length>0&&valid.length===ds.length}}\nfunction formatDisplayNumber(value){if(value==null||value===\'\')return \'—\';if(Array.isArray(value))return value.map(formatDisplayNumber).join(\' / \');if(typeof value===\'object\'&&Object.prototype.hasOwnProperty.call(value,\'value\'))return formatDisplayNumber(value.value);let n=Number(value);if(!Number.isFinite(n))return esc(value);return n.toLocaleString(\'zh-CN\',{minimumFractionDigits:Number.isInteger(n)?0:2,maximumFractionDigits:2})}\nfunction ratio(a,b){return a==null||b==null||b===0?\'N/A\':val(a/b*100)+\'%\'}\nfunction kpi(label,value,sub=\'\',tone=\'\'){return \'<div class="kpi \'+esc(tone)+\'"><span class="muted">\'+esc(label)+\'</span><strong>\'+val(value)+\'</strong><span class="muted">\'+esc(sub)+\'</span></div>\'}\n\nfunction polishChartOptions(opt){let out={...opt,textStyle:{...opt.textStyle,fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\'}},series=Array.isArray(opt.series)?opt.series:opt.series?[opt.series]:[],lastStack={};series.forEach((s,i)=>{if(s.type===\'bar\'&&s.stack)lastStack[s.stack]=i});out.series=series.map((s,i)=>{if(s.type===\'bar\')return {...s,barMaxWidth:18,barMinWidth:1,barGap:\'38%\',barCategoryGap:\'48%\',itemStyle:{...s.itemStyle,borderRadius:s.stack&&lastStack[s.stack]!==i?0:[3,3,0,0]},emphasis:{focus:\'series\',...s.emphasis}};if(s.type===\'line\')return {...s,smooth:true,connectNulls:false,showSymbol:true,symbolSize:5,lineStyle:{...s.lineStyle,width:2.5},emphasis:{focus:\'series\',...s.emphasis}};return s});let mapAxis=(value,y)=>{let one=a=>({...a,axisTick:{show:false,...a.axisTick},axisLine:{...a.axisLine,lineStyle:{color:\'#cbd5e1\',...a.axisLine?.lineStyle}},axisLabel:{fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\',fontSize:12,color:\'#64748b\',...a.axisLabel},nameTextStyle:{fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\',fontSize:12,color:\'#64748b\',...a.nameTextStyle},...(y?{splitLine:{lineStyle:{color:\'#e2e8f0\',type:\'dashed\'},...a.splitLine}}:{})});return Array.isArray(value)?value.map(one):one(value||{})};if(opt.xAxis)out.xAxis=mapAxis(opt.xAxis,false);if(opt.yAxis)out.yAxis=mapAxis(opt.yAxis,true);let mapTitle=t=>({...t,textStyle:{fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\',fontSize:14,fontWeight:700,color:\'#334155\',...t.textStyle}});if(opt.title)out.title=Array.isArray(opt.title)?opt.title.map(mapTitle):mapTitle(opt.title);let mapLegend=l=>({type:\'scroll\',itemWidth:14,itemHeight:8,itemGap:16,...l,textStyle:{fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\',fontSize:12,color:\'#475569\',...l.textStyle}});if(opt.legend)out.legend=Array.isArray(opt.legend)?opt.legend.map(mapLegend):mapLegend(opt.legend);out.tooltip={backgroundColor:\'rgba(255,255,255,0.97)\',borderColor:\'#e2e8f0\',borderWidth:1,padding:[10,14],extraCssText:\'box-shadow:0 8px 24px rgba(15,23,42,.12);border-radius:10px;\',...opt.tooltip,textStyle:{fontFamily:\'Noto IKEA, Noto IKEA Chinese, sans-serif\',fontSize:12,color:\'#334155\',...opt.tooltip?.textStyle}};out.tooltip.valueFormatter=formatDisplayNumber;out.series=out.series.map(s=>({...s,tooltip:{...s.tooltip,valueFormatter:formatDisplayNumber}}));let formatYAxis=a=>({...a,axisLabel:{...a.axisLabel,formatter:formatDisplayNumber},axisPointer:{...a.axisPointer,label:{...a.axisPointer?.label,formatter:p=>formatDisplayNumber(p.value)}}});if(out.yAxis)out.yAxis=Array.isArray(out.yAxis)?out.yAxis.map(formatYAxis):formatYAxis(out.yAxis);out.animationDuration=400;out.animationDurationUpdate=300;out.animationEasing=\'cubicOut\';if(window.matchMedia?.(\'(prefers-reduced-motion: reduce)\').matches)out.animation=false;return out}\n\nconst chartSignatures={};\nfunction chart(id,opt){if(!window.echarts){$(\'\'+id).innerHTML=\'<p class="muted">图表CDN未加载，数据表及填写不受影响</p>\';return}if($(id).closest(\'.section-hidden\'))return;let signature=JSON.stringify(opt);if(chartSignatures[id]===signature&&charts[id])return;let c=charts[id]||(charts[id]=echarts.init($(id)));c.setOption(polishChartOptions({textStyle:{fontFamily:\'Noto IKEA\'},tooltip:{trigger:\'axis\'},legend:{top:28},grid:{top:70,left:60,right:24,bottom:55},...opt},id),true);chartSignatures[id]=signature}\nfunction bar(id,title,labels,ss){chart(id,{title:{text:title,textStyle:{fontSize:14}},xAxis:{type:\'category\',data:labels,axisLabel:{rotate:25}},yAxis:{type:\'value\'},series:ss.map((s,i)=>({name:s[0],type:\'bar\',data:s[1],itemStyle:{color:[\'#0058a3\',\'#ffda1a\',\'#10b981\'][i%3]}}))})}\nfunction showAll(){moduleIds.forEach(id=>$(id).classList.remove(\'section-hidden\'));if(S)render();setTimeout(()=>Object.values(charts).forEach(c=>c.resize()),100)}\nfunction jump(id){$(id).classList.remove(\'section-hidden\');if(S)renderModule(id);setTimeout(()=>{$(id).scrollIntoView({behavior:\'smooth\'});Object.values(charts).forEach(c=>c.resize())},50)}\nfunction only(id){moduleIds.forEach(s=>$(s).classList.toggle(\'section-hidden\',s!==id));jump(id)}\n\nfunction renderModule(sec){if(!S||!ranges[sec])return;$(sec+\'RangeLabel\').textContent=ranges[sec][0]+\' — \'+ranges[sec][1];if(sec===\'daily\')return renderDaily();if(sec===\'weekly\')return renderWeekly();if(sec===\'stocks\')return renderStocks();renderManual(sec)}\nfunction renderDaily(){let ds=[];for(let d=ranges.daily[0];d<=ranges.daily[1];d=addDays(d,1))ds.push(d);let rows=ds.map(d=>{let a=S.attendance[d]||{},hc=attendanceFields.map(f=>a[f[0]]?.value??null);return [d,dailyValue(\'DC MIP.sql\',d,\'DC Inbound (m3)\'),dailyValue(\'DC MIP.sql\',d,\'DC Outbound (m3)\'),dailyValue(\'CDC MIP Inbound.sql\',d,\'MFU TJ Inbound (m3)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Truck Outbound (m3)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Parcel Outbound (m3)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Truck Outbound (Order)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Parcel Outbound (Order)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Truck Outbound (Orderlines)\'),dailyValue(\'CDC MIP Outbound.sql\',d,\'Parcel Outbound (Orderlines)\'),...hc,sum(hc)]});$(\'dailyTable\').innerHTML=table([\'日期\',\'DC Inbound m³\',\'DC Outbound m³\',\'CDC Inbound m³\',\'Truck Outbound (m³)\',\'Parcel Outbound (m³)\',\'Truck Outbound Order\',\'Parcel Outbound Order\',\'Truck Outbound (Orderlines)\',\'Parcel Outbound (Orderlines)\',\'DC&truck Onboard headcount\',\'Parcel-Onboard headcount - IKEA\',\'Parcel-Onboard headcount - ESP\',\'Total Operation headcount\'],rows.map(r=>r.map((v,i)=>i?val(v):esc(v))));chart(\'dailyDCVolumeChart\',{title:{text:\'DC 每日收货 / 出货体积\',textStyle:{fontSize:14}},legend:{type:\'scroll\',top:30},grid:{top:83,left:62,right:20,bottom:65},xAxis:{type:\'category\',data:ds,axisLabel:{rotate:25}},yAxis:{type:\'value\',name:\'m³\'},series:[{name:\'DC Inbound m³\',type:\'bar\',data:rows.map(r=>r[1]),itemStyle:{color:\'#0058a3\'}},{name:\'DC Outbound m³\',type:\'bar\',data:rows.map(r=>r[2]),itemStyle:{color:\'#60a5fa\'}}]});chart(\'dailyCDCVolumeChart\',{title:{text:\'CDC 每日收货 / 出货体积\',textStyle:{fontSize:14}},legend:{type:\'scroll\',top:30},grid:{top:83,left:62,right:20,bottom:65},xAxis:{type:\'category\',data:ds,axisLabel:{rotate:25}},yAxis:{type:\'value\',name:\'m³\'},series:[{name:\'CDC Inbound m³\',type:\'bar\',data:rows.map(r=>r[3]),itemStyle:{color:\'#d97706\'}},{name:\'Truck Outbound (m³)\',type:\'bar\',stack:\'CDC Outbound\',data:rows.map(r=>r[4]),itemStyle:{color:\'#0f766e\'}},{name:\'Parcel Outbound (m³)\',type:\'bar\',stack:\'CDC Outbound\',data:rows.map(r=>r[5]),itemStyle:{color:\'#5eead4\'}}]});chart(\'dailyOrderChart\',{title:{text:\'每日订单数 / 订单行数\',textStyle:{fontSize:14}},legend:{type:\'scroll\',top:30},grid:{top:83,left:65,right:75,bottom:65},xAxis:{type:\'category\',data:ds,axisLabel:{rotate:25}},yAxis:[{type:\'value\',name:\'订单\',position:\'left\'},{type:\'value\',name:\'订单行\',position:\'right\',splitLine:{show:false}}],series:[{name:\'Truck Outbound Order\',type:\'bar\',yAxisIndex:0,data:rows.map(r=>r[6]),itemStyle:{color:\'#0058a3\'}},{name:\'Parcel Outbound Order\',type:\'bar\',yAxisIndex:0,data:rows.map(r=>r[7]),itemStyle:{color:\'#d97706\'}},{name:\'Truck Outbound (Orderlines)\',type:\'line\',yAxisIndex:1,smooth:true,connectNulls:false,showSymbol:true,symbol:\'circle\',symbolSize:5,lineStyle:{width:2.5},data:rows.map(r=>r[8]),itemStyle:{color:\'#0f766e\'}},{name:\'Parcel Outbound (Orderlines)\',type:\'line\',yAxisIndex:1,smooth:true,connectNulls:false,showSymbol:true,symbol:\'circle\',symbolSize:5,lineStyle:{width:2.5},data:rows.map(r=>r[9]),itemStyle:{color:\'#7c3aed\'}}]})}\n\nfunction currentWeekRow(week){let date=String(S?.server_time||\'\').slice(0,10);let current=/^\\d{4}-\\d{2}-\\d{2}$/.test(date)?isoWeek(date):S?.week;return week===current}\nfunction displayedNumericValue(value){if(value==null)return null;let n=Number(formatDisplayNumber(value).replace(/,/g,\'\'));return Number.isFinite(n)?n:null}\n\n\nfunction stockCardTone(key){return key===\'DC_Stock\'?\'stock-card-dc\':[\'MFU_Total_Stock\',\'MFU_Stock_Truck\',\'MFU_Stock_Parcel\'].includes(key)?\'stock-card-cdc\':\'stock-card-blocked\'}\nfunction comparisonLamp(text,tone,label){return \'<span class="comparison-state" role="img" title="\'+esc(label)+\'" aria-label="\'+esc(text+\'，\'+label)+\'"><span class="kpi-state-dot comparison-dot-\'+tone+\'" aria-hidden="true"></span><span class="comparison-number">\'+esc(text)+\'</span></span>\'}\nfunction achievementLamp(actual,forecast){if(actual==null||forecast==null||forecast===0)return \'N/A\';let percent=actual/forecast*100,shown=displayedNumericValue(percent);if(shown==null)return \'N/A\';let tone=shown<80?\'red\':shown<95?\'yellow\':\'green\',label=shown<80?\'低于80%\':shown<95?\'80%至不足95%\':\'达到95%及以上\';return comparisonLamp(ratio(actual,forecast),tone,label)}\nfunction stockDifferenceLamp(actual,forecast){if(actual==null||forecast==null)return \'—\';let diff=actual-forecast,shown=displayedNumericValue(diff);if(shown==null)return \'—\';let tone=shown>0?\'red\':shown<0?\'green\':\'neutral\',label=shown>0?\'实际高于预测\':shown<0?\'实际低于预测\':\'实际与预测一致（按显示值）\';return comparisonLamp(val(diff),tone,label)}\n\nfunction renderWeekly(){let ws=rangeWeeks(\'weekly\');let rows=[];for(let w of ws)for(let sp of seriesSpecs){let a=actual(w,sp),f=S.forecast[w]?.[key(sp[2])],rate=currentWeekRow(w)?\'\':\'N/A\';if(!currentWeekRow(w)&&a.value!=null&&f!=null&&f!==0)rate=achievementLamp(a.value,f);rows.push([esc(w),esc(sp[0]),val(a.value),val(f),rate,a.count])}$(\'weeklyTable\').innerHTML=table([\'周\',\'指标\',\'实际\',\'预测\',\'实际 / 预测\',\'有数据的天数\'],rows);seriesSpecs.forEach((sp,i)=>bar([\'flowChart\',\'truckChart\',\'parcelChart\'][i],sp[0],ws,[[\'实际\',ws.map(w=>actual(w,sp).value)],[\'预测\',ws.map(w=>S.forecast[w]?.[key(sp[2])]??null)]]))}\nfunction renderStocks(){let ws=rangeWeeks(\'stocks\'),sn=S.snapshots.filter(x=>ws.includes(x.week));$(\'currentStock\').innerHTML=stockKeys.map(([k,l])=>kpi(l,S.current?.[k],\'\',stockCardTone(k))).join(\'\');let rows=[];for(let w of ws){let x=sn.find(x=>x.week===w);if(!x){rows.push([esc(w),\'无周末快照\',\'—\',\'—\',currentWeekRow(w)?\'\':\'—\',\'—\',\'—\']);continue}let manual=x.source===\'manual\';for(let [k,l] of stockKeys){let f=x.forecast[key(k)],a=x.data[k];rows.push([esc(w),esc(l),val(f),val(a),currentWeekRow(w)?\'\':stockDifferenceLamp(a,f),esc(bjTime(x.captured_at))+(manual?\'（录入时间）\':x.delayed?\' · 延迟\':\'\'),manual?\'<span class="badge">人工补录 · \'+esc(x.editor)+\' · v\'+x.revision+\'</span>\':\'自动采集\'])}}$(\'snapshotSelected\').innerHTML=table([\'周\',\'指标\',\'冻结预测值\',\'周末库存值\',\'差值（实际−预测）\',\'采集 / 更新时间\',\'来源\'],rows);$(\'snapshotTable\').innerHTML=table([\'周\',\'计划采集时间\',\'实际采集 / 更新时间\',\'来源\',\'延迟\',\'锁定m³\',\'锁定货号数\'],sn.map(x=>[esc(x.week),esc(bjTime(x.target_at)),esc(bjTime(x.captured_at)),x.source===\'manual\'?\'人工补录 · \'+esc(x.editor):\'自动采集\',x.source===\'manual\'?\'不适用\':x.delayed?\'是\':\'否\',val(x.data.blocked_m3),val(x.data.blocked_qty)]));chart(\'stockChart\',{title:{text:\'所选范围周末库存（包含人工补录，缺失周留空）\',textStyle:{fontSize:14}},xAxis:{type:\'category\',data:ws},yAxis:{type:\'value\',name:\'m³\'},series:[[\'DC_Stock\',\'DC库存\'],[\'MFU_Total_Stock\',\'CDC库存\']].map(([k,l])=>({name:l,type:\'line\',data:ws.map(w=>{let x=sn.find(x=>x.week===w);return x?{value:x.data[k],symbol:x.source===\'manual\'?\'diamond\':\'circle\'}:null})}))})}\nfunction kpiStatusLamp(good){return \'<span class="kpi-state \'+(good?\'good\':\'bad\')+\'" title="结果按页面显示的数值判断"><span class="kpi-state-dot \'+(good?\'kpi-state-dot-green\':\'kpi-state-dot-red\')+\'" aria-hidden="true"></span><span>\'+(good?\'达标\':\'未达标\')+\'</span></span>\'}\nconst dashboardPerformanceNames={\'CDC Truck Goods in Productivity\': \'CDC Goods in Productivity\', \'CDC Truck Picking Truck Productivity\': \'CDC Truck Picking Productivity\', \'CDC Parcel Picking Parcel Productivity\': \'CDC Parcel Picking Productivity\', \'CDC Parcel Packing Parcel Productivity\': \'CDC Parcel Packing Productivity\'};\nfunction dashboardMetricLabel(value){return dashboardPerformanceNames[value]||value}\nfunction renderManual(sec){if(sec===\'placement\'){let ws=rangeWeeks(sec);$(\'placementDisplay\').innerHTML=table([\'周\',\'指标\',\'填写值\'],ws.map(w=>[esc(w),\'本周人员安置信息更新\',esc(manual(w,sec).notes||\'—\')]));return}let ws=rangeWeeks(sec),fs=S.fields.filter(f=>f[0]===sec);let rows=[];for(let w of ws){let m=manual(w,sec);for(let f of (sec===\'quality\'?fs.filter(f=>![\'safety\',\'near_miss\',\'incident\'].includes(f[1])):fs)){let v=m[f[1]],goal=f[3],good=v!=null&&goal!=null&&displayedNumericValue(v)!=null&&displayedNumericValue(goal)!=null&&(sec===\'performance\'?displayedNumericValue(v)>=displayedNumericValue(goal):displayedNumericValue(v)<=displayedNumericValue(goal));rows.push([esc(w),esc(dashboardMetricLabel(f[2])),f[4]===\'text\'?esc(v||\'—\'):val(v)+(v!=null&&f[4]===\'percent\'?\'%\':\'\'),goal==null?\'—\':val(goal)+(f[4]===\'percent\'?\'%\':\'\'),currentWeekRow(w)?\'\':v==null||goal==null?\'—\':kpiStatusLamp(good)])}}$(sec+\'Display\').innerHTML=table([\'周\',\'指标\',\'填写值\',\'Goal\',\'结果\'],rows);$(sec+\'History\').innerHTML=table([\'周\',...fs.map(f=>dashboardMetricLabel(f[2])),\'更新人员\',\'更新时间\',\'版本\'],ws.map(w=>{let x=S.manual[w]?.[sec];return [esc(w),...fs.map(f=>f[4]===\'text\'?esc(x?.data[f[1]]||\'—\'):val(x?.data[f[1]])+(x?.data[f[1]]!=null&&f[4]===\'percent\'?\'%\':\'\')),esc(x?.editor||\'—\'),esc(x?.at||\'—\'),x?.revision??\'—\']}));if(sec===\'performance\')chart(\'performanceChart\',{title:{text:\'所选周范围：生产效率（指标单位不同）\',textStyle:{fontSize:14}},legend:{top:30,type:\'scroll\'},xAxis:{type:\'category\',data:ws},yAxis:{type:\'value\'},series:fs.map(f=>({name:dashboardMetricLabel(f[2]),type:\'line\',data:ws.map(w=>manual(w,sec)[f[1]]??null)}))})}\nasync function connect(){if(fullStatePromise)return fullStatePromise;fullStatePromise=(async()=>{try{S=await api(\'/api/state\');$(\'error\').classList.add(\'hidden\');if(!initialized){moduleIds.forEach(sec=>{let r=defaultRange(sec);ranges[sec]=r;$(sec+\'Start\').value=r[0];$(sec+\'End\').value=r[1]});initialized=true}render()}catch(e){$(\'error\').textContent=e.message;$(\'error\').classList.remove(\'hidden\')}if(S?.status&&(S.status.busy||S.status.pending)&&!sqlRefreshWatch.active)watchSqlRefresh(S.status.refresh_id||0)})();try{return await fullStatePromise}finally{fullStatePromise=null}}\nfunction render(){if(!S)return;renderSqlSourceStatus(S.status,S.server_time);moduleIds.forEach(renderModule)}\n\nfunction displayedExcelValue(text){let s=String(text??\'\').trim();if(/^-?(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?$/.test(s)){let n=Number(s.replace(/,/g,\'\'));if(Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER)return n}return s}\nasync function downloadTable(button){let wrapper=button.closest(\'.xlsx-table-wrap\'),tab=wrapper?.querySelector(\'table\');if(!tab){toast(\'未找到可下载表格\');return}let headers=Array.from(tab.tHead?.rows[0]?.cells||[]).map(c=>c.textContent.trim()),rows=Array.from(tab.tBodies).flatMap(body=>Array.from(body.rows)).map(r=>Array.from(r.cells).map(c=>displayedExcelValue(c.textContent)));let section=wrapper.closest(\'section\'),container=wrapper.parentElement?.closest(\'[id]\'),title=section?.querySelector(\'h2\')?.textContent?.trim()||\'SQL信息源状态\',scope=section?document.getElementById(section.id+\'RangeLabel\')?.textContent||\'\':\'\';button.disabled=true;try{let response=await fetch(\'/api/xlsx/export\',{method:\'POST\',headers:{\'Content-Type\':\'application/json\',\'X-Requested-With\':\'dashboard\'},body:JSON.stringify({headers,rows,title,scope})});if(!response.ok){let err=await response.json();throw Error(err.error||\'下载失败\')}let blob=await response.blob(),url=URL.createObjectURL(blob),a=document.createElement(\'a\');a.href=url;a.download=(container?.id||section?.id||\'dashboard\')+\'_\'+(S?.today||\'\')+\'.xlsx\';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);toast(\'Excel已生成并下载\')}catch(e){toast(e.message)}finally{button.disabled=false}}\n\n\nconst sqlRefreshWatch={active:false,busy:false,token:0,lastFull:0,lastData:null,started:0};\nlet fullStatePromise=null;\nfunction sqlSeconds(ms){return (Number(ms||0)/1000).toFixed(2)}\nfunction sqlStatusCell(entry){if(!entry)return \'<span class="muted">历史缓存；尚未验证</span>\';let phase=entry.phase,names={queued:\'排队中\',connecting:\'连接/取连接\',querying:\'执行/首批返回\',fetching:\'取余下数据\',validating:\'校验结果\',persisting:\'保存本地缓存\'},timing=entry.timing||{},details=\'连接 \'+sqlSeconds(timing.connect_ms)+\'秒 · 执行/首批 \'+sqlSeconds(timing.execute_ms)+\'秒 · 取数 \'+sqlSeconds(timing.fetch_ms)+\'秒 · 本地 \'+sqlSeconds(timing.persist_ms)+\'秒\';if(names[phase])return \'<span class="muted">\'+names[phase]+\'（\'+sqlSeconds(entry.phase_elapsed_ms)+\'秒）</span>\';if(entry.ok===false||phase===\'failed\')return \'<span class="bad">\'+esc(entry.error||\'查询未完成\')+\'</span><br><span class="muted">\'+details+\'</span>\';if(entry.ok===true)return \'<span class="good">成功</span>\'+(entry.mode===\'upload\'?\'<span class="muted"> · 预测上传已同步</span>\':\'<br><span class="muted">\'+details+(timing.pooled?\' · 连接池\':\'\')+\'</span>\');return \'<span class="muted">历史缓存；尚未验证</span>\'}\nfunction renderSqlSourceStatus(status,serverTime){if(!status)return;if(serverTime)$(\'time\').textContent=\'服务器北京时间 \'+bjTime(serverTime);let working=!!(status.busy||status.pending);$(\'refresh\').disabled=working||sqlRefreshWatch.active;let box=$(\'status\'),opened=!!box.querySelector(\'details\')?.open,scroll=box.querySelector(\'.table-scroll\'),top=scroll?.scrollTop||0,left=scroll?.scrollLeft||0;let sources=[...new Set([...Object.keys(status.sources||{}),...Object.keys(S?.cache||{})])],caption=status.pending?\'等待其他数据库操作\':status.busy?\'正在刷新（\'+(status.completed||0)+\'/\'+(status.total||sources.length)+\'，\'+sqlSeconds(status.elapsed_ms)+\'秒）\':sources.some(s=>status.sources[s]?.ok===false)?\'部分查询异常\':\'等待15分钟刷新 / 手动刷新\';box.innerHTML=\'<details \'+(opened?\'open\':\'\')+\'><summary>SQL信息源状态 · \'+caption+\'</summary>\'+table([\'SQL\',\'上次成功获取（北京时间）\',\'状态 / 错误\'],sources.map(s=>{let st=status.sources?.[s],at=st?.last_success_at||S?.cache?.[s]?.at;return [esc(s),at?esc(bjTime(at)):\'尚无数据\',sqlStatusCell(st)]}))+\'<p class="muted mt-3">数据库信息已内嵌，自动连接，无需用户输入。DC今日窗口：\'+(S?.dc_window_corrected?\'已修正为当日24:00截止\':\'使用原SQL截止当日00:00\')+\'。原SQL使用SYSDATE+8/24，需确认数据库服务器时间基准。</p>\'+(status.last_error?\'<p class="bad mt-2">\'+esc(status.last_error)+\'</p>\':\'\')+\'</details>\';let current=box.querySelector(\'.table-scroll\');if(current){current.scrollTop=top;current.scrollLeft=left}}\nfunction watchSqlRefresh(expected){if(sqlRefreshWatch.active)return;sqlRefreshWatch.active=true;sqlRefreshWatch.started=Date.now();sqlRefreshWatch.lastFull=Date.now();sqlRefreshWatch.lastData=S?.status?.data_version??-1;let token=++sqlRefreshWatch.token;async function tick(){if(token!==sqlRefreshWatch.token)return;try{let r=await api(\'/api/refresh/status\'),status=r.status;if(S){S.status=status;S.server_time=r.server_time}renderSqlSourceStatus(status,r.server_time);let began=(status.refresh_id||0)>=expected;if(!began){if(Date.now()-sqlRefreshWatch.started>30000)throw Error(\'刷新请求尚未开始，请检查服务日志\');setTimeout(tick,2000);return}if(!status.busy&&!status.pending){await connect();sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);return}if(status.data_version!==sqlRefreshWatch.lastData&&Date.now()-sqlRefreshWatch.lastFull>=5000){await connect();sqlRefreshWatch.lastFull=Date.now();sqlRefreshWatch.lastData=S?.status?.data_version??status.data_version}if(Date.now()-sqlRefreshWatch.started>900000){toast(\'仍有SQL执行中，请查看各SQL阶段耗时\');sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);return}setTimeout(tick,2000)}catch(e){sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);toast(\'刷新进度读取失败：\'+e.message)}}setTimeout(tick,400)}\nasync function refreshSQL(){if(sqlRefreshWatch.active){toast(\'正在同步当前刷新进度，请稍候\');return}$(\'refresh\').disabled=true;try{let r=await api(\'/api/refresh\',{});toast(r.already_running?\'已有刷新任务，正在同步其进度\':\'已请求后台刷新；先完成的SQL会先显示\');watchSqlRefresh((r.baseline_refresh_id||0)+(r.already_running?0:1))}catch(e){$(\'refresh\').disabled=false;toast(e.message)}}\n\n\nfunction updateStickyBars(){let header=document.querySelector?.(\'.app-header\'),toolbar=document.querySelector?.(\'.app-toolbar\'),nav=document.querySelector?.(\'.directory\');if(!header||!toolbar||!nav)return;let root=document.documentElement.style,wide=window.matchMedia?.(\'(min-width:1600px)\').matches||window.innerWidth>=1600;root.setProperty(\'--app-header-height\',Math.ceil(header.getBoundingClientRect().height)+\'px\');root.setProperty(\'--app-toolbar-height\',Math.ceil(toolbar.getBoundingClientRect().height)+\'px\');root.setProperty(\'--app-nav-height\',wide?\'0px\':Math.ceil(nav.getBoundingClientRect().height)+\'px\')}\nfunction initStickyBars(){updateStickyBars();if(window.ResizeObserver){let observer=new window.ResizeObserver(updateStickyBars);for(let selector of [\'.app-header\',\'.app-toolbar\',\'.directory\']){let node=document.querySelector?.(selector);if(node)observer.observe(node)}}window.addEventListener?.(\'resize\',updateStickyBars);document.fonts?.ready?.then(updateStickyBars);window.requestAnimationFrame?.(updateStickyBars)}\n\ninitDisplayAliases();initStickyBars();connect();setInterval(connect,15000);window.addEventListener(\'resize\',()=>Object.values(charts).forEach(c=>c.resize()));</script></body></html>'
HTML_MAINTENANCE='<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>DC / CDC 数据维护</title><script src="https://cdn.tailwindcss.com"></script><style>\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-400.latin.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/noto-ikea-700.latin.woff2") format("woff2");font-weight:700}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Regular.woff2") format("woff2");font-weight:400}\n@font-face{font-family:"Noto IKEA Chinese";src:url("https://res-qa.app.ikea.cn/ai-toolbox/fonts/NotoIKEASimplifiedChinese-Bold.woff2") format("woff2");font-weight:700}\nbody{font-family:"Noto IKEA","Noto IKEA Chinese",sans-serif;background:#f1f5f9;color:#0f172a;margin:0} .card{background:white;border:1px solid #e2e8f0;border-radius:18px;padding:24px;margin-bottom:24px;box-shadow:0 4px 15px #0f172a05} h2{font-size:21px!important;font-weight:700!important;margin-bottom:12px!important}input,select,textarea{border:1px solid #cbd5e1;border-radius:8px;padding:8px;background:white;color:#0f172a}button{cursor:pointer;border-radius:8px;padding:9px 16px;background:#0058a3;color:white}button:disabled{opacity:.5}table{width:100%;border-collapse:collapse;font-size:13px}th,td{text-align:left;padding:11px;border-bottom:1px solid #e2e8f0;white-space:nowrap}th{background:#f8fafc;color:#475569}.scroll{overflow:auto;max-height:430px}.muted{color:#64748b;font-size:13px}.badge{display:inline-block;border-radius:6px;background:#e0f2fe;color:#075985;padding:3px 7px;font-size:12px}.good{color:#15803d}.bad{color:#dc2626}.kpi{background:#f8fafc;border-radius:12px;padding:18px}.kpi strong{display:block;font-size:25px;color:#0058a3}.chart{height:290px;width:100%}a{color:#0058a3}label{display:block;font-size:13px;color:#475569;margin-bottom:6px}#toast{position:fixed;bottom:24px;right:24px;max-width:500px;background:#0f172a;color:white;padding:16px;border-radius:12px;z-index:30;display:none}details{margin:14px 0}summary{cursor:pointer;color:#0058a3;font-weight:bold}\nhtml{scroll-behavior:smooth}section{scroll-margin-top:85px}.directory{position:sticky;top:0;z-index:20;background:#fff;border:1px solid #dbeafe;border-radius:14px;padding:12px;box-shadow:0 6px 15px #0f172a09}.range-controls{display:flex;flex-wrap:wrap;gap:12px;align-items:end;background:#f8fafc;border-radius:12px;padding:14px;margin:12px 0 20px}.back-top{position:fixed;right:16px;bottom:20px;z-index:22}.section-hidden{display:none}.form-panel{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:18px;margin-top:15px}.form-panel input{width:100%}@media(min-width:1600px){.directory{position:fixed;left:18px;top:135px;width:180px;display:flex;flex-direction:column}}\n\n/* Inspired by Material Design/GOV.UK button hierarchy; colours encode action type. */\nbutton{background:#475569!important;color:#fff!important;border:1px solid transparent!important;box-shadow:0 2px 4px #0f172a12;transition:background .16s,box-shadow .16s,transform .16s;font-weight:700;font-size:13px;line-height:1.4;min-height:40px}\nbutton:hover:not(:disabled){filter:brightness(.95);box-shadow:0 5px 12px #0f172a20;transform:translateY(-1px)}button:active:not(:disabled){transform:translateY(0)}button:focus-visible{outline:3px solid #facc15;outline-offset:3px}button:disabled{opacity:.5;cursor:not-allowed;filter:grayscale(.2)}\nbutton[onclick^="save"]{background:#15803d!important;color:#fff!important}\nbutton[onclick^="reload"]{background:#e2e8f0!important;color:#334155!important;border-color:#cbd5e1!important}\nbutton[onclick^="applyRange"]{background:#0058a3!important;color:#fff!important}\nbutton[onclick^="resetRange"]{background:#fef3c7!important;color:#92400e!important;border-color:#fde68a!important}\nbutton[onclick^="only"]{background:#ede9fe!important;color:#5b21b6!important;border-color:#ddd6fe!important}\nbutton[onclick^="connect"]{background:#e0f2fe!important;color:#075985!important;border-color:#bae6fd!important}\nbutton[onclick^="refreshSQL"]{background:#ffda1a!important;color:#17365d!important;border-color:#f6c900!important}\nbutton[onclick^="showAll"]{background:#ccfbf1!important;color:#115e59!important;border-color:#99f6e4!important}\nbutton.back-top{background:#334155!important;color:white!important}\n\n.audit-group{border:1px solid #e2e8f0;border-radius:12px;padding:16px;margin:16px 0}.audit-group>summary{display:flex;align-items:center;flex-wrap:wrap;gap:8px;font-size:16px}.audit-diff{white-space:normal;min-width:260px;max-width:650px}.audit-diff table td,.audit-diff table th{white-space:pre-wrap;overflow-wrap:anywhere}.audit-diff details{margin:5px 0}.audit-diff summary{font-size:12px}.audit-group .range-controls label{font-size:12px}\nbutton[onclick^="applyAudit"]{background:#0058a3!important;color:white!important}button[onclick^="resetAudit"]{background:#fef3c7!important;color:#92400e!important}button[onclick^="allAudit"]{background:#ccfbf1!important;color:#115e59!important}button[onclick^="auditMove"]{background:#e2e8f0!important;color:#334155!important}\n\n.page-link{display:inline-flex;align-items:center;min-height:40px;padding:9px 16px;border-radius:8px;background:#fff;color:#075985;border:1px solid #bae6fd;font-weight:700;font-size:13px;box-shadow:0 2px 4px #0f172a12;transition:background .16s,transform .16s}.page-link:hover{background:#e0f2fe;transform:translateY(-1px)}.page-link:focus-visible{outline:3px solid #facc15;outline-offset:3px}.maintenance-note{background:#eff6ff;border:1px solid #bfdbfe;color:#1e3a8a;border-radius:12px;padding:16px;font-size:13px}.maintenance-panel{scroll-margin-top:85px}\n\n/* Unified action-control geometry: match the two page-switch links. */\nbutton,\na.page-link {\n  box-sizing: border-box !important;\n  display: inline-flex !important;\n  align-items: center !important;\n  justify-content: center !important;\n  vertical-align: middle !important;\n  gap: 8px !important;\n  min-height: 40px !important;\n  padding: 9px 16px !important;\n  border-width: 1px !important;\n  border-style: solid !important;\n  border-radius: 8px !important;\n  font-family: "Noto IKEA", "Noto IKEA Chinese", sans-serif !important;\n  font-size: 13px !important;\n  font-weight: 700 !important;\n  font-style: normal !important;\n  line-height: 20px !important;\n  letter-spacing: normal !important;\n  text-align: center !important;\n  text-transform: none !important;\n  text-decoration: none !important;\n  white-space: nowrap !important;\n  cursor: pointer;\n  box-shadow: 0 2px 4px #0f172a12;\n  transition: background-color .16s ease, border-color .16s ease,\n              box-shadow .16s ease, transform .16s ease, filter .16s ease;\n}\nbutton:not(:disabled):hover,\na.page-link:hover {\n  box-shadow: 0 5px 12px #0f172a20;\n  transform: translateY(-1px);\n}\nbutton:not(:disabled):active,\na.page-link:active {\n  box-shadow: 0 1px 3px #0f172a12;\n  transform: translateY(0);\n}\nbutton:focus-visible,\na.page-link:focus-visible {\n  outline: 3px solid #facc15;\n  outline-offset: 3px;\n}\nbutton:disabled {\n  cursor: not-allowed;\n  opacity: .5;\n  transform: none;\n}\n@media (prefers-reduced-motion: reduce) {\n  button,\n  a.page-link {\n    transition: none !important;\n    transform: none !important;\n  }\n}\n\n.xlsx-table-wrap{width:100%;min-width:0}.xlsx-table-actions{display:flex;justify-content:flex-end;padding:6px 2px 10px;position:sticky;left:0}.xlsx-import-box{border-top:1px solid #e2e8f0;padding-top:16px;margin-top:20px}.xlsx-import-box>summary{font-size:15px}.xlsx-import-box input[type=file]{width:auto;max-width:100%;background:white}.xlsx-import-box .scroll{max-height:320px}.xlsx-import-box .form-panel{background:#f8fafc}\nbutton[onclick^="download"]{background:#e0e7ff!important;color:#3730a3!important;border-color:#c7d2fe!important}button[onclick^="previewExcel"]{background:#0058a3!important;color:#fff!important}button[onclick^="confirmExcel"]{background:#15803d!important;color:#fff!important}button[onclick^="cancelExcel"]{background:#e2e8f0!important;color:#334155!important}\n\n#placementForm textarea{min-height:150px}\n\n/* Each table has a dedicated viewport: headers remain visible while its rows scroll. */\n.table-scroll {\n  width: 100%;\n  max-height: 430px;\n  overflow: auto;\n  position: relative;\n  z-index: 0;\n  isolation: isolate;\n  overscroll-behavior: contain;\n}\n.table-scroll > table {\n  border-collapse: separate;\n  border-spacing: 0;\n}\n.table-scroll > table > thead > tr > th {\n  position: sticky;\n  top: 0;\n  z-index: 2;\n  background: #f8fafc;\n  box-shadow: 0 1px 0 #cbd5e1;\n  background-clip: padding-box;\n}\n/* Legacy hosts must not create a second scrolling viewport around the table. */\n.scroll {\n  overflow: visible;\n  max-height: none;\n}\n.xlsx-table-wrap > .table-scroll {\n  max-height: 374px;\n}\n/* Keep the existing combined 320px preview area for Excel errors/warnings/results. */\n.xlsx-import-box .scroll {\n  overflow: auto;\n  max-height: 320px;\n  position: relative;\n}\n.xlsx-import-box .table-scroll {\n  overflow: visible;\n  max-height: none;\n}\n/* Nested audit detail tables cannot paint over the outer audit table\'s header. */\n.audit-diff .table-scroll {\n  max-height: 300px;\n}\n\nbutton[onclick^="previewForecast"]{background:#0058a3!important;color:white!important}button[onclick^="confirmForecast"]{background:#b91c1c!important;color:white!important}button[onclick^="cancelForecast"]{background:#e2e8f0!important;color:#334155!important}button[onclick^="refreshForecast"]{background:#e0f2fe!important;color:#075985!important}\n\nbutton[onclick^="previewCritical"]{background:#0058a3!important;color:#fff!important}button[onclick^="confirmCritical"]{background:#15803d!important;color:#fff!important}button[onclick^="cancelCritical"]{background:#e2e8f0!important;color:#334155!important}button[onclick^="refreshCritical"]{background:#e0f2fe!important;color:#075985!important}\n\nbutton[onclick^="updateCriticalByConnection"]{background:#e0f2fe!important;color:#075985!important;border-color:#bae6fd!important}#criticalConnectionResults td:last-child{white-space:pre-wrap;overflow-wrap:anywhere;max-width:800px}\n\n#qualityForm .quality-fields-group{min-width:0;border:1px solid #e2e8f0;border-radius:12px;padding:18px;background:#fff}#qualityForm .quality-dc{border-color:#bfdbfe;background:#eff6ff}#qualityForm .quality-dc h3{color:#075985}#qualityForm .quality-cdc{border-color:#99f6e4;background:#f0fdfa}#qualityForm .quality-cdc h3{color:#115e59}#qualityForm .quality-safety{border-color:#fde68a;background:#fffbeb}#qualityForm .quality-safety h3{color:#92400e}.safety-reset-note{font-size:12px;line-height:1.7;color:#92400e;border-top:1px solid #fde68a;padding-top:12px}\n\n/* Subtle visual refinement; control dimensions, layout, colours and scroll behaviour remain unchanged. */\nbody{background:linear-gradient(180deg,#f1f5f9 0%,#f8fafc 100%)}.card{border-color:#dbe5ef;box-shadow:0 6px 20px rgba(15,23,42,.035)}.range-controls{box-shadow:inset 0 0 0 1px #edf2f7}.directory{box-shadow:0 5px 16px rgba(15,23,42,.06)}.chart{border-radius:10px}.history-range-toggle{background:#ccfbf1!important;color:#115e59!important;border-color:#99f6e4!important}\n\n.form-panel{border:1px solid #dbe5ef;border-radius:14px;padding:18px;box-shadow:0 3px 12px rgba(15,23,42,.035)}.form-panel label{line-height:1.55}.form-panel input:not([type=checkbox]):not([type=file]),.form-panel textarea,.form-panel select{background:#fff;border-color:#cbd8e7}.form-panel input:focus-visible,.form-panel textarea:focus-visible,.form-panel select:focus-visible{outline:2px solid #93c5fd;outline-offset:2px}\n#attendanceForms>.form-panel:nth-child(1),#performanceForm .performance-dc{border-color:#bfdbfe;background:#eff6ff}#attendanceForms>.form-panel:nth-child(1) h3,#performanceForm .performance-dc h3{color:#075985}\n#attendanceForms>.form-panel:nth-child(2),#performanceForm .performance-cdc{border-color:#99f6e4;background:#f0fdfa}#attendanceForms>.form-panel:nth-child(2) h3,#performanceForm .performance-cdc h3{color:#115e59}\n#attendanceForms>.form-panel:nth-child(3){border-color:#fde68a;background:#fffbeb}#attendanceForms>.form-panel:nth-child(3) h3{color:#92400e}\n#form_placement,#form_snapshot{border-color:#c7d2fe;background:#f5f3ff}#placementForm textarea{min-height:150px}#forecastUploadPanel{border-color:#fecaca;background:#fff7f7}#criticalConnectionPanel,#criticalPanel_dc{border-color:#bfdbfe;background:#eff6ff}#criticalPanel_cdc{border-color:#99f6e4;background:#f0fdfa}.performance-fields-group{min-width:0}\n\n:root{--app-header-height:150px;--app-toolbar-height:90px;--app-nav-height:80px}\n.app-header{position:sticky;top:0;z-index:60;box-shadow:0 4px 14px rgba(15,23,42,.12)}.app-toolbar{position:sticky;top:var(--app-header-height);z-index:50;background:#fff!important;box-shadow:0 5px 16px rgba(15,23,42,.06)}.directory{position:sticky;top:calc(var(--app-header-height) + var(--app-toolbar-height) + 8px);z-index:40}\nsection,.maintenance-panel{scroll-margin-top:calc(var(--app-header-height) + var(--app-toolbar-height) + var(--app-nav-height) + 28px)!important}\n.logic-note{border:1px solid #e2e8f0;border-radius:10px;background:#f8fafc;padding:10px 14px;margin:12px 0 18px}.logic-note>summary{font-size:13px}.logic-note[open]>summary{margin-bottom:10px}.logic-note p{margin-bottom:0!important}.app-toolbar .logic-note{padding:0;margin:4px 0 0;border:0;background:transparent}.app-toolbar .logic-note>summary{font-size:12px}.app-toolbar .logic-note p{font-size:12px}\n@media(min-width:1600px){.directory{position:fixed;left:18px;top:calc(var(--app-header-height) + var(--app-toolbar-height) + 16px);width:min(180px,calc((100vw - 1280px)/2 - 36px));max-height:calc(100vh - var(--app-header-height) - var(--app-toolbar-height) - 32px);overflow:auto}}\n\n/* Leave at least 16px between the message and the top of the fixed return button. */\n#toast{bottom:76px;max-width:min(500px,calc(100vw - 48px));box-sizing:border-box;z-index:70;overflow-y:auto}\n</style></head><body id="top"><header class="app-header bg-[#0058a3] text-white px-6 py-7"><div class="max-w-7xl mx-auto flex flex-wrap gap-5 items-center justify-between"><div><span class="text-xs font-bold tracking-widest text-yellow-300">OPERATIONS • TJ · MAINTENANCE</span><h1 class="text-3xl font-bold mt-1">DC / CDC 数据维护</h1><p class="text-blue-100 text-sm mt-2">每日出勤填写 · 每周信息更新 · 历史库存补录 · 人工记录查询</p></div><div class="flex flex-wrap gap-3 items-center"><a class="page-link" href="/dashboard" target="_self">打开展示看板</a><button onclick="connect()">同步页面</button><button id="refresh" onclick="refreshSQL()">刷新 SQL</button></div></div></header><main class="max-w-7xl mx-auto p-4 md:p-7"><div class="card app-toolbar flex flex-wrap gap-4 items-center"><div><p id="time" class="text-sm text-slate-500">连接中…</p><p class="muted">与展示看板使用同一SQLite数据库；保存后，看板在下次页面同步时显示更新值。自动同步不会覆盖未保存输入。</p></div><button class="ml-auto" onclick="showAllMaintenance()">显示全部维护模块</button></div><div id="error" class="hidden p-4 mb-5 rounded-xl bg-red-50 text-red-700"></div><div id="status" class="card"></div><div class="maintenance-note mb-5">本页集中提供填写、补录和人工录入与修改记录；展示看板不再显示这些功能。数据保存、版本冲突检查及历史记录规则保持不变。页面分流不等同于登录认证或角色权限控制，请仅在受控内网使用。</div><nav class="directory flex flex-wrap gap-3 mb-6 text-sm"><strong class="w-full">维护目录 / 快速跳转</strong><a href="#attendanceMaintenance" onclick="jumpMaintenance(\'attendanceMaintenance\')">每日出勤更新</a><a href="#placementMaintenance" onclick="jumpMaintenance(\'placementMaintenance\')">每周人员安置</a><a href="#qualityMaintenance" onclick="jumpMaintenance(\'qualityMaintenance\')">每周质量与安全</a><a href="#performanceMaintenance" onclick="jumpMaintenance(\'performanceMaintenance\')">每周 Operation performance</a><a href="#snapshotMaintenance" onclick="jumpMaintenance(\'snapshotMaintenance\')">历史周末库存人工补录</a><a href="#criticalMaintenance" onclick="jumpMaintenance(\'criticalMaintenance\')">关键业务数据上传</a><a href="#forecastMaintenance" onclick="jumpMaintenance(\'forecastMaintenance\')">预测更新上传</a><a href="#auditSection" onclick="jumpMaintenance(\'auditSection\')">人工录入与修改记录</a><button onclick="showAllMaintenance()">显示全部</button></nav><section class="card maintenance-panel" id="attendanceMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>每日出勤更新</h2><button onclick="onlyMaintenance(\'attendanceMaintenance\')">仅看本模块</button></div><p class="muted mb-3">三项出勤按日期分别保存。旧版每周出勤历史保留，但不自动转换为每日出勤。</p><details id="dailyInput"><summary>更新某日人员出勤信息</summary><div id="attendanceForms" class="grid md:grid-cols-3 gap-4"></div></details><details class="xlsx-import-box"><summary>Excel模板批量上传更新</summary><div id="xlsxPanel_attendance" class="form-panel"><p class="muted mb-3">每行对应一个完整业务记录。先下载本模块模板，填写后上传校验；校验通过再确认导入。已有记录须保留版本号，任一行错误或冲突整批不写入。人工表单继续可用。</p><div class="flex flex-wrap items-center gap-3 mb-4"><button type="button" onclick="downloadTemplate(\'attendance\',false,this)">下载空白模板 (.xlsx)</button><button type="button" onclick="downloadTemplate(\'attendance\',true,this)">下载现有数据模板 (.xlsx)</button><span class="muted">现有数据模板按上方所选更新日期／周生成</span></div><div class="flex flex-wrap items-center gap-3"><input id="xlsxFile_attendance" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onchange="excelFileChanged(\'attendance\')"><button id="xlsxPreview_attendance" type="button" onclick="previewExcelImport(\'attendance\')">上传并校验预览</button><button id="xlsxConfirm_attendance" type="button" disabled onclick="confirmExcelImport(\'attendance\')">确认导入</button><button type="button" onclick="cancelExcelImport(\'attendance\')">清空预览</button></div><p id="xlsxStatus_attendance" class="muted mt-3">支持.xlsx，文件不超过5MB，每次最多2000行；确认预览有效期15分钟。</p><div id="xlsxResults_attendance" class="scroll mt-3"></div></div></details></section><section class="card maintenance-panel" id="placementMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>每周人员安置</h2><button onclick="onlyMaintenance(\'placementMaintenance\')">仅看本模块</button></div><details id="placementInput"><summary>填写 / 更新每周信息</summary><div id="placementForm"></div></details><details class="xlsx-import-box"><summary>Excel模板批量上传更新</summary><div id="xlsxPanel_placement" class="form-panel"><p class="muted mb-3">每行对应一个完整业务记录。先下载本模块模板，填写后上传校验；校验通过再确认导入。已有记录须保留版本号，任一行错误或冲突整批不写入。人工表单继续可用。</p><div class="flex flex-wrap items-center gap-3 mb-4"><button type="button" onclick="downloadTemplate(\'placement\',false,this)">下载空白模板 (.xlsx)</button><button type="button" onclick="downloadTemplate(\'placement\',true,this)">下载现有数据模板 (.xlsx)</button><span class="muted">现有数据模板按上方所选更新日期／周生成</span></div><div class="flex flex-wrap items-center gap-3"><input id="xlsxFile_placement" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onchange="excelFileChanged(\'placement\')"><button id="xlsxPreview_placement" type="button" onclick="previewExcelImport(\'placement\')">上传并校验预览</button><button id="xlsxConfirm_placement" type="button" disabled onclick="confirmExcelImport(\'placement\')">确认导入</button><button type="button" onclick="cancelExcelImport(\'placement\')">清空预览</button></div><p id="xlsxStatus_placement" class="muted mt-3">支持.xlsx，文件不超过5MB，每次最多2000行；确认预览有效期15分钟。</p><div id="xlsxResults_placement" class="scroll mt-3"></div></div></details></section><section class="card maintenance-panel" id="qualityMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>每周质量与安全</h2><button onclick="onlyMaintenance(\'qualityMaintenance\')">仅看本模块</button></div><p class="muted mb-3">百分数直接输入，例如0.02代表0.02%。质量指标及目标口径与展示看板一致。</p><div class="maintenance-note mb-4">DC质量、CDC质量、安全各自选择更新周和更新人员，仅保存本组字段；其他组数据、人员与未保存输入不受影响。</div><details id="qualityInput"><summary>填写 / 更新每周信息</summary><div id="qualityForm"></div></details><details class="xlsx-import-box"><summary>Excel模板批量上传更新</summary><div id="xlsxPanel_quality" class="form-panel"><p class="muted mb-3">每行对应一个完整业务记录。先下载本模块模板，填写后上传校验；校验通过再确认导入。已有记录须保留版本号，任一行错误或冲突整批不写入。人工表单继续可用。</p><div class="flex flex-wrap items-center gap-3 mb-4"><button type="button" onclick="downloadTemplate(\'quality\',false,this)">下载空白模板 (.xlsx)</button><button type="button" onclick="downloadTemplate(\'quality\',true,this)">下载现有数据模板 (.xlsx)</button><span class="muted">质量安全模板仍按整周7字段保存；现有数据模板覆盖三组所选周的最小至最大周范围</span></div><div class="flex flex-wrap items-center gap-3"><input id="xlsxFile_quality" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onchange="excelFileChanged(\'quality\')"><button id="xlsxPreview_quality" type="button" onclick="previewExcelImport(\'quality\')">上传并校验预览</button><button id="xlsxConfirm_quality" type="button" disabled onclick="confirmExcelImport(\'quality\')">确认导入</button><button type="button" onclick="cancelExcelImport(\'quality\')">清空预览</button></div><p id="xlsxStatus_quality" class="muted mt-3">支持.xlsx，文件不超过5MB，每次最多2000行；确认预览有效期15分钟。</p><div id="xlsxResults_quality" class="scroll mt-3"></div></div></details></section><section class="card maintenance-panel" id="performanceMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>每周 Operation performance</h2><button onclick="onlyMaintenance(\'performanceMaintenance\')">仅看本模块</button></div><p class="muted mb-3">每周效率值及Goal口径与展示看板一致。</p><div class="maintenance-note mb-4">DC效率与CDC效率各自选择更新周和更新人员，只保存本组字段；另一组数据、人员和未保存输入不受影响。</div><details id="performanceInput"><summary>填写 / 更新每周信息</summary><div id="performanceForm"></div></details><details class="xlsx-import-box"><summary>Excel模板批量上传更新</summary><div id="xlsxPanel_performance" class="form-panel"><p class="muted mb-3">每行对应一个完整业务记录。先下载本模块模板，填写后上传校验；校验通过再确认导入。已有记录须保留版本号，任一行错误或冲突整批不写入。人工表单继续可用。</p><div class="flex flex-wrap items-center gap-3 mb-4"><button type="button" onclick="downloadTemplate(\'performance\',false,this)">下载空白模板 (.xlsx)</button><button type="button" onclick="downloadTemplate(\'performance\',true,this)">下载现有数据模板 (.xlsx)</button><span class="muted">整周5字段模板保留；现有数据覆盖两效率组所选周的最小至最大周范围</span></div><div class="flex flex-wrap items-center gap-3"><input id="xlsxFile_performance" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onchange="excelFileChanged(\'performance\')"><button id="xlsxPreview_performance" type="button" onclick="previewExcelImport(\'performance\')">上传并校验预览</button><button id="xlsxConfirm_performance" type="button" disabled onclick="confirmExcelImport(\'performance\')">确认导入</button><button type="button" onclick="cancelExcelImport(\'performance\')">清空预览</button></div><p id="xlsxStatus_performance" class="muted mt-3">支持.xlsx，文件不超过5MB，每次最多2000行；确认预览有效期15分钟。</p><div id="xlsxResults_performance" class="scroll mt-3"></div></div></details></section><section class="card maintenance-panel" id="snapshotMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>历史周末库存人工补录</h2><button onclick="onlyMaintenance(\'snapshotMaintenance\')">仅看本模块</button></div><p class="muted mb-3">仅补录已过对应周周日20:00的历史周；不能覆盖已有自动采集快照。</p><details id="snapshotInput"><summary>对历史未抓取到周末库存快照的周进行人工更新</summary><div id="snapshotForm"></div></details><details class="xlsx-import-box"><summary>Excel模板批量上传更新</summary><div id="xlsxPanel_snapshot" class="form-panel"><p class="muted mb-3">每行对应一个完整业务记录。先下载本模块模板，填写后上传校验；校验通过再确认导入。已有记录须保留版本号，任一行错误或冲突整批不写入。人工表单继续可用。</p><div class="flex flex-wrap items-center gap-3 mb-4"><button type="button" onclick="downloadTemplate(\'snapshot\',false,this)">下载空白模板 (.xlsx)</button><button type="button" onclick="downloadTemplate(\'snapshot\',true,this)">下载现有数据模板 (.xlsx)</button><span class="muted">现有数据模板按上方所选更新日期／周生成</span></div><div class="flex flex-wrap items-center gap-3"><input id="xlsxFile_snapshot" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onchange="excelFileChanged(\'snapshot\')"><button id="xlsxPreview_snapshot" type="button" onclick="previewExcelImport(\'snapshot\')">上传并校验预览</button><button id="xlsxConfirm_snapshot" type="button" disabled onclick="confirmExcelImport(\'snapshot\')">确认导入</button><button type="button" onclick="cancelExcelImport(\'snapshot\')">清空预览</button></div><p id="xlsxStatus_snapshot" class="muted mt-3">支持.xlsx，文件不超过5MB，每次最多2000行；确认预览有效期15分钟。</p><div id="xlsxResults_snapshot" class="scroll mt-3"></div></div></details></section><section class="card maintenance-panel" id="criticalMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>关键业务数据上传</h2><button onclick="onlyMaintenance(\'criticalMaintenance\')">仅看本模块</button></div><div class="maintenance-note mb-4">上传原始FY27周运营报表，自动更新本工具对应周的质量安全和操作绩效（SQLite），不向Oracle写入。只更新有有效数值的指定指标；空值、公式无缓存、Excel错误值会跳过并保留原数据。DC、CDC及Safety等未涉及字段不互相覆盖。</div><div class="form-panel mb-4" id="criticalConnectionPanel"><div class="maintenance-note mb-4" id="criticalAutoPanel"><h3 class="font-bold mb-2">自动连接更新：每周一北京时间08:45</h3><p class="muted">由运行Python进程的账号从共享目录读取DC和CDC两份报表，沿用原指标映射、公式缓存及有效值规则。使用FY27起始2026年第36周，不依赖网页是否打开或网页当前输入设置。成功后同一任务周不重复执行；失败后约5分钟重试，仅限周一当天。周一08:45后启动可补执行一次。</p><p class="muted mt-2">请保持程序运行、电脑不休眠，并确保运行账号可读取共享文件。请先在Excel重新计算并保存报表；自动任务不会覆盖Safety数据或未涉及指标。</p><p id="criticalAutoStatus" class="muted mt-3">正在读取自动任务状态…</p><details id="criticalAutoHistoryDetails" ontoggle="criticalAutoHistoryToggle()"><summary>查看自动连接更新记录</summary><button class="my-3" type="button" onclick="refreshCriticalAutoStatus()">刷新自动任务记录</button><button id="criticalAutoHistoryRangeButton" class="my-3 ml-2 history-range-toggle" type="button" onclick="toggleCriticalAutoHistoryRange()">显示历史记录</button><p id="criticalAutoHistoryHint" class="muted"></p><div id="criticalAutoHistoryResults" class="scroll"></div></details></div><div class="flex flex-wrap gap-4 items-end"><div class="flex-1 min-w-[220px]"><label>连接更新人员姓名</label><input id="criticalConnectionEditor" maxlength="80" placeholder="填写本次更新人员姓名"></div><button id="criticalConnectionButton" onclick="updateCriticalByConnection()">通过连接更新</button></div><p class="muted mt-3">同时检索并更新DC、CDC两份报表，使用下方的报表首年／首周设置。共享文件由运行Python脚本的电脑／服务器读取，不是由浏览器读取；需要该进程账号具备读取权限。请先在Excel计算并保存共享报表。</p><p class="muted mt-2">读取目录：<code id="criticalReportDirectory" class="break-all">\\\\DSCN012-FS0001.ikea.com\\Common_E\\DSAP DC CDC Tianjin\\20. Weekly Operation Meeting\\FY27</code></p><p class="muted mt-2">Linux／Docker部署时，请先挂载该共享目录，并设置环境变量CRITICAL_REPORT_DIR为挂载路径。</p><p id="criticalConnectionStatus" class="muted mt-3">点击后读取两份已保存文件、校验后在同一事务中更新；任一文件读取或校验失败，两类数据均不更新。</p><div id="criticalConnectionResults" class="scroll mt-3"></div></div><div class="grid md:grid-cols-2 gap-4 mb-4"><div><label>报表首周年份（FY27样例为2026）</label><input id="criticalStartYear" type="number" min="1900" max="9998" step="1" value="2026" oninput="criticalSettingsChanged()"></div><div><label>报表首周周数（FY27样例为36）</label><input id="criticalStartWeek" type="number" min="1" max="53" step="1" value="36" oninput="criticalSettingsChanged()"></div></div><p class="muted mb-4">从工作表A列第3行读取周数并按顺序推算年份；2026年第53周后第1周为2027年第1周。只读取周区段，不导入WK-YTD及月度汇总。</p><details class="xlsx-import-box"><summary>DC关键业务数据</summary><div id="criticalPanel_dc" class="form-panel"><p class="muted mb-3">DCTJ Weekly Operation Report FY27.xlsx：Adaptations!L → DC Gross Inv Diff %；P → DC Gross Internal Damages；Hours!V → DC Full Pallet Efficiency。</p><p class="muted mb-3">库存差异按源报表比例值×100转为看板百分数，例如源值0.0002写入0.02%。请先在Excel重新计算并保存，程序不会自行计算公式。</p><div class="grid md:grid-cols-2 gap-4 mb-4"><div><label>更新人员姓名</label><input id="criticalEditor_dc" maxlength="80" oninput="criticalInputChanged(\'dc\')"></div><div><label>上传原始周运营报表（.xlsx，最多5MB）</label><input id="criticalFile_dc" type="file" accept=".xlsx" onchange="criticalInputChanged(\'dc\')"></div></div><div class="flex flex-wrap gap-3"><button id="criticalPreview_dc" onclick="previewCriticalUpload(\'dc\')">上传并校验预览</button><button id="criticalConfirm_dc" disabled onclick="confirmCriticalUpload(\'dc\')">确认更新</button><button onclick="cancelCriticalUpload(\'dc\')">清空预览</button></div><p id="criticalStatus_dc" class="muted my-3">尚未上传。预览不写入数据；有效期15分钟，确认时再次检查待更新指标。</p><div id="criticalResults_dc" class="scroll"></div></div></details><details class="xlsx-import-box"><summary>CDC关键业务数据</summary><div id="criticalPanel_cdc" class="form-panel"><p class="muted mb-3">CDCTJ Weekly Operation Report FY27.xlsx：Adaptations!P/S → CDC质量；Hours!Z/AA/AB/AD → Goods in / Picking Truck / Picking Parcel / Packing Parcel。</p><div class="rounded-xl bg-amber-50 text-amber-900 p-3 text-sm mb-3">映射核对：附件Hours!AD2实际为Packing Parcel Productivity，按Packing Parcel导入；AB为Picking Parcel，两者不互相覆盖。</div><p class="muted mb-3">库存差异按源报表比例值×100转为看板百分数，例如源值0.0002写入0.02%。请先在Excel重新计算并保存，程序不会自行计算公式。</p><div class="grid md:grid-cols-2 gap-4 mb-4"><div><label>更新人员姓名</label><input id="criticalEditor_cdc" maxlength="80" oninput="criticalInputChanged(\'cdc\')"></div><div><label>上传原始周运营报表（.xlsx，最多5MB）</label><input id="criticalFile_cdc" type="file" accept=".xlsx" onchange="criticalInputChanged(\'cdc\')"></div></div><div class="flex flex-wrap gap-3"><button id="criticalPreview_cdc" onclick="previewCriticalUpload(\'cdc\')">上传并校验预览</button><button id="criticalConfirm_cdc" disabled onclick="confirmCriticalUpload(\'cdc\')">确认更新</button><button onclick="cancelCriticalUpload(\'cdc\')">清空预览</button></div><p id="criticalStatus_cdc" class="muted my-3">尚未上传。预览不写入数据；有效期15分钟，确认时再次检查待更新指标。</p><div id="criticalResults_cdc" class="scroll"></div></div></details><details id="criticalHistoryDetails" ontoggle="criticalHistoryToggle()"><summary>关键业务数据上传记录</summary><button class="my-3" onclick="refreshCriticalHistory()">刷新上传记录</button><p id="criticalHistoryHint" class="muted"></p><div id="criticalHistoryResults" class="scroll"></div></details></section><section class="card maintenance-panel" id="forecastMaintenance"><div class="flex flex-wrap gap-3 justify-between items-center"><h2>预测更新上传</h2><button onclick="onlyMaintenance(\'forecastMaintenance\')">仅看本模块</button></div><div class="rounded-xl bg-red-50 text-red-800 border border-red-200 p-4 text-sm mb-4"><strong>此入口直接更新Oracle：SHABO1.FORECAST。</strong>确认后清空原表全部预测行，再插入上传文件全部有效行；不在文件中的周也会被删除。仅由授权维护人员操作。先预览、备份，再确认；本功能不改变历史库存快照及其冻结预测值。</div><details class="xlsx-import-box"><summary>预测模板上传与整表替换</summary><div id="forecastUploadPanel" class="form-panel"><div class="flex flex-wrap gap-3 items-center mb-4"><button onclick="downloadForecastTemplate(false,this)">下载预测空白模板 (.xlsx)</button><button onclick="downloadForecastTemplate(true,this)">下载Oracle当前预测 (.xlsx)</button><span class="muted">兼容附件Forecast.xlsx的8列，表头尾部空格自动去除</span></div><div class="grid md:grid-cols-2 gap-4 mb-4"><div><label>更新人员姓名</label><input id="forecastEditor" maxlength="80" required oninput="forecastInputChanged()"></div><div><label>上传预测文件（.xlsx，最多5MB／2000行）</label><input id="forecastFile" type="file" accept=".xlsx" onchange="forecastInputChanged()"></div></div><div class="flex flex-wrap gap-3 items-center"><button id="forecastPreviewButton" onclick="previewForecastUpload()">上传并校验预览</button><button id="forecastBackupButton" disabled onclick="downloadForecastBackup(null,this)">下载替换前备份 (.xlsx)</button><button onclick="cancelForecastUpload()">清空预览</button></div><p id="forecastUploadStatus" class="muted my-3">预览不会修改Oracle；确认有效期15分钟。模板8字段必填，周数不能重复，不支持公式。</p><div id="forecastResults" class="scroll mb-4"></div><div class="rounded-xl bg-amber-50 p-4 border border-amber-200"><label class="flex items-center gap-3"><input id="forecastAcknowledge" type="checkbox" style="width:auto" onchange="forecastConfirmState()"><span>我理解：本文件将全量覆盖SHABO1.FORECAST，未包含的周会被删除</span></label><label class="mt-3">确认目标表：请输入 SHABO1.FORECAST</label><input id="forecastConfirmation" placeholder="SHABO1.FORECAST" oninput="forecastConfirmState()"><button id="forecastConfirmButton" class="mt-3" disabled onclick="confirmForecastUpload()">确认清空并写入新预测</button></div></div></details><details id="forecastHistoryDetails" ontoggle="forecastHistoryToggle()"><summary>预测更新记录与替换前备份</summary><button class="my-3" onclick="refreshForecastHistory()">刷新预测更新记录</button><p id="forecastHistoryHint" class="muted"></p><div id="forecastHistoryResults" class="scroll"></div></details></section><section class="card" id="auditSection"><h2>人工录入与修改记录</h2><div class="rounded-xl bg-blue-50 text-blue-900 p-4 text-sm mb-4">以下三类记录为并列分类，并非汇总表与明细表。仅记录成功的人工保存，不包含SQL刷新和自动库存快照。业务日期／周表示数据归属；更新时间表示实际保存时间。姓名由用户自行填写，不代表经登录认证的身份。</div><p class="muted mb-4">各类ID独立编号，版本号按对应业务记录递增；值未变化的成功保存也保留版本。筛选独立于六个看板模块，修改前值来自同一业务记录的上一个历史版本。</p><details class="audit-group" id="audGroup_weekly" ontoggle="auditToggle(\'weekly\')"><summary>每周信息更新记录<span id="audSummary_weekly" class="badge ml-2">展开查询</span></summary><div class="range-controls"><div><label>业务起始周</label><input id="audFrom_weekly" type="week"></div><div><label>业务截止周</label><input id="audTo_weekly" type="week"></div><div><label>更新时间起始（北京时间）</label><input id="audUpdatedFrom_weekly" type="date"></div><div><label>更新时间截止（北京时间）</label><input id="audUpdatedTo_weekly" type="date"></div><div><label>更新人员姓名（包含匹配）</label><input id="audEditor_weekly" maxlength="80" placeholder="可留空"></div><div><label>模块／类别</label><select id="audSection_weekly"><option value="">全部</option><option value="placement">人员安置</option><option value="quality">质量与安全</option><option value="performance">操作绩效</option><option value="headcount">旧版每周出勤（历史保留）</option></select></div><div><label>每页条数</label><select id="audSize_weekly"><option>10</option><option selected>20</option><option>50</option><option>100</option></select></div><button onclick="applyAudit(\'weekly\')">查看</button><button onclick="resetAudit(\'weekly\')">恢复默认范围</button><button onclick="allAudit(\'weekly\')">查看全部历史</button></div><p id="audHint_weekly" class="muted mb-3"></p><div id="audError_weekly" class="text-red-700 text-sm mb-3"></div><div id="audResults_weekly" class="scroll"></div><div class="flex flex-wrap gap-3 items-center mt-4"><button id="audPrev_weekly" onclick="auditMove(\'weekly\',-1)">上一页</button><span id="audPage_weekly" class="muted">尚未查询</span><button id="audNext_weekly" onclick="auditMove(\'weekly\',1)">下一页</button></div></details><details class="audit-group" id="audGroup_attendance" ontoggle="auditToggle(\'attendance\')"><summary>每日出勤更新记录<span id="audSummary_attendance" class="badge ml-2">展开查询</span></summary><div class="range-controls"><div><label>业务起始日期</label><input id="audFrom_attendance" type="date"></div><div><label>业务截止日期</label><input id="audTo_attendance" type="date"></div><div><label>更新时间起始（北京时间）</label><input id="audUpdatedFrom_attendance" type="date"></div><div><label>更新时间截止（北京时间）</label><input id="audUpdatedTo_attendance" type="date"></div><div><label>更新人员姓名（包含匹配）</label><input id="audEditor_attendance" maxlength="80" placeholder="可留空"></div><div><label>模块／类别</label><select id="audSection_attendance"><option value="">全部</option><option value="dc_truck">DC&Truck每日出勤</option><option value="parcel_ikea">Parcel IKEA每日出勤</option><option value="parcel_esp">Parcel ESP每日出勤</option></select></div><div><label>每页条数</label><select id="audSize_attendance"><option>10</option><option selected>20</option><option>50</option><option>100</option></select></div><button onclick="applyAudit(\'attendance\')">查看</button><button onclick="resetAudit(\'attendance\')">恢复默认范围</button><button onclick="allAudit(\'attendance\')">查看全部历史</button></div><p id="audHint_attendance" class="muted mb-3"></p><div id="audError_attendance" class="text-red-700 text-sm mb-3"></div><div id="audResults_attendance" class="scroll"></div><div class="flex flex-wrap gap-3 items-center mt-4"><button id="audPrev_attendance" onclick="auditMove(\'attendance\',-1)">上一页</button><span id="audPage_attendance" class="muted">尚未查询</span><button id="audNext_attendance" onclick="auditMove(\'attendance\',1)">下一页</button></div></details><details class="audit-group" id="audGroup_snapshot" ontoggle="auditToggle(\'snapshot\')"><summary>历史周末库存人工更新记录<span id="audSummary_snapshot" class="badge ml-2">展开查询</span></summary><div class="range-controls"><div><label>业务起始周</label><input id="audFrom_snapshot" type="week"></div><div><label>业务截止周</label><input id="audTo_snapshot" type="week"></div><div><label>更新时间起始（北京时间）</label><input id="audUpdatedFrom_snapshot" type="date"></div><div><label>更新时间截止（北京时间）</label><input id="audUpdatedTo_snapshot" type="date"></div><div><label>更新人员姓名（包含匹配）</label><input id="audEditor_snapshot" maxlength="80" placeholder="可留空"></div><div><label>每页条数</label><select id="audSize_snapshot"><option>10</option><option selected>20</option><option>50</option><option>100</option></select></div><button onclick="applyAudit(\'snapshot\')">查看</button><button onclick="resetAudit(\'snapshot\')">恢复默认范围</button><button onclick="allAudit(\'snapshot\')">查看全部历史</button></div><p id="audHint_snapshot" class="muted mb-3"></p><div id="audError_snapshot" class="text-red-700 text-sm mb-3"></div><div id="audResults_snapshot" class="scroll"></div><div class="flex flex-wrap gap-3 items-center mt-4"><button id="audPrev_snapshot" onclick="auditMove(\'snapshot\',-1)">上一页</button><span id="audPage_snapshot" class="muted">尚未查询</span><button id="audNext_snapshot" onclick="auditMove(\'snapshot\',1)">下一页</button></div></details></section><footer class="text-center text-sm text-slate-500 py-5">与展示看板共用历史数据 · 无页面访问认证，仅限受控内网 · 请定期备份数据目录</footer></main><div id="toast"></div><button class="back-top" onclick="window.scrollTo({top:0,behavior:\'smooth\'})">↑ 目录 / 顶部</button><script>let S=null,formStates={},dirtySections=new Set(),initialized=false;\nconst $=id=>document.getElementById(id),esc=x=>String(x??\'\').replace(/[&<>"\']/g,c=>({\'&\':\'&amp;\',\'<\':\'&lt;\',\'>\':\'&gt;\',\'"\':\'&quot;\',"\'":\'&#39;\'}[c])),key=x=>x.toLowerCase(),val=x=>x==null?\'—\':Number(x).toLocaleString(\'zh-CN\',{maximumFractionDigits:2});\nconst attendanceFields=[[\'dc_truck\',\'DC&truck Onboard headcount更新\'],[\'parcel_ikea\',\'Parcel-Onboard headcount - IKEA更新\'],[\'parcel_esp\',\'Parcel-Onboard headcount - ESP更新\']];\nconst stockKeys=[[\'DC_Stock\',\'DC Stock m³\'],[\'MFU_Total_Stock\',\'CDC Total Stock m³\'],[\'MFU_Stock_Truck\',\'CDC Truck Stock m³\'],[\'MFU_Stock_Parcel\',\'CDC Parcel Stock m³\'],[\'blocked_m3\',\'CDC blocked article m³\'],[\'blocked_qty\',\'CDC blocked article 货号数\']];\nconst auditKinds=[\'weekly\',\'attendance\',\'snapshot\'],auditUi={};\nfunction bjTime(value){if(!value)return \'—\';let raw=String(value).trim(),d=new Date(raw);if(Number.isNaN(+d))return raw.replace(\'T\',\' \').replace(/(?:\\.\\d+)?(?:\\+08:00|Z)$/,\'\');let parts=new Intl.DateTimeFormat(\'en-GB\',{timeZone:\'Asia/Shanghai\',year:\'numeric\',month:\'2-digit\',day:\'2-digit\',hour:\'2-digit\',minute:\'2-digit\',second:\'2-digit\',hourCycle:\'h23\'}).formatToParts(d);let p=Object.fromEntries(parts.map(x=>[x.type,x.value]));return `${p.year}-${p.month}-${p.day} ${p.hour}:${p.minute}:${p.second}`}\n\nfunction positionMaintenanceToast(){let toast=$(\'toast\');if(!toast)return;let button=document.querySelector?.(\'.back-top\'),height=button?.getBoundingClientRect?.().height||40,bottom=20;if(button&&window.getComputedStyle){let parsed=parseFloat(window.getComputedStyle(button).bottom);if(Number.isFinite(parsed))bottom=parsed}let clearance=bottom+height+16;toast.style.bottom=clearance+\'px\';let viewport=window.innerHeight||document.documentElement?.clientHeight||0;if(viewport)toast.style.maxHeight=Math.max(80,viewport-clearance-16)+\'px\';toast.style.overflowY=\'auto\'}\nfunction initMaintenanceToastPosition(){positionMaintenanceToast();window.addEventListener?.(\'resize\',positionMaintenanceToast);document.fonts?.ready?.then(positionMaintenanceToast)}\n\nfunction toast(msg){positionMaintenanceToast();$(\'toast\').textContent=msg;$(\'toast\').style.display=\'block\';setTimeout(()=>$(\'toast\').style.display=\'none\',7000)}\n\nfunction displayUiText(value){return String(value??\'\').replace(/MFU/gi,\'CDC\')}\nfunction translateDisplayedAliases(root){if(!root)return;let change=node=>{let parent=node.parentElement;if(parent?.closest(\'script,style,noscript,textarea,[contenteditable=true]\'))return;let text=node.nodeValue;if(text&&/MFU/i.test(text))node.nodeValue=displayUiText(text)};if(root.nodeType===3){change(root);return}if(root.nodeType!==1||root.matches?.(\'script,style,noscript,textarea\'))return;if(document.createTreeWalker){let walker=document.createTreeWalker(root,4),node;while((node=walker.nextNode()))change(node)}let elements=[root,...Array.from(root.querySelectorAll?.(\'[title],[placeholder],[aria-label],[alt]\')||[])];for(let el of elements)for(let attr of [\'title\',\'placeholder\',\'aria-label\',\'alt\']){let value=el.getAttribute?.(attr);if(value&&/MFU/i.test(value))el.setAttribute(attr,displayUiText(value))}}\nfunction initDisplayAliases(){if(!document.body)return;translateDisplayedAliases(document.body);if(window.MutationObserver){let observer=new window.MutationObserver(records=>{for(let record of records)if(record.type===\'characterData\')translateDisplayedAliases(record.target);else if(record.type===\'attributes\')translateDisplayedAliases(record.target);else for(let node of record.addedNodes)translateDisplayedAliases(node)});observer.observe(document.body,{childList:true,subtree:true,characterData:true,attributes:true,attributeFilter:[\'title\',\'placeholder\',\'aria-label\',\'alt\']})}}\n\nfunction table(headers,rows){return \'<div class="table-scroll"><table><thead><tr>\'+headers.map(h=>\'<th>\'+esc(displayUiText(h))+\'</th>\').join(\'\')+\'</tr></thead><tbody>\'+rows.map(r=>\'<tr>\'+r.map(v=>\'<td>\'+v+\'</td>\').join(\'\')+\'</tr>\').join(\'\')+\'</tbody></table></div>\'+(rows.length?\'\':\'<p class="muted p-3">此查看范围暂无记录</p>\')}\nasync function api(path,p){let r=await fetch(path,{method:p?\'POST\':\'GET\',headers:{\'Content-Type\':\'application/json\',\'X-Requested-With\':\'dashboard\'},body:p?JSON.stringify(p):undefined});let j=await r.json();if(!r.ok)throw Error(j.error||\'请求失败\');return j}\nfunction addDays(d,n){let x=new Date(d+\'T00:00:00Z\');x.setUTCDate(x.getUTCDate()+n);return x.toISOString().slice(0,10)}\nfunction isoWeek(d){let x=new Date(d+\'T00:00:00Z\');x.setUTCDate(x.getUTCDate()+4-(x.getUTCDay()||7));let y=x.getUTCFullYear(),st=new Date(Date.UTC(y,0,1));return y+\'-W\'+String(Math.ceil(((x-st)/86400000+1)/7)).padStart(2,\'0\')}\nfunction days(w){let y=Number(w.slice(0,4)),n=Number(w.slice(-2)),x=new Date(Date.UTC(y,0,4));x.setUTCDate(x.getUTCDate()-(x.getUTCDay()||7)+1+(n-1)*7);return Array.from({length:7},(_,i)=>new Date(+x+i*86400000).toISOString().slice(0,10))}\nfunction validWeek(w){return /^\\d{4}-W\\d{2}$/.test(w)&&isoWeek(days(w)[0])===w}\nfunction weeksBetween(a,b){let out=[],end=days(b)[0];for(let d=days(a)[0];d<=end;d=addDays(d,7)){out.push(isoWeek(d));if(out.length>520)throw Error(\'最多查看520周\')}return out}\nfunction defaultRange(sec){let monday=days(S.week)[0];return sec===\'daily\'?[addDays(S.today,-6),S.today]:[isoWeek(addDays(monday,-28)),S.week]}\nfunction sum(v){return v.length&&v.every(x=>x!=null)?v.reduce((a,b)=>a+Number(b),0):null}\n\nfunction markDirty(id){dirtySections.add(id)}\nfunction fieldHtml(sec,f){return \'<div\'+(sec===\'placement\'?\' class="md:col-span-3"\':\'\')+\'><label>\'+esc(f[2])+(f[3]!=null?\' · Goal \'+f[3]+(f[4]===\'percent\'?\'%\':\'\'):\'\')+\'</label>\'+(f[4]===\'text\'?\'<textarea class="w-full" id="field_\'+f[1]+\'" maxlength="4000" oninput="markDirty(\\\'\'+sec+\'\\\')"></textarea>\':\'<input id="field_\'+f[1]+\'" type="number" min="0" \'+(f[4]===\'percent\'?\'max="100"\':\'\')+\' step="\'+(f[4]===\'count\'?\'1\':\'any\')+\'" placeholder="未填写" oninput="markDirty(\\\'\'+sec+\'\\\')">\')+\'</div>\'}\nfunction buildForms(){let lastWeek=isoWeek(addDays(days(S.week)[0],-7));$(\'attendanceForms\').innerHTML=attendanceFields.map(([cat,label])=>\'<div class="form-panel" id="form_att_\'+cat+\'"><h3 class="font-bold mb-4">\'+esc(label)+\'</h3><label>更新日期</label><input id="attDate_\'+cat+\'" type="date" value="\'+addDays(S.today,-1)+\'" onchange="changePeriod(\\\'att_\'+cat+\'\\\')"><label class="mt-3">该日人数</label><input id="attValue_\'+cat+\'" type="number" min="0" step="1" required oninput="markDirty(\\\'att_\'+cat+\'\\\')"><label class="mt-3">更新人员姓名</label><input id="attEditor_\'+cat+\'" required maxlength="80" oninput="markDirty(\\\'att_\'+cat+\'\\\')"><p id="attMeta_\'+cat+\'" class="muted my-3"></p><div class="flex flex-wrap gap-2"><button id="attSave_\'+cat+\'" onclick="saveAttendance(\\\'\'+cat+\'\\\')">确认更新</button><button onclick="reloadOne(\\\'att_\'+cat+\'\\\')">重新加载</button></div></div>\').join(\'\');for(let [cat] of attendanceFields)loadForm(\'att_\'+cat);for(let sec of [\'placement\']){let fs=S.fields.filter(f=>f[0]===sec);$(sec+\'Form\').innerHTML=\'<div class="form-panel" id="form_\'+sec+\'"><div class="grid md:grid-cols-3 gap-4"><div><label>更新周</label><input id="inputWeek_\'+sec+\'" type="week" value="\'+lastWeek+\'" onchange="changePeriod(\\\'\'+sec+\'\\\')"></div><div><label>更新人员姓名</label><input id="inputEditor_\'+sec+\'" required maxlength="80" oninput="markDirty(\\\'\'+sec+\'\\\')"></div></div><p class="muted mt-3">本页录入周与展示看板的查看范围相互独立；保存后不会改变看板查看范围。</p><div class="grid md:grid-cols-3 gap-4 my-4">\'+weeklyFieldGroups(sec,fs)+\'</div><p id="inputMeta_\'+sec+\'" class="muted my-3"></p><button id="save_\'+sec+\'" onclick="saveWeekly(\\\'\'+sec+\'\\\')">确认更新</button><button class="ml-2" onclick="reloadOne(\\\'\'+sec+\'\\\')">重新加载</button></div>\';loadForm(sec)}buildQualityPartForms();buildPerformancePartForms();}\nfunction periodElement(id){return id.startsWith(\'att_\')?$(\'attDate_\'+id.slice(4)):$(\'inputWeek_\'+id)}\nfunction loadForm(id){if(id===\'performance\'){refreshPerformancePartForms();return}if(id.startsWith(\'performance_\')){loadPerformancePart(id.slice(12));return}if(id===\'quality\'){refreshQualityPartForms();return}if(id.startsWith(\'quality_\')){loadQualityPart(id.slice(8));return}let period=periodElement(id).value;if(!period)return;let att=id.startsWith(\'att_\'),cat=id.slice(4),record=att?S.attendance[period]?.[cat]:S.manual[period]?.[id];formStates[id]={period,revision:record?.revision||0};if(att){$(\'attValue_\'+cat).value=record?.value??\'\';$(\'attEditor_\'+cat).value=record?.editor||localStorage.getItem(\'op_editor_\'+id)||\'\';$(\'attMeta_\'+cat).textContent=record?\'最后更新 \'+record.updated_at+\' · \'+record.editor+\' · 版本 \'+record.revision:\'该日期此项尚未填写；版本0\'}else{for(let f of S.fields.filter(f=>f[0]===id))$(\'field_\'+f[1]).value=id===\'placement\'&&f[1]===\'notes\'&&(record?.data[f[1]]==null||record?.data[f[1]]===\'\')?PLACEMENT_DEFAULT_TEXT:(record?.data[f[1]]??\'\');$(\'inputEditor_\'+id).value=((id===\'quality\'&&record?.editor===\'系统自动归零（周一01:00）\'||id===\'performance\'&&record?.editor===\'系统自动更新（周一08:45）\')?\'\':record?.editor)||localStorage.getItem(\'op_editor_\'+id)||\'\';$(\'inputMeta_\'+id).textContent=record?\'最后更新 \'+record.at+\' · \'+record.editor+\' · 版本 \'+record.revision:\'该周此模块尚未填写；版本0\'}dirtySections.delete(id)}\nasync function changePeriod(id){let previous=formStates[id]?.period,selected=periodElement(id).value;if(dirtySections.has(id)&&!confirm(\'切换录入日期 / 周将放弃该表未保存输入，是否继续？\')){periodElement(id).value=previous;return}if(!selected||(!id.startsWith(\'att_\')&&!validWeek(selected))){periodElement(id).value=previous;toast(\'请选择有效的日期或周\');return}try{S=await api(\'/api/state\');loadForm(id);render()}catch(e){periodElement(id).value=previous;toast(e.message)}}\nasync function reloadOne(id){if(dirtySections.has(id)&&!confirm(\'重新加载将放弃该表未保存输入，是否继续？\'))return;try{S=await api(\'/api/state\');loadForm(id);render()}catch(e){toast(e.message)}}\nfunction setSaving(id,flag){let panel=$(\'form_\'+id);if(panel)panel.querySelectorAll(\'input,textarea,button\').forEach(el=>el.disabled=flag)}\nfunction checkState(id){if(!formStates[id]||periodElement(id).value!==formStates[id].period){toast(\'录入日期 / 周已改变，请重新加载该表后更新\');return false}return true}\nasync function saveAttendance(cat){let id=\'att_\'+cat;if(!checkState(id))return;let n=$(\'attValue_\'+cat),editor=$(\'attEditor_\'+cat);for(let el of [n,editor])if(!el.reportValidity())return;let button=$(\'attSave_\'+cat);setSaving(id,true);try{let result=await api(\'/api/attendance\',{day:formStates[id].period,category:cat,value:Number(n.value),editor:editor.value,revision:formStates[id].revision});formStates[id].revision=result.revision;markAuditChanged(\'attendance\');dirtySections.delete(id);localStorage.setItem(\'op_editor_\'+id,editor.value);toast(\'该日出勤已更新，修改历史已保存\');S=await api(\'/api/state\');render();loadForm(id)}catch(e){toast(e.message)}finally{setSaving(id,false)}}\nasync function saveWeekly(sec){if(!checkState(sec))return;let editor=$(\'inputEditor_\'+sec);if(!editor.reportValidity())return;let data={};for(let f of S.fields.filter(f=>f[0]===sec)){let el=$(\'field_\'+f[1]);if(!el.reportValidity())return;data[f[1]]=f[4]===\'text\'?el.value:el.value===\'\'?null:Number(el.value)}let button=$(\'save_\'+sec);setSaving(sec,true);try{let result=await api(\'/api/manual\',{week:formStates[sec].period,section:sec,editor:editor.value,revision:formStates[sec].revision,data});formStates[sec].revision=result.revision;markAuditChanged(\'weekly\');dirtySections.delete(sec);localStorage.setItem(\'op_editor_\'+sec,editor.value);toast(\'本周信息已更新，修改历史已保存；查看范围保持不变\');S=await api(\'/api/state\');render();loadForm(sec)}catch(e){toast(e.message)}finally{setSaving(sec,false)}}\nfunction buildSnapshotForm(){let defaultWeek=isoWeek(addDays(days(S.week)[0],-7));$(\'snapshotForm\').innerHTML=\'<div class="form-panel" id="form_snapshot"><div class="grid md:grid-cols-3 gap-4"><div><label>更新周</label><input id="snapshotWeek" type="week" value="\'+defaultWeek+\'" onchange="changeSnapshotWeek()"></div><div><label>更新人员姓名</label><input id="snapshotEditor" required maxlength="80" oninput="markDirty(\\\'snapshot\\\')"></div></div><p class="muted mt-3">仅补录已过周日20:00的历史周。已有人工补录可修改；自动采集记录不能覆盖。预测值在首次补录时按已有周预测冻结，补录时间不冒充历史采集时间。</p><div class="grid md:grid-cols-3 gap-4 my-4">\'+stockKeys.map(([k,l])=>\'<div><label>\'+esc(l)+\'</label><input id="snapshot_\'+k+\'" type="number" min="0" step="\'+(k===\'blocked_qty\'?\'1\':\'any\')+\'" required oninput="markDirty(\\\'snapshot\\\')"></div>\').join(\'\')+\'</div><p id="snapshotMeta" class="muted my-3"></p><button id="snapshotSave" onclick="saveSnapshot()">确认更新</button><button class="ml-2" onclick="reloadSnapshot()">重新加载</button></div>\';loadSnapshotForm()}\nfunction loadSnapshotForm(){let w=$(\'snapshotWeek\').value,x=S.snapshots.find(x=>x.week===w),manual=x?.source===\'manual\';formStates.snapshot={period:w,revision:x?.revision||0};for(let [k] of stockKeys){$(\'snapshot_\'+k).value=x?.data[k]??\'\';$(\'snapshot_\'+k).disabled=!!x&&!manual}$(\'snapshotEditor\').value=manual?x.editor:localStorage.getItem(\'op_editor_snapshot\')||\'\';$(\'snapshotEditor\').disabled=!!x&&!manual;$(\'snapshotSave\').disabled=!!x&&!manual;$(\'snapshotMeta\').textContent=x?(manual?\'人工补录，最后更新 \'+bjTime(x.captured_at)+\' · \'+x.editor+\' · 版本 \'+x.revision:\'该周已有自动快照，禁止人工覆盖\'):\'该周无快照，可补录；版本0（须已过该周周日20:00）\';dirtySections.delete(\'snapshot\')}\nasync function changeSnapshotWeek(){let previous=formStates.snapshot?.period,w=$(\'snapshotWeek\').value;if(dirtySections.has(\'snapshot\')&&!confirm(\'切换更新周将放弃库存表未保存输入，是否继续？\')){$(\'snapshotWeek\').value=previous;return}if(!validWeek(w)){$(\'snapshotWeek\').value=previous;toast(\'请选择有效周\');return}try{S=await api(\'/api/state\');loadSnapshotForm();render()}catch(e){$(\'snapshotWeek\').value=previous;toast(e.message)}}\nasync function reloadSnapshot(){if(dirtySections.has(\'snapshot\')&&!confirm(\'重新加载将放弃库存表未保存输入，是否继续？\'))return;try{S=await api(\'/api/state\');loadSnapshotForm();render()}catch(e){toast(e.message)}}\nasync function saveSnapshot(){let st=formStates.snapshot,w=$(\'snapshotWeek\').value;if(!st||st.period!==w){toast(\'更新周已改变，请先重新加载库存表\');return}let x=S.snapshots.find(x=>x.week===w);if(x&&x.source!==\'manual\'){toast(\'自动快照不可覆盖\');return}let editor=$(\'snapshotEditor\');if(!editor.reportValidity())return;let data={};for(let [k] of stockKeys){let el=$(\'snapshot_\'+k);if(!el.reportValidity())return;data[k]=Number(el.value)}let difference=data.MFU_Total_Stock-data.MFU_Stock_Truck-data.MFU_Stock_Parcel;if(Math.abs(difference)>0.01&&!confirm(\'CDC Total Stock与Truck+Parcel之和不一致，差值为 \'+val(difference)+\' m³。仍按填写值保存吗？\'))return;setSaving(\'snapshot\',true);try{let r=await api(\'/api/snapshot\',{week:w,editor:editor.value,revision:st.revision,data});formStates.snapshot.revision=r.revision;markAuditChanged(\'snapshot\');dirtySections.delete(\'snapshot\');localStorage.setItem(\'op_editor_snapshot\',editor.value);toast(\'历史周末库存已更新，并保存人工补录来源及修改历史\');S=await api(\'/api/state\');render();loadSnapshotForm()}catch(e){toast(e.message)}finally{setSaving(\'snapshot\',false)}}\nfunction auditDefaults(kind){return defaultRange(kind===\'attendance\'?\'daily\':\'weekly\')}\nfunction initAudits(){for(let kind of auditKinds){auditUi[kind]={page:1,pages:1,total:0,loaded:false,last:0,seq:0,busy:false,filters:{}};setAuditDefaults(kind);auditUi[kind].filters=readAuditFilters(kind);$(\'audPrev_\'+kind).disabled=true;$(\'audNext_\'+kind).disabled=true;if($(\'audGroup_\'+kind).open)loadAudit(kind)}}\nfunction setAuditDefaults(kind){let r=auditDefaults(kind);$(\'audFrom_\'+kind).value=r[0];$(\'audTo_\'+kind).value=r[1];$(\'audUpdatedFrom_\'+kind).value=\'\';$(\'audUpdatedTo_\'+kind).value=\'\';$(\'audEditor_\'+kind).value=\'\';if($(\'audSection_\'+kind))$(\'audSection_\'+kind).value=\'\';$(\'audSize_\'+kind).value=\'20\'}\nfunction readAuditFilters(kind){return {business_from:$(\'audFrom_\'+kind).value,business_to:$(\'audTo_\'+kind).value,updated_from:$(\'audUpdatedFrom_\'+kind).value,updated_to:$(\'audUpdatedTo_\'+kind).value,editor:$(\'audEditor_\'+kind).value.trim(),section:$(\'audSection_\'+kind)?.value||\'\',size:$(\'audSize_\'+kind).value}}\nfunction validateAudit(f,kind){if(f.business_from&&f.business_to&&f.business_from>f.business_to)throw Error(\'业务范围起始不得晚于截止\');if(kind!==\'attendance\')for(let v of [f.business_from,f.business_to])if(v&&!validWeek(v))throw Error(\'请选择有效业务周\');if(f.updated_from&&f.updated_to&&f.updated_from>f.updated_to)throw Error(\'更新时间起始不得晚于截止\')}\nfunction applyAudit(kind){if(!auditUi[kind])return;try{let f=readAuditFilters(kind);validateAudit(f,kind);auditUi[kind].filters=f;auditUi[kind].page=1;loadAudit(kind)}catch(e){$(\'audError_\'+kind).textContent=e.message}}\nfunction resetAudit(kind){setAuditDefaults(kind);applyAudit(kind)}\nfunction allAudit(kind){$(\'audFrom_\'+kind).value=\'\';$(\'audTo_\'+kind).value=\'\';$(\'audUpdatedFrom_\'+kind).value=\'\';$(\'audUpdatedTo_\'+kind).value=\'\';$(\'audEditor_\'+kind).value=\'\';if($(\'audSection_\'+kind))$(\'audSection_\'+kind).value=\'\';applyAudit(kind)}\nfunction auditToggle(kind){if(auditUi[kind]&&$(\'audGroup_\'+kind).open)loadAudit(kind)}\nfunction auditMove(kind,delta){let u=auditUi[kind];if(!u)return;u.page=Math.max(1,Math.min(u.pages,u.page+delta));loadAudit(kind)}\nfunction markAuditChanged(kind){if(auditUi[kind])auditUi[kind].last=0}\nfunction refreshVisibleAudits(){for(let kind of auditKinds){let u=auditUi[kind];if(u&&$(\'audGroup_\'+kind).open&&!u.busy&&Date.now()-u.last>=14000)loadAudit(kind)}}\nfunction auditValue(value,present=true){if(!present)return \'无此字段\';if(value===null||value===undefined)return \'未填\';if(value===\'\')return \'空文本\';return typeof value===\'number\'?val(value):esc(value)}\nfunction diffContents(r,openSet){let changed=r.fields.filter(f=>f.changed),sid=r.kind+\'_\'+r.id;let message=r.action===\'保存（值未变化）\'?\'本次成功保存，数值未变化\':r.action===\'新增\'?\'首次保存，共 \'+changed.length+\' 项\':r.action===\'保存（历史不完整）\'?\'历史版本不完整，不推测缺失的修改前值\':\'修改 \'+changed.length+\' 项\';let rows=changed.map(f=>[esc(f.label),f.before_known?auditValue(f.before,f.before_present):r.revision===1?\'首次记录，无旧值\':\'旧值不可得\',auditValue(f.after,f.after_present)]);let full=table([\'字段\',\'本次保存值\'],r.fields.map(f=>[esc(f.label),auditValue(f.after,f.after_present)]));let oldNote=!r.history_complete?\'<p class="muted">上个可用版本 \'+(r.previous_revision??\'无\')+\'；当前版本 \'+r.revision+\'，比较仅限可用记录。</p>\':\'\';return \'<div class="audit-diff"><span class="muted">\'+message+\'</span><details data-audit-detail="\'+sid+\'_changes" \'+(openSet.has(sid+\'_changes\')?\'open\':\'\')+\'><summary>查看修改前 → 修改后</summary>\'+oldNote+(rows.length?table([\'字段\',\'修改前\',\'修改后\'],rows):\'<p class="muted">全部填写值与上一版本一致。</p>\')+\'</details><details data-audit-detail="\'+sid+\'_full" \'+(openSet.has(sid+\'_full\')?\'open\':\'\')+\'><summary>查看本次完整填写值</summary>\'+full+\'</details></div>\'}\nasync function loadAudit(kind){let u=auditUi[kind];if(!u)return;let seq=++u.seq;u.busy=true;$(\'audSummary_\'+kind).textContent=\'查询中…\';$(\'audError_\'+kind).textContent=\'\';$(\'audPrev_\'+kind).disabled=true;$(\'audNext_\'+kind).disabled=true;try{let q=new URLSearchParams({...u.filters,kind,page:u.page});let data=await api(\'/api/audit?\'+q.toString());if(seq!==u.seq)return;let container=$(\'audResults_\'+kind),openSet=new Set(Array.from(container.querySelectorAll(\'details[open][data-audit-detail]\')).map(el=>el.getAttribute(\'data-audit-detail\')));u.page=data.page;u.pages=data.pages;u.total=data.total;u.loaded=true;u.last=Date.now();container.innerHTML=table([\'分类内ID\',kind===\'attendance\'?\'业务日期\':\'业务周\',\'模块／类别\',\'版本\',\'操作类型\',\'更新人员\',\'更新时间（北京时间）\',\'填写内容与差异\'],data.rows.map(r=>[r.id,esc(r.period),esc(r.category),r.revision,\'<span class="badge">\'+esc(r.action)+\'</span>\',esc(r.editor),esc(r.updated_at),diffContents(r,openSet)]));$(\'audSummary_\'+kind).textContent=\'筛选结果 \'+data.total+\' 条\';$(\'audPage_\'+kind).textContent=\'第 \'+data.page+\' / \'+data.pages+\' 页 · 共 \'+data.total+\' 条 · 每页 \'+data.size+\' 条\';let f=u.filters;$(\'audHint_\'+kind).textContent=\'当前查询：业务\'+(kind===\'attendance\'?\'日期\':\'周\')+\' \'+(f.business_from||\'不限\')+\' 至 \'+(f.business_to||\'不限\')+\'；北京时间更新日期 \'+(f.updated_from||\'不限\')+\' 至 \'+(f.updated_to||\'不限\')+\'。\'+(f.editor?\'姓名包含“\'+f.editor+\'”。\':\'\')+\'输入筛选条件后点击“查看”生效。\'}catch(e){if(seq===u.seq){$(\'audError_\'+kind).textContent=e.message;$(\'audSummary_\'+kind).textContent=\'查询失败\'}}finally{if(seq===u.seq){u.busy=false;$(\'audPrev_\'+kind).disabled=u.page<=1||!u.loaded;$(\'audNext_\'+kind).disabled=u.page>=u.pages||!u.loaded}}}\nasync function connect(){if(fullStatePromise)return fullStatePromise;fullStatePromise=(async()=>{try{S=await api(\'/api/state\');$(\'error\').classList.add(\'hidden\');if(!initialized){buildForms();buildSnapshotForm();initAudits();initExcelImports();initialized=true}render()}catch(e){$(\'error\').textContent=e.message;$(\'error\').classList.remove(\'hidden\')}if(S?.status&&(S.status.busy||S.status.pending)&&!sqlRefreshWatch.active)watchSqlRefresh(S.status.refresh_id||0)})();try{return await fullStatePromise}finally{fullStatePromise=null}}\nfunction render(){if(!S)return;refreshCriticalAutoIfDue();refreshSafetyResetHistoryIfVisible();refreshVisibleAudits();renderSqlSourceStatus(S.status,S.server_time);}\nconst maintenanceIds=[\'attendanceMaintenance\',\'placementMaintenance\',\'qualityMaintenance\',\'performanceMaintenance\',\'snapshotMaintenance\',\'criticalMaintenance\',\'forecastMaintenance\',\'auditSection\'];\nfunction showAllMaintenance(){maintenanceIds.forEach(id=>$(id).classList.remove(\'section-hidden\'))}\nfunction jumpMaintenance(id){$(id).classList.remove(\'section-hidden\');setTimeout(()=>$(id).scrollIntoView({behavior:\'smooth\'}),50)}\nfunction onlyMaintenance(id){maintenanceIds.forEach(s=>$(s).classList.toggle(\'section-hidden\',s!==id));jumpMaintenance(id)}\n\n\nconst excelKinds=[\'attendance\',\'placement\',\'quality\',\'performance\',\'snapshot\'],excelImports={};\nfunction initExcelImports(){for(let kind of excelKinds)excelImports[kind]={token:null,busy:false}}\nfunction excelTemplateScope(kind){if(kind===\'performance\'){let ws=performancePartOrder.map(p=>$(\'inputWeek_performance_\'+p)?.value).filter(Boolean).sort();return {business_from:ws[0]||\'\',business_to:ws.at(-1)||\'\'}}if(kind===\'quality\'){let ws=qualityPartOrder.map(p=>$(\'inputWeek_quality_\'+p)?.value).filter(Boolean).sort();return {business_from:ws[0]||\'\',business_to:ws.at(-1)||\'\'}}if(kind===\'attendance\'){let dates=attendanceFields.map(([cat])=>$(\'attDate_\'+cat)?.value).filter(Boolean).sort();return {business_from:dates[0]||\'\',business_to:dates.at(-1)||\'\'}}let w=kind===\'snapshot\'?$(\'snapshotWeek\')?.value:$(\'inputWeek_\'+kind)?.value;return {business_from:w||\'\',business_to:w||\'\'}}\nasync function downloadTemplate(kind,prefill,button){let scope=prefill?excelTemplateScope(kind):{},q=new URLSearchParams({kind,prefill:prefill?\'1\':\'0\',...scope});button.disabled=true;try{let r=await fetch(\'/api/xlsx/template?\'+q.toString());if(!r.ok){let e=await r.json();throw Error(e.error||\'模板生成失败\')}let blob=await r.blob(),url=URL.createObjectURL(blob),a=document.createElement(\'a\');a.href=url;a.download=\'template_\'+kind+(prefill?\'_existing\':\'_blank\')+\'.xlsx\';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);toast(\'模板已下载；请阅读“填写说明”工作表\')}catch(e){toast(e.message)}finally{button.disabled=false}}\nfunction excelFileChanged(kind){let u=excelImports[kind];if(!u||u.busy)return;u.token=null;$(\'xlsxConfirm_\'+kind).disabled=true;$(\'xlsxResults_\'+kind).innerHTML=\'\';$(\'xlsxStatus_\'+kind).textContent=\'文件已改变，请上传校验后确认导入。\';if($(\'xlsxFile_\'+kind).files?.length)dirtySections.add(\'excel_\'+kind);else dirtySections.delete(\'excel_\'+kind)}\nfunction setExcelBusy(kind,busy){excelImports[kind].busy=busy;$(\'xlsxPanel_\'+kind).querySelectorAll(\'button,input\').forEach(el=>el.disabled=busy);if(!busy)$(\'xlsxConfirm_\'+kind).disabled=!excelImports[kind].token}\nfunction renderExcelPreview(kind,r){let out=[];if(r.errors?.length)out.push(\'<div class="bg-red-50 text-red-700 p-3 rounded-lg mb-3">\'+esc(r.message)+\' 共 \'+r.errors.length+\' 行错误，已校验全部 \'+r.total+\' 行。</div>\'+table([\'Excel行号\',\'错误\'],r.errors.slice(0,100).map(x=>[x.row,esc(x.message)]))+(r.errors.length>100?\'<p class="muted">仅展示前100条错误，请修正后重新校验。</p>\':\'\'));if(r.warnings?.length)out.push(\'<div class="bg-amber-50 text-amber-900 p-3 rounded-lg my-3">警告：\'+r.warnings.length+\'条，确认导入表示接受这些填写值。</div>\'+table([\'Excel行号\',\'警告\'],r.warnings.slice(0,100).map(x=>[x.row,esc(x.message)])));if(r.summary?.length)out.push(table([\'Excel行号\',\'业务日期／周\',\'类别\',\'更新人员\',\'操作\',\'上传版本\'],r.summary.slice(0,100).map(x=>[x.row,esc(x.period),esc(x.category),esc(x.editor),esc(x.action),x.revision]))+(r.summary.length>100?\'<p class="muted">前100行预览；全部 \'+r.summary.length+\' 行已校验，将整批导入。</p>\':\'\'));$(\'xlsxResults_\'+kind).innerHTML=out.join(\'\');$(\'xlsxStatus_\'+kind).textContent=r.ok?\'校验通过，共 \'+r.total+\' 行，尚未写入。请确认导入；有效至 \'+bjTime(r.expires_at):\'校验未通过，数据库未更新。请修改文件后重新上传。\'}\nasync function previewExcelImport(kind){let file=$(\'xlsxFile_\'+kind).files?.[0];if(!file){toast(\'请先选择本模块.xlsx模板文件\');return}if(!/\\.xlsx$/i.test(file.name)||file.size>5*1024*1024){toast(\'仅支持不超过5MB的.xlsx文件\');return}setExcelBusy(kind,true);excelImports[kind].token=null;try{let r=await fetch(\'/api/xlsx/import/preview?kind=\'+encodeURIComponent(kind),{method:\'POST\',headers:{\'Content-Type\':\'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\',\'X-Requested-With\':\'dashboard\'},body:file});let data=await r.json();if(!r.ok)throw Error(data.error||\'上传校验失败\');excelImports[kind].token=data.ok?data.token:null;renderExcelPreview(kind,data);dirtySections.add(\'excel_\'+kind)}catch(e){$(\'xlsxStatus_\'+kind).textContent=e.message;toast(e.message)}finally{setExcelBusy(kind,false)}}\nfunction refreshImportedForms(kind){if(kind===\'attendance\'){for(let [cat] of attendanceFields){let id=\'att_\'+cat;if(!dirtySections.has(id))loadForm(id)}}else if(kind===\'snapshot\'){if(!dirtySections.has(\'snapshot\'))loadSnapshotForm()}else if(!dirtySections.has(kind))loadForm(kind)}\nasync function confirmExcelImport(kind){let u=excelImports[kind];if(!u?.token){toast(\'请先上传校验通过\');return}if(!confirm(\'确认将已校验的全部记录写入数据库？每行按完整记录保存，留空字段会保存为未填；将保留修改历史。\'))return;setExcelBusy(kind,true);try{let r=await api(\'/api/xlsx/import/confirm\',{kind,token:u.token});u.token=null;dirtySections.delete(\'excel_\'+kind);markAuditChanged(kind===\'attendance\'?\'attendance\':kind===\'snapshot\'?\'snapshot\':\'weekly\');$(\'xlsxStatus_\'+kind).textContent=\'已成功导入 \'+r.count+\' 行，并保存修改历史。\';toast(\'Excel整批导入成功：\'+r.count+\'行\');await connect();refreshImportedForms(kind)}catch(e){$(\'xlsxStatus_\'+kind).textContent=e.message;toast(e.message)}finally{setExcelBusy(kind,false)}}\nfunction cancelExcelImport(kind){if(excelImports[kind]?.busy)return;excelImports[kind].token=null;$(\'xlsxFile_\'+kind).value=\'\';$(\'xlsxResults_\'+kind).innerHTML=\'\';$(\'xlsxStatus_\'+kind).textContent=\'已清空预览。数据库未因清空而改变。\';$(\'xlsxConfirm_\'+kind).disabled=true;dirtySections.delete(\'excel_\'+kind)}\n\n\nconst forecastColumns=[\'YEAR_WEEK\',\'DC_Total_Handled_Flow\',\'Total_Picked_Order_Truck\',\'Total_Picked_Order_Parcel\',\'DC_Stock\',\'MFU_Total_Stock\',\'MFU_Stock_Truck\',\'MFU_Stock_Parcel\'];\nconst forecastUpload={token:null,busy:false,lastHistory:0};\nfunction forecastConfirmState(){let enabled=!!forecastUpload.token&&!forecastUpload.busy&&$(\'forecastAcknowledge\').checked&&$(\'forecastConfirmation\').value.trim().toUpperCase()===\'SHABO1.FORECAST\';$(\'forecastConfirmButton\').disabled=!enabled;$(\'forecastBackupButton\').disabled=!forecastUpload.token||forecastUpload.busy}\nfunction forecastInputChanged(){if(forecastUpload.busy)return;forecastUpload.token=null;$(\'forecastResults\').innerHTML=\'\';$(\'forecastUploadStatus\').textContent=\'文件或姓名已改变，请重新上传校验。\';$(\'forecastAcknowledge\').checked=false;$(\'forecastConfirmation\').value=\'\';forecastConfirmState();if($(\'forecastFile\').files?.length)dirtySections.add(\'forecast_upload\');else dirtySections.delete(\'forecast_upload\')}\nfunction setForecastBusy(busy){forecastUpload.busy=busy;$(\'forecastUploadPanel\').querySelectorAll(\'input,button\').forEach(el=>el.disabled=busy);forecastConfirmState()}\nasync function downloadForecastFile(path,filename,button){if(button)button.disabled=true;try{let r=await fetch(path);if(!r.ok){let e=await r.json();throw Error(e.error||\'预测文件下载失败\')}let blob=await r.blob(),url=URL.createObjectURL(blob),a=document.createElement(\'a\');a.href=url;a.download=filename;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);toast(\'预测文件已下载\')}catch(e){toast(e.message)}finally{if(button)button.disabled=false;forecastConfirmState()}}\nfunction downloadForecastTemplate(prefill,button){return downloadForecastFile(\'/api/forecast/template?prefill=\'+(prefill?\'1\':\'0\'),prefill?\'Forecast_current.xlsx\':\'Forecast_template.xlsx\',button)}\nfunction downloadForecastBackup(id,button){let q=id!=null?\'id=\'+encodeURIComponent(id):\'token=\'+encodeURIComponent(forecastUpload.token||\'\');return downloadForecastFile(\'/api/forecast/backup?\'+q,\'Forecast_backup.xlsx\',button)}\nfunction renderForecastPreview(r){let parts=[];if(r.errors?.length)parts.push(\'<div class="bg-red-50 text-red-700 p-3 rounded-lg">\'+esc(r.message)+\' 共 \'+r.errors.length+\'行错误。</div>\'+table([\'Excel行号\',\'错误\'],r.errors.slice(0,100).map(x=>[x.row,esc(x.message)]))+(r.errors.length>100?\'<p class="muted">仅展示前100条错误；全部数据行已校验。</p>\':\'\'));if(r.warnings?.length)parts.push(\'<div class="bg-amber-50 text-amber-900 p-3 rounded-lg">存在\'+r.warnings.length+\'条总库存一致性警告，确认即接受填写值。</div>\'+table([\'Excel行号\',\'警告\'],r.warnings.slice(0,100).map(x=>[x.row,esc(x.message)])));if(r.ok)parts.push(\'<div class="maintenance-note my-3">当前Oracle \'+r.old_count+\'行 → 新文件 \'+r.total+\'行；更新人员 \'+esc(r.editor)+\'。未保留的周：\'+esc(r.removed_weeks?.join(\'、\')||\'无\')+\'。尚未修改数据库。</div>\');if(r.rows?.length)parts.push(table(forecastColumns,r.rows.slice(0,100).map(row=>forecastColumns.map(c=>esc(row[c]))))+(r.rows.length>100?\'<p class="muted">仅预览前100行；全部\'+r.rows.length+\'行已校验，将全量写入。</p>\':\'\'));$(\'forecastResults\').innerHTML=parts.join(\'\');$(\'forecastUploadStatus\').textContent=r.ok?\'校验通过，尚未写入。建议下载替换前备份；确认有效至 \'+bjTime(r.expires_at):r.message}\nasync function previewForecastUpload(){let file=$(\'forecastFile\').files?.[0],editor=$(\'forecastEditor\').value.trim();if(!editor){toast(\'请填写更新人员姓名\');return}if(!file||!/\\.xlsx$/i.test(file.name)||file.size>5*1024*1024){toast(\'请选择5MB以内的.xlsx预测文件\');return}forecastUpload.token=null;setForecastBusy(true);try{let q=new URLSearchParams({editor}),r=await fetch(\'/api/forecast/preview?\'+q.toString(),{method:\'POST\',headers:{\'Content-Type\':\'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\',\'X-Requested-With\':\'dashboard\'},body:file}),data=await r.json();if(!r.ok)throw Error(data.error||\'预测校验失败\');forecastUpload.token=data.ok?data.token:null;renderForecastPreview(data);dirtySections.add(\'forecast_upload\');$(\'forecastAcknowledge\').checked=false;$(\'forecastConfirmation\').value=\'\'}catch(e){$(\'forecastUploadStatus\').textContent=e.message;toast(e.message)}finally{setForecastBusy(false)}}\nasync function confirmForecastUpload(){if(!forecastUpload.token||!$(\'forecastAcknowledge\').checked||$(\'forecastConfirmation\').value.trim().toUpperCase()!==\'SHABO1.FORECAST\'){toast(\'请先校验，再勾选全量覆盖确认并输入目标表名\');return}if(!confirm(\'危险操作：将清空SHABO1.FORECAST全部现有预测，并插入本文件全部有效数据。确认执行？\'))return;setForecastBusy(true);try{let r=await api(\'/api/forecast/confirm\',{token:forecastUpload.token,confirmation:$(\'forecastConfirmation\').value,acknowledge:true});forecastUpload.token=null;dirtySections.delete(\'forecast_upload\');$(\'forecastUploadStatus\').textContent=r.message+\'，新数据\'+r.count+\'行。\'+(r.warning||\'\');toast(r.warning||\'Oracle预测表已更新；看板当前预测将自动同步\');await connect();await refreshForecastHistory()}catch(e){forecastUpload.token=null;$(\'forecastUploadStatus\').textContent=e.message;toast(e.message);await refreshForecastHistory()}finally{setForecastBusy(false)}}\nfunction cancelForecastUpload(){if(forecastUpload.busy)return;forecastUpload.token=null;$(\'forecastFile\').value=\'\';$(\'forecastResults\').innerHTML=\'\';$(\'forecastAcknowledge\').checked=false;$(\'forecastConfirmation\').value=\'\';$(\'forecastUploadStatus\').textContent=\'已清空预览，未因此修改Oracle。\';dirtySections.delete(\'forecast_upload\');forecastConfirmState()}\nasync function refreshForecastHistory(){try{let r=await api(\'/api/forecast/history\');forecastUpload.lastHistory=Date.now();let names={processing:\'处理中\',success:\'成功\',failed:\'失败/回滚\',unknown:\'提交结果待核实\'};$(\'forecastHistoryResults\').innerHTML=table([\'ID\',\'更新人员\',\'北京时间\',\'原行数\',\'新行数\',\'状态\',\'结果说明\',\'替换前备份\'],r.rows.map(x=>[x.id,esc(x.editor),esc(bjTime(x.updated_at)),x.old_count,x.new_count,esc(names[x.status]||x.status),esc(x.message),\'<button onclick="downloadForecastBackup(\'+x.id+\',this)">下载备份 (.xlsx)</button>\']));$(\'forecastHistoryHint\').textContent=\'显示最近\'+r.rows.length+\'条，共\'+r.total+\'条。失败不会覆盖原数据；“提交结果待核实”需先核对Oracle，勿重复操作。\'}catch(e){$(\'forecastHistoryHint\').textContent=e.message}}\nfunction forecastHistoryToggle(){if($(\'forecastHistoryDetails\').open)refreshForecastHistory()}\n\n\nconst criticalUploads={dc:{token:null,busy:false},cdc:{token:null,busy:false}};\nfunction criticalValue(value,key){if(value==null)return \'—\';return Number(value).toLocaleString(\'zh-CN\',{maximumFractionDigits:8})+([\'dc_diff\',\'cdc_diff\'].includes(key)?\'%\':\'\')}\nfunction criticalInputChanged(part){let u=criticalUploads[part];if(u.busy)return;u.token=null;$(\'criticalConfirm_\'+part).disabled=true;$(\'criticalResults_\'+part).innerHTML=\'\';$(\'criticalStatus_\'+part).textContent=\'文件或姓名已改变，请重新上传校验。\';if($(\'criticalFile_\'+part).files?.length)dirtySections.add(\'critical_\'+part);else dirtySections.delete(\'critical_\'+part)}\nfunction criticalSettingsChanged(){for(let part of [\'dc\',\'cdc\'])criticalInputChanged(part)}\nfunction setCriticalBusy(part,busy){let u=criticalUploads[part];u.busy=busy;$(\'criticalPanel_\'+part).querySelectorAll(\'input,button\').forEach(el=>el.disabled=busy);$(\'criticalStartYear\').disabled=$(\'criticalStartWeek\').disabled=Object.values(criticalUploads).some(x=>x.busy);if(!busy)$(\'criticalConfirm_\'+part).disabled=!u.token}\nfunction renderCriticalPreview(part,r){let chunks=[];if(r.errors?.length)chunks.push(\'<div class="bg-red-50 text-red-700 p-3 rounded-lg">\'+esc(r.message)+\'</div>\'+table([\'周/来源\',\'错误\'],r.errors.slice(0,100).map(x=>[esc((x.week||\'\')+\' \'+(x.source||\'\')),esc(x.message)])));if(r.warnings?.length)chunks.push(\'<div class="bg-amber-50 text-amber-900 p-3 rounded-lg my-3">\'+r.warnings.map(esc).join(\'<br>\')+\'</div>\');if(r.ok){let weeks=r.identified_weeks||[];chunks.push(\'<div class="maintenance-note my-3">已识别报表\'+weeks.length+\'周（\'+esc(weeks[0]||\'\')+\' — \'+esc(weeks.at(-1)||\'\')+\'）；将更新\'+r.week_count+\'周、\'+r.metric_count+\'个有效指标，保存\'+r.record_count+\'个周模块记录。跳过\'+(r.skipped?.length||0)+\'个空值/错误值，原数据不变。</div>\')}if(r.details?.length)chunks.push(table([\'周\',\'目标模块\',\'指标\',\'源单元格\',\'源缓存值\',\'当前值\',\'写入值\',\'操作\'],r.details.slice(0,100).map(x=>[esc(x.week),x.section===\'quality\'?\'质量安全\':\'操作绩效\',esc(x.label),esc(x.source),esc(x.source_value??\'—\'),criticalValue(x.before,x.key),criticalValue(x.value,x.key),esc(x.action||\'待校验\')]))+(r.details.length>100?\'<p class="muted">展示前100个指标；全部\'+r.details.length+\'个有效指标已处理，确认时全部写入。</p>\':\'\'));if(r.skipped?.length)chunks.push(\'<details><summary>跳过的来源单元格（\'+r.skipped.length+\'个，不清空原值）</summary>\'+table([\'周\',\'指标\',\'源单元格\',\'原因\'],r.skipped.slice(0,100).map(x=>[esc(x.week),esc(x.label),esc(x.source),esc(x.reason)]))+(r.skipped.length>100?\'<p class="muted">仅展示前100个跳过项；所有来源单元格均已检查。</p>\':\'\')+\'</details>\');$(\'criticalResults_\'+part).innerHTML=chunks.join(\'\');$(\'criticalStatus_\'+part).textContent=r.ok?\'校验通过，尚未写入。请核对来源和值后确认更新；有效至 \'+bjTime(r.expires_at):r.message}\nasync function previewCriticalUpload(part){let editor=$(\'criticalEditor_\'+part).value.trim(),file=$(\'criticalFile_\'+part).files?.[0],year=$(\'criticalStartYear\').value,week=$(\'criticalStartWeek\').value;if(!editor){toast(\'请填写更新人员姓名\');return}if(!file||!/\\.xlsx$/i.test(file.name)||file.size>5*1024*1024){toast(\'请选择5MB以内的.xlsx原始周运营报表\');return}if(!$(\'criticalStartYear\').reportValidity()||!$(\'criticalStartWeek\').reportValidity())return;criticalUploads[part].token=null;setCriticalBusy(part,true);try{let q=new URLSearchParams({part,editor,start_year:year,start_week:week}),r=await fetch(\'/api/critical/preview?\'+q.toString(),{method:\'POST\',headers:{\'Content-Type\':\'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\',\'X-Requested-With\':\'dashboard\'},body:file}),data=await r.json();if(!r.ok)throw Error(data.error||\'关键业务数据校验失败\');criticalUploads[part].token=data.ok?data.token:null;renderCriticalPreview(part,data);dirtySections.add(\'critical_\'+part)}catch(e){$(\'criticalStatus_\'+part).textContent=e.message;toast(e.message)}finally{setCriticalBusy(part,false)}}\nasync function confirmCriticalUpload(part){let u=criticalUploads[part];if(!u.token){toast(\'请先上传并校验通过\');return}if(!confirm(\'确认更新本次预览的全部有效指标？只更新本报表对应字段，跳过空值和错误值，保留其他业务指标及Safety数据。\'))return;setCriticalBusy(part,true);try{let r=await api(\'/api/critical/confirm\',{part,token:u.token});u.token=null;dirtySections.delete(\'critical_\'+part);markAuditChanged(\'weekly\');$(\'criticalStatus_\'+part).textContent=\'更新成功：\'+r.week_count+\'周、\'+r.metric_count+\'个指标；跳过\'+r.skipped_count+\'个来源单元格。\';toast(\'关键业务数据已更新，并保存原人工修改历史\');await connect();for(let sec of [\'quality\',\'performance\'])if(!dirtySections.has(sec))loadForm(sec);await refreshCriticalHistory()}catch(e){u.token=null;$(\'criticalStatus_\'+part).textContent=e.message;toast(e.message)}finally{setCriticalBusy(part,false)}}\nfunction cancelCriticalUpload(part){if(criticalUploads[part].busy)return;criticalUploads[part].token=null;$(\'criticalFile_\'+part).value=\'\';$(\'criticalResults_\'+part).innerHTML=\'\';$(\'criticalStatus_\'+part).textContent=\'已清空预览，数据库未因此改变。\';$(\'criticalConfirm_\'+part).disabled=true;dirtySections.delete(\'critical_\'+part)}\nasync function refreshCriticalHistory(){try{let r=await api(\'/api/critical/history\');$(\'criticalHistoryResults\').innerHTML=table([\'ID\',\'类型\',\'更新人员\',\'北京时间\',\'更新周数\',\'周模块记录数\',\'有效指标数\',\'跳过单元格数\'],r.rows.map(x=>[x.id,x.part===\'dc\'?\'DC\':\'CDC\',esc(x.editor),esc(bjTime(x.updated_at)),x.week_count,x.record_count,x.metric_count,x.skipped_count]));$(\'criticalHistoryHint\').textContent=\'显示最近\'+r.rows.length+\'条，共\'+r.total+\'条；详细字段变更仍保存在“人工录入与修改记录”的每周记录中。\'}catch(e){$(\'criticalHistoryHint\').textContent=e.message}}\nfunction criticalHistoryToggle(){if($(\'criticalHistoryDetails\').open)refreshCriticalHistory()}\n\n\nconst criticalConnection={busy:false,attempted:false};\nasync function loadCriticalConnectionInfo(){try{$(\'criticalConnectionEditor\').value=localStorage.getItem(\'op_editor_critical_connection\')||\'\';let r=await api(\'/api/critical/connection/info\');$(\'criticalReportDirectory\').textContent=r.directory;if(!criticalConnection.busy&&!criticalConnection.attempted)$(\'criticalConnectionStatus\').textContent=\'已加载共享目录配置；尚未读取文件。点击“通过连接更新”同时更新DC和CDC。\'}catch(e){if(!criticalConnection.busy&&!criticalConnection.attempted)$(\'criticalConnectionStatus\').textContent=\'共享目录配置读取失败：\'+e.message+\'；人工上传仍可使用。\'}}\nfunction setCriticalConnectionBusy(busy){criticalConnection.busy=busy;$(\'criticalConnectionButton\').disabled=busy;$(\'criticalConnectionEditor\').disabled=busy;setCriticalBusy(\'dc\',busy);setCriticalBusy(\'cdc\',busy)}\nfunction renderCriticalConnectionResult(r){let out=[],parts=[\'dc\',\'cdc\'];out.push(\'<div class="\'+(r.ok?\'maintenance-note\':\'bg-red-50 text-red-700 p-3 rounded-lg\')+\' mb-3">\'+esc(r.message)+\'</div>\');if(r.sources)out.push(table([\'类型\',\'文件\',\'最后保存时间（北京时间）\',\'大小KB\',\'实际读取位置\'],parts.filter(p=>r.sources[p]).map(p=>{let f=r.sources[p];return [p.toUpperCase(),esc(f.name),esc(bjTime(f.modified_at)),val(f.size/1024),esc(f.path)]})));out.push(table([\'类型\',\'更新周数\',\'周模块记录数\',\'有效指标数\',\'跳过来源数\',\'结果\'],parts.map(p=>{let s=r.results?.[p],preview=r.previews?.[p];return [p.toUpperCase(),val(s?.week_count??preview?.week_count),val(s?.record_count??preview?.record_count),val(s?.metric_count??preview?.metric_count),val(s?.skipped_count??preview?.skipped?.length),r.ok?\'<span class="good">已更新</span>\':\'<span class="bad">未更新</span>\']})));for(let p of parts){let preview=r.previews?.[p];if(!preview)continue;if(preview.errors?.length)out.push(table([\'类型\',\'来源/周\',\'错误\'],preview.errors.slice(0,100).map(x=>[p.toUpperCase(),esc((x.week||\'\')+\' \'+(x.source||\'\')),esc(x.message)])));if(preview.warnings?.length)out.push(\'<p class="muted">\'+p.toUpperCase()+\'：\'+preview.warnings.map(esc).join(\'；\')+\'</p>\');if(preview.details?.length)out.push(\'<details><summary>\'+p.toUpperCase()+(r.ok?\'连接写入明细\':\'读取校验明细（未写入）\')+\'</summary>\'+table([\'周\',\'指标\',\'源单元格\',\'源缓存值\',\'更新前值\',\'读取/写入值\'],preview.details.slice(0,100).map(x=>[esc(x.week),esc(x.label),esc(x.source),esc(x.source_value??\'—\'),criticalValue(x.before,x.key),criticalValue(x.value,x.key)]))+(preview.details.length>100?\'<p class="muted">显示前100项；全部\'+preview.details.length+\'个有效指标均已处理。</p>\':\'\')+\'</details>\')} $(\'criticalConnectionResults\').innerHTML=out.join(\'\')}\nasync function updateCriticalByConnection(){if(criticalConnection.busy||Object.values(criticalUploads).some(x=>x.busy)){toast(\'其他关键业务数据操作正在进行，请稍后重试\');return}let editor=$(\'criticalConnectionEditor\').value.trim(),year=$(\'criticalStartYear\').value,week=$(\'criticalStartWeek\').value;if(!editor){toast(\'请填写连接更新人员姓名\');return}if(!$(\'criticalStartYear\').reportValidity()||!$(\'criticalStartWeek\').reportValidity())return;if(!confirm(\'将从运行Python进程可访问的共享目录读取DC和CDC两份报表，并更新所有有效指标。保留空值/错误值对应的原数据、其他指标及Safety数据。确认继续？\'))return;criticalConnection.attempted=true;setCriticalConnectionBusy(true);$(\'criticalConnectionStatus\').textContent=\'正在检索共享目录、读取两份报表并校验，请稍候…\';try{let r=await api(\'/api/critical/connection/update\',{editor,start_year:Number(year),start_week:Number(week)});renderCriticalConnectionResult(r);if(r.source_directory)$(\'criticalReportDirectory\').textContent=r.source_directory;$(\'criticalConnectionStatus\').textContent=r.message+(r.ok?\'；完成时间 \'+bjTime(r.updated_at):\'\');if(!r.ok){toast(\'两份报表均未更新，请查看校验提示\');return}for(let p of [\'dc\',\'cdc\'])if(criticalUploads[p].token){criticalUploads[p].token=null;$(\'criticalStatus_\'+p).textContent=\'连接更新已完成，之前的人工预览需重新校验后再确认。\'}localStorage.setItem(\'op_editor_critical_connection\',editor);markAuditChanged(\'weekly\');await connect();for(let sec of [\'quality\',\'performance\'])if(!dirtySections.has(sec))loadForm(sec);await refreshCriticalHistory();toast(\'已通过连接更新DC和CDC关键业务数据，并保存修改历史\')}catch(e){$(\'criticalConnectionStatus\').textContent=\'连接更新失败：\'+e.message;toast(e.message)}finally{setCriticalConnectionBusy(false)}}\n\n\nconst safetyHistoryState={last:0,busy:false,showAll:false};\nfunction weeklyFieldGroups(sec,fs){return fs.map(f=>fieldHtml(sec,f)).join(\'\')}\nasync function refreshSafetyResetHistory(){if(safetyHistoryState.busy)return;safetyHistoryState.busy=true;try{let r=await api(\'/api/safety/reset-history\');safetyHistoryState.last=Date.now();let visibleRows=safetyHistoryState.showAll?r.rows:r.rows.filter(x=>recentFiveWeeks().includes(x.week));let value=v=>v==null?\'未填\':esc(v),status={filled_empty:\'三项全空，已补0\',kept_existing:\'已有填写，整组保留\',legacy_reset:\'旧策略历史（已停用）\'};$(\'safetyResetHistoryResults\').innerHTML=table([\'业务周\',\'策略\',\'计划时间（北京时间）\',\'检查时间（北京时间）\',\'处理前Safety / near miss / incident\',\'处理后三项\',\'结果\',\'周记录版本\',\'延迟检查\'],visibleRows.map(x=>[esc(x.week),esc(x.policy),esc(bjTime(x.target_at)),esc(bjTime(x.executed_at)),[\'safety\',\'near_miss\',\'incident\'].map(k=>value(x.previous_values[k])).join(\' / \'),[\'safety\',\'near_miss\',\'incident\'].map(k=>value(x.new_values[k])).join(\' / \'),esc(status[x.status]||x.status),x.revision??\'—\',x.delayed?\'是\':\'否\']));$(\'safetyResetHistoryHint\').textContent=(safetyHistoryState.showAll?\'历史记录（最近50条）\':\'近5周（含本周）\')+\'：显示\'+visibleRows.length+\'条，共有历史\'+r.total+\'条。新策略仅全空时补零；旧周一记录只保留历史，不再执行。未改动数据的检查不新增质量修改审计。\'}catch(e){$(\'safetyResetHistoryHint\').textContent=e.message}finally{safetyHistoryState.busy=false}}\nfunction safetyResetHistoryToggle(){if($(\'safetyResetHistoryDetails\').open)refreshSafetyResetHistory()}\nfunction refreshSafetyResetHistoryIfVisible(){if($(\'safetyResetHistoryDetails\')?.open&&Date.now()-safetyHistoryState.last>=14000)refreshSafetyResetHistory()}\n\n\nconst qualityPartOrder=[\'dc\',\'cdc\',\'safety\'];\nconst qualityPartKeys={dc:[\'dc_diff\',\'dc_damage\'],cdc:[\'cdc_diff\',\'cdc_damage\'],safety:[\'safety\',\'near_miss\',\'incident\']};\nconst qualityPartNames={dc:\'DC质量\',cdc:\'CDC质量\',safety:\'安全\'};\nfunction buildQualityPartForms(){let lastWeek=isoWeek(addDays(days(S.week)[0],-7));$(\'qualityForm\').innerHTML=\'<div class="grid md:grid-cols-3 gap-4 my-4">\'+qualityPartOrder.map(part=>{let id=\'quality_\'+part,fs=S.fields.filter(f=>qualityPartKeys[part].includes(f[1])),cls=part===\'dc\'?\'quality-dc\':part===\'cdc\'?\'quality-cdc\':\'quality-safety\';return \'<div class="form-panel quality-fields-group \'+cls+\'" id="form_\'+id+\'"><h3 class="font-bold mb-4">\'+qualityPartNames[part]+\'</h3><div class="space-y-4"><div><label>更新周</label><input id="inputWeek_\'+id+\'" type="week" value="\'+lastWeek+\'" onchange="changePeriod(\\\'\'+id+\'\\\')"></div><div><label>更新人员姓名</label><input id="inputEditor_\'+id+\'" maxlength="80" required oninput="markDirty(\\\'\'+id+\'\\\')"></div>\'+fs.map(f=>fieldHtml(id,f)).join(\'\')+\'</div><p id="inputMeta_\'+id+\'" class="muted my-3"></p><div class="flex flex-wrap gap-2"><button id="save_\'+id+\'" onclick="saveQualityPart(\\\'\'+part+\'\\\')">确认更新</button><button onclick="reloadOne(\\\'\'+id+\'\\\')">重新加载</button></div>\'+(part===\'safety\'?safetyPolicyHtml():\'\')+\'</div>\'}).join(\'\')+\'</div>\';for(let part of qualityPartOrder)loadQualityPart(part)}\nfunction safetyPolicyHtml(){return \'<div class="safety-reset-note mt-4">北京时间周日20:00检查实际本周（周一至周日），不依据此处选中的更新周。只有三项安全值全部为空时才补为0；任一项已有值（包括0），整组保持不变，其余空项也不自动改动。周日20点后当天重启可补检查一次，周一旧归零任务已停用。请保持程序运行。</div><details id="safetyResetHistoryDetails" ontoggle="safetyResetHistoryToggle()"><summary>查看安全自动处理记录</summary><button class="my-3" type="button" onclick="refreshSafetyResetHistory()">刷新处理记录</button><button id="safetyHistoryRangeButton" class="my-3 ml-2 history-range-toggle" type="button" onclick="toggleSafetyHistoryRange()">显示历史记录</button><p id="safetyResetHistoryHint" class="muted"></p><div id="safetyResetHistoryResults" class="scroll"></div></details>\'}\nfunction loadQualityPart(part){let id=\'quality_\'+part,w=$(\'inputWeek_\'+id).value;if(!w)return;let record=S.manual[w]?.quality,meta=S.quality_parts?.[w]?.[part],data=record?.data||{};let baseline={};for(let key of qualityPartKeys[part]){baseline[key]=data[key]??null;$(\'field_\'+key).value=data[key]??\'\'}formStates[id]={period:w,revision:meta?.revision||0,baseline};let editor=meta?.editor||\'\';if(meta?.legacy||editor===\'系统自动归零（周一01:00）\'||editor===\'系统自动补零（周日20:00）\'||editor===\'系统自动更新（周一08:45）\')editor=\'\';$(\'inputEditor_\'+id).value=editor||localStorage.getItem(\'op_editor_\'+id)||\'\';$(\'inputMeta_\'+id).textContent=meta?\'本组最后更新 \'+bjTime(meta.at)+\' · \'+meta.editor+\' · 本组版本 \'+meta.revision+(meta.legacy?\'（由旧整周记录初始化，仅作参考）\':\'\'):\'本组尚无独立更新记录；版本0\';dirtySections.delete(id)}\nfunction refreshQualityPartForms(){for(let part of qualityPartOrder){let id=\'quality_\'+part;if(!dirtySections.has(id))loadQualityPart(part)}}\nasync function saveQualityPart(part){let id=\'quality_\'+part;if(!checkState(id))return;let editor=$(\'inputEditor_\'+id);if(!editor.reportValidity())return;let data={};for(let key of qualityPartKeys[part]){let el=$(\'field_\'+key);if(!el.reportValidity())return;data[key]=el.value===\'\'?null:Number(el.value)}setSaving(id,true);try{let r=await api(\'/api/quality/part\',{part,week:formStates[id].period,editor:editor.value,revision:formStates[id].revision,baseline:formStates[id].baseline,data});formStates[id].revision=r.revision;dirtySections.delete(id);localStorage.setItem(\'op_editor_\'+id,editor.value);markAuditChanged(\'weekly\');toast(qualityPartNames[part]+\'已保存，其他组未改动\');S=await api(\'/api/state\');render();loadQualityPart(part)}catch(e){toast(e.message)}finally{setSaving(id,false)}}\n\n\nconst criticalAutoView={last:0,busy:false,showAll:false};\nasync function refreshCriticalAutoStatus(){if(criticalAutoView.busy)return;criticalAutoView.busy=true;try{let r=await api(\'/api/critical/auto/status\');criticalAutoView.last=Date.now();let visibleRows=criticalAutoView.showAll?r.rows:r.rows.filter(x=>recentFiveWeeks(r.current_week).includes(x.task_week));let names={not_started:\'尚未执行\',running:\'处理中（含重启保护等待）\',success:\'成功\',failed:\'失败，周一当日等待重试\'};$(\'criticalAutoStatus\').textContent=\'本周任务 \'+r.current_week+\'：\'+(names[r.current_status]||r.current_status)+\'；计划/下次目标时间 \'+bjTime(r.next_target_at)+\'；自动记录人员 \'+r.editor+\'。\'+(r.current_status===\'failed\'&&r.retry_after_at?\' 不早于\'+bjTime(r.retry_after_at)+\'再次检查重试。\':\'\')+(r.current_status===\'running\'&&r.protection_until?\' 当前保护期限至\'+bjTime(r.protection_until)+\'。\':\'\');$(\'criticalAutoHistoryResults\').innerHTML=table([\'任务周\',\'计划时间（北京时间）\',\'开始时间\',\'完成时间\',\'状态\',\'尝试次数\',\'DC有效指标\',\'CDC有效指标\',\'最近结果/错误\'],visibleRows.map(x=>[esc(x.task_week),esc(bjTime(x.target_at)),esc(bjTime(x.started_at)),esc(bjTime(x.finished_at)),\'<span class="\'+(x.status===\'success\'?\'good\':x.status===\'failed\'?\'bad\':\'muted\')+\'">\'+esc(names[x.status]||x.status)+\'</span>\',x.attempts,val(x.result?.results?.dc?.metric_count),val(x.result?.results?.cdc?.metric_count),esc(x.status===\'success\'?\'两份报表共同事务已提交；来源版本和字段变更已留存\':x.last_error||\'任务处理中，重启时等待保护期限释放\')]));$(\'criticalAutoHistoryHint\').textContent=(criticalAutoView.showAll?\'历史记录（最近20周）\':\'近5周（含本周）\')+\'：显示\'+visibleRows.length+\'周，共有历史\'+r.total+\'周。成功标记与数据同一事务提交，防止重启重复更新。详细KPI变更可在原人工录入与修改记录中查询。\'}catch(e){$(\'criticalAutoStatus\').textContent=\'自动任务状态读取失败：\'+e.message}finally{criticalAutoView.busy=false}}\nfunction refreshCriticalAutoIfDue(){if(Date.now()-criticalAutoView.last>=14000)refreshCriticalAutoStatus()}\nfunction criticalAutoHistoryToggle(){if($(\'criticalAutoHistoryDetails\').open)refreshCriticalAutoStatus()}\n\n\nfunction recentFiveWeeks(w=S?.week){return w?weeksBetween(isoWeek(addDays(days(w)[0],-28)),w):[]}\nfunction toggleSafetyHistoryRange(){safetyHistoryState.showAll=!safetyHistoryState.showAll;$(\'safetyHistoryRangeButton\').textContent=safetyHistoryState.showAll?\'恢复近5周\':\'显示历史记录\';refreshSafetyResetHistory()}\nfunction toggleCriticalAutoHistoryRange(){criticalAutoView.showAll=!criticalAutoView.showAll;$(\'criticalAutoHistoryRangeButton\').textContent=criticalAutoView.showAll?\'恢复近5周\':\'显示历史记录\';refreshCriticalAutoStatus()}\n\n\nconst sqlRefreshWatch={active:false,busy:false,token:0,lastFull:0,lastData:null,started:0};\nlet fullStatePromise=null;\nfunction sqlSeconds(ms){return (Number(ms||0)/1000).toFixed(2)}\nfunction sqlStatusCell(entry){if(!entry)return \'<span class="muted">历史缓存；尚未验证</span>\';let phase=entry.phase,names={queued:\'排队中\',connecting:\'连接/取连接\',querying:\'执行/首批返回\',fetching:\'取余下数据\',validating:\'校验结果\',persisting:\'保存本地缓存\'},timing=entry.timing||{},details=\'连接 \'+sqlSeconds(timing.connect_ms)+\'秒 · 执行/首批 \'+sqlSeconds(timing.execute_ms)+\'秒 · 取数 \'+sqlSeconds(timing.fetch_ms)+\'秒 · 本地 \'+sqlSeconds(timing.persist_ms)+\'秒\';if(names[phase])return \'<span class="muted">\'+names[phase]+\'（\'+sqlSeconds(entry.phase_elapsed_ms)+\'秒）</span>\';if(entry.ok===false||phase===\'failed\')return \'<span class="bad">\'+esc(entry.error||\'查询未完成\')+\'</span><br><span class="muted">\'+details+\'</span>\';if(entry.ok===true)return \'<span class="good">成功</span>\'+(entry.mode===\'upload\'?\'<span class="muted"> · 预测上传已同步</span>\':\'<br><span class="muted">\'+details+(timing.pooled?\' · 连接池\':\'\')+\'</span>\');return \'<span class="muted">历史缓存；尚未验证</span>\'}\nfunction renderSqlSourceStatus(status,serverTime){if(!status)return;if(serverTime)$(\'time\').textContent=\'服务器北京时间 \'+bjTime(serverTime);let working=!!(status.busy||status.pending);$(\'refresh\').disabled=working||sqlRefreshWatch.active;let box=$(\'status\'),opened=!!box.querySelector(\'details\')?.open,scroll=box.querySelector(\'.table-scroll\'),top=scroll?.scrollTop||0,left=scroll?.scrollLeft||0;let sources=[...new Set([...Object.keys(status.sources||{}),...Object.keys(S?.cache||{})])],caption=status.pending?\'等待其他数据库操作\':status.busy?\'正在刷新（\'+(status.completed||0)+\'/\'+(status.total||sources.length)+\'，\'+sqlSeconds(status.elapsed_ms)+\'秒）\':sources.some(s=>status.sources[s]?.ok===false)?\'部分查询异常\':\'等待15分钟刷新 / 手动刷新\';box.innerHTML=\'<details \'+(opened?\'open\':\'\')+\'><summary>SQL信息源状态 · \'+caption+\'</summary>\'+table([\'SQL\',\'上次成功获取（北京时间）\',\'状态 / 错误\'],sources.map(s=>{let st=status.sources?.[s],at=st?.last_success_at||S?.cache?.[s]?.at;return [esc(s),at?esc(bjTime(at)):\'尚无数据\',sqlStatusCell(st)]}))+\'<p class="muted mt-3">数据库信息已内嵌，自动连接，无需用户输入。DC今日窗口：\'+(S?.dc_window_corrected?\'已修正为当日24:00截止\':\'使用原SQL截止当日00:00\')+\'。原SQL使用SYSDATE+8/24，需确认数据库服务器时间基准。</p>\'+(status.last_error?\'<p class="bad mt-2">\'+esc(status.last_error)+\'</p>\':\'\')+\'</details>\';let current=box.querySelector(\'.table-scroll\');if(current){current.scrollTop=top;current.scrollLeft=left}}\nfunction watchSqlRefresh(expected){if(sqlRefreshWatch.active)return;sqlRefreshWatch.active=true;sqlRefreshWatch.started=Date.now();sqlRefreshWatch.lastFull=Date.now();sqlRefreshWatch.lastData=S?.status?.data_version??-1;let token=++sqlRefreshWatch.token;async function tick(){if(token!==sqlRefreshWatch.token)return;try{let r=await api(\'/api/refresh/status\'),status=r.status;if(S){S.status=status;S.server_time=r.server_time}renderSqlSourceStatus(status,r.server_time);let began=(status.refresh_id||0)>=expected;if(!began){if(Date.now()-sqlRefreshWatch.started>30000)throw Error(\'刷新请求尚未开始，请检查服务日志\');setTimeout(tick,2000);return}if(!status.busy&&!status.pending){await connect();sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);return}if(status.data_version!==sqlRefreshWatch.lastData&&Date.now()-sqlRefreshWatch.lastFull>=5000){await connect();sqlRefreshWatch.lastFull=Date.now();sqlRefreshWatch.lastData=S?.status?.data_version??status.data_version}if(Date.now()-sqlRefreshWatch.started>900000){toast(\'仍有SQL执行中，请查看各SQL阶段耗时\');sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);return}setTimeout(tick,2000)}catch(e){sqlRefreshWatch.active=false;renderSqlSourceStatus(S?.status,S?.server_time);toast(\'刷新进度读取失败：\'+e.message)}}setTimeout(tick,400)}\nasync function refreshSQL(){if(sqlRefreshWatch.active){toast(\'正在同步当前刷新进度，请稍候\');return}$(\'refresh\').disabled=true;try{let r=await api(\'/api/refresh\',{});toast(r.already_running?\'已有刷新任务，正在同步其进度\':\'已请求后台刷新；先完成的SQL会先显示\');watchSqlRefresh((r.baseline_refresh_id||0)+(r.already_running?0:1))}catch(e){$(\'refresh\').disabled=false;toast(e.message)}}\n\n\nconst performancePartOrder=[\'dc\',\'cdc\'];\nconst performancePartKeys={dc:[\'dc_eff\'],cdc:[\'goods_in\',\'pick_truck\',\'pick_parcel\',\'pack_parcel\']};\nconst performancePartNames={dc:\'DC效率\',cdc:\'CDC效率\'};\nconst PLACEMENT_DEFAULT_TEXT=\'开放岗位个数：\\n员工 mobility 个数：\\n成功转移员工数：\\n备注：\';\nfunction buildPerformancePartForms(){let lastWeek=isoWeek(addDays(days(S.week)[0],-7));$(\'performanceForm\').innerHTML=\'<div class="grid md:grid-cols-2 gap-4 my-4">\'+performancePartOrder.map(part=>{let id=\'performance_\'+part,fs=S.fields.filter(f=>performancePartKeys[part].includes(f[1]));return \'<div class="form-panel performance-fields-group performance-\'+part+\'" id="form_\'+id+\'"><h3 class="font-bold mb-4">\'+performancePartNames[part]+\'</h3><div class="space-y-4"><div><label>更新周</label><input id="inputWeek_\'+id+\'" type="week" value="\'+lastWeek+\'" onchange="changePeriod(\\\'\'+id+\'\\\')"></div><div><label>更新人员姓名</label><input id="inputEditor_\'+id+\'" maxlength="80" required oninput="markDirty(\\\'\'+id+\'\\\')"></div>\'+fs.map(f=>fieldHtml(id,f)).join(\'\')+\'</div><p id="inputMeta_\'+id+\'" class="muted my-3"></p><div class="flex flex-wrap gap-2"><button id="save_\'+id+\'" onclick="savePerformancePart(\\\'\'+part+\'\\\')">确认更新</button><button onclick="reloadOne(\\\'\'+id+\'\\\')">重新加载</button></div></div>\'}).join(\'\')+\'</div>\';for(let part of performancePartOrder)loadPerformancePart(part)}\nfunction loadPerformancePart(part){let id=\'performance_\'+part,w=$(\'inputWeek_\'+id).value;if(!w)return;let record=S.manual[w]?.performance,meta=S.performance_parts?.[w]?.[part],data=record?.data||{},baseline={};for(let key of performancePartKeys[part]){baseline[key]=data[key]??null;$(\'field_\'+key).value=data[key]??\'\'}formStates[id]={period:w,revision:meta?.revision||0,baseline};let editor=meta?.editor||\'\';if(meta?.legacy||editor===\'系统自动更新（周一08:45）\')editor=\'\';$(\'inputEditor_\'+id).value=editor||localStorage.getItem(\'op_editor_\'+id)||\'\';$(\'inputMeta_\'+id).textContent=meta?\'本组最后更新 \'+bjTime(meta.at)+\' · \'+meta.editor+\' · 本组版本 \'+meta.revision+(meta.legacy?\'（旧整周记录初始化，仅作参考）\':\'\'):\'本组尚无独立更新记录；版本0\';if(typeof captureFormBaseline===\'function\')captureFormBaseline(id);else dirtySections.delete(id)}\nfunction refreshPerformancePartForms(){for(let part of performancePartOrder){let id=\'performance_\'+part;if(!dirtySections.has(id))loadPerformancePart(part)}}\nasync function savePerformancePart(part){let id=\'performance_\'+part;if(!checkState(id))return;let editor=$(\'inputEditor_\'+id);if(!editor.reportValidity())return;let data={};for(let key of performancePartKeys[part]){let el=$(\'field_\'+key);if(!el.reportValidity())return;data[key]=el.value===\'\'?null:Number(el.value)}setSaving(id,true);try{let r=await api(\'/api/performance/part\',{part,week:formStates[id].period,editor:editor.value,revision:formStates[id].revision,baseline:formStates[id].baseline,data});formStates[id].revision=r.revision;dirtySections.delete(id);if(typeof acknowledgeOperation===\'function\')acknowledgeOperation(id);localStorage.setItem(\'op_editor_\'+id,editor.value);markAuditChanged(\'weekly\');toast(performancePartNames[part]+\'已保存，另一效率组未改动\');S=await api(\'/api/state\');render();loadPerformancePart(part)}catch(e){toast(e.message)}finally{setSaving(id,false)}}\n\n\nfunction updateStickyBars(){let header=document.querySelector?.(\'.app-header\'),toolbar=document.querySelector?.(\'.app-toolbar\'),nav=document.querySelector?.(\'.directory\');if(!header||!toolbar||!nav)return;let root=document.documentElement.style,wide=window.matchMedia?.(\'(min-width:1600px)\').matches||window.innerWidth>=1600;root.setProperty(\'--app-header-height\',Math.ceil(header.getBoundingClientRect().height)+\'px\');root.setProperty(\'--app-toolbar-height\',Math.ceil(toolbar.getBoundingClientRect().height)+\'px\');root.setProperty(\'--app-nav-height\',wide?\'0px\':Math.ceil(nav.getBoundingClientRect().height)+\'px\')}\nfunction initStickyBars(){updateStickyBars();if(window.ResizeObserver){let observer=new window.ResizeObserver(updateStickyBars);for(let selector of [\'.app-header\',\'.app-toolbar\',\'.directory\']){let node=document.querySelector?.(selector);if(node)observer.observe(node)}}window.addEventListener?.(\'resize\',updateStickyBars);document.fonts?.ready?.then(updateStickyBars);window.requestAnimationFrame?.(updateStickyBars)}\n\ninitMaintenanceToastPosition();initDisplayAliases();initStickyBars();loadCriticalConnectionInfo();\nconnect();setInterval(connect,15000);window.addEventListener(\'beforeunload\',e=>{if(dirtySections.size){e.preventDefault();e.returnValue=\'\'}});</script></body></html>'

def main():
    global ARGS,DRIVER
    parser=argparse.ArgumentParser(description='DC / CDC 运作看板')
    parser.add_argument('--host',default=os.environ.get('DASHBOARD_HOST','127.0.0.1'))
    parser.add_argument('--port',type=int,default=int(os.environ.get('DASHBOARD_PORT','8501')))
    parser.add_argument('--no-browser',action='store_true')
    parser.add_argument('--original-dc-window',action='store_true')
    ARGS=parser.parse_args()
    try:import oracledb;DRIVER=oracledb
    except ImportError:
        print('缺少Oracle驱动。建议：python -m pip install oracledb')
        if not ARGS.no_browser:
            try:
                import subprocess
                if input('现在安装？[y/N] ').strip().lower()=='y':
                    subprocess.check_call([sys.executable,'-m','pip','install','oracledb'])
                    import oracledb;DRIVER=oracledb
            except Exception as e:print('安装失败，可先进入网页查看错误，再手动安装。',e)
    try:ensure_excel()
    except ValueError as e:
        print(str(e))
        if not ARGS.no_browser:
            try:
                import subprocess
                if input('现在安装Excel依赖？[y/N] ').strip().lower()=='y':
                    subprocess.check_call([sys.executable,'-m','pip','install','openpyxl>=3.1.5,<4','defusedxml>=0.7.1,<1'])
                    ensure_excel()
            except Exception as install_error:print('Excel依赖安装未完成，可手动安装后重启。',install_error)
    if DRIVER and os.environ.get('ORACLE_CLIENT_LIB_DIR'):
        DRIVER.init_oracle_client(lib_dir=os.environ['ORACLE_CLIENT_LIB_DIR'])
    init_db()
    server=ThreadingHTTPServer((ARGS.host,ARGS.port),Handler)
    threading.Thread(target=scheduler,daemon=True).start()
    url=f'http://127.0.0.1:{ARGS.port}'
    print('看板已启动：',url,'\n历史数据目录：',ROOT,'\n关闭本进程会停止自动刷新与周末快照。Ctrl+C退出。')
    print('数据维护页面：',url+'/maintenance','（填写、补录与人工记录）')
    if not ARGS.no_browser:threading.Timer(0.8,lambda:webbrowser.open(url)).start()
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close();shutdown_sql_runtime()

if __name__=='__main__':
    try:main()
    except Exception:
        traceback.print_exc()
        if sys.stdin and sys.stdin.isatty():input('启动失败，按回车退出…')
