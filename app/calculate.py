"""Offline raw-export ingestion, latest-record deduplication and auditable facts."""
import calendar
import csv
import json
import re
import sqlite3
from collections import Counter,defaultdict
from pathlib import Path
from common import SHARED, date_text, month_list, number, previous, rows, text

def channel(path):
    n=path.name.casefold()
    return next((v for k,v in [('passto','Passto'),('reap','Reap'),('strait','StraitsX'),('光子易','光子易')] if k in n),None)

def relevant(path,months):
    # Prefer the containing month directory over download timestamps in filenames.
    s=str(path)
    for part in reversed(path.parts[:-1]):
        if re.fullmatch(r'\d{4}-\d{2}',part):return part in months
        match=re.fullmatch(r'(\d{1,2})月份?',part)
        if match:return any(int(m[-2:])==int(match[1]) for m in months)
    dates=re.findall(r'(?<!\d)(20\d{2})[-年_](\d{1,2})(?!\d)',s)
    if dates:return any(f'{int(y):04}-{int(m):02}' in months for y,m in dates)
    quarters=re.findall(r'Q([1-4])',s)
    if quarters:return any((int(m[-2:])-1)//3+1==int(quarters[-1]) for m in months)
    return True  # Inclusive fallback: rely on each record's date, never filename alone.

def discover(root,months):
    areas={'交易':['消费数据','消费'],'充值':['充值数据','充值'],'开卡':['开卡'],'注册':['注册用户'],'手动卡':['手动开卡']}
    files={kind:[] for kind in areas}
    for kind,folders in areas.items():
        for folder in folders:
            base=root/folder
            if not base.exists():continue
            for p in sorted(base.rglob('*.xlsx')):
                if p.name.startswith('~$'):continue
                if kind=='交易' and any(part.upper() in ('UPW','UWALLET') for part in p.parts):continue
                if kind=='交易' and not channel(p):continue
                if kind in ('注册','手动卡') or relevant(p,months):files[kind].append(p)
        files[kind]=sorted(set(files[kind]))
    return files

def run_raw(root,months,out,rules,log=print,*,reuse_dedup=False):
    root=Path(root);out=Path(out);out.mkdir(parents=True,exist_ok=True)
    if not root.is_dir():raise ValueError('原始数据文件夹不存在')
    wanted=set(months);scan=wanted|{previous(months[0])};files=discover(root,scan)
    audit=Counter();users={};sources=[];active=defaultdict(set);cohorts=defaultdict(Counter)
    metrics={m:Counter() for m in months};present=defaultdict(set);days=defaultdict(set)
    def registration():
        for p in files['注册']:
            count=0
            for r in rows(p):
                count+=1;uid=text(r.get('UID'));date=date_text(r.get('创建日期'))
                if not uid or not date:audit['注册:缺UID或日期']+=1;continue
                if uid not in users or date<users[uid]:users[uid]=date
            sources.append(['注册','UPB',str(p),count]);log(f'注册：{p.name}（{count:,} 行）')
    registration()
    if not files['注册']:raise ValueError('未找到注册用户 Excel，无法计算新增用户和 LTV')
    for uid,date in users.items():
        if date[:7] in wanted:metrics[date[:7]]['registered']+=1
    database=out/'去重临时.sqlite'
    db=sqlite3.connect(database)
    db.execute('CREATE TABLE IF NOT EXISTS records(kind TEXT,key TEXT,stamp TEXT,mtime REAL,source TEXT,payload TEXT,PRIMARY KEY(kind,key))')
    db.execute('PRAGMA synchronous=OFF')
    if not reuse_dedup:db.execute('DELETE FROM records')
    # source tie-break is explicit; conflicting equal-time records are listed in audit.
    def ingest(kind,p):
        ch=channel(p) if kind=='交易' else 'UPB';n=0;modified=p.stat().st_mtime
        required={'交易':{'业务类型','订单类型','交易状态','交易时间'},'充值':{'状态','创建时间','实付金额'},'开卡':{'卡状态','实付开卡费'}}[kind]
        for r in rows(p):
            if n==0 and not required.issubset(r):raise ValueError(f'{p.name} 缺少必要列：{required-set(r)}')
            n+=1
            key=text(r.get('ID') or r.get('主ID') or r.get('交易唯一ID')) if kind=='交易' else text(r.get('订单号') or r.get('ID'))
            if not key:audit[kind+':缺主键']+=1;continue
            stamp=date_text(r.get('更新时间') or r.get('平台入账时间') or r.get('交易时间')) if kind=='交易' else date_text((r.get('开卡成功时间') or r.get('申请时间')) if kind=='开卡' else (r.get('更新时间') or r.get('创建时间')))
            key=(ch+':'+key) if kind=='交易' else key
            payload=json.dumps({k:text(v) for k,v in r.items()},ensure_ascii=False,sort_keys=True)
            old=db.execute('SELECT stamp,mtime,payload FROM records WHERE kind=? AND key=?',(kind,key)).fetchone()
            if old:
                audit[kind+':重复记录']+=1
                if old[0]==stamp and old[2]!=payload:audit[kind+':同时间内容冲突']+=1
                if (stamp,modified)<(old[0],old[1]):continue
            db.execute('INSERT OR REPLACE INTO records VALUES(?,?,?,?,?,?)',(kind,key,stamp,modified,str(p),payload))
        db.commit();sources.append([kind,ch,str(p),n]);log(f'{kind}：{p.name}（{n:,} 行）')
        # A zero-row daily export still counts as a present day/source.
        found=re.search(r'(20\d{2}-\d{2}-\d{2})',p.name)
        if found:
            date=found[1]
            if date[:7] in scan:days[(kind,ch,date[:7])].add(date)
        if kind=='交易':present['交易渠道'].add(ch)
    if not reuse_dedup:
        for kind in ('交易','充值','开卡'):
            for p in files[kind]:ingest(kind,p)
    else:
        # Internal recovery only, for the identical unchanged input set. The UI
        # always starts a clean job. A failed run's dedup database can be reused.
        if not db.execute('SELECT COUNT(*) FROM records').fetchone()[0]:raise ValueError('没有可恢复的去重数据')
        for kind,ch,p,count in db.execute("SELECT kind,CASE WHEN kind='交易' THEN substr(key,1,instr(key,':')-1) ELSE 'UPB' END,source,COUNT(*) FROM records GROUP BY kind,source"):
            sources.append([kind,ch,p,count])
        for kind in ('交易','充值','开卡'):
            for p in files[kind]:
                found=re.search(r'(20\d{2}-\d{2}-\d{2})',p.name)
                if found:days[(kind,channel(p) if kind=='交易' else 'UPB',found[1][:7])].add(found[1])
        audit['内部恢复:复用已读取的去重记录']=1
    shared_names={''.join(s.split()).casefold() for s in rules['shared']}
    handles=[];writers={}
    heads={
      '交易':['月份','渠道','交易ID','交易时间','UID','注册月份','历史代理商','业务类型','交易状态','原始交易币种','交易金额USD','指定共享卡','FX','共享卡计费金额USD','FX计费金额USD','来源文件'],
      '充值':['月份','订单号','UID','注册月份','充值本金USDT','源手续费USDT','来源文件'],
      '开卡':['月份','订单号','UID','注册月份','卡类型','卡状态','归月日期依据','实付开卡费','卡成本','是否付费','开卡利润','来源文件']}
    for kind,head in heads.items():
        h=(out/(kind+'_逐笔.csv')).open('w',encoding='utf-8-sig',newline='');handles.append(h);writers[kind]=csv.writer(h);writers[kind].writerow(head)
    def cohort_add(uid,m,**facts):
        cm=users.get(uid,'')[:7]
        if cm and cm<=m:
            cohorts[(cm,m)].update(facts)
        else:audit['利润:UID未匹配或早于注册']+=1
        return cm
    all_card_ids=set();all_card_orders=set()
    for kind,key,source,payload in db.execute('SELECT kind,key,source,payload FROM records ORDER BY kind,key'):
        r=json.loads(payload)
        if kind=='交易':
            ch,key=key.split(':',1);date=date_text(r.get('交易时间'));m=date[:7]
            if m not in scan:continue
            present[(kind,m)].add(ch)
            if r.get('业务类型') not in ('消费','取现'):audit['交易:排除业务类型']+=1;continue
            if r.get('交易状态') not in ('预授权成功','结算'):audit['交易:排除状态']+=1;continue
            if r.get('订单类型')!='主订单' or r.get('收支类型')!='支出':audit['交易:排除非主单或非支出']+=1;continue
            # STX's USD ledger amount uses 交易原始金额; FX uses 原始交易币种.
            af,cf=('交易原始金额','交易原始币种') if ch=='StraitsX' and '交易原始金额' in r else ('交易金额','交易币种')
            if r.get(cf)!=('HKD' if ch=='Passto' else 'USD'):audit['交易:账务币种不符']+=1;continue
            amount=number(r.get(af))
            if amount<0:audit['交易:负金额']+=1;continue
            uid=text(r.get('用户UID'))
            if uid:active[m].add(uid)
            if m not in wanted:continue
            usd=amount*(rules['hkd_usd'] if ch=='Passto' else 1)
            proxy=r.get('历史所属代理商') or r.get('历史代理商名称') or r.get('所属代理商') or ''
            shared=int(''.join(proxy.split()).casefold() in shared_names)
            original=r.get('原始币种' if ch=='Passto' else '原始交易币种','')
            base=rules['fx_bases'].get(ch);missing=int(not original or not base);fx=int(not missing and original.upper()!=base.upper())
            x=metrics[m];x['volume']+=usd;x['tx_count']+=1;x['shared']+=usd*shared;x['fx']+=usd*fx;x['fx_missing']+=missing
            if r['业务类型']=='取现':x['withdrawal']+=usd;x['withdrawal_count']+=1
            cm=cohort_add(uid,m,shared=usd*shared,fx=usd*fx)
            writers[kind].writerow([m,ch,key,date,uid,cm,proxy,r['业务类型'],r['交易状态'],original,usd,shared,fx,usd*shared,usd*fx,source])
        elif kind=='充值':
            m=date_text(r.get('创建时间'))[:7]
            if m not in wanted:continue
            present[(kind,m)].add('UPB')
            if r.get('状态')!='充值/抵押成功':audit['充值:排除状态']+=1;continue
            if r.get('实付币种')!='USDT' or r.get('手续费币种') not in ('USDT','',None):audit['充值:币种不符']+=1;continue
            principal=number(r.get('实付金额'));fee=number(r.get('充值手续费'),optional=True)
            if principal<0:audit['充值:负本金']+=1;continue
            uid=text(r.get('用户UID'));cm=cohort_add(uid,m,principal=principal)
            x=metrics[m];x['recharge_orders']+=1;x['principal']+=principal;x['recharge_fee']+=fee or 0
            if fee is None:audit['充值:未填写源手续费']+=1
            writers[kind].writerow([m,key,uid,cm,principal,fee,source])
        else:
            all_card_orders.add(key)
            if r.get('卡ID'):all_card_ids.add(text(r['卡ID']))
            success=date_text(r.get('开卡成功时间'));date=success or date_text(r.get('申请时间'));m=date[:7]
            if m not in wanted:continue
            present[(kind,m)].add('UPB')
            if r.get('卡状态') not in ('开卡成功','开卡完成','制卡中','待激活'):audit['开卡:排除状态']+=1;continue
            if r.get('开卡费币种') not in ('USDT','USD'):audit['开卡:币种不符']+=1;continue
            fee=number(r.get('实付开卡费'));typ=r.get('实/虚卡','');paid=fee>0
            if fee<0:audit['开卡:负开卡费']+=1;continue
            if '实体' in typ:typ,cost='实体卡',rules['physical_cost']
            elif '虚拟' in typ:typ,cost='虚拟卡',rules['virtual_cost']
            else:audit['开卡:卡类型未知']+=1;continue
            cost=cost if paid else 0;uid=text(r.get('用户ID') or r.get('用户UID'))
            x=metrics[m];x['paid_cards' if paid else 'zero_cards']+=1;x['card_fee']+=fee if paid else 0;x['card_cost']+=cost
            cm=cohort_add(uid,m,card_fee=fee if paid else 0,card_cost=cost)
            writers[kind].writerow([m,key,uid,cm,typ,r['卡状态'],'开卡成功时间' if success else '申请时间',fee,cost,int(paid),fee-cost if paid else 0,source])
    # Manual paid cards: only confirmed receipts, binding success, and not in normal exports.
    manual={}
    for p in files['手动卡']:
        n=0
        for r in rows(p):
            n+=1;key=text(r.get('订单号'))
            if not key:audit['手动卡:缺订单号']+=1;continue
            stamp=date_text(r.get('绑卡时间') or r.get('申请日期'))
            if key not in manual or stamp>=manual[key][0]:manual[key]=(stamp,r,str(p))
        sources.append(['手动卡','UPB',str(p),n])
    for key,(date,r,source) in manual.items():
        m=date[:7]
        if m not in wanted:continue
        if key in all_card_orders or text(r.get('用户卡片ID')) in all_card_ids:audit['手动卡:已在普通开卡数据']+=1;continue
        fee=number(r.get('已收取金额'),optional=True)
        if fee is None or fee<=0:audit['手动卡:无已确认实收']+=1;continue
        if r.get('订单状态')!='绑定成功':audit['手动卡:非绑定成功']+=1;continue
        name=text(r.get('卡名称'))
        if '虚拟' in name:typ,cost='虚拟卡',rules['virtual_cost']
        elif '实体' in name or '金属' in name:typ,cost='实体卡',rules['physical_cost']
        else:audit['手动卡:卡类型未知']+=1;continue
        uid=text(r.get('UID'));cm=cohort_add(uid,m,card_fee=fee,card_cost=cost)
        x=metrics[m];x['paid_cards']+=1;x['card_fee']+=fee;x['card_cost']+=cost;audit['手动卡:额外纳入付费']+=1
        writers['开卡'].writerow([m,key,uid,cm,typ,'开卡成功','绑卡时间',fee,cost,1,fee-cost,source])
    for h in handles:h.close()
    db.close();database.unlink(missing_ok=True)
    # Coverage is not proof that every export is complete. Explicitly warn about gaps.
    messages=[]
    for m in months:
        x=metrics[m];x['active']=len(active[m]);x['cumulative_raw']=sum(d[:7]<=m for d in users.values())
        registration_seen=any(d[:7]==m for d in users.values()) or any(m in p.name for p in files['注册'])
        if not registration_seen:
            x['registered']=None
            messages.append(f'{m}：未找到当月注册记录或明确标注当月的注册导出，新增注册人数不推定为0。')
        else:x.setdefault('registered',0)
        pm=previous(m)
        current_exists=present.get(('交易',m)) or any(k=='交易' and mm==m for k,ch,mm in days)
        previous_exists=present.get(('交易',pm)) or any(k=='交易' and mm==pm for k,ch,mm in days)
        if current_exists and previous_exists:
            x['added']=len(active[m]-active[pm]);x['lost']=len(active[pm]-active[m]);x['net']=len(active[m])-len(active[pm])
        else:messages.append(f'{m}：未找到本月或上月交易明细，新增/流失/净变动不推算。')
        required={'交易':['volume','withdrawal','tx_count','withdrawal_count','shared','fx','fx_missing','active'],
                  '充值':['recharge_orders','principal','recharge_fee'],'开卡':['paid_cards','zero_cards','card_fee','card_cost']}
        for kind,keys in required.items():
            exists=present.get((kind,m)) or any(k==kind and mm==m for k,ch,mm in days)
            for key in keys:
                if exists:x.setdefault(key,0)
                else:x[key]=None
            if not exists:messages.append(f'{m}：没有{kind}来源，相关计算留空。')
        for ch in ('Passto','Reap','StraitsX'):
            if ch not in present.get(('交易',m),set()) and not days.get(('交易',ch,m)):messages.append(f'{m}：未发现 {ch} 交易来源。')
        for (kind,ch,mm),seen_days in days.items():
            if mm==m and len(seen_days)<calendar.monthrange(int(m[:4]),int(m[-2:]))[1]:messages.append(f'{m} {kind}/{ch}：逐日文件覆盖 {len(seen_days)} 天，请核对完整性。')
        if x.get('fx_missing'):messages.append(f'{m}：{x["fx_missing"]} 笔 FX 不能判定（含光子易定义待确认），未计相应 FX 利润。')
    result={'metrics':{m:dict(v) for m,v in metrics.items()},'cohorts':[(a,b,dict(v)) for (a,b),v in sorted(cohorts.items())],
            'audit':dict(audit),'sources':sources,'messages':messages,'rules':rules,'months':months}
    (out/'计算结果.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
    (out/'复核提示.txt').write_text('\n'.join(messages+['\n筛选审计：',json.dumps(dict(audit),ensure_ascii=False,indent=2)]))
    with (out/'源文件清单.csv').open('w',encoding='utf-8-sig',newline='') as h:
        writer=csv.writer(h);writer.writerow(['业务','渠道','文件','源记录数']);writer.writerows(sources)
    for s in messages:log(s)
    return result
