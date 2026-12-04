"""Shared, offline data contracts. No network or Codex runtime is used."""
import calendar
import datetime as dt
import json
import re
from pathlib import Path
from openpyxl import load_workbook

HOME = Path(__file__).resolve().parent.parent
DEFAULT_SOURCE = HOME / 'examples/demo_monthly.xlsx'
DEFAULT_ROOT = HOME / 'data/UPB'
SHARED = ['Demo Shared Merchant']
RULES = dict(hkd_usd=.1282, recharge_rate=.003, shared_rate=.003, fx_rate=.01,
             physical_cost=35., virtual_cost=1.5, fx_bases={'Passto':'HKD','Reap':'USD','StraitsX':'SGD','光子易':None}, shared=SHARED)

def text(v):
    if v is None: return ''
    if isinstance(v, (dt.datetime, dt.date)): return v.isoformat(sep=' ') if isinstance(v,dt.datetime) else v.isoformat()
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def number(v, optional=False):
    if v is None or str(v).strip() in ('','--','—','-'):
        if optional: return None
        raise ValueError('金额缺失')
    x=float(str(v).replace(',',''))
    if not __import__('math').isfinite(x): raise ValueError('金额不是有限数')
    return x

def date_text(v):
    s=text(v).replace('/','-').replace('T',' ')
    if not s: return ''
    if re.match(r'^\d{4}-\d{1,2}-\d{1,2}',s):
        d=re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})(.*)',s)
        y,m,day=map(int,d.groups()[:3]); dt.date(y,m,day)
        return f'{y:04}-{m:02}-{day:02}'+d[4]
    try:
        n=float(s)
        if 20000<n<90000: return (dt.datetime(1899,12,30)+dt.timedelta(days=n)).isoformat(sep=' ')
    except ValueError: pass
    raise ValueError(f'无法识别日期：{s}')

def previous(month):
    d=dt.date.fromisoformat(month+'-01')-dt.timedelta(days=1)
    return d.strftime('%Y-%m')

def month_list(start,end):
    dt.date.fromisoformat(start+'-01');dt.date.fromisoformat(end+'-01')
    result=[];cur=start
    while cur<=end:
        result.append(cur);y,m=map(int,cur.split('-'));cur=f'{y+(m==12):04}-{m%12+1:02}'
    return result

ALIASES={'父ID(列表中ID列取该字段)':'ID','业务类型名':'业务类型','订单类型名':'订单类型',
 '交易状态名':'交易状态','收支类型名':'收支类型','收支类型文本':'收支类型','交易币种名称':'交易币种',
 '原始交易币种名称':'原始交易币种','手续费币种名称':'手续费币种','更新时间(交易)':'更新时间',
 '创建时间(平台入账时间)':'平台入账时间'}

def rows(path):
    """Reset stale A1 dimensions. Only sheet one, matching the exports' contract."""
    w=load_workbook(path,read_only=True,data_only=True)
    try:
        s=w.worksheets[0];s.reset_dimensions();it=s.values
        headers=[ALIASES.get(text(v),text(v)) for v in next(it,())]
        for line in it:
            if any(v is not None for v in line): yield dict(zip(headers,line))
    finally: w.close()

# Stable metric keys decouple user row insertions from the calculations and image.
LABELS={
 'registered':'新增注册用户','cumulative':'月末累计注册用户','active':'交易活跃用户（去重 UID）','active_rate':'交易活跃率',
 'volume':'消费＋取现交易金额（USD）','withdrawal':'其中取现金额（USD）','tx_count':'交易笔数','withdrawal_count':'其中取现笔数',
 'ticket':'笔均交易金额（USD）','per_active':'活跃用户人均交易金额（USD）','paid_cards':'付费成功开卡数（张）',
 'zero_cards':'零费成功卡数（审计）','offline_cards':'线下开卡数量','cards_total':'累计卡数','card_fee':'实收开卡费（USDT）',
 'card_cost':'开卡成本（USD）','recharge_orders':'成功充值单数','principal':'充值本金（USDT）','recharge_fee':'实际充值手续费（USDT）',
 'shared':'指定共享卡消费＋取现（USD）','fx':'FX 消费＋取现（USD）','sediment':'沉淀资金','balance':'月末客户资金余额',
 'average':'平均账户余额','api':'累计 API 数','card_profit':'开卡利润（USD）','recharge_profit':'充值利润（USD）',
 'shared_profit':'指定共享卡消费利润（USD）','fx_profit':'FX 消费利润（USD）','profit':'总利润（USD）',
 'm0_profit':'当月新用户 M0 利润（USD）','m0':'当月 LTV / M0（USD/新用户）','observed_profit':'已观察累计利润',
 'ltv':'已观察 LTV','fx_missing':'FX 无法判定笔数（审计）','added':'较上月新增活跃用户（去重 UID）',
 'lost':'较上月流失活跃用户（去重 UID）','net':'活跃用户净变动（去重 UID）'}

def normalize(s): return re.sub(r'[\s＋+]','',text(s)).replace('／','/')

def snapshot(path):
    w=load_workbook(path,read_only=True,data_only=True)
    try:
        s=w['UPB月报'];data=list(s.values);header=next(i for i,r in enumerate(data) if text(r[0])=='指标')
        columns={c:text(v) for c,v in enumerate(data[header]) if re.fullmatch(r'\d{4}-\d{2}',text(v))}
        result={m:{} for m in columns.values()};reverse={normalize(v):k for k,v in LABELS.items()}
        for row in data:
            label=normalize(row[0]);key=reverse.get(label)
            if '累计利润' in label and label.startswith('该批用户截至'): key='observed_profit'
            if label.startswith('截至') and '已观察LTV' in label: key='ltv'
            if key:
                for c,m in columns.items():result[m][key]=row[c] if c<len(row) else None
        cohorts={}
        if '同期群月度' in w.sheetnames:
            for row in list(w['同期群月度'].values)[5:]:
                if row[0] and re.fullmatch(r'\d{4}-\d{2}',text(row[0])):
                    cohorts[(text(row[0]),text(row[1]))]=dict(zip(['card_fee','card_cost','principal','shared','fx'],row[3:8]))
        elif '注册同期群' in w.sheetnames:
            # Existing workbook: detail header followed by cohort × business month.
            for row in w['注册同期群'].values:
                if len(row)>7 and re.fullmatch(r'\d{4}-\d{2}',text(row[0])) and re.fullmatch(r'\d{4}-\d{2}',text(row[1])):
                    cohorts[(text(row[0]),text(row[1]))]=dict(zip(['principal','shared','fx','card_fee','card_cost'],row[3:8]))
        return result,cohorts
    finally:w.close()

def load_config():
    c={};rules={**RULES,'fx_bases':dict(RULES['fx_bases'])}
    for name in ('settings.example.json','设置.json','settings.local.json'):
        p=HOME/name
        if not p.exists():continue
        part=json.loads(p.read_text(encoding='utf-8'))
        c.update({k:v for k,v in part.items() if k!='rules'})
        incoming=part.get('rules',{})
        rules.update({k:v for k,v in incoming.items() if k!='fx_bases'})
        rules['fx_bases'].update(incoming.get('fx_bases',{}))
    return c,rules

def local_path(value):
    p=Path(value).expanduser()
    return p if p.is_absolute() else HOME/p
