"""Create a formula-based monthly report, preserving historical manual facts."""
from pathlib import Path
from collections import Counter
from openpyxl.utils import get_column_letter as letter
from common import LABELS,snapshot,previous,month_list
from xlsx import Formula as F,save

GROUPS=[('用户增长与活跃',['registered','cumulative','active','active_rate','added','lost','net']),
 ('交易规模与结构',['volume','withdrawal','tx_count','withdrawal_count','ticket','per_active']),
 ('付费开卡',['paid_cards','zero_cards','offline_cards','cards_total','card_fee','card_cost']),
 ('充值与计费交易额',['recharge_orders','principal','recharge_fee','shared','fx']),
 ('资金与 API',['sediment','balance','average','api']),
 ('四项利润',['card_profit','recharge_profit','shared_profit','fx_profit','profit']),
 ('注册同期群 LTV',['m0_profit','m0','observed_profit','ltv','fx_missing'])]
NOTES={
 'registered':'当月最早创建日期的唯一UID数；与历史注册文件一起去重。',
 'cumulative':'保留已提供月末快照；新月份为上月累计人数＋本月新增人数。原始注册累计人数另在复核提示核对。',
 'active':'消费/取现、预授权成功/结算、主订单、支出；同渠道ID取最新，再跨渠道UID去重。',
 'active_rate':'交易活跃用户÷月末累计注册用户。',
 'added':'本月交易UID集合－上月交易UID集合；包含回流用户，不等于当月新注册。',
 'lost':'上月交易UID集合－本月交易UID集合。','net':'较上月新增活跃－较上月流失活跃。',
 'volume':'有效消费＋取现支出总额；同渠道交易ID取最新，Passto账务HKD×汇率；不单独冲减退款。',
 'withdrawal':'同一有效筛选中业务类型为取现的金额。','tx_count':'同一有效筛选下唯一渠道＋交易ID数。',
 'withdrawal_count':'有效取现交易ID数。','ticket':'消费＋取现交易金额÷交易笔数。','per_active':'消费＋取现交易金额÷活跃UID人数。',
 'paid_cards':'开卡成功/开卡完成/制卡中/待激活，实付费>0；订单取最新，成功时间优先，否则申请时间。手动卡另核对已收取金额与卡ID。',
 'zero_cards':'有效状态且实付开卡费=0的审计张数，不计付费卡利润。',
 'offline_cards':'用户手工补录；不会重复并入付费开卡或按人数猜测利润。',
 'cards_total':'用户补录的月末卡存量；不从付费张数自动滚推。','card_fee':'有效付费卡实际实收开卡费；USDT暂按USD。',
 'card_cost':'付费实体卡张数×实体单卡成本＋付费虚拟卡张数×虚拟单卡成本；历史无明细时保留已核定成本快照。',
 'recharge_orders':'订单取最新，充值/抵押成功，实付币种USDT；手续费币种若有值必须为USDT。',
 'principal':'合格成功充值订单的实付金额合计；不是到账金额。','recharge_fee':'源数据的充值手续费，仅展示，不重复加入利润。',
 'shared':'指定共享商户的合格消费＋取现USD金额；商户名称忽略空白与大小写。',
 'fx':'原始币种Reap非USD、STX非SGD、Passto非HKD；无法判定的不计FX并列入审计。',
 'sediment':'手动补录的月末快照，缺失标手动填写。','balance':'手动补录的月末快照，缺失标手动填写。',
 'average':'月末客户资金余额÷月末累计注册用户；旧版已有补录值保留。','api':'手动补录的累计API数，缺失标手动填写。',
 'card_profit':'实收开卡费－开卡成本。','recharge_profit':'充值本金×参数页充值利润率（默认0.3%）。',
 'shared_profit':'指定共享卡消费＋取现×共享利润率（默认0.3%）。','fx_profit':'FX消费＋取现×FX利润率（默认1%）。',
 'profit':'开卡利润＋充值利润＋共享消费利润＋FX利润；共享且FX的交易可分别产生两项利润。缺一项不当作0。',
 'm0_profit':'按UID归属注册批次，该批用户注册当月的四项利润；明细见同期群月度。',
 'm0':'当月注册批次M0利润÷该批新增注册人数。','observed_profit':'该注册批次从注册月至报告截止月的累计四项利润。',
 'ltv':'该注册批次已观察累计利润÷该批新增注册人数，不是每月固定利润。',
 'fx_missing':'原始币种缺失或渠道FX基准未确认的合格交易笔数。'}
FACTS=[k for k in LABELS if k not in {'active_rate','ticket','per_active','card_profit','recharge_profit','shared_profit','fx_profit','profit','m0_profit','m0','observed_profit','ltv','net'}]

def build(baseline,result,out,log=print):
    base,cohorts=snapshot(baseline);rules=result['rules'];selected=result['months'];cutoff=max(selected)
    data={m:dict(v) for m,v in base.items() if m<=cutoff}
    before={m:dict(v) for m,v in data.items()}
    # Replace selected business months, never accumulate them twice on a repeated run.
    for key in list(cohorts):
        if key[1] in selected:del cohorts[key]
    for a,b,v in result['cohorts']:cohorts[(a,b)]=v
    for m in selected:
        x=data.setdefault(m,{});new=result['metrics'][m];x.update({k:v for k,v in new.items() if k!='cumulative_raw'})
        prior=data.get(previous(m),{}).get('cumulative')
        if isinstance(prior,(int,float)) and isinstance(new.get('registered'),(int,float)):x['cumulative']=prior+new['registered']
        elif not isinstance(new.get('registered'),(int,float)):x['cumulative']=None
        elif 'cumulative' not in x:x['cumulative']=new['cumulative_raw']
        raw=new['cumulative_raw']
        if x.get('cumulative')!=raw:result['messages'].append(f'{m}：报表累计注册 {x.get("cumulative")} 与原始文件累计UID {raw} 不同，请检查历史注册覆盖范围。')
        for key in ('added','lost','net'):
            if key not in new:x[key]=None  # don't retain a stale old movement
        prior_active=data.get(previous(m),{}).get('active')
        if isinstance(new.get('active'),(int,float)) and isinstance(new.get('net'),(int,float)) and isinstance(prior_active,(int,float)) and new['active']-new['net']!=prior_active:
            result['messages'].append(f'{m}：上月原始交易明细活跃人数与基准月报不一致，活跃变动留待复核；请把上月一并重算。')
            for key in ('added','lost','net'):x[key]=None
        for key in ('offline_cards','cards_total','sediment','balance','api'):x.setdefault(key,None)
        balance=x.get('balance');total=x.get('cumulative')
        if isinstance(balance,(int,float)) and isinstance(total,(int,float)) and total:x['average']=balance/total
    periods=sorted(data);keys=list(LABELS)
    for m,x in data.items():
        if x.get('card_cost') is None and isinstance(x.get('card_fee'),(int,float)) and isinstance(x.get('card_profit'),(int,float)):
            x['card_cost']=x['card_fee']-x['card_profit']
    facts=[[],['UPB 月度底数'],['原始数据生成的底数与历史已提供快照；手工快照在此补录。'],[],['指标']+periods+['来源 / 说明']]
    factrow={}
    for k in FACTS:
        factrow[k]=len(facts)+1;facts.append([LABELS[k]]+[data[m].get(k) for m in periods]+[NOTES[k]])
    main=[[],[f'UPB 历史月度经营数据（截至 {cutoff}）'],['金额单位USD；USDT暂按USD；右侧有计算口径，四项利润参数单列。'],[],['指标']+periods+['计算逻辑 / 来源']]
    mainrow={};bands=[]
    for group,items in GROUPS:
        bands.append(len(main)+1);main.append([group])
        for k in items:mainrow[k]=len(main)+1;main.append([LABELS[k]]+[None]*len(periods)+[NOTES[k]])
    main[mainrow['observed_profit']-1][0]=f'该批用户截至 {cutoff} 累计利润（USD）'
    main[mainrow['ltv']-1][0]=f'截至 {int(cutoff[-2:])} 月已观察 LTV（USD/新用户）'
    rows_c=[[],['注册同期群月度核算'],['按UID归属注册月；每笔业务归到业务发生月；无法匹配UID的利润不分摊。'],[],
        ['注册月份','业务月份','注册人数','开卡实收','开卡成本','充值本金','共享计费额','FX计费额','开卡利润','充值利润','共享利润','FX利润','总利润']]
    cohortfacts={}
    for (cm,m),v in sorted(cohorts.items()):
        if m>cutoff:continue
        r=len(rows_c)+1;a=[v.get(k,0) or 0 for k in ['card_fee','card_cost','principal','shared','fx']]
        profits=[a[0]-a[1],a[2]*rules['recharge_rate'],a[3]*rules['shared_rate'],a[4]*rules['fx_rate']]
        rows_c.append([cm,m,data.get(cm,{}).get('registered'),*a,F(f'D{r}-E{r}',profits[0]),F(f'F{r}*参数!$B$7',profits[1]),F(f'G{r}*参数!$B$8',profits[2]),F(f'H{r}*参数!$B$9',profits[3]),F(f'SUM(I{r}:L{r})',sum(profits))])
        cohortfacts[(cm,m)]=sum(profits)
    coend=len(rows_c)
    results={}
    def numeric(v):return isinstance(v,(int,float))
    for col,m in enumerate(periods,2):
        c=letter(col);x=data[m];v={}
        def direct(k):
            value=x.get(k);ref=f"'月度底数'!{c}{factrow[k]}"
            v[k]=value
            return F(f'IF(ISNUMBER({ref}),{ref},"手动填写")',value if numeric(value) else '手动填写')
        for k in FACTS:main[mainrow[k]-1][col-1]=direct(k)
        def calc(k,formula,needed,fn):
            ok=all(numeric(v.get(n)) for n in needed)
            try:value=fn() if ok else '手动填写'
            except ZeroDivisionError:value='n.a.'
            v[k]=value
            main[mainrow[k]-1][col-1]=F(formula,value)
        def r(k):return c+str(mainrow[k])
        def guarded(expr,needed,missing='手动填写'):
            cond=','.join(f'ISNUMBER({r(k)})' for k in needed)
            return f'IF(AND({cond}),IFERROR({expr},"n.a."),"{missing}")'
        for k,a,b in [('active_rate','active','cumulative'),('ticket','volume','tx_count'),('per_active','volume','active')]:calc(k,guarded(f'{r(a)}/{r(b)}',[a,b]),[a,b],lambda a=a,b=b:v[a]/v[b])
        calc('net',guarded(f'{r("added")}-{r("lost")}', ['added','lost']),['added','lost'],lambda:v['added']-v['lost'])
        calc('card_profit',guarded(f'{r("card_fee")}-{r("card_cost")}', ['card_fee','card_cost']),['card_fee','card_cost'],lambda:v['card_fee']-v['card_cost'])
        for k,basekey,param in [('recharge_profit','principal',7),('shared_profit','shared',8),('fx_profit','fx',9)]:
            rate=rules[{'recharge_profit':'recharge_rate','shared_profit':'shared_rate','fx_profit':'fx_rate'}[k]]
            calc(k,guarded(f'{r(basekey)}*参数!$B${param}',[basekey]),[basekey],lambda basekey=basekey,rate=rate:v[basekey]*rate)
        parts=['card_profit','recharge_profit','shared_profit','fx_profit']
        calc('profit',guarded('+'.join(r(k) for k in parts),parts),parts,lambda:sum(v[k] for k in parts))
        have=any(cm==m for cm,mm in cohortfacts)
        for key,same in [('m0_profit',True),('observed_profit',False)]:
            amount=sum(p for (cm,mm),p in cohortfacts.items() if cm==m and (mm==m if same else mm<=cutoff))
            crit=f'同期群月度!$B$6:$B${coend},{c}$5' if same else f'同期群月度!$B$6:$B${coend},"<="&"{cutoff}"'
            formula=f'SUMIFS(同期群月度!$M$6:$M${coend},同期群月度!$A$6:$A${coend},{c}$5,{crit})'
            val=amount if have else x.get(key)
            v[key]=val
            main[mainrow[key]-1][col-1]=F(formula,amount) if have else val
        for k,p in [('m0','m0_profit'),('ltv','observed_profit')]:calc(k,guarded(f'{r(p)}/{r("registered")}',[p,'registered']),[p,'registered'],lambda p=p:v[p]/v['registered'])
        results[m]=v
    params=[[],['UPB 四项利润参数'],['默认值来自已确认口径；修改后Excel四项利润及LTV公式会联动。'],[],['参数','数值','说明'],
      ['Passto HKD→USD',rules['hkd_usd'],'换汇在原始明细处理时完成；改汇率需要重新计算原始数据。'],
      ['充值利润率',rules['recharge_rate'],'充值本金×0.3%'],['共享消费利润率',rules['shared_rate'],'指定共享消费＋取现×0.3%'],
      ['FX利润率',rules['fx_rate'],'已确认FX交易额×1%'],['实体卡成本',rules['physical_cost'],'改成本需重新计算原始数据，明细成本快照不会自动改。'],
      ['虚拟卡成本',rules['virtual_cost'],'同上'],['光子易FX基准',rules['fx_bases'].get('光子易') or '待确认','未确认时不计其FX利润'],
      ['共享商户',' / '.join(rules['shared']),'名称忽略空白和大小写']]
    audit=[[],['复核与来源'],['原始文件不修改；本次覆盖范围、异常及与原表差异列在此。'],[],['项目','内容']]
    audit.extend([['计算月份',', '.join(selected)],['基准月报',str(baseline)]])
    audit.extend([['提示',s] for s in result['messages']])
    audit.extend([[k,v] for k,v in result['audit'].items()])
    for m in selected:
        for k in FACTS:
            a=before.get(m,{}).get(k);b=data[m].get(k)
            if numeric(a) and numeric(b) and abs(a-b)>.0001:audit.append([f'{m} {LABELS[k]}',f'原表 {a} → 本次 {b}'])
    source=[[],['本次源文件'],[],[],['业务','渠道','文件','源记录数'],*result['sources']]
    widths={1:42,len(periods)+2:105}
    formats={mainrow[k]:6 if k=='active_rate' else 5 if k in ['registered','cumulative','active','added','lost','net','paid_cards','zero_cards','offline_cards','cards_total','recharge_orders','api','tx_count','withdrawal_count','fx_missing'] else 4 for k in mainrow}
    sheets=[dict(name='UPB月报',rows=main,bands=bands,widths=widths,formats=formats),
            dict(name='月度底数',rows=facts,widths=widths),dict(name='同期群月度',rows=rows_c,widths={1:16,2:16}),
            dict(name='参数',rows=params,widths={1:24,2:90,3:105}),dict(name='复核与来源',rows=audit,widths={1:45,2:140}),
            dict(name='源文件清单',rows=source,widths={1:16,2:16,3:140,4:18})]
    save(out,sheets)
    log(f'已生成含公式的月报：{Path(out).name}')
    return results
