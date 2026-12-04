"""Reproducible synthetic workbook and README image; no production inputs."""
import sys
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'app'))
from common import LABELS
from xlsx import save
from render import render

def generate():
    periods=[f'2025-{m:02}' for m in range(1,13)]+[f'2026-{m:02}' for m in range(1,12)]
    facts={};cumulative=0;cards_total=0;prior_active=0
    for index,period in enumerate(periods):
        month=int(period[-2:]);current=period.startswith('2026')
        registered=60+month*10 if current else 19+month
        cumulative+=registered
        active=100+month*20 if current else 8+month*2
        paid=15+month if current else 5+month
        offline=8 if period=='2026-11' else None
        cards_total+=paid+(offline or 0)
        volume=60000+25000*month if current else 5000+2000*month
        principal=80000+month*3000 if current else 7000+2500*month
        shared=volume*.15;fx=volume*.65
        fee=paid*5;cost=paid*1.5
        card_profit=fee-cost;recharge_profit=principal*.003;shared_profit=shared*.003;fx_profit=fx*.01
        m0=1.5+.04*month if current else None
        ltv=m0+(11-month)*.24 if current else None
        balance=principal*.18
        facts[period]=dict(registered=registered,cumulative=cumulative,active=active,active_rate=active/cumulative,
            added=active-prior_active+8,lost=8,net=active-prior_active,volume=volume,withdrawal=volume*.02,
            tx_count=1000+month*130 if current else 80+month*20,withdrawal_count=10+month,
            paid_cards=paid,zero_cards=1,offline_cards=offline,cards_total=cards_total,card_fee=fee,card_cost=cost,
            recharge_orders=90+month*10,principal=principal,recharge_fee=principal*.005,shared=shared,fx=fx,
            sediment=20+month*3,balance=balance,average=balance/cumulative,api=3+index//4,
            card_profit=card_profit,recharge_profit=recharge_profit,shared_profit=shared_profit,fx_profit=fx_profit,
            profit=card_profit+recharge_profit+shared_profit+fx_profit,
            m0_profit=registered*m0 if current else None,m0=m0,observed_profit=registered*ltv if current else None,ltv=ltv,fx_missing=0)
        facts[period]['ticket']=volume/facts[period]['tx_count'];facts[period]['per_active']=volume/active
        prior_active=active
    rows=[[],['UPB 模拟月报 / Synthetic demo only'],['All values are synthetic. Not business results.'],[],['指标']+periods]
    for key,label in LABELS.items():
        if key=='observed_profit':label='该批用户截至 11 月累计利润（USD）'
        if key=='ltv':label='截至 11 月已观察 LTV（USD/新用户）'
        rows.append([label]+[facts[m].get(key) for m in periods])
    workbook=ROOT/'examples/demo_monthly.xlsx'
    save(workbook,[dict(name='UPB月报',rows=rows,widths={1:46})])
    if sys.platform=='darwin':
        render(workbook,ROOT/'docs/assets/report-demo.png',2026,11)
    print('Synthetic workbook created:',workbook)

if __name__=='__main__':generate()
