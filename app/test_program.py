"""Independent fixtures for business boundaries, reruns, and cached formula output."""
import csv
import tempfile
from pathlib import Path
from openpyxl import load_workbook
from common import RULES,snapshot
from calculate import run_raw
from report import build
from xlsx import save

def fixture(path,records):
    headers=list(dict.fromkeys(k for r in records for k in r))
    save(path,[dict(name='原始导出',rows=[headers]+[[r.get(k) for k in headers] for r in records],header=1)])

def test():
    with tempfile.TemporaryDirectory() as tmp:
        t=Path(tmp);root=t/'原始';root.mkdir()
        fixture(root/'注册用户/历史/用户.xlsx',[
          {'UID':'u1','创建日期':'2026-10-01'},{'UID':'u2','创建日期':'2026-11-01'},
          {'UID':'u2','创建日期':'2026-11-02'},{'UID':'u3','创建日期':'2026-11-01'}])
        tx={'用户UID':'u2','历史所属代理商':' Demo Shared Merchant ','业务类型':'消费','订单类型':'主订单','交易状态':'结算','收支类型':'支出','交易时间':'2026-11-04','交易金额':100,'交易币种':'USD','原始交易币种':'EUR'}
        fixture(root/'消费数据/每日自动下载/2026-11/Reap_2026-11-04.xlsx',[
          dict(tx,ID='a',更新时间='2026-11-04 01:00:00'),
          dict(tx,ID='a',交易金额=200,更新时间='2026-11-04 02:00:00'),
          dict(tx,ID='bad',更新时间='2026-11-04 01:00:00'),
          dict(tx,ID='bad',交易状态='撤销',更新时间='2026-11-04 02:00:00'),
          dict(tx,ID='child',订单类型='子订单'),dict(tx,ID='income',收支类型='收入')])
        fixture(root/'消费数据/每日自动下载/2026-10/Reap_2026-10-04.xlsx',[dict(tx,ID='prev',用户UID='u1',交易时间='2026-10-04')])
        fixture(root/'消费数据/每日自动下载/2026-11/Passto_2026-11-04.xlsx',[
          dict(tx,ID='p',用户UID='u3',交易金额=1000,交易币种='HKD',原始币种='USD',历史所属代理商='其他')])
        fixture(root/'消费数据/每日自动下载/2026-11/StraitsX_2026-11-04.xlsx',[
          dict(tx,ID='s',用户UID='u2',交易原始金额=50,交易原始币种='USD',原始交易币种='SGD',历史所属代理商='其他')])
        card={'用户ID':'u2','开卡成功时间':'2026-11-04','申请时间':'2026-11-03','卡状态':'制卡中','开卡费币种':'USDT','实付开卡费':5,'实/虚卡':'虚拟卡'}
        fixture(root/'开卡/每日自动下载/2026-11/开卡_2026-11-04.xlsx',[
          dict(card,订单号='c1'),dict(card,订单号='c2',卡状态='待激活',实付开卡费=0),
          dict(card,订单号='c3',卡状态='开卡成功',实付开卡费=40,实_虚卡='unused',**{'实/虚卡':'实体卡'}),
          dict(card,订单号='c4',卡状态='失败')])
        fixture(root/'手动开卡/手动开卡.xlsx',[{'订单号':'manual-unknown','UID':'u2','绑卡时间':'2026-11-04','订单状态':'绑定成功','已收取金额':'--','卡名称':'虚拟卡'}])
        recharge={'用户UID':'u2','创建时间':'2026-11-04','状态':'充值/抵押成功','实付币种':'USDT','手续费币种':'USDT','实付金额':1000,'充值手续费':5}
        fixture(root/'充值数据/每日自动下载/2026-11/充值_2026-11-04.xlsx',[dict(recharge,订单号='r1')])
        result=run_raw(root,['2026-11'],t/'结果',RULES,lambda s:None);m=result['metrics']['2026-11']
        assert m['registered']==2 and m['cumulative_raw']==3
        assert m['tx_count']==3 and abs(m['volume']-378.2)<1e-8
        assert m['shared']==200 and abs(m['fx']-328.2)<1e-8
        assert m['paid_cards']==2 and m['zero_cards']==1 and m['card_fee']==45 and m['card_cost']==36.5
        assert m['added']==2 and m['lost']==1 and m['net']==1
        base=t/'基准.xlsx'
        save(base,[dict(name='UPB月报',rows=[[],['测试'],[],[],['指标','2026-10','2026-11'],
            ['新增注册用户',1,2],['月末累计注册用户',1,3],['累计卡数',10,25],['月末客户资金余额',100,600],['累计 API 数',3,4]])])
        output=t/'新月报.xlsx';build(base,result,output,lambda s:None)
        data,co=snapshot(output);nov=data['2026-11']
        expected=8.5+3+.6+3.282
        assert abs(nov['profit']-expected)<1e-8 and nov['cards_total']==25 and nov['api']==4
        assert abs(nov['m0']-expected/2)<1e-8 and nov['average']==200
        w=load_workbook(output,read_only=True,data_only=False)
        assert any(str(c.value).startswith('=') for row in w['UPB月报'] for c in row)
        w.close()
        output2=t/'重跑.xlsx';build(output,result,output2,lambda s:None)
        reread,_=snapshot(output2)
        assert reread['2026-11']['ltv']==nov['ltv'], 'Repeated run must replace business-month cohorts, not add twice'
        assert reread['2026-11']['profit']==nov['profit']
        missing=run_raw(root,['2026-12'],t/'缺月',RULES,lambda s:None)['metrics']['2026-12']
        assert missing['registered'] is None and missing['volume'] is None and missing['active'] is None
        assert 'lost' not in missing, 'Missing current month must not create a false mass churn'
        print('PASS: 最新状态去重、子单/收入排除、FX币种、共享FX双计、零费/制卡/待激活、注册最早日期、月度活跃差集、利润公式缓存、手工快照保留、重复运行LTV不累加')

if __name__=='__main__':test()
