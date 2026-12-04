"""Exact local table rendering with Pillow (not an AI-generated image)."""
from pathlib import Path
from PIL import Image,ImageDraw,ImageFont
from common import snapshot

def render(source,output,year=2026,month=11,annual_active=None):
    data,_=snapshot(source);periods=[f'{year}-{m:02}' for m in range(1,month+1)]
    if not 1<=month<=12:raise ValueError('月份须为1–12')
    if any(m not in data for m in periods):raise ValueError('月报里缺少所选年份的月份列，请检查年份和截止月份。')
    oldyear=year-1;old=[v for m,v in sorted(data.items()) if m.startswith(str(oldyear)+'-')]
    annual={};last=data.get(f'{oldyear}-12',{})
    for k in ['registered','principal','volume','tx_count']:
        values=[v.get(k) for v in old]
        annual[k]=sum(values) if len(values)==12 and all(isinstance(v,(int,float)) for v in values) else None
    for k in ['cumulative','cards_total','sediment','balance','average','api']:annual[k]=last.get(k)
    annual['active']=annual_active
    groups=[('用户增长与活跃',[
       ('新增注册用户','registered','int'),('月末累计注册用户','cumulative','int'),('交易活跃用户','active','int'),
       ('交易活跃率','active_rate','pct'),('较上月新增活跃用户','added','int'),('较上月流失活跃用户','lost','int'),('活跃用户净变动','net','signed')]),
      ('业务规模',[('当月开卡张数（付费）','paid_cards','int'),('线下开卡数量','offline_cards','int'),('累计卡片数量','cards_total','int'),
       ('充值金额（万 USD）','principal','wan'),('消费＋取现金额（万 USD）','volume','wan'),('交易笔数','tx_count','int')]),
      ('资金与 API',[('沉淀资金','sediment','money'),('月末客户资金余额（万 USD）','balance','wan'),('平均账户余额（USD）','average','money'),('累计 API 数','api','int')]),
      ('注册用户 LTV（USD／新用户）',[('当月 LTV／M0','m0','money'),(f'截至 {month} 月已观察 LTV','ltv','money')])]
    if not any(data[m].get('offline_cards') is not None for m in periods):groups[1][1].pop(1)
    cn='/System/Library/Fonts/STHeiti Medium.ttc';light='/System/Library/Fonts/STHeiti Light.ttc';num='/System/Library/Fonts/Supplemental/Arial.ttf'
    if not Path(cn).exists():raise ValueError('未找到macOS中文字体。本版为Mac程序；其他系统请在render.py中设置中文字体路径。')
    font=lambda p,s:ImageFont.truetype(p,s)
    titlef=font(cn,52);gf=font(cn,25);lf=font(light,25);vf=font(num,26);hf=font(cn,27)
    width=800+200*month;height=166+70+43*len(groups)+62*sum(len(v) for _,v in groups)+24
    im=Image.new('RGB',(width,height),'white');d=ImageDraw.Draw(im)
    green='#007B63';deep='#055A4B';accent='#14B99B';ink='#153D49';rule='#C8EDE3'
    def center(box,s,f,color):
        x,y,w,h=box;b=d.textbbox((0,0),s,font=f);d.text((x+(w-b[2]+b[0])/2,y+(h-b[3]+b[1])/2-b[1]),s,font=f,fill=color)
    def left(box,s,f,color):
        x,y,w,h=box;b=d.textbbox((0,0),s,font=f);d.text((x+28,y+(h-b[3]+b[1])/2-b[1]),s,font=f,fill=color)
    center((0,36,width,67),'UPB业务数据概览',titlef,deep)
    bb=d.textbbox((0,0),'UPB业务数据概览',font=titlef);leftend=width/2-(bb[2]-bb[0])/2-44;rightstart=width-leftend
    d.line((leftend-160,72,leftend-18,72),fill=accent,width=3);d.ellipse((leftend-10,67,leftend,77),fill=green)
    d.line((rightstart+18,72,rightstart+160,72),fill=accent,width=3);d.ellipse((rightstart,67,rightstart+10,77),fill=green)
    demo=' · 模拟数据 / DEMO' if Path(source).name=='demo_monthly.xlsx' else ''
    center((0,105,width,38),f'{oldyear} 全年对照 · {year} 年 1—{month} 月'+demo,font(light,23),'#58757A')
    x0,x1,y=62,width-62,166;labelw=374;cw=(x1-x0-labelw)/(month+1)
    d.rounded_rectangle((x0,y,x1,y+70),radius=19,fill=green);d.rectangle((x0,y+18,x1,y+70),fill=green)
    left((x0,y,labelw,70),'指标',hf,'white')
    for i in range(month+1):
        x=x0+labelw+i*cw;d.line((x,y,x,y+70),fill='#1A9C84');center((x,y,cw,70),f'{oldyear} 全年' if not i else f'{i} 月',hf,'white')
    y+=70
    def fmt(v,kind):
        if v is None or v=='':return '—'
        if not isinstance(v,(int,float)):return str(v)
        if kind=='int':return f'{v:,.0f}'
        if kind=='signed':return f'{v:+,.0f}'
        if kind=='pct':return f'{v:.1%}'
        if kind=='wan':return f'{v/10000:,.2f}'
        return f'{v:,.2f}'
    for group,items in groups:
        d.rectangle((x0,y,x1,y+43),fill='#E8F7F3');d.line((x0,y+42,x1,y+42),fill=accent,width=2);left((x0,y,labelw,43),group,gf,green);y+=43
        for i,(label,key,kind) in enumerate(items):
            focus=key in ('net','m0','ltv');color=deep if focus else ink
            d.rectangle((x0,y,x1,y+62),fill='#DCF3EC' if focus else '#F3FAF8' if i%2 else 'white')
            d.line((x0,y+62,x1,y+62),fill=rule);left((x0,y,labelw,62),label,gf if focus else lf,color)
            for j,values in enumerate([annual]+[data[m] for m in periods]):
                value=values.get(key)
                if value is None and key not in ('offline_cards','cards_total','sediment','balance','average','api') and j:
                    raise ValueError(f'{periods[j-1]} {label} 没有数值/公式缓存。请在Excel里打开、重新计算并保存，或补齐该项。')
                x=x0+labelw+j*cw;d.line((x,y,x,y+62),fill=rule)
                center((x,y,cw,62),fmt(value,kind),lf if isinstance(value,str) else vf,color)
            y+=62
    d.rounded_rectangle((x0,166,x1,y),radius=19,outline=accent,width=2)
    output=Path(output);output.parent.mkdir(parents=True,exist_ok=True);im.save(output,optimize=True)
    return output
