"""Local browser UI and CLI. All data stays on this computer."""
import argparse
import json
import secrets
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
from pathlib import Path
from common import HOME,DEFAULT_ROOT,DEFAULT_SOURCE,load_config,month_list,snapshot,local_path
from calculate import run_raw
from report import build
from render import render

JOBS={};TOKEN=secrets.token_urlsafe(24)
CONFIG,RULES=load_config()
BASELINE=str(CONFIG.get('source') or DEFAULT_SOURCE)
RAW_ROOT=str(CONFIG.get('root') or DEFAULT_ROOT)

def execute(options,log=print):
    mode=options.get('mode','image');baseline=local_path(options.get('source') or BASELINE)
    if not baseline.is_file():raise ValueError('请选择一个存在的月报Excel')
    out=HOME/'输出'/(time.strftime('%Y%m%d_%H%M%S')+'_'+secrets.token_hex(3));out.mkdir(parents=True)
    if mode=='calculate':
        start,end=options['start'],options['end'];months=month_list(start,end)
        if not months:raise ValueError('开始月份不能晚于结束月份')
        if len(months)>120:raise ValueError('单次最多计算120个月，请分批进行')
        result=run_raw(local_path(options.get('root') or RAW_ROOT),months,out/'逐笔与审计',RULES,log)
        path=out/f'UPB月报_截至{end}.xlsx';build(baseline,result,path,log)
        (out/'复核提示.txt').write_text('\n'.join(result['messages']),encoding='utf-8')
        log('Excel已生成。可手动补录资金、API等，再使用生图入口。')
        return out,[path,out/'复核提示.txt']
    year=int(options.get('year',2026));month=int(options.get('month',11))
    oldactive=CONFIG.get('annual_active',{}).get(str(year-1))
    path=out/f'UPB月报图_{year}年1至{month}月.png'
    render(baseline,path,year,month,oldactive);log('月报图片已生成。')
    return out,[path]

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):pass
    def respond(self,value,status=200,mime='application/json; charset=utf-8'):
        payload=value if isinstance(value,bytes) else json.dumps(value,ensure_ascii=False).encode()
        self.send_response(status);self.send_header('Content-Type',mime);self.send_header('Content-Length',str(len(payload)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.end_headers();self.wfile.write(payload)
    def authorized(self):return self.headers.get('X-UPB-Token')==TOKEN
    def do_GET(self):
        url=urllib.parse.urlsplit(self.path)
        if url.path=='/':
            html=(HOME/'app/index.html').read_text()
            defaults={'source':BASELINE,'root':RAW_ROOT,'token':TOKEN}
            try:
                data,_=snapshot(local_path(BASELINE));latest=max(data);defaults.update(year=int(latest[:4]),month=int(latest[-2:]),start=latest,end=latest)
            except Exception:defaults.update(year=2026,month=11,start='2026-11',end='2026-11')
            html=html.replace('__DEFAULTS__',json.dumps(defaults,ensure_ascii=False).replace('<','\\u003c'))
            return self.respond(html.encode(),mime='text/html; charset=utf-8')
        if url.path=='/status':
            if not self.authorized():return self.respond({'error':'请从本程序页面操作'},403)
            key=urllib.parse.parse_qs(url.query).get('id',[''])[0];job=JOBS.get(key)
            return self.respond({k:v for k,v in job.items() if k!='out'} if job else {'error':'任务不存在'},200 if job else 404)
        if url.path.startswith('/files/'):
            parts=url.path.split('/',3)
            if len(parts)!=4:return self.respond({},404)
            job=JOBS.get(parts[2]);name=urllib.parse.unquote(parts[3])
            if not job or not job.get('out'):return self.respond({},404)
            path=(Path(job['out'])/name).resolve()
            if not path.is_relative_to(Path(job['out']).resolve()) or not path.is_file():return self.respond({},404)
            mime='image/png' if path.suffix=='.png' else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' if path.suffix=='.xlsx' else 'text/plain; charset=utf-8'
            return self.respond(path.read_bytes(),mime=mime)
        return self.respond({},404)
    def do_POST(self):
        if not self.authorized():return self.respond({'error':'请从本程序页面操作'},403)
        try:
            size=int(self.headers.get('Content-Length','0'))
            if size>65536:return self.respond({'error':'请求太大'},413)
            obj=json.loads(self.rfile.read(size) or b'{}')
            if self.path=='/pick':
                script='POSIX path of (choose folder with prompt "选择UPB原始数据文件夹")' if obj.get('kind')=='folder' else 'POSIX path of (choose file with prompt "选择UPB月报Excel" of type {"org.openxmlformats.spreadsheetml.sheet"})'
                p=subprocess.run(['osascript','-e',script],capture_output=True,text=True,timeout=120)
                return self.respond({'path':p.stdout.strip() if p.returncode==0 else ''})
            if self.path=='/run':
                if any(j['status']=='running' for j in JOBS.values()):return self.respond({'error':'已有任务运行中，请等待完成。'},409)
                key=secrets.token_urlsafe(12);job=JOBS[key]={'status':'running','logs':[],'files':[]}
                def work():
                    try:
                        out,paths=execute(obj,lambda s:job['logs'].append(str(s)))
                        job.update(out=str(out),files=[{'name':p.name,'url':f'/files/{key}/'+urllib.parse.quote(p.name),'image':p.suffix=='.png'} for p in paths],status='done',output_folder=str(out))
                    except Exception as exc:
                        job.update(status='error',error=str(exc));job['logs'].append(traceback.format_exc())
                threading.Thread(target=work,daemon=True).start();return self.respond({'id':key})
            return self.respond({},404)
        except Exception as exc:return self.respond({'error':str(exc)},400)

def main():
    p=argparse.ArgumentParser(description='UPB本地月报：原始数据计算 / Excel生图')
    p.add_argument('--image',help='直接将月报Excel生成图片');p.add_argument('--year',type=int,default=2026);p.add_argument('--month',type=int,default=11);p.add_argument('--no-browser',action='store_true')
    args=p.parse_args()
    if args.image:
        out,paths=execute(dict(source=args.image,year=args.year,month=args.month,mode='image'));print(paths[0]);return
    server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
    url=f'http://127.0.0.1:{server.server_port}/'
    print('\nUPB本地月报工具已启动：'+url+'\n数据只在本机处理。关闭此终端窗口即可停止。\n',flush=True)
    if not args.no_browser:webbrowser.open(url)
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()

if __name__=='__main__':main()
