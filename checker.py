# -*- coding: utf-8 -*-
"""Inspect web content and write statuses only to column H in XLSX copies."""
import collections, concurrent.futures as cf, html, io, os, pathlib, posixpath, queue, re, threading, time, urllib.error, urllib.parse, urllib.request, webbrowser, zipfile
import xml.etree.ElementTree as ET
import shutil, subprocess, tempfile, email.parser, base64, atexit, math
from email.utils import parsedate_to_datetime
try:
    import requests
except ImportError:
    requests = None
from html.parser import HTMLParser

OK, BAD, UNKNOWN = 'تایید شده', 'رد شده', 'نامشخص'
M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
LINK_COLUMN = 'G'
STATUS_COLUMN = 'H'

def normalize(s):
    return ' '.join((s or '').replace('\u200c',' ').replace('ي','ی').replace('ك','ک').split())

def cell_value(c, shared):
    if c is None: return ''
    v = c.findtext(M+'v', '')
    if c.get('t') == 's': return shared[int(v)] if v else ''
    if c.get('t') == 'inlineStr': return ''.join(t.text or '' for t in c.iter(M+'t'))
    return v

def col(ref): return re.sub(r'\d+', '', ref)

def rels_path(path): return posixpath.join(posixpath.dirname(path), '_rels', posixpath.basename(path)+'.rels')

def relations(z, path):
    try: return {x.get('Id'):x for x in ET.fromstring(z.read(rels_path(path)))}
    except KeyError: return {}

class Workbook:
    def __init__(self, path):
        self.path = pathlib.Path(path); self.rows = {}; self.sheets = {}
        with zipfile.ZipFile(path) as z:
            try: shared = [''.join(t.text or '' for t in x.iter(M+'t')) for x in ET.fromstring(z.read('xl/sharedStrings.xml'))]
            except KeyError: shared = []
            wb = ET.fromstring(z.read('xl/workbook.xml')); wr = relations(z,'xl/workbook.xml')
            for sh in wb.find(M+'sheets'):
                target = wr[sh.get(R+'id')].get('Target')
                path = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target))
                root = ET.fromstring(z.read(path)); data = root.find(M+'sheetData')
                if data is None: continue
                lc, sc = LINK_COLUMN, STATUS_COLUMN
                self.sheets[path]=(sh.get('name'),sc)
                sr = relations(z,path)
                links = {h.get('ref'):sr[h.get(R+'id')].get('Target','') for h in root.findall(M+'hyperlinks/'+M+'hyperlink') if h.get(R+'id') in sr and sr[h.get(R+'id')].get('TargetMode')=='External'}
                for row in data:
                    rn=int(row.get('r')); cells={col(c.get('r','')):c for c in row if c.tag==M+'c'}
                    if rn==1:continue  # First row contains column headings.
                    linkcell=cells.get(lc); visible=cell_value(linkcell,shared).strip()
                    url=links.get(lc+str(rn),visible)
                    if linkcell is not None and lc+str(rn) not in links:
                        formula=linkcell.findtext(M+'f','')
                        match=re.match(r'HYPERLINK\(\s*"((?:[^"]|"")*)"',formula,re.I)
                        if match:url=match.group(1).replace('""','"')
                    if not url.strip():continue
                    self.rows[(path,rn)]={'url':url.strip(),'status':cell_value(cells.get(sc),shared).strip(),'name':sh.get('name'),'ref':sc+str(rn)}
        if not self.rows: raise ValueError('در ستون G از ردیف دوم به بعد لینکی پیدا نشد.')

    def save(self, output, updates):
        # Preserve unrelated cell XML and ZIP members. Create H cells when needed.
        output=pathlib.Path(output)
        if output.resolve()==self.path.resolve():raise ValueError('مسیر خروجی باید با فایل اصلی متفاوت باشد.')
        temp=output.with_name(output.name+'.tmp'); grouped=collections.defaultdict(dict)
        for key,value in updates.items():
            if value in (OK,BAD,UNKNOWN,''):grouped[key[0]][self.rows[key]['ref']]=value
        try:
            with zipfile.ZipFile(self.path) as zi, zipfile.ZipFile(temp,'w') as zo:
                zo.comment=zi.comment
                for entry in zi.infolist():
                    raw=zi.read(entry.filename)
                    if entry.filename in grouped:
                        changes=grouped[entry.filename]; seen=set(); src=raw.decode('utf-8')
                        # Work on rows individually so a missing H cell can be inserted
                        # without touching unrelated cell values or worksheet parts.
                        rowpat=r'<row\b(?P<attrs>[^<>]*?\br="(?P<rn>\d+)"[^<>]*?)(?<!/)>(?P<body>.*?)</row>'
                        cellpat=r'<c\b(?P<attrs>[^<>]*?\br="(?P<ref>[A-Z]+\d+)"[^<>]*?)(?:\s*/>|>(?P<body>.*?)</c>)'
                        created=[]
                        def column_index(ref):
                            num=0
                            for ch in col(ref):num=num*26+ord(ch)-64
                            return num
                        def patch_row(m):
                            ref='H'+m['rn']
                            if ref not in changes:return m[0]
                            value=changes[ref];body=m['body'];attrs=m['attrs']
                            matches=list(re.finditer(cellpat,body,flags=re.S))
                            existing=next((x for x in matches if x['ref']==ref),None)
                            seen.add(ref)
                            if existing:
                                if re.search(r'<f(?:\s|/|>)',existing['body'] or ''):
                                    raise ValueError('سلول وضعیت دارای فرمول است: '+ref)
                                cellattrs=re.sub(r'\s+t="[^"]*"','',existing['attrs']).rstrip()
                            else:cellattrs=f' r="{ref}"'
                            new=f'<c{cellattrs} t="inlineStr"><is><t>{html.escape(value)}</t></is></c>' if value else f'<c{cellattrs}/>'
                            if existing:
                                body=body[:existing.start()]+new+body[existing.end():]
                            elif value:
                                following=next((x for x in matches if column_index(x['ref'])>8),None)
                                pos=following.start() if following else (matches[-1].end() if matches else 0)
                                body=body[:pos]+new+body[pos:];created.append(int(m['rn']))
                                # spans is an optional cache of column bounds; remove it from this row.
                                attrs=re.sub(r'\s+spans="[^"]*"','',attrs)
                            return '<row'+attrs+'>'+body+'</row>'
                        src=re.sub(rowpat,patch_row,src,flags=re.S)
                        if seen!=set(changes):raise ValueError('خطا در تطبیق دقیق سلول‌های ستون H؛ فایل ذخیره نشد.')
                        if created:
                            def extend_dimension(m):
                                a=m[1];b=m[2] or a
                                if column_index(b)<8:b='H'+re.search(r'\d+',b).group()
                                return '<dimension ref="'+a+':'+b+'"'
                            src=re.sub(r'<dimension ref="([A-Z]+\d+)(?::([A-Z]+\d+))?"',extend_dimension,src,count=1)
                        raw=src.encode('utf-8')
                        ET.fromstring(raw)
                    zo.writestr(entry,raw)
            with zipfile.ZipFile(temp) as check:
                if check.testzip():raise ValueError('فایل خروجی سالم نیست.')
            os.replace(temp,output)
        finally:
            if temp.exists():temp.unlink()

def clean_url(s):
    s=s.strip().replace("\u200e","").replace("\u200f","")
    if s.startswith('www.'):s='https://'+s
    p=urllib.parse.urlsplit(s)
    if p.scheme.lower() not in ('http','https') or not p.hostname or p.username or p.password:raise ValueError('نشانی وب نامعتبر یا پشتیبانی‌نشده')
    return urllib.parse.quote(s,safe=':/?&=#%+;,@!$()*[]~\'')

class WebOnlyRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        clean_url(newurl)
        return super().redirect_request(req,fp,code,msg,headers,newurl)

class Page(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True); self.stack=[]; self.text=[]; self.main=[]; self.title=[]; self.media=[]; self.meta=[]
    def handle_starttag(self,tag,attrs):
        a=dict(attrs)
        if tag in ('video','audio','source','iframe','embed','object'):
            u=a.get('src') or a.get('data') or a.get('data-src')
            if u:self.media.append(u)
        if tag=='meta' and a.get('property','').lower() in ('og:video','og:video:url','og:audio','og:audio:url') and a.get('content'):self.media.append(a['content'])
        if tag not in ('area','base','br','col','embed','hr','img','input','link','meta','param','source','track','wbr'):
            self.stack.append(tag)
    def handle_endtag(self,tag):
        if tag in self.stack:
            idx=len(self.stack)-1-self.stack[::-1].index(tag);del self.stack[idx:]
    def handle_data(self,d):
        if any(t in self.stack for t in ('script','style','noscript','svg','nav','footer','header','aside')):return
        d=d.strip()
        if not d:return
        if 'title' in self.stack:self.title.append(d)
        else:self.text.append(d)
        if 'article' in self.stack or 'main' in self.stack:self.main.append(d)

def magic(data):
    if data.startswith(b'%PDF-'):return 'PDF'
    if data.startswith(b'\xff\xd8\xff'):return 'JPEG'
    if data.startswith(b'\x89PNG\r\n\x1a\n'):return 'PNG'
    if data.startswith((b'GIF87a',b'GIF89a')):return 'GIF'
    if data.startswith(b'BM') and len(data)>30:return 'BMP'
    if data.startswith(b'RIFF') and data[8:12] in (b'WAVE',b'WEBP',b'AVI '):return 'RIFF media'
    if data[4:8] in (b'ftyp',b'moov',b'mdat',b'wide') and len(data)>16:return 'MP4/MOV'
    if data.startswith((b'ID3',b'OggS',b'fLaC',b'\x1aE\xdf\xa3')):return 'audio/video'
    if len(data)>4 and data[0]==255 and data[1]&224==224 and (data[1]&6)!=0 and (data[2]&240) not in (0,240):return 'MPEG audio'
    if data.startswith(b'\x00\x00\x01\xba'):return 'MPEG video'
    if data.startswith(b'PK\x03\x04'):return 'ZIP/APK/Office'
    if data.startswith(b'MZ') and len(data)>64:return 'EXE (فقط شناسایی؛ اجرا نشده)'
    if data.startswith(bytes.fromhex('D0CF11E0A1B11AE1')):return 'Office/MSI'
    return None

ERRORS=('محتوای مورد نظر یافت نشد','محتوای موردنظر یافت نشد','صفحه مورد نظر یافت نشد','صفحه موردنظر یافت نشد','صفحه مورد نظر وجود ندارد','این محتوا حذف شده','فایل مورد نظر یافت نشد','فایل موردنظر یافت نشد','محتوا وجود ندارد','محتوایی یافت نشد','محتوایی وجود ندارد','فاقد محتوا','404 not found','page not found','file not found','content not found','resource not found')
BLOCKS=('access denied','captcha','verify you are human','just a moment','cloudflare','دسترسی غیرمجاز','دسترسی به این صفحه','ورود به حساب کاربری')

UA='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
HEADERS={'User-Agent':UA,'Accept':'*/*','Accept-Language':'fa,en;q=0.8','Accept-Encoding':'identity','Range':'bytes=0-65535'}

class FetchError(Exception): pass

def native_curl():
    if os.name=='nt':
        path=pathlib.Path(os.environ.get('SystemRoot',r'C:\Windows'))/'System32'/'curl.exe'
        if path.is_file():return str(path)
    return shutil.which('curl')

def fetch_curl(u, use_range=True):
    exe=native_curl()
    if not exe:raise FetchError('curl در دسترس نیست')
    with tempfile.TemporaryDirectory() as d:
        h=pathlib.Path(d)/'headers'; err=pathlib.Path(d)/'error'
        args=[exe,'--disable','--silent','--show-error','--globoff','--location','--max-redirs','8','--proto','=http,https','--proto-redir','=http,https','--connect-timeout','4','--max-time','10','--user-agent',UA,'--header','Accept-Encoding: identity','--dump-header',str(h),'--output','-']
        if use_range:args+=['--range','0-65535']
        args+=['--',u]
        with open(err,'wb') as ef:
            proc=subprocess.Popen(args,stdout=subprocess.PIPE,stderr=ef,creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
            try:
                data=proc.stdout.read(65536); limited=len(data)==65536
                if limited and proc.poll() is None:proc.terminate()
                rc=proc.wait(timeout=5)
            finally:
                if proc.poll() is None:proc.kill();proc.wait()
                proc.stdout.close()
        raw=h.read_bytes() if h.exists() else b''
        blocks=re.split(rb'\r?\n\r?\n',raw)
        blocks=[x for x in blocks if re.match(rb'HTTP/[^ ]+ \d{3}',x)]
        if not blocks or (rc and not limited):raise FetchError(err.read_text(errors='replace')[:250] or f'curl {rc}')
        final=u
        for block in blocks:
            first,_,rest=block.partition(b'\n');code=int(first.split()[1]);headers=email.parser.BytesParser().parsebytes(rest)
            if code in (301,302,303,307,308) and headers.get('Location'):final=urllib.parse.urljoin(final,headers['Location'])
        if code in (400,405,416) and use_range:return fetch_curl(u,False)
        return code,final,headers,data

def fetch_python(u,use_range=True):
    opener=urllib.request.build_opener(WebOnlyRedirect());headers=dict(HEADERS)
    if not use_range:headers.pop('Range',None)
    req=urllib.request.Request(u,headers=headers)
    try:resp=opener.open(req,timeout=6)
    except urllib.error.HTTPError as e:
        if e.code in (400,405,416) and use_range:e.close();return fetch_python(u,False)
        resp=e
    with resp:return resp.code,resp.geturl(),resp.headers,resp.read(65536)

class BrowserService:
    # Playwright objects are confined to one dedicated thread.
    def __init__(self):
        self.jobs=queue.Queue();self.thread=threading.Thread(target=self.run,daemon=True);self.thread.start()
    def call(self,u,mode):
        f=cf.Future();self.jobs.put((f,u,mode));return f.result(timeout=50)
    def close(self):self.jobs.put(None);self.thread.join(timeout=25)
    def run(self):
        pw=browser=context=None;failure=None
        try:
            from playwright.sync_api import sync_playwright
            pw=sync_playwright().start()
            for opts in ([{'channel':'msedge'},{'channel':'chrome'}] if os.name=='nt' else [{'executable_path':shutil.which('chromium') or '/usr/bin/chromium'}])+[{}]:
                try:browser=pw.chromium.launch(headless=True,**opts);break
                except Exception as e:failure=str(e)
            if not browser:raise FetchError(failure or 'مرورگر در دسترس نیست')
            context=browser.new_context(accept_downloads=False,locale='fa-IR',service_workers='block')
        except Exception as e:failure=str(e)
        try:
            while True:
                job=self.jobs.get()
                if job is None:break
                f,u,mode=job
                if not context:f.set_exception(FetchError('مرورگر آماده نیست: '+str(failure)[:180]));continue
                page=None
                try:
                    page=context.new_page();page.set_default_timeout(12000)
                    if mode=='fetch':
                        # Give the isolated page the target origin, then let the real
                        # browser network stack fetch at most the initial 64 KiB.
                        page.route('**/*',lambda route:route.fulfill(status=200,content_type='text/html',body='<html><body></body></html>'))
                        page.goto(u,wait_until='domcontentloaded',timeout=12000);page.unroute_all(behavior='wait')
                        result=page.evaluate("""async (url) => {
                          const ctl=new AbortController();const timer=setTimeout(()=>ctl.abort(),25000);
                          try {
                            const media=/\\.(mp4|mp3|mov|wav|pdf|jpe?g|png)$/i.test(new URL(url).pathname);
                            const opts={cache:'no-store',signal:ctl.signal};
                            let r=await fetch(url,media?opts:{...opts,headers:{Range:'bytes=0-65535'}});
                            if(!media && [400,405,416].includes(r.status)){if(r.body)await r.body.cancel();r=await fetch(url,{cache:'no-store',signal:ctl.signal});}
                            let out=[];let n=0;if(r.body){const rd=r.body.getReader();try{while(n<65536){let a=await rd.read();if(a.done)break;let b=a.value.subarray(0,65536-n);for(let v of b)out.push(v);n+=b.length;
                            if(media && n>=128 && !/html/i.test(r.headers.get('content-type')||'') &&
                               (String.fromCharCode(...out.slice(4,8))==='ftyp'||(out[0]===255&&out[1]===216&&out[2]===255)))break;
                            }}finally{rd.cancel().catch(()=>{});}}
                            return {status:r.status,url:r.url,headers:Array.from(r.headers),data:out};
                          } finally {clearTimeout(timer);}
                        }""",u)
                        headers=email.parser.Parser().parsestr(''.join(f'{k}: {v}\n' for k,v in result['headers']))
                        # Browser fetch delivers decoded content.
                        if 'Content-Encoding' in headers:del headers['Content-Encoding']
                        f.set_result((result['status'],result['url'],headers,bytes(result['data'])))
                    else:
                        # Avoid bulk media transfer during DOM analysis.
                        page.route('**/*',lambda r:r.abort() if r.request.resource_type in ('media','font') else r.continue_())
                        response=page.goto(u,wait_until='domcontentloaded',timeout=18000)
                        page.wait_for_timeout(700)
                        result=page.evaluate("""()=>({title:document.title,text:(document.body?.innerText||'').slice(0,12000),main:Array.from(document.querySelectorAll('main,article,[role=main]')).map(x=>x.innerText).join(' ').slice(0,12000),media:Array.from(document.querySelectorAll('video,audio,video source,audio source,iframe,embed,object')).map(e=>e.currentSrc||e.src||e.data||'').filter(Boolean).slice(0,6)})""")
                        result['url']=page.url;result['code']=response.status if response else 0;f.set_result(result)
                except Exception as e:f.set_exception(FetchError(str(e)[:250]))
                finally:
                    if page:
                        try:page.close()
                        except Exception:pass
        finally:
            if browser:
                try:browser.close()
                except Exception:pass
            if pw:
                try:pw.stop()
                except Exception:pass

# Fast path: pooled HTTPS sessions per worker, bounded network reads, and
# per-host adaptive concurrency. Browser instances only exist in deep mode.
BROWSER=None
PREFERRED={}
NETWORK_LOCK=threading.Lock()
LOCAL=threading.local()
HOSTS={}
MAX_PER_HOST=1

class HostGate:
    def __init__(self):
        self.cv=threading.Condition();self.active=0;self.limit=MAX_PER_HOST
        self.until=0.;self.good=0;self.strikes=0
    def enter(self,stop):
        with self.cv:
            while not stop.is_set():
                now=time.monotonic()
                if now>=self.until and self.active<self.limit:
                    self.active+=1;return
                self.cv.wait(.2)
        raise FetchError('متوقف شد')
    def exit(self,result=None):
        with self.cv:
            self.active-=1
            if result:
                code,_,headers,_=result
                if code in (429,503):
                    self.strikes+=1;self.good=0;self.limit=max(1,self.limit//2)
                    retry=headers.get('Retry-After','')
                    try:delay=float(retry)
                    except (ValueError,TypeError):
                        try:delay=parsedate_to_datetime(retry).timestamp()-time.time()
                        except Exception:delay=0
                    # Honor server-requested waiting time, even if larger than defaults.
                    if not math.isfinite(delay):delay=0
                    self.until=max(self.until,time.monotonic()+max(delay,min(60,4*2**min(4,self.strikes-1))))
                elif 200<=code<400 or code in (404,410):
                    self.good+=1
                    if self.good>=20:
                        self.limit=min(MAX_PER_HOST,self.limit+1);self.good=0;self.strikes=0
            self.cv.notify_all()

def gate_for(host):
    with NETWORK_LOCK:
        if host not in HOSTS:HOSTS[host]=HostGate()
        return HOSTS[host]

def fetch_pooled(u,use_range=True,probe=True):
    if requests is None:raise FetchError('requests نصب نشده')
    if not hasattr(LOCAL,'session'):
        sess=requests.Session();sess.max_redirects=8
        adapter=requests.adapters.HTTPAdapter(pool_connections=8,pool_maxsize=1,max_retries=0,pool_block=True)
        sess.mount('https://',adapter);sess.mount('http://',adapter);LOCAL.session=sess
    headers=dict(HEADERS)
    if not use_range:headers.pop('Range',None)
    small=probe and use_range and bool(re.search(r'(?i)(?:\.(?:mp[34]|mov|wav|pdf|zip|jpe?g|png|avi)(?:$|[?#]))',u))
    if small:headers['Range']='bytes=0-1023'
    # TLS verification remains enabled. Do not retry network failures internally.
    with LOCAL.session.get(u,headers=headers,stream=True,timeout=(6,10),allow_redirects=True) as resp:
        clean_url(resp.url)
        if resp.status_code in (400,405,416) and use_range:
            resp.close();return fetch_pooled(u,False)
        h=email.parser.Parser().parsestr(''.join(f'{k}: {v}\n' for k,v in resp.headers.items()))
        if resp.status_code>=400:return resp.status_code,resp.url,h,b''
        data=resp.raw.read(1024,decode_content=True)
        if not (len(data)>=16 and magic(data) and h.get_content_type() not in ('text/html','application/xhtml+xml')):
            if small and resp.status_code==206 and len(data)==1024:
                resp.close()
                return fetch_pooled(u,True,False)
            data+=resp.raw.read(65536-len(data),decode_content=True)
        if 'Content-Encoding' in h:del h['Content-Encoding']
        return resp.status_code,resp.url,h,data

class BrowserPool:
    def __init__(self,size):
        self.services=[BrowserService() for _ in range(size)];self.free=queue.Queue()
        for service in self.services:self.free.put(service)
    def call(self,u,mode):
        service=self.free.get()
        try:return service.call(u,mode)
        finally:self.free.put(service)
    def close(self):
        for service in self.services:service.close()

def fetch(u,stop):
    host=urllib.parse.urlsplit(u).netloc.lower();gate=gate_for(host);gate.enter(stop)
    result=None;errors=[]
    try:
        primary='pooled' if requests is not None else ('curl' if os.name=='nt' else 'python')
        with NETWORK_LOCK:preferred=PREFERRED.get(host,primary)
        if preferred=='browser' and not BROWSER:preferred=primary
        methods=list(dict.fromkeys((['browser'] if BROWSER else [])+[preferred,primary,'curl']))
        if getattr(LOCAL,'quick',False) and host in PREFERRED and LOCAL.failures.get(host,0)%6!=5:
            methods=methods[:1]
        for method in methods:
            if stop.is_set():raise FetchError('متوقف شد')
            if method=='browser' and BROWSER is None:continue
            label={'browser':'مرورگر','pooled':'اتصال مستقیم','curl':'curl','python':'پایتون'}[method]
            progress=getattr(LOCAL,'progress',None)
            if progress:progress(('transport',label))
            LOCAL.transport=label
            try:
                result=(fetch_pooled(u) if method=='pooled' else fetch_curl(u) if method=='curl' else fetch_python(u) if method=='python' else BROWSER.call(u,'fetch'))
                # Never bypass server rate limits using another transport.
                if result[0] in (429,503):return result
                if result[0]==403 and method!='browser':
                    errors.append(f'{method}: HTTP 403');continue
                with NETWORK_LOCK:PREFERRED[host]=method
                return result
            except Exception as e:
                message=str(e)[:210]
                if method=='browser' and 'AbortError' in message:message='پایان مهلت مرورگر (۲۵ ثانیه)'
                errors.append(label+' • '+message)
        if result is not None:return result
        raise FetchError(' | '.join(errors) or 'اتصال برقرار نشد')
    finally:gate.exit(result)

def skip_url(url):
    """Blank links alone are skipped; every domain is treated equally."""
    return not (url or '').strip().replace('\u200e','').replace('\u200f','').strip()

def pending_rows(rows,updates,recheck):
    return [k for k,v in rows.items() if not skip_url(v['url']) and updates.get(k) not in (OK,BAD) and (recheck or k in updates or v['status'] not in (OK,BAD))]

def page_result(title,main,text,media,final,u,stop,depth):
    check=normalize(title+' '+(main or text[:1300])).lower()
    if any(normalize(x) in check for x in BLOCKS) or re.search(r'/(login|signin|account/login)(/|$)',urllib.parse.urlsplit(final).path,re.I):return UNKNOWN,'صفحه ورود / محدودیت دسترسی'
    if any(normalize(x) in check for x in ERRORS):return BAD,'پیام صریح فقدان محتوا'
    if depth==0:
        failure=None
        for item in list(dict.fromkeys(media))[:3]:
            if stop.is_set():break
            m=urllib.parse.urljoin(final,item)
            if m.startswith(('http://','https://')):
                status,reason=inspect(m,stop,1)
                if status==OK:return OK,'رسانه داخل صفحه: '+reason
                if status==UNKNOWN and reason.startswith(('خطای ارتباط','HTTP ')):failure=reason
        if failure:return UNKNOWN,failure
    if len(main)>=100 and len(main.split())>=15:return OK,'محتوای متنی قابل مشاهده در صفحه'
    return UNKNOWN,'صفحه وب؛ محتوای قابل بررسی نیاز به بازبینی دستی دارد'

def inspect(url,stop,depth=0):
    if skip_url(url):return UNKNOWN,'خارج از محدوده بررسی'
    try:u=clean_url(url)
    except Exception as e:return UNKNOWN,str(e)
    if stop.is_set():return UNKNOWN,'متوقف شد'
    try:
        code,final,headers,data=fetch(u,stop);ct=headers.get_content_type()
        if code in (404,410):return BAD,'HTTP '+str(code)
        if not 200<=code<300:return UNKNOWN,'HTTP '+str(code)+' — دسترسی یا خطای سرور'
        if code==204 or not data:return BAD,'پاسخ بدون محتوا'
        if headers.get('Content-Encoding','identity').lower() not in ('identity',''):return UNKNOWN,'پاسخ فشرده یا ناشناخته'
        prefix=data.lstrip()[:300].lower();is_html=ct in ('text/html','application/xhtml+xml') or prefix.startswith((b'<!doctype html',b'<html',b'<head',b'<body'))
        if not is_html:
            sig=magic(data)
            if sig and len(data)>=16:return OK,'امضای واقعی فایل: '+sig
            if data.lstrip().startswith(b'#EXTM3U'):return UNKNOWN,'فهرست پخش؛ نیازمند بررسی پخش'
            return UNKNOWN,'نوع فایل احراز نشد: '+ct
        try:decoded=data.decode(headers.get_content_charset() or 'utf-8',errors='replace')
        except LookupError:decoded=data.decode('utf-8',errors='replace')
        page=Page();page.feed(decoded);title=normalize(' '.join(page.title));main=normalize(' '.join(page.main));text=normalize(' '.join(page.text))
        result=page_result(title,main,text,page.media,final,u,stop,depth)
        if result[0]!=UNKNOWN:return result
        if not text and not page.media and b'</html' in data.lower() and b'<script' not in data.lower():return BAD,'صفحه HTML خالی'
        if depth==0 and BROWSER and not stop.is_set():
            try:
                r=BROWSER.call(final,'render');code=r['code']
                if code in (404,410):return BAD,'HTTP '+str(code)+' در مرورگر'
                if 200<=code<300:
                    result=page_result(r['title'],r['main'],r['text'],r['media'],r['url'],u,stop,depth)
                    if result[0]!=UNKNOWN:return result
            except Exception:pass
        return result
    except Exception as e:return UNKNOWN,'خطای ارتباط: '+str(e)[:550]

def check_url(url,stop):
    # One pass per URL; failed links are deliberately retried in deep mode.
    return inspect(url,stop)


RETRY_DELAYS=(15,45,90)
SPACING=.25

def run(wb,output,updates,deep,recheck,stop,send):
    """Serial passes. Each unresolved URL has one entry in the next pass."""
    global BROWSER
    pending=pending_rows(wb.rows,{} if recheck else updates,recheck)
    groups=collections.defaultdict(list)
    for k in pending:
        u=wb.rows[k]['url']
        try:u=clean_url(u)
        except ValueError:pass
        groups[u].append(k)
    todo=[]
    for u,keys in groups.items():
        try:host=urllib.parse.urlsplit(u).netloc.lower()
        except ValueError:host=''
        todo.append((u,keys,host))
    dirty=0
    last=time.monotonic()
    def checkpoint(force=False):
        nonlocal dirty,last
        if force or dirty>=100 or (dirty and time.monotonic()-last>=45):
            send(('saving',None))
            wb.save(output,updates)
            send(('saved',None))
            dirty=0;last=time.monotonic()
    def wait_for(delay):
        end=time.monotonic()+delay
        while not stop.is_set():
            left=end-time.monotonic()
            if left<=0:break
            send(('pause',math.ceil(left)))
            stop.wait(min(1,left))
            checkpoint()
    try:
        LOCAL.progress=send
        BROWSER=BrowserPool(1) if deep and pending else None
        for phase,delay in enumerate((0,)+RETRY_DELAYS):
            if not todo or stop.is_set():break
            send(('phase',phase,sum(len(t[1]) for t in todo)))
            if delay:wait_for(delay)
            LOCAL.quick=not deep and phase==0
            LOCAL.failures=collections.Counter()
            retry=[]
            while todo and not stop.is_set():
                delayed=[];earliest=float('inf')
                for u,keys,host in todo:
                    if stop.is_set():break
                    until=gate_for(host).until
                    if until>time.monotonic():
                        earliest=min(earliest,until)
                        delayed.append((u,keys,host));continue
                    send(('active',keys[0][1],host,time.monotonic()))
                    LOCAL.transport=''
                    try:s,r=check_url(u,stop)
                    except Exception as exc:s,r=UNKNOWN,'خطای ارتباط: '+str(exc)[:350]
                    if stop.is_set() and s==UNKNOWN:break
                    transient=s==UNKNOWN and (r.startswith('خطای ارتباط') or
                        re.search(r'HTTP (?:401|403|408|425|429|5\d\d)\b',r))
                    LOCAL.failures[host]=LOCAL.failures[host]+1 if transient else 0
                    if LOCAL.transport and not r.startswith('خطای ارتباط'):r+=' • '+LOCAL.transport
                    if transient and phase<len(RETRY_DELAYS):
                        retry.append((u,keys,host))
                        send(('pending',keys,UNKNOWN,'در صف تکرار • '+r))
                    else:
                        if transient:r='پس از چهار تلاش • '+r
                        for k in keys:
                            if s in (OK,BAD,UNKNOWN):updates[k]=s;dirty+=1
                        send(('row',keys,s,r))
                    checkpoint()
                    if stop.wait(SPACING):break
                todo=delayed
                if todo and not stop.is_set():wait_for(max(0,earliest-time.monotonic()))
            if dirty and retry and not stop.is_set():checkpoint(True)
            todo=retry
        checkpoint(True)
    finally:
        LOCAL.progress=None
        LOCAL.quick=False
        if BROWSER:BROWSER.close()
        BROWSER=None
