"""Bounded public HTML crawler; no Google Maps scraping or external APIs."""
import http.client, ssl, socket, ipaddress, time, re, json
from urllib.parse import urlsplit, urljoin, urlunsplit
from urllib.robotparser import RobotFileParser
from bs4 import BeautifulSoup
from collections import deque
UA='LocalSEOAuditor/1.0.5'

def public_url(url):
    p=urlsplit(url)
    if p.scheme not in ('http','https') or not p.hostname or p.username or p.password or p.port not in (None,80,443):
        raise ValueError('Only public HTTP(S) URLs on standard ports are permitted')
    if p.hostname.lower().rstrip('.').endswith(('.local','.internal','.localhost')): raise ValueError('Non-public host')
    ips={x[4][0] for x in socket.getaddrinfo(p.hostname,p.port or (443 if p.scheme=='https' else 80),type=socket.SOCK_STREAM)}
    if not ips or any(not ipaddress.ip_address(x).is_global for x in ips): raise ValueError('Non-public IP blocked')
    return p,sorted(ips)[0]

class PinnedHTTPS(http.client.HTTPSConnection):
    def __init__(self,host,ip,port,timeout): super().__init__(host,port,timeout=timeout,context=ssl.create_default_context()); self.ip=ip
    def connect(self):
        raw=socket.create_connection((self.ip,self.port),self.timeout)
        try: self.sock=self._context.wrap_socket(raw,server_hostname=self.host)
        except Exception: raw.close(); raise

def fetch(url,limit=1000000,allowed_hosts=None,timeout=5,deadline=None,https_only=False):
    for _ in range(4):
        if deadline is not None and time.monotonic()>=deadline: raise TimeoutError("Crawl deadline reached")
        if https_only and urlsplit(url).scheme!='https': raise ValueError('HTTPS redirect required')
        p,ip=public_url(url)
        if allowed_hosts is not None and p.hostname.lower() not in allowed_hosts: raise ValueError('Redirect outside allowed hosts')
        port=p.port or (443 if p.scheme=='https' else 80)
        c=PinnedHTTPS(p.hostname,ip,port,timeout) if p.scheme=='https' else http.client.HTTPConnection(ip,port,timeout=timeout)
        try:
            c.request('GET',urlunsplit(('', '',p.path or '/',p.query,'')),headers={'Host':p.netloc,'User-Agent':UA,'Accept-Encoding':'identity'})
            r=c.getresponse(); status=r.status; headers=dict((k.lower(),v) for k,v in r.getheaders())
            if status in (301,302,303,307,308) and headers.get('location'):
                url=urljoin(url,headers['location']); continue
            start=time.monotonic(); chunks=[]; size=0
            if headers.get("content-length", "").isdigit() and int(headers["content-length"])>limit: raise ValueError("Response too large")
            while True:
                b=r.read1(65536); size+=len(b)
                if size>limit or time.monotonic()-start>10 or (deadline is not None and time.monotonic()>deadline): raise ValueError('Response limit exceeded')
                if not b: break
                chunks.append(b)
            return url,status,headers,b''.join(chunks)
        finally: c.close()
    raise ValueError('Too many redirects')

def parse_page(url,html,status=200,headers=None):
    s=BeautifulSoup(html,'html.parser'); headers=headers or {}; schema=[]; bad=0
    for tag in s.find_all('script',type='application/ld+json'):
        try: schema.append(json.loads(tag.string or tag.get_text()))
        except (ValueError,TypeError): bad+=1
    def meta(name):
        t=s.find('meta',attrs={'name':re.compile('^'+name+'$',re.I)}); return t.get('content','') if t else ''
    links=[{'url':urljoin(url,a['href']),'text':a.get_text(' ',strip=True)[:180]} for a in s.find_all('a',href=True)][:500]
    canonical=s.find('link',rel='canonical')
    for t in s(['script','style','noscript','template']): t.decompose()
    text=s.get_text(' ',strip=True)[:50000]
    return {'url':url,'status':status,'title':s.title.get_text(' ',strip=True) if s.title else '', 'description':meta('description'),'h1':[t.get_text(' ',strip=True) for t in s.find_all('h1')], 'robots':meta('robots')+' '+headers.get('x-robots-tag',''),'canonical':urljoin(url,canonical.get('href','')) if canonical else '', 'viewport':bool(meta('viewport')),'text':text,'links':links,'schema':schema,'json_ld_count':len(schema)+bad,'invalid_schema':bad,'phones':[x['url'][4:] for x in links if x['url'].lower().startswith('tel:')],'image_count':len(s.find_all('img')),'images_missing_alt':sum(not x.has_attr('alt') for x in s.find_all('img'))}

def crawl(url,max_pages=3,extra_urls=()):
    max_pages=max(1,min(int(max_pages),15)); p,_=public_url(url); hosts={p.hostname.lower()}; hosts.add(p.hostname.lower()[4:] if p.hostname.lower().startswith('www.') else 'www.'+p.hostname.lower())
    robots={}; issues=[]; pages=[]; seen=set(); queue=deque([url,*extra_urls]); deadline=time.monotonic()+40
    while queue and len(seen)<max_pages and time.monotonic()<deadline:
        u=queue.popleft(); q=urlsplit(u); u=urlunsplit((q.scheme,q.netloc,q.path or '/',q.query,''))
        if u in seen or q.hostname not in hosts or q.scheme not in ('http','https'): continue
        seen.add(u)
        try:
            origin=f'{q.scheme}://{q.netloc}'
            if origin not in robots:
                rp=RobotFileParser(); _,code,_,body=fetch(origin+'/robots.txt',100000,hosts,deadline=deadline)
                if code==200: rp.parse(body.decode('utf-8','replace').splitlines())
                elif code==404 or code==410: rp.parse(['User-agent: *','Allow: /'])
                else: raise ValueError('robots.txt unavailable; crawl skipped')
                robots[origin]=rp
            if not robots[origin].can_fetch(UA,u): issues.append({'url':u,'reason':'robots.txt disallows crawl'}); continue
            final,code,h,b=fetch(u,allowed_hosts=hosts,deadline=deadline)
            if 'text/html' not in h.get('content-type',''): issues.append({'url':u,'reason':f'Non-HTML HTTP {code}'}); continue
            page=parse_page(final,b,code,h); pages.append(page); issues.append({'url':u,'status':code,'reason':'HTML received; static extraction only' if code==200 else 'Non-200 HTML; content checks excluded'})
            delay=robots[origin].crawl_delay(UA) or .35
            if delay>5: issues.append({'url':u,'reason':'Crawl delay exceeds budget; stopping'}); break
            if queue: time.sleep(max(.35,delay))
        except Exception as e: issues.append({'url':u,'reason':type(e).__name__+': '+str(e)[:160]})
    return {'pages':pages,'crawl_notes':issues,'bounded':True,'attempted':len(seen)}
