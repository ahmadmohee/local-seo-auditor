"""Single-location intake and URL normalization. No network activity."""
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode
import re
ENTERPRISE='This plugin currently supports single-location business audits. Multi-location and enterprise bulk optimization are not supported.'
PLATFORMS={'Facebook':('facebook.com','fb.com'), 'Instagram':('instagram.com',), 'X':('x.com','twitter.com'), 'TikTok':('tiktok.com',), 'Pinterest':('pinterest.com','pinterest.co.uk'), 'LinkedIn':('linkedin.com',), 'YouTube':('youtube.com','youtu.be'), 'Apple Maps':('maps.apple.com',), 'Bing Places':('bing.com','bingplaces.com'), 'Yelp':('yelp.com','yelp.co.uk'), 'Tripadvisor':('tripadvisor.com','tripadvisor.co.uk'), 'Trustpilot':('trustpilot.com',)}
def clean_url(url):
    p=urlsplit(str(url).strip()); host=(p.hostname or '').lower().rstrip('.')
    if p.scheme not in ('http','https') or not host or p.username or p.password or p.port not in (None,80,443): raise ValueError('Provide a valid public HTTP(S) URL')
    if len(str(url))>2048 or any(c.isspace() for c in str(url)): raise ValueError('Invalid URL length or whitespace')
    return urlunsplit((p.scheme,p.netloc,p.path or '/',p.query,''))
def url_key(url):
    try:
        p=urlsplit(clean_url(url)); host=p.hostname.lower().removeprefix('www.')
        if host=='twitter.com': host='x.com'
        params=[(k,v) for k,v in parse_qsl(p.query,keep_blank_values=True) if not k.lower().startswith('utm_') and k.lower() not in ('fbclid','gclid','igshid','si')]
        return host+p.path.rstrip('/')+('?' + urlencode(sorted(params)) if params else '')
    except (ValueError,TypeError): return ''
def platform_url(platform,url):
    key=url_key(url)
    if not key: return False
    p=urlsplit(clean_url(url)); host=p.hostname.lower(); domains=PLATFORMS.get(platform)
    return bool(p.path.strip('/') and (not domains or any(host==d or host.endswith('.'+d) for d in domains)))
def enterprise(b):
    return bool(b.get('enterprise') or b.get('location_count',1)!=1 or len(b.get('locations') or [])>1 or str(b.get('model','')).lower() in ('enterprise','multi-location','multiple locations'))
GBP_REQUIRED = "An existing Google Business Profile is required. Please paste its link from Google Search or Google Maps. A Share link or the browser address is fine."

def validate_gbp_url(url):
    """Validate reference format only; never resolve a short link or fetch Google."""
    if not isinstance(url,str) or not url.strip(): raise ValueError(GBP_REQUIRED)
    try:
        raw=url.strip()
        if any(ord(c)<33 or ord(c)==127 for c in raw): raise ValueError('Invalid whitespace')
        p=urlsplit(clean_url(raw)); host=p.hostname.lower().rstrip('.')
        if p.scheme!='https' or p.port not in (None,443): raise ValueError('HTTPS required')
        path=p.path.rstrip('/')
        q={k.lower():v for k,v in parse_qsl(p.query) if v.strip()}
        # Explicit Google host patterns; this checks link shape, not ownership or target identity.
        google=bool(re.fullmatch(r'(?:www\.|maps\.)?google\.(?:com|[a-z]{2}|(?:com|co)\.[a-z]{2})',host))
        has_ref=any(k in q for k in ('q','query','cid','ludocid','kgmid','ftid','query_place_id','place_id','lpsid','si'))
        if google:
            if path in ('/search','/local','/localservices','/maps','/maps/search','/maps/place') and has_ref: return raw
            if host.startswith('maps.') and not path and has_ref: return raw
            if not path and has_ref: return raw
            if re.match(r'^/maps/(?:place|search)/[^/]+',path): return raw
        elif host in ('maps.app.goo.gl','share.google','g.page') and path and re.fullmatch(r'/[A-Za-z0-9_./~-]+',path):
            if not path.endswith('/review'): return raw
        elif host=='goo.gl' and re.fullmatch(r'/maps/[A-Za-z0-9_-]+',path): return raw
    except (ValueError,TypeError,AttributeError): pass
    raise ValueError('Invalid GBP reference. '+GBP_REQUIRED)

def validate_intake(b):
    if enterprise(b): raise ValueError(ENTERPRISE)
    for k in ('name','website','city','main_business_activity'):
        if not isinstance(b.get(k),str) or not b[k].strip() or len(b[k])>2048: raise ValueError('Required intake field: '+k)
    if b.get('model') not in ('storefront','service-area','hybrid'): raise ValueError('Select storefront, service-area or hybrid')
    priorities=b.get('priority_offerings');
    if not isinstance(priorities,list) or not 1<=len(priorities)<=5 or any(not isinstance(x,str) or not x.strip() or len(x)>200 for x in priorities): raise ValueError('Provide one to five priority services/products in order')
    if not isinstance(b.get('has_location_page'),bool): raise ValueError('Dedicated location or service-area page on business website: provide URL or explicitly indicate none')
    home=clean_url(b['website']); host=urlsplit(home).hostname.removeprefix('www.')
    for k in ('location_page_url','gbp_website'):
        if b.get(k) and urlsplit(clean_url(b[k])).hostname.removeprefix('www.')!=host: raise ValueError(k+' must be on the business website host')
    if b['has_location_page']!=bool(b.get('location_page_url')): raise ValueError('Location page choice and URL must agree')
    validate_gbp_url(b.get('gbp_url'))
    profiles=b.get('social_profiles',{})
    if not isinstance(profiles,dict) or len(profiles)>20: raise ValueError('Provide optional social profiles as platform: URL pairs (max 20)')
    if b.get('no_social_profiles') and any(profiles.values()): raise ValueError('No social profiles selected; remove supplied profiles or uncheck')
    for platform,url in profiles.items():
        if url and not platform_url(platform,url): raise ValueError('Invalid profile URL for '+platform)
    return b

def crawl_targets(b,extra=None,level='initial'):
    validate_intake(b)
    if level not in ('initial','extended','advanced'): raise ValueError('Unknown crawl level')
    limit={'initial':3,'extended':8,'advanced':15}[level]
    urls=[b['website'],b.get('location_page_url'),b.get('gbp_website')]
    if level!='initial': urls.extend(extra or [])
    out=[]; seen=set()
    for url in urls:
        if not url: continue
        u=clean_url(url); k=url_key(u)
        if k not in seen: out.append(u); seen.add(k)
    return out[:limit]
