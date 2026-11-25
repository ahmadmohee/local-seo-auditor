"""Original, evidence-based single-location audit engine."""
import re, json, csv, io, hashlib, unicodedata, datetime as dt, zipfile
from collections import Counter,defaultdict
from urllib.parse import urlsplit,parse_qs
from difflib import SequenceMatcher
from openpyxl import load_workbook
from onboarding import url_key, platform_url, enterprise, ENTERPRISE

VERSION='1.0.8'
RULESET='2.0'
LEGACY_VERSIONS={'1.0.0','1.0.1','1.0.2','1.0.3','1.0.4'}
CURRENT_RULESET_VERSIONS={'1.0.5','1.0.6','1.0.7',VERSION}

def website_identity(url):
    # Do not retain query parameters or credentials in a portable baseline.
    try:
        u=urlsplit(str(url or '')); return (u.hostname or '').lower().removeprefix('www.')+(u.path or '/').rstrip('/')
    except ValueError: return ''

def demonstration(url):
    try: h=(urlsplit(str(url or '')).hostname or '').lower().rstrip('.')
    except ValueError: return False
    return any(h==d or h.endswith('.'+d) for d in ('example.com','example.org','example.net','example','test','invalid','localhost'))

def readable(x):
    if x is None: return 'Information unavailable'
    if x is True: return 'Yes (supplied observation)'
    if x is False: return 'No (supplied observation)'
    if isinstance(x,dict): return '; '.join(str(k).replace('_',' ').capitalize()+': '+readable(v) for k,v in x.items()) or 'No records supplied'
    if isinstance(x,list): return '; '.join(readable(v) for v in x) or 'No matching items in supplied evidence'
    return str(x) if x!='' else 'Empty or not supplied'

def baseline_payload(r):
    return {'version':r['version'],'ruleset_version':r['ruleset_version'],'as_of':r['as_of'],'business':r['business'],'website_identity':website_identity(r['website']),'audit_classification':r['summary']['audit_classification'],'summary':r['summary'],'scores':r['scores'],'findings':[{'id':f['id'],'status':f['status']} for f in r['findings']]}

def validate_baseline(obj):
    if not isinstance(obj,dict) or obj.get('version') not in LEGACY_VERSIONS|CURRENT_RULESET_VERSIONS: raise ValueError('Unsupported baseline version')
    if not isinstance(obj.get('business'),str) or not obj['business'].strip(): raise ValueError('Baseline business identity required')
    if obj.get('version') in CURRENT_RULESET_VERSIONS and (obj.get('ruleset_version')!=RULESET or not isinstance(obj.get('website_identity'),str)): raise ValueError('Invalid current baseline identity or ruleset')
    fs=obj.get('findings'); allowed={'Pass','Fail','Partial','Review','Unknown','NA'}
    if not isinstance(fs,list) or len(fs)>2000 or any(not isinstance(f,dict) or not isinstance(f.get('id'),str) or not 0<len(f['id'])<=200 or f.get('status') not in allowed for f in fs): raise ValueError('Invalid baseline findings')
    if len({f['id'] for f in fs})!=len(fs): raise ValueError('Duplicate baseline finding IDs')
    return obj

POLICY='https://support.google.com/business/answer/3038177'; AREAS='https://support.google.com/business/answer/9157481'; SCHEMA='https://developers.google.com/search/docs/appearance/structured-data/local-business'; REVIEWS='https://developers.google.com/search/docs/appearance/structured-data/review-snippet'
MODULES={1:'GBP audit',2:'Policy compliance',3:'NAP consistency',4:'Service area coverage',5:'Category and service gaps',6:'Location page SEO',7:'Local keyword mapping',8:'Competitor benchmark',9:'Review intelligence',10:'Citations',11:'LocalBusiness schema',12:'Conversion and tracking',13:'GBP content',15:'Local GEO readiness',16:'Verification'}
WEIGHTS={1:15,2:10,3:10,4:5,5:5,6:15,7:5,8:5,9:10,10:5,11:5,12:5,15:5}
# Modules 13 and 16 are deliverables, not scored. Enterprise module 14 intentionally excluded.

def norm(x): return ' '.join(re.findall(r'\w+',unicodedata.normalize('NFKC',str(x or '')).casefold()))
def phone(x): return re.sub(r'\D','',str(x or ''))
def arr(x): return x if isinstance(x,list) else [i.strip() for i in re.split(r'[;|]',str(x or '')) if i.strip()]
def truth(x): return x is True or norm(x) in ('yes','true','1','y')
def val(x): return x is not None and x!='' and x!=[] and x!={}
def number(x):
    try: return float(str(x).replace(',','').replace('%',''))
    except (ValueError,TypeError): return None

def read_table(data,name='input.csv',sheet=None,preview=False):
    if len(data)>5_000_000: raise ValueError('File exceeds 5 MB')
    if data[:2]==b'PK':
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if sum(i.file_size for i in z.infolist())>20_000_000 or len(z.infolist())>500: raise ValueError('XLSX expansion exceeds limits')
        w=load_workbook(io.BytesIO(data),read_only=True,data_only=True,keep_links=False); out={}
        try:
            for s in ([w[sheet]] if sheet else (list(w)[:12] if preview else list(w)[:1])):
                rows=[]
                for i,r in enumerate(s.iter_rows(max_col=min(s.max_column or 100,100),values_only=True)):
                    if preview and i>=8: break
                    if i>=10001 or (i+1)*min(s.max_column or 100,100)>200000: raise ValueError('Sheet exceeds row/cell budget')
                    rows.append([str(x) if isinstance(x,(dt.date,dt.datetime)) else x for x in r])
                out[s.title]=rows
        finally: w.close()
        return out
    text=data.decode('utf-8-sig'); sample=text[:8192]
    try: dialect=csv.Sniffer().sniff(sample,delimiters=',;\t')
    except csv.Error: dialect=csv.excel
    rows=[]; cells=0
    for i,r in enumerate(csv.reader(io.StringIO(text),dialect)):
        if preview and i>=8: break
        cells+=len(r)
        if i>=10001 or len(r)>100 or cells>200000: raise ValueError('CSV exceeds limits')
        rows.append(r)
    return {'CSV':rows}

ALIASES={'business name':'name','business':'name','store code':'store_code','primary category':'primary_category','additional categories':'categories','website':'website','website url':'website','primary phone':'phone','phone number':'phone','address line 1':'street','address line 2':'street2','locality':'city','administrative area':'region','postal code':'postcode','country region':'country','business description':'description','service areas':'service_areas','opening hours':'hours','special hours':'special_hours'}
def rows_as_dicts(rows):
    if not rows: return []
    header=[ALIASES.get(norm(x),norm(x).replace(' ','_')) for x in rows[0]]
    return [{k:v for k,v in zip(header,r) if k and val(v)} for r in rows[1:] if any(val(x) for x in r)]

def profile_import(rows):
    data=rows_as_dicts(rows)
    if len(data)!=1: raise ValueError(ENTERPRISE if len(data)>1 else 'No profile row found; supply a single profile with header row')
    b=data[0]
    if b.get('street'): b['address']=' '.join(str(b[k]) for k in ['street','street2','city','region','postcode','country'] if k in b)
    return b

def flatten_schema(obj):
    if isinstance(obj,list):
        for x in obj: yield from flatten_schema(x)
    elif isinstance(obj,dict):
        if '@type' in obj: yield obj
        for k,v in obj.items():
            if k!='@context' and isinstance(v,(dict,list)): yield from flatten_schema(v)

def local_schema(x):
    types=arr(x.get('@type')); return any(t in ('LocalBusiness','Restaurant','Dentist','Store','Hotel','LodgingBusiness','MedicalClinic','AutoRepair','Plumber','Electrician','HVACBusiness','ProfessionalService','FoodEstablishment','HealthAndBeautyBusiness','RealEstateAgent','SportsActivityLocation','EntertainmentBusiness') or str(t).endswith(('Store','Business')) for t in types)

def audit(b, pages=None, competitors=None, reviews=None, citations=None, queries=None, previous=None, content_drafts=None, as_of=None):
    if not isinstance(b,dict) or not b.get('name'): raise ValueError('Business name is required')
    if enterprise(b): raise ValueError(ENTERPRISE)
    all_pages=pages or []; pages=[p for p in all_pages if p.get('status')==200]; demo=demonstration(b.get('website')); g=b.get('gbp_observations') or {};
    if not isinstance(g,dict): raise ValueError('GBP observations must be a field map')
    # Explicit profile observations take precedence for GBP-specific evidence, not onboarding identity.
    b={**b,**{k:v for k,v in g.items() if k in ('primary_category','categories','phone','address','gbp_website','hours','special_hours','description','services','attributes','photos','verification_status','booking_url','products','social_links','posts','address_visible','service_areas','review_count')}}
    competitors=competitors or []; citations=citations or []; queries=queries or []; findings=[]; extra={}; now=dt.date.fromisoformat(as_of) if as_of else dt.date.today()
    def add(m,id,status,observed,action,source='Supplied evidence',impact=3,effort=2):
        findings.append({'id':id,'module':m,'area':MODULES[m],'status':status,'observed':readable(observed)[:1500],'action':action,'source':str(source or 'Supplied evidence')[:2048],'impact':impact,'effort':effort,'priority':round(impact/effort,2) if status in ('Fail','Partial','Review') else 0})
    def check(m,id,key,action,required=True):
        x=g.get(key); add(m,id,'NA' if not required else ('Pass' if val(x) else ('Fail' if key in g else 'Unknown')),x if val(x) else ('Observed empty' if key in g else 'No GBP observation supplied'),action,'Supplied GBP observation (not live verified)')
    sab=norm(b.get('model')) in ('service area','service area business','sab'); hybrid=norm(b.get('model'))=='hybrid'; model_known=sab or hybrid or norm(b.get('model'))=='storefront'
    for key,action in {'name':'Confirm real-world business name','primary_category':'Choose the most specific truthful primary category','phone':'Provide a reachable business phone','gbp_website':'Link to the most relevant canonical landing page','hours':'Confirm customer-facing hours','special_hours':'Confirm upcoming holiday hours','description':'Add a truthful description','services':'Document offered services where applicable','attributes':'Review eligible attributes','photos':'Review current representative media','verification_status':'Check verification in owner dashboard'}.items(): check(1,'gbp_'+key,key,action)
    if 'name' not in g and b.get('gbp_name'): g={**g,'name':b['gbp_name']}; findings[0].update(status='Pass',observed=readable(g['name']),source='Supplied GBP name observation (not live verified)')
    check(1,'gbp_address','address','Confirm public address or hide for service-area-only business',not sab)
    for key,action in [('booking_url','Review booking URL if applicable'),('products','Review products if eligible'),('social_links','Review official social profiles'),('posts','Review recent posts where available')]:
        x=g.get(key); add(1,'gbp_'+key,'Pass' if val(x) else 'Unknown',x or 'Eligibility or evidence not supplied',action)
    desc=g.get('description'); add(1,'description_length','Unknown' if desc is None else ('Fail' if len(str(desc))>750 else 'Pass'),len(str(desc)) if desc is not None else 'Unknown','Keep description within 750 characters')
    for k,action in [('operational_status_correct','Confirm accurate open or closed status'),('map_pin_correct','Verify map pin against physical entrance or eligible location'),('logo_correct','Use current recognizable brand logo'),('cover_photo_representative','Use a truthful representative cover image'),('booking_link_correct','Confirm booking destination and service relevance')]:
        x=g.get(k); add(1,'gbp_'+k,'Unknown' if x is None else ('Pass' if truth(x) else 'Fail'),x,action)
    for k,days,action in [('last_post_date',30,'Review posting cadence; this is an editorial threshold, not a ranking factor'),('last_photo_date',90,'Refresh representative images if stale')]:
        x=g.get(k); age=None
        try: age=(now-dt.date.fromisoformat(str(x)[:10])).days
        except (ValueError,TypeError): pass
        add(1,'gbp_'+k,'Unknown' if age is None or age<0 else ('Review' if age>days else 'Pass'),x,action)
    brand=b.get('real_world_name'); add(2,'policy_name','Unknown' if not brand or not g.get('name') else ('Pass' if norm(brand)==norm(g['name']) else 'Review'),f'Observed GBP name: {g.get("name") or "unverified"}; real-world name: {brand or "unverified"}','Verify signage and branding; remove unsupported modifiers',POLICY,5)
    visible=b.get('address_visible'); add(2,'policy_address','NA' if model_known and not sab else ('Unknown' if not sab or visible is None else ('Fail' if truth(visible) else 'Pass')),visible,'Hide address for service-area-only business without customer-facing premises',POLICY,5)
    for key,action in [('virtual_office','Verify staffed eligible premises'),('duplicate_profile','Investigate possible duplicate; do not delete automatically'),('review_incentives','Do not offer incentives for reviews')]:
        x=b.get(key); add(2,'policy_'+key,'Unknown' if x is None else ('Review' if truth(x) else 'Pass'),x,action,POLICY,5)
    areas=arr(b.get('service_areas')); add(2,'policy_areas','NA' if model_known and not(sab or hybrid) else ('Unknown' if 'service_areas' not in b else ('Fail' if len(areas)>20 else 'Pass')),len(areas),'Keep within Google limit and actual operational footprint',AREAS,5)
    website=' '.join(str(p.get('text','')) for p in pages); schemas=[x for p in pages for x in flatten_schema(p.get('schema',[])) if local_schema(x)]
    observed_phones={phone(x) for p in pages for x in p.get('phones',[]) if phone(x)}; observed_phones|={phone(x.get('telephone')) for x in schemas if x.get('telephone')}; observed_phones|={phone(x) for x in arr(b.get('observed_website_phones')) if phone(x)}; target=phone(b.get('phone')); allowed={target,*map(phone,arr(b.get('tracking_phones')))}-{''}
    add(3,'nap_phone','Unknown' if not(target and observed_phones) else ('Pass' if observed_phones<=allowed else ('Partial' if allowed&observed_phones else 'Review')),sorted(observed_phones),'Reconcile with verified profile number; confirm country code, tracking and branch ownership',b.get('website','Website'),5)
    names=[x.get('name') for x in schemas if x.get('name')]; add(3,'nap_name','Unknown' if not names else ('Pass' if all(norm(x)==norm(b['name']) for x in names) else 'Review'),names,'Confirm schema entity names and branch branding')
    addr=b.get('address'); add(3,'nap_address','NA' if sab else ('Unknown' if not(addr and website) else ('Pass' if norm(addr) in norm(website) else 'Review')),addr,'Verify address in visible location content; differences may be formatting')
    supported=arr(b.get('confirmed_service_areas')); missing=[x for x in supported if norm(x) not in {norm(a) for a in areas}]; extra_areas=[x for x in areas if norm(x) not in {norm(a) for a in supported}]
    add(4,'area_alignment','Unknown' if not supported or 'service_areas' not in b else ('Partial' if missing or extra_areas else 'Pass'),{'missing':missing,'unconfirmed':extra_areas},'Review actual service footprint before updating GBP; do not add unsupported areas')
    area_content=[x for x in supported if norm(x) not in norm(website)]; add(4,'area_content','Unknown' if not supported or not pages else ('Review' if area_content else 'Pass'),area_content,'Consider useful unique service-area information; avoid doorway pages')
    services=arr(b.get('confirmed_services')); gbps=arr(b.get('services')); gaps=[x for x in services if norm(x) not in {norm(y) for y in gbps}]; add(5,'service_alignment','Unknown' if not services or 'services' not in b else ('Partial' if gaps else 'Pass'),gaps,'Add only verified eligible services')
    competitor_cats=sorted({x for c in competitors for x in arr(c.get('categories'))+arr(c.get('primary_category')) if norm(x) not in {norm(y) for y in arr(b.get('categories'))+arr(b.get('primary_category'))}}); add(5,'category_gap','Unknown' if not competitors or not b.get('primary_category') or not any(c.get('primary_category') or c.get('categories') for c in competitors) else ('Review' if competitor_cats else 'Pass'),competitor_cats,'Check live category availability and relevance before adding')
    if not all_pages: add(6,'page_evidence','Unknown','No accessible HTML','Supply relevant landing page or crawl result')
    for p in all_pages:
        u=p.get('url',''); key=hashlib.sha256(u.encode()).hexdigest()[:12]
        if p.get('status')!=200:
            add(6,key+'_status','Fail' if p.get('status') else 'Unknown',p.get('status'),'Investigate non-200 landing page; do not assess error-page content',u,4); continue
        def pc(k,ok,action,observed=None): add(6,f'{key}_{k}','Pass' if ok else 'Fail',p.get(k) if observed is None else observed,action,u,4 if k in ('status','robots') else 3)
        pc('status',p.get('status')==200,'Resolve non-200 landing page'); pc('title',bool(p.get('title')),'Write a descriptive unique title'); pc('description',bool(p.get('description')),'Add useful meta description'); add(6,key+'_h1','Pass' if any(str(h).strip() for h in p.get('h1',[])) else 'Review',p.get('h1') or 'No non-empty H1 extracted from static HTML; rendered DOM not inspected','Inspect rendered primary heading; add a clear H1 if genuinely absent',u); pc('robots','noindex' not in str(p.get('robots','')).lower(),'Investigate noindex directive'); pc('viewport',bool(p.get('viewport')),'Add responsive viewport');
        add(6,key+'_canonical','Unknown' if not p.get('canonical') else ('Pass' if p['canonical'].rstrip('/')==u.rstrip('/') else 'Review'),p.get('canonical'),'Verify canonical is intentional',u)
    if 'dedicated_location_page' in b:
        add(6,'dedicated_location_page','Pass' if truth(b['dedicated_location_page']) else 'NA',b['dedicated_location_page'],'Consider a dedicated page only if it provides distinct useful location information')
    if b.get('has_location_page') is False:
        extra['Location page brief']=[{'instruction':'Assess whether the homepage already meets local intent; if a distinct page is warranted, draft URL, title, meta, headings, useful local content, NAP, schema, internal links and conversion CTA. Avoid doorway pages.','city':b.get('city'),'activity':b.get('main_business_activity'),'priorities':b.get('priority_offerings',[])}]
    for p in pages:
        u=p.get('url',''); key=hashlib.sha256(u.encode()).hexdigest()[:12]; cityname=norm(b.get('city'))
        if cityname:
            add(6,key+'_local_title','Pass' if cityname in norm(p.get('title')) else 'Review',p.get('title'),'Check whether the title should mention this location',u)
        if services:
            absent=[x for x in services if norm(x) not in norm(p.get('text'))]; add(6,key+'_local_services','Partial' if absent else 'Pass',absent,'Describe relevant confirmed services naturally; not every page needs every service',u)
    for k,action in [('trust_signals_present','Add verified licences or trust signals if relevant'),('accessible_information_present','Provide accessible visitor information where applicable'),('emergency_service_visible','Make verified emergency availability clear'),('internal_location_link_present','Link relevant location page from navigation or location finder')]:
        if k in b: add(6,k,'Pass' if truth(b[k]) else 'Review',b[k],action)
    titles=Counter(norm(p.get('title')) for p in pages if p.get('title')); dup=[k for k,v in titles.items() if v>1]; add(6,'duplicate_titles','Unknown' if len(pages)<2 else ('Review' if dup else 'Pass'),dup,'Review repeated location titles and content')
    # Query/page relationships: not a ranking measurement.
    qmap=defaultdict(list)
    for r in queries:
        if r.get('query') and r.get('page'): qmap[norm(r['query'])].append(r)
    city=norm(b.get('city')); geo=[{'query':q,'evidence_type':'Supplied query-by-page records','pages':sorted({x['page'] for x in rs}),'clicks':sum(number(x.get('clicks')) or 0 for x in rs),'impressions':sum(number(x.get('impressions')) or 0 for x in rs)} for q,rs in qmap.items() if (city and city in q) or any(norm(a) in q for a in supported) or 'near me' in q]; multi=[x for x in geo if len(x['pages'])>1]; extra['Local keywords']=geo
    add(7,'query_page','Unknown' if not qmap or not geo else ('Review' if multi else 'Pass'),multi[:15],'Review competing URLs, intent and page mapping; multiple URLs alone are not proof of cannibalization')
    extra['Competitors']=[{k:c.get(k) for k in ('name','primary_category','categories','services','rating','review_count','source','observed_at')} for c in competitors]; add(8,'competitor_evidence','Unknown' if not competitors else 'Pass',len(competitors),'Compare equivalent businesses using dated evidence')
    for c in competitors:
        if number(c.get('review_count')) is not None and number(b.get('review_count')) is not None:
            add(8,'comp_'+hashlib.sha256(str(c.get('name')).encode()).hexdigest()[:8],'Review' if number(c['review_count'])>number(b['review_count']) else 'Pass',f"{c.get('name')}: {c['review_count']} vs {b['review_count']}",'Review legitimate customer feedback acquisition; volume is not a ranking guarantee',c.get('source','Supplied competitor data'))
    # Count matching review records, not occurrences. Preserve priority order and
    # deduplicate normalized phrases, without inferring that terms are GBP services.
    rev=reviews or []; dates=[]; ratings=[]; answered=[]; negative=[]
    review_terms={}
    for term in [*arr(b.get('priority_offerings'))[:5],*services]:
        if norm(term): review_terms.setdefault(norm(term),str(term).strip())
    themes=Counter({term:0 for term in review_terms}); review_text_count=0
    for r in rev:
        try:
            d=dt.date.fromisoformat(str(r.get('date',''))[:10]);
            if d<=now: dates.append(d)
        except ValueError: pass
        n=number(r.get('rating'))
        if n is not None and 1<=n<=5: ratings.append(n)
        if 'responded' in r: answered.append(truth(r['responded']))
        text=norm(r.get('text'))
        if text:
            review_text_count+=1
            for term in review_terms:
                if ' '+term+' ' in ' '+text+' ': themes[term]+=1
        if n is not None and n<=2 and 'responded' in r and not truth(r['responded']): negative.append(str(r.get('text',''))[:300])
    mentions_note=('No review sample supplied' if not rev else 'Review text unavailable' if not review_text_count else 'No service terms supplied for analysis' if not review_terms else 'Literal normalized phrase matches in supplied review text; zero means not found in the sample, not absent from all reviews.')
    mentions={label:themes[key] for key,label in review_terms.items()} if review_text_count and review_terms else None
    metrics={'sample_size':len(rev),'dated_sample':len(dates),'average_rating':round(sum(ratings)/len(ratings),2) if ratings else None,'response_rate':round(sum(answered)/len(answered)*100,1) if answered else None,**{f'count_{n}d':sum((now-d).days<n for d in dates) for n in (30,60,90)},'service_mentions':mentions,'unanswered_low_rating_count':len(negative),'note':'No review sample supplied; zero sample counts are not zero actual reviews.' if not rev else 'Sample only; counts are not population velocity unless complete.','text_sample_size':review_text_count,'service_mentions_note':mentions_note}; extra['Review metrics']=[metrics]
    add(9,'review_response','Unknown' if not answered else ('Review' if negative or metrics['response_rate']<80 else 'Pass'),metrics,'Respond individually to unanswered reviews; no incentives or review gating')
    for c in citations:
        mismatches=[k for k in ('name','phone','address') if val(c.get(k)) and val(b.get(k)) and (phone(c[k])!=phone(b[k]) if k=='phone' else norm(c[k])!=norm(b[k])) and not(k=='address' and sab) and not(k=='phone' and phone(c[k]) in allowed)]
        add(10,'citation_'+hashlib.sha256(str(c.get('url',c.get('name'))).encode()).hexdigest()[:10],'Review' if mismatches else 'Pass' if any(val(c.get(k)) and val(b.get(k)) for k in ('name','phone','address')) else 'Unknown',mismatches,'Confirm and correct inconsistent listing details',c.get('url','Supplied citation'))
    if not citations: add(10,'citation_evidence','Unknown','No citation observations','Supply listings from relevant directories, Apple Business Connect or Bing Places')
    add(11,'local_schema','Unknown' if not pages else ('Pass' if schemas else 'Review'),len(schemas),'Add or validate appropriate LocalBusiness markup',SCHEMA)
    add(11,'schema_json','Unknown' if not pages else ('Fail' if any(p.get('invalid_schema') for p in pages) else 'Pass' if any(p.get('schema') or p.get('json_ld_count',0) for p in pages) else 'NA'),sum(p.get('invalid_schema',0) for p in pages),'Repair invalid JSON-LD',SCHEMA)
    add(11,'schema_reviews','Unknown' if not schemas else ('Review' if any('aggregateRating' in s or 'review' in s for s in schemas) else 'Pass'),'Self-serving review markup eligibility','Do not expect self-serving LocalBusiness review stars',REVIEWS)
    schema={'@context':'https://schema.org','@type':b.get('schema_type','LocalBusiness'),'name':b['name']}
    for k,v in [('url',b.get('website')),('telephone',b.get('phone')),('description',b.get('description')),('areaServed',supported),('sameAs',arr(b.get('social_links')))]:
        if val(v): schema[k]=v
    if not sab and b.get('address'): schema['address']={'@type':'PostalAddress',**{out:b[k] for k,out in [('street','streetAddress'),('city','addressLocality'),('region','addressRegion'),('postcode','postalCode'),('country','addressCountry')] if b.get(k)}}; schema['address'].setdefault('streetAddress',b['address'])
    if b.get('opening_hours_specification'): schema['openingHoursSpecification']=b['opening_hours_specification']
    extra['Proposed schema']=[{'json_ld':json.dumps(schema,ensure_ascii=False,indent=2),'note':'Draft; confirm subtype, public address, hours and all values. Google eligibility not guaranteed.'}]
    add(12,'click_to_call','Unknown' if not pages else ('Pass' if any(p.get('phones') for p in pages) else 'Review' if not target else 'Fail'),sorted(observed_phones),'Add clear click-to-call where relevant')
    link=b.get('gbp_website'); tracked=bool(link and 'utm_source' in parse_qs(urlsplit(link).query)); add(12,'utm','Unknown' if not link else ('Pass' if tracked else 'Review'),link,'Consider consistent UTM tracking for GBP link; preserve canonical')
    booking=b.get('booking_url'); links=[l for p in pages for l in p.get('links',[]) if re.search(r'book|appointment|quote|reserve|contact',l.get('text',''),re.I)]; add(12,'cta','Unknown' if not pages else ('Pass' if links else 'Review'),len(links),'Review actual mobile conversion journey; CTA presence is not proof of function')
    target_pages=[p for p in all_pages if link and p['url'].split('?')[0].rstrip('/')==link.split('?')[0].rstrip('/')]; add(12,'destination','Unknown' if not target_pages else ('Pass' if target_pages[0].get('status')==200 else 'Fail'),link,'Confirm destination serves the correct location and returns 200')
    extra['Content briefs']=[{'type':t,'instruction':i,'verified_facts':{'name':b['name'],'services':services,'areas':supported}} for t,i in [('Description','Draft factual description under 750 characters; no promotional claims or links'),('Posts','Draft four dated posts with verified service and CTA'),('Reviews','Draft individual respectful responses without personal information'),('Media','Prepare shot list showing actual premises, people with consent and services'),('FAQs','Draft answers grounded in confirmed services and policies')]]
    if content_drafts: extra['Content drafts']=[{'draft':str(x),'note':'AI draft; owner approval required'} for x in content_drafts]
    add(15,'geo_entity','Unknown' if not pages else ('Pass' if schemas and names and any(norm(n)==norm(b['name']) for n in names) else 'Review'),'Entity markup and naming','Use stable, consistent entity information on accessible pages')
    add(15,'geo_services','Unknown' if not pages or not services else ('Pass' if all(norm(x) in norm(website) for x in services) else 'Partial'),services,'Make actual offerings explicit in readable content')
    add(15,'geo_citations','Unknown' if not citations else 'Review',len(citations),'Check authority and accuracy of independent references; no live AI visibility claim')
    profiles=b.get('social_profiles') or {}; observed_social=b.get('social_observations') or {}; social_rows=[]
    site_links={url_key(l.get('url')) for p in pages for l in p.get('links',[]) if url_key(l.get('url'))}
    schema_links={url_key(u) for p in pages for entity in flatten_schema(p.get('schema',[])) for u in arr(entity.get('sameAs')) if url_key(u)}
    gbp_links={url_key(u) for u in arr(b.get('social_links')) if url_key(u)}
    for platform,url in profiles.items():
        if not url: continue
        key=url_key(url); valid=platform_url(platform,url); obs=observed_social.get(platform,{})
        def presence(keys,known): return 'Present' if key and key in keys else 'Not found in supplied evidence' if known else 'Unverified'
        def compare(k):
            if (k=='address' and sab) or not val(obs.get(k)) or not val(b.get(k)): return 'Unverified / N/A'
            same=phone(obs[k]) in allowed if k=='phone' else norm(obs[k])==norm(b[k]); return 'Consistent' if same else 'Review discrepancy'
        row={'platform':platform,'url':url,'format':'Valid format (not live verified)' if valid else 'Review URL','website_link':presence(site_links,bool(pages)),'schema_sameAs':presence(schema_links,bool(pages)),'gbp_link':presence(gbp_links,'social_links' in b),'name':compare('name'),'address':compare('address'),'phone':compare('phone'),'profile_website':'Unverified' if not obs.get('website') else 'Consistent' if url_key(obs['website'])==url_key(b.get('website')) else 'Review destination','hours':compare('hours'),'observed_at':obs.get('observed_at'),'source':obs.get('source','Owner-supplied URL; no social crawl')}
        social_rows.append(row)
        mismatch=any(v.startswith('Review') for v in row.values() if isinstance(v,str))
        add(10,'social_'+hashlib.sha256(platform.encode()).hexdigest()[:10],'Review' if mismatch else 'Unknown',row,'Verify official profile and reconcile observed discrepancies; review relevant links and sameAs. Missing platform is not a ranking penalty.',url)
    if social_rows: extra['Social & Entity Audit']=social_rows
    if profiles:
        existing=arr(schema.get('sameAs')); proposed=[u for p,u in profiles.items() if u and platform_url(p,u)]; schema['sameAs']=list(dict.fromkeys(existing+proposed)); extra['Proposed schema'][0]['json_ld']=json.dumps(schema,ensure_ascii=False,indent=2)
    priorities=arr(b.get('priority_offerings'))[:5]; alignment=[]
    def mention(term,values,known): return 'Present' if any(norm(term) in norm(x) for x in values) else 'Not found in supplied evidence' if known else 'Unverified'
    for rank,term in enumerate(priorities,1):
        row={'priority':rank,'offering':term,'gbp_services_products':mention(term,gbps+arr(b.get('products')),'services' in b or 'products' in b),'gbp_description':mention(term,[b.get('description')],'description' in b),'sampled_website':mention(term,[website],bool(pages)),'review_sample':('Present' if themes[norm(term)] else 'Not found in supplied evidence') if review_text_count and norm(term) else 'Unverified','gbp_posts':mention(term,arr(b.get('posts')),'posts' in b),'social_sample':mention(term,[o.get('description','') for o in observed_social.values()],bool(observed_social)),'category_candidate':'Confirm against actual business activity and current eligible category taxonomy','note':'Absence in a sample is not proof of absence across the website or platform.'}; alignment.append(row)
        if row['sampled_website']=='Not found in supplied evidence' or row['gbp_services_products']=='Not found in supplied evidence': add(5,'priority_'+hashlib.sha256(norm(term).encode()).hexdigest()[:10],'Review',row,'Review visibility of this confirmed priority offering; add only truthful relevant content and links.',impact=4,effort=2)
    if priorities: extra['Commercial priorities']=alignment
    if b.get('main_business_activity'): extra['Content briefs'].append({'type':'Category and commercial alignment','instruction':'Recommend category candidates based on main activity; verify current eligibility. Draft content and appropriate CTA for priority offerings in order. No invented claims.','verified_facts':{'activity':b['main_business_activity'],'priorities':priorities}})
    # Deterministic, editable content drafts and evidence collection templates. No network calls.
    market=str(b.get('city') or '').split(',')[0].strip(); activity=str(b.get('main_business_activity') or '').strip(); name=b['name']; offering_text=', '.join(priorities)
    if not geo:
        suggestions=[]; seen=set()
        for term in list(dict.fromkeys([*priorities,*([activity] if activity else [])])):
            for q,intent in [(f'{term} {market}'.strip(),'Local commercial'),(f'{term} near me','Local transactional')]:
                if norm(q) in seen: continue
                seen.add(norm(q)); suggestions.append({'query':q,'intent':intent,'suggested_destination':f'Relevant existing {term} page or homepage; confirm search intent before creating a page','evidence_type':'Suggested keyword – not measured','note':'Validate search demand, relevance and existing URL mapping in Search Console; no volume or rank claimed.'})
        extra['Local keywords']=suggestions
    extra['Competitor evidence template']=[{'name':'','source':'','observed_at':'','primary_category':'','categories':'','services':'','rating':'','review_count':'','note':'Enter comparable business, public source and date; do not record assumed ranking.'} for _ in range(5)]
    if market and activity and b.get('has_location_page') is False:
        slug=re.sub(r'[^a-z0-9]+','-',market.lower()).strip('-') or 'location'
        extra['Location page brief']=[{'field':k,'draft':v,'instruction':i} for k,v,i in [
            ('Suggested URL','/service-areas/'+slug+'/','Use only if a distinct location page is justified; check existing URL mapping.'),
            ('Title',f'{activity} in {market} | {name}','Confirm actual operational coverage and title uniqueness.'),
            ('Meta description',f'Explore {activity.lower()} from {name}. Contact us to discuss {offering_text or activity.lower()} and confirm availability in {market}.','Verify service and location claims before publishing.'),
            ('H1',f'{activity} in {market}','Publish only if the business genuinely serves this area.'),
            ('Intro',f'{name} specializes in {activity.lower()}. Contact us to discuss {offering_text or activity.lower()} and confirm whether your location is served.','Add real location-specific details, verified examples and operational scope.'),
            ('Service sections','; '.join(priorities),'Describe each confirmed offering, eligibility and real process; link to relevant existing pages.'),
            ('CTA','Contact us to discuss your requirements','Link to the actual verified contact or enquiry route.'),
            ('Internal links','Relevant homepage, service pages and navigation','Use descriptive anchors; avoid creating duplicate doorway pages.')]]
    drafts=[]
    if activity:
        desc=f'{name} specializes in {activity.lower()}.'
        if priorities: desc+=' Our offerings include '+offering_text+'.'
        desc+=' Contact us to discuss your requirements and confirm service availability.'
        if len(desc)>750: desc=f'{name[:150]} specializes in {activity[:250].lower()}. Contact us to discuss your requirements and confirm availability.'
        drafts.append({'type':'GBP description','draft':desc,'note':'Owner-supplied activity and offerings; confirm accuracy and current 750-character limit. No links or promotional claims.'})
        for term in priorities:
            if market:
                slug=re.sub(r'[^a-z0-9]+','-',term.lower()).strip('-')
                drafts.append({'type':f'Website offering page: {term}','draft':f'Proposed path: /{slug or "offering"}/\nTitle: {term} in {market} | {name}\nH1: {term} in {market}\nMeta: Explore {term.lower()} from {name}. Contact us to confirm details and availability in {market}.\nIntro: Contact {name} to discuss {term.lower()} and confirm whether we can meet your requirements.\nCTA: Contact us','note':'Use the existing relevant URL if available. Verify the actual offering and operational coverage; add distinctive factual details before publishing.'})
            drafts.append({'type':'GBP service description / post','draft':f'Need help with {term.lower()}? Contact {name} to discuss your requirements and confirm availability.','note':'Review actual service scope and eligible post format; use an approved CTA and link only.'})
        drafts.append({'type':'GBP review response template','draft':'Thank you for taking the time to share your feedback. We appreciate the opportunity to learn from your experience. Please contact us directly if you would like to discuss any concerns.','note':'Personalize to the actual review; do not disclose personal information or make unsupported promises.'})
        drafts.append({'type':'Website FAQ draft','draft':f'What services do you offer? {name} offers {offering_text or activity.lower()}. Contact us to confirm the service details and availability for your location.','note':'Verify all service statements before publication.'})
    if drafts: extra['Content drafts']=drafts+extra.get('Content drafts',[])
    for row in alignment:
        row['offering_action']=f"Review the {row['offering']} page, approved GBP service/product entry and relevant CTA. Add accurate details and links only where confirmed missing."
    if demo:
        for f in findings: f['source']='DEMONSTRATION — '+f['source']
    # Multiple observations of the same finding ID must not inflate scoring or create an invalid baseline.
    unique={}
    for f in findings:
        old=unique.get(f['id'])
        if old is None: unique[f['id']]=f
        elif old['status']!=f['status']:
            old.update(status='Review',observed='Conflicting supplied observations: '+old['observed'][:650]+'; '+f['observed'][:650],priority=1)
    findings=list(unique.values())
    # Commercial prioritization: editorial heuristic, not ranking weights.
    for f in findings:
        if f['priority']:
            relevant=any(norm(x) in norm(f['observed']+' '+f['action']) for x in priorities)
            f['commercial_relevance']='High' if relevant else 'General'
            f['priority']=100 if f['module']==2 and f['status']=='Fail' else round(30*(1 if relevant else .3)+30*f['impact']/5+20*({'Fail':1,'Partial':.6,'Review':.4}[f['status']])+10*(.5 if f['status']=='Review' else 1)+10/f['effort'],2)
    # Per-module coverage prevents repeated checks in one module distorting total weight.
    scores=[]; total_weight=0; scored_weight=0; earned=0
    for m,w in WEIGHTS.items():
        fs=[f for f in findings if f['module']==m and f['status']!='NA']; known=[f for f in fs if f['status'] in ('Pass','Partial','Fail')]; cov=len(known)/len(fs) if fs else 0; score=sum({'Pass':1,'Partial':.5,'Fail':0}[f['status']] for f in known)/len(known) if known else None
        if fs: total_weight+=w; scored_weight+=w*cov; earned+=w*cov*(score or 0)
        scores.append({'module':MODULES[m],'weight':w,'checks':len(fs),'verified':len(known),'coverage_pct':round(100*cov,1),'score_pct':round(100*score,1) if score is not None else None})
    summary={'maturity_pct':round(100*earned/scored_weight,1) if scored_weight else None,'coverage_pct':round(100*scored_weight/total_weight,1) if total_weight else 0,'policy_flags':sum(f['module']==2 and f['status'] in ('Review','Fail') for f in findings),'note':'Maturity is the weighted score of evaluated checks only, not a ranking prediction. Evidence coverage is the weighted share of applicable checks evaluated; unknown and manual-review checks reduce coverage. Zero detected policy flags does not establish compliance.'}
    classification='Demonstration' if demo else 'Preliminary' if summary['coverage_pct']<50 else 'Evidence-supported' if summary['coverage_pct']<85 else 'Comprehensive evidence coverage'
    summary['audit_classification']=classification; summary['ruleset_version']=RULESET
    if demo:
        summary['demonstration_maturity_pct']=summary['maturity_pct']; summary['demonstration_coverage_pct']=summary['coverage_pct']; summary['maturity_pct']=None; summary['coverage_pct']=None; summary['demonstration_policy_flags']=summary['policy_flags']; summary['policy_flags']=None; summary['note']='Demonstration only: reserved example/test domain. No real-business maturity, coverage or compliance score. Sample calculations are illustrative; do not implement changes against the placeholder.'
    if previous:
        validate_baseline(previous)
        if previous.get('business') and norm(previous['business'])!=norm(b['name']): raise ValueError('Baseline belongs to a different business')
        old_site=previous.get('website_identity') or website_identity(previous.get('website')); new_site=website_identity(b.get('website'))
        if old_site and old_site!=new_site: raise ValueError('Baseline belongs to a different website or location page')
        same_rules=previous.get('ruleset_version')==RULESET and bool(old_site)
        if previous.get('audit_classification') and (previous['audit_classification']=='Demonstration')!=demo: raise ValueError('Cannot compare demonstration and real-business audits')
        summary['comparison_note']='Comparable ruleset and website identity; compare equivalent evidence.' if same_rules else 'Legacy or unidentified website baseline: status differences are informational only; establish a new Ruleset 2.0 baseline. Do not interpret as verified improvement or regression.'
        old={x['id']:x for x in previous.get('findings',[])}; new={x['id']:x for x in findings}; changes=[]
        for k in sorted(old.keys()|new.keys()):
            a=old.get(k,{}).get('status','Not present'); z=new.get(k,{}).get('status','Not present'); label='Resolved' if a in ('Fail','Partial','Review') and z=='Pass' else 'Regression' if a=='Pass' and z in ('Fail','Partial','Review') else 'New' if a=='Not present' else 'Not rechecked' if z in ('Unknown','Not present') else 'Unchanged' if a==z else 'Changed'; changes.append({'id':k,'before':a,'after':z,'change':label if same_rules else 'Legacy comparison – rebaseline','note':label if not same_rules else 'Compare equivalent evidence before concluding improvement.'})
        extra['Verification']=changes
        summary['comparison_counts']={'total':len(changes),'status_changed':sum(x['before']!=x['after'] for x in changes),'status_identical':sum(x['before']==x['after'] for x in changes),'verification_outcomes':dict(Counter(x['change'] for x in changes)),'informational_only':not same_rules or demo}
        if not same_rules: summary['comparison_counts']['legacy_status_labels']=dict(Counter(x['note'] for x in changes))
        if same_rules and demo: summary['comparison_note']+=' Demonstration comparison only; no real-business improvements or regressions are verified.'
    if demo:
        for sc in scores: sc['note']='Demonstration sample only — not a real-business assessment'
    priority_order={'priority_'+hashlib.sha256(norm(term).encode()).hexdigest()[:10]:rank for rank,term in enumerate(priorities,1)}
    audit_info={'target_market':b.get('city','Not supplied'),'business_model':b.get('model','Not supplied'),'main_activity':b.get('main_business_activity','Not supplied'),'priority_offerings':priorities,'location_page':b.get('location_page_url') or ('No dedicated page (user reported)' if b.get('has_location_page') is False else 'Not supplied'),'gbp_url':b.get('gbp_url') or 'Not supplied','pages_examined':len(pages),'http_responses':len(all_pages),'audit_classification':classification}
    return {'version':VERSION,'ruleset_version':RULESET,'as_of':str(now),'business':b['name'],'website':b.get('website',''),'audit_info':audit_info,'summary':summary,'scores':scores,'findings':findings,'actions':sorted([f for f in findings if f['priority']],key=lambda f:(-f['priority'],priority_order.get(f['id'],999),f['id'])),'details':extra,'enterprise':ENTERPRISE}
