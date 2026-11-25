import sys, pathlib, json, tempfile, os
sys.path.insert(0,str(pathlib.Path(__file__).resolve().parents[1]))
from engine import audit,read_table,rows_as_dicts,profile_import,ENTERPRISE
from crawler import parse_page,public_url
from report import make_report,ROOT
from openpyxl import load_workbook
import pytest

def sample():
    b={'name':'Example Plumbing','website':'https://local-seo-fixture.com/austin','city':'Austin','model':'service-area','address_visible':True,'phone':'5551234567','real_world_name':'Example Plumbing','primary_category':'Plumber','confirmed_services':['Pipe repair','Drain cleaning'],'services':['Pipe repair'],'confirmed_service_areas':['Austin','Round Rock'],'service_areas':['Austin'],'review_count':8}
    p=parse_page(b['website'],'''<html><head><title>Example Plumbing Austin</title><meta name="viewport" content="width=device-width"><script type="application/ld+json">{"@type":"Plumber","name":"Example Plumbing","telephone":"5551234567"}</script></head><body><h1>Pipe repair Austin</h1><a href="tel:5551234567">Call</a><a href="/quote">Request quote</a></body></html>''')
    return b,p

def test_full():
    b,p=sample(); r=audit(b,[p],[{'name':'Example Competitor','primary_category':'Drainage service','review_count':30}],[{'date':'2026-11-01','rating':1,'responded':False,'text':'Pipe repair'}],[{'name':b['name'],'phone':'5550000000','url':'https://example.org/listing'}],[{'query':'plumber austin','page':'https://local-seo-fixture.com/austin','clicks':2},{'query':'plumber austin','page':'https://example.com/','clicks':1}],as_of='2026-11-24'); f={x['id']:x for x in r['findings']}
    assert f['policy_address']['status']=='Fail'; assert f['service_alignment']['status']=='Partial'; assert f['nap_phone']['status']=='Pass'; assert f['area_alignment']['status']=='Partial'; assert f['query_page']['status']=='Review'; assert r['details']['Review metrics'][0]['count_30d']==1; assert 'address' not in json.loads(r['details']['Proposed schema'][0]['json_ld']); assert 0<=r['summary']['maturity_pct']<=100; assert 0<=r['summary']['coverage_pct']<=100
    b['address_visible']=False; b['services']=b['confirmed_services']; r2=audit(b,[p],previous=__import__("engine").baseline_payload(r)); assert any(x['id']=='policy_address' and x['change']=='Resolved' for x in r2['details']['Verification']); paths=make_report(r2); path=ROOT/paths['xlsx'].split('/')[-1]; w=load_workbook(path,read_only=True); assert 'Prioritized Actions' in w.sheetnames and 'Verification' in w.sheetnames; w.close(); path.unlink(); (ROOT/paths['baseline'].split('/')[-1]).unlink()

def test_missing():
    r=audit({'name':'Example'}); assert r['summary']['coverage_pct']<20; assert all(x['status']!='Fail' for x in r['findings'])

def test_import():
    r=read_table(b'Business name,Primary category,Primary phone,Locality\nExample,Plumber,5550001234,Austin\n'); p=profile_import(r['CSV']); assert p['name']=='Example' and p['phone']=='5550001234'; assert rows_as_dicts([['Query','Page'],['a','b']])[0]['query']=='a'
    with pytest.raises(ValueError,match='single-location'): profile_import([['Business name'],['A'],['B']])
    with pytest.raises(ValueError,match='single-location'): audit({'name':'A','location_count':2})

def test_ssrf():
    for u in ['http://127.0.0.1','http://169.254.169.254','file:///etc/passwd','http://[::1]','http://localhost']:
        with pytest.raises(ValueError): public_url(u)

def test_formula_injection():
    r=audit({'name':'=1+1'}); paths=make_report(r); p=ROOT/paths['xlsx'].split('/')[-1]; w=load_workbook(p,read_only=True); assert w['Executive Summary']['B10'].data_type=='s' and w['Executive Summary']['B10'].value=='=1+1'; w.close(); p.unlink(); (ROOT/paths['baseline'].split('/')[-1]).unlink()

def intake():
    return {'name':'Example Plumbing','website':'https://example.com/','city':'Example City','model':'service-area','main_business_activity':'Plumbing','priority_offerings':['Pipe repair'],'has_location_page':False,'gbp_url':'https://www.google.com/search?q=Example+Plumbing+Example+City','social_profiles':{'Facebook':'https://facebook.com/exampleplumbing','X':'https://x.com/exampleplumbing'}}

def test_intake_and_targeted_crawl():
    from onboarding import crawl_targets,validate_intake
    b=intake(); assert crawl_targets(b,['https://example.com/ignored'])==[b['website']]
    b.update(has_location_page=True,location_page_url='https://example.com/city'); assert len(crawl_targets(b))==2
    b['gbp_website']='https://example.com/city?utm_source=google'; assert len(crawl_targets(b))==2
    assert len(crawl_targets(b,['https://example.com/service'], 'extended'))==3
    b['model']='enterprise'
    with pytest.raises(ValueError,match='single-location'): validate_intake(b)

def test_social_and_priorities():
    b=intake(); b['phone']='5551234567'; b['social_observations']={'Facebook':{'phone':'5550000000','name':b['name']}}
    p=parse_page(b['website'],'<html><body>Pipe repair<a href="https://facebook.com/exampleplumbing">Facebook</a></body></html>')
    r=audit(b,[p]); rows=r['details']['Social & Entity Audit']; assert rows[0]['website_link']=='Present'; assert rows[0]['phone']=='Review discrepancy'; assert rows[1]['gbp_link']=='Unverified'; assert r['details']['Commercial priorities'][0]['sampled_website']=='Present'; assert r['details']['Commercial priorities'][0]['gbp_services_products']=='Unverified'; assert 'Location page brief' in r['details']; assert len(json.loads(r['details']['Proposed schema'][0]['json_ld'])['sameAs'])==2
    with pytest.raises(ValueError):
        from onboarding import validate_intake
        validate_intake({**b,'social_profiles':{'Facebook':'https://example.com/not-facebook'}})

def test_no_link_discovery(monkeypatch):
    import crawler
    calls=[]
    def fake_fetch(url,*a,**kw):
        calls.append(url)
        return url,200,{'content-type':'text/html'},b'User-agent: *\nAllow: /' if url.endswith('/robots.txt') else b'<html><a href="/contact">Contact</a></html>'
    monkeypatch.setattr(crawler,'public_url',lambda u:(__import__('urllib.parse',fromlist=['urlsplit']).urlsplit(u),'93.184.216.34'))
    monkeypatch.setattr(crawler,'fetch',fake_fetch)
    r=crawler.crawl('https://example.com/',15); assert r['attempted']==1; assert calls==['https://example.com/robots.txt','https://example.com/']

def test_expiry_and_compact_baseline(monkeypatch,tmp_path):
    import report,time
    monkeypatch.setattr(report,'ROOT',tmp_path)
    r=audit(intake()); links=report.make_report(r); assert links['expires_hours']==1
    p=next(tmp_path.glob('*.json')); baseline=json.loads(p.read_text()); assert all(set(f)=={'id','status'} for f in baseline['findings']); assert 'details' not in baseline
    for p in tmp_path.iterdir(): os.utime(p,(time.time()-3700,time.time()-3700))
    report.purge(); assert not list(tmp_path.iterdir())

def test_shared_admission(monkeypatch):
    import guard
    monkeypatch.setenv('LOCAL_SEO_RESOURCE_CHECK','0'); guard.last.clear()
    with guard.admission():
        with pytest.raises(ValueError,match='capacity'): 
            with guard.admission(): pass
    for _ in range(5):
        with guard.admission(): pass
    with pytest.raises(ValueError,match='rate limit'):
        with guard.admission(): pass
    guard.last.clear()


def test_report_branding_and_terminology(monkeypatch,tmp_path):
    import report
    monkeypatch.setattr(report,'ROOT',tmp_path)
    b=intake(); b['priority_offerings']=['Plumbing','Heating repair','Emergency maintenance']
    r=audit(b,[parse_page(b['website'],'<html><body>Example</body></html>')]); paths=report.make_report(r)
    with open(tmp_path/paths['xlsx'].split('/')[-1],'rb') as f:
        w=load_workbook(f)
        for s in w:
            assert s['A1'].value=='Local SEO Auditor & Optimizer'
            assert s['A4'].value==report.CREDIT
            assert s.freeze_panes=='A10'
            assert 'Enterprise' not in [c.value for c in s[9]]
        summary={a.value:b.value for a,b,*_ in w['Executive Summary'].iter_rows(min_row=10)}
        assert summary['Target market']==b['city']
        assert summary['Evidence coverage (%)']=='Not evaluated' and summary['Audit classification']=='Demonstration'
        assert summary['Demonstration sample coverage (%)']==r['summary']['demonstration_coverage_pct']
        assert any(c.number_format=='0.0"%"' for c in w['Executive Summary']['B'] if isinstance(c.value,(int,float)))
        headers=[c.value for c in w['Maturity'][9]]
        assert 'Evidence coverage (%)' in headers and 'Coverage Pct' not in headers
        assert w['Maturity'].cell(9,headers.index('Evidence coverage (%)')+1).comment
        assert 'How to Read This Report' in w.sheetnames
        w.close()
    ordered=[x['observed'] for x in r['actions'] if x['id'].startswith('priority_')]
    assert all(term in observed for term,observed in zip(b['priority_offerings'],ordered)) and len(ordered)==3
    assert audit(b,previous={'version':'1.0.1','business':b['name'],'findings':[]})['version']=='1.0.8'

def test_every_sheet_instructions_and_steps(monkeypatch,tmp_path):
    import report
    monkeypatch.setattr(report,'ROOT',tmp_path)
    b,p=sample(); b.update(intake()); b['social_observations']={'Facebook':{'phone':'5550000000'}}; b['phone']='5551234567'
    r=audit(b,[p],content_drafts=['Synthetic draft'],previous={'version':'1.0.2','business':b['name'],'findings':[]})
    r['details']['Crawl notes']=[]
    paths=report.make_report(r)
    w=load_workbook(tmp_path/paths['xlsx'].split('/')[-1]);
    for s in w:
        assert s.title in report.GUIDES, s.title
        assert s['A5'].value.startswith('Purpose: ')
        assert s['A6'].value.startswith('How to apply: ')
        assert s['A7'].value.startswith('How to verify: ')
        assert s['A4'].value==report.CREDIT
    for name in ('Prioritized Actions','Audit Findings'):
        s=w[name]; keys=[c.value for c in s[9]]; step=keys.index('Implementation steps')+1; verify=keys.index('Verification after implementation')+1
        for row in range(10,s.max_row+1):
            assert s.cell(row,step).value and s.cell(row,verify).value
            if s.cell(row,keys.index('Assessment status')+1).value=='Unknown': assert s.cell(row,step).value.startswith('Collect missing evidence first')
    w.close()
    assert r['version']=='1.0.8'


def test_evidence_and_schema_accuracy():
    b={'name':'Fixture','website':'https://local-seo-fixture.com/','model':'service-area','phone':'5551234567','primary_category':'Plumber'}
    p=parse_page(b['website'],'<html><body><h1>Fixture</h1></body></html>')
    r=audit(b,[p]); f={x['id']:x for x in r['findings']}
    assert f['gbp_name']['status']==f['gbp_phone']['status']==f['gbp_primary_category']['status']=='Unknown'
    assert f['schema_json']['status']=='NA'; assert f['local_schema']['status']=='Review'
    b['gbp_observations']={'name':'Fixture','primary_category':'Plumber','phone':'5551234567'}
    f={x['id']:x for x in audit(b,[p])['findings']}; assert f['gbp_name']['status']==f['gbp_phone']['status']=='Pass'
    for markup,expected in [('<script type="application/ld+json">{bad}</script>','Fail'),('<script type="application/ld+json">{"@type":"LocalBusiness"}</script>','Pass')]:
        f={x['id']:x for x in audit(b,[parse_page(b['website'],markup)])['findings']}; assert f['schema_json']['status']==expected

def test_static_heading_and_http_errors():
    b={'name':'Fixture','website':'https://local-seo-fixture.com/'}
    for html,expected in [('<h1>Actual heading</h1>','Pass'),('<h1> </h1>','Review'),('<div>Not rendered</div>','Review')]:
        r=audit(b,[parse_page(b['website'],html)]); assert next(f for f in r['findings'] if f['id'].endswith('_h1'))['status']==expected
    f=audit(b,[parse_page(b['website'],'<h1>Error</h1>',404)])['findings']; assert not any(x['id'].endswith('_h1') for x in f); assert any(x['id'].endswith('_status') and x['status']=='Fail' for x in f)

def test_baseline_identity_and_legacy():
    from engine import baseline_payload,validate_baseline
    b=intake(); r=audit(b); p=baseline_payload(r); assert validate_baseline(p)==p; assert p['ruleset_version']=='2.0'; assert p['as_of']; assert p['website_identity']=='example.com'
    assert r['summary']['audit_classification']=='Demonstration' and r['summary']['maturity_pct'] is None
    with pytest.raises(ValueError,match='different website'): audit({**b,'website':'https://example.org/'},previous=p)
    legacy={'business':b['name'],'version':'1.0.4','findings':[{'id':'gbp_name','status':'Pass'}]}; r=audit(b,previous=legacy); assert 'Legacy' in r['summary']['comparison_note']; assert all(x['change']=='Legacy comparison – rebaseline' for x in r['details']['Verification'])
    with pytest.raises(ValueError,match='Duplicate'): validate_baseline({**p,'findings':[p['findings'][0]]*2})

def test_tracker_and_drafts(monkeypatch,tmp_path):
    import report
    monkeypatch.setattr(report,'ROOT',tmp_path)
    b=intake(); r=audit(b,[parse_page(b['website'],'<h1>Example</h1>')]); report.make_report(r)
    w=load_workbook(next(tmp_path.glob('*.xlsx'))); s=w['Prioritized Actions']; hdr=[c.value for c in s[9]]; col=hdr.index('Implementation status')+1
    assert s.cell(10,col).value=='Not started' and len(s.data_validations.dataValidation)==1
    assert all(k in hdr for k in ['Assigned person','Target completion date','Actual completion date','Implementation notes and evidence'])
    d=w['Implementation Dashboard']; assert d['B10'].value==len(r['actions']); assert d['B11'].value.startswith('=COUNTIF('); assert d['B17'].value=='=IF(B10-B16>0,B15/(B10-B16),0)'; assert w['Optimization resources']['C10'].hyperlink.target=='https://business.google.com/'
    assert len(r['details']['Competitor evidence template'])==5 and r['details']['Content drafts'] and r['details']['Location page brief']; assert all(x['evidence_type']=='Suggested keyword – not measured' for x in r['details']['Local keywords']); w.close()

def test_empty_tracker(monkeypatch,tmp_path):
    import report
    monkeypatch.setattr(report,'ROOT',tmp_path)
    report.make_report(audit({'name':'Fixture'})); w=load_workbook(next(tmp_path.glob('*.xlsx'))); assert w['Implementation Dashboard']['B10'].value==0; assert w['Implementation Dashboard']['B11'].value=='=0'; w.close()

def test_attachment_https_downgrade():
    from crawler import fetch
    with pytest.raises(ValueError,match='HTTPS'): fetch('http://example.com/',https_only=True)


def test_http_limits_isolated():
    # Run the actual two middleware classes without requiring the MCP SDK in the test environment.
    import ast, asyncio, time
    from collections import deque
    from starlette.responses import JSONResponse
    source=pathlib.Path(__file__).resolve().parents[1]/'server.py'
    tree=ast.parse(source.read_text()); nodes=[n for n in tree.body if isinstance(n,ast.ClassDef) and n.name in ('BodyLimit','RequestBudget')]
    env={'asyncio':asyncio,'time':time,'deque':deque,'JSONResponse':JSONResponse}
    exec(compile(ast.Module(body=nodes,type_ignores=[]),str(source),'exec'),env)
    async def run():
        scope={'type':'http','method':'POST','headers':[]}; messages=[]
        async def receive(): return {'type':'http.request','body':b'{}','more_body':False}
        async def send(msg): messages.append(msg)
        async def downstream(scope,receive,send):
            assert (await receive())['body']==b'{}'; await JSONResponse({'ok':True})(scope,receive,send)
        body=env['BodyLimit'](downstream); budget=env['RequestBudget'](body)
        await body({**scope,'headers':[(b'content-length',b'5000001')]},receive,send); assert messages[0]['status']==413
        messages.clear(); await budget(scope,receive,send); assert messages[0]['status']==200
        budget.times.extend([time.monotonic()]*119); messages.clear(); await budget(scope,receive,send); assert messages[0]['status']==429
    asyncio.run(run())


def test_review_mentions_normalized_and_missing():
    b={**intake(),'priority_offerings':['Plumbing','Heating repair','Emergency maintenance'],'confirmed_services':['PLUMBING','heating-repair','Drain cleaning','!!!']}
    rows=[{'text':'Excellent plumbing service. Plumbing!','rating':5,'responded':True},{'text':'Slow response to heating repair','rating':2,'responded':False},{'text':'Helpful emergency plumbing team','rating':4,'responded':True}]
    r=audit(b,reviews=rows); m=r['details']['Review metrics'][0]
    assert m['service_mentions']=={'Plumbing':2,'Heating repair':1,'Emergency maintenance':0,'Drain cleaning':0}
    assert m['text_sample_size']==3 and m['average_rating']==3.67 and m['response_rate']==66.7
    assert [x['review_sample'] for x in r['details']['Commercial priorities']]==['Present','Present','Not found in supplied evidence']
    m=audit(b,reviews=[{'rating':4}])['details']['Review metrics'][0]; assert m['service_mentions'] is None and m['service_mentions_note']=='Review text unavailable'
    m=audit(b)['details']['Review metrics'][0]; assert m['service_mentions'] is None and m['service_mentions_note']=='No review sample supplied'
    m=audit({'name':'Fixture'},reviews=[{'text':'plumbing'}])['details']['Review metrics'][0]; assert m['service_mentions'] is None and m['service_mentions_note']=='No service terms supplied for analysis'
    r=audit(b,reviews=[{'text':'nonplumbing heating repairs'}]); assert r['details']['Review metrics'][0]['service_mentions']=={'Plumbing':0,'Heating repair':0,'Emergency maintenance':0,'Drain cleaning':0}


def test_v105_baseline_compatibility_and_comparison_counts():
    from engine import baseline_payload,validate_baseline
    b=intake(); old=baseline_payload(audit(b)); old['version']='1.0.5'; validate_baseline(old)
    r=audit(b,previous=old); c=r['summary']['comparison_counts']; assert c['total']==len(r['details']['Verification']); assert c['status_changed']==0; assert c['informational_only'] is True; assert 'Demonstration comparison only' in r['summary']['comparison_note']
    bad={**old,'ruleset_version':'1.0'}
    with pytest.raises(ValueError,match='identity or ruleset'): validate_baseline(bad)
    legacy={'version':'1.0.4','business':b['name'],'findings':[{'id':'gbp_name','status':'Pass'}]}; r=audit(b,previous=legacy); c=r['summary']['comparison_counts']; assert c['informational_only']; assert c['verification_outcomes']=={'Legacy comparison – rebaseline':len(r['details']['Verification'])}; assert sum(c['legacy_status_labels'].values())==c['total']


def test_scope_and_response_fields_without_mcp():
    import ast
    tree=ast.parse((pathlib.Path(__file__).resolve().parents[1]/'server.py').read_text())
    ns={'ENTERPRISE':ENTERPRISE,'json':json,'enterprise':lambda b:b.get('location_count',1)!=1}
    node=next(n for n in tree.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='SCOPE_RESPONSE' for t in n.targets)); exec(compile(ast.Module(body=[node],type_ignores=[]),'server.py','exec'),ns)
    for name in ['start_local_seo_audit','run_local_seo_audit','audit_with_evidence_file','_run']:
        f=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name==name); f.decorator_list=[]; f.returns=None
        for arg in f.args.args: arg.annotation=None
        exec(compile(ast.Module(body=[f],type_ignores=[]),'server.py','exec'),ns)
        result=json.loads(ns[name]({}, {'location_count':50}) if name=='audit_with_evidence_file' else ns[name]({'location_count':50})); assert result['message']==ENTERPRISE and result['supported'] is False and '@' not in str(result)
    ns.update(_gbp_gate=lambda b:None,validate_intake=lambda b:None,crawl_targets=lambda *args:['https://example.com/'],audit=audit,make_report=lambda r:{},MODULES={},FINDINGS_FOOTER='Support only')
    result=json.loads(ns['_run'](intake(),False,reviews=[{'text':'Plumbing','rating':5,'responded':True}]))
    assert 'review_metrics' in result and result['review_metrics']['sample_size']==1

@pytest.mark.parametrize('url',[
    'https://www.google.com/maps/place/Example+Plumbing/data=!4m2',
    'https://maps.google.com/?cid=123456789',
    'https://www.google.com/search?q=Example+Plumbing+London',
    'https://www.google.co.uk/search?q=Example+Plumbing+London',
    'https://www.google.com.eg/maps/search/?api=1&query=Example+Plumbing',
    'https://maps.app.goo.gl/SyntheticTest123',
    'https://goo.gl/maps/SyntheticTest123',
    'https://g.page/example-plumbing',
    'https://share.google/SyntheticTest123',
])
def test_required_gbp_url_valid(url):
    from onboarding import validate_intake
    b={**intake(),'gbp_url':url}; assert validate_intake(b)==b

@pytest.mark.parametrize('url',[None,'','Not available','None','https://example.com/','https://www.google.com/','https://www.google.com/maps','https://www.google.com/search?q=','https://www.google.com.evil.test/search?q=abc','https://google.com@evil.test/search?q=abc','http://maps.app.goo.gl/abc','https://www.google.com:80/search?q=x','https://maps.app.goo.gl/','https://www.google.com/url?q=https://example.com','https://g.page/example/review'])
def test_required_gbp_url_invalid(url):
    from onboarding import validate_intake
    b={**intake(),'gbp_url':url}
    with pytest.raises(ValueError,match='GBP reference|existing Google Business Profile'): validate_intake(b)

def test_gate_before_audit_or_file_download():
    import ast
    from onboarding import validate_gbp_url,enterprise,validate_intake,crawl_targets
    tree=ast.parse((pathlib.Path(__file__).resolve().parents[1]/'server.py').read_text())
    def forbidden(*args,**kwargs): raise AssertionError('Unexpected audit, crawl, file read or report creation')
    ns=dict(json=json,validate_gbp_url=validate_gbp_url,enterprise=enterprise,validate_intake=validate_intake,crawl_targets=crawl_targets,admission=forbidden,file_bytes=forbidden,crawl=forbidden,make_report=forbidden,SCOPE_RESPONSE={'supported':False,'message':ENTERPRISE})
    for name in ['_gbp_gate','start_local_seo_audit','run_local_seo_audit','audit_with_evidence_file','_run']:
        f=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name==name); f.decorator_list=[]; f.returns=None
        for arg in f.args.args: arg.annotation=None
        exec(compile(ast.Module(body=[f],type_ignores=[]),'server.py','exec'),ns)
    b=intake(); b.pop('gbp_url')
    for name in ['start_local_seo_audit','run_local_seo_audit','audit_with_evidence_file','_run']:
        result=json.loads(ns[name]({},b,kind='baseline') if name=='audit_with_evidence_file' else ns[name](b))
        assert result['ready'] is False and result['required_field']=='gbp_url'
    ready=json.loads(ns['start_local_seo_audit'](intake())); assert ready['ready'] and 'not verified' in ready['gbp_reference_status']

@pytest.mark.parametrize("version", ["1.0.6", "1.0.7"])
def test_recent_baseline_compatibility(version):
    from engine import baseline_payload,validate_baseline
    b=intake(); previous=baseline_payload(audit(b)); previous['version']=version; validate_baseline(previous)
    r=audit(b,previous=previous); assert r['summary']['comparison_counts']['status_changed']==0


@pytest.mark.parametrize('url',[
    'https://share.google/SyntheticProfile123',
    'https://www.google.com/search?sca_esv=123&sxsrf=Test:123&kgmid=/g/11synthetic&q=Example+Plumbing&source=sh/x/loc/uni/m1/1&utm_source=test,sh/x/loc/uni/m1/1',
    'https://maps.app.goo.gl/SyntheticShare123',
    'https://www.google.com/maps/place/Example+Plumbing/@51.4661889,-0.4142689,10z/',
])
def test_ordinary_google_links_unchanged(url):
    from onboarding import validate_gbp_url
    assert validate_gbp_url(url)==url

def test_short_onboarding_partial_input():
    import ast
    from onboarding import validate_gbp_url,enterprise,crawl_targets
    tree=ast.parse((pathlib.Path(__file__).resolve().parents[1]/'server.py').read_text())
    ns=dict(json=json,validate_gbp_url=validate_gbp_url,enterprise=enterprise,crawl_targets=crawl_targets)
    for name in ['_gbp_gate','start_local_seo_audit']:
        f=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name==name); f.decorator_list=[]; f.returns=None
        for arg in f.args.args: arg.annotation=None
        exec(compile(ast.Module(body=[f],type_ignores=[]),'server.py','exec'),ns)
    start=ns['start_local_seo_audit']
    assert json.loads(start({}))['required_field']=='gbp_url'
    r=json.loads(start({'gbp_url':'https://share.google/Synthetic123'})); assert not r['ready'] and 'remaining' in r['response_guidance']
    b=intake(); b.pop('social_profiles'); assert json.loads(start(b))['ready']
