"""Bounded, streaming report output; no extra service dependencies."""
import json, os, time, secrets, math
from pathlib import Path
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name
from engine import baseline_payload, readable

ROOT=Path(os.environ.get('LOCAL_SEO_DATA','./runtime')).resolve(); ROOT.mkdir(mode=0o700,parents=True,exist_ok=True)
BASE=os.environ.get('LOCAL_SEO_PUBLIC_BASE','http://127.0.0.1:8766').rstrip('/')
TTL=3600
CAP=100*1024**2
CREDIT='Developed by Ahmad Mohee | Local SEO Auditor & Optimizer | Support: ahmadmohee@gmail.com'
# Plain-language labels plus definitions used in the workbook and header comments.
TERMS={
 'maturity_pct':('SEO maturity (%)','Weighted achievement on evaluated checks only: pass=100%, partial=50%, fail=0%. Not a Google ranking score.'),
 'coverage_pct':('Evidence coverage (%)','Share of applicable checks evaluated as Pass, Partial or Fail. Overall coverage is weighted by module; module coverage is evaluated checks divided by applicable checks. Unknown and manual review reduce coverage.'),
 'score_pct':('Module maturity (%)','Percentage of available points earned from evaluated checks within this module. Blank means no evaluated checks.'),
 'weight':('Module weight (points)','Relative importance in this audit methodology, not a Google ranking factor.'),
 'checks':('Applicable checks','Number of checks excluding not-applicable checks.'),
 'verified':('Evaluated checks','Checks assigned Pass, Partial or Fail based on available evidence. Not necessarily independently verified with Google.'),
 'policy_flags':('Potential policy flags','Count of policy checks marked Fail or Review. Zero does not establish compliance.'),
 'id':('Finding reference','Stable identifier for this audit check; used in baseline comparisons.'),
 'module':('Audit module','Audit topic or numeric module identifier.'),
 'area':('Audit topic','Name of the audit module.'),
 'status':('Assessment status','Pass = criterion met; Partial = partly met; Fail = criterion not met in evidence; Review = manual judgment needed; Unknown = insufficient evidence; NA = not applicable.'),
 'observed':('Observed evidence','Recorded observation or supplied information, limited to the audited sample.'),
 'action':('Recommended action','Suggested correction or verification step; not an automatic profile change.'),
 'source':('Evidence source','URL or description of the source supporting this observation.'),
 'impact':('Estimated impact (1–5)','Editorial estimate of potential importance; not a measured traffic or ranking gain.'),
 'effort':('Estimated effort (1–5)','Editorial estimate of implementation effort; larger values mean more effort.'),
 'commercial_relevance':('Business priority relevance','Whether the finding refers to a stated priority offering or a general optimization.'),
 'priority':('Implementation priority (0–100)','For findings: heuristic recommendation score, higher first; not a ranking score. In Commercial priorities: the order supplied by the user, 1 is highest.'),
 'primary_category':('Primary business category','Main category reported in supplied profile evidence.'),
 'review_count':('Review count','Reported review total; not live-verified unless evidence supports it.'),
 'sample_size':('Reviews supplied','Number of review records supplied to the audit.'),
 'dated_sample':('Reviews with usable dates','Number of supplied reviews with valid dates no later than the audit date.'),
 'average_rating':('Average sample rating (1–5)','Mean rating of valid supplied reviews, not necessarily the full profile rating.'),
 'response_rate':('Owner response rate (%)','Share of sampled reviews with known response status that have a response.'),
 'count_30d':('Sample reviews in last 30 days','Number of dated records in the supplied sample within 30 days, including the audit date.'),
 'count_60d':('Sample reviews in last 60 days','Number of dated records in the supplied sample within 60 days, including the audit date.'),
 'count_90d':('Sample reviews in last 90 days','Number of dated records in the supplied sample within 90 days, including the audit date.'),
 'text_sample_size':('Reviews with usable text','Number of review records with searchable text.'),
 'service_mentions_note':('Service mentions interpretation','Explains absent evidence, missing service terms or literal phrase-match limitations.'),
 'service_mentions':('Service mentions in sample','Number of text-bearing sampled reviews containing each supplied priority offering or confirmed service phrase; equivalent terms are deduplicated. Zero means no phrase match in this sample.'),
 'unanswered_low_rating_count':('Unanswered 1–2 star reviews','Supplied reviews rated 1 or 2 with a known missing response.'),
 'json_ld':('Proposed structured data (JSON-LD)','Machine-readable business information for a website; review all values before implementation.'),
 'verified_facts':('Facts supplied for drafting','Business information provided for content drafting; confirm accuracy before publication.'),
 'schema_sameAs':('Official profile in website schema','Whether the sampled structured data contains the supplied official profile URL in its sameAs field.'),
 'gbp_link':('Link in Google Business Profile','Whether supplied GBP evidence contains the official social profile URL.'),
 'website_link':('Link on sampled website pages','Whether the audited HTML sample links to the supplied social profile.'),
 'gbp_services_products':('Google profile services/products','Whether the priority offering is mentioned in supplied GBP service/product evidence.'),
 'gbp_description':('Google profile description','Whether the offering is mentioned in the supplied description.'),
 'gbp_posts':('Google profile posts','Whether the offering is mentioned in supplied posts.'),
 'sampled_website':('Visibility on sampled website pages','Whether the offering text appears in the audited HTML sample; not a full-site search.'),
 'review_sample':('Visibility in supplied reviews','Whether the offering appears in the supplied review sample.'),
 'social_sample':('Visibility in supplied social evidence','Whether the offering appears in supplied social observations.'),
 'category_candidate':('Suggested category review','Category candidate requires verification of eligibility and actual activities.'),
 'impressions':('Search impressions','Number of times results appeared in the supplied Search Console records.'),
 'clicks':('Search clicks','Clicks reported in the supplied Search Console records.'),
 'query':('Search query','Supplied query or explicitly labeled suggested keyword; not estimated volume.'),
 'pages':('Associated page URLs','URLs associated with the query in supplied evidence.'),
 'observed_at':('Evidence date','Date of the supplied observation, if available.'),
 'before':('Previous assessment','Status in the uploaded baseline.'),
 'after':('Current assessment','Status in this audit.'),
 'implementation_steps':('Implementation steps','Practical steps to implement a confirmed recommendation; unverified and review findings must be checked first.'),
 'verification_steps':('Verification after implementation','How to check the result after a change; not a guarantee of ranking improvement.'),
 'suggested_owner':('Suggested responsible team','Suggested role to assign; adapt to your organization.'),
 'change':('Verification outcome','Difference between prior and current check status. Unknown current evidence is not proof of a fix.'),
}
ACRONYMS=[('GBP','Google Business Profile'),('NAP','Name, address and phone number'),('GEO','Generative engine optimization / AI search readiness; not measured AI visibility'),('CTA','Call to action, such as Call Us or Request a Quote'),('JSON-LD','JSON for Linked Data, a format for structured website information'),('N/A','Not applicable to this business or criterion')]

# Sheet-specific implementation guides. No network calls or external data needed.
GUIDES={
 'Executive Summary': ('Understand the scope, scores and evidence limitations.','Check business details; start with Prioritized Actions. Collect missing evidence before treating a preliminary score as representative.','Confirm the input details and review the updated maturity and coverage after a re-audit.'),
 'Maturity': ('Compare evaluated checks and evidence coverage across modules; blank maturity means no evaluated checks.','Investigate low-coverage modules first; then address confirmed failures in low-scoring modules. Use Audit Findings to locate each check.','Compare like-for-like scores and coverage after supplying equivalent fresh evidence; a higher score alone is not proof of improved rankings.'),
 'Prioritized Actions': ('Work from top to bottom; priority is an editorial implementation score, not a ranking factor.','Assign each row to the suggested team. Follow Implementation steps only after confirming the observation; follow Review rows as investigation tasks first.','Use the Verification after implementation column; record completion in your own tracker, then rerun the audit with fresh evidence.'),
 'Audit Findings': ('Inspect every check, including passed, unverified and not-applicable items.','Filter Assessment status: Fail/Partial = check and correct; Review = investigate; Unknown = collect evidence; Pass/NA = no change normally needed. Follow row-level steps.','Retain before/after evidence against the finding reference and compare with the next audit.'),
 'Location page brief': ('Plan a useful dedicated location or service-area page only if the homepage does not already meet local intent.','In your CMS, create a unique URL; draft a descriptive title, meta description, H1, actual services and local details, accurate contact info and CTA. Link from relevant navigation/service pages; add verified schema. Avoid cloned city pages.','Check HTTP 200, mobile layout, contact and booking links, intended canonical/indexability; submit the URL in Search Console if appropriate.'),
 'Local keywords': ('Review query-to-page mapping using supplied Search Console query-by-page records, or clearly labeled suggested keywords; no search-volume estimates.','Export query + page + clicks + impressions for the same period. Group by service/local intent, choose the best relevant URL, improve its title/content and link to it. Inspect overlapping pages before consolidating.','Compare query-by-page clicks and impressions over equivalent periods; confirm the intended page receives relevant traffic.'),
 'Competitors': ('Benchmark comparable businesses using dated supplied evidence, not live map rank data.','Collect 3–5 relevant competitors for the same service and market. Compare categories, services, review counts and ratings; verify genuine gaps against your own offerings before editing GBP.','Refresh the same evidence on comparable dates; check completed changes in your profile and avoid copying irrelevant categories.'),
 'Review metrics': ('Understand the supplied review sample; zero sampled reviews does not mean zero actual reviews.','Provide dated reviews with ratings and response status. In GBP Reviews, reply individually to outstanding low ratings; request genuine feedback from customers without incentives or selective gating. Use repeated themes to improve service.','Review response status, sample size and date coverage; compare equivalent periods and confirm responses are published.'),
 'Proposed schema': ('Use the JSON-LD as a draft, not validated production code.','Confirm business subtype, name, URL, public address eligibility, phone, hours and official profiles. Ask your developer to merge the draft into existing JSON-LD on the relevant page, avoiding duplicate entities and private addresses.','Validate syntax in Schema Markup Validator and eligible features in Google Rich Results Test; inspect the deployed URL. Markup does not guarantee rich results.'),
 'Content briefs': ('Turn the briefs into truthful, publishable content using confirmed business facts.','Draft each item using the supplied facts; obtain owner approval. In GBP Edit profile update the description/services; use Add update for eligible posts and Photos for genuine media. Use website CMS for FAQs.','Check published text, live links, accuracy, permissions and relevant Google policies. Do not claim a brief is already a finished draft.'),
 'Content drafts': ('Review AI-assisted drafts before publication; drafts are not verified business claims.','Confirm every service, area, price, claim and CTA with the owner. Edit the relevant GBP field or website CMS only after approval; remove unsupported information.','Inspect the published version and destination links; retain the approved text and date.'),
 'Commercial priorities': ('Assess each owner-prioritized offering across sampled channels in the supplied order.','For each offering, confirm it is actually sold; add eligible GBP services/products, improve the relevant website/service page and CTA, and plan factual posts. Check unverified channels before changing them.','Inspect the updated profile and page; collect relevant evidence for each offering and monitor leads or query performance separately.'),
 'Social & Entity Audit': ('Compare official URLs and business information across supplied social evidence, GBP and website markup.','Open each official profile as owner; confirm contact details and destination URL. Correct genuine discrepancies; add relevant supported GBP social links and website links/sameAs after confirming ownership.','Open the saved public profiles and check website HTML and structured data; do not treat unverified fields as missing.'),
 'Crawl notes': ('Review fetched, skipped or inaccessible URLs and their HTTP status and reasons. An empty sheet means no crawl notes returned, not a full site crawl.','Check the exact supplied URL, robots.txt, HTTP status and browser rendering. Ask the developer to correct unintended blocking; provide screenshots or accessible HTML if crawling is restricted.','Rerun the targeted audit on the corrected URL; confirm the intended HTML was actually evaluated.'),
 'Verification': ('Compare previous and current finding statuses; Not rechecked is not proof of a fix.','Investigate regressions first; inspect unresolved rows in Audit Findings and repeat the relevant implementation steps. Keep the downloaded baseline and upload it with fresh evidence for the next audit.','Confirm Resolved rows using equivalent fresh evidence; record missing evidence separately and retain the updated baseline.'),
 'How to Read This Report': ('Reference definitions of audit terms, scoring and statuses.','Use the definitions when filtering findings and assigning work. Read evidence coverage alongside maturity and use the implementation instructions instead of guessing technical changes.','Check that the responsible team understands each status and verification requirement before marking work complete.'),
}
# Finding-specific procedures. Exact keys first, then page/record prefixes and suffixes.
PROCEDURES={
 'gbp_name':('Business owner','Open the owner dashboard, select Edit profile > Business information; compare the displayed name with signage and official branding. Correct only a confirmed mismatch.','Reopen the public profile and compare the name with verified branding.'),
 'gbp_primary_category':('GBP manager','In Edit profile > Business category, confirm the most specific available primary category for the real main activity; add only relevant secondary categories.','Check the saved categories in the owner dashboard against current eligible choices.'),
 'gbp_phone':('GBP manager','In Edit profile > Contact, enter the verified business phone number; retain a valid tracking number only if appropriate and under business control.','Call the number and compare the saved profile with website contact details.'),
 'gbp_website':('GBP manager','In Edit profile > Contact, set Website to the most relevant approved homepage or location URL. Use tracking parameters only if intentionally configured.','Open the public link, confirm HTTP 200 and correct business/location destination.'),
 'gbp_hours':('GBP manager','In Edit profile > Hours, enter actual customer-facing operating hours; confirm with operations.','Check public profile hours against the approved schedule.'),
 'gbp_special_hours':('GBP manager','In Edit profile > Hours, enter accurate holiday and exceptional hours for upcoming dates.','Reopen special hours in the dashboard and confirm affected dates.'),
 'gbp_description':('GBP manager','In Edit profile > Business description, write a factual summary of actual services and location; keep within the current character limit and omit promotional claims or links.','Read the saved description and confirm all claims with the owner.'),
 'description_length':('GBP manager','Edit the description in Edit profile; shorten to at most 750 characters while retaining verified activity and useful information.','Count characters and check the saved description.'),
 'gbp_services':('GBP manager','Open Edit services where available; add verified offerings in commercial priority order and use accurate names/descriptions.','Reopen service entries and compare against confirmed services.'),
 'gbp_address':('Business owner','Confirm customer-facing eligibility and address in Edit profile > Location; correct a genuine address discrepancy or hide an ineligible public address.','Check the public listing and owner dashboard for correct visibility.'),
 'gbp_attributes':('GBP manager','Open Edit profile > More/attributes and select only supported attributes that genuinely apply.','Reopen the saved profile attributes and verify accuracy.'),
 'gbp_photos':('Marketing','Use Photos to upload current genuine images of eligible premises, staff with consent and actual work.','Inspect the public gallery for accuracy and publication.'),
 'gbp_verification_status':('Business owner','Sign in to the owner dashboard and inspect verification status; follow the available official verification steps if required.','Check dashboard verification status; do not infer from a public listing.'),
 'gbp_booking_url':('GBP manager','If eligible, add the approved appointment or booking URL in profile settings.','Open the link on mobile and verify the booking destination.'),
 'gbp_products':('GBP manager','If the profile supports products, add actual products with accurate descriptions, images and prices where relevant.','Review the saved entries for accuracy and eligibility.'),
 'gbp_social_links':('GBP manager','Under Edit profile > Contact/social profiles where supported, enter confirmed official profile URLs.','Check the saved links and confirm each opens the correct business account.'),
 'gbp_posts':('Marketing','Where available, create an update for a confirmed priority offering with truthful copy, genuine image and relevant CTA link.','Inspect the live post, date and destination link.'),
 'gbp_operational_status_correct':('Business owner','Confirm actual open/temporary closure/permanent closure status and correct the profile only if inaccurate.','Check the public status against operating records.'),
 'gbp_map_pin_correct':('GBP manager','Compare the location pin to the actual eligible customer-facing entrance; correct via location editing if applicable.','Check map position against the verified address and entrance.'),
 'gbp_logo_correct':('Marketing','Replace an outdated logo using the profile media controls with an approved current brand asset.','Inspect the public profile image; display selection may vary.'),
 'gbp_cover_photo_representative':('Marketing','Choose a genuine representative cover image in the profile media controls.','Inspect the public gallery; Google may choose a different display photo.'),
 'gbp_booking_link_correct':('GBP manager','Test the current booking link; replace broken or irrelevant destination with an approved booking page.','Test a booking/enquiry journey without submitting a real order.'),
 'gbp_last_post_date':('Marketing','Review the posting calendar and publish an accurate relevant update if useful; cadence is editorial guidance, not a rank factor.','Confirm the new post date and link.'),
 'gbp_last_photo_date':('Marketing','Upload current genuine photos if the existing sample is outdated; obtain consent where needed.','Check dates and publication in the profile gallery.'),
 'policy_name':('Business owner','Compare GBP name with real-world branding and Google eligibility guidelines; remove unsupported keyword/location modifiers only after confirming mismatch.','Compare public name, signage and approved business records.'),
 'policy_address':('Business owner','Confirm whether customers are served at the address. For service-area-only businesses, hide the address through Edit profile > Location; keep verified operational details privately.','Confirm public address is hidden where required; verify dashboard settings.'),
 'policy_virtual_office':('Business owner','Check staffing, signage and actual eligibility under Google guidelines; do not use an ineligible virtual office. Seek support before altering a disputed profile.','Retain eligibility evidence and confirm compliant settings.'),
 'policy_duplicate_profile':('Business owner','Compare profile IDs, addresses and business ownership; consult GBP support for duplicate resolution. Do not delete or merge a profile blindly.','Confirm the correct profile remains accessible and duplicate status is resolved.'),
 'policy_review_incentives':('Marketing','Stop incentives, review gating and selective positive-review requests; update customer feedback scripts.','Check the updated review request process and policy compliance.'),
 'policy_areas':('GBP manager','Confirm actual served areas; edit service areas to remove unsupported areas and keep within current Google limits.','Reopen saved service areas and compare with operational coverage.'),
 'nap_phone':('SEO / developer','Confirm the official number and approved tracking numbers; update inconsistent CMS contact blocks, tel links, schema or listings only where incorrect.','Compare public profile, sampled pages and schema; test phone routing.'),
 'nap_name':('SEO / developer','Compare verified brand name with visible website and structured data; correct mismatching entity names in CMS/template.','Inspect rendered text and JSON-LD against approved branding.'),
 'nap_address':('SEO / developer','Confirm the actual customer-facing address; update visible contact details and relevant schema/listings, preserving legitimate formatting differences.','Compare deployed contact page, schema and profile address.'),
 'area_alignment':('GBP manager','Confirm served cities/areas with operations; compare against GBP service areas. Add genuine missing areas and remove unsupported ones.','Check the saved list against the confirmed operational footprint.'),
 'area_content':('SEO / content','Review confirmed areas and existing relevant pages; add useful unique service-area information where appropriate, not cloned location text.','Inspect published content and confirm it accurately describes actual coverage.'),
 'service_alignment':('GBP manager','Compare confirmed service inventory with GBP Edit services; add genuine missing eligible offerings and accurate descriptions.','Compare saved GBP services against the approved service list.'),
 'category_gap':('GBP manager','Check competitor category candidates against actual main and secondary activities and current category options in Edit profile. Add only eligible relevant categories.','Review saved categories and evidence of relevance.'),
 'page_evidence':('SEO / developer','Supply the correct accessible homepage or location URL and, if blocked, a screenshot or HTML sample. Do not infer missing elements from failed retrieval.','Confirm a fresh targeted crawl returns the intended page.'),
 'dedicated_location_page':('SEO / content','Review whether the homepage satisfies local intent. If a distinct page is useful, follow Location page brief rather than making duplicate city pages.','Check the page meets user needs and is linked, accessible and indexable if intended.'),
 'duplicate_titles':('SEO / developer','Compare sampled pages and their intent; in CMS set distinctive descriptive titles where pages serve different intents.','Inspect titles on the affected URLs after publishing.'),
 'query_page':('SEO','Export query-by-page data for a consistent period; inspect competing URLs and intent. Improve the best matching page and internal links; consolidate only when justified.','Compare query-page mapping and performance after sufficient time.'),
 'competitor_evidence':('SEO','Provide dated comparable competitor profiles or observations for the same service and area; compare like-for-like attributes.','Verify the evidence date and relevant competitor identity.'),
 'review_response':('GBP manager','Review actual unanswered low-rating reviews and respond individually, professionally and without exposing customer data; request genuine feedback without incentives.','Check review responses and recalculate comparable sample metrics.'),
 'citation_evidence':('SEO','Supply relevant directory listing URLs or an authorized export; compare name, address, phone and website against verified details.','Recheck corrected public listings and record dates.'),
 'local_schema':('Developer','Review Proposed schema, confirm subtype and all facts, then merge accurate LocalBusiness JSON-LD into the relevant page/template.','Validate with Schema Markup Validator and inspect deployed markup.'),
 'schema_json':('Developer','Locate invalid JSON-LD in the page source, fix JSON syntax and test before deploying.','Validate syntax and re-audit the same page.'),
 'schema_reviews':('Developer','Review review markup eligibility; remove misleading or ineligible markup as appropriate. Do not expect self-serving LocalBusiness review stars.','Inspect deployed schema and relevant Google rich-result eligibility.'),
 'click_to_call':('Developer','Confirm a public business number and whether phone contact is appropriate; add a visible Call link using a valid tel: URL on relevant mobile pages.','Open the page on mobile and verify the dialer opens with the approved number.'),
 'utm':('Analytics / GBP manager','Confirm tracking conventions; add agreed utm_source, utm_medium and campaign values to the profile destination URL if useful. Keep canonical URL clean.','Open tracked link and confirm analytics attribution without changing canonical.'),
 'cta':('SEO / developer','Inspect the actual mobile journey; add or improve a relevant Call, Book or Request a Quote CTA and connect to a working destination.','Test the journey on mobile and confirm conversion tracking where configured.'),
 'destination':('GBP manager','Replace a confirmed broken or incorrect GBP website destination with the approved relevant page.','Verify HTTP 200 and correct location/service on the public link.'),
 'geo_entity':('SEO / developer','Align verified business name, contact and location facts in visible copy and structured data; use official entity URLs.','Compare published content and schema with the verified entity record.'),
 'geo_services':('SEO / content','Describe actual services and coverage clearly in relevant readable pages; link to appropriate service detail and avoid unsupported claims.','Inspect sampled pages for accurate, clear descriptions and relevant links.'),
 'geo_citations':('SEO','Inspect relevant independent references for accuracy and legitimacy; correct genuine inconsistencies.','Recheck corrected sources; this is readiness, not a measured AI ranking.'),
 'trust_signals_present':('SEO / content','Add only verified licences, accreditations, guarantees or other relevant trust information to the appropriate page.','Confirm claims and links with the business owner.'),
 'accessible_information_present':('SEO / content','Confirm actual accessibility and visitor information and add it to the relevant page.','Check published details with operations.'),
 'emergency_service_visible':('SEO / content','Confirm genuine emergency availability and display accurate hours, service scope and contact CTA.','Verify published claims and contact journey.'),
 'internal_location_link_present':('SEO / developer','Add a descriptive internal link from a relevant navigation, location finder or service page to the intended location page.','Click the link and check destination and anchor text.'),
}
PAGE_PROCEDURES={
 'status':('Developer','Inspect the exact Evidence source URL and HTTP response; fix unintended errors or redirects; use the intended live landing page.','Confirm final URL returns HTTP 200 and expected content.'),
 'title':('SEO / developer','Open the affected page in the CMS SEO settings; add a unique descriptive title based on actual service and relevant location.','Inspect deployed HTML title and confirm relevance.'),
 'description':('SEO / content','Open the page SEO settings; add a concise truthful meta description with the actual offering and relevant CTA.','Inspect the rendered source meta description after publishing.'),
 'h1':('SEO / developer','Inspect the visible page and rendered DOM first; if no meaningful main heading exists, add a descriptive H1 through the CMS page editor.','Confirm a visible meaningful main heading on the deployed page.'),
 'robots':('Developer','Inspect HTML robots meta and HTTP X-Robots-Tag; remove unintended noindex only if the page should be indexed.','Check source/headers and Search Console URL Inspection where available.'),
 'viewport':('Developer','Inspect responsive template; if absent add the appropriate viewport meta tag (typically width=device-width, initial-scale=1).','Check deployed HTML and test mobile layout.'),
 'canonical':('Developer','Inspect canonical tag and intended indexable URL; correct only an unintended canonical destination.','Check deployed canonical and Search Console selected canonical where available.'),
 'local_title':('SEO / content','Review intent of the exact page; include a natural relevant location in the title only if it serves that market.','Inspect the published title and compare with page content.'),
 'local_services':('SEO / content','Review actual confirmed services relevant to this page; describe missing relevant offerings naturally and link to existing service pages.','Inspect rendered content and link destinations.'),
}
def procedure(f):
    fid=f.get('id',''); status=f.get('status'); entry=PROCEDURES.get(fid)
    if not entry and fid.startswith('priority_'):
        entry=('SEO / GBP manager','Confirm the priority offering in Commercial priorities; check GBP services/products and the relevant website page. Add eligible accurate service details, improve relevant page copy and CTA, and link to the approved service page.','Verify the offering on the updated channels; recheck against fresh profile/page evidence.')
    if not entry and fid.startswith('comp_'):
        entry=('SEO / marketing','Compare the dated competitor and business review evidence; improve genuine customer feedback acquisition and service experience, without incentives or gating.','Compare equivalent review samples and response practices.')
    if not entry and fid.startswith('citation_'):
        entry=('SEO','Open the listing at Evidence source; compare verified name, address and phone, then request or make corrections via the listing owner controls.','Check the public listing after the change and retain dated evidence.')
    if not entry and fid.startswith('social_'):
        entry=('Marketing / SEO','Use Social & Entity Audit to identify the official profile and verified discrepancy; correct the relevant account field or website/GBP link.','Confirm public account, destination URL and applicable schema links.')
    if not entry and f.get('module')==6:
        entry=next((v for k,v in sorted(PAGE_PROCEDURES.items(),key=lambda x:-len(x[0])) if fid.endswith('_'+k)),None)
    if not entry:
        entry=('SEO / business owner','Review the observed evidence and apply the Recommended action only after confirming it is relevant and accurate.','Collect dated evidence for the affected check and repeat the assessment.')
    owner,steps,verify=entry
    if status=='NA': return ('Not applicable','No change required for this criterion.','Reassess only if business circumstances change.')
    if status=='Pass': return (owner,'No optimization required on the supplied evidence. Maintain the current setup.','Recheck with fresh evidence during the next audit.')
    if status=='Unknown': steps='Collect missing evidence first; do not change an unverified field. If a problem is confirmed: '+steps
    elif status=='Review': steps='Verify the observation and applicability first. If confirmed: '+steps
    else: steps='Confirm the finding on the affected page/profile before editing. '+steps
    return owner,steps,verify

GUIDES.update({
 'Implementation Dashboard':('Track the prioritized action list, not all findings.','Update the status, assigned person, dates and evidence on Prioritized Actions. This dashboard updates in Excel. Demonstration tasks are practice only.','Mark Verified only after collecting fresh evidence; Not applicable tasks are excluded from the completion denominator.'),
 'Competitor evidence template':('Collect comparable dated evidence for up to five relevant competitors.','Fill in the blank rows using genuine observations. Export the filled table with its column headings as CSV or provide the records in ChatGPT.','Check source, date and scope; do not invent metrics or infer rankings.'),
 'Optimization resources':('Open free official management and validation resources; some require an account.','Use the relevant tool for confirmed findings only. No data is sent automatically.','Retain dated results and inspect the published change.'),
})
TERMS.update({
 'implementation_status':('Implementation status','Editable workflow status; Verified requires post-change evidence.'),
 'assigned_person':('Assigned person','Enter the responsible person or team.'),
 'target_date':('Target completion date','Enter a date in Excel.'),
 'actual_date':('Actual completion date','Enter a date in Excel after implementation.'),
 'implementation_notes':('Implementation notes and evidence','Enter evidence or verification notes; avoid unnecessary personal data.'),
 'evidence_type':('Evidence type','Distinguishes suggested targets from measured query records.'),
 'resource_url':('Official resource URL','Clickable link to a free official external tool.'),
 'offering_action':('Offering-specific optimization','Review actual service information and relevant landing pages first.'),
})
RESOURCES=[('Google Business Profile','Manage eligible business information','https://business.google.com/'),('GBP guidelines','Review policy and eligibility','https://support.google.com/business/answer/3038177'),('Schema Markup Validator','Validate structured data syntax','https://validator.schema.org/'),('Rich Results Test','Check eligible Google rich results','https://search.google.com/test/rich-results'),('PageSpeed Insights','Assess page performance','https://pagespeed.web.dev/'),('Google Search Console','Inspect URLs and supplied search performance','https://search.google.com/search-console/'),('Bing Webmaster Tools','Review Bing search visibility','https://www.bing.com/webmasters/'),('Apple Business Connect','Manage eligible Apple business listings','https://businessconnect.apple.com/')]
STATUSES=['Not started','In progress','Awaiting evidence','Implemented','Verified','Not applicable']

def purge():
    now=time.time()
    for p in ROOT.iterdir():
        if p.is_file() and p.suffix in ('.xlsx','.json') and now-p.stat().st_mtime>TTL: p.unlink(missing_ok=True)

def text(v):
    if isinstance(v,(dict,list)): v=json.dumps(v,ensure_ascii=False)
    return str(v)[:32000] if v is not None else ''

def make_report(result):
    purge()
    if sum(p.stat().st_size for p in ROOT.iterdir() if p.is_file())>CAP-10*1024**2: raise ValueError('Report storage capacity reached; retry after expiry')
    token=secrets.token_urlsafe(32); path=ROOT/(token+'.xlsx'); baseline=ROOT/(token+'.json')
    wb=xlsxwriter.Workbook(str(path),{'strings_to_formulas':False,'strings_to_urls':False,'constant_memory':True})
    title=wb.add_format({'bold':True,'font_size':16,'font_color':'white','bg_color':'#17365D','valign':'vcenter'})
    meta=wb.add_format({'font_color':'#17365D','bg_color':'#EAF1F7','text_wrap':True,'valign':'vcenter'})
    credit=wb.add_format({'font_color':'#334155','italic':True,'text_wrap':True,'valign':'vcenter','bottom':1,'bottom_color':'#BCCCDC'})
    guide=wb.add_format({'font_color':'#17365D','bg_color':'#F1F5F9','text_wrap':True,'valign':'vcenter'})
    hdr=wb.add_format({'bold':True,'font_color':'white','bg_color':'#17365D','text_wrap':True,'valign':'vcenter'})
    body=wb.add_format({'text_wrap':True,'valign':'top'}); num=wb.add_format({'num_format':'0.0','valign':'top'}); pct=wb.add_format({'num_format':'0.0"%"','valign':'top'})
    info=result.get('audit_info',{})
    definitions={}
    action_meta={}
    editable=wb.add_format({'bg_color':'#E8F2FC','font_color':'#17365D','text_wrap':True,'valign':'top','border':1,'border_color':'#D6E2EE'})
    date_fmt=wb.add_format({'bg_color':'#E8F2FC','num_format':'yyyy-mm-dd','valign':'top','border':1,'border_color':'#D6E2EE'})
    url_fmt=wb.add_format({'font_color':'#0563C1','underline':1,'text_wrap':True,'valign':'top'})
    formula_pct=wb.add_format({'num_format':'0.0%','bold':True,'font_color':'#17365D','valign':'top'})
    def heading(k,name):
        if k=='priority' and name=='Commercial priorities': return 'Business priority order (1 = highest)','Order in which the user wants to promote offerings.'
        return TERMS.get(k,(k.replace('_',' ').title(),None))
    def sheet(name,rows,columns=None,widths=None):
        s=wb.add_worksheet(name[:31]); rows=list(rows)
        if name in ('Prioritized Actions','Audit Findings'):
            rows=[{**r,**dict(zip(('suggested_owner','implementation_steps','verification_steps'),procedure(r)))} for r in rows]
        keys=columns or list(dict.fromkeys(k for r in rows for k in r)) or ['note']; keys=[k for k in keys if k!='enterprise']
        if name in ('Prioritized Actions','Audit Findings'):
            new_keys=('suggested_owner','implementation_steps','verification_steps')
            keys=[k for k in keys if k not in new_keys]
            insert_at=keys.index('action')+1 if 'action' in keys else len(keys)
            keys[insert_at:insert_at]=new_keys
        if name=='Prioritized Actions':
            if not rows: keys=['id','area','status','observed','action','suggested_owner','implementation_steps','verification_steps','priority']
            keys+=['implementation_status','assigned_person','target_date','actual_date','implementation_notes']
            rows=[{**r,'implementation_status':'Not started'} for r in rows]
        widths=widths or [58 if k=='implementation_steps' else 48 if k in ('action','observed','source','json_ld','instruction','draft','note','explanation','definition','verified_facts','verification_steps') else 24 for k in keys]
        # At least three columns for a readable banner on narrow sheets.
        end=max(2,len(keys)-1)
        for j,w in enumerate(widths): s.set_column(j,j,w)
        for j in range(len(keys),end+1): s.set_column(j,j,24)
        span=sum(widths)+24*max(0,end+1-len(keys))
        def banner(row,value,fmt,min_h):
            s.merge_range(row,0,row,end,text(value),fmt); s.set_row(row,min(180,max(min_h,16*math.ceil(len(text(value))/max(35,span*.8)))))
        banner(0,'Local SEO Auditor & Optimizer',title,29)
        banner(1,f"{name} | {result['summary']['audit_classification']} audit | Business: {result['business']} | Audit date: {result['as_of']} | Version: {result['version']}",meta,30)
        banner(2,f"Website: {result['website'] or 'Not supplied'} | Target market: {info.get('target_market','Not supplied')} | Business model: {info.get('business_model','Not supplied')}",meta,30)
        banner(3,CREDIT,credit,32)
        purpose,apply,verify=GUIDES.get(name,('Review the evidence in this worksheet.','Confirm the observations; follow the matching finding and action plan before making changes.','Retain fresh evidence and repeat the relevant check.'))
        if name=='Prioritized Actions':
            apply+=' Use the blue editable tracking columns; choose a status and record assignee, dates and evidence.'
            verify='Use Implementation Dashboard to monitor progress. Mark Verified only after checking the actual result.'
        if name=='Local keywords':
            purpose='Use measured query/page records when supplied; otherwise review explicitly labeled suggested keywords, not measured demand.'
        if result['summary']['audit_classification']=='Demonstration':
            purpose='DEMONSTRATION ONLY — do not implement against the placeholder. '+purpose
        # Keep guidance readable in the first few columns rather than a very wide merged row.
        guide_end=min(end,3); guide_span=sum(widths[:guide_end+1])+24*max(0,guide_end+1-len(widths))
        for row,label,value in ((4,'Purpose: ',purpose),(5,'How to apply: ',apply),(6,'How to verify: ',verify)):
            s.merge_range(row,0,row,guide_end,label+value,guide)
            s.set_row(row,min(120,max(30,17*math.ceil(len(label+value)/max(35,guide_span*.78))+6)))
        s.set_row(7,7); header_row=8
        s.set_row(header_row,38); s.freeze_panes(header_row+1,0); s.repeat_rows(0,header_row); s.hide_gridlines(2)
        for j,k in enumerate(keys):
            label,definition=heading(k,name); s.write_string(header_row,j,label,hdr)
            if definition:
                s.write_comment(header_row,j,definition,{'author':'Local SEO Auditor & Optimizer','width':300,'height':135}); definitions[label]=definition
        for i,r in enumerate(rows,header_row+1):
            lines=1
            for j,k in enumerate(keys):
                v=r.get(k)
                if name=='Prioritized Actions' and k in ('implementation_status','assigned_person','target_date','actual_date','implementation_notes'):
                    s.write(i,j,v or '',date_fmt if k in ('target_date','actual_date') else editable); continue
                if name=='Optimization resources' and k=='resource_url':
                    s.write_url(i,j,v,url_fmt,v); continue
                if v is None and k=='service_mentions':
                    s.write_string(i,j,r.get('service_mentions_note','Information unavailable'),body); continue
                if v is None:
                    if name not in ('Competitor evidence template',): s.write_string(i,j,'Not evaluated' if k in ('score_pct','maturity_pct','coverage_pct','response_rate','average_rating') or name=='Executive Summary' else 'Information unavailable',body)
                    continue
                if isinstance(v,(list,dict)): v=readable(v)
                if isinstance(v,bool): v=readable(v)
                if isinstance(v,str):
                    v=v[:32000]; s.write_string(i,j,v,body)
                    lines=max(lines,sum(max(1,math.ceil(len(part)/max(8,widths[j]*.9))) for part in v.splitlines() or ['']))
                elif isinstance(v,(int,float)) and not isinstance(v,bool): s.write_number(i,j,v,pct if k in ('coverage_pct','score_pct','maturity_pct','response_rate') or (name=='Executive Summary' and r.get('metric') in ('SEO maturity (%)','Evidence coverage (%)','Demonstration sample maturity (%)','Demonstration sample coverage (%)')) else num if isinstance(v,float) else body)
                else: s.write(i,j,v,body)
            s.set_row(i,min(240,max(25,15*lines+6)))
        if name=='Prioritized Actions':
            col=keys.index('implementation_status'); action_meta.update(n=len(rows),col=xl_col_to_name(col))
            if rows:
                s.data_validation(header_row+1,col,header_row+len(rows),col,{'validate':'list','source':STATUSES,'error_type':'stop','error_message':'Select a workflow status from the list.'})
        if rows: s.autofilter(header_row,0,header_row+len(rows),len(keys)-1)
        else: s.write_string(header_row+1,0,'No records supplied or returned for this section. Follow the guide above to collect evidence.',body); s.set_row(header_row+1,70)
    def dashboard():
        s=wb.add_worksheet('Implementation Dashboard'); s.set_column('A:A',38); s.set_column('B:B',20); s.set_column('C:C',65)
        for row,value,fmt in [(0,'Local SEO Auditor & Optimizer',title),(1,f"Implementation Dashboard | {result['business']} | {result['as_of']} | V{result['version']}",meta),(2,f"Website: {result['website']} | {result['summary']['audit_classification']} audit",meta),(3,CREDIT,credit)]:
            s.merge_range(row,0,row,2,value,fmt); s.set_row(row,30)
        for row,label,value in zip(range(4,7),('Purpose: ','How to apply: ','How to verify: '),GUIDES['Implementation Dashboard']):
            s.merge_range(row,0,row,2,label+value,guide); s.set_row(row,38)
        s.write_row(8,0,['Metric','Count / rate','Meaning'],hdr); s.freeze_panes(9,0); s.hide_gridlines(2)
        n=action_meta['n']; col=action_meta['col']; rng=f"'Prioritized Actions'!${col}$10:${col}${9+n}" if n else None
        s.write_row(9,0,['Total prioritized actions',n,'All rows in Prioritized Actions.'],body)
        for row,status in enumerate(STATUSES,10):
            s.write_string(row,0,status,body)
            s.write_formula(row,1,f'=COUNTIF({rng},"{status}")' if rng else '=0',body,n if status=='Not started' else 0)
            s.write_string(row,2,'Workflow status from the action sheet.',body)
        s.write_string(16,0,'Verified completion rate',body); s.write_formula(16,1,'=IF(B10-B16>0,B15/(B10-B16),0)',formula_pct,0); s.write_string(16,2,'Verified / (total minus Not applicable).',body)
        s.write_string(17,0,'Implemented or verified rate',body); s.write_formula(17,1,'=IF(B10-B16>0,(B14+B15)/(B10-B16),0)',formula_pct,0); s.write_string(17,2,'Implemented plus Verified / applicable tasks.',body)
        s.conditional_format('B17:B18',{'type':'data_bar','bar_color':'#3478A5','min_type':'num','min_value':0,'max_type':'num','max_value':1})
        for row in range(9,18): s.set_row(row,24)
    try:
        summary=result['summary']; overview=[{'metric':label,'value':value,'explanation':meaning} for label,value,meaning in [
            ('Business name',result['business'],'Business identified by the user.'),('Business website',result['website'],'Website supplied for the audit.'),('Audit date',result['as_of'],'Date used for the assessment.'),('Target market',info.get('target_market'),'Location or market supplied by the user.'),('Business model',info.get('business_model'),'Storefront, service-area or hybrid.'),('Main business activity',info.get('main_activity'),'Used to inform category and service recommendations.'),('Priority offerings',', '.join(info.get('priority_offerings',[])),'Listed in the user’s commercial priority order.'),('Dedicated location or service-area page',info.get('location_page'),'User-supplied page or reported absence.'),('Google Business Profile URL',info.get('gbp_url'),'Supplied URL, not proof of live profile verification.'),('Website pages examined',info.get('pages_examined'),'Number of HTTP 200 HTML pages assessed.'),
            *[(TERMS[k][0],summary.get(k),TERMS[k][1]) for k in ('maturity_pct','coverage_pct','policy_flags')],('Interpretation',summary.get('note'),'Read maturity alongside coverage; unverified is not a failure.'),('Audit classification',summary['audit_classification'],'Coverage-based heuristic; demonstration audits are not business assessments.'),('Ruleset version',result['ruleset_version'],'Use equivalent rules and evidence when comparing.'),*([('Demonstration sample maturity (%)',summary['demonstration_maturity_pct'],'Illustrative only.'),('Demonstration sample coverage (%)',summary['demonstration_coverage_pct'],'Illustrative only.')] if summary['audit_classification']=='Demonstration' else []),*([('Baseline comparison',summary['comparison_note'],'Legacy status differences do not prove changes.')] if 'comparison_note' in summary else [])]]
        sheet('Executive Summary',overview,['metric','value','explanation'],[38,52,65]); sheet('Maturity',result['scores']); sheet('Prioritized Actions',result['actions']); dashboard(); sheet('Audit Findings',result['findings'])
        for k,v in result['details'].items(): sheet(k,v)
        sheet('Optimization resources',[{'resource':a,'purpose':b,'resource_url':c} for a,b,c in RESOURCES],['resource','purpose','resource_url'],[32,55,65])
        gloss={**{TERMS[k][0]:TERMS[k][1] for k in ('maturity_pct','coverage_pct','policy_flags')},**definitions,**dict(ACRONYMS)}
        sheet('How to Read This Report',[{'term':k,'definition':v} for k,v in gloss.items()],['term','definition'],[42,78])
        wb.close()
        baseline.write_text(json.dumps(baseline_payload(result),ensure_ascii=False),encoding='utf-8')
        if sum(p.stat().st_size for p in ROOT.iterdir() if p.is_file())>CAP: raise ValueError('Report storage capacity reached')
    except Exception:
        path.unlink(missing_ok=True); baseline.unlink(missing_ok=True); raise
    return {'xlsx':f'{BASE}/downloads/{token}.xlsx','baseline':f'{BASE}/downloads/{token}.json','expires_hours':1}
