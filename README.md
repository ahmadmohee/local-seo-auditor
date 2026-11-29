# Local SEO Auditor & Optimizer — v1.0.8

Evidence-based, single-location Google Business Profile and website optimization. No paid APIs, Google credentials, Maps scraping or additional AI model server. ChatGPT handles language generation; Python performs deterministic extraction, checks, scoring and reporting. Independent tool, not affiliated with Google.

Developed by Ahmad Mohee. For plugin support and feedback, contact ahmadmohee@gmail.com.

## 🚀 Now available on ChatGPT

[![OpenAI Approved](https://img.shields.io/badge/OpenAI-Approved-10a37f)](https://chatgpt.com/plugins/plugin_asdk_app_6b072d01c8488191b9a480776e37f968)
[![Version](https://img.shields.io/badge/Version-1.0.8-blue)](https://github.com/ahmadmohee/local-seo-auditor)
[![Open in ChatGPT](https://img.shields.io/badge/Launch-ChatGPT-10a37f)](https://chatgpt.com/plugins/plugin_asdk_app_6b072d01c8488191b9a480776e37f968)

Local SEO Auditor & Optimizer has been officially approved by OpenAI and is now available through the ChatGPT plugin directory.

**[Launch Local SEO Auditor & Optimizer](https://chatgpt.com/plugins/plugin_asdk_app_6b072d01c8488191b9a480776e37f968)**

Professional local SEO auditing and actionable optimization recommendations directly inside ChatGPT.

- Free to use, subject to ChatGPT access requirements.
- No paid external API subscriptions.
- No Google account credentials required.
- Comprehensive Excel deliverables.
- Reusable JSON baseline for progress tracking.

[Official website, documentation and support](https://www.dbc21.com/p/local-seo-auditor-optimizer.html)

## Workflow
1. Start by pasting the existing GBP link from Google Search or Google Maps. Accept the Share link (`share.google`, `maps.app.goo.gl`) or the original browser URL (`google.com/search`, `google.com/maps/place`) as copied. Use available public observations to fill business details and ask only for missing required fields; social links and additional evidence are optional. Validate using `start_local_seo_audit`. A link does not verify profile identity or fields. No website-only audits or new-profile setup.
2. Run the existing-profile optimization audit with website evidence, or supply a single-profile Google export and optional dated observations, competitor/review/citation/query-page files. Use `inspect_local_seo_file` to map nonstandard layouts or `audit_with_evidence_file` for direct tabular processing. Missing evidence stays unknown. `run_local_seo_audit` accepts structured facts; use content briefs to draft truthful copy in ChatGPT and rerun with `content_drafts` if desired. No changes are published.
3. Download Excel audit and JSON baseline. On a later audit, import the baseline with `kind=baseline` and pass as `previous` to compare stable check IDs. Check that it is for the same business and use comparable scope.

## Module coverage and boundaries
| Module | First-release behavior |
|---|---|
| GBP audit | Core fields, optional fields, description length; no live GBP retrieval |
| Policy | Name, address visibility, duplicate/virtual-office/review incentive flags, service-area limits; human judgment required |
| NAP | Compare supplied data, linked telephone numbers and JSON-LD; tracking numbers supported; international formatting differences need review |
| Service-area | Confirmed footprint versus GBP and crawled text; no geographic rank tracking |
| Category/services | Owner-confirmed services and competitor category candidates; live taxonomy must be checked manually |
| Location page | HTTP, title, H1, description, canonical, robots, viewport, duplicate titles |
| Local keywords | Query/page relationships, local intent heuristic, competing URLs; not standalone rank tracker |
| Competitors | Supplied benchmark records and review-volume comparisons |
| Reviews | Rating, 30/60/90-day supplied-sample counts, response rate, service mentions; ChatGPT can interpret anonymized review evidence |
| Citations | Supplied listing NAP comparison; no exhaustive directory discovery |
| Schema | JSON-LD extraction and draft generation; not a full rich-results validator |
| Conversion | Telephone links, CTA presence, known landing-page status, UTM |
| Content | Evidence-based briefs and optional ChatGPT-generated drafts in report |
| GEO readiness | Readable entity/service signals, citation review; no live LLM ranking |
| Verification | Compare JSON baselines by stable IDs, including unresolved and not rechecked items |

Enterprise module 14, bulk upload files, franchise scoring and multi-location processing are excluded. Not every sub-check is automated; JavaScript-only sites, exact indexation, field CWV, complete review datasets, actual booking function and unsupported attributes require evidence or human checks. The maturity score is not a Google ranking score. Coverage is separately reported; unknown/manual review does not count as pass or fail. Review date counts reflect the supplied sample only. Service mentions count literal normalized phrase matches in text-bearing reviews across deduplicated priority offerings and confirmed services. V1.0.5 baselines remain comparable under Ruleset 2.0 when website identity and evidence scope match; older baselines are informational only. Review metrics and comparison counts are returned directly by the MCP tool. Unsupported multi-location requests receive a neutral scope limitation only; do not append contact details or referral text.

## Input columns
CSV/XLSX header row (English); use semicolons for lists. Single-profile Google export recognized via common headers (Business name, Primary category, Primary phone, Website, Address line 1, Locality, etc.). Other languages/layouts: map via preview. Optional owner-confirmed fields: `name,website,city,model,real_world_name,primary_category,categories,phone,tracking_phones,address,address_visible,confirmed_services,services,confirmed_service_areas,service_areas,description,hours,special_hours,attributes,photos,posts,booking_url,products,social_links,verification_status,review_count`. Unknown fields should be omitted; explicitly empty means observed absent. Review rows: `date,rating,responded,text` (ISO date). Competitors: `name,primary_category,categories,services,rating,review_count,source,observed_at`. Citations: `name,phone,address,url`. Query-page: `query,page,clicks,impressions,ctr,position`. Standard GSC UI separate Queries/Pages tabs do not establish query-page relationships; supply actual paired observations. Avoid names or personal details in review files.

## Install on Ubuntu 24.04 (alongside existing services)
Do not overwrite an existing Caddy configuration. Install from this directory as a new service:

```bash
sudo useradd --system --home /var/lib/local-seo-auditor --shell /usr/sbin/nologin localseo
sudo install -d -o localseo -g localseo -m 700 /var/lib/local-seo-auditor
sudo mkdir -p /opt/local-seo-auditor
sudo cp -r crawler.py engine.py report.py server.py guard.py onboarding.py requirements.txt /opt/local-seo-auditor/
sudo python3 -m venv /opt/local-seo-auditor/.venv
sudo /opt/local-seo-auditor/.venv/bin/pip install -r /opt/local-seo-auditor/requirements.txt
sudo install -m 600 deploy/env.example /etc/local-seo-auditor.env
sudo cp deploy/local-seo-auditor.service deploy/local-seo-auditor-cleanup.service deploy/local-seo-auditor-cleanup.timer /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable --now local-seo-auditor-cleanup.timer
sudo systemctl start local-seo-auditor
curl -f http://127.0.0.1:8766/health
```

Add `deploy/Caddy.fragment` to the existing HTTPS site block (back up config first), run `sudo caddy validate --config /etc/caddy/Caddyfile`, then `sudo systemctl reload caddy`. Verify `https://gpt.dbc21.com/local-seo/health`. Register `https://gpt.dbc21.com/local-seo/mcp` in ChatGPT developer settings, scan tools, test file upload and report download, then submit for review. No publication has occurred just by installing. If SDK host validation rejects the reverse proxy host, configure the SDK's allowed host settings explicitly; do not disable protection globally. See https://developers.openai.com/plugins/reference for file parameter requirements. Configure additional exact authorized file download hosts only if required by observed host behavior.

## Security and operational release gates
- Shared nonblocking slot for all audit/file tools, six heavy calls per minute globally, 1–3 initial pages (only explicitly supplied URLs), extended 8 / advanced 15 maximum pages, capped response/upload sizes and XLSX expansion, public-IP resolution with pinned outbound connections, host-limited redirects, robots.txt and pacing. Public crawler only; no credentials.
- Downloads are bearer-capability URLs (unguessable tokens), not account-authenticated. Anyone with the link can read it until expiry. No access logs in uvicorn; configure reverse proxy log redaction/disable request URL logging. Do not paste signed URLs publicly.
- Downloads expire after 1 hour; the included cleanup timer removes expired files approximately every minute, plus startup and report creation cleanup. Report output has a 100 MiB application-level cap, not a filesystem quota. The application caps request bodies and files at 5 MB; add edge rate limiting and filesystem quota if needed before public launch. Review privacy notice against actual deployment. No permanent client data or training corpus.
- Test live MCP initialize/tools/list, file-param schema acceptance, redirects, signed download host, TLS, load, and abuse prevention before public directory submission. Local tests do not establish remote server compatibility.

## Reference rules
Google business guidelines: https://support.google.com/business/answer/3038177
Service areas: https://support.google.com/business/answer/9157481
LocalBusiness: https://developers.google.com/search/docs/appearance/structured-data/local-business
Review snippets: https://developers.google.com/search/docs/appearance/structured-data/review-snippet
Ruleset version 2.0; verify policy changes before modifying checks. All examples are synthetic.

## Intake and resource protections
- Intake fields: `main_business_activity`, `priority_offerings` (ordered list of 1–5), `has_location_page` (boolean), `location_page_url` when true, `gbp_url` (required existing profile reference), `gbp_website` (observed GBP landing URL), `social_profiles` (map of platform names to owner-confirmed URLs), `no_social_profiles` (optional boolean). `social_observations` may contain dated, supplied name, address, phone, website, hours and description per platform. No social crawling. URL format is not proof of a working or verified account.
- Initial crawl: homepage and provided location/GBP landing pages only; do not discover additional pages. If no dedicated page, assess homepage and generate a conditional page brief, not an automatic failure. For extended/advanced crawl ask permission and supply exact same-host URLs. Only HTTP HTML, sequential requests, 1 MB response limit, three redirects, five-second socket timeout and approximate 40-second crawl deadline (not a hard wall-clock deadline; DNS and parsing can exceed it).
- Business activity and commercial priorities inform category and content briefs and action order. Commercial priorities and social entity audit worksheets report evidence coverage, not platform-wide absence. Owner-confirmed URLs can be included in draft sameAs markup.
- Systemd: 20% of one logical CPU, 256 MiB memory pressure threshold, 384 MiB maximum, no swap, low CPU/I/O priority. Single worker. Admission checks reserve 1 GiB available RAM, 500 MiB free disk and decline high one-minute load. These safeguards reduce shared-server contention; they do not guarantee performance or detect active work in another service.
- File parser retains only selected worksheet (or bounded previews), limits expanded XLSX to 20 MB and rows/cells; direct reviews max 2,000, competitors 5, citations 200, query records 10,000 subject to cell limits. Files handled in memory; no retained raw upload. No permanent customer database. JSON baseline contains business identity, audit date, version, ruleset, summary, module scores and finding IDs/statuses; no raw review records.
- Release gate: validate port 8766 is free; measure existing service latency and memory before and during a local audit; do not edit or restart existing service. Back up Caddy configuration, validate before reload. If performance degrades, `sudo systemctl stop local-seo-auditor local-seo-auditor-cleanup.timer` and remove only the new Caddy route after validation. Enable the audit service at boot only after acceptance. Confirm MCP/file transport, actual cgroup limits, timer, and load on Oracle before publication.

## Repository and publication
This consolidated source snapshot reconstructs the release from archived packages, including the publication annotation correction. The deployment examples are templates, not a copy of the live server configuration. No live credentials or environment files are included. For public product information and support see https://www.dbc21.com/p/local-seo-auditor-optimizer.html; privacy: https://www.dbc21.com/p/privacy.html; terms: https://www.dbc21.com/p/terms-of-service.html. The final directory metadata is in `submission/`. The `docs/public` pages are the separately hosted publication snapshots; check the operator review notes before republishing.

Run regression checks locally with `python -m pip install -r requirements-dev.txt` and `python -m pytest -q`. CI is configured but does not deploy to production.
