# Release history

## v1.0.8 publication adjustment

Report-generating tools explicitly declare readOnlyHint=False. No audit logic changes.

## v1.0.8

V1.0.8: Link-first conversational onboarding. Existing Google Business Profile required. All four ordinary link formats already accepted in V1.0.7; validation behavior retained. Partial intake returns a structured not-ready response. Collect only missing required details; optional evidence remains optional. Ruleset 2.0 retained; V1.0.6 and V1.0.7 baseline support. No crawler, dependencies, report generator, Caddy, file-host or resource changes. Installer supports verified V1.0.6 or V1.0.7 source.

## v1.0.7

V1.0.7 — Mandatory existing Google Business Profile URL for all public audit workflows.
Requires V1.0.6. Rule set remains 2.0; V1.0.5 and V1.0.6 baselines supported.
GBP reference format validation accepts HTTPS direct Google Maps listings, supported Maps/share short links and Google Search links referencing the specific existing profile. Validation is syntactic only; no link resolution, automatic Maps scraping, profile verification or Google API. Missing or invalid URLs block onboarding, direct audit and evidence-file audit before any network or report activity. Inspect-only evidence preview remains available. Never invent a GBP link or infer observations from its presence.
No website-only or new-profile setup audits. Existing single-location and enterprise restrictions remain. No changes to crawler, report formatting, dependencies, systemd, Caddy, file hosts or Internal Linking Auditor. Updated README and listing; manually update ChatGPT metadata. 48 local tests passed, including gate tests extracted from actual server functions without MCP SDK. Live acceptance testing required.

## v1.0.6

V1.0.6 — Maintenance only; requires deployed V1.0.5. Ruleset stays 2.0.
Review intelligence uses deduplicated normalized priority offerings and confirmed services; count records with a literal phrase match, including zeros; distinguish absent samples, text and terms. Commercial priority review evidence uses the same counts. Return review metrics and verification counts directly. Older V1.0.4 baselines remain legacy; V1.0.5 retains Ruleset 2.0 compatibility. Demonstration comparison counts are informational.
Enterprise scope rejection is neutral and explicitly stops without contact or referrals. The original README contained obsolete promotional wording; updated README and listing are supplied, and installer replaces existing copies only, with backups. ChatGPT metadata must be manually refreshed and old promotional descriptions replaced. Model wording cannot be guaranteed.
No changes to crawler, onboarding, dependencies, Caddy, environment allowlist, systemd units, report expiry or Internal Linking Auditor. Privacy/support remain publication drafts. Tests: 22 passed locally; MCP SDK unavailable locally; tests isolate actual Python response functions without SDK; live MCP retest required.

## v1.0.5

V1.0.5 — Functional quality and bounded HTTP protection update (requires V1.0.4).
Replaces engine.py, report.py, crawler.py, server.py; no changes to Caddy, onboarding.py, systemd units, dependencies or the Internal Linking Auditor.
Ruleset 2.0: GBP observations distinct from onboarding; absent JSON-LD syntax NA; static heading uncertainty Review; HTTP error content excluded; demo scores isolated; legacy baselines rebaseline only. New baseline includes date, website identity without query, summary and module scores. Existing module IDs retained. Added action tracker, formula dashboard, suggested local keywords, competitor evidence template, location/GBP/offering drafts, resources links and clearer evidence text. Approved attribution unchanged.
HTTPS-only file redirects, body timeout, 120 requests per minute shared process budget (existing heavy audit admission limit unchanged). This is not comprehensive DDoS protection. Live native uploads and MCP integration must still be tested on deployed server.
Local tests cover audit engine, generated XLSX structure, baseline compatibility, sample evidence and isolated HTTP middleware. Local MCP SDK not installed; server source compiled but full MCP runtime was not exercised locally. Draft privacy and support pages included; not deployed or legally approved. User must review and publish separately, and enable service/timer startup after live validation.

## v1.0.4

Version 1.0.4 — attribution and submission wording only.
Requires installed 1.0.3 with original 1.0.1 onboarding.py.
Separates the ChatGPT footer from Excel attribution. Removes enterprise solicitation from scope rejection, tool descriptions, MCP instructions and listing. Retains support email and existing single-location restriction.
No scoring, crawl, service, proxy or dependency changes. Existing reports will not be rewritten; fresh reports use the new text. Old baselines remain compatible.
12 local regression tests passed. Exact wording checked against generated synthetic report and server source; live MCP integration testing pending. Other recommended quality improvements are deferred.

## v1.0.3

Local SEO Auditor & Optimizer 1.0.3
Requires deployed version 1.0.2. Replaces engine.py, report.py and server.py only.
Every worksheet includes purpose, application and verification instructions. Prioritized Actions and Audit Findings include check-specific instructions, owner role and verification steps. Unknown/Review require evidence confirmation before edits. Existing scores and stable module/finding identifiers are preserved; 1.0.2 baselines remain compatible. Module 14 is intentionally excluded. No dependencies, crawler, Caddy, storage TTL or service limits changed. Local regression tests: 12 passed; live MCP testing pending.

## v1.0.2

Version 1.0.2
Branding and audit information on every worksheet; no enterprise column; readable labels, header comments and glossary; priority tie-break honors intake order; successful audit footer; backward-compatible v1.0.1 baseline. No dependencies, service, Caddy or resource limit changes. 11 local regression tests passed; live MCP retest required.

## v1.0.1

Initial consolidated production package used as reconstruction base.

## v1.0.0

Initial development release.
