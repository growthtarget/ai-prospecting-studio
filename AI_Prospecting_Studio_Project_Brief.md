# AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
## Project Brief & System Overview

**Project:** AI Prospecting Studio + Persona Mapper  
**Version:** 2.0 (Multi-Client Production, B2B Enrichment & Closed-Loop Email Deliverability)  
**Repository:** [https://github.com/growthtarget/ai-prospecting-studio](https://github.com/growthtarget/ai-prospecting-studio)  
**Platform:** Google Sheets + Google Apps Script (`V8`) + Standalone `ClientGmailRelay.gs` (`v2.4`)  
**Reference Guides:**
* **`Master_File_Architecture_Map.md`** — Full module-by-module code map, all 15 Google Sheet tab/column schemas, Script Property keys, unit pricing, timeouts, and technical data-flow diagram.
* **`ClientWorkspaceGmailRelay.md`** — Setup and upgrade instructions for connecting an external client's own Google Workspace mailbox (`v2.4`).

---

## 1. What the Tool Does

**AI Prospecting Studio + Persona Mapper (v2.0)** is an autonomous, multi-client B2B outbound prospecting, persona research, email verification, outreach dispatch, and deliverability tracking workspace built directly inside Google Sheets.

From a single sidebar Control Panel and spreadsheet menu, an agency team can manage multiple isolated client workspaces (`Growth Target` plus any number of external clients), discover qualified target accounts, review and approve companies, map real decision-makers with verified work emails, stage or send compliant outreach from the client's own mailbox or sequencer, and track deliveries, bounces, replies, and opt-outs automatically.

---

## 2. Core Design Principles

1. **Truth-First Grounding (Anti-Hallucination & Zero Boilerplate):** Companies, decision-makers, and LinkedIn profiles must be backed by live B2B records, Search API results, or grounded AI citations. Enabled research fields extract strictly company-specific facts (`'Not found'` when evidence is absent, `'N/A'` when a dimension is disabled)—never copying campaign targeting criteria or generic boilerplate into company records or outreach copy.
2. **Two-Stage Human-in-the-Loop Control:** Automation pauses intentionally at two review checkpoints: operators accept qualified companies before Persona Mapping runs, and operators approve verified contacts in the queue before drafts or live emails are dispatched.
3. **Non-Overlapping Capability Handoffs:** Search APIs, B2B databases, email verifiers, and AI models coordinate rather than duplicate work. When upstream Search APIs or B2B lookups already return live candidates/context, redundant AI web-search grounding is switched off automatically; when external search is absent or exhausted, AI grounding steps in automatically.
4. **Cheapest-First Waterfall & Zero Double-Verification:** Contact discovery prioritizes `$0.00` workbook domain-pattern memory and existing B2B verification flags before paying for separate SMTP verification or higher-cost enrichment providers.
5. **Fail-Closed Multi-Client Isolation:** Agency (`Growth Target`) and external clients are strictly isolated across API credentials, spend caps, suppression scopes, mailbox dispatch, and native sheet filters—with zero cross-client fallback.
6. **Graceful Degradation & Bounded Execution:** Exhausted or unconfigured Search, B2B DB, or Email Verifier tools circuit-break cleanly mid-run, alert the operator, and continue via fallback without crashing the campaign. Runs use batch limits, runtime cutoffs, and short atomic locks so work pauses cleanly inside Google Apps Script limits.

---

## 3. How the Tool Functions with API Providers

The system separates intelligence, enrichment, verification, and outreach across **five pluggable provider layers** configured per campaign in the Control Panel:

| Provider Layer | Supported Options | How the System Uses It |
| :--- | :--- | :--- |
| **1. Primary AI** *(Required)* | **Google Gemini** (`Gemini 4` & `3.x` cascade), **OpenAI** (`gpt-4o`, `4.1`, `o`-series) | Evaluates and scores companies/personas, synthesizes triggers, drafts peer-to-peer outreach, and supplies Search Grounding / Web Search when no external Search API returned candidates. |
| **2. Search API** *(Optional)* | **Serper.dev**, **SearchAPI.io**, **SerpApi**, **Custom HTTPS**, or **None (AI Grounding Only)** | Runs compact Google queries for company trigger evidence, LinkedIn profiles, leadership pages, and published `@domain` email clues—turning off redundant AI web search on hit. |
| **3. B2B Database** *(Optional)* | **Apollo.io**, **Hunter.io**, **People Data Labs**, **Auto Waterfall (`Apollo -> Hunter -> PDL`)**, **Custom HTTPS**, or **None** | Sources real ICP companies (`Apollo` / `Hunter` `$0.00` search before `PDL`) and enriches decision-maker emails (trusting `Apollo verified` / `Hunter valid` without re-verifying). |
| **4. Email Verifier** *(Optional)* | **ZeroBounce**, **MillionVerifier**, **NeverBounce**, **Custom HTTPS**, or **None** | Verifies pattern-matched or unverified emails once before outreach. Verified `invalid` addresses are auto-rejected and suppressed; without a verifier, unconfirmed guesses hold safely as `unverified`. |
| **5. Email Dispatch & Tracking** | **Workspace Gmail** (`Drafts Only` / `Direct Send` — local or `ClientGmailRelay.gs v2.4`), **Microsoft 365** (`Drafts Only` / `Direct Send`), **Smartlead**, **Instantly**, **Custom Webhook** | Creates drafts or sends approved emails from the client's own mailbox/sequencer with CASL opt-out footers, then polls for manual draft sends, deliveries, bounces, and replies. |

### Capability Adaptation Across Client Tool Stacks
Every client can bring their own mix of tools—the workflow adapts automatically across all 8 combinations:

| Client Tool Stack | Candidate Discovery | Email Lookup & Verification | Built-In Safeguard |
| :--- | :--- | :--- | :--- |
| **1. Search + B2B + Verifier** | Search API + Apollo `0`-credit signal | Pattern Memory + Verifier on repeat contacts; B2B DB when needed (skips Verifier if B2B-verified) | Verified `invalid` auto-rejected & suppressed |
| **2. Search + Verifier** *(e.g., Growth Target)* | Search API (AI grounding off on hit; AI fallback on empty) | Published / Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **3. Search + B2B** *(No Verifier)* | Search API + AI (grounding off on hit) | B2B DB (trusts `Apollo verified` / `Hunter valid`) | Non-verified held as `unverified` / `Needs Review` |
| **4. B2B + Verifier** *(No Search)* | Apollo `0`-cr / Hunter Domain Search / AI Grounding | B2B DB (skips Verifier if verified; verifies guessed/PDL once) | Pattern fallback checked via Verifier |
| **5. Search Only** | Search API | Published email or Pattern Match | Held safely as `unverified` / `Needs Review` |
| **6. B2B Only** | Apollo `0`-cr / Hunter Domain Search / AI Grounding | B2B DB (`Apollo verified` / `Hunter valid` ready; PDL/guessed held) | Unverified guesses never auto-approved |
| **7. Verifier Only** | AI Search Grounding + Evidence | Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **8. AI Only** *(Minimal / Sandbox)* | AI Search Grounding + Evidence | Pattern Memory / Pattern Match | Held safely as `unverified` / `Needs Review` |

### Built-In Cost & Reliability Guardrails
* **`$0.00` Connection & Budget Dry-Run Audit:** Before running a campaign, the Control Panel tests Budget, AI, Search API, B2B DB, Email Verifier, and Sender readiness read-only without spending AI or enrichment credits.
* **Daily Spend Cap & Pre-Flight Holds:** Every client has a daily USD cap (`DAILY_SPEND_CAP_USD`), tracked via an O(1) daily spend ledger with atomic pre-flight budget reservations placed before paid requests.
* **Out-of-Credits Auto-Bypass:** If a Search API, B2B DB, or Email Verifier hits `0` credits or HTTP `402`/quota exhaustion mid-run, the pipeline bypasses that tool for the rest of the run, logs a warning, emails a cooldown-protected alert, shows an amber banner in the Control Panel, and continues cleanly via fallback.
* **Intentional Hard Stops & Provider-Wide Pauses:** A run halts immediately if (a) campaign/client ownership cannot be verified, (b) the client's Primary AI key is missing or unauthorized (`401` / invalid key), or (c) the client's daily spend cap is reached. In Agent 2, clear provider-wide permission (`403`), rate-limit (`429`), or quota errors also stop the remaining batch cleanly while leaving affected and unattempted companies retryable.

*(See `Master_File_Architecture_Map.md` for exact unit pricing, timeout ceilings, and reservation mechanics.)*

---

## 4. End-to-End Pipeline Workflow

### Step 1 — Agent 1: Target Company Discovery
* **What it does:** Sources and scores ICP accounts matching target geography, industry, employee size, lookback window, keywords, and either ESG/Compliance toggles (`INCLUDE_*`) or manual Business Needs & Presets.
* **How it works:**
  1. Verifies client ownership, daily budget headroom, Primary AI key, domain suppressions, and `$0.00` Search/B2B credit health. *(Agent 1 never performs email verification.)*
  2. Queries any configured B2B DB first, then runs compact Search API trigger queries, then invokes the Primary AI once per batch (batching safely up to `25` net-new companies per run without capping total campaign `Discovery Limit`).
  3. Validates finite `0–100` scores, target headcount ranges, placeholder exclusions, and grounded evidence—logging citations to `Research Evidence`.
  4. Keeps evidence/B2B verification strictly separate from score qualification: B2B-matched or search-grounded companies remain `Verified` in `Verification Status` even if disqualified by score (`Status = "Disqualified"` / `Human Review Status = "Rejected"`), while qualified accounts write `Status = "Qualified"` in `Company Database` and default `Human Review Status` to `Pending` in `Company Intelligence`.

### Step 2 — Human Company-Review Gate
* **What it does:** Ensures an operator reviews Agent 1's discovered companies before Persona Mapping spends AI, Search, B2B, or Verifier credits on them.
* **How it works:** Operators inspect newly discovered accounts in `Company Intelligence` or `Company Database` and set `Human Review Status = "Accepted"` (or select rows and click **🏢 Approve Selected Companies**). Agent 2 requires **both** `Company Database` `Status = "Qualified"` **and** `Company Intelligence` `Human Review Status = "Accepted"`, leaving `Verification Status` strictly for evidence grounding.

### Step 3 — Agent 2: Persona Mapping & Cost-Ordered Email Waterfall
* **What it does:** Finds real human decision-makers at accepted companies, scores company/persona/outreach priority (`Tier 1–3`), drafts personalized emails, and acquires verified work emails.
* **How it works:**
  1. Checks the two-field company gate and caps empty-search retries cleanly: a first completed search with zero eligible people triggers a 30-day cooldown, allows **one** post-cooldown retry, and marks `Stopped after retry` permanently if still empty (unless manually cleared). Strict schema and candidate pre-validation rejects malformed payloads (e.g., `personas: [{}]`) or entries with zero valid candidates before touching `Company Intelligence`, and provider errors (stopping the batch on `403`/`429`/quota errors) are recorded as `Failed Run` without a cooldown so they retry on the next run.
  2. Discovers real named executives via Search API, B2B Discovery, or grounded AI search—discarding generic role titles, unverified LinkedIn URLs, stale B2B employers, and duplicates.
  3. Upgrades any `'Not found'` company intelligence cells when new verified facts are discovered, strictly ignores `'Not found'` / `'N/A'` fields when generating outreach copy, and uses a strictly generic, neutral product/service fallback message—omitting any unverified `Personalized Hook` text from fallback bodies while preserving it in the `Personalized Hook` column for human review—whenever AI does not return draft copy.
  4. Resolves emails in cheapest-first order: pre-enriched Stage 1 B2B hit → `$0.00` Domain-Pattern Memory / published email + Verifier → B2B DB (`Apollo -> Hunter -> PDL`) → pattern fallback + 1-retry alternate pattern (or safe `unverified` hold). Verified `invalid` emails are auto-rejected and auto-suppressed.
  5. Stages qualified leads in `Prospect Review Queue` with honest `Jurisdiction` (derived from known company country, or `'Unknown'` when missing) and source provenance (reflecting the actual web, B2B database, or domain-pattern discovery source rather than a blanket consent label). Operators can also edit bad emails directly in the queue and run **🔎 Verify Selected Prospect Emails** to rescue valid rows.

### Step 4 — Human Lead Review & Safe Outreach Dispatch
* **What it does:** Protects mailbox reputation by enforcing approval guardrails, fresh verification checks, duplicate-send locks, and client-scoped limits before creating drafts or sending live emails.
* **How it works:**
  1. **Enforced Guarded Approval & Manual Dispatch:** Human approval in `Prospect Review Queue` and manual Draft/Send dispatch from the Studio menu are always strictly enforced (with no auto-send or approval-bypass toggles in the Control Panel). Queue approval automatically blocks `invalid`, `unverified`/blank, suppressed, or role-based emails and asks for confirmation on `catch-all` / `risky` rows.
  2. **90-Day Email Verification Gate:** Before dispatching, the sender checks that each approved row's email verification is still valid and within **90 days**—pausing unverified or expired rows safely without permanently suppressing them.
  3. **Leased Dispatch & Ambiguous-Error Protection:** Runs under a batch lease and pre-dispatch in-flight reservation so overlapping runs cannot double-send. Definite pre-send rejections mark `Draft Failed`; ambiguous network/timeout/`5xx` errors leave `Send Status` untouched and write **`DO NOT AUTO-RETRY:`** so the mailbox is checked before retrying.
  4. **Client-Scoped Sending & CASL Compliance:** Supports `Drafts Only` (recommended first) and `Direct Send` across local Google Workspace, external `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph, Smartlead, Instantly, and Custom Webhooks—enforcing per-client `DAILY_SEND_LIMIT` (`25`/day default), runtime suppression checks, and automatic CASL / B2B opt-out footer injection.

### Step 5 — Closed-Loop Deliverability & Count Reconciliation
* **What it does:** Keeps `EmailEvents`, suppression lists, the `Email Deliverability` tab, and Control Panel KPIs synchronized automatically via an hourly trigger and on-demand sidebar/menu syncs.
* **How it works:**
  1. Polls local Gmail, external `ClientGmailRelay.gs` (`v2.4`, paginated), and Microsoft 365 Graph outside shared locks to detect manually sent drafts, SMTP bounces (`Hard` / `Soft`), prospect replies, and 4-hour `Delivered` confirmations.
  2. Auto-suppresses `Hard` bounces and quoted-thread-safe Opt-Out / Unsubscribe replies back into client-scoped suppression rules (`Lists & Settings`) and updates matching queue rows so suppressed contacts are never emailed again.
  3. Calculates unbounded KPIs, campaign comparison tables, SMTP error breakdowns, and daily sending charts (automatically upgrading any legacy `1,000`-row-capped dashboard sheets) alongside a live **Count Reconciliation** panel verifying that `EmailEvents` matches reported totals (`RECONCILED` vs. `MISMATCH`).

---

## 5. Multi-Client Security & Governance

* **Encrypted Server-Side Credentials Only:** API keys, relay secrets, Microsoft Entra credentials, and CASL mailing addresses reside strictly in Apps Script **Script Properties**—never in Google Sheet cells, `UserProperties`, or sidebar HTML. Status labels in `Agent Settings` show `"Configured in Script Properties (Protected)"`.
* **External Client Separation:** External clients require prefixed `CLIENT_{NAME}_*` Script Properties (and standalone `ClientGmailRelay.gs` for Gmail) with zero fallback to `Growth Target` keys. *(See `ClientWorkspaceGmailRelay.md` and `Master_File_Architecture_Map.md` for exact property names.)*
* **Access & Profile Hygiene:** Restrict Google Sheet **Editor** access strictly to trusted agency admins (since Sheet Editors can inspect Apps Script Script Properties). Operate `Growth Target` in a dedicated Chrome Profile signed in **only** with the agency Workspace account.
* **Non-Destructive Client Archival:** Marking a client `Inactive` removes it from active Control Panel selectors while preserving historical campaign and deliverability analytics.

---

## 6. Quick Operational Playbook & Verification Suites

### Day-to-Day Operator Playbook
1. **One-Time Setup:** Run `authorizeStudioPermissions` in Apps Script, enable **⏱️ Enable Hourly Deliverability Sync**, and run **❓ Check Spreadsheet Setup** to verify all 15 tabs are active.
2. **Client Onboarding:** Add a client via **`[ + Add New Client... ]`** in the Control Panel and store their `CLIENT_{NAME}_*` credentials (plus `CASL_MAILING_ADDRESS`) in **Project Settings → Script Properties**.
3. **Configure & `$0.00` Audit:** Select `Client / Owner` → `Campaign`, choose AI, Search, B2B DB, Verifier, and Sender (`Drafts Only` recommended first), click **💾 Save Campaign Settings**, and run **🩺 Test Connections & Budget ($0.00 Dry-Run)**.
4. **Discover & Accept Companies:** Run **🔍 Step 1: Discover Companies**, review discovered companies in `Company Intelligence` / `Company Database`, and set **`Human Review Status = "Accepted"`** (or click **🏢 Approve Selected Companies**).
5. **Map Personas & Triage Queue:** Run **👤 Step 2: Run Persona Mapper**, review staged leads in `Prospect Review Queue` (rescuing manually corrected emails with **🔎 Verify Selected Prospect Emails**), and approve verified contacts.
6. **Dispatch & Monitor:** Stage drafts (**📝 Create Outreach Drafts (Safe Review)**) or send live (**✉️ Send Approved Outreach Emails**), and verify synced metrics and **`RECONCILED`** status in Control Panel Section 6 or the **`Email Deliverability`** tab.

### Built-In Testing & Verification Suites
* **End-to-End Pilot Sandbox (`PilotSandboxRunner`):** Use **🧪 Run Authentic Pilot Pipeline** (`PILOT-CMP-001` under `"Pilot Acme"`) to exercise the full pipeline and deliverability charts safely, then run **🧹 Clean Up Pilot Test Data** to wipe all test rows with zero trace.
* **Offline Grounding & Deduplication Checks (`ResearchChecks`):** Run `runOfflineSampleChecks()` to validate Gemini/OpenAI grounding parsing and campaign-scoped deduplication offline with `$0.00` API spend.
* **Beyond-1,000-Row Deliverability Reconciliation Test (`EmailEventsDeliverability`):** Run `testDeliverabilityBeyondRow1000()` to seed `1,020` fixture events past row `1000`, verify unbounded KPI/chart formulas and `RECONCILED` status, and auto-clean the fixture afterward.

---

*For complete technical documentation—including all 15 tab schemas, module descriptions, exact Script Property keys, pricing rates, and system data-flow diagrams—refer to **`Master_File_Architecture_Map.md`**.*