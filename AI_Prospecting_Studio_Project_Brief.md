# AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
## Project Brief & System Overview

**Project:** AI Prospecting Studio + Persona Mapper  
**Version:** 2.0 (Multi-Client Production, B2B Enrichment & Closed-Loop Email Deliverability)  
**Repository:** [https://github.com/growthtarget/ai-prospecting-studio](https://github.com/growthtarget/ai-prospecting-studio)  
**Platform:** Google Sheets + Google Apps Script (`V8`) + Standalone `ClientGmailRelay.gs` (`v2.4`)  
**Reference Guides:**
* **`Master_File_Architecture_Map.md`** — Full module-by-module code map, all 15 Google Sheet tab/column schemas (plus `Config.js` `sheetDefinitions` mapping), Script Property keys, unit pricing, timeouts, and technical data-flow diagram.
* **`ClientWorkspaceGmailRelay.md`** — Setup and upgrade instructions for connecting an external client's own Google Workspace mailbox (`v2.4`).

---

## 1. What the Tool Does

**AI Prospecting Studio + Persona Mapper (v2.0)** is an autonomous, multi-client B2B outbound prospecting, persona research, email verification, outreach dispatch, and deliverability tracking workspace built directly inside Google Sheets.

From a single sidebar Control Panel and spreadsheet menu, an agency team can manage multiple isolated client workspaces (`Growth Target` plus any number of external clients), discover qualified target accounts, review and approve companies (manually or via optional policy-driven Auto Mode), map real decision-makers with verified work emails and campaign-specific CTAs, stage or send compliant outreach from the client's own mailbox or sequencer, and track deliveries, bounces, replies, and opt-outs automatically.

---

## 2. Core Design Principles

1. **Truth-First Grounding (Anti-Hallucination & Zero Boilerplate):** Companies, decision-makers, and LinkedIn profiles must be backed by live B2B records, Search API results, or grounded AI citations. Enabled research fields extract strictly company-specific facts (`'Not found'` when evidence is absent, `'N/A'` when a dimension is disabled)—never copying campaign targeting criteria or generic boilerplate into company records or outreach copy (**Option 1A**).
2. **Two-Stage Human-in-the-Loop Control (Manual or Policy-Driven Auto):** Campaigns default to step-by-step **Manual** review (**Option 2A** company acceptance + queue approval), with an optional per-campaign **Auto Mode (`AutoPipeline.js`)** that auto-approves high-confidence Green records into **safe Gmail Drafts** while isolating Yellow edge cases for human review—never blindly sending live emails.
3. **Non-Overlapping Capability Handoffs:** Search APIs, B2B databases, email verifiers, and AI models coordinate rather than duplicate work. When upstream Search APIs or B2B lookups already return live candidates/context, redundant AI web-search grounding is switched off automatically; when external search is absent or exhausted, AI grounding steps in automatically.
4. **Cheapest-First Waterfall & Zero Double-Verification:** Contact discovery prioritizes `$0.00` workbook domain-pattern memory and existing B2B verification flags before paying for separate SMTP verification or higher-cost enrichment providers. Dispatch checks the queue's stored verification cells rather than re-billing the Email Verifier API.
5. **Fail-Closed Multi-Client Isolation & Operational Locks:** Agency (`Growth Target`) and external clients are strictly isolated across API credentials, spend caps, suppression scopes, mailbox dispatch, and native sheet filters—with zero cross-client fallback. `Inactive` clients and `Paused` / `Completed` campaigns are blocked at runtime across all operational runners, and malformed `Campaign Config JSON` fails closed before burning AI tokens.
6. **Graceful Degradation & Bounded Execution:** Exhausted (`0` credits / `402`) or unauthorized (`401`/`403`) Search, B2B DB, or Email Verifier tools circuit-break cleanly mid-run, send cooldown-protected email alerts, and continue via fallback without crashing the campaign. Runs use batch limits, runtime cutoffs, and short atomic locks so work pauses cleanly inside Google Apps Script limits.

---

## 3. How the Tool Functions with API Providers

The system separates intelligence, enrichment, verification, and outreach across **five pluggable provider layers** configured per campaign in the Control Panel:

| Provider Layer | Supported Options | How the System Uses It |
| :--- | :--- | :--- |
| **1. Primary AI** *(Required)* | **Google Gemini** (`Gemini 4` & `3.x` cascade; default `gemini-3.8-flash`), **OpenAI** (`gpt-4o`, `4.1`, `o`-series) | Evaluates and scores companies/personas, synthesizes triggers, drafts peer-to-peer outreach (including optional 1-pass AI QA Critic checks in Auto Mode), and supplies Search Grounding / Web Search when no external Search API returned candidates. |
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
* **`$0.00` Connection & Budget Dry-Run Audit:** Before running a campaign (especially when onboarding new keys), the Control Panel tests Budget, AI (`/models`), Search API, B2B DB (including Auto Waterfall), Email Verifier, and Sender readiness read-only without spending AI or enrichment credits.
* **Daily Spend Cap & Pre-Flight Holds:** Every client has a daily USD cap (`DAILY_SPEND_CAP_USD`), tracked via an O(1) daily spend ledger with atomic pre-flight budget reservations placed before paid requests.
* **Out-of-Credits & `401`/`403` Auth-Failure Auto-Bypass:** If a Search API, B2B DB, or Email Verifier hits `0` credits / HTTP `402` quota exhaustion **or** an HTTP `401`/`403` key/permission failure mid-run (or during `$0.00` pre-checks), the pipeline bypasses that tool for the rest of the run, logs `OUT_OF_CREDITS_BYPASS` or `SERVICE_BYPASSED`, dispatches a 6-hour cooldown email alert (`notifyServiceCreditsExhausted_()` / `notifyServiceAuthFailed_()`), shows an amber banner in the Control Panel, and continues cleanly via fallback.
* **Operational Status, Malformed JSON & Gemini `403` Fast-Fail:**
  * `assertCampaignRunnable_()` blocks **`Inactive`** clients and **`Paused` / `Completed` / `Archived` / `Inactive`** campaigns everywhere (with **Option A for `Draft`**: setup, Discovery, Persona Mapping, Email Verification, and Safe Drafts are allowed, while Auto Mode and Live Direct Send are blocked until `Campaigns` Col D is set to `Active`).
  * Malformed `Campaign Config JSON` (`Campaigns` Col AA) fails closed (`CAMPAIGN_CONFIG_ERROR`) rather than silently falling back to `None` providers and all `INCLUDE_*` toggles `ON`.
  * Runs halt immediately if campaign/client ownership cannot be verified, the Primary AI key is missing or unauthorized (`401` or non-grounding Gemini `403 PERMISSION_DENIED`, which fails fast without cascading across Gemini models or poisoning the Search Grounding cache), or the daily spend cap is reached. In Agent 2, provider-wide `403`/`429`/quota errors also break cleanly out of the batch while keeping affected and unattempted companies retryable.

*(See `Master_File_Architecture_Map.md` for exact unit pricing, timeout ceilings, and reservation mechanics.)*

---

## 4. End-to-End Pipeline Workflow

### Step 1 — Agent 1: Target Company Discovery
* **What it does:** Sources and scores ICP accounts matching target geography, industry, employee size, lookback window, keywords, and either ESG/Compliance toggles (`INCLUDE_*`) or manual Business Needs & Presets.
* **How it works:**
  1. **Pre-Flight Gates:** Validates `Campaign Config JSON` fail-closed, enforces `assertCampaignRunnable_({ allowDraft: true })`, verifies client ownership fail-closed, checks daily budget headroom and Primary AI key presence, loads domain suppressions, and runs `$0.00` Search/B2B credit checks. *(Agent 1 never performs email verification.)*
  2. **B2B Candidate Sourcing:** Sources verified accounts via Apollo (`$0.00`, retrying on 0 hits by dropping keyword tags to `industries-only` or no tags), Hunter (`$0.00`), PDL (`$0.100`/rec), or Auto Waterfall. Uses `normalizeDiscoveryCountriesForB2b_()` to translate Control Panel presets and reads `headcount`/`employees`/`employees_count` fallbacks.
  3. **Batched Discovery:** Counts only non-`Disqualified` rows toward `Discovery Limit` (`countActiveDiscoveryCompanies_()`), while keeping `Disqualified` rows in the exclusion list to prevent re-discovery. Safely batches at `batchTarget = Math.min(25, remainingNeeded)` per run with a `+2` candidate prompt buffer when B2B candidates `< batchTarget`. *(Note: the completion message `"Discovered N net-new company record(s)"` reports `addedCount`, which counts all surviving non-duplicate, non-suppressed, non-placeholder rows written to `Company Database`, including `Qualified`, `Needs Review`, and `Disqualified` rows.)*
  4. **Primary AI Evaluation (Option 1A):** Invokes Primary AI once per batch with live Search API context or live search grounding (`responseMimeType: 'application/json'` automatically set on ungrounded Gemini calls). Enforces Option 1A strict company-specific fact extraction: disabled dimensions output `'N/A'`, missing facts output `'Not found'`, and generic targeting boilerplate is strictly forbidden.
  5. **Deterministic Gates, Evidence Binding & Batched Staging (Option 2A):** Rejects placeholder names/domains, enforces headcount bounds and direct competitor rejection, and applies **Policy 2** Country & Industry gates—holding missing (`'Not found'`) Country or Industry in `Needs Review` whenever target filters are configured (while keeping `'Global'`/`'Any'` and missing Employee Size flexible). Tightens per-company evidence binding and batch-writes discovered rows in `1` `.setValues()` call per tab (`Company Database`, `Company Intelligence`, `Research Evidence`).
  6. **Verification vs. Qualification Separation:** Computes `Company Intelligence.Verification Status` strictly from B2B/Search/AI grounding (`'Verified'` vs. `'Needs review'`). Grounded companies scoring below threshold are marked `Company Database.Status = 'Disqualified'` while retaining their `'Verified'` grounding status. Qualified companies write `Company Database.Status = 'Qualified'` and stage in `Company Intelligence` with **`Human Review Status = 'Pending'`** (**Option 2A**).

### Step 2 — Company Review Gate (Manual Option 2A or Optional Auto-Triage)
* **What it does:** Ensures only clean, verified accounts advance to Persona Mapping—either via manual operator review or via optional **Auto Mode (`AutoPipeline.js`)**.
* **How it works:**
  * **Manual Mode *(Default)*:** Operators inspect newly discovered accounts in `Company Intelligence` or `Company Database` and set `Human Review Status = "Accepted"` (or select rows and click **🏢 Approve Selected Companies** from the menu, which logs `MANUAL_COMPANY_TRIAGE` to `Execution Logs`). Agent 2 requires **both** `Company Database` `Status = "Qualified"` **and** `Company Intelligence` `Human Review Status = "Accepted"`. Editing `Campaigns` Col D updates `Dashboard` Rollup for *any* campaign and immediately cancels any scheduled Auto trigger if set to `Paused`, `Completed`, or `Draft`.
  * **Auto Mode (`Workflow Mode = Auto`, requires `Campaigns` Col D = `Active` / `Pilot Active`):** Evaluates `Pending` accounts through Layer 1 deterministic rules (plus an optional 1-pass batched **AI QA Critic** if enabled) and color-codes status cells:
    * **🟢 Green (`#d9ead3`):** `Qualified` + `Verified` grounding + known Country & Industry + passing score (and passing optional AI Critic) → auto-sets **`Accepted`** and immediately flows to Agent 2.
    * **🟡 Yellow (`#fff2cc`):** `Needs Review`, ungrounded verification, missing Country/Industry, or AI Critic uncertainty → remains **`Pending`** with reason noted for human check. *(If `<18s` remain when AI Critic is ON, Green candidates defer cleanly to the next `+60s` tick.)*
    * **🔴 Red (`#f4cccc`):** `Disqualified`, direct competitors, or below threshold → auto-sets **`Rejected`**.
  * **Reliable Multi-Tick Polling & Option A Dead-End Slot Cleanup:** `AutoPipeline.js` tracks active tick execution (`AUTO_PIPELINE_RUNNING_STATE`, 6m TTL) plus an 8-minute trigger-firing grace window so live sidebar polling (`ControlPanel.html`) tracks multi-tick runs reliably and stores compact bounded results (`AUTO_PIPELINE_LAST_RESULT` `<= 3000` char message / `<= 7500` chars serialized). When a completed Auto run ends (`!hasMoreWork && !stoppedByError`), `autoReleaseDeadEndCompaniesForCampaign_()` marks companies whose mapping finished with `0 Personas` or `(0 valid email)` (and have zero usable or pending-review leads in `Prospect Review Queue`) as `Disqualified` / `Rejected` (`AUTO_COMPANY_SLOT_RELEASED`) at **`$0.00` extra token spend**, opening their `Discovery Limit` slots for the next run while keeping them excluded.

### Step 3 — Agent 2: Persona Mapping, Per-Campaign Email CTA & Cost-Ordered Waterfall
* **File Split (`PersonaMapper.js` + `PersonaEnrichment.js`):** `PersonaMapper.js` owns batch orchestration, `getPersonaMapperSettings_()`, Option 2A gating, prompts, scoring, record builders, Col K status updates, `recordPersonaGroundingEvidence_()`, and queue verification; `PersonaEnrichment.js` receives `settings` and owns domain-pattern memory, Search API pre-enrichment, Stage-1 B2B discovery, the email waterfall, Email Verifiers, `resolveClientScopedSecret_()`, `$0.00` credit checks, and suppression loading.
* **How it works:**
  1. **Operational Status, Malformed JSON, Option 2A Gate & 30-Day Cooldown:** Fails closed on malformed `Campaign Config JSON` (`CAMPAIGN_CONFIG_ERROR`) and enforces `assertCampaignRunnable_({ allowDraft: true })` (`CAMPAIGN_STATUS_BLOCKED`). Requires `Status = 'Qualified'` and `Human Review Status = 'Accepted'`. Tracks mapping outcomes in `Company Database` Col K (`Persona Mapping Status`): a completed search yielding 0 eligible decision-makers triggers a `30`-day cooldown, allows **one** post-cooldown retry, and marks `'0 Personas (Stopped after retry)'` permanently if still empty. When mapped personas exist (`>= 1`) but all fail verification, Col K stamps `'N Persona(s) (0 valid email)'` (without triggering the 30-day cooldown).
  2. **Failed-Run Retries & Batch Halts:** Transient provider errors, invalid AI responses, or 0-candidate outputs record `'Failed Run (...)'` without cooldown and retry on the next run (max `1` automatic retry in Auto Mode). Provider-wide `403`, `429`, or quota errors break out of the batch cleanly (`break;`) while preserving updates for earlier companies.
  3. **Full-Name Filter, Strict Schema & Candidate Pre-Validation:** Validates plain-object candidate structure (`isStructurallyValidPersonaEntry_()`) and enforces a **Full-Name Filter** (`>= 2` letters in both first and last names in `isValidRealPersonName_()`, prompt Rules 1–2, `extractFirstAndLastTokens_()`, and `prepareEmailIntelligence_()`)—rejecting abbreviated LinkedIn initials like `"Liv C."` / `"M. Smith"` while preserving apostrophe names (`O'Connor`), middle initials (`John A. Smith`), and 2-letter real names (`Li`/`Wu`), and skipping Pattern Match / Verifier spend on `< 2`-letter names.
  4. **Dimension-Aware Scoring, Step 2 Focus & Stage-1 Caching:** Excludes disabled `Include ...` dimensions from scoring; skips redundant company re-scoring when Step 1 already scored (`skipCompanyScoring: true`); reuses Search and B2B candidate data at `$0.00` via a 6-hour Stage-1 Retry Cache; and skips the 2nd Search API query when `>=2` LinkedIn profiles are found alongside an active B2B DB or known `@domain` pattern.
  5. **Configured Fit Confidence, Signal Freshness & Ranked Pre-Enrichment Cap:** Evaluates candidates against **`Min Persona Fit`** (`75–95`) using `30/30/20/15/5` fit weights, preserves undated/invalid signal dates as `'Unknown'` (`Relevant` 70 pts vs. expired `Emerging` 40 pts), logs skipped score gates (`PERSONA_CANDIDATE_SKIPPED`), and ranks/caps qualifying candidates to `1–5` (`Personas Per Company`, default `2`) **before** calling paid email enrichment.
  6. **Option 1A Fact Hydration, Custom Email CTA & Fallback Copy:** Upgrades `'Not found'` company intelligence cells when verified facts emerge, expands campaign **`Email Call-to-Action (CTA)`** (`{{company}}` and `{{industry}}`) into both AI emails and fallback drafts (or uses a soft default), and omits unverified hooks from fallback copy.
  7. **Cheapest-First Waterfall & Auto-Suppression:**
     * Reuses Stage 1 pre-enriched B2B candidates at `$0.00` extra cost (skips Verifier if B2B-verified).
     * Checks Published Web Email / Workbook Domain-Pattern Memory (`$0.00`) + Email Verifier first; if valid, skips paid B2B search.
     * Queries B2B DB (`Apollo -> Hunter -> PDL`; note Hunter Domain Search only runs during Stage 1 when Apollo & Search found no candidates, saving Hunter credits for final email lookup via `Hunter Email Finder`); explicitly verified hits skip the Email Verifier.
     * Pattern fallback runs a 1-retry alternate corporate pattern; verified `invalid` emails are auto-rejected and auto-suppressed into 6-column `Lists & Settings`. Without a verifier, unconfirmed guesses hold safely as `unverified` / `Needs Review`.
  8. **Batch Upsert Caching & Honest Queue Provenance:** Reads Tabs 6, 7, 9 once per batch and writes modified/new rows in `1` batched `.setValues()` per tab inside `try / finally`, staging leads with honest `Jurisdiction` (`AW`) and `Lawful Basis / Provenance` (`AX`).

### Step 4 — Lead Review Gate (Manual or Auto-Drafts) & Safe Outreach Dispatch
* **What it does:** Protects mailbox reputation by enforcing operational locks, approval guardrails, stored verification checks, duplicate-send locks, and client-scoped limits before creating drafts or sending live emails.
* **How it works:**
  1. **Manual Review OR Auto Lead Triage (`AutoPipeline.js`):**
     * **Manual Mode *(Default)*:** Operators approve verified contacts in `Prospect Review Queue` (`Approve Selected Prospect` blocks invalid, unverified/blank, suppressed, or role-based emails, confirms `catch-all`/`risky` rows, and logs `MANUAL_PROSPECT_TRIAGE` to `Execution Logs`) and click **📝 Create Outreach Drafts (Safe Review)** or **✉️ Send Approved Outreach Emails**.
     * **Auto Mode (`Workflow Mode = Auto`):** Evaluates `Needs Review` + `Queued` rows and color-codes status cells:
       * **🟢 Green (`#d9ead3`):** `Passed` + `Clear` + strictly `valid` email (`<90` days) + passing scores (and passing optional AI Copy Critic) → marks **`Approved (Auto-Pilot)`**, syncs `Approved` to `Persona Leads`, and **automatically creates safe Drafts (`Drafts Only`, never live send)**.
       * **🟡 Yellow (`#fff2cc`):** `catch-all`, `risky`, `unverified`, expired `>90d`, or borderline scores → remains **`Needs Review`** for manual verification and approval.
       * **🔴 Red (`#f4cccc`):** `invalid`, suppressed, or role-based → marks **`Rejected` / `Suppressed - Not Sent`**.
  2. **Operational Status & 90-Day Email Verification Cell Gate:** `EmailSender.js` enforces `assertCampaignRunnable_()` (`allowDraft: true` for Drafts Only; `allowDraft: false` when dispatching Live Direct Send / Sequencer Push — blocking `Draft` campaigns from live sending). During queue snapshot and live Step B checks, it reads the queue row's **`Email Verification Status` and `Email Verification Date` sheet cells** (never re-calling the external Email Verifier API at dispatch, preserving Zero Double-Verification), blocking unverified/blank/invalid rows and pausing rows verified `> 90` days ago (`"Verification expired (>90 days) — re-verify email first"` in `Send Error`) without permanent suppression.
  3. **Leased Dispatch & Ambiguous-Error Protection:** Runs under a `90s` batch lease (`260s` batch cutoff, `75s` row budget) and pre-dispatch in-flight reservation (`IN_FLIGHT_RESERVED:`). Definite pre-send rejections mark `Draft Failed`; ambiguous network/timeout/`5xx` errors leave `Send Status` untouched, write **`DO NOT AUTO-RETRY:`** to `Send Error`, and record durable dispatch guards (`max 50`, `45d` TTL) so mailboxes are inspected before retrying.
  4. **Client-Scoped Sending & CASL Compliance:** Supports `Drafts Only` and `Direct Send` across local Google Workspace, external `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph, Smartlead, Instantly, and Custom Webhooks—enforcing per-client `DAILY_SEND_LIMIT` (`25`/day default), runtime suppression checks, and automatic CASL / B2B opt-out footer injection.

### Step 5 — Closed-Loop Deliverability & Count Reconciliation
* **What it does:** Keeps `EmailEvents`, suppression lists, the `Email Deliverability` tab, and Control Panel KPIs synchronized automatically via an hourly trigger and on-demand sidebar/menu syncs.
* **How it works:**
  1. **Resilient, Scope-Safe Mailbox Polling:** Claims a 6-minute lease outside shared locks, enforcing `20s–30s` HTTP timeouts and 2-hour resume cursors across local Gmail, external `ClientGmailRelay.gs` (`v2.4`, paginated up to 10 pages/sync), and Microsoft 365 Graph within a `250s` poll cutoff. Automatically skips `Inactive` clients and empty `Completed`/`Draft` (plus `Paused`/`Archived`) campaigns during scheduled syncs while still polling existing `Sent` emails and staged drafts for `Active` clients; `syncEmailDeliverabilityFromSidebar()` also blocks polling `Inactive` clients.
  2. **Automated Bounce & Opt-Out Suppression:** Detects manual draft sends, 4-hour delivery confirmations, SMTP bounces (`Hard` / `Soft`), and prospect replies. Auto-suppresses `Hard` bounces and quoted-thread-safe Opt-Out / Unsubscribe replies back into client-scoped suppression rules (`Lists & Settings` - 6 cols) and updates matching queue rows.
  3. **Unbounded Validations, Dashboard & Count Reconciliation:** Uses unbounded column ranges across `EmailEvents`, `Prospect Review Queue` (incl. `AT:AV`), `Persona Leads`, `Company Intelligence`, and `Company Database` (no 1,000-row validation cap), automatically upgrades legacy `$1000`-capped `Email Deliverability` sheets, and drives Headline KPIs, rate breakdowns, 3 comparison tables/charts, and the **Count Reconciliation** panel (Rows 82–89: `RECONCILED` green vs. `MISMATCH` red).

---

## 5. Multi-Client Security & Governance

* **Encrypted Server-Side Credentials Only:** API keys, relay secrets, Microsoft Entra credentials, and CASL mailing addresses reside strictly in Apps Script **Script Properties**—never in Google Sheet cells, `UserProperties`, or sidebar HTML. Status labels in `Agent Settings` show `"Configured in Script Properties (Protected)"`.
* **Header-Only Gemini Auth & Log Redaction:** Gemini API calls pass keys strictly via the `x-goog-api-key` HTTP request header (never `?key=` in URLs), and `redactGeminiSecrets_()` / `sanitizeTrackerDetails_()` automatically scrub key, token, and secret fragments from `API_Usage_Log` rows, dry-run audit errors, and auth-failure email alerts.
* **External Client Separation:** External clients require prefixed `CLIENT_{NAME}_*` Script Properties (and standalone `ClientGmailRelay.gs` for Gmail) with zero fallback to `Growth Target` keys. Unresolved campaigns fail closed.
* **Access & Profile Hygiene:** Restrict Google Sheet **Editor** access strictly to trusted agency admins (since Sheet Editors can inspect Apps Script Script Properties). Operate `Growth Target` in a dedicated Chrome Profile signed in **only** with the agency Workspace account.
* **Non-Destructive Client Archival & Runtime Blocks:** Marking a client `Inactive` in Tab 15 (`Lists & Settings`) hides it from active Control Panel selectors, `Campaign Configuration`, and `Lists & Settings` dropdowns, immediately cancels any scheduled Auto trigger, blocks all operational runners and live mailbox polling, and preserves `Inactive` names cleanly at the bottom of `Campaigns` (`C2:C500`) so archived history stays clean without red `Invalid` triangles.
* **Manual Review Audit Trail:** Manual approvals/rejections via the studio menu (`approveSelectedCompanies()`, `disqualifySelectedCompanies()`, `approveSelectedProspect()`, etc.) write `MANUAL_COMPANY_TRIAGE` / `MANUAL_PROSPECT_TRIAGE` summary rows to `Execution Logs`.

---

## 6. Quick Operational Playbook & Verification Suites

### Day-to-Day Operator Playbook
1. **One-Time Setup:** Run `authorizeStudioPermissions` in Apps Script, enable **⏱️ Enable Hourly Deliverability Sync**, and run **❓ Check Spreadsheet Setup** to verify all 15 tabs are active and formatted (or run `setupAllSheetsAndDropdowns` after setup updates).
2. **Client Onboarding:** Add a client via **`[ + Add New Client... ]`** in the Control Panel and store their `CLIENT_{NAME}_*` credentials (plus `CASL_MAILING_ADDRESS`) in **Project Settings → Script Properties**.
3. **Configure, Pick CTA & `$0.00` Audit:** Select `Client / Owner` → `Campaign` (noting `[Paused]` / `[Completed]` / `[Draft]` badges if not yet `Active`), choose AI, Search, B2B DB, Verifier, Sender (`Workspace Gmail (Drafts Only)` recommended first), optionally pick or write a **Campaign Email CTA**, select **`Workflow Mode` (`Manual` vs. `Auto`)** and **`AI QA Critic`**, click **💾 Save Campaign Settings**, and run **🩺 Test Connections & Budget ($0.00 Dry-Run)** (especially when testing new keys).
4. **Run Manual OR Auto Pipeline:**
   * **Manual Mode:** Run **🔍 Step 1: Discover Companies**, set **`Human Review Status = "Accepted"`** (or **🏢 Approve Selected Companies**), run **👤 Step 2: Run Persona Mapper**, rescue/verify any emails in `Prospect Review Queue`, approve leads, and stage drafts (**📝 Create Outreach Drafts (Safe Review)**).
   * **Auto Mode (requires `Campaigns` Col D = `Active`):** Click **⚡ Run Auto Pipeline (Discover → Map → Drafts)**. Multi-batch campaigns automatically continue via background triggers (with live 20s sidebar polling) until all Green leads have Gmail Drafts ready; any `0`-valid-lead dead-end companies auto-release their slots (`$0` extra tokens) for your next run, and any Yellow holds stay ready for manual check.
5. **Send & Monitor:** Set `Campaigns` Col D to `Active` if still `Draft`, send approved drafts via **✉️ Send Approved Outreach Emails** (or from Gmail), and verify synced metrics and **`RECONCILED`** status in Control Panel Section 6 or the **`Email Deliverability`** tab.

### Built-In Testing & Verification Suites
* **End-to-End Pilot Sandbox (`PilotSandboxRunner`):** Run **🧪 Run Authentic Pilot Pipeline** (`PILOT-CMP-001` under `"Pilot Acme"`) to test the entire pipeline safely across all 15 tabs (50-col Queue, 43-col Settings, 11-col Company DB, 6-col Lists & Settings, Green/Yellow/Red highlights, and Campaign Email CTA), then run **🧹 Clean Up Pilot Test Data** to wipe all test rows, Pilot Auto triggers, and properties with zero trace.
* **Offline Verification Suite (`ResearchChecks`):** Run `runOfflineSampleChecks()` to execute **111 offline checks** (`$0.00` API spend) across Gemini/OpenAI grounding parsing, `Config.js` Tab 8/9 (`0`-based) schemas, campaign deduplication, per-company evidence binding, Policy 2 geo/industry/size gates, signal-date freshness, candidate validation & fit scoring, provider bypass/error classification, `PersonaMapper` batch upsert caching, and `AutoPipeline` Green/Yellow/Red rules.
* **Beyond-1,000-Row Deliverability Reconciliation Test (`EmailEventsDeliverability`):** Run `testDeliverabilityBeyondRow1000()` to seed `1,020` fixture events past row `1000`, verify unbounded KPI/chart formulas and `RECONCILED` status, and auto-clean the fixture afterward.

---

*For complete technical documentation—including all 15 tab schemas, module descriptions, exact Script Property keys, pricing rates, and system data-flow diagrams—refer to **`Master_File_Architecture_Map.md`**.*