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

From a single sidebar Control Panel and spreadsheet menu, an agency team can manage multiple isolated client workspaces (`Growth Target` plus any number of external clients), discover qualified target accounts, review and approve companies (manually or via optional policy-driven Auto Mode), map real decision-makers with verified work emails and campaign-specific CTAs, stage or send compliant outreach from the client's own mailbox or sequencer, and track deliveries, bounces, replies, and opt-outs automatically.

---

## 2. Core Design Principles

1. **Truth-First Grounding (Anti-Hallucination & Zero Boilerplate):** Companies, decision-makers, and LinkedIn profiles must be backed by live B2B records, Search API results, or grounded AI citations. Enabled research fields extract strictly company-specific facts (`'Not found'` when evidence is absent, `'N/A'` when a dimension is disabled)—never copying campaign targeting criteria or generic boilerplate into company records or outreach copy (**Option 1A**).
2. **Two-Stage Human-in-the-Loop Control (Manual or Policy-Driven Auto):** Campaigns default to step-by-step **Manual** review (**Option 2A** company acceptance + queue approval), with an optional per-campaign **Auto Mode (`AutoPipeline.js`)** that auto-approves high-confidence Green records into **safe Gmail Drafts** while isolating Yellow edge cases for human review—never blindly sending live emails.
3. **Non-Overlapping Capability Handoffs:** Search APIs, B2B databases, email verifiers, and AI models coordinate rather than duplicate work. When upstream Search APIs or B2B lookups already return live candidates/context, redundant AI web-search grounding is switched off automatically; when external search is absent or exhausted, AI grounding steps in automatically.
4. **Cheapest-First Waterfall & Zero Double-Verification:** Contact discovery prioritizes `$0.00` workbook domain-pattern memory and existing B2B verification flags before paying for separate SMTP verification or higher-cost enrichment providers.
5. **Fail-Closed Multi-Client Isolation:** Agency (`Growth Target`) and external clients are strictly isolated across API credentials, spend caps, suppression scopes, mailbox dispatch, and native sheet filters—with zero cross-client fallback.
6. **Graceful Degradation & Bounded Execution:** Exhausted or unconfigured Search, B2B DB, or Email Verifier tools circuit-break cleanly mid-run, alert the operator, and continue via fallback without crashing the campaign. Runs use batch limits, runtime cutoffs, and short atomic locks so work pauses cleanly inside Google Apps Script limits.

---

## 3. How the Tool Functions with API Providers

The system separates intelligence, enrichment, verification, and outreach across **five pluggable provider layers** configured per campaign in the Control Panel:

| Provider Layer | Supported Options | How the System Uses It |
| :--- | :--- | :--- |
| **1. Primary AI** *(Required)* | **Google Gemini** (`Gemini 4` & `3.x` cascade), **OpenAI** (`gpt-4o`, `4.1`, `o`-series) | Evaluates and scores companies/personas, synthesizes triggers, drafts peer-to-peer outreach (including optional 1-pass AI QA Critic checks in Auto Mode), and supplies Search Grounding / Web Search when no external Search API returned candidates. |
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
* **`$0.00` Connection & Budget Dry-Run Audit:** Before running a campaign, the Control Panel tests Budget, AI, Search API, B2B DB (including Auto Waterfall), Email Verifier, and Sender readiness read-only without spending AI or enrichment credits.
* **Daily Spend Cap & Pre-Flight Holds:** Every client has a daily USD cap (`DAILY_SPEND_CAP_USD`), tracked via an O(1) daily spend ledger with atomic pre-flight budget reservations placed before paid requests.
* **Out-of-Credits Auto-Bypass:** If a Search API, B2B DB, or Email Verifier hits `0` credits or HTTP `402`/quota exhaustion mid-run, the pipeline bypasses that tool for the rest of the run, logs a warning, emails a cooldown-protected alert, shows an amber banner in the Control Panel, and continues cleanly via fallback.
* **Intentional Hard Stops & Provider-Wide Pauses:** A run halts immediately if (a) campaign/client ownership cannot be verified, (b) the client's Primary AI key is missing or unauthorized (`401` / invalid key), or (c) the client's daily spend cap is reached. In Agent 2, clear provider-wide permission (`403`), rate-limit (`429`), or quota exhaustion errors also stop the remaining batch cleanly (`break;`) so subsequent companies are not repeatedly hammered, while keeping affected and unattempted companies retryable.

*(See `Master_File_Architecture_Map.md` for exact unit pricing, timeout ceilings, and reservation mechanics.)*

---

## 4. End-to-End Pipeline Workflow

### Step 1 — Agent 1: Target Company Discovery
* **What it does:** Sources and scores ICP accounts matching target geography, industry, employee size, lookback window, keywords, and either ESG/Compliance toggles (`INCLUDE_*`) or manual Business Needs & Presets.
* **How it works:**
  1. **Pre-Flight Gates:** Verifies client ownership fail-closed, daily budget headroom, Primary AI key, domain suppressions, and `$0.00` Search/B2B credit health. *(Agent 1 never performs email verification.)*
  2. **B2B Candidate Sourcing:** Sources verified accounts via Apollo, Hunter, PDL, or Auto Waterfall. Uses `normalizeDiscoveryCountriesForB2b_()` to translate Control Panel presets (stripping `' Only'`, ignoring `'Global'`/`'Europe'`, normalizing `'USA'`/`'UK'`) and reads `headcount`/`employees`/`employees_count` candidate fallbacks.
  3. **Batched Discovery:** Counts only non-`Disqualified` rows toward `Discovery Limit` (`countActiveDiscoveryCompanies_()`), while keeping `Disqualified` rows in the exclusion list to prevent re-discovery. Safely batches at `batchTarget = Math.min(25, remainingNeeded)` per run so campaigns targeting `>25` companies can execute sequentially without timeout risk, adding a `+2` candidate prompt buffer when B2B candidates return fewer than `batchTarget`.
  4. **Primary AI Evaluation (Option 1A):** Invokes Primary AI once per batch with live Search API context or live search grounding. Enforces Option 1A strict company-specific fact extraction: disabled dimensions output `'N/A'`, missing facts output `'Not found'`, and generic targeting boilerplate is strictly forbidden.
  5. **Deterministic Gates, Evidence Binding & Batched Staging (Option 2A):** Rejects placeholder names/domains, enforces deterministic headcount bounds, enforces direct competitor rejection (`'Disqualified - Direct Competitor'` sets `Status = 'Disqualified'` and `Human Review Status = 'Rejected'` regardless of numeric score), and applies **Policy 2** Country & Industry gates—holding missing (`'Not found'`) Country or Industry in `Needs Review` whenever target filters are configured (while keeping `'Global'`/`'Any'` and missing Employee Size flexible). Tightens per-company evidence binding (keeping single-word and ambiguous name-only matches in `Needs Review`) and batch-writes discovered rows in `1` `.setValues()` call per tab (`Company Database`, `Company Intelligence`, `Research Evidence`).
  6. **Verification vs. Qualification Separation:** Computes `Company Intelligence.Verification Status` strictly from B2B/Search/AI grounding (`'Verified'` vs. `'Needs review'`). Grounded companies scoring below threshold are marked `Company Database.Status = 'Disqualified'` while retaining their `'Verified'` grounding status. Qualified companies write `Company Database.Status = 'Qualified'` and stage in `Company Intelligence` with **`Human Review Status = 'Pending'`** (**Option 2A**).

### Step 2 — Company Review Gate (Manual Option 2A or Optional Auto-Triage)
* **What it does:** Ensures only clean, verified accounts advance to Persona Mapping—either via manual operator review or via optional **Auto Mode (`AutoPipeline.js`)**.
* **How it works:**
  * **Manual Mode *(Default)*:** Operators inspect newly discovered accounts in `Company Intelligence` or `Company Database` and set `Human Review Status = "Accepted"` (or select rows and click **🏢 Approve Selected Companies** from the spreadsheet menu). Agent 2 requires **both** `Company Database` `Status = "Qualified"` **and** `Company Intelligence` `Human Review Status = "Accepted"`.
  * **Auto Mode (`Workflow Mode = Auto`):** Evaluates `Pending` accounts through Layer 1 deterministic rules (plus an optional 1-pass batched **AI QA Critic** if enabled) and color-codes status cells:
    * **🟢 Green (`#d9ead3`):** `Qualified` + `Verified` grounding + known Country & Industry + passing score (and passing optional AI Critic) → auto-sets **`Accepted`** and immediately flows to Agent 2.
    * **🟡 Yellow (`#fff2cc`):** `Needs Review`, ungrounded verification, missing Country/Industry, or AI Critic uncertainty → remains **`Pending`** with reason noted for human check. *(If `<18s` remain in an Auto tick when AI Critic is ON, Green candidates defer cleanly to the next `+60s` tick instead of falling into Yellow.)*
    * **🔴 Red (`#f4cccc`):** `Disqualified`, direct competitors, or below threshold → auto-sets **`Rejected`**.

### Step 3 — Agent 2: Persona Mapping, Per-Campaign Email CTA & Cost-Ordered Waterfall
* **What it does:** Finds real human decision-makers at accepted companies, scores company/persona/outreach priority (`Tier 1–3`), drafts personalized emails using each campaign's configured CTA, and acquires verified work emails.
* **How it works:**
  1. **Option 2A Gate, 30-Day Cooldown & Auto-Retry Cap:** Requires `Status = 'Qualified'` and `Human Review Status = 'Accepted'`. Tracks mapping outcomes in `Company Database` Col K (`Persona Mapping Status`): a completed search yielding 0 eligible decision-makers triggers a `30`-day cooldown, allows **one** post-cooldown retry, and marks `'0 Personas (Stopped after retry)'` permanently if still empty. When mapped personas exist but all fail email verification, Col K stamps `'N Persona(s) (0 valid email)'` transparently.
  2. **Failed-Run Retries & Batch Halts:** Transient provider errors, invalid AI responses, or 0-candidate outputs record `'Failed Run (...)'` without cooldown and retry on the next run (in **Auto Mode**, failed companies are retried **at most once** per Auto run so persistent failures never loop endlessly). On provider-wide `403`, `429`, or quota errors, the batch breaks immediately (`break;`) while preserving post-batch updates for earlier successful companies.
  3. **Strict Schema & Candidate Pre-Validation:** Validates that candidate payloads are structurally sound before touching `Company Intelligence` or staging leads—preventing empty objects (e.g., `personas: [{}]`) from polluting tables.
  4. **Dimension-Aware Scoring, Step 2 Focus & Stage-1 Caching:** Excludes disabled `Include ...` dimensions from the scoring denominator so non-ESG campaigns score accurately. When an account already has a locked score from Step 1 (`existingIntelScore`), Agent 2 passes `{ skipCompanyScoring: true }` with a slimmed company payload to the prompt, skipping redundant dimension re-scoring and focusing the model on decision-makers and outreach copy. A 6-hour Stage-1 Retry Cache reuses Search and B2B candidate data at `$0.00` across AI retries (clearing automatically once the company finishes), and the 2nd Search API query is skipped when `>=2` LinkedIn profiles are found alongside an active B2B DB or known `@domain` pattern.
  5. **Configured Fit Confidence, Signal Freshness & Ranked Pre-Enrichment Cap:** Evaluates candidates against the user's selected **`Min Persona Fit`** confidence threshold (`75`, `80`, `85`, `90`, `95`) using re-balanced fit weights (`30%` functional relevance, `30%` opportunity connection, `20%` decision authority, `15%` evidence quality, `5%` recent activity with a neutral `50` fallback), preserves undated/invalid signal dates as `'Unknown'` with neutral **`Relevant` (`70` pts)** priority (vs. **`Emerging` (`40` pts)** for expired signals), logs skipped score gates (`PERSONA_CANDIDATE_SKIPPED`), and ranks/caps qualifying candidates to `1–5` (`Personas Per Company`, default `2`) **before** calling paid email enrichment.
  6. **Option 1A Fact Hydration, Custom Email CTA & Fallback Copy:** Upgrades `'Not found'` company intelligence cells when verified facts emerge, while strictly instructing the model to ignore missing/disabled dimensions in copy. Reads each campaign's **`Email Call-to-Action (CTA)`** from `Campaign Config JSON` (configured via Control Panel quick-load CTA presets or custom text supporting `{{company}}` and `{{industry}}`), closing both AI emails and fallback drafts with that CTA (or a soft, low-friction default rather than hardcoded `"7-minute intro call"` text, while omitting unverified hooks from fallback copy).
  7. **Cheapest-First Waterfall & Auto-Suppression:**
     * Reuses Stage 1 pre-enriched B2B candidates at `$0.00` extra cost (skips Email Verifier if B2B-verified).
     * Checks Published Web Email / Workbook Domain-Pattern Memory (`$0.00`) + Email Verifier first; if valid, skips paid B2B search.
     * Queries B2B DB (`Apollo -> Hunter -> PDL`); explicitly verified hits skip the Email Verifier.
     * Pattern fallback runs a 1-retry alternate corporate pattern; verified `invalid` emails are auto-rejected and auto-suppressed into 6-column `Lists & Settings`. Without a verifier, unconfirmed guesses hold safely as `unverified` / `Needs Review`.
  8. **Batch Upsert Caching & Honest Queue Provenance:** Reads `Company Intelligence`, `Persona Leads`, and `Prospect Review Queue` once per batch, reuses pre-loaded `Research Evidence` snippets and cached company scores, and writes modified/new rows in `1` batched `.setValues()` per tab inside `try / finally` (protecting already-mapped leads on pauses or errors). Stages leads in `Prospect Review Queue` with honest `Jurisdiction` (Col AW: derived from known company country, `'Unknown'` if missing, `'Other (<country>)'` outside Canada/US/UK/EU) and `Lawful Basis / Provenance` (Col AX: reflects actual web, B2B database, or pattern match source).

### Step 4 — Lead Review Gate (Manual or Auto-Drafts) & Safe Outreach Dispatch
* **What it does:** Protects mailbox reputation by enforcing approval guardrails, fresh verification checks, duplicate-send locks, and client-scoped limits before creating drafts or sending live emails.
* **How it works:**
  1. **Manual Review OR Auto Lead Triage (`AutoPipeline.js`):**
     * **Manual Mode *(Default)*:** Operators approve verified contacts in `Prospect Review Queue` (`Approve Selected Prospect` blocks invalid, unverified/blank, suppressed, or role-based emails and confirms `catch-all`/`risky` rows) and click **📝 Create Outreach Drafts (Safe Review)** or **✉️ Send Approved Outreach Emails**.
     * **Auto Mode (`Workflow Mode = Auto`):** Evaluates `Needs Review` + `Queued` rows and color-codes status cells:
       * **🟢 Green (`#d9ead3`):** `Passed` + `Clear` + strictly `valid` email (`<90` days) + passing scores (and passing optional AI Copy Critic) → marks **`Approved (Auto-Pilot)`**, syncs `Approved` to `Persona Leads`, and **automatically creates safe Drafts (`Drafts Only`, never live send)**.
       * **🟡 Yellow (`#fff2cc`):** `catch-all`, `risky`, `unverified`, expired `>90d`, or borderline scores → remains **`Needs Review`** for manual verification and approval.
       * **🔴 Red (`#f4cccc`):** `invalid`, suppressed, or role-based → marks **`Rejected` / `Suppressed - Not Sent`**.
     * Switching `Workflow Mode` back to `Manual` cancels any scheduled Auto trigger immediately, and all Yellow/Red rows remain 100% reviewable via Manual tools (updating Green/Yellow/Red colors cleanly without ever duplicating already-drafted Green rows).
  2. **90-Day Email Verification Gate:** Enforced during queue triage and live pre-dispatch: rows with missing verification or verification dates older than **90 days** are paused safely (`"Verification expired (>90 days) — re-verify email first"` in `Send Error`) without permanent suppression.
  3. **Leased Dispatch & Ambiguous-Error Protection:** Runs under a `90s` batch lease and pre-dispatch in-flight reservation (`IN_FLIGHT_RESERVED:`). Definite pre-send rejections mark `Draft Failed`; ambiguous network/timeout/`5xx` errors leave `Send Status` untouched, write **`DO NOT AUTO-RETRY:`** to `Send Error`, and record durable dispatch guards so mailboxes are inspected before retrying.
  4. **Client-Scoped Sending & CASL Compliance:** Supports `Drafts Only` (recommended first) and `Direct Send` across local Google Workspace, external `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph, Smartlead, Instantly, and Custom Webhooks—enforcing per-client `DAILY_SEND_LIMIT` (`25`/day default), runtime suppression checks, and automatic CASL / B2B opt-out footer injection.

### Step 5 — Closed-Loop Deliverability & Count Reconciliation
* **What it does:** Keeps `EmailEvents`, suppression lists, the `Email Deliverability` tab, and Control Panel KPIs synchronized automatically via an hourly trigger and on-demand sidebar/menu syncs.
* **How it works:**
  1. **Resilient Mailbox Polling:** Claims a 6-minute lease outside shared locks, enforcing `20s–30s` HTTP timeouts and 2-hour resume cursors across local Gmail, external `ClientGmailRelay.gs` (`v2.4`, paginated up to 10 pages/sync), and Microsoft 365 Graph.
  2. **Automated Bounce & Opt-Out Suppression:** Detects manual draft sends, 4-hour delivery confirmations, SMTP bounces (`Hard` / `Soft`), and prospect replies. Auto-suppresses `Hard` bounces and quoted-thread-safe Opt-Out / Unsubscribe replies back into client-scoped suppression rules (`Lists & Settings` - 6 cols) and updates matching queue rows.
  3. **Unbounded Dashboard & Count Reconciliation:** Automatically upgrades legacy `$1000`-capped sheets with unbounded formulas (`EmailEvents!...$2:$...`). Drives Headline KPIs, rate breakdowns, 3 comparison tables/charts, and the **Count Reconciliation** panel (Rows 82–89) verifying that `EmailEvents` matches reported totals (`RECONCILED` green vs. `MISMATCH` red).

---

## 5. Multi-Client Security & Governance

* **Encrypted Server-Side Credentials Only:** API keys, relay secrets, Microsoft Entra credentials, and CASL mailing addresses reside strictly in Apps Script **Script Properties**—never in Google Sheet cells, `UserProperties`, or sidebar HTML. Status labels in `Agent Settings` show `"Configured in Script Properties (Protected)"`.
* **Header-Only Gemini Auth & Log Redaction:** Gemini API calls pass keys strictly via the `x-goog-api-key` HTTP request header (never `?key=` in URLs), and `redactGeminiSecrets_()` / `sanitizeTrackerDetails_()` automatically scrub key, token, and secret fragments from `API_Usage_Log` rows and dry-run audit errors.
* **External Client Separation:** External clients require prefixed `CLIENT_{NAME}_*` Script Properties (and standalone `ClientGmailRelay.gs` for Gmail) with zero fallback to `Growth Target` keys. Unresolved campaigns fail closed.
* **Access & Profile Hygiene:** Restrict Google Sheet **Editor** access strictly to trusted agency admins (since Sheet Editors can inspect Apps Script Script Properties). Operate `Growth Target` in a dedicated Chrome Profile signed in **only** with the agency Workspace account.
* **Non-Destructive Client Archival:** Marking a client `Inactive` in Tab 15 (`Lists & Settings`) removes it from active Control Panel selectors and validation dropdowns while preserving historical campaign rows and deliverability analytics.

---

## 6. Quick Operational Playbook & Verification Suites

### Day-to-Day Operator Playbook
1. **One-Time Setup:** Run `authorizeStudioPermissions` in Apps Script, enable **⏱️ Enable Hourly Deliverability Sync**, and run **❓ Check Spreadsheet Setup** to verify all 15 tabs are active and formatted.
2. **Client Onboarding:** Add a client via **`[ + Add New Client... ]`** in the Control Panel and store their `CLIENT_{NAME}_*` credentials (plus `CASL_MAILING_ADDRESS`) in **Project Settings → Script Properties**.
3. **Configure, Pick CTA & `$0.00` Audit:** Select `Client / Owner` → `Campaign`, choose AI, Search, B2B DB, Verifier, Sender (`Workspace Gmail (Drafts Only)` recommended first), optionally pick or write a **Campaign Email CTA**, select **`Workflow Mode` (`Manual` vs. `Auto`)** and **`AI QA Critic`**, click **💾 Save Campaign Settings**, and run **🩺 Test Connections & Budget ($0.00 Dry-Run)**.
4. **Run Manual OR Auto Pipeline:**
   * **Manual Mode:** Run **🔍 Step 1: Discover Companies**, set **`Human Review Status = "Accepted"`** (or **🏢 Approve Selected Companies**), run **👤 Step 2: Run Persona Mapper**, rescue/verify any emails in `Prospect Review Queue`, approve leads, and stage drafts (**📝 Create Outreach Drafts (Safe Review)**).
   * **Auto Mode:** Click **⚡ Run Auto Pipeline (Discover → Map → Drafts)**. Multi-batch campaigns automatically continue every ~60 seconds (with 20s live sidebar polling) until all Green leads have Gmail Drafts ready—then review any Yellow holds manually.
5. **Send & Monitor:** Send approved drafts via **✉️ Send Approved Outreach Emails** (or from Gmail), and verify synced metrics and **`RECONCILED`** status in Control Panel Section 6 or the **`Email Deliverability`** tab.

### Built-In Testing & Verification Suites
* **End-to-End Pilot Sandbox (`PilotSandboxRunner`):** Run **🧪 Run Authentic Pilot Pipeline** (`PILOT-CMP-001` under `"Pilot Acme"`) to test the entire pipeline safely across all 15 tabs (50-col Queue, 43-col Settings, 11-col Company DB, 6-col Lists & Settings, Green/Yellow/Red highlights, and Campaign Email CTA), then run **🧹 Clean Up Pilot Test Data** to wipe all test rows, Pilot Auto triggers, and properties with zero trace.
* **Offline Verification Suite (`ResearchChecks`):** Run `runOfflineSampleChecks()` to execute **111 offline checks** (`$0.00` API spend) across Gemini/OpenAI grounding parsing, schema contracts, campaign deduplication, per-company evidence binding, Policy 2 geo/industry/size gates, signal-date freshness, candidate validation & fit scoring, provider bypass/error classification, `PersonaMapper` batch upsert caching, and `AutoPipeline` Green/Yellow/Red rules.
* **Beyond-1,000-Row Deliverability Reconciliation Test (`EmailEventsDeliverability`):** Run `testDeliverabilityBeyondRow1000()` to seed `1,020` fixture events past row `1000`, verify unbounded KPI/chart formulas and `RECONCILED` status, and auto-clean the fixture afterward.

---

*For complete technical documentation—including all 15 tab schemas, module descriptions, exact Script Property keys, pricing rates, and system data-flow diagrams—refer to **`Master_File_Architecture_Map.md`**.*