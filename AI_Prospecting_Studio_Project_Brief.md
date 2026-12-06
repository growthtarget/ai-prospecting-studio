# AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
## Software Development & Architecture Brief

**Project:** AI Prospecting Studio + Persona Mapper  
**Version:** 2.0 (Multi-Client Production, B2B Enrichment & Email Deliverability)  
**Repository:** [https://github.com/growthtarget/ai-prospecting-studio](https://github.com/growthtarget/ai-prospecting-studio)  
**Stack:** Google Sheets (15 Synchronized Tabs) + Google Apps Script (`V8`) + Standalone `ClientGmailRelay.gs` (`v2.4`)  
**Technical Implementation Reference:** `Master_File_Architecture_Map.md` *(for file-by-file module details, exact tab/column schemas, internal property keys, and unit pricing tables)*

---

## 1. Purpose & Core Working Principles

**AI Prospecting Studio + Persona Mapper (v2.0)** is an autonomous, multi-client B2B outbound prospecting, persona mapping, email verification, outreach dispatch, and deliverability tracking system built on Google Sheets and Google Apps Script.

It is engineered around six foundational working principles:

1. **Truth-First Grounding (Anti-Hallucination):** Decision-makers, company profiles, and LinkedIn URLs must be backed by live Search API results, verified B2B database records, or grounded AI search citations. Unverified names, generic role placeholders, and fabricated URLs are discarded before outreach or enrichment spend occurs.
2. **Non-Overlapping Capability-Adaptive Pipelines:** Search APIs, B2B databases, email verifiers, and AI models coordinate rather than duplicate work. When an upstream Search API or B2B lookup already returns live candidates/context, redundant AI web-search grounding is automatically switched off; when external search is absent or exhausted, AI grounding steps in automatically.
3. **Zero Double-Verification & Cheapest-First Waterfall:** Contact discovery prioritizes `$0.00` domain-pattern memory and explicit B2B verification flags before paying for separate verification or higher-cost enrichment providers.
4. **Fail-Closed Multi-Client Isolation:** Agency (`Growth Target`) and external clients (e.g., `eValuater`) are strictly isolated across API credentials, spend limits, mailbox dispatch, and native sheet filters—with zero cross-client fallback.
5. **Bounded Execution & Atomic Concurrency:** Every external HTTP call, AI request, and batch job operates under strict timeouts and runtime cutoffs well inside Apps Script's `360s` limit. Shared spreadsheet writes and budget accounting use short lock checkpoints and leases so slow network operations never block concurrent jobs.
6. **Graceful Degradation (Never Halt on Optional Tools):** Exhausted or unconfigured Search, B2B DB, or Email Verifier integrations circuit-break cleanly mid-run, alert the operator, and route around the gap without crashing the campaign.

---

## 2. Non-Negotiable Architecture Rules & Guardrails

* **Locked Schemas (Zero Schema Mutations):** `Campaign Configuration` (38 vertical parameters) and `Campaigns` (28 columns) are permanently locked. Extended campaign attributes (`searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, `senderEmail`, `replyToEmail`, `presetNeed`) live exclusively inside `Campaigns` Col AA (`Campaign Config JSON`). *(See `Master_File_Architecture_Map.md` for all 15 tab schemas.)*
* **Strict Credential Security:**
  * Raw API keys, relay secrets, and Microsoft Entra credentials reside **only** in server-side encrypted Apps Script **Script Properties**—never in Google Sheets cells, `UserProperties`, or client-side HTML.
  * `Agent Settings` displays non-secret status indicators (`"Configured in Script Properties (Protected)"`), and all secret readers reject placeholder strings (`PASTE_`, `Configured in Script Properties`, `Protected`).
  * **Access Governance:** Google Sheet **Editor** access must be restricted strictly to trusted agency administrators (because Editors can inspect Script Properties). Local `Growth Target` operations should run in a dedicated Chrome Profile signed in **only** with the agency Workspace account.
* **Strict Data Validation Compliance:** Automated writes to dropdown-controlled columns (`Review Status`, `Send Status`, `Dispatch Mode`, `Client / Owner`, `Email Verification Status`, `ESG Reporting Maturity`, `eValuater Solution Fit`, `EmailEvents` enums, etc.) must strictly match predefined allowed values.
* **Leased Concurrency & Lock Discipline:** Long-running outreach and deliverability polling jobs coordinate via expiring runtime leases outside `ScriptLock`. `ScriptLock` is acquired only for brief, atomic read/write checkpoints—never across sleeps or external `UrlFetchApp`/`GmailApp` calls.
* **Intentional Hard-Stop Boundaries:** A pipeline halts **only** when (a) campaign or client ownership is unresolved/mismatched (fail-closed), (b) the client's **Primary AI key** is missing, or (c) the client's **`DAILY_SPEND_CAP_USD`** hard cap is reached.

---

## 3. Agent Workflows

### Agent 1: Target Company Discovery (`CompanyDiscovery.js`)
Agent 1 sources and qualifies ICP accounts matching target geographies, industries, employee headcount, lookback window (`6 / 12 / 24` months), keywords, and either ESG/Compliance drivers or manual Pain-Point Presets. **Agent 1 never performs Email Verification.**

* **Stage 0 — Pre-Flight & Suppression Gate:** Verifies fail-closed client ownership, checks O(1) budget capacity and the Primary AI key before spending external credits, loads active domain exclusions from `Lists & Settings`, and executes `$0.00` pre-run Search/B2B credit health checks.
* **Stage 1 — Optional B2B Account Sourcing:** Queries `Apollo.io` (`$0.00` search), `Hunter.io` (`$0.00` discover), `People Data Labs` (with pre-fetch budget reservation), `Auto Waterfall`, or `Custom HTTPS`, filtering out existing campaign accounts and suppressed domains immediately.
* **Stage 2 — Optional Search API Trigger & Gap Discovery:** Runs `1–2` Free-Tier-safe `site:` / keyword queries (never `@domain` search operators) to capture recent trigger URLs or fill ICP gaps.
* **Stage 3 — Non-Overlapping AI Evaluation:** Invokes Primary AI (Gemini or OpenAI) once per batch with bounded runtime (`220s` ceiling) and safe JSON fence extraction. Automatically sets `enableWebSearch: false` if the Search API returned live results, or `enableWebSearch: true` as a fallback when Search is `None`, empty, or exhausted.
* **Stage 4 — Persistence & Deduplication:** Merges B2B firmographics, enforces `Discovery Limit` and Scenario B campaign-scoped deduplication (plus parent/subsidiary checks), and writes validated records to `Company Database`, `Company Intelligence`, `Research Evidence`, and `Execution Logs`.

### Agent 2: Capability-Adaptive Persona Mapper (`PersonaMapper.js`)
Agent 2 discovers human decision-makers, scores company/persona fit, and acquires verified work emails across a 5-stage funnel inside a `250s` batch cutoff (`15s` AI buffer):

* **Stage 0 — Capability & Budget Pre-Flight (`$0.00`):** Audits configured client keys (`AI`, `Search API`, `B2B DB`, `Email Verifier`), verifies ownership fail-closed, and validates daily USD budget headroom.
* **Stage 1 — Multi-Source Candidate Discovery:**
  * **Search API:** Runs Free-Tier-safe `site:linkedin.com/in` and `site:domain` queries (extracting published `@domain` clues from snippets).
  * **B2B Discovery:** Uses `Apollo.io` `0`-credit search to detect title/`has_email` matches (unlocking top 1–2 profiles when no Search API is active), or `Hunter.io` domain search when Search is `None` and Apollo is absent.
  * **Non-Overlapping AI Handoff:** Disables AI web search (`enableWebSearch: false`) whenever Stage 1 already found real named candidates; enables Gemini Search Grounding or OpenAI `web_search` when Stage 1 returned none, scoring both Gemini and OpenAI grounded citations as `'High'` evidence.
* **Stage 2 — Anti-Hallucination & Pre-Spend Filtering (`$0.00`):** Drops placeholder role names, strips unverified/search/404 LinkedIn URLs, skips already-mapped companies, deduplicates across LinkedIn/email/`Name + Company`, blocks personal/role-based/suppressed emails, and rejects stale B2B employer mismatches before spending paid enrichment or verification credits.
* **Stages 3 & 4 — Cost-Ordered Contact Waterfall:**
  1. **Pre-Enriched Stage 1 B2B Match:** Reused at `$0` extra cost (skips Verifier if B2B-verified).
  2. **Published Email or Domain-Pattern Memory (`$0.00`) + Active Verifier:** Checks learned domain formats from prior workbook leads first; if `valid`/`catch-all`/`risky`, **skips B2B DB**.
  3. **Optional B2B Contact DB (`Apollo -> Hunter -> PDL` or `Custom HTTPS`):** Used only if Step 2 did not confirm a valid email. Explicitly verified matches (`Apollo verified` / `Hunter valid` or `accept_all`) **skip the Email Verifier**; unverified/PDL matches verify once if a Verifier is active, or hold safely as `risky` / `Needs Review`.
  4. **Pattern Fallback + Verifier:** Tests 1 alternate corporate pattern on healthy-MX domains if the first pattern fails; verified `invalid` addresses are auto-rejected and auto-suppressed into `Lists & Settings`. Without a Verifier, unconfirmed guesses hold safely as `unverified` / `Needs Review` and are never auto-sent.
* **Stage 5 — Persistence & Rescue:** Updates `Company Intelligence`, `Persona Leads`, `Prospect Review Queue`, and `Research Evidence`. Operators can also manually fix emails in the queue and run **`🔎 Verify Selected Prospect Emails`** to rescue and unblock valid rows across both `Prospect Review Queue` and `Persona Leads`.

#### Capability Adaptation Matrix (All 8 Client Tool Stacks)

| Client Tool Stack | Candidate Discovery (Stage 1) | Email Lookup & Verification (Stages 3–4) | Safeguard When Unverified |
| :--- | :--- | :--- | :--- |
| **1. Search + B2B + Verifier** | Search API + Apollo `0`-credit signal | Pattern Memory + Verifier on 2nd+ contacts; B2B DB on 1st (skips Verifier if B2B verified) | Verified `invalid` auto-rejected & suppressed |
| **2. Search + Verifier** *(e.g., Growth Target)* | Search API (`enableWebSearch: false` on hit; AI fallback on empty) | Published / Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **3. Search + B2B** *(No Verifier)* | Search API + AI (`enableWebSearch: false` on hit) | B2B DB (trusts `Apollo verified` / `Hunter valid`) | Non-verified held as `unverified` / `Needs Review` |
| **4. B2B + Verifier** *(No Search)* | Apollo `0`-cr / Hunter Domain Search / AI Grounding | B2B DB (skips Verifier if verified; verifies guessed/PDL once) | Pattern fallback checked via Verifier |
| **5. Search Only** | Search API | Published email or Pattern Match | Held safely as `unverified` / `Needs Review` |
| **6. B2B Only** | Apollo `0`-cr / Hunter Domain Search / AI Grounding | B2B DB (`Apollo verified` / `Hunter valid` ready; PDL/guessed held) | Unverified guesses never auto-approved |
| **7. Verifier Only** | AI Search Grounding + `Research Evidence` | Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **8. AI Only** *(Minimal / Sandbox)* | AI Search Grounding + `Research Evidence` | Pattern Memory / Pattern Match | Held safely as `unverified` / `Needs Review` |

---

## 4. Scoring & Qualification Model

* **Company Opportunity Score (`0–100`):** Weighted across 6 configurable dimensions totaling `100%` (`ESG Reporting Relevance`, `Supply Chain Complexity`, `Sustainability Data Needs`, `Digital Transformation Relevance`, `Business Triggers`, and `Solution Fit`). Companies below `Min Company Score` (`80` default) or flagged `Disqualified - Direct Competitor` are excluded from outreach queuing.
* **Persona Fit Score (`0–100`):** Fixed-weight evaluation (`25%` Decision Authority, `25%` Functional Relevance, `25%` Opportunity Connection, `15%` Recent Activity, `10%` Evidence Quality) filtered by `Minimum Persona Confidence` and `Min Persona Score` (`85` default).
* **Outreach Priority Score (`0–100`) & Triage Tiers:** Blends configurable weights (defaults: `40%` Company Score + `35%` Persona Fit + `25%` Buying Signal) into **Tier 1 (`>= 80`)**, **Tier 2 (`60–79`)**, and **Tier 3 (`< 60`)**. Invalid, role-based, or suppressed contacts are auto-blocked from approval in `Prospect Review Queue`.

---

## 5. Resilience, AI Routing & Financial Controls

* **Multi-Provider AI Routing & Bounded Timeouts:**
  * Supports **Google Gemini** (`Gemini 4` & `3.x` cascade with `temperature` omitted on Gemini 4+) and **OpenAI** (`/v1/responses` across `gpt-4o`, `gpt-4.1`, `o1`/`o3`/`o4`, and `gpt-5` models).
  * Reasoning/no-temperature OpenAI safety omits `temperature` on both `o`-series and `gpt-5*` reasoning models (except `gpt-5-chat*`).
  * Guarded `/v1/responses` → Chat Completions fallback never triggers after timeouts, `HTTP 401/403/429`, quotas, or time-budget errors.
  * All AI, Search, B2B, Verifier, Dispatch, and Deliverability HTTP calls enforce bounded `timeoutSeconds` and batch runtime cutoffs so runs exit cleanly before hitting Apps Script's `360s` limit. *(Exact timeout bounds and fallback rules are detailed in `Master_File_Architecture_Map.md`.)*
* **Optional Service Out-of-Credits Auto-Bypass:** HTTP `402`/quota exhaustion or `0` balance on any Search, B2B DB, or Verifier service activates a run-level circuit breaker, logs `OUT_OF_CREDITS_BYPASS` / `SERVICE_BYPASSED`, dispatches a 6h-cooldown email alert, surfaces an amber warning banner in the Control Panel (`runDiscovery()`, `Persona Mapper`, and `syncDeliverabilityFromSidebar()`), and continues cleanly via fallback.
* **O(1) Daily Spend Ledger & Atomic Pre-Flight Budget Holds:**
  * `ApiTracker.js` maintains an O(1) per-client daily spend ledger (with automatic row-count/day-rollover rebuilds and a zero-drop Script Properties queue on lock contention), plus atomic pre-flight USD reservations placed before paid API calls and released cleanly on pre-fetch failures.
  * Every call (including `Gemini Search Grounding` and `OpenAI Web Search` fees) logs to `API_Usage_Log` tagged `[Client: {Name}]` using 2026 token and unit pricing (`Config.js`).
* **Pre-Save Validation & `$0.00` Dry-Run Audit:** The Control Panel validates endpoints/IDs before saving (`Custom HTTPS` verifier URLs, `Smartlead`/`Instantly` Campaign IDs, `Custom Webhook` URLs, M365 primary mailbox/UPN), displays a live Daily Spend meter, and provides **`🩺 Test Connections & Budget ($0.00 Dry-Run)`** to audit Budget, AI, Search, B2B, Verifier, and Sender without spending credits.

---

## 6. Multi-Client Isolation, Safe Outreach Dispatch & Deliverability Loop

* **Client-First Workspace & True Archival:** Switching `CLIENT / OWNER` in the Control Panel cascades across `ACTIVE CAMPAIGN`, `Agent Settings`, `Campaigns`, `Dashboard` Rollup, and `Email Deliverability`. Setting a client `Inactive` in `Lists & Settings` archives it from active selectors while preserving historical metrics and `EmailEvents`.
* **Safe Outreach Dispatch (`EmailSender.js`):**
  * Supports `Drafts Only` (default safe review) and `Direct Send` across local Workspace `GmailApp` (`Growth Target`), external client Workspaces via standalone `ClientGmailRelay.gs` (`v2.4`), native Microsoft 365 Graph API (`ImmutableId`), and client-scoped Smartlead / Instantly / Custom Webhooks.
  * Uses a leased batch runner + `75s` row dispatch budget + `260s` batch cutoff + pre-dispatch in-flight reservation so overlapping sends or crashes never double-send.
  * Separates definite pre-send rejections (`Draft Failed`) from ambiguous network/post-send timeouts or `5xx` errors—preserving `Send Status`, writing **`DO NOT AUTO-RETRY:`** to `Send Error`, and storing a durable fallback guard.
  * Enforces active campaign scoping, live runtime suppression re-checks, duplicate-send protection, per-client `DAILY_SEND_LIMIT` (`25`/day default), and automatic **CASL / B2B Opt-Out Footer** injection (`CASL_MAILING_ADDRESS` in Script Properties).
* **Closed-Loop Deliverability & Auto-Suppression (`EmailEventsDeliverability.js`):**
  * Logs `Sent` events outside lock contention and runs an hourly + scoped sidebar sync polling Gmail, `ClientGmailRelay.gs` (`v2.4` w/ `inReplyTo` & quote-stripped `bodySnippet`), and Microsoft 365 Graph (`ImmutableId`, `MS_SENDER_EMAIL` fallback, Exchange NDR parsing, `<Message-ID>` normalization, and multi-campaign attribution).
  * Automatically records Draft-to-Sent promotions, Hard/Soft SMTP bounces, replies, and 4-hour delivery confirmations into `EmailEvents`, **auto-suppressing Hard Bounces and Quoted-Thread-Safe Opt-Out Replies** back into `Lists & Settings` and updating Tab 3 (`Email Deliverability`) charts and Control Panel Section 6.

*(See `Master_File_Architecture_Map.md` and `ClientWorkspaceGmailRelay.md` for detailed relay protocols, M365 Graph rules, and chart/event layouts.)*

---

## 7. Quick Operational Playbook

1. **Initial Setup:** Run `authorizeStudioPermissions` once in Apps Script, enable **⏱️ Enable Hourly Deliverability Sync**, and verify **❓ Check Spreadsheet Setup** reports `15 of 15 Tabs Active`.
2. **Client Onboarding & Security:** Add a client via `[ + Add New Client... ]`, store all required `[CLIENT_{NAME}_]*` keys and `CASL_MAILING_ADDRESS` strictly in **Project Settings -> Script Properties**, confirm `"Configured in Script Properties (Protected)"` badges in `Agent Settings`, and ensure Sheet **Editor** access is limited to trusted agency admins.
3. **Configure & `$0.00` Audit:** Select `Client / Owner` -> `Campaign`, configure AI, Search, B2B DB, Verifier, and Sender (`Drafts Only` recommended first), click **`💾 Save Campaign Settings`**, and run **`🩺 Test Connections & Budget ($0.00 Dry-Run)`**.
4. **Discover, Map & Triage:** Run **Step 1: Discover Companies** -> **Step 2: Run Persona Mapper**, then review/approve qualified leads in `Prospect Review Queue` (or rescue manually corrected emails via **🔎 Verify Selected Prospect Emails**).
5. **Dispatch & Monitor:** Stage drafts (**📝 Create Outreach Drafts (Safe Review)**) or send approved emails (**✉️ Send Approved Outreach Emails**), and track live Delivery, Bounce, and Reply performance in **Control Panel Section 6** or Tab 3 (`Email Deliverability`).
6. **End-to-End Sandbox Testing:** Use **🧪 Run Authentic Pilot Pipeline** and **🧹 Clean Up Pilot Test Data** to validate changes end-to-end without leaving test rows in production tabs.