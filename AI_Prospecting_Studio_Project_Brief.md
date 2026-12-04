# AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
## Solution Brief: Targeting, Scoring, Multi-Client Budget Control & Fallback Workflows

**Project:** AI Prospecting Studio + Persona Mapper  
**Version:** 2.0 (Multi-Client Production, B2B Enrichment & Email Deliverability)  
**Repository:** [https://github.com/growthtarget/ai-prospecting-studio](https://github.com/growthtarget/ai-prospecting-studio)  
**Interface & Runtime:** Google Sheets (15 Synchronized Tabs) + Google Apps Script (`V8`)  
**Companion Technical Reference:** `Master_File_Architecture_Map.md`  

---

## 1. Executive Summary

**AI Prospecting Studio + Persona Mapper (v2.0)** is an autonomous, multi-client B2B outbound intelligence, persona discovery, personalized email curation, and deliverability tracking platform built natively inside Google Sheets.

Traditional outbound prospecting breaks down in four predictable ways: **AI hallucinations** (invented executives and 404 LinkedIn links), **wasted enrichment credits** (double-verifying or querying expensive B2B databases blindly before filtering), **brittle single-vendor pipelines** (crashing mid-run when one tool runs out of credits), and **agency credential leakage** (mixing client API keys or sending outreach from the wrong mailbox).

This platform solves all four inside a single governed workspace—operating your agency brand (`Growth Target`) alongside isolated external clients (e.g., `eValuater`) while uniting **Target Company Discovery (Agent 1)**, **Capability-Adaptive Persona Mapping (Agent 2)**, **Weighted Opportunity & Fit Scoring**, **Zero-Fallback Budget & Key Isolation**, **Safe Outreach Dispatch**, and **Closed-Loop Deliverability Analytics**.

---

## 2. How the Tool Solves Key Prospecting Challenges

### Challenge 1: Finding Real, Qualified Target Companies (Without Duplicates or Scope Drift)
* **Strict ICP Filtering:** Agent 1 (`CompanyDiscovery.js`) targets exact combinations of Countries/Regions, Industries, Employee Size ranges, Research Depth, Evidence Lookback Period (`6 / 12 / 24` months), Search Keywords, and either standard ESG/Compliance signals or manual Pain-Point Presets (`Procurement`, `Cybersecurity`, `Enterprise SaaS`, `FinTech`, `HR & People Ops`).
* **Grounded Discovery & Limit Enforcement:** Uses Google Gemini (`Gemini 4` & `3.x` with live Google Search Grounding) or OpenAI (`/v1/responses`), enforces the campaign's `Discovery Limit` (e.g., `10 Companies`), and writes source URLs and extracted snippets into `Research Evidence`.
* **Scenario B Multi-Campaign Deduplication:** Prevents discovering the same company twice within the same campaign while cleanly allowing different campaigns or clients to research the same account independently (`Company Database` Col J = `Campaign ID`).

### Challenge 2: Discovering Real Decision-Makers Across Any Client Tool Stack
Different clients pay for different tools—or none at all. Instead of forcing one rigid toolset, Agent 2 (`PersonaMapper.js`) runs a **Capability-Adaptive 5-Stage Funnel**:
1. **Stage 0 — Capability & Budget Pre-Flight (`$0.00`):** Inspects the client's configured keys (`Search API`, `B2B DB`, `Email Verifier`, `AI Provider`) and daily USD budget cap *before* calling any paid LLM.
2. **Stage 1 — Multi-Source Candidate Discovery:**
   * **If Search API is enabled (`Serper.dev`, `SearchAPI.io`, `SerpApi`, or `Custom HTTPS`):** Runs targeted `site:linkedin.com/in` + `"@domain"` / leadership searches first to retrieve real Google-indexed people and published email format clues.
   * **If Apollo.io is enabled:** Runs Apollo's **0-credit** `mixed_people/api_search` to inspect title matches and `has_email` availability. When no Search API is active, Apollo unlocks the top 1–2 real candidates via `people/match` (`reveal_personal_emails: false`, `reveal_phone_number: false`) *before* the AI prompt so the LLM never invents placeholder names.
   * **If Hunter.io is enabled (with Search = `None` and no Apollo):** Runs `domain-search` (`1` credit) to pull real corporate contacts and the domain's naming pattern—caching returned emails for Stage 3 so zero duplicate credits are spent.
   * **If only AI is active:** Uses Gemini live Google Search Grounding and prior `Research Evidence` snippets.
3. **Stage 2 — Anti-Hallucination & Pre-Spend Filtering (`$0.00`):**
   * Rejects generic role placeholders (e.g., `"VP Procurement"`, `"Sustainability Lead"`, `"Unknown"`) via `isValidRealPersonName_()`.
   * Strips bare `linkedin.com`, `/search/` links, role-fabricated slugs, and ungrounded profile URLs via `sanitizeVerifiedLinkedInUrl_()` (leaving `LinkedIn URL` blank rather than storing a 404).
   * Skips companies already mapped in that campaign and deduplicates personas across LinkedIn URL, Business Email, and `Name + Company` *before* spending paid B2B or verification credits.
   * Cross-checks B2B employer domains/names (`isB2bCompanyMatch_()`) to filter out stale job-change emails, and blocks personal domains (`gmail.com`, etc.), role-based addresses (`info@`, `support@`, `sales@`), and active `Lists & Settings` suppressions.

---

## 3. How the Tool Scores & Evaluates Companies and Prospects

Every qualified company and mapped decision-maker receives transparent, auditable scores saved alongside rationales in `Company Intelligence`, `Persona Leads`, and `Prospect Review Queue`.

### A. Company Opportunity Evaluation (`0–100` Score)
Agent 2 enriches each company across 6 weighted dimensions (configurable in Control Panel Section 3, totaling 100%):
1. **ESG Reporting Relevance** *(default 20%)* — CSRD, GRI, ISSB, or regulatory disclosure drivers
2. **Supply Chain Complexity** *(default 15%–20%)* — Tier-1/Tier-N vendor networks and audit complexity
3. **Sustainability Data Needs** *(default 15%–20%)* — Spreadsheet reliance, Scope 3 tracking gaps, manual follow-ups
4. **Digital Transformation Relevance** *(default 15%)* — ERP/cloud modernization and AI readiness
5. **Business Triggers** *(default 15%–20%)* — Recent leadership changes, expansion, compliance mandates, custom campaign pain points
6. **Solution Fit** *(default 10%–15%)* — Direct alignment with the client's offering (`High`, `Medium`, `Low`, or `Disqualified - Direct Competitor`)

* **Qualification Gate:** Companies scoring below `Min Company Score` (default `80`) or flagged `Disqualified - Direct Competitor` are excluded from persona outreach queuing.
* **Labeling & Rationale:** Converts numeric scores into `High` (`>= 75`), `Medium` (`>= 50`), or `Low` (`< 50`) and records the exact dimension-by-dimension breakdown in `Company Score Rationale`.

### B. Persona Fit Evaluation (`0–100` Score)
Each discovered human decision-maker is scored across 5 fixed persona dimensions:
* **Decision Authority** (`25%`) — Budget/buying influence matching target titles
* **Functional Relevance** (`25%`) — Alignment between their actual role and the campaign focus
* **Opportunity Connection** (`25%`) — Direct link to the company's active business triggers
* **Recent Activity** (`15%`) — Recent talks, publications, posts, or initiatives (`Signal` & `Signal Date`)
* **Evidence Quality** (`10%`) — Grounded citation / Search verification strength

* **Confidence & Threshold Gate:** Personas must pass both `Confidence` (`High` or `Medium`, filtered against `Minimum Persona Confidence`) and `Min Persona Score` (`85` default).

### C. Outreach Priority Score (`0–100`) & Human Triage Tiers
To help reviewers work top leads first inside `Prospect Review Queue`, each staged lead receives an **Outreach Priority Score** blending three configurable weights (UI defaults: **40% Company Score** + **35% Persona Fit** + **25% Buying Signal**, where `Active = 100`, `Relevant = 70`, `Emerging = 40`):
* **Tier 1 (`>= 80`):** Highest-fit accounts + active buying signals + verified contact
* **Tier 2 (`60–79`):** Strong qualified prospects for secondary review
* **Tier 3 (`< 60`):** Lower-urgency leads held for manual review
* **Strict Approval & Manual Rescue Safeguards:** Invalid, role-based, or suppressed contacts are automatically marked `Rejected` / `Suppressed - Not Sent` and blocked from manual approval (`approveSelectedProspect()`). If an operator manually corrects an email in the queue and clicks **`🔎 Verify Selected Prospect Emails`**, valid replacements automatically rescue and unblock the row (`Needs Review` / `Ready for Outreach`) across both `Prospect Review Queue` and `Persona Leads`.

---

## 4. Cost-Ordered Waterfall, Zero Double-Verification & Fallback Workflows

### A. Zero Double-Verification + Cheapest-First Contact Waterfall
After passing `$0.00` syntax, personal-domain, role-prefix, and suppression checks, Stage 3/4 finds and verifies the work email using the **cheapest valid path** without paying twice:

    [Stage 3 Contact Lookup]
       │
       ├── 1. Stage 1 Pre-Enriched B2B Match (already retrieved when Search = None)
       │      └── If B2B verified -> DONE ($0 extra; SKIP Email Verifier!)
       │
       ├── 2. Published Web Email OR Proven Domain-Pattern Memory ($0.00) + Active Verifier (~$0.003-$0.008)
       │      ├── Reads valid patterns learned from prior leads in workbook (flast, first.last, etc.)
       │      └── If Verifier returns 'valid' / 'catch-all' / 'risky' -> DONE (SKIP B2B DB!)
       │
       ├── 3. Optional B2B Contact DB (~$0.02-$0.28) — Only if Step 2 didn't confirm valid
       │      ├── Order: Apollo.io (~$0.02) -> Hunter.io (~$0.025) -> People Data Labs (~$0.28 last resort)
       │      ├── If B2B explicitly verified (Apollo 'verified' / Hunter 'valid' or 'accept_all')
       │      │      -> DONE (Zero Double-Verification: SKIP Email Verifier!)
       │      └── If B2B unverified/guessed (Apollo 'guessed' or PDL match)
       │             -> Verify ONCE via Email Verifier if active, else hold safely as 'risky' + 'Needs Review'
       │
       └── 4. Pattern Fallback + Verifier (+ Smart 1-Retry Alternate Pattern on Healthy MX)
              ├── If Pattern Match returns 'invalid' on healthy-MX domain -> tests 1 alternate corporate pattern
              ├── Verified 'invalid' -> Auto-Rejected & Auto-Suppressed into Lists & Settings
              └── No Verifier active (or exhausted) -> Safely marked 'unverified' + 'Needs Review' (never auto-sent)

### B. How All 8 Client Tool Scenarios Adapt Automatically

| Client Stack Scenario | Candidate Discovery (Stage 1) | Email Lookup & Verification (Stages 3–4) | Safeguard When Unverified |
| :--- | :--- | :--- | :--- |
| **1. Search + B2B + Verifier** *(Full Stack)* | Search API (`site:linkedin.com/in` + `@domain`) + Apollo 0-cr signal | Domain-Pattern Memory + Verifier first on 2nd+ contacts; B2B DB on 1st contact (skips Verifier if B2B verified) | Verified `invalid` auto-rejected & suppressed |
| **2. Search + Verifier** *(e.g., Growth Target)* | Search API + AI Grounding | Published / Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **3. Search + B2B** *(No Verifier)* | Search API + AI Grounding | B2B DB (trusts `Apollo verified` / `Hunter valid`) | Any non-verified fallback held as `unverified` / `Needs Review` |
| **4. B2B + Verifier** *(No Search API)* | Apollo 0-cr Search / Hunter Domain Search / Gemini Grounding | B2B DB match (skips Verifier if verified; verifies guessed/PDL once) | Pattern fallback verified via Verifier |
| **5. Search Only** *(No B2B, No Verifier)* | Search API (`site:linkedin.com/in` + `@domain`) | Public web email or Pattern Match | Held safely as `unverified` + `Needs Review` |
| **6. B2B Only** *(No Search, No Verifier)* | Apollo 0-cr Search / Hunter Domain Search / Gemini Grounding | B2B DB match (`Apollo verified` / `Hunter valid` ready; PDL/guessed held) | Unverified guesses never auto-approved |
| **7. Verifier Only** *(No Search, No B2B)* | Gemini Search Grounding + `Research Evidence` | Pattern Memory + Verifier + 1-retry alternate pattern | Verified `invalid` auto-rejected |
| **8. AI Only** *(Minimal / Sandbox)* | Gemini Search Grounding + `Research Evidence` | Domain-Pattern Memory / Pattern Match | Held safely as `unverified` + `Needs Review` |

### C. Out-of-Credits Auto-Bypass & AI Resiliency Fallbacks (Never Halts!)
* **Optional Service Credit Exhaustion (Search, B2B DB, or Email Verifier):**
  * If any provider returns HTTP `402`, quota exhaustion, or `0` balance mid-run (or has no key configured), the pipeline **never halts**:
    1. **Zero Cross-Client Leakage:** Never falls back to agency or another client's key.
    2. **Run-Level Circuit Breaker:** Marks that specific service exhausted for the remainder of the batch so subsequent companies don't waste time re-hitting an empty quota.
    3. **Automatic Capability Fallback:** Search exhausted -> Apollo 0-credit Search / Gemini Search Grounding; one B2B provider exhausted -> next provider in `Auto Waterfall` or Pattern + Verifier; Verifier exhausted -> B2B verified or safe `unverified` + `Needs Review`.
    4. **3-Way Notification:** Logs `OUT_OF_CREDITS_BYPASS` in `Execution Logs` & `API_Usage_Log`, sends a 6-hour cooldown-protected email alert (`notifyServiceCreditsExhausted_()`), and renders a warning banner in the Control Panel summary.
* **AI Model Resiliency Cascade:**
  * Primary Gemini requests cascade across `gemini-4-hydrogen` / `gemini-3.8-flash` / `gemini-3.6-flash` / `gemini-3.5-flash-lite` / `gemini-2.5-flash` on transient overload, automatically falling back from grounded search to ungrounded JSON on `429` grounding rate limits—while OpenAI (`/v1/responses`) includes a guarded Chat Completions fallback.
* **Intentional Hard Stops (Safety Only):** The pipeline intentionally halts *only* when a client's **Primary AI Key** is missing (cannot execute LLM reasoning) or when a client's **`DAILY_SPEND_CAP_USD`** hard cap is reached.

---

## 5. Multi-Client API Key Isolation & Budget Governance

1. **Zero-Fallback Namespace Isolation:**
   * **`Growth Target` (Local Brand):** Reads only default keys (`GEMINI_API_KEY`, `SERPER_API_KEY`, `ZEROBOUNCE_API_KEY`, etc.) and explicitly ignores all `CLIENT_*` keys.
   * **External Clients (e.g., `eValuater`):** Strictly require `CLIENT_{NAME}_*` Script Properties (`CLIENT_EVALUATER_GEMINI_API_KEY`, `_SERPER_API_KEY`, `_APOLLO_API_KEY`, `_MS_TENANT_ID`, `_GMAIL_RELAY_URL`, etc.) with **zero fallback** to local agency keys or personal Gmail.
   * **True Archival:** Marking a client `Inactive` in `Lists & Settings` hides it from active dropdowns without erasing historical campaign metrics or `EmailEvents`.
2. **Server-Side Encryption & Access Rules:**
   * Raw keys live strictly inside **Apps Script Script Properties**—never in Google Sheets cells (`Agent Settings` shows `"Configured in Script Properties (Protected)"`) and never passed to the browser HTML sidebar.
   * Placeholder strings (`PASTE_`, `Configured in Script Properties`, `Protected`) are rejected at runtime.
   * **Admin Security Rule:** Restrict Google Sheet **Editor** access strictly to trusted agency admins (Editors can view Script Properties via Extensions -> Apps Script), and operate `Growth Target` in a dedicated Chrome Profile signed in **only** with the company Workspace account.
3. **Real-Time Cost Tracking, Hard Caps & `$0.00` Dry-Run Audit:**
   * `ApiTracker.js` logs every LLM, Search, B2B DB, and Verifier call to `API_Usage_Log` tagged `[Client: {ClientName}]` using 2026 token and unit pricing (`Serper $0.001`, `SearchAPI.io $0.004`, `SerpApi $0.015`, `Apollo Search $0.000`, `Apollo Match $0.020`, `Hunter $0.025`, `PDL $0.280`, `ZeroBounce $0.007`, etc.).
   * Enforces per-client `DAILY_SPEND_CAP_USD` (supporting `$0.00` hard pause), monitors low verifier balances (6-hour alert cooldown), displays a live Daily Spend meter in the Control Panel, and provides **`🩺 Test Connections & Budget ($0.00 Dry-Run)`** to verify Budget, AI, Search, B2B DB, Verifier, and Sender before spending any credits.

---

## 6. Safe Outreach Dispatch, Compliance & Deliverability Feedback Loop

* **Client-Scoped Dispatch Channels:** Sends or creates safe drafts (`Drafts Only` default) via local Google Workspace `GmailApp`, external client Google Workspace via `ClientGmailRelay.gs` (`v2.3`), native Microsoft 365 Graph API (`Drafts Only` & `Direct Send`), or client-scoped Smartlead / Instantly / Custom Webhooks—capturing exact message/draft IDs (`Thread / Message ID`).
* **Dispatch & Compliance Guardrails:** Enforces active campaign scoping, duplicate-send protection across `Prospect Review Queue` and `EmailEvents`, per-client `DAILY_SEND_LIMIT` (`25`/day default) with `1.5s` live send pacing, and automatic **CASL / B2B Opt-Out Footer** injection (configurable per client via `[CLIENT_{NAME}_]CASL_MAILING_ADDRESS`).
* **Closed-Loop Deliverability & Auto-Suppression:** Logs `Sent` inline into `EmailEvents` and runs an automated hourly sync (`syncEmailDeliverabilityEvents`) plus scoped sidebar sync (`⚡ Sync Events`) across Gmail, Client Relays, and Microsoft 365 to record **Draft-to-Sent promotions**, **Hard/Soft SMTP Bounces**, **Replies**, and **4-hour no-bounce Delivery confirmations**—automatically suppressing **Hard Bounces** and **Opt-Out / Unsubscribe Replies** back into `Lists & Settings` and updating `Email Deliverability` charts and Section 6 of the Control Panel.

---

## 7. Quick Operational Playbook (Non-Technical Summary)

1. **Setup & Permissions:** Run `authorizeStudioPermissions` once in Apps Script, enable **⏱️ Enable Hourly Deliverability Sync**, and verify **❓ Check Spreadsheet Setup** passes `15 of 15 Tabs Active`.
2. **Client & Key Onboarding:** Add a new client in the Control Panel (`[ + Add New Client... ]`), add only the client's desired `CLIENT_{NAME}_*` keys in **Project Settings -> Script Properties**, and confirm `"Configured in Script Properties (Protected)"` badges appear in `Agent Settings`.
3. **Configure & Audit (`$0.00`):** Select `Client / Owner` -> `Campaign`, pick your **AI**, **Search API**, **B2B DB**, **Email Verifier**, and **Email Sender** (`Drafts Only` first!), click **`💾 Save Campaign Settings`**, and run **`🩺 Test Connections & Budget ($0.00 Dry-Run)`**.
4. **Execute & Triage:** Run **Step 1: Discover Companies** -> **Step 2: Run Persona Mapper** -> review & approve valid leads in `Prospect Review Queue` (or rescue replacements with **🔎 Verify Selected Prospect Emails**).
5. **Dispatch & Monitor:** Create drafts (**📝 Create Outreach Drafts**) or send approved emails (**✉️ Send Approved Outreach Emails**), then monitor live Delivery, Bounce, and Reply rates in **Control Panel Section 6** or Tab 3 (`Email Deliverability`).
6. **Sandbox Testing:** Use **🧪 Run Authentic Pilot Pipeline** and **🧹 Clean Up Pilot Test Data** whenever testing end-to-end changes without polluting production data.