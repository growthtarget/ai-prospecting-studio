# AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
## Project Brief & System Overview

**Project:** AI Prospecting Studio + Persona Mapper  
**Version:** 2.0 (Multi-Client Production, Unified Scoring, Drafts-Only Sequence & Deliverability)  
**Repository:** [https://github.com/growthtarget/ai-prospecting-studio](https://github.com/growthtarget/ai-prospecting-studio)  
**Platform:** Google Sheets + Google Apps Script (`V8`) + Standalone `ClientGmailRelay.gs` (`v2.4`)  
**Reference Guides:**
* **`Master_File_Architecture_Map.md`** — Full module-by-module code map, all 15 Google Sheet tab schemas, Script Property isolation, and end-to-end data-flow diagram.
* **`Outreach_Sequence_Skill.md`** — Master playbook governing Email 1 (evidence-grounded vs. generic campaign email), 3-email Drafts-Only cadence, customer-profile tailoring, and neutral reply evaluation.
* **`ClientWorkspaceGmailRelay.md`** — Setup and upgrade instructions for connecting an external client's own Google Workspace mailbox (`v2.4`).

---

## 1. What the Tool Does

**AI Prospecting Studio + Persona Mapper (v2.0)** is a multi-client B2B outbound prospecting, persona research, email verification, **Drafts-Only** outreach sequencing, and deliverability tracking workspace built directly inside Google Sheets.

From a single sidebar Control Panel and spreadsheet menu, an agency team can manage isolated client workspaces (`Growth Target` plus any number of external clients), discover and score ICP accounts using campaign-configurable weights, map real decision-makers with verified work emails, stage **Email 1, Email 2, and Email 3 strictly as safe drafts** (never auto-sent), and automatically track manual sends, bounces, replies, Out-of-Office pauses, and opt-outs.

---

## 2. Core Design Principles

1. **Truth-First Grounding (Zero Boilerplate & Cited Evidence):** Companies, decision-makers, and LinkedIn profiles must be backed by live B2B records, Search API results, or grounded AI citations. Missing facts output `'Not found'`—never generic ESG boilerplate or copied campaign targeting text. Emails cite verified evidence when present and switch cleanly to a generic campaign email when no usable company-specific evidence exists.
2. **One Unified Company Scoring Model:** Every campaign configures its own **`Manual Business Needs & Triggers`** text (including a consolidated **`ESG Data Management and Reporting`** preset) and two percentage weights—**`Business Need Fit (%)`** (default **`60%`**) and **`ICP Fit (%)`** (default **`40%`**), validated to be `0–100` and total **`100%`**. Both Company Discovery and Persona Mapper calculate the final `0–100` score in JavaScript using one shared formula (`((Business Need Fit × W_bn) + (ICP Fit × W_icp)) / 100`).
3. **Drafts-Only Safety Across All 3 Emails:** Email 1, Email 2, and Email 3 are **always drafted (`Drafts Only`) for human review and manual sending**—never auto-sent. Optional **Auto Mode (`AutoPipeline.js`)** auto-approves high-confidence Green records into safe Gmail/M365 Drafts while isolating Yellow edge cases for human check.
4. **Neutral Reply Evaluation (No Premature "Sales Qualified" Tag):** Deliverability sync classifies replies according to `Outreach_Sequence_Skill.md`: Out-of-Office auto-replies pause the sequence without alerting; soft declines close quietly; opt-outs and hard bounces auto-suppress; human replies, deferrals, and referrals stop the sequence and send a neutral digest email so you evaluate interest level manually.
5. **Non-Overlapping Capability Handoffs & Zero Double-Verification:** External Search APIs and B2B databases turn off redundant AI web search on hit; email discovery prioritizes `$0.00` domain-pattern memory and B2B verification flags before paying for SMTP checks; dispatch reads stored queue verification cells (90-day TTL) instead of re-billing the Email Verifier API.
6. **Fail-Closed Multi-Client Isolation & Bounded Reliability:** Agency (`Growth Target`) and external clients are strictly isolated across API credentials, spend caps, suppression scopes, mailbox polling, and sheet filters—with zero cross-client fallback. `Inactive` clients and `Paused` / `Completed` campaigns block operational runners, malformed `Campaign Config JSON` fails closed, and exhausted (`0` credits / `402`) or unauthorized (`401`/`403`) optional services circuit-break cleanly with 6-hour cooldown email alerts.

---

## 3. API Provider Architecture (5 Pluggable Layers)

| Provider Layer | Supported Options | How the System Uses It |
| :--- | :--- | :--- |
| **1. Primary AI** *(Required)* | **Google Gemini** (`Gemini 4` & `3.x` cascade; default `gemini-3.8-flash`), **OpenAI** (`gpt-4o`, `4.1`, `o`-series) | Evaluates two-component company scores, extracts evidence-backed triggers, maps personas, drafts Email 1, runs optional 1-pass Auto-Mode QA Critic, and supplies Search Grounding / Web Search when external search is absent or empty. |
| **2. Search API** *(Optional)* | **Serper.dev**, **SearchAPI.io**, **SerpApi**, **Custom HTTPS**, or **None (AI Grounding Only)** | Finds trigger evidence, LinkedIn profiles, leadership pages, and `@domain` email clues—turning off redundant AI web search on hit. |
| **3. B2B Database** *(Optional)* | **Apollo.io**, **Hunter.io**, **People Data Labs**, **Auto Waterfall (`Apollo -> Hunter -> PDL`)**, **Custom HTTPS**, or **None** | Sources real ICP companies (`Apollo` / `Hunter` `$0.00` before `PDL`) and enriches work emails (trusting `Apollo verified` / `Hunter valid` without re-verifying). |
| **4. Email Verifier** *(Optional)* | **ZeroBounce**, **MillionVerifier**, **NeverBounce**, **Custom HTTPS**, or **None** | Verifies pattern-matched or unverified emails once before outreach. Verified `invalid` addresses are auto-rejected and suppressed; without a verifier, guesses hold safely as `unverified`. |
| **5. Email Dispatch & Tracking** | **Workspace Gmail** (`Drafts Only` / `Direct Send` — local or `ClientGmailRelay.gs v2.4`), **Microsoft 365** (`Drafts Only` / `Direct Send`), **Smartlead**, **Instantly**, **Custom Webhook** | Stages safe drafts (or handles manual-confirmed direct send / sequencer push) with CASL opt-out footers, then polls for manual sends, deliveries, bounces, replies, OOO auto-replies, and opt-outs. |

### Cost & Safety Guardrails
* **`$0.00` Dry-Run Audit:** Control Panel tests Budget, AI (`/models`), Search API, B2B DB, Verifier, and Sender readiness read-only before spending credits.
* **O(1) Daily Spend Ledger & Atomic Pre-Flight Holds:** Tracks daily USD spend per client in Script Properties (`DAILY_SPEND_CAP_USD`) with pre-flight reservations placed before every paid call.
* **Operational Locks & Fast-Fail Auth:** `assertCampaignRunnable_()` blocks `Inactive` clients and `Paused` / `Completed` / `Archived` / `Inactive` campaigns everywhere (`Draft` allows setup, Discovery, Mapping, Verification, and Safe Drafts while blocking Auto Mode & Live Direct Send). Header-only Gemini auth (`x-goog-api-key`) fast-fails `401` and non-grounding `403`; Search/B2B/Verifier `401`/`403` and `402`/quota errors auto-bypass with redacted 6-hour email alerts.

---

## 4. End-to-End Pipeline Workflow

### Step 1 — Agent 1: Target Company Discovery (`CompanyDiscovery.js`)
* **Pre-Flight:** Validates `Campaign Config JSON` fail-closed, enforces operational status & client ownership, checks budget cap and AI key presence, loads client-scoped domain suppressions, and runs `$0.00` Search/B2B credit checks.
* **Sourcing & Evaluation:** Batches up to `25` net-new non-`Disqualified` accounts per run using Apollo (`$0.00` w/ keyword-drop retry), Hunter (`$0.00`), PDL (`$0.100`/rec), Search API, and Primary AI (web search OFF on search hit).
* **Unified `60/40` JS Scoring & Clean `16`-Col Staging:** AI returns independent **`businessNeedFitScore`** (`0–100`, evidence-supported vs. `Manual Business Needs & Triggers`; `0–35` when no company-specific evidence exists), **`icpFitScore`** (`0–100`, geography/industry/size), **`isDirectCompetitor`**, and evidence-backed **`Business Triggers`** (`'Not found'` when absent). JavaScript calculates the weighted final score, records the exact breakdown in `Company Score Rationale`, enforces headcount + Policy 2 Country/Industry gates + evidence binding, keeps `Verification Status` (evidence check) separate from `Human Review Status = 'Pending'` (Option 2A), and writes `Company Database` (`11` cols), **`Company Intelligence` (`16` cols)**, and `Research Evidence` (`9` cols).

### Step 2 — Company Review Gate (Manual or Optional Auto-Triage)
* **Manual Mode *(Default)*:** Operators approve companies via **🏢 Approve Selected Companies** (or `Human Review Status = "Accepted"`), logging `MANUAL_COMPANY_TRIAGE`. Agent 2 requires **both** `Company Database.Status = "Qualified"` **and** `Company Intelligence.Human Review Status = "Accepted"`.
* **Auto Mode (`AutoPipeline.js`, requires `Active`):** Classifies `Pending` rows via deterministic rules (+ optional 1-pass AI Company Critic): **🟢 Green** → `Accepted`, **🟡 Yellow** → stays `Pending`, **🔴 Red** (disqualified, `isDirectCompetitor`, `'Disqualified - Direct Competitor'`, or low score) → `Rejected`. Releases `0`-valid-contact dead-end slots at run completion at `$0.00` extra token spend.

### Step 3 — Agent 2: Persona Mapping, Email 1 Skill & Waterfall (`PersonaMapper.js` + `PersonaEnrichment.js`)
* **Gating & Caching:** Reuses Step 1's score (`skipCompanyScoring: true`) or falls back to the exact same shared JS scorer; applies `30`-day `0 Personas` cooldown (1 retry then `Stopped after retry`), `Failed Run` retry, full-name `>= 2`-letter filter (rejecting initials like `"Liv C."`), `6`-hour Stage-1 retry cache, and ranked-fit `1–5` cap before enrichment.
* **Cheapest-First Email Waterfall:** Domain-Pattern Memory / Published Email + Verifier → B2B DB (`Apollo -> Hunter -> PDL`, skipping Verifier if B2B-verified) → Pattern fallback + 1-retry alternate. Verified `invalid` addresses auto-reject & suppress into 6-col `Lists & Settings`; unverified guesses hold safely as `unverified` / `Needs Review`.
* **Email 1 Skill (`Outreach_Sequence_Skill.md` Path A vs. Path B):**
  * **Path A (Usable Cited Evidence Exists):** Writes an evidence-grounded subject, `Personalized Hook`, body, and campaign CTA tailored to `Persona Type`, `Title`, `Industry`, and `Company Size`.
  * **Path B (No Usable Evidence Exists):** Clears `Personalized Hook` and generates a clean generic campaign email strictly from `Manual Business Needs & Triggers`, `Campaign Focus`, and `Campaign Email CTA`—zero invented triggers.
* **Queue Staging (`54` Cols `A:BB`):** Writes `Prospect Review Queue` including `AW:AX` provenance and initializes sequence columns **`AY:BB`** (`Sequence Step = 0`, `Sequence Status = 'Draft Only (Awaiting Email 1)'` for compliant rows).

### Step 4 — Safe Outreach Drafting & 3-Email Follow-Up Sequence (`EmailSender.js` + `EmailDispatchers.js`)
* **Drafts-Only Policy (Email 1, Email 2 & Email 3):** Clicking **📝 Create Outreach Drafts (Safe Review)** (`createGmailDraftsForApprovedProspects()`) handles **both**:
  1. **Email 1 Drafts:** Queued, approved, verified (`<90` days) active-campaign rows—enforcing `90s` batch lease, pre-send reservations, ambiguous-error `DO NOT AUTO-RETRY:` guards, client-scoped suppressions, and CASL opt-out footers.
  2. **Due Email 2 & Email 3 Follow-Up Drafts *(Gmail & Microsoft 365)*:** Automatically drafts **Email 2** (`+5` business days after Email 1 `Sent`, `60–90` words) or **Email 3** (`+7` business days after Email 2 `Sent`, `45–70` words) using **`Re: <Email 1 Subject>`** and `$0.00` Skill-aligned copy **only** when `Send Status === 'Sent'`, `Sequence Step` is `1` or `2`, `Sequence Status` is `Active (Next Due)` or `Paused (Out of Office)`, `Next Follow-Up Due <= today`, and suppression + 90-day verification checks pass. Hardcodes **`Drafts Only`**—never auto-sends—and sends 1 reminder email when follow-up draft(s) are ready.
* **Manual Direct Send:** `✉️ Send Approved Outreach Emails` remains strictly a manual menu button requiring explicit **YES** confirmation, only touches `Queued` Email 1 rows, and enforces `DAILY_SEND_LIMIT` (`25`/day default).

### Step 5 — Closed-Loop Deliverability, Reply Evaluation & Sequence Sync (`EmailEventsDeliverability.js`)
* Polls local Gmail, external `ClientGmailRelay.gs` (`v2.4`, paginated), and Microsoft 365 Graph under a 6-minute lease outside `ScriptLock` (`20s–30s` timeouts, `250s` poll cutoff, `2h` resume cursors), skipping `Inactive` clients and empty non-active campaigns.
* **Sequence & Reply Updates (`Prospect Review Queue` `AY:BB`):**
  * **Manual Draft Sent:** Promotes `Send Status` to `Sent`, advances `Sequence Step` (`0 → 1 → 2 → 3`), sets `Active (Next Due)` + `Next Follow-Up Due` (`+5` / `+7` business days) or `Completed (3/3 Sent)`.
  * **Out-of-Office / Automatic Reply:** Sets **`Paused (Out of Office)`**, pushes `Next Follow-Up Due` to the later of existing due date or return date `+2` business days (`+7` days fallback); **no takeover alert**.
  * **Opt-Out / Unsubscribe or Hard Bounce:** Stops sequence (`Suppressed - Opt-Out` / `Suppressed - Hard Bounce`), clears due date, and auto-suppresses into client-scoped `Lists & Settings`.
  * **Soft Decline:** Stops sequence (`Closed — Not Interested`); no escalation alert.
  * **Human Reply / Deferral / Referral:** Stops sequence (`Stopped — Replied (Action Needed)` / `Stopped — Deferred` / `Stopped — Referral` — **never** `"Sales Qualified"`), clears due date, and sends **1 neutral digest email per client** outside `ScriptLock`.
* **Reporting & Reconciliation:** Keeps `EmailEvents.event_type = 'Replied'` intact so unbounded `Email Deliverability` KPIs, 3 charts, and **Count Reconciliation (`Rows 82–89`, `D89 = RECONCILED`)** stay exact.

---

## 5. Multi-Client Security & Governance

* **Server-Side Script Properties Only:** API keys, relay secrets, Microsoft Entra credentials, and CASL mailing addresses live exclusively in **Script Properties**—never in sheet cells, `UserProperties`, or sidebar HTML. Gemini passes keys via `x-goog-api-key` header only, and logs/alerts redact secret fragments automatically.
* **External Client Separation & Archival:** External clients strictly require `CLIENT_{NAME}_*` keys (and standalone `ClientGmailRelay.gs v2.4` for Gmail) with zero local fallback. Setting a client `Inactive` in `Lists & Settings` hides it from active selectors, cancels Auto triggers, and blocks all runners and live mailbox polling while preserving `Campaigns` history.
* **Admin Hygiene:** Restrict spreadsheet **Editor** access strictly to trusted admins (Sheet Editors can inspect Script Properties) and use a dedicated Chrome Profile signed in only with the agency Workspace account when operating `Growth Target`.

---

## 6. Quick Operational Playbook & Verification Suites

### Day-to-Day Operator Playbook
1. **Setup / After Updates:** Run `authorizeStudioPermissions`, enable **⏱️ Enable Hourly Deliverability Sync**, and run `setupAllSheetsAndDropdowns` when schema updates occur (verify 15 tabs via **❓ Check Spreadsheet Setup**).
2. **Configure Campaign:** Select `Client / Owner` → `Campaign`, set **`Manual Business Needs & Triggers`** (pick **`ESG Data Management and Reporting`** or another preset, or type custom needs), confirm **`Business Need Fit (%)`** (`60`) and **`ICP Fit (%)`** (`40`) total `100%`, configure AI/Search/B2B/Verifier/Sender + optional **Campaign Email CTA**, click **💾 Save Campaign Settings**, and run **🩺 Test Connections & Budget ($0.00 Dry-Run)**.
3. **Discover, Review & Map:** Run **Step 1: Discover Companies** → approve accounts (`Human Review Status = "Accepted"`) → run **Step 2: Run Persona Mapper** (or run **⚡ Auto Pipeline** on `Active` campaigns to reach safe Email 1 drafts in one flow).
4. **Review, Draft & Send Manually:** Approve verified leads in `Prospect Review Queue`, run **📝 Create Outreach Drafts (Safe Review)** (creates Email 1 drafts **plus** any due Email 2 / Email 3 follow-up drafts), and send drafts manually from your mailbox.
5. **Sync & Respond:** Hourly sync (or **🔄 Sync Email Deliverability Events**) updates **`AY:BB`** (`Sequence Step`, `Sequence Status`, `Next Follow-Up Due`, `Reply / Sequence Note`), pauses Out-of-Office auto-replies, suppresses bounces/opt-outs, emails you neutral digests on human replies/referrals/deferrals, and maintains **`RECONCILED`** status on **`Email Deliverability`**.

### Testing & Verification Suites
* **Offline Verification Suite (`ResearchChecks.js`):** Run `runOfflineSampleChecks()` to execute **`156` offline checks** (`$0.00` API spend) covering grounding parsing, cleaned `16`/`30`/`54`-col schemas, `60/40` weight validation, shared JS scoring, Email 1 Path A/B fallback, evidence binding, geo/industry/size gates, signal dates, candidate validation, provider bypasses, batch upsert caching, `AutoPipeline` Green/Yellow/Red rules, reply classification (incl. OOO & quoted-footer safety), business-day math, and follow-up draft copy.
* **Beyond-1,000-Row Deliverability Test (`EmailEventsDeliverability.js`):** Run `testDeliverabilityBeyondRow1000()` to verify unbounded formulas and `RECONCILED` status past row `1,000` (auto-cleans fixture afterward).
* **Pilot Sandbox (`PilotSandboxRunner.js`):** *Pending schema update* — update `PilotSandboxRunner.js` to match the cleaned `16`-col `Company Intelligence`, `30`-col `Persona Mapper Settings`, `31`-param `Campaign Configuration`, and `54`-col `Prospect Review Queue` before running `runPilotOnRealSheets()` again.

---

*For complete module-level details, column lists, and data-flow diagrams, refer to **`Master_File_Architecture_Map.md`** and **`Outreach_Sequence_Skill.md`**.*