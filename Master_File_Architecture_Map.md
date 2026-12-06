# AI Prospecting Studio + Persona Mapper (v2.0) — Master File & Architecture Map

## 1. Core Navigation, UI & State Management

### `Code.js` (Core, Multi-Client Isolation & Native Filter Engine)
* **Role:** Manages the Google Sheets top menu (`onOpen()`, including `'🔎 Verify Selected Prospect Emails'`, `'📝 Create Outreach Drafts (Safe Review)'`, `'✉️ Send Approved Outreach Emails'`, `'📊 Open Email Deliverability'`, `'🔄 Sync Email Deliverability Events'`, and `'⏱️ Enable Hourly Deliverability Sync'`), `onEdit()` bi-directional sync (`Dashboard` status/ID, `Campaigns` Col B Name & Col D Status cross-tab propagation, `Prospect Review Queue` `Review Status` sync to `Persona Leads` Col S, `Email Deliverability` smart filter reset on `B3` change, & `Lists & Settings` auto-sorting), active campaign state (`getStudioActiveCampaignId_()`), and the complete **Multi-Client Isolation & Native View Filter Engine**.
* **Client Credential Isolation (Fail-Closed & Script Properties Only):** Implements `resolveClientScopedSecret_()`, `resolveCampaignClientName_()`, `isLocalAgencyClient_()`, `normalizeClientPropertyPrefix_()`, and `isStudioValidSecretValue_()` (rejecting placeholders like `PASTE_`, `Configured in Script Properties`, `Protected`) to enforce zero-fallback `CLIENT_{NAME}_*` Script Property isolation for external clients while restricting `"Growth Target"` to local default keys. Never defaults unresolved Campaign IDs or owners to `Growth Target` and never reads credentials from `UserProperties` or sheet cells.
* **Client Workspace Management:** Implements `addClientAccountToSettings()`, `getRegisteredClientsList_()`, `getInactiveClientsList_()`, and `filterAgentSettingsForClientWorkspace()` (allowing instant workspace filtering and auto-suggested IDs even for 0-campaign clients), while refreshing `Email Deliverability` filter dropdowns (`refreshDeliverabilityFilterDropdowns_()`).
* **Multi-Tab Native View Filter Engine:**
  * `filterOperationalSheetsByCampaign_()`: Auto-filters `Prospect Review Queue`, `Persona Leads`, `Company Intelligence`, `Company Database`, `Research Evidence`, `Execution Logs`, `API_Usage_Log`, `Persona Mapper Settings`, and `EmailEvents` by the Active **Campaign ID**.
  * `filterCampaignsSheetByClient_()` & `filterDashboardRollupByClient_()`: Auto-filters `Campaigns` (Col C) and `Dashboard` → `Campaign Performance Rollup` (dynamically located via `findDashboardRollupLayout_()`, Row 18+ Col C) by the Selected **Client / Owner**.
* **Multi-Row Triage & Guards:** `updateSelectedProspectStatus()` uses `getActiveRangeList()` (skipping hidden/filtered rows), enforces the **Suppressed / Invalid Approval Guard** (`getProspectApprovalBlockReason_()`), and syncs `Review Status` back to `Persona Leads` Col S (`syncQueueReviewStatusToPersonaLeads_()`).
* **Campaign State Sync & Health Audit:** `selectAndActivateCampaign()` and `studioDirectSaveCampaignPipeline()` sync the locked 38-row `Campaign Configuration`, 28-column `Campaigns` (storing extended fields `searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, `senderEmail`, `replyToEmail`, and `presetNeed` safely inside Col AA `Campaign Config JSON` via `readCampaignExtendedJson_()`), 39-column `Persona Mapper Settings`, and 4-column `Dashboard` KPIs (Rows 4–16 including client-scoped AI, Email Verifier, Search API, and B2B DB connection status, plus `Draft Created` / `Sent` counting). `runStudioSpreadsheetAudit()` verifies all **15 of 15 Tabs** (13 Core + 2 Deliverability), hourly sync trigger status, local & client-isolated keys, and active Search API / B2B DB configuration; `authorizeStudioPermissions()` verifies full Gmail read/search/compose and trigger permissions.

### `SheetSetup.js` (Interface, Registry & Validation Formatter)
* **Role:** Initializes and formats all **15 tabs** (13 core tabs + `EmailEvents` and `Email Deliverability`) with high-contrast styling (`#174ea6` on `#e8f0fe`), freezes header rows, preserves the locked 38 `Campaign Configuration` parameters and 28 `Campaigns` columns, and enforces plain number formats (`0` / `0.00`) on numeric limits, scores, and caps to prevent 1900 date conversions.
* **Dashboard & Execution Logs Self-Healing:**
  * `syncDashboardStandardLabels_()` safely removes active filters, clears any accidental blank KPI rows above `Campaign Performance Rollup`, never confuses KPI Row 5 (`Campaign ID`) with the Rollup table, upgrades legacy labels (`Outreach Drafts Created`, `Search API Configured`), and ensures Row 14 (`Email Verifier Configured`), Row 15 (`Search API Configured`), and Row 16 (`B2B Contact DB Configured`) sit cleanly above Row 17 (`Campaign Performance Rollup`).
  * Heals Tab 14 (`Execution Logs`) onto its canonical 6-column `A:F` schema (`Timestamp`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`).
* **Queue Tracking Extensions:** Appends trailing tracking columns `AT` (`Dispatch Mode`), `AU` (`Thread / Message ID`, `@` plain text), and `AV` (`Draft Created At`) to `Prospect Review Queue` (`48` total columns `A:AV`) without shifting base columns `A:AS`.
* **Email Provider Validation Sync:** Applies the 9 validated `EMAIL_SENDER_PROVIDER` / `DISPATCH_MODE` options (`Workspace Gmail (Drafts Only)`, `Workspace Gmail (Direct Send)`, `Google Workspace (Drafts Only)`, `Google Workspace (Direct Send)`, `Microsoft 365 (Drafts Only)`, `Microsoft 365 (Direct Send)`, `Smartlead`, `Instantly`, `Custom Webhook`) to `Campaign Configuration` (Rows 23–24), `Campaigns` (Col V), and `Prospect Review Queue` (`Dispatch Mode` Col AT).
* **Tab 15 (`Lists & Settings`) Registry Engine:**
  * `sortListsAndSettingsTab_()` pins all `Client - Account` rows at the top (`Growth Target` #1, Active clients A–Z, Inactive archived clients A–Z), followed by Whitelist and Suppression rules.
  * `refreshClientDropdownValidations_()` dynamically binds active `Client - Account` entries to `Campaign Configuration` (Row 4), `Campaigns` (Col C), and `Email Deliverability` (`B3` / `D3`).
  * `getInactiveClientsFromSettings_()` enables true client archival without deleting historical `Campaigns` rows.
* **Tab 13 (`Agent Settings`) Security Vault & Auto-Filter:** Pre-populates `Growth Target` local defaults (24 rows) plus auto-generated `"Client: {Name}"` blocks (21 rows per active external client) covering AI, Search APIs (`SERPER_API_KEY`, `SEARCHAPI_API_KEY`, `SERPAPI_API_KEY`, `CUSTOM_SEARCH_API_KEY`), B2B Contact DBs (`APOLLO_API_KEY`, `HUNTER_API_KEY`, `PDL_API_KEY`, `CUSTOM_B2B_API_KEY`), Verifiers, Sequencers, Google Workspace Relay, Microsoft 365 (`MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET`), and editable per-client guardrails (`DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, `DAILY_SEND_LIMIT`)—displaying `"Configured in Script Properties (Protected)"` badges and filtering via `filterAgentSettingsByClient_()`.

### `ControlPanel.html` (Client-First Sidebar UI)
* **Role:** Interactive Google Sheets sidebar (`380px`) driving campaign creation, configuration, `$0.00` connection auditing, agent triggers, client workspace switching, and live deliverability inspection.
* **Client-First Cascading Workspace:** `CLIENT / OWNER` acts as the primary workspace switcher—filtering `ACTIVE CAMPAIGN` strictly to the selected client's campaigns (preventing cross-client overwrites), excluding `Inactive` archived clients, and supporting inline `[ + Add New Client... ]` creation.
* **0-Campaign Instant Workspace, Busy Locks & Warning Banners:** Auto-filters `Agent Settings`, `Campaigns`, `Dashboard` Rollup, and `Email Deliverability` when switching to a 0-campaign client and auto-suggests unique IDs/names (e.g., `PA-001` / `Pilot Acme - Campaign 1`); includes true dropdown + custom inputs for Target Countries, Target Industries, and Company Size; sticky pain-point presets; AI Provider–filtered Gemini 4 / 3.x & OpenAI model dropdowns (including clearer OpenAI Web Search model hints); busy concurrency locks (`setPipelineBusy_()`); and amber `warn` banner styling across Step 1 (`runDiscovery()`), Step 2 (`Persona Mapper` bypassed/out-of-credits warnings), and Deliverability (`syncDeliverabilityFromSidebar()` `hasWarnings`).
* **Section 5 (`Search, B2B DB, Verifier & Sender`) & Pre-Save Validations:**
  * **Search API Provider:** `None (AI Grounding Only)`, `Serper.dev (Google Search)`, `SearchAPI.io (Google Search)`, `SerpApi (Google Search)`, and `Custom HTTPS` (w/ HTTPS endpoint box).
  * **B2B Database Provider:** `None`, `Apollo.io`, `Hunter.io`, `People Data Labs`, `Auto Waterfall (Apollo -> Hunter -> PDL)`, and `Custom HTTPS` (w/ HTTPS endpoint box).
  * **Email Verification & Dispatch Channel:** Dynamic client-scoped Script Property hints, dedicated `Sender Email` / `Reply-To Email` fields saved in `Campaign Config JSON`, and pre-save validation for Microsoft 365 primary mailbox/UPN, `Custom HTTPS` verifier endpoints, `Smartlead`/`Instantly` Campaign IDs, and `Custom Webhook` URLs.
* **Live Budget Meter & `$0.00` Audit:** Displays live daily spend vs. client cap (`getClientBudgetSnapshot()`) and runs **`🩺 Test Connections & Budget ($0.00 Dry-Run)`** auditing Budget, AI, Search API, B2B DB (w/ Auto Waterfall), Verifier, and Sender without spending credits or exposing raw secrets.
* **Section 6 (`Email Deliverability Snapshot`):** Read-only metrics grid querying `EmailEvents` via `queryEmailDeliverabilityMetrics(clientFilter, campaignFilter)` directly from active filters (with scope switcher: `Match Control Panel Filters`, `All Campaigns for Selected Client`, or `Agency-Wide`), plus **`🔄 Refresh Stats`**, client/campaign-scoped **`⚡ Sync Events`** (`syncEmailDeliverabilityFromSidebar()` surfacing `hasWarnings` cleanly), and **`📊 Open Email Deliverability Tab`**.

### `Config.js` (Canonical Schema & App Definitions)
* **Role:** Holds frozen `APP_CONFIG` containing model defaults, property key constants & endpoints for Search APIs (`Serper.dev`, `SearchAPI.io`, `SerpApi`, `Custom Search`) and B2B Company/Contact DBs (`Apollo.io` `/mixed_companies/search`, `/organizations/enrich`, `/mixed_people/api_search`, `/people/match`; `Hunter.io` `/discover`, `/companies/find`, `/email-finder`, `/domain-search`, `/email-verifier`; `People Data Labs` `/v5/company/search`, `/v5/company/enrich`, `/v5/company/clean`, `/v5/person/enrich`; `Custom B2B`), canonical provider option lists (`searchProviders`, `b2bDbProviders`, `b2bAutoWaterfallOrder`), guardrail defaults (`defaultApiReservationUsd: 0.30`), 2026 LLM pricing (including Gemini 4/3.x + OpenAI `o3`, `gpt-5` family, `gpt-6` family, and `OpenAI Web Search` `$0.010`) + Search + B2B (`Apollo Company Search $0.000`, `Hunter Discover $0.000`, `PDL Company $0.100`, `People Data Labs $0.280`, etc.) + Verifier + `'Gemini Search Grounding'` (`$0.014` per query) pricing rates in `APP_CONFIG.guardrails.pricing`, and the 15 `sheetDefinitions` header schemas.

### `appsscript.json` (Apps Script Manifest & OAuth Scopes)
* **Role:** Defines V8 runtime, `America/Vancouver` timezone, Stackdriver logging, and required OAuth scopes: `spreadsheets.currentonly`, `script.container.ui`, `script.external_request`, `script.scriptapp` (hourly trigger management), `gmail.send`, `gmail.compose`, and `https://mail.google.com/` (local Gmail draft promotion, DSN bounce parsing, `Message-ID` header capture, and reply polling).

---

## 2. AI Engine & Multi-Provider Routing Layer

### `AIProvider.js` (Universal AI Router)
* **Role:** Dispatches Agent 1 and Agent 2 requests dynamically to Gemini or OpenAI using campaign-level `clientName`, `campaignId`, and `spreadsheet` context, forwarding `maxOutputTokens`, `timeoutSeconds`, and `deadlineMs` with structured JSON extraction and citation collection.
* **Resilient Routing & Guarded Fallback:** Stops `/v1/responses` → Chat Completions fallback on timeouts, `HTTP 401/403/429`, quotas, and time-budget errors (preventing redundant retries or execution hangs), while keeping its standalone Chat Completions fallback hardened with bounded timeouts, `gpt-5` / `o`-series `temperature` omission, JSON-instruction safety, and `web_search_call` URL extraction.

### `GeminiProvider.js` (Google Gemini Engine & Resiliency Cascade)
* **Role:** Connects to the Google Generative Language API (`v1beta`) using strictly client-scoped `GEMINI_API_KEY` (`CLIENT_{NAME}_GEMINI_API_KEY` for external clients, default key for `Growth Target`).
* **Gemini 4 & 3.x Support, Bounded HTTP Timeouts & Resiliency:** Supports Gemini 4 (`gemini-4-hydrogen`, `gemini-4-neon`, `gemini-4-argon`, `gemini-4-carbon`) and Gemini 3.x (`gemini-3.8-flash`, `gemini-3.6-flash`, `gemini-3.5-flash-lite`, `gemini-2.5-flash` fallback cascade), omitting `temperature` on Gemini 4+, using `64K`/`32K` `maxOutputTokens`, `thinkingLevel: 'low'` + `thoughts`/`toolUse` token logging, live Google Search Grounding (`google_search: {}`) with fallback grounding retention, non-poisoning RPM `429` handling, and prose `[1]` JSON parsing fixes. Enforces bounded `timeoutSeconds` (`45s` Search Grounding / `40s` Standard JSON, clamped against remaining `MAX_ELAPSED_MS` `220s` runtime) on `UrlFetchApp.fetch()` so slow/stalled models fail fast and cascade cleanly instead of hitting Apps Script's 360s execution wall.
* **Per-Request Budget Reservations & Grounding Billing:** Executes atomic pre-flight budget reservations inside `executeGeminiFetch_()` (`estimateGeminiRequestReserveUsd_()` using `Math.ceil(promptChars / 2)` + `maxOutputTokens` + 5-query `$0.070` grounding fee buffer when `enableGroundingTool` is enabled), forwards `groundingQueries: searchQueriesCount` and `reservationId` into `logApiUsage_()`, logs `200 OK` JSON `PARSE_ERROR` and timeout errors, and releases holds cleanly via `releaseApiBudgetReservation_()` on pre-fetch failures.

### `OpenAIProvider.js` (OpenAI Engine & `/v1/responses` Router)
* **Role:** Handles OpenAI requests (supporting `gpt-4o`, `gpt-4o-mini`, `gpt-4.1`, `gpt-4.1-mini`, `o1-mini`, `o3`, `o4-mini`, `gpt-5` family, etc.) via `/v1/responses` and guarded `/v1/chat/completions` fallback using strictly client-scoped `OPENAI_API_KEY` (`CLIENT_{NAME}_OPENAI_API_KEY` for external clients).
* **Bounded HTTP Timeouts & Reasoning Model Safety:** Enforces bounded `timeoutSeconds` (`45s` standard / `60s` `web_search` & reasoning, clamped `[15s, 90s]` + `deadlineMs` clamping before budget holds) on `/v1/responses` and `/v1/chat/completions`, and uses `isOpenAiReasoningOrNoTempModel_()` to omit `temperature` on both `o`-series and `gpt-5*` reasoning models (except `gpt-5-chat*`).
* **Output Ceilings & Pre-Flight Reservations:** Enforces `max_output_tokens` (`/v1/responses`) and `max_completion_tokens` (`/v1/chat/completions`) via `resolveOpenAiMaxOutputTokens_()` (default `16384`, cap `32768`), aligns `estimateOpenAiRequestReserveUsd_()` (`Math.ceil(promptChars / 2) + 250` + `+20000` input & `$0.05` `web_search` buffer when enabled), passes `reservationId` into every `logApiUsage_()` call (`ERROR`, `PARSE_ERROR`, `SUCCESS`), and releases unused holds via `releaseApiBudgetReservation_()` on pre-fetch failures. *(Note: Because Apps Script lacks a local BPE tokenizer and OpenAI `web_search` injects variable page context, provider-side OpenAI billing limits remain the ultimate hard ceiling for atypical tool-heavy prompts.)*

---

## 3. Financial Guardrails & API Tracking Layer

### `ApiTracker.js` (Centralized Usage, O(1) Daily Ledger, Atomic Reservations & `$0.00` Audit Engine)
* **Role:** Atomically records every external API request (Gemini, OpenAI, Search APIs, B2B DBs, Verifiers, `OpenAI Web Search`, and `Gemini Search Grounding` queries) to Tab 4 (`API_Usage_Log`), tagging `Details / Error` with `[Client: {ClientName}]` and unique `[LogID: ...]` markers.
* **O(1) Daily Spend Ledger & Zero-Drop Queue:**
  * Stores daily spend state in Script Properties (`API_LEDGER_META` `{ dateIso, sheetLastRow }` + per-client `API_LEDGER_C_{clientKey}` `{ dateIso, todaySpend, callsToday, recentLogIds }` capped `<= 120` IDs / `< 7.5 KB` with prior-day pruning), keeping normal `getClientBudgetSummary_()` checks `O(1)` without scanning `API_Usage_Log` rows.
  * Automatically rebuilds via order-independent Column A span-grouped scan (`scanAllClientsTodayApiUsage_()`) on day rollover or `sheetLastRow` changes (deletions, clears, sorts, or external edits), and exposes `rebuildApiDailyLedger()` for manual cost edits.
  * On `ScriptLock` timeout, persists unlogged rows into individual `API_LOG_Q_{usageId}` Script Properties (with 1-hour cooldown `alertApiLogQueueFailure_()` email alerts on 500 KB quota errors), drains & deduplicates under lock, updates the ledger once per `usageId` after `SpreadsheetApp.flush()`, and deletes temporary queue keys only after flush + ledger update.
* **Atomic Pre-Flight Budget Reservations & Strict Hard Caps:**
  * `checkApiBudgetGuardrails_()` verifies effective spend (O(1) ledger + queued `API_LOG_Q_*` + active non-expired `3`-minute `API_BUDGET_RES_{clientKey}` holds), rejects whenever `requiredReserve > availableUsd` (never clamping down via `Math.min`), writes an in-flight hold under short `ScriptLock` before making a paid call (`{ reserveBudget: false }` strictly for `$0.00` audits/Apollo Search/Hunter Discover), and clears/releases holds via `logApiUsage_()` or `releaseApiBudgetReservation_()`.
  * Enforces per-client daily spend hard caps (`CLIENT_{NAME}_DAILY_SPEND_CAP_USD` vs. local `DAILY_SPEND_CAP_USD`, including strict `$0.00` lockout) and fails closed on unresolved campaign/client ownership.
* **Longest-Prefix Cost Engine & Web-Search Grounding Fees:** Calculates USD costs via exact & longest-prefix match covering Gemini 4/3.x + `'Gemini Search Grounding'` (`$0.014`/query), OpenAI (`o3`, `gpt-5` family, `gpt-6` family, `gpt-4o`/`4.1`/`o1`/`o4` + `OpenAI Web Search` `$0.010`), Serper (`$0.001`), SearchAPI.io (`$0.004`), SerpApi (`$0.015`), `Apollo Search` / `Apollo Company Search` (`$0.000`), `Apollo.io` (`$0.020`), `Hunter Discover` (`$0.000`), `Hunter.io` (`$0.025`), `Hunter Verifier` (`$0.011`), `PDL Company` (`$0.100`), `People Data Labs` (`$0.280`), `Custom B2B` (`$0.025`), and Verifiers.
* **Multi-Provider Credit Checks & `$0.00` Audit (`runClientConnectionAndBudgetAudit`):** Supports `$0.00` balance/health checks for **ZeroBounce**, **MillionVerifier**, **NeverBounce**, **SearchAPI.io** (`/api/v1/me`), **SerpApi** (`/account.json`), **Apollo.io** (`/api/v1/auth/health`), **Hunter.io** (`/v2/account`), and **People Data Labs** (`/v5/company/clean`); dispatches 6-hour cooldown alerts (`checkVerifierBalanceAndAlert_()`, `notifyServiceCreditsExhausted_()`); and audits **Budget**, **AI**, **Search API**, **B2B DB**, **Email Verifier**, and **Sender** read-only without spending credits or exposing raw secrets.

---

## 4. Research, Schema & Grounding Parsers

### `ResearchSchema.js` (Strict Data Contracts)
* **Role:** Defines strict JSON schemas for structured LLM outputs across Gemini and OpenAI, enforcing required company firmographics, persona signals, and citation evidence contracts.

### `ResearchResults.js` (Grounding & Citation Parser)
* **Role:** Transforms raw AI responses and live search grounding metadata into canonical spreadsheet rows matching Tab 11 (`Company Database` - 10 cols) and Tab 12 (`Research Evidence` - 9 cols) with anti-hallucination quality downgrade guardrails.

### `ResearchStorage.js` (Atomic Storage & Deduplication)
* **Role:** Manages atomic persistence under `ScriptLock` and Scenario B Campaign-scoped deduplication (allowing the same company to be targeted under separate campaigns without collision).

### `ResearchChecks.js` (Offline Test Harness)
* **Role:** Executes offline unit test suites and grounding verification assertions across Gemini, OpenAI, and canonical table schemas without altering live spreadsheet data.

---

## 5. Operational Pipeline, Agents, Outreach Relay & Email Deliverability Engine

### `CompanyDiscovery.js` (Agent 1: Capability-Adaptive B2B + Search + AI Account Discovery)
* **Role:** Executes client-isolated company discovery with **zero Email Verification** and non-overlapping task handoff across B2B Database, Search API, and Primary AI:
  * **Stage 0 — Pre-Flight Ownership, Budget, AI Key & Suppression Gate (`validateDiscoveryPreRunGuardrails_()`, `runDiscoveryServiceCreditChecks_()`):** Reads `searchProvider`, `searchEndpoint`, `b2bDbProvider`, and `b2bDbEndpoint` from `Campaigns` Col AA (`Campaign Config JSON`, with direct sheet fallback), verifies `Client / Owner` fail-closed, validates `checkApiBudgetGuardrails_(..., { reserveBudget: false })` and the client's Primary AI key before spending Search/B2B credits, loads active domain exclusions from `Lists & Settings` (`Suppression - Domain`, `Suppression - Competitor Domain`, `Suppression - Internal Exclusion`), and runs `$0.00` pre-run Search/B2B credit checks.
  * **Stage 1 — B2B Database Company Discovery (`fetchDiscoveryB2bCandidates_()`):** Sources verified ICP accounts first via **`Apollo.io`** (`POST /api/v1/mixed_companies/search`, `$0.00` w/ automatic tag-broadening retry), **`Hunter.io`** (`POST /v2/discover`, `$0.00`), **`People Data Labs`** (`POST /v5/company/search`, `$0.100`/returned record w/ atomic pre-fetch budget reservation & `$0.05` AI budget reserve safeguard), **`Auto Waterfall (Apollo -> Hunter -> PDL)`**, or **`Custom HTTPS`** (`$0.025`). Enforces `timeoutSeconds: 30` across B2B `UrlFetchApp` calls and filters out existing campaign companies and suppressed domains immediately.
  * **Stage 2 — Search API Trigger & Gap Discovery (`fetchDiscoverySearchContext_()`):** Runs `1–2` compact queries via `Serper.dev`, `SearchAPI.io`, `SerpApi`, or `Custom Search` (using Serper Free Tier–safe `site:domain` + keyword queries with zero `@domain` patterns) with `timeoutSeconds: 30` across all Search `UrlFetchApp` calls. If B2B already filled `remainingNeeded`, Search API runs batched `site:` trigger queries strictly for news/evidence URLs; if B2B is `None`/short/exhausted, it adds an ICP discovery query. Reserves exact unit rates before `UrlFetchApp.fetch()` and logs `1` unit with `reservationId`.
  * **Stage 3 — Primary AI Evaluation, Scoring & Gap-Filling (`executeAiDiscoveryCall_()`):** Passes `deadlineMs` (`220s`) and `spreadsheet` into `callAI()` once per run, using `parseDiscoveryJsonSafely_()` for safe JSON fence extraction. Passes **`enableWebSearch: false`** whenever Search API returned live web results (skipping redundant AI grounding/`web_search` fees, 20K grounding context holds, and Free-Tier 429 retries), and automatically enables **`enableWebSearch: true`** when Search API is `None`/empty/exhausted. Only logs grounding bypass warnings (`checkAndLogDiscoveryGroundingBypass_()`) when `enableWebSearch: true` was requested.
  * **Out-of-Credits Auto-Bypass & Persistence:** Circuit-breaks exhausted optional B2B/Search services mid-run without halting, dispatches 6h cooldown `notifyServiceCreditsExhausted_()` alerts, logs `OUT_OF_CREDITS_BYPASS` / `SERVICE_BYPASSED` / `SUPPRESSION_EXCLUDED` / `BUDGET_CAP_REACHED` to canonical 6-col `Execution Logs`, preserves verified B2B firmographics, enforces total `Discovery Limit` and Scenario B + parent/subsidiary deduplication, normalizes `ESG Reporting Maturity` and `eValuater Solution Fit` strictly to allowed dropdowns, and populates Tabs 11 (`Company Database`), 6 (`Company Intelligence`), and 12 (`Research Evidence`).

### `PersonaMapper.js` (Agent 2: Capability-Adaptive Persona, Search, B2B & Email Engine)
* **Role:** Executes a unified, capability-adaptive 5-stage funnel (`executePersonaMapperBatch_()`) across **all 8 client tool stacks** (Full Stack, Search+Verifier, Search+B2B, B2B+Verifier, Search-only, B2B-only, Verifier-only, or AI-only) with zero halts on missing or exhausted optional services:
  * **Pre-Flight, Bounded Runtime Cutoffs, REST Timeouts & Exact Unit Budget Reservations:** Enforces a **`250s` batch runtime cutoff (`PERSONA_BATCH_MAX_RUNTIME_MS_`)** + **`15s` AI buffer (`deadlineMs`)** across `executePersonaMapperBatch_()` and `verifySelectedProspectEmails()`; uses `{ reserveBudget: false }` for `validatePersonaPreRunGuardrails_()` and `$0.00` `callApolloPeopleSearch_()`; enforces `timeoutSeconds: 30` across Search/B2B/Verifier `UrlFetchApp.fetch()` calls; reserves exact per-unit rates right before `UrlFetchApp.fetch()` across Search APIs (`Serper $0.001`, `SearchAPI.io $0.004`, `SerpApi $0.015`, `Custom Search $0.002`), B2B DBs (`Apollo Match $0.020`, `Hunter $0.025`, `PDL $0.280`, `Custom B2B $0.025`), and Email Verifiers (`ZeroBounce $0.007`, `MillionVerifier $0.003`, `NeverBounce $0.008`, `Custom HTTPS $0.005`); passes `reservationId` into every `logApiUsage_()` call; and releases holds via `releaseApiBudgetReservation_()` on errors.
  * **Stage 1A — Multi-Search Engine (`fetchPersonaSearchContext_`):** Supports `Serper.dev`, `SearchAPI.io`, `SerpApi`, `Custom HTTPS`, and `None (AI Grounding Only)` via `resolveClientScopedSecret_` using Serper Free Tier–safe `site:linkedin.com/in` candidate queries and `site:domain` leadership/contact/email queries (zero `@domain` operators; extracts published `@domain` clues from snippets).
  * **Stage 1B — B2B Discovery (`fetchB2bStage1Discovery_`):** Runs Apollo **0-credit** `mixed_people/api_search` (`has_email` gating; unlocks top 1–2 candidates via `people/match` when Search = `None` so AI sees real full names & titles), or Hunter `domain-search` when Search = `None` and Apollo is absent—caching enriched profiles so Stage 3 pays zero extra credits.
  * **Stage 2 — Non-Overlapping AI Handoff, Grounded Citations & Pre-Spend Gates:** Runs `executeAiCall_()` with **`enableWebSearch: false`** whenever Stage 1 Search API (`linkedinResults`) or B2B DB (`candidates`) already retrieved real named candidates (avoiding redundant AI grounding/`web_search` fees & Free-Tier 429s), and keeps **`enableWebSearch: true`** when Stage 1 returned none (logging grounding bypass warnings only when `enableWebSearch: true` was requested). Uses `parsePersonaStandaloneJson_()` for safe standalone JSON parsing, recognizes both Gemini Search Grounding and OpenAI `web_search` citations in `extractGroundedLinkedInSignal_()` and `grounding.citationsByUrl` (`Research Evidence` `'High'` score), and applies `isValidRealPersonName_()`, `sanitizeVerifiedLinkedInUrl_()`, `sanitizeHttpUrl_()`, Campaign ID deduplication, `Lists & Settings` suppressions, and `isB2bCompanyMatch_()` stale-job cross-checks before spending paid B2B/Verifier credits.
  * **Stage 3 & 4 — Cost-Ordered Waterfall & Zero Double-Verification (`prepareEmailIntelligence_`):**
    1. Checks `$0.00` Domain-Pattern Memory (across `Persona Leads` & `Prospect Review Queue`) or Published Web Email + Email Verifier first -> if `valid`, **skips B2B DB**.
    2. Else queries selected B2B DB (`Apollo.io` w/ `reveal_personal_emails: false` & `reveal_phone_number: false`, `Hunter.io`, `People Data Labs` w/ `required: 'emails'`, `min_likelihood: 6` & Free-tier obfuscation guard, `Auto Waterfall`, or `Custom HTTPS`) -> if B2B returns an explicitly verified match (`Apollo verified` / `Hunter valid` / `accept_all`), **skips Email Verifier**.
    3. Unverified guesses / PDL matches verify once if an Email Verifier is active, else hold safely as `risky`/`unverified` with `Review Status = Needs Review` (never auto-queuing unverified guesses).
    4. Pattern fallback runs a smart **1-retry alternate corporate pattern** on healthy-MX domains; verified `invalid` emails are auto-rejected and auto-suppressed into `Lists & Settings`.
  * **Out-of-Credits Auto-Bypass & Logging:** Detects HTTP `402`/quota exhaustion on any Search API, B2B DB, or Verifier mid-run, circuit-breaks that service for the rest of the batch, calls `notifyServiceCreditsExhausted_()`, logs `OUT_OF_CREDITS_BYPASS` to canonical 6-column `Execution Logs` (`appendExecutionLogRow_()`), continues seamlessly via fallback, and returns warning details to the UI.
  * **Manual Queue Verification & Rescue (`verifySelectedProspectEmails()`):** Respects the `250s` batch runtime budget, verifies selected visible rows in `Prospect Review Queue` on demand, rescues/unblocks rows when a manually corrected email passes, and syncs updated `Business Email` and `Review Status` (`Ready for Outreach` / `Rejected`) back to `Persona Leads`.

### `EmailSender.js` (Client-Isolated Outreach Dispatch Engine & Guardrails)
* **Role:** Dispatches approved/queued outreach strictly isolated by verified Client / Owner (fail-closed if campaign or owner is unresolved) with custom sender identity (`senderName`, `senderEmail`, `replyToEmail`), captures normalized `Dispatch Mode` + message/draft IDs in `Prospect Review Queue` (`AT:AV`), logs `Sent` events inline to `EmailEvents` outside `postLockOk` (preventing nested `ScriptLock` releases), and records summaries to `Execution Logs`.
* **Outreach Batch Lease, Bounded Timeouts & Short `ScriptLock` Checkpoints:**
  * Uses `OUTREACH_BATCH_LEASE` (`90s` `OUTREACH_BATCH_LEASE_TTL_MS_`, renewed per row, auto-expires after hard kill) to serialize overlapping outreach runs while holding `ScriptLock` **only** for brief atomic checkpoints (Step A queue snapshot & stale recovery, Step B pre-dispatch reservation & `checkLiveQueueRowEligibility_()` / `locateQueueRowIndex_()`, Step D outcome commit, Step E summary & lease release) — never across `Utilities.sleep()` pacing (`1.5s` live / `250ms` draft) or external network/`GmailApp` calls, so concurrent enrichment (`ApiTracker`) and deliverability commits do not stall on `"Budget guardrail busy"`.
  * Enforces a tightened **`260s` batch cutoff** (`OUTREACH_MAX_BATCH_RUNTIME_MS_`), a **`75s` per-row dispatch budget** (`OUTREACH_ROW_DISPATCH_BUDGET_MS_ < 90s` `OUTREACH_BATCH_LEASE_TTL_MS_`), and bounded `timeoutSeconds` across all 6 external `UrlFetchApp` calls (**`45s`** Client Gmail Relay / Smartlead / Instantly / Custom Webhook, **`25s`** Microsoft Entra OAuth2, **`35s`** M365 Graph draft/send/`sendMail`).
* **In-Flight Reservation, Crash Recovery & Ambiguous-Error Auto-Retry Blocking:**
  * Sets `OUTREACH_INFLIGHT_RESERVATION` (scoped by `runId`) and `'IN_FLIGHT_RESERVED: ...'` in `Send Error` before dispatching; `recoverStaleOutreachInflightReservation_()` protects interrupted runs with `'DO NOT AUTO-RETRY: ...'`.
  * Classifies **definite pre-send failures** (missing secrets, unresolved ownership, invalid sender config, OAuth failure, HTTP `400/401/403/404/405/410/413/415/422/429` rejections, pre-`.send()` local draft errors, deterministic Gmail quota/invalid-input errors -> marked `Draft Failed`) separately from **ambiguous dispatch errors** (`UrlFetchApp` timeouts/transport drops, HTTP `5xx`/`408`, post-draft `.send()` / Graph `/send` / `/sendMail` errors, truncated/ambiguous relay responses, and untagged runtime errors -> leaves `Send Status` untouched, writes **`DO NOT AUTO-RETRY: ...`** to `Send Error`, persists `OUTREACH_PERSISTED_DISPATCH_GUARDS` `Uncertain` fallback w/ `sheetMarked` tracking & `isLiveSend` daily-limit accounting before clearing the in-flight reservation, and logs `DISPATCH_AMBIGUOUS_PAUSED`).
  * Never marks post-dispatch sheet write errors as `Draft Failed` (`DISPATCHED_STATUS_WRITE_FAILED` + durable fallback guard + self-heal in `buildOutreachQueueSnapshot_()`).
* **Dispatch Safety, Channels & CASL Guardrails:** Enforces active campaign scoping, runtime suppression & live Step B suppression re-checks, duplicate-send protection across `Prospect Review Queue` and `EmailEvents`, per-client `DAILY_SEND_LIMIT` (default `25`/day), and automatic **CASL / B2B Opt-Out Footer** injection (`[CLIENT_{NAME}_]CASL_MAILING_ADDRESS`, `_OPT_OUT_FOOTER_TEXT`, `_OPT_OUT_FOOTER_ENABLED`, with double-footer guard) across:
  * **Local Agency (`Growth Target`):** Native `GmailApp` (`Drafts Only` / `Direct Send` via `createDraft().send()` capturing RFC `Message-ID`), local `MS_*` Graph, or local sequencers.
  * **Microsoft 365 / Exchange Online:** Entra OAuth2 `client_credentials` (`25s` timeout) + `Prefer: IdType="ImmutableId"` (`/messages` draft + `/send`, with `/sendMail` fallback, `35s` timeouts).
  * **External Clients (Option A & B):** Client-scoped `ClientGmailRelay.gs` (`v2.4`), Smartlead, Instantly, or Custom HTTPS Webhooks (`45s` timeouts, zero fallback).

### `EmailEventsDeliverability.js` (Email Performance, Deliverability & Auto-Suppression Engine)
* **Role:** Powers centralized deliverability tracking, ingestion, analytics, automatic bounce/opt-out suppression, and sidebar/tab querying without modifying client or campaign configuration schemas.
* **Concurrency Lease, Bounded Timeouts & Poll Cutoff:** Acquires a 6-minute `DELIVERABILITY_SYNC_LEASE` outside `ScriptLock` during slow mailbox/API polling, enforces **`timeoutSeconds` bounds (`20s–30s`)** across External `ClientGmailRelay` `pollEvents` and Microsoft Graph polling plus a **`250s` poll cutoff (`DELIVERABILITY_MAX_POLL_RUNTIME_MS`)** so Phase 3 shared spreadsheet commits (`EmailEvents`, `Prospect Review Queue`, `Lists & Settings` under short `ScriptLock`) always run cleanly.
* **Sheet & Chart Builders:**
  * `setupEmailDeliverabilityModule()`: Initializes/refreshes Tab 2 (`EmailEvents`) and Tab 3 (`Email Deliverability`).
  * `setupEmailEventsTab_()`: Enforces the 11-column event schema (`event_id`..`reason`), strict dropdown validations (`provider`, `event_type`, `bounce_type`), timestamp format (`yyyy-mm-dd hh:mm:ss`), and plain-text `@` format on `smtp_code`.
  * `setupEmailDeliverabilityDashboardTab_()`: Builds the dynamic `Email Deliverability` tab (`B3` Client Filter, `D3` Campaign Filter, 5 Headline KPI Tiles, 3 Rate Breakdown Tiles, 3 Breakdown Tables, and 3 Embedded Google Sheets Charts).
  * `refreshDeliverabilityFilterDropdowns_()` & `syncDeliverabilityTabFilters_()`: Syncs Client & Campaign dropdowns from `Lists & Settings`, `Campaigns`, and `EmailEvents`.
* **Event Ingestion, Microsoft 365 Hardening & Querying:**
  * `recordEmailEvent_()`: Atomic (`ScriptLock`) idempotent single-event writer using deterministic `SHA-256` `event_id`s (`buildEmailEventId_()`).
  * `syncEmailDeliverabilityEvents()` (top menu / hourly trigger) & `syncEmailDeliverabilityFromSidebar(clientFilter, campaignFilter)` (client/campaign-scoped silent sidebar wrapper returning `hasWarnings` cleanly): Delegates to `runEmailDeliverabilitySync_()`, polling Local Gmail (`GmailApp.getDrafts()` promotion + DSN/replies), External Client Gmail Relays (`action: 'pollEvents'`), and Microsoft 365 Graph mailboxes (using `Prefer: IdType="ImmutableId"` on M365 draft lookup, `MS_SENDER_EMAIL` Script Property fallback, `isDraft === true` draft-check filtering, optional Exchange Message Trace v1.0, and `Mail.ReadWrite` NDR bounce & reply scanning).
  * **Message-ID Normalization, Multi-Campaign Attribution & Exchange NDR Parsing:** Normalizes `<Message-ID>` brackets, matches `rfcMessageId`/`inReplyTo` headers accurately, supports multi-campaign recipient attribution (`byRecipientList`), and applies dedicated Exchange NDR recipient regexes alongside `parseSmtpBounceDetails_()` (extracting SMTP codes like `550 5.1.1` / `451 4.7.1`, diagnostic reason, and `Hard` vs. `Soft` classification).
  * **Hard-Bounce & Quoted-Thread-Safe Unsubscribe Auto-Suppression:** Automatically suppresses `Hard` bounce recipients into `Lists & Settings` (`Suppression - Email` | `Active`) and opt-out/unsubscribe replies (`Suppression - Opt-Out Email` | `Active` after stripping quoted original threads/footers), updates `Prospect Review Queue` status, and refreshes `Dashboard`.
  * `installDeliverabilitySyncTrigger()`: Installs a duplicate-safe hourly time-driven trigger for `syncEmailDeliverabilityEvents`.
  * `queryEmailDeliverabilityMetrics(clientFilter, campaignFilter)` & `openEmailDeliverabilitySheet()`: Read-only metrics API consumed by `ControlPanel.html` and navigation helper.

### `ClientGmailRelay.gs` (`ClientWorkspaceGmailRelay.md` — Standalone External Client Template v2.4)
* **Role:** Deployed as a standalone Google Apps Script Web App inside an external client's own Google Workspace account so outreach drafts, direct sends, and deliverability event polling execute inside the **client's own Gmail mailbox and domain** without granting agency access to their full Workspace.
* **v2.4 Capabilities:**
  * Authenticates every POST request against `RELAY_SECRET` in the client's Script Properties (`CLIENT_{NAME}_GMAIL_RELAY_SECRET`).
  * Honors `senderName`, proactive `senderEmail` alias verification (`GmailApp.getAliases()` with safe primary mailbox fallback), and `replyTo` (`replyToEmail`).
  * `sendEmail` uses `GmailApp.createDraft(...).send()` and returns `draftId`, `messageId`, `threadId`, and `rfcMessageId`.
  * `handleRelayPollEvents_()` detects manually sent drafts (`GmailApp.getDrafts()` lookup -> `promotedDrafts`), scans strict DSN/NDR bounces (`parseRelaySmtpBounceDetails_()`), and detects replies matching `trackedRecipients` + `In-Reply-To` / `References` (`inReplyTo` + safe `bodySnippet` of new reply text only, enabling external Opt-Out Reply Guard suppression without exposing unrelated inbox threads).

### `PilotSandboxRunner.js` (Client-Isolated Simulator & Option A Full Wipe)
* **Role:** Runs an authentic end-to-end simulation (`PILOT-CMP-001` under client `"Pilot Acme"`) across all 15 tabs, optionally tests client Gmail relay routing, logs sample API/verifier usage tagged `[Client: Pilot Acme]`, seeds 11 multi-day deliverability events (`PILOT-EVT-001`..`011`) into `EmailEvents` via `writePilotDeliverabilityEvents_()`, and updates `Dashboard` Rollup non-destructively.
* **Option A Full Wipe (`cleanupPilotDataFromRealSheets()`):** Removes zero-trace of all `PILOT-*` and `Pilot Acme` test data across all 15 tabs (including `EmailEvents`, `Dashboard` Rollup rows, `Agent Settings` client block `CLIENT_PILOT_ACME_*`, `Lists & Settings` entries, `API_Usage_Log`, and `Execution Logs`), resets `Email Deliverability` `B3`/`D3` if pointing to `Pilot Acme` / `PILOT-*`, refreshes dropdown validations, and restores the active production campaign (or resets cleanly to `Standby`).

---

## Multi-Client / Owner Isolation Architecture

| Operating Tier | Example Owner | Credential Namespace (Script Properties) | Email Dispatch & Event Polling Isolation | Local Fallback Allowed? |
| :--- | :--- | :--- | :--- | :--- |
| **Local / Agency Brand** | `Growth Target` | Default keys (`GEMINI_API_KEY`, `OPENAI_API_KEY`, `SERPER_API_KEY`, `SEARCHAPI_API_KEY`, `SERPAPI_API_KEY`, `CUSTOM_SEARCH_API_KEY`, `APOLLO_API_KEY`, `HUNTER_API_KEY`, `PDL_API_KEY`, `CUSTOM_B2B_API_KEY`, `ZEROBOUNCE_API_KEY` / `VERIFIER_API_KEY`, `MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET`, `SMARTLEAD_API_KEY`, `INSTANTLY_API_KEY`, `WEBHOOK_URL`, `WEBHOOK_SECRET`, optional `CASL_MAILING_ADDRESS` / `_OPT_OUT_FOOTER_*`) — explicitly ignores `CLIENT_*` | Native Workspace `GmailApp` (`Drafts Only` / `Direct Send` + DSN/Reply polling), local Microsoft 365 Graph (`MS_*`), or local sequencer keys | N/A (Local Scope) |
| **External Client** | `eValuater`, `Pilot Acme` | Strictly prefixed keys (`CLIENT_{NAME}_GEMINI_API_KEY`, `_OPENAI_API_KEY`, `_SERPER_API_KEY`, `_SEARCHAPI_API_KEY`, `_SERPAPI_API_KEY`, `_CUSTOM_SEARCH_API_KEY`, `_APOLLO_API_KEY`, `_HUNTER_API_KEY`, `_PDL_API_KEY`, `_CUSTOM_B2B_API_KEY`, `_VERIFIER_API_KEY` / provider-specific, `_GMAIL_RELAY_URL`, `_GMAIL_RELAY_SECRET`, `_MS_TENANT_ID`, `_MS_CLIENT_ID`, `_MS_CLIENT_SECRET`, `_MS_SENDER_EMAIL`, `_SMARTLEAD_API_KEY`, `_INSTANTLY_API_KEY`, `_WEBHOOK_URL`, `_WEBHOOK_SECRET`, optional `_CASL_MAILING_ADDRESS` / `_OPT_OUT_FOOTER_*`) | **Option A:** Client's standalone `ClientGmailRelay.gs` (`v2.4`) Web App (dispatch + `pollEvents` w/ `bodySnippet` & `inReplyTo`)<br>**Native Microsoft 365:** Direct Microsoft Graph API (`ImmutableId`, `/messages`, `/send`, `/messages` polling, optional Exchange Message Trace)<br>**Option B:** Client-scoped Smartlead / Instantly / Webhook | **NO (Zero Fallback / Fail-Closed)** |

### Credential Security, Script-Editor Protection & Archival Rules
* **Server-Side Encryption Only:** Raw API keys, relay secrets, and Microsoft Entra Tenant/Client IDs and Secrets live strictly in **Apps Script Script Properties** — never plain text in Google Sheets cells, never in `UserProperties`, and never passed to `ControlPanel.html` or browser clients.
* **Script-Editor Access Warning:** Anyone granted **Editor** access on the master Google Sheet can open **Extensions → Apps Script** and view Script Properties. Restrict spreadsheet **Editor** permissions strictly to trusted agency administrators.
* **Chrome Multi-Account Safety:** When operating `Growth Target` locally, open the spreadsheet in a dedicated Chrome Profile signed in **only** with the company Workspace account to prevent `/u/0` personal Gmail mismatch on sidebar calls.
* **Placeholder Rejection:** `isStudioValidSecretValue_()`, `isValidPersonaSecretValue_()`, `isTrackerValidSecret_()`, and `isValidSenderSecretValue_()` reject placeholder strings (`PASTE_`, `Configured in Script Properties`, `Protected`) so status labels in `Agent Settings` are never transmitted as live API keys.
* **True Archival:** Setting a client's `Active status` to `Inactive` in Tab 15 (`Lists & Settings`) removes that client from the Control Panel dropdown and sheet validations while preserving historical campaign rows in Tab 5 (`Campaigns`) and historical `EmailEvents` analytics.

---

## Confirmed Workbook Tab Order & Schema (15 Total Tabs)

1. **`Dashboard`** *(Cols A–G)*
   * **Rows 1–2:** Green Banner (`A1:D1`), Active Campaign Name (`C1`), Status (`D1`), Active Campaign ID (`B2`).
   * **Rows 3–16:** 13-Row KPI Matrix (`A3:D16`) including `Operating Department` (`Client Owner` / `Local Owner`), `Outreach Drafts Created` (Row 10), `Primary AI Model Configured` (Row 13), `Email Verifier Configured` (Row 14), `Search API Configured` (Row 15), and `B2B Contact DB Configured` (Row 16).
   * **Rows 17–18+:** `Campaign Performance Rollup` (`Row 17` Title, `Row 18` Headers `A18:G18` with Col F = `Outreach Drafts Created`, `Row 19+` Data) **auto-filtered on Col C (`Department`) by Selected Client / Owner**.
2. **`EmailEvents`** *(11 Canonical Cols — Auto-Filtered by Active Campaign ID)*
   * Centralized deliverability event ledger (`event_id`, `client_id`, `campaign_id`, `provider`, `provider_message_id`, `event_type`, `event_date`, `recipient`, `smtp_code`, `bounce_type`, `reason`). Strict validations: Col D (`Gmail`, `Microsoft 365`), Col F (`Sent`, `Delivered`, `Bounced`, `Replied`), Col J (`Hard`, `Soft`). Col G formatted `yyyy-mm-dd hh:mm:ss`; Col I (`smtp_code`) formatted plain text `@`.
3. **`Email Deliverability`** *(Dynamic Analytics & Charts Tab)*
   * **Filter Bar (Row 3):** `B3` Client Filter (`All Clients` + registered clients), `D3` Campaign Filter (`All Campaigns` + campaigns), `F3:J3` Active Scope.
   * **Headline Tiles (Rows 6–7):** `Sent` (`A7`), `Delivered` (`C7`), `Hard Bounces` (`E7`), `Soft Bounces` (`G7`), `Replies` (`I7`).
   * **Performance Breakdown (Rows 10–11):** `Bounce Rate` (`A11`), `Delivery Rate` (`D11`), `Reply Rate` (`G11`), formatted `0.0%`.
   * **Breakdown Tables & Charts (`Cols A–J` + Charts in `Col L`):** Campaign Comparison (`A13:J29` + Column Chart `L13`), SMTP Error Distribution (`A31:E47` + Donut Chart `L31`), and Daily Sending Volume (`A49:E80` + Column Chart `L49`).
4. **`API_Usage_Log`** *(10 Canonical Cols — Auto-Filtered by Active Campaign ID)*
   * `Timestamp`, `Campaign ID`, `Service Name`, `Operation`, `HTTP Status`, `Input Tokens / Units`, `Output Tokens`, `Est. Cost ($)`, `Status`, `Details / Error` (tagged `[Client: {Name}]` and `[LogID: ...]`).
5. **`Campaigns`** *(Locked 28 Cols — Auto-Filtered by Client / Owner Col C)*
   * Master campaign registry. Col C = `Department` (dynamic Client dropdown from `Lists & Settings`), Col D = `Status`, Cols H & J–M formatted as plain integer (`0`), Col V = `Email Sender Provider` (9 options including Microsoft 365), Col AA = `Campaign Config JSON` (extended attributes: `searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, `senderEmail`, `replyToEmail`, `presetNeed`).
6. **`Company Intelligence`** *(25 Cols — Auto-Filtered by Active Campaign ID)*
   * Account enrichment profiles. Col J = 6 allowed `ESG Reporting Maturity` states; Col Q = `eValuater Solution Fit` (`High`, `Medium`, `Low`, `Disqualified - Direct Competitor`).
7. **`Persona Leads`** *(29 Cols — Auto-Filtered by Active Campaign ID)*
   * Decision-maker profiles and email intelligence. Col I = `Persona Type`; Col S = `Review Status` (`Ready for Outreach`, `Needs Review`, `Approved`, `Rejected`, synced bi-directionally with `Prospect Review Queue`); Col Y = `Email Verification Status` (`valid`, `risky`, `invalid`, `catch-all`, `unverified`).
8. **`Persona Mapper Settings`** *(Locked 39 Canonical Cols — Auto-Filtered by Active Campaign ID Col A)*
   * Agent 2 parameters & scoring weights (Row 2+ direct write; Cols I, Z–AB, AI formatted as `0`; weight cols formatted as `0%`).
9. **`Prospect Review Queue`** *(48 Cols `A:AV` — Auto-Filtered by Active Campaign ID)*
   * Human-in-the-loop outreach staging (`45` base cols `A:AS` + trailing tracking cols `AT: Dispatch Mode`, `AU: Thread / Message ID` [`@` plain text], `AV: Draft Created At`). Validated status cols: Col R `Review Status`, Col V `Human Approval Status`, Col Y `Send Status` (`Queued`, `Draft Created in Gmail`, `Draft Created`, `Sent`, `Pushed to Sequencer`, `Suppressed - Not Sent`, `Draft Failed`), Col AP `Compliance Status`, Col AQ `Suppression Check`.
10. **`Campaign Configuration`** *(Locked 38 Vertical Parameters, Rows 2–39)*
    * Active campaign configuration key-value view. Row 2 = `CAMPAIGN_ID`, Row 4 = `DEPARTMENT` (dynamic Client dropdown), Rows 23–24 = `EMAIL_SENDER_PROVIDER` / `DISPATCH_MODE` (9 validated options including Microsoft 365), plain integer format (`0`) on numeric parameters (`B8`, `B10:B13`).
11. **`Company Database`** *(10 Cols — Auto-Filtered by Active Campaign ID Col J)*
    * Master discovered account directory (Cols A–I firmographics + Col J = `Campaign ID` for Scenario B multi-campaign deduplication).
12. **`Research Evidence`** *(9 Canonical Cols — Auto-Filtered by Active Campaign ID)*
    * Grounded audit trail (`Evidence ID`, `Campaign ID`, `Entity Name`, `Entity Type` (`Company` / `Persona`), `Search Query Used`, `Grounding Evidence URL`, `Extracted Snippet / Signal`, `Verification Score`, `Date Captured`).
13. **`Agent Settings`** *(4 Cols — Auto-Filtered by Active Client / Owner Col A)*
    * `Category`, `Setting Key`, `Value`, `Status / Description`. Holds `Growth Target` defaults (24 rows) + auto-generated `"Client: {Name}"` blocks (21 rows per active external client covering AI, Search APIs, B2B DBs, Verifiers, Sequencers, Gmail Relay, Microsoft 365, and editable per-client `DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, and `DAILY_SEND_LIMIT`).
14. **`Execution Logs`** *(6 Canonical Cols `A:F` — Auto-Filtered by Active Campaign ID)*
    * Timestamped pipeline execution audits (`Timestamp`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`), including `OUT_OF_CREDITS_BYPASS`, `SERVICE_BYPASSED`, `SUPPRESSION_EXCLUDED`, `DISPATCH_AMBIGUOUS_PAUSED`, and `OUTREACH_INFLIGHT_RECOVERED` warnings.
15. **`Lists & Settings`** *(3 Cols: `List name`, `Value`, `Active status`)*
    * Client registry (`Client - Account` pinned cleanly at the top: `Growth Target` -> Active A–Z -> Inactive A–Z) + Whitelist and Suppression rules (`Suppression - Domain`, `Suppression - Email` [incl. auto-suppressed invalid/hard-bounced emails], `Suppression - Competitor Domain`, `Suppression - Opt-Out Email` [incl. opt-out replies], `Suppression - Internal Exclusion`).

---

## Capability-Adaptive Discovery, Persona Mapping & Deliverability Flow

    [User / ControlPanel.html / Top Menu Trigger]
                     │  (Selects Client/Owner -> Cascading Campaign + Search/B2B/Verifier/Sender + $0.00 Dry-Run Audit)
                     ▼
        ┌───────────────────────┐
        │        Code.js        │ ──> Resolves Client Scope Fail-Closed (Growth Target vs. CLIENT_{NAME}_*)
        └───────────────────────┘     & Updates Native Auto-Filters across Operational Tabs + EmailEvents.
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │   CompanyDiscovery.js (Agent 1: Non-Overlapping B2B + Search + AI)    │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • Stage 0: O(1) Budget Cap & AI Key Gate + Suppressed Domains Load +  │
        │   $0.00 Pre-Run Balance Checks (Zero Email Verification).             │
        │ • Stage 1 (B2B DB): Apollo ($0.00) / Hunter ($0.00) / PDL ($0.100/rec)│
        │   / Custom HTTPS (30s bounded HTTP timeouts).                         │
        │ • Stage 2 (Search API): 1-2 Free-Tier-safe site:/keyword queries (30s │
        │   timeouts + exact unit budget reservations).                         │
        │ • Stage 3 (Primary AI): EnableWebSearch=false when Search hit, true   │
        │   fallback when absent; deadlineMs=220s + parseDiscoveryJsonSafely_() │
        │   (Gemini 40s/45s & OpenAI 45s/60s bounded timeouts, no unsafe 429 FB)│
        │ • Stage 4: Merges B2B firmographics, enforces Discovery Limit &       │
        │   Scenario B dedup, writes Tabs 6, 11, 12 + Execution Logs.           │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │             PersonaMapper.js (Agent 2: 5-Stage Funnel)                │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • Stage 0: Checks O(1) Budget Hard Cap & AI Key; 250s batch cutoff    │
        │   (PERSONA_BATCH_MAX_RUNTIME_MS_) + 15s AI buffer (deadlineMs); 30s   │
        │   REST timeouts & exact unit reservations across Search/B2B/Verifier. │
        │ • Stage 1: Free-Tier-safe Search API (site:linkedin.com/in & site:) + │
        │   B2B Discovery (Apollo 0-cr Search / Hunter Domain Search if Search  │
        │   = None) + AIProvider.js (WebSearch OFF when Stage 1 found candidates│
        │   or ON fallback; parsePersonaStandaloneJson_() + OpenAI citations).  │
        │ • Stage 2: Real-name & URL sanitization, Campaign Dedup & Suppression.│
        │ • Stage 3-4: Zero Double-Verification Cost-Ordered Waterfall:         │
        │     1. Domain-Pattern Memory / Public Email + Verifier (if valid ->   │
        │        SKIP B2B DB)                                                   │
        │     2. B2B DB (Apollo -> Hunter -> PDL; if verified -> SKIP Verifier) │
        │     3. Pattern + Verifier (+ 1-retry alternate) or safe Unverified    │
        │   * Auto-circuit-breaks & warns if any Search/B2B/Verifier hits 0 cr. │
        │ • Stage 5: Writes Tabs 6, 7, 9, 12; auto-suppresses verified invalids.│
        └───────────────────────────────────────────────────────────────────────┘
                     │  (Human Review / Guarded Approval / Manual Verification Rescue in Tab 9)
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │     EmailSender.js (Leased Batch + Short ScriptLock Checkpoints)      │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • OUTREACH_BATCH_LEASE (90s TTL) + 260s batch cutoff + 75s row budget │
        │   (OUTREACH_ROW_DISPATCH_BUDGET_MS_) outside ScriptLock.              │
        │ • Bounded HTTP timeouts: 45s Relay/Sequencers/Webhook, 25s Entra      │
        │   OAuth2, 35s M365 Graph (/messages, /send, /sendMail).               │
        │ • Step B short lock checks live eligibility/suppressions & reserves   │
        │   OUTREACH_INFLIGHT_RESERVATION (runId); Step C sends unlocked.       │
        │ • Definite pre-send errors -> Draft Failed; ambiguous timeouts/5xx -> │
        │   DO NOT AUTO-RETRY: + durable guard (never blindly double-sends).    │
        │ • Routes Growth Target, ClientGmailRelay (v2.4), M365 Graph &         │
        │   Sequencers w/ CASL Footer, AT:AV IDs & Sent logged outside lock.    │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │                   EmailEventsDeliverability.js                        │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • 6-min DELIVERABILITY_SYNC_LEASE + 250s poll cutoff + 20s-30s HTTP   │
        │   timeouts outside ScriptLock; short lock Phase 3 commits.            │
        │ • M365 ImmutableId, MS_SENDER_EMAIL fallback, <Message-ID> norm,      │
        │   rfcMessageId/inReplyTo matching, byRecipientList & Exchange NDRs.   │
        │ • Auto-Suppresses Hard Bounces & Quoted-Thread-Safe Opt-Out Replies   │
        │   into Lists & Settings + Prospect Review Queue                       │
        │ • Drives Tab 3 (`Email Deliverability` + 3 Charts) & Sidebar Snapshot │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────┐
        │  Dashboard & Sheets   │ ──> Updates KPIs (Rows 4-16), Client-Filtered Rollup (Row 18+),
        └───────────────────────┘     Execution Logs (A:F), API_Usage_Log (O(1) Ledger) & Alerts.