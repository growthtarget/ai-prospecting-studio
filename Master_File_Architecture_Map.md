# AI Prospecting Studio + Persona Mapper (v2.0) — Master File & Architecture Map

## 1. Core Navigation, UI & State Management

### `Code.js` (Core, Multi-Client Isolation & Native Filter Engine)
* **Role:** Manages the Google Sheets top menu (`onOpen()`, including `'🔄 Filter Tabs to Active Campaign'`, `'🏢 Approve Selected Companies'`, `'🚫 Disqualify Selected Companies'`, `'🔎 Verify Selected Prospect Emails'`, `'📝 Create Outreach Drafts (Safe Review)'`, `'✉️ Send Approved Outreach Emails'`, `'📊 Open Email Deliverability'`, `'🔄 Sync Email Deliverability Events'`, and `'⏱️ Enable Hourly Deliverability Sync'`), `onEdit()` bi-directional sync (`Dashboard` status/ID, `Campaigns` Col B Name & Col D Status cross-tab propagation, `Company Database.Status` <-> `Company Intelligence.Human Review Status` sync via `mapCompanyReviewState_()` & `syncCompanyStatusAcrossTabs_()`, `Prospect Review Queue` `Review Status` sync to `Persona Leads` Col S, `Email Deliverability` smart filter reset on `B3` change, & `Lists & Settings` 6-col auto-sorting), active campaign state (`getStudioActiveCampaignId_()`), and the complete **Multi-Client Isolation & Native View Filter Engine**.
* **Client Credential Isolation (Fail-Closed & Script Properties Only):** Implements `resolveClientScopedSecret_()`, `resolveCampaignClientName_()`, `isLocalAgencyClient_()`, `normalizeClientPropertyPrefix_()`, and `isStudioValidSecretValue_()` (rejecting placeholders like `PASTE_`, `Configured in Script Properties`, `Protected`) to enforce zero-fallback `CLIENT_{NAME}_*` Script Property isolation for external clients while restricting `"Growth Target"` to local default keys. Never defaults unresolved Campaign IDs or owners to `Growth Target` and never reads credentials from `UserProperties` or sheet cells.
* **Client Workspace Management:** Implements `addClientAccountToSettings()`, `getRegisteredClientsList_()`, `getInactiveClientsList_()`, and `filterAgentSettingsForClientWorkspace()` (allowing instant workspace filtering and auto-suggested IDs even for 0-campaign clients), while refreshing `Email Deliverability` filter dropdowns (`refreshDeliverabilityFilterDropdowns_()`).
* **Multi-Tab Native View Filter Engine:**
  * `filterOperationalSheetsByCampaign_()`: Auto-filters `Prospect Review Queue`, `Persona Leads`, `Company Intelligence`, `Company Database`, `Research Evidence`, `Execution Logs`, `API_Usage_Log`, `Persona Mapper Settings`, and `EmailEvents` by the Active **Campaign ID**.
  * `filterCampaignsSheetByClient_()` & `filterDashboardRollupByClient_()`: Auto-filters `Campaigns` (Col C) and `Dashboard` → `Campaign Performance Rollup` (dynamically located via `findDashboardRollupLayout_()`, Row 18+ Col C) by the Selected **Client / Owner**.
* **Company & Prospect Triage + Guardrails:**
  * **Company Review Gate Triage (Option 2A):** `approveSelectedCompanies()`, `disqualifySelectedCompanies()`, and `updateSelectedCompanyStatus_()` support multi-row selection via `getActiveRangeList()` (skipping hidden/filtered rows), synchronizing `Company Database.Status` (`Qualified` / `Disqualified` / `Needs Review`) and `Company Intelligence.Human Review Status` (`Accepted` / `Rejected` / `Pending`) while keeping `Company Intelligence.Verification Status` (evidence grounding) strictly separate.
  * **Prospect Triage & Approval Guard:** `updateSelectedProspectStatus()` uses `getActiveRangeList()` (skipping hidden/filtered rows), enforces `getProspectApprovalBlockReason_()` with client-scoped 6-column `Lists & Settings` lookups (`getApprovalSuppressionRules_()`), blocking invalid, suppressed, role-based, bad-syntax, **or unverified/blank** emails, prompts a single confirmation before approving `catch-all` / `risky` rows, and syncs `Review Status` back to `Persona Leads` Col S (`syncQueueReviewStatusToPersonaLeads_()`).
* **Campaign State Sync, ISO Timestamps & Health Audit:** `selectAndActivateCampaign()` and `studioDirectSaveCampaignPipeline()` sync the locked 38-row `Campaign Configuration`, locked 28-column `Campaigns` (storing extended fields `searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, `senderEmail`, `replyToEmail`, `personasPerCompany`, `presetNeed`, and `inc*` toggles safely inside Col AA `Campaign Config JSON` via `readCampaignExtendedJson_()`), **`43`-column `Persona Mapper Settings`** (`39` core cols `A:AM` + `4` trailing cols `AN:AQ`: `Search Provider`, `B2B DB Provider`, `Sender Email`, `Personas Per Company`), and 4-column `Dashboard` KPIs (Rows 4–16 including client-scoped AI, Email Verifier, Search API, and B2B DB connection status, plus live `COUNTIFS` fallback `applyDashboardLiveFormulasFallback_()`). Standardizes timestamps via `formatStudioIsoTimestamp_()` (`yyyy-MM-dd HH:mm:ss`) and `formatStudioIsoDate_()` (`yyyy-MM-dd`). `runStudioSpreadsheetAudit()` verifies all **15 of 15 Tabs** (13 Core + 2 Deliverability), hourly sync trigger status, local & client-isolated keys, and active Search API / B2B DB configuration; `authorizeStudioPermissions()` verifies full Gmail read/search/compose and trigger permissions.

### `SheetSetup.js` (Interface, Registry, Live Formulas & Validation Formatter)
* **Role:** Initializes and formats all **15 tabs** (13 core tabs + `EmailEvents` and `Email Deliverability`) with high-contrast styling (`#174ea6` on `#e8f0fe`), freezes header rows, uses `ensureTrailingHeaders_()` to extend trailing columns safely without shifting core columns, preserves the locked 38 `Campaign Configuration` parameters and 28 `Campaigns` columns, and enforces plain number formats (`0` / `0.00`) and ISO date formats across operational tabs.
* **Dashboard Live `COUNTIFS` & Self-Healing:**
  * `applyDashboardLiveFormulas_()` binds live `COUNTIFS` / `IF` formulas to Dashboard KPI cells (`B8` `Qualified` companies, `B9` `Persona Leads`, `B10` & `C12` `Draft Created` / `Draft Created in Gmail` / `Sent` / `Pushed to Sequencer`, `B11` suppressed/rejected/failed compliance) and Rollup columns `E:F`.
  * `syncDashboardStandardLabels_()` safely removes active filters, clears any accidental blank KPI rows above `Campaign Performance Rollup`, never confuses KPI Row 5 (`Campaign ID`) with the Rollup table, upgrades legacy labels (`Outreach Drafts Created`, `Search API Configured`), and ensures Row 14 (`Email Verifier Configured`), Row 15 (`Search API Configured`), and Row 16 (`B2B Contact DB Configured`) sit cleanly above Row 17 (`Campaign Performance Rollup`) / Row 18 Rollup headers / Row 19+ data.
* **Fast-Path Wrappers, Header Tooltips & Canonical Tab Extensions:**
  * `ensurePersonaMapperSheets_()` provides a ~5ms fast-path check for Agent 2; `ensureCanonicalExecutionLogsSheet_()` & `setupExecutionLogsTab_()` heal Tab 14 (`Execution Logs`) onto its canonical 6-column `A:F` schema (`Timestamp`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`).
  * `setupPersonaMapperSettingsTabDropdowns_()` appends trailing columns `AN` (`Search Provider`), `AO` (`B2B DB Provider`), `AP` (`Sender Email`), and `AQ` (`Personas Per Company`) (`43` total cols `A:AQ`).
  * `setupReviewQueueTabDropdowns()` appends trailing tracking columns `AT:AV` (`Dispatch Mode`, `Thread / Message ID` `@` plain text, `Draft Created At` ISO) and compliance provenance columns `AW:AX` (`Jurisdiction`, `Lawful Basis / Provenance`) to `Prospect Review Queue` (`50` total columns `A:AX`) without shifting base columns `A:AS`.
  * `setupCompanyDatabaseTab_()` appends trailing `Col K` (`Persona Mapping Status`) to `Company Database` (`11` total columns `A:K`) for the 30-day zero-persona cooldown and failed-run retry tracking.
  * `applyWorkflowHeaderNotes_()` attaches concise tooltip notes to key workflow headers: the **Option 2A two-field Agent 2 gate** notes on `Company Database.Status` and `Company Intelligence.Human Review Status`, evidence-only grounding note on `Company Intelligence.Verification Status` (explicitly independent of score disqualification and human approval), `0 Personas` 30-day cooldown vs. immediate `Failed Run` retry on `Company Database.Persona Mapping Status`, `90`-day verification TTL, country-derived `Jurisdiction` (`Unknown` when missing), and email-source `Lawful Basis / Provenance`.
* **Email Provider Validation Sync:** Applies the 9 validated `EMAIL_SENDER_PROVIDER` / `DISPATCH_MODE` options (`Workspace Gmail (Drafts Only)`, `Workspace Gmail (Direct Send)`, `Google Workspace (Drafts Only)`, `Google Workspace (Direct Send)`, `Microsoft 365 (Drafts Only)`, `Microsoft 365 (Direct Send)`, `Smartlead`, `Instantly`, `Custom Webhook`) to `Campaign Configuration` (Rows 23–24), `Campaigns` (Col V), and `Prospect Review Queue` (`Dispatch Mode` Col AT).
* **Tab 15 (`Lists & Settings`) 6-Column Registry Engine:**
  * `setupListsAndSettingsTabDropdowns()` & `sortListsAndSettingsTab_()` maintain **6 columns (`A:F`: `List name`, `Value`, `Active status`, `Client Scope`, `Reason / Source`, `Date Added`)**, pinning all `Client - Account` rows at the top (`Growth Target` #1, Active clients A–Z, Inactive archived clients A–Z), followed by Whitelist and client-scoped Suppression rules (`Global` vs client-specific).
  * `refreshClientDropdownValidations_()` dynamically binds active `Client - Account` entries to `Campaign Configuration` (Row 4), `Campaigns` (Col C), `Lists & Settings` (Col D), and `Email Deliverability` (`B3` / `D3`).
  * `getInactiveClientsFromSettings_()` enables true client archival without deleting historical `Campaigns` rows.
* **Tab 13 (`Agent Settings`) Security Vault & Auto-Filter:** Cleans obsolete duplicate `EMAIL_VERIFICATION_API_KEY` (keeping `VERIFIER_API_KEY`), pre-populates `Growth Target` local defaults (24 rows) plus auto-generated `"Client: {Name}"` blocks (21 rows per active external client) covering AI, Search APIs (`SERPER_API_KEY`, `SEARCHAPI_API_KEY`, `SERPAPI_API_KEY`, `CUSTOM_SEARCH_API_KEY`), B2B Contact DBs (`APOLLO_API_KEY`, `HUNTER_API_KEY`, `PDL_API_KEY`, `CUSTOM_B2B_API_KEY`), Verifiers, Sequencers, Google Workspace Relay, Microsoft 365 (`MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET`), and editable per-client guardrails (`DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, `DAILY_SEND_LIMIT`)—displaying `"Configured in Script Properties (Protected)"` badges and filtering via `filterAgentSettingsByClient_()`.

### `ControlPanel.html` (Client-First Sidebar UI)
* **Role:** Interactive Google Sheets sidebar (`380px`) driving campaign creation, configuration, `$0.00` connection auditing, agent triggers, client workspace switching, and live deliverability inspection.
* **Client-First Cascading Workspace:** `CLIENT / OWNER` acts as the primary workspace switcher—filtering `ACTIVE CAMPAIGN` strictly to the selected client's campaigns (preventing cross-client overwrites), excluding `Inactive` archived clients, and supporting inline `[ + Add New Client... ]` creation.
* **0-Campaign Instant Workspace, Busy Locks & Warning Banners:** Auto-filters `Agent Settings`, `Campaigns`, `Dashboard` Rollup, and `Email Deliverability` when switching to a 0-campaign client and auto-suggests unique IDs/names (`suggestNextCampaignId_()`, e.g., `PA-001` / `Pilot Acme - Campaign 1`); includes true dropdown + custom inputs for Target Countries, Target Industries, and Company Size; `Discovery Limit` (`1–50` input w/ `3, 5, 10, 25, 50` presets while server Discovery batches safely at `<=25` per run); all 9 `Standard ESG Signals` (`INCLUDE_*`) toggles; sticky pain-point presets; AI Provider–filtered Gemini 4 / 3.x & OpenAI (`gpt-4o`, `gpt-4o-mini`, `gpt-4.1`, `gpt-4.1-mini`, `o4-mini`, `o1-mini` + custom model ID) dropdowns; busy concurrency locks (`setPipelineBusy_()`); and amber `warn` banner styling across Step 1 (`runDiscovery()`), Step 2 (`runPersonaMapper()`), and Deliverability (`syncDeliverabilityFromSidebar()` `hasWarnings`).
* **Section 5 (`5. Search, B2B DB, Verifier & Sender`) & Pre-Save Validations:**
  * **Search API Provider:** `None (AI Grounding Only)`, `Serper.dev (Google Search)`, `SearchAPI.io (Google Search)`, `SerpApi (Google Search)`, and `Custom HTTPS` (w/ HTTPS endpoint box).
  * **B2B Database Provider:** `None`, `Apollo.io`, `Hunter.io`, `People Data Labs`, `Auto Waterfall (Apollo -> Hunter -> PDL)`, and `Custom HTTPS` (w/ HTTPS endpoint box).
  * **Email Verification & Dispatch Channel:** Dynamic client-scoped Script Property hints, 7 Email Sender Provider options (`Workspace Gmail (Drafts Only)`, `Workspace Gmail (Direct Send)`, `Microsoft 365 (Drafts Only)`, `Microsoft 365 (Direct Send)`, `Smartlead`, `Instantly`, `Custom Webhook` — normalizing legacy `Google Workspace (...)` aliases on load), dedicated `Sender Email` / `Reply-To Email` fields saved in `Campaign Config JSON`, and pre-save validation for Microsoft 365 primary mailbox/UPN, `Custom HTTPS` endpoints, `Smartlead`/`Instantly` Campaign IDs, and `Custom Webhook` URLs.
* **Live Budget Meter & `$0.00` Audit:** Displays live daily spend vs. client cap (`getClientBudgetSnapshot()`) and runs **`🩺 Test Connections & Budget ($0.00 Dry-Run)`** auditing Budget, AI, Search API, B2B DB (w/ Auto Waterfall), Verifier, and Sender without spending credits or exposing raw secrets.
* **Section 6 (`6. Email Deliverability Snapshot`):** Read-only metrics grid querying `EmailEvents` via `queryEmailDeliverabilityMetrics(clientFilter, campaignFilter)` directly from active filters (with scope switcher: `Match Control Panel Filters`, `All Campaigns for Selected Client`, or `Agency-Wide`), plus **`🔄 Refresh Stats`**, client/campaign-scoped **`⚡ Sync Events`** (`syncEmailDeliverabilityFromSidebar()` surfacing `hasWarnings` cleanly), and **`📊 Open Email Deliverability Tab`**.

### `Config.js` (Canonical Schema & App Definitions)
* **Role:** Holds frozen `APP_CONFIG` containing model defaults, pipeline policy defaults (`defaultPersonasPerCompany: 2`, `zeroPersonaCooldownDays: 30`, `emailVerificationTtlDays: 90`), property key constants & endpoints for Search APIs (`Serper.dev`, `SearchAPI.io`, `SerpApi`, `Custom Search`) and B2B Company/Contact DBs (`Apollo.io` `/mixed_companies/search`, `/organizations/enrich`, `/mixed_people/api_search`, `/people/match`; `Hunter.io` `/discover`, `/companies/find`, `/email-finder`, `/domain-search`, `/email-verifier`; `People Data Labs` `/v5/company/search`, `/v5/company/enrich`, `/v5/company/clean`, `/v5/person/enrich`; `Custom B2B`), canonical provider option lists (`searchProviders`, `b2bDbProviders`, `b2bAutoWaterfallOrder`), guardrail defaults (`defaultApiReservationUsd: 0.30`, `defaultMinVerifierCredits: 500`, `defaultMinSearchCredits: 100`, `defaultMinB2bCredits: 50`), 2026 LLM pricing (including Gemini 4/3.x + OpenAI `o3`, `gpt-5` family, `gpt-6` family, and `OpenAI Web Search` `$0.010`) + Search + B2B (`Apollo Company Search $0.000`, `Hunter Discover $0.000`, `PDL Company $0.100`, `People Data Labs $0.280`, etc.) + Verifier + `'Gemini Search Grounding'` (`$0.014` per query) pricing rates in `APP_CONFIG.guardrails.pricing`, and all 15 `sheetDefinitions` header schemas (including 43-col `Persona Mapper Settings`, 50-col `Prospect Review Queue`, 11-col `Company Database`, and 6-col `Lists & Settings`).

### `appsscript.json` (Apps Script Manifest & OAuth Scopes)
* **Role:** Defines V8 runtime, `America/Vancouver` timezone, Stackdriver logging, and required OAuth scopes: `spreadsheets.currentonly`, `script.container.ui`, `script.external_request`, `script.scriptapp` (hourly trigger management), `gmail.send`, `gmail.compose`, and `https://mail.google.com/` (local Gmail draft promotion, DSN bounce parsing, `Message-ID` header capture, and reply polling).

---

## 2. AI Engine & Multi-Provider Routing Layer

### `AIProvider.js` (Universal AI Router)
* **Role:** Dispatches Agent 1 and Agent 2 requests dynamically to Gemini or OpenAI using campaign-level `clientName`, `campaignId`, and `spreadsheet` context, forwarding `maxOutputTokens`, `timeoutSeconds`, and `deadlineMs` with structured JSON extraction and citation collection.
* **Resilient Routing & Guarded Fallback:** Stops `/v1/responses` → Chat Completions fallback on timeouts, `HTTP 401/403/429`, quotas, ownership/credential failures, and time-budget errors (preventing redundant retries or execution hangs), while keeping its standalone Chat Completions fallback hardened with bounded timeouts, `gpt-5` / `o`-series `temperature` omission, JSON-instruction safety, and `web_search_call` URL extraction.

### `GeminiProvider.js` (Google Gemini Engine & Resiliency Cascade)
* **Role:** Connects to the Google Generative Language API (`v1beta`) using strictly client-scoped `GEMINI_API_KEY` (`CLIENT_{NAME}_GEMINI_API_KEY` for external clients, default key for `Growth Target`).
* **Gemini 4 & 3.x Support, Bounded HTTP Timeouts & Cascade Logging:** Supports Gemini 4 (`gemini-4-hydrogen`, `gemini-4-neon`, `gemini-4-argon`, `gemini-4-carbon`) and Gemini 3.x (`gemini-3.8-flash`, `gemini-3.6-flash`, `gemini-3.5-flash-lite`, `gemini-2.5-flash` cost-aware cascade via `buildGeminiCandidateModels_()`, never auto-upgrading budget `-lite` models to expensive Carbon/Neon/Argon tiers), omitting `temperature` on Gemini 4+, using `64K`/`32K` `maxOutputTokens`, `thinkingLevel: 'low'` + `thoughts`/`toolUse` token logging, live Google Search Grounding (`google_search: {}`) with fallback grounding retention, non-poisoning RPM `429` handling, and prose `[1]` JSON parsing fixes. Enforces bounded `timeoutSeconds` (`45s` Search Grounding / `40s` Standard JSON, clamped against remaining `GEMINI_MAX_ELAPSED_MS_` `220s` runtime) on `UrlFetchApp.fetch()`, and logs model fallback events (`AI_MODEL_FALLBACK`) to `Execution Logs` via `logGeminiExecutionFallback_()`.
* **Per-Request Budget Reservations & Grounding Billing:** Executes atomic pre-flight budget reservations inside `executeGeminiFetch_()` (`estimateGeminiRequestReserveUsd_()` using `Math.ceil(promptChars / 2)` + `maxOutputTokens` + 5-query `$0.070` grounding fee buffer when `enableGroundingTool` is enabled), forwards `groundingQueries: searchQueriesCount` and `reservationId` into `logApiUsage_()`, logs `200 OK` JSON `PARSE_ERROR` and timeout errors, and releases holds cleanly via `releaseApiBudgetReservation_()` on pre-fetch failures.

### `OpenAIProvider.js` (OpenAI Engine & `/v1/responses` Router)
* **Role:** Handles OpenAI requests (supporting `gpt-4o`, `gpt-4o-mini`, `gpt-4.1`, `gpt-4.1-mini`, `o1-mini`, `o3`, `o4-mini`, `gpt-5` family, etc.) via `/v1/responses` and guarded `/v1/chat/completions` fallback using strictly client-scoped `OPENAI_API_KEY` (`CLIENT_{NAME}_OPENAI_API_KEY` for external clients).
* **Bounded HTTP Timeouts & Reasoning Model Safety:** Enforces bounded `timeoutSeconds` (`45s` standard / `60s` `web_search` & reasoning, clamped `[15s, 90s]` + `deadlineMs` clamping before budget holds) on `/v1/responses` and `/v1/chat/completions`, and uses `isOpenAiReasoningOrNoTempModel_()` to omit `temperature` on both `o`-series and `gpt-5*` reasoning models (except `gpt-5-chat*`).
* **Output Ceilings & Pre-Flight Reservations:** Enforces `max_output_tokens` (`/v1/responses`) and `max_completion_tokens` (`/v1/chat/completions`) via `resolveOpenAiMaxOutputTokens_()` (default `16384`, cap `32768`), aligns `estimateOpenAiRequestReserveUsd_()` (`Math.ceil(promptChars / 2) + 250` + `+20000` input & `$0.05` `web_search` buffer when enabled), passes `reservationId` into every `logApiUsage_()` call (`ERROR`, `PARSE_ERROR`, `SUCCESS`), and releases unused holds via `releaseApiBudgetReservation_()` on pre-fetch failures. *(Note: Because Apps Script lacks a local BPE tokenizer and OpenAI `web_search` injects variable page context, provider-side OpenAI billing limits remain the ultimate hard ceiling for atypical tool-heavy prompts.)*

---

## 3. Financial Guardrails & API Tracking Layer

### `ApiTracker.js` (Centralized Usage, O(1) Daily Ledger, Atomic Reservations & `$0.00` Audit Engine)
* **Role:** Atomically records every external API request (Gemini, OpenAI, Search APIs, B2B DBs, Verifiers, `OpenAI Web Search`, and `Gemini Search Grounding` queries) to Tab 4 (`API_Usage_Log`), tagging `Details / Error` with `[Client: {ClientName}]`, attempted `[Model: ...]`, and unique `[LogID: ...]` markers with ISO-8601 timestamps.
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
* **Role:** Transforms raw AI responses and live search grounding metadata into canonical spreadsheet rows matching Tab 11 (`Company Database` - 10-col core prefix) and Tab 12 (`Research Evidence` - 9 cols) with anti-hallucination quality downgrade guardrails.

### `ResearchStorage.js` (Atomic Storage & Deduplication)
* **Role:** Manages atomic persistence under `ScriptLock` (validating the 10-column `Company Database` core prefix + 9-column `Research Evidence` schema) and Scenario B Campaign-scoped deduplication (allowing the same company to be targeted under separate campaigns without collision while catching parent/subsidiary variants).

### `ResearchChecks.js` (Offline Test Harness)
* **Role:** Executes offline unit test suites and grounding verification assertions across Gemini, OpenAI, and canonical table schemas without altering live spreadsheet data.

---

## 5. Operational Pipeline, Agents, Outreach Relay & Email Deliverability Engine

### `CompanyDiscovery.js` (Agent 1: Capability-Adaptive B2B + Search + AI Account Discovery)
* **Role:** Executes client-isolated company discovery with **zero Email Verification**, non-overlapping task handoff across B2B Database, Search API, and Primary AI, strict company-specific fact extraction (**Option 1A**), clean separation of evidence verification from score qualification, and the pre-Agent-2 human review gate (**Option 2A**):
  * **Stage 0 — Pre-Flight Ownership, Budget, AI Key & Suppression Gate (`validateDiscoveryPreRunGuardrails_()`, `runDiscoveryServiceCreditChecks_()`):** Reads `searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, and all 9 `inc*` (`INCLUDE_*`) toggles from `Campaigns` Col AA (`Campaign Config JSON`, with direct sheet fallback), verifies `Client / Owner` fail-closed, validates `checkApiBudgetGuardrails_(..., { reserveBudget: false })` and the client's Primary AI key before spending Search/B2B credits, loads client-scoped domain exclusions from 6-column `Lists & Settings`, and executes `$0.00` pre-run Search/B2B credit checks.
  * **Batched Discovery Limit (No Hardcoded 25 Cap):** Removes the hardcoded `25` total cap on `companyLimit` in `runCompanyDiscoveryFromSidebar()` and `runCompanyDiscoveryForSelectedCampaign()`, batching safely at `batchTarget = Math.min(25, remainingNeeded)` per run so campaigns with limits `> 25` can run sequentially without timeouts.
  * **Stage 1 — B2B Database Company Discovery (`fetchDiscoveryB2bCandidates_()`):** Sources verified ICP accounts first via **`Apollo.io`** (`POST /api/v1/mixed_companies/search`, `$0.00` w/ automatic tag-broadening retry), **`Hunter.io`** (`POST /v2/discover`, `$0.00`), **`People Data Labs`** (`POST /v5/company/search`, `$0.100`/returned record w/ atomic pre-fetch budget reservation & `$0.05` AI budget reserve safeguard), **`Auto Waterfall (Apollo -> Hunter -> PDL)`**, or **`Custom HTTPS`** (`$0.025`). Enforces `timeoutSeconds: 30` across B2B `UrlFetchApp` calls and filters out existing campaign companies and suppressed domains immediately.
  * **Stage 2 — Search API Trigger & Gap Discovery (`fetchDiscoverySearchContext_()`):** Runs `1–2` compact queries via `Serper.dev`, `SearchAPI.io`, `SerpApi`, or `Custom Search` (using Serper Free Tier–safe `site:domain` + keyword queries with zero `@domain` patterns) with `timeoutSeconds: 30` across all Search `UrlFetchApp` calls. Reserves exact unit rates before `UrlFetchApp.fetch()` and logs `1` unit with `reservationId`.
  * **Stage 3 — Primary AI Evaluation & Option 1A Strict Fact Extraction (`executeAiDiscoveryCall_()`, `buildCompanyDiscoveryPrompt_()`):** Passes `deadlineMs` (`220s`) and `spreadsheet` into `callAI()` once per run, using `parseDiscoveryJsonSafely_()` for safe JSON fence extraction. Automatically sets **`enableWebSearch: false`** whenever Search API returned live results, or **`enableWebSearch: true`** when Search API is `None`/empty/exhausted. Eliminates `isEsg` heuristics, boilerplate defaults, and campaign-config fallbacks (`country`, `industry`, `size`, `customBusinessNeeds`, `businessSummary`): extracts strictly company-specific facts for enabled `INCLUDE_*` dimensions (`normalizeDiscoveryFactValue_()` returning `'N/A'` when disabled and `'Not found'` when missing, `normalizeDiscoveryEsgMaturity_()` returning `'N/A'` on Col J when disabled or unverified, and `normalizeDiscoverySolutionFit_()` returning dropdown-safe values on Col Q).
  * **Stage 4 — Deterministic Gates, Separated Verification & Option 2A Persistence (`saveDiscoveredCompanies_()`):** Rejects vague/placeholder names and domains (`isPlaceholderCompanyName_()`, `isPlaceholderCompanyDomain_()`), enforces finite `0–100` score validation (`parseDiscoveryOpportunityScore_()`), deterministic headcount bounds (`parseCandidateHeadcountBounds_()`, `isCandidateSizeWithinTarget_()`), and grounded evidence checks (`buildDiscoveryEvidenceIndex_()`). Computes **`Company Intelligence.Verification Status` (`intelVerificationStatus`) strictly from B2B/Search/AI grounding (`hasMatchingEvidence ? 'Verified' : 'Needs review'`)**—never writing `'Disqualified'` into `Verification Status` when a verified company scores below `Min Company Score` (below-threshold rows write `Company Database.Status = 'Disqualified'` and `Company Intelligence.Human Review Status = 'Rejected'`, while B2B provider + discovery date provenance stay in `Discovery Method`, `Discovery Date`, `Evidence Checked Date`, and `Evidence URLs` without extra citation machinery). Qualified accounts write `Company Database.Status = 'Qualified'` (preserving `Dashboard!B8` `COUNTIFS`) and **`Company Intelligence.Human Review Status = 'Pending'`** (**Option 2A**). Logs grounded citations in `Research Evidence` with ISO timestamps (`yyyy-MM-dd HH:mm:ss`).
  * **Out-of-Credits Auto-Bypass:** Circuit-breaks exhausted optional B2B/Search services mid-run without halting, dispatches 6h cooldown `notifyServiceCreditsExhausted_()` alerts, logs `OUT_OF_CREDITS_BYPASS` / `SERVICE_BYPASSED` / `SUPPRESSION_EXCLUDED` / `BUDGET_CAP_REACHED` to canonical 6-col `Execution Logs`, and enforces Scenario B + parent/subsidiary deduplication.

### `PersonaMapper.js` (Agent 2 — File 1 of 2: Batch Engine, Option 2A Gate, Scoring & Queue Triage)
* **Role:** Orchestrates the capability-adaptive 5-stage Persona Mapper batch (`executePersonaMapperBatch_()`, `250s` batch cutoff `PERSONA_BATCH_MAX_RUNTIME_MS_` + `15s` AI buffer `PERSONA_BATCH_AI_BUFFER_MS_`), **Option 2A Human Company-Review Gate**, **Option 1A** company fact upgrades & prompt rules, scoring, and manual queue verification (`verifySelectedProspectEmails()`). *(Paired with `PersonaEnrichment.js`.)*
  * **Option 2A Human Company-Review Gate (`getPersonaMapperCompanies_()` & `executePersonaMapperBatch_()`):** Matches `Company Intelligence` by both `Company ID` and normalized `Company Name`, requiring **BOTH** `Company Database.Status` in `['Qualified', 'Approved', 'Verified']` **AND** `Company Intelligence.Human Review Status === 'Accepted'` before mapping personas for a company. Displays a clear `awaitingHumanReview` pause message listing pending/rejected companies when all qualified companies are unaccepted (or skips pending rows with an informational notice while mapping accepted ones).
  * **30-Day Zero-Persona Cooldown vs. Failed-Run Retry (`PERSONA_ZERO_COOLDOWN_DAYS_ = 30`):** Tracks mapping outcomes in `Company Database` Col K (`Persona Mapping Status`). `executePersonaMapperBatch_()` and `updateCompanyDatabaseMappingStatus_()` record `'0 Personas (30d cooldown)'` **only** when a completed search/AI run returned valid JSON and genuinely found `0` qualifying personas. Transient non-hard-stop AI provider errors, invalid/unparsable AI JSON (which also skips overwriting `Company Intelligence`), or `0`-persona runs where `useAiWebSearch` grounding was bypassed record **`'Failed Run (...)'`** (without `'0 Personas'`), log `PERSONA_COMPANY_FAILED` / `PERSONA_MAPPING_FAILED` to `Execution Logs`, and remain immediately eligible for retry on the next run.
  * **Option 1A Fact Hydration & Outreach Grounding:** `getPersonaMapperSettings_()` reads all 9 `INCLUDE_*` toggles from `Campaigns` JSON & `Campaign Configuration`; `makeCompanyIntelligenceRecord_()` avoids boilerplate fallbacks (`normalizePersonaFactValue_()`, `normalizeEsgMaturity_()`); `upsertPreservingNonEmpty_()` (`company` keyType) upgrades `'Not found'` / `'Unknown'` / `'N/A'` research fact cells when Agent 2 discovers verified facts without overwriting disabled `'N/A'` or existing facts; `buildPersonaMapperPrompt_()` honors `INCLUDE_*` and instructs AI to ignore `'Not found'` / `'N/A'` in outreach hooks/copy; and `makePersonaRecord_()` / `makeEmailQueueRecord_()` sanitize hooks.
  * **Generic Fallback Copy & Honest Queue Provenance (`makeEmailQueueRecord_()`):** When AI omits copy, `fallbackSubject` / `fallbackBody` use a short, neutral product/service introduction (`senderCompany` + single-line `Campaign Focus` or neutral workflow phrase, omitting `cleanHook` if absent) with zero fabricated leadership or bottleneck claims. Derives `Jurisdiction` (`AW`) strictly from known company country (`'Unknown'` when missing/`Not found`, `'Other (<country>)'` outside Canada/US/UK/EU—never defaulting unknown countries to `'Canada (CASL)'`) and sets `Lawful Basis / Provenance` (`AX`) from the actual email source (`'Public Web Source'`, `'B2B Database (...)'`, `'Pattern Match (Corporate Domain)'`, or `'Unknown / Not Found'`).
  * **Non-Overlapping AI Handoff, Grounded Citations & Pre-Spend Gates:** Sets `enableWebSearch: false` whenever Stage 1 Search API or B2B DB already returned real named candidates, keeping `enableWebSearch: true` when Stage 1 returned none; recognizes Gemini Search Grounding & OpenAI `web_search` citations in `extractGroundedLinkedInSignal_()` and `grounding.citationsByUrl`; and enforces `isValidRealPersonName_()`, `sanitizeVerifiedLinkedInUrl_()`, Campaign ID deduplication, `Minimum Company Opportunity Score`, numeric/confidence persona thresholds, `Minimum Email Priority Score`, and `evaluateSignalDateFreshness_()` before spending paid B2B/Verifier credits.
  * **Manual Queue Verification & Rescue (`verifySelectedProspectEmails()`):** Respects the `250s` batch cutoff, verifies selected visible rows in `Prospect Review Queue` on demand, auto-deletes invalidated local Gmail drafts via `tryDeleteInvalidatedLocalGmailDraft_()`, suppresses invalid emails (`suppressInvalidVerifiedEmails_()`), rescues/unblocks corrected valid rows, and syncs updated `Business Email` and `Review Status` back to `Persona Leads` (`syncVerifiedEmailToPersonaLeads_()`).

### `PersonaEnrichment.js` (Agent 2 — File 2 of 2: Search, B2B DB, Email Waterfall & Credential Guards)
* **Role:** Powers Agent 2's domain-pattern memory, external Search API / B2B DB lookups, cost-ordered email discovery waterfall, Email Verifiers, client-scoped credential resolution, `$0.00` pre-run credit checks, and suppression loading across **all 8 client tool stacks**.
  * **Domain-Pattern Memory & Alternates:** `buildWorkbookDomainPatternMemory_()`, `recordDomainPatternOutcome_()`, `formatDomainPatternHint_()`, and `buildAlternateEmailCandidates_()` learn proven/disproven corporate patterns across `Persona Leads` & `Prospect Review Queue` at `$0.00`.
  * **Multi-Search API Pre-Enrichment (`fetchPersonaSearchContext_()`):** Queries `Serper.dev`, `SearchAPI.io`, `SerpApi`, or `Custom Search` (`30s` HTTP timeouts + exact unit reservations) using Free-Tier-safe `site:linkedin.com/in` and `site:domain` queries, extracting published `@domain` clues from snippets.
  * **B2B Contact Database Engine:** Supports **`Apollo.io`** (`0`-cr `mixed_people/api_search` + `people/match` w/ personal emails & phones OFF), **`Hunter.io`** (`email-finder` + `domain-search`), **`People Data Labs`** (`person/enrich` w/ `required: 'emails'`, `min_likelihood: 6` & Free-tier obfuscation warning), **`Auto Waterfall (Apollo -> Hunter -> PDL)`**, and **`Custom HTTPS`**, enforcing `isB2bCompanyMatch_()` stale-employer filtering (`30s` HTTP timeouts + exact unit reservations).
  * **Cost-Ordered Waterfall & Zero Double-Verification (`prepareEmailIntelligence_()`):**
    1. Reuses Stage 1 pre-enriched B2B hits at `$0` extra cost (skips Verifier if B2B-verified).
    2. Checks Published Web Email / Domain-Pattern Memory (`$0.00`) + active Email Verifier first → if `valid`/`catch-all`/`risky`, **skips B2B DB**.
    3. Else queries B2B DB (`lookupEmailInB2bProviders_()`); explicitly verified matches (`Apollo verified` / `Hunter valid` or `accept_all`) **skip the Email Verifier**; unverified/PDL matches verify once if a Verifier is active, else hold safely as `risky` / `Needs Review`.
    4. Pattern fallback runs a 1-retry alternate corporate pattern on healthy-MX domains; verified `invalid` addresses are auto-rejected & auto-suppressed into 6-column `Lists & Settings`. Without a Verifier, unconfirmed guesses hold safely as `unverified` / `Needs Review` and are never auto-sent.
  * **Email Verifier & Guardrails:** `callConfiguredEmailVerifier_()` (`ZeroBounce`, `MillionVerifier`, `NeverBounce`, `Custom HTTPS`, `30s` HTTP timeouts, exact unit reservations); `validatePersonaPreRunGuardrails_()`, `runPreRunServiceCreditChecks_()`, `loadSuppressionRulesFromSettings_()` (client-scoped 6-col `Lists & Settings`), and `isGeminiSearchGroundingEnabled_()`.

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

### `EmailSender.js` (Outreach — File 1 of 2: Queue Engine, Leases, Reservations & 90-Day Verification Gate)
* **Role:** Dispatches approved outreach strictly isolated by Active Campaign and verified Client / Owner (fail-closed if campaign or owner is unresolved), tracks normalized `Dispatch Mode` + IDs in `Prospect Review Queue` (`AT:AV`) while preserving compliance provenance (`AW:AX`), formats ISO timestamps (`yyyy-MM-dd HH:mm:ss`), logs `Sent` events inline to `EmailEvents` outside `postLockOk` (preventing nested `ScriptLock` releases), and writes batch summaries to `Execution Logs`. *(Paired with `EmailDispatchers.js`.)*
* **90-Day Email Verification TTL Gate (`EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_ = 90`):** Enforced in both `buildOutreachQueueSnapshot_()` and live Step B `checkLiveQueueRowEligibility_()` (`isEmailVerificationExpired_()`): blocks unverified/blank emails with `"Verification Required"` and pauses rows whose `Email Verification Date` is missing or older than `90` days with `"Verification expired (>90 days) — re-verify email first"` in `Send Error` without permanently suppressing the row.
* **Outreach Batch Lease, Bounded Cutoff & Short `ScriptLock` Checkpoints:**
  * Uses `OUTREACH_BATCH_LEASE` (`90s` `OUTREACH_BATCH_LEASE_TTL_MS_`, renewed per row, auto-expires after hard kill) to serialize overlapping outreach runs while holding `ScriptLock` **only** for brief atomic checkpoints (Step A queue snapshot & stale recovery, Step B live eligibility/suppression/90-day check & pre-dispatch reservation, Step D outcome commit, Step E summary & lease release) — never across `Utilities.sleep()` pacing (`1.5s` live / `250ms` draft) or external network/`GmailApp` calls.
  * Enforces a tightened **`260s` batch cutoff** (`OUTREACH_MAX_BATCH_RUNTIME_MS_`).
* **In-Flight Reservation, Crash Recovery & Ambiguous-Error Auto-Retry Blocking:**
  * Sets `OUTREACH_INFLIGHT_RESERVATION` (scoped by `batchRunId`) and `'IN_FLIGHT_RESERVED: ...'` in `Send Error` before dispatching; `recoverStaleOutreachInflightReservation_()` protects interrupted runs with `'DO NOT AUTO-RETRY: ...'`.
  * Separates definite pre-send rejections (`isAmbiguousDispatchError_() === false` → marked `Draft Failed`) from ambiguous outcomes (timeouts, `5xx`, `ambiguous: true`, post-draft send failures → leaves `Send Status` untouched, writes **`DO NOT AUTO-RETRY:`** to `Send Error`, stores durable fallback guard `OUTREACH_PERSISTED_DISPATCH_GUARDS` w/ `sheetMarked` tracking & `isLiveSend` daily-limit accounting, and logs `DISPATCH_AMBIGUOUS_PAUSED`). Never marks post-dispatch sheet write errors as `Draft Failed` (`DISPATCHED_STATUS_WRITE_FAILED`).
* **Client-Scoped Suppression, Duplicate & Daily Send Guards:** Reads 6-column `Lists & Settings` honoring `Client Scope` (`Global` vs client-specific), enforces duplicate-send protection across `Prospect Review Queue`, `EmailEvents`, and persisted guards, and caps daily live sends per client (`DAILY_SEND_LIMIT`, default `25`/day).

### `EmailDispatchers.js` (Outreach — File 2 of 2: Pluggable Provider Dispatchers, M365 Graph & CASL Footer)
* **Role:** Executes provider-specific outreach dispatch (`dispatchOutreach_()`) strictly scoped per verified Client / Owner inside a bounded **`75s` per-row dispatch budget** (`OUTREACH_ROW_DISPATCH_BUDGET_MS_ < 90s` `OUTREACH_BATCH_LEASE_TTL_MS_`).
* **Supported Channels & Bounded Timeouts:**
  * **Local Agency (`Growth Target`):** Native `GmailApp` (`Drafts Only` / `Direct Send` via `createDraft().send()` capturing RFC `Message-ID`), local Microsoft 365 Graph (`MS_*`), or local sequencers.
  * **External Client Google Workspace (`ClientGmailRelay.gs` v2.4):** Routes via client-scoped `CLIENT_{NAME}_GMAIL_RELAY_URL` & `_SECRET` (`45s` `OUTREACH_HTTP_TIMEOUT_SECONDS_`, zero fallback).
  * **Microsoft 365 / Exchange Online (`dispatchMicrosoft365Outreach_()`):** Entra OAuth2 `client_credentials` (`25s` `OUTREACH_MS_OAUTH_TIMEOUT_SECONDS_`) + `Prefer: IdType="ImmutableId"` (`/messages` draft + `/send`, with `/sendMail` 403 fallback, `35s` `OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_`).
  * **Sequencers & Webhooks:** Client-scoped Smartlead, Instantly, or Custom HTTPS Webhooks (`45s` `OUTREACH_HTTP_TIMEOUT_SECONDS_`).
* **Ambiguous vs. Definite Failure Classification:** Uses `createOutreachDispatchError_()`, `isDefinitePreSendHttpStatus_()`, `isDeterministicGmailPreSendError_()`, `resolveOutreachFetchTimeoutSeconds_()`, and `executeOutreachHttpPost_()` to distinguish definite pre-send HTTP/Gmail rejections from ambiguous timeouts/`5xx`/post-send errors.
* **CASL / B2B Opt-Out Footer & Strict Credentials:** `appendCaslOptOutFooter_()`, `buildCaslOptOutFooter_()`, `hasExistingOptOutNotice_()`, and `isClientOptOutFooterEnabled_()` append client-scoped identification (`[CLIENT_{NAME}_]CASL_MAILING_ADDRESS`, `_OPT_OUT_FOOTER_TEXT`, `_OPT_OUT_FOOTER_ENABLED`) without double-appending; `getCampaignSenderSettings_()` and `getSenderApiKey_()` enforce fail-closed Script Properties isolation.

### `EmailEventsDeliverability.js` (Email Performance, Deliverability, Unbounded Ranges & Auto-Suppression)
* **Role:** Powers centralized deliverability tracking, ingestion, analytics, automatic bounce/opt-out suppression, Count Reconciliation, and sidebar/tab querying without modifying client or campaign configuration schemas.
* **Concurrency Lease, Bounded Timeouts, Pagination & Resume Cursors:** Claims a 6-minute `DELIVERABILITY_SYNC_LEASE` outside `ScriptLock` during slow mailbox/API polling, enforces **`timeoutSeconds` bounds (`20s–30s`)** across local Gmail pagination (`25`/page), external `ClientGmailRelay` `pollEvents` (up to `10` pages/sync via `partial` + `nextCursor`), and Microsoft 365 Graph polling within a **`250s` poll cutoff (`DELIVERABILITY_MAX_POLL_RUNTIME_MS`)**, persists `2`-hour resume cursors (`DELIVERABILITY_POLL_CURSOR_*`) on partial runs, and commits Phase 3 sheet writes under short `ScriptLock`.
* **Unbounded Ranges, Auto-Upgrade & Count Reconciliation:**
  * `setupEmailEventsTab_()`: Enforces the 11-column event schema (`event_id`..`reason`), strict dropdown validations and formats on **unbounded column ranges (`D2:D`, `F2:F`, `G2:G`, `I2:I`, `J2:J`)** so rows past 1,000 and 5,000 retain formatting/validations.
  * `ensureDeliverabilityDashboardCurrent_()`: Automatically upgrades legacy `$1000`-capped `Email Deliverability` sheets inside `openEmailDeliverabilitySheet()`, `refreshDeliverabilityFilterDropdowns_()`, and `runEmailDeliverabilitySync_()` while preserving `B3`/`D3` filters.
  * `setupEmailDeliverabilityDashboardTab_()`: Builds unbounded formulas (`EmailEvents!...$2:$...`) across filter-aware `Latest Event` (`I1:J1` `MAX`/`MAXIFS` w/ `"No Events Yet"` guard), `B3`/`D3` filters (`F3:J3` Active Scope), 5 Headline KPIs (`A7`, `C7`, `E7`, `G7`, `I7`), 3 Rate Breakdown Tiles (`A11`, `D11`, `G11`), 3 Breakdown Tables & Charts (`A15:J29` + Column Chart `L13`; `A33:E47` + Donut Chart `L31`; `A51:E80` + Column Chart `L49`), plus the **`COUNT RECONCILIATION (EMAILEVENTS VS. REPORT)` panel (`Rows 82–89`)**:
    * `D84`: `EmailEvents Last Populated Row`
    * `D85`: `Total Events in EmailEvents (All Scopes)`
    * `D86`: `Scoped Events in EmailEvents (Matching Filters)`
    * `D87`: `Report KPI Total (Sent + Delivered + Hard + Soft + Replied)`
    * `D88`: `Campaign Comparison Table Total (B15:F29)`
    * `D89`: `Reconciliation Status` (`RECONCILED` green vs. `MISMATCH` red conditional formatting)
* **Event Ingestion, M365 Hardening & Client-Scoped Auto-Suppression:**
  * `recordEmailEvent_()`: Atomic (`ScriptLock`) idempotent single-event writer using deterministic `SHA-256` `event_id`s (`buildEmailEventId_()`).
  * `syncEmailDeliverabilityEvents()` (top menu / hourly trigger) & `syncEmailDeliverabilityFromSidebar(clientFilter, campaignFilter)` (client/campaign-scoped silent sidebar wrapper returning `hasWarnings` cleanly): Polls Local Gmail, External Client Gmail Relays (`v2.4`), and Microsoft 365 Graph (`Prefer: IdType="ImmutableId"`, `MS_SENDER_EMAIL` fallback, `isDraft === true` filtering, optional Exchange Message Trace v1.0, Exchange NDR parsing, `<Message-ID>` normalization, `rfcMessageId`/`inReplyTo` matching, and `byRecipientList` multi-campaign attribution).
  * `appendSuppressedEmailsToLists_()`, `autoSuppressHardBounces_()`, and `autoSuppressOptOutReplies_()` write `Hard` bounces (`Suppression - Email`) and quoted-thread-safe Opt-Out replies (`Suppression - Opt-Out Email`, `extractNewReplyTextOnly_()`, `detectOptOutUnsubscribeReply_()`) into **6-column `Lists & Settings`** with client-scoped deduplication, `Reason / Source`, and ISO timestamps (`getStudioDeliverabilityIsoTimestamp_()`), and update `Prospect Review Queue` strictly within matching Client / Owner scope (`syncQueueWithHardBounceSuppressions_()`, `syncQueueWithOptOutSuppressions_()`).
* **Over-1000-Row Test Suite & Triggers:** Exposes `buildEmailEventsOver1000TestFixture_()`, `seedDeliverabilityOver1000Fixture()`, `cleanupDeliverabilityOver1000Fixture()`, and `testDeliverabilityBeyondRow1000(keepFixture)` (verifying `1,020` rows ending past row `1000` across KPIs, `Latest Event`, 3 chart tables, `Count Reconciliation = RECONCILED`, and `queryEmailDeliverabilityMetrics()`), plus duplicate-safe `installDeliverabilitySyncTrigger()`.

### `ClientGmailRelay.gs` (`ClientWorkspaceGmailRelay.md` — Standalone External Client Template v2.4)
* **Role:** Deployed as a standalone Google Apps Script Web App inside an external client's own Google Workspace account so outreach drafts, direct sends, and deliverability event polling execute inside the **client's own Gmail mailbox and domain** without granting agency access to their full Workspace.
* **v2.4 Capabilities:** Authenticates via `RELAY_SECRET` in client Script Properties (`CLIENT_{NAME}_GMAIL_RELAY_SECRET`); honors `senderName`, verified `Send mail as` aliases (`GmailApp.getAliases()` w/ primary mailbox fallback), and `replyTo`; separates pre-send draft creation from `draft.send()` (returning `ambiguous: true` on `.send()` errors); and handles paginated `pollEvents` (`~18s` internal budget under master's `30s` HTTP timeout returning `partial` + `nextCursor`, `promotedDrafts` w/ no 50-draft cap, `bounces`, and `replies` with `inReplyTo` + stripped `bodySnippet` max 500 chars for Opt-Out Reply Guard).

### `PilotSandboxRunner.js` (Client-Isolated Simulator & Option A Full Wipe)
* **Role:** Runs an authentic end-to-end simulation (`PILOT-CMP-001` under client `"Pilot Acme"`) across all 15 tabs, enforces the **Option 2A** `Human Review Status === 'Accepted'` gate in `processSecurityApprovalAndDrafts()` (with `getPilotCompanyDatabaseRecords()` `'Qualified'`/`'Disqualified'` & `getPilotCompaniesData()` `'Accepted'`/`'Rejected'`), optionally tests client Gmail relay routing, logs sample API/verifier usage tagged `[Client: Pilot Acme]`, seeds 11 multi-day deliverability events (`PILOT-EVT-001`..`011`) into `EmailEvents` via `writePilotDeliverabilityEvents_()`, and updates `Dashboard` Rollup non-destructively.
* **Option A Full Wipe (`cleanupPilotDataFromRealSheets()`):** Removes zero-trace of all `PILOT-*` and `Pilot Acme` test data across all 15 tabs (including `EmailEvents`, `Dashboard` Rollup rows, `Agent Settings` client block `CLIENT_PILOT_ACME_*`, `Lists & Settings` entries, `API_Usage_Log`, `Execution Logs`, and `Campaign Configuration`), resets `Email Deliverability` `B3`/`D3` if pointing to `Pilot Acme` / `PILOT-*`, refreshes dropdown validations, and restores the active production campaign (or resets cleanly to `Standby`).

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
   * **Rows 3–16:** 13-Row KPI Matrix (`A3:D16`) including `Operating Department` (`Client Owner` / `Local Owner`), live `COUNTIFS` metrics (`Rows 8–11` & `C12`: `Companies Discovered & Qualified`, `Persona Leads Identified`, `Outreach Drafts Created`, `Suppressed / Blocked Records`), `Primary AI Model Configured` (Row 13), `Email Verifier Configured` (Row 14), `Search API Configured` (Row 15), and `B2B Contact DB Configured` (Row 16).
   * **Rows 17–18+:** `Campaign Performance Rollup` (`Row 17` Title, `Row 18` Headers `A18:G18` with Col F = `Outreach Drafts Created`, `Row 19+` Data w/ live `COUNTIFS` in `E:F`) **auto-filtered on Col C (`Department`) by Selected Client / Owner**.
2. **`EmailEvents`** *(11 Canonical Cols `A:K` — Auto-Filtered by Active Campaign ID)*
   * Centralized deliverability event ledger (`event_id`, `client_id`, `campaign_id`, `provider`, `provider_message_id`, `event_type`, `event_date`, `recipient`, `smtp_code`, `bounce_type`, `reason`) with **unbounded validation & format ranges** (`D2:D` `['Gmail', 'Microsoft 365']`, `F2:F` `['Sent', 'Delivered', 'Bounced', 'Replied']`, `J2:J` `['Hard', 'Soft']`, `G2:G` `yyyy-mm-dd hh:mm:ss`, `I2:I` plain text `@`).
3. **`Email Deliverability`** *(Dynamic Unbounded Analytics, Charts & Count Reconciliation)*
   * **Row 1:** Title Banner (`A1:G1`), `Latest Event` (`H1`, formula in `I1:J1` using `MAX`/`MAXIFS` across `EmailEvents!G2:G` with `"No Events Yet"` guard).
   * **Filter Bar (Row 3):** `B3` Client Filter (`All Clients` + registered clients), `D3` Campaign Filter (`All Campaigns` + campaigns), `F3:J3` Active Scope.
   * **Headline Tiles (Rows 5–7):** `Sent` (`A7:B7`), `Delivered` (`C7:D7`), `Hard Bounces` (`E7:F7`), `Soft Bounces` (`G7:H7`), `Replies` (`I7:J7`).
   * **Performance Breakdown (Rows 9–11):** `Bounce Rate` (`A11:C11`), `Delivery Rate` (`D11:F11`), `Reply Rate` (`G11:J11`), formatted `0.0%`.
   * **Breakdown Tables & Charts (`Cols A–J` + Charts in `Col L`):** Campaign Comparison (`Row 13` banner, `Row 14` headers, data `A15:J29` + Column Chart `L13`), SMTP Error Distribution (`Row 31` banner, `Row 32` headers, data `A33:E47` + Donut Chart `L31`), and Daily Sending Volume (`Row 49` banner, `Row 50` headers, data `A51:E80` + Column Chart `L49`).
   * **Count Reconciliation (`Rows 82–89`):** `EmailEvents Last Populated Row` (`D84`), `Total Events` (`D85`), `Scoped Events` (`D86`), `Report KPI Total` (`D87`), `Campaign Comparison Table Total` (`D88`), and `Reconciliation Status` (`D89`: `RECONCILED` green vs. `MISMATCH` red).
4. **`API_Usage_Log`** *(10 Canonical Cols `A:J` — Auto-Filtered by Active Campaign ID)*
   * `Timestamp` (`yyyy-mm-dd hh:mm:ss`), `Campaign ID`, `Service Name`, `Operation`, `HTTP Status`, `Input Tokens / Units`, `Output Tokens`, `Est. Cost ($)`, `Status`, `Details / Error` (tagged `[Client: {Name}]`, `[Model: ...]`, and `[LogID: ...]`).
5. **`Campaigns`** *(Locked 28 Cols `A:AB` — Auto-Filtered by Client / Owner Col C)*
   * Master campaign registry. Col C = `Department` (dynamic Client dropdown from `Lists & Settings`), Col D = `Status`, Cols H & J–M formatted as plain integer (`0`), Col V = `Email Sender Provider` (9 options including Microsoft 365), Col AA = `Campaign Config JSON` (extended attributes: `searchProvider`, `searchEndpoint`, `b2bDbProvider`, `b2bDbEndpoint`, `senderEmail`, `replyToEmail`, `personasPerCompany`, `presetNeed`, `inc*` toggles).
6. **`Company Intelligence`** *(25 Cols `A:Y` — Auto-Filtered by Active Campaign ID)*
   * Account enrichment profiles. **Option 1A:** Text research fields output `'N/A'` when disabled (`INCLUDE_* = FALSE`) and `'Not found'` when company-specific evidence is absent; Col J (`ESG Reporting Maturity`) outputs `'Early Stage'`, `'Developing / Spreadsheet-reliant'`, `'Developing'`, `'Mature'`, `'Advanced'`, or `'N/A'`; Col Q (`eValuater Solution Fit`) outputs `'High'`, `'Medium'`, `'Low'`, or `'Disqualified - Direct Competitor'`. **Verification vs. Qualification Separation & Option 2A:** Col V (`Verification Status`: `'Verified'` when B2B/Search/AI-grounded, `'Needs review'`/`'Unverified'` when ungrounded—never overwritten with `'Disqualified'` solely for low score) stays strictly separate from Col W (`Human Review Status`: `'Accepted'`, `'Pending'`, `'Rejected'`), which gates Agent 2.
7. **`Persona Leads`** *(29 Cols `A:AC` — Auto-Filtered by Active Campaign ID)*
   * Decision-maker profiles and email intelligence. Col I = `Persona Type`; Col S = `Review Status` (`Ready for Outreach`, `Needs Review`, `Approved`, `Rejected`, synced bi-directionally with `Prospect Review Queue`); Col Y = `Email Verification Status` (`valid`, `risky`, `invalid`, `catch-all`, `unverified`).
8. **`Persona Mapper Settings`** *(43 Cols `A:AQ` — Auto-Filtered by Active Campaign ID Col A)*
   * Agent 2 parameters & scoring weights (`39` core cols `A:AM` + `4` trailing cols: `AN: Search Provider`, `AO: B2B DB Provider`, `AP: Sender Email`, `AQ: Personas Per Company`; Cols I, Z–AB, AI, AQ formatted as `0`; weight cols formatted as `0%`).
9. **`Prospect Review Queue`** *(50 Cols `A:AX` — Auto-Filtered by Active Campaign ID)*
   * Human-in-the-loop outreach staging (`45` base cols `A:AS` + `3` trailing tracking cols `AT: Dispatch Mode`, `AU: Thread / Message ID` [`@` plain text], `AV: Draft Created At` [`yyyy-mm-dd hh:mm:ss`] + `2` compliance provenance cols `AW: Jurisdiction` [`'Unknown'` when country missing; `'Other (<country>)'` outside Canada/US/UK/EU], `AX: Lawful Basis / Provenance` [email-source provenance: `Public Web Source`, `B2B Database (...)`, `Pattern Match (Corporate Domain)`, or `Unknown / Not Found`]). Validated status cols: Col R `Review Status`, Col V `Human Approval Status`, Col Y `Send Status` (`Queued`, `Draft Created in Gmail`, `Draft Created`, `Sent`, `Pushed to Sequencer`, `Suppressed - Not Sent`, `Draft Failed`), Col AP `Compliance Status`, Col AQ `Suppression Check`.
10. **`Campaign Configuration`** *(Locked 38 Vertical Parameters, Rows 2–39)*
    * Active campaign configuration key-value view. Row 2 = `CAMPAIGN_ID`, Row 4 = `DEPARTMENT` (dynamic Client dropdown), Rows 23–24 = `EMAIL_SENDER_PROVIDER` / `DISPATCH_MODE` (9 validated options including Microsoft 365), plain integer format (`0`) on numeric parameters (`B8`, `B10:B13`).
11. **`Company Database`** *(11 Cols `A:K` — Auto-Filtered by Active Campaign ID Col J)*
    * Master discovered account directory: `10` core cols `A:J` (`Company ID`..`Campaign ID` for Scenario B multi-campaign deduplication; Col I `Status`: `'Qualified'`, `'Needs Review'`, `'Disqualified'`) + trailing `Col K: Persona Mapping Status` (`YYYY-MM-DD | N Personas`, `0 Personas (30d cooldown)` on completed empty searches, or `Failed Run (...)` for immediate retry).
12. **`Research Evidence`** *(9 Canonical Cols `A:I` — Auto-Filtered by Active Campaign ID)*
    * Grounded audit trail (`Evidence ID`, `Campaign ID`, `Entity Name`, `Entity Type` (`Company` / `Persona`), `Search Query Used`, `Grounding Evidence URL`, `Extracted Snippet / Signal`, `Verification Score`, `Date Captured` `yyyy-mm-dd hh:mm:ss`).
13. **`Agent Settings`** *(4 Cols `A:D` — Auto-Filtered by Active Client / Owner Col A)*
    * `Category`, `Setting Key`, `Value`, `Status / Description`. Holds `Growth Target` defaults (24 rows, obsolete `EMAIL_VERIFICATION_API_KEY` removed) + auto-generated `"Client: {Name}"` blocks (21 rows per active external client covering AI, Search APIs, B2B DBs, Verifiers, Sequencers, Gmail Relay, Microsoft 365, and editable per-client `DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, and `DAILY_SEND_LIMIT`).
14. **`Execution Logs`** *(6 Canonical Cols `A:F` — Auto-Filtered by Active Campaign ID)*
    * Timestamped pipeline execution audits (`Timestamp` `yyyy-mm-dd hh:mm:ss`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`), including `AI_MODEL_FALLBACK`, `COMPANY_NEEDS_REVIEW`, `PERSONA_COMPANY_FAILED`, `PERSONA_MAPPING_FAILED`, `OUT_OF_CREDITS_BYPASS`, `SERVICE_BYPASSED`, `SUPPRESSION_EXCLUDED`, `DISPATCH_AMBIGUOUS_PAUSED`, and `OUTREACH_INFLIGHT_RECOVERED`.
15. **`Lists & Settings`** *(6 Cols `A:F`: `List name`, `Value`, `Active status`, `Client Scope`, `Reason / Source`, `Date Added`)*
    * Client registry (`Client - Account` pinned cleanly at the top: `Growth Target` -> Active A–Z -> Inactive A–Z) + Whitelist and client-scoped Suppression rules (`Suppression - Domain`, `Suppression - Email` [incl. auto-suppressed invalid/hard-bounced emails], `Suppression - Competitor Domain`, `Suppression - Opt-Out Email` [incl. opt-out replies], `Suppression - Internal Exclusion`).

---

## Capability-Adaptive Discovery, Review Gate, Persona Mapping & Deliverability Flow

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
        │ • Batches safely at min(25, remainingNeeded) w/o capping total limit. │
        │ • Stage 1 (B2B DB): Apollo ($0.00) / Hunter ($0.00) / PDL ($0.100/rec)│
        │   / Custom HTTPS (30s bounded HTTP timeouts).                         │
        │ • Stage 2 (Search API): 1-2 Free-Tier-safe site:/keyword queries (30s │
        │   timeouts + exact unit budget reservations).                         │
        │ • Stage 3 (Primary AI): EnableWebSearch=false on Search hit; honors   │
        │   INCLUDE_* ("N/A" disabled, "Not found" missing, no boilerplate).    │
        │ • Stage 4: Deterministic headcount & evidence gates; separates Tab 6  │
        │   Verification Status (grounding-only) from Tab 11 Status & Human     │
        │   Review="Pending" (Option 2A), & logs Tab 12 Research Evidence.      │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │  Human Company-Review Gate (Option 2A — Code.js / Company Tabs)       │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • Operator reviews discovered companies in Tab 6 / Tab 11 & marks     │
        │   Human Review Status = "Accepted" (or "Approve Selected Companies"). │
        │ • Agent 2 requires BOTH Company Database.Status="Qualified" AND       │
        │   Company Intelligence.Human Review Status="Accepted".                │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │   PersonaMapper.js + PersonaEnrichment.js (Agent 2: 5-Stage Funnel)   │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • Stage 0: O(1) Budget Cap & AI Key; 250s batch cutoff + 15s AI buffer│
        │   30s REST timeouts; 30d cooldown only on completed 0-persona runs    │
        │   (Failed Run retries immediately without overwriting Tab 6).          │
        │ • Stage 1: Search API + B2B Discovery + AIProvider.js (WebSearch OFF  │
        │   on Stage 1 hits; Option 1A upgrades "Not found" cells & ignores     │
        │   missing/N/A fields in outreach hooks/copy).                         │
        │ • Stage 2: Real-name & URL sanitization, Campaign Dedup & Suppression.│
        │ • Stage 3-4: Zero Double-Verification Cost-Ordered Waterfall:         │
        │     1. Domain-Pattern Memory / Public Email + Verifier (if valid ->   │
        │        SKIP B2B DB)                                                   │
        │     2. B2B DB (Apollo -> Hunter -> PDL; if verified -> SKIP Verifier) │
        │     3. Pattern + Verifier (+ 1-retry alternate) or safe Unverified    │
        │ • Stage 5: Writes Tabs 6, 7, 9 (neutral fallback copy + source-based  │
        │   AW:AX provenance/Unknown jurisdiction), 12; suppresses invalids.    │
        └───────────────────────────────────────────────────────────────────────┘
                     │  (Queue Review / Guarded Approval / Manual Verify Rescue in Tab 9)
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │  EmailSender.js + EmailDispatchers.js (Leased Batch & 90d TTL Gate)   │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • OUTREACH_BATCH_LEASE (90s TTL) + 260s batch cutoff + 75s row budget │
        │   (45s Relay/Sequencers/Webhook, 25s Entra OAuth2, 35s M365 Graph).   │
        │ • Step B short lock checks live eligibility, 6-col suppressions, &    │
        │   90-day Verification TTL Gate (pauses unverified / >90d stale rows)  │
        │   before reserving OUTREACH_INFLIGHT_RESERVATION (runId).             │
        │ • Definite pre-send errors -> Draft Failed; ambiguous timeouts/5xx -> │
        │   DO NOT AUTO-RETRY: + durable guard (never blindly double-sends).    │
        │ • Dispatches Local Gmail, ClientGmailRelay (v2.4), M365 Graph &       │
        │   Sequencers w/ CASL Footer, AT:AV IDs & Sent logged outside lock.    │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────────────────────────────────────────────────────┐
        │                   EmailEventsDeliverability.js                        │
        ├───────────────────────────────────────────────────────────────────────┤
        │ • 6-min DELIVERABILITY_SYNC_LEASE + 250s poll cutoff + 20s-30s HTTP   │
        │   timeouts outside ScriptLock + 2h resume cursors + Phase 3 commits.  │
        │ • Unbounded EmailEvents ranges + ensureDeliverabilityDashboardCurrent_│
        │   auto-upgrade + M365 ImmutableId & Exchange NDR parsing.             │
        │ • Auto-Suppresses Hard Bounces & Quoted-Thread-Safe Opt-Out Replies   │
        │   into 6-col Lists & Settings + Prospect Review Queue.                │
        │ • Drives Tab 3 (`Email Deliverability` + 3 Charts + Rows 82-89 Count  │
        │   Reconciliation: RECONCILED vs MISMATCH) & Sidebar Snapshot.         │
        └───────────────────────────────────────────────────────────────────────┘
                     │
                     ▼
        ┌───────────────────────┐
        │  Dashboard & Sheets   │ ──> Updates KPIs (live COUNTIFS Rows 8-11 & 13-16), Client-Filtered
        └───────────────────────┘     Rollup (Row 18+), Execution Logs (A:F) & API_Usage_Log (O(1) Ledger).