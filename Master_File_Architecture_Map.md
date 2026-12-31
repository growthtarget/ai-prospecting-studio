# Growth Signal (v2.0) — Master File & Architecture Map
*(Formerly AI Prospecting Studio + Persona Mapper)*

> **Live Status Note:** Reflects all Stage 1 (ESG cleanup, unified `60/40` scoring, `16`-col `Company Intelligence`, `30`-col `Persona Mapper Settings`, `31`-param `Campaign Configuration`, Email 1 Skill Path A/B), Stage 2 (`54`-col `Prospect Review Queue`, Drafts-Only Email 2/3 follow-ups, reply classifier, OOO pause & neutral digest alerts), **Reliability & Efficiency Milestone** (`gemini-helium` support, `gemini-3.8-flash` default alignment, cost-aware downward cascading, fail-fast HTTP `402` handling & audit cache, `AutoPipeline` Gemini `401–429` fatal guards, canonical `normalizeSourceUrl_()`, provider-agnostic `8`-company batch alignment & `$0.00` B2B ICP pre-filtering, resilient `PersonaMapper` JSON wrapper parsing, and `PersonaEnrichment` pattern/Hunter rescue upgrades), and the **Growth Signal Standalone Web App Launch** (`appsscript.json` Web App manifest + upgraded scopes, `WebApp.js`, `WebAppBackend.js`, `Styles.html`, `Index.html`, `App.html`, `ReportView.html`, unified `getMasterSpreadsheet_()` headless routing across all operational modules, ID-based triage/verification/hold-resolution wrappers, `PropertiesService` `500KB`/`9KB` quota monitor, and ephemeral client-side Report Studio). Verified by **`217` offline checks** (`runOfflineSampleChecks()`), live `CMP-007` Auto Pipeline verification, and live **Growth Signal** Web App deployment (`RECONCILED`, `Client-Safe`, `0B PropertiesService Blobs`, standalone HTML export verified on `CMP-007`). *(`PilotSandboxRunner.js` has been deleted from the repository.)*

---

## 1. Growth Signal Web App Layer (Standalone Cockpit — `v2.0`)

### `WebApp.js` (Web App Entrypoint, Auth Gate & Read-Only Bootstrap)
* **Role:** Serves the standalone **Growth Signal** Web App (`doGet(e)` → `Index.html`) under `executeAs: "USER_DEPLOYING"`, `access: "MYSELF"` (`connect@growthtarget.com`), with zero native Sheet-UI dependency.
* **Key Functions:**
  * `assertWebAppAuthorizedUser_()`: Fail-closed session check verifying `Session.getActiveUser().getEmail()` matches the deploying owner email (or optional comma-separated `WEBAPP_ALLOWED_EMAILS` Script Property). Rejects unauthorized/blank sessions with a static Access Denied page before loading data.
  * `registerMasterSpreadsheetId_()` & `getMasterSpreadsheet_()`: Automatically caches `MASTER_SPREADSHEET_ID` into Script Properties on `onOpen()` / Sheet-context access and resolves `getActiveSpreadsheet() || getActive() || SpreadsheetApp.openById(MASTER_SPREADSHEET_ID)` so headless Web App requests never receive `null`.
  * `safeToast_()`: Headless-safe `ss.toast()` wrapper (no-ops cleanly outside Sheets UI).
  * `includeWebAppPartial_(filename)` & `serializeWebAppJson_(val, fallback)`: Serves HTML partials (`Styles`, `App`, `ReportView`) and escapes `<`, `>`, `&`, `\u2028`, `\u2029` for safe template bootstrapping.
  * `getGrowthSignalBootstrap(clientName, campaignId)`: Strictly **read-only** bootstrap returning auth state, sorted Active/Inactive clients (`sortGrowthSignalClients_()` — `"Growth Target"` pinned first, then Active A–Z), campaigns + `configsMap`, `_jsonCorrupt` flags + `corruptCampaignIds`, `sheetActiveCampaignId`, compact `AUTO_PIPELINE_LAST_RESULT` (incl. `tickCount`, `statusCode`, numeric `counts` — zero blobs), and active trigger/lease states **without** mutating Google Sheet filters.

### `WebAppBackend.js` (Headless API Facade — Zero `PropertiesService` Blobs)
* **Role:** Auth-gated, JS-filtered API layer (never relying on Sheet native filter visibility since `Range.getValues()` ignores sheet filters) exposing read/mutation endpoints for all 9 cockpit views while enforcing all 15 sheet schemas, `CLIENT_{NAME}_*` isolation, Drafts-Only safety, and zero secret exposure.
* **Key Constants (Exact Sheet Validation Parity):** `WB_ALLOWED_CAMPAIGN_STATUSES_` (`Draft`, `Active`, `Paused`, `Completed`, `Pilot Active`), `WB_ALLOWED_SUPPRESSION_LIST_NAMES_` (`6` non-client `Lists & Settings` types), `WB_ALLOWED_SEQUENCE_STATUSES_` (`10` exact `Prospect Review Queue` Col `AZ` strings with exact em-dashes/hyphens, never `"Sales Qualified"`).
* **Endpoints by Cockpit Area:**
  * **Overview + Deliverability:** `getOverviewAndDeliverabilityPage(filters, pagination)` (live `Campaigns` rollup, `getDeliverabilityOverviewAndEvents_()`, client budget snapshot, provider readiness booleans, runtime state), `updateCampaignStatusFromWebApp(campaignId, newStatus)` (cancels Auto trigger on `Paused`/`Completed`/`Draft`), `setMasterSheetActiveCampaign(campaignId)` (explicit Sheet-filter sync separate from read-only browsing), `syncDeliverabilitySheetFilters(clientFilter, campaignFilter)`.
  * **Discovery & Review:** `getDiscoveryPage(campaignId, filters, pagination)` (joins `16`-col `Company Intelligence`, `11`-col `Company Database`, and `Research Evidence` counts; flags `option2aEligible`, `option2aGateMismatch`, `isPathBLowEvidence`, `isDirectCompetitor`, and `wbParseCooldownInfo_()`), `getCompanyEvidenceDetail(campaignId, companyId, companyName)`, `clearCompanyPersonaMappingStatus(campaignId, companyIds)` (clears Col `K` cooldown/stopped locks).
  * **Personas & Queue (`>90d TTL` & `AW:AX`):** `getPersonasAndQueuePage(campaignId, viewMode, filters, pagination)` (`queue` `54`-col or `personas` `29`-col view; computes `wbCalcVerificationAge_()`, `wbIsUnknownProvenance_()` on `AW:AX`, Path A/B indicator, word count, `wbHasPlaceholderOrSentinel_()`, `wbIsUncertainSendError_()`, and read-only `approvalBlockReason`), `updateProspectQueueRow(campaignId, rowIdentifier, patch)` (header-based writes under `DocumentLock` for Email 1 copy, `AW:AX`, `AY:BB`, and `Reviewer Notes`).
  * **Outreach / Suppressions:** `getOutreachAndSequenceConsole(campaignId, filters)` (`getOutreachQueueReadiness_()` + `AY:BB` sequence rows w/ due-now & `>90d` flags), `getSuppressionsPage(clientName, filters, pagination)`, `mutateSuppressionEntries(clientName, action, payload)` (`ADD`, `TOGGLE_STATUS`, `DELETE` preserving `6`-col `Lists & Settings` + `sortListsAndSettingsTab_()`).
  * **Config / Logs:** `saveAndActivateCampaignFromWebApp(payload)`, `getLogsAndSettingsPage(clientName, logType, filters, pagination)` (JS-filtered `Agent Settings` hiding raw secrets + paginated sanitized `API_Usage_Log` & `Execution Logs`), `updateClientGuardrailSettings(clientName, updates)` (strictly numeric/boolean guardrails only), `rebuildApiDailyLedgerFromWebApp()`.
  * **Report Studio (Ephemeral JSON Only):** `getReportStudioPayload(reportConfig)` — fail-closed single-client scope (`campaign`, `client_portfolio`, `deliverability`), **`redactInternalCosts: true` by default** (`costSummary` & `scoreRationale` omitted when redacted), funnel metrics, deliverability + reconciliation status (`RECONCILED` / `MISMATCH`), `AY:BB` summary, top 20 accounts, top 30 evidence highlights, **0 bytes persisted in `PropertiesService`**.
  * **System / Ops:** `manageClientWorkspace(action, payload)` (`LIST`, `ADD`, `SET_STATUS` triggering `cancelAutoPipelineIfMatching_()` on deactivation, `CHECK_READINESS` booleans only via `wbGetProviderReadiness_()`), `getTriggersLeasesAndQuotaStatus(clientName)` (triggers, leases, `PropertiesService` `500KB`/`9KB` quota stats, 7-day upcoming follow-ups/OOO returns), `runHeadlessDiagnosticsSuite(includeOfflineChecks, includeOver1000Test)`.

### `Styles.html` (Dark Web 3.0 Cockpit CSS & `@media print`)
* Pure CSS3 inside `<style>` with zero external CDNs or build tools: obsidian/slate canvas (`#090d16` / `#0f172a`), hairline glass borders (`rgba(148, 163, 184, 0.16)`), cyan/violet accents, monospace tabular classes (`.mono`, `.code-id`, `.ttl-age`, `.budget-num`, `.delta-num`), emerald/amber/rose status pills, crimson lock banners (`MISMATCH`, `DO NOT AUTO-RETRY:`, inactive client, `_jsonCorrupt`), top telemetry bar, collapsible left navigation rail + **System / Ops** section, sticky-header tables, slide-over drawers, modals, SVG chart containers, and crisp white `@media print` rules for **Report Studio**.

### `Index.html` (Standalone Web App Shell & Mount Points)
* Loads `<?!= includeWebAppPartial_('Styles'); ?>`, `<?!= includeWebAppPartial_('App'); ?>`, and `<?!= includeWebAppPartial_('ReportView'); ?>`, with safe `serializeWebAppJson_()` server bootstrap injection and fallback to `google.script.run.getGrowthSignalBootstrap(...)`.
* Contains the top telemetry bar (client/campaign read-only switchers, `Set Active on Sheet`, status/mode/scope pills, live spend vs cap, active lease chip, Master Sheet link), global lock/alert banners (auth/mismatch, bootstrap error, inactive client, `_jsonCorrupt`, campaign status lock, `D89 === 'MISMATCH'`, `DO NOT AUTO-RETRY:`, fatal AI `401–429` halt), 9-view navigation rail (6 Cockpit views + 3 System/Ops views), Company & Prospect slide-over drawers, and 4 modals (**typed-`YES` Live Direct Send modal** double-gated to Active + Direct channel, Catch-All/Risky approval confirmation, Hold Resolution mailbox-check modal, Generic Confirm modal). Defines XSS-safe `window.GS` helpers (`esc`, `safeUrl`, `setText`, `toast`, `navigate`, drawers/modals).

### `App.html` (Client-Side Cockpit Logic & Pure-DOM SVG Charts)
* Wires all 9 views (except Report Studio logic in `ReportView.html`) using pure DOM creation (`GS.h()` + `textContent` + `GS.safeUrl()` — **zero raw `innerHTML` concatenation**) and `document.createElementNS` SVG charts (`renderBarChart`, `renderDonutChart`).
* Features 20s compact `AUTO_PIPELINE_LAST_RESULT` polling, read-only browsing vs explicit `Set Active on Sheet`, legacy `'Google Workspace (...)'` sender label normalization in Config, in-place Prospect drawer warning refresh on save, initial spend chip fetch on non-Overview deep links (`?page=...`), ID-based bulk/single triage & verification, Drafts-Only drafting (`runSafeDraftsForCampaign`), typed-`YES` Direct Send (`runManualDirectSendForCampaign`), and `DO NOT AUTO-RETRY:` resolution (`CONFIRM_ALREADY_SENT` vs `CONFIRM_NOT_SENT_REQUEUE`).

### `ReportView.html` (`window.GrowthSignalReportView` — Ephemeral Report Studio)
* Uses explicit `google.script.run.withSuccessHandler(...).withFailureHandler(...).getReportStudioPayload(...)` callbacks with inline error rendering and strict client-match verification.
* Clears stale previews immediately on client/campaign/scope switch (preventing cross-client bleed), supports 3 scopes (`Single Campaign`, `Active Client Portfolio`, `Deliverability & Sequence Audit`) and 4 templates (`Executive Client Brief`, `Account & Evidence Dossier`, `Deliverability & Sequence Health`, `Internal Cost & ROI Summary`).
* Keeps **Redact Internal API Costs & Score Rationales ON by default** (explicit confirmation required to disable or export unredacted data), stamps `MISMATCH` banners inside both preview and exports, renders pure-DOM SVG Funnel / Daily / SMTP / Cost charts, and generates ephemeral client-side downloads: **Print / PDF (`window.print()`)**, **CSV Data Pack** (formula-injection hardened), and **Standalone HTML** (escaped via `GS.esc`/`GS.safeUrl` + `XMLSerializer` for SVGs) — **0 bytes stored in `PropertiesService`**.

---

## 2. Core Navigation, Sheet UI & State Management

### `Code.js` (Core, Multi-Client Isolation, Native Filter Engine & Headless Triage/Audit)
* **Role:** Manages the Google Sheets top menu (`onOpen()`, which also calls `registerMasterSpreadsheetId_()`), `onEdit()` bi-directional sync (`Dashboard`, `Campaigns` Col B Name & Col D Status, `Company Database.Status` <-> `Company Intelligence.Human Review Status`, `Prospect Review Queue` `Review Status` -> `Persona Leads` Col S, `Email Deliverability` filter reset, `Lists & Settings` 6-col sorting + Auto trigger cancellation on deactivation), active campaign state (`getStudioActiveCampaignId_()`), and the **Multi-Client Isolation & Native View Filter Engine**.
* **Web App Readiness:** `/** @OnlyCurrentDoc */` removed; all spreadsheet calls routed via `getStudioSpreadsheet_()` (delegating to `getMasterSpreadsheet_()`) and unguarded toasts replaced with `safeStudioToast_()`.
* **Headless Web App Wrappers Added:**
  * `collectStudioSpreadsheetAuditReport_(ss, { skipSheetMutations })` + `getStudioSpreadsheetAuditReport(skipSheetMutations)` (shared with `runStudioSpreadsheetAudit()`).
  * `triageCompaniesByIds(campaignId, companyIds, targetStateInput)` (ID-based Option 2A sync under `DocumentLock` + `MANUAL_COMPANY_TRIAGE` log).
  * `triageProspectsByIds(campaignId, prospectIds, targetStatusText, allowCatchAll)` (enforces `getProspectApprovalBlockReason_()`, returns `requiresConfirmation` for `catch-all`/`risky` rows when `allowCatchAll === undefined`, syncs `Persona Leads` Col `S`, logs `MANUAL_PROSPECT_TRIAGE`).
* **Isolation, Weights & Sync:** Fail-closed `resolveClientScopedSecret_()`, `resolveCampaignClientName_()`, `isLocalAgencyClient_()`, `normalizeClientPropertyPrefix_()`, `isStudioValidSecretValue_()`, `assertCampaignRunnable_()`, `cancelAutoPipelineIfMatching_()`, `resolveValidatedCompanyFitWeights_()` (`60/40` default), `PERSONA_MAPPER_26_CORE_HEADERS` / `PERSONA_MAPPER_30_HEADERS`, `RETIRED_CAMPAIGN_CONFIG_KEYS_`, `getSidebarInitialData()`, `studioDirectSaveCampaignPipeline()` (`31`-param `Campaign Configuration`, `28`-col `Campaigns`, `30`-col `Persona Mapper Settings`, locked `HUMAN_APPROVAL_REQUIRED = 'TRUE'` / `AUTO_SEND_ENABLED = 'FALSE'`), and `executeMasterPersonaMapperSync()`.

### `SheetSetup.js` (Interface, Migrations, Live Formulas & Validation Formatter)
* Initializes, migrates, and formats all **15 tabs** (`#174ea6` on `#e8f0fe`, frozen headers, ISO dates/timestamps, plain `0` numeric formats, unbounded validation ranges where tables grow past 1,000 rows).
* **Web App Readiness:** Routes all 25 spreadsheet lookups through `getSetupSpreadsheet_()`, guards `ss.toast()` via `safeSetupToast_()`, and exposes `runHeadlessSheetsSetup()` (under `DocumentLock` + `assertWebAppAuthorizedUser_()`).
* **Cleaned Schemas:** `Company Intelligence` (`16` cols `A:P`), `Persona Mapper Settings` (`30` cols `A:AD`), `Campaign Configuration` (`31` params, Rows `2–32`, incl. `gemini-helium`), `Prospect Review Queue` (`54` cols `A:BB`, trailing `AY:BB` 10-option `Sequence Status`), `Dashboard` live `COUNTIFS` & Rollup (`E:F`), `Lists & Settings` (`A:F`, 6 cols pinned `Growth Target` → Active A–Z → Inactive A–Z), `Agent Settings` (`A:D`, protected badges, `gemini-helium`, client filter), and `applyWorkflowHeaderNotes_()`.

### `ControlPanel.html` (Sheets `380px` Sidebar UI — Retained Alongside Web App)
* Preserves in-sheet sidebar access for client switching, `Manual Business Needs & Triggers` (incl. `esg_reporting`), `Business Need Fit (%)` / `ICP Fit (%)` (`60/40` default), separate `Email Priority Scoring`, AI selector (incl. `gemini-helium`, default `gemini-3.8-flash`), Search/B2B/Verifier/Sender, CTA presets, `Manual`/`Auto` + `AI QA Critic`, 20s Auto polling, `$0.00` Connection & Budget Audit, live spend meter, and Deliverability Snapshot.

### `Config.js` (Canonical Schema & App Definitions)
* Frozen `APP_CONFIG` holding AI defaults (`GEMINI`, `gemini-3.8-flash`, `gpt-4o`), policy defaults (`defaultPersonasPerCompany: 2`, `zeroPersonaCooldownDays: 30`, `emailVerificationTtlDays: 90`), sequence timing (`sequenceMaxEmails: 3`, `followUp1WaitBusinessDays: 5`, `followUp2WaitBusinessDays: 7`, `oooPauseDays: 7`), endpoints/property keys, pricing table (incl. `'gemini-helium': { inputPer1M: 1.50, outputPer1M: 7.50 }`, `Gemini Search Grounding $0.014`, `OpenAI Web Search $0.010`), and all **15 canonical `sheetDefinitions`**. *(Pricing reminder: `gemini-3.8-flash`'s `$0.75 / $3.75` intro rate ends Dec 31, 2026 and doubles to **`$1.50 / $7.50`** on **Jan 1, 2027**.)*

### `appsscript.json` (Manifest, Web App Config & OAuth Scopes)
* V8 runtime, `America/Vancouver` timezone, Stackdriver logging, `"webapp": { "executeAs": "USER_DEPLOYING", "access": "MYSELF" }`, and **9 OAuth scopes**: `spreadsheets` *(upgraded from `spreadsheets.currentonly` for headless `openById()`)*, `script.container.ui`, `script.external_request`, `script.scriptapp`, `script.send_mail` *(for `MailApp.sendEmail()` alerts/digests)*, `userinfo.email` *(for `Session.getActiveUser().getEmail()` Web App auth & reviewer tracking)*, `gmail.send`, `gmail.compose`, `https://mail.google.com/`.

### `Outreach_Sequence_Skill.md` (Master Copy, Sequence & Reply Rulebook)
* Repository playbook governing Email 1 (Path A cited evidence vs. Path B generic campaign email), **Drafts-Only policy across all 3 emails**, 3-email cadence (`+5` bd / `+7` bd / `+7` d fallback OOO pause, `Re: <Email 1 Subject>`), customer-profile tailoring, and neutral reply evaluation (**no** `"Sales Qualified"` label). Embedded directly in `PersonaMapper.js`, `EmailEventsDeliverability.js`, and `EmailSender.js`.

---

## 3. AI Engine & Multi-Provider Routing Layer

### `AIProvider.js` (Universal AI Router)
* Routes Agent 1, Agent 2, and optional Auto-Triage AI Critic calls to Gemini or OpenAI with fail-closed ownership verification, bounded token/timeout/deadline forwarding, structured JSON extraction, and citation parsing. Stops `/v1/responses` → Chat Completions fallback on timeouts, `401`/`403`/`429`, quotas, credential, or budget errors.

### `GeminiProvider.js` (Google Gemini Engine, `gemini-helium` & Resiliency Cascade)
* Header-only `x-goog-api-key` auth, `redactGeminiSecrets_()`, and `getMasterSpreadsheet_()` fallback routing on `logGeminiExecutionFallback_()` & `isGeminiSearchGroundingEnabled_()`.
* Aligned default **`'gemini-3.8-flash'`** with cost-aware downward cascading (`4-*`/`helium` → `4-hydrogen` → `3.8-flash` → `3.6-flash` → `3.5-flash-lite`; `-lite` never upgrades to Gemini 4).
* `gemini-helium` omits `temperature`, defaults `thinkingLevel: 'low'`, honors explicit `'minimal'`, uses `64K`/`32K` `maxOutputTokens`, and sets `responseMimeType: 'application/json'` only when grounding is OFF.
* Fail-fast HTTP `402` (`isBillingCreditsExhausted`, `OUT_OF_CREDITS`, key-scoped `GEMINI_BILLING_402_<clientKey>_<last6>` cache cleared on `2xx`, `{ halted: true }` alert) + Free-Tier Search Grounding `400`/`403` fallback to `[Standard JSON]`.

### `OpenAIProvider.js` (OpenAI Engine & `/v1/responses` Router)
* Calls `/v1/responses` (and guarded `/v1/chat/completions` fallback) with strict client-scoped `OPENAI_API_KEY`, bounded timeouts (`45s`/`60s`), `temperature` omission on `o`-series / `gpt-5*`, enforced `max_output_tokens` / `max_completion_tokens` (`16384` default, `32768` cap), and atomic pre-flight budget reservations.

---

## 4. Financial Guardrails & Quota Telemetry Layer

### `ApiTracker.js` (Usage Ledger, Atomic Reservations, `$0.00` Audit & Quota Monitor)
* Records every external API call to `API_Usage_Log` (`10` cols) with `[Client: ...]`, `[Model: ...]`, `[LogID: ...]`, and secret redaction (`sanitizeTrackerDetails_()`).
* **O(1) Daily Spend Ledger & Guardrails:** `API_LEDGER_META` + `API_LEDGER_C_{clientKey}` (trimmed `<= 7,500` chars), `API_LOG_Q_{usageId}` overflow queue on `ScriptLock` timeout, atomic `3`-min pre-flight budget reservations (`checkApiBudgetGuardrails_()`), strict per-client daily USD caps, longest-prefix pricing (incl. `gemini-helium` `$1.50/$7.50`), `{ halted: true }` alerts, and `$0.00` Connection & Budget Audit (checking `GEMINI_BILLING_402_<clientKey>_<last6>` after `/models` `200`).
* **Web App Upgrades:** Routes all 12 spreadsheet lookups via `getTrackerSpreadsheet_()`, gates `getClientBudgetSnapshot()` & `runClientConnectionAndBudgetAudit()` with `assertWebAppAuthorizedUser_()`, and adds **`estimateUtf8ByteLength_()`**, **`classifyTrackerPropertyCategory_()`**, **`summarizePropertiesStoreQuota_()`**, and **`getScriptPropertiesQuotaStats_()`** to audit both `ScriptProperties` and `DocumentProperties` against the **`500KB` store / `9KB` key** limits **without ever returning raw property values or secrets**.

---

## 5. Research, Schema, Grounding Parsers & Offline Test Suite

### `ResearchSchema.js`
* Standalone JSON schema definitions used by `ResearchResults.js`, `ResearchStorage.js`, and `ResearchChecks.js` offline checks.

### `ResearchResults.js`
* Parses AI outputs & grounding metadata into `10`-col `Company Database` core rows and `9`-col `Research Evidence` rows with anti-hallucination quality downgrades. Houses the single canonical **`normalizeSourceUrl_()`** across all modules (keeps `example.com` for offline checks) with empty-key guards on `citationsByUrl`.

### `ResearchStorage.js`
* Atomic `ScriptLock` persistence and Scenario B campaign-scoped deduplication for `Company Database` and `Research Evidence`, updated to fall back through `getMasterSpreadsheet_()` / `getStudioSpreadsheet_()` in headless Web App calls.

### `ResearchChecks.js` (`217` Offline Checks — `$0.00` Spend)
* Verifies Sections 1–13 (`185` checks: grounding, schemas, deduplication, evidence binding, Policy 2 gates, signal dates, candidate validation, provider bypasses, batch upsert caching, `AutoPipeline` G/Y/R rules, `60/40` weights, shared JS scoring, Email 1 Path A/B, business-day & OOO date math, reply classification, Email 2/3 drafts, `gemini-3.8-flash`/`gemini-helium`/cascades/`402`/fatal guards, `normalizeSourceUrl_()`, `lastf` + `parseHunterEmailPattern_()`, `>= 2` failure rule, Hunter ISO-2/headcount helpers) **plus Section 14 (`32` Growth Signal Web App checks: `serializeWebAppJson_()`, `sortGrowthSignalClients_()`, `estimateUtf8ByteLength_()`, `summarizePropertiesStoreQuota_()` zero-secret & blob/queue/9KB checks, `wbCalcVerificationAge_()`, `wbIsUnknownProvenance_()`, `wbHasPlaceholderOrSentinel_()`, `wbParseCooldownInfo_()`, `WB_ALLOWED_SEQUENCE_STATUSES_` 10-string parity, `WB_ALLOWED_SUPPRESSION_LIST_NAMES_` 6-item parity, `wbIsUncertainSendError_()`, and `addSenderBusinessDaysIso_()`)**.

---

## 6. Pipeline Agents, Auto Orchestration, Outreach Sequence & Deliverability

### `CompanyDiscovery.js` (Agent 1: Account Discovery & Shared JS Scoring)
* Houses **`resolveSharedCompanyFitWeights_()`** and **`computeSharedCompanyOpportunityScore_()`** (`((Business Need Fit × W_bn) + (ICP Fit × W_icp)) / 100`; `isDirectCompetitor: true` → `0`, `'Disqualified - Direct Competitor'`).
* `batchTarget = Math.min(8, remainingNeeded)` aligned `1:1` to `2 × 4 = 8` Search API domain slots; Apollo (`$0.00`, `per_page <= 100`), Hunter (`$0.00`, `limit: 100` + ISO-2/headcount/exclusion w/ Free-plan fallback), PDL (`$0.100`/rec w/ `must_not`), Custom B2B, and universal `$0.00` ICP pre-filter before Search/AI spend.
* **Web App Upgrades:** Routes lookups through `getDiscoverySpreadsheet_()`, gates `runCompanyDiscoveryFromSidebar()` with `assertWebAppAuthorizedUser_()`, and returns structured `activeTotal`, `companyLimit`, and `remainingNeeded` numeric counts.

### `PersonaMapper.js` (Agent 2 — File 1 of 2: Personas, Email 1 Skill & Headless Verification)
* `16`-col `companies`, `30`-col `settings`, `resolvePersonaAiModel_()` → `'gemini-3.8-flash'`, delegates scoring to `computeSharedCompanyOpportunityScore_()`, resilient array/wrapper JSON parsing, `402` → `'AI Billing / Credits Exhausted (402)'`, canonical `normalizeSourceUrl_()`, Email 1 Path A vs Path B, Option 2A gating, `30`-day cooldown / `Failed Run` retry, `AW:AX` provenance, and `AY:BB` initialization.
* **Web App Upgrades:** Routes lookups through `getPersonaSpreadsheet_()`, gates `runPersonaMapperFromSidebar()`, extracts shared **`executeProspectEmailVerification_()`**, and exposes headless ID-based **`verifyProspectEmailsByIds(campaignId, prospectIds)`** under `DocumentLock` (preserving invalid auto-suppression, local Gmail draft deletion, `>90d` unblocking/rescue, and `Persona Leads` sync).

### `PersonaEnrichment.js` (Agent 2 — File 2 of 2: Search, B2B DB & Email Waterfall)
* Owns domain-pattern memory (`$0.00`, incl. `lastf`, `parseHunterEmailPattern_()`, `first.last -> flast` priority, `>= 2` failure rule), 6-hour `CacheService` Stage-1 cache (`PM_STG1_*`), conditional 2nd Search API query, 1-time-per-company **`Hunter Domain Search` pattern rescue** before PDL/blind guessing, up to `2` alternate verifier attempts when unproven & MX alive (`1` max when proven), and zero double-verification waterfall. Updated `isGeminiSearchGroundingEnabled_()` to fall back through `getMasterSpreadsheet_()`.

### `EmailSender.js` (Outreach — File 1 of 2: Email 1 Queue, Drafts-Only Follow-Ups & Hold Resolution)
* Active-campaign isolated, `90s` `OUTREACH_BATCH_LEASE`, `260s` cutoff, short `ScriptLock` checkpoints, `OUTREACH_INFLIGHT_RESERVATION` + `OUTREACH_PERSISTED_DISPATCH_GUARDS` (`max 50`, `45d` TTL), `DO NOT AUTO-RETRY:` ambiguous-error blocks, client-scoped suppressions, `DAILY_SEND_LIMIT` (`25`/day default), and `90`-day verification TTL across **both Email 1 and Email 2/3 follow-ups** (`createDueFollowUpDrafts_()` — strictly **Drafts Only**, `Re: <Email 1 Subject>`).
* **Web App Upgrades:** Routes lookups via `getSenderSpreadsheet_()` and adds **`runSafeDraftsForCampaign(campaignId)`** (runs Email 1 + due Email 2/3 drafts silently), **`runManualDirectSendForCampaign(campaignId, 'YES')`** (typed-`YES`, `allowDraft: false`, Direct Send/Sequencer channel check), **`getOutreachQueueReadiness_(ss, campaignId)`** (read-only preview over `buildOutreachQueueSnapshot_(..., false)` + due Email 2/3 + `>90d` follow-up blocks + `DO NOT AUTO-RETRY:` holds + `AY:BB` counts + `hasCaslMailingAddress`), **`addSenderBusinessDaysIso_()`**, and **`resolveAmbiguousOutreachHold(campaignId, prospectIdentifier, resolutionAction, operatorNote)`** (`CONFIRM_ALREADY_SENT` vs `CONFIRM_NOT_SENT_REQUEUE` under `ScriptLock` + lease check, clearing `OUTREACH_PERSISTED_DISPATCH_GUARDS` and logging `'Sent'` inline to `EmailEvents` outside `ScriptLock`).

### `EmailDispatchers.js` (Outreach — File 2 of 2: Pluggable Dispatchers & CASL Footer)
* 100% headless routing inside a `75s` per-row budget across local `GmailApp`, external `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph (`ImmutableId`, Entra OAuth2), Smartlead, Instantly, and Custom Webhooks. Classifies definite pre-send vs ambiguous errors and injects client-scoped CASL opt-out footers (`appendCaslOptOutFooter_()`).

### `AutoPipeline.js` (Optional Auto-Triage & Safe Chaining)
* Optional per-campaign `Workflow Mode = Auto` (`allowDraft: false` on `Draft` campaigns) chaining **Discovery → Company Triage → Persona Mapping → Persona Triage → Drafts-Only** (`275s` tick, `+60s` continuation trigger, `AUTO_PIPELINE_RUNNING_STATE` 6m TTL, `autoReleaseDeadEndCompaniesForCampaign_()`, Gemini/OpenAI `401–429` fatal halt guard).
* **Web App Upgrades:** Routes lookups via `getAutoPipelineSpreadsheet_()`, gates `runAutoPipelineFromSidebar()` / `stopAutoPipelineFromSidebar()`, and enriches the single **overwritten** compact `AUTO_PIPELINE_LAST_RESULT` object (`<= 7,500` bytes in `DocumentProperties`, never appends) with `tickCount`, `statusCode`, and numeric `counts` (`discovered`, `coGreen/Yellow/Red`, `mapped`, `pGreen/Yellow/Red`, `draftsCreated`, `slotsFreed`).

### `EmailEventsDeliverability.js` (Deliverability, Reconciliation API, Reply Classifier & Sequence Sync)
* Claims 6-min `DELIVERABILITY_SYNC_LEASE`, polls local Gmail (`25`/page), `ClientGmailRelay.gs` `v2.4` (up to `10` pages w/ `nextCursor`), and Microsoft 365 Graph outside `ScriptLock` (`20s–30s` timeouts, `250s` poll cutoff, `2h` resume cursors), skipping `Inactive` clients and empty non-active campaigns.
* Classifies replies neutrally (`Paused (Out of Office)`, `Suppressed - Opt-Out`, `Closed — Not Interested`, `Stopped — Referral`, `Stopped — Deferred`, `Stopped — Replied (Action Needed)` — **never** `"Sales Qualified"`), advances `Sequence Step` (`0 → 1 → 2 → 3`), auto-suppresses hard bounces/opt-outs, sends 1 neutral digest per client outside `ScriptLock`, and maintains unbounded `EmailEvents` & `Email Deliverability` formulas (`Rows 82–89`, `D89` = `RECONCILED` / `MISMATCH`) + `testDeliverabilityBeyondRow1000()`.
* **Web App Upgrades:** Routes all 15 spreadsheet lookups via `getDeliverabilitySpreadsheet_()`, exposes `sequenceUpdatedCount`, `actionRepliesCount`, and `autoSuppressedBounces` on `runEmailDeliverabilitySync_()`, adds **`toggleDeliverabilityHourlyTrigger(enabled)`**, and adds **`getDeliverabilityOverviewAndEvents_(ss, clientFilter, campaignFilter, options)`** (returns metrics, **both** live Sheet `B3/D3/I1/D84:D89/E89` AND non-mutating JS reconciliation catching `>15`-campaign overflow or blank IDs/`bounce_type`, campaign/SMTP/30-day/reply breakdowns, and paginated `EmailEvents` rows).

### `ClientGmailRelay.gs` (`ClientWorkspaceGmailRelay.md` — External Client Template v2.4)
* Standalone Web App deployed inside an external client's Google Workspace mailbox (`RELAY_SECRET` auth, verified alias fallback, `ambiguous: true` on `.send()` errors, paginated `pollEvents` returning `promotedDrafts`, `bounces`, and stripped `replies` max `500` chars).

*(Removed: `PilotSandboxRunner.js` has been deleted from the repository.)*

---

## Multi-Client / Owner Isolation Architecture

| Operating Tier | Example Owner | Credential Namespace (Script Properties) | Email Dispatch & Polling | Local Fallback? |
| :--- | :--- | :--- | :--- | :--- |
| **Local / Agency Brand** | `Growth Target` | Default keys (`GEMINI_API_KEY`, `OPENAI_API_KEY`, `SERPER_API_KEY`, `SEARCHAPI_API_KEY`, `SERPAPI_API_KEY`, `CUSTOM_SEARCH_API_KEY`, `APOLLO_API_KEY`, `HUNTER_API_KEY`, `PDL_API_KEY`, `CUSTOM_B2B_API_KEY`, `ZEROBOUNCE_API_KEY` / `VERIFIER_API_KEY`, `MS_*`, `SMARTLEAD_API_KEY`, `INSTANTLY_API_KEY`, `WEBHOOK_*`, optional `CASL_MAILING_ADDRESS`) | Native `GmailApp`, local Microsoft 365 Graph, or local sequencers | N/A (Local Scope) |
| **External Client** | e.g., `Acme Corp`, `eValuater` | Strictly prefixed `CLIENT_{NAME}_*` Script Properties (zero fallback to agency defaults) | `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph, or client-scoped Smartlead / Instantly / Webhook | **NO (Fail-Closed)** |

* **Security & Quota Rules:** Raw keys/secrets live strictly in Script Properties (never sheet cells, `UserProperties`, or HTML). Web App runs as `USER_DEPLOYING` / `access: "MYSELF"` (`connect@growthtarget.com`) with `assertWebAppAuthorizedUser_()` on every public Web App endpoint. Zero report/chart blobs are ever written to `PropertiesService` (`500KB` store / `9KB` per-key limits monitored via `getScriptPropertiesQuotaStats_()`). Marking a client `Inactive` hides it from active selectors, cancels Auto triggers, and blocks all runners and live mailbox polling.

---

## Confirmed Workbook Tab Order & Schema (15 Total Tabs — Unchanged)

1. **`Dashboard`** *(Cols `A:G`)* — Active Campaign header (`A1:D1`, `B2`), 13-row KPI Matrix (`Rows 3–16`, live `COUNTIFS` + AI/Verifier/Search/B2B status), Client-filtered `Campaign Performance Rollup` (`Row 17+`, Col C).
2. **`EmailEvents`** *(`11` cols `A:K`)* — `event_id`, `client_id`, `campaign_id`, `provider`, `provider_message_id`, `event_type` (`Sent`/`Delivered`/`Bounced`/`Replied`), `event_date`, `recipient`, `smtp_code`, `bounce_type`, `reason`. *(Note: counts individual email sends across Steps 1–3, so e.g. `CMP-007` shows `25` unique queue prospects vs `37` total `EmailEvents` sends/deliveries.)*
3. **`Email Deliverability`** — Unbounded formulas, `B3`/`D3` filters, `Latest Event` (`I1:J1`), Headline KPIs (`Rows 5–7`), Rate Tiles (`Rows 9–11`), 3 Tables & Charts, and **Count Reconciliation (`Rows 82–89`, `D89` = `RECONCILED` / `MISMATCH`)**.
4. **`API_Usage_Log`** *(`10` cols `A:J`)* — Token/unit usage, cost, status (`SUCCESS`, `ERROR`, `OUT_OF_CREDITS`, `PARSE_ERROR`), redacted details.
5. **`Campaigns`** *(`28` cols `A:AB`)* — Master registry; Col C `Department`, Col D `Status`, Col Q `Custom Business Needs`, Col V `Email Sender Provider`, Col AA `Campaign Config JSON`.
6. **`Company Intelligence`** *(`16` cols `A:P`)* — `Campaign ID`, `Campaign Name`, `Company ID`, `Company Name`, `Country`, `Industry`, `Company Size`, `Business Triggers`, `Company Opportunity Score` (`0`), `Company Opportunity`, `Evidence URLs`, `Evidence Checked Date` (`yyyy-mm-dd`), `Verification Status`, `Human Review Status`, `Last Enriched At` (`yyyy-mm-dd hh:mm:ss`), `Company Score Rationale`.
7. **`Persona Leads`** *(`29` cols `A:AC`)* — Decision-maker profiles, `Persona Type`, `Signal Date`, `Review Status` (synced w/ Queue), email discovery & verification columns.
8. **`Persona Mapper Settings`** *(`30` cols `A:AD`)* — `26` core cols (`Weight Business Need Fit`, `Weight ICP Fit`, thresholds, locked `Human Approval Required = TRUE` / `Auto Send Enabled = FALSE`, 3 `Email Priority Weight ...` cols, `Notes`, `Max Companies Per Run`, Verifier/Sender) + `4` trailing cols (`Search Provider`, `B2B DB Provider`, `Sender Email`, `Personas Per Company`).
9. **`Prospect Review Queue`** *(`54` cols `A:BB`)* — `45` base cols (`A:AS`) + tracking (`AT:AV`: `Dispatch Mode`, `Thread / Message ID`, `Draft Created At`) + provenance (`AW:AX`: `Jurisdiction`, `Lawful Basis / Provenance`) + **sequence tracking (`AY:BB`)**: `Sequence Step` (`0`), `Sequence Status` (10-option dropdown), `Next Follow-Up Due` (`yyyy-mm-dd`), `Reply / Sequence Note`.
10. **`Campaign Configuration`** *(`31` parameters, Rows `2–32`)* — Active campaign key-value view including `CUSTOM_BUSINESS_NEEDS`, `BUSINESS_NEED_FIT_WEIGHT` (`60`), `ICP_FIT_WEIGHT` (`40`), `HUMAN_APPROVAL_REQUIRED` (`TRUE`), `AUTO_SEND_ENABLED` (`FALSE`).
11. **`Company Database`** *(`11` cols `A:K`)* — Discovered account directory (`A:J`) + Col K `Persona Mapping Status`.
12. **`Research Evidence`** *(`9` cols `A:I`)* — Claim-level grounded citations (`Company` / `Persona`).
13. **`Agent Settings`** *(`4` cols `A:D`)* — Client-filtered credential status badges & editable guardrails (`DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, `DAILY_SEND_LIMIT`, `GOOGLE_SEARCH_GROUNDING`).
14. **`Execution Logs`** *(`6` cols `A:F`)* — Audit log (`Timestamp`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`), including `MANUAL_COMPANY_TRIAGE`, `MANUAL_PROSPECT_TRIAGE`, `MANUAL_QUEUE_EDIT`, `MANUAL_COOLDOWN_CLEARED`, `MANUAL_SUPPRESSION_UPDATE`, `OUTREACH_HOLD_RESOLVED_SENT`, `OUTREACH_HOLD_CLEARED_REQUEUED`, `OUTREACH_FOLLOWUP_DRAFTS_CREATED`, `GUARDRAILS_UPDATED`, `OUT_OF_CREDITS`, `AUTH_FAILED`, `AUTO_*`.
15. **`Lists & Settings`** *(`6` cols `A:F`)* — `Client - Account` registry + client-scoped whitelist/suppression rules.

---

## End-to-End Architecture & Growth Signal Web App Flow

    [Operator Browser: Growth Signal Web App (Index.html + Styles.html + App.html + ReportView.html)]
    [OR Google Sheets: ControlPanel.html Sidebar / Top Menu]
      │
      ▼
    [WebApp.js] ──> assertWebAppAuthorizedUser_() (MYSELF / connect@growthtarget.com)
      │             + getMasterSpreadsheet_() (openById MASTER_SPREADSHEET_ID fallback)
      │             + Read-only getGrowthSignalBootstrap() (zero Sheet filter mutation)
      ▼
    [WebAppBackend.js] ──> Auth-gated, JS-filtered API across all 9 Cockpit & Ops Views:
      │  • Overview + Deliverability (Sheet D89 + non-mutating JS reconciliation)
      │  • Discovery & Review (Option 2A mismatch flags + Evidence Drawer + ID triage)
      │  • Personas & Queue (>90d TTL + AW:AX provenance + Path A/B editor + verify by ID)
      │  • Outreach / Suppressions (Drafts-Only E1+2/3, typed-YES modal, DO NOT AUTO-RETRY: resolver, A:F CRUD)
      │  • Config / Logs (31-row config, JS-filtered guardrails, $0 audit, API/Exec logs)
      │  • Report Studio (ephemeral JSON -> SVG/Print/CSV/HTML; 0B PropertiesService blobs)
      │  • Ops: Client & Relay Hub, Triggers/Leases/500KB Quota, Diagnostics (217 checks)
      ▼
    [Core Engines (Headless-Safe via getMasterSpreadsheet_())]
      ├─ Code.js: Fail-closed CLIENT_{NAME}_* isolation + assertCampaignRunnable_() + triage*ByIds()
      ├─ CompanyDiscovery.js (batchTarget <= 8) -> $0 ICP pre-filter -> Search + AI -> 60/40 JS score -> 16-col Intel
      ├─ PersonaMapper.js + PersonaEnrichment.js -> Pattern/Hunter rescue -> Verifier -> Email 1 Path A/B -> 54-col Queue
      ├─ AutoPipeline.js (Drafts-Only, fatal 401-429 guard, overwritten compact AUTO_PIPELINE_LAST_RESULT)
      ├─ EmailSender.js + EmailDispatchers.js -> Email 1 + due Email 2/3 Drafts Only (90d TTL, CASL, hold guards)
      └─ EmailEventsDeliverability.js -> Hourly/on-demand sync -> AY:BB + neutral replies + RECONCILED / MISMATCH