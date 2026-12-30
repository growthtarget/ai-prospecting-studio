# AI Prospecting Studio + Persona Mapper (v2.0) — Master File & Architecture Map

> **Live Status Note:** Reflects all Stage 1 (ESG cleanup, unified `60/40` scoring, `16`-col `Company Intelligence`, `30`-col `Persona Mapper Settings`, `31`-param `Campaign Configuration`, Email 1 Skill Path A/B), Stage 2 (`54`-col `Prospect Review Queue`, Drafts-Only Email 2/3 follow-ups, reply classifier, OOO pause & neutral digest alerts), and **Reliability & Efficiency Milestone** updates (`gemini-helium` support, `gemini-3.8-flash` default alignment, cost-aware downward cascading, fail-fast HTTP `402` handling & audit cache, `AutoPipeline` Gemini `401–429` fatal guards, canonical `normalizeSourceUrl_()`, provider-agnostic `8`-company batch alignment & `$0.00` B2B ICP pre-filtering, resilient `PersonaMapper` JSON wrapper parsing, and `PersonaEnrichment` pattern/Hunter rescue upgrades) — verified by **`185` offline checks** (`runOfflineSampleChecks()`) and live `CMP-007` Auto Pipeline verification.

---

## 1. Core Navigation, UI & State Management

### `Code.js` (Core, Multi-Client Isolation & Native Filter Engine)
* **Role:** Manages the Google Sheets top menu (`onOpen()`), `onEdit()` bi-directional sync (`Dashboard`, `Campaigns` Col B Name & Col D Status across any row, `Company Database.Status` <-> `Company Intelligence.Human Review Status`, `Prospect Review Queue` `Review Status` -> `Persona Leads` Col S, `Email Deliverability` filter reset, `Lists & Settings` 6-col sorting + Auto trigger cancellation on client deactivation), active campaign state (`getStudioActiveCampaignId_()`), and the **Multi-Client Isolation & Native View Filter Engine**.
* **Client Credential Isolation (Fail-Closed, Script Properties Only):** `resolveClientScopedSecret_()`, `resolveCampaignClientName_()`, `isLocalAgencyClient_()`, `normalizeClientPropertyPrefix_()`, and `isStudioValidSecretValue_()` (rejecting placeholders like `PASTE_`, `Configured in Script Properties`, `Protected`) enforce zero-fallback `CLIENT_{NAME}_*` isolation for external clients while restricting `"Growth Target"` to local default keys. Never reads credentials from `UserProperties` or sheet cells.
* **Operational Status & Inactive-Client Locks:** `isCampaignClientInactive_()`, `getCampaignOperationalState_()`, `assertCampaignRunnable_()`, and `cancelAutoPipelineIfMatching_()` block `Inactive` clients and `Paused` / `Completed` / `Archived` / `Inactive` campaigns everywhere. `Draft` allows setup, Discovery, Persona Mapping, Verification, and Safe Drafts (`allowDraft: true`) while blocking Auto Mode and Live Direct Send (`allowDraft: false`).
* **Shared Fit-Weight Validator (`resolveValidatedCompanyFitWeights_()`):** Validates `weightBusinessNeedFit` and `weightIcpFit` (`0–100`, sum `= 100%`) on explicit saves, handles decimal/percent strings cleanly (preserving `0/100` and `1/99`), and defaults missing legacy campaign values to **`60` / `40`**.
* **Header Constants & Retired Key Stripping:** Uses `PERSONA_MAPPER_26_CORE_HEADERS` / `PERSONA_MAPPER_30_HEADERS` (matching the cleaned 30-col `Persona Mapper Settings` tab) and `RETIRED_CAMPAIGN_CONFIG_KEYS_` to strip the 15 retired `inc*` / old ESG `weight*` keys when loading or saving `Campaigns` Col AA (`Campaign Config JSON`).
* **Campaign State Sync & Health Audit:** `getSidebarInitialData()` reads `Persona Mapper Settings` by **header name** (no brittle positional indices), flags malformed Col AA JSON (`_jsonCorrupt`), defaults missing fit weights to `60/40`, and defaults `aiModel` to **`'gemini-3.8-flash'`**. `studioDirectSaveCampaignPipeline()` validates fit weights, writes the `31`-param `Campaign Configuration` (clearing old validations and deleting extra rows), updates `Campaigns` (28 cols) and `Persona Mapper Settings` (30 cols), locks `HUMAN_APPROVAL_REQUIRED = 'TRUE'` and `AUTO_SEND_ENABLED = 'FALSE'`, and refreshes `Dashboard` live `COUNTIFS`. `executeMasterPersonaMapperSync()` syncs `BUSINESS_NEED_FIT_WEIGHT` and `ICP_FIT_WEIGHT`. `updateSelectedCompanyStatus_()` uses header lookup (fallback col `14` for `Human Review Status`) and logs `MANUAL_COMPANY_TRIAGE` / `MANUAL_PROSPECT_TRIAGE` to `Execution Logs`. `runStudioSpreadsheetAudit()` checks all **15 tabs**, triggers, and client-scoped keys.

### `SheetSetup.js` (Interface, Migrations, Live Formulas & Validation Formatter)
* **Role:** Initializes, migrates, and formats all **15 tabs** (`#174ea6` on `#e8f0fe`, frozen headers, ISO dates/timestamps, plain `0` numeric formats, and unbounded validation ranges where operational tables grow past 1,000 rows).
* **Cleaned Schemas & Dynamic Lookups:**
  * `setupCompanyIntelligenceTabDropdowns()`: Migrates existing sheets to **16 columns (`A:P`)** by removing the 9 retired ESG/Supply Chain/Digital/`eValuater` columns right-to-left, clearing stale validations, and applying dynamic `colIndexToA1Letter_()` formats/dropdowns (`Company Opportunity Score` `0`, `Evidence Checked Date` ISO date, `Verification Status`, `Human Review Status`, `Last Enriched At` ISO timestamp; `Company Opportunity` stays free-text for short notes and `'Disqualified - Direct Competitor'`).
  * `setupPersonaMapperSettingsTabDropdowns_()`: Migrates existing sheets to **30 columns (`A:AD`)** by removing the 15 retired `Include ...` / old `Weight ...` columns, inserting `Weight Business Need Fit` (`60`) and `Weight ICP Fit` (`40`) after `Research Depth`, and applying dynamic formats/dropdowns.
  * `setupCampaignConfigurationTab()`: Migrates existing sheets onto the **31-parameter** layout (deletes the 9 retired `INCLUDE_*` rows, inserts `BUSINESS_NEED_FIT_WEIGHT = 60` and `ICP_FIT_WEIGHT = 40` formatted `0`, defaults fresh `SENDER_COMPANY` to `'Growth Target'`, locks `HUMAN_APPROVAL_REQUIRED = 'TRUE'` and `AUTO_SEND_ENABLED = 'FALSE'`, includes **`gemini-helium`** in `AI_MODEL` dropdown).
  * `setupReviewQueueTabDropdowns()`: Appends trailing sequence columns **`AY:BB`** (`Sequence Step` `0`, `Sequence Status` 10-option strict dropdown, `Next Follow-Up Due` `yyyy-mm-dd`, `Reply / Sequence Note`) onto `Prospect Review Queue` (**54 cols `A:BB`**) without shifting `A:AX`.
* **Dashboard, Registry & Vault:** `applyDashboardLiveFormulas_()` and `syncDashboardStandardLabels_()` maintain live `COUNTIFS` KPIs (`Rows 8–11` & `C12`) and Rollup (`E:F`). `Lists & Settings` (`A:F`, 6 cols) keeps `Client - Account` pinned at the top (`Growth Target` → Active A–Z → Inactive A–Z) with immediate `SpreadsheetApp.flush()`. `Agent Settings` (`A:D`) shows `"Configured in Script Properties (Protected)"` badges, includes **`gemini-helium`** in the `GEMINIMODEL` dropdown, and auto-filters by active client. `applyWorkflowHeaderNotes_()` documents `Business Triggers`, `Weight Business Need Fit` / `Weight ICP Fit`, Option 2A gates, and sequence columns `AY:BB`.

### `ControlPanel.html` (Client-First Sidebar UI)
* **Role:** `380px` sidebar driving client workspace switching, campaign configuration, `$0.00` connection auditing, Manual/Auto pipeline triggers, and deliverability inspection.
* **Section 2 (`Business Needs & Buying Triggers`):** Keeps the **`Manual Business Needs & Triggers`** preset dropdown (`presetNeedSelect`, including consolidated **`esg_reporting` — `ESG Data Management and Reporting`**) and editable `customBusinessNeeds` textarea (all 9 retired ESG checkboxes removed).
* **Section 3 (`Opportunity Weights & Automation`):** **`Business Need Fit (%)`** (default `60`) and **`ICP Fit (%)`** (default `40`) with live `Total: 100%` feedback and save validation (`0–100`, sum `= 100%`). Keeps `Email Priority Scoring & Dispatch Rules` (`minEmailPriorityScore`, `weightEmailCompanyScore`, `weightEmailPersonaFit`, `weightEmailBuyingSignal`) completely separate. *(Tip: For Path B accounts without public ESG press, use `35/65` or `40/60` with `Min Company Score = 70` and `Min Email Priority = 70`.)*
* **Section 4–6 & Pipeline Controls:** AI provider/model selector (includes **`gemini-helium`** alongside Gemini 4 & 3.x with `Free JSON / Paid Search` tier labels, default **`gemini-3.8-flash`**, and downward cascade / Search API pairing hint), Search/B2B DB/Verifier/Sender settings (clean neutral placeholders), Campaign Email CTA presets (`{{company}}` / `{{industry}}`), `Workflow Mode` (`Manual` vs. `Auto`) + `AI QA Critic`, `[Paused]`/`[Completed]`/`[Draft]` run locks, malformed-JSON warning banners, 20s live background Auto polling (`getAutoPipelineStatusSnapshot()`), `$0.00` Connection & Budget Dry-Run Audit, live spend meter, and Deliverability Snapshot.

### `Config.js` (Canonical Schema & App Definitions)
* **Role:** Frozen `APP_CONFIG` holding AI defaults (`defaultAIProvider: 'GEMINI'`, `defaultGeminiModel: 'gemini-3.8-flash'`, `defaultOpenAiModel: 'gpt-4o'`), pipeline policy defaults (`defaultPersonasPerCompany: 2`, `zeroPersonaCooldownDays: 30`, `emailVerificationTtlDays: 90`), **sequence timing defaults** (`sequenceMaxEmails: 3`, `followUp1WaitBusinessDays: 5`, `followUp2WaitBusinessDays: 7`, `oooPauseDays: 7`), Search/B2B endpoints & property keys, pricing table (LLMs incl. **`'gemini-helium': { inputPer1M: 1.50, outputPer1M: 7.50 }`** + `Gemini Search Grounding $0.014` + `OpenAI Web Search $0.010` + Search/B2B/Verifiers), and all **15 canonical `sheetDefinitions`** (`Company Intelligence` 16 cols, `Persona Mapper Settings` 30 cols, `Prospect Review Queue` 54 cols). *(Pricing note: `gemini-3.8-flash`'s `$0.75 / $3.75` intro rate ends Dec 31, 2026 and doubles to `$1.50 / $7.50` on Jan 1, 2027.)*
* **Schema Array Order Note:** `APP_CONFIG.sheetDefinitions` lists the 13 core schemas first (`Company Database` = index `8`, `Research Evidence` = index `9`) followed by `EmailEvents` and `Email Deliverability`; the physical tab bar places `EmailEvents` (#2) and `Email Deliverability` (#3) right after `Dashboard` (#1).

### `appsscript.json` (Manifest & OAuth Scopes)
* **Role:** V8 runtime, `America/Vancouver` timezone, Stackdriver logging, and OAuth scopes (`spreadsheets.currentonly`, `script.container.ui`, `script.external_request`, `script.scriptapp`, `gmail.send`, `gmail.compose`, `https://mail.google.com/`).

### `Outreach_Sequence_Skill.md` (Master Copy, Sequence & Reply Rulebook)
* **Role:** Repository playbook governing Email 1 (Path A cited evidence vs. Path B generic campaign email when evidence is absent), the **Drafts-Only policy across all 3 emails** (never auto-sent), 3-email cadence (`+5` business days Email 1→2, `+7` business days Email 2→3, `+7` days fallback OOO pause, `Re: <Email 1 Subject>` threading), customer-profile tailoring (`Persona Type`, `Title`, `Industry`, `Company Size`), and neutral reply evaluation (**no** `"Sales Qualified"` label). Since Apps Script cannot read local `.md` files at runtime, its rules are embedded directly across `PersonaMapper.js`, `EmailEventsDeliverability.js`, and `EmailSender.js`.

---

## 2. AI Engine & Multi-Provider Routing Layer

### `AIProvider.js` (Universal AI Router)
* Routes Agent 1, Agent 2, and optional Auto-Triage AI Critic calls to Gemini or OpenAI with fail-closed ownership verification, `maxOutputTokens` / `timeoutSeconds` / `deadlineMs` forwarding, structured JSON extraction, and citation parsing. Stops `/v1/responses` → Chat Completions fallback on timeouts, `401`/`403`/`429`, quotas, credential, or budget errors.

### `GeminiProvider.js` (Google Gemini Engine, `gemini-helium` & Resiliency Cascade)
* Connects to Gemini `v1beta` via header-only `x-goog-api-key` auth (never `?key=` in URLs) with `redactGeminiSecrets_()`.
* **Aligned Default & Cost-Aware Downward Cascade (`buildGeminiCandidateModels_()`):** Standalone fallback aligned to **`'gemini-3.8-flash'`** (matching `Config.js`). Cascades downward cleanly:
  * `gemini-4-*` / **`gemini-helium`** → `cleanPrimary` → `gemini-4-hydrogen` → `3.8-flash` → `3.6-flash` → `3.5-flash-lite`
  * `gemini-3.8-flash` → `3.8-flash` → `3.6-flash` → `3.5-flash-lite` → `4-hydrogen`
  * `gemini-3.6-flash` → `3.6-flash` → `3.5-flash-lite` → `3.8-flash` → `4-hydrogen`
  * `-lite` primaries (e.g., `gemini-3.5-flash-lite`) → `3.x` Flash only (never upgrades into `gemini-4-hydrogen`).
* **`gemini-helium` Generation Config (`buildGeminiGenerationConfig_()`):** Recognizes `gemini-helium` alongside Gemini 4+ (`isGeminiHelium` + `isGemini4Plus`): omits `temperature`, defaults `thinkingConfig: { thinkingLevel: 'low' }` (preventing Helium's slow `'high'` default), honors explicit `'minimal'` on `gemini-helium` only, uses `64K`/`32K` `maxOutputTokens`, and sets `responseMimeType: 'application/json'` strictly when grounding is OFF.
* **Fail-Fast HTTP `402` & Free-Tier Grounding Guard (`executeGeminiFetch_()`):**
  * Detects HTTP `402` / `prepayment credits are depleted` / `billing_not_active` as project-wide **`isBillingCreditsExhausted`** — logs `OUT_OF_CREDITS` (no wasted fallback retries on the same project key), stores key-scoped `GEMINI_BILLING_402_<clientKey>_<last6>` in `ScriptCache` (cleared automatically on any `2xx` success with that key), and triggers `{ halted: true }` cooldown alert.
  * Fast-fails `401` and non-grounding `403`, while allowing Free-Tier Search Grounding `400`/`403` rejections (search + tier/billing/quota/free/paid without `api_key_invalid`) to cache skip and fall back cleanly to `[Standard JSON]`.
  * Reserves grounding query buffers atomically before fetch, logs `AI_MODEL_FALLBACK`, and enforces bounded timeouts (`55s`/`60s`, `220s` cap).

### `OpenAIProvider.js` (OpenAI Engine & `/v1/responses` Router)
* Calls `/v1/responses` (and guarded `/v1/chat/completions` fallback) with strict client-scoped `OPENAI_API_KEY`, bounded timeouts (`45s`/`60s`), `temperature` omission on `o`-series / `gpt-5*` reasoning models, enforced `max_output_tokens` / `max_completion_tokens` (`16384` default, `32768` cap), and atomic pre-flight budget reservations.

---

## 3. Financial Guardrails & API Tracking Layer

### `ApiTracker.js` (Usage Ledger, Atomic Reservations & `$0.00` Audit)
* Records every external API call to `API_Usage_Log` (`10` cols) with `[Client: ...]`, `[Model: ...]`, `[LogID: ...]`, and secret redaction (`sanitizeTrackerDetails_()`).
* Maintains an **O(1) daily spend ledger** (`API_LEDGER_META` + `API_LEDGER_C_{clientKey}` in Script Properties) with automatic rebuild on day rollover or row-count change, `API_LOG_Q_{usageId}` overflow queue on `ScriptLock` timeout, atomic `3`-minute pre-flight budget reservations (`checkApiBudgetGuardrails_()`), strict per-client daily USD hard caps, longest-prefix cost calculation (incl. `gemini-helium` `$1.50/$7.50`, `Gemini Search Grounding` `$0.014`/query, and `OpenAI Web Search` `$0.010`), and `$0.00` credit/auth checks.
* **Halted Primary AI Alerts & `$0.00` `402` Audit Visibility:** `notifyServiceCreditsExhausted_()` (now with secret redaction) and `notifyServiceAuthFailed_()` accept optional 5th param `{ halted: true }` to send accurate Primary-AI-halted email copy (6-hour cooldown). In `runClientConnectionAndBudgetAudit()`, `auditAiConnection_()` checks `GEMINI_BILLING_402_<clientKey>_<last6>` after `GET /v1beta/models` returns `200`, flagging recently `402`-blocked keys as `FAIL` at `$0.00` (swapping to a new Free-Tier key clears it immediately).

---

## 4. Research, Schema & Grounding Parsers

### `ResearchSchema.js`
* Standalone JSON schema definitions used by `ResearchResults.js`, `ResearchStorage.js`, and `ResearchChecks.js` offline checks (runtime Discovery & Persona Mapper use inline JSON prompt schemas).

### `ResearchResults.js`
* Parses AI outputs and live grounding metadata (`extractGroundingMetadata_()`) into `10`-col `Company Database` core rows and `9`-col `Research Evidence` rows with anti-hallucination quality downgrade guards.
* **Single Canonical `normalizeSourceUrl_()`:** Trims, strips `#fragment` and trailing `/`, requires `http(s)://`, rejects whitespace/`...`/brackets, and lowercases—**without** blocking `example.com` so `ResearchChecks.js` stays load-order-independent. All `citationsByUrl` reads/writes guard against empty `''` keys. (Duplicate definition removed from `PersonaMapper.js`.)

### `ResearchStorage.js`
* Atomic `ScriptLock` persistence and Scenario B campaign-scoped deduplication for `Company Database` and `Research Evidence` (validates headers against `APP_CONFIG.sheetDefinitions`).

### `ResearchChecks.js` (`185` Offline Checks — `$0.00` Spend)
* Verifies Gemini/OpenAI grounding parsing, `Config.js` schemas (`16`-col `Company Intelligence`, `30`-col `Persona Mapper Settings`, `54`-col `Prospect Review Queue`), deduplication, evidence binding, Policy 2 geo/industry/size gates, signal freshness, candidate validation, provider bypasses, batch upsert caching, `AutoPipeline` Green/Yellow/Red rules, `60/40` weight validation, unified JS company scoring, Email 1 Path A/B fallback, business-day & OOO date math, reply classification (incl. OOO, soft decline, referral, deferral, opt-out, quoted-footer safety, neutral human reply with no `"Sales Qualified"` label), Email 2/3 follow-up draft copy, **`gemini-3.8-flash` default alignment, cost-aware & `-lite` & `gemini-helium` cascades, `gemini-helium` config/pricing (`$1.50/$7.50`), `402` billing cache key & `PersonaMapper`/`AutoPipeline` `401–429` fatal error guards, canonical `normalizeSourceUrl_()`, `lastf` + `parseHunterEmailPattern_()`, `first.last -> flast` priority + `>= 2` failure rule, and Hunter ISO-2 / headcount filter helpers**.

---

## 5. Pipeline Agents, Auto Orchestration, Outreach Sequence & Deliverability

### `CompanyDiscovery.js` (Agent 1: Account Discovery & Shared JS Scoring)
* **Single Shared Company Scorer:** Defines **`resolveSharedCompanyFitWeights_()`** and **`computeSharedCompanyOpportunityScore_()`** (reused directly by `PersonaMapper.js`):
  $$\text{Company Opportunity Score} = \text{Math.round}\left(\frac{(\text{Business Need Fit} \times \text{Business Need Fit \%}) + (\text{ICP Fit} \times \text{ICP Fit \%})}{100}\right)$$
  Defaults missing legacy weights to `60/40`, requires finite `0–100` component scores, disqualifies explicit `isDirectCompetitor: true` (`score: 0`, `'Disqualified - Direct Competitor'`), and prepends `[Business Need Fit: X/100 (W%) + ICP Fit: Y/100 (Z%) = Final/100]` to `Company Score Rationale`.
* **Provider-Agnostic Efficiency & Workflow:** Fails closed on malformed Col AA JSON (`CAMPAIGN_CONFIG_ERROR`) and blocked statuses (`assertCampaignRunnable_({ allowDraft: true })`). **`batchTarget = Math.min(8, remainingNeeded)`** (counting only non-`Disqualified` rows toward `Discovery Limit`) aligns `1:1` with the `2` Search API `site:` queries (`2 × 4 = 8` domains) across all Search providers. Sources B2B candidates (`targetPool = Math.min(8, ...)`):
  * **Apollo.io (`$0.00`):** Scales `per_page` dynamically up to `100` (with keyword-drop retry).
  * **Hunter.io (`$0.00`):** Requests `limit: 100` + structured `headquarters_location` (ISO-2 via `mapDiscoveryCountriesToIso2_()`, skipping broad regions like `Europe`/`Global`), `headcount` bands (`mapSizeRangeToHunterHeadcounts_()`), and `organization.exclude.domain`, with automatic 1-time fallback to `{ query, limit: 100 }` on `400`/`403`/`422` (Free-plan safe).
  * **People Data Labs (`$0.100`/rec):** Capped at `8` records with Elasticsearch `must_not` `website` exclusion (`<= 200` domains) to prevent re-billing duplicates.
  * **Custom HTTPS B2B:** Receives targeting criteria and `excludedDomains`.
  * **Universal `$0.00` ICP Pre-Filter:** Drops known out-of-country, out-of-size, or out-of-industry B2B records across ALL providers *before* Search API or AI spend.
* **Grounding, Classification & Staging:** Turns AI web search OFF on Search API hit, extracts strictly company-specific `Business Triggers` (`'Not found'` when absent), enforces headcount + Policy 2 Country/Industry gates + tightened evidence binding, separates `Verification Status` from `Human Review Status = 'Pending'` (Option 2A), classifies AI `402`/`insufficient_quota` as `OUT_OF_CREDITS` and `401`/`403` as `AUTH_FAILED` in `logDiscoveryFailureEvent_()` (with `{ halted: true }` cooldown alerts), and batch-writes `Company Database` (`11` cols), `Company Intelligence` (`16` cols), and `Research Evidence` (`9` cols).

### `PersonaMapper.js` (Agent 2 — File 1 of 2: Personas, Email 1 Skill & Queue Staging)
* **Shared Scoring, Model Default & Clean Schema:** `PERSONA_MAPPER_HEADERS_` uses `16`-col `companies` and `30`-col `settings`. `resolvePersonaAiModel_()` falls back to **`'gemini-3.8-flash'`**. Reuses Step 1's score (`skipCompanyScoring: true`) when present; otherwise `scoreCompanyOpportunity_()` delegates straight to `computeSharedCompanyOpportunityScore_()`. Reads `Weight Business Need Fit` / `Weight ICP Fit` (`60/40` default), replaces legacy `'eValuater Solutions'` fallback with `'Growth Target'`, and removes all retired ESG reads/writes.
* **Resilient JSON Parsing & Error Classification:** `executePersonaMapperBatch_()` and `parsePersonaStandaloneJson_()` accept top-level JSON arrays and alternate wrapper keys (`personas`, `persona`, `leads`, `candidates`, `results`, `decisionMakers`, `contacts`, `data.personas`, `data`) while logging a 140-char response preview on failure (eliminating wasted `200 OK` → `"Invalid AI response"` retries). `classifyPersonaAiBatchError_()` matches `Gemini API Error (402 ...)` / `prepayment credits` / `billing_not_active` cleanly as `'AI Billing / Credits Exhausted (402)'` (`isProviderBatchStop: true`, `isHardStop: false`). Uses canonical `normalizeSourceUrl_()` from `ResearchResults.js` (retaining `sanitizeHttpUrl_()` locally).
* **Email 1 Skill Rules (`Outreach_Sequence_Skill.md` Path A vs. Path B):** `buildPersonaMapperPrompt_()`, `hasUsableEvidenceForEmail_()`, and `buildGenericCampaignEmail1_()` check whether usable cited evidence exists (`Research Evidence` snippets, verified `Business Triggers`, or grounded persona `signal` + `evidenceUrl`). Path A personalizes from cited evidence; Path B clears `Personalized Hook` and writes a clean generic campaign email with zero invented claims.
* **Staging, Gates & Safeguards:** Requires Option 2A (`Company Database.Status = 'Qualified'` + `Company Intelligence.Human Review Status = 'Accepted'`), enforces full-name `>= 2`-letter filter, `30`-day `0 Personas` cooldown (1 post-cooldown retry then `Stopped after retry`), `Failed Run` retry, `(0 valid email)` label, ranked-fit cap (`1–5`), batch upsert cache (`try / finally`), `AW:AX` provenance, and initializes **`AY:BB`** (`Sequence Step = 0`, `Draft Only (Awaiting Email 1)` for eligible rows; blank status + block note for suppressed/invalid rows).

### `PersonaEnrichment.js` (Agent 2 — File 2 of 2: Search, B2B DB & Email Waterfall)
* Owns domain-pattern memory (`$0.00`), 6-hour Stage-1 retry cache, conditional 2nd Search API query, Apollo/Hunter/PDL/Custom B2B discovery & lookup, Email Verifiers (`ZeroBounce`, `MillionVerifier`, `NeverBounce`, `Custom HTTPS`), full-name token guards (`extractFirstAndLastTokens_()`), zero double-verification waterfall, `$0.00` credit/auth checks, and suppression loading across all 8 client tool stacks.
* **Pattern Prediction & Hunter Domain Rescue Upgrades:**
  * Supports **`lastf`** (`detectEmailPatternName_()` / `buildEmailFromPattern_()`) and **`parseHunterEmailPattern_()`** (`{first}.{last}`, `{f}{last}`, `{last}{f}`, etc.).
  * Prioritizes **`first.last` → `flast` → `f.last` → `firstlast` → `first_last` → `lastf`** and requires **`>= 2` failures** (`invalidPatterns[pat] >= 2`) before avoiding a pattern (preventing 1 inactive/departed employee from poisoning active colleagues).
  * `lookupEmailInB2bProviders_()` executes a **1-time-per-company `Hunter Domain Search` pattern rescue** when `Hunter Email Finder` misses and no proven pattern exists (*before* falling through to PDL `$0.280`/call or blind guessing), recording the verified pattern into `domainPatternMemory` and caching returned contacts.
  * `prepareEmailIntelligence_()` refreshes `latestDomainStats` after Path 3, switches `Pattern Match` guesses to the newly discovered proven pattern **before** spending a verifier credit, and retries up to **`2` alternates** when MX is alive and no proven pattern exists (`1` max when proven). *(Contains zero ESG, scoring, or email copy logic.)*

### `EmailSender.js` (Outreach — File 1 of 2: Email 1 Queue & Drafts-Only Follow-Ups)
* **Email 1 Dispatch (`processOutreachQueue_()`):** Active-campaign isolated, fail-closed ownership, `assertCampaignRunnable_()` (`allowDraft: true` for drafts; `allowDraft: false` for live send), `90s` `OUTREACH_BATCH_LEASE`, `260s` batch cutoff, short `ScriptLock` checkpoints, pre-send `OUTREACH_INFLIGHT_RESERVATION` + ambiguous-error `DO NOT AUTO-RETRY:` guards (`max 50`, `45d` TTL), client-scoped suppression & duplicate guards, `DAILY_SEND_LIMIT` (`25`/day default), and `90`-day email verification TTL check against queue cells (zero re-verification billing). `sendApprovedOutreachEmails()` stays strictly a manual menu button requiring explicit confirmation and never touches `Sent` follow-up rows.
* **Follow-Up Draft Engine (`createDueFollowUpDrafts_()` + `buildFollowUpDraftCopy_()`):** Called automatically after Email 1 drafting inside **`createGmailDraftsForApprovedProspects()`**. Strictly **Drafts Only** (never auto-sends, even if campaign channel is `Direct Send`). Runs for Workspace Gmail & Microsoft 365 campaigns (skips Smartlead/Instantly/Webhook). Drafts **Email 2** (`60–90` words) or **Email 3** (`45–70` words) using **`Re: <Email 1 Subject>`** and `$0.00` template copy matching `Outreach_Sequence_Skill.md` Sections 3 & 4 (with CASL footer) **only** when `Send Status === 'Sent'`, `Sequence Step` is `1` or `2`, `Sequence Status` is `'Active (Next Due)'` or `'Paused (Out of Office)'`, `Next Follow-Up Due <= today`, and suppression + 90-day verification checks pass. Leaves `Sequence Step` unchanged until manual send is synced, writes `Draft Created in Gmail` / `Draft Created` + new `draftId` (`AU`) + `Draft Created At` (`AV`) + note (`BB`), logs `OUTREACH_FOLLOWUP_DRAFTS_CREATED`, and sends 1 short reminder email.

### `EmailDispatchers.js` (Outreach — File 2 of 2: Pluggable Dispatchers & CASL Footer)
* Routes dispatch within a `75s` per-row budget across local `GmailApp`, external `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph (`ImmutableId`, Entra OAuth2), Smartlead, Instantly, and Custom Webhooks. Distinguishes definite pre-send failures from ambiguous transport/`5xx` errors and injects client-scoped CASL / B2B opt-out footers (`appendCaslOptOutFooter_()`).

### `AutoPipeline.js` (Optional Auto-Triage & Safe Chaining)
* Optional per-campaign `Workflow Mode = Auto` (`allowDraft: false` on `Draft` campaigns) chaining **Discovery → Company Triage → Persona Mapping → Persona Triage → Drafts-Only** (`275s` tick, `+60s` continuation trigger, `AUTO_PIPELINE_RUNNING_STATE` 6m TTL, compact `AUTO_PIPELINE_LAST_RESULT`, end-of-run `autoReleaseDeadEndCompaniesForCampaign_()`).
* **Fatal AI Error Guard (`isAutoPipelineFatalError_()`):** Recognizes `Gemini API Error (401|402|403|429)`, `HTTP` / `OpenAI HTTP` `401|402|403|429`, `prepayment credits`, `billing_hard_limit`, `billing_not_active`, `api key not valid`, and `PersonaMapper` stop notes (`AI Billing / Credits Exhausted`, `AI Quota Exhausted`, `AI Permission Error (403)`, `AI Rate Limit (429)`), halting cleanly as `AUTO_PIPELINE_ERROR` instead of scheduling pointless retries or reporting `SUCCESS`.
* Company triage (`classifyCompanyAutoTriageRow_()`, `autoTriageCompaniesForCampaign_()`) checks `Company Database.Status === 'Disqualified'`, `isDirectCompetitor`, `Company Opportunity` containing `'disqualified'`, and exact `'disqualified: direct competitor'` in rationale. AI Company Critic prioritizes `Manual Business Needs & Triggers`; AI Copy Critic accepts blank hooks on clean Path B generic campaign emails.

### `EmailEventsDeliverability.js` (Deliverability, Reply Classification & Sequence Sync)
* Claims 6-min `DELIVERABILITY_SYNC_LEASE`, polls local Gmail (`25`/page), `ClientGmailRelay.gs` `v2.4` (up to `10` pages w/ `nextCursor`), and Microsoft 365 Graph outside `ScriptLock` (`20s–30s` timeouts, `250s` poll cutoff, `2h` resume cursors), skipping `Inactive` clients and empty non-active campaigns.
* **Sequence Tracking & Reply Evaluation:**
  * `classifyReplyForSequence_()` inspects subject + stripped new reply text only (`extractNewReplyTextOnly_()`), keeping `EmailEvents.event_type = 'Replied'` intact (for `RECONCILED` formulas) while tagging `reason`:
    * `Opt-Out / Unsubscribe` → `Suppressed - Opt-Out` (auto-suppressed in `Lists & Settings`)
    * `Out-of-Office / Automatic Reply` → **`Paused (Out of Office)`** (pauses until parsed return date `+2` business days or `+7` days; **never** permanently stops or triggers takeover alert)
    * `Soft Decline` → `Closed — Not Interested`
    * `Referral` → `Stopped — Referral` (notifies user)
    * `Deferral` → `Stopped — Deferred` (notifies user)
    * `Other Human Reply / Question` → `Stopped — Replied (Action Needed)` (notifies user—**never** labeled `"Sales Qualified"`)
  * `commitQueuedDraftPromotions_()` advances `Sequence Step` (`0 → 1 → 2 → 3`), sets `Active (Next Due)` (`+5` business days for Email 2, `+7` business days for Email 3) or `Completed (3/3 Sent)`.
  * `syncQueueWithSequenceUpdates_()` keeps `AY:BB` synced (including backfilling historical `Sent`/OOO rows without overwriting terminal states or repeating old alerts). Hard bounces/opt-outs stamp `Suppressed - Hard Bounce` / `Suppressed - Opt-Out` and clear `Next Follow-Up Due`.
  * `sendSequenceNotificationDigest_()` sends at most **1** neutral digest email per client outside `ScriptLock` when new manual sends arm the sequence or new human replies need review.
* Unbounded `EmailEvents` & `Email Deliverability` formulas (`3` charts + Rows `82–89` `Count Reconciliation`), plus `testDeliverabilityBeyondRow1000()`.

### `ClientGmailRelay.gs` (`ClientWorkspaceGmailRelay.md` — External Client Template v2.4)
* Standalone Web App deployed inside an external client's Google Workspace mailbox (`RELAY_SECRET` auth, verified alias fallback, `ambiguous: true` on `.send()` errors, paginated `pollEvents` returning `promotedDrafts`, `bounces`, and `replies` w/ stripped `bodySnippet` max `500` chars).

### `PilotSandboxRunner.js` *(Update Pending Before Next Pilot Run)*
* End-to-end sandbox (`PILOT-CMP-001` under `"Pilot Acme"`). **Note:** Was skipped during the Stage 1 & Stage 2 refactor; update its header arrays and seeded fields to match the cleaned `16`-col `Company Intelligence`, `30`-col `Persona Mapper Settings`, `31`-param `Campaign Configuration`, and `54`-col `Prospect Review Queue` before running `runPilotOnRealSheets()` again.

---

## Multi-Client / Owner Isolation Architecture

| Operating Tier | Example Owner | Credential Namespace (Script Properties) | Email Dispatch & Polling | Local Fallback? |
| :--- | :--- | :--- | :--- | :--- |
| **Local / Agency Brand** | `Growth Target` | Default keys (`GEMINI_API_KEY`, `OPENAI_API_KEY`, `SERPER_API_KEY`, `SEARCHAPI_API_KEY`, `SERPAPI_API_KEY`, `CUSTOM_SEARCH_API_KEY`, `APOLLO_API_KEY`, `HUNTER_API_KEY`, `PDL_API_KEY`, `CUSTOM_B2B_API_KEY`, `ZEROBOUNCE_API_KEY` / `VERIFIER_API_KEY`, `MS_*`, `SMARTLEAD_API_KEY`, `INSTANTLY_API_KEY`, `WEBHOOK_*`, optional `CASL_MAILING_ADDRESS`) | Native `GmailApp`, local Microsoft 365 Graph, or local sequencers | N/A (Local Scope) |
| **External Client** | e.g., `Acme Corp`, `Pilot Acme` | Strictly prefixed `CLIENT_{NAME}_*` Script Properties (zero fallback to agency defaults) | `ClientGmailRelay.gs` (`v2.4`), Microsoft 365 Graph, or client-scoped Smartlead / Instantly / Webhook | **NO (Fail-Closed)** |

* **Security Rules:** Raw keys/secrets live strictly in Script Properties (never sheet cells, `UserProperties`, or sidebar HTML). Restrict Sheet **Editor** access to trusted agency admins. Use a dedicated Chrome Profile signed in only with the agency Workspace account when running local `Growth Target`. Marking a client `Inactive` in `Lists & Settings` hides it from active selectors, cancels Auto triggers, and blocks all runners and live mailbox polling while preserving `Campaigns` (`C2:C500`) history cleanly. *(Note: Testing on unpaid Gemini requires an unbilled **Free** AI Studio project key; depleted Tier-1 Prepay projects return project-wide HTTP `402`.)*

---

## Confirmed Workbook Tab Order & Schema (15 Total Tabs)

1. **`Dashboard`** *(Cols `A:G`)* — Active Campaign header (`A1:D1`, `B2`), 13-row KPI Matrix (`Rows 3–16`, live `COUNTIFS` + AI/Verifier/Search/B2B status), Client-filtered `Campaign Performance Rollup` (`Row 17+`, Col C).
2. **`EmailEvents`** *(`11` cols `A:K`)* — `event_id`, `client_id`, `campaign_id`, `provider`, `provider_message_id`, `event_type` (`Sent`/`Delivered`/`Bounced`/`Replied`), `event_date`, `recipient`, `smtp_code`, `bounce_type`, `reason` (tagged `[Auto-Reply / OOO]`, `[Action Needed]`, `[Deferred]`, `[Referral]`, `[Not Interested]`, or Opt-Out).
3. **`Email Deliverability`** — Unbounded formulas, `B3`/`D3` filters, `Latest Event` (`I1:J1`), Headline KPIs (`Rows 5–7`), Rate Tiles (`Rows 9–11`), 3 Tables & Charts, and **Count Reconciliation (`Rows 82–89`, `D89` = `RECONCILED` / `MISMATCH`)**.
4. **`API_Usage_Log`** *(`10` cols `A:J`)* — Token/unit usage, cost, status (`SUCCESS`, `ERROR`, `OUT_OF_CREDITS`, `PARSE_ERROR`), redacted details (`[Client: ...]`, `[Model: ...]`, `[LogID: ...]`).
5. **`Campaigns`** *(`28` cols `A:AB`)* — Master registry; Col C `Department`, Col D `Status`, Col Q `Custom Business Needs`, Col V `Email Sender Provider`, Col AA `Campaign Config JSON` (`weightBusinessNeedFit`, `weightIcpFit`, `presetNeed`, `emailCta`, `workflowMode`, `aiCriticEnabled`, `searchProvider`, `b2bDbProvider`, `senderEmail`, `replyToEmail`, `personasPerCompany`).
6. **`Company Intelligence`** *(`16` cols `A:P`)* — `Campaign ID`, `Campaign Name`, `Company ID`, `Company Name`, `Country`, `Industry`, `Company Size`, `Business Triggers`, `Company Opportunity Score` (`0`), `Company Opportunity`, `Evidence URLs`, `Evidence Checked Date` (`yyyy-mm-dd`), `Verification Status`, `Human Review Status`, `Last Enriched At` (`yyyy-mm-dd hh:mm:ss`), `Company Score Rationale`.
7. **`Persona Leads`** *(`29` cols `A:AC`)* — Decision-maker profiles, `Persona Type`, `Signal Date`, `Review Status` (synced w/ Queue), email discovery & verification columns.
8. **`Persona Mapper Settings`** *(`30` cols `A:AD`)* — `26` core cols (`Weight Business Need Fit`, `Weight ICP Fit`, thresholds, locked `Human Approval Required = TRUE` / `Auto Send Enabled = FALSE`, 3 separate `Email Priority Weight ...` cols, `Notes`, `Max Companies Per Run`, Verifier/Sender) + `4` trailing cols (`Search Provider`, `B2B DB Provider`, `Sender Email`, `Personas Per Company`).
9. **`Prospect Review Queue`** *(`54` cols `A:BB`)* — `45` base cols (`A:AS`) + tracking (`AT:AV`: `Dispatch Mode`, `Thread / Message ID`, `Draft Created At`) + provenance (`AW:AX`: `Jurisdiction`, `Lawful Basis / Provenance`) + **sequence tracking (`AY:BB`)**: `Sequence Step` (`0`), `Sequence Status` (10-option dropdown), `Next Follow-Up Due` (`yyyy-mm-dd`), `Reply / Sequence Note`.
10. **`Campaign Configuration`** *(`31` parameters, Rows `2–32`)* — Active campaign key-value view including `CUSTOM_BUSINESS_NEEDS`, `BUSINESS_NEED_FIT_WEIGHT` (`60`), `ICP_FIT_WEIGHT` (`40`), `HUMAN_APPROVAL_REQUIRED` (`TRUE`), `AUTO_SEND_ENABLED` (`FALSE`).
11. **`Company Database`** *(`11` cols `A:K`)* — Discovered account directory (`A:J`) + Col K `Persona Mapping Status` (`N Personas`, `N Persona(s) (0 valid email)`, `0 Personas (30d cooldown)`, `0 Personas (Stopped after retry)`, `Failed Run (...)`).
12. **`Research Evidence`** *(`9` cols `A:I`)* — Claim-level grounded citations (`Company` / `Persona`).
13. **`Agent Settings`** *(`4` cols `A:D`)* — Client-filtered credential status badges & editable guardrails (`DAILY_SPEND_CAP_USD`, `MIN_VERIFIER_CREDITS`, `DAILY_SEND_LIMIT`).
14. **`Execution Logs`** *(`6` cols `A:F`)* — Audit log (`Timestamp`, `Campaign ID`, `Action`, `Target`, `Status`, `Details`), including `MANUAL_COMPANY_TRIAGE`, `MANUAL_PROSPECT_TRIAGE`, `OUTREACH_FOLLOWUP_DRAFTS_CREATED`, `OUT_OF_CREDITS`, `AUTH_FAILED`, `AUTO_*`, and bypass/error events.
15. **`Lists & Settings`** *(`6` cols `A:F`)* — `Client - Account` registry + client-scoped whitelist/suppression rules.

---

## End-to-End Architecture & Draft-Only Sequence Flow

    [User / ControlPanel.html / Top Menu]
      │ Client/Owner -> Campaign + Manual Business Needs (incl. ESG preset)
      │ + Business Need % / ICP % (default 60/40; 35/65+70 for Path B) + CTA + $0 Audit
      ▼
    [Code.js] ──> Fail-closed ownership + assertCampaignRunnable_()
      ▼
    [CompanyDiscovery.js (Agent 1, batchTarget <= 8)]
      │ B2B DB (Apollo/Hunter limit:100+filters $0, PDL must_not)
      │ -> Universal $0 ICP pre-filter (Country/Size/Industry)
      │ -> Search API (2x4 = 8 domains) + AI (gemini-helium / 3.8-flash; 402 fail-fast)
      │ -> 2 scores (Business Need Fit + ICP Fit) + isDirectCompetitor + Evidence
      │ -> computeSharedCompanyOpportunityScore_() in JS -> 16-col Company Intelligence
      │    (Human Review Status = "Pending") + Research Evidence + Company Database
      ▼
    [Company Review Gate — Manual Option 2A OR AutoPipeline.js G/Y/R Triage]
      │ Requires BOTH Company Database.Status="Qualified" AND Human Review="Accepted"
      ▼
    [PersonaMapper.js + PersonaEnrichment.js (Agent 2)]
      │ Resilient array/wrapper JSON parsing; canonical normalizeSourceUrl_()
      │ Email waterfall: Pattern/Published -> Apollo/Hunter -> 1x Hunter Domain Search
      │   pattern rescue (before PDL) -> Verifier (first.last->flast, lastf, >=2 fail rule,
      │   up to 2 alternates if unproven & MX alive; 0 double-verify)
      │ -> Outreach_Sequence_Skill.md Email 1:
      │    * Path A (cited evidence exists) -> evidence-grounded draft
      │    * Path B (no usable evidence)    -> clean generic campaign email (hook="")
      │ -> Writes 54-col Prospect Review Queue (AY: Step 0, AZ: Draft Only)
      ▼
    [EmailSender.js + EmailDispatchers.js (Drafts-Only Sequence Execution)]
      │ "📝 Create Outreach Drafts (Safe Review)":
      │   1) Email 1 drafts (never auto-sent)
      │   2) Due Email 2 (+5bd) / Email 3 (+7bd) drafts (strictly Drafts Only,
      │      Re: <Email 1 Subject>, $0 Skill copy, CASL footer, 90d TTL, suppression check)
      │      ONLY when Send Status="Sent", Step 1 or 2, Status=Active/OOO & Due <= today.
      ▼
    [User Reviews & Sends Draft Manually from Gmail / Microsoft 365]
      ▼
    [EmailEventsDeliverability.js (Hourly or On-Demand Sync)]
      │ • Detects manual send -> promotes to Sent, advances Step (0->1->2->3),
      │   sets Active (Next Due) (+5bd / +7bd) or Completed (3/3 Sent)
      │ • Hard Bounce / Opt-Out -> auto-suppresses + stops sequence
      │ • OOO / Auto-Reply -> Paused (Out of Office) (return+2bd or +7d; NO alert)
      │ • Soft Decline -> Closed — Not Interested (NO alert)
      │ • Human Reply / Deferred / Referral -> Stopped (neutral status, NO "Sales Qualified")
      │   + 1 digest email per client outside ScriptLock
      │ • Updates EmailEvents, Email Deliverability (RECONCILED) & Dashboard KPIs