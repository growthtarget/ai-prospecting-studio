/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AGENT 2: PERSONA IDENTIFICATION, RESEARCH & EMAIL CURATION (CLIENT-ISOLATED)
 * ============================================================================
 * File 1 of 2: PersonaMapper.js
 * Pair with:   PersonaEnrichment.js (Search, B2B DB, Email Waterfall & Guards)
 * ============================================================================
 */

const PERSONA_BATCH_MAX_RUNTIME_MS_ = 250000; // ~4.1 min batch cutoff
const PERSONA_BATCH_AI_BUFFER_MS_ = 15000;    // Safety buffer for post-AI writes
const PERSONA_ZERO_COOLDOWN_DAYS_ = 30;

const PERSONA_MAPPER_HEADERS_ = {
  companies: ['Campaign ID','Campaign Name','Company ID','Company Name','Country','Industry','Company Size','Business Triggers','Company Opportunity Score','Company Opportunity','Evidence URLs','Evidence Checked Date','Verification Status','Human Review Status','Last Enriched At','Company Score Rationale'],
  personas: ['Campaign ID','Campaign Name','Company ID','Company Name','Industry','Persona ID','Name','Title','Persona Type','LinkedIn URL','Signal','Signal Date','Evidence URL','Buying Signal','Verification Status','Confidence','Persona Fit Score','Personalized Hook','Review Status','Last Verified At','Business Email','Email Domain','Email Source URL','Email Discovery Method','Email Verification Status','Email Verification Date','Email Verification Provider','Email Identity Confidence','Email Verification Notes'],
  settings: ['Campaign ID','Campaign Name','Persona Mapper Enabled','AI Provider','AI Model','Persona Titles','Search Keywords','Campaign Focus','Evidence Period Months','Research Depth','Weight Business Need Fit','Weight ICP Fit','Minimum Company Opportunity Score','Minimum Persona Confidence','Minimum Email Priority Score','Human Approval Required','Auto Send Enabled','Email Priority Weight Company Score','Email Priority Weight Persona Fit','Email Priority Weight Buying Signal','Notes','Max Companies Per Run','Email Verification Provider','Email Verification Endpoint','Email Sender Provider','Email Sender Endpoint','Search Provider','B2B DB Provider','Sender Email','Personas Per Company'],
  queue: ['Campaign ID','Campaign Name','Company ID','Company Name','Persona ID','Name','Title','Business Email','Company Opportunity Score','Persona Fit Score','Buying Signal','Priority Score','Priority Tier','Priority Score Rationale','Draft Subject','Draft Email','Evidence URLs','Review Status','Reviewer','Reviewer Notes','Reviewed At','Human Approval Status','Approved By','Approved At','Send Status','Sent At','Send Error','Country','Industry','Company Opportunity','Persona Type','LinkedIn URL','Email Domain','Email Source URL','Email Discovery Method','Email Verification Status','Email Verification Date','Email Verification Provider','Email Identity Confidence','Email Verification Notes','Queue Status','Compliance Status','Suppression Check','Date Added','Personalized Hook','Dispatch Mode','Thread / Message ID','Draft Created At','Jurisdiction','Lawful Basis / Provenance','Sequence Step','Sequence Status','Next Follow-Up Due','Reply / Sequence Note'],
  logs: ['Timestamp', 'Campaign ID', 'Action', 'Target', 'Status', 'Details']
};

const PERSONA_MAPPER_SHEETS_ = {
  companies: 'Company Intelligence',
  personas: 'Persona Leads',
  settings: 'Persona Mapper Settings',
  queue: 'Prospect Review Queue',
  evidence: 'Research Evidence',
  logs: 'Execution Logs'
};

// ============================================================================
// 1. PUBLIC ENTRY POINTS & BATCH ENGINE
// ============================================================================

function getPersonaSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

function runPersonaMapperFromSidebar(campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const spreadsheet = getPersonaSpreadsheet_();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'Persona Mapper is already running. Try again after it finishes.' };
  }
  try {
    const activeId = String(campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || '').trim();
    if (!activeId) return { success: false, message: 'No Campaign ID provided and no Active Campaign is selected.' };
    return executePersonaMapperBatch_(spreadsheet, activeId);
  } catch (err) {
    Logger.log('Persona Mapper Error: ' + err.stack);
    return { success: false, message: 'Persona Mapper error: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function runPersonaMapperForSelectedCampaign() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const spreadsheet = getPersonaSpreadsheet_();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    if (ui) ui.alert('Persona Mapper is already running. Please wait.'); else Logger.log('Persona Mapper is already running.');
    return;
  }

  try {
    ensurePersonaMapperSheets_(spreadsheet);
    const campaignId = getPersonaMapperCampaignId_(spreadsheet, ui);
    if (!campaignId) return;
    const result = executePersonaMapperBatch_(spreadsheet, campaignId);
    if (ui && result && result.message) {
      ui.alert(result.success ? 'Persona Mapper Complete' : 'Persona Mapper Paused', result.message, ui.ButtonSet.OK);
    } else if (result && result.message) {
      Logger.log(result.message);
    }
  } catch (err) {
    if (ui) ui.alert('Persona Mapper Error', err.message, ui.ButtonSet.OK); else Logger.log('Persona Mapper Error: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function classifyPersonaAiBatchError_(errMsg) {
  const msg = String(errMsg || '');
  const low = msg.toLowerCase();

  const isHardStop = (
    msg.indexOf('RUNAWAY LOOP ABORTED') >= 0 ||
    low.indexOf('daily_spend_cap') >= 0 ||
    low.indexOf('daily api spend') >= 0 ||
    low.indexOf('remaining daily budget') >= 0 ||
    msg.indexOf('Ownership mismatch') >= 0 ||
    msg.indexOf('Fail-closed') >= 0 ||
    msg.indexOf('Cannot resolve') >= 0 ||
    msg.indexOf('cannot be verified') >= 0 ||
    msg.indexOf('Missing client credential') >= 0 ||
    msg.indexOf('Missing local agency credential') >= 0 ||
    msg.indexOf('Strict client isolation') >= 0 ||
    /\bhttp\s*401\b|gemini api error \(401\b/i.test(msg) ||
    low.indexOf('api_key_invalid') >= 0 ||
    low.indexOf('invalid_api_key') >= 0 ||
    low.indexOf('api key not valid') >= 0 ||
    low.indexOf('not configured') >= 0 ||
    low.indexOf('not found in project settings') >= 0 ||
    low.indexOf('universal callai() router is not defined') >= 0
  );

  if (isHardStop) {
    return { isHardStop: true, isProviderBatchStop: false, note: 'AI Auth / Config Hard Stop', reasonNote: 'AI Auth / Config Hard Stop' };
  }

  const isPermissionError = /\bhttp\s*403\b|gemini api error \(403\b|\bpermission_denied\b|\bpermission denied\b/i.test(msg);
  const isRateLimitError = /\bhttp\s*429\b|gemini api error \(429\b|\bresource_exhausted\b|\brate[_\s-]*limit(?:_exceeded)?\b|\btoo many requests\b/i.test(msg);
  const isQuotaError = /\bhttp\s*402\b|gemini api error \(402\b|\bprepayment\s+credits\b|\binsufficient_quota\b|\bexceeded your current quota\b|\bquota[_\s-]*(?:exceeded|exhausted|limit)\b|\bbilling_hard_limit\b|\bbilling_not_active\b/i.test(msg);

  if (isPermissionError || isRateLimitError || isQuotaError) {
    let note = 'AI Quota / Rate Limit';
    if (isPermissionError && !isRateLimitError && !isQuotaError) {
      note = 'AI Permission Error (403)';
    } else if (isQuotaError) {
      note = /\b402\b|prepayment\s+credits|billing_not_active/i.test(msg)
        ? 'AI Billing / Credits Exhausted (402)'
        : 'AI Quota Exhausted';
    } else if (isRateLimitError) {
      note = 'AI Rate Limit (429)';
    }
    return { isHardStop: false, isProviderBatchStop: true, note: note, reasonNote: note };
  }

  return { isHardStop: false, isProviderBatchStop: false, note: 'AI Provider Error', reasonNote: 'AI Provider Error' };
}

function executePersonaMapperBatch_(spreadsheet, activeId, options) {
  ensurePersonaMapperSheets_(spreadsheet);
  if (!activeId || !String(activeId).trim()) {
    return { success: false, message: 'No Campaign ID provided. Select or save an Active Campaign first.' };
  }

  const settings = getPersonaMapperSettings_(spreadsheet, activeId);
  if (!toBoolean_(settings['Persona Mapper Enabled'])) {
    return { success: false, message: 'Persona Mapper is disabled for campaign ' + activeId + '. Enable it in settings.' };
  }

  const clientName = resolveVerifiedPersonaClientName_(spreadsheet, activeId, settings);
  settings['Department'] = clientName;

  if (typeof assertCampaignRunnable_ === 'function') {
    try {
      assertCampaignRunnable_(spreadsheet, activeId, {
        allowDraft: true,
        actionLabel: 'Persona Mapping'
      });
    } catch (guardErr) {
      const guardMsg = String(guardErr && guardErr.message ? guardErr.message : guardErr);
      appendExecutionLogRow_(
        spreadsheet,
        activeId,
        'CAMPAIGN_STATUS_BLOCKED',
        'Campaign Status Guard',
        'WARN',
        '[' + clientName + '] ' + guardMsg
      );
      return { success: false, message: guardMsg };
    }
  }

  const providerChoice = String(settings['AI Provider'] || 'GEMINI').toUpperCase();
  const modelChoice = resolvePersonaAiModel_(providerChoice, settings['AI Model']);
  const providerLabel = providerChoice === 'OPENAI' ? 'OpenAI (' + modelChoice + ')' : 'Google Gemini (' + modelChoice + ')';

  const reviewGateState = {
    qualifiedDbCount: 0,
    acceptedCount: 0,
    pendingReviewCount: 0,
    rejectedReviewCount: 0,
    missingIntelCount: 0,
    pendingSamples: []
  };

  const allQualifiedCompanies = getPersonaMapperCompanies_(spreadsheet, activeId, settings, {
    skipAlreadyMapped: false,
    reviewGateState: reviewGateState
  });

  if (!allQualifiedCompanies.length) {
    if (reviewGateState.qualifiedDbCount > 0) {
      const blockedCount = reviewGateState.pendingReviewCount + reviewGateState.rejectedReviewCount;
      const sampleSuffix = reviewGateState.pendingSamples.length > 0
        ? (' (' + reviewGateState.pendingSamples.join(', ') + (blockedCount > reviewGateState.pendingSamples.length ? ', ...' : '') + ')')
        : '';
      return {
        success: false,
        awaitingHumanReview: true,
        pendingReviewCount: reviewGateState.pendingReviewCount,
        message: 'Persona Mapper paused: ' + reviewGateState.qualifiedDbCount +
          ' qualified company record(s) in campaign ' + activeId +
          ' require human approval before Persona Mapping (' +
          reviewGateState.pendingReviewCount + ' pending, ' + reviewGateState.rejectedReviewCount + ' rejected)' +
          sampleSuffix +
          '. Open "Company Intelligence" (or "Company Database"), review the companies, and set "Human Review Status" = "Accepted" (or click "Approve Selected Companies" in the studio menu) before running Step 2.'
      };
    }
    return { success: false, message: 'No qualified companies found for campaign ' + activeId + ' in Company Database. Run Step 1 first (or approve Needs Review rows)!' };
  }

  const cooldownState = { skippedCooldownCount: 0, skippedStoppedCount: 0 };
  const unmappedCompanies = getPersonaMapperCompanies_(spreadsheet, activeId, settings, {
    skipAlreadyMapped: true,
    cooldownState: cooldownState
  });
  const properties = PropertiesService.getDocumentProperties();
  const cursorKey = 'PERSONA_MAPPER_CURSOR_' + activeId;

  if (!unmappedCompanies.length) {
    properties.deleteProperty(cursorKey);
    const skipParts = [];
    if (cooldownState.skippedCooldownCount > 0) {
      skipParts.push(cooldownState.skippedCooldownCount + ' attempted 0-persona account(s) skipped under 30-day cooldown');
    }
    if (cooldownState.skippedStoppedCount > 0) {
      skipParts.push(cooldownState.skippedStoppedCount + ' account(s) permanently stopped after post-cooldown retry');
    }
    const cooldownSuffix = skipParts.length > 0
      ? (' (' + skipParts.join('; ') + ' — clear "Persona Mapping Status" in Company Database to force retry).')
      : '';
    const pendingGateSuffix = reviewGateState.pendingReviewCount > 0
      ? (' Note: ' + reviewGateState.pendingReviewCount + ' additional qualified company record(s) are awaiting human approval (Human Review Status = "Pending"' +
        (reviewGateState.pendingSamples.length ? (': ' + reviewGateState.pendingSamples.join(', ')) : '') +
        '). Set Human Review Status = "Accepted" in Company Intelligence to include them.')
      : '';
    return {
      success: true,
      count: 0,
      allMapped: reviewGateState.pendingReviewCount === 0,
      pendingReviewCount: reviewGateState.pendingReviewCount,
      message: 'All ' + allQualifiedCompanies.length + ' human-accepted qualified company record(s) in campaign ' + activeId +
        ' have already been mapped or attempted recently' + cooldownSuffix + pendingGateSuffix +
        (reviewGateState.pendingReviewCount === 0 ? ' Increase Discovery Limit and run Step 1 to add new companies first.' : '')
    };
  }

  validatePersonaPreRunGuardrails_(spreadsheet, activeId, settings, { requireAi: true, strictVerifier: false });

  const runtimeState = {
    spreadsheet: spreadsheet,
    searchExhausted: false,
    verifierExhausted: false,
    b2bExhausted: {},
    warnings: [],
    warnedServices: {}
  };

  if (reviewGateState.pendingReviewCount > 0) {
    runtimeState.warnings.push(
      'ℹ️ ' + reviewGateState.pendingReviewCount + ' qualified company record(s) skipped awaiting human approval (Human Review Status = "Accepted"' +
      (reviewGateState.pendingSamples.length ? (': ' + reviewGateState.pendingSamples.join(', ')) : '') + ').'
    );
  }

  const searchProv = String(settings['Search Provider'] || 'None (AI Grounding Only)').trim();
  if (searchProv && searchProv.toLowerCase().indexOf('none') < 0 && searchProv.toLowerCase().indexOf('ai grounding') < 0) {
    const sKeyRes = resolveSearchProviderSecret_(spreadsheet, settings, searchProv);
    if (!sKeyRes.key) {
      runtimeState.searchExhausted = true;
      handleServiceBypassWarning_(runtimeState, searchProv, clientName, activeId, 'Missing ' + sKeyRes.expectedProperty + ' — using AI / B2B fallback.', false);
    }
  }

  const verifierProv = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
  if (verifierProv && verifierProv.toLowerCase() !== 'none') {
    if (!resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false })) {
      runtimeState.verifierExhausted = true;
      handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, 'No verifier API key configured — using B2B verification or safe "unverified / Needs Review".', false);
    }
  }

  const b2bPlan = resolveActiveB2bProvidersPlan_(spreadsheet, settings, runtimeState, activeId, clientName);
  runPreRunServiceCreditChecks_(spreadsheet, settings, runtimeState, b2bPlan, activeId, clientName);

  const suppressionRules = loadSuppressionRulesFromSettings_(spreadsheet, clientName);
  const existingPersonaTracker = getExistingCampaignPersonas_(spreadsheet, activeId);
  const mappedTracker = getMappedCompanyTracker_(spreadsheet, activeId);
  const domainPatternMemory = buildWorkbookDomainPatternMemory_(spreadsheet);
  const batchLimit = Math.max(1, Math.min(10, Number(settings['Max Companies Per Run']) || 3));
  const batchCompanies = unmappedCompanies.slice(0, batchLimit);
  const isPilotCampaign = activeId.toUpperCase().indexOf('PILOT-') === 0;
  const newlyInvalidEntries = [];
  const validationCache = {};

  appendExecutionLogRow_(
    spreadsheet,
    activeId,
    'PERSONA_MAPPING_START',
    providerLabel + ' / ' + (settings['B2B DB Provider'] || 'None') + ' / ' + searchProv,
    'INFO',
    '[' + clientName + '] Starting batch for ' + batchCompanies.length + ' unmapped accepted company record(s) (Pending review skipped: ' + reviewGateState.pendingReviewCount + ', Cooldown skipped: ' + cooldownState.skippedCooldownCount + ', Stopped after retry skipped: ' + cooldownState.skippedStoppedCount + ').'
  );

  let processed = 0, attemptedCount = 0, failedRunCount = 0, mappedPersonaCount = 0, skippedDuplicatePersonas = 0;
  let rejectedPlaceholderCount = 0, strippedLinkedInCount = 0, autoSuppressedInvalidCount = 0;
  let skippedBelowScoreThresholdCount = 0, cappedAboveLimitCount = 0;
  let patternRescueCount = 0, searchCompaniesEnriched = 0, searchLinkedInCandidatesFound = 0;
  let b2bVerifiedMatchesCount = 0, b2bDiscoveredCount = 0, stage1CacheHitsCount = 0;
  let pausedForTimeBudget = false;
  let abortedByProviderError = false;
  let providerAbortNote = '';
  const defaultDeadlineMs = Date.now() + PERSONA_BATCH_MAX_RUNTIME_MS_;
  const optDeadline = (options && options.deadlineMs !== undefined && options.deadlineMs !== null)
    ? Number(options.deadlineMs)
    : NaN;
  const batchDeadlineMs = (isFinite(optDeadline) && optDeadline > 0)
    ? Math.min(defaultDeadlineMs, optDeadline)
    : defaultDeadlineMs;

  const maxPersonasPerCompany = Math.max(1, Math.min(5, Number(settings['Personas Per Company']) || 2));
  const minCompanyScore = Number(settings['Minimum Company Opportunity Score']) || 0;
  const rawPersonaThreshold = settings['Minimum Persona Confidence'];
  const numericPersonaMin = Number(rawPersonaThreshold);
  const hasNumericPersonaThreshold = (rawPersonaThreshold !== '' && rawPersonaThreshold !== null && rawPersonaThreshold !== undefined && isFinite(numericPersonaMin));
  const minPersonaScoreVal = hasNumericPersonaThreshold ? numericPersonaMin : 0;
  const minConfidenceRank = resolveMinPersonaConfidenceRank_(rawPersonaThreshold);
  const minEmailPriorityScore = resolveNumericPersonaThreshold_(settings['Minimum Email Priority Score'], 80);

  const companiesSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.companies);
  const personasSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.personas);
  const queueSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.queue);
  const companiesCache = createPersonaSheetUpsertCache_(companiesSheet, PERSONA_MAPPER_HEADERS_.companies, 'company');
  const personasCache = createPersonaSheetUpsertCache_(personasSheet, PERSONA_MAPPER_HEADERS_.personas, 'persona');
  const queueCache = createPersonaSheetUpsertCache_(queueSheet, PERSONA_MAPPER_HEADERS_.queue, 'queue');

  const evidenceSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.evidence);
  const activeCidLower = String(activeId || '').trim().toLowerCase();
  const batchEvidenceRecords = (evidenceSheet && evidenceSheet.getLastRow() > 1)
    ? getPersonaMapperSheetRecords_(evidenceSheet).filter(function(r) {
      return String(r['Campaign ID'] || '').trim().toLowerCase() === activeCidLower;
    })
    : [];

  let batchInFlightError = false;
  try {
  for (let index = 0; index < batchCompanies.length; index++) {
    if ((index > 0 && Date.now() > (batchDeadlineMs - 25000)) ||
        (index === 0 && isFinite(optDeadline) && optDeadline > 0 && Date.now() > (batchDeadlineMs - 22000))) {
      pausedForTimeBudget = true;
      break;
    }

    const company = batchCompanies[index];
    const companyId = String(company['Company ID'] || '').trim();
    const companyName = String(company['Company name'] || company['Company Name'] || '').trim();
    const normCompName = normalizePersonaCompanyName_(companyName);

    if ((companyId && mappedTracker.companyIds[companyId.toLowerCase()]) || (normCompName && mappedTracker.companyNames[normCompName])) {
      continue;
    }

    attemptedCount++;
    const companyDomain = extractPersonaDomainFromUrl_(company['Domain'] || company['Website'] || '');
    const domainStats = companyDomain && domainPatternMemory[companyDomain] ? domainPatternMemory[companyDomain] : null;
    const evidenceSnippets = getCompanyEvidenceSnippets_(spreadsheet, activeId, companyName, batchEvidenceRecords);

    const hasKnownDomainPattern = Boolean(
      domainStats && (
        (domainStats.validPatterns && Object.keys(domainStats.validPatterns).length > 0) ||
        (domainStats.unverifiedPatterns && Object.keys(domainStats.unverifiedPatterns).length > 0)
      )
    );
    const hasActiveB2b = Boolean(b2bPlan && Array.isArray(b2bPlan.providers) && b2bPlan.providers.length > 0);
    const searchContext = fetchPersonaSearchContext_(company, settings, spreadsheet, runtimeState, {
      hasActiveB2b: hasActiveB2b,
      hasKnownDomainPattern: hasKnownDomainPattern
    });
    if (searchContext && searchContext.enabled) {
      if (searchContext.hasResults) searchCompaniesEnriched++;
      searchLinkedInCandidatesFound += (searchContext.linkedinResults ? searchContext.linkedinResults.length : 0);
    }

    const b2bDiscovery = fetchB2bStage1Discovery_(company, settings, spreadsheet, b2bPlan, searchContext, runtimeState);
    if (b2bDiscovery && b2bDiscovery.candidates && b2bDiscovery.candidates.length > 0) {
      b2bDiscoveredCount += b2bDiscovery.candidates.length;
    }
    if ((searchContext && searchContext.fromRetryCache) || (b2bDiscovery && b2bDiscovery.fromRetryCache)) {
      stage1CacheHitsCount++;
    }

    const hasSearchCandidates = Boolean(searchContext && searchContext.linkedinResults && searchContext.linkedinResults.length > 0);
    const hasB2bCandidates = Boolean(b2bDiscovery && b2bDiscovery.candidates && b2bDiscovery.candidates.length > 0);
    const useAiWebSearch = !(hasSearchCandidates || hasB2bCandidates);
    const existingIntelScore = getExistingCompanyIntelligenceScore_(spreadsheet, activeId, companyId, companyName, companiesCache);

    let aiResponse;
    try {
      aiResponse = executeAiCall_({
        campaignId: activeId,
        clientName: clientName,
        provider: providerChoice,
        model: modelChoice,
        prompt: buildPersonaMapperPrompt_(company, settings, evidenceSnippets, searchContext, domainStats, b2bDiscovery, useAiWebSearch, {
          skipCompanyScoring: Boolean(existingIntelScore)
        }),
        enableWebSearch: useAiWebSearch,
        json: true,
        operation: 'PersonaMapping',
        deadlineMs: batchDeadlineMs - PERSONA_BATCH_AI_BUFFER_MS_,
        spreadsheet: spreadsheet
      });
    } catch (aiErr) {
      const aiErrMsg = String(aiErr && aiErr.message ? aiErr.message : aiErr);
      const lowErr = aiErrMsg.toLowerCase();
      if (processed > 0 && lowErr.indexOf('remaining batch time budget') >= 0) {
        attemptedCount = Math.max(0, attemptedCount - 1);
        pausedForTimeBudget = true;
        break;
      }

      const errClass = classifyPersonaAiBatchError_(aiErrMsg);
      if (errClass.isHardStop) {
        throw aiErr;
      }

      if (errClass.isProviderBatchStop) {
        failedRunCount++;
        abortedByProviderError = true;
        providerAbortNote = errClass.reasonNote || errClass.note || 'AI Provider Error';
        updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, 0, {
          isFailedRun: true,
          note: providerAbortNote
        });
        appendExecutionLogRow_(
          spreadsheet,
          activeId,
          'PERSONA_COMPANY_FAILED',
          companyName,
          'ERROR',
          '[' + clientName + '] Batch stopped on ' + providerAbortNote + ' — affected & remaining companies stay retryable: ' + aiErrMsg.slice(0, 320)
        );
        runtimeState.warnings.push('⛔ Batch stopped on ' + companyName + ' (' + providerAbortNote + ': ' + aiErrMsg.slice(0, 180) + '). Affected and remaining companies stay retryable.');
        if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
        if (normCompName) mappedTracker.companyNames[normCompName] = true;
        break;
      }

      failedRunCount++;
      updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, 0, {
        isFailedRun: true,
        note: 'AI Provider Error'
      });
      appendExecutionLogRow_(
        spreadsheet,
        activeId,
        'PERSONA_COMPANY_FAILED',
        companyName,
        'WARN',
        '[' + clientName + '] AI provider error — recorded as Failed Run (eligible for retry): ' + aiErrMsg.slice(0, 320)
      );
      runtimeState.warnings.push('⚠️ ' + companyName + ': AI provider error — marked Failed Run (no 30-day cooldown; retry anytime).');
      if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
      if (normCompName) mappedTracker.companyNames[normCompName] = true;
      continue;
    }

    let groundingBypassedForCompany = false;
    if (useAiWebSearch && providerChoice === 'GEMINI' && aiResponse && aiResponse.usedSearchGrounding === false) {
      const groundingEnabled = (typeof isGeminiSearchGroundingEnabled_ === 'function')
        ? isGeminiSearchGroundingEnabled_({ campaignId: activeId, clientName: clientName, spreadsheet: spreadsheet })
        : true;
      if (groundingEnabled) {
        groundingBypassedForCompany = true;
        handleServiceBypassWarning_(runtimeState, 'Gemini Search Grounding', clientName, activeId, 'Google Search Grounding unavailable or quota/429 exhausted — bypassed to Standard JSON.', false);
      }
    }

    const rawJsonOrParsed = (aiResponse && aiResponse.json && typeof aiResponse.json === 'object')
      ? aiResponse.json
      : (aiResponse && aiResponse.text ? parsePersonaStandaloneJson_(aiResponse.text) : null);
    const parsedPayload = Array.isArray(rawJsonOrParsed)
      ? { personas: rawJsonOrParsed }
      : ((rawJsonOrParsed && typeof rawJsonOrParsed === 'object') ? rawJsonOrParsed : null);

    const rawResponsePreview = String((aiResponse && aiResponse.text) || '').replace(/\s+/g, ' ').trim().slice(0, 140);
    let rawPersonasEntries = null;
    let schemaFailureNote = 'Invalid AI Response';
    let schemaFailureLogMsg = '[' + clientName + '] AI returned invalid or incomplete JSON — recorded as Failed Run (no 30-day cooldown).' +
      (rawResponsePreview ? (' Preview: ' + rawResponsePreview) : '');
    let schemaFailureWarnMsg = '⚠️ ' + companyName + ': Invalid AI response — marked Failed Run (no 30-day cooldown; retry anytime).';

    if (parsedPayload) {
      if (Array.isArray(parsedPayload.personas)) {
        rawPersonasEntries = parsedPayload.personas;
      } else if (Array.isArray(parsedPayload.persona)) {
        rawPersonasEntries = parsedPayload.persona;
      } else if (parsedPayload.persona && typeof parsedPayload.persona === 'object') {
        rawPersonasEntries = [parsedPayload.persona];
      } else if (Array.isArray(parsedPayload.leads)) {
        rawPersonasEntries = parsedPayload.leads;
      } else if (Array.isArray(parsedPayload.candidates)) {
        rawPersonasEntries = parsedPayload.candidates;
      } else if (Array.isArray(parsedPayload.results)) {
        rawPersonasEntries = parsedPayload.results;
      } else if (Array.isArray(parsedPayload.decisionMakers)) {
        rawPersonasEntries = parsedPayload.decisionMakers;
      } else if (Array.isArray(parsedPayload.contacts)) {
        rawPersonasEntries = parsedPayload.contacts;
      } else if (parsedPayload.data && Array.isArray(parsedPayload.data.personas)) {
        rawPersonasEntries = parsedPayload.data.personas;
      } else if (Array.isArray(parsedPayload.data)) {
        rawPersonasEntries = parsedPayload.data;
      }
    }

    let hasValidPersonasSchema = Array.isArray(rawPersonasEntries);
    if (hasValidPersonasSchema && rawPersonasEntries.length > 0) {
      const structurallyValidCount = rawPersonasEntries.filter(isStructurallyValidPersonaEntry_).length;
      if (structurallyValidCount === 0) {
        hasValidPersonasSchema = false;
        schemaFailureNote = 'Malformed AI Personas';
        schemaFailureLogMsg = '[' + clientName + '] AI returned ' + rawPersonasEntries.length + ' persona entry(ies) with none structurally valid — recorded as Failed Run (no 30-day cooldown).';
        schemaFailureWarnMsg = '⚠️ ' + companyName + ': AI returned malformed persona entries (none structurally valid) — marked Failed Run (no 30-day cooldown; retry anytime).';
      }
    }

    if (!hasValidPersonasSchema) {
      failedRunCount++;
      updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, 0, {
        isFailedRun: true,
        note: schemaFailureNote
      });
      appendExecutionLogRow_(
        spreadsheet,
        activeId,
        'PERSONA_COMPANY_FAILED',
        companyName,
        'WARN',
        schemaFailureLogMsg
      );
      runtimeState.warnings.push(schemaFailureWarnMsg);
      if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
      if (normCompName) mappedTracker.companyNames[normCompName] = true;
      continue;
    }

    const result = parsedPayload;
    const rawCompanyPayload = (result.company && typeof result.company === 'object' && !Array.isArray(result.company))
      ? result.company
      : {};
    const citations = aiResponse.citations || [];
    const grounding = (typeof extractGroundingMetadata_ === 'function' && aiResponse)
      ? extractGroundingMetadata_(aiResponse.raw || aiResponse)
      : { citationsByUrl: {}, searchQueries: [] };

    if (Array.isArray(citations) && citations.length > 0) {
      if (!grounding.citationsByUrl) grounding.citationsByUrl = {};
      citations.forEach(function(citUrl) {
        const cleanCit = sanitizeHttpUrl_(citUrl);
        if (!cleanCit) return;
        const normCit = normalizeSourceUrl_(cleanCit);
        if (normCit && !grounding.citationsByUrl[normCit]) grounding.citationsByUrl[normCit] = true;
      });
    }

    const personasList = rawPersonasEntries;
    const validCandidates = [];
    for (let pIdx = 0; pIdx < personasList.length; pIdx++) {
      const rawPersona = personasList[pIdx];
      if (!rawPersona || typeof rawPersona !== 'object' || Array.isArray(rawPersona)) {
        rejectedPlaceholderCount++;
        continue;
      }
      const cleanCheck = sanitizePersonaCandidate_(rawPersona, company, aiResponse, grounding, searchContext, b2bDiscovery);
      if (cleanCheck.strippedLinkedIn) strippedLinkedInCount++;
      if (!cleanCheck.valid) {
        rejectedPlaceholderCount++;
        continue;
      }
      validCandidates.push(cleanCheck.persona);
    }

    if (personasList.length > 0 && validCandidates.length === 0) {
      failedRunCount++;
      const failNote = groundingBypassedForCompany ? 'Search/Grounding Unavailable' : 'No Valid Persona Entries';
      updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, 0, {
        isFailedRun: true,
        note: failNote
      });
      appendExecutionLogRow_(
        spreadsheet,
        activeId,
        'PERSONA_COMPANY_FAILED',
        companyName,
        'WARN',
        '[' + clientName + '] AI returned ' + personasList.length + ' persona entry(ies) but 0 passed candidate validation — recorded as Failed Run (no 30-day cooldown).'
      );
      runtimeState.warnings.push('⚠️ ' + companyName + ': AI persona entries present but none valid — marked Failed Run (no 30-day cooldown; retry anytime).');
      if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
      if (normCompName) mappedTracker.companyNames[normCompName] = true;
      continue;
    }

    const companyScore = existingIntelScore || scoreCompanyOpportunity_(rawCompanyPayload, settings);
    const companyRecord = makeCompanyIntelligenceRecord_(company, rawCompanyPayload, companyScore, citations, settings, spreadsheet);
    upsertPreservingNonEmpty_(companiesSheet, PERSONA_MAPPER_HEADERS_.companies, 'company', companyRecord, companiesCache);

    let mappedForThisCompany = 0;
    let nonBlockedForThisCompany = 0;

    const eligibleCandidates = [];
    validCandidates.forEach(function(persona, cIdx) {
      function logSkippedPersonaGate(reasonText) {
        appendExecutionLogRow_(
          spreadsheet,
          activeId,
          'PERSONA_CANDIDATE_SKIPPED',
          companyName + ' — ' + (persona.name || 'Candidate'),
          'INFO',
          '[' + clientName + '] ' + (persona.name || '') + ' (' + (persona.title || 'No Title') + ') skipped: ' + reasonText
        );
      }

      const confidence = titleCaseSignal_(persona.confidence) || 'Medium';
      const confRank = confidenceRank_(confidence);
      if (confidence === 'Low' || confRank < minConfidenceRank) {
        skippedBelowScoreThresholdCount++;
        logSkippedPersonaGate('Confidence "' + confidence + '" below minimum threshold (' + (rawPersonaThreshold || 'Medium') + ')');
        return;
      }
      if (companyScore.score < minCompanyScore) {
        skippedBelowScoreThresholdCount++;
        logSkippedPersonaGate('Company score ' + companyScore.score + ' < min ' + minCompanyScore);
        return;
      }

      const fitScore = scorePersonaFit_(persona.fitDimensions || {});
      if (hasNumericPersonaThreshold && fitScore < minPersonaScoreVal) {
        skippedBelowScoreThresholdCount++;
        logSkippedPersonaGate('Persona Fit Score ' + fitScore + ' < min ' + minPersonaScoreVal + ' (Confidence: ' + confidence + ')');
        return;
      }

      const freshness = evaluateSignalDateFreshness_(persona.signalDate, settings['Evidence Period Months'], spreadsheet);
      persona.signalDate = freshness.isoDate;
      if (freshness.isOutsideLookback) {
        persona.buyingSignal = 'Emerging';
        persona._signalStaleHold = freshness.isVeryStale;
        persona._signalFreshnessNote = freshness.note;
      } else if (freshness.isUndated) {
        if (titleCaseSignal_(persona.buyingSignal) !== 'Emerging') {
          persona.buyingSignal = 'Relevant';
        }
        persona._signalStaleHold = false;
        persona._signalFreshnessNote = freshness.note;
      }

      const priorityScore = computePersonaPriorityScore_(companyScore.score, fitScore, persona.buyingSignal, settings);
      if (priorityScore < minEmailPriorityScore) {
        skippedBelowScoreThresholdCount++;
        logSkippedPersonaGate(
          'Email Priority Score ' + priorityScore + ' < min ' + minEmailPriorityScore +
          ' (Company: ' + companyScore.score + ', Fit: ' + fitScore + ', Signal: ' + (persona.buyingSignal || 'Relevant') + ')'
        );
        return;
      }

      if (isDuplicatePersonaInCampaign_(persona, company, existingPersonaTracker)) {
        skippedDuplicatePersonas++;
        return;
      }

      eligibleCandidates.push({
        persona: persona,
        fitScore: fitScore,
        priorityScore: priorityScore,
        confRank: confRank,
        origIdx: cIdx
      });
    });

    eligibleCandidates.sort(function(a, b) {
      if (b.fitScore !== a.fitScore) return b.fitScore - a.fitScore;
      if (b.priorityScore !== a.priorityScore) return b.priorityScore - a.priorityScore;
      if (b.confRank !== a.confRank) return b.confRank - a.confRank;
      return a.origIdx - b.origIdx;
    });

    const seenInBatchNames = {};
    const seenInBatchLi = {};
    const seenInBatchEmails = {};
    const uniqueEligibleCandidates = [];
    eligibleCandidates.forEach(function(item) {
      const p = item.persona;
      const nKey = normalizePersonaName_(p.name || '');
      const liKey = normalizeLinkedInUrl_(p.linkedinUrl || '');
      const emKey = String(p.businessEmail || p.email || '').trim().toLowerCase();
      if ((nKey && seenInBatchNames[nKey]) || (liKey && seenInBatchLi[liKey]) || (emKey && seenInBatchEmails[emKey])) {
        skippedDuplicatePersonas++;
        return;
      }
      if (nKey) seenInBatchNames[nKey] = true;
      if (liKey) seenInBatchLi[liKey] = true;
      if (emKey) seenInBatchEmails[emKey] = true;
      uniqueEligibleCandidates.push(item);
    });

    if (uniqueEligibleCandidates.length > maxPersonasPerCompany) {
      cappedAboveLimitCount += (uniqueEligibleCandidates.length - maxPersonasPerCompany);
    }
    const cappedCandidates = uniqueEligibleCandidates.slice(0, maxPersonasPerCompany);

    cappedCandidates.forEach(function(item) {
      const persona = item.persona;
      const fitScore = item.fitScore;

      const emailInfo = prepareEmailIntelligence_(
        persona, company, settings, spreadsheet, suppressionRules,
        searchContext, domainPatternMemory, b2bPlan, b2bDiscovery, runtimeState
      );

      if (emailInfo.rescuedByFallback) patternRescueCount++;
      if (emailInfo.b2bMatched) b2bVerifiedMatchesCount++;

      if (emailInfo.businessEmail && isDuplicatePersonaInCampaign_(persona, company, existingPersonaTracker, emailInfo.businessEmail)) {
        skippedDuplicatePersonas++;
        return;
      }

      if (!isPilotCampaign && Array.isArray(emailInfo.invalidVerifiedEmails) && emailInfo.invalidVerifiedEmails.length > 0) {
        emailInfo.invalidVerifiedEmails.forEach(function(invObj) {
          if (invObj && invObj.email) {
            newlyInvalidEntries.push({ email: invObj.email, scope: 'Global', reason: invObj.reason || (verifierProv + ': invalid') });
            if (suppressionRules.emails.indexOf(invObj.email) < 0) suppressionRules.emails.push(invObj.email);
          }
        });
      }
      if (emailInfo.emailVerificationStatus === 'invalid') autoSuppressedInvalidCount++;

      const personaRecord = makePersonaRecord_(company, persona, fitScore, emailInfo, settings, personasSheet, validationCache, spreadsheet, evidenceSnippets);
      upsertPreservingNonEmpty_(personasSheet, PERSONA_MAPPER_HEADERS_.personas, 'persona', personaRecord, personasCache);

      const queueRecord = makeEmailQueueRecord_(company, persona, companyScore, fitScore, citations, emailInfo, settings, suppressionRules, spreadsheet, evidenceSnippets);
      upsertPreservingNonEmpty_(queueSheet, PERSONA_MAPPER_HEADERS_.queue, 'queue', queueRecord, queueCache);

      registerPersonaInCampaignTracker_(persona, company, existingPersonaTracker, emailInfo);
      recordPersonaGroundingEvidence_(spreadsheet, activeId, company, persona, grounding, settings['Persona Titles'], searchContext);
      mappedPersonaCount++;
      mappedForThisCompany++;
      if (!emailInfo.isBlockedOrInvalid && emailInfo.emailVerificationStatus !== 'invalid' && emailInfo.businessEmail) {
        nonBlockedForThisCompany++;
      }
    });

    if (rawCompanyPayload && Array.isArray(rawCompanyPayload.evidence)) {
      rawCompanyPayload.evidence.forEach(function(evItem) {
        if (evItem && evItem.url) {
          const cleanEvUrl = sanitizeHttpUrl_(evItem.url);
          if (cleanEvUrl) {
            recordCompanyGroundingEvidence_(spreadsheet, activeId, company, Object.assign({}, evItem, { url: cleanEvUrl }), grounding, settings['Campaign Focus'], searchContext);
          }
        }
      });
    }

    if (mappedForThisCompany === 0 && groundingBypassedForCompany) {
      failedRunCount++;
      updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, 0, {
        isFailedRun: true,
        note: 'Search/Grounding Unavailable'
      });
      appendExecutionLogRow_(
        spreadsheet,
        activeId,
        'PERSONA_COMPANY_FAILED',
        companyName,
        'WARN',
        '[' + clientName + '] 0 personas found while Search/Grounding was bypassed — recorded as Failed Run (no 30-day cooldown).'
      );
      runtimeState.warnings.push('⚠️ ' + companyName + ': Search/Grounding unavailable and 0 personas found — marked Failed Run (no 30-day cooldown).');
    } else {
      const mappingStatusNote = mappedForThisCompany === 0
        ? '30d cooldown'
        : (nonBlockedForThisCompany === 0 ? '0 valid email' : '');
      updateCompanyDatabaseMappingStatus_(spreadsheet, activeId, companyId, companyName, mappedForThisCompany, mappingStatusNote);
      if (typeof clearPersonaStage1Cache_ === 'function') {
        clearPersonaStage1Cache_(activeId, company, settings);
      }
      processed++;
    }

    if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
    if (normCompName) mappedTracker.companyNames[normCompName] = true;
  }
  } catch (batchErr) {
    batchInFlightError = true;
    throw batchErr;
  } finally {
    const cachesToFlush = [companiesCache, personasCache, queueCache];
    for (let fc = 0; fc < cachesToFlush.length; fc++) {
      try {
        flushPersonaSheetUpsertCache_(cachesToFlush[fc]);
      } catch (flushErr) {
        if (!batchInFlightError) throw flushErr;
        Logger.log('Deferred flush warning after batch error: ' + flushErr.message);
      }
    }
  }

  if (newlyInvalidEntries.length > 0) suppressInvalidVerifiedEmails_(spreadsheet, newlyInvalidEntries);

  if (typeof checkVerifierBalanceAndAlert_ === 'function' && !runtimeState.verifierExhausted) {
    checkVerifierBalanceAndAlert_(activeId, clientName);
  }
  if (typeof updateDashboardForActiveCampaign === 'function' && (typeof getStudioActiveCampaignId_ !== 'function' || activeId === getStudioActiveCampaignId_())) {
    updateDashboardForActiveCampaign(activeId);
  }

  properties.deleteProperty(cursorKey);
  const completedInBatch = (pausedForTimeBudget || abortedByProviderError) ? attemptedCount : batchCompanies.length;
  const remainingUnmapped = Math.max(0, unmappedCompanies.length - completedInBatch + failedRunCount);
  const allCompaniesFailed = (processed === 0 && failedRunCount > 0 && !pausedForTimeBudget);
  const notes = [];
  if (pausedForTimeBudget) {
    notes.push('paused safely near runtime cap');
    runtimeState.warnings.push('⚠️ Batch paused near Apps Script runtime limit after ' + processed + ' company record(s); click Step 2 again for remaining accounts.');
  }
  if (abortedByProviderError) {
    notes.push('batch stopped on ' + (providerAbortNote || 'AI provider error'));
  }
  if (failedRunCount > 0) notes.push(failedRunCount + ' failed run(s) eligible for immediate retry');
  if (reviewGateState.pendingReviewCount > 0) notes.push(reviewGateState.pendingReviewCount + ' awaiting human approval');
  if (cooldownState.skippedCooldownCount > 0) notes.push(cooldownState.skippedCooldownCount + ' skipped (30d 0-persona cooldown)');
  if (cooldownState.skippedStoppedCount > 0) notes.push(cooldownState.skippedStoppedCount + ' skipped (stopped after retry)');
  if (searchCompaniesEnriched > 0 && searchLinkedInCandidatesFound > 0) notes.push(searchProv.split(' ')[0] + ' found ' + searchLinkedInCandidatesFound + ' LinkedIn candidate(s)');
  if (stage1CacheHitsCount > 0) notes.push(stage1CacheHitsCount + ' Stage-1 cache hit(s) ($0 search/B2B)');
  if (b2bDiscoveredCount > 0) notes.push(b2bDiscoveredCount + ' B2B DB candidate(s) discovered');
  if (b2bVerifiedMatchesCount > 0) notes.push(b2bVerifiedMatchesCount + ' matched via B2B DB');
  if (patternRescueCount > 0) notes.push(patternRescueCount + ' email(s) rescued via alternate pattern');
  if (skippedDuplicatePersonas > 0) notes.push(skippedDuplicatePersonas + ' duplicate skipped');
  if (skippedBelowScoreThresholdCount > 0) notes.push(skippedBelowScoreThresholdCount + ' below score threshold skipped');
  if (cappedAboveLimitCount > 0) notes.push(cappedAboveLimitCount + ' above per-company cap (' + maxPersonasPerCompany + ') skipped');
  if (rejectedPlaceholderCount > 0) notes.push(rejectedPlaceholderCount + ' generic placeholder(s) rejected');
  if (strippedLinkedInCount > 0) notes.push(strippedLinkedInCount + ' unverified LinkedIn link(s) cleared');
  if (autoSuppressedInvalidCount > 0) notes.push(autoSuppressedInvalidCount + ' invalid email(s) auto-rejected');

  const noteSuffix = notes.length > 0 ? (' (' + notes.join(', ') + ')') : '';
  const hasWarnings = runtimeState.warnings.length > 0;
  const warningSuffix = hasWarnings ? ('\n\n' + runtimeState.warnings.join('\n')) : '';

  appendExecutionLogRow_(
    spreadsheet,
    activeId,
    allCompaniesFailed ? 'PERSONA_MAPPING_FAILED' : 'PERSONA_MAPPING_COMPLETE',
    providerLabel,
    allCompaniesFailed ? 'ERROR' : (failedRunCount > 0 ? 'WARN' : 'SUCCESS'),
    '[' + clientName + '] Processed ' + processed + ' company(s), failed ' + failedRunCount + ', mapped ' + mappedPersonaCount + ' persona(s)' + noteSuffix + '. Remaining retryable/unmapped: ' + remainingUnmapped + '.'
  );

  let baseMessage;
  if (allCompaniesFailed) {
    baseMessage = abortedByProviderError
      ? ('Persona Mapper stopped on "' + clientName + '" due to ' + (providerAbortNote || 'AI provider error') +
        '. Affected and remaining company record(s) remain retryable once resolved.' + noteSuffix)
      : ('Persona Mapper failed on ' + failedRunCount + ' company record(s) for "' + clientName +
        '" (provider error or invalid AI response). No 30-day cooldown was applied — retry Step 2 anytime.' + noteSuffix);
  } else if (remainingUnmapped === 0) {
    baseMessage = 'Persona Mapper processed ' + processed + ' company record(s) (' + mappedPersonaCount + ' persona(s) mapped) for "' + clientName + '" using ' + providerLabel + '!' + noteSuffix + ' Leads staged in Review Queue & citations logged in Research Evidence.';
  } else {
    baseMessage = 'Processed ' + processed + ' company record(s) (' + mappedPersonaCount + ' persona(s) mapped) for "' + clientName + '" with ' + providerLabel + '.' + noteSuffix + ' ' + remainingUnmapped + ' unmapped/failed company record(s) remaining—click Step 2 again to run next batch.';
  }

  return {
    success: !allCompaniesFailed,
    count: processed,
    failedRunCount: failedRunCount,
    mappedCount: mappedPersonaCount,
    hasWarnings: hasWarnings,
    warnings: runtimeState.warnings,
    message: baseMessage + warningSuffix
  };
}

// ============================================================================
// 2. CONVERSION, NORMALIZATION & SCORING UTILITIES
// ============================================================================

function toBoolean_(value) {
  if (value === true) return true;
  return ['true', 'yes', '1', 'enabled'].indexOf(String(value || '').trim().toLowerCase()) >= 0;
}

function clampScore_(value) {
  const num = Number(value);
  return isFinite(num) ? Math.max(0, Math.min(100, Math.round(num))) : 0;
}

function titleCaseSignal_(value) {
  const norm = String(value || '').trim().toLowerCase();
  return norm ? norm.charAt(0).toUpperCase() + norm.slice(1) : '';
}

function confidenceRank_(value) {
  const norm = titleCaseSignal_(value);
  return norm === 'High' ? 2 : norm === 'Medium' ? 1 : 0;
}

function configuredNumber_(settings, key, fallback) {
  const val = settings[key];
  if (val === '' || val === null || val === undefined) return fallback;
  if (typeof val === 'number') {
    if (!isFinite(val)) return fallback;
    return (val > 0 && val <= 1) ? Math.round(val * 100) : val;
  }
  const str = String(val).trim();
  if (!str) return fallback;
  const hadPercent = str.endsWith('%');
  const num = Number(str.replace(/%$/, '').trim());
  if (!isFinite(num)) return fallback;
  return (!hadPercent && num > 0 && num <= 1) ? Math.round(num * 100) : num;
}

function resolveMinPersonaConfidenceRank_(val) {
  const str = String(val || '').trim(), num = Number(val);
  if (isFinite(num) && str !== '') return num >= 90 ? 2 : 1;
  return confidenceRank_(str || 'Medium');
}

function resolveNumericPersonaThreshold_(val, fallback) {
  const num = Number(val);
  return (isFinite(num) && val !== '' && val !== null) ? num : fallback;
}

function normalizeEmailVerificationStatus_(rawStatus) {
  const s = String(rawStatus || '').toLowerCase().trim();
  if (s === 'valid' || s === 'ok' || s === 'deliverable' || s === 'success' || s === 'verified') return 'valid';
  if (s === 'catch-all' || s === 'catchall' || s === 'catch_all' || s === 'accept_all' || s === 'acceptall') return 'catch-all';
  if (s === 'invalid' || s === 'undeliverable' || s === 'bounced' || s === 'bouncable' || s === 'bounce' || s === 'disposable' || s === 'spamtrap' || s === 'abuse' || s === 'do_not_mail') return 'invalid';
  if (s === 'risky' || s === 'unknown') return 'risky';
  return 'unverified';
}

function resolvePersonaAiModel_(provider, modelSetting) {
  const p = String(provider || 'GEMINI').toUpperCase();
  const configured = String(modelSetting || '').trim();
  if (configured) return configured;
  if (p.indexOf('OPENAI') >= 0) return 'gpt-4o';
  return (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultGeminiModel) ? String(APP_CONFIG.defaultGeminiModel).trim() : 'gemini-3.8-flash';
}

function formatPersonaIsoTimestamp_(dateVal, ss) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const spreadsheet = ss || getPersonaSpreadsheet_();
  const tz = (spreadsheet && spreadsheet.getSpreadsheetTimeZone) ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
}

function formatPersonaIsoDate_(dateVal, ss) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const spreadsheet = ss || getPersonaSpreadsheet_();
  const tz = (spreadsheet && spreadsheet.getSpreadsheetTimeZone) ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

function isPersonaLocalAgencyClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  if (typeof isLocalAgencyClient_ === 'function') return isLocalAgencyClient_(clean);
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT');
}

function stripDiacriticsAndPunct_(str) {
  let clean = String(str || '').trim().toLowerCase();
  try { clean = clean.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); } catch (e) {}
  return clean;
}

function extractPersonaDomainFromUrl_(url) {
  if (!url) return '';
  return String(url).trim().toLowerCase().replace(/^https?:\/\//i, '').replace(/^www\./i, '').split('/')[0].split('?')[0].split('#')[0];
}

function extractPersonaDomainBrandStem_(domain) {
  const clean = extractPersonaDomainFromUrl_(domain);
  if (!clean) return '';
  const parts = clean.split('.').filter(Boolean);
  if (parts.length === 1) return parts[0];
  const secondLevel = { 'co': true, 'com': true, 'org': true, 'net': true, 'gov': true, 'edu': true };
  if (parts.length >= 3 && secondLevel[parts[parts.length - 2]] && parts[parts.length - 1].length === 2) {
    return parts[parts.length - 3];
  }
  return parts[parts.length - 2];
}

function isPersonaEmailDomainMatchingCompany_(emailDomain, companyDomain, companyName) {
  const eDom = extractPersonaDomainFromUrl_(emailDomain);
  const cDom = extractPersonaDomainFromUrl_(companyDomain);
  if (!eDom) return false;
  if (!cDom) return true;
  if (eDom === cDom || eDom.endsWith('.' + cDom) || cDom.endsWith('.' + eDom)) return true;

  const eStem = extractPersonaDomainBrandStem_(eDom);
  const cStem = extractPersonaDomainBrandStem_(cDom);
  if (eStem && cStem) {
    if (eStem.length >= 5 && eStem === cStem) return true;
    const shorter = eStem.length <= cStem.length ? eStem : cStem;
    const longer = eStem.length > cStem.length ? eStem : cStem;
    if (shorter.length >= 6 && longer.indexOf(shorter) === 0) return true;
  }
  const normComp = normalizePersonaCompanyName_(companyName || '').replace(/\s+/g, '');
  if (normComp && normComp.length >= 6 && eStem && (eStem === normComp || eStem.indexOf(normComp) === 0)) return true;
  return false;
}

function isPersonalEmailDomain_(domain) {
  return ['gmail.com', 'googlemail.com', 'outlook.com', 'hotmail.com', 'live.com', 'yahoo.com', 'icloud.com', 'me.com', 'aol.com', 'proton.me', 'protonmail.com'].indexOf(String(domain).toLowerCase()) >= 0;
}

function normalizePersonaCompanyName_(name) {
  return String(name || '').toLowerCase()
    .replace(/\b(incorporated|inc|corporation|corp|limited|ltd|llc|llp|lp|plc|gmbh|ag|sa)\b\.?/gi, '')
    .replace(/[^a-z0-9]/g, '')
    .trim();
}

function normalizePersonaName_(name) {
  return stripDiacriticsAndPunct_(name)
    .replace(/\b(dr|mr|mrs|ms|mx|prof|jr|sr|ii|iii|iv|phd|mba|cpa|pe|peng)\b\.?/gi, '')
    .replace(/[^a-z0-9]/g, '')
    .trim();
}

function normalizeLinkedInUrl_(url) {
  const s = String(url || '').trim();
  if (!s) return '';
  const m = s.match(/linkedin\.com\/in\/([a-zA-Z0-9\-_%]+)/i);
  return m && m[1] ? ('https://www.linkedin.com/in/' + m[1].toLowerCase().replace(/\/+$/, '')) : '';
}

function sanitizeHttpUrl_(rawUrl) {
  const clean = String(rawUrl || '').trim().split('#')[0].replace(/\/+$/, '');
  if (!clean || !/^https?:\/\//i.test(clean) || /\s|\.\.\.|[<>{}\[\]]/.test(clean)) return '';
  const low = clean.toLowerCase();
  if (low.indexOf('example.com') >= 0 || low.indexOf('placeholder') >= 0) return '';
  if (/^https?:\/\/(?:www\.)?(?:linkedin\.com|twitter\.com|x\.com|facebook\.com|instagram\.com)\/?$/i.test(clean)) return '';
  if (/linkedin\.com\/(?:search|pub\/dir|jobs)\b/i.test(clean) || /(?:google\.|bing\.com|duckduckgo\.com)\/search\b/i.test(clean)) return '';
  return clean;
}

function isValidRealPersonName_(rawName, title, companyName) {
  const clean = String(rawName || '').replace(/\s+/g, ' ').trim();
  if (!clean || clean.length < 4 || /[@\/\\<>\[\]{}|0-9]|\.\.\./.test(clean)) return false;
  const lower = clean.toLowerCase();
  const blocked = { 'unknown': true, 'tbd': true, 'n/a': true, 'na': true, 'none': true, 'null': true, 'anonymous': true, 'placeholder': true, 'full name': true, 'first last': true, 'firstname lastname': true, 'john doe': true, 'jane doe': true, 'decision maker': true, 'executive name': true, 'team member': true, 'contact person': true, 'sample lead': true };
  if (blocked[lower]) return false;

  const normTitle = normalizePersonaName_(title || '');
  if (normTitle && normalizePersonaName_(clean) === normTitle) return false;
  if (/(vice president|supply chain|decision maker|head of|general counsel|sustainability lead|esg lead|procurement lead|operations lead|team lead|project lead|technical evaluator|economic buyer)/i.test(lower)) return false;

  const honorifics = { 'dr': true, 'mr': true, 'mrs': true, 'ms': true, 'mx': true, 'prof': true, 'jr': true, 'sr': true, 'ii': true, 'iii': true, 'iv': true, 'phd': true, 'mba': true, 'cpa': true, 'pe': true, 'peng': true };
  const nameTokens = lower.replace(/['’]/g, '').replace(/[.,"()]+/g, ' ').split(/[\s\-]+/).filter(function(t) { return t && !honorifics[t]; });
  if (nameTokens.length < 2 || nameTokens.join('').replace(/[^a-z\u00C0-\u024F]/gi, '').length < 4) return false;

  const firstLetters = nameTokens[0].replace(/[^a-z\u00C0-\u024F]/gi, '');
  const lastLetters = nameTokens[nameTokens.length - 1].replace(/[^a-z\u00C0-\u024F]/gi, '');
  if (firstLetters.length < 2 || lastLetters.length < 2) return false;

  const badTokens = { 'vp': true, 'svp': true, 'evp': true, 'avp': true, 'procurement': true, 'purchasing': true, 'sustainability': true, 'esg': true, 'compliance': true, 'director': true, 'leader': true, 'manager': true, 'officer': true, 'executive': true, 'coordinator': true, 'specialist': true, 'analyst': true, 'consultant': true, 'representative': true, 'buyer': true, 'evaluator': true, 'team': true, 'department': true, 'unknown': true, 'placeholder': true, 'anonymous': true, 'tbd': true, 'unnamed': true, 'unverified': true, 'cfo': true, 'ceo': true, 'coo': true, 'cto': true, 'cso': true, 'cio': true, 'cpo': true, 'chro': true, 'cmo': true, 'cro': true, 'chief': true, 'senior': true, 'principal': true };
  if (nameTokens.some(function(t) { return Boolean(badTokens[t]); })) return false;

  const lastTok = nameTokens[nameTokens.length - 1];
  if (lastTok === 'lead' || lastTok === 'head' || lastTok === 'rep' || lastTok === 'admin' || lastTok === 'staff') return false;

  const compStem = normalizePersonaCompanyName_(companyName || '');
  const compactLower = lower.replace(/[^a-z0-9]/g, '');
  if (compStem && compStem.length >= 4 && compactLower.indexOf(compStem) >= 0) return false;
  return /^[a-zA-ZÀ-ÿ'. -]+$/.test(clean);
}

function scoreCompanyOpportunity_(result, settings) {
  const rc = result || {};
  const oppTextLow = String(rc.companyOpportunity || '').trim().toLowerCase();
  const isDirectCompetitor = (
    rc.isDirectCompetitor === true ||
    String(rc.isDirectCompetitor || '').trim().toLowerCase() === 'true' ||
    oppTextLow.indexOf('direct competitor') >= 0 ||
    oppTextLow.indexOf('disqualified - competitor') >= 0
  );

  const rawBnScore = rc.businessNeedFitScore !== undefined ? rc.businessNeedFitScore : rc.businessNeedScore;
  const rawIcpScore = rc.icpFitScore !== undefined ? rc.icpFitScore : rc.icpScore;

  let scoreInfo;
  if (typeof computeSharedCompanyOpportunityScore_ === 'function') {
    scoreInfo = computeSharedCompanyOpportunityScore_(rawBnScore, rawIcpScore, settings || {}, {
      isDirectCompetitor: isDirectCompetitor
    });
  } else {
    const bnW = configuredNumber_(settings || {}, 'Weight Business Need Fit', 60);
    const icpW = configuredNumber_(settings || {}, 'Weight ICP Fit', 40);
    const validW = (bnW >= 0 && bnW <= 100 && icpW >= 0 && icpW <= 100 && Math.abs((bnW + icpW) - 100) <= 0.001);
    const useBnW = validW ? bnW : 60;
    const useIcpW = validW ? icpW : 40;

    if (isDirectCompetitor) {
      scoreInfo = { valid: true, isDirectCompetitor: true, score: 0, label: 'Disqualified - Direct Competitor', breakdown: 'Disqualified: Direct Competitor (0/100)' };
    } else if (rawBnScore !== undefined && rawBnScore !== null && rawBnScore !== '' && isFinite(Number(rawBnScore)) &&
               rawIcpScore !== undefined && rawIcpScore !== null && rawIcpScore !== '' && isFinite(Number(rawIcpScore))) {
      const bnS = clampScore_(rawBnScore);
      const icpS = clampScore_(rawIcpScore);
      const sc = Math.round(((bnS * useBnW) + (icpS * useIcpW)) / 100);
      scoreInfo = {
        valid: true,
        isDirectCompetitor: false,
        score: sc,
        label: sc >= 75 ? 'High' : (sc >= 50 ? 'Medium' : 'Low'),
        breakdown: 'Business Need Fit: ' + bnS + '/100 (' + useBnW + '%) + ICP Fit: ' + icpS + '/100 (' + useIcpW + '%) = ' + sc + '/100'
      };
    } else {
      scoreInfo = { valid: false, isDirectCompetitor: false, score: 0, label: 'Not found', breakdown: '' };
    }
  }

  const baseRat = String(rc.scoreRationale || rc.rationale || '').trim();
  if (scoreInfo.isDirectCompetitor) {
    return {
      score: 0,
      label: 'Disqualified - Direct Competitor',
      rationale: 'Disqualified: Direct Competitor.' + (baseRat ? (' (' + baseRat + ')') : '')
    };
  }
  if (!scoreInfo.valid) {
    return {
      score: 0,
      label: 'Not found',
      rationale: baseRat || 'Missing Business Need Fit / ICP Fit score.'
    };
  }

  const prefix = scoreInfo.breakdown ? ('[' + scoreInfo.breakdown + '] ') : '';
  return {
    score: scoreInfo.score,
    label: scoreInfo.label,
    rationale: prefix + (baseRat || 'Qualified B2B opportunity.')
  };
}

function scorePersonaFit_(dims) {
  const d = dims || {};
  const hasRecentActivity = (
    d.recentActivity !== undefined &&
    d.recentActivity !== null &&
    d.recentActivity !== '' &&
    isFinite(Number(d.recentActivity)) &&
    Number(d.recentActivity) > 0
  );
  const normalizedDims = Object.assign({}, d, {
    recentActivity: hasRecentActivity ? d.recentActivity : 50
  });
  return Math.round([
    ['functionalRelevance', 30],
    ['opportunityConnection', 30],
    ['decisionAuthority', 20],
    ['evidenceQuality', 15],
    ['recentActivity', 5]
  ].reduce(function(sum, item) {
    return sum + clampScore_(normalizedDims[item[0]]) * item[1];
  }, 0) / 100);
}

/**
 * Normalizes non-dropdown company intelligence facts:
 * - Returns 'N/A' when the dimension is disabled.
 * - Returns 'Not found' when evidence is absent or placeholder text.
 */
function normalizePersonaFactValue_(rawVal, isEnabled) {
  if (isEnabled === false) return 'N/A';
  const str = String(rawVal === null || rawVal === undefined ? '' : rawVal).replace(/\s+/g, ' ').trim();
  if (!str) return 'Not found';

  const stripped = str.toLowerCase().replace(/[.\s;:—–-]+$/g, '').trim();
  const emptySentinels = {
    '': true,
    'n/a': true,
    'na': true,
    'none': true,
    'null': true,
    'undefined': true,
    'unknown': true,
    'tbd': true,
    'tba': true,
    'not available': true,
    'not found': true,
    'not specified': true,
    'not disclosed': true,
    'not reported': true,
    'unavailable': true,
    'no data': true,
    'no evidence': true,
    'no evidence found': true,
    'none found': true,
    'no public evidence': true,
    'no public information': true,
    'no publicly available information': true,
    'no publicly available data': true
  };
  if (emptySentinels[stripped]) return 'Not found';
  if (/^not\s+found(?:\b|[\s.:;-])/i.test(str)) return 'Not found';
  if (/^n\/a(?:\s*\([^)]*\))?$/i.test(str)) return 'Not found';
  return str;
}

// Retired ESG maturity & eValuater solution fit helpers removed.

// ============================================================================
// 3. SHEET DATA ACCESS HELPERS & EXECUTION LOGGING
// ============================================================================

function getPersonaMapperSheetRecords_(sheet) {
  if (!sheet || sheet.getLastRow() < 2 || sheet.getLastColumn() < 1) return [];
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const headers = values[0].map(function(v) { return String(v || '').trim(); });
  return values.slice(1).filter(function(row) {
    return row.some(function(v) { return v !== '' && v !== null && v !== undefined; });
  }).map(function(row) {
    const record = {};
    headers.forEach(function(h, idx) {
      if (h) record[h] = row[idx];
    });
    return record;
  });
}

function isPlaceholderResearchFact_(val) {
  if (val === '' || val === null || val === undefined) return true;
  const lower = String(val).trim().toLowerCase();
  return lower === '' || lower === 'not found' || lower === 'unknown' || lower === 'n/a' || lower === 'na' || lower === 'none' || lower === 'tbd';
}

function setEarliestCacheIndex_(map, key, idx) {
  if (!key) return;
  if (map[key] === undefined || idx < map[key]) map[key] = idx;
}

function indexRowInPersonaUpsertCache_(cache, row, virtualIdx) {
  if (!cache || !row) return;
  const ci = cache.colIdx;
  const campKey = ci.campaignId >= 0 ? String(row[ci.campaignId] || '').trim().toLowerCase() : '';
  const compId = ci.companyId >= 0 ? String(row[ci.companyId] || '').trim().toLowerCase() : '';
  const compName = ci.companyName >= 0 ? normalizePersonaCompanyName_(row[ci.companyName] || '') : '';

  if (cache.keyType === 'company') {
    if (compId) setEarliestCacheIndex_(cache.indexes.byCompanyId, campKey + '||' + compId, virtualIdx);
    if (compName) setEarliestCacheIndex_(cache.indexes.byCompanyName, campKey + '||' + compName, virtualIdx);
    return;
  }

  const li = ci.linkedinUrl >= 0 ? normalizeLinkedInUrl_(row[ci.linkedinUrl] || '') : '';
  const email = ci.businessEmail >= 0 ? String(row[ci.businessEmail] || '').trim().toLowerCase() : '';
  if (li) setEarliestCacheIndex_(cache.indexes.byLinkedIn, campKey + '||' + li, virtualIdx);
  if (email) setEarliestCacheIndex_(cache.indexes.byEmail, campKey + '||' + email, virtualIdx);

  if (cache.keyType === 'queue' && ci.personaId >= 0) {
    const rawPid = String(row[ci.personaId] || '').trim();
    if (rawPid) {
      const pidKey = normalizeLinkedInUrl_(rawPid) || rawPid.toLowerCase();
      setEarliestCacheIndex_(cache.indexes.byPersonaId, campKey + '||' + pidKey, virtualIdx);
    }
  }

  const personName = ci.name >= 0 ? normalizePersonaName_(row[ci.name] || '') : '';
  if (personName) {
    if (compId) setEarliestCacheIndex_(cache.indexes.byNameAndCompId, campKey + '||' + personName + '||' + compId, virtualIdx);
    if (compName) setEarliestCacheIndex_(cache.indexes.byNameAndCompName, campKey + '||' + personName + '||' + compName, virtualIdx);
  }
}

function findMatchInPersonaUpsertCache_(cache, record) {
  if (!cache || !record) return -1;
  const campKey = String(record['Campaign ID'] || '').trim().toLowerCase();
  const compId = String(record['Company ID'] || '').trim().toLowerCase();
  const compName = normalizePersonaCompanyName_(record['Company Name'] || '');
  let bestIdx = -1;

  function checkMap(map, key) {
    if (!key || map[key] === undefined) return;
    const hit = map[key];
    if (bestIdx < 0 || hit < bestIdx) bestIdx = hit;
  }

  if (cache.keyType === 'company') {
    if (compId) checkMap(cache.indexes.byCompanyId, campKey + '||' + compId);
    if (compName) checkMap(cache.indexes.byCompanyName, campKey + '||' + compName);
    return bestIdx;
  }

  const li = normalizeLinkedInUrl_(record['LinkedIn URL'] || '');
  const email = String(record['Business Email'] || '').trim().toLowerCase();
  if (li) checkMap(cache.indexes.byLinkedIn, campKey + '||' + li);
  if (email) checkMap(cache.indexes.byEmail, campKey + '||' + email);

  if (cache.keyType === 'queue') {
    const rawPid = String(record['Persona ID'] || '').trim();
    if (rawPid) {
      const pidKey = normalizeLinkedInUrl_(rawPid) || rawPid.toLowerCase();
      checkMap(cache.indexes.byPersonaId, campKey + '||' + pidKey);
    }
  }

  const personName = normalizePersonaName_(record['Name'] || '');
  if (personName) {
    if (compId) checkMap(cache.indexes.byNameAndCompId, campKey + '||' + personName + '||' + compId);
    if (compName) checkMap(cache.indexes.byNameAndCompName, campKey + '||' + personName + '||' + compName);
  }
  return bestIdx;
}

function createPersonaSheetUpsertCache_(sheet, headers, keyType) {
  if (!sheet || !Array.isArray(headers) || !headers.length) return null;
  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];

  const cache = {
    sheet: sheet,
    headers: headers,
    keyType: keyType,
    rows: rows,
    initialRowCount: rows.length,
    pendingAppends: [],
    dirtyRowIndices: {},
    colIdx: {
      campaignId: headers.indexOf('Campaign ID'),
      companyId: headers.indexOf('Company ID'),
      companyName: headers.indexOf('Company Name'),
      linkedinUrl: headers.indexOf('LinkedIn URL'),
      businessEmail: headers.indexOf('Business Email'),
      personaId: headers.indexOf('Persona ID'),
      name: headers.indexOf('Name')
    },
    indexes: {
      byCompanyId: {},
      byCompanyName: {},
      byLinkedIn: {},
      byEmail: {},
      byPersonaId: {},
      byNameAndCompId: {},
      byNameAndCompName: {}
    }
  };

  for (let i = 0; i < rows.length; i++) {
    indexRowInPersonaUpsertCache_(cache, rows[i], i);
  }
  return cache;
}

function flushPersonaSheetUpsertCache_(cache) {
  if (!cache || !cache.sheet) return;
  const sheet = cache.sheet;
  const numCols = cache.headers.length;

  const dirtyIndices = Object.keys(cache.dirtyRowIndices)
    .map(Number)
    .filter(function(idx) { return idx >= 0 && idx < cache.rows.length; })
    .sort(function(a, b) { return a - b; });

  if (dirtyIndices.length > 0) {
    let blockStart = dirtyIndices[0];
    let blockRows = [cache.rows[blockStart]];
    for (let i = 1; i < dirtyIndices.length; i++) {
      const idx = dirtyIndices[i];
      if (idx === dirtyIndices[i - 1] + 1) {
        blockRows.push(cache.rows[idx]);
      } else {
        sheet.getRange(blockStart + 2, 1, blockRows.length, numCols).setValues(blockRows);
        blockStart = idx;
        blockRows = [cache.rows[idx]];
      }
    }
    sheet.getRange(blockStart + 2, 1, blockRows.length, numCols).setValues(blockRows);
    cache.dirtyRowIndices = {};
  }

  if (cache.pendingAppends.length > 0) {
    const startRow = Math.max(2, sheet.getLastRow() + 1);
    const neededMaxRows = startRow + cache.pendingAppends.length - 1;
    if (sheet.getMaxRows() < neededMaxRows) {
      sheet.insertRowsAfter(sheet.getMaxRows(), neededMaxRows - sheet.getMaxRows());
    }
    sheet.getRange(startRow, 1, cache.pendingAppends.length, numCols).setValues(cache.pendingAppends);
    for (let p = 0; p < cache.pendingAppends.length; p++) {
      cache.rows.push(cache.pendingAppends[p]);
    }
    cache.initialRowCount = cache.rows.length;
    cache.pendingAppends = [];
  }
}

function mergeUpsertRowValues_(existing, record, headers, keyType, researchFactCols) {
  const updated = existing.slice();
  let changed = false;
  headers.forEach(function(h, idx) {
    const cur = existing[idx];
    const inc = record[h];
    if (inc === undefined || inc === '' || inc === null) return;

    if (cur === '' || cur === null || cur === undefined) {
      updated[idx] = inc;
      if (updated[idx] !== cur) changed = true;
      return;
    }

    if (keyType === 'company' && researchFactCols[h]) {
      const curLow = String(cur).trim().toLowerCase();
      const incLow = String(inc).trim().toLowerCase();
      if (isPlaceholderResearchFact_(cur) && !isPlaceholderResearchFact_(inc)) {
        updated[idx] = inc;
        if (updated[idx] !== cur) changed = true;
      } else if ((curLow === 'not found' || curLow === 'unknown') && incLow === 'n/a') {
        updated[idx] = inc;
        if (updated[idx] !== cur) changed = true;
      }
    }
  });
  return { row: updated, changed: changed };
}

function upsertPreservingNonEmpty_(sheet, headers, keyType, record, optCache) {
  if (!sheet || !record) return;

  const researchFactCols = {
    'Country': true,
    'Industry': true,
    'Company Size': true,
    'Business Triggers': true,
    'Company Opportunity': true
  };

  if (optCache && Array.isArray(optCache.rows)) {
    const matchIdx = findMatchInPersonaUpsertCache_(optCache, record);
    if (matchIdx < 0) {
      const newRow = headers.map(function(h) {
        return record[h] === undefined ? '' : record[h];
      });
      const virtualIdx = optCache.initialRowCount + optCache.pendingAppends.length;
      optCache.pendingAppends.push(newRow);
      indexRowInPersonaUpsertCache_(optCache, newRow, virtualIdx);
      return;
    }

    const isPending = matchIdx >= optCache.initialRowCount;
    const existingRow = isPending
      ? optCache.pendingAppends[matchIdx - optCache.initialRowCount]
      : optCache.rows[matchIdx];
    const merged = mergeUpsertRowValues_(existingRow, record, headers, keyType, researchFactCols);
    if (merged.changed) {
      if (isPending) {
        optCache.pendingAppends[matchIdx - optCache.initialRowCount] = merged.row;
      } else {
        optCache.rows[matchIdx] = merged.row;
        optCache.dirtyRowIndices[matchIdx] = true;
      }
      indexRowInPersonaUpsertCache_(optCache, merged.row, matchIdx);
    }
    return;
  }

  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];

  function cellVal(row, header) {
    const i = headers.indexOf(header);
    return i >= 0 ? row[i] : '';
  }
  function same(row, header, val) {
    return String(cellVal(row, header) || '').trim().toLowerCase() === String(val || '').trim().toLowerCase();
  }
  function sameNormCompany(row) {
    const recId = String(record['Company ID'] || '').trim().toLowerCase();
    const rowId = String(cellVal(row, 'Company ID') || '').trim().toLowerCase();
    if (recId && rowId && recId === rowId) return true;
    const recN = normalizePersonaCompanyName_(record['Company Name'] || '');
    const rowN = normalizePersonaCompanyName_(cellVal(row, 'Company Name') || '');
    return Boolean(recN && rowN && recN === rowN);
  }
  function matches(row) {
    if (!same(row, 'Campaign ID', record['Campaign ID'])) return false;
    if (keyType === 'company') return sameNormCompany(row);
    const recLi = normalizeLinkedInUrl_(record['LinkedIn URL'] || '');
    const rowLi = normalizeLinkedInUrl_(cellVal(row, 'LinkedIn URL') || '');
    if (recLi && rowLi && recLi === rowLi) return true;
    const recEm = String(record['Business Email'] || '').trim().toLowerCase();
    const rowEm = String(cellVal(row, 'Business Email') || '').trim().toLowerCase();
    if (recEm && rowEm && recEm === rowEm) return true;
    if (keyType === 'queue') {
      const recPid = String(record['Persona ID'] || '').trim();
      const rowPid = String(cellVal(row, 'Persona ID') || '').trim();
      if (recPid && rowPid && (normalizeLinkedInUrl_(recPid) || recPid.toLowerCase()) === (normalizeLinkedInUrl_(rowPid) || rowPid.toLowerCase())) return true;
    }
    const recN = normalizePersonaName_(record['Name'] || '');
    const rowN = normalizePersonaName_(cellVal(row, 'Name') || '');
    return Boolean(recN && rowN && recN === rowN && sameNormCompany(row));
  }

  let targetRow = 0;
  for (let i = 0; i < rows.length; i++) {
    if (matches(rows[i])) {
      targetRow = i + 2;
      break;
    }
  }
  if (!targetRow) {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([headers.map(function(h) {
      return record[h] === undefined ? '' : record[h];
    })]);
    return;
  }
  const existing = sheet.getRange(targetRow, 1, 1, headers.length).getValues()[0];
  const mergedFallback = mergeUpsertRowValues_(existing, record, headers, keyType, researchFactCols);
  sheet.getRange(targetRow, 1, 1, headers.length).setValues([mergedFallback.row]);
}

function ensurePersonaMapperSheets_(spreadsheet) {
  if (typeof setupCompanyIntelligenceTabDropdowns === 'function') {
    setupCompanyIntelligenceTabDropdowns(spreadsheet);
    if (typeof setupPersonaLeadsTabDropdowns === 'function') setupPersonaLeadsTabDropdowns(spreadsheet);
    if (typeof setupPersonaMapperSettingsTabDropdowns_ === 'function') setupPersonaMapperSettingsTabDropdowns_(spreadsheet);
    if (typeof setupReviewQueueTabDropdowns === 'function') setupReviewQueueTabDropdowns(spreadsheet);
    if (typeof setupCompanyDatabaseTab_ === 'function') setupCompanyDatabaseTab_(spreadsheet);
    if (typeof setupExecutionLogsTab_ === 'function') setupExecutionLogsTab_(spreadsheet);
    return;
  }

  const legacy = spreadsheet.getSheetByName('Email Review Queue');
  let queue = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.queue);
  if (!queue && legacy) { legacy.setName(PERSONA_MAPPER_SHEETS_.queue); queue = legacy; }

  [
    [PERSONA_MAPPER_SHEETS_.companies, PERSONA_MAPPER_HEADERS_.companies],
    [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_HEADERS_.personas],
    [PERSONA_MAPPER_SHEETS_.settings, PERSONA_MAPPER_HEADERS_.settings],
    [PERSONA_MAPPER_SHEETS_.queue, PERSONA_MAPPER_HEADERS_.queue]
  ].forEach(function(d) {
    let sh = spreadsheet.getSheetByName(d[0]);
    if (!sh) sh = spreadsheet.insertSheet(d[0]);
    if (sh.getLastRow() === 0 || sh.getLastColumn() === 0) {
      if (sh.getMaxColumns() < d[1].length) sh.insertColumnsAfter(sh.getMaxColumns(), d[1].length - sh.getMaxColumns());
      sh.getRange(1, 1, 1, d[1].length).setValues([d[1]])
        .setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe')
        .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
      sh.setFrozenRows(1);
      return;
    }
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function(v) { return String(v || '').trim(); });
    const missing = d[1].filter(function(h) { return headers.indexOf(h) < 0; });
    if (missing.length) {
      const col = sh.getLastColumn();
      if (sh.getMaxColumns() < col + missing.length) sh.insertColumnsAfter(sh.getMaxColumns(), col + missing.length - sh.getMaxColumns());
      sh.getRange(1, col + 1, 1, missing.length).setValues([missing]);
    }
  });
}

function appendExecutionLogRow_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  try {
    let logSheet = ss.getSheetByName(PERSONA_MAPPER_SHEETS_.logs);
    if (!logSheet) {
      if (typeof setupExecutionLogsTab_ === 'function') {
        setupExecutionLogsTab_(ss);
        logSheet = ss.getSheetByName(PERSONA_MAPPER_SHEETS_.logs);
      } else {
        logSheet = ss.insertSheet(PERSONA_MAPPER_SHEETS_.logs);
        logSheet.getRange(1, 1, 1, PERSONA_MAPPER_HEADERS_.logs.length).setValues([PERSONA_MAPPER_HEADERS_.logs])
          .setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe')
          .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
        logSheet.setFrozenRows(1);
      }
    }
    if (!logSheet) return;
    const activeCamp = String(campaignId || 'CMP-DEFAULT').trim();
    const rowIdx = logSheet.getLastRow() + 1;
    logSheet.getRange(rowIdx, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    logSheet.getRange(rowIdx, 1, 1, 6).setValues([[
      new Date(), activeCamp, String(action || 'SERVICE_BYPASSED'),
      String(target || ''), String(status || 'WARN'), String(details || '').slice(0, 500)
    ]]);
  } catch (e) {
    Logger.log('Execution Logs write notice: ' + e.message);
  }
}

function handleServiceBypassWarning_(runtimeState, serviceLabel, clientName, campaignId, reasonDetail, isExhaustedCredits, customAction) {
  if (!runtimeState) return;
  if (!runtimeState.warnedServices) runtimeState.warnedServices = {};
  const isAuthFailed = (customAction === 'AUTH_FAILED');
  const actionType = (customAction && !isAuthFailed)
    ? customAction
    : (isExhaustedCredits ? 'OUT_OF_CREDITS_BYPASS' : 'SERVICE_BYPASSED');
  const dedupKey = String(serviceLabel || '').toLowerCase() + '||' + actionType + (isAuthFailed ? '||AUTH' : '');
  if (runtimeState.warnedServices[dedupKey]) return;
  runtimeState.warnedServices[dedupKey] = true;

  let warningText = '';
  if (isExhaustedCredits && typeof notifyServiceCreditsExhausted_ === 'function') {
    const res = notifyServiceCreditsExhausted_(serviceLabel, clientName, campaignId, reasonDetail);
    warningText = (res && res.warning) ? res.warning : ('⚠️ ' + serviceLabel + ' out of credits — bypassed cleanly.');
  } else if (isAuthFailed && typeof notifyServiceAuthFailed_ === 'function') {
    const authRes = notifyServiceAuthFailed_(serviceLabel, clientName, campaignId, reasonDetail);
    warningText = (authRes && authRes.warning) ? authRes.warning : ('⚠️ AUTH FAILED (401/403) [' + clientName + ' / ' + serviceLabel + ']: ' + reasonDetail);
  } else if (actionType === 'LOW_CREDITS_WARNING') {
    warningText = '⚠️ LOW CREDITS [' + clientName + ' / ' + serviceLabel + ']: ' + reasonDetail;
  } else {
    warningText = (isExhaustedCredits ? '⚠️ OUT OF CREDITS [' : '⚠️ ') + serviceLabel +
      (isExhaustedCredits ? (' / ' + clientName + ']: ') : (' bypassed for "' + clientName + '": ')) + reasonDetail;
  }

  if (Array.isArray(runtimeState.warnings)) runtimeState.warnings.push(warningText);

  appendExecutionLogRow_(
    runtimeState.spreadsheet,
    campaignId || 'CMP-DEFAULT',
    actionType,
    serviceLabel,
    'WARN',
    '[' + clientName + '] ' + reasonDetail
  );
}

// ============================================================================
// 4. SETTINGS, REPOSITORY SOURCING & COOLDOWNS
// ============================================================================

function getPersonaMapperSettings_(spreadsheet, campaignId) {
  const settings = {
    'Campaign ID': String(campaignId || '').trim(), 'Campaign Name': '', 'Persona Mapper Enabled': true,
    'AI Provider': '', 'AI Model': '', 'Department': '', 'Persona Titles': '', 'Search Keywords': '',
    'Campaign Focus': '', 'Custom Business Needs': '', 'Email CTA': '', 'Sender Name': 'Alex Mercer',
    'Sender Title': 'Solutions Consultant', 'Sender Company': 'Growth Target',
    'Research Depth': 'Deep Persona', 'Personas Per Company': 2, 'Max Companies Per Run': 3,
    'Weight Business Need Fit': 60, 'Weight ICP Fit': 40,
    'Minimum Company Opportunity Score': 0, 'Minimum Persona Confidence': 'Medium', 'Minimum Email Priority Score': 80,
    'Search Provider': 'None (AI Grounding Only)', 'Search Endpoint': '',
    'B2B DB Provider': 'None', 'B2B DB Endpoint': '',
    'Email Verification Provider': 'ZeroBounce', 'Email Verification Endpoint': '',
    'Email Sender Provider': 'Workspace Gmail (Drafts Only)', 'Email Sender Endpoint': ''
  };
  if (!spreadsheet || !campaignId) return settings;
  const targetCid = String(campaignId).trim().toLowerCase();

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const campMatch = getPersonaMapperSheetRecords_(campSheet).find(function(row) {
      return String(row['Campaign ID'] || '').trim().toLowerCase() === targetCid;
    });
    if (campMatch) {
      if (campMatch['Campaign Config JSON'] && String(campMatch['Campaign Config JSON']).trim() !== '') {
        const rawCampJson = String(campMatch['Campaign Config JSON']).trim();
        let p = null;
        try {
          p = JSON.parse(rawCampJson);
        } catch (jsonErr) {
          const errMsg = 'Campaign "' + campaignId + '" has malformed JSON in Campaigns Col AA ("Campaign Config JSON"): ' +
            jsonErr.message + '. Open the Campaign Control Panel and click "💾 Save Campaign Settings" to repair it before running.';
          appendExecutionLogRow_(spreadsheet, campaignId, 'CAMPAIGN_CONFIG_ERROR', 'Campaign Config JSON', 'ERROR', errMsg);
          throw new Error(errMsg);
        }
        if (!p || typeof p !== 'object' || Array.isArray(p)) {
          const badStructMsg = 'Campaign "' + campaignId + '" has invalid JSON structure in Campaigns Col AA ("Campaign Config JSON"). ' +
            'Open the Campaign Control Panel and click "💾 Save Campaign Settings" to repair it before running.';
          appendExecutionLogRow_(spreadsheet, campaignId, 'CAMPAIGN_CONFIG_ERROR', 'Campaign Config JSON', 'ERROR', badStructMsg);
          throw new Error(badStructMsg);
        }
        if (p.department) settings['Department'] = String(p.department).trim();
        if (p.customBusinessNeeds) settings['Custom Business Needs'] = String(p.customBusinessNeeds).trim();
        if (p.emailCta) settings['Email CTA'] = String(p.emailCta).trim();
        if (p.senderName) settings['Sender Name'] = String(p.senderName).trim();
        if (p.senderTitle) settings['Sender Title'] = String(p.senderTitle).trim();
        if (p.senderCompany) settings['Sender Company'] = String(p.senderCompany).trim();
        if (p.senderEmail) settings['Sender Email'] = String(p.senderEmail).trim();
        if (p.searchProvider) settings['Search Provider'] = String(p.searchProvider).trim();
        if (p.searchEndpoint) settings['Search Endpoint'] = String(p.searchEndpoint).trim();
        if (p.b2bDbProvider) settings['B2B DB Provider'] = String(p.b2bDbProvider).trim();
        if (p.b2bDbEndpoint) settings['B2B DB Endpoint'] = String(p.b2bDbEndpoint).trim();
        if (p.aiProvider) settings['AI Provider'] = String(p.aiProvider).trim().toUpperCase();
        if (p.aiModel) settings['AI Model'] = String(p.aiModel).trim();
        if (p.emailVerifier) settings['Email Verification Provider'] = String(p.emailVerifier).trim();
        if (p.titles) settings['Persona Titles'] = String(p.titles).trim();
        if (p.limit) settings['Max Companies Per Run'] = Number(p.limit);
        if (p.minCompanyScore !== undefined && p.minCompanyScore !== '') settings['Minimum Company Opportunity Score'] = Number(p.minCompanyScore);
        if (p.minPersonaScore !== undefined && p.minPersonaScore !== '') settings['Minimum Persona Confidence'] = p.minPersonaScore;
        if (p.minEmailPriorityScore !== undefined && p.minEmailPriorityScore !== '') settings['Minimum Email Priority Score'] = Number(p.minEmailPriorityScore);
        if (p.evidencePeriodMonths) settings['Evidence Period Months'] = Number(p.evidencePeriodMonths);
        if (p.personasPerCompany) settings['Personas Per Company'] = Number(p.personasPerCompany);
        if (p.weightBusinessNeedFit !== undefined && p.weightBusinessNeedFit !== '') settings['Weight Business Need Fit'] = p.weightBusinessNeedFit;
        if (p.weightIcpFit !== undefined && p.weightIcpFit !== '') settings['Weight ICP Fit'] = p.weightIcpFit;
      }
      if (campMatch['Campaign Name']) settings['Campaign Name'] = String(campMatch['Campaign Name']).trim();
      if (campMatch['Department'] && !settings['Department']) settings['Department'] = String(campMatch['Department']).trim();
      if (campMatch['Custom Business Needs'] && !settings['Custom Business Needs']) settings['Custom Business Needs'] = String(campMatch['Custom Business Needs']).trim();
      if (campMatch['Sender Name']) settings['Sender Name'] = String(campMatch['Sender Name']).trim();
      if (campMatch['Sender Title']) settings['Sender Title'] = String(campMatch['Sender Title']).trim();
      if (campMatch['Sender Company']) settings['Sender Company'] = String(campMatch['Sender Company']).trim();
      if (campMatch['AI Provider']) settings['AI Provider'] = String(campMatch['AI Provider']).trim().toUpperCase();
      if (campMatch['AI Model']) settings['AI Model'] = String(campMatch['AI Model']).trim();
      if (campMatch['Email Verifier Provider']) settings['Email Verification Provider'] = String(campMatch['Email Verifier Provider']).trim();
      if (campMatch['Email Verifier Endpoint']) settings['Email Verification Endpoint'] = String(campMatch['Email Verifier Endpoint']).trim();
      if (campMatch['Email Sender Provider']) settings['Email Sender Provider'] = String(campMatch['Email Sender Provider']).trim();
      if (campMatch['Email Sender Endpoint']) settings['Email Sender Endpoint'] = String(campMatch['Email Sender Endpoint']).trim();
    }
  }

  const cfgSheet = spreadsheet.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const cfgData = cfgSheet.getDataRange().getValues(), cfgDict = {};
    for (let r = 1; r < cfgData.length; r++) {
      const k = String(cfgData[r][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (k) cfgDict[k] = cfgData[r][1];
    }
    if (String(cfgDict['CAMPAIGNID'] || '').trim().toLowerCase() === targetCid) {
      if (cfgDict['CAMPAIGNNAME'] || cfgDict['NAME']) settings['Campaign Name'] = String(cfgDict['CAMPAIGNNAME'] || cfgDict['NAME']).trim();
      if (!settings['Department'] && (cfgDict['DEPARTMENT'] || cfgDict['DEPARTMENTOWNER'] || cfgDict['CLIENTOWNER'] || cfgDict['CLIENT'])) {
        settings['Department'] = String(cfgDict['DEPARTMENT'] || cfgDict['DEPARTMENTOWNER'] || cfgDict['CLIENTOWNER'] || cfgDict['CLIENT']).trim();
      }
      if (cfgDict['AIPROVIDER'] || cfgDict['PRIMARYAIPROVIDER']) settings['AI Provider'] = String(cfgDict['AIPROVIDER'] || cfgDict['PRIMARYAIPROVIDER']).trim().toUpperCase();
      if (cfgDict['AIMODEL'] || cfgDict['OPENAIMODEL'] || cfgDict['GEMINIMODEL']) settings['AI Model'] = String(cfgDict['AIMODEL'] || cfgDict['OPENAIMODEL'] || cfgDict['GEMINIMODEL']).trim();
      if (cfgDict['TARGETTITLES'] || cfgDict['TARGETPERSONATITLES']) settings['Persona Titles'] = String(cfgDict['TARGETTITLES'] || cfgDict['TARGETPERSONATITLES']).trim();
      if (cfgDict['SEARCHKEYWORDS']) settings['Search Keywords'] = String(cfgDict['SEARCHKEYWORDS']).trim();
      if (cfgDict['CAMPAIGNFOCUS']) settings['Campaign Focus'] = String(cfgDict['CAMPAIGNFOCUS']).trim();
      if (cfgDict['CUSTOMBUSINESSNEEDS']) settings['Custom Business Needs'] = String(cfgDict['CUSTOMBUSINESSNEEDS']).trim();
      if (cfgDict['SENDERNAME']) settings['Sender Name'] = String(cfgDict['SENDERNAME']).trim();
      if (cfgDict['SENDERTITLE']) settings['Sender Title'] = String(cfgDict['SENDERTITLE']).trim();
      if (cfgDict['SENDERCOMPANY']) settings['Sender Company'] = String(cfgDict['SENDERCOMPANY']).trim();
      if (cfgDict['SENDEREMAIL'] || cfgDict['SENDERMAILBOX']) settings['Sender Email'] = String(cfgDict['SENDEREMAIL'] || cfgDict['SENDERMAILBOX']).trim();
      if (cfgDict['EVIDENCEPERIODMONTHS']) settings['Evidence Period Months'] = Number(cfgDict['EVIDENCEPERIODMONTHS']);
      if (cfgDict['RESEARCHDEPTH']) settings['Research Depth'] = String(cfgDict['RESEARCHDEPTH']).trim();
      if (cfgDict['MINCOMPANYSCORE'] || cfgDict['MINCOMPANYFITSCORE']) settings['Minimum Company Opportunity Score'] = Number(cfgDict['MINCOMPANYSCORE'] || cfgDict['MINCOMPANYFITSCORE']);
      if (cfgDict['MINPERSONASCORE'] || cfgDict['MINPERSONAFITSCORE']) settings['Minimum Persona Confidence'] = cfgDict['MINPERSONASCORE'] || cfgDict['MINPERSONAFITSCORE'];
      if (cfgDict['MINEMAILPRIORITYSCORE']) settings['Minimum Email Priority Score'] = Number(cfgDict['MINEMAILPRIORITYSCORE']);
      if (cfgDict['MAXCOMPANIES']) settings['Max Companies Per Run'] = Number(cfgDict['MAXCOMPANIES']);
      if (cfgDict['EMAILVERIFICATIONPROVIDER']) settings['Email Verification Provider'] = String(cfgDict['EMAILVERIFICATIONPROVIDER']).trim();
      if (cfgDict['EMAILVERIFICATIONENDPOINT']) settings['Email Verification Endpoint'] = String(cfgDict['EMAILVERIFICATIONENDPOINT']).trim();
      if (cfgDict['EMAILSENDERPROVIDER'] || cfgDict['DISPATCHMODE']) settings['Email Sender Provider'] = String(cfgDict['EMAILSENDERPROVIDER'] || cfgDict['DISPATCHMODE']).trim();
      if (cfgDict['EMAILSENDERENDPOINT']) settings['Email Sender Endpoint'] = String(cfgDict['EMAILSENDERENDPOINT']).trim();
      if (cfgDict['BUSINESSNEEDFITWEIGHT'] !== undefined && cfgDict['BUSINESSNEEDFITWEIGHT'] !== '') settings['Weight Business Need Fit'] = cfgDict['BUSINESSNEEDFITWEIGHT'];
      if (cfgDict['ICPFITWEIGHT'] !== undefined && cfgDict['ICPFITWEIGHT'] !== '') settings['Weight ICP Fit'] = cfgDict['ICPFITWEIGHT'];
    }
  }

  const pSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.settings);
  if (pSheet && pSheet.getLastRow() > 1) {
    const match = getPersonaMapperSheetRecords_(pSheet).find(function(row) {
      return String(row['Campaign ID'] || '').trim().toLowerCase() === targetCid;
    });
    if (match) {
      Object.keys(match).forEach(function(k) {
        if (match[k] !== '' && match[k] !== null && match[k] !== undefined) settings[k] = match[k];
      });
    }
  }

  if (typeof resolveSharedCompanyFitWeights_ === 'function') {
    const normFitW = resolveSharedCompanyFitWeights_(settings);
    settings['Weight Business Need Fit'] = normFitW.bn;
    settings['Weight ICP Fit'] = normFitW.icp;
  } else if (typeof resolveValidatedCompanyFitWeights_ === 'function') {
    const normFitW = resolveValidatedCompanyFitWeights_(settings['Weight Business Need Fit'], settings['Weight ICP Fit'], true);
    settings['Weight Business Need Fit'] = normFitW.bn;
    settings['Weight ICP Fit'] = normFitW.icp;
  }

  if (typeof resolveCampaignClientName_ === 'function') {
    settings['Department'] = resolveCampaignClientName_(String(campaignId).trim(), settings['Department'] || '', spreadsheet, {
      throwOnUnresolved: false,
      throwOnMismatch: true
    });
  }

  if (!settings['Custom Business Needs'] && settings['Notes']) settings['Custom Business Needs'] = String(settings['Notes']);
  if (!settings['Notes'] && settings['Custom Business Needs']) settings['Notes'] = String(settings['Custom Business Needs']);

  const agentSheet = spreadsheet.getSheetByName('Agent Settings');
  if (agentSheet && agentSheet.getLastRow() > 1 && isPersonaLocalAgencyClient_(settings['Department'])) {
    const agentData = agentSheet.getDataRange().getValues();
    for (let i = 1; i < agentData.length; i++) {
      const k = String(agentData[i][1] || agentData[i][0] || '').trim().toUpperCase();
      const v = String(agentData[i].length >= 3 ? agentData[i][2] : agentData[i][1] || '').trim();
      if (!v) continue;
      if (k === 'PRIMARY_AI_PROVIDER' && !settings['AI Provider']) settings['AI Provider'] = v.toUpperCase();
      if (settings['AI Provider'] === 'OPENAI' && k === 'OPENAI_MODEL' && !settings['AI Model']) settings['AI Model'] = v;
      if (settings['AI Provider'] === 'GEMINI' && k === 'GEMINI_MODEL' && !settings['AI Model']) settings['AI Model'] = v;
    }
  }

  settings['Campaign ID'] = campaignId;
  if (!settings['Campaign Name']) settings['Campaign Name'] = 'Campaign ' + campaignId;
  if (settings['Persona Mapper Enabled'] === undefined || settings['Persona Mapper Enabled'] === '') settings['Persona Mapper Enabled'] = true;
  if (!settings['Max Companies Per Run']) settings['Max Companies Per Run'] = 3;
  if (!settings['Personas Per Company']) settings['Personas Per Company'] = 2;
  if (!settings['AI Provider']) settings['AI Provider'] = 'GEMINI';
  if (!settings['AI Model']) settings['AI Model'] = resolvePersonaAiModel_(settings['AI Provider'], '');
  if (!settings['Search Provider']) settings['Search Provider'] = 'None (AI Grounding Only)';
  if (!settings['B2B DB Provider']) settings['B2B DB Provider'] = 'None';
  if (!settings['Email Verification Provider']) settings['Email Verification Provider'] = 'ZeroBounce';

  settings['senderName'] = settings['senderName'] || settings['Sender Name'];
  settings['senderTitle'] = settings['senderTitle'] || settings['Sender Title'];
  settings['senderCompany'] = settings['senderCompany'] || settings['Sender Company'];
  return settings;
}

function getPersonaMapperCompanies_(spreadsheet, campaignId, settings, options) {
  const opts = options || {};
  const gateState = opts.reviewGateState || null;
  const requireHumanAccepted = opts.requireHumanAccepted !== false;
  const list = [];
  if (!spreadsheet || !campaignId) return list;

  const targetCid = String(campaignId).trim().toLowerCase();
  const dbSheet = spreadsheet.getSheetByName('Company Database');
  if (!dbSheet || dbSheet.getLastRow() < 2) return list;

  const dbRecords = getPersonaMapperSheetRecords_(dbSheet);
  const mappedTracker = opts.skipAlreadyMapped ? getMappedCompanyTracker_(spreadsheet, campaignId) : { companyIds: {}, companyNames: {} };
  const cooldownDays = Number(settings && settings['zeroPersonaCooldownDays']) || PERSONA_ZERO_COOLDOWN_DAYS_;
  const seenInDb = { companyIds: {}, companyNames: {} };

  const intelById = {};
  const intelByName = {};
  const intelSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.companies);
  if (intelSheet && intelSheet.getLastRow() > 1) {
    getPersonaMapperSheetRecords_(intelSheet).forEach(function(r) {
      if (String(r['Campaign ID'] || '').trim().toLowerCase() !== targetCid) return;
      const id = String(r['Company ID'] || '').trim().toLowerCase();
      const normName = normalizePersonaCompanyName_(r['Company Name'] || r['Company name'] || '');
      if (id && (!intelById[id] || String(intelById[id]['Human Review Status'] || '').trim().toLowerCase() !== 'accepted')) {
        intelById[id] = r;
      }
      if (normName && (!intelByName[normName] || String(intelByName[normName]['Human Review Status'] || '').trim().toLowerCase() !== 'accepted')) {
        intelByName[normName] = r;
      }
    });
  }

  for (let i = 0; i < dbRecords.length; i++) {
    const row = dbRecords[i];
    if (String(row['Campaign ID'] || '').trim().toLowerCase() !== targetCid) continue;

    const status = String(row['Status'] || row['Qualification result'] || row['Qualification Result'] || '').trim().toLowerCase();
    if (status !== 'qualified' && status !== 'approved' && status !== 'verified') continue;

    const compId = String(row['Company ID'] || '').trim();
    const compName = String(row['Company Name'] || row['Company name'] || '').trim();
    const normCompName = normalizePersonaCompanyName_(compName);

    if ((compId && seenInDb.companyIds[compId.toLowerCase()]) || (normCompName && seenInDb.companyNames[normCompName])) continue;
    if (compId) seenInDb.companyIds[compId.toLowerCase()] = true;
    if (normCompName) seenInDb.companyNames[normCompName] = true;

    const intelMatch = (compId && intelById[compId.toLowerCase()]) ||
      (normCompName && intelByName[normCompName]) ||
      null;
    const humanReviewRaw = String((intelMatch && intelMatch['Human Review Status']) || '').trim();
    const humanReviewLow = humanReviewRaw.toLowerCase();
    const isHumanAccepted = (humanReviewLow === 'accepted');

    if (gateState) {
      gateState.qualifiedDbCount++;
      if (isHumanAccepted) {
        gateState.acceptedCount++;
      } else {
        if (humanReviewLow === 'rejected') gateState.rejectedReviewCount++;
        else gateState.pendingReviewCount++;
        if (!intelMatch) gateState.missingIntelCount++;
        if (compName && gateState.pendingSamples.length < 3) {
          gateState.pendingSamples.push(compName + ' (' + (humanReviewRaw || 'Pending') + ')');
        }
      }
    }

    if (requireHumanAccepted && !isHumanAccepted) {
      continue;
    }

    if (opts.skipAlreadyMapped) {
      if ((compId && mappedTracker.companyIds[compId.toLowerCase()]) || (normCompName && mappedTracker.companyNames[normCompName])) continue;
      const mappingStatus = String(row['Persona Mapping Status'] || '').trim();
      const cooldownEval = evaluateZeroPersonaCooldownState_(mappingStatus, cooldownDays);
      if (cooldownEval.skip) {
        if (opts.cooldownState) {
          if (cooldownEval.reason === 'stopped') {
            opts.cooldownState.skippedStoppedCount = (opts.cooldownState.skippedStoppedCount || 0) + 1;
          } else {
            opts.cooldownState.skippedCooldownCount = (opts.cooldownState.skippedCooldownCount || 0) + 1;
          }
        }
        continue;
      }
    }

    const merged = Object.assign({}, intelMatch || {});
    Object.keys(row).forEach(function(k) {
      const dbVal = row[k];
      if (dbVal === '' || dbVal === null || dbVal === undefined) return;
      if (!merged[k] || isPlaceholderResearchFact_(merged[k]) || !isPlaceholderResearchFact_(dbVal)) {
        merged[k] = dbVal;
      }
    });
    list.push(merged);
  }
  return list;
}

function getMappedCompanyTracker_(spreadsheet, campaignId) {
  const tracker = { companyIds: {}, companyNames: {} };
  if (!spreadsheet || !campaignId) return tracker;
  const targetCid = String(campaignId).trim().toLowerCase();

  [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_SHEETS_.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(r) {
      if (String(r['Campaign ID'] || '').trim().toLowerCase() !== targetCid) return;
      const cId = String(r['Company ID'] || '').trim().toLowerCase();
      const cName = normalizePersonaCompanyName_(r['Company Name'] || r['Company name'] || '');
      if (cId) tracker.companyIds[cId] = true;
      if (cName) tracker.companyNames[cName] = true;
    });
  });
  return tracker;
}

function getExistingCampaignPersonas_(spreadsheet, campaignId) {
  const tracker = { emails: {}, linkedInUrls: {}, nameAndCompany: {}, personaIds: {} };
  if (!spreadsheet || !campaignId) return tracker;
  const targetCid = String(campaignId).trim().toLowerCase();

  [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_SHEETS_.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(r) {
      if (String(r['Campaign ID'] || '').trim().toLowerCase() !== targetCid) return;
      const email = String(r['Business Email'] || '').trim().toLowerCase();
      const li = normalizeLinkedInUrl_(r['LinkedIn URL'] || '');
      const pid = String(r['Persona ID'] || '').trim();
      const name = normalizePersonaName_(r['Name'] || '');
      const compId = String(r['Company ID'] || '').trim().toLowerCase();
      const comp = normalizePersonaCompanyName_(r['Company Name'] || r['Company name'] || '');

      if (email) tracker.emails[email] = true;
      if (li) tracker.linkedInUrls[li] = true;
      if (pid) tracker.personaIds[pid.toLowerCase()] = true;
      if (name && comp) tracker.nameAndCompany[name + '::' + comp] = true;
      if (name && compId) tracker.nameAndCompany[name + '|id:' + compId] = true;
    });
  });
  return tracker;
}

function isDuplicatePersonaInCampaign_(persona, company, tracker, optionalEmail) {
  if (!tracker || !persona) return false;
  const email = String(optionalEmail || persona.businessEmail || persona.email || '').trim().toLowerCase();
  if (email && tracker.emails && tracker.emails[email]) return true;

  const li = normalizeLinkedInUrl_(persona.linkedinUrl || persona.linkedin || '');
  if (li && tracker.linkedInUrls && tracker.linkedInUrls[li]) return true;

  const name = normalizePersonaName_(persona.name || '');
  const compId = String((company && company['Company ID']) || '').trim().toLowerCase();
  const comp = normalizePersonaCompanyName_((company && (company['Company name'] || company['Company Name'])) || '');
  if (name && comp && tracker.nameAndCompany && tracker.nameAndCompany[name + '::' + comp]) return true;
  if (name && compId && tracker.nameAndCompany && tracker.nameAndCompany[name + '|id:' + compId]) return true;
  return false;
}

function registerPersonaInCampaignTracker_(persona, company, tracker, emailInfo) {
  if (!tracker || !persona) return;
  const email = String((emailInfo && emailInfo.businessEmail) || persona.businessEmail || persona.email || '').trim().toLowerCase();
  if (email) tracker.emails[email] = true;

  const li = normalizeLinkedInUrl_(persona.linkedinUrl || persona.linkedin || '');
  if (li) tracker.linkedInUrls[li] = true;

  const name = normalizePersonaName_(persona.name || '');
  const compId = String((company && company['Company ID']) || '').trim().toLowerCase();
  const comp = normalizePersonaCompanyName_((company && (company['Company name'] || company['Company Name'])) || '');
  if (name && comp) tracker.nameAndCompany[name + '::' + comp] = true;
  if (name && compId) tracker.nameAndCompany[name + '|id:' + compId] = true;

  const pid = String(persona.personaId || persona.id || '').trim();
  if (pid) tracker.personaIds[pid.toLowerCase()] = true;
}

function getExistingCompanyIntelligenceScore_(spreadsheet, campaignId, companyId, companyName, optCompaniesCache) {
  if (optCompaniesCache && Array.isArray(optCompaniesCache.rows)) {
    const matchIdx = findMatchInPersonaUpsertCache_(optCompaniesCache, {
      'Campaign ID': campaignId,
      'Company ID': companyId,
      'Company Name': companyName
    });
    if (matchIdx < 0) return null;
    const row = matchIdx >= optCompaniesCache.initialRowCount
      ? optCompaniesCache.pendingAppends[matchIdx - optCompaniesCache.initialRowCount]
      : optCompaniesCache.rows[matchIdx];
    if (!row) return null;
    const scoreCol = optCompaniesCache.headers.indexOf('Company Opportunity Score');
    const labelCol = optCompaniesCache.headers.indexOf('Company Opportunity');
    const ratCol = optCompaniesCache.headers.indexOf('Company Score Rationale');
    const rawScore = scoreCol >= 0 ? row[scoreCol] : '';
    if (rawScore !== '' && rawScore !== null && rawScore !== undefined) {
      const num = Number(rawScore);
      if (Number.isFinite(num) && num >= 0 && num <= 100) {
        const score = Math.round(num);
        return {
          score: score,
          label: (labelCol >= 0 ? String(row[labelCol] || '').trim() : '') || (score >= 75 ? 'High' : score >= 50 ? 'Medium' : 'Low'),
          rationale: ratCol >= 0 ? String(row[ratCol] || '').trim() : ''
        };
      }
    }
    return null;
  }

  if (!spreadsheet) return null;
  const intelSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.companies);
  if (!intelSheet || intelSheet.getLastRow() <= 1) return null;

  const records = getPersonaMapperSheetRecords_(intelSheet);
  const targetCid = String(campaignId || '').trim().toLowerCase();
  const targetCompId = String(companyId || '').trim().toLowerCase();
  const targetCompName = normalizePersonaCompanyName_(companyName || '');

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (String(r['Campaign ID'] || '').trim().toLowerCase() !== targetCid) continue;
    const rId = String(r['Company ID'] || '').trim().toLowerCase();
    const rName = normalizePersonaCompanyName_(r['Company Name'] || '');
    if ((targetCompId && rId && rId === targetCompId) || (targetCompName && rName && rName === targetCompName)) {
      const rawScore = r['Company Opportunity Score'];
      if (rawScore !== '' && rawScore !== null && rawScore !== undefined) {
        const num = Number(rawScore);
        if (Number.isFinite(num) && num >= 0 && num <= 100) {
          const score = Math.round(num);
          return {
            score: score,
            label: String(r['Company Opportunity'] || '').trim() || (score >= 75 ? 'High' : score >= 50 ? 'Medium' : 'Low'),
            rationale: String(r['Company Score Rationale'] || '').trim()
          };
        }
      }
    }
  }
  return null;
}

function evaluateSignalDateFreshness_(signalDateRaw, evidencePeriodMonths, ss) {
  const monthsLimit = Math.max(1, Number(evidencePeriodMonths) || 12);
  const rawStr = String(signalDateRaw || '').trim();
  const isMissingSentinel = !rawStr || /^(?:unknown|not found|n\/a|na|none|null|undefined|tbd|tba|undated|unavailable)$/i.test(rawStr);
  if (isMissingSentinel) {
    return {
      isoDate: 'Unknown',
      isUndated: true,
      isOutsideLookback: false,
      isVeryStale: false,
      ageMonths: null,
      note: 'Missing signal date — assigned neutral Relevant status.'
    };
  }

  let parsed = null;
  let explicitIso = '';
  if (signalDateRaw instanceof Date && !isNaN(signalDateRaw.getTime())) {
    parsed = signalDateRaw;
  } else {
    const isoMatch = rawStr.match(/(\d{4}-\d{2}-\d{2})/);
    if (isoMatch) {
      const tryIso = new Date(isoMatch[1] + 'T12:00:00Z');
      if (!isNaN(tryIso.getTime())) {
        parsed = tryIso;
        explicitIso = isoMatch[1];
      }
    } else if (/\b(19|20)\d{2}\b/.test(rawStr)) {
      const tryDate = new Date(rawStr);
      if (!isNaN(tryDate.getTime())) parsed = tryDate;
    }
  }

  if (!parsed) {
    return {
      isoDate: 'Unknown',
      isUndated: true,
      isOutsideLookback: false,
      isVeryStale: false,
      ageMonths: null,
      note: 'Invalid/unparseable signal date — assigned neutral Relevant status.'
    };
  }

  const isoDate = explicitIso || formatPersonaIsoDate_(parsed, ss);
  const ageDays = (Date.now() - parsed.getTime()) / 86400000;
  const ageMonths = Math.max(0, Math.round(ageDays / 30.4375));
  const isOutsideLookback = ageMonths > monthsLimit;
  const isVeryStale = ageMonths > Math.max(24, monthsLimit * 2);

  let note = '';
  if (isVeryStale) note = 'Stale signal (' + isoDate + ', ~' + ageMonths + 'm old vs ' + monthsLimit + 'm lookback) — verify current trigger before outreach.';
  else if (isOutsideLookback) note = 'Older signal (' + isoDate + ', ~' + ageMonths + 'm old > ' + monthsLimit + 'm lookback) — downgraded to Emerging.';
  return {
    isoDate: isoDate,
    isUndated: false,
    isOutsideLookback: isOutsideLookback,
    isVeryStale: isVeryStale,
    ageMonths: ageMonths,
    note: note
  };
}

function computePersonaPriorityScore_(companyScoreVal, fitScore, buyingSignal, settings) {
  const signal = titleCaseSignal_(buyingSignal) || 'Active';
  const signalScore = signal === 'Active' ? 100 : signal === 'Relevant' ? 70 : 40;
  const w = [
    configuredNumber_(settings, 'Email Priority Weight Company Score', 50),
    configuredNumber_(settings, 'Email Priority Weight Persona Fit', 30),
    configuredNumber_(settings, 'Email Priority Weight Buying Signal', 20)
  ];
  const total = w[0] + w[1] + w[2] || 100;
  return Math.round((companyScoreVal * w[0] + fitScore * w[1] + signalScore * w[2]) / total);
}

function getCompanyEvidenceSnippets_(spreadsheet, campaignId, companyName, optEvidenceRecords) {
  const snippets = [];
  if (!companyName) return snippets;
  let records = Array.isArray(optEvidenceRecords) ? optEvidenceRecords : null;
  if (!records) {
    if (!spreadsheet) return snippets;
    const evSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.evidence);
    if (!evSheet || evSheet.getLastRow() < 2) return snippets;
    records = getPersonaMapperSheetRecords_(evSheet);
  }
  const targetCid = String(campaignId || '').trim().toLowerCase();
  const targetComp = normalizePersonaCompanyName_(companyName || '');
  const seen = {};

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (String(r['Campaign ID'] || '').trim().toLowerCase() !== targetCid) continue;
    const rawEnt = String(r['Entity Name'] || '').trim();
    const ent = normalizePersonaCompanyName_(rawEnt);
    if ((ent && targetComp && (ent === targetComp || ent.indexOf(targetComp) >= 0 || targetComp.indexOf(ent) >= 0)) ||
        rawEnt.toLowerCase().indexOf(companyName.toLowerCase()) >= 0) {
      const snip = String(r['Extracted Snippet / Signal'] || '').trim();
      const url = String(r['Grounding Evidence URL'] || r['Source URL'] || '').trim();
      const line = '• ' + snip + (url ? (' (Source: ' + url + ')') : '');
      if (snip && !seen[line]) { seen[line] = true; snippets.push(line); }
    }
  }
  return snippets;
}

function getPersonaMapperCampaignId_(spreadsheet, ui) {
  const sheet = spreadsheet.getActiveSheet();
  if (['Campaigns', 'Company Database', 'Persona Mapper Settings', 'Campaign Configuration', 'Company Intelligence'].indexOf(sheet.getName()) >= 0) {
    const range = sheet.getActiveRange();
    if (range && range.getRow() > 1) {
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
      const values = sheet.getRange(range.getRow(), 1, 1, headers.length).getValues()[0];
      const record = {};
      headers.forEach(function(h, idx) { record[h] = values[idx]; });
      if (record['Campaign ID']) return String(record['Campaign ID']).trim();
    }
  }
  if (typeof getStudioActiveCampaignId_ === 'function') {
    const activeId = getStudioActiveCampaignId_();
    if (activeId) return activeId;
  }
  if (ui && typeof ui.prompt === 'function') {
    const response = ui.prompt('Persona Mapper', 'Enter the Campaign ID to enrich (e.g. CMP-001):', ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() === ui.Button.OK) return String(response.getResponseText() || '').trim();
  }
  return '';
}

function evaluateZeroPersonaCooldownState_(mappingStatusVal, cooldownDays) {
  const raw = String(mappingStatusVal || '').trim();
  if (!raw || !/\b0\s*personas?\b|\bno\s+qualifying\s+personas?\b/i.test(raw)) {
    return { skip: false, reason: '' };
  }
  if (/(stopped|max\s*retries)/i.test(raw)) {
    return { skip: true, reason: 'stopped' };
  }
  const dateMatch = raw.match(/(\d{4}-\d{2}-\d{2})/);
  if (!dateMatch) return { skip: false, reason: '' };
  const parsedMs = Date.parse(dateMatch[1] + 'T00:00:00Z');
  if (isNaN(parsedMs)) return { skip: false, reason: '' };
  const days = Math.max(1, Number(cooldownDays) || PERSONA_ZERO_COOLDOWN_DAYS_);
  if ((Date.now() - parsedMs) < (days * 86400000)) {
    return { skip: true, reason: 'cooldown' };
  }
  return { skip: false, reason: '' };
}

function isWithinZeroPersonaCooldown_(mappingStatusVal, cooldownDays) {
  return evaluateZeroPersonaCooldownState_(mappingStatusVal, cooldownDays).skip;
}

function updateCompanyDatabaseMappingStatus_(spreadsheet, campaignId, companyId, companyName, mappedCount, extraNoteOrOpts) {
  if (!spreadsheet) return;
  const dbSheet = spreadsheet.getSheetByName('Company Database');
  if (!dbSheet || dbSheet.getLastRow() < 2) return;

  let lastCol = dbSheet.getLastColumn();
  const headers = dbSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  let mapStatusCol = headers.indexOf('Persona Mapping Status');
  if (mapStatusCol < 0) {
    mapStatusCol = lastCol;
    dbSheet.getRange(1, mapStatusCol + 1).setValue('Persona Mapping Status')
      .setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe');
    lastCol = mapStatusCol + 1;
  }

  const campCol = headers.indexOf('Campaign ID'), compIdCol = headers.indexOf('Company ID'), compNameCol = headers.indexOf('Company Name');
  if (campCol < 0) return;

  const targetCid = String(campaignId || '').trim().toLowerCase();
  const targetCompId = String(companyId || '').trim().toLowerCase();
  const targetCompName = normalizePersonaCompanyName_(companyName || '');
  const dateIso = formatPersonaIsoDate_(new Date(), spreadsheet);

  const opts = (extraNoteOrOpts && typeof extraNoteOrOpts === 'object') ? extraNoteOrOpts : null;
  const isFailedRun = Boolean(opts && opts.isFailedRun);
  const noteStr = opts ? String(opts.note || '').trim() : String(extraNoteOrOpts || '').trim();

  const rows = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, lastCol).getValues();
  for (let r = 0; r < rows.length; r++) {
    if (String(rows[r][campCol] || '').trim().toLowerCase() !== targetCid) continue;
    const rId = compIdCol >= 0 ? String(rows[r][compIdCol] || '').trim().toLowerCase() : '';
    const rName = compNameCol >= 0 ? normalizePersonaCompanyName_(rows[r][compNameCol] || '') : '';
    if ((targetCompId && rId && rId === targetCompId) || (targetCompName && rName && rName === targetCompName)) {
      const existingStatus = String(rows[r][mapStatusCol] || '').trim();
      const wasPriorCooldownOrRetry = Boolean(
        existingStatus &&
        (/(30d\s*cooldown|post-cooldown\s*retry|stopped|max\s*retries)/i.test(existingStatus) ||
         /\b0\s*personas?\b|\bno\s+qualifying\s+personas?\b/i.test(existingStatus))
      );

      let label;
      if (isFailedRun) {
        if (wasPriorCooldownOrRetry) {
          label = dateIso + ' | Failed Run (post-cooldown retry' + (noteStr ? (': ' + noteStr) : '') + ')';
        } else {
          label = dateIso + ' | Failed Run' + (noteStr ? (' (' + noteStr + ')') : '');
        }
      } else if (mappedCount === 0 && wasPriorCooldownOrRetry) {
        label = dateIso + ' | 0 Personas (Stopped after retry)';
      } else {
        label = dateIso + ' | ' + mappedCount + ' Persona' + (mappedCount === 1 ? '' : 's') + (noteStr ? (' (' + noteStr + ')') : '');
      }

      dbSheet.getRange(r + 2, mapStatusCol + 1).setValue(label);
      break;
    }
  }
}

// ============================================================================
// 5. RECORD BUILDERS, SANITIZATION, PROMPT & AI RUNNER
// ============================================================================

function makeCompanyIntelligenceRecord_(company, resultCompany, companyScore, citations, settings, spreadsheet) {
  const rc = resultCompany || {};
  const evidence = Array.isArray(rc.evidence) ? rc.evidence : [];
  const urls = (Array.isArray(citations) ? citations : [])
    .concat(evidence.map(function(i) { return i && i.url ? i.url : ''; }))
    .map(sanitizeHttpUrl_).filter(Boolean);
  const cName = String(company['Company name'] || company['Company Name'] || '').trim();
  const cId = String(company['Company ID'] || ('CMP-' + Utilities.getUuid().slice(0, 6).toUpperCase())).trim();

  function pickCompanyFact(aiRaw, existingRaw) {
    const aiVal = normalizePersonaFactValue_(aiRaw, true);
    if (aiVal !== 'Not found') return aiVal;
    return normalizePersonaFactValue_(existingRaw, true);
  }

  const oppFromAiOrSheet = pickCompanyFact(rc.companyOpportunity, company['Company Opportunity']);
  const finalOpp = (companyScore && companyScore.label === 'Disqualified - Direct Competitor')
    ? 'Disqualified - Direct Competitor'
    : (oppFromAiOrSheet !== 'Not found' ? oppFromAiOrSheet : ((companyScore && companyScore.label) || 'Not found'));

  return {
    'Campaign ID': settings['Campaign ID'] || company['Campaign ID'],
    'Campaign Name': settings['Campaign Name'] || '',
    'Company ID': cId,
    'Company Name': cName,
    'Country': pickCompanyFact(rc.country || rc.headquarters, company['Country'] || company['Headquarters']),
    'Industry': pickCompanyFact(rc.industry, company['Industry']),
    'Company Size': pickCompanyFact(rc.companySize || rc.employeeSize, company['Employee Size'] || company['Company size'] || company['Company Size']),
    'Business Triggers': pickCompanyFact(rc.businessTriggers || rc.triggers || rc.businessNeedEvidence, company['Business Triggers']),
    'Company Opportunity Score': companyScore.score,
    'Company Opportunity': finalOpp,
    'Evidence URLs': urls.length ? Array.from(new Set(urls)).slice(0, 5).join('\n') : (company['Evidence URLs'] || company['Domain'] || ''),
    'Evidence Checked Date': formatPersonaIsoDate_(new Date(), spreadsheet),
    'Verification Status': company['Verification Status'] || (urls.length ? 'Verified' : 'Needs review'),
    'Human Review Status': company['Human Review Status'] || 'Pending',
    'Last Enriched At': formatPersonaIsoTimestamp_(new Date(), spreadsheet),
    'Company Score Rationale': companyScore.rationale || 'Qualified B2B opportunity.'
  };
}

/**
 * Determines whether usable cited company-specific or persona-specific evidence exists
 * (per Outreach_Sequence_Skill.md Path A vs. Path B).
 */
function hasUsableEvidenceForEmail_(company, evidenceSnippets, persona) {
  const hasSnippets = Array.isArray(evidenceSnippets)
    ? evidenceSnippets.some(function(s) { return String(s || '').trim() !== ''; })
    : Boolean(String(evidenceSnippets || '').trim() &&
        String(evidenceSnippets || '').indexOf('No prior company research snippets') < 0);
  if (hasSnippets) return true;

  const co = company || {};
  const triggers = normalizePersonaFactValue_(co['Business Triggers'], true);
  const coEvUrls = String(co['Evidence URLs'] || '').trim();
  const coVerif = String(co['Verification Status'] || '').trim().toLowerCase();
  if (triggers !== 'Not found' && (coEvUrls || coVerif === 'verified')) {
    return true;
  }

  const p = persona || {};
  const pSignal = normalizePersonaFactValue_(p.signal, true);
  const pEvUrl = sanitizeHttpUrl_(p.evidenceUrl || '');
  if (pSignal !== 'Not found' && pEvUrl) {
    return true;
  }

  return false;
}

/**
 * Builds the Outreach_Sequence_Skill.md Path B generic Email 1 (tailored strictly to
 * customer profile + Manual Business Needs + Campaign Focus + Campaign CTA without
 * inventing unverified company-specific claims).
 */
function buildGenericCampaignEmail1_(company, persona, settings) {
  const co = company || {};
  const p = persona || {};
  const cName = String(co['Company name'] || co['Company Name'] || '').trim();
  const name = String(p.name || '').trim();
  const firstName = name.split(' ')[0] || name || 'there';
  const roleTitle = String(p.title || '').trim();
  const personaType = String(p.personaType || 'Key Decision Maker').trim().toLowerCase();

  const rawInd = normalizePersonaFactValue_(co['Industry'], true);
  const cleanInd = rawInd !== 'Not found' ? rawInd : '';

  const senderName = String(settings['Sender Name'] || settings['senderName'] || 'Alex Mercer').trim();
  const senderTitle = String(settings['Sender Title'] || settings['senderTitle'] || 'Solutions Consultant').trim();
  const senderCompany = String(settings['Sender Company'] || settings['senderCompany'] || settings['Department'] || 'Growth Target').trim();

  const focusRaw = String(settings['Campaign Focus'] || '').replace(/\s+/g, ' ').trim();
  const needsLines = String(settings['Custom Business Needs'] || settings['Notes'] || '')
    .split(/\r?\n+/)
    .map(function(line) { return line.replace(/^[-•*\s]+/, '').trim(); })
    .filter(Boolean);

  let serviceFocus = 'streamlining compliance, reporting, and operational workflows';
  if (focusRaw && focusRaw.length <= 140) {
    serviceFocus = focusRaw.replace(/\.+$/, '');
  } else if (needsLines.length > 0) {
    serviceFocus = needsLines[0].slice(0, 140).replace(/\.+$/, '');
  }

  let defaultCta = 'Worth sharing a brief 2-minute overview tailored for ' + (cName || 'your team') + '?';
  if (personaType.indexOf('economic') >= 0) {
    defaultCta = 'Open to seeing a brief 1-page example of how ' + (cleanInd ? (cleanInd + ' ') : 'peer ') + 'teams simplify this?';
  } else if (personaType.indexOf('technical') >= 0) {
    defaultCta = 'Happy to share how this fits alongside existing reporting workflows—useful to compare notes?';
  }
  const resolvedCta = resolveCampaignEmailCta_(settings, company) || defaultCta;

  const openerRoleClause = roleTitle
    ? ('given your role overseeing ' + roleTitle + (cleanInd ? (' in ' + cleanInd) : ''))
    : (cleanInd ? ('as a leader in ' + cleanInd) : ('given your work at ' + (cName || 'your organization')));

  const subject = (focusRaw && focusRaw.length <= 46)
    ? (focusRaw.replace(/\.+$/, '') + (cName ? (' — ' + cName) : ''))
    : (cleanInd
      ? (cleanInd + ' workflow question' + (cName ? (' — ' + cName) : ''))
      : (senderCompany + (cName ? (' & ' + cName) : '')));

  const body = [
    'Hi ' + firstName + ',',
    '',
    'Reaching out ' + openerRoleClause + '. At ' + senderCompany + ', we work with teams focused on ' + serviceFocus + '.',
    '',
    resolvedCta,
    '',
    'Best regards,',
    senderName,
    senderTitle + ' | ' + senderCompany
  ].join('\n');

  return { subject: subject, body: body };
}

function makePersonaRecord_(company, persona, fitScore, emailInfo, settings, personaSheet, validationCache, spreadsheet, evidenceSnippets) {
  const cName = String(company['Company name'] || company['Company Name'] || '').trim();
  const cId = String(company['Company ID'] || '').trim();
  const campId = settings['Campaign ID'] || company['Campaign ID'];
  const pId = persona.linkedinUrl || [persona.name, cId || cName, campId].join('|');

  const verificationStatus = resolveValidatedCellValue_(
    personaSheet,
    PERSONA_MAPPER_HEADERS_.personas,
    'Verification Status',
    (persona.evidenceUrl || persona.linkedinUrl) ? ['Verified'] : ['Needs Review', 'Needs review', 'Unverified', 'Verified'],
    validationCache || {}
  );
  const allowedTypes = ['Economic Buyer', 'Technical Evaluator', 'Key Decision Maker', 'Influencer', 'Disqualified / Competitor'];
  const rawType = String(persona.personaType || '').trim().toLowerCase();
  const matchedType = allowedTypes.find(function(t) { return t.toLowerCase() === rawType; }) || 'Key Decision Maker';

  const minFit = resolveNumericPersonaThreshold_(settings['Minimum Persona Confidence'], 85);
  let reviewStatus = 'Needs Review';
  if (emailInfo.isBlockedOrInvalid || emailInfo.emailVerificationStatus === 'invalid') reviewStatus = 'Rejected';
  else if (fitScore >= minFit && emailInfo.emailVerificationStatus === 'valid') reviewStatus = 'Ready for Outreach';

  const hasUsableEvidence = hasUsableEvidenceForEmail_(company, evidenceSnippets, persona);
  const cleanHookRaw = normalizePersonaFactValue_(persona.personalizedHook, true);
  const cleanHook = (hasUsableEvidence && cleanHookRaw !== 'Not found') ? cleanHookRaw : '';

  return {
    'Campaign ID': campId,
    'Campaign Name': settings['Campaign Name'] || '',
    'Company ID': cId,
    'Company Name': cName,
    'Industry': company['Industry'] || '',
    'Persona ID': pId,
    'Name': persona.name || '',
    'Title': persona.title || '',
    'Persona Type': matchedType,
    'LinkedIn URL': persona.linkedinUrl || '',
    'Signal': persona.signal || '',
    'Signal Date': persona.signalDate || 'Unknown',
    'Evidence URL': persona.evidenceUrl || persona.linkedinUrl || '',
    'Buying Signal': titleCaseSignal_(persona.buyingSignal) || 'Active',
    'Verification Status': verificationStatus,
    'Confidence': titleCaseSignal_(persona.confidence) || 'High',
    'Persona Fit Score': fitScore,
    'Personalized Hook': cleanHook,
    'Review Status': reviewStatus,
    'Last Verified At': formatPersonaIsoTimestamp_(new Date(), spreadsheet),
    'Business Email': emailInfo.businessEmail || '',
    'Email Domain': emailInfo.emailDomain || '',
    'Email Source URL': emailInfo.emailSourceUrl || '',
    'Email Discovery Method': emailInfo.emailDiscoveryMethod || 'Pattern Match',
    'Email Verification Status': emailInfo.emailVerificationStatus || 'unverified',
    'Email Verification Date': emailInfo.emailVerificationDate || '',
    'Email Verification Provider': emailInfo.emailVerificationProvider || '',
    'Email Identity Confidence': emailInfo.emailIdentityConfidence || 'Medium',
    'Email Verification Notes': emailInfo.emailVerificationNotes || ''
  };
}

function makeEmailQueueRecord_(company, persona, companyScore, fitScore, citations, emailInfo, settings, suppressionRules, spreadsheet, evidenceSnippets) {
  const cName = String(company['Company name'] || company['Company Name'] || '').trim();
  const cId = String(company['Company ID'] || '').trim();
  const campId = settings['Campaign ID'] || company['Campaign ID'];
  const name = persona.name || '';
  const pId = persona.linkedinUrl || [name, cId || cName, campId].join('|');

  const signal = titleCaseSignal_(persona.buyingSignal) || 'Active';
  const priorityScore = computePersonaPriorityScore_(companyScore.score, fitScore, signal, settings);
  const tier = priorityScore >= 80 ? 'Tier 1' : priorityScore >= 60 ? 'Tier 2' : 'Tier 3';
  const todayIso = formatPersonaIsoDate_(new Date(), spreadsheet);

  const urls = (Array.isArray(citations) ? citations : [])
    .concat([persona.evidenceUrl || '', emailInfo.emailSourceUrl || ''])
    .map(sanitizeHttpUrl_).filter(Boolean);

  const email = String(emailInfo.businessEmail || '').trim().toLowerCase();
  const domain = String(emailInfo.emailDomain || '').trim().toLowerCase();
  const rules = suppressionRules || { domains: [], emails: [] };
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const verifierProv = String(emailInfo.emailVerificationProvider || settings['Email Verification Provider'] || 'Verifier').trim();

  let complianceStatus = 'Passed', suppressionCheck = 'Clear', humanApprovalStatus = 'Needs Review', sendStatus = 'Queued', sendError = '';
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    complianceStatus = 'Failed - Invalid Syntax'; suppressionCheck = 'Blocked: Bad Email Syntax';
    humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rolePrefixes.some(function(pre) { return email.indexOf(pre) === 0; })) {
    complianceStatus = 'Failed - Role Based'; suppressionCheck = 'Blocked: Role-Based Account';
    humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rules.emails && rules.emails.indexOf(email) >= 0) {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Email in Lists & Settings';
    humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rules.domains && rules.domains.indexOf(domain) >= 0) {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Domain in Lists & Settings';
    humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (emailInfo.emailVerificationStatus === 'invalid') {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Email in Lists & Settings';
    humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent';
    sendError = 'Blocked: ' + verifierProv + ' reported status is invalid';
  }

  const hasUsableEvidence = hasUsableEvidenceForEmail_(company, evidenceSnippets, persona);
  const cleanHookRaw = normalizePersonaFactValue_(persona.personalizedHook, true);
  const cleanHook = (hasUsableEvidence && cleanHookRaw !== 'Not found') ? cleanHookRaw : '';

  const genericEmail = buildGenericCampaignEmail1_(company, persona, settings);
  const fallbackSubject = genericEmail.subject;
  const fallbackBody = genericEmail.body;

  const rawCountry = String(emailInfo.country || company['Country'] || company['Headquarters'] || '').trim();
  const isMissingCountry = !rawCountry || /^(not found|unknown|n\/a|na|none)$/i.test(rawCountry);
  const countryVal = isMissingCountry ? 'Not found' : rawCountry;

  let jurisdiction = 'Unknown';
  if (!isMissingCountry) {
    if (/\b(canada|ontario|quebec|alberta|british columbia|manitoba|saskatchewan|nova scotia|new brunswick)\b/i.test(countryVal)) {
      jurisdiction = 'Canada (CASL)';
    } else if (/\b(united states|usa|u\.s\.|u\.s\.a\.|us)\b/i.test(countryVal)) {
      jurisdiction = 'USA (CAN-SPAM)';
    } else if (/\b(united kingdom|u\.k\.|uk|great britain|england|scotland|wales)\b/i.test(countryVal)) {
      jurisdiction = 'UK (UK GDPR / PECR)';
    } else if (/\b(germany|france|netherlands|sweden|norway|denmark|spain|italy|belgium|ireland|austria|finland|poland|switzerland|portugal|luxembourg|europe|eu)\b/i.test(countryVal)) {
      jurisdiction = 'EU (GDPR)';
    } else {
      jurisdiction = 'Other (' + countryVal + ')';
    }
  }

  const discoveryMethodRaw = String(emailInfo.emailDiscoveryMethod || '').trim();
  let provenanceLabel = 'Unknown';
  if (!email || /^not found$/i.test(discoveryMethodRaw)) {
    provenanceLabel = 'Unknown / Not Found';
  } else if (/publish|public|biography/i.test(discoveryMethodRaw)) {
    provenanceLabel = emailInfo.emailSourceUrl
      ? ('Public Web Source (' + discoveryMethodRaw + ')')
      : 'Public Web Source';
  } else if (/apollo|hunter|pdl|custom b2b|b2b/i.test(discoveryMethodRaw)) {
    provenanceLabel = 'B2B Database (' + discoveryMethodRaw + ')';
  } else if (/pattern/i.test(discoveryMethodRaw)) {
    provenanceLabel = 'Pattern Match (Corporate Domain)';
  } else if (discoveryMethodRaw) {
    provenanceLabel = 'Source: ' + discoveryMethodRaw;
  }

  return {
    'Campaign ID': campId,
    'Campaign Name': settings['Campaign Name'] || '',
    'Company ID': cId,
    'Company Name': cName,
    'Persona ID': pId,
    'Name': name,
    'Title': persona.title || '',
    'Business Email': emailInfo.businessEmail || '',
    'Company Opportunity Score': companyScore.score,
    'Persona Fit Score': fitScore,
    'Buying Signal': signal,
    'Priority Score': priorityScore,
    'Priority Tier': tier,
    'Priority Score Rationale': 'Company score ' + companyScore.score + ' | Persona fit ' + fitScore + ' | Signal ' + signal,
    'Draft Subject': (hasUsableEvidence && persona.draftSubject) ? persona.draftSubject : fallbackSubject,
    'Draft Email': (hasUsableEvidence && persona.draftEmail) ? persona.draftEmail : fallbackBody,
    'Evidence URLs': Array.from(new Set(urls)).slice(0, 3).join('\n'),
    'Review Status': complianceStatus === 'Passed' ? 'Needs Review' : 'Rejected',
    'Reviewer': '',
    'Reviewer Notes': suppressionCheck !== 'Clear' ? suppressionCheck : (sendError || ''),
    'Reviewed At': '',
    'Human Approval Status': humanApprovalStatus,
    'Approved By': '',
    'Approved At': '',
    'Send Status': sendStatus,
    'Sent At': '',
    'Send Error': sendError,
    'Country': countryVal,
    'Industry': company['Industry'] || '',
    'Company Opportunity': companyScore.label || 'High',
    'Persona Type': persona.personaType || 'Key Decision Maker',
    'LinkedIn URL': persona.linkedinUrl || '',
    'Email Domain': emailInfo.emailDomain || '',
    'Email Source URL': emailInfo.emailSourceUrl || '',
    'Email Discovery Method': emailInfo.emailDiscoveryMethod || 'Pattern Match',
    'Email Verification Status': emailInfo.emailVerificationStatus || 'unverified',
    'Email Verification Date': emailInfo.emailVerificationDate || '',
    'Email Verification Provider': emailInfo.emailVerificationProvider || '',
    'Email Identity Confidence': emailInfo.emailIdentityConfidence || 'Medium',
    'Email Verification Notes': emailInfo.emailVerificationNotes || '',
    'Queue Status': emailInfo.queueStatus || (complianceStatus === 'Passed' ? 'Ready for Review' : 'Email Verification Failed'),
    'Compliance Status': complianceStatus,
    'Suppression Check': suppressionCheck,
    'Date Added': todayIso,
    'Personalized Hook': cleanHook,
    'Dispatch Mode': String(settings['Email Sender Provider'] || 'Workspace Gmail (Drafts Only)').trim(),
    'Thread / Message ID': '',
    'Draft Created At': '',
    'Jurisdiction': jurisdiction,
    'Lawful Basis / Provenance': provenanceLabel,
    'Sequence Step': 0,
    'Sequence Status': complianceStatus === 'Passed' ? 'Draft Only (Awaiting Email 1)' : '',
    'Next Follow-Up Due': '',
    'Reply / Sequence Note': complianceStatus === 'Passed'
      ? 'Draft Email 1 first; sequence starts after manual send is synced.'
      : ('Blocked before Email 1: ' + (sendError || suppressionCheck))
  };
}

function recordPersonaGroundingEvidence_(spreadsheet, campaignId, company, persona, grounding, defaultQuery, searchContext) {
  const evidenceSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.evidence);
  if (!evidenceSheet) return;
  const evidenceUrl = sanitizeHttpUrl_(persona.evidenceUrl || '') || String(persona.linkedinUrl || '').trim() || sanitizeHttpUrl_(persona.emailSourceUrl || '');
  if (!evidenceUrl) return;

  const personaName = String(persona.name || '').trim(), companyName = String(company['Company name'] || company['Company Name'] || '').trim();
  const entityName = personaName ? (personaName + ' (' + companyName + ')') : companyName;
  const normUrl = normalizeSourceUrl_(evidenceUrl);
  const normLi = normalizeLinkedInUrl_(evidenceUrl);
  const isSearchVerified = Boolean(searchContext && searchContext.allVerifiedUrls && (searchContext.allVerifiedUrls[normUrl] || (normLi && searchContext.allVerifiedUrls[normLi])));
  const isGrounded = Boolean(isSearchVerified || (grounding && grounding.citationsByUrl && grounding.citationsByUrl[normUrl]));
  const conf = titleCaseSignal_(persona.confidence);
  const verificationScore = isGrounded ? 'High' : ((conf === 'High' || conf === 'Medium') ? 'Medium' : 'Unknown');
  const snippet = String(persona.signal || persona.personalizedHook || persona.buyingSignal || (persona.title + ' at ' + companyName)).trim();
  const sq = (grounding && grounding.searchQueries) || [];
  const sQuery = (searchContext && searchContext.allVerifiedUrls && (searchContext.allVerifiedUrls[normUrl] || (normLi && searchContext.allVerifiedUrls[normLi]))) || '';
  const nowIso = formatPersonaIsoTimestamp_(new Date(), spreadsheet);
  const evidenceRow = ['EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), campaignId, entityName, 'Persona', sq.length > 0 ? sq.join('; ') : (sQuery || defaultQuery || ('Persona search: ' + (persona.title || 'Leadership') + ' at ' + companyName)), evidenceUrl, snippet, verificationScore, nowIso];

  if (typeof savePreparedPersonaEvidenceRows_ === 'function') {
    try { savePreparedPersonaEvidenceRows_(campaignId, [evidenceRow]); return; } catch (e) {}
  }
  evidenceSheet.appendRow(evidenceRow);
}

function recordCompanyGroundingEvidence_(spreadsheet, campaignId, company, evItem, grounding, defaultQuery, searchContext) {
  const evidenceSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.evidence);
  if (!evidenceSheet || !evItem || !evItem.url) return;
  const evidenceUrl = sanitizeHttpUrl_(evItem.url);
  if (!evidenceUrl) return;

  const companyName = String(company['Company name'] || company['Company Name'] || '').trim();
  const normUrl = normalizeSourceUrl_(evidenceUrl);
  const isGrounded = Boolean((searchContext && searchContext.allVerifiedUrls && searchContext.allVerifiedUrls[normUrl]) || (grounding && grounding.citationsByUrl && grounding.citationsByUrl[normUrl]));
  const evConfLow = String(evItem.confidence || '').trim().toLowerCase();
  const verificationScore = isGrounded ? 'High' : (evConfLow === 'low' ? 'Low' : 'Medium');
  const sq = (grounding && grounding.searchQueries) || [];
  const sQuery = (searchContext && searchContext.allVerifiedUrls && searchContext.allVerifiedUrls[normUrl]) || '';
  const nowIso = formatPersonaIsoTimestamp_(new Date(), spreadsheet);
  const evidenceRow = ['EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), campaignId, companyName, 'Company', sq.length > 0 ? sq.join('; ') : (sQuery || defaultQuery || 'Deep company persona research'), evidenceUrl, String(evItem.claim || evItem.extracted_information || 'Account research trigger').trim(), verificationScore, nowIso];

  if (typeof savePreparedPersonaEvidenceRows_ === 'function') {
    try { savePreparedPersonaEvidenceRows_(campaignId, [evidenceRow]); return; } catch (e) {}
  }
  evidenceSheet.appendRow(evidenceRow);
}

function isStructurallyValidPersonaEntry_(entry) {
  if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return false;
  if (typeof entry.name !== 'string') return false;
  const cleanName = entry.name.trim();
  if (!cleanName) return false;
  if (/^(unknown|tbd|n\/a|na|none|null|undefined|placeholder|anonymous)$/i.test(cleanName)) return false;
  if (entry.title !== undefined && entry.title !== null && typeof entry.title !== 'string') return false;
  return true;
}

function sanitizePersonaCandidate_(rawPersona, company, aiResponse, grounding, searchContext, b2bDiscovery) {
  if (!rawPersona || typeof rawPersona !== 'object') {
    return { valid: false, strippedLinkedIn: false, reason: 'Invalid candidate object' };
  }
  const persona = Object.assign({}, rawPersona);
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const title = String(persona.title || '').trim();
  const name = String(persona.name || '').trim();

  if (!isValidRealPersonName_(name, title, companyName)) {
    return { valid: false, strippedLinkedIn: false, reason: 'Generic/placeholder or invalid person name "' + name + '"' };
  }
  const cleanEvidenceUrl = sanitizeHttpUrl_(persona.evidenceUrl || '');
  const cleanEmailSourceUrl = sanitizeHttpUrl_(persona.emailSourceUrl || '');
  const rawLi = String(persona.linkedinUrl || persona.linkedin || '').trim();
  const cleanLi = sanitizeVerifiedLinkedInUrl_(rawLi, name, companyName, aiResponse, grounding, cleanEvidenceUrl, cleanEmailSourceUrl, searchContext, b2bDiscovery);

  persona.name = name;
  persona.title = title || 'Executive Leader';
  persona.linkedinUrl = cleanLi;
  persona.evidenceUrl = cleanEvidenceUrl;
  persona.emailSourceUrl = cleanEmailSourceUrl;
  persona.personaType = persona.personaType || 'Key Decision Maker';
  persona.confidence = titleCaseSignal_(persona.confidence) || 'Medium';
  persona.buyingSignal = titleCaseSignal_(persona.buyingSignal) || 'Active';

  if (!cleanEvidenceUrl && !cleanLi && String(persona.verificationStatus || '').toLowerCase() === 'verified') {
    persona.verificationStatus = 'Needs Review';
  }
  return { valid: true, strippedLinkedIn: Boolean(rawLi && !cleanLi), persona: persona };
}

function extractGroundedLinkedInSignal_(aiResponse, grounding) {
  const raw = aiResponse && aiResponse.raw ? aiResponse.raw : null;
  const hasOpenAiWebSearch = Boolean(
    raw && Array.isArray(raw.output) && raw.output.some(function(item) {
      return item && item.type === 'web_search_call';
    })
  );
  const info = {
    usedGrounding: Boolean(
      (aiResponse && aiResponse.usedSearchGrounding) ||
      hasOpenAiWebSearch ||
      (aiResponse && Array.isArray(aiResponse.citations) && aiResponse.citations.length > 0)
    ),
    hasLinkedInChunk: false,
    literalLinkedInUrls: {}
  };
  ((aiResponse && aiResponse.citations) || []).forEach(function(u) {
    const low = String(u || '').toLowerCase();
    if (low.indexOf('linkedin.com') >= 0) {
      info.hasLinkedInChunk = true;
      if (low.indexOf('linkedin.com/in/') >= 0) info.literalLinkedInUrls[normalizeLinkedInUrl_(u)] = true;
    }
  });
  if (grounding && grounding.citationsByUrl) {
    Object.keys(grounding.citationsByUrl).forEach(function(u) {
      const low = String(u || '').toLowerCase();
      if (low.indexOf('linkedin.com') >= 0) {
        info.hasLinkedInChunk = true;
        if (low.indexOf('linkedin.com/in/') >= 0) info.literalLinkedInUrls[normalizeLinkedInUrl_(u)] = true;
      }
    });
  }
  const chunks = (raw && raw.candidates && raw.candidates[0] && raw.candidates[0].groundingMetadata && raw.candidates[0].groundingMetadata.groundingChunks) || [];
  chunks.forEach(function(chunk) {
    if (!chunk || !chunk.web) return;
    const uri = String(chunk.web.uri || '').toLowerCase(), title = String(chunk.web.title || '').toLowerCase();
    if (uri.indexOf('linkedin.com') >= 0 || title.indexOf('linkedin') >= 0) {
      info.hasLinkedInChunk = true;
      if (uri.indexOf('linkedin.com/in/') >= 0) info.literalLinkedInUrls[normalizeLinkedInUrl_(chunk.web.uri)] = true;
    }
  });
  return info;
}

function sanitizeVerifiedLinkedInUrl_(rawUrl, personaName, companyName, aiResponse, grounding, evidenceUrl, emailSourceUrl, searchContext, b2bDiscovery) {
  let clean = String(rawUrl || '').trim();
  if (!clean || /\s|\.\.\.|[<>{}\[\]]/.test(clean)) return '';
  if (/^(?:www\.|[a-z]{2}\.)?linkedin\.com\//i.test(clean)) clean = 'https://' + clean;
  clean = clean.split('?')[0].split('#')[0].replace(/\/+$/, '');

  const match = clean.match(/^https?:\/\/(?:[a-z0-9-]+\.)?linkedin\.com\/in\/([a-z0-9][a-z0-9\-_%]{1,98}[a-z0-9])(?:\/[a-z]{2}(?:_[a-z]{2}|-[a-z]{2})?)?$/i);
  if (!match || !match[1]) return '';

  const canonicalUrl = 'https://www.linkedin.com/in/' + match[1];
  let decodedSlug = match[1].toLowerCase();
  try { decodedSlug = decodeURIComponent(decodedSlug).toLowerCase(); } catch (e) {}

  if (/first-last|firstname|lastname|john-doe|jane-doe|your-name|example|placeholder|unknown|profile-url|linkedin-url|username|user-name|test-user/i.test(decodedSlug)) return '';

  const honorifics = { 'dr': true, 'mr': true, 'mrs': true, 'ms': true, 'mx': true, 'prof': true, 'jr': true, 'sr': true, 'ii': true, 'iii': true, 'iv': true };
  const nameTokens = stripDiacriticsAndPunct_(personaName || '').replace(/[^a-z0-9\s-]/g, ' ').split(/[\s-]+/).filter(function(t) { return t && !honorifics[t]; });
  let decodedAsciiSlug = decodedSlug;
  try { decodedAsciiSlug = decodedSlug.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); } catch (e) {}

  let hasNameOverlap = nameTokens.some(function(tok) { return tok.length >= 3 && decodedAsciiSlug.indexOf(tok) >= 0; });
  if (!hasNameOverlap && nameTokens.length >= 2) {
    const f = nameTokens[0], l = nameTokens[nameTokens.length - 1];
    if (((f[0] + l).length >= 4 && decodedAsciiSlug.indexOf(f[0] + l) >= 0) || ((f + l[0]).length >= 4 && decodedAsciiSlug.indexOf(f + l[0]) >= 0)) hasNameOverlap = true;
  }

  const roleWords = { 'vp': true, 'svp': true, 'evp': true, 'vice': true, 'president': true, 'procurement': true, 'purchasing': true, 'supply': true, 'chain': true, 'sustainability': true, 'esg': true, 'director': true, 'leader': true, 'lead': true, 'manager': true, 'officer': true, 'chief': true, 'head': true, 'coordinator': true, 'buyer': true, 'evaluator': true, 'compliance': true, 'operations': true };
  if (decodedAsciiSlug.split(/[^a-z0-9]+/).some(function(st) { return Boolean(roleWords[st]); }) && !hasNameOverlap) return '';

  const compStem = normalizePersonaCompanyName_(companyName || '').replace(/\s+/g, '');
  if (compStem && compStem.length >= 4 && decodedAsciiSlug.replace(/[^a-z0-9]/g, '').indexOf(compStem) >= 0 && !hasNameOverlap) return '';

  const normCanonical = normalizeLinkedInUrl_(canonicalUrl);
  const liSignal = extractGroundedLinkedInSignal_(aiResponse, grounding);
  const preVerified = Boolean(
    (searchContext && searchContext.verifiedLinkedInUrls && searchContext.verifiedLinkedInUrls[normCanonical]) ||
    (b2bDiscovery && b2bDiscovery.verifiedLinkedInUrls && b2bDiscovery.verifiedLinkedInUrls[normCanonical]) ||
    liSignal.literalLinkedInUrls[normCanonical] ||
    (evidenceUrl && normalizeLinkedInUrl_(evidenceUrl) === normCanonical) ||
    (emailSourceUrl && normalizeLinkedInUrl_(emailSourceUrl) === normCanonical)
  );
  if (preVerified) return canonicalUrl;
  if (!hasNameOverlap || !liSignal.usedGrounding || !liSignal.hasLinkedInChunk) return '';
  return canonicalUrl;
}

function resolveValidatedCellValue_(sheet, headers, headerName, preferredCandidates, validationCache) {
  const fallback = preferredCandidates[0] || '';
  if (!sheet || !Array.isArray(headers)) return fallback;
  const colIdx = headers.indexOf(headerName);
  if (colIdx < 0) return fallback;

  const cacheKey = sheet.getName() + '|' + headerName;
  if (!validationCache[cacheKey]) {
    let allowed = [];
    try {
      const rule = sheet.getRange(2, colIdx + 1).getDataValidation();
      if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
        const values = rule.getCriteriaValues()[0];
        if (Array.isArray(values)) allowed = values.map(function(v) { return String(v); });
      }
    } catch (e) {}
    validationCache[cacheKey] = allowed;
  }

  const allowedValues = validationCache[cacheKey];
  if (!allowedValues || !allowedValues.length) return fallback;
  for (let i = 0; i < preferredCandidates.length; i++) {
    const cand = String(preferredCandidates[i] || '').trim().toLowerCase();
    const match = allowedValues.find(function(v) { return v.trim().toLowerCase() === cand; });
    if (match) return match;
  }
  return allowedValues[0];
}

function resolveCampaignEmailCta_(settings, company) {
  const rawCta = String((settings && settings['Email CTA']) || '').trim();
  if (!rawCta) return '';
  const cName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const ind = String((company && company['Industry']) || '').trim();
  const cleanInd = (ind && !/^(not found|unknown|n\/a|na|none)$/i.test(ind)) ? ind : 'peer';
  return rawCta
    .replace(/\{\{\s*company\s*\}\}/gi, cName || 'your team')
    .replace(/\{\{\s*industry\s*\}\}/gi, cleanInd)
    .replace(/\s+/g, ' ')
    .trim();
}

function buildPersonaMapperPrompt_(company, settings, evidenceSnippets, searchContext, domainStats, b2bDiscovery, useAiWebSearch, promptOptions) {
  const skipCompanyScoring = Boolean(promptOptions && promptOptions.skipCompanyScoring);
  const clientOwner = settings['Department'];
  const senderName = settings['Sender Name'] || settings['senderName'] || 'Alex Mercer';
  const senderTitle = settings['Sender Title'] || settings['senderTitle'] || 'Solutions Consultant';
  const senderCompany = settings['Sender Company'] || settings['senderCompany'] || 'Growth Target';
  const customNeeds = settings['Custom Business Needs'] || settings['Campaign Focus'] || settings['Notes'] || 'operational scalability and automated compliance';
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const domainHintText = (domainStats && companyDomain) ? formatDomainPatternHint_(domainStats, companyDomain) : '';
  const snippetsText = Array.isArray(evidenceSnippets)
    ? (evidenceSnippets.length > 0 ? evidenceSnippets.slice(0, 8).join('\n') : 'No prior company research snippets recorded yet.')
    : (String(evidenceSnippets || '').trim() || 'No prior company research snippets recorded yet.');

  const fitWeights = (typeof resolveSharedCompanyFitWeights_ === 'function')
    ? resolveSharedCompanyFitWeights_(settings)
    : { bn: configuredNumber_(settings, 'Weight Business Need Fit', 60), icp: configuredNumber_(settings, 'Weight ICP Fit', 40) };

  const parts = [
    'Act as the Senior B2B Account Researcher, Executive Persona Mapper, and Outbound Email Copywriter.',
    'Research ONLY the single existing company supplied below. Do not invent or discover other companies.',
    '',
    'OPERATIONAL CONTEXT & SENDER IDENTITY:',
    '• Client / Account Owner: ' + clientOwner,
    '• Sender: ' + senderName + ' (' + senderTitle + ' at ' + senderCompany + ')',
    '• Manual Business Needs & Triggers: ' + customNeeds,
    '• Campaign Focus: ' + (settings['Campaign Focus'] || customNeeds),
    '• Research Depth: ' + (settings['Research Depth'] || 'Deep Persona') + ' | Target Titles: ' + (settings['Persona Titles'] || 'VP, Director, Head of Department, Chief Officer'),
    '',
    'EXISTING CITED RESEARCH EVIDENCE (HANDED DOWN FROM STEP 1):',
    snippetsText
  ];

  if (domainHintText) parts.push('', 'HISTORICAL DOMAIN EMAIL PATTERN MEMORY:', domainHintText);
  if (searchContext && searchContext.hasResults && searchContext.promptSection) {
    parts.push('', 'LIVE GOOGLE SEARCH CANDIDATES (' + String(searchContext.provider || 'SEARCH API').toUpperCase() + '):', searchContext.promptSection,
      'NOTE: Prioritize current employees from these results (skip anyone marked Former or at another firm). Copy verified linkedinUrl/evidenceUrl verbatim and adopt any @domain email format.');
  }
  if (b2bDiscovery && b2bDiscovery.promptSection) parts.push('', 'B2B CONTACT DATABASE SIGNALS:', b2bDiscovery.promptSection);
  if (useAiWebSearch === false) {
    parts.push('', 'HANDOFF RULE: Evaluate, score, and draft outreach strictly from the verified Search API / B2B Database candidates and evidence supplied above without inventing unverified profiles.');
  }

  const skipMetaCols = {
    'Campaign ID': true, 'Campaign Name': true, 'Discovery Method': true, 'Discovery Date': true,
    'Status': true, 'Persona Mapping Status': true, 'Evidence Checked Date': true,
    'Verification Status': true, 'Human Review Status': true, 'Last Enriched At': true,
    'Company Score Rationale': true, 'Evidence URLs': true
  };
  const compactCompany = {};
  Object.keys(company || {}).forEach(function(k) {
    if (skipCompanyScoring && skipMetaCols[k]) return;
    const rawV = company[k];
    if (rawV === '' || rawV === null || rawV === undefined) return;
    const strV = String(rawV).trim();
    if (skipCompanyScoring && (strV === 'N/A' || strV === 'Not found' || strV === 'Unknown')) return;
    compactCompany[k] = rawV;
  });

  const companySchemaJson = skipCompanyScoring
    ? '{}'
    : ('{"country":"Verified City, Country or Not found","industry":"Verified Industry or Not found","companySize":"Verified headcount or Not found","businessTriggers":"Company-specific evidence matching Manual Business Needs & Triggers or Not found","businessNeedFitScore":85,"icpFitScore":90,"isDirectCompetitor":false,"companyOpportunity":"High|Medium|Low or concise evidence-backed angle","scoreRationale":"Evidence-backed rationale","evidence":[{"url":"","claim":"","confidence":"High|Medium|Low"}]}');

  const resolvedPromptCta = resolveCampaignEmailCta_(settings, company);
  const ctaRuleLine = resolvedPromptCta
    ? ('   - Close Email 1 naturally with this Campaign CTA: "' + resolvedPromptCta + '" (adapt flow slightly if needed without changing the ask).')
    : ('   - Close Email 1 with a low-friction, role-appropriate CTA (e.g., 1-page example for Economic Buyer, brief workflow overview for Key Decision Maker, or reporting-fit comparison for Technical Evaluator).');

  parts.push(
    '', 'COMPANY PROFILE UNDER RESEARCH:', JSON.stringify(compactCompany), '',
    'STRICT RULES:',
    '1. Identify up to ' + Math.max(1, Math.min(5, Number(settings['Personas Per Company']) || 2)) + ' real named human decision-makers with FULL first AND FULL last names (at least 2 letters each).',
    '2. NEVER use job titles, placeholders, or abbreviated initial names (never "Liv C.", "John S.", "M. Smith", "VP Procurement", "Unknown", etc.) as "name". Skip abbreviated LinkedIn profiles and select candidates with full names instead.',
    '3. NEVER invent "linkedinUrl" or output bare linkedin.com / /search/ URLs; set "" if unverified.',
    '4. Match proven domain patterns or "@domain" clues; set emailDiscoveryMethod to "Published", "Public biography", "Pattern Match", or "Not Found".',
    '5. OUTREACH SEQUENCE SKILL — EMAIL 1 DRAFTING (DRAFT-ONLY, UNDER 140 WORDS):',
    '   - Email 1 is always drafted for human review (never auto-sent). Adapt Subject, Body, and CTA to the prospect\'s customer profile (Title, Persona Type, Industry, Company Size) and sender identity (' + senderName + ', ' + senderTitle + ' | ' + senderCompany + ').',
    '   - PATH A (When usable cited company evidence OR verified persona signal+URL exists): Cite ONLY the verified fact/signal naturally in "personalizedHook", "draftSubject", and "draftEmail" (no "I saw on your website URL" phrasing).',
    '   - PATH B (When NO usable company-specific evidence or grounded persona signal exists): Do NOT guess or invent company triggers! Set "personalizedHook": "" and write a clean, honest generic campaign email grounded strictly in Manual Business Needs & Triggers, Campaign Focus, and the prospect\'s job role/known industry.',
    ctaRuleLine,
    '6. COPY CLEANLINESS: Strictly exclude missing/sentinel values ("Not found", "Unknown", "N/A") and template placeholders ([Name], [Company]) from "personalizedHook", "draftSubject", and "draftEmail".',
    '7. FIT SCORING: Score "functionalRelevance" high (85-95) whenever a candidate closely matches Target Titles (including requested Manager/Head/Director/VP roles); score "recentActivity" neutrally (50-65) if LinkedIn shows no recent posts.'
  );

  if (skipCompanyScoring) {
    parts.push('8. COMPANY ALREADY ENRICHED IN STEP 1: Set "company": {} (do not re-generate or re-score company fields) and focus entirely on finding real decision-makers and drafting Email 1 per the Outreach Sequence Skill.');
  } else {
    parts.push('8. COMPANY SCORING & FACT EXTRACTION (WEIGHTS: Business Need ' + fitWeights.bn + '% + ICP ' + fitWeights.icp + '%): Output ONLY company-specific facts backed by verified sources, search snippets, or B2B data ("Not found" if absent). Provide independent 0-100 "businessNeedFitScore" (0-35 if no company-specific evidence supports a match) and "icpFitScore" plus "isDirectCompetitor".');
  }

  parts.push(
    '',
    'Return ONLY valid JSON:',
    '{"company":' + companySchemaJson + ',',
    '"personas":[{"name":"Real First Last","title":"Exact Title","personaType":"Economic Buyer|Key Decision Maker|Technical Evaluator","linkedinUrl":"","signal":"","signalDate":"YYYY-MM-DD or Unknown","evidenceUrl":"","buyingSignal":"Active|Relevant|Emerging","verificationStatus":"Verified","confidence":"High|Medium|Low","fitDimensions":{"decisionAuthority":85,"functionalRelevance":90,"opportunityConnection":85,"recentActivity":50,"evidenceQuality":85},"personalizedHook":"","draftSubject":"","draftEmail":"","businessEmail":"","emailDomain":"","emailSourceUrl":"","emailDiscoveryMethod":"Published|Public biography|Pattern Match|Not Found","emailIdentityConfidence":"High|Medium|Low"}]}'
  );
  return parts.join('\n');
}

function parsePersonaStandaloneJson_(rawText) {
  let clean = String(rawText || '').trim();
  if (!clean) return null;
  const fence = clean.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fence && fence[1]) clean = fence[1].trim();
  try {
    return JSON.parse(clean);
  } catch (e) {
    const firstBrace = clean.indexOf('{');
    const lastBrace = clean.lastIndexOf('}');
    const firstBracket = clean.indexOf('[');
    const lastBracket = clean.lastIndexOf(']');
    const slices = [];
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      slices.push({ idx: firstBrace, str: clean.slice(firstBrace, lastBrace + 1) });
    }
    if (firstBracket >= 0 && lastBracket > firstBracket) {
      slices.push({ idx: firstBracket, str: clean.slice(firstBracket, lastBracket + 1) });
    }
    slices.sort(function(a, b) { return a.idx - b.idx; });
    for (let i = 0; i < slices.length; i++) {
      try {
        return JSON.parse(slices[i].str);
      } catch (nestedErr) {}
    }
    return null;
  }
}

function executeAiCall_(options) {
  if (typeof callAI === 'function') return callAI(options);
  const provider = String(options.provider || 'GEMINI').toUpperCase();
  if (provider === 'OPENAI' && typeof requestOpenAIChatCompletion_ === 'function') {
    const rawOpenAi = requestOpenAIChatCompletion_(options);
    const text = (rawOpenAi && rawOpenAi.choices && rawOpenAi.choices[0] && rawOpenAi.choices[0].message) ? rawOpenAi.choices[0].message.content : '{}';
    return { text: text, json: parsePersonaStandaloneJson_(text), citations: [], raw: rawOpenAi };
  }
  if (provider === 'GEMINI' && typeof callGemini_ === 'function') return callGemini_(options);
  throw new Error('Universal callAI() router is not defined in AIProvider.js.');
}

// ============================================================================
// 6. MANUAL QUEUE ACTIONS & SUPPRESSION SYNC
// ============================================================================

function tryDeleteInvalidatedLocalGmailDraft_(clientName, dispatchMode, threadOrDraftId, targetEmail) {
  const modeLow = String(dispatchMode || '').toLowerCase();
  const isLocalGmail = isPersonaLocalAgencyClient_(clientName) &&
    (!modeLow || modeLow.indexOf('gmail') >= 0 || modeLow.indexOf('google workspace') >= 0 || modeLow.indexOf('draft') >= 0) &&
    modeLow.indexOf('microsoft') < 0 && modeLow.indexOf('m365') < 0 && modeLow.indexOf('smartlead') < 0 && modeLow.indexOf('instantly') < 0;

  if (!isLocalGmail) return { deleted: false, note: '' };

  try {
    const cleanId = String(threadOrDraftId || '').trim();
    if (cleanId) {
      try {
        const directDraft = GmailApp.getDraft(cleanId);
        if (directDraft) {
          directDraft.deleteDraft();
          return { deleted: true, note: 'Staged Gmail draft deleted automatically.' };
        }
      } catch (idErr) {}
    }

    const emailLow = String(targetEmail || '').trim().toLowerCase();
    if (emailLow) {
      const drafts = GmailApp.getDrafts();
      for (let i = 0; i < drafts.length; i++) {
        const msg = drafts[i].getMessage();
        if (msg && String(msg.getTo() || '').toLowerCase().indexOf(emailLow) >= 0) {
          drafts[i].deleteDraft();
          return { deleted: true, note: 'Staged Gmail draft deleted automatically.' };
        }
      }
    }
  } catch (e) {
    Logger.log('Gmail draft delete notice for ' + targetEmail + ': ' + e.message);
  }
  return { deleted: false, note: '' };
}

/**
 * Shared email verification worker used by both verifySelectedProspectEmails() (Sheets UI)
 * and verifyProspectEmailsByIds() (Growth Signal Web App).
 */
function executeProspectEmailVerification_(ss, qSheet, targetRows, headers, allRows, settingsCache, uniqueCampaignIds, fallbackActiveCid) {
  const normHeaders = headers.map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
  function colIdx(candidates) {
    for (let i = 0; i < candidates.length; i++) {
      const idx = headers.indexOf(candidates[i]);
      if (idx >= 0) return idx;
      const nIdx = normHeaders.indexOf(String(candidates[i]).toUpperCase().replace(/[^A-Z0-9]/g, ''));
      if (nIdx >= 0) return nIdx;
    }
    return -1;
  }

  const campCol = colIdx(['Campaign ID']), compIdCol = colIdx(['Company ID']), compNameCol = colIdx(['Company Name']);
  const personaIdCol = colIdx(['Persona ID']), nameCol = colIdx(['Name', 'Persona Name']), emailCol = colIdx(['Business Email', 'Email']);
  const domainCol = colIdx(['Email Domain']), reviewCol = colIdx(['Review Status']), reviewerNotesCol = colIdx(['Reviewer Notes']);
  const approvalCol = colIdx(['Human Approval Status']), sendStatusCol = colIdx(['Send Status']), sendErrorCol = colIdx(['Send Error', 'Last Error']);
  const verifStatusCol = colIdx(['Email Verification Status']), verifDateCol = colIdx(['Email Verification Date']);
  const verifProvCol = colIdx(['Email Verification Provider']), verifNotesCol = colIdx(['Email Verification Notes']);
  const queueStatusCol = colIdx(['Queue Status']), complianceCol = colIdx(['Compliance Status']), suppressionCol = colIdx(['Suppression Check']);
  const dispatchModeCol = colIdx(['Dispatch Mode']), threadIdCol = colIdx(['Thread / Message ID']);

  const primarySettings = settingsCache[uniqueCampaignIds[0]] || {};
  const primaryProvider = String(primarySettings['Email Verification Provider'] || 'ZeroBounce').trim();

  const suppressionRulesByClient = {};
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const todayIso = formatPersonaIsoDate_(new Date(), ss);

  let validCount = 0, softWarnCount = 0, invalidCount = 0, rescuedCount = 0, errorCount = 0, verifiedCount = 0, draftsAutoDeletedCount = 0;
  let budgetAbortMsg = '', pausedForTimeBudget = false;
  const verifStartMs = Date.now();
  const invalidEmailsToSuppress = [], staleDraftWarnings = [], personaSyncUpdates = [], checkedCampaignClients = {};
  const runtimeState = { spreadsheet: ss, verifierExhausted: false, warnings: [], warnedServices: {} };

  for (let tIdx = 0; tIdx < targetRows.length; tIdx++) {
    if (tIdx > 0 && (Date.now() - verifStartMs) > PERSONA_BATCH_MAX_RUNTIME_MS_) {
      pausedForTimeBudget = true;
      break;
    }

    const rowNum = targetRows[tIdx];
    const row = allRows[rowNum - 2] || [];
    const cid = (campCol >= 0 ? String(row[campCol] || '').trim() : '') || fallbackActiveCid;
    const settings = settingsCache[cid];
    const clientName = settings['Department'];
    checkedCampaignClients[cid] = clientName;

    if (!suppressionRulesByClient[clientName]) suppressionRulesByClient[clientName] = loadSuppressionRulesFromSettings_(ss, clientName);
    const suppressionRules = suppressionRulesByClient[clientName];

    const rawEmail = String(row[emailCol] || '').trim().toLowerCase();
    const compId = compIdCol >= 0 ? String(row[compIdCol] || '').trim() : '';
    const compName = compNameCol >= 0 ? String(row[compNameCol] || '').trim() : '';
    const personaId = personaIdCol >= 0 ? String(row[personaIdCol] || '').trim() : '';
    const leadName = nameCol >= 0 ? String(row[nameCol] || '').trim() : '';

    const currReview = reviewCol >= 0 ? String(row[reviewCol] || '').trim() : '';
    const currReviewerNotes = reviewerNotesCol >= 0 ? String(row[reviewerNotesCol] || '').trim() : '';
    const currApproval = approvalCol >= 0 ? String(row[approvalCol] || '').trim() : '';
    const currSendStatus = sendStatusCol >= 0 ? String(row[sendStatusCol] || '').trim() : '';
    const currSendError = sendErrorCol >= 0 ? String(row[sendErrorCol] || '').trim() : '';
    const currCompliance = complianceCol >= 0 ? String(row[complianceCol] || '').trim() : '';
    const currSuppression = suppressionCol >= 0 ? String(row[suppressionCol] || '').trim() : '';
    const currDispatchMode = dispatchModeCol >= 0 ? String(row[dispatchModeCol] || '').trim() : '';
    const currThreadId = threadIdCol >= 0 ? String(row[threadIdCol] || '').trim() : '';

    const currSendLow = currSendStatus.toLowerCase();
    const hadStagedDraft = (currSendLow === 'draft created' || currSendLow === 'draft created in gmail');
    const isAlreadyDispatched = (currSendLow === 'sent' || currSendLow === 'pushed to sequencer');

    const atIdx = rawEmail.lastIndexOf('@');
    const domain = atIdx > 0 ? rawEmail.slice(atIdx + 1) : '';
    const isValidSyntax = Boolean(domain && /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(rawEmail));
    const isPersonal = Boolean(domain && isPersonalEmailDomain_(domain));
    const isRoleEmail = Boolean(rawEmail && rolePrefixes.some(function(pre) { return rawEmail.indexOf(pre) === 0; }));
    const isSuppressedEmail = Boolean(rawEmail && suppressionRules.emails && suppressionRules.emails.indexOf(rawEmail) >= 0);
    const isSuppressedDomain = Boolean(domain && suppressionRules.domains && suppressionRules.domains.indexOf(domain) >= 0);

    let normStatus = 'unverified', providerUsed = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
    let notesText = '', isApiError = false, blockedByGuardType = '';

    if (!rawEmail || !isValidSyntax || isPersonal) {
      normStatus = 'invalid';
      blockedByGuardType = 'syntax';
      notesText = !rawEmail ? 'Missing Business Email.' : (isPersonal ? 'Personal domain rejected; business email required.' : 'Email syntax invalid.');
    } else if (isRoleEmail) {
      normStatus = 'unverified';
      blockedByGuardType = 'role';
      notesText = 'Skipped verification: role-based email blocked by Suppression Guard.';
    } else if (isSuppressedEmail || isSuppressedDomain) {
      normStatus = 'invalid';
      blockedByGuardType = 'suppression';
      notesText = isSuppressedEmail ? 'Skipped verification: email is on active suppression list.' : 'Skipped verification: domain is on active suppression list.';
    } else {
      try {
        const verif = callConfiguredEmailVerifier_(rawEmail, settings, ss, runtimeState);
        providerUsed = verif.provider || providerUsed;
        normStatus = normalizeEmailVerificationStatus_(verif.configured ? verif.status : 'unverified');
        notesText = verif.notes || '';
        const nLow = notesText.toLowerCase();
        if ((!verif.configured || nLow.indexOf('verification request error') >= 0 || nLow.indexOf('bypassed') >= 0 || nLow.indexOf(' status ') >= 0 || nLow.indexOf(' http ') >= 0 || verif.outOfCredits) && normStatus === 'unverified') {
          isApiError = true;
        }
      } catch (verifErr) {
        const vErrMsg = String(verifErr && verifErr.message ? verifErr.message : verifErr);
        if (vErrMsg.indexOf('RUNAWAY LOOP ABORTED') >= 0) {
          budgetAbortMsg = vErrMsg;
          break;
        }
        throw verifErr;
      }
    }

    verifiedCount++;
    if (domainCol >= 0 && domain) qSheet.getRange(rowNum, domainCol + 1).setValue(domain);
    qSheet.getRange(rowNum, verifStatusCol + 1).setValue(normStatus);
    if (verifDateCol >= 0) qSheet.getRange(rowNum, verifDateCol + 1).setNumberFormat('yyyy-mm-dd').setValue(todayIso);
    if (verifProvCol >= 0 && providerUsed) qSheet.getRange(rowNum, verifProvCol + 1).setValue(providerUsed);

    if (isApiError) {
      errorCount++;
      if (verifNotesCol >= 0) qSheet.getRange(rowNum, verifNotesCol + 1).setValue(notesText);
    } else if (blockedByGuardType || normStatus === 'invalid') {
      invalidCount++;
      if (verifNotesCol >= 0) qSheet.getRange(rowNum, verifNotesCol + 1).setValue(notesText);
      if (queueStatusCol >= 0) qSheet.getRange(rowNum, queueStatusCol + 1).setValue('Email Verification Failed');

      const isPilot = cid.toUpperCase().indexOf('PILOT-') === 0;
      if (blockedByGuardType === 'role') {
        if (complianceCol >= 0) qSheet.getRange(rowNum, complianceCol + 1).setValue('Failed - Role Based');
        if (suppressionCol >= 0) qSheet.getRange(rowNum, suppressionCol + 1).setValue('Blocked: Role-Based Account');
      } else if (blockedByGuardType === 'suppression') {
        if (complianceCol >= 0) qSheet.getRange(rowNum, complianceCol + 1).setValue('Failed - Suppressed');
        if (suppressionCol >= 0) qSheet.getRange(rowNum, suppressionCol + 1).setValue(isSuppressedEmail ? 'Blocked: Email in Lists & Settings' : 'Blocked: Domain in Lists & Settings');
      } else if (isValidSyntax && !isPersonal && !isPilot) {
        invalidEmailsToSuppress.push({ email: rawEmail, scope: 'Global', reason: 'Manual verification: ' + (notesText || providerUsed + ' invalid') });
        if (complianceCol >= 0) qSheet.getRange(rowNum, complianceCol + 1).setValue('Failed - Suppressed');
        if (suppressionCol >= 0) qSheet.getRange(rowNum, suppressionCol + 1).setValue('Blocked: Email in Lists & Settings');
      } else {
        if (complianceCol >= 0) qSheet.getRange(rowNum, complianceCol + 1).setValue('Failed - Invalid Syntax');
        if (suppressionCol >= 0) qSheet.getRange(rowNum, suppressionCol + 1).setValue('Blocked: Bad Email Syntax');
      }

      if (!isAlreadyDispatched) {
        if (reviewCol >= 0) qSheet.getRange(rowNum, reviewCol + 1).setValue('Rejected');
        if (approvalCol >= 0) qSheet.getRange(rowNum, approvalCol + 1).setValue('Rejected (Suppression Guard)');
        if (sendStatusCol >= 0) qSheet.getRange(rowNum, sendStatusCol + 1).setValue('Suppressed - Not Sent');
      }

      let draftSuffix = '';
      if (hadStagedDraft) {
        const delRes = tryDeleteInvalidatedLocalGmailDraft_(clientName, currDispatchMode, currThreadId, rawEmail);
        if (delRes.deleted) {
          draftsAutoDeletedCount++;
          draftSuffix = ' — ' + delRes.note;
          if (threadIdCol >= 0) qSheet.getRange(rowNum, threadIdCol + 1).setValue('');
        } else {
          draftSuffix = ' — DELETE staged draft from mailbox!';
          staleDraftWarnings.push('• Row ' + rowNum + ' (' + rawEmail + ')');
        }
      }
      if (sendErrorCol >= 0) {
        qSheet.getRange(rowNum, sendErrorCol + 1).setValue((blockedByGuardType ? notesText : ('Blocked: ' + providerUsed + ' reported status is invalid')) + draftSuffix);
      }

      personaSyncUpdates.push({
        campaignId: cid, companyId: compId, companyName: compName, personaId: personaId,
        email: rawEmail, domain: domain, name: leadName, status: normStatus, date: todayIso,
        provider: providerUsed, notes: notesText, rejectPersona: true, unblockPersona: false
      });
    } else if (normStatus === 'unverified') {
      errorCount++;
      if (verifNotesCol >= 0) qSheet.getRange(rowNum, verifNotesCol + 1).setValue(notesText || (providerUsed + ': unverified'));
      personaSyncUpdates.push({
        campaignId: cid, companyId: compId, companyName: compName, personaId: personaId,
        email: rawEmail, domain: domain, name: leadName, status: normStatus, date: todayIso,
        provider: providerUsed, notes: notesText, rejectPersona: false, unblockPersona: false
      });
    } else {
      const isSoftWarn = (normStatus === 'catch-all' || normStatus === 'risky');
      if (isSoftWarn) {
        softWarnCount++;
        notesText = 'Soft Warning: Server status is ' + normStatus + (notesText ? (' (' + notesText + ')') : '') + '.';
      } else {
        validCount++;
        notesText = notesText || (providerUsed + ': valid');
      }

      if (verifNotesCol >= 0) qSheet.getRange(rowNum, verifNotesCol + 1).setValue(notesText);
      if (queueStatusCol >= 0) {
        const qCurr = String(row[queueStatusCol] || '').trim();
        if (!qCurr || qCurr === 'Email Verification Failed' || qCurr === 'Email Research Required' || qCurr === 'Email Verification Required' || qCurr === 'Rejected') {
          qSheet.getRange(rowNum, queueStatusCol + 1).setValue('Ready for Review');
        }
      }

      const wasBlocked = (
        currReview.toLowerCase() === 'rejected' ||
        currApproval.toLowerCase().indexOf('rejected') >= 0 ||
        currApproval.toLowerCase().indexOf('suppression') >= 0 ||
        currSendLow === 'suppressed - not sent' ||
        currCompliance.toLowerCase().indexOf('failed') >= 0 ||
        currSuppression.toLowerCase().indexOf('blocked') >= 0
      );

      if (complianceCol >= 0) qSheet.getRange(rowNum, complianceCol + 1).setValue('Passed');
      if (suppressionCol >= 0) qSheet.getRange(rowNum, suppressionCol + 1).setValue('Clear');

      if (!isAlreadyDispatched) {
        if (reviewCol >= 0 && (!currReview || currReview.toLowerCase() === 'rejected')) qSheet.getRange(rowNum, reviewCol + 1).setValue('Needs Review');
        if (approvalCol >= 0 && (!currApproval || currApproval.toLowerCase() === 'pending review' || currApproval.toLowerCase().indexOf('rejected') >= 0 || currApproval.toLowerCase().indexOf('suppression') >= 0)) {
          qSheet.getRange(rowNum, approvalCol + 1).setValue('Needs Review');
        }
        if (sendStatusCol >= 0 && (!currSendStatus || currSendLow === 'suppressed - not sent' || currSendLow === 'draft failed')) {
          qSheet.getRange(rowNum, sendStatusCol + 1).setValue('Queued');
        }
      }

      if (reviewerNotesCol >= 0 && currReviewerNotes && /(blocked:|suppression|invalid)/i.test(currReviewerNotes)) qSheet.getRange(rowNum, reviewerNotesCol + 1).setValue('');
      if (sendErrorCol >= 0 && currSendError && /(blocked:|suppression|invalid|verification expired|verification required)/i.test(currSendError)) qSheet.getRange(rowNum, sendErrorCol + 1).setValue('');
      if (wasBlocked) rescuedCount++;

      personaSyncUpdates.push({
        campaignId: cid, companyId: compId, companyName: compName, personaId: personaId,
        email: rawEmail, domain: domain, name: leadName, status: normStatus, date: todayIso,
        provider: providerUsed, notes: notesText, rejectPersona: false, unblockPersona: true
      });
    }
  }

  if (invalidEmailsToSuppress.length > 0) suppressInvalidVerifiedEmails_(ss, invalidEmailsToSuppress);
  syncVerifiedEmailToPersonaLeads_(ss, personaSyncUpdates);

  Object.keys(checkedCampaignClients).forEach(function(cid) {
    if (typeof checkVerifierBalanceAndAlert_ === 'function') checkVerifierBalanceAndAlert_(cid, checkedCampaignClients[cid]);
  });
  if (typeof updateDashboardForActiveCampaign === 'function' && typeof getStudioActiveCampaignId_ === 'function') {
    try { updateDashboardForActiveCampaign(getStudioActiveCampaignId_()); } catch (e) {}
  }

  SpreadsheetApp.flush();

  if (budgetAbortMsg) {
    const partialMsg = budgetAbortMsg + '\n\nCompleted before cap stop: Valid: ' + validCount + ', Soft Warning: ' + softWarnCount + ', Invalid: ' + invalidCount + '.';
    return {
      success: false,
      stoppedByBudgetCap: true,
      verifiedCount: verifiedCount,
      totalSelected: targetRows.length,
      validCount: validCount,
      softWarnCount: softWarnCount,
      invalidCount: invalidCount,
      rescuedCount: rescuedCount,
      errorCount: errorCount,
      draftsAutoDeletedCount: draftsAutoDeletedCount,
      staleDraftWarnings: staleDraftWarnings,
      pausedForTimeBudget: pausedForTimeBudget,
      warnings: runtimeState.warnings,
      message: partialMsg
    };
  }

  let summary = 'Verified ' + verifiedCount + ' of ' + targetRows.length + ' selected prospect email(s) via ' + primaryProvider + ':\n\n' +
    '• Valid: ' + validCount + '\n• Soft Warning: ' + softWarnCount + '\n• Invalid / Blocked: ' + invalidCount + '\n';
  if (pausedForTimeBudget) summary += '• Paused safely near Apps Script runtime cap — run again to finish.\n';
  if (rescuedCount > 0) summary += '• Rescued / Unblocked for Review: ' + rescuedCount + '\n';
  if (draftsAutoDeletedCount > 0) summary += '• Staged Local Gmail Drafts Auto-Deleted: ' + draftsAutoDeletedCount + '\n';
  if (errorCount > 0) summary += '• Errors / Unverified: ' + errorCount + '\n';
  if (runtimeState.warnings.length > 0) summary += '\n' + runtimeState.warnings.join('\n') + '\n';
  if (staleDraftWarnings.length > 0) summary += '\n⚠️ ACTION REQUIRED — Delete staged drafts for:\n' + staleDraftWarnings.join('\n');

  const hadUsefulVerification = (validCount > 0 || softWarnCount > 0 || invalidCount > 0 || errorCount === 0);
  return {
    success: Boolean(verifiedCount > 0 && hadUsefulVerification),
    stoppedByBudgetCap: false,
    verifiedCount: verifiedCount,
    totalSelected: targetRows.length,
    validCount: validCount,
    softWarnCount: softWarnCount,
    invalidCount: invalidCount,
    rescuedCount: rescuedCount,
    errorCount: errorCount,
    draftsAutoDeletedCount: draftsAutoDeletedCount,
    staleDraftWarnings: staleDraftWarnings,
    pausedForTimeBudget: pausedForTimeBudget,
    warnings: runtimeState.warnings,
    message: summary
  };
}

/**
 * Headless ID-based Email Verification endpoint for Growth Signal Web App
 * (re-verifies stale >90d TTL or unverified prospects without Sheet selection).
 */
function verifyProspectEmailsByIds(campaignId, prospectIds) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }

  const ss = getPersonaSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required for email verification.');

  const rawIds = Array.isArray(prospectIds) ? prospectIds : [prospectIds];
  const wantedSet = {};
  rawIds.forEach(function(item) {
    const clean = String(item || '').trim().toLowerCase();
    if (clean) wantedSet[clean] = true;
  });
  if (Object.keys(wantedSet).length === 0) {
    return { success: false, verifiedCount: 0, message: 'No prospect IDs provided.' };
  }

  const qSheet = ss.getSheetByName(PERSONA_MAPPER_SHEETS_.queue);
  if (!qSheet || qSheet.getLastRow() <= 1 || qSheet.getLastColumn() < 1) {
    return { success: false, verifiedCount: 0, message: 'No prospect rows found in Prospect Review Queue.' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Another pipeline operation is currently running. Please retry email verification shortly.');
  }

  try {
    const lastRow = qSheet.getLastRow();
    const lastCol = qSheet.getLastColumn();
    const allRows = qSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
    const normHeaders = headers.map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
    function findCol(candidates) {
      for (let i = 0; i < candidates.length; i++) {
        const idx = headers.indexOf(candidates[i]);
        if (idx >= 0) return idx;
        const nIdx = normHeaders.indexOf(String(candidates[i]).toUpperCase().replace(/[^A-Z0-9]/g, ''));
        if (nIdx >= 0) return nIdx;
      }
      return -1;
    }

    const campCol = findCol(['Campaign ID']);
    const personaIdCol = findCol(['Persona ID']);
    const emailCol = findCol(['Business Email', 'Email']);
    const verifStatusCol = findCol(['Email Verification Status']);

    if (campCol < 0 || emailCol < 0 || verifStatusCol < 0) {
      throw new Error('Required columns ("Campaign ID" / "Business Email" / "Email Verification Status") not found in Prospect Review Queue.');
    }

    const cidLow = cid.toLowerCase();
    const targetRows = [];
    for (let r = 0; r < allRows.length; r++) {
      const row = allRows[r];
      if (String(row[campCol] || '').trim().toLowerCase() !== cidLow) continue;
      const rowNum = r + 2;
      const pIdRaw = personaIdCol >= 0 ? String(row[personaIdCol] || '').trim().toLowerCase() : '';
      const pIdLi = pIdRaw ? normalizeLinkedInUrl_(pIdRaw) : '';
      const emailLow = String(row[emailCol] || '').trim().toLowerCase();
      const rowKey = 'row-' + rowNum;
      if (wantedSet[rowKey] || (pIdRaw && wantedSet[pIdRaw]) || (pIdLi && wantedSet[pIdLi]) || (emailLow && wantedSet[emailLow])) {
        targetRows.push(rowNum);
      }
    }

    if (targetRows.length === 0) {
      return { success: false, verifiedCount: 0, message: 'No matching prospect rows found in campaign "' + cid + '".' };
    }

    if (typeof assertCampaignRunnable_ === 'function') {
      assertCampaignRunnable_(ss, cid, { allowDraft: true, actionLabel: 'Email Verification' });
    }
    const settings = getPersonaMapperSettings_(ss, cid);
    if (String(settings['Email Verification Provider'] || 'ZeroBounce').trim().toLowerCase() === 'none') {
      throw new Error('Campaign "' + cid + '" Email Verification Provider is set to "None". Choose a verifier in Config and Save.');
    }
    validatePersonaPreRunGuardrails_(ss, cid, settings, { requireAi: false, strictVerifier: true });

    const settingsCache = {};
    settingsCache[cid] = settings;
    return executeProspectEmailVerification_(ss, qSheet, targetRows, headers, allRows, settingsCache, [cid], cid);
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function verifySelectedProspectEmails() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const ss = getPersonaSpreadsheet_();
  if (!ss) return;

  const qSheet = ss.getActiveSheet ? ss.getActiveSheet() : null;
  if (!qSheet || qSheet.getName() !== PERSONA_MAPPER_SHEETS_.queue) {
    const msg = 'Please switch to the "Prospect Review Queue" tab and select one or more visible prospect rows before running email verification.';
    if (ui) ui.alert(msg); else Logger.log(msg);
    return;
  }

  const lastRow = qSheet.getLastRow();
  const lastCol = qSheet.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) {
    const emptyMsg = 'No prospect rows found in Prospect Review Queue.';
    if (ui) ui.alert(emptyMsg); else Logger.log(emptyMsg);
    return;
  }

  let ranges = [];
  try {
    const rl = qSheet.getActiveRangeList ? qSheet.getActiveRangeList() : null;
    if (rl) ranges = rl.getRanges() || [];
  } catch (e) {}
  if (!ranges || !ranges.length) {
    try { const sr = qSheet.getActiveRange(); if (sr) ranges = [sr]; } catch (e) {}
  }
  if (!ranges || !ranges.length) {
    try { const ac = qSheet.getActiveCell(); if (ac) ranges = [ac]; } catch (e) {}
  }

  const allRows = qSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const rowSet = {};
  for (let i = 0; i < ranges.length; i++) {
    const rng = ranges[i];
    if (!rng) continue;
    const startR = Math.max(2, rng.getRow());
    const endR = Math.min(lastRow, rng.getRow() + rng.getNumRows() - 1);
    for (let r = startR; r <= endR; r++) {
      if (rowSet[r]) continue;
      let isHidden = false;
      try {
        if ((qSheet.isRowHiddenByFilter && qSheet.isRowHiddenByFilter(r)) || (qSheet.isRowHiddenByUser && qSheet.isRowHiddenByUser(r))) isHidden = true;
      } catch (e) {}
      if (isHidden) continue;
      const preview = (allRows[r - 2] || []).slice(0, Math.min(lastCol, 18));
      if (preview.some(function(c) { return c !== '' && c !== null && c !== undefined; })) rowSet[r] = true;
    }
  }

  const targetRows = Object.keys(rowSet).map(Number).sort(function(a, b) { return a - b; });
  if (!targetRows.length) {
    const selMsg = 'Please select one or more visible prospect rows (row 2 or below) in Prospect Review Queue.';
    if (ui) ui.alert(selMsg); else Logger.log(selMsg);
    return;
  }

  const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  const normHeaders = headers.map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
  function colIdx(candidates) {
    for (let i = 0; i < candidates.length; i++) {
      const idx = headers.indexOf(candidates[i]);
      if (idx >= 0) return idx;
      const nIdx = normHeaders.indexOf(String(candidates[i]).toUpperCase().replace(/[^A-Z0-9]/g, ''));
      if (nIdx >= 0) return nIdx;
    }
    return -1;
  }

  const campCol = colIdx(['Campaign ID']);
  const emailCol = colIdx(['Business Email', 'Email']);
  const verifStatusCol = colIdx(['Email Verification Status']);

  if (emailCol < 0 || verifStatusCol < 0) {
    const schemaMsg = 'Required columns ("Business Email" / "Email Verification Status") not found in Prospect Review Queue.';
    if (ui) ui.alert(schemaMsg); else Logger.log(schemaMsg);
    return;
  }

  const fallbackActiveCid = typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '';
  const settingsCache = {}, uniqueCampaignIds = [];
  for (let i = 0; i < targetRows.length; i++) {
    const rNum = targetRows[i];
    const row = allRows[rNum - 2] || [];
    const cid = (campCol >= 0 ? String(row[campCol] || '').trim() : '') || fallbackActiveCid;
    if (!cid) {
      if (ui) ui.alert('Verification Blocked', 'Row ' + rNum + ' has no Campaign ID.', ui.ButtonSet.OK);
      return;
    }
    if (!settingsCache[cid]) {
      settingsCache[cid] = getPersonaMapperSettings_(ss, cid);
      uniqueCampaignIds.push(cid);
    }
  }

  try {
    uniqueCampaignIds.forEach(function(cid) {
      if (typeof assertCampaignRunnable_ === 'function') {
        assertCampaignRunnable_(ss, cid, {
          allowDraft: true,
          actionLabel: 'Email Verification'
        });
      }
      const st = settingsCache[cid];
      if (String(st['Email Verification Provider'] || 'ZeroBounce').trim().toLowerCase() === 'none') {
        throw new Error('Campaign "' + cid + '" Email Verification Provider is set to "None". Choose a verifier in Control Panel and Save.');
      }
      validatePersonaPreRunGuardrails_(ss, cid, st, { requireAi: false, strictVerifier: true });
    });
  } catch (preErr) {
    if (ui) ui.alert('Verification Pre-Check Blocked', preErr.message, ui.ButtonSet.OK);
    return;
  }

  const primarySettings = settingsCache[uniqueCampaignIds[0]] || {};
  const primaryProvider = String(primarySettings['Email Verification Provider'] || 'ZeroBounce').trim();
  const primaryClient = String(primarySettings['Department'] || '').trim();

  if (ui) {
    const confirm = ui.alert('Verify Selected Prospect Emails', 'Verify ' + targetRows.length + ' selected visible row(s) using ' + primaryProvider + '?\n• Client: ' + primaryClient + '\n• Campaign(s): ' + uniqueCampaignIds.join(', '), ui.ButtonSet.YES_NO);
    if (confirm !== ui.Button.YES) return;
  }

  const res = executeProspectEmailVerification_(ss, qSheet, targetRows, headers, allRows, settingsCache, uniqueCampaignIds, fallbackActiveCid);
  if (res.stoppedByBudgetCap) {
    if (ui) ui.alert('Verification Stopped at Daily Spend Cap', res.message, ui.ButtonSet.OK); else Logger.log(res.message);
    return;
  }
  if (ui) ui.alert('Manual Email Verification Complete', res.message, ui.ButtonSet.OK); else Logger.log(res.message);
}

function suppressInvalidVerifiedEmails_(ss, entriesOrEmails, defaultScope, defaultReason) {
  if (!ss || !Array.isArray(entriesOrEmails) || entriesOrEmails.length === 0) return 0;
  let sheet = ss.getSheetByName('Lists & Settings');
  if (!sheet) {
    sheet = ss.insertSheet('Lists & Settings');
    sheet.appendRow(['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added']);
  }

  const colCount = Math.max(6, sheet.getLastColumn());
  if (sheet.getLastColumn() < 6) {
    sheet.getRange(1, 1, 1, 6).setValues([['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added']]);
  }

  const existing = {};
  if (sheet.getLastRow() > 1) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(colCount, 4)).getValues();
    for (let i = 0; i < data.length; i++) {
      const ln = String(data[i][0] || '').trim().toLowerCase();
      const val = String(data[i][1] || '').trim().toLowerCase();
      const sc = data[i][3] ? String(data[i][3]).trim().toLowerCase() : 'global';
      if (val && (ln.indexOf('suppression') >= 0 || ln.indexOf('opt-out') >= 0 || ln.indexOf('blacklist') >= 0)) {
        existing[val + '||' + sc] = true;
        existing[val + '||global'] = true;
      }
    }
  }

  const todayIso = formatPersonaIsoDate_(new Date(), ss);
  const toAdd = [];
  entriesOrEmails.forEach(function(item) {
    const isObj = (item && typeof item === 'object');
    const clean = String(isObj ? (item.email || '') : item).trim().toLowerCase();
    const scope = String((isObj && item.scope) || defaultScope || 'Global').trim() || 'Global';
    const reason = String((isObj && item.reason) || defaultReason || 'Email verifier reported invalid').trim();
    const dedupKey = clean + '||' + scope.toLowerCase();
    if (clean && !existing[dedupKey]) {
      existing[dedupKey] = true;
      toAdd.push(['Suppression - Email', clean, 'Active', scope, reason.slice(0, 200), todayIso]);
    }
  });

  if (toAdd.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 6, toAdd.length, 1).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(startRow, 1, toAdd.length, 6).setValues(toAdd);
    if (typeof sortListsAndSettingsTab_ === 'function') { try { sortListsAndSettingsTab_(ss); } catch (e) {} }
  }
  return toAdd.length;
}

function syncVerifiedEmailToPersonaLeads_(ss, updates) {
  if (!ss || !Array.isArray(updates) || !updates.length) return;
  const pSheet = ss.getSheetByName(PERSONA_MAPPER_SHEETS_.personas);
  if (!pSheet || pSheet.getLastRow() < 2) return;

  const lastCol = pSheet.getLastColumn();
  const headers = pSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  const campCol = headers.indexOf('Campaign ID'), compIdCol = headers.indexOf('Company ID'), compNameCol = headers.indexOf('Company Name');
  const personaIdCol = headers.indexOf('Persona ID'), linkedinCol = headers.indexOf('LinkedIn URL'), nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Business Email'), domainCol = headers.indexOf('Email Domain'), reviewCol = headers.indexOf('Review Status');
  const verifStatusCol = headers.indexOf('Email Verification Status'), verifDateCol = headers.indexOf('Email Verification Date');
  const verifProvCol = headers.indexOf('Email Verification Provider'), verifNotesCol = headers.indexOf('Email Verification Notes');
  const lastVerifCol = headers.indexOf('Last Verified At');
  if (campCol < 0 || verifStatusCol < 0) return;

  const nowIsoTs = formatPersonaIsoTimestamp_(new Date(), ss);
  const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, lastCol).getValues();
  for (let u = 0; u < updates.length; u++) {
    const upd = updates[u];
    const targetCid = String(upd.campaignId || '').trim().toLowerCase();
    const targetCompId = String(upd.companyId || '').trim().toLowerCase();
    const targetCompName = normalizePersonaCompanyName_(upd.companyName || '');
    const targetPidRaw = String(upd.personaId || '').trim().toLowerCase();
    const targetPidLi = normalizeLinkedInUrl_(upd.personaId || '');
    const targetEmail = String(upd.email || '').trim().toLowerCase();
    const targetName = normalizePersonaName_(upd.name || '');

    for (let r = 0; r < rows.length; r++) {
      if (String(rows[r][campCol] || '').trim().toLowerCase() !== targetCid) continue;
      const rPidRaw = personaIdCol >= 0 ? String(rows[r][personaIdCol] || '').trim().toLowerCase() : '';
      const rPidLi = personaIdCol >= 0 ? normalizeLinkedInUrl_(rows[r][personaIdCol] || '') : '';
      const rLi = linkedinCol >= 0 ? normalizeLinkedInUrl_(rows[r][linkedinCol] || '') : '';
      const rEmail = emailCol >= 0 ? String(rows[r][emailCol] || '').trim().toLowerCase() : '';
      const rName = nameCol >= 0 ? normalizePersonaName_(rows[r][nameCol] || '') : '';
      const rCompId = compIdCol >= 0 ? String(rows[r][compIdCol] || '').trim().toLowerCase() : '';
      const rCompName = compNameCol >= 0 ? normalizePersonaCompanyName_(rows[r][compNameCol] || '') : '';

      const pidMatched = Boolean((targetPidLi && ((rPidLi && rPidLi === targetPidLi) || (rLi && rLi === targetPidLi))) || (targetPidRaw && rPidRaw && rPidRaw === targetPidRaw));
      const emailMatched = Boolean(targetEmail && rEmail && rEmail === targetEmail);
      const companyMatched = (!targetCompId && !targetCompName) || (targetCompId && rCompId && rCompId === targetCompId) || (targetCompName && rCompName && rCompName === targetCompName);
      const nameMatched = Boolean(targetName && rName && rName === targetName && companyMatched);
      if (!pidMatched && !emailMatched && !nameMatched) continue;

      const rowNum = r + 2;
      if (emailCol >= 0 && targetEmail && rEmail !== targetEmail) pSheet.getRange(rowNum, emailCol + 1).setValue(targetEmail);
      if (domainCol >= 0 && upd.domain) pSheet.getRange(rowNum, domainCol + 1).setValue(upd.domain);
      pSheet.getRange(rowNum, verifStatusCol + 1).setValue(upd.status);
      if (verifDateCol >= 0) pSheet.getRange(rowNum, verifDateCol + 1).setNumberFormat('yyyy-mm-dd').setValue(upd.date);
      if (lastVerifCol >= 0) pSheet.getRange(rowNum, lastVerifCol + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(nowIsoTs);
      if (verifProvCol >= 0 && upd.provider) pSheet.getRange(rowNum, verifProvCol + 1).setValue(upd.provider);
      if (verifNotesCol >= 0) pSheet.getRange(rowNum, verifNotesCol + 1).setValue(upd.notes);
      if (reviewCol >= 0) {
        if (upd.rejectPersona) pSheet.getRange(rowNum, reviewCol + 1).setValue('Rejected');
        else if (upd.unblockPersona) {
          const currPR = String(rows[r][reviewCol] || '').trim();
          if (!currPR || currPR === 'Rejected' || currPR === 'Needs Review') pSheet.getRange(rowNum, reviewCol + 1).setValue('Ready for Outreach');
        }
      }
    }
  }
}