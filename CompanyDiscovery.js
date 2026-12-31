/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AGENT 1: COMPANY DISCOVERY & RESEARCH AGENT (B2B DB + SEARCH + MULTI-AI)
 * ============================================================================
 * File: CompanyDiscovery.gs / CompanyDiscovery.js
 *
 * CAPABILITIES:
 * 1. Clean Capability-Adaptive Handoff (Zero Email Verification):
 *    - Stage 0: Fail-closed Client/Owner verification, O(1) pre-flight budget
 *      cap & AI key gate, client-scoped Lists & Settings domain suppression load,
 *      and $0.00 pre-run B2B/Search credit balance checks.
 *    - Stage 1 (B2B DB): Sources real ICP accounts via Apollo Company Search
 *      ($0.00), Hunter Discover ($0.00), PDL Company Search ($0.100/record w/
 *      atomic pre-fetch budget reservation), Auto Waterfall, or Custom HTTPS.
 *    - Stage 2 (Search API): Runs 1-2 compact queries via Serper.dev, SearchAPI.io,
 *      SerpApi, or Custom Search for buying triggers, evidence URLs, and gap-fill
 *      (using Serper Free Tier-safe syntax without @domain).
 *    - Stage 3 (Primary AI): Evaluates Business Need Fit (0-100 against Manual
 *      Business Needs & Triggers) and ICP Fit (0-100), synthesizes evidence-backed
 *      business triggers ("Not found" when absent), calculates the weighted score in
 *      JavaScript (default 60/40), and disables redundant AI web_search/grounding when
 *      Search API already supplied live web results.
 *    - Bounded 30s REST timeouts across all B2B & Search APIs + 220s AI batch deadline.
 * 2. Out-of-Credits Auto-Bypass: Circuit-breaks exhausted optional Search/B2B
 *    services, logs OUT_OF_CREDITS_BYPASS / SERVICE_BYPASSED / START & COMPLETE
 *    summaries to canonical 6-col Execution Logs, sends 6h cooldown alerts, and never halts.
 * 3. Strict Weighted Score (0-100), Deterministic Headcount Range & Grounded Evidence
 *    Qualification Gates, Placeholder Filtering, Total Cap (batched safely at
 *    up to 25 net-new per run) & Scenario B Deduplication.
 * 4. Dual-Tab Population ("Company Database" + 16-col "Company Intelligence")
 *    & Claim-Level Grounded Citations ("Research Evidence") with ISO-8601 timestamps,
 *    strictly honoring dropdown rules and keeping Human Review Status = "Pending".
 * ============================================================================
 */

const DISCOVERY_REST_TIMEOUT_SECONDS_ = 30;
const DISCOVERY_AI_BATCH_BUDGET_MS_ = 220000;

function getDiscoverySpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

function formatDiscoveryIsoTimestamp_(dateVal, ss) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const spreadsheet = ss || getDiscoverySpreadsheet_();
  const tz = (spreadsheet && spreadsheet.getSpreadsheetTimeZone) ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
}

function formatDiscoveryIsoDate_(dateVal, ss) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const spreadsheet = ss || getDiscoverySpreadsheet_();
  const tz = (spreadsheet && spreadsheet.getSpreadsheetTimeZone) ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

/**
 * Helper: Identifies whether clientName explicitly names the local agency ("Growth Target").
 * Empty/unresolved names return false (fail-closed).
 */
function isDiscoveryLocalAgencyClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  if (typeof isLocalAgencyClient_ === 'function') {
    return isLocalAgencyClient_(clean);
  }
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT');
}

function isValidDiscoverySecretValue_(val) {
  if (typeof isStudioValidSecretValue_ === 'function') {
    return isStudioValidSecretValue_(val);
  }
  const s = String(val || '').trim();
  if (!s) return false;
  const upper = s.toUpperCase();
  if (upper.indexOf('PASTE_') >= 0 || upper.indexOf('PASTE ') >= 0) return false;
  if (upper.indexOf('CONFIGURED IN SCRIPT PROPERTIES') >= 0) return false;
  if (upper.indexOf('(PROTECTED)') >= 0 || (upper.indexOf('PROTECTED') >= 0 && s.length < 35)) return false;
  if (upper === 'PLACEHOLDER' || upper === 'NONE' || upper === 'NULL' || upper === 'UNDEFINED') return false;
  return true;
}

/**
 * Resolves a client-scoped Script Property with strict zero-fallback for external clients.
 */
function resolveDiscoveryClientSecret_(ss, candidateKeys, campaignId, clientName, serviceLabel) {
  const keys = Array.isArray(candidateKeys) ? candidateKeys : [candidateKeys];
  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      keys,
      { campaignId: campaignId || '', clientName: clientName || '' },
      { serviceLabel: serviceLabel || keys[0], throwOnMissing: false, spreadsheet: ss }
    );
    return {
      key: isValidDiscoverySecretValue_(resolved && resolved.key) ? String(resolved.key).trim() : '',
      expectedProperty: (resolved && resolved.expectedProperty) ? resolved.expectedProperty : (keys[0] || '')
    };
  }

  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) {
    return { key: '', expectedProperty: keys[0] || '' };
  }

  const isLocal = isDiscoveryLocalAgencyClient_(cleanClient);
  const prefix = isLocal
    ? ''
    : ('CLIENT_' + cleanClient.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_');
  const expectedProperty = prefix + (keys[0] || '');
  const sp = PropertiesService.getScriptProperties().getProperties();

  for (let i = 0; i < keys.length; i++) {
    const rawProp = prefix + keys[i];
    const normTarget = rawProp.toUpperCase().replace(/[^A-Z0-9]/g, '');
    for (let k in sp) {
      if (isLocal && String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isValidDiscoverySecretValue_(sp[k])) {
        return { key: String(sp[k]).trim(), expectedProperty: expectedProperty };
      }
    }
  }
  return { key: '', expectedProperty: expectedProperty };
}

/**
 * Safely writes an event row to "Execution Logs" (delegating to appendExecutionLogRow_ when loaded,
 * with a standalone canonical 6-column A:F filter-safe fallback).
 */
function logDiscoveryExecutionEvent_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  if (typeof appendExecutionLogRow_ === 'function') {
    appendExecutionLogRow_(ss, campaignId, action, target, status, details);
    return;
  }

  try {
    let logSheet = ss.getSheetByName('Execution Logs');
    if (!logSheet) {
      logSheet = ss.insertSheet('Execution Logs');
    }
    const headers = ['Timestamp', 'Campaign ID', 'Action', 'Target', 'Status', 'Details'];
    if (logSheet.getLastRow() === 0 || logSheet.getLastColumn() < headers.length) {
      logSheet.getRange(1, 1, 1, headers.length).setValues([headers])
        .setFontWeight('bold')
        .setFontColor('#174ea6')
        .setBackground('#e8f0fe')
        .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
      logSheet.setFrozenRows(1);
    }

    const activeCamp = String(campaignId || 'CMP-DEFAULT').trim();
    const rowIdx = logSheet.getLastRow() + 1;
    logSheet.getRange(rowIdx, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    logSheet.getRange(rowIdx, 1, 1, 6).setValues([[
      new Date(),
      activeCamp,
      String(action || 'COMPANY_DISCOVERY'),
      String(target || ''),
      String(status || 'WARN'),
      String(details || '').slice(0, 500)
    ]]);

    const existingFilter = logSheet.getFilter();
    if (existingFilter) {
      const fRange = existingFilter.getRange();
      const lastRow = logSheet.getLastRow();
      const lastCol = Math.max(headers.length, logSheet.getLastColumn());
      if (fRange.getLastRow() < lastRow && lastRow > 1) {
        existingFilter.remove();
        const newFilter = logSheet.getRange(1, 1, lastRow, lastCol).createFilter();
        const colVals = logSheet.getRange(2, 2, lastRow - 1, 1).getValues();
        const hidden = [];
        const seen = {};
        for (let i = 0; i < colVals.length; i++) {
          const val = String(colVals[i][0] || '').trim();
          if (val && val !== activeCamp && !seen[val]) {
            hidden.push(val);
            seen[val] = true;
          }
        }
        if (hidden.length > 0) {
          newFilter.setColumnFilterCriteria(2, SpreadsheetApp.newFilterCriteria().setHiddenValues(hidden).build());
        }
      }
    }
  } catch (e) {
    Logger.log('Discovery Execution Logs notice: ' + e.message);
  }
}

function isDiscoveryCreditExhaustedResponse_(httpCode, responseText, parsedErrorText) {
  if (typeof isCreditExhaustedResponse_ === 'function') {
    return isCreditExhaustedResponse_(httpCode, responseText, parsedErrorText);
  }
  if (httpCode === 402) return true;
  const msg = (String(responseText || '') + ' ' + String(parsedErrorText || '')).toLowerCase();
  return /(out of credits|no credits|0 credits|credits remaining[:\s]*0|no remaining credits|insufficient credits|credit limit|credits exhausted|quota exceeded|out of searches|plan limit|monthly limit|monthly quota|daily limit|limit reached|exceeded your|balance is 0|not enough credits|payment required|insufficient balance|upgrade your plan)/i.test(msg);
}

function handleDiscoveryServiceBypass_(runtimeState, serviceLabel, clientName, campaignId, reasonDetail, isExhaustedCredits, customAction) {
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
  } else if (actionType === 'COMPANY_NEEDS_REVIEW') {
    warningText = '⚠️ ' + reasonDetail;
  } else {
    warningText = (isExhaustedCredits ? '⚠️ OUT OF CREDITS [' : '⚠️ ') + serviceLabel +
      (isExhaustedCredits ? (' / ' + clientName + ']: ') : (' bypassed for "' + clientName + '": ')) + reasonDetail;
  }

  if (Array.isArray(runtimeState.warnings)) runtimeState.warnings.push(warningText);

  logDiscoveryExecutionEvent_(
    runtimeState.spreadsheet,
    campaignId || 'CMP-DEFAULT',
    actionType,
    serviceLabel,
    'WARN',
    '[' + clientName + '] ' + reasonDetail
  );
}

/**
 * Stage 0 Gate: Validates daily spend cap ($0.00 check) and Primary AI key BEFORE
 * calling any paid Search API or B2B Database service. Never requires Email Verifier.
 */
function validateDiscoveryPreRunGuardrails_(ss, config) {
  const clientName = String((config && config.department) || '').trim();
  const campaignId = String((config && config.id) || '').trim();
  if (!clientName) {
    throw new Error('Campaign "' + campaignId + '" has no assigned Client / Owner ("Department").');
  }

  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });
  }

  const aiProv = String((config && config.aiProvider) || 'GEMINI').toUpperCase();
  const aiKeyProp = aiProv.indexOf('OPENAI') >= 0 ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY';
  const aiRes = resolveDiscoveryClientSecret_(ss, [aiKeyProp], campaignId, clientName, aiProv + ' AI');
  if (!aiRes.key) {
    throw new Error('Missing ' + aiRes.expectedProperty + ' in Project Settings > Script Properties for "' + clientName + '".');
  }
}

/**
 * Loads active suppressed/competitor/internal domains from "Lists & Settings"
 * scoped to Global or matching clientName (Col D Client Scope).
 */
function loadDiscoverySuppressedDomains_(ss, clientName) {
  const suppressed = {};
  if (!ss) return suppressed;
  const sheet = ss.getSheetByName('Lists & Settings');
  if (!sheet || sheet.getLastRow() <= 1) return suppressed;

  const colCount = Math.min(4, sheet.getLastColumn());
  const data = sheet.getRange(1, 1, sheet.getLastRow(), colCount).getValues();
  const cleanClient = String(clientName || '').trim();

  for (let i = 1; i < data.length; i++) {
    const ln = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim().toLowerCase();
    const st = String(data[i][2] || '').trim().toLowerCase();
    const rowScope = colCount >= 4 ? String(data[i][3] || '').trim() : '';

    const isActive = (st === 'active' || st === 'true' || st === '');
    const isSuppression = (
      ln.indexOf('suppression') >= 0 ||
      ln.indexOf('blacklist') >= 0 ||
      ln.indexOf('competitor') >= 0 ||
      ln.indexOf('exclusion') >= 0
    );
    const scopeMatches = !rowScope || rowScope.toLowerCase() === 'global' ||
      (cleanClient && (typeof clientNamesMatch_ === 'function'
        ? clientNamesMatch_(rowScope, cleanClient)
        : rowScope.toLowerCase() === cleanClient.toLowerCase()));

    if (isActive && isSuppression && scopeMatches && val && val.indexOf('@') < 0) {
      const dom = extractDiscoveryDomainFromUrl_(val.replace(/^@/, ''));
      if (dom) suppressed[dom] = true;
    }
  }
  return suppressed;
}

function isDiscoveryDomainSuppressed_(domain, suppressedDomainsMap) {
  const dom = extractDiscoveryDomainFromUrl_(domain);
  if (!dom || !suppressedDomainsMap) return false;
  if (suppressedDomainsMap[dom]) return true;
  const parts = dom.split('.');
  for (let i = 1; i < parts.length - 1; i++) {
    const parent = parts.slice(i).join('.');
    if (suppressedDomainsMap[parent]) return true;
  }
  return false;
}

/**
 * Checks if Gemini fell back from Google Search Grounding to Standard JSON when
 * AI web search was intentionally requested, and logs SERVICE_BYPASSED.
 */
function checkAndLogDiscoveryGroundingBypass_(ss, config, provider, aiResponse, aiWebSearchRequested, runtimeState) {
  if (!aiWebSearchRequested || provider !== 'GEMINI' || !aiResponse) {
    return '';
  }

  let usedGrounding = aiResponse.usedSearchGrounding;
  if (usedGrounding === undefined && aiResponse.raw && aiResponse.raw.candidates && aiResponse.raw.candidates[0]) {
    const gm = aiResponse.raw.candidates[0].groundingMetadata;
    if (gm && ((Array.isArray(gm.webSearchQueries) && gm.webSearchQueries.length > 0) ||
        (Array.isArray(gm.groundingChunks) && gm.groundingChunks.length > 0))) {
      usedGrounding = true;
    }
  }
  if (usedGrounding !== false) {
    return '';
  }

  const groundingEnabled = (typeof isGeminiSearchGroundingEnabled_ === 'function')
    ? isGeminiSearchGroundingEnabled_({ campaignId: config.id, clientName: config.department, spreadsheet: ss })
    : true;

  if (!groundingEnabled) return '';

  const reasonDetail = 'Google Search Grounding unavailable or quota/429 exhausted — bypassed to Standard JSON.';
  if (runtimeState) {
    handleDiscoveryServiceBypass_(runtimeState, 'Gemini Search Grounding', config.department, config.id, reasonDetail, false);
    return '';
  }

  logDiscoveryExecutionEvent_(
    ss,
    config.id,
    'SERVICE_BYPASSED',
    'Gemini Search Grounding',
    'WARN',
    '[' + config.department + '] ' + reasonDetail
  );

  return '⚠️ Gemini Search Grounding bypassed for "' + config.department + '": ' + reasonDetail;
}

/**
 * Classifies and logs Company Discovery exceptions cleanly to "Execution Logs".
 */
function logDiscoveryFailureEvent_(ss, campaignId, clientName, error) {
  const errMsg = String((error && error.message) ? error.message : error || 'Unknown error');
  const low = errMsg.toLowerCase();

  let action = 'COMPANY_DISCOVERY_ERROR';
  let target = 'Company Discovery';
  if (low.indexOf('runaway loop aborted') >= 0 || low.indexOf('daily api spend') >= 0 || low.indexOf('remaining daily budget') >= 0) {
    action = 'BUDGET_CAP_REACHED';
    target = 'Daily Spend Cap';
  } else if (low.indexOf('marked inactive in lists & settings') >= 0 || low.indexOf('in campaigns (column d)') >= 0) {
    action = 'CAMPAIGN_STATUS_BLOCKED';
    target = 'Campaign Status Guard';
  } else if (low.indexOf('campaign config json') >= 0 || low.indexOf('malformed json') >= 0) {
    action = 'CAMPAIGN_CONFIG_ERROR';
    target = 'Campaign Config JSON';
  } else if (low.indexOf('ownership') >= 0 || low.indexOf('fail-closed') >= 0 || low.indexOf('department') >= 0) {
    action = 'SERVICE_BYPASSED';
    target = 'Ownership Guard';
  } else if (low.indexOf('missing') >= 0 && (low.indexOf('api_key') >= 0 || low.indexOf('credential') >= 0)) {
    action = 'SERVICE_BYPASSED';
    target = low.indexOf('openai') >= 0 ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY';
  } else if ((error && error.isBillingCreditsExhausted) ||
             /\b(?:http|openai http)\s*402\b|gemini api error \(402\b|\bprepayment\s+credits\b|\binsufficient_quota\b|\bbilling_hard_limit\b|\bbilling_not_active\b/i.test(errMsg)) {
    action = 'OUT_OF_CREDITS';
    target = low.indexOf('openai') >= 0 ? 'OpenAI' : (low.indexOf('gemini') >= 0 ? 'Google Gemini' : 'Primary AI');
    if (typeof notifyServiceCreditsExhausted_ === 'function') {
      notifyServiceCreditsExhausted_(target, clientName, campaignId, errMsg.slice(0, 260), { halted: true });
    }
  } else if ((error && error.isApiKeyInvalid) ||
             /\b(?:http|openai http)\s*(?:401|403)\b|gemini api error \((?:401|403)\b|\bapi_key_invalid\b|\binvalid_api_key\b|\bapi key not valid\b/i.test(errMsg)) {
    action = 'AUTH_FAILED';
    target = low.indexOf('openai') >= 0 ? 'OpenAI' : (low.indexOf('gemini') >= 0 ? 'Google Gemini' : 'Primary AI');
    if (typeof notifyServiceAuthFailed_ === 'function') {
      notifyServiceAuthFailed_(target, clientName, campaignId, errMsg.slice(0, 260), { halted: true });
    }
  }

  logDiscoveryExecutionEvent_(
    ss,
    campaignId || 'UNSPECIFIED',
    action,
    target,
    'ERROR',
    '[' + (clientName || 'Unresolved') + '] ' + errMsg.slice(0, 420)
  );
}

/**
 * Resolves configured B2B DB providers for Company Discovery.
 */
function resolveDiscoveryB2bPlan_(ss, config, runtimeState) {
  const rawChoice = String((config && config.b2bDbProvider) || 'None').trim();
  const cLow = rawChoice.toLowerCase();
  const campaignId = config.id;
  const clientName = config.department;

  if (!rawChoice || cLow === 'none' || !clientName) {
    return { mode: 'None', providers: [] };
  }

  if (cLow.indexOf('waterfall') >= 0) {
    const order = (typeof APP_CONFIG !== 'undefined' && Array.isArray(APP_CONFIG.b2bAutoWaterfallOrder))
      ? APP_CONFIG.b2bAutoWaterfallOrder
      : ['Apollo.io', 'Hunter.io', 'People Data Labs'];
    const active = [];
    const missingProps = [];
    order.forEach(function(name) {
      const nLow = name.toLowerCase();
      const candKeys = nLow.indexOf('apollo') >= 0 ? ['APOLLO_API_KEY']
        : (nLow.indexOf('hunter') >= 0 ? ['HUNTER_API_KEY'] : ['PDL_API_KEY']);
      const res = resolveDiscoveryClientSecret_(ss, candKeys, campaignId, clientName, name);
      if (res.key) active.push({ name: name, key: res.key, endpoint: '' });
      else missingProps.push(res.expectedProperty);
    });
    if (!active.length) {
      handleDiscoveryServiceBypass_(
        runtimeState,
        'B2B Auto Waterfall',
        clientName,
        campaignId,
        'None of ' + missingProps.join(' / ') + ' set — handing off to Search / AI Grounding.',
        false
      );
    }
    return { mode: rawChoice, providers: active };
  }

  let candKeys = ['CUSTOM_B2B_API_KEY', 'B2B_DB_API_KEY'];
  if (cLow.indexOf('apollo') >= 0) candKeys = ['APOLLO_API_KEY'];
  else if (cLow.indexOf('hunter') >= 0) candKeys = ['HUNTER_API_KEY'];
  else if (cLow.indexOf('people data labs') >= 0 || cLow === 'pdl') candKeys = ['PDL_API_KEY'];

  const res = resolveDiscoveryClientSecret_(ss, candKeys, campaignId, clientName, rawChoice);
  if (!res.key) {
    handleDiscoveryServiceBypass_(
      runtimeState,
      rawChoice,
      clientName,
      campaignId,
      'Missing ' + res.expectedProperty + ' — handing off to Search / AI Grounding.',
      false
    );
    return { mode: rawChoice, providers: [] };
  }

  const customEndpoint = String((config && config.b2bDbEndpoint) || '').trim();
  if (cLow.indexOf('custom') >= 0 && (!customEndpoint || !/^https:\/\//i.test(customEndpoint))) {
    handleDiscoveryServiceBypass_(
      runtimeState,
      'Custom B2B',
      clientName,
      campaignId,
      'Missing valid https:// B2B DB Endpoint — bypassed.',
      false
    );
    return { mode: rawChoice, providers: [] };
  }

  return { mode: rawChoice, providers: [{ name: rawChoice, key: res.key, endpoint: customEndpoint }] };
}

/**
 * Runs $0.00 read-only account/credit checks on Search API and B2B DB providers before spending.
 */
function runDiscoveryServiceCreditChecks_(ss, config, runtimeState, b2bPlan) {
  const campaignId = config.id;
  const clientName = config.department;

  const searchProv = String((config && config.searchProvider) || 'None (AI Grounding Only)').trim();
  const sLow = searchProv.toLowerCase();
  if (!runtimeState.searchExhausted && searchProv && sLow !== 'none' && sLow.indexOf('ai grounding') < 0) {
    const candKeys = sLow.indexOf('searchapi') >= 0 ? ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY']
      : (sLow.indexOf('serpapi') >= 0 ? ['SERPAPI_API_KEY', 'SEARCH_API_KEY']
        : (sLow.indexOf('custom') >= 0 ? ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY']
          : [(typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperApiKeyProperty) ? APP_CONFIG.serperApiKeyProperty : 'SERPER_API_KEY']));
    const sKeyRes = resolveDiscoveryClientSecret_(ss, candKeys, campaignId, clientName, searchProv);

    if (!sKeyRes.key) {
      runtimeState.searchExhausted = true;
      handleDiscoveryServiceBypass_(
        runtimeState,
        searchProv,
        clientName,
        campaignId,
        'Missing ' + sKeyRes.expectedProperty + ' — handing off web research to Primary AI.',
        false
      );
    } else if (sLow.indexOf('custom') >= 0 && (!config.searchEndpoint || !/^https:\/\//i.test(config.searchEndpoint))) {
      runtimeState.searchExhausted = true;
      handleDiscoveryServiceBypass_(
        runtimeState,
        searchProv,
        clientName,
        campaignId,
        'Missing valid https:// Search Endpoint — bypassed to Primary AI.',
        false
      );
    } else if (typeof fetchSearchCreditBalance_ === 'function') {
      try {
        const sBal = fetchSearchCreditBalance_(searchProv, sKeyRes.key);
        if (sBal && sBal.supported) {
          if (!sBal.ok) {
            runtimeState.searchExhausted = true;
            const isSearchAuth = (sBal.httpStatus === 401 || sBal.httpStatus === 403 || /\b(?:401|403|auth|rejected|invalid.*key|unauthorized|forbidden)\b/i.test(String(sBal.error || '')));
            handleDiscoveryServiceBypass_(runtimeState, searchProv, clientName, campaignId, 'Auth/account check failed (' + sBal.error + ') — bypassed.', false, isSearchAuth ? 'AUTH_FAILED' : undefined);
          } else if (sBal.credits !== null && sBal.credits <= 0 && !sBal.autoRenew) {
            runtimeState.searchExhausted = true;
            handleDiscoveryServiceBypass_(runtimeState, searchProv, clientName, campaignId, '0 search credits remaining ($0.00 pre-check) — bypassed.', true);
          }
        }
      } catch (e) {}
    }
  }

  if (b2bPlan && Array.isArray(b2bPlan.providers) && typeof fetchB2bCreditBalance_ === 'function') {
    b2bPlan.providers.forEach(function(prov) {
      if (!prov || !prov.key || runtimeState.b2bExhausted[prov.name]) return;
      try {
        const bBal = fetchB2bCreditBalance_(prov.name, prov.key);
        if (bBal && bBal.supported) {
          if (!bBal.ok) {
            runtimeState.b2bExhausted[prov.name] = true;
            const isB2bAuth = (bBal.httpStatus === 401 || bBal.httpStatus === 403 || /\b(?:401|403|auth|rejected|invalid.*key|unauthorized|forbidden)\b/i.test(String(bBal.error || '')));
            handleDiscoveryServiceBypass_(runtimeState, prov.name, clientName, campaignId, 'Auth/account check failed (' + bBal.error + ') — bypassed.', false, isB2bAuth ? 'AUTH_FAILED' : undefined);
          } else if (bBal.credits !== null && bBal.credits <= 0) {
            runtimeState.b2bExhausted[prov.name] = true;
            handleDiscoveryServiceBypass_(runtimeState, prov.name, clientName, campaignId, '0 credits remaining ($0.00 pre-check) — bypassed.', true);
          }
        }
      } catch (e) {}
    });
  }
}

/**
 * ============================================================================
 * STAGE 1: B2B DATABASE COMPANY DISCOVERY & HEADCOUNT PARSING
 * ============================================================================
 */

function parseEmployeeSizeRange_(sizeStr) {
  const clean = String(sizeStr || '').replace(/,/g, '').trim();
  if (!clean) return null;
  const nums = (clean.match(/\d+/g) || []).map(function(n) { return parseInt(n, 10); }).filter(function(n) { return isFinite(n) && n > 0; });
  if (!nums.length) return null;
  if (nums.length >= 2) {
    const min = Math.min(nums[0], nums[1]);
    const max = Math.max(nums[0], nums[1]);
    return { min: min, max: max };
  }
  if (/\+|plus|more|over|above/i.test(clean)) {
    return { min: nums[0], max: null };
  }
  return { min: Math.max(1, Math.floor(nums[0] * 0.5)), max: Math.ceil(nums[0] * 2) };
}

/**
 * Parses an exact or ranged candidate employee count without +/-50% expansion
 * (used strictly for post-AI deterministic ICP headcount checks).
 */
function parseCandidateHeadcountBounds_(empStr) {
  const raw = String(empStr || '').replace(/,/g, '').trim();
  if (!raw) return null;
  const primaryOnly = raw.replace(/\([^)]*\)/g, ' ').trim() || raw;
  const rangeMatch = primaryOnly.match(/(\d+)\s*(?:-|–|—|to)\s*(\d+)/i);
  if (rangeMatch) {
    const a = parseInt(rangeMatch[1], 10);
    const b = parseInt(rangeMatch[2], 10);
    if (isFinite(a) && isFinite(b) && a > 0 && b > 0) {
      return { min: Math.min(a, b), max: Math.max(a, b) };
    }
  }
  const singleMatch = primaryOnly.match(/\d+/);
  if (!singleMatch) return null;
  const val = parseInt(singleMatch[0], 10);
  if (!isFinite(val) || val <= 0) return null;
  if (/\+|plus|more|over|above/i.test(primaryOnly)) {
    return { min: val, max: null };
  }
  return { min: val, max: val };
}

function parseTargetHeadcountBounds_(targetSizeStr) {
  const raw = String(targetSizeStr || '').replace(/,/g, '').trim();
  if (!raw || /^(any|all)$/i.test(raw)) return null;
  const nums = (raw.match(/\d+/g) || []).map(function(n) { return parseInt(n, 10); }).filter(function(n) { return isFinite(n) && n > 0; });
  if (!nums.length) return null;
  if (nums.length >= 2) {
    return { min: Math.min(nums[0], nums[1]), max: Math.max(nums[0], nums[1]) };
  }
  if (/\+|plus|more|over|above|enterprise/i.test(raw)) {
    return { min: nums[0], max: null };
  }
  return { min: nums[0], max: nums[0] };
}

function isCandidateSizeWithinTarget_(candidateEmpStr, targetSizeStr) {
  const target = parseTargetHeadcountBounds_(targetSizeStr);
  if (!target) return true;
  const cand = parseCandidateHeadcountBounds_(candidateEmpStr);
  if (!cand) return true;
  if (target.max !== null && cand.min > target.max) return false;
  if (cand.max !== null && cand.max < target.min) return false;
  return true;
}

function isDiscoveryMissingFact_(val) {
  const s = String(val || '').trim().toLowerCase().replace(/[.\s;:—–-]+$/g, '');
  return !s || s === 'not found' || s === 'unknown' || s === 'n/a' || s === 'na' ||
    s === 'none' || s === 'tbd' || s === 'tba' || s === 'null' || s === 'unavailable';
}

function isCandidateCountryWithinTarget_(candidateCountryStr, targetCountryStr) {
  const targetRaw = String(targetCountryStr || '').trim();
  if (!targetRaw || /^(?:any|all|global|worldwide)$/i.test(targetRaw)) return true;

  const targetTokens = splitTargetingList_(targetRaw, true);
  if (!targetTokens.length) return true;
  for (let t = 0; t < targetTokens.length; t++) {
    const cleanCheck = String(targetTokens[t] || '').replace(/\bonly\b/gi, '').trim().toLowerCase();
    if (cleanCheck === 'global' || cleanCheck === 'any' || cleanCheck === 'all' || cleanCheck === 'worldwide') {
      return true;
    }
  }

  if (isDiscoveryMissingFact_(candidateCountryStr)) return false;

  const candRaw = String(candidateCountryStr || '').trim();
  const candPad = ' ' + candRaw.toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';

  const europeanCountries = [
    'united kingdom', 'uk', 'great britain', 'england', 'scotland', 'wales', 'northern ireland',
    'germany', 'deutschland', 'france', 'netherlands', 'holland', 'sweden', 'norway', 'denmark',
    'finland', 'switzerland', 'spain', 'italy', 'portugal', 'belgium', 'austria', 'ireland',
    'poland', 'czech', 'czechia', 'luxembourg', 'greece', 'hungary', 'romania', 'iceland',
    'estonia', 'latvia', 'lithuania', 'slovakia', 'slovenia', 'croatia', 'bulgaria'
  ];

  const hasCanadaHint = /\b(?:canada|canadian|alberta|british columbia|manitoba|new brunswick|newfoundland|nova scotia|ontario|prince edward island|quebec|saskatchewan|toronto|vancouver|montreal|calgary|ottawa|edmonton|winnipeg|halifax)\b/.test(candPad);
  const hasUsHint = /\b(?:united states|usa|u s a|california|texas|new york|florida|illinois|massachusetts|washington|colorado|georgia|north carolina|pennsylvania|ohio|michigan|virginia|arizona|new jersey|minnesota|oregon|tennessee|utah)\b/.test(candPad);

  function matchesUs() {
    if (hasUsHint || candPad.indexOf(' u s ') >= 0 || candPad.indexOf(' us ') >= 0) return true;
    const stateMatch = candRaw.match(/,\s*(AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VT|VA|WA|WV|WI|WY|DC)(?:\b|,|$)/);
    if (!stateMatch) return false;
    const code = stateMatch[1];
    if (code === 'CA' && hasCanadaHint) return false;
    if (code === 'DE' && /\b(?:germany|deutschland)\b/.test(candPad)) return false;
    if (code === 'IN' && /\bindia\b/.test(candPad)) return false;
    return true;
  }

  function matchesCanada() {
    if (candPad.indexOf(' canada ') >= 0 || candPad.indexOf(' canadian ') >= 0) return true;
    if (!hasUsHint && /\b(?:alberta|british columbia|manitoba|new brunswick|newfoundland|nova scotia|ontario|prince edward island|quebec|saskatchewan)\b/.test(candPad)) {
      return true;
    }
    return /,\s*(?:AB|BC|MB|NB|NL|NS|NT|NU|ON|PE|QC|SK|YT)(?:\b|,|$)/.test(candRaw);
  }

  function matchesUk() {
    if (/\b(?:united kingdom|uk|u k|great britain|england|scotland|wales|northern ireland)\b/.test(candPad)) {
      return true;
    }
    return candPad.indexOf(' london ') >= 0 && !hasCanadaHint;
  }

  for (let i = 0; i < targetTokens.length; i++) {
    const cleanTok = String(targetTokens[i] || '').replace(/\bonly\b/gi, '').replace(/\s+/g, ' ').trim();
    if (!cleanTok) continue;
    const tokLow = cleanTok.toLowerCase();

    if (tokLow === 'global' || tokLow === 'any' || tokLow === 'all' || tokLow === 'worldwide') return true;
    if (tokLow === 'united states' || tokLow === 'usa' || tokLow === 'us' || tokLow === 'u.s.' || tokLow === 'u.s.a.' || tokLow === 'united states of america') {
      if (matchesUs()) return true;
      continue;
    }
    if (tokLow === 'canada') {
      if (matchesCanada()) return true;
      continue;
    }
    if (tokLow === 'north america') {
      if (matchesUs() || matchesCanada() || candPad.indexOf(' mexico ') >= 0 || candPad.indexOf(' north america ') >= 0) return true;
      continue;
    }
    if (tokLow === 'united kingdom' || tokLow === 'uk' || tokLow === 'u.k.' || tokLow === 'great britain') {
      if (matchesUk()) return true;
      continue;
    }
    if (tokLow === 'europe' || tokLow === 'eu' || tokLow === 'european union') {
      if (candPad.indexOf(' europe ') >= 0 || candPad.indexOf(' european union ') >= 0 || candPad.indexOf(' eu ') >= 0 || matchesUk()) return true;
      for (let e = 0; e < europeanCountries.length; e++) {
        if (candPad.indexOf(' ' + europeanCountries[e] + ' ') >= 0) return true;
      }
      continue;
    }

    const normTok = tokLow.replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim();
    if (normTok && candPad.indexOf(' ' + normTok + ' ') >= 0) return true;
  }

  return false;
}

function isCandidateIndustryWithinTarget_(candidateIndustryStr, targetIndustryStr) {
  const targetRaw = String(targetIndustryStr || '').trim();
  if (!targetRaw || /^(?:any|all)$/i.test(targetRaw) || splitTargetingList_(targetRaw, false).length === 0) {
    return true;
  }
  if (isDiscoveryMissingFact_(candidateIndustryStr)) return false;

  const candPad = ' ' + String(candidateIndustryStr || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
  const targetPad = ' ' + targetRaw.toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';

  const sectorGroups = [
    {
      triggers: ['energy', 'cleantech', 'clean tech', 'utilities', 'utility', 'oil', 'gas', 'renewable', 'power', 'solar', 'wind', 'hydrogen', 'mining'],
      matches: ['energy', 'cleantech', 'clean tech', 'utility', 'utilities', 'oil', 'gas', 'petroleum', 'power', 'renewable', 'renewables', 'solar', 'wind', 'hydro', 'hydrogen', 'geothermal', 'nuclear', 'grid', 'electric', 'electricity', 'environmental', 'environment', 'sustainability', 'carbon', 'pipeline', 'fuel', 'battery', 'storage', 'mining', 'metals', 'resources']
    },
    {
      triggers: ['freight', 'logistics', 'supply chain', 'transportation', 'transport', 'industrial equipment', 'shipping', 'warehousing'],
      matches: ['freight', 'logistics', 'supply chain', 'transportation', 'transport', 'trucking', 'rail', 'railroad', 'maritime', 'shipping', 'warehousing', 'warehouse', 'distribution', 'cargo', 'fleet', 'delivery', 'courier', 'aviation', 'aerospace', 'machinery', 'industrial', 'equipment', 'manufacturing', 'packaging', 'import', 'export', 'wholesale']
    },
    {
      triggers: ['manufacturing', 'industrial', 'biotech', 'biotechnology', 'pharma', 'pharmaceutical'],
      matches: ['manufacturing', 'manufacturer', 'industrial', 'machinery', 'engineering', 'biotech', 'biotechnology', 'pharma', 'pharmaceutical', 'pharmaceuticals', 'life sciences', 'medical', 'healthcare', 'automotive', 'aerospace', 'defense', 'chemical', 'chemicals', 'plastics', 'metals', 'steel', 'semiconductor', 'semiconductors', 'electronics', 'electrical', 'hardware', 'food production', 'textiles', 'building materials', 'construction', 'packaging', 'automation', 'paper', 'forest products']
    },
    {
      triggers: ['financial', 'finance', 'fintech', 'banking', 'bank', 'insurance', 'saas', 'software'],
      matches: ['financial', 'finance', 'fintech', 'bank', 'banking', 'insurance', 'insurtech', 'investment', 'capital markets', 'wealth', 'asset management', 'credit', 'lending', 'payments', 'payment', 'accounting', 'venture', 'private equity', 'software', 'saas', 'information technology', 'computer software', 'internet', 'cloud']
    },
    {
      triggers: ['retail', 'consumer', 'ecommerce', 'e commerce', 'apparel', 'hospitality'],
      matches: ['retail', 'consumer', 'e commerce', 'ecommerce', 'apparel', 'fashion', 'food', 'beverage', 'beverages', 'grocery', 'supermarket', 'wholesale', 'merchandise', 'luxury', 'hospitality', 'sporting goods', 'home', 'cosmetics', 'beauty', 'furniture', 'restaurants']
    }
  ];

  for (let g = 0; g < sectorGroups.length; g++) {
    const grp = sectorGroups[g];
    const hasTrigger = grp.triggers.some(function(tr) {
      return targetPad.indexOf(' ' + tr + ' ') >= 0;
    });
    if (hasTrigger) {
      const hasMatch = grp.matches.some(function(m) {
        return candPad.indexOf(' ' + m + ' ') >= 0;
      });
      if (hasMatch) return true;
    }
  }

  const stopWords = {
    'and': true, 'the': true, 'for': true, 'with': true, 'only': true,
    'sector': true, 'sectors': true, 'industry': true, 'industries': true,
    'service': true, 'services': true, 'company': true, 'companies': true,
    'goods': true, 'equipment': true, 'products': true, 'solutions': true
  };
  const targetWords = targetPad.trim().split(' ').filter(function(w) {
    return w.length >= 4 && !stopWords[w];
  });
  const candWords = candPad.trim().split(' ').filter(Boolean);

  for (let i = 0; i < targetWords.length; i++) {
    const tw = targetWords[i];
    if (candPad.indexOf(' ' + tw + ' ') >= 0) return true;
    if (tw.length >= 5) {
      const tStem = tw.slice(0, 5);
      for (let j = 0; j < candWords.length; j++) {
        if (candWords[j].length >= 5 && candWords[j].indexOf(tStem) === 0) return true;
      }
    }
  }

  return false;
}

function splitTargetingList_(rawStr, splitAmpersand) {
  const raw = String(rawStr || '').trim();
  if (!raw) return [];
  const regex = splitAmpersand ? /[,;\n|]+|\s+&\s+|\s+and\s+/i : /[,;\n|]+/;
  return raw.split(regex).map(function(s) { return s.trim(); }).filter(function(s) {
    return Boolean(s) && s.toLowerCase() !== 'any' && s.toLowerCase() !== 'all';
  });
}

function normalizeDiscoveryCountriesForB2b_(rawCountry) {
  const tokens = splitTargetingList_(rawCountry, true);
  const out = [];
  const seen = {};

  tokens.forEach(function(item) {
    let clean = String(item || '')
      .replace(/\bonly\b/gi, '')
      .replace(/\s+/g, ' ')
      .trim();
    if (!clean) return;
    const low = clean.toLowerCase();
    if (low === 'global' || low === 'any' || low === 'all' || low === 'worldwide' ||
        low === 'europe' || low === 'eu' || low === 'north america') {
      return;
    }
    if (low === 'us' || low === 'usa' || low === 'u.s.' || low === 'u.s.a.') {
      clean = 'United States';
    } else if (low === 'uk' || low === 'u.k.' || low === 'great britain') {
      clean = 'United Kingdom';
    }
    const key = clean.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      out.push(clean);
    }
  });

  return out;
}

function logDiscoveryB2bUsage_(campaignId, clientName, serviceName, op, httpStatus, units, outUnits, status, details, reservationId) {
  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: campaignId,
      clientName: clientName,
      serviceName: serviceName,
      operation: op,
      httpStatus: httpStatus,
      inputUnits: units,
      outputUnits: outUnits,
      status: status,
      details: details,
      modelName: serviceName,
      reservationId: reservationId || ''
    });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }
}

/**
 * Rejects vague, truncated, or AI-placeholder company names.
 */
function isPlaceholderCompanyName_(name) {
  const raw = String(name || '').trim();
  if (!raw || raw.length < 2) return true;
  if (/\.{2,}|…/.test(raw)) return true;
  if (/^\[.*\]$|^<.*>$/.test(raw)) return true;

  const lower = raw.toLowerCase().replace(/\s+/g, ' ').trim();
  if (/^(?:n\/a|na|none|null|undefined|unknown|tbd|tba|to be determined|placeholder|various|multiple|other|etc\.?|company name|exact operating name|target company|prospect company|sample company|test company|example company|example corp\.?|confidential|undisclosed|anonymous|redacted|stealth|stealth startup)$/.test(lower)) {
    return true;
  }
  if (/\b(?:or\s+(?:similar|equivalent|comparable|alike|the\s+like)|similar\s+compan(?:y|ies)|such\s+as|for\s+example|e\.g\.|i\.e\.|among\s+others|and\s+(?:others|more|similar))\b/i.test(lower)) {
    return true;
  }
  if (/(?:,\s*etc\.?$|\band\s+etc\.?$|\betc\.$)/i.test(lower)) {
    return true;
  }
  if (/^(?:a|an|any|some)\s+(?:[\w-]+\s+){0,3}(?:company|firm|business|organization|enterprise|utility|manufacturer|supplier|vendor|provider)\s*$/i.test(lower)) {
    return true;
  }
  if (/^(?:leading|major|various|multiple|several|other|similar|top|key)\s+(?:[\w&-]+\s+){0,3}(?:companies|firms|businesses|organizations|enterprises|utilities|manufacturers|suppliers|vendors|providers)\s*$/i.test(lower)) {
    return true;
  }
  if (/^(?:unknown|unnamed|unspecified|generic|sample|placeholder|example)\s+(?:company|corp|corporation|enterprise|firm|organization|entity|division|subsidiary|business)\b/i.test(lower)) {
    return true;
  }

  return false;
}

/**
 * Rejects template/RFC placeholder domains.
 */
function isPlaceholderCompanyDomain_(domain) {
  const dom = extractDiscoveryDomainFromUrl_(domain);
  if (!dom) return false;
  const blocked = {
    'example.com': true,
    'example.org': true,
    'example.net': true,
    'companydomain.com': true,
    'companyname.com': true,
    'domain.com': true,
    'yourdomain.com': true,
    'website.com': true,
    'placeholder.com': true,
    'localhost': true
  };
  return Boolean(blocked[dom]);
}

function normalizeDiscoveryB2bCandidate_(rawObj, providerName) {
  if (!rawObj || typeof rawObj !== 'object') return null;
  const companyName = String(rawObj.companyName || rawObj.name || rawObj.organization || rawObj.display_name || '').trim();
  const rawSite = String(rawObj.website || rawObj.website_url || rawObj.primary_domain || rawObj.domain || '').trim();
  const domain = extractDiscoveryDomainFromUrl_(rawSite);
  if (!companyName || !domain) return null;
  if (isPlaceholderCompanyName_(companyName) || isPlaceholderCompanyDomain_(domain)) return null;

  const website = /^https?:\/\//i.test(rawSite) ? rawSite : ('https://' + domain);
  const empNum = Number(rawObj.estimated_num_employees || rawObj.employee_count || rawObj.employeeCount || rawObj.employees_count || 0);
  const empSize = empNum > 0
    ? (empNum + ' employees')
    : String(rawObj.size || rawObj.employeeSize || rawObj.headcount || rawObj.employees || '').trim();

  let hq = String(rawObj.headquarters || '').trim();
  if (!hq) {
    const locObj = (rawObj.location && typeof rawObj.location === 'object') ? rawObj.location : rawObj;
    const hqParts = [locObj.city || locObj.locality, locObj.state || locObj.region, locObj.country].map(function(p) {
      return String(p || '').trim();
    }).filter(Boolean);
    hq = hqParts.join(', ');
  }

  const industry = String(rawObj.industry || '').trim();
  const summary = String(rawObj.short_description || rawObj.summary || rawObj.headline || rawObj.description || '').trim();
  const rawLi = String(rawObj.linkedin_url || rawObj.linkedinUrl || '').trim();
  const linkedinUrl = rawLi ? (/^https?:\/\//i.test(rawLi) ? rawLi : ('https://' + rawLi.replace(/^\/+/, ''))) : '';

  return {
    provider: providerName,
    companyName: companyName,
    domain: domain,
    website: website,
    headquarters: hq,
    industry: industry,
    employeeSize: empSize,
    summary: summary.slice(0, 320),
    linkedinUrl: linkedinUrl,
    sourceUrl: website
  };
}

/**
 * Apollo Company Search (POST /api/v1/mixed_companies/search) — $0.00 discovery endpoint.
 */
function callApolloCompanySearch_(apiKey, config, targetCount, runtimeState, excludedCount) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['Apollo.io'])) return [];
  const campaignId = config.id;
  const clientName = config.department;

  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });
  }

  const url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloCompanySearchUrl)
    ? APP_CONFIG.apolloCompanySearchUrl
    : 'https://api.apollo.io/api/v1/mixed_companies/search';

  const countries = normalizeDiscoveryCountriesForB2b_(config.country);
  const industries = splitTargetingList_(config.industry, false);
  const keywords = splitTargetingList_(config.searchKeywords, false);
  const empRange = parseEmployeeSizeRange_(config.size);
  const apolloPerPage = Math.min(100, Math.max(25, ((Number(excludedCount) || 0) + (Number(targetCount) || 8)) * 2));

  function executeApolloSearch(tagList) {
    const payload = {
      page: 1,
      per_page: apolloPerPage
    };
    if (countries.length > 0) payload.organization_locations = countries.slice(0, 5);
    if (empRange) {
      payload.organization_num_employees_ranges = [
        empRange.max ? (empRange.min + ',' + empRange.max) : (empRange.min + ',1000000')
      ];
    }
    if (tagList && tagList.length > 0) payload.q_organization_keyword_tags = tagList;

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-api-key': apiKey, Accept: 'application/json' },
      payload: JSON.stringify(payload),
      timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_,
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    let parsed = {};
    try { parsed = JSON.parse(text || '{}'); } catch (e) {}
    return { code: code, text: text, parsed: parsed };
  }

  const primaryTags = industries.concat(keywords).slice(0, 4);
  let resp;
  try {
    resp = executeApolloSearch(primaryTags);
    if (resp.code >= 200 && resp.code < 300) {
      let rawList = (Array.isArray(resp.parsed.accounts) && resp.parsed.accounts.length)
        ? resp.parsed.accounts
        : (Array.isArray(resp.parsed.organizations) ? resp.parsed.organizations : []);
      if (rawList.length === 0 && primaryTags.length > 0) {
        const retryTags = industries.length > 0 && primaryTags.length > industries.length ? industries.slice(0, 2) : [];
        const retryResp = executeApolloSearch(retryTags);
        if (retryResp.code >= 200 && retryResp.code < 300) {
          resp = retryResp;
        }
      }
    }
  } catch (netErr) {
    logDiscoveryB2bUsage_(campaignId, clientName, 'Apollo Company Search', 'ApolloCompanySearch', 500, 0, 0, 'ERROR', 'Network/Timeout error: ' + netErr.message.slice(0, 150), '');
    handleDiscoveryServiceBypass_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloCompanySearch network/timeout error: ' + netErr.message, false);
    return [];
  }

  if (resp.code < 200 || resp.code >= 300 || resp.parsed.error) {
    const errText = String(resp.parsed.error || resp.parsed.message || resp.text || '').slice(0, 180);
    const exhausted = isDiscoveryCreditExhaustedResponse_(resp.code, resp.text, errText);
    logDiscoveryB2bUsage_(campaignId, clientName, 'Apollo Company Search', 'ApolloCompanySearch', resp.code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'HTTP ' + resp.code + ': ' + errText.slice(0, 130), '');
    if (runtimeState) {
      if (exhausted || resp.code === 401 || resp.code === 403) runtimeState.b2bExhausted['Apollo.io'] = true;
      handleDiscoveryServiceBypass_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloCompanySearch bypassed (HTTP ' + resp.code + ': ' + errText.slice(0, 130) + ')', exhausted, (!exhausted && (resp.code === 401 || resp.code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const rawCompanies = (Array.isArray(resp.parsed.accounts) && resp.parsed.accounts.length)
    ? resp.parsed.accounts
    : (Array.isArray(resp.parsed.organizations) ? resp.parsed.organizations : []);

  logDiscoveryB2bUsage_(
    campaignId,
    clientName,
    'Apollo Company Search',
    'ApolloCompanySearch',
    resp.code,
    0,
    rawCompanies.length,
    'SUCCESS',
    'Found: ' + rawCompanies.length + ' company candidate(s) (0 credits)',
    ''
  );

  return rawCompanies.map(function(item) {
    return normalizeDiscoveryB2bCandidate_(item, 'Apollo.io');
  }).filter(Boolean);
}

function mapDiscoveryCountriesToIso2_(rawCountryStr) {
  const tokens = splitTargetingList_(rawCountryStr, true);
  if (!tokens.length) return [];
  const isoMap = {
    'united states': 'US', 'united states of america': 'US', 'usa': 'US', 'us': 'US', 'u.s.': 'US', 'u.s.a.': 'US',
    'canada': 'CA', 'ca': 'CA',
    'united kingdom': 'GB', 'uk': 'GB', 'u.k.': 'GB', 'great britain': 'GB', 'england': 'GB',
    'germany': 'DE', 'deutschland': 'DE', 'france': 'FR', 'sweden': 'SE', 'norway': 'NO',
    'denmark': 'DK', 'finland': 'FI', 'netherlands': 'NL', 'holland': 'NL', 'ireland': 'IE',
    'switzerland': 'CH', 'belgium': 'BE', 'austria': 'AT', 'spain': 'ES', 'italy': 'IT',
    'portugal': 'PT', 'poland': 'PL', 'australia': 'AU', 'new zealand': 'NZ',
    'singapore': 'SG', 'india': 'IN', 'japan': 'JP', 'mexico': 'MX', 'brazil': 'BR'
  };
  const codes = [];
  const seen = {};
  for (let i = 0; i < tokens.length; i++) {
    const clean = String(tokens[i] || '').replace(/\bonly\b/gi, '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!clean) continue;
    if (clean === 'global' || clean === 'any' || clean === 'all' || clean === 'worldwide' ||
        clean === 'europe' || clean === 'eu' || clean === 'european union' || clean === 'north america') {
      return [];
    }
    const iso = isoMap[clean];
    if (!iso) return [];
    if (!seen[iso]) {
      seen[iso] = true;
      codes.push(iso);
    }
  }
  return codes;
}

function mapSizeRangeToHunterHeadcounts_(sizeStr) {
  const empRange = parseEmployeeSizeRange_(sizeStr);
  if (!empRange) return [];
  const maxVal = empRange.max || Infinity;
  const bands = [
    { label: '1-10', min: 1, max: 10 },
    { label: '11-50', min: 11, max: 50 },
    { label: '51-200', min: 51, max: 200 },
    { label: '201-500', min: 201, max: 500 },
    { label: '501-1000', min: 501, max: 1000 },
    { label: '1001-5000', min: 1001, max: 5000 },
    { label: '5001-10000', min: 5001, max: 10000 },
    { label: '10001+', min: 10001, max: Infinity }
  ];
  return bands.filter(function(b) {
    return b.max >= empRange.min && b.min <= maxVal;
  }).map(function(b) { return b.label; });
}

/**
 * Hunter.io Discover (POST /v2/discover) — Free ($0.00) company discovery endpoint.
 */
function callHunterCompanyDiscover_(apiKey, config, targetCount, runtimeState, excludedDomains) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['Hunter.io'])) return [];
  const campaignId = config.id;
  const clientName = config.department;

  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });
  }

  const url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterDiscoverUrl)
    ? APP_CONFIG.hunterDiscoverUrl
    : 'https://api.hunter.io/v2/discover';

  const queryParts = [];
  if (config.industry) queryParts.push(config.industry);
  queryParts.push('companies');
  if (config.country) queryParts.push('in ' + config.country);
  if (config.size) queryParts.push('with ' + config.size);
  if (config.searchKeywords) queryParts.push('related to ' + config.searchKeywords);
  const nlQuery = queryParts.join(' ').replace(/\s+/g, ' ').trim().slice(0, 280);

  const structuredBody = { query: nlQuery, limit: 100 };
  const isoCountries = mapDiscoveryCountriesToIso2_(config.country);
  if (isoCountries.length > 0) {
    structuredBody.headquarters_location = {
      include: isoCountries.slice(0, 5).map(function(c) { return { country: c }; })
    };
  }
  const hunterHeadcounts = mapSizeRangeToHunterHeadcounts_(config.size);
  if (hunterHeadcounts.length > 0) {
    structuredBody.headcount = hunterHeadcounts;
  }
  const cleanExcludes = Array.isArray(excludedDomains)
    ? excludedDomains.map(function(d) { return extractDiscoveryDomainFromUrl_(d); }).filter(Boolean).slice(0, 100)
    : [];
  if (cleanExcludes.length > 0) {
    structuredBody.organization = { exclude: { domain: cleanExcludes } };
  }
  const hasStructuredFilters = Boolean(
    structuredBody.headquarters_location || structuredBody.headcount || structuredBody.organization
  );

  function postHunterDiscover(bodyObj) {
    const r = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'X-API-KEY': apiKey, Accept: 'application/json' },
      payload: JSON.stringify(bodyObj),
      timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_,
      muteHttpExceptions: true
    });
    const c = r.getResponseCode();
    const t = r.getContentText() || '';
    let p = {};
    try { p = JSON.parse(t || '{}'); } catch (e) {}
    return { code: c, text: t, parsed: p };
  }

  let resp;
  try {
    resp = postHunterDiscover(structuredBody);
    if (hasStructuredFilters && (resp.code === 400 || resp.code === 403 || resp.code === 422 || resp.parsed.errors)) {
      const errLower = (JSON.stringify(resp.parsed.errors || '') + ' ' + resp.text).toLowerCase();
      if (resp.code !== 401 && errLower.indexOf('api key') < 0 && errLower.indexOf('invalid key') < 0) {
        resp = postHunterDiscover({ query: nlQuery, limit: 100 });
      }
    }
  } catch (netErr) {
    logDiscoveryB2bUsage_(campaignId, clientName, 'Hunter Discover', 'HunterDiscover', 500, 0, 0, 'ERROR', 'Network/Timeout error: ' + netErr.message.slice(0, 150), '');
    handleDiscoveryServiceBypass_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterDiscover network/timeout error: ' + netErr.message, false);
    return [];
  }

  const code = resp.code;
  const text = resp.text;
  const parsed = resp.parsed;

  if (code < 200 || code >= 300 || parsed.errors) {
    const errText = parsed.errors ? JSON.stringify(parsed.errors) : text.slice(0, 180);
    const exhausted = isDiscoveryCreditExhaustedResponse_(code, text, errText);
    logDiscoveryB2bUsage_(campaignId, clientName, 'Hunter Discover', 'HunterDiscover', code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'HTTP ' + code + ': ' + errText.slice(0, 130), '');
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) runtimeState.b2bExhausted['Hunter.io'] = true;
      handleDiscoveryServiceBypass_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterDiscover bypassed (HTTP ' + code + ': ' + errText.slice(0, 130) + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const rawList = Array.isArray(parsed.data) ? parsed.data : [];
  logDiscoveryB2bUsage_(
    campaignId,
    clientName,
    'Hunter Discover',
    'HunterDiscover',
    code,
    0,
    rawList.length,
    'SUCCESS',
    'Query: "' + nlQuery.slice(0, 80) + '" | Found: ' + rawList.length + ' (0 credits)',
    ''
  );

  return rawList.map(function(item) {
    return normalizeDiscoveryB2bCandidate_(item, 'Hunter.io');
  }).filter(Boolean);
}

/**
 * People Data Labs Company Search (POST /v5/company/search) — $0.100 per returned record.
 */
function callPdlCompanySearch_(apiKey, config, targetCount, runtimeState, excludedDomains) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['People Data Labs'])) return [];
  const campaignId = config.id;
  const clientName = config.department;

  const pdlUnitCost = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('PDL Company', 1, 0, 'PDL Company')) || 0.100)
    : 0.100;

  let pdlSize = Math.min(8, Math.max(1, targetCount));

  if (typeof getClientBudgetSummary_ === 'function') {
    const summary = getClientBudgetSummary_(campaignId, clientName, runtimeState ? runtimeState.spreadsheet : null);
    const maxAffordable = Math.floor(Math.max(0, summary.remainingUsd - 0.05) / pdlUnitCost);
    if (maxAffordable < 1) {
      handleDiscoveryServiceBypass_(
        runtimeState,
        'People Data Labs',
        clientName,
        campaignId,
        'Remaining daily budget ($' + summary.remainingUsd.toFixed(4) + ') saved for AI synthesis — PDL Company Search bypassed.',
        false
      );
      runtimeState.b2bExhausted['People Data Labs'] = true;
      return [];
    }
    pdlSize = Math.min(pdlSize, maxAffordable);
  }

  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, {
      reserveUsd: Number((pdlSize * pdlUnitCost).toFixed(4))
    });
  }

  const url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.pdlCompanySearchUrl)
    ? APP_CONFIG.pdlCompanySearchUrl
    : 'https://api.peopledatalabs.com/v5/company/search';

  const countries = normalizeDiscoveryCountriesForB2b_(config.country).map(function(c) { return c.toLowerCase(); });
  const industries = splitTargetingList_(config.industry, false);
  const keywords = splitTargetingList_(config.searchKeywords, false);
  const empRange = parseEmployeeSizeRange_(config.size);

  const mustClauses = [{ exists: { field: 'website' } }];
  if (countries.length > 0) {
    mustClauses.push({ terms: { 'location.country': countries.slice(0, 5) } });
  }
  if (empRange) {
    const empFilter = { gte: empRange.min };
    if (empRange.max) empFilter.lte = empRange.max;
    mustClauses.push({ range: { employee_count: empFilter } });
  }

  const shouldClauses = [];
  industries.slice(0, 3).forEach(function(ind) {
    shouldClauses.push({ match: { industry: ind } });
  });
  keywords.slice(0, 3).forEach(function(kw) {
    shouldClauses.push({ match: { tags: kw } });
    shouldClauses.push({ match: { summary: kw } });
  });

  const esBool = { must: mustClauses };
  const pdlExcluded = Array.isArray(excludedDomains)
    ? excludedDomains.map(function(d) { return extractDiscoveryDomainFromUrl_(d); }).filter(Boolean).slice(0, 200)
    : [];
  if (pdlExcluded.length > 0) {
    esBool.must_not = [{ terms: { website: pdlExcluded } }];
  }
  if (shouldClauses.length > 0) {
    esBool.should = shouldClauses;
    esBool.minimum_should_match = 1;
  }

  const body = {
    query: { bool: esBool },
    size: pdlSize
  };

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'X-Api-Key': apiKey, Accept: 'application/json' },
      payload: JSON.stringify(body),
      timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_,
      muteHttpExceptions: true
    });
    code = res.getResponseCode();
    text = res.getContentText() || '';
  } catch (netErr) {
    logDiscoveryB2bUsage_(campaignId, clientName, 'PDL Company', 'PdlCompanySearch', 500, 0, 0, 'ERROR', 'Network/Timeout error: ' + netErr.message.slice(0, 150), reservationId);
    handleDiscoveryServiceBypass_(runtimeState, 'People Data Labs', clientName, campaignId, 'PdlCompanySearch network/timeout error: ' + netErr.message, false);
    return [];
  }

  if (code === 404) {
    logDiscoveryB2bUsage_(campaignId, clientName, 'PDL Company', 'PdlCompanySearch', 404, 0, 0, 'MISS', 'No matching PDL company records (0 credits)', reservationId);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}

  if (code < 200 || code >= 300 || parsed.error) {
    const errText = parsed.error ? JSON.stringify(parsed.error) : text.slice(0, 180);
    const exhausted = isDiscoveryCreditExhaustedResponse_(code, text, errText);
    logDiscoveryB2bUsage_(campaignId, clientName, 'PDL Company', 'PdlCompanySearch', code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'HTTP ' + code + ': ' + errText.slice(0, 130), reservationId);
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) runtimeState.b2bExhausted['People Data Labs'] = true;
      handleDiscoveryServiceBypass_(runtimeState, 'People Data Labs', clientName, campaignId, 'PdlCompanySearch bypassed (HTTP ' + code + ': ' + errText.slice(0, 130) + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const records = Array.isArray(parsed.data) ? parsed.data : [];
  logDiscoveryB2bUsage_(
    campaignId,
    clientName,
    'PDL Company',
    'PdlCompanySearch',
    code,
    records.length,
    records.length,
    'SUCCESS',
    'Returned: ' + records.length + ' record(s) (billed ' + records.length + ' company credit(s))',
    reservationId
  );

  return records.map(function(item) {
    return normalizeDiscoveryB2bCandidate_(item, 'People Data Labs');
  }).filter(Boolean);
}

/**
 * Custom HTTPS B2B Company Search ($0.025 per call).
 */
function callCustomB2bCompanySearch_(apiKey, endpointUrl, config, targetCount, excludedDomains, runtimeState) {
  if (!apiKey || !endpointUrl || (runtimeState && runtimeState.b2bExhausted['Custom B2B'])) return [];
  const campaignId = config.id;
  const clientName = config.department;

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('Custom B2B', 1, 0, 'Custom B2B')) || 0.025)
    : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(endpointUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' },
      payload: JSON.stringify({
        action: 'company_discovery',
        countries: config.country || '',
        industries: config.industry || '',
        sizeRange: config.size || '',
        keywords: config.searchKeywords || '',
        customNeeds: config.customBusinessNeeds || '',
        limit: Math.min(25, Math.max(1, targetCount)),
        excludedDomains: excludedDomains || []
      }),
      timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_,
      muteHttpExceptions: true
    });
    code = res.getResponseCode();
    text = res.getContentText() || '';
  } catch (netErr) {
    logDiscoveryB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bCompanySearch', 500, 0, 0, 'ERROR', 'Network/Timeout error: ' + netErr.message.slice(0, 150), reservationId);
    handleDiscoveryServiceBypass_(runtimeState, 'Custom B2B', clientName, campaignId, 'CustomB2bCompanySearch network/timeout error: ' + netErr.message, false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    const errText = String(parsed.error || text || '').slice(0, 180);
    const exhausted = isDiscoveryCreditExhaustedResponse_(code, text, errText);
    logDiscoveryB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bCompanySearch', code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'HTTP ' + code + ': ' + errText.slice(0, 130), reservationId);
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) runtimeState.b2bExhausted['Custom B2B'] = true;
      handleDiscoveryServiceBypass_(runtimeState, 'Custom B2B', clientName, campaignId, 'CustomB2bCompanySearch bypassed (HTTP ' + code + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const rawList = Array.isArray(parsed.companies) ? parsed.companies
    : (Array.isArray(parsed.data) ? parsed.data : (Array.isArray(parsed.results) ? parsed.results : []));
  logDiscoveryB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bCompanySearch', code, 1, rawList.length, 'SUCCESS', 'Found: ' + rawList.length, reservationId);

  return rawList.map(function(item) {
    return normalizeDiscoveryB2bCandidate_(item, 'Custom B2B');
  }).filter(Boolean);
}

/**
 * Orchestrates Stage 1 B2B Company Discovery.
 */
function fetchDiscoveryB2bCandidates_(config, b2bPlan, remainingNeeded, existingCompanies, suppressedDomains, runtimeState) {
  const result = { candidates: [], providersUsed: [] };
  if (!b2bPlan || !Array.isArray(b2bPlan.providers) || !b2bPlan.providers.length) return result;

  const targetPool = Math.min(8, Math.max(1, remainingNeeded));
  const syntheticExisting = (existingCompanies || []).map(function(item) {
    return {
      'Campaign ID': config.id,
      'Company Name': item.companyName,
      'Domain': item.domain
    };
  });
  const excludedDomains = Object.keys(suppressedDomains || {}).concat(
    (existingCompanies || []).map(function(e) { return e.domain; }).filter(Boolean)
  );

  for (let i = 0; i < b2bPlan.providers.length; i++) {
    if (result.candidates.length >= targetPool) break;
    const prov = b2bPlan.providers[i];
    if (!prov || !prov.key || (runtimeState && runtimeState.b2bExhausted[prov.name])) continue;

    const slotsLeft = Math.min(8, Math.max(1, targetPool - result.candidates.length));
    let fetched = [];
    if (prov.name === 'Apollo.io') {
      fetched = callApolloCompanySearch_(prov.key, config, slotsLeft, runtimeState, excludedDomains.length);
    } else if (prov.name === 'Hunter.io') {
      fetched = callHunterCompanyDiscover_(prov.key, config, slotsLeft, runtimeState, excludedDomains);
    } else if (prov.name === 'People Data Labs') {
      fetched = callPdlCompanySearch_(prov.key, config, slotsLeft, runtimeState, excludedDomains);
    } else if (prov.name.toLowerCase().indexOf('custom') >= 0) {
      fetched = callCustomB2bCompanySearch_(prov.key, prov.endpoint, config, slotsLeft, excludedDomains, runtimeState);
    }

    if (fetched.length > 0 && result.providersUsed.indexOf(prov.name) < 0) {
      result.providersUsed.push(prov.name);
    }

    fetched.forEach(function(cand) {
      if (result.candidates.length >= targetPool) return;
      if (isDiscoveryDomainSuppressed_(cand.domain, suppressedDomains)) return;
      if (isDuplicateCompanyInCampaign_(cand.companyName, cand.domain, syntheticExisting, config.id)) return;

      // Universal $0.00 ICP pre-filter across ALL B2B providers before Search API or AI spend
      if (!isDiscoveryMissingFact_(cand.headquarters) && !isCandidateCountryWithinTarget_(cand.headquarters, config.country)) return;
      if (!isDiscoveryMissingFact_(cand.employeeSize) && !isCandidateSizeWithinTarget_(cand.employeeSize, config.size)) return;
      if (!isDiscoveryMissingFact_(cand.industry) && !isCandidateIndustryWithinTarget_(cand.industry, config.industry)) return;

      syntheticExisting.push({
        'Campaign ID': config.id,
        'Company Name': cand.companyName,
        'Domain': cand.domain
      });
      result.candidates.push(cand);
    });
  }

  return result;
}

/**
 * ============================================================================
 * STAGE 2: SEARCH API TRIGGER & EVIDENCE ENRICHMENT (ZERO @DOMAIN PATTERNS)
 * ============================================================================
 */

function buildDiscoverySearchQueries_(config, b2bCandidates, remainingNeeded) {
  const queries = [];
  const countries = splitTargetingList_(config.country, true);
  const industries = splitTargetingList_(config.industry, false);
  const kwRaw = splitTargetingList_(config.searchKeywords, false);

  const kwTerms = kwRaw.slice(0, 4).map(function(k) { return '"' + k.replace(/"/g, '') + '"'; });
  const triggerClause = kwTerms.length > 0
    ? ('(' + kwTerms.join(' OR ') + ')')
    : '("announcement" OR "initiative" OR "expansion" OR "compliance" OR "platform")';

  const hasEnoughB2b = Array.isArray(b2bCandidates) && b2bCandidates.length >= remainingNeeded;

  if (!hasEnoughB2b) {
    const indPart = industries.slice(0, 2).map(function(i) { return '"' + i.replace(/"/g, '') + '"'; }).join(' OR ');
    const geoPart = countries.slice(0, 2).map(function(c) { return '"' + c.replace(/"/g, '') + '"'; }).join(' OR ');
    const broadParts = [];
    if (indPart) broadParts.push('(' + indPart + ')');
    if (geoPart) broadParts.push('(' + geoPart + ')');
    broadParts.push(triggerClause);
    broadParts.push('(company OR news OR report OR initiative)');
    queries.push({
      label: 'SearchCompanyTriggers',
      query: broadParts.join(' ')
    });
  }

  if (Array.isArray(b2bCandidates) && b2bCandidates.length > 0) {
    const maxDomainQueries = hasEnoughB2b ? 2 : 1;
    const chunkSize = 4;
    const domains = b2bCandidates.map(function(c) { return c.domain; }).filter(Boolean);
    for (let q = 0; q < maxDomainQueries && (q * chunkSize) < domains.length; q++) {
      const slice = domains.slice(q * chunkSize, (q + 1) * chunkSize);
      const siteGroup = '(' + slice.map(function(d) { return 'site:' + d; }).join(' OR ') + ')';
      queries.push({
        label: 'SearchB2bAccountTriggers',
        query: siteGroup + ' ' + triggerClause
      });
    }
  }

  return queries;
}

function callDiscoverySearchApi_(searchProviderName, apiKey, searchEndpoint, queryText, glCode, campaignId, clientName, opLabel, runtimeState) {
  if (runtimeState && runtimeState.searchExhausted) return [];

  const pLow = String(searchProviderName || '').toLowerCase();
  let serviceLogName = 'Serper', url = '', fetchOpts = {};

  if (pLow.indexOf('searchapi') >= 0) {
    serviceLogName = 'SearchAPI.io';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.searchApiIoUrl) ? APP_CONFIG.searchApiIoUrl : 'https://www.searchapi.io/api/v1/search';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en' + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' }, timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_, muteHttpExceptions: true };
  } else if (pLow.indexOf('serpapi') >= 0) {
    serviceLogName = 'SerpApi';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serpApiSearchUrl) ? APP_CONFIG.serpApiSearchUrl : 'https://serpapi.com/search.json';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en&api_key=' + encodeURIComponent(apiKey) + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_, muteHttpExceptions: true };
  } else if (pLow.indexOf('custom') >= 0) {
    serviceLogName = 'Custom Search';
    url = searchEndpoint;
    fetchOpts = {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify({ query: queryText, gl: glCode || '' }),
      timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_,
      muteHttpExceptions: true
    };
  } else {
    serviceLogName = 'Serper';
    url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperSearchUrl) ? APP_CONFIG.serperSearchUrl : 'https://google.serper.dev/search';
    const payload = { q: queryText, num: 10, hl: 'en' };
    if (glCode) payload.gl = glCode;
    fetchOpts = { method: 'post', contentType: 'application/json', headers: { 'X-API-KEY': apiKey }, payload: JSON.stringify(payload), timeoutSeconds: DISCOVERY_REST_TIMEOUT_SECONDS_, muteHttpExceptions: true };
  }

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_(serviceLogName, 1, 0, serviceLogName)) || 0.015)
    : 0.015;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(url, fetchOpts);
    code = res.getResponseCode();
    text = res.getContentText() || '';
  } catch (netErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: campaignId, clientName: clientName, serviceName: serviceLogName,
        operation: opLabel || 'DiscoveryGoogleSearch', httpStatus: 500, inputUnits: 0, outputUnits: 0,
        status: 'ERROR', details: 'Network/Timeout error: ' + netErr.toString().slice(0, 150), modelName: serviceLogName,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    handleDiscoveryServiceBypass_(runtimeState, serviceLogName, clientName, campaignId, (opLabel || 'Search') + ' bypassed (Network/Timeout error: ' + netErr.message.slice(0, 120) + ')', false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}

  if (code < 200 || code >= 300 || parsed.error) {
    const errText = parsed.error ? String(parsed.error) : (parsed.message ? String(parsed.message) : text.slice(0, 180));
    const exhausted = isDiscoveryCreditExhaustedResponse_(code, text, errText);
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: campaignId, clientName: clientName, serviceName: serviceLogName,
        operation: opLabel || 'DiscoveryGoogleSearch', httpStatus: code, inputUnits: 0, outputUnits: 0,
        status: exhausted ? 'OUT_OF_CREDITS' : 'ERROR',
        details: 'Query: ' + queryText.slice(0, 90) + ' | HTTP ' + code + ': ' + errText.slice(0, 130),
        modelName: serviceLogName, reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) runtimeState.searchExhausted = true;
      handleDiscoveryServiceBypass_(runtimeState, serviceLogName, clientName, campaignId, (opLabel || 'Search') + ' bypassed (HTTP ' + code + ': ' + errText.slice(0, 130) + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const rawItems = Array.isArray(parsed.organic) ? parsed.organic
    : (Array.isArray(parsed.organic_results) ? parsed.organic_results : (Array.isArray(parsed.results) ? parsed.results : []));
  const normalized = rawItems.map(function(item) {
    return {
      link: String(item.link || item.url || '').trim(),
      title: String(item.title || '').trim(),
      snippet: String(item.snippet || item.description || '').trim(),
      queryUsed: queryText
    };
  }).filter(function(item) { return Boolean(item.link); });

  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: campaignId, clientName: clientName, serviceName: serviceLogName,
      operation: opLabel || 'DiscoveryGoogleSearch', httpStatus: code, inputUnits: 1, outputUnits: normalized.length,
      status: 'SUCCESS', details: 'Query: ' + queryText.slice(0, 110) + ' | Results: ' + normalized.length,
      modelName: serviceLogName, reservationId: reservationId
    });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }

  return normalized;
}

function fetchDiscoverySearchContext_(ss, config, b2bCandidates, remainingNeeded, suppressedDomains, runtimeState) {
  const empty = { enabled: false, provider: 'None', hasResults: false, results: [], verifiedUrls: {}, queries: [] };
  if (runtimeState && runtimeState.searchExhausted) return empty;

  const searchProviderName = String((config && config.searchProvider) || 'None (AI Grounding Only)').trim();
  const sLow = searchProviderName.toLowerCase();
  if (!searchProviderName || sLow === 'none' || sLow.indexOf('ai grounding') >= 0) return empty;

  const candKeys = sLow.indexOf('searchapi') >= 0 ? ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY']
    : (sLow.indexOf('serpapi') >= 0 ? ['SERPAPI_API_KEY', 'SEARCH_API_KEY']
      : (sLow.indexOf('custom') >= 0 ? ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY']
        : [(typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperApiKeyProperty) ? APP_CONFIG.serperApiKeyProperty : 'SERPER_API_KEY']));
  const keyInfo = resolveDiscoveryClientSecret_(ss, candKeys, config.id, config.department, searchProviderName);
  if (!keyInfo.key) return empty;

  const glCode = (typeof mapCountryToSerperGl_ === 'function') ? mapCountryToSerperGl_(config.country || '') : '';
  const queryJobs = buildDiscoverySearchQueries_(config, b2bCandidates, remainingNeeded);
  const results = [];
  const verifiedUrls = {};
  const queriesRun = [];

  for (let i = 0; i < queryJobs.length; i++) {
    if (runtimeState && runtimeState.searchExhausted) break;
    const job = queryJobs[i];
    queriesRun.push(job.query);
    const items = callDiscoverySearchApi_(
      searchProviderName,
      keyInfo.key,
      config.searchEndpoint || '',
      job.query,
      glCode,
      config.id,
      config.department,
      job.label,
      runtimeState
    );
    items.forEach(function(item) {
      const dom = extractDiscoveryDomainFromUrl_(item.link);
      if (dom && isDiscoveryDomainSuppressed_(dom, suppressedDomains)) return;
      const normUrl = (typeof normalizeSourceUrl_ === 'function') ? normalizeSourceUrl_(item.link) : item.link.replace(/\/+$/, '').toLowerCase();
      if (!verifiedUrls[normUrl]) {
        verifiedUrls[normUrl] = job.query;
        results.push(item);
      }
    });
  }

  return {
    enabled: true,
    provider: searchProviderName,
    hasResults: results.length > 0,
    results: results,
    verifiedUrls: verifiedUrls,
    queries: queriesRun
  };
}

/**
 * ============================================================================
 * MENU & SIDEBAR ENTRY POINTS
 * ============================================================================
 */

function runCompanyDiscoveryFromSidebar(campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const spreadsheet = getDiscoverySpreadsheet_();
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(5000)) {
    return { success: false, message: 'A research run is already in progress. Please wait.' };
  }

  try {
    return executeCompanyDiscoveryBatch_(spreadsheet, campaignId);
  } finally {
    lock.releaseLock();
  }
}

function executeCompanyDiscoveryBatch_(ss, campaignId, options) {
  const spreadsheet = ss || getDiscoverySpreadsheet_();
  const opts = options || {};
  let resolvedCampaignId = String(campaignId || '').trim();
  let resolvedClientName = '';

  try {
    const defaultDeadlineMs = Date.now() + DISCOVERY_AI_BATCH_BUDGET_MS_;
    const optDeadline = Number(opts.deadlineMs);
    const batchDeadlineMs = (isFinite(optDeadline) && optDeadline > 0)
      ? Math.min(defaultDeadlineMs, optDeadline)
      : defaultDeadlineMs;
    const activeCampaignId = resolvedCampaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '');
    if (!activeCampaignId) {
      return { success: false, message: 'No Campaign ID provided and no Active Campaign is selected. Save or select a campaign first.' };
    }
    resolvedCampaignId = activeCampaignId;
    const config = getCampaignConfigurationRecord_(spreadsheet, activeCampaignId);

    if (!config || !config.id) {
      return { success: false, message: 'No configuration found for Campaign ID: ' + activeCampaignId };
    }

    resolvedCampaignId = config.id;
    resolvedClientName = config.department || '';

    if (typeof assertCampaignRunnable_ === 'function') {
      assertCampaignRunnable_(spreadsheet, config.id, {
        allowDraft: true,
        actionLabel: 'Company Discovery'
      });
    }

    const parsedLimit = Number(config.companyLimit);
    const companyLimit = (isFinite(parsedLimit) && parsedLimit > 0)
      ? Math.max(1, Math.floor(parsedLimit))
      : 5;
    const existingCompanies = getExistingCampaignCompanies_(spreadsheet, config.id);
    const existingCount = countActiveDiscoveryCompanies_(existingCompanies);
    const remainingNeeded = Math.max(0, companyLimit - existingCount);

    if (remainingNeeded === 0) {
      return {
        success: true,
        count: 0,
        alreadyAtLimit: true,
        activeTotal: existingCount,
        companyLimit: companyLimit,
        remainingNeeded: 0,
        message: 'No new companies added: Campaign ' + config.id + ' already has ' + existingCount +
          ' active company record(s) (Qualified or Needs Review), meeting your Discovery Limit of ' + companyLimit +
          '. Increase Discovery Limit above ' + existingCount + ' in the Control Panel to discover more.'
      };
    }

    const batchTarget = Math.min(8, remainingNeeded);

    // Stage 0: Fail-closed budget & AI key check before spending any Search/B2B credits
    validateDiscoveryPreRunGuardrails_(spreadsheet, config);

    const provider = String(config.aiProvider || 'GEMINI').toUpperCase();
    const model = resolveAiModel_(provider, config.aiModel);
    const aiLabel = provider === 'OPENAI' ? 'OpenAI (' + model + ')' : 'Google Gemini (' + model + ')';

    logDiscoveryExecutionEvent_(
      spreadsheet,
      config.id,
      'COMPANY_DISCOVERY_START',
      aiLabel + ' / ' + (config.b2bDbProvider || 'None') + ' / ' + (config.searchProvider || 'None'),
      'INFO',
      '[' + config.department + '] Starting discovery for ' + batchTarget + ' net-new company(s) (Existing: ' + existingCount + ', Target Remaining: ' + remainingNeeded + ', Cap: ' + companyLimit + ').'
    );

    const runtimeState = {
      spreadsheet: spreadsheet,
      searchExhausted: false,
      b2bExhausted: {},
      warnings: [],
      warnedServices: {}
    };

    const suppressedDomains = loadDiscoverySuppressedDomains_(spreadsheet, config.department);
    const b2bPlan = resolveDiscoveryB2bPlan_(spreadsheet, config, runtimeState);
    runDiscoveryServiceCreditChecks_(spreadsheet, config, runtimeState, b2bPlan);

    // Stage 1: B2B Database Company Discovery
    const b2bResult = fetchDiscoveryB2bCandidates_(config, b2bPlan, batchTarget, existingCompanies, suppressedDomains, runtimeState);

    // Stage 2: Search API Trigger & Evidence Discovery
    const searchContext = fetchDiscoverySearchContext_(spreadsheet, config, b2bResult.candidates, batchTarget, suppressedDomains, runtimeState);

    // Stage 3: Primary AI Evaluation, Scoring & Gap-Filling
    const useAiWebSearch = !searchContext.hasResults;
    const promptCandidateCount = (existingCompanies.length > 0 || b2bResult.candidates.length < batchTarget)
      ? Math.min(25, batchTarget + 2)
      : batchTarget;

    const prompt = buildCompanyDiscoveryPrompt_(
      config,
      promptCandidateCount,
      existingCompanies,
      batchTarget,
      suppressedDomains,
      b2bResult.candidates,
      searchContext
    );

    const stackParts = [];
    if (b2bResult.providersUsed.length > 0) stackParts.push(b2bResult.providersUsed.join(' / '));
    if (searchContext.hasResults) stackParts.push(searchContext.provider.split(' ')[0]);
    stackParts.push(aiLabel);
    const discoveryMethodLabel = stackParts.join(' + ');

    const aiResponse = executeAiDiscoveryCall_({
      campaignId: config.id,
      clientName: config.department,
      provider: provider,
      model: model,
      prompt: prompt,
      enableWebSearch: useAiWebSearch,
      json: true,
      operation: 'CompanyDiscovery',
      deadlineMs: batchDeadlineMs,
      spreadsheet: spreadsheet
    });

    const groundingWarn = checkAndLogDiscoveryGroundingBypass_(spreadsheet, config, provider, aiResponse, useAiWebSearch, runtimeState);
    if (groundingWarn && runtimeState.warnings.indexOf(groundingWarn) < 0) {
      runtimeState.warnings.push(groundingWarn);
    }

    const discoveredCompanies = extractDiscoveredCompaniesList_(aiResponse);

    if (!discoveredCompanies.length) {
      const preview = String(aiResponse && aiResponse.text ? aiResponse.text : '').replace(/\s+/g, ' ').slice(0, 160);
      Logger.log('Agent 1 returned 0 companies. Raw response preview: ' + preview);
      logDiscoveryExecutionEvent_(
        spreadsheet,
        config.id,
        'COMPANY_DISCOVERY_EMPTY',
        discoveryMethodLabel,
        'WARN',
        '[' + config.department + '] Returned 0 matching companies.' + (preview ? (' Preview: ' + preview) : '')
      );
      return {
        success: false,
        hasWarnings: runtimeState.warnings.length > 0,
        warnings: runtimeState.warnings,
        message: discoveryMethodLabel + ' found no matching companies. Broaden your criteria or custom business needs in the sidebar.' +
          (preview ? (' (Response: ' + preview + ')') : '') +
          (runtimeState.warnings.length ? ('\n\n' + runtimeState.warnings.join('\n')) : '')
      };
    }

    const addedCount = saveDiscoveredCompanies_(
      spreadsheet,
      config.id,
      discoveredCompanies,
      config,
      discoveryMethodLabel,
      aiResponse,
      batchTarget,
      suppressedDomains,
      b2bResult.candidates,
      searchContext,
      runtimeState
    );
    updateCampaignDiscoveryCounts_(spreadsheet, config.id);

    const activeTotalAfterRun = addedCount > 0
      ? countActiveDiscoveryCompanies_(getExistingCampaignCompanies_(spreadsheet, config.id))
      : existingCount;
    const modelNote = (aiResponse && aiResponse.modelUsed && aiResponse.modelUsed !== model)
      ? (' (AI fallback model: ' + aiResponse.modelUsed + ')')
      : '';
    logDiscoveryExecutionEvent_(
      spreadsheet,
      config.id,
      'COMPANY_DISCOVERY_COMPLETE',
      discoveryMethodLabel,
      addedCount > 0 ? 'SUCCESS' : 'WARN',
      '[' + config.department + '] Added ' + addedCount + ' net-new company record(s) (Active campaign total: ' +
      activeTotalAfterRun + '/' + companyLimit + ')' + modelNote + '.'
    );

    if (typeof updateDashboardForActiveCampaign === 'function' &&
        typeof getStudioActiveCampaignId_ === 'function' &&
        config.id === getStudioActiveCampaignId_()) {
      updateDashboardForActiveCampaign(config.id);
    }

    const hasWarnings = runtimeState.warnings.length > 0;
    const warningSuffix = hasWarnings ? ('\n\n' + runtimeState.warnings.join('\n')) : '';

    if (addedCount === 0) {
      return {
        success: false,
        count: 0,
        activeTotal: activeTotalAfterRun,
        companyLimit: companyLimit,
        remainingNeeded: Math.max(0, companyLimit - activeTotalAfterRun),
        hasWarnings: hasWarnings,
        warnings: runtimeState.warnings,
        message: discoveryMethodLabel + ' returned only duplicate, suppressed, or placeholder companies for ' + config.id +
          '. Try running Discovery again or broadening your criteria.' + warningSuffix
      };
    }

    const stillRemainingAfterRun = Math.max(0, companyLimit - activeTotalAfterRun);
    const nextBatchHint = stillRemainingAfterRun > 0
      ? (' (' + stillRemainingAfterRun + ' more needed to reach your Discovery Limit of ' + companyLimit + ' — click Discover again for the next batch.)')
      : '';

    return {
      success: true,
      count: addedCount,
      activeTotal: activeTotalAfterRun,
      companyLimit: companyLimit,
      remainingNeeded: stillRemainingAfterRun,
      hasWarnings: hasWarnings,
      warnings: runtimeState.warnings,
      message: 'Discovered ' + addedCount + ' net-new company record(s) (Active campaign total: ' +
        activeTotalAfterRun + ' / ' + companyLimit + ') using ' + discoveryMethodLabel +
        ' for ' + config.department + '! Populated in "Company Database", "Company Intelligence", and "Research Evidence".' +
        nextBatchHint + warningSuffix
    };
  } catch (error) {
    Logger.log('Discovery Error: ' + error.stack);
    logDiscoveryFailureEvent_(spreadsheet, resolvedCampaignId, resolvedClientName, error);
    return { success: false, message: 'Discovery failed: ' + error.message };
  }
}

function runCompanyDiscoveryForSelectedCampaign() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  const spreadsheet = getDiscoverySpreadsheet_();
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(5000)) {
    if (ui) ui.alert('A research run is already in progress. Please wait for it to finish.');
    else Logger.log('A research run is already in progress.');
    return;
  }

  let resolvedCampaignId = '';
  let resolvedClientName = '';

  try {
    const batchDeadlineMs = Date.now() + DISCOVERY_AI_BATCH_BUDGET_MS_;
    const activeCampaignId = getActiveCampaignId_(spreadsheet, ui) || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '');
    if (!activeCampaignId) {
      const noCampMsg = 'No Active Campaign is selected. Save or select a campaign in the Control Panel first.';
      if (ui) ui.alert('Active Campaign Required', noCampMsg, ui.ButtonSet.OK);
      else Logger.log(noCampMsg);
      return;
    }

    resolvedCampaignId = activeCampaignId;
    const config = getCampaignConfigurationRecord_(spreadsheet, activeCampaignId);

    if (!config || !config.id) {
      if (ui) ui.alert('No configuration found for Campaign ID: ' + activeCampaignId);
      else Logger.log('No configuration found for Campaign ID: ' + activeCampaignId);
      return;
    }

    resolvedCampaignId = config.id;
    resolvedClientName = config.department || '';

    if (typeof assertCampaignRunnable_ === 'function') {
      assertCampaignRunnable_(spreadsheet, config.id, {
        allowDraft: true,
        actionLabel: 'Company Discovery'
      });
    }

    const parsedLimit = Number(config.companyLimit);
    const companyLimit = (isFinite(parsedLimit) && parsedLimit > 0)
      ? Math.max(1, Math.floor(parsedLimit))
      : 5;
    const existingCompanies = getExistingCampaignCompanies_(spreadsheet, config.id);
    const existingCount = countActiveDiscoveryCompanies_(existingCompanies);
    const remainingNeeded = Math.max(0, companyLimit - existingCount);

    if (remainingNeeded === 0) {
      const limitMsg = 'Campaign ' + config.id + ' already has ' + existingCount +
        ' active company record(s) (Qualified or Needs Review), meeting your Discovery Limit of ' + companyLimit + '.\n\n' +
        'To discover more companies, increase Discovery Limit above ' + existingCount +
        ' in the Campaign Control Panel (or remove unwanted/duplicate rows first).';
      if (ui) ui.alert('Discovery Limit Reached', limitMsg, ui.ButtonSet.OK);
      else Logger.log(limitMsg);
      return;
    }

    const batchTarget = Math.min(8, remainingNeeded);

    validateDiscoveryPreRunGuardrails_(spreadsheet, config);

    const provider = String(config.aiProvider || 'GEMINI').toUpperCase();
    const model = resolveAiModel_(provider, config.aiModel);
    const aiLabel = provider === 'OPENAI' ? 'OpenAI (' + model + ')' : 'Google Gemini (' + model + ')';

    if (ui) {
      ui.alert(
        'Starting Company Discovery (Agent 1)',
        'Searching for ' + batchTarget + ' net-new company(s) (Existing: ' + existingCount + ', Target Cap: ' + companyLimit + ') for Campaign ' + config.id + ':\n' +
        '• Client / Owner: ' + config.department + '\n' +
        '• B2B DB: ' + (config.b2bDbProvider || 'None') + '\n' +
        '• Search API: ' + (config.searchProvider || 'None (AI Grounding Only)') + '\n' +
        '• Primary AI: ' + aiLabel + '\n' +
        '• Industry: ' + (config.industry || 'Any') + '\n' +
        '• Geography: ' + (config.country || 'Any') + '\n\n' +
        'Click OK to begin.',
        ui.ButtonSet.OK
      );
    }

    logDiscoveryExecutionEvent_(
      spreadsheet,
      config.id,
      'COMPANY_DISCOVERY_START',
      aiLabel + ' / ' + (config.b2bDbProvider || 'None') + ' / ' + (config.searchProvider || 'None'),
      'INFO',
      '[' + config.department + '] Starting discovery for ' + batchTarget + ' net-new company(s) (Existing: ' + existingCount + ', Target Remaining: ' + remainingNeeded + ', Cap: ' + companyLimit + ').'
    );

    const runtimeState = {
      spreadsheet: spreadsheet,
      searchExhausted: false,
      b2bExhausted: {},
      warnings: [],
      warnedServices: {}
    };

    const suppressedDomains = loadDiscoverySuppressedDomains_(spreadsheet, config.department);
    const b2bPlan = resolveDiscoveryB2bPlan_(spreadsheet, config, runtimeState);
    runDiscoveryServiceCreditChecks_(spreadsheet, config, runtimeState, b2bPlan);

    const b2bResult = fetchDiscoveryB2bCandidates_(config, b2bPlan, batchTarget, existingCompanies, suppressedDomains, runtimeState);
    const searchContext = fetchDiscoverySearchContext_(spreadsheet, config, b2bResult.candidates, batchTarget, suppressedDomains, runtimeState);
    const useAiWebSearch = !searchContext.hasResults;

    const stackParts = [];
    if (b2bResult.providersUsed.length > 0) stackParts.push(b2bResult.providersUsed.join(' / '));
    if (searchContext.hasResults) stackParts.push(searchContext.provider.split(' ')[0]);
    stackParts.push(aiLabel);
    const discoveryMethodLabel = stackParts.join(' + ');

    const promptCandidateCount = (existingCompanies.length > 0 || b2bResult.candidates.length < batchTarget)
      ? Math.min(25, batchTarget + 2)
      : batchTarget;

    const prompt = buildCompanyDiscoveryPrompt_(
      config,
      promptCandidateCount,
      existingCompanies,
      batchTarget,
      suppressedDomains,
      b2bResult.candidates,
      searchContext
    );

    const aiResponse = executeAiDiscoveryCall_({
      campaignId: config.id,
      clientName: config.department,
      provider: provider,
      model: model,
      prompt: prompt,
      enableWebSearch: useAiWebSearch,
      json: true,
      operation: 'CompanyDiscovery',
      deadlineMs: batchDeadlineMs,
      spreadsheet: spreadsheet
    });

    const groundingWarn = checkAndLogDiscoveryGroundingBypass_(spreadsheet, config, provider, aiResponse, useAiWebSearch, runtimeState);
    if (groundingWarn && runtimeState.warnings.indexOf(groundingWarn) < 0) {
      runtimeState.warnings.push(groundingWarn);
    }

    const discoveredCompanies = extractDiscoveredCompaniesList_(aiResponse);
    const warningSuffix = runtimeState.warnings.length ? ('\n\n' + runtimeState.warnings.join('\n')) : '';

    if (!discoveredCompanies.length) {
      const preview = String(aiResponse && aiResponse.text ? aiResponse.text : '').replace(/\s+/g, ' ').slice(0, 160);
      Logger.log('Agent 1 returned 0 companies. Raw response preview: ' + preview);
      logDiscoveryExecutionEvent_(
        spreadsheet,
        config.id,
        'COMPANY_DISCOVERY_EMPTY',
        discoveryMethodLabel,
        'WARN',
        '[' + config.department + '] Returned 0 matching companies.' + (preview ? (' Preview: ' + preview) : '')
      );
      if (ui) ui.alert(discoveryMethodLabel + ' did not return any companies matching the given criteria. Try broadening your criteria.' + warningSuffix);
      else Logger.log(discoveryMethodLabel + ' did not return any companies.');
      return;
    }

    const addedCount = saveDiscoveredCompanies_(
      spreadsheet,
      config.id,
      discoveredCompanies,
      config,
      discoveryMethodLabel,
      aiResponse,
      batchTarget,
      suppressedDomains,
      b2bResult.candidates,
      searchContext,
      runtimeState
    );
    updateCampaignDiscoveryCounts_(spreadsheet, config.id);

    const activeTotalAfterRun = addedCount > 0
      ? countActiveDiscoveryCompanies_(getExistingCampaignCompanies_(spreadsheet, config.id))
      : existingCount;
    const modelNote = (aiResponse && aiResponse.modelUsed && aiResponse.modelUsed !== model)
      ? (' (AI fallback model: ' + aiResponse.modelUsed + ')')
      : '';
    logDiscoveryExecutionEvent_(
      spreadsheet,
      config.id,
      'COMPANY_DISCOVERY_COMPLETE',
      discoveryMethodLabel,
      addedCount > 0 ? 'SUCCESS' : 'WARN',
      '[' + config.department + '] Added ' + addedCount + ' net-new company record(s) (Active campaign total: ' +
      activeTotalAfterRun + '/' + companyLimit + ')' + modelNote + '.'
    );

    if (typeof updateDashboardForActiveCampaign === 'function' &&
        typeof getStudioActiveCampaignId_ === 'function' &&
        config.id === getStudioActiveCampaignId_()) {
      updateDashboardForActiveCampaign(config.id);
    }

    const stillRemainingAfterRun = Math.max(0, companyLimit - activeTotalAfterRun);
    const nextBatchNote = stillRemainingAfterRun > 0
      ? ('\n' + stillRemainingAfterRun + ' more needed to reach your Discovery Limit of ' + companyLimit + ' — run Discover again for the next batch.')
      : '';

    if (ui) {
      if (addedCount === 0) {
        ui.alert(
          'No Net-New Companies Added',
          discoveryMethodLabel + ' returned only duplicate, suppressed, or placeholder companies for ' + config.id + '.\nTry running Discovery again or broadening your criteria.' + warningSuffix,
          ui.ButtonSet.OK
        );
      } else {
        ui.alert(
          'Company Discovery Complete',
          'Discovered and added ' + addedCount + ' net-new company record(s) (Active campaign total: ' +
          activeTotalAfterRun + ' / ' + companyLimit + ') to "Company Database", "Company Intelligence", and "Research Evidence" using ' +
          discoveryMethodLabel + ' for ' + config.department + '.' + nextBatchNote + '\n\n' +
          'Next Step: Review discovered companies in "Company Intelligence" / "Company Database" (set Human Review Status = "Accepted" or click "Approve Selected Companies"), then run "2. Run Persona Mapper" to find decision-makers and draft outreach.' + warningSuffix,
          ui.ButtonSet.OK
        );
      }
    } else {
      Logger.log('Company Discovery Complete: Added ' + addedCount + ' companies.');
    }
  } catch (error) {
    logDiscoveryFailureEvent_(spreadsheet, resolvedCampaignId, resolvedClientName, error);
    if (ui) ui.alert('Error during Company Discovery: ' + error.message);
    else Logger.log('Error during Company Discovery: ' + error.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Safely normalizes AI JSON outputs regardless of wrapper key or top-level array formatting.
 */
function extractDiscoveredCompaniesList_(aiResponse) {
  if (!aiResponse) return [];
  let payload = aiResponse.json;

  if (!payload && aiResponse.text && typeof parseGeminiJsonOutput_ === 'function') {
    payload = parseGeminiJsonOutput_(aiResponse.text);
  }
  if (!payload && aiResponse.text) {
    payload = parseDiscoveryJsonSafely_(aiResponse.text);
  }
  if (!payload) return [];

  if (Array.isArray(payload)) return payload;
  if (Array.isArray(payload.companies)) return payload.companies;
  if (Array.isArray(payload.Companies)) return payload.Companies;
  if (Array.isArray(payload.results)) return payload.results;
  if (Array.isArray(payload.data)) return payload.data;
  if (Array.isArray(payload.accounts)) return payload.accounts;
  if (payload.company && typeof payload.company === 'object') return [payload.company];

  return [];
}

/**
 * Builds the Structured Discovery & Qualification Prompt using Manual Business Needs & Triggers,
 * strict company-specific evidence extraction, and two component scores (Business Need Fit + ICP Fit).
 */
function buildCompanyDiscoveryPrompt_(config, limit, existingCompanies, remainingNeeded, suppressedDomains, b2bCandidates, searchContext) {
  const existingList = Array.isArray(existingCompanies) ? existingCompanies : [];
  const suppressedList = Object.keys(suppressedDomains || {});
  const b2bList = Array.isArray(b2bCandidates) ? b2bCandidates : [];
  const hasB2b = b2bList.length > 0;
  const hasSearch = Boolean(searchContext && searchContext.hasResults && Array.isArray(searchContext.results) && searchContext.results.length > 0);
  const targetNetNew = Number(remainingNeeded || limit || 1);
  const fitWeights = resolveSharedCompanyFitWeights_(config);
  const sizeTargetLabel = config.size ? (' (' + config.size + ')') : '';

  const lines = [
    'Act as the Senior B2B Account Research & Market Intelligence Agent.',
    'Your goal is to evaluate, score, and deliver REAL, active, operating enterprise or mid-market companies matching the campaign profile below.',
    '',
    'CAMPAIGN PARAMETERS:',
    '• Client / Account Owner: ' + config.department,
    '• Target Geographies / Countries: ' + (config.country || 'Any'),
    '• Target Industry Verticals: ' + (config.industry || 'Any'),
    '• Target Company Size (Headcount): ' + (config.size || 'Any'),
    '• Research Depth: ' + (config.researchDepth || 'Deep Persona'),
    '• Evidence Lookback Period: Last ' + (config.evidencePeriodMonths || 12) + ' months',
    '• Campaign Focus: ' + (config.campaignFocus || 'Not specified'),
    '• Search Keywords: ' + (config.searchKeywords || 'Not specified'),
    '• Scoring Weights: Business Need Fit = ' + fitWeights.bn + '% | ICP Fit = ' + fitWeights.icp + '%',
    '• Target Minimum Fit Score: ' + (config.minCompanyScore || 80) + ' out of 100',
    '• Manual Business Needs & Triggers (Primary Business-Need Criterion):',
    config.customBusinessNeeds || config.campaignFocus || 'Not specified',
    ''
  ];

  if (existingList.length > 0 || suppressedList.length > 0) {
    lines.push('STRICT EXCLUSION LIST (DO NOT RETURN ANY OF THESE):');
    existingList.forEach(function(item) {
      lines.push('• [Already Discovered] ' + item.companyName + (item.domain ? ' (' + item.domain + ')' : ''));
    });
    suppressedList.slice(0, 30).forEach(function(dom) {
      lines.push('• [Suppressed Domain] ' + dom);
    });
    lines.push('CRITICAL EXCLUSION RULE: Do NOT return any company or domain listed above, nor any division, subsidiary, business unit, affiliate, parent company, or alternate domain belonging to those same organizations.');
    lines.push('');
  }

  if (hasB2b) {
    lines.push('STAGE 1 B2B DATABASE VERIFIED CANDIDATES (PRIORITIZE & EVALUATE THESE FIRST):');
    b2bList.forEach(function(c) {
      lines.push(
        '• ' + c.companyName +
        ' | Domain: ' + c.domain +
        (c.headquarters ? (' | HQ: ' + c.headquarters) : '') +
        (c.industry ? (' | Industry: ' + c.industry) : '') +
        (c.employeeSize ? (' | Size: ' + c.employeeSize) : '') +
        (c.summary ? (' | Summary: ' + c.summary) : '') +
        ' | Source: ' + c.provider
      );
    });
    lines.push('HANDOFF RULE: Use the verified company names, root domains, headcounts, and industries supplied above without altering their root domains. Score each against the campaign needs and attach specific buying triggers.');
    if (b2bList.length < targetNetNew) {
      lines.push('GAP-FILL RULE: Stage 1 supplied ' + b2bList.length + ' candidate(s), which is below the ' + targetNetNew + ' needed. Supplement with additional real operating companies from the search results or verified knowledge to reach ' + limit + ' total.');
    }
    lines.push('');
  }

  if (hasSearch) {
    lines.push('LIVE GOOGLE SEARCH TRIGGER & EVIDENCE RESULTS (' + String(searchContext.provider || 'SEARCH API').toUpperCase() + '):');
    searchContext.results.slice(0, 14).forEach(function(r) {
      lines.push('• ' + r.title + ' | URL: ' + r.link + (r.snippet ? (' | Snippet: ' + r.snippet) : ''));
    });
    lines.push('Use the exact URLs and trigger signals above as "sourceUrl", "evidence", and "businessTriggers" wherever relevant.');
    lines.push('');
  }

  lines.push('DISCOVERY, EVIDENCE & FACT EXTRACTION RULES:');
  lines.push('1. Every returned company must be a REAL, established operating company matching the target geography, industry, AND headcount' + sizeTargetLabel + '. Never invent fictional company names, and NEVER output vague, generic, or placeholder descriptions (such as "...or similar", "division or similar...", "TBD", "N/A", "Unknown", "e.g.", or truncated names ending in "..."). Return only exact legal or operating company names.');
  lines.push('2. Return official root website URLs (e.g. "https://companydomain.com"). Never output example/template domains.');
  if (existingList.length > 0 && limit > targetNetNew) {
    lines.push('3. Return ' + limit + ' distinct net-new real companies ranked highest fit first (so at least ' + targetNetNew + ' unique company qualifies without overlapping the exclusion list).');
  } else {
    lines.push('3. Return up to ' + limit + ' distinct real companies that best match the criteria.');
  }
  lines.push('4. TWO-COMPONENT SCORING (0-100 EACH): Provide two independent scores (our system computes the final weighted score using Business Need Fit ' + fitWeights.bn + '% + ICP Fit ' + fitWeights.icp + '%):');
  lines.push('   - "businessNeedFitScore" (0-100): How strongly verified company-specific evidence supports a match to Manual Business Needs & Triggers. Score 0-35 if no company-specific evidence supports a match; NEVER assume or fabricate pain points.');
  lines.push('   - "icpFitScore" (0-100): How closely verified firmographics match Target Geographies, Target Industries, and Target Company Size.');
  lines.push('   - "isDirectCompetitor" (boolean): Set true ONLY if this company sells a directly competing solution to the Client / Account Owner; otherwise false.');
  lines.push('5. COMPANY-SPECIFIC EVIDENCE ONLY: Extract ONLY facts backed by B2B database records, search snippets, or verified public sources for that specific company. NEVER fabricate generic or assumed ESG/industry boilerplate, and NEVER copy campaign targeting criteria (target country, target industry, target size, campaign focus, or Manual Business Needs & Triggers) into a company field when company-specific evidence is absent.');
  lines.push('6. MISSING FIELD VALUES: For "headquarters", "industry", "companySize", "businessTriggers", and "companyOpportunity", output "Not found" whenever company-specific evidence is absent.');
  lines.push('7. Include the official company URL or primary public evidence URL in "sourceUrl", and populate "evidence" with claim-level citations (verified URL, specific observed fact/claim, and confidence: "High", "Medium", or "Low").');
  lines.push('');
  lines.push('Return ONLY a valid, parsable JSON object with NO markdown formatting, matching this exact schema:');
  lines.push('{');
  lines.push('  "companies": [');
  lines.push('    {');
  lines.push('      "companyName": "Exact Operating Name",');
  lines.push('      "website": "https://companydomain.com",');
  lines.push('      "headquarters": "Verified City, Country (or Not found)",');
  lines.push('      "industry": "Verified Specific Industry Sector (or Not found)",');
  lines.push('      "companySize": "Verified employee count e.g. 150 employees (or Not found)",');
  lines.push('      "businessSummary": "1-2 sentence description of primary business activities",');
  lines.push('      "businessTriggers": "Company-specific evidence matching Manual Business Needs & Triggers (or Not found)",');
  lines.push('      "businessNeedFitScore": 85,');
  lines.push('      "icpFitScore": 90,');
  lines.push('      "isDirectCompetitor": false,');
  lines.push('      "companyOpportunity": "High|Medium|Low or concise evidence-backed commercial angle (or Not found)",');
  lines.push('      "scoreRationale": "Evidence-backed explanation of Business Need Fit and ICP Fit scores",');
  lines.push('      "sourceUrl": "Direct URL where company profile or trigger was verified",');
  lines.push('      "evidence": [');
  lines.push('        {');
  lines.push('          "url": "https://verified-source-url",');
  lines.push('          "claim": "Specific verified company fact or buying signal observed at this URL",');
  lines.push('          "confidence": "High|Medium|Low"');
  lines.push('        }');
  lines.push('      ]');
  lines.push('    }');
  lines.push('  ]');
  lines.push('}');

  return lines.join('\n');
}

function parseDiscoveryJsonSafely_(rawText) {
  let clean = String(rawText || '').trim();
  if (!clean) return null;
  const fence = clean.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fence && fence[1]) clean = fence[1].trim();
  try {
    return JSON.parse(clean);
  } catch (e) {
    const firstBrace = clean.indexOf('{');
    const lastBrace = clean.lastIndexOf('}');
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      try {
        return JSON.parse(clean.slice(firstBrace, lastBrace + 1));
      } catch (nestedErr) {}
    }
    return null;
  }
}

function executeAiDiscoveryCall_(options) {
  if (typeof callAI === 'function') {
    return callAI(options);
  }

  const provider = String(options.provider || 'GEMINI').toUpperCase();

  if (provider === 'OPENAI') {
    if (typeof requestOpenAIChatCompletion_ === 'function') {
      const rawOpenAi = requestOpenAIChatCompletion_(options);
      const text = rawOpenAi && rawOpenAi.choices && rawOpenAi.choices[0] && rawOpenAi.choices[0].message
        ? rawOpenAi.choices[0].message.content
        : '{}';
      return { text: text, json: parseDiscoveryJsonSafely_(text), citations: [], raw: rawOpenAi };
    }
    throw new Error('OpenAIProvider / AIProvider not loaded.');
  }

  if (provider === 'GEMINI' && typeof callGemini_ === 'function') {
    return callGemini_(options);
  }

  throw new Error('AI router not available for ' + provider);
}

/**
 * Normalizes non-dropdown company intelligence fields:
 * - Returns 'N/A' when the dimension is disabled.
 * - Returns 'Not found' when evidence is absent or placeholder text.
 */
function normalizeDiscoveryFactValue_(rawVal, isEnabled) {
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

/**
 * Resolves campaign Business Need Fit (%) and ICP Fit (%) weights, defaulting
 * legacy campaigns with no stored weights cleanly to 60 / 40.
 */
function resolveSharedCompanyFitWeights_(configOrSettings) {
  const cfg = configOrSettings || {};
  const rawBn = (cfg.weightBusinessNeedFit !== undefined && cfg.weightBusinessNeedFit !== '')
    ? cfg.weightBusinessNeedFit
    : cfg['Weight Business Need Fit'];
  const rawIcp = (cfg.weightIcpFit !== undefined && cfg.weightIcpFit !== '')
    ? cfg.weightIcpFit
    : cfg['Weight ICP Fit'];

  if (typeof resolveValidatedCompanyFitWeights_ === 'function') {
    return resolveValidatedCompanyFitWeights_(rawBn, rawIcp, true);
  }

  function parseW(v) {
    if (v === undefined || v === null || v === '') return NaN;
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    const s = String(v).trim();
    if (!s) return NaN;
    const n = Number(s.replace(/%$/, '').trim());
    return isFinite(n) ? n : NaN;
  }

  let bn = parseW(rawBn);
  let icp = parseW(rawIcp);
  if (isFinite(bn) && isFinite(icp)) {
    const bnStr = String(rawBn || '').trim();
    const icpStr = String(rawIcp || '').trim();
    if (bn >= 0 && bn <= 1 && icp >= 0 && icp <= 1 &&
        !bnStr.endsWith('%') && !icpStr.endsWith('%') && Math.abs((bn + icp) - 1) < 0.01) {
      bn = Math.round(bn * 100);
      icp = Math.round(icp * 100);
    }
    if (bn >= 0 && bn <= 100 && icp >= 0 && icp <= 100 && Math.abs((bn + icp) - 100) <= 0.001) {
      return { bn: bn, icp: icp };
    }
  }
  return { bn: 60, icp: 40 };
}

/**
 * Single shared JavaScript company opportunity score calculation used by BOTH
 * CompanyDiscovery.js and PersonaMapper.js:
 * ((Business Need Fit * Business Need Fit %) + (ICP Fit * ICP Fit %)) / 100
 */
function computeSharedCompanyOpportunityScore_(businessNeedScoreRaw, icpFitScoreRaw, configOrSettings, extraOptions) {
  const opts = extraOptions || {};
  const weights = resolveSharedCompanyFitWeights_(configOrSettings);
  const isDirectCompetitor = Boolean(opts.isDirectCompetitor);

  if (isDirectCompetitor) {
    return {
      valid: true,
      isDirectCompetitor: true,
      score: 0,
      businessNeedFitScore: 0,
      icpFitScore: 0,
      bnWeight: weights.bn,
      icpWeight: weights.icp,
      label: 'Disqualified - Direct Competitor',
      breakdown: 'Disqualified: Direct Competitor (0/100)'
    };
  }

  function parseComponentScore(rawVal) {
    if (rawVal === undefined || rawVal === null || typeof rawVal === 'boolean') return NaN;
    const s = String(rawVal).trim();
    if (s === '') return NaN;
    const n = Number(s);
    return (Number.isFinite(n) && n >= 0 && n <= 100) ? Math.round(n) : NaN;
  }

  const bnScore = parseComponentScore(businessNeedScoreRaw);
  const icpScore = parseComponentScore(icpFitScoreRaw);

  if (!Number.isFinite(bnScore) || !Number.isFinite(icpScore)) {
    return {
      valid: false,
      isDirectCompetitor: false,
      score: null,
      businessNeedFitScore: Number.isFinite(bnScore) ? bnScore : null,
      icpFitScore: Number.isFinite(icpScore) ? icpScore : null,
      bnWeight: weights.bn,
      icpWeight: weights.icp,
      label: 'Not found',
      breakdown: ''
    };
  }

  const finalScore = Math.round(((bnScore * weights.bn) + (icpScore * weights.icp)) / 100);
  const oppLabel = finalScore >= 75 ? 'High' : (finalScore >= 50 ? 'Medium' : 'Low');
  const breakdown = 'Business Need Fit: ' + bnScore + '/100 (' + weights.bn + '%) + ICP Fit: ' +
    icpScore + '/100 (' + weights.icp + '%) = ' + finalScore + '/100';

  return {
    valid: true,
    isDirectCompetitor: false,
    score: finalScore,
    businessNeedFitScore: bnScore,
    icpFitScore: icpScore,
    bnWeight: weights.bn,
    icpWeight: weights.icp,
    label: oppLabel,
    breakdown: breakdown
  };
}

function normalizeDiscoveryEvidenceUrlKey_(url) {
  const clean = String(url || '').trim().split('#')[0];
  if (!clean) return '';
  const base = (typeof normalizeSourceUrl_ === 'function')
    ? normalizeSourceUrl_(clean)
    : clean.replace(/\/+$/, '');
  return String(base || '').trim().toLowerCase();
}

function isSameOrSubdomainForEvidence_(candidateDom, targetDom) {
  const cand = extractDiscoveryDomainFromUrl_(candidateDom);
  const target = extractDiscoveryDomainFromUrl_(targetDom);
  if (!cand || !target || cand.indexOf('.') < 0 || target.indexOf('.') < 0) return false;
  if (cand === target) return true;
  if (cand.length > target.length && cand.slice(-target.length - 1) === ('.' + target)) return true;
  if (target.length > cand.length && target.slice(-cand.length - 1) === ('.' + cand)) return true;
  return false;
}

function doesDiscoveryEvidenceMatchCompany_(entry, companyName, companyDomain) {
  if (!entry || typeof entry !== 'object') return false;
  const targetDom = extractDiscoveryDomainFromUrl_(companyDomain);

  if (targetDom && entry.domain && isSameOrSubdomainForEvidence_(entry.domain, targetDom)) {
    return true;
  }

  const rawHaystack = (
    String(entry.title || '') + ' ' +
    String(entry.snippet || '') + ' ' +
    String(entry.url || '')
  ).toLowerCase();
  if (!rawHaystack.trim()) return false;

  if (targetDom && targetDom.length >= 4) {
    const escapedDom = targetDom.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const domRegex = new RegExp('(^|[^a-z0-9-])' + escapedDom + '($|[^a-z0-9-])', 'i');
    if (domRegex.test(rawHaystack)) {
      return true;
    }
  }

  const normHaystack = ' ' + rawHaystack.replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
  const genericWords = {
    'energy': true, 'power': true, 'solar': true, 'water': true, 'solutions': true,
    'services': true, 'group': true, 'systems': true, 'partners': true, 'capital': true,
    'industries': true, 'industrial': true, 'logistics': true, 'manufacturing': true,
    'consulting': true, 'holdings': true, 'ventures': true, 'resources': true,
    'technologies': true, 'technology': true, 'enterprises': true, 'management': true
  };
  const rivalDistinguishingWords = {
    'partners': true, 'holdings': true, 'capital': true, 'ventures': true, 'group': true,
    'logistics': true, 'drilling': true, 'power': true, 'solar': true, 'wind': true,
    'solutions': true, 'systems': true, 'services': true, 'technologies': true, 'technology': true,
    'industries': true, 'industrial': true, 'manufacturing': true, 'resources': true,
    'financial': true, 'management': true, 'consulting': true, 'enterprises': true,
    'infrastructure': true, 'supply': true, 'network': true, 'networks': true, 'energy': true,
    'aviation': true, 'marine': true, 'rail': true, 'mining': true, 'chemical': true, 'chemicals': true,
    'canada': true, 'usa': true, 'europe': true, 'uk': true, 'international': true, 'global': true
  };

  const companyOwnWords = {};
  String(companyName || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').split(' ').filter(Boolean).forEach(function(w) {
    companyOwnWords[w] = true;
  });

  const variants = getCompanyNameVariantsForDedup_(companyName);
  for (let i = 0; i < variants.length; i++) {
    const v = String(variants[i] || '').trim();
    if (!v || v.length < 6) continue;
    const words = v.split(' ').filter(Boolean);
    if (words.length < 2) continue;
    if (words.length === 2 && isGenericCompanyPrefixWord_(words[0]) && genericWords[words[1]]) {
      continue;
    }

    const needle = ' ' + v + ' ';
    let searchFrom = 0;
    while (true) {
      const hitIdx = normHaystack.indexOf(needle, searchFrom);
      if (hitIdx < 0) break;
      const tail = normHaystack.slice(hitIdx + needle.length).trim();
      const nextWord = tail ? tail.split(' ')[0] : '';
      if (!nextWord || companyOwnWords[nextWord] || !rivalDistinguishingWords[nextWord]) {
        return true;
      }
      searchFrom = hitIdx + 1;
    }
  }

  return false;
}

function buildDiscoveryEvidenceIndex_(aiResponse, grounding, b2bCandidates, searchContext) {
  const entries = [];
  const byUrl = {};

  function addEntry(rawUrl, title, snippet, sourceType, queryUsed) {
    const cleanUrl = String(rawUrl || '').trim();
    if (!cleanUrl || !/^https?:\/\//i.test(cleanUrl)) return;
    const normUrl = normalizeDiscoveryEvidenceUrlKey_(cleanUrl);
    if (!normUrl) return;

    const rawDom = extractDiscoveryDomainFromUrl_(cleanUrl);
    const isRedirect = Boolean(rawDom && rawDom.indexOf('vertexaisearch.cloud.google.com') >= 0);
    const domain = isRedirect ? '' : rawDom;
    const cleanTitle = String(title || '').trim();
    const cleanSnippet = String(snippet || '').trim();
    const cleanQuery = String(queryUsed || '').trim();

    if (byUrl[normUrl]) {
      const existing = byUrl[normUrl];
      if (cleanTitle && existing.title.toLowerCase().indexOf(cleanTitle.toLowerCase()) < 0) {
        existing.title = existing.title ? (existing.title + ' | ' + cleanTitle) : cleanTitle;
      }
      if (cleanSnippet && existing.snippet.toLowerCase().indexOf(cleanSnippet.toLowerCase()) < 0) {
        existing.snippet = existing.snippet ? (existing.snippet + ' | ' + cleanSnippet) : cleanSnippet;
      }
      if (cleanQuery && !existing.queryUsed) {
        existing.queryUsed = cleanQuery;
      }
      return;
    }

    const entry = {
      url: cleanUrl,
      normUrl: normUrl,
      domain: domain,
      isRedirect: isRedirect,
      title: cleanTitle,
      snippet: cleanSnippet,
      sourceType: sourceType || 'web',
      queryUsed: cleanQuery
    };
    byUrl[normUrl] = entry;
    entries.push(entry);
  }

  if (searchContext && Array.isArray(searchContext.results)) {
    searchContext.results.forEach(function(r) {
      if (!r || !r.link) return;
      addEntry(r.link, r.title, r.snippet, 'search', r.queryUsed);
    });
  }

  if (searchContext && searchContext.verifiedUrls) {
    Object.keys(searchContext.verifiedUrls).forEach(function(u) {
      addEntry(u, '', '', 'search', searchContext.verifiedUrls[u]);
    });
  }

  if (grounding && grounding.citationsByUrl) {
    Object.keys(grounding.citationsByUrl).forEach(function(u) {
      const c = grounding.citationsByUrl[u];
      const cUrl = (c && typeof c === 'object' && c.url) ? c.url : u;
      const cTitle = (c && typeof c === 'object' && c.title) ? c.title : '';
      addEntry(cUrl, cTitle, '', 'ai', '');
    });
  }

  if (aiResponse && Array.isArray(aiResponse.citations)) {
    aiResponse.citations.forEach(function(c) {
      if (typeof c === 'string') {
        addEntry(c, '', '', 'ai', '');
      } else if (c && typeof c === 'object') {
        addEntry(c.url || c.uri, c.title || '', c.snippet || '', 'ai', '');
      }
    });
  }

  const raw = aiResponse && aiResponse.raw ? aiResponse.raw : null;
  const gm = (raw && raw.candidates && raw.candidates[0]) ? raw.candidates[0].groundingMetadata : null;
  const supports = (gm && Array.isArray(gm.groundingSupports)) ? gm.groundingSupports : [];
  const supportTextsByChunkIdx = {};
  supports.forEach(function(sup) {
    if (!sup || !sup.segment || !sup.segment.text || !Array.isArray(sup.groundingChunkIndices)) return;
    const segText = String(sup.segment.text || '').trim();
    if (!segText) return;
    sup.groundingChunkIndices.forEach(function(idx) {
      if (!supportTextsByChunkIdx[idx]) supportTextsByChunkIdx[idx] = [];
      supportTextsByChunkIdx[idx].push(segText);
    });
  });

  const chunks = (gm && Array.isArray(gm.groundingChunks)) ? gm.groundingChunks : [];
  chunks.forEach(function(chunk, idx) {
    if (!chunk || !chunk.web) return;
    const segSnippet = Array.isArray(supportTextsByChunkIdx[idx]) ? supportTextsByChunkIdx[idx].join(' ') : '';
    addEntry(chunk.web.uri, chunk.web.title || '', segSnippet, 'ai', '');
  });

  return {
    entries: entries,
    byUrl: byUrl
  };
}

/**
 * Saves discovered companies into "Company Database", 16-col "Company Intelligence", and "Research Evidence"
 * with ISO-8601 timestamps, shared weighted JS scoring (Business Need Fit + ICP Fit),
 * deterministic headcount/geo/industry gates, grounded evidence checks,
 * claim-level citations, and Human Review Status = "Pending".
 */
function saveDiscoveredCompanies_(spreadsheet, campaignId, discoveredCompanies, config, providerLabel, aiResponse, maxToAdd, suppressedDomains, b2bCandidates, searchContext, runtimeState) {
  let dbSheet = spreadsheet.getSheetByName('Company Database');
  let intelSheet = spreadsheet.getSheetByName('Company Intelligence');
  const evidenceSheet = spreadsheet.getSheetByName('Research Evidence');

  if (!dbSheet) dbSheet = spreadsheet.insertSheet('Company Database');
  if (!intelSheet) intelSheet = spreadsheet.insertSheet('Company Intelligence');

  const canonicalDbHeaders = [
    'Company ID', 'Company Name', 'Domain', 'Country', 'Industry',
    'Employee Size', 'Discovery Method', 'Discovery Date', 'Status', 'Campaign ID',
    'Persona Mapping Status'
  ];
  const canonicalIntelHeaders = [
    'Campaign ID','Campaign Name','Company ID','Company Name','Country','Industry','Company Size',
    'Business Triggers','Company Opportunity Score','Company Opportunity',
    'Evidence URLs','Evidence Checked Date','Verification Status','Human Review Status',
    'Last Enriched At','Company Score Rationale'
  ];
  const canonicalEvidenceHeaders = [
    'Evidence ID', 'Campaign ID', 'Entity Name', 'Entity Type',
    'Search Query Used', 'Grounding Evidence URL', 'Extracted Snippet / Signal',
    'Verification Score', 'Date Captured'
  ];

  if (dbSheet.getLastRow() === 0 || dbSheet.getLastColumn() === 0) {
    dbSheet.getRange(1, 1, 1, canonicalDbHeaders.length).setValues([canonicalDbHeaders]);
  } else {
    const lastCol = Math.max(dbSheet.getLastColumn(), 10);
    const currentDbHeaders = dbSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
    const hasCampaignCol = currentDbHeaders.some(function(h) {
      return h.toLowerCase().replace(/[^a-z0-9]/g, '') === 'campaignid';
    });
    if (!hasCampaignCol) {
      dbSheet.getRange(1, 10).setValue('Campaign ID');
    }
    const hasMapStatusCol = currentDbHeaders.some(function(h) {
      return h.toLowerCase().replace(/[^a-z0-9]/g, '') === 'personamappingstatus';
    });
    if (!hasMapStatusCol) {
      dbSheet.getRange(1, dbSheet.getLastColumn() + 1).setValue('Persona Mapping Status');
    }
  }

  if (intelSheet.getLastRow() === 0 || intelSheet.getLastColumn() === 0) {
    intelSheet.getRange(1, 1, 1, canonicalIntelHeaders.length).setValues([canonicalIntelHeaders]);
  }
  if (evidenceSheet && (evidenceSheet.getLastRow() === 0 || evidenceSheet.getLastColumn() === 0)) {
    evidenceSheet.getRange(1, 1, 1, canonicalEvidenceHeaders.length).setValues([canonicalEvidenceHeaders]);
  }

  [dbSheet, intelSheet, evidenceSheet].forEach(function(sh) {
    if (sh && sh.getLastColumn() > 0) {
      sh.getRange(1, 1, 1, sh.getLastColumn())
        .setFontWeight('bold')
        .setFontColor('#174ea6')
        .setBackground('#e8f0fe')
        .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
      sh.setFrozenRows(1);
    }
  });

  const existingDbRecords = getDiscoverySheetRecords_(dbSheet);
  const existingIntelRecords = getDiscoverySheetRecords_(intelSheet);
  const intelHeaders = intelSheet.getRange(1, 1, 1, intelSheet.getLastColumn()).getValues()[0];
  const dbHeaders = dbSheet.getRange(1, 1, 1, dbSheet.getLastColumn()).getValues()[0];

  const b2bByDomain = {};
  const b2bByName = {};
  (b2bCandidates || []).forEach(function(c) {
    if (!c) return;
    if (c.domain) b2bByDomain[c.domain] = c;
    const normN = normalizeCompanyNameForDedup_(c.companyName);
    if (normN) b2bByName[normN] = c;
  });

  const grounding = (typeof extractGroundingMetadata_ === 'function' && aiResponse)
    ? extractGroundingMetadata_(aiResponse.raw || aiResponse)
    : { citationsByUrl: {}, searchQueries: [] };
  const evidenceIndex = buildDiscoveryEvidenceIndex_(aiResponse, grounding, b2bCandidates, searchContext);

  const searchQueries = grounding.searchQueries || [];
  const searchApiQueries = (searchContext && Array.isArray(searchContext.queries)) ? searchContext.queries : [];
  const defaultSearchQuery = searchQueries.length > 0
    ? searchQueries.join('; ')
    : (searchApiQueries.length > 0
      ? searchApiQueries.join('; ')
      : (config.department + ' Target Discovery: ' + (config.industry || '') + ' ' + (config.country || '')).trim());

  const rawMinScore = Number(config.minCompanyScore);
  const minCompanyScore = (Number.isFinite(rawMinScore) && config.minCompanyScore !== '' &&
    config.minCompanyScore !== null && config.minCompanyScore !== undefined)
    ? Math.max(0, Math.min(100, rawMinScore))
    : 80;

  const addCap = (maxToAdd !== undefined && maxToAdd !== null && Number(maxToAdd) > 0)
    ? Number(maxToAdd)
    : 0;

  let addedCount = 0;
  let suppressedSkippedCount = 0;
  let placeholderSkippedCount = 0;
  let needsReviewCount = 0;
  const placeholderSamples = [];
  const needsReviewSamples = [];
  const dbRowsToAppend = [];
  const intelRowsToAppend = [];
  const evidenceRowsToAppend = [];
  const now = new Date();
  const dateStr = formatDiscoveryIsoDate_(now, spreadsheet);
  const isoTsStr = formatDiscoveryIsoTimestamp_(now, spreadsheet);

  function sanitizeHttpEvidenceUrl(rawUrl) {
    const clean = String(rawUrl || '').trim().split('#')[0].replace(/\/+$/, '');
    if (!clean || !/^https?:\/\//i.test(clean) || /\s|\.\.\.|[<>{}\[\]]/.test(clean)) return '';
    const dom = extractDiscoveryDomainFromUrl_(clean);
    if (!dom || isPlaceholderCompanyDomain_(dom)) return '';
    return clean;
  }

  function normEvidenceUrlKey(url) {
    return normalizeDiscoveryEvidenceUrlKey_(url);
  }

  discoveredCompanies.forEach(function(item) {
    if (addCap > 0 && addedCount >= addCap) return;
    if (!item || typeof item !== 'object') return;

    const rawName = String(item.companyName || item.name || item.company_name || item.organization || '').trim();
    if (!rawName) return;

    if (isPlaceholderCompanyName_(rawName)) {
      placeholderSkippedCount++;
      if (placeholderSamples.length < 3) placeholderSamples.push(rawName.slice(0, 60));
      Logger.log('Skipped placeholder/vague company name in ' + campaignId + ': ' + rawName);
      return;
    }

    const rawSite = String(item.website || item.url || item.domain || item.websiteUrl || '').trim();
    const rawDomain = extractDiscoveryDomainFromUrl_(rawSite);
    if (isPlaceholderCompanyDomain_(rawDomain)) {
      placeholderSkippedCount++;
      if (placeholderSamples.length < 3) placeholderSamples.push(rawName.slice(0, 40) + ' (' + rawDomain + ')');
      Logger.log('Skipped placeholder domain in ' + campaignId + ': ' + rawName + ' (' + rawDomain + ')');
      return;
    }

    const matchedB2b = (rawDomain && b2bByDomain[rawDomain]) || b2bByName[normalizeCompanyNameForDedup_(rawName)] || null;

    const companyName = rawName || (matchedB2b ? matchedB2b.companyName : '');
    const domain = (matchedB2b && matchedB2b.domain) ? matchedB2b.domain : rawDomain;
    const website = rawSite || (matchedB2b ? matchedB2b.website : (domain ? ('https://' + domain) : ''));

    if (domain && isDiscoveryDomainSuppressed_(domain, suppressedDomains)) {
      suppressedSkippedCount++;
      Logger.log('Skipped suppressed domain in ' + campaignId + ': ' + companyName + ' (' + domain + ')');
      return;
    }

    if (isDuplicateCompanyInCampaign_(companyName, domain, existingDbRecords, campaignId)) {
      Logger.log('Skipped duplicate/variant company in ' + campaignId + ': ' + companyName + ' (' + domain + ')');
      return;
    }

    const companyId = 'CMP-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const oppTextLow = String(item.companyOpportunity || '').trim().toLowerCase();
    const isDirectCompetitor = (
      item.isDirectCompetitor === true ||
      String(item.isDirectCompetitor || '').trim().toLowerCase() === 'true' ||
      oppTextLow.indexOf('direct competitor') >= 0 ||
      oppTextLow.indexOf('disqualified - competitor') >= 0
    );
    const scoreInfo = computeSharedCompanyOpportunityScore_(
      item.businessNeedFitScore !== undefined ? item.businessNeedFitScore : item.businessNeedScore,
      item.icpFitScore !== undefined ? item.icpFitScore : item.icpScore,
      config,
      { isDirectCompetitor: isDirectCompetitor }
    );
    const score = scoreInfo.score;

    const hqAi = normalizeDiscoveryFactValue_(item.headquarters || item.country || item.location, true);
    const hqB2b = normalizeDiscoveryFactValue_(matchedB2b && matchedB2b.headquarters, true);
    const hq = hqAi !== 'Not found' ? hqAi : hqB2b;

    const indAi = normalizeDiscoveryFactValue_(item.industry || item.sector, true);
    const indB2b = normalizeDiscoveryFactValue_(matchedB2b && matchedB2b.industry, true);
    const ind = indAi !== 'Not found' ? indAi : indB2b;

    const empB2b = normalizeDiscoveryFactValue_(matchedB2b && matchedB2b.employeeSize, true);
    const empAi = normalizeDiscoveryFactValue_(item.companySize || item.employeeSize || item.company_size || item.size, true);
    const empSize = empB2b !== 'Not found' ? empB2b : empAi;

    const rawEvidenceItems = Array.isArray(item.evidence) ? item.evidence : [];
    const candidateUrls = [
      item.sourceUrl,
      item.evidenceUrl,
      item.source_url
    ].concat(rawEvidenceItems.map(function(ev) {
      return (ev && typeof ev === 'object') ? (ev.url || ev.sourceUrl || '') : '';
    })).concat([
      matchedB2b ? (matchedB2b.website || matchedB2b.linkedinUrl) : '',
      website
    ]);

    const evidenceUrlsList = [];
    const seenEvUrlKeys = {};
    candidateUrls.forEach(function(u) {
      const cleanU = sanitizeHttpEvidenceUrl(u);
      if (!cleanU) return;
      const key = normEvidenceUrlKey(cleanU);
      if (key && !seenEvUrlKeys[key]) {
        seenEvUrlKeys[key] = true;
        evidenceUrlsList.push(cleanU);
      }
    });

    const sourceUrl = evidenceUrlsList[0] || '';
    const normSourceUrl = sourceUrl ? normEvidenceUrlKey(sourceUrl) : '';

    const b2bExactUrlMap = {};
    if (matchedB2b) {
      [matchedB2b.website, matchedB2b.linkedinUrl, matchedB2b.domain ? ('https://' + matchedB2b.domain) : ''].forEach(function(bUrl) {
        const bKey = normEvidenceUrlKey(bUrl);
        if (bKey) b2bExactUrlMap[bKey] = true;
      });
    }

    const matchedCompanyEntries = evidenceIndex.entries.filter(function(entry) {
      return doesDiscoveryEvidenceMatchCompany_(entry, companyName, domain);
    });

    const matchedEvidenceUrlEntries = [];
    evidenceUrlsList.forEach(function(u) {
      const nk = normEvidenceUrlKey(u);
      if (!nk) return;
      const entry = evidenceIndex.byUrl[nk];
      if (entry && doesDiscoveryEvidenceMatchCompany_(entry, companyName, domain)) {
        matchedEvidenceUrlEntries.push(entry);
        return;
      }
      const uDom = extractDiscoveryDomainFromUrl_(u);
      if (uDom && domain && isSameOrSubdomainForEvidence_(uDom, domain) && matchedCompanyEntries.length > 0) {
        matchedEvidenceUrlEntries.push(matchedCompanyEntries[0]);
      }
    });

    const sourceUrlDom = sourceUrl ? extractDiscoveryDomainFromUrl_(sourceUrl) : '';
    const sourceUrlIsOwnDomain = Boolean(sourceUrlDom && domain && isSameOrSubdomainForEvidence_(sourceUrlDom, domain));
    const hasMatchedRedirectGrounding = matchedCompanyEntries.some(function(entry) {
      return Boolean(entry.isRedirect);
    });

    const hasMatchingEvidence = Boolean(
      matchedB2b ||
      matchedEvidenceUrlEntries.length > 0 ||
      hasMatchedRedirectGrounding ||
      (matchedCompanyEntries.length > 0 && (!sourceUrl || sourceUrlIsOwnDomain))
    );
    const sizeMatchesTarget = isCandidateSizeWithinTarget_(empSize, config.size);
    const countryMatchesTarget = isCandidateCountryWithinTarget_(hq, config.country);
    const industryMatchesTarget = isCandidateIndustryWithinTarget_(ind, config.industry);

    // Verification Status reflects evidence/B2B grounding only — never overwritten by score qualification
    const intelVerificationStatus = hasMatchingEvidence ? 'Verified' : 'Needs review';

    // Strict qualification & review gating
    let dbStatus = 'Needs Review';
    let intelHumanReviewStatus = 'Pending';
    let rationaleFallback = '';

    if (isDirectCompetitor) {
      dbStatus = 'Disqualified';
      intelHumanReviewStatus = 'Rejected';
      rationaleFallback = 'Disqualified: Direct Competitor.';
    } else if (!scoreInfo.valid) {
      dbStatus = 'Needs Review';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Held in Needs Review: missing or invalid Business Need Fit / ICP Fit score (must be 0-100).';
      needsReviewCount++;
      if (needsReviewSamples.length < 3) needsReviewSamples.push(companyName + ' (missing/invalid component score)');
    } else if (score < minCompanyScore) {
      dbStatus = 'Disqualified';
      intelHumanReviewStatus = 'Rejected';
      rationaleFallback = 'Score ' + score + '/100 below minimum threshold (' + minCompanyScore + ').';
    } else if (!hasMatchingEvidence) {
      dbStatus = 'Needs Review';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Held in Needs Review: score ' + score + '/100 met threshold, but no matching B2B, Search, or AI citation evidence was found.';
      needsReviewCount++;
      if (needsReviewSamples.length < 3) needsReviewSamples.push(companyName + ' (ungrounded evidence)');
    } else if (!sizeMatchesTarget) {
      dbStatus = 'Needs Review';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Held in Needs Review: company size ("' + empSize + '") is outside target range ("' + config.size + '").';
      needsReviewCount++;
      if (needsReviewSamples.length < 3) needsReviewSamples.push(companyName + ' (size ' + empSize + ')');
    } else if (!countryMatchesTarget) {
      dbStatus = 'Needs Review';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Held in Needs Review: company geography ("' + hq + '") does not match target ("' + config.country + '").';
      needsReviewCount++;
      if (needsReviewSamples.length < 3) needsReviewSamples.push(companyName + ' (country ' + hq + ')');
    } else if (!industryMatchesTarget) {
      dbStatus = 'Needs Review';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Held in Needs Review: company industry ("' + ind + '") does not match target ("' + config.industry + '").';
      needsReviewCount++;
      if (needsReviewSamples.length < 3) needsReviewSamples.push(companyName + ' (industry ' + ind + ')');
    } else {
      dbStatus = 'Qualified';
      intelHumanReviewStatus = 'Pending';
      rationaleFallback = 'Qualified based on ' + config.department + ' criteria via ' + providerLabel + '.';
    }

    const dbRecord = {
      'Company ID': companyId,
      'Campaign ID': campaignId,
      'Company Name': companyName,
      'Domain': domain || website,
      'Country': hq,
      'Industry': ind,
      'Employee Size': empSize,
      'Discovery Method': providerLabel + ' - ' + config.department,
      'Discovery Date': dateStr,
      'Status': dbStatus,
      'Persona Mapping Status': ''
    };
    dbRowsToAppend.push(buildDiscoveryRowFromHeaders_(dbHeaders, dbRecord));

    existingDbRecords.push({
      'Campaign ID': campaignId,
      'Company ID': companyId,
      'Company Name': companyName,
      'Domain': domain || website
    });

    const oppAi = normalizeDiscoveryFactValue_(item.companyOpportunity, true);
    const oppLabel = scoreInfo.valid ? scoreInfo.label : 'Not found';
    const finalOpportunity = isDirectCompetitor
      ? 'Disqualified - Direct Competitor'
      : (oppAi !== 'Not found' ? oppAi : oppLabel);
    const baseRationale = String(item.scoreRationale || '').trim();
    const scorePrefix = scoreInfo.breakdown ? ('[' + scoreInfo.breakdown + '] ') : '';
    const finalRationale = isDirectCompetitor
      ? (rationaleFallback + (baseRationale ? (' (' + baseRationale + ')') : ''))
      : ((dbStatus === 'Needs Review')
        ? (scorePrefix + rationaleFallback + (baseRationale ? (' (' + baseRationale + ')') : ''))
        : (scorePrefix + (baseRationale || rationaleFallback)));

    const triggersVal = normalizeDiscoveryFactValue_(
      item.businessTriggers || item.triggers || item.businessNeedEvidence,
      true
    );

    if (!isDuplicateCompanyInCampaign_(companyName, domain, existingIntelRecords, campaignId)) {
      const intelRecord = {
        'Campaign ID': campaignId,
        'Campaign Name': config.name || config.id,
        'Company ID': companyId,
        'Company Name': companyName,
        'Country': hq,
        'Industry': ind,
        'Company Size': empSize,
        'Business Triggers': triggersVal,
        'Company Opportunity Score': scoreInfo.valid ? score : '',
        'Company Opportunity': finalOpportunity,
        'Evidence URLs': evidenceUrlsList.slice(0, 5).join('\n'),
        'Evidence Checked Date': dateStr,
        'Verification Status': intelVerificationStatus,
        'Human Review Status': intelHumanReviewStatus,
        'Last Enriched At': isoTsStr,
        'Company Score Rationale': finalRationale
      };
      intelRowsToAppend.push(buildDiscoveryRowFromHeaders_(intelHeaders, intelRecord));

      existingIntelRecords.push({
        'Campaign ID': campaignId,
        'Company ID': companyId,
        'Company Name': companyName,
        'Domain': domain || website
      });
    }

    if (evidenceSheet) {
      let wroteEvidenceRows = 0;
      const seenClaimKeys = {};

      rawEvidenceItems.slice(0, 5).forEach(function(ev) {
        if (!ev || typeof ev !== 'object') return;
        const evUrl = sanitizeHttpEvidenceUrl(ev.url || ev.sourceUrl || '') || sourceUrl;
        if (!evUrl) return;
        const evClaimRaw = normalizeDiscoveryFactValue_(ev.claim || ev.snippet || ev.signal || ev.extracted_information, true);
        const evClaim = evClaimRaw !== 'Not found' ? evClaimRaw : companyName;
        const evNormUrl = normEvidenceUrlKey(evUrl);
        const claimKey = evNormUrl + '||' + evClaim.toLowerCase();
        if (seenClaimKeys[claimKey]) return;
        seenClaimKeys[claimKey] = true;

        const evDom = extractDiscoveryDomainFromUrl_(evUrl);
        const evEntry = evNormUrl ? evidenceIndex.byUrl[evNormUrl] : null;
        const evIsB2bUrl = Boolean(matchedB2b && evNormUrl && b2bExactUrlMap[evNormUrl]);
        const evIsMatchedEntryUrl = Boolean(evEntry && doesDiscoveryEvidenceMatchCompany_(evEntry, companyName, domain));
        const evExactGrounded = Boolean(evIsMatchedEntryUrl || evIsB2bUrl);

        const evIsOwnDomain = Boolean(evDom && domain && isSameOrSubdomainForEvidence_(evDom, domain));
        const evDomainGrounded = Boolean(
          (evIsOwnDomain && (matchedB2b || matchedCompanyEntries.length > 0)) ||
          (evDom && matchedCompanyEntries.some(function(entry) {
            return Boolean(entry.domain && isSameOrSubdomainForEvidence_(entry.domain, evDom));
          }))
        );
        const aiConfLow = String(ev.confidence || '').trim().toLowerCase();
        const evScore = evExactGrounded
          ? 'High'
          : (evDomainGrounded
            ? 'Medium'
            : (aiConfLow === 'low' ? 'Low' : 'Unknown'));
        const rawEvQueryKey = (typeof normalizeSourceUrl_ === 'function') ? normalizeSourceUrl_(evUrl) : evUrl;
        const queryUsed = (evEntry && evEntry.queryUsed) ||
          (searchContext && searchContext.verifiedUrls && (searchContext.verifiedUrls[evNormUrl] || searchContext.verifiedUrls[rawEvQueryKey])) ||
          defaultSearchQuery;

        evidenceRowsToAppend.push([
          'EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(),
          campaignId,
          companyName,
          'Company',
          queryUsed,
          evUrl,
          evClaim,
          evScore,
          isoTsStr
        ]);
        wroteEvidenceRows++;
      });

      if (wroteEvidenceRows === 0 && sourceUrl) {
        const srcEntry = normSourceUrl ? evidenceIndex.byUrl[normSourceUrl] : null;
        const isSourceExactGrounded = Boolean(
          (srcEntry && doesDiscoveryEvidenceMatchCompany_(srcEntry, companyName, domain)) ||
          (matchedB2b && normSourceUrl && b2bExactUrlMap[normSourceUrl])
        );
        const verificationScore = isSourceExactGrounded ? 'High' : (hasMatchingEvidence ? 'Medium' : 'Unknown');
        const summaryFact = normalizeDiscoveryFactValue_(item.businessSummary || (matchedB2b && matchedB2b.summary), true);
        const snippet = (triggersVal !== 'N/A' && triggersVal !== 'Not found')
          ? triggersVal
          : (summaryFact !== 'Not found' ? summaryFact : companyName);
        const rawSrcQueryKey = (typeof normalizeSourceUrl_ === 'function') ? normalizeSourceUrl_(sourceUrl) : sourceUrl;
        const queryUsedForUrl = (srcEntry && srcEntry.queryUsed) ||
          (searchContext && searchContext.verifiedUrls && (searchContext.verifiedUrls[normSourceUrl] || searchContext.verifiedUrls[rawSrcQueryKey])) ||
          defaultSearchQuery;

        evidenceRowsToAppend.push([
          'EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(),
          campaignId,
          companyName,
          'Company',
          queryUsedForUrl,
          sourceUrl,
          snippet,
          verificationScore,
          isoTsStr
        ]);
      }
    }

    addedCount++;
  });

  if (dbRowsToAppend.length > 0) {
    const dbStartRow = dbSheet.getLastRow() + 1;
    const dbDateCol = dbHeaders.indexOf('Discovery Date');
    if (dbDateCol >= 0) {
      dbSheet.getRange(dbStartRow, dbDateCol + 1, dbRowsToAppend.length, 1).setNumberFormat('yyyy-mm-dd');
    }
    dbSheet.getRange(dbStartRow, 1, dbRowsToAppend.length, dbHeaders.length).setValues(dbRowsToAppend);
  }

  if (intelRowsToAppend.length > 0) {
    const intelStartRow = intelSheet.getLastRow() + 1;
    const evDateCol = intelHeaders.indexOf('Evidence Checked Date');
    const enrichedAtCol = intelHeaders.indexOf('Last Enriched At');
    if (evDateCol >= 0) {
      intelSheet.getRange(intelStartRow, evDateCol + 1, intelRowsToAppend.length, 1).setNumberFormat('yyyy-mm-dd');
    }
    if (enrichedAtCol >= 0) {
      intelSheet.getRange(intelStartRow, enrichedAtCol + 1, intelRowsToAppend.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    }
    intelSheet.getRange(intelStartRow, 1, intelRowsToAppend.length, intelHeaders.length).setValues(intelRowsToAppend);
  }

  if (evidenceSheet && evidenceRowsToAppend.length > 0) {
    const evStartRow = evidenceSheet.getLastRow() + 1;
    evidenceSheet.getRange(evStartRow, 9, evidenceRowsToAppend.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    evidenceSheet.getRange(evStartRow, 1, evidenceRowsToAppend.length, canonicalEvidenceHeaders.length).setValues(evidenceRowsToAppend);
  }

  if (suppressedSkippedCount > 0) {
    logDiscoveryExecutionEvent_(
      spreadsheet,
      campaignId,
      'SUPPRESSION_EXCLUDED',
      'Lists & Settings',
      'INFO',
      '[' + config.department + '] Excluded ' + suppressedSkippedCount + ' suppressed/competitor domain candidate(s) during Company Discovery.'
    );
  }

  if (placeholderSkippedCount > 0) {
    logDiscoveryExecutionEvent_(
      spreadsheet,
      campaignId,
      'PLACEHOLDER_EXCLUDED',
      'Company Discovery',
      'INFO',
      '[' + config.department + '] Filtered ' + placeholderSkippedCount +
        ' placeholder/vague company candidate(s): ' + placeholderSamples.join('; ')
    );
  }

  if (needsReviewCount > 0) {
    const reviewWarn = needsReviewCount + ' discovered company record(s) held in "Needs Review" (missing score, out-of-range size, geography/industry mismatch, or ungrounded evidence): ' +
      needsReviewSamples.join('; ') + '. Review in "Company Database" before Step 2.';
    if (runtimeState) {
      handleDiscoveryServiceBypass_(runtimeState, 'Company Discovery', config.department, campaignId, reviewWarn, false, 'COMPANY_NEEDS_REVIEW');
    } else {
      logDiscoveryExecutionEvent_(
        spreadsheet,
        campaignId,
        'COMPANY_NEEDS_REVIEW',
        'Company Discovery',
        'WARN',
        '[' + config.department + '] ' + reviewWarn
      );
    }
  }

  return addedCount;
}

function getExistingCampaignCompanies_(spreadsheet, campaignId) {
  const dbSheet = spreadsheet.getSheetByName('Company Database');
  if (!dbSheet || dbSheet.getLastRow() <= 1) return [];

  const targetCamp = String(campaignId || '').trim();
  const records = getDiscoverySheetRecords_(dbSheet);
  const indexByKey = {};
  const list = [];

  records.forEach(function(row) {
    const rowCampaign = String(row['Campaign ID'] || '').trim();
    if (!targetCamp || rowCampaign !== targetCamp) return;

    const companyName = String(row['Company Name'] || row['Company name'] || '').trim();
    const domain = extractDiscoveryDomainFromUrl_(row['Domain'] || row['Website'] || '');
    if (!companyName && !domain) return;

    const status = String(row['Status'] || row['Qualification result'] || row['Qualification Result'] || '').trim();
    const dedupKey = normalizeCompanyNameForDedup_(companyName) + '|' + domain;
    if (indexByKey[dedupKey] !== undefined) {
      const existingIdx = indexByKey[dedupKey];
      if (String(list[existingIdx].status || '').toLowerCase() === 'disqualified' &&
          status.toLowerCase() !== 'disqualified') {
        list[existingIdx].status = status;
      }
      return;
    }

    indexByKey[dedupKey] = list.length;
    list.push({
      companyId: String(row['Company ID'] || '').trim(),
      companyName: companyName,
      domain: domain,
      status: status
    });
  });

  return list;
}

function countActiveDiscoveryCompanies_(existingCompanies) {
  return (existingCompanies || []).filter(function(item) {
    return String((item && item.status) || '').trim().toLowerCase() !== 'disqualified';
  }).length;
}

function isDuplicateCompanyInCampaign_(companyName, domain, existingRecords, campaignId) {
  const targetCamp = String(campaignId || '').trim();
  const candDomain = extractDiscoveryDomainFromUrl_(domain || '');
  const candStem = extractDomainBrandStem_(candDomain);
  const candVariants = getCompanyNameVariantsForDedup_(companyName);
  const candPrimaryNorm = candVariants.length ? candVariants[0] : '';
  const candFirstWord = candPrimaryNorm ? candPrimaryNorm.split(' ')[0] : '';

  return (existingRecords || []).some(function(row) {
    const rowCampaign = String(row['Campaign ID'] || '').trim();
    if (rowCampaign !== targetCamp) return false;

    const rowDomain = extractDiscoveryDomainFromUrl_(row['Domain'] || row['Website'] || '');
    if (candDomain && rowDomain && candDomain === rowDomain) {
      return true;
    }

    const rowName = String(row['Company Name'] || row['Company name'] || '').trim();
    const rowVariants = getCompanyNameVariantsForDedup_(rowName);

    for (let i = 0; i < candVariants.length; i++) {
      if (rowVariants.indexOf(candVariants[i]) >= 0) {
        return true;
      }
    }

    const rowPrimaryNorm = rowVariants.length ? rowVariants[0] : '';
    const rowStem = extractDomainBrandStem_(rowDomain);

    if (candStem && rowStem && candStem === rowStem && candStem.length >= 6) {
      const rowFirstWord = rowPrimaryNorm ? rowPrimaryNorm.split(' ')[0] : '';
      if (candFirstWord && rowFirstWord && candFirstWord.length >= 4 && candFirstWord === rowFirstWord) {
        return true;
      }
    }

    if (candPrimaryNorm && rowPrimaryNorm && candStem && rowStem) {
      const shorterName = candPrimaryNorm.length <= rowPrimaryNorm.length ? candPrimaryNorm : rowPrimaryNorm;
      const longerName = candPrimaryNorm.length > rowPrimaryNorm.length ? candPrimaryNorm : rowPrimaryNorm;
      const shorterStem = candStem.length <= rowStem.length ? candStem : rowStem;
      const longerStem = candStem.length > rowStem.length ? candStem : rowStem;

      if (shorterName.length >= 5 &&
          !isGenericCompanyPrefixWord_(shorterName) &&
          (longerName === shorterName || longerName.indexOf(shorterName + ' ') === 0) &&
          shorterStem.length >= 5 &&
          longerStem.indexOf(shorterStem) === 0) {
        return true;
      }
    }

    return false;
  });
}

function getCompanyNameVariantsForDedup_(name) {
  const raw = String(name || '').trim();
  if (!raw) return [];

  const variants = [];
  const fullNorm = normalizeCompanyNameForDedup_(raw);
  if (fullNorm) variants.push(fullNorm);

  if (raw.indexOf('/') >= 0) {
    raw.split('/').forEach(function(part) {
      const normPart = normalizeCompanyNameForDedup_(part);
      if (normPart && normPart.length >= 4 && variants.indexOf(normPart) < 0) {
        variants.push(normPart);
      }
    });
  }

  return variants;
}

function normalizeCompanyNameForDedup_(name) {
  let clean = String(name || '').trim().toLowerCase();
  if (!clean) return '';

  clean = clean.replace(/\([^)]*\)/g, ' ');
  clean = clean.replace(/[.,'"&]+/g, ' ').replace(/[-_/]+/g, ' ').replace(/\s+/g, ' ').trim();

  const stopSuffixes = {
    'inc': true, 'incorporated': true, 'corp': true, 'corporation': true,
    'ltd': true, 'limited': true, 'llc': true, 'llp': true, 'lp': true,
    'plc': true, 'gmbh': true, 'sa': true, 'ag': true, 'co': true,
    'company': true, 'companies': true, 'of': true, 'group': true,
    'holdings': true, 'canada': true, 'usa': true, 'us': true,
    'division': true, 'subsidiary': true, 'branch': true
  };

  const words = clean.split(' ').filter(Boolean);
  while (words.length > 1 && stopSuffixes[words[words.length - 1]]) {
    words.pop();
  }

  return words.join(' ').trim();
}

function extractDomainBrandStem_(domain) {
  const clean = extractDiscoveryDomainFromUrl_(domain);
  if (!clean) return '';
  const parts = clean.split('.').filter(Boolean);
  if (parts.length === 1) return parts[0];

  const secondLevelPrefixes = { 'co': true, 'com': true, 'org': true, 'net': true, 'gov': true, 'edu': true };
  if (parts.length >= 3 &&
      secondLevelPrefixes[parts[parts.length - 2]] &&
      parts[parts.length - 1].length === 2) {
    return parts[parts.length - 3];
  }
  return parts[parts.length - 2];
}

function isGenericCompanyPrefixWord_(word) {
  const generic = {
    'american': true, 'canadian': true, 'north': true, 'south': true, 'east': true, 'west': true,
    'global': true, 'national': true, 'united': true, 'clean': true, 'green': true, 'energy': true,
    'power': true, 'solar': true, 'carbon': true, 'pacific': true, 'atlantic': true, 'western': true,
    'eastern': true, 'northern': true, 'southern': true, 'first': true, 'premier': true
  };
  return Boolean(generic[String(word || '').trim().toLowerCase()]);
}

function resolveAiModel_(provider, configuredModel) {
  if (configuredModel && String(configuredModel).trim() !== '') {
    return String(configuredModel).trim();
  }
  return (provider === 'OPENAI') ? 'gpt-4o' : 'gemini-3.8-flash';
}

function getCampaignConfigurationRecord_(spreadsheet, campaignId) {
  const configSheet = spreadsheet.getSheetByName('Campaign Configuration');
  const campaignsSheet = spreadsheet.getSheetByName('Campaigns');
  const agentSheet = spreadsheet.getSheetByName('Agent Settings');

  const targetId = String(campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '')).trim();
  if (!targetId) {
    throw new Error('Cannot load Campaign Configuration: no Campaign ID provided or active.');
  }

  const config = {
    id: targetId,
    name: '',
    department: '',
    industry: '',
    country: '',
    size: '',
    companyLimit: 5,
    researchDepth: 'Deep Persona',
    evidencePeriodMonths: 12,
    campaignFocus: '',
    searchKeywords: '',
    minCompanyScore: 80,
    minPersonaScore: 85,
    customBusinessNeeds: '',
    weightBusinessNeedFit: 60,
    weightIcpFit: 40,
    aiProvider: '',
    aiModel: '',
    searchProvider: 'None (AI Grounding Only)',
    searchEndpoint: '',
    b2bDbProvider: 'None',
    b2bDbEndpoint: ''
  };

  const campMatch = (campaignsSheet && campaignsSheet.getLastRow() > 1)
    ? getDiscoverySheetRecords_(campaignsSheet).find(function(row) {
      return String(row['Campaign ID'] || '').trim().toLowerCase() === targetId.toLowerCase();
    })
    : null;

  if (campMatch && campMatch['Campaign Config JSON'] && String(campMatch['Campaign Config JSON']).trim() !== '') {
    const rawCampJson = String(campMatch['Campaign Config JSON']).trim();
    let parsedCheck = null;
    try {
      parsedCheck = JSON.parse(rawCampJson);
    } catch (jsonErr) {
      throw new Error(
        'Campaign "' + targetId + '" has malformed JSON in Campaigns Col AA ("Campaign Config JSON"): ' +
        jsonErr.message + '. Open the Campaign Control Panel and click "💾 Save Campaign Settings" to repair it before running.'
      );
    }
    if (!parsedCheck || typeof parsedCheck !== 'object' || Array.isArray(parsedCheck)) {
      throw new Error(
        'Campaign "' + targetId + '" has invalid JSON structure in Campaigns Col AA ("Campaign Config JSON"). ' +
        'Open the Campaign Control Panel and click "💾 Save Campaign Settings" to repair it before running.'
      );
    }
  }

  let hydratedFromSidebar = false;
  if (typeof getSidebarInitialData === 'function') {
    try {
      const sData = getSidebarInitialData();
      if (sData && sData.configsMap && sData.configsMap[targetId]) {
        const c = sData.configsMap[targetId];
        if (c.name) config.name = String(c.name).trim();
        if (c.department) config.department = String(c.department).trim();
        if (c.industry) config.industry = String(c.industry).trim();
        if (c.country) config.country = String(c.country).trim();
        if (c.size) config.size = String(c.size).trim();
        if (c.limit) config.companyLimit = Number(c.limit) || 5;
        if (c.researchDepth) config.researchDepth = String(c.researchDepth).trim();
        if (c.evidencePeriodMonths) config.evidencePeriodMonths = Number(c.evidencePeriodMonths) || 12;
        if (c.campaignFocus) config.campaignFocus = String(c.campaignFocus).trim();
        if (c.searchKeywords) config.searchKeywords = String(c.searchKeywords).trim();
        if (c.minCompanyScore !== undefined && c.minCompanyScore !== '') config.minCompanyScore = Number(c.minCompanyScore);
        if (c.minPersonaScore !== undefined && c.minPersonaScore !== '') config.minPersonaScore = Number(c.minPersonaScore);
        if (c.customBusinessNeeds) config.customBusinessNeeds = String(c.customBusinessNeeds).trim();
        if (c.weightBusinessNeedFit !== undefined && c.weightBusinessNeedFit !== '') config.weightBusinessNeedFit = c.weightBusinessNeedFit;
        if (c.weightIcpFit !== undefined && c.weightIcpFit !== '') config.weightIcpFit = c.weightIcpFit;
        if (c.aiProvider) config.aiProvider = String(c.aiProvider).trim().toUpperCase();
        if (c.aiModel) config.aiModel = String(c.aiModel).trim();
        if (c.searchProvider) config.searchProvider = String(c.searchProvider).trim();
        if (c.searchEndpoint) config.searchEndpoint = String(c.searchEndpoint).trim();
        if (c.b2bDbProvider) config.b2bDbProvider = String(c.b2bDbProvider).trim();
        if (c.b2bDbEndpoint) config.b2bDbEndpoint = String(c.b2bDbEndpoint).trim();
        hydratedFromSidebar = true;
      }
    } catch (e) {}
  }

  if (!hydratedFromSidebar && campMatch) {
    if (campMatch['Campaign Config JSON']) {
      try {
        const parsed = JSON.parse(campMatch['Campaign Config JSON']);
        if (parsed && typeof parsed === 'object') {
          if (parsed.department) config.department = String(parsed.department).trim();
          if (parsed.searchProvider) config.searchProvider = String(parsed.searchProvider).trim();
          if (parsed.searchEndpoint) config.searchEndpoint = String(parsed.searchEndpoint).trim();
          if (parsed.b2bDbProvider) config.b2bDbProvider = String(parsed.b2bDbProvider).trim();
          if (parsed.b2bDbEndpoint) config.b2bDbEndpoint = String(parsed.b2bDbEndpoint).trim();
          if (parsed.customBusinessNeeds) config.customBusinessNeeds = String(parsed.customBusinessNeeds).trim();
          if (parsed.weightBusinessNeedFit !== undefined && parsed.weightBusinessNeedFit !== '') config.weightBusinessNeedFit = parsed.weightBusinessNeedFit;
          if (parsed.weightIcpFit !== undefined && parsed.weightIcpFit !== '') config.weightIcpFit = parsed.weightIcpFit;
        }
      } catch (e) {}
    }
    if (campMatch['Campaign Name']) config.name = String(campMatch['Campaign Name']).trim();
    if (campMatch['Department']) config.department = String(campMatch['Department']).trim();
    if (campMatch['Target Countries']) config.country = String(campMatch['Target Countries']).trim();
    if (campMatch['Target Industries']) config.industry = String(campMatch['Target Industries']).trim();
    if (campMatch['Company Size']) config.size = String(campMatch['Company Size']).trim();
    if (campMatch['Discovery Limit']) config.companyLimit = Number(campMatch['Discovery Limit']) || 5;
    if (campMatch['Research Depth']) config.researchDepth = String(campMatch['Research Depth']).trim();
    if (campMatch['Evidence Period Months']) config.evidencePeriodMonths = Number(campMatch['Evidence Period Months']) || 12;
    if (campMatch['Campaign Focus']) config.campaignFocus = String(campMatch['Campaign Focus']).trim();
    if (campMatch['Search Keywords']) config.searchKeywords = String(campMatch['Search Keywords']).trim();
    if (campMatch['Min Company Score'] !== undefined && campMatch['Min Company Score'] !== '') config.minCompanyScore = Number(campMatch['Min Company Score']);
    if (campMatch['Min Persona Score'] !== undefined && campMatch['Min Persona Score'] !== '') config.minPersonaScore = Number(campMatch['Min Persona Score']);
    if (campMatch['Custom Business Needs']) config.customBusinessNeeds = String(campMatch['Custom Business Needs']).trim();
    if (campMatch['AI Provider']) config.aiProvider = String(campMatch['AI Provider']).trim().toUpperCase();
    if (campMatch['AI Model']) config.aiModel = String(campMatch['AI Model']).trim();
  }

  if (configSheet && configSheet.getLastRow() > 1) {
    const data = configSheet.getDataRange().getValues();
    const dict = {};
    for (let r = 1; r < data.length; r++) {
      const cleanKey = String(data[r][0] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (cleanKey) dict[cleanKey] = data[r][1];
    }

    const activeCfgId = String(dict['CAMPAIGNID'] || dict['ID'] || '').trim();
    if (activeCfgId && activeCfgId.toLowerCase() === targetId.toLowerCase()) {
      if (dict['CAMPAIGNNAME'] || dict['NAME']) config.name = String(dict['CAMPAIGNNAME'] || dict['NAME']).trim();
      if (!config.department && (dict['DEPARTMENT'] || dict['DEPARTMENTOWNER'] || dict['CLIENTOWNER'] || dict['CLIENT'])) {
        config.department = String(dict['DEPARTMENT'] || dict['DEPARTMENTOWNER'] || dict['CLIENTOWNER'] || dict['CLIENT']).trim();
      }
      if (dict['TARGETCOUNTRIES'] || dict['TARGETGEOGRAPHY'] || dict['COUNTRIESREGIONS'] || dict['COUNTRY']) config.country = String(dict['TARGETCOUNTRIES'] || dict['TARGETGEOGRAPHY'] || dict['COUNTRIESREGIONS'] || dict['COUNTRY']).trim();
      if (dict['TARGETINDUSTRIES'] || dict['INDUSTRIES'] || dict['INDUSTRY']) config.industry = String(dict['TARGETINDUSTRIES'] || dict['INDUSTRIES'] || dict['INDUSTRY']).trim();
      if (dict['COMPANYSIZERANGE'] || dict['COMPANYSIZE'] || dict['SIZE']) config.size = String(dict['COMPANYSIZERANGE'] || dict['COMPANYSIZE'] || dict['SIZE']).trim();
      if (dict['MAXCOMPANIES'] || dict['MAXCOMPANIESLIMIT'] || dict['COMPANYLIMIT']) config.companyLimit = Number(dict['MAXCOMPANIES'] || dict['MAXCOMPANIESLIMIT'] || dict['COMPANYLIMIT']) || 5;
      if (dict['RESEARCHDEPTH']) config.researchDepth = String(dict['RESEARCHDEPTH']).trim();
      if (dict['EVIDENCEPERIODMONTHS']) config.evidencePeriodMonths = Number(dict['EVIDENCEPERIODMONTHS']) || 12;
      if (dict['CAMPAIGNFOCUS']) config.campaignFocus = String(dict['CAMPAIGNFOCUS']).trim();
      if (dict['SEARCHKEYWORDS']) config.searchKeywords = String(dict['SEARCHKEYWORDS']).trim();
      if (dict['MINCOMPANYSCORE'] !== undefined && dict['MINCOMPANYSCORE'] !== '') config.minCompanyScore = Number(dict['MINCOMPANYSCORE']);
      else if (dict['MINCOMPANYFITSCORE'] !== undefined && dict['MINCOMPANYFITSCORE'] !== '') config.minCompanyScore = Number(dict['MINCOMPANYFITSCORE']);
      if (dict['MINPERSONASCORE'] !== undefined && dict['MINPERSONASCORE'] !== '') config.minPersonaScore = Number(dict['MINPERSONASCORE']);
      else if (dict['MINPERSONAFITSCORE'] !== undefined && dict['MINPERSONAFITSCORE'] !== '') config.minPersonaScore = Number(dict['MINPERSONAFITSCORE']);
      if (dict['CUSTOMBUSINESSNEEDS']) config.customBusinessNeeds = String(dict['CUSTOMBUSINESSNEEDS']).trim();
      if (dict['BUSINESSNEEDFITWEIGHT'] !== undefined && dict['BUSINESSNEEDFITWEIGHT'] !== '') config.weightBusinessNeedFit = dict['BUSINESSNEEDFITWEIGHT'];
      if (dict['ICPFITWEIGHT'] !== undefined && dict['ICPFITWEIGHT'] !== '') config.weightIcpFit = dict['ICPFITWEIGHT'];
      if (dict['AIPROVIDER'] || dict['PRIMARYAIPROVIDER']) config.aiProvider = String(dict['AIPROVIDER'] || dict['PRIMARYAIPROVIDER']).trim().toUpperCase();
      if (dict['AIMODEL'] || dict['OPENAIMODEL'] || dict['GEMINIMODEL']) config.aiModel = String(dict['AIMODEL'] || dict['OPENAIMODEL'] || dict['GEMINIMODEL']).trim();
    }
  }

  const normalizedWeights = resolveSharedCompanyFitWeights_(config);
  config.weightBusinessNeedFit = normalizedWeights.bn;
  config.weightIcpFit = normalizedWeights.icp;

  if (typeof resolveCampaignClientName_ === 'function') {
    config.department = resolveCampaignClientName_(config.id, config.department, spreadsheet, {
      throwOnUnresolved: true,
      throwOnMismatch: true
    });
  } else if (!config.department) {
    throw new Error('Campaign "' + config.id + '" has no assigned Client / Owner ("Department") in Campaigns.');
  }

  if (agentSheet && agentSheet.getLastRow() > 1 && isDiscoveryLocalAgencyClient_(config.department)) {
    const agentData = agentSheet.getDataRange().getValues();
    for (let i = 1; i < agentData.length; i++) {
      const k = String(agentData[i][1] || agentData[i][0] || '').trim().toUpperCase();
      const rawVal = agentData[i].length >= 3 ? agentData[i][2] : agentData[i][1];
      const v = String(rawVal || '').trim();
      if (!v) continue;

      if (k === 'PRIMARY_AI_PROVIDER' && !config.aiProvider) {
        config.aiProvider = v.toUpperCase();
      }
      if (config.aiProvider === 'OPENAI' && k === 'OPENAI_MODEL' && !config.aiModel) {
        config.aiModel = v;
      }
      if (config.aiProvider === 'GEMINI' && k === 'GEMINI_MODEL' && !config.aiModel) {
        config.aiModel = v;
      }
    }
  }

  if (!config.aiProvider) config.aiProvider = 'GEMINI';
  if (!config.aiModel) config.aiModel = config.aiProvider === 'OPENAI' ? 'gpt-4o' : 'gemini-3.8-flash';

  return config;
}

function getActiveCampaignId_(spreadsheet, ui) {
  const ss = spreadsheet || getDiscoverySpreadsheet_();
  if (!ss) return '';

  const dashSheet = ss.getSheetByName('Dashboard');
  if (dashSheet) {
    const b2 = String(dashSheet.getRange('B2').getValue() || '').trim();
    if (b2 && b2 !== 'Select Campaign' && b2 !== 'No Active Campaign' && b2 !== 'None') return b2;
  }

  const configSheet = ss.getSheetByName('Campaign Configuration');
  if (configSheet && configSheet.getLastRow() > 1) {
    const cId = String(configSheet.getRange(2, 2).getValue() || '').trim();
    if (cId && cId !== 'None') return cId;
  }

  try {
    const sheet = ss.getActiveSheet ? ss.getActiveSheet() : null;
    const allowed = ['Campaigns', 'Campaign Configuration', 'Company Database', 'Dashboard', 'Company Intelligence'];
    if (sheet && allowed.indexOf(sheet.getName()) >= 0) {
      const range = sheet.getActiveRange ? sheet.getActiveRange() : null;
      if (range && range.getRow() > 1) {
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
        const values = sheet.getRange(range.getRow(), 1, 1, headers.length).getValues()[0];
        const record = {};
        headers.forEach(function(h, i) { record[h] = values[i]; });
        if (record['Campaign ID']) return String(record['Campaign ID']).trim();
      }
    }
  } catch (e) {}

  if (ui && typeof ui.prompt === 'function') {
    try {
      const prompt = ui.prompt('Company Discovery', 'Enter the Campaign ID to discover companies for (e.g. CMP-005):', ui.ButtonSet.OK_CANCEL);
      if (prompt.getSelectedButton() === ui.Button.OK) {
        const resp = String(prompt.getResponseText() || '').trim();
        if (resp) return resp;
      }
    } catch (e) {}
  }

  return '';
}

function updateCampaignDiscoveryCounts_(spreadsheet, campaignId) {
  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (!campSheet || campSheet.getLastRow() <= 1) return;

  const campRows = campSheet.getRange(2, 1, campSheet.getLastRow() - 1, campSheet.getLastColumn()).getValues();
  const campHeaders = campSheet.getRange(1, 1, 1, campSheet.getLastColumn()).getDisplayValues()[0];
  const idCol = campHeaders.indexOf('Campaign ID');
  let updatedCol = campHeaders.indexOf('Last Modified');
  if (updatedCol < 0) updatedCol = campHeaders.indexOf('Last updated');

  for (let i = 0; i < campRows.length; i++) {
    if (String(campRows[i][idCol]).trim() === String(campaignId).trim()) {
      if (updatedCol >= 0) {
        campSheet.getRange(i + 2, updatedCol + 1)
          .setNumberFormat('yyyy-mm-dd hh:mm:ss')
          .setValue(formatDiscoveryIsoTimestamp_(new Date(), spreadsheet));
      }
      break;
    }
  }
}

function extractDiscoveryDomainFromUrl_(url) {
  if (!url) return '';
  let clean = String(url).trim().toLowerCase();
  clean = clean.replace(/^https?:\/\//i, '').replace(/^www\./i, '');
  return clean.split('/')[0].split('?')[0].split('#')[0];
}

function getDiscoverySheetRecords_(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(function(h) { return String(h).trim(); });
  const records = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const obj = {};
    headers.forEach(function(h, idx) { obj[h] = row[idx]; });
    records.push(obj);
  }
  return records;
}

function buildDiscoveryRowFromHeaders_(sheetHeaders, dataObject) {
  return sheetHeaders.map(function(header) {
    const cleanHeader = String(header).trim();
    return dataObject.hasOwnProperty(cleanHeader) ? dataObject[cleanHeader] : '';
  });
}