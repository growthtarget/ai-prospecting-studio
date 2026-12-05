/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AGENT 2: PERSONA IDENTIFICATION, RESEARCH & EMAIL CURATION (CLIENT-ISOLATED)
 * ============================================================================
 * File: PersonaMapper.gs / PersonaMapper.js
 * ============================================================================
 */

const PERSONA_BATCH_MAX_RUNTIME_MS_ = 250000; // ~4.1 min batch cutoff before 6-min Apps Script limit
const PERSONA_BATCH_AI_BUFFER_MS_ = 15000; // Safety buffer for post-AI B2B/Verifier/sheet writes

const PERSONA_MAPPER_HEADERS_ = {
  companies: ['Campaign ID','Campaign Name','Company ID','Company Name','Country','Industry','Company Size','ESG Frameworks','Reporting Obligations','ESG Reporting Maturity','Supply Chain Profile','Scope 3 Exposure','Sustainability Data Needs','Digital Transformation Signals','ESG Governance','Business Triggers','eValuater Solution Fit','Company Opportunity Score','Company Opportunity','Evidence URLs','Evidence Checked Date','Verification Status','Human Review Status','Last Enriched At','Company Score Rationale'],
  personas: ['Campaign ID','Campaign Name','Company ID','Company Name','Industry','Persona ID','Name','Title','Persona Type','LinkedIn URL','Signal','Signal Date','Evidence URL','Buying Signal','Verification Status','Confidence','Persona Fit Score','Personalized Hook','Review Status','Last Verified At','Business Email','Email Domain','Email Source URL','Email Discovery Method','Email Verification Status','Email Verification Date','Email Verification Provider','Email Identity Confidence','Email Verification Notes'],
  settings: ['Campaign ID','Campaign Name','Persona Mapper Enabled','AI Provider','AI Model','Persona Titles','Search Keywords','Campaign Focus','Evidence Period Months','Research Depth','Include ESG Reporting Obligations','Include ESG Reporting Maturity','Include Supply Chain Complexity','Include Scope 3 Exposure','Include Sustainability Data Challenges','Include Digital Transformation','Include ESG Governance','Include Business Triggers','Include eValuater Solution Fit','Weight ESG Reporting Relevance','Weight Supply Chain Complexity','Weight Sustainability Data Needs','Weight Digital Transformation Relevance','Weight Business Triggers','Weight eValuater Solution Fit','Minimum Company Opportunity Score','Minimum Persona Confidence','Minimum Email Priority Score','Human Approval Required','Auto Send Enabled','Email Priority Weight Company Score','Email Priority Weight Persona Fit','Email Priority Weight Buying Signal','Notes','Max Companies Per Run','Email Verification Provider','Email Verification Endpoint','Email Sender Provider','Email Sender Endpoint'],
  queue: ['Campaign ID','Campaign Name','Company ID','Company Name','Persona ID','Name','Title','Business Email','Company Opportunity Score','Persona Fit Score','Buying Signal','Priority Score','Priority Tier','Priority Score Rationale','Draft Subject','Draft Email','Evidence URLs','Review Status','Reviewer','Reviewer Notes','Reviewed At','Human Approval Status','Approved By','Approved At','Send Status','Sent At','Send Error','Country','Industry','Company Opportunity','Persona Type','LinkedIn URL','Email Domain','Email Source URL','Email Discovery Method','Email Verification Status','Email Verification Date','Email Verification Provider','Email Identity Confidence','Email Verification Notes','Queue Status','Compliance Status','Suppression Check','Date Added','Personalized Hook'],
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

/**
 * Helper: Identifies whether clientName explicitly names the local agency ("Growth Target").
 * Empty/unresolved names return false (fail-closed).
 */
function isPersonaLocalAgencyClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  if (typeof isLocalAgencyClient_ === 'function') {
    return isLocalAgencyClient_(clean);
  }
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT');
}

/**
 * Resolves and strictly verifies ownership before spending tokens or credits.
 */
function resolveVerifiedPersonaClientName_(spreadsheet, campaignId, settings) {
  const supplied = (settings && settings['Department']) ? String(settings['Department']).trim() : '';
  if (typeof resolveCampaignClientName_ === 'function') {
    return resolveCampaignClientName_(campaignId || '', supplied, spreadsheet, {
      throwOnUnresolved: true,
      throwOnMismatch: true
    });
  }
  if (!supplied) {
    throw new Error('Cannot resolve ownership for campaign "' + (campaignId || '') + '": missing Department.');
  }
  return supplied;
}

/**
 * Validates ownership, cap-not-already-reached check & AI key before spending tokens.
 * Individual paid calls reserve their exact per-request amounts immediately before fetching.
 * Optional enrichment/verification tools (Search, B2B, Verifier) warn and bypass cleanly.
 */
function validatePersonaPreRunGuardrails_(spreadsheet, campaignId, settings, options) {
  const opts = options || {};
  const clientName = resolveVerifiedPersonaClientName_(spreadsheet, campaignId, settings);
  if (settings && !settings['Department']) {
    settings['Department'] = clientName;
  }

  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });
  }

  if (opts.requireAi !== false) {
    const aiProv = String((settings && settings['AI Provider']) || 'GEMINI').toUpperCase();
    const aiKeyProp = aiProv.indexOf('OPENAI') >= 0 ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY';
    if (typeof resolveClientScopedSecret_ === 'function') {
      const aiRes = resolveClientScopedSecret_(
        [aiKeyProp],
        { campaignId: campaignId, clientName: clientName },
        {
          serviceLabel: aiProv + ' AI',
          throwOnMissing: true,
          spreadsheet: spreadsheet
        }
      );
      if (!aiRes.key) {
        throw new Error('Missing ' + aiRes.expectedProperty + ' in Script Properties for "' + clientName + '".');
      }
    } else {
      const fallbackAiKey = resolvePersonaStandaloneScriptSecret_([aiKeyProp], clientName);
      if (!fallbackAiKey.key) {
        throw new Error('Missing ' + fallbackAiKey.expectedProperty + ' in Script Properties for "' + clientName + '".');
      }
    }
  }

  if (opts.strictVerifier) {
    const verifierProvider = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
    if (verifierProvider !== 'None') {
      const vKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: true });
      if (!vKey) throw new Error('Missing ' + verifierProvider + ' API key for "' + clientName + '".');
      if (verifierProvider.toLowerCase().indexOf('custom') >= 0) {
        const endpoint = String((settings && settings['Email Verification Endpoint']) || '').trim();
        if (!endpoint || !/^https:\/\//i.test(endpoint)) {
          throw new Error('Custom HTTPS email verifier for "' + clientName + '" requires a valid https:// Email Verification Endpoint.');
        }
      }
    }
  }
}

function isCreditExhaustedResponse_(httpCode, responseText, parsedErrorText) {
  if (httpCode === 402) return true;
  const msg = (String(responseText || '') + ' ' + String(parsedErrorText || '')).toLowerCase();
  return /(out of credits|no credits|0 credits|credits remaining[:\s]*0|no remaining credits|insufficient credits|credit limit|credits exhausted|quota exceeded|out of searches|plan limit|monthly limit|monthly quota|daily limit|limit reached|exceeded your|balance is 0|not enough credits|payment required|insufficient balance|upgrade your plan)/i.test(msg);
}

/**
 * Ensures "Execution Logs" strictly uses the 6 canonical columns (A:F):
 * ['Timestamp', 'Campaign ID', 'Action', 'Target', 'Status', 'Details'].
 * Self-heals legacy "Target Lead" (Col D) + stray trailing "Target" (Col G+) in-place
 * without ever appending a duplicate 7th column.
 */
function ensureCanonicalExecutionLogsSheet_(ss) {
  if (!ss) return null;
  const expected = PERSONA_MAPPER_HEADERS_.logs;
  let logSheet = ss.getSheetByName(PERSONA_MAPPER_SHEETS_.logs);
  if (!logSheet) {
    logSheet = ss.insertSheet(PERSONA_MAPPER_SHEETS_.logs);
  }

  if (logSheet.getLastRow() === 0 || logSheet.getLastColumn() === 0) {
    if (logSheet.getMaxColumns() < expected.length) {
      logSheet.insertColumnsAfter(logSheet.getMaxColumns(), expected.length - logSheet.getMaxColumns());
    }
    logSheet.getRange(1, 1, 1, expected.length).setValues([expected])
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe')
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
    logSheet.setFrozenRows(1);
    return logSheet;
  }

  const lastCol = logSheet.getLastColumn();
  const row1 = logSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  const headersMatch = (lastCol === expected.length) && expected.every(function(h, idx) {
    return row1[idx] === h;
  });
  if (headersMatch) {
    return logSheet;
  }

  // Safely capture & remove any active filter before normalizing headers/columns
  const existingFilter = logSheet.getFilter();
  let hadFilter = false;
  let savedCol2Criteria = null;
  if (existingFilter) {
    hadFilter = true;
    try {
      savedCol2Criteria = existingFilter.getColumnFilterCriteria(2);
    } catch (e) {}
    try { existingFilter.remove(); } catch (e) {}
  }

  if (logSheet.getMaxColumns() < expected.length) {
    logSheet.insertColumnsAfter(logSheet.getMaxColumns(), expected.length - logSheet.getMaxColumns());
  }

  const lastRow = logSheet.getLastRow();
  if (lastCol > expected.length) {
    const strayTargetCols = [];
    for (let c = expected.length; c < lastCol; c++) {
      const hdrLow = row1[c].toLowerCase();
      if (hdrLow === 'target' || hdrLow === '') {
        strayTargetCols.push(c);
      }
    }

    if (lastRow > 1 && strayTargetCols.length > 0) {
      const allData = logSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      let copiedAny = false;
      for (let r = 0; r < allData.length; r++) {
        const currentD = String(allData[r][3] === null || allData[r][3] === undefined ? '' : allData[r][3]).trim();
        if (!currentD) {
          for (let s = 0; s < strayTargetCols.length; s++) {
            const strayVal = allData[r][strayTargetCols[s]];
            if (String(strayVal === null || strayVal === undefined ? '' : strayVal).trim() !== '') {
              allData[r][3] = strayVal;
              copiedAny = true;
              break;
            }
          }
        }
      }
      if (copiedAny) {
        const dVals = allData.map(function(row) { return [row[3]]; });
        logSheet.getRange(2, 4, lastRow - 1, 1).setValues(dVals);
      }
    }

    for (let c = lastCol - 1; c >= expected.length; c--) {
      const hdrLow = row1[c].toLowerCase();
      let preserveColumn = false;
      if (hdrLow !== 'target' && hdrLow !== '') {
        preserveColumn = true;
      } else if (hdrLow === '' && lastRow > 1) {
        const colVals = logSheet.getRange(2, c + 1, lastRow - 1, 1).getValues();
        preserveColumn = colVals.some(function(cell) {
          return String(cell[0] === null || cell[0] === undefined ? '' : cell[0]).trim() !== '';
        });
      }
      if (!preserveColumn) {
        logSheet.deleteColumn(c + 1);
      }
    }
  }

  logSheet.getRange(1, 1, 1, expected.length).setValues([expected])
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  logSheet.setFrozenRows(1);

  if (hadFilter && lastRow > 1) {
    try {
      const finalLastCol = Math.max(expected.length, logSheet.getLastColumn());
      const newFilter = logSheet.getRange(1, 1, lastRow, finalLastCol).createFilter();
      if (savedCol2Criteria) {
        newFilter.setColumnFilterCriteria(2, savedCol2Criteria);
      }
    } catch (e) {}
  }

  return logSheet;
}

/**
 * Ensures "Execution Logs" exists with canonical headers and safely appends an audit row
 * while keeping any active Campaign ID filter covering the new row.
 */
function appendExecutionLogRow_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  try {
    const logSheet = ensureCanonicalExecutionLogsSheet_(ss);
    if (!logSheet) return;

    const activeCamp = String(campaignId || 'CMP-DEFAULT').trim();
    logSheet.appendRow([
      new Date(),
      activeCamp,
      String(action || 'SERVICE_BYPASSED'),
      String(target || ''),
      String(status || 'WARN'),
      String(details || '').slice(0, 500)
    ]);

    const existingFilter = logSheet.getFilter();
    if (existingFilter) {
      const fRange = existingFilter.getRange();
      const lastRow = logSheet.getLastRow();
      const lastCol = Math.max(PERSONA_MAPPER_HEADERS_.logs.length, logSheet.getLastColumn());
      if ((fRange.getLastRow() < lastRow || fRange.getLastColumn() !== lastCol) && lastRow > 1) {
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
    Logger.log('Execution Logs write notice: ' + e.message);
  }
}

function handleServiceBypassWarning_(runtimeState, serviceLabel, clientName, campaignId, reasonDetail, isExhaustedCredits, customAction) {
  if (!runtimeState) return;
  if (!runtimeState.warnedServices) runtimeState.warnedServices = {};
  const actionType = customAction || (isExhaustedCredits ? 'OUT_OF_CREDITS_BYPASS' : 'SERVICE_BYPASSED');
  const dedupKey = String(serviceLabel || '').toLowerCase() + '||' + actionType;
  if (runtimeState.warnedServices[dedupKey]) return;
  runtimeState.warnedServices[dedupKey] = true;

  let warningText = '';
  if (isExhaustedCredits && typeof notifyServiceCreditsExhausted_ === 'function') {
    const res = notifyServiceCreditsExhausted_(serviceLabel, clientName, campaignId, reasonDetail);
    warningText = (res && res.warning) ? res.warning : ('⚠️ ' + serviceLabel + ' out of credits — bypassed cleanly.');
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

/**
 * Runs $0.00 read-only credit balance checks for SearchAPI.io, SerpApi, Hunter.io,
 * ZeroBounce, MillionVerifier, and NeverBounce before spending batch tokens,
 * logging OUT_OF_CREDITS_BYPASS, SERVICE_BYPASSED, or LOW_CREDITS_WARNING to Execution Logs.
 */
function runPreRunServiceCreditChecks_(spreadsheet, settings, runtimeState, b2bPlan, activeId, clientName) {
  // 1. Search API ($0.00 balance check when supported)
  const searchProv = String((settings && settings['Search Provider']) || 'None (AI Grounding Only)').trim();
  if (!runtimeState.searchExhausted && searchProv && searchProv.toLowerCase().indexOf('none') < 0 && searchProv.toLowerCase().indexOf('ai grounding') < 0) {
    const sKeyRes = resolveSearchProviderSecret_(spreadsheet, settings, searchProv);
    if (sKeyRes.key && typeof fetchSearchCreditBalance_ === 'function') {
      try {
        const sBal = fetchSearchCreditBalance_(searchProv, sKeyRes.key);
        if (sBal && sBal.supported) {
          if (!sBal.ok) {
            runtimeState.searchExhausted = true;
            handleServiceBypassWarning_(runtimeState, searchProv, clientName, activeId, 'Auth/account check failed (' + sBal.error + ') — bypassed to fallback.', false);
          } else if (sBal.credits !== null && sBal.credits <= 0 && !sBal.autoRenew) {
            runtimeState.searchExhausted = true;
            handleServiceBypassWarning_(runtimeState, searchProv, clientName, activeId, '0 search credits remaining ($0.00 pre-check) — bypassed to fallback.', true);
          }
        }
      } catch (e) {}
    }
  }

  // 2. B2B Database ($0.00 balance/auth check when supported)
  if (b2bPlan && Array.isArray(b2bPlan.providers) && typeof fetchB2bCreditBalance_ === 'function') {
    b2bPlan.providers.forEach(function(prov) {
      if (!prov || !prov.key || runtimeState.b2bExhausted[prov.name]) return;
      try {
        const bBal = fetchB2bCreditBalance_(prov.name, prov.key);
        if (bBal && bBal.supported) {
          if (!bBal.ok) {
            runtimeState.b2bExhausted[prov.name] = true;
            handleServiceBypassWarning_(runtimeState, prov.name, clientName, activeId, 'Auth/account check failed (' + bBal.error + ') — bypassed.', false);
          } else if (bBal.credits !== null && bBal.credits <= 0) {
            runtimeState.b2bExhausted[prov.name] = true;
            handleServiceBypassWarning_(runtimeState, prov.name, clientName, activeId, '0 credits remaining ($0.00 pre-check) — bypassed.', true);
          }
        }
      } catch (e) {}
    });
  }

  // 3. Email Verifier ($0.00 balance check when supported)
  const verifierProv = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
  if (!runtimeState.verifierExhausted && verifierProv && verifierProv.toLowerCase() !== 'none') {
    const vKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false });
    if (vKey && typeof fetchVerifierCreditBalance_ === 'function') {
      try {
        const vBal = fetchVerifierCreditBalance_(verifierProv, vKey);
        if (vBal && vBal.supported) {
          if (!vBal.ok) {
            runtimeState.verifierExhausted = true;
            handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, 'Auth/account check failed (' + vBal.error + ') — bypassed.', false);
          } else if (!vBal.unlimited && vBal.credits !== null) {
            if (vBal.credits <= 0) {
              runtimeState.verifierExhausted = true;
              handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, '0 verification credits remaining ($0.00 pre-check) — bypassed.', true);
            } else if (typeof getClientMinVerifierCredits_ === 'function') {
              const minInfo = getClientMinVerifierCredits_(spreadsheet, clientName, activeId);
              if (minInfo && vBal.credits < minInfo.minCredits) {
                handleServiceBypassWarning_(
                  runtimeState,
                  verifierProv,
                  clientName,
                  activeId,
                  vBal.credits + ' credit(s) remaining (below alert threshold of ' + minInfo.minCredits + ').',
                  false,
                  'LOW_CREDITS_WARNING'
                );
              }
            }
          }
        }
      } catch (e) {}
    }
  }
}

/**
 * Manual Queue Email Verifier (with Manual Rescue Support)
 */
function verifySelectedProspectEmails() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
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
        if ((qSheet.isRowHiddenByFilter && qSheet.isRowHiddenByFilter(r)) ||
            (qSheet.isRowHiddenByUser && qSheet.isRowHiddenByUser(r))) isHidden = true;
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
    }
    for (let i = 0; i < candidates.length; i++) {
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

  if (emailCol < 0 || verifStatusCol < 0) {
    const schemaMsg = 'Required columns ("Business Email" / "Email Verification Status") not found in Prospect Review Queue.';
    if (ui) ui.alert(schemaMsg); else Logger.log(schemaMsg);
    return;
  }

  const fallbackActiveCid = typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '';
  const settingsCache = {};
  const uniqueCampaignIds = [];
  for (let i = 0; i < targetRows.length; i++) {
    const rNum = targetRows[i];
    const row = allRows[rNum - 2] || [];
    const cid = (campCol >= 0 ? String(row[campCol] || '').trim() : '') || fallbackActiveCid;
    if (!cid) {
      const noCidMsg = 'Row ' + rNum + ' has no Campaign ID and no Active Campaign is set. Assign a Campaign ID before verifying emails.';
      if (ui) ui.alert('Verification Blocked', noCidMsg, ui.ButtonSet.OK);
      else Logger.log('Verification Blocked: ' + noCidMsg);
      return;
    }
    if (!settingsCache[cid]) {
      try {
        settingsCache[cid] = getPersonaMapperSettings_(ss, cid);
      } catch (setErr) {
        if (ui) ui.alert('Verification Blocked', setErr.message, ui.ButtonSet.OK);
        else Logger.log('Verification Blocked: ' + setErr.message);
        return;
      }
      uniqueCampaignIds.push(cid);
    }
  }

  try {
    uniqueCampaignIds.forEach(function(cid) {
      const st = settingsCache[cid];
      if (String(st['Email Verification Provider'] || 'ZeroBounce').trim().toLowerCase() === 'none') {
        throw new Error('Campaign "' + cid + '" has Email Verification Provider set to "None". Choose a verifier in Control Panel Section 5 and Save.');
      }
      validatePersonaPreRunGuardrails_(ss, cid, st, { requireAi: false, strictVerifier: true });
    });
  } catch (preErr) {
    const preCid = uniqueCampaignIds[0] || fallbackActiveCid || 'UNSPECIFIED';
    const preClient = (settingsCache[preCid] && settingsCache[preCid]['Department']) || 'Unresolved';
    appendExecutionLogRow_(ss, preCid, 'SERVICE_BYPASSED', 'Email Verifier', 'WARN', '[' + preClient + '] ' + preErr.message);
    if (ui) ui.alert('Verification Pre-Check Blocked', preErr.message, ui.ButtonSet.OK);
    else Logger.log('Verification Pre-Check Blocked: ' + preErr.message);
    return;
  }

  const primarySettings = settingsCache[uniqueCampaignIds[0]] || {};
  const primaryProvider = String(primarySettings['Email Verification Provider'] || 'ZeroBounce').trim();
  const primaryClient = String(primarySettings['Department'] || '').trim();

  if (ui) {
    const confirm = ui.alert(
      'Verify Selected Prospect Emails',
      'Verify ' + targetRows.length + ' selected visible row(s) using ' + primaryProvider + '?\n' +
      '• Client / Owner: ' + primaryClient + '\n• Campaign(s): ' + uniqueCampaignIds.join(', ') +
      '\n\nUses 1 verification credit per unsuppressed email, rescues valid replacements, and syncs to Persona Leads.',
      ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) return;
  }

  const suppressionRules = loadSuppressionRulesFromSettings_(ss);
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const todayIso = new Date().toISOString().split('T')[0];

  let validCount = 0, softWarnCount = 0, invalidCount = 0, rescuedCount = 0, errorCount = 0, verifiedCount = 0;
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
    if (verifDateCol >= 0) qSheet.getRange(rowNum, verifDateCol + 1).setValue(todayIso);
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
        invalidEmailsToSuppress.push(rawEmail);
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
      if (sendErrorCol >= 0) {
        const errNote = (blockedByGuardType ? notesText : ('Blocked: ' + providerUsed + ' reported status is invalid')) +
          (hadStagedDraft ? ' — DELETE staged draft from mailbox!' : '');
        qSheet.getRange(rowNum, sendErrorCol + 1).setValue(errNote);
      }
      if (hadStagedDraft) staleDraftWarnings.push('• Row ' + rowNum + ' (' + rawEmail + ')');

      personaSyncUpdates.push({
        campaignId: cid, companyId: compId, companyName: compName, personaId: personaId,
        email: rawEmail, domain: domain, name: leadName, status: normStatus, date: todayIso,
        provider: providerUsed, notes: notesText, rejectPersona: true, unblockPersona: false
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
        if (!qCurr || qCurr === 'Email Verification Failed' || qCurr === 'Email Research Required' || qCurr === 'Rejected') {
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

      if (reviewerNotesCol >= 0 && currReviewerNotes && /(blocked:|suppression|invalid)/i.test(currReviewerNotes)) {
        qSheet.getRange(rowNum, reviewerNotesCol + 1).setValue('');
      }
      if (sendErrorCol >= 0 && currSendError && /(blocked:|suppression|invalid)/i.test(currSendError)) {
        qSheet.getRange(rowNum, sendErrorCol + 1).setValue('');
      }
      if (wasBlocked) rescuedCount++;

      personaSyncUpdates.push({
        campaignId: cid, companyId: compId, companyName: compName, personaId: personaId,
        email: rawEmail, domain: domain, name: leadName, status: normStatus, date: todayIso,
        provider: providerUsed, notes: notesText, rejectPersona: false, unblockPersona: true
      });
    }
  }

  if (invalidEmailsToSuppress.length > 0) {
    if (typeof appendSuppressedEmailsToLists_ === 'function') {
      appendSuppressedEmailsToLists_(ss, invalidEmailsToSuppress, 'Suppression - Email', 'invalid verified email(s)');
    } else {
      suppressInvalidVerifiedEmails_(ss, invalidEmailsToSuppress);
    }
  }
  syncVerifiedEmailToPersonaLeads_(ss, personaSyncUpdates);

  Object.keys(checkedCampaignClients).forEach(function(cid) {
    if (typeof checkVerifierBalanceAndAlert_ === 'function') checkVerifierBalanceAndAlert_(cid, checkedCampaignClients[cid]);
  });
  if (typeof updateDashboardForActiveCampaign === 'function' && typeof getStudioActiveCampaignId_ === 'function') {
    try { updateDashboardForActiveCampaign(getStudioActiveCampaignId_()); } catch (e) {}
  }

  SpreadsheetApp.flush();

  if (budgetAbortMsg) {
    const partialMsg = budgetAbortMsg +
      '\n\nCompleted before cap stop: Valid: ' + validCount + ', Soft Warning: ' + softWarnCount + ', Invalid: ' + invalidCount + '.';
    if (ui) ui.alert('Verification Stopped at Daily Spend Cap', partialMsg, ui.ButtonSet.OK); else Logger.log(partialMsg);
    return;
  }

  let summary = 'Verified ' + verifiedCount + ' of ' + targetRows.length + ' selected prospect email(s) via ' + primaryProvider + ':\n\n' +
    '• Valid: ' + validCount + '\n• Soft Warning (catch-all / risky): ' + softWarnCount + '\n• Invalid / Blocked: ' + invalidCount + '\n';
  if (pausedForTimeBudget) {
    summary += '• Paused safely near Apps Script runtime cap — select remaining rows and run again to finish.\n';
  }
  if (rescuedCount > 0) summary += '• Rescued / Unblocked for Review: ' + rescuedCount + ' (Compliance = Passed, Review Status = Needs Review)\n';
  if (errorCount > 0) summary += '• Request Errors / Out of Credits (Unverified): ' + errorCount + '\n';
  if (runtimeState.warnings.length > 0) summary += '\n' + runtimeState.warnings.join('\n') + '\n';
  if (staleDraftWarnings.length > 0) {
    summary += '\n⚠️ ACTION REQUIRED — Existing Drafts Found:\nPlease delete/discard drafts for:\n' + staleDraftWarnings.join('\n');
  }
  if (ui) ui.alert('Manual Email Verification Complete', summary, ui.ButtonSet.OK); else Logger.log(summary);
}

function suppressInvalidVerifiedEmails_(ss, emails) {
  if (!ss || !Array.isArray(emails) || emails.length === 0) return 0;
  let sheet = ss.getSheetByName('Lists & Settings');
  if (!sheet) {
    sheet = ss.insertSheet('Lists & Settings');
    sheet.appendRow(['List name', 'Value', 'Active status']);
  }
  const existing = {};
  if (sheet.getLastRow() > 1) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    for (let i = 0; i < data.length; i++) {
      const ln = String(data[i][0] || '').trim().toLowerCase();
      const val = String(data[i][1] || '').trim().toLowerCase();
      if (val && (ln.indexOf('suppression') >= 0 || ln.indexOf('opt-out') >= 0 || ln.indexOf('blacklist') >= 0)) existing[val] = true;
    }
  }
  const toAdd = [];
  emails.forEach(function(em) {
    const clean = String(em || '').trim().toLowerCase();
    if (clean && !existing[clean]) { existing[clean] = true; toAdd.push(['Suppression - Email', clean, 'Active']); }
  });
  if (toAdd.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAdd.length, 3).setValues(toAdd);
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
  if (campCol < 0 || verifStatusCol < 0) return;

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
      if (verifDateCol >= 0) pSheet.getRange(rowNum, verifDateCol + 1).setValue(upd.date);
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

function runPersonaMapperFromSidebar(campaignId) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: 'Persona Mapper is already running. Try again after it finishes.' };
  }
  try {
    const activeId = String(campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || '').trim();
    if (!activeId) {
      return { success: false, message: 'No Campaign ID provided and no Active Campaign is selected. Save or select a campaign first.' };
    }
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

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    if (ui) ui.alert('Persona Mapper is already running. Try again after it finishes.');
    else Logger.log('Persona Mapper is already running.');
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
    if (ui) ui.alert('Persona Mapper Error', err.message, ui.ButtonSet.OK);
    else Logger.log('Persona Mapper Error: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

function executePersonaMapperBatch_(spreadsheet, activeId) {
  ensurePersonaMapperSheets_(spreadsheet);
  if (!activeId || !String(activeId).trim()) {
    return { success: false, message: 'No Campaign ID provided. Select or save an Active Campaign first.' };
  }

  const settings = getPersonaMapperSettings_(spreadsheet, activeId);
  if (!toBoolean_(settings['Persona Mapper Enabled'])) {
    return { success: false, message: 'Persona Mapper is disabled for campaign ' + activeId + '. Enable it in settings.' };
  }

  // Strictly verify campaign ownership BEFORE checking company DB or spending credits
  const clientName = resolveVerifiedPersonaClientName_(spreadsheet, activeId, settings);
  settings['Department'] = clientName;

  const providerChoice = String(settings['AI Provider'] || 'GEMINI').toUpperCase();
  const modelChoice = resolvePersonaAiModel_(providerChoice, settings['AI Model']);
  const providerLabel = providerChoice === 'OPENAI' ? 'OpenAI (' + modelChoice + ')' : 'Google Gemini (' + modelChoice + ')';

  const allQualifiedCompanies = getPersonaMapperCompanies_(spreadsheet, activeId, settings, { skipAlreadyMapped: false });
  if (!allQualifiedCompanies.length) {
    return { success: false, message: 'No qualified companies found for campaign ' + activeId + ' in Company Database. Run Step 1 first!' };
  }

  const unmappedCompanies = getPersonaMapperCompanies_(spreadsheet, activeId, settings, { skipAlreadyMapped: true });
  const properties = PropertiesService.getDocumentProperties();
  const cursorKey = 'PERSONA_MAPPER_CURSOR_' + activeId;

  if (!unmappedCompanies.length) {
    properties.deleteProperty(cursorKey);
    return {
      success: true,
      count: 0,
      allMapped: true,
      message: 'All ' + allQualifiedCompanies.length + ' qualified company record(s) in campaign ' + activeId +
        ' already have personas mapped in "Persona Leads". Increase Discovery Limit and run Step 1 to add new companies first.'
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

  // Run $0.00 pre-run balance checks to detect exhausted/low credits BEFORE spending tokens
  runPreRunServiceCreditChecks_(spreadsheet, settings, runtimeState, b2bPlan, activeId, clientName);

  const suppressionRules = loadSuppressionRulesFromSettings_(spreadsheet);
  const existingPersonaTracker = getExistingCampaignPersonas_(spreadsheet, activeId);
  const mappedTracker = getMappedCompanyTracker_(spreadsheet, activeId);
  const domainPatternMemory = buildWorkbookDomainPatternMemory_(spreadsheet);
  const batchLimit = Math.max(1, Math.min(10, Number(settings['Max Companies Per Run']) || 3));
  const batchCompanies = unmappedCompanies.slice(0, batchLimit);
  const isPilotCampaign = activeId.toUpperCase().indexOf('PILOT-') === 0;
  const newlyInvalidEmails = [];
  const validationCache = {};

  let processed = 0, attemptedCount = 0, mappedPersonaCount = 0, skippedDuplicatePersonas = 0;
  let rejectedPlaceholderCount = 0, strippedLinkedInCount = 0, autoSuppressedInvalidCount = 0;
  let patternRescueCount = 0, searchCompaniesEnriched = 0, searchLinkedInCandidatesFound = 0;
  let b2bVerifiedMatchesCount = 0, b2bDiscoveredCount = 0;
  let pausedForTimeBudget = false;
  const batchDeadlineMs = Date.now() + PERSONA_BATCH_MAX_RUNTIME_MS_;

  const minCompanyScore = Number(settings['Minimum Company Opportunity Score']) || 0;
  const minConfidenceRank = resolveMinPersonaConfidenceRank_(settings['Minimum Persona Confidence']);

  for (let index = 0; index < batchCompanies.length; index++) {
    if (index > 0 && Date.now() > (batchDeadlineMs - 25000)) {
      pausedForTimeBudget = true;
      break;
    }

    const company = batchCompanies[index];
    const companyId = String(company['Company ID'] || '').trim();
    const companyName = String(company['Company name'] || company['Company Name'] || '').trim();
    const normCompName = normalizePersonaCompanyName_(companyName);

    if ((companyId && mappedTracker.companyIds[companyId.toLowerCase()]) ||
        (normCompName && mappedTracker.companyNames[normCompName])) {
      continue;
    }

    attemptedCount++;

    const companyDomain = extractPersonaDomainFromUrl_(company['Domain'] || company['Website'] || '');
    const domainStats = companyDomain && domainPatternMemory[companyDomain] ? domainPatternMemory[companyDomain] : null;
    const evidenceSnippets = getCompanyEvidenceSnippets_(spreadsheet, activeId, companyName);

    const searchContext = fetchPersonaSearchContext_(company, settings, spreadsheet, runtimeState);
    if (searchContext && searchContext.enabled) {
      if (searchContext.hasResults) searchCompaniesEnriched++;
      searchLinkedInCandidatesFound += (searchContext.linkedinResults ? searchContext.linkedinResults.length : 0);
    }

    const b2bDiscovery = fetchB2bStage1Discovery_(company, settings, spreadsheet, b2bPlan, searchContext, runtimeState);
    if (b2bDiscovery && b2bDiscovery.candidates && b2bDiscovery.candidates.length > 0) {
      b2bDiscoveredCount += b2bDiscovery.candidates.length;
    }

    // Clean handoff: skip redundant AI web_search/grounding when Stage 1 already retrieved named candidates
    const hasSearchCandidates = Boolean(searchContext && searchContext.linkedinResults && searchContext.linkedinResults.length > 0);
    const hasB2bCandidates = Boolean(b2bDiscovery && b2bDiscovery.candidates && b2bDiscovery.candidates.length > 0);
    const useAiWebSearch = !(hasSearchCandidates || hasB2bCandidates);

    let aiResponse;
    try {
      aiResponse = executeAiCall_({
        campaignId: activeId,
        clientName: clientName,
        provider: providerChoice,
        model: modelChoice,
        prompt: buildPersonaMapperPrompt_(company, settings, evidenceSnippets, searchContext, domainStats, b2bDiscovery, useAiWebSearch),
        enableWebSearch: useAiWebSearch,
        json: true,
        operation: 'PersonaMapping',
        deadlineMs: batchDeadlineMs - PERSONA_BATCH_AI_BUFFER_MS_,
        spreadsheet: spreadsheet
      });
    } catch (aiErr) {
      const aiErrMsg = String(aiErr && aiErr.message ? aiErr.message : aiErr);
      if (processed > 0 && aiErrMsg.toLowerCase().indexOf('remaining batch time budget') >= 0) {
        attemptedCount = Math.max(0, attemptedCount - 1);
        pausedForTimeBudget = true;
        break;
      }
      throw aiErr;
    }

    if (useAiWebSearch && providerChoice === 'GEMINI' && aiResponse && aiResponse.usedSearchGrounding === false) {
      const groundingEnabled = (typeof isGeminiSearchGroundingEnabled_ === 'function')
        ? isGeminiSearchGroundingEnabled_({ campaignId: activeId, clientName: clientName })
        : true;
      if (groundingEnabled) {
        handleServiceBypassWarning_(
          runtimeState,
          'Gemini Search Grounding',
          clientName,
          activeId,
          'Google Search Grounding unavailable or quota/429 exhausted — bypassed to Standard JSON.',
          false
        );
      }
    }

    const result = aiResponse.json || {};
    const citations = aiResponse.citations || [];
    const companyScore = scoreCompanyOpportunity_(result.company || {}, settings);
    const companyRecord = makeCompanyIntelligenceRecord_(company, result.company || {}, companyScore, citations, settings);
    upsertPreservingNonEmpty_(spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.companies), PERSONA_MAPPER_HEADERS_.companies, 'company', companyRecord);

    const grounding = (typeof extractGroundingMetadata_ === 'function' && aiResponse)
      ? extractGroundingMetadata_(aiResponse.raw || aiResponse)
      : { citationsByUrl: {}, searchQueries: [] };

    // Include OpenAI / universal AI citations in grounding.citationsByUrl so Research Evidence scores 'High' accurately
    if (Array.isArray(citations) && citations.length > 0) {
      if (!grounding.citationsByUrl) grounding.citationsByUrl = {};
      citations.forEach(function(citUrl) {
        const cleanCit = sanitizeHttpUrl_(citUrl);
        if (!cleanCit) return;
        const normCit = typeof normalizeSourceUrl_ === 'function' ? normalizeSourceUrl_(cleanCit) : cleanCit.replace(/\/+$/, '').toLowerCase();
        if (normCit && !grounding.citationsByUrl[normCit]) {
          grounding.citationsByUrl[normCit] = true;
        }
      });
    }

    const personasList = Array.isArray(result.personas)
      ? result.personas
      : (result.persona && typeof result.persona === 'object' ? [result.persona] : []);

    personasList.forEach(function(rawPersona) {
      if (!rawPersona || typeof rawPersona !== 'object') return;
      const cleanCheck = sanitizePersonaCandidate_(rawPersona, company, aiResponse, grounding, searchContext, b2bDiscovery);
      if (cleanCheck.strippedLinkedIn) strippedLinkedInCount++;
      if (!cleanCheck.valid) {
        rejectedPlaceholderCount++;
        return;
      }

      const persona = cleanCheck.persona;
      const confidence = titleCaseSignal_(persona.confidence) || 'Medium';
      if (confidence === 'Low' || confidenceRank_(confidence) < minConfidenceRank) return;
      if (companyScore.score < minCompanyScore) return;

      if (isDuplicatePersonaInCampaign_(persona, company, existingPersonaTracker)) {
        skippedDuplicatePersonas++;
        return;
      }

      const fitScore = scorePersonaFit_(persona.fitDimensions || {});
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

      if (emailInfo.shouldAutoSuppress && emailInfo.businessEmail && !isPilotCampaign) {
        newlyInvalidEmails.push(emailInfo.businessEmail);
        if (suppressionRules.emails.indexOf(emailInfo.businessEmail) < 0) suppressionRules.emails.push(emailInfo.businessEmail);
        autoSuppressedInvalidCount++;
      } else if (emailInfo.emailVerificationStatus === 'invalid') {
        autoSuppressedInvalidCount++;
      }

      const personaSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.personas);
      const personaRecord = makePersonaRecord_(company, persona, fitScore, emailInfo, settings, personaSheet, validationCache);
      upsertPreservingNonEmpty_(personaSheet, PERSONA_MAPPER_HEADERS_.personas, 'persona', personaRecord);

      const queueRecord = makeEmailQueueRecord_(company, persona, companyScore, fitScore, citations, emailInfo, settings, suppressionRules);
      upsertPreservingNonEmpty_(spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.queue), PERSONA_MAPPER_HEADERS_.queue, 'queue', queueRecord);

      registerPersonaInCampaignTracker_(persona, company, existingPersonaTracker, emailInfo);
      recordPersonaGroundingEvidence_(spreadsheet, activeId, company, persona, grounding, settings['Persona Titles'], searchContext);
      mappedPersonaCount++;
    });

    if (result.company && Array.isArray(result.company.evidence)) {
      result.company.evidence.forEach(function(evItem) {
        if (evItem && evItem.url) {
          const cleanEvUrl = sanitizeHttpUrl_(evItem.url);
          if (cleanEvUrl) {
            recordCompanyGroundingEvidence_(spreadsheet, activeId, company, Object.assign({}, evItem, { url: cleanEvUrl }), grounding, settings['Campaign Focus'], searchContext);
          }
        }
      });
    }

    if (companyId) mappedTracker.companyIds[companyId.toLowerCase()] = true;
    if (normCompName) mappedTracker.companyNames[normCompName] = true;
    processed++;
  }

  if (newlyInvalidEmails.length > 0) {
    if (typeof appendSuppressedEmailsToLists_ === 'function') {
      appendSuppressedEmailsToLists_(spreadsheet, invalidEmailsToSuppressSafe_(newlyInvalidEmails), 'Suppression - Email', 'invalid verified email(s)');
    } else {
      suppressInvalidVerifiedEmails_(spreadsheet, newlyInvalidEmails);
    }
  }

  if (typeof checkVerifierBalanceAndAlert_ === 'function' && !runtimeState.verifierExhausted) {
    checkVerifierBalanceAndAlert_(activeId, clientName);
  }
  if (typeof updateDashboardForActiveCampaign === 'function' &&
      (typeof getStudioActiveCampaignId_ !== 'function' || activeId === getStudioActiveCampaignId_())) {
    updateDashboardForActiveCampaign(activeId);
  }

  properties.deleteProperty(cursorKey);
  const completedInBatch = pausedForTimeBudget ? attemptedCount : batchCompanies.length;
  const remainingUnmapped = Math.max(0, unmappedCompanies.length - completedInBatch);
  const notes = [];
  if (pausedForTimeBudget) {
    notes.push('paused safely near runtime cap');
    runtimeState.warnings.push('⚠️ Batch paused near Apps Script runtime limit after ' + processed + ' company record(s); click Step 2 again for remaining accounts.');
  }
  if (searchCompaniesEnriched > 0 && searchLinkedInCandidatesFound > 0) notes.push(searchProv.split(' ')[0] + ' found ' + searchLinkedInCandidatesFound + ' LinkedIn candidate(s)');
  if (b2bDiscoveredCount > 0) notes.push(b2bDiscoveredCount + ' B2B DB candidate(s) discovered');
  if (b2bVerifiedMatchesCount > 0) notes.push(b2bVerifiedMatchesCount + ' matched via B2B DB');
  if (patternRescueCount > 0) notes.push(patternRescueCount + ' email(s) rescued via alternate pattern');
  if (skippedDuplicatePersonas > 0) notes.push(skippedDuplicatePersonas + ' duplicate skipped');
  if (rejectedPlaceholderCount > 0) notes.push(rejectedPlaceholderCount + ' generic placeholder(s) rejected');
  if (strippedLinkedInCount > 0) notes.push(strippedLinkedInCount + ' unverified LinkedIn link(s) cleared');
  if (autoSuppressedInvalidCount > 0) notes.push(autoSuppressedInvalidCount + ' invalid email(s) auto-rejected');

  const noteSuffix = notes.length > 0 ? (' (' + notes.join(', ') + ')') : '';
  const hasWarnings = runtimeState.warnings.length > 0;
  const warningSuffix = hasWarnings ? ('\n\n' + runtimeState.warnings.join('\n')) : '';

  const baseMessage = (remainingUnmapped === 0)
    ? ('Persona Mapper processed ' + processed + ' company record(s) (' + mappedPersonaCount + ' persona(s) mapped) for "' + clientName + '" using ' + providerLabel + '!' + noteSuffix + ' Leads staged in Review Queue & citations logged in Research Evidence.')
    : ('Processed ' + processed + ' company record(s) (' + mappedPersonaCount + ' persona(s) mapped) for "' + clientName + '" with ' + providerLabel + '.' + noteSuffix + ' ' + remainingUnmapped + ' unmapped company record(s) remaining—click Step 2 again to run next batch.');

  return {
    success: true,
    count: processed,
    mappedCount: mappedPersonaCount,
    hasWarnings: hasWarnings,
    warnings: runtimeState.warnings,
    message: baseMessage + warningSuffix
  };
}

function invalidEmailsToSuppressSafe_(arr) {
  return Array.isArray(arr) ? arr.filter(Boolean) : [];
}

/**
 * ============================================================================
 * DOMAIN EMAIL PATTERN MEMORY & SMART FALLBACK HELPERS
 * ============================================================================
 */

function stripDiacriticsAndPunct_(str) {
  let clean = String(str || '').trim().toLowerCase();
  try { clean = clean.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); } catch (e) {}
  return clean;
}

function extractFirstAndLastTokens_(personName) {
  const honorifics = {
    'dr': true, 'mr': true, 'mrs': true, 'ms': true, 'mx': true, 'prof': true,
    'jr': true, 'sr': true, 'ii': true, 'iii': true, 'iv': true,
    'phd': true, 'mba': true, 'cpa': true, 'pe': true, 'peng': true, 'ceng': true, 'miet': true, 'cem': true
  };
  const tokens = stripDiacriticsAndPunct_(personName).replace(/[.,'"()]+/g, ' ').split(/\s+/).filter(function(t) { return t && !honorifics[t]; });
  if (tokens.length < 2) return null;
  const firstRaw = tokens[0].replace(/[^a-z0-9-]/g, '');
  const lastRaw = tokens[tokens.length - 1].replace(/[^a-z0-9-]/g, '');
  const firstAlpha = firstRaw.replace(/-/g, ''), lastNoHyphen = lastRaw.replace(/-/g, '');
  const lastFirstPart = lastRaw.split('-')[0] || lastNoHyphen;
  if (!firstAlpha || !lastNoHyphen) return null;
  return { first: firstAlpha, firstInitial: firstAlpha.charAt(0), last: lastNoHyphen, lastHyphen: lastRaw, lastFirstPart: lastFirstPart };
}

function detectEmailPatternName_(email, personName) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const atIdx = cleanEmail.indexOf('@');
  if (atIdx <= 0) return '';
  const local = stripDiacriticsAndPunct_(cleanEmail.slice(0, atIdx));
  const tok = extractFirstAndLastTokens_(personName);
  if (!tok) return '';
  const lastVariants = Array.from(new Set([tok.lastHyphen, tok.last, tok.lastFirstPart].filter(Boolean)));
  for (let i = 0; i < lastVariants.length; i++) {
    const l = lastVariants[i];
    if (local === tok.first + '.' + l) return 'first.last';
    if (local === tok.firstInitial + l) return 'flast';
    if (local === tok.firstInitial + '.' + l) return 'f.last';
    if (local === tok.first + '_' + l) return 'first_last';
    if (local === tok.first + l) return 'firstlast';
  }
  if (local === tok.first) return 'first';
  if (local === tok.first + tok.last.charAt(0)) return 'firstl';
  return '';
}

function buildEmailFromPattern_(patternName, tok, domain, preferNoHyphen) {
  if (!patternName || !tok || !domain) return '';
  const lastVal = preferNoHyphen ? tok.lastFirstPart : tok.lastHyphen;
  if (!lastVal) return '';
  let local = '';
  if (patternName === 'first.last') local = tok.first + '.' + lastVal;
  else if (patternName === 'flast') local = tok.firstInitial + lastVal;
  else if (patternName === 'f.last') local = tok.firstInitial + '.' + lastVal;
  else if (patternName === 'first_last') local = tok.first + '_' + lastVal;
  else if (patternName === 'firstlast') local = tok.first + lastVal;
  else if (patternName === 'first') local = tok.first;
  else if (patternName === 'firstl') local = tok.first + tok.last.charAt(0);
  if (!local) return '';
  const candidate = (local + '@' + domain).toLowerCase();
  return /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(candidate) ? candidate : '';
}

function buildWorkbookDomainPatternMemory_(spreadsheet) {
  const memory = {};
  if (!spreadsheet) return memory;
  function ensureDomain(dom) {
    if (!memory[dom]) memory[dom] = { validPatterns: {}, unverifiedPatterns: {}, invalidPatterns: {}, invalidEmails: {} };
    return memory[dom];
  }
  [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_SHEETS_.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() <= 1) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(row) {
      const email = String(row['Business Email'] || '').trim().toLowerCase();
      const name = String(row['Name'] || '').trim();
      const verif = String(row['Email Verification Status'] || '').trim().toLowerCase();
      const atIdx = email.lastIndexOf('@');
      if (atIdx <= 0 || !name) return;
      const domain = email.slice(atIdx + 1);
      if (!domain || isPersonalEmailDomain_(domain)) return;
      const stats = ensureDomain(domain);
      const pattern = detectEmailPatternName_(email, name);
      if (verif === 'invalid') {
        stats.invalidEmails[email] = true;
        if (pattern) stats.invalidPatterns[pattern] = (stats.invalidPatterns[pattern] || 0) + 1;
      } else if (verif === 'valid') {
        if (pattern) stats.validPatterns[pattern] = (stats.validPatterns[pattern] || 0) + 1;
      } else if (verif !== 'risky') {
        if (pattern) stats.unverifiedPatterns[pattern] = (stats.unverifiedPatterns[pattern] || 0) + 1;
      }
    });
  });
  return memory;
}

function recordDomainPatternOutcome_(memory, domain, personName, email, status) {
  if (!memory || !domain || !email) return;
  if (!memory[domain]) memory[domain] = { validPatterns: {}, unverifiedPatterns: {}, invalidPatterns: {}, invalidEmails: {} };
  const stats = memory[domain];
  const pat = detectEmailPatternName_(email, personName);
  if (status === 'invalid') {
    stats.invalidEmails[email] = true;
    if (pat) stats.invalidPatterns[pat] = (stats.invalidPatterns[pat] || 0) + 1;
  } else if (status === 'valid' && pat) {
    stats.validPatterns[pat] = (stats.validPatterns[pat] || 0) + 1;
  }
}

function formatDomainPatternHint_(domainStats, domain) {
  if (!domainStats) return '';
  const validList = Object.keys(domainStats.validPatterns || {}).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; });
  const unverifiedList = Object.keys(domainStats.unverifiedPatterns || {}).filter(function(p) { return !domainStats.invalidPatterns[p] && validList.indexOf(p) < 0; })
    .sort(function(a, b) { return domainStats.unverifiedPatterns[b] - domainStats.unverifiedPatterns[a]; });
  const invalidList = Object.keys(domainStats.invalidPatterns || {}).filter(function(p) { return validList.indexOf(p) < 0; });

  const lines = [];
  if (validList.length > 0) lines.push('PROVEN VALID EMAIL PATTERN FOR @' + domain + ': Use "' + validList[0] + '@' + domain + '" (' + domainStats.validPatterns[validList[0]] + ' verified lead(s)).');
  else if (unverifiedList.length > 0) lines.push('OBSERVED EMAIL PATTERN FOR @' + domain + ': Prior records suggest "' + unverifiedList[0] + '@' + domain + '".');
  if (invalidList.length > 0) lines.push('AVOID DISPROVEN PATTERNS FOR @' + domain + ': ' + invalidList.join(', ') + ' (already failed verification).');
  return lines.join('\n');
}

function buildAlternateEmailCandidates_(personaName, domain, primaryEmail, domainStats, suppressionRules) {
  const tok = extractFirstAndLastTokens_(personaName);
  if (!tok || !domain) return [];
  const primaryPat = detectEmailPatternName_(primaryEmail, personaName);
  const rules = suppressionRules || { emails: [] };
  const validOrdered = (domainStats && domainStats.validPatterns)
    ? Object.keys(domainStats.validPatterns).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; })
    : [];
  const uniquePatterns = [];
  validOrdered.concat(['flast', 'first.last', 'f.last', 'first_last', 'firstlast']).forEach(function(p) {
    if (uniquePatterns.indexOf(p) < 0) uniquePatterns.push(p);
  });

  const candidates = [];
  const seenEmails = {};
  seenEmails[String(primaryEmail || '').toLowerCase()] = true;

  function addCand(em) {
    if (!em || seenEmails[em]) return;
    if (rules.emails && rules.emails.indexOf(em) >= 0) return;
    if (domainStats && domainStats.invalidEmails && domainStats.invalidEmails[em]) return;
    seenEmails[em] = true;
    candidates.push(em);
  }
  if (tok.lastHyphen !== tok.lastFirstPart) {
    addCand(buildEmailFromPattern_('flast', tok, domain, true));
    addCand(buildEmailFromPattern_('first.last', tok, domain, true));
  }
  uniquePatterns.forEach(function(pat) {
    if (pat === primaryPat) return;
    if (domainStats && domainStats.invalidPatterns && domainStats.invalidPatterns[pat] && !domainStats.validPatterns[pat]) return;
    addCand(buildEmailFromPattern_(pat, tok, domain, false));
  });
  return candidates;
}

/**
 * ============================================================================
 * MULTI-SEARCH API PRE-ENRICHMENT (SERPER / SEARCHAPI.IO / SERPAPI / CUSTOM)
 * ============================================================================
 */

function isValidPersonaSecretValue_(val) {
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
 * Strict Script-Properties-only fallback resolver when Code.js is not loaded.
 * Never reads UserProperties or Agent Settings cells, and never falls back to Growth Target.
 */
function resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName) {
  const keys = Array.isArray(candidateKeys) ? candidateKeys : [candidateKeys];
  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) {
    return { key: '', expectedProperty: keys[0] || '' };
  }

  const isLocal = isPersonaLocalAgencyClient_(cleanClient);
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
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isValidPersonaSecretValue_(sp[k])) {
        return { key: String(sp[k]).trim(), expectedProperty: expectedProperty };
      }
    }
  }
  return { key: '', expectedProperty: expectedProperty };
}

function resolveSearchProviderSecret_(spreadsheet, settings, searchProviderName) {
  const pLow = String(searchProviderName || '').toLowerCase();
  let candidateKeys = [];
  if (pLow.indexOf('searchapi') >= 0) candidateKeys = ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY'];
  else if (pLow.indexOf('serpapi') >= 0) candidateKeys = ['SERPAPI_API_KEY', 'SEARCH_API_KEY'];
  else if (pLow.indexOf('custom') >= 0) candidateKeys = ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY'];
  else candidateKeys = [(typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperApiKeyProperty) ? APP_CONFIG.serperApiKeyProperty : 'SERPER_API_KEY'];

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      candidateKeys,
      { campaignId: campaignId, clientName: clientName },
      { serviceLabel: searchProviderName, throwOnMissing: false, spreadsheet: spreadsheet }
    );
    return {
      key: isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '',
      expectedProperty: resolved.expectedProperty || candidateKeys[0]
    };
  }
  return resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
}

function resolveSerperApiKey_(spreadsheet, settings) {
  return resolveSearchProviderSecret_(spreadsheet, settings, 'Serper.dev (Google Search)').key;
}

function mapCountryToSerperGl_(countryText) {
  const raw = String(countryText || '').trim().toLowerCase();
  if (!raw || raw.indexOf('&') >= 0 || raw.indexOf(',') >= 0 || raw.indexOf('global') >= 0) return '';
  if (raw.indexOf('canada') >= 0 || raw === 'ca' || raw === 'can') return 'ca';
  if (raw.indexOf('united states') >= 0 || raw === 'usa' || raw === 'us' || raw === 'u.s.') return 'us';
  if (raw.indexOf('united kingdom') >= 0 || raw === 'uk' || raw === 'great britain') return 'uk';
  if (raw.indexOf('australia') >= 0 || raw === 'au') return 'au';
  if (raw.indexOf('germany') >= 0 || raw === 'de') return 'de';
  if (raw.indexOf('france') >= 0 || raw === 'fr') return 'fr';
  if (raw.indexOf('sweden') >= 0 || raw === 'se') return 'se';
  if (raw.indexOf('norway') >= 0 || raw === 'no') return 'no';
  if (raw.indexOf('denmark') >= 0 || raw === 'dk') return 'dk';
  if (raw.indexOf('netherlands') >= 0 || raw === 'nl') return 'nl';
  return '';
}

function buildSerperCompanyQueries_(company, settings) {
  const fullCompanyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const domain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const cleanBrand = fullCompanyName.replace(/\([^)]*\)/g, ' ').replace(/\b(incorporated|inc|corporation|corp|limited|ltd|llc|llp|lp|plc|gmbh|ag|sa)\b\.?/gi, ' ').replace(/\s+/g, ' ').trim();

  const companyVariants = [];
  if (cleanBrand) companyVariants.push('"' + cleanBrand + '"');
  if (fullCompanyName && fullCompanyName.toLowerCase() !== cleanBrand.toLowerCase()) companyVariants.push('"' + fullCompanyName + '"');
  const firstWord = cleanBrand ? cleanBrand.split(/\s+/)[0] : '';
  const genericFirstWords = { 'the': true, 'north': true, 'south': true, 'east': true, 'west': true, 'canadian': true, 'american': true, 'global': true, 'energy': true, 'capital': true, 'group': true, 'pacific': true, 'atlantic': true, 'clean': true };
  if (firstWord && firstWord.length >= 6 && !genericFirstWords[firstWord.toLowerCase()] && cleanBrand.indexOf(' ') >= 0) companyVariants.push('"' + firstWord + '"');

  const companyClause = companyVariants.length > 1 ? '(' + companyVariants.slice(0, 2).join(' OR ') + ')' : (companyVariants[0] || ('"' + fullCompanyName + '"'));

  const rawTitles = String((settings && settings['Persona Titles']) || 'VP Procurement; Head of Supply Chain; Director of Sustainability').trim();
  const titleTerms = [];
  const seenTerms = {};
  rawTitles.split(/[;,\n]+/).map(function(t) { return t.trim(); }).filter(Boolean).slice(0, 4).forEach(function(tp) {
    const cleanTp = tp.replace(/"/g, '').trim();
    if (cleanTp && !seenTerms[cleanTp.toLowerCase()]) { seenTerms[cleanTp.toLowerCase()] = true; titleTerms.push('"' + cleanTp + '"'); }
    const m = cleanTp.match(/\b(?:of|for)\s+([a-z0-9 &\/-]{3,30})$/i);
    if (m && m[1]) {
      const fn = m[1].trim();
      if (fn && !seenTerms[fn.toLowerCase()]) { seenTerms[fn.toLowerCase()] = true; titleTerms.push('"' + fn + '"'); }
    }
  });
  if (titleTerms.length === 0) titleTerms.push('"VP"', '"Director"', '"Head"', '"Chief"');
  else if (titleTerms.length < 4) {
    ['"VP"', '"Director"'].forEach(function(rf) {
      const k = rf.replace(/"/g, '').toLowerCase();
      if (!seenTerms[k]) { seenTerms[k] = true; titleTerms.push(rf); }
    });
  }

  return {
    linkedinQuery: 'site:linkedin.com/in ' + companyClause + ' (' + titleTerms.slice(0, 6).join(' OR ') + ')',
    leadershipQuery: domain
      ? ('site:' + domain + ' (leadership OR "management team" OR executives OR team OR contact OR email OR media OR investor)')
      : (companyClause + ' (leadership OR "management team" OR executives OR contact OR email)')
  };
}

function callConfiguredSearchApi_(searchProviderName, apiKey, searchEndpoint, queryText, glCode, campaignId, clientName, operationLabel, runtimeState, companyDomain, companyName) {
  if (runtimeState && runtimeState.searchExhausted) return [];

  const pLow = String(searchProviderName || '').toLowerCase();
  let serviceLogName = 'Serper', url = '', fetchOpts = {};

  if (pLow.indexOf('searchapi') >= 0) {
    serviceLogName = 'SearchAPI.io';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.searchApiIoUrl) ? APP_CONFIG.searchApiIoUrl : 'https://www.searchapi.io/api/v1/search';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en' + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true };
  } else if (pLow.indexOf('serpapi') >= 0) {
    serviceLogName = 'SerpApi';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serpApiSearchUrl) ? APP_CONFIG.serpApiSearchUrl : 'https://serpapi.com/search.json';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en&api_key=' + encodeURIComponent(apiKey) + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', timeoutSeconds: 30, muteHttpExceptions: true };
  } else if (pLow.indexOf('custom') >= 0) {
    serviceLogName = 'Custom Search';
    if (!searchEndpoint || !/^https:\/\//i.test(searchEndpoint)) {
      handleServiceBypassWarning_(runtimeState, 'Custom Search', clientName, campaignId, 'Valid https:// Search Endpoint missing.', false);
      if (runtimeState) runtimeState.searchExhausted = true;
      return [];
    }
    url = searchEndpoint;
    fetchOpts = {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify({ query: queryText, domain: companyDomain || '', companyName: companyName || '', gl: glCode || '' }),
      timeoutSeconds: 30, muteHttpExceptions: true
    };
  } else {
    serviceLogName = 'Serper';
    url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperSearchUrl) ? APP_CONFIG.serperSearchUrl : 'https://google.serper.dev/search';
    const payload = { q: queryText, num: 10, hl: 'en' };
    if (glCode) payload.gl = glCode;
    fetchOpts = { method: 'post', contentType: 'application/json', headers: { 'X-API-KEY': apiKey }, payload: JSON.stringify(payload), timeoutSeconds: 30, muteHttpExceptions: true };
  }

  const searchReserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_(serviceLogName, 1, 0, serviceLogName)) || 0.015)
    : 0.015;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: searchReserveUsd });
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(url, fetchOpts);
    code = res.getResponseCode();
    text = res.getContentText() || '';
  } catch (netErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: 500, inputUnits: 0, outputUnits: 0, status: 'ERROR', details: 'Network error: ' + netErr.toString().slice(0, 160), modelName: serviceLogName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    handleServiceBypassWarning_(runtimeState, serviceLogName, clientName, campaignId, (operationLabel || 'GoogleSearch') + ' bypassed (Network error: ' + netErr.toString().slice(0, 120) + ')', false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}

  if (code < 200 || code >= 300 || parsed.error) {
    const errText = parsed.error ? String(parsed.error) : (parsed.message ? String(parsed.message) : text.slice(0, 180));
    const exhausted = isCreditExhaustedResponse_(code, text, errText);
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: code, inputUnits: 0, outputUnits: 0, status: exhausted ? 'OUT_OF_CREDITS' : 'ERROR', details: 'Query: ' + queryText.slice(0, 100) + ' | HTTP ' + code + ': ' + errText.slice(0, 130), modelName: serviceLogName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) {
        runtimeState.searchExhausted = true;
      }
      handleServiceBypassWarning_(
        runtimeState,
        serviceLogName,
        clientName,
        campaignId,
        (operationLabel || 'GoogleSearch') + ' bypassed (HTTP ' + code + ': ' + errText.slice(0, 130) + ')',
        exhausted
      );
    }
    return [];
  }

  const rawItems = Array.isArray(parsed.organic) ? parsed.organic : (Array.isArray(parsed.organic_results) ? parsed.organic_results : (Array.isArray(parsed.results) ? parsed.results : []));
  const normalized = rawItems.map(function(item) {
    return { link: String(item.link || item.url || '').trim(), title: String(item.title || '').trim(), snippet: String(item.snippet || item.description || '').trim() };
  }).filter(function(item) { return Boolean(item.link); });

  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: code, inputUnits: 1, outputUnits: normalized.length, status: 'SUCCESS', details: 'Query: ' + queryText.slice(0, 120) + ' | Results: ' + normalized.length, modelName: serviceLogName, reservationId: reservationId });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }
  return normalized;
}

function extractDomainEmailCluesFromSerper_(organicItems, companyDomain) {
  const clues = { emailMatches: [], emailFormatSourceUrl: '' };
  if (!companyDomain || !Array.isArray(organicItems) || !organicItems.length) return clues;

  const escapedDom = companyDomain.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const emailRe = new RegExp('([a-z0-9._%+-]+@(?:[a-z0-9-]+\\.)*' + escapedDom + ')\\b', 'gi');
  const genericPrefixes = { 'info': true, 'support': true, 'sales': true, 'admin': true, 'billing': true, 'contact': true, 'help': true, 'office': true, 'jobs': true, 'careers': true, 'hr': true, 'privacy': true, 'legal': true, 'noreply': true, 'no-reply': true, 'webmaster': true, 'media': true, 'press': true, 'ir': true, 'investors': true };
  const seenEmails = {};

  organicItems.forEach(function(item) {
    if (!item) return;
    const cleanUrl = sanitizeHttpUrl_(item.link || '');
    const combinedText = String(item.title || '') + ' ' + String(item.snippet || '');
    const matches = combinedText.match(emailRe) || [];
    if (matches.length > 0) {
      matches.forEach(function(m) {
        const em = String(m || '').toLowerCase();
        const isGeneric = Boolean(genericPrefixes[em.split('@')[0]]);
        if (!seenEmails[em]) {
          seenEmails[em] = true;
          clues.emailMatches.push({ email: em, isPersonalPattern: !isGeneric, sourceUrl: cleanUrl });
        }
        if (!isGeneric && cleanUrl && !clues.emailFormatSourceUrl) clues.emailFormatSourceUrl = cleanUrl;
      });
      if (!clues.emailFormatSourceUrl && cleanUrl) clues.emailFormatSourceUrl = cleanUrl;
    } else if (cleanUrl && !clues.emailFormatSourceUrl && /email format|@[a-z0-9.-]+|first\.last|first_initial|flast/i.test(combinedText)) {
      clues.emailFormatSourceUrl = cleanUrl;
    }
  });
  return clues;
}

function fetchPersonaSearchContext_(company, settings, spreadsheet, runtimeState) {
  const empty = { enabled: false, provider: 'None', hasResults: false, linkedinResults: [], webResults: [], emailClues: [], emailFormatSourceUrl: '', verifiedLinkedInUrls: {}, allVerifiedUrls: {}, queries: [], promptSection: '' };
  if (runtimeState && runtimeState.searchExhausted) return empty;

  const searchProviderName = String((settings && settings['Search Provider']) || 'None (AI Grounding Only)').trim();
  const sLow = searchProviderName.toLowerCase();
  if (!searchProviderName || sLow === 'none' || sLow.indexOf('ai grounding') >= 0) return empty;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return empty;

  const keyInfo = resolveSearchProviderSecret_(spreadsheet, settings, searchProviderName);
  if (!keyInfo.key) return empty;

  const searchEndpoint = String((settings && settings['Search Endpoint']) || '').trim();
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const glCode = mapCountryToSerperGl_((company && (company['Country'] || company['Headquarters'])) || (settings && settings['Target Countries']) || '');

  const queryPair = buildSerperCompanyQueries_(company, settings);
  const linkedinOrganic = callConfiguredSearchApi_(searchProviderName, keyInfo.key, searchEndpoint, queryPair.linkedinQuery, glCode, campaignId, clientName, 'SearchLinkedInCandidates', runtimeState, companyDomain, companyName);
  const webOrganic = (runtimeState && runtimeState.searchExhausted)
    ? []
    : callConfiguredSearchApi_(searchProviderName, keyInfo.key, searchEndpoint, queryPair.leadershipQuery, glCode, campaignId, clientName, 'SearchEmailAndLeadership', runtimeState, companyDomain, companyName);

  const linkedinResults = [], webResults = [], verifiedLinkedInUrls = {}, allVerifiedUrls = {};
  linkedinOrganic.forEach(function(item) {
    if (!item || !item.link) return;
    const normLi = normalizeLinkedInUrl_(item.link);
    if (!normLi || verifiedLinkedInUrls[normLi]) return;
    const slugMatch = String(item.link).split('?')[0].split('#')[0].replace(/\/+$/, '').match(/^https?:\/\/(?:[a-z0-9-]+\.)?linkedin\.com\/in\/([a-z0-9][a-z0-9\-_%]{1,98}[a-z0-9])(?:\/[a-z]{2}(?:_[a-z]{2}|-[a-z]{2})?)?$/i);
    verifiedLinkedInUrls[normLi] = true;
    allVerifiedUrls[normLi] = queryPair.linkedinQuery;
    linkedinResults.push({ title: String(item.title || '').trim(), url: (slugMatch && slugMatch[1]) ? ('https://www.linkedin.com/in/' + slugMatch[1]) : item.link, snippet: String(item.snippet || '').trim() });
  });

  webOrganic.forEach(function(item) {
    if (!item || !item.link) return;
    const cleanUrl = sanitizeHttpUrl_(item.link);
    if (!cleanUrl) return;
    const normWeb = typeof normalizeSourceUrl_ === 'function' ? normalizeSourceUrl_(cleanUrl) : cleanUrl.replace(/\/+$/, '').toLowerCase();
    if (!allVerifiedUrls[normWeb]) allVerifiedUrls[normWeb] = queryPair.leadershipQuery;
    webResults.push({ title: String(item.title || '').trim(), url: cleanUrl, snippet: String(item.snippet || '').trim() });
  });

  const emailClueObj = extractDomainEmailCluesFromSerper_(webOrganic.concat(linkedinOrganic), companyDomain);
  const lines = [];
  if (linkedinResults.length > 0) {
    lines.push('Verified Google-Indexed LinkedIn Profile Candidates (' + searchProviderName + '):');
    linkedinResults.slice(0, 8).forEach(function(r) { lines.push('• ' + r.title + ' | URL: ' + r.url + (r.snippet ? (' | Snippet: ' + r.snippet) : '')); });
  }
  if (emailClueObj.emailMatches.length > 0) {
    if (lines.length > 0) lines.push('');
    lines.push('Published @' + companyDomain + ' Email Clues Observed in Search Snippets:');
    emailClueObj.emailMatches.slice(0, 6).forEach(function(em) { lines.push('• ' + em.email + (em.isPersonalPattern ? ' [Personal Pattern Clue]' : ' [Corporate Contact]') + (em.sourceUrl ? (' | Source: ' + em.sourceUrl) : '')); });
  }
  if (webResults.length > 0) {
    if (lines.length > 0) lines.push('');
    lines.push('Verified Company Email/Leadership Pages (' + searchProviderName + '):');
    webResults.slice(0, 6).forEach(function(r) { lines.push('• ' + r.title + ' | URL: ' + r.url + (r.snippet ? (' | Snippet: ' + r.snippet) : '')); });
  }

  return {
    enabled: true, provider: searchProviderName, hasResults: lines.length > 0,
    linkedinResults: linkedinResults, webResults: webResults,
    emailClues: emailClueObj.emailMatches, emailFormatSourceUrl: emailClueObj.emailFormatSourceUrl || '',
    verifiedLinkedInUrls: verifiedLinkedInUrls, allVerifiedUrls: allVerifiedUrls,
    queries: [queryPair.linkedinQuery, queryPair.leadershipQuery], promptSection: lines.join('\n')
  };
}

function fetchSerperPersonaSearchContext_(company, settings, spreadsheet) {
  return fetchPersonaSearchContext_(company, settings, spreadsheet, null);
}

/**
 * ============================================================================
 * PHASE 3: B2B CONTACT DATABASE PLUGIN (APOLLO.IO / HUNTER.IO / PDL / CUSTOM)
 * ============================================================================
 */

function resolveB2bProviderSecret_(spreadsheet, settings, providerName) {
  const pLow = String(providerName || '').toLowerCase();
  let candidateKeys = ['CUSTOM_B2B_API_KEY', 'B2B_DB_API_KEY'];
  if (pLow.indexOf('apollo') >= 0) candidateKeys = ['APOLLO_API_KEY'];
  else if (pLow.indexOf('hunter') >= 0) candidateKeys = ['HUNTER_API_KEY'];
  else if (pLow.indexOf('people data labs') >= 0 || pLow === 'pdl') candidateKeys = ['PDL_API_KEY'];

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      candidateKeys, { campaignId: campaignId, clientName: clientName },
      { serviceLabel: providerName, throwOnMissing: false, spreadsheet: spreadsheet }
    );
    return {
      key: isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '',
      expectedProperty: resolved.expectedProperty || candidateKeys[0]
    };
  }
  return resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
}

function resolveActiveB2bProvidersPlan_(spreadsheet, settings, runtimeState, campaignId, clientName) {
  const rawChoice = String((settings && settings['B2B DB Provider']) || 'None').trim();
  const cLow = rawChoice.toLowerCase();
  if (!rawChoice || cLow === 'none' || !clientName) return { mode: 'None', providers: [] };

  if (cLow.indexOf('waterfall') >= 0) {
    const order = (typeof APP_CONFIG !== 'undefined' && Array.isArray(APP_CONFIG.b2bAutoWaterfallOrder))
      ? APP_CONFIG.b2bAutoWaterfallOrder
      : ['Apollo.io', 'Hunter.io', 'People Data Labs'];
    const active = [], missingProps = [];
    order.forEach(function(name) {
      const res = resolveB2bProviderSecret_(spreadsheet, settings, name);
      if (res.key) active.push({ name: name, key: res.key, endpoint: '' });
      else missingProps.push(res.expectedProperty);
    });
    if (!active.length) {
      handleServiceBypassWarning_(runtimeState, 'B2B Auto Waterfall', clientName, campaignId, 'None of ' + missingProps.join(' / ') + ' set — using Search & Pattern fallback.', false);
    }
    return { mode: rawChoice, providers: active };
  }

  const res = resolveB2bProviderSecret_(spreadsheet, settings, rawChoice);
  if (!res.key) {
    handleServiceBypassWarning_(runtimeState, rawChoice, clientName, campaignId, 'Missing ' + res.expectedProperty + ' — using Search / Pattern / Verifier fallback.', false);
    return { mode: rawChoice, providers: [] };
  }

  const customEndpoint = String((settings && settings['B2B DB Endpoint']) || '').trim();
  if (cLow.indexOf('custom') >= 0 && (!customEndpoint || !/^https:\/\//i.test(customEndpoint))) {
    handleServiceBypassWarning_(runtimeState, 'Custom B2B', clientName, campaignId, 'Missing valid https:// B2B DB Endpoint — bypassed.', false);
    return { mode: rawChoice, providers: [] };
  }
  return { mode: rawChoice, providers: [{ name: rawChoice, key: res.key, endpoint: customEndpoint }] };
}

function logB2bUsage_(campaignId, clientName, serviceName, op, code, units, outUnits, status, details, reservationId) {
  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: campaignId, clientName: clientName, serviceName: serviceName,
      operation: op, httpStatus: code, inputUnits: units, outputUnits: outUnits,
      status: status, details: details, modelName: serviceName,
      reservationId: reservationId || ''
    });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }
}

function handleB2bHttpFailure_(providerName, op, code, text, errRaw, targetLabel, campaignId, clientName, runtimeState, reservationId) {
  const errText = String(errRaw || text || '').slice(0, 180);
  const exhausted = isCreditExhaustedResponse_(code, text, errText);
  logB2bUsage_(campaignId, clientName, providerName, op, code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'Target: ' + targetLabel + ' | HTTP ' + code + ': ' + errText.slice(0, 130), reservationId);
  if (runtimeState) {
    if (exhausted || code === 401 || code === 403) {
      runtimeState.b2bExhausted[providerName] = true;
    }
    handleServiceBypassWarning_(
      runtimeState,
      providerName,
      clientName,
      campaignId,
      op + ' bypassed (HTTP ' + code + ': ' + errText.slice(0, 140) + ')',
      exhausted
    );
  }
}

function isB2bCompanyMatch_(returnedDomain, returnedCompanyName, targetDomain, targetCompanyName) {
  const rDom = extractPersonaDomainFromUrl_(returnedDomain || '');
  const tDom = extractPersonaDomainFromUrl_(targetDomain || '');
  if (rDom && tDom) {
    if (rDom === tDom || rDom.endsWith('.' + tDom) || tDom.endsWith('.' + rDom)) return true;
    const rRoot = rDom.split('.')[0], tRoot = tDom.split('.')[0];
    if (rRoot && tRoot && rRoot.length >= 4 && rRoot === tRoot) return true;
  }
  const rName = normalizePersonaCompanyName_(returnedCompanyName || '');
  const tName = normalizePersonaCompanyName_(targetCompanyName || '');
  if (rName && tName && (rName === tName || rName.indexOf(tName) >= 0 || tName.indexOf(rName) >= 0)) return true;
  if (!rDom && !rName) return true;
  return false;
}

function callApolloPeopleSearch_(apiKey, companyDomain, targetTitlesStr, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Apollo.io'])) return [];
  // Apollo People Search consumes 0 credits; enforce cap-already-reached check only
  if (typeof checkApiBudgetGuardrails_ === 'function') checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });

  const searchUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloPeopleSearchUrl) ? APP_CONFIG.apolloPeopleSearchUrl : 'https://api.apollo.io/api/v1/mixed_people/api_search';
  const titlesArr = String(targetTitlesStr || '').split(/[;,\n]+/).map(function(t) { return t.trim(); }).filter(Boolean).slice(0, 6);
  const payload = { q_organization_domains_list: [companyDomain], page: 1, per_page: 10 };
  if (titlesArr.length > 0) { payload.person_titles = titlesArr; payload.include_similar_titles = true; }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(searchUrl, { method: 'post', contentType: 'application/json', headers: { 'x-api-key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(payload), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    handleServiceBypassWarning_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloPeopleSearch network error: ' + e.message, false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Apollo.io', 'ApolloPeopleSearch', code, text, parsed.error || parsed.message, companyDomain, campaignId, clientName, runtimeState, '');
    return [];
  }
  const people = Array.isArray(parsed.people) ? parsed.people : [];
  logB2bUsage_(campaignId, clientName, 'Apollo Search', 'ApolloPeopleSearch', code, 0, people.length, 'SUCCESS', 'Domain: ' + companyDomain + ' | Found: ' + people.length + ' (0 credits)', '');
  return people;
}

function callApolloPeopleMatch_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['Apollo.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('Apollo.io', 1, 0, 'Apollo.io')) || 0.020)
    : 0.020;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  const matchUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloPeopleMatchUrl) ? APP_CONFIG.apolloPeopleMatchUrl : 'https://api.apollo.io/api/v1/people/match';
  const body = { reveal_personal_emails: false, reveal_phone_number: false };
  if (params.apolloId) body.id = params.apolloId;
  else {
    if (params.firstName) body.first_name = params.firstName;
    if (params.lastName) body.last_name = params.lastName;
    if (params.name) body.name = params.name;
    if (companyDomain) body.domain = companyDomain;
    if (companyName) body.organization_name = companyName;
    if (params.linkedinUrl) body.linkedin_url = params.linkedinUrl;
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(matchUrl, { method: 'post', contentType: 'application/json', headers: { 'x-api-key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(body), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Apollo.io', 'ApolloPeopleMatch', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloPeopleMatch network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Apollo.io', 'ApolloPeopleMatch', code, text, parsed.error || parsed.message, params.name || params.apolloId || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const person = parsed.person || null;
  const rawEmail = person && person.email ? String(person.email).trim().toLowerCase() : '';
  const hasRealEmail = Boolean(rawEmail && /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(rawEmail) && rawEmail.indexOf('email_not_unlocked') < 0);
  logB2bUsage_(campaignId, clientName, 'Apollo.io', 'ApolloPeopleMatch', code, hasRealEmail ? 1 : 0, person ? 1 : 0, 'SUCCESS', 'Person: ' + ((person && person.name) || params.name || params.apolloId) + ' | Email: ' + (hasRealEmail ? rawEmail : 'none') + ' | Status: ' + ((person && person.email_status) || 'n/a'), reservationId);
  if (!person) return null;

  const org = person.organization || {};
  const returnedDomain = org.primary_domain || org.website_url || (hasRealEmail ? rawEmail.split('@')[1] : '');
  const emailStatusRaw = String(person.email_status || '').trim().toLowerCase();
  let normStatus = 'unverified', b2bVerified = false;
  if (emailStatusRaw === 'verified') { normStatus = 'valid'; b2bVerified = true; }
  else if (emailStatusRaw === 'catch_all' || emailStatusRaw === 'accept_all') { normStatus = 'catch-all'; b2bVerified = true; }
  else if (emailStatusRaw === 'invalid' || emailStatusRaw === 'bounced') { normStatus = 'invalid'; b2bVerified = true; }
  else if (hasRealEmail) { normStatus = 'risky'; b2bVerified = false; }

  return {
    provider: 'Apollo.io', discoveryMethod: 'Apollo People Match',
    fullName: String(person.name || ((person.first_name || '') + ' ' + (person.last_name || ''))).trim(),
    title: String(person.title || '').trim(), linkedinUrl: sanitizeHttpUrl_(person.linkedin_url || ''),
    email: hasRealEmail ? rawEmail : '', rawStatus: emailStatusRaw, normalizedStatus: normStatus, b2bVerified: b2bVerified,
    companyMatched: isB2bCompanyMatch_(returnedDomain, org.name || '', companyDomain, companyName),
    returnedCompany: org.name || returnedDomain || '', sourceUrl: sanitizeHttpUrl_(person.linkedin_url || ''),
    notes: 'Apollo.io (' + (emailStatusRaw || 'matched') + ')'
  };
}

function callHunterEmailFinder_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Hunter.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('Hunter.io', 1, 0, 'Hunter.io')) || 0.025)
    : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  const baseUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterEmailFinderUrl) ? APP_CONFIG.hunterEmailFinderUrl : 'https://api.hunter.io/v2/email-finder';
  const queryParts = ['domain=' + encodeURIComponent(companyDomain)];
  if (params.firstName && params.lastName) { queryParts.push('first_name=' + encodeURIComponent(params.firstName), 'last_name=' + encodeURIComponent(params.lastName)); }
  else if (params.name) queryParts.push('full_name=' + encodeURIComponent(params.name));

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(baseUrl + '?' + queryParts.join('&'), { method: 'get', headers: { 'X-API-KEY': apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterEmailFinder', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterEmailFinder network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.errors) {
    handleB2bHttpFailure_('Hunter.io', 'HunterEmailFinder', code, text, parsed.errors ? JSON.stringify(parsed.errors) : '', params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  const email = data.email ? String(data.email).trim().toLowerCase() : '';
  const headers = res.getAllHeaders ? res.getAllHeaders() : {};
  const hc = headers['X-Credits-Used'] !== undefined ? Number(headers['X-Credits-Used']) : (headers['x-credits-used'] !== undefined ? Number(headers['x-credits-used']) : NaN);
  const creditsUsed = !isNaN(hc) ? hc : (email ? 1 : 0);
  const verifRaw = data.verification && data.verification.status ? String(data.verification.status).trim().toLowerCase() : '';
  const isAcceptAll = Boolean(data.accept_all || verifRaw === 'accept_all');

  logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterEmailFinder', code, creditsUsed, email ? 1 : 0, 'SUCCESS', 'Person: ' + (params.name || '') + ' | Email: ' + (email || 'none') + ' | Verif: ' + (verifRaw || 'n/a'), reservationId);
  if (!email) return null;

  let normStatus = 'unverified', b2bVerified = false;
  if (verifRaw === 'valid') { normStatus = 'valid'; b2bVerified = true; }
  else if (isAcceptAll) { normStatus = 'catch-all'; b2bVerified = true; }
  else if (verifRaw === 'invalid' || verifRaw === 'disposable' || verifRaw === 'webmail') { normStatus = 'invalid'; b2bVerified = true; }
  else if ((Number(data.score) || 0) >= 85 && verifRaw === '') { normStatus = 'risky'; b2bVerified = false; }

  return {
    provider: 'Hunter.io', discoveryMethod: 'Hunter Email Finder',
    fullName: String(((data.first_name || '') + ' ' + (data.last_name || '')).trim() || params.name || '').trim(),
    title: String(data.position || '').trim(), linkedinUrl: sanitizeHttpUrl_(data.linkedin_url || ''),
    email: email, rawStatus: verifRaw || (isAcceptAll ? 'accept_all' : ''), normalizedStatus: normStatus, b2bVerified: b2bVerified,
    companyMatched: isB2bCompanyMatch_(data.domain || '', data.company || '', companyDomain, companyName),
    returnedCompany: data.company || data.domain || '',
    sourceUrl: (Array.isArray(data.sources) && data.sources[0] && data.sources[0].uri) ? sanitizeHttpUrl_(data.sources[0].uri) : '',
    notes: 'Hunter.io (' + (verifRaw || 'score ' + (data.score || 0)) + ')'
  };
}

function callHunterDomainSearch_(apiKey, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Hunter.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('Hunter.io', 1, 0, 'Hunter.io')) || 0.025)
    : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  const baseUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterDomainSearchUrl) ? APP_CONFIG.hunterDomainSearchUrl : 'https://api.hunter.io/v2/domain-search';
  let res, code, text;
  try {
    res = UrlFetchApp.fetch(baseUrl + '?domain=' + encodeURIComponent(companyDomain) + '&limit=5&type=personal', { method: 'get', headers: { 'X-API-KEY': apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterDomainSearch', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterDomainSearch network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.errors) {
    handleB2bHttpFailure_('Hunter.io', 'HunterDomainSearch', code, text, parsed.errors ? JSON.stringify(parsed.errors) : '', companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  const emails = Array.isArray(data.emails) ? data.emails : [];
  logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterDomainSearch', code, emails.length > 0 ? 1 : 0, emails.length, 'SUCCESS', 'Domain: ' + companyDomain + ' | Contacts: ' + emails.length, reservationId);

  return {
    pattern: String(data.pattern || '').trim(),
    contacts: emails.filter(function(item) { return item && item.value && item.first_name && item.last_name; }).map(function(item) {
      const verifRaw = item.verification && item.verification.status ? String(item.verification.status).trim().toLowerCase() : '';
      let normSt = 'unverified', verifiedFlag = false;
      if (verifRaw === 'valid') { normSt = 'valid'; verifiedFlag = true; }
      else if (verifRaw === 'accept_all') { normSt = 'catch-all'; verifiedFlag = true; }
      else if (verifRaw === 'invalid' || verifRaw === 'disposable') { normSt = 'invalid'; verifiedFlag = true; }
      return {
        provider: 'Hunter.io', discoveryMethod: 'Hunter Domain Search',
        fullName: (String(item.first_name || '').trim() + ' ' + String(item.last_name || '').trim()).trim(),
        title: String(item.position || '').trim(), linkedinUrl: sanitizeHttpUrl_(item.linkedin || ''),
        email: String(item.value || '').trim().toLowerCase(), rawStatus: verifRaw, normalizedStatus: normSt, b2bVerified: verifiedFlag,
        companyMatched: true, returnedCompany: companyName || companyDomain,
        sourceUrl: (Array.isArray(item.sources) && item.sources[0] && item.sources[0].uri) ? sanitizeHttpUrl_(item.sources[0].uri) : '',
        notes: 'Hunter.io domain-search (' + (verifRaw || ('confidence ' + (item.confidence || 0))) + ')'
      };
    })
  };
}

function callPdlPersonEnrich_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['People Data Labs'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_('People Data Labs', 1, 0, 'People Data Labs')) || 0.280)
    : 0.280;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });
  }

  const enrichUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.pdlPersonEnrichUrl) ? APP_CONFIG.pdlPersonEnrichUrl : 'https://api.peopledatalabs.com/v5/person/enrich';
  const body = { required: 'emails', min_likelihood: 6 };
  if (params.linkedinUrl) body.profile = params.linkedinUrl;
  if (params.firstName && params.lastName) { body.first_name = params.firstName; body.last_name = params.lastName; }
  else if (params.name) body.name = params.name;
  if (companyName) body.company = companyName;
  if (companyDomain) body.website = companyDomain;

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(enrichUrl, { method: 'post', contentType: 'application/json', headers: { 'X-Api-Key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(body), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'People Data Labs', clientName, campaignId, 'PdlPersonEnrich network error: ' + e.message, false);
    return null;
  }

  if (code === 404) {
    logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', 404, 0, 0, 'MISS', 'No PDL match (0 credits)', reservationId);
    return null;
  }
  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('People Data Labs', 'PdlPersonEnrich', code, text, parsed.error ? JSON.stringify(parsed.error) : '', params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  let candidateWorkEmail = '';
  if (typeof data.work_email === 'string' && data.work_email.indexOf('@') > 0 && data.work_email.indexOf('***') < 0) {
    candidateWorkEmail = data.work_email.trim().toLowerCase();
  } else if (Array.isArray(data.emails)) {
    const wo = data.emails.find(function(e) { return e && e.type === 'work' && typeof e.address === 'string' && e.address.indexOf('@') > 0 && e.address.indexOf('***') < 0; }) ||
      data.emails.find(function(e) { return e && typeof e.address === 'string' && e.address.indexOf('@') > 0 && e.address.indexOf('***') < 0 && !isPersonalEmailDomain_(e.address.split('@')[1]); });
    if (wo) candidateWorkEmail = wo.address.trim().toLowerCase();
  }

  if (data.work_email === true || (typeof data.work_email === 'string' && data.work_email.indexOf('***') >= 0)) {
    handleServiceBypassWarning_(runtimeState, 'People Data Labs', clientName, campaignId, 'PDL Free tier obfuscates emails — Pro key required.', false);
  }
  logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', code, 1, candidateWorkEmail ? 1 : 0, 'SUCCESS', 'Person: ' + (data.full_name || params.name || '') + ' | Email: ' + (candidateWorkEmail || 'none'), reservationId);
  if (!candidateWorkEmail) return null;

  const liUrl = data.linkedin_url ? sanitizeHttpUrl_('https://' + String(data.linkedin_url).replace(/^https?:\/\//i, '')) : '';
  return {
    provider: 'People Data Labs', discoveryMethod: 'PDL Person Enrich',
    fullName: String(data.full_name || params.name || '').trim(), title: String(data.job_title || '').trim(),
    linkedinUrl: liUrl, email: candidateWorkEmail, rawStatus: 'pdl_matched', normalizedStatus: 'risky', b2bVerified: false,
    companyMatched: isB2bCompanyMatch_(data.job_company_website || candidateWorkEmail.split('@')[1], data.job_company_name || '', companyDomain, companyName),
    returnedCompany: data.job_company_name || data.job_company_website || '', sourceUrl: liUrl,
    notes: 'PDL work email match (no live SMTP status)'
  };
}

function callCustomB2bEnrich_(apiKey, endpointUrl, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !endpointUrl || (runtimeState && runtimeState.b2bExhausted['Custom B2B'])) return null;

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
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' },
      payload: JSON.stringify({ firstName: params.firstName || '', lastName: params.lastName || '', fullName: params.name || '', domain: companyDomain || '', companyName: companyName || '', title: params.title || '', linkedinUrl: params.linkedinUrl || '' }),
      timeoutSeconds: 30, muteHttpExceptions: true
    });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bEnrich', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Custom B2B', clientName, campaignId, 'CustomB2bEnrich network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Custom B2B', 'CustomB2bEnrich', code, text, parsed.error, params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const email = parsed.email ? String(parsed.email).trim().toLowerCase() : '';
  logB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bEnrich', code, email ? 1 : 0, email ? 1 : 0, 'SUCCESS', 'Email: ' + (email || 'none'), reservationId);
  if (!email) return null;

  const rawSt = String(parsed.verificationStatus || parsed.status || '').trim().toLowerCase();
  const isVerified = Boolean(parsed.verified === true || rawSt === 'valid' || rawSt === 'verified');
  const normStatus = isVerified ? 'valid' : (rawSt ? normalizeEmailVerificationStatus_(rawSt) : 'risky');

  return {
    provider: 'Custom B2B', discoveryMethod: 'Custom B2B API',
    fullName: String(parsed.fullName || params.name || '').trim(), title: String(parsed.title || '').trim(),
    linkedinUrl: sanitizeHttpUrl_(parsed.linkedinUrl || ''), email: email, rawStatus: rawSt, normalizedStatus: normStatus,
    b2bVerified: isVerified || normStatus === 'catch-all' || normStatus === 'invalid',
    companyMatched: isB2bCompanyMatch_(parsed.companyDomain || '', parsed.companyName || '', companyDomain, companyName),
    returnedCompany: parsed.companyName || parsed.companyDomain || '', sourceUrl: sanitizeHttpUrl_(parsed.sourceUrl || ''),
    notes: 'Custom B2B (' + (rawSt || 'matched') + ')'
  };
}

function fetchB2bStage1Discovery_(company, settings, spreadsheet, b2bPlan, searchContext, runtimeState) {
  const empty = { candidates: [], preEnrichedByName: {}, preEnrichedByLinkedIn: {}, verifiedLinkedInUrls: {}, promptSection: '' };
  if (!b2bPlan || !Array.isArray(b2bPlan.providers) || !b2bPlan.providers.length) return empty;

  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  if (!companyDomain) return empty;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return empty;

  const maxPersonas = Math.max(1, Math.min(3, Number(settings && settings['Personas Per Company']) || 2));
  const hasSearchResults = Boolean(searchContext && searchContext.linkedinResults && searchContext.linkedinResults.length > 0);
  const apolloEntry = b2bPlan.providers.find(function(p) { return p.name === 'Apollo.io'; });
  const hunterEntry = b2bPlan.providers.find(function(p) { return p.name === 'Hunter.io'; });

  function cachePreEnriched(matchObj) {
    if (!matchObj) return;
    if (matchObj.fullName) empty.preEnrichedByName[normalizePersonaName_(matchObj.fullName)] = matchObj;
    if (matchObj.linkedinUrl) {
      const nLi = normalizeLinkedInUrl_(matchObj.linkedinUrl);
      if (nLi) { empty.preEnrichedByLinkedIn[nLi] = matchObj; empty.verifiedLinkedInUrls[nLi] = true; }
    }
  }

  if (apolloEntry && !(runtimeState && runtimeState.b2bExhausted['Apollo.io'])) {
    const rawPeople = callApolloPeopleSearch_(apolloEntry.key, companyDomain, settings['Persona Titles'] || '', campaignId, clientName, runtimeState);
    if (rawPeople.length > 0) {
      const sorted = rawPeople.slice().sort(function(a, b) { return (b.has_email ? 1 : 0) - (a.has_email ? 1 : 0); });
      if (!hasSearchResults) {
        const promptLines = ['Verified Current Decision-Makers Enriched from Apollo.io:'];
        sorted.slice(0, maxPersonas).forEach(function(p) {
          if (!p || !p.id) return;
          const match = callApolloPeopleMatch_(apolloEntry.key, { apolloId: p.id, name: p.first_name }, companyDomain, companyName, campaignId, clientName, runtimeState);
          if (match && match.companyMatched && match.fullName) {
            cachePreEnriched(match);
            empty.candidates.push(match);
            promptLines.push('• ' + match.fullName + (match.title ? (' | Title: ' + match.title) : '') + (match.linkedinUrl ? (' | LinkedIn: ' + match.linkedinUrl) : ''));
          }
        });
        if (empty.candidates.length > 0) empty.promptSection = promptLines.join('\n');
      } else {
        const roleHints = ['Apollo.io Current Employee Signals (0-Credit Role & Email Availability):'];
        sorted.slice(0, 6).forEach(function(p) {
          if (p && p.first_name) roleHints.push('• First Name: ' + p.first_name + (p.title ? (' | Title: ' + p.title) : '') + ' | Work Email Available: ' + (p.has_email ? 'Yes' : 'No'));
        });
        empty.promptSection = roleHints.join('\n');
      }
      if (empty.candidates.length > 0 || empty.promptSection) return empty;
    }
  }

  if (!hasSearchResults && hunterEntry && !(runtimeState && runtimeState.b2bExhausted['Hunter.io'])) {
    const domRes = callHunterDomainSearch_(hunterEntry.key, companyDomain, companyName, campaignId, clientName, runtimeState);
    if (domRes && domRes.contacts && domRes.contacts.length > 0) {
      const promptLines = ['Verified Corporate Contacts from Hunter.io Domain Search:'];
      if (domRes.pattern) promptLines.push('• Verified Domain Pattern: ' + domRes.pattern + '@' + companyDomain);
      domRes.contacts.slice(0, 5).forEach(function(c) {
        cachePreEnriched(c);
        empty.candidates.push(c);
        promptLines.push('• ' + c.fullName + (c.title ? (' | Title: ' + c.title) : '') + (c.linkedinUrl ? (' | LinkedIn: ' + c.linkedinUrl) : '') + (c.email ? (' | Email: ' + c.email) : ''));
      });
      empty.promptSection = promptLines.join('\n');
    }
  }
  return empty;
}

function lookupEmailInB2bProviders_(persona, companyDomain, companyName, settings, b2bPlan, b2bDiscovery, runtimeState) {
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || '');
  const normName = normalizePersonaName_(persona.name || '');
  const cachedMatch = (b2bDiscovery && normLi && b2bDiscovery.preEnrichedByLinkedIn[normLi]) ||
    (b2bDiscovery && normName && b2bDiscovery.preEnrichedByName[normName]) || null;
  if (cachedMatch && cachedMatch.email && cachedMatch.companyMatched) return cachedMatch;
  if (!b2bPlan || !Array.isArray(b2bPlan.providers) || !b2bPlan.providers.length) return null;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return null;

  const tok = extractFirstAndLastTokens_(persona.name || '');
  const params = { name: persona.name || '', firstName: tok ? tok.first : '', lastName: tok ? tok.lastHyphen : '', title: persona.title || '', linkedinUrl: persona.linkedinUrl || '' };

  let bestUnverified = null;
  for (let i = 0; i < b2bPlan.providers.length; i++) {
    const prov = b2bPlan.providers[i];
    if ((runtimeState && runtimeState.b2bExhausted[prov.name]) || (cachedMatch && cachedMatch.provider === prov.name)) continue;

    let res = null;
    if (prov.name === 'Apollo.io') res = callApolloPeopleMatch_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
    else if (prov.name === 'Hunter.io') res = callHunterEmailFinder_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
    else if (prov.name === 'People Data Labs') res = callPdlPersonEnrich_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
    else if (prov.name.toLowerCase().indexOf('custom') >= 0) res = callCustomB2bEnrich_(prov.key, prov.endpoint, params, companyDomain, companyName, campaignId, clientName, runtimeState);

    if (!res || !res.email || !res.companyMatched) continue;
    if (res.b2bVerified) return res;
    if (!bestUnverified) bestUnverified = res;
  }
  return bestUnverified;
}

/**
 * ============================================================================
 * CANDIDATE SANITIZATION & ANTI-HALLUCINATION GATES
 * ============================================================================
 */

function sanitizePersonaCandidate_(rawPersona, company, aiResponse, grounding, searchContext, b2bDiscovery) {
  const persona = Object.assign({}, rawPersona);
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const title = String(persona.title || '').trim();
  const name = String(persona.name || '').trim();

  if (!isValidRealPersonName_(name, title, companyName)) {
    return { valid: false, strippedLinkedIn: false, reason: 'Generic/placeholder or invalid person name "' + name + '"' };
  }
  const cleanEvidenceUrl = sanitizeHttpUrl_(persona.evidenceUrl || '');
  const cleanEmailSourceUrl = sanitizeHttpUrl_(persona.emailSourceUrl || '');
  const rawLi = String(persona.linkedinUrl || '').trim();
  const cleanLi = sanitizeVerifiedLinkedInUrl_(rawLi, name, companyName, aiResponse, grounding, cleanEvidenceUrl, cleanEmailSourceUrl, searchContext, b2bDiscovery);

  persona.name = name;
  persona.title = title;
  persona.linkedinUrl = cleanLi;
  persona.evidenceUrl = cleanEvidenceUrl;
  persona.emailSourceUrl = cleanEmailSourceUrl;
  if (!cleanEvidenceUrl && !cleanLi && String(persona.verificationStatus || '').toLowerCase() === 'verified') {
    persona.verificationStatus = 'Needs Review';
  }
  return { valid: true, strippedLinkedIn: Boolean(rawLi && !cleanLi), persona: persona };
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
  const nameTokens = lower.replace(/[.,'"()]+/g, ' ').split(/[\s\-]+/).filter(function(t) { return t && !honorifics[t]; });
  if (nameTokens.length < 2 || nameTokens.join('').replace(/[^a-z\u00C0-\u024F]/gi, '').length < 4) return false;

  const badTokens = { 'vp': true, 'svp': true, 'evp': true, 'avp': true, 'procurement': true, 'purchasing': true, 'sustainability': true, 'esg': true, 'compliance': true, 'director': true, 'leader': true, 'manager': true, 'officer': true, 'executive': true, 'coordinator': true, 'specialist': true, 'analyst': true, 'consultant': true, 'representative': true, 'buyer': true, 'evaluator': true, 'team': true, 'department': true, 'unknown': true, 'placeholder': true, 'anonymous': true, 'tbd': true, 'unnamed': true, 'unverified': true, 'cfo': true, 'ceo': true, 'coo': true, 'cto': true, 'cso': true, 'cio': true, 'cpo': true, 'chro': true, 'cmo': true, 'cro': true, 'chief': true, 'senior': true, 'principal': true };
  if (nameTokens.some(function(t) { return Boolean(badTokens[t]); })) return false;

  const lastTok = nameTokens[nameTokens.length - 1];
  if (lastTok === 'lead' || lastTok === 'head' || lastTok === 'rep' || lastTok === 'admin' || lastTok === 'staff') return false;

  const compStem = normalizePersonaCompanyName_(companyName || '');
  if (compStem && compStem.length >= 3 && lower.indexOf(compStem) >= 0) return false;
  return true;
}

function sanitizeHttpUrl_(rawUrl) {
  const clean = String(rawUrl || '').trim();
  if (!clean || !/^https?:\/\//i.test(clean) || /\s|\.\.\.|[<>{}\[\]]/.test(clean)) return '';
  const low = clean.toLowerCase();
  if (low.indexOf('example.com') >= 0 || low.indexOf('placeholder') >= 0) return '';
  if (/^https?:\/\/(?:www\.)?(?:linkedin\.com|twitter\.com|x\.com|facebook\.com|instagram\.com)\/?$/i.test(clean)) return '';
  if (/linkedin\.com\/(?:search|pub\/dir|jobs)\b/i.test(clean) || /(?:google\.|bing\.com|duckduckgo\.com)\/search\b/i.test(clean)) return '';
  return clean;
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
    if (low.indexOf('linkedin.com') >= 0) { info.hasLinkedInChunk = true; if (low.indexOf('linkedin.com/in/') >= 0) info.literalLinkedInUrls[normalizeLinkedInUrl_(u)] = true; }
  });
  if (grounding && grounding.citationsByUrl) {
    Object.keys(grounding.citationsByUrl).forEach(function(u) {
      const low = String(u || '').toLowerCase();
      if (low.indexOf('linkedin.com') >= 0) { info.hasLinkedInChunk = true; if (low.indexOf('linkedin.com/in/') >= 0) info.literalLinkedInUrls[normalizeLinkedInUrl_(u)] = true; }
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

function getCompanyEvidenceSnippets_(spreadsheet, campaignId, companyName) {
  const snippets = [];
  if (!spreadsheet || !companyName) return snippets;
  const evidenceSheet = spreadsheet.getSheetByName('Research Evidence');
  if (!evidenceSheet || evidenceSheet.getLastRow() <= 1) return snippets;
  const data = evidenceSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1] || '').trim() === String(campaignId).trim() &&
        String(data[i][2] || '').trim().toLowerCase().includes(companyName.toLowerCase())) {
      const snippet = String(data[i][6] || '').trim(), url = String(data[i][5] || '').trim();
      if (snippet) snippets.push('• ' + snippet + (url ? ' (Source: ' + url + ')' : ''));
    }
  }
  return snippets;
}

function buildPersonaMapperPrompt_(company, settings, evidenceSnippets, searchContext, domainStats, b2bDiscovery, useAiWebSearch) {
  const clientOwner = settings['Department'];
  const senderName = settings['Sender Name'] || 'Alex Mercer';
  const senderTitle = settings['Sender Title'] || 'Solutions Consultant';
  const senderCompany = settings['Sender Company'] || 'eValuater Solutions';
  const customNeeds = settings['Custom Business Needs'] || settings['Campaign Focus'] || settings['Notes'] || 'operational scalability and automated compliance';
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const domainHintText = (domainStats && companyDomain) ? formatDomainPatternHint_(domainStats, companyDomain) : '';
  const snippetsText = (evidenceSnippets && evidenceSnippets.length > 0) ? evidenceSnippets.slice(0, 8).join('\n') : 'No prior company research snippets recorded yet. Perform fresh discovery.';

  const parts = [
    'Act as the Senior B2B Account Researcher, Executive Persona Mapper, and Outbound Email Copywriter.',
    'Research ONLY the single existing company supplied below. Do not invent or discover other companies.',
    '',
    'OPERATIONAL CONTEXT & SENDER IDENTITY:',
    '• Client / Account Owner: ' + clientOwner,
    '• Sender: ' + senderName + ' (' + senderTitle + ' at ' + senderCompany + ')',
    '• Core Business Pain / Buying Triggers: ' + customNeeds,
    '• Research Depth: ' + (settings['Research Depth'] || 'Deep Persona') + ' | Target Titles: ' + (settings['Persona Titles'] || 'VP, Director, Head of Department, Chief Officer'),
    '',
    'EXISTING RESEARCH EVIDENCE:',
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

  parts.push(
    '', 'COMPANY PROFILE UNDER RESEARCH:', JSON.stringify(company), '',
    'STRICT RULES:',
    '1. Identify up to ' + Math.max(1, Math.min(5, Number(settings['Personas Per Company']) || 2)) + ' real named human decision-makers.',
    '2. NEVER use job titles/placeholders as "name" (never "VP Procurement", "Unknown", etc.). Omit if no real name can be confirmed.',
    '3. NEVER invent "linkedinUrl" or output bare linkedin.com / /search/ URLs; set "" if unverified.',
    '4. Match proven domain patterns or "@domain" clues; set emailDiscoveryMethod to "Published", "Public biography", "Pattern Match", or "Not Found".',
    '5. Draft a peer-to-peer email under 150 words from ' + senderName + ' (' + senderTitle + ' | ' + senderCompany + ') proposing a 7-minute intro call.',
    '',
    'Return ONLY valid JSON:',
    '{"company":{"country":"","esgFrameworks":"","reportingObligations":"","reportingMaturity":"Early Stage|Developing / Spreadsheet-reliant|Developing|Mature|Advanced|N/A","supplyChainProfile":"","scope3Exposure":"","sustainabilityDataNeeds":"","digitalTransformationSignals":"","esgGovernance":"","businessTriggers":"","solutionFit":"High|Medium|Low|Disqualified - Direct Competitor","dimensions":{"esgReportingRelevance":0,"supplyChainComplexity":0,"sustainabilityDataNeeds":0,"digitalTransformationRelevance":0,"businessTriggers":0,"solutionFit":0},"evidence":[{"url":"","claim":""}]},',
    '"personas":[{"name":"Real First Last","title":"Exact Title","personaType":"Economic Buyer|Key Decision Maker|Technical Evaluator","linkedinUrl":"","signal":"","signalDate":"YYYY-MM-DD","evidenceUrl":"","buyingSignal":"Active|Relevant|Emerging","verificationStatus":"Verified","confidence":"High|Medium|Low","fitDimensions":{"decisionAuthority":85,"functionalRelevance":90,"opportunityConnection":85,"recentActivity":80,"evidenceQuality":85},"personalizedHook":"","draftSubject":"","draftEmail":"","businessEmail":"","emailDomain":"","emailSourceUrl":"","emailDiscoveryMethod":"Published|Public biography|Pattern Match|Not Found","emailIdentityConfidence":"High|Medium|Low"}]}'
  );
  return parts.join('\n');
}

function resolvePersonaAiModel_(provider, configuredModel) {
  if (configuredModel && String(configuredModel).trim() !== '') return String(configuredModel).trim();
  if (provider === 'OPENAI') return 'gpt-4o';
  return (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultGeminiModel) ? String(APP_CONFIG.defaultGeminiModel).trim() : 'gemini-3.8-flash';
}

function getPersonaMapperSettings_(spreadsheet, campaignId) {
  const settingsSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.settings);
  const configSheet = spreadsheet.getSheetByName('Campaign Configuration');
  const campaignsSheet = spreadsheet.getSheetByName('Campaigns');
  const agentSheet = spreadsheet.getSheetByName('Agent Settings');

  const cleanCampId = String(campaignId || '').trim();
  const merged = {
    'Campaign ID': cleanCampId, 'Campaign Name': '', 'Persona Mapper Enabled': true,
    'AI Provider': '', 'AI Model': '', 'Department': '', 'Persona Titles': '', 'Search Keywords': '',
    'Campaign Focus': '', 'Custom Business Needs': '', 'Sender Name': 'Alex Mercer',
    'Sender Title': 'Solutions Consultant', 'Sender Company': 'eValuater Solutions',
    'Research Depth': 'Deep Persona', 'Personas Per Company': 2, 'Max Companies Per Run': 3,
    'Minimum Company Opportunity Score': 75, 'Minimum Persona Confidence': 85, 'Minimum Email Priority Score': 80,
    'Search Provider': 'None (AI Grounding Only)', 'Search Endpoint': '',
    'B2B DB Provider': 'None', 'B2B DB Endpoint': '',
    'Email Verification Provider': 'ZeroBounce', 'Email Verification Endpoint': '',
    'Email Sender Provider': 'Workspace Gmail (Drafts Only)', 'Email Sender Endpoint': '',
    'Include ESG Reporting Obligations': true, 'Include ESG Reporting Maturity': true, 'Include Supply Chain Complexity': true,
    'Include Scope 3 Exposure': true, 'Include Sustainability Data Challenges': true, 'Include Digital Transformation': true,
    'Include ESG Governance': true, 'Include Business Triggers': true, 'Include eValuater Solution Fit': true,
    'Weight ESG Reporting Relevance': 20, 'Weight Supply Chain Complexity': 20, 'Weight Sustainability Data Needs': 20,
    'Weight Digital Transformation Relevance': 15, 'Weight Business Triggers': 15, 'Weight eValuater Solution Fit': 10
  };

  if (campaignsSheet && campaignsSheet.getLastRow() > 1 && cleanCampId) {
    const campMatch = getPersonaMapperSheetRecords_(campaignsSheet).find(function(row) {
      return String(row['Campaign ID'] || '').trim().toLowerCase() === cleanCampId.toLowerCase();
    });
    if (campMatch) {
      if (campMatch['Campaign Config JSON']) {
        try {
          const parsed = JSON.parse(campMatch['Campaign Config JSON']);
          if (parsed && typeof parsed === 'object') {
            if (parsed.department) merged['Department'] = String(parsed.department).trim();
            if (parsed.customBusinessNeeds) merged['Custom Business Needs'] = String(parsed.customBusinessNeeds).trim();
            if (parsed.senderName) merged['Sender Name'] = String(parsed.senderName).trim();
            if (parsed.senderTitle) merged['Sender Title'] = String(parsed.senderTitle).trim();
            if (parsed.senderCompany) merged['Sender Company'] = String(parsed.senderCompany).trim();
            if (parsed.searchProvider) merged['Search Provider'] = String(parsed.searchProvider).trim();
            if (parsed.searchEndpoint) merged['Search Endpoint'] = String(parsed.searchEndpoint).trim();
            if (parsed.b2bDbProvider) merged['B2B DB Provider'] = String(parsed.b2bDbProvider).trim();
            if (parsed.b2bDbEndpoint) merged['B2B DB Endpoint'] = String(parsed.b2bDbEndpoint).trim();
          }
        } catch (e) {}
      }
      if (campMatch['Campaign Name']) merged['Campaign Name'] = String(campMatch['Campaign Name']).trim();
      if (campMatch['Department']) merged['Department'] = String(campMatch['Department']).trim();
      if (campMatch['Custom Business Needs']) merged['Custom Business Needs'] = String(campMatch['Custom Business Needs']).trim();
      if (campMatch['Sender Name']) merged['Sender Name'] = String(campMatch['Sender Name']).trim();
      if (campMatch['Sender Title']) merged['Sender Title'] = String(campMatch['Sender Title']).trim();
      if (campMatch['Sender Company']) merged['Sender Company'] = String(campMatch['Sender Company']).trim();
      if (campMatch['AI Provider']) merged['AI Provider'] = String(campMatch['AI Provider']).trim().toUpperCase();
      if (campMatch['AI Model']) merged['AI Model'] = String(campMatch['AI Model']).trim();
      if (campMatch['Email Verifier Provider']) merged['Email Verification Provider'] = String(campMatch['Email Verifier Provider']).trim();
      if (campMatch['Email Verifier Endpoint']) merged['Email Verification Endpoint'] = String(campMatch['Email Verifier Endpoint']).trim();
      if (campMatch['Email Sender Provider']) merged['Email Sender Provider'] = String(campMatch['Email Sender Provider']).trim();
      if (campMatch['Email Sender Endpoint']) merged['Email Sender Endpoint'] = String(campMatch['Email Sender Endpoint']).trim();
    }
  }

  if (configSheet && configSheet.getLastRow() > 1 && cleanCampId) {
    const data = configSheet.getDataRange().getValues(), dict = {};
    for (let r = 1; r < data.length; r++) {
      const k = String(data[r][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (k) dict[k] = data[r][1];
    }
    const activeConfigId = String(dict['CAMPAIGNID'] || '').trim();
    if (activeConfigId && activeConfigId.toLowerCase() === cleanCampId.toLowerCase()) {
      if (dict['CAMPAIGNNAME'] || dict['NAME']) merged['Campaign Name'] = String(dict['CAMPAIGNNAME'] || dict['NAME']);
      if (!merged['Department'] && (dict['DEPARTMENT'] || dict['DEPARTMENTOWNER'] || dict['CLIENTOWNER'] || dict['CLIENT'])) {
        merged['Department'] = String(dict['DEPARTMENT'] || dict['DEPARTMENTOWNER'] || dict['CLIENTOWNER'] || dict['CLIENT']).trim();
      }
      if (dict['AIPROVIDER'] || dict['PRIMARYAIPROVIDER']) merged['AI Provider'] = String(dict['AIPROVIDER'] || dict['PRIMARYAIPROVIDER']).trim().toUpperCase();
      if (dict['AIMODEL'] || dict['OPENAIMODEL'] || dict['GEMINIMODEL']) merged['AI Model'] = String(dict['AIMODEL'] || dict['OPENAIMODEL'] || dict['GEMINIMODEL']).trim();
      if (dict['TARGETTITLES'] || dict['TARGETPERSONATITLES']) merged['Persona Titles'] = String(dict['TARGETTITLES'] || dict['TARGETPERSONATITLES']);
      if (dict['SEARCHKEYWORDS']) merged['Search Keywords'] = String(dict['SEARCHKEYWORDS']);
      if (dict['CAMPAIGNFOCUS']) merged['Campaign Focus'] = String(dict['CAMPAIGNFOCUS']);
      if (dict['CUSTOMBUSINESSNEEDS']) merged['Custom Business Needs'] = String(dict['CUSTOMBUSINESSNEEDS']);
      if (dict['SENDERNAME']) merged['Sender Name'] = String(dict['SENDERNAME']);
      if (dict['SENDERTITLE']) merged['Sender Title'] = String(dict['SENDERTITLE']);
      if (dict['SENDERCOMPANY']) merged['Sender Company'] = String(dict['SENDERCOMPANY']);
      if (dict['RESEARCHDEPTH']) merged['Research Depth'] = String(dict['RESEARCHDEPTH']);
      if (dict['MINCOMPANYSCORE'] || dict['MINCOMPANYFITSCORE']) merged['Minimum Company Opportunity Score'] = Number(dict['MINCOMPANYSCORE'] || dict['MINCOMPANYFITSCORE']);
      if (dict['MINPERSONASCORE'] || dict['MINPERSONAFITSCORE']) merged['Minimum Persona Confidence'] = Number(dict['MINPERSONASCORE'] || dict['MINPERSONAFITSCORE']);
      if (dict['MINEMAILPRIORITYSCORE']) merged['Minimum Email Priority Score'] = Number(dict['MINEMAILPRIORITYSCORE']);
      if (dict['MAXCOMPANIES']) merged['Max Companies Per Run'] = Number(dict['MAXCOMPANIES']);
      if (dict['EMAILVERIFICATIONPROVIDER']) merged['Email Verification Provider'] = String(dict['EMAILVERIFICATIONPROVIDER']);
      if (dict['EMAILVERIFICATIONENDPOINT']) merged['Email Verification Endpoint'] = String(dict['EMAILVERIFICATIONENDPOINT']);
      if (dict['EMAILSENDERPROVIDER'] || dict['DISPATCHMODE']) merged['Email Sender Provider'] = String(dict['EMAILSENDERPROVIDER'] || dict['DISPATCHMODE']);
      if (dict['EMAILSENDERENDPOINT']) merged['Email Sender Endpoint'] = String(dict['EMAILSENDERENDPOINT']);
    }
  }

  if (settingsSheet && settingsSheet.getLastRow() > 1 && cleanCampId) {
    const match = getPersonaMapperSheetRecords_(settingsSheet).find(function(row) {
      return String(row['Campaign ID'] || '').trim().toLowerCase() === cleanCampId.toLowerCase();
    });
    if (match) Object.keys(match).forEach(function(k) { if (match[k] !== '' && match[k] !== null && match[k] !== undefined) merged[k] = match[k]; });
  }

  // Authoritative fail-closed ownership verification (never falls back to Growth Target)
  if (typeof resolveCampaignClientName_ === 'function') {
    merged['Department'] = resolveCampaignClientName_(cleanCampId, merged['Department'] || '', spreadsheet, {
      throwOnUnresolved: false,
      throwOnMismatch: true
    });
  }

  if (!merged['Custom Business Needs'] && merged['Notes']) merged['Custom Business Needs'] = String(merged['Notes']);

  // Only read Growth Target default model/provider overrides from Agent Settings for Growth Target
  if (agentSheet && agentSheet.getLastRow() > 1 && isPersonaLocalAgencyClient_(merged['Department'])) {
    const agentData = agentSheet.getDataRange().getValues();
    for (let i = 1; i < agentData.length; i++) {
      const k = String(agentData[i][1] || agentData[i][0] || '').trim().toUpperCase();
      const v = String(agentData[i].length >= 3 ? agentData[i][2] : agentData[i][1] || '').trim();
      if (!v) continue;
      if (k === 'PRIMARY_AI_PROVIDER' && !merged['AI Provider']) merged['AI Provider'] = v.toUpperCase();
      if (merged['AI Provider'] === 'OPENAI' && k === 'OPENAI_MODEL' && !merged['AI Model']) merged['AI Model'] = v;
      if (merged['AI Provider'] === 'GEMINI' && k === 'GEMINI_MODEL' && !merged['AI Model']) merged['AI Model'] = v;
    }
  }

  if (!merged['AI Provider']) merged['AI Provider'] = 'GEMINI';
  if (!merged['AI Model']) merged['AI Model'] = resolvePersonaAiModel_(merged['AI Provider'], '');
  return merged;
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
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      try {
        return JSON.parse(clean.slice(firstBrace, lastBrace + 1));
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
  throw new Error('AI router not available for ' + provider);
}

function getPersonaMapperCompanies_(spreadsheet, campaignId, settings, options) {
  const sheet = spreadsheet.getSheetByName('Company Database');
  if (!sheet) throw new Error('Company Database sheet was not found.');
  const skipAlreadyMapped = !(options && options.skipAlreadyMapped === false);
  const mappedTracker = skipAlreadyMapped ? getMappedCompanyTracker_(spreadsheet, campaignId) : null;
  const minScore = Number(settings && settings['Minimum Company Opportunity Score']) || 0;
  const seenInDb = { companyIds: {}, companyNames: {} };

  return getPersonaMapperSheetRecords_(sheet).filter(function(row) {
    if (String(row['Campaign ID'] || '').trim() !== String(campaignId).trim()) return false;
    const qual = String(row['Status'] || row['Qualification result'] || row['Qualification Result'] || '').trim().toLowerCase();
    if (qual && (qual.indexOf('disqualified') >= 0 || qual.indexOf('rejected') >= 0 || !/\b(qualified|approved|pass|passed|verified|enriched)\b/.test(qual))) return false;
    const score = Number(row['Company Opportunity Score'] || row['Score'] || row['initialScore'] || 0);
    if (minScore && score && score < minScore) return false;

    const cid = String(row['Company ID'] || '').trim().toLowerCase();
    const cname = normalizePersonaCompanyName_(row['Company Name'] || row['Company name'] || '');
    if (skipAlreadyMapped && mappedTracker && ((cid && mappedTracker.companyIds[cid]) || (cname && mappedTracker.companyNames[cname]))) return false;
    if ((cid && seenInDb.companyIds[cid]) || (cname && seenInDb.companyNames[cname])) return false;
    if (cid) seenInDb.companyIds[cid] = true;
    if (cname) seenInDb.companyNames[cname] = true;
    return true;
  });
}

function getMappedCompanyTracker_(spreadsheet, campaignId) {
  const tracker = { companyIds: {}, companyNames: {} };
  const targetCamp = String(campaignId || '').trim();
  if (!spreadsheet || !targetCamp) return tracker;
  [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_SHEETS_.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() <= 1) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(row) {
      if (String(row['Campaign ID'] || '').trim() !== targetCamp) return;
      const cid = String(row['Company ID'] || '').trim().toLowerCase(), cname = normalizePersonaCompanyName_(row['Company Name'] || row['Company name'] || '');
      if (cid) tracker.companyIds[cid] = true;
      if (cname) tracker.companyNames[cname] = true;
    });
  });
  return tracker;
}

function getExistingCampaignPersonas_(spreadsheet, campaignId) {
  const tracker = { linkedinUrls: {}, emails: {}, nameCompanyKeys: {} };
  const targetCamp = String(campaignId || '').trim();
  if (!spreadsheet || !targetCamp) return tracker;
  [PERSONA_MAPPER_SHEETS_.personas, PERSONA_MAPPER_SHEETS_.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() <= 1) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(row) {
      if (String(row['Campaign ID'] || '').trim() !== targetCamp) return;
      const normLi = normalizeLinkedInUrl_(row['LinkedIn URL'] || '');
      if (normLi) tracker.linkedinUrls[normLi] = true;
      const email = String(row['Business Email'] || '').trim().toLowerCase();
      if (email) tracker.emails[email] = true;
      const normName = normalizePersonaName_(row['Name'] || ''), compId = String(row['Company ID'] || '').trim().toLowerCase(), normComp = normalizePersonaCompanyName_(row['Company Name'] || row['Company name'] || '');
      if (normName && compId) tracker.nameCompanyKeys[normName + '|id:' + compId] = true;
      if (normName && normComp) tracker.nameCompanyKeys[normName + '|name:' + normComp] = true;
    });
  });
  return tracker;
}

function isDuplicatePersonaInCampaign_(persona, company, tracker, extraEmail) {
  if (!persona || !tracker) return false;
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || '');
  if (normLi && tracker.linkedinUrls[normLi]) return true;
  const email = String(extraEmail || persona.businessEmail || '').trim().toLowerCase();
  if (email && tracker.emails[email]) return true;
  const normName = normalizePersonaName_(persona.name || ''), compId = String((company && company['Company ID']) || '').trim().toLowerCase(), normComp = normalizePersonaCompanyName_((company && (company['Company Name'] || company['Company name'])) || '');
  return Boolean((normName && compId && tracker.nameCompanyKeys[normName + '|id:' + compId]) || (normName && normComp && tracker.nameCompanyKeys[normName + '|name:' + normComp]));
}

function registerPersonaInCampaignTracker_(persona, company, tracker, emailInfo) {
  if (!persona || !tracker) return;
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || '');
  if (normLi) tracker.linkedinUrls[normLi] = true;
  const email = String((emailInfo && emailInfo.businessEmail) || persona.businessEmail || '').trim().toLowerCase();
  if (email) tracker.emails[email] = true;
  const normName = normalizePersonaName_(persona.name || ''), compId = String((company && company['Company ID']) || '').trim().toLowerCase(), normComp = normalizePersonaCompanyName_((company && (company['Company Name'] || company['Company name'])) || '');
  if (normName && compId) tracker.nameCompanyKeys[normName + '|id:' + compId] = true;
  if (normName && normComp) tracker.nameCompanyKeys[normName + '|name:' + normComp] = true;
}

function normalizeLinkedInUrl_(url) {
  let clean = String(url || '').trim().toLowerCase();
  if (!clean || clean.indexOf('linkedin.com/in/') < 0) return '';
  clean = clean.replace(/^https?:\/\//i, '').replace(/^[a-z0-9-]+\.linkedin\.com\//i, 'linkedin.com/').split('?')[0].split('#')[0].replace(/\/+$/, '');
  const m = clean.match(/^linkedin\.com\/in\/([^\/]+)(?:\/[a-z]{2}(?:_[a-z]{2}|-[a-z]{2})?)?$/i);
  return (m && m[1]) ? ('linkedin.com/in/' + m[1].toLowerCase()) : clean;
}

function normalizePersonaName_(name) {
  return String(name || '').trim().toLowerCase().replace(/[.,'"()]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function normalizePersonaCompanyName_(name) {
  let clean = String(name || '').trim().toLowerCase().replace(/\([^)]*\)/g, ' ').replace(/[.,'"&]+/g, ' ').replace(/[-_/]+/g, ' ').replace(/\s+/g, ' ').trim();
  const stop = { 'inc': true, 'incorporated': true, 'corp': true, 'corporation': true, 'ltd': true, 'limited': true, 'llc': true, 'llp': true, 'lp': true, 'plc': true, 'gmbh': true, 'sa': true, 'ag': true, 'co': true, 'company': true, 'companies': true, 'of': true, 'group': true, 'holdings': true, 'canada': true, 'usa': true, 'us': true, 'division': true, 'subsidiary': true, 'branch': true };
  const words = clean.split(' ').filter(Boolean);
  while (words.length > 1 && stop[words[words.length - 1]]) words.pop();
  return words.join(' ').trim();
}

function scoreCompanyOpportunity_(result, settings) {
  const dims = result.dimensions || {};
  const map = [['esgReportingRelevance', 'Weight ESG Reporting Relevance', 20], ['supplyChainComplexity', 'Weight Supply Chain Complexity', 20], ['sustainabilityDataNeeds', 'Weight Sustainability Data Needs', 20], ['digitalTransformationRelevance', 'Weight Digital Transformation Relevance', 15], ['businessTriggers', 'Weight Business Triggers', 15], ['solutionFit', 'Weight eValuater Solution Fit', 10]];
  let weighted = 0, totalWeight = 0;
  map.forEach(function(item) { const w = configuredNumber_(settings, item[1], item[2]); weighted += clampScore_(dims[item[0]]) * w; totalWeight += w; });
  const score = totalWeight ? Math.round(weighted / totalWeight) : 85;
  return { score: score, label: score >= 75 ? 'High' : score >= 50 ? 'Medium' : 'Low', rationale: map.map(function(i) { return i[0] + ': ' + clampScore_(dims[i[0]]) + '/100'; }).join('; ') };
}

function scorePersonaFit_(dims) {
  return Math.round([['decisionAuthority', 25], ['functionalRelevance', 25], ['opportunityConnection', 25], ['recentActivity', 15], ['evidenceQuality', 10]].reduce(function(sum, item) {
    return sum + clampScore_(dims[item[0]]) * item[1];
  }, 0) / 100);
}

function normalizeEsgMaturity_(rawVal) {
  const lower = String(rawVal || '').trim().toLowerCase();
  const allowed = ['Early Stage', 'Developing / Spreadsheet-reliant', 'Developing', 'Mature', 'Advanced', 'N/A'];
  for (let i = 0; i < allowed.length; i++) if (allowed[i].toLowerCase() === lower) return allowed[i];
  if (lower.indexOf('spreadsheet') >= 0) return 'Developing / Spreadsheet-reliant';
  if (lower.indexOf('early') >= 0 || lower.indexOf('initial') >= 0) return 'Early Stage';
  if (lower.indexOf('develop') >= 0 || lower.indexOf('moderate') >= 0 || lower.indexOf('intermediate') >= 0) return 'Developing';
  if (lower.indexOf('mature') >= 0) return 'Mature';
  if (lower.indexOf('advanc') >= 0 || lower.indexOf('high') >= 0) return 'Advanced';
  return 'N/A';
}

function normalizeSolutionFit_(rawVal, scoreObj) {
  const lower = String(rawVal || '').trim().toLowerCase();
  const allowed = ['High', 'Medium', 'Low', 'Disqualified - Direct Competitor'];
  for (let i = 0; i < allowed.length; i++) if (allowed[i].toLowerCase() === lower) return allowed[i];
  if (lower.indexOf('competitor') >= 0 || lower.indexOf('disqualified') >= 0) return 'Disqualified - Direct Competitor';
  if (lower.indexOf('high') >= 0) return 'High';
  if (lower.indexOf('medium') >= 0 || lower.indexOf('moderate') >= 0) return 'Medium';
  if (lower.indexOf('low') >= 0) return 'Low';
  return (scoreObj && scoreObj.label && allowed.indexOf(scoreObj.label) >= 0) ? scoreObj.label : 'Medium';
}

function makeCompanyIntelligenceRecord_(source, enrichment, score, citations, settings) {
  const evidence = Array.isArray(enrichment.evidence) ? enrichment.evidence : [];
  const urls = citations.concat(evidence.map(function(i) { return i && i.url ? i.url : ''; })).map(sanitizeHttpUrl_).filter(Boolean);
  return {
    'Campaign ID': source['Campaign ID'], 'Campaign Name': settings['Campaign Name'] || '', 'Company ID': source['Company ID'] || '',
    'Company Name': source['Company name'] || source['Company Name'] || '', 'Country': enrichment.country || source['Country'] || source['Headquarters'] || '',
    'Industry': source['Industry'] || '', 'Company Size': source['Employee Size'] || source['Company size'] || '',
    'ESG Frameworks': enrichment.esgFrameworks || 'N/A', 'Reporting Obligations': enrichment.reportingObligations || 'Standard',
    'ESG Reporting Maturity': normalizeEsgMaturity_(enrichment.reportingMaturity), 'Supply Chain Profile': enrichment.supplyChainProfile || 'Enterprise Stack',
    'Scope 3 Exposure': enrichment.scope3Exposure || 'N/A', 'Sustainability Data Needs': enrichment.sustainabilityDataNeeds || 'Operational monitoring',
    'Digital Transformation Signals': enrichment.digitalTransformationSignals || 'Cloud architecture', 'ESG Governance': enrichment.esgGovernance || 'Director of Sustainability',
    'Business Triggers': enrichment.businessTriggers || settings['Custom Business Needs'] || '', 'eValuater Solution Fit': normalizeSolutionFit_(enrichment.solutionFit, score),
    'Company Opportunity Score': score.score, 'Company Opportunity': score.label, 'Company Score Rationale': score.rationale,
    'Evidence URLs': Array.from(new Set(urls)).join('\n'), 'Evidence Checked Date': new Date().toISOString().split('T')[0],
    'Verification Status': urls.length ? 'Verified' : 'Needs review', 'Human Review Status': 'Accepted', 'Last Enriched At': new Date().toLocaleString()
  };
}

function makePersonaRecord_(company, persona, fitScore, emailInfo, settings, personaSheet, validationCache) {
  const verificationStatus = resolveValidatedCellValue_(personaSheet, PERSONA_MAPPER_HEADERS_.personas, 'Verification Status', (persona.evidenceUrl || persona.linkedinUrl) ? ['Verified'] : ['Needs Review', 'Needs review', 'Unverified', 'Verified'], validationCache || {});
  const allowedTypes = ['Economic Buyer', 'Technical Evaluator', 'Key Decision Maker', 'Influencer', 'Disqualified / Competitor'];
  const rawType = String(persona.personaType || '').trim().toLowerCase();
  const matchedType = allowedTypes.find(function(t) { return t.toLowerCase() === rawType; }) || 'Key Decision Maker';

  let reviewStatus = 'Ready for Outreach';
  if (emailInfo.isBlockedOrInvalid) reviewStatus = 'Rejected';
  else if (!emailInfo.businessEmail || emailInfo.emailVerificationStatus === 'unverified') reviewStatus = 'Needs Review';

  return {
    'Campaign ID': company['Campaign ID'], 'Campaign Name': settings['Campaign Name'] || '', 'Company ID': company['Company ID'] || '',
    'Company Name': company['Company name'] || company['Company Name'] || '', 'Industry': company['Industry'] || '',
    'Persona ID': persona.linkedinUrl || [persona.name, company['Company ID'] || company['Company name'], company['Campaign ID']].join('|'),
    'Name': persona.name || '', 'Title': persona.title || '', 'Persona Type': matchedType,
    'LinkedIn URL': persona.linkedinUrl || '', 'Signal': persona.signal || '', 'Signal Date': persona.signalDate || new Date().toISOString().split('T')[0],
    'Evidence URL': persona.evidenceUrl || '', 'Buying Signal': titleCaseSignal_(persona.buyingSignal) || 'Active',
    'Verification Status': verificationStatus, 'Confidence': titleCaseSignal_(persona.confidence) || 'High',
    'Persona Fit Score': fitScore, 'Personalized Hook': persona.personalizedHook || '', 'Review Status': reviewStatus,
    'Last Verified At': new Date().toLocaleString(), 'Business Email': emailInfo.businessEmail, 'Email Domain': emailInfo.emailDomain,
    'Email Source URL': emailInfo.emailSourceUrl, 'Email Discovery Method': emailInfo.emailDiscoveryMethod,
    'Email Verification Status': emailInfo.emailVerificationStatus, 'Email Verification Date': emailInfo.emailVerificationDate,
    'Email Verification Provider': emailInfo.emailVerificationProvider, 'Email Identity Confidence': emailInfo.emailIdentityConfidence,
    'Email Verification Notes': emailInfo.emailVerificationNotes
  };
}

function makeEmailQueueRecord_(company, persona, companyScore, fitScore, citations, emailInfo, settings, suppressionRules) {
  const signal = titleCaseSignal_(persona.buyingSignal) || 'Active';
  const signalScore = signal === 'Active' ? 100 : signal === 'Relevant' ? 70 : 40;
  const w = [configuredNumber_(settings, 'Email Priority Weight Company Score', 50), configuredNumber_(settings, 'Email Priority Weight Persona Fit', 30), configuredNumber_(settings, 'Email Priority Weight Buying Signal', 20)];
  const total = w[0] + w[1] + w[2] || 100;
  const priority = Math.round((companyScore.score * w[0] + fitScore * w[1] + signalScore * w[2]) / total);
  const name = persona.name || '', companyName = company['Company name'] || company['Company Name'] || '';
  const urls = citations.concat([persona.evidenceUrl || '', emailInfo.emailSourceUrl || '']).map(sanitizeHttpUrl_).filter(Boolean);
  const email = String(emailInfo.businessEmail || '').trim().toLowerCase(), domain = String(emailInfo.emailDomain || '').trim().toLowerCase();
  const rules = suppressionRules || { domains: [], emails: [] };
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const verifierProv = String(emailInfo.emailVerificationProvider || settings['Email Verification Provider'] || 'Verifier').trim();

  let complianceStatus = 'Passed', suppressionCheck = 'Clear', humanApprovalStatus = 'Pending Review', sendStatus = 'Queued', sendError = '';
  const minFit = resolveNumericPersonaThreshold_(settings['Minimum Persona Confidence'], 85);

  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    complianceStatus = 'Failed - Invalid Syntax'; suppressionCheck = 'Blocked: Bad Email Syntax'; humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rolePrefixes.some(function(pre) { return email.startsWith(pre); })) {
    complianceStatus = 'Failed - Role Based'; suppressionCheck = 'Blocked: Role-Based Account'; humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rules.emails && rules.emails.includes(email)) {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Email in Lists & Settings'; humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (rules.domains && rules.domains.includes(domain)) {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Domain in Lists & Settings'; humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent'; sendError = suppressionCheck;
  } else if (emailInfo.emailVerificationStatus === 'invalid') {
    complianceStatus = 'Failed - Suppressed'; suppressionCheck = 'Blocked: Email in Lists & Settings'; humanApprovalStatus = 'Rejected (Suppression Guard)'; sendStatus = 'Suppressed - Not Sent';
    sendError = 'Blocked: ' + verifierProv + ' reported status is invalid';
  } else if (fitScore >= minFit || emailInfo.emailVerificationStatus === 'unverified') {
    humanApprovalStatus = 'Needs Review';
  }

  return {
    'Campaign ID': company['Campaign ID'], 'Campaign Name': settings['Campaign Name'] || '', 'Company ID': company['Company ID'] || '',
    'Company Name': companyName, 'Persona ID': persona.linkedinUrl || [name, company['Company ID'] || companyName, company['Campaign ID']].join('|'),
    'Name': name, 'Title': persona.title || '', 'Business Email': emailInfo.businessEmail, 'Company Opportunity Score': companyScore.score,
    'Persona Fit Score': fitScore, 'Buying Signal': signal, 'Priority Score': priority,
    'Priority Tier': priority >= 80 ? 'Tier 1' : priority >= 60 ? 'Tier 2' : 'Tier 3',
    'Priority Score Rationale': 'Company score ' + companyScore.score + ' | Persona fit ' + fitScore + ' | Signal ' + signal,
    'Draft Subject': persona.draftSubject || ((settings['Campaign Name'] || 'Collaboration') + ' for ' + companyName),
    'Draft Email': persona.draftEmail || persona.personalizedHook || '', 'Evidence URLs': Array.from(new Set(urls)).join('\n'),
    'Review Status': complianceStatus === 'Passed' ? 'Needs Review' : 'Rejected', 'Reviewer': '',
    'Reviewer Notes': suppressionCheck !== 'Clear' ? suppressionCheck : (sendError || ''), 'Reviewed At': '',
    'Human Approval Status': humanApprovalStatus, 'Approved By': '', 'Approved At': '', 'Send Status': sendStatus,
    'Sent At': '', 'Send Error': sendError, 'Country': emailInfo.country || company['Country'] || company['Headquarters'] || '',
    'Industry': company['Industry'] || '', 'Company Opportunity': companyScore.label, 'Persona Type': persona.personaType || 'Key Decision Maker',
    'LinkedIn URL': persona.linkedinUrl || '', 'Email Domain': emailInfo.emailDomain, 'Email Source URL': emailInfo.emailSourceUrl,
    'Email Discovery Method': emailInfo.emailDiscoveryMethod, 'Email Verification Status': emailInfo.emailVerificationStatus,
    'Email Verification Date': emailInfo.emailVerificationDate, 'Email Verification Provider': emailInfo.emailVerificationProvider,
    'Email Identity Confidence': emailInfo.emailIdentityConfidence, 'Email Verification Notes': emailInfo.emailVerificationNotes,
    'Queue Status': emailInfo.queueStatus, 'Compliance Status': complianceStatus, 'Suppression Check': suppressionCheck,
    'Date Added': new Date().toISOString().split('T')[0], 'Personalized Hook': persona.personalizedHook || ''
  };
}

function normalizeEmailVerificationStatus_(rawStatus) {
  const s = String(rawStatus || '').trim().toLowerCase();
  if (['valid', 'risky', 'invalid', 'catch-all', 'unverified'].indexOf(s) >= 0) return s;
  if (s === 'ok' || s === 'deliverable' || s === 'verified') return 'valid';
  if (s === 'bouncable' || s === 'bounce' || s === 'disposable') return 'invalid';
  if (s === 'catchall' || s === 'accept_all' || s === 'catch_all') return 'catch-all';
  if (s === 'unknown' || s === 'not found' || s === '') return 'unverified';
  return 'risky';
}

function prepareEmailIntelligence_(persona, company, settings, spreadsheet, suppressionRules, searchContext, domainPatternMemory, b2bPlan, b2bDiscovery, runtimeState) {
  let candidate = String(persona.businessEmail || '').trim().toLowerCase();
  let method = String(persona.emailDiscoveryMethod || (candidate ? 'Public web source' : 'Not Found')).trim();
  let sourceUrl = sanitizeHttpUrl_(persona.emailSourceUrl || '');
  if (!sourceUrl && searchContext && searchContext.emailFormatSourceUrl && /pattern/i.test(method)) sourceUrl = searchContext.emailFormatSourceUrl;

  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const domainStats = (domainPatternMemory && companyDomain && domainPatternMemory[companyDomain]) ? domainPatternMemory[companyDomain] : null;
  const hasProvenDomainPattern = Boolean(domainStats && domainStats.validPatterns && Object.keys(domainStats.validPatterns).length > 0);

  if (!candidate && persona.name && companyDomain) {
    const tok = extractFirstAndLastTokens_(persona.name);
    if (tok) {
      const validList = hasProvenDomainPattern ? Object.keys(domainStats.validPatterns).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; }) : [];
      candidate = buildEmailFromPattern_(validList[0] || 'first.last', tok, companyDomain, false);
      if (candidate && method === 'Not Found') method = 'Pattern Match';
    }
  }

  const normalizedMethod = /inferred/i.test(method) ? 'Pattern Match' : method;
  const isPublishedEmail = /publish|public|biography/i.test(normalizedMethod) && Boolean(sourceUrl);
  const rules = suppressionRules || { domains: [], emails: [] };
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];

  const verifierProviderName = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
  const hasActiveVerifier = Boolean(verifierProviderName && verifierProviderName.toLowerCase() !== 'none' && !(runtimeState && runtimeState.verifierExhausted) && resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false }));
  const hasB2bProviders = Boolean(b2bPlan && Array.isArray(b2bPlan.providers) && b2bPlan.providers.length > 0);

  function buildFinalInfo(finalEmail, finalDomain, finalMethod, finalSource, finalStatus, finalProv, finalNotes, rescuedFlag, b2bFlag) {
    const conf = titleCaseSignal_(persona.emailIdentityConfidence) || ((companyDomain && finalDomain && (finalDomain === companyDomain || finalDomain.endsWith('.' + companyDomain))) ? 'High' : 'Medium');
    let queueSt = 'Ready for Review', isBlocked = false, autoSuppress = false, notes = finalNotes || '';
    if (finalStatus === 'invalid') {
      queueSt = 'Email Verification Failed'; isBlocked = true; autoSuppress = Boolean(finalProv && finalProv !== 'None');
      notes = (notes || 'Reported invalid') + ' — Auto-rejected & suppressed.';
    } else if (finalStatus === 'catch-all' || finalStatus === 'risky') {
      notes = (rescuedFlag ? ('Alternate pattern (' + finalEmail + ') — ') : '') + 'Soft Warning: Status is ' + finalStatus + (notes ? (' (' + notes + ')') : '') + '. Queued for review.';
    } else if (finalStatus === 'unverified') {
      notes = notes || 'Unverified (no active SMTP verifier or exhausted credits) — Needs Review before sending.';
    }
    return {
      businessEmail: finalEmail, emailDomain: finalDomain, emailSourceUrl: finalSource, emailDiscoveryMethod: finalMethod,
      emailVerificationStatus: finalStatus, emailVerificationDate: new Date().toISOString().split('T')[0],
      emailVerificationProvider: finalProv || verifierProviderName || 'None', emailIdentityConfidence: conf,
      emailVerificationNotes: notes, queueStatus: queueSt, country: persona.country || '',
      isBlockedOrInvalid: isBlocked, shouldAutoSuppress: autoSuppress, rescuedByFallback: Boolean(rescuedFlag), b2bMatched: Boolean(b2bFlag)
    };
  }

  let activeEmail = candidate, activeDomain = (activeEmail && activeEmail.indexOf('@') > 0) ? activeEmail.slice(activeEmail.lastIndexOf('@') + 1) : companyDomain;

  if (activeEmail) {
    if (isPersonalEmailDomain_(activeDomain)) {
      return { businessEmail: '', emailDomain: activeDomain, emailSourceUrl: sourceUrl, emailDiscoveryMethod: normalizedMethod, emailVerificationStatus: 'invalid', emailVerificationDate: '', emailVerificationProvider: '', emailIdentityConfidence: 'None', emailVerificationNotes: 'Personal domain rejected; professional domain required.', queueStatus: 'Email Research Required', country: persona.country || '', isBlockedOrInvalid: true, shouldAutoSuppress: false, rescuedByFallback: false, b2bMatched: false };
    }
    const isRole = rolePrefixes.some(function(pre) { return activeEmail.indexOf(pre) === 0; });
    const isSup = Boolean((rules.emails && rules.emails.indexOf(activeEmail) >= 0) || (activeDomain && rules.domains && rules.domains.indexOf(activeDomain) >= 0));
    if (isRole || isSup) {
      return { businessEmail: activeEmail, emailDomain: activeDomain, emailSourceUrl: sourceUrl, emailDiscoveryMethod: normalizedMethod, emailVerificationStatus: 'unverified', emailVerificationDate: new Date().toISOString().split('T')[0], emailVerificationProvider: verifierProviderName || 'None', emailIdentityConfidence: 'Low', emailVerificationNotes: isRole ? 'Skipped API checks: role-based email blocked by Suppression Guard.' : 'Skipped API checks: email/domain already blocked in Lists & Settings.', queueStatus: 'Email Verification Failed', country: persona.country || '', isBlockedOrInvalid: true, shouldAutoSuppress: false, rescuedByFallback: false, b2bMatched: false };
    }
  }

  // PATH 1: Stage 1 pre-enriched B2B hit
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || ''), normName = normalizePersonaName_(persona.name || '');
  const preB2b = (b2bDiscovery && normLi && b2bDiscovery.preEnrichedByLinkedIn[normLi]) || (b2bDiscovery && normName && b2bDiscovery.preEnrichedByName[normName]) || null;
  if (preB2b && preB2b.email && preB2b.companyMatched) {
    const preDom = preB2b.email.slice(preB2b.email.lastIndexOf('@') + 1);
    if (preB2b.b2bVerified) {
      if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, preDom, persona.name, preB2b.email, preB2b.normalizedStatus);
      return buildFinalInfo(preB2b.email, preDom, preB2b.discoveryMethod, sourceUrl || preB2b.sourceUrl, preB2b.normalizedStatus, preB2b.provider, preB2b.notes, false, true);
    }
    activeEmail = preB2b.email; activeDomain = preDom; method = preB2b.discoveryMethod;
    if (!sourceUrl && preB2b.sourceUrl) sourceUrl = preB2b.sourceUrl;
    if (hasActiveVerifier) {
      const vRes = callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
      if (vRes.configured) {
        const vStatus = normalizeEmailVerificationStatus_(vRes.status);
        if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, vStatus);
        return buildFinalInfo(activeEmail, activeDomain, method, sourceUrl, vStatus, vRes.provider, vRes.notes, false, true);
      }
    }
    return buildFinalInfo(activeEmail, activeDomain, method, sourceUrl, preB2b.normalizedStatus || 'risky', preB2b.provider, preB2b.notes, false, true);
  }

  // PATH 2: Published Email OR Proven Domain-Pattern Memory + Email Verifier (Cheapest First)
  let alreadyVerifiedInvalid = false;
  if (activeEmail && /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(activeEmail) && hasActiveVerifier && (isPublishedEmail || hasProvenDomainPattern)) {
    const vRes = callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
    if (vRes.configured) {
      const vStatus = normalizeEmailVerificationStatus_(vRes.status);
      if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, vStatus);
      if (vStatus === 'valid' || vStatus === 'catch-all' || vStatus === 'risky') {
        return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, vStatus, vRes.provider, vRes.notes, false, false);
      }
      if (vStatus === 'invalid') alreadyVerifiedInvalid = true;
    }
  }

  // PATH 3: Optional B2B DB Lookup
  if (hasB2bProviders && companyDomain) {
    const b2bMatch = lookupEmailInB2bProviders_(persona, companyDomain, companyName, settings, b2bPlan, b2bDiscovery, runtimeState);
    if (b2bMatch && b2bMatch.email) {
      const b2bDom = b2bMatch.email.slice(b2bMatch.email.lastIndexOf('@') + 1);
      const b2bSource = sourceUrl || b2bMatch.sourceUrl || '';
      if (b2bMatch.b2bVerified) {
        if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, b2bDom, persona.name, b2bMatch.email, b2bMatch.normalizedStatus);
        return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, b2bMatch.normalizedStatus, b2bMatch.provider, b2bMatch.notes, false, true);
      }
      if (hasActiveVerifier && !(runtimeState && runtimeState.verifierExhausted)) {
        const vRes = callConfiguredEmailVerifier_(b2bMatch.email, settings, spreadsheet, runtimeState);
        if (vRes.configured) {
          const vStatus = normalizeEmailVerificationStatus_(vRes.status);
          if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, b2bDom, persona.name, b2bMatch.email, vStatus);
          return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, vStatus, vRes.provider, b2bMatch.notes + ' -> ' + vRes.notes, false, true);
        }
      }
      return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, b2bMatch.normalizedStatus || 'risky', b2bMatch.provider, b2bMatch.notes + ' (No SMTP verifier — Needs Review)', false, true);
    }
  }

  // PATH 4: Pattern Fallback + Verifier (+ 1-Retry Alternate) or Safe Unverified Hold
  if (!activeEmail) {
    return { businessEmail: '', emailDomain: '', emailSourceUrl: sourceUrl, emailDiscoveryMethod: 'Not Found', emailVerificationStatus: '', emailVerificationDate: '', emailVerificationProvider: '', emailIdentityConfidence: 'None', emailVerificationNotes: 'No suitable business email found.', queueStatus: 'Email Research Required', country: persona.country || '', isBlockedOrInvalid: true, shouldAutoSuppress: false, rescuedByFallback: false, b2bMatched: false };
  }
  if (!activeDomain || !/^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(activeEmail)) {
    return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, 'invalid', verifierProviderName || 'Syntax Check', 'Email syntax invalid.', false, false);
  }

  if (hasActiveVerifier && !(runtimeState && runtimeState.verifierExhausted)) {
    let verifier = alreadyVerifiedInvalid
      ? { configured: true, status: 'invalid', subStatus: '', provider: verifierProviderName, notes: verifierProviderName + ': invalid' }
      : callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
    let normalizedStatus = normalizeEmailVerificationStatus_(verifier.configured ? verifier.status : 'unverified');
    let rescuedByFallback = false;

    if (domainPatternMemory && verifier.configured && !alreadyVerifiedInvalid) {
      recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, normalizedStatus);
    }

    const deadMx = { 'no_dns_entries': true, 'mx_not_found': true, 'domain_not_found': true, 'disposable': true, 'toxic': true };
    if (verifier.configured && normalizedStatus === 'invalid' && !deadMx[String(verifier.subStatus || '').toLowerCase()] &&
        /pattern/i.test(normalizedMethod) && !(runtimeState && runtimeState.verifierExhausted)) {
      const alternates = buildAlternateEmailCandidates_(persona.name, activeDomain, activeEmail, domainStats, rules);
      if (alternates.length > 0) {
        const altEmail = alternates[0];
        const altVerifier = callConfiguredEmailVerifier_(altEmail, settings, spreadsheet, runtimeState);
        const altStatus = normalizeEmailVerificationStatus_(altVerifier.configured ? altVerifier.status : 'unverified');
        if (domainPatternMemory && altVerifier.configured) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, altEmail, altStatus);
        if (altStatus === 'valid' || altStatus === 'catch-all' || altStatus === 'risky') {
          activeEmail = altEmail; verifier = altVerifier; normalizedStatus = altStatus; rescuedByFallback = true;
        } else if (altStatus === 'invalid') {
          activeEmail = altEmail; verifier = altVerifier; normalizedStatus = 'invalid';
        }
      }
    }
    return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, normalizedStatus, verifier.provider || verifierProviderName, verifier.notes, rescuedByFallback, false);
  }

  return buildFinalInfo(
    activeEmail, activeDomain, normalizedMethod, sourceUrl, 'unverified',
    verifierProviderName === 'None' ? 'None' : (verifierProviderName + ' (Bypassed)'),
    verifierProviderName === 'None' ? 'No Email Verifier or B2B DB match — held as unverified / Needs Review.' : 'Email Verifier bypassed (unconfigured or out of credits) — held as unverified / Needs Review.',
    false, false
  );
}

function isValidVerifierKeyValue_(val) {
  return isValidPersonaSecretValue_(val);
}

function resolveVerifierApiKey_(spreadsheet, settings, options) {
  const opts = options || {};
  const provider = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
  if (provider === 'None') return '';

  const pLower = provider.toLowerCase();
  const candidateKeys = [];
  if (pLower.indexOf('zerobounce') >= 0) candidateKeys.push('ZEROBOUNCE_API_KEY');
  else if (pLower.indexOf('millionverifier') >= 0) candidateKeys.push('MILLIONVERIFIER_API_KEY');
  else if (pLower.indexOf('neverbounce') >= 0) candidateKeys.push('NEVERBOUNCE_API_KEY');
  else if (pLower.indexOf('custom') >= 0) candidateKeys.push('CUSTOM_VERIFIER_API_KEY');
  candidateKeys.push('VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY');

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      candidateKeys,
      { campaignId: campaignId, clientName: clientName },
      {
        serviceLabel: provider + ' Email Verifier',
        throwOnMissing: Boolean(opts.throwOnMissing),
        spreadsheet: spreadsheet
      }
    );
    return isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '';
  }

  const fallback = resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
  if (!fallback.key && opts.throwOnMissing) {
    throw new Error('Missing verifier credential "' + fallback.expectedProperty + '" in Project Settings > Script Properties.');
  }
  return fallback.key || '';
}

function callConfiguredEmailVerifier_(email, settings, spreadsheet, runtimeState) {
  const provider = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
  if (provider === 'None') {
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Email verification set to None.' };
  }
  const campaignId = settings['Campaign ID'] || '';
  const clientName = settings['Department'] || '';
  if (!clientName) {
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Client / Owner unresolved — verification skipped.' };
  }

  if (runtimeState && runtimeState.verifierExhausted) {
    return { configured: false, outOfCredits: true, status: 'unverified', subStatus: '', provider: provider, notes: provider + ' bypassed (out of credits or unavailable).' };
  }

  const apiKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false });
  if (!apiKey) {
    handleServiceBypassWarning_(runtimeState, provider, clientName, campaignId, 'No verifier API key configured — held as unverified.', false);
    if (runtimeState) runtimeState.verifierExhausted = true;
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Verifier key not set; held as unverified.' };
  }

  const p = provider.toLowerCase();
  let url = '', reqOpts = { method: 'get', timeoutSeconds: 30, muteHttpExceptions: true }, svcLabel = provider;
  if (p.indexOf('zerobounce') >= 0) {
    svcLabel = 'ZeroBounce';
    url = 'https://api.zerobounce.net/v2/validate?api_key=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email) + '&ip_address=';
  } else if (p.indexOf('millionverifier') >= 0) {
    svcLabel = 'MillionVerifier';
    url = 'https://api.millionverifier.com/api/v3/?api=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email);
  } else if (p.indexOf('neverbounce') >= 0) {
    svcLabel = 'NeverBounce';
    url = 'https://api.neverbounce.com/v4/single/check?key=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email);
  } else if (p.indexOf('custom') >= 0) {
    svcLabel = 'Custom HTTPS';
    const customEp = String(settings['Email Verification Endpoint'] || '').trim();
    if (!customEp || !/^https:\/\//i.test(customEp)) {
      handleServiceBypassWarning_(runtimeState, svcLabel, clientName, campaignId, 'Custom HTTPS endpoint missing or invalid — held as unverified.', false);
      if (runtimeState) runtimeState.verifierExhausted = true;
      return { configured: false, status: 'unverified', subStatus: '', provider: 'Custom HTTPS', notes: 'Custom HTTPS endpoint missing; queued unverified.' };
    }
    url = customEp + (customEp.indexOf('?') >= 0 ? '&' : '?') + 'email=' + encodeURIComponent(email);
    reqOpts = { method: 'get', headers: { Authorization: 'Bearer ' + apiKey }, timeoutSeconds: 30, muteHttpExceptions: true };
  } else {
    handleServiceBypassWarning_(runtimeState, provider, clientName, campaignId, 'Verifier not mapped — held as unverified.', false);
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Verifier not mapped; queued unverified.' };
  }

  const verifReserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_(svcLabel, 1, 0, svcLabel)) || 0.01)
    : 0.01;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: verifReserveUsd });
  }

  function logVerif(svcName, code, statusStr, detailsText) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: svcName, operation: 'EmailVerification', httpStatus: code, inputUnits: statusStr === 'SUCCESS' ? 1 : 0, outputUnits: 0, status: statusStr, details: detailsText, modelName: svcName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
  }

  try {
    const response = UrlFetchApp.fetch(url, reqOpts);
    const code = response.getResponseCode();
    const text = response.getContentText() || '';
    let body = {};
    try { body = JSON.parse(text || '{}'); } catch (e) {}

    const errMsg = body.error || body.message ||
      (svcLabel === 'NeverBounce' && body.status && body.status !== 'success' ? body.status : '') ||
      (svcLabel === 'MillionVerifier' && String(body.result || '').toLowerCase() === 'error' ? (body.errorcode || 'MillionVerifier error') : '');

    const isErr = code >= 300 ||
      Boolean(body.error) ||
      (svcLabel === 'NeverBounce' && String(body.status || '').toLowerCase() !== 'success') ||
      (svcLabel === 'MillionVerifier' && String(body.result || '').toLowerCase() === 'error');

    if (isErr) {
      const exhausted = isCreditExhaustedResponse_(code, text, errMsg);
      logVerif(svcLabel, code, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', String(errMsg || text).slice(0, 180));
      if (runtimeState) {
        if (exhausted || code === 401 || code === 403) {
          runtimeState.verifierExhausted = true;
        }
        handleServiceBypassWarning_(
          runtimeState,
          svcLabel,
          clientName,
          campaignId,
          'HTTP ' + code + ': ' + String(errMsg || text).slice(0, 130),
          exhausted
        );
      }
      return { configured: !exhausted, outOfCredits: exhausted, status: 'unverified', subStatus: '', provider: svcLabel, notes: exhausted ? (svcLabel + ' out of credits — bypassed.') : (svcLabel + ' bypassed (HTTP ' + code + ')') };
    }

    const rawSt = String(body.status || body.result || 'unverified').toLowerCase();
    const subSt = String(body.sub_status || body.subresult || '').toLowerCase();
    logVerif(svcLabel, code, 'SUCCESS', 'Email: ' + email + ' | Status: ' + rawSt + (subSt ? (' (' + subSt + ')') : ''));

    return {
      configured: true, status: normalizeEmailVerificationStatus_(rawSt), subStatus: subSt,
      provider: svcLabel, notes: svcLabel + ': ' + rawSt + (subSt ? (' (' + subSt + ')') : '')
    };
  } catch (err) {
    if (String(err && err.message ? err.message : err).indexOf('RUNAWAY LOOP ABORTED') >= 0) throw err;
    logVerif(svcLabel, 500, 'ERROR', err.toString().slice(0, 180));
    handleServiceBypassWarning_(runtimeState, svcLabel, clientName, campaignId, 'Verification request error: ' + err.message, false);
    return { configured: true, status: 'unverified', subStatus: '', provider: svcLabel, notes: 'Verification request error: ' + err.message };
  }
}

function loadSuppressionRulesFromSettings_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName('Lists & Settings');
  if (!sheet || sheet.getLastRow() <= 1) return { domains: [], emails: [] };
  const data = sheet.getDataRange().getValues(), rules = { domains: [], emails: [] };
  for (let i = 1; i < data.length; i++) {
    const ln = String(data[i][0] || '').trim().toLowerCase(), val = String(data[i][1] || '').trim().toLowerCase(), st = String(data[i][2] || '').trim().toLowerCase();
    if ((st === 'active' || st === 'true' || st === '') &&
        (ln.includes('suppression') || ln.includes('blacklist') || ln.includes('opt-out') || ln.includes('competitor')) && val) {
      if (val.includes('@')) rules.emails.push(val);
      else rules.domains.push(val.replace(/^@/, ''));
    }
  }
  return rules;
}

function recordPersonaGroundingEvidence_(spreadsheet, campaignId, company, persona, grounding, defaultQuery, searchContext) {
  const evidenceSheet = spreadsheet.getSheetByName('Research Evidence');
  if (!evidenceSheet) return;
  const evidenceUrl = sanitizeHttpUrl_(persona.evidenceUrl || '') || String(persona.linkedinUrl || '').trim() || sanitizeHttpUrl_(persona.emailSourceUrl || '');
  if (!evidenceUrl) return;

  const personaName = String(persona.name || '').trim(), companyName = String(company['Company name'] || company['Company Name'] || '').trim();
  const entityName = personaName ? (personaName + ' (' + companyName + ')') : companyName;
  const normUrl = typeof normalizeSourceUrl_ === 'function' ? normalizeSourceUrl_(evidenceUrl) : evidenceUrl.replace(/\/+$/, '').toLowerCase();
  const normLi = normalizeLinkedInUrl_(evidenceUrl);
  const isSearchVerified = Boolean(searchContext && searchContext.allVerifiedUrls && (searchContext.allVerifiedUrls[normUrl] || (normLi && searchContext.allVerifiedUrls[normLi])));
  const isGrounded = Boolean(isSearchVerified || (grounding.citationsByUrl && grounding.citationsByUrl[normUrl]));
  const conf = titleCaseSignal_(persona.confidence);
  const verificationScore = isGrounded ? 'High' : ((conf === 'High' || conf === 'Medium') ? 'Medium' : 'Unknown');
  const snippet = String(persona.signal || persona.personalizedHook || persona.buyingSignal || (persona.title + ' at ' + companyName)).trim();
  const sq = grounding.searchQueries || [];
  const sQuery = (searchContext && searchContext.allVerifiedUrls && (searchContext.allVerifiedUrls[normUrl] || (normLi && searchContext.allVerifiedUrls[normLi]))) || '';
  const evidenceRow = ['EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), campaignId, entityName, 'Persona', sq.length > 0 ? sq.join('; ') : (sQuery || defaultQuery || ('Persona search: ' + (persona.title || 'Leadership') + ' at ' + companyName)), evidenceUrl, snippet, verificationScore, new Date().toLocaleString()];

  if (typeof savePreparedPersonaEvidenceRows_ === 'function') {
    try { savePreparedPersonaEvidenceRows_(campaignId, [evidenceRow]); return; } catch (e) {}
  }
  evidenceSheet.appendRow(evidenceRow);
}

function recordCompanyGroundingEvidence_(spreadsheet, campaignId, company, evItem, grounding, defaultQuery, searchContext) {
  const evidenceSheet = spreadsheet.getSheetByName('Research Evidence');
  if (!evidenceSheet || !evItem || !evItem.url) return;
  const evidenceUrl = sanitizeHttpUrl_(evItem.url);
  if (!evidenceUrl) return;

  const companyName = String(company['Company name'] || company['Company Name'] || '').trim();
  const normUrl = typeof normalizeSourceUrl_ === 'function' ? normalizeSourceUrl_(evidenceUrl) : evidenceUrl.replace(/\/+$/, '').toLowerCase();
  const isGrounded = Boolean((searchContext && searchContext.allVerifiedUrls && searchContext.allVerifiedUrls[normUrl]) || (grounding.citationsByUrl && grounding.citationsByUrl[normUrl]));
  const sq = grounding.searchQueries || [];
  const sQuery = (searchContext && searchContext.allVerifiedUrls && searchContext.allVerifiedUrls[normUrl]) || '';
  const evidenceRow = ['EVD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), campaignId, companyName, 'Company', sq.length > 0 ? sq.join('; ') : (sQuery || defaultQuery || 'Deep company persona research'), evidenceUrl, String(evItem.claim || evItem.extracted_information || 'Account research trigger').trim(), isGrounded ? 'High' : 'Medium', new Date().toLocaleString()];

  if (typeof savePreparedPersonaEvidenceRows_ === 'function') {
    try { savePreparedPersonaEvidenceRows_(campaignId, [evidenceRow]); return; } catch (e) {}
  }
  evidenceSheet.appendRow(evidenceRow);
}

function extractPersonaDomainFromUrl_(url) {
  if (!url) return '';
  return String(url).trim().toLowerCase().replace(/^https?:\/\//i, '').replace(/^www\./i, '').split('/')[0].split('?')[0].split('#')[0];
}

function isPersonalEmailDomain_(domain) {
  return ['gmail.com', 'googlemail.com', 'outlook.com', 'hotmail.com', 'live.com', 'yahoo.com', 'icloud.com', 'me.com', 'aol.com', 'proton.me', 'protonmail.com'].indexOf(String(domain).toLowerCase()) >= 0;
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

function getPersonaMapperSheetRecords_(sheet) {
  if (!sheet || sheet.getLastRow() < 2 || sheet.getLastColumn() < 1) return [];
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const headers = values[0].map(function(v) { return String(v || '').trim(); });
  return values.slice(1).filter(function(row) {
    return row.some(function(v) { return v !== '' && v !== null; });
  }).map(function(row) {
    const record = {};
    headers.forEach(function(h, idx) { if (h) record[h] = row[idx]; });
    return record;
  });
}

function ensurePersonaMapperSheets_(spreadsheet) {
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

  ensureCanonicalExecutionLogsSheet_(spreadsheet);

  const evSheet = spreadsheet.getSheetByName(PERSONA_MAPPER_SHEETS_.evidence);
  if (evSheet && evSheet.getLastColumn() > 0) {
    evSheet.getRange(1, 1, 1, evSheet.getLastColumn())
      .setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe')
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
    evSheet.setFrozenRows(1);
  }
}

function upsertPreservingNonEmpty_(sheet, headers, keyType, record) {
  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];

  function cellVal(row, header) { const i = headers.indexOf(header); return i >= 0 ? row[i] : ''; }
  function same(row, header, val) { return String(cellVal(row, header) || '').trim().toLowerCase() === String(val || '').trim().toLowerCase(); }
  function sameNormCompany(row) {
    const recId = String(record['Company ID'] || '').trim().toLowerCase(), rowId = String(cellVal(row, 'Company ID') || '').trim().toLowerCase();
    if (recId && rowId && recId === rowId) return true;
    const recN = normalizePersonaCompanyName_(record['Company Name'] || ''), rowN = normalizePersonaCompanyName_(cellVal(row, 'Company Name') || '');
    return Boolean(recN && rowN && recN === rowN);
  }
  function matches(row) {
    if (!same(row, 'Campaign ID', record['Campaign ID'])) return false;
    if (keyType === 'company') return sameNormCompany(row);
    const recLi = normalizeLinkedInUrl_(record['LinkedIn URL'] || ''), rowLi = normalizeLinkedInUrl_(cellVal(row, 'LinkedIn URL') || '');
    if (recLi && rowLi && recLi === rowLi) return true;
    const recEm = String(record['Business Email'] || '').trim().toLowerCase(), rowEm = String(cellVal(row, 'Business Email') || '').trim().toLowerCase();
    if (recEm && rowEm && recEm === rowEm) return true;
    if (keyType === 'queue') {
      const recPid = String(record['Persona ID'] || '').trim(), rowPid = String(cellVal(row, 'Persona ID') || '').trim();
      if (recPid && rowPid && (normalizeLinkedInUrl_(recPid) || recPid.toLowerCase()) === (normalizeLinkedInUrl_(rowPid) || rowPid.toLowerCase())) return true;
    }
    const recN = normalizePersonaName_(record['Name'] || ''), rowN = normalizePersonaName_(cellVal(row, 'Name') || '');
    return Boolean(recN && rowN && recN === rowN && sameNormCompany(row));
  }

  let targetRow = 0;
  for (let i = 0; i < rows.length; i++) if (matches(rows[i])) { targetRow = i + 2; break; }
  if (!targetRow) {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([headers.map(function(h) { return record[h] === undefined ? '' : record[h]; })]);
    return;
  }
  const existing = sheet.getRange(targetRow, 1, 1, headers.length).getValues()[0], updated = existing.slice();
  headers.forEach(function(h, idx) {
    const inc = record[h];
    if ((existing[idx] === '' || existing[idx] === null) && inc !== undefined && inc !== '' && inc !== null) updated[idx] = inc;
  });
  sheet.getRange(targetRow, 1, 1, headers.length).setValues([updated]);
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
  const str = String(val || '').trim(), num = Number(str);
  if (isFinite(num) && str !== '') return num >= 90 ? 2 : 1;
  return confidenceRank_(str || 'Medium');
}

function resolveNumericPersonaThreshold_(val, fallback) {
  const num = Number(val);
  return (isFinite(num) && val !== '' && val !== null) ? num : fallback;
}

function toBoolean_(value) {
  if (value === true) return true;
  return ['true', 'yes', '1', 'enabled'].indexOf(String(value || '').trim().toLowerCase()) >= 0;
}

function clampScore_(value) {
  const num = Number(value);
  return isFinite(num) ? Math.max(0, Math.min(100, Math.round(num))) : 0;
}

function confidenceRank_(value) {
  const norm = titleCaseSignal_(value);
  return norm === 'High' ? 2 : norm === 'Medium' ? 1 : 0;
}

function titleCaseSignal_(value) {
  const norm = String(value || '').trim().toLowerCase();
  return norm ? norm.charAt(0).toUpperCase() + norm.slice(1) : '';
}