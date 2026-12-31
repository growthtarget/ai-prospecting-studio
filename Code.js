/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * MASTER CONTROLLER, CLIENT ISOLATION ENGINE & UNIFIED TOP MENU
 * ============================================================================
 * File: Code.js / Code.gs
 * ============================================================================
 */

/**
 * 26 Core Canonical Header Columns for Persona Mapper Settings (Cols A:Z)
 */
const PERSONA_MAPPER_26_CORE_HEADERS = [
  'Campaign ID',
  'Campaign Name',
  'Persona Mapper Enabled',
  'AI Provider',
  'AI Model',
  'Persona Titles',
  'Search Keywords',
  'Campaign Focus',
  'Evidence Period Months',
  'Research Depth',
  'Weight Business Need Fit',
  'Weight ICP Fit',
  'Minimum Company Opportunity Score',
  'Minimum Persona Confidence',
  'Minimum Email Priority Score',
  'Human Approval Required',
  'Auto Send Enabled',
  'Email Priority Weight Company Score',
  'Email Priority Weight Persona Fit',
  'Email Priority Weight Buying Signal',
  'Notes',
  'Max Companies Per Run',
  'Email Verification Provider',
  'Email Verification Endpoint',
  'Email Sender Provider',
  'Email Sender Endpoint'
];

/**
 * Extended 30 Header Columns for Persona Mapper Settings (26 Core + 4 Trailing AA:AD)
 */
const PERSONA_MAPPER_30_HEADERS = PERSONA_MAPPER_26_CORE_HEADERS.concat([
  'Search Provider',
  'B2B DB Provider',
  'Sender Email',
  'Personas Per Company'
]);

/**
 * Retired ESG / eValuater JSON keys stripped when re-saving campaigns.
 */
const RETIRED_CAMPAIGN_CONFIG_KEYS_ = [
  'incEsgObligations', 'incEsgMaturity', 'incSupplyChain', 'incScope3',
  'incDataChallenges', 'incDigital', 'incEsgGovernance', 'incTriggers', 'incEvaluater',
  'weightEsgReporting', 'weightSupplyChain', 'weightDataChallenges',
  'weightDigital', 'weightTriggers', 'weightEvaluaterFit'
];

/**
 * Validates and normalizes Business Need Fit (%) and ICP Fit (%) weights.
 * When allowDefaultFallback is true, missing/invalid legacy values resolve to 60 / 40.
 * When allowDefaultFallback is false (explicit save), values must be 0..100 and total 100.
 */
function resolveValidatedCompanyFitWeights_(rawBn, rawIcp, allowDefaultFallback) {
  function parseRawWeight(v) {
    if (v === undefined || v === null || v === '') return NaN;
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    const s = String(v).trim();
    if (!s) return NaN;
    const n = Number(s.replace(/%$/, '').trim());
    return isFinite(n) ? n : NaN;
  }

  const bnProvided = (rawBn !== undefined && rawBn !== null && String(rawBn).trim() !== '');
  const icpProvided = (rawIcp !== undefined && rawIcp !== null && String(rawIcp).trim() !== '');

  if (!bnProvided && !icpProvided) {
    return { bn: 60, icp: 40 };
  }

  if (!bnProvided || !icpProvided) {
    if (allowDefaultFallback) return { bn: 60, icp: 40 };
    throw new Error('Both Business Need Fit (%) and ICP Fit (%) must be provided and total 100%.');
  }

  let bn = parseRawWeight(rawBn);
  let icp = parseRawWeight(rawIcp);
  const bnStr = String(rawBn).trim();
  const icpStr = String(rawIcp).trim();

  if (isFinite(bn) && isFinite(icp) && bn >= 0 && bn <= 1 && icp >= 0 && icp <= 1 &&
      !bnStr.endsWith('%') && !icpStr.endsWith('%') && Math.abs((bn + icp) - 1) < 0.01) {
    bn = Math.round(bn * 100);
    icp = Math.round(icp * 100);
  }

  if (!isFinite(bn) || bn < 0 || bn > 100) {
    if (allowDefaultFallback) return { bn: 60, icp: 40 };
    throw new Error('Business Need Fit (%) must be a number between 0 and 100.');
  }
  if (!isFinite(icp) || icp < 0 || icp > 100) {
    if (allowDefaultFallback) return { bn: 60, icp: 40 };
    throw new Error('ICP Fit (%) must be a number between 0 and 100.');
  }
  if (Math.abs((bn + icp) - 100) > 0.001) {
    if (allowDefaultFallback) return { bn: 60, icp: 40 };
    throw new Error('Business Need Fit (%) and ICP Fit (%) must total 100% (got ' + (bn + icp) + '%).');
  }

  return { bn: bn, icp: icp };
}

/**
 * Master 28 Canonical Header Columns for Campaigns Tab (LOCKED SCHEMA)
 * Column 4 (Index 3) = Status
 */
const CAMPAIGNS_MASTER_HEADERS = [
  'Campaign ID',
  'Campaign Name',
  'Department',
  'Status',
  'Target Countries',
  'Target Industries',
  'Company Size',
  'Discovery Limit',
  'Research Depth',
  'Evidence Period Months',
  'Min Company Score',
  'Min Persona Score',
  'Min Email Priority Score',
  'Target Titles',
  'Campaign Focus',
  'Search Keywords',
  'Custom Business Needs',
  'AI Provider',
  'AI Model',
  'Email Verifier Provider',
  'Email Verifier Endpoint',
  'Email Sender Provider',
  'Email Sender Endpoint',
  'Sender Name',
  'Sender Title',
  'Sender Company',
  'Campaign Config JSON',
  'Last Modified'
];

/**
 * Unified spreadsheet resolver for Sheets UI, Triggers, and standalone Web App calls.
 */
function getStudioSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

/**
 * Headless-safe toast helper (no-ops cleanly outside Google Sheets UI).
 */
function safeStudioToast_(ss, message, title, seconds) {
  if (typeof safeToast_ === 'function') {
    safeToast_(ss, message, title, seconds);
    return;
  }
  try {
    const target = ss || getStudioSpreadsheet_();
    if (target && typeof target.toast === 'function') {
      target.toast(String(message || ''), String(title || 'Growth Signal'), Number(seconds) || 5);
    }
  } catch (e) {}
}

/**
 * Standard ISO-8601 timestamp formatter (yyyy-MM-dd HH:mm:ss)
 */
function formatStudioIsoTimestamp_(dateVal) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const ss = getStudioSpreadsheet_();
  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Standard ISO-8601 date formatter (yyyy-MM-dd)
 */
function formatStudioIsoDate_(dateVal) {
  const d = (dateVal instanceof Date) ? dateVal : new Date();
  const ss = getStudioSpreadsheet_();
  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

/**
 * Helper to clean and normalize keys (removes spaces, underscores, symbols, uppercase)
 */
function normalizeStudioKey(str) {
  return String(str || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

/**
 * Helper to verify a string is a real secret/key and not a sheet status placeholder.
 */
function isStudioValidSecretValue_(val) {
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
 * Identifies whether a Client / Owner name refers to the local/agency brand ("Growth Target").
 * Empty/unresolved names MUST return false (fail-closed) so unresolved ownership never uses agency keys.
 */
function isLocalAgencyClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  const norm = normalizeStudioKey(clean);
  return (
    norm === 'GROWTHTARGET' ||
    norm === 'LOCAL' ||
    norm === 'AGENCY' ||
    norm === 'DEFAULT'
  );
}

/**
 * Compares two Client / Owner labels safely (case-insensitive, treats local agency aliases consistently).
 */
function clientNamesMatch_(a, b) {
  const cleanA = String(a || '').trim();
  const cleanB = String(b || '').trim();
  if (!cleanA || !cleanB) return false;
  if (isLocalAgencyClient_(cleanA) && isLocalAgencyClient_(cleanB)) return true;
  return normalizeStudioKey(cleanA) === normalizeStudioKey(cleanB);
}

/**
 * Builds canonical Script Property prefix for an external client: e.g. "Pilot Acme" -> "CLIENT_PILOT_ACME_".
 */
function normalizeClientPropertyPrefix_(clientName) {
  const clean = String(clientName || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return clean ? ('CLIENT_' + clean + '_') : '';
}

/**
 * Reads extended attributes stored in "Campaigns" Column AA (Campaign Config JSON) for a Campaign ID.
 */
function readCampaignExtendedJson_(ss, campaignId) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  const cid = String(campaignId || '').trim().toLowerCase();
  if (!spreadsheet || !cid) return {};

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (!campSheet || campSheet.getLastRow() <= 1) return {};

  const data = campSheet.getDataRange().getValues();
  const headers = data[0].map(function(h) { return normalizeStudioKey(h); });
  const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
  const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON');
  if (jsonIdx < 0) return {};

  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idIdx] || '').trim().toLowerCase() === cid) {
      const rawJson = data[r][jsonIdx];
      if (!rawJson) return {};
      try {
        const parsed = JSON.parse(rawJson);
        return (parsed && typeof parsed === 'object') ? parsed : {};
      } catch (e) {
        return {};
      }
    }
  }
  return {};
}

/**
 * Dynamically locates the Campaign Performance Rollup title, header, and first data row
 * on "Dashboard" (supports both legacy Row 16/17/18 and upgraded Row 17/18/19 layouts).
 */
function findDashboardRollupLayout_(dashSheet) {
  const fallback = { titleRow: 17, headerRow: 18, dataStartRow: 19 };
  if (!dashSheet) return fallback;

  const lastRow = Math.max(dashSheet.getLastRow(), 22);
  const scanMax = Math.min(lastRow, 30);
  const colA = dashSheet.getRange(1, 1, scanMax, 1).getValues();

  let titleRow = -1;
  let headerRow = -1;
  for (let r = 13; r < colA.length; r++) {
    const val = String(colA[r][0] || '').trim();
    const norm = normalizeStudioKey(val);
    if (norm === 'CAMPAIGNPERFORMANCEROLLUP') {
      titleRow = r + 1;
    } else if (norm === 'CAMPAIGNID' && r >= 14) {
      headerRow = r + 1;
      break;
    }
  }

  if (headerRow > 0) {
    return {
      titleRow: titleRow > 0 ? titleRow : (headerRow - 1),
      headerRow: headerRow,
      dataStartRow: headerRow + 1
    };
  }
  if (titleRow > 0) {
    return {
      titleRow: titleRow,
      headerRow: titleRow + 1,
      dataStartRow: titleRow + 2
    };
  }
  return fallback;
}

/**
 * Standalone fallback to apply live COUNTIFS formulas on Dashboard if SheetSetup.js is not loaded.
 */
function applyDashboardLiveFormulasFallback_(dashSheet) {
  if (typeof applyDashboardLiveFormulas_ === 'function') {
    applyDashboardLiveFormulas_(dashSheet);
    return;
  }
  if (!dashSheet || dashSheet.getLastRow() < 4) return;
  const rollupLayout = findDashboardRollupLayout_(dashSheet);
  const kpiMaxRow = Math.min(dashSheet.getLastRow(), rollupLayout.titleRow - 1);
  let outreachRowNum = -1;
  let dispatchRowNum = -1;

  if (kpiMaxRow >= 4) {
    const labels = dashSheet.getRange(4, 1, kpiMaxRow - 3, 1).getValues();
    for (let i = 0; i < labels.length; i++) {
      const rowNum = 4 + i;
      const norm = normalizeStudioKey(labels[i][0]);
      if (norm.indexOf('DISCOVERED') >= 0 && (norm.indexOf('COMPAN') >= 0 || norm.indexOf('QUALIF') >= 0)) {
        dashSheet.getRange(rowNum, 2).setNumberFormat('0').setFormula('=IF($B$2="",0,COUNTIFS(\'Company Database\'!$J:$J,$B$2,\'Company Database\'!$I:$I,"Qualified"))');
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Discovery Complete","Pending Discovery")');
      } else if (norm.indexOf('PERSONALEADS') >= 0 || norm.indexOf('IDENTIFIEDLEAD') >= 0) {
        dashSheet.getRange(rowNum, 2).setNumberFormat('0').setFormula('=IF($B$2="",0,COUNTIFS(\'Persona Leads\'!$A:$A,$B$2))');
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Mapping Complete","Pending Mapping")');
      } else if (norm.indexOf('GMAILOUTREACH') >= 0 || norm.indexOf('OUTREACHDRAFTS') >= 0 || norm.indexOf('DRAFTSCREATED') >= 0) {
        outreachRowNum = rowNum;
        dashSheet.getRange(rowNum, 2).setNumberFormat('0').setFormula(
          '=IF($B$2="",0,' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Draft Created")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Draft Created in Gmail")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Sent")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Pushed to Sequencer"))'
        );
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Outreach Ready","No Drafts Yet")');
      } else if (norm.indexOf('SUPPRESSED') >= 0 || norm.indexOf('BLOCKED') >= 0) {
        dashSheet.getRange(rowNum, 2).setNumberFormat('0').setFormula(
          '=IF($B$2="",0,' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$V:$V,"*Rejected*")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$V:$V,"*Suppression*",\'Prospect Review Queue\'!$V:$V,"<>*Rejected*")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$AP:$AP,"Failed*",\'Prospect Review Queue\'!$V:$V,"<>*Rejected*",\'Prospect Review Queue\'!$V:$V,"<>*Suppression*"))'
        );
      } else if (norm.indexOf('EMAILDISPATCH') >= 0 || norm.indexOf('DISPATCHCHANNEL') >= 0) {
        dispatchRowNum = rowNum;
      }
    }
    if (dispatchRowNum > 0 && outreachRowNum > 0) {
      dashSheet.getRange(dispatchRowNum, 3).setNumberFormat('0').setFormula('=B' + outreachRowNum);
    }
  }

  const lastR = dashSheet.getLastRow();
  if (lastR >= rollupLayout.dataStartRow) {
    for (let r = rollupLayout.dataStartRow; r <= lastR; r++) {
      const campVal = String(dashSheet.getRange(r, 1).getValue() || '').trim();
      if (!campVal) continue;
      dashSheet.getRange(r, 5).setNumberFormat('0').setFormula('=IF(A' + r + '="",0,COUNTIFS(\'Company Database\'!$J:$J,A' + r + '))');
      dashSheet.getRange(r, 6).setNumberFormat('0').setFormula(
        '=IF(A' + r + '="",0,' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Draft Created")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Draft Created in Gmail")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Sent")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Pushed to Sequencer"))'
      );
    }
  }
}

/**
 * Looks up a Campaign ID in "Campaign Configuration" only if CAMPAIGN_ID matches campaignId.
 */
function lookupCampaignConfigClientName_(campaignId, ss) {
  const cid = String(campaignId || '').trim();
  if (!cid || !ss) return { foundCampaign: false, clientName: '', source: '' };

  const cfgSheet = ss.getSheetByName('Campaign Configuration');
  if (!cfgSheet || cfgSheet.getLastRow() <= 1) {
    return { foundCampaign: false, clientName: '', source: '' };
  }

  const cfgData = cfgSheet.getDataRange().getValues();
  const dict = {};
  for (let r = 1; r < cfgData.length; r++) {
    const k = normalizeStudioKey(cfgData[r][0]);
    if (k) dict[k] = cfgData[r][1];
  }

  const cfgId = String(dict['CAMPAIGNID'] || '').trim();
  if (cfgId && cfgId.toLowerCase() === cid.toLowerCase()) {
    const cfgDept = String(dict['DEPARTMENT'] || dict['CLIENTOWNER'] || dict['CLIENT'] || '').trim();
    return {
      foundCampaign: true,
      clientName: cfgDept,
      source: cfgDept ? 'Campaign Configuration' : 'Campaign Configuration (Missing Department)'
    };
  }

  return { foundCampaign: false, clientName: '', source: '' };
}

/**
 * Looks up authoritative campaign ownership from "Campaigns" (Col C / Col AA JSON)
 * and matching "Campaign Configuration". Never guesses or falls back to Growth Target.
 */
function lookupCampaignOwnershipRecord_(campaignId, spreadsheet) {
  const cid = String(campaignId || '').trim();
  const ss = spreadsheet || getStudioSpreadsheet_();
  if (!cid || !ss) {
    return { foundCampaign: false, clientName: '', source: '' };
  }

  const cidLower = cid.toLowerCase();
  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    const headers = cData[0].map(function(h) { return normalizeStudioKey(h); });
    const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const deptIdx = headers.indexOf('DEPARTMENT') >= 0 ? headers.indexOf('DEPARTMENT') : 2;
    const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON');

    for (let r = 1; r < cData.length; r++) {
      if (String(cData[r][idIdx] || '').trim().toLowerCase() === cidLower) {
        const directDept = deptIdx >= 0 ? String(cData[r][deptIdx] || '').trim() : '';
        if (directDept) {
          return { foundCampaign: true, clientName: directDept, source: 'Campaigns' };
        }
        if (jsonIdx >= 0 && cData[r][jsonIdx]) {
          try {
            const parsed = JSON.parse(cData[r][jsonIdx]);
            if (parsed && parsed.department && String(parsed.department).trim()) {
              return { foundCampaign: true, clientName: String(parsed.department).trim(), source: 'Campaigns JSON' };
            }
          } catch (e) {}
        }
        const cfgMatch = lookupCampaignConfigClientName_(cid, ss);
        if (cfgMatch.foundCampaign && cfgMatch.clientName) {
          return cfgMatch;
        }
        return { foundCampaign: true, clientName: '', source: 'Campaigns (Missing Department)' };
      }
    }
  }

  return lookupCampaignConfigClientName_(cid, ss);
}

/**
 * Resolves the authoritative Client / Owner name associated with a Campaign ID.
 * FAIL-CLOSED DESIGN:
 * - Always checks Campaigns / matching Campaign Configuration BEFORE trusting explicitClientName.
 * - Throws immediately if an existing campaign record conflicts with explicitClientName.
 * - Never falls back to "Growth Target" on stale/invalid IDs, missing Department, or missing context.
 */
function resolveCampaignClientName_(campaignId, explicitClientName, spreadsheet, options) {
  const opts = options || {};
  const ss = spreadsheet || getStudioSpreadsheet_();
  const cid = String(campaignId || '').trim();
  const supplied = String(explicitClientName || '').trim();

  if (cid) {
    const rec = lookupCampaignOwnershipRecord_(cid, ss);
    if (rec.foundCampaign) {
      if (!rec.clientName) {
        const missingDeptMsg = 'Campaign "' + cid + '" exists in ' + rec.source +
          ' without a Client / Owner ("Department"). Assign a valid Department in Campaigns before running.';
        if (opts.throwOnUnresolved) {
          throw new Error(missingDeptMsg);
        }
        return '';
      }
      if (supplied && !clientNamesMatch_(rec.clientName, supplied)) {
        const mismatchMsg = 'Ownership mismatch for Campaign "' + cid + '": recorded owner is "' +
          rec.clientName + '", but caller supplied "' + supplied + '".';
        if (opts.throwOnMismatch !== false) {
          throw new Error(mismatchMsg);
        }
        return '';
      }
      return rec.clientName;
    }

    if (opts.allowExplicitClientWhenUnregistered === true && supplied) {
      return supplied;
    }

    const notFoundMsg = 'Campaign "' + cid + '" was not found in Campaigns or Campaign Configuration; ownership cannot be verified.';
    if (opts.throwOnUnresolved) {
      throw new Error(notFoundMsg);
    }
    return '';
  }

  if (supplied) {
    return supplied;
  }

  if (opts.throwOnUnresolved) {
    throw new Error('Cannot resolve client ownership: neither Campaign ID nor Client / Owner was provided.');
  }
  return '';
}

/**
 * Universal Strict Credential Resolver (ZERO fallback for external clients or unresolved ownership).
 */
function resolveClientScopedSecret_(basePropertyNames, context, options) {
  const bases = Array.isArray(basePropertyNames) ? basePropertyNames : [basePropertyNames];
  const opts = options || {};
  const ctx = (context && typeof context === 'object')
    ? context
    : { campaignId: context ? String(context) : '' };

  const ss = opts.spreadsheet || getStudioSpreadsheet_();
  const rawCampaignId = String(ctx.campaignId || '').trim();
  const explicitClient = String(ctx.clientName || '').trim();

  let clientName = '';
  let ownershipError = '';

  try {
    clientName = resolveCampaignClientName_(rawCampaignId, explicitClient, ss, {
      throwOnUnresolved: true,
      throwOnMismatch: true,
      allowExplicitClientWhenUnregistered: Boolean(opts.allowExplicitClientWhenUnregistered)
    });
  } catch (ownErr) {
    ownershipError = String(ownErr && ownErr.message ? ownErr.message : ownErr);
    if (ownershipError.indexOf('Ownership mismatch') >= 0 || opts.throwOnMissing) {
      throw new Error(
        ownershipError + ' (Fail-closed client isolation active — Growth Target keys are never used as fallback.)'
      );
    }
    return {
      key: '',
      clientName: '',
      isLocal: false,
      propertyUsed: '',
      expectedProperty: '',
      ownershipError: ownershipError
    };
  }

  if (!clientName) {
    const emptyErr = 'Client ownership could not be resolved.';
    if (opts.throwOnMissing) {
      throw new Error(emptyErr + ' (Fail-closed client isolation active.)');
    }
    return {
      key: '',
      clientName: '',
      isLocal: false,
      propertyUsed: '',
      expectedProperty: '',
      ownershipError: emptyErr
    };
  }

  const isLocal = isLocalAgencyClient_(clientName);
  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  if (!isLocal) {
    const prefix = normalizeClientPropertyPrefix_(clientName);
    const expectedProperty = prefix + bases[0];
    const normTargets = bases.map(function(b) {
      return normalizeStudioKey(prefix + b);
    });

    for (let k in scriptProps) {
      if (normTargets.indexOf(normalizeStudioKey(k)) >= 0 && isStudioValidSecretValue_(scriptProps[k])) {
        return {
          key: String(scriptProps[k]).trim(),
          clientName: clientName,
          isLocal: false,
          propertyUsed: k,
          expectedProperty: expectedProperty,
          ownershipError: ''
        };
      }
    }

    if (opts.throwOnMissing) {
      const label = opts.serviceLabel || bases[0];
      throw new Error(
        'Missing client credential for "' + clientName + '" (' + label + '). ' +
        'Set Script Property "' + expectedProperty + '" in Project Settings > Script Properties. ' +
        '(Strict client isolation is active — local keys are never used as fallback.)'
      );
    }

    return {
      key: '',
      clientName: clientName,
      isLocal: false,
      propertyUsed: '',
      expectedProperty: expectedProperty,
      ownershipError: ''
    };
  }

  const normBases = bases.map(function(b) { return normalizeStudioKey(b); });

  for (let k in scriptProps) {
    if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
    if (normBases.indexOf(normalizeStudioKey(k)) >= 0 && isStudioValidSecretValue_(scriptProps[k])) {
      return {
        key: String(scriptProps[k]).trim(),
        clientName: clientName,
        isLocal: true,
        propertyUsed: k,
        expectedProperty: bases[0],
        ownershipError: ''
      };
    }
  }

  if (opts.throwOnMissing) {
    const label = opts.serviceLabel || bases[0];
    throw new Error(
      'Missing local agency credential for "' + clientName + '" (' + label + '). ' +
      'Set Script Property "' + bases[0] + '" in Project Settings > Script Properties.'
    );
  }

  return {
    key: '',
    clientName: clientName,
    isLocal: true,
    propertyUsed: '',
    expectedProperty: bases[0],
    ownershipError: ''
  };
}

/**
 * Returns active registered clients from Tab 15 ("Lists & Settings").
 */
function getRegisteredClientsList_(ss) {
  if (typeof getRegisteredClientsFromSettings_ === 'function') {
    return getRegisteredClientsFromSettings_(ss);
  }
  const spreadsheet = ss || getStudioSpreadsheet_();
  const clients = [];
  const seen = {};
  let hasAnyClientRow = false;

  if (spreadsheet) {
    const sheet = spreadsheet.getSheetByName('Lists & Settings');
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const listName = String(data[i][0] || '').trim().toLowerCase();
        const val = String(data[i][1] || '').trim();
        const status = String(data[i][2] || '').trim().toLowerCase();
        const isActive = (status === 'active' || status === 'true' || status === '');
        if (val && (listName === 'client - account' || listName === 'client / owner' || listName === 'client')) {
          hasAnyClientRow = true;
          if (isActive && !seen[val.toLowerCase()]) {
            clients.push(val);
            seen[val.toLowerCase()] = true;
          }
        }
      }
    }
  }
  if (clients.length > 0) return clients;
  return ['Growth Target'];
}

/**
 * Returns Client - Account names explicitly marked Inactive in Tab 15 ("Lists & Settings").
 */
function getInactiveClientsList_(ss) {
  if (typeof getInactiveClientsFromSettings_ === 'function') {
    return getInactiveClientsFromSettings_(ss);
  }
  const spreadsheet = ss || getStudioSpreadsheet_();
  const inactive = [];
  const activeSet = {};
  const seenInactive = {};

  if (spreadsheet) {
    const sheet = spreadsheet.getSheetByName('Lists & Settings');
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const listName = String(data[i][0] || '').trim().toLowerCase();
        const val = String(data[i][1] || '').trim();
        const status = String(data[i][2] || '').trim().toLowerCase();
        if (!val || !(listName === 'client - account' || listName === 'client / owner' || listName === 'client')) {
          continue;
        }
        const isActive = (status === 'active' || status === 'true' || status === '');
        if (isActive) {
          activeSet[val.toLowerCase()] = true;
        } else if (!seenInactive[val.toLowerCase()]) {
          inactive.push(val);
          seenInactive[val.toLowerCase()] = true;
        }
      }
    }
  }
  return inactive.filter(function(name) {
    return !activeSet[name.toLowerCase()];
  });
}

/**
 * Checks whether a Client / Owner name is marked Inactive in "Lists & Settings".
 */
function isCampaignClientInactive_(ss, clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  const inactiveClients = getInactiveClientsList_(ss) || [];
  return inactiveClients.some(function(name) {
    return clientNamesMatch_(name, clean);
  });
}

/**
 * Reads a campaign's Column D Status from "Campaigns" and whether its Client / Owner
 * is marked Inactive in "Lists & Settings".
 */
function getCampaignOperationalState_(ss, campaignId) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  const cid = String(campaignId || '').trim();
  const cidLow = cid.toLowerCase();
  let foundCampaign = false;
  let campaignStatus = '';
  let campaignDept = '';

  if (spreadsheet && cid) {
    const campSheet = spreadsheet.getSheetByName('Campaigns');
    if (campSheet && campSheet.getLastRow() > 1) {
      const cData = campSheet.getDataRange().getValues();
      const headers = cData[0].map(function(h) { return normalizeStudioKey(h); });
      const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
      const deptIdx = headers.indexOf('DEPARTMENT') >= 0 ? headers.indexOf('DEPARTMENT') : 2;
      const statusIdx = headers.indexOf('STATUS') >= 0 ? headers.indexOf('STATUS') : 3;

      for (let r = 1; r < cData.length; r++) {
        if (String(cData[r][idIdx] || '').trim().toLowerCase() === cidLow) {
          foundCampaign = true;
          if (deptIdx >= 0) campaignDept = String(cData[r][deptIdx] || '').trim();
          if (statusIdx >= 0) campaignStatus = String(cData[r][statusIdx] || '').trim();
          break;
        }
      }
    }
  }

  const resolvedClient = cid
    ? (resolveCampaignClientName_(cid, campaignDept, spreadsheet, { throwOnMismatch: false }) || campaignDept)
    : '';
  const clientInactive = resolvedClient ? isCampaignClientInactive_(spreadsheet, resolvedClient) : false;

  return {
    campaignId: cid,
    foundCampaign: foundCampaign,
    clientName: resolvedClient,
    clientInactive: clientInactive,
    campaignStatus: campaignStatus || (foundCampaign ? 'Active' : '')
  };
}

/**
 * Shared safety guard enforced before running Discovery, Persona Mapping, Auto Mode,
 * Draft Creation, or Live Email Dispatch:
 * - Always blocks Inactive clients (from Lists & Settings).
 * - Always blocks Paused / Completed / Archived / Inactive campaigns (Campaigns Col D).
 * - Option A for Draft: allows setup & safe drafts (options.allowDraft !== false);
 *   Auto Mode and Live Direct Send pass allowDraft: false.
 */
function assertCampaignRunnable_(ss, campaignId, options) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  const opts = options || {};
  const actionLabel = String(opts.actionLabel || 'this operation').trim();
  const allowDraft = opts.allowDraft !== false;
  const cid = String(campaignId || '').trim();

  if (!cid) {
    throw new Error('Cannot run ' + actionLabel + ': No Campaign ID provided.');
  }

  const verifiedClient = resolveCampaignClientName_(cid, '', spreadsheet, {
    throwOnUnresolved: true,
    throwOnMismatch: true
  });
  const state = getCampaignOperationalState_(spreadsheet, cid);
  const clientName = verifiedClient || state.clientName;

  if (isCampaignClientInactive_(spreadsheet, clientName)) {
    throw new Error(
      'Client "' + clientName + '" is marked Inactive in Lists & Settings. ' +
      'Reactivate "' + clientName + '" in Lists & Settings before running ' + actionLabel + ' for "' + cid + '".'
    );
  }

  const rawStatus = String(state.campaignStatus || '').trim();
  const statusLow = rawStatus.toLowerCase();

  if (statusLow === 'paused' || statusLow === 'completed' || statusLow === 'archived' || statusLow === 'inactive') {
    throw new Error(
      'Campaign "' + cid + '" has Status = "' + rawStatus + '" in Campaigns (Column D). ' +
      'Change Status to "Active" before running ' + actionLabel + '.'
    );
  }

  if (statusLow === 'draft' && !allowDraft) {
    throw new Error(
      'Campaign "' + cid + '" is still in "Draft" status in Campaigns (Column D). ' +
      'Change Status to "Active" before running ' + actionLabel + '.'
    );
  }

  return {
    campaignId: cid,
    clientName: clientName,
    clientInactive: false,
    campaignStatus: rawStatus || 'Active',
    foundCampaign: state.foundCampaign
  };
}

/**
 * Cancels any scheduled Auto Pipeline continuation trigger if it belongs to
 * campaignId or clientName, and logs AUTO_PIPELINE_CANCELLED.
 */
function cancelAutoPipelineIfMatching_(ss, campaignId, clientName, reasonMsg) {
  if (typeof loadAutoPipelineContinuationState_ !== 'function' ||
      typeof clearAutoPipelineContinuation_ !== 'function') {
    return false;
  }
  const activeAuto = loadAutoPipelineContinuationState_();
  if (!activeAuto || !activeAuto.campaignId) return false;

  const autoCid = String(activeAuto.campaignId || '').trim();
  const autoClient = String(activeAuto.clientName || '').trim() ||
    resolveCampaignClientName_(autoCid, '', ss, { throwOnMismatch: false });

  const campMatches = Boolean(campaignId && autoCid.toLowerCase() === String(campaignId).trim().toLowerCase());
  const clientMatches = Boolean(clientName && autoClient && clientNamesMatch_(autoClient, clientName));
  if (!campMatches && !clientMatches) return false;

  clearAutoPipelineContinuation_();
  if (typeof logAutoPipelineEvent_ === 'function') {
    logAutoPipelineEvent_(
      ss,
      autoCid,
      'AUTO_PIPELINE_CANCELLED',
      autoClient || 'Auto Orchestrator',
      'INFO',
      String(reasonMsg || 'Scheduled Auto continuation cancelled.')
    );
  }
  return true;
}

/**
 * Filters the "Campaigns" tab (Column C = Department / Client Owner) using native
 * Google Sheets FilterCriteria so only campaigns belonging to clientName are shown.
 */
function filterCampaignsSheetByClient_(ss, clientName) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  if (!spreadsheet) return;

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (!campSheet) return;

  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) return;

  const expectedLastRow = campSheet.getLastRow();
  const expectedLastCol = campSheet.getLastColumn();
  if (expectedLastRow <= 1 || expectedLastCol < 1) {
    const staleFilter = campSheet.getFilter();
    if (staleFilter) staleFilter.remove();
    return;
  }

  const headers = campSheet.getRange(1, 1, 1, expectedLastCol).getValues()[0];
  let deptColIndex = -1;
  for (let c = 0; c < headers.length; c++) {
    const h = normalizeStudioKey(headers[c]);
    if (h === 'DEPARTMENT' || h === 'CLIENTOWNER' || h === 'CLIENTACCOUNT' || h === 'CLIENT') {
      deptColIndex = c + 1;
      break;
    }
  }
  if (deptColIndex === -1 && expectedLastCol >= 3) {
    deptColIndex = 3;
  }
  if (deptColIndex === -1) return;

  const targetLower = cleanClient.toLowerCase();
  const numDataRows = expectedLastRow - 1;

  let filter = campSheet.getFilter();
  if (filter) {
    const fRange = filter.getRange();
    if (fRange.getRow() !== 1 || fRange.getLastRow() !== expectedLastRow || fRange.getLastColumn() < expectedLastCol) {
      filter.remove();
      filter = null;
    }
  }

  if (!filter) {
    filter = campSheet.getRange(1, 1, expectedLastRow, expectedLastCol).createFilter();
  }

  const colValues = campSheet.getRange(2, deptColIndex, numDataRows, 1).getValues();
  const hiddenValues = [];
  const seen = {};

  for (let i = 0; i < colValues.length; i++) {
    const rawVal = String(colValues[i][0] === null || colValues[i][0] === undefined ? '' : colValues[i][0]);
    const trimmedLower = rawVal.trim().toLowerCase();
    if (trimmedLower && trimmedLower !== targetLower && !seen[rawVal]) {
      hiddenValues.push(rawVal);
      seen[rawVal] = true;
    }
  }

  if (hiddenValues.length > 0) {
    const criteria = SpreadsheetApp.newFilterCriteria()
      .setHiddenValues(hiddenValues)
      .build();
    filter.setColumnFilterCriteria(deptColIndex, criteria);
  } else {
    filter.removeColumnFilterCriteria(deptColIndex);
  }
}

/**
 * Filters the "Dashboard" tab's Campaign Performance Rollup table (Col C = Department).
 */
function filterDashboardRollupByClient_(ss, clientName) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  if (!spreadsheet) return;

  const dashSheet = spreadsheet.getSheetByName('Dashboard');
  if (!dashSheet) return;

  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) return;

  let headerRow = -1;
  let deptColIndex = 3;
  const scanMax = Math.min(dashSheet.getLastRow(), 30);
  if (scanMax >= 15) {
    const scanCols = Math.min(Math.max(dashSheet.getLastColumn(), 7), 10);
    const scanVals = dashSheet.getRange(15, 1, scanMax - 14, scanCols).getValues();
    for (let r = 0; r < scanVals.length; r++) {
      const colA = normalizeStudioKey(scanVals[r][0]);
      if (colA === 'CAMPAIGNID') {
        headerRow = 15 + r;
        for (let c = 0; c < scanVals[r].length; c++) {
          const h = normalizeStudioKey(scanVals[r][c]);
          if (h === 'DEPARTMENT' || h === 'CLIENTOWNER' || h === 'CLIENTACCOUNT' || h === 'CLIENT') {
            deptColIndex = c + 1;
            break;
          }
        }
        break;
      }
    }
  }

  if (headerRow === -1) {
    const staleFilter = dashSheet.getFilter();
    if (staleFilter) staleFilter.remove();
    return;
  }

  const rollupCols = 7;
  const expectedLastCol = Math.max(dashSheet.getLastColumn(), rollupCols);
  const rawLastRow = dashSheet.getLastRow();
  let dataLastRow = headerRow;

  if (rawLastRow > headerRow) {
    const bodyVals = dashSheet.getRange(headerRow + 1, 1, rawLastRow - headerRow, expectedLastCol).getValues();
    for (let i = bodyVals.length - 1; i >= 0; i--) {
      const hasContent = bodyVals[i].some(function(cell) {
        return cell !== '' && cell !== null && cell !== undefined;
      });
      if (hasContent) {
        dataLastRow = headerRow + 1 + i;
        break;
      }
    }
  }

  if (dataLastRow <= headerRow) {
    const staleFilter = dashSheet.getFilter();
    if (staleFilter) staleFilter.remove();
    return;
  }

  const targetLower = cleanClient.toLowerCase();
  const numDataRows = dataLastRow - headerRow;

  let filter = dashSheet.getFilter();
  if (filter) {
    const fRange = filter.getRange();
    if (fRange.getRow() !== headerRow || fRange.getLastRow() !== dataLastRow || fRange.getLastColumn() < rollupCols) {
      filter.remove();
      filter = null;
    }
  }

  if (!filter) {
    filter = dashSheet.getRange(headerRow, 1, numDataRows + 1, rollupCols).createFilter();
  }

  const colValues = dashSheet.getRange(headerRow + 1, deptColIndex, numDataRows, 1).getValues();
  const hiddenValues = [];
  const seen = {};

  for (let i = 0; i < colValues.length; i++) {
    const rawVal = String(colValues[i][0] === null || colValues[i][0] === undefined ? '' : colValues[i][0]);
    const trimmedLower = rawVal.trim().toLowerCase();
    if (trimmedLower && trimmedLower !== targetLower && !seen[rawVal]) {
      hiddenValues.push(rawVal);
      seen[rawVal] = true;
    }
  }

  if (hiddenValues.length > 0) {
    const criteria = SpreadsheetApp.newFilterCriteria()
      .setHiddenValues(hiddenValues)
      .build();
    filter.setColumnFilterCriteria(deptColIndex, criteria);
  } else {
    filter.removeColumnFilterCriteria(deptColIndex);
  }
}

/**
 * Adds or reactivates a Client / Account in "Lists & Settings" (6 cols A:F).
 */
function addClientAccountToSettings(clientName) {
  const cleanName = String(clientName || '').trim();
  if (!cleanName) {
    throw new Error('Client name cannot be empty.');
  }

  const ss = getStudioSpreadsheet_();
  if (!ss) throw new Error('No active spreadsheet found.');

  let sheet = ss.getSheetByName('Lists & Settings');
  if (!sheet) {
    sheet = ss.insertSheet('Lists & Settings');
    sheet.appendRow(['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added']);
  }

  let foundRow = -1;
  if (sheet.getLastRow() > 1) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const listType = String(data[i][0] || '').trim().toLowerCase();
      const val = String(data[i][1] || '').trim();
      if ((listType === 'client - account' || listType === 'client / owner' || listType === 'client') &&
          val.toLowerCase() === cleanName.toLowerCase()) {
        foundRow = i + 1;
        break;
      }
    }
  }

  const todayIso = formatStudioIsoDate_();
  if (foundRow > 1) {
    sheet.getRange(foundRow, 2).setValue(cleanName);
    sheet.getRange(foundRow, 3).setValue('Active');
    if (sheet.getLastColumn() >= 6 && !sheet.getRange(foundRow, 6).getValue()) {
      sheet.getRange(foundRow, 6).setNumberFormat('yyyy-mm-dd').setValue(todayIso);
    }
  } else {
    if (sheet.getLastColumn() >= 6) {
      sheet.appendRow(['Client - Account', cleanName, 'Active', '', 'Added via Control Panel', todayIso]);
    } else {
      sheet.appendRow(['Client - Account', cleanName, 'Active']);
    }
  }

  if (typeof sortListsAndSettingsTab_ === 'function') {
    sortListsAndSettingsTab_(ss);
  }
  if (typeof refreshClientDropdownValidations_ === 'function') {
    refreshClientDropdownValidations_(ss);
  }
  if (typeof refreshDeliverabilityFilterDropdowns_ === 'function') {
    refreshDeliverabilityFilterDropdowns_(ss);
  }
  if (typeof setupAgentSettingsTabDropdowns === 'function') {
    setupAgentSettingsTabDropdowns(ss, cleanName);
  }
  if (typeof filterAgentSettingsByClient_ === 'function') {
    filterAgentSettingsByClient_(ss, cleanName);
  }
  filterCampaignsSheetByClient_(ss, cleanName);
  filterDashboardRollupByClient_(ss, cleanName);
  if (typeof syncDeliverabilityTabFilters_ === 'function') {
    syncDeliverabilityTabFilters_(ss, cleanName, 'All Campaigns');
  }
  SpreadsheetApp.flush();

  return {
    success: true,
    clientName: cleanName,
    clients: getRegisteredClientsList_(ss),
    inactiveClients: getInactiveClientsList_(ss),
    message: 'Added client "' + cleanName + '" to Lists & Settings, updated dropdowns, and created Agent Settings rows.'
  };
}

/**
 * Refreshes Agent Settings protection status indicators and filters "Agent Settings",
 * "Campaigns", "Dashboard" Rollup, and "Email Deliverability" (B3/D3).
 */
function filterAgentSettingsForClientWorkspace(clientName) {
  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) {
    return { success: false, message: 'Client / Owner name is required.' };
  }
  const ss = getStudioSpreadsheet_();
  if (!ss) {
    return { success: false, message: 'No active spreadsheet found.' };
  }

  if (typeof setupAgentSettingsTabDropdowns === 'function') {
    setupAgentSettingsTabDropdowns(ss, cleanClient);
  }
  if (typeof filterAgentSettingsByClient_ === 'function') {
    filterAgentSettingsByClient_(ss, cleanClient);
  }
  filterCampaignsSheetByClient_(ss, cleanClient);
  filterDashboardRollupByClient_(ss, cleanClient);
  if (typeof syncDeliverabilityTabFilters_ === 'function') {
    syncDeliverabilityTabFilters_(ss, cleanClient, 'All Campaigns');
  }
  SpreadsheetApp.flush();

  return {
    success: true,
    clientName: cleanClient,
    message: 'Dashboard Rollup, Campaigns, Email Deliverability, and Agent Settings filtered to client "' + cleanClient + '".'
  };
}

/**
 * Safely syncs Growth Target default GEMINI_MODEL / OPENAI_MODEL in "Agent Settings".
 */
function syncLocalAgentModelDefault_(ss, aiProvider, aiModel) {
  if (!ss || !aiModel) return;
  const agentSheet = ss.getSheetByName('Agent Settings');
  if (!agentSheet || agentSheet.getLastRow() <= 1) return;

  const prov = String(aiProvider || 'GEMINI').toUpperCase();
  const targetNormKey = prov.indexOf('OPENAI') >= 0 ? 'OPENAIMODEL' : 'GEMINIMODEL';
  const desiredModel = String(aiModel).trim();
  if (!desiredModel) return;

  const keys = agentSheet.getRange(2, 2, agentSheet.getLastRow() - 1, 1).getValues();
  for (let r = 0; r < keys.length; r++) {
    if (normalizeStudioKey(keys[r][0]) !== targetNormKey) continue;

    const valCell = agentSheet.getRange(r + 2, 3);
    let canWrite = true;
    try {
      const rule = valCell.getDataValidation();
      if (rule && !rule.getAllowInvalid() &&
          rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
        const allowed = rule.getCriteriaValues()[0] || [];
        const matched = allowed.find(function(item) {
          return String(item || '').trim().toLowerCase() === desiredModel.toLowerCase();
        });
        if (!matched) {
          canWrite = false;
        }
      }
    } catch (e) {}

    if (canWrite) {
      valCell.setValue(desiredModel);
    }
    break;
  }
}

/**
 * Safely resolves reviewer email without throwing if userinfo.email scope is restricted.
 */
function getSafeReviewerEmail_() {
  try {
    const active = Session.getActiveUser().getEmail();
    if (active) return active;
  } catch (e) {}
  try {
    const effective = Session.getEffectiveUser().getEmail();
    if (effective) return effective;
  } catch (e) {}
  return 'Admin Reviewer';
}

/**
 * Safely parses numeric fields read from Sheets while ignoring accidental Date cells.
 */
function parseSafeCampaignNumeric_(val) {
  if (val === null || val === undefined || val === '' || val instanceof Date) return 0;
  const n = Number(val);
  return isFinite(n) && n > 0 ? n : 0;
}

/**
 * Master onOpen Trigger: Clean menu with isolated audit, company/prospect triage,
 * verification & deliverability controls.
 */
function onOpen() {
  if (typeof registerMasterSpreadsheetId_ === 'function') {
    try { registerMasterSpreadsheetId_(SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive()); } catch (eId) {}
  }

  let ui;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    return;
  }

  ui.createMenu('🎯 AI Prospecting Studio')
    .addItem('🚀 Open Campaign Control Panel', 'showPersonaMapperControlPanel')
    .addItem('🔄 Filter Tabs to Active Campaign', 'filterSheetsForActiveCampaignMenu')
    .addSeparator()
    .addItem('🔍 1. Discover Target Companies', 'runCompanyDiscoveryForSelectedCampaign')
    .addItem('🏢 Approve Selected Companies', 'approveSelectedCompanies')
    .addItem('🚫 Disqualify Selected Companies', 'disqualifySelectedCompanies')
    .addItem('👤 2. Run Persona Mapper', 'runPersonaMapperForSelectedCampaign')
    .addItem('⚡ Run Auto Pipeline (Active Campaign)', 'runAutoPipelineForSelectedCampaign')
    .addItem('⏹ Stop Auto Pipeline', 'stopAutoPipelineForCampaign')
    .addSeparator()
    .addItem('📋 Go to Prospect Review Queue', 'navigateToReviewQueueSheet')
    .addItem('🔎 Verify Selected Prospect Emails', 'verifySelectedProspectEmails')
    .addItem('✅ Approve Selected Prospect', 'approveSelectedProspect')
    .addItem('✏️ Mark Selected: Needs Editing', 'markSelectedProspectNeedsEditing')
    .addItem('❌ Reject Selected Prospect', 'rejectSelectedProspect')
    .addSeparator()
    .addItem('📝 Create Outreach Drafts (Safe Review)', 'createGmailDraftsForApprovedProspects')
    .addItem('✉️ Send Approved Outreach Emails', 'sendApprovedOutreachEmails')
    .addSeparator()
    .addItem('📊 Open Email Deliverability', 'openEmailDeliverabilitySheet')
    .addItem('🔄 Sync Email Deliverability Events', 'syncEmailDeliverabilityEvents')
    .addItem('⏱️ Enable Hourly Deliverability Sync', 'installDeliverabilitySyncTrigger')
    .addSeparator()
    .addItem('❓ Check Spreadsheet Setup', 'runStudioSpreadsheetAudit')
    .addToUi();
}

/**
 * Native onEdit Trigger.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  try {
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();
    const row = e.range.getRow();
    const col = e.range.getColumn();
    const val = String(e.value || e.range.getValue() || '').trim();

    if (sheetName === 'Dashboard') {
      if (row === 1 && col === 4 && val) {
        syncStatusFromDashboard_(val);
      } else if (row === 4 && col === 3 && val) {
        syncStatusFromDashboard_(val);
      } else if (row === 2 && col === 2 && val) {
        selectAndActivateCampaign(val);
      }
    } else if (sheetName === 'Campaigns' && row > 1 && col === 4) {
      const editedCampId = String(sheet.getRange(row, 1).getValue()).trim();
      const activeCampId = getStudioActiveCampaignId_();
      const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
      if (editedCampId && val) {
        const isActiveEdited = Boolean(activeCampId && editedCampId.toLowerCase() === activeCampId.toLowerCase());
        updateDashboardStatusOnly_(editedCampId, val, isActiveEdited);

        const statusLow = val.toLowerCase();
        if (statusLow === 'paused' || statusLow === 'completed' || statusLow === 'archived' ||
            statusLow === 'inactive' || statusLow === 'draft') {
          const stopped = cancelAutoPipelineIfMatching_(
            ss,
            editedCampId,
            '',
            'Campaign "' + editedCampId + '" Status changed to "' + val + '" — cancelled scheduled Auto continuation trigger.'
          );
          if (stopped && ss && ss.toast) {
            ss.toast('Stopped scheduled Auto Pipeline for ' + editedCampId + ' (' + val + ').', '⏹ Auto Pipeline Stopped', 4);
          }
        }
      }
    } else if (sheetName === 'Campaigns' && row > 1 && col === 2 && val) {
      const editedCampId = String(sheet.getRange(row, 1).getValue()).trim();
      if (editedCampId) {
        const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
        syncCampaignNameAcrossOperationalTabs_(ss, editedCampId, val);

        const pSheet = findPersonaMapperSettingsSheet(ss);
        if (pSheet && pSheet.getLastRow() > 1) {
          const pIds = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 1).getValues();
          for (let pr = 0; pr < pIds.length; pr++) {
            if (String(pIds[pr][0] || '').trim() === editedCampId) {
              pSheet.getRange(pr + 2, 2).setValue(val);
              break;
            }
          }
        }

        if (editedCampId === getStudioActiveCampaignId_()) {
          const dashSheet = ss ? ss.getSheetByName('Dashboard') : null;
          if (dashSheet) {
            dashSheet.getRange('C1').setValue(val);
            dashSheet.getRange('B4').setValue(val);
            const rollupLayout = findDashboardRollupLayout_(dashSheet);
            const lastDashR = dashSheet.getLastRow();
            for (let dr = rollupLayout.dataStartRow; dr <= lastDashR; dr++) {
              if (String(dashSheet.getRange(dr, 1).getValue()).trim() === editedCampId) {
                dashSheet.getRange(dr, 2).setValue(val);
                break;
              }
            }
          }
          const cfgSheet = ss ? ss.getSheetByName('Campaign Configuration') : null;
          if (cfgSheet && cfgSheet.getLastRow() >= 3 && String(cfgSheet.getRange(2, 2).getValue()).trim() === editedCampId) {
            cfgSheet.getRange(3, 2).setValue(val);
          }
        }
      }
    } else if ((sheetName === 'Company Database' || sheetName === 'Company Intelligence') &&
               row > 1 &&
               e.range.getNumRows() === 1 &&
               e.range.getNumColumns() === 1 &&
               val) {
      const lastCol = sheet.getLastColumn();
      if (lastCol > 0) {
        const editedHeader = normalizeStudioKey(sheet.getRange(1, col).getDisplayValue());
        const isDbStatusEdit = (sheetName === 'Company Database' && (editedHeader === 'STATUS' || editedHeader === 'QUALIFICATIONRESULT'));
        const isIntelHumanEdit = (sheetName === 'Company Intelligence' && editedHeader === 'HUMANREVIEWSTATUS');

        if (isDbStatusEdit || isIntelHumanEdit) {
          const mappedState = mapCompanyReviewState_(val);
          if (mappedState) {
            const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
              return normalizeStudioKey(h);
            });
            const rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
            const getCompCell = function(candidates) {
              for (let c = 0; c < candidates.length; c++) {
                const idx = headers.indexOf(candidates[c]);
                if (idx >= 0) return String(rowVals[idx] || '').trim();
              }
              return '';
            };

            const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
            const campaignId = getCompCell(['CAMPAIGNID']);
            const companyId = getCompCell(['COMPANYID']);
            const companyName = getCompCell(['COMPANYNAME']);

            if (typeof applyAutoTriageCellColor_ === 'function') {
              const cLane = mappedState.dbStatus === 'Qualified' ? 'green' : (mappedState.dbStatus === 'Disqualified' ? 'red' : 'yellow');
              applyAutoTriageCellColor_(sheet, row, [col], cLane);
            }
            if (ss && (companyId || companyName)) {
              syncCompanyStatusAcrossTabs_(ss, sheetName, [{
                campaignId: campaignId,
                companyId: companyId,
                companyName: companyName,
                dbStatus: mappedState.dbStatus,
                humanStatus: mappedState.humanStatus
              }]);
            }
          }
        }
      }
    } else if (sheetName === 'Prospect Review Queue' &&
               row > 1 &&
               e.range.getNumRows() === 1 &&
               e.range.getNumColumns() === 1) {
      const lastCol = sheet.getLastColumn();
      if (lastCol > 0) {
        const editedHeader = normalizeStudioKey(sheet.getRange(1, col).getDisplayValue());
        if (editedHeader === 'REVIEWSTATUS' &&
            (val === 'Needs Review' || val === 'Approved' || val === 'Rejected')) {
          if (typeof applyAutoTriageCellColor_ === 'function') {
            const qLane = val === 'Approved' ? 'green' : (val === 'Rejected' ? 'red' : 'yellow');
            applyAutoTriageCellColor_(sheet, row, [col], qLane);
          }
          const rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
          const qHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
            return normalizeStudioKey(h);
          });
          const getQueueVal = function(candidates) {
            for (let c = 0; c < candidates.length; c++) {
              const idx = qHeaders.indexOf(candidates[c]);
              if (idx >= 0) return String(rowVals[idx] || '').trim();
            }
            return '';
          };
          const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
          syncQueueReviewStatusToPersonaLeads_(ss, [{
            campaignId: getQueueVal(['CAMPAIGNID']),
            companyId: getQueueVal(['COMPANYID']),
            companyName: getQueueVal(['COMPANYNAME']),
            personaId: getQueueVal(['PERSONAID']),
            name: getQueueVal(['NAME', 'PERSONANAME']),
            email: getQueueVal(['BUSINESSEMAIL', 'EMAIL']),
            reviewStatus: val
          }]);
        }
      }
    } else if (sheetName === 'Email Deliverability' && row === 3 && col === 2) {
      const newClient = String(val || '').trim();
      const campFilterCell = sheet.getRange(3, 4);
      const currentCamp = String(campFilterCell.getValue() || '').trim();
      if (newClient && newClient !== 'All Clients' && currentCamp && currentCamp !== 'All Campaigns') {
        const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
        const campOwner = resolveCampaignClientName_(currentCamp, '', ss);
        if (campOwner && campOwner.toLowerCase() !== newClient.toLowerCase()) {
          campFilterCell.setValue('All Campaigns');
        }
      }
    } else if (sheetName === 'Lists & Settings' && row > 1 && col >= 1 && col <= 6) {
      const rowVals = sheet.getRange(row, 1, 1, 3).getValues()[0];
      const listType = String(rowVals[0] || '').trim();
      const listVal = String(rowVals[1] || '').trim();
      const lowerType = listType.toLowerCase();

      if (listType && listVal) {
        const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
        if (typeof sortListsAndSettingsTab_ === 'function') {
          sortListsAndSettingsTab_(ss);
        }
        if (lowerType === 'client - account' || lowerType === 'client / owner' || lowerType === 'client') {
          if (typeof refreshClientDropdownValidations_ === 'function') {
            refreshClientDropdownValidations_(ss);
          }
          if (typeof refreshDeliverabilityFilterDropdowns_ === 'function') {
            refreshDeliverabilityFilterDropdowns_(ss);
          }
          let stoppedAuto = false;
          if (isCampaignClientInactive_(ss, listVal)) {
            stoppedAuto = cancelAutoPipelineIfMatching_(
              ss,
              '',
              listVal,
              'Client "' + listVal + '" marked Inactive in Lists & Settings — cancelled scheduled Auto continuation trigger.'
            );
          }
          if (ss && ss.toast) {
            ss.toast(
              stoppedAuto
                ? ('Client "' + listVal + '" deactivated & scheduled Auto Pipeline stopped.')
                : 'Lists & Settings organized & Client dropdowns updated.',
              stoppedAuto ? '⏹ Client Deactivated' : '✅ Registry Updated',
              4
            );
          }
        }
      }
    }
  } catch (err) {
    Logger.log('[onEdit Error] ' + err.message);
  }
}

/**
 * Propagates Campaign Name changes into operational tabs for the matching Campaign ID.
 */
function syncCampaignNameAcrossOperationalTabs_(ss, campaignId, campaignName) {
  const spreadsheet = ss || getStudioSpreadsheet_();
  const targetCid = String(campaignId || '').trim();
  const targetName = String(campaignName || '').trim();
  if (!spreadsheet || !targetCid || !targetName) return 0;

  const targetSheets = [
    'Company Intelligence',
    'Persona Leads',
    'Prospect Review Queue'
  ];

  let totalUpdated = 0;

  targetSheets.forEach(function(sheetName) {
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1 || sheet.getLastColumn() < 2) return;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
      return normalizeStudioKey(h);
    });

    const idCol = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const nameCol = headers.indexOf('CAMPAIGNNAME') >= 0 ? headers.indexOf('CAMPAIGNNAME') : 1;

    const numRows = lastRow - 1;
    const idVals = sheet.getRange(2, idCol + 1, numRows, 1).getValues();
    const nameVals = sheet.getRange(2, nameCol + 1, numRows, 1).getValues();

    for (let r = 0; r < numRows; r++) {
      if (String(idVals[r][0] || '').trim() === targetCid &&
          String(nameVals[r][0] || '').trim() !== targetName) {
        sheet.getRange(r + 2, nameCol + 1).setValue(targetName);
        totalUpdated++;
      }
    }
  });

  return totalUpdated;
}

/**
 * Synchronizes Status changes from Dashboard (D1/C4) into Campaigns Column 4.
 */
function syncStatusFromDashboard_(newStatus) {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const activeCampId = getStudioActiveCampaignId_();
  if (!activeCampId) return;

  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    for (let r = 1; r < cData.length; r++) {
      if (String(cData[r][0]).trim() === activeCampId) {
        campSheet.getRange(r + 1, 4).setValue(newStatus);
        break;
      }
    }
  }

  updateDashboardStatusOnly_(activeCampId, newStatus, true);

  const statusLow = String(newStatus || '').trim().toLowerCase();
  if (statusLow === 'paused' || statusLow === 'completed' || statusLow === 'archived' ||
      statusLow === 'inactive' || statusLow === 'draft') {
    cancelAutoPipelineIfMatching_(
      ss,
      activeCampId,
      '',
      'Campaign "' + activeCampId + '" Status changed to "' + newStatus + '" on Dashboard — cancelled scheduled Auto continuation trigger.'
    );
  }
}

/**
 * Updates status indicators on Dashboard without touching other fields.
 * Set updateHeaderCells = false when updating a non-active campaign row in Rollup only.
 */
function updateDashboardStatusOnly_(cid, newStatus, updateHeaderCells) {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const dashSheet = ss.getSheetByName('Dashboard');
  if (!dashSheet) return;

  if (updateHeaderCells !== false) {
    dashSheet.getRange('D1').setValue(newStatus);
    dashSheet.getRange('C4').setValue(newStatus);
  }

  const targetCidLow = String(cid || '').trim().toLowerCase();
  const rollupLayout = findDashboardRollupLayout_(dashSheet);
  const lastRow = dashSheet.getLastRow();
  if (lastRow >= rollupLayout.dataStartRow) {
    const nowIso = formatStudioIsoTimestamp_();
    for (let r = rollupLayout.dataStartRow; r <= lastRow; r++) {
      const rowCampId = String(dashSheet.getRange(r, 1).getValue()).trim();
      if (rowCampId.toLowerCase() === targetCidLow) {
        dashSheet.getRange(r, 4).setValue(newStatus);
        dashSheet.getRange(r, 7).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(nowIso);
        break;
      }
    }
  }
  SpreadsheetApp.flush();
}

/**
 * Collision-proof Active Campaign ID getter.
 */
function getStudioActiveCampaignId_() {
  const ss = getStudioSpreadsheet_();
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
  return '';
}

/**
 * Restyles headers across operational tabs (kept as internal utility).
 */
function fixAllTabHeaderContrast() {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const sheets = ss.getSheets();

  sheets.forEach(function(sh) {
    const sName = sh.getName();
    if (sName === 'Dashboard' || sName === 'Email Deliverability') return;
    if (sh.getLastColumn() > 0) {
      const headerRange = sh.getRange(1, 1, 1, sh.getLastColumn());
      headerRange
        .setFontWeight('bold')
        .setFontColor('#174ea6')
        .setBackground('#e8f0fe')
        .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
      sh.setFrozenRows(1);
    }
  });

  SpreadsheetApp.flush();
}

/**
 * Adaptive sheet finder prioritizing "Persona Mapper Settings" (plural)
 */
function findPersonaMapperSettingsSheet(ss) {
  if (!ss) ss = getStudioSpreadsheet_();
  if (!ss) return null;

  const candidateNames = [
    'Persona Mapper Settings',
    'Persona Mapper Setting',
    'Persona  Mapper Settings',
    'Persona  Mapper Setting',
    'PersonaMapperSettings',
    'Persona_Mapper_Settings'
  ];

  for (let i = 0; i < candidateNames.length; i++) {
    const s = ss.getSheetByName(candidateNames[i]);
    if (s) return s;
  }

  const allSheets = ss.getSheets();
  for (let i = 0; i < allSheets.length; i++) {
    const norm = allSheets[i].getName().toLowerCase().replace(/[^a-z0-9]/g, '');
    if (norm.includes('personamapper') || (norm.includes('persona') && norm.includes('setting'))) {
      return allSheets[i];
    }
  }

  return ss.insertSheet('Persona Mapper Settings');
}

/**
 * Opens the Campaign Control Panel sidebar and pre-loads campaigns, clients, and configuration.
 */
function showPersonaMapperControlPanel() {
  const template = HtmlService.createTemplateFromFile('ControlPanel');
  const sidebarData = getSidebarInitialData();
  template.initialCampaigns = sidebarData.campaigns;
  template.initialConfigsMap = sidebarData.configsMap;
  template.activeCampaignId = sidebarData.activeCampaignId || '';
  template.initialClients = sidebarData.clients || ['Growth Target'];
  template.initialInactiveClients = sidebarData.inactiveClients || [];
  template.initialAutoStatus = sidebarData.autoPipelineStatus || { autoScheduled: false, campaignId: '', tickCount: 0 };

  const html = template.evaluate().setTitle('🎯 Campaign Control Panel').setWidth(380);
  try {
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (e) {
    Logger.log('showPersonaMapperControlPanel called outside UI context: ' + e.message);
  }
}

/**
 * Returns available campaigns, registered active/inactive clients, and configuration maps.
 */
function getSidebarInitialData() {
  const ss = getStudioSpreadsheet_();
  const campaignsList = [];
  const campaignsMap = {};
  const configsMap = {};
  let activeCampaignId = '';

  const cSheet = ss ? ss.getSheetByName('Campaign Configuration') : null;
  const activeConfigDict = {};
  if (cSheet && cSheet.getLastRow() > 1) {
    const cData = cSheet.getDataRange().getValues();
    for (let j = 1; j < cData.length; j++) {
      const k = normalizeStudioKey(cData[j][0]);
      if (k) activeConfigDict[k] = cData[j][1];
    }
    activeCampaignId = String(activeConfigDict['CAMPAIGNID'] || activeConfigDict['ACTIVECAMPAIGNID'] || activeConfigDict['CAMPAIGN'] || '').trim();
  }

  if (!activeCampaignId) {
    activeCampaignId = getStudioActiveCampaignId_();
  }

  const campSheet = ss ? ss.getSheetByName('Campaigns') : null;
  if (campSheet && campSheet.getLastRow() > 1) {
    const campData = campSheet.getDataRange().getValues();
    const headers = campData[0].map(function(h) { return normalizeStudioKey(h); });

    const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const nameIdx = headers.indexOf('CAMPAIGNNAME') >= 0 ? headers.indexOf('CAMPAIGNNAME') : 1;
    const deptIdx = headers.indexOf('DEPARTMENT');
    const statusIdx = headers.indexOf('STATUS') >= 0 ? headers.indexOf('STATUS') : 3;
    const countryIdx = headers.indexOf('TARGETCOUNTRIES') >= 0 ? headers.indexOf('TARGETCOUNTRIES') : headers.indexOf('COUNTRIES');
    const indIdx = headers.indexOf('TARGETINDUSTRIES') >= 0 ? headers.indexOf('TARGETINDUSTRIES') : headers.indexOf('INDUSTRIES');
    const sizeIdx = headers.indexOf('COMPANYSIZE') >= 0 ? headers.indexOf('COMPANYSIZE') : headers.indexOf('COMPANYSIZERANGE');
    const limitIdx = headers.indexOf('DISCOVERYLIMIT') >= 0 ? headers.indexOf('DISCOVERYLIMIT') : headers.indexOf('MAXCOMPANIES');
    const depthIdx = headers.indexOf('RESEARCHDEPTH');
    const evIdx = headers.indexOf('EVIDENCEPERIODMONTHS');
    const minCompIdx = headers.indexOf('MINCOMPANYSCORE');
    const minPersIdx = headers.indexOf('MINPERSONASCORE');
    const minEmailIdx = headers.indexOf('MINEMAILPRIORITYSCORE');
    const titlesIdx = headers.indexOf('TARGETTITLES') >= 0 ? headers.indexOf('TARGETTITLES') : headers.indexOf('TITLES');
    const focusIdx = headers.indexOf('CAMPAIGNFOCUS');
    const keywordsIdx = headers.indexOf('SEARCHKEYWORDS');
    const needsIdx = headers.indexOf('CUSTOMBUSINESSNEEDS');
    const aiProvIdx = headers.indexOf('AIPROVIDER');
    const aiModIdx = headers.indexOf('AIMODEL');
    const verifProvIdx = headers.indexOf('EMAILVERIFIERPROVIDER') >= 0 ? headers.indexOf('EMAILVERIFIERPROVIDER') : headers.indexOf('EMAILVERIFIER');
    const verifEndIdx = headers.indexOf('EMAILVERIFIERENDPOINT');
    const senderProvIdx = headers.indexOf('EMAILSENDERPROVIDER');
    const senderEndIdx = headers.indexOf('EMAILSENDERENDPOINT');
    const senderNameIdx = headers.indexOf('SENDERNAME');
    const senderTitleIdx = headers.indexOf('SENDERTITLE');
    const senderCoIdx = headers.indexOf('SENDERCOMPANY');
    const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON');

    for (let i = 1; i < campData.length; i++) {
      const cid = String(campData[i][idIdx] || '').trim();
      if (!cid) continue;

      const name = String(campData[i][nameIdx] || cid).trim();
      campaignsMap[cid] = name;

      let campaignObj = { id: cid, name: name, status: 'Active' };

      if (jsonIdx >= 0 && campData[i][jsonIdx] && String(campData[i][jsonIdx]).trim() !== '') {
        try {
          const parsed = JSON.parse(String(campData[i][jsonIdx]).trim());
          if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
            campaignObj = Object.assign(campaignObj, parsed);
            if (parsed.senderEmail) campaignObj.senderEmail = String(parsed.senderEmail).trim();
            if (parsed.replyToEmail) campaignObj.replyToEmail = String(parsed.replyToEmail).trim();
            if (parsed.searchProvider) campaignObj.searchProvider = String(parsed.searchProvider).trim();
            if (parsed.searchEndpoint) campaignObj.searchEndpoint = String(parsed.searchEndpoint).trim();
            if (parsed.b2bDbProvider) campaignObj.b2bDbProvider = String(parsed.b2bDbProvider).trim();
            if (parsed.b2bDbEndpoint) campaignObj.b2bDbEndpoint = String(parsed.b2bDbEndpoint).trim();
            if (parsed.personasPerCompany) campaignObj.personasPerCompany = parseSafeCampaignNumeric_(parsed.personasPerCompany) || 2;
            RETIRED_CAMPAIGN_CONFIG_KEYS_.forEach(function(oldKey) {
              delete campaignObj[oldKey];
            });
          } else {
            campaignObj._jsonCorrupt = true;
            campaignObj._jsonError = 'Campaign Config JSON is not a valid JSON object.';
            Logger.log('Malformed Campaign Config JSON structure for ' + cid);
          }
        } catch (e) {
          campaignObj._jsonCorrupt = true;
          campaignObj._jsonError = String(e && e.message ? e.message : e);
          Logger.log('Malformed Campaign Config JSON for ' + cid + ': ' + campaignObj._jsonError);
        }
      }

      if (deptIdx >= 0 && campData[i][deptIdx]) campaignObj.department = String(campData[i][deptIdx]).trim();
      if (statusIdx >= 0 && campData[i][statusIdx]) campaignObj.status = String(campData[i][statusIdx]).trim();
      if (countryIdx >= 0 && campData[i][countryIdx]) campaignObj.country = String(campData[i][countryIdx]).trim();
      if (indIdx >= 0 && campData[i][indIdx]) campaignObj.industry = String(campData[i][indIdx]).trim();
      if (sizeIdx >= 0 && campData[i][sizeIdx]) campaignObj.size = String(campData[i][sizeIdx]).trim();

      const parsedLimit = limitIdx >= 0 ? parseSafeCampaignNumeric_(campData[i][limitIdx]) : 0;
      if (parsedLimit > 0) campaignObj.limit = parsedLimit;

      if (depthIdx >= 0 && campData[i][depthIdx]) campaignObj.researchDepth = String(campData[i][depthIdx]).trim();

      const parsedEv = evIdx >= 0 ? parseSafeCampaignNumeric_(campData[i][evIdx]) : 0;
      if (parsedEv > 0) campaignObj.evidencePeriodMonths = parsedEv;

      const parsedMinComp = minCompIdx >= 0 ? parseSafeCampaignNumeric_(campData[i][minCompIdx]) : 0;
      if (parsedMinComp > 0) campaignObj.minCompanyScore = parsedMinComp;

      const parsedMinPers = minPersIdx >= 0 ? parseSafeCampaignNumeric_(campData[i][minPersIdx]) : 0;
      if (parsedMinPers > 0) campaignObj.minPersonaScore = parsedMinPers;

      const parsedMinEmail = minEmailIdx >= 0 ? parseSafeCampaignNumeric_(campData[i][minEmailIdx]) : 0;
      if (parsedMinEmail > 0) campaignObj.minEmailPriorityScore = parsedMinEmail;

      if (titlesIdx >= 0 && campData[i][titlesIdx]) campaignObj.titles = String(campData[i][titlesIdx]).trim();
      if (focusIdx >= 0 && campData[i][focusIdx]) campaignObj.campaignFocus = String(campData[i][focusIdx]).trim();
      if (keywordsIdx >= 0 && campData[i][keywordsIdx]) campaignObj.searchKeywords = String(campData[i][keywordsIdx]).trim();
      if (needsIdx >= 0 && campData[i][needsIdx]) campaignObj.customBusinessNeeds = String(campData[i][needsIdx]).trim();
      if (aiProvIdx >= 0 && campData[i][aiProvIdx]) campaignObj.aiProvider = String(campData[i][aiProvIdx]).trim();
      if (aiModIdx >= 0 && campData[i][aiModIdx]) campaignObj.aiModel = String(campData[i][aiModIdx]).trim();
      if (verifProvIdx >= 0 && campData[i][verifProvIdx]) campaignObj.emailVerifier = String(campData[i][verifProvIdx]).trim();
      if (verifEndIdx >= 0 && campData[i][verifEndIdx] !== '') campaignObj.emailEndpoint = String(campData[i][verifEndIdx]).trim();
      if (senderProvIdx >= 0 && campData[i][senderProvIdx]) campaignObj.emailSenderProvider = String(campData[i][senderProvIdx]).trim();
      if (senderEndIdx >= 0 && campData[i][senderEndIdx] !== '') campaignObj.emailSenderEndpoint = String(campData[i][senderEndIdx]).trim();
      if (senderNameIdx >= 0 && campData[i][senderNameIdx]) campaignObj.senderName = String(campData[i][senderNameIdx]).trim();
      if (senderTitleIdx >= 0 && campData[i][senderTitleIdx]) campaignObj.senderTitle = String(campData[i][senderTitleIdx]).trim();
      if (senderCoIdx >= 0 && campData[i][senderCoIdx]) campaignObj.senderCompany = String(campData[i][senderCoIdx]).trim();

      if (!campaignObj.searchProvider) campaignObj.searchProvider = 'None (AI Grounding Only)';
      if (!campaignObj.b2bDbProvider) campaignObj.b2bDbProvider = 'None';

      configsMap[cid] = campaignObj;
    }
  }

  const pSheet = findPersonaMapperSettingsSheet(ss);
  if (pSheet && pSheet.getLastRow() > 1) {
    const pData = pSheet.getDataRange().getValues();
    const pHeaders = pData[0].map(function(h) { return normalizeStudioKey(h); });
    const pCol = function(normName, fallbackIdx) {
      const idx = pHeaders.indexOf(normName);
      return idx >= 0 ? idx : fallbackIdx;
    };

    const pIdCol = pCol('CAMPAIGNID', 0);
    const pNameCol = pCol('CAMPAIGNNAME', 1);
    const pAiProvCol = pCol('AIPROVIDER', 3);
    const pAiModCol = pCol('AIMODEL', 4);
    const pTitlesCol = pCol('PERSONATITLES', 5);
    const pKeywordsCol = pCol('SEARCHKEYWORDS', 6);
    const pFocusCol = pCol('CAMPAIGNFOCUS', 7);
    const pEvCol = pCol('EVIDENCEPERIODMONTHS', 8);
    const pDepthCol = pCol('RESEARCHDEPTH', 9);
    const pBnWeightCol = pCol('WEIGHTBUSINESSNEEDFIT', -1);
    const pIcpWeightCol = pCol('WEIGHTICPFIT', -1);
    const pMinCompCol = pCol('MINIMUMCOMPANYOPPORTUNITYSCORE', -1);
    const pMinPersCol = pCol('MINIMUMPERSONACONFIDENCE', -1);
    const pMinEmailCol = pCol('MINIMUMEMAILPRIORITYSCORE', -1);
    const pEmailCoWCol = pCol('EMAILPRIORITYWEIGHTCOMPANYSCORE', -1);
    const pEmailPersWCol = pCol('EMAILPRIORITYWEIGHTPERSONAFIT', -1);
    const pEmailSigWCol = pCol('EMAILPRIORITYWEIGHTBUYINGSIGNAL', -1);
    const pNotesCol = pCol('NOTES', -1);
    const pMaxCoCol = pCol('MAXCOMPANIESPERRUN', -1);
    const pVerifProvCol = pCol('EMAILVERIFICATIONPROVIDER', -1);
    const pVerifEndCol = pCol('EMAILVERIFICATIONENDPOINT', -1);
    const pSendProvCol = pCol('EMAILSENDERPROVIDER', -1);
    const pSendEndCol = pCol('EMAILSENDERENDPOINT', -1);
    const pSearchCol = pCol('SEARCHPROVIDER', -1);
    const pB2bCol = pCol('B2BDBPROVIDER', -1);
    const pSenderEmailCol = pCol('SENDEREMAIL', -1);
    const pPerCoCol = pCol('PERSONASPERCOMPANY', -1);

    for (let i = 1; i < pData.length; i++) {
      const cid = String(pData[i][pIdCol] || '').trim();
      if (!cid) continue;

      const name = String((pNameCol >= 0 ? pData[i][pNameCol] : '') || cid).trim();
      campaignsMap[cid] = name;

      configsMap[cid] = configsMap[cid] || { id: cid, name: name };
      const c = configsMap[cid];

      c.id = cid;
      if (!c.name || c.name === cid) c.name = name;
      c.aiProvider = String(c.aiProvider || (pAiProvCol >= 0 ? pData[i][pAiProvCol] : '') || 'GEMINI');
      c.aiModel = String(c.aiModel || (pAiModCol >= 0 ? pData[i][pAiModCol] : '') || 'gemini-3.8-flash');
      if (pTitlesCol >= 0 && pData[i][pTitlesCol] && !c.titles) c.titles = String(pData[i][pTitlesCol]);
      if (pKeywordsCol >= 0 && pData[i][pKeywordsCol] && !c.searchKeywords) c.searchKeywords = String(pData[i][pKeywordsCol]);
      if (pFocusCol >= 0 && pData[i][pFocusCol] && !c.campaignFocus) c.campaignFocus = String(pData[i][pFocusCol]);
      c.evidencePeriodMonths = Number(c.evidencePeriodMonths || (pEvCol >= 0 ? parseSafeCampaignNumeric_(pData[i][pEvCol]) : 0)) || 12;
      c.researchDepth = String(c.researchDepth || (pDepthCol >= 0 ? pData[i][pDepthCol] : '') || 'Deep Persona');
      if (c.weightBusinessNeedFit === undefined && pBnWeightCol >= 0 && pData[i][pBnWeightCol] !== '') {
        c.weightBusinessNeedFit = pData[i][pBnWeightCol];
      }
      if (c.weightIcpFit === undefined && pIcpWeightCol >= 0 && pData[i][pIcpWeightCol] !== '') {
        c.weightIcpFit = pData[i][pIcpWeightCol];
      }
      c.minCompanyScore = Number(c.minCompanyScore || (pMinCompCol >= 0 ? parseSafeCampaignNumeric_(pData[i][pMinCompCol]) : 0)) || 80;
      c.minPersonaScore = Number(c.minPersonaScore || (pMinPersCol >= 0 ? parseSafeCampaignNumeric_(pData[i][pMinPersCol]) : 0)) || 85;
      c.minEmailPriorityScore = Number(c.minEmailPriorityScore || (pMinEmailCol >= 0 ? parseSafeCampaignNumeric_(pData[i][pMinEmailCol]) : 0)) || 80;
      c.humanApprovalRequired = true;
      c.autoSendEnabled = false;
      if (!c.weightEmailCompanyScore && pEmailCoWCol >= 0 && pData[i][pEmailCoWCol]) c.weightEmailCompanyScore = String(pData[i][pEmailCoWCol]);
      if (!c.weightEmailPersonaFit && pEmailPersWCol >= 0 && pData[i][pEmailPersWCol]) c.weightEmailPersonaFit = String(pData[i][pEmailPersWCol]);
      if (!c.weightEmailBuyingSignal && pEmailSigWCol >= 0 && pData[i][pEmailSigWCol]) c.weightEmailBuyingSignal = String(pData[i][pEmailSigWCol]);
      if (pNotesCol >= 0 && pData[i][pNotesCol] && !c.customBusinessNeeds) c.customBusinessNeeds = String(pData[i][pNotesCol]);
      c.limit = Number(c.limit || (pMaxCoCol >= 0 ? parseSafeCampaignNumeric_(pData[i][pMaxCoCol]) : 0)) || 5;
      c.emailVerifier = String(c.emailVerifier || (pVerifProvCol >= 0 ? pData[i][pVerifProvCol] : '') || 'ZeroBounce');
      if (pVerifEndCol >= 0 && pData[i][pVerifEndCol] && !c.emailEndpoint) c.emailEndpoint = String(pData[i][pVerifEndCol]);
      c.emailSenderProvider = String(c.emailSenderProvider || (pSendProvCol >= 0 ? pData[i][pSendProvCol] : '') || 'Workspace Gmail (Drafts Only)');
      if (pSendEndCol >= 0 && pData[i][pSendEndCol] && !c.emailSenderEndpoint) c.emailSenderEndpoint = String(pData[i][pSendEndCol]);
      if (pSearchCol >= 0 && pData[i][pSearchCol] && (!c.searchProvider || c.searchProvider === 'None (AI Grounding Only)')) {
        c.searchProvider = String(pData[i][pSearchCol]).trim();
      }
      if (pB2bCol >= 0 && pData[i][pB2bCol] && (!c.b2bDbProvider || c.b2bDbProvider === 'None')) {
        c.b2bDbProvider = String(pData[i][pB2bCol]).trim();
      }
      if (pSenderEmailCol >= 0 && pData[i][pSenderEmailCol] && !c.senderEmail) {
        c.senderEmail = String(pData[i][pSenderEmailCol]).trim();
      }
      if (pPerCoCol >= 0 && parseSafeCampaignNumeric_(pData[i][pPerCoCol]) > 0 && !c.personasPerCompany) {
        c.personasPerCompany = parseSafeCampaignNumeric_(pData[i][pPerCoCol]);
      }
      if (!c.searchProvider) c.searchProvider = 'None (AI Grounding Only)';
      if (!c.b2bDbProvider) c.b2bDbProvider = 'None';
      if (!c.personasPerCompany) c.personasPerCompany = 2;
    }
  }

  if (activeCampaignId && configsMap[activeCampaignId]) {
    const c = configsMap[activeCampaignId];
    if (activeConfigDict['CAMPAIGNNAME']) c.name = String(activeConfigDict['CAMPAIGNNAME']);
    if (activeConfigDict['DEPARTMENT'] && !c.department) c.department = String(activeConfigDict['DEPARTMENT']);
    if (activeConfigDict['MAXCOMPANIES']) c.limit = Number(activeConfigDict['MAXCOMPANIES']) || 5;
    if (activeConfigDict['EMAILVERIFICATIONPROVIDER']) c.emailVerifier = String(activeConfigDict['EMAILVERIFICATIONPROVIDER']);
    if (activeConfigDict['EMAILSENDERPROVIDER']) c.emailSenderProvider = String(activeConfigDict['EMAILSENDERPROVIDER']);
    if (!c.senderEmail && (activeConfigDict['SENDEREMAIL'] || activeConfigDict['SENDERMAILBOX'])) {
      c.senderEmail = String(activeConfigDict['SENDEREMAIL'] || activeConfigDict['SENDERMAILBOX']).trim();
    }
    if (!c.replyToEmail && (activeConfigDict['REPLYTOEMAIL'] || activeConfigDict['REPLYTO'])) {
      c.replyToEmail = String(activeConfigDict['REPLYTOEMAIL'] || activeConfigDict['REPLYTO']).trim();
    }
    if (c.weightBusinessNeedFit === undefined && activeConfigDict['BUSINESSNEEDFITWEIGHT'] !== undefined && activeConfigDict['BUSINESSNEEDFITWEIGHT'] !== '') {
      c.weightBusinessNeedFit = activeConfigDict['BUSINESSNEEDFITWEIGHT'];
    }
    if (c.weightIcpFit === undefined && activeConfigDict['ICPFITWEIGHT'] !== undefined && activeConfigDict['ICPFITWEIGHT'] !== '') {
      c.weightIcpFit = activeConfigDict['ICPFITWEIGHT'];
    }
  }

  for (let cid in configsMap) {
    if (!configsMap[cid].department) {
      configsMap[cid].department = resolveCampaignClientName_(cid, '', ss);
    }
    configsMap[cid].status = String(configsMap[cid].status || 'Active').trim();
    configsMap[cid].humanApprovalRequired = true;
    configsMap[cid].autoSendEnabled = false;
    const normFitWeights = resolveValidatedCompanyFitWeights_(
      configsMap[cid].weightBusinessNeedFit,
      configsMap[cid].weightIcpFit,
      true
    );
    configsMap[cid].weightBusinessNeedFit = normFitWeights.bn;
    configsMap[cid].weightIcpFit = normFitWeights.icp;
    configsMap[cid].emailCta = String(configsMap[cid].emailCta || '').trim();
    configsMap[cid].workflowMode = String(configsMap[cid].workflowMode || '').trim().toLowerCase() === 'auto' ? 'Auto' : 'Manual';
    configsMap[cid].aiCriticEnabled = (
      configsMap[cid].aiCriticEnabled === true ||
      String(configsMap[cid].aiCriticEnabled || '').trim().toLowerCase() === 'true'
    );
  }

  for (let cid in campaignsMap) {
    const dept = (configsMap[cid] && configsMap[cid].department)
      ? configsMap[cid].department
      : resolveCampaignClientName_(cid, '', ss);
    const campStatus = (configsMap[cid] && configsMap[cid].status)
      ? String(configsMap[cid].status).trim()
      : 'Active';
    campaignsList.push({ id: cid, name: campaignsMap[cid], department: dept, status: campStatus });
  }

  const autoPipelineStatus = (typeof getAutoPipelineStatusSnapshot === 'function')
    ? getAutoPipelineStatusSnapshot()
    : { autoScheduled: false, campaignId: '', tickCount: 0 };

  return {
    campaigns: campaignsList,
    configsMap: configsMap,
    activeCampaignId: activeCampaignId || (campaignsList.length > 0 ? campaignsList[0].id : ''),
    clients: getRegisteredClientsList_(ss),
    inactiveClients: getInactiveClientsList_(ss),
    autoPipelineStatus: autoPipelineStatus
  };
}

function getAvailableCampaignsList() {
  return getSidebarInitialData().campaigns;
}

/**
 * Activates a selected campaign.
 */
function selectAndActivateCampaign(cid) {
  if (!cid) return { success: false, message: 'No Campaign ID provided.' };

  const ss = getStudioSpreadsheet_();
  if (!ss) return { success: false, message: 'Spreadsheet not accessible.' };

  const sidebarData = getSidebarInitialData();
  const config = (sidebarData.configsMap && sidebarData.configsMap[cid])
    ? Object.assign({}, sidebarData.configsMap[cid])
    : { id: cid, name: cid };

  if (!config.department) {
    config.department = resolveCampaignClientName_(cid, '', ss);
  }
  if (!config.department) {
    throw new Error('Cannot activate campaign "' + cid + '": Client / Owner ("Department") is missing in Campaigns.');
  }

  studioDirectSaveCampaignPipeline(config, true);

  const corruptWarning = config._jsonCorrupt
    ? (' ⚠️ Warning: Campaign Config JSON in Campaigns Col AA is malformed (' + (config._jsonError || 'parse error') + ') — click "💾 Save Campaign Settings" to repair it before running.')
    : '';

  return {
    success: true,
    campaignId: cid,
    config: config,
    hasWarnings: Boolean(config._jsonCorrupt),
    message: 'Active campaign set to ' + cid + ' and synced to Dashboard, Campaigns, Persona Mapper Settings, Email Deliverability & Agent Settings!' + corruptWarning
  };
}

/**
 * Direct Campaign Pipeline Saver (LOCKED 38 PARAMETERS SCHEMA & LOCKED 28 CAMPAIGNS COLS):
 * Stores extended settings safely in Campaigns Col AA JSON and mirrors Search Provider,
 * B2B DB Provider, Sender Email, and Personas Per Company into trailing Persona Mapper Settings cols AN:AQ.
 */
function studioDirectSaveCampaignPipeline(payload, isActivationOnly) {
  if (!payload || !payload.id) {
    throw new Error('Campaign ID is required to save configuration.');
  }

  const ss = getStudioSpreadsheet_();
  if (!ss) throw new Error('No active spreadsheet found.');

  let campId = String(payload.id).trim();
  const campIdLower = campId.toLowerCase();
  const campName = payload.name || campId;
  let clientOwner = String(payload.department || '').trim();

  // Fail-closed ownership guard
  const existingOwnerRec = lookupCampaignOwnershipRecord_(campId, ss);
  if (existingOwnerRec.foundCampaign && existingOwnerRec.clientName) {
    if (clientOwner && !clientNamesMatch_(existingOwnerRec.clientName, clientOwner)) {
      throw new Error(
        'Cannot change Client / Owner of existing campaign "' + campId + '" from "' +
        existingOwnerRec.clientName + '" to "' + clientOwner +
        '". Use a new Campaign ID for "' + clientOwner +
        '" (or update Department directly in Campaigns if reassigning intentionally).'
      );
    }
    clientOwner = existingOwnerRec.clientName;
  } else if (!clientOwner) {
    clientOwner = resolveCampaignClientName_(campId, '', ss);
  }

  if (!clientOwner) {
    throw new Error('Client / Owner (Department) is required to save or activate campaign "' + campId + '".');
  }

  let status = payload.status || '';
  const campSheetExisting = ss.getSheetByName('Campaigns');
  if (campSheetExisting && campSheetExisting.getLastRow() > 1) {
    const cRows = campSheetExisting.getDataRange().getValues();
    for (let r = 1; r < cRows.length; r++) {
      const existingRowId = String(cRows[r][0] || '').trim();
      if (existingRowId && existingRowId.toLowerCase() === campIdLower) {
        campId = existingRowId;
        if (!status && cRows[r][3]) {
          status = String(cRows[r][3]).trim();
        }
        break;
      }
    }
  }
  if (!status) status = 'Active';

  const existingJson = readCampaignExtendedJson_(ss, campId);
  const searchProvider = String(
    payload.searchProvider !== undefined
      ? payload.searchProvider
      : (existingJson.searchProvider || 'None (AI Grounding Only)')
  ).trim() || 'None (AI Grounding Only)';
  const searchEndpoint = String(
    payload.searchEndpoint !== undefined
      ? payload.searchEndpoint
      : (existingJson.searchEndpoint || '')
  ).trim();
  const b2bDbProvider = String(
    payload.b2bDbProvider !== undefined
      ? payload.b2bDbProvider
      : (existingJson.b2bDbProvider || 'None')
  ).trim() || 'None';
  const b2bDbEndpoint = String(
    payload.b2bDbEndpoint !== undefined
      ? payload.b2bDbEndpoint
      : (existingJson.b2bDbEndpoint || '')
  ).trim();
  const senderEmailVal = String(
    payload.senderEmail !== undefined
      ? payload.senderEmail
      : (existingJson.senderEmail || '')
  ).trim();
  const replyToEmailVal = String(
    payload.replyToEmail !== undefined
      ? payload.replyToEmail
      : (existingJson.replyToEmail || senderEmailVal || '')
  ).trim();

  const rawBnWeight = payload.weightBusinessNeedFit !== undefined
    ? payload.weightBusinessNeedFit
    : existingJson.weightBusinessNeedFit;
  const rawIcpWeight = payload.weightIcpFit !== undefined
    ? payload.weightIcpFit
    : existingJson.weightIcpFit;
  const fitWeights = resolveValidatedCompanyFitWeights_(
    rawBnWeight,
    rawIcpWeight,
    Boolean(isActivationOnly)
  );

  // Locate & align Persona Mapper Settings early so manual Personas Per Company edits are preserved
  let pSheet = findPersonaMapperSettingsSheet(ss);
  if (!pSheet) pSheet = ss.insertSheet('Persona Mapper Settings');

  if (typeof setupPersonaMapperSettingsTabDropdowns_ === 'function') {
    const pPreHdrs = pSheet.getLastRow() > 0 && pSheet.getLastColumn() > 0
      ? pSheet.getRange(1, 1, 1, pSheet.getLastColumn()).getDisplayValues()[0].map(function(h) { return normalizeStudioKey(h); })
      : [];
    if (pPreHdrs.length === 0 || pPreHdrs.indexOf('WEIGHTBUSINESSNEEDFIT') < 0 || pPreHdrs.indexOf('INCLUDEESGOBLIGATIONS') >= 0) {
      setupPersonaMapperSettingsTabDropdowns_(ss);
    }
  }

  if (pSheet.getLastRow() <= 0) {
    pSheet.getRange(1, 1, 1, PERSONA_MAPPER_30_HEADERS.length).setValues([PERSONA_MAPPER_30_HEADERS]);
    pSheet.getRange(1, 1, 1, PERSONA_MAPPER_30_HEADERS.length)
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe');
    pSheet.setFrozenRows(1);
  } else if (typeof ensureTrailingHeaders_ === 'function') {
    ensureTrailingHeaders_(pSheet, PERSONA_MAPPER_30_HEADERS);
  } else {
    const curHdrs = pSheet.getRange(1, 1, 1, pSheet.getLastColumn()).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
    const missHdrs = PERSONA_MAPPER_30_HEADERS.filter(function(h) { return curHdrs.indexOf(h) < 0; });
    if (missHdrs.length > 0) {
      pSheet.getRange(1, pSheet.getLastColumn() + 1, 1, missHdrs.length).setValues([missHdrs]);
    }
  }

  let pTargetRow = 2;
  const pLast = pSheet.getLastRow();
  let pFound = false;
  let existingSheetPersonasPerCo = 0;
  let existingSheetMaxCoPerRun = 0;

  if (pLast > 1) {
    const pHdrs = pSheet.getRange(1, 1, 1, pSheet.getLastColumn()).getDisplayValues()[0].map(function(h) { return normalizeStudioKey(h); });
    const perCoIdx = pHdrs.indexOf('PERSONASPERCOMPANY');
    const maxCoIdx = pHdrs.indexOf('MAXCOMPANIESPERRUN');
    const colA = pSheet.getRange(2, 1, pLast - 1, 1).getValues();
    for (let r = 0; r < colA.length; r++) {
      if (String(colA[r][0] || '').trim().toLowerCase() === campIdLower) {
        pTargetRow = r + 2;
        pFound = true;
        if (perCoIdx >= 0) {
          existingSheetPersonasPerCo = parseSafeCampaignNumeric_(pSheet.getRange(pTargetRow, perCoIdx + 1).getValue());
        }
        if (maxCoIdx >= 0) {
          existingSheetMaxCoPerRun = parseSafeCampaignNumeric_(pSheet.getRange(pTargetRow, maxCoIdx + 1).getValue());
        }
        break;
      }
    }
    if (!pFound) pTargetRow = pLast + 1;
  }

  const defaultPerCo = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultPersonasPerCompany)
    ? Number(APP_CONFIG.defaultPersonasPerCompany)
    : 2;
  const personasPerCompanyVal = Math.max(1, Math.min(5,
    parseSafeCampaignNumeric_(payload.personasPerCompany) ||
    parseSafeCampaignNumeric_(existingJson.personasPerCompany) ||
    existingSheetPersonasPerCo ||
    defaultPerCo
  ));
  const maxCompaniesPerRunVal = Math.max(1, Math.min(10,
    existingSheetMaxCoPerRun || Math.min(5, Number(payload.limit) || 3)
  ));

  const registeredClients = getRegisteredClientsList_(ss);
  const clientExists = registeredClients.some(function(c) {
    return c.toLowerCase() === clientOwner.toLowerCase();
  });
  if (!clientExists && !isActivationOnly) {
    addClientAccountToSettings(clientOwner);
  }

  let configSheet = ss.getSheetByName('Campaign Configuration');
  if (!configSheet) configSheet = ss.insertSheet('Campaign Configuration');

  const configRows = [
    ['Parameter', 'Configured Value', 'Description'],
    ['CAMPAIGN_ID', campId, 'Active Campaign Identifier'],
    ['CAMPAIGN_NAME', campName, 'Active Campaign Name'],
    ['DEPARTMENT', clientOwner, 'Client / Account Owner'],
    ['TARGET_COUNTRIES', payload.country || '', 'Target Geographies / Regions'],
    ['TARGET_INDUSTRIES', payload.industry || '', 'Target Industry Verticals'],
    ['COMPANY_SIZE_RANGE', payload.size || '', 'Target Employee Size Range'],
    ['MAX_COMPANIES', Number(payload.limit) || 5, 'Maximum target companies to discover per run'],
    ['RESEARCH_DEPTH', payload.researchDepth || 'Deep Persona', 'Depth of company research and profiling'],
    ['EVIDENCE_PERIOD_MONTHS', Number(payload.evidencePeriodMonths) || 12, 'Historical lookback window in months'],
    ['MIN_COMPANY_SCORE', Number(payload.minCompanyScore) || 80, 'Minimum company qualification threshold (0-100)'],
    ['MIN_PERSONA_SCORE', Number(payload.minPersonaScore) || 85, 'Minimum persona fit confidence threshold (0-100)'],
    ['MIN_EMAIL_PRIORITY_SCORE', Number(payload.minEmailPriorityScore) || 80, 'Minimum email priority score for sending (0-100)'],
    ['TARGET_TITLES', payload.titles || '', 'Semicolon-delimited target job titles'],
    ['CAMPAIGN_FOCUS', payload.campaignFocus || '', 'Primary value proposition hook'],
    ['SEARCH_KEYWORDS', payload.searchKeywords || '', 'Search discovery query keywords'],
    ['CUSTOM_BUSINESS_NEEDS', payload.customBusinessNeeds || '', 'Manual client business needs & buying triggers'],
    ['AI_PROVIDER', payload.aiProvider || 'GEMINI', 'Selected AI engine (GEMINI or OPENAI)'],
    ['PRIMARY_AI_PROVIDER', payload.aiProvider || 'GEMINI', 'Selected AI engine (legacy alias)'],
    ['AI_MODEL', payload.aiModel || 'gemini-3.8-flash', 'AI Model version name'],
    ['EMAIL_VERIFICATION_PROVIDER', payload.emailVerifier || 'ZeroBounce', 'Email verification vendor'],
    ['EMAIL_VERIFICATION_ENDPOINT', payload.emailEndpoint || '', 'Email verification REST endpoint URL'],
    ['EMAIL_SENDER_PROVIDER', payload.emailSenderProvider || 'Workspace Gmail (Drafts Only)', 'Outreach dispatch platform'],
    ['DISPATCH_MODE', payload.emailSenderProvider || 'Workspace Gmail (Drafts Only)', 'Outreach dispatch platform mode'],
    ['EMAIL_SENDER_ENDPOINT', payload.emailSenderEndpoint || '', 'Sender campaign UUID or webhook URL'],
    ['SENDER_NAME', payload.senderName || '', 'Display name for outreach email signature'],
    ['SENDER_TITLE', payload.senderTitle || '', 'Sender job title for email signature'],
    ['SENDER_COMPANY', payload.senderCompany || '', 'Sender company name for email signature'],
    ['BUSINESS_NEED_FIT_WEIGHT', fitWeights.bn, 'Business Need Fit percentage weight (0-100; Business Need + ICP must total 100)'],
    ['ICP_FIT_WEIGHT', fitWeights.icp, 'ICP Fit percentage weight (0-100; Business Need + ICP must total 100)'],
    ['HUMAN_APPROVAL_REQUIRED', 'TRUE', 'Always enforced: requires Approved status in Prospect Review Queue before dispatch'],
    ['AUTO_SEND_ENABLED', 'FALSE', 'Disabled (manual dispatch only — trigger Drafts/Send from Studio menu)']
  ];

  const currentConfigRows = configSheet.getLastRow();
  if (currentConfigRows > 0) {
    configSheet.getRange(1, 1, Math.max(currentConfigRows, configRows.length), 3).clearContent();
    if (currentConfigRows > 1) {
      configSheet.getRange(2, 2, Math.max(currentConfigRows - 1, configRows.length - 1), 1).clearDataValidations();
    }
  }
  configSheet.getRange(1, 1, configRows.length, 3).setValues(configRows);
  if (currentConfigRows > configRows.length) {
    configSheet.deleteRows(configRows.length + 1, currentConfigRows - configRows.length);
  }
  if (typeof setupCampaignConfigurationTab === 'function') {
    setupCampaignConfigurationTab(ss);
  } else {
    configSheet.getRange(1, 1, 1, 3)
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe');
    configSheet.setFrozenRows(1);
  }
  SpreadsheetApp.flush();

  let campSheet = ss.getSheetByName('Campaigns');
  if (!campSheet) campSheet = ss.insertSheet('Campaigns');

  if (campSheet.getLastRow() <= 0 || campSheet.getLastColumn() < CAMPAIGNS_MASTER_HEADERS.length) {
    campSheet.getRange(1, 1, 1, CAMPAIGNS_MASTER_HEADERS.length).setValues([CAMPAIGNS_MASTER_HEADERS]);
    campSheet.getRange(1, 1, 1, CAMPAIGNS_MASTER_HEADERS.length)
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe');
    campSheet.setFrozenRows(1);
  }

  const cLast = campSheet.getLastRow();
  let cTargetRow = 2;
  let cFound = false;

  if (cLast > 1) {
    const campA = campSheet.getRange(2, 1, cLast - 1, 1).getValues();
    for (let cr = 0; cr < campA.length; cr++) {
      if (String(campA[cr][0] || '').trim().toLowerCase() === campIdLower) {
        cTargetRow = cr + 2;
        cFound = true;
        break;
      }
    }
    if (!cFound) cTargetRow = cLast + 1;
  }

  const nowIsoTs = formatStudioIsoTimestamp_();

  const emailCtaVal = String(
    payload.emailCta !== undefined ? payload.emailCta : (existingJson.emailCta || '')
  ).trim();
  const workflowModeVal = String(
    payload.workflowMode !== undefined ? payload.workflowMode : (existingJson.workflowMode || 'Manual')
  ).trim().toLowerCase() === 'auto' ? 'Auto' : 'Manual';
  const aiCriticEnabledVal = (payload.aiCriticEnabled !== undefined)
    ? (payload.aiCriticEnabled === true || String(payload.aiCriticEnabled).trim().toLowerCase() === 'true')
    : (existingJson.aiCriticEnabled === true || String(existingJson.aiCriticEnabled || '').trim().toLowerCase() === 'true');

  if (!isActivationOnly || !cFound) {
    const normalizedPayload = Object.assign({}, existingJson, payload, {
      id: campId,
      department: clientOwner,
      weightBusinessNeedFit: fitWeights.bn,
      weightIcpFit: fitWeights.icp,
      humanApprovalRequired: true,
      autoSendEnabled: false,
      emailCta: emailCtaVal,
      workflowMode: workflowModeVal,
      aiCriticEnabled: aiCriticEnabledVal,
      searchProvider: searchProvider,
      searchEndpoint: searchEndpoint,
      b2bDbProvider: b2bDbProvider,
      b2bDbEndpoint: b2bDbEndpoint,
      senderEmail: senderEmailVal,
      replyToEmail: replyToEmailVal,
      personasPerCompany: personasPerCompanyVal
    });
    RETIRED_CAMPAIGN_CONFIG_KEYS_.forEach(function(oldKey) {
      delete normalizedPayload[oldKey];
    });

    const campMasterRow = [
      campId,
      campName,
      clientOwner,
      status,
      payload.country || '',
      payload.industry || '',
      payload.size || '',
      Number(payload.limit) || 5,
      payload.researchDepth || 'Deep Persona',
      Number(payload.evidencePeriodMonths) || 12,
      Number(payload.minCompanyScore) || 80,
      Number(payload.minPersonaScore) || 85,
      Number(payload.minEmailPriorityScore) || 80,
      payload.titles || '',
      payload.campaignFocus || '',
      payload.searchKeywords || '',
      payload.customBusinessNeeds || '',
      payload.aiProvider || 'GEMINI',
      payload.aiModel || 'gemini-3.8-flash',
      payload.emailVerifier || 'ZeroBounce',
      payload.emailEndpoint || '',
      payload.emailSenderProvider || 'Workspace Gmail (Drafts Only)',
      payload.emailSenderEndpoint || '',
      payload.senderName || '',
      payload.senderTitle || '',
      payload.senderCompany || '',
      JSON.stringify(normalizedPayload),
      nowIsoTs
    ];

    campSheet.getRange(cTargetRow, 8).setNumberFormat('0');
    campSheet.getRange(cTargetRow, 10, 1, 4).setNumberFormat('0');
    campSheet.getRange(cTargetRow, 28).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    campSheet.getRange(cTargetRow, 1, 1, campMasterRow.length).setValues([campMasterRow]);
    SpreadsheetApp.flush();
  }

  if (!isActivationOnly || !pFound) {
    const pRowValuesByNormHeader = {
      'CAMPAIGNID': campId,
      'CAMPAIGNNAME': campName,
      'PERSONAMAPPERENABLED': 'TRUE',
      'AIPROVIDER': payload.aiProvider || 'GEMINI',
      'AIMODEL': payload.aiModel || 'gemini-3.8-flash',
      'PERSONATITLES': payload.titles || '',
      'SEARCHKEYWORDS': payload.searchKeywords || '',
      'CAMPAIGNFOCUS': payload.campaignFocus || '',
      'EVIDENCEPERIODMONTHS': Number(payload.evidencePeriodMonths) || 12,
      'RESEARCHDEPTH': payload.researchDepth || 'Deep Persona',
      'WEIGHTBUSINESSNEEDFIT': fitWeights.bn,
      'WEIGHTICPFIT': fitWeights.icp,
      'MINIMUMCOMPANYOPPORTUNITYSCORE': Number(payload.minCompanyScore) || 80,
      'MINIMUMPERSONACONFIDENCE': Number(payload.minPersonaScore) || 85,
      'MINIMUMEMAILPRIORITYSCORE': Number(payload.minEmailPriorityScore) || 80,
      'HUMANAPPROVALREQUIRED': 'TRUE',
      'AUTOSENDENABLED': 'FALSE',
      'EMAILPRIORITYWEIGHTCOMPANYSCORE': payload.weightEmailCompanyScore || '40%',
      'EMAILPRIORITYWEIGHTPERSONAFIT': payload.weightEmailPersonaFit || '35%',
      'EMAILPRIORITYWEIGHTBUYINGSIGNAL': payload.weightEmailBuyingSignal || '25%',
      'NOTES': payload.customBusinessNeeds || '',
      'MAXCOMPANIESPERRUN': maxCompaniesPerRunVal,
      'EMAILVERIFICATIONPROVIDER': payload.emailVerifier || 'ZeroBounce',
      'EMAILVERIFICATIONENDPOINT': payload.emailEndpoint || '',
      'EMAILSENDERPROVIDER': payload.emailSenderProvider || 'Workspace Gmail (Drafts Only)',
      'EMAILSENDERENDPOINT': payload.emailSenderEndpoint || '',
      'SEARCHPROVIDER': searchProvider,
      'B2BDBPROVIDER': b2bDbProvider,
      'SENDEREMAIL': senderEmailVal,
      'PERSONASPERCOMPANY': personasPerCompanyVal
    };

    const pFinalNormHeaders = pSheet.getRange(1, 1, 1, pSheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
      return normalizeStudioKey(h);
    });
    const pRow = pFinalNormHeaders.map(function(nh) {
      return Object.prototype.hasOwnProperty.call(pRowValuesByNormHeader, nh) ? pRowValuesByNormHeader[nh] : '';
    });

    [
      'EVIDENCEPERIODMONTHS',
      'WEIGHTBUSINESSNEEDFIT',
      'WEIGHTICPFIT',
      'MINIMUMCOMPANYOPPORTUNITYSCORE',
      'MINIMUMPERSONACONFIDENCE',
      'MINIMUMEMAILPRIORITYSCORE',
      'MAXCOMPANIESPERRUN',
      'PERSONASPERCOMPANY'
    ].forEach(function(numNormKey) {
      const idx = pFinalNormHeaders.indexOf(numNormKey);
      if (idx >= 0) {
        pSheet.getRange(pTargetRow, idx + 1).setNumberFormat('0');
      }
    });

    pSheet.getRange(pTargetRow, 1, 1, pRow.length).setValues([pRow]);
    SpreadsheetApp.flush();
  }

  if (!isActivationOnly) {
    syncCampaignNameAcrossOperationalTabs_(ss, campId, campName);
  }

  if (typeof setupAgentSettingsTabDropdowns === 'function') {
    setupAgentSettingsTabDropdowns(ss, clientOwner);
  }

  if (!isActivationOnly && isLocalAgencyClient_(clientOwner) && payload.aiModel) {
    syncLocalAgentModelDefault_(ss, payload.aiProvider, payload.aiModel);
  }

  const dashboardPayload = Object.assign({}, payload, {
    id: campId,
    department: clientOwner,
    status: status,
    searchProvider: searchProvider,
    searchEndpoint: searchEndpoint,
    b2bDbProvider: b2bDbProvider,
    b2bDbEndpoint: b2bDbEndpoint
  });
  updateDashboardForActiveCampaign(dashboardPayload);

  if (typeof refreshDeliverabilityFilterDropdowns_ === 'function') {
    refreshDeliverabilityFilterDropdowns_(ss);
  }

  filterOperationalSheetsByCampaign_(campId, clientOwner);

  const statusLowForAuto = String(status || '').trim().toLowerCase();
  const isBlockedForAuto = (
    statusLowForAuto === 'paused' ||
    statusLowForAuto === 'completed' ||
    statusLowForAuto === 'archived' ||
    statusLowForAuto === 'inactive' ||
    statusLowForAuto === 'draft' ||
    isCampaignClientInactive_(ss, clientOwner)
  );
  if (isBlockedForAuto || (!isActivationOnly && workflowModeVal !== 'Auto')) {
    const cancelReason = isCampaignClientInactive_(ss, clientOwner)
      ? ('Client "' + clientOwner + '" is Inactive in Lists & Settings — cancelled scheduled Auto continuation trigger.')
      : ((statusLowForAuto === 'paused' || statusLowForAuto === 'completed' || statusLowForAuto === 'archived' || statusLowForAuto === 'inactive' || statusLowForAuto === 'draft')
        ? ('Campaign "' + campId + '" Status is "' + status + '" — cancelled scheduled Auto continuation trigger.')
        : 'Workflow Mode switched to Manual — cancelled scheduled Auto continuation trigger.');
    cancelAutoPipelineIfMatching_(ss, campId, '', cancelReason);
  }

  return {
    success: true,
    campaignId: campId,
    campaignName: campName,
    message: 'Campaign ' + campId + ' (' + clientOwner + ') synchronized across all tabs and activated on Dashboard!'
  };
}

/**
 * Resolves live Search API display label & connection status for Dashboard Row 15.
 */
function resolveDashboardSearchStatus_(ss, cid, clientName, isLocal, searchProvider, searchEndpoint) {
  const cleanProv = String(searchProvider || 'None (AI Grounding Only)').trim();
  const pLow = cleanProv.toLowerCase();

  if (!cleanProv || pLow === 'none' || pLow.indexOf('ai grounding') >= 0) {
    return { display: 'None (AI Grounding Only)', status: 'AI Grounding Active' };
  }
  if (!clientName) {
    return { display: cleanProv, status: 'Unresolved Campaign Owner' };
  }

  let candidateKeys = [];
  if (pLow.indexOf('searchapi') >= 0) {
    candidateKeys = ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY'];
  } else if (pLow.indexOf('serpapi') >= 0) {
    candidateKeys = ['SERPAPI_API_KEY', 'SEARCH_API_KEY'];
  } else if (pLow.indexOf('custom') >= 0) {
    candidateKeys = ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY'];
  } else {
    candidateKeys = ['SERPER_API_KEY'];
  }

  const keyInfo = resolveClientScopedSecret_(
    candidateKeys,
    { campaignId: cid, clientName: clientName },
    { throwOnMissing: false, spreadsheet: ss }
  );

  if (keyInfo.ownershipError) {
    return { display: cleanProv, status: 'Unresolved Campaign Owner' };
  }

  if (pLow.indexOf('custom') >= 0) {
    const validEndpoint = Boolean(searchEndpoint && /^https:\/\//i.test(searchEndpoint));
    if (!validEndpoint) {
      return {
        display: cleanProv,
        status: keyInfo.key ? 'Missing HTTPS Endpoint' : (isLocal ? 'Key Not Configured' : ('Missing: ' + keyInfo.expectedProperty))
      };
    }
  }

  return {
    display: cleanProv,
    status: keyInfo.key
      ? 'Connected'
      : (isLocal ? 'Key Not Configured' : ('Missing: ' + keyInfo.expectedProperty))
  };
}

/**
 * Resolves live B2B Contact DB display label & connection status for Dashboard Row 16.
 */
function resolveDashboardB2bStatus_(ss, cid, clientName, isLocal, b2bDbProvider, b2bDbEndpoint) {
  const cleanProv = String(b2bDbProvider || 'None').trim();
  const pLow = cleanProv.toLowerCase();

  if (!cleanProv || pLow === 'none') {
    return { display: 'None', status: 'Optional' };
  }
  if (!clientName) {
    return { display: cleanProv, status: 'Unresolved Campaign Owner' };
  }

  if (pLow.indexOf('waterfall') >= 0) {
    const checks = [
      { name: 'Apollo.io', prop: 'APOLLO_API_KEY' },
      { name: 'Hunter.io', prop: 'HUNTER_API_KEY' },
      { name: 'People Data Labs', prop: 'PDL_API_KEY' }
    ];
    let connectedCount = 0;
    let firstExpected = '';

    checks.forEach(function(item) {
      const info = resolveClientScopedSecret_(
        [item.prop],
        { campaignId: cid, clientName: clientName },
        { throwOnMissing: false, spreadsheet: ss }
      );
      if (info.key) connectedCount++;
      if (!firstExpected) firstExpected = info.expectedProperty;
    });

    return {
      display: cleanProv,
      status: connectedCount > 0
        ? ('Connected (' + connectedCount + '/3 APIs)')
        : (isLocal ? 'Keys Not Configured' : ('Missing: ' + firstExpected))
    };
  }

  let candidateKeys = [];
  if (pLow.indexOf('apollo') >= 0) candidateKeys = ['APOLLO_API_KEY'];
  else if (pLow.indexOf('hunter') >= 0) candidateKeys = ['HUNTER_API_KEY'];
  else if (pLow.indexOf('people data labs') >= 0 || pLow === 'pdl') candidateKeys = ['PDL_API_KEY'];
  else candidateKeys = ['CUSTOM_B2B_API_KEY', 'B2B_DB_API_KEY'];

  const keyInfo = resolveClientScopedSecret_(
    candidateKeys,
    { campaignId: cid, clientName: clientName },
    { throwOnMissing: false, spreadsheet: ss }
  );

  if (keyInfo.ownershipError) {
    return { display: cleanProv, status: 'Unresolved Campaign Owner' };
  }

  if (pLow.indexOf('custom') >= 0) {
    const validEndpoint = Boolean(b2bDbEndpoint && /^https:\/\//i.test(b2bDbEndpoint));
    if (!validEndpoint) {
      return {
        display: cleanProv,
        status: keyInfo.key ? 'Missing HTTPS Endpoint' : (isLocal ? 'Key Not Configured' : ('Missing: ' + keyInfo.expectedProperty))
      };
    }
  }

  return {
    display: cleanProv,
    status: keyInfo.key
      ? 'Connected'
      : (isLocal ? 'Key Not Configured' : ('Missing: ' + keyInfo.expectedProperty))
  };
}

/**
 * EXACT 4-COLUMN DASHBOARD UPDATER (Client-Aware AI, Verifier, Search API & B2B DB Checks
 * + Live COUNTIFS Formulas + ISO-8601 Timestamps)
 */
function updateDashboardForActiveCampaign(payloadOrId) {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const dashSheet = ss.getSheetByName('Dashboard');
  if (!dashSheet) return;

  if (typeof syncDashboardStandardLabels_ === 'function') {
    syncDashboardStandardLabels_(dashSheet);
  }

  let cid = '';
  let payload = {};

  if (typeof payloadOrId === 'string') {
    cid = payloadOrId;
    const initial = getSidebarInitialData();
    payload = initial.configsMap[cid] || { id: cid, name: cid };
  } else if (payloadOrId && typeof payloadOrId === 'object') {
    payload = payloadOrId;
    cid = payload.id || payload.campaignId;
  }

  if (!cid) cid = getStudioActiveCampaignId_();
  if (!cid) return;

  const savedExtJson = readCampaignExtendedJson_(ss, cid);

  let status = payload.status || 'Active';
  let dept = payload.department || '';
  let limit = payload.limit || '';
  let dispatchChannel = payload.emailSenderProvider || '';
  let verifierProvider = payload.emailVerifier || '';

  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    for (let cr = 1; cr < cData.length; cr++) {
      if (String(cData[cr][0]).trim() === cid) {
        if (!status || status === 'Active') status = String(cData[cr][3] || status).trim();
        if (!dept && cData[cr][2]) dept = String(cData[cr][2]).trim();
        if (!limit && cData[cr][7]) limit = cData[cr][7];
        if (!verifierProvider && cData[cr][19]) verifierProvider = String(cData[cr][19]).trim();
        if (!dispatchChannel && cData[cr][21]) dispatchChannel = String(cData[cr][21]).trim();
        break;
      }
    }
  }

  const cfgSheet = ss.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const cfgData = cfgSheet.getDataRange().getValues();
    let cfgCid = '';
    for (let cr = 1; cr < cfgData.length; cr++) {
      if (normalizeStudioKey(cfgData[cr][0]) === 'CAMPAIGNID') {
        cfgCid = String(cfgData[cr][1]).trim();
        break;
      }
    }
    if (cfgCid && cfgCid.toLowerCase() === cid.toLowerCase()) {
      for (let cr = 1; cr < cfgData.length; cr++) {
        const k = normalizeStudioKey(cfgData[cr][0]);
        if (!dept && (k === 'DEPARTMENT' || k === 'OPERATINGDEPARTMENT')) dept = String(cfgData[cr][1]).trim();
        if (!limit && (k === 'MAXCOMPANIES' || k === 'DISCOVERYLIMIT')) limit = cfgData[cr][1];
        if (!verifierProvider && k === 'EMAILVERIFICATIONPROVIDER') verifierProvider = String(cfgData[cr][1]).trim();
        if (!dispatchChannel && (k === 'EMAILSENDERPROVIDER' || k === 'DISPATCHMODE')) dispatchChannel = String(cfgData[cr][1]).trim();
      }
    }
  }

  dept = resolveCampaignClientName_(cid, dept, ss, { throwOnMismatch: false });
  const hasResolvedOwner = Boolean(dept);
  const isLocalOwner = hasResolvedOwner && isLocalAgencyClient_(dept);
  const deptDisplay = hasResolvedOwner ? dept : 'Unresolved Owner';
  const deptStatus = hasResolvedOwner ? (isLocalOwner ? 'Local Owner' : 'Client Owner') : 'Assign Department in Campaigns';

  limit = limit || 5;
  dispatchChannel = dispatchChannel || 'Workspace Gmail (Drafts Only)';
  verifierProvider = verifierProvider || 'ZeroBounce';
  const searchProvider = String(
    payload.searchProvider !== undefined ? payload.searchProvider : (savedExtJson.searchProvider || 'None (AI Grounding Only)')
  ).trim() || 'None (AI Grounding Only)';
  const searchEndpoint = String(
    payload.searchEndpoint !== undefined ? payload.searchEndpoint : (savedExtJson.searchEndpoint || '')
  ).trim();
  const b2bDbProvider = String(
    payload.b2bDbProvider !== undefined ? payload.b2bDbProvider : (savedExtJson.b2bDbProvider || 'None')
  ).trim() || 'None';
  const b2bDbEndpoint = String(
    payload.b2bDbEndpoint !== undefined ? payload.b2bDbEndpoint : (savedExtJson.b2bDbEndpoint || '')
  ).trim();

  const limitDisplay = String(limit).includes('Companies') ? limit : (limit + ' Companies');

  const campName = payload.name || payload.campaignName || cid;
  const prov = String(payload.aiProvider || 'GEMINI').toUpperCase();
  const model = String(payload.aiModel || (prov.includes('GEMINI') ? 'gemini-3.8-flash' : 'gpt-4o')).trim();

  let aiLabel = '';
  if (prov.includes('GEMINI')) {
    aiLabel = 'Gemini ' + model + ' + Search Grounding';
  } else {
    aiLabel = 'OpenAI ' + model;
  }

  let keyStatus = 'Unresolved Campaign Owner';
  if (hasResolvedOwner) {
    const keyInfo = resolveClientScopedSecret_(
      [prov.includes('OPENAI') ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY'],
      { campaignId: cid, clientName: dept },
      { throwOnMissing: false, spreadsheet: ss }
    );
    keyStatus = keyInfo.ownershipError
      ? 'Unresolved Campaign Owner'
      : (keyInfo.key
        ? 'Connected'
        : (keyInfo.isLocal ? 'Key Not Configured' : 'Missing: ' + keyInfo.expectedProperty));
  }

  const verifLow = verifierProvider.toLowerCase();
  let verifierDisplay = verifierProvider;
  let verifierStatus = '';

  if (verifLow === 'none') {
    verifierDisplay = 'None (Verification Disabled)';
    verifierStatus = 'Skipped';
  } else if (!hasResolvedOwner) {
    verifierStatus = 'Unresolved Campaign Owner';
  } else {
    const verifCandidateKeys = [];
    if (verifLow.indexOf('zerobounce') >= 0) verifCandidateKeys.push('ZEROBOUNCE_API_KEY');
    else if (verifLow.indexOf('millionverifier') >= 0) verifCandidateKeys.push('MILLIONVERIFIER_API_KEY');
    else if (verifLow.indexOf('neverbounce') >= 0) verifCandidateKeys.push('NEVERBOUNCE_API_KEY');
    else if (verifLow.indexOf('custom') >= 0) verifCandidateKeys.push('CUSTOM_VERIFIER_API_KEY');
    verifCandidateKeys.push('VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY');

    const verifKeyInfo = resolveClientScopedSecret_(
      verifCandidateKeys,
      { campaignId: cid, clientName: dept },
      { throwOnMissing: false, spreadsheet: ss }
    );
    verifierStatus = verifKeyInfo.ownershipError
      ? 'Unresolved Campaign Owner'
      : (verifKeyInfo.key
        ? 'Connected'
        : (verifKeyInfo.isLocal ? 'Key Not Configured' : ('Missing: ' + verifKeyInfo.expectedProperty)));
  }

  const searchDisplayObj = resolveDashboardSearchStatus_(ss, cid, dept, isLocalOwner, searchProvider, searchEndpoint);
  const b2bDisplayObj = resolveDashboardB2bStatus_(ss, cid, dept, isLocalOwner, b2bDbProvider, b2bDbEndpoint);

  const nowTimestamp = formatStudioIsoTimestamp_();

  dashSheet.getRange('C1').setValue(campName);
  dashSheet.getRange('D1').setValue(status);
  dashSheet.getRange('B2').setValue(cid);

  const rollupLayout = findDashboardRollupLayout_(dashSheet);
  const kpiMaxRow = Math.min(dashSheet.getLastRow(), rollupLayout.titleRow - 1);

  if (kpiMaxRow >= 4) {
    dashSheet.getRange(4, 4, kpiMaxRow - 3, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    const labels = dashSheet.getRange(4, 1, kpiMaxRow - 3, 1).getValues();

    for (let r = 0; r < labels.length; r++) {
      const rowNum = r + 4;
      const label = normalizeStudioKey(labels[r][0]);

      if (label.includes('ACTIVECAMPAIGNNAME') || label === 'CAMPAIGNNAME') {
        dashSheet.getRange(rowNum, 2).setValue(campName);
        dashSheet.getRange(rowNum, 3).setValue(status);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label === 'CAMPAIGNID' || label === 'ACTIVECAMPAIGNID') {
        dashSheet.getRange(rowNum, 2).setValue(cid);
        dashSheet.getRange(rowNum, 3).setValue(cid.includes('PILOT') ? 'Pilot Mode' : 'Production Mode');
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('OPERATINGDEPARTMENT') || label.includes('DEPARTMENT') || label.includes('CLIENTOWNER') || label.includes('CLIENTACCOUNT')) {
        dashSheet.getRange(rowNum, 2).setValue(deptDisplay);
        dashSheet.getRange(rowNum, 3).setValue(deptStatus);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('COMPANYDISCOVERYLIMIT') || label.includes('DISCOVERYLIMIT')) {
        dashSheet.getRange(rowNum, 2).setValue(limitDisplay);
        dashSheet.getRange(rowNum, 3).setValue('Enforced Limit');
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('DISCOVERED') && (label.includes('COMPAN') || label.includes('QUALIF'))) {
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('PERSONALEADS') || label.includes('IDENTIFIEDLEAD')) {
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('GMAILOUTREACH') || label.includes('OUTREACHDRAFTS') || label.includes('DRAFTSCREATED')) {
        if (String(labels[r][0] || '').trim() !== 'Outreach Drafts Created') {
          dashSheet.getRange(rowNum, 1).setValue('Outreach Drafts Created');
        }
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('SUPPRESSED') || label.includes('BLOCKED')) {
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('EMAILDISPATCH') || label.includes('DISPATCHCHANNEL')) {
        dashSheet.getRange(rowNum, 2).setValue(dispatchChannel);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('PRIMARYAIMODEL') || label.includes('AIMODELCONFIGURED')) {
        dashSheet.getRange(rowNum, 2).setValue(aiLabel);
        dashSheet.getRange(rowNum, 3).setValue(keyStatus);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('EMAILVERIFIER') || label.includes('VERIFIERCONFIGURED')) {
        dashSheet.getRange(rowNum, 1).setValue('Email Verifier Configured');
        dashSheet.getRange(rowNum, 2).setValue(verifierDisplay);
        dashSheet.getRange(rowNum, 3).setValue(verifierStatus);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label === 'SEARCHAPICONFIGURED' || label.includes('SERPER')) {
        dashSheet.getRange(rowNum, 1).setValue('Search API Configured');
        dashSheet.getRange(rowNum, 2).setValue(searchDisplayObj.display);
        dashSheet.getRange(rowNum, 3).setValue(searchDisplayObj.status);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      } else if (label.includes('B2BCONTACTDB') || label.includes('B2BDATABASE')) {
        dashSheet.getRange(rowNum, 1).setValue('B2B Contact DB Configured');
        dashSheet.getRange(rowNum, 2).setValue(b2bDisplayObj.display);
        dashSheet.getRange(rowNum, 3).setValue(b2bDisplayObj.status);
        dashSheet.getRange(rowNum, 4).setValue(nowTimestamp);
      }
    }
  }

  if (dashSheet.getLastRow() >= 13) {
    const titleCell = dashSheet.getRange(rollupLayout.titleRow, 1);
    if (!titleCell.getValue()) {
      titleCell.setValue('Campaign Performance Rollup').setFontWeight('bold').setFontSize(12);
    }
    const rollupHeaders = [
      'Campaign ID',
      'Campaign Name',
      'Department',
      'Status',
      'Companies Found',
      'Outreach Drafts Created',
      'Last Run'
    ];
    dashSheet.getRange(rollupLayout.headerRow, 1, 1, 7)
      .setValues([rollupHeaders])
      .setFontWeight('bold')
      .setBackground('#dadce0')
      .setFontColor('#202124');

    let existingRow = -1;
    const currentMax = dashSheet.getLastRow();
    for (let r = rollupLayout.dataStartRow; r <= currentMax; r++) {
      const rowId = String(dashSheet.getRange(r, 1).getValue()).trim();
      if (rowId === cid) {
        existingRow = r;
        break;
      }
    }

    const targetRollupRow = (existingRow !== -1)
      ? existingRow
      : Math.max(rollupLayout.dataStartRow, currentMax + 1);

    dashSheet.getRange(targetRollupRow, 1, 1, 4).setValues([[cid, campName, deptDisplay, status]]);
    dashSheet.getRange(targetRollupRow, 7).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(nowTimestamp);
  }

  // Ensure live COUNTIFS / IF formulas are active on KPIs and all Rollup rows
  applyDashboardLiveFormulasFallback_(dashSheet);

  if (hasResolvedOwner) {
    filterDashboardRollupByClient_(ss, dept);
  }

  SpreadsheetApp.flush();
}

/**
 * Ensures Column J in Company Database is set as "Campaign ID" and backfills
 * unassigned pilot rows automatically without corrupting user data.
 */
function ensureCompanyDatabaseCampaignIdColumn_(sheet) {
  if (!sheet) return;
  const lastCol = Math.max(sheet.getLastColumn(), 10);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let campaignColIdx = -1;

  for (let c = 0; c < headers.length; c++) {
    const h = normalizeStudioKey(headers[c]);
    if (h === 'CAMPAIGNID' || h === 'CAMPAIGN' || h === 'CAMPAIGNS') {
      campaignColIdx = c + 1;
      break;
    }
  }

  if (campaignColIdx === -1) {
    sheet.getRange(1, 10).setValue('Campaign ID')
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe')
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const fallbackCid = getStudioActiveCampaignId_() || 'UNASSIGNED';
      const colJVals = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
      for (let r = 0; r < colJVals.length; r++) {
        if (!colJVals[r][0]) {
          sheet.getRange(r + 2, 10).setValue(fallbackCid);
        }
      }
    }
  }
}

/**
 * Applies Google Sheets native FilterCriteria to operational tabs.
 */
function filterOperationalSheetsByCampaign_(activeCampaignId, explicitClientName) {
  if (!activeCampaignId) return;

  const ss = getStudioSpreadsheet_();
  if (!ss) return;

  const targetSheetNames = [
    'Prospect Review Queue',
    'Persona Leads',
    'Company Intelligence',
    'Company Database',
    'Research Evidence',
    'Execution Logs',
    'API_Usage_Log',
    'Persona Mapper Settings',
    'EmailEvents'
  ];

  targetSheetNames.forEach(function(targetName) {
    let sheet = ss.getSheetByName(targetName);
    if (!sheet) {
      const normTarget = targetName.toLowerCase().replace(/[^a-z0-9]/g, '');
      const allSheets = ss.getSheets();
      for (let s = 0; s < allSheets.length; s++) {
        if (allSheets[s].getName().toLowerCase().replace(/[^a-z0-9]/g, '') === normTarget) {
          sheet = allSheets[s];
          break;
        }
      }
    }

    if (!sheet) return;
    if (sheet.getLastRow() <= 1) {
      const stale = sheet.getFilter();
      if (stale) stale.remove();
      return;
    }

    if (sheet.getName().toLowerCase().replace(/[^a-z0-9]/g, '') === 'companydatabase') {
      ensureCompanyDatabaseCampaignIdColumn_(sheet);
    }

    let headerRow = 1;
    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let campaignColIndex = -1;

    for (let c = 0; c < headers.length; c++) {
      const h = normalizeStudioKey(headers[c]);
      if (h === 'CAMPAIGNID' || h === 'CAMPAIGN' || h === 'CAMPAIGNS' || (h.includes('CAMPAIGN') && !h.includes('NAME') && !h.includes('FOCUS'))) {
        campaignColIndex = c + 1;
        break;
      }
    }

    if (campaignColIndex === -1 && sheet.getLastRow() > 2) {
      const row2Headers = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
      for (let c = 0; c < row2Headers.length; c++) {
        const h = normalizeStudioKey(row2Headers[c]);
        if (h === 'CAMPAIGNID' || h === 'CAMPAIGN' || h === 'CAMPAIGNS' || (h.includes('CAMPAIGN') && !h.includes('NAME') && !h.includes('FOCUS'))) {
          campaignColIndex = c + 1;
          headerRow = 2;
          break;
        }
      }
    }

    if (campaignColIndex === -1) return;

    const startRow = headerRow;
    const expectedLastRow = sheet.getLastRow();
    const expectedLastCol = sheet.getLastColumn();
    const numDataRows = expectedLastRow - startRow;
    if (numDataRows < 1) return;

    let filter = sheet.getFilter();
    if (filter) {
      const fRange = filter.getRange();
      if (fRange.getRow() !== startRow || fRange.getLastRow() !== expectedLastRow || fRange.getLastColumn() < expectedLastCol) {
        filter.remove();
        filter = null;
      }
    }

    if (!filter) {
      const filterRange = sheet.getRange(startRow, 1, numDataRows + 1, expectedLastCol);
      filter = filterRange.createFilter();
    }

    const colValues = sheet.getRange(startRow + 1, campaignColIndex, numDataRows, 1).getValues();

    const hiddenValues = [];
    const seen = {};
    for (let i = 0; i < colValues.length; i++) {
      const val = String(colValues[i][0] || '').trim();
      if (val && val !== activeCampaignId && !seen[val]) {
        hiddenValues.push(val);
        seen[val] = true;
      }
    }

    if (hiddenValues.length > 0) {
      const criteria = SpreadsheetApp.newFilterCriteria()
        .setHiddenValues(hiddenValues)
        .build();
      filter.setColumnFilterCriteria(campaignColIndex, criteria);
    } else {
      filter.removeColumnFilterCriteria(campaignColIndex);
    }
  });

  const activeClient = resolveCampaignClientName_(activeCampaignId, explicitClientName || '', ss, {
    throwOnMismatch: false
  });

  if (activeClient) {
    filterCampaignsSheetByClient_(ss, activeClient);
    filterDashboardRollupByClient_(ss, activeClient);

    if (typeof filterAgentSettingsByClient_ === 'function') {
      filterAgentSettingsByClient_(ss, activeClient);
    }
    if (typeof syncDeliverabilityTabFilters_ === 'function') {
      syncDeliverabilityTabFilters_(ss, activeClient, activeCampaignId);
    }
  }

  SpreadsheetApp.flush();
}

/**
 * Menu action to trigger tab re-filtering manually.
 */
function filterSheetsForActiveCampaignMenu() {
  const ss = getStudioSpreadsheet_();
  let activeId = getStudioActiveCampaignId_();

  const cfg = ss ? ss.getSheetByName('Campaign Configuration') : null;
  if (cfg && cfg.getLastRow() > 1) {
    const cfgId = String(cfg.getRange(2, 2).getValue() || '').trim();
    if (cfgId && cfgId !== activeId) {
      activeId = cfgId;
    }
  }

  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  if (!activeId) {
    if (ui) ui.alert('No Active Campaign', 'No Active Campaign ID is set in Dashboard B2 or Campaign Configuration. Select a campaign from the Control Panel first.', ui.ButtonSet.OK);
    else Logger.log('No Active Campaign ID set.');
    return;
  }

  const activeClient = resolveCampaignClientName_(activeId, '', ss);
  if (!activeClient) {
    if (ui) ui.alert('Unresolved Campaign Owner', 'Campaign "' + activeId + '" has no assigned Client / Owner (Department) in Campaigns. Assign a Department first.', ui.ButtonSet.OK);
    else Logger.log('Unresolved Campaign Owner for ' + activeId);
    return;
  }

  if (typeof setupAgentSettingsTabDropdowns === 'function') {
    setupAgentSettingsTabDropdowns(ss, activeClient);
  }
  if (typeof refreshDeliverabilityFilterDropdowns_ === 'function') {
    refreshDeliverabilityFilterDropdowns_(ss);
  }

  filterOperationalSheetsByCampaign_(activeId, activeClient);

  if (ui) {
    ui.alert('Tabs Filtered', 'Operational tabs (including Dashboard Rollup, Campaigns, Persona Mapper Settings, API_Usage_Log, EmailEvents, Email Deliverability & Agent Settings) filtered to active campaign: ' + activeId + ' (' + activeClient + ')', ui.ButtonSet.OK);
  } else {
    Logger.log('Operational tabs filtered to active campaign: ' + activeId);
  }
}

function executeMasterPersonaMapperSync() {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const cSheet = ss.getSheetByName('Campaign Configuration');
  const dict = {};

  if (cSheet && cSheet.getLastRow() > 1) {
    const cData = cSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      const cleanKey = normalizeStudioKey(cData[i][0]);
      if (cleanKey) dict[cleanKey] = cData[i][1];
    }
  }

  let cid = String(dict['CAMPAIGNID'] || dict['ACTIVECAMPAIGNID'] || dict['CAMPAIGN'] || '').trim();
  if (!cid) cid = getStudioActiveCampaignId_();
  if (!cid) {
    throw new Error('Cannot sync Campaign Configuration: Campaign ID is empty.');
  }

  const savedExt = readCampaignExtendedJson_(ss, cid);
  const dept = resolveCampaignClientName_(
    cid,
    String(dict['DEPARTMENT'] || savedExt.department || '').trim(),
    ss,
    { allowExplicitClientWhenUnregistered: true }
  );

  const fitWeights = resolveValidatedCompanyFitWeights_(
    dict['BUSINESSNEEDFITWEIGHT'] !== undefined && dict['BUSINESSNEEDFITWEIGHT'] !== ''
      ? dict['BUSINESSNEEDFITWEIGHT']
      : savedExt.weightBusinessNeedFit,
    dict['ICPFITWEIGHT'] !== undefined && dict['ICPFITWEIGHT'] !== ''
      ? dict['ICPFITWEIGHT']
      : savedExt.weightIcpFit,
    false
  );

  const payload = {
    id: cid,
    name: String(dict['CAMPAIGNNAME'] || dict['NAME'] || cid),
    department: dept,
    country: String(dict['TARGETCOUNTRIES'] || ''),
    industry: String(dict['TARGETINDUSTRIES'] || ''),
    size: String(dict['COMPANYSIZERANGE'] || ''),
    limit: Number(dict['MAXCOMPANIES']) || 5,
    researchDepth: String(dict['RESEARCHDEPTH'] || 'Deep Persona'),
    evidencePeriodMonths: Number(dict['EVIDENCEPERIODMONTHS']) || 12,
    minCompanyScore: Number(dict['MINCOMPANYSCORE']) || 80,
    minPersonaScore: Number(dict['MINPERSONASCORE']) || 85,
    minEmailPriorityScore: Number(dict['MINEMAILPRIORITYSCORE']) || 80,
    titles: String(dict['TARGETTITLES'] || ''),
    campaignFocus: String(dict['CAMPAIGNFOCUS'] || ''),
    searchKeywords: String(dict['SEARCHKEYWORDS'] || ''),
    presetNeed: savedExt.presetNeed || '',
    customBusinessNeeds: String(dict['CUSTOMBUSINESSNEEDS'] || ''),
    weightBusinessNeedFit: fitWeights.bn,
    weightIcpFit: fitWeights.icp,
    weightEmailCompanyScore: savedExt.weightEmailCompanyScore || '40%',
    weightEmailPersonaFit: savedExt.weightEmailPersonaFit || '35%',
    weightEmailBuyingSignal: savedExt.weightEmailBuyingSignal || '25%',
    aiProvider: String(dict['AIPROVIDER'] || dict['PRIMARYAIPROVIDER'] || 'GEMINI'),
    aiModel: String(dict['AIMODEL'] || 'gemini-3.8-flash'),
    searchProvider: savedExt.searchProvider || 'None (AI Grounding Only)',
    searchEndpoint: savedExt.searchEndpoint || '',
    b2bDbProvider: savedExt.b2bDbProvider || 'None',
    b2bDbEndpoint: savedExt.b2bDbEndpoint || '',
    emailVerifier: String(dict['EMAILVERIFICATIONPROVIDER'] || 'ZeroBounce'),
    emailEndpoint: String(dict['EMAILVERIFICATIONENDPOINT'] || ''),
    emailSenderProvider: String(dict['EMAILSENDERPROVIDER'] || dict['DISPATCHMODE'] || 'Workspace Gmail (Drafts Only)'),
    emailSenderEndpoint: String(dict['EMAILSENDERENDPOINT'] || ''),
    senderName: String(dict['SENDERNAME'] || ''),
    senderTitle: String(dict['SENDERTITLE'] || ''),
    senderCompany: String(dict['SENDERCOMPANY'] || ''),
    senderEmail: String(dict['SENDEREMAIL'] || dict['SENDERMAILBOX'] || savedExt.senderEmail || ''),
    replyToEmail: String(dict['REPLYTOEMAIL'] || dict['REPLYTO'] || savedExt.replyToEmail || ''),
    emailCta: savedExt.emailCta || '',
    workflowMode: savedExt.workflowMode || 'Manual',
    aiCriticEnabled: savedExt.aiCriticEnabled === true || String(savedExt.aiCriticEnabled || '').trim().toLowerCase() === 'true'
  };

  const res = studioDirectSaveCampaignPipeline(payload);

  let ui;
  try {
    ui = SpreadsheetApp.getUi();
    ui.alert('Sync Complete: ' + res.message);
  } catch (e) {
    Logger.log('Sync Complete: ' + res.message);
  }
}

function syncActiveCampaignToPersonaMapperSettings() {
  executeMasterPersonaMapperSync();
}

function navigateToReviewQueueSheet() {
  const ss = getStudioSpreadsheet_();
  if (!ss) return { success: false, message: 'Spreadsheet not found.' };
  const queueSheet = ss.getSheetByName('Prospect Review Queue');
  if (!queueSheet) {
    return { success: false, message: 'Prospect Review Queue sheet not found.' };
  }
  ss.setActiveSheet(queueSheet);
  return { success: true, message: 'Switched to Prospect Review Queue.' };
}

/**
 * Shared headless spreadsheet audit builder (read-only when skipSheetMutations is true).
 */
function collectStudioSpreadsheetAuditReport_(ssOverride, options) {
  const ss = ssOverride || getStudioSpreadsheet_();
  if (!ss) {
    return { success: false, message: 'Spreadsheet not accessible.', reportText: 'Spreadsheet not accessible.' };
  }
  const opts = options || {};
  const skipMutations = Boolean(opts.skipSheetMutations);

  const activeId = getStudioActiveCampaignId_();
  const activeClient = activeId
    ? resolveCampaignClientName_(activeId, '', ss, { throwOnMismatch: false })
    : '';
  const hasResolvedOwner = Boolean(activeClient);

  if (!skipMutations) {
    if (typeof setupAgentSettingsTabDropdowns === 'function') {
      setupAgentSettingsTabDropdowns(ss, activeClient || 'Growth Target');
    }
    if (activeId && activeId !== 'No Active Campaign' && activeId !== 'Select Campaign') {
      try {
        updateDashboardForActiveCampaign(activeId);
      } catch (dashErr) {
        Logger.log('Dashboard refresh notice during audit: ' + dashErr.message);
      }
    }
  }

  const requiredTabs = [
    'Dashboard',
    'API_Usage_Log',
    'Campaigns',
    'Company Intelligence',
    'Persona Leads',
    'Persona Mapper Settings',
    'Prospect Review Queue',
    'Campaign Configuration',
    'Company Database',
    'Research Evidence',
    'Agent Settings',
    'Execution Logs',
    'Lists & Settings'
  ];

  const deliverabilityTabs = ['EmailEvents', 'Email Deliverability'];

  const present = [];
  const missing = [];
  const delivPresent = [];
  const delivMissing = [];

  requiredTabs.forEach(function(name) {
    if (name === 'Persona Mapper Settings') {
      if (findPersonaMapperSettingsSheet(ss)) present.push('Persona Mapper Settings');
      else missing.push('Persona Mapper Settings');
    } else {
      if (ss.getSheetByName(name)) present.push(name);
      else missing.push(name);
    }
  });

  deliverabilityTabs.forEach(function(name) {
    if (ss.getSheetByName(name)) delivPresent.push(name);
    else delivMissing.push(name);
  });

  let hourlySyncActive = false;
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'syncEmailDeliverabilityEvents') {
        hourlySyncActive = true;
        break;
      }
    }
  } catch (e) {}

  const scriptProps = PropertiesService.getScriptProperties().getProperties();
  const userProps = PropertiesService.getUserProperties().getProperties();
  const detectedLocalKeys = [];
  const detectedClientKeys = [];
  const securityWarnings = [];

  for (let k in scriptProps) {
    const uk = k.toUpperCase();
    if (!isStudioValidSecretValue_(scriptProps[k])) continue;
    if (uk.indexOf('CLIENT_') === 0) {
      detectedClientKeys.push(k);
    } else {
      if (uk.includes('OPENAI')) detectedLocalKeys.push('OpenAI (Script Properties)');
      if (uk.includes('GEMINI')) detectedLocalKeys.push('Gemini (Script Properties)');
    }
  }

  for (let k in userProps) {
    const uk = k.toUpperCase();
    if (!isStudioValidSecretValue_(userProps[k])) continue;
    if (uk.includes('API_KEY') || uk.includes('SECRET') || uk.includes('RELAY_URL')) {
      securityWarnings.push('UserProperties contains "' + k + '" (ignored at runtime — move to Script Properties).');
    }
  }

  const agentSheet = ss.getSheetByName('Agent Settings');
  if (agentSheet && agentSheet.getLastRow() > 1) {
    const data = agentSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      for (let j = 0; j < data[i].length; j++) {
        const val = String(data[i][j] || '').trim().toUpperCase();
        if (val === 'OPENAI_API_KEY' || val === 'GEMINI_API_KEY') {
          const keyVal = String(data[i][j + 1] !== undefined ? data[i][j + 1] : (data[i][2] || '')).trim();
          if (isStudioValidSecretValue_(keyVal)) {
            securityWarnings.push('Agent Settings row ' + (i + 1) + ' contains raw key for ' + val + ' (ignored at runtime — keep keys only in Script Properties).');
          }
        }
      }
    }
  }

  const savedExt = activeId ? readCampaignExtendedJson_(ss, activeId) : {};
  const activeSearchProv = String(savedExt.searchProvider || 'None (AI Grounding Only)').trim();
  const activeSearchEnd = String(savedExt.searchEndpoint || '').trim();
  const activeB2bProv = String(savedExt.b2bDbProvider || 'None').trim();
  const activeB2bEnd = String(savedExt.b2bDbEndpoint || '').trim();

  const activeClientIsLocal = hasResolvedOwner && isLocalAgencyClient_(activeClient);
  const activeClientIsExternal = hasResolvedOwner && !activeClientIsLocal;
  const searchStatusObj = resolveDashboardSearchStatus_(
    ss, activeId, activeClient, activeClientIsLocal, activeSearchProv, activeSearchEnd
  );
  const b2bStatusObj = resolveDashboardB2bStatus_(
    ss, activeId, activeClient, activeClientIsLocal, activeB2bProv, activeB2bEnd
  );

  function listConfiguredKeyNames(clientLabel, campaignContextId) {
    const keyProps = [
      'SERPER_API_KEY', 'SEARCHAPI_API_KEY', 'SERPAPI_API_KEY', 'CUSTOM_SEARCH_API_KEY',
      'APOLLO_API_KEY', 'HUNTER_API_KEY', 'PDL_API_KEY', 'CUSTOM_B2B_API_KEY'
    ];
    const found = [];
    keyProps.forEach(function(prop) {
      const ctx = campaignContextId
        ? { campaignId: campaignContextId, clientName: clientLabel }
        : { clientName: clientLabel };
      const info = resolveClientScopedSecret_(
        [prop],
        ctx,
        { throwOnMissing: false, spreadsheet: ss }
      );
      if (info.key) found.push(info.propertyUsed || prop);
    });
    return found;
  }

  const localEnrichKeys = listConfiguredKeyNames('Growth Target', '');
  const clientEnrichKeys = activeClientIsExternal ? listConfiguredKeyNames(activeClient, activeId) : [];

  let dispatchChannel = 'Workspace Gmail (Drafts Only)';
  const cfgSheet = ss.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const cfgData = cfgSheet.getDataRange().getValues();
    for (let r = 1; r < cfgData.length; r++) {
      const k = normalizeStudioKey(cfgData[r][0]);
      if ((k === 'EMAILSENDERPROVIDER' || k === 'DISPATCHMODE') && cfgData[r][1]) {
        dispatchChannel = String(cfgData[r][1]).trim();
        break;
      }
    }
  }

  const registeredClients = getRegisteredClientsList_(ss);
  const totalExpectedTabs = requiredTabs.length + deliverabilityTabs.length;
  const totalPresentTabs = present.length + delivPresent.length;

  let apiKeyInfo = 'Not Configured (Add key in Project Settings > Script Properties)';
  if (detectedLocalKeys.length > 0) {
    apiKeyInfo = 'Local Connected: ' + Array.from(new Set(detectedLocalKeys)).join(', ');
  }

  const ownerDisplay = activeId
    ? (hasResolvedOwner ? activeClient : '⚠️ UNRESOLVED (Set Department in Campaigns Col C)')
    : 'Standby (No Active Campaign)';

  let message = '📊 SPREADSHEET SYSTEM HEALTH CHECK:\n\n';
  message += '• Active Campaign: ' + (activeId || 'None (Standby)') + ' (Client / Owner: ' + ownerDisplay + ')\n';
  message += '• Registered Clients: ' + registeredClients.join(', ') + '\n';
  message += '• Project Tabs Verified: ' + totalPresentTabs + ' of ' + totalExpectedTabs + ' Tabs Active (' +
    present.length + '/' + requiredTabs.length + ' Core + ' + delivPresent.length + '/' + deliverabilityTabs.length + ' Deliverability)' +
    (missing.length === 0 && delivMissing.length === 0 ? ' ✅\n' : '\n');

  if (missing.length > 0) {
    message += '⚠️ Missing Core Tabs: ' + missing.join(', ') + '\n';
  }
  if (delivMissing.length > 0) {
    message += '⚠️ Missing Deliverability Tabs: ' + delivMissing.join(', ') + ' (run setupEmailDeliverabilityModule)\n';
  }
  if (missing.length === 0 && delivMissing.length === 0) {
    message += '✅ All 15 project tabs exist and match system schema.\n';
  }

  message += '• Hourly Deliverability Sync Trigger: ' + (hourlySyncActive ? 'Active ✅' : 'Not Installed (Enable from menu)') + '\n\n';

  message += '• Local Agency AI Status: ' + apiKeyInfo + '\n';
  message += '• Active Search API (' + searchStatusObj.display + '): ' + searchStatusObj.status + '\n';
  message += '• Active B2B Contact DB (' + b2bStatusObj.display + '): ' + b2bStatusObj.status + '\n';
  message += '• Local Search & B2B Keys Set: ' + (localEnrichKeys.length > 0 ? localEnrichKeys.join(', ') : 'None (Optional)') + '\n';
  if (activeClientIsExternal) {
    message += '• Active Client (' + activeClient + ') Search/B2B Keys: ' + (clientEnrichKeys.length > 0 ? clientEnrichKeys.join(', ') : 'None (Optional)') + '\n';
  }
  message += '• Client-Isolated Script Properties Detected: ' + detectedClientKeys.length + ' key(s)\n';
  message += '• Email Dispatch Channel: ' + dispatchChannel + '\n';
  message += '• Suppression Engine: Active (checking Lists & Settings)\n';
  message += '• Human Review Queue: Operational\n';

  if (securityWarnings.length > 0) {
    message += '\n⚠️ SECURITY / CONFIG WARNINGS:\n• ' + securityWarnings.join('\n• ') + '\n';
  }

  message += '\nYour workspace audit is complete.';

  return {
    success: missing.length === 0 && delivMissing.length === 0,
    activeCampaignId: activeId || '',
    activeClient: activeClient || '',
    hasResolvedOwner: hasResolvedOwner,
    registeredClients: registeredClients,
    totalExpectedTabs: totalExpectedTabs,
    totalPresentTabs: totalPresentTabs,
    presentCoreCount: present.length,
    expectedCoreCount: requiredTabs.length,
    presentDelivCount: delivPresent.length,
    expectedDelivCount: deliverabilityTabs.length,
    presentTabs: present.concat(delivPresent),
    missingTabs: missing.concat(delivMissing),
    hourlySyncActive: hourlySyncActive,
    localAiStatus: apiKeyInfo,
    activeSearch: searchStatusObj,
    activeB2b: b2bStatusObj,
    localEnrichKeys: localEnrichKeys,
    clientEnrichKeys: clientEnrichKeys,
    detectedClientKeysCount: detectedClientKeys.length,
    dispatchChannel: dispatchChannel,
    securityWarnings: securityWarnings,
    reportText: message
  };
}

/**
 * Headless Web App wrapper for Spreadsheet Setup & System Health Audit.
 */
function getStudioSpreadsheetAuditReport(skipSheetMutations) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  return collectStudioSpreadsheetAuditReport_(getStudioSpreadsheet_(), {
    skipSheetMutations: skipSheetMutations !== false
  });
}

function runStudioSpreadsheetAudit() {
  const ss = getStudioSpreadsheet_();
  if (!ss) {
    Logger.log('Spreadsheet not accessible.');
    return;
  }

  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  const report = collectStudioSpreadsheetAuditReport_(ss, { skipSheetMutations: false });

  if (ui) {
    ui.alert('Spreadsheet Setup Status', report.reportText, ui.ButtonSet.OK);
  } else {
    Logger.log(report.reportText);
  }
}

function showSetupStatus() {
  runStudioSpreadsheetAudit();
}

function approveSelectedCompanies() {
  updateSelectedCompanyStatus_('Qualified');
}

function disqualifySelectedCompanies() {
  updateSelectedCompanyStatus_('Disqualified');
}

/**
 * Normalizes Company Name identically to Agent 1/Agent 2 for cross-tab matching.
 */
function normalizeCompanySyncName_(rawName) {
  let clean = String(rawName || '').trim().toLowerCase();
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

/**
 * Resolves exact data-validation-compliant casing on a target cell.
 */
function resolveCompanyCellAllowedValue_(sheet, rowNum, colNum, preferredCandidates) {
  const candidates = Array.isArray(preferredCandidates) ? preferredCandidates : [preferredCandidates];
  const fallback = candidates[0] || '';
  if (!sheet || rowNum < 1 || colNum < 1) return fallback;

  try {
    const cell = sheet.getRange(rowNum, colNum);
    let rule = cell.getDataValidation();
    if (!rule && rowNum !== 2 && sheet.getLastRow() >= 2) {
      rule = sheet.getRange(2, colNum).getDataValidation();
    }
    if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      const allowed = rule.getCriteriaValues()[0];
      if (Array.isArray(allowed) && allowed.length > 0) {
        for (let i = 0; i < candidates.length; i++) {
          const candLow = String(candidates[i] || '').trim().toLowerCase();
          const matched = allowed.find(function(v) {
            return String(v || '').trim().toLowerCase() === candLow;
          });
          if (matched) return String(matched);
        }
      }
    }
  } catch (e) {}

  return fallback;
}

/**
 * Maps company review / operator triage statuses across
 * Company Database ("Status") and Company Intelligence ("Human Review Status"),
 * keeping Verification Status (evidence grounding) completely separate.
 */
function mapCompanyReviewState_(rawStatus) {
  const s = String(rawStatus || '').trim().toLowerCase();
  if (!s) return null;
  if (s === 'qualified' || s === 'approved' || s === 'accepted' || s === 'verified') {
    return {
      dbStatus: 'Qualified',
      humanStatus: 'Accepted'
    };
  }
  if (s === 'disqualified' || s === 'rejected') {
    return {
      dbStatus: 'Disqualified',
      humanStatus: 'Rejected'
    };
  }
  if (s === 'needs review' || s === 'needsreview' || s === 'pending' || s === 'unverified') {
    return {
      dbStatus: 'Needs Review',
      humanStatus: 'Pending'
    };
  }
  return null;
}

/**
 * Synchronizes company approval / disqualification / review statuses between
 * "Company Database" ("Status") and "Company Intelligence" ("Human Review Status"),
 * keeping "Verification Status" strictly separate (evidence check only).
 */
function syncCompanyStatusAcrossTabs_(ss, sourceSheetName, updates) {
  if (!ss || !Array.isArray(updates) || updates.length === 0) return 0;

  const targetSheetName = (sourceSheetName === 'Company Database')
    ? 'Company Intelligence'
    : 'Company Database';
  const targetSheet = ss.getSheetByName(targetSheetName);
  if (!targetSheet || targetSheet.getLastRow() < 2 || targetSheet.getLastColumn() < 1) return 0;

  const lastCol = targetSheet.getLastColumn();
  const headers = targetSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return normalizeStudioKey(h);
  });

  const campCol = headers.indexOf('CAMPAIGNID');
  const compIdCol = headers.indexOf('COMPANYID');
  const compNameCol = headers.indexOf('COMPANYNAME');
  const dbStatusCol = headers.indexOf('STATUS') >= 0 ? headers.indexOf('STATUS') : headers.indexOf('QUALIFICATIONRESULT');
  const intelHumanCol = headers.indexOf('HUMANREVIEWSTATUS');

  if (targetSheetName === 'Company Database' && dbStatusCol < 0) return 0;
  if (targetSheetName === 'Company Intelligence' && intelHumanCol < 0) return 0;

  const rows = targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, lastCol).getValues();
  let updatedCount = 0;

  for (let u = 0; u < updates.length; u++) {
    const upd = updates[u];
    const targetCid = String(upd.campaignId || '').trim().toLowerCase();
    const targetCompId = String(upd.companyId || '').trim().toLowerCase();
    const targetCompName = normalizeCompanySyncName_(upd.companyName || '');
    if (!targetCompId && !targetCompName) continue;

    for (let r = 0; r < rows.length; r++) {
      const rCid = campCol >= 0 ? String(rows[r][campCol] || '').trim().toLowerCase() : '';
      if (targetCid && rCid && rCid !== targetCid) continue;

      const rCompId = compIdCol >= 0 ? String(rows[r][compIdCol] || '').trim().toLowerCase() : '';
      const rCompName = compNameCol >= 0 ? normalizeCompanySyncName_(rows[r][compNameCol] || '') : '';

      const idMatched = Boolean(targetCompId && rCompId && rCompId === targetCompId);
      const nameMatched = Boolean(targetCompName && rCompName && rCompName === targetCompName);
      if (!idMatched && !nameMatched) continue;

      const rowNum = r + 2;
      let rowChanged = false;

      const syncLane = upd.dbStatus === 'Qualified' ? 'green' : (upd.dbStatus === 'Disqualified' ? 'red' : 'yellow');

      if (targetSheetName === 'Company Database') {
        if (upd.dbStatus) {
          const targetDbVal = resolveCompanyCellAllowedValue_(targetSheet, rowNum, dbStatusCol + 1, [upd.dbStatus]);
          if (String(rows[r][dbStatusCol] || '').trim() !== targetDbVal) {
            targetSheet.getRange(rowNum, dbStatusCol + 1).setValue(targetDbVal);
            rows[r][dbStatusCol] = targetDbVal;
            rowChanged = true;
          }
          if (typeof applyAutoTriageCellColor_ === 'function') {
            applyAutoTriageCellColor_(targetSheet, rowNum, [dbStatusCol + 1], syncLane);
          }
        }
      } else {
        if (intelHumanCol >= 0 && upd.humanStatus) {
          const targetHumanVal = resolveCompanyCellAllowedValue_(targetSheet, rowNum, intelHumanCol + 1, [upd.humanStatus]);
          if (String(rows[r][intelHumanCol] || '').trim() !== targetHumanVal) {
            targetSheet.getRange(rowNum, intelHumanCol + 1).setValue(targetHumanVal);
            rows[r][intelHumanCol] = targetHumanVal;
            rowChanged = true;
          }
          if (typeof applyAutoTriageCellColor_ === 'function') {
            applyAutoTriageCellColor_(targetSheet, rowNum, [intelHumanCol + 1], syncLane);
          }
        }
      }

      if (rowChanged) updatedCount++;
    }
  }

  return updatedCount;
}

/**
 * Approves or disqualifies ALL selected visible company rows in either
 * "Company Database" or "Company Intelligence", keeping "Verification Status" separate.
 */
/**
 * Headless ID-based Company Triage for Growth Signal Web App (Option 2A bi-directional sync).
 * Updates "Company Intelligence" (Human Review Status) & syncs "Company Database" (Status),
 * keeping "Verification Status" strictly separate.
 */
function triageCompaniesByIds(campaignId, companyIds, targetStateInput) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }

  const mappedState = mapCompanyReviewState_(targetStateInput);
  if (!mappedState) {
    throw new Error('Invalid company triage target state: "' + String(targetStateInput || '') + '".');
  }

  const ss = getStudioSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required for company triage.');

  const runnableState = assertCampaignRunnable_(ss, cid, {
    allowDraft: true,
    actionLabel: 'Company Triage'
  });

  const rawIds = Array.isArray(companyIds) ? companyIds : [companyIds];
  const wantedIds = [];
  const wantedSet = {};
  rawIds.forEach(function(item) {
    const clean = String(item || '').trim().toLowerCase();
    if (clean && !wantedSet[clean]) {
      wantedSet[clean] = true;
      wantedIds.push(clean);
    }
  });
  if (wantedIds.length === 0) {
    return { success: false, updatedCount: 0, message: 'No Company IDs provided.' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Spreadsheet is busy with another operation. Please retry shortly.');
  }

  try {
    const intelSheet = ss.getSheetByName('Company Intelligence');
    const dbSheet = ss.getSheetByName('Company Database');
    const cidLow = cid.toLowerCase();
    const cLane = mappedState.dbStatus === 'Qualified' ? 'green' : (mappedState.dbStatus === 'Disqualified' ? 'red' : 'yellow');
    const syncToDbUpdates = [];
    const matchedIds = {};
    let intelUpdatedCount = 0;
    let dbDirectUpdatedCount = 0;

    if (intelSheet && intelSheet.getLastRow() > 1 && intelSheet.getLastColumn() >= 4) {
      const lastCol = intelSheet.getLastColumn();
      const headers = intelSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
        return normalizeStudioKey(h);
      });
      const campCol = headers.indexOf('CAMPAIGNID');
      const compIdCol = headers.indexOf('COMPANYID');
      const compNameCol = headers.indexOf('COMPANYNAME');
      const humanCol = headers.indexOf('HUMANREVIEWSTATUS');

      if (campCol >= 0 && compIdCol >= 0 && humanCol >= 0) {
        const rows = intelSheet.getRange(2, 1, intelSheet.getLastRow() - 1, lastCol).getValues();
        for (let r = 0; r < rows.length; r++) {
          if (String(rows[r][campCol] || '').trim().toLowerCase() !== cidLow) continue;
          const compId = String(rows[r][compIdCol] || '').trim();
          const compIdLow = compId.toLowerCase();
          const compName = compNameCol >= 0 ? String(rows[r][compNameCol] || '').trim() : '';
          const rowKey = 'row-' + (r + 2);
          if (!wantedSet[compIdLow] && !wantedSet[rowKey]) continue;

          const rowNum = r + 2;
          const hVal = resolveCompanyCellAllowedValue_(intelSheet, rowNum, humanCol + 1, [mappedState.humanStatus]);
          intelSheet.getRange(rowNum, humanCol + 1).setValue(hVal);
          if (typeof applyAutoTriageCellColor_ === 'function') {
            applyAutoTriageCellColor_(intelSheet, rowNum, [humanCol + 1], cLane);
          }

          matchedIds[compIdLow || rowKey] = true;
          intelUpdatedCount++;
          syncToDbUpdates.push({
            campaignId: cid,
            companyId: compId,
            companyName: compName,
            dbStatus: mappedState.dbStatus,
            humanStatus: mappedState.humanStatus
          });
        }
      }
    }

    let partnerCount = 0;
    if (syncToDbUpdates.length > 0) {
      partnerCount = syncCompanyStatusAcrossTabs_(ss, 'Company Intelligence', syncToDbUpdates);
    }

    // Fallback: if any requested Company ID exists only in Company Database (not in Company Intelligence)
    const remainingIds = wantedIds.filter(function(id) { return !matchedIds[id]; });
    if (remainingIds.length > 0 && dbSheet && dbSheet.getLastRow() > 1) {
      const remSet = {};
      remainingIds.forEach(function(id) { remSet[id] = true; });
      const dbLastCol = dbSheet.getLastColumn();
      const dbHeaders = dbSheet.getRange(1, 1, 1, dbLastCol).getDisplayValues()[0].map(function(h) {
        return normalizeStudioKey(h);
      });
      const dbCampCol = dbHeaders.indexOf('CAMPAIGNID');
      const dbIdCol = dbHeaders.indexOf('COMPANYID');
      const dbNameCol = dbHeaders.indexOf('COMPANYNAME');
      const dbStatusCol = dbHeaders.indexOf('STATUS') >= 0 ? dbHeaders.indexOf('STATUS') : dbHeaders.indexOf('QUALIFICATIONRESULT');

      if (dbCampCol >= 0 && dbIdCol >= 0 && dbStatusCol >= 0) {
        const dbRows = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, dbLastCol).getValues();
        for (let r = 0; r < dbRows.length; r++) {
          if (String(dbRows[r][dbCampCol] || '').trim().toLowerCase() !== cidLow) continue;
          const dId = String(dbRows[r][dbIdCol] || '').trim();
          if (!remSet[dId.toLowerCase()]) continue;
          const rowNum = r + 2;
          const dbVal = resolveCompanyCellAllowedValue_(dbSheet, rowNum, dbStatusCol + 1, [mappedState.dbStatus]);
          dbSheet.getRange(rowNum, dbStatusCol + 1).setValue(dbVal);
          if (typeof applyAutoTriageCellColor_ === 'function') {
            applyAutoTriageCellColor_(dbSheet, rowNum, [dbStatusCol + 1], cLane);
          }
          matchedIds[dId.toLowerCase()] = true;
          dbDirectUpdatedCount++;
          syncToDbUpdates.push({
            campaignId: cid,
            companyId: dId,
            companyName: dbNameCol >= 0 ? String(dbRows[r][dbNameCol] || '').trim() : '',
            dbStatus: mappedState.dbStatus,
            humanStatus: mappedState.humanStatus
          });
        }
      }
    }

    const totalUpdated = intelUpdatedCount + dbDirectUpdatedCount;
    const missingIds = wantedIds.filter(function(id) { return !matchedIds[id]; });

    if (totalUpdated > 0) {
      const activeCampId = getStudioActiveCampaignId_();
      if (activeCampId && activeCampId.toLowerCase() === cidLow) {
        try {
          updateDashboardForActiveCampaign(activeCampId);
        } catch (dashErr) {
          Logger.log('Dashboard refresh notice after headless company triage: ' + dashErr.message);
        }
      }
      SpreadsheetApp.flush();

      const label = mappedState.dbStatus === 'Qualified'
        ? 'Qualified / Accepted'
        : (mappedState.dbStatus === 'Disqualified' ? 'Disqualified / Rejected' : 'Needs Review / Pending');

      if (typeof appendExecutionLogRow_ === 'function') {
        const reviewerEmail = getSafeReviewerEmail_();
        const sampleCos = syncToDbUpdates.slice(0, 4).map(function(u) {
          return u.companyName || u.companyId;
        }).filter(Boolean).join(', ');
        appendExecutionLogRow_(
          ss,
          cid,
          'MANUAL_COMPANY_TRIAGE',
          label,
          'SUCCESS',
          '[' + runnableState.clientName + '] Reviewer: ' + reviewerEmail +
            ' | Source: Growth Signal Web App | Marked ' + totalUpdated + ' company(s) as ' + label +
            (sampleCos ? (' (' + sampleCos + (syncToDbUpdates.length > 4 ? ', ...' : '') + ')') : '') +
            ' | Synced ' + partnerCount + ' row(s) in Company Database'
        );
      }

      return {
        success: true,
        campaignId: cid,
        updatedCount: totalUpdated,
        syncedPartnerCount: partnerCount,
        missingIds: missingIds,
        dbStatus: mappedState.dbStatus,
        humanStatus: mappedState.humanStatus,
        message: 'Updated ' + totalUpdated + ' company record(s) to ' + label + ' (synced ' + partnerCount + ' row(s) in Company Database).'
      };
    }

    return {
      success: false,
      campaignId: cid,
      updatedCount: 0,
      syncedPartnerCount: 0,
      missingIds: missingIds,
      message: 'No matching company records found in campaign "' + cid + '".'
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function updateSelectedCompanyStatus_(targetStateInput) {
  const mappedState = mapCompanyReviewState_(targetStateInput);
  if (!mappedState) return;

  const ss = getStudioSpreadsheet_();
  if (!ss) return;

  const sheet = ss.getActiveSheet ? ss.getActiveSheet() : null;
  const sheetName = sheet ? sheet.getName() : '';
  if (sheetName !== 'Company Database' && sheetName !== 'Company Intelligence') {
    const msg = 'Please switch to the "Company Database" or "Company Intelligence" tab and select one or more visible company rows.';
    try {
      SpreadsheetApp.getUi().alert(msg);
    } catch (e) {
      Logger.log(msg);
    }
    return;
  }

  const lastDataRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastDataRow <= 1 || lastCol < 1) {
    const emptyMsg = 'No company rows found in "' + sheetName + '".';
    try {
      SpreadsheetApp.getUi().alert(emptyMsg);
    } catch (e) {
      Logger.log(emptyMsg);
    }
    return;
  }

  let ranges = [];
  try {
    const rangeList = sheet.getActiveRangeList ? sheet.getActiveRangeList() : null;
    if (rangeList) ranges = rangeList.getRanges() || [];
  } catch (e) {}
  if (!ranges || ranges.length === 0) {
    try {
      const singleRange = sheet.getActiveRange ? sheet.getActiveRange() : null;
      if (singleRange) ranges = [singleRange];
    } catch (e) {}
  }
  if (!ranges || ranges.length === 0) {
    try {
      const activeCell = sheet.getActiveCell ? sheet.getActiveCell() : null;
      if (activeCell) ranges = [activeCell];
    } catch (e) {}
  }

  const allRows = sheet.getRange(2, 1, lastDataRow - 1, lastCol).getValues();
  const rowSet = {};

  for (let i = 0; i < ranges.length; i++) {
    const rng = ranges[i];
    if (!rng) continue;
    const startRow = Math.max(2, rng.getRow());
    const endRow = Math.min(lastDataRow, rng.getRow() + rng.getNumRows() - 1);

    for (let r = startRow; r <= endRow; r++) {
      if (rowSet[r]) continue;
      let isHidden = false;
      try {
        if ((typeof sheet.isRowHiddenByFilter === 'function' && sheet.isRowHiddenByFilter(r)) ||
            (typeof sheet.isRowHiddenByUser === 'function' && sheet.isRowHiddenByUser(r))) {
          isHidden = true;
        }
      } catch (e) {}
      if (isHidden) continue;

      const rowPreview = (allRows[r - 2] || []).slice(0, Math.min(lastCol, 12));
      const hasData = rowPreview.some(function(cell) {
        return cell !== '' && cell !== null && cell !== undefined;
      });
      if (hasData) rowSet[r] = true;
    }
  }

  const targetRows = Object.keys(rowSet).map(Number).sort(function(a, b) { return a - b; });
  if (targetRows.length === 0) {
    const selMsg = 'Please select one or more visible company rows (row 2 or below) in "' + sheetName + '".';
    try {
      SpreadsheetApp.getUi().alert(selMsg);
    } catch (e) {
      Logger.log(selMsg);
    }
    return;
  }

  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const normHeaders = headers.map(function(h) { return normalizeStudioKey(h); });

  function resolveCompCol(headerNames, fallbackCol) {
    const candidates = Array.isArray(headerNames) ? headerNames : [headerNames];
    for (let c = 0; c < candidates.length; c++) {
      const idx = headers.indexOf(candidates[c]);
      if (idx >= 0) return idx + 1;
    }
    for (let c = 0; c < candidates.length; c++) {
      const normIdx = normHeaders.indexOf(normalizeStudioKey(candidates[c]));
      if (normIdx >= 0) return normIdx + 1;
    }
    return fallbackCol;
  }

  const campIdCol = resolveCompCol(['Campaign ID'], 1);
  const compIdCol = resolveCompCol(['Company ID'], sheetName === 'Company Database' ? 1 : 3);
  const compNameCol = resolveCompCol(['Company Name'], sheetName === 'Company Database' ? 2 : 4);
  const dbStatusCol = resolveCompCol(['Status', 'Qualification Result'], sheetName === 'Company Database' ? 9 : 0);
  const intelHumanCol = resolveCompCol(['Human Review Status'], sheetName === 'Company Intelligence' ? 14 : 0);

  if (sheetName === 'Company Database' && dbStatusCol <= 0) {
    throw new Error('Could not locate "Status" column in Company Database.');
  }
  if (sheetName === 'Company Intelligence' && intelHumanCol <= 0) {
    throw new Error('Could not locate "Human Review Status" column in Company Intelligence.');
  }

  const syncUpdates = [];
  const touchedCampaigns = {};

  targetRows.forEach(function(rowNum) {
    const rowData = allRows[rowNum - 2] || [];
    const cid = campIdCol > 0 ? String(rowData[campIdCol - 1] || '').trim() : '';
    const compId = compIdCol > 0 ? String(rowData[compIdCol - 1] || '').trim() : '';
    const compName = compNameCol > 0 ? String(rowData[compNameCol - 1] || '').trim() : '';
    if (cid) touchedCampaigns[cid] = true;

    const cLane = mappedState.dbStatus === 'Qualified' ? 'green' : (mappedState.dbStatus === 'Disqualified' ? 'red' : 'yellow');
    if (sheetName === 'Company Database') {
      const dbVal = resolveCompanyCellAllowedValue_(sheet, rowNum, dbStatusCol, [mappedState.dbStatus]);
      sheet.getRange(rowNum, dbStatusCol).setValue(dbVal);
      if (typeof applyAutoTriageCellColor_ === 'function') {
        applyAutoTriageCellColor_(sheet, rowNum, [dbStatusCol], cLane);
      }
    } else {
      const hVal = resolveCompanyCellAllowedValue_(sheet, rowNum, intelHumanCol, [mappedState.humanStatus]);
      sheet.getRange(rowNum, intelHumanCol).setValue(hVal);
      if (typeof applyAutoTriageCellColor_ === 'function') {
        applyAutoTriageCellColor_(sheet, rowNum, [intelHumanCol], cLane);
      }
    }

    syncUpdates.push({
      campaignId: cid,
      companyId: compId,
      companyName: compName,
      dbStatus: mappedState.dbStatus,
      humanStatus: mappedState.humanStatus
    });
  });

  const partnerSheetName = (sheetName === 'Company Database') ? 'Company Intelligence' : 'Company Database';
  const partnerCount = syncCompanyStatusAcrossTabs_(ss, sheetName, syncUpdates);

  const activeCampId = getStudioActiveCampaignId_();
  if (activeCampId && touchedCampaigns[activeCampId]) {
    try {
      updateDashboardForActiveCampaign(activeCampId);
    } catch (dashErr) {
      Logger.log('Dashboard refresh notice after company triage: ' + dashErr.message);
    }
  }

  SpreadsheetApp.flush();

  const label = mappedState.dbStatus === 'Qualified'
    ? 'Qualified / Accepted'
    : 'Disqualified / Rejected';
  if (typeof appendExecutionLogRow_ === 'function') {
    const reviewerEmail = getSafeReviewerEmail_();
    const campForLog = Object.keys(touchedCampaigns)[0] || activeCampId || 'UNSPECIFIED';
    const sampleCos = syncUpdates.slice(0, 4).map(function(u) {
      return u.companyName || u.companyId;
    }).filter(Boolean).join(', ');
    const auditDetails = 'Reviewer: ' + reviewerEmail +
      ' | Tab: ' + sheetName +
      ' | Marked ' + targetRows.length + ' company row(s) as ' + label +
      (sampleCos ? (' (' + sampleCos + (syncUpdates.length > 4 ? ', ...' : '') + ')') : '') +
      ' | Synced ' + partnerCount + ' row(s) in ' + partnerSheetName;
    appendExecutionLogRow_(ss, campForLog, 'MANUAL_COMPANY_TRIAGE', label, 'SUCCESS', auditDetails);
  }
  const rowLabel = targetRows.length <= 6
    ? targetRows.join(', ')
    : (targetRows.slice(0, 4).join(', ') + '...');
  const toastMsg = (targetRows.length === 1
    ? ('Row ' + targetRows[0] + ' marked: ' + label)
    : ('Updated ' + targetRows.length + ' company rows (' + rowLabel + ') to: ' + label)) +
    ' (synced ' + partnerCount + ' matching row(s) in ' + partnerSheetName + ')';
  safeStudioToast_(ss, toastMsg, 'Company Status Updated', 5);
}

function approveSelectedProspect() {
  updateSelectedProspectStatus('Approved');
}

function markSelectedProspectNeedsEditing() {
  updateSelectedProspectStatus('Needs Review');
}

function rejectSelectedProspect() {
  updateSelectedProspectStatus('Rejected');
}

/**
 * Loads active suppression rules from "Lists & Settings" (supporting Col D Client Scope
 * where blank or "Global" applies everywhere and client-specific scopes apply only to that client).
 */
function getApprovalSuppressionRules_(ss) {
  const rules = { domains: {}, emails: {} };
  if (!ss) return rules;
  const listsSheet = ss.getSheetByName('Lists & Settings');
  if (!listsSheet || listsSheet.getLastRow() <= 1) return rules;

  const colCount = Math.min(4, listsSheet.getLastColumn());
  const data = listsSheet.getRange(1, 1, listsSheet.getLastRow(), colCount).getValues();
  for (let i = 1; i < data.length; i++) {
    const listName = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim().toLowerCase();
    const status = String(data[i][2] || '').trim().toLowerCase();
    const rawScope = colCount >= 4 ? String(data[i][3] || '').trim() : '';
    const scope = (!rawScope || rawScope.toLowerCase() === 'global') ? 'GLOBAL' : rawScope;

    const isActive = (status === 'active' || status === 'true' || status === '');
    const isSuppression = (
      listName.indexOf('suppression') >= 0 ||
      listName.indexOf('blacklist') >= 0 ||
      listName.indexOf('opt-out') >= 0 ||
      listName.indexOf('opt out') >= 0 ||
      listName.indexOf('unsubscribe') >= 0 ||
      listName.indexOf('competitor') >= 0
    );
    if (isActive && isSuppression && val) {
      if (val.indexOf('@') >= 0) {
        if (!rules.emails[val]) rules.emails[val] = [];
        rules.emails[val].push(scope);
      } else {
        const cleanDom = val.replace(/^@/, '');
        if (!rules.domains[cleanDom]) rules.domains[cleanDom] = [];
        rules.domains[cleanDom].push(scope);
      }
    }
  }
  return rules;
}

function matchesApprovalSuppressionScope_(scopesList, rowClientName) {
  if (!Array.isArray(scopesList) || scopesList.length === 0) return false;
  for (let i = 0; i < scopesList.length; i++) {
    const sc = scopesList[i];
    if (sc === 'GLOBAL') return true;
    if (rowClientName && clientNamesMatch_(sc, rowClientName)) return true;
  }
  return false;
}

/**
 * Checks whether a "Prospect Review Queue" row is suppressed, invalid, or unverified and
 * must be blocked from manual approval.
 */
function getProspectApprovalBlockReason_(row, colMap, suppressionRules, rowClientName) {
  const email = colMap.email > 0 ? String(row[colMap.email - 1] || '').trim() : '';
  const emailLow = email.toLowerCase();
  const emailDomain = emailLow.indexOf('@') >= 0 ? emailLow.split('@')[1] : '';
  const emailVerif = colMap.emailVerif > 0 ? String(row[colMap.emailVerif - 1] || '').trim().toLowerCase() : '';
  const compStatus = colMap.compliance > 0 ? String(row[colMap.compliance - 1] || '').trim() : '';
  const compLow = compStatus.toLowerCase();
  const suppCheck = colMap.suppression > 0 ? String(row[colMap.suppression - 1] || '').trim() : '';
  const suppLow = suppCheck.toLowerCase();
  const approvalStatus = colMap.approvalStatus > 0 ? String(row[colMap.approvalStatus - 1] || '').trim() : '';
  const approvalLow = approvalStatus.toLowerCase();
  const sendStatus = colMap.sendStatus > 0 ? String(row[colMap.sendStatus - 1] || '').trim() : '';
  const sendLow = sendStatus.toLowerCase();

  if (compLow.indexOf('failed') >= 0 || compLow.indexOf('suppressed') >= 0 || compLow.indexOf('blocked') >= 0) {
    return 'Compliance Status is "' + compStatus + '"';
  }
  if (suppLow.indexOf('blocked') >= 0) {
    return 'Suppression Check is "' + suppCheck + '"';
  }
  if (sendLow === 'suppressed - not sent') {
    return 'Send Status is "Suppressed - Not Sent"';
  }
  if (approvalLow.indexOf('suppression') >= 0) {
    return 'Human Approval Status is "' + approvalStatus + '"';
  }
  if (emailVerif === 'invalid') {
    return 'Email Verification Status is "invalid"';
  }
  if (!emailVerif || emailVerif === 'unverified') {
    return 'Email Verification Status is "' + (emailVerif || 'blank') + '" (verify email first via "Verify Selected Prospect Emails")';
  }
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailLow)) {
    return email ? ('Invalid Business Email syntax ("' + email + '")') : 'Missing Business Email';
  }

  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  for (let p = 0; p < rolePrefixes.length; p++) {
    if (emailLow.indexOf(rolePrefixes[p]) === 0) {
      return 'Role-based email address ("' + email + '")';
    }
  }

  if (suppressionRules && suppressionRules.emails &&
      matchesApprovalSuppressionScope_(suppressionRules.emails[emailLow], rowClientName)) {
    return 'Email "' + email + '" is on active suppression list in Lists & Settings';
  }
  if (emailDomain && suppressionRules && suppressionRules.domains &&
      matchesApprovalSuppressionScope_(suppressionRules.domains[emailDomain], rowClientName)) {
    return 'Domain "' + emailDomain + '" is on active suppression list in Lists & Settings';
  }

  return '';
}

/**
 * Normalizes LinkedIn URLs / Persona IDs for reliable matching across tabs.
 */
function normalizePersonaSyncId_(rawVal) {
  let clean = String(rawVal || '').trim().toLowerCase();
  if (!clean) return '';
  if (clean.indexOf('linkedin.com') >= 0) {
    clean = clean.replace(/^https?:\/\//i, '');
    clean = clean.replace(/^[a-z0-9-]+\.linkedin\.com\//i, 'linkedin.com/');
    clean = clean.split('?')[0].split('#')[0].replace(/\/+$/, '');
  }
  return clean;
}

/**
 * Syncs "Review Status" updates from "Prospect Review Queue" back into "Persona Leads" (Col S).
 */
function syncQueueReviewStatusToPersonaLeads_(ss, updates) {
  if (!ss || !Array.isArray(updates) || updates.length === 0) return 0;

  const allowedStatuses = {
    'Ready for Outreach': true,
    'Needs Review': true,
    'Approved': true,
    'Rejected': true
  };

  const pSheet = ss.getSheetByName('Persona Leads');
  if (!pSheet || pSheet.getLastRow() < 2 || pSheet.getLastColumn() < 1) return 0;

  const lastCol = pSheet.getLastColumn();
  const headers = pSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return normalizeStudioKey(h);
  });

  const campCol = headers.indexOf('CAMPAIGNID');
  const compIdCol = headers.indexOf('COMPANYID');
  const compNameCol = headers.indexOf('COMPANYNAME');
  const personaIdCol = headers.indexOf('PERSONAID');
  const linkedinCol = headers.indexOf('LINKEDINURL');
  const nameCol = headers.indexOf('NAME') >= 0 ? headers.indexOf('NAME') : headers.indexOf('PERSONANAME');
  const emailCol = headers.indexOf('BUSINESSEMAIL') >= 0 ? headers.indexOf('BUSINESSEMAIL') : headers.indexOf('EMAIL');
  const reviewCol = headers.indexOf('REVIEWSTATUS');

  if (campCol < 0 || reviewCol < 0) return 0;

  const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, lastCol).getValues();
  let updatedCount = 0;

  for (let u = 0; u < updates.length; u++) {
    const upd = updates[u];
    const targetStatus = String(upd.reviewStatus || '').trim();
    if (!allowedStatuses[targetStatus]) continue;

    const targetCid = String(upd.campaignId || '').trim().toLowerCase();
    const targetPid = normalizePersonaSyncId_(upd.personaId);
    const targetEmail = String(upd.email || '').trim().toLowerCase();
    const targetName = String(upd.name || '').trim().toLowerCase().replace(/\s+/g, ' ');
    const targetCompId = String(upd.companyId || '').trim().toLowerCase();
    const targetCompName = String(upd.companyName || '').trim().toLowerCase();

    for (let r = 0; r < rows.length; r++) {
      const rCid = String(rows[r][campCol] || '').trim().toLowerCase();
      if (targetCid && rCid !== targetCid) continue;

      const rPid = personaIdCol >= 0 ? normalizePersonaSyncId_(rows[r][personaIdCol]) : '';
      const rLi = linkedinCol >= 0 ? normalizePersonaSyncId_(rows[r][linkedinCol]) : '';
      const rEmail = emailCol >= 0 ? String(rows[r][emailCol] || '').trim().toLowerCase() : '';
      const rName = nameCol >= 0 ? String(rows[r][nameCol] || '').trim().toLowerCase().replace(/\s+/g, ' ') : '';
      const rCompId = compIdCol >= 0 ? String(rows[r][compIdCol] || '').trim().toLowerCase() : '';
      const rCompName = compNameCol >= 0 ? String(rows[r][compNameCol] || '').trim().toLowerCase() : '';

      const pidMatched = Boolean(targetPid && ((rPid && rPid === targetPid) || (rLi && rLi === targetPid)));
      const emailMatched = Boolean(targetEmail && rEmail && rEmail === targetEmail);
      const companyMatched = (!targetCompId && !targetCompName) ||
        (targetCompId && rCompId && rCompId === targetCompId) ||
        (targetCompName && rCompName && rCompName === targetCompName);
      const nameMatched = Boolean(targetName && rName && rName === targetName && companyMatched);

      if (!pidMatched && !emailMatched && !nameMatched) continue;

      if (String(rows[r][reviewCol] || '').trim() !== targetStatus) {
        pSheet.getRange(r + 2, reviewCol + 1).setValue(targetStatus);
        rows[r][reviewCol] = targetStatus;
        updatedCount++;
      }
    }
  }

  return updatedCount;
}

/**
 * Updates Review Status, Human Approval Status, Reviewer metadata, and Queue Status
 * across ALL selected visible prospect rows in "Prospect Review Queue",
 * blocks invalid/suppressed/unverified approvals, confirms catch-all/risky approvals,
 * and syncs Review Status back to "Persona Leads".
 */
/**
 * Headless ID-based Prospect Triage for Growth Signal Web App.
 * Enforces getProspectApprovalBlockReason_(), syncs Review Status -> Persona Leads Col S,
 * logs MANUAL_PROSPECT_TRIAGE, and returns requiresConfirmation when catch-all/risky rows
 * are included with allowCatchAll === undefined.
 */
function triageProspectsByIds(campaignId, prospectIds, targetStatusText, allowCatchAll) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }

  const allowedTargets = { 'Approved': true, 'Needs Review': true, 'Rejected': true };
  const statusText = String(targetStatusText || '').trim();
  if (!allowedTargets[statusText]) {
    throw new Error('Invalid prospect review status: "' + statusText + '".');
  }

  const ss = getStudioSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required for prospect triage.');

  const runnableState = assertCampaignRunnable_(ss, cid, {
    allowDraft: true,
    actionLabel: 'Prospect Triage'
  });

  const rawIds = Array.isArray(prospectIds) ? prospectIds : [prospectIds];
  const wantedSet = {};
  const wantedList = [];
  rawIds.forEach(function(item) {
    const clean = String(item || '').trim().toLowerCase();
    if (clean && !wantedSet[clean]) {
      wantedSet[clean] = true;
      wantedList.push(clean);
    }
  });
  if (wantedList.length === 0) {
    return { success: false, updatedCount: 0, skippedCount: 0, message: 'No prospect IDs provided.' };
  }

  const sheet = ss.getSheetByName('Prospect Review Queue');
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getLastColumn() < 1) {
    return { success: false, updatedCount: 0, skippedCount: 0, message: 'No prospect rows found in Prospect Review Queue.' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Spreadsheet is busy with another operation. Please retry shortly.');
  }

  try {
    const lastDataRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const allRows = sheet.getRange(2, 1, lastDataRow - 1, lastCol).getValues();
    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim();
    });
    const normHeaders = headers.map(function(h) { return normalizeStudioKey(h); });

    function resolveCol(headerNames, fallbackCol) {
      const candidates = Array.isArray(headerNames) ? headerNames : [headerNames];
      for (let c = 0; c < candidates.length; c++) {
        const idx = headers.indexOf(candidates[c]);
        if (idx >= 0) return idx + 1;
      }
      for (let c = 0; c < candidates.length; c++) {
        const normIdx = normHeaders.indexOf(normalizeStudioKey(candidates[c]));
        if (normIdx >= 0) return normIdx + 1;
      }
      return fallbackCol;
    }

    const campIdCol = resolveCol(['Campaign ID'], 1);
    const compIdCol = resolveCol(['Company ID'], 3);
    const compNameCol = resolveCol(['Company Name'], 4);
    const personaIdCol = resolveCol(['Persona ID'], 5);
    const nameCol = resolveCol(['Name', 'Persona Name'], 6);
    const emailCol = resolveCol(['Business Email', 'Email'], 8);

    const reviewStatusCol = resolveCol(['Review Status'], 18);
    const reviewerCol = resolveCol(['Reviewer'], 19);
    const reviewedAtCol = resolveCol(['Reviewed At'], 21);
    const approvalStatusCol = resolveCol(['Human Approval Status'], 22);
    const approvedByCol = resolveCol(['Approved By'], 23);
    const approvedAtCol = resolveCol(['Approved At'], 24);
    const queueStatusCol = resolveCol(['Queue Status'], 41);

    const guardColMap = {
      email: emailCol,
      emailVerif: resolveCol(['Email Verification Status'], 0),
      sendStatus: resolveCol(['Send Status'], 25),
      approvalStatus: approvalStatusCol,
      compliance: resolveCol(['Compliance Status'], 42),
      suppression: resolveCol(['Suppression Check'], 43)
    };

    const cidLow = cid.toLowerCase();
    const targetRows = [];
    for (let r = 0; r < allRows.length; r++) {
      const row = allRows[r];
      if (String(row[campIdCol - 1] || '').trim().toLowerCase() !== cidLow) continue;

      const rowNum = r + 2;
      const pIdRaw = personaIdCol > 0 ? String(row[personaIdCol - 1] || '').trim().toLowerCase() : '';
      const pIdNorm = pIdRaw ? normalizePersonaSyncId_(pIdRaw) : '';
      const emailLow = emailCol > 0 ? String(row[emailCol - 1] || '').trim().toLowerCase() : '';
      const rowKey = 'row-' + rowNum;

      if (wantedSet[rowKey] || (pIdRaw && wantedSet[pIdRaw]) || (pIdNorm && wantedSet[pIdNorm]) || (emailLow && wantedSet[emailLow])) {
        targetRows.push(rowNum);
      }
    }

    if (targetRows.length === 0) {
      return { success: false, updatedCount: 0, skippedCount: 0, message: 'No matching prospect rows found in campaign "' + cid + '".' };
    }

    const isApproving = (statusText === 'Approved');
    const suppressionRules = isApproving ? getApprovalSuppressionRules_(ss) : null;
    const eligibleRows = [];
    const catchAllRows = [];
    const skippedDetails = [];

    targetRows.forEach(function(rowNum) {
      const rowData = allRows[rowNum - 2] || [];
      if (isApproving) {
        const blockReason = getProspectApprovalBlockReason_(rowData, guardColMap, suppressionRules, runnableState.clientName);
        if (blockReason) {
          const emailVal = guardColMap.email > 0 ? String(rowData[guardColMap.email - 1] || '').trim() : '';
          skippedDetails.push('Row ' + rowNum + (emailVal ? (' (' + emailVal + ')') : '') + ': ' + blockReason);
          return;
        }

        const verifLow = guardColMap.emailVerif > 0 ? String(rowData[guardColMap.emailVerif - 1] || '').trim().toLowerCase() : '';
        if (verifLow === 'catch-all' || verifLow === 'risky') {
          const emailVal = guardColMap.email > 0 ? String(rowData[guardColMap.email - 1] || '').trim() : '';
          const leadName = nameCol > 0 ? String(rowData[nameCol - 1] || '').trim() : '';
          catchAllRows.push({ rowNum: rowNum, name: leadName, email: emailVal, status: verifLow });
        }
      }
      eligibleRows.push(rowNum);
    });

    if (isApproving && catchAllRows.length > 0 && allowCatchAll === undefined) {
      return {
        success: false,
        requiresConfirmation: true,
        catchAllPendingConfirmation: catchAllRows,
        eligibleCountWithoutCatchAll: eligibleRows.length - catchAllRows.length,
        skippedCount: skippedDetails.length,
        skippedDetails: skippedDetails,
        message: catchAllRows.length + ' selected contact(s) have "catch-all" or "risky" verification status (higher bounce risk). Confirm whether to approve them anyway or approve valid-only rows.'
      };
    }

    const catchAllSet = {};
    if (isApproving && allowCatchAll === false) {
      catchAllRows.forEach(function(item) {
        catchAllSet[item.rowNum] = true;
        skippedDetails.push('Row ' + item.rowNum + ' (' + item.email + '): Skipped catch-all/risky per user choice');
      });
    }

    const user = getSafeReviewerEmail_();
    const now = formatStudioIsoTimestamp_();
    const updatedRows = [];
    const personaSyncUpdates = [];

    eligibleRows.forEach(function(rowNum) {
      if (catchAllSet[rowNum]) return;
      const rowData = allRows[rowNum - 2] || [];

      sheet.getRange(rowNum, reviewStatusCol).setValue(statusText);
      sheet.getRange(rowNum, reviewerCol).setValue(user);
      sheet.getRange(rowNum, reviewedAtCol).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(now);
      sheet.getRange(rowNum, approvalStatusCol).setValue(statusText);

      if (typeof applyAutoTriageCellColor_ === 'function') {
        const pLane = statusText === 'Approved' ? 'green' : (statusText === 'Rejected' ? 'red' : 'yellow');
        applyAutoTriageCellColor_(sheet, rowNum, [reviewStatusCol, approvalStatusCol], pLane);
      }

      if (statusText === 'Approved') {
        sheet.getRange(rowNum, approvedByCol).setValue(user);
        sheet.getRange(rowNum, approvedAtCol).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(now);
      } else if (statusText === 'Rejected') {
        sheet.getRange(rowNum, queueStatusCol).setValue('Rejected');
      } else if (statusText === 'Needs Review') {
        sheet.getRange(rowNum, queueStatusCol).setValue('Ready for Review');
      }

      personaSyncUpdates.push({
        campaignId: campIdCol > 0 ? String(rowData[campIdCol - 1] || '').trim() : '',
        companyId: compIdCol > 0 ? String(rowData[compIdCol - 1] || '').trim() : '',
        companyName: compNameCol > 0 ? String(rowData[compNameCol - 1] || '').trim() : '',
        personaId: personaIdCol > 0 ? String(rowData[personaIdCol - 1] || '').trim() : '',
        name: nameCol > 0 ? String(rowData[nameCol - 1] || '').trim() : '',
        email: emailCol > 0 ? String(rowData[emailCol - 1] || '').trim() : '',
        reviewStatus: statusText
      });

      updatedRows.push(rowNum);
    });

    let syncedPersonaLeadsCount = 0;
    if (personaSyncUpdates.length > 0) {
      syncedPersonaLeadsCount = syncQueueReviewStatusToPersonaLeads_(ss, personaSyncUpdates);
    }

    if (updatedRows.length > 0 && typeof appendExecutionLogRow_ === 'function') {
      const sampleContacts = personaSyncUpdates.slice(0, 4).map(function(u) {
        return u.email || u.name;
      }).filter(Boolean).join(', ');
      appendExecutionLogRow_(
        ss,
        cid,
        'MANUAL_PROSPECT_TRIAGE',
        statusText,
        skippedDetails.length > 0 ? 'WARN' : 'SUCCESS',
        '[' + runnableState.clientName + '] Reviewer: ' + user +
          ' | Source: Growth Signal Web App | Marked ' + updatedRows.length + ' prospect(s) as "' + statusText + '"' +
          (skippedDetails.length > 0 ? (' (Skipped ' + skippedDetails.length + ')') : '') +
          (sampleContacts ? (' | Contacts: ' + sampleContacts + (personaSyncUpdates.length > 4 ? ', ...' : '')) : '')
      );
    }

    SpreadsheetApp.flush();

    if (updatedRows.length === 0 && skippedDetails.length > 0) {
      return {
        success: false,
        updatedCount: 0,
        skippedCount: skippedDetails.length,
        skippedDetails: skippedDetails,
        syncedPersonaLeadsCount: 0,
        statusText: statusText,
        message: 'Approval blocked for all ' + skippedDetails.length + ' selected row(s): ' + skippedDetails.slice(0, 3).join('; ')
      };
    }

    return {
      success: true,
      updatedCount: updatedRows.length,
      skippedCount: skippedDetails.length,
      skippedDetails: skippedDetails,
      syncedPersonaLeadsCount: syncedPersonaLeadsCount,
      statusText: statusText,
      message: 'Updated ' + updatedRows.length + ' prospect(s) to "' + statusText + '"' +
        (skippedDetails.length > 0 ? (' (' + skippedDetails.length + ' skipped)') : '') +
        ' and synced Persona Leads.'
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function updateSelectedProspectStatus(statusText) {
  const ss = getStudioSpreadsheet_();
  if (!ss) return;
  const sheet = ss.getActiveSheet ? ss.getActiveSheet() : null;
  if (!sheet || sheet.getName() !== 'Prospect Review Queue') {
    let ui;
    try {
      ui = SpreadsheetApp.getUi();
      ui.alert('Please switch to the "Prospect Review Queue" tab before updating prospects.');
    } catch (e) {
      Logger.log('Please switch to the "Prospect Review Queue" tab before updating prospects.');
    }
    return;
  }

  const lastDataRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastDataRow <= 1 || lastCol < 1) {
    let ui;
    try {
      ui = SpreadsheetApp.getUi();
      ui.alert('No prospect rows found in Prospect Review Queue.');
    } catch (e) {
      Logger.log('No prospect rows found in Prospect Review Queue.');
    }
    return;
  }

  let ranges = [];
  try {
    const rangeList = sheet.getActiveRangeList ? sheet.getActiveRangeList() : null;
    if (rangeList) {
      ranges = rangeList.getRanges() || [];
    }
  } catch (e) {}

  if (!ranges || ranges.length === 0) {
    try {
      const singleRange = sheet.getActiveRange ? sheet.getActiveRange() : null;
      if (singleRange) ranges = [singleRange];
    } catch (e) {}
  }
  if (!ranges || ranges.length === 0) {
    try {
      const activeCell = sheet.getActiveCell ? sheet.getActiveCell() : null;
      if (activeCell) ranges = [activeCell];
    } catch (e) {}
  }

  const allRows = sheet.getRange(2, 1, lastDataRow - 1, lastCol).getValues();
  const rowSet = {};

  for (let i = 0; i < ranges.length; i++) {
    const rng = ranges[i];
    if (!rng) continue;
    const startRow = Math.max(2, rng.getRow());
    const endRow = Math.min(lastDataRow, rng.getRow() + rng.getNumRows() - 1);

    for (let r = startRow; r <= endRow; r++) {
      if (rowSet[r]) continue;
      let isHidden = false;
      try {
        if ((typeof sheet.isRowHiddenByFilter === 'function' && sheet.isRowHiddenByFilter(r)) ||
            (typeof sheet.isRowHiddenByUser === 'function' && sheet.isRowHiddenByUser(r))) {
          isHidden = true;
        }
      } catch (e) {}
      if (isHidden) continue;

      const rowPreview = (allRows[r - 2] || []).slice(0, Math.min(lastCol, 18));
      const hasData = rowPreview.some(function(cell) {
        return cell !== '' && cell !== null && cell !== undefined;
      });
      if (hasData) {
        rowSet[r] = true;
      }
    }
  }

  const targetRows = Object.keys(rowSet).map(Number).sort(function(a, b) { return a - b; });
  if (targetRows.length === 0) {
    let ui;
    try {
      ui = SpreadsheetApp.getUi();
      ui.alert('Please select one or more visible prospect rows (row 2 or below).');
    } catch (e) {
      Logger.log('Please select one or more visible prospect rows (row 2 or below).');
    }
    return;
  }

  const user = getSafeReviewerEmail_();
  const now = formatStudioIsoTimestamp_();
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const normHeaders = headers.map(function(h) { return normalizeStudioKey(h); });

  function resolveCol(headerNames, fallbackCol) {
    const candidates = Array.isArray(headerNames) ? headerNames : [headerNames];
    for (let c = 0; c < candidates.length; c++) {
      const idx = headers.indexOf(candidates[c]);
      if (idx >= 0) return idx + 1;
    }
    for (let c = 0; c < candidates.length; c++) {
      const normIdx = normHeaders.indexOf(normalizeStudioKey(candidates[c]));
      if (normIdx >= 0) return normIdx + 1;
    }
    return fallbackCol;
  }

  const campIdCol = resolveCol(['Campaign ID'], 1);
  const compIdCol = resolveCol(['Company ID'], 3);
  const compNameCol = resolveCol(['Company Name'], 4);
  const personaIdCol = resolveCol(['Persona ID'], 5);
  const nameCol = resolveCol(['Name', 'Persona Name'], 6);
  const emailCol = resolveCol(['Business Email', 'Email'], 8);

  const reviewStatusCol = resolveCol(['Review Status'], 18);
  const reviewerCol = resolveCol(['Reviewer'], 19);
  const reviewedAtCol = resolveCol(['Reviewed At'], 21);
  const approvalStatusCol = resolveCol(['Human Approval Status'], 22);
  const approvedByCol = resolveCol(['Approved By'], 23);
  const approvedAtCol = resolveCol(['Approved At'], 24);
  const queueStatusCol = resolveCol(['Queue Status'], 41);

  const guardColMap = {
    email: emailCol,
    emailVerif: resolveCol(['Email Verification Status'], 0),
    sendStatus: resolveCol(['Send Status'], 25),
    approvalStatus: approvalStatusCol,
    compliance: resolveCol(['Compliance Status'], 42),
    suppression: resolveCol(['Suppression Check'], 43)
  };

  const isApproving = (statusText === 'Approved');
  const suppressionRules = isApproving ? getApprovalSuppressionRules_(ss) : null;
  const campaignOwnerCache = {};
  const eligibleRows = [];
  const catchAllRows = [];
  const skippedDetails = [];

  targetRows.forEach(function(rowNum) {
    const rowData = allRows[rowNum - 2] || [];
    if (isApproving) {
      const rowCid = campIdCol > 0 ? String(rowData[campIdCol - 1] || '').trim() : '';
      if (rowCid && campaignOwnerCache[rowCid] === undefined) {
        campaignOwnerCache[rowCid] = resolveCampaignClientName_(rowCid, '', ss, { throwOnMismatch: false });
      }
      const rowClient = rowCid ? (campaignOwnerCache[rowCid] || '') : '';
      const blockReason = getProspectApprovalBlockReason_(rowData, guardColMap, suppressionRules, rowClient);
      if (blockReason) {
        const emailVal = guardColMap.email > 0 ? String(rowData[guardColMap.email - 1] || '').trim() : '';
        skippedDetails.push('• Row ' + rowNum + (emailVal ? (' (' + emailVal + ')') : '') + ': ' + blockReason);
        return;
      }

      const verifLow = guardColMap.emailVerif > 0 ? String(rowData[guardColMap.emailVerif - 1] || '').trim().toLowerCase() : '';
      if (verifLow === 'catch-all' || verifLow === 'risky') {
        const emailVal = guardColMap.email > 0 ? String(rowData[guardColMap.email - 1] || '').trim() : '';
        catchAllRows.push({ rowNum: rowNum, email: emailVal, status: verifLow });
      }
    }
    eligibleRows.push(rowNum);
  });

  // Explicit single-prompt confirmation for catch-all / risky emails (happy path valid rows need 0 prompts)
  let allowCatchAll = true;
  if (isApproving && catchAllRows.length > 0) {
    try {
      const ui = SpreadsheetApp.getUi();
      const preview = catchAllRows.slice(0, 6).map(function(item) {
        return '• Row ' + item.rowNum + ' (' + item.email + ' — ' + item.status + ')';
      }).join('\n') + (catchAllRows.length > 6 ? ('\n...and ' + (catchAllRows.length - 6) + ' more') : '');
      const choice = ui.alert(
        'Confirm Catch-All / Risky Approval',
        catchAllRows.length + ' selected contact(s) have "catch-all" or "risky" verification status (higher bounce risk):\n\n' +
        preview +
        '\n\nClick YES to approve them anyway, or NO to skip catch-all/risky rows and approve only "valid" rows.',
        ui.ButtonSet.YES_NO
      );
      if (choice !== ui.Button.YES) {
        allowCatchAll = false;
      }
    } catch (e) {}
  }

  const catchAllSet = {};
  if (!allowCatchAll) {
    catchAllRows.forEach(function(item) {
      catchAllSet[item.rowNum] = true;
      skippedDetails.push('• Row ' + item.rowNum + ' (' + item.email + '): User declined catch-all/risky confirmation');
    });
  }

  const updatedRows = [];
  const personaSyncUpdates = [];

  eligibleRows.forEach(function(rowNum) {
    if (catchAllSet[rowNum]) return;
    const rowData = allRows[rowNum - 2] || [];

    sheet.getRange(rowNum, reviewStatusCol).setValue(statusText);
    sheet.getRange(rowNum, reviewerCol).setValue(user);
    sheet.getRange(rowNum, reviewedAtCol).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(now);
    sheet.getRange(rowNum, approvalStatusCol).setValue(statusText);

    if (typeof applyAutoTriageCellColor_ === 'function') {
      const pLane = statusText === 'Approved' ? 'green' : (statusText === 'Rejected' ? 'red' : 'yellow');
      applyAutoTriageCellColor_(sheet, rowNum, [reviewStatusCol, approvalStatusCol], pLane);
    }

    if (statusText === 'Approved') {
      sheet.getRange(rowNum, approvedByCol).setValue(user);
      sheet.getRange(rowNum, approvedAtCol).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(now);
    } else if (statusText === 'Rejected') {
      sheet.getRange(rowNum, queueStatusCol).setValue('Rejected');
    } else if (statusText === 'Needs Review') {
      sheet.getRange(rowNum, queueStatusCol).setValue('Ready for Review');
    }

    personaSyncUpdates.push({
      campaignId: campIdCol > 0 ? String(rowData[campIdCol - 1] || '').trim() : '',
      companyId: compIdCol > 0 ? String(rowData[compIdCol - 1] || '').trim() : '',
      companyName: compNameCol > 0 ? String(rowData[compNameCol - 1] || '').trim() : '',
      personaId: personaIdCol > 0 ? String(rowData[personaIdCol - 1] || '').trim() : '',
      name: nameCol > 0 ? String(rowData[nameCol - 1] || '').trim() : '',
      email: emailCol > 0 ? String(rowData[emailCol - 1] || '').trim() : '',
      reviewStatus: statusText
    });

    updatedRows.push(rowNum);
  });

  if (personaSyncUpdates.length > 0) {
    syncQueueReviewStatusToPersonaLeads_(ss, personaSyncUpdates);
  }

  if (updatedRows.length > 0 && typeof appendExecutionLogRow_ === 'function') {
    const campForLog = (personaSyncUpdates[0] && personaSyncUpdates[0].campaignId) || getStudioActiveCampaignId_() || 'UNSPECIFIED';
    const sampleContacts = personaSyncUpdates.slice(0, 4).map(function(u) {
      return u.email || u.name;
    }).filter(Boolean).join(', ');
    const auditDetails = 'Reviewer: ' + user +
      ' | Marked ' + updatedRows.length + ' prospect(s) as "' + statusText + '"' +
      (skippedDetails.length > 0 ? (' (Skipped ' + skippedDetails.length + ')') : '') +
      (sampleContacts ? (' | Contacts: ' + sampleContacts + (personaSyncUpdates.length > 4 ? ', ...' : '')) : '');
    appendExecutionLogRow_(
      ss,
      campForLog,
      'MANUAL_PROSPECT_TRIAGE',
      statusText,
      skippedDetails.length > 0 ? 'WARN' : 'SUCCESS',
      auditDetails
    );
  }

  SpreadsheetApp.flush();

  if (skippedDetails.length > 0) {
    const maxPreview = 10;
    const shownLines = skippedDetails.slice(0, maxPreview).join('\n');
    const extraLine = skippedDetails.length > maxPreview
      ? ('\n...and ' + (skippedDetails.length - maxPreview) + ' more skipped row(s).')
      : '';

    let alertTitle = '';
    let alertBody = '';
    if (updatedRows.length === 0) {
      alertTitle = 'Approval Blocked (Unverified / Suppressed / Invalid Rows)';
      alertBody = 'No rows were approved because all ' + skippedDetails.length + ' selected row(s) failed approval guardrails:\n\n' +
        shownLines + extraLine;
    } else {
      alertTitle = 'Partial Approval Completed';
      alertBody = 'Approved ' + updatedRows.length + ' verified row(s).\n' +
        'Skipped ' + skippedDetails.length + ' row(s):\n\n' +
        shownLines + extraLine;
    }

    try {
      SpreadsheetApp.getUi().alert(alertTitle, alertBody, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      safeStudioToast_(ss, alertBody, alertTitle, 6);
    }
    return;
  }

  const rowPreviewLabel = updatedRows.length <= 8
    ? updatedRows.join(', ')
    : (updatedRows.slice(0, 5).join(', ') + '...');
  const toastMsg = updatedRows.length === 1
    ? ('Row ' + updatedRows[0] + ' updated to: ' + statusText + ' (synced to Persona Leads)')
    : ('Updated ' + updatedRows.length + ' prospect rows (' + rowPreviewLabel + ') to: ' + statusText + ' (synced to Persona Leads)');
  safeStudioToast_(ss, toastMsg, 'Status Updated', 4);
}

// Retired PilotSandboxRunner menu wrappers removed.

function triggerSetupAllDropdowns() {
  if (typeof setupAllSheetsAndDropdowns === 'function') {
    setupAllSheetsAndDropdowns();
  }
}

function preparePersonaMapperSheets() {
  if (typeof ensurePersonaMapperSheets_ === 'function') {
    ensurePersonaMapperSheets_(getStudioSpreadsheet_());
  }
}

/**
 * Forces Google Apps Script to request & verify ALL manifest scopes.
 */
function authorizeStudioPermissions() {
  if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.requireAllScopes === 'function') {
    ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  }

  if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getAuthorizationInfo === 'function') {
    const gmailAuthInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, ['https://mail.google.com/']);
    if (gmailAuthInfo && gmailAuthInfo.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
      const authUrl = gmailAuthInfo.getAuthorizationUrl();
      const missingMsg =
        'Gmail read permission (https://mail.google.com/) is still NOT granted.\n\n' +
        'When Google shows the permissions screen, please click "Select all" (or check the box to Read/Manage Gmail).\n\n' +
        (authUrl ? ('Open this link to authorize:\n' + authUrl) : '');
      Logger.log(missingMsg);
      try {
        const ui = SpreadsheetApp.getUi();
        ui.alert('Additional Permission Needed', missingMsg, ui.ButtonSet.OK);
      } catch (e) {}
      throw new Error(missingMsg);
    }
  }

  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  SpreadsheetApp.getActiveSpreadsheet();
  GmailApp.getDrafts();
  GmailApp.search('in:sent', 0, 1);
  ScriptApp.getProjectTriggers();

  let grantedScopes = [];
  try {
    if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getAuthorizationInfo === 'function') {
      grantedScopes = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL).getAuthorizedScopes() || [];
    }
  } catch (e) {}

  const successMsg = 'Authorization verified successfully!' +
    (grantedScopes.length > 0 ? ('\n\nGranted permissions:\n• ' + grantedScopes.join('\n• ')) : '');

  let ui;
  try {
    ui = SpreadsheetApp.getUi();
    ui.alert('Authorization Complete', successMsg, ui.ButtonSet.OK);
  } catch (e) {
    Logger.log(successMsg);
  }
}