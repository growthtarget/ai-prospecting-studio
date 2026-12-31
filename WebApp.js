/**
 * ============================================================================
 * GROWTH SIGNAL — STANDALONE WEB APP FOUNDATION
 * ============================================================================
 * File: WebApp.js
 *
 * Provides:
 * - Fail-closed Web App entry point: doGet(e) -> Index.html
 * - Authorized user verification: assertWebAppAuthorizedUser_()
 * - Headless Master Sheet opener: getMasterSpreadsheet_()
 * - Headless-safe toast helper: safeToast_()
 * - Non-mutating bootstrap endpoint: getGrowthSignalBootstrap()
 *
 * Preserves all 15 sheet schemas, Campaign Configuration row positions,
 * Lists & Settings 6-column rules, CLIENT_{NAME}_* fail-closed isolation,
 * Drafts-Only Auto Mode, and PropertiesService 500KB quota safety.
 * ============================================================================
 */

const GROWTH_SIGNAL_APP_NAME_ = 'Growth Signal';
const MASTER_SPREADSHEET_ID_PROP_ = 'MASTER_SPREADSHEET_ID';
const WEBAPP_ALLOWED_EMAILS_PROP_ = 'WEBAPP_ALLOWED_EMAILS';

/**
 * Serves the Growth Signal standalone Web App UI (Index.html) after fail-closed
 * user authorization. Never exposes bootstrap data to unauthorized sessions.
 */
function doGet(e) {
  let auth;
  try {
    auth = assertWebAppAuthorizedUser_();
  } catch (authErr) {
    const safeMsg = escapeHtmlText_(authErr && authErr.message ? authErr.message : String(authErr));
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">' +
      '<title>' + GROWTH_SIGNAL_APP_NAME_ + ' — Access Denied</title>' +
      '<style>body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;background:#f8f9fa;color:#202124;padding:32px;margin:0;}' +
      '.box{max-width:520px;margin:48px auto;background:#fff;border:1px solid #fad2cf;border-radius:10px;padding:24px;box-shadow:0 2px 6px rgba(0,0,0,.06);}' +
      'h1{margin:0 0 12px;font-size:18px;color:#c5221f;}p{margin:0;font-size:14px;line-height:1.5;color:#3c4043;}</style></head>' +
      '<body><div class="box"><h1>Access Denied</h1><p>' + safeMsg + '</p></div></body></html>'
    ).setTitle(GROWTH_SIGNAL_APP_NAME_ + ' — Access Denied');
  }

  let initialBootstrap = null;
  let bootstrapError = '';
  try {
    const reqClient = (e && e.parameter && e.parameter.client) ? String(e.parameter.client).trim() : '';
    const reqCampaign = (e && e.parameter && e.parameter.campaign) ? String(e.parameter.campaign).trim() : '';
    initialBootstrap = getGrowthSignalBootstrap(reqClient, reqCampaign);
  } catch (bootErr) {
    bootstrapError = bootErr && bootErr.message ? String(bootErr.message) : String(bootErr);
  }

  const template = HtmlService.createTemplateFromFile('Index');
  template.appTitle = GROWTH_SIGNAL_APP_NAME_;
  template.authorizedEmail = auth.email;
  template.initialPage = (e && e.parameter && e.parameter.page) ? String(e.parameter.page).trim() : 'overview';
  template.initialBootstrap = initialBootstrap;
  template.bootstrapError = bootstrapError;

  return template
    .evaluate()
    .setTitle(GROWTH_SIGNAL_APP_NAME_)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Helper for <?!= includeWebAppPartial_('...') ?> inside Index.html if partials are added later.
 */
function includeWebAppPartial_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * XSS-safe JSON serializer for embedding server payloads in HTML templates.
 */
function serializeWebAppJson_(val, fallback) {
  let json = JSON.stringify(val !== undefined ? val : fallback);
  if (json === undefined) {
    json = JSON.stringify(fallback);
  }
  return json
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

function escapeHtmlText_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Fail-closed authorization guard for every Web App entry point.
 * Requires a verified active user email matching the deploying owner
 * (or explicit WEBAPP_ALLOWED_EMAILS Script Property allowlist).
 */
function assertWebAppAuthorizedUser_() {
  let activeEmail = '';
  let effectiveEmail = '';

  try {
    activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {}
  try {
    effectiveEmail = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {}

  if (!activeEmail || activeEmail.indexOf('@') < 1) {
    throw new Error(
      'Unauthorized: Active Google account email could not be verified. ' +
      'Sign in with the authorized Google Workspace account and ensure userinfo.email scope is granted.'
    );
  }

  const allowedSet = {};
  if (effectiveEmail && effectiveEmail.indexOf('@') > 0) {
    allowedSet[effectiveEmail] = true;
  }

  try {
    const rawExtra = String(
      PropertiesService.getScriptProperties().getProperty(WEBAPP_ALLOWED_EMAILS_PROP_) || ''
    ).trim();
    if (rawExtra) {
      rawExtra.split(/[,;\s]+/).forEach(function(addr) {
        const clean = String(addr || '').trim().toLowerCase();
        if (clean && clean.indexOf('@') > 0) {
          allowedSet[clean] = true;
        }
      });
    }
  } catch (e) {}

  if (Object.keys(allowedSet).length === 0 || !allowedSet[activeEmail]) {
    throw new Error(
      'Unauthorized: Account "' + activeEmail + '" is not permitted to access ' + GROWTH_SIGNAL_APP_NAME_ + '.'
    );
  }

  return {
    authorized: true,
    email: activeEmail,
    ownerEmail: effectiveEmail || activeEmail,
    isOwner: Boolean(effectiveEmail && activeEmail === effectiveEmail)
  };
}

/**
 * Stores the Master Spreadsheet ID in Script Properties when called from Sheet context
 * so standalone Web App requests can always open it via SpreadsheetApp.openById().
 */
function registerMasterSpreadsheetId_(ss) {
  if (!ss || typeof ss.getId !== 'function') return '';
  try {
    const id = String(ss.getId() || '').trim();
    if (!id) return '';
    const props = PropertiesService.getScriptProperties();
    if (String(props.getProperty(MASTER_SPREADSHEET_ID_PROP_) || '').trim() !== id) {
      props.setProperty(MASTER_SPREADSHEET_ID_PROP_, id);
    }
    return id;
  } catch (e) {
    return '';
  }
}

/**
 * Unified Master Spreadsheet resolver safe for Sheets UI, Triggers, and standalone Web App calls.
 */
function getMasterSpreadsheet_() {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
  } catch (e) {}

  if (ss) {
    registerMasterSpreadsheetId_(ss);
    return ss;
  }

  const masterId = String(
    PropertiesService.getScriptProperties().getProperty(MASTER_SPREADSHEET_ID_PROP_) || ''
  ).trim();

  if (!masterId) {
    throw new Error(
      'Master Spreadsheet ID is not registered yet. Open the Master Google Sheet once ' +
      '(to trigger onOpen) or set Script Property "' + MASTER_SPREADSHEET_ID_PROP_ + '" before running the Web App.'
    );
  }

  try {
    ss = SpreadsheetApp.openById(masterId);
  } catch (openErr) {
    throw new Error(
      'Could not open Master Spreadsheet "' + masterId + '": ' +
      (openErr && openErr.message ? openErr.message : String(openErr))
    );
  }

  if (!ss) {
    throw new Error('Master Spreadsheet "' + masterId + '" returned null.');
  }
  return ss;
}

/**
 * Headless-safe toast helper (never throws outside Google Sheets UI).
 */
function safeToast_(ss, message, title, seconds) {
  try {
    const target = ss || SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
    if (target && typeof target.toast === 'function') {
      target.toast(String(message || ''), String(title || GROWTH_SIGNAL_APP_NAME_), Number(seconds) || 5);
    }
  } catch (e) {}
}

/**
 * Sorts registered active clients with local agency ("Growth Target") pinned first,
 * followed by remaining active clients A-Z.
 */
function sortGrowthSignalClients_(clientsList) {
  const seen = {};
  const out = [];
  (Array.isArray(clientsList) ? clientsList : []).forEach(function(name) {
    const clean = String(name || '').trim();
    if (!clean) return;
    const low = clean.toLowerCase();
    if (!seen[low]) {
      seen[low] = true;
      out.push(clean);
    }
  });

  out.sort(function(a, b) {
    const aLocal = (typeof isLocalAgencyClient_ === 'function') ? isLocalAgencyClient_(a) : (a.toLowerCase() === 'growth target');
    const bLocal = (typeof isLocalAgencyClient_ === 'function') ? isLocalAgencyClient_(b) : (b.toLowerCase() === 'growth target');
    if (aLocal && !bLocal) return -1;
    if (!aLocal && bLocal) return 1;
    return a.toLowerCase().localeCompare(b.toLowerCase());
  });

  return out.length > 0 ? out : ['Growth Target'];
}

/**
 * Read-only campaign/config state loader using getMasterSpreadsheet_() directly.
 * Never writes cells, never calls toast/alert, and never mutates sheet filters.
 */
function readGrowthSignalCampaignState_(ss) {
  const normKey = (typeof normalizeStudioKey === 'function')
    ? normalizeStudioKey
    : function(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); };
  const parseNum = (typeof parseSafeCampaignNumeric_ === 'function')
    ? parseSafeCampaignNumeric_
    : function(v) {
      if (v === null || v === undefined || v === '' || v instanceof Date) return 0;
      const n = Number(v);
      return (isFinite(n) && n > 0) ? n : 0;
    };
  const retiredKeys = (typeof RETIRED_CAMPAIGN_CONFIG_KEYS_ !== 'undefined' && Array.isArray(RETIRED_CAMPAIGN_CONFIG_KEYS_))
    ? RETIRED_CAMPAIGN_CONFIG_KEYS_
    : [];

  const campaignsList = [];
  const campaignsMap = {};
  const configsMap = {};
  const activeConfigDict = {};
  let sheetActiveCampaignId = '';

  const cSheet = ss.getSheetByName('Campaign Configuration');
  if (cSheet && cSheet.getLastRow() > 1) {
    const cData = cSheet.getDataRange().getValues();
    for (let j = 1; j < cData.length; j++) {
      const k = normKey(cData[j][0]);
      if (k) activeConfigDict[k] = cData[j][1];
    }
    sheetActiveCampaignId = String(
      activeConfigDict['CAMPAIGNID'] || activeConfigDict['ACTIVECAMPAIGNID'] || activeConfigDict['CAMPAIGN'] || ''
    ).trim();
  }

  if (!sheetActiveCampaignId) {
    const dashSheet = ss.getSheetByName('Dashboard');
    if (dashSheet) {
      const b2 = String(dashSheet.getRange('B2').getValue() || '').trim();
      if (b2 && b2 !== 'Select Campaign' && b2 !== 'No Active Campaign' && b2 !== 'None') {
        sheetActiveCampaignId = b2;
      }
    }
  }

  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const campData = campSheet.getDataRange().getValues();
    const headers = campData[0].map(function(h) { return normKey(h); });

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
      let campaignObj = { id: cid, name: name, status: 'Active', _jsonCorrupt: false, _jsonError: '' };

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
            if (parsed.personasPerCompany) campaignObj.personasPerCompany = parseNum(parsed.personasPerCompany) || 2;
            retiredKeys.forEach(function(oldKey) { delete campaignObj[oldKey]; });
          } else {
            campaignObj._jsonCorrupt = true;
            campaignObj._jsonError = 'Campaign Config JSON is not a valid JSON object.';
          }
        } catch (parseErr) {
          campaignObj._jsonCorrupt = true;
          campaignObj._jsonError = String(parseErr && parseErr.message ? parseErr.message : parseErr);
        }
      }

      if (deptIdx >= 0 && campData[i][deptIdx]) campaignObj.department = String(campData[i][deptIdx]).trim();
      if (statusIdx >= 0 && campData[i][statusIdx]) campaignObj.status = String(campData[i][statusIdx]).trim();
      if (countryIdx >= 0 && campData[i][countryIdx]) campaignObj.country = String(campData[i][countryIdx]).trim();
      if (indIdx >= 0 && campData[i][indIdx]) campaignObj.industry = String(campData[i][indIdx]).trim();
      if (sizeIdx >= 0 && campData[i][sizeIdx]) campaignObj.size = String(campData[i][sizeIdx]).trim();

      const parsedLimit = limitIdx >= 0 ? parseNum(campData[i][limitIdx]) : 0;
      if (parsedLimit > 0) campaignObj.limit = parsedLimit;
      if (depthIdx >= 0 && campData[i][depthIdx]) campaignObj.researchDepth = String(campData[i][depthIdx]).trim();

      const parsedEv = evIdx >= 0 ? parseNum(campData[i][evIdx]) : 0;
      if (parsedEv > 0) campaignObj.evidencePeriodMonths = parsedEv;
      const parsedMinComp = minCompIdx >= 0 ? parseNum(campData[i][minCompIdx]) : 0;
      if (parsedMinComp > 0) campaignObj.minCompanyScore = parsedMinComp;
      const parsedMinPers = minPersIdx >= 0 ? parseNum(campData[i][minPersIdx]) : 0;
      if (parsedMinPers > 0) campaignObj.minPersonaScore = parsedMinPers;
      const parsedMinEmail = minEmailIdx >= 0 ? parseNum(campData[i][minEmailIdx]) : 0;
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

  const pSheet = (typeof findPersonaMapperSettingsSheet === 'function')
    ? findPersonaMapperSettingsSheet(ss)
    : ss.getSheetByName('Persona Mapper Settings');
  if (pSheet && pSheet.getLastRow() > 1) {
    const pData = pSheet.getDataRange().getValues();
    const pHeaders = pData[0].map(function(h) { return normKey(h); });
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
      configsMap[cid] = configsMap[cid] || { id: cid, name: name, _jsonCorrupt: false, _jsonError: '' };
      const c = configsMap[cid];

      c.id = cid;
      if (!c.name || c.name === cid) c.name = name;
      c.aiProvider = String(c.aiProvider || (pAiProvCol >= 0 ? pData[i][pAiProvCol] : '') || 'GEMINI');
      c.aiModel = String(c.aiModel || (pAiModCol >= 0 ? pData[i][pAiModCol] : '') || 'gemini-3.8-flash');
      if (pTitlesCol >= 0 && pData[i][pTitlesCol] && !c.titles) c.titles = String(pData[i][pTitlesCol]);
      if (pKeywordsCol >= 0 && pData[i][pKeywordsCol] && !c.searchKeywords) c.searchKeywords = String(pData[i][pKeywordsCol]);
      if (pFocusCol >= 0 && pData[i][pFocusCol] && !c.campaignFocus) c.campaignFocus = String(pData[i][pFocusCol]);
      c.evidencePeriodMonths = Number(c.evidencePeriodMonths || (pEvCol >= 0 ? parseNum(pData[i][pEvCol]) : 0)) || 12;
      c.researchDepth = String(c.researchDepth || (pDepthCol >= 0 ? pData[i][pDepthCol] : '') || 'Deep Persona');
      if (c.weightBusinessNeedFit === undefined && pBnWeightCol >= 0 && pData[i][pBnWeightCol] !== '') {
        c.weightBusinessNeedFit = pData[i][pBnWeightCol];
      }
      if (c.weightIcpFit === undefined && pIcpWeightCol >= 0 && pData[i][pIcpWeightCol] !== '') {
        c.weightIcpFit = pData[i][pIcpWeightCol];
      }
      c.minCompanyScore = Number(c.minCompanyScore || (pMinCompCol >= 0 ? parseNum(pData[i][pMinCompCol]) : 0)) || 80;
      c.minPersonaScore = Number(c.minPersonaScore || (pMinPersCol >= 0 ? parseNum(pData[i][pMinPersCol]) : 0)) || 85;
      c.minEmailPriorityScore = Number(c.minEmailPriorityScore || (pMinEmailCol >= 0 ? parseNum(pData[i][pMinEmailCol]) : 0)) || 80;
      c.humanApprovalRequired = true;
      c.autoSendEnabled = false;
      if (!c.weightEmailCompanyScore && pEmailCoWCol >= 0 && pData[i][pEmailCoWCol]) c.weightEmailCompanyScore = String(pData[i][pEmailCoWCol]);
      if (!c.weightEmailPersonaFit && pEmailPersWCol >= 0 && pData[i][pEmailPersWCol]) c.weightEmailPersonaFit = String(pData[i][pEmailPersWCol]);
      if (!c.weightEmailBuyingSignal && pEmailSigWCol >= 0 && pData[i][pEmailSigWCol]) c.weightEmailBuyingSignal = String(pData[i][pEmailSigWCol]);
      if (pNotesCol >= 0 && pData[i][pNotesCol] && !c.customBusinessNeeds) c.customBusinessNeeds = String(pData[i][pNotesCol]);
      c.limit = Number(c.limit || (pMaxCoCol >= 0 ? parseNum(pData[i][pMaxCoCol]) : 0)) || 5;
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
      if (pPerCoCol >= 0 && parseNum(pData[i][pPerCoCol]) > 0 && !c.personasPerCompany) {
        c.personasPerCompany = parseNum(pData[i][pPerCoCol]);
      }
      if (!c.searchProvider) c.searchProvider = 'None (AI Grounding Only)';
      if (!c.b2bDbProvider) c.b2bDbProvider = 'None';
      if (!c.personasPerCompany) c.personasPerCompany = 2;
    }
  }

  if (sheetActiveCampaignId && configsMap[sheetActiveCampaignId]) {
    const c = configsMap[sheetActiveCampaignId];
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

  const corruptCampaignIds = [];
  for (let cid in configsMap) {
    const c = configsMap[cid];
    if (!c.department && typeof resolveCampaignClientName_ === 'function') {
      c.department = resolveCampaignClientName_(cid, '', ss, { throwOnMismatch: false });
    }
    c.status = String(c.status || 'Active').trim();
    c.humanApprovalRequired = true;
    c.autoSendEnabled = false;
    const normFitWeights = (typeof resolveValidatedCompanyFitWeights_ === 'function')
      ? resolveValidatedCompanyFitWeights_(c.weightBusinessNeedFit, c.weightIcpFit, true)
      : { bn: 60, icp: 40 };
    c.weightBusinessNeedFit = normFitWeights.bn;
    c.weightIcpFit = normFitWeights.icp;
    c.emailCta = String(c.emailCta || '').trim();
    c.workflowMode = String(c.workflowMode || '').trim().toLowerCase() === 'auto' ? 'Auto' : 'Manual';
    c.aiCriticEnabled = (
      c.aiCriticEnabled === true ||
      String(c.aiCriticEnabled || '').trim().toLowerCase() === 'true'
    );
    if (c._jsonCorrupt) {
      corruptCampaignIds.push(cid);
    }
  }

  for (let cid in campaignsMap) {
    const c = configsMap[cid] || {};
    campaignsList.push({
      id: cid,
      name: campaignsMap[cid],
      department: c.department || '',
      status: String(c.status || 'Active').trim(),
      workflowMode: c.workflowMode || 'Manual',
      _jsonCorrupt: Boolean(c._jsonCorrupt),
      _jsonError: c._jsonError || ''
    });
  }

  return {
    campaigns: campaignsList,
    configsMap: configsMap,
    sheetActiveCampaignId: sheetActiveCampaignId || (campaignsList.length > 0 ? campaignsList[0].id : ''),
    corruptCampaignIds: corruptCampaignIds
  };
}

/**
 * Reads compact Auto Pipeline summary, trigger states, and active leases purely
 * read-only (never mutating PropertiesService or storing report/chart blobs).
 */
function readGrowthSignalRuntimeState_() {
  const now = Date.now();
  const autoLastProp = (typeof AUTO_PIPELINE_LAST_RESULT_PROP_ !== 'undefined') ? AUTO_PIPELINE_LAST_RESULT_PROP_ : 'AUTO_PIPELINE_LAST_RESULT';
  const autoRunProp = (typeof AUTO_PIPELINE_RUNNING_PROP_ !== 'undefined') ? AUTO_PIPELINE_RUNNING_PROP_ : 'AUTO_PIPELINE_RUNNING_STATE';
  const autoRunTtl = (typeof AUTO_PIPELINE_RUNNING_TTL_MS_ !== 'undefined') ? AUTO_PIPELINE_RUNNING_TTL_MS_ : (6 * 60 * 1000);
  const autoStateProp = (typeof AUTO_PIPELINE_STATE_PROP_ !== 'undefined') ? AUTO_PIPELINE_STATE_PROP_ : 'AUTO_PIPELINE_CONTINUATION_STATE';
  const autoHandler = (typeof AUTO_PIPELINE_TRIGGER_HANDLER_ !== 'undefined') ? AUTO_PIPELINE_TRIGGER_HANDLER_ : 'runAutoPipelineContinuationTrigger';
  const delivLeaseProp = (typeof DELIVERABILITY_SYNC_LEASE_PROP !== 'undefined') ? DELIVERABILITY_SYNC_LEASE_PROP : 'DELIVERABILITY_SYNC_LEASE';
  const outreachLeaseProp = (typeof OUTREACH_BATCH_LEASE_PROP_KEY_ !== 'undefined') ? OUTREACH_BATCH_LEASE_PROP_KEY_ : 'OUTREACH_BATCH_LEASE';

  let lastResult = null;
  let runningState = null;
  let contState = null;

  try {
    const docProps = PropertiesService.getDocumentProperties().getProperties();
    if (docProps[autoLastProp]) {
      const parsedLast = JSON.parse(docProps[autoLastProp]);
      if (parsedLast && typeof parsedLast === 'object') {
        const pc = (parsedLast.counts && typeof parsedLast.counts === 'object') ? parsedLast.counts : null;
        lastResult = {
          campaignId: String(parsedLast.campaignId || ''),
          success: Boolean(parsedLast.success),
          autoScheduled: Boolean(parsedLast.autoScheduled),
          hasWarnings: Boolean(parsedLast.hasWarnings),
          tickCount: Number(parsedLast.tickCount) || 0,
          statusCode: String(parsedLast.statusCode || ''),
          counts: pc ? {
            discovered: Number(pc.discovered) || 0,
            coGreen: Number(pc.coGreen) || 0,
            coYellow: Number(pc.coYellow) || 0,
            coRed: Number(pc.coRed) || 0,
            mapped: Number(pc.mapped) || 0,
            pGreen: Number(pc.pGreen) || 0,
            pYellow: Number(pc.pYellow) || 0,
            pRed: Number(pc.pRed) || 0,
            draftsCreated: Number(pc.draftsCreated) || 0,
            slotsFreed: Number(pc.slotsFreed) || 0
          } : null,
          message: String(parsedLast.message || '').slice(0, 1500),
          updatedAt: Number(parsedLast.updatedAt) || 0
        };
      }
    }
    if (docProps[autoRunProp]) {
      const parsedRun = JSON.parse(docProps[autoRunProp]);
      if (parsedRun && parsedRun.startedAt && (now - Number(parsedRun.startedAt)) <= autoRunTtl) {
        runningState = {
          campaignId: String(parsedRun.campaignId || ''),
          tickCount: Number(parsedRun.tickCount) || 1,
          startedAt: Number(parsedRun.startedAt)
        };
      }
    }
    if (docProps[autoStateProp]) {
      const parsedCont = JSON.parse(docProps[autoStateProp]);
      if (parsedCont && parsedCont.campaignId) {
        contState = parsedCont;
      }
    }
  } catch (e) {}

  let autoContinuationTriggerActive = false;
  let hourlyDeliverabilitySyncActive = false;
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      const fn = triggers[i].getHandlerFunction();
      if (fn === autoHandler) autoContinuationTriggerActive = true;
      if (fn === 'syncEmailDeliverabilityEvents') hourlyDeliverabilitySyncActive = true;
    }
  } catch (e) {}

  let deliverabilityLease = { active: false, expiresAt: 0 };
  let outreachBatchLease = { active: false, campaignId: '', clientName: '', mode: '', expiresAt: 0 };
  try {
    const scriptProps = PropertiesService.getScriptProperties();
    const rawDeliv = scriptProps.getProperty(delivLeaseProp);
    if (rawDeliv) {
      const parsedDeliv = JSON.parse(rawDeliv);
      if (parsedDeliv && Number(parsedDeliv.expiresAt) > now) {
        deliverabilityLease = { active: true, expiresAt: Number(parsedDeliv.expiresAt) };
      }
    }
    const rawOutreach = scriptProps.getProperty(outreachLeaseProp);
    if (rawOutreach) {
      const parsedOutreach = JSON.parse(rawOutreach);
      if (parsedOutreach && Number(parsedOutreach.expiresAt) > now) {
        outreachBatchLease = {
          active: true,
          campaignId: String(parsedOutreach.campaignId || ''),
          clientName: String(parsedOutreach.clientName || ''),
          mode: String(parsedOutreach.mode || ''),
          expiresAt: Number(parsedOutreach.expiresAt)
        };
      }
    }
  } catch (e) {}

  const isRunning = Boolean(runningState && runningState.campaignId);
  const scheduledWindowValid = Boolean(
    !autoContinuationTriggerActive &&
    contState &&
    contState.scheduledAt &&
    (now - Number(contState.scheduledAt)) >= 0 &&
    (now - Number(contState.scheduledAt)) < (8 * 60 * 1000) &&
    !(lastResult && lastResult.autoScheduled === false && Number(lastResult.updatedAt) >= Number(contState.scheduledAt))
  );
  const autoScheduled = Boolean(isRunning || ((autoContinuationTriggerActive || scheduledWindowValid) && contState && contState.campaignId));

  return {
    autoPipelineStatus: {
      autoScheduled: autoScheduled,
      isRunning: isRunning,
      campaignId: isRunning
        ? runningState.campaignId
        : (autoScheduled && contState ? String(contState.campaignId || '') : ''),
      tickCount: isRunning
        ? runningState.tickCount
        : (autoScheduled && contState ? (Number(contState.tickCount) || 0) : 0),
      lastResult: lastResult
    },
    triggers: {
      hourlyDeliverabilitySyncActive: hourlyDeliverabilitySyncActive,
      autoContinuationTriggerActive: autoContinuationTriggerActive
    },
    leases: {
      deliverabilitySync: deliverabilityLease,
      outreachBatch: outreachBatchLease
    }
  };
}

/**
 * Read-only Web App Bootstrap endpoint.
 * Returns auth status, sorted Active/Inactive clients (Growth Target pinned first),
 * campaigns + configs, _jsonCorrupt state, compact AUTO_PIPELINE_LAST_RESULT,
 * and active trigger/lease states — WITHOUT mutating sheet filters.
 */
function getGrowthSignalBootstrap(clientName, campaignId) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();

  const rawActiveClients = (typeof getRegisteredClientsList_ === 'function')
    ? getRegisteredClientsList_(ss)
    : ['Growth Target'];
  const clients = sortGrowthSignalClients_(rawActiveClients);

  const rawInactiveClients = (typeof getInactiveClientsList_ === 'function')
    ? getInactiveClientsList_(ss)
    : [];
  const inactiveClients = rawInactiveClients.slice().sort(function(a, b) {
    return String(a || '').toLowerCase().localeCompare(String(b || '').toLowerCase());
  });
  const inactiveSet = {};
  inactiveClients.forEach(function(c) {
    inactiveSet[String(c || '').trim().toLowerCase()] = true;
  });

  const campaignState = readGrowthSignalCampaignState_(ss);
  const runtimeState = readGrowthSignalRuntimeState_();

  const requestedCid = String(campaignId || '').trim();
  const requestedClient = String(clientName || '').trim();
  const configsMap = campaignState.configsMap;
  const sheetActiveCid = campaignState.sheetActiveCampaignId;

  let selectedCampaignId = '';
  let selectedClientName = '';

  if (requestedCid && configsMap[requestedCid]) {
    selectedCampaignId = requestedCid;
    selectedClientName = String(configsMap[requestedCid].department || '').trim();
  } else if (requestedClient) {
    selectedClientName = requestedClient;
    if (sheetActiveCid && configsMap[sheetActiveCid] &&
        String(configsMap[sheetActiveCid].department || '').trim().toLowerCase() === requestedClient.toLowerCase()) {
      selectedCampaignId = sheetActiveCid;
    } else {
      const clientMatch = campaignState.campaigns.find(function(c) {
        return String(c.department || '').trim().toLowerCase() === requestedClient.toLowerCase();
      });
      selectedCampaignId = clientMatch ? clientMatch.id : '';
    }
  } else if (sheetActiveCid && configsMap[sheetActiveCid] &&
             !inactiveSet[String(configsMap[sheetActiveCid].department || '').trim().toLowerCase()]) {
    selectedCampaignId = sheetActiveCid;
    selectedClientName = String(configsMap[sheetActiveCid].department || '').trim();
  } else {
    selectedClientName = clients[0] || 'Growth Target';
    const firstActiveCamp = campaignState.campaigns.find(function(c) {
      return String(c.department || '').trim().toLowerCase() === selectedClientName.toLowerCase();
    }) || campaignState.campaigns.find(function(c) {
      return !inactiveSet[String(c.department || '').trim().toLowerCase()];
    });
    if (firstActiveCamp) {
      selectedCampaignId = firstActiveCamp.id;
      selectedClientName = String(firstActiveCamp.department || selectedClientName).trim();
    }
  }

  const selectedConfig = (selectedCampaignId && configsMap[selectedCampaignId]) ? configsMap[selectedCampaignId] : null;
  const isLocalClient = (typeof isLocalAgencyClient_ === 'function')
    ? isLocalAgencyClient_(selectedClientName)
    : (selectedClientName.toLowerCase() === 'growth target');
  const isSelectedClientInactive = Boolean(
    selectedClientName && inactiveSet[selectedClientName.toLowerCase()]
  );

  return {
    success: true,
    appName: GROWTH_SIGNAL_APP_NAME_,
    auth: auth,
    spreadsheet: {
      id: ss.getId(),
      name: ss.getName(),
      url: ss.getUrl()
    },
    clients: clients,
    inactiveClients: inactiveClients,
    selectedClientName: selectedClientName || clients[0] || 'Growth Target',
    selectedClientScope: isLocalClient ? 'LOCAL' : 'EXTERNAL_FAIL_CLOSED',
    isSelectedClientInactive: isSelectedClientInactive,
    campaigns: campaignState.campaigns,
    configsMap: configsMap,
    sheetActiveCampaignId: sheetActiveCid,
    selectedCampaignId: selectedCampaignId,
    selectedCampaignStatus: selectedConfig ? String(selectedConfig.status || 'Active') : '',
    _jsonCorrupt: Boolean(selectedConfig && selectedConfig._jsonCorrupt),
    _jsonError: selectedConfig ? String(selectedConfig._jsonError || '') : '',
    corruptCampaignIds: campaignState.corruptCampaignIds,
    autoPipelineStatus: runtimeState.autoPipelineStatus,
    triggers: runtimeState.triggers,
    leases: runtimeState.leases
  };
}