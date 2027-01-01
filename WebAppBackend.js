/**
 * ============================================================================
 * GROWTH SIGNAL — WEB APP API FACADE (HEADLESS BACKEND)
 * ============================================================================
 * File: WebAppBackend.js
 *
 * Powers all Growth Signal Web App screens without mutating sheet filters on
 * read-only views, without exposing raw secrets, and without storing report /
 * chart blobs in PropertiesService:
 *   1. Overview + Deliverability (Sheet D89 + non-mutating JS reconciliation)
 *   2. Discovery & Review (16-col Intel + 11-col DB + 9-col Evidence)
 *   3. Personas & Queue (>90d TTL, AW:AX provenance, Path A/B copy editor)
 *   4. Outreach / Suppressions (readiness, AY:BB sequence, Lists & Settings A:F)
 *   5. Config / Logs (Agent Settings JS-filtered guardrails, API & Exec logs)
 *   6. Report Studio (ephemeral JSON-only, single-client, cost redaction ON)
 *   7. Client & Relay Hub, Automation/Triggers/Quota & Diagnostics Suite
 * ============================================================================
 */

const WB_ALLOWED_CAMPAIGN_STATUSES_ = ['Draft', 'Active', 'Paused', 'Completed', 'Pilot Active'];

const WB_ALLOWED_SUPPRESSION_LIST_NAMES_ = [
  'Suppression - Domain',
  'Suppression - Email',
  'Suppression - Competitor Domain',
  'Suppression - Opt-Out Email',
  'Suppression - Internal Exclusion',
  'Whitelist - Verified Domain'
];

const WB_ALLOWED_SEQUENCE_STATUSES_ = [
  'Draft Only (Awaiting Email 1)',
  'Active (Next Due)',
  'Paused (Out of Office)',
  'Stopped — Replied (Action Needed)',
  'Stopped — Deferred',
  'Stopped — Referral',
  'Closed — Not Interested',
  'Suppressed - Opt-Out',
  'Suppressed - Hard Bounce',
  'Completed (3/3 Sent)'
];

// ============================================================================
// INTERNAL HELPERS (PRIVATE — NOT CALLABLE VIA google.script.run)
// ============================================================================

function wbNormKey_(str) {
  if (typeof normalizeStudioKey === 'function') return normalizeStudioKey(str);
  return String(str || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function wbIsLocalClient_(clientName) {
  if (typeof isLocalAgencyClient_ === 'function') return isLocalAgencyClient_(clientName);
  const norm = wbNormKey_(clientName);
  return norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT';
}

function wbFormatDate_(val, ss, includeTime) {
  if (val === '' || val === null || val === undefined) return '';
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
  const fmt = includeTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd';
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? '' : Utilities.formatDate(val, tz, fmt);
  }
  const s = String(val).trim();
  if (!s) return '';
  if (!includeTime && /^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  if (includeTime && /^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}/.test(s)) return s.slice(0, 19);
  const d = new Date(s);
  return isNaN(d.getTime()) ? s : Utilities.formatDate(d, tz, fmt);
}

function wbReadSheetObjects_(ss, sheetName) {
  if (!ss) return { sheet: null, headers: [], rows: [] };
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getLastColumn() < 1) {
    return { sheet: sheet, headers: [], rows: [] };
  }
  const vals = sheet.getDataRange().getValues();
  const headers = vals[0].map(function(h) { return String(h || '').trim(); });
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r.some(function(c) { return c !== '' && c !== null && c !== undefined; })) continue;
    const obj = { _rowNum: i + 1 };
    headers.forEach(function(h, idx) {
      if (h) obj[h] = r[idx];
    });
    rows.push(obj);
  }
  return { sheet: sheet, headers: headers, rows: rows };
}

function wbIsMissingFact_(val) {
  const s = String(val === null || val === undefined ? '' : val).trim().toLowerCase().replace(/[.\s;:—–-]+$/g, '');
  return !s || s === 'not found' || s === 'unknown' || s === 'n/a' || s === 'na' || s === 'none' || s === 'tbd' || s === 'unavailable';
}

function wbIsUnknownProvenance_(val) {
  const s = String(val === null || val === undefined ? '' : val).trim().toLowerCase();
  return !s || s === 'unknown' || s === 'not found' || s === 'n/a' || s === 'unknown / not found';
}

function wbCalcVerificationAge_(verifDateRaw, ss) {
  const ttlDays = (typeof APP_CONFIG !== 'undefined' && Number(APP_CONFIG.emailVerificationTtlDays) > 0)
    ? Number(APP_CONFIG.emailVerificationTtlDays)
    : 90;
  if (!verifDateRaw) {
    return { hasDate: false, isoDate: '', ageDays: null, isExpired90d: true, ttlDays: ttlDays };
  }
  const d = (verifDateRaw instanceof Date) ? verifDateRaw : new Date(verifDateRaw);
  if (isNaN(d.getTime())) {
    return { hasDate: false, isoDate: String(verifDateRaw || '').trim(), ageDays: null, isExpired90d: true, ttlDays: ttlDays };
  }
  const ageDays = Math.max(0, Math.floor((Date.now() - d.getTime()) / 86400000));
  return {
    hasDate: true,
    isoDate: wbFormatDate_(d, ss, false),
    ageDays: ageDays,
    isExpired90d: ageDays > ttlDays,
    ttlDays: ttlDays
  };
}

function wbParseCooldownInfo_(rawStatus) {
  const raw = String(rawStatus || '').trim();
  if (!raw) return { state: 'unmapped', daysRemaining: 0, dateIso: '', raw: '' };
  const dateMatch = raw.match(/(\d{4}-\d{2}-\d{2})/);
  const dateIso = dateMatch ? dateMatch[1] : '';
  const low = raw.toLowerCase();
  if (low.indexOf('failed run') >= 0) {
    return { state: 'failed', daysRemaining: 0, dateIso: dateIso, raw: raw };
  }
  if (/(stopped|max\s*retries)/i.test(raw)) {
    return { state: 'stopped', daysRemaining: 0, dateIso: dateIso, raw: raw };
  }
  if (/\b0\s*personas?\b|\bno\s+qualifying\s+personas?\b/i.test(raw)) {
    let daysRemaining = 0;
    if (dateIso) {
      const ms = Date.parse(dateIso + 'T00:00:00Z');
      if (!isNaN(ms)) {
        const cooldownDays = (typeof APP_CONFIG !== 'undefined' && Number(APP_CONFIG.zeroPersonaCooldownDays) > 0)
          ? Number(APP_CONFIG.zeroPersonaCooldownDays)
          : 30;
        const elapsedDays = Math.floor((Date.now() - ms) / 86400000);
        daysRemaining = Math.max(0, cooldownDays - elapsedDays);
      }
    }
    return {
      state: daysRemaining > 0 ? 'cooldown' : 'unmapped',
      daysRemaining: daysRemaining,
      dateIso: dateIso,
      raw: raw
    };
  }
  if (/\(0\s*valid\s*email\)/i.test(raw)) {
    return { state: 'zero_valid_email', daysRemaining: 0, dateIso: dateIso, raw: raw };
  }
  return { state: 'mapped', daysRemaining: 0, dateIso: dateIso, raw: raw };
}

function wbCountWords_(text) {
  const clean = String(text || '').trim();
  return clean ? clean.split(/\s+/).filter(Boolean).length : 0;
}

function wbHasPlaceholderOrSentinel_(subject, hook, body) {
  const combined = [subject || '', hook || '', body || ''].join('\n');
  return /(?:\[(?:name|company|title|industry|sender|date)[^\]]*\]|\{\{\s*(?:company|industry|name|first_?name)\s*\}\}|\bnot found\b|\btbd\b|\btba\b)/i.test(combined);
}

function wbIsUncertainSendError_(errText) {
  if (typeof isBlockedUncertainSendError_ === 'function') {
    return isBlockedUncertainSendError_(errText);
  }
  const u = String(errText || '').trim().toUpperCase();
  return (
    u.indexOf('IN_FLIGHT_RESERVED:') === 0 ||
    u.indexOf('DO NOT AUTO-RETRY:') === 0 ||
    u.indexOf('DISPATCHED_STATUS_WRITE_FAILED') === 0
  );
}

function wbGetProviderReadiness_(ss, clientName, campaignId) {
  const cleanClient = String(clientName || '').trim();
  const isLocal = wbIsLocalClient_(cleanClient);
  const expectedPrefix = isLocal ? '' : (
    typeof normalizeClientPropertyPrefix_ === 'function'
      ? normalizeClientPropertyPrefix_(cleanClient)
      : ('CLIENT_' + cleanClient.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_')
  );

  function hasKey(candidates) {
    if (!cleanClient || typeof resolveClientScopedSecret_ !== 'function') return false;
    try {
      const res = resolveClientScopedSecret_(
        candidates,
        { campaignId: campaignId || '', clientName: cleanClient },
        { throwOnMissing: false, allowExplicitClientWhenUnregistered: true, spreadsheet: ss }
      );
      return Boolean(res && res.key);
    } catch (e) {
      return false;
    }
  }

  const hasRelayUrl = hasKey(['GMAIL_RELAY_URL']);
  const hasRelaySecret = hasKey(['GMAIL_RELAY_SECRET']);
  const hasMsTenant = hasKey(['MS_TENANT_ID']);
  const hasMsClient = hasKey(['MS_CLIENT_ID']);
  const hasMsSecret = hasKey(['MS_CLIENT_SECRET']);

  return {
    clientName: cleanClient,
    isLocal: isLocal,
    expectedPrefix: expectedPrefix,
    hasGemini: hasKey(['GEMINI_API_KEY']),
    hasOpenAi: hasKey(['OPENAI_API_KEY']),
    hasSerper: hasKey(['SERPER_API_KEY']),
    hasSearchApiIo: hasKey(['SEARCHAPI_API_KEY']),
    hasSerpApi: hasKey(['SERPAPI_API_KEY']),
    hasCustomSearch: hasKey(['CUSTOM_SEARCH_API_KEY']),
    hasApollo: hasKey(['APOLLO_API_KEY']),
    hasHunter: hasKey(['HUNTER_API_KEY']),
    hasPdl: hasKey(['PDL_API_KEY']),
    hasCustomB2b: hasKey(['CUSTOM_B2B_API_KEY']),
    hasVerifier: hasKey(['ZEROBOUNCE_API_KEY', 'MILLIONVERIFIER_API_KEY', 'NEVERBOUNCE_API_KEY', 'CUSTOM_VERIFIER_API_KEY', 'VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY']),
    hasRelayUrl: hasRelayUrl,
    hasRelaySecret: hasRelaySecret,
    hasRelayReady: Boolean(hasRelayUrl && hasRelaySecret),
    hasMsTenant: hasMsTenant,
    hasMsClient: hasMsClient,
    hasMsSecret: hasMsSecret,
    hasMsReady: Boolean(hasMsTenant && hasMsClient && hasMsSecret),
    hasSmartlead: hasKey(['SMARTLEAD_API_KEY']),
    hasInstantly: hasKey(['INSTANTLY_API_KEY']),
    hasWebhook: hasKey(['WEBHOOK_URL', 'EMAIL_SENDER_WEBHOOK_URL']),
    hasCaslAddress: hasKey(['CASL_MAILING_ADDRESS', 'COMPANY_MAILING_ADDRESS', 'MAILING_ADDRESS'])
  };
}

function wbBuildCampaignRollupCounts_(ss, clientFilter) {
  const matchAll = (!clientFilter || clientFilter === 'All Clients' || clientFilter === '__ALL__');
  const campState = readGrowthSignalCampaignState_(ss);
  const dbRows = wbReadSheetObjects_(ss, 'Company Database').rows;
  const leadRows = wbReadSheetObjects_(ss, 'Persona Leads').rows;
  const qRows = wbReadSheetObjects_(ss, 'Prospect Review Queue').rows;

  const statsByCid = {};
  function ensureStats(cid) {
    const key = String(cid || '').trim();
    if (!statsByCid[key]) {
      statsByCid[key] = {
        discoveredTotal: 0,
        qualifiedCompanies: 0,
        activeCompanies: 0,
        personaLeads: 0,
        outreachDrafts: 0,
        suppressedBlocked: 0,
        sentCount: 0
      };
    }
    return statsByCid[key];
  }

  dbRows.forEach(function(r) {
    const cid = String(r['Campaign ID'] || '').trim();
    if (!cid) return;
    const st = String(r['Status'] || r['Qualification Result'] || '').trim().toLowerCase();
    const bucket = ensureStats(cid);
    bucket.discoveredTotal++;
    if (st !== 'disqualified') bucket.activeCompanies++;
    if (st === 'qualified') bucket.qualifiedCompanies++;
  });

  leadRows.forEach(function(r) {
    const cid = String(r['Campaign ID'] || '').trim();
    if (!cid) return;
    ensureStats(cid).personaLeads++;
  });

  qRows.forEach(function(r) {
    const cid = String(r['Campaign ID'] || '').trim();
    if (!cid) return;
    const sendSt = String(r['Send Status'] || '').trim().toLowerCase();
    const apprSt = String(r['Human Approval Status'] || '').trim().toLowerCase();
    const compSt = String(r['Compliance Status'] || '').trim().toLowerCase();
    const bucket = ensureStats(cid);
    if (sendSt === 'draft created' || sendSt === 'draft created in gmail' || sendSt === 'sent' || sendSt === 'pushed to sequencer') {
      bucket.outreachDrafts++;
    }
    if (sendSt === 'sent') {
      bucket.sentCount++;
    }
    if (apprSt.indexOf('rejected') >= 0 || apprSt.indexOf('suppression') >= 0 || compSt.indexOf('failed') === 0) {
      bucket.suppressedBlocked++;
    }
  });

  const lastModifiedByCid = {};
  const campSheetRows = wbReadSheetObjects_(ss, 'Campaigns').rows;
  campSheetRows.forEach(function(r) {
    const cid = String(r['Campaign ID'] || '').trim();
    if (cid) lastModifiedByCid[cid] = wbFormatDate_(r['Last Modified'], ss, true);
  });

  return campState.campaigns
    .filter(function(c) {
      return matchAll || String(c.department || '').trim().toLowerCase() === String(clientFilter || '').trim().toLowerCase();
    })
    .map(function(c) {
      const cfg = campState.configsMap[c.id] || {};
      const st = statsByCid[c.id] || {
        discoveredTotal: 0, qualifiedCompanies: 0, activeCompanies: 0,
        personaLeads: 0, outreachDrafts: 0, suppressedBlocked: 0, sentCount: 0
      };
      return {
        id: c.id,
        name: c.name,
        department: c.department,
        status: c.status,
        workflowMode: c.workflowMode,
        _jsonCorrupt: Boolean(c._jsonCorrupt),
        discoveryLimit: Number(cfg.limit) || 5,
        companiesFound: st.discoveredTotal,
        activeCompanies: st.activeCompanies,
        qualifiedCompanies: st.qualifiedCompanies,
        personaLeads: st.personaLeads,
        outreachDraftsCreated: st.outreachDrafts,
        suppressedBlocked: st.suppressedBlocked,
        sentCount: st.sentCount,
        lastRun: lastModifiedByCid[c.id] || ''
      };
    });
}

function wbPaginate_(items, page, pageSize) {
  const safeSize = Math.max(10, Math.min(200, parseInt(pageSize, 10) || 25));
  const totalRows = items.length;
  const totalPages = Math.max(1, Math.ceil(totalRows / safeSize));
  const safePage = Math.max(1, Math.min(parseInt(page, 10) || 1, totalPages));
  const start = (safePage - 1) * safeSize;
  return {
    totalRows: totalRows,
    page: safePage,
    pageSize: safeSize,
    totalPages: totalPages,
    rows: items.slice(start, start + safeSize)
  };
}

// ============================================================================
// 1. OVERVIEW + DELIVERABILITY (RECONCILED / MISMATCH)
// ============================================================================

function getOverviewAndDeliverabilityPage(filters, pagination) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const f = (filters && typeof filters === 'object') ? filters : {};
  const p = (pagination && typeof pagination === 'object') ? pagination : {};

  const clientFilter = String(f.clientFilter || 'All Clients').trim();
  const campaignFilter = String(f.campaignFilter || 'All Campaigns').trim();
  const activeClientForBudget = (clientFilter && clientFilter !== 'All Clients' && clientFilter !== '__ALL__')
    ? clientFilter
    : '';

  const rollup = wbBuildCampaignRollupCounts_(ss, clientFilter);
  const selectedCampaignStats = (campaignFilter && campaignFilter !== 'All Campaigns' && campaignFilter !== '__ALL__')
    ? (rollup.find(function(r) { return r.id.toLowerCase() === campaignFilter.toLowerCase(); }) || null)
    : null;

  const deliverability = (typeof getDeliverabilityOverviewAndEvents_ === 'function')
    ? getDeliverabilityOverviewAndEvents_(ss, clientFilter, campaignFilter, {
        eventType: f.eventType || '',
        search: f.search || '',
        page: p.page || 1,
        pageSize: p.pageSize || 25
      })
    : { success: false, error: 'getDeliverabilityOverviewAndEvents_ not loaded.' };

  let budget = null;
  if (activeClientForBudget && typeof getClientBudgetSummary_ === 'function') {
    try {
      const bSum = getClientBudgetSummary_(
        selectedCampaignStats ? selectedCampaignStats.id : '',
        activeClientForBudget,
        ss,
        { allowExplicitClientWhenUnregistered: true }
      );
      budget = {
        clientName: bSum.clientName,
        dailyCap: bSum.dailyCap,
        todaySpend: bSum.todaySpend,
        reservedSpend: bSum.reservedSpend,
        effectiveSpend: bSum.effectiveSpend,
        remainingUsd: bSum.remainingUsd,
        callsToday: bSum.callsToday,
        isOverCap: bSum.isOverCap,
        capSource: bSum.capSource
      };
    } catch (e) {
      budget = { error: e.message };
    }
  }

  const runtime = readGrowthSignalRuntimeState_();
  const readiness = activeClientForBudget
    ? wbGetProviderReadiness_(ss, activeClientForBudget, selectedCampaignStats ? selectedCampaignStats.id : '')
    : null;

  return {
    success: true,
    clientFilter: clientFilter,
    campaignFilter: campaignFilter,
    selectedCampaignStats: selectedCampaignStats,
    rollup: rollup,
    deliverability: deliverability,
    budget: budget,
    providerReadiness: readiness,
    autoPipelineStatus: runtime.autoPipelineStatus,
    triggers: runtime.triggers,
    leases: runtime.leases
  };
}

function updateCampaignStatusFromWebApp(campaignId, newStatus) {
  const auth = assertWebAppAuthorizedUser_();
  const cid = String(campaignId || '').trim();
  const desired = String(newStatus || '').trim();
  if (!cid) throw new Error('Campaign ID is required.');
  if (WB_ALLOWED_CAMPAIGN_STATUSES_.indexOf(desired) < 0) {
    throw new Error('Invalid campaign status "' + desired + '". Allowed: ' + WB_ALLOWED_CAMPAIGN_STATUSES_.join(', '));
  }

  const ss = getMasterSpreadsheet_();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Spreadsheet is busy. Please retry shortly.');
  }

  try {
    const campSheet = ss.getSheetByName('Campaigns');
    if (!campSheet || campSheet.getLastRow() <= 1) {
      throw new Error('Campaigns tab has no rows.');
    }
    const headers = campSheet.getRange(1, 1, 1, campSheet.getLastColumn()).getDisplayValues()[0].map(wbNormKey_);
    const idCol = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') + 1 : 1;
    const statusCol = headers.indexOf('STATUS') >= 0 ? headers.indexOf('STATUS') + 1 : 4;
    const modCol = headers.indexOf('LASTMODIFIED') >= 0 ? headers.indexOf('LASTMODIFIED') + 1 : 28;
    const ids = campSheet.getRange(2, idCol, campSheet.getLastRow() - 1, 1).getValues();
    let targetRow = -1;
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim().toLowerCase() === cid.toLowerCase()) {
        targetRow = i + 2;
        break;
      }
    }
    if (targetRow < 2) {
      throw new Error('Campaign "' + cid + '" not found in Campaigns tab.');
    }

    campSheet.getRange(targetRow, statusCol).setValue(desired);
    if (modCol > 0 && modCol <= campSheet.getLastColumn()) {
      campSheet.getRange(targetRow, modCol).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(wbFormatDate_(new Date(), ss, true));
    }

    if (typeof updateDashboardStatusOnly_ === 'function') {
      const activeCid = (typeof getStudioActiveCampaignId_ === 'function') ? getStudioActiveCampaignId_() : '';
      updateDashboardStatusOnly_(cid, desired, Boolean(activeCid && activeCid.toLowerCase() === cid.toLowerCase()));
    }

    let autoCancelled = false;
    const low = desired.toLowerCase();
    if (low === 'paused' || low === 'completed' || low === 'draft') {
      if (typeof cancelAutoPipelineIfMatching_ === 'function') {
        autoCancelled = cancelAutoPipelineIfMatching_(
          ss,
          cid,
          '',
          'Campaign "' + cid + '" status changed to "' + desired + '" via Growth Signal — Auto continuation cancelled.'
        );
      }
    }

    if (typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(ss, cid, 'CAMPAIGN_STATUS_UPDATED', desired, 'SUCCESS', 'Updated by ' + auth.email + ' via Growth Signal Web App' + (autoCancelled ? ' (Auto trigger cancelled).' : '.'));
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      campaignId: cid,
      status: desired,
      autoCancelled: autoCancelled,
      message: 'Campaign "' + cid + '" status updated to "' + desired + '"' + (autoCancelled ? ' (scheduled Auto Pipeline stopped).' : '.')
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function setMasterSheetActiveCampaign(campaignId) {
  assertWebAppAuthorizedUser_();
  return selectAndActivateCampaign(campaignId);
}

function syncDeliverabilitySheetFilters(clientFilter, campaignFilter) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  syncDeliverabilityTabFilters_(ss, clientFilter, campaignFilter);
  SpreadsheetApp.flush();
  return { success: true, message: 'Master Sheet Email Deliverability filters synced to ' + (clientFilter || 'All Clients') + ' | ' + (campaignFilter || 'All Campaigns') + '.' };
}

// ============================================================================
// 2. DISCOVERY & REVIEW (16-COL INTEL + 11-COL DB + 9-COL EVIDENCE)
// ============================================================================

function getDiscoveryPage(campaignId, filters, pagination) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required.');
  const cidLow = cid.toLowerCase();
  const f = (filters && typeof filters === 'object') ? filters : {};
  const p = (pagination && typeof pagination === 'object') ? pagination : {};

  const campState = readGrowthSignalCampaignState_(ss);
  const cfg = campState.configsMap[cid] || {};
  const companyLimit = Number(cfg.limit) || 5;

  const dbData = wbReadSheetObjects_(ss, 'Company Database').rows.filter(function(r) {
    return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow;
  });
  const intelData = wbReadSheetObjects_(ss, 'Company Intelligence').rows.filter(function(r) {
    return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow;
  });
  const evData = wbReadSheetObjects_(ss, 'Research Evidence').rows.filter(function(r) {
    return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow;
  });

  const dbById = {};
  const dbByName = {};
  dbData.forEach(function(r) {
    const id = String(r['Company ID'] || '').trim().toLowerCase();
    const nm = String(r['Company Name'] || '').trim().toLowerCase();
    if (id) dbById[id] = r;
    if (nm) dbByName[nm] = r;
  });

  const evCountByName = {};
  evData.forEach(function(r) {
    if (String(r['Entity Type'] || '').trim().toLowerCase() !== 'company') return;
    const ent = String(r['Entity Name'] || '').trim().toLowerCase();
    if (ent) evCountByName[ent] = (evCountByName[ent] || 0) + 1;
  });

  const seenDbKeys = {};
  const merged = [];

  intelData.forEach(function(intel) {
    const compId = String(intel['Company ID'] || '').trim();
    const compName = String(intel['Company Name'] || '').trim();
    const idLow = compId.toLowerCase();
    const nmLow = compName.toLowerCase();
    const dbRow = (idLow && dbById[idLow]) || (nmLow && dbByName[nmLow]) || null;
    if (dbRow) {
      seenDbKeys[String(dbRow['Company ID'] || '').trim().toLowerCase()] = true;
    }

    const humanStatus = String(intel['Human Review Status'] || 'Pending').trim();
    const dbStatus = String((dbRow && (dbRow['Status'] || dbRow['Qualification Result'])) || '').trim();
    const verifStatus = String(intel['Verification Status'] || '').trim();
    const triggers = String(intel['Business Triggers'] || '').trim();
    const opp = String(intel['Company Opportunity'] || '').trim();
    const rationale = String(intel['Company Score Rationale'] || '').trim();
    const rawScore = intel['Company Opportunity Score'];
    const score = (rawScore !== '' && rawScore !== null && rawScore !== undefined && isFinite(Number(rawScore)))
      ? Number(rawScore)
      : null;
    const cooldown = wbParseCooldownInfo_(dbRow ? dbRow['Persona Mapping Status'] : '');

    merged.push({
      companyId: compId || ('ROW-' + intel._rowNum),
      companyName: compName,
      domain: dbRow ? String(dbRow['Domain'] || '').trim() : '',
      country: String(intel['Country'] || '').trim(),
      industry: String(intel['Industry'] || '').trim(),
      companySize: String(intel['Company Size'] || '').trim(),
      businessTriggers: triggers,
      score: score,
      companyOpportunity: opp,
      evidenceUrls: String(intel['Evidence URLs'] || '').trim(),
      evidenceCheckedDate: wbFormatDate_(intel['Evidence Checked Date'], ss, false),
      verificationStatus: verifStatus,
      humanReviewStatus: humanStatus,
      dbStatus: dbStatus,
      personaMappingStatus: dbRow ? String(dbRow['Persona Mapping Status'] || '').trim() : '',
      cooldownInfo: cooldown,
      lastEnrichedAt: wbFormatDate_(intel['Last Enriched At'], ss, true),
      rationale: rationale,
      discoveryMethod: dbRow ? String(dbRow['Discovery Method'] || '').trim() : '',
      discoveryDate: dbRow ? wbFormatDate_(dbRow['Discovery Date'], ss, false) : '',
      evidenceCount: evCountByName[nmLow] || 0,
      option2aEligible: (humanStatus.toLowerCase() === 'accepted' && dbStatus.toLowerCase() === 'qualified'),
      option2aGateMismatch: (
        (humanStatus.toLowerCase() === 'accepted' && dbStatus.toLowerCase() !== 'qualified') ||
        (humanStatus.toLowerCase() !== 'accepted' && dbStatus.toLowerCase() === 'qualified' && humanStatus.toLowerCase() === 'rejected')
      ),
      isPathBLowEvidence: wbIsMissingFact_(triggers),
      isDirectCompetitor: (opp.toLowerCase().indexOf('direct competitor') >= 0 || rationale.toLowerCase().indexOf('disqualified: direct competitor') >= 0)
    });
  });

  // Include any Company Database rows missing from Company Intelligence
  dbData.forEach(function(dbRow) {
    const id = String(dbRow['Company ID'] || '').trim();
    if (seenDbKeys[id.toLowerCase()]) return;
    const dbStatus = String(dbRow['Status'] || '').trim();
    merged.push({
      companyId: id || ('DB-ROW-' + dbRow._rowNum),
      companyName: String(dbRow['Company Name'] || '').trim(),
      domain: String(dbRow['Domain'] || '').trim(),
      country: String(dbRow['Country'] || '').trim(),
      industry: String(dbRow['Industry'] || '').trim(),
      companySize: String(dbRow['Employee Size'] || '').trim(),
      businessTriggers: 'Not found',
      score: null,
      companyOpportunity: '',
      evidenceUrls: '',
      evidenceCheckedDate: '',
      verificationStatus: 'Unverified',
      humanReviewStatus: 'Pending',
      dbStatus: dbStatus,
      personaMappingStatus: String(dbRow['Persona Mapping Status'] || '').trim(),
      cooldownInfo: wbParseCooldownInfo_(dbRow['Persona Mapping Status']),
      lastEnrichedAt: '',
      rationale: '',
      discoveryMethod: String(dbRow['Discovery Method'] || '').trim(),
      discoveryDate: wbFormatDate_(dbRow['Discovery Date'], ss, false),
      evidenceCount: evCountByName[String(dbRow['Company Name'] || '').trim().toLowerCase()] || 0,
      option2aEligible: false,
      option2aGateMismatch: (dbStatus.toLowerCase() === 'qualified'),
      isPathBLowEvidence: true,
      isDirectCompetitor: false
    });
  });

  const activeTotal = dbData.filter(function(r) {
    return String(r['Status'] || '').trim().toLowerCase() !== 'disqualified';
  }).length;

  const summary = {
    totalRows: merged.length,
    activeTotal: activeTotal,
    companyLimit: companyLimit,
    remainingNeeded: Math.max(0, companyLimit - activeTotal),
    batchTarget: Math.min(8, Math.max(0, companyLimit - activeTotal)),
    acceptedReadyCount: merged.filter(function(m) { return m.option2aEligible; }).length,
    pendingHumanCount: merged.filter(function(m) { return m.humanReviewStatus.toLowerCase() === 'pending'; }).length,
    rejectedCount: merged.filter(function(m) { return m.humanReviewStatus.toLowerCase() === 'rejected'; }).length,
    option2aMismatchCount: merged.filter(function(m) { return m.option2aGateMismatch; }).length,
    cooldownCount: merged.filter(function(m) { return m.cooldownInfo.state === 'cooldown'; }).length,
    failedRunCount: merged.filter(function(m) { return m.cooldownInfo.state === 'failed'; }).length,
    pathBCount: merged.filter(function(m) { return m.isPathBLowEvidence; }).length,
    fitWeights: { bn: Number(cfg.weightBusinessNeedFit) || 60, icp: Number(cfg.weightIcpFit) || 40 },
    minCompanyScore: Number(cfg.minCompanyScore) || 80
  };

  const humanF = String(f.humanStatus || '').trim().toLowerCase();
  const dbF = String(f.dbStatus || '').trim().toLowerCase();
  const verifF = String(f.verificationStatus || '').trim().toLowerCase();
  const mapF = String(f.mappingState || '').trim().toLowerCase();
  const minScoreF = (f.minScore !== undefined && f.minScore !== '') ? Number(f.minScore) : null;
  const searchF = String(f.search || '').trim().toLowerCase();

  const filtered = merged.filter(function(m) {
    if (humanF && m.humanReviewStatus.toLowerCase() !== humanF) return false;
    if (dbF && m.dbStatus.toLowerCase() !== dbF) return false;
    if (verifF && m.verificationStatus.toLowerCase() !== verifF) return false;
    if (mapF && m.cooldownInfo.state !== mapF) return false;
    if (minScoreF !== null && isFinite(minScoreF) && (m.score === null || m.score < minScoreF)) return false;
    if (searchF) {
      const hay = (m.companyName + ' ' + m.domain + ' ' + m.country + ' ' + m.industry + ' ' + m.businessTriggers + ' ' + m.companyOpportunity).toLowerCase();
      if (hay.indexOf(searchF) < 0) return false;
    }
    return true;
  });

  filtered.sort(function(a, b) {
    return (b.score === null ? -1 : b.score) - (a.score === null ? -1 : a.score);
  });

  return {
    success: true,
    campaignId: cid,
    summary: summary,
    page: wbPaginate_(filtered, p.page || 1, p.pageSize || 25)
  };
}

function getCompanyEvidenceDetail(campaignId, companyId, companyName) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cidLow = String(campaignId || '').trim().toLowerCase();
  const idLow = String(companyId || '').trim().toLowerCase();
  const nmLow = String(companyName || '').trim().toLowerCase();

  const intel = wbReadSheetObjects_(ss, 'Company Intelligence').rows.find(function(r) {
    if (String(r['Campaign ID'] || '').trim().toLowerCase() !== cidLow) return false;
    return (idLow && String(r['Company ID'] || '').trim().toLowerCase() === idLow) ||
      (nmLow && String(r['Company Name'] || '').trim().toLowerCase() === nmLow);
  }) || null;

  const targetName = nmLow || (intel ? String(intel['Company Name'] || '').trim().toLowerCase() : '');
  const dbRow = wbReadSheetObjects_(ss, 'Company Database').rows.find(function(r) {
    if (String(r['Campaign ID'] || '').trim().toLowerCase() !== cidLow) return false;
    return (idLow && String(r['Company ID'] || '').trim().toLowerCase() === idLow) ||
      (targetName && String(r['Company Name'] || '').trim().toLowerCase() === targetName);
  }) || null;

  const finalName = targetName || (dbRow ? String(dbRow['Company Name'] || '').trim().toLowerCase() : '');
  const evidence = wbReadSheetObjects_(ss, 'Research Evidence').rows
    .filter(function(r) {
      if (String(r['Campaign ID'] || '').trim().toLowerCase() !== cidLow) return false;
      const ent = String(r['Entity Name'] || '').trim().toLowerCase();
      return Boolean(finalName && ent && (ent === finalName || ent.indexOf(finalName) >= 0));
    })
    .map(function(r) {
      return {
        evidenceId: String(r['Evidence ID'] || '').trim(),
        entityName: String(r['Entity Name'] || '').trim(),
        entityType: String(r['Entity Type'] || '').trim(),
        queryUsed: String(r['Search Query Used'] || '').trim(),
        url: String(r['Grounding Evidence URL'] || '').trim(),
        snippet: String(r['Extracted Snippet / Signal'] || '').trim(),
        verificationScore: String(r['Verification Score'] || '').trim(),
        dateCaptured: wbFormatDate_(r['Date Captured'], ss, true)
      };
    });

  return {
    success: true,
    campaignId: campaignId,
    company: intel ? {
      companyId: String(intel['Company ID'] || '').trim(),
      companyName: String(intel['Company Name'] || '').trim(),
      country: String(intel['Country'] || '').trim(),
      industry: String(intel['Industry'] || '').trim(),
      companySize: String(intel['Company Size'] || '').trim(),
      businessTriggers: String(intel['Business Triggers'] || '').trim(),
      score: intel['Company Opportunity Score'],
      companyOpportunity: String(intel['Company Opportunity'] || '').trim(),
      evidenceUrls: String(intel['Evidence URLs'] || '').split(/\r?\n+/).map(function(u) { return u.trim(); }).filter(Boolean),
      evidenceCheckedDate: wbFormatDate_(intel['Evidence Checked Date'], ss, false),
      verificationStatus: String(intel['Verification Status'] || '').trim(),
      humanReviewStatus: String(intel['Human Review Status'] || '').trim(),
      lastEnrichedAt: wbFormatDate_(intel['Last Enriched At'], ss, true),
      rationale: String(intel['Company Score Rationale'] || '').trim()
    } : null,
    database: dbRow ? {
      domain: String(dbRow['Domain'] || '').trim(),
      status: String(dbRow['Status'] || '').trim(),
      discoveryMethod: String(dbRow['Discovery Method'] || '').trim(),
      discoveryDate: wbFormatDate_(dbRow['Discovery Date'], ss, false),
      personaMappingStatus: String(dbRow['Persona Mapping Status'] || '').trim()
    } : null,
    evidence: evidence
  };
}

function clearCompanyPersonaMappingStatus(campaignId, companyIds) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cid = String(campaignId || '').trim();
  const cidLow = cid.toLowerCase();
  const ids = (Array.isArray(companyIds) ? companyIds : [companyIds]).map(function(x) {
    return String(x || '').trim().toLowerCase();
  }).filter(Boolean);
  if (!cid || ids.length === 0) {
    return { success: false, clearedCount: 0, message: 'Campaign ID and Company ID(s) required.' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Spreadsheet busy — retry shortly.');
  try {
    const dbSheet = ss.getSheetByName('Company Database');
    if (!dbSheet || dbSheet.getLastRow() <= 1) return { success: false, clearedCount: 0, message: 'No rows in Company Database.' };
    const headers = dbSheet.getRange(1, 1, 1, dbSheet.getLastColumn()).getDisplayValues()[0].map(wbNormKey_);
    const campCol = headers.indexOf('CAMPAIGNID');
    const idCol = headers.indexOf('COMPANYID');
    const mapCol = headers.indexOf('PERSONAMAPPINGSTATUS');
    if (campCol < 0 || idCol < 0 || mapCol < 0) throw new Error('Required Company Database columns missing.');

    const rows = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, dbSheet.getLastColumn()).getValues();
    let cleared = 0;
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][campCol] || '').trim().toLowerCase() !== cidLow) continue;
      if (ids.indexOf(String(rows[i][idCol] || '').trim().toLowerCase()) < 0) continue;
      if (String(rows[i][mapCol] || '').trim() !== '') {
        dbSheet.getRange(i + 2, mapCol + 1).setValue('');
        cleared++;
      }
    }
    if (cleared > 0 && typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(ss, cid, 'MANUAL_COOLDOWN_CLEARED', cleared + ' company(s)', 'INFO', 'Cleared Persona Mapping Status via Growth Signal by ' + auth.email);
    }
    SpreadsheetApp.flush();
    return { success: true, clearedCount: cleared, message: 'Cleared Persona Mapping Status on ' + cleared + ' company record(s) — ready to retry Step 2.' };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// ============================================================================
// 3. PERSONAS & QUEUE (>90d TTL, AW:AX PROVENANCE, EMAIL 1 EDITOR)
// ============================================================================

function getPersonasAndQueuePage(campaignId, viewMode, filters, pagination) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required.');
  const cidLow = cid.toLowerCase();
  const mode = String(viewMode || 'queue').trim().toLowerCase() === 'personas' ? 'personas' : 'queue';
  const f = (filters && typeof filters === 'object') ? filters : {};
  const p = (pagination && typeof pagination === 'object') ? pagination : {};
  const searchF = String(f.search || '').trim().toLowerCase();

  if (mode === 'personas') {
    const pRows = wbReadSheetObjects_(ss, 'Persona Leads').rows
      .filter(function(r) { return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow; })
      .map(function(r) {
        const verifAge = wbCalcVerificationAge_(r['Email Verification Date'], ss);
        return {
          rowKey: 'PL-' + r._rowNum,
          personaId: String(r['Persona ID'] || '').trim(),
          companyId: String(r['Company ID'] || '').trim(),
          companyName: String(r['Company Name'] || '').trim(),
          industry: String(r['Industry'] || '').trim(),
          name: String(r['Name'] || '').trim(),
          title: String(r['Title'] || '').trim(),
          personaType: String(r['Persona Type'] || '').trim(),
          linkedinUrl: String(r['LinkedIn URL'] || '').trim(),
          signal: String(r['Signal'] || '').trim(),
          signalDate: wbFormatDate_(r['Signal Date'], ss, false) || String(r['Signal Date'] || ''),
          evidenceUrl: String(r['Evidence URL'] || '').trim(),
          buyingSignal: String(r['Buying Signal'] || '').trim(),
          confidence: String(r['Confidence'] || '').trim(),
          fitScore: Number(r['Persona Fit Score']) || 0,
          reviewStatus: String(r['Review Status'] || '').trim(),
          businessEmail: String(r['Business Email'] || '').trim(),
          emailDiscoveryMethod: String(r['Email Discovery Method'] || '').trim(),
          emailVerificationStatus: String(r['Email Verification Status'] || '').trim(),
          verifAge: verifAge,
          emailVerificationProvider: String(r['Email Verification Provider'] || '').trim(),
          emailVerificationNotes: String(r['Email Verification Notes'] || '').trim()
        };
      })
      .filter(function(row) {
        if (f.reviewStatus && row.reviewStatus.toLowerCase() !== String(f.reviewStatus).toLowerCase()) return false;
        if (f.verifStatus && row.emailVerificationStatus.toLowerCase() !== String(f.verifStatus).toLowerCase()) return false;
        if (f.ttlFilter === 'expired' && !row.verifAge.isExpired90d) return false;
        if (f.ttlFilter === 'fresh' && row.verifAge.isExpired90d) return false;
        if (searchF) {
          const hay = (row.name + ' ' + row.title + ' ' + row.companyName + ' ' + row.businessEmail).toLowerCase();
          if (hay.indexOf(searchF) < 0) return false;
        }
        return true;
      });
    return {
      success: true,
      campaignId: cid,
      viewMode: 'personas',
      summary: { totalRows: pRows.length },
      page: wbPaginate_(pRows, p.page || 1, p.pageSize || 25)
    };
  }

  // Queue mode (54 cols A:BB)
  const qObj = wbReadSheetObjects_(ss, 'Prospect Review Queue');
  const campClient = (typeof resolveCampaignClientName_ === 'function')
    ? resolveCampaignClientName_(cid, '', ss, { throwOnMismatch: false })
    : '';
  const suppressionRules = (typeof getApprovalSuppressionRules_ === 'function')
    ? getApprovalSuppressionRules_(ss)
    : { domains: {}, emails: {} };
  const hNorm = qObj.headers.map(wbNormKey_);
  const guardColMap = {
    email: hNorm.indexOf('BUSINESSEMAIL') + 1,
    emailVerif: hNorm.indexOf('EMAILVERIFICATIONSTATUS') + 1,
    sendStatus: hNorm.indexOf('SENDSTATUS') + 1,
    approvalStatus: hNorm.indexOf('HUMANAPPROVALSTATUS') + 1,
    compliance: hNorm.indexOf('COMPLIANCESTATUS') + 1,
    suppression: hNorm.indexOf('SUPPRESSIONCHECK') + 1
  };
  const qRawRows = qObj.sheet && qObj.sheet.getLastRow() > 1
    ? qObj.sheet.getRange(2, 1, qObj.sheet.getLastRow() - 1, qObj.headers.length).getValues()
    : [];

  const allQueue = qObj.rows
    .filter(function(r) { return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow; })
    .map(function(r) {
      const verifAge = wbCalcVerificationAge_(r['Email Verification Date'], ss);
      const juris = String(r['Jurisdiction'] || '').trim();
      const basis = String(r['Lawful Basis / Provenance'] || '').trim();
      const hook = String(r['Personalized Hook'] || '').trim();
      const subj = String(r['Draft Subject'] || '').trim();
      const body = String(r['Draft Email'] || '').trim();
      const sendErr = String(r['Send Error'] || '').trim();
      const rawArr = qRawRows[r._rowNum - 2] || [];
      const approvalBlockReason = (typeof getProspectApprovalBlockReason_ === 'function')
        ? getProspectApprovalBlockReason_(rawArr, guardColMap, suppressionRules, campClient)
        : '';

      return {
        rowNum: r._rowNum,
        rowKey: 'ROW-' + r._rowNum,
        personaId: String(r['Persona ID'] || '').trim(),
        companyId: String(r['Company ID'] || '').trim(),
        companyName: String(r['Company Name'] || '').trim(),
        name: String(r['Name'] || '').trim(),
        title: String(r['Title'] || '').trim(),
        personaType: String(r['Persona Type'] || '').trim(),
        country: String(r['Country'] || '').trim(),
        industry: String(r['Industry'] || '').trim(),
        businessEmail: String(r['Business Email'] || '').trim(),
        linkedinUrl: String(r['LinkedIn URL'] || '').trim(),
        companyScore: Number(r['Company Opportunity Score']) || 0,
        fitScore: Number(r['Persona Fit Score']) || 0,
        buyingSignal: String(r['Buying Signal'] || '').trim(),
        priorityScore: Number(r['Priority Score']) || 0,
        priorityTier: String(r['Priority Tier'] || '').trim(),
        emailDiscoveryMethod: String(r['Email Discovery Method'] || '').trim(),
        emailSourceUrl: String(r['Email Source URL'] || '').trim(),
        emailVerificationStatus: String(r['Email Verification Status'] || '').trim(),
        verifAge: verifAge,
        emailVerificationProvider: String(r['Email Verification Provider'] || '').trim(),
        emailVerificationNotes: String(r['Email Verification Notes'] || '').trim(),
        reviewStatus: String(r['Review Status'] || '').trim(),
        reviewer: String(r['Reviewer'] || '').trim(),
        reviewerNotes: String(r['Reviewer Notes'] || '').trim(),
        reviewedAt: wbFormatDate_(r['Reviewed At'], ss, true),
        humanApprovalStatus: String(r['Human Approval Status'] || '').trim(),
        sendStatus: String(r['Send Status'] || '').trim(),
        sentAt: wbFormatDate_(r['Sent At'], ss, true),
        sendError: sendErr,
        complianceStatus: String(r['Compliance Status'] || '').trim(),
        suppressionCheck: String(r['Suppression Check'] || '').trim(),
        dispatchMode: String(r['Dispatch Mode'] || '').trim(),
        threadMsgId: String(r['Thread / Message ID'] || '').trim(),
        draftCreatedAt: wbFormatDate_(r['Draft Created At'], ss, true),
        draftSubject: subj,
        draftEmail: body,
        personalizedHook: hook,
        evidenceUrls: String(r['Evidence URLs'] || '').trim(),
        jurisdiction: juris,
        lawfulBasis: basis,
        missingJurisdiction: wbIsUnknownProvenance_(juris),
        missingLawfulBasis: wbIsUnknownProvenance_(basis),
        emailPath: hook ? 'Path A' : 'Path B',
        wordCount: wbCountWords_(body),
        hasPlaceholderOrSentinel: wbHasPlaceholderOrSentinel_(subj, hook, body),
        isDoNotAutoRetry: wbIsUncertainSendError_(sendErr),
        approvalBlockReason: approvalBlockReason,
        sequenceStep: parseInt(r['Sequence Step'], 10) || 0,
        sequenceStatus: String(r['Sequence Status'] || '').trim(),
        nextFollowUpDue: wbFormatDate_(r['Next Follow-Up Due'], ss, false),
        replySequenceNote: String(r['Reply / Sequence Note'] || '').trim()
      };
    });

  const summary = {
    totalRows: allQueue.length,
    approvedCount: allQueue.filter(function(r) { return r.reviewStatus === 'Approved'; }).length,
    needsReviewCount: allQueue.filter(function(r) { return r.reviewStatus === 'Needs Review'; }).length,
    rejectedCount: allQueue.filter(function(r) { return r.reviewStatus === 'Rejected'; }).length,
    validEmailCount: allQueue.filter(function(r) { return r.emailVerificationStatus.toLowerCase() === 'valid'; }).length,
    expired90dCount: allQueue.filter(function(r) { return r.verifAge.isExpired90d && r.businessEmail; }).length,
    unverifiedCount: allQueue.filter(function(r) {
      const s = r.emailVerificationStatus.toLowerCase();
      return !s || s === 'unverified';
    }).length,
    missingAwAxCount: allQueue.filter(function(r) { return r.missingJurisdiction || r.missingLawfulBasis; }).length,
    pathACount: allQueue.filter(function(r) { return r.emailPath === 'Path A'; }).length,
    pathBCount: allQueue.filter(function(r) { return r.emailPath === 'Path B'; }).length
  };

  const filtered = allQueue.filter(function(r) {
    if (f.reviewStatus && r.reviewStatus.toLowerCase() !== String(f.reviewStatus).toLowerCase()) return false;
    if (f.sendStatus && r.sendStatus.toLowerCase() !== String(f.sendStatus).toLowerCase()) return false;
    if (f.verifStatus && r.emailVerificationStatus.toLowerCase() !== String(f.verifStatus).toLowerCase()) return false;
    if (f.ttlFilter === 'expired' && !r.verifAge.isExpired90d) return false;
    if (f.ttlFilter === 'fresh' && r.verifAge.isExpired90d) return false;
    if (f.provenanceFilter === 'missing' && !(r.missingJurisdiction || r.missingLawfulBasis)) return false;
    if (f.provenanceFilter === 'complete' && (r.missingJurisdiction || r.missingLawfulBasis)) return false;
    if (f.emailPathFilter === 'path_a' && r.emailPath !== 'Path A') return false;
    if (f.emailPathFilter === 'path_b' && r.emailPath !== 'Path B') return false;
    if (f.seqStatus && r.sequenceStatus !== String(f.seqStatus)) return false;
    if (searchF) {
      const hay = (r.name + ' ' + r.title + ' ' + r.companyName + ' ' + r.businessEmail + ' ' + r.draftSubject + ' ' + r.replySequenceNote).toLowerCase();
      if (hay.indexOf(searchF) < 0) return false;
    }
    return true;
  });

  filtered.sort(function(a, b) { return b.priorityScore - a.priorityScore; });

  return {
    success: true,
    campaignId: cid,
    viewMode: 'queue',
    summary: summary,
    allowedSequenceStatuses: WB_ALLOWED_SEQUENCE_STATUSES_,
    page: wbPaginate_(filtered, p.page || 1, p.pageSize || 25)
  };
}

function updateProspectQueueRow(campaignId, rowIdentifier, patch) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cid = String(campaignId || '').trim();
  const identLow = String(rowIdentifier || '').trim().toLowerCase();
  const updates = (patch && typeof patch === 'object') ? patch : {};
  if (!cid || !identLow) throw new Error('Campaign ID and row identifier are required.');

  if (updates.sequenceStatus !== undefined && updates.sequenceStatus !== '' &&
      WB_ALLOWED_SEQUENCE_STATUSES_.indexOf(String(updates.sequenceStatus)) < 0) {
    throw new Error('Invalid Sequence Status "' + updates.sequenceStatus + '".');
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Spreadsheet busy — retry shortly.');

  try {
    const qSheet = ss.getSheetByName('Prospect Review Queue');
    if (!qSheet || qSheet.getLastRow() <= 1) throw new Error('Prospect Review Queue has no rows.');
    const headers = qSheet.getRange(1, 1, 1, qSheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim();
    });
    const campCol = headers.indexOf('Campaign ID');
    const pidCol = headers.indexOf('Persona ID');
    const emailCol = headers.indexOf('Business Email');
    if (campCol < 0) throw new Error('Campaign ID column missing in Prospect Review Queue.');

    const rows = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, headers.length).getValues();
    let targetRow = -1;
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][campCol] || '').trim().toLowerCase() !== cid.toLowerCase()) continue;
      const rNum = i + 2;
      const rPid = pidCol >= 0 ? String(rows[i][pidCol] || '').trim().toLowerCase() : '';
      const rEmail = emailCol >= 0 ? String(rows[i][emailCol] || '').trim().toLowerCase() : '';
      if (identLow === ('row-' + rNum) || (rPid && identLow === rPid) || (rEmail && identLow === rEmail)) {
        targetRow = rNum;
        break;
      }
    }
    if (targetRow < 2) throw new Error('Matching prospect row not found in campaign "' + cid + '".');

    const editableMap = {
      draftSubject: 'Draft Subject',
      personalizedHook: 'Personalized Hook',
      draftEmail: 'Draft Email',
      reviewerNotes: 'Reviewer Notes',
      jurisdiction: 'Jurisdiction',
      lawfulBasis: 'Lawful Basis / Provenance',
      sequenceStatus: 'Sequence Status',
      nextFollowUpDue: 'Next Follow-Up Due',
      replySequenceNote: 'Reply / Sequence Note'
    };

    const changedCols = [];
    Object.keys(editableMap).forEach(function(propKey) {
      if (updates[propKey] === undefined) return;
      const colName = editableMap[propKey];
      const colIdx = headers.indexOf(colName);
      if (colIdx < 0) return;
      const cell = qSheet.getRange(targetRow, colIdx + 1);
      if (propKey === 'nextFollowUpDue') cell.setNumberFormat('yyyy-mm-dd');
      cell.setValue(String(updates[propKey] === null ? '' : updates[propKey]));
      changedCols.push(colName);
    });

    if (changedCols.length > 0 && typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(ss, cid, 'MANUAL_QUEUE_EDIT', 'Row ' + targetRow, 'INFO', 'Updated [' + changedCols.join(', ') + '] via Growth Signal by ' + auth.email);
    }

    SpreadsheetApp.flush();

    const updatedSubj = updates.draftSubject !== undefined ? String(updates.draftSubject) : String(rows[targetRow - 2][headers.indexOf('Draft Subject')] || '');
    const updatedHook = updates.personalizedHook !== undefined ? String(updates.personalizedHook) : String(rows[targetRow - 2][headers.indexOf('Personalized Hook')] || '');
    const updatedBody = updates.draftEmail !== undefined ? String(updates.draftEmail) : String(rows[targetRow - 2][headers.indexOf('Draft Email')] || '');
    const updatedJuris = updates.jurisdiction !== undefined ? String(updates.jurisdiction) : String(rows[targetRow - 2][headers.indexOf('Jurisdiction')] || '');
    const updatedBasis = updates.lawfulBasis !== undefined ? String(updates.lawfulBasis) : String(rows[targetRow - 2][headers.indexOf('Lawful Basis / Provenance')] || '');

    return {
      success: true,
      rowKey: 'ROW-' + targetRow,
      changedFields: changedCols,
      wordCount: wbCountWords_(updatedBody),
      hasPlaceholderOrSentinel: wbHasPlaceholderOrSentinel_(updatedSubj, updatedHook, updatedBody),
      missingJurisdiction: wbIsUnknownProvenance_(updatedJuris),
      missingLawfulBasis: wbIsUnknownProvenance_(updatedBasis),
      message: changedCols.length > 0 ? ('Saved ' + changedCols.join(', ') + '.') : 'No changes detected.'
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// ============================================================================
// 4. OUTREACH / SUPPRESSIONS (DO NOT AUTO-RETRY: & LISTS & SETTINGS A:F)
// ============================================================================

function getOutreachAndSequenceConsole(campaignId, filters) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required.');
  const f = (filters && typeof filters === 'object') ? filters : {};

  const readiness = getOutreachQueueReadiness_(ss, cid);
  const cidLow = cid.toLowerCase();
  const todayIso = wbFormatDate_(new Date(), ss, false);
  const searchF = String(f.search || '').trim().toLowerCase();

  const sequenceRows = wbReadSheetObjects_(ss, 'Prospect Review Queue').rows
    .filter(function(r) { return String(r['Campaign ID'] || '').trim().toLowerCase() === cidLow; })
    .map(function(r) {
      const verifAge = wbCalcVerificationAge_(r['Email Verification Date'], ss);
      const dueIso = wbFormatDate_(r['Next Follow-Up Due'], ss, false);
      return {
        rowNum: r._rowNum,
        rowKey: 'ROW-' + r._rowNum,
        leadName: String(r['Name'] || '').trim(),
        companyName: String(r['Company Name'] || '').trim(),
        email: String(r['Business Email'] || '').trim(),
        sendStatus: String(r['Send Status'] || '').trim(),
        sentAt: wbFormatDate_(r['Sent At'], ss, true),
        sequenceStep: parseInt(r['Sequence Step'], 10) || 0,
        sequenceStatus: String(r['Sequence Status'] || '').trim(),
        nextFollowUpDue: dueIso,
        isDueNow: Boolean(dueIso && dueIso <= todayIso && String(r['Send Status'] || '').trim().toLowerCase() === 'sent'),
        replySequenceNote: String(r['Reply / Sequence Note'] || '').trim(),
        verifStatus: String(r['Email Verification Status'] || '').trim(),
        isExpired90d: verifAge.isExpired90d
      };
    })
    .filter(function(r) {
      if (f.seqStatus && r.sequenceStatus !== String(f.seqStatus)) return false;
      if (f.dueOnly && !r.isDueNow) return false;
      if (searchF) {
        const hay = (r.leadName + ' ' + r.companyName + ' ' + r.email + ' ' + r.replySequenceNote).toLowerCase();
        if (hay.indexOf(searchF) < 0) return false;
      }
      return true;
    });

  return {
    success: true,
    readiness: readiness,
    allowedSequenceStatuses: WB_ALLOWED_SEQUENCE_STATUSES_,
    sequenceRows: sequenceRows,
    runtime: readGrowthSignalRuntimeState_()
  };
}

function getSuppressionsPage(clientName, filters, pagination) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cleanClient = String(clientName || '').trim();
  const f = (filters && typeof filters === 'object') ? filters : {};
  const p = (pagination && typeof pagination === 'object') ? pagination : {};
  const showAll = Boolean(f.showAllScopes);
  const listFilter = String(f.listName || '').trim().toLowerCase();
  const statusFilter = String(f.activeStatus || '').trim().toLowerCase();
  const searchF = String(f.search || '').trim().toLowerCase();

  const rawRows = wbReadSheetObjects_(ss, 'Lists & Settings').rows;
  const entries = rawRows
    .filter(function(r) {
      const ln = String(r['List name'] || '').trim().toLowerCase();
      return ln !== 'client - account' && ln !== 'client / owner' && ln !== 'client';
    })
    .map(function(r) {
      return {
        rowNum: r._rowNum,
        listName: String(r['List name'] || '').trim(),
        value: String(r['Value'] || '').trim(),
        activeStatus: String(r['Active status'] || 'Active').trim(),
        clientScope: String(r['Client Scope'] || 'Global').trim() || 'Global',
        reason: String(r['Reason / Source'] || '').trim(),
        dateAdded: wbFormatDate_(r['Date Added'], ss, false)
      };
    })
    .filter(function(e) {
      if (!showAll && cleanClient) {
        const scLow = e.clientScope.toLowerCase();
        const isGlobal = (scLow === 'global' || scLow === 'all' || scLow === 'agency-wide' || scLow === '');
        if (!isGlobal && scLow !== cleanClient.toLowerCase()) return false;
      }
      if (listFilter && e.listName.toLowerCase() !== listFilter) return false;
      if (statusFilter && e.activeStatus.toLowerCase() !== statusFilter) return false;
      if (searchF) {
        const hay = (e.value + ' ' + e.reason + ' ' + e.listName + ' ' + e.clientScope).toLowerCase();
        if (hay.indexOf(searchF) < 0) return false;
      }
      return true;
    });

  return {
    success: true,
    clientName: cleanClient,
    allowedListNames: WB_ALLOWED_SUPPRESSION_LIST_NAMES_,
    page: wbPaginate_(entries, p.page || 1, p.pageSize || 50)
  };
}

function mutateSuppressionEntries(clientName, action, payload) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const act = String(action || '').trim().toUpperCase();
  const data = (payload && typeof payload === 'object') ? payload : {};
  const cleanClient = String(clientName || '').trim();

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Spreadsheet busy — retry shortly.');

  try {
    let sheet = ss.getSheetByName('Lists & Settings');
    if (!sheet) {
      if (typeof setupListsAndSettingsTabDropdowns === 'function') setupListsAndSettingsTabDropdowns(ss);
      sheet = ss.getSheetByName('Lists & Settings');
    }
    if (!sheet) throw new Error('Lists & Settings tab not available.');

    let addedCount = 0;
    let updatedCount = 0;
    let deletedCount = 0;
    let skippedCount = 0;

    if (act === 'ADD') {
      const listName = String(data.listName || '').trim();
      if (WB_ALLOWED_SUPPRESSION_LIST_NAMES_.indexOf(listName) < 0) {
        throw new Error('Invalid List name "' + listName + '".');
      }
      const rawScope = String(data.clientScope || cleanClient || 'Global').trim();
      const scope = (rawScope.toLowerCase() === 'global') ? 'Global' : rawScope;
      const reason = String(data.reason || ('Added via Growth Signal by ' + auth.email)).trim().slice(0, 240);
      const todayIso = wbFormatDate_(new Date(), ss, false);

      const rawValues = Array.isArray(data.values)
        ? data.values
        : String(data.values || data.value || '').split(/[\r\n,;]+/);
      const existing = {};
      if (sheet.getLastRow() > 1) {
        const ex = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
        for (let i = 0; i < ex.length; i++) {
          const exLn = String(ex[i][0] || '').trim().toLowerCase();
          const exVal = String(ex[i][1] || '').trim().toLowerCase();
          const exSc = String(ex[i][3] || 'Global').trim().toLowerCase();
          if (exLn && exVal) existing[exLn + '||' + exVal + '||' + exSc] = true;
        }
      }

      const toAppend = [];
      rawValues.forEach(function(item) {
        const cleanVal = String(item || '').trim().toLowerCase();
        if (!cleanVal) return;
        const key = listName.toLowerCase() + '||' + cleanVal + '||' + scope.toLowerCase();
        if (existing[key]) {
          skippedCount++;
          return;
        }
        existing[key] = true;
        toAppend.push([listName, cleanVal, 'Active', scope, reason, todayIso]);
      });

      if (toAppend.length > 0) {
        const startRow = sheet.getLastRow() + 1;
        sheet.getRange(startRow, 6, toAppend.length, 1).setNumberFormat('yyyy-mm-dd');
        sheet.getRange(startRow, 1, toAppend.length, 6).setValues(toAppend);
        addedCount = toAppend.length;
      }
    } else if (act === 'TOGGLE_STATUS') {
      const targetRowNum = parseInt(data.rowNum, 10) || 0;
      const newStatus = String(data.activeStatus || '').trim();
      if (targetRowNum < 2 || targetRowNum > sheet.getLastRow() || (newStatus !== 'Active' && newStatus !== 'Inactive')) {
        throw new Error('Valid rowNum and activeStatus ("Active" / "Inactive") required.');
      }
      const listType = String(sheet.getRange(targetRowNum, 1).getValue() || '').trim().toLowerCase();
      if (listType === 'client - account') {
        throw new Error('Use Client & Relay Hub to activate/deactivate Client - Account rows.');
      }
      sheet.getRange(targetRowNum, 3).setValue(newStatus);
      updatedCount = 1;
    } else if (act === 'DELETE') {
      const targetRowNum = parseInt(data.rowNum, 10) || 0;
      if (targetRowNum < 2 || targetRowNum > sheet.getLastRow()) {
        throw new Error('Valid rowNum required to delete entry.');
      }
      const listType = String(sheet.getRange(targetRowNum, 1).getValue() || '').trim().toLowerCase();
      if (listType === 'client - account') {
        throw new Error('Client - Account rows cannot be deleted here — mark Inactive in Client Hub instead.');
      }
      sheet.deleteRow(targetRowNum);
      deletedCount = 1;
    } else {
      throw new Error('Unsupported suppression action: "' + act + '".');
    }

    if (typeof sortListsAndSettingsTab_ === 'function') {
      sortListsAndSettingsTab_(ss);
    }
    SpreadsheetApp.flush();

    if (typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(
        ss,
        'LISTS_SETTINGS',
        'MANUAL_SUPPRESSION_UPDATE',
        act,
        'SUCCESS',
        '[' + (cleanClient || 'Global') + '] Added=' + addedCount + ', Updated=' + updatedCount + ', Deleted=' + deletedCount + ', Skipped=' + skippedCount + ' by ' + auth.email
      );
    }

    return {
      success: true,
      addedCount: addedCount,
      updatedCount: updatedCount,
      deletedCount: deletedCount,
      skippedCount: skippedCount,
      message: 'Lists & Settings updated (Added: ' + addedCount + ', Updated: ' + updatedCount + ', Deleted: ' + deletedCount + (skippedCount ? ', Skipped dupes: ' + skippedCount : '') + ').'
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// ============================================================================
// 5. CONFIG / LOGS (JS-FILTERED AGENT SETTINGS + PAGINATED LOGS)
// ============================================================================

function saveAndActivateCampaignFromWebApp(payload) {
  assertWebAppAuthorizedUser_();
  if (!payload || typeof payload !== 'object' || !payload.id) {
    throw new Error('Campaign payload with id is required.');
  }
  if (payload.status && WB_ALLOWED_CAMPAIGN_STATUSES_.indexOf(String(payload.status).trim()) < 0) {
    throw new Error('Invalid status "' + payload.status + '".');
  }
  const saveRes = studioDirectSaveCampaignPipeline(payload, false);
  const bootstrap = getGrowthSignalBootstrap(payload.department || '', saveRes.campaignId || payload.id);
  return {
    success: true,
    saveResult: saveRes,
    bootstrap: bootstrap,
    message: saveRes.message
  };
}

function getLogsAndSettingsPage(clientName, logType, filters, pagination) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cleanClient = String(clientName || 'Growth Target').trim();
  const isLocal = wbIsLocalClient_(cleanClient);
  const targetClientCat = ('Client: ' + cleanClient).toLowerCase();
  const f = (filters && typeof filters === 'object') ? filters : {};
  const p = (pagination && typeof pagination === 'object') ? pagination : {};
  const includeSettings = f.includeSettings !== false;
  const isAgencyAdmin = Boolean(auth && auth.isOwner === true);
  const requestedAllClients = (
    f.allClients === true ||
    String(f.allClients || '').trim().toLowerCase() === 'true'
  );

  if (requestedAllClients && !isAgencyAdmin) {
    throw new Error('Unauthorized: Cross-client log access ("allClients") requires agency-admin privileges.');
  }
  const allowAllClients = Boolean(requestedAllClients && isAgencyAdmin);

  const campaignFilterLow = String(f.campaignId || '').trim().toLowerCase();
  const serviceFilterLow = String(f.service || '').trim().toLowerCase();
  const actionFilterLow = String(f.action || '').trim().toLowerCase();
  const statusFilterLow = String(f.status || '').trim().toLowerCase();
  const dateFromF = String(f.dateFrom || '').trim();
  const dateToF = String(f.dateTo || '').trim();
  const searchF = String(f.search || '').trim().toLowerCase();

  let agentSettings = null;
  if (includeSettings) {
    // Filter Agent Settings explicitly in JS (getValues ignores Sheet filters!)
    agentSettings = wbReadSheetObjects_(ss, 'Agent Settings').rows
      .filter(function(r) {
        const catLow = String(r['Category'] || '').trim().toLowerCase();
        const isClientRow = catLow.indexOf('client:') === 0;
        return isLocal ? !isClientRow : (catLow === targetClientCat);
      })
      .map(function(r) {
        const key = String(r['Setting Key'] || '').trim();
        const kUp = key.toUpperCase();
        const isSecret = /(?:API_KEY|SECRET|RELAY_URL|WEBHOOK_URL|MS_TENANT_ID|MS_CLIENT_ID)/.test(kUp);
        const rawVal = r['Value'];
        const editableGuardrail = (
          kUp.indexOf('DAILY_SPEND_CAP_USD') >= 0 ||
          kUp.indexOf('MIN_VERIFIER_CREDITS') >= 0 ||
          kUp.indexOf('DAILY_SEND_LIMIT') >= 0 ||
          kUp.indexOf('GOOGLE_SEARCH_GROUNDING') >= 0
        );
        return {
          category: String(r['Category'] || '').trim(),
          settingKey: key,
          displayValue: isSecret
            ? (String(rawVal || '').trim() ? 'Configured in Script Properties (Protected)' : 'Not Configured')
            : String(rawVal === null || rawVal === undefined ? '' : rawVal),
          isSecret: isSecret,
          editable: editableGuardrail,
          description: String(r['Status / Description'] || '').trim()
        };
      });
  }

  let logPage = { totalRows: 0, page: 1, pageSize: 30, totalPages: 1, rows: [] };
  const mode = String(logType || 'execution').trim().toLowerCase();
  const sanitizeFn = (typeof sanitizeTrackerDetails_ === 'function')
    ? sanitizeTrackerDetails_
    : function(t) { return String(t || ''); };

  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();

  function formatTsFast(val) {
    if (val === '' || val === null || val === undefined) return { iso: '', dateOnly: '' };
    if (val instanceof Date) {
      if (isNaN(val.getTime())) return { iso: '', dateOnly: '' };
      const iso = Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
      return { iso: iso, dateOnly: iso.slice(0, 10) };
    }
    const s = String(val).trim();
    if (!s) return { iso: '', dateOnly: '' };
    const isoMatch = s.match(/^(\d{4}-\d{2}-\d{2})(?:[T\s]+(\d{2}:\d{2}:\d{2}))?/);
    if (isoMatch) {
      const dPart = isoMatch[1];
      return { iso: isoMatch[2] ? (dPart + ' ' + isoMatch[2]) : dPart, dateOnly: dPart };
    }
    const d = new Date(s);
    if (isNaN(d.getTime())) return { iso: s, dateOnly: '' };
    const iso = Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
    return { iso: iso, dateOnly: iso.slice(0, 10) };
  }

  // Always derive row ownership from authoritative Campaigns / Campaign Configuration mapping
  const campClientMap = (typeof buildCampaignToClientKeyMap_ === 'function')
    ? buildCampaignToClientKeyMap_(ss)
    : {};
  const targetClientKey = (typeof normalizeTrackerClientKey_ === 'function')
    ? normalizeTrackerClientKey_(cleanClient)
    : wbNormKey_(cleanClient);

  function resolveAuthoritativeClientKey(cid) {
    const key = String(cid || '').trim().toLowerCase();
    return (key && campClientMap[key]) ? campClientMap[key] : '';
  }

  if (mode === 'api') {
    const apiSheet = ss ? ss.getSheetByName('API_Usage_Log') : null;
    if (apiSheet && apiSheet.getLastRow() > 1 && apiSheet.getLastColumn() >= 1) {
      const vals = apiSheet.getDataRange().getValues();
      const hdrs = vals[0].map(function(h) { return String(h || '').trim(); });
      const tsIdx = hdrs.indexOf('Timestamp');
      const cidIdx = hdrs.indexOf('Campaign ID');
      const svcIdx = hdrs.indexOf('Service Name');
      const opIdx = hdrs.indexOf('Operation');
      const httpIdx = hdrs.indexOf('HTTP Status');
      const inIdx = hdrs.indexOf('Input Tokens / Units');
      const outIdx = hdrs.indexOf('Output Tokens');
      const costIdx = hdrs.indexOf('Est. Cost ($)');
      const stIdx = hdrs.indexOf('Status');
      const detIdx = hdrs.indexOf('Details / Error');

      const matched = [];
      for (let i = 1; i < vals.length; i++) {
        const row = vals[i];
        if (!row.some(function(c) { return c !== '' && c !== null && c !== undefined; })) continue;

        const cid = cidIdx >= 0 ? String(row[cidIdx] || '').trim() : '';
        const cidLow = cid.toLowerCase();
        const rowClientKey = resolveAuthoritativeClientKey(cid);

        if (!allowAllClients) {
          if (!targetClientKey || !rowClientKey || rowClientKey !== targetClientKey) continue;
        }
        if (campaignFilterLow && cidLow !== campaignFilterLow) continue;

        const svc = svcIdx >= 0 ? String(row[svcIdx] || '').trim() : '';
        if (serviceFilterLow && svc.toLowerCase().indexOf(serviceFilterLow) < 0) continue;

        const st = stIdx >= 0 ? String(row[stIdx] || '').trim() : '';
        if (statusFilterLow && st.toLowerCase() !== statusFilterLow) continue;

        const tsInfo = formatTsFast(tsIdx >= 0 ? row[tsIdx] : '');
        if (dateFromF && (!tsInfo.dateOnly || tsInfo.dateOnly < dateFromF)) continue;
        if (dateToF && (!tsInfo.dateOnly || tsInfo.dateOnly > dateToF)) continue;

        const op = opIdx >= 0 ? String(row[opIdx] || '').trim() : '';
        let sanitizedDetails = null;
        if (searchF) {
          const metaHit = (svc + ' ' + op + ' ' + cid).toLowerCase().indexOf(searchF) >= 0;
          if (!metaHit) {
            sanitizedDetails = sanitizeFn(detIdx >= 0 ? String(row[detIdx] || '') : '');
            if (sanitizedDetails.toLowerCase().indexOf(searchF) < 0) continue;
          }
        }

        matched.push({
          row: row,
          tsIso: tsInfo.iso,
          dateOnly: tsInfo.dateOnly,
          campaignId: cid,
          clientKey: rowClientKey,
          serviceName: svc,
          operation: op,
          status: st,
          sanitizedDetails: sanitizedDetails
        });
      }

      matched.sort(function(a, b) { return String(b.tsIso).localeCompare(String(a.tsIso)); });
      const paged = wbPaginate_(matched, p.page || 1, p.pageSize || 30);
      paged.rows = paged.rows.map(function(m) {
        const rawDet = detIdx >= 0 ? String(m.row[detIdx] || '') : '';
        return {
          _ts: m.tsIso,
          timestamp: m.tsIso,
          dateOnly: m.dateOnly,
          campaignId: m.campaignId,
          clientKey: m.clientKey,
          serviceName: m.serviceName,
          operation: m.operation,
          httpStatus: httpIdx >= 0 ? m.row[httpIdx] : '',
          inputUnits: inIdx >= 0 ? (Number(m.row[inIdx]) || 0) : 0,
          outputUnits: outIdx >= 0 ? (Number(m.row[outIdx]) || 0) : 0,
          costUsd: costIdx >= 0 ? (Number(m.row[costIdx]) || 0) : 0,
          status: m.status,
          details: m.sanitizedDetails !== null ? m.sanitizedDetails : sanitizeFn(rawDet)
        };
      });
      logPage = paged;
    }
  } else {
    const execSheet = ss ? ss.getSheetByName('Execution Logs') : null;
    if (execSheet && execSheet.getLastRow() > 1 && execSheet.getLastColumn() >= 1) {
      const vals = execSheet.getDataRange().getValues();
      const hdrs = vals[0].map(function(h) { return String(h || '').trim(); });
      const tsIdx = hdrs.indexOf('Timestamp');
      const cidIdx = hdrs.indexOf('Campaign ID');
      const actIdx = hdrs.indexOf('Action');
      const tgtIdx = hdrs.indexOf('Target');
      const stIdx = hdrs.indexOf('Status');
      const detIdx = hdrs.indexOf('Details');

      const matched = [];
      for (let i = 1; i < vals.length; i++) {
        const row = vals[i];
        if (!row.some(function(c) { return c !== '' && c !== null && c !== undefined; })) continue;

        const cid = cidIdx >= 0 ? String(row[cidIdx] || '').trim() : '';
        const cidLow = cid.toLowerCase();
        const rowClientKey = resolveAuthoritativeClientKey(cid);

        if (!allowAllClients) {
          if (!targetClientKey || !rowClientKey || rowClientKey !== targetClientKey) continue;
        }
        if (campaignFilterLow && cidLow !== campaignFilterLow) continue;

        const act = actIdx >= 0 ? String(row[actIdx] || '').trim() : '';
        if (actionFilterLow && act.toLowerCase().indexOf(actionFilterLow) < 0) continue;

        const st = stIdx >= 0 ? String(row[stIdx] || '').trim() : '';
        if (statusFilterLow && st.toLowerCase() !== statusFilterLow) continue;

        const tsInfo = formatTsFast(tsIdx >= 0 ? row[tsIdx] : '');
        if (dateFromF && (!tsInfo.dateOnly || tsInfo.dateOnly < dateFromF)) continue;
        if (dateToF && (!tsInfo.dateOnly || tsInfo.dateOnly > dateToF)) continue;

        const tgt = tgtIdx >= 0 ? String(row[tgtIdx] || '').trim() : '';
        let sanitizedDetails = null;
        if (searchF) {
          const metaHit = (act + ' ' + tgt + ' ' + cid).toLowerCase().indexOf(searchF) >= 0;
          if (!metaHit) {
            sanitizedDetails = sanitizeFn(detIdx >= 0 ? String(row[detIdx] || '') : '');
            if (sanitizedDetails.toLowerCase().indexOf(searchF) < 0) continue;
          }
        }

        matched.push({
          row: row,
          tsIso: tsInfo.iso,
          dateOnly: tsInfo.dateOnly,
          campaignId: cid,
          clientKey: rowClientKey,
          action: act,
          target: tgt,
          status: st,
          sanitizedDetails: sanitizedDetails
        });
      }

      matched.sort(function(a, b) { return String(b.tsIso).localeCompare(String(a.tsIso)); });
      const paged = wbPaginate_(matched, p.page || 1, p.pageSize || 30);
      paged.rows = paged.rows.map(function(m) {
        const rawDet = detIdx >= 0 ? String(m.row[detIdx] || '') : '';
        return {
          _ts: m.tsIso,
          timestamp: m.tsIso,
          dateOnly: m.dateOnly,
          campaignId: m.campaignId,
          clientKey: m.clientKey,
          action: m.action,
          target: m.target,
          status: m.status,
          details: m.sanitizedDetails !== null ? m.sanitizedDetails : sanitizeFn(rawDet)
        };
      });
      logPage = paged;
    }
  }

  let budget = null;
  if (includeSettings && typeof getClientBudgetSummary_ === 'function') {
    try {
      const b = getClientBudgetSummary_('', cleanClient, ss, { allowExplicitClientWhenUnregistered: true });
      budget = {
        dailyCap: b.dailyCap,
        todaySpend: b.todaySpend,
        reservedSpend: b.reservedSpend,
        effectiveSpend: b.effectiveSpend,
        remainingUsd: b.remainingUsd,
        callsToday: b.callsToday,
        pendingQueueCount: b.pendingQueueCount,
        capSource: b.capSource
      };
    } catch (e) {}
  }

  return {
    success: true,
    clientName: cleanClient,
    logType: mode,
    canViewAllClients: isAgencyAdmin,
    allClientsApplied: allowAllClients,
    includeSettings: includeSettings,
    agentSettings: agentSettings,
    budget: budget,
    logPage: logPage
  };
}

function updateClientGuardrailSettings(clientName, updates) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cleanClient = String(clientName || '').trim();
  if (!cleanClient || !updates || typeof updates !== 'object') {
    throw new Error('Client name and updates object are required.');
  }

  const isLocal = wbIsLocalClient_(cleanClient);
  const prefix = isLocal ? '' : (
    typeof normalizeClientPropertyPrefix_ === 'function'
      ? normalizeClientPropertyPrefix_(cleanClient)
      : ('CLIENT_' + cleanClient.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_')
  );

  const allowedBases = {
    DAILY_SPEND_CAP_USD: 'usd',
    MIN_VERIFIER_CREDITS: 'int',
    DAILY_SEND_LIMIT: 'int',
    GOOGLE_SEARCH_GROUNDING: 'bool'
  };

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Spreadsheet busy — retry shortly.');

  try {
    const sheet = ss.getSheetByName('Agent Settings');
    if (!sheet || sheet.getLastRow() <= 1) throw new Error('Agent Settings tab is not initialized.');
    const keyCol = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues();
    const rowByNormKey = {};
    for (let i = 0; i < keyCol.length; i++) {
      rowByNormKey[wbNormKey_(keyCol[i][0])] = i + 2;
    }

    const updated = [];
    Object.keys(allowedBases).forEach(function(baseKey) {
      if (updates[baseKey] === undefined) return;
      const targetFullKey = prefix + baseKey;
      const rowNum = rowByNormKey[wbNormKey_(targetFullKey)];
      if (!rowNum) return;

      const kind = allowedBases[baseKey];
      const cell = sheet.getRange(rowNum, 3);
      if (kind === 'usd') {
        const n = Number(updates[baseKey]);
        if (!isFinite(n) || n < 0) throw new Error(targetFullKey + ' must be a non-negative number.');
        cell.setNumberFormat('0.00').setValue(n);
      } else if (kind === 'int') {
        const n = Math.round(Number(updates[baseKey]));
        if (!isFinite(n) || n < 0) throw new Error(targetFullKey + ' must be a non-negative integer.');
        cell.setNumberFormat('0').setValue(n);
      } else if (kind === 'bool') {
        const v = String(updates[baseKey]).trim().toUpperCase() === 'TRUE' || updates[baseKey] === true ? 'TRUE' : 'FALSE';
        cell.setValue(v);
      }
      updated.push(targetFullKey);
    });

    if (updated.length > 0 && typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(ss, 'AGENT_SETTINGS', 'GUARDRAILS_UPDATED', cleanClient, 'SUCCESS', 'Updated [' + updated.join(', ') + '] by ' + auth.email);
    }
    SpreadsheetApp.flush();
    return { success: true, updatedKeys: updated, message: 'Updated guardrail setting(s): ' + updated.join(', ') + '.' };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function rebuildApiDailyLedgerFromWebApp() {
  assertWebAppAuthorizedUser_();
  return rebuildApiDailyLedger();
}

// ============================================================================
// 6. REPORT STUDIO (EPHEMERAL JSON-ONLY — ZERO PropertiesService BLOBS)
// ============================================================================

function getReportStudioPayload(reportConfig) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const cfg = (reportConfig && typeof reportConfig === 'object') ? reportConfig : {};
  const scope = String(cfg.scope || 'campaign').trim().toLowerCase();
  const clientName = String(cfg.clientName || '').trim();
  const campaignId = String(cfg.campaignId || '').trim();
  const redactInternalCosts = cfg.redactInternalCosts !== false; // Default TRUE for client safety

  if (!clientName) {
    throw new Error('Client / Owner is required for Report Studio (strict single-client isolation).');
  }
  if (scope === 'campaign' && !campaignId) {
    throw new Error('Campaign ID is required for Single Campaign reports.');
  }

  // Fail-closed ownership verification
  if (campaignId && typeof resolveCampaignClientName_ === 'function') {
    resolveCampaignClientName_(campaignId, clientName, ss, {
      throwOnUnresolved: true,
      throwOnMismatch: true
    });
  }

  const campState = readGrowthSignalCampaignState_(ss);
  const clientCamps = campState.campaigns.filter(function(c) {
    return String(c.department || '').trim().toLowerCase() === clientName.toLowerCase();
  });
  const allowedCidSet = {};
  if (scope === 'campaign') {
    allowedCidSet[campaignId.toLowerCase()] = true;
  } else {
    clientCamps.forEach(function(c) { allowedCidSet[c.id.toLowerCase()] = true; });
  }

  const dbRows = wbReadSheetObjects_(ss, 'Company Database').rows.filter(function(r) {
    return Boolean(allowedCidSet[String(r['Campaign ID'] || '').trim().toLowerCase()]);
  });
  const intelRows = wbReadSheetObjects_(ss, 'Company Intelligence').rows.filter(function(r) {
    return Boolean(allowedCidSet[String(r['Campaign ID'] || '').trim().toLowerCase()]);
  });
  const personaRows = wbReadSheetObjects_(ss, 'Persona Leads').rows.filter(function(r) {
    return Boolean(allowedCidSet[String(r['Campaign ID'] || '').trim().toLowerCase()]);
  });
  const qRows = wbReadSheetObjects_(ss, 'Prospect Review Queue').rows.filter(function(r) {
    return Boolean(allowedCidSet[String(r['Campaign ID'] || '').trim().toLowerCase()]);
  });
  const evRows = wbReadSheetObjects_(ss, 'Research Evidence').rows.filter(function(r) {
    return Boolean(allowedCidSet[String(r['Campaign ID'] || '').trim().toLowerCase()]);
  });

  const sequenceSummary = {};
  WB_ALLOWED_SEQUENCE_STATUSES_.forEach(function(s) { sequenceSummary[s] = 0; });

  let approvedCount = 0;
  let draftsCreatedCount = 0;
  let sentCount = 0;
  let validEmailCount = 0;
  qRows.forEach(function(r) {
    if (String(r['Review Status'] || '').trim() === 'Approved') approvedCount++;
    const sendLow = String(r['Send Status'] || '').trim().toLowerCase();
    if (sendLow === 'draft created' || sendLow === 'draft created in gmail' || sendLow === 'sent' || sendLow === 'pushed to sequencer') draftsCreatedCount++;
    if (sendLow === 'sent') sentCount++;
    if (String(r['Email Verification Status'] || '').trim().toLowerCase() === 'valid') validEmailCount++;
    const seqSt = String(r['Sequence Status'] || '').trim();
    if (seqSt) sequenceSummary[seqSt] = (sequenceSummary[seqSt] || 0) + 1;
  });

  const qualifiedCount = dbRows.filter(function(r) { return String(r['Status'] || '').trim().toLowerCase() === 'qualified'; }).length;
  const disqualifiedCount = dbRows.filter(function(r) { return String(r['Status'] || '').trim().toLowerCase() === 'disqualified'; }).length;
  const acceptedCount = intelRows.filter(function(r) { return String(r['Human Review Status'] || '').trim().toLowerCase() === 'accepted'; }).length;
  const pendingCount = intelRows.filter(function(r) { return String(r['Human Review Status'] || '').trim().toLowerCase() === 'pending'; }).length;

  const deliverability = getDeliverabilityOverviewAndEvents_(
    ss,
    clientName,
    scope === 'campaign' ? campaignId : 'All Campaigns',
    { page: 1, pageSize: 10 }
  );

  const funnel = {
    discovered: dbRows.length,
    qualified: qualifiedCount,
    accepted: acceptedCount,
    pendingReview: pendingCount,
    disqualified: disqualifiedCount,
    personasMapped: personaRows.length,
    validEmails: validEmailCount,
    approved: approvedCount,
    draftsCreated: draftsCreatedCount,
    sent: deliverability.metrics ? deliverability.metrics.sent : sentCount,
    delivered: deliverability.metrics ? deliverability.metrics.delivered : 0,
    replied: deliverability.metrics ? deliverability.metrics.replied : 0
  };

  const topAccounts = intelRows
    .slice()
    .sort(function(a, b) { return (Number(b['Company Opportunity Score']) || 0) - (Number(a['Company Opportunity Score']) || 0); })
    .slice(0, 20)
    .map(function(r) {
      const item = {
        companyName: String(r['Company Name'] || '').trim(),
        country: String(r['Country'] || '').trim(),
        industry: String(r['Industry'] || '').trim(),
        companySize: String(r['Company Size'] || '').trim(),
        businessTriggers: String(r['Business Triggers'] || '').trim(),
        score: Number(r['Company Opportunity Score']) || 0,
        companyOpportunity: String(r['Company Opportunity'] || '').trim(),
        humanReviewStatus: String(r['Human Review Status'] || '').trim(),
        verificationStatus: String(r['Verification Status'] || '').trim(),
        evidenceUrls: String(r['Evidence URLs'] || '').split(/\r?\n+/).map(function(u) { return u.trim(); }).filter(Boolean).slice(0, 3)
      };
      if (!redactInternalCosts) {
        item.scoreRationale = String(r['Company Score Rationale'] || '').trim();
      }
      return item;
    });

  const evidenceHighlights = evRows
    .slice()
    .sort(function(a, b) {
      const rank = function(v) { const s = String(v || '').toLowerCase(); return s === 'high' ? 3 : (s === 'medium' ? 2 : 1); };
      return rank(b['Verification Score']) - rank(a['Verification Score']);
    })
    .slice(0, 30)
    .map(function(r) {
      return {
        entityName: String(r['Entity Name'] || '').trim(),
        entityType: String(r['Entity Type'] || '').trim(),
        url: String(r['Grounding Evidence URL'] || '').trim(),
        snippet: String(r['Extracted Snippet / Signal'] || '').trim(),
        verificationScore: String(r['Verification Score'] || '').trim(),
        dateCaptured: wbFormatDate_(r['Date Captured'], ss, false)
      };
    });

  let costSummary = null;
  if (!redactInternalCosts) {
    const byService = {};
    const byModel = {};
    const byCampaign = {};
    let totalSpend = 0;
    let callsCount = 0;
    const apiRows = wbReadSheetObjects_(ss, 'API_Usage_Log').rows;
    apiRows.forEach(function(r) {
      const cid = String(r['Campaign ID'] || '').trim();
      if (!allowedCidSet[cid.toLowerCase()]) return;
      const cost = Number(r['Est. Cost ($)']) || 0;
      const svc = String(r['Service Name'] || 'Unknown').trim();
      const details = String(r['Details / Error'] || '');
      const mMatch = details.match(/\[Model:\s*([^\]]+)\]/i);
      const mdl = (mMatch && mMatch[1]) ? mMatch[1].trim() : svc;
      totalSpend += cost;
      callsCount++;
      byService[svc] = Number(((byService[svc] || 0) + cost).toFixed(6));
      byModel[mdl] = Number(((byModel[mdl] || 0) + cost).toFixed(6));
      byCampaign[cid] = Number(((byCampaign[cid] || 0) + cost).toFixed(6));
    });
    costSummary = {
      totalSpendUsd: Number(totalSpend.toFixed(4)),
      callsCount: callsCount,
      byService: byService,
      byModel: byModel,
      byCampaign: byCampaign,
      costPerQualifiedCompany: qualifiedCount > 0 ? Number((totalSpend / qualifiedCount).toFixed(4)) : null,
      costPerVerifiedLead: validEmailCount > 0 ? Number((totalSpend / validEmailCount).toFixed(4)) : null
    };
  }

  const warnings = [];
  if (deliverability.scopedReconciliation && deliverability.scopedReconciliation.status === 'MISMATCH') {
    warnings.push('Scoped Deliverability reconciliation is MISMATCH: ' + deliverability.scopedReconciliation.diagnostics.join(' '));
  }
  if (deliverability.sheetReconciliation && deliverability.sheetReconciliation.status === 'MISMATCH') {
    warnings.push('Master Sheet Email Deliverability D89 is currently MISMATCH (' + deliverability.sheetReconciliation.clientFilter + ' | ' + deliverability.sheetReconciliation.campaignFilter + ').');
  }

  const selectedCampMeta = (scope === 'campaign' && campState.configsMap[campaignId]) ? campState.configsMap[campaignId] : null;
  return {
    success: true,
    meta: {
      appName: 'Growth Signal',
      generatedAt: wbFormatDate_(new Date(), ss, true),
      scope: scope,
      clientName: clientName,
      campaignId: scope === 'campaign' ? campaignId : 'All Client Campaigns',
      campaignName: selectedCampMeta ? (selectedCampMeta.name || campaignId) : (clientName + ' Portfolio'),
      campaignsIncluded: Object.keys(allowedCidSet).length,
      redactInternalCosts: redactInternalCosts,
      warnings: warnings,
      storagePolicy: 'Ephemeral JSON (0 bytes stored in PropertiesService)'
    },
    funnel: funnel,
    deliverability: {
      metrics: deliverability.metrics,
      sheetReconciliation: deliverability.sheetReconciliation,
      scopedReconciliation: deliverability.scopedReconciliation,
      campaignComparison: deliverability.campaignComparison,
      smtpDistribution: deliverability.smtpDistribution,
      dailyVolume: deliverability.dailyVolume,
      replyBreakdown: deliverability.replyBreakdown
    },
    sequenceSummary: sequenceSummary,
    topAccounts: topAccounts,
    evidenceHighlights: evidenceHighlights,
    costSummary: costSummary
  };
}

// ============================================================================
// 7. CLIENT & RELAY HUB, AUTOMATION MONITOR & DIAGNOSTICS SUITE
// ============================================================================

function manageClientWorkspace(action, payload) {
  const auth = assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const act = String(action || 'LIST').trim().toUpperCase();
  const data = (payload && typeof payload === 'object') ? payload : {};

  if (act === 'ADD') {
    return addClientAccountToSettings(data.clientName);
  }

  if (act === 'CHECK_READINESS') {
    return {
      success: true,
      readiness: wbGetProviderReadiness_(ss, data.clientName, data.campaignId || '')
    };
  }

  if (act === 'SET_STATUS') {
    const targetClient = String(data.clientName || '').trim();
    const newStatus = String(data.status || '').trim();
    if (!targetClient || (newStatus !== 'Active' && newStatus !== 'Inactive')) {
      throw new Error('clientName and status ("Active" / "Inactive") are required.');
    }
    const lock = LockService.getDocumentLock();
    if (!lock.tryLock(10000)) throw new Error('Spreadsheet busy — retry shortly.');
    try {
      const sheet = ss.getSheetByName('Lists & Settings');
      if (!sheet || sheet.getLastRow() <= 1) throw new Error('Lists & Settings tab not found.');
      const vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
      let foundRow = -1;
      for (let i = 0; i < vals.length; i++) {
        const lt = String(vals[i][0] || '').trim().toLowerCase();
        const name = String(vals[i][1] || '').trim();
        if ((lt === 'client - account' || lt === 'client / owner' || lt === 'client') &&
            name.toLowerCase() === targetClient.toLowerCase()) {
          foundRow = i + 2;
          break;
        }
      }
      if (foundRow < 2) throw new Error('Client "' + targetClient + '" not found in Lists & Settings.');

      sheet.getRange(foundRow, 3).setValue(newStatus);
      let autoCancelled = false;
      if (newStatus === 'Inactive' && typeof cancelAutoPipelineIfMatching_ === 'function') {
        autoCancelled = cancelAutoPipelineIfMatching_(
          ss,
          '',
          targetClient,
          'Client "' + targetClient + '" deactivated via Growth Signal — Auto continuation cancelled.'
        );
      }
      if (typeof sortListsAndSettingsTab_ === 'function') sortListsAndSettingsTab_(ss);
      if (typeof refreshClientDropdownValidations_ === 'function') refreshClientDropdownValidations_(ss);
      if (typeof appendExecutionLogRow_ === 'function') {
        appendExecutionLogRow_(ss, 'CLIENT_HUB', 'CLIENT_STATUS_UPDATED', targetClient, 'SUCCESS', 'Status=' + newStatus + ' by ' + auth.email + (autoCancelled ? ' (Auto trigger cancelled).' : '.'));
      }
      SpreadsheetApp.flush();
      return {
        success: true,
        clientName: targetClient,
        status: newStatus,
        autoCancelled: autoCancelled,
        clients: sortGrowthSignalClients_(getRegisteredClientsList_(ss)),
        inactiveClients: getInactiveClientsList_(ss),
        message: 'Client "' + targetClient + '" set to "' + newStatus + '"' + (autoCancelled ? ' and scheduled Auto Pipeline stopped.' : '.')
      };
    } finally {
      try { lock.releaseLock(); } catch (eRel) {}
    }
  }

  // LIST (default)
  const active = sortGrowthSignalClients_(getRegisteredClientsList_(ss));
  const inactive = (typeof getInactiveClientsList_ === 'function' ? getInactiveClientsList_(ss) : []).slice().sort(function(a, b) {
    return a.toLowerCase().localeCompare(b.toLowerCase());
  });
  const campRows = wbReadSheetObjects_(ss, 'Campaigns').rows;
  const campCountByClient = {};
  campRows.forEach(function(r) {
    const d = String(r['Department'] || '').trim().toLowerCase();
    if (d) campCountByClient[d] = (campCountByClient[d] || 0) + 1;
  });

  const rows = active.map(function(name) {
    return {
      clientName: name,
      status: 'Active',
      campaignCount: campCountByClient[name.toLowerCase()] || 0,
      readiness: wbGetProviderReadiness_(ss, name, '')
    };
  }).concat(inactive.map(function(name) {
    return {
      clientName: name,
      status: 'Inactive',
      campaignCount: campCountByClient[name.toLowerCase()] || 0,
      readiness: wbGetProviderReadiness_(ss, name, '')
    };
  }));

  return {
    success: true,
    clients: active,
    inactiveClients: inactive,
    workspaces: rows
  };
}

function getTriggersLeasesAndQuotaStatus(clientName) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const runtime = readGrowthSignalRuntimeState_();
  const quota = (typeof getScriptPropertiesQuotaStats_ === 'function')
    ? getScriptPropertiesQuotaStats_()
    : { success: false, error: 'getScriptPropertiesQuotaStats_ not loaded.' };

  const cleanClient = String(clientName || '').trim();
  const campState = readGrowthSignalCampaignState_(ss);
  const clientCidSet = {};
  if (cleanClient) {
    campState.campaigns.forEach(function(c) {
      if (String(c.department || '').trim().toLowerCase() === cleanClient.toLowerCase()) {
        clientCidSet[c.id.toLowerCase()] = true;
      }
    });
  }

  const todayIso = wbFormatDate_(new Date(), ss, false);
  const next7Date = new Date();
  next7Date.setDate(next7Date.getDate() + 7);
  const next7Iso = wbFormatDate_(next7Date, ss, false);

  const upcomingFollowUps = [];
  wbReadSheetObjects_(ss, 'Prospect Review Queue').rows.forEach(function(r) {
    const cid = String(r['Campaign ID'] || '').trim();
    if (cleanClient && !clientCidSet[cid.toLowerCase()]) return;
    const seqSt = String(r['Sequence Status'] || '').trim();
    const dueIso = wbFormatDate_(r['Next Follow-Up Due'], ss, false);
    if (!dueIso) return;
    if (seqSt !== 'Active (Next Due)' && seqSt !== 'Paused (Out of Office)') return;
    if (dueIso <= next7Iso) {
      upcomingFollowUps.push({
        campaignId: cid,
        leadName: String(r['Name'] || '').trim(),
        companyName: String(r['Company Name'] || '').trim(),
        email: String(r['Business Email'] || '').trim(),
        sequenceStep: parseInt(r['Sequence Step'], 10) || 0,
        sequenceStatus: seqSt,
        nextFollowUpDue: dueIso,
        isOverdueOrToday: dueIso <= todayIso
      });
    }
  });
  upcomingFollowUps.sort(function(a, b) { return a.nextFollowUpDue.localeCompare(b.nextFollowUpDue); });

  return {
    success: true,
    runtime: runtime,
    quota: quota,
    upcomingFollowUps: upcomingFollowUps.slice(0, 50)
  };
}

function runHeadlessDiagnosticsSuite(includeOfflineChecks, includeOver1000Test) {
  assertWebAppAuthorizedUser_();
  const ss = getMasterSpreadsheet_();
  const audit = collectStudioSpreadsheetAuditReport_(ss, { skipSheetMutations: true });
  const quota = (typeof getScriptPropertiesQuotaStats_ === 'function')
    ? getScriptPropertiesQuotaStats_()
    : { success: false, error: 'getScriptPropertiesQuotaStats_ not loaded.' };

  let offlineChecks = null;
  if (includeOfflineChecks) {
    try {
      if (typeof runOfflineSampleChecks === 'function') {
        const msg = runOfflineSampleChecks();
        offlineChecks = { success: true, message: String(msg || '') };
      } else {
        offlineChecks = { success: false, message: 'ResearchChecks.js not loaded.' };
      }
    } catch (chkErr) {
      offlineChecks = { success: false, message: chkErr.message || String(chkErr) };
    }
  }

  let over1000Test = null;
  if (includeOver1000Test) {
    try {
      if (typeof testDeliverabilityBeyondRow1000 === 'function') {
        const res = testDeliverabilityBeyondRow1000(false);
        over1000Test = { success: Boolean(res && res.success), message: (res && res.message) || 'Completed.' };
      } else {
        over1000Test = { success: false, message: 'testDeliverabilityBeyondRow1000 not loaded.' };
      }
    } catch (tErr) {
      over1000Test = { success: false, message: tErr.message || String(tErr) };
    }
  }

  return {
    success: Boolean(audit.success && quota.overallStatus !== 'CRITICAL' &&
      (!offlineChecks || offlineChecks.success) &&
      (!over1000Test || over1000Test.success)),
    audit: audit,
    quota: quota,
    offlineChecks: offlineChecks,
    over1000Test: over1000Test,
    ranAt: wbFormatDate_(new Date(), ss, true)
  };
}