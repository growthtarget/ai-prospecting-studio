/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * CENTRALIZED API USAGE TRACKER, BUDGET GUARDRAILS & CONNECTION AUDIT ENGINE
 * ============================================================================
 * File: ApiTracker.gs / ApiTracker.js
 *
 * PURPOSE:
 * 1. Logs every external API call (LLMs, Search APIs, B2B DBs, Verifiers,
 *    and Gemini Search Grounding queries) to "API_Usage_Log" (10 canonical cols)
 *    with ISO-8601 timestamp formatting, attempted [Model: ...], and [LogID: ...] tags.
 * 2. O(1) Daily Spend Ledger in Script Properties:
 *    - Stores global state in API_LEDGER_META ({ dateIso, sheetLastRow }) and
 *      per-client totals in API_LEDGER_C_{clientKey} ({ dateIso, todaySpend,
 *      callsToday, recentLogIds }), keeping normal budget checks O(1).
 *    - Automatically rebuilds from API_Usage_Log (order-independent Column A
 *      scan) on day rollover or when sheetLastRow changes (deletions/clears/
 *      external writes), and exposes rebuildApiDailyLedger() for manual edits.
 * 3. Zero-Drop Temporary Queue: If ScriptLock times out, persists unlogged
 *    records under individual API_LOG_Q_{usageId} Script Properties (with
 *    500 KB quota failure alerts), drains & deduplicates under lock, updates the
 *    ledger once per usageId, and deletes temporary keys only after flush.
 * 4. Atomic Pre-Flight Budget Reservation: Checks effective spend (ledger +
 *    queued + non-expired active reservations), enforces full required reserve
 *    against remaining daily budget (never clamping down via Math.min), writes
 *    an in-flight hold before making a paid request, replaces it with actual
 *    cost on logApiUsage_(), and expires stale reservations after 3 minutes.
 * 5. Runs $0.00 read-only Connection & Budget Audits for ControlPanel.html without
 *    spending AI/search/B2B/verifier credits, sending emails, or exposing raw secrets.
 * ============================================================================
 */

const API_LOG_QUEUE_PREFIX_ = 'API_LOG_Q_';
const API_BUDGET_RES_PREFIX_ = 'API_BUDGET_RES_';
const API_LEDGER_META_KEY_ = 'API_LEDGER_META';
const API_LEDGER_CLIENT_PREFIX_ = 'API_LEDGER_C_';
const API_LEDGER_MAX_RECENT_IDS_ = 120;
const API_DEFAULT_RESERVATION_USD_ = 0.30;
const API_RESERVATION_TTL_MS_ = 3 * 60 * 1000; // 3-minute stale reservation expiration
const API_TAIL_SCAN_CHUNK_ROWS_ = 250;
const ACTIVE_API_EXEC_RESERVATIONS_ = {};

function getTrackerSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

/**
 * Resolves the authoritative Client / Owner name for a Campaign ID without falling back to Growth Target.
 */
function resolveTrackerClientName_(ss, campaignId, explicitClientName, options) {
  const opts = options || {};
  const cid = String(campaignId || '').trim();
  const supplied = String(explicitClientName || '').trim();

  if (typeof resolveCampaignClientName_ === 'function') {
    return resolveCampaignClientName_(cid, supplied, ss, opts);
  }

  // Standalone fallback when Code.js is not loaded: never guess Growth Target on unresolved campaignId
  if (!cid && supplied) {
    return supplied;
  }
  if (opts.allowExplicitClientWhenUnregistered && supplied) {
    return supplied;
  }
  if (opts.throwOnUnresolved) {
    throw new Error('Cannot resolve campaign/client ownership: resolveCampaignClientName_ is unavailable.');
  }
  return '';
}

/**
 * Normalizes a client name for safe comparison across logs and campaigns.
 * Returns '' for empty/unresolved names so unresolved records never match GROWTHTARGET.
 */
function normalizeTrackerClientKey_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return '';
  if (typeof isLocalAgencyClient_ === 'function' && isLocalAgencyClient_(clean)) {
    return 'GROWTHTARGET';
  }
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!norm) return '';
  if (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT') {
    return 'GROWTHTARGET';
  }
  return norm;
}

/**
 * Builds canonical Script Property prefix e.g. "eValuater" -> "CLIENT_EVALUATER_".
 */
function getTrackerClientPrefix_(clientName) {
  if (typeof normalizeClientPropertyPrefix_ === 'function') {
    return normalizeClientPropertyPrefix_(clientName);
  }
  const clean = String(clientName || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return clean ? ('CLIENT_' + clean + '_') : '';
}

/**
 * Rejects placeholder labels so non-secrets are never treated as live API keys.
 */
function isTrackerValidSecret_(val) {
  if (typeof isStudioValidSecretValue_ === 'function') {
    return isStudioValidSecretValue_(val);
  }
  const s = String(val || '').trim();
  if (!s) return false;
  const low = s.toLowerCase();
  if (low.indexOf('paste_') >= 0 || low.indexOf('paste ') >= 0) return false;
  if (low.indexOf('configured in script properties') >= 0 || low.indexOf('(protected)') >= 0) return false;
  if (low.indexOf('protected') >= 0 && s.length < 35) return false;
  if (low === 'placeholder' || low === 'none' || low === 'null' || low === 'undefined') return false;
  return true;
}

/**
 * Resolves a client-scoped Script Property with strict zero-fallback for external clients.
 */
function resolveTrackerSecret_(candidateKeys, campaignId, clientName, isLocal, ss, extraOpts) {
  const keys = Array.isArray(candidateKeys) ? candidateKeys : [candidateKeys];
  const eOpts = extraOpts || {};
  if (typeof resolveClientScopedSecret_ === 'function') {
    return resolveClientScopedSecret_(
      keys,
      { campaignId: campaignId, clientName: clientName },
      {
        throwOnMissing: false,
        allowExplicitClientWhenUnregistered: Boolean(eOpts.allowExplicitClientWhenUnregistered),
        spreadsheet: ss
      }
    );
  }

  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) {
    return { key: '', propertyUsed: '', expectedProperty: '' };
  }

  const props = PropertiesService.getScriptProperties().getProperties();
  const prefix = isLocal ? '' : getTrackerClientPrefix_(cleanClient);
  const expectedProperty = prefix + keys[0];

  for (let i = 0; i < keys.length; i++) {
    const propName = prefix + keys[i];
    const normTarget = propName.toUpperCase().replace(/[^A-Z0-9]/g, '');
    for (let k in props) {
      if (isLocal && String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isTrackerValidSecret_(props[k])) {
        return {
          key: String(props[k]).trim(),
          propertyUsed: k,
          expectedProperty: expectedProperty
        };
      }
    }
  }

  return { key: '', propertyUsed: '', expectedProperty: expectedProperty };
}

/**
 * Safely parses a numeric budget/credit setting cell (handles "$10.00" and rejects Dates).
 */
function parseTrackerNumber_(rawVal) {
  if (rawVal === '' || rawVal === null || rawVal === undefined || rawVal instanceof Date) {
    return NaN;
  }
  const cleaned = String(rawVal).replace(/[$,\s]/g, '').trim();
  if (!cleaned) return NaN;
  const num = parseFloat(cleaned);
  return isFinite(num) ? num : NaN;
}

/**
 * Builds a lookup map of Campaign ID -> normalized Client key from "Campaigns" and "Campaign Configuration".
 * Campaigns without a recorded Department are omitted rather than defaulted to Growth Target.
 */
function buildCampaignToClientKeyMap_(ss) {
  const map = {};
  if (!ss) return map;

  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const data = campSheet.getDataRange().getValues();
    const headers = data[0].map(function(h) {
      return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    });
    const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const deptIdx = headers.indexOf('DEPARTMENT') >= 0 ? headers.indexOf('DEPARTMENT') : 2;
    const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON');

    for (let r = 1; r < data.length; r++) {
      const cid = String(data[r][idIdx] || '').trim();
      if (!cid) continue;
      let dept = deptIdx >= 0 ? String(data[r][deptIdx] || '').trim() : '';
      if (!dept && jsonIdx >= 0 && data[r][jsonIdx]) {
        try {
          const parsed = JSON.parse(data[r][jsonIdx]);
          if (parsed && parsed.department) dept = String(parsed.department).trim();
        } catch (e) {}
      }
      if (dept) {
        map[cid.toLowerCase()] = normalizeTrackerClientKey_(dept);
      }
    }
  }

  const cfgSheet = ss.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const cfgData = cfgSheet.getDataRange().getValues();
    let cfgCid = '';
    let cfgDept = '';
    for (let r = 1; r < cfgData.length; r++) {
      const k = String(cfgData[r][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (k === 'CAMPAIGNID') cfgCid = String(cfgData[r][1] || '').trim();
      if (k === 'DEPARTMENT') cfgDept = String(cfgData[r][1] || '').trim();
    }
    if (cfgCid && cfgDept && !map[cfgCid.toLowerCase()]) {
      map[cfgCid.toLowerCase()] = normalizeTrackerClientKey_(cfgDept);
    }
  }

  return map;
}

/**
 * Short-TTL cached Campaign ID -> Client key lookup, lazily fetched only when
 * an API_Usage_Log row lacks an inline [Client: ...] tag.
 */
function getCachedCampaignToClientKeyMap_(ss) {
  if (!ss) return {};
  const campSheet = ss.getSheetByName('Campaigns');
  const campLastRow = campSheet ? campSheet.getLastRow() : 0;
  const cacheKey = 'TRACKER_CAMP_CLIENT_MAP_' + campLastRow;

  try {
    const cached = CacheService.getScriptCache().get(cacheKey);
    if (cached) {
      const parsed = JSON.parse(cached);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (e) {}

  const built = buildCampaignToClientKeyMap_(ss);
  try {
    CacheService.getScriptCache().put(cacheKey, JSON.stringify(built), 60);
  } catch (e2) {}
  return built;
}

/**
 * Extracts [LogID: LOG-...] from API_Usage_Log Details / Error text.
 */
function extractLogIdFromDetails_(detailsStr) {
  const m = String(detailsStr || '').match(/\[LogID:\s*([^\]]+)\]/i);
  return (m && m[1]) ? String(m[1]).trim() : '';
}

function sanitizeTrackerDetails_(rawText) {
  return String(rawText || '')
    .replace(/([?&](?:key|api_key|api|apikey|token|secret|auth|password)=)[^&\s"'<>]+/gi, '$1[REDACTED]')
    .replace(/\bAIza[0-9A-Za-z_-]{20,}\b/g, '[REDACTED_KEY]')
    .replace(/\bAQ\.[0-9A-Za-z._-]{20,}\b/g, '[REDACTED_KEY]')
    .replace(/(Bearer\s+)[A-Za-z0-9._-]{16,}/gi, '$1[REDACTED]');
}

/**
 * Groups sorted 1-based sheet row indices into contiguous spans, merging tiny gaps
 * to minimize Sheets API getRange() round-trips.
 */
function groupRowIndicesIntoSpans_(sortedRows, maxGapToMerge) {
  const spans = [];
  if (!sortedRows || sortedRows.length === 0) return spans;
  const gapLimit = Math.max(0, Number(maxGapToMerge) || 0);
  let start = sortedRows[0];
  let end = sortedRows[0];
  for (let i = 1; i < sortedRows.length; i++) {
    const r = sortedRows[i];
    if (r <= end + 1 + gapLimit) {
      if (r > end) end = r;
    } else {
      spans.push({ startRow: start, numRows: end - start + 1 });
      start = r;
      end = r;
    }
  }
  spans.push({ startRow: start, numRows: end - start + 1 });
  return spans;
}

/**
 * Ensures "API_Usage_Log" sheet exists with its 10 canonical headers.
 */
function ensureApiUsageLogSheet_(ss) {
  if (!ss) return null;
  let sheet = ss.getSheetByName('API_Usage_Log');
  if (!sheet) {
    sheet = ss.insertSheet('API_Usage_Log');
  }
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.appendRow([
      'Timestamp', 'Campaign ID', 'Service Name', 'Operation', 'HTTP Status',
      'Input Tokens / Units', 'Output Tokens', 'Est. Cost ($)', 'Status', 'Details / Error'
    ]);
  }
  return sheet;
}

/**
 * Alerts via email (1h cooldown) if writing an overflow queue record to Script Properties fails
 * (e.g., Script Properties 500 KB quota limit reached).
 */
function alertApiLogQueueFailure_(clientName, campaignId, usageId, cost, err) {
  const errMsg = String((err && err.message) ? err.message : err || 'Unknown error');
  Logger.log(
    'CRITICAL: Failed to queue API usage record "' + usageId + '" ($' + Number(cost || 0).toFixed(4) +
    ') in Script Properties after ScriptLock timeout: ' + errMsg
  );
  try {
    const cache = CacheService.getScriptCache();
    const cooldownKey = 'API_LOG_QUEUE_ALERT';
    if (cache && cache.get(cooldownKey)) return;

    const recipient = getClientAlertEmail_(clientName || '');
    if (recipient) {
      MailApp.sendEmail(
        recipient,
        '⚠️ CRITICAL: API Usage Queue Write Failed [' + (clientName || 'System') + ']',
        'AI Prospecting Studio could not acquire ScriptLock in time for API_Usage_Log and failed to save ' +
        'the fallback queue property "' + API_LOG_QUEUE_PREFIX_ + usageId + '" (Script Properties has a 500 KB store limit).\n\n' +
        'Campaign: ' + (campaignId || 'Unknown') + '\n' +
        'Usage ID: ' + usageId + '\n' +
        'Uncaptured Est. Cost: $' + Number(cost || 0).toFixed(4) + '\n' +
        'Error: ' + errMsg + '\n\n' +
        'Please inspect Script Properties for stale queue entries and review API_Usage_Log.'
      );
      if (cache) cache.put(cooldownKey, '1', 3600);
    }
  } catch (alertErr) {
    Logger.log('Alert dispatch error in alertApiLogQueueFailure_: ' + alertErr.message);
  }
}

/**
 * ============================================================================
 * O(1) DAILY SPEND LEDGER HELPERS (SCRIPT PROPERTIES)
 * ============================================================================
 */

function readLedgerMeta_(allProps) {
  let raw = '';
  try {
    raw = allProps
      ? (allProps[API_LEDGER_META_KEY_] || '')
      : (PropertiesService.getScriptProperties().getProperty(API_LEDGER_META_KEY_) || '');
  } catch (e) {}
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object' && parsed.dateIso) {
      return parsed;
    }
  } catch (e2) {}
  return null;
}

function readClientLedger_(clientKey, todayIso, allProps) {
  const empty = {
    dateIso: todayIso,
    todaySpend: 0,
    callsToday: 0,
    recentLogIds: []
  };
  if (!clientKey) return empty;

  const propKey = API_LEDGER_CLIENT_PREFIX_ + clientKey;
  let raw = '';
  try {
    raw = allProps
      ? (allProps[propKey] || '')
      : (PropertiesService.getScriptProperties().getProperty(propKey) || '');
  } catch (e) {}
  if (!raw) return empty;

  try {
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object' && String(parsed.dateIso || '') === todayIso) {
      return {
        dateIso: todayIso,
        todaySpend: Number(parsed.todaySpend) || 0,
        callsToday: Math.max(0, parseInt(parsed.callsToday, 10) || 0),
        recentLogIds: Array.isArray(parsed.recentLogIds) ? parsed.recentLogIds.slice() : []
      };
    }
  } catch (e2) {}
  return empty;
}

function ledgerHasLogId_(ledger, usageId) {
  if (!ledger || !usageId || !Array.isArray(ledger.recentLogIds)) return false;
  return ledger.recentLogIds.indexOf(usageId) >= 0;
}

function writeClientLedgerSafe_(clientKey, ledgerObj) {
  if (!clientKey || !ledgerObj) return;
  const clean = {
    dateIso: String(ledgerObj.dateIso || ''),
    todaySpend: Number((Number(ledgerObj.todaySpend) || 0).toFixed(6)),
    callsToday: Math.max(0, parseInt(ledgerObj.callsToday, 10) || 0),
    recentLogIds: Array.isArray(ledgerObj.recentLogIds)
      ? ledgerObj.recentLogIds.slice(-API_LEDGER_MAX_RECENT_IDS_)
      : []
  };

  let jsonStr = JSON.stringify(clean);
  while (jsonStr.length > 7500 && clean.recentLogIds.length > 0) {
    clean.recentLogIds.shift();
    jsonStr = JSON.stringify(clean);
  }
  PropertiesService.getScriptProperties().setProperty(API_LEDGER_CLIENT_PREFIX_ + clientKey, jsonStr);
}

/**
 * Order-independent full-day scan across all clients on API_Usage_Log.
 * Used during initial daily ledger creation or reconciliation after row count changes.
 */
function scanAllClientsTodayApiUsage_(ss, logSheet, tz, todayIso) {
  const byClient = {};
  const seenAllTodayLogIds = {};

  if (!logSheet || logSheet.getLastRow() <= 1) {
    return {
      byClient: byClient,
      seenAllTodayLogIds: seenAllTodayLogIds,
      sheetLastRow: logSheet ? logSheet.getLastRow() : 0
    };
  }

  const lastRow = logSheet.getLastRow();
  const approxMiddayMs = Date.parse(todayIso + 'T12:00:00Z');
  const hasValidWindow = !isNaN(approxMiddayMs);
  const windowPadMs = 48 * 60 * 60 * 1000;
  const minWindowMs = hasValidWindow ? (approxMiddayMs - windowPadMs) : -Infinity;
  const maxWindowMs = hasValidWindow ? (approxMiddayMs + windowPadMs) : Infinity;

  const matchingRows = [];
  const colAChunkSize = 10000;
  for (let start = 2; start <= lastRow; start += colAChunkSize) {
    const count = Math.min(colAChunkSize, lastRow - start + 1);
    const tsCol = logSheet.getRange(start, 1, count, 1).getValues();
    for (let i = 0; i < tsCol.length; i++) {
      const rawDate = tsCol[i][0];
      if (!rawDate) continue;
      const rowDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      const rowMs = rowDate.getTime();
      if (isNaN(rowMs)) continue;
      if (rowMs < minWindowMs || rowMs > maxWindowMs) continue;
      const rowIso = Utilities.formatDate(rowDate, tz, 'yyyy-MM-dd');
      if (rowIso === todayIso) {
        matchingRows.push(start + i);
      }
    }
  }

  if (matchingRows.length === 0) {
    return {
      byClient: byClient,
      seenAllTodayLogIds: seenAllTodayLogIds,
      sheetLastRow: lastRow
    };
  }

  const spans = groupRowIndicesIntoSpans_(matchingRows, 25);
  let campaignMap = null;

  for (let s = 0; s < spans.length; s++) {
    const span = spans[s];
    const chunk = logSheet.getRange(span.startRow, 1, span.numRows, 10).getValues();

    for (let r = 0; r < chunk.length; r++) {
      const rawDate = chunk[r][0];
      if (!rawDate) continue;

      const rowDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      if (isNaN(rowDate.getTime())) continue;

      const rowIso = Utilities.formatDate(rowDate, tz, 'yyyy-MM-dd');
      if (rowIso !== todayIso) continue;

      const rowDetails = String(chunk[r][9] || '');
      const lid = extractLogIdFromDetails_(rowDetails);
      if (lid) {
        if (seenAllTodayLogIds[lid]) {
          continue;
        }
        seenAllTodayLogIds[lid] = true;
      }

      const rowCampId = String(chunk[r][1] || '').trim().toLowerCase();
      let rowClientKey = '';

      // Prefer authoritative campaign ownership mapping before inline log tag fallback
      if (rowCampId) {
        if (campaignMap === null) {
          campaignMap = buildCampaignToClientKeyMap_(ss);
        }
        if (campaignMap[rowCampId]) {
          rowClientKey = campaignMap[rowCampId];
        }
      }
      if (!rowClientKey) {
        const tagMatch = rowDetails.match(/\[Client:\s*([^\]]+)\]/i);
        if (tagMatch && tagMatch[1]) {
          const fallbackKey = normalizeTrackerClientKey_(tagMatch[1]);
          if (fallbackKey && fallbackKey !== 'UNRESOLVED') {
            rowClientKey = fallbackKey;
          }
        }
      }

      if (rowClientKey) {
        if (!byClient[rowClientKey]) {
          byClient[rowClientKey] = {
            dateIso: todayIso,
            todaySpend: 0,
            callsToday: 0,
            recentLogIds: []
          };
        }
        const entry = byClient[rowClientKey];
        entry.callsToday++;
        entry.todaySpend = Number((entry.todaySpend + (parseFloat(chunk[r][7]) || 0)).toFixed(6));
        if (lid) {
          entry.recentLogIds.push(lid);
          if (entry.recentLogIds.length > API_LEDGER_MAX_RECENT_IDS_) {
            entry.recentLogIds.shift();
          }
        }
      }
    }
  }

  return {
    byClient: byClient,
    seenAllTodayLogIds: seenAllTodayLogIds,
    sheetLastRow: lastRow
  };
}

/**
 * Rebuilds the entire daily spend ledger across all clients from API_Usage_Log
 * and prunes stale previous-day client ledger entries (must be called under ScriptLock).
 */
function rebuildDailyUsageLedger_(ss, existingLogSheet, allProps, tz, todayIso) {
  const spreadsheet = ss || getTrackerSpreadsheet_();
  const timeZone = tz || ((spreadsheet && spreadsheet.getSpreadsheetTimeZone) ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone());
  const dateIso = todayIso || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  const logSheet = existingLogSheet || (spreadsheet ? spreadsheet.getSheetByName('API_Usage_Log') : null);
  const propsMap = allProps || PropertiesService.getScriptProperties().getProperties();
  const propsSvc = PropertiesService.getScriptProperties();

  const scan = scanAllClientsTodayApiUsage_(spreadsheet, logSheet, timeZone, dateIso);

  // Prune any stale or empty client ledger properties from prior days
  for (let k in propsMap) {
    if (String(k).indexOf(API_LEDGER_CLIENT_PREFIX_) !== 0) continue;
    const cKey = String(k).slice(API_LEDGER_CLIENT_PREFIX_.length);
    if (!scan.byClient[cKey]) {
      try { propsSvc.deleteProperty(k); } catch (e) {}
    }
  }

  const clientKeys = Object.keys(scan.byClient);
  clientKeys.forEach(function(cKey) {
    writeClientLedgerSafe_(cKey, scan.byClient[cKey]);
  });

  const meta = {
    dateIso: dateIso,
    sheetLastRow: scan.sheetLastRow,
    rebuiltAt: Date.now()
  };
  propsSvc.setProperty(API_LEDGER_META_KEY_, JSON.stringify(meta));

  return {
    meta: meta,
    clientLedgers: scan.byClient,
    seenAllTodayLogIds: scan.seenAllTodayLogIds
  };
}

/**
 * Ensures the daily spend ledger matches todayIso and logSheet.getLastRow() (must be called under ScriptLock).
 * Returns true if a rebuild was performed, false if O(1) ledger was already up-to-date.
 */
function ensureDailyLedgerUpToDate_(ss, existingLogSheet, allProps, tz, todayIso) {
  const propsMap = allProps || PropertiesService.getScriptProperties().getProperties();
  const meta = readLedgerMeta_(propsMap);
  const currentLastRow = existingLogSheet ? existingLogSheet.getLastRow() : 0;

  if (meta && String(meta.dateIso || '') === todayIso && Number(meta.sheetLastRow) === currentLastRow) {
    return false;
  }

  rebuildDailyUsageLedger_(ss, existingLogSheet, propsMap, tz, todayIso);
  return true;
}

/**
 * Incrementally applies newly written usage records to the O(1) daily spend ledger
 * once per usageId and advances API_LEDGER_META.sheetLastRow (must be called under ScriptLock).
 */
function applyUsageRecordsToLedger_(ss, tz, todayIso, records, newSheetLastRow) {
  const recs = Array.isArray(records) ? records : [];
  const propsSvc = PropertiesService.getScriptProperties();
  const allProps = propsSvc.getProperties();
  const dirtyLedgers = {};

  recs.forEach(function(rec) {
    if (!rec || !rec.clientKey || String(rec.dateIso || '') !== todayIso) return;
    const cKey = String(rec.clientKey);
    const uId = String(rec.usageId || '').trim();
    const cost = Number(rec.cost) || 0;

    if (!dirtyLedgers[cKey]) {
      dirtyLedgers[cKey] = readClientLedger_(cKey, todayIso, allProps);
    }
    const ledger = dirtyLedgers[cKey];
    if (uId && ledgerHasLogId_(ledger, uId)) {
      return;
    }

    ledger.todaySpend = Number((ledger.todaySpend + cost).toFixed(6));
    ledger.callsToday += 1;
    if (uId) {
      ledger.recentLogIds.push(uId);
      if (ledger.recentLogIds.length > API_LEDGER_MAX_RECENT_IDS_) {
        ledger.recentLogIds.shift();
      }
    }
  });

  Object.keys(dirtyLedgers).forEach(function(cKey) {
    writeClientLedgerSafe_(cKey, dirtyLedgers[cKey]);
  });

  const existingMeta = readLedgerMeta_(allProps) || {};
  const meta = {
    dateIso: todayIso,
    sheetLastRow: Number(newSheetLastRow) || 0,
    rebuiltAt: existingMeta.rebuiltAt || Date.now(),
    updatedAt: Date.now()
  };
  propsSvc.setProperty(API_LEDGER_META_KEY_, JSON.stringify(meta));
}

/**
 * Public reconciliation entry point for manual cost edits in API_Usage_Log
 * or optional scheduled reconciliation triggers.
 */
function rebuildApiDailyLedger() {
  const ss = getTrackerSpreadsheet_();
  if (!ss) {
    return { success: false, error: 'Spreadsheet not accessible.' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, error: 'Could not acquire ScriptLock to rebuild daily API ledger.' };
  }

  try {
    const tz = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
    const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const sheet = ensureApiUsageLogSheet_(ss);
    let allProps = PropertiesService.getScriptProperties().getProperties();

    const rebuilt = rebuildDailyUsageLedger_(ss, sheet, allProps, tz, todayIso);
    let drainedCount = 0;
    if (loadPendingApiLogQueueItems_(allProps).length > 0) {
      allProps = PropertiesService.getScriptProperties().getProperties();
      const drainRes = drainPendingApiUsageQueue_(ss, sheet, allProps, tz);
      drainedCount = drainRes ? (drainRes.drained || 0) : 0;
    }

    const finalMeta = readLedgerMeta_(null) || rebuilt.meta;
    const summary = {
      success: true,
      dateIso: todayIso,
      sheetLastRow: finalMeta.sheetLastRow,
      clientsReconciled: Object.keys(rebuilt.clientLedgers || {}).length,
      drainedQueueCount: drainedCount
    };
    Logger.log('>>> rebuildApiDailyLedger() complete: ' + JSON.stringify(summary));
    return summary;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Reads all pending API_LOG_Q_* items from Script Properties without holding ScriptLock.
 */
function loadPendingApiLogQueueItems_(allProps) {
  const props = allProps || PropertiesService.getScriptProperties().getProperties();
  const items = [];
  for (let k in props) {
    if (String(k).indexOf(API_LOG_QUEUE_PREFIX_) !== 0) continue;
    try {
      const parsed = JSON.parse(props[k]);
      if (parsed && typeof parsed === 'object') {
        parsed.propKey = k;
        items.push(parsed);
      }
    } catch (e) {}
  }
  items.sort(function(a, b) {
    return (Number(a.timestampMs) || 0) - (Number(b.timestampMs) || 0);
  });
  return items;
}

/**
 * Reads and prunes expired/superseded active budget reservations for one client.
 */
function readClientReservations_(clientKey, todayIso, supersededResIds, allProps) {
  const result = {
    propKey: API_BUDGET_RES_PREFIX_ + clientKey,
    activeMap: {},
    totalReservedUsd: 0,
    hadStaleOrSuperseded: false
  };
  if (!clientKey) return result;

  let raw = '';
  try {
    raw = allProps
      ? (allProps[result.propKey] || '')
      : (PropertiesService.getScriptProperties().getProperty(result.propKey) || '');
  } catch (e) {}

  if (!raw) return result;

  let parsed = {};
  try {
    parsed = JSON.parse(raw || '{}');
  } catch (e) {
    result.hadStaleOrSuperseded = true;
    return result;
  }
  if (!parsed || typeof parsed !== 'object') {
    result.hadStaleOrSuperseded = true;
    return result;
  }

  const now = Date.now();
  const sup = supersededResIds || {};

  for (let resId in parsed) {
    const entry = parsed[resId];
    if (!entry || typeof entry !== 'object') {
      result.hadStaleOrSuperseded = true;
      continue;
    }
    const exp = Number(entry.expiresAt) || 0;
    const amt = Number(entry.amountUsd) || 0;
    const isExpired = (exp <= now) || (todayIso && String(entry.dateIso || '') !== todayIso);
    const isSuperseded = Boolean(sup[resId]);
    if (isExpired || isSuperseded || amt < 0) {
      result.hadStaleOrSuperseded = true;
      continue;
    }
    result.activeMap[resId] = entry;
    result.totalReservedUsd += amt;
  }

  return result;
}

/**
 * Persists or clears the reservation map for clientKey (must be called under ScriptLock).
 */
function writeClientReservations_(clientKey, activeMap) {
  if (!clientKey) return;
  const propKey = API_BUDGET_RES_PREFIX_ + clientKey;
  const keys = activeMap ? Object.keys(activeMap) : [];
  const props = PropertiesService.getScriptProperties();
  if (keys.length === 0) {
    props.deleteProperty(propKey);
  } else {
    props.setProperty(propKey, JSON.stringify(activeMap));
  }
}

/**
 * Removes specific reservation IDs and expired entries for a client (must be called under ScriptLock).
 */
function releaseClientReservationsByIds_(clientKey, resIdsToRemove, todayIso) {
  if (!clientKey) return;
  const removeMap = {};
  (resIdsToRemove || []).forEach(function(id) {
    if (id) removeMap[String(id)] = true;
  });
  const current = readClientReservations_(clientKey, todayIso, removeMap, null);
  if (current.hadStaleOrSuperseded) {
    writeClientReservations_(clientKey, current.activeMap);
  }
}

/**
 * Explicitly releases an in-flight reservation when a guarded call fails before making an external request.
 */
function releaseApiBudgetReservation_(campaignId, explicitClientName, reservationId) {
  const resId = String(reservationId || '').trim();
  if (!resId) return;

  const ss = getTrackerSpreadsheet_();
  let clientName = '';
  try {
    clientName = resolveTrackerClientName_(ss, campaignId, explicitClientName, {
      throwOnUnresolved: false,
      throwOnMismatch: false,
      allowExplicitClientWhenUnregistered: true
    });
  } catch (e) {}
  const clientKey = normalizeTrackerClientKey_(clientName);
  if (!clientKey) return;

  if (ACTIVE_API_EXEC_RESERVATIONS_[clientKey] === resId) {
    delete ACTIVE_API_EXEC_RESERVATIONS_[clientKey];
  }

  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  if (alreadyHeld || lock.tryLock(5000)) {
    try {
      releaseClientReservationsByIds_(clientKey, [resId], todayIso);
    } finally {
      if (!alreadyHeld) {
        try { lock.releaseLock(); } catch (eUnlock) {}
      }
    }
  }
}

/**
 * Drains pending API_LOG_Q_* queue items into API_Usage_Log under ScriptLock,
 * reconciles/updates the O(1) daily spend ledger once per usageId, formats timestamps
 * in ISO-8601 (yyyy-mm-dd hh:mm:ss), and deletes temporary queue keys ONLY after flush.
 */
function drainPendingApiUsageQueue_(ss, existingSheet, allProps, tz) {
  const propsMap = allProps || PropertiesService.getScriptProperties().getProperties();
  const items = loadPendingApiLogQueueItems_(propsMap);
  if (items.length === 0) {
    return { drained: 0, deduped: 0, seenLogIds: {} };
  }

  const spreadsheet = ss || getTrackerSpreadsheet_();
  if (!spreadsheet) {
    return { drained: 0, deduped: 0, seenLogIds: {} };
  }

  const sheet = existingSheet || ensureApiUsageLogSheet_(spreadsheet);
  if (!sheet) {
    return { drained: 0, deduped: 0, seenLogIds: {} };
  }

  const timeZone = tz || (spreadsheet.getSpreadsheetTimeZone ? spreadsheet.getSpreadsheetTimeZone() : Session.getScriptTimeZone());
  const todayIso = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

  // Ensure ledger matches current sheet rows before draining new queue items
  ensureDailyLedgerUpToDate_(spreadsheet, sheet, propsMap, timeZone, todayIso);

  const existingLogIds = {};
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    if (lastRow - 1 <= 1000) {
      const colJ = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
      for (let i = 0; i < colJ.length; i++) {
        const lid = extractLogIdFromDetails_(colJ[i][0]);
        if (lid) existingLogIds[lid] = true;
      }
    } else {
      let minQueuedMs = Infinity;
      let maxQueuedMs = -Infinity;
      items.forEach(function(item) {
        const t = Number(item.timestampMs) || Date.now();
        if (t < minQueuedMs) minQueuedMs = t;
        if (t > maxQueuedMs) maxQueuedMs = t;
      });
      const padMs = 48 * 60 * 60 * 1000;
      const minW = minQueuedMs - padMs;
      const maxW = maxQueuedMs + padMs;
      const candidateRows = [];
      const tailStart = Math.max(2, lastRow - 300 + 1);
      const colAChunkSize = 10000;
      for (let start = 2; start <= lastRow; start += colAChunkSize) {
        const count = Math.min(colAChunkSize, lastRow - start + 1);
        const tsCol = sheet.getRange(start, 1, count, 1).getValues();
        for (let i = 0; i < tsCol.length; i++) {
          const rowNum = start + i;
          if (rowNum >= tailStart) {
            candidateRows.push(rowNum);
            continue;
          }
          const rawDate = tsCol[i][0];
          if (!rawDate) continue;
          const rowDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
          const rowMs = rowDate.getTime();
          if (!isNaN(rowMs) && rowMs >= minW && rowMs <= maxW) {
            candidateRows.push(rowNum);
          }
        }
      }
      const idSpans = groupRowIndicesIntoSpans_(candidateRows, 25);
      for (let s = 0; s < idSpans.length; s++) {
        const colJ = sheet.getRange(idSpans[s].startRow, 10, idSpans[s].numRows, 1).getValues();
        for (let i = 0; i < colJ.length; i++) {
          const lid = extractLogIdFromDetails_(colJ[i][0]);
          if (lid) existingLogIds[lid] = true;
        }
      }
    }
  }

  // Also include recentLogIds from today's client ledgers
  const freshProps = PropertiesService.getScriptProperties().getProperties();
  const ledgerByClientCache = {};
  function getLedgerCached(cKey) {
    if (!cKey) return null;
    if (!ledgerByClientCache[cKey]) {
      ledgerByClientCache[cKey] = readClientLedger_(cKey, todayIso, freshProps);
    }
    return ledgerByClientCache[cKey];
  }

  const rowsToAppend = [];
  const ledgerRecordsToApply = [];
  const propsToDelete = [];
  const resIdsByClient = {};
  let deduped = 0;

  items.forEach(function(item) {
    const uId = String(item.usageId || '').trim();
    const cKey = String(item.clientKey || '').trim();
    const cLedger = getLedgerCached(cKey);
    const seenInSheetOrLedger = Boolean(uId && (existingLogIds[uId] || (cLedger && ledgerHasLogId_(cLedger, uId))));

    if (cKey && item.replacesReservationId) {
      if (!resIdsByClient[cKey]) resIdsByClient[cKey] = [];
      resIdsByClient[cKey].push(item.replacesReservationId);
    }

    if (seenInSheetOrLedger) {
      deduped++;
      propsToDelete.push(item.propKey);
      return;
    }

    if (Array.isArray(item.row) && item.row.length === 10) {
      const rowCopy = item.row.slice();
      rowCopy[0] = item.timestampMs ? new Date(Number(item.timestampMs)) : new Date();
      rowsToAppend.push(rowCopy);
      ledgerRecordsToApply.push({
        usageId: uId,
        clientKey: cKey,
        dateIso: String(item.dateIso || Utilities.formatDate(rowCopy[0], timeZone, 'yyyy-MM-dd')),
        cost: Number(item.cost) || 0
      });
      if (uId) existingLogIds[uId] = true;
      propsToDelete.push(item.propKey);
    } else {
      propsToDelete.push(item.propKey);
    }
  });

  if (rowsToAppend.length > 0) {
    const appendStart = sheet.getLastRow() + 1;
    sheet.getRange(appendStart, 1, rowsToAppend.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.getRange(appendStart, 1, rowsToAppend.length, 10).setValues(rowsToAppend);
    SpreadsheetApp.flush();
    const postFlushLastRow = sheet.getLastRow();
    applyUsageRecordsToLedger_(spreadsheet, timeZone, todayIso, ledgerRecordsToApply, postFlushLastRow);
  }

  // Only delete temporary queue keys and release superseded holds AFTER flush + ledger update
  const props = PropertiesService.getScriptProperties();
  propsToDelete.forEach(function(pk) {
    try { props.deleteProperty(pk); } catch (e) {}
  });

  Object.keys(resIdsByClient).forEach(function(cKey) {
    releaseClientReservationsByIds_(cKey, resIdsByClient[cKey], todayIso);
  });

  return {
    drained: rowsToAppend.length,
    deduped: deduped,
    seenLogIds: existingLogIds
  };
}

/**
 * Order-independent today spend scan on API_Usage_Log for one client.
 * Retained for compatibility and read-only lock-busy fallbacks; normal checks use the O(1) ledger.
 */
function tailScanTodayApiUsage_(ss, logSheet, tz, todayIso, targetClientKey) {
  const scan = scanAllClientsTodayApiUsage_(ss, logSheet, tz, todayIso);
  const entry = (scan.byClient && targetClientKey && scan.byClient[targetClientKey])
    ? scan.byClient[targetClientKey]
    : { todaySpend: 0, callsToday: 0 };
  return {
    todaySpend: Number(entry.todaySpend) || 0,
    callsToday: Number(entry.callsToday) || 0,
    seenTodayLogIds: scan.seenAllTodayLogIds || {}
  };
}

/**
 * Centralized logging function for any external API request.
 * Assigns a unique [LogID: ...], ensures attempted [Model: ...] is recorded on errors/calls,
 * formats Col A timestamps in ISO-8601 (yyyy-mm-dd hh:mm:ss), adds Gemini Search Grounding
 * query fees when groundingQueries > 0, reconciles/updates the O(1) daily spend ledger,
 * drains overflow queue items, flushes inside lock, clears matching in-flight budget
 * reservation, and falls back to API_LOG_Q_{usageId} if ScriptLock times out.
 */
function logApiUsage_(data) {
  const payload = data || {};
  const ss = getTrackerSpreadsheet_();
  const timestamp = new Date();
  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(timestamp, tz, 'yyyy-MM-dd');

  const rawCampaignId = String(payload.campaignId || '').trim();
  const campaignId = rawCampaignId || 'CMP-DEFAULT';
  let clientName = '';
  try {
    clientName = resolveTrackerClientName_(ss, rawCampaignId, payload.clientName ? payload.clientName : '', {
      throwOnUnresolved: false,
      throwOnMismatch: false,
      allowExplicitClientWhenUnregistered: true
    });
  } catch (e) {}
  if (!clientName) clientName = 'Unresolved';

  const clientKey = normalizeTrackerClientKey_(clientName);
  const serviceName = payload.serviceName || 'Unknown';
  const operation = payload.operation || 'API Call';
  const httpStatus = payload.httpStatus || 200;
  const inputUnits = Number(payload.inputUnits) || 0;
  const outputUnits = Number(payload.outputUnits) || 0;
  const groundingQueries = Math.max(0, Number(payload.groundingQueries) || 0);
  const status = payload.status || 'SUCCESS';
  const modelName = payload.modelName || serviceName;

  const hasExplicitUsageId = Boolean(payload.usageId && String(payload.usageId).trim());
  const usageId = hasExplicitUsageId
    ? String(payload.usageId).trim()
    : ('LOG-' + Utilities.getUuid().slice(0, 12).toUpperCase());
  const rawDetails = sanitizeTrackerDetails_(payload.details || '');
  const expectedClientPrefix = '[Client: ' + clientName + ']';
  const startsWithExpectedClient = rawDetails.toLowerCase().indexOf(expectedClientPrefix.toLowerCase()) === 0;
  let details = startsWithExpectedClient
    ? rawDetails
    : (expectedClientPrefix + ' ' + rawDetails).trim();
  if (modelName && String(modelName) !== String(serviceName) &&
      details.toLowerCase().indexOf(String(modelName).toLowerCase()) < 0) {
    details = (details + ' [Model: ' + modelName + ']').trim();
  }
  if (details.indexOf('[LogID:') < 0) {
    details = (details + ' [LogID: ' + usageId + ']').trim();
  }

  const cost = calculateApiCost_(modelName, inputUnits, outputUnits, serviceName, {
    groundingQueries: groundingQueries
  });
  const row = [
    timestamp,
    campaignId,
    serviceName,
    operation,
    httpStatus,
    inputUnits,
    outputUnits,
    cost,
    status,
    details
  ];

  // Consume matching in-flight reservation ID (if any) from this execution
  let replacesReservationId = String(payload.reservationId || '').trim();
  if (!replacesReservationId && clientKey && ACTIVE_API_EXEC_RESERVATIONS_[clientKey]) {
    replacesReservationId = ACTIVE_API_EXEC_RESERVATIONS_[clientKey];
  }
  if (clientKey && ACTIVE_API_EXEC_RESERVATIONS_[clientKey] === replacesReservationId) {
    delete ACTIVE_API_EXEC_RESERVATIONS_[clientKey];
  }

  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  const gotLock = alreadyHeld || lock.tryLock(10000);

  if (gotLock) {
    try {
      if (ss) {
        const sheet = ensureApiUsageLogSheet_(ss);
        let allProps = PropertiesService.getScriptProperties().getProperties();

        // Keep O(1) ledger aligned with sheet BEFORE draining/appending
        const rebuilt = ensureDailyLedgerUpToDate_(ss, sheet, allProps, tz, todayIso);
        if (rebuilt) {
          allProps = PropertiesService.getScriptProperties().getProperties();
        }

        const drainInfo = drainPendingApiUsageQueue_(ss, sheet, allProps, tz);
        if (drainInfo.drained > 0) {
          allProps = PropertiesService.getScriptProperties().getProperties();
        }

        const clientLedger = clientKey ? readClientLedger_(clientKey, todayIso, allProps) : null;
        let alreadyWritten = Boolean(
          (drainInfo.seenLogIds && drainInfo.seenLogIds[usageId]) ||
          (clientLedger && ledgerHasLogId_(clientLedger, usageId))
        );

        // If caller explicitly supplied a custom usageId not seen in recentLogIds, check recent sheet rows too
        if (!alreadyWritten && hasExplicitUsageId && sheet && sheet.getLastRow() > 1) {
          const checkCount = Math.min(sheet.getLastRow() - 1, 300);
          const checkStart = sheet.getLastRow() - checkCount + 1;
          const recentColJ = sheet.getRange(checkStart, 10, checkCount, 1).getValues();
          for (let i = recentColJ.length - 1; i >= 0; i--) {
            if (extractLogIdFromDetails_(recentColJ[i][0]) === usageId) {
              alreadyWritten = true;
              break;
            }
          }
        }

        if (sheet && !alreadyWritten) {
          const targetRow = sheet.getLastRow() + 1;
          sheet.getRange(targetRow, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
          sheet.getRange(targetRow, 1, 1, 10).setValues([row]);
          SpreadsheetApp.flush();
          const postAppendLastRow = sheet.getLastRow();
          applyUsageRecordsToLedger_(ss, tz, todayIso, [{
            usageId: uIdFallback_(usageId),
            clientKey: clientKey,
            dateIso: todayIso,
            cost: cost
          }], postAppendLastRow);
        }
      }

      if (clientKey) {
        releaseClientReservationsByIds_(clientKey, replacesReservationId ? [replacesReservationId] : [], todayIso);
      }
      return;
    } catch (err) {
      Logger.log('>>> ERROR in logApiUsage_ (falling back to queue property): ' + err.toString());
    } finally {
      if (!alreadyHeld) {
        try { lock.releaseLock(); } catch (eUnlock) {}
      }
    }
  } else {
    Logger.log('>>> WARNING: ApiTracker ScriptLock timed out after 10s; queuing ' + usageId + ' to temporary Script Property.');
  }

  // Fallback when ScriptLock timed out or sheet write errored: write individual temporary queue property
  try {
    const qPayload = {
      usageId: usageId,
      clientKey: clientKey,
      clientName: clientName,
      campaignId: campaignId,
      timestampMs: timestamp.getTime(),
      dateIso: todayIso,
      cost: cost,
      replacesReservationId: replacesReservationId,
      row: row
    };
    PropertiesService.getScriptProperties().setProperty(
      API_LOG_QUEUE_PREFIX_ + usageId,
      JSON.stringify(qPayload)
    );
  } catch (propErr) {
    alertApiLogQueueFailure_(clientName, campaignId, usageId, cost, propErr);
  }
}

function uIdFallback_(id) {
  return String(id || '').trim();
}

/**
 * Calculates estimated dollar cost based on APP_CONFIG pricing (exact + longest-prefix match)
 * with conservative LLM, Search API, B2B DB & Verifier fallback pricing, plus optional
 * Gemini Search Grounding query billing ({ groundingQueries: N }).
 */
function calculateApiCost_(modelName, inputUnits, outputUnits, serviceName, extraOptions) {
  try {
    const pricing = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails && APP_CONFIG.guardrails.pricing)
      ? APP_CONFIG.guardrails.pricing
      : {};

    const extra = (extraOptions && typeof extraOptions === 'object') ? extraOptions : {};
    const groundingQueries = Math.max(0, Number(extra.groundingQueries) || 0);

    const rateKey = String(modelName || '').trim();
    const rateKeyLow = rateKey.toLowerCase();
    const serviceKey = String(serviceName || '').trim();
    const serviceKeyLow = serviceKey.toLowerCase();
    const inUnits = Number(inputUnits) || 0;
    const outUnits = Number(outputUnits) || 0;

    function computeFromSpec(spec) {
      if (!spec) return null;
      if (spec.inputPer1M !== undefined) {
        const inputCost = (inUnits / 1000000) * Number(spec.inputPer1M);
        const outputCost = (outUnits / 1000000) * Number(spec.outputPer1M || 0);
        return Number((inputCost + outputCost).toFixed(6));
      }
      if (spec.costPerUnit !== undefined) {
        return Number((inUnits * Number(spec.costPerUnit)).toFixed(4));
      }
      return null;
    }

    let baseCost = null;

    // 1. Exact match on modelName
    if (rateKey && pricing[rateKey]) {
      baseCost = computeFromSpec(pricing[rateKey]);
    }

    // 2. Case-insensitive & longest-prefix match on modelName (e.g. gpt-4o-2024-11-20 -> gpt-4o)
    if (baseCost === null && rateKeyLow) {
      let bestKey = '';
      Object.keys(pricing).forEach(function(k) {
        const kLow = k.toLowerCase();
        if (rateKeyLow === kLow || rateKeyLow.indexOf(kLow) === 0) {
          if (k.length > bestKey.length) bestKey = k;
        }
      });
      if (bestKey) {
        baseCost = computeFromSpec(pricing[bestKey]);
      }
    }

    // 3. Exact or case-insensitive match on serviceName (Search, B2B DB, Verifier)
    if (baseCost === null && serviceKey && pricing[serviceKey]) {
      baseCost = computeFromSpec(pricing[serviceKey]);
    }
    if (baseCost === null && serviceKeyLow) {
      const svcMatch = Object.keys(pricing).find(function(k) {
        return k.toLowerCase() === serviceKeyLow;
      });
      if (svcMatch) {
        baseCost = computeFromSpec(pricing[svcMatch]);
      }
    }

    // Search, B2B Database & Verifier fallbacks
    if (baseCost === null) {
      if (serviceKeyLow.indexOf('searchapi') >= 0 || rateKeyLow.indexOf('searchapi') >= 0) {
        const c = (pricing['SearchAPI.io'] && pricing['SearchAPI.io'].costPerUnit !== undefined) ? Number(pricing['SearchAPI.io'].costPerUnit) : 0.004;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('serpapi') >= 0 || rateKeyLow.indexOf('serpapi') >= 0) {
        const c = (pricing['SerpApi'] && pricing['SerpApi'].costPerUnit !== undefined) ? Number(pricing['SerpApi'].costPerUnit) : 0.015;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('serper') >= 0 || rateKeyLow.indexOf('serper') >= 0) {
        const c = (pricing['Serper'] && pricing['Serper'].costPerUnit !== undefined) ? Number(pricing['Serper'].costPerUnit) : 0.001;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('custom search') >= 0 || rateKeyLow.indexOf('custom search') >= 0) {
        const c = (pricing['Custom Search'] && pricing['Custom Search'].costPerUnit !== undefined) ? Number(pricing['Custom Search'].costPerUnit) : 0.002;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (
        serviceKeyLow.indexOf('apollo search') >= 0 ||
        serviceKeyLow.indexOf('apollo company search') >= 0 ||
        rateKeyLow.indexOf('api_search') >= 0 ||
        rateKeyLow.indexOf('mixed_companies') >= 0
      ) {
        baseCost = 0;
      } else if (serviceKeyLow.indexOf('apollo') >= 0 || rateKeyLow.indexOf('apollo') >= 0) {
        const c = (pricing['Apollo.io'] && pricing['Apollo.io'].costPerUnit !== undefined) ? Number(pricing['Apollo.io'].costPerUnit) : 0.020;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('hunter discover') >= 0 || rateKeyLow.indexOf('hunter discover') >= 0) {
        baseCost = 0;
      } else if (serviceKeyLow.indexOf('hunter verifier') >= 0 || rateKeyLow.indexOf('hunter verifier') >= 0) {
        const c = (pricing['Hunter Verifier'] && pricing['Hunter Verifier'].costPerUnit !== undefined) ? Number(pricing['Hunter Verifier'].costPerUnit) : 0.011;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('hunter') >= 0 || rateKeyLow.indexOf('hunter') >= 0) {
        const c = (pricing['Hunter.io'] && pricing['Hunter.io'].costPerUnit !== undefined) ? Number(pricing['Hunter.io'].costPerUnit) : 0.025;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('pdl company') >= 0 || rateKeyLow.indexOf('pdl company') >= 0) {
        const c = (pricing['PDL Company'] && pricing['PDL Company'].costPerUnit !== undefined) ? Number(pricing['PDL Company'].costPerUnit) : 0.100;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('people data labs') >= 0 || serviceKeyLow === 'pdl' || rateKeyLow.indexOf('pdl') >= 0) {
        const c = (pricing['People Data Labs'] && pricing['People Data Labs'].costPerUnit !== undefined) ? Number(pricing['People Data Labs'].costPerUnit) : 0.280;
        baseCost = Number((inUnits * c).toFixed(4));
      } else if (serviceKeyLow.indexOf('custom b2b') >= 0 || rateKeyLow.indexOf('custom b2b') >= 0) {
        const c = (pricing['Custom B2B'] && pricing['Custom B2B'].costPerUnit !== undefined) ? Number(pricing['Custom B2B'].costPerUnit) : 0.025;
        baseCost = Number((inUnits * c).toFixed(4));
      }
    }

    // 4. Conservative fallback for unmapped LLM models when tokens were consumed
    if (baseCost === null && (inUnits > 0 || outUnits > 0)) {
      if (serviceKeyLow.indexOf('openai') >= 0 || rateKeyLow.indexOf('gpt') >= 0 || /^o\d/.test(rateKeyLow)) {
        baseCost = Number((((inUnits / 1000000) * 2.50) + ((outUnits / 1000000) * 10.00)).toFixed(6));
      } else if (serviceKeyLow.indexOf('gemini') >= 0 || rateKeyLow.indexOf('gemini') >= 0) {
        baseCost = Number((((inUnits / 1000000) * 0.75) + ((outUnits / 1000000) * 3.75)).toFixed(6));
      }
    }

    const totalBase = Number(baseCost) || 0;
    let groundingCost = 0;
    if (groundingQueries > 0) {
      const groundingSpec = pricing['Gemini Search Grounding'];
      const groundingRate = (groundingSpec && groundingSpec.costPerUnit !== undefined)
        ? Number(groundingSpec.costPerUnit)
        : 0.014;
      if (isFinite(groundingRate) && groundingRate > 0) {
        groundingCost = groundingQueries * groundingRate;
      }
    }

    return Number((totalBase + groundingCost).toFixed(6));
  } catch (e) {
    return 0;
  }
}

/**
 * Computes a defensible upper-bound reservation USD amount from explicit options,
 * unit/token/grounding estimation parameters, or the safe default reservation ceiling.
 */
function estimateApiReserveUsd_(options, defaultReserve) {
  const opts = options || {};
  const fallback = (Number(defaultReserve) > 0) ? Number(defaultReserve) : API_DEFAULT_RESERVATION_USD_;

  if (opts.reserveUsd !== undefined && opts.reserveUsd !== null && opts.reserveUsd !== '') {
    const explicit = Number(opts.reserveUsd);
    if (isFinite(explicit) && explicit > 0) {
      return Number(explicit.toFixed(6));
    }
  }

  const svc = String(opts.serviceName || '').trim();
  const mdl = String(opts.modelName || '').trim();
  const groundingQueries = Math.max(0, Number(opts.groundingQueries) || 0);
  if (svc || mdl) {
    if (opts.estimatedUnits !== undefined && Number(opts.estimatedUnits) > 0) {
      const unitCost = calculateApiCost_(mdl || svc, Number(opts.estimatedUnits), 0, svc, {
        groundingQueries: groundingQueries
      });
      if (unitCost > 0) return Number(unitCost.toFixed(6));
    }
    if (opts.estimatedInputTokens !== undefined || opts.estimatedMaxOutputTokens !== undefined || groundingQueries > 0) {
      const inTok = Math.max(0, Number(opts.estimatedInputTokens) || 0);
      const outTok = Math.max(0, Number(opts.estimatedMaxOutputTokens) || 0);
      if (inTok > 0 || outTok > 0 || groundingQueries > 0) {
        const llmCost = calculateApiCost_(mdl || svc, inTok, outTok, svc, {
          groundingQueries: groundingQueries
        });
        if (llmCost > 0) {
          // 25% buffer for grounding/thinking/system token overhead, minimum $0.005
          return Number(Math.max(0.005, llmCost * 1.25).toFixed(6));
        }
      }
    }
  }

  return Number(fallback.toFixed(6));
}

/**
 * Computes today's spend in O(1) from the Script Properties daily ledger
 * (rebuilding automatically from API_Usage_Log only on day rollover or row-count
 * mismatch) + pending API_LOG_Q_* queue + active non-expired in-flight reservations,
 * strictly scoped to one verified Client / Owner. Fails closed on unresolved ownership.
 */
function getClientBudgetSummary_(campaignId, explicitClientName, spreadsheet, options) {
  const ss = spreadsheet || getTrackerSpreadsheet_();
  const opts = options || {};
  const targetClientName = resolveTrackerClientName_(ss, campaignId, explicitClientName, {
    throwOnUnresolved: true,
    throwOnMismatch: true,
    allowExplicitClientWhenUnregistered: Boolean(opts.allowExplicitClientWhenUnregistered)
  });

  const targetClientKey = normalizeTrackerClientKey_(targetClientName);
  if (!targetClientKey) {
    throw new Error('Cannot compute client budget summary: Client / Owner could not be resolved.');
  }

  let allProps = opts._prefetchedProps || PropertiesService.getScriptProperties().getProperties();
  const isExternalClient = (targetClientKey !== 'GROWTHTARGET');
  const clientCapProp = isExternalClient ? (getTrackerClientPrefix_(targetClientName) + 'DAILY_SPEND_CAP_USD') : '';
  const normClientCapKey = clientCapProp.toUpperCase().replace(/[^A-Z0-9]/g, '');

  let defaultDailyCap = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails)
    ? Number(APP_CONFIG.guardrails.defaultDailySpendCapUsd)
    : 10.00;
  let clientDailyCap = null;
  let capSource = 'Default (Config)';

  if (ss) {
    const agentSheet = ss.getSheetByName('Agent Settings');
    if (agentSheet && agentSheet.getLastRow() > 1) {
      const rows = agentSheet.getRange(2, 1, agentSheet.getLastRow() - 1, 4).getValues();
      for (let i = 0; i < rows.length; i++) {
        const cleanKey = String(rows[i][1] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        const parsedVal = parseTrackerNumber_(rows[i][2]);
        if (isNaN(parsedVal) || parsedVal < 0) continue;

        if (cleanKey === 'DAILYSPENDCAPUSD') {
          defaultDailyCap = parsedVal;
          if (!isExternalClient) capSource = 'Agent Settings (DAILY_SPEND_CAP_USD)';
        } else if (isExternalClient && cleanKey === normClientCapKey) {
          clientDailyCap = parsedVal;
          capSource = 'Agent Settings (' + clientCapProp + ')';
        }
      }
    }
  }

  if (isExternalClient && clientDailyCap === null && clientCapProp) {
    const propVal = allProps[clientCapProp];
    const parsedProp = parseTrackerNumber_(propVal);
    if (!isNaN(parsedProp) && parsedProp >= 0) {
      clientDailyCap = parsedProp;
      capSource = 'Script Properties (' + clientCapProp + ')';
    }
  } else if (!isExternalClient && capSource === 'Default (Config)') {
    const localPropVal = allProps['DAILY_SPEND_CAP_USD'];
    const parsedLocal = parseTrackerNumber_(localPropVal);
    if (!isNaN(parsedLocal) && parsedLocal >= 0) {
      defaultDailyCap = parsedLocal;
      capSource = 'Script Properties (DAILY_SPEND_CAP_USD)';
    }
  }

  const dailyCap = (isExternalClient && clientDailyCap !== null) ? clientDailyCap : defaultDailyCap;

  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const logSheet = ss ? ss.getSheetByName('API_Usage_Log') : null;
  const currentLastRow = logSheet ? logSheet.getLastRow() : 0;
  const meta = readLedgerMeta_(allProps);
  const needsRebuild = !meta || String(meta.dateIso || '') !== todayIso || Number(meta.sheetLastRow) !== currentLastRow;

  let clientLedger = null;
  let seenTodayLogIds = {};

  if (!needsRebuild) {
    // Fast O(1) path: zero API_Usage_Log row scans
    clientLedger = readClientLedger_(targetClientKey, todayIso, allProps);
    (clientLedger.recentLogIds || []).forEach(function(lid) {
      if (lid) seenTodayLogIds[lid] = true;
    });
  } else {
    const lock = LockService.getScriptLock();
    const alreadyHeld = lock.hasLock();
    const gotLock = alreadyHeld || lock.tryLock(5000);

    if (gotLock) {
      try {
        const freshProps = PropertiesService.getScriptProperties().getProperties();
        const freshLastRow = logSheet ? logSheet.getLastRow() : 0;
        const freshMeta = readLedgerMeta_(freshProps);
        let rebuilt = null;

        if (!freshMeta || String(freshMeta.dateIso || '') !== todayIso || Number(freshMeta.sheetLastRow) !== freshLastRow) {
          rebuilt = rebuildDailyUsageLedger_(ss, logSheet, freshProps, tz, todayIso);
        }

        allProps = PropertiesService.getScriptProperties().getProperties();
        clientLedger = (rebuilt && rebuilt.clientLedgers && rebuilt.clientLedgers[targetClientKey])
          ? rebuilt.clientLedgers[targetClientKey]
          : readClientLedger_(targetClientKey, todayIso, allProps);

        if (rebuilt && rebuilt.seenAllTodayLogIds) {
          seenTodayLogIds = rebuilt.seenAllTodayLogIds;
        } else {
          (clientLedger.recentLogIds || []).forEach(function(lid) {
            if (lid) seenTodayLogIds[lid] = true;
          });
        }
      } finally {
        if (!alreadyHeld) {
          try { lock.releaseLock(); } catch (eUnlock) {}
        }
      }
    } else {
      // Lock busy (another batch run is mid-write): read-only fallback without mutating Script Properties
      const fallbackStats = tailScanTodayApiUsage_(ss, logSheet, tz, todayIso, targetClientKey);
      clientLedger = {
        dateIso: todayIso,
        todaySpend: fallbackStats.todaySpend,
        callsToday: fallbackStats.callsToday,
        recentLogIds: []
      };
      seenTodayLogIds = fallbackStats.seenTodayLogIds || {};
    }
  }

  let todaySpend = Number(clientLedger && clientLedger.todaySpend) || 0;
  let callsToday = Number(clientLedger && clientLedger.callsToday) || 0;

  // Include any un-drained API_LOG_Q_* items for today (deduplicating against ledger LogIDs)
  const pendingItems = loadPendingApiLogQueueItems_(allProps);
  const supersededResIds = {};
  let pendingQueueCount = 0;

  pendingItems.forEach(function(item) {
    pendingQueueCount++;
    if (item.replacesReservationId) {
      supersededResIds[item.replacesReservationId] = true;
    }
    const uId = String(item.usageId || '').trim();
    if (uId && seenTodayLogIds[uId]) return;
    if (String(item.dateIso || '') !== todayIso) return;
    if (String(item.clientKey || '') === targetClientKey) {
      callsToday++;
      todaySpend += Number(item.cost) || 0;
    }
  });

  // Include active non-expired reservations (excluding caller's own reservation if renewing)
  const resState = readClientReservations_(targetClientKey, todayIso, supersededResIds, allProps);
  let reservedSpend = resState.totalReservedUsd;
  const excludeResId = String(opts.excludeReservationId || '').trim();
  if (excludeResId && resState.activeMap[excludeResId]) {
    reservedSpend = Math.max(0, reservedSpend - (Number(resState.activeMap[excludeResId].amountUsd) || 0));
  }

  const effectiveSpend = todaySpend + reservedSpend;
  const remainingUsd = Math.max(0, dailyCap - effectiveSpend);
  const isOverCap = effectiveSpend >= dailyCap;

  return {
    clientName: targetClientName,
    isExternalClient: isExternalClient,
    dailyCap: Number(dailyCap.toFixed(2)),
    todaySpend: Number(todaySpend.toFixed(6)),
    reservedSpend: Number(reservedSpend.toFixed(6)),
    effectiveSpend: Number(effectiveSpend.toFixed(6)),
    remainingUsd: Number(remainingUsd.toFixed(4)),
    callsToday: callsToday,
    pendingQueueCount: pendingQueueCount,
    capSource: capSource,
    isOverCap: isOverCap,
    _targetClientKey: targetClientKey,
    _todayIso: todayIso,
    _resState: resState
  };
}

/**
 * Pre-Flight Guardrail with Strict Atomic Budget Reservation:
 * Atomically checks effective spend (O(1) ledger + queued + active reservations),
 * expires stale reservations, rejects whenever requiredReserve exceeds remaining
 * daily budget (never clamping via Math.min), writes the full in-flight hold under
 * ScriptLock before making the paid request, and returns the reservation ID.
 */
function checkApiBudgetGuardrails_(campaignId, explicitClientName, options) {
  const ss = getTrackerSpreadsheet_();
  const opts = options || {};

  // Verify ownership fail-closed first
  const targetClientName = resolveTrackerClientName_(ss, campaignId, explicitClientName, {
    throwOnUnresolved: true,
    throwOnMismatch: true
  });
  const targetClientKey = normalizeTrackerClientKey_(targetClientName);
  if (!targetClientKey) {
    throw new Error('Cannot enforce budget guardrail: Client / Owner could not be resolved.');
  }

  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  if (!alreadyHeld && !lock.tryLock(10000)) {
    throw new Error('Budget guardrail busy (ScriptLock timeout) for "' + targetClientName + '". Please retry in a moment.');
  }

  try {
    const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
    const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    let allProps = PropertiesService.getScriptProperties().getProperties();

    if (ss) {
      const logSheet = ss.getSheetByName('API_Usage_Log');
      const rebuilt = ensureDailyLedgerUpToDate_(ss, logSheet, allProps, tz, todayIso);
      if (rebuilt) {
        allProps = PropertiesService.getScriptProperties().getProperties();
      }
      if (loadPendingApiLogQueueItems_(allProps).length > 0) {
        const drainInfo = drainPendingApiUsageQueue_(ss, ensureApiUsageLogSheet_(ss), allProps, tz);
        if (drainInfo.drained > 0 || drainInfo.deduped > 0) {
          allProps = PropertiesService.getScriptProperties().getProperties();
        }
      }
    }

    const existingExecResId = ACTIVE_API_EXEC_RESERVATIONS_[targetClientKey] || '';
    const summary = getClientBudgetSummary_(campaignId, targetClientName, ss, {
      _prefetchedProps: allProps,
      excludeReservationId: existingExecResId
    });

    Logger.log(
      '>>> Pre-Flight Budget Check [' + summary.clientName + ']: Logged = $' +
      summary.todaySpend.toFixed(4) + ', In-Flight Reserved = $' +
      summary.reservedSpend.toFixed(4) + ' / Cap = $' + summary.dailyCap.toFixed(2) +
      ' (' + summary.capSource + ')'
    );

    if (summary.isOverCap) {
      if (existingExecResId) {
        delete ACTIVE_API_EXEC_RESERVATIONS_[targetClientKey];
        if (summary._resState && summary._resState.activeMap[existingExecResId]) {
          delete summary._resState.activeMap[existingExecResId];
          writeClientReservations_(targetClientKey, summary._resState.activeMap);
        }
      }
      throw new Error(
        '🛑 RUNAWAY LOOP ABORTED: Daily API Spend Hard Cap ($' + summary.dailyCap.toFixed(2) + ') reached for client "' + summary.clientName + '"! ' +
        'Today\'s effective spend (including in-flight calls) is $' + summary.effectiveSpend.toFixed(4) + '. Adjust cap in Agent Settings or wait until tomorrow.'
      );
    }

    if (opts.reserveBudget === false) {
      if (summary._resState && summary._resState.hadStaleOrSuperseded) {
        writeClientReservations_(targetClientKey, summary._resState.activeMap);
      }
      return '';
    }

    const defaultReserve = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails && Number(APP_CONFIG.guardrails.defaultApiReservationUsd) > 0)
      ? Number(APP_CONFIG.guardrails.defaultApiReservationUsd)
      : API_DEFAULT_RESERVATION_USD_;

    const requiredReserve = estimateApiReserveUsd_(opts, defaultReserve);
    const availableUsd = Math.max(0, Number((summary.dailyCap - summary.effectiveSpend).toFixed(6)));
    const activeMap = (summary._resState && summary._resState.activeMap) ? Object.assign({}, summary._resState.activeMap) : {};

    if (requiredReserve > availableUsd) {
      let shouldWrite = Boolean(summary._resState && summary._resState.hadStaleOrSuperseded);
      if (existingExecResId) {
        delete ACTIVE_API_EXEC_RESERVATIONS_[targetClientKey];
        if (activeMap[existingExecResId]) {
          delete activeMap[existingExecResId];
          shouldWrite = true;
        }
      }
      if (shouldWrite) {
        writeClientReservations_(targetClientKey, activeMap);
      }
      throw new Error(
        '🛑 RUNAWAY LOOP ABORTED: Insufficient remaining daily budget ($' + availableUsd.toFixed(4) +
        ' left) for "' + summary.clientName + '" (requires $' + requiredReserve.toFixed(4) +
        ' reservation against $' + summary.dailyCap.toFixed(2) + ' cap).'
      );
    }

    if (existingExecResId && activeMap[existingExecResId]) {
      delete activeMap[existingExecResId];
    }

    const nowMs = Date.now();
    const resId = 'RES-' + Utilities.getUuid().slice(0, 10).toUpperCase();
    activeMap[resId] = {
      amountUsd: requiredReserve,
      campaignId: String(campaignId || '').trim(),
      createdAt: nowMs,
      expiresAt: nowMs + API_RESERVATION_TTL_MS_,
      dateIso: summary._todayIso
    };
    ACTIVE_API_EXEC_RESERVATIONS_[targetClientKey] = resId;
    writeClientReservations_(targetClientKey, activeMap);

    return resId;
  } finally {
    if (!alreadyHeld) {
      try { lock.releaseLock(); } catch (eUnlock) {}
    }
  }
}

/**
 * Reads a numeric threshold setting (e.g. MIN_VERIFIER_CREDITS, MIN_SEARCH_CREDITS, MIN_B2B_CREDITS)
 * from Agent Settings or Script Properties strictly isolated per client.
 */
function getClientNumericThresholdSetting_(ss, clientName, baseKey, defaultFallback) {
  const targetKey = normalizeTrackerClientKey_(clientName);
  if (!targetKey) return Number(defaultFallback) || 0;
  const isExternalClient = (targetKey !== 'GROWTHTARGET');
  const clientProp = isExternalClient ? (getTrackerClientPrefix_(clientName) + baseKey) : '';
  const normLocalKey = String(baseKey || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const normClientKey = clientProp.toUpperCase().replace(/[^A-Z0-9]/g, '');

  let localVal = Number(defaultFallback) || 0;
  let clientVal = null;

  if (ss) {
    const agentSheet = ss.getSheetByName('Agent Settings');
    if (agentSheet && agentSheet.getLastRow() > 1) {
      const rows = agentSheet.getRange(2, 1, agentSheet.getLastRow() - 1, 4).getValues();
      for (let i = 0; i < rows.length; i++) {
        const cleanK = String(rows[i][1] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        const parsedVal = parseTrackerNumber_(rows[i][2]);
        if (isNaN(parsedVal) || parsedVal < 0) continue;

        if (cleanK === normLocalKey) {
          localVal = Math.round(parsedVal);
        } else if (isExternalClient && cleanK === normClientKey) {
          clientVal = Math.round(parsedVal);
        }
      }
    }
  }

  if (isExternalClient && clientVal === null && clientProp) {
    const propVal = PropertiesService.getScriptProperties().getProperty(clientProp);
    const parsedProp = parseTrackerNumber_(propVal);
    if (!isNaN(parsedProp) && parsedProp >= 0) {
      clientVal = Math.round(parsedProp);
    }
  }

  return (isExternalClient && clientVal !== null) ? clientVal : localVal;
}

/**
 * Reads the configured minimum verifier credits threshold for a client.
 */
function getClientMinVerifierCredits_(ss, clientName, campaignId, options) {
  const opts = options || {};
  const targetClientName = resolveTrackerClientName_(ss, campaignId, clientName, {
    throwOnMismatch: false,
    allowExplicitClientWhenUnregistered: Boolean(opts.allowExplicitClientWhenUnregistered)
  });
  const defaultMinCredits = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails)
    ? APP_CONFIG.guardrails.defaultMinVerifierCredits
    : 500;
  if (!targetClientName) {
    return { minCredits: defaultMinCredits, verifierProviderFromAgent: '' };
  }

  const minCredits = getClientNumericThresholdSetting_(ss, targetClientName, 'MIN_VERIFIER_CREDITS', defaultMinCredits);

  let verifierProviderFromAgent = '';
  if (ss) {
    const agentSheet = ss.getSheetByName('Agent Settings');
    if (agentSheet && agentSheet.getLastRow() > 1) {
      const rows = agentSheet.getRange(2, 1, agentSheet.getLastRow() - 1, 4).getValues();
      for (let i = 0; i < rows.length; i++) {
        const cleanK = String(rows[i][1] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        if (cleanK === 'VERIFIERPROVIDER') {
          const val = String(rows[i][2] || '').trim();
          if (val) verifierProviderFromAgent = val;
        }
      }
    }
  }

  return {
    minCredits: minCredits,
    verifierProviderFromAgent: verifierProviderFromAgent
  };
}

/**
 * Resolves the notification email recipient for a Client (CLIENT_{NAME}_ALERT_EMAIL -> active user).
 */
function getClientAlertEmail_(clientName) {
  const key = normalizeTrackerClientKey_(clientName);
  const isExternalClient = Boolean(key && key !== 'GROWTHTARGET');
  let alertEmail = '';
  if (isExternalClient) {
    const customAlertProp = getTrackerClientPrefix_(clientName) + 'ALERT_EMAIL';
    alertEmail = String(PropertiesService.getScriptProperties().getProperty(customAlertProp) || '').trim();
  }
  if (!alertEmail) {
    try { alertEmail = Session.getActiveUser().getEmail(); } catch (e) {}
  }
  if (!alertEmail) {
    try { alertEmail = Session.getEffectiveUser().getEmail(); } catch (e) {}
  }
  return String(alertEmail || '').trim();
}

/**
 * Dispatches a cooldown-protected (6 hour) email warning when any Search API, B2B DB,
 * or Email Verifier runs out of credits so the pipeline can bypass safely without halting.
 */
function notifyServiceCreditsExhausted_(serviceLabel, clientName, campaignId, reasonDetail, options) {
  const ss = getTrackerSpreadsheet_();
  const isHalted = Boolean(options && options.halted);
  let cleanClient = '';
  try {
    cleanClient = resolveTrackerClientName_(ss, campaignId, clientName, {
      throwOnMismatch: false,
      allowExplicitClientWhenUnregistered: true
    });
  } catch (e) {}
  cleanClient = cleanClient || String(clientName || '').trim() || 'Unresolved Client';

  const cleanService = String(serviceLabel || 'External Service').trim();
  const reason = sanitizeTrackerDetails_(reasonDetail || 'Credits or monthly quota exhausted.').trim();
  const warningText = '⚠️ OUT OF CREDITS [' + cleanClient + ' / ' + cleanService + ']: ' +
    reason + (isHalted ? ' Run halted.' : ' Service bypassed automatically so workflow continued using fallback.');

  try {
    const cooldownKey = 'OUT_OF_CREDITS_' +
      (normalizeTrackerClientKey_(cleanClient) || 'UNRESOLVED') + '_' +
      cleanService.toUpperCase().replace(/[^A-Z0-9]/g, '');
    const cache = CacheService.getScriptCache();
    if (cache && cache.get(cooldownKey)) {
      return { alerted: false, throttled: true, warning: warningText };
    }

    const alertEmail = getClientAlertEmail_(cleanClient);
    if (alertEmail) {
      const subject = isHalted
        ? ('⚠️ Out of Credits / Billing Blocked: ' + cleanService + ' [' + cleanClient + ']')
        : ('⚠️ Out of Credits Warning: ' + cleanService + ' bypassed [' + cleanClient + ']');
      const happenedBlock = isHalted
        ? ('What Happened:\n' +
          '- The workflow halted because "' + cleanService + '" is required as the Primary AI provider.\n\n' +
          'Please fund billing credits or switch to an active unbilled Free Tier project key in Project Settings > Script Properties.\n\n')
        : ('What Happened:\n' +
          '- The workflow did NOT halt. It safely bypassed "' + cleanService + '" for this run and continued using the client\'s next available fallback method.\n' +
          '- Unverified fallback emails (if no Email Verifier or verified B2B match was available) are safely held as "unverified" / "Needs Review" so they will never auto-send.\n\n' +
          'Please top up "' + cleanService + '" for "' + cleanClient + '" when convenient.\n\n');
      const body =
        'Hello,\n\n' +
        'AI Prospecting Studio detected that "' + cleanService + '" for client "' + cleanClient + '" ' +
        '(Campaign: ' + (campaignId || 'Active') + ') has run out of credits or hit its quota/billing limit.\n\n' +
        'Details: ' + reason + '\n\n' +
        happenedBlock +
        '- AI Prospecting Studio System';
      MailApp.sendEmail(alertEmail, subject, body);
      if (cache) cache.put(cooldownKey, '1', 21600);
      Logger.log('>>> Out-of-credits warning email sent to ' + alertEmail + ': ' + warningText);
      return { alerted: true, throttled: false, warning: warningText };
    }
  } catch (err) {
    Logger.log('>>> Warning in notifyServiceCreditsExhausted_: ' + err.toString());
  }
  return { alerted: false, throttled: false, warning: warningText };
}

/**
 * Dispatches a cooldown-protected (6 hour) email warning when any Search API, B2B DB,
 * Email Verifier, or Primary AI fails authentication/permission (HTTP 401/403).
 */
function notifyServiceAuthFailed_(serviceLabel, clientName, campaignId, reasonDetail, options) {
  const ss = getTrackerSpreadsheet_();
  const isHalted = Boolean(options && options.halted);
  let cleanClient = '';
  try {
    cleanClient = resolveTrackerClientName_(ss, campaignId, clientName, {
      throwOnMismatch: false,
      allowExplicitClientWhenUnregistered: true
    });
  } catch (e) {}
  cleanClient = cleanClient || String(clientName || '').trim() || 'Unresolved Client';

  const cleanService = String(serviceLabel || 'External Service').trim();
  const reason = sanitizeTrackerDetails_(reasonDetail || 'Authentication or permission check failed (401/403).').trim();
  const warningText = '⚠️ AUTH FAILED (401/403) [' + cleanClient + ' / ' + cleanService + ']: ' +
    reason + (isHalted ? ' Run halted.' : ' Service bypassed automatically for this run.');

  try {
    const cooldownKey = 'AUTH_FAILED_' +
      (normalizeTrackerClientKey_(cleanClient) || 'UNRESOLVED') + '_' +
      cleanService.toUpperCase().replace(/[^A-Z0-9]/g, '');
    const cache = CacheService.getScriptCache();
    if (cache && cache.get(cooldownKey)) {
      return { alerted: false, throttled: true, warning: warningText };
    }

    const alertEmail = getClientAlertEmail_(cleanClient);
    if (alertEmail) {
      const subject = isHalted
        ? ('⚠️ API Key / Auth Failed (401/403): ' + cleanService + ' [' + cleanClient + ']')
        : ('⚠️ API Key / Auth Failed (401/403): ' + cleanService + ' bypassed [' + cleanClient + ']');
      const happenedBlock = isHalted
        ? ('What Happened:\n' +
          '- The workflow halted because "' + cleanService + '" is required as the Primary AI provider.\n\n')
        : ('What Happened:\n' +
          '- The workflow bypassed "' + cleanService + '" for this run and continued via fallback (which may use higher-cost AI Grounding or hold emails as "unverified").\n\n');
      const body =
        'Hello,\n\n' +
        'AI Prospecting Studio detected an authentication or permission failure (HTTP 401/403) for "' +
        cleanService + '" under client "' + cleanClient + '" (Campaign: ' + (campaignId || 'Active') + ').\n\n' +
        'Details: ' + reason + '\n\n' +
        happenedBlock +
        'Recommended Action:\n' +
        '1. Check the API key for "' + cleanService + '" in Project Settings > Script Properties.\n' +
        '2. Run "🩺 Test Connections & Budget ($0.00 Dry-Run)" in the Control Panel to confirm it passes.\n\n' +
        '- AI Prospecting Studio System';
      MailApp.sendEmail(alertEmail, subject, body);
      if (cache) cache.put(cooldownKey, '1', 21600);
      Logger.log('>>> Auth failure warning email sent to ' + alertEmail + ': ' + warningText);
      return { alerted: true, throttled: false, warning: warningText };
    }
  } catch (err) {
    Logger.log('>>> Warning in notifyServiceAuthFailed_: ' + err.toString());
  }
  return { alerted: false, throttled: false, warning: warningText };
}

/**
 * Performs a $0.00 read-only credit balance check for ZeroBounce, MillionVerifier, or NeverBounce.
 */
function fetchVerifierCreditBalance_(provider, apiKey) {
  const p = String(provider || '').trim().toLowerCase();
  if (!apiKey) {
    return { supported: false, ok: false, credits: null, unlimited: false, error: 'Missing API key.' };
  }

  if (p.indexOf('zerobounce') >= 0) {
    const url = 'https://api.zerobounce.net/v2/getcredits?api_key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    if (json.error) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: String(json.error) };
    }
    const credits = parseInt(json.Credits, 10);
    if (isNaN(credits) || credits < 0) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: 'Invalid ZeroBounce API key (Credits: ' + json.Credits + ').' };
    }
    return { supported: true, ok: true, credits: credits, unlimited: false, error: '' };
  }

  if (p.indexOf('millionverifier') >= 0) {
    const url = 'https://api.millionverifier.com/api/v3/credits?api=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    if (json.error) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: String(json.error) };
    }
    const rawCredits = json.credits !== undefined ? json.credits : json.Credits;
    const credits = parseInt(rawCredits, 10);
    if (isNaN(credits) || credits < 0) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: 'Unexpected MillionVerifier response: ' + text.slice(0, 140) };
    }
    return { supported: true, ok: true, credits: credits, unlimited: false, error: '' };
  }

  if (p.indexOf('neverbounce') >= 0) {
    const url = 'https://api.neverbounce.com/v4/account/info?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, credits: null, unlimited: false, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    if (String(json.status || '').toLowerCase() !== 'success') {
      return { supported: true, ok: false, credits: null, unlimited: false, error: json.message || text.slice(0, 140) };
    }
    const info = json.credits_info || {};
    const billingType = String(json.billing_type || info.billing_type || '').toLowerCase();
    if (billingType === 'unlimited') {
      return { supported: true, ok: true, credits: null, unlimited: true, error: '' };
    }
    const freeCreds = parseInt(info.free_credits_remaining || 0, 10) || 0;
    const paidCreds = parseInt(info.paid_credits_remaining || 0, 10) || 0;
    return { supported: true, ok: true, credits: freeCreds + paidCreds, unlimited: false, error: '' };
  }

  return { supported: false, ok: true, credits: null, unlimited: false, error: '' };
}

/**
 * Performs a $0.00 read-only health & credit balance check for Search API providers
 * (SearchAPI.io /api/v1/me, SerpApi /account.json; property-only for Serper.dev).
 */
function fetchSearchCreditBalance_(provider, apiKey) {
  const p = String(provider || '').trim().toLowerCase();
  if (!apiKey) {
    return { supported: false, ok: false, credits: null, error: 'Missing API key.' };
  }

  if (p.indexOf('searchapi') >= 0) {
    const acctUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.searchApiIoAccountUrl)
      ? APP_CONFIG.searchApiIoAccountUrl
      : 'https://www.searchapi.io/api/v1/me';
    const res = UrlFetchApp.fetch(acctUrl, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    if (json.error) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: String(json.error) };
    }
    const acct = json.account || json;
    let remaining = parseInt(acct.remaining_searches, 10);
    if (isNaN(remaining)) {
      const allowance = parseInt(acct.monthly_allowance || 0, 10) || 0;
      const used = parseInt(acct.current_month_usage || 0, 10) || 0;
      const freeCreds = parseInt(acct.remaining_credits || 0, 10) || 0;
      remaining = Math.max(0, (allowance - used) + freeCreds);
    }
    remaining = Math.max(0, remaining);
    return {
      supported: true,
      ok: true,
      httpStatus: code,
      credits: remaining,
      autoRenew: Boolean(acct.has_automatic_early_renewal_enabled),
      error: ''
    };
  }

  if (p.indexOf('serpapi') >= 0) {
    const baseAcctUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serpApiAccountUrl)
      ? APP_CONFIG.serpApiAccountUrl
      : 'https://serpapi.com/account.json';
    const res = UrlFetchApp.fetch(baseAcctUrl + '?api_key=' + encodeURIComponent(apiKey), {
      method: 'get',
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    if (json.error) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: String(json.error) };
    }
    const rawLeft = json.total_searches_left !== undefined ? json.total_searches_left : json.plan_searches_left;
    const credits = Math.max(0, parseInt(rawLeft, 10) || 0);
    return {
      supported: true,
      ok: true,
      httpStatus: code,
      credits: credits,
      planName: String(json.plan_name || ''),
      error: ''
    };
  }

  return { supported: false, ok: true, httpStatus: 200, credits: null, error: '' };
}

/**
 * Performs a $0.00 read-only health & credit balance check for B2B Database providers
 * (Apollo /auth/health, Hunter /v2/account, PDL /v5/company/clean).
 */
function fetchB2bCreditBalance_(provider, apiKey) {
  const p = String(provider || '').trim().toLowerCase();
  if (!apiKey) {
    return { supported: false, ok: false, credits: null, error: 'Missing API key.' };
  }

  if (p.indexOf('apollo') >= 0) {
    const healthUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloAuthHealthUrl)
      ? APP_CONFIG.apolloAuthHealthUrl
      : 'https://api.apollo.io/api/v1/auth/health';
    const res = UrlFetchApp.fetch(healthUrl, {
      method: 'get',
      headers: { 'x-api-key': apiKey, 'Content-Type': 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    const loggedIn = Boolean(json.is_logged_in || json.healthy);
    if (!loggedIn) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'Apollo API key rejected (is_logged_in=false).' };
    }
    return {
      supported: true,
      ok: true,
      httpStatus: code,
      credits: null,
      note: 'Auth healthy (0 credits spent; Apollo does not expose balance via API).',
      error: ''
    };
  }

  if (p.indexOf('hunter') >= 0) {
    const acctUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterAccountUrl)
      ? APP_CONFIG.hunterAccountUrl
      : 'https://api.hunter.io/v2/account';
    const res = UrlFetchApp.fetch(acctUrl, {
      method: 'get',
      headers: { 'X-API-KEY': apiKey, Accept: 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    const json = JSON.parse(text || '{}');
    const data = json.data || {};
    const reqs = data.requests || {};

    let remaining = null;
    if (reqs.credits && reqs.credits.remaining !== undefined) {
      remaining = Math.floor(Number(reqs.credits.remaining) || 0);
    } else if (reqs.searches) {
      if (reqs.searches.remaining !== undefined) {
        remaining = Math.floor(Number(reqs.searches.remaining) || 0);
      } else {
        remaining = Math.max(0, Math.floor((Number(reqs.searches.available) || 0) - (Number(reqs.searches.used) || 0)));
      }
    }

    let verifRemaining = null;
    if (reqs.verifications && reqs.verifications.remaining !== undefined) {
      verifRemaining = Math.floor(Number(reqs.verifications.remaining) || 0);
    }

    return {
      supported: true,
      ok: true,
      httpStatus: code,
      credits: remaining,
      verificationsRemaining: verifRemaining,
      planName: String(data.plan_name || ''),
      error: ''
    };
  }

  if (p.indexOf('people data labs') >= 0 || p === 'pdl') {
    const cleanUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.pdlCompanyCleanUrl)
      ? APP_CONFIG.pdlCompanyCleanUrl
      : 'https://api.peopledatalabs.com/v5/company/clean';
    const res = UrlFetchApp.fetch(cleanUrl + '?website=peopledatalabs.com', {
      method: 'get',
      headers: { 'X-Api-Key': apiKey, Accept: 'application/json' },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText() || '';
    if (code === 402) {
      return { supported: true, ok: true, httpStatus: 402, credits: 0, error: 'PDL credits/quota exhausted (HTTP 402).' };
    }
    if (code < 200 || code >= 300) {
      return { supported: true, ok: false, httpStatus: code, credits: null, error: 'HTTP ' + code + ': ' + text.slice(0, 140) };
    }
    return {
      supported: true,
      ok: true,
      httpStatus: code,
      credits: null,
      note: 'PDL key verified via free /company/clean (0 enrichment credits spent).',
      error: ''
    };
  }

  return { supported: false, ok: true, httpStatus: 200, credits: null, error: '' };
}

/**
 * Checks verifier balance strictly for the specified verified campaign/client,
 * honoring per-client CLIENT_{NAME}_MIN_VERIFIER_CREDITS from Agent Settings.
 */
function checkVerifierBalanceAndAlert_(campaignId, explicitClientName) {
  try {
    const ss = getTrackerSpreadsheet_();
    if (!ss) return;

    const activeCampId = campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '');
    const clientName = resolveTrackerClientName_(ss, activeCampId, explicitClientName, {
      throwOnUnresolved: false,
      throwOnMismatch: false
    });
    const clientKey = normalizeTrackerClientKey_(clientName);
    if (!clientKey) return;

    const isExternalClient = (clientKey !== 'GROWTHTARGET');
    const minInfo = getClientMinVerifierCredits_(ss, clientName, activeCampId);
    const minCredits = minInfo.minCredits;
    let verifierProvider = minInfo.verifierProviderFromAgent || '';

    if (activeCampId) {
      const campSheet = ss.getSheetByName('Campaigns');
      if (campSheet && campSheet.getLastRow() > 1) {
        const cData = campSheet.getDataRange().getValues();
        const headers = cData[0].map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
        const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
        const verifIdx = headers.indexOf('EMAILVERIFIERPROVIDER');
        for (let r = 1; r < cData.length; r++) {
          if (String(cData[r][idIdx] || '').trim().toLowerCase() === activeCampId.toLowerCase()) {
            if (verifIdx >= 0 && cData[r][verifIdx]) {
              verifierProvider = String(cData[r][verifIdx]).trim();
            }
            break;
          }
        }
      }

      const cfgSheet = ss.getSheetByName('Campaign Configuration');
      if (cfgSheet && cfgSheet.getLastRow() > 1) {
        const cfgData = cfgSheet.getDataRange().getValues();
        let cfgCid = '';
        let cfgVerif = '';
        for (let r = 1; r < cfgData.length; r++) {
          const k = String(cfgData[r][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
          if (k === 'CAMPAIGNID') cfgCid = String(cfgData[r][1] || '').trim();
          if (k === 'EMAILVERIFICATIONPROVIDER') cfgVerif = String(cfgData[r][1] || '').trim();
        }
        if (cfgCid && cfgCid.toLowerCase() === activeCampId.toLowerCase() && cfgVerif) {
          verifierProvider = cfgVerif;
        }
      }
    }

    const providerLabel = verifierProvider || 'ZeroBounce';
    const pLow = providerLabel.toLowerCase();
    if (pLow === 'none' || pLow.indexOf('custom') >= 0) return;

    const candidateKeys = [];
    if (pLow.indexOf('zerobounce') >= 0) candidateKeys.push('ZEROBOUNCE_API_KEY');
    else if (pLow.indexOf('millionverifier') >= 0) candidateKeys.push('MILLIONVERIFIER_API_KEY');
    else if (pLow.indexOf('neverbounce') >= 0) candidateKeys.push('NEVERBOUNCE_API_KEY');
    candidateKeys.push('VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY');

    const resolved = resolveTrackerSecret_(candidateKeys, activeCampId, clientName, !isExternalClient, ss);
    const apiKey = resolved.key || '';
    if (!apiKey) return;

    const bal = fetchVerifierCreditBalance_(providerLabel, apiKey);
    if (!bal.supported || !bal.ok || bal.unlimited || bal.credits === null) return;

    if (bal.credits <= 0) {
      notifyServiceCreditsExhausted_(providerLabel, clientName, activeCampId, '0 credits remaining.');
      return;
    }

    if (bal.credits < minCredits) {
      // Prevent duplicate alert spam within 6 hours for the same client + verifier
      const alertCooldownKey = 'LOW_VERIFIER_ALERT_' + clientKey + '_' + pLow.replace(/[^a-z0-9]/g, '');
      try {
        if (CacheService.getScriptCache().get(alertCooldownKey)) {
          return;
        }
      } catch (e) {}

      const alertEmail = getClientAlertEmail_(clientName);
      if (alertEmail) {
        const subject = '⚠️ Low ' + providerLabel + ' Credits Alert [' + clientName + '] (' + bal.credits + ' remaining)';
        const body = 'Hello,\n\nYour AI Prospecting Studio automated check detected that the ' + providerLabel + ' email verification balance for client "' + clientName + '" (Campaign: ' + (activeCampId || 'Active') + ') has dropped to ' + bal.credits + ' credits (Threshold: ' + minCredits + ').\n\nPlease top up this account to prevent enrichment runs from bypassing verification.\n\n- AI Prospecting Studio System';
        MailApp.sendEmail(alertEmail, subject, body);
        try { CacheService.getScriptCache().put(alertCooldownKey, '1', 21600); } catch (e) {}
        Logger.log('>>> Low balance email alert sent to ' + alertEmail + ' for client ' + clientName + ' (' + providerLabel + ': ' + bal.credits + ' / Min: ' + minCredits + ')');
      }
    }
  } catch (err) {
    Logger.log('>>> Warning in checkVerifierBalanceAndAlert_: ' + err.toString());
  }
}

/**
 * Returns live today spend vs cap for the Control Panel meter (fast O(1) ledger lookup).
 * Fails closed if saved campaign ownership mismatches or lacks Department; allows unsaved
 * campaign ID previews only when clientName is explicitly selected in ControlPanel.
 */
function getClientBudgetSnapshot(clientName, campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const ss = getTrackerSpreadsheet_();
  const cleanCid = (String(campaignId || '').trim() === '__NEW_CAMPAIGN__') ? '' : String(campaignId || '').trim();
  const cleanClient = String(clientName || '').trim();
  const summary = getClientBudgetSummary_(cleanCid, cleanClient, ss, {
    allowExplicitClientWhenUnregistered: Boolean(cleanClient)
  });
  return {
    success: true,
    clientName: summary.clientName,
    isExternalClient: summary.isExternalClient,
    dailyCap: summary.dailyCap,
    todaySpend: summary.todaySpend,
    reservedSpend: summary.reservedSpend,
    effectiveSpend: summary.effectiveSpend,
    remainingUsd: summary.remainingUsd,
    callsToday: summary.callsToday,
    pendingQueueCount: summary.pendingQueueCount,
    capSource: summary.capSource,
    isOverCap: summary.isOverCap
  };
}

/**
 * Performs a $0.00 read-only Connection & Budget Audit for the active Client & Campaign.
 * Never spends AI tokens, search queries, B2B credits, or verification credits,
 * never sends email, and never returns raw secrets.
 * Fails closed on ownership mismatch or missing Department on saved campaigns.
 */
function runClientConnectionAndBudgetAudit(auditInput) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const ss = getTrackerSpreadsheet_();
  if (!ss) {
    return { success: false, overallStatus: 'FAIL', error: 'Spreadsheet not accessible.' };
  }

  const input = (auditInput && typeof auditInput === 'object') ? auditInput : {};
  let campaignId = String(input.campaignId || '').trim();
  const suppliedClient = String(input.clientName || '').trim();

  if (campaignId === '__NEW_CAMPAIGN__') {
    campaignId = '';
  } else if (!campaignId && !suppliedClient) {
    campaignId = (typeof getStudioActiveCampaignId_ === 'function') ? getStudioActiveCampaignId_() : '';
  }

  // Verify whether campaignId is an existing saved campaign or an unsaved preview ID
  let isUnsavedPreview = false;
  if (campaignId && typeof lookupCampaignOwnershipRecord_ === 'function') {
    const rec = lookupCampaignOwnershipRecord_(campaignId, ss);
    if (!rec.foundCampaign && suppliedClient) {
      isUnsavedPreview = true;
    }
  }

  let clientName = '';
  try {
    clientName = resolveTrackerClientName_(ss, campaignId, suppliedClient, {
      throwOnUnresolved: true,
      throwOnMismatch: true,
      allowExplicitClientWhenUnregistered: isUnsavedPreview
    });
  } catch (ownErr) {
    return {
      success: false,
      overallStatus: 'FAIL',
      error: String(ownErr && ownErr.message ? ownErr.message : ownErr)
    };
  }

  const clientKey = normalizeTrackerClientKey_(clientName);
  if (!clientKey) {
    return {
      success: false,
      overallStatus: 'FAIL',
      error: 'Client / Owner could not be resolved.'
    };
  }

  const isLocal = (clientKey === 'GROWTHTARGET');
  const prefix = isLocal ? '' : getTrackerClientPrefix_(clientName);
  const auditScopeOpts = { allowExplicitClientWhenUnregistered: isUnsavedPreview };

  // Fill any omitted config fields from saved campaign settings
  let savedCfg = {};
  if (typeof getSidebarInitialData === 'function' && campaignId && !isUnsavedPreview) {
    try {
      const sData = getSidebarInitialData();
      if (sData && sData.configsMap && sData.configsMap[campaignId]) {
        savedCfg = sData.configsMap[campaignId];
      }
    } catch (e) {}
  }

  const aiProvider = String(input.aiProvider || savedCfg.aiProvider || 'GEMINI').trim().toUpperCase();
  const aiModel = String(input.aiModel || savedCfg.aiModel || (aiProvider.indexOf('OPENAI') >= 0 ? 'gpt-4o' : 'gemini-3.8-flash')).trim();
  const searchProvider = String(input.searchProvider !== undefined ? input.searchProvider : (savedCfg.searchProvider || 'None (AI Grounding Only)')).trim();
  const searchEndpoint = String(input.searchEndpoint !== undefined ? input.searchEndpoint : (savedCfg.searchEndpoint || '')).trim();
  const b2bDbProvider = String(input.b2bDbProvider !== undefined ? input.b2bDbProvider : (savedCfg.b2bDbProvider || 'None')).trim();
  const b2bDbEndpoint = String(input.b2bDbEndpoint !== undefined ? input.b2bDbEndpoint : (savedCfg.b2bDbEndpoint || '')).trim();
  const emailVerifier = String(input.emailVerifier || savedCfg.emailVerifier || 'ZeroBounce').trim();
  const emailEndpoint = String(input.emailEndpoint !== undefined ? input.emailEndpoint : (savedCfg.emailEndpoint || '')).trim();
  const senderProvider = String(input.emailSenderProvider || savedCfg.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
  const senderEndpoint = String(input.emailSenderEndpoint !== undefined ? input.emailSenderEndpoint : (savedCfg.emailSenderEndpoint || '')).trim();
  const senderEmail = String(input.senderEmail !== undefined ? input.senderEmail : (savedCfg.senderEmail || '')).trim();

  // 1. Budget Check
  const budgetSummary = getClientBudgetSummary_(campaignId, clientName, ss, auditScopeOpts);
  const budgetCheck = {
    status: budgetSummary.isOverCap ? 'FAIL' : (budgetSummary.dailyCap > 0 && budgetSummary.effectiveSpend >= budgetSummary.dailyCap * 0.8 ? 'WARN' : 'PASS'),
    dailyCap: budgetSummary.dailyCap,
    todaySpend: budgetSummary.todaySpend,
    reservedSpend: budgetSummary.reservedSpend,
    effectiveSpend: budgetSummary.effectiveSpend,
    remainingUsd: budgetSummary.remainingUsd,
    callsToday: budgetSummary.callsToday,
    capSource: budgetSummary.capSource,
    message: budgetSummary.isOverCap
      ? ('Daily spend cap reached ($' + budgetSummary.effectiveSpend.toFixed(4) + ' / $' + budgetSummary.dailyCap.toFixed(2) + ')')
      : ('$' + budgetSummary.todaySpend.toFixed(4) + ' spent today' +
          (budgetSummary.reservedSpend > 0 ? (' + $' + budgetSummary.reservedSpend.toFixed(4) + ' in-flight') : '') +
          ' / $' + budgetSummary.dailyCap.toFixed(2) + ' cap ($' + budgetSummary.remainingUsd.toFixed(2) + ' left)')
  };

  // 2. AI Provider Check ($0.00 /models GET)
  const aiCheck = auditAiConnection_(ss, clientName, campaignId, isLocal, aiProvider, aiModel, auditScopeOpts);

  // 3. Search API Check ($0.00 account GET or property presence)
  const searchCheck = auditSearchConnection_(ss, clientName, campaignId, isLocal, searchProvider, searchEndpoint, auditScopeOpts);

  // 4. B2B Database Check ($0.00 health / account GET or property presence)
  const b2bCheck = auditB2bDbConnection_(ss, clientName, campaignId, isLocal, b2bDbProvider, b2bDbEndpoint, auditScopeOpts);

  // 5. Email Verifier Check ($0.00 credit GET)
  const verifierCheck = auditVerifierConnection_(ss, clientName, campaignId, isLocal, emailVerifier, emailEndpoint, auditScopeOpts);

  // 6. Email Dispatch Channel Check (Read-only auth/ping)
  const senderCheck = auditSenderConnection_(ss, clientName, campaignId, isLocal, prefix, senderProvider, senderEndpoint, senderEmail, auditScopeOpts);

  const allStatuses = [
    budgetCheck.status,
    aiCheck.status,
    searchCheck.status,
    b2bCheck.status,
    verifierCheck.status,
    senderCheck.status
  ];
  let overallStatus = 'PASS';
  if (allStatuses.indexOf('FAIL') >= 0) overallStatus = 'FAIL';
  else if (allStatuses.indexOf('WARN') >= 0) overallStatus = 'WARN';

  return {
    success: overallStatus !== 'FAIL',
    overallStatus: overallStatus,
    clientName: clientName,
    campaignId: campaignId || '(Unsaved)',
    budget: budgetCheck,
    ai: aiCheck,
    search: searchCheck,
    b2bDb: b2bCheck,
    verifier: verifierCheck,
    sender: senderCheck,
    serper: searchCheck, // Backwards-compatible alias for legacy callers
    checkedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
  };
}

/**
 * $0.00 Search API audit supporting Serper.dev, SearchAPI.io, SerpApi, Custom HTTPS, and None.
 */
function auditSearchConnection_(ss, clientName, campaignId, isLocal, searchProvider, searchEndpoint, auditScopeOpts) {
  const provider = String(searchProvider || 'None (AI Grounding Only)').trim();
  const pLow = provider.toLowerCase();
  const prefix = isLocal ? '' : getTrackerClientPrefix_(clientName);

  if (!provider || pLow === 'none' || pLow.indexOf('ai grounding') >= 0) {
    return {
      status: 'INFO',
      provider: 'None (AI Grounding Only)',
      configured: false,
      credits: null,
      propertyUsed: '',
      expectedProperty: '',
      message: 'None selected — AI Grounding (or Apollo 0-credit Search if configured) will handle persona discovery.'
    };
  }

  let candidateKeys = [];
  if (pLow.indexOf('searchapi') >= 0) {
    candidateKeys = ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY'];
  } else if (pLow.indexOf('serpapi') >= 0) {
    candidateKeys = ['SERPAPI_API_KEY', 'SEARCH_API_KEY'];
  } else if (pLow.indexOf('custom') >= 0) {
    candidateKeys = ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY'];
  } else {
    const serperProp = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperApiKeyProperty)
      ? APP_CONFIG.serperApiKeyProperty
      : 'SERPER_API_KEY';
    candidateKeys = [serperProp];
  }

  const resolved = resolveTrackerSecret_(candidateKeys, campaignId, clientName, isLocal, ss, auditScopeOpts);
  const expectedProp = resolved.expectedProperty || (prefix + candidateKeys[0]);

  if (!resolved.key) {
    return {
      status: 'WARN',
      provider: provider,
      configured: false,
      credits: null,
      propertyUsed: '',
      expectedProperty: expectedProp,
      message: 'Missing ' + expectedProp + ' in Script Properties — pipeline will bypass ' + provider + ' and use fallback discovery.'
    };
  }

  if (pLow.indexOf('custom') >= 0) {
    const validEndpoint = Boolean(searchEndpoint && /^https:\/\//i.test(searchEndpoint));
    return {
      status: validEndpoint ? 'PASS' : 'FAIL',
      provider: provider,
      configured: validEndpoint,
      credits: null,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: validEndpoint
        ? ('Configured (' + resolved.propertyUsed + ') & HTTPS Search endpoint ready.')
        : 'Custom Search HTTPS requires a valid https:// endpoint URL.'
    };
  }

  try {
    const bal = fetchSearchCreditBalance_(provider, resolved.key);
    if (!bal.supported) {
      return {
        status: 'PASS',
        provider: provider,
        configured: true,
        credits: null,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: 'Configured (' + resolved.propertyUsed + ') — Google Search pre-search enabled ($0.00 property check).'
      };
    }

    if (!bal.ok) {
      return {
        status: 'FAIL',
        provider: provider,
        configured: false,
        credits: null,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: provider + ' check failed: ' + bal.error
      };
    }

    const minSearch = getClientNumericThresholdSetting_(
      ss,
      clientName,
      'MIN_SEARCH_CREDITS',
      (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails) ? APP_CONFIG.guardrails.defaultMinSearchCredits : 100
    );

    if (bal.credits !== null && bal.credits <= 0 && !bal.autoRenew) {
      return {
        status: 'WARN',
        provider: provider,
        configured: true,
        credits: 0,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: '0 searches left (' + resolved.propertyUsed + ') — pipeline will bypass ' + provider + ' & warn.'
      };
    }

    const isLow = (bal.credits !== null && bal.credits < minSearch);
    return {
      status: isLow ? 'WARN' : 'PASS',
      provider: provider,
      configured: true,
      credits: bal.credits,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: (isLow ? 'Low searches: ' : 'Connected (' + resolved.propertyUsed + ') — ') +
        bal.credits + ' search(es) left ($0.00 check).'
    };
  } catch (err) {
    return {
      status: 'FAIL',
      provider: provider,
      configured: false,
      credits: null,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: provider + ' error: ' + sanitizeTrackerDetails_(err && err.message ? err.message : err)
    };
  }
}

/**
 * Legacy wrapper retained for backward compatibility with older checks.
 */
function auditSerperConnection_(ss, clientName, campaignId, isLocal) {
  return auditSearchConnection_(ss, clientName, campaignId, isLocal, 'Serper.dev (Google Search)', '', { allowExplicitClientWhenUnregistered: true });
}

/**
 * Audits a single B2B Database provider at $0.00.
 */
function auditSingleB2bProvider_(ss, clientName, campaignId, isLocal, providerName, customEndpoint, auditScopeOpts) {
  const pLow = String(providerName || '').toLowerCase();
  const prefix = isLocal ? '' : getTrackerClientPrefix_(clientName);

  let candidateKeys = [];
  if (pLow.indexOf('apollo') >= 0) candidateKeys = ['APOLLO_API_KEY'];
  else if (pLow.indexOf('hunter') >= 0) candidateKeys = ['HUNTER_API_KEY'];
  else if (pLow.indexOf('people data labs') >= 0 || pLow === 'pdl') candidateKeys = ['PDL_API_KEY'];
  else candidateKeys = ['CUSTOM_B2B_API_KEY', 'B2B_DB_API_KEY'];

  const resolved = resolveTrackerSecret_(candidateKeys, campaignId, clientName, isLocal, ss, auditScopeOpts);
  const expectedProp = resolved.expectedProperty || (prefix + candidateKeys[0]);

  if (!resolved.key) {
    return {
      status: 'WARN',
      provider: providerName,
      configured: false,
      credits: null,
      propertyUsed: '',
      expectedProperty: expectedProp,
      message: 'Missing ' + expectedProp + ' in Script Properties — pipeline will bypass ' + providerName + '.'
    };
  }

  if (pLow.indexOf('custom') >= 0) {
    const validEndpoint = Boolean(customEndpoint && /^https:\/\//i.test(customEndpoint));
    return {
      status: validEndpoint ? 'PASS' : 'FAIL',
      provider: providerName,
      configured: validEndpoint,
      credits: null,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: validEndpoint
        ? ('Configured (' + resolved.propertyUsed + ') & HTTPS B2B endpoint ready.')
        : 'Custom B2B HTTPS requires a valid https:// endpoint URL.'
    };
  }

  try {
    const bal = fetchB2bCreditBalance_(providerName, resolved.key);
    if (!bal.ok) {
      return {
        status: 'FAIL',
        provider: providerName,
        configured: false,
        credits: null,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: providerName + ' auth failed: ' + bal.error
      };
    }

    const minB2b = getClientNumericThresholdSetting_(
      ss,
      clientName,
      'MIN_B2B_CREDITS',
      (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.guardrails) ? APP_CONFIG.guardrails.defaultMinB2bCredits : 50
    );

    if (bal.credits !== null && bal.credits <= 0) {
      return {
        status: 'WARN',
        provider: providerName,
        configured: true,
        credits: 0,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: '0 credits remaining (' + resolved.propertyUsed + ') — pipeline will bypass ' + providerName + ' & warn.'
      };
    }

    if (bal.credits !== null) {
      const isLow = bal.credits < minB2b;
      return {
        status: isLow ? 'WARN' : 'PASS',
        provider: providerName,
        configured: true,
        credits: bal.credits,
        propertyUsed: resolved.propertyUsed,
        expectedProperty: expectedProp,
        message: (isLow ? 'Low credits: ' : 'Connected (' + resolved.propertyUsed + ') — ') +
          bal.credits + ' search credit(s) left' +
          (bal.verificationsRemaining !== null && bal.verificationsRemaining !== undefined
            ? (' (' + bal.verificationsRemaining + ' verif)')
            : '') +
          ' ($0.00 check).'
      };
    }

    return {
      status: 'PASS',
      provider: providerName,
      configured: true,
      credits: null,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: 'Connected (' + resolved.propertyUsed + ') — ' + (bal.note || 'API key verified ($0.00 check).')
    };
  } catch (err) {
    return {
      status: 'FAIL',
      provider: providerName,
      configured: false,
      credits: null,
      propertyUsed: resolved.propertyUsed,
      expectedProperty: expectedProp,
      message: providerName + ' error: ' + err.message
    };
  }
}

/**
 * $0.00 B2B Database audit supporting single providers, Auto Waterfall, Custom HTTPS, and None.
 */
function auditB2bDbConnection_(ss, clientName, campaignId, isLocal, b2bDbProvider, b2bDbEndpoint, auditScopeOpts) {
  const provider = String(b2bDbProvider || 'None').trim();
  const pLow = provider.toLowerCase();

  if (!provider || pLow === 'none') {
    return {
      status: 'INFO',
      provider: 'None',
      configured: false,
      credits: null,
      propertyUsed: '',
      expectedProperty: '',
      message: 'None selected — using Search, Domain-Pattern Memory & Email Verifier workflow.'
    };
  }

  if (pLow.indexOf('waterfall') >= 0) {
    const order = (typeof APP_CONFIG !== 'undefined' && Array.isArray(APP_CONFIG.b2bAutoWaterfallOrder))
      ? APP_CONFIG.b2bAutoWaterfallOrder
      : ['Apollo.io', 'Hunter.io', 'People Data Labs'];
    const checks = order.map(function(name) {
      return auditSingleB2bProvider_(ss, clientName, campaignId, isLocal, name, '', auditScopeOpts);
    });

    const configuredChecks = checks.filter(function(c) { return c.propertyUsed; });
    const passCount = checks.filter(function(c) { return c.status === 'PASS'; }).length;
    const failCount = checks.filter(function(c) { return c.status === 'FAIL'; }).length;
    const warnConfigured = checks.filter(function(c) { return c.propertyUsed && c.status === 'WARN'; }).length;

    const summaryParts = checks.map(function(c) {
      if (!c.propertyUsed) return c.provider + ': Not set';
      if (c.status === 'PASS') return c.provider + (c.credits !== null ? ' (' + c.credits + ' cr)' : ' (OK)');
      if (c.status === 'WARN') return c.provider + ' (WARN: ' + (c.credits === 0 ? '0 cr' : 'low') + ')';
      return c.provider + ' (FAIL)';
    });

    let status = 'PASS';
    if (configuredChecks.length === 0) {
      status = 'WARN';
    } else if (failCount > 0 && passCount === 0) {
      status = 'FAIL';
    } else if (failCount > 0 || warnConfigured > 0) {
      status = 'WARN';
    }

    return {
      status: status,
      provider: provider,
      configured: configuredChecks.length > 0 && passCount > 0,
      credits: null,
      propertyUsed: configuredChecks.map(function(c) { return c.propertyUsed; }).join(', '),
      expectedProperty: checks.map(function(c) { return c.expectedProperty; }).join(' / '),
      message: configuredChecks.length === 0
        ? ('No Apollo, Hunter, or PDL keys set for "' + clientName + '" — pipeline will use Search/Pattern fallback.')
        : ('Waterfall [' + summaryParts.join(' | ') + ']'),
      subChecks: checks
    };
  }

  return auditSingleB2bProvider_(ss, clientName, campaignId, isLocal, provider, b2bDbEndpoint, auditScopeOpts);
}

function auditAiConnection_(ss, clientName, campaignId, isLocal, aiProvider, aiModel, auditScopeOpts) {
  const isOpenAi = aiProvider.indexOf('OPENAI') >= 0;
  const baseKey = isOpenAi ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY';
  const resolved = resolveTrackerSecret_([baseKey], campaignId, clientName, isLocal, ss, auditScopeOpts);

  if (!resolved.key) {
    return {
      status: 'FAIL',
      provider: isOpenAi ? 'OPENAI' : 'GEMINI',
      model: aiModel,
      propertyUsed: '',
      message: 'Missing ' + (resolved.expectedProperty || (isLocal ? baseKey : getTrackerClientPrefix_(clientName) + baseKey)) + ' in Script Properties.'
    };
  }

  try {
    if (isOpenAi) {
      const res = UrlFetchApp.fetch('https://api.openai.com/v1/models', {
        method: 'get',
        headers: { Authorization: 'Bearer ' + resolved.key },
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      if (code < 200 || code >= 300) {
        return {
          status: 'FAIL',
          provider: 'OPENAI',
          model: aiModel,
          propertyUsed: resolved.propertyUsed,
          message: 'OpenAI auth failed (HTTP ' + code + ') via ' + resolved.propertyUsed
        };
      }
      const json = JSON.parse(res.getContentText() || '{}');
      const models = Array.isArray(json.data) ? json.data.map(function(m) { return String(m.id || ''); }) : [];
      const hasModel = !aiModel || models.indexOf(aiModel) >= 0;
      return {
        status: hasModel ? 'PASS' : 'WARN',
        provider: 'OPENAI',
        model: aiModel,
        propertyUsed: resolved.propertyUsed,
        message: hasModel
          ? ('Connected (' + resolved.propertyUsed + ') — model "' + aiModel + '" available ($0.00 check)')
          : ('Key valid (' + resolved.propertyUsed + '), but model "' + aiModel + '" was not listed in /v1/models.')
      };
    }

    const gemUrl = 'https://generativelanguage.googleapis.com/v1beta/models';
    const res = UrlFetchApp.fetch(gemUrl, {
      method: 'get',
      headers: { 'x-goog-api-key': resolved.key },
      timeoutSeconds: 20,
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      let errMsg = 'HTTP ' + code;
      try {
        const errJson = JSON.parse(res.getContentText() || '{}');
        if (errJson.error && errJson.error.message) errMsg += ': ' + sanitizeTrackerDetails_(errJson.error.message);
      } catch (e) {}
      return {
        status: 'FAIL',
        provider: 'GEMINI',
        model: aiModel,
        propertyUsed: resolved.propertyUsed,
        message: 'Gemini auth failed (' + errMsg + ') via ' + resolved.propertyUsed
      };
    }
    let recent402Blocked = false;
    try {
      const billingCacheKey = (typeof buildGeminiBillingBlockCacheKey_ === 'function')
        ? buildGeminiBillingBlockCacheKey_(clientName, resolved.key)
        : ('GEMINI_BILLING_402_' + (normalizeTrackerClientKey_(clientName) || 'UNRESOLVED').slice(0, 60) + '_' + String(resolved.key || '').trim().slice(-6));
      if (billingCacheKey) {
        recent402Blocked = Boolean(CacheService.getScriptCache().get(billingCacheKey));
      }
    } catch (eCache) {}

    if (recent402Blocked) {
      return {
        status: 'FAIL',
        provider: 'GEMINI',
        model: aiModel,
        propertyUsed: resolved.propertyUsed,
        message: 'Key (' + resolved.propertyUsed + ', ...' + String(resolved.key).slice(-4) + ') listed /models (200), but recent generateContent failed with HTTP 402 (Tier 1 / $0 Prepay depleted). Fund Prepay or switch to an unbilled Free Tier project key.'
      };
    }

    const json = JSON.parse(res.getContentText() || '{}');
    const modelNames = Array.isArray(json.models)
      ? json.models.map(function(m) { return String(m.name || '').replace(/^models\//, ''); })
      : [];
    const hasModel = !aiModel || modelNames.indexOf(aiModel) >= 0;
    return {
      status: hasModel ? 'PASS' : 'WARN',
      provider: 'GEMINI',
      model: aiModel,
      propertyUsed: resolved.propertyUsed,
      message: hasModel
        ? ('Connected (' + resolved.propertyUsed + ') — model "' + aiModel + '" available ($0.00 check)')
        : ('Key valid (' + resolved.propertyUsed + '), but "' + aiModel + '" wasn\'t in list (fallback cascade ready).')
    };
  } catch (err) {
    return {
      status: 'FAIL',
      provider: isOpenAi ? 'OPENAI' : 'GEMINI',
      model: aiModel,
      propertyUsed: resolved.propertyUsed,
      message: 'Connection error: ' + sanitizeTrackerDetails_(err && err.message ? err.message : err)
    };
  }
}

function auditVerifierConnection_(ss, clientName, campaignId, isLocal, emailVerifier, emailEndpoint, auditScopeOpts) {
  const provider = String(emailVerifier || 'ZeroBounce').trim();
  const pLow = provider.toLowerCase();

  if (pLow === 'none') {
    return {
      status: 'INFO',
      provider: 'None',
      credits: null,
      minCredits: 0,
      propertyUsed: '',
      message: 'None selected — will use B2B verification if available, or hold inferred emails as unverified / Needs Review.'
    };
  }

  const candidateKeys = [];
  if (pLow.indexOf('zerobounce') >= 0) candidateKeys.push('ZEROBOUNCE_API_KEY');
  else if (pLow.indexOf('millionverifier') >= 0) candidateKeys.push('MILLIONVERIFIER_API_KEY');
  else if (pLow.indexOf('neverbounce') >= 0) candidateKeys.push('NEVERBOUNCE_API_KEY');
  else if (pLow.indexOf('custom') >= 0) candidateKeys.push('CUSTOM_VERIFIER_API_KEY');
  candidateKeys.push('VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY');

  const resolved = resolveTrackerSecret_(candidateKeys, campaignId, clientName, isLocal, ss, auditScopeOpts);
  const expectedProp = resolved.expectedProperty || (isLocal ? candidateKeys[0] : getTrackerClientPrefix_(clientName) + candidateKeys[0]);

  const minInfo = getClientMinVerifierCredits_(ss, clientName, campaignId, auditScopeOpts);
  const minCredits = minInfo.minCredits;

  if (!resolved.key) {
    return {
      status: 'WARN',
      provider: provider,
      credits: null,
      minCredits: minCredits,
      propertyUsed: '',
      message: 'Missing ' + expectedProp + ' (or _VERIFIER_API_KEY) — pipeline will bypass verifier & queue fallback as unverified.'
    };
  }

  if (pLow.indexOf('custom') >= 0) {
    const validEndpoint = Boolean(emailEndpoint && /^https:\/\//i.test(emailEndpoint));
    return {
      status: validEndpoint ? 'PASS' : 'FAIL',
      provider: provider,
      credits: null,
      minCredits: minCredits,
      propertyUsed: resolved.propertyUsed,
      message: validEndpoint
        ? ('Key found (' + resolved.propertyUsed + ') & HTTPS endpoint configured.')
        : 'Custom HTTPS verifier requires a valid https:// endpoint URL.'
    };
  }

  try {
    const bal = fetchVerifierCreditBalance_(provider, resolved.key);
    if (!bal.ok) {
      return {
        status: 'FAIL',
        provider: provider,
        credits: null,
        minCredits: minCredits,
        propertyUsed: resolved.propertyUsed,
        message: provider + ' check failed: ' + bal.error
      };
    }
    if (bal.unlimited) {
      return {
        status: 'PASS',
        provider: provider,
        credits: null,
        minCredits: minCredits,
        propertyUsed: resolved.propertyUsed,
        message: 'Connected (' + resolved.propertyUsed + ') — Unlimited plan'
      };
    }
    if (bal.credits === 0) {
      return {
        status: 'WARN',
        provider: provider,
        credits: 0,
        minCredits: minCredits,
        propertyUsed: resolved.propertyUsed,
        message: '0 credits left (' + resolved.propertyUsed + ') — pipeline will bypass ' + provider + ' & warn.'
      };
    }
    const low = (bal.credits !== null && bal.credits < minCredits);
    return {
      status: low ? 'WARN' : 'PASS',
      provider: provider,
      credits: bal.credits,
      minCredits: minCredits,
      propertyUsed: resolved.propertyUsed,
      message: (low ? 'Low credits: ' : 'Connected (' + resolved.propertyUsed + ') — ') +
        bal.credits + ' credit(s) remaining (Min alert: ' + minCredits + ')'
    };
  } catch (err) {
    return {
      status: 'FAIL',
      provider: provider,
      credits: null,
      minCredits: minCredits,
      propertyUsed: resolved.propertyUsed,
      message: provider + ' error: ' + sanitizeTrackerDetails_(err && err.message ? err.message : err)
    };
  }
}

function auditSenderConnection_(ss, clientName, campaignId, isLocal, prefix, senderProvider, senderEndpoint, senderEmail, auditScopeOpts) {
  const provLow = String(senderProvider || '').toLowerCase();

  // 1. Microsoft 365
  if (provLow.indexOf('microsoft') >= 0 || provLow.indexOf('m365') >= 0 || provLow.indexOf('exchange') >= 0) {
    if (!senderEmail || senderEmail.indexOf('@') < 1) {
      return {
        status: 'FAIL',
        provider: senderProvider,
        mailbox: senderEmail,
        message: 'Missing Sender Email / Mailbox (Exchange UPN) in Section 5.'
      };
    }
    try {
      const tRes = resolveTrackerSecret_(['MS_TENANT_ID'], campaignId, clientName, isLocal, ss, auditScopeOpts);
      const cRes = resolveTrackerSecret_(['MS_CLIENT_ID'], campaignId, clientName, isLocal, ss, auditScopeOpts);
      const sRes = resolveTrackerSecret_(['MS_CLIENT_SECRET'], campaignId, clientName, isLocal, ss, auditScopeOpts);
      const tenantId = tRes.key || '';
      const clientId = cRes.key || '';
      const clientSecret = sRes.key || '';

      if (!tenantId || !clientId || !clientSecret) {
        return {
          status: 'FAIL',
          provider: senderProvider,
          mailbox: senderEmail,
          message: 'Missing ' + prefix + 'MS_TENANT_ID / _MS_CLIENT_ID / _MS_CLIENT_SECRET in Script Properties.'
        };
      }
      if (typeof getMicrosoftGraphAccessToken_ !== 'function') {
        return { status: 'WARN', provider: senderProvider, mailbox: senderEmail, message: 'Credentials found; EmailSender helper not loaded.' };
      }

      const token = getMicrosoftGraphAccessToken_(tenantId, clientId, clientSecret, clientName, {});
      const boxUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(senderEmail) + '/mailFolders/inbox?$select=id,displayName';
      const boxRes = UrlFetchApp.fetch(boxUrl, {
        method: 'get',
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      });
      const boxCode = boxRes.getResponseCode();
      if (boxCode >= 200 && boxCode < 300) {
        return {
          status: 'PASS',
          provider: senderProvider,
          mailbox: senderEmail,
          message: 'OAuth2 token & Exchange mailbox "' + senderEmail + '" verified ($0.00 read check).'
        };
      }
      const errMsg = (typeof parseMicrosoftGraphError_ === 'function')
        ? parseMicrosoftGraphError_(boxCode, boxRes.getContentText(), 'verify mailbox', senderEmail)
        : ('Graph HTTP ' + boxCode);
      return {
        status: (boxCode === 403 && provLow.indexOf('direct') >= 0) ? 'WARN' : 'FAIL',
        provider: senderProvider,
        mailbox: senderEmail,
        message: (boxCode === 403 && provLow.indexOf('direct') >= 0)
          ? ('OAuth2 succeeded, but Mail.ReadWrite is not granted (only /sendMail may work; bounce/reply polling disabled).')
          : errMsg
      };
    } catch (err) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: err.message };
    }
  }

  // 2. Google Workspace Gmail (Local or Client Relay)
  if (provLow.indexOf('gmail') >= 0 || provLow.indexOf('workspace') >= 0 || provLow.indexOf('draft') >= 0 || provLow.indexOf('direct') >= 0) {
    if (isLocal) {
      try {
        if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getAuthorizationInfo === 'function') {
          const authInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, ['https://mail.google.com/']);
          if (authInfo && authInfo.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
            return {
              status: 'FAIL',
              provider: senderProvider,
              mailbox: senderEmail || 'Local Workspace',
              message: 'Missing Gmail permission (https://mail.google.com/) for current Chrome account.'
            };
          }
        }
        let activeEmail = '';
        try { activeEmail = Session.getActiveUser().getEmail() || ''; } catch (e) {}
        return {
          status: 'PASS',
          provider: senderProvider,
          mailbox: senderEmail || activeEmail || 'Local Workspace Gmail',
          message: 'Local Gmail permissions verified' + (activeEmail ? (' (Account: ' + activeEmail + ')') : '.')
        };
      } catch (err) {
        return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: err.message };
      }
    }

    // External Client Workspace Relay
    try {
      const urlRes = resolveTrackerSecret_(['GMAIL_RELAY_URL'], campaignId, clientName, false, ss, auditScopeOpts);
      const secRes = resolveTrackerSecret_(['GMAIL_RELAY_SECRET'], campaignId, clientName, false, ss, auditScopeOpts);

      if (!urlRes.key || !secRes.key) {
        return {
          status: 'FAIL',
          provider: senderProvider,
          mailbox: senderEmail,
          message: 'Missing ' + prefix + 'GMAIL_RELAY_URL or ' + prefix + 'GMAIL_RELAY_SECRET in Script Properties.'
        };
      }
      if (!/^https:\/\//i.test(urlRes.key)) {
        return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: prefix + 'GMAIL_RELAY_URL must start with https://.' };
      }

      const res = UrlFetchApp.fetch(urlRes.key, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
          secret: secRes.key,
          action: 'pollEvents',
          lookbackDays: 1,
          trackedDrafts: [],
          trackedRecipients: [],
          clientName: clientName
        }),
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      const text = res.getContentText() || '';
      if (code >= 300) {
        return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: 'Relay HTTP ' + code + ': ' + text.slice(0, 140) };
      }
      let parsed = {};
      try { parsed = JSON.parse(text); } catch (e) {
        return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: 'Relay returned non-JSON (check Web App "Anyone" access).' };
      }
      if (parsed && parsed.success === true) {
        return {
          status: 'PASS',
          provider: senderProvider,
          mailbox: senderEmail || 'Client Workspace Relay',
          message: 'Client Gmail Relay v2.2+ authenticated cleanly.'
        };
      }
      const errStr = String((parsed && parsed.error) || text).trim();
      if (errStr.toLowerCase().indexOf('unsupported') >= 0 || errStr.toLowerCase().indexOf('unknown action') >= 0) {
        return {
          status: 'WARN',
          provider: senderProvider,
          mailbox: senderEmail,
          message: 'Relay authenticated (v2.1). Upgrade ClientGmailRelay.gs to v2.2 for bounce/reply polling.'
        };
      }
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: 'Relay error: ' + errStr.slice(0, 160) };
    } catch (err) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEmail, message: err.message };
    }
  }

  // 3. Smartlead
  if (provLow.indexOf('smartlead') >= 0) {
    const keyRes = resolveTrackerSecret_(['SMARTLEAD_API_KEY'], campaignId, clientName, isLocal, ss, auditScopeOpts);
    if (!keyRes.key) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEndpoint, message: 'Missing ' + (keyRes.expectedProperty || prefix + 'SMARTLEAD_API_KEY') + ' in Script Properties.' };
    }
    if (!senderEndpoint) {
      return { status: 'FAIL', provider: senderProvider, mailbox: '', message: 'Smartlead Campaign ID is blank in Email Sender Endpoint.' };
    }
    try {
      const url = 'https://server.smartlead.ai/api/v1/campaigns/' + encodeURIComponent(senderEndpoint) + '?api_key=' + encodeURIComponent(keyRes.key);
      const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
      const code = res.getResponseCode();
      return {
        status: (code >= 200 && code < 300) ? 'PASS' : 'FAIL',
        provider: senderProvider,
        mailbox: senderEndpoint,
        message: (code >= 200 && code < 300)
          ? ('Smartlead campaign #' + senderEndpoint + ' verified (' + keyRes.propertyUsed + ').')
          : ('Smartlead HTTP ' + code + ': ' + sanitizeTrackerDetails_(res.getContentText()).slice(0, 140))
      };
    } catch (err) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEndpoint, message: sanitizeTrackerDetails_(err && err.message ? err.message : err) };
    }
  }

  // 4. Instantly
  if (provLow.indexOf('instantly') >= 0) {
    const keyRes = resolveTrackerSecret_(['INSTANTLY_API_KEY'], campaignId, clientName, isLocal, ss, auditScopeOpts);
    if (!keyRes.key) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEndpoint, message: 'Missing ' + (keyRes.expectedProperty || prefix + 'INSTANTLY_API_KEY') + ' in Script Properties.' };
    }
    if (!senderEndpoint) {
      return { status: 'FAIL', provider: senderProvider, mailbox: '', message: 'Instantly Campaign ID is blank in Email Sender Endpoint.' };
    }
    try {
      const url = 'https://api.instantly.ai/api/v1/campaign/get?api_key=' + encodeURIComponent(keyRes.key) + '&campaign_id=' + encodeURIComponent(senderEndpoint);
      const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
      const code = res.getResponseCode();
      return {
        status: (code >= 200 && code < 300) ? 'PASS' : 'FAIL',
        provider: senderProvider,
        mailbox: senderEndpoint,
        message: (code >= 200 && code < 300)
          ? ('Instantly campaign verified (' + keyRes.propertyUsed + ').')
          : ('Instantly HTTP ' + code + ': ' + sanitizeTrackerDetails_(res.getContentText()).slice(0, 140))
      };
    } catch (err) {
      return { status: 'FAIL', provider: senderProvider, mailbox: senderEndpoint, message: sanitizeTrackerDetails_(err && err.message ? err.message : err) };
    }
  }

  // 5. Custom Webhook
  if (provLow.indexOf('webhook') >= 0 || provLow.indexOf('custom') >= 0) {
    let webhookUrl = senderEndpoint;
    let propLabel = 'Campaign Endpoint';
    if (!webhookUrl) {
      const urlRes = resolveTrackerSecret_(['WEBHOOK_URL', 'EMAIL_SENDER_WEBHOOK_URL'], campaignId, clientName, isLocal, ss, auditScopeOpts);
      webhookUrl = urlRes.key || '';
      propLabel = urlRes.propertyUsed || (prefix + 'WEBHOOK_URL');
    }
    if (!webhookUrl || !/^https:\/\//i.test(webhookUrl)) {
      return { status: 'FAIL', provider: senderProvider, mailbox: '', message: 'Valid https:// Webhook URL missing in Section 5 or ' + prefix + 'WEBHOOK_URL.' };
    }
    return {
      status: 'PASS',
      provider: senderProvider,
      mailbox: webhookUrl,
      message: 'HTTPS Webhook URL configured (' + propLabel + '; dry-run skips live POST).'
    };
  }

  return { status: 'WARN', provider: senderProvider, mailbox: senderEmail, message: 'Provider "' + senderProvider + '" has no automatic dry-run test.' };
}

/**
 * Pure-JS UTF-8 byte counter (handles ASCII, accented Latin, BMP symbols & emojis)
 * without allocating temporary Blob objects.
 */
function estimateUtf8ByteLength_(str) {
  const s = String(str || '');
  let bytes = 0;
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code < 0x80) bytes += 1;
    else if (code < 0x800) bytes += 2;
    else if (code >= 0xd800 && code <= 0xdbff && i + 1 < s.length) {
      const next = s.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        bytes += 4;
        i++;
      } else {
        bytes += 3;
      }
    } else {
      bytes += 3;
    }
  }
  return bytes;
}

function classifyTrackerPropertyCategory_(propKey) {
  const k = String(propKey || '').toUpperCase();
  if (k.indexOf(API_LOG_QUEUE_PREFIX_) === 0) return 'queue';
  if (k.indexOf(API_LEDGER_CLIENT_PREFIX_) === 0 || k === API_LEDGER_META_KEY_) return 'ledger';
  if (k.indexOf(API_BUDGET_RES_PREFIX_) === 0) return 'reservations';
  if (k.indexOf('OUTREACH_') === 0) return 'outreachGuards';
  if (k.indexOf('DELIVERABILITY_') === 0) return 'deliverability';
  if (k.indexOf('AUTO_PIPELINE_') === 0 || k.indexOf('PERSONA_MAPPER_CURSOR_') === 0) return 'pipelineState';
  if (/(?:API_KEY|SECRET|RELAY_URL|WEBHOOK_URL|MS_TENANT_ID|MS_CLIENT_ID|MAILING_ADDRESS)/.test(k)) return 'credentials';
  if (k === 'MASTER_SPREADSHEET_ID' || k === 'WEBAPP_ALLOWED_EMAILS' ||
      k.indexOf('DAILY_') >= 0 || k.indexOf('MIN_') >= 0 || k.indexOf('GOOGLE_SEARCH_GROUNDING') >= 0) {
    return 'appConfig';
  }
  return 'other';
}

function summarizePropertiesStoreQuota_(propsMap, storeLabel) {
  const storeLimitBytes = 512000; // 500 KB per PropertiesService store
  const keyLimitBytes = 9216;     // 9 KB per individual property value
  const warnValueBytes = 7500;
  const critValueBytes = 8800;

  const map = (propsMap && typeof propsMap === 'object') ? propsMap : {};
  const keys = Object.keys(map);
  const byCategory = {};
  const entries = [];
  const suspiciousBlobKeys = [];
  let totalBytes = 0;
  let totalKeyBytes = 0;
  let totalValueBytes = 0;
  let queueCount = 0;
  let overWarnCount = 0;
  let overCritCount = 0;

  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    const kBytes = estimateUtf8ByteLength_(key);
    const vBytes = estimateUtf8ByteLength_(map[key]);
    const pairBytes = kBytes + vBytes;
    const cat = classifyTrackerPropertyCategory_(key);

    totalKeyBytes += kBytes;
    totalValueBytes += vBytes;
    totalBytes += pairBytes;
    byCategory[cat] = (byCategory[cat] || 0) + pairBytes;

    if (cat === 'queue') queueCount++;
    if (vBytes >= critValueBytes) overCritCount++;
    else if (vBytes > warnValueBytes) overWarnCount++;

    if (/^(?:REPORT|CHART|HTML|PDF|CSV|BLOB)_/i.test(key) || vBytes > warnValueBytes) {
      suspiciousBlobKeys.push({ key: key, category: cat, valueBytes: vBytes });
    }

    entries.push({
      key: key,
      category: cat,
      valueBytes: vBytes,
      totalBytes: pairBytes
    });
  }

  entries.sort(function(a, b) { return b.valueBytes - a.valueBytes; });
  const usagePct = Number(((totalBytes / storeLimitBytes) * 100).toFixed(1));

  let status = 'OK';
  if (usagePct >= 85 || overCritCount > 0 || queueCount >= 20) {
    status = 'CRITICAL';
  } else if (usagePct >= 65 || overWarnCount > 0 || queueCount > 0 || suspiciousBlobKeys.length > 0) {
    status = 'WARN';
  }

  return {
    store: storeLabel,
    status: status,
    keyCount: keys.length,
    totalBytes: totalBytes,
    totalKeyBytes: totalKeyBytes,
    totalValueBytes: totalValueBytes,
    storeLimitBytes: storeLimitBytes,
    keyLimitBytes: keyLimitBytes,
    remainingBytes: Math.max(0, storeLimitBytes - totalBytes),
    usagePct: usagePct,
    queueCount: queueCount,
    keysOverWarnBytes: overWarnCount,
    keysOverCritBytes: overCritCount,
    suspiciousBlobKeys: suspiciousBlobKeys,
    byCategoryBytes: byCategory,
    largestKeys: entries.slice(0, 8) // Metadata only — NEVER returns property values
  };
}

/**
 * Read-only PropertiesService quota audit for Growth Signal Diagnostics.
 * Monitors ScriptProperties & DocumentProperties against the 500KB store and 9KB key limits.
 * Never returns raw property values or secrets.
 */
function getScriptPropertiesQuotaStats_() {
  let scriptStats = null;
  let docStats = null;
  const warnings = [];

  try {
    scriptStats = summarizePropertiesStoreQuota_(
      PropertiesService.getScriptProperties().getProperties(),
      'ScriptProperties'
    );
    if (scriptStats.queueCount > 0) {
      warnings.push(scriptStats.queueCount + ' un-drained API_LOG_Q_* fallback queue record(s) in ScriptProperties.');
    }
    if (scriptStats.suspiciousBlobKeys.length > 0) {
      warnings.push(
        'ScriptProperties has ' + scriptStats.suspiciousBlobKeys.length +
        ' oversized/blob-like key(s): ' +
        scriptStats.suspiciousBlobKeys.map(function(k) { return k.key + ' (' + k.valueBytes + 'B)'; }).join(', ')
      );
    }
    if (scriptStats.status !== 'OK') {
      warnings.push('ScriptProperties quota status is ' + scriptStats.status + ' (' + scriptStats.usagePct + '% of 500KB).');
    }
  } catch (eScript) {
    scriptStats = { store: 'ScriptProperties', status: 'WARN', error: String(eScript && eScript.message ? eScript.message : eScript) };
    warnings.push('Could not read ScriptProperties quota stats: ' + scriptStats.error);
  }

  try {
    docStats = summarizePropertiesStoreQuota_(
      PropertiesService.getDocumentProperties().getProperties(),
      'DocumentProperties'
    );
    if (docStats.suspiciousBlobKeys.length > 0) {
      warnings.push(
        'DocumentProperties has ' + docStats.suspiciousBlobKeys.length +
        ' oversized/blob-like key(s): ' +
        docStats.suspiciousBlobKeys.map(function(k) { return k.key + ' (' + k.valueBytes + 'B)'; }).join(', ')
      );
    }
    if (docStats.status !== 'OK') {
      warnings.push('DocumentProperties quota status is ' + docStats.status + ' (' + docStats.usagePct + '% of 500KB).');
    }
  } catch (eDoc) {
    docStats = { store: 'DocumentProperties', status: 'WARN', error: String(eDoc && eDoc.message ? eDoc.message : eDoc) };
  }

  const overallStatus = (
    (scriptStats && scriptStats.status === 'CRITICAL') || (docStats && docStats.status === 'CRITICAL')
  ) ? 'CRITICAL' : (
    (scriptStats && scriptStats.status === 'WARN') || (docStats && docStats.status === 'WARN')
  ) ? 'WARN' : 'OK';

  return {
    success: true,
    overallStatus: overallStatus,
    scriptProperties: scriptStats,
    documentProperties: docStats,
    warnings: warnings,
    checkedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
  };
}