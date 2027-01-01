/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * EMAIL PERFORMANCE & DELIVERABILITY MODULE
 * ============================================================================
 * File: EmailEventsDeliverability.gs / EmailEventsDeliverability.js
 *
 * CAPABILITIES:
 * 1. Creates and formats the centralized "EmailEvents" data layer (11 columns)
 *    with unbounded column validations/formats and idempotent deduplication.
 * 2. Creates, upgrades, and formats the "Email Deliverability" dashboard tab
 *    with dynamic unbounded ranges (no 1000-row cap), maintained EmailEvents
 *    last-row reference, Count Reconciliation (EmailEvents vs. Report KPIs &
 *    Campaign Comparison table), Client/Campaign filters, and 3 native charts.
 * 3. Non-contending Sync Lease + Short Sheet-Write Lock + Bounded HTTP Timeouts:
 *    Claims a lightweight sync lease under a sub-second ScriptLock, runs all
 *    paginated Gmail, Client Relay (multi-page nextCursor), and Microsoft 365
 *    Graph polling OUTSIDE ScriptLock within bounded timeoutSeconds and a
 *    250s poll runtime budget (persisting a 2h resume cursor only on partial
 *    runs), and reacquires ScriptLock only for shared sheet writes + flush.
 * 4. Automatically promotes sent Gmail/M365 drafts to "Sent" safely, filters
 *    DSN bounce messages strictly by sender/subject, auto-suppresses Hard
 *    bounces ("Suppression - Email") and Opt-Out / Unsubscribe replies
 *    ("Suppression - Opt-Out Email") into 6-column "Lists & Settings" with
 *    client-scoped deduplication, Reason, and ISO timestamps, and updates
 *    "Prospect Review Queue" strictly within matching Client / Owner scope.
 * 5. Quoted-Thread-Safe Opt-Out Parsing: Strips quoted threads and footers before
 *    evaluating reply text to eliminate false-positive unsubscribe triggers.
 * 6. Exposes queryEmailDeliverabilityMetrics(clientFilter, campaignFilter),
 *    syncEmailDeliverabilityFromSidebar(clientFilter, campaignFilter), and
 *    testDeliverabilityBeyondRow1000() (>1000-row test fixture & assertions).
 * ============================================================================
 */

const EMAIL_EVENTS_SHEET_NAME = 'EmailEvents';
const DELIVERABILITY_DASHBOARD_SHEET_NAME = 'Email Deliverability';
const DELIVERABILITY_DELIVERY_GRACE_HOURS = 4;
const DELIVERABILITY_LOOKBACK_DAYS = 7;
const DELIVERABILITY_SYNC_LEASE_PROP = 'DELIVERABILITY_SYNC_LEASE';
const DELIVERABILITY_SYNC_LEASE_TTL_MS = 6 * 60 * 1000; // 6 minutes (matches Apps Script max execution)
const DELIVERABILITY_MAX_POLL_RUNTIME_MS = 250000; // ~4.1 min poll budget leaving safe time for Phase 3 commit
const DELIVERABILITY_RELAY_TIMEOUT_SECONDS = 30;
const DELIVERABILITY_M365_DRAFT_TIMEOUT_SECONDS = 20;
const DELIVERABILITY_M365_TRACE_TIMEOUT_SECONDS = 25;
const DELIVERABILITY_M365_MSG_TIMEOUT_SECONDS = 30;
const DELIVERABILITY_GMAIL_PAGE_SIZE = 25;
const DELIVERABILITY_RELAY_MAX_PAGES_PER_SYNC = 10;
const DELIVERABILITY_POLL_CURSOR_PREFIX = 'DELIVERABILITY_POLL_CURSOR_';
const DELIVERABILITY_POLL_CURSOR_TTL_MS = 2 * 60 * 60 * 1000; // 2 hours

const DELIVERABILITY_TEST_CLIENT_ = 'Test Beyond 1000 Client';
const DELIVERABILITY_TEST_CAMPAIGN_ = 'TEST-CMP-1000PLUS';
const DELIVERABILITY_TEST_ID_PREFIX_ = 'TEST-1000PLUS-';

const EMAIL_EVENTS_HEADERS = [
  'event_id',
  'client_id',
  'campaign_id',
  'provider',
  'provider_message_id',
  'event_type',
  'event_date',
  'recipient',
  'smtp_code',
  'bounce_type',
  'reason'
];

/**
 * Standardizes a Date instance or date string to ISO format: yyyy-MM-dd HH:mm:ss
 * using the spreadsheet's timezone (falling back to script timezone if unavailable).
 */
function getDeliverabilitySpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

function getStudioDeliverabilityIsoTimestamp_(d, ss) {
  const spreadsheet = ss || (function() {
    try { return getDeliverabilitySpreadsheet_(); } catch (e) { return null; }
  })();
  const tz = (spreadsheet && typeof spreadsheet.getSpreadsheetTimeZone === 'function')
    ? spreadsheet.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
  const dateObj = (d instanceof Date) ? d : (d ? new Date(d) : new Date());
  if (isNaN(dateObj.getTime())) {
    return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  }
  return Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Safely writes an audit row to "Execution Logs" (Tab 14, canonical 6-column A:F schema)
 * with standardized ISO timestamp.
 */
function logDeliverabilityExecutionEvent_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  const isoTimestamp = getStudioDeliverabilityIsoTimestamp_(new Date(), ss);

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
    logSheet.getRange(rowIdx, 1, 1, headers.length).setValues([[
      isoTimestamp,
      activeCamp,
      String(action || 'DELIVERABILITY_SYNC'),
      String(target || ''),
      String(status || 'INFO'),
      String(details || '').slice(0, 500)
    ]]);
  } catch (e) {
    Logger.log('Deliverability Execution Logs notice: ' + e.message);
  }
}

/**
 * Helper: Safely checks whether clientName explicitly identifies the local agency ("Growth Target").
 * Empty/unresolved names always return false (fail-closed).
 */
function isDeliverabilityLocalClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  if (typeof isLocalAgencyClient_ === 'function') {
    return isLocalAgencyClient_(clean);
  }
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT');
}

/**
 * Resolves inactive/archived clients using Config/SheetSetup helper when present,
 * falling back to scanning "Lists & Settings" directly.
 */
function getDeliverabilityInactiveClients_(ss) {
  if (typeof getInactiveClientsList_ === 'function') {
    try {
      return getInactiveClientsList_(ss) || [];
    } catch (e) {}
  }

  const inactive = [];
  const seen = {};
  if (!ss) return inactive;
  const listsSheet = ss.getSheetByName('Lists & Settings');
  if (!listsSheet || listsSheet.getLastRow() < 2) return inactive;

  const colCount = Math.min(3, Math.max(1, listsSheet.getLastColumn()));
  const data = listsSheet.getRange(2, 1, listsSheet.getLastRow() - 1, colCount).getValues();
  for (let i = 0; i < data.length; i++) {
    const listName = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim();
    const status = colCount >= 3 ? String(data[i][2] || '').trim().toLowerCase() : '';
    const isClientList = (listName === 'client / owner' || (listName.indexOf('client') >= 0 && listName.indexOf('suppression') < 0));
    const isInactive = (
      status === 'inactive' ||
      status === 'archived' ||
      status === 'disabled' ||
      status === 'paused' ||
      status === 'false'
    );
    if (isClientList && val && isInactive) {
      const low = val.toLowerCase();
      if (!seen[low]) {
        seen[low] = true;
        inactive.push(val);
      }
    }
  }
  return inactive;
}

/**
 * Resolves active/registered clients using Config/SheetSetup helper when present,
 * falling back to scanning "Lists & Settings" directly.
 */
function getDeliverabilityRegisteredClients_(ss) {
  if (typeof getRegisteredClientsList_ === 'function') {
    try {
      return getRegisteredClientsList_(ss) || [];
    } catch (e) {}
  }
  if (typeof getRegisteredClientsFromSettings_ === 'function') {
    try {
      return getRegisteredClientsFromSettings_(ss) || [];
    } catch (e) {}
  }

  const clients = [];
  const seen = {};
  if (!ss) return clients;
  const listsSheet = ss.getSheetByName('Lists & Settings');
  if (!listsSheet || listsSheet.getLastRow() < 2) return clients;

  const colCount = Math.min(3, Math.max(1, listsSheet.getLastColumn()));
  const data = listsSheet.getRange(2, 1, listsSheet.getLastRow() - 1, colCount).getValues();
  for (let i = 0; i < data.length; i++) {
    const listName = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim();
    const status = colCount >= 3 ? String(data[i][2] || '').trim().toLowerCase() : '';
    const isClientList = (listName === 'client / owner' || (listName.indexOf('client') >= 0 && listName.indexOf('suppression') < 0));
    const isActive = (status === 'active' || status === 'true' || status === '');
    if (isClientList && val && isActive) {
      const low = val.toLowerCase();
      if (!seen[low]) {
        seen[low] = true;
        clients.push(val);
      }
    }
  }
  return clients;
}

/**
 * Normalizes a Message-ID for reliable matching whether wrapped in <...> or not.
 */
function normalizeDeliverabilityMsgIdKey_(rawId) {
  return String(rawId || '').trim().replace(/^<+|>+$/g, '').trim().toLowerCase();
}

/**
 * Stores a value in lookupMap under both exact lowercase and stripped-bracket Message-ID keys.
 */
function indexDeliverabilityMsgId_(lookupMap, rawId, val) {
  if (!lookupMap || !rawId) return;
  const exactLow = String(rawId).trim().toLowerCase();
  const normLow = normalizeDeliverabilityMsgIdKey_(rawId);
  if (exactLow) lookupMap[exactLow] = val;
  if (normLow) lookupMap[normLow] = val;
}

/**
 * Checks whether a Message-ID matches lookupMap (exact or stripped brackets).
 */
function lookupDeliverabilityByMsgId_(lookupMap, rawId) {
  if (!lookupMap || !rawId) return null;
  const exactLow = String(rawId).trim().toLowerCase();
  if (exactLow && lookupMap[exactLow]) return lookupMap[exactLow];
  const normLow = normalizeDeliverabilityMsgIdKey_(rawId);
  if (normLow && lookupMap[normLow]) return lookupMap[normLow];
  return null;
}

/**
 * Computes a bounded UrlFetchApp timeoutSeconds clamped to the remaining poll budget.
 */
function computeDeliverabilityTimeoutSec_(preferredSec, pollDeadlineMs) {
  const pref = Math.max(8, Math.floor(Number(preferredSec) || 25));
  if (!pollDeadlineMs || !isFinite(Number(pollDeadlineMs))) {
    return pref;
  }
  const remainingSec = Math.floor((Number(pollDeadlineMs) - Date.now()) / 1000);
  if (remainingSec < 8) {
    throw new Error('Deliverability sync poll time budget reached; remaining requests deferred.');
  }
  return Math.max(8, Math.min(pref, remainingSec));
}

function buildDeliverabilityPollCursorKey_(clientName, provider) {
  const cleanClient = String(clientName || 'DEFAULT')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '') || 'DEFAULT';
  const provKey = normalizeDeliverabilityProvider_(provider) === 'Microsoft 365' ? 'M365' : 'GMAIL';
  return DELIVERABILITY_POLL_CURSOR_PREFIX + cleanClient + '_' + provKey;
}

function buildDeliverabilityScopeKey_(target, scopeOpts) {
  if (scopeOpts && scopeOpts.filterByCamp) {
    const camps = target && target.campaignIds ? Object.keys(target.campaignIds).sort().join(',') : '';
    return 'CAMP:' + camps.toLowerCase();
  }
  return 'ALL';
}

function normalizeDeliverabilityGmailCursor_(rawCursor) {
  const cur = (rawCursor && typeof rawCursor === 'object') ? rawCursor : {};
  const validStages = { drafts: true, bounces: true, replies: true };
  return {
    stage: validStages[cur.stage] ? cur.stage : 'drafts',
    draftIndex: Math.max(0, parseInt(cur.draftIndex, 10) || 0),
    bounceStart: Math.max(0, parseInt(cur.bounceStart, 10) || 0),
    recipChunkIndex: Math.max(0, parseInt(cur.recipChunkIndex, 10) || 0),
    replyStart: Math.max(0, parseInt(cur.replyStart, 10) || 0)
  };
}

function loadDeliverabilityPollCursor_(cursorKey, scopeKey) {
  if (!cursorKey) return null;
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(cursorKey);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || !parsed.cursor || parsed.scopeKey !== scopeKey) return null;
    const ageMs = Date.now() - (Number(parsed.savedAt) || 0);
    if (ageMs < 0 || ageMs > DELIVERABILITY_POLL_CURSOR_TTL_MS) return null;
    return normalizeDeliverabilityGmailCursor_(parsed.cursor);
  } catch (e) {
    return null;
  }
}

function commitDeliverabilityPollCursorUpdates_(pendingCursorUpdates) {
  if (!pendingCursorUpdates || typeof pendingCursorUpdates !== 'object') return;
  const keys = Object.keys(pendingCursorUpdates);
  if (!keys.length) return;
  try {
    const props = PropertiesService.getScriptProperties();
    keys.forEach(function(k) {
      const val = pendingCursorUpdates[k];
      if (!val) {
        props.deleteProperty(k);
      } else {
        props.setProperty(k, JSON.stringify(val));
      }
    });
  } catch (e) {
    Logger.log('Deliverability cursor save notice: ' + e.message);
  }
}

/**
 * Claims an exclusive deliverability sync lease using a short ScriptLock (~50ms),
 * then releases ScriptLock immediately so network polling never blocks other scripts.
 */
function acquireDeliverabilitySyncLease_() {
  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  if (!alreadyHeld && !lock.tryLock(5000)) {
    return { acquired: false, reason: 'lock_busy', ownerId: '' };
  }

  try {
    const props = PropertiesService.getScriptProperties();
    const now = Date.now();
    const raw = props.getProperty(DELIVERABILITY_SYNC_LEASE_PROP);
    if (raw) {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.ownerId && Number(parsed.expiresAt) > now) {
          return { acquired: false, reason: 'lease_active', ownerId: '' };
        }
      } catch (e) {}
    }

    const ownerId = Utilities.getUuid();
    props.setProperty(DELIVERABILITY_SYNC_LEASE_PROP, JSON.stringify({
      ownerId: ownerId,
      acquiredAt: now,
      expiresAt: now + DELIVERABILITY_SYNC_LEASE_TTL_MS
    }));
    return { acquired: true, reason: '', ownerId: ownerId };
  } finally {
    if (!alreadyHeld) {
      try { lock.releaseLock(); } catch (eUnlock) {}
    }
  }
}

/**
 * Releases the deliverability sync lease under a short ScriptLock only if still owned by ownerId.
 */
function releaseDeliverabilitySyncLease_(ownerId) {
  if (!ownerId) return;
  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  const gotLock = alreadyHeld || lock.tryLock(5000);

  try {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty(DELIVERABILITY_SYNC_LEASE_PROP);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.ownerId === ownerId) {
        props.deleteProperty(DELIVERABILITY_SYNC_LEASE_PROP);
      }
    }
  } catch (e) {
    Logger.log('Deliverability lease release notice: ' + e.message);
  } finally {
    if (gotLock && !alreadyHeld) {
      try { lock.releaseLock(); } catch (eUnlock) {}
    }
  }
}

/**
 * Setup entry point: Creates/refreshes "EmailEvents" and "Email Deliverability"
 * tabs, formulas, dropdown validations, reconciliation panel, and embedded charts.
 */
function setupEmailDeliverabilityModule(ssOverride) {
  const ss = ssOverride || getDeliverabilitySpreadsheet_();
  if (!ss) return;

  setupEmailEventsTab_(ss);
  setupEmailDeliverabilityDashboardTab_(ss);
  SpreadsheetApp.flush();

  try {
    ss.toast(
      'EmailEvents and Email Deliverability dashboard tabs are ready (dynamic ranges + count reconciliation)!',
      '📊 Deliverability Module Ready',
      8
    );
  } catch (e) {}
}

/**
 * Navigates directly to the "Email Deliverability" dashboard tab (creating or
 * auto-upgrading legacy $1000-capped sheets automatically).
 */
function openEmailDeliverabilitySheet() {
  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) return { success: false, message: 'Spreadsheet not accessible.' };

  setupEmailEventsTab_(ss);
  const dash = ensureDeliverabilityDashboardCurrent_(ss);
  if (dash) {
    refreshDeliverabilityFilterDropdowns_(ss, '', '', { skipUpgradeCheck: true });
    ss.setActiveSheet(dash);
    return { success: true, message: 'Switched to Email Deliverability.' };
  }
  return { success: false, message: 'Could not open Email Deliverability tab.' };
}

/**
 * Creates and formats the centralized "EmailEvents" sheet (11 canonical columns).
 * Uses unbounded column ranges (D2:D, F2:F, G2:G, I2:I, J2:J) so rows past 1000
 * and 5000 always retain formatting and validations.
 */
function setupEmailEventsTab_(ss) {
  const spreadsheet = ss || getDeliverabilitySpreadsheet_();
  if (!spreadsheet) return null;

  let sheet = spreadsheet.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(EMAIL_EVENTS_SHEET_NAME);
  }

  sheet.getRange(1, 1, 1, EMAIL_EVENTS_HEADERS.length).setValues([EMAIL_EVENTS_HEADERS]);

  sheet.getRange(1, 1, 1, EMAIL_EVENTS_HEADERS.length)
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);

  applyDeliverabilityDropdown_(sheet.getRange('D2:D'), ['Gmail', 'Microsoft 365'], false);
  applyDeliverabilityDropdown_(sheet.getRange('F2:F'), ['Sent', 'Delivered', 'Bounced', 'Replied'], false);
  applyDeliverabilityDropdown_(sheet.getRange('J2:J'), ['Hard', 'Soft'], false);

  sheet.getRange('G2:G').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('I2:I').setNumberFormat('@');

  sheet.setColumnWidth(1, 210);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 240);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 160);
  sheet.setColumnWidth(8, 220);
  sheet.setColumnWidth(9, 110);
  sheet.setColumnWidth(10, 100);
  sheet.setColumnWidth(11, 340);

  return sheet;
}

/**
 * Checks whether "Email Deliverability" already uses the unbounded dynamic ranges,
 * filtered latest-event timestamp, 3 charts, and Count Reconciliation panel;
 * automatically upgrades legacy $1000-capped sheets while preserving B3/D3 filters.
 */
function ensureDeliverabilityDashboardCurrent_(ss) {
  const spreadsheet = ss || getDeliverabilitySpreadsheet_();
  if (!spreadsheet) return null;

  const dash = spreadsheet.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  if (!dash) {
    return setupEmailDeliverabilityDashboardTab_(spreadsheet);
  }

  let needsUpgrade = false;
  try {
    const reconTitle = String(dash.getRange('A82').getValue() || '').trim().toUpperCase();
    const reconFormula = String(dash.getRange('D89').getFormula() || '').trim();
    const fA7 = String(dash.getRange('A7').getFormula() || '');
    const fI1 = String(dash.getRange('I1').getFormula() || '');
    const fA15 = String(dash.getRange('A15').getFormula() || '');
    const fB15 = String(dash.getRange('B15').getFormula() || '');
    const fA33 = String(dash.getRange('A33').getFormula() || '');
    const fA51 = String(dash.getRange('A51').getFormula() || '');
    const fB51 = String(dash.getRange('B51').getFormula() || '');

    if (reconTitle.indexOf('COUNT RECONCILIATION') < 0 || !reconFormula) {
      needsUpgrade = true;
    } else if (/1000\b/.test(fA7) || /1000\b/.test(fI1) || /1000\b/.test(fA15) ||
        /1000\b/.test(fB15) || /1000\b/.test(fA33) || /1000\b/.test(fA51) || /1000\b/.test(fB51)) {
      needsUpgrade = true;
    } else if (fI1.indexOf('MAXIFS') < 0) {
      needsUpgrade = true;
    } else if (dash.getCharts().length < 3) {
      needsUpgrade = true;
    }
  } catch (e) {
    needsUpgrade = true;
  }

  if (needsUpgrade) {
    return setupEmailDeliverabilityDashboardTab_(spreadsheet);
  }
  return dash;
}

/**
 * Creates/refreshes the "Email Deliverability" Dashboard tab, all dynamic formulas
 * (unbounded EmailEvents!...$2:$... ranges), dynamic Client & Campaign filter dropdowns,
 * Count Reconciliation section (Rows 82-89), and 3 embedded charts.
 */
function setupEmailDeliverabilityDashboardTab_(ss) {
  const spreadsheet = ss || getDeliverabilitySpreadsheet_();
  if (!spreadsheet) return null;

  let sheet = spreadsheet.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  }

  const prevClient = String(sheet.getRange('B3').getValue() || '').trim();
  const prevCampaign = String(sheet.getRange('D3').getValue() || '').trim();

  const existingCharts = sheet.getCharts();
  for (let i = 0; i < existingCharts.length; i++) {
    sheet.removeChart(existingCharts[i]);
  }

  sheet.clearConditionalFormatRules();
  sheet.getRange('A1:J95').breakApart();
  sheet.getRange('A1:J95').clearContent().clearFormat();

  // 1. Title Banner (Row 1) — Filter-aware Latest Event Timestamp across all rows in EmailEvents!G2:G
  sheet.getRange('A1:G1').merge();
  sheet.getRange('A1').setValue('📊 EMAIL PERFORMANCE & DELIVERABILITY DASHBOARD');
  sheet.getRange('H1').setValue('Latest Event:');
  sheet.getRange('I1:J1').merge();
  sheet.getRange('I1').setFormula(
    '=IF(AND($B$3="All Clients",$D$3="All Campaigns"),' +
    'IF(COUNT(EmailEvents!G2:G)=0,"No Events Yet",TEXT(MAX(EmailEvents!G2:G),"yyyy-mm-dd hh:mm")),' +
    'IFERROR(IF(MAXIFS(EmailEvents!G2:G,EmailEvents!B2:B,IF($B$3="All Clients","<>",$B$3),EmailEvents!C2:C,IF($D$3="All Campaigns","<>",$D$3))=0,"No Events Yet",' +
    'TEXT(MAXIFS(EmailEvents!G2:G,EmailEvents!B2:B,IF($B$3="All Clients","<>",$B$3),EmailEvents!C2:C,IF($D$3="All Campaigns","<>",$D$3)),"yyyy-mm-dd hh:mm")),"No Events Yet"))'
  );
  sheet.getRange('A1:J1')
    .setBackground('#174ea6')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.getRange('A1').setFontSize(13);
  sheet.getRange('H1:J1').setHorizontalAlignment('right').setFontSize(10);
  sheet.setRowHeight(1, 34);

  // 2. Interactive Client & Campaign Filter Bar (Row 3)
  sheet.getRange('A3').setValue('Client Filter').setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe');
  sheet.getRange('B3').setValue(prevClient || 'All Clients').setFontWeight('bold').setBackground('#ffffff');
  sheet.getRange('C3').setValue('Campaign Filter').setFontWeight('bold').setFontColor('#174ea6').setBackground('#e8f0fe');
  sheet.getRange('D3').setValue(prevCampaign || 'All Campaigns').setFontWeight('bold').setBackground('#ffffff');
  sheet.getRange('E3').setValue('Active Scope').setFontWeight('bold').setFontColor('#5f6368').setBackground('#f1f3f4');
  sheet.getRange('F3:J3').merge();
  sheet.getRange('F3').setFormula('=$B$3 & "  |  " & $D$3').setFontWeight('bold').setBackground('#f8f9fa');
  sheet.getRange('A3:J3')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(3, 28);

  // 3. Headline Tiles (Rows 5-7)
  sheet.getRange('A5:J5').merge();
  sheet.getRange('A5')
    .setValue('HEADLINE METRICS')
    .setFontWeight('bold')
    .setFontColor('#202124')
    .setBackground('#dadce0');

  const headlineCards = [
    {
      labelRange: 'A6:B6', valRange: 'A7:B7', label: 'SENT', bg: '#e8f0fe', fg: '#174ea6',
      formula: '=COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Sent")'
    },
    {
      labelRange: 'C6:D6', valRange: 'C7:D7', label: 'DELIVERED', bg: '#e6f4ea', fg: '#137333',
      formula: '=COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Delivered")'
    },
    {
      labelRange: 'E6:F6', valRange: 'E7:F7', label: 'HARD BOUNCES', bg: '#fce8e6', fg: '#c5221f',
      formula: '=COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Bounced",EmailEvents!$J$2:$J,"Hard")'
    },
    {
      labelRange: 'G6:H6', valRange: 'G7:H7', label: 'SOFT BOUNCES', bg: '#fef7e0', fg: '#b06000',
      formula: '=COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Bounced",EmailEvents!$J$2:$J,"Soft")'
    },
    {
      labelRange: 'I6:J6', valRange: 'I7:J7', label: 'REPLIES', bg: '#f3e8fd', fg: '#681da8',
      formula: '=COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Replied")'
    }
  ];

  headlineCards.forEach(function(card) {
    sheet.getRange(card.labelRange).merge()
      .setValue(card.label)
      .setFontWeight('bold')
      .setFontSize(10)
      .setBackground(card.bg)
      .setFontColor(card.fg)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    const topLeftVal = card.valRange.split(':')[0];
    sheet.getRange(card.valRange).merge()
      .setBackground('#ffffff')
      .setFontWeight('bold')
      .setFontSize(20)
      .setFontColor(card.fg)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setNumberFormat('0');
    sheet.getRange(topLeftVal).setFormula(card.formula);
  });
  sheet.getRange('A6:J7').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(6, 22);
  sheet.setRowHeight(7, 38);

  // 4. Performance Breakdown Tiles (Rows 9-11)
  sheet.getRange('A9:J9').merge();
  sheet.getRange('A9')
    .setValue('PERFORMANCE BREAKDOWN')
    .setFontWeight('bold')
    .setFontColor('#202124')
    .setBackground('#dadce0');

  const rateCards = [
    {
      labelRange: 'A10:C10', valRange: 'A11:C11', label: 'BOUNCE RATE ((Hard + Soft) / Sent)',
      bg: '#fce8e6', fg: '#c5221f',
      formula: '=IFERROR((E7+G7)/A7,0)'
    },
    {
      labelRange: 'D10:F10', valRange: 'D11:F11', label: 'DELIVERY RATE (Delivered / Sent)',
      bg: '#e6f4ea', fg: '#137333',
      formula: '=IFERROR(C7/A7,0)'
    },
    {
      labelRange: 'G10:J10', valRange: 'G11:J11', label: 'REPLY RATE (Replied / Delivered)',
      bg: '#e8f0fe', fg: '#174ea6',
      formula: '=IF(C7>0,IFERROR(I7/C7,0),IFERROR(I7/A7,0))'
    }
  ];

  rateCards.forEach(function(card) {
    sheet.getRange(card.labelRange).merge()
      .setValue(card.label)
      .setFontWeight('bold')
      .setFontSize(10)
      .setBackground(card.bg)
      .setFontColor(card.fg)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    const topLeftVal = card.valRange.split(':')[0];
    sheet.getRange(card.valRange).merge()
      .setBackground('#ffffff')
      .setFontWeight('bold')
      .setFontSize(18)
      .setFontColor(card.fg)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setNumberFormat('0.0%');
    sheet.getRange(topLeftVal).setFormula(card.formula);
  });
  sheet.getRange('A10:J11').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(10, 22);
  sheet.setRowHeight(11, 34);

  // 5. Section 1: Campaign Comparison (Rows 13-29)
  sheet.getRange('A13:J13').merge();
  sheet.getRange('A13')
    .setValue('CAMPAIGN COMPARISON')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#202124');

  const campHeaders = [
    'Campaign ID', 'Sent', 'Delivered', 'Hard Bounces', 'Soft Bounces',
    'Replied', 'Client', 'Delivery Rate', 'Bounce Rate', 'Reply Rate'
  ];
  sheet.getRange(14, 1, 1, campHeaders.length)
    .setValues([campHeaders])
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange('A15').setFormula(
    '=IFERROR(ARRAY_CONSTRAIN(SORT(UNIQUE(FILTER(EmailEvents!C2:C,ARRAYFORMULA((EmailEvents!C2:C<>"")*(($B$3="All Clients")+(EmailEvents!B2:B=$B$3))*(($D$3="All Campaigns")+(EmailEvents!C2:C=$D$3))))),1,TRUE),15,1),' +
    'IFERROR(ARRAY_CONSTRAIN(SORT(UNIQUE(FILTER(Campaigns!A2:A,ARRAYFORMULA((Campaigns!A2:A<>"")*(($B$3="All Clients")+(Campaigns!C2:C=$B$3))*(($D$3="All Campaigns")+(Campaigns!A2:A=$D$3))))),1,TRUE),15,1),""))'
  );

  const campRowFormulas = [];
  for (let r = 15; r <= 29; r++) {
    campRowFormulas.push([
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,$A' + r + ',EmailEvents!$F$2:$F,"Sent"))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,$A' + r + ',EmailEvents!$F$2:$F,"Delivered"))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,$A' + r + ',EmailEvents!$F$2:$F,"Bounced",EmailEvents!$J$2:$J,"Hard"))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,$A' + r + ',EmailEvents!$F$2:$F,"Bounced",EmailEvents!$J$2:$J,"Soft"))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,$A' + r + ',EmailEvents!$F$2:$F,"Replied"))',
      '=IF($A' + r + '="","",IFERROR(INDEX(FILTER(EmailEvents!$B$2:$B,EmailEvents!$C$2:$C=$A' + r + ',EmailEvents!$B$2:$B<>""),1),IFERROR(INDEX(Campaigns!$C$2:$C,MATCH($A' + r + ',Campaigns!$A$2:$A,0)),"")))',
      '=IF($A' + r + '="","",IFERROR($C' + r + '/$B' + r + ',0))',
      '=IF($A' + r + '="","",IFERROR(($D' + r + '+$E' + r + ')/$B' + r + ',0))',
      '=IF($A' + r + '="","",IF($C' + r + '>0,IFERROR($F' + r + '/$C' + r + ',0),IFERROR($F' + r + '/$B' + r + ',0)))'
    ]);
  }
  sheet.getRange('B15:J29').setFormulas(campRowFormulas);
  sheet.getRange('B15:F29').setNumberFormat('0');
  sheet.getRange('H15:J29').setNumberFormat('0.0%');
  sheet.getRange('A15:J29').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  // 6. Section 2: SMTP Error Distribution (Rows 31-47)
  sheet.getRange('A31:E31').merge();
  sheet.getRange('A31')
    .setValue('SMTP ERROR DISTRIBUTION (BOUNCES)')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#202124');

  const smtpHeaders = ['SMTP Code', 'Occurrences', 'Bounce Type', '% of Bounces', 'Sample Reason'];
  sheet.getRange(32, 1, 1, smtpHeaders.length)
    .setValues([smtpHeaders])
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange('A33').setFormula(
    '=IFERROR(QUERY(FILTER({ARRAYFORMULA(IF(EmailEvents!I2:I="","UNKNOWN",EmailEvents!I2:I)),ARRAYFORMULA(IF(EmailEvents!J2:J="","Soft",EmailEvents!J2:J))},' +
    'ARRAYFORMULA((EmailEvents!F2:F="Bounced")*(($B$3="All Clients")+(EmailEvents!B2:B=$B$3))*(($D$3="All Campaigns")+(EmailEvents!C2:C=$D$3)))),' +
    '"SELECT Col1, COUNT(Col1), MAX(Col2) GROUP BY Col1 ORDER BY COUNT(Col1) DESC LIMIT 15 LABEL Col1 \'\', COUNT(Col1) \'\', MAX(Col2) \'\'",0),"")'
  );

  const smtpRowFormulas = [];
  for (let r = 33; r <= 47; r++) {
    smtpRowFormulas.push([
      '=IF($A' + r + '="","",IFERROR($B' + r + '/SUM($B$33:$B$47),0))',
      '=IF($A' + r + '="","",IFERROR(INDEX(FILTER(EmailEvents!$K$2:$K,ARRAYFORMULA((EmailEvents!$F$2:$F="Bounced")*((EmailEvents!$I$2:$I=$A' + r + ')+(($A' + r + '="UNKNOWN")*(EmailEvents!$I$2:$I="")))*(($B$3="All Clients")+(EmailEvents!$B$2:$B=$B$3))*(($D$3="All Campaigns")+(EmailEvents!$C$2:$C=$D$3)))),1),""))'
    ]);
  }
  sheet.getRange('D33:E47').setFormulas(smtpRowFormulas);
  sheet.getRange('A33:A47').setNumberFormat('@');
  sheet.getRange('B33:B47').setNumberFormat('0');
  sheet.getRange('D33:D47').setNumberFormat('0.0%');
  sheet.getRange('A33:E47').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  // 7. Section 3: Daily Sending Volume (Rows 49-80)
  sheet.getRange('A49:E49').merge();
  sheet.getRange('A49')
    .setValue('DAILY SENDING VOLUME (LAST 30 ACTIVE DAYS)')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#202124');

  const dailyHeaders = ['Date', 'Sent', 'Delivered', 'Bounced', 'Replied'];
  sheet.getRange(50, 1, 1, dailyHeaders.length)
    .setValues([dailyHeaders])
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange('A51').setFormula(
    '=IFERROR(SORT(ARRAY_CONSTRAIN(SORT(UNIQUE(FILTER(ARRAYFORMULA(INT(EmailEvents!G2:G)),' +
    'ARRAYFORMULA(ISNUMBER(EmailEvents!G2:G)*(($B$3="All Clients")+(EmailEvents!B2:B=$B$3))*(($D$3="All Campaigns")+(EmailEvents!C2:C=$D$3))))),1,FALSE),30,1),1,TRUE),"")'
  );

  const dailyRowFormulas = [];
  for (let r = 51; r <= 80; r++) {
    dailyRowFormulas.push([
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Sent",EmailEvents!$G$2:$G,">="&$A' + r + ',EmailEvents!$G$2:$G,"<"&($A' + r + '+1)))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Delivered",EmailEvents!$G$2:$G,">="&$A' + r + ',EmailEvents!$G$2:$G,"<"&($A' + r + '+1)))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Bounced",EmailEvents!$G$2:$G,">="&$A' + r + ',EmailEvents!$G$2:$G,"<"&($A' + r + '+1)))',
      '=IF($A' + r + '="","",COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$F$2:$F,"Replied",EmailEvents!$G$2:$G,">="&$A' + r + ',EmailEvents!$G$2:$G,"<"&($A' + r + '+1)))'
    ]);
  }
  sheet.getRange('B51:E80').setFormulas(dailyRowFormulas);
  sheet.getRange('A51:A80').setNumberFormat('yyyy-mm-dd');
  sheet.getRange('B51:E80').setNumberFormat('0');
  sheet.getRange('A51:E80').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  // 8. Section 4: Count Reconciliation (Rows 82-89 — EmailEvents vs. Report)
  sheet.getRange('A82:J82').merge();
  sheet.getRange('A82')
    .setValue('COUNT RECONCILIATION (EMAILEVENTS VS. REPORT)')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#202124');

  sheet.getRange('A83:C83').merge().setValue('Reconciliation Metric');
  sheet.getRange('D83').setValue('Count / Row');
  sheet.getRange('E83:J83').merge().setValue('Verification Details');
  sheet.getRange('A83:J83')
    .setFontWeight('bold')
    .setFontColor('#174ea6')
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  const reconRows = [
    {
      row: 84,
      label: 'EmailEvents Last Populated Row',
      valFormula: '=IFERROR(MAX(FILTER(ROW(EmailEvents!$A$2:$A),EmailEvents!$A$2:$A<>"")),1)',
      noteFormula: '="Dynamic formulas scan EmailEvents row 2 through " & D84 & " (unbounded)"'
    },
    {
      row: 85,
      label: 'Total Events in EmailEvents (All Scopes)',
      valFormula: '=COUNTIF(EmailEvents!$A$2:$A,"<>")',
      noteFormula: '="All non-empty event rows across all clients & campaigns"'
    },
    {
      row: 86,
      label: 'Scoped Events in EmailEvents (Matching Filters)',
      valFormula: '=IF(AND($B$3="All Clients",$D$3="All Campaigns"),COUNTIF(EmailEvents!$A$2:$A,"<>"),COUNTIFS(EmailEvents!$B$2:$B,IF($B$3="All Clients","<>",$B$3),EmailEvents!$C$2:$C,IF($D$3="All Campaigns","<>",$D$3),EmailEvents!$A$2:$A,"<>"))',
      noteFormula: '="EmailEvents rows matching Client (" & $B$3 & ") & Campaign (" & $D$3 & ")"'
    },
    {
      row: 87,
      label: 'Report KPI Total (Sent + Delivered + Hard + Soft + Replied)',
      valFormula: '=A7+C7+E7+G7+I7',
      noteFormula: '="Delta vs Scoped EmailEvents: " & (D86-D87)'
    },
    {
      row: 88,
      label: 'Campaign Comparison Table Total (B15:F29)',
      valFormula: '=SUM(B15:F29)',
      noteFormula: '="Delta vs Report KPI Total: " & (D87-D88)'
    },
    {
      row: 89,
      label: 'Reconciliation Status',
      valFormula: '=IF(AND(D86=D87,D87=D88),"RECONCILED","MISMATCH")',
      noteFormula: '=IF(D89="RECONCILED","OK — All " & D86 & " scoped EmailEvents row(s) reflected in report (last row " & D84 & ").","WARNING — Scoped delta: " & (D86-D87) & " | Campaign table delta: " & (D87-D88) & " (check blank client/campaign/bounce_type or >15 campaigns).")'
    }
  ];

  reconRows.forEach(function(item) {
    sheet.getRange(item.row, 1, 1, 3).merge().setValue(item.label).setFontWeight('bold');
    const valCell = sheet.getRange(item.row, 4);
    valCell.setFormula(item.valFormula).setFontWeight('bold').setHorizontalAlignment('center');
    if (item.row < 89) {
      valCell.setNumberFormat('0');
    }
    sheet.getRange(item.row, 5, 1, 6).merge().setFormula(item.noteFormula);
  });

  sheet.getRange('A84:J89').setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);

  const reconPassRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('RECONCILED')
    .setBackground('#e6f4ea')
    .setFontColor('#137333')
    .setBold(true)
    .setRanges([sheet.getRange('D89')])
    .build();
  const reconFailRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('MISMATCH')
    .setBackground('#fce8e6')
    .setFontColor('#c5221f')
    .setBold(true)
    .setRanges([sheet.getRange('D89')])
    .build();
  sheet.setConditionalFormatRules([reconPassRule, reconFailRule]);

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 145);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 155);
  sheet.setColumnWidth(5, 220);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 130);
  sheet.setColumnWidth(8, 110);
  sheet.setColumnWidth(9, 110);
  sheet.setColumnWidth(10, 110);
  sheet.setColumnWidth(11, 24);
  sheet.setFrozenRows(3);

  refreshDeliverabilityFilterDropdowns_(spreadsheet, '', '', { skipUpgradeCheck: true });

  const campChart = sheet.newChart()
    .asColumnChart()
    .addRange(sheet.getRange('A14:F29'))
    .setNumHeaders(1)
    .setOption('title', 'Campaign Comparison (Sent, Delivered, Bounces & Replies)')
    .setOption('legend', { position: 'top' })
    .setOption('colors', ['#1a73e8', '#1e8e3e', '#d93025', '#f9ab00', '#9334e6'])
    .setOption('width', 560)
    .setOption('height', 310)
    .setPosition(13, 12, 0, 0)
    .build();
  sheet.insertChart(campChart);

  const smtpChart = sheet.newChart()
    .asPieChart()
    .addRange(sheet.getRange('A32:B47'))
    .setNumHeaders(1)
    .setOption('title', 'SMTP Bounce Error Distribution')
    .setOption('pieHole', 0.4)
    .setOption('legend', { position: 'right' })
    .setOption('width', 560)
    .setOption('height', 310)
    .setPosition(31, 12, 0, 0)
    .build();
  sheet.insertChart(smtpChart);

  const dailyChart = sheet.newChart()
    .asColumnChart()
    .addRange(sheet.getRange('A50:E80'))
    .setNumHeaders(1)
    .setOption('title', 'Daily Sending Volume (Last 30 Active Days)')
    .setOption('legend', { position: 'top' })
    .setOption('colors', ['#1a73e8', '#1e8e3e', '#d93025', '#9334e6'])
    .setOption('width', 560)
    .setOption('height', 330)
    .setPosition(49, 12, 0, 0)
    .build();
  sheet.insertChart(dailyChart);

  return sheet;
}

/**
 * Refreshes the Client Filter (B3) and Campaign Filter (D3) dropdowns on
 * "Email Deliverability" from existing Lists & Settings, Campaigns, and EmailEvents.
 * Auto-upgrades legacy $1000-capped sheets unless options.skipUpgradeCheck is true.
 */
function refreshDeliverabilityFilterDropdowns_(ss, extraClient, extraCampaign, options) {
  const spreadsheet = ss || getDeliverabilitySpreadsheet_();
  if (!spreadsheet) return;

  const opts = options || {};
  let dash = spreadsheet.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  if (!dash) return;

  if (!opts.skipUpgradeCheck) {
    dash = ensureDeliverabilityDashboardCurrent_(spreadsheet);
    if (!dash) return;
  }

  const clientSet = {};
  const clients = ['All Clients'];
  function addClient(c) {
    const clean = String(c || '').trim();
    if (!clean || clean === 'All Clients') return;
    const low = clean.toLowerCase();
    if (!clientSet[low]) {
      clientSet[low] = true;
      clients.push(clean);
    }
  }

  getDeliverabilityRegisteredClients_(spreadsheet).forEach(addClient);

  const campaignSet = {};
  const campaigns = ['All Campaigns'];
  function addCampaign(cid) {
    const clean = String(cid || '').trim();
    if (!clean || clean === 'All Campaigns') return;
    const low = clean.toLowerCase();
    if (!campaignSet[low]) {
      campaignSet[low] = true;
      campaigns.push(clean);
    }
  }

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getRange(2, 1, campSheet.getLastRow() - 1, 3).getValues();
    cData.forEach(function(row) {
      addCampaign(row[0]);
      addClient(row[2]);
    });
  }

  const eventsSheet = spreadsheet.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
  if (eventsSheet && eventsSheet.getLastRow() > 1) {
    const eData = eventsSheet.getRange(2, 2, eventsSheet.getLastRow() - 1, 2).getValues();
    eData.forEach(function(row) {
      addClient(row[0]);
      addCampaign(row[1]);
    });
  }

  if (extraClient) addClient(extraClient);
  if (extraCampaign) addCampaign(extraCampaign);

  const currentClient = String(dash.getRange('B3').getValue() || '').trim();
  if (currentClient && currentClient !== 'All Clients') addClient(currentClient);

  const currentCamp = String(dash.getRange('D3').getValue() || '').trim();
  if (currentCamp && currentCamp !== 'All Campaigns') addCampaign(currentCamp);

  applyDeliverabilityDropdown_(dash.getRange('B3'), clients, false);
  applyDeliverabilityDropdown_(dash.getRange('D3'), campaigns, false);

  if (!currentClient) dash.getRange('B3').setValue('All Clients');
  if (!currentCamp) dash.getRange('D3').setValue('All Campaigns');
}

/**
 * Syncs "Email Deliverability" tab filter cells (B3 / D3) to a Client & Campaign
 * while guaranteeing values exist in the dropdown validation list.
 */
function syncDeliverabilityTabFilters_(ss, clientFilter, campaignFilter) {
  const spreadsheet = ss || getDeliverabilitySpreadsheet_();
  if (!spreadsheet) return;
  const dash = spreadsheet.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  if (!dash) return;

  const cleanClient = String(clientFilter || '').trim();
  const cleanCamp = String(campaignFilter || '').trim();

  refreshDeliverabilityFilterDropdowns_(spreadsheet, cleanClient, cleanCamp);

  if (cleanClient) {
    dash.getRange('B3').setValue(cleanClient);
  }
  if (cleanCamp) {
    dash.getRange('D3').setValue(cleanCamp);
  }
}

/**
 * Server-side query API used by ControlPanel.html (and internal callers) to query
 * EmailEvents directly using the existing Client / Owner and Campaign filters.
 */
function queryEmailDeliverabilityMetrics(clientFilter, campaignFilter) {
  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) {
    return { success: false, error: 'Spreadsheet not accessible.' };
  }

  const cleanClient = String(clientFilter || '').trim();
  const cleanCamp = String(campaignFilter || '').trim();
  const matchAllClients = (!cleanClient || cleanClient === 'All Clients' || cleanClient === '__ALL__');
  const matchAllCampaigns = (!cleanCamp || cleanCamp === 'All Campaigns' || cleanCamp === '__NEW_CAMPAIGN__' || cleanCamp === '__ALL__');

  const result = {
    success: true,
    clientFilter: matchAllClients ? 'All Clients' : cleanClient,
    campaignFilter: matchAllCampaigns ? 'All Campaigns' : cleanCamp,
    sent: 0,
    delivered: 0,
    hardBounces: 0,
    softBounces: 0,
    replied: 0,
    bounceRate: 0,
    deliveryRate: 0,
    replyRate: 0,
    lastEventAt: '',
    topSmtpError: ''
  };

  const sheet = ss.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) {
    return result;
  }

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, EMAIL_EVENTS_HEADERS.length).getValues();
  const smtpCounts = {};
  let maxDateMs = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rClient = String(row[1] || '').trim();
    const rCamp = String(row[2] || '').trim();
    const rType = String(row[5] || '').trim();
    const rDate = row[6];
    const rSmtp = String(row[8] || '').trim();
    const rBounce = String(row[9] || '').trim();

    if (!rType) continue;
    if (!matchAllClients && rClient.toLowerCase() !== cleanClient.toLowerCase()) continue;
    if (!matchAllCampaigns && rCamp.toLowerCase() !== cleanCamp.toLowerCase()) continue;

    if (rDate instanceof Date && !isNaN(rDate.getTime())) {
      if (rDate.getTime() > maxDateMs) maxDateMs = rDate.getTime();
    }

    if (rType === 'Sent') result.sent++;
    else if (rType === 'Delivered') result.delivered++;
    else if (rType === 'Replied') result.replied++;
    else if (rType === 'Bounced') {
      if (rBounce.toLowerCase() === 'hard') result.hardBounces++;
      else result.softBounces++;
      const codeKey = rSmtp || 'UNKNOWN';
      smtpCounts[codeKey] = (smtpCounts[codeKey] || 0) + 1;
    }
  }

  const totalBounces = result.hardBounces + result.softBounces;
  if (result.sent > 0) {
    result.bounceRate = totalBounces / result.sent;
    result.deliveryRate = result.delivered / result.sent;
  }
  if (result.delivered > 0) {
    result.replyRate = result.replied / result.delivered;
  } else if (result.sent > 0) {
    result.replyRate = result.replied / result.sent;
  }

  if (maxDateMs > 0) {
    const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
      ? ss.getSpreadsheetTimeZone()
      : Session.getScriptTimeZone();
    result.lastEventAt = Utilities.formatDate(new Date(maxDateMs), tz, 'yyyy-MM-dd HH:mm');
  }

  let bestCode = '';
  let bestCount = 0;
  Object.keys(smtpCounts).forEach(function(code) {
    if (smtpCounts[code] > bestCount) {
      bestCount = smtpCounts[code];
      bestCode = code;
    }
  });
  if (bestCode) {
    result.topSmtpError = bestCode + ' (' + bestCount + ')';
  }

  return result;
}

/**
 * Comprehensive read-only Deliverability & Reconciliation payload for Growth Signal.
 * Computes non-mutating JS reconciliation for the requested (clientFilter, campaignFilter)
 * AND reads live Master Sheet Email Deliverability reconciliation (B3/D3/D84:D89/E89)
 * without mutating sheet filters or storing blobs in PropertiesService.
 */
function getDeliverabilityOverviewAndEvents_(ssOverride, clientFilter, campaignFilter, options) {
  const ss = ssOverride || getDeliverabilitySpreadsheet_();
  if (!ss) {
    return { success: false, error: 'Master spreadsheet not accessible.' };
  }

  const opts = options || {};
  const cleanClient = String(clientFilter || '').trim();
  const cleanCamp = String(campaignFilter || '').trim();
  const matchAllClients = (!cleanClient || cleanClient === 'All Clients' || cleanClient === '__ALL__');
  const matchAllCampaigns = (!cleanCamp || cleanCamp === 'All Campaigns' || cleanCamp === '__NEW_CAMPAIGN__' || cleanCamp === '__ALL__');
  const eventTypeFilter = String(opts.eventType || '').trim().toLowerCase();
  const searchFilter = String(opts.search || '').trim().toLowerCase();
  const page = Math.max(1, parseInt(opts.page, 10) || 1);
  const pageSize = Math.max(10, Math.min(200, parseInt(opts.pageSize, 10) || 25));
  const tz = (typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();

  const metrics = queryEmailDeliverabilityMetrics(
    matchAllClients ? 'All Clients' : cleanClient,
    matchAllCampaigns ? 'All Campaigns' : cleanCamp
  );

  // 1. Read live Master Sheet Email Deliverability reconciliation snapshot (read-only)
  const delivDash = ss.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  let sheetRecon = {
    initialized: false,
    clientFilter: 'All Clients',
    campaignFilter: 'All Campaigns',
    latestEvent: '',
    lastPopulatedRow: 1,
    totalEventsAllScopes: 0,
    scopedEvents: 0,
    reportKpiTotal: 0,
    campaignTableTotal: 0,
    status: 'NOT_INITIALIZED',
    note: 'Email Deliverability tab not initialized yet.'
  };
  if (delivDash) {
    const d89Raw = String(delivDash.getRange('D89').getDisplayValue() || '').trim();
    sheetRecon = {
      initialized: true,
      clientFilter: String(delivDash.getRange('B3').getDisplayValue() || 'All Clients').trim(),
      campaignFilter: String(delivDash.getRange('D3').getDisplayValue() || 'All Campaigns').trim(),
      latestEvent: String(delivDash.getRange('I1').getDisplayValue() || '').trim(),
      lastPopulatedRow: Number(delivDash.getRange('D84').getValue()) || 1,
      totalEventsAllScopes: Number(delivDash.getRange('D85').getValue()) || 0,
      scopedEvents: Number(delivDash.getRange('D86').getValue()) || 0,
      reportKpiTotal: Number(delivDash.getRange('D87').getValue()) || 0,
      campaignTableTotal: Number(delivDash.getRange('D88').getValue()) || 0,
      status: d89Raw || 'UNKNOWN',
      note: String(delivDash.getRange('E89').getDisplayValue() || '').trim()
    };
  }

  const eventsSheet = ss.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
  if (!eventsSheet || eventsSheet.getLastRow() <= 1) {
    return {
      success: true,
      metrics: metrics,
      sheetReconciliation: sheetRecon,
      scopedReconciliation: {
        status: 'RECONCILED',
        scopedEventsTotal: 0,
        reportKpiTotal: 0,
        campaignComparisonTotal: 0,
        campaignComparisonTop15Total: 0,
        campaignsOverflowed15: false,
        diagnostics: []
      },
      campaignComparison: [],
      smtpDistribution: [],
      dailyVolume: [],
      replyBreakdown: { ooo: 0, actionNeeded: 0, deferred: 0, referral: 0, notInterested: 0, optOut: 0, other: 0 },
      eventsPage: { totalRows: 0, page: 1, pageSize: pageSize, totalPages: 1, rows: [] }
    };
  }

  // Fallback client lookup from Campaigns if any EmailEvents row lacks client_id
  const campClientFallback = {};
  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cRows = campSheet.getRange(2, 1, campSheet.getLastRow() - 1, 3).getValues();
    cRows.forEach(function(cr) {
      const cid = String(cr[0] || '').trim();
      const dept = String(cr[2] || '').trim();
      if (cid && dept) campClientFallback[cid] = dept;
    });
  }

  const rawRows = eventsSheet.getRange(2, 1, eventsSheet.getLastRow() - 1, EMAIL_EVENTS_HEADERS.length).getValues();
  const byCampaign = {};
  const smtpMap = {};
  const dailyMap = {};
  const replyBreakdown = { ooo: 0, actionNeeded: 0, deferred: 0, referral: 0, notInterested: 0, optOut: 0, other: 0 };
  const filteredEventRows = [];

  let scopedEventsTotal = 0;
  let blankClientCount = 0;
  let blankCampaignCount = 0;
  let missingBounceTypeCount = 0;
  let unknownEventTypeCount = 0;

  for (let i = 0; i < rawRows.length; i++) {
    const r = rawRows[i];
    const eId = String(r[0] || '').trim();
    const rClient = String(r[1] || '').trim();
    const rCamp = String(r[2] || '').trim();
    const rProv = String(r[3] || '').trim();
    const rMsgId = String(r[4] || '').trim();
    const rType = String(r[5] || '').trim();
    const rDate = r[6];
    const rRecip = String(r[7] || '').trim();
    const rSmtp = String(r[8] || '').trim();
    const rBounce = String(r[9] || '').trim();
    const rReason = String(r[10] || '').trim();

    if (!eId && !rType && !rRecip) continue;
    if (!matchAllClients && rClient.toLowerCase() !== cleanClient.toLowerCase()) continue;
    if (!matchAllCampaigns && rCamp.toLowerCase() !== cleanCamp.toLowerCase()) continue;

    if (eId) scopedEventsTotal++;
    if (!rClient) blankClientCount++;
    if (!rCamp) blankCampaignCount++;

    const dateObj = (rDate instanceof Date) ? rDate : (rDate ? new Date(rDate) : null);
    const hasValidDate = Boolean(dateObj && !isNaN(dateObj.getTime()));
    const dateTimeIso = hasValidDate ? Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd HH:mm:ss') : String(rDate || '');
    const dateOnlyIso = hasValidDate ? Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd') : '';

    if (rCamp) {
      if (!byCampaign[rCamp]) {
        byCampaign[rCamp] = {
          campaignId: rCamp,
          client: rClient || campClientFallback[rCamp] || '',
          sent: 0,
          delivered: 0,
          hardBounces: 0,
          softBounces: 0,
          replied: 0
        };
      }
      if (rType === 'Sent') byCampaign[rCamp].sent++;
      else if (rType === 'Delivered') byCampaign[rCamp].delivered++;
      else if (rType === 'Replied') byCampaign[rCamp].replied++;
      else if (rType === 'Bounced') {
        if (rBounce.toLowerCase() === 'hard') byCampaign[rCamp].hardBounces++;
        else if (rBounce.toLowerCase() === 'soft') byCampaign[rCamp].softBounces++;
        else missingBounceTypeCount++;
      } else {
        unknownEventTypeCount++;
      }
    } else if (rType === 'Bounced' && rBounce.toLowerCase() !== 'hard' && rBounce.toLowerCase() !== 'soft') {
      missingBounceTypeCount++;
    }

    if (rType === 'Bounced') {
      const codeKey = rSmtp || 'UNKNOWN';
      if (!smtpMap[codeKey]) {
        smtpMap[codeKey] = {
          smtpCode: codeKey,
          count: 0,
          bounceType: rBounce || 'Soft',
          sampleReason: rReason
        };
      }
      smtpMap[codeKey].count++;
      if (!smtpMap[codeKey].sampleReason && rReason) smtpMap[codeKey].sampleReason = rReason;
    }

    if (rType === 'Replied') {
      const rLow = rReason.toLowerCase();
      if (rLow.indexOf('opt-out/unsubscribe') >= 0 || rLow.indexOf('opt-out reply') >= 0) replyBreakdown.optOut++;
      else if (rLow.indexOf('[auto-reply / ooo]') >= 0 || rLow.indexOf('out of office') >= 0) replyBreakdown.ooo++;
      else if (rLow.indexOf('[not interested]') >= 0) replyBreakdown.notInterested++;
      else if (rLow.indexOf('[referral]') >= 0) replyBreakdown.referral++;
      else if (rLow.indexOf('[deferred]') >= 0) replyBreakdown.deferred++;
      else if (rLow.indexOf('[action needed]') >= 0) replyBreakdown.actionNeeded++;
      else replyBreakdown.other++;
    }

    if (dateOnlyIso) {
      if (!dailyMap[dateOnlyIso]) {
        dailyMap[dateOnlyIso] = { date: dateOnlyIso, sent: 0, delivered: 0, bounced: 0, replied: 0 };
      }
      if (rType === 'Sent') dailyMap[dateOnlyIso].sent++;
      else if (rType === 'Delivered') dailyMap[dateOnlyIso].delivered++;
      else if (rType === 'Bounced') dailyMap[dateOnlyIso].bounced++;
      else if (rType === 'Replied') dailyMap[dateOnlyIso].replied++;
    }

    const matchesType = !eventTypeFilter || rType.toLowerCase() === eventTypeFilter;
    const matchesSearch = !searchFilter ||
      rRecip.toLowerCase().indexOf(searchFilter) >= 0 ||
      rCamp.toLowerCase().indexOf(searchFilter) >= 0 ||
      rReason.toLowerCase().indexOf(searchFilter) >= 0 ||
      rSmtp.toLowerCase().indexOf(searchFilter) >= 0 ||
      eId.toLowerCase().indexOf(searchFilter) >= 0;

    if (matchesType && matchesSearch) {
      filteredEventRows.push({
        eventId: eId,
        clientId: rClient,
        campaignId: rCamp,
        provider: rProv,
        providerMessageId: rMsgId,
        eventType: rType,
        eventDate: dateTimeIso,
        _tsMs: hasValidDate ? dateObj.getTime() : 0,
        recipient: rRecip,
        smtpCode: rSmtp,
        bounceType: rBounce,
        reason: rReason
      });
    }
  }

  const campaignComparison = Object.keys(byCampaign).sort().map(function(cid) {
    const c = byCampaign[cid];
    const bSum = c.hardBounces + c.softBounces;
    return {
      campaignId: c.campaignId,
      client: c.client,
      sent: c.sent,
      delivered: c.delivered,
      hardBounces: c.hardBounces,
      softBounces: c.softBounces,
      replied: c.replied,
      deliveryRate: c.sent > 0 ? (c.delivered / c.sent) : 0,
      bounceRate: c.sent > 0 ? (bSum / c.sent) : 0,
      replyRate: c.delivered > 0 ? (c.replied / c.delivered) : (c.sent > 0 ? (c.replied / c.sent) : 0)
    };
  });

  const totalBouncesInScope = metrics.hardBounces + metrics.softBounces;
  const smtpDistribution = Object.keys(smtpMap)
    .map(function(k) {
      const s = smtpMap[k];
      return {
        smtpCode: s.smtpCode,
        count: s.count,
        bounceType: s.bounceType,
        pct: totalBouncesInScope > 0 ? (s.count / totalBouncesInScope) : 0,
        sampleReason: s.sampleReason
      };
    })
    .sort(function(a, b) { return b.count - a.count; })
    .slice(0, 15);

  const dailyVolume = Object.keys(dailyMap)
    .sort()
    .slice(-30)
    .map(function(d) { return dailyMap[d]; });

  const reportKpiTotal = metrics.sent + metrics.delivered + metrics.hardBounces + metrics.softBounces + metrics.replied;
  const campaignComparisonTotal = campaignComparison.reduce(function(acc, c) {
    return acc + c.sent + c.delivered + c.hardBounces + c.softBounces + c.replied;
  }, 0);
  const campaignComparisonTop15Total = campaignComparison.slice(0, 15).reduce(function(acc, c) {
    return acc + c.sent + c.delivered + c.hardBounces + c.softBounces + c.replied;
  }, 0);
  const campaignsOverflowed15 = campaignComparison.length > 15;

  const diagnostics = [];
  if (scopedEventsTotal !== reportKpiTotal) {
    diagnostics.push('Scoped EmailEvents (' + scopedEventsTotal + ') != Report KPI sum (' + reportKpiTotal + ').');
  }
  if (reportKpiTotal !== campaignComparisonTotal) {
    diagnostics.push('Report KPI sum (' + reportKpiTotal + ') != Campaign breakdown (' + campaignComparisonTotal + ').');
  }
  if (campaignsOverflowed15) {
    diagnostics.push(campaignComparison.length + ' campaigns in scope exceed the 15-row Campaign Comparison table limit on Email Deliverability (B15:F29).');
  }
  if (blankClientCount > 0) diagnostics.push(blankClientCount + ' event row(s) missing client_id.');
  if (blankCampaignCount > 0) diagnostics.push(blankCampaignCount + ' event row(s) missing campaign_id.');
  if (missingBounceTypeCount > 0) diagnostics.push(missingBounceTypeCount + ' Bounced event(s) missing Hard/Soft bounce_type.');
  if (unknownEventTypeCount > 0) diagnostics.push(unknownEventTypeCount + ' event row(s) have unrecognized event_type.');

  const scopedReconStatus = (
    scopedEventsTotal === reportKpiTotal &&
    reportKpiTotal === campaignComparisonTotal &&
    !campaignsOverflowed15
  ) ? 'RECONCILED' : 'MISMATCH';

  filteredEventRows.sort(function(a, b) { return b._tsMs - a._tsMs; });
  const totalFiltered = filteredEventRows.length;
  const totalPages = Math.max(1, Math.ceil(totalFiltered / pageSize));
  const safePage = Math.min(page, totalPages);
  const startIdx = (safePage - 1) * pageSize;
  const pageRows = filteredEventRows.slice(startIdx, startIdx + pageSize).map(function(row) {
    return {
      eventId: row.eventId,
      clientId: row.clientId,
      campaignId: row.campaignId,
      provider: row.provider,
      providerMessageId: row.providerMessageId,
      eventType: row.eventType,
      eventDate: row.eventDate,
      recipient: row.recipient,
      smtpCode: row.smtpCode,
      bounceType: row.bounceType,
      reason: row.reason
    };
  });

  return {
    success: true,
    metrics: metrics,
    sheetReconciliation: sheetRecon,
    scopedReconciliation: {
      status: scopedReconStatus,
      scopedEventsTotal: scopedEventsTotal,
      reportKpiTotal: reportKpiTotal,
      campaignComparisonTotal: campaignComparisonTotal,
      campaignComparisonTop15Total: campaignComparisonTop15Total,
      campaignsOverflowed15: campaignsOverflowed15,
      diagnostics: diagnostics
    },
    campaignComparison: campaignComparison,
    smtpDistribution: smtpDistribution,
    dailyVolume: dailyVolume,
    replyBreakdown: replyBreakdown,
    eventsPage: {
      totalRows: totalFiltered,
      page: safePage,
      pageSize: pageSize,
      totalPages: totalPages,
      rows: pageRows
    }
  };
}

/**
 * Deterministic Event ID generator ensuring idempotency across retries & hourly polls.
 */
function buildEmailEventId_(eventType, providerMessageId, recipient, fallbackSeed) {
  const prefixMap = {
    'Sent': 'EVT-SNT-',
    'Delivered': 'EVT-DLV-',
    'Bounced': 'EVT-BNC-',
    'Replied': 'EVT-RPL-'
  };
  const prefix = prefixMap[eventType] || 'EVT-';
  const rawKey = [
    String(eventType || '').trim(),
    String(providerMessageId || '').trim(),
    String(recipient || '').trim().toLowerCase(),
    String(fallbackSeed || '').trim()
  ].join('|');

  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, rawKey);
  const hex = bytes.map(function(b) {
    const unsigned = (b < 0) ? b + 256 : b;
    return ('0' + unsigned.toString(16)).slice(-2);
  }).join('').slice(0, 18).toUpperCase();

  return prefix + hex;
}

/**
 * Normalizes provider name strictly to 'Gmail' or 'Microsoft 365' for EmailEvents Col D validation.
 */
function normalizeDeliverabilityProvider_(rawProvider) {
  const p = String(rawProvider || '').toLowerCase();
  if (p.indexOf('microsoft') >= 0 || p.indexOf('m365') >= 0 || p.indexOf('exchange') >= 0 || p.indexOf('outlook') >= 0) {
    return 'Microsoft 365';
  }
  return 'Gmail';
}

/**
 * Normalizes event_type strictly to one of: Sent, Delivered, Bounced, Replied.
 */
function normalizeDeliverabilityEventType_(rawType) {
  const t = String(rawType || '').trim().toLowerCase();
  if (t === 'sent') return 'Sent';
  if (t === 'delivered') return 'Delivered';
  if (t === 'bounced' || t === 'bounce') return 'Bounced';
  if (t === 'replied' || t === 'reply') return 'Replied';
  return 'Sent';
}

/**
 * Identifies Pilot/test event rows so sandbox simulations never pollute live suppression lists.
 */
function isPilotDeliverabilityEvent_(eventId, clientId, campaignId) {
  const eIdUp = String(eventId || '').trim().toUpperCase();
  const campUp = String(campaignId || '').trim().toUpperCase();
  const clientLow = String(clientId || '').trim().toLowerCase();
  return (
    eIdUp.indexOf('PILOT-') === 0 ||
    eIdUp.indexOf(DELIVERABILITY_TEST_ID_PREFIX_) === 0 ||
    campUp.indexOf('PILOT-') === 0 ||
    campUp === DELIVERABILITY_TEST_CAMPAIGN_ ||
    clientLow === 'pilot acme' ||
    clientLow === DELIVERABILITY_TEST_CLIENT_.toLowerCase()
  );
}

/**
 * Strips quoted reply history and outbound opt-out boilerplate so ONLY the
 * prospect's new reply text is scanned for opt-out / unsubscribe keywords.
 */
function extractNewReplyTextOnly_(rawReplyBody) {
  let text = String(rawReplyBody || '');
  if (!text) return '';

  text = text
    .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<div[^>]*class\s*=\s*["']?[^"'>]*gmail_quote[^"'>]*["']?[^>]*>[\s\S]*/gi, '\n')
    .replace(/<div[^>]*id\s*=\s*["']?divRplyFwdMsg["']?[^>]*>[\s\S]*/gi, '\n')
    .replace(/<blockquote\b[\s\S]*?<\/blockquote>/gi, '\n')
    .replace(/<hr\b[^>]*>[\s\S]*(?=<b\b[^>]*>\s*From:|\bFrom:\s)/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&amp;/gi, '&')
    .replace(/\r\n?/g, '\n');

  text = text.replace(
    /If this isn't relevant or you'd prefer not to receive future emails from us,?\s*simply reply\s*"?Unsubscribe"?\s*or\s*"?Opt out"?[\s\S]{0,160}?promptly\.?/gi,
    ''
  );

  const threadSplitPatterns = [
    /\n\s*On\s+(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun|\d{1,4}[\/.-]\d{1,2}|[A-Z][a-z]{2,8}\s+\d{1,2})[\s\S]{0,220}?\bwrote:\s*(?:\n|$)/i,
    /\n\s*-{2,}\s*Original Message\s*-{2,}/i,
    /\n\s*_{5,}\s*(?:\n|$)/,
    /\n\s*Begin forwarded message:/i,
    /\n\s*From:\s+[^\n]+\n\s*(?:Sent|Date):\s+/i
  ];

  for (let i = 0; i < threadSplitPatterns.length; i++) {
    const m = text.match(threadSplitPatterns[i]);
    if (m && typeof m.index === 'number') {
      text = text.slice(0, m.index);
    }
  }

  const keptLines = text.split('\n').filter(function(line) {
    return !/^\s*>+/.test(line);
  });

  return keptLines.join('\n').replace(/\s+/g, ' ').trim();
}

/**
 * Detects explicit opt-out / unsubscribe requests in the reply subject or
 * newly written reply body (ignoring quoted original outreach text).
 */
function detectOptOutUnsubscribeReply_(subject, replyBody) {
  const cleanSubj = String(subject || '').trim();
  const cleanNewBody = extractNewReplyTextOnly_(replyBody);
  const candidateText = (cleanSubj + '\n' + cleanNewBody).trim();

  if (!candidateText) {
    return { isOptOut: false, matchedKeyword: '' };
  }

  const optOutPatterns = [
    /\bunsubscribe\b/i,
    /\bopt[\s-]?out\b/i,
    /\bremove\s+(?:me|my\s+(?:email|address|name|contact)|us)\b/i,
    /\btake\s+(?:me|us|my\s+(?:email|address))\s+off\b/i,
    /\bdo\s+not\s+(?:contact|email|message|reach\s+out(?:\s+to)?)\s+(?:me|us)\b/i,
    /\bdon'?t\s+(?:contact|email|message)\s+(?:me|us)\b/i,
    /\bplease\s+stop\s+(?:emailing|contacting|messaging|sending)\b/i,
    /\bstop\s+(?:emailing|contacting|messaging|sending\s+(?:me|us|these))\b/i
  ];

  for (let i = 0; i < optOutPatterns.length; i++) {
    const m = candidateText.match(optOutPatterns[i]);
    if (m && m[0]) {
      return {
        isOptOut: true,
        matchedKeyword: String(m[0]).trim().toLowerCase()
      };
    }
  }

  return { isOptOut: false, matchedKeyword: '' };
}

function getSequenceTimingConfig_() {
  const cfg = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG) ? APP_CONFIG : {};
  return {
    maxEmails: Math.max(1, Number(cfg.sequenceMaxEmails) || 3),
    fu1Days: Math.max(1, Number(cfg.followUp1WaitBusinessDays) || 5),
    fu2Days: Math.max(1, Number(cfg.followUp2WaitBusinessDays) || 7),
    oooPauseDays: Math.max(1, Number(cfg.oooPauseDays) || 7)
  };
}

function getDeliverabilitySpreadsheetTz_(ss) {
  return (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
}

function formatDeliverabilityIsoDate_(dateVal, ss) {
  const d = (dateVal instanceof Date) ? dateVal : (dateVal ? new Date(dateVal) : null);
  if (!d || isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, getDeliverabilitySpreadsheetTz_(ss), 'yyyy-MM-dd');
}

function addBusinessDaysIso_(baseDate, businessDays, ss) {
  const start = (baseDate instanceof Date && !isNaN(baseDate.getTime())) ? new Date(baseDate.getTime()) : new Date();
  let remaining = Math.max(0, Math.floor(Number(businessDays) || 0));
  while (remaining > 0) {
    start.setDate(start.getDate() + 1);
    const day = start.getDay();
    if (day !== 0 && day !== 6) remaining--;
  }
  return formatDeliverabilityIsoDate_(start, ss);
}

function addCalendarDaysIso_(baseDate, days, ss) {
  const start = (baseDate instanceof Date && !isNaN(baseDate.getTime())) ? new Date(baseDate.getTime()) : new Date();
  start.setDate(start.getDate() + Math.max(0, Math.floor(Number(days) || 0)));
  return formatDeliverabilityIsoDate_(start, ss);
}

function parseOooReturnDate_(subject, cleanBody, refDate) {
  const text = (String(subject || '') + ' ' + String(cleanBody || '')).replace(/\s+/g, ' ');
  const base = (refDate instanceof Date && !isNaN(refDate.getTime())) ? refDate : new Date();
  const baseMs = base.getTime();
  const maxMs = baseMs + (60 * 86400000);

  const isoMatch = text.match(/(?:until|back|return(?:ing)?|through|thru)[^0-9]{0,18}(\d{4}-\d{2}-\d{2})/i);
  if (isoMatch && isoMatch[1]) {
    const dt = new Date(isoMatch[1] + 'T12:00:00Z');
    if (!isNaN(dt.getTime()) && dt.getTime() > baseMs && dt.getTime() <= maxMs) return dt;
  }

  const monthMatch = text.match(/(?:until|back|return(?:ing)?|through|thru)[^A-Za-z0-9]{0,18}((?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+\d{1,2}(?:,?\s+\d{4})?)/i);
  if (monthMatch && monthMatch[1]) {
    let rawDate = monthMatch[1].replace(/,/g, '');
    if (!/\d{4}/.test(rawDate)) rawDate += ' ' + base.getFullYear();
    let dt = new Date(rawDate);
    if (!isNaN(dt.getTime()) && dt.getTime() <= baseMs - 86400000 && !/\d{4}/.test(monthMatch[1])) {
      dt = new Date(monthMatch[1].replace(/,/g, '') + ' ' + (base.getFullYear() + 1));
    }
    if (!isNaN(dt.getTime()) && dt.getTime() > baseMs && dt.getTime() <= maxMs) return dt;
  }
  return null;
}

/**
 * Classifies incoming replies per Outreach_Sequence_Skill.md Section 5.
 * Never labels any reply "Sales Qualified" — human replies become
 * "Stopped — Replied (Action Needed)" for manual assessment.
 */
function classifyReplyForSequence_(subject, replyBody, eventDate, ss) {
  const cleanSubj = String(subject || '').trim();
  const cleanNewBody = extractNewReplyTextOnly_(replyBody);
  const combined = (cleanSubj + '\n' + cleanNewBody).trim();
  const lowSubj = cleanSubj.toLowerCase();
  const timing = getSequenceTimingConfig_();
  const snippet = (cleanNewBody || cleanSubj).replace(/\s+/g, ' ').trim().slice(0, 220);

  // 1. Pre-tagged Opt-Out or newly detected Opt-Out / Unsubscribe
  const optCheck = detectOptOutUnsubscribeReply_(cleanSubj, cleanNewBody);
  if (lowSubj.indexOf('opt-out/unsubscribe detected') >= 0 || optCheck.isOptOut) {
    return {
      category: 'opt_out',
      seqStatus: 'Suppressed - Opt-Out',
      stopPermanently: true,
      notifyUser: false,
      isOptOut: true,
      optOutKeyword: optCheck.matchedKeyword || 'unsubscribe',
      nextDueIso: '',
      reasonPrefix: 'Reply received (Opt-Out/Unsubscribe detected — Auto-Suppressed): ',
      snippet: snippet
    };
  }

  // 2. Out-of-Office / Automatic Reply (pause — do NOT stop permanently or escalate)
  const isOoo = (
    lowSubj.indexOf('[auto-reply / ooo]') >= 0 ||
    /(?:^|:\s*)(?:automatic reply|auto[\s-]?reply|autoreply)\s*:/i.test(cleanSubj) ||
    /\b(?:out of (?:the )?office|ooo|on (?:vacation|holiday|annual leave|pto|parental leave|maternity leave)|away from (?:my |the )?(?:desk|office|email))\b/i.test(cleanSubj) ||
    /\b(?:i(?:'m| am) (?:currently )?out of (?:the )?office|automated response|automatic reply|limited access to email|will respond upon my return|away until|returning on)\b/i.test(cleanNewBody)
  );
  if (isOoo) {
    const returnDt = parseOooReturnDate_(cleanSubj, cleanNewBody, eventDate);
    const nextDueIso = returnDt
      ? addBusinessDaysIso_(returnDt, 2, ss)
      : addCalendarDaysIso_(eventDate || new Date(), timing.oooPauseDays, ss);
    return {
      category: 'ooo',
      seqStatus: 'Paused (Out of Office)',
      stopPermanently: false,
      notifyUser: false,
      isOptOut: false,
      optOutKeyword: '',
      nextDueIso: nextDueIso,
      reasonPrefix: 'Reply received [Auto-Reply / OOO]: ',
      snippet: snippet
    };
  }

  // 3. Soft Decline (No Interest)
  if (lowSubj.indexOf('[not interested]') >= 0 ||
      /\b(?:not interested|no thanks|no thank you|already have (?:a |an )?(?:tool|solution|vendor|provider|platform)|handle (?:this|it) in[- ]house|pass on this|not a fit)\b/i.test(combined)) {
    return {
      category: 'not_interested',
      seqStatus: 'Closed — Not Interested',
      stopPermanently: true,
      notifyUser: false,
      isOptOut: false,
      optOutKeyword: '',
      nextDueIso: '',
      reasonPrefix: 'Reply received [Not Interested]: ',
      snippet: snippet
    };
  }

  // 4. Internal Referral
  if (lowSubj.indexOf('[referral]') >= 0 ||
      /\b(?:reach out to|talk to|right person (?:is|to)|no longer (?:oversee|handle|responsible|at|with)|cc'?ing|looping in|passed this (?:on|along) to)\b/i.test(combined)) {
    return {
      category: 'referral',
      seqStatus: 'Stopped — Referral',
      stopPermanently: true,
      notifyUser: true,
      isOptOut: false,
      optOutKeyword: '',
      nextDueIso: '',
      reasonPrefix: 'Reply received [Referral]: ',
      snippet: snippet
    };
  }

  // 5. Timing / Future Deferral
  if (lowSubj.indexOf('[deferred]') >= 0 ||
      /\b(?:busy until|reach back out|circle back|check back (?:in|next|after)|not a priority (?:right )?now|next quarter|next year|in q[1-4])\b/i.test(combined)) {
    return {
      category: 'deferred',
      seqStatus: 'Stopped — Deferred',
      stopPermanently: true,
      notifyUser: true,
      isOptOut: false,
      optOutKeyword: '',
      nextDueIso: '',
      reasonPrefix: 'Reply received [Deferred]: ',
      snippet: snippet
    };
  }

  // 6. Any other human reply / question (stop sequence & notify user; never label "Sales Qualified")
  return {
    category: 'replied',
    seqStatus: 'Stopped — Replied (Action Needed)',
    stopPermanently: true,
    notifyUser: true,
    isOptOut: false,
    optOutKeyword: '',
    nextDueIso: '',
    reasonPrefix: 'Reply received [Action Needed]: ',
    snippet: snippet
  };
}

function isTerminalSequenceStatus_(statusStr) {
  const low = String(statusStr || '').trim().toLowerCase();
  return (
    low === 'suppressed - opt-out' ||
    low === 'suppressed - hard bounce' ||
    low === 'stopped — replied (action needed)' ||
    low === 'stopped — deferred' ||
    low === 'stopped — referral' ||
    low === 'closed — not interested' ||
    low === 'completed (3/3 sent)'
  );
}

/**
 * Syncs Prospect Review Queue sequence columns (AY:BB) using EmailEvents Sent/Replied state,
 * including backfilling already-sent rows (like Out-of-Office replies received before Stage 2).
 */
function syncQueueWithSequenceUpdates_(ss, seqEventsMap) {
  if (!ss || !seqEventsMap || Object.keys(seqEventsMap).length === 0) return 0;
  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() < 2) return 0;

  const lastCol = qSheet.getLastColumn();
  const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const colNum = function(names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx >= 0) return idx + 1;
    }
    return 0;
  };

  const campCol = colNum(['Campaign ID']);
  const emailCol = colNum(['Business Email']);
  const sendStatusCol = colNum(['Send Status']);
  const sentAtCol = colNum(['Sent At']);
  const seqStepCol = colNum(['Sequence Step']);
  const seqStatusCol = colNum(['Sequence Status']);
  const nextDueCol = colNum(['Next Follow-Up Due']);
  const seqNoteCol = colNum(['Reply / Sequence Note']);
  if (!campCol || !emailCol || !seqStatusCol) return 0;

  const timing = getSequenceTimingConfig_();
  const resolveRowClientLow = buildQueueCampaignClientResolver_(ss);
  const data = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, lastCol).getValues();
  let updatedCount = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rowNum = i + 2;
    const cid = String(row[campCol - 1] || '').trim();
    const email = String(row[emailCol - 1] || '').trim().toLowerCase();
    if (!cid || !email || cid.toUpperCase().indexOf('PILOT-') === 0) continue;

    const rowClientLow = resolveRowClientLow(cid);
    const key = (rowClientLow + '::' + cid.toLowerCase() + '::' + email);
    const evInfo = seqEventsMap[key];
    if (!evInfo) continue;

    const currStep = seqStepCol ? (parseInt(row[seqStepCol - 1], 10) || 0) : 0;
    const currSeqStatus = String(row[seqStatusCol - 1] || '').trim();
    const currDueRaw = nextDueCol ? row[nextDueCol - 1] : '';
    const currDueIso = currDueRaw ? formatDeliverabilityIsoDate_(currDueRaw, ss) : '';
    const currNote = seqNoteCol ? String(row[seqNoteCol - 1] || '').trim() : '';
    const currSendLow = sendStatusCol ? String(row[sendStatusCol - 1] || '').trim().toLowerCase() : '';

    if (isTerminalSequenceStatus_(currSeqStatus)) continue;

    let targetStep = currStep;
    let targetStatus = currSeqStatus;
    let targetDueIso = currDueIso;
    let noteParts = [];

    const sentDateObj = evInfo.sentDate || (sentAtCol && row[sentAtCol - 1] ? new Date(row[sentAtCol - 1]) : null);
    const sentDateIso = sentDateObj ? formatDeliverabilityIsoDate_(sentDateObj, ss) : '';
    if ((evInfo.hasSent || currSendLow === 'sent' || currSendLow === 'pushed to sequencer') && targetStep === 0) {
      targetStep = 1;
    }
    if ((evInfo.hasSent || currSendLow === 'sent' || currSendLow === 'pushed to sequencer') &&
        (!targetStatus || targetStatus === 'Draft Only (Awaiting Email 1)')) {
      const dueFromSent = addBusinessDaysIso_(sentDateObj || new Date(), timing.fu1Days, ss);
      targetStatus = 'Active (Next Due)';
      targetDueIso = dueFromSent;
      noteParts.push('Email 1 sent' + (sentDateIso ? (' (' + sentDateIso + ')') : '') + ' — Email 2 due ' + dueFromSent + ' (Drafts Only).');
    }

    if (evInfo.reply) {
      const rep = evInfo.reply;
      if (rep.stopPermanently) {
        targetStatus = rep.seqStatus;
        targetDueIso = '';
        noteParts = [
          (sentDateIso ? ('Email ' + Math.max(1, targetStep) + ' sent (' + sentDateIso + ') | ') : '') +
          rep.seqStatus + (rep.snippet ? (': ' + rep.snippet.slice(0, 140)) : '')
        ];
      } else if (rep.category === 'ooo') {
        targetStatus = 'Paused (Out of Office)';
        const oooDue = rep.nextDueIso || addCalendarDaysIso_(rep.eventDate || new Date(), timing.oooPauseDays, ss);
        targetDueIso = (!targetDueIso || oooDue > targetDueIso) ? oooDue : targetDueIso;
        noteParts = [
          (sentDateIso ? ('Email ' + Math.max(1, targetStep) + ' sent (' + sentDateIso + ') | ') : '') +
          'OOO auto-reply detected' + (rep.snippet ? (' (' + rep.snippet.slice(0, 110) + ')') : '') +
          ' — paused until ' + targetDueIso + '.'
        ];
      }
    }

    const finalNote = noteParts.length > 0 ? noteParts.join(' | ').slice(0, 400) : currNote;
    let changed = false;

    if (seqStepCol && targetStep !== currStep) {
      qSheet.getRange(rowNum, seqStepCol).setNumberFormat('0').setValue(targetStep);
      changed = true;
    }
    if (targetStatus && targetStatus !== currSeqStatus) {
      qSheet.getRange(rowNum, seqStatusCol).setValue(targetStatus);
      changed = true;
    }
    if (nextDueCol && targetDueIso !== currDueIso) {
      const dueCell = qSheet.getRange(rowNum, nextDueCol);
      dueCell.setNumberFormat('yyyy-mm-dd');
      dueCell.setValue(targetDueIso);
      changed = true;
    }
    if (seqNoteCol && finalNote && finalNote !== currNote) {
      qSheet.getRange(rowNum, seqNoteCol).setValue(finalNote);
      changed = true;
    }

    if (changed) updatedCount++;
  }

  return updatedCount;
}

/**
 * Sends at most ONE neutral digest email per client when new manual Email 1/2 sends
 * arm the sequence OR new human replies require review (never labels "Sales Qualified").
 */
function sendSequenceNotificationDigest_(ss, newlyArmedSends, newlyActionReplies) {
  const armed = Array.isArray(newlyArmedSends) ? newlyArmedSends : [];
  const replies = Array.isArray(newlyActionReplies) ? newlyActionReplies : [];
  if (armed.length === 0 && replies.length === 0) return;

  const byClient = {};
  const ensureClient = function(cName) {
    const clean = String(cName || '').trim() || 'Growth Target';
    if (!byClient[clean]) byClient[clean] = { armed: [], replies: [] };
    return byClient[clean];
  };

  armed.forEach(function(item) { ensureClient(item.clientName).armed.push(item); });
  replies.forEach(function(item) { ensureClient(item.clientName).replies.push(item); });

  Object.keys(byClient).forEach(function(clientName) {
    const bucket = byClient[clientName];
    let recipient = '';
    if (typeof getClientAlertEmail_ === 'function') {
      try { recipient = getClientAlertEmail_(clientName); } catch (e) {}
    }
    if (!recipient) {
      try { recipient = Session.getActiveUser().getEmail() || ''; } catch (e) {}
    }
    if (!recipient) {
      try { recipient = Session.getEffectiveUser().getEmail() || ''; } catch (e) {}
    }
    if (!recipient) return;

    const lines = [
      'Hello,',
      '',
      'Here is your Outreach Sequence update for "' + clientName + '":',
      ''
    ];
    if (bucket.replies.length > 0) {
      lines.push('REPLIES NEEDING YOUR REVIEW (Sequence Stopped Automatically):');
      bucket.replies.forEach(function(r) {
        lines.push(
          '• ' + (r.recipient || '') + ' [' + r.campaignId + '] — ' + r.seqStatus +
          (r.snippet ? (' | "' + r.snippet.slice(0, 140) + '"') : '')
        );
      });
      lines.push('(Note: Replies are NOT marked "Sales Qualified" automatically—review interest level and follow up directly.)', '');
    }
    if (bucket.armed.length > 0) {
      lines.push('NEW MANUAL SENDS CONFIRMED (Next Follow-Up Draft Scheduled):');
      bucket.armed.forEach(function(s) {
        if (s.completed) {
          lines.push('• ' + s.email + ' [' + s.campaignId + '] — Final Email (3/3) sent; sequence complete.');
        } else {
          lines.push('• ' + s.email + ' [' + s.campaignId + '] — Email ' + s.step + ' sent; check Prospect Review Queue (AZ:BB) for next due date / any OOO pause.');
        }
      });
      lines.push('');
    }
    lines.push('Open Prospect Review Queue (columns AY:BB) to view Sequence Step, Sequence Status, Next Follow-Up Due, and Reply / Sequence Note.');

    const subjParts = [];
    if (bucket.replies.length > 0) subjParts.push(bucket.replies.length + ' reply(ies) need review');
    if (bucket.armed.length > 0) subjParts.push(bucket.armed.length + ' sent sequence update(s)');
    try {
      MailApp.sendEmail(recipient, '📬 Outreach Sequence Update [' + clientName + ']: ' + subjParts.join(' & '), lines.join('\n'));
    } catch (mailErr) {
      Logger.log('Sequence digest email notice (' + clientName + '): ' + mailErr.message);
    }
  });
}

/**
 * Shared helper that adds emails into 6-column "Lists & Settings" under a validated
 * suppression list name with client-scoped deduplication (honoring Active status
 * and Client Scope: Global / All / Agency-wide vs client-specific).
 * Columns: [List name, Value, Active status, Client Scope, Reason / Source, Date Added]
 */
function appendSuppressedEmailsToLists_(ss, itemsOrMap, listNameLabel, logVerb) {
  if (!ss || !itemsOrMap) return 0;

  const isMap = !Array.isArray(itemsOrMap);
  const rawKeys = isMap ? Object.keys(itemsOrMap) : itemsOrMap;
  if (!rawKeys || rawKeys.length === 0) return 0;

  let listsSheet = ss.getSheetByName('Lists & Settings');
  const canonicalHeaders = ['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added'];
  if (!listsSheet) {
    listsSheet = ss.insertSheet('Lists & Settings');
    listsSheet.appendRow(canonicalHeaders);
  } else if (listsSheet.getLastRow() === 0) {
    listsSheet.appendRow(canonicalHeaders);
  }

  const existingByEmailScope = {};
  if (listsSheet.getLastRow() > 1) {
    const readCols = Math.max(3, listsSheet.getLastColumn());
    const data = listsSheet.getRange(2, 1, listsSheet.getLastRow() - 1, readCols).getValues();
    for (let i = 0; i < data.length; i++) {
      const listName = String(data[i][0] || '').trim().toLowerCase();
      const val = String(data[i][1] || '').trim().toLowerCase();
      const activeRaw = String(data[i][2] || '').trim().toLowerCase();
      const isActive = (activeRaw === 'active' || activeRaw === 'true' || activeRaw === '');
      if (!isActive || !val || val.indexOf('@') < 0) continue;
      if (listName.indexOf('suppression') >= 0 ||
          listName.indexOf('blacklist') >= 0 ||
          listName.indexOf('opt-out') >= 0 ||
          listName.indexOf('opt out') >= 0 ||
          listName.indexOf('unsubscribe') >= 0 ||
          listName.indexOf('competitor') >= 0) {
        const rowScope = (data[i].length > 3 && String(data[i][3] || '').trim())
          ? String(data[i][3]).trim().toLowerCase()
          : 'global';
        existingByEmailScope[val + '||' + rowScope] = true;
      }
    }
  }

  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const nowIso = getStudioDeliverabilityIsoTimestamp_(new Date(), ss);
  const rowsToAdd = [];

  for (let i = 0; i < rawKeys.length; i++) {
    const rawKey = String(rawKeys[i] || '').trim();
    const detail = isMap ? (itemsOrMap[rawKey] || {}) : {};
    const emailCandidate = detail.email
      ? String(detail.email)
      : (rawKey.indexOf('::') >= 0 ? rawKey.split('::').pop() : rawKey);
    const email = String(emailCandidate || '').trim().toLowerCase();
    if (!email || !emailRegex.test(email)) continue;
    if (email.indexOf('mailer-daemon') >= 0 || email.indexOf('postmaster') >= 0) continue;

    const clientScope = String(detail.clientId || detail.clientScope || 'Global').trim() || 'Global';
    const scopeLow = clientScope.toLowerCase();

    const alreadySuppressedForScope = Boolean(
      existingByEmailScope[email + '||' + scopeLow] ||
      existingByEmailScope[email + '||global'] ||
      existingByEmailScope[email + '||all'] ||
      existingByEmailScope[email + '||agency-wide']
    );
    if (alreadySuppressedForScope) continue;

    existingByEmailScope[email + '||' + scopeLow] = true;
    const reasonSource = String(detail.reason || listNameLabel).trim().slice(0, 300);

    rowsToAdd.push([
      listNameLabel,
      email,
      'Active',
      clientScope,
      reasonSource,
      nowIso
    ]);
  }

  if (rowsToAdd.length === 0) return 0;

  const insertAt = listsSheet.getLastRow() + 1;
  const numCols = listsSheet.getLastColumn() >= 6 ? 6 : 3;
  const finalRows = rowsToAdd.map(function(r) { return r.slice(0, numCols); });

  listsSheet.getRange(insertAt, 1, finalRows.length, numCols).setValues(finalRows);
  listsSheet.getRange(insertAt, 2, finalRows.length, 1).setNumberFormat('@');
  if (numCols >= 6) {
    listsSheet.getRange(insertAt, 6, finalRows.length, 1).setNumberFormat('@');
  }

  if (typeof sortListsAndSettingsTab_ === 'function') {
    try {
      sortListsAndSettingsTab_(ss);
    } catch (e) {
      Logger.log('sortListsAndSettingsTab_ notice during ' + (logVerb || 'suppression') + ': ' + e.message);
    }
  }

  Logger.log('Auto-suppressed ' + rowsToAdd.length + ' ' + (logVerb || 'email(s)') + ' into Lists & Settings (' + listNameLabel + ').');
  return rowsToAdd.length;
}

/**
 * Automatically adds Hard-bounced email addresses to "Lists & Settings"
 * under List name = "Suppression - Email", Active status = "Active",
 * recording client scope, SMTP diagnostic code, and date added.
 */
function autoSuppressHardBounces_(ss, hardBounceInput) {
  return appendSuppressedEmailsToLists_(ss, hardBounceInput, 'Suppression - Email', 'hard-bounced email(s)');
}

/**
 * Automatically adds Opt-Out / Unsubscribe reply addresses to "Lists & Settings"
 * under List name = "Suppression - Opt-Out Email", Active status = "Active",
 * recording client scope, detected keyword reason, and date added.
 */
function autoSuppressOptOutReplies_(ss, optOutInput) {
  return appendSuppressedEmailsToLists_(ss, optOutInput, 'Suppression - Opt-Out Email', 'opt-out/unsubscribe reply email(s)');
}

/**
 * Indexes a bounce or opt-out map by (clientScope || 'global') + '::' + email,
 * supporting both client-keyed ("client::email") and plain ("email") inputs.
 */
function buildScopedSuppressionLookup_(inputMap) {
  const byScope = {};
  const emailsPresent = {};
  if (!inputMap) return { byScope: byScope, emailsPresent: emailsPresent };

  Object.keys(inputMap).forEach(function(k) {
    const info = inputMap[k];
    if (!info || typeof info !== 'object') return;
    const rawKey = String(k || '').trim().toLowerCase();
    const email = String(info.email || (rawKey.indexOf('::') >= 0 ? rawKey.split('::').pop() : rawKey)).trim().toLowerCase();
    if (!email) return;
    const scopeLow = String(info.clientId || info.clientScope || 'Global').trim().toLowerCase() || 'global';
    byScope[scopeLow + '::' + email] = info;
    emailsPresent[email] = true;
  });

  return { byScope: byScope, emailsPresent: emailsPresent };
}

/**
 * Builds a fast cached Campaign ID -> lowercase Client / Owner resolver for queue sync.
 */
function buildQueueCampaignClientResolver_(ss) {
  const campClientCache = {};
  const campSheet = ss ? ss.getSheetByName('Campaigns') : null;
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    const hdrs = cData[0].map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
    const idIdx = hdrs.indexOf('CAMPAIGNID') >= 0 ? hdrs.indexOf('CAMPAIGNID') : 0;
    const deptIdx = hdrs.indexOf('DEPARTMENT') >= 0 ? hdrs.indexOf('DEPARTMENT') : 2;
    for (let r = 1; r < cData.length; r++) {
      const cid = String(cData[r][idIdx] || '').trim().toLowerCase();
      const dept = deptIdx >= 0 ? String(cData[r][deptIdx] || '').trim().toLowerCase() : '';
      if (cid && dept) {
        campClientCache[cid] = dept;
      }
    }
  }

  return function resolveRowClientLow(campaignId) {
    const cidLow = String(campaignId || '').trim().toLowerCase();
    if (!cidLow) return '';
    if (Object.prototype.hasOwnProperty.call(campClientCache, cidLow)) {
      return campClientCache[cidLow];
    }
    let resolved = '';
    if (typeof resolveCampaignClientName_ === 'function') {
      try {
        resolved = String(resolveCampaignClientName_(campaignId, '', ss, { throwOnMismatch: false }) || '').trim().toLowerCase();
      } catch (e) {}
    }
    campClientCache[cidLow] = resolved;
    return resolved;
  };
}

/**
 * Resolves a matching suppression entry for a specific queue row honoring Client Scope
 * (matches rowClientLow, or explicit Global / All / Agency-wide entries only).
 */
function findMatchingScopedSuppression_(lookup, email, rowClientLow) {
  if (!lookup || !email) return null;
  const byScope = lookup.byScope || {};
  if (rowClientLow && byScope[rowClientLow + '::' + email]) {
    return byScope[rowClientLow + '::' + email];
  }
  return (
    byScope['global::' + email] ||
    byScope['all::' + email] ||
    byScope['agency-wide::' + email] ||
    null
  );
}

/**
 * Updates "Prospect Review Queue" for Hard-bounced emails strictly within matching
 * Client / Owner scope (plus Global) so Compliance Status ("Failed - Suppressed")
 * and Suppression Check ("Blocked: Email in Lists & Settings") stay accurate.
 * Preserves "Sent" on rows already sent while suppressing any unsent duplicates.
 */
function syncQueueWithHardBounceSuppressions_(ss, hardBounceMap) {
  if (!ss || !hardBounceMap) return 0;
  const lookup = buildScopedSuppressionLookup_(hardBounceMap);
  if (Object.keys(lookup.emailsPresent).length === 0) return 0;

  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() < 2) return 0;

  const lastCol = qSheet.getLastColumn();
  const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  function colNum(names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx >= 0) return idx + 1;
    }
    return 0;
  }

  const campCol = colNum(['Campaign ID']);
  const emailCol = colNum(['Business Email']);
  const reviewCol = colNum(['Review Status']);
  const approvalCol = colNum(['Human Approval Status']);
  const sendStatusCol = colNum(['Send Status']);
  const sendErrorCol = colNum(['Send Error', 'Last Error']);
  const complianceCol = colNum(['Compliance Status']);
  const suppressionCol = colNum(['Suppression Check']);
  const seqStatusCol = colNum(['Sequence Status']);
  const nextDueCol = colNum(['Next Follow-Up Due']);
  const seqNoteCol = colNum(['Reply / Sequence Note']);

  if (!emailCol) return 0;

  const resolveRowClientLow = buildQueueCampaignClientResolver_(ss);
  const data = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, lastCol).getValues();
  let updatedCount = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rowNum = i + 2;
    const cid = campCol ? String(row[campCol - 1] || '').trim() : '';
    if (cid && cid.toUpperCase().indexOf('PILOT-') === 0) continue;

    const email = String(row[emailCol - 1] || '').trim().toLowerCase();
    if (!email || !lookup.emailsPresent[email]) continue;

    const rowClientLow = resolveRowClientLow(cid);
    const bounceInfo = findMatchingScopedSuppression_(lookup, email, rowClientLow);
    if (!bounceInfo) continue;

    const currComp = complianceCol ? String(row[complianceCol - 1] || '').trim() : '';
    const currSupp = suppressionCol ? String(row[suppressionCol - 1] || '').trim() : '';
    const currSendStatus = sendStatusCol ? String(row[sendStatusCol - 1] || '').trim().toLowerCase() : '';
    const currSendErr = sendErrorCol ? String(row[sendErrorCol - 1] || '').trim() : '';
    const currSeqStatus = seqStatusCol ? String(row[seqStatusCol - 1] || '').trim() : '';

    let rowChanged = false;

    if (complianceCol && currComp !== 'Failed - Suppressed') {
      qSheet.getRange(rowNum, complianceCol).setValue('Failed - Suppressed');
      rowChanged = true;
    }
    if (suppressionCol && currSupp !== 'Blocked: Email in Lists & Settings') {
      qSheet.getRange(rowNum, suppressionCol).setValue('Blocked: Email in Lists & Settings');
      rowChanged = true;
    }

    const noteText = 'Hard Bounced (' + (bounceInfo.smtpCode || '550') + ') — Auto-Suppressed in Lists & Settings';
    if (sendErrorCol && currSendErr.indexOf('Hard Bounced') < 0) {
      qSheet.getRange(rowNum, sendErrorCol).setValue(noteText);
      rowChanged = true;
    }
    if (seqStatusCol && currSeqStatus !== 'Suppressed - Hard Bounce') {
      qSheet.getRange(rowNum, seqStatusCol).setValue('Suppressed - Hard Bounce');
      rowChanged = true;
    }
    if (nextDueCol && row[nextDueCol - 1]) {
      qSheet.getRange(rowNum, nextDueCol).setValue('');
      rowChanged = true;
    }
    if (seqNoteCol) {
      const bounceSeqNote = 'Hard bounced (' + (bounceInfo.smtpCode || '550') + ') — sequence stopped.';
      if (String(row[seqNoteCol - 1] || '').trim() !== bounceSeqNote) {
        qSheet.getRange(rowNum, seqNoteCol).setValue(bounceSeqNote);
        rowChanged = true;
      }
    }

    if (currSendStatus !== 'sent' && currSendStatus !== 'pushed to sequencer' && currSendStatus !== 'suppressed - not sent') {
      if (reviewCol) qSheet.getRange(rowNum, reviewCol).setValue('Rejected');
      if (approvalCol) qSheet.getRange(rowNum, approvalCol).setValue('Rejected (Suppression Guard)');
      if (sendStatusCol) qSheet.getRange(rowNum, sendStatusCol).setValue('Suppressed - Not Sent');
      rowChanged = true;
    }

    if (rowChanged) updatedCount++;
  }

  return updatedCount;
}

/**
 * Updates "Prospect Review Queue" for Opt-Out / Unsubscribe replies strictly within
 * matching Client / Owner scope (plus Global) so Compliance Status ("Failed - Suppressed")
 * and Suppression Check ("Blocked: Email in Lists & Settings") stay accurate without
 * affecting other clients, and unsent duplicates are immediately rejected/suppressed
 * while preserving "Sent" on already-sent rows.
 */
function syncQueueWithOptOutSuppressions_(ss, optOutMap) {
  if (!ss || !optOutMap) return 0;
  const lookup = buildScopedSuppressionLookup_(optOutMap);
  if (Object.keys(lookup.emailsPresent).length === 0) return 0;

  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() < 2) return 0;

  const lastCol = qSheet.getLastColumn();
  const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  function colNum(names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx >= 0) return idx + 1;
    }
    return 0;
  }

  const campCol = colNum(['Campaign ID']);
  const emailCol = colNum(['Business Email']);
  const reviewCol = colNum(['Review Status']);
  const approvalCol = colNum(['Human Approval Status']);
  const sendStatusCol = colNum(['Send Status']);
  const sendErrorCol = colNum(['Send Error', 'Last Error']);
  const complianceCol = colNum(['Compliance Status']);
  const suppressionCol = colNum(['Suppression Check']);

  if (!emailCol) return 0;

  const resolveRowClientLow = buildQueueCampaignClientResolver_(ss);
  const data = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, lastCol).getValues();
  let updatedCount = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rowNum = i + 2;
    const cid = campCol ? String(row[campCol - 1] || '').trim() : '';
    if (cid && cid.toUpperCase().indexOf('PILOT-') === 0) continue;

    const email = String(row[emailCol - 1] || '').trim().toLowerCase();
    if (!email || !lookup.emailsPresent[email]) continue;

    const rowClientLow = resolveRowClientLow(cid);
    const optInfo = findMatchingScopedSuppression_(lookup, email, rowClientLow);
    if (!optInfo) continue;

    const currComp = complianceCol ? String(row[complianceCol - 1] || '').trim() : '';
    const currSupp = suppressionCol ? String(row[suppressionCol - 1] || '').trim() : '';
    const currSendStatus = sendStatusCol ? String(row[sendStatusCol - 1] || '').trim().toLowerCase() : '';
    const currSendErr = sendErrorCol ? String(row[sendErrorCol - 1] || '').trim() : '';

    let rowChanged = false;

    if (complianceCol && currComp !== 'Failed - Suppressed') {
      qSheet.getRange(rowNum, complianceCol).setValue('Failed - Suppressed');
      rowChanged = true;
    }
    if (suppressionCol && currSupp !== 'Blocked: Email in Lists & Settings') {
      qSheet.getRange(rowNum, suppressionCol).setValue('Blocked: Email in Lists & Settings');
      rowChanged = true;
    }

    const noteText = 'Opt-Out / Unsubscribe Reply (' + (optInfo.keyword || 'unsubscribe') + ') — Auto-Suppressed in Lists & Settings';
    if (sendErrorCol && currSendErr.indexOf('Opt-Out') < 0 && currSendErr.indexOf('Hard Bounced') < 0) {
      qSheet.getRange(rowNum, sendErrorCol).setValue(noteText);
      rowChanged = true;
    }
    const seqStatusColOpt = colNum(['Sequence Status']);
    const nextDueColOpt = colNum(['Next Follow-Up Due']);
    const seqNoteColOpt = colNum(['Reply / Sequence Note']);
    if (seqStatusColOpt && String(row[seqStatusColOpt - 1] || '').trim() !== 'Suppressed - Opt-Out') {
      qSheet.getRange(rowNum, seqStatusColOpt).setValue('Suppressed - Opt-Out');
      rowChanged = true;
    }
    if (nextDueColOpt && row[nextDueColOpt - 1]) {
      qSheet.getRange(rowNum, nextDueColOpt).setValue('');
      rowChanged = true;
    }
    if (seqNoteColOpt) {
      const optSeqNote = 'Opt-out / unsubscribe reply detected — sequence stopped.';
      if (String(row[seqNoteColOpt - 1] || '').trim() !== optSeqNote) {
        qSheet.getRange(rowNum, seqNoteColOpt).setValue(optSeqNote);
        rowChanged = true;
      }
    }

    if (currSendStatus !== 'sent' && currSendStatus !== 'pushed to sequencer' && currSendStatus !== 'suppressed - not sent') {
      if (reviewCol) qSheet.getRange(rowNum, reviewCol).setValue('Rejected');
      if (approvalCol) qSheet.getRange(rowNum, approvalCol).setValue('Rejected (Suppression Guard)');
      if (sendStatusCol) qSheet.getRange(rowNum, sendStatusCol).setValue('Suppressed - Not Sent');
      rowChanged = true;
    }

    if (rowChanged) updatedCount++;
  }

  return updatedCount;
}

/**
 * Writes a single EmailEvent atomically (used inline by EmailSender.js on Sent).
 * Respects any already-held outer ScriptLock via lock.hasLock() and flushes before unlocking.
 */
function recordEmailEvent_(eventObj, spreadsheet) {
  if (!eventObj) return false;
  const ss = spreadsheet || getDeliverabilitySpreadsheet_();
  if (!ss) return false;

  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  if (!alreadyHeld && !lock.tryLock(10000)) {
    Logger.log('recordEmailEvent_ skipped: could not acquire lock.');
    return false;
  }

  try {
    const sheet = setupEmailEventsTab_(ss);
    if (!sheet) return false;

    const eventType = normalizeDeliverabilityEventType_(eventObj.event_type);
    const provider = normalizeDeliverabilityProvider_(eventObj.provider);
    const recipient = String(eventObj.recipient || '').trim().toLowerCase();
    const msgId = String(eventObj.provider_message_id || '').trim();
    const campaignId = String(eventObj.campaign_id || '').trim();

    let clientId = String(eventObj.client_id || '').trim();
    if (!clientId && campaignId && typeof resolveCampaignClientName_ === 'function') {
      clientId = resolveCampaignClientName_(campaignId, '', ss, { throwOnMismatch: false });
    }
    if (!clientId) clientId = 'Unresolved';

    const eventDate = (eventObj.event_date instanceof Date && !isNaN(eventObj.event_date.getTime()))
      ? eventObj.event_date
      : new Date();
    const smtpCode = String(eventObj.smtp_code || (eventType === 'Sent' || eventType === 'Delivered' ? '250 2.0.0' : '')).trim();
    const bounceType = eventType === 'Bounced'
      ? (String(eventObj.bounce_type || '').toLowerCase() === 'hard' ? 'Hard' : 'Soft')
      : '';
    const reason = String(eventObj.reason || '').trim().slice(0, 500);

    const eventId = String(eventObj.event_id || '').trim() ||
      buildEmailEventId_(eventType, msgId || (campaignId + ':' + recipient), recipient, '');

    if (sheet.getLastRow() > 1) {
      const existingIds = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < existingIds.length; i++) {
        if (String(existingIds[i][0] || '').trim() === eventId) {
          return false;
        }
      }
    }

    const row = [
      eventId,
      clientId,
      campaignId,
      provider,
      msgId,
      eventType,
      eventDate,
      recipient,
      smtpCode,
      bounceType,
      reason
    ];

    const targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 7).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.getRange(targetRow, 9).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, EMAIL_EVENTS_HEADERS.length).setValues([row]);
    if (!alreadyHeld) {
      SpreadsheetApp.flush();
    }
    return true;
  } finally {
    if (!alreadyHeld) {
      try { lock.releaseLock(); } catch (eUnlock) {}
    }
  }
}

/**
 * Installs an hourly time-driven trigger for syncEmailDeliverabilityEvents()
 * without creating duplicate triggers.
 */
function installDeliverabilitySyncTrigger() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const triggers = ScriptApp.getProjectTriggers();
  let exists = false;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'syncEmailDeliverabilityEvents') {
      exists = true;
      break;
    }
  }

  if (!exists) {
    ScriptApp.newTrigger('syncEmailDeliverabilityEvents')
      .timeBased()
      .everyHours(1)
      .create();
  }

  const msg = exists
    ? 'Hourly Email Deliverability sync trigger is already active.'
    : 'Hourly Email Deliverability sync trigger installed! Events will sync automatically every hour.';

  if (ui) ui.alert('Deliverability Sync Trigger', msg, ui.ButtonSet.OK);
  else Logger.log(msg);

  return { success: true, alreadyExists: exists, message: msg };
}

/**
 * Headless trigger toggle for Growth Signal Automation Monitor (installs or removes
 * hourly syncEmailDeliverabilityEvents trigger without calling getUi()).
 */
function toggleDeliverabilityHourlyTrigger(enabled) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }

  const wantEnabled = Boolean(enabled);
  const triggers = ScriptApp.getProjectTriggers();
  let foundCount = 0;

  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'syncEmailDeliverabilityEvents') {
      foundCount++;
      if (!wantEnabled) {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
  }

  if (wantEnabled && foundCount === 0) {
    ScriptApp.newTrigger('syncEmailDeliverabilityEvents')
      .timeBased()
      .everyHours(1)
      .create();
  }

  return {
    success: true,
    hourlySyncActive: wantEnabled,
    message: wantEnabled
      ? (foundCount > 0 ? 'Hourly Deliverability Sync trigger is already active.' : 'Hourly Deliverability Sync trigger enabled.')
      : 'Hourly Deliverability Sync trigger disabled.'
  };
}

/**
 * Menu & Time-Trigger Entry Point (syncs all active non-archived clients;
 * shows summary dialog when run interactively from menu).
 */
function syncEmailDeliverabilityEvents() {
  return runEmailDeliverabilitySync_(false, null);
}

/**
 * Silent Sidebar Entry Point (never blocks ControlPanel.html with a modal ui.alert).
 */
function syncEmailDeliverabilityFromSidebar(clientFilter, campaignFilter) {
  const ss = getDeliverabilitySpreadsheet_();
  let resolvedClient = (clientFilter !== undefined && clientFilter !== null) ? String(clientFilter).trim() : '';
  let resolvedCamp = (campaignFilter !== undefined && campaignFilter !== null) ? String(campaignFilter).trim() : '';

  if (clientFilter === undefined && campaignFilter === undefined) {
    resolvedCamp = (typeof getStudioActiveCampaignId_ === 'function') ? getStudioActiveCampaignId_() : '';
    if (resolvedCamp && typeof resolveCampaignClientName_ === 'function') {
      try {
        resolvedClient = resolveCampaignClientName_(resolvedCamp, '', ss, {
          throwOnUnresolved: true,
          throwOnMismatch: true
        });
      } catch (ownErr) {
        return {
          success: false,
          hasWarnings: true,
          message: String(ownErr && ownErr.message ? ownErr.message : ownErr)
        };
      }
    }
  }

  if (resolvedClient && resolvedClient !== 'All Clients' &&
      typeof isCampaignClientInactive_ === 'function' &&
      isCampaignClientInactive_(ss, resolvedClient)) {
    return {
      success: false,
      hasWarnings: true,
      message: 'Client "' + resolvedClient + '" is marked Inactive in Lists & Settings. Reactivate the client to sync live mailbox events.'
    };
  }

  return runEmailDeliverabilitySync_(true, {
    clientFilter: resolvedClient || 'All Clients',
    campaignFilter: resolvedCamp || 'All Campaigns'
  });
}

/**
 * MASTER INGESTION RUNNER
 * Phase 1: Claims short lease under brief ScriptLock (immediately released).
 * Phase 2: Performs all Gmail, Client Relay, and Microsoft 365 polling OUTSIDE ScriptLock
 *          using bounded timeoutSeconds, pagination, and a 250s runtime budget.
 * Phase 3: Re-acquires ScriptLock ONLY for deduplicated shared sheet writes, cursor updates,
 *          dashboard upgrade/refresh, flush, and release.
 */
function runEmailDeliverabilitySync_(silentMode, options) {
  let ui = null;
  if (!silentMode) {
    try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  }

  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) return { success: false, message: 'No active spreadsheet found.' };

  // PHASE 1: Acquire lightweight sync lease under sub-second ScriptLock
  const lease = acquireDeliverabilitySyncLease_();
  if (!lease.acquired) {
    const busyMsg = (lease.reason === 'lock_busy')
      ? 'Another spreadsheet write operation is currently running. Please retry deliverability sync in a moment.'
      : 'Another deliverability sync is currently running. Please wait a moment.';
    if (ui) ui.alert(busyMsg);
    return { success: false, message: busyMsg };
  }

  try {
    const opts = options || {};
    const rawClientFilter = String(opts.clientFilter || '').trim();
    const rawCampFilter = String(opts.campaignFilter || '').trim();
    const filterByClient = Boolean(rawClientFilter && rawClientFilter !== 'All Clients' && rawClientFilter !== '__ALL__');
    const filterByCamp = Boolean(rawCampFilter && rawCampFilter !== 'All Campaigns' && rawCampFilter !== '__NEW_CAMPAIGN__' && rawCampFilter !== '__ALL__');

    const inactiveClientsMap = {};
    if (!filterByClient) {
      getDeliverabilityInactiveClients_(ss).forEach(function(cName) {
        const low = String(cName || '').trim().toLowerCase();
        if (low) inactiveClientsMap[low] = true;
      });
    }

    const scopeOpts = {
      rawClientFilter: rawClientFilter || 'All Clients',
      rawCampFilter: rawCampFilter || 'All Campaigns',
      filterByClient: filterByClient,
      filterByCamp: filterByCamp,
      inactiveClientsMap: inactiveClientsMap
    };

    // Initialize or upgrade deliverability sheets under short lock
    const existingEventsSheet = ss.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
    const needsEventsInit = !existingEventsSheet || existingEventsSheet.getLastRow() === 0;
    const needsDashInit = !ss.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
    if (needsEventsInit || needsDashInit) {
      const initLock = LockService.getScriptLock();
      const initAlreadyHeld = initLock.hasLock();
      if (!initAlreadyHeld && !initLock.tryLock(10000)) {
        const initBusyMsg = 'Could not acquire lock to initialize deliverability tabs. Please retry.';
        if (ui) ui.alert(initBusyMsg);
        return { success: false, message: initBusyMsg };
      }
      try {
        if (needsEventsInit) setupEmailEventsTab_(ss);
        if (needsDashInit) setupEmailDeliverabilityDashboardTab_(ss);
        SpreadsheetApp.flush();
      } finally {
        if (!initAlreadyHeld) {
          try { initLock.releaseLock(); } catch (eInitUnlock) {}
        }
      }
    }

    // PHASE 2 (OUTSIDE ScriptLock): Read snapshot & run all external mailbox network polling
    const eventsSheet = ss.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
    const existingEventIds = {};
    const sentEvents = [];
    const bouncedByMsgId = {};
    const bouncedByCampRecip = {};
    const deliveredByMsgId = {};
    const deliveredByRecipient = {};
    const assumedDeliveredIdByMsgKey = {};
    const hardBounceMap = {};
    const optOutMap = {};
    const seqEventsMap = {};
    const newlyActionReplies = [];
    const seenNotifyReplyKeys = {};

    function recordSeqState(clientId, campId, recip, type, evDate, replyInfo) {
      const cLow = String(clientId || '').trim().toLowerCase();
      const cidLow = String(campId || '').trim().toLowerCase();
      const rLow = String(recip || '').trim().toLowerCase();
      if (!cLow || !cidLow || !rLow) return;
      const k = cLow + '::' + cidLow + '::' + rLow;
      if (!seqEventsMap[k]) seqEventsMap[k] = { hasSent: false, sentDate: null, reply: null };
      if (type === 'Sent') {
        seqEventsMap[k].hasSent = true;
        if (evDate instanceof Date && !isNaN(evDate.getTime())) {
          if (!seqEventsMap[k].sentDate || evDate < seqEventsMap[k].sentDate) {
            seqEventsMap[k].sentDate = evDate;
          }
        }
      } else if (type === 'Replied' && replyInfo) {
        const cur = seqEventsMap[k].reply;
        if (!cur ||
            (replyInfo.stopPermanently && !cur.stopPermanently) ||
            (replyInfo.stopPermanently === cur.stopPermanently && evDate >= (cur.eventDate || 0))) {
          seqEventsMap[k].reply = Object.assign({}, replyInfo, { eventDate: evDate || new Date() });
        }
      }
    }

    const lastEventRow = eventsSheet ? eventsSheet.getLastRow() : 0;
    if (lastEventRow > 1) {
      const existingData = eventsSheet.getRange(2, 1, lastEventRow - 1, EMAIL_EVENTS_HEADERS.length).getValues();
      for (let i = 0; i < existingData.length; i++) {
        const row = existingData[i];
        const eId = String(row[0] || '').trim();
        const clientId = String(row[1] || '').trim();
        const campId = String(row[2] || '').trim();
        const prov = String(row[3] || '').trim();
        const msgId = String(row[4] || '').trim();
        const eType = String(row[5] || '').trim();
        const eDate = row[6];
        const recip = String(row[7] || '').trim().toLowerCase();
        const smtpCode = String(row[8] || '').trim();
        const bounceType = String(row[9] || '').trim().toLowerCase();
        const reason = String(row[10] || '').trim();

        if (eId) existingEventIds[eId] = true;

        const clientLow = clientId.toLowerCase();
        const recipKey = (clientId + '::' + recip).toLowerCase();
        const campRecipKey = (clientId + '::' + campId + '::' + recip).toLowerCase();
        const inClientScope = filterByClient
          ? (clientLow === rawClientFilter.toLowerCase())
          : !inactiveClientsMap[clientLow];
        const inCampScope = !filterByCamp || campId.toLowerCase() === rawCampFilter.toLowerCase();

        if (eType === 'Sent') {
          const sentDt = (eDate instanceof Date) ? eDate : new Date(eDate);
          sentEvents.push({
            client_id: clientId,
            campaign_id: campId,
            provider: prov,
            provider_message_id: msgId,
            event_date: sentDt,
            recipient: recip
          });
          if (inClientScope && inCampScope && !isPilotDeliverabilityEvent_(eId, clientId, campId)) {
            recordSeqState(clientId, campId, recip, 'Sent', sentDt, null);
          }
        } else if (eType === 'Bounced') {
          if (msgId) indexDeliverabilityMsgId_(bouncedByMsgId, msgId, true);
          if (recip) bouncedByCampRecip[campRecipKey] = true;

          if (bounceType === 'hard' && recip && !isPilotDeliverabilityEvent_(eId, clientId, campId)) {
            if (inClientScope && inCampScope) {
              hardBounceMap[clientLow + '::' + recip] = {
                email: recip,
                clientId: clientId,
                smtpCode: smtpCode || '550',
                reason: 'Hard Bounce (' + (smtpCode || '550') + '): ' + (reason || 'Mail delivery failed')
              };
            }
          }
        } else if (eType === 'Replied') {
          if (recip && !isPilotDeliverabilityEvent_(eId, clientId, campId)) {
            const repDate = (eDate instanceof Date) ? eDate : new Date(eDate);
            if (inClientScope && inCampScope) {
              const cls = classifyReplyForSequence_(reason, '', repDate, ss);
              recordSeqState(clientId, campId, recip, 'Replied', repDate, cls);
              if (cls.isOptOut || reason.toLowerCase().indexOf('opt-out/unsubscribe detected') >= 0) {
                optOutMap[clientLow + '::' + recip] = {
                  email: recip,
                  clientId: clientId,
                  keyword: cls.optOutKeyword || 'unsubscribe',
                  reason: 'Opt-Out Reply: ' + (reason || 'Unsubscribe requested')
                };
              }
            }
          }
        } else if (eType === 'Delivered') {
          if (msgId) indexDeliverabilityMsgId_(deliveredByMsgId, msgId, true);
          if (recip) deliveredByRecipient[recipKey] = true;
          if (eId && reason.indexOf('No DSN bounce received') >= 0) {
            const msgKey = (clientId + '::' + (normalizeDeliverabilityMsgIdKey_(msgId) || recip)).toLowerCase();
            assumedDeliveredIdByMsgKey[msgKey] = eId;
          }
        }
      }
    }

    const scopedSentEvents = sentEvents.filter(function(s) {
      if (filterByClient && String(s.client_id || '').toLowerCase() !== rawClientFilter.toLowerCase()) return false;
      if (filterByCamp && String(s.campaign_id || '').toLowerCase() !== rawCampFilter.toLowerCase()) return false;
      if (!filterByClient && inactiveClientsMap[String(s.client_id || '').toLowerCase()]) return false;
      return true;
    });

    const queueInfo = readQueueTrackingContext_(ss);
    const mailboxTargets = collectActiveMailboxTargets_(ss, scopedSentEvents, queueInfo, scopeOpts);
    const stagedEvents = [];
    const assumedEventIdsToDelete = {};
    const pendingCursorUpdates = {};
    const clientNotes = [];
    const msTokenCache = {};
    let detectedAuthUrl = '';
    const pollDeadlineMs = Date.now() + DELIVERABILITY_MAX_POLL_RUNTIME_MS;

    function stageNewEvent(evt) {
      const eType = normalizeDeliverabilityEventType_(evt.event_type);
      const prov = normalizeDeliverabilityProvider_(evt.provider);
      const recip = String(evt.recipient || '').trim().toLowerCase();
      const msgId = String(evt.provider_message_id || '').trim();
      const clientId = String(evt.client_id || '').trim() || 'Unresolved';
      const clientLow = clientId.toLowerCase();
      const campId = String(evt.campaign_id || '').trim();
      const eDate = (evt.event_date instanceof Date && !isNaN(evt.event_date.getTime()))
        ? evt.event_date
        : new Date();
      const smtpCode = String(evt.smtp_code || (eType === 'Bounced' ? 'UNKNOWN' : (eType === 'Sent' || eType === 'Delivered' ? '250 2.0.0' : ''))).trim();
      const bounceType = eType === 'Bounced'
        ? (String(evt.bounce_type || '').toLowerCase() === 'hard' ? 'Hard' : 'Soft')
        : '';
      const reason = String(evt.reason || '').trim().slice(0, 500);

      const normMsgIdLow = normalizeDeliverabilityMsgIdKey_(msgId);
      const recipKey = (clientId + '::' + recip).toLowerCase();
      const campRecipKey = (clientId + '::' + campId + '::' + recip).toLowerCase();

      if (eType === 'Delivered') {
        if ((msgId && lookupDeliverabilityByMsgId_(deliveredByMsgId, msgId)) ||
            (!msgId && recip && deliveredByRecipient[recipKey])) {
          return false;
        }
      }

      const eId = String(evt.event_id || '').trim() ||
        buildEmailEventId_(eType, msgId || (campId + ':' + recip), recip, evt.fallbackSeed || '');

      if (existingEventIds[eId]) return false;
      existingEventIds[eId] = true;

      stagedEvents.push({
        eId: eId,
        clientId: clientId,
        campId: campId,
        prov: prov,
        msgId: msgId,
        normMsgIdLow: normMsgIdLow,
        eType: eType,
        eDate: eDate,
        recip: recip,
        recipKey: recipKey,
        campRecipKey: campRecipKey,
        smtpCode: smtpCode,
        bounceType: bounceType,
        reason: reason,
        row: [
          eId,
          clientId,
          campId,
          prov,
          msgId,
          eType,
          eDate,
          recip,
          smtpCode,
          bounceType,
          reason
        ]
      });

      if (eType === 'Sent') {
        scopedSentEvents.push({
          client_id: clientId,
          campaign_id: campId,
          provider: prov,
          provider_message_id: msgId,
          event_date: eDate,
          recipient: recip
        });
        if (!isPilotDeliverabilityEvent_(eId, clientId, campId)) {
          recordSeqState(clientId, campId, recip, 'Sent', eDate, null);
        }
      } else if (eType === 'Delivered') {
        if (msgId) indexDeliverabilityMsgId_(deliveredByMsgId, msgId, true);
        if (recip) deliveredByRecipient[recipKey] = true;
      } else if (eType === 'Bounced') {
        if (msgId) indexDeliverabilityMsgId_(bouncedByMsgId, msgId, true);
        if (recip) bouncedByCampRecip[campRecipKey] = true;
        if (bounceType === 'Hard' && recip && !isPilotDeliverabilityEvent_(eId, clientId, campId)) {
          hardBounceMap[clientLow + '::' + recip] = {
            email: recip,
            clientId: clientId,
            smtpCode: smtpCode || '550',
            reason: 'Hard Bounce (' + (smtpCode || '550') + '): ' + reason
          };
        }
        const msgKey = (clientId + '::' + (normMsgIdLow || recip)).toLowerCase();
        if (assumedDeliveredIdByMsgKey[msgKey]) {
          assumedEventIdsToDelete[assumedDeliveredIdByMsgKey[msgKey]] = true;
        }
      } else if (eType === 'Replied') {
        if (recip && !isPilotDeliverabilityEvent_(eId, clientId, campId)) {
          const repCls = evt.replyClass || classifyReplyForSequence_(reason, evt.replySnippet || '', eDate, ss);
          recordSeqState(clientId, campId, recip, 'Replied', eDate, repCls);
          if (repCls.isOptOut || evt.isOptOut) {
            optOutMap[clientLow + '::' + recip] = {
              email: recip,
              clientId: clientId,
              keyword: repCls.optOutKeyword || evt.optOutKeyword || 'unsubscribe',
              reason: 'Opt-Out Reply (' + (repCls.optOutKeyword || evt.optOutKeyword || 'unsubscribe') + '): ' + reason
            };
          } else if (repCls.notifyUser && !seenNotifyReplyKeys[campRecipKey]) {
            seenNotifyReplyKeys[campRecipKey] = true;
            newlyActionReplies.push({
              clientName: clientId,
              campaignId: campId,
              recipient: recip,
              seqStatus: repCls.seqStatus,
              snippet: evt.replySnippet || repCls.snippet || reason
            });
          }
        }
      }
      return true;
    }

    // Poll each isolated client mailbox target outside ScriptLock
    for (let tIdx = 0; tIdx < mailboxTargets.length; tIdx++) {
      if (Date.now() > pollDeadlineMs - 15000) {
        const remainingTargets = mailboxTargets.length - tIdx;
        clientNotes.push(
          'Paused near sync time cap; ' + remainingTargets + ' remaining mailbox target(s) deferred to next sync.'
        );
        break;
      }

      const target = mailboxTargets[tIdx];
      try {
        if (target.provider === 'Microsoft 365') {
          syncMicrosoft365MailboxEvents_(
            target,
            scopedSentEvents,
            queueInfo,
            msTokenCache,
            stageNewEvent,
            ss,
            scopeOpts,
            pollDeadlineMs
          );
        } else {
          syncGmailMailboxEvents_(
            target,
            scopedSentEvents,
            queueInfo,
            stageNewEvent,
            ss,
            scopeOpts,
            pollDeadlineMs,
            pendingCursorUpdates,
            clientNotes
          );
        }
      } catch (clientErr) {
        Logger.log('[Deliverability Sync] Skipped ' + target.clientName + ' (' + target.provider + '): ' + clientErr.message);
        clientNotes.push(target.clientName + ' (' + target.provider + '): ' + clientErr.message);
        if (!detectedAuthUrl && clientErr.authUrl) {
          detectedAuthUrl = clientErr.authUrl;
        }
      }
    }

    // Apply 4-hour no-bounce delivery confirmation for scoped Sent messages without Delivered/Bounced
    const graceCutoffMs = Date.now() - (DELIVERABILITY_DELIVERY_GRACE_HOURS * 60 * 60 * 1000);
    for (let i = 0; i < scopedSentEvents.length; i++) {
      const s = scopedSentEvents[i];
      if (!s.event_date || s.event_date.getTime() > graceCutoffMs) continue;
      if (filterByClient && String(s.client_id || '').toLowerCase() !== rawClientFilter.toLowerCase()) continue;
      if (filterByCamp && String(s.campaign_id || '').toLowerCase() !== rawCampFilter.toLowerCase()) continue;

      const msgId = String(s.provider_message_id || '').trim();
      const recipKey = (s.client_id + '::' + s.recipient).toLowerCase();
      const campRecipKey = (s.client_id + '::' + s.campaign_id + '::' + s.recipient).toLowerCase();

      if (bouncedByCampRecip[campRecipKey]) continue;
      if (msgId) {
        if (lookupDeliverabilityByMsgId_(bouncedByMsgId, msgId) ||
            lookupDeliverabilityByMsgId_(deliveredByMsgId, msgId)) continue;
      } else {
        if (deliveredByRecipient[recipKey]) continue;
      }

      stageNewEvent({
        client_id: s.client_id,
        campaign_id: s.campaign_id,
        provider: s.provider,
        provider_message_id: s.provider_message_id,
        event_type: 'Delivered',
        event_date: new Date(s.event_date.getTime() + 60000),
        recipient: s.recipient,
        smtp_code: '250 2.0.0',
        reason: 'No DSN bounce received within ' + DELIVERABILITY_DELIVERY_GRACE_HOURS + 'h window'
      });
    }

    // PHASE 3 (SHORT ScriptLock): Re-verify against fresh EmailEvents, commit shared sheet writes, flush, release
    let addedCount = 0;
    let promotedCount = 0;
    let autoSuppressedBounces = 0;
    let autoSuppressedOptOuts = 0;
    let totalAutoSuppressed = 0;
    let totalQueueSuppressedUpdated = 0;

    const writeLock = LockService.getScriptLock();
    const writeAlreadyHeld = writeLock.hasLock();
    if (!writeAlreadyHeld && !writeLock.tryLock(15000)) {
      throw new Error('Could not acquire ScriptLock to commit deliverability events after polling. Please retry.');
    }

    try {
      const writeEventsSheet = setupEmailEventsTab_(ss);

      // Re-read EmailEvents fresh inside lock to prevent duplicates from concurrent inline Sent writes
      const freshEventIds = {};
      const freshBouncedByMsgId = {};
      const freshBouncedByCampRecip = {};
      const freshDeliveredByMsgId = {};
      const freshDeliveredByRecipient = {};
      const freshRowByEventId = {};
      const freshAssumedIdByMsgKey = {};

      const freshLastRow = writeEventsSheet.getLastRow();
      if (freshLastRow > 1) {
        const freshData = writeEventsSheet.getRange(2, 1, freshLastRow - 1, EMAIL_EVENTS_HEADERS.length).getValues();
        for (let i = 0; i < freshData.length; i++) {
          const r = freshData[i];
          const eId = String(r[0] || '').trim();
          const clientId = String(r[1] || '').trim();
          const campId = String(r[2] || '').trim();
          const msgId = String(r[4] || '').trim();
          const eType = String(r[5] || '').trim();
          const recip = String(r[7] || '').trim().toLowerCase();
          const reason = String(r[10] || '').trim();

          if (eId) {
            freshEventIds[eId] = true;
            freshRowByEventId[eId] = i + 2;
          }
          const recipKey = (clientId + '::' + recip).toLowerCase();
          const campRecipKey = (clientId + '::' + campId + '::' + recip).toLowerCase();

          if (eType === 'Bounced') {
            if (msgId) indexDeliverabilityMsgId_(freshBouncedByMsgId, msgId, true);
            if (recip) freshBouncedByCampRecip[campRecipKey] = true;
          } else if (eType === 'Delivered') {
            if (msgId) indexDeliverabilityMsgId_(freshDeliveredByMsgId, msgId, true);
            if (recip) freshDeliveredByRecipient[recipKey] = true;
            if (eId && reason.indexOf('No DSN bounce received') >= 0) {
              freshAssumedIdByMsgKey[(clientId + '::' + (normalizeDeliverabilityMsgIdKey_(msgId) || recip)).toLowerCase()] = eId;
            }
          }
        }
      }

      const rowsToWrite = [];
      stagedEvents.forEach(function(ev) {
        if (freshEventIds[ev.eId]) return;
        if (ev.eType === 'Delivered') {
          if (freshBouncedByCampRecip[ev.campRecipKey]) return;
          if (ev.msgId) {
            if (lookupDeliverabilityByMsgId_(freshBouncedByMsgId, ev.msgId) ||
                lookupDeliverabilityByMsgId_(freshDeliveredByMsgId, ev.msgId)) return;
          } else if (ev.recip && freshDeliveredByRecipient[ev.recipKey]) {
            return;
          }
          if (ev.msgId) indexDeliverabilityMsgId_(freshDeliveredByMsgId, ev.msgId, true);
          if (ev.recip) freshDeliveredByRecipient[ev.recipKey] = true;
        } else if (ev.eType === 'Bounced') {
          const mKey = (ev.clientId + '::' + (ev.normMsgIdLow || ev.recip)).toLowerCase();
          if (freshAssumedIdByMsgKey[mKey]) {
            assumedEventIdsToDelete[freshAssumedIdByMsgKey[mKey]] = true;
          }
        }
        freshEventIds[ev.eId] = true;
        rowsToWrite.push(ev.row);
      });

      // Delete superseded assumed Delivered rows bottom-up using fresh row indices
      const rowsToDelete = [];
      Object.keys(assumedEventIdsToDelete).forEach(function(eId) {
        if (freshRowByEventId[eId]) {
          rowsToDelete.push(freshRowByEventId[eId]);
        }
      });
      rowsToDelete.sort(function(a, b) { return b - a; });
      rowsToDelete.forEach(function(rNum) {
        writeEventsSheet.deleteRow(rNum);
      });

      // Batch append deduplicated new events
      if (rowsToWrite.length > 0) {
        const insertAt = writeEventsSheet.getLastRow() + 1;
        writeEventsSheet.getRange(insertAt, 7, rowsToWrite.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
        writeEventsSheet.getRange(insertAt, 9, rowsToWrite.length, 1).setNumberFormat('@');
        writeEventsSheet.getRange(insertAt, 1, rowsToWrite.length, EMAIL_EVENTS_HEADERS.length).setValues(rowsToWrite);
        addedCount = rowsToWrite.length;
      }

      // Commit staged draft promotions in Prospect Review Queue
      const promoResult = commitQueuedDraftPromotions_(ss, queueInfo);
      promotedCount = (promoResult && typeof promoResult === 'object') ? promoResult.count : Number(promoResult) || 0;
      const newlyArmedSends = (promoResult && Array.isArray(promoResult.newlyArmed)) ? promoResult.newlyArmed : [];

      // Auto-suppress Hard-bounced emails & Opt-Out/Unsubscribe replies into 6-column Lists & Settings
      autoSuppressedBounces = autoSuppressHardBounces_(ss, hardBounceMap);
      autoSuppressedOptOuts = autoSuppressOptOutReplies_(ss, optOutMap);
      totalAutoSuppressed = autoSuppressedBounces + autoSuppressedOptOuts;

      const queueBouncesUpdated = syncQueueWithHardBounceSuppressions_(ss, hardBounceMap);
      const queueOptOutsUpdated = syncQueueWithOptOutSuppressions_(ss, optOutMap);
      totalQueueSuppressedUpdated = queueBouncesUpdated + queueOptOutsUpdated;

      // Sync Sequence Step / Status / Next Follow-Up Due / Reply Note (AY:BB)
      const sequenceUpdatedCount = syncQueueWithSequenceUpdates_(ss, seqEventsMap);

      if ((promotedCount > 0 || totalQueueSuppressedUpdated > 0) &&
          typeof updateDashboardForActiveCampaign === 'function' &&
          typeof getStudioActiveCampaignId_ === 'function') {
        try {
          const activeId = getStudioActiveCampaignId_();
          if (activeId) {
            updateDashboardForActiveCampaign(activeId);
          }
        } catch (dashErr) {
          Logger.log('Dashboard refresh after sync notice: ' + dashErr.message);
        }
      }

      refreshDeliverabilityFilterDropdowns_(ss);
      SpreadsheetApp.flush();

      // Persist or clear mailbox resume cursors atomically after sheet commit + flush
      commitDeliverabilityPollCursorUpdates_(pendingCursorUpdates);

      // Save armed list outside block scope for post-lock digest email
      var _postLockArmedSends = newlyArmedSends;
      var _postLockSeqUpdated = sequenceUpdatedCount;
    } finally {
      if (!writeAlreadyHeld) {
        try { writeLock.releaseLock(); } catch (eWriteUnlock) {}
      }
    }

    // Send at most 1 neutral notification digest per client outside ScriptLock
    sendSequenceNotificationDigest_(ss, _postLockArmedSends || [], newlyActionReplies);

    const scopeLabel = (filterByClient || filterByCamp)
      ? (' [' + scopeOpts.rawClientFilter + ' | ' + scopeOpts.rawCampFilter + ']')
      : '';

    const summary = 'Synced ' + addedCount + ' new event(s) across ' +
      mailboxTargets.length + ' mailbox target(s)' + scopeLabel + '.' +
      (promotedCount > 0 ? ('\nPromoted ' + promotedCount + ' sent draft(s) in Prospect Review Queue.') : '') +
      (_postLockSeqUpdated > 0 ? ('\nUpdated ' + _postLockSeqUpdated + ' sequence status row(s) in Prospect Review Queue (AY:BB).') : '') +
      (newlyActionReplies.length > 0 ? ('\n' + newlyActionReplies.length + ' human reply(ies) stopped & flagged for review.') : '') +
      (autoSuppressedBounces > 0 ? ('\nAuto-suppressed ' + autoSuppressedBounces + ' hard-bounced email(s) in Lists & Settings.') : '') +
      (autoSuppressedOptOuts > 0 ? ('\nAuto-suppressed ' + autoSuppressedOptOuts + ' opt-out/unsubscribe email(s) in Lists & Settings.') : '') +
      (totalQueueSuppressedUpdated > 0 ? ('\nMarked ' + totalQueueSuppressedUpdated + ' suppressed row(s) in Prospect Review Queue.') : '') +
      (clientNotes.length > 0 ? ('\nNotes: ' + clientNotes.join(' | ')) : '');

    logDeliverabilityExecutionEvent_(
      ss,
      scopeOpts.rawCampFilter || 'ALL',
      'DELIVERABILITY_SYNC_COMPLETE',
      scopeOpts.rawClientFilter || 'All Clients',
      clientNotes.length > 0 ? 'WARN' : 'SUCCESS',
      summary.replace(/\n/g, ' ')
    );

    if (ui) ui.alert('Email Deliverability Sync Complete', summary, ui.ButtonSet.OK);
    else Logger.log(summary);

    return {
      success: clientNotes.length === 0 || addedCount > 0 || totalAutoSuppressed > 0 || totalQueueSuppressedUpdated > 0,
      hasWarnings: clientNotes.length > 0,
      addedCount: addedCount,
      promotedCount: promotedCount,
      sequenceUpdatedCount: _postLockSeqUpdated || 0,
      actionRepliesCount: newlyActionReplies.length,
      autoSuppressedCount: totalAutoSuppressed,
      autoSuppressedBounces: autoSuppressedBounces,
      autoSuppressedOptOuts: autoSuppressedOptOuts,
      queueSuppressedUpdated: totalQueueSuppressedUpdated,
      targetsChecked: mailboxTargets.length,
      clientFilter: scopeOpts.rawClientFilter,
      campaignFilter: scopeOpts.rawCampFilter,
      authUrl: detectedAuthUrl,
      notes: clientNotes,
      message: summary
    };
  } finally {
    releaseDeliverabilitySyncLease_(lease.ownerId);
  }
}

/**
 * Helper: Finds a queue match for recipient restricted to allowedCampaignIds map.
 */
function findQueueItemForRecipientAndCampaigns_(queueInfo, recipient, allowedCampaignIds) {
  if (!queueInfo || !recipient) return null;
  const recipLow = String(recipient).trim().toLowerCase();
  const list = (queueInfo.byRecipientList && queueInfo.byRecipientList[recipLow]) || [];
  for (let i = list.length - 1; i >= 0; i--) {
    const it = list[i];
    if (!allowedCampaignIds || allowedCampaignIds[it.campaignId]) {
      return it;
    }
  }
  const single = queueInfo.byRecipient ? queueInfo.byRecipient[recipLow] : null;
  if (single && (!allowedCampaignIds || allowedCampaignIds[single.campaignId])) {
    return single;
  }
  return null;
}

/**
 * Reads Prospect Review Queue rows for draft promotion & campaign attribution.
 */
function readQueueTrackingContext_(ss) {
  const ctx = {
    sheet: null,
    cols: {},
    draftRows: [],
    byMsgId: {},
    byRecipient: {},
    byRecipientList: {},
    pendingPromotions: [],
    promotedCount: 0
  };

  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() < 2) return ctx;

  ctx.sheet = qSheet;
  const headers = qSheet.getRange(1, 1, 1, qSheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  function findCol(names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx >= 0) return idx;
    }
    return -1;
  }

  ctx.cols = {
    campId: findCol(['Campaign ID']),
    email: findCol(['Business Email']),
    sendStatus: findCol(['Send Status']),
    sentAt: findCol(['Sent At']),
    dispatchMode: findCol(['Dispatch Mode']),
    msgId: findCol(['Thread / Message ID', 'Message ID'])
  };

  if (ctx.cols.campId < 0 || ctx.cols.email < 0) return ctx;

  const data = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, qSheet.getLastColumn()).getValues();
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const campId = String(row[ctx.cols.campId] || '').trim();
    const email = String(row[ctx.cols.email] || '').trim().toLowerCase();
    const sendStatus = ctx.cols.sendStatus >= 0 ? String(row[ctx.cols.sendStatus] || '').trim() : '';
    const dispatchMode = ctx.cols.dispatchMode >= 0 ? String(row[ctx.cols.dispatchMode] || '').trim() : '';
    const msgId = ctx.cols.msgId >= 0 ? String(row[ctx.cols.msgId] || '').trim() : '';

    if (!campId || !email) continue;

    const item = {
      rowIndex: i + 2,
      campaignId: campId,
      email: email,
      sendStatus: sendStatus,
      dispatchMode: dispatchMode,
      msgId: msgId
    };

    const stLow = sendStatus.toLowerCase();
    if ((stLow === 'draft created' || stLow === 'draft created in gmail') && msgId) {
      ctx.draftRows.push(item);
    }
    if (msgId) {
      indexDeliverabilityMsgId_(ctx.byMsgId, msgId, item);
    }
    ctx.byRecipient[email] = item;
    if (!ctx.byRecipientList[email]) ctx.byRecipientList[email] = [];
    ctx.byRecipientList[email].push(item);
  }

  return ctx;
}

/**
 * Discovers unique active (clientName, provider, mailbox) targets from Campaigns,
 * existing Sent events, and tracked Prospect Review Queue rows — filtered by scopeOpts.
 * Fail-closed: targets with unresolved Client / Owner are never routed to Growth Target.
 */
function collectActiveMailboxTargets_(ss, sentEvents, queueInfo, scopeOpts) {
  const targetsMap = {};
  const scope = scopeOpts || {};
  const filterByClient = Boolean(scope.filterByClient);
  const filterByCamp = Boolean(scope.filterByCamp);
  const targetClientLow = String(scope.rawClientFilter || '').trim().toLowerCase();
  const targetCampLow = String(scope.rawCampFilter || '').trim().toLowerCase();
  const inactiveClientsMap = scope.inactiveClientsMap || {};

  function matchesScope(clientName, campaignId) {
    const cLow = String(clientName || '').trim().toLowerCase();
    const cidLow = String(campaignId || '').trim().toLowerCase();
    if (!cLow || cLow === 'unresolved') return false;
    if (filterByClient && cLow !== targetClientLow) return false;
    if (filterByCamp && cidLow !== targetCampLow) return false;
    if (!filterByClient && inactiveClientsMap[cLow]) return false;
    return true;
  }

  function addTarget(clientName, providerRaw, mailbox, campaignId) {
    let resolvedClient = String(clientName || '').trim();
    if ((!resolvedClient || resolvedClient.toLowerCase() === 'unresolved') &&
        campaignId &&
        typeof resolveCampaignClientName_ === 'function') {
      resolvedClient = resolveCampaignClientName_(campaignId, '', ss, { throwOnMismatch: false });
    }
    if (!resolvedClient || resolvedClient.toLowerCase() === 'unresolved') {
      Logger.log('[Deliverability Sync] Skipped target for campaign "' + (campaignId || '') + '": unresolved Client / Owner.');
      return;
    }
    if (!matchesScope(resolvedClient, campaignId)) return;

    const normProv = normalizeDeliverabilityProvider_(providerRaw);
    let cleanBox = String(mailbox || '').trim().toLowerCase();

    // For Microsoft 365 targets without senderEmail in Campaign Config JSON, fall back safely to client-scoped MS_SENDER_EMAIL
    if (!cleanBox && normProv === 'Microsoft 365' && typeof resolveClientScopedSecret_ === 'function') {
      const boxRes = resolveClientScopedSecret_(
        ['MS_SENDER_EMAIL'],
        { campaignId: campaignId || '', clientName: resolvedClient },
        { throwOnMissing: false, spreadsheet: ss }
      );
      if (boxRes && boxRes.key && boxRes.key.indexOf('@') > 0) {
        cleanBox = String(boxRes.key).trim().toLowerCase();
      }
    }

    const key = (resolvedClient + '||' + normProv + '||' + cleanBox).toLowerCase();

    if (!targetsMap[key]) {
      targetsMap[key] = {
        clientName: resolvedClient,
        provider: normProv,
        mailbox: cleanBox,
        campaignIds: {}
      };
    }
    if (campaignId) {
      targetsMap[key].campaignIds[campaignId] = true;
    }
  }

  const campSheet = ss.getSheetByName('Campaigns');
  const campMeta = {};
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    const headers = cData[0].map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
    const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const deptIdx = headers.indexOf('DEPARTMENT') >= 0 ? headers.indexOf('DEPARTMENT') : 2;
    const statusIdx = headers.indexOf('STATUS') >= 0 ? headers.indexOf('STATUS') : 3;
    const provIdx = headers.indexOf('EMAILSENDERPROVIDER') >= 0 ? headers.indexOf('EMAILSENDERPROVIDER') : 21;
    const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON') >= 0 ? headers.indexOf('CAMPAIGNCONFIGJSON') : 26;

    for (let r = 1; r < cData.length; r++) {
      const cid = String(cData[r][idIdx] || '').trim();
      if (!cid) continue;
      let clientName = deptIdx >= 0 ? String(cData[r][deptIdx] || '').trim() : '';
      const status = String(cData[r][statusIdx] || '').trim().toLowerCase();
      const prov = String(cData[r][provIdx] || '').trim();
      let mailbox = '';
      if (jsonIdx >= 0 && cData[r][jsonIdx]) {
        try {
          const parsed = JSON.parse(cData[r][jsonIdx]);
          if (parsed && typeof parsed === 'object') {
            if (!clientName && parsed.department) clientName = String(parsed.department).trim();
            if (parsed.senderEmail) mailbox = String(parsed.senderEmail).trim();
          }
        } catch (e) {}
      }

      campMeta[cid] = { clientName: clientName, provider: prov, mailbox: mailbox };

      const isNonPollingStatus = (
        status === 'paused' ||
        status === 'completed' ||
        status === 'draft' ||
        status === 'archived' ||
        status === 'inactive'
      );
      if (clientName && (filterByCamp || !isNonPollingStatus)) {
        const pLow = prov.toLowerCase();
        if (!prov || pLow.indexOf('gmail') >= 0 || pLow.indexOf('workspace') >= 0 || pLow.indexOf('draft') >= 0 || pLow.indexOf('direct') >= 0 || pLow.indexOf('microsoft') >= 0 || pLow.indexOf('m365') >= 0) {
          addTarget(clientName, prov || 'Gmail', mailbox, cid);
        }
      }
    }
  }

  sentEvents.forEach(function(s) {
    const meta = campMeta[s.campaign_id] || {};
    addTarget(s.client_id || meta.clientName || '', s.provider || meta.provider || 'Gmail', meta.mailbox || '', s.campaign_id);
  });

  (queueInfo.draftRows || []).forEach(function(d) {
    const meta = campMeta[d.campaignId] || {};
    addTarget(meta.clientName || '', d.dispatchMode || meta.provider || 'Gmail', meta.mailbox || '', d.campaignId);
  });

  return Object.keys(targetsMap).map(function(k) { return targetsMap[k]; });
}

/**
 * Helper to build a helpful Gmail authorization error including Google's direct auth URL.
 */
function buildGmailPermissionError_(rawErrMsg) {
  let authUrl = '';
  try {
    if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getAuthorizationInfo === 'function') {
      const authInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, ['https://mail.google.com/']);
      if (authInfo && authInfo.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
        authUrl = authInfo.getAuthorizationUrl() || '';
      }
    }
  } catch (e) {}

  const err = new Error(
    'Gmail read permission (https://mail.google.com/) is not granted yet. ' +
    'Open Extensions > Apps Script > Code.gs, choose "authorizeStudioPermissions" in the Run dropdown, click Run, and check "Select all" on Google\'s permission screen.' +
    (authUrl ? (' Direct auth link: ' + authUrl) : '') +
    (rawErrMsg ? (' [' + rawErrMsg + ']') : '')
  );
  if (authUrl) err.authUrl = authUrl;
  return err;
}

/**
 * Polls Gmail events (Local Agency GmailApp OR External Client GmailRelay.gs v2.4+).
 * Runs completely OUTSIDE ScriptLock; paginates all search results, enforces pollDeadlineMs,
 * and stages cursor updates + draft promotions for Phase 3 atomic commit.
 */
function syncGmailMailboxEvents_(target, sentEvents, queueInfo, stageNewEvent, ss, scopeOpts, pollDeadlineMs, pendingCursorUpdates, clientNotes) {
  const clientName = String((target && target.clientName) || '').trim();
  if (!clientName) {
    throw new Error('Cannot poll Gmail events: Client / Owner is unresolved.');
  }

  const cursorStore = pendingCursorUpdates || {};
  const notesList = Array.isArray(clientNotes) ? clientNotes : [];
  const cursorKey = buildDeliverabilityPollCursorKey_(clientName, 'Gmail');
  const scopeKey = buildDeliverabilityScopeKey_(target, scopeOpts);
  const localPollDeadlineMs = pollDeadlineMs
    ? (pollDeadlineMs - 15000)
    : (Date.now() + DELIVERABILITY_MAX_POLL_RUNTIME_MS - 15000);

  const isLocal = isDeliverabilityLocalClient_(clientName);
  const filterByCamp = Boolean(scopeOpts && scopeOpts.filterByCamp);
  const clientSent = sentEvents.filter(function(s) {
    return s.client_id.toLowerCase() === clientName.toLowerCase() &&
      s.provider === 'Gmail' &&
      (!filterByCamp || target.campaignIds[s.campaign_id]);
  });
  const trackedRecipients = {};
  const sentByMsgId = {};
  const sentByRecipient = {};

  clientSent.forEach(function(s) {
    if (s.recipient) {
      trackedRecipients[s.recipient] = true;
      if (!sentByRecipient[s.recipient] || s.event_date > sentByRecipient[s.recipient].event_date) {
        sentByRecipient[s.recipient] = s;
      }
    }
    if (s.provider_message_id) {
      indexDeliverabilityMsgId_(sentByMsgId, s.provider_message_id, s);
    }
  });

  const clientDrafts = (queueInfo.draftRows || []).filter(function(d) {
    return target.campaignIds[d.campaignId] && normalizeDeliverabilityProvider_(d.dispatchMode || 'Gmail') === 'Gmail';
  });

  if (isLocal) {
    try {
      if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getAuthorizationInfo === 'function') {
        const authInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, ['https://mail.google.com/']);
        if (authInfo && authInfo.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
          throw buildGmailPermissionError_('AuthorizationStatus.REQUIRED');
        }
      }
    } catch (preErr) {
      if (preErr && (preErr.authUrl || String(preErr.message || '').indexOf('Gmail read permission') >= 0)) {
        throw preErr;
      }
    }

    try {
      const savedCursor = loadDeliverabilityPollCursor_(cursorKey, scopeKey);
      const cursor = savedCursor || normalizeDeliverabilityGmailCursor_(null);
      let searchesPerformed = 0;
      let partial = false;
      let nextCursor = null;

      // 1. Detect manually sent local Gmail drafts
      if (cursor.stage === 'drafts') {
        if (clientDrafts.length > 0 && cursor.draftIndex < clientDrafts.length) {
          const activeDraftIds = {};
          GmailApp.getDrafts().forEach(function(d) {
            activeDraftIds[d.getId()] = true;
          });

          for (let i = cursor.draftIndex; i < clientDrafts.length; i++) {
            const draftItem = clientDrafts[i];
            if (activeDraftIds[draftItem.msgId]) continue;

            if (searchesPerformed > 0 && Date.now() >= localPollDeadlineMs) {
              partial = true;
              nextCursor = {
                stage: 'drafts',
                draftIndex: i,
                bounceStart: 0,
                recipChunkIndex: 0,
                replyStart: 0
              };
              break;
            }

            searchesPerformed++;
            const sentThreads = GmailApp.search('in:sent to:' + draftItem.email + ' newer_than:' + DELIVERABILITY_LOOKBACK_DAYS + 'd', 0, 5);
            if (sentThreads && sentThreads.length > 0) {
              const msgs = sentThreads[0].getMessages();
              let matchedSentMsg = null;
              for (let m = msgs.length - 1; m >= 0; m--) {
                const mTo = String(msgs[m].getTo() || '').toLowerCase();
                const mFrom = extractEmailAddress_(msgs[m].getFrom());
                if (mTo.indexOf(draftItem.email) >= 0 && mFrom.indexOf('mailer-daemon') < 0 && mFrom.indexOf('postmaster') < 0) {
                  matchedSentMsg = msgs[m];
                  break;
                }
              }
              if (!matchedSentMsg) matchedSentMsg = msgs[msgs.length - 1];

              let rfcId = '';
              try { rfcId = matchedSentMsg ? (matchedSentMsg.getHeader('Message-ID') || '') : ''; } catch (e) {}
              const sentMsgId = rfcId || (matchedSentMsg ? matchedSentMsg.getId() : draftItem.msgId);
              const sentAt = matchedSentMsg ? matchedSentMsg.getDate() : new Date();

              promoteQueueDraftToSent_(queueInfo, draftItem, sentMsgId, sentAt);
              stageNewEvent({
                client_id: clientName,
                campaign_id: draftItem.campaignId,
                provider: 'Gmail',
                provider_message_id: sentMsgId,
                event_type: 'Sent',
                event_date: sentAt,
                recipient: draftItem.email,
                smtp_code: '250 2.0.0',
                reason: 'Promoted from Gmail Draft to Sent'
              });
              trackedRecipients[draftItem.email] = true;
              const sentObj = {
                campaign_id: draftItem.campaignId,
                recipient: draftItem.email,
                event_date: sentAt,
                provider_message_id: sentMsgId
              };
              indexDeliverabilityMsgId_(sentByMsgId, sentMsgId, sentObj);
              sentByRecipient[draftItem.email] = sentObj;
            }
          }
        }

        if (!partial) {
          cursor.stage = 'bounces';
          cursor.draftIndex = clientDrafts.length;
          cursor.bounceStart = 0;
        }
      }

      // 2. Paginate Gmail DSN bounce messages
      if (!partial && cursor.stage === 'bounces') {
        const bounceQuery = 'from:(mailer-daemon OR postmaster) newer_than:' + DELIVERABILITY_LOOKBACK_DAYS + 'd';
        let bounceStart = cursor.bounceStart;

        while (true) {
          if (searchesPerformed > 0 && Date.now() >= localPollDeadlineMs) {
            partial = true;
            nextCursor = {
              stage: 'bounces',
              draftIndex: clientDrafts.length,
              bounceStart: bounceStart,
              recipChunkIndex: 0,
              replyStart: 0
            };
            break;
          }

          searchesPerformed++;
          const bounceThreads = GmailApp.search(bounceQuery, bounceStart, DELIVERABILITY_GMAIL_PAGE_SIZE) || [];
          bounceThreads.forEach(function(thread) {
            const msgs = thread.getMessages();
            msgs.forEach(function(msg) {
              try {
                if (msg.isDraft()) return;
              } catch (e) {}

              const msgFromAddr = extractEmailAddress_(msg.getFrom());
              const msgSubj = String(msg.getSubject() || '');
              const msgSubjLow = msgSubj.toLowerCase();
              const isDsnMsg = (
                msgFromAddr.indexOf('mailer-daemon') >= 0 ||
                msgFromAddr.indexOf('postmaster') >= 0 ||
                msgSubjLow.indexOf('delivery status notification') >= 0 ||
                msgSubjLow.indexOf('undeliverable') === 0 ||
                msgSubjLow.indexOf('mail delivery failed') >= 0 ||
                msgSubjLow.indexOf('returned mail') >= 0
              );
              if (!isDsnMsg) return;

              let raw = '';
              try { raw = msg.getRawContent(); } catch (e) { raw = msg.getPlainBody() || ''; }
              const parsedBounce = parseSmtpBounceDetails_(msgSubj, msg.getPlainBody() || '', raw);
              const recip = parsedBounce.recipient;
              if (!recip) return;

              const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, recip, target.campaignIds);
              const matchSent = lookupDeliverabilityByMsgId_(sentByMsgId, parsedBounce.originalMessageId) ||
                sentByRecipient[recip] ||
                (qMatch ? { campaign_id: qMatch.campaignId } : null);
              if (!matchSent) return;

              stageNewEvent({
                client_id: clientName,
                campaign_id: matchSent.campaign_id,
                provider: 'Gmail',
                provider_message_id: parsedBounce.originalMessageId || matchSent.provider_message_id || msg.getId(),
                event_type: 'Bounced',
                event_date: msg.getDate(),
                recipient: recip,
                smtp_code: parsedBounce.smtpCode,
                bounce_type: parsedBounce.bounceType,
                reason: parsedBounce.reason,
                fallbackSeed: msg.getId()
              });
            });
          });

          if (bounceThreads.length < DELIVERABILITY_GMAIL_PAGE_SIZE) {
            cursor.stage = 'replies';
            cursor.recipChunkIndex = 0;
            cursor.replyStart = 0;
            break;
          }
          bounceStart += bounceThreads.length;
        }
      }

      // 3. Paginate prospect replies matching tracked recipients + Unsubscribe Reply Guard
      if (!partial && cursor.stage === 'replies') {
        const recipList = Object.keys(trackedRecipients).sort();
        if (recipList.length > 0 && cursor.recipChunkIndex < recipList.length) {
          const myEmail = (function() {
            try { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { return ''; }
          })();

          let idx = cursor.recipChunkIndex;
          let replyStart = cursor.replyStart;

          while (idx < recipList.length) {
            const chunk = recipList.slice(idx, idx + 15);
            const query = 'in:anywhere newer_than:' + DELIVERABILITY_LOOKBACK_DAYS + 'd -from:mailer-daemon -from:postmaster (' +
              chunk.map(function(e) { return 'from:' + e; }).join(' OR ') + ')';

            while (true) {
              if (searchesPerformed > 0 && Date.now() >= localPollDeadlineMs) {
                partial = true;
                nextCursor = {
                  stage: 'replies',
                  draftIndex: clientDrafts.length,
                  bounceStart: 0,
                  recipChunkIndex: idx,
                  replyStart: replyStart
                };
                break;
              }

              searchesPerformed++;
              const replyThreads = GmailApp.search(query, replyStart, DELIVERABILITY_GMAIL_PAGE_SIZE) || [];
              replyThreads.forEach(function(thread) {
                thread.getMessages().forEach(function(msg) {
                  try {
                    if (msg.isDraft()) return;
                  } catch (e) {}

                  const sender = extractEmailAddress_(msg.getFrom());
                  if (!sender || sender === myEmail || !trackedRecipients[sender]) return;
                  const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, sender, target.campaignIds);
                  const matchSent = sentByRecipient[sender] || (qMatch ? { campaign_id: qMatch.campaignId } : null);
                  if (!matchSent || !matchSent.campaign_id) return;

                  const msgSubj = String(msg.getSubject() || '');
                  const msgPlain = String(msg.getPlainBody() || '');
                  const msgDt = msg.getDate();
                  const replyCls = classifyReplyForSequence_(msgSubj, msgPlain, msgDt, ss);
                  const reasonText = replyCls.reasonPrefix + msgSubj.slice(0, 120);

                  stageNewEvent({
                    client_id: clientName,
                    campaign_id: matchSent.campaign_id,
                    provider: 'Gmail',
                    provider_message_id: msg.getId(),
                    event_type: 'Replied',
                    event_date: msgDt,
                    recipient: sender,
                    smtp_code: '',
                    reason: reasonText,
                    isOptOut: replyCls.isOptOut,
                    optOutKeyword: replyCls.optOutKeyword,
                    replyClass: replyCls,
                    replySnippet: replyCls.snippet,
                    fallbackSeed: msg.getId()
                  });
                });
              });

              if (replyThreads.length < DELIVERABILITY_GMAIL_PAGE_SIZE) {
                idx += 15;
                replyStart = 0;
                break;
              }
              replyStart += replyThreads.length;
            }

            if (partial) break;
          }
        }
      }

      if (partial && nextCursor) {
        cursorStore[cursorKey] = {
          cursor: nextCursor,
          savedAt: Date.now(),
          scopeKey: scopeKey
        };
        notesList.push(clientName + ' (Gmail): paused near sync budget at ' + nextCursor.stage + '; resume cursor saved for next sync.');
      } else {
        cursorStore[cursorKey] = null;
      }

      return;
    } catch (gmailErr) {
      const errMsg = String(gmailErr && gmailErr.message ? gmailErr.message : gmailErr);
      if (errMsg.indexOf('does not have permission') >= 0 || errMsg.indexOf('Required permissions') >= 0) {
        throw buildGmailPermissionError_(errMsg);
      }
      throw gmailErr;
    }
  }

  // EXTERNAL CLIENT: Strict zero-fallback ClientGmailRelay.gs multi-page pollEvents loop
  if (typeof resolveClientScopedSecret_ !== 'function') {
    throw new Error('resolveClientScopedSecret_ helper not found.');
  }
  const urlRes = resolveClientScopedSecret_(['GMAIL_RELAY_URL'], { clientName: clientName }, { throwOnMissing: true, spreadsheet: ss });
  const secRes = resolveClientScopedSecret_(['GMAIL_RELAY_SECRET'], { clientName: clientName }, { throwOnMissing: true, spreadsheet: ss });

  if (!/^https:\/\//i.test(urlRes.key)) {
    throw new Error('Invalid GMAIL_RELAY_URL for "' + clientName + '".');
  }

  const allDraftsPayload = clientDrafts.map(function(d) {
    return { draftId: d.msgId, email: d.email, campaignId: d.campaignId };
  });

  let currentCursor = loadDeliverabilityPollCursor_(cursorKey, scopeKey);
  let relayPagesRun = 0;
  let relayPartial = false;
  let nextCursorToSave = null;

  while (relayPagesRun < DELIVERABILITY_RELAY_MAX_PAGES_PER_SYNC) {
    if (relayPagesRun > 0 && Date.now() > localPollDeadlineMs) {
      relayPartial = true;
      nextCursorToSave = currentCursor;
      break;
    }

    const relayTimeoutSec = computeDeliverabilityTimeoutSec_(DELIVERABILITY_RELAY_TIMEOUT_SECONDS, pollDeadlineMs);
    const maxRelayDurationMs = Math.min(20000, Math.max(6000, (relayTimeoutSec - 8) * 1000));

    const pollPayload = {
      secret: secRes.key,
      action: 'pollEvents',
      lookbackDays: DELIVERABILITY_LOOKBACK_DAYS,
      trackedDrafts: allDraftsPayload,
      trackedRecipients: Object.keys(trackedRecipients).sort(),
      maxDurationMs: maxRelayDurationMs,
      cursor: currentCursor,
      clientName: clientName
    };

    let res;
    try {
      res = UrlFetchApp.fetch(urlRes.key, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(pollPayload),
        muteHttpExceptions: true,
        timeoutSeconds: relayTimeoutSec
      });
    } catch (relayFetchErr) {
      throw new Error(
        'Relay pollEvents transport/timeout (' + relayTimeoutSec + 's limit): ' +
        String(relayFetchErr && relayFetchErr.message ? relayFetchErr.message : relayFetchErr)
      );
    }

    const code = res.getResponseCode();
    const bodyText = res.getContentText() || '';
    if (code >= 300) {
      throw new Error('Relay HTTP ' + code + ': ' + bodyText.slice(0, 180));
    }

    let parsed = {};
    try { parsed = JSON.parse(bodyText); } catch (e) {
      throw new Error('Relay returned non-JSON response during pollEvents.');
    }
    if (!parsed || parsed.success !== true) {
      throw new Error(parsed && parsed.error ? parsed.error : 'Relay pollEvents failed (upgrade ClientGmailRelay.gs to v2.4+).');
    }

    (parsed.promotedDrafts || []).forEach(function(pd) {
      const matchDraft = clientDrafts.find(function(d) { return d.msgId === pd.draftId || d.email === String(pd.recipient || '').toLowerCase(); });
      const campId = (pd.campaignId || (matchDraft ? matchDraft.campaignId : ''));
      const recip = String(pd.recipient || (matchDraft ? matchDraft.email : '')).toLowerCase();
      const sentAt = pd.eventDate ? new Date(pd.eventDate) : new Date();
      const sentMsgId = String(pd.rfcMessageId || pd.messageId || pd.draftId || '');

      if (matchDraft) {
        promoteQueueDraftToSent_(queueInfo, matchDraft, sentMsgId, sentAt);
      }
      if (campId && recip && (!filterByCamp || target.campaignIds[campId])) {
        stageNewEvent({
          client_id: clientName,
          campaign_id: campId,
          provider: 'Gmail',
          provider_message_id: sentMsgId,
          event_type: 'Sent',
          event_date: sentAt,
          recipient: recip,
          smtp_code: '250 2.0.0',
          reason: 'Promoted from Client Gmail Draft to Sent'
        });
        trackedRecipients[recip] = true;
        const sentObj = { campaign_id: campId, recipient: recip, provider_message_id: sentMsgId, event_date: sentAt };
        indexDeliverabilityMsgId_(sentByMsgId, sentMsgId, sentObj);
        sentByRecipient[recip] = sentObj;
      }
    });

    (parsed.bounces || []).forEach(function(b) {
      const recip = String(b.recipient || '').toLowerCase();
      const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, recip, target.campaignIds);
      const matchSent = lookupDeliverabilityByMsgId_(sentByMsgId, b.originalMessageId) || sentByRecipient[recip];
      if (!matchSent && !qMatch) return;
      const campId = matchSent ? matchSent.campaign_id : qMatch.campaignId;

      stageNewEvent({
        client_id: clientName,
        campaign_id: campId,
        provider: 'Gmail',
        provider_message_id: b.originalMessageId || (matchSent ? matchSent.provider_message_id : '') || b.messageId || '',
        event_type: 'Bounced',
        event_date: b.eventDate ? new Date(b.eventDate) : new Date(),
        recipient: recip,
        smtp_code: b.smtpCode || 'UNKNOWN',
        bounce_type: b.bounceType || 'Soft',
        reason: b.reason || 'Bounce reported by Client Gmail Relay',
        fallbackSeed: b.messageId || ''
      });
    });

    (parsed.replies || []).forEach(function(r) {
      const recip = String(r.recipient || '').toLowerCase();
      const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, recip, target.campaignIds);
      const matchSent = (r.inReplyTo && lookupDeliverabilityByMsgId_(sentByMsgId, r.inReplyTo)) || sentByRecipient[recip];
      const campId = matchSent ? matchSent.campaign_id : (qMatch ? qMatch.campaignId : '');
      if (!campId || !recip) return;

      const rSubj = String(r.subject || '');
      const rBody = String(r.bodySnippet || r.plainBody || r.body || '');
      const rDate = r.eventDate ? new Date(r.eventDate) : new Date();
      const replyCls = classifyReplyForSequence_(rSubj, rBody, rDate, ss);
      const reasonText = replyCls.reasonPrefix + rSubj.slice(0, 120);

      stageNewEvent({
        client_id: clientName,
        campaign_id: campId,
        provider: 'Gmail',
        provider_message_id: r.messageId || '',
        event_type: 'Replied',
        event_date: rDate,
        recipient: recip,
        smtp_code: '',
        reason: reasonText,
        isOptOut: replyCls.isOptOut,
        optOutKeyword: replyCls.optOutKeyword,
        replyClass: replyCls,
        replySnippet: replyCls.snippet,
        fallbackSeed: r.messageId || ''
      });
    });

    relayPagesRun++;

    if (!parsed.partial || !parsed.nextCursor) {
      relayPartial = false;
      nextCursorToSave = null;
      break;
    }

    const prevStr = JSON.stringify(currentCursor || {});
    const nextStr = JSON.stringify(parsed.nextCursor || {});
    if (prevStr === nextStr) {
      relayPartial = false;
      nextCursorToSave = null;
      break;
    }

    currentCursor = parsed.nextCursor;
    relayPartial = true;
    nextCursorToSave = currentCursor;
  }

  if (relayPartial && nextCursorToSave) {
    cursorStore[cursorKey] = {
      cursor: nextCursorToSave,
      savedAt: Date.now(),
      scopeKey: scopeKey
    };
    notesList.push(clientName + ' (Relay): partial sync paused at ' + String(nextCursorToSave.stage || 'page') + '; resume cursor saved for next sync.');
  } else {
    cursorStore[cursorKey] = null;
  }
}

/**
 * Polls Microsoft 365 / Exchange Online events via Microsoft Graph API v1.0.
 * Runs completely OUTSIDE ScriptLock with bounded timeoutSeconds; stages draft
 * promotions into queueInfo.pendingPromotions.
 */
function syncMicrosoft365MailboxEvents_(target, sentEvents, queueInfo, msTokenCache, stageNewEvent, ss, scopeOpts, pollDeadlineMs) {
  const clientName = String((target && target.clientName) || '').trim();
  if (!clientName) {
    throw new Error('Cannot poll Microsoft 365 events: Client / Owner is unresolved.');
  }

  let mailbox = String(target.mailbox || '').trim().toLowerCase();
  const filterByCamp = Boolean(scopeOpts && scopeOpts.filterByCamp);
  if ((!mailbox || mailbox.indexOf('@') < 1) && typeof resolveClientScopedSecret_ === 'function') {
    const boxFallback = resolveClientScopedSecret_(
      ['MS_SENDER_EMAIL'],
      { clientName: clientName },
      { throwOnMissing: false, spreadsheet: ss }
    );
    if (boxFallback && boxFallback.key && boxFallback.key.indexOf('@') > 0) {
      mailbox = String(boxFallback.key).trim().toLowerCase();
    }
  }

  if (!mailbox || mailbox.indexOf('@') < 1) {
    throw new Error('No Sender Email / Mailbox configured for Microsoft 365 campaign.');
  }

  function getSenderProp(key) {
    if (typeof getSenderApiKey_ === 'function') {
      try {
        return getSenderApiKey_(key, ss, { clientName: clientName });
      } catch (e) {}
    }
    if (typeof resolveClientScopedSecret_ === 'function') {
      try {
        const res = resolveClientScopedSecret_([key], { clientName: clientName }, { throwOnMissing: false, spreadsheet: ss });
        if (res && res.key) return res.key;
      } catch (e) {}
    }
    return '';
  }

  const tenantId = getSenderProp('MS_TENANT_ID');
  const clientId = getSenderProp('MS_CLIENT_ID');
  const clientSecret = getSenderProp('MS_CLIENT_SECRET');

  if (!tenantId || !clientId || !clientSecret) {
    throw new Error('Missing MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET for "' + clientName + '".');
  }

  const oauthDeadlineMs = pollDeadlineMs ? Math.min(pollDeadlineMs, Date.now() + 30000) : (Date.now() + 30000);
  const accessToken = (typeof getMicrosoftGraphAccessToken_ === 'function')
    ? getMicrosoftGraphAccessToken_(tenantId, clientId, clientSecret, clientName, msTokenCache, oauthDeadlineMs)
    : '';

  if (!accessToken) {
    throw new Error('Failed to acquire Microsoft Graph OAuth access token for "' + clientName + '".');
  }

  const clientSent = sentEvents.filter(function(s) {
    return s.client_id.toLowerCase() === clientName.toLowerCase() &&
      s.provider === 'Microsoft 365' &&
      (!filterByCamp || target.campaignIds[s.campaign_id]);
  });
  const sentByMsgId = {};
  const sentByRecipient = {};
  const trackedRecipients = {};

  clientSent.forEach(function(s) {
    if (s.recipient) {
      trackedRecipients[s.recipient] = true;
      if (!sentByRecipient[s.recipient] || s.event_date > sentByRecipient[s.recipient].event_date) {
        sentByRecipient[s.recipient] = s;
      }
    }
    if (s.provider_message_id) {
      indexDeliverabilityMsgId_(sentByMsgId, s.provider_message_id, s);
    }
  });

  // 1. Check tracked Microsoft 365 Drafts for manual sends (isDraft: false)
  const clientDrafts = (queueInfo.draftRows || []).filter(function(d) {
    return target.campaignIds[d.campaignId] && normalizeDeliverabilityProvider_(d.dispatchMode || '') === 'Microsoft 365';
  });

  for (let dIdx = 0; dIdx < clientDrafts.length; dIdx++) {
    const draftItem = clientDrafts[dIdx];
    try {
      const draftTimeoutSec = computeDeliverabilityTimeoutSec_(DELIVERABILITY_M365_DRAFT_TIMEOUT_SECONDS, pollDeadlineMs);
      const msgUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(mailbox) +
        '/messages/' + encodeURIComponent(draftItem.msgId) +
        '?$select=id,isDraft,sentDateTime,internetMessageId,conversationId';
      const dRes = UrlFetchApp.fetch(msgUrl, {
        method: 'get',
        headers: {
          Authorization: 'Bearer ' + accessToken,
          Prefer: 'IdType="ImmutableId"'
        },
        muteHttpExceptions: true,
        timeoutSeconds: draftTimeoutSec
      });
      if (dRes.getResponseCode() === 200) {
        const dJson = JSON.parse(dRes.getContentText() || '{}');
        if (dJson.isDraft === false) {
          const sentAt = dJson.sentDateTime ? new Date(dJson.sentDateTime) : new Date();
          const finalMsgId = dJson.internetMessageId || dJson.id || draftItem.msgId;
          promoteQueueDraftToSent_(queueInfo, draftItem, finalMsgId, sentAt);
          stageNewEvent({
            client_id: clientName,
            campaign_id: draftItem.campaignId,
            provider: 'Microsoft 365',
            provider_message_id: finalMsgId,
            event_type: 'Sent',
            event_date: sentAt,
            recipient: draftItem.email,
            smtp_code: '250 2.0.0',
            reason: 'Promoted from Microsoft 365 Draft to Sent'
          });
          trackedRecipients[draftItem.email] = true;
          const sentObj = {
            campaign_id: draftItem.campaignId,
            recipient: draftItem.email,
            event_date: sentAt,
            provider_message_id: finalMsgId
          };
          indexDeliverabilityMsgId_(sentByMsgId, finalMsgId, sentObj);
          sentByRecipient[draftItem.email] = sentObj;
        }
      }
    } catch (e) {
      Logger.log('M365 draft check notice (' + draftItem.msgId + '): ' + e.message);
      if (String(e && e.message || '').indexOf('poll time budget reached') >= 0) {
        throw e;
      }
    }
  }

  // 2. Optional Native Exchange Message Trace (Graph v1.0) if client granted ExchangeMessageTrace.Read.All
  const nowDate = new Date();
  const startIso = new Date(nowDate.getTime() - (DELIVERABILITY_LOOKBACK_DAYS * 24 * 60 * 60 * 1000)).toISOString();
  const traceStartIso = startIso.replace(/\.\d{3}Z$/, 'Z');
  const traceEndIso = nowDate.toISOString().replace(/\.\d{3}Z$/, 'Z');

  try {
    const traceTimeoutSec = computeDeliverabilityTimeoutSec_(DELIVERABILITY_M365_TRACE_TIMEOUT_SECONDS, pollDeadlineMs);
    const traceFilter = "receivedDateTime ge " + traceStartIso + " and receivedDateTime le " + traceEndIso +
      " and senderAddress eq '" + mailbox.replace(/'/g, "''") + "'";
    const traceUrl = 'https://graph.microsoft.com/v1.0/admin/exchange/tracing/messageTraces?$filter=' +
      encodeURIComponent(traceFilter) + '&$top=1000';
    const traceRes = UrlFetchApp.fetch(traceUrl, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + accessToken },
      muteHttpExceptions: true,
      timeoutSeconds: traceTimeoutSec
    });

    if (traceRes.getResponseCode() === 200) {
      const traceJson = JSON.parse(traceRes.getContentText() || '{}');
      const traces = Array.isArray(traceJson.value) ? traceJson.value : [];
      traces.forEach(function(tr) {
        const recip = String(tr.recipientAddress || '').trim().toLowerCase();
        const internetId = String(tr.messageId || '').trim();
        const status = String(tr.status || '').trim().toLowerCase();
        const matchSent = lookupDeliverabilityByMsgId_(sentByMsgId, internetId) || sentByRecipient[recip];
        if (!matchSent) return;

        const evDate = tr.receivedDateTime ? new Date(tr.receivedDateTime) : new Date();
        if (status === 'delivered') {
          stageNewEvent({
            client_id: clientName,
            campaign_id: matchSent.campaign_id,
            provider: 'Microsoft 365',
            provider_message_id: internetId || matchSent.provider_message_id,
            event_type: 'Delivered',
            event_date: evDate,
            recipient: recip,
            smtp_code: '250 2.0.0',
            reason: 'Confirmed Delivered via Exchange Message Trace'
          });
        } else if (status === 'failed' || status === 'quarantined' || status === 'filteredasspam') {
          stageNewEvent({
            client_id: clientName,
            campaign_id: matchSent.campaign_id,
            provider: 'Microsoft 365',
            provider_message_id: internetId || matchSent.provider_message_id,
            event_type: 'Bounced',
            event_date: evDate,
            recipient: recip,
            smtp_code: status === 'quarantined' ? '550 5.7.1' : '550 5.0.0',
            bounce_type: 'Hard',
            reason: 'Exchange Trace status: ' + tr.status,
            fallbackSeed: tr.id || internetId
          });
        }
      });
    }
  } catch (traceErr) {
    Logger.log('Exchange Message Trace skipped (' + clientName + '): ' + traceErr.message);
    if (String(traceErr && traceErr.message || '').indexOf('poll time budget reached') >= 0) {
      throw traceErr;
    }
  }

  // 3. Poll Mailbox Messages via Mail.ReadWrite for Exchange NDR Bounces & Prospect Replies (+ Unsubscribe Guard)
  let nextUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(mailbox) +
    '/messages?$filter=' + encodeURIComponent('receivedDateTime ge ' + startIso) +
    '&$top=100&$select=id,isDraft,subject,from,receivedDateTime,conversationId,internetMessageId,bodyPreview,body';

  let pageCount = 0;
  while (nextUrl && pageCount < 3) {
    pageCount++;
    const msgTimeoutSec = computeDeliverabilityTimeoutSec_(DELIVERABILITY_M365_MSG_TIMEOUT_SECONDS, pollDeadlineMs);
    let msgRes;
    try {
      msgRes = UrlFetchApp.fetch(nextUrl, {
        method: 'get',
        headers: { Authorization: 'Bearer ' + accessToken },
        muteHttpExceptions: true,
        timeoutSeconds: msgTimeoutSec
      });
    } catch (msgFetchErr) {
      throw new Error(
        'Microsoft Graph mailbox read transport/timeout (' + msgTimeoutSec + 's limit): ' +
        String(msgFetchErr && msgFetchErr.message ? msgFetchErr.message : msgFetchErr)
      );
    }

    if (msgRes.getResponseCode() !== 200) {
      const errParser = (typeof parseMicrosoftGraphError_ === 'function')
        ? parseMicrosoftGraphError_
        : function(code, text) { return 'Graph HTTP ' + code + ': ' + text.slice(0, 150); };
      throw new Error(errParser(msgRes.getResponseCode(), msgRes.getContentText(), 'read mailbox messages', mailbox));
    }

    const msgJson = JSON.parse(msgRes.getContentText() || '{}');
    const messages = Array.isArray(msgJson.value) ? msgJson.value : [];

    messages.forEach(function(msg) {
      if (msg.isDraft === true) return;
      const fromAddr = String((msg.from && msg.from.emailAddress && msg.from.emailAddress.address) || '').trim().toLowerCase();
      if (!fromAddr || fromAddr === mailbox) return;

      const subj = String(msg.subject || '');
      const subjLow = subj.toLowerCase();
      const rawBodyHtmlOrText = (msg.body && msg.body.content) || msg.bodyPreview || '';
      const bodyText = stripHtmlTags_(rawBodyHtmlOrText);
      const msgDate = msg.receivedDateTime ? new Date(msg.receivedDateTime) : new Date();

      const isNdr = (
        fromAddr.indexOf('postmaster') >= 0 ||
        fromAddr.indexOf('mailer-daemon') >= 0 ||
        fromAddr.indexOf('microsoftexchange') >= 0 ||
        subjLow.indexOf('undeliverable') === 0 ||
        subjLow.indexOf('delivery status notification') >= 0 ||
        subjLow.indexOf('mail delivery failed') >= 0 ||
        subjLow.indexOf('returned mail') >= 0
      );

      if (isNdr) {
        const parsedBounce = parseSmtpBounceDetails_(subj, bodyText, bodyText);
        const recip = parsedBounce.recipient;
        if (!recip) return;

        const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, recip, target.campaignIds);
        const matchSent = lookupDeliverabilityByMsgId_(sentByMsgId, parsedBounce.originalMessageId) ||
          sentByRecipient[recip] ||
          (qMatch ? { campaign_id: qMatch.campaignId } : null);
        if (!matchSent) return;

        stageNewEvent({
          client_id: clientName,
          campaign_id: matchSent.campaign_id,
          provider: 'Microsoft 365',
          provider_message_id: parsedBounce.originalMessageId || matchSent.provider_message_id || msg.internetMessageId || msg.id,
          event_type: 'Bounced',
          event_date: msgDate,
          recipient: recip,
          smtp_code: parsedBounce.smtpCode,
          bounce_type: parsedBounce.bounceType,
          reason: parsedBounce.reason,
          fallbackSeed: msg.id
        });
      } else if (trackedRecipients[fromAddr]) {
        const qMatch = findQueueItemForRecipientAndCampaigns_(queueInfo, fromAddr, target.campaignIds);
        const matchSent = sentByRecipient[fromAddr] || (qMatch ? { campaign_id: qMatch.campaignId } : null);
        if (!matchSent || !matchSent.campaign_id) return;

        const replyCls = classifyReplyForSequence_(subj, rawBodyHtmlOrText, msgDate, ss);
        const reasonText = replyCls.reasonPrefix + subj.slice(0, 120);

        stageNewEvent({
          client_id: clientName,
          campaign_id: matchSent.campaign_id,
          provider: 'Microsoft 365',
          provider_message_id: msg.internetMessageId || msg.id,
          event_type: 'Replied',
          event_date: msgDate,
          recipient: fromAddr,
          smtp_code: '',
          reason: reasonText,
          isOptOut: replyCls.isOptOut,
          optOutKeyword: replyCls.optOutKeyword,
          replyClass: replyCls,
          replySnippet: replyCls.snippet,
          fallbackSeed: msg.id
        });
      }
    });

    nextUrl = msgJson['@odata.nextLink'] || '';
  }
}

/**
 * Stages a manually-sent Draft promotion in memory so sheet writes happen
 * strictly inside the Phase 3 ScriptLock commit block.
 */
function promoteQueueDraftToSent_(queueInfo, draftItem, sentMsgId, sentAt) {
  if (!queueInfo || !draftItem) return;
  if (!Array.isArray(queueInfo.pendingPromotions)) {
    queueInfo.pendingPromotions = [];
  }
  queueInfo.pendingPromotions.push({
    draftItem: draftItem,
    sentMsgId: String(sentMsgId || '').trim(),
    sentAt: (sentAt instanceof Date && !isNaN(sentAt.getTime())) ? sentAt : new Date()
  });
}

/**
 * Commits staged draft promotions to "Prospect Review Queue" strictly inside ScriptLock,
 * verifying row identity (Campaign ID + Email + Draft status) before writing.
 */
function commitQueuedDraftPromotions_(ss, queueInfo) {
  if (!ss || !queueInfo || !Array.isArray(queueInfo.pendingPromotions) || queueInfo.pendingPromotions.length === 0) {
    return { count: 0, newlyArmed: [] };
  }

  const sh = ss.getSheetByName('Prospect Review Queue');
  if (!sh || sh.getLastRow() < 2) return { count: 0, newlyArmed: [] };

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  function colIdx(names) {
    for (let i = 0; i < names.length; i++) {
      const idx = headers.indexOf(names[i]);
      if (idx >= 0) return idx;
    }
    return -1;
  }

  const campCol = colIdx(['Campaign ID']);
  const emailCol = colIdx(['Business Email']);
  const sendStatusCol = colIdx(['Send Status']);
  const sentAtCol = colIdx(['Sent At']);
  const msgIdCol = colIdx(['Thread / Message ID', 'Message ID']);
  const seqStepCol = colIdx(['Sequence Step']);
  const seqStatusCol = colIdx(['Sequence Status']);
  const nextDueCol = colIdx(['Next Follow-Up Due']);
  const seqNoteCol = colIdx(['Reply / Sequence Note']);
  if (campCol < 0 || emailCol < 0 || sendStatusCol < 0) return { count: 0, newlyArmed: [] };

  const timing = getSequenceTimingConfig_();
  const resolveRowClientLow = buildQueueCampaignClientResolver_(ss);
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  let committed = 0;
  const newlyArmed = [];

  queueInfo.pendingPromotions.forEach(function(p) {
    const d = p.draftItem || {};
    let targetRow = Number(d.rowIndex) || 0;

    function rowMatchesDraft(rIdx) {
      const arr = data[rIdx - 2];
      if (!arr) return false;
      const rCamp = String(arr[campCol] || '').trim().toLowerCase();
      const rEmail = String(arr[emailCol] || '').trim().toLowerCase();
      const rStatus = String(arr[sendStatusCol] || '').trim().toLowerCase();
      return rCamp === String(d.campaignId || '').trim().toLowerCase() &&
        rEmail === String(d.email || '').trim().toLowerCase() &&
        (rStatus === 'draft created' || rStatus === 'draft created in gmail');
    }

    if (targetRow < 2 || targetRow > sh.getLastRow() || !rowMatchesDraft(targetRow)) {
      targetRow = 0;
      for (let i = 0; i < data.length; i++) {
        if (rowMatchesDraft(i + 2)) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (!targetRow) return;

    try {
      sh.getRange(targetRow, sendStatusCol + 1).setValue('Sent');
      if (sentAtCol >= 0) {
        const sentIso = getStudioDeliverabilityIsoTimestamp_(p.sentAt, ss);
        const sentCell = sh.getRange(targetRow, sentAtCol + 1);
        sentCell.setNumberFormat('yyyy-mm-dd hh:mm:ss');
        sentCell.setValue(sentIso);
      }
      if (msgIdCol >= 0 && p.sentMsgId) {
        const msgCell = sh.getRange(targetRow, msgIdCol + 1);
        msgCell.setNumberFormat('@');
        msgCell.setValue(p.sentMsgId);
      }

      if (seqStatusCol >= 0) {
        const rowArr = data[targetRow - 2];
        const currSeqSt = String(rowArr[seqStatusCol] || '').trim();
        if (!isTerminalSequenceStatus_(currSeqSt)) {
          const currStep = seqStepCol >= 0 ? (parseInt(rowArr[seqStepCol], 10) || 0) : 0;
          const nextStep = Math.min(timing.maxEmails, Math.max(0, currStep) + 1);
          const sentDateIso = formatDeliverabilityIsoDate_(p.sentAt, ss);
          if (seqStepCol >= 0) {
            sh.getRange(targetRow, seqStepCol + 1).setNumberFormat('0').setValue(nextStep);
            rowArr[seqStepCol] = nextStep;
          }
          if (nextStep >= timing.maxEmails) {
            sh.getRange(targetRow, seqStatusCol + 1).setValue('Completed (3/3 Sent)');
            if (nextDueCol >= 0) sh.getRange(targetRow, nextDueCol + 1).setValue('');
            if (seqNoteCol >= 0) sh.getRange(targetRow, seqNoteCol + 1).setValue('Final Email (' + nextStep + '/' + timing.maxEmails + ') sent (' + sentDateIso + ') — sequence complete.');
            rowArr[seqStatusCol] = 'Completed (3/3 Sent)';
          } else {
            const waitDays = nextStep === 1 ? timing.fu1Days : timing.fu2Days;
            const dueIso = addBusinessDaysIso_(p.sentAt, waitDays, ss);
            sh.getRange(targetRow, seqStatusCol + 1).setValue('Active (Next Due)');
            if (nextDueCol >= 0) {
              sh.getRange(targetRow, nextDueCol + 1).setNumberFormat('yyyy-mm-dd').setValue(dueIso);
            }
            if (seqNoteCol >= 0) {
              sh.getRange(targetRow, seqNoteCol + 1).setValue(
                'Email ' + nextStep + ' sent (' + sentDateIso + ') — Email ' + (nextStep + 1) + ' due ' + dueIso + ' (Drafts Only).'
              );
            }
            rowArr[seqStatusCol] = 'Active (Next Due)';
          }

          const cidUp = String(d.campaignId || '').trim().toUpperCase();
          if (cidUp.indexOf('PILOT-') !== 0) {
            const clientLabel = (typeof resolveCampaignClientName_ === 'function')
              ? (resolveCampaignClientName_(d.campaignId, '', ss, { throwOnMismatch: false }) || resolveRowClientLow(d.campaignId))
              : resolveRowClientLow(d.campaignId);
            newlyArmed.push({
              clientName: clientLabel || 'Growth Target',
              campaignId: d.campaignId,
              email: d.email,
              step: nextStep,
              completed: nextStep >= timing.maxEmails
            });
          }
        }
      }

      data[targetRow - 2][sendStatusCol] = 'Sent';
      committed++;
    } catch (e) {
      Logger.log('Could not promote queue draft row ' + targetRow + ': ' + e.message);
    }
  });

  queueInfo.promotedCount = committed;
  return { count: committed, newlyArmed: newlyArmed };
}

/**
 * Parses Gmail DSN / Exchange NDR messages to extract recipient, SMTP code,
 * Hard vs Soft bounce classification, original Message-ID, and clean reason.
 */
function parseSmtpBounceDetails_(subject, plainBody, rawContent) {
  const combined = String(plainBody || '') + '\n' + String(rawContent || '');

  // 1. Extract recipient address
  let recipient = '';
  const recipPatterns = [
    /Final-Recipient:\s*(?:rfc822;)?\s*([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i,
    /Original-Recipient:\s*(?:rfc822;)?\s*([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i,
    /X-Failed-Recipients:\s*([^\s<>;"',\r\n]+@[^\s<>;"',\r\n]+)/i,
    /(?:delivery to the following recipient failed permanently|wasn't delivered to|undeliverable to|could not be delivered to)[:\s]+([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i,
    /Your message to\s+<?([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)>?\s+(?:couldn't|could not)\s+be delivered/i,
    /<([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)>\s+wasn't found at/i,
    /To:\s*([^\s<>;"'\r\n]+@[^\s<>;"'\r\n]+)/i
  ];
  for (let i = 0; i < recipPatterns.length; i++) {
    const m = combined.match(recipPatterns[i]);
    if (m && m[1]) {
      const candidate = m[1].trim().toLowerCase().replace(/[.,;>]+$/, '');
      if (candidate.indexOf('mailer-daemon') < 0 && candidate.indexOf('postmaster') < 0) {
        recipient = candidate;
        break;
      }
    }
  }

  // 2. Extract original Message-ID
  let originalMessageId = '';
  const inReplyMatch = combined.match(/In-Reply-To:\s*(<[^>]+>)/i) ||
    combined.match(/Original-Message-ID:\s*(<[^>]+>)/i);
  if (inReplyMatch && inReplyMatch[1]) {
    originalMessageId = inReplyMatch[1].trim();
  } else {
    const rfcIdx = combined.toLowerCase().indexOf('message/rfc822');
    const tailSection = rfcIdx >= 0 ? combined.slice(rfcIdx) : '';
    const embeddedMsgId = tailSection.match(/Message-ID:\s*(<[^>]+>)/i);
    if (embeddedMsgId && embeddedMsgId[1]) {
      originalMessageId = embeddedMsgId[1].trim();
    }
  }

  // 3. Extract SMTP Code (e.g. "550 5.1.1", "451 4.7.1", "554", etc.)
  let smtpCode = 'UNKNOWN';
  const smtpFullMatch = combined.match(/\b([45]\d{2})[\s-]+([45]\.\d{1,3}\.\d{1,3})\b/);
  if (smtpFullMatch) {
    smtpCode = smtpFullMatch[1] + ' ' + smtpFullMatch[2];
  } else {
    const statusMatch = combined.match(/Status:\s*([45]\.\d{1,3}\.\d{1,3})/i);
    const code3Match = combined.match(/(?:Diagnostic-Code:[^\r\n]*|Remote server returned[^\r\n]*|SMTP error[^\r\n]*)\b([45]\d{2})\b/i) ||
      combined.match(/\b([45][0-5]\d)\b/);
    if (code3Match && statusMatch) {
      smtpCode = code3Match[1] + ' ' + statusMatch[1];
    } else if (code3Match) {
      smtpCode = code3Match[1];
    } else if (statusMatch) {
      smtpCode = statusMatch[1];
    }
  }

  // 4. Extract human-readable diagnostic reason
  let reason = '';
  const diagMatch = combined.match(/Diagnostic-Code:\s*(?:smtp;)?\s*([^\r\n]+(?:\r?\n[ \t]+[^\r\n]+)?)/i) ||
    combined.match(/Remote server returned\s*'([^']+)'/i);
  if (diagMatch && diagMatch[1]) {
    reason = diagMatch[1].replace(/\s+/g, ' ').trim();
  } else {
    reason = String(subject || '').trim() || String(plainBody || '').replace(/\s+/g, ' ').trim().slice(0, 220);
  }

  // 5. Classify Hard vs Soft bounce
  const codeLead = smtpCode.charAt(0);
  const reasonLow = (reason + ' ' + String(subject || '')).toLowerCase();
  let bounceType = 'Soft';

  if (codeLead === '4' ||
      smtpCode.indexOf('552') === 0 ||
      smtpCode.indexOf('5.2.2') >= 0 ||
      smtpCode.indexOf('5.4.7') >= 0 ||
      reasonLow.indexOf('mailbox full') >= 0 ||
      reasonLow.indexOf('over quota') >= 0 ||
      reasonLow.indexOf('temporarily') >= 0 ||
      reasonLow.indexOf('try again') >= 0 ||
      reasonLow.indexOf('rate limit') >= 0 ||
      reasonLow.indexOf('throttl') >= 0) {
    bounceType = 'Soft';
  } else if (codeLead === '5' ||
      reasonLow.indexOf('user unknown') >= 0 ||
      reasonLow.indexOf('does not exist') >= 0 ||
      reasonLow.indexOf('recipientnotfound') >= 0 ||
      reasonLow.indexOf('bad-mailbox') >= 0 ||
      reasonLow.indexOf('no such user') >= 0 ||
      reasonLow.indexOf('domain not found') >= 0 ||
      reasonLow.indexOf('permanent') >= 0) {
    bounceType = 'Hard';
  }

  return {
    recipient: recipient,
    originalMessageId: originalMessageId,
    smtpCode: smtpCode,
    bounceType: bounceType,
    reason: reason.slice(0, 350)
  };
}

function extractEmailAddress_(headerStr) {
  const s = String(headerStr || '').trim();
  const angle = s.match(/<([^>]+@[^>]+)>/);
  if (angle && angle[1]) return angle[1].trim().toLowerCase();
  const plain = s.match(/([^\s<>;"']+@[^\s<>;"']+)/);
  return plain && plain[1] ? plain[1].trim().toLowerCase() : '';
}

function stripHtmlTags_(html) {
  return String(html || '')
    .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&amp;/gi, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

function applyDeliverabilityDropdown_(range, items, allowInvalid) {
  if (!range || !Array.isArray(items) || items.length === 0) return;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(items, true)
    .setAllowInvalid(allowInvalid === true)
    .build();
  range.setDataValidation(rule);
}

// ============================================================================
// OVER-1000-ROW TEST FIXTURE & VERIFICATION SUITE
// ============================================================================

/**
 * Generates deterministic EmailEvents fixture rows extending beyond row 1000.
 * Rows after index 998 (spreadsheet rows > 1000) explicitly include Sent,
 * Delivered, Hard Bounce, Soft Bounce, Replied, and the newest timestamp.
 */
function buildEmailEventsOver1000TestFixture_(clientName, campaignId, totalEventCount) {
  const client = String(clientName || DELIVERABILITY_TEST_CLIENT_).trim();
  const camp = String(campaignId || DELIVERABILITY_TEST_CAMPAIGN_).trim();
  const count = Math.max(1010, Number(totalEventCount) || 1020);

  const nowMs = Date.now();
  const twoDaysAgoMs = nowMs - (48 * 60 * 60 * 1000);
  const oneDayAgoMs = nowMs - (24 * 60 * 60 * 1000);
  const earlierTodayMs = nowMs - (3 * 60 * 60 * 1000);
  const newestDate = new Date(nowMs - 60000); // Newest timestamp lives on the final row (>1000)
  newestDate.setSeconds(0, 0);

  const rows = [];
  let sent = 0;
  let delivered = 0;
  let hardBounces = 0;
  let softBounces = 0;
  let replied = 0;

  for (let i = 0; i < count; i++) {
    const seq = i + 1;
    const isLastRow = (i === count - 1);
    const isPost1000 = (i >= 999);
    const mod = i % 10;

    let eventType = 'Sent';
    let bounceType = '';
    let smtpCode = '250 2.0.0';
    let reason = 'Over-1000 fixture send #' + seq;

    if (isLastRow) {
      eventType = 'Replied';
      smtpCode = '';
      reason = 'Over-1000 fixture newest reply #' + seq;
    } else if (mod === 0 || mod === 1 || mod === 2 || mod === 3) {
      eventType = 'Sent';
    } else if (mod === 4 || mod === 5 || mod === 6) {
      eventType = 'Delivered';
      reason = 'Over-1000 fixture delivered #' + seq;
    } else if (mod === 7) {
      eventType = 'Bounced';
      bounceType = 'Hard';
      smtpCode = '550 5.1.1';
      reason = '550 5.1.1 Over-1000 fixture hard bounce #' + seq;
    } else if (mod === 8) {
      eventType = 'Bounced';
      bounceType = 'Soft';
      smtpCode = '451 4.7.1';
      reason = '451 4.7.1 Over-1000 fixture soft bounce #' + seq;
    } else {
      eventType = 'Replied';
      smtpCode = '';
      reason = 'Over-1000 fixture reply #' + seq;
    }

    let eventDate;
    if (isLastRow) {
      eventDate = newestDate;
    } else if (isPost1000) {
      eventDate = new Date(earlierTodayMs + ((i - 999) * 1000));
    } else if (i >= 500) {
      eventDate = new Date(oneDayAgoMs + ((i - 500) * 1000));
    } else {
      eventDate = new Date(twoDaysAgoMs + (i * 1000));
    }

    if (eventType === 'Sent') sent++;
    else if (eventType === 'Delivered') delivered++;
    else if (eventType === 'Bounced' && bounceType === 'Hard') hardBounces++;
    else if (eventType === 'Bounced') softBounces++;
    else if (eventType === 'Replied') replied++;

    rows.push([
      DELIVERABILITY_TEST_ID_PREFIX_ + ('0000' + seq).slice(-5),
      client,
      camp,
      (i % 2 === 0) ? 'Gmail' : 'Microsoft 365',
      '<test-msg-' + seq + '@fixture.example.com>',
      eventType,
      eventDate,
      'fixture-' + seq + '@example.com',
      smtpCode,
      bounceType,
      reason
    ]);
  }

  return {
    rows: rows,
    expected: {
      total: count,
      sent: sent,
      delivered: delivered,
      hardBounces: hardBounces,
      softBounces: softBounces,
      replied: replied,
      latestDate: newestDate
    }
  };
}

/**
 * Coordinates live >1000-row fixture operations with the same sync lease and
 * ScriptLock ordering used by runEmailDeliverabilitySync_().
 */
function withDeliverabilityTestLock_(fn) {
  const lease = acquireDeliverabilitySyncLease_();
  if (!lease.acquired) {
    throw new Error(
      lease.reason === 'lock_busy'
        ? 'Another spreadsheet write is currently running. Retry the >1,000-row deliverability test in a moment.'
        : 'A deliverability sync is currently running. Wait for it to finish before running the >1,000-row test.'
    );
  }

  const lock = LockService.getScriptLock();
  const alreadyHeld = lock.hasLock();
  if (!alreadyHeld && !lock.tryLock(15000)) {
    releaseDeliverabilitySyncLease_(lease.ownerId);
    throw new Error('Could not acquire ScriptLock for the >1,000-row deliverability test. Please retry.');
  }

  try {
    return fn();
  } finally {
    if (!alreadyHeld) {
      try { lock.releaseLock(); } catch (eUnlock) {}
    }
    releaseDeliverabilitySyncLease_(lease.ownerId);
  }
}

function seedDeliverabilityOver1000FixtureUnsafe_(ss, totalEventCount) {
  cleanupDeliverabilityOver1000FixtureUnsafe_(ss);
  const eventsSheet = setupEmailEventsTab_(ss);
  const dash = ensureDeliverabilityDashboardCurrent_(ss);

  const fixture = buildEmailEventsOver1000TestFixture_(
    DELIVERABILITY_TEST_CLIENT_,
    DELIVERABILITY_TEST_CAMPAIGN_,
    totalEventCount || 1020
  );

  const startRow = eventsSheet.getLastRow() + 1;
  eventsSheet.getRange(startRow, 7, fixture.rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  eventsSheet.getRange(startRow, 9, fixture.rows.length, 1).setNumberFormat('@');
  eventsSheet.getRange(startRow, 1, fixture.rows.length, EMAIL_EVENTS_HEADERS.length).setValues(fixture.rows);

  syncDeliverabilityTabFilters_(ss, DELIVERABILITY_TEST_CLIENT_, DELIVERABILITY_TEST_CAMPAIGN_);
  SpreadsheetApp.flush();

  return {
    startRow: startRow,
    endRow: startRow + fixture.rows.length - 1,
    expected: fixture.expected,
    dashboard: dash
  };
}

function cleanupDeliverabilityOver1000FixtureUnsafe_(ss, restoreClient, restoreCampaign) {
  const eventsSheet = ss.getSheetByName(EMAIL_EVENTS_SHEET_NAME);
  let removed = 0;

  if (eventsSheet && eventsSheet.getLastRow() > 1) {
    const lastR = eventsSheet.getLastRow();
    // Read only Cols A:C (event_id, client_id, campaign_id) and delete matching rows bottom-up by span
    const keyCols = eventsSheet.getRange(2, 1, lastR - 1, 3).getValues();
    const spans = [];
    let spanStart = -1;
    let spanEnd = -1;

    for (let i = 0; i < keyCols.length; i++) {
      const eId = String(keyCols[i][0] || '').trim().toUpperCase();
      const cid = String(keyCols[i][2] || '').trim().toUpperCase();
      const isFixture = (eId.indexOf(DELIVERABILITY_TEST_ID_PREFIX_) === 0 || cid === DELIVERABILITY_TEST_CAMPAIGN_);
      if (!isFixture) continue;

      const rowNum = i + 2;
      if (spanStart < 0) {
        spanStart = rowNum;
        spanEnd = rowNum;
      } else if (rowNum === spanEnd + 1) {
        spanEnd = rowNum;
      } else {
        spans.push({ startRow: spanStart, numRows: spanEnd - spanStart + 1 });
        spanStart = rowNum;
        spanEnd = rowNum;
      }
    }
    if (spanStart > 0) {
      spans.push({ startRow: spanStart, numRows: spanEnd - spanStart + 1 });
    }

    for (let s = spans.length - 1; s >= 0; s--) {
      const span = spans[s];
      const totalMaxRows = eventsSheet.getMaxRows();
      if (totalMaxRows - span.numRows < 2) {
        eventsSheet.insertRowAfter(totalMaxRows);
      }
      eventsSheet.deleteRows(span.startRow, span.numRows);
      removed += span.numRows;
    }
  }

  const dash = ss.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
  if (dash) {
    const targetClient = String(restoreClient || 'All Clients').trim() || 'All Clients';
    const targetCamp = String(restoreCampaign || 'All Campaigns').trim() || 'All Campaigns';
    refreshDeliverabilityFilterDropdowns_(ss, targetClient, targetCamp);
    dash.getRange('B3').setValue(targetClient);
    dash.getRange('D3').setValue(targetCamp);
  }
  SpreadsheetApp.flush();
  return removed;
}

/**
 * Seeds a 1,020-row fixture into "EmailEvents" and sets "Email Deliverability"
 * filters to the test client/campaign so values beyond row 1000 can be inspected.
 */
function seedDeliverabilityOver1000Fixture(totalEventCount) {
  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) throw new Error('No active spreadsheet found.');
  return withDeliverabilityTestLock_(function() {
    return seedDeliverabilityOver1000FixtureUnsafe_(ss, totalEventCount);
  });
}

/**
 * Removes only fixture rows added by seedDeliverabilityOver1000Fixture() and restores filters.
 */
function cleanupDeliverabilityOver1000Fixture(restoreClient, restoreCampaign) {
  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) return 0;
  return withDeliverabilityTestLock_(function() {
    return cleanupDeliverabilityOver1000FixtureUnsafe_(ss, restoreClient, restoreCampaign);
  });
}

/**
 * Self-verifying test for >1000-row EmailEvents processing, dynamic KPI/chart
 * ranges, latest-event timestamp, and Count Reconciliation.
 * Runs the entire seed/check/cleanup cycle under the sync lease + ScriptLock
 * and deletes only fixture rows by ID span (never clearing/rewriting live rows).
 * Pass keepFixture = true only if you want to leave the 1,020 test rows in the sheet.
 */
function testDeliverabilityBeyondRow1000(keepFixture) {
  const ss = getDeliverabilitySpreadsheet_();
  if (!ss) throw new Error('No active spreadsheet found.');

  function assertEq(label, actual, expectedVal) {
    if (actual !== expectedVal) {
      throw new Error('Deliverability >1000 test failed [' + label + ']: expected "' + expectedVal + '", got "' + actual + '".');
    }
  }

  return withDeliverabilityTestLock_(function() {
    const existingDash = ss.getSheetByName(DELIVERABILITY_DASHBOARD_SHEET_NAME);
    const prevClient = existingDash ? String(existingDash.getRange('B3').getValue() || 'All Clients').trim() : 'All Clients';
    const prevCamp = existingDash ? String(existingDash.getRange('D3').getValue() || 'All Campaigns').trim() : 'All Campaigns';

    try {
      const seeded = seedDeliverabilityOver1000FixtureUnsafe_(ss, 1020);
      const dash = seeded.dashboard;
      const exp = seeded.expected;
      const tz = (typeof ss.getSpreadsheetTimeZone === 'function')
        ? ss.getSpreadsheetTimeZone()
        : Session.getScriptTimeZone();

      const actualSent = Number(dash.getRange('A7').getValue());
      const actualDelivered = Number(dash.getRange('C7').getValue());
      const actualHard = Number(dash.getRange('E7').getValue());
      const actualSoft = Number(dash.getRange('G7').getValue());
      const actualReplied = Number(dash.getRange('I7').getValue());
      const actualLatest = String(dash.getRange('I1').getDisplayValue() || '').trim();
      const expectedLatest = Utilities.formatDate(exp.latestDate, tz, 'yyyy-MM-dd HH:mm');

      assertEq('endRow > 1000', seeded.endRow > 1000, true);
      assertEq('KPI Sent (A7)', actualSent, exp.sent);
      assertEq('KPI Delivered (C7)', actualDelivered, exp.delivered);
      assertEq('KPI Hard Bounces (E7)', actualHard, exp.hardBounces);
      assertEq('KPI Soft Bounces (G7)', actualSoft, exp.softBounces);
      assertEq('KPI Replied (I7)', actualReplied, exp.replied);
      assertEq('Latest Event Timestamp (I1)', actualLatest, expectedLatest);

      // Verify Campaign Comparison table & chart range (B15:F29) includes post-1000 rows
      const campRowTotals = dash.getRange('B15:F15').getValues()[0];
      assertEq('Campaign Sent (B15)', Number(campRowTotals[0]), exp.sent);
      assertEq('Campaign Delivered (C15)', Number(campRowTotals[1]), exp.delivered);
      assertEq('Campaign Hard (D15)', Number(campRowTotals[2]), exp.hardBounces);
      assertEq('Campaign Soft (E15)', Number(campRowTotals[3]), exp.softBounces);
      assertEq('Campaign Replied (F15)', Number(campRowTotals[4]), exp.replied);

      // Verify SMTP Bounce Chart range (B33:B47) & Daily Volume Chart range (B51:E80)
      const smtpSum = dash.getRange('B33:B47').getValues().reduce(function(acc, r) {
        return acc + (Number(r[0]) || 0);
      }, 0);
      assertEq('SMTP Bounce Distribution Total (B33:B47)', smtpSum, exp.hardBounces + exp.softBounces);

      const dailySums = dash.getRange('B51:E80').getValues().reduce(function(acc, r) {
        acc.sent += Number(r[0]) || 0;
        acc.delivered += Number(r[1]) || 0;
        acc.bounced += Number(r[2]) || 0;
        acc.replied += Number(r[3]) || 0;
        return acc;
      }, { sent: 0, delivered: 0, bounced: 0, replied: 0 });
      assertEq('Daily Sent Total (B51:B80)', dailySums.sent, exp.sent);
      assertEq('Daily Delivered Total (C51:C80)', dailySums.delivered, exp.delivered);
      assertEq('Daily Bounced Total (D51:D80)', dailySums.bounced, exp.hardBounces + exp.softBounces);
      assertEq('Daily Replied Total (E51:E80)', dailySums.replied, exp.replied);

      // Verify Maintained Last Row & Count Reconciliation panel (Rows 84-89)
      const reconLastRow = Number(dash.getRange('D84').getValue());
      const reconScoped = Number(dash.getRange('D86').getValue());
      const reconReportTotal = Number(dash.getRange('D87').getValue());
      const reconCampTableTotal = Number(dash.getRange('D88').getValue());
      const reconStatus = String(dash.getRange('D89').getValue() || '').trim();

      assertEq('Reconciliation Last Row >= 1021', reconLastRow >= 1021, true);
      assertEq('Reconciliation Scoped Events (D86)', reconScoped, exp.total);
      assertEq('Reconciliation Report Total (D87)', reconReportTotal, exp.total);
      assertEq('Reconciliation Campaign Total (D88)', reconCampTableTotal, exp.total);
      assertEq('Reconciliation Status (D89)', reconStatus, 'RECONCILED');

      // Verify sidebar query API matches the exact same totals
      const apiMetrics = queryEmailDeliverabilityMetrics(DELIVERABILITY_TEST_CLIENT_, DELIVERABILITY_TEST_CAMPAIGN_);
      assertEq('queryEmailDeliverabilityMetrics.sent', apiMetrics.sent, exp.sent);
      assertEq('queryEmailDeliverabilityMetrics.delivered', apiMetrics.delivered, exp.delivered);
      assertEq('queryEmailDeliverabilityMetrics.hardBounces', apiMetrics.hardBounces, exp.hardBounces);
      assertEq('queryEmailDeliverabilityMetrics.softBounces', apiMetrics.softBounces, exp.softBounces);
      assertEq('queryEmailDeliverabilityMetrics.replied', apiMetrics.replied, exp.replied);
      assertEq('queryEmailDeliverabilityMetrics.lastEventAt', apiMetrics.lastEventAt, expectedLatest);

      const passMsg = 'PASS: Verified ' + exp.total + ' EmailEvents rows (ending at row ' + reconLastRow +
        ') across KPIs, Latest Event (' + actualLatest + '), 3 chart tables, Count Reconciliation (' +
        reconStatus + '), and queryEmailDeliverabilityMetrics().';
      Logger.log(passMsg);
      return { success: true, message: passMsg, expected: exp };
    } finally {
      if (keepFixture !== true) {
        cleanupDeliverabilityOver1000FixtureUnsafe_(ss, prevClient, prevCamp);
      }
    }
  });
}