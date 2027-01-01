/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * PLUGGABLE EMAIL SENDER & CLIENT-ISOLATED OUTREACH QUEUE ENGINE
 * ============================================================================
 * File 1 of 2: EmailSender.gs / EmailSender.js
 * Pair with:   EmailDispatchers.gs / EmailDispatchers.js (File 2 of 2)
 *
 * CAPABILITIES:
 * 1. Active Campaign Scope Guard: Requires a valid Active Campaign and verified
 *    Client / Owner, processing ONLY that campaign so approved leads from
 *    other clients/campaigns are never dispatched.
 * 2. Outreach Batch Lease + Short ScriptLock Checkpoints:
 *    Prevents overlapping outreach runs via OUTREACH_BATCH_LEASE (90s TTL)
 *    without holding ScriptLock across pacing sleeps or external provider calls.
 * 3. Confirmed Pre-Send In-Flight Reservation, Ambiguous-Error Auto-Retry Block
 *    & Post-Dispatch Write Safety: Aborts before dispatch unless at least one
 *    durable pre-send marker (Script Property or Send Error cell) is confirmed,
 *    blocks blind retries after ambiguous network/timeout errors, prevents
 *    post-send sheet errors from marking sent rows "Draft Failed", and keeps
 *    Daily Send Limits accurate.
 * 4. Verification Status & 90-Day TTL Gate: Blocks unverified/blank emails with
 *    "Verification Required" and pauses emails whose verification date is older
 *    than 90 days (or missing) with "Verification expired (>90 days) — re-verify
 *    email first" without permanently suppressing the row.
 * 5. Client-Scoped Suppression & Duplicate Guards: Scans 6-column Lists &
 *    Settings honoring Client Scope ('Global' vs. client-specific) and prevents
 *    duplicate dispatches within the active campaign.
 * 6. Standardized ISO Timestamps & Deliverability Audit: Formats Sent At, Draft
 *    Created At, Reviewed At, and Execution Logs timestamps to standard ISO
 *    (yyyy-MM-dd HH:mm:ss), captures IDs in Prospect Review Queue (AT:AV), and
 *    records inline "Sent" events outside ScriptLock to Tab 2 (EmailEvents).
 * 7. Headless Safe: Gracefully executes in both UI dialog and silent modes.
 * ============================================================================
 */

const OUTREACH_BATCH_LEASE_PROP_KEY_ = 'OUTREACH_BATCH_LEASE';
const OUTREACH_BATCH_LEASE_TTL_MS_ = 90000; // 90s TTL (renewed per row; auto-expires after hard kill)
const OUTREACH_INFLIGHT_PROP_KEY_ = 'OUTREACH_INFLIGHT_RESERVATION';
const OUTREACH_PERSISTED_GUARDS_PROP_KEY_ = 'OUTREACH_PERSISTED_DISPATCH_GUARDS';
const OUTREACH_MAX_BATCH_RUNTIME_MS_ = 260000; // ~4.3 min graceful cutoff leaving safe headroom before 6-min Apps Script limit
const EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_ = 90; // Verification validity window (90 days)

function getSenderSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

/**
 * Universal sender: Dispatches outreach for the Active Campaign based on its configured provider.
 */
function sendApprovedOutreachEmails() {
  processOutreachQueue_(false);
}

/**
 * Force creates Drafts for the Active Campaign regardless of provider Direct Send setting (Safe testing & review mode).
 * Routes Microsoft 365 campaigns to Microsoft 365 Drafts and all other campaigns to Workspace Gmail Drafts.
 */
function createGmailDraftsForApprovedProspects() {
  const e1Res = processOutreachQueue_(true, { suppressEmptyAlert: true });
  if (e1Res && e1Res.cancelled) {
    return;
  }
  const hasE1Activity = Boolean(e1Res && !e1Res.noReady);
  createDueFollowUpDrafts_({
    showEmptyAlert: !hasE1Activity,
    emptyFallbackMsg: (e1Res && e1Res.noReady && e1Res.message) ? e1Res.message : ''
  });
}

/**
 * Headless Web App endpoint: Creates Email 1 safe drafts AND any due Email 2/3 follow-up drafts
 * (always Drafts Only, never auto-sends).
 */
function runSafeDraftsForCampaign(campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const cid = String(campaignId || '').trim();
  if (!cid) {
    return { success: false, email1Count: 0, followUpCount: 0, totalCreated: 0, message: 'Campaign ID is required.' };
  }

  const e1Res = processOutreachQueue_(true, {
    silent: true,
    campaignId: cid,
    suppressEmptyAlert: true
  }) || { success: false, count: 0 };

  const blockedEarly = Boolean(
    !e1Res.success &&
    !e1Res.noReady &&
    Number(e1Res.count || 0) === 0 &&
    Number(e1Res.failCount || 0) === 0 &&
    Number(e1Res.ambiguousFailCount || 0) === 0
  );
  if (blockedEarly) {
    return {
      success: false,
      campaignId: cid,
      email1Count: 0,
      followUpCount: 0,
      totalCreated: 0,
      message: e1Res.message || 'Outreach drafting could not start.'
    };
  }

  const fuRes = createDueFollowUpDrafts_({
    silent: true,
    campaignId: cid
  }) || { success: true, count: 0, failCount: 0 };

  const e1Count = Number(e1Res.count) || 0;
  const fuCount = Number(fuRes.count) || 0;
  const totalCreated = e1Count + fuCount;
  const parts = [];
  if (e1Res.message && !e1Res.noReady) parts.push(e1Res.message);
  if (fuCount > 0 || Number(fuRes.failCount || 0) > 0) {
    if (fuRes.message) parts.push(fuRes.message);
  }
  if (parts.length === 0) {
    parts.push('No Email 1 or follow-up drafts (Email 2/3) are ready or due today for "' + cid + '".');
  }

  return {
    success: Boolean((e1Res.success || e1Res.noReady) && fuRes.success) || totalCreated > 0,
    campaignId: cid,
    email1Count: e1Count,
    followUpCount: fuCount,
    totalCreated: totalCreated,
    email1FailCount: Number(e1Res.failCount) || 0,
    followUpFailCount: Number(fuRes.failCount) || 0,
    ambiguousFailCount: Number(e1Res.ambiguousFailCount) || 0,
    pausedByLimitCount: Number(e1Res.pausedByLimitCount) || 0,
    pausedVerificationCount: Number(e1Res.pausedVerificationCount) || 0,
    stoppedByTimeBudgetCount: Number(e1Res.stoppedByTimeBudgetCount) || 0,
    message: parts.join('\n\n')
  };
}

/**
 * Headless Web App endpoint for manual Live Direct Send / Sequencer push (Email 1 Queued rows only).
 * Requires explicit confirmationPhrase === 'YES' and Active (non-Draft) campaign status.
 */
function runManualDirectSendForCampaign(campaignId, confirmationPhrase) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const cid = String(campaignId || '').trim();
  if (!cid) {
    return { success: false, count: 0, message: 'Campaign ID is required.' };
  }
  if (String(confirmationPhrase || '').trim().toUpperCase() !== 'YES') {
    throw new Error('Live Direct Send requires explicit typed "YES" confirmation.');
  }

  const ss = getSenderSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  if (typeof assertCampaignRunnable_ === 'function') {
    assertCampaignRunnable_(ss, cid, {
      allowDraft: false,
      actionLabel: 'Live Outreach Sending'
    });
  }

  const senderCfg = getCampaignSenderSettings_(ss, cid);
  const provStr = String(senderCfg.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
  if (provStr.toLowerCase().indexOf('draft') >= 0) {
    throw new Error(
      'Campaign "' + cid + '" is configured for "' + provStr + '". ' +
      'Use "Create Outreach Drafts" instead (or change Email Sender Provider to Direct Send in Config).'
    );
  }

  return processOutreachQueue_(false, {
    silent: true,
    campaignId: cid
  });
}

/**
 * Safely identifies whether clientName explicitly names the local agency brand.
 * Returns false on empty/unresolved strings (fail-closed).
 */
function isSenderLocalAgencyClient_(clientName) {
  const clean = String(clientName || '').trim();
  if (!clean) return false;
  if (typeof isLocalAgencyClient_ === 'function') {
    return isLocalAgencyClient_(clean);
  }
  const norm = clean.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT');
}

/**
 * Standardizes a Date instance or date string to ISO format: yyyy-MM-dd HH:mm:ss.
 */
function getStudioIsoTimestamp_(d, ss) {
  const dateObj = (d instanceof Date) ? d : (d ? new Date(d) : new Date());
  if (isNaN(dateObj.getTime())) {
    return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
  return Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Evaluates whether an email verification date is expired beyond maxDays (or missing/invalid).
 */
function isEmailVerificationExpired_(verifDateRaw, maxDays) {
  if (!verifDateRaw) return true;
  const d = (verifDateRaw instanceof Date) ? verifDateRaw : new Date(verifDateRaw);
  if (isNaN(d.getTime())) return true;
  const days = Number(maxDays) || EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_;
  const ttlMs = days * 24 * 60 * 60 * 1000;
  return (Date.now() - d.getTime()) > ttlMs;
}

/**
 * Fail-safe classifier: returns true unless the error is explicitly tagged non-ambiguous
 * or matches a deterministic pre-send config/ownership error.
 */
function isAmbiguousDispatchError_(err) {
  if (err && typeof err.isAmbiguousDispatch === 'boolean') {
    return err.isAmbiguousDispatch;
  }
  const msg = String(err && err.message ? err.message : err || '').toLowerCase();
  if (!msg) return true;
  if (
    msg.indexOf('not found in project settings') >= 0 ||
    msg.indexOf('missing client credential') >= 0 ||
    msg.indexOf('missing local agency credential') >= 0 ||
    msg.indexOf('missing microsoft 365 credentials') >= 0 ||
    msg.indexOf('is unresolved') >= 0 ||
    msg.indexOf('ownership') >= 0 ||
    msg.indexOf('fail-closed') >= 0 ||
    msg.indexOf('unsupported email sender provider') >= 0 ||
    msg.indexOf('must start with https://') >= 0 ||
    msg.indexOf('valid https webhook endpoint is required') >= 0 ||
    msg.indexOf('campaign id is missing') >= 0 ||
    msg.indexOf('requires a valid "sender email') >= 0 ||
    msg.indexOf('oauth authentication failed') >= 0
  ) {
    return false;
  }
  return true;
}

/**
 * Safely writes an audit row to "Execution Logs" with standardized ISO timestamp.
 */
function logSenderExecutionEvent_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  const isoTimestamp = getStudioIsoTimestamp_(new Date(), ss);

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
      String(action || 'OUTREACH_DISPATCH'),
      String(target || ''),
      String(status || 'INFO'),
      String(details || '').slice(0, 500)
    ]]);

    const existingFilter = logSheet.getFilter();
    if (existingFilter) {
      const fRange = existingFilter.getRange();
      const lastRow = logSheet.getLastRow();
      const lastCol = logSheet.getLastColumn();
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
    Logger.log('Sender Execution Logs notice: ' + e.message);
  }
}

/**
 * Helper: Finds the first matching column index from a list of header aliases.
 */
function findSenderHeaderCol_(headers, candidates) {
  const normHeaders = headers.map(function(h) {
    return String(h || '').trim().toLowerCase();
  });
  for (let i = 0; i < candidates.length; i++) {
    const idx = normHeaders.indexOf(String(candidates[i]).toLowerCase());
    if (idx >= 0) return idx;
  }
  return -1;
}

/**
 * Checks whether all 3 trailing tracking columns already exist on Prospect Review Queue.
 */
function hasAllReviewQueueTrackingColumns_(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return false;
  const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  return (
    existingHeaders.indexOf('Dispatch Mode') >= 0 &&
    existingHeaders.indexOf('Thread / Message ID') >= 0 &&
    existingHeaders.indexOf('Draft Created At') >= 0
  );
}

/**
 * Ensures trailing tracking columns ("Dispatch Mode", "Thread / Message ID", "Draft Created At")
 * exist at the end of "Prospect Review Queue" without shifting existing columns A:AS.
 */
function ensureReviewQueueTrackingColumns_(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return;
  const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const trackingHeaders = ['Dispatch Mode', 'Thread / Message ID', 'Draft Created At'];
  const missing = trackingHeaders.filter(function(h) {
    return existingHeaders.indexOf(h) < 0;
  });
  if (missing.length > 0) {
    const startCol = sheet.getLastColumn() + 1;
    if (sheet.getMaxColumns() < startCol + missing.length - 1) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), (startCol + missing.length - 1) - sheet.getMaxColumns());
    }
    sheet.getRange(1, startCol, 1, missing.length)
      .setValues([missing])
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe')
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
  }
}

/**
 * Maps any provider string to one of the 9 strict validated "Dispatch Mode" dropdown labels
 * on Prospect Review Queue (returns '' if unrecognized so Data Validation never rejects a post-send write).
 */
function normalizeDispatchModeForValidation_(providerLabel) {
  const canonicalOptions = [
    'Workspace Gmail (Drafts Only)',
    'Workspace Gmail (Direct Send)',
    'Google Workspace (Drafts Only)',
    'Google Workspace (Direct Send)',
    'Microsoft 365 (Drafts Only)',
    'Microsoft 365 (Direct Send)',
    'Smartlead',
    'Instantly',
    'Custom Webhook'
  ];
  const raw = String(providerLabel || '').trim();
  if (!raw) return '';
  const low = raw.toLowerCase();
  for (let i = 0; i < canonicalOptions.length; i++) {
    if (canonicalOptions[i].toLowerCase() === low) {
      return canonicalOptions[i];
    }
  }
  const isM365 = (typeof isMicrosoft365Provider_ === 'function')
    ? isMicrosoft365Provider_(low)
    : (low.indexOf('microsoft') >= 0 || low.indexOf('m365') >= 0 || low.indexOf('exchange') >= 0 || low.indexOf('outlook') >= 0);
  if (isM365) {
    return low.indexOf('draft') >= 0 ? 'Microsoft 365 (Drafts Only)' : 'Microsoft 365 (Direct Send)';
  }
  if (low.indexOf('google workspace') >= 0) {
    return low.indexOf('draft') >= 0 ? 'Google Workspace (Drafts Only)' : 'Google Workspace (Direct Send)';
  }
  if (low.indexOf('gmail') >= 0 || low.indexOf('workspace') >= 0) {
    return low.indexOf('draft') >= 0 ? 'Workspace Gmail (Drafts Only)' : 'Workspace Gmail (Direct Send)';
  }
  if (low.indexOf('smartlead') >= 0) return 'Smartlead';
  if (low.indexOf('instantly') >= 0) return 'Instantly';
  if (low.indexOf('webhook') >= 0 || low.indexOf('custom') >= 0) return 'Custom Webhook';
  return '';
}

/**
 * Writes a cell value with one short retry on transient Sheets API failures.
 */
function writeSenderCellWithRetry_(sheet, rowIndex, colIndexZeroBased, value, numberFormat) {
  if (!sheet || rowIndex < 1 || colIndexZeroBased < 0) return;
  let lastErr = null;
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const cell = sheet.getRange(rowIndex, colIndexZeroBased + 1);
      if (numberFormat) {
        cell.setNumberFormat(numberFormat);
      }
      cell.setValue(value);
      return;
    } catch (err) {
      lastErr = err;
      if (attempt === 0) {
        Utilities.sleep(350);
      }
    }
  }
  throw lastErr;
}

/**
 * Checks whether a Send Error string marks an in-flight/uncertain/already-dispatched row
 * that must NOT be auto-retried.
 */
function isBlockedUncertainSendError_(sendErrorText) {
  const upper = String(sendErrorText || '').trim().toUpperCase();
  if (!upper) return false;
  return (
    upper.indexOf('IN_FLIGHT_RESERVED:') === 0 ||
    upper.indexOf('DO NOT AUTO-RETRY:') === 0 ||
    upper.indexOf('DISPATCHED_STATUS_WRITE_FAILED') === 0
  );
}

/**
 * Outreach Batch Lease helpers (must be called under a short ScriptLock).
 * Serializes overlapping outreach runs without holding ScriptLock across sleeps or HTTP calls.
 */
function getOutreachBatchLease_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(OUTREACH_BATCH_LEASE_PROP_KEY_);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return (parsed && parsed.runId) ? parsed : null;
  } catch (e) {
    return null;
  }
}

function acquireOrRenewOutreachBatchLease_(runId, clientName, campaignId, mode) {
  const now = Date.now();
  const current = getOutreachBatchLease_();
  if (current && current.runId && current.runId !== runId && Number(current.expiresAt) > now) {
    return { ok: false, holder: current };
  }
  const lease = {
    runId: runId,
    clientName: String(clientName || ''),
    campaignId: String(campaignId || ''),
    mode: String(mode || ''),
    acquiredAt: (current && current.runId === runId && current.acquiredAt) ? current.acquiredAt : now,
    expiresAt: now + OUTREACH_BATCH_LEASE_TTL_MS_
  };
  PropertiesService.getScriptProperties().setProperty(
    OUTREACH_BATCH_LEASE_PROP_KEY_,
    JSON.stringify(lease)
  );
  return { ok: true, lease: lease };
}

function releaseOutreachBatchLease_(runId) {
  try {
    const current = getOutreachBatchLease_();
    if (!current || !current.runId || !runId || current.runId === runId) {
      PropertiesService.getScriptProperties().deleteProperty(OUTREACH_BATCH_LEASE_PROP_KEY_);
    }
  } catch (e) {}
}

/**
 * Loads durable fallback dispatch guards from Script Properties (tiny bounded cache for rows
 * whose post-dispatch sheet status write failed, crashed mid-flight, or hit an ambiguous error).
 */
function loadOutreachPersistedGuards_() {
  const guards = {};
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(OUTREACH_PERSISTED_GUARDS_PROP_KEY_);
    if (!raw) return guards;
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return guards;

    const cutoff = Date.now() - (45 * 24 * 60 * 60 * 1000);
    for (let k in parsed) {
      const entry = parsed[k];
      if (!entry || typeof entry !== 'object') continue;
      if (entry.recordedAt && Number(entry.recordedAt) < cutoff) continue;
      guards[k] = entry;
    }
  } catch (e) {
    Logger.log('Persist guard read notice: ' + e.message);
  }
  return guards;
}

/**
 * Saves or removes a durable dispatch guard key inside Script Properties (bounded under 9KB).
 * Returns true on confirmed write/delete, false on failure.
 */
function saveOutreachPersistedGuard_(dedupKey, info) {
  if (!dedupKey) return false;
  try {
    const guards = loadOutreachPersistedGuards_();
    if (info === null) {
      if (!Object.prototype.hasOwnProperty.call(guards, dedupKey)) return true;
      delete guards[dedupKey];
    } else {
      guards[dedupKey] = Object.assign({}, info, { recordedAt: Date.now() });
    }

    // Keep newest 50 entries so property value always remains well under the 9KB limit
    const keys = Object.keys(guards);
    if (keys.length > 50) {
      keys.sort(function(a, b) {
        return (Number(guards[b].recordedAt) || 0) - (Number(guards[a].recordedAt) || 0);
      });
      const trimmed = {};
      for (let i = 0; i < 50; i++) {
        trimmed[keys[i]] = guards[keys[i]];
      }
      PropertiesService.getScriptProperties().setProperty(
        OUTREACH_PERSISTED_GUARDS_PROP_KEY_,
        JSON.stringify(trimmed)
      );
      return true;
    }

    PropertiesService.getScriptProperties().setProperty(
      OUTREACH_PERSISTED_GUARDS_PROP_KEY_,
      JSON.stringify(guards)
    );
    return true;
  } catch (e) {
    Logger.log('Persist guard write notice: ' + e.message);
    return false;
  }
}

/**
 * Writes the pre-dispatch in-flight reservation in Script Properties.
 * Returns true on confirmed write, false if PropertiesService fails.
 */
function setOutreachInflightReservation_(payload) {
  try {
    PropertiesService.getScriptProperties().setProperty(
      OUTREACH_INFLIGHT_PROP_KEY_,
      JSON.stringify(payload || {})
    );
    return true;
  } catch (e) {
    Logger.log('In-flight reservation write notice: ' + e.message);
    return false;
  }
}

function getOutreachInflightReservation_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(OUTREACH_INFLIGHT_PROP_KEY_);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return (parsed && parsed.key) ? parsed : null;
  } catch (e) {
    return null;
  }
}

function clearOutreachInflightReservation_(expectedRunId) {
  try {
    if (expectedRunId) {
      const current = getOutreachInflightReservation_();
      if (current && current.runId && current.runId !== expectedRunId) {
        return;
      }
    }
    PropertiesService.getScriptProperties().deleteProperty(OUTREACH_INFLIGHT_PROP_KEY_);
  } catch (e) {}
}

/**
 * Runs inside short ScriptLock at the start of a leased batch to recover safely if an earlier
 * run crashed or timed out mid-dispatch while an in-flight reservation was active.
 */
function recoverStaleOutreachInflightReservation_(ss, sheet, cols) {
  const inflight = getOutreachInflightReservation_();
  if (!inflight) return;

  const rowIndex = Number(inflight.rowIndex) || 0;
  const campId = String(inflight.campaignId || '').trim();
  const email = String(inflight.email || '').trim();
  const dedupKey = String(inflight.key || '').trim().toLowerCase();

  let currentStatus = '';
  let rowMatches = false;

  if (sheet && rowIndex >= 2 && rowIndex <= sheet.getLastRow()) {
    try {
      const rowCamp = cols.campIdCol >= 0
        ? String(sheet.getRange(rowIndex, cols.campIdCol + 1).getValue() || '').trim()
        : '';
      const rowEmail = cols.emailCol >= 0
        ? String(sheet.getRange(rowIndex, cols.emailCol + 1).getValue() || '').trim()
        : '';
      if (rowCamp.toLowerCase() === campId.toLowerCase() && rowEmail.toLowerCase() === email.toLowerCase()) {
        rowMatches = true;
        currentStatus = cols.sendStatusCol >= 0
          ? String(sheet.getRange(rowIndex, cols.sendStatusCol + 1).getValue() || '').trim().toLowerCase()
          : '';
      }
    } catch (e) {}
  }

  const isTerminalStatus = (
    currentStatus === 'sent' ||
    currentStatus === 'draft created' ||
    currentStatus === 'draft created in gmail' ||
    currentStatus === 'pushed to sequencer' ||
    currentStatus === 'suppressed - not sent'
  );

  if (isTerminalStatus) {
    clearOutreachInflightReservation_();
    return;
  }

  const warnText = 'DO NOT AUTO-RETRY: Previous dispatch was interrupted mid-flight (' +
    String(inflight.mode || 'Unknown') + ') — verify mailbox Sent/Drafts before clearing this note to retry.';

  let sheetMarked = false;
  if (rowMatches && cols.sendErrorCol >= 0) {
    try {
      writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, warnText);
      SpreadsheetApp.flush();
      sheetMarked = true;
    } catch (e) {}
  }

  let guardSaved = true;
  if ((!sheetMarked || inflight.isLiveSend) && dedupKey) {
    guardSaved = saveOutreachPersistedGuard_(dedupKey, {
      clientName: String(inflight.clientName || ''),
      campaignId: campId,
      email: email,
      status: 'Uncertain',
      sheetMarked: sheetMarked,
      mode: String(inflight.mode || ''),
      dateIso: String(inflight.dateIso || ''),
      isLiveSend: Boolean(inflight.isLiveSend)
    });
  }

  logSenderExecutionEvent_(
    ss,
    campId || 'UNSPECIFIED',
    'OUTREACH_INFLIGHT_RECOVERED',
    String(inflight.mode || 'Outreach Dispatch'),
    'WARN',
    'Recovered interrupted mid-flight dispatch for ' + (email || 'row ' + rowIndex) +
      '. Blocked automatic retry to prevent duplicate outreach.'
  );

  if (sheetMarked || guardSaved || !rowMatches) {
    clearOutreachInflightReservation_();
  }
}

/**
 * Loads active suppression rules from 6-column "Lists & Settings", strictly
 * honoring Client Scope ('Global' vs. clientName).
 */
function loadSenderSuppressionRules_(ss, clientName) {
  const rules = { domains: {}, emails: {} };
  if (!ss) return rules;
  const sheet = ss.getSheetByName('Lists & Settings');
  if (!sheet || sheet.getLastRow() <= 1) return rules;

  const data = sheet.getDataRange().getValues();
  const targetClientLow = String(clientName || '').trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const listName = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim().toLowerCase();
    const status = String(data[i][2] || '').trim().toLowerCase();
    const rawScope = data[i].length > 3 ? String(data[i][3] || '').trim().toLowerCase() : '';
    const isActive = (status === 'active' || status === 'true' || status === '');

    // Scope check: applies if scope is blank, 'global', 'all', 'agency-wide', or matches clientName
    const isScopeMatch = (
      !rawScope ||
      rawScope === 'global' ||
      rawScope === 'all' ||
      rawScope === 'agency-wide' ||
      (targetClientLow && rawScope === targetClientLow)
    );

    const isSuppression = (
      listName.indexOf('suppression') >= 0 ||
      listName.indexOf('blacklist') >= 0 ||
      listName.indexOf('opt-out') >= 0 ||
      listName.indexOf('opt out') >= 0 ||
      listName.indexOf('unsubscribe') >= 0 ||
      listName.indexOf('competitor') >= 0
    );

    if (isActive && isSuppression && isScopeMatch && val) {
      if (val.indexOf('@') >= 0) {
        rules.emails[val] = true;
      } else {
        rules.domains[val.replace(/^@/, '')] = true;
      }
    }
  }
  return rules;
}

/**
 * Collects already-dispatched (campaignId::email) keys from Prospect Review Queue,
 * EmailEvents, and durable Script Properties fallback guards.
 */
function loadAlreadyDispatchedLookup_(ss, queueData, campIdCol, emailCol, sendStatusCol, persistedGuards) {
  const dispatched = {};

  for (let i = 0; i < queueData.length; i++) {
    const row = queueData[i];
    const cid = campIdCol >= 0 ? String(row[campIdCol] || '').trim().toLowerCase() : '';
    const email = emailCol >= 0 ? String(row[emailCol] || '').trim().toLowerCase() : '';
    const st = sendStatusCol >= 0 ? String(row[sendStatusCol] || '').trim().toLowerCase() : '';
    if (!email) continue;
    if (st === 'sent' || st === 'draft created' || st === 'draft created in gmail' || st === 'pushed to sequencer') {
      dispatched[cid + '::' + email] = true;
    }
  }

  const eventsSheet = ss ? ss.getSheetByName('EmailEvents') : null;
  if (eventsSheet && eventsSheet.getLastRow() > 1) {
    const eData = eventsSheet.getRange(2, 1, eventsSheet.getLastRow() - 1, 8).getValues();
    for (let i = 0; i < eData.length; i++) {
      const cid = String(eData[i][2] || '').trim().toLowerCase();
      const eType = String(eData[i][5] || '').trim().toLowerCase();
      const recip = String(eData[i][7] || '').trim().toLowerCase();
      if (recip && (eType === 'sent' || eType === 'delivered')) {
        dispatched[cid + '::' + recip] = true;
      }
    }
  }

  const guards = persistedGuards || loadOutreachPersistedGuards_();
  for (let k in guards) {
    const g = guards[k];
    if (!g || !g.status) continue;
    const gStatus = String(g.status).toLowerCase();
    if (gStatus === 'sent' || gStatus === 'draft created' || gStatus === 'draft created in gmail' || gStatus === 'pushed to sequencer') {
      dispatched[k] = true;
    }
  }

  return dispatched;
}

/**
 * Reads per-client DAILY_SEND_LIMIT from Agent Settings / Script Properties (defaults to 25).
 * Returns 0 (fail-closed pause) if clientName is unresolved.
 */
function getClientDailySendLimit_(ss, clientName) {
  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) return 0;

  const isLocal = isSenderLocalAgencyClient_(cleanClient);
  const prefix = (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function')
    ? normalizeClientPropertyPrefix_(cleanClient)
    : (!isLocal ? ('CLIENT_' + cleanClient.toUpperCase().replace(/[^A-Z0-9]+/g, '_') + '_') : '');
  const targetKey = isLocal ? 'DAILY_SEND_LIMIT' : (prefix + 'DAILY_SEND_LIMIT');
  const normTarget = targetKey.toUpperCase().replace(/[^A-Z0-9]/g, '');

  function parseLimit(raw) {
    if (raw === '' || raw === null || raw === undefined || raw instanceof Date) return NaN;
    const n = parseInt(String(raw).replace(/[,\s]/g, '').trim(), 10);
    return isFinite(n) && n >= 0 ? n : NaN;
  }

  if (ss) {
    const agentSheet = ss.getSheetByName('Agent Settings');
    if (agentSheet && agentSheet.getLastRow() > 1) {
      const rows = agentSheet.getRange(2, 1, agentSheet.getLastRow() - 1, 3).getValues();
      for (let i = 0; i < rows.length; i++) {
        const k = String(rows[i][1] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        if (k === normTarget) {
          const val = parseLimit(rows[i][2]);
          if (!isNaN(val)) return val;
        }
      }
    }
  }

  const spVal = PropertiesService.getScriptProperties().getProperty(targetKey);
  const parsedSp = parseLimit(spVal);
  if (!isNaN(parsedSp)) return parsedSp;

  return 25;
}

/**
 * Counts how many live sends occurred today for clientName across EmailEvents,
 * Prospect Review Queue, and durable Script Properties fallback guards.
 */
function countClientSendsToday_(ss, clientName, queueData, campIdCol, emailCol, sendStatusCol, sentAtCol, persistedGuards) {
  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const clientLow = String(clientName || '').trim().toLowerCase();
  if (!clientLow) return 0;

  const seenSent = {};

  const eventsSheet = ss ? ss.getSheetByName('EmailEvents') : null;
  if (eventsSheet && eventsSheet.getLastRow() > 1) {
    const eData = eventsSheet.getRange(2, 1, eventsSheet.getLastRow() - 1, 8).getValues();
    for (let i = 0; i < eData.length; i++) {
      const rowClient = String(eData[i][1] || '').trim().toLowerCase();
      const rowCid = String(eData[i][2] || '').trim().toLowerCase();
      const eType = String(eData[i][5] || '').trim().toLowerCase();
      const rawDate = eData[i][6];
      const recip = String(eData[i][7] || '').trim().toLowerCase();
      if (eType !== 'sent' || rowClient !== clientLow || !rawDate) continue;
      const d = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      if (isNaN(d.getTime())) continue;
      if (Utilities.formatDate(d, tz, 'yyyy-MM-dd') === todayIso) {
        seenSent[rowCid + '::' + recip] = true;
      }
    }
  }

  if (queueData && sentAtCol >= 0 && sendStatusCol >= 0) {
    const campClientCache = {};
    for (let i = 0; i < queueData.length; i++) {
      const row = queueData[i];
      const st = String(row[sendStatusCol] || '').trim().toLowerCase();
      if (st !== 'sent' && st !== 'pushed to sequencer') continue;
      const rawSentAt = row[sentAtCol];
      if (!rawSentAt) continue;

      let rowDateIso = '';
      if (rawSentAt instanceof Date) {
        rowDateIso = Utilities.formatDate(rawSentAt, tz, 'yyyy-MM-dd');
      } else if (typeof rawSentAt === 'string') {
        const trimmed = rawSentAt.trim();
        if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) {
          rowDateIso = trimmed.slice(0, 10);
        } else {
          const parsedStrDate = new Date(trimmed);
          if (!isNaN(parsedStrDate.getTime())) {
            rowDateIso = Utilities.formatDate(parsedStrDate, tz, 'yyyy-MM-dd');
          }
        }
      } else {
        const d = new Date(rawSentAt);
        if (!isNaN(d.getTime())) {
          rowDateIso = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
        }
      }
      if (rowDateIso !== todayIso) continue;

      const cid = campIdCol >= 0 ? String(row[campIdCol] || '').trim() : '';
      const cidCacheKey = cid.toLowerCase();
      if (!Object.prototype.hasOwnProperty.call(campClientCache, cidCacheKey)) {
        campClientCache[cidCacheKey] = (typeof resolveCampaignClientName_ === 'function')
          ? String(resolveCampaignClientName_(cid, '', ss, { throwOnMismatch: false }) || '').trim().toLowerCase()
          : '';
      }
      const rowClient = campClientCache[cidCacheKey];
      if (rowClient && rowClient === clientLow) {
        const email = emailCol >= 0 ? String(row[emailCol] || '').trim().toLowerCase() : ('row-' + i);
        seenSent[cidCacheKey + '::' + email] = true;
      }
    }
  }

  const guards = persistedGuards || loadOutreachPersistedGuards_();
  for (let k in guards) {
    const g = guards[k];
    if (!g || !g.isLiveSend) continue;
    if (String(g.clientName || '').trim().toLowerCase() !== clientLow) continue;
    if (String(g.dateIso || '') !== todayIso) continue;
    seenSent[k] = true;
  }

  return Object.keys(seenSent).length;
}

/**
 * Builds the column map for Prospect Review Queue.
 */
function mapSenderQueueColumns_(headers) {
  return {
    campIdCol: findSenderHeaderCol_(headers, ['Campaign ID']),
    emailCol: findSenderHeaderCol_(headers, ['Business Email', 'Email Address', 'Email']),
    approvedSubjectCol: findSenderHeaderCol_(headers, ['Approved Email Subject']),
    subjectCol: findSenderHeaderCol_(headers, ['Draft Subject', 'Email Subject', 'Subject']),
    approvedBodyCol: findSenderHeaderCol_(headers, ['Approved Email Body']),
    bodyCol: findSenderHeaderCol_(headers, ['Draft Email', 'Email Body', 'Body']),
    humanApprCol: findSenderHeaderCol_(headers, ['Human Approval Status']),
    reviewStatusCol: findSenderHeaderCol_(headers, ['Review Status']),
    sendStatusCol: findSenderHeaderCol_(headers, ['Send Status']),
    sentAtCol: findSenderHeaderCol_(headers, ['Sent At']),
    dispatchModeCol: findSenderHeaderCol_(headers, ['Dispatch Mode']),
    threadMsgIdCol: findSenderHeaderCol_(headers, ['Thread / Message ID', 'Message ID']),
    draftCreatedAtCol: findSenderHeaderCol_(headers, ['Draft Created At']),
    sendErrorCol: findSenderHeaderCol_(headers, ['Send Error', 'Last Error']),
    leadNameCol: findSenderHeaderCol_(headers, ['Name', 'Persona Name']),
    companyCol: findSenderHeaderCol_(headers, ['Company Name']),
    complianceCol: findSenderHeaderCol_(headers, ['Compliance Status']),
    suppressionCol: findSenderHeaderCol_(headers, ['Suppression Check']),
    verifStatusCol: findSenderHeaderCol_(headers, ['Email Verification Status', 'Verification Status']),
    verifDateCol: findSenderHeaderCol_(headers, ['Email Verification Date', 'Verification Date', 'Verified Date', 'Verified At']),
    reviewedAtCol: findSenderHeaderCol_(headers, ['Reviewed At', 'Approved At', 'Review Date']),
    titleCol: findSenderHeaderCol_(headers, ['Title']),
    industryCol: findSenderHeaderCol_(headers, ['Industry']),
    personaTypeCol: findSenderHeaderCol_(headers, ['Persona Type']),
    seqStepCol: findSenderHeaderCol_(headers, ['Sequence Step']),
    seqStatusCol: findSenderHeaderCol_(headers, ['Sequence Status']),
    nextDueCol: findSenderHeaderCol_(headers, ['Next Follow-Up Due']),
    seqNoteCol: findSenderHeaderCol_(headers, ['Reply / Sequence Note'])
  };
}

/**
 * Finds the current 1-based row index of item in Prospect Review Queue (healing if rows shifted mid-batch).
 */
function locateQueueRowIndex_(sheet, cols, item) {
  if (!sheet || !item) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const targetCamp = String(item.campaignId || '').trim().toLowerCase();
  const targetEmail = String(item.email || '').trim().toLowerCase();
  const candidateRow = Number(item.rowIndex) || 0;

  if (candidateRow >= 2 && candidateRow <= lastRow && cols.campIdCol >= 0 && cols.emailCol >= 0) {
    const rowCamp = String(sheet.getRange(candidateRow, cols.campIdCol + 1).getValue() || '').trim().toLowerCase();
    const rowEmail = String(sheet.getRange(candidateRow, cols.emailCol + 1).getValue() || '').trim().toLowerCase();
    if (rowCamp === targetCamp && rowEmail === targetEmail) {
      return candidateRow;
    }
  }

  if (cols.campIdCol >= 0 && cols.emailCol >= 0) {
    const maxColNeeded = Math.max(cols.campIdCol, cols.emailCol) + 1;
    const vals = sheet.getRange(2, 1, lastRow - 1, maxColNeeded).getValues();
    for (let r = 0; r < vals.length; r++) {
      const rc = String(vals[r][cols.campIdCol] || '').trim().toLowerCase();
      const re = String(vals[r][cols.emailCol] || '').trim().toLowerCase();
      if (rc === targetCamp && re === targetEmail) {
        return r + 2;
      }
    }
  }

  return -1;
}

/**
 * Re-validates live row eligibility inside Step B's short ScriptLock right before reserving and sending,
 * catching concurrent status edits, verification expirations, or hard-bounce/opt-out suppressions.
 */
function checkLiveQueueRowEligibility_(spreadsheet, sheet, cols, rowIndex, item, clientName) {
  if (!sheet || rowIndex < 2 || rowIndex > sheet.getLastRow()) {
    return { eligible: false, reason: 'missing_row' };
  }

  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  const emailLow = String(item.email || '').trim().toLowerCase();
  const approvedBody = cols.approvedBodyCol >= 0 ? String(row[cols.approvedBodyCol] || '').trim() : '';
  const baseBody = cols.bodyCol >= 0 ? String(row[cols.bodyCol] || '').trim() : '';
  const liveBody = approvedBody || baseBody;

  const humanAppr = cols.humanApprCol >= 0 ? String(row[cols.humanApprCol] || '').trim().toLowerCase() : '';
  const reviewStatus = cols.reviewStatusCol >= 0 ? String(row[cols.reviewStatusCol] || '').trim().toLowerCase() : '';
  const sendStatus = cols.sendStatusCol >= 0 ? String(row[cols.sendStatusCol] || '').trim().toLowerCase() : '';
  const sendError = cols.sendErrorCol >= 0 ? String(row[cols.sendErrorCol] || '').trim() : '';
  const compStatus = cols.complianceCol >= 0 ? String(row[cols.complianceCol] || '').trim().toLowerCase() : '';
  const suppCheck = cols.suppressionCol >= 0 ? String(row[cols.suppressionCol] || '').trim().toLowerCase() : '';
  const verifStatusClean = cols.verifStatusCol >= 0 ? String(row[cols.verifStatusCol] || '').trim().toLowerCase() : '';

  const isRejected = (humanAppr.startsWith('rejected') || reviewStatus === 'rejected');
  const isApproved = !isRejected && (
    humanAppr.startsWith('approved') ||
    reviewStatus === 'approved' ||
    reviewStatus === 'approved for outreach'
  );
  const isAlreadySent = (
    sendStatus === 'sent' ||
    sendStatus === 'draft created' ||
    sendStatus === 'draft created in gmail' ||
    sendStatus === 'pushed to sequencer' ||
    sendStatus === 'suppressed - not sent'
  );

  if (!liveBody || !isApproved || isAlreadySent || isBlockedUncertainSendError_(sendError)) {
    return { eligible: false, reason: 'status_changed' };
  }

  // 1. Suppression checks (client-scoped)
  const suppressionRules = loadSenderSuppressionRules_(spreadsheet, clientName);
  const emailDomain = emailLow.indexOf('@') >= 0 ? emailLow.split('@')[1] : '';
  let blockReason = '';
  if (compStatus.indexOf('failed') >= 0 || suppCheck.indexOf('blocked') >= 0) {
    blockReason = 'Blocked: Compliance/Suppression status failed';
  } else if (verifStatusClean === 'invalid') {
    blockReason = 'Blocked: Email verification status is invalid';
  } else if (suppressionRules.emails[emailLow]) {
    blockReason = 'Blocked: Email is on active suppression list in Lists & Settings';
  } else if (emailDomain && suppressionRules.domains[emailDomain]) {
    blockReason = 'Blocked: Domain is on active suppression list in Lists & Settings';
  }

  if (blockReason) {
    return { eligible: false, reason: 'suppressed', blockReason: blockReason };
  }

  // 2. Unverified Email & 90-Day TTL Gate
  if (!verifStatusClean || verifStatusClean === 'unverified') {
    return { eligible: false, reason: 'verification_required', blockReason: 'Verification Required' };
  }

  const verifDateRaw = cols.verifDateCol >= 0 ? row[cols.verifDateCol] : null;
  if (isEmailVerificationExpired_(verifDateRaw, EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_)) {
    return {
      eligible: false,
      reason: 'verification_expired',
      blockReason: 'Verification expired (>90 days) — re-verify email first'
    };
  }

  return { eligible: true, sendError: sendError };
}

/**
 * Scans Prospect Review Queue into an eligible dispatch batch.
 * Blocks unverified emails ('Verification Required') and expired verifications (>90d),
 * while mutating blocked suppression/duplicate rows inside short ScriptLock.
 */
function buildOutreachQueueSnapshot_(spreadsheet, sheet, cols, activeCampLow, mutateBlockedRows, clientName) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) {
    return {
      data: [],
      queueToProcess: [],
      otherCampaignReadyCount: 0,
      blockedSuppressedCount: 0,
      duplicateBlockedCount: 0,
      blockedUncertainCount: 0,
      pausedVerificationCount: 0,
      persistedGuards: {}
    };
  }

  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const suppressionRules = loadSenderSuppressionRules_(spreadsheet, clientName);
  const persistedGuards = loadOutreachPersistedGuards_();
  const dispatchedLookup = loadAlreadyDispatchedLookup_(
    spreadsheet,
    data,
    cols.campIdCol,
    cols.emailCol,
    cols.sendStatusCol,
    persistedGuards
  );

  const batchSeenKeys = {};
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  const queueToProcess = [];
  let otherCampaignReadyCount = 0;
  let blockedSuppressedCount = 0;
  let duplicateBlockedCount = 0;
  let blockedUncertainCount = 0;
  let pausedVerificationCount = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const rowIndex = i + 2;
    const email = cols.emailCol >= 0 ? String(row[cols.emailCol] || '').trim() : '';
    const emailLow = email.toLowerCase();
    const approvedBody = cols.approvedBodyCol >= 0 ? String(row[cols.approvedBodyCol] || '').trim() : '';
    const baseBody = cols.bodyCol >= 0 ? String(row[cols.bodyCol] || '').trim() : '';
    const body = approvedBody || baseBody;

    const approvedSubj = cols.approvedSubjectCol >= 0 ? String(row[cols.approvedSubjectCol] || '').trim() : '';
    const baseSubj = cols.subjectCol >= 0 ? String(row[cols.subjectCol] || '').trim() : '';
    const subject = approvedSubj || baseSubj || 'Introduction';

    const humanAppr = cols.humanApprCol >= 0 ? String(row[cols.humanApprCol] || '').trim().toLowerCase() : '';
    const reviewStatus = cols.reviewStatusCol >= 0 ? String(row[cols.reviewStatusCol] || '').trim().toLowerCase() : '';
    const sendStatus = cols.sendStatusCol >= 0 ? String(row[cols.sendStatusCol] || '').trim().toLowerCase() : '';
    const sendError = cols.sendErrorCol >= 0 ? String(row[cols.sendErrorCol] || '').trim() : '';
    const campaignId = cols.campIdCol >= 0 ? String(row[cols.campIdCol] || '').trim() : '';

    const isRejected = (humanAppr.startsWith('rejected') || reviewStatus === 'rejected');
    const isApproved = !isRejected && (
      humanAppr.startsWith('approved') ||
      reviewStatus === 'approved' ||
      reviewStatus === 'approved for outreach'
    );
    const isAlreadySent = (
      sendStatus === 'sent' ||
      sendStatus === 'draft created' ||
      sendStatus === 'draft created in gmail' ||
      sendStatus === 'pushed to sequencer' ||
      sendStatus === 'suppressed - not sent'
    );

    if (!email || !body || !isApproved || isAlreadySent) continue;

    // 1. Active Campaign Scope Guard
    if (campaignId.toLowerCase() !== activeCampLow) {
      otherCampaignReadyCount++;
      continue;
    }

    const dedupKey = campaignId.toLowerCase() + '::' + emailLow;
    const guard = persistedGuards[dedupKey];

    // 2. Self-heal confirmed prior dispatch if a previous run's Send Status write failed
    if (guard && guard.status && guard.status !== 'Uncertain') {
      duplicateBlockedCount++;
      if (mutateBlockedRows && cols.sendStatusCol >= 0) {
        try {
          writeSenderCellWithRetry_(sheet, rowIndex, cols.sendStatusCol, guard.status);
          if (cols.sendErrorCol >= 0 && isBlockedUncertainSendError_(sendError)) {
            writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, '');
          }
        } catch (healErr) {}
      }
      continue;
    }

    // 3. Guard interrupted/ambiguous rows (human can clear Send Error after verifying mailbox to retry)
    if (isBlockedUncertainSendError_(sendError)) {
      blockedUncertainCount++;
      continue;
    } else if (guard && guard.status === 'Uncertain') {
      if (guard.sheetMarked === false) {
        if (mutateBlockedRows && cols.sendErrorCol >= 0) {
          try {
            const healWarn = 'DO NOT AUTO-RETRY: Previous dispatch had an uncertain/interrupted outcome (' +
              String(guard.mode || 'Unknown') + (guard.dateIso ? ', ' + guard.dateIso : '') +
              ') — verify mailbox Sent/Drafts before clearing this note to retry.';
            writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, healWarn);
            guard.sheetMarked = true;
            saveOutreachPersistedGuard_(dedupKey, guard);
          } catch (healWarnErr) {}
        }
        blockedUncertainCount++;
        continue;
      }
      // User manually cleared the Send Error warning note on a sheet-marked Uncertain row -> allow retry
      delete persistedGuards[dedupKey];
      if (mutateBlockedRows) {
        saveOutreachPersistedGuard_(dedupKey, null);
      }
    }

    // 4. Runtime Suppression & Invalid-Email Guard
    const compStatus = cols.complianceCol >= 0 ? String(row[cols.complianceCol] || '').trim().toLowerCase() : '';
    const suppCheck = cols.suppressionCol >= 0 ? String(row[cols.suppressionCol] || '').trim().toLowerCase() : '';
    const verifStatusClean = cols.verifStatusCol >= 0 ? String(row[cols.verifStatusCol] || '').trim().toLowerCase() : '';
    const emailDomain = emailLow.indexOf('@') >= 0 ? emailLow.split('@')[1] : '';

    let blockReason = '';
    if (!emailRegex.test(emailLow)) {
      blockReason = 'Blocked: Invalid email syntax';
    } else if (compStatus.indexOf('failed') >= 0 || suppCheck.indexOf('blocked') >= 0) {
      blockReason = 'Blocked: Compliance/Suppression status failed';
    } else if (verifStatusClean === 'invalid') {
      blockReason = 'Blocked: Email verification status is invalid';
    } else if (rolePrefixes.some(function(pre) { return emailLow.indexOf(pre) === 0; })) {
      blockReason = 'Blocked: Role-based email prefix';
    } else if (suppressionRules.emails[emailLow]) {
      blockReason = 'Blocked: Email is on active suppression list in Lists & Settings';
    } else if (emailDomain && suppressionRules.domains[emailDomain]) {
      blockReason = 'Blocked: Domain is on active suppression list in Lists & Settings';
    }

    if (blockReason) {
      blockedSuppressedCount++;
      if (mutateBlockedRows) {
        if (cols.sendStatusCol >= 0) writeSenderCellWithRetry_(sheet, rowIndex, cols.sendStatusCol, 'Suppressed - Not Sent');
        if (cols.sendErrorCol >= 0) writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, blockReason);
      }
      continue;
    }

    // 5. Unverified Email & 90-Day Verification TTL Gate
    let verifNote = '';
    if (!verifStatusClean || verifStatusClean === 'unverified') {
      verifNote = 'Verification Required';
    } else {
      const verifDateRaw = cols.verifDateCol >= 0 ? row[cols.verifDateCol] : null;
      if (isEmailVerificationExpired_(verifDateRaw, EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_)) {
        verifNote = 'Verification expired (>90 days) — re-verify email first';
      }
    }

    if (verifNote) {
      pausedVerificationCount++;
      if (mutateBlockedRows && cols.sendErrorCol >= 0) {
        if (sendError !== verifNote) {
          try { writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, verifNote); } catch (eVerifNote) {}
        }
      }
      continue;
    }

    // 6. Duplicate-Send Protection (per Campaign + Recipient)
    if (dispatchedLookup[dedupKey] || batchSeenKeys[dedupKey]) {
      duplicateBlockedCount++;
      if (mutateBlockedRows) {
        if (cols.sendStatusCol >= 0) writeSenderCellWithRetry_(sheet, rowIndex, cols.sendStatusCol, 'Suppressed - Not Sent');
        if (cols.sendErrorCol >= 0) writeSenderCellWithRetry_(sheet, rowIndex, cols.sendErrorCol, 'Blocked: Duplicate recipient already dispatched in this campaign');
      }
      continue;
    }
    batchSeenKeys[dedupKey] = true;

    queueToProcess.push({
      rowIndex: rowIndex,
      campaignId: campaignId,
      email: email,
      dedupKey: dedupKey,
      subject: subject,
      body: body,
      leadName: cols.leadNameCol >= 0 ? String(row[cols.leadNameCol] || '') : '',
      companyName: cols.companyCol >= 0 ? String(row[cols.companyCol] || '') : '',
      initialSendError: sendError
    });
  }

  return {
    data: data,
    queueToProcess: queueToProcess,
    otherCampaignReadyCount: otherCampaignReadyCount,
    blockedSuppressedCount: blockedSuppressedCount,
    duplicateBlockedCount: duplicateBlockedCount,
    blockedUncertainCount: blockedUncertainCount,
    pausedVerificationCount: pausedVerificationCount,
    persistedGuards: persistedGuards
  };
}

/**
 * Core outreach processor.
 * Uses OUTREACH_BATCH_LEASE to prevent overlapping outreach runs while holding
 * ScriptLock ONLY for short atomic sheet/property checkpoints (Steps A, B, D, E),
 * never across pacing sleeps or external network/Gmail provider calls.
 *
 * @param {boolean} forceDrafts When true, routes all approved prospects to Drafts Only mode
 */
function processOutreachQueue_(forceDrafts, options) {
  const opts = options || {};
  const suppressUi = Boolean(opts.silent);
  let ui = null;
  if (!suppressUi) {
    try {
      ui = SpreadsheetApp.getUi();
    } catch (e) {}
  }

  if (typeof dispatchOutreach_ !== 'function' ||
      typeof getCampaignSenderSettings_ !== 'function' ||
      typeof appendCaslOptOutFooter_ !== 'function' ||
      typeof isMicrosoft365Provider_ !== 'function') {
    const depMsg = 'EmailDispatchers.js is not loaded yet. Please add EmailDispatchers.js to your Apps Script project before running outreach.';
    if (ui) ui.alert('Missing EmailDispatchers.js', depMsg, ui.ButtonSet.OK);
    else Logger.log(depMsg);
    return { success: false, count: 0, message: depMsg };
  }

  const spreadsheet = getSenderSpreadsheet_();
  if (!spreadsheet) {
    Logger.log('Error: Active spreadsheet not accessible.');
    return { success: false, count: 0, message: 'Active spreadsheet not accessible.' };
  }

  const activeCampaignId = String(
    opts.campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || ''
  ).trim();
  const activeCampLow = activeCampaignId.toLowerCase();

  // Fail closed if no Active Campaign is selected (never bypass the Active Campaign Scope Guard)
  if (!activeCampLow) {
    const noCampMsg = 'No Active Campaign is set in Dashboard B2 or Campaign Configuration. Select and save an Active Campaign in the Control Panel before dispatching outreach.';
    logSenderExecutionEvent_(spreadsheet, 'UNSPECIFIED', 'SERVICE_BYPASSED', 'Active Campaign Guard', 'ERROR', noCampMsg);
    if (ui) ui.alert('Active Campaign Required', noCampMsg, ui.ButtonSet.OK);
    else Logger.log(noCampMsg);
    return { success: false, count: 0, message: noCampMsg };
  }

  // Fail closed if active campaign ownership cannot be verified
  let verifiedActiveClient = '';
  try {
    verifiedActiveClient = (typeof resolveCampaignClientName_ === 'function')
      ? resolveCampaignClientName_(activeCampaignId, '', spreadsheet, { throwOnUnresolved: true, throwOnMismatch: true })
      : '';
    if (!verifiedActiveClient) {
      throw new Error('Campaign "' + activeCampaignId + '" has no verifiable Client / Owner.');
    }
  } catch (ownErr) {
    const ownMsg = String(ownErr && ownErr.message ? ownErr.message : ownErr);
    logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'SERVICE_BYPASSED', 'Ownership Guard', 'ERROR', ownMsg);
    if (ui) ui.alert('Campaign Ownership Blocked', ownMsg, ui.ButtonSet.OK);
    else Logger.log('Campaign Ownership Blocked: ' + ownMsg);
    return { success: false, count: 0, message: ownMsg };
  }

  if (typeof assertCampaignRunnable_ === 'function') {
    try {
      assertCampaignRunnable_(spreadsheet, activeCampaignId, {
        allowDraft: true,
        actionLabel: forceDrafts ? 'Outreach Draft Creation' : 'Outreach Dispatch'
      });
    } catch (guardErr) {
      const guardMsg = String(guardErr && guardErr.message ? guardErr.message : guardErr);
      logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'CAMPAIGN_STATUS_BLOCKED', 'Campaign Status Guard', 'WARN', '[' + verifiedActiveClient + '] ' + guardMsg);
      if (ui) ui.alert('Outreach Blocked', guardMsg, ui.ButtonSet.OK);
      else Logger.log('Outreach Blocked: ' + guardMsg);
      return { success: false, count: 0, message: guardMsg };
    }
  }

  const sheet = spreadsheet.getSheetByName('Prospect Review Queue');
  if (!sheet) {
    if (ui) ui.alert('Prospect Review Queue sheet not found.');
    else Logger.log('Prospect Review Queue sheet not found.');
    return { success: false, count: 0, message: 'Prospect Review Queue sheet not found.' };
  }

  const initialLastRow = sheet.getLastRow();
  if (initialLastRow < 2) {
    const emptyMsg = 'No prospects found in Prospect Review Queue.';
    if (ui) ui.alert(emptyMsg);
    else Logger.log(emptyMsg);
    return { success: true, count: 0, message: emptyMsg };
  }

  if (!hasAllReviewQueueTrackingColumns_(sheet)) {
    const hdrLock = LockService.getScriptLock();
    if (hdrLock.tryLock(5000)) {
      try {
        ensureReviewQueueTrackingColumns_(sheet);
        SpreadsheetApp.flush();
      } finally {
        try { hdrLock.releaseLock(); } catch (eHdrUnlock) {}
      }
    }
  }

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const cols = mapSenderQueueColumns_(headers);

  // Interactive UI confirmation happens BEFORE acquiring any lock or lease so human response
  // delay never blocks other operations. Read-only preview only; authoritative re-scan happens in Step A.
  if (ui) {
    const preview = buildOutreachQueueSnapshot_(spreadsheet, sheet, cols, activeCampLow, false, verifiedActiveClient);
    if (preview.queueToProcess.length === 0) {
      let noReadyMsg = 'No approved prospects are pending outreach for active campaign "' + activeCampaignId + '".\n\n';
      if (preview.otherCampaignReadyCount > 0) {
        noReadyMsg += '• Note: ' + preview.otherCampaignReadyCount + ' approved prospect(s) exist in other campaigns and were safely excluded. Switch campaigns in the Control Panel to process them.\n';
      }
      if (preview.pausedVerificationCount > 0) {
        noReadyMsg += '• Paused by Verification Guard (Unverified or Expired >90d): ' + preview.pausedVerificationCount + ' (Verify email via top menu or sidebar before sending)\n';
      }
      if (preview.blockedSuppressedCount > 0) {
        noReadyMsg += '• Blocked by Suppression/Invalid guard: ' + preview.blockedSuppressedCount + '\n';
      }
      if (preview.duplicateBlockedCount > 0) {
        noReadyMsg += '• Blocked as duplicates already sent in this campaign: ' + preview.duplicateBlockedCount + '\n';
      }
      if (preview.blockedUncertainCount > 0) {
        noReadyMsg += '• Paused by interrupted/ambiguous-dispatch guard (see "Send Error"): ' + preview.blockedUncertainCount + '\n';
      }
      noReadyMsg += '\nTo approve a prospect:\n' +
        '1. Set Human Approval Status or Review Status to "Approved"\n' +
        '2. Ensure Send Status is "Queued" or "Draft Failed"\n' +
        '3. Ensure Business Email is verified within 90 days and Subject/Body are filled.';
      if (!opts.suppressEmptyAlert) {
        ui.alert('No Prospects Ready', noReadyMsg, ui.ButtonSet.OK);
      }
      return { success: true, count: 0, noReady: true, message: noReadyMsg };
    }

    let previewConfig;
    try {
      previewConfig = getCampaignSenderSettings_(spreadsheet, preview.queueToProcess[0].campaignId);
    } catch (previewCfgErr) {
      const pCfgMsg = String(previewCfgErr && previewCfgErr.message ? previewCfgErr.message : previewCfgErr);
      logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'SERVICE_BYPASSED', 'Sender Ownership Guard', 'ERROR', pCfgMsg);
      ui.alert('Sender Configuration Blocked', pCfgMsg, ui.ButtonSet.OK);
      return { success: false, count: 0, message: pCfgMsg };
    }

    const previewProv = String(previewConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
    const previewMode = forceDrafts
      ? (isMicrosoft365Provider_(previewProv.toLowerCase()) ? 'Microsoft 365 (Drafts Only)' : 'Workspace Gmail (Drafts Only)')
      : previewProv;
    const isPreviewLive = previewMode.toLowerCase().indexOf('draft') < 0;
    if (isPreviewLive && typeof assertCampaignRunnable_ === 'function') {
      try {
        assertCampaignRunnable_(spreadsheet, activeCampaignId, {
          allowDraft: false,
          actionLabel: 'Live Outreach Sending'
        });
      } catch (liveGuardErr) {
        const liveGuardMsg = String(liveGuardErr && liveGuardErr.message ? liveGuardErr.message : liveGuardErr);
        logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'CAMPAIGN_STATUS_BLOCKED', previewMode, 'WARN', '[' + verifiedActiveClient + '] ' + liveGuardMsg);
        ui.alert('Live Outreach Blocked', liveGuardMsg, ui.ButtonSet.OK);
        return { success: false, count: 0, message: liveGuardMsg };
      }
    }
    const previewCap = getClientDailySendLimit_(spreadsheet, previewConfig.clientName);
    const previewUsed = countClientSendsToday_(
      spreadsheet,
      previewConfig.clientName,
      preview.data,
      cols.campIdCol,
      cols.emailCol,
      cols.sendStatusCol,
      cols.sentAtCol,
      preview.persistedGuards
    );

    const modeLabel = forceDrafts ? 'Safe Mode: Drafts Only' : ('Configured Channel: ' + previewMode);
    let confirmMsg =
      'Mode: ' + modeLabel + '\n' +
      'Active Campaign: ' + activeCampaignId + '\n' +
      'Client / Owner: ' + previewConfig.clientName + '\n' +
      (previewConfig.senderEmail ? ('Sender Mailbox: ' + previewConfig.senderEmail + '\n') : '') +
      'Prospects to process: ' + preview.queueToProcess.length + '\n';

    if (isPreviewLive) {
      confirmMsg += 'Daily Send Limit: ' + previewUsed + ' / ' + previewCap + ' sent today (' + Math.max(0, previewCap - previewUsed) + ' remaining)\n';
      const previewModeLow = previewMode.toLowerCase();
      if (previewModeLow.indexOf('smartlead') >= 0 ||
          previewModeLow.indexOf('instantly') >= 0 ||
          previewModeLow.indexOf('webhook') >= 0 ||
          previewModeLow.indexOf('custom') >= 0) {
        confirmMsg += '⚠️ Note: Deliverability, bounces, replies, opt-outs & follow-ups are NOT synced automatically for ' + previewMode + ' yet — manage stops/reporting inside ' + previewMode + '.\n';
      }
    }
    if (preview.otherCampaignReadyCount > 0) {
      confirmMsg += '• Excluded from other campaigns: ' + preview.otherCampaignReadyCount + '\n';
    }
    if (preview.pausedVerificationCount > 0) {
      confirmMsg += '• Paused (Verification Required or Expired >90d): ' + preview.pausedVerificationCount + '\n';
    }
    if (preview.blockedSuppressedCount > 0) {
      confirmMsg += '• Blocked (Suppressed/Invalid): ' + preview.blockedSuppressedCount + '\n';
    }
    if (preview.duplicateBlockedCount > 0) {
      confirmMsg += '• Blocked (Duplicates): ' + preview.duplicateBlockedCount + '\n';
    }
    if (preview.blockedUncertainCount > 0) {
      confirmMsg += '• Paused (Needs Mailbox Check in "Send Error"): ' + preview.blockedUncertainCount + '\n';
    }
    confirmMsg += '\nDo you want to proceed?';

    const confirm = ui.alert(
      isPreviewLive ? 'Confirm LIVE Outreach Dispatch' : 'Confirm Safe Draft Creation',
      confirmMsg,
      ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) {
      return { success: false, count: 0, cancelled: true, message: 'Cancelled by user.' };
    }
  }

  const batchRunId = 'RUN-' + Utilities.getUuid().slice(0, 12).toUpperCase();
  const runStartMs = Date.now();
  let leaseHeld = false;
  let ranBatchLoop = false;
  let abortBatchEarly = false;

  let successCount = 0;
  let failCount = 0;
  let ambiguousFailCount = 0;
  let pausedByLimitCount = 0;
  let pausedVerificationCount = 0;
  let stoppedByTimeBudgetCount = 0;
  let stoppedByLeaseOrLockCount = 0;
  let pausedAfterReserveFailCount = 0;
  let postWriteWarnCount = 0;
  let otherCampaignReadyCount = 0;
  let blockedSuppressedCount = 0;
  let duplicateBlockedCount = 0;
  let blockedUncertainCount = 0;
  let effectiveMode = 'Workspace Gmail (Drafts Only)';
  let isLiveSendRun = false;
  let primaryClient = verifiedActiveClient;
  let completionAlertTitle = '';
  let completionAlertBody = '';

  try {
    // =========================================================================
    // STEP A (Short ScriptLock): Acquire Batch Lease, Recover & Snapshot Queue
    // =========================================================================
    let snapshot = null;
    let queueToProcess = [];
    let campaignSettingsCache = {};
    let clientSendLimits = {};
    let clientSendsUsedToday = {};

    const stepALock = LockService.getScriptLock();
    if (!stepALock.tryLock(10000)) {
      const busyMsg = 'Spreadsheet lock is currently busy. Please wait a moment and try again.';
      logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'OUTREACH_LOCK_BUSY', forceDrafts ? 'Drafts Only' : 'Outreach Dispatch', 'WARN', '[' + verifiedActiveClient + '] ' + busyMsg);
      completionAlertTitle = 'Outreach Dispatch Busy';
      completionAlertBody = busyMsg;
      abortBatchEarly = true;
    } else {
      try {
        const leaseAcquire = acquireOrRenewOutreachBatchLease_(
          batchRunId,
          verifiedActiveClient,
          activeCampaignId,
          forceDrafts ? 'Drafts Only' : 'Outreach Dispatch'
        );
        if (!leaseAcquire.ok) {
          const holder = leaseAcquire.holder || {};
          const busyMsg = 'Another outreach dispatch is currently running' +
            (holder.campaignId ? (' (' + holder.campaignId + ')') : '') +
            '. Please wait for it to finish before starting a new run.';
          logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'OUTREACH_LOCK_BUSY', forceDrafts ? 'Drafts Only' : 'Outreach Dispatch', 'WARN', '[' + verifiedActiveClient + '] ' + busyMsg);
          completionAlertTitle = 'Outreach Dispatch In Progress';
          completionAlertBody = busyMsg;
          abortBatchEarly = true;
        } else {
          leaseHeld = true;

          SpreadsheetApp.flush();
          recoverStaleOutreachInflightReservation_(spreadsheet, sheet, cols);

          snapshot = buildOutreachQueueSnapshot_(spreadsheet, sheet, cols, activeCampLow, true, verifiedActiveClient);
          const data = snapshot.data;
          queueToProcess = snapshot.queueToProcess;
          otherCampaignReadyCount = snapshot.otherCampaignReadyCount;
          blockedSuppressedCount = snapshot.blockedSuppressedCount;
          duplicateBlockedCount = snapshot.duplicateBlockedCount;
          blockedUncertainCount = snapshot.blockedUncertainCount;
          pausedVerificationCount = snapshot.pausedVerificationCount;

          if (queueToProcess.length === 0) {
            if (blockedSuppressedCount > 0 || duplicateBlockedCount > 0 || blockedUncertainCount > 0 || pausedVerificationCount > 0) {
              logSenderExecutionEvent_(
                spreadsheet,
                activeCampaignId,
                'OUTREACH_SUPPRESSION_BLOCKED',
                forceDrafts ? 'Drafts Only' : 'Outreach Dispatch',
                'WARN',
                '[' + verifiedActiveClient + '] 0 dispatched — Blocked by Suppression/Invalid: ' + blockedSuppressedCount +
                  ', Paused (Verification Required/Expired): ' + pausedVerificationCount +
                  ', Blocked Duplicates: ' + duplicateBlockedCount +
                  ', Interrupted/Ambiguous Guard: ' + blockedUncertainCount
              );
            }

            let msg = 'No approved prospects are pending outreach for active campaign "' + activeCampaignId + '".\n\n';
            if (otherCampaignReadyCount > 0) {
              msg += '• Note: ' + otherCampaignReadyCount + ' approved prospect(s) exist in other campaigns and were safely excluded.\n';
            }
            if (pausedVerificationCount > 0) {
              msg += '• Paused by Verification Guard (Unverified or Expired >90d): ' + pausedVerificationCount + ' (Verify email via top menu or sidebar before sending)\n';
            }
            if (blockedSuppressedCount > 0) {
              msg += '• Blocked by Suppression/Invalid guard: ' + blockedSuppressedCount + '\n';
            }
            if (duplicateBlockedCount > 0) {
              msg += '• Blocked as duplicates already sent in this campaign: ' + duplicateBlockedCount + '\n';
            }
            if (blockedUncertainCount > 0) {
              msg += '• Paused by interrupted/ambiguous-dispatch guard (see "Send Error"): ' + blockedUncertainCount + '\n';
            }
            msg += '\nTo approve a prospect:\n' +
              '1. Set Human Approval Status or Review Status to "Approved"\n' +
              '2. Ensure Send Status is "Queued" or "Draft Failed"\n' +
              '3. Ensure Business Email is verified within 90 days and Subject/Body are filled.';

            completionAlertTitle = 'No Prospects Ready';
            completionAlertBody = msg;
            releaseOutreachBatchLease_(batchRunId);
            leaseHeld = false;
            abortBatchEarly = true;
            SpreadsheetApp.flush();
          } else {
            const uniqueCampaigns = Array.from(new Set(queueToProcess.map(function(item) {
              return item.campaignId;
            })));

            try {
              uniqueCampaigns.forEach(function(cId) {
                campaignSettingsCache[cId] = getCampaignSenderSettings_(spreadsheet, cId);
              });
            } catch (cfgErr) {
              const cfgMsg = String(cfgErr && cfgErr.message ? cfgErr.message : cfgErr);
              logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'SERVICE_BYPASSED', 'Sender Ownership Guard', 'ERROR', cfgMsg);
              completionAlertTitle = 'Sender Configuration Blocked';
              completionAlertBody = cfgMsg;
              releaseOutreachBatchLease_(batchRunId);
              leaseHeld = false;
              abortBatchEarly = true;
              SpreadsheetApp.flush();
            }

            if (!abortBatchEarly) {
              const primaryCamp = uniqueCampaigns[0];
              const primaryConfig = campaignSettingsCache[primaryCamp] || {};
              primaryClient = primaryConfig.clientName;
              const configuredProv = String(primaryConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
              effectiveMode = forceDrafts
                ? (isMicrosoft365Provider_(configuredProv.toLowerCase()) ? 'Microsoft 365 (Drafts Only)' : 'Workspace Gmail (Drafts Only)')
                : configuredProv;
              isLiveSendRun = effectiveMode.toLowerCase().indexOf('draft') < 0;

              if (isLiveSendRun && typeof assertCampaignRunnable_ === 'function') {
                try {
                  assertCampaignRunnable_(spreadsheet, activeCampaignId, {
                    allowDraft: false,
                    actionLabel: 'Live Outreach Sending'
                  });
                } catch (stepALiveErr) {
                  const stepALiveMsg = String(stepALiveErr && stepALiveErr.message ? stepALiveErr.message : stepALiveErr);
                  logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'CAMPAIGN_STATUS_BLOCKED', effectiveMode, 'WARN', '[' + primaryClient + '] ' + stepALiveMsg);
                  completionAlertTitle = 'Live Outreach Blocked';
                  completionAlertBody = stepALiveMsg;
                  releaseOutreachBatchLease_(batchRunId);
                  leaseHeld = false;
                  abortBatchEarly = true;
                  SpreadsheetApp.flush();
                }
              }

              if (!abortBatchEarly) {
                uniqueCampaigns.forEach(function(cId) {
                  const cName = campaignSettingsCache[cId].clientName;
                  if (clientSendLimits[cName] === undefined) {
                    clientSendLimits[cName] = getClientDailySendLimit_(spreadsheet, cName);
                    clientSendsUsedToday[cName] = countClientSendsToday_(
                      spreadsheet,
                      cName,
                      data,
                      cols.campIdCol,
                      cols.emailCol,
                      cols.sendStatusCol,
                      cols.sentAtCol,
                      snapshot.persistedGuards
                    );
                  }
                });

                SpreadsheetApp.flush();
              }
            }
          }
        }
      } finally {
        if (stepALock.hasLock()) {
          try { stepALock.releaseLock(); } catch (eStepAUnlock) {}
        }
      }
    }

    if (!abortBatchEarly && leaseHeld) {
      ranBatchLoop = true;
      const tz = (spreadsheet && spreadsheet.getSpreadsheetTimeZone)
        ? spreadsheet.getSpreadsheetTimeZone()
        : Session.getScriptTimeZone();
      const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

      let liveSendsInBatch = 0;
      let draftsInBatch = 0;
      const dailyLimitLoggedClients = {};
      const msTokenCache = {};
      const inRunDispatchedKeys = {};

      for (let idx = 0; idx < queueToProcess.length; idx++) {
        const item = queueToProcess[idx];

        // Graceful runtime guard to avoid hard 6-minute kill mid-dispatch
        if (Date.now() - runStartMs > OUTREACH_MAX_BATCH_RUNTIME_MS_) {
          stoppedByTimeBudgetCount = queueToProcess.length - idx;
          logSenderExecutionEvent_(
            spreadsheet,
            item.campaignId,
            'OUTREACH_TIME_BUDGET_PAUSE',
            effectiveMode,
            'WARN',
            '[' + primaryClient + '] Paused gracefully after ~4.3 minutes to prevent timeout; ' +
              stoppedByTimeBudgetCount + ' row(s) remain Queued for the next run.'
          );
          break;
        }

        if (inRunDispatchedKeys[item.dedupKey]) {
          duplicateBlockedCount++;
          continue;
        }

        const cId = item.campaignId;
        const campaignConfig = campaignSettingsCache[cId] || getCampaignSenderSettings_(spreadsheet, cId);
        const clientName = campaignConfig.clientName;
        if (!clientName) {
          throw new Error('Cannot dispatch row ' + item.rowIndex + ': Client / Owner is unresolved for campaign "' + cId + '".');
        }

        const configuredProvider = String(campaignConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
        let rawProvider = configuredProvider;
        if (forceDrafts) {
          const cfgLower = configuredProvider.toLowerCase();
          rawProvider = isMicrosoft365Provider_(cfgLower)
            ? 'Microsoft 365 (Drafts Only)'
            : 'Workspace Gmail (Drafts Only)';
        }

        const lowerProv = rawProvider.toLowerCase();
        const isRowLiveSend = lowerProv.indexOf('draft') < 0;

        // Enforce Daily Send Limit on live sends / sequencer pushes
        if (isRowLiveSend) {
          const dailyLimit = clientSendLimits[clientName] !== undefined
            ? clientSendLimits[clientName]
            : getClientDailySendLimit_(spreadsheet, clientName);
          const usedToday = clientSendsUsedToday[clientName] !== undefined
            ? clientSendsUsedToday[clientName]
            : countClientSendsToday_(
                spreadsheet,
                clientName,
                snapshot.data,
                cols.campIdCol,
                cols.emailCol,
                cols.sendStatusCol,
                cols.sentAtCol,
                snapshot.persistedGuards
              );

          if (usedToday >= dailyLimit) {
            pausedByLimitCount++;
            const limitNote = 'Paused: Daily Send Limit (' + dailyLimit + '/day) reached for ' + clientName;
            const needSheetNote = (cols.sendErrorCol >= 0 && item.initialSendError !== limitNote);
            const needExecLog = !dailyLimitLoggedClients[clientName];

            if (needSheetNote || needExecLog) {
              const limLock = LockService.getScriptLock();
              if (limLock.tryLock(5000)) {
                try {
                  const limLease = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, cId, rawProvider);
                  if (!limLease.ok) {
                    stoppedByLeaseOrLockCount += (queueToProcess.length - idx);
                    leaseHeld = false;
                    break;
                  }
                  if (needSheetNote) {
                    const limRowIdx = locateQueueRowIndex_(sheet, cols, item);
                    if (limRowIdx >= 2) {
                      item.rowIndex = limRowIdx;
                      try { writeSenderCellWithRetry_(sheet, limRowIdx, cols.sendErrorCol, limitNote); } catch (limErr) {}
                    }
                  }
                  if (needExecLog) {
                    dailyLimitLoggedClients[clientName] = true;
                    logSenderExecutionEvent_(
                      spreadsheet,
                      cId,
                      'DAILY_SEND_LIMIT_PAUSED',
                      rawProvider,
                      'WARN',
                      '[' + clientName + '] Daily Send Limit (' + dailyLimit + '/day) reached — remaining approved row(s) stay Queued for tomorrow.'
                    );
                  }
                  SpreadsheetApp.flush();
                } finally {
                  if (limLock.hasLock()) {
                    try { limLock.releaseLock(); } catch (eLimUnlock) {}
                  }
                }
              }
            }
            continue;
          }

          // Pacing runs OUTSIDE ScriptLock so concurrent enrichment / deliverability never wait
          if (liveSendsInBatch > 0) {
            Utilities.sleep(1500);
          }
        } else if (draftsInBatch > 0) {
          Utilities.sleep(250);
        }

        const compliantBody = appendCaslOptOutFooter_(item.body, campaignConfig, spreadsheet);
        const dispatchItem = {
          rowIndex: item.rowIndex,
          campaignId: item.campaignId,
          email: item.email,
          subject: item.subject,
          body: compliantBody,
          leadName: item.leadName,
          companyName: item.companyName
        };

        // =====================================================================
        // STEP B (Short ScriptLock): Verify Lease, Re-Check Live Row, Reserve
        // =====================================================================
        let preSkipItem = false;
        let preLeaseLost = false;
        let preLockBusy = false;
        let preReservationFailed = false;

        const preLock = LockService.getScriptLock();
        if (!preLock.tryLock(15000)) {
          preLockBusy = true;
        } else {
          try {
            const leaseCheck = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, cId, rawProvider);
            if (!leaseCheck.ok) {
              preLeaseLost = true;
            } else {
              const liveRowIdx = locateQueueRowIndex_(sheet, cols, item);
              if (liveRowIdx < 2) {
                preSkipItem = true;
              } else {
                item.rowIndex = liveRowIdx;
                dispatchItem.rowIndex = liveRowIdx;

                const liveElig = checkLiveQueueRowEligibility_(spreadsheet, sheet, cols, liveRowIdx, item, clientName);
                if (!liveElig.eligible) {
                  preSkipItem = true;
                  if (liveElig.reason === 'suppressed') {
                    blockedSuppressedCount++;
                    if (cols.sendStatusCol >= 0) {
                      try { writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendStatusCol, 'Suppressed - Not Sent'); } catch (eS1) {}
                    }
                    if (cols.sendErrorCol >= 0) {
                      try { writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendErrorCol, liveElig.blockReason); } catch (eS2) {}
                    }
                    SpreadsheetApp.flush();
                  } else if (liveElig.reason === 'verification_required' || liveElig.reason === 'verification_expired') {
                    pausedVerificationCount++;
                    if (cols.sendErrorCol >= 0) {
                      try { writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendErrorCol, liveElig.blockReason); } catch (eV1) {}
                    }
                    SpreadsheetApp.flush();
                  }
                } else {
                  const propReserved = setOutreachInflightReservation_({
                    runId: batchRunId,
                    key: item.dedupKey,
                    clientName: clientName,
                    campaignId: item.campaignId,
                    email: item.email,
                    rowIndex: liveRowIdx,
                    mode: rawProvider,
                    dateIso: todayIso,
                    isLiveSend: isRowLiveSend,
                    startedAt: Date.now()
                  });
                  let sheetReserved = false;
                  if (cols.sendErrorCol >= 0) {
                    try {
                      writeSenderCellWithRetry_(
                        sheet,
                        liveRowIdx,
                        cols.sendErrorCol,
                        'IN_FLIGHT_RESERVED: Dispatching via ' + rawProvider + ' (' + todayIso + ')'
                      );
                      SpreadsheetApp.flush();
                      sheetReserved = true;
                    } catch (reserveSheetErr) {
                      Logger.log('Pre-dispatch sheet reservation notice: ' + reserveSheetErr.message);
                    }
                  }
                  if (!propReserved && !sheetReserved) {
                    preReservationFailed = true;
                  }
                }
              }
            }
          } finally {
            if (preLock.hasLock()) {
              try { preLock.releaseLock(); } catch (ePreUnlock) {}
            }
          }
        }

        if (preLockBusy) {
          stoppedByLeaseOrLockCount = queueToProcess.length - idx;
          logSenderExecutionEvent_(
            spreadsheet,
            cId,
            'OUTREACH_LOCK_BUSY',
            rawProvider,
            'WARN',
            '[' + clientName + '] Paused gracefully because ScriptLock was busy before row ' + item.rowIndex +
              '; ' + stoppedByLeaseOrLockCount + ' row(s) remain Queued.'
          );
          break;
        }
        if (preLeaseLost) {
          stoppedByLeaseOrLockCount = queueToProcess.length - idx;
          leaseHeld = false;
          logSenderExecutionEvent_(
            spreadsheet,
            cId,
            'OUTREACH_LOCK_BUSY',
            rawProvider,
            'WARN',
            '[' + clientName + '] Outreach batch lease was superseded; paused cleanly with ' +
              stoppedByLeaseOrLockCount + ' row(s) still Queued.'
          );
          break;
        }
        if (preReservationFailed) {
          failCount++;
          pausedAfterReserveFailCount = queueToProcess.length - idx - 1;
          logSenderExecutionEvent_(
            spreadsheet,
            cId,
            'OUTREACH_RESERVATION_FAILED',
            rawProvider,
            'ERROR',
            '[' + clientName + '] Aborted before dispatch on row ' + item.rowIndex + ' (' + item.email +
              '): both pre-send safety markers (Script Properties & Send Error cell) failed to save. ' +
              'No email was sent; ' + pausedAfterReserveFailCount + ' remaining row(s) paused safely.'
          );
          break;
        }
        if (preSkipItem) {
          continue;
        }

        // =====================================================================
        // STEP C (OUTSIDE ScriptLock): External Provider Dispatch Call
        // =====================================================================
        let dispatchResult = null;
        let dispatchErrorObj = null;
        try {
          dispatchResult = dispatchOutreach_(dispatchItem, rawProvider, campaignConfig, spreadsheet, msTokenCache) || {};
        } catch (dispatchErr) {
          dispatchErrorObj = dispatchErr;
        }

        // =====================================================================
        // STEP D (Short ScriptLock): Commit Outcome & Release Row Reservation
        // =====================================================================
        if (dispatchErrorObj) {
          const errMsg = String(dispatchErrorObj && dispatchErrorObj.message ? dispatchErrorObj.message : dispatchErrorObj);
          const isAmbiguous = isAmbiguousDispatchError_(dispatchErrorObj);

          if (isAmbiguous) {
            ambiguousFailCount++;
            if (isRowLiveSend) {
              liveSendsInBatch++;
              clientSendsUsedToday[clientName] = (clientSendsUsedToday[clientName] || 0) + 1;
            } else {
              draftsInBatch++;
            }

            const uncertainWarn = 'DO NOT AUTO-RETRY: Ambiguous dispatch error via ' + rawProvider +
              ' (' + todayIso + ') — provider may have accepted the send. Verify mailbox Sent/Drafts before clearing this note to retry. Error: ' +
              errMsg.slice(0, 260);
            Logger.log('Ambiguous dispatch failure for row ' + item.rowIndex + ' (' + item.email + '): ' + errMsg);

            let leaseLost = false;
            let gotPostLock = false;
            const postLock = LockService.getScriptLock();
            gotPostLock = postLock.tryLock(20000);
            try {
              let uncertainSheetMarked = false;
              if (gotPostLock) {
                const postRowIdx = locateQueueRowIndex_(sheet, cols, item);
                if (postRowIdx >= 2) {
                  item.rowIndex = postRowIdx;
                }
                if (postRowIdx >= 2 && cols.sendErrorCol >= 0) {
                  try {
                    writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendErrorCol, uncertainWarn);
                    SpreadsheetApp.flush();
                    uncertainSheetMarked = true;
                  } catch (eWarnWrite) {}
                }
              }

              // Commit durable guard before clearing in-flight lock if sheet mark failed OR if live send must count toward today's cap
              let guardSaved = true;
              if (!uncertainSheetMarked || isRowLiveSend) {
                guardSaved = saveOutreachPersistedGuard_(item.dedupKey, {
                  clientName: clientName,
                  campaignId: item.campaignId,
                  email: item.email,
                  status: 'Uncertain',
                  sheetMarked: uncertainSheetMarked,
                  mode: rawProvider,
                  dateIso: todayIso,
                  isLiveSend: isRowLiveSend
                });
              }

              if (uncertainSheetMarked || guardSaved) {
                clearOutreachInflightReservation_(batchRunId);
              }

              if (gotPostLock) {
                logSenderExecutionEvent_(
                  spreadsheet,
                  cId,
                  'DISPATCH_AMBIGUOUS_PAUSED',
                  rawProvider,
                  'WARN',
                  '[' + clientName + '] Row ' + item.rowIndex + ' (' + item.email +
                    ') auto-retry blocked after ambiguous error (verify mailbox before clearing Send Error): ' +
                    errMsg.slice(0, 320)
                );
                const renewRes = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, cId, rawProvider);
                if (!renewRes.ok) {
                  leaseLost = true;
                }
              }
            } finally {
              if (gotPostLock && postLock.hasLock()) {
                try { postLock.releaseLock(); } catch (ePostUnlock1) {}
              }
            }

            if (leaseLost) {
              stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
              leaseHeld = false;
              break;
            }
            if (!gotPostLock) {
              stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
              break;
            }
            continue;
          }

          // Definite pre-send failure: safe to mark "Draft Failed" and allow retry once resolved
          failCount++;
          Logger.log('Definite pre-send dispatch failure for row ' + item.rowIndex + ' (' + item.email + '): ' + errMsg);

          let preSendLeaseLost = false;
          const postLockDef = LockService.getScriptLock();
          const gotDefLock = postLockDef.tryLock(20000);
          try {
            if (gotDefLock) {
              const postRowIdx = locateQueueRowIndex_(sheet, cols, item);
              if (postRowIdx >= 2) {
                item.rowIndex = postRowIdx;
                if (cols.sendErrorCol >= 0) {
                  try { writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendErrorCol, errMsg); } catch (e1) {}
                }
                if (cols.sendStatusCol >= 0) {
                  try { writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendStatusCol, 'Draft Failed'); } catch (e2) {}
                }
                try { SpreadsheetApp.flush(); } catch (eFlush) {}
              }
              clearOutreachInflightReservation_(batchRunId);

              const errLow = errMsg.toLowerCase();
              const isMissingOrAuth = (
                errLow.indexOf('missing') >= 0 ||
                errLow.indexOf('not found in project settings') >= 0 ||
                errLow.indexOf('requires a valid') >= 0 ||
                errLow.indexOf('oauth authentication failed') >= 0 ||
                errLow.indexOf('ownership') >= 0 ||
                errLow.indexOf('fail-closed') >= 0
              );
              logSenderExecutionEvent_(
                spreadsheet,
                cId,
                isMissingOrAuth ? 'SERVICE_BYPASSED' : 'DISPATCH_FAILED',
                rawProvider,
                'ERROR',
                '[' + clientName + '] Row ' + item.rowIndex + ' (' + item.email + '): ' + errMsg.slice(0, 360)
              );
              const renewDef = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, cId, rawProvider);
              if (!renewDef.ok) {
                preSendLeaseLost = true;
              }
            } else {
              clearOutreachInflightReservation_(batchRunId);
            }
          } finally {
            if (gotDefLock && postLockDef.hasLock()) {
              try { postLockDef.releaseLock(); } catch (ePostUnlock2) {}
            }
          }

          if (preSendLeaseLost) {
            stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
            leaseHeld = false;
            break;
          }
          if (!gotDefLock) {
            stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
            break;
          }
          continue;
        }

        // POST-DISPATCH PHASE: Provider confirmed send/draft. NEVER mark "Draft Failed" from here on!
        inRunDispatchedKeys[item.dedupKey] = true;

        let finalStatus = 'Sent';
        if (isMicrosoft365Provider_(lowerProv)) {
          finalStatus = lowerProv.indexOf('draft') >= 0 ? 'Draft Created' : 'Sent';
        } else if (lowerProv.indexOf('draft') >= 0) {
          finalStatus = 'Draft Created in Gmail';
        } else if (
          lowerProv.indexOf('smartlead') >= 0 ||
          lowerProv.indexOf('instantly') >= 0 ||
          lowerProv.indexOf('webhook') >= 0 ||
          lowerProv.indexOf('custom') >= 0
        ) {
          finalStatus = 'Pushed to Sequencer';
        }

        if (isRowLiveSend) {
          liveSendsInBatch++;
          clientSendsUsedToday[clientName] = (clientSendsUsedToday[clientName] || 0) + 1;
        } else {
          draftsInBatch++;
        }
        successCount++;

        const trackedId = String(dispatchResult.queueTrackId || dispatchResult.providerMessageId || dispatchResult.draftId || '').trim();
        const nowDate = new Date();
        const nowIso = getStudioIsoTimestamp_(nowDate, spreadsheet);

        let postSuccessLeaseLost = false;
        let shouldRecordInlineSentEvent = false;
        const postLockOk = LockService.getScriptLock();
        const gotSuccessLock = postLockOk.tryLock(20000);
        try {
          if (gotSuccessLock) {
            const postRowIdx = locateQueueRowIndex_(sheet, cols, item);
            if (postRowIdx >= 2) {
              item.rowIndex = postRowIdx;
            }

            // Persist primary Send Status first with retry; fallback to ScriptProperties guard if sheet write fails
            let statusPersisted = (cols.sendStatusCol < 0);
            if (postRowIdx >= 2 && cols.sendStatusCol >= 0) {
              try {
                writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendStatusCol, finalStatus);
                SpreadsheetApp.flush();
                statusPersisted = true;
              } catch (statusErr) {
                postWriteWarnCount++;
                const stErrMsg = String(statusErr && statusErr.message ? statusErr.message : statusErr);
                saveOutreachPersistedGuard_(item.dedupKey, {
                  clientName: clientName,
                  campaignId: item.campaignId,
                  email: item.email,
                  status: finalStatus,
                  dateIso: todayIso,
                  isLiveSend: isRowLiveSend
                });
                if (cols.sendErrorCol >= 0) {
                  try {
                    writeSenderCellWithRetry_(
                      sheet,
                      postRowIdx,
                      cols.sendErrorCol,
                      'DISPATCHED_STATUS_WRITE_FAILED (' + finalStatus + '): ' + stErrMsg
                    );
                  } catch (eWarn) {}
                }
                logSenderExecutionEvent_(
                  spreadsheet,
                  cId,
                  'DISPATCH_POSTWRITE_ERROR',
                  rawProvider,
                  'WARN',
                  '[' + clientName + '] Row ' + postRowIdx + ' (' + item.email + ') dispatched as "' +
                    finalStatus + '", but Send Status sheet write failed (protected from retry via durable guard): ' + stErrMsg.slice(0, 260)
                );
              }
            } else if (postRowIdx < 2) {
              postWriteWarnCount++;
              saveOutreachPersistedGuard_(item.dedupKey, {
                clientName: clientName,
                campaignId: item.campaignId,
                email: item.email,
                status: finalStatus,
                dateIso: todayIso,
                isLiveSend: isRowLiveSend
              });
            }

            if (statusPersisted) {
              saveOutreachPersistedGuard_(item.dedupKey, null);
            }

            // Clear active in-flight reservation now that either sheet status or durable guard is committed
            clearOutreachInflightReservation_(batchRunId);

            // Secondary metadata writes (each guarded independently so none can revert Send Status)
            if (postRowIdx >= 2) {
              const metaErrors = [];
              const validatedDispatchMode = normalizeDispatchModeForValidation_(rawProvider);
              if (cols.dispatchModeCol >= 0 && validatedDispatchMode) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.dispatchModeCol, validatedDispatchMode);
                } catch (mErr) {
                  metaErrors.push('Dispatch Mode: ' + (mErr && mErr.message ? mErr.message : mErr));
                }
              }
              if (cols.threadMsgIdCol >= 0 && trackedId) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.threadMsgIdCol, trackedId, '@');
                } catch (tErr) {
                  metaErrors.push('Thread/Message ID: ' + (tErr && tErr.message ? tErr.message : tErr));
                }
              }
              if (cols.draftCreatedAtCol >= 0 && (finalStatus === 'Draft Created' || finalStatus === 'Draft Created in Gmail')) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.draftCreatedAtCol, nowIso, 'yyyy-mm-dd hh:mm:ss');
                } catch (dErr) {
                  metaErrors.push('Draft Created At: ' + (dErr && dErr.message ? dErr.message : dErr));
                }
              }
              if (cols.sentAtCol >= 0 && (finalStatus === 'Sent' || finalStatus === 'Pushed to Sequencer')) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.sentAtCol, nowIso, 'yyyy-mm-dd hh:mm:ss');
                } catch (sErr) {
                  metaErrors.push('Sent At: ' + (sErr && sErr.message ? sErr.message : sErr));
                }
              }
              if (cols.seqNoteCol >= 0 && finalStatus === 'Pushed to Sequencer') {
                try {
                  writeSenderCellWithRetry_(
                    sheet,
                    postRowIdx,
                    cols.seqNoteCol,
                    'Pushed to ' + rawProvider + ' (' + todayIso + ') — deliverability, opt-outs & follow-ups managed externally (no EmailEvents sync yet).'
                  );
                } catch (snErr) {
                  metaErrors.push('Reply / Sequence Note: ' + (snErr && snErr.message ? snErr.message : snErr));
                }
              }

              // Record ISO Reviewed At timestamp if present and not already stamped
              if (cols.reviewedAtCol >= 0) {
                try {
                  const currRevAt = sheet.getRange(postRowIdx, cols.reviewedAtCol + 1).getValue();
                  if (!currRevAt) {
                    writeSenderCellWithRetry_(sheet, postRowIdx, cols.reviewedAtCol, nowIso, 'yyyy-mm-dd hh:mm:ss');
                  }
                } catch (rErr) {}
              }

              if (metaErrors.length > 0) {
                postWriteWarnCount++;
                const metaNote = 'Dispatched (' + finalStatus + '); metadata write warning: ' + metaErrors.join(' | ');
                if (cols.sendErrorCol >= 0 && statusPersisted) {
                  try { writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendErrorCol, metaNote); } catch (eMetaNote) {}
                }
                logSenderExecutionEvent_(
                  spreadsheet,
                  cId,
                  'DISPATCH_POSTWRITE_WARN',
                  rawProvider,
                  'WARN',
                  '[' + clientName + '] Row ' + postRowIdx + ' (' + item.email + '): ' + metaNote.slice(0, 340)
                );
              } else if (statusPersisted && cols.sendErrorCol >= 0) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.sendErrorCol, '');
                } catch (clrErr) {}
              }
            }

            try {
              SpreadsheetApp.flush();
            } catch (rowFlushErr) {}

            // Renew lease cleanly before releasing ScriptLock
            const renewSuccess = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, cId, rawProvider);
            if (!renewSuccess.ok) {
              postSuccessLeaseLost = true;
            }

            shouldRecordInlineSentEvent = (
              finalStatus === 'Sent' &&
              (dispatchResult.provider === 'Gmail' || dispatchResult.provider === 'Microsoft 365') &&
              typeof recordEmailEvent_ === 'function'
            );
          } else {
            postWriteWarnCount++;
            saveOutreachPersistedGuard_(item.dedupKey, {
              clientName: clientName,
              campaignId: item.campaignId,
              email: item.email,
              status: finalStatus,
              dateIso: todayIso,
              isLiveSend: isRowLiveSend
            });
            clearOutreachInflightReservation_(batchRunId);
          }
        } finally {
          if (gotSuccessLock && postLockOk.hasLock()) {
            try { postLockOk.releaseLock(); } catch (ePostUnlock3) {}
          }
        }

        // Record Sent event to EmailEvents cleanly after postLockOk releases so recordEmailEvent_
        // manages its own short ScriptLock without nested-lock interactions.
        if (shouldRecordInlineSentEvent) {
          try {
            recordEmailEvent_({
              client_id: clientName,
              campaign_id: item.campaignId,
              provider: dispatchResult.provider,
              provider_message_id: dispatchResult.providerMessageId || trackedId,
              event_type: 'Sent',
              event_date: nowIso,
              recipient: item.email,
              smtp_code: '250 2.0.0',
              reason: 'Dispatched via ' + rawProvider
            }, spreadsheet);
          } catch (evtErr) {
            Logger.log('EmailEvents Sent logging notice: ' + evtErr.message);
          }
        }

        if (postSuccessLeaseLost) {
          stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
          leaseHeld = false;
          break;
        }
        if (!gotSuccessLock) {
          stoppedByLeaseOrLockCount = queueToProcess.length - idx - 1;
          break;
        }
      }
    }

    if (ranBatchLoop) {
      let completionMsg = 'Outreach Execution Completed (' + activeCampaignId + ')!\n\n' +
        '• Successfully Processed: ' + successCount + '\n';
      if (failCount > 0) {
        completionMsg += '• Failed (Pre-Send): ' + failCount + ' (Check "Send Error" column or Execution Logs for details)\n';
      }
      if (pausedAfterReserveFailCount > 0) {
        completionMsg += '• Paused Safely After Pre-Send Safety Marker Failure: ' + pausedAfterReserveFailCount +
          ' (No emails sent; retry once Sheets/Properties recover)\n';
      }
      if (ambiguousFailCount > 0) {
        completionMsg += '• Paused on Ambiguous Error (Auto-Retry Blocked): ' + ambiguousFailCount +
          ' (Verify mailbox Sent/Drafts before clearing "Send Error")\n';
      }
      if (postWriteWarnCount > 0) {
        completionMsg += '• Post-Dispatch Sheet Write Warnings: ' + postWriteWarnCount + ' (Dispatched safely; protected against retry)\n';
      }
      if (pausedByLimitCount > 0) {
        completionMsg += '• Paused by Daily Send Limit: ' + pausedByLimitCount + ' (Remaining rows stay Queued for tomorrow)\n';
      }
      if (pausedVerificationCount > 0) {
        completionMsg += '• Paused by Verification Guard (Unverified or Expired >90d): ' + pausedVerificationCount +
          ' (Re-verify email via top menu or sidebar before sending)\n';
      }
      if (stoppedByTimeBudgetCount > 0) {
        completionMsg += '• Paused safely near Apps Script runtime limit: ' + stoppedByTimeBudgetCount + ' (Run again to continue remaining Queued rows)\n';
      }
      if (stoppedByLeaseOrLockCount > 0) {
        completionMsg += '• Paused early due to lock/lease contention: ' + stoppedByLeaseOrLockCount + ' (Run again to process remaining Queued rows)\n';
      }
      if (blockedSuppressedCount > 0) {
        completionMsg += '• Blocked by Suppression/Invalid Guard: ' + blockedSuppressedCount + '\n';
      }
      if (duplicateBlockedCount > 0) {
        completionMsg += '• Blocked Duplicates: ' + duplicateBlockedCount + '\n';
      }
      if (blockedUncertainCount > 0) {
        completionMsg += '• Paused by Interrupted/Ambiguous Guard: ' + blockedUncertainCount + ' (Verify mailbox before clearing "Send Error")\n';
      }
      if (otherCampaignReadyCount > 0) {
        completionMsg += '• Excluded from other campaigns: ' + otherCampaignReadyCount + '\n';
      }
      if (failCount === 0 && ambiguousFailCount === 0 && pausedByLimitCount === 0 &&
          pausedVerificationCount === 0 && stoppedByTimeBudgetCount === 0 &&
          stoppedByLeaseOrLockCount === 0 && pausedAfterReserveFailCount === 0 && postWriteWarnCount === 0) {
        completionMsg += '• All eligible active-campaign records processed cleanly.';
      }

      completionAlertTitle = 'Outreach Completed';
      completionAlertBody = completionMsg;
    }
  } finally {
    // =========================================================================
    // STEP E (Short ScriptLock): Write Batch Summary, Refresh Dashboard, Release Lease
    // =========================================================================
    if (ranBatchLoop || leaseHeld) {
      const stepELock = LockService.getScriptLock();
      const gotStepELock = stepELock.tryLock(10000);
      try {
        if (ranBatchLoop) {
          const summaryAction = forceDrafts
            ? 'OUTREACH_DRAFTS_CREATED'
            : (isLiveSendRun ? 'OUTREACH_EMAILS_SENT' : 'OUTREACH_DRAFTS_CREATED');
          const summaryStatus = ((failCount > 0 || ambiguousFailCount > 0) && successCount === 0)
            ? 'ERROR'
            : ((failCount > 0 || ambiguousFailCount > 0 || pausedByLimitCount > 0 || pausedVerificationCount > 0 ||
                blockedSuppressedCount > 0 || duplicateBlockedCount > 0 || blockedUncertainCount > 0 ||
                stoppedByTimeBudgetCount > 0 || stoppedByLeaseOrLockCount > 0 || pausedAfterReserveFailCount > 0 ||
                postWriteWarnCount > 0) ? 'WARN' : 'SUCCESS');
          const summaryDetails = '[' + primaryClient + '] Processed: ' + successCount +
            ', Failed(PreSend): ' + failCount +
            (pausedAfterReserveFailCount > 0 ? (', Paused(PreReserveFail): ' + pausedAfterReserveFailCount) : '') +
            (ambiguousFailCount > 0 ? (', Paused(AmbiguousError): ' + ambiguousFailCount) : '') +
            (pausedByLimitCount > 0 ? (', Paused(Limit): ' + pausedByLimitCount) : '') +
            (pausedVerificationCount > 0 ? (', Paused(Verification): ' + pausedVerificationCount) : '') +
            (stoppedByTimeBudgetCount > 0 ? (', Paused(TimeBudget): ' + stoppedByTimeBudgetCount) : '') +
            (stoppedByLeaseOrLockCount > 0 ? (', Paused(LockContention): ' + stoppedByLeaseOrLockCount) : '') +
            (postWriteWarnCount > 0 ? (', PostWriteWarnings: ' + postWriteWarnCount) : '') +
            (blockedSuppressedCount > 0 ? (', Blocked(Suppressed): ' + blockedSuppressedCount) : '') +
            (duplicateBlockedCount > 0 ? (', Blocked(Duplicates): ' + duplicateBlockedCount) : '') +
            (blockedUncertainCount > 0 ? (', Paused(InterruptedGuard): ' + blockedUncertainCount) : '') +
            (otherCampaignReadyCount > 0 ? (', Excluded(Other Campaigns): ' + otherCampaignReadyCount) : '');

          logSenderExecutionEvent_(
            spreadsheet,
            activeCampaignId,
            summaryAction,
            effectiveMode,
            summaryStatus,
            summaryDetails
          );

          try { SpreadsheetApp.flush(); } catch (eFlushSummary) {}

          if (typeof updateDashboardForActiveCampaign === 'function' && typeof getStudioActiveCampaignId_ === 'function') {
            try {
              updateDashboardForActiveCampaign(getStudioActiveCampaignId_());
            } catch (dashErr) {
              Logger.log('Dashboard refresh notice: ' + dashErr.message);
            }
          }
        }
      } catch (stepEErr) {
        Logger.log('Outreach finalization notice: ' + stepEErr.message);
      } finally {
        try { SpreadsheetApp.flush(); } catch (eFlushFinally) {}
        try { releaseOutreachBatchLease_(batchRunId); } catch (eRelLease) {}
        if (gotStepELock && stepELock.hasLock()) {
          try { stepELock.releaseLock(); } catch (eStepEUnlock) {}
        }
      }
    }
  }

  const isNoReadyAlert = (completionAlertTitle === 'No Prospects Ready');
  if (completionAlertBody && !(opts.suppressEmptyAlert && isNoReadyAlert)) {
    if (ui) {
      ui.alert(completionAlertTitle || 'Outreach Completed', completionAlertBody, ui.ButtonSet.OK);
    } else {
      Logger.log(completionAlertBody);
    }
  }

  const didFailRun = Boolean(
    completionAlertTitle === 'Outreach Dispatch Busy' ||
    completionAlertTitle === 'Outreach Dispatch In Progress' ||
    completionAlertTitle === 'Sender Configuration Blocked' ||
    completionAlertTitle === 'Live Outreach Blocked' ||
    ((failCount > 0 || ambiguousFailCount > 0) && successCount === 0)
  );

  return {
    success: !didFailRun,
    count: successCount,
    noReady: isNoReadyAlert,
    failCount: failCount,
    ambiguousFailCount: ambiguousFailCount,
    pausedByLimitCount: pausedByLimitCount,
    pausedVerificationCount: pausedVerificationCount,
    stoppedByTimeBudgetCount: stoppedByTimeBudgetCount,
    message: completionAlertBody || ''
  };
}

function formatSenderDateOnlyIso_(rawVal, ss) {
  if (!rawVal) return '';
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
  if (rawVal instanceof Date) {
    return isNaN(rawVal.getTime()) ? '' : Utilities.formatDate(rawVal, tz, 'yyyy-MM-dd');
  }
  const s = String(rawVal).trim();
  const iso = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (iso) return iso[1];
  const d = new Date(s);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

function getFollowUpCampaignContext_(ss, campaignId) {
  const ctx = { campaignFocus: '', customBusinessNeeds: '', emailCta: '' };
  if (!ss || !campaignId) return ctx;

  if (typeof getPersonaMapperSettings_ === 'function') {
    try {
      const pm = getPersonaMapperSettings_(ss, campaignId);
      if (pm) {
        ctx.campaignFocus = String(pm['Campaign Focus'] || '').trim();
        ctx.customBusinessNeeds = String(pm['Custom Business Needs'] || '').trim();
        ctx.emailCta = String(pm['Email CTA'] || '').trim();
        if (ctx.campaignFocus || ctx.customBusinessNeeds || ctx.emailCta) return ctx;
      }
    } catch (e) {}
  }

  const campSheet = ss.getSheetByName('Campaigns');
  if (!campSheet || campSheet.getLastRow() <= 1) return ctx;
  const rows = campSheet.getDataRange().getValues();
  const hdrs = rows[0].map(function(h) { return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); });
  const idIdx = hdrs.indexOf('CAMPAIGNID') >= 0 ? hdrs.indexOf('CAMPAIGNID') : 0;
  const focusIdx = hdrs.indexOf('CAMPAIGNFOCUS');
  const needsIdx = hdrs.indexOf('CUSTOMBUSINESSNEEDS');
  const jsonIdx = hdrs.indexOf('CAMPAIGNCONFIGJSON');

  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][idIdx] || '').trim().toLowerCase() !== String(campaignId).trim().toLowerCase()) continue;
    if (focusIdx >= 0 && rows[r][focusIdx]) ctx.campaignFocus = String(rows[r][focusIdx]).trim();
    if (needsIdx >= 0 && rows[r][needsIdx]) ctx.customBusinessNeeds = String(rows[r][needsIdx]).trim();
    if (jsonIdx >= 0 && rows[r][jsonIdx]) {
      try {
        const parsed = JSON.parse(rows[r][jsonIdx]);
        if (parsed && typeof parsed === 'object') {
          if (!ctx.campaignFocus && parsed.campaignFocus) ctx.campaignFocus = String(parsed.campaignFocus).trim();
          if (!ctx.customBusinessNeeds && parsed.customBusinessNeeds) ctx.customBusinessNeeds = String(parsed.customBusinessNeeds).trim();
          if (parsed.emailCta) ctx.emailCta = String(parsed.emailCta).trim();
        }
      } catch (e2) {}
    }
    break;
  }
  return ctx;
}

/**
 * Builds Email 2 (Follow-Up 1, 60-90 words) or Email 3 (Final Email, 45-70 words)
 * matching Outreach_Sequence_Skill.md Sections 3 & 4 ($0.00 AI tokens).
 */
function buildFollowUpDraftCopy_(rowInfo, nextStep, campaignConfig, campContext) {
  const info = rowInfo || {};
  const cfg = campaignConfig || {};
  const ctx = campContext || {};

  const rawBaseSubj = String(info.originalSubject || '').replace(/^(?:\s*re:\s*)+/i, '').trim();
  const cName = String(info.companyName || '').trim();
  const subject = 'Re: ' + (rawBaseSubj || (cName ? ('Introduction — ' + cName) : 'Quick follow-up'));

  const nameStr = String(info.leadName || '').trim();
  const firstName = nameStr ? nameStr.split(/\s+/)[0] : 'there';
  const rawInd = String(info.industry || '').trim();
  const cleanInd = (!rawInd || /^(not found|unknown|n\/a|na|none)$/i.test(rawInd)) ? '' : rawInd;
  const pType = String(info.personaType || 'Key Decision Maker').trim().toLowerCase();

  const senderName = String(cfg.senderName || '').trim() || 'Growth Target Team';
  const senderTitle = String(cfg.senderTitle || '').trim();
  const senderCompany = String(cfg.senderCompany || cfg.clientName || 'Growth Target').trim();
  const sigLine = senderTitle ? (senderTitle + ' | ' + senderCompany) : senderCompany;

  const focusRaw = String(ctx.campaignFocus || '').replace(/\s+/g, ' ').trim();
  const firstNeedLine = String(ctx.customBusinessNeeds || '')
    .split(/\r?\n+/)
    .map(function(l) { return l.replace(/^[-•*\s]+/, '').trim(); })
    .filter(Boolean)[0] || '';
  const focusPhrase = (focusRaw && focusRaw.length <= 120)
    ? focusRaw.replace(/\.+$/, '')
    : (firstNeedLine ? firstNeedLine.slice(0, 120).replace(/\.+$/, '') : 'compliance and operational reporting workflows');

  const rawCta = String(ctx.emailCta || '').trim();
  const expandedCta = rawCta
    ? rawCta
        .replace(/\{\{\s*company\s*\}\}/gi, cName || 'your team')
        .replace(/\{\{\s*industry\s*\}\}/gi, cleanInd || 'peer')
        .replace(/\s+/g, ' ')
        .trim()
    : '';

  if (Number(nextStep) === 3) {
    const body3 = [
      'Hi ' + firstName + ',',
      '',
      'Closing the loop on my earlier note—I know priorities fill up quickly and this may not be top of mind right now.',
      '',
      'If ' + focusPhrase + ' moves up the list' + (cName ? (' at ' + cName) : '') + ' later this year, feel free to reply anytime and I\'ll be glad to share a quick overview.',
      '',
      'No need to reply otherwise—wishing you and the team a great quarter.',
      '',
      'Best regards,',
      senderName,
      sigLine
    ].join('\n');
    return { subject: subject, body: body3 };
  }

  let angleLine = 'Teams focused on ' + focusPhrase + ' often find most hours go to manual spreadsheet tracking and chasing updates rather than decision-making.';
  let defaultCta = 'Worth sharing a brief 2-minute overview tailored' + (cName ? (' to ' + cName) : '') + '?';

  if (pType.indexOf('economic') >= 0) {
    angleLine = 'For executive teams, the biggest drag around ' + focusPhrase + ' usually isn\'t intent—it\'s hidden compliance risk and audit bottlenecks across ' + (cleanInd ? (cleanInd + ' operations.') : 'the business.');
    defaultCta = 'Open to seeing a brief 1-page example of how ' + (cleanInd ? (cleanInd + ' ') : 'peer ') + 'teams handle this?';
  } else if (pType.indexOf('technical') >= 0) {
    angleLine = 'When technical leads evaluate ' + focusPhrase + ', the key question is usually keeping data audit-ready with minimal lift alongside existing tools.';
    defaultCta = 'Happy to share how this fits alongside existing reporting workflows—useful to compare notes?';
  }

  const body2 = [
    'Hi ' + firstName + ',',
    '',
    'Following up briefly on my note above. ' + angleLine,
    '',
    expandedCta || defaultCta,
    '',
    'Best regards,',
    senderName,
    sigLine
  ].join('\n');

  return { subject: subject, body: body2 };
}

/**
 * Strictly Drafts-Only follow-up engine (Option 1): creates Email 2 or Email 3 drafts
 * for due active-campaign rows whose previous email was manually sent and confirmed
 * by Deliverability Sync. Never auto-sends.
 */
function createDueFollowUpDrafts_(options) {
  const opts = options || {};
  const suppressUi = Boolean(opts.silent);
  let ui = null;
  if (!suppressUi) {
    try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  }

  if (typeof dispatchOutreach_ !== 'function' ||
      typeof getCampaignSenderSettings_ !== 'function' ||
      typeof appendCaslOptOutFooter_ !== 'function' ||
      typeof isMicrosoft365Provider_ !== 'function') {
    return { success: false, count: 0, message: 'EmailDispatchers.js is not loaded.' };
  }

  const ss = getSenderSpreadsheet_();
  if (!ss) return { success: false, count: 0, message: 'Active spreadsheet not accessible.' };

  const activeCampaignId = String(
    opts.campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || ''
  ).trim();
  if (!activeCampaignId) return { success: true, count: 0, message: '' };

  let campaignConfig;
  try {
    if (typeof assertCampaignRunnable_ === 'function') {
      assertCampaignRunnable_(ss, activeCampaignId, { allowDraft: true, actionLabel: 'Follow-Up Draft Creation' });
    }
    campaignConfig = getCampaignSenderSettings_(ss, activeCampaignId);
  } catch (guardErr) {
    const gMsg = String(guardErr && guardErr.message ? guardErr.message : guardErr);
    if (opts.showEmptyAlert && ui) ui.alert('Follow-Up Drafts Blocked', gMsg, ui.ButtonSet.OK);
    return { success: false, count: 0, message: gMsg };
  }

  const clientName = campaignConfig.clientName;
  const configuredProv = String(campaignConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
  const cfgLow = configuredProv.toLowerCase();
  const isSequencerOrWebhook = (
    cfgLow.indexOf('smartlead') >= 0 ||
    cfgLow.indexOf('instantly') >= 0 ||
    cfgLow.indexOf('webhook') >= 0 ||
    cfgLow.indexOf('custom') >= 0
  );
  if (isSequencerOrWebhook) {
    if (opts.showEmptyAlert && ui && opts.emptyFallbackMsg) {
      ui.alert('No Prospects Ready', opts.emptyFallbackMsg, ui.ButtonSet.OK);
    }
    return { success: true, count: 0, message: '' };
  }

  const isM365 = isMicrosoft365Provider_(cfgLow);
  const draftProvider = isM365 ? 'Microsoft 365 (Drafts Only)' : 'Workspace Gmail (Drafts Only)';
  const finalStatusLabel = isM365 ? 'Draft Created' : 'Draft Created in Gmail';

  const sheet = ss.getSheetByName('Prospect Review Queue');
  if (!sheet || sheet.getLastRow() < 2) {
    if (opts.showEmptyAlert && ui && opts.emptyFallbackMsg) {
      ui.alert('No Prospects Ready', opts.emptyFallbackMsg, ui.ButtonSet.OK);
    }
    return { success: true, count: 0, message: '' };
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const cols = mapSenderQueueColumns_(headers);
  if (cols.seqStepCol < 0 || cols.seqStatusCol < 0 || cols.nextDueCol < 0) {
    if (opts.showEmptyAlert && ui && opts.emptyFallbackMsg) {
      ui.alert('No Prospects Ready', opts.emptyFallbackMsg, ui.ButtonSet.OK);
    }
    return { success: true, count: 0, message: '' };
  }

  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function') ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const maxEmails = (typeof APP_CONFIG !== 'undefined' && Number(APP_CONFIG.sequenceMaxEmails) > 0)
    ? Number(APP_CONFIG.sequenceMaxEmails)
    : 3;
  const suppressionRules = loadSenderSuppressionRules_(ss, clientName);
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  const allData = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const dueItems = [];

  for (let i = 0; i < allData.length; i++) {
    const row = allData[i];
    const rowIndex = i + 2;
    const cid = cols.campIdCol >= 0 ? String(row[cols.campIdCol] || '').trim() : '';
    if (cid.toLowerCase() !== activeCampaignId.toLowerCase()) continue;

    const sendStLow = cols.sendStatusCol >= 0 ? String(row[cols.sendStatusCol] || '').trim().toLowerCase() : '';
    if (sendStLow !== 'sent') continue;

    const currStep = parseInt(row[cols.seqStepCol], 10) || 0;
    if (currStep < 1 || currStep >= maxEmails) continue;

    const seqStLow = String(row[cols.seqStatusCol] || '').trim().toLowerCase();
    if (seqStLow !== 'active (next due)' && seqStLow !== 'paused (out of office)') continue;

    const dueIso = formatSenderDateOnlyIso_(row[cols.nextDueCol], ss);
    if (!dueIso || dueIso > todayIso) continue;

    const email = cols.emailCol >= 0 ? String(row[cols.emailCol] || '').trim() : '';
    const emailLow = email.toLowerCase();
    const emailDom = emailLow.indexOf('@') >= 0 ? emailLow.split('@')[1] : '';
    const revLow = cols.reviewStatusCol >= 0 ? String(row[cols.reviewStatusCol] || '').trim().toLowerCase() : '';
    const apprLow = cols.humanApprCol >= 0 ? String(row[cols.humanApprCol] || '').trim().toLowerCase() : '';
    const compLow = cols.complianceCol >= 0 ? String(row[cols.complianceCol] || '').trim().toLowerCase() : '';
    const suppLow = cols.suppressionCol >= 0 ? String(row[cols.suppressionCol] || '').trim().toLowerCase() : '';
    const verifLow = cols.verifStatusCol >= 0 ? String(row[cols.verifStatusCol] || '').trim().toLowerCase() : '';
    const verifDateRaw = cols.verifDateCol >= 0 ? row[cols.verifDateCol] : null;

    if (revLow === 'rejected' || apprLow.indexOf('rejected') === 0) continue;
    if (compLow.indexOf('failed') >= 0 || suppLow.indexOf('blocked') >= 0) continue;
    if (!emailRegex.test(emailLow) || rolePrefixes.some(function(p) { return emailLow.indexOf(p) === 0; })) continue;
    if (suppressionRules.emails[emailLow] || (emailDom && suppressionRules.domains[emailDom])) continue;
    if (!verifLow || verifLow === 'unverified' || verifLow === 'invalid') continue;
    if (isEmailVerificationExpired_(verifDateRaw, EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_)) continue;

    const origSubj = (cols.approvedSubjectCol >= 0 && row[cols.approvedSubjectCol])
      ? String(row[cols.approvedSubjectCol]).trim()
      : (cols.subjectCol >= 0 ? String(row[cols.subjectCol] || '').trim() : '');

    dueItems.push({
      rowIndex: rowIndex,
      campaignId: cid,
      email: email,
      nextStep: currStep + 1,
      originalSubject: origSubj,
      leadName: cols.leadNameCol >= 0 ? String(row[cols.leadNameCol] || '').trim() : '',
      title: cols.titleCol >= 0 ? String(row[cols.titleCol] || '').trim() : '',
      companyName: cols.companyCol >= 0 ? String(row[cols.companyCol] || '').trim() : '',
      industry: cols.industryCol >= 0 ? String(row[cols.industryCol] || '').trim() : '',
      personaType: cols.personaTypeCol >= 0 ? String(row[cols.personaTypeCol] || '').trim() : ''
    });
  }

  if (dueItems.length === 0) {
    if (opts.showEmptyAlert && ui) {
      const msg = (opts.emptyFallbackMsg ? (opts.emptyFallbackMsg + '\n\n') : '') +
        'No follow-up drafts (Email 2 or Email 3) are due today (' + todayIso + ') for "' + activeCampaignId + '".';
      ui.alert('No Drafts Ready', msg, ui.ButtonSet.OK);
    }
    return { success: true, count: 0, message: '' };
  }

  if (ui) {
    const cYesNo = ui.alert(
      'Create Due Follow-Up Drafts (Drafts Only)',
      'Found ' + dueItems.length + ' due follow-up draft(s) for "' + activeCampaignId + '" (' + clientName + ') via ' + draftProvider + ':\n\n' +
      dueItems.slice(0, 6).map(function(it) {
        return '• Email ' + it.nextStep + ' → ' + it.email + (it.companyName ? (' (' + it.companyName + ')') : '');
      }).join('\n') + (dueItems.length > 6 ? ('\n...and ' + (dueItems.length - 6) + ' more') : '') +
      '\n\nFollow-ups are ALWAYS created as drafts for review (never auto-sent). Proceed?',
      ui.ButtonSet.YES_NO
    );
    if (cYesNo !== ui.Button.YES) {
      return { success: false, count: 0, cancelled: true, message: 'Follow-up draft creation cancelled.' };
    }
  }

  const batchRunId = 'FU-' + Utilities.getUuid().slice(0, 10).toUpperCase();
  const runStartMs = Date.now();
  const leaseLock = LockService.getScriptLock();
  if (!leaseLock.tryLock(10000)) {
    return { success: false, count: 0, message: 'Lock busy — retry follow-up drafts shortly.' };
  }
  let leaseHeld = false;
  try {
    const resLease = acquireOrRenewOutreachBatchLease_(batchRunId, clientName, activeCampaignId, draftProvider);
    if (!resLease.ok) {
      return { success: false, count: 0, message: 'Another outreach operation is running. Try again shortly.' };
    }
    leaseHeld = true;
  } finally {
    if (leaseLock.hasLock()) leaseLock.releaseLock();
  }

  const campContext = getFollowUpCampaignContext_(ss, activeCampaignId);
  let createdCount = 0;
  let failCount = 0;
  const createdSummary = [];

  try {
    for (let idx = 0; idx < dueItems.length; idx++) {
      if (Date.now() - runStartMs > OUTREACH_MAX_BATCH_RUNTIME_MS_) break;
      if (idx > 0) Utilities.sleep(250);

      const it = dueItems[idx];
      const draftCopy = buildFollowUpDraftCopy_(it, it.nextStep, campaignConfig, campContext);
      const compliantBody = appendCaslOptOutFooter_(draftCopy.body, campaignConfig, ss);
      const dispatchItem = {
        rowIndex: it.rowIndex,
        campaignId: it.campaignId,
        email: it.email,
        subject: draftCopy.subject,
        body: compliantBody,
        leadName: it.leadName,
        companyName: it.companyName
      };

      let dispatchRes = null;
      let dispatchErr = null;
      try {
        dispatchRes = dispatchOutreach_(dispatchItem, draftProvider, campaignConfig, ss, {}) || {};
      } catch (err) {
        dispatchErr = err;
      }

      const wLock = LockService.getScriptLock();
      if (wLock.tryLock(15000)) {
        try {
          const liveRowIdx = locateQueueRowIndex_(sheet, cols, it);
          if (liveRowIdx >= 2) {
            if (dispatchErr) {
              failCount++;
              if (cols.sendErrorCol >= 0) {
                try {
                  writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendErrorCol, 'Follow-up draft error (Email ' + it.nextStep + '): ' + String(dispatchErr.message || dispatchErr).slice(0, 260));
                } catch (e1) {}
              }
            } else {
              createdCount++;
              const trackedId = String(dispatchRes.queueTrackId || dispatchRes.providerMessageId || dispatchRes.draftId || '').trim();
              const nowIso = getStudioIsoTimestamp_(new Date(), ss);
              const stepLabel = it.nextStep >= maxEmails ? ('Email ' + it.nextStep + ' final') : ('Email ' + it.nextStep + ' follow-up');
              if (cols.sendStatusCol >= 0) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendStatusCol, finalStatusLabel);
              if (cols.dispatchModeCol >= 0) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.dispatchModeCol, draftProvider);
              if (cols.threadMsgIdCol >= 0 && trackedId) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.threadMsgIdCol, trackedId, '@');
              if (cols.draftCreatedAtCol >= 0) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.draftCreatedAtCol, nowIso, 'yyyy-mm-dd hh:mm:ss');
              if (cols.seqNoteCol >= 0) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.seqNoteCol, stepLabel + ' draft created (' + todayIso + ') — review & send manually.');
              if (cols.sendErrorCol >= 0) writeSenderCellWithRetry_(sheet, liveRowIdx, cols.sendErrorCol, '');
              createdSummary.push('• Email ' + it.nextStep + ' → ' + it.email + (it.companyName ? (' (' + it.companyName + ')') : ''));
            }
          }
          acquireOrRenewOutreachBatchLease_(batchRunId, clientName, activeCampaignId, draftProvider);
          SpreadsheetApp.flush();
        } finally {
          if (wLock.hasLock()) wLock.releaseLock();
        }
      }
    }
  } finally {
    if (leaseHeld) {
      const rLock = LockService.getScriptLock();
      const got = rLock.tryLock(5000);
      try {
        releaseOutreachBatchLease_(batchRunId);
      } finally {
        if (got && rLock.hasLock()) rLock.releaseLock();
      }
    }
  }

  logSenderExecutionEvent_(
    ss,
    activeCampaignId,
    'OUTREACH_FOLLOWUP_DRAFTS_CREATED',
    draftProvider,
    failCount > 0 && createdCount === 0 ? 'ERROR' : (failCount > 0 ? 'WARN' : 'SUCCESS'),
    '[' + clientName + '] Created ' + createdCount + ' follow-up draft(s)' + (failCount > 0 ? (', ' + failCount + ' failed') : '') + ' (Drafts Only).'
  );

  if (createdCount > 0 && activeCampaignId.toUpperCase().indexOf('PILOT-') !== 0) {
    try {
      let recipient = '';
      if (typeof getClientAlertEmail_ === 'function') recipient = getClientAlertEmail_(clientName);
      if (!recipient) { try { recipient = Session.getActiveUser().getEmail() || ''; } catch (e) {} }
      if (recipient) {
        MailApp.sendEmail(
          recipient,
          '📝 ' + createdCount + ' Follow-Up Draft(s) Ready [' + clientName + ' / ' + activeCampaignId + ']',
          'Hello,\n\n' + createdCount + ' due follow-up draft(s) are ready for review in your Drafts folder (' + draftProvider + '):\n\n' +
            createdSummary.join('\n') +
            '\n\nAll follow-ups stay Drafts Only and will never send automatically.'
        );
      }
    } catch (mailErr) {
      Logger.log('Follow-up draft alert notice: ' + mailErr.message);
    }
  }

  const msg = 'Follow-Up Drafts Complete (' + activeCampaignId + '):\n\n' +
    '• Follow-Up Drafts Created: ' + createdCount +
    (failCount > 0 ? ('\n• Failed: ' + failCount + ' (check Send Error column)') : '') +
    '\n\nReview and send them manually from your mailbox Drafts folder.';
  if (ui) ui.alert('Follow-Up Drafts Ready', msg, ui.ButtonSet.OK);
  else Logger.log(msg);

  return { success: failCount === 0 || createdCount > 0, count: createdCount, failCount: failCount, message: msg };
}

function addSenderBusinessDaysIso_(baseDate, businessDays, ss) {
  if (typeof addBusinessDaysIso_ === 'function') {
    return addBusinessDaysIso_(baseDate, businessDays, ss);
  }
  const d = (baseDate instanceof Date && !isNaN(baseDate.getTime())) ? new Date(baseDate.getTime()) : new Date();
  let remaining = Math.max(0, Math.floor(Number(businessDays) || 0));
  while (remaining > 0) {
    d.setDate(d.getDate() + 1);
    const day = d.getDay();
    if (day !== 0 && day !== 6) remaining--;
  }
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function')
    ? ss.getSpreadsheetTimeZone()
    : Session.getScriptTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

/**
 * Read-only Outreach & Sequence Readiness snapshot for Growth Signal Outreach screen.
 * Uses buildOutreachQueueSnapshot_(..., false) with zero sheet writes.
 */
function getOutreachQueueReadiness_(ssOverride, campaignId) {
  const ss = ssOverride || getSenderSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  const cid = String(campaignId || '').trim();
  if (!cid) throw new Error('Campaign ID is required.');

  const senderCfg = getCampaignSenderSettings_(ss, cid);
  const clientName = senderCfg.clientName;
  const provStr = String(senderCfg.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
  const provLow = provStr.toLowerCase();
  const isSequencerOrWebhook = (
    provLow.indexOf('smartlead') >= 0 ||
    provLow.indexOf('instantly') >= 0 ||
    provLow.indexOf('webhook') >= 0 ||
    provLow.indexOf('custom') >= 0
  );
  const isDirectSendChannel = provLow.indexOf('draft') < 0;

  let hasCaslMailingAddress = false;
  if (typeof getOptionalClientSenderProp_ === 'function') {
    hasCaslMailingAddress = Boolean(
      getOptionalClientSenderProp_(['CASL_MAILING_ADDRESS', 'COMPANY_MAILING_ADDRESS', 'MAILING_ADDRESS'], senderCfg, ss)
    );
  }

  const emptyResult = {
    success: true,
    campaignId: cid,
    clientName: clientName,
    senderSettings: {
      emailSenderProvider: provStr,
      emailSenderEndpoint: senderCfg.emailSenderEndpoint || '',
      senderName: senderCfg.senderName || '',
      senderTitle: senderCfg.senderTitle || '',
      senderCompany: senderCfg.senderCompany || '',
      senderEmail: senderCfg.senderEmail || '',
      replyToEmail: senderCfg.replyToEmail || senderCfg.senderEmail || '',
      isDirectSendChannel: isDirectSendChannel,
      isSequencerOrWebhook: isSequencerOrWebhook,
      hasCaslMailingAddress: hasCaslMailingAddress
    },
    dailySendLimit: getClientDailySendLimit_(ss, clientName),
    dailySendsUsedToday: 0,
    email1ReadyCount: 0,
    dueEmail2Count: 0,
    dueEmail3Count: 0,
    dueFollowUpsCount: 0,
    dueFollowUpPausedVerificationCount: 0,
    pausedVerificationCount: 0,
    blockedSuppressedCount: 0,
    duplicateBlockedCount: 0,
    blockedUncertainCount: 0,
    draftFailedCount: 0,
    ambiguousHolds: [],
    sequenceStatusCounts: {}
  };

  const sheet = ss.getSheetByName('Prospect Review Queue');
  if (!sheet || sheet.getLastRow() < 2) {
    emptyResult.dailySendsUsedToday = countClientSendsToday_(ss, clientName, [], -1, -1, -1, -1, loadOutreachPersistedGuards_());
    return emptyResult;
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const cols = mapSenderQueueColumns_(headers);
  const cidLow = cid.toLowerCase();

  const snapshot = buildOutreachQueueSnapshot_(ss, sheet, cols, cidLow, false, clientName);
  const allData = snapshot.data || [];
  const persistedGuards = snapshot.persistedGuards || {};
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function') ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const maxEmails = (typeof APP_CONFIG !== 'undefined' && Number(APP_CONFIG.sequenceMaxEmails) > 0)
    ? Number(APP_CONFIG.sequenceMaxEmails)
    : 3;

  const suppressionRules = loadSenderSuppressionRules_(ss, clientName);
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  let dueEmail2Count = 0;
  let dueEmail3Count = 0;
  let dueFollowUpPausedVerificationCount = 0;
  let draftFailedCount = 0;
  const ambiguousHolds = [];
  const sequenceStatusCounts = {};
  const seenHoldDedup = {};

  for (let i = 0; i < allData.length; i++) {
    const row = allData[i];
    const rowNum = i + 2;
    const rowCid = cols.campIdCol >= 0 ? String(row[cols.campIdCol] || '').trim() : '';
    if (rowCid.toLowerCase() !== cidLow) continue;

    const email = cols.emailCol >= 0 ? String(row[cols.emailCol] || '').trim() : '';
    const emailLow = email.toLowerCase();
    const dedupKey = cidLow + '::' + emailLow;
    const sendStatus = cols.sendStatusCol >= 0 ? String(row[cols.sendStatusCol] || '').trim() : '';
    const sendStatusLow = sendStatus.toLowerCase();
    const sendError = cols.sendErrorCol >= 0 ? String(row[cols.sendErrorCol] || '').trim() : '';
    const seqStatus = cols.seqStatusCol >= 0 ? String(row[cols.seqStatusCol] || '').trim() : '';
    const guard = persistedGuards[dedupKey] || null;

    if (seqStatus) {
      sequenceStatusCounts[seqStatus] = (sequenceStatusCounts[seqStatus] || 0) + 1;
    }

    if (sendStatusLow === 'draft failed') {
      draftFailedCount++;
    }

    const hasUncertainErr = isBlockedUncertainSendError_(sendError);
    const hasUncertainGuard = Boolean(guard && guard.status === 'Uncertain');
    if (hasUncertainErr || hasUncertainGuard || sendStatusLow === 'draft failed') {
      seenHoldDedup[dedupKey] = true;
      ambiguousHolds.push({
        rowIndex: rowNum,
        rowKey: 'ROW-' + rowNum,
        campaignId: rowCid,
        leadName: cols.leadNameCol >= 0 ? String(row[cols.leadNameCol] || '').trim() : '',
        companyName: cols.companyCol >= 0 ? String(row[cols.companyCol] || '').trim() : '',
        email: email,
        sendStatus: sendStatus || 'Queued',
        sendError: sendError,
        threadMsgId: cols.threadMsgIdCol >= 0 ? String(row[cols.threadMsgIdCol] || '').trim() : '',
        draftCreatedAt: cols.draftCreatedAtCol >= 0 ? String(row[cols.draftCreatedAtCol] || '').trim() : '',
        sentAt: cols.sentAtCol >= 0 ? String(row[cols.sentAtCol] || '').trim() : '',
        isDoNotAutoRetry: hasUncertainErr || hasUncertainGuard,
        hasPersistedGuard: Boolean(guard)
      });
    }

    if (!isSequencerOrWebhook && sendStatusLow === 'sent' && cols.seqStepCol >= 0 && cols.seqStatusCol >= 0 && cols.nextDueCol >= 0) {
      const currStep = parseInt(row[cols.seqStepCol], 10) || 0;
      const seqStLow = seqStatus.toLowerCase();
      if (currStep >= 1 && currStep < maxEmails &&
          (seqStLow === 'active (next due)' || seqStLow === 'paused (out of office)')) {
        const dueIso = formatSenderDateOnlyIso_(row[cols.nextDueCol], ss);
        if (dueIso && dueIso <= todayIso) {
          const emailDom = emailLow.indexOf('@') >= 0 ? emailLow.split('@')[1] : '';
          const revLow = cols.reviewStatusCol >= 0 ? String(row[cols.reviewStatusCol] || '').trim().toLowerCase() : '';
          const apprLow = cols.humanApprCol >= 0 ? String(row[cols.humanApprCol] || '').trim().toLowerCase() : '';
          const compLow = cols.complianceCol >= 0 ? String(row[cols.complianceCol] || '').trim().toLowerCase() : '';
          const suppLow = cols.suppressionCol >= 0 ? String(row[cols.suppressionCol] || '').trim().toLowerCase() : '';
          const verifLow = cols.verifStatusCol >= 0 ? String(row[cols.verifStatusCol] || '').trim().toLowerCase() : '';
          const verifDateRaw = cols.verifDateCol >= 0 ? row[cols.verifDateCol] : null;

          const notBlocked = (
            revLow !== 'rejected' &&
            apprLow.indexOf('rejected') !== 0 &&
            compLow.indexOf('failed') < 0 &&
            suppLow.indexOf('blocked') < 0 &&
            emailRegex.test(emailLow) &&
            !rolePrefixes.some(function(p) { return emailLow.indexOf(p) === 0; }) &&
            !suppressionRules.emails[emailLow] &&
            !(emailDom && suppressionRules.domains[emailDom]) &&
            Boolean(verifLow && verifLow !== 'unverified' && verifLow !== 'invalid')
          );
          if (notBlocked) {
            if (isEmailVerificationExpired_(verifDateRaw, EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_)) {
              dueFollowUpPausedVerificationCount++;
            } else if (currStep + 1 === 2) {
              dueEmail2Count++;
            } else if (currStep + 1 === 3) {
              dueEmail3Count++;
            }
          }
        }
      }
    }
  }

  for (let gk in persistedGuards) {
    if (seenHoldDedup[gk]) continue;
    const g = persistedGuards[gk];
    if (!g || String(g.campaignId || '').trim().toLowerCase() !== cidLow) continue;
    if (g.status === 'Uncertain') {
      ambiguousHolds.push({
        rowIndex: 0,
        rowKey: gk,
        campaignId: cid,
        leadName: '',
        companyName: '',
        email: g.email || '',
        sendStatus: 'Uncertain (Property Guard)',
        sendError: 'DO NOT AUTO-RETRY: Persisted guard (' + (g.mode || 'Unknown') + (g.dateIso ? ', ' + g.dateIso : '') + ')',
        threadMsgId: '',
        draftCreatedAt: '',
        sentAt: '',
        isDoNotAutoRetry: true,
        hasPersistedGuard: true
      });
    }
  }

  const dailySendsUsedToday = countClientSendsToday_(
    ss,
    clientName,
    allData,
    cols.campIdCol,
    cols.emailCol,
    cols.sendStatusCol,
    cols.sentAtCol,
    persistedGuards
  );

  return {
    success: true,
    campaignId: cid,
    clientName: clientName,
    senderSettings: emptyResult.senderSettings,
    dailySendLimit: emptyResult.dailySendLimit,
    dailySendsUsedToday: dailySendsUsedToday,
    email1ReadyCount: snapshot.queueToProcess.length,
    dueEmail2Count: dueEmail2Count,
    dueEmail3Count: dueEmail3Count,
    dueFollowUpsCount: dueEmail2Count + dueEmail3Count,
    dueFollowUpPausedVerificationCount: dueFollowUpPausedVerificationCount,
    pausedVerificationCount: snapshot.pausedVerificationCount,
    blockedSuppressedCount: snapshot.blockedSuppressedCount,
    duplicateBlockedCount: snapshot.duplicateBlockedCount,
    blockedUncertainCount: snapshot.blockedUncertainCount,
    draftFailedCount: draftFailedCount,
    ambiguousHolds: ambiguousHolds,
    sequenceStatusCounts: sequenceStatusCounts
  };
}

/**
 * Operator-confirmed resolution for "DO NOT AUTO-RETRY:" / Uncertain / Draft Failed holds
 * after checking the Sent/Drafts folder in the mailbox.
 * - CONFIRM_ALREADY_SENT: marks Sent, stamps Sent At, arms AY:BB Step 1, clears guard, logs Sent to EmailEvents.
 * - CONFIRM_NOT_SENT_REQUEUE: resets to Queued, clears Send Error & durable guard.
 */
function resolveAmbiguousOutreachHold(campaignId, prospectIdentifier, resolutionAction, operatorNote) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }

  const cid = String(campaignId || '').trim();
  const ident = String(prospectIdentifier || '').trim();
  const action = String(resolutionAction || '').trim().toUpperCase();
  const noteText = String(operatorNote || '').trim();

  if (!cid || !ident) {
    throw new Error('Campaign ID and prospect identifier are required.');
  }
  if (action !== 'CONFIRM_ALREADY_SENT' && action !== 'CONFIRM_NOT_SENT_REQUEUE') {
    throw new Error('Invalid hold resolution action: "' + action + '".');
  }

  const ss = getSenderSpreadsheet_();
  if (!ss) throw new Error('Master spreadsheet not accessible.');

  if (typeof assertCampaignRunnable_ === 'function') {
    assertCampaignRunnable_(ss, cid, { allowDraft: true, actionLabel: 'Outreach Hold Resolution' });
  }
  const senderCfg = getCampaignSenderSettings_(ss, cid);
  const clientName = senderCfg.clientName;
  const sheet = ss.getSheetByName('Prospect Review Queue');
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('Prospect Review Queue has no rows.');
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Spreadsheet lock busy. Please retry shortly.');
  }

  let inlineSentEventPayload = null;
  let resolvedEmail = '';

  try {
    const activeLease = getOutreachBatchLease_();
    if (activeLease && Number(activeLease.expiresAt) > Date.now()) {
      throw new Error('Cannot resolve outreach hold while an Outreach batch is actively running (' + (activeLease.campaignId || 'active') + '). Wait for it to finish.');
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim();
    });
    const cols = mapSenderQueueColumns_(headers);
    const personaIdCol = findSenderHeaderCol_(headers, ['Persona ID']);
    const cidLow = cid.toLowerCase();
    const identLow = ident.toLowerCase();

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    let targetRowIdx = -1;
    let targetRowData = null;

    for (let i = 0; i < rows.length; i++) {
      const rCamp = cols.campIdCol >= 0 ? String(rows[i][cols.campIdCol] || '').trim().toLowerCase() : '';
      if (rCamp !== cidLow) continue;

      const rNum = i + 2;
      const rEmail = cols.emailCol >= 0 ? String(rows[i][cols.emailCol] || '').trim().toLowerCase() : '';
      const rPid = personaIdCol >= 0 ? String(rows[i][personaIdCol] || '').trim().toLowerCase() : '';
      const rowKey = 'row-' + rNum;

      if (identLow === rowKey || (rEmail && identLow === rEmail) || (rPid && identLow === rPid)) {
        targetRowIdx = rNum;
        targetRowData = rows[i];
        resolvedEmail = rEmail;
        break;
      }
    }

    if (targetRowIdx < 2) {
      // Fallback: clear an orphaned guard in Script Properties if no sheet row exists
      const fallbackKey = identLow.indexOf('::') >= 0 ? identLow : (cidLow + '::' + identLow);
      saveOutreachPersistedGuard_(fallbackKey, null);
      return {
        success: true,
        campaignId: cid,
        email: ident,
        action: action,
        message: 'Cleared persisted dispatch guard "' + fallbackKey + '" (no matching queue row found).'
      };
    }

    const dedupKey = cidLow + '::' + resolvedEmail;
    const inflight = getOutreachInflightReservation_();
    if (inflight && String(inflight.key || '').trim().toLowerCase() === dedupKey) {
      clearOutreachInflightReservation_();
    }
    saveOutreachPersistedGuard_(dedupKey, null);

    const nowDate = new Date();
    const nowIso = getStudioIsoTimestamp_(nowDate, ss);
    const todayDateIso = nowIso.slice(0, 10);

    if (action === 'CONFIRM_ALREADY_SENT') {
      if (cols.sendStatusCol >= 0) writeSenderCellWithRetry_(sheet, targetRowIdx, cols.sendStatusCol, 'Sent');
      if (cols.sentAtCol >= 0) writeSenderCellWithRetry_(sheet, targetRowIdx, cols.sentAtCol, nowIso, 'yyyy-mm-dd hh:mm:ss');
      if (cols.sendErrorCol >= 0) writeSenderCellWithRetry_(sheet, targetRowIdx, cols.sendErrorCol, '');

      const fu1Days = (typeof APP_CONFIG !== 'undefined' && Number(APP_CONFIG.followUp1WaitBusinessDays) > 0)
        ? Number(APP_CONFIG.followUp1WaitBusinessDays)
        : 5;
      const dueIso = addSenderBusinessDaysIso_(nowDate, fu1Days, ss);
      const currStep = cols.seqStepCol >= 0 ? (parseInt(targetRowData[cols.seqStepCol], 10) || 0) : 0;
      const currSeqSt = cols.seqStatusCol >= 0 ? String(targetRowData[cols.seqStatusCol] || '').trim() : '';

      if (cols.seqStepCol >= 0 && currStep === 0) {
        writeSenderCellWithRetry_(sheet, targetRowIdx, cols.seqStepCol, 1, '0');
      }
      if (cols.seqStatusCol >= 0 && (!currSeqSt || currSeqSt === 'Draft Only (Awaiting Email 1)')) {
        writeSenderCellWithRetry_(sheet, targetRowIdx, cols.seqStatusCol, 'Active (Next Due)');
        if (cols.nextDueCol >= 0) {
          writeSenderCellWithRetry_(sheet, targetRowIdx, cols.nextDueCol, dueIso, 'yyyy-mm-dd');
        }
        if (cols.seqNoteCol >= 0) {
          writeSenderCellWithRetry_(
            sheet,
            targetRowIdx,
            cols.seqNoteCol,
            'Email 1 manually confirmed sent (' + todayDateIso + ') — Email 2 due ' + dueIso + ' (Drafts Only).'
          );
        }
      }

      const existingMsgId = cols.threadMsgIdCol >= 0 ? String(targetRowData[cols.threadMsgIdCol] || '').trim() : '';
      const provStr = String(senderCfg.emailSenderProvider || '').toLowerCase();
      const normalizedProv = (typeof isMicrosoft365Provider_ === 'function' && isMicrosoft365Provider_(provStr))
        ? 'Microsoft 365'
        : 'Gmail';

      inlineSentEventPayload = {
        client_id: clientName,
        campaign_id: cid,
        provider: normalizedProv,
        provider_message_id: existingMsgId || ('manual-confirm-' + Utilities.getUuid().slice(0, 12)),
        event_type: 'Sent',
        event_date: nowIso,
        recipient: resolvedEmail,
        smtp_code: '250 2.0.0',
        reason: 'Operator confirmed sent after ambiguous dispatch' + (noteText ? (': ' + noteText) : '')
      };

      logSenderExecutionEvent_(
        ss,
        cid,
        'OUTREACH_HOLD_RESOLVED_SENT',
        resolvedEmail,
        'SUCCESS',
        '[' + clientName + '] Operator confirmed Email 1 was sent in mailbox for row ' + targetRowIdx +
          (noteText ? (' | Note: ' + noteText) : '')
      );
    } else {
      if (cols.sendStatusCol >= 0) writeSenderCellWithRetry_(sheet, targetRowIdx, cols.sendStatusCol, 'Queued');
      if (cols.sendErrorCol >= 0) writeSenderCellWithRetry_(sheet, targetRowIdx, cols.sendErrorCol, '');

      logSenderExecutionEvent_(
        ss,
        cid,
        'OUTREACH_HOLD_CLEARED_REQUEUED',
        resolvedEmail,
        'INFO',
        '[' + clientName + '] Operator verified not sent in mailbox; cleared DO NOT AUTO-RETRY hold and re-queued row ' +
          targetRowIdx + (noteText ? (' | Note: ' + noteText) : '')
      );
    }

    SpreadsheetApp.flush();
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }

  if (inlineSentEventPayload && typeof recordEmailEvent_ === 'function') {
    try {
      recordEmailEvent_(inlineSentEventPayload, ss);
    } catch (evtErr) {
      Logger.log('EmailEvents inline Sent notice after hold resolution: ' + evtErr.message);
    }
  }

  if (typeof updateDashboardForActiveCampaign === 'function' && typeof getStudioActiveCampaignId_ === 'function') {
    try {
      const activeId = getStudioActiveCampaignId_();
      if (activeId && activeId.toLowerCase() === cid.toLowerCase()) {
        updateDashboardForActiveCampaign(activeId);
      }
    } catch (eDash) {}
  }

  return {
    success: true,
    campaignId: cid,
    email: resolvedEmail,
    action: action,
    message: action === 'CONFIRM_ALREADY_SENT'
      ? ('Marked ' + resolvedEmail + ' as Sent, armed Email 2 follow-up schedule, and logged Sent event.')
      : ('Cleared hold and re-queued ' + resolvedEmail + ' safely.')
  };
}