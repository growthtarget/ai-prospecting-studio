/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * PLUGGABLE EMAIL SENDER & CLIENT-ISOLATED OUTREACH DISPATCH ENGINE
 * ============================================================================
 * File: EmailSender.gs / EmailSender.js
 *
 * CAPABILITIES:
 * 1. Multi-Provider Dispatch: Google Workspace (Local & Client Relay v2.4),
 *    Microsoft 365 / Exchange Online (Drafts Only & Direct Send via Graph API),
 *    Smartlead, Instantly, Custom Webhooks.
 * 2. Strict Client Isolation & Fail-Closed Ownership: External clients strictly
 *    require CLIENT_{NAME}_* credentials in Script Properties (zero fallback to
 *    local keys, UserProperties, sheet cells, or personal Gmail).
 * 3. Active Campaign Scope Guard: Requires a valid Active Campaign and processes
 *    ONLY that campaign so approved leads from other clients are never dispatched.
 * 4. Outreach Batch Lease + Short ScriptLock Checkpoints + Bounded HTTP Timeouts:
 *    Prevents overlapping outreach runs via OUTREACH_BATCH_LEASE (90s TTL) without
 *    holding ScriptLock across pacing sleeps or external provider calls, and bounds
 *    every external REST call inside a 75s per-row budget (< 90s lease TTL).
 * 5. Confirmed Pre-Send In-Flight Reservation, Ambiguous-Error Auto-Retry Block
 *    & Post-Dispatch Write Safety: Aborts before dispatch unless at least one
 *    durable pre-send marker (Script Property or Send Error cell) is confirmed,
 *    blocks blind retries after ambiguous network/timeout errors, prevents post-send
 *    sheet errors from marking sent rows "Draft Failed", and keeps Daily Send
 *    Limits accurate.
 * 6. Verification Status & 90-Day TTL Gate: Blocks unverified/blank emails with
 *    "Verification Required" and pauses emails whose verification date is older than
 *    90 days (or missing) with "Verification expired (>90 days) — re-verify email first"
 *    without permanently suppressing the row.
 * 7. Client-Scoped Suppression & Duplicate Guards: Scans 6-column Lists & Settings
 *    honoring Client Scope ('Global' vs. client-specific) and prevents duplicate
 *    dispatches within the active campaign.
 * 8. CASL / B2B Opt-Out Compliance Footer: Automatically appends client-scoped
 *    sender identification and an opt-out instruction when not already present.
 * 9. Standardized ISO Timestamps & Deliverability Audit: Formats Sent At, Draft
 *    Created At, and Execution Logs timestamps to standard ISO (yyyy-MM-dd HH:mm:ss),
 *    captures IDs in Prospect Review Queue (AT:AV), and records inline "Sent" events
 *    outside ScriptLock to Tab 2 (EmailEvents).
 * 10. Headless Safe: Gracefully executes in both UI dialog and silent background/sidebar modes.
 * ============================================================================
 */

const OUTREACH_BATCH_LEASE_PROP_KEY_ = 'OUTREACH_BATCH_LEASE';
const OUTREACH_BATCH_LEASE_TTL_MS_ = 90000; // 90s TTL (renewed per row; auto-expires after hard kill)
const OUTREACH_INFLIGHT_PROP_KEY_ = 'OUTREACH_INFLIGHT_RESERVATION';
const OUTREACH_PERSISTED_GUARDS_PROP_KEY_ = 'OUTREACH_PERSISTED_DISPATCH_GUARDS';
const OUTREACH_MAX_BATCH_RUNTIME_MS_ = 260000; // ~4.3 min graceful cutoff leaving safe headroom before 6-min Apps Script limit
const OUTREACH_HTTP_TIMEOUT_SECONDS_ = 45; // Single external dispatch call cap (Client Relay / Sequencer / Webhook)
const OUTREACH_MS_OAUTH_TIMEOUT_SECONDS_ = 25; // Entra ID OAuth2 token fetch cap
const OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_ = 35; // Single Microsoft Graph draft/send call cap
const OUTREACH_ROW_DISPATCH_BUDGET_MS_ = 75000; // Strictly < 90s OUTREACH_BATCH_LEASE_TTL_MS_
const EMAIL_VERIFICATION_TTL_DAYS_DEFAULT_ = 90; // Verification validity window (90 days)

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
  processOutreachQueue_(true);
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
 * Creates a tagged Error distinguishing definite pre-send failures (safe to mark Draft Failed
 * and retry once fixed) from ambiguous outcomes (timeouts/5xx/network drops where the provider
 * may already have accepted the send).
 */
function createOutreachDispatchError_(message, isAmbiguous) {
  const err = new Error(String(message || 'Outreach dispatch failed.'));
  err.isAmbiguousDispatch = Boolean(isAmbiguous);
  return err;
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
 * Computes a bounded UrlFetchApp timeoutSeconds clamped to the current row's
 * 75s dispatch budget so external stalls never outlive the 90s OUTREACH_BATCH_LEASE.
 * When preSendStageLabel is supplied (no dispatch request sent yet), aborts cleanly
 * as a definite non-ambiguous pre-send error if < 8s remain.
 */
function resolveOutreachFetchTimeoutSeconds_(preferredSec, rowDeadlineMs, minFloorSec, preSendStageLabel) {
  const pref = Math.max(8, Math.floor(Number(preferredSec) || OUTREACH_HTTP_TIMEOUT_SECONDS_));
  if (!rowDeadlineMs || !isFinite(Number(rowDeadlineMs))) {
    return pref;
  }

  const remainingSec = Math.floor((Number(rowDeadlineMs) - Date.now()) / 1000);
  if (preSendStageLabel) {
    if (remainingSec < 8) {
      throw createOutreachDispatchError_(
        preSendStageLabel + ' skipped before send: per-row dispatch time budget exhausted.',
        false
      );
    }
    return Math.max(8, Math.min(pref, remainingSec));
  }

  const floor = Math.max(8, Math.floor(Number(minFloorSec) || 10));
  return Math.max(floor, Math.min(pref, Math.max(floor, remainingSec)));
}

/**
 * Identifies HTTP status codes that represent explicit server rejection BEFORE dispatch acceptance.
 */
function isDefinitePreSendHttpStatus_(statusCode) {
  const code = Number(statusCode) || 0;
  return (
    code === 400 ||
    code === 401 ||
    code === 403 ||
    code === 404 ||
    code === 405 ||
    code === 410 ||
    code === 413 ||
    code === 415 ||
    code === 422 ||
    code === 429
  );
}

/**
 * Identifies deterministic GmailApp pre-send rejections (quota/auth/invalid input)
 * vs. ambiguous runtime/service/timeout errors.
 */
function isDeterministicGmailPreSendError_(err) {
  const msg = String(err && err.message ? err.message : err || '').toLowerCase();
  return (
    msg.indexOf('limit exceeded') >= 0 ||
    msg.indexOf('service invoked too many times') >= 0 ||
    msg.indexOf('authorization is required') >= 0 ||
    msg.indexOf('invalid argument') >= 0 ||
    msg.indexOf('invalid email') >= 0 ||
    msg.indexOf('recipient address rejected') >= 0
  );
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
 * Executes an HTTP POST with bounded timeoutSeconds and preserves transport/5xx/408 ambiguity classification.
 */
function executeOutreachHttpPost_(url, fetchOptions, providerLabel, rowDeadlineMs) {
  const opts = Object.assign({}, fetchOptions || {});
  if (!opts.timeoutSeconds) {
    opts.timeoutSeconds = resolveOutreachFetchTimeoutSeconds_(
      OUTREACH_HTTP_TIMEOUT_SECONDS_,
      rowDeadlineMs,
      10,
      ''
    );
  }

  let res;
  try {
    res = UrlFetchApp.fetch(url, opts);
  } catch (fetchErr) {
    const errMsg = String(fetchErr && fetchErr.message ? fetchErr.message : fetchErr);
    throw createOutreachDispatchError_(
      providerLabel + ' transport/timeout error (' + opts.timeoutSeconds + 's limit): ' + errMsg,
      true
    );
  }
  const code = res.getResponseCode();
  const text = res.getContentText() || '';
  if (code >= 300) {
    throw createOutreachDispatchError_(
      providerLabel + ' API error (' + code + '): ' + text,
      !isDefinitePreSendHttpStatus_(code)
    );
  }
  return { code: code, text: text };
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
    logSheet.appendRow([
      isoTimestamp,
      activeCamp,
      String(action || 'OUTREACH_DISPATCH'),
      String(target || ''),
      String(status || 'INFO'),
      String(details || '').slice(0, 500)
    ]);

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
  if (isMicrosoft365Provider_(low)) {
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

  if ((!sheetMarked || inflight.isLiveSend) && dedupKey) {
    saveOutreachPersistedGuard_(dedupKey, {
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

  clearOutreachInflightReservation_();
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
        rowDateIso = rawSentAt.trim().slice(0, 10);
      } else {
        const d = new Date(rawSentAt);
        if (!isNaN(d.getTime())) {
          rowDateIso = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
        }
      }
      if (rowDateIso !== todayIso) continue;

      const cid = campIdCol >= 0 ? String(row[campIdCol] || '').trim() : '';
      const rowClient = (typeof resolveCampaignClientName_ === 'function')
        ? String(resolveCampaignClientName_(cid, '', ss, { throwOnMismatch: false }) || '').trim().toLowerCase()
        : '';
      if (rowClient && rowClient === clientLow) {
        const email = emailCol >= 0 ? String(row[emailCol] || '').trim().toLowerCase() : ('row-' + i);
        seenSent[cid.toLowerCase() + '::' + email] = true;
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
 * Resolves an optional client-scoped non-throwing configuration value from Script Properties only.
 * Strictly respects Client / Owner boundaries (external clients never fall back to local defaults,
 * and unresolved ownership returns '').
 */
function getOptionalClientSenderProp_(keyCandidates, config, spreadsheet) {
  const clientName = (config && config.clientName) ? String(config.clientName).trim() : '';
  const campaignId = (config && config.campaignId) ? String(config.campaignId).trim() : '';
  if (!clientName && !campaignId) return '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const res = resolveClientScopedSecret_(
      keyCandidates,
      { campaignId: campaignId, clientName: clientName },
      { throwOnMissing: false, spreadsheet: spreadsheet }
    );
    if (res && res.key && isValidSenderSecretValue_(res.key)) {
      return String(res.key).trim();
    }
    return '';
  }

  if (!clientName) return '';
  const isLocal = isSenderLocalAgencyClient_(clientName);
  const prefix = (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function')
    ? normalizeClientPropertyPrefix_(clientName)
    : (!isLocal ? ('CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_') + '_') : '');
  const sp = PropertiesService.getScriptProperties().getProperties();

  for (let i = 0; i < keyCandidates.length; i++) {
    const rawKey = isLocal ? keyCandidates[i] : (prefix + keyCandidates[i]);
    const normTarget = String(rawKey).toUpperCase().replace(/[^A-Z0-9]/g, '');
    for (let k in sp) {
      if (isLocal && String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isValidSenderSecretValue_(sp[k])) {
        return String(sp[k]).trim();
      }
    }
  }

  return '';
}

/**
 * Checks whether CASL / B2B Opt-Out Footer injection is enabled for this client.
 * Defaults to true for compliance; can be disabled per-client via [CLIENT_{NAME}_]OPT_OUT_FOOTER_ENABLED = false.
 */
function isClientOptOutFooterEnabled_(config, spreadsheet) {
  const flag = getOptionalClientSenderProp_(
    ['OPT_OUT_FOOTER_ENABLED', 'CASL_FOOTER_ENABLED'],
    config,
    spreadsheet
  );
  if (!flag) return true;
  const low = flag.toLowerCase();
  return !(low === 'false' || low === 'no' || low === '0' || low === 'off' || low === 'disabled');
}

/**
 * Checks if an email body already includes an opt-out or unsubscribe instruction
 * so footers are never appended twice.
 */
function hasExistingOptOutNotice_(bodyText) {
  const text = String(bodyText || '');
  if (!text) return false;
  return /\b(unsubscribe|opt[\s-]?out|remove\s+(?:you|your\s+(?:email|address)|me)\s+from|stop\s+receiving|prefer\s+not\s+to\s+(?:hear|receive)|don't\s+want\s+to\s+receive|future\s+outreach)\b/i.test(text);
}

/**
 * Builds a clean, CASL-aligned B2B sender identification and opt-out footer.
 * Never leaks local agency details into external client emails.
 */
function buildCaslOptOutFooter_(config, spreadsheet) {
  const cfg = config || {};
  const customFooter = getOptionalClientSenderProp_(
    ['OPT_OUT_FOOTER_TEXT', 'CASL_FOOTER_TEXT'],
    cfg,
    spreadsheet
  );
  if (customFooter) {
    return customFooter;
  }

  const senderName = String(cfg.senderName || '').trim();
  const orgName = String(cfg.senderCompany || cfg.clientName || '').trim();
  const contactEmail = String(cfg.replyToEmail || cfg.senderEmail || '').trim();
  const mailingAddress = getOptionalClientSenderProp_(
    ['CASL_MAILING_ADDRESS', 'COMPANY_MAILING_ADDRESS', 'MAILING_ADDRESS'],
    cfg,
    spreadsheet
  );

  const idParts = [];
  if (senderName && orgName && senderName.toLowerCase() !== orgName.toLowerCase()) {
    idParts.push(senderName + ', ' + orgName);
  } else if (orgName) {
    idParts.push(orgName);
  } else if (senderName) {
    idParts.push(senderName);
  }
  if (mailingAddress) {
    idParts.push(mailingAddress);
  }
  if (contactEmail && contactEmail.indexOf('@') > 0) {
    idParts.push(contactEmail);
  }

  const lines = ['--'];
  if (idParts.length > 0) {
    lines.push(idParts.join(' | '));
  }
  lines.push('If this isn\'t relevant or you\'d prefer not to receive future emails from us, simply reply "Unsubscribe" or "Opt out" and we will remove your address promptly.');

  return lines.join('\n');
}

/**
 * Appends the CASL / B2B Opt-Out Footer to outbound copy if enabled and not already present.
 */
function appendCaslOptOutFooter_(bodyText, config, spreadsheet) {
  const rawBody = String(bodyText || '').replace(/\s+$/, '');
  if (!rawBody) return rawBody;
  if (!isClientOptOutFooterEnabled_(config, spreadsheet)) return rawBody;
  if (hasExistingOptOutNotice_(rawBody)) return rawBody;

  const footer = buildCaslOptOutFooter_(config, spreadsheet);
  if (!footer) return rawBody;
  return rawBody + '\n\n' + footer;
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
    reviewedAtCol: findSenderHeaderCol_(headers, ['Reviewed At', 'Approved At', 'Review Date'])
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

  if (!isApproved || isAlreadySent || isBlockedUncertainSendError_(sendError)) {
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
function processOutreachQueue_(forceDrafts) {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
  if (!spreadsheet) {
    Logger.log('Error: Active spreadsheet not accessible.');
    return;
  }

  const activeCampaignId = (typeof getStudioActiveCampaignId_ === 'function')
    ? String(getStudioActiveCampaignId_() || '').trim()
    : '';
  const activeCampLow = activeCampaignId.toLowerCase();

  // Fail closed if no Active Campaign is selected (never bypass the Active Campaign Scope Guard)
  if (!activeCampLow) {
    const noCampMsg = 'No Active Campaign is set in Dashboard B2 or Campaign Configuration. Select and save an Active Campaign in the Control Panel before dispatching outreach.';
    logSenderExecutionEvent_(spreadsheet, 'UNSPECIFIED', 'SERVICE_BYPASSED', 'Active Campaign Guard', 'ERROR', noCampMsg);
    if (ui) ui.alert('Active Campaign Required', noCampMsg, ui.ButtonSet.OK);
    else Logger.log(noCampMsg);
    return;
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
    return;
  }

  const sheet = spreadsheet.getSheetByName('Prospect Review Queue');
  if (!sheet) {
    if (ui) ui.alert('Prospect Review Queue sheet not found.');
    else Logger.log('Prospect Review Queue sheet not found.');
    return;
  }

  const initialLastRow = sheet.getLastRow();
  if (initialLastRow < 2) {
    const emptyMsg = 'No prospects found in Prospect Review Queue.';
    if (ui) ui.alert(emptyMsg);
    else Logger.log(emptyMsg);
    return;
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
      ui.alert('No Prospects Ready', noReadyMsg, ui.ButtonSet.OK);
      return;
    }

    let previewConfig;
    try {
      previewConfig = getCampaignSenderSettings_(spreadsheet, preview.queueToProcess[0].campaignId);
    } catch (previewCfgErr) {
      const pCfgMsg = String(previewCfgErr && previewCfgErr.message ? previewCfgErr.message : previewCfgErr);
      logSenderExecutionEvent_(spreadsheet, activeCampaignId, 'SERVICE_BYPASSED', 'Sender Ownership Guard', 'ERROR', pCfgMsg);
      ui.alert('Sender Configuration Blocked', pCfgMsg, ui.ButtonSet.OK);
      return;
    }

    const previewProv = String(previewConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
    const previewMode = forceDrafts
      ? (isMicrosoft365Provider_(previewProv.toLowerCase()) ? 'Microsoft 365 (Drafts Only)' : 'Workspace Gmail (Drafts Only)')
      : previewProv;
    const isPreviewLive = previewMode.toLowerCase().indexOf('draft') < 0;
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
      return;
    }
  }

  const batchRunId = 'RUN-' + Utilities.getUuid().slice(0, 12).toUpperCase();
  const runStartMs = Date.now();
  let leaseHeld = false;
  let ranBatchLoop = false;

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
  let effectiveMode = forceDrafts ? 'Workspace Gmail (Drafts Only)' : 'Workspace Gmail (Drafts Only)';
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
      if (ui) ui.alert('Outreach Dispatch Busy', busyMsg, ui.ButtonSet.OK);
      else Logger.log(busyMsg);
      return;
    }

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
        return;
      }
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
        SpreadsheetApp.flush();
        return;
      }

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
        SpreadsheetApp.flush();
        return;
      }

      const primaryCamp = uniqueCampaigns[0];
      const primaryConfig = campaignSettingsCache[primaryCamp] || {};
      primaryClient = primaryConfig.clientName;
      const configuredProv = String(primaryConfig.emailSenderProvider || 'Workspace Gmail (Drafts Only)').trim();
      effectiveMode = forceDrafts
        ? (isMicrosoft365Provider_(configuredProv.toLowerCase()) ? 'Microsoft 365 (Drafts Only)' : 'Workspace Gmail (Drafts Only)')
        : configuredProv;
      isLiveSendRun = effectiveMode.toLowerCase().indexOf('draft') < 0;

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
    } finally {
      if (stepALock.hasLock()) {
        try { stepALock.releaseLock(); } catch (eStepAUnlock) {}
      }
    }

    if (leaseHeld) {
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
              if (!uncertainSheetMarked || isRowLiveSend) {
                saveOutreachPersistedGuard_(item.dedupKey, {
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

              clearOutreachInflightReservation_(batchRunId);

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
              // Sheet still holds IN_FLIGHT_RESERVED if cell couldn't be updated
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
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.draftCreatedAtCol, nowIso);
                } catch (dErr) {
                  metaErrors.push('Draft Created At: ' + (dErr && dErr.message ? dErr.message : dErr));
                }
              }
              if (cols.sentAtCol >= 0 && (finalStatus === 'Sent' || finalStatus === 'Pushed to Sequencer')) {
                try {
                  writeSenderCellWithRetry_(sheet, postRowIdx, cols.sentAtCol, nowIso);
                } catch (sErr) {
                  metaErrors.push('Sent At: ' + (sErr && sErr.message ? sErr.message : sErr));
                }
              }

              // Record ISO Reviewed At timestamp if present and not already stamped
              if (cols.reviewedAtCol >= 0) {
                try {
                  const currRevAt = sheet.getRange(postRowIdx, cols.reviewedAtCol + 1).getValue();
                  if (!currRevAt) {
                    writeSenderCellWithRetry_(sheet, postRowIdx, cols.reviewedAtCol, nowIso);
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

  if (completionAlertBody) {
    if (ui) {
      ui.alert(completionAlertTitle || 'Outreach Completed', completionAlertBody, ui.ButtonSet.OK);
    } else {
      Logger.log(completionAlertBody);
    }
  }
}

/**
 * Helper: Identifies Microsoft 365 / Exchange Online provider labels.
 */
function isMicrosoft365Provider_(providerLower) {
  const p = String(providerLower || '').toLowerCase();
  return (
    p.indexOf('microsoft') >= 0 ||
    p.indexOf('m365') >= 0 ||
    p.indexOf('exchange') >= 0 ||
    p.indexOf('outlook') >= 0
  );
}

/**
 * Universal Dispatcher: Routes to Microsoft 365 (Graph API), Google Workspace (local or client relay),
 * Smartlead, Instantly, or Custom Webhook. Fail-closed if clientName is unresolved.
 * Bounds all external REST requests inside a 75s per-row budget (< 90s lease TTL).
 */
function dispatchOutreach_(item, provider, config, spreadsheet, msTokenCache) {
  const p = String(provider || '').toLowerCase();
  const cfg = config || {};
  const senderName = String(cfg.senderName || '').trim();
  const senderEmail = String(cfg.senderEmail || '').trim();
  const replyToEmail = String(cfg.replyToEmail || senderEmail || '').trim();
  const clientName = String(cfg.clientName || '').trim();

  if (!clientName) {
    throw createOutreachDispatchError_(
      'Cannot dispatch outreach: Client / Owner is unresolved (fail-closed security guard).',
      false
    );
  }
  const isLocal = isSenderLocalAgencyClient_(clientName);
  const rowDeadlineMs = Date.now() + OUTREACH_ROW_DISPATCH_BUDGET_MS_;

  // 1. Microsoft 365 / Exchange Online (Check BEFORE Workspace 'draft'/'direct' match)
  if (isMicrosoft365Provider_(p)) {
    return dispatchMicrosoft365Outreach_(item, p, cfg, spreadsheet, msTokenCache, rowDeadlineMs);
  }

  // 2. Google Workspace Drafts & Direct Send
  if (p.indexOf('draft') >= 0 || p.indexOf('gmail') >= 0 || p.indexOf('workspace') >= 0 || p.indexOf('direct') >= 0) {
    const isDraftMode = p.indexOf('draft') >= 0;

    if (isLocal) {
      const mailOptions = {};
      if (senderName) mailOptions.name = senderName;
      if (replyToEmail && replyToEmail.indexOf('@') > 0) mailOptions.replyTo = replyToEmail;

      if (senderEmail && senderEmail.indexOf('@') > 0) {
        try {
          const currentUser = Session.getActiveUser().getEmail();
          if (currentUser && senderEmail.toLowerCase() !== currentUser.toLowerCase()) {
            mailOptions.from = senderEmail;
          }
        } catch (e) {}
      }

      if (isDraftMode) {
        let draft;
        try {
          draft = GmailApp.createDraft(item.email, item.subject, item.body, mailOptions);
        } catch (aliasErr) {
          const aliasErrMsg = String(aliasErr && aliasErr.message ? aliasErr.message : aliasErr);
          const isAliasRejection = /alias|from\s+address|invalid\s+argument|not\s+authorized/i.test(aliasErrMsg);
          if (mailOptions.from && isAliasRejection) {
            delete mailOptions.from;
            try {
              draft = GmailApp.createDraft(item.email, item.subject, item.body, mailOptions);
            } catch (retryDraftErr) {
              const retryMsg = String(retryDraftErr && retryDraftErr.message ? retryDraftErr.message : retryDraftErr);
              throw createOutreachDispatchError_(retryMsg, !isDeterministicGmailPreSendError_(retryDraftErr));
            }
          } else {
            throw createOutreachDispatchError_(aliasErrMsg, !isDeterministicGmailPreSendError_(aliasErr));
          }
        }
        const draftId = draft ? draft.getId() : '';
        return {
          status: 'draft_created',
          provider: 'Gmail',
          draftId: draftId,
          providerMessageId: draftId,
          queueTrackId: draftId
        };
      }

      // Direct Send via createDraft().send() so we capture GmailMessage ID & RFC Message-ID.
      // Any failure creating the draft BEFORE .send() is invoked is a definite pre-send failure.
      let draftToSend;
      try {
        draftToSend = GmailApp.createDraft(item.email, item.subject, item.body, mailOptions);
      } catch (aliasErr) {
        const aliasErrMsg = String(aliasErr && aliasErr.message ? aliasErr.message : aliasErr);
        const isAliasRejection = /alias|from\s+address|invalid\s+argument|not\s+authorized/i.test(aliasErrMsg);
        if (mailOptions.from && isAliasRejection) {
          delete mailOptions.from;
          try {
            draftToSend = GmailApp.createDraft(item.email, item.subject, item.body, mailOptions);
          } catch (retryDraftErr) {
            throw createOutreachDispatchError_(
              String(retryDraftErr && retryDraftErr.message ? retryDraftErr.message : retryDraftErr),
              false
            );
          }
        } else {
          throw createOutreachDispatchError_(aliasErrMsg, false);
        }
      }

      if (!draftToSend) {
        throw createOutreachDispatchError_('Failed to create local Gmail draft before sending.', false);
      }

      let sentMsg;
      try {
        sentMsg = draftToSend.send();
      } catch (sendErr) {
        const sendErrMsg = String(sendErr && sendErr.message ? sendErr.message : sendErr);
        throw createOutreachDispatchError_(sendErrMsg, !isDeterministicGmailPreSendError_(sendErr));
      }

      let sentMsgId = '';
      let rfcMsgId = '';
      try {
        sentMsgId = sentMsg ? (sentMsg.getId() || '') : '';
        rfcMsgId = sentMsg ? (sentMsg.getHeader('Message-ID') || '') : '';
      } catch (idErr) {}

      const finalMsgId = rfcMsgId || sentMsgId || ('gmail-' + Utilities.getUuid());
      return {
        status: 'sent',
        provider: 'Gmail',
        messageId: sentMsgId,
        rfcMessageId: rfcMsgId,
        providerMessageId: finalMsgId,
        queueTrackId: finalMsgId
      };
    }

    // External Client Workspace Relay (Option A): Strictly routes via client's own Relay Web App
    const relayUrl = getSenderApiKey_('GMAIL_RELAY_URL', spreadsheet, cfg);
    const relaySecret = getSenderApiKey_('GMAIL_RELAY_SECRET', spreadsheet, cfg);

    if (!/^https:\/\//i.test(relayUrl)) {
      throw createOutreachDispatchError_('Client Gmail Relay URL for "' + clientName + '" must start with https://.', false);
    }

    const relayPayload = {
      secret: relaySecret,
      action: isDraftMode ? 'createDraft' : 'sendEmail',
      to: item.email,
      subject: item.subject,
      body: item.body,
      senderName: senderName,
      senderEmail: senderEmail,
      replyTo: replyToEmail,
      campaignId: item.campaignId,
      clientName: clientName
    };

    const relayTimeoutSec = resolveOutreachFetchTimeoutSeconds_(
      OUTREACH_HTTP_TIMEOUT_SECONDS_,
      rowDeadlineMs,
      10,
      ''
    );

    let relayRes;
    try {
      relayRes = UrlFetchApp.fetch(relayUrl, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(relayPayload),
        muteHttpExceptions: true,
        timeoutSeconds: relayTimeoutSec
      });
    } catch (fetchErr) {
      const fetchMsg = String(fetchErr && fetchErr.message ? fetchErr.message : fetchErr);
      throw createOutreachDispatchError_(
        'Client Gmail Relay transport/timeout error (' + relayTimeoutSec + 's limit): ' + fetchMsg,
        true
      );
    }

    const relayCode = relayRes.getResponseCode();
    const relayText = relayRes.getContentText() || '';

    if (relayCode >= 300) {
      throw createOutreachDispatchError_(
        'Client Gmail Relay HTTP ' + relayCode + ': ' + relayText.slice(0, 200),
        !isDefinitePreSendHttpStatus_(relayCode)
      );
    }

    let parsedRelay;
    try {
      parsedRelay = JSON.parse(relayText);
    } catch (parseErr) {
      const lowerRelayHtml = relayText.toLowerCase();
      const isDeploymentAuthHtml = (
        lowerRelayHtml.indexOf('accounts.google.com') >= 0 ||
        lowerRelayHtml.indexOf('authorization is required') >= 0 ||
        lowerRelayHtml.indexOf('you need permission') >= 0 ||
        lowerRelayHtml.indexOf('sorry, unable to open the file') >= 0 ||
        lowerRelayHtml.indexOf('<title>sign in') >= 0
      );
      throw createOutreachDispatchError_(
        'Client Gmail Relay for "' + clientName + '" returned non-JSON response. ' +
        'Ensure the client\'s Relay Web App is deployed with "Execute as: Me" and "Who has access: Anyone".',
        !isDeploymentAuthHtml
      );
    }

    if (!parsedRelay || parsedRelay.success !== true) {
      const relayErrMsg = (parsedRelay && parsedRelay.error ? String(parsedRelay.error) : relayText.slice(0, 200));
      let isRelayAmbiguous = true;
      if (parsedRelay && typeof parsedRelay.ambiguous === 'boolean') {
        isRelayAmbiguous = parsedRelay.ambiguous;
      } else {
        const lowRelayErr = relayErrMsg.toLowerCase();
        if (
          lowRelayErr.indexOf('unauthorized') >= 0 ||
          lowRelayErr.indexOf('invalid secret') >= 0 ||
          lowRelayErr.indexOf('secret mismatch') >= 0 ||
          lowRelayErr.indexOf('missing required') >= 0 ||
          lowRelayErr.indexOf('unsupported action') >= 0 ||
          lowRelayErr.indexOf('limit exceeded') >= 0 ||
          lowRelayErr.indexOf('service invoked too many times') >= 0 ||
          lowRelayErr.indexOf('invalid email') >= 0 ||
          lowRelayErr.indexOf('invalid argument') >= 0
        ) {
          isRelayAmbiguous = false;
        }
      }
      throw createOutreachDispatchError_('Client Gmail Relay error: ' + relayErrMsg, isRelayAmbiguous);
    }

    const relayDraftId = parsedRelay.draftId || '';
    const relayMsgId = parsedRelay.rfcMessageId || parsedRelay.messageId || relayDraftId || '';
    return {
      status: isDraftMode ? 'draft_created_client_relay' : 'sent_client_relay',
      provider: 'Gmail',
      draftId: relayDraftId,
      providerMessageId: relayMsgId,
      queueTrackId: isDraftMode ? relayDraftId : relayMsgId
    };
  }

  // 3. Smartlead Sequencer Integration (Option B)
  if (p.indexOf('smartlead') >= 0) {
    const apiKey = getSenderApiKey_('SMARTLEAD_API_KEY', spreadsheet, cfg);
    const campaignId = String(cfg.emailSenderEndpoint || cfg['Smartlead Campaign ID'] || '').trim();
    if (!apiKey) throw createOutreachDispatchError_('SMARTLEAD_API_KEY not found in Project Settings > Script Properties.', false);
    if (!campaignId) throw createOutreachDispatchError_('Smartlead Campaign ID is missing in Email Sender Endpoint.', false);

    const url = 'https://server.smartlead.ai/api/v1/campaigns/' + encodeURIComponent(campaignId) + '/leads?api_key=' + encodeURIComponent(apiKey);
    const nameParts = (item.leadName || '').trim().split(' ');
    const firstName = nameParts[0] || '';
    const lastName = nameParts.slice(1).join(' ') || '';

    const payload = {
      lead_list: [{
        email: item.email,
        first_name: firstName,
        last_name: lastName,
        company_name: item.companyName,
        custom_fields: {
          draft_subject: item.subject,
          draft_body: item.body,
          sender_name: senderName,
          sender_email: senderEmail,
          reply_to: replyToEmail,
          client_name: clientName
        }
      }]
    };

    executeOutreachHttpPost_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Smartlead', rowDeadlineMs);
    return { status: 'pushed_smartlead' };
  }

  // 4. Instantly Sequencer Integration (Option B)
  if (p.indexOf('instantly') >= 0) {
    const apiKey = getSenderApiKey_('INSTANTLY_API_KEY', spreadsheet, cfg);
    const campaignId = String(cfg.emailSenderEndpoint || cfg['Instantly Campaign ID'] || '').trim();
    if (!apiKey) throw createOutreachDispatchError_('INSTANTLY_API_KEY not found in Project Settings > Script Properties.', false);
    if (!campaignId) throw createOutreachDispatchError_('Instantly Campaign ID is missing in Email Sender Endpoint.', false);

    const url = 'https://api.instantly.ai/api/v1/lead/add';
    const nameParts = (item.leadName || '').trim().split(' ');
    const firstName = nameParts[0] || '';
    const lastName = nameParts.slice(1).join(' ') || '';

    const payload = {
      api_key: apiKey,
      campaign_id: campaignId,
      email: item.email,
      first_name: firstName,
      last_name: lastName,
      company_name: item.companyName,
      custom_variables: {
        draft_subject: item.subject,
        draft_body: item.body,
        sender_name: senderName,
        sender_email: senderEmail,
        reply_to: replyToEmail,
        client_name: clientName
      }
    };

    executeOutreachHttpPost_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Instantly', rowDeadlineMs);
    return { status: 'pushed_instantly' };
  }

  // 5. Custom HTTPS Webhook (Zapier, Make, n8n, CRM)
  if (p.indexOf('webhook') >= 0 || p.indexOf('custom') >= 0) {
    let webhookUrl = String(cfg.emailSenderEndpoint || '').trim();
    if (!webhookUrl && typeof resolveClientScopedSecret_ === 'function') {
      const urlRes = resolveClientScopedSecret_(
        ['WEBHOOK_URL', 'EMAIL_SENDER_WEBHOOK_URL'],
        { campaignId: cfg.campaignId, clientName: clientName },
        { throwOnMissing: false, spreadsheet: spreadsheet }
      );
      if (urlRes.key) webhookUrl = urlRes.key;
    }

    if (!webhookUrl || !/^https:\/\//i.test(webhookUrl)) {
      throw createOutreachDispatchError_('A valid HTTPS Webhook Endpoint is required in Email Sender Endpoint.', false);
    }

    const headers = {};
    if (typeof resolveClientScopedSecret_ === 'function') {
      const secretRes = resolveClientScopedSecret_(
        ['WEBHOOK_SECRET'],
        { campaignId: cfg.campaignId, clientName: clientName },
        { throwOnMissing: false, spreadsheet: spreadsheet }
      );
      if (secretRes.key) {
        headers['X-Webhook-Secret'] = secretRes.key;
      }
    }

    const payload = {
      campaignId: item.campaignId,
      clientName: clientName,
      email: item.email,
      leadName: item.leadName,
      companyName: item.companyName,
      subject: item.subject,
      body: item.body,
      senderName: senderName,
      senderTitle: cfg.senderTitle || '',
      senderCompany: cfg.senderCompany || '',
      senderEmail: senderEmail,
      replyToEmail: replyToEmail,
      timestamp: new Date().toISOString()
    };

    executeOutreachHttpPost_(webhookUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: headers,
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Webhook', rowDeadlineMs);
    return { status: 'pushed_webhook' };
  }

  throw createOutreachDispatchError_('Unsupported email sender provider: ' + provider, false);
}

/**
 * Microsoft 365 / Exchange Online Dispatcher (Microsoft Graph API v1.0).
 * Strictly isolated per verified Client / Owner using MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET.
 * Uses ImmutableId + Draft-then-Send on Direct Send to capture internetMessageId & conversationId,
 * with all sequential Graph HTTP calls clamped inside rowDeadlineMs (< 90s lease TTL).
 */
function dispatchMicrosoft365Outreach_(item, providerLower, config, spreadsheet, msTokenCache, rowDeadlineMs) {
  const cfg = config || {};
  const clientName = String(cfg.clientName || '').trim();
  if (!clientName) {
    throw createOutreachDispatchError_('Cannot dispatch Microsoft 365 outreach: Client / Owner is unresolved.', false);
  }

  const deadlineMs = (rowDeadlineMs && isFinite(Number(rowDeadlineMs)))
    ? Number(rowDeadlineMs)
    : (Date.now() + OUTREACH_ROW_DISPATCH_BUDGET_MS_);

  const isLocal = isSenderLocalAgencyClient_(clientName);
  const prefix = (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function')
    ? normalizeClientPropertyPrefix_(clientName)
    : (!isLocal ? ('CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_') + '_') : '');

  const tenantId = getSenderApiKey_('MS_TENANT_ID', spreadsheet, cfg);
  const clientId = getSenderApiKey_('MS_CLIENT_ID', spreadsheet, cfg);
  const clientSecret = getSenderApiKey_('MS_CLIENT_SECRET', spreadsheet, cfg);

  if (!tenantId || !clientId || !clientSecret) {
    throw createOutreachDispatchError_(
      'Missing Microsoft 365 credentials for "' + clientName + '". ' +
      'Set "' + prefix + 'MS_TENANT_ID", "' + prefix + 'MS_CLIENT_ID", and "' + prefix + 'MS_CLIENT_SECRET" ' +
      'in Project Settings > Script Properties.',
      false
    );
  }

  let senderEmail = String(cfg.senderEmail || '').trim();
  if (!senderEmail && typeof resolveClientScopedSecret_ === 'function') {
    const emailFallback = resolveClientScopedSecret_(
      ['MS_SENDER_EMAIL'],
      { campaignId: cfg.campaignId, clientName: clientName },
      { throwOnMissing: false, spreadsheet: spreadsheet }
    );
    if (emailFallback && emailFallback.key) {
      senderEmail = String(emailFallback.key).trim();
    }
  }

  if (!senderEmail || senderEmail.indexOf('@') < 1) {
    throw createOutreachDispatchError_(
      'Microsoft 365 requires a valid "Sender Email / Mailbox" (Exchange Online mailbox address, e.g. sales@clientdomain.com) ' +
      'in the Campaign Control Panel Sender Profile.',
      false
    );
  }

  const senderName = String(cfg.senderName || '').trim();
  const replyToEmail = String(cfg.replyToEmail || senderEmail).trim();
  const isDraftMode = String(providerLower || '').toLowerCase().indexOf('draft') >= 0;

  const accessToken = getMicrosoftGraphAccessToken_(tenantId, clientId, clientSecret, clientName, msTokenCache, deadlineMs);

  const toRecipient = {
    emailAddress: {
      address: item.email
    }
  };
  if (item.leadName) {
    toRecipient.emailAddress.name = item.leadName;
  }

  const messageObj = {
    subject: item.subject,
    body: {
      contentType: 'Text',
      content: item.body
    },
    toRecipients: [toRecipient]
  };

  if (replyToEmail && replyToEmail.indexOf('@') > 0) {
    const replyAddr = { address: replyToEmail };
    if (senderName) replyAddr.name = senderName;
    messageObj.replyTo = [{ emailAddress: replyAddr }];
  }

  // Create draft first (works for Drafts Only AND captures internetMessageId for Direct Send)
  const createDraftPayload = Object.assign({}, messageObj, { isDraft: true });
  const draftUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(senderEmail) + '/messages';
  const draftTimeoutSec = resolveOutreachFetchTimeoutSeconds_(
    OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_,
    deadlineMs,
    8,
    'Microsoft Graph draft creation'
  );

  let draftRes;
  try {
    draftRes = UrlFetchApp.fetch(draftUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        Authorization: 'Bearer ' + accessToken,
        Prefer: 'IdType="ImmutableId"'
      },
      payload: JSON.stringify(createDraftPayload),
      muteHttpExceptions: true,
      timeoutSeconds: draftTimeoutSec
    });
  } catch (draftFetchErr) {
    const draftFetchMsg = String(draftFetchErr && draftFetchErr.message ? draftFetchErr.message : draftFetchErr);
    throw createOutreachDispatchError_(
      'Microsoft Graph transport/timeout while creating draft (' + draftTimeoutSec + 's limit): ' + draftFetchMsg,
      isDraftMode
    );
  }

  const draftCode = draftRes.getResponseCode();
  const draftText = draftRes.getContentText() || '';

  if (draftCode >= 200 && draftCode < 300) {
    let parsedDraft = {};
    try {
      parsedDraft = JSON.parse(draftText || '{}');
    } catch (e) {}

    const draftId = parsedDraft.id || '';
    const internetMessageId = parsedDraft.internetMessageId || '';
    const conversationId = parsedDraft.conversationId || '';

    if (isDraftMode) {
      return {
        status: 'draft_created_microsoft365',
        provider: 'Microsoft 365',
        draftId: draftId,
        providerMessageId: internetMessageId || draftId,
        queueTrackId: draftId,
        conversationId: conversationId
      };
    }

    if (!draftId) {
      throw createOutreachDispatchError_(
        'Microsoft Graph created draft without returning an id; message was not sent.',
        false
      );
    }

    const sendDraftUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(senderEmail) +
      '/messages/' + encodeURIComponent(draftId) + '/send';
    const sendTimeoutSec = resolveOutreachFetchTimeoutSeconds_(
      OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_,
      deadlineMs,
      12,
      ''
    );

    let sendDraftRes;
    try {
      sendDraftRes = UrlFetchApp.fetch(sendDraftUrl, {
        method: 'post',
        headers: {
          Authorization: 'Bearer ' + accessToken
        },
        payload: '',
        muteHttpExceptions: true,
        timeoutSeconds: sendTimeoutSec
      });
    } catch (sendDraftFetchErr) {
      const sendDraftFetchMsg = String(sendDraftFetchErr && sendDraftFetchErr.message ? sendDraftFetchErr.message : sendDraftFetchErr);
      throw createOutreachDispatchError_(
        'Microsoft Graph transport/timeout while sending draft ' + draftId + ' (' + sendTimeoutSec + 's limit): ' + sendDraftFetchMsg,
        true
      );
    }

    const sendDraftCode = sendDraftRes.getResponseCode();
    const sendDraftText = sendDraftRes.getContentText() || '';
    if (sendDraftCode < 200 || sendDraftCode >= 300) {
      throw createOutreachDispatchError_(
        parseMicrosoftGraphError_(sendDraftCode, sendDraftText, 'send created draft', senderEmail),
        !isDefinitePreSendHttpStatus_(sendDraftCode)
      );
    }

    const finalMsgId = internetMessageId || draftId;
    return {
      status: 'sent_microsoft365',
      provider: 'Microsoft 365',
      draftId: draftId,
      providerMessageId: finalMsgId,
      queueTrackId: finalMsgId,
      conversationId: conversationId
    };
  }

  if (isDraftMode) {
    throw createOutreachDispatchError_(
      parseMicrosoftGraphError_(draftCode, draftText, 'create draft', senderEmail),
      !isDefinitePreSendHttpStatus_(draftCode)
    );
  }

  if (draftCode === 403) {
    const sendUrl = 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(senderEmail) + '/sendMail';
    const sendMailTimeoutSec = resolveOutreachFetchTimeoutSeconds_(
      OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_,
      deadlineMs,
      12,
      'Microsoft Graph sendMail'
    );

    let sendRes;
    try {
      sendRes = UrlFetchApp.fetch(sendUrl, {
        method: 'post',
        contentType: 'application/json',
        headers: {
          Authorization: 'Bearer ' + accessToken
        },
        payload: JSON.stringify({
          message: messageObj,
          saveToSentItems: true
        }),
        muteHttpExceptions: true,
        timeoutSeconds: sendMailTimeoutSec
      });
    } catch (sendMailFetchErr) {
      const sendMailFetchMsg = String(sendMailFetchErr && sendMailFetchErr.message ? sendMailFetchErr.message : sendMailFetchErr);
      throw createOutreachDispatchError_(
        'Microsoft Graph transport/timeout during sendMail (' + sendMailTimeoutSec + 's limit): ' + sendMailFetchMsg,
        true
      );
    }

    const sendCode = sendRes.getResponseCode();
    const sendText = sendRes.getContentText() || '';
    if (sendCode < 200 || sendCode >= 300) {
      throw createOutreachDispatchError_(
        parseMicrosoftGraphError_(sendCode, sendText, 'send email', senderEmail),
        !isDefinitePreSendHttpStatus_(sendCode)
      );
    }

    const fallbackId = 'm365-' + Utilities.getUuid();
    return {
      status: 'sent_microsoft365',
      provider: 'Microsoft 365',
      providerMessageId: fallbackId,
      queueTrackId: fallbackId
    };
  }

  throw createOutreachDispatchError_(
    parseMicrosoftGraphError_(draftCode, draftText, 'create message before send', senderEmail),
    false
  );
}

/**
 * Retrieves and caches an App-Only Microsoft Graph OAuth2 token via client_credentials flow.
 * Always pre-send (never dispatches messages or creates drafts) and uses bounded timeoutSeconds.
 */
function getMicrosoftGraphAccessToken_(tenantId, clientId, clientSecret, clientName, msTokenCache, rowDeadlineMs) {
  const cache = msTokenCache || {};
  const cacheKey = tenantId + '::' + clientId;
  const cached = cache[cacheKey];

  if (cached && cached.token && cached.expiresAt > Date.now() + 60000) {
    return cached.token;
  }

  const oauthTimeoutSec = resolveOutreachFetchTimeoutSeconds_(
    OUTREACH_MS_OAUTH_TIMEOUT_SECONDS_,
    rowDeadlineMs,
    8,
    'Microsoft 365 OAuth authentication'
  );

  const tokenUrl = 'https://login.microsoftonline.com/' + encodeURIComponent(tenantId) + '/oauth2/v2.0/token';
  let res;
  try {
    res = UrlFetchApp.fetch(tokenUrl, {
      method: 'post',
      payload: {
        client_id: clientId,
        client_secret: clientSecret,
        scope: 'https://graph.microsoft.com/.default',
        grant_type: 'client_credentials'
      },
      muteHttpExceptions: true,
      timeoutSeconds: oauthTimeoutSec
    });
  } catch (oauthFetchErr) {
    throw createOutreachDispatchError_(
      'Microsoft 365 OAuth authentication failed for "' + clientName + '" (' + oauthTimeoutSec + 's limit): ' +
      String(oauthFetchErr && oauthFetchErr.message ? oauthFetchErr.message : oauthFetchErr),
      false
    );
  }

  const code = res.getResponseCode();
  const text = res.getContentText() || '';
  let parsed = {};
  try {
    parsed = JSON.parse(text || '{}');
  } catch (e) {}

  if (code < 200 || code >= 300 || !parsed.access_token) {
    const oauthErr = parsed.error_description || parsed.error || text.slice(0, 220);
    throw createOutreachDispatchError_(
      'Microsoft 365 OAuth authentication failed for "' + clientName + '" (HTTP ' + code + '): ' +
      String(oauthErr).replace(/\s+/g, ' ').trim(),
      false
    );
  }

  const expiresInSec = Number(parsed.expires_in) || 3599;
  cache[cacheKey] = {
    token: parsed.access_token,
    expiresAt: Date.now() + expiresInSec * 1000
  };

  return parsed.access_token;
}

/**
 * Formats Microsoft Graph HTTP errors into clear operational messages without exposing secrets.
 */
function parseMicrosoftGraphError_(statusCode, bodyText, actionLabel, senderEmail) {
  let errCode = '';
  let errMsg = String(bodyText || '').slice(0, 250);
  try {
    const parsed = JSON.parse(bodyText || '{}');
    if (parsed && parsed.error) {
      errCode = String(parsed.error.code || '');
      errMsg = String(parsed.error.message || errMsg);
    }
  } catch (e) {}

  let hint = '';
  if (statusCode === 403 || errCode === 'ErrorAccessDenied') {
    hint = ' Ensure Microsoft Graph Application permissions (Mail.ReadWrite for drafts, Mail.Send for direct send) have Admin Consent in Entra ID.';
  } else if (statusCode === 404 || errCode === 'ResourceNotFound' || errCode === 'ErrorInvalidUser' || errCode === 'MailboxNotEnabledForRESTAPI') {
    hint = ' Verify "' + senderEmail + '" is an active Exchange Online primary mailbox / UPN.';
  }

  return 'Microsoft Graph failed to ' + actionLabel + ' (HTTP ' + statusCode + (errCode ? ' - ' + errCode : '') + '): ' + errMsg + hint;
}

/**
 * Dynamically resolves sender profile, provider configuration, and verified Client / Owner per Campaign ID.
 * Fails closed if campaignId or its Client / Owner cannot be verified.
 */
function getCampaignSenderSettings_(spreadsheet, campaignId) {
  const settings = {
    campaignId: campaignId,
    clientName: '',
    emailSenderProvider: '',
    emailSenderEndpoint: '',
    senderName: '',
    senderTitle: '',
    senderCompany: '',
    senderEmail: '',
    replyToEmail: ''
  };

  if (!spreadsheet || !campaignId) {
    throw new Error('Cannot resolve sender settings: Campaign ID is required.');
  }

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const campData = campSheet.getDataRange().getValues();
    const headers = campData[0].map(function(h) {
      return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    });

    const idIdx = headers.indexOf('CAMPAIGNID') >= 0 ? headers.indexOf('CAMPAIGNID') : 0;
    const deptIdx = headers.indexOf('DEPARTMENT') >= 0 ? headers.indexOf('DEPARTMENT') : 2;
    const provIdx = headers.indexOf('EMAILSENDERPROVIDER');
    const endIdx = headers.indexOf('EMAILSENDERENDPOINT');
    const nameIdx = headers.indexOf('SENDERNAME');
    const titleIdx = headers.indexOf('SENDERTITLE');
    const compIdx = headers.indexOf('SENDERCOMPANY');
    const jsonIdx = headers.indexOf('CAMPAIGNCONFIGJSON');

    for (let r = 1; r < campData.length; r++) {
      if (String(campData[r][idIdx] || '').trim().toLowerCase() === campaignId.toLowerCase()) {
        if (jsonIdx >= 0 && campData[r][jsonIdx]) {
          try {
            const parsed = JSON.parse(campData[r][jsonIdx]);
            if (parsed && typeof parsed === 'object') {
              if (parsed.department) settings.clientName = String(parsed.department).trim();
              if (parsed.emailSenderProvider) settings.emailSenderProvider = parsed.emailSenderProvider;
              if (parsed.emailSenderEndpoint) settings.emailSenderEndpoint = parsed.emailSenderEndpoint;
              if (parsed.senderName) settings.senderName = parsed.senderName;
              if (parsed.senderTitle) settings.senderTitle = parsed.senderTitle;
              if (parsed.senderCompany) settings.senderCompany = parsed.senderCompany;
              if (parsed.senderEmail) settings.senderEmail = String(parsed.senderEmail).trim();
              if (parsed.replyToEmail) settings.replyToEmail = String(parsed.replyToEmail).trim();
            }
          } catch (e) {}
        }
        if (deptIdx >= 0 && campData[r][deptIdx]) settings.clientName = String(campData[r][deptIdx]).trim();
        if (provIdx >= 0 && campData[r][provIdx]) settings.emailSenderProvider = String(campData[r][provIdx]).trim();
        if (endIdx >= 0 && campData[r][endIdx]) settings.emailSenderEndpoint = String(campData[r][endIdx]).trim();
        if (nameIdx >= 0 && campData[r][nameIdx]) settings.senderName = String(campData[r][nameIdx]).trim();
        if (titleIdx >= 0 && campData[r][titleIdx]) settings.senderTitle = String(campData[r][titleIdx]).trim();
        if (compIdx >= 0 && campData[r][compIdx]) settings.senderCompany = String(campData[r][compIdx]).trim();
        break;
      }
    }
  }

  const pSheet = spreadsheet.getSheetByName('Persona Mapper Settings');
  if (pSheet && pSheet.getLastRow() > 1) {
    const pData = pSheet.getDataRange().getValues();
    for (let r = 1; r < pData.length; r++) {
      if (String(pData[r][0] || '').trim().toLowerCase() === campaignId.toLowerCase()) {
        if (!settings.emailSenderProvider && pData[r][37]) settings.emailSenderProvider = String(pData[r][37]).trim();
        if (!settings.emailSenderEndpoint && pData[r][38]) settings.emailSenderEndpoint = String(pData[r][38]).trim();
        break;
      }
    }
  }

  const configSheet = spreadsheet.getSheetByName('Campaign Configuration');
  if (configSheet && configSheet.getLastRow() > 1) {
    const cfgData = configSheet.getDataRange().getValues();
    const cfgDict = {};
    for (let r = 1; r < cfgData.length; r++) {
      const k = String(cfgData[r][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (k) cfgDict[k] = cfgData[r][1];
    }
    const currentActiveId = String(cfgDict['CAMPAIGNID'] || '').trim();
    if (currentActiveId && currentActiveId.toLowerCase() === campaignId.toLowerCase()) {
      if (!settings.clientName && (cfgDict['DEPARTMENT'] || cfgDict['CLIENTOWNER'] || cfgDict['CLIENT'])) {
        settings.clientName = String(cfgDict['DEPARTMENT'] || cfgDict['CLIENTOWNER'] || cfgDict['CLIENT']).trim();
      }
      if (!settings.emailSenderProvider && (cfgDict['EMAILSENDERPROVIDER'] || cfgDict['DISPATCHMODE'])) {
        settings.emailSenderProvider = String(cfgDict['EMAILSENDERPROVIDER'] || cfgDict['DISPATCHMODE']).trim();
      }
      if (!settings.emailSenderEndpoint && cfgDict['EMAILSENDERENDPOINT']) settings.emailSenderEndpoint = String(cfgDict['EMAILSENDERENDPOINT']).trim();
      if (!settings.senderName && cfgDict['SENDERNAME']) settings.senderName = String(cfgDict['SENDERNAME']).trim();
      if (!settings.senderTitle && cfgDict['SENDERTITLE']) settings.senderTitle = String(cfgDict['SENDERTITLE']).trim();
      if (!settings.senderCompany && cfgDict['SENDERCOMPANY']) settings.senderCompany = String(cfgDict['SENDERCOMPANY']).trim();
      if (!settings.senderEmail && (cfgDict['SENDEREMAIL'] || cfgDict['SENDERMAILBOX'])) settings.senderEmail = String(cfgDict['SENDEREMAIL'] || cfgDict['SENDERMAILBOX']).trim();
      if (!settings.replyToEmail && (cfgDict['REPLYTOEMAIL'] || cfgDict['REPLYTO'])) settings.replyToEmail = String(cfgDict['REPLYTOEMAIL'] || cfgDict['REPLYTO']).trim();
    }
  }

  // Strictly verify ownership against authoritative record (fail closed on missing/mismatched owner)
  if (typeof resolveCampaignClientName_ === 'function') {
    settings.clientName = resolveCampaignClientName_(campaignId, settings.clientName, spreadsheet, {
      throwOnUnresolved: true,
      throwOnMismatch: true
    });
  } else if (!settings.clientName) {
    throw new Error('Campaign "' + campaignId + '" has no assigned Client / Owner ("Department").');
  }

  if (!settings.emailSenderProvider) {
    settings.emailSenderProvider = 'Workspace Gmail (Drafts Only)';
  }

  return settings;
}

function isValidSenderSecretValue_(val) {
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
 * Strict Client-Scoped Sender Credential Resolver (Script Properties only).
 * For external clients, strictly requires CLIENT_{NAME}_{keyName} (zero local fallback).
 * Fails closed on unresolved ownership, UserProperties, or sheet cells.
 */
function getSenderApiKey_(keyName, spreadsheet, config) {
  const ctx = {
    campaignId: (config && config.campaignId) ? config.campaignId : '',
    clientName: (config && config.clientName) ? config.clientName : ''
  };

  if (typeof resolveClientScopedSecret_ === 'function') {
    try {
      const resolved = resolveClientScopedSecret_(
        [keyName],
        ctx,
        {
          serviceLabel: 'Email Sender (' + keyName + ')',
          throwOnMissing: true,
          spreadsheet: spreadsheet
        }
      );
      return resolved.key || '';
    } catch (secretErr) {
      throw createOutreachDispatchError_(
        String(secretErr && secretErr.message ? secretErr.message : secretErr),
        false
      );
    }
  }

  const clientName = String(ctx.clientName || '').trim();
  if (!clientName) {
    throw createOutreachDispatchError_(
      'Cannot resolve sender credential "' + keyName + '": Client / Owner is unresolved.',
      false
    );
  }

  const isLocal = isSenderLocalAgencyClient_(clientName);
  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  if (!isLocal) {
    const prefix = typeof normalizeClientPropertyPrefix_ === 'function'
      ? normalizeClientPropertyPrefix_(clientName)
      : ('CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_') + '_');
    const targetClientKey = (prefix + keyName).toUpperCase().replace(/[^A-Z0-9]/g, '');
    for (let k in scriptProps) {
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === targetClientKey && isValidSenderSecretValue_(scriptProps[k])) {
        return String(scriptProps[k]).trim();
      }
    }
    throw createOutreachDispatchError_(
      'Missing client credential "' + prefix + keyName + '" in Project Settings > Script Properties.',
      false
    );
  }

  const targetKey = String(keyName || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  for (let k in scriptProps) {
    if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
    if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === targetKey && isValidSenderSecretValue_(scriptProps[k])) {
      return String(scriptProps[k]).trim();
    }
  }

  throw createOutreachDispatchError_(
    'Missing local agency credential "' + keyName + '" in Project Settings > Script Properties.',
    false
  );
}