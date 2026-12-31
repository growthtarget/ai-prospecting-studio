/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * OPTIONAL AUTO-TRIAGE (GREEN / YELLOW / RED) & PIPELINE ORCHESTRATOR
 * ============================================================================
 * File: AutoPipeline.js
 *
 * CAPABILITIES:
 * 1. Completely Optional ("Workflow Mode": "Manual" vs. "Auto", and
 *    "AI Critic": OFF vs. ON stored per campaign in Campaigns Col AA JSON).
 * 2. Policy-Driven Green / Yellow / Red Triage:
 *    - Companies (Company Intelligence + Company Database):
 *      * Green  (#d9ead3): Qualified + Verified + Country & Industry known
 *                          (+ optional 1-pass AI Critic) -> "Accepted"
 *      * Yellow (#fff2cc): Needs Review / Unverified / missing Country or
 *                          Industry / AI Critic uncertain -> stays "Pending"
 *      * Red    (#f4cccc): Disqualified / Direct Competitor / below score -> "Rejected"
 *    - Personas & Copy (Prospect Review Queue + Persona Leads):
 *      * Green  (#d9ead3): Passed + Clear + strictly "valid" email (<90d) +
 *                          scores pass (+ optional AI Copy Critic) -> "Approved"
 *      * Yellow (#fff2cc): catch-all / risky / unverified / >90d expired /
 *                          borderline score / AI flagged -> stays "Needs Review"
 *      * Red    (#f4cccc): Invalid / Suppressed / Role-based -> "Rejected"
 * 3. Safe Drafts-Only End-to-End Chaining:
 *    - Chains Step 1 -> Company Triage -> Step 2 -> Persona Triage -> Drafts
 *      inside a bounded ~3.9-minute tick under DocumentLock.
 *    - Schedules 1 temporary continuation trigger (+60s) if more batches
 *      remain, and auto-stops when complete or if switched back to Manual.
 * ============================================================================
 */

const AUTO_PIPELINE_STATE_PROP_ = 'AUTO_PIPELINE_CONTINUATION_STATE';
const AUTO_PIPELINE_LAST_RESULT_PROP_ = 'AUTO_PIPELINE_LAST_RESULT';
const AUTO_PIPELINE_RUNNING_PROP_ = 'AUTO_PIPELINE_RUNNING_STATE';
const AUTO_PIPELINE_RUNNING_TTL_MS_ = 6 * 60 * 1000; // 6 minutes (Apps Script max execution)
const AUTO_PIPELINE_TRIGGER_HANDLER_ = 'runAutoPipelineContinuationTrigger';
const AUTO_PIPELINE_MAX_RUNTIME_MS_ = 275000; // ~4.6 min per tick (safe inside 6-min Apps Script ceiling)
const AUTO_PIPELINE_MAX_TICKS_ = 25;

const AUTO_TRIAGE_COLORS_ = Object.freeze({
  green: '#d9ead3',
  yellow: '#fff2cc',
  red: '#f4cccc'
});

// ============================================================================
// 1. PUBLIC ENTRY POINTS & CONTINUATION TRIGGER HANDLERS
// ============================================================================

function getAutoPipelineSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

/**
 * Sidebar / Web App trigger: Runs one full Auto Pipeline tick for campaignId and
 * automatically schedules continuation if more batches remain (Drafts Only).
 */
function runAutoPipelineFromSidebar(campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const ss = getAutoPipelineSpreadsheet_();
  if (!ss) return { success: false, message: 'No active spreadsheet found.' };

  const activeId = String(
    campaignId || (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || ''
  ).trim();
  if (!activeId) {
    return { success: false, message: 'No Campaign ID provided and no Active Campaign is selected.' };
  }

  return executeAutoPipelineTick_(ss, activeId, { isContinuation: false });
}

/**
 * Spreadsheet menu trigger: Runs Auto Pipeline for the currently active campaign.
 */
function runAutoPipelineForSelectedCampaign() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  const ss = getAutoPipelineSpreadsheet_();
  if (!ss) return;

  const activeId = (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || '';
  if (!activeId) {
    const msg = 'No Active Campaign is selected. Open the Campaign Control Panel and select or save a campaign first.';
    if (ui) ui.alert('Active Campaign Required', msg, ui.ButtonSet.OK);
    else Logger.log(msg);
    return;
  }

  const res = executeAutoPipelineTick_(ss, activeId, { isContinuation: false });
  if (ui && res && res.message) {
    ui.alert(res.success ? 'Auto Pipeline Status' : 'Auto Pipeline Notice', res.message, ui.ButtonSet.OK);
  } else if (res && res.message) {
    Logger.log(res.message);
  }
}

/**
 * Time-based trigger callback for multi-batch campaigns (e.g., Discovery Limit = 50).
 */
function runAutoPipelineContinuationTrigger() {
  const ss = getAutoPipelineSpreadsheet_();
  if (!ss) return;

  const state = loadAutoPipelineContinuationState_();
  if (!state || !state.campaignId) {
    clearAutoPipelineContinuation_();
    return;
  }

  executeAutoPipelineTick_(ss, state.campaignId, {
    isContinuation: true,
    state: state
  });
}

/**
 * Sidebar/Menu action: Cancels any scheduled Auto continuation trigger cleanly.
 */
function saveAutoPipelineLastResult_(resultObj) {
  try {
    const src = (resultObj && typeof resultObj === 'object') ? resultObj : {};
    let msg = String(src.message || '').trim();
    if (msg.length > 2500) {
      msg = msg.slice(0, 2450) + '\n... (truncated for storage limit)';
    }

    const srcCounts = (src.counts && typeof src.counts === 'object') ? src.counts : null;
    const compact = {
      campaignId: String(src.campaignId || '').trim(),
      success: Boolean(src.success),
      autoScheduled: Boolean(src.autoScheduled),
      hasWarnings: Boolean(src.hasWarnings),
      tickCount: Number(src.tickCount) || 0,
      statusCode: String(src.statusCode || (src.success ? (src.autoScheduled ? 'SCHEDULED' : 'COMPLETE') : 'ERROR')).trim(),
      counts: srcCounts ? {
        discovered: Number(srcCounts.discovered) || 0,
        coGreen: Number(srcCounts.coGreen) || 0,
        coYellow: Number(srcCounts.coYellow) || 0,
        coRed: Number(srcCounts.coRed) || 0,
        mapped: Number(srcCounts.mapped) || 0,
        pGreen: Number(srcCounts.pGreen) || 0,
        pYellow: Number(srcCounts.pYellow) || 0,
        pRed: Number(srcCounts.pRed) || 0,
        draftsCreated: Number(srcCounts.draftsCreated) || 0,
        slotsFreed: Number(srcCounts.slotsFreed) || 0
      } : null,
      message: msg,
      updatedAt: Date.now()
    };

    let serialized = JSON.stringify(compact);
    while (serialized.length > 7500 && compact.message.length > 200) {
      compact.message = compact.message.slice(0, Math.floor(compact.message.length * 0.7)) + '\n... (truncated)';
      serialized = JSON.stringify(compact);
    }

    PropertiesService.getDocumentProperties().setProperty(AUTO_PIPELINE_LAST_RESULT_PROP_, serialized);
  } catch (e) {}
}

function loadAutoPipelineLastResult_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(AUTO_PIPELINE_LAST_RESULT_PROP_);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function setAutoPipelineRunningState_(campaignId, tickCount) {
  try {
    PropertiesService.getDocumentProperties().setProperty(
      AUTO_PIPELINE_RUNNING_PROP_,
      JSON.stringify({
        campaignId: String(campaignId || '').trim(),
        tickCount: Number(tickCount) || 1,
        startedAt: Date.now()
      })
    );
  } catch (e) {}
}

function loadAutoPipelineRunningState_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(AUTO_PIPELINE_RUNNING_PROP_);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || !parsed.startedAt) return null;
    if ((Date.now() - Number(parsed.startedAt)) > AUTO_PIPELINE_RUNNING_TTL_MS_) {
      clearAutoPipelineRunningState_();
      return null;
    }
    return parsed;
  } catch (e) {
    return null;
  }
}

function clearAutoPipelineRunningState_() {
  try {
    PropertiesService.getDocumentProperties().deleteProperty(AUTO_PIPELINE_RUNNING_PROP_);
  } catch (e) {}
}

function stopAutoPipelineFromSidebar(campaignId) {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const ss = getAutoPipelineSpreadsheet_();
  const state = loadAutoPipelineContinuationState_();
  const targetId = String(campaignId || (state && state.campaignId) || '').trim();
  clearAutoPipelineContinuation_();

  const stopMsg = 'Auto Pipeline continuation stopped. Any completed rows remain safely saved in your sheets.';
  saveAutoPipelineLastResult_({
    campaignId: targetId,
    success: true,
    autoScheduled: false,
    hasWarnings: false,
    tickCount: (state && Number(state.tickCount)) || 0,
    statusCode: 'STOPPED',
    message: stopMsg
  });

  if (ss && targetId) {
    logAutoPipelineEvent_(
      ss,
      targetId,
      'AUTO_PIPELINE_STOPPED',
      'Auto Orchestrator',
      'INFO',
      'Scheduled Auto continuation stopped by operator.'
    );
  }

  return {
    success: true,
    autoScheduled: false,
    message: stopMsg
  };
}

function stopAutoPipelineForCampaign() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  const activeId = (typeof getStudioActiveCampaignId_ === 'function' ? getStudioActiveCampaignId_() : '') || '';
  const res = stopAutoPipelineFromSidebar(activeId);
  if (ui) ui.alert('Auto Pipeline Stopped', res.message, ui.ButtonSet.OK);
  else Logger.log(res.message);
}

/**
 * Returns whether an Auto Pipeline background continuation trigger is active
 * along with the latest background tick summary (for live sidebar polling).
 */
function getAutoPipelineStatusSnapshot() {
  const state = loadAutoPipelineContinuationState_();
  const hasTrigger = hasActiveAutoPipelineTrigger_();
  const runningState = loadAutoPipelineRunningState_();
  const lastResult = loadAutoPipelineLastResult_();
  const isRunning = Boolean(runningState && runningState.campaignId);

  if (isRunning) {
    return {
      autoScheduled: true,
      isRunning: true,
      campaignId: String(runningState.campaignId || (state && state.campaignId) || ''),
      tickCount: Number(runningState.tickCount || (state && state.tickCount) || 0),
      lastResult: lastResult
    };
  }

  if (!hasTrigger && state) {
    const scheduledAt = Number(state.scheduledAt) || 0;
    const ageSinceScheduleMs = scheduledAt ? (Date.now() - scheduledAt) : (9 * 60 * 1000);
    const lastUpdatedAt = (lastResult && Number(lastResult.updatedAt)) || 0;
    const alreadyStoppedInLastResult = Boolean(
      lastResult && lastResult.autoScheduled === false && scheduledAt && lastUpdatedAt >= scheduledAt
    );

    if (!alreadyStoppedInLastResult && ageSinceScheduleMs >= 0 && ageSinceScheduleMs < (8 * 60 * 1000)) {
      return {
        autoScheduled: true,
        isRunning: false,
        campaignId: String(state.campaignId || ''),
        tickCount: Number(state.tickCount) || 0,
        lastResult: lastResult
      };
    }

    clearAutoPipelineContinuation_();
    return {
      autoScheduled: false,
      isRunning: false,
      campaignId: '',
      tickCount: 0,
      lastResult: lastResult
    };
  }

  return {
    autoScheduled: Boolean(hasTrigger && state && state.campaignId),
    isRunning: false,
    campaignId: state && state.campaignId ? String(state.campaignId) : '',
    tickCount: state && state.tickCount ? Number(state.tickCount) : 0,
    lastResult: lastResult
  };
}

// ============================================================================
// 2. CORE ORCHESTRATION TICK (DISCOVERY -> TRIAGE -> PERSONAS -> TRIAGE -> DRAFTS)
// ============================================================================

function executeAutoPipelineTick_(ss, campaignId, options) {
  const opts = options || {};
  const isContinuation = Boolean(opts.isContinuation);
  const lock = LockService.getDocumentLock();

  if (!lock.tryLock(8000)) {
    return {
      success: false,
      busy: true,
      message: 'Another pipeline operation is currently running. Try again in a moment.'
    };
  }

  try {
    const tickStartMs = Date.now();
    const tickDeadlineMs = tickStartMs + AUTO_PIPELINE_MAX_RUNTIME_MS_;
    const activeTickNum = (opts.state && opts.state.tickCount) ? ((Number(opts.state.tickCount) || 0) + 1) : 1;
    setAutoPipelineRunningState_(campaignId, activeTickNum);
    const settings = getAutoPipelineSettings_(ss, campaignId);

    if (settings.workflowMode !== 'Auto') {
      clearAutoPipelineContinuation_();
      if (isContinuation) {
        logAutoPipelineEvent_(
          ss,
          settings.id,
          'AUTO_PIPELINE_CANCELLED',
          settings.clientName,
          'INFO',
          'Workflow Mode changed to Manual — cancelled scheduled Auto continuation.'
        );
      }
      return {
        success: false,
        autoScheduled: false,
        message: 'Workflow Mode for campaign "' + settings.id + '" is set to Manual. Switch Workflow Mode to "Auto" and click Save Campaign Settings first.'
      };
    }

    if (typeof assertCampaignRunnable_ === 'function') {
      try {
        assertCampaignRunnable_(ss, settings.id, {
          allowDraft: false,
          actionLabel: 'Auto Pipeline'
        });
      } catch (guardErr) {
        const guardMsg = String(guardErr && guardErr.message ? guardErr.message : guardErr);
        clearAutoPipelineContinuation_();
        saveAutoPipelineLastResult_({
          campaignId: settings.id,
          success: false,
          autoScheduled: false,
          hasWarnings: true,
          tickCount: activeTickNum,
          statusCode: 'BLOCKED',
          message: guardMsg
        });
        logAutoPipelineEvent_(
          ss,
          settings.id,
          isContinuation ? 'AUTO_PIPELINE_CANCELLED' : 'CAMPAIGN_STATUS_BLOCKED',
          settings.clientName || 'Auto Orchestrator',
          isContinuation ? 'INFO' : 'WARN',
          guardMsg
        );
        return {
          success: false,
          autoScheduled: false,
          hasWarnings: true,
          message: guardMsg
        };
      }
    }

    const priorState = opts.state || loadAutoPipelineContinuationState_() || {};
    const isSameCampaignRun = String(priorState.campaignId || '').trim().toLowerCase() === settings.id.toLowerCase();
    const tickCount = isContinuation && isSameCampaignRun ? ((Number(priorState.tickCount) || 0) + 1) : 1;
    let discoveryPausedForRun = Boolean(isContinuation && isSameCampaignRun && priorState.discoveryPausedForRun);
    let failedRetryCount = isContinuation && isSameCampaignRun ? (Number(priorState.failedRetryCount) || 0) : 0;
    let pauseFailedPersonaRetries = Boolean(isContinuation && isSameCampaignRun && priorState.pauseFailedPersonaRetries);

    if (tickCount > AUTO_PIPELINE_MAX_TICKS_) {
      clearAutoPipelineContinuation_();
      const capMsg = 'Auto Pipeline stopped after reaching max ' + AUTO_PIPELINE_MAX_TICKS_ + ' continuation ticks for safety.';
      saveAutoPipelineLastResult_({
        campaignId: settings.id,
        success: true,
        autoScheduled: false,
        hasWarnings: true,
        tickCount: tickCount,
        statusCode: 'MAX_TICKS',
        message: capMsg
      });
      logAutoPipelineEvent_(ss, settings.id, 'AUTO_PIPELINE_STOPPED', settings.clientName, 'WARN', capMsg);
      return { success: true, autoScheduled: false, hasWarnings: true, message: capMsg };
    }

    logAutoPipelineEvent_(
      ss,
      settings.id,
      'AUTO_PIPELINE_TICK_START',
      'Tick #' + tickCount + (settings.aiCriticEnabled ? ' (AI Critic ON)' : ' (Rules Only)'),
      'INFO',
      '[' + settings.clientName + '] Starting automated Discovery -> Triage -> Persona Mapping -> Triage -> Drafts tick.'
    );

    const warnings = [];
    let discoveredCount = 0;
    let companyTriageStats = { green: 0, yellow: 0, red: 0, deferredCount: 0 };
    let mappedPersonasCount = 0;
    let personaTriageStats = { green: 0, yellow: 0, red: 0, deferredCount: 0 };
    let draftsCreatedCount = 0;
    let stoppedByError = false;
    let errorReason = '';

    // -------------------------------------------------------------------------
    // PHASE 1: Agent 1 (Company Discovery) + Company Auto-Triage
    // -------------------------------------------------------------------------
    const discPreCheck = getDiscoveryRemainingCount_(ss, settings.id, settings.companyLimit);
    if (!discoveryPausedForRun && discPreCheck.remainingNeeded > 0 && Date.now() < (tickDeadlineMs - 45000)) {
      if (typeof executeCompanyDiscoveryBatch_ === 'function') {
        const discRes = executeCompanyDiscoveryBatch_(ss, settings.id, { deadlineMs: tickDeadlineMs - 25000 });
        if (discRes && Array.isArray(discRes.warnings)) {
          discRes.warnings.forEach(function(w) { warnings.push(w); });
        }
        if (discRes && discRes.success) {
          discoveredCount = Number(discRes.count) || 0;
          if (discoveredCount === 0) discoveryPausedForRun = true;
        } else {
          discoveryPausedForRun = true;
          const dMsg = (discRes && discRes.message) ? String(discRes.message) : '';
          if (isAutoPipelineFatalError_(dMsg)) {
            stoppedByError = true;
            errorReason = dMsg;
          } else if (dMsg) {
            warnings.push('Discovery notice: ' + dMsg.split('\n')[0]);
          }
        }
      } else {
        warnings.push('Step 2 update pending: executeCompanyDiscoveryBatch_() not loaded in CompanyDiscovery.js yet.');
        discoveryPausedForRun = true;
      }
    }

    if (!stoppedByError) {
      companyTriageStats = autoTriageCompaniesForCampaign_(ss, settings.id, settings, {
        deadlineMs: tickDeadlineMs - 10000,
        warnings: warnings
      });
    }

    // -------------------------------------------------------------------------
    // PHASE 2: Agent 2 (Persona Mapper) + Persona Auto-Triage
    // -------------------------------------------------------------------------
    if (!stoppedByError && Date.now() < (tickDeadlineMs - 30000)) {
      if (typeof executePersonaMapperBatch_ === 'function') {
        try {
          const pmRes = executePersonaMapperBatch_(ss, settings.id, { deadlineMs: tickDeadlineMs - 12000 });
          if (pmRes && Array.isArray(pmRes.warnings)) {
            pmRes.warnings.forEach(function(w) { warnings.push(w); });
          }
          if (pmRes) {
            mappedPersonasCount = Number(pmRes.mappedCount) || 0;
            const batchFailedCount = Number(pmRes.failedRunCount) || 0;
            const batchSuccessCount = Number(pmRes.count) || 0;
            if (batchFailedCount > 0) {
              failedRetryCount++;
              if (isContinuation || failedRetryCount >= 2) {
                pauseFailedPersonaRetries = true;
              }
            }
            if (!pmRes.success && !pmRes.awaitingHumanReview) {
              const pMsg = String(pmRes.message || '');
              if (isAutoPipelineFatalError_(pMsg) || (batchFailedCount > 0 && (pauseFailedPersonaRetries || failedRetryCount >= 2))) {
                stoppedByError = true;
                errorReason = pMsg || 'Persona Mapper failed after automatic retry.';
              } else if (batchFailedCount > 0) {
                warnings.push('⚠️ Persona batch failed (' + batchFailedCount + ' company) — scheduling 1 automatic retry in ~60s.');
              }
            } else if (pauseFailedPersonaRetries && batchFailedCount > 0 && batchSuccessCount > 0) {
              warnings.push('⚠️ Skipped further auto-retries on persistent Failed Run company(s) after 2nd attempt.');
            }
          }
        } catch (pmErr) {
          stoppedByError = true;
          errorReason = String(pmErr && pmErr.message ? pmErr.message : pmErr);
        }
      }
    }

    if (!stoppedByError) {
      personaTriageStats = autoTriagePersonasForCampaign_(ss, settings.id, settings, {
        deadlineMs: tickDeadlineMs - 8000,
        warnings: warnings
      });
    }

    // -------------------------------------------------------------------------
    // PHASE 3: Safe Draft Creation (Drafts Only — NEVER Live Send)
    // -------------------------------------------------------------------------
    const queuedBeforeDrafts = countApprovedQueuedRowsForCampaign_(ss, settings.id);
    if (!stoppedByError && queuedBeforeDrafts > 0 && Date.now() < (tickDeadlineMs - 15000)) {
      if (typeof processOutreachQueue_ === 'function') {
        const draftRes = processOutreachQueue_(true, { silent: true, campaignId: settings.id });
        if (draftRes && typeof draftRes === 'object') {
          draftsCreatedCount = Number(draftRes.count) || 0;
          if (!draftRes.success && draftRes.message && isAutoPipelineFatalError_(draftRes.message)) {
            warnings.push('Drafting notice: ' + String(draftRes.message).split('\n')[0]);
          }
        }
      }
    }

    // -------------------------------------------------------------------------
    // PHASE 4: Determine Remaining Work & Schedule or Complete
    // -------------------------------------------------------------------------
    const discPostCheck = getDiscoveryRemainingCount_(ss, settings.id, settings.companyLimit);
    const moreDiscoveryLeft = !discoveryPausedForRun && discPostCheck.remainingNeeded > 0;
    const morePersonasLeft = hasUnmappedAcceptedCompanies_(ss, settings.id, pauseFailedPersonaRetries);
    const moreDraftsLeft = countApprovedQueuedRowsForCampaign_(ss, settings.id) > 0;
    const moreDeferredTriage = (companyTriageStats.deferredCount > 0 || personaTriageStats.deferredCount > 0);
    const hasMoreWork = !stoppedByError && (moreDiscoveryLeft || morePersonasLeft || moreDraftsLeft || moreDeferredTriage);

    let autoScheduled = false;
    let triggerErrorNote = '';
    let slotReleaseRes = { releasedCount: 0, releasedNames: [] };

    if (hasMoreWork) {
      const nextState = {
        campaignId: settings.id,
        clientName: settings.clientName,
        tickCount: tickCount,
        discoveryPausedForRun: discoveryPausedForRun,
        failedRetryCount: failedRetryCount,
        pauseFailedPersonaRetries: pauseFailedPersonaRetries,
        scheduledAt: Date.now()
      };
      const schedRes = scheduleAutoPipelineContinuation_(nextState);
      autoScheduled = schedRes.scheduled;
      if (!schedRes.scheduled && schedRes.error) {
        triggerErrorNote = schedRes.error;
        warnings.push('Could not schedule background continuation trigger: ' + schedRes.error);
      }
    } else {
      clearAutoPipelineContinuation_();
      if (!stoppedByError) {
        slotReleaseRes = autoReleaseDeadEndCompaniesForCampaign_(ss, settings.id, settings);
      }
    }

    if (typeof updateDashboardForActiveCampaign === 'function' &&
        typeof getStudioActiveCampaignId_ === 'function' &&
        settings.id === getStudioActiveCampaignId_()) {
      try { updateDashboardForActiveCampaign(settings.id); } catch (eDash) {}
    }

    const summaryText =
      '[' + settings.clientName + '] Tick #' + tickCount +
      ' | Discovered: ' + discoveredCount +
      ' | Co Triage (G/Y/R): ' + companyTriageStats.green + '/' + companyTriageStats.yellow + '/' + companyTriageStats.red +
      (companyTriageStats.deferredCount > 0 ? (' (Deferred: ' + companyTriageStats.deferredCount + ')') : '') +
      ' | Personas Mapped: ' + mappedPersonasCount +
      ' | Lead Triage (G/Y/R): ' + personaTriageStats.green + '/' + personaTriageStats.yellow + '/' + personaTriageStats.red +
      (personaTriageStats.deferredCount > 0 ? (' (Deferred: ' + personaTriageStats.deferredCount + ')') : '') +
      ' | Drafts Created: ' + draftsCreatedCount +
      (slotReleaseRes.releasedCount > 0 ? (' | Slots Freed (0 valid leads): ' + slotReleaseRes.releasedCount) : '') +
      (autoScheduled ? ' | Next batch scheduled in ~60s.' : (stoppedByError ? (' | Stopped: ' + errorReason.slice(0, 160)) : ' | Complete.'));

    logAutoPipelineEvent_(
      ss,
      settings.id,
      stoppedByError ? 'AUTO_PIPELINE_ERROR' : (autoScheduled ? 'AUTO_PIPELINE_TICK_DONE' : 'AUTO_PIPELINE_COMPLETE'),
      'Auto Orchestrator',
      stoppedByError ? 'ERROR' : (warnings.length > 0 ? 'WARN' : 'SUCCESS'),
      summaryText
    );

    SpreadsheetApp.flush();

    const runCounts = {
      discovered: discoveredCount,
      coGreen: companyTriageStats.green,
      coYellow: companyTriageStats.yellow,
      coRed: companyTriageStats.red,
      mapped: mappedPersonasCount,
      pGreen: personaTriageStats.green,
      pYellow: personaTriageStats.yellow,
      pRed: personaTriageStats.red,
      draftsCreated: draftsCreatedCount,
      slotsFreed: slotReleaseRes.releasedCount
    };

    if (stoppedByError) {
      const stopErrMsg = 'Auto Pipeline stopped after retry/error: ' + errorReason +
        (warnings.length ? ('\n\n' + Array.from(new Set(warnings)).join('\n')) : '');
      saveAutoPipelineLastResult_({
        campaignId: settings.id,
        success: false,
        autoScheduled: false,
        hasWarnings: true,
        tickCount: tickCount,
        statusCode: 'ERROR',
        counts: runCounts,
        message: stopErrMsg
      });
      return {
        success: false,
        autoScheduled: false,
        hasWarnings: true,
        tickCount: tickCount,
        statusCode: 'ERROR',
        counts: runCounts,
        warnings: warnings,
        message: stopErrMsg
      };
    }

    let userMsg = 'Auto Pipeline Tick #' + tickCount + ' (' + settings.id + '): ' +
      'Discovered ' + discoveredCount + ' company(s), ' +
      'Auto-Accepted ' + companyTriageStats.green + ' (Yellow: ' + companyTriageStats.yellow + ', Red: ' + companyTriageStats.red + '), ' +
      'Mapped ' + mappedPersonasCount + ' persona(s), ' +
      'Auto-Approved ' + personaTriageStats.green + ' (Yellow: ' + personaTriageStats.yellow + ', Red: ' + personaTriageStats.red + '), ' +
      'Created ' + draftsCreatedCount + ' safe draft(s).';

    if (autoScheduled) {
      userMsg += ' More batches remain — next batch scheduled automatically in ~60 seconds (click "⏹ Stop Auto" anytime to cancel).';
    } else if (!triggerErrorNote) {
      userMsg += ' Auto Pipeline run finished! Review any Yellow items in sheets or inspect drafts in Gmail.';
    }

    if (slotReleaseRes.releasedCount > 0) {
      const releasedPreview = slotReleaseRes.releasedNames.slice(0, 3).join(', ') +
        (slotReleaseRes.releasedNames.length > 3 ? ', ...' : '');
      userMsg += ' Freed ' + slotReleaseRes.releasedCount + ' dead-end company slot(s) with 0 valid contacts (' +
        releasedPreview + ') for your next run.';
    }

    if (warnings.length > 0) {
      userMsg += '\n\n' + Array.from(new Set(warnings)).join('\n');
    }

    const finalRes = {
      success: true,
      autoScheduled: autoScheduled,
      hasWarnings: warnings.length > 0,
      tickCount: tickCount,
      statusCode: autoScheduled ? 'SCHEDULED' : 'COMPLETE',
      counts: runCounts,
      warnings: warnings,
      message: userMsg
    };
    saveAutoPipelineLastResult_(Object.assign({ campaignId: settings.id }, finalRes));
    return finalRes;
  } catch (err) {
    clearAutoPipelineContinuation_();
    const errText = 'Auto Pipeline error: ' + err.message;
    saveAutoPipelineLastResult_({
      campaignId: campaignId,
      success: false,
      autoScheduled: false,
      hasWarnings: true,
      tickCount: 0,
      statusCode: 'ERROR',
      message: errText
    });
    logAutoPipelineEvent_(ss, campaignId, 'AUTO_PIPELINE_ERROR', 'Auto Orchestrator', 'ERROR', String(err && err.message ? err.message : err));
    return { success: false, autoScheduled: false, message: errText };
  } finally {
    clearAutoPipelineRunningState_();
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

// ============================================================================
// 3. COMPANY AUTO-TRIAGE (GREEN / YELLOW / RED + OPTIONAL AI CRITIC)
// ============================================================================

function isAutoMissingFact_(val) {
  const s = String(val === null || val === undefined ? '' : val).trim().toLowerCase().replace(/[.\s;:—–-]+$/g, '');
  return !s || s === 'not found' || s === 'unknown' || s === 'n/a' || s === 'na' || s === 'none' || s === 'tbd' || s === 'unavailable';
}

/**
 * Pure deterministic rule classifier for Company Auto-Triage (also offline-testable).
 */
function classifyCompanyAutoTriageRow_(rowInfo, minCompanyScore) {
  const dbStatus = String(rowInfo.dbStatus || '').trim();
  const dbLow = dbStatus.toLowerCase();
  const verifStatus = String(rowInfo.verificationStatus || '').trim();
  const verifLow = verifStatus.toLowerCase();
  const oppLow = String(rowInfo.companyOpportunity || '').trim().toLowerCase();
  const ratLow = String(rowInfo.rationale || '').trim().toLowerCase();
  const isCompetitorFlag = (
    rowInfo.isDirectCompetitor === true ||
    String(rowInfo.isDirectCompetitor || '').trim().toLowerCase() === 'true'
  );
  const scoreRaw = rowInfo.score;
  const scoreNum = (scoreRaw !== '' && scoreRaw !== null && scoreRaw !== undefined) ? Number(scoreRaw) : NaN;
  const hasValidScore = Number.isFinite(scoreNum) && scoreNum >= 0 && scoreNum <= 100;
  const minScore = Number(minCompanyScore) || 80;

  if (dbLow === 'disqualified' ||
      isCompetitorFlag ||
      oppLow.indexOf('disqualified') >= 0 ||
      ratLow.indexOf('disqualified: direct competitor') >= 0) {
    return {
      lane: 'red',
      humanStatus: 'Rejected',
      dbStatus: 'Disqualified',
      reason: '[Auto-Red] Disqualified or direct competitor.'
    };
  }
  if (hasValidScore && scoreNum < minScore) {
    return {
      lane: 'red',
      humanStatus: 'Rejected',
      dbStatus: 'Disqualified',
      reason: '[Auto-Red] Company score ' + Math.round(scoreNum) + ' below threshold ' + minScore + '.'
    };
  }

  if (dbLow === 'needs review' || !dbLow) {
    return {
      lane: 'yellow',
      humanStatus: 'Pending',
      dbStatus: dbStatus || 'Needs Review',
      reason: '[Auto-Yellow] Held in Pending: Company Database status is "' + (dbStatus || 'missing') + '".'
    };
  }
  if (verifLow !== 'verified') {
    return {
      lane: 'yellow',
      humanStatus: 'Pending',
      dbStatus: dbStatus,
      reason: '[Auto-Yellow] Held in Pending: Evidence Verification Status is "' + (verifStatus || 'unverified') + '".'
    };
  }
  if (!hasValidScore) {
    return {
      lane: 'yellow',
      humanStatus: 'Pending',
      dbStatus: dbStatus,
      reason: '[Auto-Yellow] Held in Pending: Missing Company Opportunity Score.'
    };
  }
  if (isAutoMissingFact_(rowInfo.country) || isAutoMissingFact_(rowInfo.industry)) {
    return {
      lane: 'yellow',
      humanStatus: 'Pending',
      dbStatus: dbStatus,
      reason: '[Auto-Yellow] Held in Pending: Missing verified Country or Industry.'
    };
  }
  if (dbLow !== 'qualified' && dbLow !== 'approved') {
    return {
      lane: 'yellow',
      humanStatus: 'Pending',
      dbStatus: dbStatus,
      reason: '[Auto-Yellow] Held in Pending: Unexpected status "' + dbStatus + '".'
    };
  }

  return {
    lane: 'green',
    humanStatus: 'Accepted',
    dbStatus: 'Qualified',
    reason: '[Auto-Green] Qualified + Verified evidence + Country & Industry confirmed.'
  };
}

function autoTriageCompaniesForCampaign_(ss, campaignId, settings, options) {
  const stats = { green: 0, yellow: 0, red: 0, deferredCount: 0 };
  const opts = options || {};
  const intelSheet = ss.getSheetByName('Company Intelligence');
  const dbSheet = ss.getSheetByName('Company Database');
  if (!intelSheet || intelSheet.getLastRow() <= 1) return stats;

  const targetCidLow = String(campaignId || '').trim().toLowerCase();
  const intelLastRow = intelSheet.getLastRow();
  const intelLastCol = intelSheet.getLastColumn();
  const intelHeaders = intelSheet.getRange(1, 1, 1, intelLastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  const iCol = function(name) { return intelHeaders.indexOf(name); };

  const iCampCol = iCol('Campaign ID'), iCompIdCol = iCol('Company ID'), iNameCol = iCol('Company Name');
  const iCountryCol = iCol('Country'), iIndCol = iCol('Industry'), iSizeCol = iCol('Company Size');
  const iScoreCol = iCol('Company Opportunity Score');
  const iOppCol = iCol('Company Opportunity'), iTriggersCol = iCol('Business Triggers');
  const iEvUrlCol = iCol('Evidence URLs'), iVerifCol = iCol('Verification Status');
  const iHumanCol = iCol('Human Review Status'), iRatCol = iCol('Company Score Rationale');
  if (iCampCol < 0 || iHumanCol < 0) return stats;

  // Build Company Database lookup
  const dbById = {}, dbByName = {};
  let dbStatusCol = -1, dbCampCol = -1, dbIdCol = -1, dbNameCol = -1, dbRows = [];
  if (dbSheet && dbSheet.getLastRow() > 1) {
    const dbLastCol = dbSheet.getLastColumn();
    const dbHdrs = dbSheet.getRange(1, 1, 1, dbLastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
    dbCampCol = dbHdrs.indexOf('Campaign ID');
    dbIdCol = dbHdrs.indexOf('Company ID');
    dbNameCol = dbHdrs.indexOf('Company Name');
    dbStatusCol = dbHdrs.indexOf('Status') >= 0 ? dbHdrs.indexOf('Status') : dbHdrs.indexOf('Qualification result');
    dbRows = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, dbLastCol).getValues();
    for (let r = 0; r < dbRows.length; r++) {
      if (dbCampCol >= 0 && String(dbRows[r][dbCampCol] || '').trim().toLowerCase() !== targetCidLow) continue;
      const dId = dbIdCol >= 0 ? String(dbRows[r][dbIdCol] || '').trim().toLowerCase() : '';
      const dName = dbNameCol >= 0 ? normalizeAutoCompanyKey_(dbRows[r][dbNameCol]) : '';
      const entry = { rowNum: r + 2, status: dbStatusCol >= 0 ? String(dbRows[r][dbStatusCol] || '').trim() : '' };
      if (dId) dbById[dId] = entry;
      if (dName) dbByName[dName] = entry;
    }
  }

  const intelRows = intelSheet.getRange(2, 1, intelLastRow - 1, intelLastCol).getValues();
  const greenCandidates = [];
  const rowDecisions = [];

  for (let r = 0; r < intelRows.length; r++) {
    const row = intelRows[r];
    if (String(row[iCampCol] || '').trim().toLowerCase() !== targetCidLow) continue;

    const curHuman = String(row[iHumanCol] || '').trim();
    const curHumanLow = curHuman.toLowerCase();
    // Never overwrite rows already Accepted or Rejected manually or previously
    if (curHumanLow === 'accepted' || curHumanLow === 'rejected') continue;

    const compId = iCompIdCol >= 0 ? String(row[iCompIdCol] || '').trim() : '';
    const compName = iNameCol >= 0 ? String(row[iNameCol] || '').trim() : '';
    const dbMatch = (compId && dbById[compId.toLowerCase()]) || (compName && dbByName[normalizeAutoCompanyKey_(compName)]) || null;

    const evalRes = classifyCompanyAutoTriageRow_({
      dbStatus: dbMatch ? dbMatch.status : '',
      verificationStatus: iVerifCol >= 0 ? row[iVerifCol] : '',
      companyOpportunity: iOppCol >= 0 ? row[iOppCol] : '',
      rationale: iRatCol >= 0 ? row[iRatCol] : '',
      score: iScoreCol >= 0 ? row[iScoreCol] : '',
      country: iCountryCol >= 0 ? row[iCountryCol] : '',
      industry: iIndCol >= 0 ? row[iIndCol] : ''
    }, settings.minCompanyScore);

    const record = {
      rowNum: r + 2,
      dbMatch: dbMatch,
      companyId: compId || ('ROW-' + (r + 2)),
      companyName: compName,
      country: iCountryCol >= 0 ? String(row[iCountryCol] || '') : '',
      industry: iIndCol >= 0 ? String(row[iIndCol] || '') : '',
      companySize: iSizeCol >= 0 ? String(row[iSizeCol] || '') : '',
      opportunity: iOppCol >= 0 ? String(row[iOppCol] || '') : '',
      triggers: iTriggersCol >= 0 ? String(row[iTriggersCol] || '') : '',
      evidenceUrls: iEvUrlCol >= 0 ? String(row[iEvUrlCol] || '') : '',
      existingRationale: iRatCol >= 0 ? String(row[iRatCol] || '') : '',
      decision: evalRes
    };

    if (evalRes.lane === 'green') greenCandidates.push(record);
    rowDecisions.push(record);
  }

  // Optional Layer 2: 1 batched AI Critic call for Green candidates only
  if (settings.aiCriticEnabled && greenCandidates.length > 0) {
    const timeRemainingMs = opts.deadlineMs ? (opts.deadlineMs - Date.now()) : 60000;
    if (timeRemainingMs < 18000) {
      greenCandidates.forEach(function(rec) {
        rec.deferThisTick = true;
      });
      stats.deferredCount = greenCandidates.length;
      if (Array.isArray(opts.warnings)) {
        opts.warnings.push('ℹ️ AI Company Critic deferred to next tick (' + greenCandidates.length + ' candidate(s) kept Pending for fresh timer).');
      }
    } else {
      const criticMap = evaluateCompaniesWithAiCritic_(ss, settings, greenCandidates, opts);
      greenCandidates.forEach(function(rec) {
        const cRes = criticMap[rec.companyId.toLowerCase()];
        if (!cRes) {
          rec.decision = {
            lane: 'yellow',
            humanStatus: 'Pending',
            dbStatus: 'Qualified',
            reason: '[Auto-Yellow] AI Critic check unavailable/omitted — held for human confirmation.'
          };
          return;
        }
        if (cRes.decision === 'REJECT' && cRes.confidence >= 85) {
          rec.decision = {
            lane: 'red',
            humanStatus: 'Rejected',
            dbStatus: 'Disqualified',
            reason: '[Auto-Red] AI Critic (' + cRes.confidence + '): ' + cRes.reason
          };
        } else if (cRes.decision === 'APPROVE' && cRes.confidence >= 80) {
          rec.decision = {
            lane: 'green',
            humanStatus: 'Accepted',
            dbStatus: 'Qualified',
            reason: '[Auto-Green] Rules + AI Critic (' + cRes.confidence + '): ' + (cRes.reason || 'Verified ICP fit.')
          };
        } else {
          rec.decision = {
            lane: 'yellow',
            humanStatus: 'Pending',
            dbStatus: 'Qualified',
            reason: '[Auto-Yellow] AI Critic (' + cRes.confidence + '): ' + (cRes.reason || 'Needs human check.')
          };
        }
      });
    }
  }

  let writtenCompanyCount = 0;
  rowDecisions.forEach(function(rec) {
    if (rec.deferThisTick) return;
    writtenCompanyCount++;
    const d = rec.decision;
    if (d.lane === 'green') stats.green++;
    else if (d.lane === 'yellow') stats.yellow++;
    else stats.red++;

    const validatedHuman = resolveAutoCellValidation_(intelSheet, rec.rowNum, iHumanCol + 1, d.humanStatus);
    intelSheet.getRange(rec.rowNum, iHumanCol + 1).setValue(validatedHuman);
    applyAutoTriageCellColor_(intelSheet, rec.rowNum, [iHumanCol + 1], d.lane);

    if (iRatCol >= 0) {
      const mergedRat = mergeAutoTriageNote_(rec.existingRationale, d.reason);
      intelSheet.getRange(rec.rowNum, iRatCol + 1).setValue(mergedRat);
    }

    if (rec.dbMatch && dbSheet && dbStatusCol >= 0) {
      const targetDb = resolveAutoCellValidation_(dbSheet, rec.dbMatch.rowNum, dbStatusCol + 1, d.dbStatus);
      if (rec.dbMatch.status !== targetDb) {
        dbSheet.getRange(rec.dbMatch.rowNum, dbStatusCol + 1).setValue(targetDb);
      }
      applyAutoTriageCellColor_(dbSheet, rec.dbMatch.rowNum, [dbStatusCol + 1], d.lane);
    }
  });

  if (writtenCompanyCount > 0) {
    logAutoPipelineEvent_(
      ss,
      campaignId,
      'AUTO_TRIAGE_COMPANIES',
      settings.aiCriticEnabled ? 'Rules + AI Critic' : 'Deterministic Rules',
      stats.yellow > 0 ? 'WARN' : 'SUCCESS',
      '[' + settings.clientName + '] Triaged ' + writtenCompanyCount + ' pending company(s): Green(Accepted)=' +
        stats.green + ', Yellow(Pending)=' + stats.yellow + ', Red(Rejected)=' + stats.red + '.'
    );
  }

  return stats;
}

/**
 * Option A Slot Cleanup: At the end of an Auto Pipeline run, marks any company
 * whose Step 2 finished with "0 Personas" or "(0 valid email)" — and has ZERO
 * usable or pending-review leads in Prospect Review Queue — as Disqualified /
 * Rejected so its Discovery Limit slot opens for the next run (while staying in
 * the campaign exclusion list so it is never re-discovered). Never triggers extra
 * AI calls in the current run.
 */
function autoReleaseDeadEndCompaniesForCampaign_(ss, campaignId, settings) {
  const result = { releasedCount: 0, releasedNames: [] };
  if (!ss || !campaignId) return result;

  const dbSheet = ss.getSheetByName('Company Database');
  if (!dbSheet || dbSheet.getLastRow() <= 1) return result;

  const targetCidLow = String(campaignId || '').trim().toLowerCase();

  // 1. Collect all companies that STILL have at least one non-rejected/non-suppressed lead
  const protectedCompIds = {};
  const protectedCompNames = {};
  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (qSheet && qSheet.getLastRow() > 1) {
    const qLastCol = qSheet.getLastColumn();
    const qHeaders = qSheet.getRange(1, 1, 1, qLastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
    const qCampCol = qHeaders.indexOf('Campaign ID');
    const qCompIdCol = qHeaders.indexOf('Company ID');
    const qCompNameCol = qHeaders.indexOf('Company Name');
    const qRevCol = qHeaders.indexOf('Review Status');
    const qApprCol = qHeaders.indexOf('Human Approval Status');
    const qSendCol = qHeaders.indexOf('Send Status');

    if (qCampCol >= 0) {
      const qRows = qSheet.getRange(2, 1, qSheet.getLastRow() - 1, qLastCol).getValues();
      for (let r = 0; r < qRows.length; r++) {
        if (String(qRows[r][qCampCol] || '').trim().toLowerCase() !== targetCidLow) continue;
        const revLow = qRevCol >= 0 ? String(qRows[r][qRevCol] || '').trim().toLowerCase() : '';
        const apprLow = qApprCol >= 0 ? String(qRows[r][qApprCol] || '').trim().toLowerCase() : '';
        const sendLow = qSendCol >= 0 ? String(qRows[r][qSendCol] || '').trim().toLowerCase() : '';
        const isDeadLead = (
          revLow === 'rejected' ||
          apprLow.indexOf('rejected') === 0 ||
          sendLow === 'suppressed - not sent'
        );
        if (!isDeadLead) {
          const cidVal = qCompIdCol >= 0 ? String(qRows[r][qCompIdCol] || '').trim().toLowerCase() : '';
          const cnameVal = qCompNameCol >= 0 ? normalizeAutoCompanyKey_(qRows[r][qCompNameCol]) : '';
          if (cidVal) protectedCompIds[cidVal] = true;
          if (cnameVal) protectedCompNames[cnameVal] = true;
        }
      }
    }
  }

  // 2. Index Company Intelligence rows for matching updates
  const intelSheet = ss.getSheetByName('Company Intelligence');
  const intelById = {};
  const intelByName = {};
  let iHumanCol = -1, iRatCol = -1;
  if (intelSheet && intelSheet.getLastRow() > 1) {
    const iLastCol = intelSheet.getLastColumn();
    const iHeaders = intelSheet.getRange(1, 1, 1, iLastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
    const iCampCol = iHeaders.indexOf('Campaign ID');
    const iCompIdCol = iHeaders.indexOf('Company ID');
    const iNameCol = iHeaders.indexOf('Company Name');
    iHumanCol = iHeaders.indexOf('Human Review Status');
    iRatCol = iHeaders.indexOf('Company Score Rationale');
    if (iCampCol >= 0 && iHumanCol >= 0) {
      const iRows = intelSheet.getRange(2, 1, intelSheet.getLastRow() - 1, iLastCol).getValues();
      for (let r = 0; r < iRows.length; r++) {
        if (String(iRows[r][iCampCol] || '').trim().toLowerCase() !== targetCidLow) continue;
        const entry = {
          rowNum: r + 2,
          humanStatus: String(iRows[r][iHumanCol] || '').trim(),
          rationale: iRatCol >= 0 ? String(iRows[r][iRatCol] || '') : ''
        };
        const cidVal = iCompIdCol >= 0 ? String(iRows[r][iCompIdCol] || '').trim().toLowerCase() : '';
        const cnameVal = iNameCol >= 0 ? normalizeAutoCompanyKey_(iRows[r][iNameCol]) : '';
        if (cidVal) intelById[cidVal] = entry;
        if (cnameVal) intelByName[cnameVal] = entry;
      }
    }
  }

  // 3. Scan Company Database for dead-end Qualified rows (0 Personas or 0 valid email)
  const dbLastCol = dbSheet.getLastColumn();
  const dbHeaders = dbSheet.getRange(1, 1, 1, dbLastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  const dbCampCol = dbHeaders.indexOf('Campaign ID');
  const dbIdCol = dbHeaders.indexOf('Company ID');
  const dbNameCol = dbHeaders.indexOf('Company Name');
  const dbStatusCol = dbHeaders.indexOf('Status') >= 0 ? dbHeaders.indexOf('Status') : dbHeaders.indexOf('Qualification result');
  const dbMapCol = dbHeaders.indexOf('Persona Mapping Status');
  if (dbCampCol < 0 || dbStatusCol < 0 || dbMapCol < 0) return result;

  const dbRows = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, dbLastCol).getValues();
  for (let r = 0; r < dbRows.length; r++) {
    if (String(dbRows[r][dbCampCol] || '').trim().toLowerCase() !== targetCidLow) continue;
    const statusLow = String(dbRows[r][dbStatusCol] || '').trim().toLowerCase();
    if (statusLow !== 'qualified' && statusLow !== 'approved' && statusLow !== 'verified') continue;

    const mapStatus = String(dbRows[r][dbMapCol] || '').trim();
    if (!mapStatus || mapStatus.toLowerCase().indexOf('failed run') >= 0) continue;

    const isDeadEndOutcome = /\b0\s*personas?\b|\bno\s+qualifying\s+personas?\b|\(0\s*valid\s*email\)/i.test(mapStatus);
    if (!isDeadEndOutcome) continue;

    const compId = dbIdCol >= 0 ? String(dbRows[r][dbIdCol] || '').trim() : '';
    const compName = dbNameCol >= 0 ? String(dbRows[r][dbNameCol] || '').trim() : '';
    const compIdLow = compId.toLowerCase();
    const normCompName = normalizeAutoCompanyKey_(compName);

    if ((compIdLow && protectedCompIds[compIdLow]) || (normCompName && protectedCompNames[normCompName])) {
      continue;
    }

    const intelMatch = (compIdLow && intelById[compIdLow]) || (normCompName && intelByName[normCompName]) || null;
    if (intelMatch && intelMatch.humanStatus.toLowerCase() !== 'accepted') {
      continue;
    }

    const dbRowNum = r + 2;
    const targetDb = resolveAutoCellValidation_(dbSheet, dbRowNum, dbStatusCol + 1, 'Disqualified');
    dbSheet.getRange(dbRowNum, dbStatusCol + 1).setValue(targetDb);
    applyAutoTriageCellColor_(dbSheet, dbRowNum, [dbStatusCol + 1], 'red');

    if (intelMatch && intelSheet && iHumanCol >= 0) {
      const targetHuman = resolveAutoCellValidation_(intelSheet, intelMatch.rowNum, iHumanCol + 1, 'Rejected');
      intelSheet.getRange(intelMatch.rowNum, iHumanCol + 1).setValue(targetHuman);
      applyAutoTriageCellColor_(intelSheet, intelMatch.rowNum, [iHumanCol + 1], 'red');
      if (iRatCol >= 0) {
        const note = '[Auto-Red] 0 reachable contacts (' + mapStatus + ') — slot freed for next run.';
        intelSheet.getRange(intelMatch.rowNum, iRatCol + 1).setValue(mergeAutoTriageNote_(intelMatch.rationale, note));
      }
    }

    result.releasedCount++;
    result.releasedNames.push(compName || compId || ('Row ' + dbRowNum));
  }

  if (result.releasedCount > 0) {
    logAutoPipelineEvent_(
      ss,
      campaignId,
      'AUTO_COMPANY_SLOT_RELEASED',
      'Dead-End Slot Cleanup',
      'INFO',
      '[' + ((settings && settings.clientName) || 'Auto') + '] Released ' + result.releasedCount +
        ' dead-end company slot(s) (0 valid contacts) for next run: ' + result.releasedNames.join(', ')
    );
  }

  return result;
}

// ============================================================================
// 4. PERSONA & COPY AUTO-TRIAGE (GREEN / YELLOW / RED + OPTIONAL AI COPY CRITIC)
// ============================================================================

/**
 * Pure deterministic rule classifier for Persona/Queue Auto-Triage (also offline-testable).
 */
function classifyPersonaAutoTriageRow_(rowInfo, thresholds) {
  const th = thresholds || {};
  const minFit = Number(th.minPersonaScore) || 85;
  const minPrio = Number(th.minEmailPriorityScore) || 80;
  const blockReason = String(rowInfo.approvalBlockReason || '').trim();
  const verifStatus = String(rowInfo.emailVerificationStatus || '').trim().toLowerCase();
  const fitScore = Number(rowInfo.fitScore);
  const prioScore = Number(rowInfo.priorityScore);
  const isExpired = Boolean(rowInfo.isVerificationExpired);

  if (blockReason) {
    if (!verifStatus || verifStatus === 'unverified') {
      return {
        lane: 'yellow',
        reviewStatus: 'Needs Review',
        approvalStatus: 'Needs Review',
        sendStatus: 'Queued',
        queueStatus: 'Ready for Review',
        reason: '[Auto-Yellow] Verification required before outreach.'
      };
    }
    return {
      lane: 'red',
      reviewStatus: 'Rejected',
      approvalStatus: 'Rejected (Suppression Guard)',
      sendStatus: 'Suppressed - Not Sent',
      queueStatus: 'Rejected',
      reason: '[Auto-Red] ' + blockReason
    };
  }

  if (verifStatus !== 'valid') {
    return {
      lane: 'yellow',
      reviewStatus: 'Needs Review',
      approvalStatus: 'Needs Review',
      sendStatus: 'Queued',
      queueStatus: 'Ready for Review',
      reason: '[Auto-Yellow] Email verification status is "' + (verifStatus || 'blank') + '" (requires human review).'
    };
  }

  if (isExpired) {
    return {
      lane: 'yellow',
      reviewStatus: 'Needs Review',
      approvalStatus: 'Needs Review',
      sendStatus: 'Queued',
      queueStatus: 'Ready for Review',
      reason: '[Auto-Yellow] Email verification missing date or older than 90 days.'
    };
  }

  if (isFinite(fitScore) && fitScore < minFit) {
    return {
      lane: 'yellow',
      reviewStatus: 'Needs Review',
      approvalStatus: 'Needs Review',
      sendStatus: 'Queued',
      queueStatus: 'Ready for Review',
      reason: '[Auto-Yellow] Persona Fit Score ' + Math.round(fitScore) + ' below threshold ' + minFit + '.'
    };
  }

  if (isFinite(prioScore) && prioScore < minPrio) {
    return {
      lane: 'yellow',
      reviewStatus: 'Needs Review',
      approvalStatus: 'Needs Review',
      sendStatus: 'Queued',
      queueStatus: 'Ready for Review',
      reason: '[Auto-Yellow] Priority Score ' + Math.round(prioScore) + ' below threshold ' + minPrio + '.'
    };
  }

  return {
    lane: 'green',
    reviewStatus: 'Approved',
    approvalStatus: 'Approved (Auto-Pilot)',
    sendStatus: 'Queued',
    queueStatus: 'Ready for Review',
    reason: '[Auto-Green] Verified valid email (<90d), clear suppression & scores passed.'
  };
}

function autoTriagePersonasForCampaign_(ss, campaignId, settings, options) {
  const stats = { green: 0, yellow: 0, red: 0, deferredCount: 0 };
  const opts = options || {};
  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() <= 1) return stats;

  const targetCidLow = String(campaignId || '').trim().toLowerCase();
  const lastRow = qSheet.getLastRow();
  const lastCol = qSheet.getLastColumn();
  const headers = qSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim(); });
  const normHeaders = headers.map(function(h) { return h.toUpperCase().replace(/[^A-Z0-9]/g, ''); });

  function qCol(names) {
    const arr = Array.isArray(names) ? names : [names];
    for (let i = 0; i < arr.length; i++) {
      const idx = headers.indexOf(arr[i]);
      if (idx >= 0) return idx;
      const nIdx = normHeaders.indexOf(String(arr[i]).toUpperCase().replace(/[^A-Z0-9]/g, ''));
      if (nIdx >= 0) return nIdx;
    }
    return -1;
  }

  const campCol = qCol('Campaign ID'), compIdCol = qCol('Company ID'), compNameCol = qCol('Company Name');
  const personaIdCol = qCol('Persona ID'), nameCol = qCol(['Name', 'Persona Name']), titleCol = qCol('Title');
  const emailCol = qCol(['Business Email', 'Email']), fitCol = qCol('Persona Fit Score'), prioCol = qCol('Priority Score');
  const signalCol = qCol('Buying Signal'), subjCol = qCol(['Draft Subject', 'Email Subject']), bodyCol = qCol(['Draft Email', 'Email Body']);
  const hookCol = qCol('Personalized Hook'), reviewCol = qCol('Review Status'), reviewerCol = qCol('Reviewer');
  const notesCol = qCol('Reviewer Notes'), reviewedAtCol = qCol('Reviewed At'), approvalCol = qCol('Human Approval Status');
  const approvedByCol = qCol('Approved By'), approvedAtCol = qCol('Approved At'), sendStatusCol = qCol('Send Status');
  const verifStatusCol = qCol('Email Verification Status'), verifDateCol = qCol('Email Verification Date');
  const queueStatusCol = qCol('Queue Status'), complianceCol = qCol('Compliance Status'), suppCol = qCol('Suppression Check');
  const sendErrorCol = qCol(['Send Error', 'Last Error']);

  if (campCol < 0 || reviewCol < 0 || approvalCol < 0 || sendStatusCol < 0) return stats;

  const suppressionRules = (typeof getApprovalSuppressionRules_ === 'function')
    ? getApprovalSuppressionRules_(ss)
    : { domains: {}, emails: {} };
  const guardColMap = {
    email: emailCol + 1,
    emailVerif: verifStatusCol + 1,
    sendStatus: sendStatusCol + 1,
    approvalStatus: approvalCol + 1,
    compliance: complianceCol + 1,
    suppression: suppCol + 1
  };

  const rows = qSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const greenCandidates = [];
  const rowDecisions = [];

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (String(row[campCol] || '').trim().toLowerCase() !== targetCidLow) continue;

    const curSend = String(row[sendStatusCol] || '').trim();
    const curSendLow = curSend.toLowerCase();
    const curRev = String(row[reviewCol] || '').trim();
    const curRevLow = curRev.toLowerCase();

    // Never overwrite rows already drafted, sent, pushed, or manually Approved/Rejected
    if (curSendLow && curSendLow !== 'queued') {
      if (curSendLow === 'suppressed - not sent' && curRevLow === 'rejected') {
        applyAutoTriageCellColor_(qSheet, r + 2, [reviewCol + 1, approvalCol + 1], 'red');
      }
      continue;
    }
    if (curRevLow === 'approved' || curRevLow === 'rejected') continue;

    const blockReason = (typeof getProspectApprovalBlockReason_ === 'function')
      ? getProspectApprovalBlockReason_(row, guardColMap, suppressionRules, settings.clientName)
      : '';

    const verifDateVal = verifDateCol >= 0 ? row[verifDateCol] : null;
    const verifExpired = (typeof isEmailVerificationExpired_ === 'function')
      ? isEmailVerificationExpired_(verifDateVal, 90)
      : !verifDateVal;

    const evalRes = classifyPersonaAutoTriageRow_({
      approvalBlockReason: blockReason,
      emailVerificationStatus: verifStatusCol >= 0 ? row[verifStatusCol] : '',
      isVerificationExpired: verifExpired,
      fitScore: fitCol >= 0 ? row[fitCol] : '',
      priorityScore: prioCol >= 0 ? row[prioCol] : ''
    }, {
      minPersonaScore: settings.minPersonaScore,
      minEmailPriorityScore: settings.minEmailPriorityScore
    });

    const record = {
      rowNum: r + 2,
      key: 'ROW-' + (r + 2),
      campaignId: String(row[campCol] || '').trim(),
      companyId: compIdCol >= 0 ? String(row[compIdCol] || '').trim() : '',
      companyName: compNameCol >= 0 ? String(row[compNameCol] || '').trim() : '',
      personaId: personaIdCol >= 0 ? String(row[personaIdCol] || '').trim() : '',
      name: nameCol >= 0 ? String(row[nameCol] || '').trim() : '',
      title: titleCol >= 0 ? String(row[titleCol] || '').trim() : '',
      email: emailCol >= 0 ? String(row[emailCol] || '').trim() : '',
      buyingSignal: signalCol >= 0 ? String(row[signalCol] || '').trim() : '',
      hook: hookCol >= 0 ? String(row[hookCol] || '').trim() : '',
      subject: subjCol >= 0 ? String(row[subjCol] || '').trim() : '',
      body: bodyCol >= 0 ? String(row[bodyCol] || '').trim() : '',
      existingNotes: notesCol >= 0 ? String(row[notesCol] || '').trim() : '',
      decision: evalRes
    };

    if (evalRes.lane === 'green') greenCandidates.push(record);
    rowDecisions.push(record);
  }

  // Optional Layer 2: Batched AI Copy Critic for Green candidates only
  if (settings.aiCriticEnabled && greenCandidates.length > 0) {
    const timeRemainingMs = opts.deadlineMs ? (opts.deadlineMs - Date.now()) : 60000;
    if (timeRemainingMs < 18000) {
      greenCandidates.forEach(function(rec) {
        rec.deferThisTick = true;
      });
      stats.deferredCount = greenCandidates.length;
      if (Array.isArray(opts.warnings)) {
        opts.warnings.push('ℹ️ AI Copy Critic deferred to next tick (' + greenCandidates.length + ' lead(s) kept in Needs Review for fresh timer).');
      }
    } else {
      const criticMap = evaluatePersonasWithAiCritic_(ss, settings, greenCandidates, opts);
      greenCandidates.forEach(function(rec) {
        const cRes = criticMap[rec.key];
        if (!cRes) {
          rec.decision = {
            lane: 'yellow',
            reviewStatus: 'Needs Review',
            approvalStatus: 'Needs Review',
            sendStatus: 'Queued',
            queueStatus: 'Ready for Review',
            reason: '[Auto-Yellow] AI Copy Critic unavailable/omitted — held for human check.'
          };
          return;
        }
        if (cRes.decision === 'REJECT' && cRes.confidence >= 85) {
          rec.decision = {
            lane: 'red',
            reviewStatus: 'Rejected',
            approvalStatus: 'Rejected',
            sendStatus: 'Suppressed - Not Sent',
            queueStatus: 'Rejected',
            reason: '[Auto-Red] AI Copy Critic (' + cRes.confidence + '): ' + cRes.reason
          };
        } else if (cRes.decision === 'APPROVE' && cRes.confidence >= 80) {
          rec.decision = {
            lane: 'green',
            reviewStatus: 'Approved',
            approvalStatus: 'Approved (Auto-Pilot)',
            sendStatus: 'Queued',
            queueStatus: 'Ready for Review',
            reason: '[Auto-Green] Rules + AI Copy Critic (' + cRes.confidence + '): ' + (cRes.reason || 'Role & copy verified.')
          };
        } else {
          rec.decision = {
            lane: 'yellow',
            reviewStatus: 'Needs Review',
            approvalStatus: 'Needs Review',
            sendStatus: 'Queued',
            queueStatus: 'Ready for Review',
            reason: '[Auto-Yellow] AI Copy Critic (' + cRes.confidence + '): ' + (cRes.reason || 'Needs human check.')
          };
        }
      });
    }
  }

  const nowIso = formatAutoIsoTimestamp_(ss);
  const personaSyncUpdates = [];
  let writtenPersonaCount = 0;

  rowDecisions.forEach(function(rec) {
    if (rec.deferThisTick) return;
    writtenPersonaCount++;
    const d = rec.decision;
    if (d.lane === 'green') stats.green++;
    else if (d.lane === 'yellow') stats.yellow++;
    else stats.red++;

    const valRev = resolveAutoCellValidation_(qSheet, rec.rowNum, reviewCol + 1, d.reviewStatus);
    const valAppr = resolveAutoCellValidation_(qSheet, rec.rowNum, approvalCol + 1, d.approvalStatus);

    qSheet.getRange(rec.rowNum, reviewCol + 1).setValue(valRev);
    qSheet.getRange(rec.rowNum, approvalCol + 1).setValue(valAppr);
    applyAutoTriageCellColor_(qSheet, rec.rowNum, [reviewCol + 1, approvalCol + 1], d.lane);

    if (reviewerCol >= 0) qSheet.getRange(rec.rowNum, reviewerCol + 1).setValue('Auto-Pipeline');
    if (reviewedAtCol >= 0) qSheet.getRange(rec.rowNum, reviewedAtCol + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(nowIso);
    if (notesCol >= 0) qSheet.getRange(rec.rowNum, notesCol + 1).setValue(mergeAutoTriageNote_(rec.existingNotes, d.reason));

    if (d.lane === 'green') {
      if (approvedByCol >= 0) qSheet.getRange(rec.rowNum, approvedByCol + 1).setValue('Auto-Pipeline');
      if (approvedAtCol >= 0) qSheet.getRange(rec.rowNum, approvedAtCol + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss').setValue(nowIso);
    } else if (d.lane === 'red') {
      const valSend = resolveAutoCellValidation_(qSheet, rec.rowNum, sendStatusCol + 1, d.sendStatus);
      qSheet.getRange(rec.rowNum, sendStatusCol + 1).setValue(valSend);
      if (queueStatusCol >= 0) qSheet.getRange(rec.rowNum, queueStatusCol + 1).setValue(d.queueStatus);
      if (sendErrorCol >= 0) qSheet.getRange(rec.rowNum, sendErrorCol + 1).setValue(d.reason);
    }

    if (valRev === 'Approved' || valRev === 'Rejected') {
      personaSyncUpdates.push({
        campaignId: rec.campaignId,
        companyId: rec.companyId,
        companyName: rec.companyName,
        personaId: rec.personaId,
        name: rec.name,
        email: rec.email,
        reviewStatus: valRev
      });
    }
  });

  if (personaSyncUpdates.length > 0 && typeof syncQueueReviewStatusToPersonaLeads_ === 'function') {
    syncQueueReviewStatusToPersonaLeads_(ss, personaSyncUpdates);
  }

  if (writtenPersonaCount > 0) {
    logAutoPipelineEvent_(
      ss,
      campaignId,
      'AUTO_TRIAGE_PERSONAS',
      settings.aiCriticEnabled ? 'Rules + AI Copy Critic' : 'Deterministic Rules',
      stats.yellow > 0 ? 'WARN' : 'SUCCESS',
      '[' + settings.clientName + '] Triaged ' + writtenPersonaCount + ' pending lead(s): Green(Approved)=' +
        stats.green + ', Yellow(Needs Review)=' + stats.yellow + ', Red(Rejected)=' + stats.red + '.'
    );
  }

  return stats;
}

// ============================================================================
// 5. OPTIONAL SINGLE-PASS AI CRITIC HELPERS (FAIL-CLOSED TO YELLOW ON ERROR)
// ============================================================================

function evaluateCompaniesWithAiCritic_(ss, settings, candidates, options) {
  const resultMap = {};
  if (!Array.isArray(candidates) || candidates.length === 0 || typeof callAI !== 'function') return resultMap;

  const opts = options || {};
  const batch = candidates.slice(0, 25);
  const compactItems = batch.map(function(c) {
    return {
      companyId: c.companyId,
      companyName: c.companyName,
      country: c.country,
      industry: c.industry,
      size: c.companySize,
      opportunity: String(c.opportunity || '').slice(0, 180),
      triggers: String(c.triggers || '').slice(0, 180),
      evidenceUrls: String(c.evidenceUrls || '').split('\n').slice(0, 2).join(', ')
    };
  });

  const promptLines = [
    'Act as a strict B2B ICP QA Critic.',
    'Target Geography: ' + (settings.country || 'Any'),
    'Target Industry: ' + (settings.industry || 'Any'),
    'Manual Business Needs & Triggers: ' + (settings.customBusinessNeeds || settings.campaignFocus || 'B2B outreach')
  ];
  if (settings.campaignFocus && settings.campaignFocus !== settings.customBusinessNeeds) {
    promptLines.push('Campaign Focus: ' + settings.campaignFocus);
  }
  promptLines.push(
    '',
    'For each company below, decide:',
    '- "APPROVE" (confidence 80-100): Clearly a real operating B2B company matching the target ICP/country/industry.',
    '- "REVIEW" (confidence <80): Ambiguous fit, news/blog/directory site, or weak trigger evidence.',
    '- "REJECT" (confidence 85-100): Direct competitor, non-company placeholder, or obvious industry/country mismatch.',
    '',
    'COMPANIES:',
    JSON.stringify(compactItems),
    '',
    'Return ONLY valid JSON: {"decisions":[{"companyId":"","decision":"APPROVE|REVIEW|REJECT","confidence":90,"reason":"short reason"}]}'
  );
  const prompt = promptLines.join('\n');

  try {
    const aiRes = callAI({
      campaignId: settings.id,
      clientName: settings.clientName,
      provider: settings.aiProvider,
      model: settings.aiModel,
      prompt: prompt,
      enableWebSearch: false,
      json: true,
      maxOutputTokens: 2048,
      timeoutSeconds: 35,
      deadlineMs: opts.deadlineMs,
      operation: 'AutoTriageCompanyCritic',
      spreadsheet: ss
    });
    const parsed = (aiRes && aiRes.json) ? aiRes.json : parseAutoPipelineJson_(aiRes && aiRes.text);
    const list = (parsed && Array.isArray(parsed.decisions)) ? parsed.decisions : [];
    list.forEach(function(item) {
      if (!item || !item.companyId) return;
      resultMap[String(item.companyId).trim().toLowerCase()] = {
        decision: String(item.decision || 'REVIEW').trim().toUpperCase(),
        confidence: Number(item.confidence) || 0,
        reason: String(item.reason || '').trim().slice(0, 140)
      };
    });
  } catch (err) {
    const errMsg = String(err && err.message ? err.message : err);
    if (isAutoPipelineFatalError_(errMsg)) throw err;
    if (Array.isArray(opts.warnings)) {
      opts.warnings.push('⚠️ AI Company Critic skipped (held Green candidates in Yellow): ' + errMsg.slice(0, 140));
    }
  }
  return resultMap;
}

function evaluatePersonasWithAiCritic_(ss, settings, candidates, options) {
  const resultMap = {};
  if (!Array.isArray(candidates) || candidates.length === 0 || typeof callAI !== 'function') return resultMap;

  const opts = options || {};
  const chunkSize = 10;
  for (let start = 0; start < candidates.length; start += chunkSize) {
    if (opts.deadlineMs && Date.now() > (opts.deadlineMs - 10000)) break;
    const chunk = candidates.slice(start, start + chunkSize);
    const compactItems = chunk.map(function(p) {
      return {
        rowKey: p.key,
        companyName: p.companyName,
        name: p.name,
        title: p.title,
        buyingSignal: p.buyingSignal,
        hook: String(p.hook || '').slice(0, 160),
        subject: String(p.subject || '').slice(0, 120),
        bodyPreview: String(p.body || '').slice(0, 420)
      };
    });

    const prompt = [
      'Act as a strict B2B Outbound Copy & Persona QA Critic.',
      'Target Titles: ' + (settings.titles || 'VP, Director, Head of Department, C-Level'),
      'Campaign Focus: ' + (settings.campaignFocus || 'B2B outreach'),
      '',
      'For each prospect draft below, verify:',
      '1) The person title reasonably matches decision-maker/influencer relevance.',
      '2) The email draft has NO placeholder text ([Name], TBD, N/A, Not found), NO ungrounded fabricated claims, and is polite & concise (a blank hook on a clean generic campaign email with no fabricated claims is acceptable).',
      '- "APPROVE" (confidence 80-100): Relevant title and clean email copy ready for Gmail draft.',
      '- "REVIEW" (confidence <80): Questionable title relevance, awkward wording, or claim needing human check.',
      '- "REJECT" (confidence 85-100): Completely wrong persona or broken/spammy copy.',
      '',
      'PROSPECTS:',
      JSON.stringify(compactItems),
      '',
      'Return ONLY valid JSON: {"decisions":[{"rowKey":"","decision":"APPROVE|REVIEW|REJECT","confidence":90,"reason":"short reason"}]}'
    ].join('\n');

    try {
      const aiRes = callAI({
        campaignId: settings.id,
        clientName: settings.clientName,
        provider: settings.aiProvider,
        model: settings.aiModel,
        prompt: prompt,
        enableWebSearch: false,
        json: true,
        maxOutputTokens: 2048,
        timeoutSeconds: 35,
        deadlineMs: opts.deadlineMs,
        operation: 'AutoTriagePersonaCritic',
        spreadsheet: ss
      });
      const parsed = (aiRes && aiRes.json) ? aiRes.json : parseAutoPipelineJson_(aiRes && aiRes.text);
      const list = (parsed && Array.isArray(parsed.decisions)) ? parsed.decisions : [];
      list.forEach(function(item) {
        if (!item || !item.rowKey) return;
        resultMap[String(item.rowKey).trim()] = {
          decision: String(item.decision || 'REVIEW').trim().toUpperCase(),
          confidence: Number(item.confidence) || 0,
          reason: String(item.reason || '').trim().slice(0, 140)
        };
      });
    } catch (err) {
      const errMsg = String(err && err.message ? err.message : err);
      if (isAutoPipelineFatalError_(errMsg)) throw err;
      if (Array.isArray(opts.warnings)) {
        opts.warnings.push('⚠️ AI Copy Critic skipped (held Green leads in Yellow): ' + errMsg.slice(0, 140));
      }
      break;
    }
  }
  return resultMap;
}

// ============================================================================
// 6. SHARED TRIAGE COLOR HELPERS, TRIGGER MANAGEMENT & UTILITIES
// ============================================================================

function applyAutoTriageCellColor_(sheet, rowNum, colNums, laneKey) {
  if (!sheet || rowNum < 2 || !Array.isArray(colNums)) return;
  const colorHex = AUTO_TRIAGE_COLORS_[String(laneKey || '').toLowerCase()] || null;
  colNums.forEach(function(c) {
    if (c > 0) {
      try {
        sheet.getRange(rowNum, c).setBackground(colorHex);
      } catch (e) {}
    }
  });
}

function mergeAutoTriageNote_(existingText, newAutoTag) {
  const cleanTag = String(newAutoTag || '').trim();
  const stripped = String(existingText || '')
    .replace(/\[Auto-(?:Green|Yellow|Red)\][^\n|]*(?:\s*\|\s*|\n+)?/gi, '')
    .trim();
  if (!cleanTag) return stripped;
  return stripped ? (cleanTag + ' | ' + stripped) : cleanTag;
}

function resolveAutoCellValidation_(sheet, rowNum, colNum, desiredVal) {
  if (!sheet || rowNum < 1 || colNum < 1) return desiredVal;
  try {
    let rule = sheet.getRange(rowNum, colNum).getDataValidation();
    if (!rule && rowNum !== 2 && sheet.getLastRow() >= 2) {
      rule = sheet.getRange(2, colNum).getDataValidation();
    }
    if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      const allowed = rule.getCriteriaValues()[0];
      if (Array.isArray(allowed) && allowed.length > 0) {
        const wantLow = String(desiredVal || '').trim().toLowerCase();
        const exact = allowed.find(function(v) { return String(v || '').trim().toLowerCase() === wantLow; });
        if (exact) return String(exact);
        if (wantLow.indexOf('approved') === 0) {
          const fallbackAppr = allowed.find(function(v) { return String(v || '').trim().toLowerCase() === 'approved'; });
          if (fallbackAppr) return String(fallbackAppr);
        }
      }
    }
  } catch (e) {}
  return desiredVal;
}

function getAutoPipelineSettings_(ss, campaignId) {
  const cid = String(campaignId || '').trim();
  const clientName = (typeof resolveCampaignClientName_ === 'function')
    ? resolveCampaignClientName_(cid, '', ss, { throwOnUnresolved: true, throwOnMismatch: true })
    : '';
  const ext = (typeof readCampaignExtendedJson_ === 'function') ? readCampaignExtendedJson_(ss, cid) : {};
  const pm = (typeof getPersonaMapperSettings_ === 'function') ? getPersonaMapperSettings_(ss, cid) : {};

  let country = String(ext.country || '').trim();
  let industry = String(ext.industry || '').trim();
  let limit = Number(ext.limit) || 0;
  let aiProvider = String(ext.aiProvider || pm['AI Provider'] || 'GEMINI').trim().toUpperCase();
  let aiModel = String(ext.aiModel || pm['AI Model'] || '').trim();

  const campSheet = ss.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const cData = campSheet.getDataRange().getValues();
    for (let r = 1; r < cData.length; r++) {
      if (String(cData[r][0] || '').trim().toLowerCase() === cid.toLowerCase()) {
        if (!country && cData[r][4]) country = String(cData[r][4]).trim();
        if (!industry && cData[r][5]) industry = String(cData[r][5]).trim();
        if (!limit && cData[r][7]) limit = Number(cData[r][7]) || 0;
        if (!ext.aiProvider && cData[r][17]) aiProvider = String(cData[r][17]).trim().toUpperCase();
        if (!aiModel && cData[r][18]) aiModel = String(cData[r][18]).trim();
        break;
      }
    }
  }

  if (!aiModel) aiModel = aiProvider.indexOf('OPENAI') >= 0 ? 'gpt-4o' : 'gemini-3.8-flash';

  return {
    id: cid,
    clientName: clientName,
    workflowMode: String(ext.workflowMode || '').trim().toLowerCase() === 'auto' ? 'Auto' : 'Manual',
    aiCriticEnabled: ext.aiCriticEnabled === true || String(ext.aiCriticEnabled || '').trim().toLowerCase() === 'true',
    country: country,
    industry: industry,
    companyLimit: Math.max(1, Math.floor(limit || 5)),
    minCompanyScore: Number(pm['Minimum Company Opportunity Score'] || ext.minCompanyScore) || 80,
    minPersonaScore: Number(pm['Minimum Persona Confidence'] || ext.minPersonaScore) || 85,
    minEmailPriorityScore: Number(pm['Minimum Email Priority Score'] || ext.minEmailPriorityScore) || 80,
    titles: String(pm['Persona Titles'] || ext.titles || '').trim(),
    campaignFocus: String(pm['Campaign Focus'] || ext.campaignFocus || '').trim(),
    customBusinessNeeds: String(pm['Custom Business Needs'] || ext.customBusinessNeeds || '').trim(),
    aiProvider: aiProvider,
    aiModel: aiModel
  };
}

function getDiscoveryRemainingCount_(ss, campaignId, companyLimit) {
  if (typeof getExistingCampaignCompanies_ === 'function' && typeof countActiveDiscoveryCompanies_ === 'function') {
    const existing = getExistingCampaignCompanies_(ss, campaignId);
    const activeCount = countActiveDiscoveryCompanies_(existing);
    return { existingCount: activeCount, remainingNeeded: Math.max(0, companyLimit - activeCount) };
  }
  return { existingCount: 0, remainingNeeded: 0 };
}

function hasUnmappedAcceptedCompanies_(ss, campaignId, skipFailedRuns) {
  if (typeof getPersonaMapperCompanies_ !== 'function' || typeof getPersonaMapperSettings_ !== 'function') return false;
  const pmSettings = getPersonaMapperSettings_(ss, campaignId);
  const unmapped = getPersonaMapperCompanies_(ss, campaignId, pmSettings, { skipAlreadyMapped: true });
  if (!Array.isArray(unmapped) || unmapped.length === 0) return false;
  if (!skipFailedRuns) return true;
  return unmapped.some(function(co) {
    const mapSt = String((co && co['Persona Mapping Status']) || '').trim().toLowerCase();
    return mapSt.indexOf('failed run') < 0;
  });
}

function countApprovedQueuedRowsForCampaign_(ss, campaignId) {
  const qSheet = ss.getSheetByName('Prospect Review Queue');
  if (!qSheet || qSheet.getLastRow() <= 1) return 0;
  const targetLow = String(campaignId || '').trim().toLowerCase();
  const data = qSheet.getDataRange().getValues();
  const hdrs = data[0].map(function(h) { return String(h || '').trim().toLowerCase(); });
  const cIdx = hdrs.indexOf('campaign id');
  const revIdx = hdrs.indexOf('review status');
  const apprIdx = hdrs.indexOf('human approval status');
  const sendIdx = hdrs.indexOf('send status');
  const verifIdx = hdrs.indexOf('email verification status');
  if (cIdx < 0 || sendIdx < 0) return 0;

  let count = 0;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][cIdx] || '').trim().toLowerCase() !== targetLow) continue;
    const sendLow = String(data[r][sendIdx] || '').trim().toLowerCase();
    if (sendLow && sendLow !== 'queued') continue;
    const revLow = revIdx >= 0 ? String(data[r][revIdx] || '').trim().toLowerCase() : '';
    const apprLow = apprIdx >= 0 ? String(data[r][apprIdx] || '').trim().toLowerCase() : '';
    const verifLow = verifIdx >= 0 ? String(data[r][verifIdx] || '').trim().toLowerCase() : '';
    const isRejected = (revLow === 'rejected' || apprLow.indexOf('rejected') === 0);
    const isApproved = !isRejected && (revLow === 'approved' || apprLow.indexOf('approved') === 0);
    if (isApproved && verifLow === 'valid') count++;
  }
  return count;
}

function loadAutoPipelineContinuationState_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(AUTO_PIPELINE_STATE_PROP_);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return (parsed && parsed.campaignId) ? parsed : null;
  } catch (e) {
    return null;
  }
}

function hasActiveAutoPipelineTrigger_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === AUTO_PIPELINE_TRIGGER_HANDLER_) return true;
    }
  } catch (e) {}
  return false;
}

function clearAutoPipelineContinuation_() {
  try { PropertiesService.getDocumentProperties().deleteProperty(AUTO_PIPELINE_STATE_PROP_); } catch (e) {}
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === AUTO_PIPELINE_TRIGGER_HANDLER_) {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
  } catch (e) {}
}

function scheduleAutoPipelineContinuation_(stateObj) {
  clearAutoPipelineContinuation_();
  try {
    PropertiesService.getDocumentProperties().setProperty(AUTO_PIPELINE_STATE_PROP_, JSON.stringify(stateObj));
    ScriptApp.newTrigger(AUTO_PIPELINE_TRIGGER_HANDLER_).timeBased().after(60 * 1000).create();
    return { scheduled: true, error: '' };
  } catch (e) {
    try { PropertiesService.getDocumentProperties().deleteProperty(AUTO_PIPELINE_STATE_PROP_); } catch (e2) {}
    return { scheduled: false, error: e.message };
  }
}

function isAutoPipelineFatalError_(msg) {
  const raw = String(msg || '');
  const low = raw.toLowerCase();
  return (
    low.indexOf('runaway loop aborted') >= 0 ||
    low.indexOf('daily_spend_cap') >= 0 ||
    low.indexOf('daily api spend') >= 0 ||
    low.indexOf('remaining daily budget') >= 0 ||
    low.indexOf('ownership mismatch') >= 0 ||
    low.indexOf('fail-closed') >= 0 ||
    low.indexOf('marked inactive in lists & settings') >= 0 ||
    low.indexOf('in campaigns (column d)') >= 0 ||
    low.indexOf('missing client credential') >= 0 ||
    low.indexOf('missing local agency credential') >= 0 ||
    low.indexOf('api_key_invalid') >= 0 ||
    low.indexOf('invalid_api_key') >= 0 ||
    low.indexOf('api key not valid') >= 0 ||
    low.indexOf('insufficient_quota') >= 0 ||
    low.indexOf('prepayment credits') >= 0 ||
    low.indexOf('billing_hard_limit') >= 0 ||
    low.indexOf('billing_not_active') >= 0 ||
    low.indexOf('ai billing / credits exhausted') >= 0 ||
    low.indexOf('ai quota exhausted') >= 0 ||
    low.indexOf('ai permission error (403)') >= 0 ||
    low.indexOf('ai rate limit (429)') >= 0 ||
    /\b(?:http|openai http)\s*(?:401|402|403|429)\b/i.test(raw) ||
    /gemini api error \((?:401|402|403|429)\b/i.test(raw)
  );
}

function parseAutoPipelineJson_(rawText) {
  let clean = String(rawText || '').trim();
  if (!clean) return null;
  const fence = clean.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fence && fence[1]) clean = fence[1].trim();
  try {
    return JSON.parse(clean);
  } catch (e) {
    const first = clean.indexOf('{');
    const last = clean.lastIndexOf('}');
    if (first >= 0 && last > first) {
      try { return JSON.parse(clean.slice(first, last + 1)); } catch (nested) {}
    }
    return null;
  }
}

function normalizeAutoCompanyKey_(name) {
  if (typeof normalizeCompanySyncName_ === 'function') return normalizeCompanySyncName_(name);
  if (typeof normalizePersonaCompanyName_ === 'function') return normalizePersonaCompanyName_(name);
  return String(name || '').toLowerCase().replace(/[^a-z0-9]/g, '').trim();
}

function formatAutoIsoTimestamp_(ss) {
  const tz = (ss && ss.getSpreadsheetTimeZone) ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
}

function logAutoPipelineEvent_(ss, campaignId, action, target, status, details) {
  if (!ss) return;
  if (typeof appendExecutionLogRow_ === 'function') {
    appendExecutionLogRow_(ss, campaignId, action, target, status, details);
  } else if (typeof logDiscoveryExecutionEvent_ === 'function') {
    logDiscoveryExecutionEvent_(ss, campaignId, action, target, status, details);
  } else {
    Logger.log('[' + action + '] ' + target + ' (' + status + '): ' + details);
  }
}