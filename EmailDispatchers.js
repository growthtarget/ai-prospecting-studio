/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * PLUGGABLE PROVIDER DISPATCHERS, M365 GRAPH, CASL FOOTER & CREDENTIALS
 * ============================================================================
 * File 2 of 2: EmailDispatchers.gs / EmailDispatchers.js
 * Pair with:   EmailSender.gs / EmailSender.js (File 1 of 2)
 *
 * CAPABILITIES:
 * 1. Multi-Provider Dispatch: Google Workspace (Local & Client Relay v2.4),
 *    Microsoft 365 / Exchange Online (Drafts Only & Direct Send via Graph API),
 *    Smartlead, Instantly, Custom HTTPS Webhooks.
 * 2. Bounded Per-Row HTTP Timeouts: Clamps every external OAuth/Graph/Relay/
 *    Sequencer/Webhook call inside a 75s per-row budget (< 90s batch lease TTL)
 *    and preserves unambiguous vs. ambiguous failure classification.
 * 3. CASL / B2B Opt-Out Compliance Footer: Automatically appends client-scoped
 *    sender identification and an opt-out instruction when not already present.
 * 4. Strict Client Isolation & Fail-Closed Credential Resolution: External
 *    clients strictly require CLIENT_{NAME}_* credentials in Script Properties
 *    (zero fallback to local agency keys, UserProperties, or sheet cells), and
 *    rejects placeholder strings.
 * ============================================================================
 */

const OUTREACH_HTTP_TIMEOUT_SECONDS_ = 45; // Single external dispatch call cap (Client Relay / Sequencer / Webhook)
const OUTREACH_MS_OAUTH_TIMEOUT_SECONDS_ = 25; // Entra ID OAuth2 token fetch cap
const OUTREACH_MS_GRAPH_TIMEOUT_SECONDS_ = 35; // Single Microsoft Graph draft/send call cap
const OUTREACH_ROW_DISPATCH_BUDGET_MS_ = 75000; // Strictly < 90s OUTREACH_BATCH_LEASE_TTL_MS_

/**
 * Safely determines whether clientName explicitly identifies the local agency.
 * Delegates to isSenderLocalAgencyClient_ in EmailSender.js when loaded.
 */
function isDispatcherLocalAgencyClient_(clientName) {
  if (typeof isSenderLocalAgencyClient_ === 'function') {
    return isSenderLocalAgencyClient_(clientName);
  }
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
 * Executes an HTTP POST with bounded timeoutSeconds and preserves transport/5xx/408 ambiguity classification.
 */
function executeOutreachHttpPost_(url, fetchOptions, providerLabel, rowDeadlineMs) {
  const opts = Object.assign({}, fetchOptions || {});
  if (opts.muteHttpExceptions === undefined) {
    opts.muteHttpExceptions = true;
  }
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
 * Validates HTTP 2xx bodies from Smartlead, Instantly, or Custom Webhook so
 * silent failure payloads (e.g. HTTP 200 {"success": false} / upload_count: 0)
 * are never recorded as "Pushed to Sequencer". Returns any provider tracking ID.
 */
function validateExternalPushResponse_(providerLabel, httpRes, kind) {
  const text = String((httpRes && httpRes.text) || '').trim();
  if (!text) return { trackId: '' };

  let parsed = null;
  try {
    parsed = JSON.parse(text);
  } catch (e) {
    // Plain-text 200 responses (e.g. "Accepted" / "OK" from Zapier/Make/n8n) stay valid for custom webhooks
    if (kind === 'webhook') {
      return { trackId: '' };
    }
    throw createOutreachDispatchError_(
      providerLabel + ' returned non-JSON HTTP ' + ((httpRes && httpRes.code) || 200) + ' body: ' + text.slice(0, 200),
      true
    );
  }

  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return { trackId: '' };
  }

  const statusLow = String(parsed.status || '').trim().toLowerCase();
  const hasExplicitError = Boolean(
    parsed.ok === false ||
    parsed.success === false ||
    statusLow === 'error' ||
    statusLow === 'fail' ||
    statusLow === 'failed' ||
    (parsed.error !== undefined && parsed.error !== null && parsed.error !== false && String(parsed.error).trim() !== '')
  );
  if (hasExplicitError) {
    const errDetail = parsed.error || parsed.message || text;
    throw createOutreachDispatchError_(
      providerLabel + ' rejected push (HTTP ' + ((httpRes && httpRes.code) || 200) + '): ' +
        String(typeof errDetail === 'object' ? JSON.stringify(errDetail) : errDetail).slice(0, 240),
      false
    );
  }

  if (kind === 'smartlead' || kind === 'instantly') {
    const invalidCount = Number(parsed.invalid_email_count);
    const hasInvalidList = Array.isArray(parsed.invalid_emails) && parsed.invalid_emails.length > 0;
    const uploadCountRaw = kind === 'smartlead' ? parsed.upload_count : parsed.leads_uploaded;
    const uploadCount = (uploadCountRaw !== undefined && uploadCountRaw !== null && uploadCountRaw !== '')
      ? Number(uploadCountRaw)
      : NaN;

    if ((isFinite(invalidCount) && invalidCount > 0) || hasInvalidList) {
      throw createOutreachDispatchError_(
        providerLabel + ' rejected lead email: ' + text.slice(0, 240),
        false
      );
    }
    if (isFinite(uploadCount) && uploadCount === 0) {
      throw createOutreachDispatchError_(
        providerLabel + ' accepted 0 leads (duplicate, invalid, or skipped): ' + text.slice(0, 240),
        false
      );
    }
  }

  const rawId = parsed.id || parsed.lead_id || parsed.message_id || parsed.upload_id ||
    (parsed.data && typeof parsed.data === 'object' ? (parsed.data.id || parsed.data.lead_id || parsed.data.message_id) : '') || '';
  return {
    trackId: rawId ? String(rawId).trim() : ''
  };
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
  const isLocal = isDispatcherLocalAgencyClient_(clientName);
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
  const isLocal = isDispatcherLocalAgencyClient_(clientName);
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

    const slRes = executeOutreachHttpPost_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Smartlead', rowDeadlineMs);
    const slCheck = validateExternalPushResponse_('Smartlead', slRes, 'smartlead');
    return {
      status: 'pushed_smartlead',
      providerMessageId: slCheck.trackId,
      queueTrackId: slCheck.trackId
    };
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

    const inRes = executeOutreachHttpPost_(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Instantly', rowDeadlineMs);
    const inCheck = validateExternalPushResponse_('Instantly', inRes, 'instantly');
    return {
      status: 'pushed_instantly',
      providerMessageId: inCheck.trackId,
      queueTrackId: inCheck.trackId
    };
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

    const whRes = executeOutreachHttpPost_(webhookUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: headers,
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    }, 'Webhook', rowDeadlineMs);
    const whCheck = validateExternalPushResponse_('Webhook', whRes, 'webhook');
    return {
      status: 'pushed_webhook',
      providerMessageId: whCheck.trackId,
      queueTrackId: whCheck.trackId
    };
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

  const isLocal = isDispatcherLocalAgencyClient_(clientName);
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
    const emailIdx = headers.indexOf('SENDEREMAIL');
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
        if (emailIdx >= 0 && campData[r][emailIdx] && !settings.senderEmail) settings.senderEmail = String(campData[r][emailIdx]).trim();
        break;
      }
    }
  }

  const pSheet = spreadsheet.getSheetByName('Persona Mapper Settings');
  if (pSheet && pSheet.getLastRow() > 1) {
    const pData = pSheet.getDataRange().getValues();
    const pHeaders = pData[0].map(function(h) {
      return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    });
    const pIdIdx = pHeaders.indexOf('CAMPAIGNID') >= 0 ? pHeaders.indexOf('CAMPAIGNID') : 0;
    const pProvIdx = pHeaders.indexOf('EMAILSENDERPROVIDER') >= 0 ? pHeaders.indexOf('EMAILSENDERPROVIDER') : 37;
    const pEndIdx = pHeaders.indexOf('EMAILSENDERENDPOINT') >= 0 ? pHeaders.indexOf('EMAILSENDERENDPOINT') : 38;
    const pSenderEmailIdx = pHeaders.indexOf('SENDEREMAIL') >= 0 ? pHeaders.indexOf('SENDEREMAIL') : 41;

    for (let r = 1; r < pData.length; r++) {
      if (String(pData[r][pIdIdx] || '').trim().toLowerCase() === campaignId.toLowerCase()) {
        if (!settings.emailSenderProvider && pProvIdx >= 0 && pData[r][pProvIdx]) {
          settings.emailSenderProvider = String(pData[r][pProvIdx]).trim();
        }
        if (!settings.emailSenderEndpoint && pEndIdx >= 0 && pData[r][pEndIdx]) {
          settings.emailSenderEndpoint = String(pData[r][pEndIdx]).trim();
        }
        if (!settings.senderEmail && pSenderEmailIdx >= 0 && pData[r][pSenderEmailIdx]) {
          settings.senderEmail = String(pData[r][pSenderEmailIdx]).trim();
        }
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

/**
 * Rejects placeholder strings and ensures secret values come only from real credentials.
 */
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

  const isLocal = isDispatcherLocalAgencyClient_(clientName);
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