/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * OPENAI AI PROVIDER (WITH USAGE TRACKING, BUDGET GUARDRAILS & CLIENT ISOLATION)
 * ============================================================================
 * File: OpenAIProvider.gs / OpenAIProvider.js
 *
 * Handles LLM calls to OpenAI Responses API & Chat Completions with
 * fail-closed campaign/client ownership verification, client-isolated budget
 * hard-cap checks with per-call pre-flight reservations, enforced payload
 * max_output_tokens / max_completion_tokens bounds, bounded HTTP timeouts,
 * strict Script Properties key resolution, accurate token extraction, and
 * API usage logging.
 * ============================================================================
 */

const OPENAI_DEFAULT_MAX_OUTPUT_TOKENS_ = 16384;
const OPENAI_HARD_MAX_OUTPUT_TOKENS_ = 32768;
const OPENAI_DEFAULT_TIMEOUT_SECONDS_ = 45;
const OPENAI_WEB_SEARCH_TIMEOUT_SECONDS_ = 60;
const OPENAI_MIN_TIMEOUT_SECONDS_ = 15;
const OPENAI_MAX_TIMEOUT_SECONDS_ = 90;

/**
 * Resolves a bounded integer output-token cap enforced in BOTH the OpenAI
 * request payload and the pre-flight budget reservation calculation.
 */
function resolveOpenAiMaxOutputTokens_(requestedMax) {
  const n = Number(requestedMax);
  if (isFinite(n) && n > 0) {
    return Math.max(256, Math.min(OPENAI_HARD_MAX_OUTPUT_TOKENS_, Math.floor(n)));
  }
  return OPENAI_DEFAULT_MAX_OUTPUT_TOKENS_;
}

/**
 * Identifies OpenAI reasoning/no-temperature models (o-series & gpt-5 family
 * excluding gpt-5-chat*) so Chat Completions omits unsupported temperature.
 */
function isOpenAiReasoningOrNoTempModel_(model) {
  const m = String(model || '').trim();
  if (!m) return false;
  return /^(o\d|gpt-5)/i.test(m) && !/^gpt-5-chat/i.test(m);
}

/**
 * Computes a bounded integer UrlFetchApp timeoutSeconds (prevents 360s stalls)
 * and optionally clamps against a caller-provided batch deadlineMs.
 */
function resolveOpenAiTimeoutSeconds_(requestObj, hasTools, model) {
  const req = requestObj || {};
  const reqTimeout = Number(req.timeoutSeconds);
  let baseSec = (hasTools || isOpenAiReasoningOrNoTempModel_(model))
    ? OPENAI_WEB_SEARCH_TIMEOUT_SECONDS_
    : OPENAI_DEFAULT_TIMEOUT_SECONDS_;

  if (isFinite(reqTimeout) && reqTimeout > 0) {
    baseSec = Math.max(
      OPENAI_MIN_TIMEOUT_SECONDS_,
      Math.min(OPENAI_MAX_TIMEOUT_SECONDS_, Math.floor(reqTimeout))
    );
  }

  if (req.deadlineMs !== undefined && req.deadlineMs !== null && isFinite(Number(req.deadlineMs))) {
    const remainingMs = Number(req.deadlineMs) - Date.now();
    if (remainingMs <= 8000) {
      throw new Error(
        'OpenAI request skipped: remaining batch time budget (' +
        Math.max(0, Math.ceil(remainingMs / 1000)) + 's) is too low.'
      );
    }
    const remainingSec = Math.max(8, Math.floor(remainingMs / 1000) - 2);
    baseSec = Math.min(baseSec, remainingSec);
  }

  return Math.max(8, Math.floor(baseSec));
}

/**
 * Helper: Verifies campaign/client ownership strictly (fail-closed) before budget or key access.
 */
function resolveVerifiedOpenAiClientName_(requestObj) {
  const req = requestObj || {};
  const verified = (typeof resolveCampaignClientName_ === 'function')
    ? resolveCampaignClientName_(req.campaignId || '', req.clientName || '', req.spreadsheet || null, {
        throwOnUnresolved: true,
        throwOnMismatch: true
      })
    : String(req.clientName || '').trim();

  if (!verified) {
    throw new Error(
      'Cannot execute OpenAI request: Campaign / Client ownership could not be verified. ' +
      '(Fail-closed security guard — local Growth Target credentials are never used as fallback.)'
    );
  }
  return verified;
}

/**
 * Estimates a conservative upper-bound USD reserve for an OpenAI HTTP call
 * using a conservative char-to-token upper bound (~2 chars/token + framing),
 * web_search context/fee overhead, model pricing, and the exact enforced output cap.
 */
function estimateOpenAiRequestReserveUsd_(model, inputVal, instructionsVal, maxOutputTokens, hasWebSearch) {
  let promptChars = 0;
  try {
    promptChars += (typeof inputVal === 'string') ? inputVal.length : JSON.stringify(inputVal || '').length;
  } catch (e) {
    promptChars += 4000;
  }
  if (instructionsVal) {
    promptChars += String(instructionsVal).length;
  }

  const estInputTokens = Math.ceil(promptChars / 2) + 250 + (hasWebSearch ? 20000 : 0);
  const estOutputTokens = resolveOpenAiMaxOutputTokens_(maxOutputTokens);
  const webSearchFeeBuffer = hasWebSearch ? 0.05 : 0;

  if (typeof calculateApiCost_ === 'function') {
    const worstCaseUsd = (Number(calculateApiCost_(model, estInputTokens, estOutputTokens, 'OPENAI')) || 0) + webSearchFeeBuffer;
    if (worstCaseUsd > 0) {
      return Number(Math.max(0.02, worstCaseUsd).toFixed(4));
    }
  }
  return 0.30;
}

function requestOpenAIResponse_(request) {
  if (!request || !request.model) {
    throw new Error('Choose a model in the campaign or agent settings before sending an OpenAI request.');
  }
  if (request.input === undefined || request.input === null || request.input === '') {
    throw new Error('AI request input is required.');
  }

  // 0A. Fail-Closed Campaign / Client Ownership Verification
  const verifiedClientName = resolveVerifiedOpenAiClientName_(request);
  const scopedRequest = Object.assign({}, request, { clientName: verifiedClientName });

  // 0B. Fast Cap-Already-Reached Check (Scoped per Verified Client / Owner; per-request reserve enforced inside executeOpenAIResponsesFetch_)
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(scopedRequest.campaignId, scopedRequest.clientName, { reserveBudget: false });
  }

  const apiKey = resolveValidOpenAiApiKey_(scopedRequest);
  if (!apiKey) {
    throw new Error('The OpenAI API key is not configured in Apps Script Script Properties.');
  }

  const responsesUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.openAiResponsesUrl)
    ? APP_CONFIG.openAiResponsesUrl
    : 'https://api.openai.com/v1/responses';

  try {
    return executeOpenAIResponsesFetch_(responsesUrl, apiKey, scopedRequest, true);
  } catch (err) {
    if (err && err.isWebSearchFallbackEligible && Array.isArray(scopedRequest.tools) && scopedRequest.tools.length > 0) {
      Logger.log('OpenAI web_search tool unavailable for current tier/model (' + err.message + '). Retrying without web_search...');
      return executeOpenAIResponsesFetch_(responsesUrl, apiKey, scopedRequest, false);
    }
    throw err;
  }
}

/**
 * Executes a single fetch to OpenAI /v1/responses with an enforced max_output_tokens
 * limit matching the pre-flight atomic budget reservation, bounded timeoutSeconds,
 * and accurate usage logging.
 */
function executeOpenAIResponsesFetch_(responsesUrl, apiKey, request, includeTools) {
  const hasTools = Boolean(includeTools && Array.isArray(request.tools) && request.tools.length > 0);
  const maxOutputTokens = resolveOpenAiMaxOutputTokens_(request.maxOutputTokens);
  const timeoutSeconds = resolveOpenAiTimeoutSeconds_(request, hasTools, request.model);

  const payload = {
    model: request.model,
    input: request.input,
    max_output_tokens: maxOutputTokens
  };
  if (request.instructions) payload.instructions = request.instructions;
  if (hasTools) {
    payload.tools = request.tools;
  }
  if (request.text) payload.text = request.text;

  const reserveUsd = estimateOpenAiRequestReserveUsd_(
    request.model,
    request.input,
    request.instructions,
    maxOutputTokens,
    hasTools
  );

  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(request.campaignId, request.clientName, {
      reserveUsd: reserveUsd
    });
  }

  let serializedPayload = '';
  try {
    serializedPayload = JSON.stringify(payload);
  } catch (prepErr) {
    if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(request.campaignId, request.clientName, reservationId);
    }
    throw prepErr;
  }

  let response, status, rawText;
  try {
    response = UrlFetchApp.fetch(responsesUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: serializedPayload,
      muteHttpExceptions: true,
      timeoutSeconds: timeoutSeconds
    });
    status = response.getResponseCode();
    rawText = response.getContentText();
  } catch (netErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: request.campaignId,
        clientName: request.clientName,
        serviceName: 'OPENAI',
        operation: request.operation || 'OpenAIResponse',
        httpStatus: 500,
        inputUnits: 0,
        outputUnits: 0,
        status: 'ERROR',
        details: 'Timeout/Network (' + timeoutSeconds + 's limit): ' + netErr.toString(),
        modelName: request.model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(request.campaignId, request.clientName, reservationId);
    }
    throw new Error('OpenAI Network/Timeout Error (' + timeoutSeconds + 's limit): ' + netErr.toString());
  }

  if (status < 200 || status >= 300) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: request.campaignId,
        clientName: request.clientName,
        serviceName: 'OPENAI',
        operation: request.operation || 'OpenAIResponse',
        httpStatus: status,
        inputUnits: 0,
        outputUnits: 0,
        status: 'ERROR',
        details: rawText.slice(0, 300),
        modelName: request.model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(request.campaignId, request.clientName, reservationId);
    }

    const err = new Error(
      'OpenAI request failed with HTTP ' + status + ': ' + rawText.slice(0, 250)
    );
    const lowerErr = String(rawText || '').toLowerCase();
    if (includeTools && (status === 400 || status === 403) &&
        (lowerErr.indexOf('web_search') >= 0 || lowerErr.indexOf('tool') >= 0)) {
      err.isWebSearchFallbackEligible = true;
    }
    throw err;
  }

  let parsed;
  try {
    parsed = JSON.parse(rawText || '{}');
  } catch (parseErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: request.campaignId,
        clientName: request.clientName,
        serviceName: 'OPENAI',
        operation: request.operation || 'OpenAIResponse',
        httpStatus: status,
        inputUnits: 0,
        outputUnits: 0,
        status: 'PARSE_ERROR',
        details: 'Invalid JSON response from OpenAI: ' + String(rawText || '').slice(0, 300),
        modelName: request.model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(request.campaignId, request.clientName, reservationId);
    }
    throw new Error('OpenAI returned invalid JSON (HTTP ' + status + '): ' + parseErr.message);
  }

  // OpenAI /v1/responses returns input_tokens & output_tokens (fallback to prompt/completion_tokens)
  const usage = parsed.usage || {};
  const inputTokens = Number(
    usage.input_tokens !== undefined ? usage.input_tokens : (usage.prompt_tokens || 0)
  ) || 0;
  const outputTokens = Number(
    usage.output_tokens !== undefined ? usage.output_tokens : (usage.completion_tokens || 0)
  ) || 0;

  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: request.campaignId,
      clientName: request.clientName,
      serviceName: 'OPENAI',
      operation: request.operation || 'OpenAIResponse',
      httpStatus: status,
      inputUnits: inputTokens,
      outputUnits: outputTokens,
      status: 'SUCCESS',
      details: 'Input tokens: ' + inputTokens + ', Output tokens: ' + outputTokens,
      modelName: request.model,
      reservationId: reservationId
    });
  }

  return parsed;
}

/**
 * Guarded Chat Completions helper (/v1/chat/completions) with fail-closed ownership
 * verification, enforced max_completion_tokens bound matching pre-flight budget
 * reservation, bounded timeoutSeconds, and usage logging.
 */
function requestOpenAIChatCompletion_(options) {
  if (!options || !options.prompt) {
    throw new Error('OpenAI Chat Completion requires a prompt.');
  }

  // 0A. Fail-Closed Campaign / Client Ownership Verification
  const verifiedClientName = resolveVerifiedOpenAiClientName_(options);
  const scopedOptions = Object.assign({}, options, { clientName: verifiedClientName });

  // 0B. Fast Cap-Already-Reached Check (Scoped per Verified Client / Owner)
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(scopedOptions.campaignId, scopedOptions.clientName, { reserveBudget: false });
  }

  const apiKey = resolveValidOpenAiApiKey_(scopedOptions);
  if (!apiKey) {
    throw new Error('OPENAI_API_KEY is not configured in Project Settings (Script Properties).');
  }

  const model = scopedOptions.model || ((typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultOpenAiModel) ? APP_CONFIG.defaultOpenAiModel : 'gpt-4o');
  const chatUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.openAiChatCompletionsUrl)
    ? APP_CONFIG.openAiChatCompletionsUrl
    : 'https://api.openai.com/v1/chat/completions';

  const maxCompletionTokens = resolveOpenAiMaxOutputTokens_(scopedOptions.maxOutputTokens);
  const isReasoningModel = isOpenAiReasoningOrNoTempModel_(model);
  const timeoutSeconds = resolveOpenAiTimeoutSeconds_(scopedOptions, false, model);

  const payload = {
    model: model,
    messages: [{ role: 'user', content: scopedOptions.prompt }],
    max_completion_tokens: maxCompletionTokens
  };
  if (!isReasoningModel) {
    payload.temperature = scopedOptions.temperature !== undefined ? scopedOptions.temperature : 0.2;
  }
  if (scopedOptions.json) {
    payload.response_format = { type: 'json_object' };
  }

  const reserveUsd = estimateOpenAiRequestReserveUsd_(
    model,
    scopedOptions.prompt,
    '',
    maxCompletionTokens,
    false
  );

  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(scopedOptions.campaignId, scopedOptions.clientName, {
      reserveUsd: reserveUsd
    });
  }

  let serializedPayload = '';
  try {
    serializedPayload = JSON.stringify(payload);
  } catch (prepErr) {
    if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(scopedOptions.campaignId, scopedOptions.clientName, reservationId);
    }
    throw prepErr;
  }

  let res, statusCode, rawText;
  try {
    res = UrlFetchApp.fetch(chatUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: serializedPayload,
      muteHttpExceptions: true,
      timeoutSeconds: timeoutSeconds
    });
    statusCode = res.getResponseCode();
    rawText = res.getContentText();
  } catch (netErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: scopedOptions.campaignId,
        clientName: scopedOptions.clientName,
        serviceName: 'OPENAI',
        operation: scopedOptions.operation || 'OpenAIChatCompletion',
        httpStatus: 500,
        inputUnits: 0,
        outputUnits: 0,
        status: 'ERROR',
        details: 'Timeout/Network (' + timeoutSeconds + 's limit): ' + netErr.toString(),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(scopedOptions.campaignId, scopedOptions.clientName, reservationId);
    }
    throw new Error('OpenAI Network/Timeout Error (' + timeoutSeconds + 's limit): ' + netErr.toString());
  }

  if (statusCode < 200 || statusCode >= 300) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: scopedOptions.campaignId,
        clientName: scopedOptions.clientName,
        serviceName: 'OPENAI',
        operation: scopedOptions.operation || 'OpenAIChatCompletion',
        httpStatus: statusCode,
        inputUnits: 0,
        outputUnits: 0,
        status: 'ERROR',
        details: rawText.slice(0, 300),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(scopedOptions.campaignId, scopedOptions.clientName, reservationId);
    }
    throw new Error('OpenAI HTTP ' + statusCode + ': ' + rawText.slice(0, 250));
  }

  let parsed;
  try {
    parsed = JSON.parse(rawText || '{}');
  } catch (parseErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: scopedOptions.campaignId,
        clientName: scopedOptions.clientName,
        serviceName: 'OPENAI',
        operation: scopedOptions.operation || 'OpenAIChatCompletion',
        httpStatus: statusCode,
        inputUnits: 0,
        outputUnits: 0,
        status: 'PARSE_ERROR',
        details: 'Invalid JSON response from OpenAI: ' + String(rawText || '').slice(0, 300),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(scopedOptions.campaignId, scopedOptions.clientName, reservationId);
    }
    throw new Error('OpenAI returned invalid JSON (HTTP ' + statusCode + '): ' + parseErr.message);
  }

  const usage = parsed.usage || {};
  const inputTokens = Number(usage.prompt_tokens !== undefined ? usage.prompt_tokens : (usage.input_tokens || 0)) || 0;
  const outputTokens = Number(usage.completion_tokens !== undefined ? usage.completion_tokens : (usage.output_tokens || 0)) || 0;

  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: scopedOptions.campaignId,
      clientName: scopedOptions.clientName,
      serviceName: 'OPENAI',
      operation: scopedOptions.operation || 'OpenAIChatCompletion',
      httpStatus: statusCode,
      inputUnits: inputTokens,
      outputUnits: outputTokens,
      status: 'SUCCESS',
      details: 'Prompt tokens: ' + inputTokens + ', Completion tokens: ' + outputTokens,
      modelName: model,
      reservationId: reservationId
    });
  }

  return parsed;
}

/**
 * Resolves a valid OpenAI API key strictly scoped to the campaign's Client / Owner
 * from Apps Script Script Properties only (never UserProperties or sheet cells).
 * External clients require CLIENT_{NAME}_OPENAI_API_KEY (zero local fallback).
 */
function resolveValidOpenAiApiKey_(context) {
  const propName = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.openAiApiKeyProperty)
    ? APP_CONFIG.openAiApiKeyProperty
    : 'OPENAI_API_KEY';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      [propName, 'OPENAI_API_KEY'],
      {
        campaignId: context && context.campaignId ? context.campaignId : '',
        clientName: context && context.clientName ? context.clientName : ''
      },
      {
        serviceLabel: 'OpenAI',
        throwOnMissing: true,
        spreadsheet: context && context.spreadsheet ? context.spreadsheet : undefined
      }
    );
    return resolved.key || '';
  }

  // Standalone Script Properties-only fallback (fail-closed)
  const clientName = context && context.clientName ? String(context.clientName).trim() : '';
  if (!clientName) {
    throw new Error('Cannot resolve OpenAI API key: Client / Owner is unresolved.');
  }

  const normClient = clientName.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const isLocal = (normClient === 'GROWTHTARGET' || normClient === 'LOCAL' || normClient === 'AGENCY' || normClient === 'DEFAULT');
  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  if (!isLocal) {
    const prefix = 'CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_';
    const targetProp = prefix + propName;
    const normTargets = [
      targetProp.replace(/[^A-Z0-9]/g, ''),
      (prefix + 'OPENAI_API_KEY').replace(/[^A-Z0-9]/g, '')
    ];
    for (let k in scriptProps) {
      if (normTargets.indexOf(k.toUpperCase().replace(/[^A-Z0-9]/g, '')) >= 0 && isValidOpenAiKeyValue_(scriptProps[k])) {
        return String(scriptProps[k]).trim();
      }
    }
    throw new Error('Missing client credential "' + targetProp + '" in Project Settings > Script Properties.');
  }

  const normLocalTargets = [
    propName.toUpperCase().replace(/[^A-Z0-9]/g, ''),
    'OPENAIAPIKEY'
  ];
  for (let k in scriptProps) {
    if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
    if (normLocalTargets.indexOf(k.toUpperCase().replace(/[^A-Z0-9]/g, '')) >= 0 && isValidOpenAiKeyValue_(scriptProps[k])) {
      return String(scriptProps[k]).trim();
    }
  }

  return '';
}

function isValidOpenAiKeyValue_(val) {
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