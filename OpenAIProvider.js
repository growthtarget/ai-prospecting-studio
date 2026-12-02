/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * OPENAI AI PROVIDER (WITH USAGE TRACKING, BUDGET GUARDRAILS & CLIENT ISOLATION)
 * ============================================================================
 * File: OpenAIProvider.gs / OpenAIProvider.js
 *
 * Handles LLM calls to OpenAI Responses API & Chat Completions with
 * fail-closed campaign/client ownership verification, client-isolated budget
 * hard-cap checks, strict Script Properties key resolution, accurate token
 * extraction, and API usage logging.
 * ============================================================================
 */

/**
 * Helper: Verifies campaign/client ownership strictly (fail-closed) before budget or key access.
 */
function resolveVerifiedOpenAiClientName_(requestObj) {
  const req = requestObj || {};
  const verified = (typeof resolveCampaignClientName_ === 'function')
    ? resolveCampaignClientName_(req.campaignId || '', req.clientName || '', null, {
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

  // 0B. Pre-Flight Budget Hard Cap Check (Scoped per Verified Client / Owner)
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(scopedRequest.campaignId, scopedRequest.clientName);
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
      if (typeof checkApiBudgetGuardrails_ === 'function') {
        checkApiBudgetGuardrails_(scopedRequest.campaignId, scopedRequest.clientName);
      }
      return executeOpenAIResponsesFetch_(responsesUrl, apiKey, scopedRequest, false);
    }
    throw err;
  }
}

/**
 * Executes a single fetch to OpenAI /v1/responses and logs usage accurately.
 */
function executeOpenAIResponsesFetch_(responsesUrl, apiKey, request, includeTools) {
  const payload = {
    model: request.model,
    input: request.input
  };
  if (request.instructions) payload.instructions = request.instructions;
  if (includeTools && Array.isArray(request.tools) && request.tools.length > 0) {
    payload.tools = request.tools;
  }
  if (request.text) payload.text = request.text;

  let response, status, rawText;
  try {
    response = UrlFetchApp.fetch(responsesUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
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
        details: netErr.toString(),
        modelName: request.model
      });
    }
    throw new Error('OpenAI Network Error: ' + netErr.toString());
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
        modelName: request.model
      });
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

  const parsed = JSON.parse(rawText || '{}');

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
      modelName: request.model
    });
  }

  return parsed;
}

/**
 * Guarded Chat Completions helper (/v1/chat/completions) with fail-closed ownership
 * verification, ApiTracker budget checks, and usage logging.
 */
function requestOpenAIChatCompletion_(options) {
  if (!options || !options.prompt) {
    throw new Error('OpenAI Chat Completion requires a prompt.');
  }

  // 0A. Fail-Closed Campaign / Client Ownership Verification
  const verifiedClientName = resolveVerifiedOpenAiClientName_(options);
  const scopedOptions = Object.assign({}, options, { clientName: verifiedClientName });

  // 0B. Pre-Flight Budget Hard Cap Check (Scoped per Verified Client / Owner)
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(scopedOptions.campaignId, scopedOptions.clientName);
  }

  const apiKey = resolveValidOpenAiApiKey_(scopedOptions);
  if (!apiKey) {
    throw new Error('OPENAI_API_KEY is not configured in Project Settings (Script Properties).');
  }

  const model = scopedOptions.model || ((typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultOpenAiModel) ? APP_CONFIG.defaultOpenAiModel : 'gpt-4o');
  const chatUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.openAiChatCompletionsUrl)
    ? APP_CONFIG.openAiChatCompletionsUrl
    : 'https://api.openai.com/v1/chat/completions';

  const payload = {
    model: model,
    messages: [{ role: 'user', content: scopedOptions.prompt }],
    temperature: scopedOptions.temperature !== undefined ? scopedOptions.temperature : 0.2
  };
  if (scopedOptions.json) {
    payload.response_format = { type: 'json_object' };
  }

  let res, statusCode, rawText;
  try {
    res = UrlFetchApp.fetch(chatUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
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
        details: netErr.toString(),
        modelName: model
      });
    }
    throw new Error('OpenAI Network Error: ' + netErr.toString());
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
        modelName: model
      });
    }
    throw new Error('OpenAI HTTP ' + statusCode + ': ' + rawText.slice(0, 250));
  }

  const parsed = JSON.parse(rawText || '{}');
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
      modelName: model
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
        throwOnMissing: true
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