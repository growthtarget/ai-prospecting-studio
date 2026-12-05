/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AI PROVIDER UNIVERSAL ROUTER (CLIENT-ISOLATED)
 * ============================================================================
 * File: AIProvider.gs / AIProvider.js
 *
 * Routes requests dynamically to Gemini (with Google Search Grounding)
 * or OpenAI (/v1/responses & guarded Chat Completions) with structured JSON
 * extraction, citation parsing, fail-closed campaign/client ownership
 * verification, strict Script Properties key routing, fail-fast timeout/rate-limit
 * handling, and ApiTracker budget guardrails.
 * ============================================================================
 */

/**
 * Helper: Validates that an API key is a real secret and not a sheet status placeholder.
 */
function isValidAiRouterSecret_(val) {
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
 * Identifies OpenAI reasoning/no-temperature models (o-series & gpt-5 family
 * excluding gpt-5-chat*) so fallback Chat Completions omits temperature.
 */
function isAiRouterReasoningOrNoTempModel_(model) {
  if (typeof isOpenAiReasoningOrNoTempModel_ === 'function') {
    return isOpenAiReasoningOrNoTempModel_(model);
  }
  const m = String(model || '').trim();
  if (!m) return false;
  return /^(o\d|gpt-5)/i.test(m) && !/^gpt-5-chat/i.test(m);
}

/**
 * Computes bounded UrlFetchApp timeoutSeconds for the standalone fallback path.
 */
function resolveAiRouterTimeoutSeconds_(options, model) {
  const opts = options || {};
  const reqTimeout = Number(opts.timeoutSeconds);
  let baseSec = isAiRouterReasoningOrNoTempModel_(model) ? 60 : 45;

  if (isFinite(reqTimeout) && reqTimeout > 0) {
    baseSec = Math.max(15, Math.min(90, Math.floor(reqTimeout)));
  }

  if (opts.deadlineMs !== undefined && opts.deadlineMs !== null && isFinite(Number(opts.deadlineMs))) {
    const remainingMs = Number(opts.deadlineMs) - Date.now();
    if (remainingMs <= 8000) {
      throw new Error(
        'OpenAI request skipped: remaining batch time budget (' +
        Math.max(0, Math.ceil(remainingMs / 1000)) + 's) is too low.'
      );
    }
    baseSec = Math.min(baseSec, Math.max(8, Math.floor(remainingMs / 1000) - 2));
  }

  return Math.max(8, Math.floor(baseSec));
}

/**
 * Universal AI Caller
 * Verifies campaign/client ownership strictly (fail-closed) and dispatches
 * requests to Gemini or OpenAI.
 */
function callAI(options) {
  if (!options || !options.prompt) {
    throw new Error('callAI requires an options object with a prompt.');
  }

  const routedOptions = Object.assign({}, options);

  // Always verify ownership against the authoritative campaign record (even if clientName was supplied)
  if (typeof resolveCampaignClientName_ === 'function') {
    routedOptions.clientName = resolveCampaignClientName_(
      routedOptions.campaignId || '',
      routedOptions.clientName || '',
      routedOptions.spreadsheet || null,
      {
        throwOnUnresolved: true,
        throwOnMismatch: true
      }
    );
  } else if (!routedOptions.clientName || !String(routedOptions.clientName).trim()) {
    throw new Error(
      'Cannot route AI request: client ownership could not be verified (missing clientName and resolveCampaignClientName_).'
    );
  }

  const defaultProvider = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultAIProvider)
    ? APP_CONFIG.defaultAIProvider
    : 'GEMINI';

  const provider = String(routedOptions.provider || defaultProvider).toUpperCase();
  let response;

  if (provider === 'GEMINI') {
    if (typeof callGemini_ !== 'function') {
      throw new Error('callGemini_() is not loaded. Ensure GeminiProvider.gs is present.');
    }
    response = callGemini_(routedOptions);
  } else if (provider === 'OPENAI') {
    response = executeOpenAiRouting_(routedOptions);
  } else {
    throw new Error('Unsupported AI provider: ' + provider);
  }

  return {
    provider: provider,
    text: response.text || '',
    json: response.json || null,
    citations: response.citations || [],
    raw: response.raw || null
  };
}

/**
 * Executes OpenAI requests with dual-mode compatibility (Responses API & guarded Chat Completions)
 */
function executeOpenAiRouting_(options) {
  let rawOpenAi = null;
  const defaultOpenAiModel = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultOpenAiModel)
    ? APP_CONFIG.defaultOpenAiModel
    : 'gpt-4o';
  const model = options.model || defaultOpenAiModel;

  // Mode 1: Attempt via OpenAIProvider.js /v1/responses
  if (typeof requestOpenAIResponse_ === 'function') {
    try {
      const openAiPayload = {
        campaignId: options.campaignId,
        clientName: options.clientName,
        operation: options.operation || 'OpenAIResponse',
        model: model,
        input: options.prompt,
        tools: options.enableWebSearch !== false ? [{ type: 'web_search' }] : []
      };
      if (options.instructions) {
        openAiPayload.instructions = options.instructions;
      } else if (options.json && !/json/i.test(String(options.prompt || ''))) {
        openAiPayload.instructions = 'Return your response as a valid JSON object.';
      }
      if (options.json) {
        openAiPayload.text = { format: { type: 'json_object' } };
      }
      if (Number(options.maxOutputTokens) > 0) {
        openAiPayload.maxOutputTokens = Number(options.maxOutputTokens);
      }
      if (Number(options.timeoutSeconds) > 0) {
        openAiPayload.timeoutSeconds = Number(options.timeoutSeconds);
      }
      if (options.deadlineMs !== undefined && options.deadlineMs !== null) {
        openAiPayload.deadlineMs = options.deadlineMs;
      }
      if (options.spreadsheet) {
        openAiPayload.spreadsheet = options.spreadsheet;
      }
      rawOpenAi = requestOpenAIResponse_(openAiPayload);
    } catch (e) {
      const errMsg = String(e && e.message ? e.message : e);
      const errLow = errMsg.toLowerCase();
      // Never swallow budget cap aborts, ownership failures, missing client credentials,
      // auth/quota/rate-limit errors, or request timeouts into a second paid API call.
      if (errMsg.indexOf('RUNAWAY LOOP ABORTED') >= 0 ||
          errLow.indexOf('daily_spend_cap') >= 0 ||
          errLow.indexOf('insufficient_quota') >= 0 ||
          errLow.indexOf('remaining batch time budget') >= 0 ||
          errMsg.indexOf('Ownership mismatch') >= 0 ||
          errMsg.indexOf('Fail-closed') >= 0 ||
          errMsg.indexOf('Cannot resolve') >= 0 ||
          errMsg.indexOf('cannot be verified') >= 0 ||
          errMsg.indexOf('without a Client / Owner') >= 0 ||
          errMsg.indexOf('Missing client credential') >= 0 ||
          errMsg.indexOf('Missing local agency credential') >= 0 ||
          errMsg.indexOf('Strict client isolation') >= 0 ||
          errLow.indexOf('not configured') >= 0 ||
          errLow.indexOf('not found in project settings') >= 0 ||
          errMsg.indexOf('HTTP 401') >= 0 ||
          errMsg.indexOf('HTTP 403') >= 0 ||
          errMsg.indexOf('HTTP 429') >= 0 ||
          errLow.indexOf('network/timeout error') >= 0 ||
          errLow.indexOf('network error') >= 0 ||
          errLow.indexOf('timeout') >= 0) {
        throw e;
      }
      Logger.log('requestOpenAIResponse_ error, falling back to guarded Chat Completions: ' + errMsg);
    }
  }

  // Mode 2: Guarded fallback to Chat Completions via OpenAIProvider.js
  if (!rawOpenAi) {
    if (typeof requestOpenAIChatCompletion_ === 'function') {
      const chatPayload = {
        campaignId: options.campaignId,
        clientName: options.clientName,
        operation: options.operation || 'OpenAIChatCompletion',
        model: model,
        prompt: (options.json && !/json/i.test(String(options.prompt || '')))
          ? ('Return a valid JSON object.\n\n' + options.prompt)
          : options.prompt,
        json: options.json,
        temperature: options.temperature,
        maxOutputTokens: options.maxOutputTokens
      };
      if (Number(options.timeoutSeconds) > 0) {
        chatPayload.timeoutSeconds = Number(options.timeoutSeconds);
      }
      if (options.deadlineMs !== undefined && options.deadlineMs !== null) {
        chatPayload.deadlineMs = options.deadlineMs;
      }
      if (options.spreadsheet) {
        chatPayload.spreadsheet = options.spreadsheet;
      }
      rawOpenAi = requestOpenAIChatCompletion_(chatPayload);
    } else {
      // Standalone defensive fallback if OpenAIProvider.js helper is unavailable
      if (typeof checkApiBudgetGuardrails_ === 'function') {
        checkApiBudgetGuardrails_(options.campaignId, options.clientName, { reserveBudget: false });
      }

      const apiKey = resolveAiProviderOpenAiKey_(options);
      if (!apiKey) {
        throw new Error('OPENAI_API_KEY is not configured in Project Settings (Script Properties).');
      }

      const rawMaxOut = Number(options.maxOutputTokens);
      const maxCompletionTokens = (typeof resolveOpenAiMaxOutputTokens_ === 'function')
        ? resolveOpenAiMaxOutputTokens_(rawMaxOut)
        : ((isFinite(rawMaxOut) && rawMaxOut > 0) ? Math.max(256, Math.min(32768, Math.floor(rawMaxOut))) : 16384);
      const isReasoningModel = isAiRouterReasoningOrNoTempModel_(model);
      const timeoutSeconds = resolveAiRouterTimeoutSeconds_(options, model);
      const fallbackPrompt = (options.json && !/json/i.test(String(options.prompt || '')))
        ? ('Return a valid JSON object.\n\n' + options.prompt)
        : options.prompt;

      const payload = {
        model: model,
        messages: [{ role: 'user', content: fallbackPrompt }],
        max_completion_tokens: maxCompletionTokens
      };
      if (!isReasoningModel) {
        payload.temperature = options.temperature !== undefined ? options.temperature : 0.2;
      }
      if (options.json) {
        payload.response_format = { type: 'json_object' };
      }

      let reserveUsd = 0.30;
      if (typeof estimateOpenAiRequestReserveUsd_ === 'function') {
        reserveUsd = estimateOpenAiRequestReserveUsd_(model, fallbackPrompt, '', maxCompletionTokens, false);
      } else if (typeof calculateApiCost_ === 'function') {
        const estIn = Math.ceil(String(fallbackPrompt || '').length / 2) + 250;
        const computed = Number(calculateApiCost_(model, estIn, maxCompletionTokens, 'OPENAI')) || 0;
        if (computed > 0) reserveUsd = Number(Math.max(0.02, computed).toFixed(4));
      }

      let reservationId = '';
      if (typeof checkApiBudgetGuardrails_ === 'function') {
        reservationId = checkApiBudgetGuardrails_(options.campaignId, options.clientName, { reserveUsd: reserveUsd });
      }

      let serializedPayload = '';
      try {
        serializedPayload = JSON.stringify(payload);
      } catch (prepErr) {
        if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
          releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
        }
        throw prepErr;
      }

      let res, statusCode, rawText;
      try {
        res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
          method: 'post',
          contentType: 'application/json',
          headers: { 'Authorization': 'Bearer ' + apiKey },
          payload: serializedPayload,
          muteHttpExceptions: true,
          timeoutSeconds: timeoutSeconds
        });
        statusCode = res.getResponseCode();
        rawText = res.getContentText() || '{}';
      } catch (netErr) {
        if (typeof logApiUsage_ === 'function') {
          logApiUsage_({
            campaignId: options.campaignId,
            clientName: options.clientName,
            serviceName: 'OPENAI',
            operation: options.operation || 'OpenAIChatCompletion',
            httpStatus: 500,
            inputUnits: 0,
            outputUnits: 0,
            status: 'ERROR',
            details: 'Timeout/Network (' + timeoutSeconds + 's limit): ' + netErr.toString(),
            modelName: model,
            reservationId: reservationId
          });
        } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
          releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
        }
        throw new Error('OpenAI Network/Timeout Error (' + timeoutSeconds + 's limit): ' + netErr.toString());
      }

      if (statusCode < 200 || statusCode >= 300) {
        if (typeof logApiUsage_ === 'function') {
          logApiUsage_({
            campaignId: options.campaignId,
            clientName: options.clientName,
            serviceName: 'OPENAI',
            operation: options.operation || 'OpenAIChatCompletion',
            httpStatus: statusCode,
            inputUnits: 0,
            outputUnits: 0,
            status: 'ERROR',
            details: rawText.slice(0, 300),
            modelName: model,
            reservationId: reservationId
          });
        } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
          releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
        }
        throw new Error('OpenAI HTTP ' + statusCode + ': ' + rawText);
      }

      try {
        rawOpenAi = JSON.parse(rawText);
      } catch (parseErr) {
        if (typeof logApiUsage_ === 'function') {
          logApiUsage_({
            campaignId: options.campaignId,
            clientName: options.clientName,
            serviceName: 'OPENAI',
            operation: options.operation || 'OpenAIChatCompletion',
            httpStatus: statusCode,
            inputUnits: 0,
            outputUnits: 0,
            status: 'PARSE_ERROR',
            details: 'Invalid JSON response from OpenAI: ' + String(rawText || '').slice(0, 300),
            modelName: model,
            reservationId: reservationId
          });
        } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
          releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
        }
        throw new Error('OpenAI returned invalid JSON (HTTP ' + statusCode + '): ' + parseErr.message);
      }

      const usage = (rawOpenAi && rawOpenAi.usage) ? rawOpenAi.usage : {};
      const inputTokens = Number(usage.prompt_tokens !== undefined ? usage.prompt_tokens : (usage.input_tokens || 0)) || 0;
      const outputTokens = Number(usage.completion_tokens !== undefined ? usage.completion_tokens : (usage.output_tokens || 0)) || 0;
      if (typeof logApiUsage_ === 'function') {
        logApiUsage_({
          campaignId: options.campaignId,
          clientName: options.clientName,
          serviceName: 'OPENAI',
          operation: options.operation || 'OpenAIChatCompletion',
          httpStatus: statusCode,
          inputUnits: inputTokens,
          outputUnits: outputTokens,
          status: 'SUCCESS',
          details: 'Prompt tokens: ' + inputTokens + ', Completion tokens: ' + outputTokens,
          modelName: model,
          reservationId: reservationId
        });
      }
    }
  }

  const outputText = extractRawTextFromOpenAi_(rawOpenAi);
  const parsedJson = parsePersonaMapperResponse_(rawOpenAi);
  const citations = collectPersonaMapperUrls_(rawOpenAi);

  return {
    text: outputText || (parsedJson ? JSON.stringify(parsedJson) : ''),
    json: parsedJson,
    citations: citations,
    raw: rawOpenAi
  };
}

/**
 * Resolves valid OpenAI API key strictly scoped to campaign/client from Script Properties only.
 * Never reads UserProperties and never falls back to Growth Target on unresolved ownership.
 */
function resolveAiProviderOpenAiKey_(options) {
  if (typeof resolveValidOpenAiApiKey_ === 'function') {
    return resolveValidOpenAiApiKey_(options || {});
  }
  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      ['OPENAI_API_KEY'],
      options || {},
      {
        serviceLabel: 'OpenAI',
        throwOnMissing: true,
        spreadsheet: options && options.spreadsheet ? options.spreadsheet : undefined
      }
    );
    return resolved.key || '';
  }

  // Standalone Script Properties-only fallback (fail-closed)
  const clientName = options && options.clientName ? String(options.clientName).trim() : '';
  if (!clientName) {
    throw new Error('Cannot resolve OpenAI API key: Client / Owner is unresolved.');
  }

  const normClient = clientName.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const isLocal = (normClient === 'GROWTHTARGET' || normClient === 'LOCAL' || normClient === 'AGENCY' || normClient === 'DEFAULT');
  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  if (!isLocal) {
    const prefix = 'CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_';
    const targetProp = prefix + 'OPENAI_API_KEY';
    const normTarget = targetProp.replace(/[^A-Z0-9]/g, '');
    for (let k in scriptProps) {
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isValidAiRouterSecret_(scriptProps[k])) {
        return String(scriptProps[k]).trim();
      }
    }
    throw new Error('Missing client credential "' + targetProp + '" in Project Settings > Script Properties.');
  }

  for (let k in scriptProps) {
    if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
    if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === 'OPENAIAPIKEY' && isValidAiRouterSecret_(scriptProps[k])) {
      return String(scriptProps[k]).trim();
    }
  }
  return '';
}

/**
 * Extracts and parses JSON safely from OpenAI response structures
 */
function parsePersonaMapperResponse_(raw) {
  if (!raw) return null;

  let text = extractRawTextFromOpenAi_(raw);
  if (!text) return null;

  const fenceMatch = text.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fenceMatch && fenceMatch[1]) {
    text = fenceMatch[1].trim();
  }

  try {
    return JSON.parse(text);
  } catch (err) {
    const firstBrace = text.indexOf('{');
    const lastBrace = text.lastIndexOf('}');
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      try {
        return JSON.parse(text.slice(firstBrace, lastBrace + 1));
      } catch (nestedErr) {
        Logger.log('Could not parse extracted JSON object: ' + nestedErr.message);
      }
    }
    const firstBracket = text.indexOf('[');
    const lastBracket = text.lastIndexOf(']');
    if (firstBracket >= 0 && lastBracket > firstBracket) {
      try {
        return JSON.parse(text.slice(firstBracket, lastBracket + 1));
      } catch (arrErr) {
        Logger.log('Could not parse extracted JSON array: ' + arrErr.message);
      }
    }
    Logger.log('OpenAI response was not valid JSON: ' + text.slice(0, 200));
    return null;
  }
}

/**
 * Collects citations and web search grounding URLs from OpenAI response payloads
 */
function collectPersonaMapperUrls_(raw) {
  if (!raw) return [];
  const urls = [];

  // 1. Standard top-level citation arrays
  if (Array.isArray(raw.citations)) {
    raw.citations.forEach(function(c) {
      if (typeof c === 'string' && /^https?:\/\//i.test(c)) urls.push(c);
      else if (c && c.url) urls.push(c.url);
      else if (c && c.uri) urls.push(c.uri);
    });
  }

  // 2. OpenAI Responses API output[].content[].annotations[] (url_citation) & web_search_call sources
  if (Array.isArray(raw.output)) {
    raw.output.forEach(function(out) {
      if (!out) return;
      if (Array.isArray(out.citations)) {
        out.citations.forEach(function(c) {
          if (c && c.url) urls.push(c.url);
        });
      }
      if (out.type === 'web_search_call' && out.action) {
        if (typeof out.action.url === 'string' && /^https?:\/\//i.test(out.action.url)) {
          urls.push(out.action.url);
        }
        if (Array.isArray(out.action.sources)) {
          out.action.sources.forEach(function(src) {
            if (typeof src === 'string' && /^https?:\/\//i.test(src)) urls.push(src);
            else if (src && typeof src.url === 'string' && /^https?:\/\//i.test(src.url)) urls.push(src.url);
          });
        }
      }
      if (Array.isArray(out.content)) {
        out.content.forEach(function(contentItem) {
          if (!contentItem || !Array.isArray(contentItem.annotations)) return;
          contentItem.annotations.forEach(function(annotation) {
            if (!annotation || annotation.type !== 'url_citation') return;
            const citation = annotation.url_citation || annotation;
            if (citation && citation.url) urls.push(citation.url);
          });
        });
      }
    });
  }

  // 3. Fallback scan of extracted text for URLs
  if (urls.length === 0) {
    const text = extractRawTextFromOpenAi_(raw);
    const matches = text.match(/https?:\/\/[^\s"'<>)\]]+/g) || [];
    matches.forEach(function(u) {
      urls.push(u.replace(/[.,;]+$/, ''));
    });
  }

  return Array.from(new Set(urls.filter(Boolean)));
}

/**
 * Helper to extract raw text content from Chat Completions or Responses API payloads
 */
function extractRawTextFromOpenAi_(raw) {
  if (!raw) return '';

  // Chat Completions format
  if (raw.choices && raw.choices[0] && raw.choices[0].message && raw.choices[0].message.content) {
    return String(raw.choices[0].message.content).trim();
  }

  // Responses API SDK convenience field
  if (typeof raw.output_text === 'string' && raw.output_text.trim()) {
    return raw.output_text.trim();
  }

  // Raw HTTP Responses API output[] array (skips web_search_call items, reads message content[])
  if (Array.isArray(raw.output)) {
    const textParts = [];
    raw.output.forEach(function(item) {
      if (!item) return;
      if (typeof item.text === 'string' && item.text.trim()) {
        textParts.push(item.text.trim());
        return;
      }
      if (typeof item.content === 'string' && item.content.trim()) {
        textParts.push(item.content.trim());
        return;
      }
      if (item.type === 'message' && Array.isArray(item.content)) {
        item.content.forEach(function(contentItem) {
          if (!contentItem) return;
          if ((contentItem.type === 'output_text' || contentItem.type === 'text')) {
            if (typeof contentItem.text === 'string' && contentItem.text.trim()) {
              textParts.push(contentItem.text.trim());
            } else if (contentItem.text && typeof contentItem.text.value === 'string' && contentItem.text.value.trim()) {
              textParts.push(contentItem.text.value.trim());
            }
          }
        });
      }
    });
    if (textParts.length > 0) return textParts.join('\n');
  }

  if (typeof raw === 'string') return raw.trim();

  return '';
}