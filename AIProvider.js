/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AI PROVIDER UNIVERSAL ROUTER (CLIENT-ISOLATED)
 * ============================================================================
 * File: AIProvider.gs / AIProvider.js
 *
 * Routes requests dynamically to Gemini (with Google Search Grounding)
 * or OpenAI (GPT-4o / 4.1) with structured JSON extraction, citation parsing,
 * fail-closed campaign/client ownership verification, strict Script Properties
 * key routing, and ApiTracker budget guardrails.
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
      null,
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
      if (options.json) {
        openAiPayload.text = { format: { type: 'json_object' } };
      }
      if (Number(options.maxOutputTokens) > 0) {
        openAiPayload.maxOutputTokens = Number(options.maxOutputTokens);
      }
      rawOpenAi = requestOpenAIResponse_(openAiPayload);
    } catch (e) {
      const errMsg = String(e && e.message ? e.message : e);
      // Never swallow budget cap aborts, ownership failures, missing client credentials, or auth errors
      if (errMsg.indexOf('RUNAWAY LOOP ABORTED') >= 0 ||
          errMsg.indexOf('Ownership mismatch') >= 0 ||
          errMsg.indexOf('Fail-closed') >= 0 ||
          errMsg.indexOf('Cannot resolve') >= 0 ||
          errMsg.indexOf('cannot be verified') >= 0 ||
          errMsg.indexOf('without a Client / Owner') >= 0 ||
          errMsg.indexOf('Missing client credential') >= 0 ||
          errMsg.indexOf('Missing local agency credential') >= 0 ||
          errMsg.indexOf('Strict client isolation') >= 0 ||
          errMsg.indexOf('not configured') >= 0 ||
          errMsg.indexOf('HTTP 401') >= 0) {
        throw e;
      }
      Logger.log('requestOpenAIResponse_ error, falling back to guarded Chat Completions: ' + errMsg);
    }
  }

  // Mode 2: Guarded fallback to Chat Completions via OpenAIProvider.js
  if (!rawOpenAi) {
    if (typeof requestOpenAIChatCompletion_ === 'function') {
      rawOpenAi = requestOpenAIChatCompletion_({
        campaignId: options.campaignId,
        clientName: options.clientName,
        operation: options.operation || 'OpenAIChatCompletion',
        model: model,
        prompt: options.prompt,
        json: options.json,
        temperature: options.temperature,
        maxOutputTokens: options.maxOutputTokens
      });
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
      const isReasoningModel = /^o\d/i.test(String(model || '').trim());

      const payload = {
        model: model,
        messages: [{ role: 'user', content: options.prompt }],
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
        reserveUsd = estimateOpenAiRequestReserveUsd_(model, options.prompt, '', maxCompletionTokens, false);
      } else if (typeof calculateApiCost_ === 'function') {
        const estIn = Math.ceil(String(options.prompt || '').length / 2) + 250;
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
          muteHttpExceptions: true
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
            details: netErr.toString(),
            modelName: model,
            reservationId: reservationId
          });
        } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
          releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
        }
        throw new Error('OpenAI Network Error: ' + netErr.toString());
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
      { serviceLabel: 'OpenAI', throwOnMissing: true }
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

  // 2. OpenAI Responses API output[].content[].annotations[] (url_citation)
  if (Array.isArray(raw.output)) {
    raw.output.forEach(function(out) {
      if (!out) return;
      if (Array.isArray(out.citations)) {
        out.citations.forEach(function(c) {
          if (c && c.url) urls.push(c.url);
        });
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
          if (contentItem && (contentItem.type === 'output_text' || contentItem.type === 'text') && typeof contentItem.text === 'string') {
            textParts.push(contentItem.text.trim());
          }
        });
      }
    });
    if (textParts.length > 0) return textParts.join('\n');
  }

  if (typeof raw === 'string') return raw.trim();

  return '';
}