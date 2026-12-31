/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * GOOGLE GEMINI AI PROVIDER (WITH GOOGLE SEARCH GROUNDING & CLIENT ISOLATION)
 * ============================================================================
 * File: GeminiProvider.gs / GeminiProvider.js
 *
 * Connects directly to Google Generative Language API (v1beta)
 * with real-time Google Search Grounding, Gemini 4 + Gemini 3 compatibility,
 * free-tier/unpaid fallback safety, cost-aware downward model cascading
 * (3.8-flash -> 3.6-flash -> 3.5-flash-lite; Gemini 4 -> 4-hydrogen -> 3.8-flash...),
 * fail-fast HTTP 402 billing detection, bounded UrlFetchApp timeouts, explicit
 * Execution Logs fallback attribution, thinkingConfig management, resilient JSON
 * parsing, fail-closed ownership verification, strict Script Properties key
 * resolution, per-call pre-flight budget reservation, and ApiTracker logging.
 * ============================================================================
 */

const GEMINI_DEFAULT_TIMEOUT_SECONDS_ = 55;
const GEMINI_GROUNDING_TIMEOUT_SECONDS_ = 60;
const GEMINI_MAX_ELAPSED_MS_ = 220000; // Stop gracefully before Apps Script's 360s hard limit

function redactGeminiSecrets_(text) {
  return String(text || '')
    .replace(/([?&](?:key|api_key|api)=)[^&\s"'<>]+/gi, '$1[REDACTED]')
    .replace(/\bAIza[0-9A-Za-z_-]{20,}\b/g, '[REDACTED_KEY]')
    .replace(/\bAQ\.[0-9A-Za-z._-]{20,}\b/g, '[REDACTED_KEY]');
}

function buildGeminiBillingBlockCacheKey_(clientName, apiKey) {
  const keySuffix = String(apiKey || '').trim().slice(-6);
  if (!keySuffix) return '';
  let clientKey = '';
  if (typeof normalizeTrackerClientKey_ === 'function') {
    clientKey = normalizeTrackerClientKey_(clientName);
  } else {
    const norm = String(clientName || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    clientKey = (norm === 'GROWTHTARGET' || norm === 'LOCAL' || norm === 'AGENCY' || norm === 'DEFAULT')
      ? 'GROWTHTARGET'
      : norm;
  }
  return 'GEMINI_BILLING_402_' + (clientKey || 'UNRESOLVED').slice(0, 60) + '_' + keySuffix;
}

function resolveGeminiTimeoutSeconds_(options, enableGroundingTool, startTimeMs) {
  const opts = options || {};
  let baseSec = enableGroundingTool ? GEMINI_GROUNDING_TIMEOUT_SECONDS_ : GEMINI_DEFAULT_TIMEOUT_SECONDS_;
  if (opts.timeoutSeconds !== undefined && isFinite(Number(opts.timeoutSeconds)) && Number(opts.timeoutSeconds) > 0) {
    baseSec = Math.max(10, Math.min(90, Math.floor(Number(opts.timeoutSeconds))));
  }

  const hardDeadlineMs = (opts.deadlineMs && isFinite(Number(opts.deadlineMs)))
    ? Math.min(Number(opts.deadlineMs), startTimeMs + GEMINI_MAX_ELAPSED_MS_)
    : (startTimeMs + GEMINI_MAX_ELAPSED_MS_);

  const remainingMs = hardDeadlineMs - Date.now();
  if (remainingMs <= 8000) {
    throw new Error(
      'Gemini request skipped: remaining batch time budget (' +
      Math.max(0, Math.ceil(remainingMs / 1000)) + 's) is too low.'
    );
  }
  const remainingSec = Math.max(8, Math.floor(remainingMs / 1000) - 2);
  return Math.max(8, Math.min(baseSec, remainingSec));
}

function logGeminiExecutionFallback_(ss, campaignId, clientName, primaryModel, finalModel, fallbackSteps, isFinalFailure) {
  if (!fallbackSteps || !fallbackSteps.length) return;
  try {
    const spreadsheet = ss || ((typeof getMasterSpreadsheet_ === 'function')
      ? getMasterSpreadsheet_()
      : ((typeof getStudioSpreadsheet_ === 'function')
        ? getStudioSpreadsheet_()
        : (SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive())));
    if (!spreadsheet) return;

    const targetLabel = isFinalFailure
      ? (primaryModel + ' (All Fallbacks Failed)')
      : (primaryModel + ' -> ' + finalModel);
    const statusLabel = isFinalFailure ? 'ERROR' : 'WARN';
    const details = '[' + (clientName || 'Unresolved') + '] ' +
      (isFinalFailure ? 'All Gemini models failed: ' : 'Model cascade succeeded on ' + finalModel + ' after: ') +
      fallbackSteps.join(' | ');

    if (typeof appendExecutionLogRow_ === 'function') {
      appendExecutionLogRow_(spreadsheet, campaignId || 'CMP-DEFAULT', 'AI_MODEL_FALLBACK', targetLabel, statusLabel, details);
    }
  } catch (e) {
    Logger.log('Gemini fallback Execution Logs notice: ' + e.message);
  }
}

function callGemini_(options) {
  if (!options || !options.prompt) {
    throw new Error('callGemini_ requires an options object with a prompt.');
  }

  const startTimeMs = Date.now();

  // 0A. Fail-Closed Campaign / Client Ownership Verification
  const verifiedClientName = (typeof resolveCampaignClientName_ === 'function')
    ? resolveCampaignClientName_(options.campaignId || '', options.clientName || '', options.spreadsheet || null, {
        throwOnUnresolved: true,
        throwOnMismatch: true
      })
    : String(options.clientName || '').trim();

  if (!verifiedClientName) {
    throw new Error(
      'Cannot execute Gemini request: Campaign / Client ownership could not be verified. ' +
      '(Fail-closed security guard — local Growth Target credentials are never used as fallback.)'
    );
  }

  const scopedOptions = Object.assign({}, options, {
    clientName: verifiedClientName,
    _startTimeMs: startTimeMs
  });

  // 0B. Fast Cap-Already-Reached Check (Scoped per Verified Client / Owner; per-request reserve is enforced inside executeGeminiFetch_)
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(scopedOptions.campaignId, scopedOptions.clientName, { reserveBudget: false });
  }

  // 1. Strict Client-Scoped API Key Resolution (Script Properties only, zero fallback)
  const apiKey = resolveValidGeminiApiKey_(scopedOptions);
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is missing. Add a valid key under Project Settings > Script Properties.');
  }

  // 2. Respect Configured Model (Including Gemini 4 & Future Models) + Cost-Safe Cascade
  const defaultModel = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.defaultGeminiModel)
    ? String(APP_CONFIG.defaultGeminiModel).trim()
    : 'gemini-3.8-flash';

  let primaryModel = String(scopedOptions.model || defaultModel).trim();
  const retiredLegacyModels = {
    'gemini-1.5-flash': true,
    'gemini-1.5-pro': true,
    'gemini-1.0-pro': true,
    'gemini-3-pro-preview': true
  };
  if (!primaryModel || retiredLegacyModels[primaryModel.toLowerCase()]) {
    primaryModel = defaultModel;
  }

  const candidateModels = buildGeminiCandidateModels_(primaryModel, defaultModel);

  // 3. Check GOOGLE_SEARCH_GROUNDING setting & recent grounding quota skip cache (keyed by API key suffix)
  const groundingAllowedByConfig = isGeminiSearchGroundingEnabled_(scopedOptions);
  const groundingSkipKey = 'GEMINI_GROUNDING_SKIP_' + apiKey.slice(-6);
  const wantGrounding = (scopedOptions.enableWebSearch !== false) && groundingAllowedByConfig && !isCacheFlagSet_(groundingSkipKey);

  let responseData = null;
  let lastError = null;
  const fallbackSteps = [];

  for (let i = 0; i < candidateModels.length; i++) {
    const activeModel = candidateModels[i];

    if (Date.now() - startTimeMs > GEMINI_MAX_ELAPSED_MS_) {
      logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
      throw new Error('Gemini request aborted safely before Apps Script timeout. Last error: ' + (lastError ? lastError.message : 'Timeout risk'));
    }

    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(activeModel) + ':generateContent';

    // Allow grounding on fallback models too unless a confirmed Search tier/quota block was cached
    const tryGrounded = wantGrounding && !isCacheFlagSet_(groundingSkipKey);

    if (tryGrounded) {
      try {
        responseData = executeGeminiFetch_(url, activeModel, scopedOptions, true, true, apiKey);
        break;
      } catch (groundingErr) {
        lastError = groundingErr;

        if (groundingErr && (groundingErr.isApiKeyInvalid || groundingErr.isBillingCreditsExhausted)) {
          logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
          throw groundingErr;
        }

        // Case A: Confirmed Search Grounding tier/quota/tool rejection -> cache skip & retry ungrounded
        if (groundingErr && groundingErr.isGroundingFallbackEligible && groundingErr.isQuotaOrTierBlock) {
          const skipSeconds = groundingErr.skipCacheSeconds || 300;
          Logger.log('Gemini Search Grounding tier/quota unavailable (' + groundingErr.message + '). Skipping grounding for ' + skipSeconds + 's and retrying ungrounded...');
          setCacheFlag_(groundingSkipKey, skipSeconds);

          if (Date.now() - startTimeMs > GEMINI_MAX_ELAPSED_MS_) {
            logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
            throw groundingErr;
          }

          try {
            responseData = executeGeminiFetch_(url, activeModel, scopedOptions, false, true, apiKey);
            break;
          } catch (ungroundedErr) {
            lastError = ungroundedErr;
            if (ungroundedErr && (ungroundedErr.isApiKeyInvalid || ungroundedErr.isBillingCreditsExhausted)) {
              logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
              throw ungroundedErr;
            }
            if (ungroundedErr && ungroundedErr.isModelFallbackEligible && i < candidateModels.length - 1) {
              const reasonSnippet = String(ungroundedErr.message || '').replace(/\s+/g, ' ').slice(0, 100);
              fallbackSteps.push(activeModel + ' (' + reasonSnippet + ')');
              Logger.log('Model ' + activeModel + ' overloaded/unavailable (' + ungroundedErr.message + '). Falling back to next Gemini model...');
              Utilities.sleep(1000);
              continue;
            }
            logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
            throw ungroundedErr;
          }
        }

        // Case B: Transient overload / RPM 429 / model unavailable -> keep grounding ON and try next model
        if (groundingErr && groundingErr.isModelFallbackEligible && i < candidateModels.length - 1) {
          const reasonSnippet = String(groundingErr.message || '').replace(/\s+/g, ' ').slice(0, 100);
          fallbackSteps.push(activeModel + ' (' + reasonSnippet + ')');
          Logger.log('Model ' + activeModel + ' transient error (' + groundingErr.message + '). Retrying next Gemini model WITH Search Grounding...');
          Utilities.sleep(1200);
          continue;
        }

        // Case C: Final model still hit a fallback-eligible error (e.g., ambiguous 429) -> one ungrounded rescue attempt without poisoning cache
        if (groundingErr && groundingErr.isGroundingFallbackEligible && i === candidateModels.length - 1) {
          Logger.log('Final grounded attempt failed (' + groundingErr.message + '). Trying ungrounded rescue without disabling future grounding...');
          responseData = executeGeminiFetch_(url, activeModel, scopedOptions, false, true, apiKey);
          break;
        }

        logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
        throw groundingErr;
      }
    } else {
      try {
        responseData = executeGeminiFetch_(url, activeModel, scopedOptions, false, true, apiKey);
        break;
      } catch (err) {
        lastError = err;
        if (err && (err.isApiKeyInvalid || err.isBillingCreditsExhausted)) {
          logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
          throw err;
        }
        if (err && err.isModelFallbackEligible && i < candidateModels.length - 1) {
          const reasonSnippet = String(err.message || '').replace(/\s+/g, ' ').slice(0, 100);
          fallbackSteps.push(activeModel + ' (' + reasonSnippet + ')');
          Logger.log('Model ' + activeModel + ' unavailable (' + err.message + '). Falling back to next Gemini model...');
          Utilities.sleep(1000);
          continue;
        }
        logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
        throw err;
      }
    }
  }

  if (!responseData || !responseData.body) {
    logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, '', fallbackSteps, true);
    throw lastError || new Error('Gemini returned no response.');
  }

  const finalModelUsed = responseData.model || primaryModel;
  if (fallbackSteps.length > 0 && finalModelUsed !== primaryModel) {
    logGeminiExecutionFallback_(scopedOptions.spreadsheet, scopedOptions.campaignId, verifiedClientName, primaryModel, finalModelUsed, fallbackSteps, false);
  }

  const body = responseData.body;
  const candidate = body.candidates && body.candidates[0];
  if (!candidate || !candidate.content || !candidate.content.parts) {
    const finishInfo = candidate && candidate.finishReason ? ' (finishReason: ' + candidate.finishReason + ')' : '';
    throw new Error('Gemini returned an empty response' + finishInfo + '.');
  }

  if (candidate.finishReason && candidate.finishReason !== 'STOP') {
    Logger.log('Gemini finishReason on ' + finalModelUsed + ': ' + candidate.finishReason);
  }

  // Filter out internal thinking parts (part.thought === true) so JSON extraction stays clean
  const nonThoughtParts = candidate.content.parts.filter(function(p) {
    return p && !p.thought && typeof p.text === 'string';
  });
  const partsToUse = nonThoughtParts.length > 0 ? nonThoughtParts : candidate.content.parts;

  const textOutput = partsToUse.map(function(p) {
    return p.text || '';
  }).join('').trim();

  // 5. Extract Grounding Citations
  const citations = [];
  if (candidate.groundingMetadata) {
    const chunks = candidate.groundingMetadata.groundingChunks || [];
    chunks.forEach(function(chunk) {
      if (chunk.web && chunk.web.uri) {
        citations.push(chunk.web.uri);
      }
    });
    const webSearchQueries = candidate.groundingMetadata.webSearchQueries || [];
    if (webSearchQueries.length > 0) {
      Logger.log('Gemini Search Grounding Queries (' + webSearchQueries.length + '): ' + webSearchQueries.join(' | '));
    }
  }

  // 6. Resilient JSON Parsing (Handles objects, arrays, markdown fences, and prose)
  let parsedJson = null;
  if (scopedOptions.json) {
    parsedJson = parseGeminiJsonOutput_(textOutput);
    if (!parsedJson) {
      Logger.log('Gemini JSON parse failed. Raw output preview: ' + textOutput.slice(0, 500));
    }
  }

  return {
    text: textOutput,
    json: parsedJson,
    citations: Array.from(new Set(citations)),
    usedSearchGrounding: Boolean(responseData.usedGrounding),
    modelUsed: finalModelUsed,
    raw: body
  };
}

/**
 * Builds a cost-aware Gemini model cascade list honoring the configured primary model.
 * - Cascades downward in cost (3.8-flash -> 3.6-flash -> 3.5-flash-lite -> 4-hydrogen).
 * - When starting on 3.6-flash, falls back to 3.5-flash-lite before 3.8-flash / 4-hydrogen.
 * - Never auto-upgrades a budget -lite model into Gemini 4 models.
 */
function buildGeminiCandidateModels_(primaryModel, defaultModel) {
  const cleanPrimary = String(primaryModel || defaultModel || 'gemini-3.8-flash').trim();
  const lowerPrimary = cleanPrimary.toLowerCase();

  let fallbacks;
  if (lowerPrimary.indexOf('lite') >= 0) {
    fallbacks = [cleanPrimary, 'gemini-3.5-flash-lite', 'gemini-3.6-flash', 'gemini-3.8-flash'];
  } else if (/^gemini-(?:[4-9]|\d{2,}|helium)(?:[-.]|$)/.test(lowerPrimary)) {
    fallbacks = [cleanPrimary, 'gemini-4-hydrogen', 'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite'];
  } else if (lowerPrimary.indexOf('gemini-3.6') === 0) {
    fallbacks = [cleanPrimary, 'gemini-3.5-flash-lite', 'gemini-3.8-flash', 'gemini-4-hydrogen'];
  } else {
    fallbacks = [cleanPrimary, 'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gemini-4-hydrogen'];
  }

  return fallbacks.filter(function(m, idx, arr) {
    return Boolean(m) && arr.indexOf(m) === idx;
  });
}

/**
 * Builds model-appropriate generationConfig for Gemini 4+, Gemini 3, and legacy models.
 * - Omits temperature on Gemini 4+ per Google migration guidelines.
 * - Raises maxOutputTokens to 32K/64K so thinking tokens do not truncate JSON.
 * - Configures low-latency thinkingLevel (never sends 'minimal' to Gemini 4 or 3.8-flash).
 */
function buildGeminiGenerationConfig_(model, options, enableGroundingTool, allowThinkingConfig) {
  const lowerModel = String(model || '').trim().toLowerCase();
  const isGeminiHelium = /^gemini-helium(?:[-.]|$)/.test(lowerModel);
  const isGemini4Plus = isGeminiHelium || /^gemini-(?:[4-9]|\d{2,})(?:[-.]|$)/.test(lowerModel);
  const isGemini3 = /^gemini-3(?:[-.]|$)/.test(lowerModel);
  const isGemini25 = /^gemini-2\.5(?:[-.]|$)/.test(lowerModel);
  const isLite = lowerModel.indexOf('lite') >= 0;

  let defaultMaxTokens = 65536;
  if (lowerModel.indexOf('gemini-4-carbon') === 0 || lowerModel.indexOf('gemini-4-argon') === 0) {
    defaultMaxTokens = 32768;
  } else if (/^gemini-(?:1|2\.0)(?:[-.]|$)/.test(lowerModel)) {
    defaultMaxTokens = 8192;
  }

  const generationConfig = {
    maxOutputTokens: (options && options.maxOutputTokens) ? Number(options.maxOutputTokens) : defaultMaxTokens
  };

  if (!isGemini4Plus) {
    generationConfig.temperature = (options && options.temperature !== undefined) ? options.temperature : 0.2;
  }

  if (allowThinkingConfig) {
    const requestedLevel = (options && options.thinkingLevel)
      ? String(options.thinkingLevel).trim().toLowerCase()
      : '';

    if (isGemini4Plus) {
      generationConfig.thinkingConfig = {
        thinkingLevel: requestedLevel
          ? ((requestedLevel === 'minimal' && !isGeminiHelium) ? 'low' : requestedLevel)
          : 'low'
      };
    } else if (isGemini3 && !isLite) {
      generationConfig.thinkingConfig = {
        thinkingLevel: (requestedLevel && requestedLevel !== 'minimal') ? requestedLevel : 'low'
      };
    } else if (isGemini3 && isLite && requestedLevel) {
      generationConfig.thinkingConfig = {
        thinkingLevel: requestedLevel
      };
    } else if (isGemini25 && lowerModel.indexOf('pro') < 0) {
      generationConfig.thinkingConfig = { thinkingBudget: 0 };
    }
  }

  if (!enableGroundingTool && options && options.json) {
    generationConfig.responseMimeType = 'application/json';
  }

  return generationConfig;
}

/**
 * Estimates a conservative upper-bound USD reserve for a single Gemini HTTP request
 * based on prompt length (~2 chars/token), Search Grounding input + query fee buffer,
 * maxOutputTokens, and model rates.
 */
function estimateGeminiRequestReserveUsd_(model, promptText, generationConfig, enableGroundingTool) {
  const maxOut = (generationConfig && Number(generationConfig.maxOutputTokens) > 0)
    ? Number(generationConfig.maxOutputTokens)
    : 65536;
  const promptChars = String(promptText || '').length;
  const estInputTokens = Math.ceil(promptChars / 2) + (enableGroundingTool ? 20000 : 500);
  const estGroundingQueries = enableGroundingTool ? 5 : 0;

  if (typeof calculateApiCost_ === 'function') {
    const worstCaseUsd = Number(calculateApiCost_(model, estInputTokens, maxOut, 'GEMINI', {
      groundingQueries: estGroundingQueries
    })) || 0;
    if (worstCaseUsd > 0) {
      return Number(Math.max(0.02, worstCaseUsd).toFixed(4));
    }
  }
  return enableGroundingTool ? 0.37 : 0.30;
}

/**
 * Performs a single Gemini HTTP request with bounded timeoutSeconds, per-call atomic
 * budget reservation, and logs tokens/thinking/grounding query fees/errors to ApiTracker.
 */
function executeGeminiFetch_(url, model, options, enableGroundingTool, allowThinkingConfig, apiKey) {
  let promptText = String(options.prompt || '');

  if (enableGroundingTool && options.json) {
    promptText += '\n\nIMPORTANT: Use Google Search grounding to verify real, current facts and official URLs before answering. Do NOT guess or fabricate profile URLs. Output ONLY raw valid JSON matching the requested schema. Do not wrap in markdown code fences or add extra commentary.';
  } else if (!enableGroundingTool && options.enableWebSearch !== false) {
    promptText += '\n\n[UNGROUNDED MODE NOTICE: Live web search is unavailable on this request. Do NOT return an empty list or refuse solely because live search is unavailable—use verified knowledge for established organizations where applicable. CRITICAL ACCURACY RULE: Never invent, guess, or construct URLs, LinkedIn profile slugs, search-result links, or unverified executive names. If an exact profile URL or person name is uncertain, leave that URL blank ("") or omit the unverified person rather than guessing.]';
  }

  const resolvedKey = String(apiKey || '').trim() || resolveValidGeminiApiKey_(options);
  const cleanUrl = String(url || '').split('?')[0];
  const generationConfig = buildGeminiGenerationConfig_(model, options, enableGroundingTool, allowThinkingConfig);
  const timeoutSeconds = resolveGeminiTimeoutSeconds_(options, enableGroundingTool, options._startTimeMs || Date.now());

  const payload = {
    contents: [
      {
        parts: [{ text: promptText }]
      }
    ],
    generationConfig: generationConfig
  };

  if (enableGroundingTool) {
    payload.tools = [{ google_search: {} }];
  }

  const reserveUsd = estimateGeminiRequestReserveUsd_(model, promptText, generationConfig, enableGroundingTool);
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(options.campaignId, options.clientName, {
      reserveUsd: reserveUsd
    });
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

  let response, statusCode, rawText;
  try {
    response = UrlFetchApp.fetch(cleanUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'x-goog-api-key': resolvedKey
      },
      payload: serializedPayload,
      timeoutSeconds: timeoutSeconds,
      muteHttpExceptions: true
    });
    statusCode = response.getResponseCode();
    rawText = response.getContentText();
  } catch (netErr) {
    const safeNetMsg = redactGeminiSecrets_(netErr.toString());
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: options.campaignId,
        clientName: options.clientName,
        serviceName: 'GEMINI',
        operation: options.operation || 'CompanyDiscovery',
        httpStatus: 500,
        inputUnits: 0,
        outputUnits: 0,
        status: 'ERROR',
        details: 'Model: ' + model + ' | Timeout/Network (' + timeoutSeconds + 's limit): ' + safeNetMsg.slice(0, 500),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
    }
    const netError = new Error('Gemini Network/Timeout Error (' + model + '): ' + safeNetMsg);
    netError.isModelFallbackEligible = true;
    throw netError;
  }

  if (statusCode < 200 || statusCode >= 300) {
    const safeRawErr = redactGeminiSecrets_(rawText);
    const lowerErr = String(safeRawErr || '').toLowerCase();
    const isBilling402 = (
      statusCode === 402 ||
      lowerErr.indexOf('prepayment credits are depleted') >= 0 ||
      lowerErr.indexOf('billing_not_active') >= 0
    );

    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: options.campaignId,
        clientName: options.clientName,
        serviceName: 'GEMINI',
        operation: options.operation || 'CompanyDiscovery',
        httpStatus: statusCode,
        inputUnits: 0,
        outputUnits: 0,
        status: isBilling402 ? 'OUT_OF_CREDITS' : 'ERROR',
        details: (enableGroundingTool ? '[Grounded Attempt] ' : '[Standard JSON] ') + 'Model: ' + model + ' | ' + safeRawErr.slice(0, 550),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
    }

    if (allowThinkingConfig && statusCode === 400 && lowerErr.indexOf('thinking') >= 0) {
      return executeGeminiFetch_(cleanUrl, model, options, enableGroundingTool, false, resolvedKey);
    }

    if (isBilling402) {
      const billingCacheKey = buildGeminiBillingBlockCacheKey_(options.clientName, resolvedKey);
      if (billingCacheKey) {
        setCacheFlag_(billingCacheKey, 1800);
      }
      if (typeof notifyServiceCreditsExhausted_ === 'function') {
        notifyServiceCreditsExhausted_(
          'Google Gemini',
          options.clientName,
          options.campaignId,
          'HTTP 402 (' + model + '): Prepayment credits are depleted. Fund Prepay in AI Studio or switch GEMINI_API_KEY to an unbilled Free Tier project.',
          { halted: true }
        );
      }
      const billingErr = new Error(
        'Gemini API Error (402 on ' + model + '): Prepayment credits are depleted for this Google Cloud project. ' +
        'All models on this project are blocked until Prepay is funded or GEMINI_API_KEY is switched to an unbilled Free Tier project. ' +
        safeRawErr
      );
      billingErr.isBillingCreditsExhausted = true;
      throw billingErr;
    }

    const err = new Error('Gemini API Error (' + statusCode + ' on ' + model + '): ' + safeRawErr);
    const isHardKeyRejectMsg = (
      lowerErr.indexOf('api key not valid') >= 0 ||
      lowerErr.indexOf('api_key_invalid') >= 0 ||
      lowerErr.indexOf('key expired') >= 0 ||
      lowerErr.indexOf('api_key_service_blocked') >= 0
    );
    const isGroundingOnly403 = (
      enableGroundingTool &&
      statusCode === 403 &&
      !isHardKeyRejectMsg && (
        lowerErr.indexOf('grounding') >= 0 ||
        lowerErr.indexOf('google_search') >= 0 ||
        lowerErr.indexOf('search_retrieval') >= 0 ||
        (lowerErr.indexOf('search') >= 0 && (
          lowerErr.indexOf('tier') >= 0 ||
          lowerErr.indexOf('billing') >= 0 ||
          lowerErr.indexOf('quota') >= 0 ||
          lowerErr.indexOf('tool') >= 0 ||
          lowerErr.indexOf('paid') >= 0 ||
          lowerErr.indexOf('free') >= 0
        ))
      )
    );

    if (statusCode === 401 ||
        (statusCode === 403 && !isGroundingOnly403) ||
        isHardKeyRejectMsg) {
      err.isApiKeyInvalid = true;
      throw err;
    }

    if (enableGroundingTool) {
      const explicitGroundingReject =
        (statusCode === 400 && (
          lowerErr.indexOf('google_search') >= 0 ||
          lowerErr.indexOf('search_retrieval') >= 0 ||
          lowerErr.indexOf('grounding') >= 0 ||
          lowerErr.indexOf('mime') >= 0 ||
          lowerErr.indexOf('tool') >= 0 ||
          (lowerErr.indexOf('search') >= 0 && (
            lowerErr.indexOf('tier') >= 0 ||
            lowerErr.indexOf('free') >= 0 ||
            lowerErr.indexOf('paid') >= 0 ||
            lowerErr.indexOf('billing') >= 0 ||
            lowerErr.indexOf('not supported') >= 0
          ))
        )) ||
        isGroundingOnly403 ||
        (statusCode === 429 && (
          lowerErr.indexOf('search') >= 0 ||
          lowerErr.indexOf('grounding') >= 0 ||
          lowerErr.indexOf('free_tier') >= 0 ||
          lowerErr.indexOf('free tier') >= 0 ||
          lowerErr.indexOf('quota_limit_value: "0"') >= 0 ||
          lowerErr.indexOf('limit: 0') >= 0
        ));

      if (explicitGroundingReject) {
        err.isGroundingFallbackEligible = true;
        err.isQuotaOrTierBlock = true;
        err.skipCacheSeconds = (statusCode === 429) ? 180 : 600;
      } else if (statusCode === 429 || statusCode === 503) {
        err.isGroundingFallbackEligible = true;
        err.isQuotaOrTierBlock = false;
      }
    }

    const modelTierOrMissing400 = (statusCode === 400 && (
      lowerErr.indexOf('model') >= 0 ||
      lowerErr.indexOf('not found') >= 0 ||
      lowerErr.indexOf('deprecated') >= 0 ||
      lowerErr.indexOf('not supported') >= 0 ||
      lowerErr.indexOf('free tier') >= 0
    ));

    if (statusCode === 503 || statusCode === 429 || statusCode === 404 || statusCode >= 500 || modelTierOrMissing400) {
      err.isModelFallbackEligible = true;
    }

    throw err;
  }

  let body;
  try {
    body = JSON.parse(rawText || '{}');
  } catch (parseErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({
        campaignId: options.campaignId,
        clientName: options.clientName,
        serviceName: 'GEMINI',
        operation: options.operation || 'CompanyDiscovery',
        httpStatus: statusCode,
        inputUnits: 0,
        outputUnits: 0,
        status: 'PARSE_ERROR',
        details: 'Model: ' + model + ' | Invalid JSON response from Gemini: ' + String(rawText || '').slice(0, 380),
        modelName: model,
        reservationId: reservationId
      });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(options.campaignId, options.clientName, reservationId);
    }
    throw new Error('Gemini returned invalid JSON (' + statusCode + ' on ' + model + '): ' + parseErr.message);
  }

  const billingCacheKey = buildGeminiBillingBlockCacheKey_(options.clientName, resolvedKey);
  if (billingCacheKey) {
    clearCacheFlag_(billingCacheKey);
  }

  const usage = body.usageMetadata || {};
  const promptTokens = (usage.promptTokenCount || 0) + (usage.toolUsePromptTokenCount || 0);
  const candidateTokens = (usage.candidatesTokenCount || 0) + (usage.thoughtsTokenCount || 0);
  const firstCandidate = body.candidates && body.candidates[0];
  const groundingMeta = firstCandidate && firstCandidate.groundingMetadata ? firstCandidate.groundingMetadata : null;
  const searchQueriesCount = groundingMeta && Array.isArray(groundingMeta.webSearchQueries)
    ? groundingMeta.webSearchQueries.filter(Boolean).length
    : 0;
  const groundingChunksCount = groundingMeta && Array.isArray(groundingMeta.groundingChunks)
    ? groundingMeta.groundingChunks.length
    : 0;

  if (typeof logApiUsage_ === 'function') {
    const modeTag = enableGroundingTool
      ? (searchQueriesCount > 0 || groundingChunksCount > 0
        ? '[Search Grounding] '
        : '[Search Grounding Enabled - 0 Queries] ')
      : '[Standard JSON] ';

    const extraUsage = (usage.thoughtsTokenCount ? (', Thought tokens: ' + usage.thoughtsTokenCount) : '') +
      (enableGroundingTool ? (', Queries: ' + searchQueriesCount + ', Sources: ' + groundingChunksCount) : '');

    logApiUsage_({
      campaignId: options.campaignId,
      clientName: options.clientName,
      serviceName: 'GEMINI',
      operation: options.operation || 'CompanyDiscovery',
      httpStatus: statusCode,
      inputUnits: promptTokens,
      outputUnits: candidateTokens,
      groundingQueries: searchQueriesCount,
      status: 'SUCCESS',
      details: modeTag + 'Model: ' + model + ' | Input tokens: ' + promptTokens + ', Output tokens: ' + candidateTokens + extraUsage,
      modelName: model,
      reservationId: reservationId
    });
  }

  return {
    body: body,
    statusCode: statusCode,
    usedGrounding: enableGroundingTool,
    model: model
  };
}

/**
 * Safely parses JSON (object or array) from Gemini output even if wrapped in fences or prose.
 */
function parseGeminiJsonOutput_(textOutput) {
  if (!textOutput || typeof textOutput !== 'string') return null;

  let cleaned = textOutput.trim();

  const fenceMatch = cleaned.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fenceMatch && fenceMatch[1]) {
    const fenced = fenceMatch[1].trim();
    try {
      return JSON.parse(fenced);
    } catch (fenceErr) {
      cleaned = fenced;
    }
  }

  try {
    return JSON.parse(cleaned);
  } catch (e) {
    const firstBrace = cleaned.indexOf('{');
    const lastBrace = cleaned.lastIndexOf('}');
    const firstBracket = cleaned.indexOf('[');
    const lastBracket = cleaned.lastIndexOf(']');

    const candidates = [];
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      candidates.push({ index: firstBrace, slice: cleaned.slice(firstBrace, lastBrace + 1) });
    }
    if (firstBracket >= 0 && lastBracket > firstBracket) {
      candidates.push({ index: firstBracket, slice: cleaned.slice(firstBracket, lastBracket + 1) });
    }

    candidates.sort(function(a, b) { return a.index - b.index; });

    for (let i = 0; i < candidates.length; i++) {
      try {
        return JSON.parse(candidates[i].slice);
      } catch (nestedErr) {}
    }

    Logger.log('Could not parse Gemini JSON slice from preview: ' + cleaned.slice(0, 300));
    return null;
  }
}

function isCacheFlagSet_(key) {
  try {
    return Boolean(CacheService.getScriptCache().get(key));
  } catch (e) {
    return false;
  }
}

function setCacheFlag_(key, seconds) {
  try {
    CacheService.getScriptCache().put(key, '1', Math.max(60, Math.min(21600, seconds || 300)));
  } catch (e) {}
}

function clearCacheFlag_(key) {
  try {
    if (key) CacheService.getScriptCache().remove(key);
  } catch (e) {}
}

/**
 * Resolves a valid Gemini API key strictly scoped to the campaign's Client / Owner
 * from Apps Script Script Properties only (never UserProperties or sheet cells).
 * External clients require CLIENT_{NAME}_GEMINI_API_KEY (zero local fallback).
 */
function resolveValidGeminiApiKey_(options) {
  const propName = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.geminiApiKeyProperty)
    ? APP_CONFIG.geminiApiKeyProperty
    : 'GEMINI_API_KEY';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(
      [propName, 'GEMINI_API_KEY'],
      {
        campaignId: options && options.campaignId ? options.campaignId : '',
        clientName: options && options.clientName ? options.clientName : ''
      },
      {
        serviceLabel: 'Gemini AI',
        throwOnMissing: true,
        spreadsheet: options && options.spreadsheet ? options.spreadsheet : undefined
      }
    );
    return resolved.key || '';
  }

  // Standalone Script Properties-only fallback (fail-closed)
  const clientName = options && options.clientName ? String(options.clientName).trim() : '';
  if (!clientName) {
    throw new Error('Cannot resolve Gemini API key: Client / Owner is unresolved.');
  }

  const normClient = clientName.toUpperCase().replace(/[^A-Z0-9]/g, '');
  const isLocal = (normClient === 'GROWTHTARGET' || normClient === 'LOCAL' || normClient === 'AGENCY' || normClient === 'DEFAULT');
  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  if (!isLocal) {
    const prefix = 'CLIENT_' + clientName.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_';
    const targetProp = prefix + propName;
    const normTargets = [
      targetProp.replace(/[^A-Z0-9]/g, ''),
      (prefix + 'GEMINI_API_KEY').replace(/[^A-Z0-9]/g, '')
    ];
    for (let k in scriptProps) {
      if (normTargets.indexOf(k.toUpperCase().replace(/[^A-Z0-9]/g, '')) >= 0 && isValidGeminiKeyValue_(scriptProps[k])) {
        return String(scriptProps[k]).trim();
      }
    }
    throw new Error('Missing client credential "' + targetProp + '" in Project Settings > Script Properties.');
  }

  const normLocalTargets = [
    propName.toUpperCase().replace(/[^A-Z0-9]/g, ''),
    'GEMINIAPIKEY'
  ];
  for (let k in scriptProps) {
    if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
    if (normLocalTargets.indexOf(k.toUpperCase().replace(/[^A-Z0-9]/g, '')) >= 0 && isValidGeminiKeyValue_(scriptProps[k])) {
      return String(scriptProps[k]).trim();
    }
  }

  return '';
}

function isValidGeminiKeyValue_(val) {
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
 * Checks GOOGLE_SEARCH_GROUNDING in client-specific override or Agent Settings (defaults to true if unset).
 * Never defaults unresolved ownership to local agency settings.
 */
function isGeminiSearchGroundingEnabled_(options) {
  try {
    const ss = (options && options.spreadsheet) || ((typeof getMasterSpreadsheet_ === 'function')
      ? getMasterSpreadsheet_()
      : ((typeof getStudioSpreadsheet_ === 'function')
        ? getStudioSpreadsheet_()
        : (SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive())));
    let clientName = '';
    let isLocal = false;

    if (options && typeof resolveCampaignClientName_ === 'function') {
      clientName = resolveCampaignClientName_(options.campaignId || '', options.clientName || '', ss, {
        throwOnMismatch: false
      });
    } else if (options && options.clientName) {
      clientName = String(options.clientName).trim();
    }

    if (!clientName) {
      return false;
    }

    if (typeof isLocalAgencyClient_ === 'function') {
      isLocal = isLocalAgencyClient_(clientName);
    } else {
      const normClient = clientName.toUpperCase().replace(/[^A-Z0-9]/g, '');
      isLocal = (normClient === 'GROWTHTARGET' || normClient === 'LOCAL' || normClient === 'AGENCY' || normClient === 'DEFAULT');
    }

    const scriptProps = PropertiesService.getScriptProperties();

    if (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function') {
      const overrideProp = normalizeClientPropertyPrefix_(clientName) + 'GOOGLE_SEARCH_GROUNDING';
      const overrideVal = String(scriptProps.getProperty(overrideProp) || '').trim().toUpperCase();
      if (overrideVal === 'FALSE' || overrideVal === 'NO' || overrideVal === '0' || overrideVal === 'DISABLED') {
        return false;
      }
      if (overrideVal === 'TRUE' || overrideVal === 'YES' || overrideVal === '1' || overrideVal === 'ENABLED') {
        return true;
      }
    } else if (isLocal) {
      const localPropVal = String(scriptProps.getProperty('GOOGLE_SEARCH_GROUNDING') || '').trim().toUpperCase();
      if (localPropVal === 'FALSE' || localPropVal === 'NO' || localPropVal === '0' || localPropVal === 'DISABLED') {
        return false;
      }
      if (localPropVal === 'TRUE' || localPropVal === 'YES' || localPropVal === '1' || localPropVal === 'ENABLED') {
        return true;
      }
    }

    if (!ss) return true;
    const sheet = ss.getSheetByName('Agent Settings');
    if (!sheet || sheet.getLastRow() <= 1) return true;

    const targetNormKey = (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function')
      ? (normalizeClientPropertyPrefix_(clientName) + 'GOOGLE_SEARCH_GROUNDING').replace(/[^A-Z0-9]/g, '')
      : 'GOOGLESEARCHGROUNDING';

    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      const key = String(data[r][1] || data[r][0] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (key === targetNormKey) {
        const val = String(data[r][2] !== undefined ? data[r][2] : data[r][1]).trim().toUpperCase();
        if (val === 'FALSE' || val === 'NO' || val === '0' || val === 'DISABLED') {
          return false;
        }
        return true;
      }
    }
  } catch (e) {
    Logger.log('isGeminiSearchGroundingEnabled_ check notice: ' + e.message);
  }
  return true;
}