/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * ENRICHMENT ENGINE: DOMAIN PATTERN MEMORY, SEARCH, B2B DB, WATERFALL & GUARDS
 * ============================================================================
 * File 2 of 2: PersonaEnrichment.js
 * Pair with:   PersonaMapper.js (Batch engine, scoring, prompt & queue tools)
 * ============================================================================
 */

// ============================================================================
// 1. DOMAIN EMAIL PATTERN MEMORY & SMART ALTERNATE FALLBACKS
// ============================================================================

function extractFirstAndLastTokens_(personName) {
  const honorifics = {
    'dr': true, 'mr': true, 'mrs': true, 'ms': true, 'mx': true, 'prof': true,
    'jr': true, 'sr': true, 'ii': true, 'iii': true, 'iv': true,
    'phd': true, 'mba': true, 'cpa': true, 'pe': true, 'peng': true, 'ceng': true, 'miet': true, 'cem': true
  };
  const tokens = stripDiacriticsAndPunct_(personName).replace(/['’]/g, '').replace(/[.,"()]+/g, ' ').split(/\s+/).filter(function(t) { return t && !honorifics[t]; });
  if (tokens.length < 2) return null;
  const firstRaw = tokens[0].replace(/[^a-z0-9-]/g, '');
  const lastRaw = tokens[tokens.length - 1].replace(/[^a-z0-9-]/g, '');
  const firstAlpha = firstRaw.replace(/-/g, ''), lastNoHyphen = lastRaw.replace(/-/g, '');
  const lastFirstPart = lastRaw.split('-')[0] || lastNoHyphen;
  if (firstAlpha.length < 2 || lastNoHyphen.length < 2) return null;
  return { first: firstAlpha, firstInitial: firstAlpha.charAt(0), last: lastNoHyphen, lastHyphen: lastRaw, lastFirstPart: lastFirstPart };
}

function detectEmailPatternName_(email, personName) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const atIdx = cleanEmail.indexOf('@');
  if (atIdx <= 0) return '';
  const local = stripDiacriticsAndPunct_(cleanEmail.slice(0, atIdx));
  const tok = extractFirstAndLastTokens_(personName);
  if (!tok) return '';
  const lastVariants = Array.from(new Set([tok.lastHyphen, tok.last, tok.lastFirstPart].filter(Boolean)));
  for (let i = 0; i < lastVariants.length; i++) {
    const l = lastVariants[i];
    if (local === tok.first + '.' + l) return 'first.last';
    if (local === tok.firstInitial + l) return 'flast';
    if (local === tok.firstInitial + '.' + l) return 'f.last';
    if (local === tok.first + '_' + l) return 'first_last';
    if (local === tok.first + l) return 'firstlast';
    if (local === l + tok.firstInitial) return 'lastf';
  }
  if (local === tok.first) return 'first';
  if (local === tok.first + tok.last.charAt(0)) return 'firstl';
  return '';
}

function parseHunterEmailPattern_(rawPattern) {
  const clean = String(rawPattern || '').trim().toLowerCase().replace(/\s+/g, '');
  const map = {
    '{first}.{last}': 'first.last',
    '{f}{last}': 'flast',
    '{f}.{last}': 'f.last',
    '{first}_{last}': 'first_last',
    '{first}{last}': 'firstlast',
    '{last}{f}': 'lastf',
    '{first}': 'first',
    '{first}{l}': 'firstl'
  };
  return map[clean] || '';
}

function buildEmailFromPattern_(patternName, tok, domain, preferNoHyphen) {
  if (!patternName || !tok || !domain) return '';
  const lastVal = preferNoHyphen ? tok.lastFirstPart : tok.lastHyphen;
  if (!lastVal) return '';
  let local = '';
  if (patternName === 'first.last') local = tok.first + '.' + lastVal;
  else if (patternName === 'flast') local = tok.firstInitial + lastVal;
  else if (patternName === 'f.last') local = tok.firstInitial + '.' + lastVal;
  else if (patternName === 'first_last') local = tok.first + '_' + lastVal;
  else if (patternName === 'firstlast') local = tok.first + lastVal;
  else if (patternName === 'lastf') local = lastVal + tok.firstInitial;
  else if (patternName === 'first') local = tok.first;
  else if (patternName === 'firstl') local = tok.first + tok.last.charAt(0);
  if (!local) return '';
  const candidate = (local + '@' + domain).toLowerCase();
  return /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(candidate) ? candidate : '';
}

function buildWorkbookDomainPatternMemory_(spreadsheet) {
  const memory = {};
  if (!spreadsheet) return memory;
  const pSheets = (typeof PERSONA_MAPPER_SHEETS_ !== 'undefined') ? PERSONA_MAPPER_SHEETS_ : { personas: 'Persona Leads', queue: 'Prospect Review Queue' };

  function ensureDomain(dom) {
    if (!memory[dom]) memory[dom] = { validPatterns: {}, unverifiedPatterns: {}, invalidPatterns: {}, invalidEmails: {} };
    return memory[dom];
  }

  [pSheets.personas, pSheets.queue].forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() <= 1) return;
    getPersonaMapperSheetRecords_(sh).forEach(function(row) {
      const email = String(row['Business Email'] || '').trim().toLowerCase();
      const name = String(row['Name'] || '').trim();
      const verif = String(row['Email Verification Status'] || '').trim().toLowerCase();
      const atIdx = email.lastIndexOf('@');
      if (atIdx <= 0 || !name) return;
      const domain = email.slice(atIdx + 1);
      if (!domain || isPersonalEmailDomain_(domain)) return;
      const stats = ensureDomain(domain);
      const pattern = detectEmailPatternName_(email, name);
      if (verif === 'invalid') {
        stats.invalidEmails[email] = true;
        if (pattern) stats.invalidPatterns[pattern] = (stats.invalidPatterns[pattern] || 0) + 1;
      } else if (verif === 'valid') {
        if (pattern) stats.validPatterns[pattern] = (stats.validPatterns[pattern] || 0) + 1;
      } else if (verif !== 'risky') {
        if (pattern) stats.unverifiedPatterns[pattern] = (stats.unverifiedPatterns[pattern] || 0) + 1;
      }
    });
  });
  return memory;
}

function recordDomainPatternOutcome_(memory, domain, personName, email, status) {
  if (!memory || !domain || !email) return;
  if (!memory[domain]) memory[domain] = { validPatterns: {}, unverifiedPatterns: {}, invalidPatterns: {}, invalidEmails: {} };
  const stats = memory[domain];
  const pat = detectEmailPatternName_(email, personName);
  if (status === 'invalid') {
    stats.invalidEmails[email] = true;
    if (pat) stats.invalidPatterns[pat] = (stats.invalidPatterns[pat] || 0) + 1;
  } else if (status === 'valid' && pat) {
    stats.validPatterns[pat] = (stats.validPatterns[pat] || 0) + 1;
  }
}

function formatDomainPatternHint_(domainStats, domain) {
  if (!domainStats) return '';
  const validList = Object.keys(domainStats.validPatterns || {}).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; });
  const unverifiedList = Object.keys(domainStats.unverifiedPatterns || {}).filter(function(p) { return !domainStats.invalidPatterns[p] && validList.indexOf(p) < 0; })
    .sort(function(a, b) { return domainStats.unverifiedPatterns[b] - domainStats.unverifiedPatterns[a]; });
  const invalidList = Object.keys(domainStats.invalidPatterns || {}).filter(function(p) {
    return validList.indexOf(p) < 0 && domainStats.invalidPatterns[p] >= 2;
  });

  const lines = [];
  if (validList.length > 0) lines.push('PROVEN VALID EMAIL PATTERN FOR @' + domain + ': Use "' + validList[0] + '@' + domain + '" (' + domainStats.validPatterns[validList[0]] + ' verified lead(s)).');
  else if (unverifiedList.length > 0) lines.push('OBSERVED EMAIL PATTERN FOR @' + domain + ': Prior records suggest "' + unverifiedList[0] + '@' + domain + '".');
  if (invalidList.length > 0) lines.push('AVOID DISPROVEN PATTERNS FOR @' + domain + ': ' + invalidList.join(', ') + ' (already failed verification).');
  return lines.join('\n');
}

function buildAlternateEmailCandidates_(personaName, domain, primaryEmail, domainStats, suppressionRules) {
  const tok = extractFirstAndLastTokens_(personaName);
  if (!tok || !domain) return [];
  const primaryPat = detectEmailPatternName_(primaryEmail, personaName);
  const rules = suppressionRules || { emails: [] };
  const validOrdered = (domainStats && domainStats.validPatterns)
    ? Object.keys(domainStats.validPatterns).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; })
    : [];
  const uniquePatterns = [];
  validOrdered.concat(['first.last', 'flast', 'f.last', 'firstlast', 'first_last', 'lastf']).forEach(function(p) {
    if (uniquePatterns.indexOf(p) < 0) uniquePatterns.push(p);
  });

  const candidates = [];
  const seenEmails = {};
  seenEmails[String(primaryEmail || '').toLowerCase()] = true;

  function addCand(em) {
    if (!em || seenEmails[em]) return;
    if (rules.emails && rules.emails.indexOf(em) >= 0) return;
    if (domainStats && domainStats.invalidEmails && domainStats.invalidEmails[em]) return;
    seenEmails[em] = true;
    candidates.push(em);
  }
  if (tok.lastHyphen !== tok.lastFirstPart) {
    addCand(buildEmailFromPattern_('first.last', tok, domain, true));
    addCand(buildEmailFromPattern_('flast', tok, domain, true));
  }
  uniquePatterns.forEach(function(pat) {
    if (pat === primaryPat) return;
    if (domainStats && domainStats.invalidPatterns && domainStats.invalidPatterns[pat] >= 2 &&
        !(domainStats.validPatterns && domainStats.validPatterns[pat])) return;
    addCand(buildEmailFromPattern_(pat, tok, domain, false));
  });
  return candidates;
}

// ============================================================================
// 2. MULTI-SEARCH API PRE-ENRICHMENT (SERPER / SEARCHAPI.IO / SERPAPI / CUSTOM)
// ============================================================================

function mapCountryToSerperGl_(countryText) {
  const raw = String(countryText || '').trim().toLowerCase();
  if (!raw || raw.indexOf('&') >= 0 || raw.indexOf(',') >= 0 || raw.indexOf('global') >= 0) return '';
  if (raw.indexOf('canada') >= 0 || raw === 'ca' || raw === 'can') return 'ca';
  if (raw.indexOf('united states') >= 0 || raw === 'usa' || raw === 'us' || raw === 'u.s.') return 'us';
  if (raw.indexOf('united kingdom') >= 0 || raw === 'uk' || raw === 'great britain') return 'uk';
  if (raw.indexOf('australia') >= 0 || raw === 'au') return 'au';
  if (raw.indexOf('germany') >= 0 || raw === 'de') return 'de';
  if (raw.indexOf('france') >= 0 || raw === 'fr') return 'fr';
  if (raw.indexOf('sweden') >= 0 || raw === 'se') return 'se';
  if (raw.indexOf('norway') >= 0 || raw === 'no') return 'no';
  if (raw.indexOf('denmark') >= 0 || raw === 'dk') return 'dk';
  if (raw.indexOf('netherlands') >= 0 || raw === 'nl') return 'nl';
  return '';
}

function buildSerperCompanyQueries_(company, settings) {
  const fullCompanyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const domain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const cleanBrand = fullCompanyName.replace(/\([^)]*\)/g, ' ').replace(/\b(incorporated|inc|corporation|corp|limited|ltd|llc|llp|lp|plc|gmbh|ag|sa)\b\.?/gi, ' ').replace(/\s+/g, ' ').trim();

  const companyVariants = [];
  if (cleanBrand) companyVariants.push('"' + cleanBrand + '"');
  if (fullCompanyName && fullCompanyName.toLowerCase() !== cleanBrand.toLowerCase()) companyVariants.push('"' + fullCompanyName + '"');
  const firstWord = cleanBrand ? cleanBrand.split(/\s+/)[0] : '';
  const genericFirstWords = { 'the': true, 'north': true, 'south': true, 'east': true, 'west': true, 'canadian': true, 'american': true, 'global': true, 'energy': true, 'capital': true, 'group': true, 'pacific': true, 'atlantic': true, 'clean': true };
  if (firstWord && firstWord.length >= 6 && !genericFirstWords[firstWord.toLowerCase()] && cleanBrand.indexOf(' ') >= 0) companyVariants.push('"' + firstWord + '"');

  const companyClause = companyVariants.length > 1 ? '(' + companyVariants.slice(0, 2).join(' OR ') + ')' : (companyVariants[0] || ('"' + fullCompanyName + '"'));

  const rawTitles = String((settings && settings['Persona Titles']) || 'VP Procurement; Head of Supply Chain; Director of Sustainability').trim();
  const titleTerms = [];
  const seenTerms = {};
  rawTitles.split(/[;,\n]+/).map(function(t) { return t.trim(); }).filter(Boolean).slice(0, 4).forEach(function(tp) {
    const cleanTp = tp.replace(/"/g, '').trim();
    if (cleanTp && !seenTerms[cleanTp.toLowerCase()]) { seenTerms[cleanTp.toLowerCase()] = true; titleTerms.push('"' + cleanTp + '"'); }
    const m = cleanTp.match(/\b(?:of|for)\s+([a-z0-9 &\/-]{3,30})$/i);
    if (m && m[1]) {
      const fn = m[1].trim();
      if (fn && !seenTerms[fn.toLowerCase()]) { seenTerms[fn.toLowerCase()] = true; titleTerms.push('"' + fn + '"'); }
    }
  });
  if (titleTerms.length === 0) titleTerms.push('"VP"', '"Director"', '"Head"', '"Chief"');
  else if (titleTerms.length < 4) {
    ['"VP"', '"Director"'].forEach(function(rf) {
      const k = rf.replace(/"/g, '').toLowerCase();
      if (!seenTerms[k]) { seenTerms[k] = true; titleTerms.push(rf); }
    });
  }

  return {
    linkedinQuery: 'site:linkedin.com/in ' + companyClause + ' (' + titleTerms.slice(0, 6).join(' OR ') + ')',
    leadershipQuery: domain
      ? ('site:' + domain + ' (leadership OR "management team" OR executives OR team OR contact OR email OR media OR investor)')
      : (companyClause + ' (leadership OR "management team" OR executives OR contact OR email)')
  };
}

function callConfiguredSearchApi_(searchProviderName, apiKey, searchEndpoint, queryText, glCode, campaignId, clientName, operationLabel, runtimeState, companyDomain, companyName) {
  if (runtimeState && runtimeState.searchExhausted) return [];

  const pLow = String(searchProviderName || '').toLowerCase();
  let serviceLogName = 'Serper', url = '', fetchOpts = {};

  if (pLow.indexOf('searchapi') >= 0) {
    serviceLogName = 'SearchAPI.io';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.searchApiIoUrl) ? APP_CONFIG.searchApiIoUrl : 'https://www.searchapi.io/api/v1/search';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en' + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true };
  } else if (pLow.indexOf('serpapi') >= 0) {
    serviceLogName = 'SerpApi';
    const base = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serpApiSearchUrl) ? APP_CONFIG.serpApiSearchUrl : 'https://serpapi.com/search.json';
    url = base + '?engine=google&q=' + encodeURIComponent(queryText) + '&num=10&hl=en&api_key=' + encodeURIComponent(apiKey) + (glCode ? ('&gl=' + encodeURIComponent(glCode)) : '');
    fetchOpts = { method: 'get', timeoutSeconds: 30, muteHttpExceptions: true };
  } else if (pLow.indexOf('custom') >= 0) {
    serviceLogName = 'Custom Search';
    if (!searchEndpoint || !/^https:\/\//i.test(searchEndpoint)) {
      handleServiceBypassWarning_(runtimeState, 'Custom Search', clientName, campaignId, 'Valid https:// Search Endpoint missing.', false);
      if (runtimeState) runtimeState.searchExhausted = true;
      return [];
    }
    url = searchEndpoint;
    fetchOpts = {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + apiKey },
      payload: JSON.stringify({ query: queryText, domain: companyDomain || '', companyName: companyName || '', gl: glCode || '' }),
      timeoutSeconds: 30, muteHttpExceptions: true
    };
  } else {
    serviceLogName = 'Serper';
    url = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperSearchUrl) ? APP_CONFIG.serperSearchUrl : 'https://google.serper.dev/search';
    const payload = { q: queryText, num: 10, hl: 'en' };
    if (glCode) payload.gl = glCode;
    fetchOpts = { method: 'post', contentType: 'application/json', headers: { 'X-API-KEY': apiKey }, payload: JSON.stringify(payload), timeoutSeconds: 30, muteHttpExceptions: true };
  }

  const searchReserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_(serviceLogName, 1, 0, serviceLogName)) || 0.015)
    : 0.015;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: searchReserveUsd });
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(url, fetchOpts);
    code = res.getResponseCode();
    text = res.getContentText() || '';
  } catch (netErr) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: 500, inputUnits: 0, outputUnits: 0, status: 'ERROR', details: 'Network error: ' + netErr.toString().slice(0, 160), modelName: serviceLogName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    handleServiceBypassWarning_(runtimeState, serviceLogName, clientName, campaignId, (operationLabel || 'GoogleSearch') + ' bypassed (Network error: ' + netErr.toString().slice(0, 120) + ')', false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}

  if (code < 200 || code >= 300 || parsed.error) {
    const errText = parsed.error ? String(parsed.error) : (parsed.message ? String(parsed.message) : text.slice(0, 180));
    const exhausted = isCreditExhaustedResponse_(code, text, errText);
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: code, inputUnits: 0, outputUnits: 0, status: exhausted ? 'OUT_OF_CREDITS' : 'ERROR', details: 'Query: ' + queryText.slice(0, 100) + ' | HTTP ' + code + ': ' + errText.slice(0, 130), modelName: serviceLogName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
    if (runtimeState) {
      if (exhausted || code === 401 || code === 403) runtimeState.searchExhausted = true;
      handleServiceBypassWarning_(runtimeState, serviceLogName, clientName, campaignId, (operationLabel || 'GoogleSearch') + ' bypassed (HTTP ' + code + ': ' + errText.slice(0, 130) + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
    }
    return [];
  }

  const rawItems = Array.isArray(parsed.organic) ? parsed.organic : (Array.isArray(parsed.organic_results) ? parsed.organic_results : (Array.isArray(parsed.results) ? parsed.results : []));
  const normalized = rawItems.map(function(item) {
    return { link: String(item.link || item.url || '').trim(), title: String(item.title || '').trim(), snippet: String(item.snippet || item.description || '').trim() };
  }).filter(function(item) { return Boolean(item.link); });

  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: serviceLogName, operation: operationLabel || 'GoogleSearch', httpStatus: code, inputUnits: 1, outputUnits: normalized.length, status: 'SUCCESS', details: 'Query: ' + queryText.slice(0, 120) + ' | Results: ' + normalized.length, modelName: serviceLogName, reservationId: reservationId });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }
  return normalized;
}

function extractDomainEmailCluesFromSerper_(organicItems, companyDomain) {
  const clues = { emailMatches: [], emailFormatSourceUrl: '' };
  if (!companyDomain || !Array.isArray(organicItems) || !organicItems.length) return clues;

  const escapedDom = companyDomain.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const emailRe = new RegExp('([a-z0-9._%+-]+@(?:[a-z0-9-]+\\.)*' + escapedDom + ')\\b', 'gi');
  const genericPrefixes = { 'info': true, 'support': true, 'sales': true, 'admin': true, 'billing': true, 'contact': true, 'help': true, 'office': true, 'jobs': true, 'careers': true, 'hr': true, 'privacy': true, 'legal': true, 'noreply': true, 'no-reply': true, 'webmaster': true, 'media': true, 'press': true, 'ir': true, 'investors': true };
  const seenEmails = {};

  organicItems.forEach(function(item) {
    if (!item) return;
    const cleanUrl = sanitizeHttpUrl_(item.link || '');
    const combinedText = String(item.title || '') + ' ' + String(item.snippet || '');
    const matches = combinedText.match(emailRe) || [];
    if (matches.length > 0) {
      matches.forEach(function(m) {
        const em = String(m || '').toLowerCase();
        const isGeneric = Boolean(genericPrefixes[em.split('@')[0]]);
        if (!seenEmails[em]) {
          seenEmails[em] = true;
          clues.emailMatches.push({ email: em, isPersonalPattern: !isGeneric, sourceUrl: cleanUrl });
        }
        if (!isGeneric && cleanUrl && !clues.emailFormatSourceUrl) clues.emailFormatSourceUrl = cleanUrl;
      });
      if (!clues.emailFormatSourceUrl && cleanUrl) clues.emailFormatSourceUrl = cleanUrl;
    } else if (cleanUrl && !clues.emailFormatSourceUrl && /email format|@[a-z0-9.-]+|first\.last|first_initial|flast/i.test(combinedText)) {
      clues.emailFormatSourceUrl = cleanUrl;
    }
  });
  return clues;
}

function getPersonaStage1CacheStore_() {
  try {
    return CacheService.getDocumentCache() || CacheService.getScriptCache();
  } catch (e) {
    try { return CacheService.getScriptCache(); } catch (e2) { return null; }
  }
}

function buildPersonaStage1CacheKey_(campaignId, company, settings) {
  const cid = String(campaignId || (settings && settings['Campaign ID']) || '').trim().toLowerCase();
  const compId = String((company && company['Company ID']) || '').trim().toLowerCase();
  const compDom = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const compName = String((company && (company['Company name'] || company['Company Name'])) || '').trim().toLowerCase();
  const searchProv = String((settings && settings['Search Provider']) || '').trim().toLowerCase();
  const b2bProv = String((settings && settings['B2B DB Provider']) || '').trim().toLowerCase();
  const titles = String((settings && settings['Persona Titles']) || '').trim().toLowerCase();
  const raw = [cid, compId || compDom || compName, searchProv, b2bProv, titles].join('|');
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  const hex = bytes.map(function(b) {
    const u = (b < 0) ? b + 256 : b;
    return ('0' + u.toString(16)).slice(-2);
  }).join('').slice(0, 20).toUpperCase();
  return 'PM_STG1_' + hex;
}

function loadPersonaStage1Cache_(campaignId, company, settings) {
  try {
    const store = getPersonaStage1CacheStore_();
    if (!store) return null;
    const raw = store.get(buildPersonaStage1CacheKey_(campaignId, company, settings));
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : null;
  } catch (e) {
    return null;
  }
}

function savePersonaStage1Cache_(campaignId, company, settings, patchObj) {
  if (!patchObj || typeof patchObj !== 'object') return;
  try {
    const store = getPersonaStage1CacheStore_();
    if (!store) return;
    const key = buildPersonaStage1CacheKey_(campaignId, company, settings);
    let current = {};
    try {
      const existingRaw = store.get(key);
      if (existingRaw) {
        const parsed = JSON.parse(existingRaw);
        if (parsed && typeof parsed === 'object') current = parsed;
      }
    } catch (e) {}
    const merged = Object.assign({}, current, patchObj, { savedAt: Date.now() });
    const serialized = JSON.stringify(merged);
    if (serialized.length <= 90000) {
      store.put(key, serialized, 21600); // 6-hour auto-expiring cache
    }
  } catch (e) {}
}

function clearPersonaStage1Cache_(campaignId, company, settings) {
  try {
    const store = getPersonaStage1CacheStore_();
    if (!store) return;
    store.remove(buildPersonaStage1CacheKey_(campaignId, company, settings));
  } catch (e) {}
}

function fetchPersonaSearchContext_(company, settings, spreadsheet, runtimeState, options) {
  const empty = { enabled: false, provider: 'None', hasResults: false, linkedinResults: [], webResults: [], emailClues: [], emailFormatSourceUrl: '', verifiedLinkedInUrls: {}, allVerifiedUrls: {}, queries: [], promptSection: '' };

  const searchProviderName = String((settings && settings['Search Provider']) || 'None (AI Grounding Only)').trim();
  const sLow = searchProviderName.toLowerCase();
  if (!searchProviderName || sLow === 'none' || sLow.indexOf('ai grounding') >= 0) return empty;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return empty;

  const cached = loadPersonaStage1Cache_(campaignId, company, settings);
  if (cached && cached.searchContext && cached.searchContext.hasResults) {
    return Object.assign({}, cached.searchContext, { fromRetryCache: true });
  }

  if (runtimeState && runtimeState.searchExhausted) return empty;

  const keyInfo = resolveSearchProviderSecret_(spreadsheet, settings, searchProviderName);
  if (!keyInfo.key) return empty;

  const searchEndpoint = String((settings && settings['Search Endpoint']) || '').trim();
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const glCode = mapCountryToSerperGl_((company && (company['Country'] || company['Headquarters'])) || (settings && settings['Target Countries']) || '');

  const queryPair = buildSerperCompanyQueries_(company, settings);
  const linkedinOrganic = callConfiguredSearchApi_(searchProviderName, keyInfo.key, searchEndpoint, queryPair.linkedinQuery, glCode, campaignId, clientName, 'SearchLinkedInCandidates', runtimeState, companyDomain, companyName);

  const opts = options || {};
  const b2bChoiceLow = String((settings && settings['B2B DB Provider']) || 'None').trim().toLowerCase();
  const hasConfiguredB2b = (opts.hasActiveB2b !== undefined)
    ? Boolean(opts.hasActiveB2b)
    : Boolean(b2bChoiceLow && b2bChoiceLow !== 'none');
  const hasKnownPattern = Boolean(opts.hasKnownDomainPattern);
  const shouldRunLeadershipSearch = !(runtimeState && runtimeState.searchExhausted) && (
    linkedinOrganic.length < 2 || (!hasConfiguredB2b && !hasKnownPattern)
  );

  const webOrganic = shouldRunLeadershipSearch
    ? callConfiguredSearchApi_(searchProviderName, keyInfo.key, searchEndpoint, queryPair.leadershipQuery, glCode, campaignId, clientName, 'SearchEmailAndLeadership', runtimeState, companyDomain, companyName)
    : [];

  const linkedinResults = [], webResults = [], verifiedLinkedInUrls = {}, allVerifiedUrls = {};
  linkedinOrganic.forEach(function(item) {
    if (!item || !item.link) return;
    const normLi = normalizeLinkedInUrl_(item.link);
    if (!normLi || verifiedLinkedInUrls[normLi]) return;
    const slugMatch = String(item.link).split('?')[0].split('#')[0].replace(/\/+$/, '').match(/^https?:\/\/(?:[a-z0-9-]+\.)?linkedin\.com\/in\/([a-z0-9][a-z0-9\-_%]{1,98}[a-z0-9])(?:\/[a-z]{2}(?:_[a-z]{2}|-[a-z]{2})?)?$/i);
    verifiedLinkedInUrls[normLi] = true;
    allVerifiedUrls[normLi] = queryPair.linkedinQuery;
    linkedinResults.push({ title: String(item.title || '').trim(), url: (slugMatch && slugMatch[1]) ? ('https://www.linkedin.com/in/' + slugMatch[1]) : item.link, snippet: String(item.snippet || '').trim() });
  });

  webOrganic.forEach(function(item) {
    if (!item || !item.link) return;
    const cleanUrl = sanitizeHttpUrl_(item.link);
    if (!cleanUrl) return;
    const normWeb = normalizeSourceUrl_(cleanUrl);
    if (!allVerifiedUrls[normWeb]) allVerifiedUrls[normWeb] = queryPair.leadershipQuery;
    webResults.push({ title: String(item.title || '').trim(), url: cleanUrl, snippet: String(item.snippet || '').trim() });
  });

  const emailClueObj = extractDomainEmailCluesFromSerper_(webOrganic.concat(linkedinOrganic), companyDomain);
  const lines = [];
  if (linkedinResults.length > 0) {
    lines.push('Verified Google-Indexed LinkedIn Profile Candidates (' + searchProviderName + '):');
    linkedinResults.slice(0, 8).forEach(function(r) { lines.push('• ' + r.title + ' | URL: ' + r.url + (r.snippet ? (' | Snippet: ' + r.snippet) : '')); });
  }
  if (emailClueObj.emailMatches.length > 0) {
    if (lines.length > 0) lines.push('');
    lines.push('Published @' + companyDomain + ' Email Clues Observed in Search Snippets:');
    emailClueObj.emailMatches.slice(0, 6).forEach(function(em) { lines.push('• ' + em.email + (em.isPersonalPattern ? ' [Personal Pattern Clue]' : ' [Corporate Contact]') + (em.sourceUrl ? (' | Source: ' + em.sourceUrl) : '')); });
  }
  if (webResults.length > 0) {
    if (lines.length > 0) lines.push('');
    lines.push('Verified Company Email/Leadership Pages (' + searchProviderName + '):');
    webResults.slice(0, 6).forEach(function(r) { lines.push('• ' + r.title + ' | URL: ' + r.url + (r.snippet ? (' | Snippet: ' + r.snippet) : '')); });
  }

  const searchResult = {
    enabled: true, provider: searchProviderName, hasResults: lines.length > 0,
    linkedinResults: linkedinResults, webResults: webResults,
    emailClues: emailClueObj.emailMatches, emailFormatSourceUrl: emailClueObj.emailFormatSourceUrl || '',
    verifiedLinkedInUrls: verifiedLinkedInUrls, allVerifiedUrls: allVerifiedUrls,
    queries: shouldRunLeadershipSearch ? [queryPair.linkedinQuery, queryPair.leadershipQuery] : [queryPair.linkedinQuery],
    promptSection: lines.join('\n')
  };

  if (searchResult.hasResults) {
    savePersonaStage1Cache_(campaignId, company, settings, { searchContext: searchResult });
  }

  return searchResult;
}

function fetchSerperPersonaSearchContext_(company, settings, spreadsheet) {
  return fetchPersonaSearchContext_(company, settings, spreadsheet, null);
}

// ============================================================================
// 3. B2B CONTACT DATABASE ENGINE (APOLLO.IO / HUNTER.IO / PDL / CUSTOM)
// ============================================================================

function logB2bUsage_(campaignId, clientName, serviceName, op, code, units, outUnits, status, details, reservationId) {
  if (typeof logApiUsage_ === 'function') {
    logApiUsage_({
      campaignId: campaignId, clientName: clientName, serviceName: serviceName,
      operation: op, httpStatus: code, inputUnits: units, outputUnits: outUnits,
      status: status, details: details, modelName: serviceName,
      reservationId: reservationId || ''
    });
  } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
    releaseApiBudgetReservation_(campaignId, clientName, reservationId);
  }
}

function handleB2bHttpFailure_(providerName, op, code, text, errRaw, targetLabel, campaignId, clientName, runtimeState, reservationId) {
  const errText = String(errRaw || text || '').slice(0, 180);
  const exhausted = isCreditExhaustedResponse_(code, text, errText);
  logB2bUsage_(campaignId, clientName, providerName, op, code, 0, 0, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', 'Target: ' + targetLabel + ' | HTTP ' + code + ': ' + errText.slice(0, 130), reservationId);
  if (runtimeState) {
    if (exhausted || code === 401 || code === 403) runtimeState.b2bExhausted[providerName] = true;
    handleServiceBypassWarning_(runtimeState, providerName, clientName, campaignId, op + ' bypassed (HTTP ' + code + ': ' + errText.slice(0, 140) + ')', exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
  }
}

function isB2bCompanyMatch_(returnedDomain, returnedCompanyName, targetDomain, targetCompanyName) {
  const rDom = extractPersonaDomainFromUrl_(returnedDomain || '');
  const tDom = extractPersonaDomainFromUrl_(targetDomain || '');
  if (rDom && tDom) return isPersonaEmailDomainMatchingCompany_(rDom, tDom, targetCompanyName);
  const rName = normalizePersonaCompanyName_(returnedCompanyName || '');
  const tName = normalizePersonaCompanyName_(targetCompanyName || '');
  if (rName && tName && (rName === tName || rName.indexOf(tName) >= 0 || tName.indexOf(rName) >= 0)) return true;
  if (!rDom && !rName) return true;
  return false;
}

function callApolloPeopleSearch_(apiKey, companyDomain, targetTitlesStr, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Apollo.io'])) return [];
  if (typeof checkApiBudgetGuardrails_ === 'function') checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });

  const searchUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloPeopleSearchUrl) ? APP_CONFIG.apolloPeopleSearchUrl : 'https://api.apollo.io/api/v1/mixed_people/api_search';
  const titlesArr = String(targetTitlesStr || '').split(/[;,\n]+/).map(function(t) { return t.trim(); }).filter(Boolean).slice(0, 6);
  const payload = { q_organization_domains_list: [companyDomain], page: 1, per_page: 10 };
  if (titlesArr.length > 0) { payload.person_titles = titlesArr; payload.include_similar_titles = true; }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(searchUrl, { method: 'post', contentType: 'application/json', headers: { 'x-api-key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(payload), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    handleServiceBypassWarning_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloPeopleSearch network error: ' + e.message, false);
    return [];
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Apollo.io', 'ApolloPeopleSearch', code, text, parsed.error || parsed.message, companyDomain, campaignId, clientName, runtimeState, '');
    return [];
  }
  const people = Array.isArray(parsed.people) ? parsed.people : [];
  logB2bUsage_(campaignId, clientName, 'Apollo Search', 'ApolloPeopleSearch', code, 0, people.length, 'SUCCESS', 'Domain: ' + companyDomain + ' | Found: ' + people.length + ' (0 credits)', '');
  return people;
}

function callApolloPeopleMatch_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['Apollo.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function') ? (Number(calculateApiCost_('Apollo.io', 1, 0, 'Apollo.io')) || 0.020) : 0.020;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });

  const matchUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.apolloPeopleMatchUrl) ? APP_CONFIG.apolloPeopleMatchUrl : 'https://api.apollo.io/api/v1/people/match';
  const body = { reveal_personal_emails: false, reveal_phone_number: false };
  if (params.apolloId) body.id = params.apolloId;
  else {
    if (params.firstName) body.first_name = params.firstName;
    if (params.lastName) body.last_name = params.lastName;
    if (params.name) body.name = params.name;
    if (companyDomain) body.domain = companyDomain;
    if (companyName) body.organization_name = companyName;
    if (params.linkedinUrl) body.linkedin_url = params.linkedinUrl;
  }

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(matchUrl, { method: 'post', contentType: 'application/json', headers: { 'x-api-key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(body), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Apollo.io', 'ApolloPeopleMatch', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Apollo.io', clientName, campaignId, 'ApolloPeopleMatch network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Apollo.io', 'ApolloPeopleMatch', code, text, parsed.error || parsed.message, params.name || params.apolloId || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const person = parsed.person || null;
  const rawEmail = person && person.email ? String(person.email).trim().toLowerCase() : '';
  const hasRealEmail = Boolean(rawEmail && /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(rawEmail) && rawEmail.indexOf('email_not_unlocked') < 0);
  logB2bUsage_(campaignId, clientName, 'Apollo.io', 'ApolloPeopleMatch', code, hasRealEmail ? 1 : 0, person ? 1 : 0, 'SUCCESS', 'Person: ' + ((person && person.name) || params.name || params.apolloId) + ' | Email: ' + (hasRealEmail ? rawEmail : 'none') + ' | Status: ' + ((person && person.email_status) || 'n/a'), reservationId);
  if (!person) return null;

  const org = person.organization || {};
  const returnedDomain = org.primary_domain || org.website_url || (hasRealEmail ? rawEmail.split('@')[1] : '');
  const emailDom = hasRealEmail ? rawEmail.split('@')[1] : '';
  const emailDomMatched = !hasRealEmail || isPersonaEmailDomainMatchingCompany_(emailDom, companyDomain, companyName);
  const emailStatusRaw = String(person.email_status || '').trim().toLowerCase();
  let normStatus = 'unverified', b2bVerified = false;
  if (emailStatusRaw === 'verified') { normStatus = 'valid'; b2bVerified = true; }
  else if (emailStatusRaw === 'catch_all' || emailStatusRaw === 'accept_all') { normStatus = 'catch-all'; b2bVerified = true; }
  else if (emailStatusRaw === 'invalid' || emailStatusRaw === 'bounced') { normStatus = 'invalid'; b2bVerified = true; }
  else if (hasRealEmail) { normStatus = 'risky'; b2bVerified = false; }

  return {
    provider: 'Apollo.io', discoveryMethod: 'Apollo People Match',
    fullName: String(person.name || ((person.first_name || '') + ' ' + (person.last_name || ''))).trim(),
    title: String(person.title || '').trim(), linkedinUrl: sanitizeHttpUrl_(person.linkedin_url || ''),
    email: hasRealEmail ? rawEmail : '', rawStatus: emailStatusRaw, normalizedStatus: normStatus, b2bVerified: b2bVerified,
    companyMatched: isB2bCompanyMatch_(returnedDomain, org.name || '', companyDomain, companyName) && emailDomMatched,
    returnedCompany: org.name || returnedDomain || '', sourceUrl: sanitizeHttpUrl_(person.linkedin_url || ''),
    notes: 'Apollo.io (' + (emailStatusRaw || 'matched') + ')'
  };
}

function callHunterEmailFinder_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Hunter.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function') ? (Number(calculateApiCost_('Hunter.io', 1, 0, 'Hunter.io')) || 0.025) : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });

  const baseUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterEmailFinderUrl) ? APP_CONFIG.hunterEmailFinderUrl : 'https://api.hunter.io/v2/email-finder';
  const queryParts = ['domain=' + encodeURIComponent(companyDomain)];
  if (params.firstName && params.lastName) { queryParts.push('first_name=' + encodeURIComponent(params.firstName), 'last_name=' + encodeURIComponent(params.lastName)); }
  else if (params.name) queryParts.push('full_name=' + encodeURIComponent(params.name));

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(baseUrl + '?' + queryParts.join('&'), { method: 'get', headers: { 'X-API-KEY': apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterEmailFinder', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterEmailFinder network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.errors) {
    handleB2bHttpFailure_('Hunter.io', 'HunterEmailFinder', code, text, parsed.errors ? JSON.stringify(parsed.errors) : '', params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  const email = data.email ? String(data.email).trim().toLowerCase() : '';
  const headers = res.getAllHeaders ? res.getAllHeaders() : {};
  const hc = headers['X-Credits-Used'] !== undefined ? Number(headers['X-Credits-Used']) : (headers['x-credits-used'] !== undefined ? Number(headers['x-credits-used']) : NaN);
  const creditsUsed = !isNaN(hc) ? hc : (email ? 1 : 0);
  const verifRaw = data.verification && data.verification.status ? String(data.verification.status).trim().toLowerCase() : '';
  const isAcceptAll = Boolean(data.accept_all || verifRaw === 'accept_all');

  logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterEmailFinder', code, creditsUsed, email ? 1 : 0, 'SUCCESS', 'Person: ' + (params.name || '') + ' | Email: ' + (email || 'none') + ' | Verif: ' + (verifRaw || 'n/a'), reservationId);
  if (!email) return null;

  const emailDom = email.indexOf('@') > 0 ? email.split('@')[1] : '';
  let normStatus = 'unverified', b2bVerified = false;
  if (verifRaw === 'valid') { normStatus = 'valid'; b2bVerified = true; }
  else if (isAcceptAll) { normStatus = 'catch-all'; b2bVerified = true; }
  else if (verifRaw === 'invalid' || verifRaw === 'disposable' || verifRaw === 'webmail') { normStatus = 'invalid'; b2bVerified = true; }
  else if ((Number(data.score) || 0) >= 85 && verifRaw === '') { normStatus = 'risky'; b2bVerified = false; }

  return {
    provider: 'Hunter.io', discoveryMethod: 'Hunter Email Finder',
    fullName: String(((data.first_name || '') + ' ' + (data.last_name || '')).trim() || params.name || '').trim(),
    title: String(data.position || '').trim(), linkedinUrl: sanitizeHttpUrl_(data.linkedin_url || ''),
    email: email, rawStatus: verifRaw || (isAcceptAll ? 'accept_all' : ''), normalizedStatus: normStatus, b2bVerified: b2bVerified,
    companyMatched: isB2bCompanyMatch_(data.domain || '', data.company || '', companyDomain, companyName) && isPersonaEmailDomainMatchingCompany_(emailDom, companyDomain, companyName),
    returnedCompany: data.company || data.domain || '',
    sourceUrl: (Array.isArray(data.sources) && data.sources[0] && data.sources[0].uri) ? sanitizeHttpUrl_(data.sources[0].uri) : '',
    notes: 'Hunter.io (' + (verifRaw || 'score ' + (data.score || 0)) + ')'
  };
}

function callHunterDomainSearch_(apiKey, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !companyDomain || (runtimeState && runtimeState.b2bExhausted['Hunter.io'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function') ? (Number(calculateApiCost_('Hunter.io', 1, 0, 'Hunter.io')) || 0.025) : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });

  const baseUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.hunterDomainSearchUrl) ? APP_CONFIG.hunterDomainSearchUrl : 'https://api.hunter.io/v2/domain-search';
  let res, code, text;
  try {
    res = UrlFetchApp.fetch(baseUrl + '?domain=' + encodeURIComponent(companyDomain) + '&limit=5&type=personal', { method: 'get', headers: { 'X-API-KEY': apiKey, Accept: 'application/json' }, timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterDomainSearch', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Hunter.io', clientName, campaignId, 'HunterDomainSearch network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.errors) {
    handleB2bHttpFailure_('Hunter.io', 'HunterDomainSearch', code, text, parsed.errors ? JSON.stringify(parsed.errors) : '', companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  const emails = Array.isArray(data.emails) ? data.emails : [];
  logB2bUsage_(campaignId, clientName, 'Hunter.io', 'HunterDomainSearch', code, emails.length > 0 ? 1 : 0, emails.length, 'SUCCESS', 'Domain: ' + companyDomain + ' | Contacts: ' + emails.length, reservationId);

  return {
    pattern: String(data.pattern || '').trim(),
    contacts: emails.filter(function(item) { return item && item.value && item.first_name && item.last_name; }).map(function(item) {
      const verifRaw = item.verification && item.verification.status ? String(item.verification.status).trim().toLowerCase() : '';
      let normSt = 'unverified', verifiedFlag = false;
      if (verifRaw === 'valid') { normSt = 'valid'; verifiedFlag = true; }
      else if (verifRaw === 'accept_all') { normSt = 'catch-all'; verifiedFlag = true; }
      else if (verifRaw === 'invalid' || verifRaw === 'disposable') { normSt = 'invalid'; verifiedFlag = true; }
      return {
        provider: 'Hunter.io', discoveryMethod: 'Hunter Domain Search',
        fullName: (String(item.first_name || '').trim() + ' ' + String(item.last_name || '').trim()).trim(),
        title: String(item.position || '').trim(), linkedinUrl: sanitizeHttpUrl_(item.linkedin || ''),
        email: String(item.value || '').trim().toLowerCase(), rawStatus: verifRaw, normalizedStatus: normSt, b2bVerified: verifiedFlag,
        companyMatched: true, returnedCompany: companyName || companyDomain,
        sourceUrl: (Array.isArray(item.sources) && item.sources[0] && item.sources[0].uri) ? sanitizeHttpUrl_(item.sources[0].uri) : '',
        notes: 'Hunter.io domain-search (' + (verifRaw || ('confidence ' + (item.confidence || 0))) + ')'
      };
    })
  };
}

function callPdlPersonEnrich_(apiKey, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || (runtimeState && runtimeState.b2bExhausted['People Data Labs'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function') ? (Number(calculateApiCost_('People Data Labs', 1, 0, 'People Data Labs')) || 0.280) : 0.280;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });

  const enrichUrl = (typeof APP_CONFIG !== 'undefined' && APP_CONFIG.pdlPersonEnrichUrl) ? APP_CONFIG.pdlPersonEnrichUrl : 'https://api.peopledatalabs.com/v5/person/enrich';
  const body = { required: 'emails', min_likelihood: 6 };
  if (params.linkedinUrl) body.profile = params.linkedinUrl;
  if (params.firstName && params.lastName) { body.first_name = params.firstName; body.last_name = params.lastName; }
  else if (params.name) body.name = params.name;
  if (companyName) body.company = companyName;
  if (companyDomain) body.website = companyDomain;

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(enrichUrl, { method: 'post', contentType: 'application/json', headers: { 'X-Api-Key': apiKey, Accept: 'application/json' }, payload: JSON.stringify(body), timeoutSeconds: 30, muteHttpExceptions: true });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'People Data Labs', clientName, campaignId, 'PdlPersonEnrich network error: ' + e.message, false);
    return null;
  }

  if (code === 404) {
    logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', 404, 0, 0, 'MISS', 'No PDL match (0 credits)', reservationId);
    return null;
  }
  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('People Data Labs', 'PdlPersonEnrich', code, text, parsed.error ? JSON.stringify(parsed.error) : '', params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const data = parsed.data || {};
  let candidateWorkEmail = '';
  if (typeof data.work_email === 'string' && data.work_email.indexOf('@') > 0 && data.work_email.indexOf('***') < 0) {
    candidateWorkEmail = data.work_email.trim().toLowerCase();
  } else if (Array.isArray(data.emails)) {
    const wo = data.emails.find(function(e) { return e && e.type === 'work' && typeof e.address === 'string' && e.address.indexOf('@') > 0 && e.address.indexOf('***') < 0; }) ||
      data.emails.find(function(e) { return e && typeof e.address === 'string' && e.address.indexOf('@') > 0 && e.address.indexOf('***') < 0 && !isPersonalEmailDomain_(e.address.split('@')[1]); });
    if (wo) candidateWorkEmail = wo.address.trim().toLowerCase();
  }

  if (data.work_email === true || (typeof data.work_email === 'string' && data.work_email.indexOf('***') >= 0)) {
    handleServiceBypassWarning_(runtimeState, 'People Data Labs', clientName, campaignId, 'PDL Free tier obfuscates emails — Pro key required.', false);
  }
  logB2bUsage_(campaignId, clientName, 'People Data Labs', 'PdlPersonEnrich', code, 1, candidateWorkEmail ? 1 : 0, 'SUCCESS', 'Person: ' + (data.full_name || params.name || '') + ' | Email: ' + (candidateWorkEmail || 'none'), reservationId);
  if (!candidateWorkEmail) return null;

  const liUrl = data.linkedin_url ? sanitizeHttpUrl_('https://' + String(data.linkedin_url).replace(/^https?:\/\//i, '')) : '';
  const emailDom = candidateWorkEmail.split('@')[1];
  return {
    provider: 'People Data Labs', discoveryMethod: 'PDL Person Enrich',
    fullName: String(data.full_name || params.name || '').trim(), title: String(data.job_title || '').trim(),
    linkedinUrl: liUrl, email: candidateWorkEmail, rawStatus: 'pdl_matched', normalizedStatus: 'risky', b2bVerified: false,
    companyMatched: isB2bCompanyMatch_(data.job_company_website || emailDom, data.job_company_name || '', companyDomain, companyName) && isPersonaEmailDomainMatchingCompany_(emailDom, companyDomain, companyName),
    returnedCompany: data.job_company_name || data.job_company_website || '', sourceUrl: liUrl,
    notes: 'PDL work email match (no live SMTP status)'
  };
}

function callCustomB2bEnrich_(apiKey, endpointUrl, params, companyDomain, companyName, campaignId, clientName, runtimeState) {
  if (!apiKey || !endpointUrl || (runtimeState && runtimeState.b2bExhausted['Custom B2B'])) return null;

  const reserveUsd = (typeof calculateApiCost_ === 'function') ? (Number(calculateApiCost_('Custom B2B', 1, 0, 'Custom B2B')) || 0.025) : 0.025;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: reserveUsd });

  let res, code, text;
  try {
    res = UrlFetchApp.fetch(endpointUrl, {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + apiKey, Accept: 'application/json' },
      payload: JSON.stringify({ firstName: params.firstName || '', lastName: params.lastName || '', fullName: params.name || '', domain: companyDomain || '', companyName: companyName || '', title: params.title || '', linkedinUrl: params.linkedinUrl || '' }),
      timeoutSeconds: 30, muteHttpExceptions: true
    });
    code = res.getResponseCode(); text = res.getContentText() || '';
  } catch (e) {
    logB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bEnrich', 500, 0, 0, 'ERROR', 'Network error: ' + e.message.slice(0, 150), reservationId);
    handleServiceBypassWarning_(runtimeState, 'Custom B2B', clientName, campaignId, 'CustomB2bEnrich network error: ' + e.message, false);
    return null;
  }

  let parsed = {};
  try { parsed = JSON.parse(text || '{}'); } catch (e) {}
  if (code < 200 || code >= 300 || parsed.error) {
    handleB2bHttpFailure_('Custom B2B', 'CustomB2bEnrich', code, text, parsed.error, params.name || companyDomain, campaignId, clientName, runtimeState, reservationId);
    return null;
  }

  const email = parsed.email ? String(parsed.email).trim().toLowerCase() : '';
  logB2bUsage_(campaignId, clientName, 'Custom B2B', 'CustomB2bEnrich', code, email ? 1 : 0, email ? 1 : 0, 'SUCCESS', 'Email: ' + (email || 'none'), reservationId);
  if (!email) return null;

  const rawSt = String(parsed.verificationStatus || parsed.status || '').trim().toLowerCase();
  const isVerified = Boolean(parsed.verified === true || rawSt === 'valid' || rawSt === 'verified');
  const normStatus = isVerified ? 'valid' : (rawSt ? normalizeEmailVerificationStatus_(rawSt) : 'risky');
  const emailDom = email.indexOf('@') > 0 ? email.split('@')[1] : '';

  return {
    provider: 'Custom B2B', discoveryMethod: 'Custom B2B API',
    fullName: String(parsed.fullName || params.name || '').trim(), title: String(parsed.title || '').trim(),
    linkedinUrl: sanitizeHttpUrl_(parsed.linkedinUrl || ''), email: email, rawStatus: rawSt, normalizedStatus: normStatus,
    b2bVerified: isVerified || normStatus === 'catch-all' || normStatus === 'invalid',
    companyMatched: isB2bCompanyMatch_(parsed.companyDomain || '', parsed.companyName || '', companyDomain, companyName) && isPersonaEmailDomainMatchingCompany_(emailDom, companyDomain, companyName),
    returnedCompany: parsed.companyName || parsed.companyDomain || '', sourceUrl: sanitizeHttpUrl_(parsed.sourceUrl || ''),
    notes: 'Custom B2B (' + (rawSt || 'matched') + ')'
  };
}

function fetchB2bStage1Discovery_(company, settings, spreadsheet, b2bPlan, searchContext, runtimeState) {
  const empty = { candidates: [], preEnrichedByName: {}, preEnrichedByLinkedIn: {}, verifiedLinkedInUrls: {}, promptSection: '' };
  if (!b2bPlan || !Array.isArray(b2bPlan.providers) || !b2bPlan.providers.length) return empty;

  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  if (!companyDomain) return empty;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return empty;

  const cached = loadPersonaStage1Cache_(campaignId, company, settings);
  if (cached && cached.b2bDiscovery &&
      ((Array.isArray(cached.b2bDiscovery.candidates) && cached.b2bDiscovery.candidates.length > 0) ||
       cached.b2bDiscovery.promptSection)) {
    return Object.assign({}, cached.b2bDiscovery, { fromRetryCache: true });
  }

  const maxPersonas = Math.max(1, Math.min(5, Number(settings && settings['Personas Per Company']) || 2));
  const hasSearchResults = Boolean(searchContext && searchContext.linkedinResults && searchContext.linkedinResults.length > 0);
  const apolloEntry = b2bPlan.providers.find(function(p) { return p.name === 'Apollo.io'; });
  const hunterEntry = b2bPlan.providers.find(function(p) { return p.name === 'Hunter.io'; });

  function cachePreEnriched(matchObj) {
    if (!matchObj) return;
    if (matchObj.fullName) empty.preEnrichedByName[normalizePersonaName_(matchObj.fullName)] = matchObj;
    if (matchObj.linkedinUrl) {
      const nLi = normalizeLinkedInUrl_(matchObj.linkedinUrl);
      if (nLi) { empty.preEnrichedByLinkedIn[nLi] = matchObj; empty.verifiedLinkedInUrls[nLi] = true; }
    }
  }

  if (apolloEntry && !(runtimeState && runtimeState.b2bExhausted['Apollo.io'])) {
    const rawPeople = callApolloPeopleSearch_(apolloEntry.key, companyDomain, settings['Persona Titles'] || '', campaignId, clientName, runtimeState);
    if (rawPeople.length > 0) {
      const sorted = rawPeople.slice().sort(function(a, b) { return (b.has_email ? 1 : 0) - (a.has_email ? 1 : 0); });
      if (!hasSearchResults) {
        const promptLines = ['Verified Current Decision-Makers Enriched from Apollo.io:'];
        sorted.slice(0, maxPersonas).forEach(function(p) {
          if (!p || !p.id) return;
          const fullLabel = p.name || ((p.first_name || '') + ' ' + (p.last_name || '')).trim();
          const match = callApolloPeopleMatch_(apolloEntry.key, { apolloId: p.id, name: fullLabel }, companyDomain, companyName, campaignId, clientName, runtimeState);
          if (match && match.companyMatched && match.fullName) {
            cachePreEnriched(match);
            empty.candidates.push(match);
            promptLines.push('• ' + match.fullName + (match.title ? (' | Title: ' + match.title) : '') + (match.linkedinUrl ? (' | LinkedIn: ' + match.linkedinUrl) : ''));
          }
        });
        if (empty.candidates.length > 0) empty.promptSection = promptLines.join('\n');
      } else {
        const roleHints = ['Apollo.io Current Employee Signals (0-Credit Role & Email Availability):'];
        sorted.slice(0, 6).forEach(function(p) {
          if (p && (p.first_name || p.name)) {
            roleHints.push('• First Name: ' + (p.first_name || p.name) + (p.title ? (' | Title: ' + p.title) : '') + ' | Work Email Available: ' + (p.has_email ? 'Yes' : 'No'));
          }
        });
        empty.promptSection = roleHints.join('\n');
      }
      if (empty.candidates.length > 0 || empty.promptSection) {
        savePersonaStage1Cache_(campaignId, company, settings, { b2bDiscovery: empty });
        return empty;
      }
    }
  }

  if (!hasSearchResults && hunterEntry && !(runtimeState && runtimeState.b2bExhausted['Hunter.io'])) {
    const domRes = callHunterDomainSearch_(hunterEntry.key, companyDomain, companyName, campaignId, clientName, runtimeState);
    if (domRes && domRes.contacts && domRes.contacts.length > 0) {
      const promptLines = ['Verified Corporate Contacts from Hunter.io Domain Search:'];
      if (domRes.pattern) promptLines.push('• Verified Domain Pattern: ' + domRes.pattern + '@' + companyDomain);
      domRes.contacts.forEach(function(c, idx) {
        cachePreEnriched(c);
        if (idx < maxPersonas) {
          empty.candidates.push(c);
          promptLines.push('• ' + c.fullName + (c.title ? (' | Title: ' + c.title) : '') + (c.linkedinUrl ? (' | LinkedIn: ' + c.linkedinUrl) : '') + (c.email ? (' | Email: ' + c.email) : ''));
        }
      });
      empty.promptSection = promptLines.join('\n');
      if (empty.candidates.length > 0 || empty.promptSection) {
        savePersonaStage1Cache_(campaignId, company, settings, { b2bDiscovery: empty });
      }
    }
  }
  return empty;
}

function lookupEmailInB2bProviders_(persona, companyDomain, companyName, settings, b2bPlan, b2bDiscovery, runtimeState, domainPatternMemory) {
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || '');
  const normName = normalizePersonaName_(persona.name || '');
  const cachedMatch = (b2bDiscovery && b2bDiscovery.preEnrichedByLinkedIn && normLi && b2bDiscovery.preEnrichedByLinkedIn[normLi]) ||
    (b2bDiscovery && b2bDiscovery.preEnrichedByName && normName && b2bDiscovery.preEnrichedByName[normName]) || null;
  if (cachedMatch && cachedMatch.email && cachedMatch.companyMatched) return cachedMatch;
  if (!b2bPlan || !Array.isArray(b2bPlan.providers) || !b2bPlan.providers.length) return null;

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';
  if (!clientName) return null;

  const tok = extractFirstAndLastTokens_(persona.name || '');
  const params = { name: persona.name || '', firstName: tok ? tok.first : '', lastName: tok ? tok.lastHyphen : '', title: persona.title || '', linkedinUrl: persona.linkedinUrl || '' };

  let bestUnverified = null;
  for (let i = 0; i < b2bPlan.providers.length; i++) {
    const prov = b2bPlan.providers[i];
    if ((runtimeState && runtimeState.b2bExhausted[prov.name]) || (cachedMatch && cachedMatch.provider === prov.name)) continue;

    let res = null;
    if (prov.name === 'Apollo.io') res = callApolloPeopleMatch_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
    else if (prov.name === 'Hunter.io') {
      res = callHunterEmailFinder_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
      // 1-time per-company Domain Search rescue (learns verified pattern + active contacts before falling to PDL / blind guessing)
      if ((!res || !res.email) && companyDomain && !(runtimeState && runtimeState.b2bExhausted['Hunter.io'])) {
        const hasProvenNow = Boolean(
          domainPatternMemory && domainPatternMemory[companyDomain] &&
          domainPatternMemory[companyDomain].validPatterns &&
          Object.keys(domainPatternMemory[companyDomain].validPatterns).length > 0
        );
        const checkedMap = runtimeState ? (runtimeState.hunterDomainChecked = runtimeState.hunterDomainChecked || {}) : {};
        if (!hasProvenNow && !checkedMap[companyDomain]) {
          checkedMap[companyDomain] = true;
          const domRes = callHunterDomainSearch_(prov.key, companyDomain, companyName, campaignId, clientName, runtimeState);
          if (domRes) {
            const parsedPat = parseHunterEmailPattern_(domRes.pattern);
            if (parsedPat && domainPatternMemory) {
              if (!domainPatternMemory[companyDomain]) {
                domainPatternMemory[companyDomain] = { validPatterns: {}, unverifiedPatterns: {}, invalidPatterns: {}, invalidEmails: {} };
              }
              domainPatternMemory[companyDomain].validPatterns[parsedPat] =
                (domainPatternMemory[companyDomain].validPatterns[parsedPat] || 0) + 1;
            }
            if (Array.isArray(domRes.contacts)) {
              domRes.contacts.forEach(function(c) {
                if (!c || !c.email) return;
                if (b2bDiscovery) {
                  if (c.fullName && b2bDiscovery.preEnrichedByName) {
                    b2bDiscovery.preEnrichedByName[normalizePersonaName_(c.fullName)] = c;
                  }
                  if (c.linkedinUrl && b2bDiscovery.preEnrichedByLinkedIn) {
                    const cLi = normalizeLinkedInUrl_(c.linkedinUrl);
                    if (cLi) b2bDiscovery.preEnrichedByLinkedIn[cLi] = c;
                  }
                }
                const cNormLi = c.linkedinUrl ? normalizeLinkedInUrl_(c.linkedinUrl) : '';
                const cNormName = c.fullName ? normalizePersonaName_(c.fullName) : '';
                if (!res && ((normLi && cNormLi && cNormLi === normLi) || (normName && cNormName && cNormName === normName))) {
                  res = c;
                }
              });
            }
          }
        }
      }
    }
    else if (prov.name === 'People Data Labs') res = callPdlPersonEnrich_(prov.key, params, companyDomain, companyName, campaignId, clientName, runtimeState);
    else if (prov.name.toLowerCase().indexOf('custom') >= 0) res = callCustomB2bEnrich_(prov.key, prov.endpoint, params, companyDomain, companyName, campaignId, clientName, runtimeState);

    if (!res || !res.email || !res.companyMatched) continue;
    if (res.b2bVerified) return res;
    if (!bestUnverified) bestUnverified = res;
  }
  return bestUnverified;
}

// ============================================================================
// 4. EMAIL DISCOVERY WATERFALL & CONFIGURED EMAIL VERIFIER
// ============================================================================

function prepareEmailIntelligence_(persona, company, settings, spreadsheet, suppressionRules, searchContext, domainPatternMemory, b2bPlan, b2bDiscovery, runtimeState) {
  let candidate = String(persona.businessEmail || persona.email || '').trim().toLowerCase();
  let method = String(persona.emailDiscoveryMethod || (candidate ? 'Public web source' : 'Not Found')).trim();
  let sourceUrl = sanitizeHttpUrl_(persona.emailSourceUrl || '');
  if (!sourceUrl && searchContext && searchContext.emailFormatSourceUrl && /pattern/i.test(method)) sourceUrl = searchContext.emailFormatSourceUrl;

  const companyName = String((company && (company['Company name'] || company['Company Name'])) || '').trim();
  const companyDomain = extractPersonaDomainFromUrl_((company && (company['Domain'] || company['Website'])) || '');
  const domainStats = (domainPatternMemory && companyDomain && domainPatternMemory[companyDomain]) ? domainPatternMemory[companyDomain] : null;
  const hasProvenDomainPattern = Boolean(domainStats && domainStats.validPatterns && Object.keys(domainStats.validPatterns).length > 0);
  const todayIso = formatPersonaIsoDate_(new Date(), spreadsheet);

  if (!candidate && persona.name && companyDomain) {
    const tok = extractFirstAndLastTokens_(persona.name);
    if (tok) {
      const validList = hasProvenDomainPattern ? Object.keys(domainStats.validPatterns).sort(function(a, b) { return domainStats.validPatterns[b] - domainStats.validPatterns[a]; }) : [];
      candidate = buildEmailFromPattern_(validList[0] || 'first.last', tok, companyDomain, false);
      if (candidate && method === 'Not Found') method = 'Pattern Match';
    }
  }

  let normalizedMethod = /inferred/i.test(method) ? 'Pattern Match' : method;
  const isPublishedEmail = /publish|public|biography/i.test(normalizedMethod) && Boolean(sourceUrl);
  if (candidate && !isPublishedEmail && /pattern/i.test(normalizedMethod) && !extractFirstAndLastTokens_(persona.name || '')) {
    candidate = '';
    normalizedMethod = 'Not Found';
  }
  const rules = suppressionRules || { domains: [], emails: [] };
  const rolePrefixes = ['info@', 'support@', 'sales@', 'admin@', 'billing@', 'contact@', 'help@', 'office@', 'jobs@', 'careers@'];

  const verifierProviderName = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
  const hasActiveVerifier = Boolean(verifierProviderName && verifierProviderName.toLowerCase() !== 'none' && !(runtimeState && runtimeState.verifierExhausted) && resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false }));
  const hasB2bProviders = Boolean(b2bPlan && Array.isArray(b2bPlan.providers) && b2bPlan.providers.length > 0);

  const invalidVerifiedEmails = [];
  const invalidSeen = {};
  function trackInvalidEmail(em, reason) {
    const cleanEm = String(em || '').trim().toLowerCase();
    if (!cleanEm || invalidSeen[cleanEm] || cleanEm.indexOf('@') < 1) return;
    if (isPersonalEmailDomain_(cleanEm.slice(cleanEm.lastIndexOf('@') + 1))) return;
    invalidSeen[cleanEm] = true;
    invalidVerifiedEmails.push({ email: cleanEm, reason: reason || (verifierProviderName + ': invalid') });
  }

  function buildFinalInfo(finalEmail, finalDomain, finalMethod, finalSource, finalStatus, finalProv, finalNotes, rescuedFlag, b2bFlag) {
    const conf = titleCaseSignal_(persona.emailIdentityConfidence) || ((companyDomain && finalDomain && isPersonaEmailDomainMatchingCompany_(finalDomain, companyDomain, companyName)) ? 'High' : 'Medium');
    let queueSt = 'Ready for Review', isBlocked = false, autoSuppress = false, notes = finalNotes || '';
    if (finalStatus === 'invalid') {
      queueSt = 'Email Verification Failed';
      isBlocked = true;
      autoSuppress = Boolean(finalProv && finalProv !== 'None' && finalProv !== 'Syntax Check');
      if (autoSuppress) trackInvalidEmail(finalEmail, notes || (finalProv + ': invalid'));
      notes = (notes || 'Reported invalid') + ' — Auto-rejected & suppressed.';
    } else if (finalStatus === 'catch-all' || finalStatus === 'risky') {
      notes = (rescuedFlag ? ('Alternate pattern (' + finalEmail + ') — ') : '') + 'Soft Warning: Status is ' + finalStatus + (notes ? (' (' + notes + ')') : '') + '. Queued for review.';
    } else if (finalStatus === 'unverified') {
      notes = notes || 'Unverified (no active SMTP verifier or exhausted credits) — Needs Review before sending.';
    }
    return {
      businessEmail: finalEmail, emailDomain: finalDomain, emailSourceUrl: finalSource, emailDiscoveryMethod: finalMethod,
      emailVerificationStatus: finalStatus, emailVerificationDate: todayIso,
      emailVerificationProvider: finalProv || verifierProviderName || 'None', emailIdentityConfidence: conf,
      emailVerificationNotes: notes, queueStatus: queueSt, country: persona.country || '',
      isBlockedOrInvalid: isBlocked, shouldAutoSuppress: autoSuppress, invalidVerifiedEmails: invalidVerifiedEmails,
      rescuedByFallback: Boolean(rescuedFlag), b2bMatched: Boolean(b2bFlag)
    };
  }

  let activeEmail = candidate;
  let activeDomain = (activeEmail && activeEmail.indexOf('@') > 0) ? activeEmail.slice(activeEmail.lastIndexOf('@') + 1) : companyDomain;

  if (activeEmail) {
    if (isPersonalEmailDomain_(activeDomain)) {
      return {
        businessEmail: '', emailDomain: activeDomain, emailSourceUrl: sourceUrl, emailDiscoveryMethod: normalizedMethod,
        emailVerificationStatus: 'invalid', emailVerificationDate: '', emailVerificationProvider: '',
        emailIdentityConfidence: 'None', emailVerificationNotes: 'Personal domain rejected; professional domain required.',
        queueStatus: 'Email Research Required', country: persona.country || '',
        isBlockedOrInvalid: true, shouldAutoSuppress: false, invalidVerifiedEmails: [], rescuedByFallback: false, b2bMatched: false
      };
    }
    const isRole = rolePrefixes.some(function(pre) { return activeEmail.indexOf(pre) === 0; });
    const isSup = Boolean((rules.emails && rules.emails.indexOf(activeEmail) >= 0) || (activeDomain && rules.domains && rules.domains.indexOf(activeDomain) >= 0));
    if (isRole || isSup) {
      return {
        businessEmail: activeEmail, emailDomain: activeDomain, emailSourceUrl: sourceUrl, emailDiscoveryMethod: normalizedMethod,
        emailVerificationStatus: isSup ? 'invalid' : 'unverified', emailVerificationDate: todayIso,
        emailVerificationProvider: verifierProviderName || 'None', emailIdentityConfidence: 'Low',
        emailVerificationNotes: isRole ? 'Skipped API checks: role-based email blocked by Suppression Guard.' : 'Skipped API checks: email/domain already blocked in Lists & Settings.',
        queueStatus: 'Email Verification Failed', country: persona.country || '',
        isBlockedOrInvalid: true, shouldAutoSuppress: false, invalidVerifiedEmails: [], rescuedByFallback: false, b2bMatched: false
      };
    }
  }

  // PATH 1: Stage 1 pre-enriched B2B hit
  const normLi = normalizeLinkedInUrl_(persona.linkedinUrl || '');
  const normName = normalizePersonaName_(persona.name || '');
  const preB2b = (b2bDiscovery && b2bDiscovery.preEnrichedByLinkedIn && normLi && b2bDiscovery.preEnrichedByLinkedIn[normLi]) ||
    (b2bDiscovery && b2bDiscovery.preEnrichedByName && normName && b2bDiscovery.preEnrichedByName[normName]) || null;
  if (preB2b && preB2b.email && preB2b.companyMatched) {
    const preDom = preB2b.email.slice(preB2b.email.lastIndexOf('@') + 1);
    if (preB2b.b2bVerified) {
      if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, preDom, persona.name, preB2b.email, preB2b.normalizedStatus);
      return buildFinalInfo(preB2b.email, preDom, preB2b.discoveryMethod, sourceUrl || preB2b.sourceUrl, preB2b.normalizedStatus, preB2b.provider, preB2b.notes, false, true);
    }
    activeEmail = preB2b.email; activeDomain = preDom; method = preB2b.discoveryMethod;
    if (!sourceUrl && preB2b.sourceUrl) sourceUrl = preB2b.sourceUrl;
    if (hasActiveVerifier) {
      const vRes = callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
      if (vRes.configured) {
        const vStatus = normalizeEmailVerificationStatus_(vRes.status);
        if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, vStatus);
        return buildFinalInfo(activeEmail, activeDomain, method, sourceUrl, vStatus, vRes.provider, vRes.notes, false, true);
      }
    }
    return buildFinalInfo(activeEmail, activeDomain, method, sourceUrl, preB2b.normalizedStatus || 'risky', preB2b.provider, preB2b.notes, false, true);
  }

  // PATH 2: Published Email OR Proven Domain-Pattern Memory + Email Verifier (Cheapest First)
  let alreadyVerifiedInvalid = false;
  let alreadyVerifiedInvalidNotes = '';
  if (activeEmail && /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(activeEmail) && hasActiveVerifier && (isPublishedEmail || hasProvenDomainPattern)) {
    const vRes = callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
    if (vRes.configured) {
      const vStatus = normalizeEmailVerificationStatus_(vRes.status);
      if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, vStatus);
      if (vStatus === 'valid' || vStatus === 'catch-all' || vStatus === 'risky') {
        return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, vStatus, vRes.provider, vRes.notes, false, false);
      }
      if (vStatus === 'invalid') {
        alreadyVerifiedInvalid = true;
        alreadyVerifiedInvalidNotes = vRes.notes || (vRes.provider + ': invalid');
        trackInvalidEmail(activeEmail, alreadyVerifiedInvalidNotes);
      }
    }
  }

  // PATH 3: Optional B2B DB Lookup
  if (hasB2bProviders && companyDomain) {
    const b2bMatch = lookupEmailInB2bProviders_(persona, companyDomain, companyName, settings, b2bPlan, b2bDiscovery, runtimeState, domainPatternMemory);
    if (b2bMatch && b2bMatch.email) {
      const b2bDom = b2bMatch.email.slice(b2bMatch.email.lastIndexOf('@') + 1);
      const b2bSource = sourceUrl || b2bMatch.sourceUrl || '';
      if (b2bMatch.b2bVerified) {
        if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, b2bDom, persona.name, b2bMatch.email, b2bMatch.normalizedStatus);
        return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, b2bMatch.normalizedStatus, b2bMatch.provider, b2bMatch.notes, false, true);
      }
      if (hasActiveVerifier && !(runtimeState && runtimeState.verifierExhausted)) {
        const vRes = callConfiguredEmailVerifier_(b2bMatch.email, settings, spreadsheet, runtimeState);
        if (vRes.configured) {
          const vStatus = normalizeEmailVerificationStatus_(vRes.status);
          if (domainPatternMemory) recordDomainPatternOutcome_(domainPatternMemory, b2bDom, persona.name, b2bMatch.email, vStatus);
          return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, vStatus, vRes.provider, b2bMatch.notes + ' -> ' + vRes.notes, false, true);
        }
      }
      return buildFinalInfo(b2bMatch.email, b2bDom, b2bMatch.discoveryMethod, b2bSource, b2bMatch.normalizedStatus || 'risky', b2bMatch.provider, b2bMatch.notes + ' (No SMTP verifier — Needs Review)', false, true);
    }
  }

  // PATH 4: Pattern Fallback + Verifier (+ 1-Retry Alternate) or Safe Unverified Hold
  if (!activeEmail) {
    return {
      businessEmail: '', emailDomain: '', emailSourceUrl: sourceUrl, emailDiscoveryMethod: 'Not Found',
      emailVerificationStatus: '', emailVerificationDate: '', emailVerificationProvider: '',
      emailIdentityConfidence: 'None', emailVerificationNotes: 'No suitable business email found.',
      queueStatus: 'Email Research Required', country: persona.country || '',
      isBlockedOrInvalid: true, shouldAutoSuppress: false, invalidVerifiedEmails: invalidVerifiedEmails, rescuedByFallback: false, b2bMatched: false
    };
  }
  if (!activeDomain || !/^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/.test(activeEmail)) {
    return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, 'invalid', verifierProviderName || 'Syntax Check', 'Email syntax invalid.', false, false);
  }

  if (hasActiveVerifier && !(runtimeState && runtimeState.verifierExhausted)) {
    const latestDomainStats = (domainPatternMemory && activeDomain && domainPatternMemory[activeDomain])
      ? domainPatternMemory[activeDomain]
      : domainStats;
    const validPatternKeys = (latestDomainStats && latestDomainStats.validPatterns)
      ? Object.keys(latestDomainStats.validPatterns).sort(function(a, b) {
        return latestDomainStats.validPatterns[b] - latestDomainStats.validPatterns[a];
      })
      : [];
    const hasLiveProven = validPatternKeys.length > 0;

    // If Path 3 (e.g. Hunter Domain Search) discovered a proven pattern, switch before spending a verifier credit
    if (!alreadyVerifiedInvalid && !isPublishedEmail && hasLiveProven && /pattern/i.test(normalizedMethod)) {
      const tokForProven = extractFirstAndLastTokens_(persona.name || '');
      if (tokForProven) {
        const provenCand = buildEmailFromPattern_(validPatternKeys[0], tokForProven, activeDomain, false);
        const alreadyBad = Boolean(
          (rules.emails && rules.emails.indexOf(provenCand) >= 0) ||
          (latestDomainStats.invalidEmails && latestDomainStats.invalidEmails[provenCand])
        );
        if (provenCand && !alreadyBad) {
          activeEmail = provenCand;
        }
      }
    }

    let verifier = alreadyVerifiedInvalid
      ? { configured: true, status: 'invalid', subStatus: '', provider: verifierProviderName, notes: alreadyVerifiedInvalidNotes || (verifierProviderName + ': invalid') }
      : callConfiguredEmailVerifier_(activeEmail, settings, spreadsheet, runtimeState);
    let normalizedStatus = normalizeEmailVerificationStatus_(verifier.configured ? verifier.status : 'unverified');
    let rescuedByFallback = false;

    if (domainPatternMemory && verifier.configured && !alreadyVerifiedInvalid) {
      recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, activeEmail, normalizedStatus);
    }
    if (verifier.configured && normalizedStatus === 'invalid') {
      trackInvalidEmail(activeEmail, verifier.notes);
    }

    const deadMx = { 'no_dns_entries': true, 'mx_not_found': true, 'domain_not_found': true, 'disposable': true, 'toxic': true };
    if (verifier.configured && normalizedStatus === 'invalid' && !deadMx[String(verifier.subStatus || '').toLowerCase()] &&
        /pattern/i.test(normalizedMethod) && !(runtimeState && runtimeState.verifierExhausted)) {
      const alternates = buildAlternateEmailCandidates_(persona.name, activeDomain, activeEmail, latestDomainStats, rules);
      const maxAltTries = hasLiveProven ? 1 : 2;
      for (let aIdx = 0; aIdx < Math.min(maxAltTries, alternates.length); aIdx++) {
        if (runtimeState && runtimeState.verifierExhausted) break;
        const altEmail = alternates[aIdx];
        const altVerifier = callConfiguredEmailVerifier_(altEmail, settings, spreadsheet, runtimeState);
        const altStatus = normalizeEmailVerificationStatus_(altVerifier.configured ? altVerifier.status : 'unverified');
        if (domainPatternMemory && altVerifier.configured) recordDomainPatternOutcome_(domainPatternMemory, activeDomain, persona.name, altEmail, altStatus);
        if (altStatus === 'valid' || altStatus === 'catch-all' || altStatus === 'risky') {
          activeEmail = altEmail; verifier = altVerifier; normalizedStatus = altStatus; rescuedByFallback = true;
          break;
        } else if (altStatus === 'invalid') {
          trackInvalidEmail(altEmail, altVerifier.notes);
          activeEmail = altEmail; verifier = altVerifier; normalizedStatus = 'invalid';
        } else {
          break;
        }
      }
    }
    return buildFinalInfo(activeEmail, activeDomain, normalizedMethod, sourceUrl, normalizedStatus, verifier.provider || verifierProviderName, verifier.notes, rescuedByFallback, false);
  }

  return buildFinalInfo(
    activeEmail, activeDomain, normalizedMethod, sourceUrl, 'unverified',
    verifierProviderName === 'None' ? 'None' : (verifierProviderName + ' (Bypassed)'),
    verifierProviderName === 'None' ? 'No Email Verifier or B2B DB match — held as unverified / Needs Review.' : 'Email Verifier bypassed (unconfigured or out of credits) — held as unverified / Needs Review.',
    false, false
  );
}

function callConfiguredEmailVerifier_(email, settings, spreadsheet, runtimeState) {
  const provider = String(settings['Email Verification Provider'] || 'ZeroBounce').trim();
  if (provider === 'None') {
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Email verification set to None.' };
  }
  const campaignId = settings['Campaign ID'] || '';
  const clientName = settings['Department'] || '';
  if (!clientName) {
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Client / Owner unresolved — verification skipped.' };
  }
  if (runtimeState && runtimeState.verifierExhausted) {
    return { configured: false, outOfCredits: true, status: 'unverified', subStatus: '', provider: provider, notes: provider + ' bypassed (out of credits or unavailable).' };
  }

  const apiKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false });
  if (!apiKey) {
    handleServiceBypassWarning_(runtimeState, provider, clientName, campaignId, 'No verifier API key configured — held as unverified.', false);
    if (runtimeState) runtimeState.verifierExhausted = true;
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Verifier key not set; held as unverified.' };
  }

  const p = provider.toLowerCase();
  let url = '', reqOpts = { method: 'get', timeoutSeconds: 30, muteHttpExceptions: true }, svcLabel = provider;
  if (p.indexOf('zerobounce') >= 0) {
    svcLabel = 'ZeroBounce';
    url = 'https://api.zerobounce.net/v2/validate?api_key=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email) + '&ip_address=';
  } else if (p.indexOf('millionverifier') >= 0) {
    svcLabel = 'MillionVerifier';
    url = 'https://api.millionverifier.com/api/v3/?api=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email);
  } else if (p.indexOf('neverbounce') >= 0) {
    svcLabel = 'NeverBounce';
    url = 'https://api.neverbounce.com/v4/single/check?key=' + encodeURIComponent(apiKey) + '&email=' + encodeURIComponent(email);
  } else if (p.indexOf('custom') >= 0) {
    svcLabel = 'Custom HTTPS';
    const customEp = String(settings['Email Verification Endpoint'] || '').trim();
    if (!customEp || !/^https:\/\//i.test(customEp)) {
      handleServiceBypassWarning_(runtimeState, svcLabel, clientName, campaignId, 'Custom HTTPS endpoint missing or invalid — held as unverified.', false);
      if (runtimeState) runtimeState.verifierExhausted = true;
      return { configured: false, status: 'unverified', subStatus: '', provider: 'Custom HTTPS', notes: 'Custom HTTPS endpoint missing; queued unverified.' };
    }
    url = customEp + (customEp.indexOf('?') >= 0 ? '&' : '?') + 'email=' + encodeURIComponent(email);
    reqOpts = { method: 'get', headers: { Authorization: 'Bearer ' + apiKey }, timeoutSeconds: 30, muteHttpExceptions: true };
  } else {
    handleServiceBypassWarning_(runtimeState, provider, clientName, campaignId, 'Verifier not mapped — held as unverified.', false);
    return { configured: false, status: 'unverified', subStatus: '', provider: provider, notes: 'Verifier not mapped; queued unverified.' };
  }

  const verifReserveUsd = (typeof calculateApiCost_ === 'function')
    ? (Number(calculateApiCost_(svcLabel, 1, 0, svcLabel)) || 0.01)
    : 0.01;
  let reservationId = '';
  if (typeof checkApiBudgetGuardrails_ === 'function') {
    reservationId = checkApiBudgetGuardrails_(campaignId, clientName, { reserveUsd: verifReserveUsd });
  }

  function logVerif(svcName, code, statusStr, detailsText) {
    if (typeof logApiUsage_ === 'function') {
      logApiUsage_({ campaignId: campaignId, clientName: clientName, serviceName: svcName, operation: 'EmailVerification', httpStatus: code, inputUnits: statusStr === 'SUCCESS' ? 1 : 0, outputUnits: 0, status: statusStr, details: detailsText, modelName: svcName, reservationId: reservationId });
    } else if (reservationId && typeof releaseApiBudgetReservation_ === 'function') {
      releaseApiBudgetReservation_(campaignId, clientName, reservationId);
    }
  }

  try {
    const response = UrlFetchApp.fetch(url, reqOpts);
    const code = response.getResponseCode();
    const text = response.getContentText() || '';
    let body = {};
    try { body = JSON.parse(text || '{}'); } catch (e) {}

    const errMsg = body.error || body.message ||
      (svcLabel === 'NeverBounce' && body.status && body.status !== 'success' ? body.status : '') ||
      (svcLabel === 'MillionVerifier' && String(body.result || '').toLowerCase() === 'error' ? (body.errorcode || 'MillionVerifier error') : '');

    const isErr = code >= 300 ||
      Boolean(body.error) ||
      (svcLabel === 'NeverBounce' && String(body.status || '').toLowerCase() !== 'success') ||
      (svcLabel === 'MillionVerifier' && String(body.result || '').toLowerCase() === 'error');

    if (isErr) {
      const exhausted = isCreditExhaustedResponse_(code, text, errMsg);
      logVerif(svcLabel, code, exhausted ? 'OUT_OF_CREDITS' : 'ERROR', String(errMsg || text).slice(0, 180));
      if (runtimeState) {
        if (exhausted || code === 401 || code === 403) runtimeState.verifierExhausted = true;
        handleServiceBypassWarning_(runtimeState, svcLabel, clientName, campaignId, 'HTTP ' + code + ': ' + String(errMsg || text).slice(0, 130), exhausted, (!exhausted && (code === 401 || code === 403)) ? 'AUTH_FAILED' : undefined);
      }
      return { configured: !exhausted, outOfCredits: exhausted, status: 'unverified', subStatus: '', provider: svcLabel, notes: exhausted ? (svcLabel + ' out of credits — bypassed.') : (svcLabel + ' bypassed (HTTP ' + code + ')') };
    }

    const rawSt = String(body.status || body.result || 'unverified').toLowerCase();
    const subSt = String(body.sub_status || body.subresult || '').toLowerCase();
    logVerif(svcLabel, code, 'SUCCESS', 'Email: ' + email + ' | Status: ' + rawSt + (subSt ? (' (' + subSt + ')') : ''));

    return {
      configured: true, status: normalizeEmailVerificationStatus_(rawSt), subStatus: subSt,
      provider: svcLabel, notes: svcLabel + ': ' + rawSt + (subSt ? (' (' + subSt + ')') : '')
    };
  } catch (err) {
    if (String(err && err.message ? err.message : err).indexOf('RUNAWAY LOOP ABORTED') >= 0) throw err;
    logVerif(svcLabel, 500, 'ERROR', err.toString().slice(0, 180));
    handleServiceBypassWarning_(runtimeState, svcLabel, clientName, campaignId, 'Verification request error: ' + err.message, false);
    return { configured: true, status: 'unverified', subStatus: '', provider: svcLabel, notes: 'Verification request error: ' + err.message };
  }
}

// ============================================================================
// 5. CREDENTIAL RESOLVERS, PRE-RUN AUDIT GATES & SUPPRESSION / GROUNDING CONFIG
// ============================================================================

function isValidPersonaSecretValue_(val) {
  if (typeof isStudioValidSecretValue_ === 'function') return isStudioValidSecretValue_(val);
  const s = String(val || '').trim();
  if (!s) return false;
  const upper = s.toUpperCase();
  if (upper.indexOf('PASTE_') >= 0 || upper.indexOf('PASTE ') >= 0) return false;
  if (upper.indexOf('CONFIGURED IN SCRIPT PROPERTIES') >= 0) return false;
  if (upper.indexOf('(PROTECTED)') >= 0 || (upper.indexOf('PROTECTED') >= 0 && s.length < 35)) return false;
  if (upper === 'PLACEHOLDER' || upper === 'NONE' || upper === 'NULL' || upper === 'UNDEFINED') return false;
  return true;
}

function isValidVerifierKeyValue_(val) {
  return isValidPersonaSecretValue_(val);
}

function resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName) {
  const keys = Array.isArray(candidateKeys) ? candidateKeys : [candidateKeys];
  const cleanClient = String(clientName || '').trim();
  if (!cleanClient) return { key: '', expectedProperty: keys[0] || '' };

  const isLocal = isPersonaLocalAgencyClient_(cleanClient);
  const prefix = isLocal ? '' : ('CLIENT_' + cleanClient.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '') + '_');
  const expectedProperty = prefix + (keys[0] || '');
  const sp = PropertiesService.getScriptProperties().getProperties();

  for (let i = 0; i < keys.length; i++) {
    const rawProp = prefix + keys[i];
    const normTarget = rawProp.toUpperCase().replace(/[^A-Z0-9]/g, '');
    for (let k in sp) {
      if (isLocal && String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
      if (k.toUpperCase().replace(/[^A-Z0-9]/g, '') === normTarget && isValidPersonaSecretValue_(sp[k])) {
        return { key: String(sp[k]).trim(), expectedProperty: expectedProperty };
      }
    }
  }
  return { key: '', expectedProperty: expectedProperty };
}

function resolveVerifiedPersonaClientName_(spreadsheet, campaignId, settings) {
  const supplied = (settings && settings['Department']) ? String(settings['Department']).trim() : '';
  if (typeof resolveCampaignClientName_ === 'function') {
    return resolveCampaignClientName_(campaignId || '', supplied, spreadsheet, { throwOnUnresolved: true, throwOnMismatch: true });
  }
  if (!supplied) throw new Error('Cannot resolve ownership for campaign "' + (campaignId || '') + '": missing Department.');
  return supplied;
}

function validatePersonaPreRunGuardrails_(spreadsheet, campaignId, settings, options) {
  const opts = options || {};
  const clientName = resolveVerifiedPersonaClientName_(spreadsheet, campaignId, settings);
  if (settings && !settings['Department']) settings['Department'] = clientName;

  if (typeof checkApiBudgetGuardrails_ === 'function') {
    checkApiBudgetGuardrails_(campaignId, clientName, { reserveBudget: false });
  }

  if (opts.requireAi !== false) {
    const aiProv = String((settings && settings['AI Provider']) || 'GEMINI').toUpperCase();
    const aiKeyProp = aiProv.indexOf('OPENAI') >= 0 ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY';
    if (typeof resolveClientScopedSecret_ === 'function') {
      const aiRes = resolveClientScopedSecret_([aiKeyProp], { campaignId: campaignId, clientName: clientName }, { serviceLabel: aiProv + ' AI', throwOnMissing: true, spreadsheet: spreadsheet });
      if (!aiRes.key) throw new Error('Missing ' + aiRes.expectedProperty + ' in Script Properties for "' + clientName + '".');
    } else {
      const fallbackAiKey = resolvePersonaStandaloneScriptSecret_([aiKeyProp], clientName);
      if (!fallbackAiKey.key) throw new Error('Missing ' + fallbackAiKey.expectedProperty + ' in Script Properties for "' + clientName + '".');
    }
  }

  if (opts.strictVerifier) {
    const verifierProvider = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
    if (verifierProvider !== 'None') {
      const vKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: true });
      if (!vKey) throw new Error('Missing ' + verifierProvider + ' API key for "' + clientName + '".');
      if (verifierProvider.toLowerCase().indexOf('custom') >= 0) {
        const endpoint = String((settings && settings['Email Verification Endpoint']) || '').trim();
        if (!endpoint || !/^https:\/\//i.test(endpoint)) {
          throw new Error('Custom HTTPS email verifier for "' + clientName + '" requires a valid https:// Email Verification Endpoint.');
        }
      }
    }
  }
}

function isCreditExhaustedResponse_(httpCode, responseText, parsedErrorText) {
  if (httpCode === 402) return true;
  const msg = (String(responseText || '') + ' ' + String(parsedErrorText || '')).toLowerCase();
  return /(out of credits|no credits|0 credits|credits remaining[:\s]*0|no remaining credits|insufficient credits|credit limit|credits exhausted|quota exceeded|out of searches|plan limit|monthly limit|monthly quota|daily limit|limit reached|exceeded your|balance is 0|not enough credits|payment required|insufficient balance|upgrade your plan)/i.test(msg);
}

function resolveSearchProviderSecret_(spreadsheet, settings, searchProviderName) {
  const pLow = String(searchProviderName || '').toLowerCase();
  let candidateKeys = [];
  if (pLow.indexOf('searchapi') >= 0) candidateKeys = ['SEARCHAPI_API_KEY', 'SEARCH_API_KEY'];
  else if (pLow.indexOf('serpapi') >= 0) candidateKeys = ['SERPAPI_API_KEY', 'SEARCH_API_KEY'];
  else if (pLow.indexOf('custom') >= 0) candidateKeys = ['CUSTOM_SEARCH_API_KEY', 'SEARCH_API_KEY'];
  else candidateKeys = [(typeof APP_CONFIG !== 'undefined' && APP_CONFIG.serperApiKeyProperty) ? APP_CONFIG.serperApiKeyProperty : 'SERPER_API_KEY'];

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(candidateKeys, { campaignId: campaignId, clientName: clientName }, { serviceLabel: searchProviderName, throwOnMissing: false, spreadsheet: spreadsheet });
    return { key: isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '', expectedProperty: resolved.expectedProperty || candidateKeys[0] };
  }
  return resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
}

function resolveSerperApiKey_(spreadsheet, settings) {
  return resolveSearchProviderSecret_(spreadsheet, settings, 'Serper.dev (Google Search)').key;
}

function resolveB2bProviderSecret_(spreadsheet, settings, providerName) {
  const pLow = String(providerName || '').toLowerCase();
  let candidateKeys = ['CUSTOM_B2B_API_KEY', 'B2B_DB_API_KEY'];
  if (pLow.indexOf('apollo') >= 0) candidateKeys = ['APOLLO_API_KEY'];
  else if (pLow.indexOf('hunter') >= 0) candidateKeys = ['HUNTER_API_KEY'];
  else if (pLow.indexOf('people data labs') >= 0 || pLow === 'pdl') candidateKeys = ['PDL_API_KEY'];

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(candidateKeys, { campaignId: campaignId, clientName: clientName }, { serviceLabel: providerName, throwOnMissing: false, spreadsheet: spreadsheet });
    return { key: isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '', expectedProperty: resolved.expectedProperty || candidateKeys[0] };
  }
  return resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
}

function resolveActiveB2bProvidersPlan_(spreadsheet, settings, runtimeState, campaignId, clientName) {
  const rawChoice = String((settings && settings['B2B DB Provider']) || 'None').trim();
  const cLow = rawChoice.toLowerCase();
  if (!rawChoice || cLow === 'none' || !clientName) return { mode: 'None', providers: [] };

  if (cLow.indexOf('waterfall') >= 0) {
    const order = (typeof APP_CONFIG !== 'undefined' && Array.isArray(APP_CONFIG.b2bAutoWaterfallOrder))
      ? APP_CONFIG.b2bAutoWaterfallOrder
      : ['Apollo.io', 'Hunter.io', 'People Data Labs'];
    const active = [], missingProps = [];
    order.forEach(function(name) {
      const res = resolveB2bProviderSecret_(spreadsheet, settings, name);
      if (res.key) active.push({ name: name, key: res.key, endpoint: '' });
      else missingProps.push(res.expectedProperty);
    });
    if (!active.length) {
      handleServiceBypassWarning_(runtimeState, 'B2B Auto Waterfall', clientName, campaignId, 'None of ' + missingProps.join(' / ') + ' set — using Search & Pattern fallback.', false);
    }
    return { mode: rawChoice, providers: active };
  }

  const res = resolveB2bProviderSecret_(spreadsheet, settings, rawChoice);
  if (!res.key) {
    handleServiceBypassWarning_(runtimeState, rawChoice, clientName, campaignId, 'Missing ' + res.expectedProperty + ' — using Search / Pattern / Verifier fallback.', false);
    return { mode: rawChoice, providers: [] };
  }

  const customEndpoint = String((settings && settings['B2B DB Endpoint']) || '').trim();
  if (cLow.indexOf('custom') >= 0 && (!customEndpoint || !/^https:\/\//i.test(customEndpoint))) {
    handleServiceBypassWarning_(runtimeState, 'Custom B2B', clientName, campaignId, 'Missing valid https:// B2B DB Endpoint — bypassed.', false);
    return { mode: rawChoice, providers: [] };
  }
  return { mode: rawChoice, providers: [{ name: rawChoice, key: res.key, endpoint: customEndpoint }] };
}

function resolveVerifierApiKey_(spreadsheet, settings, options) {
  const opts = options || {};
  const provider = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
  if (provider === 'None') return '';

  const pLower = provider.toLowerCase();
  const candidateKeys = [];
  if (pLower.indexOf('zerobounce') >= 0) candidateKeys.push('ZEROBOUNCE_API_KEY');
  else if (pLower.indexOf('millionverifier') >= 0) candidateKeys.push('MILLIONVERIFIER_API_KEY');
  else if (pLower.indexOf('neverbounce') >= 0) candidateKeys.push('NEVERBOUNCE_API_KEY');
  else if (pLower.indexOf('custom') >= 0) candidateKeys.push('CUSTOM_VERIFIER_API_KEY');
  candidateKeys.push('VERIFIER_API_KEY', 'EMAIL_VERIFICATION_API_KEY');

  const campaignId = (settings && settings['Campaign ID']) || '';
  const clientName = (settings && settings['Department']) || '';

  if (typeof resolveClientScopedSecret_ === 'function') {
    const resolved = resolveClientScopedSecret_(candidateKeys, { campaignId: campaignId, clientName: clientName }, { serviceLabel: provider + ' Email Verifier', throwOnMissing: Boolean(opts.throwOnMissing), spreadsheet: spreadsheet });
    return isValidPersonaSecretValue_(resolved.key) ? String(resolved.key).trim() : '';
  }

  const fallback = resolvePersonaStandaloneScriptSecret_(candidateKeys, clientName);
  if (!fallback.key && opts.throwOnMissing) {
    throw new Error('Missing verifier credential "' + fallback.expectedProperty + '" in Script Properties.');
  }
  return fallback.key || '';
}

function runPreRunServiceCreditChecks_(spreadsheet, settings, runtimeState, b2bPlan, activeId, clientName) {
  const searchProv = String((settings && settings['Search Provider']) || 'None (AI Grounding Only)').trim();
  if (!runtimeState.searchExhausted && searchProv && searchProv.toLowerCase().indexOf('none') < 0 && searchProv.toLowerCase().indexOf('ai grounding') < 0) {
    const sKeyRes = resolveSearchProviderSecret_(spreadsheet, settings, searchProv);
    if (sKeyRes.key && typeof fetchSearchCreditBalance_ === 'function') {
      try {
        const sBal = fetchSearchCreditBalance_(searchProv, sKeyRes.key);
        if (sBal && sBal.supported) {
          if (!sBal.ok) {
            runtimeState.searchExhausted = true;
            const isSearchAuth = (sBal.httpStatus === 401 || sBal.httpStatus === 403 || /\b(?:401|403|auth|rejected|invalid.*key|unauthorized|forbidden)\b/i.test(String(sBal.error || '')));
            handleServiceBypassWarning_(runtimeState, searchProv, clientName, activeId, 'Auth check failed (' + sBal.error + ') — bypassed.', false, isSearchAuth ? 'AUTH_FAILED' : undefined);
          } else if (sBal.credits !== null && sBal.credits <= 0 && !sBal.autoRenew) {
            runtimeState.searchExhausted = true;
            handleServiceBypassWarning_(runtimeState, searchProv, clientName, activeId, '0 search credits left ($0.00 check) — bypassed.', true);
          }
        }
      } catch (e) {}
    }
  }

  if (b2bPlan && Array.isArray(b2bPlan.providers) && typeof fetchB2bCreditBalance_ === 'function') {
    b2bPlan.providers.forEach(function(prov) {
      if (!prov || !prov.key || runtimeState.b2bExhausted[prov.name]) return;
      try {
        const bBal = fetchB2bCreditBalance_(prov.name, prov.key);
        if (bBal && bBal.supported) {
          if (!bBal.ok) {
            runtimeState.b2bExhausted[prov.name] = true;
            const isB2bAuth = (bBal.httpStatus === 401 || bBal.httpStatus === 403 || /\b(?:401|403|auth|rejected|invalid.*key|unauthorized|forbidden)\b/i.test(String(bBal.error || '')));
            handleServiceBypassWarning_(runtimeState, prov.name, clientName, activeId, 'Auth check failed (' + bBal.error + ') — bypassed.', false, isB2bAuth ? 'AUTH_FAILED' : undefined);
          } else if (bBal.credits !== null && bBal.credits <= 0) {
            runtimeState.b2bExhausted[prov.name] = true;
            handleServiceBypassWarning_(runtimeState, prov.name, clientName, activeId, '0 credits remaining ($0.00 check) — bypassed.', true);
          }
        }
      } catch (e) {}
    });
  }

  const verifierProv = String((settings && settings['Email Verification Provider']) || 'ZeroBounce').trim();
  if (!runtimeState.verifierExhausted && verifierProv && verifierProv.toLowerCase() !== 'none') {
    const vKey = resolveVerifierApiKey_(spreadsheet, settings, { throwOnMissing: false });
    if (vKey && typeof fetchVerifierCreditBalance_ === 'function') {
      try {
        const vBal = fetchVerifierCreditBalance_(verifierProv, vKey);
        if (vBal && vBal.supported) {
          if (!vBal.ok) {
            runtimeState.verifierExhausted = true;
            const isVerifAuth = /\b(?:401|403|auth|invalid.*key|unauthorized|forbidden)\b/i.test(String(vBal.error || ''));
            handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, 'Auth check failed (' + vBal.error + ') — bypassed.', false, isVerifAuth ? 'AUTH_FAILED' : undefined);
          } else if (!vBal.unlimited && vBal.credits !== null) {
            if (vBal.credits <= 0) {
              runtimeState.verifierExhausted = true;
              handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, '0 verification credits left ($0.00 check) — bypassed.', true);
            } else if (typeof getClientMinVerifierCredits_ === 'function') {
              const minInfo = getClientMinVerifierCredits_(spreadsheet, clientName, activeId);
              if (minInfo && vBal.credits < minInfo.minCredits) {
                handleServiceBypassWarning_(runtimeState, verifierProv, clientName, activeId, vBal.credits + ' credit(s) left (below alert threshold ' + minInfo.minCredits + ').', false, 'LOW_CREDITS_WARNING');
              }
            }
          }
        }
      } catch (e) {}
    }
  }
}

function loadSuppressionRulesFromSettings_(spreadsheet, clientName) {
  const sheet = spreadsheet.getSheetByName('Lists & Settings');
  if (!sheet || sheet.getLastRow() <= 1) return { domains: [], emails: [] };
  const colCount = Math.min(4, sheet.getLastColumn());
  const data = sheet.getRange(1, 1, sheet.getLastRow(), colCount).getValues();
  const rules = { domains: [], emails: [] };
  const cleanClient = String(clientName || '').trim();

  for (let i = 1; i < data.length; i++) {
    const ln = String(data[i][0] || '').trim().toLowerCase();
    const val = String(data[i][1] || '').trim().toLowerCase();
    const st = String(data[i][2] || '').trim().toLowerCase();
    const rowScope = colCount >= 4 ? String(data[i][3] || '').trim() : '';

    const isActive = (st === 'active' || st === 'true' || st === '');
    const isSuppression = (ln.indexOf('suppression') >= 0 || ln.indexOf('blacklist') >= 0 || ln.indexOf('opt-out') >= 0 || ln.indexOf('competitor') >= 0);
    const scopeMatches = !rowScope || rowScope.toLowerCase() === 'global' ||
      (cleanClient && (typeof clientNamesMatch_ === 'function' ? clientNamesMatch_(rowScope, cleanClient) : rowScope.toLowerCase() === cleanClient.toLowerCase()));

    if (isActive && isSuppression && scopeMatches && val) {
      if (val.indexOf('@') >= 0) rules.emails.push(val);
      else rules.domains.push(val.replace(/^@/, ''));
    }
  }
  return rules;
}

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
      clientName = resolveCampaignClientName_(options.campaignId || '', options.clientName || '', ss, { throwOnMismatch: false });
    } else if (options && options.clientName) {
      clientName = String(options.clientName).trim();
    }
    if (!clientName) return false;

    isLocal = isPersonaLocalAgencyClient_(clientName);
    const scriptProps = PropertiesService.getScriptProperties();

    if (!isLocal && typeof normalizeClientPropertyPrefix_ === 'function') {
      const overrideProp = normalizeClientPropertyPrefix_(clientName) + 'GOOGLE_SEARCH_GROUNDING';
      const overrideVal = String(scriptProps.getProperty(overrideProp) || '').trim().toUpperCase();
      if (overrideVal === 'FALSE' || overrideVal === 'NO' || overrideVal === '0' || overrideVal === 'DISABLED') return false;
      if (overrideVal === 'TRUE' || overrideVal === 'YES' || overrideVal === '1' || overrideVal === 'ENABLED') return true;
    } else if (isLocal) {
      const localPropVal = String(scriptProps.getProperty('GOOGLE_SEARCH_GROUNDING') || '').trim().toUpperCase();
      if (localPropVal === 'FALSE' || localPropVal === 'NO' || localPropVal === '0' || localPropVal === 'DISABLED') return false;
      if (localPropVal === 'TRUE' || localPropVal === 'YES' || localPropVal === '1' || localPropVal === 'ENABLED') return true;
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
        if (val === 'FALSE' || val === 'NO' || val === '0' || val === 'DISABLED') return false;
        return true;
      }
    }
  } catch (e) {
    Logger.log('isGeminiSearchGroundingEnabled_ check notice: ' + e.message);
  }
  return true;
}