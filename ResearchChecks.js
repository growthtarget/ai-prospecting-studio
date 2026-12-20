/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * OFFLINE UNIT TEST SUITE & GROUNDING VERIFICATION HARNESS
 * ============================================================================
 * File: ResearchChecks.js
 *
 * Executes comprehensive offline unit tests across Gemini Grounding, OpenAI,
 * Company Database (10 cols, Col J = Campaign ID), Research Evidence (9 cols),
 * and Campaign-Level Company & Persona Deduplication without making live API
 * calls or sheet writes.
 * ============================================================================
 */

function runOfflineSampleChecks() {
  let checks = 0;
  function assert(condition, message) {
    if (!condition) throw new Error('Offline check failed: ' + message);
    checks++;
  }

  const sourceUrl = 'https://example.com/sustainability';
  const ungroundedUrl = 'https://industry.example.org/profile';

  // 1. Mock Structured Payload (as defined in ResearchSchema.js)
  const sampleCompanyOutput = {
    company: {
      name: 'Example Manufacturing Corp',
      website: 'https://example.com',
      headquarters: 'Canada',
      industry: 'Manufacturing',
      company_size: '500-1000',
      business_summary: 'Documented sustainable precision manufacturing.'
    },
    evidence: [
      {
        claim: 'The company publishes annual ESG disclosures.',
        extracted_information: 'Annual sustainability disclosures available on portal.',
        source_url: sourceUrl,
        source_type: 'company_website',
        suggested_quality: 'High',
        quality_reason: 'Direct corporate source.'
      },
      {
        claim: 'The company is expanding North American operations.',
        extracted_information: 'Third party analysis mentions Canadian plant expansion.',
        source_url: ungroundedUrl,
        source_type: 'reliable_industry_source',
        suggested_quality: 'Medium',
        quality_reason: 'Secondary industry article.'
      }
    ]
  };

  // 2. Mock OpenAI Assistants / Responses API Payload
  const openAiSampleResponse = {
    status: 'completed',
    output: [{
      type: 'message',
      content: [{
        type: 'output_text',
        text: JSON.stringify(sampleCompanyOutput),
        annotations: [{
          type: 'url_citation',
          url_citation: { url: sourceUrl, title: 'Example Sustainability Page' }
        }]
      }]
    }]
  };

  // Test OpenAI Preparation
  const preparedOpenAi = prepareCompanyResearchRows_('CAMP-TEST-001', openAiSampleResponse);
  assert(preparedOpenAi.companyRow.length === 10, 'OpenAI company row matches the canonical 10-column schema');
  assert(preparedOpenAi.companyRow[1] === 'Example Manufacturing Corp', 'Company Name is in Column B (index 1)');
  assert(preparedOpenAi.companyRow[2] === 'example.com', 'Domain is extracted into Column C (index 2)');
  assert(preparedOpenAi.companyRow[9] === 'CAMP-TEST-001', 'Campaign ID is correctly mapped to Column J (index 9)');
  assert(preparedOpenAi.evidenceRows.length === 2, 'both evidence items are mapped');
  assert(preparedOpenAi.evidenceRows[0].length === 9, 'evidence row matches the canonical 9-column schema');
  assert(preparedOpenAi.evidenceRows[0][1] === 'CAMP-TEST-001', 'Campaign ID is correctly placed in Column B of evidence');
  assert(preparedOpenAi.evidenceRows[0][3] === 'Company', 'Entity Type is marked as Company in Column D (index 3)');
  assert(preparedOpenAi.evidenceRows[0][7] === 'High', 'matched citation retains suggested quality in Verification Score');
  assert(preparedOpenAi.evidenceRows[1][7] === 'Unknown', 'ungrounded source URL is downgraded to Unknown in Verification Score');

  // 3. Mock Google Gemini API Response with Search Grounding (gemini-3.8-flash)
  const geminiSampleResponse = {
    candidates: [{
      content: {
        parts: [{ text: JSON.stringify(sampleCompanyOutput) }]
      },
      groundingMetadata: {
        webSearchQueries: ['Example Manufacturing ESG disclosures Canada'],
        groundingChunks: [{
          web: {
            uri: sourceUrl,
            title: 'Example Corporate ESG Portal'
          }
        }]
      }
    }]
  };

  // Test Gemini Grounding Preparation
  const preparedGemini = prepareCompanyResearchRows_('CAMP-TEST-001', geminiSampleResponse);
  assert(preparedGemini.companyRow.length === 10, 'Gemini company row matches the canonical 10-column schema');
  assert(preparedGemini.evidenceRows.length === 2, 'Gemini evidence items mapped');
  assert(preparedGemini.evidenceRows[0].length === 9, 'Gemini evidence matches canonical 9-column schema');
  assert(preparedGemini.evidenceRows[0][4].indexOf('ESG disclosures Canada') >= 0, 'Gemini webSearchQuery mapped to Search Query Used');
  assert(preparedGemini.evidenceRows[0][7] === 'High', 'Gemini groundingChunk correctly verifies sourceUrl as High');
  assert(preparedGemini.evidenceRows[1][7] === 'Unknown', 'Gemini ungrounded source is downgraded to Unknown');

  // 4. Test Scenario B Multi-Campaign & Variant Deduplication (Company Database: 10 columns)
  // [ID, CompanyName, Domain, Country, Industry, Size, Method, Date, Status, CampaignID]
  const newPlan = buildResearchSavePlan_([], preparedGemini);
  assert(newPlan.action === 'save', 'new company is eligible for saving');

  const domainDuplicate = buildResearchSavePlan_([
    ['EX-001', 'Different Name Inc', 'example.com', 'Canada', 'Manufacturing', '500', 'AI', '2026-11-12', 'Discovered', 'CAMP-TEST-001']
  ], preparedGemini);
  assert(domainDuplicate.action === 'skip_duplicate' && domainDuplicate.matchReason === 'website domain', 'domain duplicate in same campaign is skipped');

  const nameDuplicate = buildResearchSavePlan_([
    ['EX-002', 'example manufacturing corp', 'other-domain.ca', 'Canada', 'Manufacturing', '500', 'AI', '2026-11-12', 'Discovered', 'CAMP-TEST-001']
  ], preparedGemini);
  assert(nameDuplicate.action === 'skip_duplicate' && nameDuplicate.matchReason === 'company name', 'company name duplicate in same campaign is skipped');

  const parentheticalDuplicate = buildResearchSavePlan_([
    ['EX-004', 'Example Manufacturing Corp (Affiliated Clean Division)', 'other-example.com', 'Canada', 'Manufacturing', '500', 'AI', '2026-11-12', 'Discovered', 'CAMP-TEST-001']
  ], preparedGemini);
  assert(parentheticalDuplicate.action === 'skip_duplicate' && parentheticalDuplicate.matchReason === 'company name', 'parenthetical division variant in same campaign is skipped');

  const subsidiaryDuplicate = buildResearchSavePlan_([
    ['EX-005', 'Example Inc.', 'examplecorp.com', 'Canada', 'Manufacturing', '500', 'AI', '2026-11-12', 'Discovered', 'CAMP-TEST-001']
  ], preparedGemini);
  assert(subsidiaryDuplicate.action === 'skip_duplicate' && subsidiaryDuplicate.matchReason === 'parent/subsidiary brand', 'parent/subsidiary brand+domain variant in same campaign is skipped');

  const otherCampaignTarget = buildResearchSavePlan_([
    ['EX-003', 'Example Manufacturing Corp', 'example.com', 'Canada', 'Manufacturing', '500', 'AI', '2026-11-12', 'Discovered', 'OTHER-CAMPAIGN-002']
  ], preparedGemini);
  assert(otherCampaignTarget.action === 'save', 'Scenario B: same company can be researched under separate campaigns');

  const noEvidencePrepared = {
    companyRow: preparedGemini.companyRow.slice(),
    evidenceRows: []
  };
  const noEvidencePlan = buildResearchSavePlan_([], noEvidencePrepared);
  assert(noEvidencePlan.companyRow[8] === 'Needs Research Evidence', 'record without evidence is flagged in Status column');

  // 5. Test Persona Grounding Evidence Mapping
  const samplePersonaOutput = {
    company_name: 'Example Manufacturing Corp',
    persona: {
      name: 'Jane Doe',
      title: 'VP Sustainability & Compliance',
      persona_type: 'Executive Sponsor',
      linkedin_url: 'https://linkedin.com/in/janedoe',
      buying_signal: 'Mandated to deploy ESG tracking software by Q1.',
      confidence: 'High'
    },
    evidence: [{
      claim: 'Jane Doe oversees sustainability and regulatory reporting.',
      extracted_information: 'Jane Doe was appointed VP Sustainability in 2025.',
      source_url: sourceUrl,
      source_type: 'company_website',
      suggested_quality: 'High',
      quality_reason: 'Corporate executive biography page.'
    }]
  };

  const personaGeminiResponse = {
    candidates: [{
      content: { parts: [{ text: JSON.stringify(samplePersonaOutput) }] },
      groundingMetadata: {
        webSearchQueries: ['Jane Doe VP Sustainability Example Manufacturing'],
        groundingChunks: [{ web: { uri: sourceUrl, title: 'Leadership Team' } }]
      }
    }]
  };

  const preparedPersona = preparePersonaResearchRows_('CAMP-TEST-001', personaGeminiResponse, 'Example Manufacturing Corp');
  assert(preparedPersona.evidenceRows.length === 1, 'persona evidence mapped');
  assert(preparedPersona.evidenceRows[0].length === 9, 'persona evidence matches canonical 9-column schema');
  assert(preparedPersona.evidenceRows[0][1] === 'CAMP-TEST-001', 'persona evidence campaign ID is in Column B');
  assert(preparedPersona.evidenceRows[0][2] === 'Jane Doe', 'persona name mapped to Entity Name in Column C');
  assert(preparedPersona.evidenceRows[0][3] === 'Persona', 'Entity Type is marked Persona in Column D');
  assert(preparedPersona.evidenceRows[0][7] === 'High', 'persona grounding citation verified as High');

  // 6. Test CompanyDiscovery & PersonaMapper Campaign-Level Deduplication Helpers
  if (typeof isDuplicateCompanyInCampaign_ === 'function') {
    const sampleCampRows = [
      { 'Campaign ID': 'CMP-005', 'Company ID': 'CMP-074312', 'Company Name': 'Enbridge Gas Inc.', 'Domain': 'enbridgegas.com' }
    ];
    assert(
      isDuplicateCompanyInCampaign_('Enbridge Gas Inc. (Affiliated Clean Infrastructure Division)', 'enbridge.com', sampleCampRows, 'CMP-005') === true,
      'CompanyDiscovery catches parenthetical division variant in same campaign'
    );
    assert(
      isDuplicateCompanyInCampaign_('Enbridge Gas Inc.', 'enbridgegas.com', sampleCampRows, 'EVA-CAN-001') === false,
      'CompanyDiscovery Scenario B allows same company in different campaign'
    );
  }

  if (typeof isDuplicatePersonaInCampaign_ === 'function') {
    const sampleTracker = {
      linkedInUrls: { 'https://www.linkedin.com/in/michele-harradence': true },
      emails: { 'sarah.jenkins@carbonsolutionsgroup.com': true },
      nameAndCompany: {
        'sarahjenkins|id:cmp-064b23': true,
        'sarahjenkins::carbonsolutionsgroupcanada': true
      }
    };
    assert(
      isDuplicatePersonaInCampaign_(
        { name: 'Michele Harradence', linkedinUrl: 'https://linkedin.com/in/michele-harradence/' },
        { 'Company ID': 'CMP-074312', 'Company Name': 'Enbridge Gas Inc.' },
        sampleTracker
      ) === true,
      'PersonaMapper catches www vs non-www LinkedIn URL variant in same campaign'
    );
    assert(
      isDuplicatePersonaInCampaign_(
        { name: 'Sarah Jenkins', linkedinUrl: 'https://linkedin.com/in/sarah-jenkins-csg', businessEmail: 's.jenkins@carbonsolutionsgroup.com' },
        { 'Company ID': 'CMP-064B23', 'Company Name': 'Carbon Solutions Group Canada' },
        sampleTracker
      ) === true,
      'PersonaMapper catches same person under alternate email & LinkedIn slug in same campaign'
    );
    assert(
      isDuplicatePersonaInCampaign_(
        { name: 'Jane Doe', linkedinUrl: 'https://linkedin.com/in/janedoe-terrapin', businessEmail: 'jdoe@terrapingeothermics.com' },
        { 'Company ID': 'CMP-6A7BC4', 'Company Name': 'Terrapin Geothermics' },
        sampleTracker
      ) === false,
      'PersonaMapper allows distinct unmapped persona in same campaign'
    );
  }

  // 7. Test New Safeguards: Evidence Binding, Geography/Industry Gates, Signal Dates, Candidate Validation & Bypasses
  if (typeof buildDiscoveryEvidenceIndex_ === 'function' && typeof doesDiscoveryEvidenceMatchCompany_ === 'function') {
    const mockAiResp = {
      raw: {
        candidates: [{
          groundingMetadata: {
            groundingChunks: [{
              web: {
                uri: 'https://vertexaisearch.cloud.google.com/grounding-api-redirect/mock123',
                title: 'Acme Energy Inc. | Reuters'
              }
            }]
          }
        }]
      },
      citations: ['https://www.linkedin.com/company/acme-energy']
    };
    const mockSearchCtx = {
      results: [
        {
          link: 'https://reuters.com/business/acme-energy-scope3',
          title: 'Acme Energy launches Scope 3 audit',
          snippet: 'Acme Energy Inc. expands clean supply chain reporting.',
          queryUsed: 'Acme Energy ESG'
        },
        {
          link: 'https://acmeenergy.com/sustainability',
          title: 'Sustainability',
          snippet: 'Annual ESG report',
          queryUsed: 'site:acmeenergy.com'
        }
      ],
      verifiedUrls: {
        'https://reuters.com/business/acme-energy-scope3': 'Acme Energy ESG',
        'https://acmeenergy.com/sustainability': 'site:acmeenergy.com'
      }
    };
    const evIdx = buildDiscoveryEvidenceIndex_(mockAiResp, { citationsByUrl: {} }, [], mockSearchCtx);
    const acmeMatches = evIdx.entries.filter(function(e) {
      return doesDiscoveryEvidenceMatchCompany_(e, 'Acme Energy Inc.', 'acmeenergy.com');
    });
    const bogusMatches = evIdx.entries.filter(function(e) {
      return doesDiscoveryEvidenceMatchCompany_(e, 'Bogus Corp', 'boguscorp.com');
    });
    assert(acmeMatches.length === 4, 'all 4 Acme Energy Search/LinkedIn/Gemini redirect entries bind specifically to Acme Energy');
    assert(bogusMatches.length === 0, 'unrelated Bogus Corp receives zero matches from Acme batch evidence');

    assert(
      doesDiscoveryEvidenceMatchCompany_({ url: 'https://reuters.com/story', domain: 'reuters.com', title: 'Acme launches new product', snippet: '' }, 'Acme Corp', 'acme.com') === false,
      'single-word company name without domain is treated as ambiguous (Needs Review)'
    );
    assert(
      doesDiscoveryEvidenceMatchCompany_({ url: 'https://acme.com/about', domain: 'acme.com', title: 'About', snippet: '' }, 'Acme Corp', 'acme.com') === true,
      'exact domain grounds single-word company name'
    );
    assert(
      doesDiscoveryEvidenceMatchCompany_({ url: 'https://reuters.com/acme-energy-partners', domain: 'reuters.com', title: 'Acme Energy Partners announces expansion', snippet: 'Acme Energy Partners opens office' }, 'Acme Energy Inc.', 'acmeenergy.com') === false,
      'short name does not steal evidence belonging to a rival distinguishing suffix (Acme Energy Partners)'
    );
    assert(
      doesDiscoveryEvidenceMatchCompany_({ url: 'https://reuters.com/apex-energy', domain: 'reuters.com', title: 'Apex Energy Partners news', snippet: '' }, 'Apex Energy Solutions Inc.', 'apexenergysolutions.com') === false,
      'truncated two-word prefix does not falsely ground multi-word company'
    );
  }

  if (typeof isCandidateCountryWithinTarget_ === 'function' && typeof isCandidateIndustryWithinTarget_ === 'function') {
    assert(isCandidateCountryWithinTarget_('Not found', 'United States Only') === false, 'Policy 2 holds missing country when target country is set');
    assert(isCandidateCountryWithinTarget_('Not found', 'Global') === true, 'Global target allows missing country');
    assert(isCandidateCountryWithinTarget_('Houston, TX', 'United States Only') === true, 'US state abbreviation matches United States Only');
    assert(isCandidateCountryWithinTarget_('Toronto, ON, CA', 'United States Only') === false, 'Toronto, ON, CA does not falsely match United States Only');
    assert(isCandidateCountryWithinTarget_('Ontario, California, United States', 'Canada Only') === false, 'Ontario, California does not falsely match Canada Only');
    assert(isCandidateCountryWithinTarget_('Stockholm, Sweden', 'United Kingdom & Europe') === true, 'Sweden matches United Kingdom & Europe');
    assert(isCandidateCountryWithinTarget_('London, ON, Canada', 'United Kingdom & Europe') === false, 'London, Ontario does not falsely match United Kingdom & Europe');

    assert(isCandidateIndustryWithinTarget_('Not found', 'Energy, CleanTech & Utilities') === false, 'Policy 2 holds missing industry when target industry is set');
    assert(isCandidateIndustryWithinTarget_('Not found', 'Any') === true, 'Any industry target allows missing industry');
    assert(isCandidateIndustryWithinTarget_('Oil & Energy', 'Energy, CleanTech & Utilities') === true, 'Oil & Energy matches Energy, CleanTech & Utilities');
    assert(isCandidateIndustryWithinTarget_('Computer Software', 'Energy, CleanTech & Utilities') === false, 'Computer Software conflicts with Energy, CleanTech & Utilities');
    assert(isCandidateIndustryWithinTarget_('Mechanical or Industrial Engineering', 'Manufacturing, Industrial, BioTech') === true, 'Industrial Engineering matches Manufacturing preset');

    if (typeof isCandidateSizeWithinTarget_ === 'function') {
      assert(isCandidateSizeWithinTarget_('Not found', '50 - 250 employees') === true, 'Policy 2 keeps missing employee size flexible');
    }
  }

  if (typeof evaluateSignalDateFreshness_ === 'function' && typeof computePersonaPriorityScore_ === 'function') {
    const emptyDateRes = evaluateSignalDateFreshness_('', 12);
    assert(emptyDateRes.isoDate === 'Unknown' && emptyDateRes.isUndated === true && emptyDateRes.isOutsideLookback === false, 'blank signal date returns Unknown & isUndated');
    const sentinelDateRes = evaluateSignalDateFreshness_('Not found', 12);
    assert(sentinelDateRes.isoDate === 'Unknown' && sentinelDateRes.isUndated === true, 'Not found signal date returns Unknown & isUndated');
    const invalidDateRes = evaluateSignalDateFreshness_('Recent', 12);
    assert(invalidDateRes.isoDate === 'Unknown' && invalidDateRes.isUndated === true, 'unparseable signal date returns Unknown & isUndated');

    const recentIso = Utilities.formatDate(new Date(Date.now() - 30 * 86400000), 'UTC', 'yyyy-MM-dd');
    const recentDateRes = evaluateSignalDateFreshness_(recentIso, 12);
    assert(recentDateRes.isoDate === recentIso && recentDateRes.isUndated === false && recentDateRes.isOutsideLookback === false, 'recent dated signal passes lookback');

    const staleIso = Utilities.formatDate(new Date(Date.now() - 550 * 86400000), 'UTC', 'yyyy-MM-dd');
    const staleDateRes = evaluateSignalDateFreshness_(staleIso, 12);
    assert(staleDateRes.isoDate === staleIso && staleDateRes.isUndated === false && staleDateRes.isOutsideLookback === true, 'expired dated signal flags isOutsideLookback');

    const pWeights = {
      'Email Priority Weight Company Score': 40,
      'Email Priority Weight Persona Fit': 35,
      'Email Priority Weight Buying Signal': 25
    };
    const pActive = computePersonaPriorityScore_(85, 88, 'Active', pWeights);
    const pRelevant = computePersonaPriorityScore_(85, 88, 'Relevant', pWeights);
    const pEmerging = computePersonaPriorityScore_(85, 88, 'Emerging', pWeights);
    assert(pActive === 90 && pRelevant === 82 && pEmerging === 75, 'Active (90) > neutral Relevant (82) > expired Emerging (75)');
  }

  if (typeof isStructurallyValidPersonaEntry_ === 'function' && typeof sanitizePersonaCandidate_ === 'function' && typeof scorePersonaFit_ === 'function') {
    assert(isStructurallyValidPersonaEntry_({}) === false, 'empty persona object rejected');
    assert(isStructurallyValidPersonaEntry_({ name: 'Unknown' }) === false, 'Unknown persona rejected');
    assert(isStructurallyValidPersonaEntry_({ name: 'Alice Martin', title: 'VP Procurement' }) === true, 'named persona accepted structurally');

    const badCand = sanitizePersonaCandidate_({ name: 'VP Procurement', title: 'VP Procurement' }, { 'Company Name': 'Acme Corp' }, {}, {}, null, null);
    assert(badCand.valid === false, 'title placeholder rejected as persona name');

    const unverifiedLiCand = sanitizePersonaCandidate_(
      { name: 'Alice Martin', title: 'VP Procurement', linkedinUrl: 'https://www.linkedin.com/in/alice-martin-fake' },
      { 'Company Name': 'Acme Corp' },
      { usedSearchGrounding: false, citations: [] },
      { citationsByUrl: {} },
      null,
      null
    );
    assert(unverifiedLiCand.valid === true && unverifiedLiCand.strippedLinkedIn === true && unverifiedLiCand.persona.linkedinUrl === '', 'unverified guessed LinkedIn URL is stripped');

    const fitVal = scorePersonaFit_({
      decisionAuthority: 90,
      functionalRelevance: 90,
      opportunityConnection: 85,
      recentActivity: 80,
      evidenceQuality: 85
    });
    assert(fitVal === 87, 'scorePersonaFit_ computes expected weighted persona fit score');
  }

  if (typeof classifyPersonaAiBatchError_ === 'function') {
    const authStop = classifyPersonaAiBatchError_('HTTP 401: INVALID_API_KEY');
    assert(authStop.isHardStop === true && authStop.isProviderBatchStop === false, '401 auth failure is hard stop');

    const capStop = classifyPersonaAiBatchError_('RUNAWAY LOOP ABORTED: Daily cap reached');
    assert(capStop.isHardStop === true, 'budget cap error is hard stop');

    const permBatchStop = classifyPersonaAiBatchError_('Gemini API Error (403 PERMISSION_DENIED)');
    assert(permBatchStop.isHardStop === false && permBatchStop.isProviderBatchStop === true, '403 permission error stops batch cleanly');

    const quotaBatchStop = classifyPersonaAiBatchError_('HTTP 429: insufficient_quota / credit_balance_exhausted');
    assert(quotaBatchStop.isHardStop === false && quotaBatchStop.isProviderBatchStop === true, '429 quota error stops batch cleanly');

    const transientErr = classifyPersonaAiBatchError_('Gemini API timeout after 45s');
    assert(transientErr.isHardStop === false && transientErr.isProviderBatchStop === false, 'transient timeout marks company failed without stopping batch');
  }

  if (typeof isDiscoveryCreditExhaustedResponse_ === 'function' && typeof handleDiscoveryServiceBypass_ === 'function') {
    assert(isDiscoveryCreditExhaustedResponse_(402, 'Payment Required', '') === true, 'Discovery detects HTTP 402 credit exhaustion');
    assert(isDiscoveryCreditExhaustedResponse_(429, '0 credits remaining', '') === true, 'Discovery detects 0 credits remaining');
    assert(isDiscoveryCreditExhaustedResponse_(500, 'Internal Server Error', '') === false, 'Discovery does not misclassify HTTP 500 as credit exhaustion');

    const mockDiscState = { spreadsheet: null, warnings: [], warnedServices: {} };
    handleDiscoveryServiceBypass_(mockDiscState, 'Serper.dev', 'Growth Target', 'CMP-007', 'Timeout bypassed', false);
    handleDiscoveryServiceBypass_(mockDiscState, 'Serper.dev', 'Growth Target', 'CMP-007', 'Timeout bypassed', false);
    assert(mockDiscState.warnings.length === 1, 'Discovery bypass deduplicates repeated warnings');
  }

  if (typeof isCreditExhaustedResponse_ === 'function' && typeof handleServiceBypassWarning_ === 'function') {
    assert(isCreditExhaustedResponse_(402, 'Payment Required', '') === true, 'Enrichment detects HTTP 402 credit exhaustion');
    assert(isCreditExhaustedResponse_(429, 'quota exceeded', '') === true, 'Enrichment detects quota exceeded');
    assert(isCreditExhaustedResponse_(500, 'Internal Server Error', '') === false, 'Enrichment does not misclassify HTTP 500 as credit exhaustion');

    const mockPersState = { spreadsheet: null, warnings: [], warnedServices: {} };
    handleServiceBypassWarning_(mockPersState, 'ZeroBounce', 'Growth Target', 'CMP-007', 'Auth failed', false);
    handleServiceBypassWarning_(mockPersState, 'ZeroBounce', 'Growth Target', 'CMP-007', 'Auth failed', false);
    assert(mockPersState.warnings.length === 1, 'PersonaMapper bypass deduplicates repeated warnings');
  }

  // 8. Test PersonaMapper Batch Upsert Cache & Pre-Loaded Lookup Helpers (Task 1)
  if (typeof createPersonaSheetUpsertCache_ === 'function' &&
      typeof upsertPreservingNonEmpty_ === 'function' &&
      typeof flushPersonaSheetUpsertCache_ === 'function' &&
      typeof PERSONA_MAPPER_HEADERS_ === 'object') {
    const buildMockRow_ = function(headers, obj) {
      return headers.map(function(h) {
        return obj[h] === undefined ? '' : obj[h];
      });
    };
    const makeMockUpsertSheet_ = function(headers, dataRows) {
      const grid = [headers.slice()].concat((dataRows || []).map(function(r) { return r.slice(); }));
      const stats = { readCalls: 0, writeCalls: 0, writtenRowCounts: [] };
      return {
        stats: stats,
        grid: grid,
        getLastRow: function() { return grid.length; },
        getMaxRows: function() { return Math.max(1000, grid.length); },
        insertRowsAfter: function() {},
        getRange: function(row, col, numRows, numCols) {
          return {
            getValues: function() {
              stats.readCalls++;
              const out = [];
              for (let r = 0; r < numRows; r++) {
                const src = grid[row - 1 + r] || [];
                const sliced = [];
                for (let c = 0; c < numCols; c++) {
                  sliced.push(src[col - 1 + c] === undefined ? '' : src[col - 1 + c]);
                }
                out.push(sliced);
              }
              return out;
            },
            setValues: function(vals) {
              stats.writeCalls++;
              stats.writtenRowCounts.push(vals.length);
              for (let r = 0; r < vals.length; r++) {
                const targetIdx = row - 1 + r;
                if (!grid[targetIdx]) grid[targetIdx] = new Array(headers.length).fill('');
                for (let c = 0; c < numCols; c++) {
                  grid[targetIdx][col - 1 + c] = vals[r][c];
                }
              }
            }
          };
        }
      };
    };

    const compHeaders = PERSONA_MAPPER_HEADERS_.companies;
    const compSheet = makeMockUpsertSheet_(compHeaders, [
      buildMockRow_(compHeaders, {
        'Campaign ID': 'CMP-CACHE-1',
        'Company ID': 'CO-1',
        'Company Name': 'Apex Solar Corp',
        'Country': 'Not found',
        'Industry': 'Energy',
        'Company Opportunity Score': 88,
        'Company Opportunity': 'High',
        'Human Review Status': 'Accepted',
        'Company Score Rationale': 'Strong ESG fit'
      }),
      buildMockRow_(compHeaders, {
        'Campaign ID': 'CMP-CACHE-1',
        'Company ID': 'CO-2',
        'Company Name': 'Beta Wind Ltd',
        'Country': 'Canada',
        'Industry': 'Renewables',
        'Company Opportunity Score': 79,
        'Company Opportunity': 'High',
        'Human Review Status': 'Accepted'
      })
    ]);

    const compCache = createPersonaSheetUpsertCache_(compSheet, compHeaders, 'company');
    assert(compSheet.stats.readCalls === 1, 'Company cache reads existing sheet rows exactly once');

    if (typeof getExistingCompanyIntelligenceScore_ === 'function') {
      const cachedScore = getExistingCompanyIntelligenceScore_(null, 'CMP-CACHE-1', 'CO-1', 'Apex Solar Corp', compCache);
      assert(cachedScore && cachedScore.score === 88 && cachedScore.label === 'High', 'getExistingCompanyIntelligenceScore_ reads score from cache');
      assert(compSheet.stats.readCalls === 1, 'getExistingCompanyIntelligenceScore_ causes zero extra sheet reads');
    }

    upsertPreservingNonEmpty_(compSheet, compHeaders, 'company', {
      'Campaign ID': 'CMP-CACHE-1',
      'Company ID': 'CO-1',
      'Company Name': 'Apex Solar Corp',
      'Country': 'Canada',
      'Industry': 'Manufacturing',
      'Human Review Status': 'Pending'
    }, compCache);

    upsertPreservingNonEmpty_(compSheet, compHeaders, 'company', {
      'Campaign ID': 'CMP-CACHE-1',
      'Company ID': 'CO-2',
      'Company Name': 'Beta Wind Ltd',
      'Country': 'Canada'
    }, compCache);

    assert(compSheet.stats.writeCalls === 0, 'Cached company upserts do not write to sheet before flush');
    flushPersonaSheetUpsertCache_(compCache);
    assert(compSheet.stats.readCalls === 1, 'Company flush performs zero extra reads');
    assert(compSheet.stats.writeCalls === 1 && compSheet.stats.writtenRowCounts[0] === 1, 'Only the modified company row is written back on flush');
    assert(compSheet.grid[1][compHeaders.indexOf('Country')] === 'Canada', 'Company cache replaces Not found placeholder with verified Country');
    assert(compSheet.grid[1][compHeaders.indexOf('Industry')] === 'Energy', 'Company cache preserves existing non-empty Industry');
    assert(compSheet.grid[1][compHeaders.indexOf('Human Review Status')] === 'Accepted', 'Company cache preserves Human Review Status');

    const persHeaders = PERSONA_MAPPER_HEADERS_.personas;
    const persSheet = makeMockUpsertSheet_(persHeaders, []);
    const persCache = createPersonaSheetUpsertCache_(persSheet, persHeaders, 'persona');
    assert(persSheet.stats.readCalls === 0, 'Empty Persona Leads sheet skips body read');

    upsertPreservingNonEmpty_(persSheet, persHeaders, 'persona', {
      'Campaign ID': 'CMP-CACHE-1',
      'Company ID': 'CO-1',
      'Company Name': 'Apex Solar Corp',
      'Name': 'Elena Vance',
      'Title': 'VP Sustainability',
      'LinkedIn URL': 'https://www.linkedin.com/in/elena-vance'
    }, persCache);

    upsertPreservingNonEmpty_(persSheet, persHeaders, 'persona', {
      'Campaign ID': 'CMP-CACHE-1',
      'Company ID': 'CO-1',
      'Company Name': 'Apex Solar Corp',
      'Name': 'Marcus Chen',
      'Title': 'Director ESG',
      'LinkedIn URL': 'https://www.linkedin.com/in/marcus-chen'
    }, persCache);

    upsertPreservingNonEmpty_(persSheet, persHeaders, 'persona', {
      'Campaign ID': 'CMP-CACHE-1',
      'Company ID': 'CO-1',
      'Company Name': 'Apex Solar Corp',
      'Name': 'Elena Vance',
      'Title': 'Ignored Alternate Title',
      'Business Email': 'elena.vance@apexsolar.com'
    }, persCache);

    assert(persCache.pendingAppends.length === 2, 'Intra-batch repeat upsert updates pending persona instead of duplicating');
    assert(persSheet.stats.writeCalls === 0, 'Cached persona appends wait until flush');

    flushPersonaSheetUpsertCache_(persCache);
    assert(persSheet.stats.writeCalls === 1 && persSheet.stats.writtenRowCounts[0] === 2, 'All new persona rows append in 1 batched write');
    assert(persSheet.grid.length === 3, 'Mock Persona Leads sheet contains header + 2 new persona rows');
    assert(persSheet.grid[1][persHeaders.indexOf('Title')] === 'VP Sustainability', 'Existing pending persona title is preserved');
    assert(persSheet.grid[1][persHeaders.indexOf('Business Email')] === 'elena.vance@apexsolar.com', 'Missing field is merged onto pending persona row before flush');

    flushPersonaSheetUpsertCache_(persCache);
    assert(persSheet.stats.writeCalls === 1, 'Second flush is idempotent with zero duplicate writes');

    if (typeof getCompanyEvidenceSnippets_ === 'function') {
      const preloadedSnips = getCompanyEvidenceSnippets_(null, 'CMP-CACHE-1', 'Apex Solar Corp', [
        {
          'Campaign ID': 'CMP-CACHE-1',
          'Entity Name': 'Apex Solar Corp',
          'Extracted Snippet / Signal': 'CSRD readiness mandate announced.',
          'Grounding Evidence URL': 'https://apexsolar.com/esg'
        },
        {
          'Campaign ID': 'OTHER-CMP',
          'Entity Name': 'Apex Solar Corp',
          'Extracted Snippet / Signal': 'Different campaign snippet.',
          'Grounding Evidence URL': 'https://apexsolar.com/other'
        }
      ]);
      assert(
        preloadedSnips.length === 1 &&
        preloadedSnips[0].indexOf('CSRD readiness mandate') >= 0 &&
        preloadedSnips[0].indexOf('https://apexsolar.com/esg') >= 0,
        'getCompanyEvidenceSnippets_ uses pre-loaded records without sheet reads'
      );
    }
  }

  // 9. Test Auto-Triage Green / Yellow / Red Policy Rules (AutoPipeline.js)
  if (typeof classifyCompanyAutoTriageRow_ === 'function' &&
      typeof classifyPersonaAutoTriageRow_ === 'function') {
    const coGreen = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      solutionFit: 'High',
      score: 88,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coGreen.lane === 'green' && coGreen.humanStatus === 'Accepted' && coGreen.dbStatus === 'Qualified', 'Company Auto-Triage approves Green qualified/verified account');

    const coYellowNeedsRev = classifyCompanyAutoTriageRow_({
      dbStatus: 'Needs Review',
      verificationStatus: 'Verified',
      score: 90,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coYellowNeedsRev.lane === 'yellow' && coYellowNeedsRev.humanStatus === 'Pending', 'Company Auto-Triage holds Needs Review row in Yellow');

    const coYellowUngrounded = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Needs review',
      score: 90,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coYellowUngrounded.lane === 'yellow' && coYellowUngrounded.humanStatus === 'Pending', 'Company Auto-Triage holds ungrounded Verification Status in Yellow');

    const coYellowMissingGeo = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      score: 90,
      country: 'Not found',
      industry: 'Energy'
    }, 80);
    assert(coYellowMissingGeo.lane === 'yellow' && coYellowMissingGeo.humanStatus === 'Pending', 'Company Auto-Triage holds missing Country in Yellow');

    const coYellowMissingInd = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      score: 90,
      country: 'Canada',
      industry: 'Not found'
    }, 80);
    assert(coYellowMissingInd.lane === 'yellow' && coYellowMissingInd.humanStatus === 'Pending', 'Company Auto-Triage holds missing Industry in Yellow');

    const coYellowNoScore = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      score: '',
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coYellowNoScore.lane === 'yellow' && coYellowNoScore.humanStatus === 'Pending', 'Company Auto-Triage holds missing score in Yellow');

    const coRedCompetitor = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      solutionFit: 'Disqualified - Direct Competitor',
      score: 95,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coRedCompetitor.lane === 'red' && coRedCompetitor.humanStatus === 'Rejected' && coRedCompetitor.dbStatus === 'Disqualified', 'Company Auto-Triage rejects Direct Competitor into Red');

    const coRedLowScore = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      score: 75,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coRedLowScore.lane === 'red' && coRedLowScore.humanStatus === 'Rejected', 'Company Auto-Triage rejects below-threshold company into Red');

    const thresholds = { minPersonaScore: 85, minEmailPriorityScore: 80 };
    const pGreen = classifyPersonaAutoTriageRow_({
      approvalBlockReason: '',
      emailVerificationStatus: 'valid',
      isVerificationExpired: false,
      fitScore: 90,
      priorityScore: 88
    }, thresholds);
    assert(pGreen.lane === 'green' && pGreen.reviewStatus === 'Approved' && pGreen.approvalStatus === 'Approved (Auto-Pilot)', 'Persona Auto-Triage approves Green valid <90d lead');

    const pYellowCatchAll = classifyPersonaAutoTriageRow_({
      approvalBlockReason: '',
      emailVerificationStatus: 'catch-all',
      isVerificationExpired: false,
      fitScore: 92,
      priorityScore: 90
    }, thresholds);
    assert(pYellowCatchAll.lane === 'yellow' && pYellowCatchAll.reviewStatus === 'Needs Review', 'Persona Auto-Triage holds catch-all email in Yellow');

    const pYellowRisky = classifyPersonaAutoTriageRow_({
      approvalBlockReason: '',
      emailVerificationStatus: 'risky',
      isVerificationExpired: false,
      fitScore: 92,
      priorityScore: 90
    }, thresholds);
    assert(pYellowRisky.lane === 'yellow' && pYellowRisky.reviewStatus === 'Needs Review', 'Persona Auto-Triage holds risky email in Yellow');

    const pYellowUnverified = classifyPersonaAutoTriageRow_({
      approvalBlockReason: 'Email Verification Status is "unverified"',
      emailVerificationStatus: 'unverified',
      isVerificationExpired: false,
      fitScore: 92,
      priorityScore: 90
    }, thresholds);
    assert(pYellowUnverified.lane === 'yellow' && pYellowUnverified.reviewStatus === 'Needs Review', 'Persona Auto-Triage holds unverified email in Yellow');

    const pYellowExpired = classifyPersonaAutoTriageRow_({
      approvalBlockReason: '',
      emailVerificationStatus: 'valid',
      isVerificationExpired: true,
      fitScore: 92,
      priorityScore: 90
    }, thresholds);
    assert(pYellowExpired.lane === 'yellow' && pYellowExpired.reviewStatus === 'Needs Review', 'Persona Auto-Triage holds >90d expired verification in Yellow');

    const pYellowLowFit = classifyPersonaAutoTriageRow_({
      approvalBlockReason: '',
      emailVerificationStatus: 'valid',
      isVerificationExpired: false,
      fitScore: 82,
      priorityScore: 90
    }, thresholds);
    assert(pYellowLowFit.lane === 'yellow' && pYellowLowFit.reviewStatus === 'Needs Review', 'Persona Auto-Triage holds below-threshold Fit score in Yellow');

    const pRedInvalid = classifyPersonaAutoTriageRow_({
      approvalBlockReason: 'Email Verification Status is "invalid"',
      emailVerificationStatus: 'invalid',
      isVerificationExpired: false,
      fitScore: 92,
      priorityScore: 90
    }, thresholds);
    assert(pRedInvalid.lane === 'red' && pRedInvalid.reviewStatus === 'Rejected' && pRedInvalid.sendStatus === 'Suppressed - Not Sent', 'Persona Auto-Triage rejects invalid/suppressed email into Red');
  }

  const result = 'Passed ' + checks + ' offline checks across Gemini Grounding, OpenAI Citations, Tab 8/9 Schemas, Deduplication, Batch Upsert Caching, Auto-Triage Policy, Evidence Binding, Geo/Industry Gates, Signal Dates, Validation & Provider Bypasses.';
  console.log(result);
  return result;
}