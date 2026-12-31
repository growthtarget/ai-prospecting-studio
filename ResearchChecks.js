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
      companyOpportunity: 'High',
      rationale: '[Business Need Fit: 88/100 (60%) + ICP Fit: 88/100 (40%) = 88/100] Not a direct competitor — strong fit.',
      score: 88,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coGreen.lane === 'green' && coGreen.humanStatus === 'Accepted' && coGreen.dbStatus === 'Qualified', 'Company Auto-Triage approves Green account and ignores "Not a direct competitor" wording');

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
      companyOpportunity: 'Disqualified - Direct Competitor',
      score: 95,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coRedCompetitor.lane === 'red' && coRedCompetitor.humanStatus === 'Rejected' && coRedCompetitor.dbStatus === 'Disqualified', 'Company Auto-Triage rejects Direct Competitor (Company Opportunity) into Red');

    const coRedCompetitorFlag = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      isDirectCompetitor: true,
      score: 95,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coRedCompetitorFlag.lane === 'red' && coRedCompetitorFlag.humanStatus === 'Rejected', 'Company Auto-Triage rejects isDirectCompetitor=true into Red');

    const coRedCompetitorRat = classifyCompanyAutoTriageRow_({
      dbStatus: 'Qualified',
      verificationStatus: 'Verified',
      companyOpportunity: 'High',
      rationale: 'Disqualified: Direct Competitor.',
      score: 95,
      country: 'Canada',
      industry: 'Energy'
    }, 80);
    assert(coRedCompetitorRat.lane === 'red' && coRedCompetitorRat.humanStatus === 'Rejected', 'Company Auto-Triage rejects Disqualified: Direct Competitor rationale into Red');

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

  // 10. Test Stage 1: Cleaned Schemas, 60/40 Weights, Shared JS Scoring & Email 1 Path A/B
  if (typeof APP_CONFIG === 'object' && Array.isArray(APP_CONFIG.sheetDefinitions)) {
    const intelDef = APP_CONFIG.sheetDefinitions.find(function(d) { return d.name === 'Company Intelligence'; });
    const pmSetDef = APP_CONFIG.sheetDefinitions.find(function(d) { return d.name === 'Persona Mapper Settings'; });
    assert(intelDef && intelDef.headers.length === 16, 'Config.js Company Intelligence schema has 16 cleaned columns');
    assert(
      intelDef &&
      intelDef.headers.indexOf('Business Triggers') >= 0 &&
      intelDef.headers.indexOf('ESG Frameworks') < 0 &&
      intelDef.headers.indexOf('Supply Chain Profile') < 0 &&
      intelDef.headers.indexOf('Digital Transformation Signals') < 0 &&
      intelDef.headers.indexOf('eValuater Solution Fit') < 0,
      'Config.js Company Intelligence removes all 9 retired ESG/Supply Chain/Digital/eValuater columns'
    );
    assert(pmSetDef && pmSetDef.headers.length === 30, 'Config.js Persona Mapper Settings schema has 30 cleaned columns');
    assert(
      pmSetDef &&
      pmSetDef.headers.indexOf('Weight Business Need Fit') >= 0 &&
      pmSetDef.headers.indexOf('Weight ICP Fit') >= 0 &&
      pmSetDef.headers.every(function(h) { return h.indexOf('Include ') !== 0; }) &&
      pmSetDef.headers.indexOf('Weight ESG Reporting Relevance') < 0 &&
      pmSetDef.headers.indexOf('Weight eValuater Solution Fit') < 0,
      'Config.js Persona Mapper Settings replaces retired Include/Weight columns with Business Need Fit & ICP Fit'
    );
  }

  if (typeof PERSONA_MAPPER_HEADERS_ === 'object') {
    assert(PERSONA_MAPPER_HEADERS_.companies.length === 16, 'PersonaMapper.js companies header list has 16 columns');
    assert(PERSONA_MAPPER_HEADERS_.settings.length === 30, 'PersonaMapper.js settings header list has 30 columns');
  }
  if (typeof PERSONA_MAPPER_30_HEADERS !== 'undefined') {
    assert(PERSONA_MAPPER_30_HEADERS.length === 30, 'Code.js PERSONA_MAPPER_30_HEADERS has 30 columns');
  }

  if (typeof resolveValidatedCompanyFitWeights_ === 'function') {
    const defW = resolveValidatedCompanyFitWeights_(undefined, undefined, true);
    assert(defW.bn === 60 && defW.icp === 40, 'Missing weights default to 60/40');
    const emptyStrict = resolveValidatedCompanyFitWeights_('', '', false);
    assert(emptyStrict.bn === 60 && emptyStrict.icp === 40, 'Empty pair defaults cleanly to 60/40');
    const customW = resolveValidatedCompanyFitWeights_(70, 30, false);
    assert(customW.bn === 70 && customW.icp === 30, 'Valid 70/30 weights accepted');
    const zeroHundredW = resolveValidatedCompanyFitWeights_(0, 100, false);
    assert(zeroHundredW.bn === 0 && zeroHundredW.icp === 100, 'Boundary 0/100 weights accepted');
    const oneNinetyNineW = resolveValidatedCompanyFitWeights_(1, 99, false);
    assert(oneNinetyNineW.bn === 1 && oneNinetyNineW.icp === 99, 'Boundary 1/99 weights are not mis-scaled');
    const legacyDecW = resolveValidatedCompanyFitWeights_(0.6, 0.4, false);
    assert(legacyDecW.bn === 60 && legacyDecW.icp === 40, 'Legacy 0.6/0.4 decimal weights normalize to 60/40');
    const pctStrW = resolveValidatedCompanyFitWeights_('75%', '25%', false);
    assert(pctStrW.bn === 75 && pctStrW.icp === 25, 'Percent string weights normalize to 75/25');
    const badFallback = resolveValidatedCompanyFitWeights_(60, 50, true);
    assert(badFallback.bn === 60 && badFallback.icp === 40, 'Invalid legacy pair falls back to 60/40 when allowed');

    let threwBadSum = false;
    try { resolveValidatedCompanyFitWeights_(60, 50, false); } catch (e) { threwBadSum = true; }
    assert(threwBadSum === true, 'Strict save rejects weights not summing to 100%');

    let threwOutOfRange = false;
    try { resolveValidatedCompanyFitWeights_(-5, 105, false); } catch (e) { threwOutOfRange = true; }
    assert(threwOutOfRange === true, 'Strict save rejects negative or >100% weights');

    let threwHalfMissing = false;
    try { resolveValidatedCompanyFitWeights_(60, '', false); } catch (e) { threwHalfMissing = true; }
    assert(threwHalfMissing === true, 'Strict save rejects half-empty weight pair');
  }

  if (typeof computeSharedCompanyOpportunityScore_ === 'function' && typeof scoreCompanyOpportunity_ === 'function') {
    const sc6040 = computeSharedCompanyOpportunityScore_(90, 80, {}, {});
    assert(
      sc6040.valid === true && sc6040.score === 86 && sc6040.label === 'High' &&
      sc6040.breakdown === 'Business Need Fit: 90/100 (60%) + ICP Fit: 80/100 (40%) = 86/100',
      'Shared JS scorer calculates 90/80 at default 60/40 = 86 with audit breakdown'
    );
    const sc7030 = computeSharedCompanyOpportunityScore_(90, 80, { weightBusinessNeedFit: 70, weightIcpFit: 30 }, {});
    const pm7030 = scoreCompanyOpportunity_(
      { businessNeedFitScore: 90, icpFitScore: 80, scoreRationale: 'Verified filing' },
      { 'Weight Business Need Fit': 70, 'Weight ICP Fit': 30 }
    );
    assert(
      sc7030.score === 87 && pm7030.score === sc7030.score &&
      pm7030.rationale.indexOf('Business Need Fit: 90/100 (70%) + ICP Fit: 80/100 (30%) = 87/100') >= 0,
      'CompanyDiscovery and PersonaMapper produce identical weighted score (87) & breakdown'
    );
    const scComp = computeSharedCompanyOpportunityScore_(95, 95, { weightBusinessNeedFit: 60, weightIcpFit: 40 }, { isDirectCompetitor: true });
    assert(scComp.score === 0 && scComp.label === 'Disqualified - Direct Competitor', 'Shared JS scorer marks direct competitor 0 / Disqualified');
    const scMissing = computeSharedCompanyOpportunityScore_(undefined, 85, {}, {});
    assert(scMissing.valid === false && scMissing.score === null, 'Shared JS scorer rejects missing component score');
  }

  if (typeof hasUsableEvidenceForEmail_ === 'function' && typeof makeEmailQueueRecord_ === 'function') {
    const companyA = {
      'Company ID': 'CO-A',
      'Company Name': 'Apex Solar Corp',
      'Industry': 'Energy',
      'Country': 'Canada',
      'Business Triggers': 'Published 2026 CSRD readiness plan',
      'Evidence URLs': 'https://apexsolar.com/esg',
      'Verification Status': 'Verified'
    };
    const personaA = {
      name: 'Elena Vance',
      title: 'VP Sustainability',
      personaType: 'Economic Buyer',
      signal: 'Led CSRD readiness announcement',
      evidenceUrl: 'https://apexsolar.com/esg',
      buyingSignal: 'Active',
      personalizedHook: 'Noticed your 2026 CSRD readiness plan.',
      draftSubject: 'CSRD readiness at Apex Solar',
      draftEmail: 'Hi Elena,\n\nSaw Apex Solar published its 2026 CSRD readiness plan.\n\nOpen to a 1-page example?'
    };
    const snipsA = ['• Published 2026 CSRD readiness plan (Source: https://apexsolar.com/esg)'];
    assert(hasUsableEvidenceForEmail_(companyA, snipsA, personaA) === true, 'Path A detects usable cited company evidence');

    const queueA = makeEmailQueueRecord_(
      companyA,
      personaA,
      { score: 86, label: 'High' },
      90,
      ['https://apexsolar.com/esg'],
      { businessEmail: 'elena@apexsolar.com', emailDomain: 'apexsolar.com', emailSourceUrl: 'https://apexsolar.com/esg', emailDiscoveryMethod: 'Published', emailVerificationStatus: 'valid', emailVerificationDate: '2026-12-27', emailVerificationProvider: 'ZeroBounce', emailIdentityConfidence: 'High', emailVerificationNotes: 'valid' },
      { 'Campaign ID': 'CMP-TEST-1', 'Campaign Name': 'Test Campaign', 'Department': 'Growth Target', 'Sender Name': 'Alex Mercer', 'Sender Title': 'Solutions Consultant', 'Sender Company': 'Growth Target', 'Campaign Focus': 'ESG data management', 'Email CTA': '' },
      { domains: [], emails: [] },
      null,
      snipsA
    );
    assert(queueA['Draft Subject'] === 'CSRD readiness at Apex Solar' && queueA['Personalized Hook'] === 'Noticed your 2026 CSRD readiness plan.', 'Path A retains evidence-grounded Subject & Hook');

    const companyB = {
      'Company ID': 'CO-B',
      'Company Name': 'Beta Logistics Inc',
      'Industry': 'Freight & Logistics',
      'Country': 'United States',
      'Business Triggers': 'Not found',
      'Evidence URLs': '',
      'Verification Status': 'Needs review'
    };
    const personaB = {
      name: 'Marcus Chen',
      title: 'Director of Operations',
      personaType: 'Key Decision Maker',
      signal: 'Not found',
      evidenceUrl: '',
      buyingSignal: 'Relevant',
      personalizedHook: 'Speculative hook should be dropped',
      draftSubject: 'Invented trigger subject',
      draftEmail: 'Invented company-specific claim body'
    };
    assert(hasUsableEvidenceForEmail_(companyB, [], personaB) === false, 'Path B detects absence of usable company-specific or persona evidence');

    const queueB = makeEmailQueueRecord_(
      companyB,
      personaB,
      { score: 80, label: 'High' },
      88,
      [],
      { businessEmail: 'marcus@betalogistics.com', emailDomain: 'betalogistics.com', emailSourceUrl: '', emailDiscoveryMethod: 'Pattern Match', emailVerificationStatus: 'valid', emailVerificationDate: '2026-12-27', emailVerificationProvider: 'ZeroBounce', emailIdentityConfidence: 'High', emailVerificationNotes: 'valid' },
      { 'Campaign ID': 'CMP-TEST-1', 'Campaign Name': 'Test Campaign', 'Department': 'Growth Target', 'Sender Name': 'Alex Mercer', 'Sender Title': 'Solutions Consultant', 'Sender Company': '', 'Campaign Focus': 'automated compliance workflows', 'Custom Business Needs': '- Reducing manual spreadsheet follow-ups', 'Email CTA': 'Worth a brief 2-minute overview for {{company}}?' },
      { domains: [], emails: [] },
      null,
      []
    );
    assert(queueB['Personalized Hook'] === '', 'Path B clears speculative Personalized Hook');
    assert(queueB['Draft Subject'].indexOf('Invented trigger') < 0 && queueB['Draft Email'].indexOf('Invented company-specific') < 0, 'Path B replaces speculative AI draft with generic campaign Email 1');
    assert(queueB['Draft Email'].indexOf('Growth Target') >= 0 && queueB['Draft Email'].indexOf('eValuater') < 0 && queueB['Draft Email'].indexOf('Not found') < 0, 'Path B uses clean Growth Target framing with zero eValuater/Not found leaks');
    assert(queueB['Draft Email'].indexOf('Worth a brief 2-minute overview for Beta Logistics Inc?') >= 0 && queueB['Send Status'] === 'Queued', 'Path B expands campaign CTA and keeps Email 1 Queued/Draft-Only');

    const companyC = { 'Company ID': 'CO-C', 'Company Name': 'Gamma Mfg', 'Industry': 'Manufacturing', 'Business Triggers': 'Not found', 'Evidence URLs': '' };
    const personaC = { name: 'Dana Park', title: 'IT Architect', personaType: 'Technical Evaluator', signal: 'Spoke on ERP migration panel', evidenceUrl: 'https://conference.example.org/speakers/dana-park' };
    assert(hasUsableEvidenceForEmail_(companyC, [], personaC) === true, 'Path A accepts grounded persona signal + Evidence URL even if company triggers are Not found');
  }

  // 11. Test Stage 2: 54-Col Queue Sequence Schema, Reply Classifier (OOO vs. Human) & Follow-Up Drafts
  const expectedSeqHeaders = ['Sequence Step', 'Sequence Status', 'Next Follow-Up Due', 'Reply / Sequence Note'];
  if (typeof APP_CONFIG === 'object' && Array.isArray(APP_CONFIG.sheetDefinitions)) {
    const qDef = APP_CONFIG.sheetDefinitions.find(function(d) { return d.name === 'Prospect Review Queue'; });
    assert(
      qDef && qDef.headers.length === 54 &&
      expectedSeqHeaders.every(function(h, idx) { return qDef.headers[50 + idx] === h; }),
      'Config.js Prospect Review Queue schema has 54 columns ending with AY:BB sequence headers'
    );
  }
  if (typeof PERSONA_MAPPER_HEADERS_ === 'object' && Array.isArray(PERSONA_MAPPER_HEADERS_.queue)) {
    assert(
      PERSONA_MAPPER_HEADERS_.queue.length === 54 &&
      expectedSeqHeaders.every(function(h, idx) { return PERSONA_MAPPER_HEADERS_.queue[50 + idx] === h; }),
      'PersonaMapper.js queue header list matches 54-column sequence layout'
    );
  }

  if (typeof addBusinessDaysIso_ === 'function') {
    assert(addBusinessDaysIso_(new Date('2026-12-27T12:00:00Z'), 5, null) === '2027-01-01', '5 business days after Sun 2026-12-27 = 2027-01-01');
    assert(addBusinessDaysIso_(new Date('2026-12-28T12:00:00Z'), 7, null) === '2027-01-06', '7 business days after Mon 2026-12-28 = 2027-01-06');
  }

  if (typeof classifyReplyForSequence_ === 'function') {
    const dougOoo = classifyReplyForSequence_(
      'Reply received: Automatic reply: EcoVadis Silver & X-Rite supplier ESG data',
      '',
      new Date('2026-12-27T12:00:00Z'),
      null
    );
    assert(
      dougOoo.category === 'ooo' &&
      dougOoo.seqStatus === 'Paused (Out of Office)' &&
      dougOoo.stopPermanently === false &&
      dougOoo.notifyUser === false &&
      dougOoo.nextDueIso === '2027-01-03',
      'Doug Dang Automatic reply classifies as Paused (Out of Office) until 2027-01-03 without escalating'
    );

    const oooWithDate = classifyReplyForSequence_(
      'Out of office until Jan 5, 2027',
      'I am out of office until Jan 5, 2027.',
      new Date('2026-12-27T12:00:00Z'),
      null
    );
    assert(
      oooWithDate.category === 'ooo' && oooWithDate.nextDueIso === '2027-01-07',
      'OOO with explicit return date pauses until return date + 2 business days'
    );

    const optOutRep = classifyReplyForSequence_('Re: ESG', 'Unsubscribe please.', new Date('2026-12-28T12:00:00Z'), null);
    assert(optOutRep.category === 'opt_out' && optOutRep.seqStatus === 'Suppressed - Opt-Out' && optOutRep.isOptOut === true && optOutRep.notifyUser === false, 'Opt-out reply suppresses cleanly');

    const declineRep = classifyReplyForSequence_('Re: ESG', 'No thanks, we already have a tool.', new Date('2026-12-28T12:00:00Z'), null);
    assert(declineRep.category === 'not_interested' && declineRep.seqStatus === 'Closed — Not Interested' && declineRep.stopPermanently === true && declineRep.notifyUser === false, 'Soft decline closes sequence quietly');

    const refRep = classifyReplyForSequence_('Re: ESG', 'Please reach out to Sarah Smith instead.', new Date('2026-12-28T12:00:00Z'), null);
    assert(refRep.category === 'referral' && refRep.seqStatus === 'Stopped — Referral' && refRep.stopPermanently === true && refRep.notifyUser === true, 'Referral stops sequence & notifies user');

    const defRep = classifyReplyForSequence_('Re: ESG', 'Busy until Q3, check back next quarter.', new Date('2026-12-28T12:00:00Z'), null);
    assert(defRep.category === 'deferred' && defRep.seqStatus === 'Stopped — Deferred' && defRep.stopPermanently === true && defRep.notifyUser === true, 'Deferral stops sequence & notifies user');

    const humanRep = classifyReplyForSequence_(
      'Re: EcoVadis Silver',
      'Sounds interesting, tell me more.\n\nOn Sun, Dec 27, 2026 at 3:05 AM Harun wrote:\n> If this isn\'t relevant or you\'d prefer not to receive future emails from us, simply reply "Unsubscribe" or "Opt out".',
      new Date('2026-12-28T12:00:00Z'),
      null
    );
    assert(
      humanRep.category === 'replied' &&
      humanRep.seqStatus === 'Stopped — Replied (Action Needed)' &&
      humanRep.seqStatus.indexOf('Sales Qualified') < 0 &&
      humanRep.stopPermanently === true &&
      humanRep.notifyUser === true &&
      humanRep.isOptOut === false,
      'Human reply stops sequence & notifies neutrally without Sales Qualified or quoted-footer false opt-out'
    );
  }

  if (typeof buildFollowUpDraftCopy_ === 'function') {
    const fu2 = buildFollowUpDraftCopy_(
      {
        originalSubject: 'Re: Re: EcoVadis Silver',
        leadName: 'Marcus Chen',
        companyName: 'Beta Logistics',
        industry: 'Not found',
        personaType: 'Economic Buyer'
      },
      2,
      { senderName: 'Alex Mercer', senderTitle: 'VP', senderCompany: 'Growth Target', clientName: 'Growth Target' },
      { campaignFocus: 'supplier ESG reporting', customBusinessNeeds: '', emailCta: 'Worth a quick look for {{company}}?' }
    );
    assert(
      fu2.subject === 'Re: EcoVadis Silver' &&
      fu2.body.indexOf('hidden compliance risk') >= 0 &&
      fu2.body.indexOf('Worth a quick look for Beta Logistics?') >= 0 &&
      fu2.body.indexOf('Not found') < 0 &&
      fu2.body.indexOf('eValuater') < 0,
      'Email 2 follow-up deduplicates Re:, uses Economic Buyer angle, expands CTA & leaks zero Not found/eValuater'
    );

    const fu3 = buildFollowUpDraftCopy_(
      {
        originalSubject: 'EcoVadis Silver',
        leadName: 'Dana Park',
        companyName: 'Gamma Mfg',
        industry: 'Manufacturing',
        personaType: 'Technical Evaluator'
      },
      3,
      { senderName: 'Alex Mercer', senderTitle: 'VP', senderCompany: 'Growth Target', clientName: 'Growth Target' },
      { campaignFocus: 'supplier ESG reporting', customBusinessNeeds: '', emailCta: '' }
    );
    assert(
      fu3.subject === 'Re: EcoVadis Silver' &&
      fu3.body.indexOf('Closing the loop') >= 0 &&
      fu3.body.indexOf('Not found') < 0 &&
      fu3.body.indexOf('eValuater') < 0,
      'Email 3 final follow-up produces polite close-the-loop copy with zero leaks'
    );
  }

  // 12. Test Gemini Default Model Alignment, Cost-Aware Cascade & 402/Fatal Guards
  if (typeof APP_CONFIG === 'object') {
    assert(APP_CONFIG.defaultGeminiModel === 'gemini-3.8-flash', 'Config.js defaultGeminiModel is gemini-3.8-flash');
  }
  if (typeof resolvePersonaAiModel_ === 'function') {
    assert(resolvePersonaAiModel_('GEMINI', '') === 'gemini-3.8-flash', 'PersonaMapper default Gemini model resolves to gemini-3.8-flash');
    assert(resolvePersonaAiModel_('OPENAI', '') === 'gpt-4o', 'PersonaMapper default OpenAI model resolves to gpt-4o');
  }
  if (typeof buildGeminiCandidateModels_ === 'function') {
    const defCascade = buildGeminiCandidateModels_('', '');
    assert(
      defCascade.join(',') === 'gemini-3.8-flash,gemini-3.6-flash,gemini-3.5-flash-lite,gemini-4-hydrogen',
      'GeminiProvider default model cascade uses gemini-3.8-flash and descends by cost'
    );
    const c36 = buildGeminiCandidateModels_('gemini-3.6-flash', 'gemini-3.8-flash');
    assert(
      c36.join(',') === 'gemini-3.6-flash,gemini-3.5-flash-lite,gemini-3.8-flash,gemini-4-hydrogen',
      'gemini-3.6-flash falls back to gemini-3.5-flash-lite before higher-cost models'
    );
    const cLite = buildGeminiCandidateModels_('gemini-3.5-flash-lite', 'gemini-3.8-flash');
    assert(
      cLite.indexOf('gemini-4-hydrogen') < 0 && cLite.join(',') === 'gemini-3.5-flash-lite,gemini-3.6-flash,gemini-3.8-flash',
      '-lite Gemini model cascade never auto-upgrades into gemini-4-hydrogen'
    );
    const c4 = buildGeminiCandidateModels_('gemini-4-neon', 'gemini-3.8-flash');
    assert(
      c4.join(',') === 'gemini-4-neon,gemini-4-hydrogen,gemini-3.8-flash,gemini-3.6-flash,gemini-3.5-flash-lite',
      'Gemini 4 model cascades smoothly through 4-hydrogen then 3.x Flash tiers'
    );
  }
  if (typeof buildGeminiBillingBlockCacheKey_ === 'function') {
    const bk1 = buildGeminiBillingBlockCacheKey_('Growth Target', 'AIzaSyTestKey123456');
    const bk2 = buildGeminiBillingBlockCacheKey_('Pilot Acme', 'AIzaSyTestKey999999');
    assert(
      bk1 === 'GEMINI_BILLING_402_GROWTHTARGET_123456' && bk2 === 'GEMINI_BILLING_402_PILOTACME_999999',
      'Gemini 402 audit cache key isolates cleanly by normalized client and key suffix'
    );
  }
  if (typeof classifyPersonaAiBatchError_ === 'function') {
    const gem402Stop = classifyPersonaAiBatchError_(
      'Gemini API Error (402 on gemini-3.8-flash): Prepayment credits are depleted ... "status": "RESOURCE_EXHAUSTED"'
    );
    assert(
      gem402Stop.isHardStop === false &&
      gem402Stop.isProviderBatchStop === true &&
      gem402Stop.note === 'AI Billing / Credits Exhausted (402)',
      'PersonaMapper classifies Gemini 402 RESOURCE_EXHAUSTED as AI Billing / Credits Exhausted (402)'
    );
  }
  if (typeof isAutoPipelineFatalError_ === 'function') {
    assert(
      isAutoPipelineFatalError_('Discovery failed: Gemini API Error (402 on gemini-3.8-flash): Prepayment credits are depleted') === true,
      'AutoPipeline treats Gemini 402 Discovery error as fatal'
    );
    assert(
      isAutoPipelineFatalError_('Discovery failed: Gemini API Error (401 on gemini-3.8-flash): API key not valid') === true,
      'AutoPipeline treats Gemini 401 Discovery error as fatal'
    );
    assert(
      isAutoPipelineFatalError_('Discovery failed: Gemini API Error (403 on gemini-3.8-flash): PERMISSION_DENIED') === true,
      'AutoPipeline treats Gemini 403 Discovery error as fatal'
    );
    assert(
      isAutoPipelineFatalError_('Discovery failed: Gemini API Error (429 on gemini-3.8-flash): RESOURCE_EXHAUSTED') === true,
      'AutoPipeline treats Gemini 429 Discovery error as fatal'
    );
    assert(
      isAutoPipelineFatalError_('Persona Mapper stopped on "Growth Target" due to AI Billing / Credits Exhausted (402).') === true,
      'AutoPipeline treats PersonaMapper 402 stop as fatal'
    );
    assert(
      isAutoPipelineFatalError_('Discovery failed: Gemini returned an empty response') === false,
      'AutoPipeline does not misclassify empty Gemini response as fatal auth/billing error'
    );
  }
  if (typeof normalizeSourceUrl_ === 'function') {
    assert(
      normalizeSourceUrl_('HTTPS://Example.COM/Sustainability/#section') === 'https://example.com/sustainability' &&
      normalizeSourceUrl_('https://Acme.com/News///') === 'https://acme.com/news',
      'Canonical normalizeSourceUrl_ lowercases, strips fragments/trailing slashes & keeps test URLs valid'
    );
    assert(
      normalizeSourceUrl_('ftp://example.com/file') === '' && normalizeSourceUrl_('') === '',
      'Canonical normalizeSourceUrl_ rejects non-HTTP(S) and empty URLs safely'
    );
  }

  // 13. Test gemini-helium Support, Pattern Prediction Upgrades & Provider-Agnostic B2B Helpers
  if (typeof APP_CONFIG === 'object' && APP_CONFIG.guardrails && APP_CONFIG.guardrails.pricing) {
    const hRate = APP_CONFIG.guardrails.pricing['gemini-helium'];
    assert(
      Boolean(hRate && hRate.inputPer1M === 1.50 && hRate.outputPer1M === 7.50),
      'Config.js includes exact gemini-helium pricing ($1.50 / $7.50 per 1M)'
    );
  }
  if (typeof buildGeminiCandidateModels_ === 'function') {
    const cHelium = buildGeminiCandidateModels_('gemini-helium', 'gemini-3.8-flash');
    assert(
      cHelium.join(',') === 'gemini-helium,gemini-4-hydrogen,gemini-3.8-flash,gemini-3.6-flash,gemini-3.5-flash-lite',
      'gemini-helium cascades cleanly as a Gemini 4-tier model'
    );
  }
  if (typeof buildGeminiGenerationConfig_ === 'function') {
    const hCfg = buildGeminiGenerationConfig_('gemini-helium', { json: true }, false, true);
    assert(
      hCfg.temperature === undefined && hCfg.thinkingConfig && hCfg.thinkingConfig.thinkingLevel === 'low',
      'gemini-helium omits temperature and defaults thinkingLevel to low'
    );
    const hCfgMin = buildGeminiGenerationConfig_('gemini-helium', { json: true, thinkingLevel: 'minimal' }, false, true);
    assert(
      hCfgMin.temperature === undefined && hCfgMin.thinkingConfig && hCfgMin.thinkingConfig.thinkingLevel === 'minimal',
      'gemini-helium honors explicit minimal thinkingLevel'
    );
  }
  if (typeof detectEmailPatternName_ === 'function' &&
      typeof buildEmailFromPattern_ === 'function' &&
      typeof extractFirstAndLastTokens_ === 'function' &&
      typeof parseHunterEmailPattern_ === 'function' &&
      typeof buildAlternateEmailCandidates_ === 'function') {
    assert(
      detectEmailPatternName_('deroched@westinghouse.com', 'Dustin DeRoche') === 'lastf',
      'detectEmailPatternName_ recognizes lastf pattern'
    );
    assert(
      buildEmailFromPattern_('lastf', extractFirstAndLastTokens_('John Gehrling'), 'westinghouse.com', false) === 'gehrlingj@westinghouse.com',
      'buildEmailFromPattern_ builds lastf email'
    );
    assert(
      parseHunterEmailPattern_('{f}{last}') === 'flast' &&
      parseHunterEmailPattern_('{first}.{last}') === 'first.last' &&
      parseHunterEmailPattern_('{last}{f}') === 'lastf',
      'parseHunterEmailPattern_ maps Hunter pattern tokens cleanly'
    );
    const altsOneFail = buildAlternateEmailCandidates_(
      'John Gehrling',
      'westinghouse.com',
      'gehrlingj@westinghouse.com',
      { invalidPatterns: { flast: 1 }, validPatterns: {}, invalidEmails: { 'dderoche@westinghouse.com': true } },
      { emails: [] }
    );
    assert(
      altsOneFail[0] === 'john.gehrling@westinghouse.com' && altsOneFail[1] === 'jgehrling@westinghouse.com',
      'Single invalid email does not poison flast and prioritizes first.last -> flast'
    );
    const altsTwoFails = buildAlternateEmailCandidates_(
      'John Gehrling',
      'westinghouse.com',
      'gehrlingj@westinghouse.com',
      { invalidPatterns: { flast: 2 }, validPatterns: {}, invalidEmails: {} },
      { emails: [] }
    );
    assert(
      altsTwoFails.indexOf('jgehrling@westinghouse.com') < 0,
      'Two invalid outcomes on a pattern exclude it from alternates'
    );
  }
  if (typeof mapDiscoveryCountriesToIso2_ === 'function' && typeof mapSizeRangeToHunterHeadcounts_ === 'function') {
    assert(mapDiscoveryCountriesToIso2_('United States Only').join(',') === 'US', 'ISO-2 country mapper resolves United States Only -> US');
    assert(mapDiscoveryCountriesToIso2_('United Kingdom & Europe').length === 0, 'ISO-2 country mapper skips broad region targets');
    assert(mapSizeRangeToHunterHeadcounts_('500 - 1000').join(',') === '201-500,501-1000', 'Headcount mapper overlaps 500 - 1000 cleanly');
  }

  // 14. Test Growth Signal Web App Helpers, Quota Monitor, XSS Guard & Constant Parity
  if (typeof serializeWebAppJson_ === 'function') {
    const escaped = serializeWebAppJson_({ s: '</script>&\u2028\u2029' }, {});
    assert(
      escaped.indexOf('</script>') < 0 &&
      escaped.indexOf('\\u003c') >= 0 &&
      escaped.indexOf('\\u003e') >= 0 &&
      escaped.indexOf('\\u0026') >= 0 &&
      escaped.indexOf('\\u2028') >= 0 &&
      escaped.indexOf('\\u2029') >= 0,
      'serializeWebAppJson_ escapes HTML angle brackets, ampersands, and JS line separators'
    );
    assert(serializeWebAppJson_(undefined, []) === '[]', 'serializeWebAppJson_ applies fallback on undefined');
  }

  if (typeof sortGrowthSignalClients_ === 'function') {
    const sortedClients = sortGrowthSignalClients_(['Zebra Inc', 'acme corp', 'Growth Target', 'Acme Corp']);
    assert(
      sortedClients.join(',') === 'Growth Target,acme corp,Zebra Inc',
      'sortGrowthSignalClients_ pins Growth Target first, deduplicates case-insensitively, and sorts A-Z'
    );
    assert(sortGrowthSignalClients_([]).join(',') === 'Growth Target', 'sortGrowthSignalClients_ defaults empty list to Growth Target');
  }

  if (typeof estimateUtf8ByteLength_ === 'function' && typeof summarizePropertiesStoreQuota_ === 'function') {
    assert(estimateUtf8ByteLength_('abc') === 3, 'estimateUtf8ByteLength_ measures ASCII bytes accurately');
    assert(estimateUtf8ByteLength_('—') === 3, 'estimateUtf8ByteLength_ measures BMP em-dash as 3 bytes');
    assert(estimateUtf8ByteLength_('🚨') === 4, 'estimateUtf8ByteLength_ measures surrogate-pair emoji as 4 bytes');

    const okQuota = summarizePropertiesStoreQuota_({
      GEMINI_API_KEY: 'secret-value-never-returned',
      API_LEDGER_META: '{"dateIso":"2026-12-31","sheetLastRow":10}'
    }, 'ScriptProperties');
    assert(
      okQuota.status === 'OK' &&
      okQuota.suspiciousBlobKeys.length === 0 &&
      okQuota.largestKeys.length === 2 &&
      okQuota.largestKeys.every(function(k) { return k.value === undefined; }),
      'summarizePropertiesStoreQuota_ reports OK and never returns raw property values'
    );

    const warnBlobQuota = summarizePropertiesStoreQuota_({
      REPORT_HTML_BLOB_1: 'x'.repeat(120)
    }, 'ScriptProperties');
    assert(warnBlobQuota.status === 'WARN' && warnBlobQuota.suspiciousBlobKeys.length === 1, 'summarizePropertiesStoreQuota_ flags blob-named keys');

    const critKeyQuota = summarizePropertiesStoreQuota_({
      HUGE_PROP: 'a'.repeat(8900)
    }, 'DocumentProperties');
    assert(critKeyQuota.status === 'CRITICAL' && critKeyQuota.keysOverCritBytes === 1, 'summarizePropertiesStoreQuota_ flags near-9KB value as CRITICAL');

    const queueWarnQuota = summarizePropertiesStoreQuota_({
      API_LOG_Q_TEST1: '{"usageId":"TEST1"}'
    }, 'ScriptProperties');
    assert(queueWarnQuota.queueCount === 1 && queueWarnQuota.status === 'WARN', 'summarizePropertiesStoreQuota_ surfaces un-drained API_LOG_Q_* queue items');
  }

  if (typeof wbCalcVerificationAge_ === 'function') {
    const missingAge = wbCalcVerificationAge_('', null);
    assert(missingAge.hasDate === false && missingAge.isExpired90d === true, 'wbCalcVerificationAge_ flags missing date as expired (>90d)');

    const freshAge = wbCalcVerificationAge_(new Date(Date.now() - 10 * 86400000), null);
    assert(freshAge.hasDate === true && freshAge.isExpired90d === false && freshAge.ageDays >= 9 && freshAge.ageDays <= 11, 'wbCalcVerificationAge_ marks 10-day-old verification fresh');

    const expiredAge = wbCalcVerificationAge_(new Date(Date.now() - 95 * 86400000), null);
    assert(expiredAge.hasDate === true && expiredAge.isExpired90d === true && expiredAge.ageDays >= 94, 'wbCalcVerificationAge_ flags 95-day-old verification expired');
  }

  if (typeof wbIsUnknownProvenance_ === 'function') {
    assert(
      wbIsUnknownProvenance_('') === true &&
      wbIsUnknownProvenance_('Unknown') === true &&
      wbIsUnknownProvenance_('Not found') === true &&
      wbIsUnknownProvenance_('Unknown / Not Found') === true &&
      wbIsUnknownProvenance_('Canada (CASL)') === false &&
      wbIsUnknownProvenance_('Public Web Source (Published)') === false,
      'wbIsUnknownProvenance_ detects blank/Unknown AW:AX values cleanly'
    );
  }

  if (typeof wbHasPlaceholderOrSentinel_ === 'function') {
    assert(wbHasPlaceholderOrSentinel_('Intro for [Company]', '', 'Hi there') === true, 'wbHasPlaceholderOrSentinel_ catches [Company] placeholder');
    assert(wbHasPlaceholderOrSentinel_('Quick question', '', 'Hi, tailored for {{company}}') === true, 'wbHasPlaceholderOrSentinel_ catches unresolved {{company}} token');
    assert(wbHasPlaceholderOrSentinel_('Hi', 'Not found', 'Clean body') === true, 'wbHasPlaceholderOrSentinel_ catches Not found sentinel');
    assert(wbHasPlaceholderOrSentinel_('ESG workflow note', 'Saw your 2026 sustainability report.', 'Hi Elena, happy to share a brief example.') === false, 'wbHasPlaceholderOrSentinel_ allows clean Path A copy');
  }

  if (typeof wbParseCooldownInfo_ === 'function') {
    const recentCdDate = Utilities.formatDate(new Date(Date.now() - 5 * 86400000), 'UTC', 'yyyy-MM-dd');
    assert(wbParseCooldownInfo_('').state === 'unmapped', 'wbParseCooldownInfo_ classifies blank as unmapped');
    assert(wbParseCooldownInfo_(recentCdDate + ' | 0 Personas (30d cooldown)').state === 'cooldown', 'wbParseCooldownInfo_ classifies recent 0 Personas as cooldown');
    assert(wbParseCooldownInfo_('2026-12-20 | 0 Personas (Stopped after retry)').state === 'stopped', 'wbParseCooldownInfo_ classifies stopped after retry');
    assert(wbParseCooldownInfo_('2026-12-20 | Failed Run (AI Billing / Credits Exhausted (402))').state === 'failed', 'wbParseCooldownInfo_ classifies Failed Run');
    assert(wbParseCooldownInfo_('2026-12-20 | 1 Persona (0 valid email)').state === 'zero_valid_email', 'wbParseCooldownInfo_ classifies 0 valid email');
    assert(wbParseCooldownInfo_('2026-12-20 | 2 Personas').state === 'mapped', 'wbParseCooldownInfo_ classifies mapped count');
  }

  if (typeof WB_ALLOWED_SEQUENCE_STATUSES_ !== 'undefined' && Array.isArray(WB_ALLOWED_SEQUENCE_STATUSES_)) {
    assert(
      WB_ALLOWED_SEQUENCE_STATUSES_.length === 10 &&
      WB_ALLOWED_SEQUENCE_STATUSES_.indexOf('Stopped — Replied (Action Needed)') >= 0 &&
      WB_ALLOWED_SEQUENCE_STATUSES_.indexOf('Closed — Not Interested') >= 0 &&
      WB_ALLOWED_SEQUENCE_STATUSES_.indexOf('Suppressed - Opt-Out') >= 0 &&
      WB_ALLOWED_SEQUENCE_STATUSES_.indexOf('Suppressed - Hard Bounce') >= 0 &&
      WB_ALLOWED_SEQUENCE_STATUSES_.every(function(s) { return s.indexOf('Sales Qualified') < 0; }),
      'WB_ALLOWED_SEQUENCE_STATUSES_ matches 10 exact SheetSetup strings with no Sales Qualified tag'
    );
  }

  if (typeof WB_ALLOWED_SUPPRESSION_LIST_NAMES_ !== 'undefined' && Array.isArray(WB_ALLOWED_SUPPRESSION_LIST_NAMES_)) {
    assert(
      WB_ALLOWED_SUPPRESSION_LIST_NAMES_.length === 6 &&
      WB_ALLOWED_SUPPRESSION_LIST_NAMES_.indexOf('Client - Account') < 0,
      'WB_ALLOWED_SUPPRESSION_LIST_NAMES_ lists all 6 non-client Lists & Settings types'
    );
  }

  if (typeof wbIsUncertainSendError_ === 'function') {
    assert(wbIsUncertainSendError_('DO NOT AUTO-RETRY: Ambiguous dispatch error') === true, 'wbIsUncertainSendError_ catches DO NOT AUTO-RETRY:');
    assert(wbIsUncertainSendError_('IN_FLIGHT_RESERVED: Dispatching...') === true, 'wbIsUncertainSendError_ catches IN_FLIGHT_RESERVED:');
    assert(wbIsUncertainSendError_('DISPATCHED_STATUS_WRITE_FAILED (Sent): timeout') === true, 'wbIsUncertainSendError_ catches DISPATCHED_STATUS_WRITE_FAILED');
    assert(wbIsUncertainSendError_('Invalid email syntax') === false, 'wbIsUncertainSendError_ ignores non-ambiguous pre-send errors');
  }

  if (typeof addSenderBusinessDaysIso_ === 'function') {
    assert(addSenderBusinessDaysIso_(new Date('2026-12-28T12:00:00Z'), 5, null) === '2027-01-04', 'addSenderBusinessDaysIso_ skips weekends (Mon + 5bd = next Mon)');
  }

  const result = 'Passed ' + checks + ' offline checks across Gemini Grounding, OpenAI Citations, Tab 8/9 Schemas, Deduplication, Batch Upsert Caching, Auto-Triage Policy, Evidence Binding, Geo/Industry Gates, Signal Dates, Validation, Provider Bypasses, 60/40 Scoring, Cleaned Schemas, Email 1 Grounding/Fallback, Sequence Schema, Reply Classifier, Follow-Up Drafts, Gemini Cascade/402/Helium, Pattern Prediction & Growth Signal Web App Helpers.';
  console.log(result);
  return result;
}