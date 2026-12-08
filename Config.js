/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * GLOBAL SYSTEM CONFIGURATION & WORKSPACE DEFINITIONS
 * ============================================================================
 * File: Config.gs / Config.js
 *
 * Provides frozen master settings, API property keys, model designations,
 * Search API & B2B Database provider definitions, pricing rates, budget
 * guardrails, and canonical header schemas across all 13 core project tabs
 * plus the Email Performance & Deliverability Module.
 * ============================================================================
 */

const APP_CONFIG = Object.freeze({
  appName: 'AI Prospecting Studio + Persona Mapper',
  version: '2.0',
  defaultAIProvider: 'GEMINI',
  defaultGeminiModel: 'gemini-3.8-flash',
  defaultOpenAiModel: 'gpt-4o',
  geminiApiKeyProperty: 'GEMINI_API_KEY',
  openAiApiKeyProperty: 'OPENAI_API_KEY',

  // Search API Script Property Keys & Endpoints (Client-Scoped via CLIENT_{NAME}_*)
  serperApiKeyProperty: 'SERPER_API_KEY',
  serperSearchUrl: 'https://google.serper.dev/search',
  searchApiIoKeyProperty: 'SEARCHAPI_API_KEY',
  searchApiIoUrl: 'https://www.searchapi.io/api/v1/search',
  searchApiIoAccountUrl: 'https://www.searchapi.io/api/v1/me',
  serpApiKeyProperty: 'SERPAPI_API_KEY',
  serpApiSearchUrl: 'https://serpapi.com/search.json',
  serpApiAccountUrl: 'https://serpapi.com/account.json',
  customSearchApiKeyProperty: 'CUSTOM_SEARCH_API_KEY',

  // B2B Contact & Company Database Script Property Keys & Endpoints (Client-Scoped via CLIENT_{NAME}_*)
  apolloApiKeyProperty: 'APOLLO_API_KEY',
  apolloAuthHealthUrl: 'https://api.apollo.io/api/v1/auth/health',
  apolloPeopleSearchUrl: 'https://api.apollo.io/api/v1/mixed_people/api_search',
  apolloPeopleMatchUrl: 'https://api.apollo.io/api/v1/people/match',
  apolloCompanySearchUrl: 'https://api.apollo.io/api/v1/mixed_companies/search',
  apolloOrgEnrichUrl: 'https://api.apollo.io/api/v1/organizations/enrich',
  hunterApiKeyProperty: 'HUNTER_API_KEY',
  hunterAccountUrl: 'https://api.hunter.io/v2/account',
  hunterEmailFinderUrl: 'https://api.hunter.io/v2/email-finder',
  hunterDomainSearchUrl: 'https://api.hunter.io/v2/domain-search',
  hunterEmailVerifierUrl: 'https://api.hunter.io/v2/email-verifier',
  hunterDiscoverUrl: 'https://api.hunter.io/v2/discover',
  hunterCompanyFindUrl: 'https://api.hunter.io/v2/companies/find',
  pdlApiKeyProperty: 'PDL_API_KEY',
  pdlPersonEnrichUrl: 'https://api.peopledatalabs.com/v5/person/enrich',
  pdlCompanyCleanUrl: 'https://api.peopledatalabs.com/v5/company/clean',
  pdlCompanySearchUrl: 'https://api.peopledatalabs.com/v5/company/search',
  pdlCompanyEnrichUrl: 'https://api.peopledatalabs.com/v5/company/enrich',
  customB2bApiKeyProperty: 'CUSTOM_B2B_API_KEY',

  openAiResponsesUrl: 'https://api.openai.com/v1/responses',
  openAiChatCompletionsUrl: 'https://api.openai.com/v1/chat/completions',
  defaultEmailVerifier: 'ZeroBounce',
  defaultSearchProvider: 'None (AI Grounding Only)',
  defaultB2bDbProvider: 'None',
  defaultSenderMode: 'Workspace Gmail (Drafts Only)',
  defaultPersonasPerCompany: 2,
  zeroPersonaCooldownDays: 30,
  emailVerificationTtlDays: 90,
  emailEventsSheetName: 'EmailEvents',
  deliverabilityDashboardSheetName: 'Email Deliverability',
  deliverabilityLookbackDays: 7,
  deliverabilityDeliveryGraceHours: 4,

  // Canonical Provider Option Lists (Used by ControlPanel, Audits & Agents)
  searchProviders: Object.freeze([
    'None (AI Grounding Only)',
    'Serper.dev (Google Search)',
    'SearchAPI.io (Google Search)',
    'SerpApi (Google Search)',
    'Custom HTTPS'
  ]),
  b2bDbProviders: Object.freeze([
    'None',
    'Apollo.io',
    'Hunter.io',
    'People Data Labs',
    'Auto Waterfall (Apollo -> Hunter -> PDL)',
    'Custom HTTPS'
  ]),
  b2bAutoWaterfallOrder: Object.freeze([
    'Apollo.io',
    'Hunter.io',
    'People Data Labs'
  ]),

  // API Financial & Guardrail Defaults (Configurable per Client in Agent Settings / Script Properties)
  guardrails: Object.freeze({
    defaultDailySpendCapUsd: 10.00,        // Max daily spend limit in USD before hard exit
    defaultApiReservationUsd: 0.30,        // Default pre-flight hold when caller omits reserveUsd / sizing
    defaultMinVerifierCredits: 500,        // Minimum email verification credits before email alert
    defaultMinSearchCredits: 100,          // Minimum Search API credits before low-credit warning
    defaultMinB2bCredits: 50,              // Minimum B2B DB credits before low-credit warning
    // Standard Pricing Rates (per 1 Million tokens for LLMs, per unit/query for search, grounding, B2B & verifiers)
    pricing: Object.freeze({
      'gemini-4-carbon':         { inputPer1M: 2.00,  outputPer1M: 10.00 },
      'gemini-4-argon':          { inputPer1M: 2.00,  outputPer1M: 10.00 },
      'gemini-4-neon':           { inputPer1M: 3.00,  outputPer1M: 15.00 },
      'gemini-4-hydrogen':       { inputPer1M: 1.50,  outputPer1M: 7.50 },
      'gemini-3.8-flash':        { inputPer1M: 0.75,  outputPer1M: 3.75 },
      'gemini-3.6-flash':        { inputPer1M: 0.75,  outputPer1M: 3.75 },
      'gemini-3.5-flash-lite':   { inputPer1M: 0.30,  outputPer1M: 2.50 },
      'gemini-3.1-flash-lite':   { inputPer1M: 0.25,  outputPer1M: 1.50 },
      'gemini-3.1-pro':          { inputPer1M: 2.00,  outputPer1M: 12.00 },
      'gemini-3-flash':          { inputPer1M: 0.50,  outputPer1M: 3.00 },
      'gemini-2.5-flash-lite':   { inputPer1M: 0.10,  outputPer1M: 0.40 },
      'gemini-2.5-flash':        { inputPer1M: 0.30,  outputPer1M: 2.50 },
      'gemini-2.5-pro':          { inputPer1M: 1.25,  outputPer1M: 10.00 },
      'gemini-2.0-flash':        { inputPer1M: 0.10,  outputPer1M: 0.40 },
      'gemini-1.5-pro':          { inputPer1M: 1.25,  outputPer1M: 5.00 },
      'gpt-6.2-astra':           { inputPer1M: 8.00,  outputPer1M: 40.00 },
      'gpt-6.2-sol':             { inputPer1M: 2.00,  outputPer1M: 10.00 },
      'gpt-6.1-sol':             { inputPer1M: 2.00,  outputPer1M: 10.00 },
      'gpt-6.1-terra':           { inputPer1M: 1.00,  outputPer1M: 5.00 },
      'gpt-6-astra':             { inputPer1M: 10.00, outputPer1M: 50.00 },
      'gpt-6-sol':               { inputPer1M: 2.00,  outputPer1M: 10.00 },
      'gpt-6-luna':              { inputPer1M: 0.10,  outputPer1M: 0.50 },
      'gpt-5.6-sol':             { inputPer1M: 5.00,  outputPer1M: 30.00 },
      'gpt-5.6-terra':           { inputPer1M: 2.00,  outputPer1M: 12.00 },
      'gpt-5.6-luna':            { inputPer1M: 0.20,  outputPer1M: 1.20 },
      'gpt-5.5':                 { inputPer1M: 5.00,  outputPer1M: 30.00 },
      'gpt-5.4-mini':            { inputPer1M: 0.75,  outputPer1M: 4.50 },
      'gpt-5.4':                 { inputPer1M: 2.50,  outputPer1M: 15.00 },
      'gpt-5.2':                 { inputPer1M: 1.75,  outputPer1M: 14.00 },
      'gpt-5.1':                 { inputPer1M: 1.25,  outputPer1M: 10.00 },
      'gpt-5-mini':              { inputPer1M: 0.25,  outputPer1M: 2.00 },
      'gpt-5-nano':              { inputPer1M: 0.05,  outputPer1M: 0.40 },
      'gpt-5':                   { inputPer1M: 1.25,  outputPer1M: 10.00 },
      'gpt-4o':                  { inputPer1M: 2.50,  outputPer1M: 10.00 },
      'gpt-4o-mini':             { inputPer1M: 0.15,  outputPer1M: 0.60 },
      'gpt-4.1':                 { inputPer1M: 2.00,  outputPer1M: 8.00 },
      'gpt-4.1-mini':            { inputPer1M: 0.80,  outputPer1M: 3.20 },
      'o3':                      { inputPer1M: 2.00,  outputPer1M: 8.00 },
      'o1-mini':                 { inputPer1M: 1.10,  outputPer1M: 4.40 },
      'o4-mini':                 { inputPer1M: 1.10,  outputPer1M: 4.40 },
      'OpenAI Web Search':       { costPerUnit: 0.010 },
      'Gemini Search Grounding': { costPerUnit: 0.014 },
      'Serper':                  { costPerUnit: 0.001 },
      'Serper.dev':              { costPerUnit: 0.001 },
      'SearchAPI.io':            { costPerUnit: 0.004 },
      'SerpApi':                 { costPerUnit: 0.015 },
      'Custom Search':           { costPerUnit: 0.002 },
      'Apollo Search':           { costPerUnit: 0.000 },
      'Apollo Company Search':   { costPerUnit: 0.000 },
      'Apollo.io':               { costPerUnit: 0.020 },
      'Hunter Discover':         { costPerUnit: 0.000 },
      'Hunter.io':               { costPerUnit: 0.025 },
      'Hunter Verifier':         { costPerUnit: 0.011 },
      'PDL Company':             { costPerUnit: 0.100 },
      'People Data Labs':        { costPerUnit: 0.280 },
      'Custom B2B':              { costPerUnit: 0.025 },
      'ZeroBounce':              { costPerUnit: 0.007 },
      'MillionVerifier':         { costPerUnit: 0.003 },
      'NeverBounce':             { costPerUnit: 0.008 },
      'Custom HTTPS':            { costPerUnit: 0.005 }
    })
  }),

  // Confirmed Tab Schemas (Exact 13 Core Tabs + 2 Deliverability Module Tabs)
  sheetDefinitions: [
    {
      name: 'Dashboard',
      headers: ['Campaign ID', 'Campaign Name', 'Department', 'Status', 'Companies Found', 'Outreach Drafts Created', 'Last Run']
    },
    {
      name: 'API_Usage_Log',
      headers: [
        'Timestamp', 'Campaign ID', 'Service Name', 'Operation', 'HTTP Status',
        'Input Tokens / Units', 'Output Tokens', 'Est. Cost ($)', 'Status', 'Details / Error'
      ]
    },
    {
      name: 'Campaigns',
      headers: [
        'Campaign ID', 'Campaign Name', 'Department', 'Status', 'Target Countries',
        'Target Industries', 'Company Size', 'Discovery Limit', 'Research Depth',
        'Evidence Period Months', 'Min Company Score', 'Min Persona Score',
        'Min Email Priority Score', 'Target Titles', 'Campaign Focus', 'Search Keywords',
        'Custom Business Needs', 'AI Provider', 'AI Model', 'Email Verifier Provider',
        'Email Verifier Endpoint', 'Email Sender Provider', 'Email Sender Endpoint',
        'Sender Name', 'Sender Title', 'Sender Company', 'Campaign Config JSON', 'Last Modified'
      ]
    },
    {
      name: 'Company Intelligence',
      headers: [
        'Campaign ID', 'Campaign Name', 'Company ID', 'Company Name', 'Country',
        'Industry', 'Company Size', 'ESG Frameworks', 'Reporting Obligations',
        'ESG Reporting Maturity', 'Supply Chain Profile', 'Scope 3 Exposure',
        'Sustainability Data Needs', 'Digital Transformation Signals', 'ESG Governance',
        'Business Triggers', 'eValuater Solution Fit', 'Company Opportunity Score',
        'Company Opportunity', 'Evidence URLs', 'Evidence Checked Date',
        'Verification Status', 'Human Review Status', 'Last Enriched At', 'Company Score Rationale'
      ]
    },
    {
      name: 'Persona Leads',
      headers: [
        'Campaign ID', 'Campaign Name', 'Company ID', 'Company Name', 'Industry',
        'Persona ID', 'Name', 'Title', 'Persona Type', 'LinkedIn URL', 'Signal',
        'Signal Date', 'Evidence URL', 'Buying Signal', 'Verification Status',
        'Confidence', 'Persona Fit Score', 'Personalized Hook', 'Review Status',
        'Last Verified At', 'Business Email', 'Email Domain', 'Email Source URL',
        'Email Discovery Method', 'Email Verification Status', 'Email Verification Date',
        'Email Verification Provider', 'Email Identity Confidence', 'Email Verification Notes'
      ]
    },
    {
      name: 'Persona Mapper Settings',
      headers: [
        'Campaign ID', 'Campaign Name', 'Persona Mapper Enabled', 'AI Provider',
        'AI Model', 'Persona Titles', 'Search Keywords', 'Campaign Focus',
        'Evidence Period Months', 'Research Depth', 'Include ESG Reporting Obligations',
        'Include ESG Reporting Maturity', 'Include Supply Chain Complexity',
        'Include Scope 3 Exposure', 'Include Sustainability Data Challenges',
        'Include Digital Transformation', 'Include ESG Governance', 'Include Business Triggers',
        'Include eValuater Solution Fit', 'Weight ESG Reporting Relevance',
        'Weight Supply Chain Complexity', 'Weight Sustainability Data Needs',
        'Weight Digital Transformation Relevance', 'Weight Business Triggers',
        'Weight eValuater Solution Fit', 'Minimum Company Opportunity Score',
        'Minimum Persona Confidence', 'Minimum Email Priority Score',
        'Human Approval Required', 'Auto Send Enabled', 'Email Priority Weight Company Score',
        'Email Priority Weight Persona Fit', 'Email Priority Weight Buying Signal',
        'Notes', 'Max Companies Per Run', 'Email Verification Provider',
        'Email Verification Endpoint', 'Email Sender Provider', 'Email Sender Endpoint',
        'Search Provider', 'B2B DB Provider', 'Sender Email', 'Personas Per Company'
      ]
    },
    {
      name: 'Prospect Review Queue',
      headers: [
        'Campaign ID', 'Campaign Name', 'Company ID', 'Company Name', 'Persona ID',
        'Name', 'Title', 'Business Email', 'Company Opportunity Score', 'Persona Fit Score',
        'Buying Signal', 'Priority Score', 'Priority Tier', 'Priority Score Rationale',
        'Draft Subject', 'Draft Email', 'Evidence URLs', 'Review Status', 'Reviewer',
        'Reviewer Notes', 'Reviewed At', 'Human Approval Status', 'Approved By',
        'Approved At', 'Send Status', 'Sent At', 'Send Error', 'Country', 'Industry',
        'Company Opportunity', 'Persona Type', 'LinkedIn URL', 'Email Domain',
        'Email Source URL', 'Email Discovery Method', 'Email Verification Status',
        'Email Verification Date', 'Email Verification Provider', 'Email Identity Confidence',
        'Email Verification Notes', 'Queue Status', 'Compliance Status', 'Suppression Check',
        'Date Added', 'Personalized Hook', 'Dispatch Mode', 'Thread / Message ID', 'Draft Created At',
        'Jurisdiction', 'Lawful Basis / Provenance'
      ]
    },
    {
      name: 'Campaign Configuration',
      headers: ['Parameter', 'Configured Value', 'Description']
    },
    {
      name: 'Company Database',
      headers: [
        'Company ID', 'Company Name', 'Domain', 'Country', 'Industry',
        'Employee Size', 'Discovery Method', 'Discovery Date', 'Status', 'Campaign ID',
        'Persona Mapping Status'
      ]
    },
    {
      name: 'Research Evidence',
      headers: [
        'Evidence ID', 'Campaign ID', 'Entity Name', 'Entity Type',
        'Search Query Used', 'Grounding Evidence URL', 'Extracted Snippet / Signal',
        'Verification Score', 'Date Captured'
      ]
    },
    {
      name: 'Agent Settings',
      headers: ['Category', 'Setting Key', 'Value', 'Status / Description']
    },
    {
      name: 'Execution Logs',
      headers: ['Timestamp', 'Campaign ID', 'Action', 'Target', 'Status', 'Details']
    },
    {
      name: 'Lists & Settings',
      headers: ['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added']
    },
    {
      name: 'EmailEvents',
      headers: [
        'event_id', 'client_id', 'campaign_id', 'provider', 'provider_message_id',
        'event_type', 'event_date', 'recipient', 'smtp_code', 'bounce_type', 'reason'
      ]
    },
    {
      name: 'Email Deliverability',
      headers: []
    }
  ]
});