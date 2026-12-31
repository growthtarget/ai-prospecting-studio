/**
 * ============================================================================
 * AI PROSPECTING STUDIO + PERSONA MAPPER (v2.0)
 * AUTOMATED SHEET & DROPDOWN SETUP ENGINE
 * ============================================================================
 * File: SheetSetup.gs / SheetSetup.js
 *
 * PURPOSE:
 * 1. Manages "Lists & Settings" client registry ("Client - Account") & suppression
 *    dropdowns with Client Scope, Reason / Source & Date Added (Cols A:F),
 *    keeping Client - Account rows cleanly pinned at the top.
 * 2. Preserves locked 38 parameters in "Campaign Configuration" & 28 columns in "Campaigns".
 * 3. Dynamically binds Client / Owner dropdowns from active "Client - Account" rows
 *    (including "Email Deliverability" filter dropdowns).
 * 4. Enforces plain integer formatting (0) on limit/score columns and ISO-8601
 *    date/timestamp formatting across operational tabs.
 * 5. Ensures "Persona Mapper Settings" exposes Search Provider, B2B DB Provider,
 *    Sender Email & Personas Per Company (AN:AQ) without shifting Cols 1..39.
 * 6. Ensures "Prospect Review Queue" includes tracking cols (AT:AV) and
 *    compliance provenance cols (AW:AX) without shifting existing cols A:AS.
 * 7. Ensures "Company Database" includes trailing "Persona Mapping Status" (Col K)
 *    for the 30-day zero-persona cooldown.
 * 8. Cleans obsolete duplicate EMAIL_VERIFICATION_API_KEY row from "Agent Settings",
 *    converts Dashboard counts (B8:B11, C12, Rollup E:F) to live COUNTIFS formulas,
 *    adds concise header notes, and repairs "Execution Logs" (6 canonical cols A:F).
 * 9. Exposes fast-path delegation wrappers ensurePersonaMapperSheets_() and
 *    ensureCanonicalExecutionLogsSheet_() with safe standalone execution fallbacks.
 * ============================================================================
 */

function getSetupSpreadsheet_() {
  if (typeof getMasterSpreadsheet_ === 'function') {
    return getMasterSpreadsheet_();
  }
  if (typeof getStudioSpreadsheet_ === 'function') {
    return getStudioSpreadsheet_();
  }
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.getActive();
}

function safeSetupToast_(ss, message, title, seconds) {
  if (typeof safeToast_ === 'function') {
    safeToast_(ss, message, title, seconds);
    return;
  }
  try {
    const target = ss || getSetupSpreadsheet_();
    if (target && typeof target.toast === 'function') {
      target.toast(String(message || ''), String(title || 'Growth Signal'), Number(seconds) || 5);
    }
  } catch (e) {}
}

/**
 * Headless Web App wrapper to safely initialize/verify all 15 sheet formats & validations.
 */
function runHeadlessSheetsSetup() {
  if (typeof assertWebAppAuthorizedUser_ === 'function') {
    assertWebAppAuthorizedUser_();
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Spreadsheet is busy with another operation. Please retry shortly.');
  }
  try {
    setupAllSheetsAndDropdowns();
    return {
      success: true,
      message: 'All 15 tabs formatted, live Dashboard COUNTIFS applied, and dropdown validations verified.'
    };
  } finally {
    try { lock.releaseLock(); } catch (eRel) {}
  }
}

function setupAllSheetsAndDropdowns() {
  const ss = getSetupSpreadsheet_();
  if (!ss) return;

  // 1. Setup Dashboard if brand new (or upgrade/repair KPI & Rollup labels + live COUNTIFS formulas)
  setupDashboardTabIfEmpty_(ss);

  // 2. Setup Lists & Settings first so active "Client - Account" rows are seeded, sorted & ready
  setupListsAndSettingsTabDropdowns(ss);

  // 3. Migrate legacy department strings (e.g. "ESG Advisory") to real Client names before strict validations
  migrateLegacyClientNames_(ss);

  // 4. Setup API Usage Log Tab
  setupApiUsageLogTab(ss);

  // 5. Setup Campaigns Tab with 28 Canonical Headers, Number Formats & Dynamic Client Dropdown
  setupCampaignsTabDropdowns(ss);

  // 6. Setup Company Intelligence Tab with 25 Canonical Headers & Dropdowns
  setupCompanyIntelligenceTabDropdowns(ss);

  // 7. Setup Persona Leads Tab with 29 Canonical Headers & Dropdowns
  setupPersonaLeadsTabDropdowns(ss);

  // 8. Setup Persona Mapper Settings (39 Core + 4 Trailing Cols AN:AQ) & Validations
  setupPersonaMapperSettingsTabDropdowns_(ss);

  // 9. Setup Prospect Review Queue Tab with 45 Base + Tracking (AT:AV) + Provenance (AW:AX)
  setupReviewQueueTabDropdowns(ss);

  // 10. Setup Campaign Configuration with Locked 38 Parameters & Dynamic Client Dropdowns
  setupCampaignConfigurationTab(ss);

  // 11. Setup Company Database (10 Core + Trailing Col K "Persona Mapping Status")
  setupCompanyDatabaseTab_(ss);

  // 12. Ensure Research Evidence (9 Canonical Headers)
  setupHeaderOnlyTab_(ss, 'Research Evidence', [
    'Evidence ID', 'Campaign ID', 'Entity Name', 'Entity Type',
    'Search Query Used', 'Grounding Evidence URL', 'Extracted Snippet / Signal',
    'Verification Score', 'Date Captured'
  ]);
  const evSheet = ss.getSheetByName('Research Evidence');
  if (evSheet) {
    evSheet.getRange('I2:I2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }

  // 13. Setup Agent Settings Tab with Local Defaults + Per-Client Blocks & Active Filter
  setupAgentSettingsTabDropdowns(ss);

  // 14. Ensure & Repair Execution Logs (6 Canonical Headers A:F)
  setupExecutionLogsTab_(ss);

  // 15. Setup Email Performance & Deliverability Module Tabs (EmailEvents & Email Deliverability)
  if (typeof setupEmailEventsTab_ === 'function') {
    setupEmailEventsTab_(ss);
  }
  if (typeof setupEmailDeliverabilityDashboardTab_ === 'function') {
    setupEmailDeliverabilityDashboardTab_(ss);
  }

  // 16. Add concise documentation notes on key workflow & status headers
  applyWorkflowHeaderNotes_(ss);

  // Refresh live Dashboard metadata & formulas if an active campaign exists
  const dashSheet = ss.getSheetByName('Dashboard');
  const activeIdInB2 = dashSheet ? String(dashSheet.getRange('B2').getValue() || '').trim() : '';
  if (activeIdInB2 && activeIdInB2 !== 'No Active Campaign' && activeIdInB2 !== 'Select Campaign' &&
      typeof updateDashboardForActiveCampaign === 'function') {
    try {
      updateDashboardForActiveCampaign(activeIdInB2);
    } catch (dashErr) {
      Logger.log('Dashboard refresh notice during setup: ' + dashErr.message);
    }
  }

  SpreadsheetApp.flush();
  safeSetupToast_(ss, 'All tabs formatted (live Dashboard COUNTIFS, trailing metadata/provenance cols, ISO dates, header notes & Execution Logs A:F), and dropdowns applied!', '✅ Setup Complete', 10);
  Logger.log('>>> ALL TABS & DROPDOWNS CONFIGURED SUCCESSFULLY <<<');
}

/**
 * Fast-path delegation wrapper called by PersonaMapper (Agent 2).
 * If all 5 required sheets exist with headers, returns immediately in ~5ms.
 * Only triggers full formatting if a required tab is missing.
 */
function ensurePersonaMapperSheets_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const intel = spreadsheet.getSheetByName('Company Intelligence');
  const leads = spreadsheet.getSheetByName('Persona Leads');
  const settings = spreadsheet.getSheetByName('Persona Mapper Settings');
  const queue = spreadsheet.getSheetByName('Prospect Review Queue');
  const compDb = spreadsheet.getSheetByName('Company Database');

  // Fast-path: Skip heavy re-formatting if all tabs already exist and have headers
  if (intel && intel.getLastRow() > 0 &&
      leads && leads.getLastRow() > 0 &&
      settings && settings.getLastRow() > 0 &&
      queue && queue.getLastRow() > 0 &&
      compDb && compDb.getLastRow() > 0) {
    return;
  }

  // Legacy tab migration
  const legacy = spreadsheet.getSheetByName('Email Review Queue');
  if (!queue && legacy) {
    legacy.setName('Prospect Review Queue');
  }

  setupCompanyIntelligenceTabDropdowns(spreadsheet);
  setupPersonaLeadsTabDropdowns(spreadsheet);
  setupPersonaMapperSettingsTabDropdowns_(spreadsheet);
  setupReviewQueueTabDropdowns(spreadsheet);
  setupCompanyDatabaseTab_(spreadsheet);
  setupHeaderOnlyTab_(spreadsheet, 'Research Evidence', [
    'Evidence ID', 'Campaign ID', 'Entity Name', 'Entity Type',
    'Search Query Used', 'Grounding Evidence URL', 'Extracted Snippet / Signal',
    'Verification Score', 'Date Captured'
  ]);
  const evSheet = spreadsheet.getSheetByName('Research Evidence');
  if (evSheet && evSheet.getLastRow() <= 1) {
    evSheet.getRange('I2:I2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  setupExecutionLogsTab_(spreadsheet);
}

/**
 * Global helper called by Execution Logs appenders across modules.
 * Ensures Tab 14 is present and formatted to its canonical 6-column (A:F) layout.
 */
function ensureCanonicalExecutionLogsSheet_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return null;
  setupExecutionLogsTab_(spreadsheet);
  return spreadsheet.getSheetByName('Execution Logs');
}

/**
 * Helper: Appends any missing trailing headers without shifting existing columns.
 */
function ensureTrailingHeaders_(sheet, allHeaders) {
  if (!sheet || !Array.isArray(allHeaders) || allHeaders.length === 0) return;

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    if (sheet.getMaxColumns() < allHeaders.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), allHeaders.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, allHeaders.length).setValues([allHeaders]);
    return;
  }

  const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const missing = allHeaders.filter(function(h) {
    return existingHeaders.indexOf(h) < 0;
  });

  if (missing.length > 0) {
    const startCol = sheet.getLastColumn() + 1;
    if (sheet.getMaxColumns() < startCol + missing.length - 1) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), (startCol + missing.length - 1) - sheet.getMaxColumns());
    }
    sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
  }
}

/**
 * Helper: Identifies local/agency brand ("Growth Target") safely inside SheetSetup.
 */
function isSetupLocalBrand_(clientName) {
  const clean = String(clientName || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  return !clean || clean === 'GROWTHTARGET' || clean === 'LOCAL' || clean === 'AGENCY' || clean === 'DEFAULT';
}

/**
 * Helper: Builds canonical Script Property prefix e.g. "eValuater" -> "CLIENT_EVALUATER_".
 */
function normalizeSetupClientPrefix_(clientName) {
  const clean = String(clientName || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return clean ? ('CLIENT_' + clean + '_') : '';
}

/**
 * Reads active Client / Account names from Tab 15 ("Lists & Settings").
 * Never resurrects a client explicitly marked Inactive in Lists & Settings.
 */
function getRegisteredClientsFromSettings_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  const clients = [];
  const seen = {};
  let hasAnyClientRow = false;

  if (spreadsheet) {
    const sheet = spreadsheet.getSheetByName('Lists & Settings');
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const listName = String(data[i][0] || '').trim().toLowerCase();
        const val = String(data[i][1] || '').trim();
        const status = String(data[i][2] || '').trim().toLowerCase();
        const isActive = (status === 'active' || status === 'true' || status === '');

        if (val && (listName === 'client - account' || listName === 'client / owner' || listName === 'client')) {
          hasAnyClientRow = true;
          if (isActive) {
            const norm = val.toLowerCase();
            if (!seen[norm]) {
              clients.push(val);
              seen[norm] = true;
            }
          }
        }
      }
    }
  }

  if (clients.length === 0) {
    return ['Growth Target'];
  }
  return clients;
}

/**
 * Returns Client - Account names explicitly marked Inactive in Tab 15 ("Lists & Settings").
 */
function getInactiveClientsFromSettings_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  const inactive = [];
  const activeSet = {};
  const seenInactive = {};

  if (spreadsheet) {
    const sheet = spreadsheet.getSheetByName('Lists & Settings');
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const listName = String(data[i][0] || '').trim().toLowerCase();
        const val = String(data[i][1] || '').trim();
        const status = String(data[i][2] || '').trim().toLowerCase();

        if (!val || !(listName === 'client - account' || listName === 'client / owner' || listName === 'client')) {
          continue;
        }
        const isActive = (status === 'active' || status === 'true' || status === '');
        if (isActive) {
          activeSet[val.toLowerCase()] = true;
        } else if (!seenInactive[val.toLowerCase()]) {
          inactive.push(val);
          seenInactive[val.toLowerCase()] = true;
        }
      }
    }
  }

  return inactive.filter(function(name) {
    return !activeSet[name.toLowerCase()];
  });
}

/**
 * Organizes Tab 15 ("Lists & Settings") cleanly across all 6 columns (A:F) so all
 * "Client - Account" rows stay pinned at the top (Growth Target first, then Active
 * clients A-Z, then Inactive clients A-Z), followed by Whitelist and Suppression rules.
 * Preserves Client Scope (D), Reason / Source (E), and Date Added (F).
 */
function sortListsAndSettingsTab_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = spreadsheet.getSheetByName('Lists & Settings');
  if (!sheet || sheet.getLastRow() <= 1) return;

  const colCount = Math.max(6, sheet.getLastColumn());
  const readCols = Math.min(colCount, 6);
  const lastRow = sheet.getLastRow();
  const rawRows = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();

  const cleanRows = [];
  const seenByKey = {};

  for (let i = 0; i < rawRows.length; i++) {
    const listName = String(rawRows[i][0] || '').trim();
    const val = String(rawRows[i][1] || '').trim();
    const status = String(rawRows[i][2] || '').trim();
    const clientScope = readCols >= 4 ? String(rawRows[i][3] || '').trim() : '';
    const reason = readCols >= 5 ? String(rawRows[i][4] || '').trim() : '';
    const dateAdded = readCols >= 6 ? rawRows[i][5] : '';

    if (!listName && !val && !status) continue;

    const lLow = listName.toLowerCase();
    const isClientRow = (lLow === 'client - account' || lLow === 'client / owner' || lLow === 'client');
    const normScope = isClientRow ? '' : (clientScope ? clientScope.toLowerCase() : 'global');

    if (listName && val) {
      const pairKey = lLow + '||' + val.toLowerCase() + '||' + normScope;
      if (seenByKey[pairKey] !== undefined) {
        const idx = seenByKey[pairKey];
        if (!cleanRows[idx][4] && reason) cleanRows[idx][4] = reason;
        if (!cleanRows[idx][5] && dateAdded) cleanRows[idx][5] = dateAdded;
        continue;
      }
      seenByKey[pairKey] = cleanRows.length;
    }

    cleanRows.push([
      listName,
      val,
      status,
      isClientRow ? '' : (clientScope || 'Global'),
      reason,
      dateAdded
    ]);
  }

  function getCategoryRank(listName) {
    const l = String(listName || '').trim().toLowerCase();
    if (l === 'client - account' || l === 'client / owner' || l === 'client') return 0;
    if (l.indexOf('whitelist') >= 0) return 1;
    if (l.indexOf('suppression') >= 0 || l.indexOf('blacklist') >= 0 || l.indexOf('opt-out') >= 0 || l.indexOf('competitor') >= 0) return 2;
    return 3;
  }

  function isRowActive(status) {
    const s = String(status || '').trim().toLowerCase();
    return (s === 'active' || s === 'true' || s === '');
  }

  cleanRows.sort(function(a, b) {
    const rankA = getCategoryRank(a[0]);
    const rankB = getCategoryRank(b[0]);
    if (rankA !== rankB) return rankA - rankB;

    if (rankA === 0) {
      const actA = isRowActive(a[2]) ? 0 : 1;
      const actB = isRowActive(b[2]) ? 0 : 1;
      if (actA !== actB) return actA - actB;

      const localA = isSetupLocalBrand_(a[1]) ? 0 : 1;
      const localB = isSetupLocalBrand_(b[1]) ? 0 : 1;
      if (localA !== localB) return localA - localB;

      return String(a[1] || '').toLowerCase().localeCompare(String(b[1] || '').toLowerCase());
    }

    const typeCmp = String(a[0] || '').toLowerCase().localeCompare(String(b[0] || '').toLowerCase());
    if (typeCmp !== 0) return typeCmp;

    const actA = isRowActive(a[2]) ? 0 : 1;
    const actB = isRowActive(b[2]) ? 0 : 1;
    if (actA !== actB) return actA - actB;

    return String(a[1] || '').toLowerCase().localeCompare(String(b[1] || '').toLowerCase());
  });

  const clearCount = Math.max(lastRow - 1, cleanRows.length);
  if (clearCount > 0) {
    sheet.getRange(2, 1, clearCount, 6).clearContent();
  }
  if (cleanRows.length > 0) {
    sheet.getRange(2, 1, cleanRows.length, 6).setValues(cleanRows);
    sheet.getRange(2, 6, cleanRows.length, 1).setNumberFormat('yyyy-mm-dd');
  }
  SpreadsheetApp.flush();
}

/**
 * Builds the combined Campaigns Col C client list: Active clients first,
 * followed by Inactive clients (so historical archived campaigns never show red errors).
 */
function getAllClientsForCampaignsDropdown_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  const activeClients = getRegisteredClientsFromSettings_(spreadsheet);
  const inactiveClients = getInactiveClientsFromSettings_(spreadsheet);
  const combined = [];
  const seen = {};

  activeClients.concat(inactiveClients).forEach(function(name) {
    const clean = String(name || '').trim();
    if (!clean) return;
    const low = clean.toLowerCase();
    if (!seen[low]) {
      seen[low] = true;
      combined.push(clean);
    }
  });

  return combined.length > 0 ? combined : ['Growth Target'];
}

/**
 * Refreshes the Client / Owner dropdown validation rules on "Campaign Configuration" (Row 4),
 * "Campaigns" (Col C), "Lists & Settings" (Col D Client Scope), and "Email Deliverability"
 * (Filter B3/D3). Clears split rules before re-applying unified ranges.
 */
function refreshClientDropdownValidations_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return [];

  const clientList = getRegisteredClientsFromSettings_(spreadsheet);
  const campaignsClientList = getAllClientsForCampaignsDropdown_(spreadsheet);

  const cfgSheet = spreadsheet.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const keys = cfgSheet.getRange(2, 1, cfgSheet.getLastRow() - 1, 1).getValues();
    for (let r = 0; r < keys.length; r++) {
      const key = String(keys[r][0] || '').trim().toUpperCase();
      if (key === 'DEPARTMENT') {
        const deptCell = cfgSheet.getRange(r + 2, 2);
        deptCell.clearDataValidations();
        applyDropdownToRange(deptCell, clientList, false);
        break;
      }
    }
  }

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (campSheet) {
    const campClientRange = campSheet.getRange('C2:C500');
    campClientRange.clearDataValidations();
    applyDropdownToRange(campClientRange, campaignsClientList, false);
  }

  const listsSheet = spreadsheet.getSheetByName('Lists & Settings');
  if (listsSheet && listsSheet.getLastColumn() >= 4) {
    const listsScopeRange = listsSheet.getRange('D2:D500');
    listsScopeRange.clearDataValidations();
    applyDropdownToRange(listsScopeRange, ['Global'].concat(clientList), true);
  }

  if (typeof refreshDeliverabilityFilterDropdowns_ === 'function') {
    refreshDeliverabilityFilterDropdowns_(spreadsheet);
  }

  SpreadsheetApp.flush();
  return clientList;
}

/**
 * Safely migrates legacy internal department strings (e.g. "ESG Advisory", "Procurement")
 * to "Growth Target" (for production/CMP-005) or "Pilot Acme" (for PILOT- campaigns).
 */
function migrateLegacyClientNames_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const legacySet = {
    'esg advisory': true,
    'procurement': true,
    'enterprise sales': true,
    'cybersecurity & it': true,
    'operations & compliance': true,
    'enterprise saas / it': true,
    'fintech & banking': true,
    'hr & talent ops': true,
    'marketing': true,
    'executive leadership': true
  };

  function mapLegacyClient(campaignId, currentVal) {
    const clean = String(currentVal || '').trim();
    if (!clean || legacySet[clean.toLowerCase()]) {
      return 'Growth Target';
    }
    return clean;
  }

  const cfgSheet = spreadsheet.getSheetByName('Campaign Configuration');
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const cfgData = cfgSheet.getDataRange().getValues();
    let cfgCampId = '';
    let deptRow = -1;
    let deptVal = '';
    for (let r = 1; r < cfgData.length; r++) {
      const k = String(cfgData[r][0] || '').trim().toUpperCase();
      if (k === 'CAMPAIGN_ID') cfgCampId = String(cfgData[r][1] || '').trim();
      if (k === 'DEPARTMENT') {
        deptRow = r + 1;
        deptVal = String(cfgData[r][1] || '').trim();
      }
    }
    if (deptRow > 1 && legacySet[deptVal.toLowerCase()]) {
      const targetCell = cfgSheet.getRange(deptRow, 2);
      targetCell.clearDataValidations();
      targetCell.setValue(mapLegacyClient(cfgCampId, deptVal));
    }
  }

  const campSheet = spreadsheet.getSheetByName('Campaigns');
  if (campSheet && campSheet.getLastRow() > 1) {
    const lastR = campSheet.getLastRow();
    const lastC = campSheet.getLastColumn();
    const cData = campSheet.getRange(2, 1, lastR - 1, lastC).getValues();
    const headers = campSheet.getRange(1, 1, 1, lastC).getValues()[0].map(function(h) {
      return String(h || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    });
    const jsonCol = headers.indexOf('CAMPAIGNCONFIGJSON');

    for (let r = 0; r < cData.length; r++) {
      const cid = String(cData[r][0] || '').trim();
      const dept = String(cData[r][2] || '').trim();
      if (cid && legacySet[dept.toLowerCase()]) {
        const mapped = mapLegacyClient(cid, dept);
        const cCell = campSheet.getRange(r + 2, 3);
        cCell.clearDataValidations();
        cCell.setValue(mapped);
        if (jsonCol >= 0 && cData[r][jsonCol]) {
          try {
            const parsed = JSON.parse(cData[r][jsonCol]);
            if (parsed && typeof parsed === 'object') {
              parsed.department = mapped;
              campSheet.getRange(r + 2, jsonCol + 1).setValue(JSON.stringify(parsed));
            }
          } catch (e) {}
        }
      }
    }
  }

  const dashSheet = spreadsheet.getSheetByName('Dashboard');
  if (dashSheet && dashSheet.getLastRow() >= 6) {
    const activeId = String(dashSheet.getRange('B2').getValue() || '').trim();
    const b6 = String(dashSheet.getRange('B6').getValue() || '').trim();
    if (legacySet[b6.toLowerCase()]) {
      dashSheet.getRange('B6').clearDataValidations();
      dashSheet.getRange('B6').setValue(mapLegacyClient(activeId, b6));
    }
    const lastDashRow = dashSheet.getLastRow();
    const dashCols = dashSheet.getRange(1, 1, lastDashRow, 2).getValues();
    let rollupDataStart = -1;
    for (let r = 13; r < dashCols.length; r++) {
      if (String(dashCols[r][0] || '').trim() === 'Campaign ID' &&
          String(dashCols[r][1] || '').trim() === 'Campaign Name') {
        rollupDataStart = r + 2;
        break;
      }
    }
    if (rollupDataStart > 0 && lastDashRow >= rollupDataStart) {
      for (let r = rollupDataStart; r <= lastDashRow; r++) {
        const rId = String(dashSheet.getRange(r, 1).getValue() || '').trim();
        const rDept = String(dashSheet.getRange(r, 3).getValue() || '').trim();
        if (rId && legacySet[rDept.toLowerCase()]) {
          dashSheet.getRange(r, 3).clearDataValidations();
          dashSheet.getRange(r, 3).setValue(mapLegacyClient(rId, rDept));
        }
      }
    }
  }
}

/**
 * Applies live COUNTIFS & IF formulas to Dashboard KPI rows (Companies Discovered & Qualified,
 * Persona Leads Identified, Outreach Drafts Created, Suppressed / Blocked Records,
 * Email Dispatch Channel count) and Rollup rows (Companies Found, Outreach Drafts Created).
 */
function applyDashboardLiveFormulas_(dashSheet) {
  if (!dashSheet || dashSheet.getLastRow() < 4) return;

  const lastR = dashSheet.getLastRow();
  let rollupAnchor = -1;
  let rollupHeaderRow = -1;
  const colAB = dashSheet.getRange(1, 1, Math.max(lastR, 20), 2).getValues();

  for (let r = 13; r < colAB.length; r++) {
    const a = String(colAB[r][0] || '').trim();
    const b = String(colAB[r][1] || '').trim();
    if (a === 'Campaign Performance Rollup' && rollupAnchor < 0) {
      rollupAnchor = r + 1;
    } else if (a === 'Campaign ID' && b === 'Campaign Name') {
      rollupHeaderRow = r + 1;
      break;
    }
  }

  const kpiEndRow = rollupAnchor > 4
    ? (rollupAnchor - 1)
    : (rollupHeaderRow > 4 ? (rollupHeaderRow - 1) : Math.min(lastR, 18));

  let outreachRowNum = -1;
  let dispatchRowNum = -1;

  if (kpiEndRow >= 4) {
    const labels = dashSheet.getRange(4, 1, kpiEndRow - 3, 1).getValues();
    for (let i = 0; i < labels.length; i++) {
      const rowNum = 4 + i;
      const norm = String(labels[i][0] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');

      if (norm.indexOf('DISCOVERED') >= 0 && (norm.indexOf('COMPAN') >= 0 || norm.indexOf('QUALIF') >= 0)) {
        const bCell = dashSheet.getRange(rowNum, 2);
        bCell.setNumberFormat('0');
        bCell.setFormula('=IF($B$2="",0,COUNTIFS(\'Company Database\'!$J:$J,$B$2,\'Company Database\'!$I:$I,"Qualified"))');
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Discovery Complete","Pending Discovery")');
      } else if (norm.indexOf('PERSONALEADS') >= 0 || norm.indexOf('IDENTIFIEDLEAD') >= 0) {
        const bCell = dashSheet.getRange(rowNum, 2);
        bCell.setNumberFormat('0');
        bCell.setFormula('=IF($B$2="",0,COUNTIFS(\'Persona Leads\'!$A:$A,$B$2))');
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Mapping Complete","Pending Mapping")');
      } else if (norm.indexOf('GMAILOUTREACH') >= 0 || norm.indexOf('OUTREACHDRAFTS') >= 0 || norm.indexOf('DRAFTSCREATED') >= 0) {
        outreachRowNum = rowNum;
        const bCell = dashSheet.getRange(rowNum, 2);
        bCell.setNumberFormat('0');
        bCell.setFormula(
          '=IF($B$2="",0,' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Draft Created")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Draft Created in Gmail")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Sent")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$Y:$Y,"Pushed to Sequencer"))'
        );
        dashSheet.getRange(rowNum, 3).setFormula('=IF(B' + rowNum + '>0,"Outreach Ready","No Drafts Yet")');
      } else if (norm.indexOf('SUPPRESSED') >= 0 || norm.indexOf('BLOCKED') >= 0) {
        const bCell = dashSheet.getRange(rowNum, 2);
        bCell.setNumberFormat('0');
        bCell.setFormula(
          '=IF($B$2="",0,' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$V:$V,"*Rejected*")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$V:$V,"*Suppression*",\'Prospect Review Queue\'!$V:$V,"<>*Rejected*")+' +
          'COUNTIFS(\'Prospect Review Queue\'!$A:$A,$B$2,\'Prospect Review Queue\'!$AP:$AP,"Failed*",\'Prospect Review Queue\'!$V:$V,"<>*Rejected*",\'Prospect Review Queue\'!$V:$V,"<>*Suppression*"))'
        );
      } else if (norm.indexOf('EMAILDISPATCH') >= 0 || norm.indexOf('DISPATCHCHANNEL') >= 0) {
        dispatchRowNum = rowNum;
      }
    }

    if (dispatchRowNum > 0 && outreachRowNum > 0) {
      const cCell = dashSheet.getRange(dispatchRowNum, 3);
      cCell.setNumberFormat('0');
      cCell.setFormula('=B' + outreachRowNum);
    }

    dashSheet.getRange(4, 4, kpiEndRow - 3, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }

  if (rollupHeaderRow > 0 && lastR > rollupHeaderRow) {
    for (let r = rollupHeaderRow + 1; r <= lastR; r++) {
      const campVal = String(dashSheet.getRange(r, 1).getValue() || '').trim();
      if (!campVal) continue;
      const eCell = dashSheet.getRange(r, 5);
      const fCell = dashSheet.getRange(r, 6);
      eCell.setNumberFormat('0');
      fCell.setNumberFormat('0');
      eCell.setFormula('=IF(A' + r + '="",0,COUNTIFS(\'Company Database\'!$J:$J,A' + r + '))');
      fCell.setFormula(
        '=IF(A' + r + '="",0,' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Draft Created")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Draft Created in Gmail")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Sent")+' +
        'COUNTIFS(\'Prospect Review Queue\'!$A:$A,A' + r + ',\'Prospect Review Queue\'!$Y:$Y,"Pushed to Sequencer"))'
      );
      dashSheet.getRange(r, 7).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    }
  }
}

/**
 * Non-destructively updates & repairs Dashboard KPI/Rollup layout:
 * - Removes any active filter safely before cleaning accidental blank KPI rows (e.g. Rows 5-8)
 * - Never mistakes KPI Row 5 ("Campaign ID") for the Rollup header ("Campaign ID" | "Campaign Name")
 * - Ensures Row 14 = "Email Verifier Configured", Row 15 = "Search API Configured",
 *   Row 16 = "B2B Contact DB Configured", Row 17 = "Campaign Performance Rollup", Row 18 = Rollup Header
 * - Enforces live COUNTIFS formulas and ISO timestamps.
 */
function syncDashboardStandardLabels_(sheet) {
  if (!sheet || sheet.getLastRow() < 4) return;
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  const existingFilter = sheet.getFilter();
  if (existingFilter) {
    try { existingFilter.remove(); } catch (e) {}
  }

  function findRollupAnchorRow() {
    const lastR = Math.max(sheet.getLastRow(), 25);
    const colsAB = sheet.getRange(1, 1, lastR, 2).getValues();
    for (let r = 0; r < colsAB.length; r++) {
      const a = String(colsAB[r][0] || '').trim();
      const b = String(colsAB[r][1] || '').trim();
      if (a === 'Campaign Performance Rollup') {
        return r + 1;
      }
      if (a === 'Campaign ID' && b === 'Campaign Name') {
        return r + 1;
      }
    }
    return -1;
  }

  let rollupAnchor = findRollupAnchorRow();
  if (rollupAnchor > 5) {
    for (let r = rollupAnchor - 1; r >= 5; r--) {
      const rowVals = sheet.getRange(r, 1, 1, 4).getValues()[0];
      const isBlankRow = rowVals.every(function(cell) {
        return String(cell === null || cell === undefined ? '' : cell).trim() === '';
      });
      if (isBlankRow) {
        sheet.deleteRow(r);
      }
    }
  }

  rollupAnchor = findRollupAnchorRow();
  const kpiEndRow = rollupAnchor > 4 ? (rollupAnchor - 1) : Math.min(sheet.getLastRow(), 20);
  let hasVerifierRow = false;
  let hasSearchRow = false;
  let hasB2bRow = false;

  if (kpiEndRow >= 4) {
    const kpiLabels = sheet.getRange(4, 1, kpiEndRow - 3, 1).getValues();
    for (let i = 0; i < kpiLabels.length; i++) {
      const rowNum = 4 + i;
      const rawLabel = String(kpiLabels[i][0] || '').trim();
      const normLabel = rawLabel.toUpperCase().replace(/[^A-Z0-9]/g, '');

      if (rawLabel === 'Gmail Outreach Drafts Created' || normLabel === 'GMAILOUTREACHDRAFTSCREATED') {
        sheet.getRange(rowNum, 1).setValue('Outreach Drafts Created');
        const currStatus = String(sheet.getRange(rowNum, 3).getValue() || '').trim();
        if (currStatus === 'Ready in Gmail Drafts') {
          sheet.getRange(rowNum, 3).setValue('Outreach Ready');
        }
      }
      if (normLabel.indexOf('EMAILVERIFIER') >= 0 || normLabel.indexOf('VERIFIERCONFIGURED') >= 0) {
        hasVerifierRow = true;
      }
      if (normLabel === 'SERPERSEARCHCONFIGURED' || normLabel === 'SEARCHAPICONFIGURED') {
        if (rawLabel !== 'Search API Configured') {
          sheet.getRange(rowNum, 1).setValue('Search API Configured');
        }
        hasSearchRow = true;
      }
      if (normLabel.indexOf('B2BCONTACTDB') >= 0 || normLabel.indexOf('B2BDATABASE') >= 0) {
        hasB2bRow = true;
      }
    }
  }

  function appendKpiBeforeRollup(label, defaultVal, defaultStatus) {
    const anchor = findRollupAnchorRow();
    let targetRow;
    if (anchor > 4) {
      sheet.insertRowBefore(anchor);
      targetRow = anchor;
    } else {
      targetRow = Math.max(4, sheet.getLastRow() + 1);
    }
    const formatSrcRow = Math.max(4, targetRow - 1);
    sheet.getRange(formatSrcRow, 1, 1, 4).copyTo(
      sheet.getRange(targetRow, 1, 1, 4),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
    sheet.getRange(targetRow, 1, 1, 4).setValues([[label, defaultVal, defaultStatus, now]]);
  }

  if (!hasVerifierRow) {
    appendKpiBeforeRollup('Email Verifier Configured', 'ZeroBounce', 'Standby');
  }
  if (!hasSearchRow) {
    appendKpiBeforeRollup('Search API Configured', 'None (AI Grounding Only)', 'AI Grounding Active');
  }
  if (!hasB2bRow) {
    appendKpiBeforeRollup('B2B Contact DB Configured', 'None', 'Optional');
  }

  const finalLastR = sheet.getLastRow();
  if (finalLastR >= 16) {
    const colsAB = sheet.getRange(1, 1, finalLastR, 2).getValues();
    for (let r = 13; r < colsAB.length; r++) {
      if (String(colsAB[r][0] || '').trim() === 'Campaign ID' &&
          String(colsAB[r][1] || '').trim() === 'Campaign Name') {
        const hdrRow = r + 1;
        const fVal = String(sheet.getRange(hdrRow, 6).getValue() || '').trim();
        if (fVal === 'Gmail Drafts') {
          sheet.getRange(hdrRow, 6).setValue('Outreach Drafts Created');
        }
        break;
      }
    }
  }

  applyDashboardLiveFormulas_(sheet);
}

function setupDashboardTabIfEmpty_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = getOrCreateSheet(spreadsheet, 'Dashboard');
  if (sheet.getLastRow() > 0) {
    syncDashboardStandardLabels_(sheet);
    return;
  }

  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  sheet.getRange('A1').setValue('🎯 AI PROSPECTING STUDIO – MASTER DASHBOARD');
  sheet.getRange('B1').setValue('Campaign');
  sheet.getRange('C1').setValue('No Active Campaign');
  sheet.getRange('D1').setValue('Standby');
  sheet.getRange('A1:D1').setBackground('#2d5945').setFontColor('#ffffff').setFontWeight('bold');
  sheet.getRange('B2').setValue('');
  sheet.getRange('A3:D3').setValues([['Metric KPI', 'Current Value', 'Operational Status', 'Last Updated']])
    .setFontWeight('bold').setBackground('#202124').setFontColor('#ffffff');

  const kpis = [
    ['Active Campaign Name', 'None (Standby)', 'Standby', now],
    ['Campaign ID', 'None', 'Standby', now],
    ['Operating Department', 'None', 'Standby', now],
    ['Company Discovery Limit', '0 Companies', 'Standby', now],
    ['Companies Discovered & Qualified', 0, 'Standby', now],
    ['Persona Leads Identified', 0, 'Standby', now],
    ['Outreach Drafts Created', 0, 'Standby', now],
    ['Suppressed / Blocked Records', 0, 'Standby', now],
    ['Email Dispatch Channel', 'Workspace Gmail (Drafts Only)', 0, now],
    ['Primary AI Model Configured', 'Gemini gemini-3.8-flash + Search Grounding', 'Connected', now],
    ['Email Verifier Configured', 'ZeroBounce', 'Standby', now],
    ['Search API Configured', 'None (AI Grounding Only)', 'AI Grounding Active', now],
    ['B2B Contact DB Configured', 'None', 'Optional', now]
  ];
  sheet.getRange(4, 1, kpis.length, 4).setValues(kpis);
  sheet.getRange('A17').setValue('Campaign Performance Rollup').setFontWeight('bold').setFontSize(12);
  sheet.getRange(18, 1, 1, 7)
    .setValues([['Campaign ID', 'Campaign Name', 'Department', 'Status', 'Companies Found', 'Outreach Drafts Created', 'Last Run']])
    .setFontWeight('bold').setBackground('#dadce0').setFontColor('#202124');

  applyDashboardLiveFormulas_(sheet);
}

function setupHeaderOnlyTab_(ss, name, headers) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;
  const sheet = getOrCreateSheet(spreadsheet, name);
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  styleHeaderRow(sheet);
}

/**
 * Configures "Company Database" (10 Base Cols A:J + Trailing Col K "Persona Mapping Status").
 */
function setupCompanyDatabaseTab_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = [
    'Company ID', 'Company Name', 'Domain', 'Country', 'Industry',
    'Employee Size', 'Discovery Method', 'Discovery Date', 'Status', 'Campaign ID',
    'Persona Mapping Status'
  ];
  const sheet = getOrCreateSheet(spreadsheet, 'Company Database');
  ensureTrailingHeaders_(sheet, headers);
  styleHeaderRow(sheet);

  sheet.getRange('H2:H').setNumberFormat('yyyy-mm-dd');
  sheet.setColumnWidth(11, 210);
}

/**
 * Configures "Persona Mapper Settings" (Clean 30 Cols A:AD without retired ESG checkboxes/weights)
 * and migrates existing sheets safely by header name.
 */
function setupPersonaMapperSettingsTabDropdowns_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = [
    'Campaign ID','Campaign Name','Persona Mapper Enabled','AI Provider','AI Model','Persona Titles',
    'Search Keywords','Campaign Focus','Evidence Period Months','Research Depth','Weight Business Need Fit',
    'Weight ICP Fit','Minimum Company Opportunity Score','Minimum Persona Confidence',
    'Minimum Email Priority Score','Human Approval Required','Auto Send Enabled','Email Priority Weight Company Score',
    'Email Priority Weight Persona Fit','Email Priority Weight Buying Signal','Notes','Max Companies Per Run',
    'Email Verification Provider','Email Verification Endpoint','Email Sender Provider','Email Sender Endpoint',
    'Search Provider','B2B DB Provider','Sender Email','Personas Per Company'
  ];

  const retiredNormHeaders = {
    'INCLUDEESGOBLIGATIONS': true,
    'INCLUDEESGREPORTINGOBLIGATIONS': true,
    'INCLUDEESGREPORTINGMATURITY': true,
    'INCLUDESUPPLYCHAINCOMPLEXITY': true,
    'INCLUDESCOPE3EXPOSURE': true,
    'INCLUDESUSTAINABILITYDATACHALLENGES': true,
    'INCLUDEDIGITALTRANSFORMATION': true,
    'INCLUDEESGGOVERNANCE': true,
    'INCLUDEBUSINESSTRIGGERS': true,
    'INCLUDEEVALUATERSOLUTIONFIT': true,
    'WEIGHTESGREPORTINGRELEVANCE': true,
    'WEIGHTSUPPLYCHAINCOMPLEXITY': true,
    'WEIGHTSUSTAINABILITYDATANEEDS': true,
    'WEIGHTDIGITALTRANSFORMATIONRELEVANCE': true,
    'WEIGHTBUSINESSTRIGGERS': true,
    'WEIGHTEVALUATERSOLUTIONFIT': true
  };

  const sheet = getOrCreateSheet(spreadsheet, 'Persona Mapper Settings');

  const existingFilter = sheet.getFilter();
  let hadFilter = false;
  let savedCol1Criteria = null;
  if (existingFilter) {
    hadFilter = true;
    try { savedCol1Criteria = existingFilter.getColumnFilterCriteria(1); } catch (e) {}
    try { existingFilter.remove(); } catch (e) {}
  }

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    if (sheet.getMaxColumns() < headers.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    if (sheet.getMaxRows() > 1 && sheet.getLastColumn() > 0) {
      sheet.getRange(2, 1, sheet.getMaxRows() - 1, sheet.getLastColumn()).clearDataValidations();
    }

    const currHdrs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    for (let c = currHdrs.length - 1; c >= 0; c--) {
      const normH = String(currHdrs[c] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (retiredNormHeaders[normH]) {
        sheet.deleteColumn(c + 1);
      }
    }

    const postDeleteLastRow = sheet.getLastRow();
    let curHdrsAfter = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim();
    });

    if (curHdrsAfter.indexOf('Weight Business Need Fit') < 0) {
      const rdIdx = curHdrsAfter.indexOf('Research Depth');
      const insertAfterCol = rdIdx >= 0 ? (rdIdx + 1) : Math.min(10, sheet.getLastColumn());
      sheet.insertColumnAfter(insertAfterCol);
      const newCol = insertAfterCol + 1;
      sheet.getRange(1, newCol).setValue('Weight Business Need Fit');
      if (postDeleteLastRow > 1) {
        const ids = sheet.getRange(2, 1, postDeleteLastRow - 1, 1).getValues();
        const defaults = ids.map(function(r) { return [String(r[0] || '').trim() ? 60 : '']; });
        sheet.getRange(2, newCol, postDeleteLastRow - 1, 1).setValues(defaults);
      }
      curHdrsAfter = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
        return String(h || '').trim();
      });
    }

    if (curHdrsAfter.indexOf('Weight ICP Fit') < 0) {
      const bnIdx = curHdrsAfter.indexOf('Weight Business Need Fit');
      const insertAfterCol = bnIdx >= 0 ? (bnIdx + 1) : Math.min(11, sheet.getLastColumn());
      sheet.insertColumnAfter(insertAfterCol);
      const newCol = insertAfterCol + 1;
      sheet.getRange(1, newCol).setValue('Weight ICP Fit');
      if (postDeleteLastRow > 1) {
        const ids = sheet.getRange(2, 1, postDeleteLastRow - 1, 1).getValues();
        const defaults = ids.map(function(r) { return [String(r[0] || '').trim() ? 40 : '']; });
        sheet.getRange(2, newCol, postDeleteLastRow - 1, 1).setValues(defaults);
      }
    }

    ensureTrailingHeaders_(sheet, headers);
  }

  styleHeaderRow(sheet);

  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  [
    'Evidence Period Months',
    'Weight Business Need Fit',
    'Weight ICP Fit',
    'Minimum Company Opportunity Score',
    'Minimum Persona Confidence',
    'Minimum Email Priority Score',
    'Max Companies Per Run'
  ].forEach(function(numHeader) {
    const colNum = finalHeaders.indexOf(numHeader) + 1;
    if (colNum > 0) {
      const colLetter = colIndexToA1Letter_(colNum);
      sheet.getRange(colLetter + '2:' + colLetter + '500').setNumberFormat('0');
    }
  });

  const searchCol = finalHeaders.indexOf('Search Provider') + 1;
  const b2bCol = finalHeaders.indexOf('B2B DB Provider') + 1;
  const perCoCol = finalHeaders.indexOf('Personas Per Company') + 1;

  if (searchCol > 0) {
    applyDropdownToRange(sheet.getRange(2, searchCol, 499, 1), [
      'None (AI Grounding Only)',
      'Serper.dev (Google Search)',
      'SearchAPI.io (Google Search)',
      'SerpApi (Google Search)',
      'Custom HTTPS'
    ], true);
    sheet.setColumnWidth(searchCol, 210);
  }
  if (b2bCol > 0) {
    applyDropdownToRange(sheet.getRange(2, b2bCol, 499, 1), [
      'None',
      'Apollo.io',
      'Hunter.io',
      'People Data Labs',
      'Auto Waterfall (Apollo -> Hunter -> PDL)',
      'Custom HTTPS'
    ], true);
    sheet.setColumnWidth(b2bCol, 240);
  }
  if (perCoCol > 0) {
    sheet.getRange(2, perCoCol, 499, 1).setNumberFormat('0');
    applyDropdownToRange(sheet.getRange(2, perCoCol, 499, 1), ['1', '2', '3', '4', '5'], true);
    sheet.setColumnWidth(perCoCol, 150);
  }

  if (hadFilter && sheet.getLastRow() > 1 && sheet.getLastColumn() > 0) {
    try {
      const newFilter = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).createFilter();
      if (savedCol1Criteria) {
        newFilter.setColumnFilterCriteria(1, savedCol1Criteria);
      }
    } catch (e) {}
  }
}

/**
 * Initializes, repairs & formats "Execution Logs" (6 Canonical Columns A:F).
 */
function setupExecutionLogsTab_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = ['Timestamp', 'Campaign ID', 'Action', 'Target', 'Status', 'Details'];
  const sheet = getOrCreateSheet(spreadsheet, 'Execution Logs');

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    if (sheet.getMaxColumns() < headers.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet);
    sheet.getRange('A2:A2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 140);
    sheet.setColumnWidth(3, 200);
    sheet.setColumnWidth(4, 180);
    sheet.setColumnWidth(5, 100);
    sheet.setColumnWidth(6, 420);
    return;
  }

  const existingFilter = sheet.getFilter();
  let hadFilter = false;
  let savedCol2Criteria = null;
  if (existingFilter) {
    hadFilter = true;
    try {
      savedCol2Criteria = existingFilter.getColumnFilterCriteria(2);
    } catch (e) {}
    try { existingFilter.remove(); } catch (e) {}
  }

  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const row1 = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  if (lastCol > headers.length) {
    const strayTargetCols = [];
    for (let c = headers.length; c < lastCol; c++) {
      const hdrLow = row1[c].toLowerCase();
      if (hdrLow === 'target' || hdrLow === '') {
        strayTargetCols.push(c);
      }
    }

    if (lastRow > 1 && strayTargetCols.length > 0) {
      const allData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      let copiedAny = false;
      for (let r = 0; r < allData.length; r++) {
        const currentD = String(allData[r][3] === null || allData[r][3] === undefined ? '' : allData[r][3]).trim();
        if (!currentD) {
          for (let s = 0; s < strayTargetCols.length; s++) {
            const strayVal = allData[r][strayTargetCols[s]];
            if (String(strayVal === null || strayVal === undefined ? '' : strayVal).trim() !== '') {
              allData[r][3] = strayVal;
              copiedAny = true;
              break;
            }
          }
        }
      }
      if (copiedAny) {
        const dVals = allData.map(function(row) { return [row[3]]; });
        sheet.getRange(2, 4, lastRow - 1, 1).setValues(dVals);
      }
    }

    for (let c = lastCol - 1; c >= headers.length; c--) {
      const hdrLow = row1[c].toLowerCase();
      let preserveColumn = false;
      if (hdrLow !== 'target' && hdrLow !== '') {
        preserveColumn = true;
      } else if (hdrLow === '' && lastRow > 1) {
        const colVals = sheet.getRange(2, c + 1, lastRow - 1, 1).getValues();
        preserveColumn = colVals.some(function(cell) {
          return String(cell[0] === null || cell[0] === undefined ? '' : cell[0]).trim() !== '';
        });
      }
      if (!preserveColumn) {
        sheet.deleteColumn(c + 1);
      }
    }
  }

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeaderRow(sheet);
  sheet.getRange('A2:A2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 200);
  sheet.setColumnWidth(4, 180);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 420);

  if (hadFilter && lastRow > 1) {
    try {
      const finalLastCol = Math.max(headers.length, sheet.getLastColumn());
      const newFilter = sheet.getRange(1, 1, lastRow, finalLastCol).createFilter();
      if (savedCol2Criteria) {
        newFilter.setColumnFilterCriteria(2, savedCol2Criteria);
      }
    } catch (e) {}
  }
}

/**
 * Formats "Campaign Configuration" with 31 Parameters (replaces retired 9 INCLUDE_*
 * ESG/eValuater toggles with BUSINESS_NEED_FIT_WEIGHT & ICP_FIT_WEIGHT).
 */
function setupCampaignConfigurationTab(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = getOrCreateSheet(spreadsheet, 'Campaign Configuration');
  const activeClients = getRegisteredClientsFromSettings_(spreadsheet);

  const retiredIncludeKeys = {
    'INCLUDE_ESG_OBLIGATIONS': true,
    'INCLUDE_ESG_MATURITY': true,
    'INCLUDE_SUPPLY_CHAIN': true,
    'INCLUDE_SCOPE3': true,
    'INCLUDE_DATA_CHALLENGES': true,
    'INCLUDE_DIGITAL': true,
    'INCLUDE_ESG_GOVERNANCE': true,
    'INCLUDE_TRIGGERS': true,
    'INCLUDE_EVALUATER': true
  };

  if (sheet.getLastRow() <= 1) {
    sheet.clear();
    const headers = ['Parameter', 'Configured Value', 'Description'];
    sheet.appendRow(headers);

    const configRows = [
      ['CAMPAIGN_ID', 'CMP-2026-001', 'Active Campaign Identifier'],
      ['CAMPAIGN_NAME', 'Enterprise Scope 3 & ESG Supply Chain Readiness', 'Active Campaign Name'],
      ['DEPARTMENT', activeClients[0] || 'Growth Target', 'Client / Account Owner'],
      ['TARGET_COUNTRIES', 'United States & Canada', 'Target Geographies / Regions'],
      ['TARGET_INDUSTRIES', 'Freight & Logistics, Industrial Equipment', 'Target Industry Verticals'],
      ['COMPANY_SIZE_RANGE', '50 - 250 employees', 'Target Employee Size Range'],
      ['MAX_COMPANIES', '5', 'Maximum target companies to discover per run'],
      ['RESEARCH_DEPTH', 'Deep Persona', 'Depth of company research and profiling'],
      ['EVIDENCE_PERIOD_MONTHS', '12', 'Historical lookback window in months'],
      ['MIN_COMPANY_SCORE', '80', 'Minimum company qualification threshold (0-100)'],
      ['MIN_PERSONA_SCORE', '85', 'Minimum persona fit confidence threshold (0-100)'],
      ['MIN_EMAIL_PRIORITY_SCORE', '80', 'Minimum email priority score for sending (0-100)'],
      ['TARGET_TITLES', 'VP Procurement; Head of Supply Chain; Director of Sustainability', 'Semicolon-delimited target job titles'],
      ['CAMPAIGN_FOCUS', 'Scope 3 vendor emissions transparency and CSRD readiness', 'Primary value proposition hook'],
      ['SEARCH_KEYWORDS', 'Scope 3, CSRD, GHG Protocol, supplier risk, compliance audits', 'Search discovery query keywords'],
      ['CUSTOM_BUSINESS_NEEDS', '- Managing Scope 3 vendor emissions and Tier-1 ESG supply chain transparency\n- High vendor questionnaire drop-off rate during procurement audits\n- Eliminating manual spreadsheet follow-ups with suppliers', 'Manual client business needs & buying triggers'],
      ['AI_PROVIDER', 'GEMINI', 'Selected AI engine (GEMINI or OPENAI)'],
      ['PRIMARY_AI_PROVIDER', 'GEMINI', 'Selected AI engine (legacy alias)'],
      ['AI_MODEL', 'gemini-3.8-flash', 'AI Model version name'],
      ['EMAIL_VERIFICATION_PROVIDER', 'ZeroBounce', 'Email verification vendor'],
      ['EMAIL_VERIFICATION_ENDPOINT', 'https://api.zerobounce.net/v2/validate', 'Email verification REST endpoint URL'],
      ['EMAIL_SENDER_PROVIDER', 'Workspace Gmail (Drafts Only)', 'Outreach dispatch platform'],
      ['DISPATCH_MODE', 'Workspace Gmail (Drafts Only)', 'Outreach dispatch platform mode'],
      ['EMAIL_SENDER_ENDPOINT', '', 'Sender campaign UUID or webhook URL'],
      ['SENDER_NAME', 'Alex Mercer', 'Display name for outreach email signature'],
      ['SENDER_TITLE', 'Solutions Consultant', 'Sender job title for email signature'],
      ['SENDER_COMPANY', 'Growth Target', 'Sender company name for email signature'],
      ['BUSINESS_NEED_FIT_WEIGHT', '60', 'Business Need Fit percentage weight (0-100; Business Need + ICP must total 100)'],
      ['ICP_FIT_WEIGHT', '40', 'ICP Fit percentage weight (0-100; Business Need + ICP must total 100)'],
      ['HUMAN_APPROVAL_REQUIRED', 'TRUE', 'Always enforced: requires Approved status in Prospect Review Queue before dispatch'],
      ['AUTO_SEND_ENABLED', 'FALSE', 'Disabled (manual dispatch only — trigger Drafts/Send from Studio menu)']
    ];

    sheet.getRange(2, 1, configRows.length, 3).setValues(configRows);
  } else {
    const existingKeys = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (let r = existingKeys.length - 1; r >= 0; r--) {
      const k = String(existingKeys[r][0] || '').trim().toUpperCase();
      if (retiredIncludeKeys[k]) {
        sheet.getRange(r + 2, 2).clearDataValidations();
        sheet.deleteRow(r + 2);
      }
    }

    const remainingKeys = sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().map(function(row) {
        return String(row[0] || '').trim().toUpperCase();
      })
      : [];
    const missingWeightRows = [];
    if (remainingKeys.indexOf('BUSINESS_NEED_FIT_WEIGHT') < 0) {
      missingWeightRows.push(['BUSINESS_NEED_FIT_WEIGHT', 60, 'Business Need Fit percentage weight (0-100; Business Need + ICP must total 100)']);
    }
    if (remainingKeys.indexOf('ICP_FIT_WEIGHT') < 0) {
      missingWeightRows.push(['ICP_FIT_WEIGHT', 40, 'ICP Fit percentage weight (0-100; Business Need + ICP must total 100)']);
    }
    if (missingWeightRows.length > 0) {
      const humanIdx = remainingKeys.indexOf('HUMAN_APPROVAL_REQUIRED');
      if (humanIdx >= 0) {
        const insertRow = humanIdx + 2;
        sheet.insertRowsBefore(insertRow, missingWeightRows.length);
        sheet.getRange(insertRow, 1, missingWeightRows.length, 3).setValues(missingWeightRows);
      } else {
        const appendStart = sheet.getLastRow() + 1;
        sheet.getRange(appendStart, 1, missingWeightRows.length, 3).setValues(missingWeightRows);
      }
    }
  }

  styleHeaderRow(sheet);

  const senderProviders = [
    'Workspace Gmail (Drafts Only)',
    'Workspace Gmail (Direct Send)',
    'Google Workspace (Drafts Only)',
    'Google Workspace (Direct Send)',
    'Microsoft 365 (Drafts Only)',
    'Microsoft 365 (Direct Send)',
    'Smartlead',
    'Instantly',
    'Custom Webhook'
  ];

  const strictRules = {
    'DEPARTMENT': activeClients,
    'RESEARCH_DEPTH': ['Standard', 'Deep Persona', 'Comprehensive / Forensic'],
    'EVIDENCE_PERIOD_MONTHS': ['6', '12', '24'],
    'MIN_COMPANY_SCORE': ['70', '75', '80', '85', '90'],
    'MIN_PERSONA_SCORE': ['75', '80', '85', '90', '95'],
    'AI_PROVIDER': ['GEMINI', 'OPENAI'],
    'PRIMARY_AI_PROVIDER': ['GEMINI', 'OPENAI'],
    'EMAIL_VERIFICATION_PROVIDER': ['ZeroBounce', 'MillionVerifier', 'NeverBounce', 'Custom HTTPS', 'None'],
    'EMAIL_SENDER_PROVIDER': senderProviders,
    'DISPATCH_MODE': senderProviders,
    'HUMAN_APPROVAL_REQUIRED': ['TRUE'],
    'AUTO_SEND_ENABLED': ['FALSE']
  };

  const flexibleRules = {
    'TARGET_COUNTRIES': ['United States & Canada', 'United States Only', 'Canada Only', 'Sweden, Norway, Denmark', 'United Kingdom & Europe', 'Global'],
    'TARGET_INDUSTRIES': ['Freight & Logistics, Industrial Equipment', 'Energy, CleanTech & Utilities', 'Manufacturing, Industrial, BioTech', 'Financial Services / FinTech SaaS', 'Retail & Consumer Goods'],
    'COMPANY_SIZE_RANGE': ['10 - 50 employees', '50 - 250 employees', '250 - 1000 employees', '1000+ Enterprise'],
    'MAX_COMPANIES': ['3', '5', '10', '25', '50'],
    'MIN_EMAIL_PRIORITY_SCORE': ['70', '75', '80', '85', '90'],
    'AI_MODEL': [
      'gemini-helium', 'gemini-4-hydrogen', 'gemini-4-neon', 'gemini-4-argon', 'gemini-4-carbon',
      'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gemini-2.5-flash',
      'gpt-4o', 'gpt-4o-mini', 'gpt-4.1', 'o1-mini'
    ]
  };

  const integerKeys = [
    'MAX_COMPANIES',
    'EVIDENCE_PERIOD_MONTHS',
    'MIN_COMPANY_SCORE',
    'MIN_PERSONA_SCORE',
    'MIN_EMAIL_PRIORITY_SCORE',
    'BUSINESS_NEED_FIT_WEIGHT',
    'ICP_FIT_WEIGHT'
  ];

  const lastRow = sheet.getLastRow();
  const paramKeys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (let r = 0; r < paramKeys.length; r++) {
    const key = String(paramKeys[r][0] || '').trim().toUpperCase();
    const cellRange = sheet.getRange(r + 2, 2);
    cellRange.clearDataValidations();
    if (integerKeys.indexOf(key) >= 0) {
      cellRange.setNumberFormat('0');
    }
    if (key === 'HUMAN_APPROVAL_REQUIRED') {
      cellRange.setValue('TRUE');
      sheet.getRange(r + 2, 3).setValue('Always enforced: requires Approved status in Prospect Review Queue before dispatch');
    } else if (key === 'AUTO_SEND_ENABLED') {
      cellRange.setValue('FALSE');
      sheet.getRange(r + 2, 3).setValue('Disabled (manual dispatch only — trigger Drafts/Send from Studio menu)');
    }
    if (strictRules[key]) {
      applyDropdownToRange(cellRange, strictRules[key], false);
    } else if (flexibleRules[key]) {
      applyDropdownToRange(cellRange, flexibleRules[key], true);
    }
  }

  sheet.autoResizeColumns(1, 3);
  sheet.setColumnWidth(2, 340);
  sheet.setColumnWidth(3, 400);
}

/**
 * Injects Dropdowns & Plain Integer Number Formats into "Campaigns" Tab (Locked 28 Columns)
 */
function setupCampaignsTabDropdowns(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = [
    'Campaign ID', 'Campaign Name', 'Department', 'Status', 'Target Countries',
    'Target Industries', 'Company Size', 'Discovery Limit', 'Research Depth',
    'Evidence Period Months', 'Min Company Score', 'Min Persona Score',
    'Min Email Priority Score', 'Target Titles', 'Campaign Focus', 'Search Keywords',
    'Custom Business Needs', 'AI Provider', 'AI Model', 'Email Verifier Provider',
    'Email Verifier Endpoint', 'Email Sender Provider', 'Email Sender Endpoint',
    'Sender Name', 'Sender Title', 'Sender Company', 'Campaign Config JSON', 'Last Modified'
  ];
  const sheet = getOrCreateSheet(spreadsheet, 'Campaigns');
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  styleHeaderRow(sheet);

  sheet.getRange('H2:H500').setNumberFormat('0');
  sheet.getRange('J2:M500').setNumberFormat('0');
  sheet.getRange('AB2:AB500').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  const campaignsClients = getAllClientsForCampaignsDropdown_(spreadsheet);
  const campClientRange = sheet.getRange('C2:C500');
  campClientRange.clearDataValidations();
  applyDropdownToRange(campClientRange, campaignsClients, false);
  applyDropdownToRange(sheet.getRange('D2:D500'), ['Draft', 'Active', 'Paused', 'Completed', 'Pilot Active'], false);
  applyDropdownToRange(sheet.getRange('H2:H500'), ['3', '5', '10', '25', '50'], true);
  applyDropdownToRange(sheet.getRange('I2:I500'), ['Standard', 'Deep Persona', 'Comprehensive / Forensic'], false);
  applyDropdownToRange(sheet.getRange('R2:R500'), ['GEMINI', 'OPENAI'], false);
  applyDropdownToRange(sheet.getRange('T2:T500'), ['ZeroBounce', 'MillionVerifier', 'NeverBounce', 'Custom HTTPS', 'None'], false);
  applyDropdownToRange(sheet.getRange('V2:V500'), [
    'Workspace Gmail (Drafts Only)',
    'Workspace Gmail (Direct Send)',
    'Google Workspace (Drafts Only)',
    'Google Workspace (Direct Send)',
    'Microsoft 365 (Drafts Only)',
    'Microsoft 365 (Direct Send)',
    'Smartlead',
    'Instantly',
    'Custom Webhook'
  ], false);
}

/**
 * Injects Dropdowns, Trailing Tracking Columns ("Dispatch Mode", "Thread / Message ID",
 * "Draft Created At" in AT:AV), and Compliance Provenance Columns ("Jurisdiction",
 * "Lawful Basis / Provenance" in AW:AX) into "Prospect Review Queue" without shifting A:AS.
 */
function setupReviewQueueTabDropdowns(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const baseHeaders = [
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
    'Date Added', 'Personalized Hook'
  ];
  const trackingHeaders = ['Dispatch Mode', 'Thread / Message ID', 'Draft Created At'];
  const complianceHeaders = ['Jurisdiction', 'Lawful Basis / Provenance'];
  const sequenceHeaders = ['Sequence Step', 'Sequence Status', 'Next Follow-Up Due', 'Reply / Sequence Note'];
  const allHeaders = baseHeaders.concat(trackingHeaders).concat(complianceHeaders).concat(sequenceHeaders);

  const sheet = getOrCreateSheet(spreadsheet, 'Prospect Review Queue');
  ensureTrailingHeaders_(sheet, allHeaders);
  styleHeaderRow(sheet);

  ['M2:M', 'R2:R', 'V2:V', 'Y2:Y', 'AP2:AP', 'AQ2:AQ'].forEach(function(r) {
    sheet.getRange(r).clearDataValidations();
  });
  applyDropdownToRange(sheet.getRange('M2:M'), ['Tier 1', 'Tier 2', 'Tier 3'], false);
  applyDropdownToRange(sheet.getRange('R2:R'), ['Needs Review', 'Approved', 'Rejected'], false);
  applyDropdownToRange(sheet.getRange('V2:V'), ['Approved', 'Approved (Auto-Pilot)', 'Needs Review', 'Pending Review', 'Rejected (Suppression Guard)', 'Rejected'], false);
  applyDropdownToRange(sheet.getRange('Y2:Y'), ['Queued', 'Draft Created in Gmail', 'Draft Created', 'Sent', 'Pushed to Sequencer', 'Suppressed - Not Sent', 'Draft Failed'], false);
  applyDropdownToRange(sheet.getRange('AP2:AP'), ['Passed', 'Failed - Suppressed', 'Failed - Role Based', 'Failed - Invalid Syntax'], false);
  applyDropdownToRange(sheet.getRange('AQ2:AQ'), ['Clear', 'Blocked: Email in Lists & Settings', 'Blocked: Domain in Lists & Settings', 'Blocked: Role-Based Account', 'Blocked: Bad Email Syntax'], false);

  sheet.getRange('U2:U').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('X2:X').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('Z2:Z').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('AK2:AK').setNumberFormat('yyyy-mm-dd');
  sheet.getRange('AR2:AR').setNumberFormat('yyyy-mm-dd');

  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });
  const dispatchCol = finalHeaders.indexOf('Dispatch Mode') + 1;
  const threadCol = finalHeaders.indexOf('Thread / Message ID') + 1;
  const draftAtCol = finalHeaders.indexOf('Draft Created At') + 1;
  const jurisCol = finalHeaders.indexOf('Jurisdiction') + 1;
  const basisCol = finalHeaders.indexOf('Lawful Basis / Provenance') + 1;
  const seqStepCol = finalHeaders.indexOf('Sequence Step') + 1;
  const seqStatusCol = finalHeaders.indexOf('Sequence Status') + 1;
  const nextDueCol = finalHeaders.indexOf('Next Follow-Up Due') + 1;
  const seqNoteCol = finalHeaders.indexOf('Reply / Sequence Note') + 1;

  if (dispatchCol > 0) {
    const dispatchLetter = colIndexToA1Letter_(dispatchCol);
    const dispatchRange = sheet.getRange(dispatchLetter + '2:' + dispatchLetter);
    dispatchRange.clearDataValidations();
    applyDropdownToRange(dispatchRange, [
      'Workspace Gmail (Drafts Only)',
      'Workspace Gmail (Direct Send)',
      'Google Workspace (Drafts Only)',
      'Google Workspace (Direct Send)',
      'Microsoft 365 (Drafts Only)',
      'Microsoft 365 (Direct Send)',
      'Smartlead',
      'Instantly',
      'Custom Webhook'
    ], false);
    sheet.setColumnWidth(dispatchCol, 210);
  }
  if (threadCol > 0) {
    const threadLetter = colIndexToA1Letter_(threadCol);
    sheet.getRange(threadLetter + '2:' + threadLetter).setNumberFormat('@');
    sheet.setColumnWidth(threadCol, 240);
  }
  if (draftAtCol > 0) {
    const draftAtLetter = colIndexToA1Letter_(draftAtCol);
    sheet.getRange(draftAtLetter + '2:' + draftAtLetter).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.setColumnWidth(draftAtCol, 160);
  }
  if (jurisCol > 0) {
    sheet.setColumnWidth(jurisCol, 150);
  }
  if (basisCol > 0) {
    sheet.setColumnWidth(basisCol, 260);
  }
  if (seqStepCol > 0) {
    const seqStepLetter = colIndexToA1Letter_(seqStepCol);
    sheet.getRange(seqStepLetter + '2:' + seqStepLetter).setNumberFormat('0');
    sheet.setColumnWidth(seqStepCol, 110);
  }
  if (seqStatusCol > 0) {
    const seqStatusLetter = colIndexToA1Letter_(seqStatusCol);
    const seqStatusRange = sheet.getRange(seqStatusLetter + '2:' + seqStatusLetter);
    seqStatusRange.clearDataValidations();
    applyDropdownToRange(seqStatusRange, [
      'Draft Only (Awaiting Email 1)',
      'Active (Next Due)',
      'Paused (Out of Office)',
      'Stopped — Replied (Action Needed)',
      'Stopped — Deferred',
      'Stopped — Referral',
      'Closed — Not Interested',
      'Suppressed - Opt-Out',
      'Suppressed - Hard Bounce',
      'Completed (3/3 Sent)'
    ], false);
    sheet.setColumnWidth(seqStatusCol, 235);
  }
  if (nextDueCol > 0) {
    const nextDueLetter = colIndexToA1Letter_(nextDueCol);
    sheet.getRange(nextDueLetter + '2:' + nextDueLetter).setNumberFormat('yyyy-mm-dd');
    sheet.setColumnWidth(nextDueCol, 145);
  }
  if (seqNoteCol > 0) {
    sheet.setColumnWidth(seqNoteCol, 320);
  }
}

/**
 * Configures "Company Intelligence" Tab (Clean 16 Canonical Columns A:P),
 * removes retired ESG/eValuater columns on existing sheets, and binds
 * validations & date formats dynamically by header name.
 */
function setupCompanyIntelligenceTabDropdowns(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = [
    'Campaign ID', 'Campaign Name', 'Company ID', 'Company Name', 'Country',
    'Industry', 'Company Size', 'Business Triggers', 'Company Opportunity Score',
    'Company Opportunity', 'Evidence URLs', 'Evidence Checked Date',
    'Verification Status', 'Human Review Status', 'Last Enriched At', 'Company Score Rationale'
  ];

  const retiredNormHeaders = {
    'ESGFRAMEWORKS': true,
    'REPORTINGOBLIGATIONS': true,
    'ESGREPORTINGMATURITY': true,
    'SUPPLYCHAINPROFILE': true,
    'SCOPE3EXPOSURE': true,
    'SUSTAINABILITYDATANEEDS': true,
    'DIGITALTRANSFORMATIONSIGNALS': true,
    'ESGGOVERNANCE': true,
    'EVALUATERSOLUTIONFIT': true
  };

  const sheet = getOrCreateSheet(spreadsheet, 'Company Intelligence');

  const existingFilter = sheet.getFilter();
  let hadFilter = false;
  let savedCol1Criteria = null;
  if (existingFilter) {
    hadFilter = true;
    try { savedCol1Criteria = existingFilter.getColumnFilterCriteria(1); } catch (e) {}
    try { existingFilter.remove(); } catch (e) {}
  }

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    if (sheet.getMaxColumns() < headers.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
    }
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    if (sheet.getMaxRows() > 1 && sheet.getLastColumn() > 0) {
      sheet.getRange(2, 1, sheet.getMaxRows() - 1, sheet.getLastColumn()).clearDataValidations();
    }

    const currHdrs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
    for (let c = currHdrs.length - 1; c >= 0; c--) {
      const normH = String(currHdrs[c] || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (retiredNormHeaders[normH]) {
        sheet.deleteColumn(c + 1);
      }
    }

    ensureTrailingHeaders_(sheet, headers);
  }

  styleHeaderRow(sheet);

  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(function(h) {
    return String(h || '').trim();
  });

  const scoreCol = finalHeaders.indexOf('Company Opportunity Score') + 1;
  const evDateCol = finalHeaders.indexOf('Evidence Checked Date') + 1;
  const verifCol = finalHeaders.indexOf('Verification Status') + 1;
  const humanCol = finalHeaders.indexOf('Human Review Status') + 1;
  const enrichedCol = finalHeaders.indexOf('Last Enriched At') + 1;
  const triggersCol = finalHeaders.indexOf('Business Triggers') + 1;
  const evUrlCol = finalHeaders.indexOf('Evidence URLs') + 1;
  const ratCol = finalHeaders.indexOf('Company Score Rationale') + 1;

  if (scoreCol > 0) {
    const scoreLetter = colIndexToA1Letter_(scoreCol);
    sheet.getRange(scoreLetter + '2:' + scoreLetter).setNumberFormat('0');
  }
  if (evDateCol > 0) {
    const evLetter = colIndexToA1Letter_(evDateCol);
    sheet.getRange(evLetter + '2:' + evLetter).setNumberFormat('yyyy-mm-dd');
  }
  if (enrichedCol > 0) {
    const enLetter = colIndexToA1Letter_(enrichedCol);
    sheet.getRange(enLetter + '2:' + enLetter).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  if (verifCol > 0) {
    const vLetter = colIndexToA1Letter_(verifCol);
    applyDropdownToRange(sheet.getRange(vLetter + '2:' + vLetter), ['Verified', 'Unverified', 'Disqualified', 'Needs review'], false);
  }
  if (humanCol > 0) {
    const hLetter = colIndexToA1Letter_(humanCol);
    applyDropdownToRange(sheet.getRange(hLetter + '2:' + hLetter), ['Accepted', 'Pending', 'Rejected'], false);
  }

  if (triggersCol > 0) sheet.setColumnWidth(triggersCol, 280);
  if (evUrlCol > 0) sheet.setColumnWidth(evUrlCol, 240);
  if (ratCol > 0) sheet.setColumnWidth(ratCol, 320);

  if (hadFilter && sheet.getLastRow() > 1 && sheet.getLastColumn() > 0) {
    try {
      const newFilter = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).createFilter();
      if (savedCol1Criteria) {
        newFilter.setColumnFilterCriteria(1, savedCol1Criteria);
      }
    } catch (e) {}
  }
}

/**
 * Injects Dropdowns into "Persona Leads" Tab (29 Canonical Columns)
 */
function setupPersonaLeadsTabDropdowns(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = [
    'Campaign ID', 'Campaign Name', 'Company ID', 'Company Name', 'Industry',
    'Persona ID', 'Name', 'Title', 'Persona Type', 'LinkedIn URL', 'Signal',
    'Signal Date', 'Evidence URL', 'Buying Signal', 'Verification Status',
    'Confidence', 'Persona Fit Score', 'Personalized Hook', 'Review Status',
    'Last Verified At', 'Business Email', 'Email Domain', 'Email Source URL',
    'Email Discovery Method', 'Email Verification Status', 'Email Verification Date',
    'Email Verification Provider', 'Email Identity Confidence', 'Email Verification Notes'
  ];
  const sheet = getOrCreateSheet(spreadsheet, 'Persona Leads');
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  styleHeaderRow(sheet);

  sheet.getRange('L2:L').setNumberFormat('yyyy-mm-dd');
  sheet.getRange('T2:T').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('Z2:Z').setNumberFormat('yyyy-mm-dd');

  ['I2:I', 'O2:O', 'S2:S', 'Y2:Y'].forEach(function(r) {
    sheet.getRange(r).clearDataValidations();
  });
  applyDropdownToRange(sheet.getRange('I2:I'), ['Economic Buyer', 'Technical Evaluator', 'Key Decision Maker', 'Influencer', 'Disqualified / Competitor'], false);
  applyDropdownToRange(sheet.getRange('O2:O'), ['Verified', 'Unverified', 'Pending', 'Disqualified'], false);
  applyDropdownToRange(sheet.getRange('S2:S'), ['Ready for Outreach', 'Needs Review', 'Approved', 'Rejected'], false);
  applyDropdownToRange(sheet.getRange('Y2:Y'), ['valid', 'risky', 'invalid', 'catch-all', 'unverified'], false);
}

/**
 * Injects Dropdowns into "Lists & Settings" Tab (6 Cols A:F), seeds active Client accounts
 * if missing, and pins all "Client - Account" rows cleanly at the top.
 */
function setupListsAndSettingsTabDropdowns(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const headers = ['List name', 'Value', 'Active status', 'Client Scope', 'Reason / Source', 'Date Added'];
  const sheet = getOrCreateSheet(spreadsheet, 'Lists & Settings');
  ensureTrailingHeaders_(sheet, headers);
  styleHeaderRow(sheet);

  applyDropdownToRange(sheet.getRange('A2:A500'), [
    'Client - Account',
    'Suppression - Domain',
    'Suppression - Email',
    'Suppression - Competitor Domain',
    'Suppression - Opt-Out Email',
    'Suppression - Internal Exclusion',
    'Whitelist - Verified Domain'
  ], false);
  applyDropdownToRange(sheet.getRange('C2:C500'), ['Active', 'Inactive'], false);

  let hasClientEntries = false;
  if (sheet.getLastRow() > 1) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    for (let i = 0; i < rows.length; i++) {
      const listType = String(rows[i][0] || '').trim().toLowerCase();
      if (listType === 'client - account' || listType === 'client / owner' || listType === 'client') {
        hasClientEntries = true;
        break;
      }
    }
  }

  if (!hasClientEntries) {
    sheet.appendRow(['Client - Account', 'Growth Target', 'Active', '', 'Default Agency Account', '']);
  }

  sortListsAndSettingsTab_(spreadsheet);
  const activeClients = getRegisteredClientsFromSettings_(spreadsheet);
  applyDropdownToRange(sheet.getRange('D2:D500'), ['Global'].concat(activeClients), true);
  sheet.getRange('F2:F500').setNumberFormat('yyyy-mm-dd');

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 280);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 150);
  sheet.setColumnWidth(5, 240);
  sheet.setColumnWidth(6, 120);
}

/**
 * Formats, Populates & Dynamically Refreshes "Agent Settings"
 * Removes obsolete duplicate EMAIL_VERIFICATION_API_KEY row cleanly (keeping VERIFIER_API_KEY).
 */
function setupAgentSettingsTabDropdowns(ss, activeClientOverride) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = getOrCreateSheet(spreadsheet, 'Agent Settings');

  const preFilter = sheet.getFilter();
  if (preFilter) {
    try { preFilter.remove(); } catch (e) {}
  }

  const headers = ['Category', 'Setting Key', 'Value', 'Status / Description'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeaderRow(sheet);

  const scriptProps = PropertiesService.getScriptProperties().getProperties();

  function isValidPropVal(val) {
    const s = String(val || '').trim();
    if (!s) return false;
    const upper = s.toUpperCase();
    if (upper.indexOf('PASTE_') >= 0 || upper.indexOf('PASTE ') >= 0) return false;
    if (upper.indexOf('CONFIGURED IN SCRIPT PROPERTIES') >= 0) return false;
    if (upper.indexOf('(PROTECTED)') >= 0 || (upper.indexOf('PROTECTED') >= 0 && s.length < 35)) return false;
    if (upper === 'PLACEHOLDER' || upper === 'NONE' || upper === 'NULL' || upper === 'UNDEFINED') return false;
    return true;
  }

  function checkLocalPropertyConfigured(primaryKey, aliases) {
    const searchKeys = [primaryKey].concat(aliases || []).map(function(k) {
      return k.toUpperCase().replace(/[^A-Z0-9]/g, '');
    });
    for (let k in scriptProps) {
      if (String(k).toUpperCase().indexOf('CLIENT_') === 0) continue;
      const cleanK = k.toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (searchKeys.indexOf(cleanK) >= 0 && isValidPropVal(scriptProps[k])) {
        return true;
      }
    }
    return false;
  }

  function checkClientPropertyConfigured(prefix, suffixes) {
    const searchKeys = suffixes.map(function(suf) {
      return (prefix + suf).toUpperCase().replace(/[^A-Z0-9]/g, '');
    });
    for (let k in scriptProps) {
      const cleanK = k.toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (searchKeys.indexOf(cleanK) >= 0 && isValidPropVal(scriptProps[k])) {
        return true;
      }
    }
    return false;
  }

  const hasGemini = checkLocalPropertyConfigured('GEMINI_API_KEY');
  const hasOpenAi = checkLocalPropertyConfigured('OPENAI_API_KEY');
  const hasSerper = checkLocalPropertyConfigured('SERPER_API_KEY');
  const hasSearchApiIo = checkLocalPropertyConfigured('SEARCHAPI_API_KEY');
  const hasSerpApi = checkLocalPropertyConfigured('SERPAPI_API_KEY');
  const hasCustomSearch = checkLocalPropertyConfigured('CUSTOM_SEARCH_API_KEY');
  const hasApollo = checkLocalPropertyConfigured('APOLLO_API_KEY');
  const hasHunter = checkLocalPropertyConfigured('HUNTER_API_KEY');
  const hasPdl = checkLocalPropertyConfigured('PDL_API_KEY');
  const hasCustomB2b = checkLocalPropertyConfigured('CUSTOM_B2B_API_KEY');
  const hasSmartlead = checkLocalPropertyConfigured('SMARTLEAD_API_KEY');
  const hasInstantly = checkLocalPropertyConfigured('INSTANTLY_API_KEY');
  const hasMsTenantId = checkLocalPropertyConfigured('MS_TENANT_ID');
  const hasMsClientId = checkLocalPropertyConfigured('MS_CLIENT_ID');
  const hasMsClientSecret = checkLocalPropertyConfigured('MS_CLIENT_SECRET');
  const hasVerifier = checkLocalPropertyConfigured('VERIFIER_API_KEY', [
    'EMAIL_VERIFICATION_API_KEY',
    'ZEROBOUNCE_API_KEY',
    'MILLIONVERIFIER_API_KEY',
    'NEVERBOUNCE_API_KEY',
    'CUSTOM_VERIFIER_API_KEY'
  ]);

  const protectedMsg = 'Configured in Script Properties (Protected)';

  const localRows = [
    ['AI Routing', 'PRIMARY_AI_PROVIDER', 'GEMINI', 'Default AI provider for Growth Target (overridden per campaign)'],
    ['AI Models', 'GEMINI_MODEL', 'gemini-3.8-flash', 'Default Gemini model for Growth Target'],
    ['AI Models', 'OPENAI_MODEL', 'gpt-4o', 'Default OpenAI model for Growth Target'],
    ['API Credentials', 'GEMINI_API_KEY', hasGemini ? protectedMsg : '', 'Growth Target Gemini API key (encrypted in Script Properties)'],
    ['API Credentials', 'OPENAI_API_KEY', hasOpenAi ? protectedMsg : '', 'Growth Target OpenAI API key (encrypted in Script Properties)'],
    ['Search Grounding', 'GOOGLE_SEARCH_GROUNDING', 'TRUE', 'Enable live Google Search Grounding for Growth Target'],
    ['Search Grounding', 'SERPER_API_KEY', hasSerper ? protectedMsg : '', 'Growth Target Serper.dev Google Search key (optional; encrypted in Script Properties)'],
    ['Search Grounding', 'SEARCHAPI_API_KEY', hasSearchApiIo ? protectedMsg : '', 'Growth Target SearchAPI.io Google Search key (optional; encrypted in Script Properties)'],
    ['Search Grounding', 'SERPAPI_API_KEY', hasSerpApi ? protectedMsg : '', 'Growth Target SerpApi Google Search key (optional; encrypted in Script Properties)'],
    ['Search Grounding', 'CUSTOM_SEARCH_API_KEY', hasCustomSearch ? protectedMsg : '', 'Growth Target Custom HTTPS Search key (optional; encrypted in Script Properties)'],
    ['B2B Contact DB', 'APOLLO_API_KEY', hasApollo ? protectedMsg : '', 'Growth Target Apollo.io API key (optional; encrypted in Script Properties)'],
    ['B2B Contact DB', 'HUNTER_API_KEY', hasHunter ? protectedMsg : '', 'Growth Target Hunter.io API key (optional; encrypted in Script Properties)'],
    ['B2B Contact DB', 'PDL_API_KEY', hasPdl ? protectedMsg : '', 'Growth Target People Data Labs API key (optional; encrypted in Script Properties)'],
    ['B2B Contact DB', 'CUSTOM_B2B_API_KEY', hasCustomB2b ? protectedMsg : '', 'Growth Target Custom HTTPS B2B DB key (optional; encrypted in Script Properties)'],
    ['Email Verification', 'VERIFIER_PROVIDER', 'ZeroBounce', 'Default email verification vendor for Growth Target'],
    ['API Credentials', 'VERIFIER_API_KEY', hasVerifier ? protectedMsg : '', 'Growth Target verifier API key (encrypted in Script Properties)'],
    ['Outreach Sequencers', 'SMARTLEAD_API_KEY', hasSmartlead ? protectedMsg : '', 'Growth Target Smartlead key (encrypted in Script Properties)'],
    ['Outreach Sequencers', 'INSTANTLY_API_KEY', hasInstantly ? protectedMsg : '', 'Growth Target Instantly key (encrypted in Script Properties)'],
    ['Outreach Microsoft 365', 'MS_TENANT_ID', hasMsTenantId ? protectedMsg : '', 'Growth Target Microsoft 365 Directory (Tenant) ID (encrypted in Script Properties)'],
    ['Outreach Microsoft 365', 'MS_CLIENT_ID', hasMsClientId ? protectedMsg : '', 'Growth Target Microsoft 365 Application (Client) ID (encrypted in Script Properties)'],
    ['Outreach Microsoft 365', 'MS_CLIENT_SECRET', hasMsClientSecret ? protectedMsg : '', 'Growth Target Microsoft 365 Client Secret (encrypted in Script Properties)'],
    ['Budget Guardrails', 'DAILY_SPEND_CAP_USD', '10.00', 'Growth Target daily API spend limit in USD (editable)'],
    ['Budget Guardrails', 'MIN_VERIFIER_CREDITS', '500', 'Growth Target min verifier credits before email alert (editable)'],
    ['Outreach Guardrails', 'DAILY_SEND_LIMIT', '25', 'Growth Target max direct emails sent per day (editable)']
  ];

  const secretValueByKey = {
    'GEMINIAPIKEY': hasGemini ? protectedMsg : '',
    'OPENAIAPIKEY': hasOpenAi ? protectedMsg : '',
    'SERPERAPIKEY': hasSerper ? protectedMsg : '',
    'SEARCHAPIAPIKEY': hasSearchApiIo ? protectedMsg : '',
    'SERPAPIAPIKEY': hasSerpApi ? protectedMsg : '',
    'CUSTOMSEARCHAPIKEY': hasCustomSearch ? protectedMsg : '',
    'APOLLOAPIKEY': hasApollo ? protectedMsg : '',
    'HUNTERAPIKEY': hasHunter ? protectedMsg : '',
    'PDLAPIKEY': hasPdl ? protectedMsg : '',
    'CUSTOMB2BAPIKEY': hasCustomB2b ? protectedMsg : '',
    'VERIFIERAPIKEY': hasVerifier ? protectedMsg : '',
    'SMARTLEADAPIKEY': hasSmartlead ? protectedMsg : '',
    'INSTANTLYAPIKEY': hasInstantly ? protectedMsg : '',
    'MSTENANTID': hasMsTenantId ? protectedMsg : '',
    'MSCLIENTID': hasMsClientId ? protectedMsg : '',
    'MSCLIENTSECRET': hasMsClientSecret ? protectedMsg : ''
  };
  const categorySyncByKey = {};
  const descriptionSyncByKey = {};
  const numericFormatByKey = {
    'DAILYSPENDCAPUSD': '0.00',
    'MINVERIFIERCREDITS': '0',
    'DAILYSENDLIMIT': '0'
  };

  localRows.forEach(function(r) {
    const cleanKey = r[1].toUpperCase().replace(/[^A-Z0-9]/g, '');
    categorySyncByKey[cleanKey] = r[0];
    descriptionSyncByKey[cleanKey] = r[3];
  });

  const clientRows = [];
  const allClients = getRegisteredClientsFromSettings_(spreadsheet);

  allClients.forEach(function(clientName) {
    if (isSetupLocalBrand_(clientName)) return;

    const prefix = normalizeSetupClientPrefix_(clientName);
    const catLabel = 'Client: ' + clientName;

    const cGemini = checkClientPropertyConfigured(prefix, ['GEMINI_API_KEY']);
    const cOpenAi = checkClientPropertyConfigured(prefix, ['OPENAI_API_KEY']);
    const cSerper = checkClientPropertyConfigured(prefix, ['SERPER_API_KEY']);
    const cSearchApiIo = checkClientPropertyConfigured(prefix, ['SEARCHAPI_API_KEY']);
    const cSerpApi = checkClientPropertyConfigured(prefix, ['SERPAPI_API_KEY']);
    const cCustomSearch = checkClientPropertyConfigured(prefix, ['CUSTOM_SEARCH_API_KEY']);
    const cApollo = checkClientPropertyConfigured(prefix, ['APOLLO_API_KEY']);
    const cHunter = checkClientPropertyConfigured(prefix, ['HUNTER_API_KEY']);
    const cPdl = checkClientPropertyConfigured(prefix, ['PDL_API_KEY']);
    const cCustomB2b = checkClientPropertyConfigured(prefix, ['CUSTOM_B2B_API_KEY']);
    const cVerifier = checkClientPropertyConfigured(prefix, [
      'ZEROBOUNCE_API_KEY',
      'MILLIONVERIFIER_API_KEY',
      'NEVERBOUNCE_API_KEY',
      'CUSTOM_VERIFIER_API_KEY',
      'VERIFIER_API_KEY',
      'EMAIL_VERIFICATION_API_KEY'
    ]);
    const cSmartlead = checkClientPropertyConfigured(prefix, ['SMARTLEAD_API_KEY']);
    const cInstantly = checkClientPropertyConfigured(prefix, ['INSTANTLY_API_KEY']);
    const cRelayUrl = checkClientPropertyConfigured(prefix, ['GMAIL_RELAY_URL']);
    const cRelaySec = checkClientPropertyConfigured(prefix, ['GMAIL_RELAY_SECRET']);
    const relayStatus = (cRelayUrl && cRelaySec)
      ? protectedMsg
      : ((cRelayUrl || cRelaySec) ? 'Incomplete (Set both _URL and _SECRET in Script Properties)' : '');
    const cMsTenantId = checkClientPropertyConfigured(prefix, ['MS_TENANT_ID']);
    const cMsClientId = checkClientPropertyConfigured(prefix, ['MS_CLIENT_ID']);
    const cMsClientSecret = checkClientPropertyConfigured(prefix, ['MS_CLIENT_SECRET']);

    const cRows = [
      [catLabel, prefix + 'GEMINI_API_KEY', cGemini ? protectedMsg : '', clientName + ' Gemini API key (add in Project Settings > Script Properties)'],
      [catLabel, prefix + 'OPENAI_API_KEY', cOpenAi ? protectedMsg : '', clientName + ' OpenAI API key (add in Project Settings > Script Properties)'],
      [catLabel, prefix + 'GOOGLE_SEARCH_GROUNDING', 'TRUE', 'Enable live Search Grounding for ' + clientName + ' (optional Script Property override)'],
      [catLabel, prefix + 'SERPER_API_KEY', cSerper ? protectedMsg : '', clientName + ' Serper.dev Google Search key (optional; add in Script Properties)'],
      [catLabel, prefix + 'SEARCHAPI_API_KEY', cSearchApiIo ? protectedMsg : '', clientName + ' SearchAPI.io Google Search key (optional; add in Script Properties)'],
      [catLabel, prefix + 'SERPAPI_API_KEY', cSerpApi ? protectedMsg : '', clientName + ' SerpApi Google Search key (optional; add in Script Properties)'],
      [catLabel, prefix + 'CUSTOM_SEARCH_API_KEY', cCustomSearch ? protectedMsg : '', clientName + ' Custom HTTPS Search key (optional; add in Script Properties)'],
      [catLabel, prefix + 'APOLLO_API_KEY', cApollo ? protectedMsg : '', clientName + ' Apollo.io API key (optional; add in Script Properties)'],
      [catLabel, prefix + 'HUNTER_API_KEY', cHunter ? protectedMsg : '', clientName + ' Hunter.io API key (optional; add in Script Properties)'],
      [catLabel, prefix + 'PDL_API_KEY', cPdl ? protectedMsg : '', clientName + ' People Data Labs API key (optional; add in Script Properties)'],
      [catLabel, prefix + 'CUSTOM_B2B_API_KEY', cCustomB2b ? protectedMsg : '', clientName + ' Custom HTTPS B2B DB key (optional; add in Script Properties)'],
      [catLabel, prefix + 'VERIFIER_API_KEY', cVerifier ? protectedMsg : '', clientName + ' verifier key (ZeroBounce / MillionVerifier / NeverBounce in Script Properties)'],
      [catLabel, prefix + 'SMARTLEAD_API_KEY', cSmartlead ? protectedMsg : '', clientName + ' Smartlead API key (add in Script Properties)'],
      [catLabel, prefix + 'INSTANTLY_API_KEY', cInstantly ? protectedMsg : '', clientName + ' Instantly API key (add in Script Properties)'],
      [catLabel, prefix + 'GMAIL_RELAY_URL', relayStatus, clientName + ' Google Workspace Relay (_URL and _SECRET in Script Properties)'],
      [catLabel, prefix + 'MS_TENANT_ID', cMsTenantId ? protectedMsg : '', clientName + ' Microsoft 365 Directory (Tenant) ID (add in Script Properties)'],
      [catLabel, prefix + 'MS_CLIENT_ID', cMsClientId ? protectedMsg : '', clientName + ' Microsoft 365 Application (Client) ID (add in Script Properties)'],
      [catLabel, prefix + 'MS_CLIENT_SECRET', cMsClientSecret ? protectedMsg : '', clientName + ' Microsoft 365 Client Secret (add in Script Properties)'],
      [catLabel, prefix + 'DAILY_SPEND_CAP_USD', '10.00', clientName + ' daily API spend limit in USD (editable)'],
      [catLabel, prefix + 'MIN_VERIFIER_CREDITS', '500', clientName + ' min verifier credits before alert (editable)'],
      [catLabel, prefix + 'DAILY_SEND_LIMIT', '25', clientName + ' max direct emails sent per day (editable)']
    ];

    cRows.forEach(function(r) {
      clientRows.push(r);
      const cleanK = r[1].toUpperCase().replace(/[^A-Z0-9]/g, '');
      categorySyncByKey[cleanK] = r[0];
      descriptionSyncByKey[cleanK] = r[3];
      if (r[1].indexOf('DAILY_SPEND_CAP_USD') < 0 &&
          r[1].indexOf('MIN_VERIFIER_CREDITS') < 0 &&
          r[1].indexOf('DAILY_SEND_LIMIT') < 0 &&
          r[1].indexOf('GOOGLE_SEARCH_GROUNDING') < 0) {
        secretValueByKey[cleanK] = r[2];
      }
      if (r[1].indexOf('DAILY_SPEND_CAP_USD') >= 0) {
        numericFormatByKey[cleanK] = '0.00';
      } else if (r[1].indexOf('MIN_VERIFIER_CREDITS') >= 0 || r[1].indexOf('DAILY_SEND_LIMIT') >= 0) {
        numericFormatByKey[cleanK] = '0';
      }
    });
  });

  const allTargetRows = localRows.concat(clientRows);

  if (sheet.getLastRow() <= 1) {
    sheet.getRange(2, 1, allTargetRows.length, 4).setValues(allTargetRows);
  } else {
    // Remove obsolete local duplicate EMAIL_VERIFICATION_API_KEY (superseded by VERIFIER_API_KEY)
    const preRows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    for (let i = preRows.length - 1; i >= 0; i--) {
      const rawKey = String(preRows[i][1] || '').trim().toUpperCase();
      if (rawKey === 'EMAIL_VERIFICATION_API_KEY') {
        sheet.deleteRow(i + 2);
      }
    }

    const lastR = sheet.getLastRow();
    const existingData = lastR > 1 ? sheet.getRange(2, 1, lastR - 1, 4).getValues() : [];
    const existingKeyList = [];

    for (let i = 0; i < existingData.length; i++) {
      const rowNum = i + 2;
      const cleanKey = String(existingData[i][1] || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      existingKeyList.push(cleanKey);

      if (categorySyncByKey[cleanKey]) {
        sheet.getRange(rowNum, 1).setValue(categorySyncByKey[cleanKey]);
      }
      if (Object.prototype.hasOwnProperty.call(secretValueByKey, cleanKey)) {
        sheet.getRange(rowNum, 3).setValue(secretValueByKey[cleanKey]);
      }
      if (descriptionSyncByKey[cleanKey]) {
        sheet.getRange(rowNum, 4).setValue(descriptionSyncByKey[cleanKey]);
      }
    }

    allTargetRows.forEach(function(row) {
      const cleanKey = row[1].toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (existingKeyList.indexOf(cleanKey) < 0) {
        sheet.appendRow(row);
        existingKeyList.push(cleanKey);
      }
    });
  }

  const agentKeyDropdowns = {
    'PRIMARYAIPROVIDER': ['GEMINI', 'OPENAI'],
    'GEMINIMODEL': [
      'gemini-helium', 'gemini-4-hydrogen', 'gemini-4-neon', 'gemini-4-argon', 'gemini-4-carbon',
      'gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gemini-2.5-flash'
    ],
    'OPENAIMODEL': ['gpt-4o', 'gpt-4o-mini', 'gpt-4.1', 'o1-mini'],
    'GOOGLESEARCHGROUNDING': ['TRUE', 'FALSE'],
    'VERIFIERPROVIDER': ['ZeroBounce', 'MillionVerifier', 'NeverBounce', 'Custom HTTPS', 'None']
  };

  const finalLastR = sheet.getLastRow();
  if (finalLastR > 1) {
    const finalKeys = sheet.getRange(2, 2, finalLastR - 1, 1).getValues();
    for (let r = 0; r < finalKeys.length; r++) {
      const rawKey = String(finalKeys[r][0] || '').trim().toUpperCase();
      const cleanK = rawKey.replace(/[^A-Z0-9]/g, '');
      const valCell = sheet.getRange(r + 2, 3);

      if (agentKeyDropdowns[cleanK]) {
        applyDropdownToRange(valCell, agentKeyDropdowns[cleanK], false);
      } else if ((rawKey.indexOf('CLIENT_') === 0 && rawKey.indexOf('GOOGLESEARCHGROUNDING') >= 0) || cleanK.endsWith('GOOGLESEARCHGROUNDING')) {
        applyDropdownToRange(valCell, ['TRUE', 'FALSE'], false);
      }

      if (numericFormatByKey[cleanK]) {
        valCell.setNumberFormat(numericFormatByKey[cleanK]);
      }
    }
  }

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 310);
  sheet.setColumnWidth(3, 300);
  sheet.setColumnWidth(4, 440);

  filterAgentSettingsByClient_(spreadsheet, activeClientOverride);
}

/**
 * Filters "Agent Settings" Column A (Category) to show only the active Client / Owner's block.
 */
function filterAgentSettingsByClient_(ss, explicitClientName) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = spreadsheet.getSheetByName('Agent Settings');
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getLastColumn() < 4) return;

  let clientName = String(explicitClientName || '').trim();
  if (!clientName) {
    const cfgSheet = spreadsheet.getSheetByName('Campaign Configuration');
    if (cfgSheet && cfgSheet.getLastRow() > 1) {
      const cfgData = cfgSheet.getDataRange().getValues();
      for (let r = 1; r < cfgData.length; r++) {
        const k = String(cfgData[r][0] || '').trim().toUpperCase();
        if (k === 'DEPARTMENT' && cfgData[r][1]) {
          clientName = String(cfgData[r][1]).trim();
          break;
        }
      }
    }
  }
  if (!clientName) {
    const dashSheet = spreadsheet.getSheetByName('Dashboard');
    if (dashSheet && dashSheet.getLastRow() >= 6) {
      const b6 = String(dashSheet.getRange('B6').getValue() || '').trim();
      if (b6 && b6 !== 'None' && b6 !== 'Standby') clientName = b6;
    }
  }
  clientName = clientName || 'Growth Target';

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  let filter = sheet.getFilter();
  if (filter) {
    const fRange = filter.getRange();
    if (fRange.getRow() !== 1 || fRange.getLastRow() < lastRow || fRange.getLastColumn() < lastCol) {
      filter.remove();
      filter = null;
    }
  }
  if (!filter) {
    filter = sheet.getRange(1, 1, lastRow, lastCol).createFilter();
  }

  const catValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const isLocal = isSetupLocalBrand_(clientName);
  const targetClientCat = ('Client: ' + clientName).toLowerCase();

  let hasMatchingRows = false;
  const hiddenValues = [];
  const seenHidden = {};

  for (let i = 0; i < catValues.length; i++) {
    const cat = String(catValues[i][0] || '').trim();
    if (!cat) continue;
    const lowerCat = cat.toLowerCase();
    const isClientCat = lowerCat.indexOf('client:') === 0;

    const shouldShow = isLocal ? !isClientCat : (lowerCat === targetClientCat);
    if (shouldShow) {
      hasMatchingRows = true;
    } else if (!seenHidden[cat]) {
      hiddenValues.push(cat);
      seenHidden[cat] = true;
    }
  }

  if (hasMatchingRows && hiddenValues.length > 0) {
    const criteria = SpreadsheetApp.newFilterCriteria()
      .setHiddenValues(hiddenValues)
      .build();
    filter.setColumnFilterCriteria(1, criteria);
  } else {
    filter.removeColumnFilterCriteria(1);
  }
}

/**
 * Initializes and Formats "API_Usage_Log" Tab (Tab 4)
 */
function setupApiUsageLogTab(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const sheet = getOrCreateSheet(spreadsheet, 'API_Usage_Log');
  const headers = [
    'Timestamp', 'Campaign ID', 'Service Name', 'Operation', 'HTTP Status',
    'Input Tokens / Units', 'Output Tokens', 'Est. Cost ($)', 'Status', 'Details / Error'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }

  styleHeaderRow(sheet);
  sheet.getRange('A2:A5000').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 160);
  sheet.setColumnWidth(5, 90);
  sheet.setColumnWidth(6, 140);
  sheet.setColumnWidth(7, 130);
  sheet.setColumnWidth(8, 110);
  sheet.setColumnWidth(9, 100);
  sheet.setColumnWidth(10, 260);
}

/**
 * Adds concise tooltip notes to key status, configuration, cooldown, and compliance headers.
 */
function applyWorkflowHeaderNotes_(ss) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return;

  const notesBySheet = {
    'Company Database': {
      'Status': 'Agent 2 two-field handoff gate (part 1 of 2): rows must be "Qualified" here AND "Accepted" in Company Intelligence "Human Review Status" before entering Persona Mapper. "Needs Review" and "Disqualified" are skipped (all rows still count toward Discovery Limit).',
      'Persona Mapping Status': 'Auto-updated by Persona Mapper (YYYY-MM-DD | N Personas, 0 Personas, or Failed Run). First completed "0 Personas" run enters a 30-day cooldown, then retries once; if the post-cooldown retry still yields 0 personas, it marks "Stopped after retry" and stops permanently. "Failed Run" rows (errors or malformed/invalid AI responses) retry on the next run. Clear this cell to re-map anytime.'
    },
    'Company Intelligence': {
      'Business Triggers': 'Company-specific business-need evidence matching the campaign\'s Manual Business Needs & Triggers ("Not found" when no company-specific evidence exists).',
      'Verification Status': 'Evidence grounding check only (independent of score qualification and Human Review Status): Verified (grounded in B2B DB, Search API, or AI citations) or Needs review / Unverified. Not overwritten by score disqualification or human approval.',
      'Human Review Status': 'Agent 2 two-field handoff gate (part 2 of 2): starts as "Pending" until an operator sets "Accepted" (or runs "Approve Selected Companies"). Synced bi-directionally with Company Database "Status" without altering "Verification Status". Both Company Database.Status = "Qualified" AND Human Review Status = "Accepted" are required for Persona Mapper.'
    },
    'Persona Leads': {
      'Signal Date': 'ISO date (YYYY-MM-DD). Compared against Evidence Period Months; signals older than the lookback window are downgraded.',
      'Review Status': 'Synced bi-directionally with Prospect Review Queue ("Ready for Outreach", "Needs Review", "Approved", "Rejected").',
      'Email Verification Status': 'Only valid/catch-all/risky emails can be approved; "unverified" and "invalid" emails are blocked from approval and outreach.'
    },
    'Persona Mapper Settings': {
      'Weight Business Need Fit': 'Business Need Fit percentage weight (0-100, default 60). Business Need Fit + ICP Fit must total 100.',
      'Weight ICP Fit': 'ICP Fit percentage weight (0-100, default 40). Business Need Fit + ICP Fit must total 100.',
      'Minimum Persona Confidence': 'Numeric 0-100 Persona Fit threshold (or High/Medium rank). Enforced before spending enrichment/verification credits.',
      'Minimum Email Priority Score': 'Numeric 0-100 Priority Score threshold required before staging a lead into Prospect Review Queue.',
      'Human Approval Required': 'Legacy policy flag (locked TRUE): Approved status in Prospect Review Queue is always required before dispatch.',
      'Auto Send Enabled': 'Legacy policy flag (locked FALSE): automatic sending is disabled — dispatch always runs manually from the Studio menu.',
      'Search Provider': 'Synced from Campaign Config JSON (Read/editable view of active Search API provider).',
      'B2B DB Provider': 'Synced from Campaign Config JSON (Read/editable view of active B2B Database provider).',
      'Sender Email': 'Synced from Campaign Config JSON (Custom From address for outreach dispatch).',
      'Personas Per Company': 'Max decision-makers mapped per company (1-5; default 2).'
    },
    'Prospect Review Queue': {
      'Review Status': 'Human triage state ("Needs Review", "Approved", "Rejected"). Only "Approved" rows are eligible for draft/send.',
      'Human Approval Status': 'Blocks approval for invalid, suppressed, role-based, or "unverified" emails. Catch-all/risky rows require confirmation.',
      'Send Status': 'Outreach lifecycle: Queued -> Draft Created / Sent / Pushed to Sequencer / Suppressed - Not Sent / Draft Failed.',
      'Email Verification Date': 'ISO date (YYYY-MM-DD). Emails verified >90 days ago must be re-verified before sending.',
      'Jurisdiction': 'Auto-derived from Company Country when known (e.g., Canada (CASL), USA (CAN-SPAM), UK (UK GDPR / PECR), EU (GDPR), or Unknown if missing).',
      'Lawful Basis / Provenance': 'Contact sourcing provenance from email discovery (e.g., Public Web Source, B2B Database, Pattern Match, or Unknown / Not Found).',
      'Sequence Step': '0 = Email 1 not sent yet; 1 = Email 1 sent; 2 = Follow-Up 1 (Email 2) sent; 3 = Final Email (Email 3) sent.',
      'Sequence Status': 'Follow-up sequence state updated automatically on Deliverability Sync & draft creation (Email 1-3 are Drafts Only). Out-of-office pauses temporarily; human replies stop sequence and notify you without assuming "Sales Qualified".',
      'Next Follow-Up Due': 'ISO date (YYYY-MM-DD) when the next follow-up draft (Email 2 or Email 3) is due. Blank while awaiting Email 1 or when stopped/suppressed/completed.',
      'Reply / Sequence Note': 'Short status explanation (e.g., Email 1 sent date, OOO auto-reply pause date, or reply classification summary).'
    },
    'Lists & Settings': {
      'List name': 'Client - Account rows stay pinned at top. Suppression rows block matching domains/emails.',
      'Client Scope': '"Global" applies across all clients (e.g., hard bounces / invalid emails). Specific client names scope opt-outs/competitors per client.',
      'Reason / Source': 'Audit reason (e.g., ZeroBounce invalid, Hard Bounce 550 5.1.1, Opt-Out Reply).',
      'Date Added': 'ISO date (YYYY-MM-DD) when the entry was recorded.'
    }
  };

  Object.keys(notesBySheet).forEach(function(sheetName) {
    const sh = spreadsheet.getSheetByName(sheetName);
    if (!sh || sh.getLastColumn() < 1) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim();
    });
    const sheetNotes = notesBySheet[sheetName];
    Object.keys(sheetNotes).forEach(function(hdr) {
      const idx = headers.indexOf(hdr);
      if (idx >= 0) {
        sh.getRange(1, idx + 1).setNote(sheetNotes[hdr]);
      }
    });
  });

  const dash = spreadsheet.getSheetByName('Dashboard');
  if (dash && dash.getLastRow() >= 11) {
    dash.getRange('A8').setNote('Live COUNTIFS counting Company Database rows with Status = "Qualified" for the active Campaign ID.');
    dash.getRange('A9').setNote('Live COUNTIFS counting Persona Leads for the active Campaign ID.');
    dash.getRange('A10').setNote('Live COUNTIFS counting Draft Created / Sent / Pushed to Sequencer rows in Prospect Review Queue.');
    dash.getRange('A11').setNote('Live COUNTIFS counting Rejected / Suppressed / Failed-Compliance rows in Prospect Review Queue.');
  }
}

/**
 * Helper: Applies high-contrast navy on light blue header styling
 */
function styleHeaderRow(sheet) {
  if (sheet && sheet.getLastColumn() > 0) {
    sheet.getRange(1, 1, 1, sheet.getLastColumn())
      .setFontWeight('bold')
      .setFontColor('#174ea6')
      .setBackground('#e8f0fe')
      .setBorder(true, true, true, true, true, true, '#dadce0', SpreadsheetApp.BorderStyle.SOLID);
    sheet.setFrozenRows(1);
  }
}

/**
 * Helper: Converts a 1-based column number (e.g. 46) into an A1 column letter (e.g. "AT").
 */
function colIndexToA1Letter_(colNum) {
  let n = Number(colNum) || 0;
  let letter = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

/**
 * Helper: Builds and applies a Google Sheets Data Validation Dropdown to a Range
 */
function applyDropdownToRange(range, items, allowInvalid) {
  if (!range) return;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(items, true)
    .setAllowInvalid(allowInvalid === true)
    .build();
  range.setDataValidation(rule);
}

/**
 * Safe Helper: Gets existing sheet or creates it with automatic spreadsheet resolution.
 */
function getOrCreateSheet(ss, name) {
  const spreadsheet = ss || getSetupSpreadsheet_();
  if (!spreadsheet) return null;
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
  }
  return sheet;
}