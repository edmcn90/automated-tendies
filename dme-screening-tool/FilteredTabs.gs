/**
 * FilteredTabs.gs — High Priority Targets, Outreach Queue, Deal Pipeline
 *
 * These tabs are refreshed from the Master sheet on demand or via triggers.
 */

// ─── High Priority Targets ───────────────────────────────────────────────────

var HP_HEADERS = [
  'Company Name', 'Owner Name(s)', 'Owner Age Range', 'Years in Business',
  'DME Category', 'Retirement Indicators', 'Acquisition Readiness',
  'Acquisition Score', 'Auto-Category', 'Primary Phone', 'Email',
  'City', 'Lead Status', 'Contact Notes', 'Last Contact Date', 'Next Action Date'
];

// Master column indices for each HP header (1-based)
var HP_COL_MAP = [
  COL.COMPANY_NAME, COL.OWNER_NAME, COL.OWNER_AGE, COL.YEARS_IN_BUSINESS,
  COL.DME_CATEGORY, COL.RETIREMENT_IND, COL.ACQ_READINESS,
  COL.ACQ_SCORE, COL.AUTO_CATEGORY, COL.PRIMARY_PHONE, COL.EMAIL,
  COL.CITY, COL.LEAD_STATUS, COL.CONTACT_NOTES, COL.LAST_CONTACT, COL.NEXT_ACTION_DATE
];

function setupHighPriorityHeaders_(sheet) {
  sheet.clear();
  var headerRange = sheet.getRange(1, 1, 1, HP_HEADERS.length);
  headerRange.setValues([HP_HEADERS]);
  headerRange
    .setBackground('#b71c1c')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setFrozenRows(1);

  // Column widths
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 220);
  sheet.setColumnWidth(7, 170);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 180);
  sheet.setColumnWidth(10, 130);
  sheet.setColumnWidth(11, 200);
  sheet.setColumnWidth(12, 120);
  sheet.setColumnWidth(13, 140);
  sheet.setColumnWidth(14, 250);
  sheet.setColumnWidth(15, 110);
  sheet.setColumnWidth(16, 110);
}

function refreshHighPriority() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  var hp = ss.getSheetByName(SHEET_NAMES.HIGH_PRIORITY);
  if (!master || !hp) return;

  // Clear data rows
  if (hp.getLastRow() > 1) {
    hp.getRange(2, 1, hp.getLastRow() - 1, HP_HEADERS.length).clearContent();
  }

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var results = [];

  data.forEach(function(row) {
    var companyName = row[COL.COMPANY_NAME - 1];
    if (!companyName) return;

    var priority = row[COL.PRIORITY - 1];
    var readiness = row[COL.ACQ_READINESS - 1];

    // Filter: Priority = High AND (Readiness = Hot or Warm)
    if (priority === 'High' &&
        (readiness === 'Hot - Actively Looking' || readiness === 'Warm - Open to Discussion')) {
      var outRow = HP_COL_MAP.map(function(colIdx) { return row[colIdx - 1]; });
      results.push(outRow);
    }
  });

  if (results.length === 0) return;

  // Sort: by retirement indicator count (desc), then years in business (desc)
  results.sort(function(a, b) {
    // Index 5 = Retirement Indicators, Index 3 = Years in Business
    var aCount = a[5] ? a[5].toString().split(',').length : 0;
    var bCount = b[5] ? b[5].toString().split(',').length : 0;
    if (bCount !== aCount) return bCount - aCount;
    var aYears = parseInt(a[3]) || 0;
    var bYears = parseInt(b[3]) || 0;
    return bYears - aYears;
  });

  hp.getRange(2, 1, results.length, HP_HEADERS.length).setValues(results);

  // Apply light red background for rows
  hp.getRange(2, 1, results.length, HP_HEADERS.length).setBackground('#fff3f0');
}

// ─── Outreach Queue ───────────────────────────────────────────────────────────

var OQ_HEADERS = [
  'Company Name', 'Owner Name(s)', 'Primary Phone', 'Email',
  'DME Category', 'Priority Level', 'Acquisition Readiness',
  'Why Targeting (Auto-Category)', 'Follow-Up Strategy', 'Next Action Date', 'Contact Notes'
];

var OQ_COL_MAP = [
  COL.COMPANY_NAME, COL.OWNER_NAME, COL.PRIMARY_PHONE, COL.EMAIL,
  COL.DME_CATEGORY, COL.PRIORITY, COL.ACQ_READINESS,
  COL.AUTO_CATEGORY, COL.FOLLOW_UP, COL.NEXT_ACTION_DATE, COL.CONTACT_NOTES
];

function setupOutreachHeaders_(sheet) {
  sheet.clear();
  var headerRange = sheet.getRange(1, 1, 1, OQ_HEADERS.length);
  headerRange.setValues([OQ_HEADERS]);
  headerRange
    .setBackground('#1b5e20')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setFrozenRows(1);

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 170);
  sheet.setColumnWidth(8, 200);
  sheet.setColumnWidth(9, 140);
  sheet.setColumnWidth(10, 110);
  sheet.setColumnWidth(11, 250);
}

function refreshOutreachQueue() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  var oq = ss.getSheetByName(SHEET_NAMES.OUTREACH);
  if (!master || !oq) return;

  if (oq.getLastRow() > 1) {
    oq.getRange(2, 1, oq.getLastRow() - 1, OQ_HEADERS.length).clearContent();
  }

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var results = [];

  data.forEach(function(row) {
    if (!row[COL.COMPANY_NAME - 1]) return;
    if (row[COL.LEAD_STATUS - 1] === 'Ready to Outreach') {
      var outRow = OQ_COL_MAP.map(function(colIdx) { return row[colIdx - 1]; });
      results.push(outRow);
    }
  });

  if (results.length === 0) return;

  // Sort by priority: High > Medium > Low
  var prioOrder = { 'High': 1, 'Medium': 2, 'Low': 3 };
  results.sort(function(a, b) {
    return (prioOrder[a[5]] || 4) - (prioOrder[b[5]] || 4);
  });

  oq.getRange(2, 1, results.length, OQ_HEADERS.length).setValues(results);
}

// ─── Deal Pipeline ────────────────────────────────────────────────────────────

var DP_HEADERS = [
  'Company Name', 'Owner Name(s)', 'DME Category', 'Est. Revenue Range',
  'Num Locations', 'Valuation Notes', 'Lead Status', 'Acquisition Score',
  'Last Contact Date', 'Next Action Date', 'Follow-Up Strategy',
  'Contact Notes', 'Competitive Advantage'
];

var DP_COL_MAP = [
  COL.COMPANY_NAME, COL.OWNER_NAME, COL.DME_CATEGORY, COL.EST_REVENUE,
  COL.NUM_LOCATIONS, COL.VALUATION_NOTES, COL.LEAD_STATUS, COL.ACQ_SCORE,
  COL.LAST_CONTACT, COL.NEXT_ACTION_DATE, COL.FOLLOW_UP,
  COL.CONTACT_NOTES, COL.COMPETITIVE_ADV
];

function setupDealPipelineHeaders_(sheet) {
  sheet.clear();
  var headerRange = sheet.getRange(1, 1, 1, DP_HEADERS.length);
  headerRange.setValues([DP_HEADERS]);
  headerRange
    .setBackground('#4a148c')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setFrozenRows(1);

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 90);
  sheet.setColumnWidth(6, 220);
  sheet.setColumnWidth(7, 140);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 110);
  sheet.setColumnWidth(10, 110);
  sheet.setColumnWidth(11, 140);
  sheet.setColumnWidth(12, 250);
  sheet.setColumnWidth(13, 250);
}

function refreshDealPipeline() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  var dp = ss.getSheetByName(SHEET_NAMES.PIPELINE);
  if (!master || !dp) return;

  if (dp.getLastRow() > 1) {
    dp.getRange(2, 1, dp.getLastRow() - 1, DP_HEADERS.length).clearContent();
  }

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var results = [];

  data.forEach(function(row) {
    if (!row[COL.COMPANY_NAME - 1]) return;
    var status = row[COL.LEAD_STATUS - 1];
    if (status === 'In Discussion' || status === 'Initial Contact Made') {
      var outRow = DP_COL_MAP.map(function(colIdx) { return row[colIdx - 1]; });
      results.push(outRow);
    }
  });

  if (results.length === 0) return;

  // Sort by score desc
  results.sort(function(a, b) {
    return (parseInt(b[7]) || 0) - (parseInt(a[7]) || 0);
  });

  dp.getRange(2, 1, results.length, DP_HEADERS.length).setValues(results);
}

// ─── Refresh All ──────────────────────────────────────────────────────────────

function refreshAllTabs() {
  refreshHighPriority();
  refreshOutreachQueue();
  refreshDealPipeline();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  var mi = ss.getSheetByName(SHEET_NAMES.INTEL);
  if (master && mi) buildMarketIntelligence_(mi, master);
  SpreadsheetApp.getUi().alert('All tabs refreshed.');
}
