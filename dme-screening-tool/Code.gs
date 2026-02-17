/**
 * DME Screening Tool — Google Apps Script
 * =========================================
 * Automated prospecting system for identifying DME business acquisition targets
 * in the Greater Denver metro area.
 *
 * DEPLOYMENT:
 *   1. Create a new Google Sheet
 *   2. Extensions > Apps Script
 *   3. Copy all .gs files into the Apps Script editor
 *   4. Run  setupEntireSheet()  from the menu (or the script editor)
 *   5. Authorize when prompted
 *
 * After setup the custom menu "DME Screening Tool" appears in the sheet.
 */

// ─── Constants ────────────────────────────────────────────────────────────────

var SHEET_NAMES = {
  MASTER:       'Master DME Target List',
  HIGH_PRIORITY:'High Priority Targets',
  OUTREACH:     'Outreach Queue',
  INTEL:        'Market Intelligence',
  PIPELINE:     'Deal Pipeline'
};

// Column letters mapped to 1-based indices for the Master sheet
var COL = {
  COMPANY_NAME:        1,
  OWNER_NAME:          2,
  OWNER_AGE:           3,
  YEARS_IN_BUSINESS:   4,
  PRIMARY_PHONE:       5,
  OWNER_CELL:          6,
  EMAIL:               7,
  BUSINESS_ADDRESS:    8,
  CITY:                9,
  STATE:              10,
  ZIP:                11,
  WEBSITE:            12,
  DME_CATEGORY:       13,
  BUSINESS_MODEL:     14,
  EST_REVENUE:        15,
  NUM_EMPLOYEES:      16,
  NUM_LOCATIONS:      17,
  MEDICARE_CERTIFIED: 18,
  ACCREDITED:         19,
  RETIREMENT_IND:     20,
  ACQ_READINESS:      21,
  COMPETITIVE_ADV:    22,
  LEAD_STATUS:        23,
  PRIORITY:           24,
  VALUATION_NOTES:    25,
  CONTACT_NOTES:      26,
  DATE_ADDED:         27,
  LAST_CONTACT:       28,
  NEXT_ACTION_DATE:   29,
  FOLLOW_UP:          30,
  AUTO_CATEGORY:      31,
  ACQ_SCORE:          32,
  DAYS_SINCE_CONTACT: 33,
  ALERT_FLAGS:        34,
  COMPETITOR_PROX:    35,
  MEDICARE_SUPPLIER:  36,
  BBB_RATING:         37,
  ONLINE_REP:         38,
  LINKEDIN_PRESENCE:  39
};

var TOTAL_COLS = 39;

// ─── Dropdown option lists ────────────────────────────────────────────────────

var DROPDOWNS = {
  OWNER_AGE: ['Under 50', '50-59', '60-65', '66-70', '70+', 'Unknown'],
  DME_CATEGORY: [
    'Full-Line HME', 'Respiratory/Oxygen', 'Mobility/Wheelchairs',
    'CPAP/Sleep', 'Wound Care', 'Orthotics/Prosthetics', 'Pediatric DME', 'Other'
  ],
  BUSINESS_MODEL: [
    'Retail Storefront', 'Delivery-Based', 'Insurance/Medicare Only',
    'Cash Pay', 'Mixed'
  ],
  EST_REVENUE: [
    'Under $500k', '$500k-$1M', '$1M-$3M', '$3M-$5M', '$5M+', 'Unknown'
  ],
  ACQ_READINESS: [
    'Hot - Actively Looking', 'Warm - Open to Discussion',
    'Cold - No Signals', 'Unknown'
  ],
  LEAD_STATUS: [
    'New Prospect', 'Researched', 'Ready to Outreach',
    'Initial Contact Made', 'In Discussion', 'Not Interested',
    'Deal Dead', 'Acquired'
  ],
  PRIORITY: ['High', 'Medium', 'Low'],
  FOLLOW_UP: [
    'Phone Call', 'Email', 'LinkedIn', 'Mail Letter',
    'Referral Introduction', 'Wait & Monitor'
  ],
  BBB_RATING: ['A+', 'A', 'A-', 'B+', 'B', 'B-', 'C+', 'C', 'C-', 'D', 'F', 'NR', 'Unknown'],
  LINKEDIN_PRESENCE: ['Yes - Active', 'Yes - Inactive', 'No Profile', 'Unknown']
};

// ─── Menu ─────────────────────────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('DME Screening Tool')
    .addItem('Run Full Setup', 'setupEntireSheet')
    .addSeparator()
    .addItem('Refresh High Priority Tab', 'refreshHighPriority')
    .addItem('Refresh Outreach Queue', 'refreshOutreachQueue')
    .addItem('Refresh Deal Pipeline', 'refreshDealPipeline')
    .addItem('Refresh Market Intelligence', 'refreshMarketIntelligence')
    .addSeparator()
    .addItem('Refresh All Tabs', 'refreshAllTabs')
    .addSeparator()
    .addItem('Run Daily Alerts Check', 'checkAlerts')
    .addItem('Send Reminder Emails', 'sendTodayReminders')
    .addItem('Recalculate Scores', 'recalculateAllScores')
    .addToUi();
}

// ─── Master Setup ─────────────────────────────────────────────────────────────

function setupEntireSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Master sheet
  var master = getOrCreateSheet_(ss, SHEET_NAMES.MASTER);
  setupMasterHeaders_(master);
  applyDataValidation_(master);
  applyConditionalFormatting_(master);
  insertMasterFormulas_(master);

  // 2. High Priority
  var hp = getOrCreateSheet_(ss, SHEET_NAMES.HIGH_PRIORITY);
  setupHighPriorityHeaders_(hp);

  // 3. Outreach Queue
  var oq = getOrCreateSheet_(ss, SHEET_NAMES.OUTREACH);
  setupOutreachHeaders_(oq);

  // 4. Market Intelligence
  var mi = getOrCreateSheet_(ss, SHEET_NAMES.INTEL);
  buildMarketIntelligence_(mi, master);

  // 5. Deal Pipeline
  var dp = getOrCreateSheet_(ss, SHEET_NAMES.PIPELINE);
  setupDealPipelineHeaders_(dp);

  // Populate filtered tabs
  refreshHighPriority();
  refreshOutreachQueue();
  refreshDealPipeline();

  // Install triggers
  installTriggers_();

  SpreadsheetApp.getUi().alert('DME Screening Tool setup complete!');
}

// ─── Utility: get or create sheet ────────────────────────────────────────────

function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}
