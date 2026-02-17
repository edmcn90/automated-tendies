/**
 * MasterSheet.gs — Header setup, data validation, conditional formatting
 */

// ─── Headers ──────────────────────────────────────────────────────────────────

var MASTER_HEADERS = [
  'Company Name',             // A
  'Owner Name(s)',            // B
  'Owner Age Range',          // C
  'Years in Business',        // D
  'Primary Phone',            // E
  'Owner Cell/Direct',        // F
  'Email',                    // G
  'Business Address',         // H
  'City',                     // I
  'State',                    // J
  'ZIP Code',                 // K
  'Website',                  // L
  'DME Category',             // M
  'Business Model',           // N
  'Est. Revenue Range',       // O
  'Num Employees',            // P
  'Num Locations',            // Q
  'Medicare/Medicaid Cert.',  // R  (checkbox)
  'Accredited (ACHC/JCAHO/CHAP)', // S  (checkbox)
  'Retirement Indicators',    // T
  'Acquisition Readiness',    // U
  'Competitive Advantage',    // V
  'Lead Status',              // W
  'Priority Level',           // X
  'Valuation Notes',          // Y
  'Contact Notes',            // Z
  'Date Added',               // AA
  'Last Contact Date',        // AB
  'Next Action Date',         // AC
  'Follow-Up Strategy',       // AD
  'Auto-Category Flag',       // AE  (formula)
  'Acquisition Score (0-100)',// AF  (formula)
  'Days Since Contact',       // AG  (formula)
  'Alert Flags',              // AH  (formula)
  'Competitor Proximity',     // AI
  'Medicare Supplier #',      // AJ
  'BBB Rating',               // AK
  'Online Rep (Avg Stars)',   // AL
  'LinkedIn Presence'         // AM
];

function setupMasterHeaders_(sheet) {
  sheet.clear();

  // Write headers
  var headerRange = sheet.getRange(1, 1, 1, MASTER_HEADERS.length);
  headerRange.setValues([MASTER_HEADERS]);

  // Style header row
  headerRange
    .setBackground('#1a237e')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment('middle');

  // Freeze header
  sheet.setFrozenRows(1);

  // Set column widths
  var widths = {
    1: 200,  // Company Name
    2: 160,  // Owner Name
    3: 110,  // Owner Age Range
    4: 100,  // Years in Business
    5: 130,  // Primary Phone
    6: 130,  // Owner Cell
    7: 200,  // Email
    8: 200,  // Business Address
    9: 120,  // City
    10: 50,  // State
    11: 70,  // ZIP
    12: 180, // Website
    13: 150, // DME Category
    14: 150, // Business Model
    15: 130, // Est Revenue
    16: 90,  // Num Employees
    17: 90,  // Num Locations
    18: 120, // Medicare Cert
    19: 150, // Accredited
    20: 200, // Retirement Indicators
    21: 170, // Acq Readiness
    22: 250, // Competitive Advantage
    23: 140, // Lead Status
    24: 90,  // Priority
    25: 200, // Valuation Notes
    26: 250, // Contact Notes
    27: 100, // Date Added
    28: 110, // Last Contact
    29: 110, // Next Action Date
    30: 140, // Follow-Up Strategy
    31: 180, // Auto-Category
    32: 120, // Acq Score
    33: 110, // Days Since Contact
    34: 200, // Alert Flags
    35: 120, // Competitor Prox
    36: 140, // Medicare Supplier #
    37: 90,  // BBB Rating
    38: 120, // Online Rep
    39: 120  // LinkedIn
  };

  for (var col in widths) {
    sheet.setColumnWidth(parseInt(col), widths[col]);
  }

  // Set default State = "CO" for 500 rows
  sheet.getRange(2, COL.STATE, 500, 1).setValue('CO');

  // Format date columns
  sheet.getRange(2, COL.DATE_ADDED, 500, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, COL.LAST_CONTACT, 500, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, COL.NEXT_ACTION_DATE, 500, 1).setNumberFormat('yyyy-mm-dd');

  // Checkboxes for Medicare/Medicaid and Accredited
  sheet.getRange(2, COL.MEDICARE_CERTIFIED, 500, 1).insertCheckboxes();
  sheet.getRange(2, COL.ACCREDITED, 500, 1).insertCheckboxes();

  // Protect formula columns
  var formulaCols = [COL.AUTO_CATEGORY, COL.ACQ_SCORE, COL.DAYS_SINCE_CONTACT, COL.ALERT_FLAGS];
  formulaCols.forEach(function(c) {
    sheet.getRange(1, c, 1, 1).setBackground('#e8eaf6').setNote('Auto-calculated — do not edit');
  });
}

// ─── Data Validation ──────────────────────────────────────────────────────────

function applyDataValidation_(sheet) {
  var rows = 500; // pre-size validation

  // Helper to build dropdown rule
  function dropdown(list) {
    return SpreadsheetApp.newDataValidation()
      .requireValueInList(list, true)
      .setAllowInvalid(false)
      .build();
  }

  // Dropdowns
  sheet.getRange(2, COL.OWNER_AGE, rows, 1).setDataValidation(dropdown(DROPDOWNS.OWNER_AGE));
  sheet.getRange(2, COL.DME_CATEGORY, rows, 1).setDataValidation(dropdown(DROPDOWNS.DME_CATEGORY));
  sheet.getRange(2, COL.BUSINESS_MODEL, rows, 1).setDataValidation(dropdown(DROPDOWNS.BUSINESS_MODEL));
  sheet.getRange(2, COL.EST_REVENUE, rows, 1).setDataValidation(dropdown(DROPDOWNS.EST_REVENUE));
  sheet.getRange(2, COL.ACQ_READINESS, rows, 1).setDataValidation(dropdown(DROPDOWNS.ACQ_READINESS));
  sheet.getRange(2, COL.LEAD_STATUS, rows, 1).setDataValidation(dropdown(DROPDOWNS.LEAD_STATUS));
  sheet.getRange(2, COL.PRIORITY, rows, 1).setDataValidation(dropdown(DROPDOWNS.PRIORITY));
  sheet.getRange(2, COL.FOLLOW_UP, rows, 1).setDataValidation(dropdown(DROPDOWNS.FOLLOW_UP));
  sheet.getRange(2, COL.BBB_RATING, rows, 1).setDataValidation(dropdown(DROPDOWNS.BBB_RATING));
  sheet.getRange(2, COL.LINKEDIN_PRESENCE, rows, 1).setDataValidation(dropdown(DROPDOWNS.LINKEDIN_PRESENCE));

  // City dropdown — Denver metro cities
  var denverCities = [
    'Denver', 'Aurora', 'Lakewood', 'Arvada', 'Thornton', 'Westminster',
    'Centennial', 'Highlands Ranch', 'Littleton', 'Englewood', 'Boulder',
    'Longmont', 'Broomfield', 'Commerce City', 'Northglenn', 'Brighton',
    'Parker', 'Castle Rock', 'Golden', 'Federal Heights', 'Wheat Ridge',
    'Sheridan', 'Greenwood Village', 'Cherry Hills Village', 'Other'
  ];
  sheet.getRange(2, COL.CITY, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(denverCities, true)
      .setAllowInvalid(true) // allow cities not in list
      .build()
  );

  // Phone format validation (E and F) — regex XXX-XXX-XXXX or empty
  var phoneRule = SpreadsheetApp.newDataValidation()
    .requireTextMatchesPattern('^(\\d{3}-\\d{3}-\\d{4})?$')
    .setHelpText('Format: XXX-XXX-XXXX')
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.PRIMARY_PHONE, rows, 1).setDataValidation(phoneRule);
  sheet.getRange(2, COL.OWNER_CELL, rows, 1).setDataValidation(phoneRule);

  // Email validation
  var emailRule = SpreadsheetApp.newDataValidation()
    .requireTextMatchesPattern('^([a-zA-Z0-9._%+\\-]+@[a-zA-Z0-9.\\-]+\\.[a-zA-Z]{2,})?$')
    .setHelpText('Enter a valid email address')
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.EMAIL, rows, 1).setDataValidation(emailRule);

  // Years in Business — must be number > 0
  var yibRule = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThan(0)
    .setHelpText('Must be a number greater than 0')
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.YEARS_IN_BUSINESS, rows, 1).setDataValidation(yibRule);

  // Num Employees — must be number >= 0
  var empRule = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.NUM_EMPLOYEES, rows, 1).setDataValidation(empRule);

  // Num Locations — must be number >= 1
  var locRule = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(1)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.NUM_LOCATIONS, rows, 1).setDataValidation(locRule);

  // Online Rep — number between 0 and 5
  var repRule = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0, 5)
    .setHelpText('Google review average 0-5 stars')
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.ONLINE_REP, rows, 1).setDataValidation(repRule);

  // Competitor Proximity — number >= 0
  var proxRule = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0)
    .setHelpText('Number of DME competitors within 5 miles')
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.COMPETITOR_PROX, rows, 1).setDataValidation(proxRule);
}

// ─── Conditional Formatting ───────────────────────────────────────────────────

function applyConditionalFormatting_(sheet) {
  // Clear existing rules
  sheet.clearConditionalFormatRules();
  var rules = [];
  var maxRow = 501;

  // 1. Acquisition Readiness "Hot - Actively Looking" → red background
  var hotRange = sheet.getRange(2, 1, maxRow, TOTAL_COLS);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$U2="Hot - Actively Looking"')
    .setBackground('#ffcdd2')
    .setRanges([hotRange])
    .build());

  // 2. Acquisition Readiness "Warm - Open to Discussion" → orange background
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$U2="Warm - Open to Discussion"')
    .setBackground('#ffe0b2')
    .setRanges([hotRange])
    .build());

  // 3. Acquisition Readiness "Cold - No Signals" → blue background
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$U2="Cold - No Signals"')
    .setBackground('#bbdefb')
    .setRanges([hotRange])
    .build());

  // 4. Owner Age 70+ → bold red text
  var ageRange = sheet.getRange(2, COL.OWNER_AGE, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('70+')
    .setFontColor('#b71c1c')
    .setBold(true)
    .setRanges([ageRange])
    .build());

  // 5. Years in Business 25+ → green highlight
  var yibRange = sheet.getRange(2, COL.YEARS_IN_BUSINESS, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(25)
    .setBackground('#c8e6c9')
    .setRanges([yibRange])
    .build());

  // 6. Priority = High → bold
  var prioRange = sheet.getRange(2, COL.PRIORITY, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('High')
    .setBackground('#ef9a9a')
    .setBold(true)
    .setRanges([prioRange])
    .build());

  // 7. Priority = Medium → orange
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Medium')
    .setBackground('#ffcc80')
    .setRanges([prioRange])
    .build());

  // 8. Alert Flags not empty → red background on alert column
  var alertRange = sheet.getRange(2, COL.ALERT_FLAGS, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=LEN($AH2)>0')
    .setBackground('#ff8a80')
    .setBold(true)
    .setRanges([alertRange])
    .build());

  // 9. Auto-Category contains "Urgent" → orange background
  var autoCatRange = sheet.getRange(2, COL.AUTO_CATEGORY, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=ISNUMBER(SEARCH("Urgent",$AE2))')
    .setBackground('#ffab91')
    .setBold(true)
    .setRanges([autoCatRange])
    .build());

  // 10. Acq Score >= 75 → green
  var scoreRange = sheet.getRange(2, COL.ACQ_SCORE, maxRow, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(75)
    .setBackground('#a5d6a7')
    .setBold(true)
    .setRanges([scoreRange])
    .build());

  // 11. Acq Score 50-74 → yellow
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(50, 74)
    .setBackground('#fff9c4')
    .setRanges([scoreRange])
    .build());

  sheet.setConditionalFormatRules(rules);
}
