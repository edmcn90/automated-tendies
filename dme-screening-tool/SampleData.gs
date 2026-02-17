/**
 * SampleData.gs — Seed the Master sheet with example Denver DME targets
 *                 for testing and demonstration purposes.
 *
 * Run: insertSampleData()  from the script editor or the custom menu.
 */

function insertSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  if (!master) {
    SpreadsheetApp.getUi().alert('Run "Run Full Setup" first.');
    return;
  }

  var today = new Date();
  var fmt = function(d) { return d; }; // dates passed as Date objects

  var samples = [
    // Row 1 — Hot prospect, urgent timeline
    [
      'Rocky Mountain Oxygen & Medical Supply',  // Company Name
      'Gerald Hutchinson',                        // Owner Name
      '70+',                                      // Owner Age
      28,                                         // Years in Business
      '303-555-0142',                             // Primary Phone
      '303-555-9831',                             // Owner Cell
      'ghutchinson@rmoxygen.com',                 // Email
      '4521 W Colfax Ave',                        // Address
      'Denver',                                   // City
      'CO',                                       // State
      '80204',                                    // ZIP
      'www.rmoxygen.com',                         // Website
      'Respiratory/Oxygen',                       // DME Category
      'Delivery-Based',                           // Business Model
      '$3M-$5M',                                  // Est Revenue
      12,                                         // Num Employees
      1,                                          // Num Locations
      true,                                       // Medicare Cert
      true,                                       // Accredited
      'Long tenure, Family not involved, Reduced hours', // Retirement Indicators
      'Hot - Actively Looking',                   // Acq Readiness
      'Sole oxygen provider in West Denver corridor; strong Medicare referral network with 3 major hospital systems',
      'Ready to Outreach',                        // Lead Status
      '',                                         // Priority (auto-calc)
      'Est. 2.5-3x revenue; strong recurring O2 contracts', // Valuation
      'Heard from industry contact that Gerald is looking to retire within 12 months', // Contact Notes
      new Date(2025, 10, 15),                     // Date Added
      new Date(2026, 0, 20),                      // Last Contact
      new Date(2026, 1, 20),                      // Next Action
      'Phone Call'                                // Follow-Up
    ],
    // Row 2 — Warm prospect
    [
      'Front Range CPAP Solutions',
      'Linda & Robert Chen',
      '66-70',
      18,
      '303-555-0287',
      '',
      'info@frontrangecpap.com',
      '7800 E Hampden Ave Ste 200',
      'Denver',
      'CO',
      '80231',
      'www.frontrangecpap.com',
      'CPAP/Sleep',
      'Mixed',
      '$1M-$3M',
      8,
      2,
      true,
      true,
      'Long tenure, Recent illness/health issues',
      'Warm - Open to Discussion',
      'Two locations; strong sleep clinic referral relationships; niche CPAP expertise',
      'Researched',
      '',
      'Est. 2-2.5x revenue; 2 locations add complexity',
      'Robert had health scare last year per LinkedIn post',
      new Date(2025, 11, 1),
      new Date(2026, 0, 5),
      new Date(2026, 2, 1),
      'LinkedIn'
    ],
    // Row 3 — Medium priority
    [
      'Mile High Medical Equipment',
      'Thomas Reeves',
      '60-65',
      22,
      '720-555-0193',
      '720-555-4422',
      'tom@milehighmed.com',
      '1250 S Wadsworth Blvd',
      'Lakewood',
      'CO',
      '80232',
      'www.milehighmedical.com',
      'Full-Line HME',
      'Retail Storefront',
      '$1M-$3M',
      6,
      1,
      true,
      false,
      'Long tenure',
      'Cold - No Signals',
      'Full-line DME with strong local reputation; 22 years of Medicare billing history',
      'Researched',
      '',
      'Solid asset base — retail storefront owned not leased',
      '',
      new Date(2026, 0, 10),
      '',
      '',
      'Wait & Monitor'
    ],
    // Row 4 — Cold but worth monitoring
    [
      'Boulder Respiratory Care',
      'Patricia Morales',
      '50-59',
      12,
      '303-555-0754',
      '',
      'pmorales@boulderrespcare.com',
      '2900 Baseline Rd',
      'Boulder',
      'CO',
      '80303',
      'www.boulderrespiratorycare.com',
      'Respiratory/Oxygen',
      'Insurance/Medicare Only',
      '$500k-$1M',
      4,
      1,
      true,
      true,
      '',
      'Cold - No Signals',
      'Only respiratory DME provider in Boulder city limits',
      'New Prospect',
      '',
      '',
      '',
      new Date(2026, 1, 1),
      '',
      '',
      ''
    ],
    // Row 5 — Hot, complex
    [
      'Colorado Home Health Equipment Inc.',
      'James & Diane Kowalski',
      '70+',
      32,
      '303-555-0618',
      '303-555-1199',
      'jkowalski@cohhe.com',
      '6700 S Broadway',
      'Centennial',
      'CO',
      '80122',
      'www.coloradohhe.com',
      'Full-Line HME',
      'Mixed',
      '$5M+',
      24,
      3,
      true,
      true,
      'Long tenure, Family not involved, Job posting for successor, Public succession comments',
      'Hot - Actively Looking',
      'Largest independent DME in south metro; 3 locations; 32 years; hospital contracts with Sky Ridge and Littleton Adventist',
      'Initial Contact Made',
      '',
      'Likely $5M+ valuation; significant goodwill; will need earnout structure',
      'Met at Colorado AMES conference. James mentioned wanting to "slow down." No family successors.',
      new Date(2025, 8, 1),
      new Date(2026, 1, 10),
      new Date(2026, 1, 24),
      'Phone Call'
    ]
  ];

  // Find first empty row
  var startRow = master.getLastRow() + 1;
  if (startRow < 2) startRow = 2;

  samples.forEach(function(row, i) {
    var r = startRow + i;
    // Write primary data (columns A through AD = 1-30)
    for (var c = 0; c < row.length; c++) {
      if (row[c] !== '' && row[c] !== null && row[c] !== undefined) {
        master.getRange(r, c + 1).setValue(row[c]);
      }
    }
  });

  // Recalculate priorities for sample rows
  for (var i = 0; i < samples.length; i++) {
    var r = startRow + i;
    var ownerAge = master.getRange(r, COL.OWNER_AGE).getValue();
    var indicators = master.getRange(r, COL.RETIREMENT_IND).getValue();
    var readiness = master.getRange(r, COL.ACQ_READINESS).getValue();
    master.getRange(r, COL.PRIORITY).setValue(autoCalculatePriority(ownerAge, indicators, readiness));
  }

  // Refresh tabs
  refreshHighPriority();
  refreshOutreachQueue();
  refreshDealPipeline();

  SpreadsheetApp.getUi().alert(samples.length + ' sample records inserted. Tabs refreshed.');
}
