/**
 * MarketIntelligence.gs — Tab 4: Summary analytics dashboard
 */

function buildMarketIntelligence_(sheet, master) {
  sheet.clear();

  // Title
  sheet.getRange('A1').setValue('DME Market Intelligence — Greater Denver Metro')
    .setFontSize(16).setFontWeight('bold').setFontColor('#1a237e');
  sheet.getRange('A2').setValue('Auto-generated from Master DME Target List. Refresh via menu.')
    .setFontSize(9).setFontColor('#757575');

  var lastRow = master.getLastRow();
  var masterName = "'" + SHEET_NAMES.MASTER + "'";

  // Use formulas so this tab auto-updates when master data changes
  var row = 4;

  // ── Section 1: Overall Counts ──────────────────────────────────────────
  sheet.getRange(row, 1).setValue('PIPELINE OVERVIEW').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;

  var overviewLabels = [
    ['Total DME Companies', '=COUNTA(' + masterName + '!A2:A)'],
    ['Total with Contact Info', '=COUNTIFS(' + masterName + '!A2:A,"<>",' + masterName + '!E2:E,"<>")'],
    ['Average Years in Business', '=IFERROR(ROUND(AVERAGE(' + masterName + '!D2:D),1),"N/A")'],
    ['Average Acquisition Score', '=IFERROR(ROUND(AVERAGE(' + masterName + '!AF2:AF),1),"N/A")'],
    ['Medicare/Medicaid Certified', '=COUNTIF(' + masterName + '!R2:R,TRUE)'],
    ['Accredited', '=COUNTIF(' + masterName + '!S2:S,TRUE)']
  ];

  overviewLabels.forEach(function(pair) {
    sheet.getRange(row, 1).setValue(pair[0]).setFontWeight('bold');
    sheet.getRange(row, 2).setFormula(pair[1]);
    row++;
  });

  row += 2;

  // ── Section 2: Companies by DME Category ──────────────────────────────
  sheet.getRange(row, 1).setValue('COMPANIES BY DME CATEGORY').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Category').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  sheet.getRange(row, 3).setValue('% of Total').setFontWeight('bold');
  row++;

  DROPDOWNS.DME_CATEGORY.forEach(function(cat) {
    sheet.getRange(row, 1).setValue(cat);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!M2:M,"' + cat + '")');
    sheet.getRange(row, 3).setFormula(
      '=IFERROR(ROUND(COUNTIF(' + masterName + '!M2:M,"' + cat + '")/COUNTA(' + masterName + '!A2:A)*100,1)&"%","0%")'
    );
    row++;
  });

  row += 2;

  // ── Section 3: Companies by City ──────────────────────────────────────
  sheet.getRange(row, 1).setValue('COMPANIES BY CITY/REGION').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('City').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  row++;

  var cities = [
    'Denver', 'Aurora', 'Lakewood', 'Arvada', 'Thornton', 'Westminster',
    'Centennial', 'Highlands Ranch', 'Littleton', 'Englewood', 'Boulder',
    'Longmont', 'Broomfield', 'Commerce City', 'Golden', 'Parker'
  ];
  cities.forEach(function(city) {
    sheet.getRange(row, 1).setValue(city);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!I2:I,"' + city + '")');
    row++;
  });

  row += 2;

  // ── Section 4: Owner Age Distribution ─────────────────────────────────
  sheet.getRange(row, 1).setValue('OWNER AGE DISTRIBUTION').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Age Range').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  sheet.getRange(row, 3).setValue('% of Total').setFontWeight('bold');
  row++;

  DROPDOWNS.OWNER_AGE.forEach(function(age) {
    sheet.getRange(row, 1).setValue(age);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!C2:C,"' + age + '")');
    sheet.getRange(row, 3).setFormula(
      '=IFERROR(ROUND(COUNTIF(' + masterName + '!C2:C,"' + age + '")/COUNTA(' + masterName + '!A2:A)*100,1)&"%","0%")'
    );
    row++;
  });

  row += 2;

  // ── Section 5: Acquisition Readiness Pipeline ─────────────────────────
  sheet.getRange(row, 1).setValue('ACQUISITION READINESS PIPELINE').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Readiness').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  sheet.getRange(row, 3).setValue('Avg Score').setFontWeight('bold');
  row++;

  DROPDOWNS.ACQ_READINESS.forEach(function(r_label) {
    sheet.getRange(row, 1).setValue(r_label);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!U2:U,"' + r_label + '")');
    sheet.getRange(row, 3).setFormula(
      '=IFERROR(ROUND(AVERAGEIF(' + masterName + '!U2:U,"' + r_label + '",' + masterName + '!AF2:AF),1),"N/A")'
    );
    row++;
  });

  row += 2;

  // ── Section 6: Lead Status Breakdown ──────────────────────────────────
  sheet.getRange(row, 1).setValue('LEAD STATUS BREAKDOWN').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Status').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  row++;

  DROPDOWNS.LEAD_STATUS.forEach(function(s) {
    sheet.getRange(row, 1).setValue(s);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!W2:W,"' + s + '")');
    row++;
  });

  row += 2;

  // ── Section 7: Priority Distribution ──────────────────────────────────
  sheet.getRange(row, 1).setValue('PRIORITY DISTRIBUTION').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Priority').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  row++;

  DROPDOWNS.PRIORITY.forEach(function(p) {
    sheet.getRange(row, 1).setValue(p);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!X2:X,"' + p + '")');
    row++;
  });

  row += 2;

  // ── Section 8: Accreditation Breakdown ────────────────────────────────
  sheet.getRange(row, 1).setValue('ACCREDITATION & CERTIFICATION').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Metric').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  sheet.getRange(row, 3).setValue('% of Total').setFontWeight('bold');
  row++;

  sheet.getRange(row, 1).setValue('Medicare/Medicaid Certified');
  sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!R2:R,TRUE)');
  sheet.getRange(row, 3).setFormula('=IFERROR(ROUND(COUNTIF(' + masterName + '!R2:R,TRUE)/COUNTA(' + masterName + '!A2:A)*100,1)&"%","0%")');
  row++;

  sheet.getRange(row, 1).setValue('Accredited (Any)');
  sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!S2:S,TRUE)');
  sheet.getRange(row, 3).setFormula('=IFERROR(ROUND(COUNTIF(' + masterName + '!S2:S,TRUE)/COUNTA(' + masterName + '!A2:A)*100,1)&"%","0%")');
  row++;

  row += 2;

  // ── Section 9: Business Model Mix ─────────────────────────────────────
  sheet.getRange(row, 1).setValue('BUSINESS MODEL MIX').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Model').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  row++;

  DROPDOWNS.BUSINESS_MODEL.forEach(function(m) {
    sheet.getRange(row, 1).setValue(m);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!N2:N,"' + m + '")');
    row++;
  });

  row += 2;

  // ── Section 10: Revenue Distribution ──────────────────────────────────
  sheet.getRange(row, 1).setValue('ESTIMATED REVENUE DISTRIBUTION').setFontWeight('bold').setFontSize(12).setFontColor('#1a237e');
  row++;
  sheet.getRange(row, 1).setValue('Revenue Range').setFontWeight('bold');
  sheet.getRange(row, 2).setValue('Count').setFontWeight('bold');
  row++;

  DROPDOWNS.EST_REVENUE.forEach(function(rev) {
    sheet.getRange(row, 1).setValue(rev);
    sheet.getRange(row, 2).setFormula('=COUNTIF(' + masterName + '!O2:O,"' + rev + '")');
    row++;
  });

  // Column widths
  sheet.setColumnWidth(1, 280);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 100);

  // Freeze title
  sheet.setFrozenRows(2);
}
