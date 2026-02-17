/**
 * Formulas.gs — Auto-calculated columns: Priority, Auto-Category, Acquisition Score,
 *               Days Since Contact, Alert Flags
 */

function insertMasterFormulas_(sheet) {
  var startRow = 2;
  var numRows = 500;

  // Column references (1-indexed → letters)
  // C = Owner Age Range, D = Years in Business, Q = Num Locations
  // T = Retirement Indicators, U = Acq Readiness
  // W = Lead Status, X = Priority, AB = Last Contact, AC = Next Action

  for (var r = startRow; r <= startRow + numRows - 1; r++) {
    // ── AE: Auto-Category Flag ───────────────────────────────────────────
    // "Strong Succession Candidate" if YIB>20 AND age>60
    // "Complex Transition" if locations>1 AND age>65
    // "Urgent Timeline" if locations=1 AND age=70+
    sheet.getRange(r, COL.AUTO_CATEGORY).setFormula(
      '=IF(A' + r + '="","",TEXTJOIN("; ",TRUE,' +
        'IF(AND(D' + r + '>20,OR(C' + r + '="60-65",C' + r + '="66-70",C' + r + '="70+")),"Strong Succession Candidate",""),' +
        'IF(AND(Q' + r + '>1,OR(C' + r + '="66-70",C' + r + '="70+")),"Complex Transition",""),' +
        'IF(AND(Q' + r + '=1,C' + r + '="70+"),"Urgent Timeline","")' +
      '))'
    );

    // ── AF: Acquisition Score (0-100) ────────────────────────────────────
    // Scoring components:
    //   Owner Age:  70+ = 30, 66-70 = 25, 60-65 = 20, 50-59 = 10, Under 50 = 5
    //   Years in Business: min(D/40*20, 20) — max 20 pts
    //   Revenue: $5M+ = 15, $3M-$5M = 12, $1M-$3M = 10, $500k-$1M = 7, <$500k = 5
    //   Retirement Indicators: 5 per indicator comma-separated, max 20
    //   Acq Readiness: Hot = 15, Warm = 10, Cold = 0
    sheet.getRange(r, COL.ACQ_SCORE).setFormula(
      '=IF(A' + r + '="","",' +
        // Age points
        'IFS(C' + r + '="70+",30,C' + r + '="66-70",25,C' + r + '="60-65",20,' +
            'C' + r + '="50-59",10,C' + r + '="Under 50",5,TRUE,0)+' +
        // Years in business points (max 20)
        'MIN(IF(ISNUMBER(D' + r + '),D' + r + '/40*20,0),20)+' +
        // Revenue points
        'IFS(O' + r + '="$5M+",15,O' + r + '="$3M-$5M",12,O' + r + '="$1M-$3M",10,' +
            'O' + r + '="$500k-$1M",7,O' + r + '="Under $500k",5,TRUE,0)+' +
        // Retirement indicator points (count commas + 1 if non-empty, *5, max 20)
        'MIN(IF(LEN(TRIM(T' + r + '))>0,(LEN(T' + r + ')-LEN(SUBSTITUTE(T' + r + ',",",""))+1)*5,0),20)+' +
        // Acq readiness points
        'IFS(U' + r + '="Hot - Actively Looking",15,U' + r + '="Warm - Open to Discussion",10,TRUE,0)' +
      ')'
    );

    // ── AG: Days Since Last Contact ──────────────────────────────────────
    sheet.getRange(r, COL.DAYS_SINCE_CONTACT).setFormula(
      '=IF(OR(A' + r + '="",AB' + r + '=""),"",DAYS(TODAY(),AB' + r + '))'
    );

    // ── AH: Alert Flags ──────────────────────────────────────────────────
    // Flag 1: Owner 70+ AND YIB 20+ AND no contact in 60 days
    // Flag 2: Status "In Discussion" AND no contact in 14 days
    // Flag 3: Next Action Date overdue
    sheet.getRange(r, COL.ALERT_FLAGS).setFormula(
      '=IF(A' + r + '="","",TEXTJOIN("; ",TRUE,' +
        'IF(AND(C' + r + '="70+",D' + r + '>=20,AG' + r + '>60),' +
          '"⚠ HIGH-VALUE NO CONTACT 60+ DAYS",""),' +
        'IF(AND(OR(W' + r + '="In Discussion",W' + r + '="Initial Contact Made"),AG' + r + '>14),' +
          '"⚠ DEAL STALE 14+ DAYS",""),' +
        'IF(AND(AC' + r + '<>"",AC' + r + '<TODAY()),' +
          '"⚠ OVERDUE ACTION","")' +
      '))'
    );
  }

  // Set formula columns to light gray background
  sheet.getRange(2, COL.AUTO_CATEGORY, numRows, 1).setBackground('#f5f5f5');
  sheet.getRange(2, COL.ACQ_SCORE, numRows, 1).setBackground('#f5f5f5');
  sheet.getRange(2, COL.DAYS_SINCE_CONTACT, numRows, 1).setBackground('#f5f5f5');
  sheet.getRange(2, COL.ALERT_FLAGS, numRows, 1).setBackground('#f5f5f5');
}

// ─── Auto-Priority Logic (called on edit or manually) ─────────────────────────

/**
 * Calculates priority level based on the spec:
 *  High: Owner 65+ OR 3+ retirement indicators OR "Hot" readiness
 *  Medium: Owner 60-65 OR 1-2 indicators OR "Warm" readiness
 *  Low: Owner <60 AND no indicators
 */
function autoCalculatePriority(ownerAge, retirementIndicators, acqReadiness) {
  var indicatorCount = 0;
  if (retirementIndicators && retirementIndicators.toString().trim().length > 0) {
    indicatorCount = retirementIndicators.toString().split(',').length;
  }

  var isHot = (acqReadiness === 'Hot - Actively Looking');
  var isWarm = (acqReadiness === 'Warm - Open to Discussion');

  // Age tiers
  var age65Plus = (ownerAge === '66-70' || ownerAge === '70+');
  var age60to65 = (ownerAge === '60-65');

  if (age65Plus || indicatorCount >= 3 || isHot) return 'High';
  if (age60to65 || (indicatorCount >= 1 && indicatorCount <= 2) || isWarm) return 'Medium';
  return 'Low';
}

/**
 * Auto-suggest next action date based on Follow-Up Strategy
 *  Phone Call: +3 days
 *  Email: +5 days
 *  LinkedIn: +7 days
 *  Mail Letter: +14 days
 *  Referral Introduction: +10 days
 *  Wait & Monitor: +30 days
 */
function suggestNextActionDate(strategy) {
  var daysMap = {
    'Phone Call': 3,
    'Email': 5,
    'LinkedIn': 7,
    'Mail Letter': 14,
    'Referral Introduction': 10,
    'Wait & Monitor': 30
  };
  var days = daysMap[strategy] || 7;
  var d = new Date();
  d.setDate(d.getDate() + days);
  return d;
}
