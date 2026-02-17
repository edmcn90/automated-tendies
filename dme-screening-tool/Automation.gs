/**
 * Automation.gs — Triggers, onEdit handlers, email reminders, daily alerts
 */

// ─── Trigger Installation ─────────────────────────────────────────────────────

function installTriggers_() {
  // Remove existing project triggers to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) { ScriptApp.deleteTrigger(t); });

  // onEdit trigger (for auto-populate, auto-priority, etc.)
  ScriptApp.newTrigger('onEditHandler')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  // Daily time-driven trigger for alerts and reminders (9 AM)
  ScriptApp.newTrigger('dailyRoutine')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  // onOpen trigger for custom menu
  ScriptApp.newTrigger('onOpen')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onOpen()
    .create();
}

// ─── onEdit Handler ───────────────────────────────────────────────────────────

function onEditHandler(e) {
  if (!e) return;
  var sheet = e.source.getActiveSheet();
  if (sheet.getName() !== SHEET_NAMES.MASTER) return;

  var range = e.range;
  var row = range.getRow();
  var col = range.getColumn();

  // Ignore header row
  if (row < 2) return;

  // 1. Auto-populate Date Added when Company Name is entered for the first time
  if (col === COL.COMPANY_NAME) {
    var dateCell = sheet.getRange(row, COL.DATE_ADDED);
    if (!dateCell.getValue()) {
      dateCell.setValue(new Date());
    }
  }

  // 2. Auto-calculate Priority when relevant fields change
  if (col === COL.OWNER_AGE || col === COL.RETIREMENT_IND || col === COL.ACQ_READINESS) {
    var ownerAge = sheet.getRange(row, COL.OWNER_AGE).getValue();
    var indicators = sheet.getRange(row, COL.RETIREMENT_IND).getValue();
    var readiness = sheet.getRange(row, COL.ACQ_READINESS).getValue();
    var newPriority = autoCalculatePriority(ownerAge, indicators, readiness);
    sheet.getRange(row, COL.PRIORITY).setValue(newPriority);
  }

  // 3. Auto-suggest Next Action Date when Follow-Up Strategy changes
  if (col === COL.FOLLOW_UP) {
    var strategy = sheet.getRange(row, COL.FOLLOW_UP).getValue();
    if (strategy) {
      var nextDate = suggestNextActionDate(strategy);
      var existingDate = sheet.getRange(row, COL.NEXT_ACTION_DATE).getValue();
      // Only auto-fill if no date exists yet
      if (!existingDate) {
        sheet.getRange(row, COL.NEXT_ACTION_DATE).setValue(nextDate);
      }
    }
  }

  // 4. Update Last Contact Date when Contact Notes change
  if (col === COL.CONTACT_NOTES) {
    sheet.getRange(row, COL.LAST_CONTACT).setValue(new Date());
  }

  // 5. Auto-set Lead Status to "Researched" when enough fields are filled
  if (col === COL.DME_CATEGORY || col === COL.BUSINESS_MODEL || col === COL.EST_REVENUE) {
    var currentStatus = sheet.getRange(row, COL.LEAD_STATUS).getValue();
    if (currentStatus === 'New Prospect' || !currentStatus) {
      var category = sheet.getRange(row, COL.DME_CATEGORY).getValue();
      var model = sheet.getRange(row, COL.BUSINESS_MODEL).getValue();
      var revenue = sheet.getRange(row, COL.EST_REVENUE).getValue();
      if (category && model && revenue) {
        sheet.getRange(row, COL.LEAD_STATUS).setValue('Researched');
      }
    }
  }
}

// ─── Daily Routine ────────────────────────────────────────────────────────────

function dailyRoutine() {
  checkAlerts();
  sendTodayReminders();
}

// ─── Alert Check ──────────────────────────────────────────────────────────────

function checkAlerts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  if (!master) return;

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var alerts = [];
  var today = new Date();

  data.forEach(function(row, idx) {
    var company = row[COL.COMPANY_NAME - 1];
    if (!company) return;

    var ownerAge = row[COL.OWNER_AGE - 1];
    var yib = row[COL.YEARS_IN_BUSINESS - 1];
    var lastContact = row[COL.LAST_CONTACT - 1];
    var status = row[COL.LEAD_STATUS - 1];
    var nextAction = row[COL.NEXT_ACTION_DATE - 1];

    var daysSinceContact = lastContact ? Math.floor((today - new Date(lastContact)) / (1000 * 60 * 60 * 24)) : 999;

    // Alert 1: High-value no contact
    if (ownerAge === '70+' && yib >= 20 && daysSinceContact > 60) {
      alerts.push('ROW ' + (idx + 2) + ': ' + company + ' — Owner 70+, ' + yib + ' yrs, no contact ' + daysSinceContact + ' days');
    }

    // Alert 2: Deal going stale
    if ((status === 'In Discussion' || status === 'Initial Contact Made') && daysSinceContact > 14) {
      alerts.push('ROW ' + (idx + 2) + ': ' + company + ' — ' + status + ', no contact ' + daysSinceContact + ' days');
    }

    // Alert 3: Overdue action
    if (nextAction && new Date(nextAction) < today) {
      alerts.push('ROW ' + (idx + 2) + ': ' + company + ' — Overdue action (was ' + Utilities.formatDate(new Date(nextAction), 'America/Denver', 'yyyy-MM-dd') + ')');
    }
  });

  if (alerts.length > 0) {
    Logger.log('ALERTS FOUND:\n' + alerts.join('\n'));
  }

  return alerts;
}

// ─── Email Reminders ──────────────────────────────────────────────────────────

/**
 * Send email reminders for rows where Next Action Date = today.
 * Email is sent to the active user (spreadsheet owner).
 */
function sendTodayReminders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  if (!master) return;

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var today = new Date();
  today.setHours(0, 0, 0, 0);

  var reminders = [];

  data.forEach(function(row) {
    var company = row[COL.COMPANY_NAME - 1];
    if (!company) return;

    var nextAction = row[COL.NEXT_ACTION_DATE - 1];
    if (!nextAction) return;

    var actionDate = new Date(nextAction);
    actionDate.setHours(0, 0, 0, 0);

    if (actionDate.getTime() === today.getTime()) {
      var owner = row[COL.OWNER_NAME - 1];
      var strategy = row[COL.FOLLOW_UP - 1] || 'Follow up';
      var phone = row[COL.PRIMARY_PHONE - 1] || 'N/A';
      var email = row[COL.EMAIL - 1] || 'N/A';
      var notes = row[COL.CONTACT_NOTES - 1] || '';

      reminders.push(
        '• ' + company + ' (' + owner + ')\n' +
        '  Action: ' + strategy + '\n' +
        '  Phone: ' + phone + ' | Email: ' + email + '\n' +
        '  Notes: ' + notes.toString().substring(0, 200)
      );
    }
  });

  if (reminders.length === 0) return;

  var userEmail = Session.getActiveUser().getEmail();
  if (!userEmail) return;

  var subject = 'DME Screening Tool — ' + reminders.length + ' Action(s) Due Today';
  var body = 'The following DME targets have actions due today:\n\n' +
    reminders.join('\n\n') +
    '\n\n---\nSpreadsheet: ' + ss.getUrl();

  MailApp.sendEmail(userEmail, subject, body);
}

// ─── Recalculate All Scores ───────────────────────────────────────────────────

function recalculateAllScores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName(SHEET_NAMES.MASTER);
  if (!master) return;

  var lastRow = master.getLastRow();
  if (lastRow < 2) return;

  var data = master.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();

  data.forEach(function(row, idx) {
    if (!row[COL.COMPANY_NAME - 1]) return;

    var ownerAge = row[COL.OWNER_AGE - 1];
    var indicators = row[COL.RETIREMENT_IND - 1];
    var readiness = row[COL.ACQ_READINESS - 1];

    // Recalculate priority
    var priority = autoCalculatePriority(ownerAge, indicators, readiness);
    master.getRange(idx + 2, COL.PRIORITY).setValue(priority);
  });

  SpreadsheetApp.getUi().alert('All scores and priorities recalculated.');
}
