/**
 * One-click Google Sheet prototype builder (`setupPrototype()`).
 * Creates/rebuilds all 6 sheets, populates Settings & the 4 minimum scenario tasks,
 * adds live formulas, dropdown validations, conditional formatting, and syncs views.
 */

function setupPrototype(customNow) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = customNow instanceof Date ? customNow : new Date();
  const tz = DEFAULT_SETTINGS.TIMEZONE;
  const todayYmd = toYmd(now, tz);

  // 1. Settings sheet
  const settingsSheet = getOrCreateCleanSheet(ss, SHEETS.SETTINGS);
  settingsSheet.appendRow(['Setting Key', 'Setting Value', 'Description']);
  const settingsRows = [
    ['COMPANY_NAME', 'Allo Innoware', 'Organization name used in alerts'],
    ['TIMEZONE', 'Asia/Kolkata', 'Operational timezone (IST)'],
    ['WORKING_DAYS', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Working days for Daily tasks and working-day snapping'],
    ['HOLIDAYS', '2026-12-25,2027-01-26', 'Comma-separated YYYY-MM-DD holidays'],
    ['MANAGER_ALERT_GRACE_MINS', '30', 'Minutes after Due Time before Same-Day Manager Alert fires'],
    ['MANAGER_ACK_SLA_HOURS', '16', 'Hours Manager has to acknowledge L2 alert before L3 escalation'],
    ['DEFAULT_RESOLUTION_SLA_HOURS', '48', 'Fallback hours after due time before L3 escalation'],
    ['MIN_TICKET_ID_LENGTH', '4', 'Minimum character length for Portal Ticket ID proof'],
    ['MIN_WHATSAPP_PROOF_LENGTH', '5', 'Minimum character length for Daily WhatsApp proof'],
    ['SEND_REAL_EMAILS', 'TRUE', 'TRUE sends via MailApp; FALSE logs dry-run alerts only'],
    ['MANAGER_EMAIL', 'manager@alloinnoware.example.com', 'Default Manager email for L2 alerts'],
    ['LEADERSHIP_EMAIL', 'leadership@alloinnoware.example.com', 'Default Leadership email for L3 escalations'],
    ['WEBHOOK_SHARED_SECRET', 'allo-ops-secret-token', 'Shared token for 1-click email Ack & WhatsApp webhook'],
    ['WEBAPP_URL', '', 'Optional deployed Apps Script Web App URL for 1-click email Ack links'],
    ['AUTO_SYNC_ON_OPEN', 'TRUE', 'Refresh employee and manager views on workbook open']
  ];
  settingsSheet.getRange(2, 1, settingsRows.length, 3).setValues(settingsRows);
  styleHeaderRow(settingsSheet, 1, 3, '#1e293b');
  settingsSheet.setFrozenRows(1);

  // 2. Task_Master sheet
  const masterSheet = getOrCreateCleanSheet(ss, SHEETS.MASTER);
  const masterHeaders = [
    'Task ID', 'Task Name', 'Description / SOP', 'Assigned To', 'Assignee Email',
    'Frequency Label', 'Frequency Days', 'Recurrence Mode', 'Due Time (HH:MM)',
    'Proof Type', 'Manager Email', 'Leadership Email', 'Resolution SLA (Hrs)', 'Active?',
    'Current Cycle ID', 'Current Due Date', 'Cycle Status',
    'Last Completed At', 'Last Completed By', 'Last Proof / Ticket ID',
    'L2 Manager Alert Sent At', 'Manager Ack Status', 'Manager Ack By',
    'Manager Ack At', 'Manager Notes', 'L3 Leadership Escalated At', 'Escalation Reason'
  ];
  masterSheet.appendRow(masterHeaders);

  const seedTasks = [
    [
      'TASK-001', 'Daily Operations Update',
      'Share daily operational summary in WhatsApp Ops group and enter WA reference in My_Pending_Tasks (or send via WhatsApp/Form bridge).',
      'Employee A', 'employee.a@alloinnoware.example.com',
      'Daily', 1, 'NEXT_WORKING_DAY', '18:00',
      'WHATSAPP_REF', '', '', 24, true,
      buildCycleId('TASK-001', todayYmd), todayYmd, 'DUE TODAY',
      '', '', '', '', 'NONE', '', '', '', '', ''
    ],
    [
      'TASK-002', 'Portal Task A',
      'Complete weekly operational review on internal portal and record generated Ticket ID.',
      'Employee B', 'employee.b@alloinnoware.example.com',
      'Every 7 days', 7, 'FROM_DUE_DATE', '17:00',
      'TICKET_ID', '', '', 48, true,
      buildCycleId('TASK-002', todayYmd), todayYmd, 'DUE TODAY',
      '', '', '', '', 'NONE', '', '', '', '', ''
    ],
    [
      'TASK-003', 'Portal Task B',
      'Complete bi-weekly portal reconciliation and record generated Ticket ID.',
      'Employee C', 'employee.c@alloinnoware.example.com',
      'Every 15 days', 15, 'FROM_DUE_DATE', '17:00',
      'TICKET_ID', '', '', 48, true,
      buildCycleId('TASK-003', todayYmd), todayYmd, 'DUE TODAY',
      '', '', '', '', 'NONE', '', '', '', '', ''
    ],
    [
      'TASK-004', 'Portal Task C',
      'Complete monthly compliance audit ticket on portal and record Ticket ID.',
      'Employee D', 'employee.d@alloinnoware.example.com',
      'Every 30 days', 30, 'FROM_DUE_DATE', '17:00',
      'TICKET_ID', '', '', 48, true,
      buildCycleId('TASK-004', todayYmd), todayYmd, 'DUE TODAY',
      '', '', '', '', 'NONE', '', '', '', '', ''
    ]
  ];
  // Force plain-text format on Due Time and timestamp columns BEFORE setValues to avoid 1899 time-serial conversion
  masterSheet.getRange(2, MASTER_COL.DUE_TIME, 50, 1).setNumberFormat('@');
  [MASTER_COL.LAST_COMPLETED_AT, MASTER_COL.L2_ALERT_SENT_AT, MASTER_COL.MANAGER_ACK_AT, MASTER_COL.L3_ESCALATED_AT].forEach(c => {
    masterSheet.getRange(2, c, 50, 1).setNumberFormat('@');
  });
  masterSheet.getRange(2, 1, seedTasks.length, MASTER_TOTAL_COLS).setValues(seedTasks);
  styleHeaderRow(masterSheet, 1, MASTER_TOTAL_COLS, '#0f172a');
  masterSheet.setFrozenRows(1);
  masterSheet.getRange(2, MASTER_COL.CURRENT_DUE_DATE, 20, 1).setNumberFormat('yyyy-mm-dd');

  // 3. Completion_Log sheet
  const compSheet = getOrCreateCleanSheet(ss, SHEETS.COMPLETION_LOG);
  compSheet.appendRow([
    'Log ID', 'Cycle ID', 'Task ID', 'Task Name', 'Assigned To', 'Completed By',
    'Completed At', 'Cycle Due Date', 'Completion Proof / Ticket ID', 'Proof Type',
    'Source Channel', 'Timeliness', 'Next Cycle Due Date', 'Notes'
  ]);
  styleHeaderRow(compSheet, 1, 14, '#14532d');
  compSheet.setFrozenRows(1);

  // 4. Escalation_Log sheet
  const escSheet = getOrCreateCleanSheet(ss, SHEETS.ESCALATION_LOG);
  escSheet.appendRow([
    'Alert ID', 'Cycle ID', 'Task ID', 'Task Name', 'Assigned To', 'Alert Level',
    'Dedup Key', 'Sent At', 'Recipient', 'Trigger Reason',
    'Manager Ack Status', 'Manager Ack By', 'Manager Ack At', 'Manager Remarks',
    'Task Resolution Status', 'Resolved At'
  ]);
  styleHeaderRow(escSheet, 1, 16, '#7f1d1d');
  escSheet.setFrozenRows(1);

  // 5. My_Pending_Tasks sheet (Single-Point Employee Operating Interface)
  const pendingSheet = getOrCreateCleanSheet(ss, SHEETS.PENDING);
  pendingSheet.getRange('A1:L1').merge()
    .setValue('ALLO INNOWARE — MY PENDING RECURRING TASKS (Single-Point Update View)')
    .setBackground('#1e3a8a').setFontColor('#ffffff').setFontWeight('bold').setFontSize(13);
  pendingSheet.getRange('A2').setValue('Filter Employee:').setFontWeight('bold');
  pendingSheet.getRange('B2').setValue('All Team').setBackground('#fef9c3').setFontWeight('bold');
  const empRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['All Team', 'Employee A', 'Employee B', 'Employee C', 'Employee D'], true)
    .build();
  pendingSheet.getRange('B2').setDataValidation(empRule);

  // Live KPI strip on row 2-3
  pendingSheet.getRange('D2:G2').setValues([['Overdue', 'Due Today', 'Upcoming', 'Total Logged Completions']])
    .setFontWeight('bold').setBackground('#e2e8f0').setHorizontalAlignment('center');
  pendingSheet.getRange('D3:G3').setValues([[
    '=COUNTIF(H6:H100,"OVERDUE")',
    '=COUNTIF(H6:H100,"DUE TODAY")',
    '=COUNTIF(H6:H100,"UPCOMING")',
    '=COUNTA(Completion_Log!A2:A)'
  ]]).setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');

  pendingSheet.getRange('A4:L4').merge()
    .setValue('HOW TO USE: Use Data -> Filter views on Col D for your personal view (keep B2 on All Team in shared use). Enter Ticket ID or WhatsApp Proof ONCE in Column J (Yellow).')
    .setBackground('#eff6ff').setFontStyle('italic');

  const pendingHeaders = [
    'Cycle ID', 'Task ID', 'Task Name', 'Assigned To', 'Frequency',
    'Due Date', 'Due Time', 'Live Status', 'Required Proof',
    'Completion Proof / Ticket ID (Enter Here)', 'Notes (Optional)', 'System Feedback'
  ];
  pendingSheet.getRange(PENDING_HEADER_ROW, 1, 1, PENDING_TOTAL_COLS).setValues([pendingHeaders]);
  styleHeaderRow(pendingSheet, PENDING_HEADER_ROW, PENDING_TOTAL_COLS, '#1e40af');
  pendingSheet.setFrozenRows(PENDING_HEADER_ROW);
  pendingSheet.getRange(PENDING_DATA_START_ROW, PENDING_COL.PROOF_INPUT, 50, 1).setBackground('#fefce8');
  pendingSheet.getRange(PENDING_DATA_START_ROW, PENDING_COL.DUE_DATE, 50, 1).setNumberFormat('yyyy-mm-dd');
  pendingSheet.getRange(PENDING_DATA_START_ROW, PENDING_COL.DUE_TIME, 100, 1).setNumberFormat('@');
  applyStatusConditionalFormatting(pendingSheet, `H${PENDING_DATA_START_ROW}:H100`);

  // 6. Manager_Dashboard sheet
  const mgrSheet = getOrCreateCleanSheet(ss, SHEETS.MANAGER);
  mgrSheet.getRange('A1:P1').merge()
    .setValue('ALLO INNOWARE — MANAGER OVERSIGHT & ESCALATION DASHBOARD')
    .setBackground('#312e81').setFontColor('#ffffff').setFontWeight('bold').setFontSize(13);

  mgrSheet.getRange('A2:F2').setValues([[
    'Active Tasks', 'Overdue', 'Due Today', 'Pending Manager Ack', 'Escalated to Leadership', 'On-Time Rate'
  ]]).setFontWeight('bold').setBackground('#e2e8f0').setHorizontalAlignment('center');
  mgrSheet.getRange('A3:F3').setValues([[
    '=COUNTA(A6:A100)',
    '=COUNTIF(H6:H100,"OVERDUE")',
    '=COUNTIF(H6:H100,"DUE TODAY")',
    '=COUNTIF(J6:J100,"PENDING_ACK")',
    '=COUNTIF(I6:I100,"L3_LEADERSHIP_ESCALATED")',
    '=IFERROR(COUNTIF(Completion_Log!L2:L,"ON_TIME")/COUNTA(Completion_Log!A2:A),1)'
  ]]).setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');
  mgrSheet.getRange('F3').setNumberFormat('0%');

  mgrSheet.getRange('A4:P4').merge()
    .setValue('MANAGER ACTION: When an alert appears, select an Action in Column K (Yellow) and add remarks in Column L to record acknowledgement.')
    .setBackground('#eef2ff').setFontStyle('italic');

  const mgrHeaders = [
    'Task ID', 'Task Name', 'Assigned To', 'Frequency', 'Current Cycle ID',
    'Current Due Date', 'Due Time', 'Task Status', 'Alert Tier', 'Manager Ack Status',
    'Manager Action (Select Here)', 'Manager Remarks', 'Ack Timestamp',
    'Underlying Task Resolved?', 'Last Completed At', 'Last Proof / Ticket ID'
  ];
  mgrSheet.getRange(MANAGER_HEADER_ROW, 1, 1, MANAGER_TOTAL_COLS).setValues([mgrHeaders]);
  styleHeaderRow(mgrSheet, MANAGER_HEADER_ROW, MANAGER_TOTAL_COLS, '#3730a3');
  mgrSheet.setFrozenRows(MANAGER_HEADER_ROW);

  const mgrActionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Acknowledged - Following Up', 'Acknowledged - Extension Approved', 'Escalate Immediately'], true)
    .build();
  mgrSheet.getRange(MANAGER_DATA_START_ROW, MANAGER_COL.MANAGER_ACTION, 50, 1)
    .setDataValidation(mgrActionRule)
    .setBackground('#fefce8');
  mgrSheet.getRange(MANAGER_DATA_START_ROW, MANAGER_COL.DUE_DATE, 50, 1).setNumberFormat('yyyy-mm-dd');
  mgrSheet.getRange(MANAGER_DATA_START_ROW, MANAGER_COL.DUE_TIME, 100, 1).setNumberFormat('@');
  applyStatusConditionalFormatting(mgrSheet, `H${MANAGER_DATA_START_ROW}:H100`);

  // Clean up default "Sheet1" if present
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  // Sync operational views
  syncPendingReport(ss, now);
  syncManagerDashboard(ss, now);

  // Order tabs for operational usability
  const desiredOrder = [
    SHEETS.PENDING,
    SHEETS.MANAGER,
    SHEETS.MASTER,
    SHEETS.COMPLETION_LOG,
    SHEETS.ESCALATION_LOG,
    SHEETS.SETTINGS
  ];
  desiredOrder.forEach((name, idx) => {
    const sh = ss.getSheetByName(name);
    if (sh) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(idx + 1);
    }
  });
  ss.setActiveSheet(pendingSheet);
}

function getOrCreateCleanSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
    sheet.clearConditionalFormatRules();
  }
  return sheet;
}

function styleHeaderRow(sheet, row, numCols, bgColor) {
  sheet.getRange(row, 1, 1, numCols)
    .setBackground(bgColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setWrap(true);
}

function applyStatusConditionalFormatting(sheet, a1Range) {
  const rng = sheet.getRange(a1Range);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('OVERDUE').setBackground('#fee2e2').setFontColor('#991b1b').setBold(true).setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('DUE TODAY').setBackground('#fef3c7').setFontColor('#92400e').setBold(true).setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('UPCOMING').setBackground('#dbeafe').setFontColor('#1e40af').setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('COMPLETED').setBackground('#dcfce7').setFontColor('#166534').setBold(true).setRanges([rng]).build()
  ];
  sheet.setConditionalFormatRules(rules);
}
