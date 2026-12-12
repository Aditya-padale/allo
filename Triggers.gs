/**
 * Apps Script event handlers, installable triggers, and Web App endpoints
 * (doGet for 1-click Manager Acknowledgement; doPost for Daily WhatsApp/Form webhooks).
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Allo Ops Tracker')
    .addItem('Refresh Pending & Manager Views', 'refreshAllViews')
    .addItem('Run SLA & Escalation Check Now', 'hourlySlaTrigger')
    .addSeparator()
    .addItem('Run All 8 Verification Tests', 'runAllTests')
    .addSeparator()
    .addItem('Install Automation Triggers', 'installTriggers')
    .addItem('Setup / Rebuild Prototype', 'setupPrototype')
    .addToUi();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = loadSettings(ss);
  if (String(settings.AUTO_SYNC_ON_OPEN).toUpperCase() === 'TRUE') {
    refreshAllViews();
  }
}

/**
 * Refreshes both My_Pending_Tasks and Manager_Dashboard.
 */
function refreshAllViews() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  syncPendingReport(ss, now);
  syncManagerDashboard(ss, now);
}

/**
 * Installable onEdit trigger handler (use installTriggers() so MailApp permissions are granted).
 * Handles:
 *  1) Employee filter dropdown change in My_Pending_Tasks!B2
 *  2) Single-point completion input in My_Pending_Tasks Col J (PROOF_INPUT)
 *  3) Manager Acknowledgement action in Manager_Dashboard Col K (MANAGER_ACTION)
 */
function handleSheetEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();
  const ss = sheet.getParent();
  const now = new Date();

  // 1. My_Pending_Tasks edits
  if (sheetName === SHEETS.PENDING) {
    // Employee filter dropdown (B2)
    if (row === 2 && col === 2) {
      syncPendingReport(ss, now);
      return;
    }

    // Single-point completion entry in Col J (PROOF_INPUT)
    if (row >= PENDING_DATA_START_ROW && col === PENDING_COL.PROOF_INPUT) {
      const proofVal = e.range.getValue();
      if (proofVal === '' || proofVal === null || proofVal === undefined) return;

      const rowVals = sheet.getRange(row, 1, 1, PENDING_TOTAL_COLS).getValues()[0];
      const cycleId = String(rowVals[PENDING_COL.CYCLE_ID - 1] || '').trim();
      const taskId = String(rowVals[PENDING_COL.TASK_ID - 1] || '').trim();
      const assignedTo = String(rowVals[PENDING_COL.ASSIGNED_TO - 1] || '').trim();
      const notes = String(rowVals[PENDING_COL.NOTES_INPUT - 1] || '').trim();
      if (!taskId) return;

      let actor = assignedTo;
      try {
        const userEmail = Session.getActiveUser().getEmail();
        if (userEmail) actor = `${assignedTo} (${userEmail})`;
      } catch (_) {}

      const result = processTaskCompletion(ss, {
        taskId,
        expectedCycleId: cycleId,
        proof: proofVal,
        actor,
        sourceChannel: 'My_Pending_Tasks',
        notes,
        nowDate: now
      });

      if (!result.ok) {
        // Keep user's focus clear: clear invalid input and report reason in Col L + Toast
        e.range.clearContent();
        sheet.getRange(row, PENDING_COL.SYSTEM_FEEDBACK).setValue(`Error: ${result.message}`);
        ss.toast(result.message, 'Completion Rejected', 6);
      } else {
        ss.toast(result.message, 'Cycle Closed & Next Scheduled', 5);
      }
      return;
    }
  }

  // 2. Manager_Dashboard edits (Col K: Manager Action)
  if (sheetName === SHEETS.MANAGER && row >= MANAGER_DATA_START_ROW && col === MANAGER_COL.MANAGER_ACTION) {
    const actionVal = String(e.range.getValue() || '').trim();
    if (!actionVal) return;

    const rowVals = sheet.getRange(row, 1, 1, MANAGER_TOTAL_COLS).getValues()[0];
    const cycleId = String(rowVals[MANAGER_COL.CYCLE_ID - 1] || '').trim();
    const remarks = String(rowVals[MANAGER_COL.MANAGER_REMARKS - 1] || '').trim();
    if (!cycleId) return;

    let managerActor = 'Manager';
    try {
      const email = Session.getActiveUser().getEmail();
      if (email) managerActor = email;
    } catch (_) {}

    const res = recordManagerAcknowledgement(ss, cycleId, actionVal, managerActor, remarks, now);
    if (res.ok) {
      ss.toast(`Manager action recorded for ${cycleId} (${res.ackStatus}).`, 'Manager Acknowledgement', 5);
    }
    return;
  }

  // 3. Task_Master configuration edits -> keep views in sync
  if (sheetName === SHEETS.MASTER && row >= 2) {
    syncPendingReport(ss, now);
    syncManagerDashboard(ss, now);
  }
}

/**
 * Time-driven hourly SLA checker (Manager Same-Day Alert & Leadership Escalation).
 */
function hourlySlaTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return runSlaCheck(ss, new Date(), { dryRun: false });
}

/**
 * Time-driven morning rollover trigger (08:30 AM) to refresh statuses for the new day.
 */
function dailyRolloverTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  syncPendingReport(ss, now);
  syncManagerDashboard(ss, now);
}

/**
 * Installable Google Form submit handler for 1-tap mobile Daily WhatsApp confirmation form.
 * Expects form questions: [Timestamp, Employee Name, WhatsApp Update Summary / Timestamp, Notes]
 */
function onFormSubmitDailyUpdate(e) {
  if (!e || !e.namedValues) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const employee = (e.namedValues['Employee'] || e.namedValues['Employee Name'] || [''])[0];
  const proof = (e.namedValues['WhatsApp Update Summary'] || e.namedValues['Proof'] || [''])[0];
  const notes = (e.namedValues['Notes'] || [''])[0];

  ingestDailyWhatsAppProof(ss, {
    employee,
    proof,
    notes,
    sourceChannel: 'Google_Form'
  }, new Date());
}

/**
 * Web App GET endpoint for Manager Acknowledgement confirmation page.
 * Renders a confirmation form (no state change on GET so mail scanners cannot auto-ack).
 * Submitting the form POSTs to doPost().
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action !== 'ack' || !params.cycleId) {
    return HtmlService.createHtmlOutput(
      '<h3>Allo Innoware Ops Tracker</h3><p>Endpoint ready. Use a valid acknowledgement link from an alert email.</p>'
    );
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = loadSettings(ss);
  const expectedToken = computeAckToken(params.cycleId, settings.WEBHOOK_SHARED_SECRET);

  if (params.token !== expectedToken) {
    return HtmlService.createHtmlOutput('<h3>Invalid or expired acknowledgement token.</h3>');
  }

  const safeCycleId = String(params.cycleId).replace(/[<>"&]/g, '');
  const safeToken = String(params.token).replace(/[<>"&]/g, '');
  const safeManager = String(params.manager || settings.MANAGER_EMAIL || 'Manager').replace(/[<>"&]/g, '');

  return HtmlService.createHtmlOutput(
    `<div style="font-family:sans-serif;padding:24px;max-width:560px">
      <h2 style="color:#1e3a8a">Confirm Manager Acknowledgement</h2>
      <p><b>Cycle ID:</b> ${safeCycleId}</p>
      <p><b>Reviewer:</b> ${safeManager}</p>
      <form method="POST">
        <input type="hidden" name="action" value="ack_confirm" />
        <input type="hidden" name="cycleId" value="${safeCycleId}" />
        <input type="hidden" name="token" value="${safeToken}" />
        <input type="hidden" name="manager" value="${safeManager}" />
        <p>
          <label><b>Remarks (optional):</b><br/>
          <input type="text" name="remarks" style="width:100%;padding:8px;margin-top:6px" placeholder="e.g. Followed up with owner, ETA 11 AM" /></label>
        </p>
        <button type="submit" style="background:#1e40af;color:#fff;border:0;padding:10px 18px;border-radius:6px;cursor:pointer;font-size:14px">
          Confirm Acknowledgement
        </button>
      </form>
    </div>`
  );
}

/**
 * Web App POST endpoint:
 *  1) HTML form submission from doGet() confirmation button (action=ack_confirm)
 *  2) JSON webhook for WhatsApp Bridge / WATI / Twilio / Make ({ secret, employee, taskId, proof, notes })
 */
function doPost(e) {
  try {
    const params = (e && e.parameter) || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = loadSettings(ss);

    // 1) Manager Acknowledgement confirmation form POST
    if (params.action === 'ack_confirm' && params.cycleId) {
      const expectedToken = computeAckToken(params.cycleId, settings.WEBHOOK_SHARED_SECRET);
      if (params.token !== expectedToken) {
        return HtmlService.createHtmlOutput('<h3>Invalid or expired acknowledgement token.</h3>');
      }
      const res = recordManagerAcknowledgement(
        ss,
        params.cycleId,
        'Acknowledged via Email Confirmation',
        params.manager || settings.MANAGER_EMAIL,
        params.remarks || 'Confirmed via email link',
        new Date()
      );
      const resolvedText = res.underlyingTaskCompleted
        ? 'Underlying task is ALREADY COMPLETED.'
        : 'Underlying task is STILL PENDING — please follow up with owner.';

      return HtmlService.createHtmlOutput(
        `<div style="font-family:sans-serif;padding:24px;max-width:560px">
          <h2 style="color:#166534">Acknowledgement Recorded</h2>
          <p><b>Cycle ID:</b> ${res.cycleId}</p>
          <p><b>Status:</b> ${res.ackStatus} at ${res.ackAt}</p>
          <p><b>Task Resolution:</b> ${resolvedText}</p>
        </div>`
      );
    }

    // 2) JSON webhook for WhatsApp daily proof ingestion
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.secret !== settings.WEBHOOK_SHARED_SECRET) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unauthorized' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const res = ingestDailyWhatsAppProof(ss, {
      taskId: body.taskId,
      employee: body.employee,
      proof: body.proof || body.message,
      notes: body.notes,
      sourceChannel: 'WhatsApp_Webhook'
    }, new Date());

    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Installs clean idempotent triggers (clears existing triggers from this project first).
 */
function installTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (const trig of ScriptApp.getProjectTriggers()) {
    ScriptApp.deleteTrigger(trig);
  }

  // Installable onEdit trigger (grants MailApp permission for immediate escalations)
  ScriptApp.newTrigger('handleSheetEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // Hourly SLA check (same-day manager alerts + leadership escalation)
  ScriptApp.newTrigger('hourlySlaTrigger')
    .timeBased()
    .everyHours(1)
    .create();

  // Daily morning refresh at 08:30 AM
  ScriptApp.newTrigger('dailyRolloverTrigger')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .nearMinute(30)
    .create();

  ss.toast('Installed handleSheetEdit, hourlySlaTrigger, and dailyRolloverTrigger.', 'Triggers Ready', 5);
}
