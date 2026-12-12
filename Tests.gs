/**
 * Automated End-to-End Verification Suite for Tests 1 through 8.
 * Execute inside Google Sheets via menu: "Allo Ops Tracker -> Run All 8 Verification Tests".
 */

function runAllTests(options = {}) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dryRun = options.dryRun !== undefined ? options.dryRun : true;
  const resetAfter = options.resetAfter !== undefined ? options.resetAfter : true;
  const results = [];

  function assert(condition, msg) {
    if (!condition) {
      throw new Error('Assertion failed: ' + msg);
    }
  }

  function recordResult(testId, name, fn) {
    try {
      const detail = fn();
      results.push({ testId, name, status: 'PASS', detail: detail || 'Verified' });
    } catch (err) {
      results.push({ testId, name, status: 'FAIL', detail: err.message });
    }
  }

  // Deterministic reference timestamp: Saturday, 2026-12-12 10:00:00 IST
  const day0Morning = new Date(2026, 11, 12, 10, 0, 0);

  // =========================================================================
  // TEST 1: Recurring Cycle Logic (7-day, 15-day, 30-day & Daily rollover)
  // =========================================================================
  recordResult('Test 1', 'Recurring Cycle Auto-Rollover (7d/15d/30d)', () => {
    setupPrototype(day0Morning);

    // Complete 7-day task (TASK-002), 15-day task (TASK-003), 30-day task (TASK-004)
    const r7 = processTaskCompletion(ss, {
      taskId: 'TASK-002',
      proof: 'TKT-7001',
      actor: 'Employee B',
      sourceChannel: 'My_Pending_Tasks',
      nowDate: new Date(2026, 11, 12, 14, 0, 0)
    });
    const r15 = processTaskCompletion(ss, {
      taskId: 'TASK-003',
      proof: 'TKT-1501',
      actor: 'Employee C',
      sourceChannel: 'My_Pending_Tasks',
      nowDate: new Date(2026, 11, 12, 14, 15, 0)
    });
    const r30 = processTaskCompletion(ss, {
      taskId: 'TASK-004',
      proof: 'TKT-3001',
      actor: 'Employee D',
      sourceChannel: 'My_Pending_Tasks',
      nowDate: new Date(2026, 11, 12, 14, 30, 0)
    });

    assert(r7.ok && r7.nextDueDate === '2026-12-19', `7-day expected 2026-12-19, got ${r7.nextDueDate}`);
    // 2026-12-12 + 15 = 2026-12-27 (Sunday -> snaps to Monday 2026-12-28 working day!)
    assert(r15.ok && r15.nextDueDate === '2026-12-28', `15-day expected 2026-12-28 (Sun->Mon snap), got ${r15.nextDueDate}`);
    // 2026-12-12 + 30 = 2027-01-11 (Monday working day)
    assert(r30.ok && r30.nextDueDate === '2027-01-11', `30-day expected 2027-01-11, got ${r30.nextDueDate}`);

    const settings = loadSettings(ss);
    const tasks = readTaskMaster(ss, settings);
    const t2 = tasks.find(t => t.taskId === 'TASK-002');
    assert(t2.currentCycleId === 'TASK-002|2026-12-19', 'Task_Master Cycle ID did not advance');
    assert(t2.lastProof === 'TKT-7001', 'Task_Master did not capture Ticket ID');
    return `7d->${r7.nextDueDate}, 15d->${r15.nextDueDate} (Sun->Mon), 30d->${r30.nextDueDate}`;
  });

  // =========================================================================
  // TEST 2: Single-Point Updating on My_Pending_Tasks (No Duplicate Work)
  // =========================================================================
  recordResult('Test 2', 'Single-Point Completion via My_Pending_Tasks', () => {
    setupPrototype(day0Morning);
    const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
    const data = pendingSheet.getRange(PENDING_DATA_START_ROW, 1, 4, PENDING_TOTAL_COLS).getValues();
    const rowIdx = data.findIndex(r => r[PENDING_COL.TASK_ID - 1] === 'TASK-002');
    assert(rowIdx >= 0, 'TASK-002 not visible in My_Pending_Tasks');

    const sheetRow = PENDING_DATA_START_ROW + rowIdx;
    // Simulate employee editing ONLY Col J (PROOF_INPUT) in My_Pending_Tasks
    const editedCell = pendingSheet.getRange(sheetRow, PENDING_COL.PROOF_INPUT);
    editedCell.setValue('TKT-90421');
    handleSheetEdit({ range: editedCell });

    // Verify Completion_Log has 1 entry, Task_Master updated, Manager_Dashboard synced
    const compSheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
    assert(compSheet.getLastRow() === 2, `Expected 1 Completion_Log row, got ${compSheet.getLastRow() - 1}`);
    const logRow = compSheet.getRange(2, 1, 1, 14).getValues()[0];
    assert(logRow[COMPLETION_COL.PROOF - 1] === 'TKT-90421', 'Ticket ID mismatch in Completion_Log');
    assert(logRow[COMPLETION_COL.SOURCE_CHANNEL - 1] === 'My_Pending_Tasks', 'Source channel mismatch');

    const mgrSheet = ss.getSheetByName(SHEETS.MANAGER);
    const mgrRows = mgrSheet.getRange(MANAGER_DATA_START_ROW, 1, 4, MANAGER_TOTAL_COLS).getValues();
    const mgrTask2 = mgrRows.find(r => r[MANAGER_COL.TASK_ID - 1] === 'TASK-002');
    assert(mgrTask2[MANAGER_COL.LAST_PROOF - 1] === 'TKT-90421', 'Manager_Dashboard did not reflect completion proof');

    return 'Single edit in My_Pending_Tasks!J updated Completion_Log, Task_Master, and Manager_Dashboard';
  });

  // =========================================================================
  // TEST 3: Daily Task Completion Tracking (In-Sheet + WhatsApp Webhook)
  // =========================================================================
  recordResult('Test 3', 'Daily Task Tracking (WhatsApp Proof & Webhook)', () => {
    setupPrototype(day0Morning);

    // Sub-case A: Employee A completes Saturday 2026-12-12 daily task via WhatsApp Webhook/Form
    const rSat = ingestDailyWhatsAppProof(ss, {
      employee: 'Employee A',
      proof: 'WA 17:42 - Dispatch & floor ops closed',
      sourceChannel: 'WhatsApp_Webhook'
    }, new Date(2026, 11, 12, 17, 42, 0));

    assert(rSat.ok, `Webhook daily completion failed: ${rSat.message}`);
    // Next working day after Sat 2026-12-12 skips Sun 2026-12-13 -> Mon 2026-12-14
    assert(rSat.nextDueDate === '2026-12-14', `Expected Monday 2026-12-14 (skip Sunday), got ${rSat.nextDueDate}`);

    // Sub-case B: Invalid vague proof ('done') is rejected
    const rBad = processTaskCompletion(ss, {
      taskId: 'TASK-001',
      proof: 'done',
      actor: 'Employee A',
      nowDate: new Date(2026, 11, 14, 17, 30, 0)
    });
    assert(!rBad.ok && rBad.validationError, 'Placeholder "done" should be rejected for daily proof');

    // Sub-case C: Valid in-sheet daily proof on Monday 2026-12-14 rolls over to Tuesday 2026-12-15
    const rMon = processTaskCompletion(ss, {
      taskId: 'TASK-001',
      proof: 'WA 17:50 - All shifts reported green',
      actor: 'Employee A',
      sourceChannel: 'My_Pending_Tasks',
      nowDate: new Date(2026, 11, 14, 17, 50, 0)
    });
    assert(rMon.ok && rMon.nextDueDate === '2026-12-15', `Expected 2026-12-15, got ${rMon.nextDueDate}`);

    // Sub-case D: Attempting to close future cycle (2026-12-15) on 2026-12-14 is blocked
    const rFuture = processTaskCompletion(ss, {
      taskId: 'TASK-001',
      proof: 'WA 18:05 - Early attempt',
      actor: 'Employee A',
      nowDate: new Date(2026, 11, 14, 18, 5, 0)
    });
    assert(!rFuture.ok && rFuture.validationError, 'Closing future cycle early should be blocked');

    // Sub-case E: Late daily completion (2026-12-15 due, completed morning of 2026-12-16) keeps 2026-12-16 due today!
    const rLateTue = processTaskCompletion(ss, {
      taskId: 'TASK-001',
      proof: 'WA 09:10 - Late Tuesday update',
      actor: 'Employee A',
      nowDate: new Date(2026, 11, 16, 9, 10, 0)
    });
    assert(rLateTue.ok && rLateTue.nextDueDate === '2026-12-16', `Late Tue finished Wed morning should keep Wed 2026-12-16 due, got ${rLateTue.nextDueDate}`);

    return `Sat->${rSat.nextDueDate} (Sun skipped), vague & future-cycle blocked, late Tue->${rLateTue.nextDueDate}`;
  });

  // =========================================================================
  // TEST 4: Same-Day Manager Alert
  // =========================================================================
  recordResult('Test 4', 'Same-Day Manager Alert on Cutoff Breach', () => {
    setupPrototype(day0Morning);

    // Before cutoff (17:15 IST): Portal tasks due at 17:00 + 30m grace = 17:30 -> 0 alerts yet!
    const preCutoff = runSlaCheck(ss, new Date(2026, 11, 12, 17, 15, 0), { dryRun });
    assert(preCutoff.l2AlertsSent === 0, `Expected 0 alerts at 17:15, got ${preCutoff.l2AlertsSent}`);

    // At 17:35 IST: Portal tasks B, C, D (due 17:00) breach 30m grace -> 3 tasks in 1 consolidated Manager alert!
    // Daily task (due 18:00 + 30m = 18:30) does NOT alert yet at 17:35!
    const at1735 = runSlaCheck(ss, new Date(2026, 11, 12, 17, 35, 0), { dryRun });
    assert(at1735.l2AlertsSent === 3, `Expected 3 L2 alerts at 17:35, got ${at1735.l2AlertsSent}`);
    assert(at1735.l3EscalationsSent === 0, 'Expected 0 L3 escalations at 17:35');

    // At 18:35 IST: Daily task (due 18:00 + 30m = 18:30) now triggers L2 alert (1 new L2 alert)
    const at1835 = runSlaCheck(ss, new Date(2026, 11, 12, 18, 35, 0), { dryRun });
    assert(at1835.l2AlertsSent === 1, `Expected 1 L2 alert at 18:35 for Daily task, got ${at1835.l2AlertsSent}`);

    return `17:15->0 alerts, 17:35->3 Portal alerts (batched), 18:35->1 Daily alert`;
  });

  // =========================================================================
  // TEST 5: Manager Action / Acknowledgement & Resolution Tracking
  // =========================================================================
  recordResult('Test 5', 'Manager Acknowledgement & Subsequent Completion Tracking', () => {
    setupPrototype(day0Morning);
    // Trigger L2 alerts at 17:35
    runSlaCheck(ss, new Date(2026, 11, 12, 17, 35, 0), { dryRun });

    // Manager acknowledges TASK-002 in Manager_Dashboard
    const ackRes = recordManagerAcknowledgement(
      ss,
      'TASK-002|2026-12-12',
      'Acknowledged - Following Up',
      'manager@alloinnoware.example.com',
      'Called Employee B; portal maintenance until 20:00',
      new Date(2026, 11, 12, 18, 0, 0)
    );
    assert(ackRes.ok && ackRes.ackStatus === 'ACKNOWLEDGED', 'Manager Ack failed');
    assert(ackRes.underlyingTaskCompleted === false, 'Underlying task should still be OPEN before completion');

    // Employee B later completes TASK-002 at 20:15
    const compRes = processTaskCompletion(ss, {
      taskId: 'TASK-002',
      proof: 'TKT-99812',
      actor: 'Employee B',
      nowDate: new Date(2026, 11, 12, 20, 15, 0)
    });
    assert(compRes.ok && compRes.timeliness === 'LATE', 'Expected LATE completion');

    // Verify Escalation_Log records BOTH Manager Ack AND Task Resolution!
    const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
    const escRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 16).getValues();
    const rowTask2 = escRows.find(r => r[ESCALATION_COL.CYCLE_ID - 1] === 'TASK-002|2026-12-12');
    assert(rowTask2[ESCALATION_COL.ACK_STATUS - 1] === 'ACKNOWLEDGED', 'Escalation_Log ack status mismatch');
    assert(rowTask2[ESCALATION_COL.RESOLUTION_STATUS - 1] === 'RESOLVED_AFTER_ALERT', 'Escalation_Log resolution status mismatch');

    return 'Manager Ack recorded; later completion transitioned Escalation_Log to RESOLVED_AFTER_ALERT';
  });

  // =========================================================================
  // TEST 6: Leadership Escalation (Path A: Unacked Manager; Path B: Unresolved SLA)
  // =========================================================================
  recordResult('Test 6', 'Leadership Escalation (No-Ack & Unresolved-Past-SLA)', () => {
    setupPrototype(day0Morning);
    // 17:35 Day 0: L2 alerts sent for TASK-002, TASK-003, TASK-004
    runSlaCheck(ss, new Date(2026, 11, 12, 17, 35, 0), { dryRun });

    // Manager acknowledges ONLY TASK-002, ignores TASK-003 & TASK-004
    recordManagerAcknowledgement(
      ss,
      'TASK-002|2026-12-12',
      'Acknowledged - Following Up',
      'manager@alloinnoware.example.com',
      'Chasing Employee B',
      new Date(2026, 11, 12, 18, 0, 0)
    );
    // Complete TASK-004 so we isolate TASK-002 (Acked, unresolved) and TASK-003 (Unacked, unresolved)
    processTaskCompletion(ss, {
      taskId: 'TASK-004',
      proof: 'TKT-4401',
      actor: 'Employee D',
      nowDate: new Date(2026, 11, 12, 18, 10, 0)
    });

    // At Day 1 09:40 (16h 5m after 17:35 L2 alert):
    // Path A: TASK-003 (unacknowledged > 16h) MUST escalate to Leadership!
    // TASK-002 (acknowledged, 48h resolution SLA) MUST NOT escalate yet!
    const day1Morning = runSlaCheck(ss, new Date(2026, 11, 13, 9, 40, 0), { dryRun });
    assert(day1Morning.l3EscalationsSent === 1, `Expected 1 L3 escalation (TASK-003 no-ack), got ${day1Morning.l3EscalationsSent}`);
    assert(day1Morning.l3Items[0].taskId === 'TASK-003', 'Expected TASK-003 to escalate for missing Manager Ack');

    // At Day 2 17:05 (48h 5m after Day 0 17:00 due time):
    // Path B: TASK-002 (even though Manager acknowledged!) is STILL unresolved -> MUST escalate to Leadership!
    const day2Evening = runSlaCheck(ss, new Date(2026, 11, 14, 17, 5, 0), { dryRun });
    const t2Esc = day2Evening.l3Items.find(x => x.taskId === 'TASK-002');
    assert(Boolean(t2Esc), 'Expected TASK-002 to escalate at 48h resolution SLA breach despite Manager Ack');

    return 'Path A (TASK-003 unacked @16h) & Path B (TASK-002 acked-but-unresolved @48h) escalated to Leadership';
  });

  // =========================================================================
  // TEST 7: Escalation Timing / SLA Boundary Verification
  // =========================================================================
  recordResult('Test 7', 'SLA Timing Windows & Boundary Verification', () => {
    setupPrototype(day0Morning);
    // Complete portal tasks so we test Daily TASK-001 exact timing boundaries:
    // Due: 18:00 | Grace: 30m -> L2 at 18:30 | Ack SLA: 16h -> L3(NoAck) at Day1 10:30 | Res SLA: 24h -> L3(Unresolved) at Day1 18:00
    processTaskCompletion(ss, { taskId: 'TASK-002', proof: 'TKT-201', nowDate: day0Morning });
    processTaskCompletion(ss, { taskId: 'TASK-003', proof: 'TKT-301', nowDate: day0Morning });
    processTaskCompletion(ss, { taskId: 'TASK-004', proof: 'TKT-401', nowDate: day0Morning });

    const r1829 = runSlaCheck(ss, new Date(2026, 11, 12, 18, 29, 0), { dryRun });
    assert(r1829.l2AlertsSent === 0, 'Should NOT alert at 18:29 (1m before 30m grace ends)');

    const r1830 = runSlaCheck(ss, new Date(2026, 11, 12, 18, 30, 0), { dryRun });
    assert(r1830.l2AlertsSent === 1, 'Should alert exactly at 18:30');

    const r1029 = runSlaCheck(ss, new Date(2026, 11, 13, 10, 29, 0), { dryRun });
    assert(r1029.l3EscalationsSent === 0, 'Should NOT escalate at 10:29 (1m before 16h Ack SLA)');

    const r1030 = runSlaCheck(ss, new Date(2026, 11, 13, 10, 30, 0), { dryRun });
    assert(r1030.l3EscalationsSent === 1, 'Should escalate exactly at 10:30 (16h after 18:30)');

    return 'Verified exact minute boundaries: 18:29(0) -> 18:30(L2) -> 10:29(0) -> 10:30(L3)';
  });

  // =========================================================================
  // TEST 8: Idempotency — Zero Duplicate Cycles, Completions, or Alerts
  // =========================================================================
  recordResult('Test 8', 'Idempotency (No Duplicate Cycles, Logs, or Alerts)', () => {
    setupPrototype(day0Morning);

    // Run SLA check 5 consecutive times past cutoff
    const tRun = new Date(2026, 11, 12, 19, 0, 0);
    const firstRun = runSlaCheck(ss, tRun, { dryRun });
    assert(firstRun.l2AlertsSent === 4, `Expected 4 L2 alerts on first run, got ${firstRun.l2AlertsSent}`);

    for (let i = 0; i < 4; i++) {
      const repeatRun = runSlaCheck(ss, new Date(2026, 11, 12, 19, 15 + i * 5, 0), { dryRun });
      assert(repeatRun.l2AlertsSent === 0, `Repeat run ${i + 2} sent duplicate L2 alert!`);
      assert(repeatRun.l3EscalationsSent === 0, `Repeat run ${i + 2} sent duplicate L3 alert!`);
    }

    // Attempt duplicate completion of the exact same Cycle ID
    const c1 = processTaskCompletion(ss, {
      taskId: 'TASK-002',
      expectedCycleId: 'TASK-002|2026-12-12',
      proof: 'TKT-8888',
      nowDate: new Date(2026, 11, 12, 19, 45, 0)
    });
    const c2 = processTaskCompletion(ss, {
      taskId: 'TASK-002',
      expectedCycleId: 'TASK-002|2026-12-12',
      proof: 'TKT-8888',
      nowDate: new Date(2026, 11, 12, 19, 46, 0)
    });
    assert(c1.ok === true, 'First completion should succeed');
    assert(c2.ok === false && c2.duplicate === true, 'Second completion for same Cycle ID must be rejected');

    const compSheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
    assert(compSheet.getLastRow() === 2, 'Expected strictly 1 row in Completion_Log');

    const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
    assert(escSheet.getLastRow() === 5, 'Expected strictly 4 rows in Escalation_Log (no duplicates)');

    return '5 repeated SLA checks -> 0 duplicate alerts; duplicate Cycle ID submission blocked cleanly';
  });

  // Write Test_Results sheet
  const resSheet = getOrCreateCleanSheet(ss, SHEETS.TEST_RESULTS);
  resSheet.appendRow(['Test ID', 'Test Scenario', 'Status', 'Verification Details', 'Executed At']);
  const execTs = formatTimestamp(new Date(), DEFAULT_SETTINGS.TIMEZONE);
  const outRows = results.map(r => [r.testId, r.name, r.status, r.detail, execTs]);
  resSheet.getRange(2, 1, outRows.length, 5).setValues(outRows);
  styleHeaderRow(resSheet, 1, 5, '#0f172a');

  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('PASS').setBackground('#dcfce7').setFontColor('#166534').setBold(true)
      .setRanges([resSheet.getRange('C2:C20')]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('FAIL').setBackground('#fee2e2').setFontColor('#991b1b').setBold(true)
      .setRanges([resSheet.getRange('C2:C20')]).build()
  ];
  resSheet.setConditionalFormatRules(rules);

  if (resetAfter) {
    setupPrototype(new Date());
  }

  return results;
}
