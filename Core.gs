/**
 * Core business logic for Allo Innoware Recurring Task Tracking,
 * Single-Point Completion, Daily Task Ingestion, Manager Alerts,
 * Manager Acknowledgement, and Leadership Escalation.
 *
 * All core functions accept an explicit `nowDate` parameter so both
 * production triggers and automated tests execute identical code paths.
 */

/**
 * Validates completion proof according to Proof Type.
 */
function validateProof(proofValue, proofType, settings) {
  const raw = proofValue === null || proofValue === undefined ? '' : String(proofValue).trim();
  if (!raw) {
    return { valid: false, reason: 'Proof cannot be empty.', normalized: '' };
  }

  const lower = raw.toLowerCase();
  const blockedPlaceholders = new Set(['done', 'ok', 'yes', 'na', 'n/a', 'none', '-', 'test', 'completed']);

  if (proofType === 'TICKET_ID') {
    const minLen = Number(settings.MIN_TICKET_ID_LENGTH) || 4;
    if (blockedPlaceholders.has(lower)) {
      return { valid: false, reason: 'Enter a valid Portal Ticket ID (e.g. TKT-1042), not a generic word.', normalized: '' };
    }
    if (raw.length < minLen || !/[0-9]/.test(raw)) {
      return {
        valid: false,
        reason: `Ticket ID must be at least ${minLen} characters and contain ticket digits (e.g. TKT-90421).`,
        normalized: ''
      };
    }
    return { valid: true, reason: '', normalized: raw.toUpperCase() };
  }

  // WHATSAPP_REF or general operational proof
  const minWaLen = Number(settings.MIN_WHATSAPP_PROOF_LENGTH) || 5;
  if (blockedPlaceholders.has(lower)) {
    return {
      valid: false,
      reason: 'Enter WhatsApp update proof (e.g. "WA 17:45 - Dispatch clear" or message snippet).',
      normalized: ''
    };
  }
  if (raw.length < minWaLen) {
    return {
      valid: false,
      reason: `Daily proof must be at least ${minWaLen} characters (e.g. "WA 17:45 - Ops update sent").`,
      normalized: ''
    };
  }
  return { valid: true, reason: '', normalized: raw };
}

/**
 * Calculates the next due date (YYYY-MM-DD) for a completed task cycle.
 */
function calculateNextDueDate(task, completedAtDate, settings) {
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const completedYmd = toYmd(completedAtDate, tz);
  const currentDueYmd = toYmd(task.currentDueDate, tz) || completedYmd;
  const freqDays = Math.max(1, Number(task.freqDays) || 1);
  const mode = String(task.recurrenceMode || 'FROM_DUE_DATE').toUpperCase();
  const { workingSet, holidaySet } = getCalendarSets(settings);

  if (mode === 'NEXT_WORKING_DAY' || freqDays === 1) {
    let next = findWorkingDay(currentDueYmd, workingSet, holidaySet, false);
    if (next < completedYmd) {
      next = findWorkingDay(completedYmd, workingSet, holidaySet, true);
    }
    return next;
  }

  if (mode === 'FROM_COMPLETION') {
    const candidate = addDaysYmd(completedYmd, freqDays);
    return findWorkingDay(candidate, workingSet, holidaySet, true);
  }

  // Default: FROM_DUE_DATE (preserves fixed 7/15/30-day cadence, advancing past completedYmd if late)
  let candidate = addDaysYmd(currentDueYmd, freqDays);
  let guard = 0;
  while (candidate <= completedYmd && guard < 100) {
    candidate = addDaysYmd(candidate, freqDays);
    guard++;
  }
  return findWorkingDay(candidate, workingSet, holidaySet, true);
}

/**
 * Reads all rows from Task_Master as structured objects.
 */
function readTaskMaster(ss, settings) {
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const sheet = ss.getSheetByName(SHEETS.MASTER);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, MASTER_TOTAL_COLS).getValues();
  const tasks = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const taskId = String(r[MASTER_COL.TASK_ID - 1] || '').trim();
    if (!taskId) continue;

    const activeRaw = r[MASTER_COL.ACTIVE - 1];
    const isActive = activeRaw === true || String(activeRaw).toUpperCase() === 'TRUE' || String(activeRaw).toUpperCase() === 'YES';

    const dueYmd = toYmd(r[MASTER_COL.CURRENT_DUE_DATE - 1], tz);
    const cycleId = String(r[MASTER_COL.CURRENT_CYCLE_ID - 1] || '').trim() || (dueYmd ? buildCycleId(taskId, dueYmd) : '');

    tasks.push({
      rowIndex: i + 2,
      taskId,
      taskName: String(r[MASTER_COL.TASK_NAME - 1] || '').trim(),
      description: String(r[MASTER_COL.DESCRIPTION - 1] || '').trim(),
      assignedTo: String(r[MASTER_COL.ASSIGNED_TO - 1] || '').trim(),
      assigneeEmail: String(r[MASTER_COL.ASSIGNEE_EMAIL - 1] || '').trim(),
      freqLabel: String(r[MASTER_COL.FREQ_LABEL - 1] || '').trim(),
      freqDays: Number(r[MASTER_COL.FREQ_DAYS - 1]) || 1,
      recurrenceMode: String(r[MASTER_COL.RECURRENCE_MODE - 1] || 'FROM_DUE_DATE').trim(),
      dueTime: normalizeTimeStr(r[MASTER_COL.DUE_TIME - 1], tz),
      proofType: String(r[MASTER_COL.PROOF_TYPE - 1] || 'TICKET_ID').trim().toUpperCase(),
      managerEmail: String(r[MASTER_COL.MANAGER_EMAIL - 1] || '').trim() || settings.MANAGER_EMAIL,
      leadershipEmail: String(r[MASTER_COL.LEADERSHIP_EMAIL - 1] || '').trim() || settings.LEADERSHIP_EMAIL,
      resolutionSlaHrs: Number(r[MASTER_COL.RESOLUTION_SLA_HRS - 1]) || Number(settings.DEFAULT_RESOLUTION_SLA_HOURS) || 48,
      active: isActive,
      currentCycleId: cycleId,
      currentDueDate: dueYmd,
      cycleStatus: String(r[MASTER_COL.CYCLE_STATUS - 1] || 'PENDING').trim(),
      lastCompletedAt: r[MASTER_COL.LAST_COMPLETED_AT - 1] ? String(r[MASTER_COL.LAST_COMPLETED_AT - 1]).trim() : '',
      lastCompletedBy: String(r[MASTER_COL.LAST_COMPLETED_BY - 1] || '').trim(),
      lastProof: String(r[MASTER_COL.LAST_PROOF - 1] || '').trim(),
      l2AlertSentAt: r[MASTER_COL.L2_ALERT_SENT_AT - 1] ? String(r[MASTER_COL.L2_ALERT_SENT_AT - 1]).trim() : '',
      managerAckStatus: String(r[MASTER_COL.MANAGER_ACK_STATUS - 1] || 'NONE').trim(),
      managerAckBy: String(r[MASTER_COL.MANAGER_ACK_BY - 1] || '').trim(),
      managerAckAt: r[MASTER_COL.MANAGER_ACK_AT - 1] ? String(r[MASTER_COL.MANAGER_ACK_AT - 1]).trim() : '',
      managerNotes: String(r[MASTER_COL.MANAGER_NOTES - 1] || '').trim(),
      l3EscalatedAt: r[MASTER_COL.L3_ESCALATED_AT - 1] ? String(r[MASTER_COL.L3_ESCALATED_AT - 1]).trim() : '',
      escalationReason: String(r[MASTER_COL.ESCALATION_REASON - 1] || '').trim()
    });
  }
  return tasks;
}

/**
 * Returns Set of Cycle IDs already logged in Completion_Log.
 */
function getCompletedCycleIds(ss) {
  const sheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
  const set = new Set();
  if (!sheet || sheet.getLastRow() < 2) return set;

  const vals = sheet.getRange(2, COMPLETION_COL.CYCLE_ID, sheet.getLastRow() - 1, 1).getValues();
  for (const [c] of vals) {
    const id = String(c || '').trim();
    if (id) set.add(id);
  }
  return set;
}

/**
 * Returns Set of Dedup Keys ("CycleID|AlertLevel") already logged in Escalation_Log.
 */
function getSentEscalationDedupKeys(ss) {
  const sheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  const set = new Set();
  if (!sheet || sheet.getLastRow() < 2) return set;

  const vals = sheet.getRange(2, ESCALATION_COL.DEDUP_KEY, sheet.getLastRow() - 1, 1).getValues();
  for (const [k] of vals) {
    const key = String(k || '').trim();
    if (key) set.add(key);
  }
  return set;
}

/**
 * Computes live status label for a task cycle relative to todayYmd.
 */
function computeCycleStatusLabel(dueYmd, todayYmd, isCompleted) {
  if (isCompleted) return 'COMPLETED';
  if (!dueYmd) return 'PENDING';
  if (dueYmd < todayYmd) return 'OVERDUE';
  if (dueYmd === todayYmd) return 'DUE TODAY';
  return 'UPCOMING';
}

/**
 * Single-point completion processor:
 * Validates proof, checks idempotency against Completion_Log, appends log,
 * closes any open Escalation_Log entry, advances Task_Master to next cycle,
 * and refreshes employee & manager views.
 */
function processTaskCompletion(ss, opts) {
  const nowDate = opts.nowDate instanceof Date ? opts.nowDate : new Date();
  const settings = loadSettings(ss);
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const todayYmd = toYmd(nowDate, tz);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { ok: false, message: 'System busy; please retry in a moment.' };
  }

  try {
    const tasks = readTaskMaster(ss, settings);
    const task = tasks.find(t => t.taskId === String(opts.taskId || '').trim());
    if (!task) {
      return { ok: false, message: `Task ID "${opts.taskId}" not found in Task_Master.` };
    }

    const cycleId = String(opts.expectedCycleId || task.currentCycleId).trim();
    const completedCycles = getCompletedCycleIds(ss);

    // Idempotency guard: never allow duplicate completion of the same Cycle ID
    if (completedCycles.has(cycleId)) {
      return {
        ok: false,
        duplicate: true,
        cycleId,
        message: `Cycle ${cycleId} is already completed. Duplicate submission ignored.`
      };
    }

    // Also guard if Task_Master already moved past expectedCycleId
    if (opts.expectedCycleId && task.currentCycleId !== cycleId) {
      return {
        ok: false,
        duplicate: true,
        cycleId,
        message: `Cycle ${cycleId} was already closed (current active cycle is ${task.currentCycleId}).`
      };
    }

    // Prevent closing a future cycle early
    if (task.currentDueDate && task.currentDueDate > todayYmd) {
      return {
        ok: false,
        validationError: true,
        cycleId,
        message: `${task.taskName} is not due until ${task.currentDueDate}.`
      };
    }

    const validation = validateProof(opts.proof, task.proofType, settings);
    if (!validation.valid) {
      return {
        ok: false,
        validationError: true,
        cycleId,
        message: validation.reason
      };
    }

    const dueDateTime = combineDateAndTime(task.currentDueDate, task.dueTime);
    const timeliness = nowDate.getTime() <= dueDateTime.getTime() ? 'ON_TIME' : 'LATE';
    const nextDueYmd = calculateNextDueDate(task, nowDate, settings);
    const nextCycleId = buildCycleId(task.taskId, nextDueYmd);
    const completedTs = formatTimestamp(nowDate, tz);
    const actor = String(opts.actor || task.assignedTo || 'Employee').trim();
    const sourceChannel = String(opts.sourceChannel || 'My_Pending_Tasks').trim();
    const notes = String(opts.notes || '').trim();

    // 1. Append immutable record to Completion_Log
    const compSheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
    const nextLogNum = Math.max(1, compSheet.getLastRow());
    const logId = `LOG-${String(nextLogNum).padStart(4, '0')}`;
    compSheet.appendRow([
      logId,
      cycleId,
      task.taskId,
      task.taskName,
      task.assignedTo,
      actor,
      completedTs,
      task.currentDueDate,
      validation.normalized,
      task.proofType,
      sourceChannel,
      timeliness,
      nextDueYmd,
      notes
    ]);

    // 2. Mark any open alerts for this Cycle ID as RESOLVED_AFTER_ALERT in Escalation_Log
    markEscalationsResolvedForCycle(ss, cycleId, completedTs);

    // 3. Advance Task_Master to the next recurring cycle & reset alert state
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const newStatus = computeCycleStatusLabel(nextDueYmd, todayYmd, false);
    const r = task.rowIndex;

    masterSheet.getRange(r, MASTER_COL.CURRENT_CYCLE_ID, 1, 6).setValues([[
      nextCycleId,
      nextDueYmd,
      newStatus,
      completedTs,
      actor,
      validation.normalized
    ]]);

    // Reset L2/L3 alert & manager ack fields for the new cycle
    masterSheet.getRange(r, MASTER_COL.L2_ALERT_SENT_AT, 1, 7).setValues([[
      '',
      'NONE',
      '',
      '',
      '',
      '',
      ''
    ]]);

    // 4. Refresh employee and manager views
    if (!opts.skipSync) {
      syncPendingReport(ss, nowDate, { feedbackTaskId: task.taskId, feedbackMsg: `Closed ${cycleId}; next due ${nextDueYmd}` });
      syncManagerDashboard(ss, nowDate);
    }

    return {
      ok: true,
      logId,
      closedCycleId: cycleId,
      nextCycleId,
      nextDueDate: nextDueYmd,
      timeliness,
      proof: validation.normalized,
      message: `Completed ${task.taskName} (${cycleId}). Next cycle due ${nextDueYmd}.`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Updates Escalation_Log rows matching cycleId when underlying task completes.
 */
function markEscalationsResolvedForCycle(ss, cycleId, resolvedTs) {
  const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  if (!escSheet || escSheet.getLastRow() < 2) return 0;

  const numRows = escSheet.getLastRow() - 1;
  const data = escSheet.getRange(2, 1, numRows, ESCALATION_COL.RESOLVED_AT).getValues();
  let updated = 0;

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][ESCALATION_COL.CYCLE_ID - 1]).trim() === cycleId) {
      escSheet.getRange(i + 2, ESCALATION_COL.RESOLUTION_STATUS, 1, 2).setValues([[
        'RESOLVED_AFTER_ALERT',
        resolvedTs
      ]]);
      updated++;
    }
  }
  return updated;
}

/**
 * Handles external daily task completion (WhatsApp webhook / Google Form / Mobile shortcut).
 * Matches by taskId OR by employee name for Daily tasks, then delegates to processTaskCompletion.
 */
function ingestDailyWhatsAppProof(ss, payload, nowDate) {
  const clock = nowDate instanceof Date ? nowDate : new Date();
  const settings = loadSettings(ss);
  const tasks = readTaskMaster(ss, settings);

  let task = null;
  if (payload.taskId) {
    task = tasks.find(t => t.active && t.taskId === String(payload.taskId).trim());
  }
  if (!task && payload.employee) {
    const empLower = String(payload.employee).trim().toLowerCase();
    task = tasks.find(t =>
      t.active &&
      t.proofType === 'WHATSAPP_REF' &&
      t.assignedTo.toLowerCase() === empLower
    );
  }
  if (!task) {
    return { ok: false, message: 'No active daily WhatsApp task matched for employee/taskId.' };
  }

  const proofText = String(payload.proof || payload.message || '').trim();
  const channel = String(payload.sourceChannel || 'WhatsApp_Webhook').trim();
  const actor = String(payload.employee || task.assignedTo).trim();

  return processTaskCompletion(ss, {
    taskId: task.taskId,
    expectedCycleId: payload.cycleId || task.currentCycleId,
    proof: proofText,
    actor,
    sourceChannel: channel,
    notes: payload.notes || 'Auto-captured daily update',
    nowDate: clock
  });
}

/**
 * Records Manager Acknowledgement & Remarks (from Manager_Dashboard edit or 1-click Web App link).
 * If action is "Escalate Immediately", triggers immediate L3 escalation if not yet escalated.
 */
function recordManagerAcknowledgement(ss, cycleId, action, managerActor, remarks, nowDate) {
  const clock = nowDate instanceof Date ? nowDate : new Date();
  const settings = loadSettings(ss);
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const ackTs = formatTimestamp(clock, tz);
  const actor = String(managerActor || 'Manager').trim();
  const actionStr = String(action || 'Acknowledged - Following Up').trim();
  const combinedRemarks = remarks ? `${actionStr}: ${remarks}` : actionStr;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { ok: false, message: 'System busy; try again.' };
  }

  try {
    const tasks = readTaskMaster(ss, settings);
    const task = tasks.find(t => t.currentCycleId === cycleId);
    const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
    let escUpdated = 0;

    if (escSheet && escSheet.getLastRow() >= 2) {
      const rows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, ESCALATION_COL.RESOLVED_AT).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][ESCALATION_COL.CYCLE_ID - 1]).trim() === cycleId) {
          escSheet.getRange(i + 2, ESCALATION_COL.ACK_STATUS, 1, 4).setValues([[
            'ACKNOWLEDGED',
            actor,
            ackTs,
            combinedRemarks
          ]]);
          escUpdated++;
        }
      }
    }

    if (task) {
      const masterSheet = ss.getSheetByName(SHEETS.MASTER);
      masterSheet.getRange(task.rowIndex, MASTER_COL.MANAGER_ACK_STATUS, 1, 4).setValues([[
        'ACKNOWLEDGED',
        actor,
        ackTs,
        combinedRemarks
      ]]);
    }

    const completedCycles = getCompletedCycleIds(ss);
    const isResolved = completedCycles.has(cycleId);

    // Optional manual immediate escalation by Manager
    if (actionStr.toLowerCase().includes('escalate') && task && !task.l3EscalatedAt) {
      dispatchEscalationsBatch(
        ss,
        settings,
        [{ task, reason: `Manager requested immediate escalation (${combinedRemarks})` }],
        'L3_LEADERSHIP',
        clock,
        false
      );
    }

    syncManagerDashboard(ss, clock);

    return {
      ok: true,
      cycleId,
      ackStatus: 'ACKNOWLEDGED',
      ackBy: actor,
      ackAt: ackTs,
      escalationRowsUpdated: escUpdated,
      underlyingTaskCompleted: isResolved
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Evaluates SLA rules for all active tasks at `nowDate`:
 *  - L2 Same-Day Manager Alert: now >= dueDateTime + MANAGER_ALERT_GRACE_MINS (default 30m)
 *  - L3 Leadership Escalation:
 *      Path A: L2 already sent AND Manager Ack still PENDING_ACK AND (now - L2_Sent) >= MANAGER_ACK_SLA_HOURS
 *      Path B: Task still unresolved AND (now - dueDateTime) >= task.resolutionSlaHrs
 * Guarantees idempotency via Escalation_Log Dedup Keys ("CycleID|AlertLevel") and Task_Master timestamps.
 */
function runSlaCheck(ss, nowDate, options = {}) {
  const clock = nowDate instanceof Date ? nowDate : new Date();
  const settings = loadSettings(ss);
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const todayYmd = toYmd(clock, tz);
  const dryRun = Boolean(options.dryRun);

  const graceRaw = String(settings.MANAGER_ALERT_GRACE_MINS ?? '').trim();
  const graceMins = graceRaw !== '' && !isNaN(Number(graceRaw)) ? Number(graceRaw) : 30;
  const ackRaw = String(settings.MANAGER_ACK_SLA_HOURS ?? '').trim();
  const ackSlaHours = ackRaw !== '' && !isNaN(Number(ackRaw)) ? Number(ackRaw) : 16;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { ok: false, message: 'Could not acquire lock for SLA check.' };
  }

  try {
    const tasks = readTaskMaster(ss, settings);
    const completedCycles = getCompletedCycleIds(ss);
    const sentDedupKeys = getSentEscalationDedupKeys(ss);
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);

    const l2Queue = [];
    const l3Queue = [];

    for (const task of tasks) {
      if (!task.active || !task.currentDueDate) continue;

      const isCompleted = completedCycles.has(task.currentCycleId);
      const liveStatus = computeCycleStatusLabel(task.currentDueDate, todayYmd, isCompleted);
      if (task.cycleStatus !== liveStatus) {
        masterSheet.getRange(task.rowIndex, MASTER_COL.CYCLE_STATUS).setValue(liveStatus);
      }
      if (isCompleted) continue;

      const dueDateTime = combineDateAndTime(task.currentDueDate, task.dueTime);
      const l2TriggerTime = new Date(dueDateTime.getTime() + graceMins * 60000);
      const l2DedupKey = `${task.currentCycleId}|L2_MANAGER`;
      const l3DedupKey = `${task.currentCycleId}|L3_LEADERSHIP`;

      const l2AlreadySent = sentDedupKeys.has(l2DedupKey) || Boolean(task.l2AlertSentAt);
      const l3AlreadySent = sentDedupKeys.has(l3DedupKey) || Boolean(task.l3EscalatedAt);

      if (!l2AlreadySent && clock.getTime() >= l2TriggerTime.getTime()) {
        l2Queue.push({
          task,
          reason: `Task past due cutoff (${task.currentDueDate} ${task.dueTime} + ${graceMins}m grace)`
        });
      }

      // Evaluate L3 Leadership Escalation (only after L2 alert has been raised)
      if (!l3AlreadySent && l2AlreadySent) {
        const l2SentDate = task.l2AlertSentAt ? parseTimestampSafe(task.l2AlertSentAt) : null;
        const ackAtDate = task.managerAckAt ? parseTimestampSafe(task.managerAckAt) : null;
        const ackedAfterL2 =
          task.managerAckStatus === 'ACKNOWLEDGED' &&
          l2SentDate &&
          ackAtDate &&
          ackAtDate.getTime() >= l2SentDate.getTime();

        const ackSlaBreached =
          !ackedAfterL2 &&
          l2SentDate &&
          (clock.getTime() - l2SentDate.getTime()) >= ackSlaHours * 3600000;

        const resolutionSlaBreached =
          (clock.getTime() - dueDateTime.getTime()) >= task.resolutionSlaHrs * 3600000;

        if (ackSlaBreached || resolutionSlaBreached) {
          const reasons = [];
          if (ackSlaBreached) {
            reasons.push(`Manager failed to acknowledge within ${ackSlaHours}h SLA`);
          }
          if (resolutionSlaBreached) {
            reasons.push(`Task unresolved beyond ${task.resolutionSlaHrs}h resolution SLA`);
          }
          l3Queue.push({
            task,
            reason: reasons.join(' & ')
          });
        }
      }
    }

    const l2Results = l2Queue.length > 0
      ? dispatchEscalationsBatch(ss, settings, l2Queue, 'L2_MANAGER', clock, dryRun)
      : { alertsLogged: 0, emailsSent: 0, items: [] };

    const l3Results = l3Queue.length > 0
      ? dispatchEscalationsBatch(ss, settings, l3Queue, 'L3_LEADERSHIP', clock, dryRun)
      : { alertsLogged: 0, emailsSent: 0, items: [] };

    if (!options.skipSync) {
      syncPendingReport(ss, clock);
      syncManagerDashboard(ss, clock);
    }

    return {
      ok: true,
      checkedAt: formatTimestamp(clock, tz),
      l2AlertsSent: l2Results.alertsLogged,
      l3EscalationsSent: l3Results.alertsLogged,
      emailsDispatched: l2Results.emailsSent + l3Results.emailsSent,
      l2Items: l2Results.items,
      l3Items: l3Results.items
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Parses "YYYY-MM-DD HH:mm:ss" into a local Date object safely.
 */
function parseTimestampSafe(tsStr) {
  if (tsStr instanceof Date) return tsStr;
  const s = String(tsStr || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/);
  if (m) {
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]), Number(m[5]), Number(m[6] || 0));
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

/**
 * Groups alerts by recipient email, sends 1 consolidated email per recipient,
 * appends immutable records to Escalation_Log, and updates Task_Master.
 */
function dispatchEscalationsBatch(ss, settings, queueItems, alertLevel, clock, dryRun) {
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const sentTs = formatTimestamp(clock, tz);
  const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const sentDedupKeys = getSentEscalationDedupKeys(ss);

  const shouldSendEmail = !dryRun && String(settings.SEND_REAL_EMAILS).toUpperCase() === 'TRUE';
  const byRecipient = {};
  const loggedItems = [];

  for (const item of queueItems) {
    const t = item.task;
    const dedupKey = `${t.currentCycleId}|${alertLevel}`;
    if (sentDedupKeys.has(dedupKey)) continue; // Extra safety guard

    const recipient = alertLevel === 'L2_MANAGER' ? t.managerEmail : t.leadershipEmail;
    if (!byRecipient[recipient]) byRecipient[recipient] = [];
    byRecipient[recipient].push(item);
  }

  let emailsSent = 0;
  let alertsLogged = 0;

  for (const recipient of Object.keys(byRecipient)) {
    const items = byRecipient[recipient];
    const subject =
      alertLevel === 'L2_MANAGER'
        ? `[${settings.COMPANY_NAME}] Same-Day Pending Task Alert (${items.length} task${items.length > 1 ? 's' : ''})`
        : `[${settings.COMPANY_NAME}] ESCALATION: Unresolved Recurring Task SLA Breach (${items.length})`;

    const bodyLines = [];
    if (alertLevel === 'L2_MANAGER') {
      bodyLines.push(`Hello Manager,`);
      bodyLines.push('');
      bodyLines.push(`The following recurring task(s) are past their due cutoff as of ${sentTs}:`);
    } else {
      bodyLines.push(`Hello Leadership Team,`);
      bodyLines.push('');
      bodyLines.push(`The following recurring task(s) have breached SLA and are escalated as of ${sentTs}:`);
    }
    bodyLines.push('');

    for (const { task, reason } of items) {
      const ackToken = computeAckToken(task.currentCycleId, settings.WEBHOOK_SHARED_SECRET);
      const ackLink = settings.WEBAPP_URL
        ? `${settings.WEBAPP_URL}?action=ack&cycleId=${encodeURIComponent(task.currentCycleId)}&token=${ackToken}`
        : `(Open Manager_Dashboard tab in Google Sheet to Acknowledge)`;

      bodyLines.push(
        `- [${task.taskId}] ${task.taskName} | Owner: ${task.assignedTo} | Due: ${task.currentDueDate} ${task.dueTime} | Reason: ${reason}`
      );
      if (alertLevel === 'L2_MANAGER') {
        bodyLines.push(`  Acknowledge Action: ${ackLink}`);
      } else {
        bodyLines.push(
          `  Manager Ack Status: ${task.managerAckStatus}${task.managerNotes ? ' (' + task.managerNotes + ')' : ''}`
        );
      }
    }

    bodyLines.push('');
    bodyLines.push(`Sheet URL: ${ss.getUrl()}`);

    if (shouldSendEmail) {
      MailApp.sendEmail({
        to: recipient,
        subject,
        body: bodyLines.join('\n')
      });
      emailsSent++;
    }

    for (const { task, reason } of items) {
      const dedupKey = `${task.currentCycleId}|${alertLevel}`;
      const nextEscNum = Math.max(1, escSheet.getLastRow());
      const alertId = `ESC-${String(nextEscNum).padStart(4, '0')}`;

      escSheet.appendRow([
        alertId,
        task.currentCycleId,
        task.taskId,
        task.taskName,
        task.assignedTo,
        alertLevel,
        dedupKey,
        sentTs,
        recipient,
        reason,
        alertLevel === 'L2_MANAGER' ? 'PENDING_ACK' : (task.managerAckStatus || 'PENDING_ACK'),
        task.managerAckBy || '',
        task.managerAckAt || '',
        task.managerNotes || '',
        'OPEN',
        ''
      ]);
      sentDedupKeys.add(dedupKey);
      alertsLogged++;

      if (alertLevel === 'L2_MANAGER') {
        masterSheet.getRange(task.rowIndex, MASTER_COL.L2_ALERT_SENT_AT, 1, 4).setValues([[
          sentTs,
          'PENDING_ACK',
          '',
          ''
        ]]);
      } else {
        masterSheet.getRange(task.rowIndex, MASTER_COL.L3_ESCALATED_AT, 1, 2).setValues([[
          sentTs,
          reason
        ]]);
      }

      loggedItems.push({
        alertId,
        cycleId: task.currentCycleId,
        taskId: task.taskId,
        alertLevel,
        recipient,
        reason
      });
    }
  }

  return { alertsLogged, emailsSent, items: loggedItems };
}

/**
 * Rebuilds My_Pending_Tasks cleanly while preserving the B2 Employee Filter selection.
 * Shows active tasks sorted by priority (OVERDUE -> DUE TODAY -> UPCOMING).
 */
function syncPendingReport(ss, nowDate, feedbackOpts = {}) {
  const clock = nowDate instanceof Date ? nowDate : new Date();
  const settings = loadSettings(ss);
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const todayYmd = toYmd(clock, tz);

  const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
  if (!pendingSheet) return;

  const selectedEmployee = String(pendingSheet.getRange('B2').getValue() || 'All Team').trim();
  const tasks = readTaskMaster(ss, settings);
  const completedCycles = getCompletedCycleIds(ss);

  const priorityOrder = { 'OVERDUE': 1, 'DUE TODAY': 2, 'UPCOMING': 3, 'COMPLETED': 4 };

  const filtered = tasks
    .filter(t => t.active)
    .filter(t => selectedEmployee === 'All Team' || selectedEmployee === '' || t.assignedTo === selectedEmployee)
    .map(t => {
      const done = completedCycles.has(t.currentCycleId);
      const status = computeCycleStatusLabel(t.currentDueDate, todayYmd, done);
      return { task: t, status };
    })
    .sort((a, b) => {
      const pa = priorityOrder[a.status] || 9;
      const pb = priorityOrder[b.status] || 9;
      if (pa !== pb) return pa - pb;
      return String(a.task.currentDueDate).localeCompare(String(b.task.currentDueDate));
    });

  const maxExisting = Math.max(pendingSheet.getLastRow() - PENDING_DATA_START_ROW + 1, 20);
  pendingSheet.getRange(PENDING_DATA_START_ROW, 1, maxExisting, PENDING_TOTAL_COLS).clearContent();

  if (filtered.length === 0) return;

  const rows = filtered.map(({ task, status }, idx) => {
    const rowNum = PENDING_DATA_START_ROW + idx;
    const proofPrompt = task.proofType === 'WHATSAPP_REF'
      ? 'WhatsApp Update Ref (e.g. WA 17:45 - Ops sent)'
      : 'Portal Ticket ID (e.g. TKT-10421)';
    const statusFormula = `=IF(F${rowNum}="","",IF(J${rowNum}<>"","PROCESSING",IF(F${rowNum}<TODAY(),"OVERDUE",IF(F${rowNum}=TODAY(),"DUE TODAY","UPCOMING"))))`;
    const feedback = feedbackOpts.feedbackTaskId === task.taskId
      ? feedbackOpts.feedbackMsg
      : (status === 'OVERDUE' ? 'Action overdue — enter proof in Col J' : status === 'DUE TODAY' ? 'Due today — enter proof in Col J once done' : 'Scheduled next cycle');

    return [
      task.currentCycleId,
      task.taskId,
      task.taskName,
      task.assignedTo,
      task.freqLabel,
      task.currentDueDate,
      task.dueTime,
      statusFormula,
      proofPrompt,
      '', // Col J: Single-point input cell
      '', // Col K: Optional notes
      feedback
    ];
  });

  pendingSheet.getRange(PENDING_DATA_START_ROW, PENDING_COL.DUE_TIME, rows.length, 1).setNumberFormat('@');
  pendingSheet.getRange(PENDING_DATA_START_ROW, 1, rows.length, PENDING_TOTAL_COLS).setValues(rows);
}

/**
 * Rebuilds Manager_Dashboard from Task_Master so the Manager sees every task,
 * current alert tier, ack status, and underlying task resolution in one view.
 */
function syncManagerDashboard(ss, nowDate) {
  const clock = nowDate instanceof Date ? nowDate : new Date();
  const settings = loadSettings(ss);
  const tz = settings.TIMEZONE || 'Asia/Kolkata';
  const todayYmd = toYmd(clock, tz);

  const mgrSheet = ss.getSheetByName(SHEETS.MANAGER);
  if (!mgrSheet) return;

  const tasks = readTaskMaster(ss, settings).filter(t => t.active);
  const completedCycles = getCompletedCycleIds(ss);

  const maxExisting = Math.max(mgrSheet.getLastRow() - MANAGER_DATA_START_ROW + 1, 20);
  mgrSheet.getRange(MANAGER_DATA_START_ROW, 1, maxExisting, MANAGER_TOTAL_COLS).clearContent();

  if (tasks.length === 0) return;

  const rows = tasks.map((t, idx) => {
    const rowNum = MANAGER_DATA_START_ROW + idx;
    const isCompleted = completedCycles.has(t.currentCycleId);
    const alertTier = t.l3EscalatedAt
      ? 'L3_LEADERSHIP_ESCALATED'
      : t.l2AlertSentAt
      ? 'L2_MANAGER_ALERTED'
      : 'NONE';
    const ackStatus = t.l2AlertSentAt || t.l3EscalatedAt ? (t.managerAckStatus || 'PENDING_ACK') : 'N/A';
    const taskStatusFormula = `=IF(F${rowNum}="","",IF(COUNTIF(Completion_Log!$B:$B,E${rowNum})>0,"COMPLETED",IF(F${rowNum}<TODAY(),"OVERDUE",IF(F${rowNum}=TODAY(),"DUE TODAY","UPCOMING"))))`;
    const resolvedFormula = `=IF(E${rowNum}="","",IF(COUNTIF(Completion_Log!$B:$B,E${rowNum})>0,"YES - COMPLETED","NO - PENDING"))`;

    return [
      t.taskId,
      t.taskName,
      t.assignedTo,
      t.freqLabel,
      t.currentCycleId,
      t.currentDueDate,
      t.dueTime,
      taskStatusFormula,
      alertTier,
      ackStatus,
      '', // Col K: Manager Action dropdown
      t.managerNotes || '',
      t.managerAckAt || '',
      resolvedFormula,
      t.lastCompletedAt || '',
      t.lastProof || ''
    ];
  });

  mgrSheet.getRange(MANAGER_DATA_START_ROW, MANAGER_COL.DUE_TIME, rows.length, 1).setNumberFormat('@');
  mgrSheet.getRange(MANAGER_DATA_START_ROW, 1, rows.length, MANAGER_TOTAL_COLS).setValues(rows);
}
