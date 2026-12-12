/**
 * Configuration, sheet schema definitions, settings loader, and timezone-safe date helpers
 * for the Allo Innoware Recurring Task Tracking & Escalation System.
 */

const SHEETS = {
  PENDING: 'My_Pending_Tasks',
  MANAGER: 'Manager_Dashboard',
  MASTER: 'Task_Master',
  COMPLETION_LOG: 'Completion_Log',
  ESCALATION_LOG: 'Escalation_Log',
  SETTINGS: 'Settings',
  TEST_RESULTS: 'Test_Results'
};

// 1-based column indices for Task_Master
const MASTER_COL = {
  TASK_ID: 1,
  TASK_NAME: 2,
  DESCRIPTION: 3,
  ASSIGNED_TO: 4,
  ASSIGNEE_EMAIL: 5,
  FREQ_LABEL: 6,
  FREQ_DAYS: 7,
  RECURRENCE_MODE: 8,
  DUE_TIME: 9,
  PROOF_TYPE: 10,
  MANAGER_EMAIL: 11,
  LEADERSHIP_EMAIL: 12,
  RESOLUTION_SLA_HRS: 13,
  ACTIVE: 14,
  CURRENT_CYCLE_ID: 15,
  CURRENT_DUE_DATE: 16,
  CYCLE_STATUS: 17,
  LAST_COMPLETED_AT: 18,
  LAST_COMPLETED_BY: 19,
  LAST_PROOF: 20,
  L2_ALERT_SENT_AT: 21,
  MANAGER_ACK_STATUS: 22,
  MANAGER_ACK_BY: 23,
  MANAGER_ACK_AT: 24,
  MANAGER_NOTES: 25,
  L3_ESCALATED_AT: 26,
  ESCALATION_REASON: 27
};
const MASTER_TOTAL_COLS = 27;

// 1-based column indices for My_Pending_Tasks (header on row 5, data starts row 6)
const PENDING_HEADER_ROW = 5;
const PENDING_DATA_START_ROW = 6;
const PENDING_COL = {
  CYCLE_ID: 1,
  TASK_ID: 2,
  TASK_NAME: 3,
  ASSIGNED_TO: 4,
  FREQUENCY: 5,
  DUE_DATE: 6,
  DUE_TIME: 7,
  LIVE_STATUS: 8,
  REQUIRED_PROOF: 9,
  PROOF_INPUT: 10,
  NOTES_INPUT: 11,
  SYSTEM_FEEDBACK: 12
};
const PENDING_TOTAL_COLS = 12;

// 1-based column indices for Manager_Dashboard (header on row 5, data starts row 6)
const MANAGER_HEADER_ROW = 5;
const MANAGER_DATA_START_ROW = 6;
const MANAGER_COL = {
  TASK_ID: 1,
  TASK_NAME: 2,
  ASSIGNED_TO: 3,
  FREQUENCY: 4,
  CYCLE_ID: 5,
  DUE_DATE: 6,
  DUE_TIME: 7,
  TASK_STATUS: 8,
  ALERT_TIER: 9,
  ACK_STATUS: 10,
  MANAGER_ACTION: 11,
  MANAGER_REMARKS: 12,
  ACK_TIMESTAMP: 13,
  TASK_RESOLVED: 14,
  LAST_COMPLETED_AT: 15,
  LAST_PROOF: 16
};
const MANAGER_TOTAL_COLS = 16;

// 1-based column indices for Completion_Log
const COMPLETION_COL = {
  LOG_ID: 1,
  CYCLE_ID: 2,
  TASK_ID: 3,
  TASK_NAME: 4,
  ASSIGNED_TO: 5,
  COMPLETED_BY: 6,
  COMPLETED_AT: 7,
  CYCLE_DUE_DATE: 8,
  PROOF: 9,
  PROOF_TYPE: 10,
  SOURCE_CHANNEL: 11,
  TIMELINESS: 12,
  NEXT_DUE_DATE: 13,
  NOTES: 14
};

// 1-based column indices for Escalation_Log
const ESCALATION_COL = {
  ALERT_ID: 1,
  CYCLE_ID: 2,
  TASK_ID: 3,
  TASK_NAME: 4,
  ASSIGNED_TO: 5,
  ALERT_LEVEL: 6,
  DEDUP_KEY: 7,
  SENT_AT: 8,
  RECIPIENT: 9,
  TRIGGER_REASON: 10,
  ACK_STATUS: 11,
  ACK_BY: 12,
  ACK_AT: 13,
  MANAGER_REMARKS: 14,
  RESOLUTION_STATUS: 15,
  RESOLVED_AT: 16
};

const DEFAULT_SETTINGS = {
  COMPANY_NAME: 'Allo Innoware',
  TIMEZONE: 'Asia/Kolkata',
  WORKING_DAYS: 'Mon,Tue,Wed,Thu,Fri,Sat',
  HOLIDAYS: '2026-12-25,2027-01-26',
  MANAGER_ALERT_GRACE_MINS: '30',
  MANAGER_ACK_SLA_HOURS: '16',
  DEFAULT_RESOLUTION_SLA_HOURS: '48',
  MIN_TICKET_ID_LENGTH: '4',
  MIN_WHATSAPP_PROOF_LENGTH: '5',
  SEND_REAL_EMAILS: 'TRUE',
  MANAGER_EMAIL: 'manager@alloinnoware.example.com',
  LEADERSHIP_EMAIL: 'leadership@alloinnoware.example.com',
  WEBHOOK_SHARED_SECRET: 'allo-ops-secret-token',
  WEBAPP_URL: '',
  AUTO_SYNC_ON_OPEN: 'TRUE'
};

const DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

/**
 * Loads key-value configuration from the Settings sheet with sensible defaults.
 */
function loadSettings(ss) {
  const settings = Object.assign({}, DEFAULT_SETTINGS);
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!sheet) return settings;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return settings;

  const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (const [k, v] of rows) {
    const key = String(k || '').trim();
    if (key) {
      settings[key] = v === null || v === undefined ? '' : String(v).trim();
    }
  }
  return settings;
}

/**
 * Formats a Date (or string) into YYYY-MM-DD in the configured timezone.
 */
function toYmd(val, tz = 'Asia/Kolkata') {
  if (!val) return '';
  if (typeof val === 'string') {
    const trimmed = val.trim();
    const match = trimmed.match(/^(\d{4}-\d{2}-\d{2})/);
    if (match) return match[1];
    const parsed = new Date(trimmed);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
    }
    return '';
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return '';
}

/**
 * Formats a Date into YYYY-MM-DD HH:mm:ss in the configured timezone.
 */
function formatTimestamp(dateObj, tz = 'Asia/Kolkata') {
  const d = dateObj instanceof Date ? dateObj : new Date(dateObj);
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Normalizes a time cell (Date from Sheets time format or "HH:MM" string) into "HH:MM".
 */
function normalizeTimeStr(val, tz = 'Asia/Kolkata') {
  if (!val) return '17:00';
  if (val instanceof Date && !isNaN(val.getTime())) {
    // Sheets converts bare time values like "18:00" into 1899-12-30 Dates;
    // reading Utilities.formatDate in Asia/Kolkata on 1899 dates suffers historical LMT offset shift.
    if (val.getFullYear() < 1950) {
      return `${String(val.getHours()).padStart(2, '0')}:${String(val.getMinutes()).padStart(2, '0')}`;
    }
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  const s = String(val).trim();
  const match = s.match(/^(\d{1,2}):(\d{2})/);
  if (!match) return '17:00';
  const hh = match[1].padStart(2, '0');
  const mm = match[2];
  return `${hh}:${mm}`;
}

/**
 * Parses a YYYY-MM-DD string into a local Date at 00:00:00 (safe from UTC shift).
 */
function parseYmd(ymdStr) {
  const [y, m, d] = String(ymdStr).split('-').map(Number);
  return new Date(y, m - 1, d, 0, 0, 0, 0);
}

/**
 * Combines a YYYY-MM-DD date string and HH:MM time string into a Date object.
 */
function combineDateAndTime(ymdStr, hhmmStr) {
  const [y, m, d] = String(ymdStr).split('-').map(Number);
  const [hh, mm] = normalizeTimeStr(hhmmStr).split(':').map(Number);
  return new Date(y, m - 1, d, hh, mm, 0, 0);
}

/**
 * Adds N calendar days to a YYYY-MM-DD string and returns YYYY-MM-DD.
 */
function addDaysYmd(ymdStr, days) {
  const dt = parseYmd(ymdStr);
  dt.setDate(dt.getDate() + Number(days));
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Parses working days and holiday strings into Sets.
 */
function getCalendarSets(settings) {
  const workingSet = new Set(
    String(settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri,Sat')
      .split(',')
      .map(s => s.trim())
      .filter(Boolean)
  );
  const holidaySet = new Set(
    String(settings.HOLIDAYS || '')
      .split(',')
      .map(s => s.trim())
      .filter(Boolean)
  );
  return { workingSet, holidaySet };
}

/**
 * Returns true if the YYYY-MM-DD date is a configured working day and not a holiday.
 */
function isWorkingDay(ymdStr, workingSet, holidaySet) {
  if (holidaySet.has(ymdStr)) return false;
  const dt = parseYmd(ymdStr);
  const dayName = DAY_NAMES[dt.getDay()];
  return workingSet.has(dayName);
}

/**
 * Returns the first working day strictly AFTER afterYmdStr (or ON/AFTER if inclusive=true).
 */
function findWorkingDay(startYmd, workingSet, holidaySet, inclusive = false) {
  let cursor = inclusive ? startYmd : addDaysYmd(startYmd, 1);
  for (let i = 0; i < 60; i++) {
    if (isWorkingDay(cursor, workingSet, holidaySet)) {
      return cursor;
    }
    cursor = addDaysYmd(cursor, 1);
  }
  return cursor;
}

/**
 * Builds a deterministic Cycle ID from Task ID and Due Date.
 */
function buildCycleId(taskId, dueYmd) {
  return `${String(taskId).trim()}|${String(dueYmd).trim()}`;
}

/**
 * Generates a deterministic lightweight token for 1-click email acknowledgement links.
 */
function computeAckToken(cycleId, secret) {
  const raw = `${cycleId}::${secret}`;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return digest
    .map(b => ((b < 0 ? b + 256 : b).toString(16).padStart(2, '0')))
    .join('')
    .slice(0, 16);
}
