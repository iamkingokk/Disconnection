import {
  AppsScriptConnection,
  CallLogEntry,
  NotificationItem,
  PhoneCallRecord,
  ProductCollectionRecord,
  TaskItem,
} from '../types/portal';
import {
  formatBangladeshMobile,
  formatPortalDate,
  isValidAppsScriptUrl,
} from '../utils/portalLogic';

function normalizeProductDates(
  r: ProductCollectionRecord
): ProductCollectionRecord {
  return {
    ...r,
    mobileNumber: formatBangladeshMobile(r.mobileNumber),
    endDate: formatPortalDate(r.endDate),
    openingDate: formatPortalDate(r.openingDate),
    reconnectCallDate: r.reconnectCallDate
      ? formatPortalDate(r.reconnectCallDate)
      : r.reconnectCallDate,
  };
}

function normalizePhoneCallDates(r: PhoneCallRecord): PhoneCallRecord {
  return {
    ...r,
    mobile: formatBangladeshMobile(r.mobile),
    expDate: formatPortalDate(r.expDate),
    lastLogout: formatPortalDate(r.lastLogout),
    created: formatPortalDate(r.created),
    dob: formatPortalDate(r.dob),
    lastCalledAt: r.lastCalledAt ? formatPortalDate(r.lastCalledAt) : '',
    followUpDate: r.followUpDate
      ? formatPortalDate(r.followUpDate)
      : r.followUpDate,
  };
}

function normalizeTaskDates(t: TaskItem): TaskItem {
  return {
    ...t,
    mobile: formatBangladeshMobile(t.mobile),
    calledAt: formatPortalDate(t.calledAt),
    assignedAt: t.assignedAt ? formatPortalDate(t.assignedAt) : '',
  };
}

function normalizeCallLogDates(l: CallLogEntry): CallLogEntry {
  return {
    ...l,
    mobile: formatBangladeshMobile(l.mobile),
    calledAt: formatPortalDate(l.calledAt),
  };
}

export interface GasApiResponse<T = Record<string, unknown>> {
  ok: boolean;
  message?: string;
  error?: string;
  data?: T;
}

async function callAppsScriptProxy<T = Record<string, unknown>>(
  webAppUrl: string,
  action: string,
  data: Record<string, unknown> = {}
): Promise<GasApiResponse<T>> {
  if (!isValidAppsScriptUrl(webAppUrl)) {
    return {
      ok: false,
      error:
        'Please enter a valid Google Apps Script Web App URL (https://script.google.com/macros/s/.../exec).',
    };
  }

  try {
    const res = await fetch('/api/gas-proxy', {
      method: 'POST',
      cache: 'no-store',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        url: webAppUrl.trim(),
        method: 'POST',
        payload: { action, ...data },
      }),
    });

    const json = (await res.json()) as GasApiResponse<T>;
    if (!res.ok || json.ok !== true) {
      return {
        ok: false,
        error: json.error || `Apps Script responded with status ${res.status}`,
      };
    }
    return { ...json, ok: true };
  } catch (err) {
    return {
      ok: false,
      error:
        err instanceof Error
          ? err.message
          : 'Network error connecting to Apps Script.',
    };
  }
}

export async function testAppsScriptConnection(
  connection: AppsScriptConnection
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'ping', {
    target: connection.target,
    connectionName: connection.name,
  });
}

export async function initializeMonthlySheets(
  connection: AppsScriptConnection
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'initSheets', {
    target: connection.target,
  });
}

export async function syncProductRecordToSheet(
  connection: AppsScriptConnection,
  record: ProductCollectionRecord,
  mode: 'upsert' | 'delete' = 'upsert'
): Promise<GasApiResponse> {
  return callAppsScriptProxy(
    connection.webAppUrl,
    mode === 'delete' ? 'deleteProduct' : 'upsertProduct',
    {
      month: record.month,
      record: normalizeProductDates(record),
    }
  );
}

export async function syncPhoneCallRecordToSheet(
  connection: AppsScriptConnection,
  record: PhoneCallRecord
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'upsertPhoneCall', {
    record: normalizePhoneCallDates(record),
  });
}

export async function syncTaskRecordToSheet(
  connection: AppsScriptConnection,
  task: TaskItem,
  mode: 'upsert' | 'delete' = 'upsert'
): Promise<GasApiResponse> {
  return callAppsScriptProxy(
    connection.webAppUrl,
    mode === 'delete' ? 'deleteTask' : 'upsertTask',
    {
      record: normalizeTaskDates(task),
    }
  );
}

export async function syncCallLogToSheet(
  connection: AppsScriptConnection,
  log: CallLogEntry
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'logCallEntry', {
    record: normalizeCallLogDates(log),
  });
}

export async function syncAllRecordsToSheet(
  connection: AppsScriptConnection,
  products: ProductCollectionRecord[],
  phoneCalls: PhoneCallRecord[],
  tasks: TaskItem[] = [],
  callLogs: CallLogEntry[] = [],
  only?: Array<'products' | 'phoneCalls' | 'tasks' | 'callLogs'>
): Promise<GasApiResponse> {
  const allowProducts = !only || only.includes('products');
  const allowPhoneCalls = !only || only.includes('phoneCalls');
  const allowTasks = !only || only.includes('tasks');
  const allowCallLogs = !only || only.includes('callLogs');

  // Guard: never let an empty local browser cache wipe non-empty Google Sheet tabs via bulkSync
  const syncProducts =
    allowProducts &&
    products.length > 0 &&
    (connection.target === 'product_collection' || connection.target === 'unified');
  const syncPhoneCalls =
    allowPhoneCalls &&
    phoneCalls.length > 0 &&
    (connection.target === 'phone_call' || connection.target === 'unified');
  const syncTasks =
    allowTasks &&
    tasks.length > 0 &&
    (connection.target === 'task_list' || connection.target === 'unified');
  const syncCallLogs =
    allowCallLogs &&
    callLogs.length > 0 &&
    (connection.target === 'phone_call' || connection.target === 'unified');

  if (!syncProducts && !syncPhoneCalls && !syncTasks && !syncCallLogs) {
    return {
      ok: true,
      message: 'No non-empty local datasets to push (Google Sheet preserved).',
    };
  }

  return callAppsScriptProxy(connection.webAppUrl, 'bulkSync', {
    target: connection.target,
    syncProducts,
    syncPhoneCalls,
    syncTasks,
    syncCallLogs,
    products: syncProducts ? products.map(normalizeProductDates) : [],
    phoneCalls: syncPhoneCalls ? phoneCalls.map(normalizePhoneCallDates) : [],
    tasks: syncTasks ? tasks.map(normalizeTaskDates) : [],
    callLogs: syncCallLogs ? callLogs.map(normalizeCallLogDates) : [],
  });
}

/**
 * Additive batch upsert for Phone Call rows (merges by Username without clearing untouched Google Sheet rows).
 * Falls back cleanly to sequential `upsertPhoneCall` calls if an older Code.gs deployment is active.
 */
export async function upsertPhoneCallsBatch(
  connection: AppsScriptConnection,
  records: PhoneCallRecord[]
): Promise<GasApiResponse> {
  if (records.length === 0) {
    return { ok: true, message: 'No new Phone Call records to upload.' };
  }
  const normalized = records.map(normalizePhoneCallDates);
  const res = await callAppsScriptProxy(
    connection.webAppUrl,
    'upsertPhoneCallsBatch',
    { records: normalized }
  );
  if (!res.ok && /Unknown action/i.test(res.error || '')) {
    let lastMsg = '';
    for (const r of normalized) {
      const single = await callAppsScriptProxy(
        connection.webAppUrl,
        'upsertPhoneCall',
        { record: r }
      );
      if (!single.ok) return single;
      lastMsg = single.message || lastMsg;
    }
    return {
      ok: true,
      message: lastMsg || `Merged ${normalized.length} Phone Call row(s) to Google Sheet.`,
    };
  }
  return res;
}

/**
 * Additive batch upsert for Product Collection rows (merges by User ID within target month sheets without clearing untouched rows).
 * Falls back cleanly to sequential `upsertProduct` calls if an older Code.gs deployment is active.
 */
export async function upsertProductsBatch(
  connection: AppsScriptConnection,
  records: ProductCollectionRecord[]
): Promise<GasApiResponse> {
  if (records.length === 0) {
    return { ok: true, message: 'No new Product Collection records to upload.' };
  }
  const normalized = records.map(normalizeProductDates);
  const res = await callAppsScriptProxy(
    connection.webAppUrl,
    'upsertProductsBatch',
    { records: normalized }
  );
  if (!res.ok && /Unknown action/i.test(res.error || '')) {
    let lastMsg = '';
    for (const r of normalized) {
      const single = await callAppsScriptProxy(
        connection.webAppUrl,
        'upsertProduct',
        { month: r.month, record: r }
      );
      if (!single.ok) return single;
      lastMsg = single.message || lastMsg;
    }
    return {
      ok: true,
      message: lastMsg || `Merged ${normalized.length} Product Collection row(s) to Google Sheet.`,
    };
  }
  return res;
}

export async function pullAllRecordsFromSheet(
  connection: AppsScriptConnection
): Promise<
  GasApiResponse<{
    products?: ProductCollectionRecord[];
    phoneCalls?: PhoneCallRecord[];
    tasks?: TaskItem[];
    callLogs?: CallLogEntry[];
  }>
> {
  return callAppsScriptProxy(connection.webAppUrl, 'fetchAll', {
    target: connection.target,
  });
}

export async function pushNotificationToSheet(
  connection: AppsScriptConnection,
  notification: NotificationItem
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'logNotification', {
    notification: {
      ...notification,
      timestamp: formatPortalDate(notification.timestamp),
    },
  });
}

export const GOOGLE_APPS_SCRIPT_CODE = `/**
 * ============================================================================
 * FiberFlow Portal — Google Apps Script API Backend (Code.gs / .js)
 * ============================================================================
 * Sheet Architecture:
 * - "Phone Call"   -> Single page/tab for all Expired & Lock phone call records
 * - "Task List"    -> Single page/tab for caller-scoped pending tasks
 * - "Jan".."Dec"   -> 12 separate monthly tabs for Product Collection
 * - "Call_Logs"    -> Monthly agent call history
 * - "Notifications"-> Live portal activity audit
 *
 * Deployment Steps:
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Delete default code, paste this entire script, and click Save
 * 3. Click Deploy -> New deployment -> Select type: "Web app"
 * 4. Execute as: "Me" | Who has access: "Anyone"
 * 5. Authorize permissions, copy the Web App URL (https://script.google.com/macros/s/.../exec)
 * 6. Paste the URL in FiberFlow Portal -> Google Sheet API -> Click "Test API" & "Init All Sheets"
 * ============================================================================
 */

const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const FULL_MONTH_NAMES = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const PHONE_CALL_SHEET_NAME = 'Phone Call';
const TASK_LIST_SHEET_NAME = 'Task List';
const SHEET_DATE_NUMBER_FORMAT = 'd mmmm yyyy';

const PRODUCT_HEADERS = [
  'S/L No','User Name','User ID','User Address','Mobile Number','Plan',
  'Reason for Leaving','Line Category','End Date','Opening Date',
  'ONU Serial No.','ONU','Fiber','TJ','Adapter','Remarks','Input By','Open By',
  'Task ID','Assigned User'
];

const PHONE_CALL_HEADERS = [
  'SN','Cust ID','Username','Name','Package','Balance','Exp Date','Last Logout',
  'Mobile','Created','Status','Flat/Level','House','Road','Area','IP','POP',
  'Group','Net Bill','VLAN/Box','NID','Email','Discount','Bill Cycle','Remarks',
  'DoB','Used Months','District','Thana','Call By','1st Call Remarks',
  '2nd Call Remarks','Reason','Last Called At','Done For Task','Task ID'
];

const TASK_LIST_HEADERS = [
  'Task ID','SN','Cust ID','Username','Name','Mobile','Address','Plan',
  'Call Status','Call Reason','Call Remarks','Call By','Called At','Status',
  'Assigned User','Target Month','Assigned By','Assigned At','Product Collection ID',
  'Call By User ID','Reason for Leaving'
];

const CALL_LOG_HEADERS = [
  'Log ID','Call Date','Month','Year','Call By','Username','Customer Name',
  'Mobile','Status','Reason','1st Call Remarks','2nd Call Remarks'
];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatPortalDateForSheet_(val, ss) {
  if (val === null || val === undefined || val === '') return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    const tz = ss ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
    return Utilities.formatDate(val, tz, 'd MMMM yyyy');
  }
  const raw = String(val).trim();
  if (!raw) return '';
  const ymd = raw.match(/^(\\d{4})[-/](\\d{1,2})[-/](\\d{1,2})(?:[T\\s].*)?$/);
  if (ymd && !/Z$|[+-]\\d{2}:?\\d{2}$/i.test(raw)) {
    const mIdx = Number(ymd[2]) - 1;
    const dNum = Number(ymd[3]);
    if (mIdx >= 0 && mIdx <= 11 && dNum >= 1 && dNum <= 31) {
      return dNum + ' ' + FULL_MONTH_NAMES[mIdx] + ' ' + ymd[1];
    }
  }
  const dmy = raw.match(/^(\\d{1,2})[-/](\\d{1,2})[-/](\\d{4})(?:[T\\s].*)?$/);
  if (dmy) {
    const dNum = Number(dmy[1]);
    const mIdx = Number(dmy[2]) - 1;
    if (mIdx >= 0 && mIdx <= 11 && dNum >= 1 && dNum <= 31) {
      return dNum + ' ' + FULL_MONTH_NAMES[mIdx] + ' ' + dmy[3];
    }
  }
  const parsed = new Date(raw);
  if (!isNaN(parsed.getTime())) {
    const tz = ss ? ss.getSpreadsheetTimeZone() : Session.getScriptTimeZone();
    return Utilities.formatDate(parsed, tz, 'd MMMM yyyy');
  }
  return raw;
}

function formatDateColumnsInSheet_(sheet, startRow, numRows, colIndices) {
  if (!sheet || numRows <= 0 || !colIndices || !colIndices.length) return;
  for (let i = 0; i < colIndices.length; i++) {
    sheet.getRange(startRow, colIndices[i], numRows, 1).setNumberFormat(SHEET_DATE_NUMBER_FORMAT);
  }
}

function formatMobileForSheet_(val) {
  if (val === null || val === undefined || val === '') return '';
  const s = String(val).trim().replace(/^'+/, '');
  if (!s) return '';
  if (/^1[3-9]\\d{8}$/.test(s)) return '0' + s;
  if (/^1[3-9]\\d{2}[-\\s]?\\d{6}$/.test(s)) return '0' + s;
  return s;
}

function formatTextColumnsInSheet_(sheet, startRow, numRows, colIndices) {
  if (!sheet || numRows <= 0 || !colIndices || !colIndices.length) return;
  for (let i = 0; i < colIndices.length; i++) {
    sheet.getRange(startRow, colIndices[i], numRows, 1).setNumberFormat('@');
  }
}

function getOrRenameSheet(ss, targetName, legacyNames) {
  let sheet = ss.getSheetByName(targetName);
  if (!sheet && legacyNames && legacyNames.length) {
    for (let i = 0; i < legacyNames.length; i++) {
      const legacy = ss.getSheetByName(legacyNames[i]);
      if (legacy) {
        legacy.setName(targetName);
        sheet = legacy;
        break;
      }
    }
  }
  if (!sheet) {
    sheet = ss.insertSheet(targetName);
  }
  return sheet;
}

function ensureMonthlySheets(ss) {
  MONTHS.forEach(function(month) {
    let sheet = ss.getSheetByName(month);
    if (!sheet) {
      sheet = ss.insertSheet(month);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(PRODUCT_HEADERS);
      sheet.getRange(1, 1, 1, PRODUCT_HEADERS.length)
        .setFontWeight('bold')
        .setBackground('#e0f2fe');
      sheet.setFrozenRows(1);
    }
  });
}

function ensurePhoneCallSheet(ss) {
  const sheet = getOrRenameSheet(ss, PHONE_CALL_SHEET_NAME, ['Phone_Calls', 'phone call']);
  if (sheet.getLastRow() === 0) {
    // Row 1 left blank, Row 2 exact headers (matches Row-2 billing dump layout)
    sheet.appendRow(['']);
    sheet.appendRow(PHONE_CALL_HEADERS);
    sheet.getRange(2, 1, 1, PHONE_CALL_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#e0f2fe');
    sheet.setFrozenRows(2);
  }
  return sheet;
}

function ensureTaskListSheet(ss) {
  const sheet = getOrRenameSheet(ss, TASK_LIST_SHEET_NAME, ['Task_List', 'task list']);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(TASK_LIST_HEADERS);
    sheet.getRange(1, 1, 1, TASK_LIST_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#fef3c7');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureCallLogsSheet(ss) {
  let sheet = ss.getSheetByName('Call_Logs');
  if (!sheet) {
    sheet = ss.insertSheet('Call_Logs');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CALL_LOG_HEADERS);
    sheet.getRange(1, 1, 1, CALL_LOG_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#dbeafe');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureNotificationSheet(ss) {
  let sheet = ss.getSheetByName('Notifications');
  if (!sheet) {
    sheet = ss.insertSheet('Notifications');
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Timestamp','Category','Actor','Title','Detail']);
    sheet.getRange(1, 1, 1, 5)
      .setFontWeight('bold')
      .setBackground('#e0f2fe');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doGet() {
  return jsonResponse({
    ok: true,
    service: 'FiberFlow Portal Apps Script API',
    message: 'API endpoint is active and ready for POST requests.'
  });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || 'ping';
    const target = body.target || 'unified';
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        message: 'Connected to "' + ss.getName() + '" successfully.',
        spreadsheetName: ss.getName()
      });
    }

    if (action === 'initSheets') {
      const created = [];
      if (target === 'product_collection' || target === 'unified') {
        ensureMonthlySheets(ss);
        created.push('Jan–Dec (12 separate sheets)');
      }
      if (target === 'phone_call' || target === 'unified') {
        ensurePhoneCallSheet(ss);
        ensureCallLogsSheet(ss);
        created.push('Phone Call (single sheet, Row 2 headers) & Call_Logs');
      }
      if (target === 'task_list' || target === 'unified') {
        ensureTaskListSheet(ss);
        created.push('Task List (single sheet)');
      }
      if (target === 'unified') {
        ensureNotificationSheet(ss);
        created.push('Notifications');
      }
      return jsonResponse({
        ok: true,
        message: 'Created/verified: ' + created.join(', ') + '.'
      });
    }

    if (action === 'upsertProduct') {
      ensureMonthlySheets(ss);
      const r = body.record || {};
      const targetUserId = String(r.userId || '').trim().toLowerCase();
      if (!targetUserId) {
        return jsonResponse({ ok: false, error: 'User ID (Username) is required.' });
      }
      const sheet = ss.getSheetByName(body.month || r.month);
      const rowValues = [
        r.slNo, r.userName, r.userId, r.userAddress, formatMobileForSheet_(r.mobileNumber), r.plan,
        r.reasonForLeaving, r.lineCategory,
        formatPortalDateForSheet_(r.endDate, ss),
        formatPortalDateForSheet_(r.openingDate, ss),
        r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
        r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || ''
      ];
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][2]).trim().toLowerCase() === targetUserId) {
          foundRow = i + 1;
          break;
        }
      }
      const writtenRow = foundRow > 0 ? foundRow : sheet.getLastRow() + 1;
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [5]);
      sheet.getRange(writtenRow, 1, 1, PRODUCT_HEADERS.length).setValues([rowValues]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [9, 10]);
      return jsonResponse({ ok: true, message: 'Saved to ' + sheet.getName() + ' sheet.' });
    }

    if (action === 'deleteProduct') {
      ensureMonthlySheets(ss);
      const r = body.record || {};
      const targetUserId = String(r.userId || '').trim().toLowerCase();
      if (!targetUserId) {
        return jsonResponse({ ok: false, error: 'User ID (Username) is required.' });
      }
      const sheet = ss.getSheetByName(body.month || r.month);
      const data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][2]).trim().toLowerCase() === targetUserId) {
          sheet.deleteRow(i + 1);
          break;
        }
      }
      return jsonResponse({ ok: true, message: 'Removed from ' + sheet.getName() + ' sheet.' });
    }

    if (action === 'upsertPhoneCall') {
      const sheet = ensurePhoneCallSheet(ss);
      const r = body.record || {};
      const targetUser = String(r.username || '').trim().toLowerCase();
      if (!targetUser) {
        return jsonResponse({ ok: false, error: 'Username is required (Cust ID alone is not unique).' });
      }
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 2; i < data.length; i++) {
        if (String(data[i][2]).trim().toLowerCase() === targetUser) {
          foundRow = i + 1;
          break;
        }
      }
      const rowValues = [
        r.sn, r.custId, r.username, r.name, r.packageName, r.balance,
        formatPortalDateForSheet_(r.expDate, ss),
        formatPortalDateForSheet_(r.lastLogout, ss),
        formatMobileForSheet_(r.mobile),
        formatPortalDateForSheet_(r.created, ss),
        r.status, r.flatLevel, r.house, r.road,
        r.area, r.ip, r.pop, r.group, r.netBill, r.vlanBox, r.nid, r.email,
        r.discount, r.billCycle, r.remarks,
        formatPortalDateForSheet_(r.dob, ss),
        r.usedMonths, r.district,
        r.thana, r.callBy, r.firstCallRemarks, r.secondCallRemarks, r.reason,
        formatPortalDateForSheet_(r.lastCalledAt || new Date(), ss),
        r.doneForTask ? 'Done' : '', r.taskId || ''
      ];
      const writtenRow = foundRow > 0 ? foundRow : Math.max(sheet.getLastRow() + 1, 3);
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [9]);
      sheet.getRange(writtenRow, 1, 1, PHONE_CALL_HEADERS.length).setValues([rowValues]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [7, 8, 10, 26, 34]);
      return jsonResponse({ ok: true, message: 'Synced to Phone Call sheet for ' + r.username });
    }

    if (action === 'upsertTask') {
      const sheet = ensureTaskListSheet(ss);
      const t = body.record;
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(t.id).trim()) {
          foundRow = i + 1;
          break;
        }
      }
      const rowValues = [
        t.id, t.sn, t.custId, t.username, t.name, formatMobileForSheet_(t.mobile), t.address, t.packagePlan,
        t.callStatus, t.callReason, t.callRemarks || '', t.callBy,
        formatPortalDateForSheet_(t.calledAt, ss),
        t.status,
        t.assignedUserName || '', t.targetMonth || '', t.assignedBy || '',
        formatPortalDateForSheet_(t.assignedAt || '', ss),
        t.productCollectionId || '', t.callByUserId || '', t.reasonForLeaving || ''
      ];
      const writtenRow = foundRow > 0 ? foundRow : sheet.getLastRow() + 1;
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [6]);
      sheet.getRange(writtenRow, 1, 1, TASK_LIST_HEADERS.length).setValues([rowValues]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [13, 18]);
      return jsonResponse({ ok: true, message: 'Synced Task ' + t.id + ' to Task List sheet.' });
    }

    if (action === 'deleteTask') {
      const sheet = ensureTaskListSheet(ss);
      const t = body.record || {};
      const data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][0]).trim() === String(t.id || '').trim()) {
          sheet.deleteRow(i + 1);
          break;
        }
      }
      return jsonResponse({ ok: true, message: 'Removed Task ' + (t.id || '') + ' from Task List sheet.' });
    }

    if (action === 'logCallEntry') {
      const sheet = ensureCallLogsSheet(ss);
      const l = body.record;
      const writtenRow = sheet.getLastRow() + 1;
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [8]);
      sheet.getRange(writtenRow, 1, 1, CALL_LOG_HEADERS.length).setValues([[
        l.id, formatPortalDateForSheet_(l.calledAt, ss), l.month, l.year, l.callBy, l.username, l.customerName,
        formatMobileForSheet_(l.mobile), l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || ''
      ]]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [2]);
      return jsonResponse({ ok: true, message: 'Logged monthly call entry.' });
    }

    if (action === 'logNotification') {
      const sheet = ensureNotificationSheet(ss);
      const n = body.notification;
      sheet.appendRow([formatPortalDateForSheet_(n.timestamp, ss), n.category, n.actorName, n.title, n.detail]);
      formatDateColumnsInSheet_(sheet, sheet.getLastRow(), 1, [1]);
      return jsonResponse({ ok: true, message: 'Notification logged.' });
    }

    if (action === 'upsertProductsBatch') {
      ensureMonthlySheets(ss);
      const records = Array.isArray(body.records) ? body.records : [];
      const byMonth = {};
      records.forEach(function(r) {
        const m = r.month;
        if (!m || MONTHS.indexOf(m) === -1) return;
        if (!byMonth[m]) byMonth[m] = [];
        byMonth[m].push(r);
      });
      let updatedCount = 0;
      let appendedCount = 0;
      Object.keys(byMonth).forEach(function(month) {
        const sheet = ss.getSheetByName(month);
        const existingData = sheet.getDataRange().getValues();
        const rowMap = {};
        for (let i = 1; i < existingData.length; i++) {
          const uid = String(existingData[i][2] || '').trim().toLowerCase();
          if (uid && !rowMap[uid]) rowMap[uid] = i + 1;
        }
        const toAppend = [];
        byMonth[month].forEach(function(r) {
          const targetUserId = String(r.userId || '').trim().toLowerCase();
          if (!targetUserId) return;
          const rowValues = [
            r.slNo, r.userName, r.userId, r.userAddress, formatMobileForSheet_(r.mobileNumber), r.plan,
            r.reasonForLeaving, r.lineCategory,
            formatPortalDateForSheet_(r.endDate, ss),
            formatPortalDateForSheet_(r.openingDate, ss),
            r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
            r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || ''
          ];
          const existingRow = rowMap[targetUserId];
          if (existingRow) {
            formatTextColumnsInSheet_(sheet, existingRow, 1, [5]);
            sheet.getRange(existingRow, 1, 1, PRODUCT_HEADERS.length).setValues([rowValues]);
            formatDateColumnsInSheet_(sheet, existingRow, 1, [9, 10]);
            updatedCount += 1;
          } else {
            toAppend.push(rowValues);
            rowMap[targetUserId] = -1;
            appendedCount += 1;
          }
        });
        if (toAppend.length > 0) {
          const startRow = sheet.getLastRow() + 1;
          formatTextColumnsInSheet_(sheet, startRow, toAppend.length, [5]);
          sheet.getRange(startRow, 1, toAppend.length, PRODUCT_HEADERS.length).setValues(toAppend);
          formatDateColumnsInSheet_(sheet, startRow, toAppend.length, [9, 10]);
        }
      });
      return jsonResponse({
        ok: true,
        message: 'Merged Product Collection batch (' + appendedCount + ' added, ' + updatedCount + ' updated).'
      });
    }

    if (action === 'upsertPhoneCallsBatch') {
      const sheet = ensurePhoneCallSheet(ss);
      const records = Array.isArray(body.records) ? body.records : [];
      const existingData = sheet.getDataRange().getValues();
      const startScan = (existingData[1] && String(existingData[1][2] || '').toLowerCase() === 'username') ? 2 : 1;
      const rowMap = {};
      for (let i = startScan; i < existingData.length; i++) {
        const uname = String(existingData[i][2] || '').trim().toLowerCase();
        if (uname && !rowMap[uname]) rowMap[uname] = i + 1;
      }
      const toAppend = [];
      let updatedCount = 0;
      let appendedCount = 0;
      records.forEach(function(r) {
        const targetUser = String(r.username || '').trim().toLowerCase();
        if (!targetUser) return;
        const rowValues = [
          r.sn, r.custId, r.username, r.name, r.packageName, r.balance,
          formatPortalDateForSheet_(r.expDate, ss),
          formatPortalDateForSheet_(r.lastLogout, ss),
          formatMobileForSheet_(r.mobile),
          formatPortalDateForSheet_(r.created, ss),
          r.status, r.flatLevel, r.house, r.road,
          r.area, r.ip, r.pop, r.group, r.netBill, r.vlanBox, r.nid, r.email,
          r.discount, r.billCycle, r.remarks,
          formatPortalDateForSheet_(r.dob, ss),
          r.usedMonths, r.district,
          r.thana, r.callBy, r.firstCallRemarks, r.secondCallRemarks, r.reason,
          formatPortalDateForSheet_(r.lastCalledAt || '', ss),
          r.doneForTask ? 'Done' : '', r.taskId || ''
        ];
        const existingRow = rowMap[targetUser];
        if (existingRow && existingRow > 0) {
          formatTextColumnsInSheet_(sheet, existingRow, 1, [9]);
          sheet.getRange(existingRow, 1, 1, PHONE_CALL_HEADERS.length).setValues([rowValues]);
          formatDateColumnsInSheet_(sheet, existingRow, 1, [7, 8, 10, 26, 34]);
          updatedCount += 1;
        } else if (!existingRow) {
          toAppend.push(rowValues);
          rowMap[targetUser] = -1;
          appendedCount += 1;
        }
      });
      if (toAppend.length > 0) {
        const startRow = Math.max(sheet.getLastRow() + 1, 3);
        formatTextColumnsInSheet_(sheet, startRow, toAppend.length, [9]);
        sheet.getRange(startRow, 1, toAppend.length, PHONE_CALL_HEADERS.length).setValues(toAppend);
        formatDateColumnsInSheet_(sheet, startRow, toAppend.length, [7, 8, 10, 26, 34]);
      }
      return jsonResponse({
        ok: true,
        message: 'Merged Phone Call batch (' + appendedCount + ' added, ' + updatedCount + ' updated).'
      });
    }

    if (action === 'bulkSync') {
      const doProducts = Boolean(body.products && body.products.length);
      const doPhoneCalls = Boolean(body.phoneCalls && body.phoneCalls.length);
      const doTasks = Boolean(body.tasks && body.tasks.length);
      const doCallLogs = Boolean(body.callLogs && body.callLogs.length);

      if (doProducts) {
        ensureMonthlySheets(ss);
        const allProducts = body.products || [];
        MONTHS.forEach(function(month) {
          const seenMonthUsers = {};
          const monthRows = allProducts.filter(function(p) {
            if (p.month !== month) return false;
            const uid = String(p.userId || '').trim().toLowerCase();
            if (!uid || seenMonthUsers[uid]) return false;
            seenMonthUsers[uid] = true;
            return true;
          });
          const sheet = ss.getSheetByName(month);
          if (sheet.getLastRow() > 1) {
            sheet.getRange(2, 1, sheet.getLastRow() - 1, PRODUCT_HEADERS.length).clearContent();
          }
          if (monthRows.length) {
            const matrix = monthRows.map(function(r) {
              return [
                r.slNo, r.userName, r.userId, r.userAddress, formatMobileForSheet_(r.mobileNumber), r.plan,
                r.reasonForLeaving, r.lineCategory,
                formatPortalDateForSheet_(r.endDate, ss),
                formatPortalDateForSheet_(r.openingDate, ss),
                r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
                r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || ''
              ];
            });
            formatTextColumnsInSheet_(sheet, 2, matrix.length, [5]);
            sheet.getRange(2, 1, matrix.length, PRODUCT_HEADERS.length).setValues(matrix);
            formatDateColumnsInSheet_(sheet, 2, matrix.length, [9, 10]);
          }
        });
      }
      if (doPhoneCalls) {
        const sheet = ensurePhoneCallSheet(ss);
        const allCalls = body.phoneCalls || [];
        const seenPhoneUsers = {};
        const dedupedCalls = allCalls.filter(function(r) {
          const uname = String(r.username || '').trim().toLowerCase();
          if (!uname || seenPhoneUsers[uname]) return false;
          seenPhoneUsers[uname] = true;
          return true;
        });
        if (sheet.getLastRow() > 2) {
          sheet.getRange(3, 1, sheet.getLastRow() - 2, PHONE_CALL_HEADERS.length).clearContent();
        }
        if (dedupedCalls.length) {
          const matrix = dedupedCalls.map(function(r) {
            return [
              r.sn, r.custId, r.username, r.name, r.packageName, r.balance,
              formatPortalDateForSheet_(r.expDate, ss),
              formatPortalDateForSheet_(r.lastLogout, ss),
              formatMobileForSheet_(r.mobile),
              formatPortalDateForSheet_(r.created, ss),
              r.status, r.flatLevel, r.house, r.road,
              r.area, r.ip, r.pop, r.group, r.netBill, r.vlanBox, r.nid, r.email,
              r.discount, r.billCycle, r.remarks,
              formatPortalDateForSheet_(r.dob, ss),
              r.usedMonths, r.district,
              r.thana, r.callBy, r.firstCallRemarks, r.secondCallRemarks, r.reason,
              formatPortalDateForSheet_(r.lastCalledAt || '', ss),
              r.doneForTask ? 'Done' : '', r.taskId || ''
            ];
          });
          formatTextColumnsInSheet_(sheet, 3, matrix.length, [9]);
          sheet.getRange(3, 1, matrix.length, PHONE_CALL_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, 3, matrix.length, [7, 8, 10, 26, 34]);
        }
      }
      if (doTasks) {
        const sheet = ensureTaskListSheet(ss);
        const allTasks = body.tasks || [];
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, TASK_LIST_HEADERS.length).clearContent();
        }
        if (allTasks.length) {
          const matrix = allTasks.map(function(t) {
            return [
              t.id, t.sn, t.custId, t.username, t.name, formatMobileForSheet_(t.mobile), t.address, t.packagePlan,
              t.callStatus, t.callReason, t.callRemarks || '', t.callBy,
              formatPortalDateForSheet_(t.calledAt, ss),
              t.status,
              t.assignedUserName || '', t.targetMonth || '', t.assignedBy || '',
              formatPortalDateForSheet_(t.assignedAt || '', ss),
              t.productCollectionId || '', t.callByUserId || '', t.reasonForLeaving || ''
            ];
          });
          formatTextColumnsInSheet_(sheet, 2, matrix.length, [6]);
          sheet.getRange(2, 1, matrix.length, TASK_LIST_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, 2, matrix.length, [13, 18]);
        }
      }
      if (doCallLogs) {
        const sheet = ensureCallLogsSheet(ss);
        const allLogs = body.callLogs || [];
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, CALL_LOG_HEADERS.length).clearContent();
        }
        if (allLogs.length) {
          const matrix = allLogs.map(function(l) {
            return [
              l.id, formatPortalDateForSheet_(l.calledAt, ss), l.month, l.year, l.callBy, l.username, l.customerName,
              formatMobileForSheet_(l.mobile), l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || ''
            ];
          });
          formatTextColumnsInSheet_(sheet, 2, matrix.length, [8]);
          sheet.getRange(2, 1, matrix.length, CALL_LOG_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, 2, matrix.length, [2]);
        }
      }
      return jsonResponse({ ok: true, message: 'Bulk synchronization completed.' });
    }

    if (action === 'fetchAll') {
      const products = [];
      if (target === 'product_collection' || target === 'unified') {
        ensureMonthlySheets(ss);
        MONTHS.forEach(function(month) {
          const sheet = ss.getSheetByName(month);
          const rows = sheet.getDataRange().getValues();
          for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            if (!r[1] && !r[2]) continue;
            products.push({
              id: 'gas-' + month + '-' + i,
              month: month,
              slNo: Number(r[0]) || i,
              userName: String(r[1] || ''),
              userId: String(r[2] || ''),
              userAddress: String(r[3] || ''),
              mobileNumber: formatMobileForSheet_(r[4]),
              plan: String(r[5] || ''),
              reasonForLeaving: String(r[6] || ''),
              lineCategory: String(r[7] || ''),
              endDate: formatPortalDateForSheet_(r[8], ss),
              openingDate: formatPortalDateForSheet_(r[9], ss),
              onuSerialNo: String(r[10] || ''),
              onu: String(r[11] || 'Pending'),
              fiber: String(r[12] || 'Pending'),
              tj: String(r[13] || 'Pending'),
              adapter: String(r[14] || 'Pending'),
              remarks: String(r[15] || ''),
              inputBy: String(r[16] || ''),
              openBy: String(r[17] || ''),
              taskId: String(r[18] || ''),
              assignedUserName: String(r[19] || r[17] || ''),
              updatedAt: new Date().toISOString()
            });
          }
        });
      }

      const phoneCalls = [];
      if (target === 'phone_call' || target === 'unified') {
        const phoneSheet = ensurePhoneCallSheet(ss);
        const phoneRows = phoneSheet.getDataRange().getValues();
        const seen = {};
        // Detect Row 2 vs Row 1 header automatically
        const phoneStartRow = (phoneRows[1] && String(phoneRows[1][2] || '').toLowerCase() === 'username') ? 2 : 1;
        for (let i = phoneStartRow; i < phoneRows.length; i++) {
          const r = phoneRows[i];
          const uname = String(r[2] || '').trim();
          if (!uname || seen[uname.toLowerCase()]) continue;
          seen[uname.toLowerCase()] = true;
          phoneCalls.push({
            id: 'gas-call-' + i,
            sn: Number(r[0]) || i,
            custId: String(r[1] || ''),
            username: uname,
            name: String(r[3] || ''),
            packageName: String(r[4] || ''),
            balance: Number(r[5]) || 0,
            expDate: formatPortalDateForSheet_(r[6], ss),
            lastLogout: formatPortalDateForSheet_(r[7], ss),
            mobile: formatMobileForSheet_(r[8]),
            created: formatPortalDateForSheet_(r[9], ss),
            status: String(r[10]) === 'Lock' ? 'Lock' : 'Expired',
            flatLevel: String(r[11] || ''),
            house: String(r[12] || ''),
            road: String(r[13] || ''),
            area: String(r[14] || ''),
            ip: String(r[15] || ''),
            pop: String(r[16] || ''),
            group: String(r[17] || ''),
            netBill: Number(r[18]) || 0,
            vlanBox: String(r[19] || ''),
            nid: String(r[20] || ''),
            email: String(r[21] || ''),
            discount: Number(r[22]) || 0,
            billCycle: String(r[23] || ''),
            remarks: String(r[24] || ''),
            dob: formatPortalDateForSheet_(r[25], ss),
            usedMonths: Number(r[26]) || 0,
            district: String(r[27] || ''),
            thana: String(r[28] || ''),
            address: [r[11], r[12], r[13], r[14], r[28], r[27]].filter(Boolean).join(', '),
            callBy: String(r[29] || ''),
            firstCallRemarks: String(r[30] || ''),
            secondCallRemarks: String(r[31] || ''),
            reason: String(r[32] || ''),
            lastCalledAt: formatPortalDateForSheet_(r[33], ss),
            doneForTask: String(r[34] || '').toLowerCase() === 'done',
            taskId: String(r[35] || '')
          });
        }
      }

      const tasks = [];
      if (target === 'task_list' || target === 'unified') {
        const taskSheet = ensureTaskListSheet(ss);
        const taskRows = taskSheet.getDataRange().getValues();
        for (let i = 1; i < taskRows.length; i++) {
          const t = taskRows[i];
          if (!t[0] || !t[3]) continue;
          tasks.push({
            id: String(t[0]),
            phoneCallId: '',
            sn: Number(t[1]) || i,
            custId: String(t[2] || ''),
            username: String(t[3] || ''),
            name: String(t[4] || ''),
            mobile: formatMobileForSheet_(t[5]),
            address: String(t[6] || ''),
            packagePlan: String(t[7] || ''),
            callStatus: String(t[8]) === 'Lock' ? 'Lock' : 'Expired',
            callReason: String(t[9] || ''),
            callRemarks: String(t[10] || ''),
            callBy: String(t[11] || ''),
            callByUserId: String(t[19] || '') || undefined,
            calledAt: formatPortalDateForSheet_(t[12], ss),
            createdAt: formatPortalDateForSheet_(t[12], ss) || formatPortalDateForSheet_(new Date(), ss),
            status: String(t[13]) === 'assigned_to_collection' ? 'assigned_to_collection' : 'pending_assignment',
            assignedUserName: String(t[14] || ''),
            targetMonth: String(t[15] || '') || undefined,
            assignedBy: String(t[16] || ''),
            assignedAt: formatPortalDateForSheet_(t[17], ss),
            productCollectionId: String(t[18] || ''),
            reasonForLeaving: String(t[20] || '') || undefined
          });
        }
      }

      return jsonResponse({
        ok: true,
        data: { products: products, phoneCalls: phoneCalls, tasks: tasks }
      });
    }

    return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
`;
