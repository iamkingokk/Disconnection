import {
  AppsScriptConnection,
  CallLogEntry,
  PhoneCallRecord,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
  TaskItem,
  UserAccount,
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
    pendingFollowUpDate: r.pendingFollowUpDate
      ? formatPortalDate(r.pendingFollowUpDate)
      : r.pendingFollowUpDate,
    pendingLastCalledAt: r.pendingLastCalledAt
      ? formatPortalDate(r.pendingLastCalledAt)
      : r.pendingLastCalledAt,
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
    reconnectCallDate: t.reconnectCallDate
      ? formatPortalDate(t.reconnectCallDate)
      : t.reconnectCallDate,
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

export interface ServerGasConfig {
  ok: boolean;
  configured: boolean;
  webAppUrl: string;
}

export async function fetchServerGasConfig(): Promise<ServerGasConfig> {
  try {
    const res = await fetch('/api/gas-proxy', {
      method: 'GET',
      cache: 'no-store',
    });
    if (!res.ok) {
      return { ok: false, configured: false, webAppUrl: '' };
    }
    const json = (await res.json()) as Partial<ServerGasConfig>;
    return {
      ok: Boolean(json.ok),
      configured: Boolean(json.configured && json.webAppUrl),
      webAppUrl: typeof json.webAppUrl === 'string' ? json.webAppUrl.trim() : '',
    };
  } catch {
    return { ok: false, configured: false, webAppUrl: '' };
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
  connection: AppsScriptConnection,
  categories?: SystemCategories,
  users?: UserAccount[],
  roles?: RoleDefinition[]
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'initSheets', {
    target: connection.target,
    ...(categories ? { categories } : {}),
    ...(users && users.length > 0 ? { users } : {}),
    ...(roles && roles.length > 0 ? { roles } : {}),
  });
}

export async function syncProductRecordToSheet(
  connection: AppsScriptConnection,
  record: ProductCollectionRecord
): Promise<GasApiResponse> {
  return callAppsScriptProxy(
    connection.webAppUrl,
    'upsertProduct',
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

export async function syncUsersAndRolesToSheet(
  connection: AppsScriptConnection,
  users: UserAccount[],
  roles: RoleDefinition[]
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'syncUsersRoles', {
    users,
    roles,
  });
}

export async function syncUserRecordToSheet(
  connection: AppsScriptConnection,
  user: UserAccount,
  roles: RoleDefinition[] = []
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'upsertUser', {
    user,
    roles,
  });
}

export async function syncCategoriesToSheet(
  connection: AppsScriptConnection,
  categories: SystemCategories
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'syncCategories', {
    categories,
  });
}

export async function syncAllRecordsToSheet(
  connection: AppsScriptConnection,
  products: ProductCollectionRecord[],
  phoneCalls: PhoneCallRecord[],
  tasks: TaskItem[] = [],
  callLogs: CallLogEntry[] = [],
  only?: Array<'products' | 'phoneCalls' | 'tasks' | 'callLogs'>,
  users: UserAccount[] = [],
  roles: RoleDefinition[] = [],
  categories?: SystemCategories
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
  const syncUsersRoles =
    !only &&
    connection.target === 'unified' &&
    (users.length > 0 || roles.length > 0);
  const syncCategories =
    !only && connection.target === 'unified' && Boolean(categories);

  if (
    !syncProducts &&
    !syncPhoneCalls &&
    !syncTasks &&
    !syncCallLogs &&
    !syncUsersRoles &&
    !syncCategories
  ) {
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
    syncUsersRoles,
    syncCategories,
    products: syncProducts ? products.map(normalizeProductDates) : [],
    phoneCalls: syncPhoneCalls ? phoneCalls.map(normalizePhoneCallDates) : [],
    tasks: syncTasks ? tasks.map(normalizeTaskDates) : [],
    callLogs: syncCallLogs ? callLogs.map(normalizeCallLogDates) : [],
    users: syncUsersRoles ? users : [],
    roles: syncUsersRoles ? roles : [],
    categories: syncCategories ? categories : undefined,
  });
}

export interface DirtySyncFlags {
  products: boolean;
  phoneCalls: boolean;
  tasks: boolean;
  callLogs: boolean;
  usersRoles: boolean;
  categories: boolean;
}

export async function syncDirtyTabsToSheet(
  connection: AppsScriptConnection,
  flags: DirtySyncFlags,
  snapshot: {
    products: ProductCollectionRecord[];
    phoneCalls: PhoneCallRecord[];
    tasks: TaskItem[];
    callLogs: CallLogEntry[];
    users: UserAccount[];
    roles: RoleDefinition[];
    categories: SystemCategories;
  }
): Promise<GasApiResponse> {
  const isUnified = connection.target === 'unified';
  const syncProducts =
    flags.products &&
    snapshot.products.length > 0 &&
    (connection.target === 'product_collection' || isUnified);
  const syncPhoneCalls =
    flags.phoneCalls &&
    snapshot.phoneCalls.length > 0 &&
    (connection.target === 'phone_call' || isUnified);
  const syncTasks =
    flags.tasks &&
    snapshot.tasks.length > 0 &&
    (connection.target === 'task_list' || isUnified);
  const syncCallLogs =
    flags.callLogs &&
    snapshot.callLogs.length > 0 &&
    (connection.target === 'phone_call' || isUnified);
  const syncUsersRoles =
    flags.usersRoles &&
    isUnified &&
    (snapshot.users.length > 0 || snapshot.roles.length > 0);
  const syncCategories = flags.categories && isUnified;

  if (
    !syncProducts &&
    !syncPhoneCalls &&
    !syncTasks &&
    !syncCallLogs &&
    !syncUsersRoles &&
    !syncCategories
  ) {
    return { ok: true, message: 'No pending changes to auto-sync.' };
  }

  return callAppsScriptProxy(connection.webAppUrl, 'bulkSync', {
    target: connection.target,
    syncProducts,
    syncPhoneCalls,
    syncTasks,
    syncCallLogs,
    syncUsersRoles,
    syncCategories,
    products: syncProducts ? snapshot.products.map(normalizeProductDates) : [],
    phoneCalls: syncPhoneCalls ? snapshot.phoneCalls.map(normalizePhoneCallDates) : [],
    tasks: syncTasks ? snapshot.tasks.map(normalizeTaskDates) : [],
    callLogs: syncCallLogs ? snapshot.callLogs.map(normalizeCallLogDates) : [],
    users: syncUsersRoles ? snapshot.users : [],
    roles: syncUsersRoles ? snapshot.roles : [],
    ...(syncCategories ? { categories: snapshot.categories } : {}),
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
    users?: UserAccount[];
    roles?: RoleDefinition[];
    categories?: Partial<SystemCategories>;
  }>
> {
  return callAppsScriptProxy(connection.webAppUrl, 'fetchAll', {
    target: connection.target,
  });
}

export const GOOGLE_APPS_SCRIPT_CODE = `/**
 * ============================================================================
 * SpeedNet Khulna Disconnection Portal — Google Apps Script API Backend
 * ============================================================================
 * Sheet Architecture:
 * - "Phone Call"   -> Single page/tab for all Expired & Lock phone call records
 * - "Task List"    -> Single page/tab for caller-scoped pending tasks
 * - "Jan".."Dec"   -> 12 separate monthly tabs for Product Collection
 * - "Call_Logs"    -> Monthly agent call history
 * - "Users"        -> Staff accounts, assigned roles & custom permissions
 * - "Roles"        -> Role definitions & permission keys
 * - "Settings"     -> Dropdown categories (Plans, Reasons, Line Categories, Open By, Call Reasons, Equipment Status)
 *
 * Deployment Steps:
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Delete default code, paste this entire script, and click Save
 * 3. Click Deploy -> New deployment -> Select type: "Web app"
 * 4. Execute as: "Me" | Who has access: "Anyone"
 * 5. Authorize permissions, copy the Web App URL (https://script.google.com/macros/s/.../exec)
 * 6. Paste the URL in SpeedNet Khulna Disconnection Portal -> Google Sheet API -> Click "Test API" & "Init All Sheets"
 * ============================================================================
 */

const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const FULL_MONTH_NAMES = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const PHONE_CALL_SHEET_NAME = 'Phone Call';
const TASK_LIST_SHEET_NAME = 'Task List';
const USERS_SHEET_NAME = 'Users';
const ROLES_SHEET_NAME = 'Roles';
const SETTINGS_SHEET_NAME = 'Settings';
const SHEET_DATE_NUMBER_FORMAT = 'd mmmm yyyy';

const PRODUCT_HEADERS = [
  'S/L No','User Name','User ID','User Address','Mobile Number','Plan',
  'Reason for Leaving','Line Category','End Date','Opening Date',
  'ONU Serial No.','ONU','Fiber','TJ','Adapter','Remarks','Input By','Open By',
  'Task ID','Assigned User','Assigned User ID','Reconnect Month',
  'Reconnect Call Date','Reconnect Call Completed','Pending Call By',
  'Pending Call Remarks','Pending Last Called At','Pending Follow-Up Date',
  'Cust ID','Assigned By','Assigned At','Task Alert Pending','Product Recovery Date'
];

const PHONE_CALL_HEADERS = [
  'SN','Cust ID','Username','Name','Package','Balance','Exp Date','Last Logout',
  'Mobile','Created','Status','Flat/Level','House','Road','Area','IP','POP',
  'Group','Net Bill','VLAN/Box','NID','Email','Discount','Bill Cycle','Remarks',
  'DoB','Used Months','District','Thana','Call By','1st Call Remarks',
  '2nd Call Remarks','Reason','Last Called At','Done For Task','Task ID',
  'Archived From Queue','Marked Active Outside','Needs Recall','Follow-Up Date',
  'Follow-Up Resolved','Call By User ID'
];

const TASK_LIST_HEADERS = [
  'Task ID','SN','Cust ID','Username','Name','Mobile','Address','Plan',
  'Call Status','Call Reason','Call Remarks','Call By','Called At','Status',
  'Assigned User','Target Month','Assigned By','Assigned At','Product Collection ID',
  'Call By User ID','Reason for Leaving','Reconnect Month','Reconnect Call Date',
  'Assigned User ID','Product Recovery Date','Manual Task'
];

const CALL_LOG_HEADERS = [
  'Log ID','Call Date','Month','Year','Call By','Username','Customer Name',
  'Mobile','Status','Reason','1st Call Remarks','2nd Call Remarks','Call By User ID'
];

const USER_HEADERS = [
  'User ID','Name','Email','Department','Role ID','Role Name','Active','Custom Permissions','Password Hash'
];

const ROLE_HEADERS = [
  'Role ID','Role Name','Description','Permissions'
];

const SETTINGS_HEADERS = [
  'Setting Key','Option Name','Values'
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

function ensureTrailingHeaders_(sheet, headerRow, headers, bgColor) {
  if (!sheet || !headers || !headers.length) return;
  const currentHeaders = sheet.getRange(headerRow, 1, 1, headers.length).getValues()[0];
  let updated = false;
  for (let i = 0; i < headers.length; i++) {
    if (String(currentHeaders[i] || '').trim() === '') {
      sheet.getRange(headerRow, i + 1)
        .setValue(headers[i])
        .setFontWeight('bold')
        .setBackground(bgColor);
      updated = true;
    }
  }
  if (updated) {
    sheet.setFrozenRows(headerRow);
  }
}

function buildProductRowValues_(r, ss) {
  return [
    r.slNo, r.userName, r.userId, r.userAddress, formatMobileForSheet_(r.mobileNumber), r.plan,
    r.reasonForLeaving, r.lineCategory,
    formatPortalDateForSheet_(r.endDate, ss),
    formatPortalDateForSheet_(r.openingDate, ss),
    r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
    r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || '',
    r.assignedUserId || '', r.reconnectMonth || '',
    formatPortalDateForSheet_(r.reconnectCallDate || '', ss),
    r.reconnectCallCompleted ? 'Completed' : (r.reconnectMonth || r.reconnectCallDate ? 'Pending' : ''),
    r.pendingCallBy || '', r.pendingCallRemarks || '',
    formatPortalDateForSheet_(r.pendingLastCalledAt || '', ss),
    formatPortalDateForSheet_(r.pendingFollowUpDate || '', ss),
    r.custId || '',
    r.assignedBy || r.inputBy || '',
    formatPortalDateForSheet_(r.assignedAt || '', ss),
    r.taskAlertPending ? 'Pending' : '',
    formatPortalDateForSheet_(r.productRecoveryDate || '', ss)
  ];
}

function buildPhoneCallRowValues_(r, ss) {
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
    r.doneForTask ? 'Done' : '', r.taskId || '',
    r.archivedFromQueue ? 'Archived' : '',
    r.markedActiveOutside ? 'Active' : '',
    r.needsRecall ? 'Yes' : '',
    formatPortalDateForSheet_(r.followUpDate || '', ss),
    r.followUpResolved ? 'Yes' : '',
    r.callByUserId || ''
  ];
}

function buildTaskRowValues_(t, ss) {
  return [
    t.id, t.sn, t.custId, t.username, t.name, formatMobileForSheet_(t.mobile), t.address, t.packagePlan,
    t.callStatus, t.callReason, t.callRemarks || '', t.callBy,
    formatPortalDateForSheet_(t.calledAt, ss),
    t.status,
    t.assignedUserName || '', t.targetMonth || '', t.assignedBy || '',
    formatPortalDateForSheet_(t.assignedAt || '', ss),
    t.productCollectionId || '', t.callByUserId || '', t.reasonForLeaving || '',
    t.reconnectMonth || '',
    formatPortalDateForSheet_(t.reconnectCallDate || '', ss),
    t.assignedUserId || '',
    formatPortalDateForSheet_(t.productRecoveryDate || '', ss),
    t.isManualTask ? 'Yes' : ''
  ];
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
    } else {
      ensureTrailingHeaders_(sheet, 1, PRODUCT_HEADERS, '#e0f2fe');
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
  } else {
    const row2User = sheet.getLastRow() >= 2 ? String(sheet.getRange(2, 3).getValue() || '').trim().toLowerCase() : '';
    const row1User = String(sheet.getRange(1, 3).getValue() || '').trim().toLowerCase();
    const headerRow = row2User === 'username' || row1User !== 'username' ? 2 : 1;
    ensureTrailingHeaders_(sheet, headerRow, PHONE_CALL_HEADERS, '#e0f2fe');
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
  } else {
    ensureTrailingHeaders_(sheet, 1, TASK_LIST_HEADERS, '#fef3c7');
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
  } else {
    ensureTrailingHeaders_(sheet, 1, CALL_LOG_HEADERS, '#dbeafe');
  }
  return sheet;
}

function ensureRolesSheet(ss) {
  const sheet = getOrRenameSheet(ss, ROLES_SHEET_NAME, ['roles']);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(ROLE_HEADERS);
    sheet.getRange(1, 1, 1, ROLE_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#ede9fe');
    sheet.setFrozenRows(1);
  } else {
    ensureTrailingHeaders_(sheet, 1, ROLE_HEADERS, '#ede9fe');
  }
  return sheet;
}

function ensureUsersSheet(ss) {
  const sheet = getOrRenameSheet(ss, USERS_SHEET_NAME, ['users', 'Staff']);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(USER_HEADERS);
    sheet.getRange(1, 1, 1, USER_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#dcfce7');
    sheet.setFrozenRows(1);
  } else {
    ensureTrailingHeaders_(sheet, 1, USER_HEADERS, '#dcfce7');
  }
  return sheet;
}

function flushSheetChanges_() {
  if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') {
    SpreadsheetApp.flush();
  }
}

function syncRolesSheet_(ss, roles) {
  const sheet = ensureRolesSheet(ss);
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), ROLE_HEADERS.length)).clearContent();
  }
  if (!roles || !roles.length) return;
  const matrix = roles.map(function(r) {
    return [
      r.id || '',
      r.name || '',
      r.description || '',
      Array.isArray(r.permissions) ? r.permissions.join(', ') : ''
    ];
  });
  formatTextColumnsInSheet_(sheet, 2, matrix.length, [1, 2, 4]);
  sheet.getRange(2, 1, matrix.length, ROLE_HEADERS.length).setValues(matrix);
  flushSheetChanges_();
}

function ensureSettingsSheet(ss) {
  const sheet = getOrRenameSheet(ss, SETTINGS_SHEET_NAME, ['Portal Settings', 'Dropdown Settings', 'Categories']);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SETTINGS_HEADERS);
    sheet.getRange(1, 1, 1, SETTINGS_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#dbeafe');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 540);
  } else {
    ensureTrailingHeaders_(sheet, 1, SETTINGS_HEADERS, '#dbeafe');
  }
  return sheet;
}

function serializeSettingList_(arr) {
  if (!Array.isArray(arr) || !arr.length) return '';
  const hasComma = arr.some(function(item) {
    return String(item || '').indexOf(',') !== -1;
  });
  return hasComma ? JSON.stringify(arr) : arr.join(', ');
}

function parseSettingList_(raw) {
  const s = String(raw || '').trim();
  if (!s) return [];
  if (s.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(s);
      if (Array.isArray(parsed)) {
        return parsed.map(function(v) { return String(v || '').trim(); }).filter(Boolean);
      }
    } catch (err) {}
  }
  return s.split(',').map(function(v) { return v.trim(); }).filter(Boolean);
}

function syncSettingsSheet_(ss, categories) {
  const sheet = ensureSettingsSheet(ss);
  if (!categories) return;
  const rows = [
    ['plans', 'Plans / Packages', serializeSettingList_(categories.plans)],
    ['reasonsForLeaving', 'Reasons for Leaving', serializeSettingList_(categories.reasonsForLeaving)],
    ['lineCategories', 'Line Categories', serializeSettingList_(categories.lineCategories)],
    ['openByStaff', 'Open By Technicians', serializeSettingList_(categories.openByStaff)],
    ['callReasons', 'Phone Call Reasons', serializeSettingList_(categories.callReasons)],
    ['equipmentStatuses', 'Equipment Status Options', serializeSettingList_(categories.equipmentStatuses)],
    ['callReasonRules', 'Phone Call Reason Rules', JSON.stringify(categories.callReasonRules || {})]
  ];
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), SETTINGS_HEADERS.length)).clearContent();
  }
  sheet.getRange(2, 1, rows.length, SETTINGS_HEADERS.length).setValues(rows);
  flushSheetChanges_();
}

const FIXED_ADMIN_USER = {
  id: 'usr-1',
  name: 'Abu Bakkar',
  email: 'abu@speednet',
  department: 'IT',
  roleId: 'role-super-admin',
  roleName: 'Super Admin',
  active: true
};

function ensureFixedAdminRow_(ss) {
  const sheet = ensureUsersSheet(ss);
  const data = sheet.getDataRange().getValues();
  let foundRow = -1;
  let preservedHash = '';
  for (let i = 1; i < data.length; i++) {
    const rowId = String(data[i][0] || '').trim();
    const rowEmail = String(data[i][2] || '').trim().toLowerCase();
    const rowHash = String(data[i][8] || '').trim();
    if (rowId === FIXED_ADMIN_USER.id || rowEmail === FIXED_ADMIN_USER.email) {
      if (foundRow === -1) foundRow = i + 1;
      if (!preservedHash && rowHash) preservedHash = rowHash;
    }
  }
  const fixedRowValues = [
    FIXED_ADMIN_USER.id,
    FIXED_ADMIN_USER.name,
    FIXED_ADMIN_USER.email,
    FIXED_ADMIN_USER.department,
    FIXED_ADMIN_USER.roleId,
    FIXED_ADMIN_USER.roleName,
    'Active',
    '',
    preservedHash
  ];
  const writeRow = foundRow > 0 ? foundRow : Math.max(sheet.getLastRow() + 1, 2);
  formatTextColumnsInSheet_(sheet, writeRow, 1, [3, 9]);
  sheet.getRange(writeRow, 1, 1, USER_HEADERS.length).setValues([fixedRowValues]);
  flushSheetChanges_();
  return writeRow;
}

function syncUsersSheet_(ss, users, roles) {
  const sheet = ensureUsersSheet(ss);
  const prevData = sheet.getDataRange().getValues();
  let existingAdminHash = '';
  for (let i = 1; i < prevData.length; i++) {
    const rId = String(prevData[i][0] || '').trim();
    const rEmail = String(prevData[i][2] || '').trim().toLowerCase();
    if ((rId === FIXED_ADMIN_USER.id || rEmail === FIXED_ADMIN_USER.email) && String(prevData[i][8] || '').trim()) {
      existingAdminHash = String(prevData[i][8] || '').trim();
      break;
    }
  }
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), USER_HEADERS.length)).clearContent();
  }
  if (!users || !users.length) {
    ensureFixedAdminRow_(ss);
    if (existingAdminHash) {
      const adminRow = ensureFixedAdminRow_(ss);
      formatTextColumnsInSheet_(sheet, adminRow, 1, [9]);
      sheet.getRange(adminRow, 9).setValue(existingAdminHash);
    }
    return;
  }
  const roleMap = {};
  (roles || []).forEach(function(r) {
    if (r && r.id) roleMap[r.id] = r.name || '';
  });
  const matrix = users.map(function(u) {
    const uId = String(u.id || '').trim();
    const uEmail = String(u.email || '').trim().toLowerCase();
    const isFixedAdmin = uId === FIXED_ADMIN_USER.id || uEmail === FIXED_ADMIN_USER.email;
    if (isFixedAdmin) {
      return [
        FIXED_ADMIN_USER.id,
        FIXED_ADMIN_USER.name,
        FIXED_ADMIN_USER.email,
        FIXED_ADMIN_USER.department,
        FIXED_ADMIN_USER.roleId,
        FIXED_ADMIN_USER.roleName,
        'Active',
        '',
        u.passwordHash || existingAdminHash || ''
      ];
    }
    let customStr = '';
    if (Array.isArray(u.customPermissions)) {
      customStr = u.customPermissions.length ? u.customPermissions.join(', ') : '__NONE__';
    }
    return [
      u.id || '',
      u.name || '',
      u.email || '',
      u.department || '',
      u.roleId || '',
      roleMap[u.roleId] || '',
      u.active === false ? 'Disabled' : 'Active',
      customStr,
      u.passwordHash || ''
    ];
  });
  formatTextColumnsInSheet_(sheet, 2, matrix.length, [3, 9]);
  sheet.getRange(2, 1, matrix.length, USER_HEADERS.length).setValues(matrix);
  const adminRow = ensureFixedAdminRow_(ss);
  const existingAfter = String(sheet.getRange(adminRow, 9).getValue() || '').trim();
  if (!existingAfter && existingAdminHash) {
    formatTextColumnsInSheet_(sheet, adminRow, 1, [9]);
    sheet.getRange(adminRow, 9).setValue(existingAdminHash);
  }
  flushSheetChanges_();
}

function upsertSingleUserRow_(ss, u, roles) {
  const sheet = ensureUsersSheet(ss);
  const roleMap = {};
  (roles || []).forEach(function(r) {
    if (r && r.id) roleMap[r.id] = r.name || '';
  });
  let customStr = '';
  if (Array.isArray(u.customPermissions)) {
    customStr = u.customPermissions.length ? u.customPermissions.join(', ') : '__NONE__';
  }
  const targetId = String(u.id || '').trim();
  const targetEmail = String(u.email || '').trim().toLowerCase();
  const isFixedAdmin = targetId === FIXED_ADMIN_USER.id || targetEmail === FIXED_ADMIN_USER.email;
  const data = sheet.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 1; i < data.length; i++) {
    const rowId = String(data[i][0] || '').trim();
    const rowEmail = String(data[i][2] || '').trim().toLowerCase();
    if (isFixedAdmin && (rowId === FIXED_ADMIN_USER.id || rowEmail === FIXED_ADMIN_USER.email)) {
      foundRow = i + 1;
      break;
    }
    if (targetId && rowId === targetId) {
      foundRow = i + 1;
      break;
    }
    if (!targetId && targetEmail && rowEmail === targetEmail) {
      foundRow = i + 1;
      break;
    }
  }
  const existingRow = foundRow > 0 ? data[foundRow - 1] : null;
  const rowValues = isFixedAdmin
    ? [
        FIXED_ADMIN_USER.id,
        FIXED_ADMIN_USER.name,
        FIXED_ADMIN_USER.email,
        FIXED_ADMIN_USER.department,
        FIXED_ADMIN_USER.roleId,
        FIXED_ADMIN_USER.roleName,
        'Active',
        '',
        u.passwordHash !== undefined ? (u.passwordHash || '') : (existingRow ? String(existingRow[8] || '') : '')
      ]
    : [
        targetId || ('usr-sheet-' + (sheet.getLastRow())),
        u.name || '',
        u.email || '',
        u.department || (existingRow ? String(existingRow[3] || '') : 'Operations'),
        u.roleId || (existingRow ? String(existingRow[4] || '') : ''),
        roleMap[u.roleId || (existingRow ? String(existingRow[4] || '') : '')] || (existingRow ? String(existingRow[5] || '') : ''),
        u.active === false ? 'Disabled' : 'Active',
        Array.isArray(u.customPermissions) ? customStr : (existingRow ? String(existingRow[7] || '') : ''),
        u.passwordHash !== undefined ? (u.passwordHash || '') : (existingRow ? String(existingRow[8] || '') : '')
      ];
  const writeRow = foundRow > 0 ? foundRow : sheet.getLastRow() + 1;
  formatTextColumnsInSheet_(sheet, writeRow, 1, [3, 9]);
  sheet.getRange(writeRow, 1, 1, USER_HEADERS.length).setValues([rowValues]);
  flushSheetChanges_();
}

function setupAllTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureMonthlySheets(ss);
  ensurePhoneCallSheet(ss);
  ensureCallLogsSheet(ss);
  ensureTaskListSheet(ss);
  ensureRolesSheet(ss);
  ensureUsersSheet(ss);
  ensureFixedAdminRow_(ss);
  ensureSettingsSheet(ss);
  return 'All tabs created/verified in "' + ss.getName() + '". Fixed Admin (Abu Bakkar / abu@speednet) ensured.';
}

function doGet() {
  return jsonResponse({
    ok: true,
    service: 'SpeedNet Khulna Disconnection Portal Apps Script API',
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
        const usersSheet = ensureUsersSheet(ss);
        const rolesSheet = ensureRolesSheet(ss);
        if (rolesSheet.getLastRow() <= 1 && Array.isArray(body.roles) && body.roles.length > 0) {
          syncRolesSheet_(ss, body.roles);
        }
        if (usersSheet.getLastRow() <= 1 && Array.isArray(body.users) && body.users.length > 0) {
          syncUsersSheet_(ss, body.users, Array.isArray(body.roles) ? body.roles : []);
        } else {
          ensureFixedAdminRow_(ss);
        }
        const settingsSheet = ensureSettingsSheet(ss);
        if (settingsSheet.getLastRow() <= 1 && body.categories) {
          syncSettingsSheet_(ss, body.categories);
        }
        created.push('Users, Roles & Settings');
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
      const monthName = body.month || r.month;
      const sheet = ss.getSheetByName(monthName);
      if (!sheet) {
        return jsonResponse({ ok: false, error: 'Invalid month sheet: ' + monthName });
      }
      const rowValues = buildProductRowValues_(r, ss);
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
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [9, 10, 23, 27, 28, 33]);
      return jsonResponse({ ok: true, message: 'Saved to ' + sheet.getName() + ' sheet.' });
    }

    if (action === 'deleteProduct') {
      return jsonResponse({
        ok: false,
        error: 'Deleting Product Collection records is disabled.'
      });
    }

    if (action === 'upsertPhoneCall') {
      const sheet = ensurePhoneCallSheet(ss);
      const r = body.record || {};
      const targetUser = String(r.username || '').trim().toLowerCase();
      if (!targetUser) {
        return jsonResponse({ ok: false, error: 'Username is required (Cust ID alone is not unique).' });
      }
      const data = sheet.getDataRange().getValues();
      const startScan = (data[1] && String(data[1][2] || '').trim().toLowerCase() === 'username') ? 2 : 1;
      let foundRow = -1;
      for (let i = startScan; i < data.length; i++) {
        if (String(data[i][2]).trim().toLowerCase() === targetUser) {
          foundRow = i + 1;
          break;
        }
      }
      const rowValues = buildPhoneCallRowValues_(r, ss);
      const minDataRow = startScan + 1;
      const writtenRow = foundRow > 0 ? foundRow : Math.max(sheet.getLastRow() + 1, minDataRow);
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [9]);
      sheet.getRange(writtenRow, 1, 1, PHONE_CALL_HEADERS.length).setValues([rowValues]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [7, 8, 10, 26, 34, 40]);
      return jsonResponse({ ok: true, message: 'Synced to Phone Call sheet for ' + r.username });
    }

    if (action === 'upsertTask') {
      const sheet = ensureTaskListSheet(ss);
      const t = body.record || {};
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(t.id).trim()) {
          foundRow = i + 1;
          break;
        }
      }
      const rowValues = buildTaskRowValues_(t, ss);
      const writtenRow = foundRow > 0 ? foundRow : sheet.getLastRow() + 1;
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [6]);
      sheet.getRange(writtenRow, 1, 1, TASK_LIST_HEADERS.length).setValues([rowValues]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [13, 18, 23, 25]);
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
      const l = body.record || {};
      const writtenRow = sheet.getLastRow() + 1;
      formatTextColumnsInSheet_(sheet, writtenRow, 1, [8]);
      sheet.getRange(writtenRow, 1, 1, CALL_LOG_HEADERS.length).setValues([[
        l.id, formatPortalDateForSheet_(l.calledAt, ss), l.month, l.year, l.callBy, l.username, l.customerName,
        formatMobileForSheet_(l.mobile), l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || '',
        l.callByUserId || ''
      ]]);
      formatDateColumnsInSheet_(sheet, writtenRow, 1, [2]);
      return jsonResponse({ ok: true, message: 'Logged monthly call entry.' });
    }

    if (action === 'syncUsersRoles') {
      const rolesList = Array.isArray(body.roles) ? body.roles : [];
      const usersList = Array.isArray(body.users) ? body.users : [];
      if (rolesList.length) syncRolesSheet_(ss, rolesList);
      else ensureRolesSheet(ss);
      if (usersList.length) syncUsersSheet_(ss, usersList, rolesList);
      else ensureUsersSheet(ss);
      return jsonResponse({
        ok: true,
        message: 'Synced ' + usersList.length + ' user(s) & ' + rolesList.length + ' role(s) to Google Sheet.'
      });
    }

    if (action === 'upsertUser') {
      const u = body.user || {};
      const rolesList = Array.isArray(body.roles) ? body.roles : [];
      if (!String(u.email || '').trim() && !String(u.name || '').trim()) {
        return jsonResponse({ ok: false, error: 'User Name or Email/Username is required.' });
      }
      upsertSingleUserRow_(ss, u, rolesList);
      return jsonResponse({
        ok: true,
        message: 'Updated user credentials for ' + (u.name || u.email) + ' in Users sheet.'
      });
    }

    if (action === 'syncCategories') {
      if (body.categories) {
        syncSettingsSheet_(ss, body.categories);
      } else {
        ensureSettingsSheet(ss);
      }
      return jsonResponse({
        ok: true,
        message: 'Synced Settings dropdown options to Google Sheet.'
      });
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
          const rowValues = buildProductRowValues_(r, ss);
          const existingRow = rowMap[targetUserId];
          if (existingRow) {
            formatTextColumnsInSheet_(sheet, existingRow, 1, [5]);
            sheet.getRange(existingRow, 1, 1, PRODUCT_HEADERS.length).setValues([rowValues]);
            formatDateColumnsInSheet_(sheet, existingRow, 1, [9, 10, 23, 27, 28, 33]);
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
          formatDateColumnsInSheet_(sheet, startRow, toAppend.length, [9, 10, 23, 27, 28, 33]);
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
      const startScan = (existingData[1] && String(existingData[1][2] || '').trim().toLowerCase() === 'username') ? 2 : 1;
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
        const rowValues = buildPhoneCallRowValues_(r, ss);
        const existingRow = rowMap[targetUser];
        if (existingRow && existingRow > 0) {
          formatTextColumnsInSheet_(sheet, existingRow, 1, [9]);
          sheet.getRange(existingRow, 1, 1, PHONE_CALL_HEADERS.length).setValues([rowValues]);
          formatDateColumnsInSheet_(sheet, existingRow, 1, [7, 8, 10, 26, 34, 40]);
          updatedCount += 1;
        } else if (!existingRow) {
          toAppend.push(rowValues);
          rowMap[targetUser] = -1;
          appendedCount += 1;
        }
      });
      if (toAppend.length > 0) {
        const startRow = Math.max(sheet.getLastRow() + 1, startScan + 1);
        formatTextColumnsInSheet_(sheet, startRow, toAppend.length, [9]);
        sheet.getRange(startRow, 1, toAppend.length, PHONE_CALL_HEADERS.length).setValues(toAppend);
        formatDateColumnsInSheet_(sheet, startRow, toAppend.length, [7, 8, 10, 26, 34, 40]);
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
            sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), PRODUCT_HEADERS.length)).clearContent();
          }
          if (monthRows.length) {
            const matrix = monthRows.map(function(r) {
              return buildProductRowValues_(r, ss);
            });
            formatTextColumnsInSheet_(sheet, 2, matrix.length, [5]);
            sheet.getRange(2, 1, matrix.length, PRODUCT_HEADERS.length).setValues(matrix);
            formatDateColumnsInSheet_(sheet, 2, matrix.length, [9, 10, 23, 27, 28, 33]);
          }
        });
      }
      if (doPhoneCalls) {
        const sheet = ensurePhoneCallSheet(ss);
        const existingData = sheet.getDataRange().getValues();
        const startScan = (existingData[1] && String(existingData[1][2] || '').trim().toLowerCase() === 'username') ? 2 : 1;
        const startWriteRow = startScan + 1;
        const allCalls = body.phoneCalls || [];
        const seenPhoneUsers = {};
        const dedupedCalls = allCalls.filter(function(r) {
          const uname = String(r.username || '').trim().toLowerCase();
          if (!uname || seenPhoneUsers[uname]) return false;
          seenPhoneUsers[uname] = true;
          return true;
        });
        if (sheet.getLastRow() >= startWriteRow) {
          sheet.getRange(startWriteRow, 1, sheet.getLastRow() - startScan, Math.max(sheet.getLastColumn(), PHONE_CALL_HEADERS.length)).clearContent();
        }
        if (dedupedCalls.length) {
          const matrix = dedupedCalls.map(function(r) {
            return buildPhoneCallRowValues_(r, ss);
          });
          formatTextColumnsInSheet_(sheet, startWriteRow, matrix.length, [9]);
          sheet.getRange(startWriteRow, 1, matrix.length, PHONE_CALL_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, startWriteRow, matrix.length, [7, 8, 10, 26, 34, 40]);
        }
      }
      if (doTasks) {
        const sheet = ensureTaskListSheet(ss);
        const allTasks = body.tasks || [];
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), TASK_LIST_HEADERS.length)).clearContent();
        }
        if (allTasks.length) {
          const matrix = allTasks.map(function(t) {
            return buildTaskRowValues_(t, ss);
          });
          formatTextColumnsInSheet_(sheet, 2, matrix.length, [6]);
          sheet.getRange(2, 1, matrix.length, TASK_LIST_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, 2, matrix.length, [13, 18, 23, 25]);
        }
      }
      if (doCallLogs) {
        const sheet = ensureCallLogsSheet(ss);
        const allLogs = body.callLogs || [];
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), CALL_LOG_HEADERS.length)).clearContent();
        }
        if (allLogs.length) {
          const matrix = allLogs.map(function(l) {
            return [
              l.id, formatPortalDateForSheet_(l.calledAt, ss), l.month, l.year, l.callBy, l.username, l.customerName,
              formatMobileForSheet_(l.mobile), l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || '',
              l.callByUserId || ''
            ];
          });
          formatTextColumnsInSheet_(sheet, 2, matrix.length, [8]);
          sheet.getRange(2, 1, matrix.length, CALL_LOG_HEADERS.length).setValues(matrix);
          formatDateColumnsInSheet_(sheet, 2, matrix.length, [2]);
        }
      }
      const syncedParts = [];
      if (doProducts) syncedParts.push(body.products.length + ' Products');
      if (doPhoneCalls) syncedParts.push(body.phoneCalls.length + ' Phone Calls');
      if (doTasks) syncedParts.push(body.tasks.length + ' Tasks');
      if (doCallLogs) syncedParts.push(body.callLogs.length + ' Call Logs');
      if (body.syncUsersRoles) {
        const rolesList = Array.isArray(body.roles) ? body.roles : [];
        const usersList = Array.isArray(body.users) ? body.users : [];
        if (rolesList.length) {
          syncRolesSheet_(ss, rolesList);
          syncedParts.push(rolesList.length + ' Roles');
        } else {
          ensureRolesSheet(ss);
        }
        if (usersList.length) {
          syncUsersSheet_(ss, usersList, rolesList);
          syncedParts.push(usersList.length + ' Users');
        } else {
          ensureFixedAdminRow_(ss);
        }
      }
      if (body.syncCategories && body.categories) {
        syncSettingsSheet_(ss, body.categories);
        syncedParts.push('Settings');
      }
      flushSheetChanges_();
      return jsonResponse({
        ok: true,
        message: syncedParts.length
          ? 'Synced: ' + syncedParts.join(', ') + '.'
          : 'Bulk synchronization completed.'
      });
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
            const reconnectCompletedRaw = String(r[23] || '').trim().toLowerCase();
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
              taskId: String(r[18] || '') || undefined,
              assignedUserName: String(r[19] || r[17] || '') || undefined,
              assignedUserId: String(r[20] || '') || undefined,
              fromTaskAutoFilled: Boolean(r[18]) || undefined,
              reconnectMonth: String(r[21] || '') || undefined,
              reconnectCallDate: formatPortalDateForSheet_(r[22], ss) || undefined,
              reconnectCallCompleted: reconnectCompletedRaw === 'completed' || reconnectCompletedRaw === 'true',
              pendingCallBy: String(r[24] || '') || undefined,
              pendingCallRemarks: String(r[25] || '') || undefined,
              pendingLastCalledAt: formatPortalDateForSheet_(r[26], ss) || undefined,
              pendingFollowUpDate: formatPortalDateForSheet_(r[27], ss) || undefined,
              custId: String(r[28] || '') || undefined,
              assignedBy: String(r[29] || '') || undefined,
              assignedAt: formatPortalDateForSheet_(r[30], ss) || undefined,
              taskAlertPending: String(r[31] || '').trim().toLowerCase() === 'pending',
              productRecoveryDate: formatPortalDateForSheet_(r[32], ss) || undefined,
              updatedAt: new Date().toISOString()
            });
          }
        });
      }

      const phoneCalls = [];
      const callLogs = [];
      if (target === 'phone_call' || target === 'unified') {
        const phoneSheet = ensurePhoneCallSheet(ss);
        const phoneRows = phoneSheet.getDataRange().getValues();
        const seen = {};
        // Detect Row 2 vs Row 1 header automatically
        const phoneStartRow = (phoneRows[1] && String(phoneRows[1][2] || '').trim().toLowerCase() === 'username') ? 2 : 1;
        for (let i = phoneStartRow; i < phoneRows.length; i++) {
          const r = phoneRows[i];
          const uname = String(r[2] || '').trim();
          if (!uname || seen[uname.toLowerCase()]) continue;
          seen[uname.toLowerCase()] = true;
          const isDone = String(r[34] || '').trim().toLowerCase() === 'done';
          const isMarkedActive =
            String(r[37] || '').trim().toLowerCase() === 'active' ||
            String(r[37] || '').trim().toLowerCase() === 'yes';
          const archivedRaw = String(r[36] || '').trim().toLowerCase();
          const isArchived =
            archivedRaw === 'archived' ||
            archivedRaw === 'yes' ||
            isDone ||
            isMarkedActive;
          const needsRecallRaw = String(r[38] || '').trim().toLowerCase();
          const followUpResolvedRaw = String(r[40] || '').trim().toLowerCase();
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
            doneForTask: isDone,
            taskId: String(r[35] || ''),
            archivedFromQueue: isArchived,
            markedActiveOutside: isMarkedActive,
            needsRecall: needsRecallRaw === 'yes' || needsRecallRaw === 'true',
            followUpDate: formatPortalDateForSheet_(r[39], ss) || undefined,
            followUpResolved: followUpResolvedRaw === 'yes' || followUpResolvedRaw === 'true',
            callByUserId: String(r[41] || '') || undefined
          });
        }

        const logSheet = ensureCallLogsSheet(ss);
        const logRows = logSheet.getDataRange().getValues();
        for (let i = 1; i < logRows.length; i++) {
          const l = logRows[i];
          const lid = String(l[0] || '').trim();
          const uname = String(l[5] || '').trim();
          if (!lid && !uname) continue;
          callLogs.push({
            id: lid || ('gas-clog-' + i),
            phoneCallId: '',
            calledAt: formatPortalDateForSheet_(l[1], ss),
            month: String(l[2] || '') || 'Jan',
            year: Number(l[3]) || new Date().getFullYear(),
            callBy: String(l[4] || ''),
            username: uname,
            customerName: String(l[6] || ''),
            mobile: formatMobileForSheet_(l[7]),
            status: String(l[8]) === 'Lock' ? 'Lock' : 'Expired',
            reason: String(l[9] || ''),
            firstCallRemarks: String(l[10] || ''),
            secondCallRemarks: String(l[11] || ''),
            callByUserId: String(l[12] || '') || undefined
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
            reasonForLeaving: String(t[20] || '') || undefined,
            reconnectMonth: String(t[21] || '') || undefined,
            reconnectCallDate: formatPortalDateForSheet_(t[22], ss) || undefined,
            assignedUserId: String(t[23] || '') || undefined,
            productRecoveryDate: formatPortalDateForSheet_(t[24], ss) || undefined,
            isManualTask: String(t[25] || '').trim().toLowerCase() === 'yes' || undefined
          });
        }
      }

      const roles = [];
      const users = [];
      let categories = undefined;
      if (target === 'unified') {
        const roleSheet = ensureRolesSheet(ss);
        const roleRows = roleSheet.getDataRange().getValues();
        for (let i = 1; i < roleRows.length; i++) {
          const r = roleRows[i];
          const rid = String(r[0] || '').trim();
          const rname = String(r[1] || '').trim();
          if (!rid || !rname) continue;
          const perms = String(r[3] || '')
            .split(',')
            .map(function(p) { return p.trim(); })
            .filter(Boolean);
          roles.push({
            id: rid,
            name: rname,
            description: String(r[2] || ''),
            permissions: perms
          });
        }

        ensureFixedAdminRow_(ss);
        const userSheet = ensureUsersSheet(ss);
        const userRows = userSheet.getDataRange().getValues();
        for (let i = 1; i < userRows.length; i++) {
          const u = userRows[i];
          const uid = String(u[0] || '').trim();
          const uname = String(u[1] || '').trim();
          const uemail = String(u[2] || '').trim();
          if (!uname && !uemail) continue;
          const rawCustom = String(u[7] || '').trim();
          const obj = {
            id: uid || ('usr-sheet-' + i),
            name: uname || uemail,
            email: uemail,
            department: String(u[3] || '').trim() || 'Operations',
            roleId: String(u[4] || '').trim() || 'role-call-agent',
            active: String(u[6] || '').trim().toLowerCase() !== 'disabled'
          };
          if (rawCustom === '__NONE__') {
            obj.customPermissions = [];
          } else if (rawCustom) {
            obj.customPermissions = rawCustom
              .split(',')
              .map(function(p) { return p.trim(); })
              .filter(Boolean);
          }
          const rawPwHash = String(u[8] || '').trim();
          if (rawPwHash) {
            obj.passwordHash = rawPwHash;
          }
          users.push(obj);
        }

        const settingsSheet = ensureSettingsSheet(ss);
        const settingsRows = settingsSheet.getDataRange().getValues();
        if (settingsRows.length > 1) {
          const catMap = {};
          for (let i = 1; i < settingsRows.length; i++) {
            const sRow = settingsRows[i];
            const sKey = String(sRow[0] || '').trim();
            if (!sKey) continue;
            if (sKey === 'callReasonRules') {
              try {
                const parsedRules = JSON.parse(String(sRow[2] || '{}'));
                if (parsedRules && typeof parsedRules === 'object') {
                  catMap.callReasonRules = parsedRules;
                }
              } catch (err) {}
            } else {
              const list = parseSettingList_(sRow[2]);
              if (list.length > 0) {
                catMap[sKey] = list;
              }
            }
          }
          if (Object.keys(catMap).length > 0) {
            categories = catMap;
          }
        }
      }

      return jsonResponse({
        ok: true,
        data: {
          products: products,
          phoneCalls: phoneCalls,
          tasks: tasks,
          callLogs: callLogs,
          users: users,
          roles: roles,
          categories: categories
        }
      });
    }

    return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
`;
