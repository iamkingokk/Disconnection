import {
  AppsScriptConnection,
  CallLogEntry,
  NotificationItem,
  PhoneCallRecord,
  ProductCollectionRecord,
  TaskItem,
} from '../types/portal';
import { isValidAppsScriptUrl } from '../utils/portalLogic';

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
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        url: webAppUrl.trim(),
        method: 'POST',
        payload: { action, ...data },
      }),
    });

    const json = (await res.json()) as GasApiResponse<T>;
    if (!res.ok || json.ok === false) {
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
      record,
    }
  );
}

export async function syncPhoneCallRecordToSheet(
  connection: AppsScriptConnection,
  record: PhoneCallRecord
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'upsertPhoneCall', {
    record,
  });
}

export async function syncTaskRecordToSheet(
  connection: AppsScriptConnection,
  task: TaskItem
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'upsertTask', {
    record: task,
  });
}

export async function syncCallLogToSheet(
  connection: AppsScriptConnection,
  log: CallLogEntry
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'logCallEntry', {
    record: log,
  });
}

export async function syncAllRecordsToSheet(
  connection: AppsScriptConnection,
  products: ProductCollectionRecord[],
  phoneCalls: PhoneCallRecord[],
  tasks: TaskItem[] = [],
  callLogs: CallLogEntry[] = []
): Promise<GasApiResponse> {
  return callAppsScriptProxy(connection.webAppUrl, 'bulkSync', {
    target: connection.target,
    products: connection.target === 'phone_call' ? [] : products,
    phoneCalls: connection.target === 'product_collection' ? [] : phoneCalls,
    tasks: connection.target === 'unified' ? tasks : [],
    callLogs: connection.target === 'product_collection' ? [] : callLogs,
  });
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
    notification,
  });
}

export const GOOGLE_APPS_SCRIPT_CODE = `/**
 * ============================================================================
 * FiberFlow Portal — Google Apps Script API Backend (Code.gs / .js)
 * ============================================================================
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
  'Assigned User','Target Month','Assigned By','Assigned At','Product Collection ID'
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
  let sheet = ss.getSheetByName('Phone_Calls');
  if (!sheet) {
    sheet = ss.insertSheet('Phone_Calls');
  }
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
  let sheet = ss.getSheetByName('Task_List');
  if (!sheet) {
    sheet = ss.insertSheet('Task_List');
  }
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
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        message: 'Connected to "' + ss.getName() + '" successfully.',
        spreadsheetName: ss.getName()
      });
    }

    if (action === 'initSheets') {
      ensureMonthlySheets(ss);
      ensurePhoneCallSheet(ss);
      ensureTaskListSheet(ss);
      ensureCallLogsSheet(ss);
      ensureNotificationSheet(ss);
      return jsonResponse({
        ok: true,
        message: 'Created/verified Jan–Dec sheets, Phone_Calls (Row 2 headers), Task_List, Call_Logs, and Notifications.'
      });
    }

    if (action === 'upsertProduct') {
      ensureMonthlySheets(ss);
      const r = body.record;
      const sheet = ss.getSheetByName(body.month || r.month);
      const rowValues = [
        r.slNo, r.userName, r.userId, r.userAddress, r.mobileNumber, r.plan,
        r.reasonForLeaving, r.lineCategory, r.endDate, r.openingDate,
        r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
        r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || ''
      ];
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][2]).trim().toLowerCase() === String(r.userId).trim().toLowerCase()) {
          foundRow = i + 1;
          break;
        }
      }
      if (foundRow > 0) {
        sheet.getRange(foundRow, 1, 1, PRODUCT_HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return jsonResponse({ ok: true, message: 'Saved to ' + sheet.getName() + ' sheet.' });
    }

    if (action === 'deleteProduct') {
      ensureMonthlySheets(ss);
      const r = body.record;
      const sheet = ss.getSheetByName(body.month || r.month);
      const data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][2]).trim().toLowerCase() === String(r.userId).trim().toLowerCase()) {
          sheet.deleteRow(i + 1);
          break;
        }
      }
      return jsonResponse({ ok: true, message: 'Removed from ' + sheet.getName() + ' sheet.' });
    }

    if (action === 'upsertPhoneCall') {
      const sheet = ensurePhoneCallSheet(ss);
      const r = body.record;
      const data = sheet.getDataRange().getValues();
      const targetUser = String(r.username || '').trim().toLowerCase();
      let foundRow = -1;
      for (let i = 2; i < data.length; i++) {
        if (String(data[i][2]).trim().toLowerCase() === targetUser) {
          foundRow = i + 1;
          break;
        }
      }
      const rowValues = [
        r.sn, r.custId, r.username, r.name, r.packageName, r.balance, r.expDate,
        r.lastLogout, r.mobile, r.created, r.status, r.flatLevel, r.house, r.road,
        r.area, r.ip, r.pop, r.group, r.netBill, r.vlanBox, r.nid, r.email,
        r.discount, r.billCycle, r.remarks, r.dob, r.usedMonths, r.district,
        r.thana, r.callBy, r.firstCallRemarks, r.secondCallRemarks, r.reason,
        r.lastCalledAt || new Date().toISOString(),
        r.doneForTask ? 'Done' : '', r.taskId || ''
      ];
      if (foundRow > 0) {
        sheet.getRange(foundRow, 1, 1, PHONE_CALL_HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return jsonResponse({ ok: true, message: 'Synced Phone Call record for ' + r.username });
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
        t.id, t.sn, t.custId, t.username, t.name, t.mobile, t.address, t.packagePlan,
        t.callStatus, t.callReason, t.callRemarks || '', t.callBy, t.calledAt, t.status,
        t.assignedUserName || '', t.targetMonth || '', t.assignedBy || '',
        t.assignedAt || '', t.productCollectionId || ''
      ];
      if (foundRow > 0) {
        sheet.getRange(foundRow, 1, 1, TASK_LIST_HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return jsonResponse({ ok: true, message: 'Synced Task ' + t.id });
    }

    if (action === 'logCallEntry') {
      const sheet = ensureCallLogsSheet(ss);
      const l = body.record;
      sheet.appendRow([
        l.id, l.calledAt, l.month, l.year, l.callBy, l.username, l.customerName,
        l.mobile, l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || ''
      ]);
      return jsonResponse({ ok: true, message: 'Logged monthly call entry.' });
    }

    if (action === 'logNotification') {
      const sheet = ensureNotificationSheet(ss);
      const n = body.notification;
      sheet.appendRow([n.timestamp, n.category, n.actorName, n.title, n.detail]);
      return jsonResponse({ ok: true, message: 'Notification logged.' });
    }

    if (action === 'bulkSync') {
      if (body.products && body.products.length) {
        ensureMonthlySheets(ss);
        MONTHS.forEach(function(month) {
          const monthRows = body.products.filter(function(p) { return p.month === month; });
          const sheet = ss.getSheetByName(month);
          if (monthRows.length) {
            if (sheet.getLastRow() > 1) {
              sheet.getRange(2, 1, sheet.getLastRow() - 1, PRODUCT_HEADERS.length).clearContent();
            }
            const matrix = monthRows.map(function(r) {
              return [
                r.slNo, r.userName, r.userId, r.userAddress, r.mobileNumber, r.plan,
                r.reasonForLeaving, r.lineCategory, r.endDate, r.openingDate,
                r.onuSerialNo, r.onu, r.fiber, r.tj, r.adapter, r.remarks,
                r.inputBy, r.openBy, r.taskId || '', r.assignedUserName || r.openBy || ''
              ];
            });
            sheet.getRange(2, 1, matrix.length, PRODUCT_HEADERS.length).setValues(matrix);
          }
        });
      }
      if (body.phoneCalls && body.phoneCalls.length) {
        const sheet = ensurePhoneCallSheet(ss);
        if (sheet.getLastRow() > 2) {
          sheet.getRange(3, 1, sheet.getLastRow() - 2, PHONE_CALL_HEADERS.length).clearContent();
        }
        const matrix = body.phoneCalls.map(function(r) {
          return [
            r.sn, r.custId, r.username, r.name, r.packageName, r.balance, r.expDate,
            r.lastLogout, r.mobile, r.created, r.status, r.flatLevel, r.house, r.road,
            r.area, r.ip, r.pop, r.group, r.netBill, r.vlanBox, r.nid, r.email,
            r.discount, r.billCycle, r.remarks, r.dob, r.usedMonths, r.district,
            r.thana, r.callBy, r.firstCallRemarks, r.secondCallRemarks, r.reason,
            r.lastCalledAt || '', r.doneForTask ? 'Done' : '', r.taskId || ''
          ];
        });
        sheet.getRange(3, 1, matrix.length, PHONE_CALL_HEADERS.length).setValues(matrix);
      }
      if (body.tasks && body.tasks.length) {
        const sheet = ensureTaskListSheet(ss);
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, TASK_LIST_HEADERS.length).clearContent();
        }
        const matrix = body.tasks.map(function(t) {
          return [
            t.id, t.sn, t.custId, t.username, t.name, t.mobile, t.address, t.packagePlan,
            t.callStatus, t.callReason, t.callRemarks || '', t.callBy, t.calledAt, t.status,
            t.assignedUserName || '', t.targetMonth || '', t.assignedBy || '',
            t.assignedAt || '', t.productCollectionId || ''
          ];
        });
        sheet.getRange(2, 1, matrix.length, TASK_LIST_HEADERS.length).setValues(matrix);
      }
      if (body.callLogs && body.callLogs.length) {
        const sheet = ensureCallLogsSheet(ss);
        if (sheet.getLastRow() > 1) {
          sheet.getRange(2, 1, sheet.getLastRow() - 1, CALL_LOG_HEADERS.length).clearContent();
        }
        const matrix = body.callLogs.map(function(l) {
          return [
            l.id, l.calledAt, l.month, l.year, l.callBy, l.username, l.customerName,
            l.mobile, l.status, l.reason, l.firstCallRemarks || '', l.secondCallRemarks || ''
          ];
        });
        sheet.getRange(2, 1, matrix.length, CALL_LOG_HEADERS.length).setValues(matrix);
      }
      return jsonResponse({ ok: true, message: 'Bulk synchronization completed across all sheets.' });
    }

    if (action === 'fetchAll') {
      ensureMonthlySheets(ss);
      const products = [];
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
            mobileNumber: String(r[4] || ''),
            plan: String(r[5] || ''),
            reasonForLeaving: String(r[6] || ''),
            lineCategory: String(r[7] || ''),
            endDate: String(r[8] || ''),
            openingDate: String(r[9] || ''),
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

      const phoneSheet = ensurePhoneCallSheet(ss);
      const phoneRows = phoneSheet.getDataRange().getValues();
      const phoneCalls = [];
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
          expDate: String(r[6] || ''),
          lastLogout: String(r[7] || ''),
          mobile: String(r[8] || ''),
          created: String(r[9] || ''),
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
          dob: String(r[25] || ''),
          usedMonths: Number(r[26]) || 0,
          district: String(r[27] || ''),
          thana: String(r[28] || ''),
          address: [r[11], r[12], r[13], r[14], r[28], r[27]].filter(Boolean).join(', '),
          callBy: String(r[29] || ''),
          firstCallRemarks: String(r[30] || ''),
          secondCallRemarks: String(r[31] || ''),
          reason: String(r[32] || ''),
          lastCalledAt: String(r[33] || ''),
          doneForTask: String(r[34] || '').toLowerCase() === 'done',
          taskId: String(r[35] || '')
        });
      }

      const taskSheet = ensureTaskListSheet(ss);
      const taskRows = taskSheet.getDataRange().getValues();
      const tasks = [];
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
          mobile: String(t[5] || ''),
          address: String(t[6] || ''),
          packagePlan: String(t[7] || ''),
          callStatus: String(t[8]) === 'Lock' ? 'Lock' : 'Expired',
          callReason: String(t[9] || ''),
          callRemarks: String(t[10] || ''),
          callBy: String(t[11] || ''),
          calledAt: String(t[12] || ''),
          createdAt: String(t[12] || new Date().toISOString()),
          status: String(t[13]) === 'assigned_to_collection' ? 'assigned_to_collection' : 'pending_assignment',
          assignedUserName: String(t[14] || ''),
          targetMonth: String(t[15] || '') || undefined,
          assignedBy: String(t[16] || ''),
          assignedAt: String(t[17] || ''),
          productCollectionId: String(t[18] || '')
        });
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
