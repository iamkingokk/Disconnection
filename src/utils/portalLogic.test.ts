import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  buildPhoneCallExcelRows,
  buildProductRecordFromTask,
  buildTaskFromPhoneCall,
  canUserControlProductRecord,
  composeCustomerAddress,
  computeActiveAlertsForUser,
  computeDashboardMetrics,
  computeMonthlyCallReport,
  createDefaultMonthLocks,
  createPhoneCallUploadTemplateWorkbook,
  createPhoneCallWorkbook,
  extractCustIdNumber,
  findDuplicateUsername,
  findOverlappingOfficeRule,
  formatCustIdRange,
  getNextSerialNumber,
  getVisiblePhoneCallsForUser,
  getVisibleProductsForUser,
  getVisibleTasksForUser,
  hasPermission,
  isEquipmentPending,
  isMonthSheetLocked,
  isValidAppsScriptUrl,
  parsePhoneCallUploadSheet,
  resolveOfficeByCustId,
  sortPhoneCallsByExpDate,
} from './portalLogic';
import {
  DEFAULT_OFFICE_SEQUENCES,
  DEFAULT_ROLES,
  DEFAULT_USERS,
  SEED_CALL_LOGS,
  SEED_PHONE_CALLS,
  SEED_PRODUCTS,
  SEED_TASKS,
} from '../data/seedData';
import { PHONE_CALL_EXPORT_HEADERS, PHONE_CALL_SHEET_HEADERS } from '../types/portal';

test('isEquipmentPending treats Pending and empty as pending, Collected/Opened/N/A as resolved', () => {
  assert.equal(isEquipmentPending('Pending'), true);
  assert.equal(isEquipmentPending(''), true);
  assert.equal(isEquipmentPending('Collected'), false);
  assert.equal(isEquipmentPending('Opened'), false);
  assert.equal(isEquipmentPending('N/A'), false);
  assert.equal(isEquipmentPending('Damaged'), true);
});

test('computeDashboardMetrics calculates ONU pending, Fiber pending, top packages, reasons, and 12-month Jan-Dec breakdown', () => {
  const metrics = computeDashboardMetrics(SEED_PRODUCTS, SEED_PHONE_CALLS);
  assert.equal(metrics.totalRecords, SEED_PRODUCTS.length);
  assert.equal(metrics.monthlyPending.length, 12);
  assert.equal(metrics.monthlyPending[0].month, 'Jan');
  assert.equal(metrics.monthlyPending[11].month, 'Dec');

  // Verify sum of monthly ONU pending matches total ONU pending
  const monthlyOnuSum = metrics.monthlyPending.reduce((acc, m) => acc + m.onuPending, 0);
  const monthlyFiberSum = metrics.monthlyPending.reduce((acc, m) => acc + m.fiberPending, 0);
  assert.equal(monthlyOnuSum, metrics.onuOpenPending);
  assert.equal(monthlyFiberSum, metrics.fiberOpenPending);

  // Most left package should be 20 Mbps Bronze in seed data
  assert.equal(metrics.topLeftPackages[0].name, '20 Mbps Bronze');
  assert.ok(metrics.leavingReasons.length > 0);

  // Phone call summary
  assert.equal(metrics.phoneCallSummary.expired, 3);
  assert.equal(metrics.phoneCallSummary.lock, 3);
  assert.equal(metrics.phoneCallSummary.total, 6);
});

test('findDuplicateUsername detects duplicates case-insensitively and ignores trimmed whitespace', () => {
  const dup = findDuplicateUsername(SEED_PHONE_CALLS, '  NET_RAHIM04  ');
  assert.ok(dup);
  assert.equal(dup?.custId, 'CID-10421');

  // Excludes self when editing existing record
  const selfExcluded = findDuplicateUsername(SEED_PHONE_CALLS, 'net_rahim04', 'call-1');
  assert.equal(selfExcluded, null);

  // Non-existing username returns null
  const fresh = findDuplicateUsername(SEED_PHONE_CALLS, 'net_brandnew99');
  assert.equal(fresh, null);
});

test('composeCustomerAddress joins 29-column Google Sheet address fields cleanly', () => {
  const composed = composeCustomerAddress({
    flatLevel: '4A',
    house: '12',
    road: '9',
    area: 'Banani',
    thana: 'Banani',
    district: 'Dhaka',
  });
  assert.equal(composed, 'Flat 4A, House 12, Road 9, Banani, Banani, Dhaka');
});

test('Phone Call Excel export leaves 1st row blank, puts headers on 2nd row, and starts data on 3rd row', () => {
  const rows = buildPhoneCallExcelRows(SEED_PHONE_CALLS);
  assert.equal(rows[0].length, 0, 'Row 1 must be completely blank');
  assert.deepEqual(rows[1], [...PHONE_CALL_EXPORT_HEADERS], 'Row 2 must match exact export headers');
  assert.equal(rows[2][3], 'net_rahim04', 'Row 3 must contain the first customer record');

  // Verify actual XLSX worksheet cell placement
  const wb = createPhoneCallWorkbook(SEED_PHONE_CALLS);
  const ws = wb.Sheets['Phone Call Report'];
  assert.equal(ws['A1'], undefined, 'Cell A1 must be empty');
  assert.equal(ws['A2']?.v, 'Call By', 'Cell A2 must be Call By header');
  assert.equal(ws['D2']?.v, 'Username', 'Cell D2 must be Username header');
  assert.equal(ws['D3']?.v, 'net_rahim04', 'Cell D3 must contain first data username');

  // Verify formula injection neutralization on text cells while keeping negative balances numeric
  const malicious = [
    {
      ...SEED_PHONE_CALLS[0],
      firstCallRemarks: '=CMD|calc',
      balance: -1500,
    },
  ];
  const safeRows = buildPhoneCallExcelRows(malicious);
  assert.equal(safeRows[2][10], "'=CMD|calc");
  assert.equal(safeRows[2][6], -1500);

  // Verify workbook serializes cleanly to buffer
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  assert.ok(buf.length > 0);
});

test('hasPermission enforces role-based access control accurately', () => {
  const superAdmin = DEFAULT_USERS[0];
  const callAgent = DEFAULT_USERS[1];
  assert.equal(hasPermission(superAdmin, DEFAULT_ROLES, 'manage_roles'), true);
  assert.equal(hasPermission(callAgent, DEFAULT_ROLES, 'log_phone_call'), true);
  assert.equal(hasPermission(callAgent, DEFAULT_ROLES, 'delete_product'), false);
  assert.equal(hasPermission(callAgent, DEFAULT_ROLES, 'manage_roles'), false);
});

test('isValidAppsScriptUrl strictly accepts only HTTPS Google Apps Script Web App URLs', () => {
  assert.equal(
    isValidAppsScriptUrl('https://script.google.com/macros/s/AKfycbx12345_abcde/exec'),
    true
  );
  assert.equal(
    isValidAppsScriptUrl('https://script.google.com/macros/u/1/s/AKfycbx12345/exec'),
    true
  );
  assert.equal(isValidAppsScriptUrl('http://localhost:3000/api'), false);
  assert.equal(isValidAppsScriptUrl('http://169.254.169.254/latest/meta-data/'), false);
  assert.equal(isValidAppsScriptUrl('https://evil.example.com/macros/s/123/exec'), false);
});

test('getNextSerialNumber computes next sequential S/L or SN', () => {
  assert.equal(getNextSerialNumber([]), 1);
  assert.equal(getNextSerialNumber([{ slNo: 1 }, { slNo: 4 }, { slNo: 2 }]), 5);
});

test('parsePhoneCallUploadSheet skips Row 1, maps all 29 Row-2 billing columns, and blocks duplicates', () => {
  const wb = createPhoneCallUploadTemplateWorkbook();
  const parsed = parsePhoneCallUploadSheet(wb, SEED_PHONE_CALLS);
  assert.equal(parsed.headerRowNumber, 2);
  assert.equal(parsed.matchedHeaders.length, PHONE_CALL_SHEET_HEADERS.length);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.skippedDuplicates, 0);

  const row = parsed.imported[0];
  assert.equal(row.custId, 'CID-10999');
  assert.equal(row.username, 'net_sample01');
  assert.equal(row.packageName, '20 Mbps Bronze');
  assert.equal(row.balance, -850);
  assert.equal(row.vlanBox, 'VLAN-204 / Box-10');
  assert.equal(row.thana, 'Uttara West');
  assert.equal(row.district, 'Dhaka');
  assert.ok(row.address.includes('Uttara Sector 7'));

  // Re-uploading against existing imported rows blocks duplicates
  const dupRun = parsePhoneCallUploadSheet(wb, [...SEED_PHONE_CALLS, row]);
  assert.equal(dupRun.imported.length, 0);
  assert.equal(dupRun.skippedDuplicates, 1);
});

test('3-stage flow: Phone Call Done -> Task -> Product Collection auto-fills strictly up to Plan', () => {
  const call = SEED_PHONE_CALLS[0];
  const task = buildTaskFromPhoneCall(call, 'Sadman Sakib');
  assert.equal(task.username, call.username);
  assert.equal(task.packagePlan, call.packageName);
  assert.equal(task.status, 'pending_assignment');

  const assignedTech = DEFAULT_USERS[3]; // Hasan Mahmud
  const decRecords = SEED_PRODUCTS.filter((p) => p.month === 'Dec');
  const product = buildProductRecordFromTask(
    task,
    'Dec',
    assignedTech,
    'Tanvir Rahman',
    decRecords
  );

  // Auto-entered up to Plan
  assert.equal(product.userName, call.name);
  assert.equal(product.userId, call.username);
  assert.equal(product.mobileNumber, call.mobile);
  assert.equal(product.plan, call.packageName);
  assert.equal(product.fromTaskAutoFilled, true);
  assert.equal(product.assignedUserId, assignedTech.id);
  assert.equal(product.openBy, assignedTech.name);

  // Post-Plan fields remain empty / Pending for assigned user entry
  assert.equal(product.reasonForLeaving, '');
  assert.equal(product.lineCategory, '');
  assert.equal(product.onuSerialNo, '');
  assert.equal(product.onu, 'Pending');
  assert.equal(product.fiber, 'Pending');
});

test('1-31 Month Lock locks past months while allowing assigned row user or Month Controller', () => {
  const locks = createDefaultMonthLocks();
  const decDate = new Date('2026-12-17T10:00:00Z');

  // Jan is closed & locked in Dec; Dec is open during Dec 1-31
  const janEval = isMonthSheetLocked('Jan', locks, decDate);
  const decEval = isMonthSheetLocked('Dec', locks, decDate);
  assert.equal(janEval.locked, true);
  assert.equal(decEval.locked, false);

  // pc-jan-1 is assigned to Hasan Mahmud (usr-4)
  const janAssignedRecord = SEED_PRODUCTS[0];
  const hasan = DEFAULT_USERS.find((u) => u.id === 'usr-4')!;
  const nusrat = DEFAULT_USERS.find((u) => u.id === 'usr-2')!;
  const rafiq = DEFAULT_USERS.find((u) => u.id === 'usr-3')!;

  const hasanCtrl = canUserControlProductRecord(
    hasan,
    DEFAULT_ROLES,
    janAssignedRecord,
    locks,
    decDate
  );
  assert.equal(hasanCtrl.allowed, true);
  assert.equal(hasanCtrl.isAssignedOverride, true);

  const nusratCtrl = canUserControlProductRecord(
    nusrat,
    DEFAULT_ROLES,
    janAssignedRecord,
    locks,
    decDate
  );
  assert.equal(nusratCtrl.allowed, false);

  // Assigning Rafiq as Jan Month Controller grants control on locked Jan sheet
  const locksWithController = {
    ...locks,
    Jan: {
      ...locks.Jan,
      assignedControllerUserId: rafiq.id,
      assignedControllerName: rafiq.name,
    },
  };
  const rafiqCtrl = canUserControlProductRecord(
    rafiq,
    DEFAULT_ROLES,
    janAssignedRecord,
    locksWithController,
    decDate
  );
  assert.equal(rafiqCtrl.allowed, true);
  assert.equal(rafiqCtrl.isAssignedOverride, true);
});

test('hasPermission honors per-user customPermissions overrides', () => {
  const customUser = {
    ...DEFAULT_USERS[1], // Call Agent normally cannot manage_tasks
    customPermissions: ['view_dashboard', 'manage_tasks'] as const,
  };
  assert.equal(
    hasPermission(
      { ...customUser, customPermissions: [...customUser.customPermissions] },
      DEFAULT_ROLES,
      'manage_tasks'
    ),
    true
  );
  assert.equal(
    hasPermission(
      { ...customUser, customPermissions: [...customUser.customPermissions] },
      DEFAULT_ROLES,
      'log_phone_call'
    ),
    false
  );
});

test('computeMonthlyCallReport aggregates monthly calls per user accurately', () => {
  const decReport = computeMonthlyCallReport(SEED_CALL_LOGS, 'Dec', SEED_PHONE_CALLS);
  assert.equal(decReport.totalCalls, 5);
  assert.equal(decReport.activeAgents, 3);
  const sadman = decReport.agentStats.find((a) => a.agentName === 'Sadman Sakib');
  assert.ok(sadman);
  assert.equal(sadman?.totalCalls, 2);
  assert.equal(sadman?.doneToTaskCount, 1);

  const novReport = computeMonthlyCallReport(SEED_CALL_LOGS, 'Nov', SEED_PHONE_CALLS);
  assert.equal(novReport.totalCalls, 1);
  assert.equal(novReport.agentStats[0].agentName, 'Sadman Sakib');
});

test('Office Cust ID sequence rules resolve Sonadanga (01-3999), Gollamari (4000-5999), Boyra (6000-19999), and detect overlaps', () => {
  assert.equal(extractCustIdNumber('01'), 1);
  assert.equal(extractCustIdNumber('CID-4440'), 4440);
  assert.equal(formatCustIdRange(1, 3999), '01 – 3999');

  assert.equal(resolveOfficeByCustId('01', DEFAULT_OFFICE_SEQUENCES)?.officeName, 'Sonadanga Office');
  assert.equal(resolveOfficeByCustId('3999', DEFAULT_OFFICE_SEQUENCES)?.officeName, 'Sonadanga Office');
  assert.equal(resolveOfficeByCustId('4440', DEFAULT_OFFICE_SEQUENCES)?.officeName, 'Gollamari Office');
  assert.equal(resolveOfficeByCustId('6604', DEFAULT_OFFICE_SEQUENCES)?.officeName, 'Boyra Office');
  assert.equal(resolveOfficeByCustId('25000', DEFAULT_OFFICE_SEQUENCES), null);

  // Overlap detection catches conflicting Cust ID sequences
  const overlap = findOverlappingOfficeRule(DEFAULT_OFFICE_SEQUENCES, 3500, 4200);
  assert.equal(overlap?.officeName, 'Sonadanga Office');
  assert.equal(findOverlappingOfficeRule(DEFAULT_OFFICE_SEQUENCES, 20000, 25000), null);
});

test('3-branch isolation strictly separates Phone Call, Task List, and Product Collection per branch employee', () => {
  const admin = DEFAULT_USERS.find((u) => u.id === 'usr-1')!; // All Offices
  const sadman = DEFAULT_USERS.find((u) => u.id === 'usr-5')!; // Sonadanga Office
  const rafiq = DEFAULT_USERS.find((u) => u.id === 'usr-3')!; // Gollamari Office
  const nusrat = DEFAULT_USERS.find((u) => u.id === 'usr-2')!; // Boyra Office

  // Active Phone Call queue excludes archived/completed call-2 (net_sumaiya22)
  const adminCalls = getVisiblePhoneCallsForUser(SEED_PHONE_CALLS, admin, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(adminCalls.canViewAllOffices, true);
  assert.equal(adminCalls.visibleRecords.length, 5);

  const sadmanCalls = getVisiblePhoneCallsForUser(SEED_PHONE_CALLS, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(sadmanCalls.allowedOffices[0].officeName, 'Sonadanga Office');
  assert.deepEqual(sadmanCalls.visibleRecords.map((r) => r.custId), ['2512']);

  const rafiqCalls = getVisiblePhoneCallsForUser(SEED_PHONE_CALLS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(rafiqCalls.allowedOffices[0].officeName, 'Gollamari Office');
  assert.deepEqual(rafiqCalls.visibleRecords.map((r) => r.custId), ['4440', '5590']);

  const nusratCalls = getVisiblePhoneCallsForUser(SEED_PHONE_CALLS, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(nusratCalls.allowedOffices[0].officeName, 'Boyra Office');
  assert.deepEqual(nusratCalls.visibleRecords.map((r) => r.custId), ['CID-10421', '6604']);

  // Task List isolation: SEED_TASKS[0] is in Sonadanga Office -> visible to Sadman, hidden from Rafiq & Nusrat
  assert.equal(getVisibleTasksForUser(SEED_TASKS, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks.length, 1);
  assert.equal(getVisibleTasksForUser(SEED_TASKS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks.length, 0);
  assert.equal(getVisibleTasksForUser(SEED_TASKS, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks.length, 0);

  // Product Collection isolation: Rafiq only sees Gollamari Office rows
  const rafiqProds = getVisibleProductsForUser(SEED_PRODUCTS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.ok(rafiqProds.visibleProducts.length > 0);
  assert.ok(rafiqProds.visibleProducts.every((p) => p.officeId === 'office-gollamari'));
});

test('sortPhoneCallsByExpDate orders chronologically 1 -> 2 -> 3 without jumbling', () => {
  const jumbled = [
    { ...SEED_PHONE_CALLS[0], id: 'c3', expDate: '2026-01-15' },
    { ...SEED_PHONE_CALLS[0], id: 'c1', expDate: '2026-01-01' },
    { ...SEED_PHONE_CALLS[0], id: 'c2', expDate: '2026-01-02' },
    { ...SEED_PHONE_CALLS[0], id: 'c4', expDate: '2026-01-03' },
  ];
  const sorted = sortPhoneCallsByExpDate(jumbled);
  assert.deepEqual(
    sorted.map((r) => r.expDate),
    ['2026-01-01', '2026-01-02', '2026-01-03', '2026-01-15']
  );
});

test('parsePhoneCallUploadSheet detects both duplicate usernames and existing subscribers missing from upload', () => {
  const wb = createPhoneCallUploadTemplateWorkbook(); // contains net_sample01 on Row 3
  const parsed = parsePhoneCallUploadSheet(wb, SEED_PHONE_CALLS);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.skippedDuplicates, 0);
  // Active (non-archived) existing seed subscribers not in the uploaded sheet are flagged as missingFromUpload
  assert.equal(parsed.missingFromUpload.length, 5);
});

test('computeActiveAlertsForUser surfaces Follow-Up Calls to branch office, No Response to caller, and Turn Off reconnects', () => {
  const dec17 = new Date('2026-12-17T10:00:00Z');
  const sadman = DEFAULT_USERS.find((u) => u.id === 'usr-5')!; // Sonadanga Office
  const nusrat = DEFAULT_USERS.find((u) => u.id === 'usr-2')!; // Boyra Office
  const rafiq = DEFAULT_USERS.find((u) => u.id === 'usr-3')!; // Gollamari Office

  // Sadman (Sonadanga): has his No Response recall (call-3) + Sonadanga Turn Off reconnect (pc-dec-1)
  const sadmanAlerts = computeActiveAlertsForUser(
    SEED_PHONE_CALLS,
    SEED_PRODUCTS,
    sadman,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    dec17
  );
  assert.equal(sadmanAlerts.noResponseRecalls.length, 1);
  assert.equal(sadmanAlerts.noResponseRecalls[0].username, 'net_khaled88');
  assert.equal(sadmanAlerts.turnOffReconnects.length, 1);
  assert.equal(sadmanAlerts.turnOffReconnects[0].userId, 'ff_rahim90');
  assert.equal(sadmanAlerts.dueFollowUps.length, 0); // Boyra follow-up must NOT leak to Sonadanga

  // Nusrat (Boyra): has Boyra Follow-Up due today (call-1) + her No Response recall (call-6)
  const nusratAlerts = computeActiveAlertsForUser(
    SEED_PHONE_CALLS,
    SEED_PRODUCTS,
    nusrat,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    dec17
  );
  assert.equal(nusratAlerts.dueFollowUps.length, 1);
  assert.equal(nusratAlerts.dueFollowUps[0].username, 'net_rahim04');
  assert.equal(nusratAlerts.noResponseRecalls.length, 1);
  assert.equal(nusratAlerts.noResponseRecalls[0].username, 'net_monir08');

  // Rafiq (Gollamari): sees zero alerts from Boyra or Sonadanga
  const rafiqAlerts = computeActiveAlertsForUser(
    SEED_PHONE_CALLS,
    SEED_PRODUCTS,
    rafiq,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    dec17
  );
  assert.equal(rafiqAlerts.totalCount, 0);
});
