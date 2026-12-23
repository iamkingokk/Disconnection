import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  applyDuplicatePatchToProductRecord,
  buildManualTaskRecord,
  buildPhoneCallExcelRows,
  buildProductRecordFromTask,
  buildTaskAssignmentMessage,
  buildTaskFromPhoneCall,
  buildUserIdMonthsIndex,
  canUserAccessNavTab,
  canUserControlProductRecord,
  composeCustomerAddress,
  computeActiveAlertsForUser,
  computeAllCallRemindersForUser,
  computeDashboardMetrics,
  computeMonthlyCallReport,
  computeUncalledMonthNoticeSummary,
  createDefaultMonthLocks,
  createPhoneCallUploadTemplateWorkbook,
  createPhoneCallWorkbook,
  createProductCollectionWorkbook,
  evaluateMarkDoneForReason,
  extractCustIdNumber,
  findDuplicateUsername,
  findOverlappingOfficeRule,
  findProductMatchesByUsername,
  findProductUsernameDuplicates,
  findSameSheetDuplicateUserIds,
  formatBangladeshMobile,
  formatCustIdRange,
  formatPortalDate,
  formatPortalDateTime,
  formatReminderNotificationBody,
  getAccessibleNavTabs,
  getNextSerialNumber,
  getProductEquipmentMicroStatus,
  getProductEquipmentSummaryStatus,
  getVisibleCallLogsForUser,
  getVisiblePhoneCallsForUser,
  getVisibleProductsForUser,
  getVisibleTasksForUser,
  hasPermission,
  isEquipmentPending,
  isMonthSheetLocked,
  isPhoneCallUncalled,
  isProductEquipmentAnyPending,
  isTaskAssignmentMessageForUser,
  isTaskOwnedByUser,
  isValidAppsScriptUrl,
  mergeTaskIntoProductRecord,
  parseEligiblePhoneCallStatus,
  parseExpDateToTimestamp,
  parsePhoneCallUploadSheet,
  parseProductCollectionUploadSheet,
  partitionCallRemindersBySchedule,
  resolveOfficeByCustId,
  sortPhoneCallsByExpDate,
  toHtmlDateInputValue,
} from './portalLogic';
import {
  DEFAULT_CONNECTIONS,
  DEFAULT_OFFICE_SEQUENCES,
  DEFAULT_ROLES,
  DEFAULT_USERS,
  SEED_CALL_LOGS,
  SEED_NOTIFICATIONS,
  SEED_PHONE_CALLS,
  SEED_PRODUCTS,
  SEED_TASKS,
} from '../data/seedData';
import {
  TEST_CALL_LOGS as SAMPLE_CALL_LOGS,
  TEST_PHONE_CALLS as SAMPLE_PHONE_CALLS,
  TEST_PRODUCTS as SAMPLE_PRODUCTS,
  TEST_TASKS as SAMPLE_TASKS,
} from './portalTestFixtures';
import {
  ALL_PERMISSIONS,
  PAGE_PERMISSION_MATRIX,
  PHONE_CALL_EXPORT_HEADERS,
  PHONE_CALL_SHEET_HEADERS,
} from '../types/portal';

test('isEquipmentPending treats Pending and empty as pending, Collected/Opened/N/A as resolved', () => {
  assert.equal(isEquipmentPending('Pending'), true);
  assert.equal(isEquipmentPending(''), true);
  assert.equal(isEquipmentPending('Collected'), false);
  assert.equal(isEquipmentPending('Opened'), false);
  assert.equal(isEquipmentPending('N/A'), false);
  assert.equal(isEquipmentPending('Damaged'), true);
});

test('computeDashboardMetrics calculates ONU pending, Fiber pending, top packages, reasons, and 12-month Jan-Dec breakdown', () => {
  const metrics = computeDashboardMetrics(SAMPLE_PRODUCTS, SAMPLE_PHONE_CALLS);
  assert.equal(metrics.totalRecords, SAMPLE_PRODUCTS.length);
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
  const dup = findDuplicateUsername(SAMPLE_PHONE_CALLS, '  NET_RAHIM04  ');
  assert.ok(dup);
  assert.equal(dup?.custId, 'CID-10421');

  // Excludes self when editing existing record
  const selfExcluded = findDuplicateUsername(SAMPLE_PHONE_CALLS, 'net_rahim04', 'call-1');
  assert.equal(selfExcluded, null);

  // Non-existing username returns null
  const fresh = findDuplicateUsername(SAMPLE_PHONE_CALLS, 'net_brandnew99');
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
  const rows = buildPhoneCallExcelRows(SAMPLE_PHONE_CALLS);
  assert.equal(rows[0].length, 0, 'Row 1 must be completely blank');
  assert.deepEqual(rows[1], [...PHONE_CALL_EXPORT_HEADERS], 'Row 2 must match exact export headers');
  assert.equal(rows[2][3], 'net_rahim04', 'Row 3 must contain the first customer record');

  // Verify actual XLSX worksheet cell placement
  const wb = createPhoneCallWorkbook(SAMPLE_PHONE_CALLS);
  const ws = wb.Sheets['Phone Call Report'];
  assert.equal(ws['A1'], undefined, 'Cell A1 must be empty');
  assert.equal(ws['A2']?.v, 'Call By', 'Cell A2 must be Call By header');
  assert.equal(ws['D2']?.v, 'Username', 'Cell D2 must be Username header');
  assert.equal(ws['D3']?.v, 'net_rahim04', 'Cell D3 must contain first data username');

  // Verify formula injection neutralization on text cells while keeping negative balances numeric
  const malicious = [
    {
      ...SAMPLE_PHONE_CALLS[0],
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
  assert.equal(ALL_PERMISSIONS.some((p) => (p.key as string) === 'delete_product'), false);
  assert.equal(hasPermission(callAgent, DEFAULT_ROLES, 'add_product'), false);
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
  const parsed = parsePhoneCallUploadSheet(wb, SAMPLE_PHONE_CALLS);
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
  const dupRun = parsePhoneCallUploadSheet(wb, [...SAMPLE_PHONE_CALLS, row]);
  assert.equal(dupRun.imported.length, 0);
  assert.equal(dupRun.skippedDuplicates, 1);
});

test('3-stage flow: Phone Call Done -> Task -> Product Collection auto-fills strictly up to Plan', () => {
  const call = SAMPLE_PHONE_CALLS[0]; // called by Nusrat Jahan (usr-2)
  const task = buildTaskFromPhoneCall(call, 'Sadman Sakib', DEFAULT_OFFICE_SEQUENCES, 'usr-5');
  assert.equal(task.username, call.username);
  assert.equal(task.packagePlan, call.packageName);
  assert.equal(task.status, 'pending_assignment');
  assert.equal(task.callBy, 'Nusrat Jahan');
  assert.equal(task.callByUserId, 'usr-2');

  // Uncalled row stamps logged-in actor name and user ID
  const uncalled = SAMPLE_PHONE_CALLS.find((c) => c.id === 'call-5')!;
  const actorTask = buildTaskFromPhoneCall(uncalled, 'Nusrat Jahan', DEFAULT_OFFICE_SEQUENCES, 'usr-2');
  assert.equal(actorTask.callBy, 'Nusrat Jahan');
  assert.equal(actorTask.callByUserId, 'usr-2');

  const assignedTech = DEFAULT_USERS[3]; // Hasan Mahmud
  const decRecords = SAMPLE_PRODUCTS.filter((p) => p.month === 'Dec');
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
  const janAssignedRecord = SAMPLE_PRODUCTS[0];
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
  const decReport = computeMonthlyCallReport(SAMPLE_CALL_LOGS, 'Dec', SAMPLE_PHONE_CALLS);
  assert.equal(decReport.totalCalls, 5);
  assert.equal(decReport.activeAgents, 3);
  const sadman = decReport.agentStats.find((a) => a.agentName === 'Sadman Sakib');
  assert.ok(sadman);
  assert.equal(sadman?.totalCalls, 2);
  assert.equal(sadman?.doneToTaskCount, 1);

  const novReport = computeMonthlyCallReport(SAMPLE_CALL_LOGS, 'Nov', SAMPLE_PHONE_CALLS);
  assert.equal(novReport.totalCalls, 1);
  assert.equal(novReport.agentStats[0].agentName, 'Sadman Sakib');
});

test('Cust ID range helpers resolve custom rules and detect overlaps', () => {
  assert.equal(extractCustIdNumber('01'), 1);
  assert.equal(extractCustIdNumber('CID-4440'), 4440);
  assert.equal(formatCustIdRange(1, 3999), '01 – 3999');

  const sampleRules = [
    {
      id: 'office-north',
      officeName: 'North Hub',
      startCustId: 1,
      endCustId: 3999,
      assignedUserIds: ['usr-5'],
      color: 'blue' as const,
    },
    {
      id: 'office-south',
      officeName: 'South Hub',
      startCustId: 4000,
      endCustId: 5999,
      assignedUserIds: ['usr-3'],
      color: 'emerald' as const,
    },
  ];

  assert.equal(resolveOfficeByCustId('01', sampleRules)?.officeName, 'North Hub');
  assert.equal(resolveOfficeByCustId('4440', sampleRules)?.officeName, 'South Hub');
  assert.equal(resolveOfficeByCustId('25000', sampleRules), null);

  const overlap = findOverlappingOfficeRule(sampleRules, 3500, 4200);
  assert.equal(overlap?.officeName, 'North Hub');
  assert.equal(findOverlappingOfficeRule(sampleRules, 20000, 25000), null);
});

test('Phone Call and Product Collection remain accessible to all active users, while Task List is scoped to the caller (Super Admin sees all)', () => {
  assert.equal(DEFAULT_OFFICE_SEQUENCES.length, 0);
  const admin = DEFAULT_USERS.find((u) => u.id === 'usr-1')!;
  const sadman = DEFAULT_USERS.find((u) => u.id === 'usr-5')!;
  const rafiq = DEFAULT_USERS.find((u) => u.id === 'usr-3')!;
  const nusrat = DEFAULT_USERS.find((u) => u.id === 'usr-2')!;

  const adminCalls = getVisiblePhoneCallsForUser(SAMPLE_PHONE_CALLS, admin, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(adminCalls.canViewAllOffices, true);
  assert.equal(adminCalls.visibleRecords.length, 5);

  const sadmanCalls = getVisiblePhoneCallsForUser(SAMPLE_PHONE_CALLS, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(sadmanCalls.canViewAllOffices, true);
  assert.equal(sadmanCalls.visibleRecords.length, 5);

  const rafiqCalls = getVisiblePhoneCallsForUser(SAMPLE_PHONE_CALLS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(rafiqCalls.visibleRecords.length, 5);

  const nusratCalls = getVisiblePhoneCallsForUser(SAMPLE_PHONE_CALLS, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(nusratCalls.visibleRecords.length, 5);

  // SAMPLE_TASKS[0] belongs to Sadman Sakib (usr-5)
  assert.equal(isTaskOwnedByUser(SAMPLE_TASKS[0], sadman), true);
  assert.equal(isTaskOwnedByUser(SAMPLE_TASKS[0], nusrat), false);

  const sadmanTasks = getVisibleTasksForUser(SAMPLE_TASKS, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(sadmanTasks.isCallerScoped, true);
  assert.equal(sadmanTasks.visibleTasks.length, 1);

  const nusratTasksBefore = getVisibleTasksForUser(SAMPLE_TASKS, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(nusratTasksBefore.isCallerScoped, true);
  assert.equal(nusratTasksBefore.visibleTasks.length, 0);

  const rafiqTasks = getVisibleTasksForUser(SAMPLE_TASKS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(rafiqTasks.isCallerScoped, true);
  assert.equal(rafiqTasks.visibleTasks.length, 0);

  // When Nusrat places a call and marks Done, only Nusrat (and Super Admin) see Nusrat's task
  const nusratNewTask = buildTaskFromPhoneCall(
    SAMPLE_PHONE_CALLS[0],
    nusrat.name,
    DEFAULT_OFFICE_SEQUENCES,
    nusrat.id
  );
  const allTasks = [nusratNewTask, ...SAMPLE_TASKS];
  assert.equal(getVisibleTasksForUser(allTasks, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks.length, 1);
  assert.equal(getVisibleTasksForUser(allTasks, nusrat, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks[0].callBy, 'Nusrat Jahan');
  assert.equal(getVisibleTasksForUser(allTasks, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks.length, 1);
  assert.equal(getVisibleTasksForUser(allTasks, sadman, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES).visibleTasks[0].callBy, 'Sadman Sakib');

  const adminTasks = getVisibleTasksForUser(allTasks, admin, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(adminTasks.isCallerScoped, false);
  assert.equal(adminTasks.visibleTasks.length, 2);

  const rafiqProds = getVisibleProductsForUser(SAMPLE_PRODUCTS, rafiq, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES);
  assert.equal(rafiqProds.visibleProducts.length, SAMPLE_PRODUCTS.length);
});

test('sortPhoneCallsByExpDate orders chronologically 1 -> 2 -> 3 without jumbling', () => {
  const jumbled = [
    { ...SAMPLE_PHONE_CALLS[0], id: 'c3', expDate: '2026-01-15' },
    { ...SAMPLE_PHONE_CALLS[0], id: 'c1', expDate: '2026-01-01' },
    { ...SAMPLE_PHONE_CALLS[0], id: 'c2', expDate: '2026-01-02' },
    { ...SAMPLE_PHONE_CALLS[0], id: 'c4', expDate: '2026-01-03' },
  ];
  const sorted = sortPhoneCallsByExpDate(jumbled);
  assert.deepEqual(
    sorted.map((r) => r.expDate),
    ['2026-01-01', '2026-01-02', '2026-01-03', '2026-01-15']
  );
});

test('parsePhoneCallUploadSheet detects both duplicate usernames and existing subscribers missing from upload', () => {
  const wb = createPhoneCallUploadTemplateWorkbook(); // contains net_sample01 on Row 3
  const parsed = parsePhoneCallUploadSheet(wb, SAMPLE_PHONE_CALLS);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.skippedDuplicates, 0);
  // Active (non-archived) existing seed subscribers not in the uploaded sheet are flagged as missingFromUpload
  assert.equal(parsed.missingFromUpload.length, 5);
});

test('computeActiveAlertsForUser surfaces Follow-Up Calls, No Response recalls, and Turn Off reconnects', () => {
  const dec17 = new Date('2026-12-17T10:00:00Z');
  const sadman = DEFAULT_USERS.find((u) => u.id === 'usr-5')!;
  const nusrat = DEFAULT_USERS.find((u) => u.id === 'usr-2')!;

  const sadmanAlerts = computeActiveAlertsForUser(
    SAMPLE_PHONE_CALLS,
    SAMPLE_PRODUCTS,
    sadman,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    dec17
  );
  assert.equal(sadmanAlerts.noResponseRecalls.length, 1);
  assert.equal(sadmanAlerts.noResponseRecalls[0].username, 'net_khaled88');
  assert.equal(sadmanAlerts.turnOffReconnects.length, 1);
  assert.equal(sadmanAlerts.turnOffReconnects[0].userId, 'ff_rahim90');
  assert.equal(sadmanAlerts.dueFollowUps.length, 1);

  const nusratAlerts = computeActiveAlertsForUser(
    SAMPLE_PHONE_CALLS,
    SAMPLE_PRODUCTS,
    nusrat,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    dec17
  );
  assert.equal(nusratAlerts.dueFollowUps.length, 1);
  assert.equal(nusratAlerts.dueFollowUps[0].username, 'net_rahim04');
  assert.equal(nusratAlerts.noResponseRecalls.length, 1);
  assert.equal(nusratAlerts.noResponseRecalls[0].username, 'net_monir08');
});

test('Apps Script backend uses single "Phone Call" tab, single "Task List" tab, and separate Jan-Dec Product Collection tabs', async () => {
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const PHONE_CALL_SHEET_NAME = 'Phone Call';"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const TASK_LIST_SHEET_NAME = 'Task List';"));
  assert.ok(
    GOOGLE_APPS_SCRIPT_CODE.includes(
      "const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];"
    )
  );
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'deleteTask'"));
});

test('Phone Call upload allows shared Cust ID across distinct Usernames, blocks duplicate Usernames, and never treats Cust ID as Username', () => {
  const rows = [
    [],
    ['SN', 'Cust ID', 'Username', 'Name', 'Package', 'Balance', 'Exp Date', 'Mobile', 'Status'],
    [10, 'CID-10421', 'net_shared_cust_a', 'Second User Same CustID', '20 Mbps Bronze', -500, '2026-12-20', '01700-000001', 'Expired'],
    [11, 'CID-10421', 'net_rahim04', 'Duplicate Username Row', '20 Mbps Bronze', -500, '2026-12-20', '01700-000002', 'Expired'],
    [12, 'CID-10421', '', 'Missing Username Row', '20 Mbps Bronze', -500, '2026-12-20', '01700-000003', 'Expired'],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Upload');

  const parsed = parsePhoneCallUploadSheet(wb, SAMPLE_PHONE_CALLS, 1);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.imported[0].custId, 'CID-10421');
  assert.equal(parsed.imported[0].username, 'net_shared_cust_a');
  assert.equal(parsed.skippedDuplicates, 1);
  assert.deepEqual(parsed.duplicateUsernames, ['net_rahim04']);
  assert.equal(parsed.skippedMissingUsername, 1);
});

test('Product Collection duplicate detection distinguishes same-month duplicates vs cross-month (e.g. Jan vs Dec) history', () => {
  // ff_mahmud01 exists in Jan (SAMPLE_PRODUCTS[0])
  const crossMonth = findProductUsernameDuplicates(SAMPLE_PRODUCTS, '  FF_MAHMUD01 ', 'Dec');
  assert.equal(crossMonth.sameMonthMatch, null);
  assert.equal(crossMonth.otherMonthMatches.length, 1);
  assert.equal(crossMonth.otherMonthMatches[0].month, 'Jan');

  // ff_rahim90 exists in Dec
  const sameMonth = findProductUsernameDuplicates(SAMPLE_PRODUCTS, 'ff_rahim90', 'Dec');
  assert.ok(sameMonth.sameMonthMatch);
  assert.equal(sameMonth.sameMonthMatch?.month, 'Dec');
  assert.equal(sameMonth.otherMonthMatches.length, 0);

  // Same-sheet duplicate scanner detects duplicate User IDs on a single month tab
  const duplicatedProducts = [
    ...SAMPLE_PRODUCTS,
    { ...SAMPLE_PRODUCTS[0], id: 'pc-jan-dup', slNo: 99 },
  ];
  const groups = findSameSheetDuplicateUserIds(duplicatedProducts, 'Jan');
  assert.equal(groups.length, 1);
  assert.equal(groups[0].displayUserId, 'ff_mahmud01');
  assert.equal(groups[0].records.length, 2);

  // Cross-month index tracks all months a User ID appears in
  const index = buildUserIdMonthsIndex([
    ...SAMPLE_PRODUCTS,
    { ...SAMPLE_PRODUCTS[0], id: 'pc-dec-repeat', month: 'Dec', slNo: 99 },
  ]);
  assert.deepEqual(index.get('ff_mahmud01'), ['Jan', 'Dec']);
});

test('parseProductCollectionUploadSheet classifies clean rows, same-month duplicates, cross-month Jan conflicts, and in-file duplicates', () => {
  const rows = [
    ['S/L No', 'Cust ID', 'User Name', 'User ID', 'User Address', 'Mobile Number', 'Plan', 'Open By'],
    [1, 'CID-10421', 'Brand New User', 'ff_brandnew01', 'Uttara', '01700-111111', '20 Mbps Bronze', 'Hasan Mahmud'],
    [2, 'CID-10421', 'Abdur Rahim', 'ff_rahim90', 'Uttara', '01712-665544', '20 Mbps Bronze', 'Hasan Mahmud'], // exists in Dec (same month)
    [3, 'CID-99999', 'Mahmudul Hasan', 'ff_mahmud01', 'Uttara', '01711-234501', '20 Mbps Bronze', 'Hasan Mahmud'], // exists in Jan (other month)
    [4, 'CID-88888', 'In File Dup', 'ff_brandnew01', 'Uttara', '01700-111111', '20 Mbps Bronze', 'Hasan Mahmud'], // duplicate inside upload file
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Dec');

  const parsed = parseProductCollectionUploadSheet(wb, SAMPLE_PRODUCTS, 'Dec', 'Tanvir Rahman', DEFAULT_USERS);
  assert.equal(parsed.cleanImports.length, 1);
  assert.equal(parsed.cleanImports[0].userId, 'ff_brandnew01');

  assert.equal(parsed.sameMonthDuplicates.length, 1);
  assert.equal(parsed.sameMonthDuplicates[0].existing.month, 'Dec');

  assert.equal(parsed.otherMonthConflicts.length, 1);
  assert.equal(parsed.otherMonthConflicts[0].otherMonthMatches[0].month, 'Jan');

  assert.deepEqual(parsed.inFileDuplicateUserIds, ['ff_brandnew01']);

  // Verify mergeTaskIntoProductRecord updates existing Jan record cleanly without changing ID or month
  const janExisting = SAMPLE_PRODUCTS[0];
  const hasan = DEFAULT_USERS.find((u) => u.id === 'usr-4')!;
  const mergedJan = mergeTaskIntoProductRecord(
    janExisting,
    { ...SAMPLE_TASKS[0], username: janExisting.userId, name: janExisting.userName, packagePlan: '50 Mbps Gold' },
    hasan,
    'Tanvir Rahman'
  );
  assert.equal(mergedJan.id, janExisting.id);
  assert.equal(mergedJan.month, 'Jan');
  assert.equal(mergedJan.plan, '50 Mbps Gold');
});

test('DEFAULT_CONNECTIONS configures a single unified Google Sheet connection', () => {
  assert.equal(DEFAULT_CONNECTIONS.length, 1);
  assert.equal(DEFAULT_CONNECTIONS[0].target, 'unified');
});

test('Application starts with zero mock/seed operational records for live data uploads', () => {
  assert.equal(SEED_PRODUCTS.length, 0);
  assert.equal(SEED_PHONE_CALLS.length, 0);
  assert.equal(SEED_TASKS.length, 0);
  assert.equal(SEED_CALL_LOGS.length, 0);
  assert.equal(SEED_NOTIFICATIONS.length, 0);
});

test('Phone Call upload imports strictly Status = Expired or Lock and skips Active/other rows', () => {
  assert.equal(parseEligiblePhoneCallStatus('Expired'), 'Expired');
  assert.equal(parseEligiblePhoneCallStatus('expired'), 'Expired');
  assert.equal(parseEligiblePhoneCallStatus('Lock'), 'Lock');
  assert.equal(parseEligiblePhoneCallStatus('Locked'), 'Lock');
  assert.equal(parseEligiblePhoneCallStatus('Active'), null);
  assert.equal(parseEligiblePhoneCallStatus('Online'), null);
  assert.equal(parseEligiblePhoneCallStatus('Unlocked'), null);
  assert.equal(parseEligiblePhoneCallStatus(''), null);

  const rows = [
    [],
    ['SN', 'Cust ID', 'Username', 'Name', 'Package', 'Balance', 'Exp Date', 'Mobile', 'Status'],
    [1, '101', 'user_active', 'Active User', '20 Mbps Bronze', 0, '2026-12-25', '01700-000001', 'Active'],
    [2, '102', 'user_expired', 'Expired User', '20 Mbps Bronze', -850, '2026-12-10', '01700-000002', 'Expired'],
    [3, '103', 'user_lock', 'Locked User', '30 Mbps Silver', -1200, '2026-12-08', '01700-000003', 'Lock'],
    [4, '104', 'user_online', 'Online User', '30 Mbps Silver', 500, '2026-12-30', '01700-000004', 'Online'],
    [5, '105', 'user_blank_status', 'Blank Status', '20 Mbps Bronze', 0, '2026-12-15', '01700-000005', ''],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Upload');

  const parsed = parsePhoneCallUploadSheet(wb, []);
  assert.equal(parsed.imported.length, 2);
  assert.deepEqual(
    parsed.imported.map((r) => [r.username, r.status]),
    [
      ['user_expired', 'Expired'],
      ['user_lock', 'Lock'],
    ]
  );
  assert.equal(parsed.skippedNonEligibleStatus, 3);
});

test('All sheets, exports, parsers, and Code.gs enforce "12 December 2026" date format consistently', async () => {
  assert.equal(formatPortalDate('2026-12-12'), '12 December 2026');
  assert.equal(formatPortalDate('12/12/2026'), '12 December 2026');
  assert.equal(formatPortalDate('12-01-2026'), '12 January 2026');
  assert.equal(formatPortalDate('12 December 2026'), '12 December 2026');
  assert.equal(formatPortalDate('2026-12-05'), '5 December 2026');
  assert.equal(formatPortalDate(''), '');

  assert.equal(toHtmlDateInputValue('12 December 2026'), '2026-12-12');
  assert.equal(toHtmlDateInputValue('5 January 2026'), '2026-01-05');

  const tsA = parseExpDateToTimestamp('8 December 2026');
  const tsB = parseExpDateToTimestamp('12 December 2026');
  assert.ok(tsA < tsB);

  assert.ok(formatPortalDateTime('2026-12-12 14:30').startsWith('12 December 2026'));

  // Phone Call Excel export formats Exp Date as 12 December 2026
  const phoneRows = buildPhoneCallExcelRows(SAMPLE_PHONE_CALLS);
  assert.equal(phoneRows[2][7], '10 December 2026');

  // Product Collection Excel export formats End Date as 12 December 2026
  const prodWb = createProductCollectionWorkbook('Dec', [SAMPLE_PRODUCTS[SAMPLE_PRODUCTS.length - 1]]);
  const prodWs = prodWb.Sheets['Dec'];
  assert.equal(prodWs['I2']?.v, '10 December 2026');

  // Apps Script backend includes "d mmmm yyyy" sheet date formatting across tabs
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const SHEET_DATE_NUMBER_FORMAT = 'd mmmm yyyy';"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('formatPortalDateForSheet_'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('formatDateColumnsInSheet_'));
});

test('computeUncalledMonthNoticeSummary caps notice board to latest 2 active months', () => {
  const base = SAMPLE_PHONE_CALLS[0];
  const queue = [
    { ...base, id: 'u-jan-1', month: 'Jan' as const, expDate: '12 January 2026', callBy: '', firstCallRemarks: '', secondCallRemarks: '', lastCalledAt: '', reason: '', doneForTask: false },
    { ...base, id: 'u-nov-1', month: 'Nov' as const, expDate: '15 November 2026', callBy: '', firstCallRemarks: '', secondCallRemarks: '', lastCalledAt: '', reason: '', doneForTask: false },
    { ...base, id: 'u-nov-2', month: 'Nov' as const, expDate: '16 November 2026', callBy: '', firstCallRemarks: '', secondCallRemarks: '', lastCalledAt: '', reason: '', doneForTask: false },
    // Already called -> excluded
    { ...base, id: 'c-nov-3', month: 'Nov' as const, expDate: '22 November 2026', callBy: 'Nusrat', firstCallRemarks: 'Busy', reason: 'No Response', doneForTask: false },
    // Dec uncalled -> counted under Dec
    { ...base, id: 'u-dec-1', month: 'Dec' as const, expDate: '10 December 2026', callBy: '', firstCallRemarks: '', secondCallRemarks: '', lastCalledAt: '', reason: '', doneForTask: false },
  ];
  assert.equal(isPhoneCallUncalled(queue[0]), true);
  assert.equal(isPhoneCallUncalled(queue[3]), false);

  // Default maxMonths=2 returns latest 2 active months (Nov & Dec)
  const summary = computeUncalledMonthNoticeSummary(queue);
  assert.deepEqual(summary, [
    { month: 'Nov', fullMonthName: 'November', uncalledCount: 2 },
    { month: 'Dec', fullMonthName: 'December', uncalledCount: 1 },
  ]);
});

test('findProductMatchesByUsername & getProductEquipmentMicroStatus report ONU/Fiber collection micro-status and support Code.gs batch upserts', async () => {
  const janSample = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pc-match-1',
    month: 'Nov' as const,
    userId: 'net_rahim04',
    onu: 'Collected',
    fiber: 'Pending',
    tj: 'Pending',
  };
  const decSample = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pc-match-2',
    month: 'Dec' as const,
    userId: 'NET_KARIM05',
    onu: 'Collected',
    fiber: 'Collected',
    tj: 'Pending',
  };
  const pendingSample = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pc-match-3',
    month: 'Dec' as const,
    userId: 'net_pending01',
    onu: 'Pending',
    fiber: 'Pending',
    tj: 'Pending',
  };

  const list = [janSample, decSample, pendingSample];
  assert.equal(
    getProductEquipmentMicroStatus(findProductMatchesByUsername(list, 'net_rahim04'))?.label,
    'ONU Collected'
  );
  assert.equal(
    getProductEquipmentMicroStatus(findProductMatchesByUsername(list, 'net_karim05'))?.label,
    'ONU Collected · Fiber Collected'
  );
  assert.equal(
    getProductEquipmentMicroStatus(findProductMatchesByUsername(list, 'net_pending01'))?.label,
    'In Collection (Dec) · Pending'
  );
  assert.equal(getProductEquipmentMicroStatus(findProductMatchesByUsername(list, 'unknown_user')), null);

  const { GOOGLE_APPS_SCRIPT_CODE, syncAllRecordsToSheet } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'upsertPhoneCallsBatch'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'upsertProductsBatch'"));

  // Empty local cache sync must safely no-op without calling bulkSync
  const noopRes = await syncAllRecordsToSheet(DEFAULT_CONNECTIONS[0], [], [], [], []);
  assert.equal(noopRes.ok, true);
});

test('evaluateMarkDoneForReason enforces Settings Reason Mark-Done rules on both front Done button and Log Call popup', () => {
  const rules = {
    'No Response': 'require_second_call' as const,
    'Follow Up Call': 'block_done' as const,
    'Discontinue Requested': 'allow_anytime' as const,
  };

  // Require 2nd Call Step: blocked with only 1st Call Remarks, allowed once both 1st & 2nd remarks exist
  const onlyFirst = evaluateMarkDoneForReason('No Response', 'Did not pick up', '', rules);
  assert.equal(onlyFirst.allowed, false);
  assert.equal(onlyFirst.rule, 'require_second_call');

  const bothSteps = evaluateMarkDoneForReason('No Response', 'Did not pick up', 'Agreed to leave', rules);
  assert.equal(bothSteps.allowed, true);

  // Block Done Completely: always blocked even with both remarks filled
  const blocked = evaluateMarkDoneForReason('Follow Up Call', 'Call back', 'Spoke again', rules);
  assert.equal(blocked.allowed, false);
  assert.equal(blocked.rule, 'block_done');

  // Allow Anytime: allowed with 1st Call Remarks + Reason
  const allowed = evaluateMarkDoneForReason('Discontinue Requested', 'Customer relocating', '', rules);
  assert.equal(allowed.allowed, true);
});

test('formatBangladeshMobile & Code.gs preserve leading 0 on mobile numbers (1732457380 -> 01732457380)', async () => {
  assert.equal(formatBangladeshMobile('1732457380'), '01732457380');
  assert.equal(formatBangladeshMobile(1732457380), '01732457380');
  assert.equal(formatBangladeshMobile("'01732457380"), '01732457380');
  assert.equal(formatBangladeshMobile('01732457380'), '01732457380');
  assert.equal(formatBangladeshMobile('1819-123456'), '01819-123456');

  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('formatMobileForSheet_'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('formatTextColumnsInSheet_'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("setNumberFormat('@')"));
});

test('Task List reasonForLeaving transfers to Product Collection and duplicate warning updates existing Jan sheet directly', () => {
  const staff = DEFAULT_USERS[1];
  const taskWithReason = {
    ...SAMPLE_TASKS[0],
    username: 'jan_repeat_user',
    name: 'Repeat User',
    reasonForLeaving: 'Shifted Location',
  };

  // Non-duplicate path carries chosen Reason for Leaving into new Product Collection record
  const created = buildProductRecordFromTask(taskWithReason, 'Dec', staff, 'Admin', []);
  assert.equal(created.month, 'Dec');
  assert.equal(created.reasonForLeaving, 'Shifted Location');

  // Duplicate in January (Jan) sheet: merge task + apply inline ONU/Fiber/TJ/Adapter/Status update onto Jan
  const existingJanRecord = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pc-jan-existing-1',
    month: 'Jan' as const,
    slNo: 7,
    userId: 'jan_repeat_user',
    userName: 'Repeat User',
    onu: 'Pending',
    fiber: 'Pending',
    tj: 'Pending',
    adapter: 'Pending',
    reasonForLeaving: '',
  };

  const dupCheck = findProductUsernameDuplicates([existingJanRecord], taskWithReason.username, 'Dec');
  assert.equal(dupCheck.sameMonthMatch, null);
  assert.equal(dupCheck.otherMonthMatches.length, 1);
  assert.equal(dupCheck.otherMonthMatches[0].month, 'Jan');

  const mergedJan = mergeTaskIntoProductRecord(existingJanRecord, taskWithReason, staff, 'Admin');
  const patchedJan = applyDuplicatePatchToProductRecord(mergedJan, {
    onu: 'Collected',
    fiber: 'Collected',
    tj: 'Collected',
    adapter: 'N/A',
    reasonForLeaving: 'Shifted Location',
    lineCategory: 'Fiber',
    remarks: 'Collected directly via duplicate modal',
  });

  // Stays in January sheet (no duplicate Dec row), equipment & status updated
  assert.equal(patchedJan.month, 'Jan');
  assert.equal(patchedJan.slNo, 7);
  assert.equal(patchedJan.onu, 'Collected');
  assert.equal(patchedJan.fiber, 'Collected');
  assert.equal(patchedJan.tj, 'Collected');
  assert.equal(patchedJan.adapter, 'N/A');
  assert.equal(patchedJan.reasonForLeaving, 'Shifted Location');
  assert.equal(patchedJan.lineCategory, 'Fiber');
  assert.equal(patchedJan.remarks, 'Collected directly via duplicate modal');

  const statusSummary = getProductEquipmentSummaryStatus(patchedJan);
  assert.equal(statusSummary.label, 'All Collected');
  assert.equal(statusSummary.collectedCount, 4);
});

test('isProductEquipmentAnyPending identifies Pending Product rows across ONU, Fiber, TJ, and Adapter by month', () => {
  const collectedRow = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pp-ok-1',
    month: 'Nov' as const,
    onu: 'Collected',
    fiber: 'Collected',
    tj: 'N/A',
    adapter: 'Collected',
  };
  const pendingAdapterRow = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pp-pend-1',
    month: 'Jan' as const,
    onu: 'Collected',
    fiber: 'Collected',
    tj: 'Collected',
    adapter: 'Pending',
  };
  const pendingOnuRow = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pp-pend-2',
    month: 'Dec' as const,
    onu: 'Pending',
    fiber: 'Collected',
    tj: 'Collected',
    adapter: 'N/A',
  };

  assert.equal(isProductEquipmentAnyPending(collectedRow), false);
  assert.equal(isProductEquipmentAnyPending(pendingAdapterRow), true);
  assert.equal(isProductEquipmentAnyPending(pendingOnuRow), true);

  const pendingOnly = [collectedRow, pendingAdapterRow, pendingOnuRow].filter(isProductEquipmentAnyPending);
  assert.deepEqual(pendingOnly.map((r) => `${r.month}:${r.id}`), ['Jan:pp-pend-1', 'Dec:pp-pend-2']);
});

test('Task List Turn Off reason carries reconnectMonth & formatted reconnectCallDate into Product Collection', () => {
  const staff = DEFAULT_USERS[1];
  const turnOffTask = {
    ...SAMPLE_TASKS[0],
    username: 'turnoff_user_01',
    name: 'Turn Off Subscriber',
    reasonForLeaving: 'Turn Off',
    reconnectMonth: 'Feb' as const,
    reconnectCallDate: '2026-02-18',
  };

  const created = buildProductRecordFromTask(turnOffTask, 'Dec', staff, 'Admin', []);
  assert.equal(created.reasonForLeaving, 'Turn Off');
  assert.equal(created.reconnectMonth, 'Feb');
  assert.equal(created.reconnectCallDate, '18 February 2026');
  assert.equal(created.reconnectCallCompleted, false);

  const existingJan = {
    ...SAMPLE_PRODUCTS[0],
    id: 'pc-jan-turnoff',
    month: 'Jan' as const,
    userId: 'turnoff_user_01',
  };
  const merged = mergeTaskIntoProductRecord(existingJan, turnOffTask, staff, 'Admin');
  assert.equal(merged.month, 'Jan');
  assert.equal(merged.reasonForLeaving, 'Turn Off');
  assert.equal(merged.reconnectMonth, 'Feb');
  assert.equal(merged.reconnectCallDate, '18 February 2026');
  assert.equal(merged.reconnectCallCompleted, false);
});

test('computeAllCallRemindersForUser scopes reminders strictly by caller for agents and shows all for Super Admin', async () => {
  const agentA = DEFAULT_USERS[1]; // Nusrat Jahan
  const agentB = DEFAULT_USERS[2]; // Tanvir Ahmed
  const superAdmin = DEFAULT_USERS[0];

  const refDate = new Date('2026-12-20T10:00:00Z');
  const phoneCalls = [
    {
      ...SAMPLE_PHONE_CALLS[0],
      id: 'call-rem-1',
      username: 'user_fu_a',
      name: 'Customer FollowUp A',
      reason: 'Follow Up Call',
      followUpDate: '19 December 2026',
      followUpResolved: false,
      callBy: agentA.name,
      callByUserId: agentA.id,
      firstCallRemarks: 'Call back tomorrow',
    },
    {
      ...SAMPLE_PHONE_CALLS[0],
      id: 'call-rem-2',
      username: 'user_nr_b',
      name: 'Customer NoResp B',
      reason: 'No Response',
      needsRecall: true,
      callBy: agentB.name,
      callByUserId: agentB.id,
      lastCalledAt: '18 December 2026',
      firstCallRemarks: 'No answer',
    },
  ];
  const products = [
    {
      ...SAMPLE_PRODUCTS[0],
      id: 'prod-rem-to-a',
      month: 'Nov' as const,
      userId: 'user_to_a',
      userName: 'Customer TurnOff A',
      reasonForLeaving: 'Turn Off',
      reconnectMonth: 'Dec' as const,
      reconnectCallDate: '25 December 2026',
      reconnectCallCompleted: false,
      inputBy: agentA.name,
      openBy: agentA.name,
      assignedUserId: agentA.id,
      assignedUserName: agentA.name,
      onu: 'Collected',
      fiber: 'Collected',
      tj: 'Collected',
      adapter: 'Collected',
    },
    {
      ...SAMPLE_PRODUCTS[0],
      id: 'prod-rem-pp-a',
      month: 'Oct' as const,
      userId: 'user_pp_a',
      userName: 'Customer Pending A',
      onu: 'Pending',
      fiber: 'Collected',
      tj: 'Collected',
      adapter: 'Collected',
      pendingCallBy: agentA.name,
      pendingFollowUpDate: '20 December 2026',
      pendingCallRemarks: 'Pickup ONU next visit',
    },
  ];

  // Agent A sees FollowUp A, TurnOff A, and PendingProduct A (3 reminders), NOT Agent B's No Response
  const remindersA = computeAllCallRemindersForUser(phoneCalls, products, agentA, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES, refDate);
  assert.equal(remindersA.length, 3);
  assert.equal(remindersA.some((r) => r.type === 'follow_up' && r.username === 'user_fu_a' && r.isDue), true);
  assert.equal(remindersA.some((r) => r.type === 'turn_off' && r.username === 'user_to_a' && r.isDue), true);
  assert.equal(remindersA.some((r) => r.type === 'pending_product' && r.username === 'user_pp_a' && r.isDue), true);
  assert.equal(remindersA.some((r) => r.username === 'user_nr_b'), false);

  // Agent B sees only their own No Response reminder
  const remindersB = computeAllCallRemindersForUser(phoneCalls, products, agentB, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES, refDate);
  assert.equal(remindersB.length, 1);
  assert.equal(remindersB[0].type, 'no_response');
  assert.equal(remindersB[0].username, 'user_nr_b');

  // Super Admin sees all 4 reminders across callers
  const remindersAdmin = computeAllCallRemindersForUser(phoneCalls, products, superAdmin, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES, refDate);
  assert.equal(remindersAdmin.length, 4);

  // Active due alerts include pendingProductReminders
  const alertsA = computeActiveAlertsForUser(phoneCalls, products, agentA, DEFAULT_ROLES, DEFAULT_OFFICE_SEQUENCES, refDate);
  assert.equal(alertsA.pendingProductReminders.length, 1);

  // Generic Notifications sheet tab & handlers are removed from Google Apps Script code
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.equal(GOOGLE_APPS_SCRIPT_CODE.includes("'Notifications'"), false);
  assert.equal(GOOGLE_APPS_SCRIPT_CODE.includes('ensureNotificationSheet'), false);
  assert.equal(GOOGLE_APPS_SCRIPT_CODE.includes('logNotification'), false);
});

test('getAccessibleNavTabs & canUserAccessNavTab hide unauthorized pages dedicatedly per role and custom override', () => {
  const superAdmin = DEFAULT_USERS[0]; // role-super-admin
  const callAgent = DEFAULT_USERS[1]; // role-call-agent
  const opsManager = DEFAULT_USERS[2]; // role-ops-manager
  const fieldTech = DEFAULT_USERS[3]; // role-field-tech

  // Super Admin & Operations Manager see all 9 nav tabs
  assert.equal(getAccessibleNavTabs(superAdmin, DEFAULT_ROLES).length, 9);
  assert.equal(getAccessibleNavTabs(opsManager, DEFAULT_ROLES).length, 9);

  // Call Center Agent strictly sees Dashboard, Phone Call, Call Reminders, Call Report (hides Task List, Product Collection, Pending Product, Google Sheet API, Settings)
  assert.deepEqual(getAccessibleNavTabs(callAgent, DEFAULT_ROLES), [
    'dashboard',
    'phone_call',
    'call_reminders',
    'call_report',
  ]);
  assert.equal(canUserAccessNavTab(callAgent, DEFAULT_ROLES, 'task_list'), false);
  assert.equal(canUserAccessNavTab(callAgent, DEFAULT_ROLES, 'product_collection'), false);
  assert.equal(canUserAccessNavTab(callAgent, DEFAULT_ROLES, 'pending_product'), false);
  assert.equal(canUserAccessNavTab(callAgent, DEFAULT_ROLES, 'google_sheet_api'), false);
  assert.equal(canUserAccessNavTab(callAgent, DEFAULT_ROLES, 'settings'), false);

  // Field Technician strictly sees Dashboard and Product Collection (hides Phone Call, Task List, Pending Product, Call Reminders, Call Report, Google Sheet API, Settings)
  assert.deepEqual(getAccessibleNavTabs(fieldTech, DEFAULT_ROLES), [
    'dashboard',
    'product_collection',
  ]);
  assert.equal(canUserAccessNavTab(fieldTech, DEFAULT_ROLES, 'phone_call'), false);
  assert.equal(canUserAccessNavTab(fieldTech, DEFAULT_ROLES, 'pending_product'), false);

  // Per-user customPermissions grants Pending Product & removes Dashboard dynamically
  const customizedTech = {
    ...fieldTech,
    customPermissions: ['edit_product' as const, 'manage_pending_products' as const],
  };
  assert.deepEqual(getAccessibleNavTabs(customizedTech, DEFAULT_ROLES), [
    'product_collection',
    'pending_product',
  ]);
});

test('getVisibleCallLogsForUser strictly isolates Monthly Call Report to active caller for non-admin users', async () => {
  const superAdmin = DEFAULT_USERS[0];
  const nusrat = DEFAULT_USERS[1]; // Call Center Agent (Nusrat Jahan)
  const sadman = DEFAULT_USERS[4]; // Call Center Agent (Sadman Sakib)

  const logs = [
    {
      ...SAMPLE_CALL_LOGS[0],
      id: 'cl-u1',
      callBy: nusrat.name,
      callByUserId: nusrat.id,
      month: 'Dec' as const,
    },
    {
      ...SAMPLE_CALL_LOGS[0],
      id: 'cl-u2',
      callBy: nusrat.name,
      callByUserId: undefined, // legacy name-only fallback
      month: 'Dec' as const,
    },
    {
      ...SAMPLE_CALL_LOGS[0],
      id: 'cl-u3',
      callBy: sadman.name,
      callByUserId: sadman.id,
      month: 'Dec' as const,
    },
  ];

  // Nusrat sees ONLY her 2 calls
  const nusratScope = getVisibleCallLogsForUser(logs, nusrat, DEFAULT_ROLES);
  assert.equal(nusratScope.isUserScoped, true);
  assert.equal(nusratScope.visibleLogs.length, 2);
  const nusratReport = computeMonthlyCallReport(nusratScope.visibleLogs, 'Dec', SAMPLE_PHONE_CALLS);
  assert.equal(nusratReport.totalCalls, 2);
  assert.equal(nusratReport.agentStats.length, 1);
  assert.equal(nusratReport.agentStats[0].agentName, nusrat.name);

  // Sadman sees ONLY his 1 call
  const sadmanScope = getVisibleCallLogsForUser(logs, sadman, DEFAULT_ROLES);
  assert.equal(sadmanScope.isUserScoped, true);
  assert.equal(sadmanScope.visibleLogs.length, 1);
  assert.equal(sadmanScope.visibleLogs[0].id, 'cl-u3');

  // Super Admin oversees all 3 calls across users
  const adminScope = getVisibleCallLogsForUser(logs, superAdmin, DEFAULT_ROLES);
  assert.equal(adminScope.isUserScoped, false);
  assert.equal(adminScope.visibleLogs.length, 3);

  // Code.gs creates and syncs Users & Roles tabs
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const USERS_SHEET_NAME = 'Users';"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const ROLES_SHEET_NAME = 'Roles';"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('ensureUsersSheet(ss)'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('ensureRolesSheet(ss)'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'syncUsersRoles'"));
});

test('Code.gs maintains full round-trip sync columns for Turn Off, Pending Products, Reminders, Queue Archive, and Call_Logs', async () => {
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');

  // Auto-upgrade trailing headers for existing spreadsheets
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('ensureTrailingHeaders_'));

  // Product Collection trailing fields
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Reconnect Month'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Reconnect Call Date'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Reconnect Call Completed'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Pending Call By'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Pending Follow-Up Date'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Assigned User ID'"));

  // Phone Call trailing fields (queue archive, active outside, recall/follow-up, caller user ID)
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Archived From Queue'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Marked Active Outside'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Needs Recall'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Follow-Up Date'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Follow-Up Resolved'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Call By User ID'"));

  // fetchAll restores callLogs for Monthly Call Report after Pull Sheet
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('callLogs: callLogs'));
});

test('Call Reminder notifications partition Today vs Upcoming with 4-field format, and Task Assignment triggers assignee auto-message', async () => {
  const staff = DEFAULT_USERS[1]; // Nusrat Jahan
  const other = DEFAULT_USERS[2]; // Tanvir Ahmed
  const refDate = new Date('2026-12-20T10:00:00Z');

  const phoneCalls = [
    {
      ...SAMPLE_PHONE_CALLS[0],
      id: 'call-today-1',
      custId: 'CID-8810',
      username: 'rahim_today',
      name: 'Rahim Uddin',
      reason: 'Follow Up Call',
      followUpDate: '20 December 2026',
      followUpResolved: false,
      callBy: staff.name,
      callByUserId: staff.id,
    },
    {
      ...SAMPLE_PHONE_CALLS[0],
      id: 'call-upcoming-1',
      custId: 'CID-8820',
      username: 'karim_upcoming',
      name: 'Karim Mia',
      reason: 'Follow Up Call',
      followUpDate: '27 December 2026',
      followUpResolved: false,
      callBy: staff.name,
      callByUserId: staff.id,
    },
  ];

  const reminders = computeAllCallRemindersForUser(
    phoneCalls,
    [],
    staff,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    refDate
  );
  const partitioned = partitionCallRemindersBySchedule(reminders);
  assert.equal(partitioned.todayCalls.length, 1);
  assert.equal(partitioned.upcomingCalls.length, 1);
  assert.equal(partitioned.todayCalls[0].custId, 'CID-8810');
  assert.equal(partitioned.upcomingCalls[0].custId, 'CID-8820');

  const formattedBody = formatReminderNotificationBody({
    name: partitioned.todayCalls[0].customerName,
    custId: partitioned.todayCalls[0].custId,
    username: partitioned.todayCalls[0].username,
    reason: partitioned.todayCalls[0].reasonLabel,
  });
  assert.equal(
    formattedBody,
    'Name: Rahim Uddin\nCust ID: CID-8810\nUser Name: rahim_today\nReason: Follow Up Call'
  );

  // Task assignment builds product record with taskAlertPending + targeted TaskAssignmentMessage
  const task = {
    ...SAMPLE_TASKS[0],
    custId: 'CID-9911',
    username: 'assigned_user_01',
    name: 'Salma Akter',
    reasonForLeaving: 'Shifted Location',
  };
  const createdProd = buildProductRecordFromTask(task, 'Dec', staff, 'Super Admin', []);
  assert.equal(createdProd.custId, 'CID-9911');
  assert.equal(createdProd.assignedBy, 'Super Admin');
  assert.equal(createdProd.taskAlertPending, true);

  const mergedProd = mergeTaskIntoProductRecord(createdProd, task, staff, 'Super Admin');
  assert.equal(mergedProd.custId, 'CID-9911');
  assert.equal(mergedProd.taskAlertPending, true);

  const msg = buildTaskAssignmentMessage({
    assignedUser: staff,
    assignedBy: 'Super Admin',
    record: createdProd,
    task,
  });
  assert.equal(isTaskAssignmentMessageForUser(msg, staff), true);
  assert.equal(isTaskAssignmentMessageForUser(msg, other), false);
  assert.equal(msg.custId, 'CID-9911');
  assert.equal(msg.reason, 'Shifted Location');

  // Verify Code.gs trailing task-alert & password-hash columns without adding a Notifications sheet
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Cust ID'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Assigned By'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Task Alert Pending'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Password Hash'"));
  assert.equal(GOOGLE_APPS_SCRIPT_CODE.includes("'Notifications'"), false);

  // Verify server auth core PBKDF2 hashing and HMAC session cookies
  const { hashPassword, verifyPassword, signSessionToken, verifySessionToken } = await import(
    '../../api/_authCore'
  );
  const pwHash = hashPassword('Fiber@2026');
  assert.equal(verifyPassword('Fiber@2026', pwHash), true);
  assert.equal(verifyPassword('WrongPass', pwHash), false);
  const token = signSessionToken(staff);
  assert.ok(token);
  const decoded = verifySessionToken(token);
  assert.equal(decoded?.userId, staff.id);
  assert.equal(verifySessionToken(`${token}tampered`), null);

  // Verify production mode without SESSION_SECRET still signs/verifies via in-memory fallback
  const prevNodeEnv = process.env.NODE_ENV;
  const prevSessionSecret = process.env.SESSION_SECRET;
  const prevAuthSecret = process.env.AUTH_SECRET;
  try {
    process.env.NODE_ENV = 'production';
    delete process.env.SESSION_SECRET;
    delete process.env.AUTH_SECRET;
    const prodToken = signSessionToken(staff);
    assert.ok(prodToken);
    assert.equal(verifySessionToken(prodToken)?.userId, staff.id);
  } finally {
    process.env.NODE_ENV = prevNodeEnv;
    if (prevSessionSecret !== undefined) process.env.SESSION_SECRET = prevSessionSecret;
    else delete process.env.SESSION_SECRET;
    if (prevAuthSecret !== undefined) process.env.AUTH_SECRET = prevAuthSecret;
    else delete process.env.AUTH_SECRET;
  }
});

test('Settings syncs to Google Sheet Settings tab, Page-Wise View/Add/Edit permissions isolate access, and Product Collection delete is permanently disabled', async () => {
  // 1. Product Collection deletion is permanently absent from ALL_PERMISSIONS & PAGE_PERMISSION_MATRIX
  assert.equal(ALL_PERMISSIONS.some((p) => (p.key as string) === 'delete_product'), false);
  const prodRow = PAGE_PERMISSION_MATRIX.find((r) => r.pageId === 'product_collection');
  assert.ok(prodRow);
  assert.equal(prodRow?.viewKey, 'view_product_collection');
  assert.equal(prodRow?.addKey, 'add_product');
  assert.equal(prodRow?.editKey, 'edit_product');
  assert.match(prodRow?.note ?? '', /disabled/i);

  // 2. View-only custom role sees authorized pages without Add/Edit rights
  const viewOnlyRole = {
    id: 'role-auditor-view-only',
    name: 'Auditor (View Only)',
    description: 'Read-only reviewer',
    permissions: [
      'view_dashboard' as const,
      'view_phone_call' as const,
      'view_task_list' as const,
      'view_product_collection' as const,
      'view_pending_products' as const,
      'view_call_reminders' as const,
      'view_call_report' as const,
      'view_settings' as const,
    ],
  };
  const viewOnlyUser = {
    ...DEFAULT_USERS[1],
    id: 'usr-view-only',
    roleId: viewOnlyRole.id,
  };
  const rolesWithViewer = [...DEFAULT_ROLES, viewOnlyRole];

  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'phone_call'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'task_list'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'product_collection'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'pending_product'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'call_reminders'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'settings'), true);
  assert.equal(canUserAccessNavTab(viewOnlyUser, rolesWithViewer, 'google_sheet_api'), false);

  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'add_phone_customer'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'log_phone_call'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'manage_tasks'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'add_product'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'edit_product'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'manage_pending_products'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'edit_call_reminders'), false);
  assert.equal(hasPermission(viewOnlyUser, rolesWithViewer, 'manage_categories'), false);

  // 3. Code.gs supports Settings tab sync/pull & permanently disables deleteProduct (while never adding Notifications tab)
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("const SETTINGS_SHEET_NAME = 'Settings';"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('ensureSettingsSheet(ss)'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('syncSettingsSheet_'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'syncCategories'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('Deleting Product Collection records is disabled.'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('categories: categories'));
  assert.equal(GOOGLE_APPS_SCRIPT_CODE.includes("'Notifications'"), false);
});

test('Task List manual Add Customer schedules Product Recovery Date reminders, carries into Product Collection, and clears once collected', async () => {
  const opsManager = DEFAULT_USERS[2]; // Rafiq Ahmed (Operations Manager)
  const techUser = DEFAULT_USERS[3]; // Hasan Mahmud (Field Technician)
  const refDate = new Date('2026-12-20T09:00:00Z');

  // 1. Permission matrix exposes add_task on task_list
  const taskRow = PAGE_PERMISSION_MATRIX.find((r) => r.pageId === 'task_list');
  assert.equal(taskRow?.addKey, 'add_task');
  assert.equal(hasPermission(opsManager, DEFAULT_ROLES, 'add_task'), true);
  assert.equal(hasPermission(techUser, DEFAULT_ROLES, 'add_task'), false);

  // 2. Manual task scheduled for Today (20 Dec 2026) and Upcoming (25 Dec 2026)
  const dueTask = buildManualTaskRecord({
    name: 'Mehedi Hasan',
    custId: 'CID-7105',
    username: 'mehedi_khulna',
    packagePlan: '30 Mbps Silver',
    productRecoveryDate: '2026-12-20',
    actorUser: opsManager,
    existingTasks: [],
    officeRules: DEFAULT_OFFICE_SEQUENCES,
  });
  const upcomingTask = buildManualTaskRecord({
    name: 'Sadia Afrin',
    custId: 'CID-7106',
    username: 'sadia_khulna',
    packagePlan: '50 Mbps Gold',
    productRecoveryDate: '2026-12-25',
    actorUser: opsManager,
    existingTasks: [dueTask],
    officeRules: DEFAULT_OFFICE_SEQUENCES,
  });

  assert.equal(dueTask.isManualTask, true);
  assert.equal(dueTask.productRecoveryDate, '20 December 2026');
  assert.equal(upcomingTask.productRecoveryDate, '25 December 2026');

  // 3. Alerts & Call Reminders emit "Ajke ei user er product open korte hobe" on due date and upcoming prior to date
  const alertsBeforeAssign = computeActiveAlertsForUser(
    [],
    [],
    opsManager,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    refDate,
    [dueTask, upcomingTask]
  );
  assert.equal(alertsBeforeAssign.productRecoveryReminders.length, 1);
  assert.equal(alertsBeforeAssign.productRecoveryReminders[0].username, 'mehedi_khulna');

  const remindersBeforeAssign = computeAllCallRemindersForUser(
    [],
    [],
    opsManager,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    refDate,
    [dueTask, upcomingTask]
  ).filter((r) => r.type === 'product_recovery');
  assert.equal(remindersBeforeAssign.length, 2);
  const dueRem = remindersBeforeAssign.find((r) => r.username === 'mehedi_khulna');
  const upcomingRem = remindersBeforeAssign.find((r) => r.username === 'sadia_khulna');
  assert.equal(dueRem?.isDue, true);
  assert.equal(dueRem?.reasonLabel, 'Ajke ei user er product open korte hobe');
  assert.equal(upcomingRem?.isDue, false);

  // 4. Moving manual task into Product Collection preserves productRecoveryDate until collected
  const assignedProduct = buildProductRecordFromTask(
    dueTask,
    'Dec',
    opsManager,
    opsManager.name,
    [],
    DEFAULT_OFFICE_SEQUENCES
  );
  assert.equal(assignedProduct.productRecoveryDate, '20 December 2026');

  const alertsInCollectionPending = computeActiveAlertsForUser(
    [],
    [assignedProduct],
    opsManager,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    refDate,
    []
  );
  assert.equal(alertsInCollectionPending.productRecoveryReminders.length, 1);
  assert.equal(alertsInCollectionPending.productRecoveryReminders[0].source, 'product');

  // Once ONU, Fiber, TJ, Adapter are all collected, the reminder automatically clears
  const collectedProduct = {
    ...assignedProduct,
    onu: 'Collected',
    fiber: 'Collected',
    tj: 'Collected',
    adapter: 'Collected',
  };
  const alertsAfterCollected = computeActiveAlertsForUser(
    [],
    [collectedProduct],
    opsManager,
    DEFAULT_ROLES,
    DEFAULT_OFFICE_SEQUENCES,
    refDate,
    []
  );
  assert.equal(alertsAfterCollected.productRecoveryReminders.length, 0);

  // 5. Code.gs headers include Product Recovery Date & Manual Task
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Product Recovery Date'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Manual Task'"));
});

test('Code.gs supports fresh-deploy Users/Roles seeding, upsertUser, setupAllTabs, and sheet-added user rows', async () => {
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');

  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('function setupAllTabs()'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('function upsertSingleUserRow_('));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("action === 'upsertUser'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('formatTextColumnsInSheet_(sheet, 2, matrix.length, [3, 9])'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('rolesSheet.getLastRow() <= 1'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('usersSheet.getLastRow() <= 1'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('settingsSheet.getLastRow() <= 1'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("id: uid || ('usr-sheet-' + i)"));
  assert.ok(!GOOGLE_APPS_SCRIPT_CODE.includes("'Notifications'"));
});

test('Fixed Admin account (Abu Bakkar / abu@speednet / IT / Super Admin) is enforced in seedData and Code.gs', async () => {
  const { FIXED_ADMIN_ACCOUNT, ensureFixedAdminUser } = await import('../data/seedData');
  const { GOOGLE_APPS_SCRIPT_CODE } = await import('../services/appsScriptApi');

  assert.equal(DEFAULT_USERS[0].id, 'usr-1');
  assert.equal(DEFAULT_USERS[0].name, 'Abu Bakkar');
  assert.equal(DEFAULT_USERS[0].email, 'abu@speednet');
  assert.equal(DEFAULT_USERS[0].department, 'IT');
  assert.equal(DEFAULT_USERS[0].roleId, 'role-super-admin');
  assert.equal(DEFAULT_USERS[0].active, true);

  // Restores admin when missing
  const restored = ensureFixedAdminUser([DEFAULT_USERS[1]]);
  assert.equal(restored[0].email, FIXED_ADMIN_ACCOUNT.email);
  assert.equal(restored[0].name, 'Abu Bakkar');
  assert.equal(restored[0].department, 'IT');
  assert.equal(restored[0].roleId, 'role-super-admin');
  assert.equal(restored[0].active, true);

  // Locks tampered fields while preserving passwordHash
  const repaired = ensureFixedAdminUser([
    {
      id: 'usr-1',
      name: 'Other Name',
      email: 'other@example.com',
      department: 'Sales',
      roleId: 'role-call-agent',
      active: false,
      passwordHash: 'scrypt:kept-hash',
    },
  ]);
  assert.equal(repaired.length, 1);
  assert.equal(repaired[0].name, 'Abu Bakkar');
  assert.equal(repaired[0].email, 'abu@speednet');
  assert.equal(repaired[0].department, 'IT');
  assert.equal(repaired[0].roleId, 'role-super-admin');
  assert.equal(repaired[0].active, true);
  assert.equal(repaired[0].passwordHash, 'scrypt:kept-hash');

  // Code.gs ensures fixed admin row on setup, initSheets, sync, upsert, and fetchAll
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('const FIXED_ADMIN_USER'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("name: 'Abu Bakkar'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("email: 'abu@speednet'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("department: 'IT'"));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('function ensureFixedAdminRow_(ss)'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('ensureFixedAdminRow_(ss);'));
});

test('Code.gs bulkSync protects Roles/Users from empty overwrites, formats Roles text, flushes writes, and syncDirtyTabsToSheet is exported', async () => {
  const { GOOGLE_APPS_SCRIPT_CODE, syncDirtyTabsToSheet } = await import(
    '../services/appsScriptApi'
  );

  assert.equal(typeof syncDirtyTabsToSheet, 'function');
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('function flushSheetChanges_()'));
  assert.ok(
    GOOGLE_APPS_SCRIPT_CODE.includes(
      'formatTextColumnsInSheet_(sheet, 2, matrix.length, [1, 2, 4])'
    )
  );
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('if (rolesList.length) {'));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes('syncedParts.push('));
  assert.ok(GOOGLE_APPS_SCRIPT_CODE.includes("'Synced: ' + syncedParts.join(', ') + '.'"));
});







