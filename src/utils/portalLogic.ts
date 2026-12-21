import * as XLSX from 'xlsx';
import {
  CallLogEntry,
  MONTHS,
  MonthKey,
  MonthLockSetting,
  OfficeSequenceRule,
  PHONE_CALL_EXPORT_HEADERS,
  PHONE_CALL_SHEET_HEADERS,
  PRODUCT_COLLECTION_HEADERS,
  PermissionKey,
  PhoneCallRecord,
  PhoneCallStatus,
  ProductCollectionRecord,
  RoleDefinition,
  TaskItem,
  UserAccount,
} from '../types/portal';

export interface BreakdownItem {
  name: string;
  count: number;
  percentage: number;
}

export interface MonthlyPendingItem {
  month: MonthKey;
  total: number;
  onuPending: number;
  fiberPending: number;
  completed: number;
}

export interface DashboardMetrics {
  totalRecords: number;
  onuOpenPending: number;
  fiberOpenPending: number;
  tjPending: number;
  adapterPending: number;
  topLeftPackages: BreakdownItem[];
  leavingReasons: BreakdownItem[];
  monthlyPending: MonthlyPendingItem[];
  phoneCallSummary: {
    total: number;
    expired: number;
    lock: number;
    calledCount: number;
    uncalledCount: number;
  };
}

export interface ParsedPhoneCallUpload {
  headerRowNumber: number; // 1-based Excel row number (e.g. 2)
  matchedHeaders: string[];
  unmatchedSheetHeaders: string[];
  imported: PhoneCallRecord[];
  skippedDuplicates: number;
  duplicateUsernames: string[];
  missingFromUpload: PhoneCallRecord[];
  totalDataRows: number;
}

export interface ActivePortalAlerts {
  dueFollowUps: PhoneCallRecord[];
  noResponseRecalls: PhoneCallRecord[];
  turnOffReconnects: ProductCollectionRecord[];
  totalCount: number;
}

export interface MonthLockEvaluation {
  locked: boolean;
  mode: MonthLockSetting['mode'];
  windowLabel: string;
  reason: string;
  assignedControllerUserId?: string;
  assignedControllerName?: string;
}

export interface RecordControlEvaluation {
  allowed: boolean;
  isAssignedOverride: boolean;
  lockInfo: MonthLockEvaluation;
  reason: string;
}

export interface AgentMonthlyCallStat {
  agentName: string;
  totalCalls: number;
  uniqueCustomers: number;
  expiredCalls: number;
  lockCalls: number;
  doneToTaskCount: number;
  topReason: string;
  lastCallAt: string;
  logs: CallLogEntry[];
}

export interface MonthlyCallReportResult {
  totalCalls: number;
  activeAgents: number;
  uniqueCustomers: number;
  doneToTaskCount: number;
  agentStats: AgentMonthlyCallStat[];
  filteredLogs: CallLogEntry[];
}

const COMPLETED_STATUSES = new Set([
  'collected',
  'opened',
  'open',
  'done',
  'completed',
  'returned',
  'n/a',
  'na',
  'not applicable',
  'none',
]);

/**
 * Determines whether ONU or Fiber opening/collection is still pending.
 */
export function isEquipmentPending(status: string | undefined | null): boolean {
  const normalized = (status ?? '').trim().toLowerCase();
  if (!normalized) return true;
  if (
    normalized === 'pending' ||
    normalized === 'due' ||
    normalized === 'not collected' ||
    normalized === 'no'
  ) {
    return true;
  }
  return !COMPLETED_STATUSES.has(normalized);
}

export function computeDashboardMetrics(
  products: ProductCollectionRecord[],
  phoneCalls: PhoneCallRecord[]
): DashboardMetrics {
  let onuOpenPending = 0;
  let fiberOpenPending = 0;
  let tjPending = 0;
  let adapterPending = 0;

  const packageCounts = new Map<string, number>();
  const reasonCounts = new Map<string, number>();
  const monthMap = new Map<MonthKey, MonthlyPendingItem>();

  for (const month of MONTHS) {
    monthMap.set(month, {
      month,
      total: 0,
      onuPending: 0,
      fiberPending: 0,
      completed: 0,
    });
  }

  for (const record of products) {
    const onuPending = isEquipmentPending(record.onu);
    const fiberPending = isEquipmentPending(record.fiber);
    const tjIsPending = isEquipmentPending(record.tj);
    const adapterIsPending = isEquipmentPending(record.adapter);

    if (onuPending) onuOpenPending += 1;
    if (fiberPending) fiberOpenPending += 1;
    if (tjIsPending) tjPending += 1;
    if (adapterIsPending) adapterPending += 1;

    const planKey = record.plan.trim() || 'Unspecified';
    packageCounts.set(planKey, (packageCounts.get(planKey) ?? 0) + 1);

    const reasonKey = record.reasonForLeaving.trim() || 'Unspecified';
    reasonCounts.set(reasonKey, (reasonCounts.get(reasonKey) ?? 0) + 1);

    const monthBucket = monthMap.get(record.month);
    if (monthBucket) {
      monthBucket.total += 1;
      if (onuPending) monthBucket.onuPending += 1;
      if (fiberPending) monthBucket.fiberPending += 1;
      if (!onuPending && !fiberPending) monthBucket.completed += 1;
    }
  }

  const total = products.length;
  const toSortedBreakdown = (map: Map<string, number>): BreakdownItem[] =>
    Array.from(map.entries())
      .map(([name, count]) => ({
        name,
        count,
        percentage: total > 0 ? Math.round((count / total) * 1000) / 10 : 0,
      }))
      .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

  let expired = 0;
  let lock = 0;
  let calledCount = 0;

  for (const call of phoneCalls) {
    if (call.status === 'Expired') expired += 1;
    if (call.status === 'Lock') lock += 1;
    if (call.firstCallRemarks.trim() || call.secondCallRemarks.trim()) {
      calledCount += 1;
    }
  }

  return {
    totalRecords: total,
    onuOpenPending,
    fiberOpenPending,
    tjPending,
    adapterPending,
    topLeftPackages: toSortedBreakdown(packageCounts),
    leavingReasons: toSortedBreakdown(reasonCounts),
    monthlyPending: MONTHS.map((m) => monthMap.get(m)!),
    phoneCallSummary: {
      total: phoneCalls.length,
      expired,
      lock,
      calledCount,
      uncalledCount: phoneCalls.length - calledCount,
    },
  };
}

/**
 * Case-insensitive, whitespace-normalized duplicate username detection.
 */
export function findDuplicateUsername(
  records: PhoneCallRecord[],
  username: string,
  excludeId?: string
): PhoneCallRecord | null {
  const target = username.trim().toLowerCase();
  if (!target) return null;
  return (
    records.find(
      (r) => r.id !== excludeId && r.username.trim().toLowerCase() === target
    ) ?? null
  );
}

/**
 * Builds a clean single-line address from the 29-column Google Sheet address fields.
 */
export function composeCustomerAddress(record: Partial<PhoneCallRecord>): string {
  if (record.address && record.address.trim()) {
    return record.address.trim();
  }
  const parts = [
    record.flatLevel ? `Flat ${record.flatLevel}` : '',
    record.house ? `House ${record.house}` : '',
    record.road ? `Road ${record.road}` : '',
    record.area ?? '',
    record.thana ?? '',
    record.district ?? '',
  ]
    .map((p) => p.trim())
    .filter(Boolean);
  return parts.join(', ');
}

function normalizeHeaderKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

const PHONE_CALL_HEADER_ALIASES: Record<string, string> = {
  sn: 'sn',
  sl: 'sn',
  slno: 'sn',
  serial: 'sn',
  custid: 'custId',
  customerid: 'custId',
  cid: 'custId',
  username: 'username',
  userid: 'username',
  name: 'name',
  customername: 'name',
  package: 'packageName',
  plan: 'packageName',
  balance: 'balance',
  expdate: 'expDate',
  expirydate: 'expDate',
  expiredate: 'expDate',
  lastlogout: 'lastLogout',
  mobile: 'mobile',
  mobilenumber: 'mobile',
  phone: 'mobile',
  created: 'created',
  createdat: 'created',
  status: 'status',
  flatlevel: 'flatLevel',
  flat: 'flatLevel',
  level: 'flatLevel',
  house: 'house',
  road: 'road',
  area: 'area',
  ip: 'ip',
  ipaddress: 'ip',
  pop: 'pop',
  group: 'group',
  netbill: 'netBill',
  vlanbox: 'vlanBox',
  vlan: 'vlanBox',
  nid: 'nid',
  email: 'email',
  discount: 'discount',
  billcycle: 'billCycle',
  remarks: 'remarks',
  dob: 'dob',
  dateofbirth: 'dob',
  usedmonths: 'usedMonths',
  district: 'district',
  thana: 'thana',
  address: 'address',
  callby: 'callBy',
  '1stcallremarks': 'firstCallRemarks',
  firstcallremarks: 'firstCallRemarks',
  '2ndcallremarks': 'secondCallRemarks',
  secondcallremarks: 'secondCallRemarks',
  reason: 'reason',
};

const CANONICAL_FIELD_TO_HEADER_LABEL: Record<string, string> = {
  sn: 'SN',
  custId: 'Cust ID',
  username: 'Username',
  name: 'Name',
  packageName: 'Package',
  balance: 'Balance',
  expDate: 'Exp Date',
  lastLogout: 'Last Logout',
  mobile: 'Mobile',
  created: 'Created',
  status: 'Status',
  flatLevel: 'Flat/Level',
  house: 'House',
  road: 'Road',
  area: 'Area',
  ip: 'IP',
  pop: 'POP',
  group: 'Group',
  netBill: 'Net Bill',
  vlanBox: 'VLAN/Box',
  nid: 'NID',
  email: 'Email',
  discount: 'Discount',
  billCycle: 'Bill Cycle',
  remarks: 'Remarks',
  dob: 'DoB',
  usedMonths: 'Used Months',
  district: 'District',
  thana: 'Thana',
};

function parseNumericCell(value: unknown): number {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : 0;
  }
  const cleaned = String(value ?? '')
    .trim()
    .replace(/[,৳$€£\s]/g, '');
  if (!cleaned) return 0;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

function formatDateCell(value: unknown): string {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'number' && value > 20000 && value < 70000) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      const mm = String(parsed.m).padStart(2, '0');
      const dd = String(parsed.d).padStart(2, '0');
      if (parsed.H || parsed.M) {
        const hh = String(parsed.H).padStart(2, '0');
        const min = String(parsed.M).padStart(2, '0');
        return `${parsed.y}-${mm}-${dd} ${hh}:${min}`;
      }
      return `${parsed.y}-${mm}-${dd}`;
    }
  }
  return String(value).trim();
}

function scoreHeaderRow(row: unknown[]): number {
  if (!Array.isArray(row)) return 0;
  const seen = new Set<string>();
  for (const cell of row) {
    const key = PHONE_CALL_HEADER_ALIASES[normalizeHeaderKey(cell)];
    if (key) seen.add(key);
  }
  return seen.size;
}

/**
 * Parses an Exp Date string into a sortable UTC timestamp.
 * Handles YYYY-MM-DD, YYYY/MM/DD, DD/MM/YYYY, DD-MM-YYYY, and ISO strings.
 */
export function parseExpDateToTimestamp(expDate: string | undefined | null): number {
  const raw = (expDate ?? '').trim();
  if (!raw) return Number.MAX_SAFE_INTEGER;

  // YYYY-MM-DD or YYYY/MM/DD (optional time suffix)
  const isoMatch = raw.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]) - 1;
    const d = Number(isoMatch[3]);
    return Date.UTC(y, m, d);
  }

  // DD-MM-YYYY or DD/MM/YYYY
  const dmyMatch = raw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]) - 1;
    const y = Number(dmyMatch[3]);
    return Date.UTC(y, m, d);
  }

  const parsed = Date.parse(raw);
  return Number.isNaN(parsed) ? Number.MAX_SAFE_INTEGER : parsed;
}

/**
 * Sorts Phone Call records chronologically by Exp Date (1 -> 2 -> 3 ... serial), tie-breaking by SN.
 */
export function sortPhoneCallsByExpDate(
  records: PhoneCallRecord[]
): PhoneCallRecord[] {
  return [...records].sort((a, b) => {
    const diff = parseExpDateToTimestamp(a.expDate) - parseExpDateToTimestamp(b.expDate);
    if (diff !== 0) return diff;
    return a.sn - b.sn;
  });
}

/**
 * Derives the MonthKey for a Phone Call record from its explicit month or Exp Date.
 */
export function getPhoneCallMonth(
  record: Pick<PhoneCallRecord, 'month' | 'expDate'>,
  fallbackDate: Date = new Date()
): MonthKey {
  if (record.month && MONTHS.includes(record.month)) {
    return record.month;
  }
  const ts = parseExpDateToTimestamp(record.expDate);
  if (ts !== Number.MAX_SAFE_INTEGER) {
    return MONTHS[new Date(ts).getUTCMonth()];
  }
  return MONTHS[fallbackDate.getMonth()];
}

export function isNoResponseReason(reason: string | undefined | null): boolean {
  const norm = (reason ?? '').trim().toLowerCase();
  return norm === 'no response' || norm.includes('no response');
}

export function isFollowUpReason(reason: string | undefined | null): boolean {
  const norm = (reason ?? '').trim().toLowerCase();
  return norm.includes('follow up') || norm.includes('follow-up');
}

export function isTurnOffReason(reason: string | undefined | null): boolean {
  const norm = (reason ?? '').trim().toLowerCase();
  return norm.includes('turn off') || norm.includes('turn-off');
}

function getLocalTodayIso(referenceDate: Date = new Date()): string {
  const y = referenceDate.getFullYear();
  const m = String(referenceDate.getMonth() + 1).padStart(2, '0');
  const d = String(referenceDate.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Parses a Phone Call billing sheet (.xlsx / .csv) with Row-2 header priority:
 * - Row 1 skipped (blank / sheet title), Row 2 contains the 29 billing headers,
 * - Row 3+ contains subscriber records.
 * - Blocks duplicate usernames (never overwrites existing records).
 * - Reconciles existing active/previous Expired/Lock subscribers against the uploaded usernames
 *   and flags `missingFromUpload` ("not updated / may have become active — check billing software").
 */
export function parsePhoneCallUploadSheet(
  workbook: XLSX.WorkBook,
  existingRecords: PhoneCallRecord[],
  forcedHeaderRowIndex?: number
): ParsedPhoneCallUpload {
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const decodedRef = sheet?.['!ref']
    ? XLSX.utils.decode_range(sheet['!ref'])
    : null;
  // Always anchor range start at Excel Row 1 (r: 0) even when Row 1 is completely blank
  const fullRange = decodedRef
    ? {
        s: { r: 0, c: decodedRef.s.c },
        e: { r: decodedRef.e.r, c: decodedRef.e.c },
      }
    : undefined;
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    blankrows: true,
    range: fullRange,
  });

  // Prioritize Row 2 (index 1) if it has >= 3 recognized columns unless explicitly overridden
  let headerIndex = 1;
  if (typeof forcedHeaderRowIndex === 'number' && forcedHeaderRowIndex >= 0) {
    headerIndex = forcedHeaderRowIndex;
  } else {
    const row2Score = scoreHeaderRow(matrix[1] ?? []);
    if (row2Score >= 3) {
      headerIndex = 1;
    } else {
      let bestIndex = 0;
      let bestScore = -1;
      const scanLimit = Math.min(matrix.length, 6);
      for (let i = 0; i < scanLimit; i += 1) {
        const score = scoreHeaderRow(matrix[i] ?? []);
        if (score > bestScore) {
          bestScore = score;
          bestIndex = i;
        }
      }
      headerIndex = bestScore >= 2 ? bestIndex : 1;
    }
  }

  const headerRow = matrix[headerIndex] ?? [];
  const colIndexToField = new Map<number, string>();
  const matchedHeadersSet = new Set<string>();
  const unmatchedSheetHeaders: string[] = [];

  headerRow.forEach((rawHeader, idx) => {
    const label = String(rawHeader ?? '').trim();
    if (!label) return;
    const field = PHONE_CALL_HEADER_ALIASES[normalizeHeaderKey(label)];
    if (field) {
      colIndexToField.set(idx, field);
      matchedHeadersSet.add(CANONICAL_FIELD_TO_HEADER_LABEL[field] ?? label);
    } else {
      unmatchedSheetHeaders.push(label);
    }
  });

  const existingLower = new Set(
    existingRecords.map((r) => r.username.trim().toLowerCase())
  );
  const uploadedUsernamesLower = new Set<string>();
  const imported: PhoneCallRecord[] = [];
  const duplicateUsernames: string[] = [];
  let skippedDuplicates = 0;
  let totalDataRows = 0;
  let nextSn = getNextSerialNumber(existingRecords);
  const baseTs = Date.now();

  for (let rowIdx = headerIndex + 1; rowIdx < matrix.length; rowIdx += 1) {
    const rawRow = matrix[rowIdx];
    if (!Array.isArray(rawRow)) continue;

    const mapped: Record<string, unknown> = {};
    let hasAnyValue = false;
    colIndexToField.forEach((field, colIdx) => {
      const val = rawRow[colIdx];
      if (val !== '' && val !== null && val !== undefined) {
        hasAnyValue = true;
      }
      mapped[field] = val ?? '';
    });

    if (!hasAnyValue) continue;
    totalDataRows += 1;

    const rawUsername = String(mapped.username ?? '').trim();
    const rawName = String(mapped.name ?? '').trim();
    const effectiveUsername = rawUsername || String(mapped.custId ?? '').trim();
    if (!effectiveUsername) continue;

    const lowerUser = effectiveUsername.toLowerCase();
    uploadedUsernamesLower.add(lowerUser);

    if (existingLower.has(lowerUser)) {
      skippedDuplicates += 1;
      duplicateUsernames.push(effectiveUsername);
      continue;
    }
    existingLower.add(lowerUser);

    const rawStatus = String(mapped.status ?? '').trim().toLowerCase();
    const status: PhoneCallStatus = rawStatus.includes('lock') ? 'Lock' : 'Expired';

    const flatLevel = String(mapped.flatLevel ?? '').trim();
    const house = String(mapped.house ?? '').trim();
    const road = String(mapped.road ?? '').trim();
    const area = String(mapped.area ?? '').trim();
    const district = String(mapped.district ?? '').trim();
    const thana = String(mapped.thana ?? '').trim();
    const expDate = formatDateCell(mapped.expDate);

    const parsedSn = parseNumericCell(mapped.sn);

    imported.push({
      id: `call-imp-${baseTs}-${nextSn}`,
      sn: parsedSn > 0 ? parsedSn : nextSn,
      custId: String(mapped.custId ?? '').trim() || `CID-${nextSn}`,
      username: effectiveUsername,
      name: rawName || effectiveUsername,
      packageName: String(mapped.packageName ?? '').trim(),
      balance: parseNumericCell(mapped.balance),
      expDate,
      month: getPhoneCallMonth({ expDate }),
      lastLogout: formatDateCell(mapped.lastLogout),
      mobile: String(mapped.mobile ?? '').trim(),
      created: formatDateCell(mapped.created),
      status,
      flatLevel,
      house,
      road,
      area,
      ip: String(mapped.ip ?? '').trim(),
      pop: String(mapped.pop ?? '').trim(),
      group: String(mapped.group ?? '').trim(),
      netBill: parseNumericCell(mapped.netBill),
      vlanBox: String(mapped.vlanBox ?? '').trim(),
      nid: String(mapped.nid ?? '').trim(),
      email: String(mapped.email ?? '').trim(),
      discount: parseNumericCell(mapped.discount),
      billCycle: String(mapped.billCycle ?? '').trim(),
      remarks: String(mapped.remarks ?? '').trim(),
      dob: formatDateCell(mapped.dob),
      usedMonths: parseNumericCell(mapped.usedMonths),
      district,
      thana,
      address: composeCustomerAddress({
        address: String(mapped.address ?? '').trim(),
        flatLevel,
        house,
        road,
        area,
        thana,
        district,
      }),
      callBy: String(mapped.callBy ?? '').trim(),
      firstCallRemarks: String(mapped.firstCallRemarks ?? '').trim(),
      secondCallRemarks: String(mapped.secondCallRemarks ?? '').trim(),
      reason: String(mapped.reason ?? '').trim(),
    });
    nextSn += 1;
  }

  // Flag existing active (non-archived, non-marked-active) subscribers that did NOT appear in this upload
  const missingFromUpload =
    totalDataRows > 0
      ? existingRecords.filter(
          (rec) =>
            !rec.archivedFromQueue &&
            !rec.markedActiveOutside &&
            !uploadedUsernamesLower.has(rec.username.trim().toLowerCase())
        )
      : [];

  return {
    headerRowNumber: headerIndex + 1,
    matchedHeaders: Array.from(matchedHeadersSet),
    unmatchedSheetHeaders,
    imported,
    skippedDuplicates,
    duplicateUsernames,
    missingFromUpload,
    totalDataRows,
  };
}

/**
 * Generates an Excel upload template with Row 1 blank, Row 2 exact 29 headers, and Row 3 sample data.
 */
export function createPhoneCallUploadTemplateWorkbook(): XLSX.WorkBook {
  const rows: (string | number)[][] = [
    [], // Row 1 blank (header sits on Row 2)
    [...PHONE_CALL_SHEET_HEADERS],
    [
      1,
      'CID-10999',
      'net_sample01',
      'Sample Subscriber',
      '20 Mbps Bronze',
      -850,
      '2026-12-15',
      '2026-12-15 23:10',
      '01711-000999',
      '2025-01-10',
      'Expired',
      '4B',
      '12',
      '5',
      'Uttara Sector 7',
      '103.112.45.99',
      'POP-Uttara-01',
      'Residential',
      850,
      'VLAN-204 / Box-10',
      '1994269011122',
      'sample@example.com',
      0,
      '15th Monthly',
      'Billing dump sample row',
      '1994-06-12',
      23,
      'Dhaka',
      'Uttara West',
    ],
  ];
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet['!cols'] = PHONE_CALL_SHEET_HEADERS.map((h) => ({
    wch: Math.max(12, h.length + 4),
  }));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Billing Upload');
  return workbook;
}

/**
 * Stage 1 -> Stage 2: Converts a Done Phone Call record into a Task List item,
 * preserving its branch office assignment from Cust ID sequence rules.
 */
export function buildTaskFromPhoneCall(
  record: PhoneCallRecord,
  actorName: string,
  officeRules: OfficeSequenceRule[] = []
): TaskItem {
  const nowIso = new Date().toISOString();
  const remarksCombined = [record.firstCallRemarks, record.secondCallRemarks]
    .map((s) => s.trim())
    .filter(Boolean)
    .join(' | ');
  const resolvedOffice = resolveOfficeByCustId(record.custId, officeRules);

  return {
    id: `task-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    phoneCallId: record.id,
    sn: record.sn,
    custId: record.custId,
    username: record.username,
    name: record.name,
    mobile: record.mobile,
    address: composeCustomerAddress(record) || 'Address not specified',
    packagePlan: record.packageName || 'Unspecified',
    officeId: resolvedOffice?.id,
    officeName: resolvedOffice?.officeName,
    callStatus: record.status,
    callReason: record.reason || 'Follow-up Done',
    callRemarks: remarksCombined || record.remarks || '',
    callBy: record.callBy || actorName,
    calledAt: record.lastCalledAt || nowIso,
    createdAt: nowIso,
    status: 'pending_assignment',
  };
}

/**
 * Stage 2 -> Stage 3: Converts an Assigned Task into a Product Collection record.
 * Auto-fills columns up to `Plan` (S/L No, User Name, User ID, User Address, Mobile Number, Plan)
 * and carries the branch office cleanly into Product Collection; leaves post-Plan fields ready for entry.
 */
export function buildProductRecordFromTask(
  task: TaskItem,
  targetMonth: MonthKey,
  assignedUser: UserAccount,
  inputBy: string,
  existingMonthRecords: ProductCollectionRecord[],
  officeRules: OfficeSequenceRule[] = []
): ProductCollectionRecord {
  const nextSl = getNextSerialNumber(existingMonthRecords);
  const resolvedOffice =
    (task.officeId
      ? officeRules.find((o) => o.id === task.officeId)
      : null) ??
    resolveOfficeByCustId(task.custId, officeRules) ??
    (assignedUser.assignedOfficeId
      ? officeRules.find((o) => o.id === assignedUser.assignedOfficeId)
      : null);

  return {
    id: `pc-${targetMonth.toLowerCase()}-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
    month: targetMonth,
    slNo: nextSl,
    // Auto-entered up to Plan:
    userName: task.name,
    userId: task.username,
    userAddress: task.address,
    mobileNumber: task.mobile,
    plan: task.packagePlan,
    // Remaining fields after Plan left blank / Pending for assigned user entry:
    reasonForLeaving: '',
    lineCategory: '',
    endDate: '',
    openingDate: '',
    onuSerialNo: '',
    onu: 'Pending',
    fiber: 'Pending',
    tj: 'Pending',
    adapter: 'Pending',
    remarks: '',
    inputBy,
    openBy: assignedUser.name,
    updatedAt: new Date().toISOString(),
    taskId: task.id,
    assignedUserId: assignedUser.id,
    assignedUserName: assignedUser.name,
    fromTaskAutoFilled: true,
    officeId: task.officeId ?? resolvedOffice?.id,
    officeName: task.officeName ?? resolvedOffice?.officeName,
  };
}

export function getMonthKeyFromDate(isoOrDate?: string, fallbackDate: Date = new Date()): MonthKey {
  if (isoOrDate) {
    const parsed = new Date(isoOrDate);
    if (!Number.isNaN(parsed.getTime())) {
      return MONTHS[parsed.getMonth()];
    }
  }
  return MONTHS[fallbackDate.getMonth()];
}

export function getDaysInMonth(month: MonthKey, year: number = new Date().getFullYear()): number {
  const idx = MONTHS.indexOf(month);
  return new Date(year, idx + 1, 0).getDate();
}

export function createDefaultMonthLocks(): Record<MonthKey, MonthLockSetting> {
  const map = {} as Record<MonthKey, MonthLockSetting>;
  for (const m of MONTHS) {
    map[m] = {
      month: m,
      mode: 'auto',
    };
  }
  return map;
}

/**
 * Evaluates 1–31 monthly sheet lock logic:
 * - In 'auto' mode: each month is open only during its active 1–31 calendar window (current month).
 *   Past months (closed after day 28–31) are automatically locked.
 * - In 'locked' mode: always locked (only assigned row user / assigned controller can edit).
 * - In 'unlocked' mode: open for regular permitted editing.
 */
export function isMonthSheetLocked(
  month: MonthKey,
  lockSettings: Record<MonthKey, MonthLockSetting>,
  referenceDate: Date = new Date()
): MonthLockEvaluation {
  const setting = lockSettings[month] ?? { month, mode: 'auto' as const };
  const year = referenceDate.getFullYear();
  const lastDay = getDaysInMonth(month, year);
  const windowLabel = `${month} 1 – ${month} ${lastDay}, ${year}`;
  const currentMonthIdx = referenceDate.getMonth();
  const targetMonthIdx = MONTHS.indexOf(month);

  if (setting.mode === 'locked') {
    return {
      locked: true,
      mode: 'locked',
      windowLabel,
      reason: `Manually locked (${windowLabel})`,
      assignedControllerUserId: setting.assignedControllerUserId,
      assignedControllerName: setting.assignedControllerName,
    };
  }

  if (setting.mode === 'unlocked') {
    return {
      locked: false,
      mode: 'unlocked',
      windowLabel,
      reason: `Unlocked override active (${windowLabel})`,
      assignedControllerUserId: setting.assignedControllerUserId,
      assignedControllerName: setting.assignedControllerName,
    };
  }

  // Auto 1-31 rule
  if (targetMonthIdx === currentMonthIdx) {
    return {
      locked: false,
      mode: 'auto',
      windowLabel,
      reason: `Open inside active 1–${lastDay} month window`,
      assignedControllerUserId: setting.assignedControllerUserId,
      assignedControllerName: setting.assignedControllerName,
    };
  }

  if (targetMonthIdx < currentMonthIdx) {
    return {
      locked: true,
      mode: 'auto',
      windowLabel,
      reason: `Closed & locked after ${month} 1–${lastDay} window`,
      assignedControllerUserId: setting.assignedControllerUserId,
      assignedControllerName: setting.assignedControllerName,
    };
  }

  return {
    locked: true,
    mode: 'auto',
    windowLabel,
    reason: `Locked until ${month} 1–${lastDay} window opens`,
    assignedControllerUserId: setting.assignedControllerUserId,
    assignedControllerName: setting.assignedControllerName,
  };
}

/**
 * Determines whether the active user can modify a specific Product Collection record:
 * - When the month sheet is OPEN: regular role/user permissions apply.
 * - When the month sheet is LOCKED (1–31 closed): ONLY the user assigned to that row
 *   (`assignedUserId` / `openBy`) or the assigned Month Controller can edit it.
 */
export function canUserControlProductRecord(
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  record: ProductCollectionRecord,
  lockSettings: Record<MonthKey, MonthLockSetting>,
  referenceDate: Date = new Date()
): RecordControlEvaluation {
  const lockInfo = isMonthSheetLocked(record.month, lockSettings, referenceDate);
  if (!user || !user.active) {
    return {
      allowed: false,
      isAssignedOverride: false,
      lockInfo,
      reason: 'Inactive user account.',
    };
  }

  const hasEditOrUpdatePerm =
    hasPermission(user, roles, 'edit_product') ||
    hasPermission(user, roles, 'update_open_by');

  if (!lockInfo.locked) {
    return {
      allowed: hasEditOrUpdatePerm,
      isAssignedOverride: false,
      lockInfo,
      reason: hasEditOrUpdatePerm
        ? `${record.month} sheet is open.`
        : 'Your account does not have edit permission.',
    };
  }

  // Month is LOCKED: check assigned user on the record OR assigned Month Controller
  const isRowAssignee =
    (record.assignedUserId && record.assignedUserId === user.id) ||
    (record.assignedUserName &&
      record.assignedUserName.trim().toLowerCase() === user.name.trim().toLowerCase()) ||
    (record.openBy &&
      record.openBy.trim().toLowerCase() === user.name.trim().toLowerCase());

  const isMonthController =
    Boolean(lockInfo.assignedControllerUserId) &&
    lockInfo.assignedControllerUserId === user.id;

  if (isRowAssignee) {
    return {
      allowed: true,
      isAssignedOverride: true,
      lockInfo,
      reason: `Assigned user control active for ${user.name} on locked ${record.month} sheet.`,
    };
  }

  if (isMonthController) {
    return {
      allowed: true,
      isAssignedOverride: true,
      lockInfo,
      reason: `Assigned Month Controller access for ${record.month} sheet.`,
    };
  }

  const assigneeLabel = record.assignedUserName || record.openBy || 'assigned user';
  return {
    allowed: false,
    isAssignedOverride: false,
    lockInfo,
    reason: `${record.month} sheet is locked (${lockInfo.windowLabel}). Only ${assigneeLabel}${
      lockInfo.assignedControllerName ? ` or controller ${lockInfo.assignedControllerName}` : ''
    } can control this row.`,
  };
}

/**
 * Computes monthly per-agent call report ("ke kon user koto gulo call korse").
 */
export function computeMonthlyCallReport(
  callLogs: CallLogEntry[],
  selectedMonth: MonthKey | 'All',
  phoneCalls: PhoneCallRecord[]
): MonthlyCallReportResult {
  const filteredLogs = callLogs
    .filter((log) => (selectedMonth === 'All' ? true : log.month === selectedMonth))
    .sort((a, b) => new Date(b.calledAt).getTime() - new Date(a.calledAt).getTime());

  const doneCallIds = new Set(
    phoneCalls.filter((c) => c.doneForTask).map((c) => c.id)
  );

  const agentMap = new Map<
    string,
    {
      logs: CallLogEntry[];
      customers: Set<string>;
      expiredCalls: number;
      lockCalls: number;
      doneCalls: Set<string>;
      reasons: Map<string, number>;
      lastCallAt: string;
    }
  >();

  const allCustomers = new Set<string>();
  const allDoneCallIds = new Set<string>();

  for (const log of filteredLogs) {
    const agent = log.callBy.trim() || 'Unassigned';
    allCustomers.add(log.username.toLowerCase());
    if (doneCallIds.has(log.phoneCallId)) {
      allDoneCallIds.add(log.phoneCallId);
    }

    if (!agentMap.has(agent)) {
      agentMap.set(agent, {
        logs: [],
        customers: new Set(),
        expiredCalls: 0,
        lockCalls: 0,
        doneCalls: new Set(),
        reasons: new Map(),
        lastCallAt: log.calledAt,
      });
    }
    const bucket = agentMap.get(agent)!;
    bucket.logs.push(log);
    bucket.customers.add(log.username.toLowerCase());
    if (log.status === 'Expired') bucket.expiredCalls += 1;
    if (log.status === 'Lock') bucket.lockCalls += 1;
    if (doneCallIds.has(log.phoneCallId)) {
      bucket.doneCalls.add(log.phoneCallId);
    }
    const reasonKey = log.reason.trim() || 'Unspecified';
    bucket.reasons.set(reasonKey, (bucket.reasons.get(reasonKey) ?? 0) + 1);
    if (new Date(log.calledAt).getTime() > new Date(bucket.lastCallAt).getTime()) {
      bucket.lastCallAt = log.calledAt;
    }
  }

  const agentStats: AgentMonthlyCallStat[] = Array.from(agentMap.entries())
    .map(([agentName, bucket]) => {
      let topReason = '—';
      let topCount = 0;
      bucket.reasons.forEach((count, reason) => {
        if (count > topCount) {
          topCount = count;
          topReason = reason;
        }
      });

      return {
        agentName,
        totalCalls: bucket.logs.length,
        uniqueCustomers: bucket.customers.size,
        expiredCalls: bucket.expiredCalls,
        lockCalls: bucket.lockCalls,
        doneToTaskCount: bucket.doneCalls.size,
        topReason,
        lastCallAt: bucket.lastCallAt,
        logs: bucket.logs,
      };
    })
    .sort((a, b) => b.totalCalls - a.totalCalls || a.agentName.localeCompare(b.agentName));

  return {
    totalCalls: filteredLogs.length,
    activeAgents: agentStats.length,
    uniqueCustomers: allCustomers.size,
    doneToTaskCount: allDoneCallIds.size,
    agentStats,
    filteredLogs,
  };
}

export function createMonthlyCallReportWorkbook(
  report: MonthlyCallReportResult,
  selectedMonth: MonthKey | 'All'
): XLSX.WorkBook {
  const summaryRows: (string | number)[][] = [
    [
      'Agent Name',
      'Total Calls',
      'Unique Subscribers',
      'Expired Calls',
      'Lock Calls',
      'Sent to Task (Done)',
      'Top Call Reason',
      'Last Call Date',
    ],
    ...report.agentStats.map((a) => [
      sanitizeExcelCell(a.agentName),
      a.totalCalls,
      a.uniqueCustomers,
      a.expiredCalls,
      a.lockCalls,
      a.doneToTaskCount,
      sanitizeExcelCell(a.topReason),
      sanitizeExcelCell(a.lastCallAt),
    ]),
  ];

  const detailRows: (string | number)[][] = [
    [
      'Call Date',
      'Month',
      'Call By',
      'Username',
      'Customer Name',
      'Mobile',
      'Status',
      'Reason',
      '1st Call Remarks',
      '2nd Call Remarks',
    ],
    ...report.filteredLogs.map((l) => [
      sanitizeExcelCell(l.calledAt),
      l.month,
      sanitizeExcelCell(l.callBy),
      sanitizeExcelCell(l.username),
      sanitizeExcelCell(l.customerName),
      sanitizeExcelCell(l.mobile),
      l.status,
      sanitizeExcelCell(l.reason),
      sanitizeExcelCell(l.firstCallRemarks),
      sanitizeExcelCell(l.secondCallRemarks),
    ]),
  ];

  const wb = XLSX.utils.book_new();
  const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
  wsSummary['!cols'] = [
    { wch: 22 },
    { wch: 13 },
    { wch: 18 },
    { wch: 14 },
    { wch: 12 },
    { wch: 18 },
    { wch: 22 },
    { wch: 24 },
  ];
  const wsDetail = XLSX.utils.aoa_to_sheet(detailRows);
  wsDetail['!cols'] = [
    { wch: 24 },
    { wch: 8 },
    { wch: 20 },
    { wch: 18 },
    { wch: 22 },
    { wch: 16 },
    { wch: 10 },
    { wch: 22 },
    { wch: 28 },
    { wch: 28 },
  ];
  XLSX.utils.book_append_sheet(
    wb,
    wsSummary,
    `Agent Summary (${selectedMonth})`
  );
  XLSX.utils.book_append_sheet(wb, wsDetail, `Call Logs (${selectedMonth})`);
  return wb;
}

function sanitizeExcelCell(value: string | number): string | number {
  if (typeof value === 'number') return value;
  const trimmed = value ?? '';
  if (/^[=+@]/.test(trimmed)) {
    return `'${trimmed}`;
  }
  return trimmed;
}

/**
 * Extracts the numeric sequence value from a Cust ID (e.g., "01" -> 1, "5240" -> 5240, "CID-5440" -> 5440).
 */
export function extractCustIdNumber(
  custId: string | number | undefined | null
): number | null {
  if (typeof custId === 'number') {
    return Number.isFinite(custId) ? Math.floor(custId) : null;
  }
  const digits = String(custId ?? '').replace(/[^0-9]/g, '');
  if (!digits) return null;
  const parsed = Number.parseInt(digits, 10);
  return Number.isFinite(parsed) ? parsed : null;
}

/**
 * Formats a numeric Cust ID range cleanly (e.g., 1..3999 -> "01 – 3999", 5000..5999 -> "5000 – 5999").
 */
export function formatCustIdRange(startCustId: number, endCustId: number): string {
  const startStr = startCustId < 10 ? String(startCustId).padStart(2, '0') : String(startCustId);
  return `${startStr} – ${endCustId}`;
}

/**
 * Resolves which Office owns a subscriber based on Cust ID sequence rules.
 */
export function resolveOfficeByCustId(
  custId: string | number | undefined | null,
  rules: OfficeSequenceRule[]
): OfficeSequenceRule | null {
  const num = extractCustIdNumber(custId);
  if (num === null) return null;
  return (
    rules.find((r) => num >= r.startCustId && num <= r.endCustId) ?? null
  );
}

/**
 * Checks whether a candidate [start, end] Cust ID range overlaps an existing office rule.
 */
export function findOverlappingOfficeRule(
  rules: OfficeSequenceRule[],
  startCustId: number,
  endCustId: number,
  excludeId?: string
): OfficeSequenceRule | null {
  return (
    rules.find(
      (r) =>
        r.id !== excludeId &&
        startCustId <= r.endCustId &&
        endCustId >= r.startCustId
    ) ?? null
  );
}

/**
 * Returns the office rules assigned to a specific user (via rule.assignedUserIds or user.assignedOfficeId).
 */
export function getUserAssignedOffices(
  user: UserAccount | undefined,
  rules: OfficeSequenceRule[]
): OfficeSequenceRule[] {
  if (!user) return [];
  return rules.filter(
    (rule) =>
      rule.assignedUserIds.includes(user.id) || user.assignedOfficeId === rule.id
  );
}

/**
 * Enforces strict office-level phone call visibility:
 * - Excludes calls removed/archived from the active queue when `activeOnly = true`.
 * - If a user is assigned to specific office(s), they ONLY see calls belonging to those office(s).
 * - If a user has NO specific office assignment and has admin permission (`manage_roles`), they see all offices.
 * - Otherwise (unassigned non-admin), they see no calls until assigned to an office.
 */
export function getVisiblePhoneCallsForUser(
  records: PhoneCallRecord[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  officeRules: OfficeSequenceRule[],
  activeOnly = true
): {
  isRestrictedToAssignedOffices: boolean;
  canViewAllOffices: boolean;
  allowedOffices: OfficeSequenceRule[];
  visibleRecords: PhoneCallRecord[];
} {
  const pool = activeOnly
    ? records.filter((r) => !r.archivedFromQueue && !r.markedActiveOutside)
    : records;

  if (!user || !user.active) {
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: [],
      visibleRecords: [],
    };
  }

  const assignedOffices = getUserAssignedOffices(user, officeRules);
  if (assignedOffices.length > 0) {
    const allowedIds = new Set(assignedOffices.map((o) => o.id));
    const visibleRecords = pool.filter((rec) => {
      const resolved = resolveOfficeByCustId(rec.custId, officeRules);
      return Boolean(resolved && allowedIds.has(resolved.id));
    });
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: assignedOffices,
      visibleRecords,
    };
  }

  const isAdminAllOffices = hasPermission(user, roles, 'manage_roles');
  if (isAdminAllOffices) {
    return {
      isRestrictedToAssignedOffices: false,
      canViewAllOffices: true,
      allowedOffices: officeRules,
      visibleRecords: pool,
    };
  }

  return {
    isRestrictedToAssignedOffices: true,
    canViewAllOffices: false,
    allowedOffices: [],
    visibleRecords: [],
  };
}

/**
 * Resolves a TaskItem's branch office from its explicit officeId/officeName or Cust ID.
 */
export function resolveTaskOffice(
  task: TaskItem,
  officeRules: OfficeSequenceRule[]
): OfficeSequenceRule | null {
  if (task.officeId) {
    const byId = officeRules.find((o) => o.id === task.officeId);
    if (byId) return byId;
  }
  if (task.officeName) {
    const byName = officeRules.find(
      (o) => o.officeName.toLowerCase() === task.officeName!.toLowerCase()
    );
    if (byName) return byName;
  }
  return resolveOfficeByCustId(task.custId, officeRules);
}

/**
 * Strict branch isolation for Stage 2 (Task List): branch employees only see their own branch's tasks.
 */
export function getVisibleTasksForUser(
  tasks: TaskItem[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  officeRules: OfficeSequenceRule[]
): {
  isRestrictedToAssignedOffices: boolean;
  canViewAllOffices: boolean;
  allowedOffices: OfficeSequenceRule[];
  visibleTasks: TaskItem[];
} {
  if (!user || !user.active) {
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: [],
      visibleTasks: [],
    };
  }

  const assignedOffices = getUserAssignedOffices(user, officeRules);
  if (assignedOffices.length > 0) {
    const allowedIds = new Set(assignedOffices.map((o) => o.id));
    const visibleTasks = tasks.filter((t) => {
      const office = resolveTaskOffice(t, officeRules);
      return Boolean(office && allowedIds.has(office.id));
    });
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: assignedOffices,
      visibleTasks,
    };
  }

  if (hasPermission(user, roles, 'manage_roles')) {
    return {
      isRestrictedToAssignedOffices: false,
      canViewAllOffices: true,
      allowedOffices: officeRules,
      visibleTasks: tasks,
    };
  }

  return {
    isRestrictedToAssignedOffices: true,
    canViewAllOffices: false,
    allowedOffices: [],
    visibleTasks: [],
  };
}

/**
 * Resolves a ProductCollectionRecord's branch office from its explicit officeId/officeName.
 */
export function resolveProductOffice(
  record: ProductCollectionRecord,
  officeRules: OfficeSequenceRule[]
): OfficeSequenceRule | null {
  if (record.officeId) {
    const byId = officeRules.find((o) => o.id === record.officeId);
    if (byId) return byId;
  }
  if (record.officeName) {
    const byName = officeRules.find(
      (o) => o.officeName.toLowerCase() === record.officeName!.toLowerCase()
    );
    if (byName) return byName;
  }
  return null;
}

/**
 * Strict branch isolation for Stage 3 (Product Collection):
 * Branch employees only see their own office's Product Collection rows (plus any row explicitly assigned to them).
 */
export function getVisibleProductsForUser(
  products: ProductCollectionRecord[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  officeRules: OfficeSequenceRule[]
): {
  isRestrictedToAssignedOffices: boolean;
  canViewAllOffices: boolean;
  allowedOffices: OfficeSequenceRule[];
  visibleProducts: ProductCollectionRecord[];
} {
  if (!user || !user.active) {
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: [],
      visibleProducts: [],
    };
  }

  const assignedOffices = getUserAssignedOffices(user, officeRules);
  if (assignedOffices.length > 0) {
    const allowedIds = new Set(assignedOffices.map((o) => o.id));
    const visibleProducts = products.filter((p) => {
      const office = resolveProductOffice(p, officeRules);
      if (office && allowedIds.has(office.id)) return true;
      if (p.assignedUserId && p.assignedUserId === user.id) return true;
      return false;
    });
    return {
      isRestrictedToAssignedOffices: true,
      canViewAllOffices: false,
      allowedOffices: assignedOffices,
      visibleProducts,
    };
  }

  if (hasPermission(user, roles, 'manage_roles')) {
    return {
      isRestrictedToAssignedOffices: false,
      canViewAllOffices: true,
      allowedOffices: officeRules,
      visibleProducts: products,
    };
  }

  return {
    isRestrictedToAssignedOffices: true,
    canViewAllOffices: false,
    allowedOffices: [],
    visibleProducts: [],
  };
}

/**
 * Computes persistent web alerts visible to the active user until acted upon:
 * 1. Due Follow-Up Calls (`Follow Up Call` + `followUpDate <= today` + `!followUpResolved`):
 *    Shown to the calling employee AND everyone in that branch office (plus Admin) until called again.
 * 2. No Response Call-Again alerts (`needsRecall === true`):
 *    Shown to the calling employee (and Admin) until they call again.
 * 3. Product Collection `Turn Off` Reconnection Reminders:
 *    Shown during the target reconnection month / on or after `reconnectCallDate` to that branch's team until marked called.
 */
export function computeActiveAlertsForUser(
  phoneCalls: PhoneCallRecord[],
  products: ProductCollectionRecord[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  officeRules: OfficeSequenceRule[],
  referenceDate: Date = new Date()
): ActivePortalAlerts {
  if (!user || !user.active) {
    return {
      dueFollowUps: [],
      noResponseRecalls: [],
      turnOffReconnects: [],
      totalCount: 0,
    };
  }

  const todayStr = getLocalTodayIso(referenceDate);
  const currentMonth = MONTHS[referenceDate.getMonth()];
  const isAdmin = hasPermission(user, roles, 'manage_roles') &&
    getUserAssignedOffices(user, officeRules).length === 0;
  const userOfficeIds = new Set(
    getUserAssignedOffices(user, officeRules).map((o) => o.id)
  );

  const activeCalls = phoneCalls.filter(
    (c) => !c.archivedFromQueue && !c.markedActiveOutside
  );

  const dueFollowUps = activeCalls.filter((call) => {
    if (!isFollowUpReason(call.reason) || !call.followUpDate || call.followUpResolved) {
      return false;
    }
    if (call.followUpDate > todayStr) return false;
    if (isAdmin) return true;
    const isCaller =
      call.callByUserId === user.id ||
      call.callBy.trim().toLowerCase() === user.name.trim().toLowerCase();
    const office = resolveOfficeByCustId(call.custId, officeRules);
    const isSameOffice = Boolean(office && userOfficeIds.has(office.id));
    return isCaller || isSameOffice;
  });

  const noResponseRecalls = activeCalls.filter((call) => {
    if (!call.needsRecall || !isNoResponseReason(call.reason)) return false;
    if (isAdmin) return true;
    return (
      call.callByUserId === user.id ||
      call.callBy.trim().toLowerCase() === user.name.trim().toLowerCase()
    );
  });

  const turnOffReconnects = products.filter((prod) => {
    if (!isTurnOffReason(prod.reasonForLeaving) || prod.reconnectCallCompleted) {
      return false;
    }
    const isDueByMonth = prod.reconnectMonth === currentMonth;
    const isDueByDate = Boolean(
      prod.reconnectCallDate && prod.reconnectCallDate <= todayStr
    );
    if (!isDueByMonth && !isDueByDate) return false;
    if (isAdmin) return true;
    const office = resolveProductOffice(prod, officeRules);
    const isSameOffice = Boolean(office && userOfficeIds.has(office.id));
    const isAssignee =
      prod.assignedUserId === user.id ||
      prod.openBy.trim().toLowerCase() === user.name.trim().toLowerCase();
    return isSameOffice || isAssignee;
  });

  return {
    dueFollowUps,
    noResponseRecalls,
    turnOffReconnects,
    totalCount:
      dueFollowUps.length + noResponseRecalls.length + turnOffReconnects.length,
  };
}

/**
 * Builds the Phone Call export 2D matrix:
 * - Row 1 (index 0): BLANK
 * - Row 2 (index 1): Headers
 * - Row 3+ (index 2+): Customer call records
 */
export function buildPhoneCallExcelRows(
  records: PhoneCallRecord[],
  officeRules: OfficeSequenceRule[] = []
): (string | number)[][] {
  const rows: (string | number)[][] = [];
  // 1st row blank as strictly requested
  rows.push([]);
  // 2nd row header
  rows.push([...PHONE_CALL_EXPORT_HEADERS]);
  // 3rd row onward data
  for (const r of records) {
    const office = resolveOfficeByCustId(r.custId, officeRules);
    rows.push([
      sanitizeExcelCell(r.callBy || ''),
      r.sn,
      sanitizeExcelCell(r.custId),
      sanitizeExcelCell(r.username),
      sanitizeExcelCell(r.name),
      sanitizeExcelCell(r.mobile),
      r.balance,
      sanitizeExcelCell(r.expDate),
      sanitizeExcelCell(composeCustomerAddress(r)),
      sanitizeExcelCell(r.status),
      sanitizeExcelCell(r.firstCallRemarks),
      sanitizeExcelCell(r.secondCallRemarks),
      sanitizeExcelCell(r.reason),
      sanitizeExcelCell(office?.officeName ?? 'Unassigned'),
    ]);
  }
  return rows;
}

export function createPhoneCallWorkbook(
  records: PhoneCallRecord[],
  officeRules: OfficeSequenceRule[] = []
): XLSX.WorkBook {
  const rows = buildPhoneCallExcelRows(records, officeRules);
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet['!cols'] = [
    { wch: 18 }, // Call By
    { wch: 7 },  // SN
    { wch: 13 }, // Cust ID
    { wch: 18 }, // Username
    { wch: 22 }, // Name
    { wch: 16 }, // Mobile
    { wch: 12 }, // Balance
    { wch: 14 }, // EXP Date
    { wch: 36 }, // Address
    { wch: 11 }, // Status
    { wch: 28 }, // 1st Call Remarks
    { wch: 28 }, // 2nd Call Remarks
    { wch: 22 }, // Reason
    { wch: 20 }, // Office
  ];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Phone Call Report');
  return workbook;
}

export function createProductCollectionWorkbook(
  sheetLabel: MonthKey | 'All',
  records: ProductCollectionRecord[]
): XLSX.WorkBook {
  const rows: (string | number)[][] = [[...PRODUCT_COLLECTION_HEADERS]];
  for (const r of records) {
    rows.push([
      r.slNo,
      sanitizeExcelCell(r.userName),
      sanitizeExcelCell(r.userId),
      sanitizeExcelCell(r.userAddress),
      sanitizeExcelCell(r.mobileNumber),
      sanitizeExcelCell(r.plan),
      sanitizeExcelCell(r.reasonForLeaving),
      sanitizeExcelCell(r.lineCategory),
      sanitizeExcelCell(r.endDate),
      sanitizeExcelCell(r.openingDate),
      sanitizeExcelCell(r.onuSerialNo),
      sanitizeExcelCell(r.onu),
      sanitizeExcelCell(r.fiber),
      sanitizeExcelCell(r.tj),
      sanitizeExcelCell(r.adapter),
      sanitizeExcelCell(r.remarks),
      sanitizeExcelCell(r.inputBy),
      sanitizeExcelCell(r.openBy),
    ]);
  }
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet['!cols'] = PRODUCT_COLLECTION_HEADERS.map((h) => ({
    wch: Math.max(14, h.length + 4),
  }));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    worksheet,
    sheetLabel === 'All' ? 'Jan-Dec Collection' : sheetLabel
  );
  return workbook;
}

export function hasPermission(
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  permission: PermissionKey
): boolean {
  if (!user || !user.active) return false;
  if (Array.isArray(user.customPermissions)) {
    return user.customPermissions.includes(permission);
  }
  const role = roles.find((r) => r.id === user.roleId);
  if (!role) return false;
  return role.permissions.includes(permission);
}

/**
 * Validates that a URL points strictly to Google Apps Script Web App deployment.
 */
export function isValidAppsScriptUrl(rawUrl: string): boolean {
  const trimmed = rawUrl.trim();
  if (!trimmed) return false;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol !== 'https:') return false;
    if (parsed.hostname === 'script.google.com') {
      return /^\/macros\/(s|u\/\d+\/s)\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(
        parsed.pathname
      );
    }
    return false;
  } catch {
    return false;
  }
}

export function getNextSerialNumber(
  items: { slNo?: number; sn?: number }[]
): number {
  let max = 0;
  for (const item of items) {
    const n = item.slNo ?? item.sn ?? 0;
    if (n > max) max = n;
  }
  return max + 1;
}
