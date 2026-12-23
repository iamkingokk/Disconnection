import * as XLSX from 'xlsx';
import {
  CallLogEntry,
  DuplicateResolutionPatch,
  MONTHS,
  MonthKey,
  MonthLockSetting,
  NavTab,
  OfficeSequenceRule,
  PHONE_CALL_EXPORT_HEADERS,
  PHONE_CALL_SHEET_HEADERS,
  PRODUCT_COLLECTION_HEADERS,
  PermissionKey,
  PhoneCallRecord,
  PhoneCallStatus,
  ProductCollectionRecord,
  ReasonDoneRule,
  RoleDefinition,
  TaskAssignmentMessage,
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
  skippedMissingUsername: number;
  skippedNonEligibleStatus: number;
  duplicateUsernames: string[];
  missingFromUpload: PhoneCallRecord[];
  totalDataRows: number;
}

export interface ProductDuplicateLookupResult {
  normalizedUsername: string;
  sameMonthMatch: ProductCollectionRecord | null;
  otherMonthMatches: ProductCollectionRecord[];
}

export interface SameSheetDuplicateGroup {
  month: MonthKey;
  normalizedUserId: string;
  displayUserId: string;
  records: ProductCollectionRecord[];
}

export interface ParsedProductCollectionUpload {
  headerRowNumber: number;
  matchedHeaders: string[];
  unmatchedSheetHeaders: string[];
  cleanImports: ProductCollectionRecord[];
  sameMonthDuplicates: Array<{
    incoming: ProductCollectionRecord;
    existing: ProductCollectionRecord;
  }>;
  otherMonthConflicts: Array<{
    incoming: ProductCollectionRecord;
    otherMonthMatches: ProductCollectionRecord[];
  }>;
  inFileDuplicateUserIds: string[];
  skippedMissingUserId: number;
  totalDataRows: number;
}

export interface ProductRecoveryAlertSummary {
  id: string;
  customerName: string;
  custId: string;
  username: string;
  scheduledDate: string;
  source: 'task' | 'product';
}

export interface ActivePortalAlerts {
  dueFollowUps: PhoneCallRecord[];
  noResponseRecalls: PhoneCallRecord[];
  turnOffReconnects: ProductCollectionRecord[];
  pendingProductReminders: ProductCollectionRecord[];
  productRecoveryReminders: ProductRecoveryAlertSummary[];
  totalCount: number;
}

export type CallReminderType =
  | 'follow_up'
  | 'no_response'
  | 'turn_off'
  | 'pending_product'
  | 'product_recovery';

export interface UnifiedCallReminderItem {
  id: string;
  type: CallReminderType;
  isDue: boolean;
  customerName: string;
  custId: string;
  username: string;
  mobile: string;
  plan: string;
  callBy: string;
  callByUserId?: string;
  scheduledDate: string;
  scheduledMonth?: MonthKey;
  reasonLabel: string;
  reasonOrDetail: string;
  productMonth?: MonthKey;
  pendingEquipmentList?: string[];
  phoneCallRecord?: PhoneCallRecord;
  productRecord?: ProductCollectionRecord;
  taskRecord?: TaskItem;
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

/**
 * Determines whether any of ONU, Fiber, TJ, or Adapter is still pending on a Product Collection record.
 */
export function isProductEquipmentAnyPending(
  record: Pick<ProductCollectionRecord, 'onu' | 'fiber' | 'tj' | 'adapter'>
): boolean {
  return (
    isEquipmentPending(record.onu) ||
    isEquipmentPending(record.fiber) ||
    isEquipmentPending(record.tj) ||
    isEquipmentPending(record.adapter)
  );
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
  accountstatus: 'status',
  userstatus: 'status',
  connectionstatus: 'status',
  state: 'status',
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

export const FULL_MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const;

const MONTH_NAME_LOOKUP: Record<string, number> = (() => {
  const map: Record<string, number> = {};
  FULL_MONTH_NAMES.forEach((full, idx) => {
    map[full.toLowerCase()] = idx;
    map[full.slice(0, 3).toLowerCase()] = idx;
  });
  map.sept = 8;
  return map;
})();

export interface ParsedDateParts {
  year: number;
  monthIdx: number; // 0-11
  day: number; // 1-31
  hour?: number;
  minute?: number;
}

export function parseDateParts(value: unknown): ParsedDateParts | null {
  if (value === null || value === undefined || value === '') return null;

  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return null;
    return {
      year: value.getFullYear(),
      monthIdx: value.getMonth(),
      day: value.getDate(),
      hour: value.getHours(),
      minute: value.getMinutes(),
    };
  }

  if (typeof value === 'number' && value > 20000 && value < 70000) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return {
        year: parsed.y,
        monthIdx: parsed.m - 1,
        day: parsed.d,
        hour: parsed.H || parsed.M ? parsed.H || 0 : undefined,
        minute: parsed.H || parsed.M ? parsed.M || 0 : undefined,
      };
    }
  }

  const raw = String(value).trim();
  if (!raw) return null;

  // ISO timestamp with timezone offset or Z (e.g. 2026-12-16T09:30:00Z)
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})$/i.test(raw)) {
    const dt = new Date(raw);
    if (!Number.isNaN(dt.getTime())) {
      return {
        year: dt.getFullYear(),
        monthIdx: dt.getMonth(),
        day: dt.getDate(),
        hour: dt.getHours(),
        minute: dt.getMinutes(),
      };
    }
  }

  // YYYY-MM-DD or YYYY/MM/DD (with optional HH:MM)
  const ymdMatch = raw.match(
    /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{2})(?::\d{2})?)?$/
  );
  if (ymdMatch) {
    const year = Number(ymdMatch[1]);
    const monthIdx = Number(ymdMatch[2]) - 1;
    const day = Number(ymdMatch[3]);
    if (monthIdx >= 0 && monthIdx <= 11 && day >= 1 && day <= 31) {
      return {
        year,
        monthIdx,
        day,
        hour: ymdMatch[4] !== undefined ? Number(ymdMatch[4]) : undefined,
        minute: ymdMatch[5] !== undefined ? Number(ymdMatch[5]) : undefined,
      };
    }
  }

  // DD-MM-YYYY or DD/MM/YYYY (with optional HH:MM)
  const dmyMatch = raw.match(
    /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:[T\s](\d{1,2}):(\d{2})(?::\d{2})?)?$/
  );
  if (dmyMatch) {
    const day = Number(dmyMatch[1]);
    const monthIdx = Number(dmyMatch[2]) - 1;
    const year = Number(dmyMatch[3]);
    if (monthIdx >= 0 && monthIdx <= 11 && day >= 1 && day <= 31) {
      return {
        year,
        monthIdx,
        day,
        hour: dmyMatch[4] !== undefined ? Number(dmyMatch[4]) : undefined,
        minute: dmyMatch[5] !== undefined ? Number(dmyMatch[5]) : undefined,
      };
    }
  }

  // D Month YYYY (e.g. "12 December 2026" or "12 Dec 2026" with optional ", 10:05 AM" or "23:10")
  const dMonthYMatch = raw.match(
    /^(\d{1,2})[\s-]+([A-Za-z]+)[\s,-]+(\d{4})(?:[,\s]+(\d{1,2}):(\d{2})(?:\s*(AM|PM))?)?$/i
  );
  if (dMonthYMatch) {
    const day = Number(dMonthYMatch[1]);
    const monthIdx = MONTH_NAME_LOOKUP[dMonthYMatch[2].toLowerCase()];
    const year = Number(dMonthYMatch[3]);
    if (monthIdx !== undefined && day >= 1 && day <= 31) {
      let hour = dMonthYMatch[4] !== undefined ? Number(dMonthYMatch[4]) : undefined;
      const minute = dMonthYMatch[5] !== undefined ? Number(dMonthYMatch[5]) : undefined;
      const ampm = dMonthYMatch[6]?.toUpperCase();
      if (hour !== undefined && ampm === 'PM' && hour < 12) hour += 12;
      if (hour !== undefined && ampm === 'AM' && hour === 12) hour = 0;
      return { year, monthIdx, day, hour, minute };
    }
  }

  // Fallback JS Date.parse
  const ts = Date.parse(raw);
  if (!Number.isNaN(ts)) {
    const dt = new Date(ts);
    return {
      year: dt.getFullYear(),
      monthIdx: dt.getMonth(),
      day: dt.getDate(),
      hour: dt.getHours(),
      minute: dt.getMinutes(),
    };
  }

  return null;
}

/**
 * Formats any supported date input strictly as "12 December 2026" across all sheets & tables.
 */
export function formatPortalDate(value: unknown, fallback = ''): string {
  if (value === null || value === undefined || value === '') return fallback;
  const parts = parseDateParts(value);
  if (!parts) return String(value).trim() || fallback;
  return `${parts.day} ${FULL_MONTH_NAMES[parts.monthIdx]} ${parts.year}`;
}

/**
 * Formats a date/timestamp as "12 December 2026, 10:05 AM" when time is present, or "12 December 2026".
 */
export function formatPortalDateTime(value: unknown, fallback = ''): string {
  if (value === null || value === undefined || value === '') return fallback;
  const parts = parseDateParts(value);
  if (!parts) return String(value).trim() || fallback;
  const datePart = `${parts.day} ${FULL_MONTH_NAMES[parts.monthIdx]} ${parts.year}`;
  if (parts.hour === undefined || parts.minute === undefined) {
    return datePart;
  }
  const period = parts.hour >= 12 ? 'PM' : 'AM';
  const h12 = parts.hour % 12 || 12;
  const mm = String(parts.minute).padStart(2, '0');
  return `${datePart}, ${String(h12).padStart(2, '0')}:${mm} ${period}`;
}

/**
 * Converts a stored date ("12 December 2026" or "2026-12-12") to "YYYY-MM-DD" for HTML <input type="date" />.
 */
export function toHtmlDateInputValue(value: unknown): string {
  const parts = parseDateParts(value);
  if (!parts) return '';
  const m = String(parts.monthIdx + 1).padStart(2, '0');
  const d = String(parts.day).padStart(2, '0');
  return `${parts.year}-${m}-${d}`;
}

function formatDateCell(value: unknown): string {
  return formatPortalDate(value);
}

/**
 * Normalizes Bangladesh mobile numbers and restores the leading zero (e.g. 1732457380 -> 01732457380)
 * when spreadsheet parsers or Google Sheets strip leading zeros from numeric cells.
 */
export function formatBangladeshMobile(value: unknown): string {
  if (value === null || value === undefined) return '';
  const raw = String(value).trim().replace(/^'+/, '');
  if (!raw) return '';
  if (/^1[3-9]\d{8}$/.test(raw)) {
    return `0${raw}`;
  }
  if (/^1[3-9]\d{2}[-\s]?\d{6}$/.test(raw)) {
    return `0${raw}`;
  }
  return raw;
}

export interface ReasonDoneEvaluation {
  allowed: boolean;
  rule: ReasonDoneRule;
  reasonText: string;
}

export function getReasonDoneRule(
  reason: string | undefined | null,
  callReasonRules?: Record<string, ReasonDoneRule>
): ReasonDoneRule {
  const trimmed = (reason ?? '').trim();
  if (!trimmed || !callReasonRules) return 'allow_anytime';
  if (callReasonRules[trimmed]) return callReasonRules[trimmed];
  const lower = trimmed.toLowerCase();
  for (const [key, rule] of Object.entries(callReasonRules)) {
    if (key.trim().toLowerCase() === lower) {
      return rule;
    }
  }
  return 'allow_anytime';
}

/**
 * Enforces Settings -> Call Reason Mark-Done permissions consistently on both
 * the Phone Call table "Done" button and the Log Call popup "Mark Done" checkbox.
 */
export function evaluateMarkDoneForReason(
  reason: string | undefined | null,
  firstCallRemarks: string | undefined | null,
  secondCallRemarks: string | undefined | null,
  callReasonRules?: Record<string, ReasonDoneRule>
): ReasonDoneEvaluation {
  const trimmedReason = (reason ?? '').trim();
  const rule = getReasonDoneRule(trimmedReason, callReasonRules);
  const hasFirst = Boolean((firstCallRemarks ?? '').trim());
  const hasSecond = Boolean((secondCallRemarks ?? '').trim());

  if (!trimmedReason) {
    return {
      allowed: false,
      rule,
      reasonText:
        'Reason and Call Remarks are required before marking Done and moving to Task List.',
    };
  }

  if (rule === 'block_done') {
    return {
      allowed: false,
      rule,
      reasonText: `Mark Done is blocked for "${trimmedReason}" by Settings. Complete follow-up and change Reason first.`,
    };
  }

  if (rule === 'require_second_call' && (!hasFirst || !hasSecond)) {
    return {
      allowed: false,
      rule,
      reasonText: `"${trimmedReason}" requires both 1st Call Remarks and 2nd Call Remarks steps before Mark Done.`,
    };
  }

  if (!hasFirst && !hasSecond) {
    return {
      allowed: false,
      rule,
      reasonText:
        'Reason and Call Remarks are required before marking Done and moving to Task List.',
    };
  }

  return { allowed: true, rule, reasonText: '' };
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
 * Handles "12 December 2026", YYYY-MM-DD, DD/MM/YYYY, DD-MM-YYYY, and ISO strings.
 */
export function parseExpDateToTimestamp(expDate: string | undefined | null): number {
  const raw = (expDate ?? '').trim();
  if (!raw) return Number.MAX_SAFE_INTEGER;
  const parts = parseDateParts(raw);
  if (parts) {
    return Date.UTC(parts.year, parts.monthIdx, parts.day);
  }
  return Number.MAX_SAFE_INTEGER;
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

export interface UncalledMonthNoticeItem {
  month: MonthKey;
  fullMonthName: string;
  uncalledCount: number;
}

export function isPhoneCallUncalled(
  record: Pick<
    PhoneCallRecord,
    | 'archivedFromQueue'
    | 'markedActiveOutside'
    | 'doneForTask'
    | 'callBy'
    | 'firstCallRemarks'
    | 'secondCallRemarks'
    | 'lastCalledAt'
    | 'reason'
  >
): boolean {
  if (record.archivedFromQueue || record.markedActiveOutside || record.doneForTask) {
    return false;
  }
  return (
    !record.callBy?.trim() &&
    !record.firstCallRemarks?.trim() &&
    !record.secondCallRemarks?.trim() &&
    !record.lastCalledAt?.trim() &&
    !record.reason?.trim()
  );
}

/**
 * Summarizes remaining uncalled subscribers per month (Jan -> Dec) for the Phone Call Notice Board.
 * Caps the displayed months to the latest `maxMonths` active months (default 2, e.g. Nov & Dec).
 */
export function computeUncalledMonthNoticeSummary(
  records: PhoneCallRecord[],
  maxMonths = 2
): UncalledMonthNoticeItem[] {
  const counts = new Map<MonthKey, number>();
  for (const r of records) {
    if (!isPhoneCallUncalled(r)) continue;
    const month = getPhoneCallMonth(r);
    counts.set(month, (counts.get(month) ?? 0) + 1);
  }

  const summary: UncalledMonthNoticeItem[] = [];
  MONTHS.forEach((m, idx) => {
    const count = counts.get(m) ?? 0;
    if (count > 0) {
      summary.push({
        month: m,
        fullMonthName: FULL_MONTH_NAMES[idx],
        uncalledCount: count,
      });
    }
  });
  if (maxMonths > 0 && summary.length > maxMonths) {
    return summary.slice(-maxMonths);
  }
  return summary;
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

export function parseEligiblePhoneCallStatus(raw: unknown): PhoneCallStatus | null {
  const norm = String(raw ?? '').trim().toLowerCase();
  if (!norm) return null;
  if (norm === 'expired' || norm === 'expire' || /\bexpired?\b/.test(norm)) {
    if (norm.includes('not expired') || norm.includes('unexpired')) {
      return null;
    }
    return 'Expired';
  }
  if (norm === 'lock' || norm === 'locked' || /\block(ed)?\b/.test(norm)) {
    if (norm.includes('unlock')) {
      return null;
    }
    return 'Lock';
  }
  return null;
}

/**
 * Parses a Phone Call billing sheet (.xlsx / .csv) with Row-2 header priority:
 * - Row 1 skipped (blank / sheet title), Row 2 contains the 29 billing headers,
 * - Row 3+ contains subscriber records.
 * - Imports strictly rows whose Status is Expired or Lock (skips Active/Online/other rows).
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
    existingRecords
      .map((r) => r.username.trim().toLowerCase())
      .filter(Boolean)
  );
  const uploadedUsernamesLower = new Set<string>();
  const imported: PhoneCallRecord[] = [];
  const duplicateUsernames: string[] = [];
  let skippedDuplicates = 0;
  let skippedMissingUsername = 0;
  let skippedNonEligibleStatus = 0;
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

    // Strictly upload ONLY Expired or Lock subscribers (ignore Active, Online, etc.)
    const status = parseEligiblePhoneCallStatus(mapped.status);
    if (!status) {
      skippedNonEligibleStatus += 1;
      continue;
    }

    // Strictly use Username (never fall back to Cust ID — multiple rows may share the same Cust ID)
    const rawUsername = String(mapped.username ?? '').trim();
    const rawName = String(mapped.name ?? '').trim();
    if (!rawUsername) {
      skippedMissingUsername += 1;
      continue;
    }

    const lowerUser = rawUsername.toLowerCase();
    uploadedUsernamesLower.add(lowerUser);

    if (existingLower.has(lowerUser)) {
      skippedDuplicates += 1;
      duplicateUsernames.push(rawUsername);
      continue;
    }
    existingLower.add(lowerUser);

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
      username: rawUsername,
      name: rawName || rawUsername,
      packageName: String(mapped.packageName ?? '').trim(),
      balance: parseNumericCell(mapped.balance),
      expDate,
      month: getPhoneCallMonth({ expDate }),
      lastLogout: formatDateCell(mapped.lastLogout),
      mobile: formatBangladeshMobile(mapped.mobile),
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
    skippedMissingUsername,
    skippedNonEligibleStatus,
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
      '15 December 2026',
      '15 December 2026',
      '01711-000999',
      '10 January 2025',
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
      '12 June 1994',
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
  officeRules: OfficeSequenceRule[] = [],
  actorUserId?: string
): TaskItem {
  const nowIso = new Date().toISOString();
  const remarksCombined = [record.firstCallRemarks, record.secondCallRemarks]
    .map((s) => s.trim())
    .filter(Boolean)
    .join(' | ');
  const resolvedOffice = resolveOfficeByCustId(record.custId, officeRules);
  const trimmedCallBy = record.callBy?.trim() ?? '';
  const resolvedCallBy = trimmedCallBy || actorName;
  const resolvedCallByUserId = trimmedCallBy
    ? record.callByUserId
    : actorUserId;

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
    callBy: resolvedCallBy,
    callByUserId: resolvedCallByUserId,
    calledAt: record.lastCalledAt || nowIso,
    createdAt: nowIso,
    status: 'pending_assignment',
  };
}

/**
 * Builds a manually added Task List item with Name, Cust ID, Username, Package, and Product Recovery Date.
 */
export function buildManualTaskRecord(params: {
  name: string;
  custId?: string;
  username: string;
  packagePlan: string;
  productRecoveryDate: string;
  reasonForLeaving?: string;
  address?: string;
  callRemarks?: string;
  callBy?: string;
  actorUser: UserAccount;
  users?: UserAccount[];
  existingTasks: TaskItem[];
  officeRules?: OfficeSequenceRule[];
}): TaskItem {
  const {
    name,
    custId = '',
    username,
    packagePlan,
    productRecoveryDate,
    reasonForLeaving = '',
    address = '',
    callRemarks = '',
    callBy = '',
    actorUser,
    users = [],
    existingTasks,
    officeRules = [],
  } = params;
  const nowIso = new Date().toISOString();
  const nextSn = getNextSerialNumber(existingTasks);
  const cleanCustId = custId.trim();
  const resolvedOffice = cleanCustId
    ? resolveOfficeByCustId(cleanCustId, officeRules)
    : null;
  const formattedRecoveryDate = productRecoveryDate.trim()
    ? formatPortalDate(productRecoveryDate)
    : '';
  const cleanAddress = address.trim();
  const cleanReason = reasonForLeaving.trim();
  const cleanCallBy = callBy.trim() || actorUser.name;
  const matchedCallByUser = users.find(
    (u) => u.name.trim().toLowerCase() === cleanCallBy.toLowerCase()
  );
  const cleanRemarks =
    callRemarks.trim() ||
    (formattedRecoveryDate
      ? `Product Open / Recovery Date: ${formattedRecoveryDate}`
      : 'Manually added in Task List');

  return {
    id: `task-man-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    phoneCallId: '',
    sn: nextSn,
    custId: cleanCustId,
    username: username.trim(),
    name: name.trim(),
    mobile: '',
    address: cleanAddress,
    packagePlan: packagePlan.trim() || 'Unspecified',
    officeId: resolvedOffice?.id,
    officeName: resolvedOffice?.officeName,
    callStatus: 'Expired',
    callReason: cleanReason || 'Product Recovery',
    callRemarks: cleanRemarks,
    callBy: cleanCallBy,
    callByUserId: matchedCallByUser?.id ?? actorUser.id,
    calledAt: nowIso,
    createdAt: nowIso,
    status: 'pending_assignment',
    reasonForLeaving: cleanReason || undefined,
    productRecoveryDate: formattedRecoveryDate || undefined,
    isManualTask: true,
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
  officeRules: OfficeSequenceRule[] = [],
  reasonForLeavingOverride?: string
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
  const chosenReason = (reasonForLeavingOverride ?? task.reasonForLeaving ?? '').trim();
  const isTurnOff = isTurnOffReason(chosenReason);
  const formattedReconnectDate =
    isTurnOff && task.reconnectCallDate
      ? formatPortalDate(task.reconnectCallDate)
      : '';
  const resolvedReconnectMonth =
    isTurnOff
      ? task.reconnectMonth ??
        (formattedReconnectDate ? getMonthKeyFromDate(formattedReconnectDate) : targetMonth)
      : undefined;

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
    // Carry Reason for Leaving chosen during Task List assignment if provided; equipment left Pending
    reasonForLeaving: chosenReason,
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
    custId: task.custId || undefined,
    taskId: task.id,
    assignedUserId: assignedUser.id,
    assignedUserName: assignedUser.name,
    assignedBy: inputBy,
    assignedAt: new Date().toISOString(),
    taskAlertPending: true,
    fromTaskAutoFilled: true,
    officeId: task.officeId ?? resolvedOffice?.id,
    officeName: task.officeName ?? resolvedOffice?.officeName,
    ...(task.productRecoveryDate
      ? { productRecoveryDate: formatPortalDate(task.productRecoveryDate) }
      : {}),
    ...(isTurnOff
      ? {
          reconnectMonth: resolvedReconnectMonth,
          reconnectCallDate: formattedReconnectDate || undefined,
          reconnectCallCompleted: false,
        }
      : {}),
  };
}

export function getMonthKeyFromDate(isoOrDate?: string, fallbackDate: Date = new Date()): MonthKey {
  if (isoOrDate) {
    const parts = parseDateParts(isoOrDate);
    if (parts) {
      return MONTHS[parts.monthIdx];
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
      sanitizeExcelCell(formatPortalDate(a.lastCallAt)),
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
      sanitizeExcelCell(formatPortalDate(l.calledAt)),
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

  return {
    isRestrictedToAssignedOffices: false,
    canViewAllOffices: true,
    allowedOffices: officeRules,
    visibleRecords: pool,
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
 * Checks whether a TaskItem belongs to the given user (by caller user ID or caller name).
 */
export function isTaskOwnedByUser(
  task: TaskItem,
  user: UserAccount | undefined
): boolean {
  if (!user) return false;
  if (task.callByUserId && user.id) {
    return task.callByUserId === user.id;
  }
  return task.callBy.trim().toLowerCase() === user.name.trim().toLowerCase();
}

export function isCallLogOwnedByUser(
  log: Pick<CallLogEntry, 'callBy' | 'callByUserId'>,
  user: UserAccount | undefined
): boolean {
  if (!user) return false;
  if (log.callByUserId && user.id) {
    return log.callByUserId === user.id;
  }
  return log.callBy.trim().toLowerCase() === user.name.trim().toLowerCase();
}

/**
 * User-wise scoping for Monthly Call Report:
 * - Regular users strictly see ONLY the calls logged by their own active account (`callBy` / `callByUserId`).
 * - Super Admin (`manage_roles`) can inspect all users' call reports.
 */
export function getVisibleCallLogsForUser(
  callLogs: CallLogEntry[],
  user: UserAccount | undefined,
  roles: RoleDefinition[]
): {
  isUserScoped: boolean;
  visibleLogs: CallLogEntry[];
} {
  if (!user || !user.active) {
    return { isUserScoped: true, visibleLogs: [] };
  }
  const isAdmin = hasPermission(user, roles, 'manage_roles');
  if (isAdmin) {
    return { isUserScoped: false, visibleLogs: callLogs };
  }
  return {
    isUserScoped: true,
    visibleLogs: callLogs.filter((log) => isCallLogOwnedByUser(log, user)),
  };
}

/**
 * Caller & branch isolation for Stage 2 (Task List):
 * - Super Admin (`manage_roles`) can oversee all callers' tasks (subject to office rules if configured).
 * - All other active users strictly see only the tasks in their own caller name (`callBy` / `callByUserId`).
 */
export function getVisibleTasksForUser(
  tasks: TaskItem[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  officeRules: OfficeSequenceRule[]
): {
  isRestrictedToAssignedOffices: boolean;
  isCallerScoped: boolean;
  canViewAllOffices: boolean;
  allowedOffices: OfficeSequenceRule[];
  visibleTasks: TaskItem[];
} {
  if (!user || !user.active) {
    return {
      isRestrictedToAssignedOffices: true,
      isCallerScoped: true,
      canViewAllOffices: false,
      allowedOffices: [],
      visibleTasks: [],
    };
  }

  const isAdmin = hasPermission(user, roles, 'manage_roles');
  const assignedOffices = getUserAssignedOffices(user, officeRules);

  if (assignedOffices.length > 0) {
    const allowedIds = new Set(assignedOffices.map((o) => o.id));
    const visibleTasks = tasks.filter((t) => {
      const office = resolveTaskOffice(t, officeRules);
      if (!office || !allowedIds.has(office.id)) return false;
      return isAdmin ? true : isTaskOwnedByUser(t, user);
    });
    return {
      isRestrictedToAssignedOffices: true,
      isCallerScoped: !isAdmin,
      canViewAllOffices: false,
      allowedOffices: assignedOffices,
      visibleTasks,
    };
  }

  const visibleTasks = isAdmin
    ? tasks
    : tasks.filter((t) => isTaskOwnedByUser(t, user));

  return {
    isRestrictedToAssignedOffices: false,
    isCallerScoped: !isAdmin,
    canViewAllOffices: isAdmin,
    allowedOffices: officeRules,
    visibleTasks,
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

  return {
    isRestrictedToAssignedOffices: false,
    canViewAllOffices: true,
    allowedOffices: officeRules,
    visibleProducts: products,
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
  referenceDate: Date = new Date(),
  tasks: TaskItem[] = []
): ActivePortalAlerts {
  if (!user || !user.active) {
    return {
      dueFollowUps: [],
      noResponseRecalls: [],
      turnOffReconnects: [],
      pendingProductReminders: [],
      productRecoveryReminders: [],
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

  const todayTs = parseExpDateToTimestamp(todayStr);

  const dueFollowUps = activeCalls.filter((call) => {
    if (!isFollowUpReason(call.reason) || !call.followUpDate || call.followUpResolved) {
      return false;
    }
    if (parseExpDateToTimestamp(call.followUpDate) > todayTs) return false;
    if (isAdmin || userOfficeIds.size === 0) return true;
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
      prod.reconnectCallDate && parseExpDateToTimestamp(prod.reconnectCallDate) <= todayTs
    );
    if (!isDueByMonth && !isDueByDate) return false;
    if (isAdmin || userOfficeIds.size === 0) return true;
    const office = resolveProductOffice(prod, officeRules);
    const isSameOffice = Boolean(office && userOfficeIds.has(office.id));
    const isAssignee =
      prod.assignedUserId === user.id ||
      prod.openBy.trim().toLowerCase() === user.name.trim().toLowerCase();
    return isSameOffice || isAssignee;
  });

  const pendingProductReminders = products.filter((prod) => {
    if (!isProductEquipmentAnyPending(prod)) return false;
    if (!prod.pendingFollowUpDate) return false;
    if (parseExpDateToTimestamp(prod.pendingFollowUpDate) > todayTs) return false;
    if (isAdmin) return true;
    const callerNorm = (prod.pendingCallBy || prod.openBy || '').trim().toLowerCase();
    return (
      callerNorm === user.name.trim().toLowerCase() ||
      prod.assignedUserId === user.id
    );
  });

  const productRecoveryReminders: ProductRecoveryAlertSummary[] = [];
  const coveredTaskIds = new Set<string>();
  const userNameNorm = user.name.trim().toLowerCase();

  for (const task of tasks) {
    if (!task.productRecoveryDate) continue;
    coveredTaskIds.add(task.id);
    if (parseExpDateToTimestamp(task.productRecoveryDate) > todayTs) continue;
    const isMine =
      isAdmin ||
      isTaskOwnedByUser(task, user) ||
      task.assignedUserId === user.id;
    if (!isMine) continue;
    productRecoveryReminders.push({
      id: `rem-pr-task-${task.id}`,
      customerName: task.name,
      custId: task.custId?.trim() || '—',
      username: task.username,
      scheduledDate: formatPortalDate(task.productRecoveryDate),
      source: 'task',
    });
  }

  for (const prod of products) {
    if (!prod.productRecoveryDate) continue;
    if (!isProductEquipmentAnyPending(prod)) continue;
    if (prod.taskId && coveredTaskIds.has(prod.taskId)) continue;
    if (parseExpDateToTimestamp(prod.productRecoveryDate) > todayTs) continue;
    const callerLabel = (prod.assignedUserName || prod.openBy || prod.inputBy || '')
      .trim()
      .toLowerCase();
    const isMine =
      isAdmin ||
      prod.assignedUserId === user.id ||
      callerLabel === userNameNorm;
    if (!isMine) continue;
    productRecoveryReminders.push({
      id: `rem-pr-prod-${prod.id}`,
      customerName: prod.userName,
      custId: prod.custId?.trim() || '—',
      username: prod.userId,
      scheduledDate: formatPortalDate(prod.productRecoveryDate),
      source: 'product',
    });
  }

  return {
    dueFollowUps,
    noResponseRecalls,
    turnOffReconnects,
    pendingProductReminders,
    productRecoveryReminders,
    totalCount:
      dueFollowUps.length +
      noResponseRecalls.length +
      turnOffReconnects.length +
      pendingProductReminders.length +
      productRecoveryReminders.length,
  };
}

/**
 * Builds the complete caller-scoped Call Reminders feed (both Due Now and Upcoming Scheduled)
 * across Follow-Up Calls, No Response Call-Agains, Turn Off Reconnects, Pending Product Callbacks,
 * and Task List Product Recovery / Open Dates.
 */
export function computeAllCallRemindersForUser(
  phoneCalls: PhoneCallRecord[],
  products: ProductCollectionRecord[],
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  _officeRules: OfficeSequenceRule[] = [],
  referenceDate: Date = new Date(),
  tasks: TaskItem[] = []
): UnifiedCallReminderItem[] {
  if (!user || !user.active) return [];

  const isAdmin = hasPermission(user, roles, 'manage_roles');
  const todayStr = getLocalTodayIso(referenceDate);
  const todayTs = parseExpDateToTimestamp(todayStr);
  const currentMonth = MONTHS[referenceDate.getMonth()];
  const userNameNorm = user.name.trim().toLowerCase();

  const matchesCaller = (callBy?: string, callByUserId?: string) => {
    if (isAdmin) return true;
    if (callByUserId && user.id) return callByUserId === user.id;
    return (callBy ?? '').trim().toLowerCase() === userNameNorm;
  };

  const items: UnifiedCallReminderItem[] = [];
  const activeCalls = phoneCalls.filter(
    (c) => !c.archivedFromQueue && !c.markedActiveOutside
  );

  for (const call of activeCalls) {
    if (isFollowUpReason(call.reason) && call.followUpDate && !call.followUpResolved) {
      if (matchesCaller(call.callBy, call.callByUserId)) {
        const ts = parseExpDateToTimestamp(call.followUpDate);
        const reasonLabel = call.reason?.trim() || 'Follow Up Call';
        items.push({
          id: `rem-fu-${call.id}`,
          type: 'follow_up',
          isDue: ts <= todayTs,
          customerName: call.name,
          custId: call.custId?.trim() || '—',
          username: call.username,
          mobile: call.mobile,
          plan: call.packageName,
          callBy: call.callBy || 'Unassigned',
          callByUserId: call.callByUserId,
          scheduledDate: formatPortalDate(call.followUpDate),
          reasonLabel,
          reasonOrDetail:
            call.secondCallRemarks || call.firstCallRemarks || reasonLabel,
          phoneCallRecord: call,
        });
      }
    }

    if (call.needsRecall && isNoResponseReason(call.reason)) {
      if (matchesCaller(call.callBy, call.callByUserId)) {
        const reasonLabel = call.reason?.trim() || 'No Response';
        items.push({
          id: `rem-nr-${call.id}`,
          type: 'no_response',
          isDue: true,
          customerName: call.name,
          custId: call.custId?.trim() || '—',
          username: call.username,
          mobile: call.mobile,
          plan: call.packageName,
          callBy: call.callBy || 'Unassigned',
          callByUserId: call.callByUserId,
          scheduledDate: formatPortalDate(call.lastCalledAt) || 'Call Again',
          reasonLabel,
          reasonOrDetail:
            call.secondCallRemarks || call.firstCallRemarks || 'No pickup — Call again',
          phoneCallRecord: call,
        });
      }
    }
  }

  const coveredTaskIds = new Set<string>();
  for (const task of tasks) {
    if (!task.productRecoveryDate) continue;
    coveredTaskIds.add(task.id);
    const isMine =
      isAdmin ||
      isTaskOwnedByUser(task, user) ||
      task.assignedUserId === user.id;
    if (!isMine) continue;
    const ts = parseExpDateToTimestamp(task.productRecoveryDate);
    const isDue = ts <= todayTs;
    const formattedDate = formatPortalDate(task.productRecoveryDate);
    items.push({
      id: `rem-pr-task-${task.id}`,
      type: 'product_recovery',
      isDue,
      customerName: task.name,
      custId: task.custId?.trim() || '—',
      username: task.username,
      mobile: task.mobile,
      plan: task.packagePlan,
      callBy: task.callBy || 'Unassigned',
      callByUserId: task.callByUserId,
      scheduledDate: formattedDate,
      reasonLabel: isDue
        ? 'Ajke ei user er product open korte hobe'
        : `Product Open Date: ${formattedDate}`,
      reasonOrDetail: `Product Recovery Date: ${formattedDate} · Task List`,
      taskRecord: task,
    });
  }

  for (const prod of products) {
    if (prod.productRecoveryDate && isProductEquipmentAnyPending(prod)) {
      if (!(prod.taskId && coveredTaskIds.has(prod.taskId))) {
        const callerLabel = prod.assignedUserName || prod.openBy || prod.inputBy || '';
        const isMine =
          isAdmin ||
          prod.assignedUserId === user.id ||
          callerLabel.trim().toLowerCase() === userNameNorm;
        if (isMine) {
          const ts = parseExpDateToTimestamp(prod.productRecoveryDate);
          const isDue = ts <= todayTs;
          const formattedDate = formatPortalDate(prod.productRecoveryDate);
          items.push({
            id: `rem-pr-prod-${prod.id}`,
            type: 'product_recovery',
            isDue,
            customerName: prod.userName,
            custId: prod.custId?.trim() || '—',
            username: prod.userId,
            mobile: prod.mobileNumber,
            plan: prod.plan,
            callBy: callerLabel || 'Unassigned',
            callByUserId: prod.assignedUserId,
            scheduledDate: formattedDate,
            productMonth: prod.month,
            reasonLabel: isDue
              ? 'Ajke ei user er product open korte hobe'
              : `Product Open Date: ${formattedDate}`,
            reasonOrDetail: `Product Recovery Date: ${formattedDate} · ${prod.month} Sheet`,
            productRecord: prod,
          });
        }
      }
    }

    if (isTurnOffReason(prod.reasonForLeaving) && !prod.reconnectCallCompleted) {
      const callerLabel = prod.inputBy || prod.openBy || prod.assignedUserName || '';
      const isMine =
        isAdmin ||
        prod.assignedUserId === user.id ||
        callerLabel.trim().toLowerCase() === userNameNorm ||
        prod.openBy.trim().toLowerCase() === userNameNorm;
      if (isMine) {
        const isDueByMonth = prod.reconnectMonth === currentMonth;
        const isDueByDate = Boolean(
          prod.reconnectCallDate && parseExpDateToTimestamp(prod.reconnectCallDate) <= todayTs
        );
        const reasonLabel =
          prod.reasonForLeaving?.trim() || 'Turn Off (Reconnect)';
        items.push({
          id: `rem-to-${prod.id}`,
          type: 'turn_off',
          isDue: isDueByMonth || isDueByDate,
          customerName: prod.userName,
          custId: prod.custId?.trim() || '—',
          username: prod.userId,
          mobile: prod.mobileNumber,
          plan: prod.plan,
          callBy: callerLabel || 'Unassigned',
          callByUserId: prod.assignedUserId,
          scheduledDate: prod.reconnectCallDate
            ? formatPortalDate(prod.reconnectCallDate)
            : prod.reconnectMonth || prod.month,
          scheduledMonth: prod.reconnectMonth,
          productMonth: prod.month,
          reasonLabel,
          reasonOrDetail:
            prod.remarks ||
            `Turn Off Reconnect (${prod.reconnectMonth || prod.month})`,
          productRecord: prod,
        });
      }
    }

    if (isProductEquipmentAnyPending(prod) && prod.pendingFollowUpDate) {
      const callerLabel = prod.pendingCallBy || prod.inputBy || prod.openBy || '';
      const isMine =
        isAdmin ||
        callerLabel.trim().toLowerCase() === userNameNorm ||
        prod.assignedUserId === user.id;
      if (isMine) {
        const pendingList: string[] = [];
        if (isEquipmentPending(prod.onu)) pendingList.push('ONU');
        if (isEquipmentPending(prod.fiber)) pendingList.push('Fiber');
        if (isEquipmentPending(prod.tj)) pendingList.push('TJ');
        if (isEquipmentPending(prod.adapter)) pendingList.push('Adapter');
        const ts = parseExpDateToTimestamp(prod.pendingFollowUpDate);
        const reasonLabel =
          prod.reasonForLeaving?.trim() || `Pending: ${pendingList.join(', ')}`;
        items.push({
          id: `rem-pp-${prod.id}`,
          type: 'pending_product',
          isDue: ts <= todayTs,
          customerName: prod.userName,
          custId: prod.custId?.trim() || '—',
          username: prod.userId,
          mobile: prod.mobileNumber,
          plan: prod.plan,
          callBy: callerLabel || 'Unassigned',
          scheduledDate: formatPortalDate(prod.pendingFollowUpDate),
          productMonth: prod.month,
          pendingEquipmentList: pendingList,
          reasonLabel,
          reasonOrDetail:
            prod.pendingCallRemarks ||
            `Pending: ${pendingList.join(', ')} (${prod.month} sheet)`,
          productRecord: prod,
        });
      }
    }
  }

  return items.sort((a, b) => {
    if (a.isDue !== b.isDue) return a.isDue ? -1 : 1;
    return parseExpDateToTimestamp(a.scheduledDate) - parseExpDateToTimestamp(b.scheduledDate);
  });
}

/**
 * Formats Call Reminder details in the exact 4-field structure requested for notifications:
 * Name, Cust ID, User Name, Reason
 */
export function formatReminderNotificationBody(fields: {
  name: string;
  custId?: string;
  username: string;
  reason: string;
}): string {
  const safeName = fields.name.trim() || '—';
  const safeCustId = fields.custId?.trim() || '—';
  const safeUsername = fields.username.trim() || '—';
  const safeReason = fields.reason.trim() || 'Callback Reminder';
  return [
    `Name: ${safeName}`,
    `Cust ID: ${safeCustId}`,
    `User Name: ${safeUsername}`,
    `Reason: ${safeReason}`,
  ].join('\n');
}

export function partitionCallRemindersBySchedule(
  reminders: UnifiedCallReminderItem[]
): {
  todayCalls: UnifiedCallReminderItem[];
  upcomingCalls: UnifiedCallReminderItem[];
} {
  return {
    todayCalls: reminders.filter((r) => r.isDue),
    upcomingCalls: reminders.filter((r) => !r.isDue),
  };
}

export function buildTaskAssignmentMessage(params: {
  assignedUser: UserAccount;
  assignedBy: string;
  record: ProductCollectionRecord;
  task?: TaskItem;
}): TaskAssignmentMessage {
  const { assignedUser, assignedBy, record, task } = params;
  return {
    id: `tmsg-${record.id}-${Date.now()}`,
    recipientUserId: assignedUser.id,
    recipientUserName: assignedUser.name,
    assignedBy,
    customerName: record.userName,
    custId: record.custId || task?.custId || '—',
    username: record.userId,
    reason:
      record.reasonForLeaving ||
      task?.reasonForLeaving ||
      task?.callReason ||
      'Task Assigned',
    targetMonth: record.month,
    plan: record.plan,
    mobileNumber: record.mobileNumber,
    productId: record.id,
    createdAt: new Date().toISOString(),
    read: false,
  };
}

export function isTaskAssignmentMessageForUser(
  msg: Pick<TaskAssignmentMessage, 'recipientUserId' | 'recipientUserName'>,
  user: UserAccount | undefined
): boolean {
  if (!user || !user.active) return false;
  if (msg.recipientUserId && user.id) {
    return msg.recipientUserId === user.id;
  }
  return (
    msg.recipientUserName.trim().toLowerCase() === user.name.trim().toLowerCase()
  );
}

/**
 * Builds the Phone Call export 2D matrix:
 * - Row 1 (index 0): BLANK
 * - Row 2 (index 1): Headers
 * - Row 3+ (index 2+): Customer call records
 */
export function buildPhoneCallExcelRows(
  records: PhoneCallRecord[]
): (string | number)[][] {
  const rows: (string | number)[][] = [];
  // 1st row blank as strictly requested
  rows.push([]);
  // 2nd row header
  rows.push([...PHONE_CALL_EXPORT_HEADERS]);
  // 3rd row onward data
  for (const r of records) {
    rows.push([
      sanitizeExcelCell(r.callBy || ''),
      r.sn,
      sanitizeExcelCell(r.custId),
      sanitizeExcelCell(r.username),
      sanitizeExcelCell(r.name),
      sanitizeExcelCell(formatBangladeshMobile(r.mobile)),
      r.balance,
      sanitizeExcelCell(formatPortalDate(r.expDate)),
      sanitizeExcelCell(composeCustomerAddress(r)),
      sanitizeExcelCell(r.status),
      sanitizeExcelCell(r.firstCallRemarks),
      sanitizeExcelCell(r.secondCallRemarks),
      sanitizeExcelCell(r.reason),
    ]);
  }
  return rows;
}

function enforceWorksheetTextColumn(
  worksheet: XLSX.WorkSheet,
  colIndexZeroBased: number,
  startRowZeroBased: number,
  totalRows: number
) {
  for (let r = startRowZeroBased; r < totalRows; r += 1) {
    const addr = XLSX.utils.encode_cell({ r, c: colIndexZeroBased });
    const cell = worksheet[addr];
    if (cell) {
      cell.t = 's';
      cell.z = '@';
      cell.v = String(cell.v ?? '');
    }
  }
}

export function createPhoneCallWorkbook(
  records: PhoneCallRecord[]
): XLSX.WorkBook {
  const rows = buildPhoneCallExcelRows(records);
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  enforceWorksheetTextColumn(worksheet, 5, 2, rows.length);
  worksheet['!cols'] = [
    { wch: 18 }, // Call By
    { wch: 7 },  // SN
    { wch: 13 }, // Cust ID
    { wch: 18 }, // Username
    { wch: 22 }, // Name
    { wch: 16 }, // Mobile
    { wch: 12 }, // Balance
    { wch: 20 }, // EXP Date
    { wch: 36 }, // Address
    { wch: 11 }, // Status
    { wch: 28 }, // 1st Call Remarks
    { wch: 28 }, // 2nd Call Remarks
    { wch: 22 }, // Reason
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
      sanitizeExcelCell(formatBangladeshMobile(r.mobileNumber)),
      sanitizeExcelCell(r.plan),
      sanitizeExcelCell(r.reasonForLeaving),
      sanitizeExcelCell(r.lineCategory),
      sanitizeExcelCell(formatPortalDate(r.endDate)),
      sanitizeExcelCell(formatPortalDate(r.openingDate)),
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
  enforceWorksheetTextColumn(worksheet, 4, 1, rows.length);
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

export const NAV_TAB_ORDER: NavTab[] = [
  'dashboard',
  'phone_call',
  'task_list',
  'product_collection',
  'pending_product',
  'call_reminders',
  'call_report',
  'google_sheet_api',
  'settings',
];

export const NAV_TAB_REQUIRED_PERMISSIONS: Record<NavTab, PermissionKey[]> = {
  dashboard: ['view_dashboard'],
  phone_call: ['view_phone_call', 'log_phone_call', 'add_phone_customer'],
  task_list: ['view_task_list', 'add_task', 'manage_tasks'],
  product_collection: [
    'view_product_collection',
    'add_product',
    'edit_product',
    'update_open_by',
    'manage_month_locks',
  ],
  pending_product: ['view_pending_products', 'manage_pending_products'],
  call_reminders: ['view_call_reminders', 'edit_call_reminders'],
  call_report: ['view_call_report'],
  google_sheet_api: ['sync_sheets'],
  settings: ['view_settings', 'manage_categories', 'manage_roles', 'manage_month_locks'],
};

/**
 * Determines whether the active user's role (or custom user permissions) grants access
 * to show and open a specific navigation page.
 */
export function canUserAccessNavTab(
  user: UserAccount | undefined,
  roles: RoleDefinition[],
  tab: NavTab
): boolean {
  if (!user || !user.active) return false;
  const requiredAny = NAV_TAB_REQUIRED_PERMISSIONS[tab];
  if (!requiredAny || requiredAny.length === 0) return true;
  return requiredAny.some((perm) => hasPermission(user, roles, perm));
}

export function getAccessibleNavTabs(
  user: UserAccount | undefined,
  roles: RoleDefinition[]
): NavTab[] {
  return NAV_TAB_ORDER.filter((tab) => canUserAccessNavTab(user, roles, tab));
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

/**
 * Checks whether a Username (`userId` in Product Collection) already exists on the
 * target monthly sheet (`sameMonthMatch`) and/or on any other Jan–Dec monthly sheet (`otherMonthMatches`).
 * Strictly keys by Username (`userId`), never by Cust ID.
 */
export function findProductUsernameDuplicates(
  records: ProductCollectionRecord[],
  username: string,
  targetMonth: MonthKey,
  excludeProductId?: string
): ProductDuplicateLookupResult {
  const normalizedUsername = username.trim().toLowerCase();
  if (!normalizedUsername) {
    return {
      normalizedUsername: '',
      sameMonthMatch: null,
      otherMonthMatches: [],
    };
  }

  let sameMonthMatch: ProductCollectionRecord | null = null;
  const otherMonthMatches: ProductCollectionRecord[] = [];

  for (const rec of records) {
    if (excludeProductId && rec.id === excludeProductId) continue;
    if (rec.userId.trim().toLowerCase() !== normalizedUsername) continue;

    if (rec.month === targetMonth) {
      if (!sameMonthMatch) {
        sameMonthMatch = rec;
      }
    } else {
      otherMonthMatches.push(rec);
    }
  }

  otherMonthMatches.sort(
    (a, b) => MONTHS.indexOf(a.month) - MONTHS.indexOf(b.month)
  );

  return {
    normalizedUsername,
    sameMonthMatch,
    otherMonthMatches,
  };
}

/**
 * Scans Product Collection records (optionally scoped to one month) to detect any
 * same-sheet duplicate Usernames (`userId`).
 */
export function findSameSheetDuplicateUserIds(
  records: ProductCollectionRecord[],
  month?: MonthKey
): SameSheetDuplicateGroup[] {
  const buckets = new Map<string, ProductCollectionRecord[]>();

  for (const rec of records) {
    if (month && rec.month !== month) continue;
    const norm = rec.userId.trim().toLowerCase();
    if (!norm) continue;
    const key = `${rec.month}::${norm}`;
    const list = buckets.get(key) ?? [];
    list.push(rec);
    buckets.set(key, list);
  }

  const groups: SameSheetDuplicateGroup[] = [];
  buckets.forEach((list, key) => {
    if (list.length > 1) {
      const [m, norm] = key.split('::');
      groups.push({
        month: m as MonthKey,
        normalizedUserId: norm,
        displayUserId: list[0].userId,
        records: [...list].sort((a, b) => a.slNo - b.slNo),
      });
    }
  });

  return groups.sort(
    (a, b) =>
      MONTHS.indexOf(a.month) - MONTHS.indexOf(b.month) ||
      a.displayUserId.localeCompare(b.displayUserId)
  );
}

/**
 * Maps each normalized `userId` to every MonthKey where that user appears (useful for cross-month badges).
 */
export function buildUserIdMonthsIndex(
  records: ProductCollectionRecord[]
): Map<string, MonthKey[]> {
  const map = new Map<string, Set<MonthKey>>();
  for (const rec of records) {
    const norm = rec.userId.trim().toLowerCase();
    if (!norm) continue;
    if (!map.has(norm)) map.set(norm, new Set());
    map.get(norm)!.add(rec.month);
  }
  const result = new Map<string, MonthKey[]>();
  map.forEach((set, norm) => {
    result.set(
      norm,
      Array.from(set).sort((a, b) => MONTHS.indexOf(a) - MONTHS.indexOf(b))
    );
  });
  return result;
}

/**
 * Updates an existing Product Collection record (same month or prior month) from an Assigned Task
 * without creating a duplicate row.
 */
export function mergeTaskIntoProductRecord(
  existing: ProductCollectionRecord,
  task: TaskItem,
  assignedUser: UserAccount,
  inputBy: string,
  officeRules: OfficeSequenceRule[] = []
): ProductCollectionRecord {
  const resolvedOffice =
    (task.officeId
      ? officeRules.find((o) => o.id === task.officeId)
      : null) ??
    resolveOfficeByCustId(task.custId, officeRules) ??
    (assignedUser.assignedOfficeId
      ? officeRules.find((o) => o.id === assignedUser.assignedOfficeId)
      : null);

  const nextTaskReason = (task.reasonForLeaving ?? '').trim();
  const resolvedReason = nextTaskReason || existing.reasonForLeaving;
  const isTurnOff = isTurnOffReason(resolvedReason);
  const formattedReconnectDate =
    isTurnOff && task.reconnectCallDate
      ? formatPortalDate(task.reconnectCallDate)
      : existing.reconnectCallDate;

  return {
    ...existing,
    custId: task.custId || existing.custId,
    userName: task.name || existing.userName,
    userId: task.username || existing.userId,
    userAddress: task.address || existing.userAddress,
    mobileNumber: task.mobile || existing.mobileNumber,
    plan: task.packagePlan || existing.plan,
    reasonForLeaving: resolvedReason,
    inputBy,
    openBy: assignedUser.name || existing.openBy,
    assignedUserId: assignedUser.id,
    assignedUserName: assignedUser.name,
    assignedBy: inputBy,
    assignedAt: new Date().toISOString(),
    taskAlertPending: true,
    taskId: task.id,
    fromTaskAutoFilled: true,
    officeId: existing.officeId ?? task.officeId ?? resolvedOffice?.id,
    officeName: existing.officeName ?? task.officeName ?? resolvedOffice?.officeName,
    productRecoveryDate:
      (task.productRecoveryDate ? formatPortalDate(task.productRecoveryDate) : '') ||
      existing.productRecoveryDate,
    ...(isTurnOff
      ? {
          reconnectMonth: task.reconnectMonth ?? existing.reconnectMonth,
          reconnectCallDate: formattedReconnectDate || undefined,
          reconnectCallCompleted: false,
        }
      : {
          reconnectMonth: undefined,
          reconnectCallDate: undefined,
          reconnectCallCompleted: undefined,
        }),
    updatedAt: new Date().toISOString(),
  };
}

export interface ProductEquipmentSummaryStatus {
  label: 'All Collected' | 'Partially Collected' | 'Pending Collection';
  tone: 'emerald' | 'blue' | 'amber';
  collectedCount: number;
}

export function getProductEquipmentSummaryStatus(
  record: Pick<ProductCollectionRecord, 'onu' | 'fiber' | 'tj' | 'adapter'>
): ProductEquipmentSummaryStatus {
  const fields = [record.onu, record.fiber, record.tj, record.adapter];
  const collectedCount = fields.filter((v) => !isEquipmentPending(v)).length;
  if (collectedCount === 4) {
    return { label: 'All Collected', tone: 'emerald', collectedCount };
  }
  if (collectedCount > 0) {
    return { label: 'Partially Collected', tone: 'blue', collectedCount };
  }
  return { label: 'Pending Collection', tone: 'amber', collectedCount: 0 };
}

/**
 * Applies inline edits (ONU, Fiber, TJ, Adapter, Reason for Leaving / Status, Line Category, Remarks)
 * from the Duplicate Warning popup directly onto an existing monthly Product Collection record.
 */
export function applyDuplicatePatchToProductRecord(
  existing: ProductCollectionRecord,
  patch: DuplicateResolutionPatch
): ProductCollectionRecord {
  const nextReason = patch.reasonForLeaving.trim();
  const nextRemarks = patch.remarks.trim();
  const nextLineCategory = patch.lineCategory.trim();
  const nextOpenBy = patch.openBy?.trim();
  const turnOffActive = isTurnOffReason(nextReason);

  return {
    ...existing,
    onu: patch.onu.trim() || existing.onu,
    fiber: patch.fiber.trim() || existing.fiber,
    tj: patch.tj.trim() || existing.tj,
    adapter: patch.adapter.trim() || existing.adapter,
    reasonForLeaving: nextReason,
    lineCategory: nextLineCategory || existing.lineCategory,
    remarks: nextRemarks,
    openBy: nextOpenBy || existing.openBy,
    reconnectMonth: turnOffActive ? existing.reconnectMonth : undefined,
    reconnectCallDate: turnOffActive ? existing.reconnectCallDate : undefined,
    reconnectCallCompleted: turnOffActive
      ? existing.reconnectCallCompleted
      : undefined,
    updatedAt: new Date().toISOString(),
  };
}

/**
 * Merges updated values from an incoming Product Collection entry into an existing record
 * on the target month sheet, preserving the existing ID, Month, and S/L No.
 */
export function mergeProductIntoExisting(
  existing: ProductCollectionRecord,
  incoming: ProductCollectionRecord
): ProductCollectionRecord {
  const preferNonEmpty = (nextVal: string, prevVal: string) =>
    nextVal && nextVal.trim() ? nextVal.trim() : prevVal;

  const preferEquipment = (nextVal: string, prevVal: string) => {
    if (!nextVal || !nextVal.trim()) return prevVal;
    if (nextVal.trim().toLowerCase() === 'pending' && prevVal && !isEquipmentPending(prevVal)) {
      return prevVal;
    }
    return nextVal.trim();
  };

  const mergedReason = preferNonEmpty(incoming.reasonForLeaving, existing.reasonForLeaving);
  const turnOffActive = isTurnOffReason(mergedReason);

  return {
    ...existing,
    userName: preferNonEmpty(incoming.userName, existing.userName),
    userId: preferNonEmpty(incoming.userId, existing.userId),
    userAddress: preferNonEmpty(incoming.userAddress, existing.userAddress),
    mobileNumber: preferNonEmpty(incoming.mobileNumber, existing.mobileNumber),
    plan: preferNonEmpty(incoming.plan, existing.plan),
    reasonForLeaving: mergedReason,
    lineCategory: preferNonEmpty(incoming.lineCategory, existing.lineCategory),
    endDate: preferNonEmpty(incoming.endDate, existing.endDate),
    openingDate: preferNonEmpty(incoming.openingDate, existing.openingDate),
    onuSerialNo: preferNonEmpty(incoming.onuSerialNo, existing.onuSerialNo),
    onu: preferEquipment(incoming.onu, existing.onu),
    fiber: preferEquipment(incoming.fiber, existing.fiber),
    tj: preferEquipment(incoming.tj, existing.tj),
    adapter: preferEquipment(incoming.adapter, existing.adapter),
    remarks: preferNonEmpty(incoming.remarks, existing.remarks),
    inputBy: preferNonEmpty(incoming.inputBy, existing.inputBy),
    openBy: preferNonEmpty(incoming.openBy, existing.openBy),
    assignedUserId: incoming.assignedUserId ?? existing.assignedUserId,
    assignedUserName: incoming.assignedUserName ?? existing.assignedUserName,
    reconnectMonth: turnOffActive
      ? incoming.reconnectMonth ?? existing.reconnectMonth
      : undefined,
    reconnectCallDate: turnOffActive
      ? incoming.reconnectCallDate ?? existing.reconnectCallDate
      : undefined,
    reconnectCallCompleted: turnOffActive
      ? existing.reconnectCallCompleted ?? false
      : undefined,
    updatedAt: new Date().toISOString(),
  };
}

const PRODUCT_HEADER_ALIASES: Record<string, string> = {
  slno: 'slNo',
  sl: 'slNo',
  sn: 'slNo',
  serialno: 'slNo',
  username: 'userName',
  customername: 'userName',
  name: 'userName',
  userid: 'userId',
  pppoeusername: 'userId',
  login: 'userId',
  useraddress: 'userAddress',
  address: 'userAddress',
  mobilenumber: 'mobileNumber',
  mobile: 'mobileNumber',
  phone: 'mobileNumber',
  plan: 'plan',
  package: 'plan',
  reasonforleaving: 'reasonForLeaving',
  reason: 'reasonForLeaving',
  linecategory: 'lineCategory',
  enddate: 'endDate',
  openingdate: 'openingDate',
  onuserialno: 'onuSerialNo',
  onuserial: 'onuSerialNo',
  onu: 'onu',
  fiber: 'fiber',
  tj: 'tj',
  adapter: 'adapter',
  remarks: 'remarks',
  inputby: 'inputBy',
  openby: 'openBy',
};

const PRODUCT_FIELD_LABELS: Record<string, string> = {
  slNo: 'S/L No',
  userName: 'User Name',
  userId: 'User ID',
  userAddress: 'User Address',
  mobileNumber: 'Mobile Number',
  plan: 'Plan',
  reasonForLeaving: 'Reason for Leaving',
  lineCategory: 'Line Category',
  endDate: 'End Date',
  openingDate: 'Opening Date',
  onuSerialNo: 'ONU Serial No.',
  onu: 'ONU',
  fiber: 'Fiber',
  tj: 'TJ',
  adapter: 'Adapter',
  remarks: 'Remarks',
  inputBy: 'Input By',
  openBy: 'Open By',
};

function scoreProductHeaderRow(row: unknown[]): number {
  if (!Array.isArray(row)) return 0;
  const seen = new Set<string>();
  for (const cell of row) {
    const field = PRODUCT_HEADER_ALIASES[normalizeHeaderKey(cell)];
    if (field) seen.add(field);
  }
  return seen.size;
}

/**
 * Parses an Excel/CSV Product Collection upload sheet for `targetMonth`.
 * - Strictly enforces Username (`User ID`) uniqueness — `Cust ID` is ignored for duplicate checks.
 * - Flags in-file duplicate `User ID`s, same-month duplicates (`sameMonthDuplicates`), and
 *   cross-month duplicates (`otherMonthConflicts`, e.g., user worked in Jan when uploading to Dec).
 */
export function parseProductCollectionUploadSheet(
  workbook: XLSX.WorkBook,
  existingRecords: ProductCollectionRecord[],
  targetMonth: MonthKey,
  inputBy: string,
  users: UserAccount[] = []
): ParsedProductCollectionUpload {
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
    blankrows: true,
  });

  let headerIndex = 0;
  let bestScore = -1;
  const scanLimit = Math.min(matrix.length, 6);
  for (let i = 0; i < scanLimit; i += 1) {
    const score = scoreProductHeaderRow(matrix[i] ?? []);
    if (score > bestScore) {
      bestScore = score;
      headerIndex = i;
    }
  }

  const headerRow = matrix[headerIndex] ?? [];
  const colIndexToField = new Map<number, string>();
  const matchedHeadersSet = new Set<string>();
  const unmatchedSheetHeaders: string[] = [];

  headerRow.forEach((rawHeader, idx) => {
    const label = String(rawHeader ?? '').trim();
    if (!label) return;
    const normKey = normalizeHeaderKey(label);
    let field = PRODUCT_HEADER_ALIASES[normKey];
    const isExactSingleWordUsername = label.toLowerCase() === 'username';
    if (normKey === 'username' && !isExactSingleWordUsername) {
      field = 'userName';
    }
    if (field) {
      colIndexToField.set(idx, field);
      matchedHeadersSet.add(PRODUCT_FIELD_LABELS[field] ?? label);
    } else {
      unmatchedSheetHeaders.push(label);
    }
  });

  // If no explicit "User ID" column exists, map single-word "Username" column strictly to userId
  const hasExplicitUserId = Array.from(colIndexToField.values()).includes('userId');
  if (!hasExplicitUserId) {
    headerRow.forEach((rawHeader, idx) => {
      const label = String(rawHeader ?? '').trim();
      if (label.toLowerCase() === 'username') {
        colIndexToField.set(idx, 'userId');
        matchedHeadersSet.add('User ID');
      }
    });
  }

  const seenInFileLower = new Set<string>();
  const inFileDuplicateUserIds: string[] = [];
  const cleanImports: ProductCollectionRecord[] = [];
  const sameMonthDuplicates: ParsedProductCollectionUpload['sameMonthDuplicates'] = [];
  const otherMonthConflicts: ParsedProductCollectionUpload['otherMonthConflicts'] = [];
  let skippedMissingUserId = 0;
  let totalDataRows = 0;

  const targetMonthExisting = existingRecords.filter((r) => r.month === targetMonth);
  let nextSl = getNextSerialNumber(targetMonthExisting);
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

    // Strictly use User ID / Username (never Cust ID)
    const rawUserId = String(mapped.userId ?? '').trim();
    if (!rawUserId) {
      skippedMissingUserId += 1;
      continue;
    }

    const normUserId = rawUserId.toLowerCase();
    if (seenInFileLower.has(normUserId)) {
      inFileDuplicateUserIds.push(rawUserId);
      continue;
    }
    seenInFileLower.add(normUserId);

    const openByName = String(mapped.openBy ?? '').trim();
    const matchedStaff = openByName
      ? users.find((u) => u.name.trim().toLowerCase() === openByName.toLowerCase())
      : undefined;
    const parsedSl = parseNumericCell(mapped.slNo);

    const candidate: ProductCollectionRecord = {
      id: `pc-${targetMonth.toLowerCase()}-imp-${baseTs}-${rowIdx}`,
      month: targetMonth,
      slNo: parsedSl > 0 ? parsedSl : nextSl,
      userName: String(mapped.userName ?? '').trim() || rawUserId,
      userId: rawUserId,
      userAddress: String(mapped.userAddress ?? '').trim(),
      mobileNumber: formatBangladeshMobile(mapped.mobileNumber),
      plan: String(mapped.plan ?? '').trim() || 'Unspecified',
      reasonForLeaving: String(mapped.reasonForLeaving ?? '').trim(),
      lineCategory: String(mapped.lineCategory ?? '').trim(),
      endDate: formatDateCell(mapped.endDate),
      openingDate: formatDateCell(mapped.openingDate),
      onuSerialNo: String(mapped.onuSerialNo ?? '').trim(),
      onu: String(mapped.onu ?? '').trim() || 'Pending',
      fiber: String(mapped.fiber ?? '').trim() || 'Pending',
      tj: String(mapped.tj ?? '').trim() || 'Pending',
      adapter: String(mapped.adapter ?? '').trim() || 'Pending',
      remarks: String(mapped.remarks ?? '').trim(),
      inputBy: String(mapped.inputBy ?? '').trim() || inputBy,
      openBy: openByName,
      assignedUserId: matchedStaff?.id,
      assignedUserName: openByName || undefined,
      updatedAt: new Date().toISOString(),
    };

    const dupLookup = findProductUsernameDuplicates(
      existingRecords,
      rawUserId,
      targetMonth
    );

    if (dupLookup.sameMonthMatch) {
      sameMonthDuplicates.push({
        incoming: candidate,
        existing: dupLookup.sameMonthMatch,
      });
    } else if (dupLookup.otherMonthMatches.length > 0) {
      otherMonthConflicts.push({
        incoming: candidate,
        otherMonthMatches: dupLookup.otherMonthMatches,
      });
    } else {
      cleanImports.push(candidate);
      nextSl += 1;
    }
  }

  return {
    headerRowNumber: headerIndex + 1,
    matchedHeaders: Array.from(matchedHeadersSet),
    unmatchedSheetHeaders,
    cleanImports,
    sameMonthDuplicates,
    otherMonthConflicts,
    inFileDuplicateUserIds,
    skippedMissingUserId,
    totalDataRows,
  };
}

export function createProductCollectionUploadTemplateWorkbook(
  month: MonthKey = 'Dec'
): XLSX.WorkBook {
  const rows: (string | number)[][] = [
    [...PRODUCT_COLLECTION_HEADERS],
    [
      1,
      'Sample Customer',
      'ff_sample01',
      'House 12, Road 4, Uttara',
      '01711-000111',
      '20 Mbps Bronze',
      'Shifted Location',
      'Fiber',
      '15 December 2026',
      '',
      'ZTEGC901A999',
      'Pending',
      'Pending',
      'Pending',
      'Pending',
      'Sample upload row',
      'Tanvir Rahman',
      'Hasan Mahmud',
    ],
  ];
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet['!cols'] = PRODUCT_COLLECTION_HEADERS.map((h) => ({
    wch: Math.max(14, h.length + 4),
  }));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, month);
  return workbook;
}

export interface ProductEquipmentMicroStatus {
  label: string;
  hasCollected: boolean;
  onuCollected: boolean;
  fiberCollected: boolean;
  latestMonth: MonthKey;
}

/**
 * Finds all Product Collection rows (Jan-Dec) matching a Phone Call subscriber username (case-insensitive).
 * Results are ordered with most recent month first (Dec -> Jan).
 */
export function findProductMatchesByUsername(
  products: ProductCollectionRecord[],
  username: string
): ProductCollectionRecord[] {
  const target = username.trim().toLowerCase();
  if (!target) return [];
  return products
    .filter((p) => p.userId.trim().toLowerCase() === target)
    .sort((a, b) => MONTHS.indexOf(b.month) - MONTHS.indexOf(a.month));
}

/**
 * Summarizes ONU / Fiber collection status for a matched Product Collection subscriber
 * to display a compact badge beneath Username in the Phone Call queue.
 */
export function getProductEquipmentMicroStatus(
  matches: ProductCollectionRecord[]
): ProductEquipmentMicroStatus | null {
  if (!matches || matches.length === 0) return null;
  const primary = matches[0];
  const onuCollected = matches.some((m) => !isEquipmentPending(m.onu));
  const fiberCollected = matches.some((m) => !isEquipmentPending(m.fiber));

  const collectedParts: string[] = [];
  if (onuCollected) collectedParts.push('ONU Collected');
  if (fiberCollected) collectedParts.push('Fiber Collected');

  if (collectedParts.length > 0) {
    return {
      label: collectedParts.join(' · '),
      hasCollected: true,
      onuCollected,
      fiberCollected,
      latestMonth: primary.month,
    };
  }

  return {
    label: `In Collection (${primary.month}) · Pending`,
    hasCollected: false,
    onuCollected: false,
    fiberCollected: false,
    latestMonth: primary.month,
  };
}
