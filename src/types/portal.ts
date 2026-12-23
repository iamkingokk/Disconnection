export const MONTHS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export type MonthKey = (typeof MONTHS)[number];

export const PRODUCT_COLLECTION_HEADERS = [
  'S/L No',
  'User Name',
  'User ID',
  'User Address',
  'Mobile Number',
  'Plan',
  'Reason for Leaving',
  'Line Category',
  'End Date',
  'Opening Date',
  'ONU Serial No.',
  'ONU',
  'Fiber',
  'TJ',
  'Adapter',
  'Remarks',
  'Input By',
  'Open By',
] as const;

export const PHONE_CALL_SHEET_HEADERS = [
  'SN',
  'Cust ID',
  'Username',
  'Name',
  'Package',
  'Balance',
  'Exp Date',
  'Last Logout',
  'Mobile',
  'Created',
  'Status',
  'Flat/Level',
  'House',
  'Road',
  'Area',
  'IP',
  'POP',
  'Group',
  'Net Bill',
  'VLAN/Box',
  'NID',
  'Email',
  'Discount',
  'Bill Cycle',
  'Remarks',
  'DoB',
  'Used Months',
  'District',
  'Thana',
] as const;

export const PHONE_CALL_EXPORT_HEADERS = [
  'Call By',
  'SN',
  'Cust ID',
  'Username',
  'Name',
  'Mobile',
  'Balance',
  'EXP Date',
  'Address',
  'Status',
  '1st Call Remarks',
  '2nd Call Remarks',
  'Reason',
] as const;

export type PhoneCallStatus = 'Expired' | 'Lock';

export interface ProductCollectionRecord {
  id: string;
  month: MonthKey;
  slNo: number;
  userName: string;
  userId: string;
  userAddress: string;
  mobileNumber: string;
  plan: string;
  reasonForLeaving: string;
  lineCategory: string;
  endDate: string;
  openingDate: string;
  onuSerialNo: string;
  onu: string; // Pending | Collected | Opened | N/A | Damaged
  fiber: string; // Pending | Collected | Opened | N/A | Damaged
  tj: string; // Pending | Collected | N/A | Damaged
  adapter: string; // Pending | Collected | N/A | Damaged
  remarks: string;
  inputBy: string;
  openBy: string;
  updatedAt: string;
  // Workflow & month-lock ownership fields
  taskId?: string;
  assignedUserId?: string;
  assignedUserName?: string;
  fromTaskAutoFilled?: boolean;
  // Branch office scoping
  officeId?: string;
  officeName?: string;
  // Turn Off reconnection scheduling
  reconnectMonth?: MonthKey;
  reconnectCallDate?: string;
  reconnectCallCompleted?: boolean;
  // Pending Product follow-up call tracking
  pendingCallBy?: string;
  pendingCallRemarks?: string;
  pendingLastCalledAt?: string;
  pendingFollowUpDate?: string;
}

export interface PhoneCallRecord {
  id: string;
  sn: number;
  custId: string;
  username: string;
  name: string;
  packageName: string;
  balance: number;
  expDate: string;
  lastLogout: string;
  mobile: string;
  created: string;
  status: PhoneCallStatus;
  flatLevel: string;
  house: string;
  road: string;
  area: string;
  ip: string;
  pop: string;
  group: string;
  netBill: number;
  vlanBox: string;
  nid: string;
  email: string;
  discount: number;
  billCycle: string;
  remarks: string;
  dob: string;
  usedMonths: number;
  district: string;
  thana: string;
  // Call desk working fields
  month?: MonthKey;
  address: string;
  callBy: string;
  callByUserId?: string;
  firstCallRemarks: string;
  secondCallRemarks: string;
  reason: string;
  lastCalledAt?: string;
  // No Response / Follow-Up Call persistent alert fields
  needsRecall?: boolean;
  followUpDate?: string; // YYYY-MM-DD
  followUpResolved?: boolean;
  // Workflow Stage 1 -> Stage 2 (Task List) & active queue removal
  doneForTask?: boolean;
  doneAt?: string;
  taskId?: string;
  archivedFromQueue?: boolean;
  markedActiveOutside?: boolean;
}

export interface CallLogEntry {
  id: string;
  phoneCallId: string;
  username: string;
  customerName: string;
  mobile: string;
  status: PhoneCallStatus;
  callBy: string;
  callByUserId?: string;
  reason: string;
  firstCallRemarks: string;
  secondCallRemarks: string;
  calledAt: string;
  month: MonthKey;
  year: number;
}

export type TaskStatus = 'pending_assignment' | 'assigned_to_collection';

export interface TaskItem {
  id: string;
  phoneCallId: string;
  sn: number;
  custId: string;
  username: string;
  name: string;
  mobile: string;
  address: string;
  packagePlan: string;
  officeId?: string;
  officeName?: string;
  callStatus: PhoneCallStatus;
  callReason: string;
  callRemarks: string;
  callBy: string;
  callByUserId?: string;
  calledAt: string;
  createdAt: string;
  status: TaskStatus;
  assignedUserId?: string;
  assignedUserName?: string;
  targetMonth?: MonthKey;
  assignedAt?: string;
  assignedBy?: string;
  productCollectionId?: string;
  reasonForLeaving?: string;
  reconnectMonth?: MonthKey;
  reconnectCallDate?: string;
}

export interface DuplicateResolutionPatch {
  onu: string;
  fiber: string;
  tj: string;
  adapter: string;
  reasonForLeaving: string;
  lineCategory: string;
  remarks: string;
  openBy?: string;
}

export type MonthLockMode = 'auto' | 'locked' | 'unlocked';

export interface MonthLockSetting {
  month: MonthKey;
  mode: MonthLockMode;
  assignedControllerUserId?: string;
  assignedControllerName?: string;
}

export type PermissionKey =
  | 'view_dashboard'
  | 'add_product'
  | 'edit_product'
  | 'delete_product'
  | 'update_open_by'
  | 'manage_pending_products'
  | 'log_phone_call'
  | 'add_phone_customer'
  | 'manage_tasks'
  | 'view_call_report'
  | 'manage_month_locks'
  | 'export_excel'
  | 'manage_categories'
  | 'manage_roles'
  | 'sync_sheets';

export const ALL_PERMISSIONS: { key: PermissionKey; label: string; group: string }[] = [
  { key: 'view_dashboard', label: 'View Dashboard Analytics', group: 'General' },
  { key: 'log_phone_call', label: 'Log Calls & Mark Done to Task List', group: 'Phone Call' },
  { key: 'add_phone_customer', label: 'Upload / Add Phone Call Customers', group: 'Phone Call' },
  { key: 'manage_tasks', label: 'Assign Tasks & Send to Product Collection', group: 'Task List' },
  { key: 'add_product', label: 'Create Product Collection Entries', group: 'Product Collection' },
  { key: 'edit_product', label: 'Edit Product Collection Post-Plan Fields', group: 'Product Collection' },
  { key: 'delete_product', label: 'Delete Product Collection Entry', group: 'Product Collection' },
  { key: 'update_open_by', label: 'Update Open By & Equipment Status', group: 'Product Collection' },
  { key: 'manage_pending_products', label: 'Pending Product Access (Call & Update Status)', group: 'Product Collection' },
  { key: 'manage_month_locks', label: 'Manage 1–31 Month Locks & Controllers', group: 'Product Collection' },
  { key: 'view_call_report', label: 'View Monthly Call Reports', group: 'Reports' },
  { key: 'export_excel', label: 'Export Excel Workbooks', group: 'Reports' },
  { key: 'manage_categories', label: 'Edit & Manage Dropdown Categories', group: 'Settings' },
  { key: 'manage_roles', label: 'User Control, Roles & Permissions', group: 'Settings' },
  { key: 'sync_sheets', label: 'Sync Google Apps Script APIs', group: 'Integrations' },
];

export interface RoleDefinition {
  id: string;
  name: string;
  description: string;
  permissions: PermissionKey[];
}

export type OfficeBadgeColor = 'blue' | 'emerald' | 'violet' | 'amber' | 'rose' | 'cyan';

export interface OfficeSequenceRule {
  id: string;
  officeName: string;
  startCustId: number;
  endCustId: number;
  assignedUserIds: string[];
  color: OfficeBadgeColor;
}

export interface UserAccount {
  id: string;
  name: string;
  email: string;
  roleId: string;
  department: string;
  active: boolean;
  customPermissions?: PermissionKey[];
  assignedOfficeId?: string;
}

export type ReasonDoneRule = 'allow_anytime' | 'require_second_call' | 'block_done';

export interface SystemCategories {
  plans: string[];
  reasonsForLeaving: string[];
  lineCategories: string[];
  openByStaff: string[];
  callReasons: string[];
  equipmentStatuses: string[];
  callReasonRules?: Record<string, ReasonDoneRule>;
}

export type SheetConnectionTarget =
  | 'product_collection'
  | 'phone_call'
  | 'task_list'
  | 'unified';

export interface AppsScriptConnection {
  id: string;
  name: string;
  target: SheetConnectionTarget;
  webAppUrl: string;
  sheetIdOrNote: string;
  autoSync: boolean;
  lastSyncedAt?: string;
  status: 'unconfigured' | 'connected' | 'error';
  lastMessage?: string;
}

export type NotificationCategory =
  | 'phone_call'
  | 'task_list'
  | 'product_collection'
  | 'system';

export interface NotificationItem {
  id: string;
  category: NotificationCategory;
  actorName: string;
  title: string;
  detail: string;
  timestamp: string;
  read: boolean;
  targetUser?: string;
  reason?: string;
  callDate?: string;
}

export type NavTab =
  | 'dashboard'
  | 'phone_call'
  | 'task_list'
  | 'product_collection'
  | 'pending_product'
  | 'call_reminders'
  | 'call_report'
  | 'google_sheet_api'
  | 'settings';
