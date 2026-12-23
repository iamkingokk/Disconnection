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
  custId?: string;
  taskId?: string;
  assignedUserId?: string;
  assignedUserName?: string;
  assignedBy?: string;
  assignedAt?: string;
  taskAlertPending?: boolean;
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
  // Manual Task List Product Recovery / Open reminder date
  productRecoveryDate?: string;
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
  productRecoveryDate?: string;
  isManualTask?: boolean;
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
  | 'view_phone_call'
  | 'add_phone_customer'
  | 'log_phone_call'
  | 'view_task_list'
  | 'add_task'
  | 'manage_tasks'
  | 'view_product_collection'
  | 'add_product'
  | 'edit_product'
  | 'update_open_by'
  | 'manage_month_locks'
  | 'view_pending_products'
  | 'manage_pending_products'
  | 'view_call_reminders'
  | 'edit_call_reminders'
  | 'view_call_report'
  | 'export_excel'
  | 'sync_sheets'
  | 'view_settings'
  | 'manage_categories'
  | 'manage_roles';

export const ALL_PERMISSIONS: { key: PermissionKey; label: string; group: string }[] = [
  { key: 'view_dashboard', label: 'View Dashboard Analytics', group: 'Dashboard' },
  { key: 'view_phone_call', label: 'View Phone Call Page', group: 'Phone Call' },
  { key: 'add_phone_customer', label: 'Upload Phone Call Billing Sheets', group: 'Phone Call' },
  { key: 'log_phone_call', label: 'Edit / Log Calls & Mark Done', group: 'Phone Call' },
  { key: 'view_task_list', label: 'View Task List Page', group: 'Task List' },
  { key: 'add_task', label: 'Add Customer Manually to Task List', group: 'Task List' },
  { key: 'manage_tasks', label: 'Edit / Assign Tasks to Collection', group: 'Task List' },
  { key: 'view_product_collection', label: 'View Product Collection Sheets', group: 'Product Collection' },
  { key: 'add_product', label: 'Add / Upload Product Collection Rows', group: 'Product Collection' },
  { key: 'edit_product', label: 'Edit Product Collection Rows', group: 'Product Collection' },
  { key: 'update_open_by', label: 'Quick Edit Open By & Equipment Status', group: 'Product Collection' },
  { key: 'manage_month_locks', label: 'Manage 1–31 Month Locks & Controllers', group: 'Product Collection' },
  { key: 'view_pending_products', label: 'View Pending Product Page', group: 'Pending Product' },
  { key: 'manage_pending_products', label: 'Edit / Call & Update Pending Product', group: 'Pending Product' },
  { key: 'view_call_reminders', label: 'View Call Reminders Page', group: 'Call Reminders' },
  { key: 'edit_call_reminders', label: 'Edit / Complete Reminder Calls', group: 'Call Reminders' },
  { key: 'view_call_report', label: 'View Monthly Call Report', group: 'Call Report' },
  { key: 'export_excel', label: 'Export Excel Workbooks', group: 'Call Report' },
  { key: 'sync_sheets', label: 'View & Sync Google Sheet API', group: 'Google Sheet API' },
  { key: 'view_settings', label: 'View Settings Options', group: 'Settings' },
  { key: 'manage_categories', label: 'Edit Dropdown Categories & Reason Rules', group: 'Settings' },
  { key: 'manage_roles', label: 'Edit User Control & Role Permissions', group: 'Settings' },
];

export interface PagePermissionRow {
  pageId: NavTab;
  pageLabel: string;
  viewKey?: PermissionKey;
  addKey?: PermissionKey;
  editKey?: PermissionKey;
  extraKeys?: { key: PermissionKey; label: string }[];
  note?: string;
}

export const PAGE_PERMISSION_MATRIX: PagePermissionRow[] = [
  {
    pageId: 'dashboard',
    pageLabel: 'Dashboard',
    viewKey: 'view_dashboard',
  },
  {
    pageId: 'phone_call',
    pageLabel: 'Phone Call',
    viewKey: 'view_phone_call',
    addKey: 'add_phone_customer',
    editKey: 'log_phone_call',
  },
  {
    pageId: 'task_list',
    pageLabel: 'Task List',
    viewKey: 'view_task_list',
    addKey: 'add_task',
    editKey: 'manage_tasks',
  },
  {
    pageId: 'product_collection',
    pageLabel: 'Product Collection',
    viewKey: 'view_product_collection',
    addKey: 'add_product',
    editKey: 'edit_product',
    extraKeys: [
      { key: 'update_open_by', label: 'Open By / Status' },
      { key: 'manage_month_locks', label: '1–31 Locks' },
    ],
    note: 'Delete permanently disabled for all roles',
  },
  {
    pageId: 'pending_product',
    pageLabel: 'Pending Product',
    viewKey: 'view_pending_products',
    editKey: 'manage_pending_products',
  },
  {
    pageId: 'call_reminders',
    pageLabel: 'Call Reminders',
    viewKey: 'view_call_reminders',
    editKey: 'edit_call_reminders',
  },
  {
    pageId: 'call_report',
    pageLabel: 'Call Report',
    viewKey: 'view_call_report',
    extraKeys: [{ key: 'export_excel', label: 'Export Excel' }],
  },
  {
    pageId: 'google_sheet_api',
    pageLabel: 'Google Sheet API',
    viewKey: 'sync_sheets',
  },
  {
    pageId: 'settings',
    pageLabel: 'Settings',
    viewKey: 'view_settings',
    editKey: 'manage_categories',
    extraKeys: [{ key: 'manage_roles', label: 'Users & Roles' }],
  },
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
  passwordHash?: string;
}

export interface TaskAssignmentMessage {
  id: string;
  recipientUserId: string;
  recipientUserName: string;
  assignedBy: string;
  customerName: string;
  custId: string;
  username: string;
  reason: string;
  targetMonth: MonthKey;
  plan: string;
  mobileNumber: string;
  productId: string;
  createdAt: string;
  read: boolean;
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
