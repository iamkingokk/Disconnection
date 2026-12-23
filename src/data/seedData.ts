import {
  ALL_PERMISSIONS,
  AppsScriptConnection,
  CallLogEntry,
  MonthKey,
  MonthLockSetting,
  NotificationItem,
  OfficeSequenceRule,
  PhoneCallRecord,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
  TaskItem,
  UserAccount,
} from '../types/portal';
import { createDefaultMonthLocks } from '../utils/portalLogic';

export const DEFAULT_CATEGORIES: SystemCategories = {
  plans: [
    '10 Mbps Home',
    '20 Mbps Bronze',
    '30 Mbps Silver',
    '50 Mbps Gold',
    '80 Mbps Platinum',
    '100 Mbps Corporate',
  ],
  reasonsForLeaving: [
    'Turn Off',
    'Shifted Location',
    'Speed Issue',
    'High Price',
    'Switched Provider',
    'Temporary Hold',
    'Financial Issue',
    'Poor Support',
  ],
  lineCategories: ['Fiber', 'Fiber Console', 'CAT', 'CAT Console'],
  openByStaff: [
    'Hasan Mahmud',
    'Kamrul Islam',
    'Sajjad Hossain',
    'Mehedi Hasan',
    'Tariqul Islam',
  ],
  callReasons: [
    'No Response',
    'Follow Up Call',
    'Will Pay Soon',
    'Promised Today',
    'Number Switched Off',
    'Shifted House',
    'Discontinue Requested',
    'Billing Dispute',
  ],
  equipmentStatuses: ['Pending', 'Collected', 'Opened', 'Damaged', 'N/A'],
  callReasonRules: {
    'No Response': 'require_second_call',
    'Follow Up Call': 'require_second_call',
  },
};

export const DEFAULT_ROLES: RoleDefinition[] = [
  {
    id: 'role-super-admin',
    name: 'Super Admin',
    description: 'Full control across Dashboard, Jan-Dec Collection, Phone Call, Roles, Categories, and Google Apps Script APIs.',
    permissions: ALL_PERMISSIONS.map((p) => p.key),
  },
  {
    id: 'role-ops-manager',
    name: 'Operations Manager',
    description: 'Oversees Product Collection, Open By technician assignment, Phone Call desk, and Excel exports.',
    permissions: [
      'view_dashboard',
      'add_product',
      'edit_product',
      'update_open_by',
      'manage_pending_products',
      'log_phone_call',
      'add_phone_customer',
      'manage_tasks',
      'view_call_report',
      'manage_month_locks',
      'export_excel',
      'manage_categories',
      'sync_sheets',
    ],
  },
  {
    id: 'role-call-agent',
    name: 'Call Center Agent',
    description: 'Logs 1st/2nd call remarks on Expired and Lock accounts, marks Done to Task List, and views call reports.',
    permissions: [
      'view_dashboard',
      'log_phone_call',
      'add_phone_customer',
      'view_call_report',
      'export_excel',
    ],
  },
  {
    id: 'role-field-tech',
    name: 'Field Technician',
    description: 'Updates ONU/Fiber collection progress and Open By status on assigned Product Collection entries.',
    permissions: ['view_dashboard', 'edit_product', 'update_open_by'],
  },
];

export const DEFAULT_OFFICE_SEQUENCES: OfficeSequenceRule[] = [];

export const DEFAULT_USERS: UserAccount[] = [
  {
    id: 'usr-1',
    name: 'Tanvir Rahman',
    email: 'tanvir@fiberflow.net',
    roleId: 'role-super-admin',
    department: 'Operations HQ',
    active: true,
  },
  {
    id: 'usr-2',
    name: 'Nusrat Jahan',
    email: 'nusrat@fiberflow.net',
    roleId: 'role-call-agent',
    department: 'Call Desk',
    active: true,
  },
  {
    id: 'usr-3',
    name: 'Rafiq Ahmed',
    email: 'rafiq@fiberflow.net',
    roleId: 'role-ops-manager',
    department: 'Operations',
    active: true,
  },
  {
    id: 'usr-4',
    name: 'Hasan Mahmud',
    email: 'hasan@fiberflow.net',
    roleId: 'role-field-tech',
    department: 'Field Team',
    active: true,
  },
  {
    id: 'usr-5',
    name: 'Sadman Sakib',
    email: 'sadman@fiberflow.net',
    roleId: 'role-call-agent',
    department: 'Call Desk',
    active: true,
  },
];

export const DEFAULT_MONTH_LOCKS: Record<MonthKey, MonthLockSetting> =
  createDefaultMonthLocks();

export const DEFAULT_CONNECTIONS: AppsScriptConnection[] = [
  {
    id: 'conn-unified',
    name: 'FiberFlow Master Google Sheet (Single Workbook)',
    target: 'unified',
    webAppUrl: '',
    sheetIdOrNote:
      'Single Google Sheet containing Phone Call, Task List, Jan–Dec (Product Collection) & Call_Logs tabs',
    autoSync: true,
    status: 'unconfigured',
    lastMessage:
      'Paste your single deployed Google Apps Script Web App URL here to sync Phone Call, Task List & Jan–Dec Product Collection.',
  },
];

export const SEED_PRODUCTS: ProductCollectionRecord[] = [];

export const SEED_PHONE_CALLS: PhoneCallRecord[] = [];

export const SEED_TASKS: TaskItem[] = [];

export const SEED_CALL_LOGS: CallLogEntry[] = [];

export const SEED_NOTIFICATIONS: NotificationItem[] = [];
