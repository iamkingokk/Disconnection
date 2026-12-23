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
      'view_phone_call',
      'add_phone_customer',
      'log_phone_call',
      'view_task_list',
      'add_task',
      'manage_tasks',
      'view_product_collection',
      'add_product',
      'edit_product',
      'update_open_by',
      'manage_month_locks',
      'view_pending_products',
      'manage_pending_products',
      'view_call_reminders',
      'edit_call_reminders',
      'view_call_report',
      'export_excel',
      'view_settings',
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
      'view_phone_call',
      'add_phone_customer',
      'log_phone_call',
      'view_call_reminders',
      'edit_call_reminders',
      'view_call_report',
      'export_excel',
    ],
  },
  {
    id: 'role-field-tech',
    name: 'Field Technician',
    description: 'Updates ONU/Fiber collection progress and Open By status on assigned Product Collection entries.',
    permissions: [
      'view_dashboard',
      'view_product_collection',
      'edit_product',
      'update_open_by',
    ],
  },
];

export const DEFAULT_OFFICE_SEQUENCES: OfficeSequenceRule[] = [];

export const FIXED_ADMIN_ACCOUNT: UserAccount = {
  id: 'usr-1',
  name: 'Abu Bakkar',
  email: 'abu@speednet',
  roleId: 'role-super-admin',
  department: 'IT',
  active: true,
};

export function isFixedAdminUser(
  user?: Pick<UserAccount, 'id' | 'email'> | null
): boolean {
  if (!user) return false;
  return (
    user.id === FIXED_ADMIN_ACCOUNT.id ||
    user.email.trim().toLowerCase() === FIXED_ADMIN_ACCOUNT.email.toLowerCase()
  );
}

export function ensureFixedAdminUser(users: UserAccount[]): UserAccount[] {
  const existingMatches = users.filter((u) => isFixedAdminUser(u));
  const preservedHash = existingMatches.find((u) => u.passwordHash)?.passwordHash;
  const fixedAdmin: UserAccount = {
    id: FIXED_ADMIN_ACCOUNT.id,
    name: FIXED_ADMIN_ACCOUNT.name,
    email: FIXED_ADMIN_ACCOUNT.email,
    roleId: FIXED_ADMIN_ACCOUNT.roleId,
    department: FIXED_ADMIN_ACCOUNT.department,
    active: true,
    ...(preservedHash ? { passwordHash: preservedHash } : {}),
  };
  const others = users.filter((u) => !isFixedAdminUser(u));
  return [fixedAdmin, ...others];
}

export const DEFAULT_USERS: UserAccount[] = [
  { ...FIXED_ADMIN_ACCOUNT },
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

const ENV_VITE_GAS_URL =
  typeof import.meta !== 'undefined' &&
  typeof import.meta.env !== 'undefined' &&
  typeof import.meta.env.VITE_APPS_SCRIPT_URL === 'string'
    ? import.meta.env.VITE_APPS_SCRIPT_URL.trim()
    : '';

export const DEFAULT_CONNECTIONS: AppsScriptConnection[] = [
  {
    id: 'conn-unified',
    name: 'SpeedNet Khulna Master Google Sheet (Single Workbook)',
    target: 'unified',
    webAppUrl: ENV_VITE_GAS_URL,
    sheetIdOrNote:
      'Single Google Sheet containing Phone Call, Task List, Jan–Dec (Product Collection), Call_Logs, Users & Roles tabs',
    autoSync: true,
    status: ENV_VITE_GAS_URL ? 'connected' : 'unconfigured',
    lastMessage: ENV_VITE_GAS_URL
      ? 'Auto-connected via environment Web App URL.'
      : 'Paste your single deployed Google Apps Script Web App URL here to sync Phone Call, Task List & Jan–Dec Product Collection.',
  },
];

export const SEED_PRODUCTS: ProductCollectionRecord[] = [];

export const SEED_PHONE_CALLS: PhoneCallRecord[] = [];

export const SEED_TASKS: TaskItem[] = [];

export const SEED_CALL_LOGS: CallLogEntry[] = [];

export const SEED_NOTIFICATIONS: NotificationItem[] = [];
