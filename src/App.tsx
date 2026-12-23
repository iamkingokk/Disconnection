import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { BellRing, Check, ClipboardList, PackageCheck, X } from 'lucide-react';
import {
  ALL_PERMISSIONS,
  AppsScriptConnection,
  CallLogEntry,
  DuplicateResolutionPatch,
  MONTHS,
  MonthKey,
  MonthLockSetting,
  NavTab,
  OfficeSequenceRule,
  PermissionKey,
  PhoneCallRecord,
  PhoneCallStatus,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
  TaskAssignmentMessage,
  TaskItem,
  UserAccount,
} from './types/portal';
import {
  DEFAULT_CATEGORIES,
  DEFAULT_CONNECTIONS,
  DEFAULT_MONTH_LOCKS,
  DEFAULT_OFFICE_SEQUENCES,
  DEFAULT_ROLES,
  DEFAULT_USERS,
  FIXED_ADMIN_ACCOUNT,
  SEED_CALL_LOGS,
  SEED_PHONE_CALLS,
  SEED_PRODUCTS,
  SEED_TASKS,
  ensureFixedAdminUser,
  isFixedAdminUser,
} from './data/seedData';
import {
  ParsedProductCollectionUpload,
  UnifiedCallReminderItem,
  applyDuplicatePatchToProductRecord,
  buildManualTaskRecord,
  buildProductRecordFromTask,
  buildTaskAssignmentMessage,
  buildTaskFromPhoneCall,
  canUserAccessNavTab,
  canUserControlProductRecord,
  computeActiveAlertsForUser,
  computeAllCallRemindersForUser,
  createDefaultMonthLocks,
  evaluateMarkDoneForReason,
  findProductUsernameDuplicates,
  formatBangladeshMobile,
  formatPortalDate,
  formatReminderNotificationBody,
  getAccessibleNavTabs,
  getMonthKeyFromDate,
  getNextSerialNumber,
  getVisibleTasksForUser,
  hasPermission,
  isFollowUpReason,
  isNoResponseReason,
  isProductEquipmentAnyPending,
  isTaskAssignmentMessageForUser,
  isTurnOffReason,
  isValidAppsScriptUrl,
  mergeProductIntoExisting,
  mergeTaskIntoProductRecord,
} from './utils/portalLogic';
import {
  WebPushPermissionState,
  getWebPushPermission,
  requestWebPushPermission,
  sendBrowserWebPush,
} from './utils/webPush';
import {
  fetchAuthSession,
  logoutAuthSession,
} from './services/authApi';
import {
  DirtySyncFlags,
  fetchServerGasConfig,
  initializeMonthlySheets,
  pullAllRecordsFromSheet,
  syncAllRecordsToSheet,
  syncCallLogToSheet,
  syncCategoriesToSheet,
  syncDirtyTabsToSheet,
  syncPhoneCallRecordToSheet,
  syncProductRecordToSheet,
  syncTaskRecordToSheet,
  syncUserRecordToSheet,
  syncUsersAndRolesToSheet,
  testAppsScriptConnection,
  upsertPhoneCallsBatch,
  upsertProductsBatch,
} from './services/appsScriptApi';
import { LoginView } from './components/LoginView';
import { OfflineIndicator } from './components/OfflineIndicator';
import { SideNav } from './components/SideNav';
import { DashboardView } from './components/DashboardView';
import { ProductCollectionView } from './components/ProductCollectionView';
import {
  PendingProductUpdatePatch,
  PendingProductView,
} from './components/PendingProductView';
import { CallRemindersView } from './components/CallRemindersView';
import { PhoneCallView } from './components/PhoneCallView';
import { TaskListView } from './components/TaskListView';
import { CallReportView } from './components/CallReportView';
import { GoogleSheetApiView } from './components/GoogleSheetApiView';
import { SettingsTab, SettingsView } from './components/SettingsView';
import {
  ProductDuplicateConflictItem,
  ProductDuplicateModal,
} from './components/ProductDuplicateModal';
import { ProfileCredentialsModal } from './components/ProfileCredentialsModal';

type PendingProductConflict = ProductDuplicateConflictItem & {
  taskPayload?: {
    task: TaskItem;
    assignedUser: UserAccount;
  };
  productPayload?: {
    record: ProductCollectionRecord;
    isNew: boolean;
  };
};

const STORAGE_KEY = 'fiberflow_portal_state_v4';
const GAS_URL_BACKUP_KEY = 'speednet_gas_url_v1';

interface PersistedState {
  products: ProductCollectionRecord[];
  phoneCalls: PhoneCallRecord[];
  tasks: TaskItem[];
  callLogs: CallLogEntry[];
  taskMessages: TaskAssignmentMessage[];
  monthLocks: Record<MonthKey, MonthLockSetting>;
  officeRules: OfficeSequenceRule[];
  webPushEnabled: boolean;
  categories: SystemCategories;
  roles: RoleDefinition[];
  users: UserAccount[];
  activeUserId: string;
  connections: AppsScriptConnection[];
  mockDataPurged?: boolean;
  callRemindersPermMigrated?: boolean;
  pageCrudPermsMigrated?: boolean;
}

const LEGACY_MOCK_PRODUCT_IDS = new Set([
  'pc-jan-1',
  'pc-jan-2',
  'pc-feb-1',
  'pc-feb-2',
  'pc-mar-1',
  'pc-mar-2',
  'pc-mar-3',
  'pc-apr-1',
  'pc-may-1',
  'pc-may-2',
  'pc-jun-1',
  'pc-jul-1',
  'pc-aug-1',
  'pc-sep-1',
  'pc-oct-1',
  'pc-nov-1',
  'pc-dec-1',
  'pc-dec-2',
]);
const LEGACY_MOCK_PHONE_CALL_IDS = new Set([
  'call-1',
  'call-2',
  'call-3',
  'call-4',
  'call-5',
  'call-6',
]);
const LEGACY_MOCK_TASK_IDS = new Set(['task-seed-1']);
const LEGACY_MOCK_CALL_LOG_IDS = new Set([
  'clog-1',
  'clog-2',
  'clog-3',
  'clog-4',
  'clog-5',
  'clog-6',
]);

const REMOVED_OFFICE_IDS = new Set([
  'office-sonadanga',
  'office-gollamari',
  'office-boyra',
]);

const REMOVED_OFFICE_NAMES = new Set([
  'sonadanga office',
  'gollamari office',
  'boyra office',
]);

function stripRemovedOfficeMeta<T extends { officeId?: string; officeName?: string }>(
  item: T
): T {
  const hasRemovedId = item.officeId && REMOVED_OFFICE_IDS.has(item.officeId);
  const hasRemovedName =
    item.officeName && REMOVED_OFFICE_NAMES.has(item.officeName.toLowerCase());
  if (!hasRemovedId && !hasRemovedName) return item;
  const copy = { ...item };
  delete copy.officeId;
  delete copy.officeName;
  return copy;
}

function sanitizeDept(dept: string): string {
  return dept
    .replace(/\b(Sonadanga|Gollamari|Boyra)\s*/gi, '')
    .replace(/\bBranch\b/gi, 'Operations')
    .trim() || 'Operations';
}

function loadInitialState(): PersistedState {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<PersistedState>;
      const mergedLocks = {
        ...createDefaultMonthLocks(),
        ...(parsed.monthLocks ?? {}),
      };
      const shouldPurgeMock = !parsed.mockDataPurged;
      const rawProducts = Array.isArray(parsed.products)
        ? parsed.products.map(stripRemovedOfficeMeta)
        : SEED_PRODUCTS;
      const rawPhoneCalls = Array.isArray(parsed.phoneCalls)
        ? parsed.phoneCalls
        : SEED_PHONE_CALLS;
      const rawTasks = Array.isArray(parsed.tasks)
        ? parsed.tasks.map(stripRemovedOfficeMeta)
        : SEED_TASKS;
      const rawCallLogs = Array.isArray(parsed.callLogs)
        ? parsed.callLogs
        : SEED_CALL_LOGS;

      const loadedProducts = shouldPurgeMock
        ? rawProducts.filter(
            (p) =>
              !LEGACY_MOCK_PRODUCT_IDS.has(p.id) &&
              !(p.taskId && LEGACY_MOCK_TASK_IDS.has(p.taskId))
          )
        : rawProducts;
      const loadedPhoneCalls = shouldPurgeMock
        ? rawPhoneCalls.filter((c) => !LEGACY_MOCK_PHONE_CALL_IDS.has(c.id))
        : rawPhoneCalls;
      const loadedTasks = shouldPurgeMock
        ? rawTasks.filter(
            (t) =>
              !LEGACY_MOCK_TASK_IDS.has(t.id) &&
              !LEGACY_MOCK_PHONE_CALL_IDS.has(t.phoneCallId)
          )
        : rawTasks;
      const loadedCallLogs = shouldPurgeMock
        ? rawCallLogs.filter(
            (l) =>
              !LEGACY_MOCK_CALL_LOG_IDS.has(l.id) &&
              !LEGACY_MOCK_PHONE_CALL_IDS.has(l.phoneCallId)
          )
        : rawCallLogs;

      const needsCallRemindersMigration = !parsed.callRemindersPermMigrated;
      const needsPageCrudMigration = !parsed.pageCrudPermsMigrated;
      const migratePermissionList = (rawPerms: PermissionKey[]): PermissionKey[] => {
        const set = new Set<PermissionKey>(
          rawPerms.filter((p) => (p as string) !== 'delete_product')
        );
        if (needsPageCrudMigration) {
          if (set.has('log_phone_call') || set.has('add_phone_customer')) {
            set.add('view_phone_call');
          }
          if (set.has('manage_tasks')) {
            set.add('view_task_list');
            set.add('add_task');
          }
          if (
            set.has('add_product') ||
            set.has('edit_product') ||
            set.has('update_open_by') ||
            set.has('manage_month_locks')
          ) {
            set.add('view_product_collection');
          }
          if (set.has('manage_pending_products')) {
            set.add('view_pending_products');
          }
          if (set.has('view_call_reminders')) {
            set.add('edit_call_reminders');
          }
          if (
            set.has('manage_categories') ||
            set.has('manage_roles') ||
            set.has('manage_month_locks')
          ) {
            set.add('view_settings');
          }
        }
        return Array.from(set);
      };

      const loadedUsers = ensureFixedAdminUser(
        Array.isArray(parsed.users) && parsed.users.length > 0
          ? parsed.users.map((u) => {
              const { assignedOfficeId: _removed, ...rest } = u;
              return {
                ...rest,
                department: sanitizeDept(rest.department),
                ...(Array.isArray(rest.customPermissions)
                  ? { customPermissions: migratePermissionList(rest.customPermissions) }
                  : {}),
              };
            })
          : DEFAULT_USERS
      );

      const loadedRoles =
        Array.isArray(parsed.roles) && parsed.roles.length > 0
          ? parsed.roles.map((r) => {
              if (r.id === 'role-super-admin') {
                return { ...r, permissions: ALL_PERMISSIONS.map((p) => p.key) };
              }
              const basePerms = migratePermissionList(r.permissions);
              if (
                needsCallRemindersMigration &&
                (r.id === 'role-ops-manager' || r.id === 'role-call-agent') &&
                !basePerms.includes('view_call_reminders')
              ) {
                basePerms.push('view_call_reminders', 'edit_call_reminders');
              }
              return { ...r, permissions: Array.from(new Set(basePerms)) };
            })
          : DEFAULT_ROLES;
      return {
        products: loadedProducts,
        phoneCalls: loadedPhoneCalls,
        tasks: loadedTasks,
        callLogs: loadedCallLogs,
        monthLocks: mergedLocks,
        officeRules: [],
        webPushEnabled:
          typeof parsed.webPushEnabled === 'boolean' ? parsed.webPushEnabled : true,
        categories: parsed.categories
          ? {
              ...DEFAULT_CATEGORIES,
              ...parsed.categories,
              callReasonRules: {
                ...(DEFAULT_CATEGORIES.callReasonRules ?? {}),
                ...(parsed.categories.callReasonRules ?? {}),
              },
            }
          : DEFAULT_CATEGORIES,
        roles: loadedRoles,
        users: loadedUsers,
        taskMessages: Array.isArray(parsed.taskMessages) ? parsed.taskMessages : [],
        activeUserId: parsed.activeUserId || DEFAULT_USERS[0].id,
        connections: (() => {
          const backupUrl = (() => {
            try {
              const saved = localStorage.getItem(GAS_URL_BACKUP_KEY)?.trim() ?? '';
              return isValidAppsScriptUrl(saved) ? saved : '';
            } catch {
              return '';
            }
          })();
          const fallbackUrl =
            backupUrl || DEFAULT_CONNECTIONS[0]?.webAppUrl || '';

          if (!Array.isArray(parsed.connections) || parsed.connections.length === 0) {
            return fallbackUrl
              ? [
                  {
                    ...DEFAULT_CONNECTIONS[0],
                    webAppUrl: fallbackUrl,
                    status: 'connected' as const,
                    autoSync: true,
                  },
                ]
              : DEFAULT_CONNECTIONS;
          }
          const isLegacyMultiDefaults = parsed.connections.every(
            (c) =>
              c.id === 'conn-product' ||
              c.id === 'conn-phone' ||
              c.id === 'conn-task'
          );
          if (isLegacyMultiDefaults) {
            const configured =
              parsed.connections.find(
                (c) => c.status === 'connected' && c.webAppUrl?.trim()
              ) ?? parsed.connections.find((c) => c.webAppUrl?.trim());
            const resolvedUrl = configured?.webAppUrl?.trim() || fallbackUrl;
            if (!resolvedUrl) {
              return DEFAULT_CONNECTIONS;
            }
            return [
              {
                ...DEFAULT_CONNECTIONS[0],
                webAppUrl: resolvedUrl,
                status: configured?.status ?? 'connected',
                lastSyncedAt: configured?.lastSyncedAt,
                lastMessage: configured?.lastMessage,
                autoSync: configured?.autoSync ?? true,
              },
            ];
          }
          if (parsed.connections.length === 1) {
            const single = parsed.connections[0];
            const resolvedUrl = single.webAppUrl?.trim() || fallbackUrl;
            return [
              {
                ...DEFAULT_CONNECTIONS[0],
                ...single,
                webAppUrl: resolvedUrl,
                status:
                  single.webAppUrl?.trim() || !resolvedUrl
                    ? single.status
                    : ('connected' as const),
                target: 'unified',
              },
            ];
          }
          return parsed.connections;
        })(),
        mockDataPurged: true,
        callRemindersPermMigrated: true,
        pageCrudPermsMigrated: true,
      };
    }
  } catch {
    // Fallback to clean empty live state if storage is unavailable or corrupted
  }
  const initialBackupUrl = (() => {
    try {
      const saved = localStorage.getItem(GAS_URL_BACKUP_KEY)?.trim() ?? '';
      return isValidAppsScriptUrl(saved) ? saved : '';
    } catch {
      return '';
    }
  })();
  const initialConnections =
    !DEFAULT_CONNECTIONS[0].webAppUrl && initialBackupUrl
      ? [
          {
            ...DEFAULT_CONNECTIONS[0],
            webAppUrl: initialBackupUrl,
            status: 'connected' as const,
            autoSync: true,
          },
        ]
      : DEFAULT_CONNECTIONS;
  return {
    products: [],
    phoneCalls: [],
    tasks: [],
    callLogs: [],
    taskMessages: [],
    monthLocks: DEFAULT_MONTH_LOCKS,
    officeRules: DEFAULT_OFFICE_SEQUENCES,
    webPushEnabled: true,
    categories: DEFAULT_CATEGORIES,
    roles: DEFAULT_ROLES,
    users: DEFAULT_USERS,
    activeUserId: DEFAULT_USERS[0].id,
    connections: initialConnections,
    mockDataPurged: true,
    callRemindersPermMigrated: true,
    pageCrudPermsMigrated: true,
  };
}

export default function App() {
  const [state, setState] = useState<PersistedState>(loadInitialState);
  const [authStatus, setAuthStatus] = useState<
    'checking' | 'authenticated' | 'unauthenticated'
  >('checking');
  const [activeTab, setActiveTab] = useState<NavTab>('dashboard');
  const [selectedMonth, setSelectedMonth] = useState<MonthKey | 'All'>(() =>
    getMonthKeyFromDate()
  );
  const [settingsInitialSubTab, setSettingsInitialSubTab] =
    useState<SettingsTab>('categories');
  const [busyConnectionId, setBusyConnectionId] = useState<string | null>(null);
  const [externalCallRecordId, setExternalCallRecordId] = useState<string | null>(
    null
  );
  const [externalEditProductId, setExternalEditProductId] = useState<string | null>(
    null
  );
  const [externalPendingProductId, setExternalPendingProductId] = useState<string | null>(
    null
  );
  const [externalFocusTaskId, setExternalFocusTaskId] = useState<string | null>(
    null
  );
  const [productConflictQueue, setProductConflictQueue] = useState<
    PendingProductConflict[]
  >([]);
  const [webPushPermission, setWebPushPermission] =
    useState<WebPushPermissionState>(() => getWebPushPermission());
  const [liveToast, setLiveToast] = useState<{ title: string; detail: string } | null>(
    null
  );
  const [dismissedRecoveryAlertIds, setDismissedRecoveryAlertIds] = useState<string[]>([]);
  const [profileModalOpen, setProfileModalOpen] = useState(false);
  const [serverEnvGasUrl, setServerEnvGasUrl] = useState<string>('');
  const [hasPendingAutoSync, setHasPendingAutoSync] = useState(false);
  const pushedReminderKeysRef = useRef<Set<string>>(new Set());
  const pushedTaskMsgKeysRef = useRef<Set<string>>(new Set());
  const usersRef = useRef<UserAccount[]>(state.users);
  usersRef.current = state.users;
  const initialConnsRef = useRef<AppsScriptConnection[]>(state.connections);
  const latestStateRef = useRef(state);
  latestStateRef.current = state;
  const serverEnvGasUrlRef = useRef(serverEnvGasUrl);
  serverEnvGasUrlRef.current = serverEnvGasUrl;
  const syncInFlightRef = useRef(false);
  const skipDirtyRef = useRef(false);
  const mountedDirtyInitRef = useRef(false);
  const dirtySyncRef = useRef<DirtySyncFlags>({
    products: false,
    phoneCalls: false,
    tasks: false,
    callLogs: false,
    usersRoles: false,
    categories: false,
  });
  const prevTrackedRef = useRef({
    products: state.products,
    phoneCalls: state.phoneCalls,
    tasks: state.tasks,
    callLogs: state.callLogs,
    users: state.users,
    roles: state.roles,
    categories: state.categories,
  });

  const refreshPendingFlag = useCallback(() => {
    const d = dirtySyncRef.current;
    setHasPendingAutoSync(
      d.products ||
        d.phoneCalls ||
        d.tasks ||
        d.callLogs ||
        d.usersRoles ||
        d.categories
    );
  }, []);

  const clearAllDirtyFlags = useCallback(() => {
    dirtySyncRef.current = {
      products: false,
      phoneCalls: false,
      tasks: false,
      callLogs: false,
      usersRoles: false,
      categories: false,
    };
    setHasPendingAutoSync(false);
  }, []);

  // Track local changes so the 10-second auto-sync pushes only modified datasets without flooding Google Sheet
  useEffect(() => {
    if (!mountedDirtyInitRef.current) {
      mountedDirtyInitRef.current = true;
      prevTrackedRef.current = {
        products: state.products,
        phoneCalls: state.phoneCalls,
        tasks: state.tasks,
        callLogs: state.callLogs,
        users: state.users,
        roles: state.roles,
        categories: state.categories,
      };
      return;
    }
    const prev = prevTrackedRef.current;
    if (!skipDirtyRef.current) {
      if (state.products !== prev.products) dirtySyncRef.current.products = true;
      if (state.phoneCalls !== prev.phoneCalls) dirtySyncRef.current.phoneCalls = true;
      if (state.tasks !== prev.tasks) dirtySyncRef.current.tasks = true;
      if (state.callLogs !== prev.callLogs) dirtySyncRef.current.callLogs = true;
      if (state.users !== prev.users || state.roles !== prev.roles) {
        dirtySyncRef.current.usersRoles = true;
      }
      if (state.categories !== prev.categories) {
        dirtySyncRef.current.categories = true;
      }
      refreshPendingFlag();
    } else {
      skipDirtyRef.current = false;
    }
    prevTrackedRef.current = {
      products: state.products,
      phoneCalls: state.phoneCalls,
      tasks: state.tasks,
      callLogs: state.callLogs,
      users: state.users,
      roles: state.roles,
      categories: state.categories,
    };
  }, [
    state.products,
    state.phoneCalls,
    state.tasks,
    state.callLogs,
    state.users,
    state.roles,
    state.categories,
    refreshPendingFlag,
  ]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      const primaryUrl = state.connections[0]?.webAppUrl?.trim() ?? '';
      if (isValidAppsScriptUrl(primaryUrl)) {
        localStorage.setItem(GAS_URL_BACKUP_KEY, primaryUrl);
      }
    } catch {
      // Ignore storage quota exceptions
    }
  }, [state]);

  // Discover permanent Vercel APPS_SCRIPT_URL env config & silently sync sheet on boot
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const serverCfg = await fetchServerGasConfig();
      if (cancelled) return;

      const validServerUrl =
        serverCfg.configured && isValidAppsScriptUrl(serverCfg.webAppUrl)
          ? serverCfg.webAppUrl
          : '';
      if (validServerUrl) {
        setServerEnvGasUrl(validServerUrl);
      }

      const localConn = initialConnsRef.current[0];
      const localValidUrl =
        localConn && isValidAppsScriptUrl(localConn.webAppUrl)
          ? localConn.webAppUrl.trim()
          : '';
      const effectiveUrl = localValidUrl || validServerUrl;

      if (!effectiveUrl) return;

      if (!localValidUrl && validServerUrl) {
        setState((prev) => ({
          ...prev,
          connections: prev.connections.map((c, idx) =>
            idx === 0 && !c.webAppUrl?.trim()
              ? {
                  ...c,
                  webAppUrl: validServerUrl,
                  autoSync: true,
                  lastMessage: 'Checking Vercel Google Sheet connection...',
                }
              : c
          ),
        }));
      }

      const pullRes = await pullAllRecordsFromSheet({
        ...DEFAULT_CONNECTIONS[0],
        ...(localConn ?? {}),
        webAppUrl: effectiveUrl,
        target: 'unified',
      });
      if (cancelled) return;
      if (!pullRes.ok || !pullRes.data) {
        setState((prev) => ({
          ...prev,
          connections: prev.connections.map((c, idx) =>
            idx === 0
              ? {
                  ...c,
                  webAppUrl: c.webAppUrl?.trim() || effectiveUrl,
                  status: 'error',
                  lastMessage:
                    pullRes.error || 'Could not reach Google Sheet on startup.',
                }
              : c
          ),
        }));
        return;
      }

      const remote = pullRes.data;
      skipDirtyRef.current = true;
      setState((prev) => {
        const localOpEmpty =
          prev.products.length === 0 &&
          prev.phoneCalls.length === 0 &&
          prev.tasks.length === 0;

        const nextRoles =
          remote.roles && remote.roles.length > 0
            ? remote.roles.map((r) =>
                r.id === 'role-super-admin'
                  ? { ...r, permissions: ALL_PERMISSIONS.map((p) => p.key) }
                  : {
                      ...r,
                      permissions: r.permissions.filter(
                        (p) => (p as string) !== 'delete_product'
                      ),
                    }
              )
            : prev.roles;

        const nextUsers = ensureFixedAdminUser(
          remote.users && remote.users.length > 0
            ? remote.users.map((u) => {
                const localMatch = prev.users.find((lu) => lu.id === u.id);
                return {
                  ...u,
                  passwordHash: u.passwordHash || localMatch?.passwordHash,
                  ...(Array.isArray(u.customPermissions)
                    ? {
                        customPermissions: u.customPermissions.filter(
                          (p) => (p as string) !== 'delete_product'
                        ),
                      }
                    : {}),
                };
              })
            : prev.users
        );

        const nextCats = remote.categories
          ? {
              plans:
                Array.isArray(remote.categories.plans) &&
                remote.categories.plans.length > 0
                  ? remote.categories.plans
                  : prev.categories.plans,
              reasonsForLeaving:
                Array.isArray(remote.categories.reasonsForLeaving) &&
                remote.categories.reasonsForLeaving.length > 0
                  ? remote.categories.reasonsForLeaving
                  : prev.categories.reasonsForLeaving,
              lineCategories:
                Array.isArray(remote.categories.lineCategories) &&
                remote.categories.lineCategories.length > 0
                  ? remote.categories.lineCategories
                  : prev.categories.lineCategories,
              openByStaff:
                Array.isArray(remote.categories.openByStaff) &&
                remote.categories.openByStaff.length > 0
                  ? remote.categories.openByStaff
                  : prev.categories.openByStaff,
              callReasons:
                Array.isArray(remote.categories.callReasons) &&
                remote.categories.callReasons.length > 0
                  ? remote.categories.callReasons
                  : prev.categories.callReasons,
              equipmentStatuses:
                Array.isArray(remote.categories.equipmentStatuses) &&
                remote.categories.equipmentStatuses.length > 0
                  ? remote.categories.equipmentStatuses
                  : prev.categories.equipmentStatuses,
              callReasonRules: {
                ...(prev.categories.callReasonRules ?? {}),
                ...(remote.categories.callReasonRules ?? {}),
              },
            }
          : prev.categories;

        return {
          ...prev,
          roles: nextRoles,
          users: nextUsers,
          categories: nextCats,
          products:
            localOpEmpty && remote.products && remote.products.length > 0
              ? remote.products
              : prev.products,
          phoneCalls:
            localOpEmpty && remote.phoneCalls && remote.phoneCalls.length > 0
              ? remote.phoneCalls
              : prev.phoneCalls,
          tasks:
            localOpEmpty && remote.tasks && remote.tasks.length > 0
              ? remote.tasks
              : prev.tasks,
          callLogs:
            localOpEmpty && remote.callLogs && remote.callLogs.length > 0
              ? remote.callLogs
              : prev.callLogs,
          connections: prev.connections.map((c, idx) =>
            idx === 0
              ? {
                  ...c,
                  webAppUrl: c.webAppUrl?.trim() || effectiveUrl,
                  status: 'connected',
                  lastSyncedAt: new Date().toISOString(),
                  lastMessage: `Live Google Sheet synced${
                    validServerUrl ? ' (Vercel Env)' : ''
                  }: ${remote.users?.length ?? 0} Users, ${
                    remote.phoneCalls?.length ?? 0
                  } Phone Calls, ${remote.tasks?.length ?? 0} Tasks, ${
                    remote.products?.length ?? 0
                  } Products.`,
                }
              : c
          ),
        };
      });
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  // Verify signed HttpOnly session cookie on initial load / browser refresh
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const res = await fetchAuthSession();
      if (cancelled) return;
      if (res.ok && res.authenticated && res.session?.userId) {
        const matched = usersRef.current.find(
          (u) => u.id === res.session?.userId && u.active
        );
        if (matched) {
          setState((prev) =>
            prev.activeUserId === matched.id
              ? prev
              : { ...prev, activeUserId: matched.id }
          );
          setAuthStatus('authenticated');
          return;
        }
      }
      setAuthStatus('unauthenticated');
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  // Automatically close session if active operator account is deactivated or removed
  useEffect(() => {
    if (authStatus !== 'authenticated') return;
    const exactUser = state.users.find((u) => u.id === state.activeUserId);
    if (!exactUser || !exactUser.active) {
      void logoutAuthSession();
      setAuthStatus('unauthenticated');
    }
  }, [authStatus, state.users, state.activeUserId]);

  const activeUser = useMemo(
    () => state.users.find((u) => u.id === state.activeUserId) ?? state.users[0],
    [state.users, state.activeUserId]
  );

  const pendingTaskCount = useMemo(
    () =>
      getVisibleTasksForUser(
        state.tasks,
        activeUser,
        state.roles,
        state.officeRules
      ).visibleTasks.length,
    [state.tasks, activeUser, state.roles, state.officeRules]
  );

  const pendingProductCount = useMemo(
    () => state.products.filter((p) => isProductEquipmentAnyPending(p)).length,
    [state.products]
  );

  const activeAlerts = useMemo(
    () =>
      computeActiveAlertsForUser(
        state.phoneCalls,
        state.products,
        activeUser,
        state.roles,
        state.officeRules,
        undefined,
        state.tasks
      ),
    [state.phoneCalls, state.products, activeUser, state.roles, state.officeRules, state.tasks]
  );

  const allReminders = useMemo(
    () =>
      authStatus === 'authenticated'
        ? computeAllCallRemindersForUser(
            state.phoneCalls,
            state.products,
            activeUser,
            state.roles,
            state.officeRules,
            undefined,
            state.tasks
          )
        : [],
    [
      authStatus,
      state.phoneCalls,
      state.products,
      state.tasks,
      activeUser,
      state.roles,
      state.officeRules,
    ]
  );

  // Merge local unread TaskAssignmentMessages + sheet-pulled taskAlertPending rows for active user
  const unreadTaskMessagesForActiveUser = useMemo<TaskAssignmentMessage[]>(() => {
    if (authStatus !== 'authenticated' || !activeUser?.active) return [];
    const directMessages = (state.taskMessages ?? []).filter(
      (m) => !m.read && isTaskAssignmentMessageForUser(m, activeUser)
    );
    const coveredProductIds = new Set(
      (state.taskMessages ?? []).map((m) => m.productId)
    );
    const activeNameLower = activeUser.name.trim().toLowerCase();

    const pulledPendingMessages: TaskAssignmentMessage[] = [];
    for (const prod of state.products) {
      if (!prod.fromTaskAutoFilled || !prod.taskAlertPending) continue;
      if (coveredProductIds.has(prod.id)) continue;
      const matchesAssignee = prod.assignedUserId
        ? prod.assignedUserId === activeUser.id
        : (prod.assignedUserName || prod.openBy || '').trim().toLowerCase() ===
          activeNameLower;
      if (!matchesAssignee) continue;
      pulledPendingMessages.push({
        id: `tmsg-prod-${prod.id}`,
        recipientUserId: prod.assignedUserId || activeUser.id,
        recipientUserName: prod.assignedUserName || prod.openBy || activeUser.name,
        assignedBy: prod.assignedBy || prod.inputBy || 'Operations',
        customerName: prod.userName,
        custId: prod.custId || '—',
        username: prod.userId,
        reason: prod.reasonForLeaving || 'Task Assigned',
        targetMonth: prod.month,
        plan: prod.plan,
        mobileNumber: prod.mobileNumber,
        productId: prod.id,
        createdAt: prod.assignedAt || prod.updatedAt,
        read: false,
      });
    }

    return [...directMessages, ...pulledPendingMessages];
  }, [authStatus, activeUser, state.taskMessages, state.products]);

  const connectedSheetsCount = useMemo(
    () => state.connections.filter((c) => c.status === 'connected').length,
    [state.connections]
  );

  const can = useCallback(
    (perm: Parameters<typeof hasPermission>[2]) =>
      hasPermission(activeUser, state.roles, perm),
    [activeUser, state.roles]
  );

  const accessibleTabs = useMemo(
    () => getAccessibleNavTabs(activeUser, state.roles),
    [activeUser, state.roles]
  );

  const canAccessTab = useCallback(
    (tab: NavTab) => canUserAccessNavTab(activeUser, state.roles, tab),
    [activeUser, state.roles]
  );

  // Ensure activeTab automatically switches to an allowed page when switching roles/users or updating permissions
  useEffect(() => {
    if (accessibleTabs.length > 0 && !accessibleTabs.includes(activeTab)) {
      setActiveTab(accessibleTabs[0]);
    }
  }, [accessibleTabs, activeTab]);

  const navigateToTab = useCallback(
    (targetTab: NavTab, customBlockedMessage?: string) => {
      if (!canUserAccessNavTab(activeUser, state.roles, targetTab)) {
        setLiveToast({
          title: 'Page Restricted for Your Role',
          detail:
            customBlockedMessage ??
            'Your assigned role does not have permission to open this page.',
        });
        return false;
      }
      setActiveTab(targetTab);
      return true;
    },
    [activeUser, state.roles]
  );

  const notifyToast = useCallback((title: string, detail: string) => {
    setLiveToast({ title, detail });
  }, []);

  const triggerReminderWebPush = useCallback(
    (title: string, detail: string, tag: string) => {
      if (state.webPushEnabled && getWebPushPermission() === 'granted') {
        sendBrowserWebPush(title, detail, tag);
      }
    },
    [state.webPushEnabled]
  );

  // Fire Web-Based Push Notifications for Today's Due Calls & Upcoming Scheduled Calls
  // Strictly formatted with: Name, Cust ID, User Name, Reason
  useEffect(() => {
    if (
      authStatus !== 'authenticated' ||
      !state.webPushEnabled ||
      getWebPushPermission() !== 'granted'
    ) {
      return;
    }
    const nowLocal = new Date();
    const todayKey = `${nowLocal.getFullYear()}-${String(nowLocal.getMonth() + 1).padStart(
      2,
      '0'
    )}-${String(nowLocal.getDate()).padStart(2, '0')}`;
    const typeLabelMap: Record<UnifiedCallReminderItem['type'], string> = {
      follow_up: 'Follow-Up Call',
      no_response: 'No Response Recall',
      turn_off: 'Turn Off Reconnect',
      pending_product: 'Pending Product',
      product_recovery: 'Product Open / Recovery',
    };

    for (const item of allReminders) {
      const bucket = item.isDue ? 'today' : 'upcoming';
      const key = `${item.id}-${bucket}-${item.scheduledDate}-${activeUser.id}-${todayKey}`;
      if (!pushedReminderKeysRef.current.has(key)) {
        pushedReminderKeysRef.current.add(key);
        const typeLabel = typeLabelMap[item.type];
        const title =
          item.type === 'product_recovery'
            ? item.isDue
              ? `Ajke Product Open Korte Hobe (${item.customerName})`
              : `Upcoming Product Open (${item.scheduledDate})`
            : item.isDue
            ? `Today's Call Reminder (${typeLabel})`
            : `Upcoming Call (${item.scheduledDate}) · ${typeLabel}`;
        const body = formatReminderNotificationBody({
          name: item.customerName,
          custId: item.custId,
          username: item.username,
          reason:
            item.type === 'product_recovery' && item.isDue
              ? `Ajke ei user er product open korte hobe (${item.scheduledDate})`
              : item.reasonLabel,
        });
        sendBrowserWebPush(title, body, key);
      }
    }
  }, [authStatus, allReminders, activeUser.id, state.webPushEnabled]);

  // Fire Web-Based Push Notification to assigned operator when a Task is assigned to them
  useEffect(() => {
    if (
      authStatus !== 'authenticated' ||
      !state.webPushEnabled ||
      getWebPushPermission() !== 'granted'
    ) {
      return;
    }
    for (const msg of unreadTaskMessagesForActiveUser) {
      const key = `task-assign-${msg.id}-${activeUser.id}`;
      if (!pushedTaskMsgKeysRef.current.has(key)) {
        pushedTaskMsgKeysRef.current.add(key);
        const body = formatReminderNotificationBody({
          name: msg.customerName,
          custId: msg.custId,
          username: msg.username,
          reason: msg.reason,
        });
        sendBrowserWebPush(
          `New Task Assigned (${msg.targetMonth} Collection)`,
          body,
          key
        );
      }
    }
  }, [
    authStatus,
    unreadTaskMessagesForActiveUser,
    activeUser.id,
    state.webPushEnabled,
  ]);

  useEffect(() => {
    if (!liveToast) return;
    const timer = setTimeout(() => setLiveToast(null), 4800);
    return () => clearTimeout(timer);
  }, [liveToast]);

  const handleEnableWebPush = async () => {
    const result = await requestWebPushPermission();
    setWebPushPermission(result);
    if (result === 'granted') {
      setState((prev) => ({ ...prev, webPushEnabled: true }));
      sendBrowserWebPush(
        'SpeedNet Khulna Reminder Push Enabled',
        'You will now receive browser Web Push alerts for Today & Upcoming Call Reminders and Assigned Tasks.',
        'reminder-push-enabled'
      );
      setLiveToast({
        title: 'Reminder Web Push Enabled',
        detail: 'Browser push alerts are active for Call Reminders & Assigned Tasks.',
      });
    } else if (result === 'denied') {
      setLiveToast({
        title: 'Browser Notifications Blocked',
        detail: 'Allow notifications in your browser site settings to receive Call Reminder push alerts.',
      });
    }
  };

  const handleTestReminderWebPush = () => {
    const first = allReminders[0];
    const title = first
      ? first.isDue
        ? `Today's Call Reminder (${allReminders.filter((r) => r.isDue).length} Due)`
        : `Upcoming Call (${first.scheduledDate})`
      : 'SpeedNet Khulna Call Reminder Test';
    const detail = first
      ? formatReminderNotificationBody({
          name: first.customerName,
          custId: first.custId,
          username: first.username,
          reason: first.reasonLabel,
        })
      : formatReminderNotificationBody({
          name: activeUser.name,
          custId: 'CID-SAMPLE',
          username: activeUser.email.split('@')[0] || 'operator',
          reason: 'Follow Up Call (Test Alert)',
        });

    if (getWebPushPermission() === 'granted') {
      sendBrowserWebPush(title, detail, `reminder-test-${Date.now()}`);
      setLiveToast({
        title: 'Sent Reminder Web Push',
        detail: detail.replace(/\n/g, ' · '),
      });
    } else {
      void handleEnableWebPush();
    }
  };

  // Stage 3: Product Collection commit + duplicate/cross-month check + Task Assignee auto-message
  const commitProductRecord = (
    record: ProductCollectionRecord,
    isNew: boolean,
    removedTask?: TaskItem,
    customTitle?: string,
    customDetail?: string
  ) => {
    const nowIso = new Date().toISOString();
    const enrichedRecord: ProductCollectionRecord = removedTask
      ? {
          ...record,
          custId: record.custId || removedTask.custId,
          assignedBy: record.assignedBy || activeUser.name,
          assignedAt: record.assignedAt || nowIso,
          taskAlertPending: true,
        }
      : record;

    const matchedAssignee = removedTask
      ? state.users.find((u) => u.id === enrichedRecord.assignedUserId) ??
        state.users.find(
          (u) =>
            u.name.trim().toLowerCase() ===
            (
              enrichedRecord.assignedUserName ||
              enrichedRecord.openBy ||
              ''
            )
              .trim()
              .toLowerCase()
        )
      : undefined;

    const taskMsg =
      removedTask && matchedAssignee
        ? buildTaskAssignmentMessage({
            assignedUser: matchedAssignee,
            assignedBy: activeUser.name,
            record: enrichedRecord,
            task: removedTask,
          })
        : undefined;

    setState((prev) => ({
      ...prev,
      products: isNew
        ? [...prev.products, enrichedRecord]
        : prev.products.map((p) => (p.id === enrichedRecord.id ? enrichedRecord : p)),
      tasks: removedTask
        ? prev.tasks.filter((t) => t.id !== removedTask.id)
        : prev.tasks,
      taskMessages: taskMsg
        ? [taskMsg, ...(prev.taskMessages ?? [])]
        : prev.taskMessages ?? [],
    }));

    const turnOffScheduleNote =
      isTurnOffReason(enrichedRecord.reasonForLeaving) && enrichedRecord.reconnectMonth
        ? ` · Turn Off Reconnect Call scheduled: ${enrichedRecord.reconnectMonth}${
            enrichedRecord.reconnectCallDate ? ` (${enrichedRecord.reconnectCallDate})` : ''
          }`
        : '';

    const autoMsgNote = taskMsg
      ? ` · Auto-message sent to ${taskMsg.recipientUserName}`
      : '';

    notifyToast(
      customTitle ??
        (isNew
          ? `Added ${enrichedRecord.month} Collection Entry for ${enrichedRecord.userName}`
          : `Updated ${enrichedRecord.month} Collection Entry for ${enrichedRecord.userName}`),
      (customDetail ??
        `${enrichedRecord.plan} · ${enrichedRecord.lineCategory || 'Line Pending'} · ONU: ${enrichedRecord.onu}, Fiber: ${enrichedRecord.fiber}${turnOffScheduleNote}`) +
        autoMsgNote
    );

    if (isTurnOffReason(enrichedRecord.reasonForLeaving) && enrichedRecord.reconnectCallDate) {
      triggerReminderWebPush(
        `Upcoming Call (${enrichedRecord.reconnectCallDate}) · Turn Off Reconnect`,
        formatReminderNotificationBody({
          name: enrichedRecord.userName,
          custId: enrichedRecord.custId,
          username: enrichedRecord.userId,
          reason: enrichedRecord.reasonForLeaving || 'Turn Off',
        }),
        `rem-turnoff-sched-${enrichedRecord.id}`
      );
    }

    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncProductRecordToSheet(conn, enrichedRecord);
      });

    if (removedTask) {
      state.connections
        .filter(
          (c) =>
            c.autoSync &&
            (c.target === 'task_list' || c.target === 'unified') &&
            isValidAppsScriptUrl(c.webAppUrl)
        )
        .forEach((conn) => {
          void syncTaskRecordToSheet(conn, removedTask, 'delete');
        });
    }
  };

  const handleSaveProduct = (record: ProductCollectionRecord, isNew: boolean) => {
    if (isNew && !can('add_product')) {
      setLiveToast({
        title: 'Add Permission Required',
        detail: 'Your role has view-only access and cannot add Product Collection rows.',
      });
      return;
    }
    if (!isNew && !can('edit_product') && !can('update_open_by')) {
      setLiveToast({
        title: 'Edit Permission Required',
        detail: 'Your role has view-only access and cannot edit Product Collection rows.',
      });
      return;
    }

    const existing = !isNew
      ? state.products.find((p) => p.id === record.id)
      : undefined;

    if (!isNew && existing) {
      const ctrl = canUserControlProductRecord(
        activeUser,
        state.roles,
        existing,
        state.monthLocks
      );
      if (!ctrl.allowed) {
        setLiveToast({
          title: `${existing.month} Sheet Locked`,
          detail: ctrl.reason,
        });
        return;
      }
    }

    const dupCheck = findProductUsernameDuplicates(
      state.products,
      record.userId,
      record.month,
      isNew ? undefined : record.id
    );

    const userIdChanged =
      !existing ||
      existing.userId.trim().toLowerCase() !== record.userId.trim().toLowerCase() ||
      existing.month !== record.month;

    if (
      dupCheck.sameMonthMatch ||
      (dupCheck.otherMonthMatches.length > 0 && (isNew || userIdChanged))
    ) {
      setProductConflictQueue((prev) => [
        ...prev,
        {
          id: `conflict-save-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          source: 'product_save',
          targetMonth: record.month,
          userId: record.userId,
          userName: record.userName,
          plan: record.plan,
          reasonForLeaving: record.reasonForLeaving,
          assignedUserName: record.openBy || record.assignedUserName,
          sameMonthMatch: dupCheck.sameMonthMatch,
          otherMonthMatches: dupCheck.otherMonthMatches,
          productPayload: { record, isNew },
        },
      ]);
      return;
    }

    commitProductRecord(record, isNew);
  };

  const handleUpdatePendingProduct = (
    recordId: string,
    patch: PendingProductUpdatePatch
  ) => {
    if (!can('manage_pending_products')) {
      notifyToast(
        'Access Restricted',
        'You need "Pending Product Access" permission to call or update pending items.'
      );
      return;
    }

    const existing = state.products.find((p) => p.id === recordId);
    if (!existing) return;

    const nowIso = new Date().toISOString();
    const updated: ProductCollectionRecord = {
      ...existing,
      ...(patch.onu !== undefined ? { onu: patch.onu } : {}),
      ...(patch.fiber !== undefined ? { fiber: patch.fiber } : {}),
      ...(patch.tj !== undefined ? { tj: patch.tj } : {}),
      ...(patch.adapter !== undefined ? { adapter: patch.adapter } : {}),
      ...(patch.onuSerialNo !== undefined ? { onuSerialNo: patch.onuSerialNo } : {}),
      ...(patch.remarks !== undefined ? { remarks: patch.remarks } : {}),
      ...(patch.isCallAttempt
        ? {
            pendingCallBy: activeUser.name,
            pendingLastCalledAt: nowIso,
            pendingCallRemarks: patch.pendingCallRemarks ?? existing.pendingCallRemarks,
            pendingFollowUpDate: patch.pendingFollowUpDate || undefined,
          }
        : {}),
      updatedAt: nowIso,
    };

    setState((prev) => ({
      ...prev,
      products: prev.products.map((p) => (p.id === recordId ? updated : p)),
    }));

    notifyToast(
      `Updated ${updated.month} Sheet (${updated.userName})`,
      patch.isCallAttempt
        ? `Call logged by ${activeUser.name} · ONU: ${updated.onu}, Fiber: ${updated.fiber}, TJ: ${updated.tj}, Adapter: ${updated.adapter}`
        : `ONU: ${updated.onu}, Fiber: ${updated.fiber}, TJ: ${updated.tj}, Adapter: ${updated.adapter}`
    );

    if (patch.isCallAttempt && updated.pendingFollowUpDate) {
      triggerReminderWebPush(
        `Call Reminder (${updated.pendingFollowUpDate}) · Pending Product`,
        formatReminderNotificationBody({
          name: updated.userName,
          custId: updated.custId,
          username: updated.userId,
          reason: updated.reasonForLeaving || 'Pending Equipment Collection',
        }),
        `rem-pending-${updated.id}`
      );
    }

    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncProductRecordToSheet(conn, updated);
      });
  };

  const handleQuickProductChange = (
    id: string,
    field: 'onu' | 'fiber' | 'tj' | 'adapter' | 'openBy',
    value: string
  ) => {
    if (!can('update_open_by')) {
      setLiveToast({
        title: 'Edit Permission Required',
        detail: 'Your role does not have permission to update Open By or equipment status.',
      });
      return;
    }
    const existing = state.products.find((p) => p.id === id);
    if (!existing) return;

    const ctrl = canUserControlProductRecord(
      activeUser,
      state.roles,
      existing,
      state.monthLocks
    );
    if (!ctrl.allowed) {
      setLiveToast({
        title: `${existing.month} Sheet Locked`,
        detail: ctrl.reason,
      });
      return;
    }

    const matchedUser =
      field === 'openBy'
        ? state.users.find(
            (u) => u.name.trim().toLowerCase() === value.trim().toLowerCase()
          )
        : undefined;

    const updated: ProductCollectionRecord = {
      ...existing,
      [field]: value,
      ...(field === 'openBy'
        ? {
            assignedUserId: matchedUser?.id ?? existing.assignedUserId,
            assignedUserName: value || existing.assignedUserName,
          }
        : {}),
      updatedAt: new Date().toISOString(),
    };
    setState((prev) => ({
      ...prev,
      products: prev.products.map((p) => (p.id === id ? updated : p)),
    }));
    const labelMap: Record<typeof field, string> = {
      onu: 'ONU',
      fiber: 'Fiber',
      tj: 'TJ',
      adapter: 'Adapter',
      openBy: 'Open By',
    };
    notifyToast(
      `Updated ${labelMap[field]} for ${existing.userName} (${existing.month})`,
      `${labelMap[field]} set to "${value || 'Unassigned'}" by ${activeUser.name}`
    );

    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncProductRecordToSheet(conn, updated);
      });
  };

  // Stage 1 -> Stage 2: Mark Phone Call Done (✓), move into branch Task List, and remove from active Phone Call sheet
  const handleMarkDoneToTask = useCallback(
    (phoneCallId: string, overrideRecord?: PhoneCallRecord) => {
      const target =
        overrideRecord ?? state.phoneCalls.find((c) => c.id === phoneCallId);
      if (!target) return;
      if (target.doneForTask) {
        setLiveToast({
          title: 'Already Moved to Task List',
          detail: `${target.name} (${target.username}) is already in Task List.`,
        });
        return;
      }

      const doneEval = evaluateMarkDoneForReason(
        target.reason,
        target.firstCallRemarks,
        target.secondCallRemarks,
        state.categories.callReasonRules
      );
      if (!doneEval.allowed) {
        setLiveToast({
          title: 'Mark Done Blocked',
          detail: doneEval.reasonText,
        });
        return;
      }

      const newTask = buildTaskFromPhoneCall(
        target,
        activeUser.name,
        state.officeRules,
        activeUser.id
      );

      setState((prev) => ({
        ...prev,
        phoneCalls: prev.phoneCalls.map((c) =>
          c.id === phoneCallId
            ? {
                ...c,
                callBy: c.callBy?.trim() ? c.callBy : newTask.callBy,
                callByUserId: c.callBy?.trim()
                  ? c.callByUserId
                  : newTask.callByUserId,
                doneForTask: true,
                doneAt: newTask.createdAt,
                taskId: newTask.id,
                archivedFromQueue: true,
                needsRecall: false,
                followUpResolved: true,
              }
            : c
        ),
        tasks: [newTask, ...prev.tasks],
      }));

      notifyToast(
        `Moved to Task List: ${target.name} (${target.username})`,
        `${activeUser.name} marked Done (✓) · Task owner: ${newTask.callBy}`
      );

      state.connections
        .filter(
          (c) =>
            c.autoSync &&
            (c.target === 'task_list' || c.target === 'unified') &&
            isValidAppsScriptUrl(c.webAppUrl)
        )
        .forEach((conn) => {
          void syncTaskRecordToSheet(conn, newTask, 'upsert');
        });

      const updatedPhoneRecord: PhoneCallRecord = {
        ...target,
        callBy: target.callBy?.trim() ? target.callBy : newTask.callBy,
        callByUserId: target.callBy?.trim()
          ? target.callByUserId
          : newTask.callByUserId,
        doneForTask: true,
        doneAt: newTask.createdAt,
        taskId: newTask.id,
        archivedFromQueue: true,
        needsRecall: false,
        followUpResolved: true,
      };
      state.connections
        .filter(
          (c) =>
            c.autoSync &&
            (c.target === 'phone_call' || c.target === 'unified') &&
            isValidAppsScriptUrl(c.webAppUrl)
        )
        .forEach((conn) => {
          void syncPhoneCallRecordToSheet(conn, updatedPhoneRecord);
        });
    },
    [
      activeUser.id,
      activeUser.name,
      notifyToast,
      state.categories.callReasonRules,
      state.connections,
      state.officeRules,
      state.phoneCalls,
    ]
  );

  // Mark a missing-from-upload subscriber as Verified Active (removes from active Expired/Lock queue)
  const handleMarkActiveOutside = (phoneCallId: string) => {
    const target = state.phoneCalls.find((c) => c.id === phoneCallId);
    if (!target) return;
    const updatedRecord: PhoneCallRecord = {
      ...target,
      markedActiveOutside: true,
      archivedFromQueue: true,
      needsRecall: false,
      followUpResolved: true,
    };
    setState((prev) => ({
      ...prev,
      phoneCalls: prev.phoneCalls.map((c) =>
        c.id === phoneCallId ? updatedRecord : c
      ),
    }));
    notifyToast(
      `Verified Active & Cleared: ${target.name} (${target.username})`,
      `${activeUser.name} confirmed subscriber is Active in billing software and removed from queue.`
    );
    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'phone_call' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncPhoneCallRecordToSheet(conn, updatedRecord);
      });
  };

  // Mark Turn Off reconnection call completed
  const handleCompleteTurnOffReconnect = (productId: string) => {
    if (!can('edit_call_reminders')) {
      setLiveToast({
        title: 'Edit Permission Required',
        detail: 'Your role has view-only access to Call Reminders.',
      });
      return;
    }
    const target = state.products.find((p) => p.id === productId);
    if (!target) return;
    const updated: ProductCollectionRecord = {
      ...target,
      reconnectCallCompleted: true,
      updatedAt: new Date().toISOString(),
    };
    setState((prev) => ({
      ...prev,
      products: prev.products.map((p) => (p.id === productId ? updated : p)),
    }));
    notifyToast(
      `Turn Off Reconnection Called: ${target.userName} (${target.userId})`,
      `${activeUser.name} completed the ${target.reconnectMonth ?? ''} reconnection call reminder.`
    );
    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncProductRecordToSheet(conn, updated);
      });
  };

  // Stage 1: Phone Call handlers (No Response Call-Again + Follow-Up Date Office Alert)
  const handleLogPhoneCall = (
    id: string,
    updates: {
      status: PhoneCallStatus;
      firstCallRemarks: string;
      secondCallRemarks: string;
      reason: string;
      callBy: string;
      lastCalledAt: string;
      followUpDate?: string;
      markDoneToTask?: boolean;
    }
  ) => {
    const existing = state.phoneCalls.find((c) => c.id === id);
    if (!existing) return;
    const { markDoneToTask, followUpDate, ...callPatch } = updates;
    // Once 1st Call Remarks is saved, it becomes locked and cannot be overwritten
    const preservedFirstRemarks = existing.firstCallRemarks.trim()
      ? existing.firstCallRemarks
      : callPatch.firstCallRemarks;
    const allowDone =
      Boolean(markDoneToTask) &&
      evaluateMarkDoneForReason(
        updates.reason,
        preservedFirstRemarks,
        updates.secondCallRemarks,
        state.categories.callReasonRules
      ).allowed;

    const noResponseSelected = isNoResponseReason(updates.reason);
    const followUpSelected = isFollowUpReason(updates.reason);

    const updated: PhoneCallRecord = {
      ...existing,
      ...callPatch,
      firstCallRemarks: preservedFirstRemarks,
      callByUserId: activeUser.id,
      needsRecall: noResponseSelected && !allowDone,
      followUpDate: followUpSelected && !allowDone ? followUpDate : undefined,
      followUpResolved: !followUpSelected || allowDone,
    };

    const calledDateObj = new Date(updates.lastCalledAt);
    const validDate = Number.isNaN(calledDateObj.getTime())
      ? new Date()
      : calledDateObj;
    const callLog: CallLogEntry = {
      id: `clog-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      phoneCallId: existing.id,
      username: existing.username,
      customerName: existing.name,
      mobile: existing.mobile,
      status: updates.status,
      callBy: updates.callBy,
      callByUserId: activeUser.id,
      reason: updates.reason,
      firstCallRemarks: preservedFirstRemarks,
      secondCallRemarks: updates.secondCallRemarks,
      calledAt: validDate.toISOString(),
      month: MONTHS[validDate.getMonth()],
      year: validDate.getFullYear(),
    };

    setState((prev) => ({
      ...prev,
      phoneCalls: prev.phoneCalls.map((c) => (c.id === id ? updated : c)),
      callLogs: [callLog, ...prev.callLogs],
    }));

    const remarkSummary =
      updates.secondCallRemarks || preservedFirstRemarks || 'No remarks entered';

    if (noResponseSelected && !allowDone) {
      notifyToast(
        `Reminder Saved (No Response): ${existing.name}`,
        `${updates.callBy} — added to Call Reminders for callback · "${remarkSummary}"`
      );
      triggerReminderWebPush(
        `Today's Call Reminder (No Response Recall)`,
        formatReminderNotificationBody({
          name: existing.name,
          custId: existing.custId,
          username: existing.username,
          reason: updates.reason || 'No Response',
        }),
        `rem-nr-${existing.id}`
      );
    } else if (followUpSelected && followUpDate && !allowDone) {
      const formattedFollowUp = formatPortalDate(followUpDate);
      notifyToast(
        `Follow-Up Reminder Scheduled (${formattedFollowUp})`,
        `${existing.name} (@${existing.username}) · Call By: ${updates.callBy}`
      );
      triggerReminderWebPush(
        `Follow-Up Reminder (${formattedFollowUp})`,
        formatReminderNotificationBody({
          name: existing.name,
          custId: existing.custId,
          username: existing.username,
          reason: updates.reason || 'Follow Up Call',
        }),
        `rem-fu-${existing.id}`
      );
    } else {
      notifyToast(
        `Saved Call for ${existing.name}`,
        `Reason: ${updates.reason || 'Unspecified'} · Call By: ${updates.callBy}`
      );
    }

    if (allowDone && !existing.doneForTask) {
      handleMarkDoneToTask(id, updated);
    }

    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'phone_call' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncPhoneCallRecordToSheet(conn, updated);
        void syncCallLogToSheet(conn, callLog);
      });
  };

  // Stage 2 -> Stage 3: Assign Task to Staff -> Duplicate & Cross-Month Check -> Auto-entry into Product Collection
  const handleAssignTaskToCollection = (
    taskId: string,
    assignedUserId: string,
    targetMonth: MonthKey,
    reasonForLeaving?: string,
    reconnectMonth?: MonthKey,
    reconnectCallDate?: string
  ) => {
    const task = state.tasks.find((t) => t.id === taskId);
    const assignedUser = state.users.find((u) => u.id === assignedUserId);
    if (!task || !assignedUser) return;

    const chosenReason = (reasonForLeaving ?? task.reasonForLeaving ?? '').trim();
    const isTurnOff = isTurnOffReason(chosenReason);
    const enrichedTask: TaskItem = {
      ...task,
      reasonForLeaving: chosenReason || undefined,
      reconnectMonth: isTurnOff
        ? reconnectMonth ?? task.reconnectMonth ?? targetMonth
        : undefined,
      reconnectCallDate: isTurnOff
        ? reconnectCallDate
          ? formatPortalDate(reconnectCallDate)
          : task.reconnectCallDate
        : undefined,
    };

    const dupCheck = findProductUsernameDuplicates(
      state.products,
      task.username,
      targetMonth
    );

    if (dupCheck.sameMonthMatch || dupCheck.otherMonthMatches.length > 0) {
      setProductConflictQueue((prev) => [
        ...prev,
        {
          id: `conflict-task-${task.id}-${Date.now()}`,
          source: 'task_assign',
          targetMonth,
          userId: task.username,
          userName: task.name,
          plan: task.packagePlan,
          reasonForLeaving: chosenReason || undefined,
          assignedUserName: assignedUser.name,
          sameMonthMatch: dupCheck.sameMonthMatch,
          otherMonthMatches: dupCheck.otherMonthMatches,
          taskPayload: { task: enrichedTask, assignedUser },
        },
      ]);
      return;
    }

    const existingMonthProducts = state.products.filter(
      (p) => p.month === targetMonth
    );
    const newProduct = buildProductRecordFromTask(
      enrichedTask,
      targetMonth,
      assignedUser,
      activeUser.name,
      existingMonthProducts,
      state.officeRules
    );

    commitProductRecord(
      newProduct,
      true,
      enrichedTask,
      `Moved to ${targetMonth} Collection (${newProduct.officeName ?? 'Branch'})`,
      `${task.name} (${task.username}) assigned to ${assignedUser.name}${
        chosenReason ? ` · Reason: ${chosenReason}` : ''
      }${
        newProduct.reconnectCallDate
          ? ` · Reconnect: ${newProduct.reconnectCallDate}`
          : ''
      } · Auto-entered into Product Collection.`
    );
  };

  // Stage 3 Excel/CSV Bulk Upload handler (strict Username uniqueness + cross-month interactive popup)
  const handleBulkProductUploadParsed = (
    targetMonth: MonthKey,
    parsed: ParsedProductCollectionUpload,
    updateSameMonthDuplicates: boolean
  ) => {
    if (!can('add_product')) {
      setLiveToast({
        title: 'Add Permission Required',
        detail: 'Your role does not have permission to upload Product Collection rows.',
      });
      return;
    }
    const existingTargetRecords = state.products.filter(
      (p) => p.month === targetMonth
    );
    let nextSl = getNextSerialNumber(existingTargetRecords);
    const normalizedCleanImports = parsed.cleanImports.map((item) => {
      const assignedSl = item.slNo > 0 ? item.slNo : nextSl;
      nextSl = Math.max(nextSl, assignedSl) + 1;
      return { ...item, slNo: assignedSl };
    });

    const updatedSameMonthMap = new Map<string, ProductCollectionRecord>();
    if (updateSameMonthDuplicates) {
      for (const pair of parsed.sameMonthDuplicates) {
        updatedSameMonthMap.set(
          pair.existing.id,
          mergeProductIntoExisting(pair.existing, pair.incoming)
        );
      }
    }

    if (normalizedCleanImports.length > 0 || updatedSameMonthMap.size > 0) {
      const toSync = [
        ...Array.from(updatedSameMonthMap.values()),
        ...normalizedCleanImports,
      ];
      setState((prev) => ({
        ...prev,
        products: [
          ...prev.products.map((p) => updatedSameMonthMap.get(p.id) ?? p),
          ...normalizedCleanImports,
        ],
      }));

      const targetConns = state.connections.filter(
        (c) =>
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      );
      const autoSyncConns = targetConns.filter((c) => c.autoSync);

      if (autoSyncConns.length > 0) {
        void (async () => {
          for (const conn of autoSyncConns) {
            setBusyConnectionId(conn.id);
            const res = await upsertProductsBatch(conn, toSync);
            updateConnectionStatus(conn.id, {
              status: res.ok ? 'connected' : 'error',
              lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
              lastMessage: res.ok
                ? res.message || `Synced ${targetMonth} Product Collection to Google Sheet.`
                : res.error || 'Product Collection sheet upload failed.',
            });
            setLiveToast(
              res.ok
                ? {
                    title: `${targetMonth} Synced to Google Sheet`,
                    detail: `${toSync.length} record(s) merged into your connected sheet (existing rows preserved).`,
                  }
                : {
                    title: 'Google Sheet Sync Failed',
                    detail:
                      res.error ||
                      'Saved locally in browser cache, but could not reach Google Apps Script.',
                  }
            );
            setBusyConnectionId(null);
          }
        })();
      } else if (targetConns.length === 0) {
        setLiveToast({
          title: 'Saved in Browser Cache Only',
          detail:
            'No Google Apps Script Web App URL is configured yet. Add your URL in Google Sheet API to push to Google Sheet.',
        });
      }
    }

    const parts: string[] = [];
    if (normalizedCleanImports.length > 0) {
      parts.push(`${normalizedCleanImports.length} new added to ${targetMonth}`);
    }
    if (parsed.sameMonthDuplicates.length > 0) {
      parts.push(
        updateSameMonthDuplicates
          ? `${updatedSameMonthMap.size} existing ${targetMonth} updated`
          : `${parsed.sameMonthDuplicates.length} same-sheet duplicate(s) blocked`
      );
    }
    if (parsed.otherMonthConflicts.length > 0) {
      parts.push(
        `${parsed.otherMonthConflicts.length} cross-month match(es) awaiting choice`
      );
    }
    if (parts.length > 0) {
      notifyToast(`${targetMonth} Sheet Upload Processed`, parts.join(' · '));
    }

    if (parsed.otherMonthConflicts.length > 0) {
      const queued: PendingProductConflict[] = parsed.otherMonthConflicts.map(
        (c, idx) => ({
          id: `conflict-upload-${Date.now()}-${idx}`,
          source: 'product_upload',
          targetMonth,
          userId: c.incoming.userId,
          userName: c.incoming.userName,
          plan: c.incoming.plan,
          reasonForLeaving: c.incoming.reasonForLeaving,
          assignedUserName: c.incoming.openBy || c.incoming.assignedUserName,
          sameMonthMatch: null,
          otherMonthMatches: c.otherMonthMatches,
          productPayload: { record: c.incoming, isNew: true },
        })
      );
      setProductConflictQueue((prev) => [...prev, ...queued]);
    }
  };

  // Conflict Modal Resolution Handlers
  const activeProductConflict = productConflictQueue[0] ?? null;

  const shiftProductConflict = () => {
    setProductConflictQueue((prev) => prev.slice(1));
  };

  const handleConflictChooseTargetMonth = (patch?: DuplicateResolutionPatch) => {
    const conflict = productConflictQueue[0];
    if (!conflict) return;

    const { targetMonth, sameMonthMatch, taskPayload, productPayload } = conflict;

    if (taskPayload) {
      const { task, assignedUser } = taskPayload;
      if (sameMonthMatch) {
        const mergedBase = mergeTaskIntoProductRecord(
          sameMonthMatch,
          task,
          assignedUser,
          activeUser.name,
          state.officeRules
        );
        const finalMerged = patch
          ? applyDuplicatePatchToProductRecord(mergedBase, patch)
          : mergedBase;
        commitProductRecord(
          finalMerged,
          false,
          task,
          `Updated Existing ${targetMonth} Entry (${finalMerged.userId})`,
          `${task.name} (${task.username}) updated in ${targetMonth} · ONU: ${finalMerged.onu}, Fiber: ${finalMerged.fiber}, TJ: ${finalMerged.tj}, Adapter: ${finalMerged.adapter}.`
        );
      } else {
        const existingMonthProducts = state.products.filter(
          (p) => p.month === targetMonth
        );
        const newProduct = buildProductRecordFromTask(
          task,
          targetMonth,
          assignedUser,
          activeUser.name,
          existingMonthProducts,
          state.officeRules
        );
        commitProductRecord(
          newProduct,
          true,
          task,
          `Added to ${targetMonth} Collection (${newProduct.userId})`,
          `${task.name} (${task.username}) added in ${targetMonth} (previous month kept intact) · Assigned to ${assignedUser.name}.`
        );
      }
    } else if (productPayload) {
      const { record, isNew } = productPayload;
      if (sameMonthMatch) {
        const mergedBase = mergeProductIntoExisting(sameMonthMatch, record);
        const finalMerged = patch
          ? applyDuplicatePatchToProductRecord(mergedBase, patch)
          : mergedBase;
        commitProductRecord(
          finalMerged,
          false,
          undefined,
          `Updated Existing ${targetMonth} Entry (${finalMerged.userId})`,
          `Updated existing ${targetMonth} record (${finalMerged.onu} ONU / ${finalMerged.fiber} Fiber) instead of creating a duplicate row.`
        );
      } else {
        const monthRecords = state.products.filter((p) => p.month === targetMonth);
        const finalRecord =
          isNew && !record.slNo
            ? { ...record, slNo: getNextSerialNumber(monthRecords) }
            : record;
        commitProductRecord(finalRecord, isNew);
      }
    }

    shiftProductConflict();
  };

  const handleConflictChooseOtherMonth = (
    existingOtherRecord: ProductCollectionRecord,
    patch?: DuplicateResolutionPatch
  ) => {
    const conflict = productConflictQueue[0];
    if (!conflict) return;

    const { taskPayload, productPayload } = conflict;

    let updatedOther: ProductCollectionRecord = existingOtherRecord;
    let removedTask: TaskItem | undefined;

    if (taskPayload) {
      updatedOther = mergeTaskIntoProductRecord(
        existingOtherRecord,
        taskPayload.task,
        taskPayload.assignedUser,
        activeUser.name,
        state.officeRules
      );
      removedTask = taskPayload.task;
    } else if (productPayload) {
      updatedOther = mergeProductIntoExisting(
        existingOtherRecord,
        productPayload.record
      );
    }

    const finalUpdated = patch
      ? applyDuplicatePatchToProductRecord(updatedOther, patch)
      : updatedOther;

    commitProductRecord(
      finalUpdated,
      false,
      removedTask,
      `Updated Existing ${existingOtherRecord.month} Sheet (${finalUpdated.userId})`,
      `Updated ${existingOtherRecord.month} record for ${finalUpdated.userName} (@${finalUpdated.userId}) directly — ONU: ${finalUpdated.onu}, Fiber: ${finalUpdated.fiber}, TJ: ${finalUpdated.tj}, Adapter: ${finalUpdated.adapter}${
        finalUpdated.reasonForLeaving
          ? `, Reason: ${finalUpdated.reasonForLeaving}`
          : ''
      }.`
    );

    if (!patch) {
      if (navigateToTab('product_collection')) {
        setSelectedMonth(existingOtherRecord.month);
        const canEditTarget = canUserControlProductRecord(
          activeUser,
          state.roles,
          finalUpdated,
          state.monthLocks
        );
        if (canEditTarget.allowed) {
          setExternalEditProductId(existingOtherRecord.id);
        }
      }
    }

    shiftProductConflict();
  };

  const handleAddManualTask = async (input: {
    name: string;
    custId: string;
    username: string;
    packagePlan: string;
    productRecoveryDate: string;
    reasonForLeaving: string;
    address: string;
    callRemarks: string;
    callBy: string;
  }) => {
    if (!can('add_task') && !can('manage_tasks')) {
      setLiveToast({
        title: 'Add Permission Required',
        detail: 'Your role does not have permission to add customers to Task List.',
      });
      return;
    }

    const newTask = buildManualTaskRecord({
      name: input.name,
      custId: input.custId,
      username: input.username,
      packagePlan: input.packagePlan,
      productRecoveryDate: input.productRecoveryDate,
      reasonForLeaving: input.reasonForLeaving,
      address: input.address,
      callRemarks: input.callRemarks,
      callBy: input.callBy,
      actorUser: activeUser,
      users: state.users,
      existingTasks: state.tasks,
      officeRules: state.officeRules,
    });

    setState((prev) => ({
      ...prev,
      tasks: [newTask, ...prev.tasks],
    }));

    const recoveryDateLabel = newTask.productRecoveryDate || 'Scheduled';
    const isDueNow = (() => {
      if (!input.productRecoveryDate.trim()) return false;
      const nowLocal = new Date();
      const todayIso = `${nowLocal.getFullYear()}-${String(nowLocal.getMonth() + 1).padStart(
        2,
        '0'
      )}-${String(nowLocal.getDate()).padStart(2, '0')}`;
      return input.productRecoveryDate <= todayIso;
    })();

    notifyToast(
      isDueNow
        ? `Ajke Product Open Korte Hobe: ${newTask.name}`
        : `Added Task for ${newTask.name} (@${newTask.username})`,
      isDueNow
        ? `Cust ID: ${newTask.custId || '—'} · ${newTask.packagePlan} · Product Recovery Date: ${recoveryDateLabel}`
        : `${newTask.packagePlan} · Product Open Reminder set for ${recoveryDateLabel}`
    );

    if (newTask.productRecoveryDate) {
      triggerReminderWebPush(
        isDueNow
          ? `Ajke Product Open Korte Hobe (${newTask.name})`
          : `Product Open Reminder Scheduled (${recoveryDateLabel})`,
        formatReminderNotificationBody({
          name: newTask.name,
          custId: newTask.custId,
          username: newTask.username,
          reason: isDueNow
            ? `Ajke ei user er product open korte hobe (${recoveryDateLabel})`
            : `Product Open Date: ${recoveryDateLabel}`,
        }),
        `rem-pr-task-${newTask.id}`
      );
    }

    const autoSyncConns = state.connections.filter(
      (c) =>
        c.autoSync &&
        (c.target === 'task_list' || c.target === 'unified') &&
        isValidAppsScriptUrl(c.webAppUrl)
    );
    for (const conn of autoSyncConns) {
      setBusyConnectionId(conn.id);
      const res = await syncTaskRecordToSheet(conn, newTask, 'upsert');
      updateConnectionStatus(conn.id, {
        status: res.ok ? 'connected' : 'error',
        lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
        lastMessage: res.ok
          ? res.message || `Synced manual task ${newTask.username} to Task List sheet.`
          : res.error || 'Failed to sync task to Google Sheet.',
      });
      setBusyConnectionId(null);
    }
  };

  const handleBulkImportPhoneCalls = async (
    imported: PhoneCallRecord[],
    skippedCount: number,
    duplicateUsernames: string[],
    missingRecords: PhoneCallRecord[]
  ) => {
    if (imported.length > 0) {
      setState((prev) => ({
        ...prev,
        phoneCalls: [...prev.phoneCalls, ...imported],
      }));
    }

    const detailParts: string[] = [];
    if (imported.length > 0) {
      detailParts.push(`Imported ${imported.length} new subscriber(s)`);
    }
    if (skippedCount > 0) {
      detailParts.push(
        `Blocked ${skippedCount} duplicate(s) (not updated: ${duplicateUsernames
          .slice(0, 4)
          .join(', ')})`
      );
    }
    if (missingRecords.length > 0) {
      detailParts.push(
        `${missingRecords.length} existing user(s) missing from upload — check billing software (${missingRecords
          .slice(0, 4)
          .map((m) => m.username)
          .join(', ')})`
      );
    }

    if (detailParts.length > 0) {
      notifyToast(
        missingRecords.length > 0
          ? `Billing Upload Check: ${missingRecords.length} User(s) Not Updated`
          : `Uploaded ${imported.length} Subscribers to Phone Call`,
        detailParts.join(' · ')
      );
    }

    if (imported.length > 0) {
      const targetConns = state.connections.filter(
        (c) =>
          (c.target === 'phone_call' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      );
      const autoSyncConns = targetConns.filter((c) => c.autoSync);

      if (autoSyncConns.length > 0) {
        for (const conn of autoSyncConns) {
          setBusyConnectionId(conn.id);
          const res = await upsertPhoneCallsBatch(conn, imported);
          updateConnectionStatus(conn.id, {
            status: res.ok ? 'connected' : 'error',
            lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
            lastMessage: res.ok
              ? res.message || `Merged ${imported.length} Phone Call rows into Google Sheet.`
              : res.error || 'Phone Call upload to Google Sheet failed.',
          });
          setLiveToast(
            res.ok
              ? {
                  title: 'Phone Call Uploaded to Google Sheet',
                  detail: `${imported.length} new subscriber(s) merged into Phone Call tab (existing Google Sheet rows kept safe).`,
                }
              : {
                  title: 'Google Sheet Upload Failed',
                  detail:
                    res.error ||
                    'Saved locally in browser cache only. Check your Apps Script Web App URL and Who has access = Anyone.',
                }
          );
          setBusyConnectionId(null);
        }
      } else if (targetConns.length === 0) {
        setLiveToast({
          title: 'Saved in Browser Cache Only',
          detail:
            'No Google Apps Script Web App URL is set. Go to Google Sheet API to connect your Google Sheet so uploads push automatically.',
        });
      } else {
        setLiveToast({
          title: 'Auto-Sync Disabled on Google Sheet',
          detail:
            'Saved in browser cache. Click Sync Sheet or enable Auto-Sync on Save in Google Sheet API to push rows.',
        });
      }
    }
  };

  const handleClearPhoneCallQueue = () => {
    setState((prev) => ({
      ...prev,
      phoneCalls: [],
    }));

    setLiveToast({
      title: 'Cleared Browser Cache Only',
      detail:
        'Local Phone Call cache removed from browser. Your Google Sheet rows remain untouched.',
    });
  };

  const handleClearLocalOperationalCache = () => {
    setState((prev) => ({
      ...prev,
      products: [],
      phoneCalls: [],
      tasks: [],
      callLogs: [],
      taskMessages: [],
      mockDataPurged: true,
    }));
    setLiveToast({
      title: 'Browser Cache Cleared',
      detail:
        'All cached local records removed. Your Google Sheet URL, users, roles & settings remain intact.',
    });
  };

  // Settings Category update (propagates renames cleanly)
  const handleUpdateCategories = (
    next: SystemCategories,
    renamed?: {
      key: Exclude<keyof SystemCategories, 'callReasonRules'>;
      oldValue: string;
      newValue: string;
    }
  ) => {
    setState((prev) => {
      if (!renamed) {
        return { ...prev, categories: next };
      }
      const { key, oldValue, newValue } = renamed;
      const products = prev.products.map((p) => {
        if (key === 'plans' && p.plan === oldValue) return { ...p, plan: newValue };
        if (key === 'reasonsForLeaving' && p.reasonForLeaving === oldValue)
          return { ...p, reasonForLeaving: newValue };
        if (key === 'lineCategories' && p.lineCategory === oldValue)
          return { ...p, lineCategory: newValue };
        if (key === 'openByStaff' && p.openBy === oldValue)
          return { ...p, openBy: newValue };
        if (key === 'equipmentStatuses') {
          return {
            ...p,
            onu: p.onu === oldValue ? newValue : p.onu,
            fiber: p.fiber === oldValue ? newValue : p.fiber,
            tj: p.tj === oldValue ? newValue : p.tj,
            adapter: p.adapter === oldValue ? newValue : p.adapter,
          };
        }
        return p;
      });
      const phoneCalls = prev.phoneCalls.map((c) => {
        if (key === 'plans' && c.packageName === oldValue)
          return { ...c, packageName: newValue };
        if (key === 'callReasons' && c.reason === oldValue)
          return { ...c, reason: newValue };
        return c;
      });
      const tasks = prev.tasks.map((t) => {
        if (key === 'plans' && t.packagePlan === oldValue)
          return { ...t, packagePlan: newValue };
        if (key === 'callReasons' && t.callReason === oldValue)
          return { ...t, callReason: newValue };
        return t;
      });
      const callLogs = prev.callLogs.map((l) =>
        key === 'callReasons' && l.reason === oldValue
          ? { ...l, reason: newValue }
          : l
      );

      return {
        ...prev,
        categories: next,
        products,
        phoneCalls,
        tasks,
        callLogs,
      };
    });

    notifyToast(
      renamed
        ? `Renamed "${renamed.oldValue}" → "${renamed.newValue}"`
        : 'Updated Dropdown Categories',
      `System dropdown options updated by ${activeUser.name}`
    );
    autoSyncCategories(next);
  };

  // Google Apps Script API handlers
  const updateConnectionStatus = (
    id: string,
    patch: Partial<AppsScriptConnection>
  ) => {
    setState((prev) => ({
      ...prev,
      connections: prev.connections.map((c) =>
        c.id === id ? { ...c, ...patch } : c
      ),
    }));
  };

  const handleTestConnection = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await testAppsScriptConnection(conn);
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? res.message || 'Connected to Google Apps Script successfully.'
        : res.error || 'Connection failed.',
    });
    notifyToast(
      res.ok ? `Connected ${conn.name}` : `Connection Failed: ${conn.name}`,
      res.ok ? res.message || 'API verified.' : res.error || 'Check deployment URL.'
    );
    setBusyConnectionId(null);
  };

  // Safe non-overlapping 10-second background Auto-Sync for all modified tabs (including Users, Roles & Settings)
  useEffect(() => {
    const timer = window.setInterval(() => {
      if (syncInFlightRef.current) return;
      const d = dirtySyncRef.current;
      const anyDirty =
        d.products ||
        d.phoneCalls ||
        d.tasks ||
        d.callLogs ||
        d.usersRoles ||
        d.categories;
      if (!anyDirty) return;

      const snapshot = latestStateRef.current;
      const envUrl = serverEnvGasUrlRef.current;
      const targets = snapshot.connections
        .map((c) =>
          !c.webAppUrl?.trim() && envUrl ? { ...c, webAppUrl: envUrl } : c
        )
        .filter(
          (c) =>
            c.autoSync &&
            c.target === 'unified' &&
            isValidAppsScriptUrl(c.webAppUrl)
        );
      if (targets.length === 0) return;

      const batchFlags: DirtySyncFlags = { ...d };
      dirtySyncRef.current = {
        products: false,
        phoneCalls: false,
        tasks: false,
        callLogs: false,
        usersRoles: false,
        categories: false,
      };
      setHasPendingAutoSync(false);
      syncInFlightRef.current = true;

      void (async () => {
        try {
          for (const conn of targets) {
            const res = await syncDirtyTabsToSheet(conn, batchFlags, snapshot);
            if (!res.ok) {
              dirtySyncRef.current = {
                products: dirtySyncRef.current.products || batchFlags.products,
                phoneCalls: dirtySyncRef.current.phoneCalls || batchFlags.phoneCalls,
                tasks: dirtySyncRef.current.tasks || batchFlags.tasks,
                callLogs: dirtySyncRef.current.callLogs || batchFlags.callLogs,
                usersRoles: dirtySyncRef.current.usersRoles || batchFlags.usersRoles,
                categories: dirtySyncRef.current.categories || batchFlags.categories,
              };
              refreshPendingFlag();
              updateConnectionStatus(conn.id, {
                status: 'error',
                lastMessage: res.error || 'Auto-sync failed — will retry in 10s.',
              });
              notifyToast(
                'Auto-Sync (10s) Failed',
                res.error || 'Could not sync changes to Google Sheet. Will retry in 10s.'
              );
            } else {
              updateConnectionStatus(conn.id, {
                status: 'connected',
                lastSyncedAt: new Date().toISOString(),
                lastMessage: res.message
                  ? `Auto-synced (10s) · ${res.message}`
                  : 'Auto-synced (10s) with Google Sheet.',
              });
            }
          }
        } finally {
          syncInFlightRef.current = false;
        }
      })();
    }, 10000);

    return () => window.clearInterval(timer);
  }, [refreshPendingFlag, notifyToast]);

  const autoSyncUsersAndRoles = useCallback(
    (
      _nextUsers: UserAccount[],
      _nextRoles: RoleDefinition[],
      _connectionsOverride?: AppsScriptConnection[]
    ) => {
      dirtySyncRef.current.usersRoles = true;
      refreshPendingFlag();
    },
    [refreshPendingFlag]
  );

  const handleManualSyncUsers = async () => {
    const unifiedConns = state.connections
      .map((c) =>
        !c.webAppUrl?.trim() && serverEnvGasUrl
          ? { ...c, webAppUrl: serverEnvGasUrl }
          : c
      )
      .filter((c) => c.target === 'unified' && isValidAppsScriptUrl(c.webAppUrl));
    if (unifiedConns.length === 0) {
      navigateToTab(
        'google_sheet_api',
        'Paste your Google Sheet Web App URL first to sync Users & Roles.'
      );
      return;
    }
    if (syncInFlightRef.current) return;
    syncInFlightRef.current = true;
    try {
      for (const conn of unifiedConns) {
        setBusyConnectionId(conn.id);
        const res = await syncUsersAndRolesToSheet(conn, state.users, state.roles);
        if (res.ok) {
          dirtySyncRef.current.usersRoles = false;
          refreshPendingFlag();
        }
        updateConnectionStatus(conn.id, {
          status: res.ok ? 'connected' : 'error',
          lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
          lastMessage: res.ok
            ? res.message ||
              `Synced ${state.users.length} Users & ${state.roles.length} Roles to Google Sheet.`
            : res.error || 'Failed to sync Users & Roles to Google Sheet.',
        });
        notifyToast(
          res.ok ? 'Users & Roles Synced' : 'Users & Roles Sync Failed',
          res.ok
            ? res.message || `${state.users.length} Users & ${state.roles.length} Roles synced.`
            : res.error || 'Check your Apps Script deployment URL and permissions.'
        );
        setBusyConnectionId(null);
      }
    } finally {
      syncInFlightRef.current = false;
    }
  };

  const autoSyncCategories = useCallback(
    (
      _nextCategories: SystemCategories,
      _connectionsOverride?: AppsScriptConnection[]
    ) => {
      dirtySyncRef.current.categories = true;
      refreshPendingFlag();
    },
    [refreshPendingFlag]
  );

  const handleManualSyncCategories = async () => {
    const unifiedConns = state.connections.filter(
      (c) => c.target === 'unified' && isValidAppsScriptUrl(c.webAppUrl)
    );
    if (unifiedConns.length === 0) {
      navigateToTab(
        'google_sheet_api',
        'Configure your Google Sheet Web App URL first to sync Settings options.'
      );
      return;
    }
    for (const conn of unifiedConns) {
      setBusyConnectionId(conn.id);
      const res = await syncCategoriesToSheet(conn, state.categories);
      updateConnectionStatus(conn.id, {
        status: res.ok ? 'connected' : 'error',
        lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
        lastMessage: res.ok
          ? res.message || 'Synced Settings options to Google Sheet.'
          : res.error || 'Settings sync failed.',
      });
      notifyToast(
        res.ok ? 'Settings Options Synced to Google Sheet' : 'Settings Sync Failed',
        res.ok
          ? res.message || 'Updated Settings tab in Google Sheet.'
          : res.error || 'Could not reach Google Apps Script.'
      );
      setBusyConnectionId(null);
    }
  };

  const handleAuthenticated = useCallback(
    (user: UserAccount, newPasswordHash?: string) => {
      if (newPasswordHash) {
        const updatedUsers = state.users.map((u) =>
          u.id === user.id ? { ...u, passwordHash: newPasswordHash } : u
        );
        setState((prev) => ({
          ...prev,
          users: prev.users.map((u) =>
            u.id === user.id ? { ...u, passwordHash: newPasswordHash } : u
          ),
          activeUserId: user.id,
        }));
        autoSyncUsersAndRoles(updatedUsers, state.roles, state.connections);
      } else {
        setState((prev) => ({ ...prev, activeUserId: user.id }));
      }
      setAuthStatus('authenticated');
      setLiveToast({
        title: `Signed in as ${user.name}`,
        detail: 'Session active — refreshing will keep you logged in.',
      });
    },
    [autoSyncUsersAndRoles, state.users, state.roles, state.connections]
  );

  const handleLogout = useCallback(() => {
    void logoutAuthSession();
    pushedReminderKeysRef.current.clear();
    pushedTaskMsgKeysRef.current.clear();
    setAuthStatus('unauthenticated');
    setLiveToast({
      title: 'Signed Out',
      detail: 'Your session has been closed. Sign in to continue.',
    });
  }, []);

  const handleDismissTaskMessage = useCallback(
    (msg: TaskAssignmentMessage) => {
      const targetProd = state.products.find((p) => p.id === msg.productId);
      const updatedProd = targetProd
        ? { ...targetProd, taskAlertPending: false }
        : undefined;

      setState((prev) => ({
        ...prev,
        taskMessages: (prev.taskMessages ?? []).map((m) =>
          m.id === msg.id || m.productId === msg.productId
            ? { ...m, read: true }
            : m
        ),
        products: updatedProd
          ? prev.products.map((p) => (p.id === updatedProd.id ? updatedProd : p))
          : prev.products,
      }));

      if (updatedProd) {
        state.connections
          .filter(
            (c) =>
              c.autoSync &&
              (c.target === 'product_collection' || c.target === 'unified') &&
              isValidAppsScriptUrl(c.webAppUrl)
          )
          .forEach((conn) => {
            void syncProductRecordToSheet(conn, updatedProd);
          });
      }
    },
    [state.products, state.connections]
  );

  const handleSaveSelfCredentials = useCallback(
    async (updatedUser: UserAccount) => {
      const normalizedUser: UserAccount = isFixedAdminUser(updatedUser)
        ? {
            ...updatedUser,
            id: FIXED_ADMIN_ACCOUNT.id,
            name: FIXED_ADMIN_ACCOUNT.name,
            email: FIXED_ADMIN_ACCOUNT.email,
            department: FIXED_ADMIN_ACCOUNT.department,
            roleId: FIXED_ADMIN_ACCOUNT.roleId,
            active: true,
          }
        : updatedUser;
      const nextUsers = ensureFixedAdminUser(
        state.users.map((u) =>
          u.id === normalizedUser.id ? normalizedUser : u
        )
      );
      setState((prev) => ({
        ...prev,
        users: ensureFixedAdminUser(
          prev.users.map((u) =>
            u.id === normalizedUser.id ? normalizedUser : u
          )
        ),
      }));

      const unifiedConns = state.connections
        .map((c) =>
          !c.webAppUrl?.trim() && serverEnvGasUrl
            ? { ...c, webAppUrl: serverEnvGasUrl }
            : c
        )
        .filter(
          (c) =>
            c.autoSync &&
            c.target === 'unified' &&
            isValidAppsScriptUrl(c.webAppUrl)
        );

      let syncedOk = false;
      for (const conn of unifiedConns) {
        let res = await syncUserRecordToSheet(conn, normalizedUser, state.roles);
        if (!res.ok && /unknown action/i.test(res.error || '')) {
          res = await syncUsersAndRolesToSheet(conn, nextUsers, state.roles);
        }
        if (res.ok) syncedOk = true;
        updateConnectionStatus(conn.id, {
          status: res.ok ? 'connected' : 'error',
          lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
          lastMessage: res.ok
            ? res.message || `Updated credentials for ${normalizedUser.name} in Google Sheet.`
            : res.error || 'Failed to sync user credentials to Google Sheet.',
        });
      }

      notifyToast(
        syncedOk ? 'Credentials Synced to Google Sheet' : 'Credentials Saved Locally Only',
        syncedOk
          ? `Username & password updated live in Google Sheet for ${normalizedUser.name}`
          : unifiedConns.length === 0
          ? `Saved locally for ${normalizedUser.name} (Google Sheet URL not connected)`
          : `Saved locally for ${normalizedUser.name} — Google Sheet sync failed`
      );
    },
    [state.users, state.roles, state.connections, notifyToast]
  );

  const handleInitSheets = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await initializeMonthlySheets(
      conn,
      state.categories,
      state.users,
      state.roles
    );
    if (res.ok && conn.target === 'unified') {
      await syncUsersAndRolesToSheet(conn, state.users, state.roles);
    }
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? res.message ||
          'Initialized Jan-Dec, Phone Call, Task List, Users, Roles & Settings sheets.'
        : res.error || 'Initialization failed.',
    });
    notifyToast(
      res.ok ? `Initialized Sheets on ${conn.name}` : `Init Failed: ${conn.name}`,
      res.ok ? res.message || 'Sheet tabs initialized.' : res.error || ''
    );
    setBusyConnectionId(null);
  };

  const handlePushConnection = async (conn: AppsScriptConnection) => {
    const resolvedConn =
      !conn.webAppUrl?.trim() && serverEnvGasUrl
        ? { ...conn, webAppUrl: serverEnvGasUrl }
        : conn;
    if (!isValidAppsScriptUrl(resolvedConn.webAppUrl)) {
      navigateToTab(
        'google_sheet_api',
        'Paste your Google Sheet Web App URL first to run Full Sheet Sync.'
      );
      return;
    }
    if (syncInFlightRef.current) return;
    syncInFlightRef.current = true;
    setBusyConnectionId(conn.id);
    try {
      const res = await syncAllRecordsToSheet(
        resolvedConn,
        state.products,
        state.phoneCalls,
        state.tasks,
        state.callLogs,
        undefined,
        state.users,
        state.roles,
        state.categories
      );
      if (res.ok) {
        clearAllDirtyFlags();
      }
      updateConnectionStatus(conn.id, {
        status: res.ok ? 'connected' : 'error',
        lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
        lastMessage: res.ok
          ? res.message || 'Full Sheet Sync completed (all tabs updated).'
          : res.error || 'Full Sheet Sync failed.',
      });
      notifyToast(
        res.ok ? 'Full Sheet Sync Complete' : `Full Sync Failed: ${conn.name}`,
        res.ok ? res.message || 'All Google Sheet tabs updated.' : res.error || ''
      );
    } finally {
      setBusyConnectionId(null);
      syncInFlightRef.current = false;
    }
  };

  const handlePullConnection = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await pullAllRecordsFromSheet(conn);
    if (res.ok && res.data) {
      const pullProducts =
        conn.target === 'product_collection' || conn.target === 'unified';
      const pullPhoneCalls =
        conn.target === 'phone_call' || conn.target === 'unified';
      const pullTasks = conn.target === 'task_list' || conn.target === 'unified';
      const pullUnified = conn.target === 'unified';

      skipDirtyRef.current = true;
      setState((prev) => {
        const pulledRoles =
          pullUnified && res.data?.roles && res.data.roles.length > 0
            ? res.data.roles.map((r) =>
                r.id === 'role-super-admin'
                  ? { ...r, permissions: ALL_PERMISSIONS.map((p) => p.key) }
                  : {
                      ...r,
                      permissions: r.permissions.filter(
                        (p) => (p as string) !== 'delete_product'
                      ),
                    }
              )
            : prev.roles;
        const pulledUsers = ensureFixedAdminUser(
          pullUnified && res.data?.users && res.data.users.length > 0
            ? res.data.users.map((u) => {
                const localMatch = prev.users.find((lu) => lu.id === u.id);
                return {
                  ...u,
                  passwordHash: u.passwordHash || localMatch?.passwordHash,
                  ...(Array.isArray(u.customPermissions)
                    ? {
                        customPermissions: u.customPermissions.filter(
                          (p) => (p as string) !== 'delete_product'
                        ),
                      }
                    : {}),
                };
              })
            : prev.users
        );
        const nextActiveUserId = pulledUsers.some((u) => u.id === prev.activeUserId)
          ? prev.activeUserId
          : pulledUsers[0]?.id ?? prev.activeUserId;

        const remoteCats = pullUnified ? res.data?.categories : undefined;
        const mergedCategories: SystemCategories = remoteCats
          ? {
              plans:
                Array.isArray(remoteCats.plans) && remoteCats.plans.length > 0
                  ? remoteCats.plans
                  : prev.categories.plans,
              reasonsForLeaving:
                Array.isArray(remoteCats.reasonsForLeaving) &&
                remoteCats.reasonsForLeaving.length > 0
                  ? remoteCats.reasonsForLeaving
                  : prev.categories.reasonsForLeaving,
              lineCategories:
                Array.isArray(remoteCats.lineCategories) &&
                remoteCats.lineCategories.length > 0
                  ? remoteCats.lineCategories
                  : prev.categories.lineCategories,
              openByStaff:
                Array.isArray(remoteCats.openByStaff) &&
                remoteCats.openByStaff.length > 0
                  ? remoteCats.openByStaff
                  : prev.categories.openByStaff,
              callReasons:
                Array.isArray(remoteCats.callReasons) &&
                remoteCats.callReasons.length > 0
                  ? remoteCats.callReasons
                  : prev.categories.callReasons,
              equipmentStatuses:
                Array.isArray(remoteCats.equipmentStatuses) &&
                remoteCats.equipmentStatuses.length > 0
                  ? remoteCats.equipmentStatuses
                  : prev.categories.equipmentStatuses,
              callReasonRules: {
                ...(prev.categories.callReasonRules ?? {}),
                ...(remoteCats.callReasonRules ?? {}),
              },
            }
          : prev.categories;

        return {
          ...prev,
          products:
            pullProducts && res.data?.products && res.data.products.length > 0
              ? res.data.products
              : prev.products,
          phoneCalls:
            pullPhoneCalls &&
            res.data?.phoneCalls &&
            res.data.phoneCalls.length > 0
              ? res.data.phoneCalls
              : prev.phoneCalls,
          tasks:
            pullTasks && res.data?.tasks && res.data.tasks.length > 0
              ? res.data.tasks
              : prev.tasks,
          callLogs:
            pullPhoneCalls &&
            res.data?.callLogs &&
            res.data.callLogs.length > 0
              ? res.data.callLogs
              : prev.callLogs,
          categories: mergedCategories,
          roles: pulledRoles,
          users: pulledUsers,
          activeUserId: nextActiveUserId,
        };
      });
    }
    const pullSummary =
      res.ok && res.data
        ? `Pulled ${res.data.users?.length ?? 0} Users, ${
            res.data.phoneCalls?.length ?? 0
          } Phone Calls, ${res.data.tasks?.length ?? 0} Tasks, ${
            res.data.products?.length ?? 0
          } Products, ${res.data.callLogs?.length ?? 0} Call Logs from Google Sheet.`
        : '';
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? pullSummary || 'Pulled latest records, users/roles & settings from Google Sheet.'
        : res.error || 'Pull failed.',
    });
    notifyToast(
      res.ok ? `Pulled Live Sheet Data (${conn.name})` : `Pull Failed: ${conn.name}`,
      res.ok
        ? pullSummary || 'Portal tables & settings updated from Google Sheet.'
        : res.error || ''
    );
    setBusyConnectionId(null);
  };

  const handleQuickSyncForTarget = async (
    target: 'product_collection' | 'phone_call' | 'task_list'
  ) => {
    const matching = state.connections.filter(
      (c) =>
        (c.target === target || c.target === 'unified') &&
        isValidAppsScriptUrl(c.webAppUrl)
    );
    if (matching.length === 0) {
      navigateToTab(
        'google_sheet_api',
        'Ask an admin with Google Sheet API access to configure the Web App URL.'
      );
      if (canAccessTab('google_sheet_api')) {
        setLiveToast({
          title: 'Connect Google Apps Script First',
          detail:
            'Deploy Code.gs in Google Sheets and paste your Web App URL on the Google Sheet API page.',
        });
      }
      return;
    }
    for (const conn of matching) {
      if (target === 'phone_call') {
        if (state.phoneCalls.length === 0) {
          await handlePullConnection(conn);
        } else {
          setBusyConnectionId(conn.id);
          const res = await upsertPhoneCallsBatch(conn, state.phoneCalls);
          updateConnectionStatus(conn.id, {
            status: res.ok ? 'connected' : 'error',
            lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
            lastMessage: res.ok
              ? res.message || 'Merged Phone Call rows to Google Sheet.'
              : res.error || 'Sync failed.',
          });
          setLiveToast({
            title: res.ok ? 'Phone Call Synced to Sheet' : 'Phone Call Sync Failed',
            detail: res.ok
              ? res.message || 'Merged local Phone Call rows into Google Sheet.'
              : res.error || 'Could not reach Google Apps Script.',
          });
          setBusyConnectionId(null);
        }
      } else if (target === 'product_collection') {
        if (state.products.length === 0) {
          await handlePullConnection(conn);
        } else {
          setBusyConnectionId(conn.id);
          const res = await upsertProductsBatch(conn, state.products);
          updateConnectionStatus(conn.id, {
            status: res.ok ? 'connected' : 'error',
            lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
            lastMessage: res.ok
              ? res.message || 'Merged Product Collection rows to Google Sheet.'
              : res.error || 'Sync failed.',
          });
          setLiveToast({
            title: res.ok ? 'Product Collection Synced' : 'Product Collection Sync Failed',
            detail: res.ok
              ? res.message || 'Merged local Product Collection rows into Google Sheet.'
              : res.error || 'Could not reach Google Apps Script.',
          });
          setBusyConnectionId(null);
        }
      } else {
        if (state.tasks.length === 0) {
          await handlePullConnection(conn);
        } else {
          await handlePushConnection(conn);
        }
      }
    }
  };

  if (authStatus !== 'authenticated') {
    return (
      <>
        <LoginView
          users={state.users}
          isCheckingSession={authStatus === 'checking'}
          onAuthenticated={handleAuthenticated}
        />
        <OfflineIndicator />
      </>
    );
  }

  return (
    <div className="min-h-screen apple-glass-canvas text-slate-900 flex flex-col sm:flex-row">
      <SideNav
        activeTab={activeTab}
        onSelectTab={(tab) => {
          if (tab === 'settings') {
            setSettingsInitialSubTab('categories');
          }
          navigateToTab(tab);
        }}
        pendingTaskCount={pendingTaskCount}
        pendingProductCount={pendingProductCount}
        connectedSheetsCount={connectedSheetsCount}
        activeAlerts={activeAlerts}
        webPushEnabled={state.webPushEnabled}
        webPushPermission={webPushPermission}
        onEnableWebPush={handleEnableWebPush}
        onToggleWebPush={(enabled) =>
          setState((prev) => ({ ...prev, webPushEnabled: enabled }))
        }
        roles={state.roles}
        activeUser={activeUser}
        onLogout={handleLogout}
        onOpenProfileModal={() => setProfileModalOpen(true)}
      />

      {/* Main Content */}
      <main className="flex-1 min-w-0">
        <div className="max-w-[1400px] w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8">
          {/* Task List Assignee Auto-Message Inbox */}
          {unreadTaskMessagesForActiveUser.length > 0 && (
            <div className="mb-5 glass-panel rounded-2xl p-4 border border-blue-200/80 bg-blue-50/75 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <span className="inline-flex items-center gap-2 text-xs font-bold text-[#0071e3]">
                  <ClipboardList className="w-4 h-4" />
                  Assigned Task Auto-Message ({unreadTaskMessagesForActiveUser.length})
                </span>
                <span className="text-[11px] font-medium text-slate-500">
                  Assigned directly to {activeUser.name}
                </span>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {unreadTaskMessagesForActiveUser.map((msg) => (
                  <div
                    key={msg.id}
                    className="rounded-xl bg-white/85 border border-blue-100 px-3.5 py-2.5 flex items-start justify-between gap-3"
                  >
                    <div className="min-w-0 space-y-1 text-[11px]">
                      <p className="font-semibold text-slate-900">
                        {msg.targetMonth} Collection · Assigned by {msg.assignedBy}
                      </p>
                      <div className="grid grid-cols-[72px_1fr] gap-x-2 gap-y-0.5 text-slate-700">
                        <span className="text-slate-500 font-medium">Name:</span>
                        <span className="font-semibold text-slate-900 truncate">
                          {msg.customerName}
                        </span>
                        <span className="text-slate-500 font-medium">Cust ID:</span>
                        <span className="font-mono text-slate-800">{msg.custId}</span>
                        <span className="text-slate-500 font-medium">User Name:</span>
                        <span className="font-mono font-semibold text-[#0071e3] truncate">
                          @{msg.username}
                        </span>
                        <span className="text-slate-500 font-medium">Reason:</span>
                        <span className="text-slate-800 truncate">{msg.reason}</span>
                      </div>
                    </div>
                    <div className="flex flex-col gap-1.5 shrink-0">
                      {canAccessTab('product_collection') && (
                        <button
                          type="button"
                          onClick={() => {
                            handleDismissTaskMessage(msg);
                            if (navigateToTab('product_collection')) {
                              setSelectedMonth(msg.targetMonth);
                            }
                          }}
                          className="px-2.5 py-1 text-[11px] font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-lg cursor-pointer"
                        >
                          Open
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => handleDismissTaskMessage(msg)}
                        className="inline-flex items-center justify-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer"
                      >
                        <Check className="w-3 h-3" />
                        Got it
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Today's Product Open / Recovery Reminder Banner */}
          {(() => {
            const visibleRecoveryAlerts = activeAlerts.productRecoveryReminders.filter(
              (r) => !dismissedRecoveryAlertIds.includes(r.id)
            );
            if (visibleRecoveryAlerts.length === 0) return null;
            return (
              <div className="mb-5 glass-panel rounded-2xl p-4 border border-amber-300/80 bg-amber-50/80 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="inline-flex items-center gap-2 text-xs font-bold text-amber-800">
                    <PackageCheck className="w-4 h-4" />
                    Product Open Reminder ({visibleRecoveryAlerts.length}) — Ajke ei user er product open korte hobe
                  </span>
                  {canAccessTab('call_reminders') && (
                    <button
                      type="button"
                      onClick={() => navigateToTab('call_reminders')}
                      className="text-[11px] font-semibold text-amber-800 hover:text-amber-950 underline cursor-pointer"
                    >
                      View all in Call Reminders
                    </button>
                  )}
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                  {visibleRecoveryAlerts.map((item) => (
                    <div
                      key={item.id}
                      className="rounded-xl bg-white/90 border border-amber-200 px-3.5 py-2.5 flex items-start justify-between gap-3"
                    >
                      <div className="min-w-0 space-y-1 text-[11px]">
                        <p className="font-semibold text-amber-900">
                          Ajke ei user er product open korte hobe · {item.scheduledDate}
                        </p>
                        <div className="grid grid-cols-[72px_1fr] gap-x-2 gap-y-0.5 text-slate-700">
                          <span className="text-slate-500 font-medium">Name:</span>
                          <span className="font-semibold text-slate-900 truncate">
                            {item.customerName}
                          </span>
                          <span className="text-slate-500 font-medium">Cust ID:</span>
                          <span className="font-mono text-slate-800">{item.custId}</span>
                          <span className="text-slate-500 font-medium">User Name:</span>
                          <span className="font-mono font-semibold text-[#0071e3] truncate">
                            @{item.username}
                          </span>
                        </div>
                      </div>
                      <div className="flex flex-col gap-1.5 shrink-0">
                        {item.source === 'task' && canAccessTab('task_list') && (
                          <button
                            type="button"
                            onClick={() => {
                              setDismissedRecoveryAlertIds((prev) =>
                                prev.includes(item.id) ? prev : [...prev, item.id]
                              );
                              if (navigateToTab('task_list')) {
                                setExternalFocusTaskId(item.id.replace(/^rem-pr-task-/, ''));
                              }
                            }}
                            className="px-2.5 py-1 text-[11px] font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-lg cursor-pointer"
                          >
                            Open Task
                          </button>
                        )}
                        {item.source === 'product' && canAccessTab('pending_product') && (
                          <button
                            type="button"
                            onClick={() => {
                              setDismissedRecoveryAlertIds((prev) =>
                                prev.includes(item.id) ? prev : [...prev, item.id]
                              );
                              if (navigateToTab('pending_product')) {
                                setExternalPendingProductId(
                                  item.id.replace(/^rem-pr-prod-/, '')
                                );
                              }
                            }}
                            className="px-2.5 py-1 text-[11px] font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-lg cursor-pointer"
                          >
                            Open Pending
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() =>
                            setDismissedRecoveryAlertIds((prev) =>
                              prev.includes(item.id) ? prev : [...prev, item.id]
                            )
                          }
                          className="inline-flex items-center justify-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer"
                        >
                          <Check className="w-3 h-3" />
                          Dismiss
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            );
          })()}

          {accessibleTabs.length === 0 && (
            <div className="glass-panel rounded-3xl p-8 text-center max-w-lg mx-auto mt-10">
              <p className="font-display text-lg font-bold text-slate-900">
                No Pages Assigned to This Account
              </p>
              <p className="text-xs text-slate-600 mt-1.5">
                Ask a Super Admin to enable page permissions for{' '}
                <strong>{activeUser.name}</strong> in Settings → User Control &amp; Permissions.
              </p>
            </div>
          )}

          {activeTab === 'dashboard' && canAccessTab('dashboard') && (
            <DashboardView
              products={state.products}
              phoneCalls={state.phoneCalls}
              connections={state.connections}
              onJumpToMonth={(month) => {
                if (navigateToTab('product_collection')) {
                  setSelectedMonth(month);
                }
              }}
              onJumpToPhoneCall={() => navigateToTab('phone_call')}
              onJumpToSettings={() => navigateToTab('google_sheet_api')}
            />
          )}

          {activeTab === 'phone_call' && canAccessTab('phone_call') && (
            <PhoneCallView
              records={state.phoneCalls}
              products={state.products}
              categories={state.categories}
              roles={state.roles}
              activeUser={activeUser}
              canLogCall={can('log_phone_call')}
              canAddCustomer={can('add_phone_customer')}
              canExport={can('export_excel')}
              canSync={can('sync_sheets')}
              onLogCall={handleLogPhoneCall}
              onMarkDoneToTask={(id) => handleMarkDoneToTask(id)}
              onMarkActiveOutside={handleMarkActiveOutside}
              onJumpToTaskList={() => navigateToTab('task_list')}
              onBulkImport={handleBulkImportPhoneCalls}
              onSyncSheets={() => handleQuickSyncForTarget('phone_call')}
              onClearQueue={handleClearPhoneCallQueue}
              externalCallRecordId={externalCallRecordId}
              onClearExternalCallRecord={() => setExternalCallRecordId(null)}
              isSyncing={busyConnectionId !== null}
            />
          )}

          {activeTab === 'task_list' && canAccessTab('task_list') && (
            <TaskListView
              tasks={state.tasks}
              users={state.users}
              roles={state.roles}
              categories={state.categories}
              activeUser={activeUser}
              officeRules={state.officeRules}
              monthLocks={state.monthLocks}
              canManageTasks={can('manage_tasks')}
              canAddTask={can('add_task') || can('manage_tasks')}
              canSync={can('sync_sheets')}
              isSyncing={busyConnectionId !== null}
              onSyncSheets={() => handleQuickSyncForTarget('task_list')}
              onAddManualTask={handleAddManualTask}
              onAssignTaskToCollection={handleAssignTaskToCollection}
              onJumpToPhoneCall={() => navigateToTab('phone_call')}
              externalFocusTaskId={externalFocusTaskId}
              onClearExternalFocusTask={() => setExternalFocusTaskId(null)}
            />
          )}

          {activeTab === 'product_collection' &&
            canAccessTab('product_collection') && (
              <ProductCollectionView
                records={state.products}
                selectedMonth={selectedMonth}
                onSelectMonth={setSelectedMonth}
                categories={state.categories}
                activeUser={activeUser}
                users={state.users}
                roles={state.roles}
                officeRules={state.officeRules}
                monthLocks={state.monthLocks}
                pendingTaskCount={pendingTaskCount}
                canAdd={can('add_product')}
                canEdit={can('edit_product')}
                canUpdateOpenBy={can('update_open_by')}
                canManageMonthLocks={can('manage_month_locks')}
                canExport={can('export_excel')}
                canSync={can('sync_sheets')}
                onSaveRecord={handleSaveProduct}
                onQuickFieldChange={handleQuickProductChange}
                onBulkUploadParsed={handleBulkProductUploadParsed}
                onSyncSheets={() => handleQuickSyncForTarget('product_collection')}
                onJumpToTaskList={() => navigateToTab('task_list')}
                onJumpToMonthLockSettings={() => {
                  if (navigateToTab('settings')) {
                    setSettingsInitialSubTab('month_locks');
                  }
                }}
                externalEditProductId={externalEditProductId}
                onClearExternalEditProduct={() => setExternalEditProductId(null)}
                isSyncing={busyConnectionId !== null}
              />
            )}

          {activeTab === 'pending_product' && canAccessTab('pending_product') && (
            <PendingProductView
              records={state.products}
              categories={state.categories}
              activeUser={activeUser}
              canManagePendingProducts={can('manage_pending_products')}
              canSync={can('sync_sheets')}
              isSyncing={busyConnectionId !== null}
              onSyncSheets={() => handleQuickSyncForTarget('product_collection')}
              onUpdatePendingRecord={handleUpdatePendingProduct}
              onJumpToMonthSheet={(month) => {
                if (navigateToTab('product_collection')) {
                  setSelectedMonth(month);
                }
              }}
              externalFocusProductId={externalPendingProductId}
              onClearExternalFocusProduct={() => setExternalPendingProductId(null)}
            />
          )}

          {activeTab === 'call_reminders' && canAccessTab('call_reminders') && (
            <CallRemindersView
              phoneCalls={state.phoneCalls}
              products={state.products}
              tasks={state.tasks}
              activeUser={activeUser}
              roles={state.roles}
              officeRules={state.officeRules}
              webPushEnabled={state.webPushEnabled}
              webPushPermission={webPushPermission}
              onEnableWebPush={handleEnableWebPush}
              onToggleWebPush={(enabled) =>
                setState((prev) => ({ ...prev, webPushEnabled: enabled }))
              }
              onTestReminderWebPush={handleTestReminderWebPush}
              onCallSubscriberNow={(callRec) => {
                if (navigateToTab('phone_call')) {
                  setExternalCallRecordId(callRec.id);
                }
              }}
              onCompleteTurnOffReconnect={handleCompleteTurnOffReconnect}
              onJumpToReconnectRecord={(prod) => {
                if (navigateToTab('product_collection')) {
                  setSelectedMonth(prod.month);
                  setExternalEditProductId(prod.id);
                }
              }}
              onCallPendingProduct={(prod) => {
                if (navigateToTab('pending_product')) {
                  setExternalPendingProductId(prod.id);
                }
              }}
              onJumpToTaskRecord={(task) => {
                if (navigateToTab('task_list')) {
                  setExternalFocusTaskId(task.id);
                }
              }}
            />
          )}

          {activeTab === 'call_report' && canAccessTab('call_report') && (
            <CallReportView
              callLogs={state.callLogs}
              phoneCalls={state.phoneCalls}
              activeUser={activeUser}
              roles={state.roles}
              canExport={can('export_excel')}
            />
          )}

          {activeTab === 'google_sheet_api' && canAccessTab('google_sheet_api') && (
            <GoogleSheetApiView
              connections={state.connections}
              onUpdateConnections={(next) =>
                setState((prev) => ({ ...prev, connections: next }))
              }
              onTestConnection={handleTestConnection}
              onInitSheets={handleInitSheets}
              onPushConnection={handlePushConnection}
              onPullConnection={handlePullConnection}
              onClearLocalCache={handleClearLocalOperationalCache}
              cachedCounts={{
                phoneCalls: state.phoneCalls.length,
                tasks: state.tasks.length,
                products: state.products.length,
                callLogs: state.callLogs.length,
                users: state.users.length,
              }}
              busyConnectionId={busyConnectionId}
              canSyncSheets={can('sync_sheets')}
              serverEnvGasUrl={serverEnvGasUrl}
              hasPendingAutoSync={hasPendingAutoSync}
            />
          )}

          {activeTab === 'settings' && canAccessTab('settings') && (
            <SettingsView
              initialSubTab={settingsInitialSubTab}
              categories={state.categories}
              onUpdateCategories={handleUpdateCategories}
              roles={state.roles}
              onUpdateRoles={(next) => {
                setState((prev) => ({ ...prev, roles: next }));
                autoSyncUsersAndRoles(state.users, next);
                notifyToast(
                  'Updated Role Permissions',
                  `Role access rules updated by ${activeUser.name}`
                );
              }}
              users={state.users}
              activeUser={activeUser}
              onUpdateUsers={(next) => {
                const safeUsers = ensureFixedAdminUser(next);
                setState((prev) => ({ ...prev, users: safeUsers }));
                autoSyncUsersAndRoles(safeUsers, state.roles);
              }}
              monthLocks={state.monthLocks}
              onUpdateMonthLocks={(next) => {
                setState((prev) => ({ ...prev, monthLocks: next }));
                notifyToast(
                  'Updated 1–31 Month Sheet Lock Rules',
                  `Monthly sheet locks and controllers updated by ${activeUser.name}`
                );
              }}
              webPushEnabled={state.webPushEnabled}
              webPushPermission={webPushPermission}
              onEnableWebPush={handleEnableWebPush}
              onToggleWebPush={(enabled) =>
                setState((prev) => ({ ...prev, webPushEnabled: enabled }))
              }
              onTestWebPush={handleTestReminderWebPush}
              canViewSettings={can('view_settings') || can('manage_categories')}
              canManageCategories={can('manage_categories')}
              canManageRoles={can('manage_roles')}
              canManageMonthLocks={can('manage_month_locks')}
              canSyncCategories={
                can('sync_sheets') &&
                state.connections.some(
                  (c) => c.target === 'unified' && isValidAppsScriptUrl(c.webAppUrl)
                )
              }
              isSyncingCategories={busyConnectionId !== null}
              onSyncCategories={() => void handleManualSyncCategories()}
              usersSyncStatus={state.connections[0]?.status ?? 'unconfigured'}
              usersSyncMessage={state.connections[0]?.lastMessage}
              usersSyncLastAt={state.connections[0]?.lastSyncedAt}
              usersSyncConfigured={Boolean(
                isValidAppsScriptUrl(
                  state.connections[0]?.webAppUrl?.trim() || serverEnvGasUrl
                )
              )}
              isSyncingUsers={busyConnectionId !== null}
              onSyncUsers={() => void handleManualSyncUsers()}
              onFullSheetSync={() => {
                if (state.connections[0]) {
                  void handlePushConnection(state.connections[0]);
                }
              }}
              hasPendingAutoSync={hasPendingAutoSync}
              onOpenGoogleSheetApi={() => navigateToTab('google_sheet_api')}
            />
          )}
        </div>
      </main>

      <ProductDuplicateModal
        conflict={activeProductConflict}
        categories={state.categories}
        queueTotal={productConflictQueue.length}
        onChooseTargetMonth={handleConflictChooseTargetMonth}
        onChooseExistingOtherMonth={handleConflictChooseOtherMonth}
        onSkip={shiftProductConflict}
        onCancelAll={() => setProductConflictQueue([])}
      />

      {/* Subtle Apple-style Feedback Toast */}
      {liveToast && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 right-5 z-50 max-w-sm glass-popover rounded-2xl px-4 py-3.5 flex items-start gap-3"
        >
          <div className="h-8 w-8 rounded-xl bg-blue-100/90 text-[#0071e3] flex items-center justify-center shrink-0">
            <BellRing className="w-4 h-4" />
          </div>
          <div className="min-w-0 flex-1">
            <p className="text-xs font-semibold text-slate-900">
              {liveToast.title}
            </p>
            <p className="text-xs text-slate-600 mt-0.5 leading-snug">
              {liveToast.detail}
            </p>
          </div>
          <button
            type="button"
            onClick={() => setLiveToast(null)}
            aria-label="Dismiss notification toast"
            className="text-slate-400 hover:text-slate-700 cursor-pointer"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
      <ProfileCredentialsModal
        isOpen={profileModalOpen}
        onClose={() => setProfileModalOpen(false)}
        activeUser={activeUser}
        users={state.users}
        onSaveUser={handleSaveSelfCredentials}
      />
      <OfflineIndicator />
    </div>
  );
}
