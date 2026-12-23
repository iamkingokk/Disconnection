import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { BellRing, X } from 'lucide-react';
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
  PhoneCallRecord,
  PhoneCallStatus,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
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
  SEED_CALL_LOGS,
  SEED_PHONE_CALLS,
  SEED_PRODUCTS,
  SEED_TASKS,
} from './data/seedData';
import {
  ParsedProductCollectionUpload,
  applyDuplicatePatchToProductRecord,
  buildProductRecordFromTask,
  buildTaskFromPhoneCall,
  canUserControlProductRecord,
  computeActiveAlertsForUser,
  createDefaultMonthLocks,
  evaluateMarkDoneForReason,
  findProductUsernameDuplicates,
  formatBangladeshMobile,
  formatPortalDate,
  getMonthKeyFromDate,
  getNextSerialNumber,
  getVisibleTasksForUser,
  hasPermission,
  isFollowUpReason,
  isNoResponseReason,
  isProductEquipmentAnyPending,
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
  initializeMonthlySheets,
  pullAllRecordsFromSheet,
  syncAllRecordsToSheet,
  syncCallLogToSheet,
  syncPhoneCallRecordToSheet,
  syncProductRecordToSheet,
  syncTaskRecordToSheet,
  testAppsScriptConnection,
  upsertPhoneCallsBatch,
  upsertProductsBatch,
} from './services/appsScriptApi';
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

interface PersistedState {
  products: ProductCollectionRecord[];
  phoneCalls: PhoneCallRecord[];
  tasks: TaskItem[];
  callLogs: CallLogEntry[];
  monthLocks: Record<MonthKey, MonthLockSetting>;
  officeRules: OfficeSequenceRule[];
  webPushEnabled: boolean;
  categories: SystemCategories;
  roles: RoleDefinition[];
  users: UserAccount[];
  activeUserId: string;
  connections: AppsScriptConnection[];
  mockDataPurged?: boolean;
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

      const loadedUsers =
        Array.isArray(parsed.users) && parsed.users.length > 0
          ? parsed.users.map((u) => {
              const { assignedOfficeId: _removed, ...rest } = u;
              return { ...rest, department: sanitizeDept(rest.department) };
            })
          : DEFAULT_USERS;
      const loadedRoles =
        Array.isArray(parsed.roles) && parsed.roles.length > 0
          ? parsed.roles.map((r) =>
              r.id === 'role-super-admin'
                ? { ...r, permissions: ALL_PERMISSIONS.map((p) => p.key) }
                : r
            )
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
        activeUserId: parsed.activeUserId || DEFAULT_USERS[0].id,
        connections: (() => {
          if (!Array.isArray(parsed.connections) || parsed.connections.length === 0) {
            return DEFAULT_CONNECTIONS;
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
            if (!configured) {
              return DEFAULT_CONNECTIONS;
            }
            return [
              {
                ...DEFAULT_CONNECTIONS[0],
                webAppUrl: configured.webAppUrl.trim(),
                status: configured.status,
                lastSyncedAt: configured.lastSyncedAt,
                lastMessage: configured.lastMessage,
                autoSync: configured.autoSync,
              },
            ];
          }
          if (parsed.connections.length === 1) {
            const single = parsed.connections[0];
            return [
              {
                ...DEFAULT_CONNECTIONS[0],
                ...single,
                target: 'unified',
              },
            ];
          }
          return parsed.connections;
        })(),
        mockDataPurged: true,
      };
    }
  } catch {
    // Fallback to clean empty live state if storage is unavailable or corrupted
  }
  return {
    products: [],
    phoneCalls: [],
    tasks: [],
    callLogs: [],
    monthLocks: DEFAULT_MONTH_LOCKS,
    officeRules: DEFAULT_OFFICE_SEQUENCES,
    webPushEnabled: true,
    categories: DEFAULT_CATEGORIES,
    roles: DEFAULT_ROLES,
    users: DEFAULT_USERS,
    activeUserId: DEFAULT_USERS[0].id,
    connections: DEFAULT_CONNECTIONS,
    mockDataPurged: true,
  };
}

export default function App() {
  const [state, setState] = useState<PersistedState>(loadInitialState);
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
  const [productConflictQueue, setProductConflictQueue] = useState<
    PendingProductConflict[]
  >([]);
  const [webPushPermission, setWebPushPermission] =
    useState<WebPushPermissionState>(() => getWebPushPermission());
  const [liveToast, setLiveToast] = useState<{ title: string; detail: string } | null>(
    null
  );
  const pushedReminderKeysRef = useRef<Set<string>>(new Set());

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch {
      // Ignore storage quota exceptions
    }
  }, [state]);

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
        state.officeRules
      ),
    [state.phoneCalls, state.products, activeUser, state.roles, state.officeRules]
  );

  const connectedSheetsCount = useMemo(
    () => state.connections.filter((c) => c.status === 'connected').length,
    [state.connections]
  );

  const can = useCallback(
    (perm: Parameters<typeof hasPermission>[2]) =>
      hasPermission(activeUser, state.roles, perm),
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

  // Fire Web-Based Push Notifications strictly for due Call Reminders (deduplicated per day)
  useEffect(() => {
    if (!state.webPushEnabled || getWebPushPermission() !== 'granted') return;
    const todayKey = new Date().toISOString().slice(0, 10);

    for (const call of activeAlerts.dueFollowUps) {
      const key = `fu-${call.id}-${activeUser.id}-${todayKey}`;
      if (!pushedReminderKeysRef.current.has(key)) {
        pushedReminderKeysRef.current.add(key);
        sendBrowserWebPush(
          `Follow-Up Call Due: ${call.name}`,
          `${call.username} · ${formatBangladeshMobile(call.mobile)} · Call By: ${call.callBy}`,
          key
        );
      }
    }

    for (const call of activeAlerts.noResponseRecalls) {
      const key = `nr-${call.id}-${activeUser.id}-${todayKey}`;
      if (!pushedReminderKeysRef.current.has(key)) {
        pushedReminderKeysRef.current.add(key);
        sendBrowserWebPush(
          `No Response Call Reminder: ${call.name}`,
          `${call.username} · ${formatBangladeshMobile(call.mobile)} · Call Again (${call.callBy})`,
          key
        );
      }
    }

    for (const prod of activeAlerts.turnOffReconnects) {
      const key = `to-${prod.id}-${activeUser.id}-${todayKey}`;
      if (!pushedReminderKeysRef.current.has(key)) {
        pushedReminderKeysRef.current.add(key);
        sendBrowserWebPush(
          `Turn Off Reconnect Reminder: ${prod.userName}`,
          `${prod.userId} · ${formatBangladeshMobile(prod.mobileNumber)} · Target: ${
            prod.reconnectCallDate || prod.reconnectMonth
          }`,
          key
        );
      }
    }

    for (const prod of activeAlerts.pendingProductReminders) {
      const key = `pp-${prod.id}-${activeUser.id}-${todayKey}`;
      if (!pushedReminderKeysRef.current.has(key)) {
        pushedReminderKeysRef.current.add(key);
        sendBrowserWebPush(
          `Pending Product Reminder (${prod.month}): ${prod.userName}`,
          `${prod.userId} · ${formatBangladeshMobile(prod.mobileNumber)} · Call By: ${
            prod.pendingCallBy || activeUser.name
          }`,
          key
        );
      }
    }
  }, [activeAlerts, activeUser.id, activeUser.name, state.webPushEnabled]);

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
        'FiberFlow Reminder Push Enabled',
        'You will now receive browser Web Push alerts when Call Reminders are due.',
        'reminder-push-enabled'
      );
      setLiveToast({
        title: 'Reminder Web Push Enabled',
        detail: 'Browser push alerts are active for your scheduled Call Reminders.',
      });
    } else if (result === 'denied') {
      setLiveToast({
        title: 'Browser Notifications Blocked',
        detail: 'Allow notifications in your browser site settings to receive Call Reminder push alerts.',
      });
    }
  };

  const handleTestReminderWebPush = () => {
    const count = activeAlerts.totalCount;
    const title =
      count > 0
        ? `Call Reminder Alert (${count} Active)`
        : 'FiberFlow Call Reminder Test';
    const detail =
      count > 0
        ? `You have ${count} active callback/follow-up reminder(s) waiting in Call Reminders.`
        : `Reminder web push is configured for ${activeUser.name}. Scheduled Follow-Up & Turn Off calls will alert here.`;

    if (getWebPushPermission() === 'granted') {
      sendBrowserWebPush(title, detail, `reminder-test-${Date.now()}`);
      setLiveToast({
        title: 'Sent Reminder Web Push',
        detail,
      });
    } else {
      void handleEnableWebPush();
    }
  };

  // Stage 3: Product Collection commit + duplicate/cross-month check handlers
  const commitProductRecord = (
    record: ProductCollectionRecord,
    isNew: boolean,
    removedTask?: TaskItem,
    customTitle?: string,
    customDetail?: string
  ) => {
    setState((prev) => ({
      ...prev,
      products: isNew
        ? [...prev.products, record]
        : prev.products.map((p) => (p.id === record.id ? record : p)),
      tasks: removedTask
        ? prev.tasks.filter((t) => t.id !== removedTask.id)
        : prev.tasks,
    }));

    const turnOffScheduleNote =
      isTurnOffReason(record.reasonForLeaving) && record.reconnectMonth
        ? ` · Turn Off Reconnect Call scheduled: ${record.reconnectMonth}${
            record.reconnectCallDate ? ` (${record.reconnectCallDate})` : ''
          }`
        : '';

    notifyToast(
      customTitle ??
        (isNew
          ? `Added ${record.month} Collection Entry for ${record.userName}`
          : `Updated ${record.month} Collection Entry for ${record.userName}`),
      customDetail ??
        `${record.plan} · ${record.lineCategory || 'Line Pending'} · ONU: ${record.onu}, Fiber: ${record.fiber}${turnOffScheduleNote}`
    );

    if (isTurnOffReason(record.reasonForLeaving) && record.reconnectCallDate) {
      triggerReminderWebPush(
        `Turn Off Reminder Scheduled (${record.reconnectCallDate})`,
        `${record.userName} (@${record.userId}) · Reconnect Month: ${
          record.reconnectMonth || record.month
        }`,
        `rem-turnoff-sched-${record.id}`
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
        void syncProductRecordToSheet(conn, record, 'upsert');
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

  const handleDeleteProduct = (id: string) => {
    const target = state.products.find((p) => p.id === id);
    if (!target) return;
    const ctrl = canUserControlProductRecord(
      activeUser,
      state.roles,
      target,
      state.monthLocks
    );
    if (ctrl.lockInfo.locked) {
      setLiveToast({
        title: `${target.month} Sheet Locked`,
        detail: 'Cannot delete records from a locked monthly sheet.',
      });
      return;
    }

    setState((prev) => ({
      ...prev,
      products: prev.products.filter((p) => p.id !== id),
    }));
    notifyToast(
      `Removed ${target.month} Entry (${target.userName})`,
      `User ID: ${target.userId} · ${target.plan}`
    );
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
        `Pending Product Reminder (${updated.pendingFollowUpDate})`,
        `${updated.userName} (@${updated.userId}) · ${updated.month} Sheet · Call By: ${activeUser.name}`,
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
        void syncProductRecordToSheet(conn, updated, 'upsert');
      });
  };

  const handleQuickProductChange = (
    id: string,
    field: 'onu' | 'fiber' | 'tj' | 'adapter' | 'openBy',
    value: string
  ) => {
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
        void syncProductRecordToSheet(conn, updated, 'upsert');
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
    setState((prev) => ({
      ...prev,
      phoneCalls: prev.phoneCalls.map((c) =>
        c.id === phoneCallId
          ? {
              ...c,
              markedActiveOutside: true,
              archivedFromQueue: true,
              needsRecall: false,
              followUpResolved: true,
            }
          : c
      ),
    }));
    notifyToast(
      `Verified Active & Cleared: ${target.name} (${target.username})`,
      `${activeUser.name} confirmed subscriber is Active in billing software and removed from queue.`
    );
  };

  // Mark Turn Off reconnection call completed
  const handleCompleteTurnOffReconnect = (productId: string) => {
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
        void syncProductRecordToSheet(conn, updated, 'upsert');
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
        `Call Again Reminder (No Response): ${existing.name}`,
        `${existing.username} · ${formatBangladeshMobile(existing.mobile)} · Call By: ${updates.callBy}`,
        `rem-nr-${existing.id}`
      );
    } else if (followUpSelected && followUpDate && !allowDone) {
      const formattedFollowUp = formatPortalDate(followUpDate);
      notifyToast(
        `Follow-Up Reminder Scheduled (${formattedFollowUp})`,
        `${existing.name} (@${existing.username}) · Call By: ${updates.callBy}`
      );
      triggerReminderWebPush(
        `Follow-Up Reminder (${formattedFollowUp}): ${existing.name}`,
        `${existing.username} · ${formatBangladeshMobile(existing.mobile)} · Call By: ${updates.callBy}`,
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
      setSelectedMonth(existingOtherRecord.month);
      setActiveTab('product_collection');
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

    shiftProductConflict();
  };

  const handleAddPhoneCustomer = async (rawRecord: PhoneCallRecord) => {
    const record: PhoneCallRecord = {
      ...rawRecord,
      mobile: formatBangladeshMobile(rawRecord.mobile),
    };
    setState((prev) => ({
      ...prev,
      phoneCalls: [...prev.phoneCalls, record],
    }));
    notifyToast(
      `Added ${record.username} (${record.status}) to Call Queue`,
      `${record.name} · ${record.mobile} · Balance: ${record.balance}`
    );

    const autoSyncConns = state.connections.filter(
      (c) =>
        c.autoSync &&
        (c.target === 'phone_call' || c.target === 'unified') &&
        isValidAppsScriptUrl(c.webAppUrl)
    );
    for (const conn of autoSyncConns) {
      setBusyConnectionId(conn.id);
      const res = await syncPhoneCallRecordToSheet(conn, record);
      updateConnectionStatus(conn.id, {
        status: res.ok ? 'connected' : 'error',
        lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
        lastMessage: res.ok
          ? res.message || `Synced ${record.username} to Phone Call sheet.`
          : res.error || 'Failed to sync subscriber to Google Sheet.',
      });
      if (!res.ok) {
        setLiveToast({
          title: 'Google Sheet Sync Failed',
          detail:
            res.error ||
            'Saved in browser cache only — check your Google Apps Script deployment.',
        });
      }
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

  const handleInitSheets = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await initializeMonthlySheets(conn);
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? res.message || 'Initialized Jan-Dec, Phone Call, and Task List sheets.'
        : res.error || 'Initialization failed.',
    });
    notifyToast(
      res.ok ? `Initialized Sheets on ${conn.name}` : `Init Failed: ${conn.name}`,
      res.ok ? res.message || 'Sheet tabs initialized.' : res.error || ''
    );
    setBusyConnectionId(null);
  };

  const handlePushConnection = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await syncAllRecordsToSheet(
      conn,
      state.products,
      state.phoneCalls,
      state.tasks,
      state.callLogs
    );
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? res.message || 'Pushed records to Google Sheet.'
        : res.error || 'Push sync failed.',
    });
    notifyToast(
      res.ok ? `Synced Data to ${conn.name}` : `Sync Failed: ${conn.name}`,
      res.ok ? res.message || 'Sheet updated.' : res.error || ''
    );
    setBusyConnectionId(null);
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

      setState((prev) => ({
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
      }));
    }
    updateConnectionStatus(conn.id, {
      status: res.ok ? 'connected' : 'error',
      lastSyncedAt: res.ok ? new Date().toISOString() : conn.lastSyncedAt,
      lastMessage: res.ok
        ? 'Pulled latest records from Google Sheet.'
        : res.error || 'Pull failed.',
    });
    notifyToast(
      res.ok ? `Pulled Sheet Data (${conn.name})` : `Pull Failed: ${conn.name}`,
      res.ok ? 'Portal tables updated from Google Sheet.' : res.error || ''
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
      setActiveTab('google_sheet_api');
      setLiveToast({
        title: 'Connect Google Apps Script First',
        detail:
          'Deploy Code.gs in Google Sheets and paste your Web App URL on the Google Sheet API page.',
      });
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

  return (
    <div className="min-h-screen apple-glass-canvas text-slate-900 flex flex-col sm:flex-row">
      <SideNav
        activeTab={activeTab}
        onSelectTab={(tab) => {
          if (tab === 'settings') {
            setSettingsInitialSubTab('categories');
          }
          setActiveTab(tab);
        }}
        pendingTaskCount={pendingTaskCount}
        pendingProductCount={pendingProductCount}
        canAccessPendingProduct={can('manage_pending_products')}
        connectedSheetsCount={connectedSheetsCount}
        activeAlerts={activeAlerts}
        webPushEnabled={state.webPushEnabled}
        webPushPermission={webPushPermission}
        onEnableWebPush={handleEnableWebPush}
        onToggleWebPush={(enabled) =>
          setState((prev) => ({ ...prev, webPushEnabled: enabled }))
        }
        users={state.users}
        roles={state.roles}
        activeUser={activeUser}
        onSwitchUser={(userId) => {
          const next = state.users.find((u) => u.id === userId);
          setState((prev) => ({ ...prev, activeUserId: userId }));
          if (next) {
            setLiveToast({
              title: `Switched Operator to ${next.name}`,
              detail:
                'Permissions, assigned locked-month control, and Call By / Input By stamps now reflect this account.',
            });
          }
        }}
      />

      {/* Main Content */}
      <main className="flex-1 min-w-0">
        <div className="max-w-[1400px] w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8">
          {activeTab === 'dashboard' && (
            <DashboardView
              products={state.products}
              phoneCalls={state.phoneCalls}
              connections={state.connections}
              onJumpToMonth={(month) => {
                setSelectedMonth(month);
                setActiveTab('product_collection');
              }}
              onJumpToPhoneCall={() => setActiveTab('phone_call')}
              onJumpToSettings={() => setActiveTab('google_sheet_api')}
            />
          )}

          {activeTab === 'phone_call' && (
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
              onJumpToTaskList={() => setActiveTab('task_list')}
              onAddCustomer={handleAddPhoneCustomer}
              onBulkImport={handleBulkImportPhoneCalls}
              onSyncSheets={() => handleQuickSyncForTarget('phone_call')}
              onClearQueue={handleClearPhoneCallQueue}
              externalCallRecordId={externalCallRecordId}
              onClearExternalCallRecord={() => setExternalCallRecordId(null)}
              isSyncing={busyConnectionId !== null}
            />
          )}

          {activeTab === 'task_list' && (
            <TaskListView
              tasks={state.tasks}
              users={state.users}
              roles={state.roles}
              categories={state.categories}
              activeUser={activeUser}
              officeRules={state.officeRules}
              monthLocks={state.monthLocks}
              canManageTasks={can('manage_tasks')}
              canSync={can('sync_sheets')}
              isSyncing={busyConnectionId !== null}
              onSyncSheets={() => handleQuickSyncForTarget('task_list')}
              onAssignTaskToCollection={handleAssignTaskToCollection}
              onJumpToPhoneCall={() => setActiveTab('phone_call')}
            />
          )}

          {activeTab === 'product_collection' && (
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
              canDelete={can('delete_product')}
              canUpdateOpenBy={can('update_open_by')}
              canManageMonthLocks={can('manage_month_locks')}
              canExport={can('export_excel')}
              canSync={can('sync_sheets')}
              onSaveRecord={handleSaveProduct}
              onDeleteRecord={handleDeleteProduct}
              onQuickFieldChange={handleQuickProductChange}
              onBulkUploadParsed={handleBulkProductUploadParsed}
              onSyncSheets={() => handleQuickSyncForTarget('product_collection')}
              onJumpToTaskList={() => setActiveTab('task_list')}
              onJumpToMonthLockSettings={() => {
                setSettingsInitialSubTab('month_locks');
                setActiveTab('settings');
              }}
              externalEditProductId={externalEditProductId}
              onClearExternalEditProduct={() => setExternalEditProductId(null)}
              isSyncing={busyConnectionId !== null}
            />
          )}

          {activeTab === 'pending_product' && (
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
                setSelectedMonth(month);
                setActiveTab('product_collection');
              }}
              externalFocusProductId={externalPendingProductId}
              onClearExternalFocusProduct={() => setExternalPendingProductId(null)}
            />
          )}

          {activeTab === 'call_reminders' && (
            <CallRemindersView
              phoneCalls={state.phoneCalls}
              products={state.products}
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
                setActiveTab('phone_call');
                setExternalCallRecordId(callRec.id);
              }}
              onCompleteTurnOffReconnect={handleCompleteTurnOffReconnect}
              onJumpToReconnectRecord={(prod) => {
                setSelectedMonth(prod.month);
                setActiveTab('product_collection');
                setExternalEditProductId(prod.id);
              }}
              onCallPendingProduct={(prod) => {
                setActiveTab('pending_product');
                setExternalPendingProductId(prod.id);
              }}
            />
          )}

          {activeTab === 'call_report' && (
            <CallReportView
              callLogs={state.callLogs}
              phoneCalls={state.phoneCalls}
              canExport={can('export_excel')}
            />
          )}

          {activeTab === 'google_sheet_api' && (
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
              }}
              busyConnectionId={busyConnectionId}
              canSyncSheets={can('sync_sheets')}
            />
          )}

          {activeTab === 'settings' && (
            <SettingsView
              initialSubTab={settingsInitialSubTab}
              categories={state.categories}
              onUpdateCategories={handleUpdateCategories}
              roles={state.roles}
              onUpdateRoles={(next) => {
                setState((prev) => ({ ...prev, roles: next }));
                notifyToast(
                  'Updated Role Permissions',
                  `Role access rules updated by ${activeUser.name}`
                );
              }}
              users={state.users}
              activeUser={activeUser}
              onUpdateUsers={(next) =>
                setState((prev) => ({ ...prev, users: next }))
              }
              onSwitchUser={(userId) =>
                setState((prev) => ({ ...prev, activeUserId: userId }))
              }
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
              canManageCategories={can('manage_categories')}
              canManageRoles={can('manage_roles')}
              canManageMonthLocks={can('manage_month_locks')}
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
    </div>
  );
}
