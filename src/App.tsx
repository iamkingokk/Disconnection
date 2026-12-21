import { useCallback, useEffect, useMemo, useState } from 'react';
import { Bell, X } from 'lucide-react';
import {
  AppsScriptConnection,
  CallLogEntry,
  MONTHS,
  MonthKey,
  MonthLockSetting,
  NavTab,
  NotificationCategory,
  NotificationItem,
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
  SEED_NOTIFICATIONS,
  SEED_PHONE_CALLS,
  SEED_PRODUCTS,
  SEED_TASKS,
} from './data/seedData';
import {
  buildProductRecordFromTask,
  buildTaskFromPhoneCall,
  canUserControlProductRecord,
  computeActiveAlertsForUser,
  createDefaultMonthLocks,
  getMonthKeyFromDate,
  getVisibleTasksForUser,
  hasPermission,
  isFollowUpReason,
  isNoResponseReason,
  isTurnOffReason,
  isValidAppsScriptUrl,
  resolveOfficeByCustId,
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
  pushNotificationToSheet,
  syncAllRecordsToSheet,
  syncCallLogToSheet,
  syncPhoneCallRecordToSheet,
  syncProductRecordToSheet,
  syncTaskRecordToSheet,
  testAppsScriptConnection,
} from './services/appsScriptApi';
import { SideNav } from './components/SideNav';
import { LiveAlertsBanner } from './components/LiveAlertsBanner';
import { DashboardView } from './components/DashboardView';
import { ProductCollectionView } from './components/ProductCollectionView';
import { PhoneCallView } from './components/PhoneCallView';
import { TaskListView } from './components/TaskListView';
import { CallReportView } from './components/CallReportView';
import { GoogleSheetApiView } from './components/GoogleSheetApiView';
import { SettingsTab, SettingsView } from './components/SettingsView';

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
  notifications: NotificationItem[];
}

function formatNotifCallDate(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  return date.toLocaleString('en-US', {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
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
      return {
        products: Array.isArray(parsed.products) ? parsed.products : SEED_PRODUCTS,
        phoneCalls: Array.isArray(parsed.phoneCalls)
          ? parsed.phoneCalls
          : SEED_PHONE_CALLS,
        tasks: Array.isArray(parsed.tasks) ? parsed.tasks : SEED_TASKS,
        callLogs: Array.isArray(parsed.callLogs) ? parsed.callLogs : SEED_CALL_LOGS,
        monthLocks: mergedLocks,
        officeRules:
          Array.isArray(parsed.officeRules) && parsed.officeRules.length > 0
            ? parsed.officeRules
            : DEFAULT_OFFICE_SEQUENCES,
        webPushEnabled:
          typeof parsed.webPushEnabled === 'boolean' ? parsed.webPushEnabled : true,
        categories: parsed.categories
          ? { ...DEFAULT_CATEGORIES, ...parsed.categories }
          : DEFAULT_CATEGORIES,
        roles:
          Array.isArray(parsed.roles) && parsed.roles.length > 0
            ? parsed.roles
            : DEFAULT_ROLES,
        users:
          Array.isArray(parsed.users) && parsed.users.length > 0
            ? parsed.users
            : DEFAULT_USERS,
        activeUserId: parsed.activeUserId || DEFAULT_USERS[0].id,
        connections:
          Array.isArray(parsed.connections) && parsed.connections.length > 0
            ? parsed.connections
            : DEFAULT_CONNECTIONS,
        notifications: Array.isArray(parsed.notifications)
          ? parsed.notifications
          : SEED_NOTIFICATIONS,
      };
    }
  } catch {
    // Fallback to clean seed state if storage is unavailable or corrupted
  }
  return {
    products: SEED_PRODUCTS,
    phoneCalls: SEED_PHONE_CALLS,
    tasks: SEED_TASKS,
    callLogs: SEED_CALL_LOGS,
    monthLocks: DEFAULT_MONTH_LOCKS,
    officeRules: DEFAULT_OFFICE_SEQUENCES,
    webPushEnabled: true,
    categories: DEFAULT_CATEGORIES,
    roles: DEFAULT_ROLES,
    users: DEFAULT_USERS,
    activeUserId: DEFAULT_USERS[0].id,
    connections: DEFAULT_CONNECTIONS,
    notifications: SEED_NOTIFICATIONS,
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
  const [webPushPermission, setWebPushPermission] =
    useState<WebPushPermissionState>(() => getWebPushPermission());
  const [liveToast, setLiveToast] = useState<{ title: string; detail: string } | null>(
    null
  );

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

  const pushNotification = useCallback(
    (
      category: NotificationCategory,
      title: string,
      detail: string,
      meta?: { targetUser?: string; reason?: string; callDate?: string; actorName?: string }
    ) => {
      const notif: NotificationItem = {
        id: `notif-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        category,
        actorName: meta?.actorName || activeUser.name,
        title,
        detail,
        timestamp: new Date().toISOString(),
        read: false,
        targetUser: meta?.targetUser,
        reason: meta?.reason,
        callDate: meta?.callDate,
      };
      setState((prev) => ({
        ...prev,
        notifications: [notif, ...prev.notifications].slice(0, 100),
      }));
      setLiveToast({ title, detail });

      // Fire native browser Web Push Notification when enabled & granted
      if (state.webPushEnabled && getWebPushPermission() === 'granted') {
        sendBrowserWebPush(title, detail, notif.id);
      }

      // Background push to any connected unified Apps Script with autoSync enabled
      state.connections.forEach((conn) => {
        if (
          conn.autoSync &&
          conn.status === 'connected' &&
          isValidAppsScriptUrl(conn.webAppUrl)
        ) {
          void pushNotificationToSheet(conn, notif);
        }
      });
    },
    [activeUser.name, state.connections, state.webPushEnabled]
  );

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
        'FiberFlow Web Push Enabled',
        'You will now receive live browser alerts for phone calls, tasks, and product collection updates.'
      );
      setLiveToast({
        title: 'Web Push Notifications Enabled',
        detail: 'Browser alerts are active alongside inside-software live notifications.',
      });
    } else if (result === 'denied') {
      setLiveToast({
        title: 'Browser Notifications Blocked',
        detail: 'Allow notifications in your browser site settings; inside-software live alerts remain active.',
      });
    }
  };

  const handleTestWebPush = () => {
    const nowIso = new Date().toISOString();
    pushNotification(
      'phone_call',
      `${activeUser.name} called Sample Subscriber (net_demo01)`,
      `Reason: Will Pay Soon · Call Date: ${formatNotifCallDate(nowIso)} · Test live & web push notification`,
      {
        actorName: activeUser.name,
        targetUser: 'Sample Subscriber (net_demo01)',
        reason: 'Will Pay Soon',
        callDate: nowIso,
      }
    );
  };

  // Stage 3: Product Collection handlers (enforcing 1-31 Month Lock & assigned-user control)
  const handleSaveProduct = (record: ProductCollectionRecord, isNew: boolean) => {
    if (!isNew) {
      const existing = state.products.find((p) => p.id === record.id);
      if (existing) {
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
    }

    setState((prev) => ({
      ...prev,
      products: isNew
        ? [...prev.products, record]
        : prev.products.map((p) => (p.id === record.id ? record : p)),
    }));
    const turnOffScheduleNote =
      isTurnOffReason(record.reasonForLeaving) && record.reconnectMonth
        ? ` · Turn Off Reconnect Call scheduled: ${record.reconnectMonth}${
            record.reconnectCallDate ? ` (${record.reconnectCallDate})` : ''
          }`
        : '';
    pushNotification(
      'product_collection',
      isNew
        ? `Added ${record.month} Collection Entry for ${record.userName}`
        : `Updated ${record.month} Collection Entry for ${record.userName}`,
      `${record.plan} · ${record.lineCategory || 'Line Pending'} · ONU: ${record.onu}, Fiber: ${record.fiber}${turnOffScheduleNote}`
    );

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
    pushNotification(
      'product_collection',
      `Removed ${target.month} Entry (${target.userName})`,
      `User ID: ${target.userId} · ${target.plan}`
    );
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
    pushNotification(
      'product_collection',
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

      const newTask = buildTaskFromPhoneCall(
        target,
        activeUser.name,
        state.officeRules
      );

      setState((prev) => ({
        ...prev,
        phoneCalls: prev.phoneCalls.map((c) =>
          c.id === phoneCallId
            ? {
                ...c,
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

      pushNotification(
        'task_list',
        `Moved to Task List: ${target.name} (${target.username})`,
        `${activeUser.name} marked Done (✓)${
          newTask.officeName ? ` · ${newTask.officeName}` : ''
        } · Removed from Phone Call queue and queued in Task List`,
        {
          actorName: activeUser.name,
          targetUser: `${target.name} (${target.username})`,
          reason: newTask.callReason,
          callDate: newTask.calledAt,
        }
      );

      state.connections
        .filter(
          (c) =>
            c.autoSync &&
            c.target === 'unified' &&
            isValidAppsScriptUrl(c.webAppUrl)
        )
        .forEach((conn) => {
          void syncTaskRecordToSheet(conn, newTask);
        });
    },
    [
      activeUser.name,
      pushNotification,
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
    pushNotification(
      'phone_call',
      `Verified Active & Cleared: ${target.name} (${target.username})`,
      `${activeUser.name} confirmed subscriber is Active in billing software and removed from Expired/Lock queue.`
    );
  };

  // Mark Turn Off reconnection call completed
  const handleCompleteTurnOffReconnect = (productId: string) => {
    const target = state.products.find((p) => p.id === productId);
    if (!target) return;
    setState((prev) => ({
      ...prev,
      products: prev.products.map((p) =>
        p.id === productId
          ? {
              ...p,
              reconnectCallCompleted: true,
              updatedAt: new Date().toISOString(),
            }
          : p
      ),
    }));
    pushNotification(
      'product_collection',
      `Turn Off Reconnection Called: ${target.userName} (${target.userId})`,
      `${activeUser.name} completed the ${target.reconnectMonth ?? ''} reconnection call reminder (${target.officeName ?? 'Branch'}).`
    );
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

    const noResponseSelected = isNoResponseReason(updates.reason);
    const followUpSelected = isFollowUpReason(updates.reason);

    const updated: PhoneCallRecord = {
      ...existing,
      ...callPatch,
      callByUserId: activeUser.id,
      needsRecall: noResponseSelected && !markDoneToTask,
      followUpDate: followUpSelected && !markDoneToTask ? followUpDate : undefined,
      followUpResolved: !followUpSelected || Boolean(markDoneToTask),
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
      firstCallRemarks: updates.firstCallRemarks,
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
      updates.secondCallRemarks || updates.firstCallRemarks || 'No remarks entered';
    const formattedDate = formatNotifCallDate(validDate.toISOString());
    const branchOffice = resolveOfficeByCustId(existing.custId, state.officeRules);

    if (noResponseSelected && !markDoneToTask) {
      pushNotification(
        'phone_call',
        `Call Again (No Response): ${existing.name} (${existing.username})`,
        `${updates.callBy} — No Response on ${formattedDate}. Please call again · "${remarkSummary}"`,
        {
          actorName: updates.callBy,
          targetUser: `${existing.name} (${existing.username})`,
          reason: updates.reason,
          callDate: validDate.toISOString(),
        }
      );
    } else if (followUpSelected && followUpDate && !markDoneToTask) {
      pushNotification(
        'phone_call',
        `Follow-Up Call Scheduled (${followUpDate}): ${existing.name} (${existing.username})`,
        `Alert for ${updates.callBy} & ${branchOffice?.officeName ?? 'Office'} Team · Call Date: ${followUpDate} · "${remarkSummary}"`,
        {
          actorName: updates.callBy,
          targetUser: `${existing.name} (${existing.username})`,
          reason: updates.reason,
          callDate: followUpDate,
        }
      );
    } else {
      pushNotification(
        'phone_call',
        `${updates.callBy} called ${existing.name} (${existing.username})`,
        `Reason: ${updates.reason || 'Unspecified'} · Call Date: ${formattedDate} · "${remarkSummary}"`,
        {
          actorName: updates.callBy,
          targetUser: `${existing.name} (${existing.username})`,
          reason: updates.reason || 'Unspecified',
          callDate: validDate.toISOString(),
        }
      );
    }

    if (markDoneToTask && !existing.doneForTask) {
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

  // Stage 2 -> Stage 3: Assign Task to Staff -> Auto-entry into Product Collection up to Plan AND remove from Task List
  const handleAssignTaskToCollection = (
    taskId: string,
    assignedUserId: string,
    targetMonth: MonthKey
  ) => {
    const task = state.tasks.find((t) => t.id === taskId);
    const assignedUser = state.users.find((u) => u.id === assignedUserId);
    if (!task || !assignedUser) return;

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

    setState((prev) => ({
      ...prev,
      products: [...prev.products, newProduct],
      // Remove task from Task List immediately once auto-entered into Product Collection
      tasks: prev.tasks.filter((t) => t.id !== taskId),
    }));

    pushNotification(
      'product_collection',
      `Moved to ${targetMonth} Collection (${newProduct.officeName ?? 'Branch'})`,
      `${task.name} (${task.username}) assigned to ${assignedUser.name} · Auto-entered up to Plan (${task.packagePlan}) and removed from Task List.`,
      {
        actorName: activeUser.name,
        targetUser: `${task.name} (${task.username})`,
      }
    );

    state.connections
      .filter(
        (c) =>
          c.autoSync &&
          (c.target === 'product_collection' || c.target === 'unified') &&
          isValidAppsScriptUrl(c.webAppUrl)
      )
      .forEach((conn) => {
        void syncProductRecordToSheet(conn, newProduct, 'upsert');
      });
  };

  const handleAddPhoneCustomer = (record: PhoneCallRecord) => {
    setState((prev) => ({
      ...prev,
      phoneCalls: [...prev.phoneCalls, record],
    }));
    pushNotification(
      'phone_call',
      `Added ${record.username} (${record.status}) to Call Queue`,
      `${record.name} · ${record.mobile} · Balance: ${record.balance}`
    );
  };

  const handleBulkImportPhoneCalls = (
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
      pushNotification(
        'phone_call',
        missingRecords.length > 0
          ? `Billing Upload Check: ${missingRecords.length} User(s) Not Updated`
          : `Uploaded ${imported.length} Subscribers to Phone Call`,
        detailParts.join(' · ')
      );
    }
  };

  // Settings Category update (propagates renames cleanly)
  const handleUpdateCategories = (
    next: SystemCategories,
    renamed?: { key: keyof SystemCategories; oldValue: string; newValue: string }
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

    pushNotification(
      'system',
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
    pushNotification(
      'system',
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
        ? res.message || 'Initialized Jan-Dec & Phone_Calls sheets.'
        : res.error || 'Initialization failed.',
    });
    pushNotification(
      'system',
      res.ok ? `Initialized Sheets on ${conn.name}` : `Init Failed: ${conn.name}`,
      res.ok ? res.message || 'Jan-Dec headers ready.' : res.error || ''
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
    pushNotification(
      'system',
      res.ok ? `Synced Data to ${conn.name}` : `Sync Failed: ${conn.name}`,
      res.ok ? res.message || 'Sheet updated.' : res.error || ''
    );
    setBusyConnectionId(null);
  };

  const handlePullConnection = async (conn: AppsScriptConnection) => {
    setBusyConnectionId(conn.id);
    const res = await pullAllRecordsFromSheet(conn);
    if (res.ok && res.data) {
      setState((prev) => ({
        ...prev,
        products:
          res.data?.products && res.data.products.length > 0
            ? res.data.products
            : prev.products,
        phoneCalls:
          res.data?.phoneCalls && res.data.phoneCalls.length > 0
            ? res.data.phoneCalls
            : prev.phoneCalls,
        tasks:
          res.data?.tasks && res.data.tasks.length > 0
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
    pushNotification(
      'system',
      res.ok ? `Pulled Sheet Data (${conn.name})` : `Pull Failed: ${conn.name}`,
      res.ok ? 'Portal tables updated from Google Sheet.' : res.error || ''
    );
    setBusyConnectionId(null);
  };

  const handleQuickSyncForTarget = async (
    target: 'product_collection' | 'phone_call'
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
      await handlePushConnection(conn);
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
        connectedSheetsCount={connectedSheetsCount}
        notifications={state.notifications}
        onMarkRead={(id) =>
          setState((prev) => ({
            ...prev,
            notifications: prev.notifications.map((n) =>
              n.id === id ? { ...n, read: true } : n
            ),
          }))
        }
        onMarkAllRead={() =>
          setState((prev) => ({
            ...prev,
            notifications: prev.notifications.map((n) => ({ ...n, read: true })),
          }))
        }
        onClearNotifications={() =>
          setState((prev) => ({ ...prev, notifications: [] }))
        }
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
          <LiveAlertsBanner
            alerts={activeAlerts}
            officeRules={state.officeRules}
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
          />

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
              categories={state.categories}
              officeRules={state.officeRules}
              users={state.users}
              roles={state.roles}
              activeUser={activeUser}
              canLogCall={can('log_phone_call')}
              canAddCustomer={can('add_phone_customer')}
              canManageOfficeRules={can('manage_categories')}
              canExport={can('export_excel')}
              canSync={can('sync_sheets')}
              onLogCall={handleLogPhoneCall}
              onMarkDoneToTask={(id) => handleMarkDoneToTask(id)}
              onMarkActiveOutside={handleMarkActiveOutside}
              onJumpToTaskList={() => setActiveTab('task_list')}
              onJumpToOfficeSettings={() => {
                setSettingsInitialSubTab('office_sequences');
                setActiveTab('settings');
              }}
              onAddCustomer={handleAddPhoneCustomer}
              onBulkImport={handleBulkImportPhoneCalls}
              onSyncSheets={() => handleQuickSyncForTarget('phone_call')}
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
              activeUser={activeUser}
              officeRules={state.officeRules}
              monthLocks={state.monthLocks}
              canManageTasks={can('manage_tasks')}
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
              canEdit={can('edit_product')}
              canDelete={can('delete_product')}
              canUpdateOpenBy={can('update_open_by')}
              canManageMonthLocks={can('manage_month_locks')}
              canExport={can('export_excel')}
              canSync={can('sync_sheets')}
              onSaveRecord={handleSaveProduct}
              onDeleteRecord={handleDeleteProduct}
              onQuickFieldChange={handleQuickProductChange}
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
              busyConnectionId={busyConnectionId}
              canSyncSheets={can('sync_sheets')}
            />
          )}

          {activeTab === 'settings' && (
            <SettingsView
              initialSubTab={settingsInitialSubTab}
              categories={state.categories}
              onUpdateCategories={handleUpdateCategories}
              officeRules={state.officeRules}
              onUpdateOfficeRules={(next) => {
                setState((prev) => ({ ...prev, officeRules: next }));
                pushNotification(
                  'system',
                  'Updated Office Cust ID Sequences',
                  `Office Cust ID ranges & calling assignments updated by ${activeUser.name}`
                );
              }}
              roles={state.roles}
              onUpdateRoles={(next) => {
                setState((prev) => ({ ...prev, roles: next }));
                pushNotification(
                  'system',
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
                pushNotification(
                  'system',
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
              onTestWebPush={handleTestWebPush}
              canManageCategories={can('manage_categories')}
              canManageRoles={can('manage_roles')}
              canManageMonthLocks={can('manage_month_locks')}
            />
          )}
        </div>
      </main>

      {/* Subtle Apple-style Live Notification Toast */}
      {liveToast && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 right-5 z-50 max-w-sm glass-popover rounded-2xl px-4 py-3.5 flex items-start gap-3"
        >
          <div className="h-8 w-8 rounded-xl bg-blue-100/90 text-[#0071e3] flex items-center justify-center shrink-0">
            <Bell className="w-4 h-4" />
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
