import React, { useEffect, useMemo, useState } from 'react';
import {
  ArrowRight,
  Building2,
  Calendar,
  CalendarClock,
  ClipboardList,
  Eye,
  Lock,
  MapPin,
  PackageCheck,
  Phone,
  PhoneCall,
  Plus,
  RefreshCw,
  Search,
  Send,
  User,
  X,
} from 'lucide-react';
import {
  MONTHS,
  MonthKey,
  MonthLockSetting,
  OfficeBadgeColor,
  OfficeSequenceRule,
  RoleDefinition,
  SystemCategories,
  TaskItem,
  UserAccount,
} from '../types/portal';
import {
  formatPortalDate,
  formatPortalDateTime,
  getVisibleTasksForUser,
  isMonthSheetLocked,
  isTaskOwnedByUser,
  isTurnOffReason,
  resolveTaskOffice,
  toHtmlDateInputValue,
} from '../utils/portalLogic';

const OFFICE_BADGE_STYLES: Record<OfficeBadgeColor, string> = {
  blue: 'bg-blue-50 text-[#0071e3] border-blue-200/80',
  emerald: 'bg-emerald-50 text-emerald-700 border-emerald-200/80',
  violet: 'bg-violet-50 text-violet-700 border-violet-200/80',
  amber: 'bg-amber-50 text-amber-800 border-amber-200/80',
  rose: 'bg-rose-50 text-rose-700 border-rose-200/80',
  cyan: 'bg-cyan-50 text-cyan-800 border-cyan-200/80',
};

interface TaskListViewProps {
  tasks: TaskItem[];
  users: UserAccount[];
  roles: RoleDefinition[];
  categories: SystemCategories;
  activeUser: UserAccount;
  officeRules: OfficeSequenceRule[];
  monthLocks: Record<MonthKey, MonthLockSetting>;
  canManageTasks: boolean;
  canAddTask?: boolean;
  canSync?: boolean;
  isSyncing?: boolean;
  onSyncSheets?: () => void;
  onAddManualTask?: (input: {
    name: string;
    custId: string;
    username: string;
    packagePlan: string;
    productRecoveryDate: string;
    reasonForLeaving: string;
    address: string;
    callRemarks: string;
    callBy: string;
  }) => void;
  onAssignTaskToCollection: (
    taskId: string,
    assignedUserId: string,
    targetMonth: MonthKey,
    reasonForLeaving?: string,
    reconnectMonth?: MonthKey,
    reconnectCallDate?: string
  ) => void;
  onJumpToPhoneCall: () => void;
  externalFocusTaskId?: string | null;
  onClearExternalFocusTask?: () => void;
}

function formatDateTime(iso: string): string {
  return formatPortalDateTime(iso, '—');
}

export const TaskListView: React.FC<TaskListViewProps> = ({
  tasks,
  users,
  roles,
  categories,
  activeUser,
  officeRules,
  monthLocks,
  canManageTasks,
  canAddTask = false,
  canSync = false,
  isSyncing = false,
  onSyncSheets,
  onAddManualTask,
  onAssignTaskToCollection,
  onJumpToPhoneCall,
  externalFocusTaskId,
  onClearExternalFocusTask,
}) => {
  const [officeFilter, setOfficeFilter] = useState<string>('All');
  const [callerFilter, setCallerFilter] = useState<string>('All');
  const [search, setSearch] = useState('');
  const [draftAssignees, setDraftAssignees] = useState<Record<string, string>>({});
  const [draftReasonsForLeaving, setDraftReasonsForLeaving] = useState<
    Record<string, string>
  >({});
  const [draftReconnectMonths, setDraftReconnectMonths] = useState<
    Record<string, MonthKey>
  >({});
  const [draftReconnectDates, setDraftReconnectDates] = useState<
    Record<string, string>
  >({});
  const [turnOffDateErrorTaskId, setTurnOffDateErrorTaskId] = useState<string | null>(
    null
  );
  const [detailTaskId, setDetailTaskId] = useState<string | null>(null);
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [addFormError, setAddFormError] = useState('');
  const [manualForm, setManualForm] = useState({
    name: '',
    custId: '',
    username: '',
    packagePlan: categories.plans[0] ?? '',
    productRecoveryDate: new Date().toISOString().slice(0, 10),
    reasonForLeaving: categories.reasonsForLeaving[0] ?? 'Turn Off',
    address: '',
    callRemarks: '',
    callBy: activeUser.name,
  });

  // Sheet Month ALWAYS follows the current running calendar month
  const runningMonth: MonthKey = MONTHS[new Date().getMonth()];
  const defaultNextMonth: MonthKey = MONTHS[(new Date().getMonth() + 1) % 12];
  const runningMonthLock = useMemo(
    () => isMonthSheetLocked(runningMonth, monthLocks),
    [runningMonth, monthLocks]
  );

  // Strict caller & branch isolation: logged-in callers see only tasks in their name; Super Admin sees all
  const accessScope = useMemo(
    () => getVisibleTasksForUser(tasks, activeUser, roles, officeRules),
    [tasks, activeUser, roles, officeRules]
  );

  const scopedTasks = accessScope.visibleTasks;
  const visibleOfficeRules = accessScope.allowedOffices;

  useEffect(() => {
    setCallerFilter('All');
    if (accessScope.canViewAllOffices) {
      setOfficeFilter('All');
    } else if (visibleOfficeRules.length === 1) {
      setOfficeFilter(visibleOfficeRules[0].id);
    } else {
      setOfficeFilter('All');
    }
  }, [activeUser.id, accessScope.canViewAllOffices, visibleOfficeRules]);

  useEffect(() => {
    if (!externalFocusTaskId) return;
    const match = tasks.find((t) => t.id === externalFocusTaskId);
    if (match) {
      setDetailTaskId(match.id);
    }
    onClearExternalFocusTask?.();
  }, [externalFocusTaskId, tasks, onClearExternalFocusTask]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setDetailTaskId(null);
        setAddModalOpen(false);
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, []);

  const handleOpenAddModal = () => {
    setAddFormError('');
    setManualForm({
      name: '',
      custId: '',
      username: '',
      packagePlan: categories.plans[0] ?? '',
      productRecoveryDate: new Date().toISOString().slice(0, 10),
      reasonForLeaving: categories.reasonsForLeaving[0] ?? 'Turn Off',
      address: '',
      callRemarks: '',
      callBy: activeUser.name,
    });
    setAddModalOpen(true);
  };

  const handleSubmitManualTask = (e: React.FormEvent) => {
    e.preventDefault();
    setAddFormError('');
    if (!manualForm.name.trim()) {
      setAddFormError('Customer Name is required.');
      return;
    }
    if (!manualForm.username.trim()) {
      setAddFormError('Username is required.');
      return;
    }
    if (!manualForm.packagePlan.trim()) {
      setAddFormError('Please select a Package from dropdown.');
      return;
    }
    if (!manualForm.productRecoveryDate.trim()) {
      setAddFormError('Please select Product Recovery Date (kobe open korte hobe).');
      return;
    }
    onAddManualTask?.({
      name: manualForm.name.trim(),
      custId: manualForm.custId.trim(),
      username: manualForm.username.trim(),
      packagePlan: manualForm.packagePlan.trim(),
      productRecoveryDate: manualForm.productRecoveryDate.trim(),
      reasonForLeaving: manualForm.reasonForLeaving.trim(),
      address: manualForm.address.trim(),
      callRemarks: manualForm.callRemarks.trim(),
      callBy: activeUser.name,
    });
    setAddModalOpen(false);
  };

  const activeUsers = useMemo(() => users.filter((u) => u.active), [users]);

  const callerOwners = useMemo(() => {
    const counts = new Map<string, { label: string; count: number }>();
    for (const t of scopedTasks) {
      const label = t.callBy.trim() || 'Unassigned';
      const key = label.toLowerCase();
      const existing = counts.get(key);
      if (existing) {
        existing.count += 1;
      } else {
        counts.set(key, { label, count: 1 });
      }
    }
    return Array.from(counts.entries())
      .map(([key, val]) => ({ key, ...val }))
      .sort((a, b) => b.count - a.count || a.label.localeCompare(b.label));
  }, [scopedTasks]);

  const getEligibleAssignees = (taskOffice: OfficeSequenceRule | null) => {
    if (!taskOffice) return activeUsers;
    const branchStaff = activeUsers.filter(
      (u) =>
        u.assignedOfficeId === taskOffice.id ||
        taskOffice.assignedUserIds.includes(u.id) ||
        !u.assignedOfficeId
    );
    return branchStaff.length > 0 ? branchStaff : activeUsers;
  };

  const officeCounts = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of visibleOfficeRules) map.set(r.id, 0);
    for (const t of scopedTasks) {
      const off = resolveTaskOffice(t, officeRules);
      if (off && map.has(off.id)) {
        map.set(off.id, (map.get(off.id) ?? 0) + 1);
      }
    }
    return map;
  }, [scopedTasks, visibleOfficeRules, officeRules]);

  const filteredTasks = useMemo(() => {
    const q = search.trim().toLowerCase();
    return scopedTasks
      .filter((t) => {
        if (officeFilter === 'All') return true;
        const off = resolveTaskOffice(t, officeRules);
        return off?.id === officeFilter;
      })
      .filter((t) => {
        if (callerFilter === 'All') return true;
        return (t.callBy.trim() || 'Unassigned').toLowerCase() === callerFilter;
      })
      .filter((t) => {
        if (!q) return true;
        const offName = (resolveTaskOffice(t, officeRules)?.officeName ?? '').toLowerCase();
        return (
          t.username.toLowerCase().includes(q) ||
          t.name.toLowerCase().includes(q) ||
          t.custId.toLowerCase().includes(q) ||
          offName.includes(q) ||
          t.mobile.toLowerCase().includes(q) ||
          t.packagePlan.toLowerCase().includes(q) ||
          t.callReason.toLowerCase().includes(q) ||
          t.callBy.toLowerCase().includes(q)
        );
      })
      .sort(
        (a, b) =>
          new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime()
      );
  }, [scopedTasks, officeFilter, callerFilter, officeRules, search]);

  const detailTask = useMemo(
    () => (detailTaskId ? scopedTasks.find((t) => t.id === detailTaskId) ?? null : null),
    [detailTaskId, scopedTasks]
  );

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Task List
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Stage 2 · Pending collection assignment queue · Assigning a task auto-enters{' '}
            <span className="font-semibold text-slate-800">{runningMonth}</span> Product Collection up to{' '}
            <span className="font-semibold text-slate-800">Plan</span> and removes the task from this list.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          <span className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl bg-blue-50/90 text-[#0071e3] border border-blue-200/80 whitespace-nowrap">
            <User className="w-3.5 h-3.5" />
            {accessScope.isCallerScoped
              ? `My Tasks (${activeUser.name})`
              : `All Callers Overview (${activeUser.name})`}
          </span>
          <span className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl bg-emerald-50/90 text-emerald-800 border border-emerald-200/80 whitespace-nowrap">
            <span className="h-2 w-2 rounded-full bg-emerald-500" />
            Running Sheet: {runningMonth} ({runningMonthLock.windowLabel})
          </span>
          {canSync && onSyncSheets && (
            <button
              type="button"
              onClick={onSyncSheets}
              disabled={isSyncing}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-60"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${isSyncing ? 'animate-spin' : ''}`} />
              Sync Sheet
            </button>
          )}
          <button
            type="button"
            onClick={onJumpToPhoneCall}
            className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <PhoneCall className="w-3.5 h-3.5 text-[#0071e3]" />
            Back to Phone Call
          </button>
          {canAddTask && onAddManualTask && (
            <button
              type="button"
              onClick={handleOpenAddModal}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Plus className="w-4 h-4" />
              Add Customer
            </button>
          )}
        </div>
      </div>

      {/* Office Filter Bar (shown only when office rules exist) */}
      {visibleOfficeRules.length > 0 && (
        <div className="glass-panel rounded-2xl p-3 flex flex-wrap items-center justify-between gap-2">
          <div
            role="tablist"
            aria-label="Filter tasks by branch office"
            className="flex flex-wrap items-center gap-1.5"
          >
            {(accessScope.canViewAllOffices || visibleOfficeRules.length > 1) && (
              <button
                type="button"
                role="tab"
                aria-selected={officeFilter === 'All'}
                onClick={() => setOfficeFilter('All')}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                  officeFilter === 'All'
                    ? 'bg-[#0071e3] text-white shadow-xs'
                    : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                }`}
              >
                <Building2 className="w-3.5 h-3.5" />
                {accessScope.canViewAllOffices
                  ? `All Offices (${scopedTasks.length})`
                  : `My Offices (${scopedTasks.length})`}
              </button>
            )}

            {visibleOfficeRules.map((rule) => {
              const cnt = officeCounts.get(rule.id) ?? 0;
              const isSelected = officeFilter === rule.id;
              return (
                <button
                  key={rule.id}
                  type="button"
                  role="tab"
                  aria-selected={isSelected}
                  onClick={() => setOfficeFilter(rule.id)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                    isSelected
                      ? 'bg-[#0071e3] text-white shadow-xs'
                      : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                  }`}
                >
                  <Building2 className="w-3.5 h-3.5 opacity-80" />
                  <span>{rule.officeName}</span>
                  <span
                    className={`font-mono text-[11px] tabular-nums px-1.5 rounded-full ${
                      isSelected
                        ? 'bg-white/25 text-white'
                        : 'bg-blue-50 text-[#0071e3]'
                    }`}
                  >
                    {cnt}
                  </span>
                </button>
              );
            })}
          </div>

          {accessScope.isRestrictedToAssignedOffices && (
            <span className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-[11px] font-semibold bg-emerald-50/90 text-emerald-800 border border-emerald-200/80 whitespace-nowrap">
              <Lock className="w-3 h-3" />
              Assigned Office Only
            </span>
          )}
        </div>
      )}

      {/* Caller Owner Filter Bar (Super Admin overview across callers) */}
      {!accessScope.isCallerScoped && callerOwners.length > 0 && (
        <div className="glass-panel rounded-2xl p-3 flex flex-wrap items-center justify-between gap-2">
          <div
            role="tablist"
            aria-label="Filter tasks by caller"
            className="flex flex-wrap items-center gap-1.5"
          >
            <button
              type="button"
              role="tab"
              aria-selected={callerFilter === 'All'}
              onClick={() => setCallerFilter('All')}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                callerFilter === 'All'
                  ? 'bg-[#0071e3] text-white shadow-xs'
                  : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
              }`}
            >
              <User className="w-3.5 h-3.5" />
              All Callers ({scopedTasks.length})
            </button>
            {callerOwners.map((owner) => {
              const isSelected = callerFilter === owner.key;
              return (
                <button
                  key={owner.key}
                  type="button"
                  role="tab"
                  aria-selected={isSelected}
                  onClick={() => setCallerFilter(owner.key)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                    isSelected
                      ? 'bg-[#0071e3] text-white shadow-xs'
                      : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                  }`}
                >
                  <span>{owner.label}</span>
                  <span
                    className={`font-mono text-[11px] tabular-nums px-1.5 rounded-full ${
                      isSelected
                        ? 'bg-white/25 text-white'
                        : 'bg-blue-50 text-[#0071e3]'
                    }`}
                  >
                    {owner.count}
                  </span>
                </button>
              );
            })}
          </div>
          <span className="text-[11px] font-medium text-slate-500">
            Tasks stay tagged under the user who placed the call
          </span>
        </div>
      )}

      {/* Compact 3-Stage Flow + Search */}
      <div className="glass-panel rounded-2xl p-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2 text-xs">
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-slate-100/90 text-slate-600 font-medium">
            <span className="h-4 w-4 rounded-full bg-slate-300 text-slate-700 text-[10px] font-bold flex items-center justify-center">
              1
            </span>
            Phone Call (✓ Done)
          </span>
          <ArrowRight className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#0071e3] text-white font-semibold shadow-xs">
            <span className="h-4 w-4 rounded-full bg-white/25 text-white text-[10px] font-bold flex items-center justify-center">
              2
            </span>
            Task List ({scopedTasks.length})
          </span>
          <ArrowRight className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-blue-50/90 text-[#0071e3] font-medium">
            <span className="h-4 w-4 rounded-full bg-blue-200/80 text-[#0071e3] text-[10px] font-bold flex items-center justify-center">
              3
            </span>
            {runningMonth} Collection (Auto &amp; Remove)
          </span>
        </div>

        <div className="relative flex-1 max-w-md min-w-[200px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search Name, Username, Mobile, Plan, Reason..."
            aria-label="Search tasks"
            className="glass-input w-full pl-9 pr-3 py-2 text-xs rounded-xl text-slate-800 placeholder:text-slate-400"
          />
        </div>
      </div>

      {!canManageTasks && (
        <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
          Your active role has view-only access to Task List assignment. Switch to Super Admin or Operations Manager (or grant &ldquo;Assign Tasks&rdquo; in Settings → User Control) to assign tasks to Product Collection.
        </div>
      )}

      {/* Clean 6-Column Short-Data Task Table */}
      <div className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span className="font-medium text-slate-700 flex items-center gap-1.5">
            <ClipboardList className="w-4 h-4 text-[#0071e3]" />
            Pending Assignment: {filteredTasks.length} task
            {filteredTasks.length === 1 ? '' : 's'}
          </span>
          <span className="text-slate-400">
            Click any subscriber to view full call details in a pop-up
          </span>
        </div>

        {filteredTasks.length === 0 ? (
          <div className="py-12 px-6 text-center">
            <p className="text-sm font-semibold text-slate-700">
              {accessScope.isCallerScoped
                ? `No pending tasks under ${activeUser.name}`
                : 'No pending tasks in queue'}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              {accessScope.isCallerScoped
                ? `Log a call as ${activeUser.name} and click Done (✓) in Phone Call to queue a task in your name.`
                : 'Complete a call and click Done (✓) in Phone Call to queue subscribers here before Product Collection.'}
            </p>
            <div className="mt-4 flex flex-wrap items-center justify-center gap-2">
              {canAddTask && onAddManualTask && (
                <button
                  type="button"
                  onClick={handleOpenAddModal}
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add Customer
                </button>
              )}
              <button
                type="button"
                onClick={onJumpToPhoneCall}
                className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-blue-200/80 hover:bg-blue-50 rounded-xl cursor-pointer"
              >
                Go to Phone Call Desk
              </button>
            </div>
          </div>
        ) : (
          <div className="overflow-x-auto portal-scroll">
            <table className="w-full text-left border-collapse min-w-[960px]">
              <thead>
                <tr className="border-b border-slate-200/80 bg-white/60 text-[11px] font-semibold text-slate-600">
                  <th className="py-3 px-3.5 whitespace-nowrap">Subscriber</th>
                  <th className="py-3 px-3 whitespace-nowrap">Plan &amp; Mobile</th>
                  <th className="py-3 px-3 whitespace-nowrap">Call By (Owner)</th>
                  <th className="py-3 px-3 whitespace-nowrap">Call Reason</th>
                  <th className="py-3 px-3 whitespace-nowrap">Sheet</th>
                  <th className="py-3 px-3 whitespace-nowrap">Reason for Leaving</th>
                  <th className="py-3 px-3 whitespace-nowrap">Assign User</th>
                  <th className="py-3 px-3.5 text-right whitespace-nowrap">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/50 text-xs">
                {filteredTasks.map((task) => {
                  const taskOffice = resolveTaskOffice(task, officeRules);
                  const eligibleStaff = getEligibleAssignees(taskOffice);
                  const defaultForTask =
                    eligibleStaff.find((u) => u.roleId === 'role-field-tech')?.id ??
                    eligibleStaff[0]?.id ??
                    '';
                  const selectedAssignee =
                    draftAssignees[task.id] ?? defaultForTask;
                  const selectedReasonForLeaving =
                    draftReasonsForLeaving[task.id] ?? task.reasonForLeaving ?? '';

                  return (
                    <tr
                      key={task.id}
                      className="hover:bg-blue-50/45 transition-colors align-middle"
                    >
                      <td className="py-3 px-3.5">
                        <button
                          type="button"
                          onClick={() => setDetailTaskId(task.id)}
                          className="text-left group cursor-pointer"
                          title="Click to view full subscriber & call details"
                        >
                          <div className="flex items-center gap-1.5">
                            <span className="font-mono text-[11px] text-slate-400">
                              #{task.sn}
                            </span>
                            <span className="font-semibold text-slate-900 group-hover:text-[#0071e3] transition-colors whitespace-nowrap">
                              {task.name}
                            </span>
                            <span
                              className={`text-[10px] font-semibold px-1.5 py-0.5 rounded-full shrink-0 ${
                                task.callStatus === 'Lock'
                                  ? 'bg-rose-50 text-rose-700'
                                  : 'bg-amber-50 text-amber-700'
                              }`}
                            >
                              {task.callStatus}
                            </span>
                          </div>
                          <div className="flex items-center gap-1.5 mt-0.5">
                            <span className="font-mono text-[11px] text-slate-500">
                              @{task.username}
                            </span>
                            {taskOffice && (
                              <span
                                className={`text-[10px] font-semibold px-1.5 py-0.2 rounded-full border ${OFFICE_BADGE_STYLES[taskOffice.color]}`}
                              >
                                {taskOffice.officeName}
                              </span>
                            )}
                          </div>
                        </button>
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <span className="block font-medium text-slate-800">
                          {task.packagePlan}
                        </span>
                        <span className="block font-mono text-[11px] tabular-nums text-slate-500 mt-0.5">
                          {task.mobile || '—'}
                        </span>
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        {(() => {
                          const ownerName = task.callBy || 'Unassigned';
                          const isMine = isTaskOwnedByUser(task, activeUser);
                          const ownerInitials = ownerName
                            .split(' ')
                            .map((part) => part[0])
                            .slice(0, 2)
                            .join('')
                            .toUpperCase();
                          return (
                            <span
                              className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-[11px] font-semibold border ${
                                isMine
                                  ? 'bg-blue-50 text-[#0071e3] border-blue-200/80'
                                  : 'bg-slate-100/90 text-slate-700 border-slate-200/80'
                              }`}
                            >
                              <span
                                className={`h-4 w-4 rounded-full text-[9px] font-bold flex items-center justify-center shrink-0 ${
                                  isMine
                                    ? 'bg-[#0071e3] text-white'
                                    : 'bg-slate-500 text-white'
                                }`}
                              >
                                {ownerInitials || 'U'}
                              </span>
                              <span>{ownerName}</span>
                              {isMine && (
                                <span className="text-[10px] font-bold opacity-80">
                                  (You)
                                </span>
                              )}
                            </span>
                          );
                        })()}
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <span className="block font-medium text-slate-800">
                          {task.callReason}
                        </span>
                        {task.productRecoveryDate ? (
                          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-teal-700 bg-teal-50 border border-teal-200/80 px-2 py-0.5 rounded-full mt-0.5">
                            <CalendarClock className="w-3 h-3" />
                            Open: {formatPortalDate(task.productRecoveryDate)}
                          </span>
                        ) : (
                          <span className="block text-[11px] font-mono text-slate-400 mt-0.5">
                            {formatDateTime(task.calledAt)}
                          </span>
                        )}
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <span
                          title={`Running month sheet: ${runningMonth}`}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200/70"
                        >
                          <span className="h-1.5 w-1.5 rounded-full bg-emerald-500" />
                          {runningMonth}
                        </span>
                      </td>

                      <td className="py-3 px-3">
                        <div className="space-y-1.5">
                          <select
                            aria-label={`Reason for leaving for ${task.username}`}
                            disabled={!canManageTasks}
                            value={selectedReasonForLeaving}
                            onChange={(e) => {
                              const nextReason = e.target.value;
                              setDraftReasonsForLeaving((prev) => ({
                                ...prev,
                                [task.id]: nextReason,
                              }));
                              setTurnOffDateErrorTaskId((prev) =>
                                prev === task.id ? null : prev
                              );
                            }}
                            className="glass-input px-2.5 py-1.5 text-xs rounded-lg text-slate-800 w-[164px]"
                          >
                            <option value="">Select Reason...</option>
                            {categories.reasonsForLeaving.map((r) => (
                              <option key={r} value={r}>
                                {r}
                              </option>
                            ))}
                          </select>
                          {isTurnOffReason(selectedReasonForLeaving) && (
                            <div className="flex flex-col gap-1 p-1.5 rounded-lg bg-blue-50/90 border border-blue-200/80 w-[164px]">
                              <div className="flex items-center justify-between gap-1 text-[10px] font-semibold text-[#0071e3]">
                                <span className="inline-flex items-center gap-1">
                                  <CalendarClock className="w-3 h-3" />
                                  Reconnect Date
                                </span>
                                <select
                                  aria-label={`Reconnect month for ${task.username}`}
                                  disabled={!canManageTasks}
                                  value={
                                    draftReconnectMonths[task.id] ??
                                    task.reconnectMonth ??
                                    defaultNextMonth
                                  }
                                  onChange={(e) =>
                                    setDraftReconnectMonths((prev) => ({
                                      ...prev,
                                      [task.id]: e.target.value as MonthKey,
                                    }))
                                  }
                                  className="bg-white border border-blue-200 rounded px-1 py-0.5 text-[10px] font-semibold text-slate-800"
                                >
                                  {MONTHS.map((m) => (
                                    <option key={m} value={m}>
                                      {m}
                                    </option>
                                  ))}
                                </select>
                              </div>
                              <input
                                type="date"
                                aria-label={`Reconnect call date for ${task.username}`}
                                disabled={!canManageTasks}
                                value={draftReconnectDates[task.id] ?? ''}
                                onChange={(e) => {
                                  setDraftReconnectDates((prev) => ({
                                    ...prev,
                                    [task.id]: e.target.value,
                                  }));
                                  setTurnOffDateErrorTaskId((prev) =>
                                    prev === task.id ? null : prev
                                  );
                                }}
                                className={`bg-white border rounded px-1.5 py-1 text-[11px] font-mono text-slate-800 w-full ${
                                  turnOffDateErrorTaskId === task.id
                                    ? 'border-rose-500 ring-1 ring-rose-400'
                                    : 'border-blue-200'
                                }`}
                              />
                            </div>
                          )}
                        </div>
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <select
                          aria-label={`Assign user for ${task.username}`}
                          disabled={!canManageTasks}
                          value={selectedAssignee}
                          onChange={(e) =>
                            setDraftAssignees((prev) => ({
                              ...prev,
                              [task.id]: e.target.value,
                            }))
                          }
                          className="glass-input px-2.5 py-1.5 text-xs rounded-lg text-slate-800 w-[138px]"
                        >
                          {eligibleStaff.map((u) => (
                            <option key={u.id} value={u.id}>
                              {u.name}
                            </option>
                          ))}
                        </select>
                      </td>

                      <td className="py-3 px-3.5 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => setDetailTaskId(task.id)}
                            aria-label={`View details for ${task.name}`}
                            title="View full task & call details"
                            className="p-1.5 rounded-lg text-slate-500 hover:text-[#0071e3] hover:bg-blue-50 transition-colors cursor-pointer"
                          >
                            <Eye className="w-4 h-4" />
                          </button>

                          <button
                            type="button"
                            disabled={!canManageTasks || !selectedAssignee}
                            onClick={() => {
                              const turnOff = isTurnOffReason(selectedReasonForLeaving);
                              const chosenDate = (draftReconnectDates[task.id] ?? '').trim();
                              if (turnOff && !chosenDate) {
                                setTurnOffDateErrorTaskId(task.id);
                                setDetailTaskId(task.id);
                                return;
                              }
                              const chosenMonth =
                                draftReconnectMonths[task.id] ??
                                task.reconnectMonth ??
                                defaultNextMonth;
                              onAssignTaskToCollection(
                                task.id,
                                selectedAssignee,
                                runningMonth,
                                selectedReasonForLeaving,
                                turnOff ? chosenMonth : undefined,
                                turnOff ? formatPortalDate(chosenDate) : undefined
                              );
                            }}
                            className="px-2.5 py-1.5 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-lg shadow-xs transition-colors inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap disabled:opacity-50"
                          >
                            <Send className="w-3.5 h-3.5" />
                            Assign
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Task Details Pop-up Modal */}
      {detailTask &&
        (() => {
          const taskOffice = resolveTaskOffice(detailTask, officeRules);
          const eligibleStaff = getEligibleAssignees(taskOffice);
          const defaultForTask =
            eligibleStaff.find((u) => u.roleId === 'role-field-tech')?.id ??
            eligibleStaff[0]?.id ??
            '';
          const selectedAssignee =
            draftAssignees[detailTask.id] ?? defaultForTask;
          const selectedReasonForLeaving =
            draftReasonsForLeaving[detailTask.id] ?? detailTask.reasonForLeaving ?? '';

          return (
            <div
              role="dialog"
              aria-modal="true"
              aria-label={`Task details for ${detailTask.name}`}
              className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
            >
              <div className="glass-popover w-full max-w-xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col">
                <div className="px-6 py-4 border-b border-slate-200/70 flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-2">
                      <h2 className="font-display text-lg font-bold text-slate-900">
                        {detailTask.name}
                      </h2>
                      <span
                        className={`text-[11px] font-semibold px-2 py-0.5 rounded-full ${
                          detailTask.callStatus === 'Lock'
                            ? 'bg-rose-50 text-rose-700'
                            : 'bg-amber-50 text-amber-700'
                        }`}
                      >
                        {detailTask.callStatus}
                      </span>
                      {taskOffice && (
                        <span
                          className={`text-[11px] font-semibold px-2 py-0.5 rounded-full border ${OFFICE_BADGE_STYLES[taskOffice.color]}`}
                        >
                          {taskOffice.officeName}
                        </span>
                      )}
                    </div>
                    <p className="text-xs font-mono text-slate-500 mt-1">
                      SN #{detailTask.sn} · {detailTask.custId} · @{detailTask.username}
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setDetailTaskId(null)}
                    aria-label="Close task details"
                    className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer shrink-0"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>

                <div className="p-6 overflow-y-auto portal-scroll space-y-4">
                  <div className="rounded-2xl bg-blue-50/55 border border-blue-100 p-4 space-y-3">
                    <p className="text-[11px] font-bold uppercase tracking-wider text-[#0071e3]">
                      Subscriber Info (Auto-Entered up to Plan)
                    </p>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                      <div className="flex items-start gap-2">
                        <Phone className="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0" />
                        <div>
                          <p className="text-[11px] text-slate-500">Mobile Number</p>
                          <p className="font-mono font-semibold text-slate-900">
                            {detailTask.mobile || '—'}
                          </p>
                        </div>
                      </div>
                      <div className="flex items-start gap-2">
                        <Calendar className="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0" />
                        <div>
                          <p className="text-[11px] text-slate-500">Plan (Package)</p>
                          <p className="font-semibold text-slate-900">
                            {detailTask.packagePlan}
                          </p>
                        </div>
                      </div>
                    </div>
                    <div className="flex items-start gap-2 text-xs pt-1 border-t border-blue-100/80">
                      <MapPin className="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0" />
                      <div>
                        <p className="text-[11px] text-slate-500">Full Address</p>
                        <p className="text-slate-800 leading-relaxed">
                          {detailTask.address}
                        </p>
                      </div>
                    </div>
                  </div>

                  <div className="rounded-2xl bg-white/80 border border-slate-200/80 p-4 space-y-2.5 text-xs">
                    <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                      Phone Call Details
                    </p>
                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                      <div>
                        <p className="text-[11px] text-slate-500">Call By</p>
                        <p className="font-semibold text-slate-900 mt-0.5">
                          {detailTask.callBy}
                        </p>
                      </div>
                      <div>
                        <p className="text-[11px] text-slate-500">Reason</p>
                        <p className="font-semibold text-slate-900 mt-0.5">
                          {detailTask.callReason}
                        </p>
                      </div>
                      <div>
                        <p className="text-[11px] text-slate-500">Call Date</p>
                        <p className="font-mono text-slate-700 mt-0.5">
                          {formatDateTime(detailTask.calledAt)}
                        </p>
                      </div>
                    </div>
                    <div className="pt-2 border-t border-slate-200/60 flex flex-wrap items-center justify-between gap-3">
                      <div>
                        <p className="text-[11px] text-slate-500">Call Remarks</p>
                        <p className="text-slate-700 mt-0.5 leading-relaxed">
                          {detailTask.callRemarks || 'No call remarks recorded.'}
                        </p>
                      </div>
                      {detailTask.productRecoveryDate && (
                        <div className="px-3 py-1.5 rounded-xl bg-teal-50 border border-teal-200 text-teal-900">
                          <p className="text-[10px] font-bold uppercase tracking-wider text-teal-700">
                            Product Recovery Date
                          </p>
                          <p className="font-mono font-semibold text-xs">
                            {formatPortalDate(detailTask.productRecoveryDate)}
                          </p>
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="rounded-2xl bg-white/80 border border-blue-100 p-4 space-y-3">
                    <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                      Assign &amp; Move to Running Month Collection
                    </p>
                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                      <div>
                        <label className="block text-[11px] font-medium text-slate-600 mb-1">
                          {taskOffice ? `Assign User (${taskOffice.officeName})` : 'Assign User'}
                        </label>
                        <select
                          disabled={!canManageTasks}
                          value={selectedAssignee}
                          onChange={(e) =>
                            setDraftAssignees((prev) => ({
                              ...prev,
                              [detailTask.id]: e.target.value,
                            }))
                          }
                          className="glass-input w-full px-3 py-2 text-xs rounded-xl text-slate-800"
                        >
                          {eligibleStaff.map((u) => (
                            <option key={u.id} value={u.id}>
                              {u.name}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block text-[11px] font-medium text-slate-600 mb-1">
                          Reason for Leaving
                        </label>
                        <select
                          disabled={!canManageTasks}
                          value={selectedReasonForLeaving}
                          onChange={(e) => {
                            const nextReason = e.target.value;
                            setDraftReasonsForLeaving((prev) => ({
                              ...prev,
                              [detailTask.id]: nextReason,
                            }));
                            setTurnOffDateErrorTaskId((prev) =>
                              prev === detailTask.id ? null : prev
                            );
                          }}
                          className="glass-input w-full px-3 py-2 text-xs rounded-xl text-slate-800"
                        >
                          <option value="">Select Reason...</option>
                          {categories.reasonsForLeaving.map((r) => (
                            <option key={r} value={r}>
                              {r}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block text-[11px] font-medium text-slate-600 mb-1">
                          Sheet Month (Auto Running Month)
                        </label>
                        <div className="w-full px-3 py-2 text-xs rounded-xl bg-emerald-50/80 border border-emerald-200/80 text-emerald-800 font-semibold flex items-center gap-1.5">
                          <span className="h-2 w-2 rounded-full bg-emerald-500" />
                          {runningMonth} (Running · Open)
                        </div>
                      </div>
                    </div>

                    {isTurnOffReason(selectedReasonForLeaving) && (
                      <div className="rounded-xl bg-blue-50/85 border border-blue-200 p-3.5 space-y-2.5">
                        <div className="flex items-center justify-between gap-2">
                          <p className="text-xs font-bold text-[#0071e3] flex items-center gap-1.5">
                            <CalendarClock className="w-4 h-4" />
                            Turn Off — Reconnection Call Reminder Schedule
                          </p>
                          <span className="text-[11px] font-semibold text-blue-800">
                            Shows in Call Reminders &amp; Web Push
                          </span>
                        </div>
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                          <div>
                            <label className="block text-[11px] font-medium text-slate-700 mb-1">
                              Reconnect Target Month
                            </label>
                            <select
                              disabled={!canManageTasks}
                              value={
                                draftReconnectMonths[detailTask.id] ??
                                detailTask.reconnectMonth ??
                                defaultNextMonth
                              }
                              onChange={(e) =>
                                setDraftReconnectMonths((prev) => ({
                                  ...prev,
                                  [detailTask.id]: e.target.value as MonthKey,
                                }))
                              }
                              className="glass-input w-full px-3 py-2 text-xs rounded-xl text-slate-800"
                            >
                              {MONTHS.map((m) => (
                                <option key={m} value={m}>
                                  {m}
                                </option>
                              ))}
                            </select>
                          </div>
                          <div>
                            <label className="block text-[11px] font-medium text-slate-700 mb-1">
                              Reconnect Call Date *
                            </label>
                            <input
                              type="date"
                              disabled={!canManageTasks}
                              value={draftReconnectDates[detailTask.id] ?? ''}
                              onChange={(e) => {
                                setDraftReconnectDates((prev) => ({
                                  ...prev,
                                  [detailTask.id]: e.target.value,
                                }));
                                setTurnOffDateErrorTaskId((prev) =>
                                  prev === detailTask.id ? null : prev
                                );
                              }}
                              className={`glass-input w-full px-3 py-2 text-xs rounded-xl font-mono text-slate-800 ${
                                turnOffDateErrorTaskId === detailTask.id
                                  ? 'border-rose-500 ring-1 ring-rose-400'
                                  : ''
                              }`}
                            />
                          </div>
                        </div>
                        {turnOffDateErrorTaskId === detailTask.id && (
                          <p className="text-[11px] font-semibold text-rose-700">
                            Please select a Reconnect Call Date for Turn Off before assigning.
                          </p>
                        )}
                      </div>
                    )}
                  </div>
                </div>

                <div className="px-6 py-3.5 border-t border-slate-200/70 flex items-center justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setDetailTaskId(null)}
                    className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
                  >
                    Close
                  </button>
                  <button
                    type="button"
                    disabled={!canManageTasks || !selectedAssignee}
                    onClick={() => {
                      const turnOff = isTurnOffReason(selectedReasonForLeaving);
                      const chosenDate = (draftReconnectDates[detailTask.id] ?? '').trim();
                      if (turnOff && !chosenDate) {
                        setTurnOffDateErrorTaskId(detailTask.id);
                        return;
                      }
                      const chosenMonth =
                        draftReconnectMonths[detailTask.id] ??
                        detailTask.reconnectMonth ??
                        defaultNextMonth;
                      onAssignTaskToCollection(
                        detailTask.id,
                        selectedAssignee,
                        runningMonth,
                        selectedReasonForLeaving,
                        turnOff ? chosenMonth : undefined,
                        turnOff ? formatPortalDate(chosenDate) : undefined
                      );
                      setDetailTaskId(null);
                    }}
                    className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                  >
                    <Send className="w-3.5 h-3.5" />
                    Assign &amp; Move to {runningMonth} Collection
                  </button>
                </div>
              </div>
            </div>
          );
        })()}

      {/* Manual Task List Add Customer Modal (Name, Cust ID, Username, Package, Product Recovery Date) */}
      {addModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Add Customer to Task List"
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-lg rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between gap-3">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900 flex items-center gap-2">
                  <PackageCheck className="w-5 h-5 text-[#0071e3]" />
                  Add Customer (Task List)
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Manual entry for product open/recovery tracking with date reminder
                </p>
              </div>
              <button
                type="button"
                onClick={() => setAddModalOpen(false)}
                aria-label="Close add customer dialog"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={handleSubmitManualTask} className="p-6 space-y-4">
              {addFormError && (
                <div
                  role="alert"
                  className="px-4 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700"
                >
                  {addFormError}
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Name *
                  </label>
                  <input
                    type="text"
                    required
                    value={manualForm.name}
                    onChange={(e) =>
                      setManualForm((prev) => ({ ...prev, name: e.target.value }))
                    }
                    placeholder="Customer full name"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Cust ID
                  </label>
                  <input
                    type="text"
                    value={manualForm.custId}
                    onChange={(e) =>
                      setManualForm((prev) => ({ ...prev, custId: e.target.value }))
                    }
                    placeholder="e.g. 1250"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Username *
                  </label>
                  <input
                    type="text"
                    required
                    value={manualForm.username}
                    onChange={(e) =>
                      setManualForm((prev) => ({ ...prev, username: e.target.value }))
                    }
                    placeholder="e.g. net_hasib09"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Package *
                  </label>
                  <select
                    required
                    value={manualForm.packagePlan}
                    onChange={(e) =>
                      setManualForm((prev) => ({
                        ...prev,
                        packagePlan: e.target.value,
                      }))
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    {categories.plans.length === 0 ? (
                      <option value="Unspecified">Unspecified</option>
                    ) : (
                      categories.plans.map((p) => (
                        <option key={p} value={p}>
                          {p}
                        </option>
                      ))
                    )}
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Product Recovery Date (Kobe Open Korte Hobe) *
                </label>
                <input
                  type="date"
                  required
                  value={toHtmlDateInputValue(manualForm.productRecoveryDate)}
                  onChange={(e) =>
                    setManualForm((prev) => ({
                      ...prev,
                      productRecoveryDate: e.target.value,
                    }))
                  }
                  className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                />
                <p className="text-[11px] text-teal-700 font-medium mt-1.5 flex items-center gap-1.5">
                  <CalendarClock className="w-3.5 h-3.5 shrink-0" />
                  Oi date-e auto reminder ashbe: &ldquo;Ajke ei user er product open korte hobe&rdquo;
                </p>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Reason for Leaving
                  </label>
                  <select
                    value={manualForm.reasonForLeaving}
                    onChange={(e) =>
                      setManualForm((prev) => ({
                        ...prev,
                        reasonForLeaving: e.target.value,
                      }))
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    <option value="">Select Reason...</option>
                    {categories.reasonsForLeaving.map((r) => (
                      <option key={r} value={r}>
                        {r}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Input By (Kon Person Eita Dise)
                  </label>
                  <input
                    type="text"
                    disabled
                    value={activeUser.name}
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl bg-slate-100 text-slate-700 font-medium cursor-not-allowed"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Address
                  </label>
                  <input
                    type="text"
                    value={manualForm.address}
                    onChange={(e) =>
                      setManualForm((prev) => ({ ...prev, address: e.target.value }))
                    }
                    placeholder="Customer address"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Remarks
                  </label>
                  <input
                    type="text"
                    value={manualForm.callRemarks}
                    onChange={(e) =>
                      setManualForm((prev) => ({ ...prev, callRemarks: e.target.value }))
                    }
                    placeholder="Task or call remarks"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
              </div>

              <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setAddModalOpen(false)}
                  className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm cursor-pointer inline-flex items-center gap-1.5"
                >
                  <Plus className="w-4 h-4" />
                  Add Task
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
