import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Building2,
  CalendarClock,
  CheckCircle2,
  ClipboardList,
  Download,
  Edit3,
  Lock,
  RefreshCw,
  Search,
  ShieldCheck,
  Trash2,
  Unlock,
  X,
} from 'lucide-react';
import {
  MONTHS,
  MonthKey,
  MonthLockSetting,
  OfficeBadgeColor,
  OfficeSequenceRule,
  PRODUCT_COLLECTION_HEADERS,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  canUserControlProductRecord,
  createProductCollectionWorkbook,
  getNextSerialNumber,
  getVisibleProductsForUser,
  isEquipmentPending,
  isMonthSheetLocked,
  isTurnOffReason,
  resolveProductOffice,
} from '../utils/portalLogic';

const OFFICE_BADGE_STYLES: Record<OfficeBadgeColor, string> = {
  blue: 'bg-blue-50 text-[#0071e3] border-blue-200/80',
  emerald: 'bg-emerald-50 text-emerald-700 border-emerald-200/80',
  violet: 'bg-violet-50 text-violet-700 border-violet-200/80',
  amber: 'bg-amber-50 text-amber-800 border-amber-200/80',
  rose: 'bg-rose-50 text-rose-700 border-rose-200/80',
  cyan: 'bg-cyan-50 text-cyan-800 border-cyan-200/80',
};

interface ProductCollectionViewProps {
  records: ProductCollectionRecord[];
  selectedMonth: MonthKey | 'All';
  onSelectMonth: (month: MonthKey | 'All') => void;
  categories: SystemCategories;
  activeUser: UserAccount;
  users: UserAccount[];
  roles: RoleDefinition[];
  officeRules: OfficeSequenceRule[];
  monthLocks: Record<MonthKey, MonthLockSetting>;
  pendingTaskCount: number;
  canEdit: boolean;
  canDelete: boolean;
  canUpdateOpenBy: boolean;
  canManageMonthLocks: boolean;
  canExport: boolean;
  canSync: boolean;
  onSaveRecord: (record: ProductCollectionRecord, isNew: boolean) => void;
  onDeleteRecord: (id: string) => void;
  onQuickFieldChange: (
    id: string,
    field: 'onu' | 'fiber' | 'tj' | 'adapter' | 'openBy',
    value: string
  ) => void;
  onSyncSheets: () => void;
  onJumpToTaskList: () => void;
  onJumpToMonthLockSettings: () => void;
  externalEditProductId?: string | null;
  onClearExternalEditProduct?: () => void;
  isSyncing: boolean;
}

interface ProductFormState {
  id?: string;
  month: MonthKey;
  userName: string;
  userId: string;
  userAddress: string;
  mobileNumber: string;
  plan: string;
  reasonForLeaving: string;
  reconnectMonth: MonthKey;
  reconnectCallDate: string;
  lineCategory: string;
  endDate: string;
  openingDate: string;
  onuSerialNo: string;
  onu: string;
  fiber: string;
  tj: string;
  adapter: string;
  remarks: string;
  openBy: string;
}

export const ProductCollectionView: React.FC<ProductCollectionViewProps> = ({
  records,
  selectedMonth,
  onSelectMonth,
  categories,
  activeUser,
  users,
  roles,
  officeRules,
  monthLocks,
  pendingTaskCount,
  canEdit,
  canDelete,
  canUpdateOpenBy,
  canManageMonthLocks,
  canExport,
  canSync,
  onSaveRecord,
  onDeleteRecord,
  onQuickFieldChange,
  onSyncSheets,
  onJumpToTaskList,
  onJumpToMonthLockSettings,
  externalEditProductId,
  onClearExternalEditProduct,
  isSyncing,
}) => {
  const [officeFilter, setOfficeFilter] = useState<string>('All');
  const [search, setSearch] = useState('');
  const [planFilter, setPlanFilter] = useState('All');
  const [lineFilter, setLineFilter] = useState('All');
  const [pendingOnly, setPendingOnly] = useState(false);

  const [modalOpen, setModalOpen] = useState(false);
  const [editingRecord, setEditingRecord] = useState<ProductCollectionRecord | null>(null);
  const [formError, setFormError] = useState('');
  const [form, setForm] = useState<ProductFormState>({
    month: selectedMonth === 'All' ? 'Dec' : selectedMonth,
    userName: '',
    userId: '',
    userAddress: '',
    mobileNumber: '',
    plan: categories.plans[0] ?? '',
    reasonForLeaving: categories.reasonsForLeaving[0] ?? '',
    reconnectMonth: MONTHS[new Date().getMonth()],
    reconnectCallDate: '',
    lineCategory: categories.lineCategories[0] ?? 'Fiber',
    endDate: new Date().toISOString().slice(0, 10),
    openingDate: '',
    onuSerialNo: '',
    onu: 'Pending',
    fiber: 'Pending',
    tj: 'Pending',
    adapter: 'Pending',
    remarks: '',
    openBy: categories.openByStaff[0] ?? '',
  });

  // Strict 3-branch isolation in Product Collection
  const accessScope = useMemo(
    () => getVisibleProductsForUser(records, activeUser, roles, officeRules),
    [records, activeUser, roles, officeRules]
  );

  const scopedRecords = accessScope.visibleProducts;
  const visibleOfficeRules = accessScope.allowedOffices;

  useEffect(() => {
    if (accessScope.canViewAllOffices) {
      setOfficeFilter('All');
    } else if (visibleOfficeRules.length === 1) {
      setOfficeFilter(visibleOfficeRules[0].id);
    } else {
      setOfficeFilter('All');
    }
  }, [activeUser.id, accessScope.canViewAllOffices, visibleOfficeRules]);

  const officeCounts = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of visibleOfficeRules) map.set(r.id, 0);
    for (const p of scopedRecords) {
      const off = resolveProductOffice(p, officeRules);
      if (off && map.has(off.id)) {
        map.set(off.id, (map.get(off.id) ?? 0) + 1);
      }
    }
    return map;
  }, [scopedRecords, visibleOfficeRules, officeRules]);

  const officeFilteredRecords = useMemo(
    () =>
      scopedRecords.filter((p) => {
        if (officeFilter === 'All') return true;
        const off = resolveProductOffice(p, officeRules);
        return off?.id === officeFilter;
      }),
    [scopedRecords, officeFilter, officeRules]
  );

  const monthCounts = useMemo(() => {
    const map: Record<string, { total: number; pending: number }> = {};
    for (const m of MONTHS) map[m] = { total: 0, pending: 0 };
    for (const r of officeFilteredRecords) {
      map[r.month].total += 1;
      if (isEquipmentPending(r.onu) || isEquipmentPending(r.fiber)) {
        map[r.month].pending += 1;
      }
    }
    return map;
  }, [officeFilteredRecords]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    return officeFilteredRecords
      .filter((r) => (selectedMonth === 'All' ? true : r.month === selectedMonth))
      .filter((r) => (planFilter === 'All' ? true : r.plan === planFilter))
      .filter((r) => (lineFilter === 'All' ? true : r.lineCategory === lineFilter))
      .filter((r) =>
        pendingOnly
          ? isEquipmentPending(r.onu) || isEquipmentPending(r.fiber)
          : true
      )
      .filter((r) => {
        if (!q) return true;
        return (
          r.userName.toLowerCase().includes(q) ||
          r.userId.toLowerCase().includes(q) ||
          r.mobileNumber.toLowerCase().includes(q) ||
          r.userAddress.toLowerCase().includes(q) ||
          r.onuSerialNo.toLowerCase().includes(q) ||
          (r.officeName ?? '').toLowerCase().includes(q) ||
          r.inputBy.toLowerCase().includes(q) ||
          r.openBy.toLowerCase().includes(q)
        );
      })
      .sort((a, b) => a.slNo - b.slNo);
  }, [
    officeFilteredRecords,
    selectedMonth,
    planFilter,
    lineFilter,
    pendingOnly,
    search,
  ]);

  const staffOptions = useMemo(() => {
    const names = new Set<string>(categories.openByStaff);
    for (const u of users) {
      if (u.active && u.name.trim()) names.add(u.name.trim());
    }
    return Array.from(names);
  }, [categories.openByStaff, users]);

  const activeMonthLockInfo = useMemo(
    () =>
      selectedMonth === 'All'
        ? null
        : isMonthSheetLocked(selectedMonth, monthLocks),
    [selectedMonth, monthLocks]
  );

  const assignedControllableCountInView = useMemo(() => {
    return filteredRecords.filter((row) => {
      const ctrl = canUserControlProductRecord(activeUser, roles, row, monthLocks);
      return ctrl.allowed && ctrl.isAssignedOverride;
    }).length;
  }, [filteredRecords, activeUser, roles, monthLocks]);

  const openEditModal = (rec: ProductCollectionRecord) => {
    const ctrl = canUserControlProductRecord(activeUser, roles, rec, monthLocks);
    if (!ctrl.allowed) return;
    setEditingRecord(rec);
    setFormError('');
    setForm({
      id: rec.id,
      month: rec.month,
      userName: rec.userName,
      userId: rec.userId,
      userAddress: rec.userAddress,
      mobileNumber: rec.mobileNumber,
      plan: rec.plan,
      reasonForLeaving: rec.reasonForLeaving,
      reconnectMonth: rec.reconnectMonth ?? MONTHS[new Date().getMonth()],
      reconnectCallDate: rec.reconnectCallDate ?? '',
      lineCategory: rec.lineCategory,
      endDate: rec.endDate,
      openingDate: rec.openingDate,
      onuSerialNo: rec.onuSerialNo,
      onu: rec.onu,
      fiber: rec.fiber,
      tj: rec.tj,
      adapter: rec.adapter,
      remarks: rec.remarks,
      openBy: rec.openBy,
    });
    setModalOpen(true);
  };

  useEffect(() => {
    if (!externalEditProductId) return;
    const rec = scopedRecords.find((r) => r.id === externalEditProductId);
    if (rec) {
      onSelectMonth(rec.month);
      openEditModal(rec);
    }
    onClearExternalEditProduct?.();
  }, [externalEditProductId, scopedRecords]);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRecord) return;
    if (!form.userName.trim() || !form.userId.trim() || !form.mobileNumber.trim()) {
      setFormError('User Name, User ID, and Mobile Number are required.');
      return;
    }
    if (isTurnOffReason(form.reasonForLeaving) && !form.reconnectCallDate) {
      setFormError(
        'For "Turn Off", please select the Reconnection Month and Call Date so the branch receives a call reminder.'
      );
      return;
    }

    const monthRecords = records.filter((r) => r.month === form.month);
    const nextSl = editingRecord.slNo || getNextSerialNumber(monthRecords);
    const matchedOpenByUser = users.find(
      (u) => u.name.trim().toLowerCase() === form.openBy.trim().toLowerCase()
    );
    const turnOffActive = isTurnOffReason(form.reasonForLeaving);

    const record: ProductCollectionRecord = {
      ...editingRecord,
      month: form.month,
      slNo: nextSl,
      userName: form.userName.trim(),
      userId: form.userId.trim(),
      userAddress: form.userAddress.trim(),
      mobileNumber: form.mobileNumber.trim(),
      plan: form.plan,
      reasonForLeaving: form.reasonForLeaving,
      reconnectMonth: turnOffActive ? form.reconnectMonth : undefined,
      reconnectCallDate: turnOffActive ? form.reconnectCallDate : undefined,
      reconnectCallCompleted: turnOffActive
        ? editingRecord.reconnectCallDate === form.reconnectCallDate
          ? editingRecord.reconnectCallCompleted
          : false
        : undefined,
      lineCategory: form.lineCategory,
      endDate: form.endDate,
      openingDate: form.openingDate,
      onuSerialNo: form.onuSerialNo.trim(),
      onu: form.onu,
      fiber: form.fiber,
      tj: form.tj,
      adapter: form.adapter,
      remarks: form.remarks.trim(),
      inputBy: editingRecord.inputBy,
      openBy: form.openBy,
      assignedUserId: matchedOpenByUser?.id ?? editingRecord.assignedUserId,
      assignedUserName: form.openBy || editingRecord.assignedUserName,
      updatedAt: new Date().toISOString(),
    };

    onSaveRecord(record, false);
    if (selectedMonth !== 'All' && selectedMonth !== form.month) {
      onSelectMonth(form.month);
    }
    setModalOpen(false);
  };

  const handleExportExcel = () => {
    const wb = createProductCollectionWorkbook(selectedMonth, filteredRecords);
    const filename = `Product_Collection_${selectedMonth}_${new Date()
      .toISOString()
      .slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  const statusTextColor = (val: string) => {
    if (isEquipmentPending(val)) return 'text-amber-700 font-semibold';
    if (val === 'N/A') return 'text-slate-400';
    return 'text-emerald-700 font-medium';
  };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Product Collection
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Stage 3 · Fed strictly from assigned Task List items (auto-entered up to Plan) · 1–31 monthly sheet lock active
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          {canSync && (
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
          {canExport && (
            <button
              type="button"
              onClick={handleExportExcel}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              Export Excel
            </button>
          )}
          <button
            type="button"
            onClick={onJumpToTaskList}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <ClipboardList className="w-4 h-4" />
            Assign via Task List
            {pendingTaskCount > 0 && (
              <span className="ml-0.5 px-1.5 py-0.5 rounded-full bg-white/25 text-white font-mono text-[10px] tabular-nums">
                {pendingTaskCount}
              </span>
            )}
          </button>
        </div>
      </div>

      {/* Strict 3-Branch Office Filter Bar */}
      <div className="glass-panel rounded-2xl p-3 flex flex-wrap items-center justify-between gap-2">
        <div
          role="tablist"
          aria-label="Filter product collection by branch office"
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
                ? `All Offices (${scopedRecords.length})`
                : `My Offices (${scopedRecords.length})`}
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

        {accessScope.isRestrictedToAssignedOffices &&
          visibleOfficeRules.length > 0 && (
            <span className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-[11px] font-semibold bg-emerald-50/90 text-emerald-800 border border-emerald-200/80 whitespace-nowrap">
              <Lock className="w-3 h-3" />
              Assigned Office Only
            </span>
          )}
      </div>

      {/* Separate Jan - Dec Sheet Selector with 1-31 Lock Badges */}
      <div
        role="tablist"
        aria-label="Monthly Google Sheet tabs"
        className="glass-panel rounded-2xl p-2 flex items-center gap-1 overflow-x-auto portal-scroll"
      >
        <button
          type="button"
          role="tab"
          aria-selected={selectedMonth === 'All'}
          onClick={() => onSelectMonth('All')}
          className={`px-3 py-2 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 cursor-pointer ${
            selectedMonth === 'All'
              ? 'bg-[#0071e3] text-white shadow-sm'
              : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
          }`}
        >
          All ({officeFilteredRecords.length})
        </button>
        {MONTHS.map((m) => {
          const isSelected = selectedMonth === m;
          const stats = monthCounts[m];
          const mLock = isMonthSheetLocked(m, monthLocks);
          return (
            <button
              key={m}
              type="button"
              role="tab"
              aria-selected={isSelected}
              title={mLock.reason}
              onClick={() => onSelectMonth(m)}
              className={`px-3 py-2 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 flex items-center gap-1.5 cursor-pointer ${
                isSelected
                  ? 'bg-[#0071e3] text-white shadow-sm'
                  : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
              }`}
            >
              {mLock.locked ? (
                <Lock
                  className={`w-3 h-3 ${
                    isSelected ? 'text-blue-100' : 'text-amber-500'
                  }`}
                />
              ) : (
                <span
                  className={`h-1.5 w-1.5 rounded-full ${
                    isSelected ? 'bg-emerald-300' : 'bg-emerald-500'
                  }`}
                />
              )}
              <span>{m}</span>
              <span
                className={`font-mono text-[11px] tabular-nums ${
                  isSelected
                    ? 'text-blue-100'
                    : stats.pending > 0
                    ? 'text-[#0071e3]'
                    : 'text-slate-400'
                }`}
              >
                {stats.total}
              </span>
            </button>
          );
        })}
      </div>

      {/* 1-31 Month Sheet Lock Banner */}
      {activeMonthLockInfo && (
        <div
          className={`glass-panel rounded-2xl px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs border ${
            activeMonthLockInfo.locked
              ? 'bg-amber-50/75 border-amber-200/80 text-amber-950'
              : 'bg-emerald-50/65 border-emerald-200/80 text-emerald-950'
          }`}
        >
          <div className="flex items-start sm:items-center gap-2.5 min-w-0">
            {activeMonthLockInfo.locked ? (
              <Lock className="w-4 h-4 text-amber-600 shrink-0 mt-0.5 sm:mt-0" />
            ) : (
              <Unlock className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5 sm:mt-0" />
            )}
            <div className="min-w-0">
              <p className="font-semibold">
                {selectedMonth} Sheet {activeMonthLockInfo.locked ? 'Locked' : 'Open'} ·{' '}
                <span className="font-mono text-[11px]">
                  {activeMonthLockInfo.windowLabel}
                </span>
              </p>
              <p className="text-[11px] opacity-85 mt-0.5">
                {activeMonthLockInfo.locked
                  ? `${activeMonthLockInfo.reason}. Only the assigned user on each row${
                      activeMonthLockInfo.assignedControllerName
                        ? ` or Month Controller (${activeMonthLockInfo.assignedControllerName})`
                        : ''
                    } can edit locked rows.`
                  : `${activeMonthLockInfo.reason}. Permitted operators can complete equipment fields after Plan.`}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {activeMonthLockInfo.locked && assignedControllableCountInView > 0 && (
              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold bg-emerald-100/90 text-emerald-800">
                <ShieldCheck className="w-3.5 h-3.5" />
                Assigned Control: {assignedControllableCountInView} editable
              </span>
            )}
            {canManageMonthLocks && (
              <button
                type="button"
                onClick={onJumpToMonthLockSettings}
                className="px-3 py-1.5 text-[11px] font-semibold bg-white/90 hover:bg-white text-slate-700 border border-slate-200/80 rounded-lg cursor-pointer whitespace-nowrap"
              >
                Manage Month Locks
              </button>
            )}
          </div>
        </div>
      )}

      {/* Filters & Search Bar */}
      <div className="glass-panel rounded-2xl p-3.5 flex flex-col lg:flex-row lg:items-center gap-3">
        <div className="relative flex-1 min-w-[220px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search User Name, User ID, Mobile, ONU Serial, Input By, Open By..."
            aria-label="Search product collection records"
            className="glass-input w-full pl-9 pr-3 py-2 text-xs rounded-xl text-slate-800 placeholder:text-slate-400"
          />
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <select
            aria-label="Filter by Plan"
            value={planFilter}
            onChange={(e) => setPlanFilter(e.target.value)}
            className="glass-input px-3 py-2 text-xs rounded-xl text-slate-700"
          >
            <option value="All">All Plans</option>
            {categories.plans.map((p) => (
              <option key={p} value={p}>
                {p}
              </option>
            ))}
          </select>

          <select
            aria-label="Filter by Line Category"
            value={lineFilter}
            onChange={(e) => setLineFilter(e.target.value)}
            className="glass-input px-3 py-2 text-xs rounded-xl text-slate-700"
          >
            <option value="All">All Line Categories</option>
            {categories.lineCategories.map((c) => (
              <option key={c} value={c}>
                {c}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={() => setPendingOnly((p) => !p)}
            aria-pressed={pendingOnly}
            className={`px-3 py-2 text-xs font-medium rounded-xl border transition-colors whitespace-nowrap cursor-pointer ${
              pendingOnly
                ? 'bg-[#0071e3] text-white border-[#0071e3]'
                : 'bg-white/75 text-slate-700 border-slate-200/80 hover:bg-white'
            }`}
          >
            Pending ONU / Fiber Only
          </button>
        </div>
      </div>

      {/* 18-Column Product Collection Data Grid */}
      <div className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200/70 flex items-center justify-between text-xs text-slate-500">
          <span className="font-medium text-slate-700">
            Sheet: {selectedMonth === 'All' ? 'Jan – Dec Combined' : `${selectedMonth} Sheet`}
            <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">{filteredRecords.length} rows</span>
          </span>
          <span className="hidden sm:inline text-slate-400">
            Scroll horizontally to inspect all 18 Google Sheet columns
          </span>
        </div>

        <div className="overflow-x-auto portal-scroll">
          <table className="w-full text-left border-collapse min-w-[1650px]">
            <thead>
              <tr className="border-b border-slate-200/80 bg-white/60 text-[11px] font-semibold text-slate-600">
                {selectedMonth === 'All' && (
                  <th className="py-3 px-3 whitespace-nowrap">Month</th>
                )}
                <th className="py-3 px-3 whitespace-nowrap">Office</th>
                {PRODUCT_COLLECTION_HEADERS.map((header) => (
                  <th key={header} className="py-3 px-3 whitespace-nowrap">
                    {header}
                  </th>
                ))}
                <th className="py-3 px-3 text-right whitespace-nowrap sticky right-0 bg-white/95 backdrop-blur-md border-l border-slate-200/80 shadow-[-8px_0_16px_-12px_rgba(15,23,42,0.14)]">
                  Actions
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200/50 text-xs">
              {filteredRecords.length === 0 ? (
                <tr>
                  <td
                    colSpan={PRODUCT_COLLECTION_HEADERS.length + 3}
                    className="py-12 px-6 text-center"
                  >
                    <p className="text-sm font-semibold text-slate-700">
                      No collection entries found in {selectedMonth}
                    </p>
                    <p className="text-xs text-slate-500 mt-1">
                      New collection entries flow from Phone Call (✓ Done) → Task List (Assign User).
                    </p>
                    <button
                      type="button"
                      onClick={onJumpToTaskList}
                      className="mt-4 px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer"
                    >
                      Go to Task List
                    </button>
                  </td>
                </tr>
              ) : (
                filteredRecords.map((row) => {
                  const rowControl = canUserControlProductRecord(
                    activeUser,
                    roles,
                    row,
                    monthLocks
                  );
                  const canInlineUpdate =
                    rowControl.allowed &&
                    (canUpdateOpenBy || rowControl.isAssignedOverride);
                  const canRowEdit =
                    rowControl.allowed && (canEdit || rowControl.isAssignedOverride);
                  const canRowDelete =
                    canDelete && !rowControl.lockInfo.locked;

                  return (
                  <tr
                    key={row.id}
                    className={`transition-colors align-middle ${
                      rowControl.lockInfo.locked && !rowControl.allowed
                        ? 'bg-slate-50/40 text-slate-500'
                        : 'hover:bg-blue-50/45'
                    }`}
                  >
                    {selectedMonth === 'All' && (
                      <td className="py-2.5 px-3 font-semibold text-[#0071e3] whitespace-nowrap">
                        <span className="inline-flex items-center gap-1">
                          {rowControl.lockInfo.locked && (
                            <Lock className="w-3 h-3 text-amber-500" />
                          )}
                          {row.month}
                        </span>
                      </td>
                    )}
                    <td className="py-2.5 px-3 whitespace-nowrap">
                      {(() => {
                        const rowOffice = resolveProductOffice(row, officeRules);
                        return rowOffice ? (
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold border ${OFFICE_BADGE_STYLES[rowOffice.color]}`}
                          >
                            {rowOffice.officeName}
                          </span>
                        ) : (
                          <span className="text-[11px] text-slate-400">
                            {row.officeName || '—'}
                          </span>
                        );
                      })()}
                    </td>
                    <td className="py-2.5 px-3 font-mono tabular-nums text-slate-500">
                      {row.slNo}
                    </td>
                    <td className="py-2.5 px-3 font-semibold text-slate-900 whitespace-nowrap">
                      <div className="flex items-center gap-1.5">
                        <span>{row.userName}</span>
                        {row.fromTaskAutoFilled && (
                          <span className="text-[10px] font-medium px-1.5 py-0.5 rounded bg-blue-50 text-[#0071e3]">
                            Task
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="py-2.5 px-3 font-mono text-slate-700 whitespace-nowrap">
                      {row.userId}
                    </td>
                    <td
                      className="py-2.5 px-3 text-slate-600 max-w-[200px] truncate"
                      title={row.userAddress}
                    >
                      {row.userAddress}
                    </td>
                    <td className="py-2.5 px-3 font-mono tabular-nums text-slate-700 whitespace-nowrap">
                      {row.mobileNumber}
                    </td>
                    <td className="py-2.5 px-3 text-slate-800 whitespace-nowrap border-r border-blue-100/80">
                      {row.plan}
                    </td>
                    <td className="py-2.5 px-3 text-slate-700 whitespace-nowrap">
                      {row.reasonForLeaving ? (
                        <div className="flex flex-col gap-0.5">
                          <span className="font-medium">{row.reasonForLeaving}</span>
                          {isTurnOffReason(row.reasonForLeaving) &&
                            (row.reconnectMonth || row.reconnectCallDate) && (
                              <span
                                className={`inline-flex items-center gap-1 text-[10px] font-semibold font-mono ${
                                  row.reconnectCallCompleted
                                    ? 'text-emerald-700'
                                    : 'text-[#0071e3]'
                                }`}
                              >
                                {row.reconnectCallCompleted ? (
                                  <>
                                    <CheckCircle2 className="w-3 h-3" />
                                    Reconnect Called ({row.reconnectMonth})
                                  </>
                                ) : (
                                  <>
                                    <CalendarClock className="w-3 h-3" />
                                    Reconnect: {row.reconnectMonth}
                                    {row.reconnectCallDate
                                      ? ` (${row.reconnectCallDate})`
                                      : ''}
                                  </>
                                )}
                              </span>
                            )}
                        </div>
                      ) : (
                        <span className="text-amber-600 italic">Pending entry</span>
                      )}
                    </td>
                    <td className="py-2.5 px-3 text-slate-700 whitespace-nowrap">
                      {row.lineCategory || (
                        <span className="text-amber-600 italic">Pending entry</span>
                      )}
                    </td>
                    <td className="py-2.5 px-3 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                      {row.endDate || '—'}
                    </td>
                    <td className="py-2.5 px-3 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                      {row.openingDate || '—'}
                    </td>
                    <td className="py-2.5 px-3 font-mono text-slate-700 whitespace-nowrap">
                      {row.onuSerialNo || '—'}
                    </td>

                    {/* Inline Equipment Status Dropdowns: ONU, Fiber, TJ, Adapter */}
                    {(['onu', 'fiber', 'tj', 'adapter'] as const).map((field) => (
                      <td key={field} className="py-2 px-2.5 whitespace-nowrap">
                        {canInlineUpdate ? (
                          <select
                            aria-label={`${field.toUpperCase()} status for ${row.userName}`}
                            value={row[field]}
                            onChange={(e) =>
                              onQuickFieldChange(row.id, field, e.target.value)
                            }
                            className={`bg-white/70 border border-slate-200/80 rounded-lg px-2 py-1 text-xs focus:outline-none focus:border-[#0071e3] ${statusTextColor(
                              row[field]
                            )}`}
                          >
                            {categories.equipmentStatuses.map((st) => (
                              <option key={st} value={st} className="text-slate-800">
                                {st}
                              </option>
                            ))}
                          </select>
                        ) : (
                          <span className={statusTextColor(row[field])}>
                            {row[field]}
                          </span>
                        )}
                      </td>
                    ))}

                    <td
                      className="py-2.5 px-3 text-slate-600 max-w-[180px] truncate"
                      title={row.remarks}
                    >
                      {row.remarks || '—'}
                    </td>
                    <td className="py-2.5 px-3 font-medium text-slate-700 whitespace-nowrap">
                      {row.inputBy}
                    </td>
                    <td className="py-2 px-2.5 whitespace-nowrap">
                      {canInlineUpdate && !rowControl.lockInfo.locked ? (
                        <select
                          aria-label={`Open By technician for ${row.userName}`}
                          value={row.openBy}
                          onChange={(e) =>
                            onQuickFieldChange(row.id, 'openBy', e.target.value)
                          }
                          className="bg-white/75 border border-slate-200/80 rounded-lg px-2 py-1 text-xs text-slate-800 focus:outline-none focus:border-[#0071e3]"
                        >
                          <option value="">Unassigned</option>
                          {staffOptions.map((staff) => (
                            <option key={staff} value={staff}>
                              {staff}
                            </option>
                          ))}
                        </select>
                      ) : (
                        <span className="text-slate-700 font-medium">
                          {row.openBy || '—'}
                        </span>
                      )}
                    </td>

                    <td className="py-2 px-3 text-right whitespace-nowrap sticky right-0 bg-white/95 backdrop-blur-md border-l border-slate-200/80 shadow-[-8px_0_16px_-12px_rgba(15,23,42,0.14)]">
                      <div className="inline-flex items-center gap-1">
                        {rowControl.lockInfo.locked && !rowControl.allowed ? (
                          <span
                            title={rowControl.reason}
                            className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-amber-50 text-amber-700 text-[11px] font-medium"
                          >
                            <Lock className="w-3 h-3" />
                            Locked
                          </span>
                        ) : !canRowEdit && !canRowDelete ? (
                          <span className="text-[11px] text-slate-400">View only</span>
                        ) : (
                          <>
                            {rowControl.isAssignedOverride && (
                              <span
                                title={rowControl.reason}
                                className="inline-flex items-center p-1 rounded-md bg-emerald-50 text-emerald-700"
                              >
                                <ShieldCheck className="w-3.5 h-3.5" />
                              </span>
                            )}
                            {canRowEdit && (
                              <button
                                type="button"
                                onClick={() => openEditModal(row)}
                                aria-label={`Edit ${row.userName}`}
                                className="p-1.5 rounded-lg text-slate-500 hover:text-[#0071e3] hover:bg-blue-50 transition-colors cursor-pointer"
                              >
                                <Edit3 className="w-3.5 h-3.5" />
                              </button>
                            )}
                            {canRowDelete && (
                              <button
                                type="button"
                                onClick={() => onDeleteRecord(row.id)}
                                aria-label={`Delete ${row.userName}`}
                                className="p-1.5 rounded-lg text-slate-500 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    </td>
                  </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Add / Edit Entry Modal */}
      {modalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label={editingRecord ? 'Edit Product Collection Entry' : 'Add Product Collection Entry'}
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-3xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900">
                  {editingRecord ? 'Edit Collection Record' : 'New Product Collection Entry'}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Input By automatically stamped as{' '}
                  <span className="font-semibold text-slate-800">
                    {editingRecord ? editingRecord.inputBy : activeUser.name}
                  </span>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setModalOpen(false)}
                aria-label="Close modal"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form
              onSubmit={handleSubmit}
              className="p-6 overflow-y-auto portal-scroll space-y-4"
            >
              {formError && (
                <div
                  role="alert"
                  className="px-4 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700"
                >
                  {formError}
                </div>
              )}

              {/* Section 1: Auto-Entered up to Plan */}
              <div className="rounded-2xl bg-blue-50/55 border border-blue-100 p-4 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <p className="text-[11px] font-bold uppercase tracking-wider text-[#0071e3]">
                    1. Subscriber Identity &amp; Plan (Auto-Filled up to Plan from Task)
                  </p>
                  {editingRecord?.fromTaskAutoFilled && (
                    <span className="text-[11px] font-medium px-2 py-0.5 rounded-full bg-white text-[#0071e3] border border-blue-200/70">
                      Locked from Task
                    </span>
                  )}
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Month Sheet
                    </label>
                    <input
                      type="text"
                      readOnly
                      value={form.month}
                      className="w-full px-3 py-2 text-xs rounded-xl bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed font-semibold"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      User Name
                    </label>
                    <input
                      type="text"
                      required
                      readOnly={Boolean(editingRecord?.fromTaskAutoFilled)}
                      value={form.userName}
                      onChange={(e) => setForm({ ...form, userName: e.target.value })}
                      className={`w-full px-3 py-2 text-xs rounded-xl ${
                        editingRecord?.fromTaskAutoFilled
                          ? 'bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed'
                          : 'glass-input'
                      }`}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      User ID
                    </label>
                    <input
                      type="text"
                      required
                      readOnly={Boolean(editingRecord?.fromTaskAutoFilled)}
                      value={form.userId}
                      onChange={(e) => setForm({ ...form, userId: e.target.value })}
                      className={`w-full px-3 py-2 text-xs rounded-xl font-mono ${
                        editingRecord?.fromTaskAutoFilled
                          ? 'bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed'
                          : 'glass-input'
                      }`}
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      User Address
                    </label>
                    <input
                      type="text"
                      readOnly={Boolean(editingRecord?.fromTaskAutoFilled)}
                      value={form.userAddress}
                      onChange={(e) =>
                        setForm({ ...form, userAddress: e.target.value })
                      }
                      className={`w-full px-3 py-2 text-xs rounded-xl ${
                        editingRecord?.fromTaskAutoFilled
                          ? 'bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed'
                          : 'glass-input'
                      }`}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Mobile Number
                    </label>
                    <input
                      type="text"
                      required
                      readOnly={Boolean(editingRecord?.fromTaskAutoFilled)}
                      value={form.mobileNumber}
                      onChange={(e) =>
                        setForm({ ...form, mobileNumber: e.target.value })
                      }
                      className={`w-full px-3 py-2 text-xs rounded-xl font-mono ${
                        editingRecord?.fromTaskAutoFilled
                          ? 'bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed'
                          : 'glass-input'
                      }`}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Plan (Package)
                    </label>
                    {editingRecord?.fromTaskAutoFilled ? (
                      <input
                        type="text"
                        readOnly
                        value={form.plan}
                        className="w-full px-3 py-2 text-xs rounded-xl bg-slate-100/90 border border-slate-200/80 text-slate-700 font-semibold cursor-not-allowed"
                      />
                    ) : (
                      <select
                        value={form.plan}
                        onChange={(e) => setForm({ ...form, plan: e.target.value })}
                        className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                      >
                        {!categories.plans.includes(form.plan) && form.plan && (
                          <option value={form.plan}>{form.plan}</option>
                        )}
                        {categories.plans.map((p) => (
                          <option key={p} value={p}>
                            {p}
                          </option>
                        ))}
                      </select>
                    )}
                  </div>
                </div>
              </div>

              {/* Section 2: Remaining Fields After Plan */}
              <div className="space-y-4 pt-1">
                <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  2. Post-Plan Collection &amp; Equipment Fields (Entered by Assigned User)
                </p>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Reason for Leaving
                    </label>
                    <select
                      value={form.reasonForLeaving}
                      onChange={(e) =>
                        setForm({ ...form, reasonForLeaving: e.target.value })
                      }
                      className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                    >
                      <option value="">Select Reason for Leaving</option>
                      {categories.reasonsForLeaving.map((r) => (
                        <option key={r} value={r}>
                          {r}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      Line Category
                    </label>
                    <select
                      value={form.lineCategory}
                      onChange={(e) =>
                        setForm({ ...form, lineCategory: e.target.value })
                      }
                      className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                    >
                      <option value="">Select Line Category</option>
                      {categories.lineCategories.map((c) => (
                        <option key={c} value={c}>
                          {c}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                {/* Turn Off -> Reconnection Call Schedule */}
                {isTurnOffReason(form.reasonForLeaving) && (
                  <div className="rounded-2xl bg-blue-50/80 border border-blue-200/80 p-4 space-y-3">
                    <div className="flex items-center gap-2 text-xs font-semibold text-[#0071e3]">
                      <CalendarClock className="w-4 h-4 shrink-0" />
                      Turn Off Reconnection Schedule — Call Reminder
                    </div>
                    <p className="text-[11px] text-slate-600">
                      Select which month and date this subscriber plans to reconnect. The branch team will automatically receive a call notification in that month/date.
                    </p>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          Reconnection Month *
                        </label>
                        <select
                          value={form.reconnectMonth}
                          onChange={(e) =>
                            setForm({
                              ...form,
                              reconnectMonth: e.target.value as MonthKey,
                            })
                          }
                          className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                        >
                          {MONTHS.map((m) => (
                            <option key={m} value={m}>
                              {m}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block text-xs font-medium text-slate-700 mb-1">
                          Reconnection Call Date *
                        </label>
                        <input
                          type="date"
                          required
                          value={form.reconnectCallDate}
                          onChange={(e) => {
                            const val = e.target.value;
                            const d = val ? new Date(val) : null;
                            const derivedMonth =
                              d && !Number.isNaN(d.getTime())
                                ? MONTHS[d.getMonth()]
                                : form.reconnectMonth;
                            setForm({
                              ...form,
                              reconnectCallDate: val,
                              reconnectMonth: derivedMonth,
                            });
                          }}
                          className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                        />
                      </div>
                    </div>
                  </div>
                )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    End Date
                  </label>
                  <input
                    type="date"
                    value={form.endDate}
                    onChange={(e) => setForm({ ...form, endDate: e.target.value })}
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Opening Date
                  </label>
                  <input
                    type="date"
                    value={form.openingDate}
                    onChange={(e) =>
                      setForm({ ...form, openingDate: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    ONU Serial No.
                  </label>
                  <input
                    type="text"
                    value={form.onuSerialNo}
                    onChange={(e) =>
                      setForm({ ...form, onuSerialNo: e.target.value })
                    }
                    placeholder="e.g. ZTEGC901A412"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
                {(
                  [
                    { key: 'onu', label: 'ONU' },
                    { key: 'fiber', label: 'Fiber' },
                    { key: 'tj', label: 'TJ' },
                    { key: 'adapter', label: 'Adapter' },
                  ] as const
                ).map((item) => (
                  <div key={item.key}>
                    <label className="block text-xs font-medium text-slate-700 mb-1">
                      {item.label}
                    </label>
                    <select
                      value={form[item.key]}
                      onChange={(e) =>
                        setForm({ ...form, [item.key]: e.target.value })
                      }
                      className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                    >
                      {categories.equipmentStatuses.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Input By (Auto)
                  </label>
                  <input
                    type="text"
                    readOnly
                    value={editingRecord ? editingRecord.inputBy : activeUser.name}
                    className="w-full px-3 py-2 text-xs rounded-xl bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Open By (Technician)
                  </label>
                  <select
                    value={form.openBy}
                    onChange={(e) => setForm({ ...form, openBy: e.target.value })}
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    <option value="">Select Assigned Staff</option>
                    {staffOptions.map((staff) => (
                      <option key={staff} value={staff}>
                        {staff}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Remarks
                  </label>
                  <input
                    type="text"
                    value={form.remarks}
                    onChange={(e) => setForm({ ...form, remarks: e.target.value })}
                    placeholder="Field notes..."
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
              </div>
              </div>

              <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  onClick={() => setModalOpen(false)}
                  className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl transition-colors cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors cursor-pointer"
                >
                  {editingRecord ? 'Save Changes' : 'Save Entry'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
