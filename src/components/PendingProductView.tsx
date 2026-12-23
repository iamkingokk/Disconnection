import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  CalendarClock,
  CheckCircle2,
  ExternalLink,
  Lock,
  Package,
  Phone,
  PhoneCall,
  RefreshCw,
  Search,
  X,
} from 'lucide-react';
import {
  MONTHS,
  MonthKey,
  ProductCollectionRecord,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  FULL_MONTH_NAMES,
  formatBangladeshMobile,
  formatPortalDate,
  formatPortalDateTime,
  isEquipmentPending,
  isProductEquipmentAnyPending,
  toHtmlDateInputValue,
} from '../utils/portalLogic';

export interface PendingProductUpdatePatch {
  onu?: string;
  fiber?: string;
  tj?: string;
  adapter?: string;
  onuSerialNo?: string;
  remarks?: string;
  pendingCallRemarks?: string;
  pendingFollowUpDate?: string;
  isCallAttempt?: boolean;
}

interface PendingProductViewProps {
  records: ProductCollectionRecord[];
  categories: SystemCategories;
  activeUser: UserAccount;
  canManagePendingProducts: boolean;
  canSync?: boolean;
  isSyncing?: boolean;
  onSyncSheets?: () => void;
  onUpdatePendingRecord: (
    recordId: string,
    patch: PendingProductUpdatePatch
  ) => void;
  onJumpToMonthSheet: (month: MonthKey) => void;
  externalFocusProductId?: string | null;
  onClearExternalFocusProduct?: () => void;
}

export const PendingProductView: React.FC<PendingProductViewProps> = ({
  records,
  categories,
  activeUser,
  canManagePendingProducts,
  canSync = false,
  isSyncing = false,
  onSyncSheets,
  onUpdatePendingRecord,
  onJumpToMonthSheet,
  externalFocusProductId,
  onClearExternalFocusProduct,
}) => {
  const [selectedMonthFilter, setSelectedMonthFilter] = useState<MonthKey | 'All'>('All');
  const [equipmentFilter, setEquipmentFilter] = useState<'All' | 'onu' | 'fiber' | 'tj' | 'adapter'>('All');
  const [search, setSearch] = useState('');
  const [callModalRecordId, setCallModalRecordId] = useState<string | null>(null);

  const [draftOnu, setDraftOnu] = useState('Pending');
  const [draftFiber, setDraftFiber] = useState('Pending');
  const [draftTj, setDraftTj] = useState('Pending');
  const [draftAdapter, setDraftAdapter] = useState('Pending');
  const [draftOnuSerial, setDraftOnuSerial] = useState('');
  const [draftCallRemarks, setDraftCallRemarks] = useState('');
  const [draftFollowUpDate, setDraftFollowUpDate] = useState('');
  const [draftRemarks, setDraftRemarks] = useState('');

  const pendingRecords = useMemo(
    () => records.filter((r) => isProductEquipmentAnyPending(r)),
    [records]
  );

  const monthCounts = useMemo(() => {
    const counts = new Map<MonthKey, number>();
    for (const m of MONTHS) counts.set(m, 0);
    for (const r of pendingRecords) {
      counts.set(r.month, (counts.get(r.month) ?? 0) + 1);
    }
    return counts;
  }, [pendingRecords]);

  const activeMonthsWithPending = useMemo(
    () => MONTHS.filter((m) => (monthCounts.get(m) ?? 0) > 0),
    [monthCounts]
  );

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    return pendingRecords
      .filter((r) => (selectedMonthFilter === 'All' ? true : r.month === selectedMonthFilter))
      .filter((r) => {
        if (equipmentFilter === 'All') return true;
        return isEquipmentPending(r[equipmentFilter]);
      })
      .filter((r) => {
        if (!q) return true;
        return (
          r.userName.toLowerCase().includes(q) ||
          r.userId.toLowerCase().includes(q) ||
          r.mobileNumber.toLowerCase().includes(q) ||
          r.plan.toLowerCase().includes(q) ||
          r.reasonForLeaving.toLowerCase().includes(q) ||
          r.openBy.toLowerCase().includes(q) ||
          r.month.toLowerCase().includes(q)
        );
      })
      .sort(
        (a, b) =>
          MONTHS.indexOf(a.month) - MONTHS.indexOf(b.month) || a.slNo - b.slNo
      );
  }, [pendingRecords, selectedMonthFilter, equipmentFilter, search]);

  const breakdown = useMemo(() => {
    const scope =
      selectedMonthFilter === 'All'
        ? pendingRecords
        : pendingRecords.filter((r) => r.month === selectedMonthFilter);
    return {
      total: scope.length,
      onu: scope.filter((r) => isEquipmentPending(r.onu)).length,
      fiber: scope.filter((r) => isEquipmentPending(r.fiber)).length,
      tj: scope.filter((r) => isEquipmentPending(r.tj)).length,
      adapter: scope.filter((r) => isEquipmentPending(r.adapter)).length,
    };
  }, [pendingRecords, selectedMonthFilter]);

  const modalRecord = useMemo(
    () =>
      callModalRecordId
        ? records.find((r) => r.id === callModalRecordId) ?? null
        : null,
    [callModalRecordId, records]
  );

  const openCallModal = (rec: ProductCollectionRecord) => {
    if (!canManagePendingProducts) return;
    setCallModalRecordId(rec.id);
    setDraftOnu(rec.onu || 'Pending');
    setDraftFiber(rec.fiber || 'Pending');
    setDraftTj(rec.tj || 'Pending');
    setDraftAdapter(rec.adapter || 'Pending');
    setDraftOnuSerial(rec.onuSerialNo || '');
    setDraftCallRemarks(rec.pendingCallRemarks || '');
    setDraftFollowUpDate(toHtmlDateInputValue(rec.pendingFollowUpDate));
    setDraftRemarks(rec.remarks || '');
  };

  useEffect(() => {
    if (!externalFocusProductId) return;
    const match = records.find((r) => r.id === externalFocusProductId);
    if (match) {
      setSelectedMonthFilter(match.month);
      if (canManagePendingProducts) {
        setCallModalRecordId(match.id);
        setDraftOnu(match.onu || 'Pending');
        setDraftFiber(match.fiber || 'Pending');
        setDraftTj(match.tj || 'Pending');
        setDraftAdapter(match.adapter || 'Pending');
        setDraftOnuSerial(match.onuSerialNo || '');
        setDraftCallRemarks(match.pendingCallRemarks || '');
        setDraftFollowUpDate(toHtmlDateInputValue(match.pendingFollowUpDate));
        setDraftRemarks(match.remarks || '');
      }
    }
    onClearExternalFocusProduct?.();
  }, [
    externalFocusProductId,
    records,
    canManagePendingProducts,
    onClearExternalFocusProduct,
  ]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setCallModalRecordId(null);
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, []);

  const handleSaveCallModal = (e: React.FormEvent) => {
    e.preventDefault();
    if (!modalRecord || !canManagePendingProducts) return;
    onUpdatePendingRecord(modalRecord.id, {
      onu: draftOnu,
      fiber: draftFiber,
      tj: draftTj,
      adapter: draftAdapter,
      onuSerialNo: draftOnuSerial.trim(),
      remarks: draftRemarks.trim(),
      pendingCallRemarks: draftCallRemarks.trim(),
      pendingFollowUpDate: draftFollowUpDate
        ? formatPortalDate(draftFollowUpDate)
        : '',
      isCallAttempt: true,
    });
    setCallModalRecordId(null);
  };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Pending Product
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            All monthly Product Collection entries with pending{' '}
            <span className="font-semibold text-slate-800">ONU, Fiber, TJ, or Adapter</span>. Updates saved here automatically write to that exact month&apos;s sheet.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          <span
            className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl border whitespace-nowrap ${
              canManagePendingProducts
                ? 'bg-emerald-50/90 text-emerald-800 border-emerald-200/80'
                : 'bg-rose-50/90 text-rose-800 border-rose-200/80'
            }`}
          >
            {canManagePendingProducts ? (
              <>
                <CheckCircle2 className="w-3.5 h-3.5" />
                Access Granted ({activeUser.name})
              </>
            ) : (
              <>
                <Lock className="w-3.5 h-3.5" />
                Read-Only / No Access ({activeUser.name})
              </>
            )}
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
        </div>
      </div>

      {/* Month Strip Showing Each Month's Pending Count */}
      <div className="glass-panel rounded-2xl p-3.5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Pending Items by Month Sheet ({pendingRecords.length} Total Pending)
          </p>
          <div className="flex flex-wrap items-center gap-1.5 text-[11px] font-semibold">
            <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800">
              ONU: {breakdown.onu}
            </span>
            <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800">
              Fiber: {breakdown.fiber}
            </span>
            <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800">
              TJ: {breakdown.tj}
            </span>
            <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800">
              Adapter: {breakdown.adapter}
            </span>
          </div>
        </div>

        <div
          role="tablist"
          aria-label="Filter pending products by month"
          className="flex flex-wrap items-center gap-1.5"
        >
          <button
            type="button"
            role="tab"
            aria-selected={selectedMonthFilter === 'All'}
            onClick={() => setSelectedMonthFilter('All')}
            className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
              selectedMonthFilter === 'All'
                ? 'bg-[#0071e3] text-white shadow-xs'
                : 'bg-white/80 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
            }`}
          >
            <span>All Months</span>
            <span
              className={`font-mono text-[11px] px-1.5 rounded-full ${
                selectedMonthFilter === 'All'
                  ? 'bg-white/25 text-white'
                  : 'bg-blue-50 text-[#0071e3]'
              }`}
            >
              {pendingRecords.length}
            </span>
          </button>

          {activeMonthsWithPending.map((month) => {
            const cnt = monthCounts.get(month) ?? 0;
            const monthIdx = MONTHS.indexOf(month);
            const fullName = FULL_MONTH_NAMES[monthIdx];
            const isSelected = selectedMonthFilter === month;
            return (
              <button
                key={month}
                type="button"
                role="tab"
                aria-selected={isSelected}
                onClick={() => setSelectedMonthFilter(month)}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                  isSelected
                    ? 'bg-[#0071e3] text-white shadow-xs'
                    : 'bg-white/80 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                }`}
              >
                <span>{fullName}</span>
                <span
                  className={`font-mono text-[11px] px-1.5 rounded-full ${
                    isSelected
                      ? 'bg-white/25 text-white'
                      : 'bg-amber-100 text-amber-800'
                  }`}
                >
                  {cnt}
                </span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Access Restriction Notice */}
      {!canManagePendingProducts && (
        <div className="glass-panel rounded-2xl p-4 bg-rose-50/75 border border-rose-200/80 flex items-start gap-3">
          <Lock className="w-5 h-5 text-rose-600 shrink-0 mt-0.5" />
          <div className="text-xs text-rose-900 space-y-1">
            <p className="font-bold">
              Pending Product Action Access Restricted
            </p>
            <p>
              Only authorized staff granted{' '}
              <span className="font-semibold">&ldquo;Pending Product Access (Call &amp; Update Status)&rdquo;</span>{' '}
              in Settings → User Control &amp; Permissions can place follow-up calls and update ONU, Fiber, TJ, or Adapter statuses from this page.
            </p>
          </div>
        </div>
      )}

      {/* Filters & Search */}
      <div className="glass-panel rounded-2xl p-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5">
          {(
            [
              { id: 'All', label: 'Any Pending' },
              { id: 'onu', label: 'ONU Pending' },
              { id: 'fiber', label: 'Fiber Pending' },
              { id: 'tj', label: 'TJ Pending' },
              { id: 'adapter', label: 'Adapter Pending' },
            ] as const
          ).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setEquipmentFilter(f.id)}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                equipmentFilter === f.id
                  ? 'bg-[#0071e3] text-white'
                  : 'bg-white/75 text-slate-600 hover:bg-blue-50 border border-slate-200/70'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>

        <div className="relative flex-1 max-w-md min-w-[200px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search User Name, User ID, Mobile, Month..."
            aria-label="Search pending products"
            className="glass-input w-full pl-9 pr-3 py-2 text-xs rounded-xl text-slate-800 placeholder:text-slate-400"
          />
        </div>
      </div>

      {/* Pending Product Table */}
      <div className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span className="font-medium text-slate-700 flex items-center gap-1.5">
            <Package className="w-4 h-4 text-[#0071e3]" />
            Showing {filteredRecords.length} pending product row
            {filteredRecords.length === 1 ? '' : 's'}
          </span>
          <span className="text-slate-400">
            Status edits save directly to each row&apos;s own Month Sheet
          </span>
        </div>

        {filteredRecords.length === 0 ? (
          <div className="py-12 px-6 text-center">
            <div className="h-11 w-11 rounded-full bg-emerald-50 text-emerald-600 flex items-center justify-center mx-auto mb-3">
              <CheckCircle2 className="w-5 h-5" />
            </div>
            <p className="text-sm font-semibold text-slate-700">
              No pending ONU / Fiber / TJ / Adapter items in this view
            </p>
            <p className="text-xs text-slate-500 mt-1">
              All matching Product Collection entries have resolved equipment statuses.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto portal-scroll">
            <table className="w-full text-left border-collapse min-w-[1140px]">
              <thead>
                <tr className="border-b border-slate-200/80 bg-white/60 text-[11px] font-semibold text-slate-600">
                  <th className="py-3 px-3.5 whitespace-nowrap">Month Sheet</th>
                  <th className="py-3 px-3 whitespace-nowrap">Subscriber</th>
                  <th className="py-3 px-3 whitespace-nowrap">Mobile &amp; Plan</th>
                  <th className="py-3 px-3 whitespace-nowrap">Reason &amp; Open By</th>
                  <th className="py-3 px-2.5 whitespace-nowrap">ONU</th>
                  <th className="py-3 px-2.5 whitespace-nowrap">Fiber</th>
                  <th className="py-3 px-2.5 whitespace-nowrap">TJ</th>
                  <th className="py-3 px-2.5 whitespace-nowrap">Adapter</th>
                  <th className="py-3 px-3 whitespace-nowrap">Last Call / Reminder</th>
                  <th className="py-3 px-3.5 text-right whitespace-nowrap">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/50 text-xs">
                {filteredRecords.map((rec) => {
                  const fullMonth = FULL_MONTH_NAMES[MONTHS.indexOf(rec.month)];
                  const renderStatusSelect = (
                    field: 'onu' | 'fiber' | 'tj' | 'adapter',
                    label: string
                  ) => {
                    const val = rec[field] || 'Pending';
                    const pending = isEquipmentPending(val);
                    return (
                      <select
                        aria-label={`${label} status for ${rec.userId} (${rec.month})`}
                        disabled={!canManagePendingProducts}
                        value={val}
                        onChange={(e) =>
                          onUpdatePendingRecord(rec.id, {
                            [field]: e.target.value,
                          })
                        }
                        className={`px-2 py-1 text-[11px] font-semibold rounded-lg border transition-colors cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed ${
                          pending
                            ? 'bg-amber-50 border-amber-300 text-amber-800'
                            : 'bg-emerald-50 border-emerald-200 text-emerald-800'
                        }`}
                      >
                        {categories.equipmentStatuses.map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    );
                  };

                  return (
                    <tr
                      key={rec.id}
                      className="hover:bg-blue-50/40 transition-colors align-middle"
                    >
                      <td className="py-3 px-3.5 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => onJumpToMonthSheet(rec.month)}
                          title={`Open ${fullMonth} sheet in Product Collection`}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-[11px] font-bold bg-blue-50 text-[#0071e3] border border-blue-200/80 hover:bg-blue-100 cursor-pointer"
                        >
                          <span>{rec.month}</span>
                          <span className="font-mono opacity-75">#{rec.slNo}</span>
                          <ExternalLink className="w-3 h-3 opacity-70" />
                        </button>
                      </td>

                      <td className="py-3 px-3">
                        <p className="font-semibold text-slate-900 whitespace-nowrap">
                          {rec.userName}
                        </p>
                        <p className="font-mono text-[11px] text-slate-500">
                          @{rec.userId}
                        </p>
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <p className="font-mono text-slate-800 tabular-nums">
                          {formatBangladeshMobile(rec.mobileNumber) || '—'}
                        </p>
                        <p className="text-[11px] text-slate-500">{rec.plan || '—'}</p>
                      </td>

                      <td className="py-3 px-3 whitespace-nowrap">
                        <p className="font-medium text-slate-800">
                          {rec.reasonForLeaving || '—'}
                        </p>
                        <p className="text-[11px] text-slate-500">
                          Open By: {rec.openBy || 'Unassigned'}
                        </p>
                      </td>

                      <td className="py-3 px-2.5 whitespace-nowrap">
                        {renderStatusSelect('onu', 'ONU')}
                      </td>
                      <td className="py-3 px-2.5 whitespace-nowrap">
                        {renderStatusSelect('fiber', 'Fiber')}
                      </td>
                      <td className="py-3 px-2.5 whitespace-nowrap">
                        {renderStatusSelect('tj', 'TJ')}
                      </td>
                      <td className="py-3 px-2.5 whitespace-nowrap">
                        {renderStatusSelect('adapter', 'Adapter')}
                      </td>

                      <td className="py-3 px-3">
                        {rec.pendingCallBy || rec.pendingFollowUpDate ? (
                          <div className="space-y-0.5 max-w-[200px]">
                            {rec.pendingCallBy && (
                              <p className="text-[11px] font-semibold text-slate-700 truncate">
                                Called by {rec.pendingCallBy}
                              </p>
                            )}
                            {rec.pendingLastCalledAt && (
                              <p className="text-[10px] font-mono text-slate-400">
                                {formatPortalDateTime(rec.pendingLastCalledAt)}
                              </p>
                            )}
                            {rec.pendingFollowUpDate && (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-amber-100 text-amber-800">
                                <CalendarClock className="w-3 h-3" />
                                Remind: {formatPortalDate(rec.pendingFollowUpDate)}
                              </span>
                            )}
                            {rec.pendingCallRemarks && (
                              <p className="text-[11px] text-slate-500 truncate">
                                &ldquo;{rec.pendingCallRemarks}&rdquo;
                              </p>
                            )}
                          </div>
                        ) : (
                          <span className="text-[11px] text-slate-400">Not called yet</span>
                        )}
                      </td>

                      <td className="py-3 px-3.5 text-right whitespace-nowrap">
                        <button
                          type="button"
                          disabled={!canManagePendingProducts}
                          onClick={() => openCallModal(rec)}
                          className="px-3 py-1.5 rounded-xl text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed whitespace-nowrap"
                        >
                          <PhoneCall className="w-3.5 h-3.5" />
                          Call Again
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Call Again & Update Month Sheet Modal */}
      {modalRecord && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label={`Pending Product Call for ${modalRecord.userName}`}
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <form
            onSubmit={handleSaveCallModal}
            className="glass-popover w-full max-w-xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col"
          >
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-start justify-between gap-3">
              <div>
                <div className="flex flex-wrap items-center gap-2">
                  <h2 className="font-display text-lg font-bold text-slate-900">
                    {modalRecord.userName}
                  </h2>
                  <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-blue-50 text-[#0071e3] border border-blue-200">
                    {FULL_MONTH_NAMES[MONTHS.indexOf(modalRecord.month)]} Sheet (#{modalRecord.slNo})
                  </span>
                </div>
                <p className="text-xs font-mono text-slate-500 mt-1 flex flex-wrap items-center gap-2">
                  <span>@{modalRecord.userId}</span>
                  <span>·</span>
                  <span className="inline-flex items-center gap-1 text-slate-700 font-semibold">
                    <Phone className="w-3 h-3" />
                    {formatBangladeshMobile(modalRecord.mobileNumber) || 'No Mobile'}
                  </span>
                  <span>·</span>
                  <span>{modalRecord.plan}</span>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setCallModalRecordId(null)}
                aria-label="Close modal"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-6 overflow-y-auto portal-scroll space-y-4">
              <div className="rounded-2xl bg-amber-50/75 border border-amber-200/80 p-3 text-xs text-amber-900 flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                <div>
                  Updating equipment status below writes directly to the{' '}
                  <strong>{modalRecord.month}</strong> Product Collection sheet (and syncs to your connected Google Sheet).
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                {(
                  [
                    { label: 'ONU Status', value: draftOnu, setter: setDraftOnu },
                    { label: 'Fiber Status', value: draftFiber, setter: setDraftFiber },
                    { label: 'TJ Status', value: draftTj, setter: setDraftTj },
                    { label: 'Adapter Status', value: draftAdapter, setter: setDraftAdapter },
                  ] as const
                ).map((item) => (
                  <div key={item.label}>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      {item.label}
                    </label>
                    <select
                      value={item.value}
                      onChange={(e) => item.setter(e.target.value)}
                      className="glass-input w-full px-2.5 py-2 text-xs rounded-xl text-slate-800"
                    >
                      {categories.equipmentStatuses.map((opt) => (
                        <option key={opt} value={opt}>
                          {opt}
                        </option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                    ONU Serial No.
                  </label>
                  <input
                    type="text"
                    value={draftOnuSerial}
                    onChange={(e) => setDraftOnuSerial(e.target.value)}
                    placeholder="e.g. ZTEGC901A221"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Next Call Reminder Date (Optional)
                  </label>
                  <input
                    type="date"
                    value={draftFollowUpDate}
                    onChange={(e) => setDraftFollowUpDate(e.target.value)}
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Call Again Remarks (Logged under Call By: {activeUser.name})
                </label>
                <textarea
                  rows={2}
                  value={draftCallRemarks}
                  onChange={(e) => setDraftCallRemarks(e.target.value)}
                  placeholder="Enter subscriber response, collection promise time, or pickup notes..."
                  className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                />
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Sheet Remarks ({modalRecord.month} Sheet)
                </label>
                <input
                  type="text"
                  value={draftRemarks}
                  onChange={(e) => setDraftRemarks(e.target.value)}
                  placeholder="Optional sheet remarks"
                  className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                />
              </div>
            </div>

            <div className="px-6 py-3.5 border-t border-slate-200/70 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setCallModalRecordId(null)}
                className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="submit"
                className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm inline-flex items-center gap-1.5 cursor-pointer"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                Save Call &amp; Update {modalRecord.month} Sheet
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
