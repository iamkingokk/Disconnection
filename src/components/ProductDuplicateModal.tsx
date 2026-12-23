import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CalendarClock,
  CheckCircle2,
  Layers,
  Save,
  X,
} from 'lucide-react';
import {
  DuplicateResolutionPatch,
  MonthKey,
  ProductCollectionRecord,
  SystemCategories,
} from '../types/portal';
import {
  formatPortalDate,
  getProductEquipmentSummaryStatus,
} from '../utils/portalLogic';

const FULL_MONTH_NAMES: Record<MonthKey, string> = {
  Jan: 'January',
  Feb: 'February',
  Mar: 'March',
  Apr: 'April',
  May: 'May',
  Jun: 'June',
  Jul: 'July',
  Aug: 'August',
  Sep: 'September',
  Oct: 'October',
  Nov: 'November',
  Dec: 'December',
};

export interface ProductDuplicateConflictItem {
  id: string;
  source: 'task_assign' | 'product_save' | 'product_upload';
  targetMonth: MonthKey;
  userId: string;
  userName: string;
  plan: string;
  reasonForLeaving?: string;
  assignedUserName?: string;
  sameMonthMatch: ProductCollectionRecord | null;
  otherMonthMatches: ProductCollectionRecord[];
}

interface ProductDuplicateModalProps {
  conflict: ProductDuplicateConflictItem | null;
  categories: SystemCategories;
  queueTotal: number;
  onChooseTargetMonth: (patch?: DuplicateResolutionPatch) => void;
  onChooseExistingOtherMonth: (
    existingRecord: ProductCollectionRecord,
    patch?: DuplicateResolutionPatch
  ) => void;
  onSkip: () => void;
  onCancelAll?: () => void;
}

function buildInitialPatch(
  rec: ProductCollectionRecord,
  fallbackReason?: string
): DuplicateResolutionPatch {
  return {
    onu: rec.onu || 'Pending',
    fiber: rec.fiber || 'Pending',
    tj: rec.tj || 'Pending',
    adapter: rec.adapter || 'Pending',
    reasonForLeaving:
      rec.reasonForLeaving?.trim() || fallbackReason?.trim() || '',
    lineCategory: rec.lineCategory || '',
    remarks: rec.remarks || '',
    openBy: rec.openBy || '',
  };
}

export const ProductDuplicateModal: React.FC<ProductDuplicateModalProps> = ({
  conflict,
  categories,
  queueTotal,
  onChooseTargetMonth,
  onChooseExistingOtherMonth,
  onSkip,
  onCancelAll,
}) => {
  const [draftsByRecordId, setDraftsByRecordId] = useState<
    Record<string, DuplicateResolutionPatch>
  >({});

  useEffect(() => {
    if (!conflict) {
      setDraftsByRecordId({});
      return;
    }
    const nextDrafts: Record<string, DuplicateResolutionPatch> = {};
    if (conflict.sameMonthMatch) {
      nextDrafts[conflict.sameMonthMatch.id] = buildInitialPatch(
        conflict.sameMonthMatch,
        conflict.reasonForLeaving
      );
    }
    for (const prev of conflict.otherMonthMatches) {
      nextDrafts[prev.id] = buildInitialPatch(prev, conflict.reasonForLeaving);
    }
    setDraftsByRecordId(nextDrafts);
  }, [conflict?.id]);

  if (!conflict) return null;

  const {
    targetMonth,
    userId,
    userName,
    plan,
    reasonForLeaving,
    assignedUserName,
    sameMonthMatch,
    otherMonthMatches,
  } = conflict;

  const targetFull = FULL_MONTH_NAMES[targetMonth];
  const priorMonthLabels = Array.from(
    new Set(otherMonthMatches.map((m) => FULL_MONTH_NAMES[m.month]))
  ).join(', ');
  const isSameMonthOnly =
    Boolean(sameMonthMatch) && otherMonthMatches.length === 0;

  const getDraft = (rec: ProductCollectionRecord): DuplicateResolutionPatch =>
    draftsByRecordId[rec.id] ?? buildInitialPatch(rec, reasonForLeaving);

  const updateDraftField = (
    recId: string,
    baseRec: ProductCollectionRecord,
    field: keyof DuplicateResolutionPatch,
    value: string
  ) => {
    setDraftsByRecordId((prev) => {
      const current = prev[recId] ?? buildInitialPatch(baseRec, reasonForLeaving);
      return {
        ...prev,
        [recId]: {
          ...current,
          [field]: value,
        },
      };
    });
  };

  const renderEditableSection = (
    rec: ProductCollectionRecord,
    accent: 'rose' | 'amber'
  ) => {
    const draft = getDraft(rec);
    const summary = getProductEquipmentSummaryStatus(draft);
    const statusBadgeClass =
      summary.tone === 'emerald'
        ? 'bg-emerald-100 text-emerald-800 border-emerald-200'
        : summary.tone === 'blue'
        ? 'bg-blue-100 text-[#0071e3] border-blue-200'
        : 'bg-amber-100 text-amber-900 border-amber-200';

    const equipmentOptions = Array.from(
      new Set([
        ...categories.equipmentStatuses,
        draft.onu,
        draft.fiber,
        draft.tj,
        draft.adapter,
      ])
    ).filter(Boolean);

    const reasonOptions = Array.from(
      new Set([...categories.reasonsForLeaving, draft.reasonForLeaving])
    ).filter(Boolean);

    const lineOptions = Array.from(
      new Set([...categories.lineCategories, draft.lineCategory])
    ).filter(Boolean);

    const borderHighlight =
      accent === 'rose' ? 'border-rose-200/80' : 'border-amber-200/80';

    return (
      <div
        className={`mt-2.5 pt-2.5 border-t ${borderHighlight} space-y-2.5 bg-white/80 rounded-xl p-3`}
      >
        <div className="flex flex-wrap items-center justify-between gap-2">
          <p className="text-[11px] font-bold uppercase tracking-wider text-slate-600">
            Update Directly on {FULL_MONTH_NAMES[rec.month]} ({rec.month}) Sheet
          </p>
          <span
            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold border ${statusBadgeClass}`}
          >
            Status: {summary.label} ({summary.collectedCount}/4)
          </span>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
          {(
            [
              { key: 'onu', label: 'ONU' },
              { key: 'fiber', label: 'Fiber' },
              { key: 'tj', label: 'TJ' },
              { key: 'adapter', label: 'Adapter' },
            ] as const
          ).map(({ key, label }) => (
            <div key={key}>
              <label className="block text-[10px] font-semibold text-slate-600 mb-1">
                {label}
              </label>
              <select
                aria-label={`${label} status for ${rec.month} sheet`}
                value={draft[key]}
                onChange={(e) =>
                  updateDraftField(rec.id, rec, key, e.target.value)
                }
                className="glass-input w-full px-2.5 py-1.5 text-xs rounded-lg text-slate-800 bg-white"
              >
                {equipmentOptions.map((opt) => (
                  <option key={opt} value={opt}>
                    {opt}
                  </option>
                ))}
              </select>
            </div>
          ))}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
          <div>
            <label className="block text-[10px] font-semibold text-slate-600 mb-1">
              Status / Reason for Leaving
            </label>
            <select
              aria-label={`Reason for leaving for ${rec.month} sheet`}
              value={draft.reasonForLeaving}
              onChange={(e) =>
                updateDraftField(
                  rec.id,
                  rec,
                  'reasonForLeaving',
                  e.target.value
                )
              }
              className="glass-input w-full px-2.5 py-1.5 text-xs rounded-lg text-slate-800 bg-white"
            >
              <option value="">Select Reason...</option>
              {reasonOptions.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[10px] font-semibold text-slate-600 mb-1">
              Line Category
            </label>
            <select
              aria-label={`Line category for ${rec.month} sheet`}
              value={draft.lineCategory}
              onChange={(e) =>
                updateDraftField(rec.id, rec, 'lineCategory', e.target.value)
              }
              className="glass-input w-full px-2.5 py-1.5 text-xs rounded-lg text-slate-800 bg-white"
            >
              <option value="">Select Line...</option>
              {lineOptions.map((l) => (
                <option key={l} value={l}>
                  {l}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[10px] font-semibold text-slate-600 mb-1">
              Remarks
            </label>
            <input
              type="text"
              aria-label={`Remarks for ${rec.month} sheet`}
              value={draft.remarks}
              onChange={(e) =>
                updateDraftField(rec.id, rec, 'remarks', e.target.value)
              }
              placeholder="Collection / status remarks..."
              className="glass-input w-full px-2.5 py-1.5 text-xs rounded-lg text-slate-800 bg-white"
            />
          </div>
        </div>
      </div>
    );
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Duplicate Username Detected in Product Collection"
      className="fixed inset-0 z-[70] bg-slate-900/45 backdrop-blur-sm flex items-center justify-center p-4"
    >
      <div className="glass-popover w-full max-w-3xl max-h-[92vh] rounded-3xl overflow-hidden flex flex-col border border-white/80 shadow-2xl">
        {/* Header */}
        <div className="px-6 py-4 border-b border-slate-200/70 flex items-start justify-between gap-3 bg-gradient-to-r from-amber-50/90 via-white/90 to-rose-50/75">
          <div className="flex items-start gap-3 min-w-0">
            <div
              className={`h-10 w-10 rounded-2xl flex items-center justify-center shrink-0 ${
                sameMonthMatch
                  ? 'bg-rose-100 text-rose-600'
                  : 'bg-amber-100 text-amber-700'
              }`}
            >
              <AlertTriangle className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="font-display text-base sm:text-lg font-bold text-slate-900">
                  {sameMonthMatch
                    ? `Warning: Duplicate in ${targetFull} (${targetMonth}) Sheet`
                    : `Warning: Duplicate Found in ${priorMonthLabels} Sheet`}
                </h2>
                {queueTotal > 1 && (
                  <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-blue-100 text-[#0071e3] font-mono">
                    {queueTotal} conflicts in queue
                  </span>
                )}
              </div>
              <p className="text-xs text-slate-700 mt-0.5">
                {sameMonthMatch && otherMonthMatches.length === 0 ? (
                  <>
                    User <span className="font-mono font-semibold text-slate-900">@{userId}</span>{' '}
                    ({userName}) already exists in <span className="font-semibold text-rose-700">{targetFull}</span>. Update ONU, Fiber, TJ, Adapter &amp; Status directly on this {targetFull} row below.
                  </>
                ) : sameMonthMatch ? (
                  <>
                    User <span className="font-mono font-semibold text-slate-900">@{userId}</span>{' '}
                    already exists in <span className="font-semibold">{targetFull}</span> and also in{' '}
                    <span className="font-semibold text-amber-800">{priorMonthLabels}</span>. Update equipment &amp; status directly on the target sheet below.
                  </>
                ) : (
                  <>
                    User <span className="font-mono font-semibold text-slate-900">@{userId}</span>{' '}
                    ({userName}) already exists in <span className="font-semibold text-amber-800">{priorMonthLabels} Sheet</span>! You can update ONU, Fiber, TJ, Adapter &amp; Status directly on the <span className="font-semibold text-amber-900">{priorMonthLabels}</span> sheet below instead of creating a duplicate in {targetFull}.
                  </>
                )}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onSkip}
            aria-label="Close duplicate conflict popup"
            className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-6 overflow-y-auto portal-scroll space-y-4">
          {/* Persistent Warning Strip */}
          <div
            role="alert"
            className="rounded-2xl bg-amber-50/90 border border-amber-300/80 px-4 py-3 flex items-start gap-2.5 text-xs text-amber-950"
          >
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
            <div className="leading-relaxed">
              <span className="font-bold">Duplicate Alert:</span> Updating an existing sheet record saves{' '}
              <span className="font-semibold">ONU, Fiber, TJ, Adapter &amp; Status</span> directly onto that sheet (e.g.,{' '}
              <span className="font-semibold">
                {otherMonthMatches[0]
                  ? `${FULL_MONTH_NAMES[otherMonthMatches[0].month]} (${otherMonthMatches[0].month})`
                  : `${targetFull} (${targetMonth})`}
              </span>
              ) and clears the Task without adding a duplicate row.
            </div>
          </div>

          {/* Incoming Request Summary */}
          <div className="rounded-2xl bg-blue-50/60 border border-blue-200/75 p-4 text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
              <span className="font-bold uppercase tracking-wider text-[10px] text-[#0071e3] flex items-center gap-1.5">
                <CalendarClock className="w-3.5 h-3.5" />
                Incoming Request · Running Sheet: {targetFull} ({targetMonth})
              </span>
              {assignedUserName && (
                <span className="px-2 py-0.5 rounded-full bg-white text-slate-700 border border-blue-100 font-medium text-[11px]">
                  Assign / Open By: {assignedUserName}
                </span>
              )}
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-slate-700">
              <div>
                <span className="text-slate-500 block text-[10px]">User Name</span>
                <span className="font-semibold text-slate-900">{userName}</span>
              </div>
              <div>
                <span className="text-slate-500 block text-[10px]">Username (User ID)</span>
                <span className="font-mono font-semibold text-slate-900">@{userId}</span>
              </div>
              <div>
                <span className="text-slate-500 block text-[10px]">Plan</span>
                <span className="font-medium text-slate-900">{plan || 'Unspecified'}</span>
              </div>
              <div>
                <span className="text-slate-500 block text-[10px]">Chosen Reason</span>
                <span className="font-medium text-slate-900">
                  {reasonForLeaving || 'Not selected'}
                </span>
              </div>
            </div>
          </div>

          {/* Same-Month Existing Match (with inline editable ONU, Fiber, TJ, Adapter, Status) */}
          {sameMonthMatch && (
            <div className="rounded-2xl bg-rose-50/75 border border-rose-200/80 p-4 space-y-2.5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="inline-flex items-center gap-1.5 font-bold text-rose-800">
                  <Layers className="w-3.5 h-3.5" />
                  Existing {targetFull} ({sameMonthMatch.month}) Sheet · S/L #{sameMonthMatch.slNo}
                </span>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-rose-100 text-rose-800">
                  Duplicate Blocked · Edit Below
                </span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-[11px] text-slate-700">
                <div>
                  <span className="text-slate-500 block">Name / Plan</span>
                  <span className="font-medium">
                    {sameMonthMatch.userName} · {sameMonthMatch.plan || '—'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Mobile</span>
                  <span className="font-mono font-medium">
                    {sameMonthMatch.mobileNumber || '—'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">End Date</span>
                  <span className="font-medium">
                    {formatPortalDate(sameMonthMatch.endDate) || '—'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block">Open By</span>
                  <span className="font-medium">{sameMonthMatch.openBy || '—'}</span>
                </div>
              </div>

              {renderEditableSection(sameMonthMatch, 'rose')}
            </div>
          )}

          {/* Previous / Other Month Matches (with inline editable ONU, Fiber, TJ, Adapter, Status) */}
          {otherMonthMatches.length > 0 && (
            <div className="space-y-3">
              <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Existing Sheet Record{otherMonthMatches.length > 1 ? 's' : ''} Found — Edit &amp; Update Directly
              </p>
              {otherMonthMatches.map((prev) => (
                <div
                  key={prev.id}
                  className="rounded-2xl bg-amber-50/75 border border-amber-200/80 p-4 space-y-2.5 text-xs"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-1.5 font-bold text-amber-900">
                      <CheckCircle2 className="w-4 h-4 text-amber-600" />
                      {FULL_MONTH_NAMES[prev.month]} ({prev.month}) Sheet · S/L #{prev.slNo}
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        onChooseExistingOtherMonth(prev, getDraft(prev))
                      }
                      className="px-3.5 py-1.5 text-xs font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-xl shadow-xs transition-colors inline-flex items-center gap-1.5 cursor-pointer"
                    >
                      <Save className="w-3.5 h-3.5" />
                      Save &amp; Update in {FULL_MONTH_NAMES[prev.month]} ({prev.month})
                    </button>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-[11px] text-slate-700">
                    <div>
                      <span className="text-slate-500 block">Name / Plan</span>
                      <span className="font-medium">
                        {prev.userName} · {prev.plan}
                      </span>
                    </div>
                    <div>
                      <span className="text-slate-500 block">Mobile</span>
                      <span className="font-mono font-medium">
                        {prev.mobileNumber || '—'}
                      </span>
                    </div>
                    <div>
                      <span className="text-slate-500 block">End Date</span>
                      <span className="font-medium">
                        {formatPortalDate(prev.endDate) || '—'}
                      </span>
                    </div>
                    <div>
                      <span className="text-slate-500 block">Open By</span>
                      <span className="font-medium">{prev.openBy || '—'}</span>
                    </div>
                  </div>

                  {renderEditableSection(prev, 'amber')}
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div className="px-6 py-4 border-t border-slate-200/70 bg-white/70 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onSkip}
              className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl transition-colors cursor-pointer"
            >
              {queueTotal > 1 ? 'Skip This Row' : 'Cancel'}
            </button>
            {queueTotal > 1 && onCancelAll && (
              <button
                type="button"
                onClick={onCancelAll}
                className="px-3 py-2 text-xs font-semibold text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded-xl transition-colors cursor-pointer"
              >
                Skip All Remaining ({queueTotal})
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {otherMonthMatches.length === 1 && !isSameMonthOnly && (
              <button
                type="button"
                onClick={() =>
                  onChooseExistingOtherMonth(
                    otherMonthMatches[0],
                    getDraft(otherMonthMatches[0])
                  )
                }
                className="px-4 py-2 text-xs font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-xl shadow-sm transition-colors inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Save className="w-3.5 h-3.5" />
                Update {FULL_MONTH_NAMES[otherMonthMatches[0].month]} (
                {otherMonthMatches[0].month}) Sheet
              </button>
            )}
            <button
              type="button"
              onClick={() =>
                onChooseTargetMonth(
                  sameMonthMatch ? getDraft(sameMonthMatch) : undefined
                )
              }
              className={`px-5 py-2 text-xs font-semibold rounded-xl transition-colors cursor-pointer ${
                otherMonthMatches.length > 0 && !sameMonthMatch
                  ? 'text-[#0071e3] bg-blue-50 hover:bg-blue-100 border border-blue-200'
                  : 'text-white bg-[#0071e3] hover:bg-[#0062c4] shadow-sm'
              }`}
            >
              {sameMonthMatch
                ? `Save & Update Existing ${targetMonth} Entry`
                : `Add Separate Row in ${targetFull} (${targetMonth})`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
