import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  BellRing,
  CalendarClock,
  CheckCircle2,
  Package,
  Phone,
  PhoneCall,
  RotateCcw,
  Search,
  Send,
  User,
} from 'lucide-react';
import {
  OfficeSequenceRule,
  PhoneCallRecord,
  ProductCollectionRecord,
  RoleDefinition,
  UserAccount,
} from '../types/portal';
import {
  CallReminderType,
  computeAllCallRemindersForUser,
  formatBangladeshMobile,
  hasPermission,
} from '../utils/portalLogic';
import { WebPushPermissionState } from '../utils/webPush';

interface CallRemindersViewProps {
  phoneCalls: PhoneCallRecord[];
  products: ProductCollectionRecord[];
  activeUser: UserAccount;
  roles: RoleDefinition[];
  officeRules: OfficeSequenceRule[];
  webPushEnabled: boolean;
  webPushPermission: WebPushPermissionState;
  onEnableWebPush: () => Promise<void>;
  onToggleWebPush: (enabled: boolean) => void;
  onTestReminderWebPush: () => void;
  onCallSubscriberNow: (callRecord: PhoneCallRecord) => void;
  onCompleteTurnOffReconnect: (productId: string) => void;
  onJumpToReconnectRecord: (product: ProductCollectionRecord) => void;
  onCallPendingProduct: (product: ProductCollectionRecord) => void;
}

const TYPE_META: Record<
  CallReminderType,
  { label: string; badgeClass: string; cardBorder: string }
> = {
  follow_up: {
    label: 'Follow Up Call',
    badgeClass: 'bg-rose-100 text-rose-800',
    cardBorder: 'border-rose-200/80',
  },
  no_response: {
    label: 'No Response (Call Again)',
    badgeClass: 'bg-amber-100 text-amber-800',
    cardBorder: 'border-amber-200/80',
  },
  turn_off: {
    label: 'Turn Off Reconnect',
    badgeClass: 'bg-blue-100 text-[#0071e3]',
    cardBorder: 'border-blue-200/80',
  },
  pending_product: {
    label: 'Pending Product Call',
    badgeClass: 'bg-violet-100 text-violet-800',
    cardBorder: 'border-violet-200/80',
  },
};

export const CallRemindersView: React.FC<CallRemindersViewProps> = ({
  phoneCalls,
  products,
  activeUser,
  roles,
  officeRules,
  webPushEnabled,
  webPushPermission,
  onEnableWebPush,
  onToggleWebPush,
  onTestReminderWebPush,
  onCallSubscriberNow,
  onCompleteTurnOffReconnect,
  onJumpToReconnectRecord,
  onCallPendingProduct,
}) => {
  const [typeFilter, setTypeFilter] = useState<'all' | CallReminderType>('all');
  const [dueFilter, setDueFilter] = useState<'all' | 'due' | 'upcoming'>('all');
  const [callerFilter, setCallerFilter] = useState<string>('All');
  const [search, setSearch] = useState('');

  const isAdmin = hasPermission(activeUser, roles, 'manage_roles');

  const allReminders = useMemo(
    () =>
      computeAllCallRemindersForUser(
        phoneCalls,
        products,
        activeUser,
        roles,
        officeRules
      ),
    [phoneCalls, products, activeUser, roles, officeRules]
  );

  const callerOwners = useMemo(() => {
    const map = new Map<string, { label: string; count: number }>();
    for (const item of allReminders) {
      const label = item.callBy.trim() || 'Unassigned';
      const key = label.toLowerCase();
      const existing = map.get(key);
      if (existing) existing.count += 1;
      else map.set(key, { label, count: 1 });
    }
    return Array.from(map.entries())
      .map(([key, val]) => ({ key, ...val }))
      .sort((a, b) => b.count - a.count || a.label.localeCompare(b.label));
  }, [allReminders]);

  const counts = useMemo(() => {
    return {
      total: allReminders.length,
      due: allReminders.filter((r) => r.isDue).length,
      upcoming: allReminders.filter((r) => !r.isDue).length,
      follow_up: allReminders.filter((r) => r.type === 'follow_up').length,
      no_response: allReminders.filter((r) => r.type === 'no_response').length,
      turn_off: allReminders.filter((r) => r.type === 'turn_off').length,
      pending_product: allReminders.filter((r) => r.type === 'pending_product')
        .length,
    };
  }, [allReminders]);

  const filteredReminders = useMemo(() => {
    const q = search.trim().toLowerCase();
    return allReminders
      .filter((r) => (typeFilter === 'all' ? true : r.type === typeFilter))
      .filter((r) =>
        dueFilter === 'all'
          ? true
          : dueFilter === 'due'
          ? r.isDue
          : !r.isDue
      )
      .filter((r) =>
        callerFilter === 'All'
          ? true
          : (r.callBy.trim() || 'Unassigned').toLowerCase() === callerFilter
      )
      .filter((r) => {
        if (!q) return true;
        return (
          r.customerName.toLowerCase().includes(q) ||
          r.username.toLowerCase().includes(q) ||
          r.mobile.toLowerCase().includes(q) ||
          r.callBy.toLowerCase().includes(q) ||
          r.reasonOrDetail.toLowerCase().includes(q)
        );
      });
  }, [allReminders, typeFilter, dueFilter, callerFilter, search]);

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Call Reminders
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Personal callback &amp; scheduled reminder queue — Follow-Up calls, No Response call-agains, Turn Off reconnect dates, and Pending Product callbacks tagged by{' '}
            <span className="font-semibold text-slate-800">Call By</span>.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          <span className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl bg-blue-50/90 text-[#0071e3] border border-blue-200/80 whitespace-nowrap">
            <User className="w-3.5 h-3.5" />
            {isAdmin
              ? `All Callers Overview (${activeUser.name})`
              : `My Reminders (${activeUser.name})`}
          </span>
          <span className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl bg-amber-50/90 text-amber-800 border border-amber-200/80 whitespace-nowrap font-mono">
            {counts.due} Due Now · {counts.upcoming} Upcoming
          </span>
        </div>
      </div>

      {/* Web-Based Push Notification Bar (Exclusively for Reminders) */}
      <section className="glass-panel rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-gradient-to-r from-blue-50/80 via-white/85 to-amber-50/60">
        <div className="flex items-start gap-3 min-w-0">
          <span className="h-9 w-9 rounded-xl bg-[#0071e3] text-white flex items-center justify-center shrink-0 shadow-xs">
            <BellRing className="w-4 h-4" />
          </span>
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-xs font-bold text-slate-900">
                Web-Based Push Notifications (Call Reminders Only)
              </h2>
              <span
                className={`text-[10px] font-semibold px-2 py-0.5 rounded-full ${
                  webPushPermission === 'granted' && webPushEnabled
                    ? 'bg-emerald-100 text-emerald-800'
                    : webPushPermission === 'denied'
                    ? 'bg-rose-100 text-rose-800'
                    : 'bg-amber-100 text-amber-800'
                }`}
              >
                {webPushPermission === 'granted'
                  ? webPushEnabled
                    ? 'Browser Push Active'
                    : 'Paused'
                  : webPushPermission === 'denied'
                  ? 'Blocked in Browser'
                  : webPushPermission === 'unsupported'
                  ? 'Unsupported'
                  : 'Permission Needed'}
              </span>
            </div>
            <p className="text-[11px] text-slate-600 mt-0.5">
              Browser push alerts fire automatically when Follow-Up Calls, No Response recalls, Turn Off reconnect dates, or Pending Product reminders become due.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {webPushPermission !== 'granted' ? (
            <button
              type="button"
              disabled={webPushPermission === 'unsupported'}
              onClick={() => void onEnableWebPush()}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer disabled:opacity-50 whitespace-nowrap"
            >
              Enable Web Push
            </button>
          ) : (
            <button
              type="button"
              onClick={() => onToggleWebPush(!webPushEnabled)}
              className={`px-3 py-2 text-xs font-semibold rounded-xl border cursor-pointer whitespace-nowrap ${
                webPushEnabled
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200 hover:bg-emerald-100'
                  : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
              }`}
            >
              Push: {webPushEnabled ? 'ON' : 'OFF'}
            </button>
          )}
          <button
            type="button"
            onClick={onTestReminderWebPush}
            className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white/90 hover:bg-white border border-blue-200/80 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
          >
            <Send className="w-3.5 h-3.5 text-[#0071e3]" />
            Test Reminder Push
          </button>
        </div>
      </section>

      {/* Admin Caller Filter Bar */}
      {isAdmin && callerOwners.length > 0 && (
        <div className="glass-panel rounded-2xl p-3 flex flex-wrap items-center justify-between gap-2">
          <div
            role="tablist"
            aria-label="Filter reminders by caller"
            className="flex flex-wrap items-center gap-1.5"
          >
            <button
              type="button"
              role="tab"
              aria-selected={callerFilter === 'All'}
              onClick={() => setCallerFilter('All')}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
                callerFilter === 'All'
                  ? 'bg-[#0071e3] text-white shadow-xs'
                  : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
              }`}
            >
              All Callers ({allReminders.length})
            </button>
            {callerOwners.map((owner) => (
              <button
                key={owner.key}
                type="button"
                role="tab"
                aria-selected={callerFilter === owner.key}
                onClick={() => setCallerFilter(owner.key)}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                  callerFilter === owner.key
                    ? 'bg-[#0071e3] text-white shadow-xs'
                    : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                }`}
              >
                <span>{owner.label}</span>
                <span
                  className={`font-mono text-[11px] px-1.5 rounded-full ${
                    callerFilter === owner.key
                      ? 'bg-white/25 text-white'
                      : 'bg-blue-50 text-[#0071e3]'
                  }`}
                >
                  {owner.count}
                </span>
              </button>
            ))}
          </div>
          <span className="text-[11px] text-slate-500">
            Non-admin agents automatically see only reminders from their own calls
          </span>
        </div>
      )}

      {/* Type + Schedule Filter & Search */}
      <div className="glass-panel rounded-2xl p-3.5 space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-1.5">
            {(
              [
                { id: 'all', label: `All (${counts.total})` },
                { id: 'follow_up', label: `Follow Up (${counts.follow_up})` },
                { id: 'no_response', label: `No Response (${counts.no_response})` },
                { id: 'turn_off', label: `Turn Off (${counts.turn_off})` },
                {
                  id: 'pending_product',
                  label: `Pending Product (${counts.pending_product})`,
                },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setTypeFilter(tab.id)}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                  typeFilter === tab.id
                    ? 'bg-[#0071e3] text-white'
                    : 'bg-white/80 text-slate-600 hover:bg-blue-50 border border-slate-200/70'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex p-0.5 rounded-xl bg-slate-100/90 border border-slate-200/70 text-[11px] font-semibold">
              {(
                [
                  { id: 'all', label: 'All' },
                  { id: 'due', label: `Due (${counts.due})` },
                  { id: 'upcoming', label: `Upcoming (${counts.upcoming})` },
                ] as const
              ).map((d) => (
                <button
                  key={d.id}
                  type="button"
                  onClick={() => setDueFilter(d.id)}
                  className={`px-2.5 py-1 rounded-lg cursor-pointer transition-colors ${
                    dueFilter === d.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {d.label}
                </button>
              ))}
            </div>

            <div className="relative min-w-[210px]">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search customer, caller, mobile..."
                aria-label="Search call reminders"
                className="glass-input w-full pl-9 pr-3 py-1.5 text-xs rounded-xl"
              />
            </div>
          </div>
        </div>
      </div>

      {/* Reminders List */}
      {filteredReminders.length === 0 ? (
        <div className="glass-panel rounded-2xl py-14 px-6 text-center">
          <div className="h-11 w-11 rounded-full bg-emerald-50 text-emerald-600 flex items-center justify-center mx-auto mb-3">
            <CheckCircle2 className="w-5 h-5" />
          </div>
          <p className="text-sm font-semibold text-slate-700">
            No call reminders in this filter
          </p>
          <p className="text-xs text-slate-500 mt-1 max-w-md mx-auto">
            Follow-Up Call dates, No Response recalls, Turn Off reconnect dates from Task List, and Pending Product callback reminders appear here automatically.
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
          {filteredReminders.map((item) => {
            const meta = TYPE_META[item.type];
            return (
              <article
                key={item.id}
                className={`glass-panel rounded-2xl p-4 border ${meta.cardBorder} flex flex-col justify-between gap-3`}
              >
                <div className="space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span
                        className={`px-2.5 py-0.5 rounded-full text-[11px] font-semibold ${meta.badgeClass}`}
                      >
                        {meta.label}
                      </span>
                      <span
                        className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                          item.isDue
                            ? 'bg-rose-600 text-white'
                            : 'bg-slate-100 text-slate-600'
                        }`}
                      >
                        {item.isDue ? 'Due Now' : 'Upcoming'}
                      </span>
                      {item.productMonth && (
                        <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-blue-50 text-[#0071e3]">
                          {item.productMonth} Sheet
                        </span>
                      )}
                    </div>

                    <span className="text-[11px] font-mono text-slate-500 inline-flex items-center gap-1">
                      <CalendarClock className="w-3.5 h-3.5 text-slate-400" />
                      {item.scheduledDate || 'Scheduled'}
                    </span>
                  </div>

                  <div>
                    <div className="flex flex-wrap items-baseline justify-between gap-2">
                      <h3 className="font-display text-sm font-bold text-slate-900">
                        {item.customerName}
                      </h3>
                      <span className="font-mono text-[11px] text-slate-500">
                        @{item.username}
                      </span>
                    </div>
                    <div className="mt-1 flex flex-wrap items-center gap-3 text-xs text-slate-600">
                      <span className="inline-flex items-center gap-1 font-mono font-semibold text-slate-800">
                        <Phone className="w-3 h-3 text-[#0071e3]" />
                        {formatBangladeshMobile(item.mobile) || 'No Mobile'}
                      </span>
                      <span>·</span>
                      <span>{item.plan || 'Unspecified Plan'}</span>
                    </div>
                  </div>

                  <div className="rounded-xl bg-white/75 border border-slate-200/70 px-3 py-2 text-xs text-slate-700">
                    {item.reasonOrDetail}
                  </div>
                </div>

                <div className="pt-2 border-t border-slate-200/60 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-600">
                    {item.type === 'no_response' ? (
                      <AlertCircle className="w-3.5 h-3.5 text-amber-600" />
                    ) : item.type === 'pending_product' ? (
                      <Package className="w-3.5 h-3.5 text-violet-600" />
                    ) : (
                      <User className="w-3.5 h-3.5 text-[#0071e3]" />
                    )}
                    Call By: <strong className="text-slate-900">{item.callBy}</strong>
                  </span>

                  <div className="flex items-center gap-1.5">
                    {item.type === 'follow_up' && item.phoneCallRecord && (
                      <button
                        type="button"
                        onClick={() => onCallSubscriberNow(item.phoneCallRecord!)}
                        className="px-3 py-1.5 rounded-xl text-[11px] font-semibold text-white bg-rose-600 hover:bg-rose-700 inline-flex items-center gap-1 cursor-pointer"
                      >
                        <PhoneCall className="w-3.5 h-3.5" />
                        Call Now
                      </button>
                    )}

                    {item.type === 'no_response' && item.phoneCallRecord && (
                      <button
                        type="button"
                        onClick={() => onCallSubscriberNow(item.phoneCallRecord!)}
                        className="px-3 py-1.5 rounded-xl text-[11px] font-semibold text-white bg-amber-600 hover:bg-amber-700 inline-flex items-center gap-1 cursor-pointer"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        Call Again
                      </button>
                    )}

                    {item.type === 'turn_off' && item.productRecord && (
                      <>
                        <button
                          type="button"
                          onClick={() => onJumpToReconnectRecord(item.productRecord!)}
                          className="px-2.5 py-1.5 rounded-xl text-[11px] font-semibold text-slate-700 bg-white border border-blue-200 hover:bg-blue-50 cursor-pointer"
                        >
                          Open Row
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            onCompleteTurnOffReconnect(item.productRecord!.id)
                          }
                          className="px-3 py-1.5 rounded-xl text-[11px] font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] inline-flex items-center gap-1 cursor-pointer"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          Mark Called
                        </button>
                      </>
                    )}

                    {item.type === 'pending_product' && item.productRecord && (
                      <button
                        type="button"
                        onClick={() => onCallPendingProduct(item.productRecord!)}
                        className="px-3 py-1.5 rounded-xl text-[11px] font-semibold text-white bg-violet-600 hover:bg-violet-700 inline-flex items-center gap-1 cursor-pointer"
                      >
                        <PhoneCall className="w-3.5 h-3.5" />
                        Call Again
                      </button>
                    )}
                  </div>
                </div>
              </article>
            );
          })}
        </div>
      )}
    </div>
  );
};
