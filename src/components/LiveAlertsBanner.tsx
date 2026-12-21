import React, { useState } from 'react';
import {
  AlertCircle,
  BellRing,
  CalendarClock,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  PhoneCall,
  RotateCcw,
} from 'lucide-react';
import {
  OfficeSequenceRule,
  PhoneCallRecord,
  ProductCollectionRecord,
} from '../types/portal';
import { ActivePortalAlerts, resolveOfficeByCustId } from '../utils/portalLogic';

interface LiveAlertsBannerProps {
  alerts: ActivePortalAlerts;
  officeRules: OfficeSequenceRule[];
  onCallSubscriberNow: (callRecord: PhoneCallRecord) => void;
  onCompleteTurnOffReconnect: (productId: string) => void;
  onJumpToReconnectRecord: (product: ProductCollectionRecord) => void;
}

export const LiveAlertsBanner: React.FC<LiveAlertsBannerProps> = ({
  alerts,
  officeRules,
  onCallSubscriberNow,
  onCompleteTurnOffReconnect,
  onJumpToReconnectRecord,
}) => {
  const [expanded, setExpanded] = useState(true);

  if (alerts.totalCount === 0) return null;

  return (
    <section
      aria-label="Active persistent call and reconnection reminders"
      className="mb-5 glass-panel rounded-2xl border border-amber-300/80 bg-gradient-to-r from-amber-50/90 via-white/90 to-rose-50/70 overflow-hidden shadow-sm"
    >
      {/* Persistent Header Strip */}
      <div className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 border-b border-amber-200/70">
        <div className="flex flex-wrap items-center gap-2 text-xs">
          <span className="h-6 w-6 rounded-lg bg-amber-500 text-white flex items-center justify-center shrink-0">
            <BellRing className="w-3.5 h-3.5" />
          </span>
          <span className="font-bold text-slate-900">
            Active Call Reminders ({alerts.totalCount})
          </span>
          {alerts.dueFollowUps.length > 0 && (
            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-100 text-rose-800">
              {alerts.dueFollowUps.length} Follow-Up Due
            </span>
          )}
          {alerts.noResponseRecalls.length > 0 && (
            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-100 text-amber-800">
              {alerts.noResponseRecalls.length} Call Again (No Response)
            </span>
          )}
          {alerts.turnOffReconnects.length > 0 && (
            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-blue-100 text-[#0071e3]">
              {alerts.turnOffReconnects.length} Turn Off Reconnect
            </span>
          )}
        </div>

        <button
          type="button"
          onClick={() => setExpanded((prev) => !prev)}
          className="px-2.5 py-1 rounded-lg text-[11px] font-semibold text-slate-600 hover:bg-white/80 inline-flex items-center gap-1 cursor-pointer"
        >
          {expanded ? (
            <>
              Compact <ChevronUp className="w-3.5 h-3.5" />
            </>
          ) : (
            <>
              Show All ({alerts.totalCount}) <ChevronDown className="w-3.5 h-3.5" />
            </>
          )}
        </button>
      </div>

      {expanded && (
        <div className="divide-y divide-amber-200/50 max-h-[240px] overflow-y-auto portal-scroll">
          {/* 1. Due Follow-Up Calls (Office-wide persistent alert until called) */}
          {alerts.dueFollowUps.map((call) => {
            const office = resolveOfficeByCustId(call.custId, officeRules);
            return (
              <div
                key={`fu-${call.id}`}
                className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2.5 text-xs bg-rose-50/45"
              >
                <div className="flex items-start sm:items-center gap-2.5 min-w-0">
                  <CalendarClock className="w-4 h-4 text-rose-600 shrink-0 mt-0.5 sm:mt-0" />
                  <div className="min-w-0">
                    <p className="font-semibold text-slate-900">
                      Follow-Up Call Due ({call.followUpDate}):{' '}
                      <span className="text-rose-700">{call.name}</span>{' '}
                      <span className="font-mono text-[11px] text-slate-500">
                        (@{call.username} · {call.mobile})
                      </span>
                    </p>
                    <p className="text-[11px] text-slate-600">
                      {office ? `${office.officeName} Team Alert` : 'Office Team Alert'} ·
                      Logged by <strong>{call.callBy}</strong> · Stays active until called again
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => onCallSubscriberNow(call)}
                  className="px-3 py-1.5 rounded-lg text-xs font-semibold text-white bg-rose-600 hover:bg-rose-700 inline-flex items-center gap-1.5 shrink-0 cursor-pointer whitespace-nowrap"
                >
                  <PhoneCall className="w-3.5 h-3.5" />
                  Call Now
                </button>
              </div>
            );
          })}

          {/* 2. No Response -> Call Again (Targeted to calling employee) */}
          {alerts.noResponseRecalls.map((call) => {
            const office = resolveOfficeByCustId(call.custId, officeRules);
            return (
              <div
                key={`nr-${call.id}`}
                className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2.5 text-xs bg-amber-50/40"
              >
                <div className="flex items-start sm:items-center gap-2.5 min-w-0">
                  <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5 sm:mt-0" />
                  <div className="min-w-0">
                    <p className="font-semibold text-slate-900">
                      Call Again (No Response):{' '}
                      <span className="text-amber-800">{call.name}</span>{' '}
                      <span className="font-mono text-[11px] text-slate-500">
                        (@{call.username} · {call.mobile})
                      </span>
                    </p>
                    <p className="text-[11px] text-slate-600">
                      Assigned caller: <strong>{call.callBy}</strong>
                      {office ? ` · ${office.officeName}` : ''} · Last remark: &ldquo;
                      {call.secondCallRemarks || call.firstCallRemarks || 'No pickup'}&rdquo;
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => onCallSubscriberNow(call)}
                  className="px-3 py-1.5 rounded-lg text-xs font-semibold text-white bg-amber-600 hover:bg-amber-700 inline-flex items-center gap-1.5 shrink-0 cursor-pointer whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Call Again
                </button>
              </div>
            );
          })}

          {/* 3. Turn Off Reconnection Call Reminders */}
          {alerts.turnOffReconnects.map((prod) => (
            <div
              key={`to-${prod.id}`}
              className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2.5 text-xs bg-blue-50/45"
            >
              <div className="flex items-start sm:items-center gap-2.5 min-w-0">
                <CalendarClock className="w-4 h-4 text-[#0071e3] shrink-0 mt-0.5 sm:mt-0" />
                <div className="min-w-0">
                  <p className="font-semibold text-slate-900">
                    Turn Off Reconnection Call ({prod.reconnectMonth}
                    {prod.reconnectCallDate ? ` · ${prod.reconnectCallDate}` : ''}):{' '}
                    <span className="text-[#0071e3]">{prod.userName}</span>{' '}
                    <span className="font-mono text-[11px] text-slate-500">
                      ({prod.userId} · {prod.mobileNumber})
                    </span>
                  </p>
                  <p className="text-[11px] text-slate-600">
                    {prod.officeName || 'Branch'} · Plan: <strong>{prod.plan}</strong> ·
                    Call customer to reactivate connection this month
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={() => onJumpToReconnectRecord(prod)}
                  className="px-2.5 py-1.5 rounded-lg text-xs font-semibold text-slate-700 bg-white/90 hover:bg-white border border-blue-200/80 cursor-pointer whitespace-nowrap"
                >
                  Open Row
                </button>
                <button
                  type="button"
                  onClick={() => onCompleteTurnOffReconnect(prod.id)}
                  className="px-3 py-1.5 rounded-lg text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                >
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  Mark Called
                </button>
              </div>
            </div>
          ))}
        </div>
      )}
    </section>
  );
};
