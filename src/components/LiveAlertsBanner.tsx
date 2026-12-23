import React from 'react';
import {
  AlertCircle,
  BellRing,
  CalendarClock,
  CheckCircle2,
  PhoneCall,
  RotateCcw,
  X,
} from 'lucide-react';
import {
  OfficeSequenceRule,
  PhoneCallRecord,
  ProductCollectionRecord,
} from '../types/portal';
import {
  ActivePortalAlerts,
  formatPortalDate,
  resolveOfficeByCustId,
} from '../utils/portalLogic';

interface ActiveCallRemindersPanelProps {
  alerts: ActivePortalAlerts;
  officeRules: OfficeSequenceRule[];
  positionClass: string;
  onCallSubscriberNow: (callRecord: PhoneCallRecord) => void;
  onCompleteTurnOffReconnect: (productId: string) => void;
  onJumpToReconnectRecord: (product: ProductCollectionRecord) => void;
  onClose: () => void;
}

export const ActiveCallRemindersPanel: React.FC<ActiveCallRemindersPanelProps> = ({
  alerts,
  officeRules,
  positionClass,
  onCallSubscriberNow,
  onCompleteTurnOffReconnect,
  onJumpToReconnectRecord,
  onClose,
}) => {
  return (
    <div
      role="dialog"
      aria-label="Active call and reconnection reminders"
      className={`glass-popover rounded-2xl overflow-hidden z-50 border border-amber-200/80 ${positionClass}`}
    >
      {/* Header */}
      <div className="px-4 py-3 border-b border-amber-200/70 bg-gradient-to-r from-amber-50/90 via-white/95 to-rose-50/75 flex items-center justify-between gap-2">
        <div className="flex items-center gap-2.5 min-w-0">
          <span className="h-7 w-7 rounded-xl bg-amber-500 text-white flex items-center justify-center shrink-0 shadow-xs">
            <BellRing className="w-4 h-4" />
          </span>
          <div className="min-w-0">
            <h2 className="text-sm font-bold text-slate-900 truncate">
              Active Call Reminders ({alerts.totalCount})
            </h2>
            <p className="text-[11px] text-slate-500 truncate">
              Follow-ups, No Response recalls &amp; Turn Off reconnects
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={onClose}
          aria-label="Close active call reminders"
          className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-white/80 transition-colors cursor-pointer shrink-0"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Category Summary Chips */}
      {alerts.totalCount > 0 && (
        <div className="px-4 py-2 border-b border-slate-200/60 bg-white/70 flex flex-wrap items-center gap-1.5">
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
      )}

      {/* Alerts Body */}
      <div className="max-h-[400px] overflow-y-auto portal-scroll divide-y divide-amber-200/50">
        {alerts.totalCount === 0 ? (
          <div className="py-10 px-4 text-center">
            <div className="h-10 w-10 rounded-full bg-emerald-50 text-emerald-600 flex items-center justify-center mx-auto mb-2.5">
              <CheckCircle2 className="w-5 h-5" />
            </div>
            <p className="text-sm font-semibold text-slate-700">
              No active call reminders
            </p>
            <p className="text-xs text-slate-400 mt-1">
              Due Follow-Up calls, No Response recalls, and Turn Off reconnects appear here automatically.
            </p>
          </div>
        ) : (
          <>
            {/* 1. Due Follow-Up Calls */}
            {alerts.dueFollowUps.map((call) => {
              const office = resolveOfficeByCustId(call.custId, officeRules);
              return (
                <div
                  key={`fu-${call.id}`}
                  className="px-4 py-3 flex items-start justify-between gap-3 text-xs bg-rose-50/45"
                >
                  <div className="flex items-start gap-2.5 min-w-0">
                    <CalendarClock className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                    <div className="min-w-0">
                      <p className="font-semibold text-slate-900 leading-snug">
                        Follow-Up Call Due ({formatPortalDate(call.followUpDate)}):{' '}
                        <span className="text-rose-700">{call.name}</span>
                      </p>
                      <p className="font-mono text-[11px] text-slate-500 mt-0.5">
                        @{call.username} · {call.mobile}
                      </p>
                      <p className="text-[11px] text-slate-600 mt-0.5">
                        {office ? `${office.officeName} · ` : ''}Logged by{' '}
                        <strong>{call.callBy}</strong> · Active until called
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onCallSubscriberNow(call);
                      onClose();
                    }}
                    className="px-2.5 py-1.5 rounded-lg text-[11px] font-semibold text-white bg-rose-600 hover:bg-rose-700 inline-flex items-center gap-1 shrink-0 cursor-pointer whitespace-nowrap"
                  >
                    <PhoneCall className="w-3 h-3" />
                    Call Now
                  </button>
                </div>
              );
            })}

            {/* 2. No Response -> Call Again */}
            {alerts.noResponseRecalls.map((call) => {
              const office = resolveOfficeByCustId(call.custId, officeRules);
              return (
                <div
                  key={`nr-${call.id}`}
                  className="px-4 py-3 flex items-start justify-between gap-3 text-xs bg-amber-50/40"
                >
                  <div className="flex items-start gap-2.5 min-w-0">
                    <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                    <div className="min-w-0">
                      <p className="font-semibold text-slate-900 leading-snug">
                        Call Again (No Response):{' '}
                        <span className="text-amber-800">{call.name}</span>
                      </p>
                      <p className="font-mono text-[11px] text-slate-500 mt-0.5">
                        @{call.username} · {call.mobile}
                      </p>
                      <p className="text-[11px] text-slate-600 mt-0.5">
                        Caller: <strong>{call.callBy}</strong>
                        {office ? ` · ${office.officeName}` : ''} · &ldquo;
                        {call.secondCallRemarks || call.firstCallRemarks || 'No pickup'}
                        &rdquo;
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onCallSubscriberNow(call);
                      onClose();
                    }}
                    className="px-2.5 py-1.5 rounded-lg text-[11px] font-semibold text-white bg-amber-600 hover:bg-amber-700 inline-flex items-center gap-1 shrink-0 cursor-pointer whitespace-nowrap"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Call Again
                  </button>
                </div>
              );
            })}

            {/* 3. Turn Off Reconnection Call Reminders */}
            {alerts.turnOffReconnects.map((prod) => (
              <div
                key={`to-${prod.id}`}
                className="px-4 py-3 space-y-2 text-xs bg-blue-50/45"
              >
                <div className="flex items-start gap-2.5 min-w-0">
                  <CalendarClock className="w-4 h-4 text-[#0071e3] shrink-0 mt-0.5" />
                  <div className="min-w-0">
                    <p className="font-semibold text-slate-900 leading-snug">
                      Turn Off Reconnection ({prod.reconnectMonth}
                      {prod.reconnectCallDate ? ` · ${formatPortalDate(prod.reconnectCallDate)}` : ''}):{' '}
                      <span className="text-[#0071e3]">{prod.userName}</span>
                    </p>
                    <p className="font-mono text-[11px] text-slate-500 mt-0.5">
                      {prod.userId} · {prod.mobileNumber}
                    </p>
                    <p className="text-[11px] text-slate-600 mt-0.5">
                      Plan: <strong>{prod.plan}</strong> · Call to reactivate this month
                    </p>
                  </div>
                </div>
                <div className="flex items-center justify-end gap-1.5 pl-6">
                  <button
                    type="button"
                    onClick={() => {
                      onJumpToReconnectRecord(prod);
                      onClose();
                    }}
                    className="px-2.5 py-1 rounded-lg text-[11px] font-semibold text-slate-700 bg-white/90 hover:bg-white border border-blue-200/80 cursor-pointer whitespace-nowrap"
                  >
                    Open Row
                  </button>
                  <button
                    type="button"
                    onClick={() => onCompleteTurnOffReconnect(prod.id)}
                    className="px-2.5 py-1 rounded-lg text-[11px] font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                  >
                    <CheckCircle2 className="w-3 h-3" />
                    Mark Called
                  </button>
                </div>
              </div>
            ))}
          </>
        )}
      </div>
    </div>
  );
};
