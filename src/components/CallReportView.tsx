import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Bar,
  BarChart,
  CartesianGrid,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  Award,
  BarChart3,
  CheckCircle2,
  Download,
  PhoneCall,
  Users,
  X,
} from 'lucide-react';
import {
  CallLogEntry,
  MONTHS,
  MonthKey,
  PhoneCallRecord,
  RoleDefinition,
  UserAccount,
} from '../types/portal';
import {
  computeMonthlyCallReport,
  createMonthlyCallReportWorkbook,
  formatPortalDateTime,
  getMonthKeyFromDate,
  getVisibleCallLogsForUser,
} from '../utils/portalLogic';

interface CallReportViewProps {
  callLogs: CallLogEntry[];
  phoneCalls: PhoneCallRecord[];
  activeUser: UserAccount;
  roles: RoleDefinition[];
  canExport: boolean;
}

function formatDateTime(iso: string): string {
  return formatPortalDateTime(iso, '—');
}

export const CallReportView: React.FC<CallReportViewProps> = ({
  callLogs,
  phoneCalls,
  activeUser,
  roles,
  canExport,
}) => {
  const [selectedMonth, setSelectedMonth] = useState<MonthKey | 'All'>(() =>
    getMonthKeyFromDate()
  );
  const [selectedAgent, setSelectedAgent] = useState<string>('All');

  const { isUserScoped, visibleLogs: userScopedCallLogs } = useMemo(
    () => getVisibleCallLogsForUser(callLogs, activeUser, roles),
    [callLogs, activeUser, roles]
  );

  const monthCallCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const m of MONTHS) map[m] = 0;
    for (const log of userScopedCallLogs) {
      map[log.month] = (map[log.month] ?? 0) + 1;
    }
    return map;
  }, [userScopedCallLogs]);

  const report = useMemo(
    () => computeMonthlyCallReport(userScopedCallLogs, selectedMonth, phoneCalls),
    [userScopedCallLogs, selectedMonth, phoneCalls]
  );

  const visibleLogs = useMemo(() => {
    if (isUserScoped || selectedAgent === 'All') return report.filteredLogs;
    return report.filteredLogs.filter(
      (log) => (log.callBy.trim() || 'Unassigned') === selectedAgent
    );
  }, [report.filteredLogs, selectedAgent, isUserScoped]);

  const topAgent = report.agentStats[0];

  const handleExportReport = () => {
    const wb = createMonthlyCallReportWorkbook(report, selectedMonth);
    const filePrefix = isUserScoped
      ? `${activeUser.name.replace(/\s+/g, '_')}_Call_Report`
      : 'Monthly_Call_Report';
    XLSX.writeFile(
      wb,
      `${filePrefix}_${selectedMonth}_${new Date().toISOString().slice(0, 10)}.xlsx`
    );
  };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            {isUserScoped ? 'My Monthly Call Report' : 'Monthly Call Report'}
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            {isUserScoped
              ? `Showing only calls logged by ${activeUser.name} — track your monthly call total, subscribers reached, and reasons.`
              : 'Per-user monthly call performance — see exactly who called how many subscribers, reasons, and call dates.'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          {!isUserScoped && report.agentStats.length > 0 && (
            <select
              aria-label="Filter report by calling user"
              value={selectedAgent}
              onChange={(e) => setSelectedAgent(e.target.value)}
              className="glass-input px-3 py-2 text-xs rounded-xl font-medium"
            >
              <option value="All">All Users ({report.agentStats.length})</option>
              {report.agentStats.map((a) => (
                <option key={a.agentName} value={a.agentName}>
                  {a.agentName} ({a.totalCalls})
                </option>
              ))}
            </select>
          )}
          {canExport && (
            <button
              type="button"
              onClick={handleExportReport}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              Export Monthly Report (.xlsx)
            </button>
          )}
        </div>
      </div>

      {/* Month Selector Tabs */}
      <div
        role="tablist"
        aria-label="Call report month selector"
        className="glass-panel rounded-2xl p-2 flex items-center gap-1 overflow-x-auto portal-scroll"
      >
        <button
          type="button"
          role="tab"
          aria-selected={selectedMonth === 'All'}
          onClick={() => {
            setSelectedMonth('All');
            setSelectedAgent('All');
          }}
          className={`px-3 py-2 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 cursor-pointer ${
            selectedMonth === 'All'
              ? 'bg-[#0071e3] text-white shadow-sm'
              : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
          }`}
        >
          All Months ({userScopedCallLogs.length})
        </button>
        {MONTHS.map((m) => {
          const active = selectedMonth === m;
          const cnt = monthCallCounts[m] ?? 0;
          return (
            <button
              key={m}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => {
                setSelectedMonth(m);
                setSelectedAgent('All');
              }}
              className={`px-3 py-2 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 flex items-center gap-1.5 cursor-pointer ${
                active
                  ? 'bg-[#0071e3] text-white shadow-sm'
                  : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
              }`}
            >
              <span>{m}</span>
              <span
                className={`font-mono text-[11px] tabular-nums ${
                  active
                    ? 'text-blue-100'
                    : cnt > 0
                    ? 'text-[#0071e3]'
                    : 'text-slate-400'
                }`}
              >
                {cnt}
              </span>
            </button>
          );
        })}
      </div>

      {/* KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="glass-panel rounded-2xl p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>{isUserScoped ? `Your Total Calls (${selectedMonth})` : `Total Calls (${selectedMonth})`}</span>
            <PhoneCall className="w-4 h-4 text-[#0071e3]" />
          </div>
          <p className="font-display text-3xl font-bold text-[#0071e3] tabular-nums mt-2">
            {report.totalCalls}
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            {report.uniqueCustomers} unique subscribers reached
          </p>
        </div>

        <div className="glass-panel rounded-2xl p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>{isUserScoped ? 'Logged Account' : 'Active Calling Agents'}</span>
            <Users className="w-4 h-4 text-sky-600" />
          </div>
          <p className="font-display text-xl sm:text-2xl font-bold text-slate-900 truncate tabular-nums mt-2">
            {isUserScoped ? activeUser.name : report.activeAgents}
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            {isUserScoped
              ? 'User-scoped personal call report'
              : `Staff who logged calls in ${selectedMonth}`}
          </p>
        </div>

        <div className="glass-panel rounded-2xl p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>{isUserScoped ? `Top Call Reason (${selectedMonth})` : `Top Caller (${selectedMonth})`}</span>
            <Award className="w-4 h-4 text-amber-500" />
          </div>
          <p className="font-display text-xl font-bold text-slate-900 truncate mt-2.5">
            {isUserScoped
              ? topAgent?.topReason || 'No calls yet'
              : topAgent
              ? topAgent.agentName
              : 'No calls yet'}
          </p>
          <p className="text-[11px] text-slate-500 mt-1 tabular-nums">
            {isUserScoped
              ? topAgent
                ? `${topAgent.expiredCalls} Expired · ${topAgent.lockCalls} Lock`
                : 'Log calls in Phone Call Desk to track'
              : topAgent
              ? `${topAgent.totalCalls} call${topAgent.totalCalls === 1 ? '' : 's'} (${topAgent.uniqueCustomers} subscribers)`
              : 'Log calls in Phone Call Desk to track'}
          </p>
        </div>

        <div className="glass-panel rounded-2xl p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>Marked Done → Task</span>
            <CheckCircle2 className="w-4 h-4 text-emerald-600" />
          </div>
          <p className="font-display text-3xl font-bold text-emerald-700 tabular-nums mt-2">
            {report.doneToTaskCount}
          </p>
          <p className="text-[11px] text-slate-500 mt-1">
            Subscribers escalated to Task List
          </p>
        </div>
      </div>

      {/* Agent Call Volume Chart */}
      <section className="glass-panel rounded-2xl p-5">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
              <BarChart3 className="w-4 h-4 text-[#0071e3]" />
              Calls per User — {selectedMonth === 'All' ? 'All Months' : `${selectedMonth} 2026`}
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Total logged calls broken down by Expired vs Lock accounts per staff member
            </p>
          </div>
        </div>

        {report.agentStats.length === 0 ? (
          <div className="py-10 text-center text-xs text-slate-500">
            No call logs recorded in {selectedMonth}. Log a call on the Phone Call page to populate this monthly chart.
          </div>
        ) : (
          <div className="h-[240px] w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart
                data={report.agentStats}
                margin={{ top: 8, right: 12, left: -16, bottom: 4 }}
              >
                <CartesianGrid
                  strokeDasharray="3 3"
                  vertical={false}
                  stroke="#e2e8f0"
                />
                <XAxis
                  dataKey="agentName"
                  tick={{ fill: '#475569', fontSize: 12 }}
                  axisLine={false}
                  tickLine={false}
                />
                <YAxis
                  allowDecimals={false}
                  tick={{ fill: '#64748b', fontSize: 11 }}
                  axisLine={false}
                  tickLine={false}
                />
                <Tooltip
                  cursor={{ fill: 'rgba(0, 113, 227, 0.06)' }}
                  contentStyle={{
                    borderRadius: 14,
                    border: '1px solid rgba(191,219,254,0.8)',
                    background: 'rgba(255,255,255,0.96)',
                    fontSize: 12,
                  }}
                />
                <Bar
                  dataKey="expiredCalls"
                  name="Expired Calls"
                  fill="#0071e3"
                  radius={[6, 6, 0, 0]}
                  maxBarSize={42}
                />
                <Bar
                  dataKey="lockCalls"
                  name="Lock Calls"
                  fill="#38bdf8"
                  radius={[6, 6, 0, 0]}
                  maxBarSize={42}
                />
              </BarChart>
            </ResponsiveContainer>
          </div>
        )}
      </section>

      {/* Per-User Call Summary Table */}
      <section className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900">
              Agent Monthly Call Summary
            </h2>
            <p className="text-xs text-slate-500">
              Click any agent row to filter the detailed call log below
            </p>
          </div>
          {selectedAgent !== 'All' && (
            <button
              type="button"
              onClick={() => setSelectedAgent('All')}
              className="px-2.5 py-1 text-xs font-medium text-[#0071e3] bg-blue-50 hover:bg-blue-100 rounded-lg inline-flex items-center gap-1 cursor-pointer"
            >
              Filtered: {selectedAgent}
              <X className="w-3 h-3" />
            </button>
          )}
        </div>

        <div className="overflow-x-auto portal-scroll">
          <table className="w-full text-left border-collapse min-w-[780px]">
            <thead>
              <tr className="border-b border-slate-200/70 bg-white/60 text-[11px] font-semibold text-slate-600">
                <th className="py-3 px-4">Agent / User</th>
                <th className="py-3 px-4 text-right">Total Calls</th>
                <th className="py-3 px-4 text-right">Unique Subscribers</th>
                <th className="py-3 px-4 text-right">Expired</th>
                <th className="py-3 px-4 text-right">Lock</th>
                <th className="py-3 px-4 text-right">Done → Task</th>
                <th className="py-3 px-4">Top Reason</th>
                <th className="py-3 px-4">Last Call Date</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200/50 text-xs">
              {report.agentStats.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-8 px-4 text-center text-slate-500">
                    No calls logged in {selectedMonth}.
                  </td>
                </tr>
              ) : (
                report.agentStats.map((agent) => {
                  const isSelected = selectedAgent === agent.agentName;
                  return (
                    <tr
                      key={agent.agentName}
                      onClick={() =>
                        setSelectedAgent(isSelected ? 'All' : agent.agentName)
                      }
                      className={`cursor-pointer transition-colors ${
                        isSelected
                          ? 'bg-blue-50/90'
                          : 'hover:bg-blue-50/45'
                      }`}
                    >
                      <td className="py-3 px-4 font-semibold text-slate-900">
                        {agent.agentName}
                      </td>
                      <td className="py-3 px-4 text-right font-mono font-bold text-[#0071e3] tabular-nums">
                        {agent.totalCalls}
                      </td>
                      <td className="py-3 px-4 text-right font-mono tabular-nums text-slate-700">
                        {agent.uniqueCustomers}
                      </td>
                      <td className="py-3 px-4 text-right font-mono tabular-nums text-amber-700">
                        {agent.expiredCalls}
                      </td>
                      <td className="py-3 px-4 text-right font-mono tabular-nums text-rose-700">
                        {agent.lockCalls}
                      </td>
                      <td className="py-3 px-4 text-right font-mono tabular-nums text-emerald-700 font-semibold">
                        {agent.doneToTaskCount}
                      </td>
                      <td className="py-3 px-4 text-slate-700">{agent.topReason}</td>
                      <td className="py-3 px-4 font-mono tabular-nums text-slate-500 whitespace-nowrap">
                        {formatDateTime(agent.lastCallAt)}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Detailed Call Log Table */}
      <section className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2">
          <h2 className="font-display text-base font-bold text-slate-900">
            Detailed Call History
            {selectedAgent !== 'All' ? ` — ${selectedAgent}` : ''} ({visibleLogs.length})
          </h2>
          <span className="text-xs text-slate-500">
            Every logged call with agent, customer, reason, and call date
          </span>
        </div>

        <div className="overflow-x-auto portal-scroll">
          <table className="w-full text-left border-collapse min-w-[900px]">
            <thead>
              <tr className="border-b border-slate-200/70 bg-white/60 text-[11px] font-semibold text-slate-600">
                <th className="py-3 px-4">Call Date</th>
                <th className="py-3 px-4">Call By</th>
                <th className="py-3 px-4">Subscriber</th>
                <th className="py-3 px-4">Mobile</th>
                <th className="py-3 px-4">Status</th>
                <th className="py-3 px-4">Reason</th>
                <th className="py-3 px-4">Remarks</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200/50 text-xs">
              {visibleLogs.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-8 px-4 text-center text-slate-500">
                    No detailed call entries for this filter.
                  </td>
                </tr>
              ) : (
                visibleLogs.map((log) => (
                  <tr key={log.id} className="hover:bg-blue-50/40">
                    <td className="py-2.5 px-4 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                      {formatDateTime(log.calledAt)}
                    </td>
                    <td className="py-2.5 px-4 font-semibold text-slate-900 whitespace-nowrap">
                      {log.callBy}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <span className="font-medium text-slate-900">
                        {log.customerName}
                      </span>
                      <span className="ml-1.5 font-mono text-[11px] text-slate-500">
                        ({log.username})
                      </span>
                    </td>
                    <td className="py-2.5 px-4 font-mono tabular-nums text-slate-700 whitespace-nowrap">
                      {log.mobile}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <span
                        className={`font-semibold ${
                          log.status === 'Lock' ? 'text-rose-700' : 'text-amber-700'
                        }`}
                      >
                        {log.status}
                      </span>
                    </td>
                    <td className="py-2.5 px-4 text-slate-800 whitespace-nowrap">
                      {log.reason || '—'}
                    </td>
                    <td className="py-2.5 px-4 text-slate-600 max-w-xs truncate">
                      {log.secondCallRemarks || log.firstCallRemarks || '—'}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
};
