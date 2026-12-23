import React, { useMemo } from 'react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { ArrowUpRight } from 'lucide-react';
import {
  AppsScriptConnection,
  MonthKey,
  PhoneCallRecord,
  ProductCollectionRecord,
} from '../types/portal';
import { computeDashboardMetrics } from '../utils/portalLogic';

interface DashboardViewProps {
  products: ProductCollectionRecord[];
  phoneCalls: PhoneCallRecord[];
  connections: AppsScriptConnection[];
  onJumpToMonth: (month: MonthKey) => void;
  onJumpToPhoneCall: () => void;
  onJumpToSettings: () => void;
}

export const DashboardView: React.FC<DashboardViewProps> = ({
  products,
  phoneCalls,
  connections,
  onJumpToMonth,
  onJumpToPhoneCall,
  onJumpToSettings,
}) => {
  const metrics = useMemo(
    () => computeDashboardMetrics(products, phoneCalls),
    [products, phoneCalls]
  );

  const topPackage = metrics.topLeftPackages[0];
  const topReason = metrics.leavingReasons[0];
  const connectedCount = connections.filter((c) => c.status === 'connected').length;

  return (
    <div className="space-y-6">
      {/* Page Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Operations Overview
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Jan–Dec equipment recovery backlog, subscriber churn insights, and call desk status
            <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
            <span className="font-mono text-xs tabular-nums text-slate-500">
              {connectedCount > 0 ? 'Google Sheet connected' : 'Google Sheet not connected'}
            </span>
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2.5 lg:shrink-0">
          <button
            type="button"
            onClick={onJumpToPhoneCall}
            className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Open Phone Call Desk
          </button>
          <button
            type="button"
            onClick={onJumpToSettings}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Configure Google Sheet
          </button>
        </div>
      </div>

      {/* 4 Primary KPI Strip */}
      <section
        aria-label="Key pending and churn metrics"
        className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4"
      >
        {/* KPI 1: ONU Open Pending */}
        <div className="glass-panel rounded-2xl p-5 flex flex-col justify-between">
          <p className="text-xs font-medium text-slate-500">ONU Open Pending</p>
          <div className="mt-3 flex items-baseline justify-between gap-2">
            <span
              data-testid="kpi-onu-pending"
              className="font-display text-3xl font-bold text-[#0071e3] tabular-nums"
            >
              {metrics.onuOpenPending}
            </span>
            <span className="text-xs font-mono tabular-nums text-slate-500">
              of {metrics.totalRecords} entries
            </span>
          </div>
          <div className="mt-3 h-1.5 w-full rounded-full bg-blue-100/80 overflow-hidden">
            <div
              className="h-full rounded-full bg-[#0071e3] transition-all duration-300"
              style={{
                width: `${
                  metrics.totalRecords > 0
                    ? Math.round((metrics.onuOpenPending / metrics.totalRecords) * 100)
                    : 0
                }%`,
              }}
            />
          </div>
        </div>

        {/* KPI 2: Fiber Open Pending */}
        <div className="glass-panel rounded-2xl p-5 flex flex-col justify-between">
          <p className="text-xs font-medium text-slate-500">Fiber Open Pending</p>
          <div className="mt-3 flex items-baseline justify-between gap-2">
            <span
              data-testid="kpi-fiber-pending"
              className="font-display text-3xl font-bold text-sky-600 tabular-nums"
            >
              {metrics.fiberOpenPending}
            </span>
            <span className="text-xs font-mono tabular-nums text-slate-500">
              TJ: {metrics.tjPending} · Adapter: {metrics.adapterPending}
            </span>
          </div>
          <div className="mt-3 h-1.5 w-full rounded-full bg-sky-100/90 overflow-hidden">
            <div
              className="h-full rounded-full bg-sky-500 transition-all duration-300"
              style={{
                width: `${
                  metrics.totalRecords > 0
                    ? Math.round((metrics.fiberOpenPending / metrics.totalRecords) * 100)
                    : 0
                }%`,
              }}
            />
          </div>
        </div>

        {/* KPI 3: Most Left Package */}
        <div className="glass-panel rounded-2xl p-5 flex flex-col justify-between">
          <p className="text-xs font-medium text-slate-500">Most Left Package</p>
          <div className="mt-3">
            <p className="font-display text-lg font-bold text-slate-900 truncate">
              {topPackage ? topPackage.name : 'No data yet'}
            </p>
            <p className="text-xs text-slate-500 mt-1 font-mono tabular-nums">
              {topPackage
                ? `${topPackage.count} users left (${topPackage.percentage}%)`
                : '0 users'}
            </p>
          </div>
        </div>

        {/* KPI 4: Top Leaving Reason */}
        <div className="glass-panel rounded-2xl p-5 flex flex-col justify-between">
          <p className="text-xs font-medium text-slate-500">Primary Leaving Reason</p>
          <div className="mt-3">
            <p className="font-display text-lg font-bold text-slate-900 truncate">
              {topReason ? topReason.name : 'No data yet'}
            </p>
            <p className="text-xs text-slate-500 mt-1 font-mono tabular-nums">
              {topReason
                ? `${topReason.count} users (${topReason.percentage}%)`
                : '0 users'}
            </p>
          </div>
        </div>
      </section>

      {/* Main Chart: Jan - Dec ONU & Fiber Pending */}
      <section className="glass-panel rounded-2xl p-5 sm:p-6">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-5">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900">
              Jan – Dec Pending Recovery Breakdown
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Monthly ONU open pending vs Fiber open pending across all 12 sheets
            </p>
          </div>
          <div className="flex items-center gap-5 text-xs text-slate-600">
            <span className="flex items-center gap-2">
              <span className="h-2.5 w-2.5 rounded-sm bg-[#0071e3]" />
              ONU Pending
            </span>
            <span className="flex items-center gap-2">
              <span className="h-2.5 w-2.5 rounded-sm bg-[#38bdf8]" />
              Fiber Pending
            </span>
          </div>
        </div>

        <div className="h-[270px] w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart
              data={metrics.monthlyPending}
              margin={{ top: 8, right: 8, left: -20, bottom: 0 }}
              barGap={4}
            >
              <CartesianGrid
                strokeDasharray="3 3"
                vertical={false}
                stroke="rgba(148, 163, 184, 0.25)"
              />
              <XAxis
                dataKey="month"
                axisLine={false}
                tickLine={false}
                tick={{ fill: '#475569', fontSize: 12 }}
              />
              <YAxis
                allowDecimals={false}
                axisLine={false}
                tickLine={false}
                tick={{ fill: '#64748b', fontSize: 12 }}
              />
              <Tooltip
                cursor={{ fill: 'rgba(59, 130, 246, 0.06)' }}
                contentStyle={{
                  backgroundColor: 'rgba(255, 255, 255, 0.94)',
                  border: '1px solid rgba(191, 219, 254, 0.9)',
                  borderRadius: '14px',
                  boxShadow: '0 12px 28px -8px rgba(15, 23, 42, 0.14)',
                  fontSize: '12px',
                }}
              />
              <Bar
                dataKey="onuPending"
                name="ONU Pending"
                fill="#0071e3"
                radius={[6, 6, 0, 0]}
                maxBarSize={22}
              />
              <Bar
                dataKey="fiberPending"
                name="Fiber Pending"
                fill="#38bdf8"
                radius={[6, 6, 0, 0]}
                maxBarSize={22}
              />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </section>

      {/* Two-Column Breakdown: Most Left Packages & Reasons for Leaving */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        {/* Package Churn Ranking */}
        <section className="glass-panel rounded-2xl p-5 sm:p-6 flex flex-col">
          <div className="flex items-baseline justify-between gap-2 mb-4">
            <div>
              <h2 className="font-display text-base font-bold text-slate-900">
                Packages With Most Left Users
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Ranked by total disconnections across Jan–Dec
              </p>
            </div>
            <span className="text-xs font-mono tabular-nums text-slate-400">
              {metrics.topLeftPackages.length} plans
            </span>
          </div>

          <div className="space-y-3.5 flex-1">
            {metrics.topLeftPackages.length === 0 ? (
              <p className="text-sm text-slate-500 py-8 text-center">
                No disconnection records yet.
              </p>
            ) : (
              metrics.topLeftPackages.map((pkg, idx) => (
                <div key={pkg.name} className="space-y-1.5">
                  <div className="flex items-center justify-between text-sm">
                    <span className="font-medium text-slate-800 truncate pr-3">
                      <span className="text-slate-400 font-mono text-xs mr-2">
                        0{idx + 1}.
                      </span>
                      {pkg.name}
                    </span>
                    <span className="font-mono text-xs tabular-nums text-slate-600 shrink-0">
                      {pkg.count} users · {pkg.percentage}%
                    </span>
                  </div>
                  <div className="h-2 w-full rounded-full bg-slate-100/90 overflow-hidden">
                    <div
                      className="h-full rounded-full bg-gradient-to-r from-[#0071e3] to-sky-400 transition-all duration-300"
                      style={{ width: `${Math.max(4, pkg.percentage)}%` }}
                    />
                  </div>
                </div>
              ))
            )}
          </div>
        </section>

        {/* Reasons for Leaving Ranking */}
        <section className="glass-panel rounded-2xl p-5 sm:p-6 flex flex-col">
          <div className="flex items-baseline justify-between gap-2 mb-4">
            <div>
              <h2 className="font-display text-base font-bold text-slate-900">
                Reasons for Leaving
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Why subscribers discontinued service
              </p>
            </div>
            <span className="text-xs font-mono tabular-nums text-slate-400">
              {metrics.leavingReasons.length} reasons
            </span>
          </div>

          <div className="space-y-3.5 flex-1">
            {metrics.leavingReasons.length === 0 ? (
              <p className="text-sm text-slate-500 py-8 text-center">
                No leaving reasons recorded yet.
              </p>
            ) : (
              metrics.leavingReasons.map((reason, idx) => (
                <div key={reason.name} className="space-y-1.5">
                  <div className="flex items-center justify-between text-sm">
                    <span className="font-medium text-slate-800 truncate pr-3">
                      <span className="text-slate-400 font-mono text-xs mr-2">
                        0{idx + 1}.
                      </span>
                      {reason.name}
                    </span>
                    <span className="font-mono text-xs tabular-nums text-slate-600 shrink-0">
                      {reason.count} users · {reason.percentage}%
                    </span>
                  </div>
                  <div className="h-2 w-full rounded-full bg-slate-100/90 overflow-hidden">
                    <div
                      className="h-full rounded-full bg-gradient-to-r from-blue-600 to-indigo-400 transition-all duration-300"
                      style={{ width: `${Math.max(4, reason.percentage)}%` }}
                    />
                  </div>
                </div>
              ))
            )}
          </div>
        </section>
      </div>

      {/* Jan - Dec Monthly Pending Summary Table + Phone Call Quick Snapshot */}
      <div className="grid grid-cols-1 xl:grid-cols-3 gap-6">
        <section className="glass-panel rounded-2xl overflow-hidden xl:col-span-2">
          <div className="px-5 py-4 border-b border-slate-200/70 flex items-center justify-between">
            <div>
              <h2 className="font-display text-base font-bold text-slate-900">
                Jan – Dec Sheet Status Matrix
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Click any month to open its dedicated Product Collection sheet
              </p>
            </div>
          </div>
          <div className="overflow-x-auto portal-scroll">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200/70 bg-white/50 text-xs font-semibold text-slate-500">
                  <th className="py-2.5 px-5">Sheet</th>
                  <th className="py-2.5 px-4 text-right">Total Entries</th>
                  <th className="py-2.5 px-4 text-right">ONU Pending</th>
                  <th className="py-2.5 px-4 text-right">Fiber Pending</th>
                  <th className="py-2.5 px-4 text-right">Recovered</th>
                  <th className="py-2.5 px-5 text-right">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/50 text-sm">
                {metrics.monthlyPending.map((row) => (
                  <tr
                    key={row.month}
                    className="hover:bg-blue-50/45 transition-colors"
                  >
                    <td className="py-2.5 px-5 font-semibold text-slate-900">
                      {row.month}
                    </td>
                    <td className="py-2.5 px-4 text-right font-mono text-xs tabular-nums text-slate-700">
                      {row.total}
                    </td>
                    <td
                      className={`py-2.5 px-4 text-right font-mono text-xs tabular-nums font-semibold ${
                        row.onuPending > 0 ? 'text-[#0071e3]' : 'text-slate-400'
                      }`}
                    >
                      {row.onuPending}
                    </td>
                    <td
                      className={`py-2.5 px-4 text-right font-mono text-xs tabular-nums font-semibold ${
                        row.fiberPending > 0 ? 'text-sky-600' : 'text-slate-400'
                      }`}
                    >
                      {row.fiberPending}
                    </td>
                    <td className="py-2.5 px-4 text-right font-mono text-xs tabular-nums text-emerald-700">
                      {row.completed}
                    </td>
                    <td className="py-2.5 px-5 text-right">
                      <button
                        type="button"
                        onClick={() => onJumpToMonth(row.month)}
                        className="inline-flex items-center gap-1 text-xs font-medium text-[#0071e3] hover:text-[#0055ad] cursor-pointer whitespace-nowrap"
                      >
                        Open {row.month}
                        <ArrowUpRight className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>

        {/* Phone Call Desk Summary Card */}
        <section className="glass-panel rounded-2xl p-5 sm:p-6 flex flex-col justify-between">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900">
              Phone Call Desk Snapshot
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Expired and Lock subscriber retention queue
            </p>

            <div className="mt-6 space-y-4 divide-y divide-slate-200/60">
              <div className="flex items-center justify-between pt-1">
                <span className="text-sm text-slate-600">Total Call Queue</span>
                <span className="font-mono text-base font-bold tabular-nums text-slate-900">
                  {metrics.phoneCallSummary.total}
                </span>
              </div>
              <div className="flex items-center justify-between pt-4">
                <span className="text-sm text-slate-600">Expired Accounts</span>
                <span className="font-mono text-base font-bold tabular-nums text-amber-700">
                  {metrics.phoneCallSummary.expired}
                </span>
              </div>
              <div className="flex items-center justify-between pt-4">
                <span className="text-sm text-slate-600">Lock Accounts</span>
                <span className="font-mono text-base font-bold tabular-nums text-rose-700">
                  {metrics.phoneCallSummary.lock}
                </span>
              </div>
              <div className="flex items-center justify-between pt-4">
                <span className="text-sm text-slate-600">Already Called</span>
                <span className="font-mono text-base font-bold tabular-nums text-emerald-700">
                  {metrics.phoneCallSummary.calledCount}
                </span>
              </div>
              <div className="flex items-center justify-between pt-4">
                <span className="text-sm text-slate-600">Awaiting 1st Call</span>
                <span className="font-mono text-base font-bold tabular-nums text-[#0071e3]">
                  {metrics.phoneCallSummary.uncalledCount}
                </span>
              </div>
            </div>
          </div>

          <button
            type="button"
            onClick={onJumpToPhoneCall}
            className="mt-6 w-full py-2.5 px-4 rounded-xl bg-[#0071e3] hover:bg-[#0062c4] text-white text-xs font-semibold transition-colors cursor-pointer"
          >
            Go to Expired &amp; Lock Call List
          </button>
        </section>
      </div>
    </div>
  );
};
