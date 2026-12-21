import React, { useState } from 'react';
import {
  Check,
  CheckCircle2,
  Code2,
  Copy,
  Database,
  Download,
  FileCode2,
  FileSpreadsheet,
  Plus,
  RefreshCw,
  Trash2,
} from 'lucide-react';
import {
  AppsScriptConnection,
  SheetConnectionTarget,
} from '../types/portal';
import { GOOGLE_APPS_SCRIPT_CODE } from '../services/appsScriptApi';
import { isValidAppsScriptUrl } from '../utils/portalLogic';

interface GoogleSheetApiViewProps {
  connections: AppsScriptConnection[];
  onUpdateConnections: (next: AppsScriptConnection[]) => void;
  onTestConnection: (conn: AppsScriptConnection) => Promise<void>;
  onInitSheets: (conn: AppsScriptConnection) => Promise<void>;
  onPushConnection: (conn: AppsScriptConnection) => Promise<void>;
  onPullConnection: (conn: AppsScriptConnection) => Promise<void>;
  busyConnectionId: string | null;
  canSyncSheets: boolean;
}

const DEPLOY_STEPS = [
  {
    step: '1',
    title: 'Open Apps Script',
    detail: 'Open your Google Sheet → Extensions → Apps Script.',
  },
  {
    step: '2',
    title: 'Paste Code.gs / .js',
    detail: 'Delete default code, paste the script below, and press Save.',
  },
  {
    step: '3',
    title: 'Deploy as Web App',
    detail: 'Click Deploy → New deployment → select Web app.',
  },
  {
    step: '4',
    title: 'Set Access: Anyone',
    detail: 'Execute as: "Me" · Who has access: "Anyone" → Deploy.',
  },
  {
    step: '5',
    title: 'Connect URL Here',
    detail: 'Copy the /exec URL below, click Test API & Init All Sheets.',
  },
];

const AUTO_CREATED_SHEETS = [
  { name: 'Jan – Dec (12 Tabs)', desc: 'Product Collection (20 cols)' },
  { name: 'Phone_Calls', desc: 'Row-2 headers (29+ cols)' },
  { name: 'Task_List', desc: 'Stage 2 assigned tasks' },
  { name: 'Call_Logs', desc: 'Monthly agent call history' },
  { name: 'Notifications', desc: 'Live portal activity audit' },
];

export const GoogleSheetApiView: React.FC<GoogleSheetApiViewProps> = ({
  connections,
  onUpdateConnections,
  onTestConnection,
  onInitSheets,
  onPushConnection,
  onPullConnection,
  busyConnectionId,
  canSyncSheets,
}) => {
  const [newConnName, setNewConnName] = useState('');
  const [newConnTarget, setNewConnTarget] =
    useState<SheetConnectionTarget>('unified');
  const [newConnUrl, setNewConnUrl] = useState('');
  const [showScriptCode, setShowScriptCode] = useState(true);
  const [copiedCode, setCopiedCode] = useState(false);

  const connectedCount = connections.filter((c) => c.status === 'connected').length;
  const scriptLineCount = GOOGLE_APPS_SCRIPT_CODE.split('\n').length;

  const handleAddConnection = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newConnName.trim()) return;
    const conn: AppsScriptConnection = {
      id: `conn-${Date.now()}`,
      name: newConnName.trim(),
      target: newConnTarget,
      webAppUrl: newConnUrl.trim(),
      sheetIdOrNote: 'Custom Google Apps Script Web App connection',
      autoSync: true,
      status: 'unconfigured',
      lastMessage: 'Click Test API to verify your deployed Web App URL.',
    };
    onUpdateConnections([...connections, conn]);
    setNewConnName('');
    setNewConnUrl('');
  };

  const handleCopyCode = async () => {
    try {
      await navigator.clipboard.writeText(GOOGLE_APPS_SCRIPT_CODE);
      setCopiedCode(true);
      setTimeout(() => setCopiedCode(false), 2200);
    } catch {
      setShowScriptCode(true);
    }
  };

  const handleDownloadScript = (filename: 'Code.gs' | 'fiberflow-apps-script.js') => {
    const blob = new Blob([GOOGLE_APPS_SCRIPT_CODE], {
      type: 'text/javascript;charset=utf-8',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="space-y-5">
      {/* Page Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Google Sheet API
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Connect Google Apps Script Web App URLs and copy/download the deployable{' '}
            <span className="font-mono text-xs font-semibold text-slate-800">
              Code.gs / .js
            </span>{' '}
            backend script for your Google Sheet.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          <span
            className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl border whitespace-nowrap ${
              connectedCount > 0
                ? 'bg-emerald-50/90 text-emerald-800 border-emerald-200/80'
                : 'bg-white/80 text-slate-600 border-blue-200/80'
            }`}
          >
            <span
              className={`h-2 w-2 rounded-full ${
                connectedCount > 0 ? 'bg-emerald-500' : 'bg-slate-300'
              }`}
            />
            {connectedCount}/{connections.length} Sheet APIs Connected
          </span>

          <button
            type="button"
            onClick={() => handleDownloadScript('fiberflow-apps-script.js')}
            className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            <Download className="w-3.5 h-3.5 text-[#0071e3]" />
            Download .js
          </button>

          <button
            type="button"
            onClick={handleCopyCode}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
          >
            {copiedCode ? (
              <>
                <Check className="w-3.5 h-3.5" />
                Copied Code.gs
              </>
            ) : (
              <>
                <Copy className="w-3.5 h-3.5" />
                Copy Apps Script Code
              </>
            )}
          </button>
        </div>
      </div>

      {/* 5-Step Quick Deployment Guide */}
      <section className="glass-panel rounded-2xl p-5">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-3.5">
          <h2 className="font-display text-sm font-bold text-slate-900 flex items-center gap-2">
            <FileSpreadsheet className="w-4 h-4 text-[#0071e3]" />
            How to Deploy in Google Sheets Apps Script
          </h2>
          <span className="text-[11px] text-slate-500">
            Takes ~1 minute · No server setup required
          </span>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
          {DEPLOY_STEPS.map((item) => (
            <div
              key={item.step}
              className="rounded-xl bg-white/75 border border-blue-100/90 p-3 flex flex-col gap-1"
            >
              <div className="flex items-center gap-2">
                <span className="h-5 w-5 rounded-full bg-[#0071e3] text-white text-[11px] font-bold font-mono flex items-center justify-center shrink-0">
                  {item.step}
                </span>
                <p className="text-xs font-semibold text-slate-900 leading-tight">
                  {item.title}
                </p>
              </div>
              <p className="text-[11px] text-slate-600 leading-snug mt-0.5">
                {item.detail}
              </p>
            </div>
          ))}
        </div>
      </section>

      {!canSyncSheets && (
        <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
          Your active account has read-only access to Google Sheet API sync. Switch to Super Admin or Operations Manager (or grant &ldquo;Sync Google Apps Script APIs&rdquo; in Settings → User Control) to test or push/pull sheets.
        </div>
      )}

      {/* Connected Google Sheet API Endpoints */}
      <div className="space-y-4">
        {connections.map((conn) => {
          const urlValid = isValidAppsScriptUrl(conn.webAppUrl);
          const isBusy = busyConnectionId === conn.id;
          return (
            <section
              key={conn.id}
              className="glass-panel rounded-2xl p-5 space-y-4"
            >
              <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
                <div>
                  <div className="flex items-center gap-2">
                    <Database className="w-4 h-4 text-[#0071e3] shrink-0" />
                    <h2 className="font-display text-base font-bold text-slate-900">
                      {conn.name}
                    </h2>
                  </div>
                  <p className="text-xs text-slate-500 mt-1">
                    Scope:{' '}
                    <span className="font-medium text-slate-700">
                      {conn.target === 'product_collection'
                        ? 'Product Collection (Jan – Dec)'
                        : conn.target === 'phone_call'
                        ? 'Phone Call Sheet (Expired & Lock)'
                        : 'Unified (Jan–Dec, Phone Calls, Task List, Call Logs & Notifications)'}
                    </span>
                    <span className="mx-2 text-slate-300" aria-hidden="true">
                      ·
                    </span>
                    <span
                      className={
                        conn.status === 'connected'
                          ? 'text-emerald-700 font-semibold'
                          : conn.status === 'error'
                          ? 'text-rose-700 font-semibold'
                          : 'text-slate-500'
                      }
                    >
                      {conn.status === 'connected'
                        ? 'Connected'
                        : conn.status === 'error'
                        ? 'Connection Error'
                        : 'Not Connected Yet'}
                    </span>
                    {conn.lastSyncedAt && (
                      <>
                        <span className="mx-2 text-slate-300" aria-hidden="true">
                          ·
                        </span>
                        <span className="font-mono tabular-nums text-slate-400">
                          Last sync:{' '}
                          {new Date(conn.lastSyncedAt).toLocaleTimeString()}
                        </span>
                      </>
                    )}
                  </p>
                </div>

                <div className="flex items-center gap-3 shrink-0">
                  <label className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={conn.autoSync}
                      disabled={!canSyncSheets}
                      onChange={(e) =>
                        onUpdateConnections(
                          connections.map((c) =>
                            c.id === conn.id
                              ? { ...c, autoSync: e.target.checked }
                              : c
                          )
                        )
                      }
                      className="h-3.5 w-3.5 accent-[#0071e3]"
                    />
                    Auto-Sync on Save
                  </label>
                  {connections.length > 1 && canSyncSheets && (
                    <button
                      type="button"
                      onClick={() =>
                        onUpdateConnections(
                          connections.filter((c) => c.id !== conn.id)
                        )
                      }
                      aria-label={`Remove ${conn.name}`}
                      className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 cursor-pointer"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  )}
                </div>
              </div>

              <div className="flex flex-col lg:flex-row gap-2.5">
                <input
                  type="url"
                  value={conn.webAppUrl}
                  disabled={!canSyncSheets}
                  onChange={(e) =>
                    onUpdateConnections(
                      connections.map((c) =>
                        c.id === conn.id
                          ? { ...c, webAppUrl: e.target.value }
                          : c
                      )
                    )
                  }
                  placeholder="https://script.google.com/macros/s/AKfycb.../exec"
                  aria-label={`Apps Script Web App URL for ${conn.name}`}
                  className="glass-input flex-1 px-3.5 py-2 text-xs rounded-xl font-mono"
                />
                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <button
                    type="button"
                    disabled={!canSyncSheets || !urlValid || isBusy}
                    onClick={() => void onTestConnection(conn)}
                    className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
                  >
                    Test API
                  </button>
                  <button
                    type="button"
                    disabled={!canSyncSheets || !urlValid || isBusy}
                    onClick={() => void onInitSheets(conn)}
                    className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
                  >
                    Init All Sheets
                  </button>
                  <button
                    type="button"
                    disabled={!canSyncSheets || !urlValid || isBusy}
                    onClick={() => void onPullConnection(conn)}
                    className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
                  >
                    Pull Sheet
                  </button>
                  <button
                    type="button"
                    disabled={!canSyncSheets || !urlValid || isBusy}
                    onClick={() => void onPushConnection(conn)}
                    className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl disabled:opacity-45 flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${isBusy ? 'animate-spin' : ''}`}
                    />
                    Push Sync
                  </button>
                </div>
              </div>

              {conn.lastMessage && (
                <p
                  className={`text-xs ${
                    conn.status === 'error'
                      ? 'text-rose-700'
                      : conn.status === 'connected'
                      ? 'text-emerald-700'
                      : 'text-slate-500'
                  }`}
                >
                  {conn.lastMessage}
                </p>
              )}
            </section>
          );
        })}
      </div>

      {/* Add Another Google Sheet API Connection */}
      {canSyncSheets && (
        <section className="glass-panel rounded-2xl p-5">
          <h2 className="font-display text-sm font-bold text-slate-900">
            Add Another Google Sheet Web App URL
          </h2>
          <p className="text-xs text-slate-500 mt-0.5 mb-3">
            Connect multiple spreadsheets across branches, POPs, or separate annual workbooks
          </p>
          <form
            onSubmit={handleAddConnection}
            className="grid grid-cols-1 sm:grid-cols-4 gap-2.5"
          >
            <input
              type="text"
              required
              value={newConnName}
              onChange={(e) => setNewConnName(e.target.value)}
              placeholder="Sheet label (e.g. Uttara Branch Sheet)"
              className="glass-input px-3 py-2 text-xs rounded-xl"
            />
            <select
              value={newConnTarget}
              onChange={(e) =>
                setNewConnTarget(e.target.value as SheetConnectionTarget)
              }
              className="glass-input px-3 py-2 text-xs rounded-xl"
            >
              <option value="unified">Unified (All Sheets + Tasks + Call Logs)</option>
              <option value="product_collection">Product Collection (Jan–Dec)</option>
              <option value="phone_call">Phone Call (Expired &amp; Lock)</option>
            </select>
            <input
              type="url"
              value={newConnUrl}
              onChange={(e) => setNewConnUrl(e.target.value)}
              placeholder="https://script.google.com/macros/s/.../exec"
              className="glass-input px-3 py-2 text-xs rounded-xl font-mono"
            />
            <button
              type="submit"
              className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl flex items-center justify-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Connection
            </button>
          </form>
        </section>
      )}

      {/* Deployable Google Apps Script Code (.gs / .js) — Always Ready to Copy or Download */}
      <section className="glass-panel rounded-2xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <FileCode2 className="w-5 h-5 text-[#0071e3] shrink-0" />
              <h2 className="font-display text-base font-bold text-slate-900">
                Google Apps Script Deployment Code (Code.gs / .js)
              </h2>
              <span className="font-mono text-[11px] px-2 py-0.5 rounded-md bg-blue-50 text-[#0071e3] border border-blue-200/70">
                {scriptLineCount} lines
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-1">
              Paste this JavaScript / Apps Script directly into Google Sheets → Extensions → Apps Script → Code.gs and deploy as a Web App.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setShowScriptCode((prev) => !prev)}
              className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <Code2 className="w-3.5 h-3.5" />
              {showScriptCode ? 'Hide Code' : 'Show Code'}
            </button>
            <button
              type="button"
              onClick={() => handleDownloadScript('Code.gs')}
              className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              Download Code.gs
            </button>
            <button
              type="button"
              onClick={() => handleDownloadScript('fiberflow-apps-script.js')}
              className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              Download .js
            </button>
            <button
              type="button"
              onClick={handleCopyCode}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              {copiedCode ? (
                <>
                  <Check className="w-3.5 h-3.5" />
                  Copied!
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" />
                  Copy Full Script
                </>
              )}
            </button>
          </div>
        </div>

        {/* Auto-Created Sheets Overview Strip */}
        <div className="flex flex-wrap gap-2">
          {AUTO_CREATED_SHEETS.map((sheet) => (
            <span
              key={sheet.name}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white/80 border border-blue-100 text-[11px] text-slate-700"
            >
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
              <strong className="font-mono text-slate-900">{sheet.name}</strong>
              <span className="text-slate-400">·</span>
              <span className="text-slate-500">{sheet.desc}</span>
            </span>
          ))}
        </div>

        {showScriptCode && (
          <div className="rounded-2xl overflow-hidden border border-slate-800 bg-slate-950 shadow-inner">
            <div className="px-4 py-2 bg-slate-900 border-b border-slate-800 flex items-center justify-between text-[11px] font-mono text-slate-400">
              <span>Code.gs · Google Apps Script (JavaScript)</span>
              <span>doGet · doPost · initSheets · bulkSync · fetchAll</span>
            </div>
            <pre className="p-4 text-sky-100 text-[11px] font-mono overflow-x-auto max-h-[460px] portal-scroll leading-relaxed select-all">
              <code>{GOOGLE_APPS_SCRIPT_CODE}</code>
            </pre>
          </div>
        )}
      </section>
    </div>
  );
};
