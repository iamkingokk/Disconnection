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
  RefreshCw,
  Trash2,
} from 'lucide-react';
import { AppsScriptConnection } from '../types/portal';
import { GOOGLE_APPS_SCRIPT_CODE } from '../services/appsScriptApi';
import { isValidAppsScriptUrl } from '../utils/portalLogic';

interface GoogleSheetApiViewProps {
  connections: AppsScriptConnection[];
  onUpdateConnections: (next: AppsScriptConnection[]) => void;
  onTestConnection: (conn: AppsScriptConnection) => Promise<void>;
  onInitSheets: (conn: AppsScriptConnection) => Promise<void>;
  onPushConnection: (conn: AppsScriptConnection) => Promise<void>;
  onPullConnection: (conn: AppsScriptConnection) => Promise<void>;
  onClearLocalCache?: () => void;
  cachedCounts?: {
    phoneCalls: number;
    tasks: number;
    products: number;
    callLogs: number;
    users?: number;
  };
  busyConnectionId: string | null;
  canSyncSheets: boolean;
  serverEnvGasUrl?: string;
  hasPendingAutoSync?: boolean;
}

const DEPLOY_STEPS = [
  {
    step: '1',
    title: 'Open One Google Sheet',
    detail: 'Open your single master Google Sheet → Extensions → Apps Script.',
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
    title: 'Paste One URL Below',
    detail: 'Paste the /exec URL once → click Test API & Init All Tabs.',
  },
];

const AUTO_CREATED_SHEETS = [
  { name: 'Phone Call', desc: 'Single tab · Row-2 headers (29+ cols)' },
  { name: 'Task List', desc: 'Single tab · Stage 2 caller tasks' },
  { name: 'Jan – Dec (12 Tabs)', desc: 'Monthly Product Collection tabs' },
  { name: 'Call_Logs', desc: 'Monthly agent call history' },
  { name: 'Users & Roles', desc: 'Login Username / Email, Password Hash, roles & permissions' },
  { name: 'Settings', desc: 'Dropdown categories & call reason rules' },
];

export const GoogleSheetApiView: React.FC<GoogleSheetApiViewProps> = ({
  connections,
  onUpdateConnections,
  onTestConnection,
  onInitSheets,
  onPushConnection,
  onPullConnection,
  onClearLocalCache,
  cachedCounts,
  busyConnectionId,
  canSyncSheets,
  serverEnvGasUrl = '',
  hasPendingAutoSync = false,
}) => {
  const [showScriptCode, setShowScriptCode] = useState(true);
  const [copiedCode, setCopiedCode] = useState(false);
  const [copiedVercelUrl, setCopiedVercelUrl] = useState(false);
  const [confirmClearCache, setConfirmClearCache] = useState(false);

  const primaryConn: AppsScriptConnection = connections[0] ?? {
    id: 'conn-unified',
    name: 'SpeedNet Khulna Master Google Sheet (Single Workbook)',
    target: 'unified',
    webAppUrl: '',
    sheetIdOrNote:
      'Single Google Sheet containing Phone Call, Task List, Jan–Dec (Product Collection) & Call_Logs tabs',
    autoSync: true,
    status: 'unconfigured',
    lastMessage:
      'Paste your single deployed Google Apps Script Web App URL here to sync Phone Call, Task List & Jan–Dec Product Collection.',
  };

  const isConnected = primaryConn.status === 'connected';
  const urlValid = isValidAppsScriptUrl(primaryConn.webAppUrl);
  const isBusy = busyConnectionId === primaryConn.id;
  const scriptLineCount = GOOGLE_APPS_SCRIPT_CODE.split('\n').length;

  const updatePrimaryConnection = (patch: Partial<AppsScriptConnection>) => {
    onUpdateConnections([
      {
        ...primaryConn,
        ...patch,
        target: 'unified',
      },
    ]);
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

  const handleDownloadScript = (
    filename: 'Code.gs' | 'speednet-khulna-apps-script.js'
  ) => {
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
            Connect <span className="font-semibold text-slate-800">one single Google Sheet</span> via Google Apps Script Web App URL — it automatically manages{' '}
            <span className="font-mono text-xs font-semibold text-slate-800">Phone Call</span>,{' '}
            <span className="font-mono text-xs font-semibold text-slate-800">Task List</span>, and{' '}
            <span className="font-mono text-xs font-semibold text-slate-800">Jan–Dec Product Collection</span> tabs in the same workbook.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 lg:shrink-0">
          <span
            className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-xl border whitespace-nowrap ${
              isConnected
                ? 'bg-emerald-50/90 text-emerald-800 border-emerald-200/80'
                : 'bg-white/80 text-slate-600 border-blue-200/80'
            }`}
          >
            <span
              className={`h-2 w-2 rounded-full ${
                isConnected ? 'bg-emerald-500' : 'bg-slate-300'
              }`}
            />
            {isConnected ? 'Single Google Sheet Connected' : 'Single Sheet Not Connected'}
          </span>

          <button
            type="button"
            onClick={() => handleDownloadScript('speednet-khulna-apps-script.js')}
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
            How to Deploy in Your Single Google Sheet
          </h2>
          <span className="text-[11px] text-slate-500">
            1 Google Sheet · All tabs auto-created · No server setup required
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

      {/* Single Master Google Sheet Endpoint */}
      <section className="glass-panel rounded-2xl p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
          <div>
            <div className="flex items-center gap-2">
              <Database className="w-4 h-4 text-[#0071e3] shrink-0" />
              <h2 className="font-display text-base font-bold text-slate-900">
                {primaryConn.name}
              </h2>
            </div>
            <p className="text-xs text-slate-500 mt-1">
              Single Workbook Tabs:{' '}
              <span className="font-medium text-slate-700">
                Phone Call + Task List + Jan–Dec (Product Collection) + Call_Logs + Users &amp; Roles
              </span>
              <span className="mx-2 text-slate-300" aria-hidden="true">
                ·
              </span>
              <span
                className={
                  primaryConn.status === 'connected'
                    ? 'text-emerald-700 font-semibold'
                    : primaryConn.status === 'error'
                    ? 'text-rose-700 font-semibold'
                    : 'text-slate-500'
                }
              >
                {primaryConn.status === 'connected'
                  ? 'Connected'
                  : primaryConn.status === 'error'
                  ? 'Connection Error'
                  : 'Not Connected Yet'}
              </span>
              {primaryConn.lastSyncedAt && (
                <>
                  <span className="mx-2 text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <span className="font-mono tabular-nums text-slate-400">
                    Last sync:{' '}
                    {new Date(primaryConn.lastSyncedAt).toLocaleTimeString()}
                  </span>
                </>
              )}
            </p>
          </div>

          <div className="flex items-center gap-3 shrink-0">
            <label className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={primaryConn.autoSync}
                disabled={!canSyncSheets}
                onChange={(e) =>
                  updatePrimaryConnection({ autoSync: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-[#0071e3]"
              />
              Auto-Sync (Every 10s)
            </label>
          </div>
        </div>

        <div className="flex flex-col lg:flex-row gap-2.5">
          <input
            type="url"
            value={primaryConn.webAppUrl}
            disabled={!canSyncSheets}
            onChange={(e) =>
              updatePrimaryConnection({ webAppUrl: e.target.value })
            }
            placeholder="https://script.google.com/macros/s/AKfycb.../exec"
            aria-label={`Apps Script Web App URL for ${primaryConn.name}`}
            className="glass-input flex-1 px-3.5 py-2 text-xs rounded-xl font-mono"
          />
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={!canSyncSheets || !urlValid || isBusy}
              onClick={() => void onTestConnection(primaryConn)}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
            >
              Test API
            </button>
            <button
              type="button"
              disabled={!canSyncSheets || !urlValid || isBusy}
              onClick={() => void onInitSheets(primaryConn)}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
            >
              Init All Tabs
            </button>
            <button
              type="button"
              disabled={!canSyncSheets || !urlValid || isBusy}
              onClick={() => void onPullConnection(primaryConn)}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/85 hover:bg-white border border-blue-200/80 rounded-xl disabled:opacity-45 cursor-pointer whitespace-nowrap"
            >
              Pull Sheet
            </button>
            <button
              type="button"
              disabled={!canSyncSheets || !urlValid || isBusy}
              onClick={() => void onPushConnection(primaryConn)}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl disabled:opacity-45 flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${isBusy ? 'animate-spin' : ''}`}
              />
              Full Sheet Sync
            </button>
          </div>
        </div>

        {/* Auto-Created Tabs inside this Single Google Sheet */}
        <div className="flex flex-wrap gap-2 pt-1">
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

        {primaryConn.lastMessage && (
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs">
            <p
              className={
                primaryConn.status === 'error'
                  ? 'text-rose-700'
                  : primaryConn.status === 'connected'
                  ? 'text-emerald-700'
                  : 'text-slate-500'
              }
            >
              {primaryConn.lastMessage}
            </p>
            {primaryConn.autoSync && urlValid && (
              <span
                className={`text-[11px] font-medium ${
                  hasPendingAutoSync ? 'text-amber-700' : 'text-slate-500'
                }`}
              >
                {hasPendingAutoSync
                  ? '· Changes pending (auto-syncs within 10s)'
                  : '· Auto-sync active (every 10s)'}
              </span>
            )}
          </div>
        )}

        {/* Vercel Permanent Auto-Connect Panel */}
        <div className="rounded-xl bg-blue-50/65 border border-blue-100 px-3.5 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 text-[11px]">
          <div className="min-w-0">
            {serverEnvGasUrl &&
            primaryConn.webAppUrl.trim() === serverEnvGasUrl.trim() ? (
              <p className="text-emerald-800 font-medium">
                <strong>Vercel Permanent Auto-Connect Active:</strong>{' '}
                <code className="font-mono">APPS_SCRIPT_URL</code> is configured
                on the server — every browser, phone, and installed app shortcut
                connects automatically without re-pasting.
              </p>
            ) : serverEnvGasUrl ? (
              <p className="text-slate-700">
                <strong>Vercel Env Detected:</strong> Server has{' '}
                <code className="font-mono">APPS_SCRIPT_URL</code> configured.
                Click to switch to the server&apos;s permanent URL.
              </p>
            ) : (
              <p className="text-slate-700">
                <strong>Vercel Permanent Auto-Connect:</strong> Add{' '}
                <code className="font-mono font-semibold text-slate-900">
                  APPS_SCRIPT_URL
                </code>{' '}
                in Vercel → Project Settings → Environment Variables (with your{' '}
                <code className="font-mono">/exec</code> URL) so Vercel &amp;
                installed app shortcuts never ask to reconnect again.
              </p>
            )}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {serverEnvGasUrl &&
              primaryConn.webAppUrl.trim() !== serverEnvGasUrl.trim() &&
              canSyncSheets && (
                <button
                  type="button"
                  onClick={() =>
                    updatePrimaryConnection({
                      webAppUrl: serverEnvGasUrl,
                      status: 'connected',
                      autoSync: true,
                    })
                  }
                  className="px-3 py-1.5 rounded-lg bg-[#0071e3] hover:bg-[#0062c4] text-white font-semibold cursor-pointer whitespace-nowrap"
                >
                  Use Vercel Env URL
                </button>
              )}
            {urlValid && (
              <button
                type="button"
                onClick={async () => {
                  try {
                    await navigator.clipboard.writeText(primaryConn.webAppUrl.trim());
                    setCopiedVercelUrl(true);
                    setTimeout(() => setCopiedVercelUrl(false), 2000);
                  } catch {
                    // ignore clipboard rejection
                  }
                }}
                className="px-3 py-1.5 rounded-lg bg-white hover:bg-blue-50 border border-blue-200 text-slate-700 font-semibold inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
              >
                {copiedVercelUrl ? (
                  <>
                    <Check className="w-3 h-3 text-emerald-600" />
                    Copied URL
                  </>
                ) : (
                  <>
                    <Copy className="w-3 h-3 text-[#0071e3]" />
                    Copy URL for Vercel
                  </>
                )}
              </button>
            )}
          </div>
        </div>

        {onClearLocalCache && (
          <div className="pt-3 border-t border-blue-100/80 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="text-[11px] text-slate-600">
              <span className="font-semibold text-slate-800">Browser Cache:</span>{' '}
              {cachedCounts
                ? `${cachedCounts.phoneCalls} Phone Call · ${cachedCounts.tasks} Task List · ${cachedCounts.products} Product Collection · ${cachedCounts.callLogs} Call Logs${
                    typeof cachedCounts.users === 'number' ? ` · ${cachedCounts.users} Users` : ''
                  }`
                : 'Stored locally in browser storage'}
              <span className="block sm:inline sm:ml-2 text-slate-400">
                (Clearing cache resets local browser rows only; Google Sheet URL &amp; settings stay saved)
              </span>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              {confirmClearCache ? (
                <>
                  <button
                    type="button"
                    onClick={() => setConfirmClearCache(false)}
                    className="px-3 py-1.5 text-xs font-semibold text-slate-600 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                  >
                    Cancel
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmClearCache(false);
                      onClearLocalCache();
                    }}
                    className="px-3.5 py-1.5 text-xs font-semibold text-white bg-rose-600 hover:bg-rose-700 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    Confirm Clear Cache
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmClearCache(true)}
                  className="px-3.5 py-1.5 text-xs font-semibold text-rose-700 bg-rose-50/85 hover:bg-rose-100 border border-rose-200/80 rounded-xl inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Clear Browser Cache Data
                </button>
              )}
            </div>
          </div>
        )}
      </section>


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
              onClick={() => handleDownloadScript('speednet-khulna-apps-script.js')}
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
