import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowUpDown,
  CalendarClock,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  Lock,
  Megaphone,
  PackageCheck,
  PhoneCall,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  UserCheck,
  X,
} from 'lucide-react';
import {
  MONTHS,
  MonthKey,
  PHONE_CALL_SHEET_HEADERS,
  PhoneCallRecord,
  PhoneCallStatus,
  ProductCollectionRecord,
  RoleDefinition,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  ParsedPhoneCallUpload,
  composeCustomerAddress,
  computeUncalledMonthNoticeSummary,
  createPhoneCallUploadTemplateWorkbook,
  createPhoneCallWorkbook,
  evaluateMarkDoneForReason,
  findDuplicateUsername,
  findProductMatchesByUsername,
  formatBangladeshMobile,
  formatPortalDate,
  formatPortalDateTime,
  getMonthKeyFromDate,
  getNextSerialNumber,
  getPhoneCallMonth,
  getProductEquipmentMicroStatus,
  getVisiblePhoneCallsForUser,
  isEquipmentPending,
  isFollowUpReason,
  isNoResponseReason,
  isPhoneCallUncalled,
  parsePhoneCallUploadSheet,
  sortPhoneCallsByExpDate,
  toHtmlDateInputValue,
} from '../utils/portalLogic';

interface PhoneCallViewProps {
  records: PhoneCallRecord[];
  products?: ProductCollectionRecord[];
  categories: SystemCategories;
  roles: RoleDefinition[];
  activeUser: UserAccount;
  canLogCall: boolean;
  canAddCustomer: boolean;
  canExport: boolean;
  canSync: boolean;
  onLogCall: (
    id: string,
    updates: {
      status: PhoneCallStatus;
      firstCallRemarks: string;
      secondCallRemarks: string;
      reason: string;
      callBy: string;
      lastCalledAt: string;
      followUpDate?: string;
      markDoneToTask?: boolean;
    }
  ) => void;
  onMarkDoneToTask: (id: string) => void;
  onMarkActiveOutside: (id: string) => void;
  onJumpToTaskList: () => void;
  onAddCustomer: (record: PhoneCallRecord) => void;
  onBulkImport: (
    records: PhoneCallRecord[],
    skippedCount: number,
    duplicateUsernames: string[],
    missingRecords: PhoneCallRecord[]
  ) => void;
  onSyncSheets: () => void;
  onClearQueue?: () => Promise<void> | void;
  externalCallRecordId?: string | null;
  onClearExternalCallRecord?: () => void;
  isSyncing: boolean;
}

export const PhoneCallView: React.FC<PhoneCallViewProps> = ({
  records,
  products = [],
  categories,
  roles,
  activeUser,
  canLogCall,
  canAddCustomer,
  canExport,
  canSync,
  onLogCall,
  onMarkDoneToTask,
  onMarkActiveOutside,
  onAddCustomer,
  onBulkImport,
  onSyncSheets,
  onClearQueue,
  externalCallRecordId,
  onClearExternalCallRecord,
  isSyncing,
}) => {
  const [selectedMonth, setSelectedMonth] = useState<MonthKey | 'All'>(() =>
    getMonthKeyFromDate()
  );
  const [statusFilter, setStatusFilter] = useState<'All' | PhoneCallStatus>('All');
  const [reasonFilter, setReasonFilter] = useState('All');
  const [search, setSearch] = useState('');
  const [importFeedback, setImportFeedback] = useState<string>('');
  const [missingCheckList, setMissingCheckList] = useState<PhoneCallRecord[]>([]);

  const [callModalRecord, setCallModalRecord] = useState<PhoneCallRecord | null>(null);
  const [callFormError, setCallFormError] = useState('');
  const [callForm, setCallForm] = useState({
    status: 'Expired' as PhoneCallStatus,
    firstCallRemarks: '',
    secondCallRemarks: '',
    reason: '',
    followUpDate: '',
    callDateTime: new Date().toISOString(),
    markDoneToTask: false,
  });

  // Row-2 Billing Sheet Upload Modal state
  const [uploadModalOpen, setUploadModalOpen] = useState(false);
  const [uploadWorkbook, setUploadWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [uploadFileName, setUploadFileName] = useState('');
  const [headerRowOverride, setHeaderRowOverride] = useState<'auto' | '1' | '2' | '3'>('auto');
  const [uploadError, setUploadError] = useState('');

  const [detailRecord, setDetailRecord] = useState<PhoneCallRecord | null>(null);
  const [clearModalOpen, setClearModalOpen] = useState(false);

  const [addModalOpen, setAddModalOpen] = useState(false);
  const [addError, setAddError] = useState('');
  const [newCustomer, setNewCustomer] = useState({
    custId: '',
    username: '',
    name: '',
    packageName: categories.plans[0] ?? '',
    balance: -850,
    expDate: new Date().toISOString().slice(0, 10),
    mobile: '',
    status: 'Expired' as PhoneCallStatus,
    flatLevel: '',
    house: '',
    road: '',
    area: '',
    district: 'Dhaka',
    thana: '',
    ip: '',
    pop: '',
    group: 'Residential',
    netBill: 850,
    vlanBox: '',
    email: '',
    billCycle: '',
    remarks: '',
  });

  const fileInputRef = useRef<HTMLInputElement>(null);

  const accessScope = useMemo(
    () => getVisiblePhoneCallsForUser(records, activeUser, roles, []),
    [records, activeUser, roles]
  );

  const scopedRecords = accessScope.visibleRecords;

  // Auto-open Log Call modal when jumped here from LiveAlertsBanner ("Call Now" / "Call Again")
  useEffect(() => {
    if (!externalCallRecordId) return;
    const match = records.find(
      (r) => r.id === externalCallRecordId && !r.archivedFromQueue
    );
    if (match) {
      setSelectedMonth(getPhoneCallMonth(match));
      setCallModalRecord(match);
      setCallFormError('');
      setCallForm({
        status: match.status,
        firstCallRemarks: match.firstCallRemarks,
        secondCallRemarks: match.secondCallRemarks,
        reason: match.reason || categories.callReasons[0] || '',
        followUpDate: match.followUpDate || '',
        callDateTime: new Date().toISOString(),
        markDoneToTask: false,
      });
    }
    onClearExternalCallRecord?.();
  }, [externalCallRecordId, records, categories.callReasons, onClearExternalCallRecord]);

  const monthActiveCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const m of MONTHS) map[m] = 0;
    for (const r of scopedRecords) {
      const m = getPhoneCallMonth(r);
      map[m] = (map[m] ?? 0) + 1;
    }
    return map;
  }, [scopedRecords]);

  const uncalledNoticeItems = useMemo(
    () => computeUncalledMonthNoticeSummary(scopedRecords, 2),
    [scopedRecords]
  );

  const totalUncalledPending = useMemo(
    () => uncalledNoticeItems.reduce((sum, item) => sum + item.uncalledCount, 0),
    [uncalledNoticeItems]
  );

  const productMatchesByUsername = useMemo(() => {
    const map = new Map<string, ProductCollectionRecord[]>();
    for (const p of products) {
      const key = p.userId.trim().toLowerCase();
      if (!key) continue;
      const list = map.get(key);
      if (list) {
        list.push(p);
      } else {
        map.set(key, [p]);
      }
    }
    for (const list of map.values()) {
      list.sort((a, b) => MONTHS.indexOf(b.month) - MONTHS.indexOf(a.month));
    }
    return map;
  }, [products]);

  const callModalProductMatches = useMemo(() => {
    if (!callModalRecord) return [];
    return findProductMatchesByUsername(products, callModalRecord.username);
  }, [products, callModalRecord]);

  const monthScopedRecords = useMemo(
    () =>
      scopedRecords.filter((r) =>
        selectedMonth === 'All' ? true : getPhoneCallMonth(r) === selectedMonth
      ),
    [scopedRecords, selectedMonth]
  );

  const reasonCounts = useMemo(() => {
    const byReason: Record<string, number> = {};
    let uncalled = 0;
    for (const reason of categories.callReasons) {
      byReason[reason] = 0;
    }
    for (const r of monthScopedRecords) {
      if (isPhoneCallUncalled(r) || !r.reason.trim()) {
        uncalled += 1;
      }
      if (r.reason.trim()) {
        byReason[r.reason] = (byReason[r.reason] ?? 0) + 1;
      }
    }
    return { all: monthScopedRecords.length, uncalled, byReason };
  }, [monthScopedRecords, categories.callReasons]);

  const counts = useMemo(() => {
    let expired = 0;
    let lock = 0;
    for (const r of monthScopedRecords) {
      if (r.status === 'Expired') expired += 1;
      if (r.status === 'Lock') lock += 1;
    }
    return { all: expired + lock, expired, lock };
  }, [monthScopedRecords]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    const matched = monthScopedRecords
      .filter((r) => (statusFilter === 'All' ? true : r.status === statusFilter))
      .filter((r) => {
        if (reasonFilter === 'All') return true;
        if (reasonFilter === '__UNCALLED__') {
          return isPhoneCallUncalled(r) || !r.reason.trim();
        }
        return r.reason === reasonFilter;
      })
      .filter((r) => {
        if (!q) return true;
        const addr = composeCustomerAddress(r).toLowerCase();
        return (
          r.username.toLowerCase().includes(q) ||
          r.name.toLowerCase().includes(q) ||
          r.custId.toLowerCase().includes(q) ||
          r.mobile.toLowerCase().includes(q) ||
          addr.includes(q) ||
          r.callBy.toLowerCase().includes(q) ||
          r.firstCallRemarks.toLowerCase().includes(q) ||
          r.secondCallRemarks.toLowerCase().includes(q)
        );
      });
    // Strictly sort by Exp Date chronologically (1 -> 2 -> 3 ...)
    return sortPhoneCallsByExpDate(matched);
  }, [monthScopedRecords, statusFilter, reasonFilter, search]);

  const duplicateMatch = useMemo(
    () => findDuplicateUsername(records, newCustomer.username),
    [records, newCustomer.username]
  );

  const openCallModal = (
    rec: PhoneCallRecord,
    promptMessage = '',
    precheckDone = false
  ) => {
    setCallModalRecord(rec);
    setCallFormError(promptMessage);
    setCallForm({
      status: rec.status,
      firstCallRemarks: rec.firstCallRemarks,
      secondCallRemarks: rec.secondCallRemarks,
      reason: rec.reason || '',
      followUpDate: rec.followUpDate || '',
      callDateTime: new Date().toISOString(),
      markDoneToTask: precheckDone || Boolean(rec.doneForTask),
    });
  };

  const handleRequestDone = (row: PhoneCallRecord) => {
    const doneEval = evaluateMarkDoneForReason(
      row.reason,
      row.firstCallRemarks,
      row.secondCallRemarks,
      categories.callReasonRules
    );
    if (!doneEval.allowed) {
      openCallModal(row, doneEval.reasonText, false);
      return;
    }
    onMarkDoneToTask(row.id);
  };

  const isFirstRemarkLocked = Boolean(callModalRecord?.firstCallRemarks.trim());
  const modalEffectiveFirstRemarks = isFirstRemarkLocked
    ? callModalRecord!.firstCallRemarks
    : callForm.firstCallRemarks;
  const modalDoneEval = callModalRecord
    ? evaluateMarkDoneForReason(
        callForm.reason,
        modalEffectiveFirstRemarks,
        callForm.secondCallRemarks,
        categories.callReasonRules
      )
    : null;

  const handleSaveCall = (e: React.FormEvent) => {
    e.preventDefault();
    if (!callModalRecord) return;
    setCallFormError('');

    // Once 1st Call Remarks is saved, it stays locked and cannot be altered
    const lockedFirstRemarks = callModalRecord.firstCallRemarks.trim()
      ? callModalRecord.firstCallRemarks
      : callForm.firstCallRemarks.trim();
    const trimmedSecond = callForm.secondCallRemarks.trim();

    if (!callForm.reason.trim()) {
      setCallFormError('Please select a Call Reason before saving.');
      return;
    }
    if (!lockedFirstRemarks && !trimmedSecond) {
      setCallFormError(
        'Please enter 1st or 2nd Call Remarks before saving this call.'
      );
      return;
    }
    if (isFollowUpReason(callForm.reason) && !callForm.followUpDate) {
      setCallFormError(
        'Please select a Follow-Up Date so the office receives the reminder on that date.'
      );
      return;
    }

    const doneCheck = evaluateMarkDoneForReason(
      callForm.reason,
      lockedFirstRemarks,
      trimmedSecond,
      categories.callReasonRules
    );
    if (callForm.markDoneToTask && !doneCheck.allowed) {
      setCallFormError(doneCheck.reasonText);
      return;
    }

    // Call Date & Time is strictly locked to current system timestamp (cannot be modified)
    const calledAtIso = new Date().toISOString();

    onLogCall(callModalRecord.id, {
      status: callForm.status,
      firstCallRemarks: lockedFirstRemarks,
      secondCallRemarks: trimmedSecond,
      reason: callForm.reason,
      callBy: activeUser.name,
      lastCalledAt: calledAtIso,
      followUpDate: isFollowUpReason(callForm.reason)
        ? formatPortalDate(callForm.followUpDate)
        : undefined,
      markDoneToTask:
        doneCheck.allowed && callForm.markDoneToTask && !callModalRecord.doneForTask,
    });
    setCallModalRecord(null);
  };

  const handleCreateCustomer = (e: React.FormEvent) => {
    e.preventDefault();
    setAddError('');
    if (!newCustomer.username.trim() || !newCustomer.name.trim() || !newCustomer.mobile.trim()) {
      setAddError('Username, Name, and Mobile are required.');
      return;
    }
    const existing = findDuplicateUsername(records, newCustomer.username);
    if (existing) {
      setAddError(
        `Duplicate Username detected: "${existing.username}" already exists (SN #${existing.sn}, ${existing.name}, Status: ${existing.status}).`
      );
      return;
    }

    const nextSn = getNextSerialNumber(records);
    const composedAddress = composeCustomerAddress({
      flatLevel: newCustomer.flatLevel,
      house: newCustomer.house,
      road: newCustomer.road,
      area: newCustomer.area,
      thana: newCustomer.thana,
      district: newCustomer.district,
    });

    const formattedExpDate = formatPortalDate(newCustomer.expDate);

    const record: PhoneCallRecord = {
      id: `call-${Date.now()}`,
      sn: nextSn,
      custId: newCustomer.custId.trim() || `CID-${10600 + nextSn}`,
      username: newCustomer.username.trim(),
      name: newCustomer.name.trim(),
      packageName: newCustomer.packageName,
      balance: Number(newCustomer.balance) || 0,
      expDate: formattedExpDate,
      month: getPhoneCallMonth({ expDate: formattedExpDate }),
      lastLogout: '',
      mobile: formatBangladeshMobile(newCustomer.mobile),
      created: formatPortalDate(new Date()),
      status: newCustomer.status,
      flatLevel: newCustomer.flatLevel.trim(),
      house: newCustomer.house.trim(),
      road: newCustomer.road.trim(),
      area: newCustomer.area.trim(),
      ip: newCustomer.ip.trim(),
      pop: newCustomer.pop.trim(),
      group: newCustomer.group.trim(),
      netBill: Number(newCustomer.netBill) || 0,
      vlanBox: newCustomer.vlanBox.trim(),
      nid: '',
      email: newCustomer.email.trim(),
      discount: 0,
      billCycle: newCustomer.billCycle.trim(),
      remarks: newCustomer.remarks.trim(),
      dob: '',
      usedMonths: 0,
      district: newCustomer.district.trim(),
      thana: newCustomer.thana.trim(),
      address: composedAddress || 'Address not specified',
      callBy: '',
      firstCallRemarks: '',
      secondCallRemarks: '',
      reason: '',
    };

    onAddCustomer(record);
    setAddModalOpen(false);
    setNewCustomer((prev) => ({
      ...prev,
      custId: '',
      username: '',
      name: '',
      mobile: '',
      flatLevel: '',
      house: '',
      road: '',
      area: '',
      remarks: '',
    }));
  };

  const handleExportExcel = () => {
    const wb = createPhoneCallWorkbook(filteredRecords);
    const suffix = statusFilter === 'All' ? 'All' : statusFilter;
    XLSX.writeFile(
      wb,
      `Phone_Call_${suffix}_${new Date().toISOString().slice(0, 10)}.xlsx`
    );
  };

  const parsedUpload: ParsedPhoneCallUpload | null = useMemo(() => {
    if (!uploadWorkbook) return null;
    const forcedIndex =
      headerRowOverride === 'auto' ? undefined : Number(headerRowOverride) - 1;
    return parsePhoneCallUploadSheet(uploadWorkbook, records, forcedIndex);
  }, [uploadWorkbook, records, headerRowOverride]);

  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadError('');
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data);
      setUploadWorkbook(workbook);
      setUploadFileName(file.name);
      setHeaderRowOverride('auto');
      setUploadModalOpen(true);
    } catch {
      setUploadError(
        'Could not read file. Upload a valid .xlsx, .xls, or .csv billing sheet.'
      );
    } finally {
      e.target.value = '';
    }
  };

  const handleConfirmUploadImport = () => {
    if (!parsedUpload) return;

    const scopedMissing = parsedUpload.missingFromUpload;

    if (scopedMissing.length > 0) {
      setMissingCheckList(scopedMissing);
    }

    onBulkImport(
      parsedUpload.imported,
      parsedUpload.skippedDuplicates,
      parsedUpload.duplicateUsernames,
      scopedMissing
    );

    const parts: string[] = [
      `Row ${parsedUpload.headerRowNumber} mapped (${parsedUpload.matchedHeaders.length} cols)`,
      `Imported ${parsedUpload.imported.length} Expired/Lock`,
    ];
    if (parsedUpload.skippedNonEligibleStatus > 0) {
      parts.push(
        `Skipped ${parsedUpload.skippedNonEligibleStatus} non-Expired/Lock row(s)`
      );
    }
    if (parsedUpload.skippedDuplicates > 0) {
      parts.push(
        `Blocked ${parsedUpload.skippedDuplicates} duplicate(s) (not updated)`
      );
    }
    if (scopedMissing.length > 0) {
      parts.push(
        `${scopedMissing.length} existing subscriber(s) missing from upload — verify in billing software`
      );
    }
    setImportFeedback(parts.join(' · '));
    setUploadModalOpen(false);
    setUploadWorkbook(null);
    setUploadFileName('');
  };

  const handleDownloadUploadTemplate = () => {
    const wb = createPhoneCallUploadTemplateWorkbook();
    XLSX.writeFile(wb, 'Phone_Call_Upload_Template_Row2.xlsx');
  };

  return (
    <div className="space-y-5">
      {/* Top Single-Line Notice Board Ticker (Uncalled Calls Pending by Month) */}
      <section
        aria-label="Uncalled Calls Notice Board"
        className={`glass-panel rounded-2xl px-3.5 py-2.5 flex items-center gap-3 overflow-hidden border ${
          totalUncalledPending > 0
            ? 'border-amber-300/90 bg-amber-50/85'
            : 'border-emerald-200/80 bg-emerald-50/75'
        }`}
      >
        <div
          className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl text-[11px] font-bold shrink-0 whitespace-nowrap ${
            totalUncalledPending > 0
              ? 'bg-amber-600 text-white'
              : 'bg-emerald-600 text-white'
          }`}
        >
          <Megaphone className="w-3.5 h-3.5" />
          <span>Notice Board</span>
          <span className="font-mono tabular-nums opacity-90">
            ({totalUncalledPending})
          </span>
        </div>

        {uncalledNoticeItems.length > 0 ? (
          <div className="flex-1 min-w-0 overflow-hidden">
            <div className="animate-notice-marquee items-center gap-8 whitespace-nowrap">
              {uncalledNoticeItems.map((item) => (
                <button
                  key={item.month}
                  type="button"
                  onClick={() => {
                    setSelectedMonth(item.month);
                    setReasonFilter('__UNCALLED__');
                  }}
                  title={`Click to view uncalled subscribers in ${item.fullMonthName}`}
                  className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-950 hover:text-[#0071e3] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <span className="h-1.5 w-1.5 rounded-full bg-amber-500 shrink-0" />
                  <span>
                    {item.fullMonthName} Month: left {item.uncalledCount} Call
                  </span>
                </button>
              ))}
            </div>
          </div>
        ) : (
          <p className="text-xs font-medium text-emerald-900 truncate">
            All active subscribers have been called — 0 uncalled calls remaining.
          </p>
        )}
      </section>

      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            Phone Call Desk
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Expired &amp; Lock subscriber outreach · Auto-stamped Call By ({activeUser.name}) · Duplicate Username Guard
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
          {records.length > 0 && canAddCustomer && onClearQueue && (
            <button
              type="button"
              onClick={() => setClearModalOpen(true)}
              disabled={isSyncing}
              className="px-3.5 py-2 text-xs font-semibold text-rose-700 bg-rose-50/85 hover:bg-rose-100/90 border border-rose-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer disabled:opacity-60"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Clear Cache
            </button>
          )}
          {canAddCustomer && (
            <>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleFileImport}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => {
                  setUploadError('');
                  setUploadModalOpen(true);
                }}
                className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5 text-[#0071e3]" />
                Upload Sheet (Row 2)
              </button>
            </>
          )}
          {canExport && (
            <button
              type="button"
              onClick={handleExportExcel}
              title="Exports Excel with 1st row blank, 2nd row header, and data starting on row 3"
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              Export Excel
            </button>
          )}
          {canAddCustomer && (
            <button
              type="button"
              onClick={() => {
                setAddError('');
                setAddModalOpen(true);
              }}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
            >
              <Plus className="w-4 h-4" />
              Add Customer
            </button>
          )}
        </div>
      </div>

      {importFeedback && (
        <div className="glass-panel rounded-xl px-4 py-2.5 flex items-center justify-between text-xs text-slate-700">
          <span>{importFeedback}</span>
          <button
            type="button"
            onClick={() => setImportFeedback('')}
            aria-label="Dismiss import message"
            className="text-slate-400 hover:text-slate-700 cursor-pointer"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Missing-from-Upload / Not-Updated Subscribers Reconciliation Alert */}
      {missingCheckList.length > 0 && (
        <section className="glass-panel rounded-2xl border border-amber-300/80 bg-amber-50/75 p-4 space-y-3">
          <div className="flex flex-wrap items-start justify-between gap-2">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
              <div>
                <h2 className="text-xs font-bold text-amber-950">
                  Not Updated / Missing in Latest Upload ({missingCheckList.length} subscriber
                  {missingCheckList.length === 1 ? '' : 's'}) — Please Check Billing Software
                </h2>
                <p className="text-[11px] text-amber-800 mt-0.5">
                  These existing Expired/Lock subscribers did not appear in the newly uploaded sheet. They may have become Active (paid) or were missed in the billing export.
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setMissingCheckList([])}
              className="text-xs font-medium text-amber-700 hover:text-amber-950 cursor-pointer"
            >
              Dismiss All
            </button>
          </div>

          <div className="divide-y divide-amber-200/70 rounded-xl bg-white/85 border border-amber-200/70 max-h-56 overflow-y-auto portal-scroll">
            {missingCheckList.map((item) => (
              <div
                key={item.id}
                className="px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 text-xs"
              >
                <div className="min-w-0">
                  <span className="font-semibold text-slate-900">
                    {item.name}
                  </span>{' '}
                  <span className="font-mono text-[11px] text-slate-500">
                    (@{item.username} · Cust ID: {item.custId} · Exp: {formatPortalDate(item.expDate) || '—'})
                  </span>
                </div>
                <div className="flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      onMarkActiveOutside(item.id);
                      setMissingCheckList((prev) =>
                        prev.filter((x) => x.id !== item.id)
                      );
                    }}
                    className="px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-600 hover:bg-emerald-700 rounded-lg inline-flex items-center gap-1 cursor-pointer"
                  >
                    <UserCheck className="w-3 h-3" />
                    Verified Active (Remove)
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setMissingCheckList((prev) =>
                        prev.filter((x) => x.id !== item.id)
                      )
                    }
                    className="px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 rounded-lg cursor-pointer"
                  >
                    Keep in Queue
                  </button>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}

      {/* Monthly Phone Call Tabs (Jan - Dec) */}
      <div
        role="tablist"
        aria-label="Phone call monthly tabs"
        className="glass-panel rounded-2xl p-2 flex items-center gap-1 overflow-x-auto portal-scroll"
      >
        <button
          type="button"
          role="tab"
          aria-selected={selectedMonth === 'All'}
          onClick={() => setSelectedMonth('All')}
          className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 cursor-pointer ${
            selectedMonth === 'All'
              ? 'bg-[#0071e3] text-white shadow-sm'
              : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
          }`}
        >
          All Months ({scopedRecords.length})
        </button>
        {MONTHS.map((m) => {
          const active = selectedMonth === m;
          const cnt = monthActiveCounts[m] ?? 0;
          return (
            <button
              key={m}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setSelectedMonth(m)}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all whitespace-nowrap shrink-0 flex items-center gap-1.5 cursor-pointer ${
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

      {/* Call Reason Filter Button Bar (Directly below All Months tabs) */}
      <div
        role="group"
        aria-label="Filter by Call Reason"
        className="glass-panel rounded-2xl p-2 flex flex-wrap items-center gap-1.5"
      >
        <button
          type="button"
          onClick={() => setReasonFilter('All')}
          aria-pressed={reasonFilter === 'All'}
          className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all whitespace-nowrap cursor-pointer flex items-center gap-1.5 ${
            reasonFilter === 'All'
              ? 'bg-[#0071e3] text-white shadow-sm'
              : 'bg-white/75 text-slate-600 hover:bg-blue-50 hover:text-slate-900 border border-blue-100/80'
          }`}
        >
          <span>All Reasons</span>
          <span
            className={`font-mono text-[11px] tabular-nums ${
              reasonFilter === 'All' ? 'text-blue-100' : 'text-slate-400'
            }`}
          >
            {reasonCounts.all}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setReasonFilter('__UNCALLED__')}
          aria-pressed={reasonFilter === '__UNCALLED__'}
          className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all whitespace-nowrap cursor-pointer flex items-center gap-1.5 ${
            reasonFilter === '__UNCALLED__'
              ? 'bg-amber-600 text-white shadow-sm'
              : 'bg-amber-50/85 text-amber-900 hover:bg-amber-100 border border-amber-200/80'
          }`}
        >
          <span>Uncalled</span>
          <span
            className={`font-mono text-[11px] tabular-nums ${
              reasonFilter === '__UNCALLED__' ? 'text-amber-100' : 'text-amber-700'
            }`}
          >
            {reasonCounts.uncalled}
          </span>
        </button>

        {categories.callReasons.map((reason) => {
          const active = reasonFilter === reason;
          const cnt = reasonCounts.byReason[reason] ?? 0;
          return (
            <button
              key={reason}
              type="button"
              onClick={() => setReasonFilter(reason)}
              aria-pressed={active}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all whitespace-nowrap cursor-pointer flex items-center gap-1.5 ${
                active
                  ? 'bg-[#0071e3] text-white shadow-sm'
                  : 'bg-white/75 text-slate-600 hover:bg-blue-50 hover:text-slate-900 border border-blue-100/80'
              }`}
            >
              <span>{reason}</span>
              <span
                className={`font-mono text-[11px] tabular-nums ${
                  active ? 'text-blue-100' : cnt > 0 ? 'text-[#0071e3]' : 'text-slate-400'
                }`}
              >
                {cnt}
              </span>
            </button>
          );
        })}
      </div>

      {/* Filter Bar: Expired / Lock Segmented Control + Search */}
      <div className="glass-panel rounded-2xl p-3.5 flex flex-col lg:flex-row lg:items-center gap-3">
        {/* Segmented Status Filter */}
        <div
          role="group"
          aria-label="Filter by account status"
          className="inline-flex items-center p-1 rounded-xl bg-blue-50/80 border border-blue-100/80 shrink-0 self-start"
        >
          {(
            [
              { id: 'All', label: `All (${counts.all})` },
              { id: 'Expired', label: `Expired (${counts.expired})` },
              { id: 'Lock', label: `Lock (${counts.lock})` },
            ] as const
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => setStatusFilter(tab.id)}
              aria-pressed={statusFilter === tab.id}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded-lg transition-all whitespace-nowrap cursor-pointer ${
                statusFilter === tab.id
                  ? 'bg-white text-[#0071e3] shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        {/* Live Search */}
        <div className="relative flex-1 min-w-[220px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search Username, Name, Cust ID, Mobile, Address, Call Remarks..."
            aria-label="Search phone call records"
            className="glass-input w-full pl-9 pr-3 py-2 text-xs rounded-xl text-slate-800 placeholder:text-slate-400"
          />
        </div>
      </div>

      {/* Phone Call Data Grid */}
      <div className="glass-panel rounded-2xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span className="font-medium text-slate-700 tabular-nums">
            Showing {filteredRecords.length} active subscriber
            {filteredRecords.length === 1 ? '' : 's'} ({selectedMonth})
            <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
            Completed calls move to Task List &amp; clear from this sheet
          </span>
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#0071e3] bg-blue-50/90 px-2.5 py-0.5 rounded-full">
            <ArrowUpDown className="w-3 h-3" />
            Sorted by Exp Date (1 → 31 Serial)
          </span>
        </div>

        <div className="overflow-x-auto portal-scroll">
          <table className="w-full text-left border-collapse min-w-[1440px]">
            <thead>
              <tr className="border-b border-slate-200/80 bg-white/60 text-[11px] font-semibold text-slate-600">
                <th className="py-3 px-3 whitespace-nowrap">Call By</th>
                <th className="py-3 px-3 whitespace-nowrap">SN</th>
                <th className="py-3 px-3 whitespace-nowrap">Cust ID</th>
                <th className="py-3 px-3 whitespace-nowrap">Username</th>
                <th className="py-3 px-3 whitespace-nowrap">Name</th>
                <th className="py-3 px-3 whitespace-nowrap">Mobile</th>
                <th className="py-3 px-3 text-right whitespace-nowrap">Balance</th>
                <th className="py-3 px-3 whitespace-nowrap">EXP Date</th>
                <th className="py-3 px-3 whitespace-nowrap">Address</th>
                <th className="py-3 px-3 whitespace-nowrap">Status</th>
                <th className="py-3 px-3 whitespace-nowrap">1st Call Remarks</th>
                <th className="py-3 px-3 whitespace-nowrap">2nd Call Remarks</th>
                <th className="py-3 px-3 whitespace-nowrap">Reason</th>
                <th className="py-3 px-3 text-center whitespace-nowrap">Done → Task</th>
                <th className="py-3 px-3 text-right whitespace-nowrap sticky right-0 bg-white/95 backdrop-blur-md border-l border-slate-200/80 shadow-[-8px_0_16px_-12px_rgba(15,23,42,0.14)]">
                  Actions
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200/50 text-xs">
              {filteredRecords.length === 0 ? (
                <tr>
                  <td colSpan={15} className="py-12 px-6 text-center">
                    <p className="text-sm font-semibold text-slate-700">
                      No matching Expired or Lock subscribers
                    </p>
                    <p className="text-xs text-slate-500 mt-1">
                      Try clearing your search query or switching status filter.
                    </p>
                  </td>
                </tr>
              ) : (
                filteredRecords.map((row) => {
                  const addr = composeCustomerAddress(row);
                  const productMatches =
                    productMatchesByUsername.get(row.username.trim().toLowerCase()) ?? [];
                  const equipStatus = getProductEquipmentMicroStatus(productMatches);
                  return (
                    <tr
                      key={row.id}
                      className="hover:bg-blue-50/45 transition-colors align-middle"
                    >
                      <td className="py-2.5 px-3 font-medium text-slate-800 whitespace-nowrap">
                        {row.callBy || <span className="text-slate-400">Unassigned</span>}
                      </td>
                      <td className="py-2.5 px-3 font-mono tabular-nums text-slate-500">
                        {row.sn}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600 whitespace-nowrap">
                        {row.custId}
                      </td>
                      <td className="py-2.5 px-3 whitespace-nowrap">
                        <div className="flex flex-col items-start gap-0.5">
                          <span className="font-mono font-semibold text-slate-900">
                            {row.username}
                          </span>
                          {equipStatus && (
                            <span
                              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-semibold leading-none ${
                                equipStatus.hasCollected
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200/80'
                                  : 'bg-amber-50 text-amber-800 border border-amber-200/80'
                              }`}
                            >
                              {equipStatus.label}
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">
                        {row.name}
                      </td>
                      <td className="py-2.5 px-3 font-mono tabular-nums text-slate-700 whitespace-nowrap">
                        {row.mobile}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                          row.balance < 0 ? 'text-rose-700' : 'text-emerald-700'
                        }`}
                      >
                        {row.balance.toLocaleString()}
                      </td>
                      <td className="py-2.5 px-3 text-slate-700 whitespace-nowrap">
                        {formatPortalDate(row.expDate) || '—'}
                      </td>
                      <td
                        className="py-2.5 px-3 text-slate-600 max-w-[210px] truncate"
                        title={addr}
                      >
                        {addr}
                      </td>
                      <td className="py-2.5 px-3 whitespace-nowrap">
                        <span
                          className={`font-semibold ${
                            row.status === 'Lock'
                              ? 'text-rose-700'
                              : 'text-amber-700'
                          }`}
                        >
                          {row.status}
                        </span>
                      </td>
                      <td
                        className="py-2.5 px-3 text-slate-700 max-w-[180px] truncate"
                        title={row.firstCallRemarks}
                      >
                        {row.firstCallRemarks || '—'}
                      </td>
                      <td
                        className="py-2.5 px-3 text-slate-700 max-w-[180px] truncate"
                        title={row.secondCallRemarks}
                      >
                        {row.secondCallRemarks || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-slate-700 whitespace-nowrap">
                        <div className="flex flex-col gap-0.5">
                          <span>{row.reason || '—'}</span>
                          {row.needsRecall && isNoResponseReason(row.reason) && (
                            <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-amber-700">
                              <RotateCcw className="w-3 h-3" />
                              Call Again
                            </span>
                          )}
                          {isFollowUpReason(row.reason) &&
                            row.followUpDate &&
                            !row.followUpResolved && (
                              <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-rose-700">
                                <CalendarClock className="w-3 h-3" />
                                Follow-up: {formatPortalDate(row.followUpDate)}
                              </span>
                            )}
                        </div>
                      </td>
                      <td className="py-2 px-3 text-center whitespace-nowrap">
                        {(() => {
                          const frontDoneEval = evaluateMarkDoneForReason(
                            row.reason,
                            row.firstCallRemarks,
                            row.secondCallRemarks,
                            categories.callReasonRules
                          );
                          const isFrontReasonLocked =
                            Boolean(row.reason.trim()) && !frontDoneEval.allowed;
                          return (
                            <button
                              type="button"
                              disabled={!canLogCall || isFrontReasonLocked}
                              onClick={() => handleRequestDone(row)}
                              aria-label={`Mark ${row.username} done and move to Task List`}
                              title={
                                isFrontReasonLocked
                                  ? frontDoneEval.reasonText
                                  : 'Mark Done (✓) — moves subscriber to Task List and removes from Phone Call queue'
                              }
                              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold border transition-colors ${
                                isFrontReasonLocked
                                  ? 'bg-slate-100 text-slate-400 border-slate-200 cursor-not-allowed'
                                  : 'text-slate-600 bg-white/90 hover:bg-emerald-50 hover:text-emerald-700 border-slate-200 hover:border-emerald-300 cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed'
                              }`}
                            >
                              {isFrontReasonLocked ? (
                                <Lock className="w-3 h-3" />
                              ) : (
                                <CheckCircle2 className="w-3.5 h-3.5" />
                              )}
                              {isFrontReasonLocked ? 'Step Locked' : 'Done'}
                            </button>
                          );
                        })()}
                      </td>
                      <td className="py-2 px-3 text-right whitespace-nowrap sticky right-0 bg-white/95 backdrop-blur-md border-l border-slate-200/80 shadow-[-8px_0_16px_-12px_rgba(15,23,42,0.14)]">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => setDetailRecord(row)}
                            aria-label={`Inspect 29-column profile for ${row.username}`}
                            className="p-1.5 rounded-lg text-slate-500 hover:text-slate-900 hover:bg-slate-100 transition-colors cursor-pointer"
                          >
                            <Eye className="w-3.5 h-3.5" />
                          </button>
                          {canLogCall && (
                            <button
                              type="button"
                              onClick={() => openCallModal(row)}
                              aria-label={`Log call for ${row.username}`}
                              className="px-2.5 py-1.5 rounded-lg text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] transition-colors inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                            >
                              <PhoneCall className="w-3 h-3" />
                              Log Call
                            </button>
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

      {/* Log Call Modal */}
      {callModalRecord && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label={`Log phone call for ${callModalRecord.username}`}
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-2xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between shrink-0">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900">
                  Log Phone Call
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  {callModalRecord.name} ·{' '}
                  <span className="font-mono">{callModalRecord.username}</span> ·{' '}
                  <span className="font-mono">{callModalRecord.mobile}</span>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setCallModalRecord(null)}
                aria-label="Close log call dialog"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form
              onSubmit={handleSaveCall}
              className="p-6 overflow-y-auto portal-scroll space-y-4"
            >
              {callFormError && (
                <div
                  role="alert"
                  className="rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2.5 text-xs font-medium text-rose-700 flex items-center gap-2"
                >
                  <AlertTriangle className="w-4 h-4 shrink-0" />
                  <span>{callFormError}</span>
                </div>
              )}

              {/* Subscriber Overview Card (13 Core Billing Fields) */}
              <div className="rounded-2xl bg-slate-50/85 border border-slate-200/80 p-3.5 space-y-2.5">
                <p className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  Subscriber Summary
                </p>
                <div className="grid grid-cols-2 sm:grid-cols-3 gap-x-4 gap-y-2 text-xs">
                  {(
                    [
                      ['SN', callModalRecord.sn],
                      ['Cust ID', callModalRecord.custId],
                      ['Username', callModalRecord.username],
                      ['Name', callModalRecord.name],
                      ['Package', callModalRecord.packageName],
                      ['Balance', callModalRecord.balance],
                      ['Exp Date', formatPortalDate(callModalRecord.expDate)],
                      ['Last Logout', formatPortalDate(callModalRecord.lastLogout)],
                      ['Mobile', callModalRecord.mobile],
                      ['Created', formatPortalDate(callModalRecord.created)],
                      ['Status', callModalRecord.status],
                      ['House', callModalRecord.house],
                      ['POP', callModalRecord.pop],
                    ] as const
                  ).map(([label, val]) => (
                    <div key={label} className="min-w-0">
                      <span className="block text-[10px] text-slate-400">{label}</span>
                      <span className="block font-medium text-slate-800 truncate" title={String(val ?? '')}>
                        {val === '' || val === undefined ? '—' : String(val)}
                      </span>
                    </div>
                  ))}
                </div>
              </div>

              {/* Matched Product Collection Record(s) across Jan-Dec Sheets */}
              {callModalProductMatches.length > 0 && (
                <div className="rounded-2xl bg-emerald-50/75 border border-emerald-200/90 p-3.5 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5 text-xs font-bold text-emerald-950">
                      <PackageCheck className="w-4 h-4 text-emerald-600 shrink-0" />
                      <span>
                        Product Collection Match Found ({callModalProductMatches.length} sheet{' '}
                        {callModalProductMatches.length === 1 ? 'entry' : 'entries'})
                      </span>
                    </div>
                    {(() => {
                      const micro = getProductEquipmentMicroStatus(callModalProductMatches);
                      return micro ? (
                        <span
                          className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                            micro.hasCollected
                              ? 'bg-emerald-600 text-white'
                              : 'bg-amber-500 text-white'
                          }`}
                        >
                          {micro.label}
                        </span>
                      ) : null;
                    })()}
                  </div>

                  <div className="space-y-2">
                    {callModalProductMatches.map((prod) => {
                      const onuDone = !isEquipmentPending(prod.onu);
                      const fiberDone = !isEquipmentPending(prod.fiber);
                      const tjDone = !isEquipmentPending(prod.tj);
                      return (
                        <div
                          key={prod.id}
                          className="rounded-xl bg-white/90 border border-emerald-200/70 p-3 grid grid-cols-2 sm:grid-cols-3 gap-x-4 gap-y-2 text-xs"
                        >
                          <div>
                            <span className="block text-[10px] text-slate-400">
                              Sheet Month / Status
                            </span>
                            <span className="font-semibold text-slate-900">
                              {prod.month} ·{' '}
                              {onuDone && fiberDone
                                ? 'Equipment Collected'
                                : onuDone || fiberDone
                                ? 'Partially Collected'
                                : 'Collection Pending'}
                            </span>
                          </div>
                          <div>
                            <span className="block text-[10px] text-slate-400">
                              Reason for Leaving
                            </span>
                            <span className="font-medium text-slate-800">
                              {prod.reasonForLeaving || '—'}
                            </span>
                          </div>
                          <div>
                            <span className="block text-[10px] text-slate-400">
                              Open Date
                            </span>
                            <span className="font-medium text-slate-800">
                              {formatPortalDate(prod.openingDate) || '—'}
                            </span>
                          </div>
                          <div>
                            <span className="block text-[10px] text-slate-400">ONU</span>
                            <span
                              className={`font-semibold ${
                                onuDone ? 'text-emerald-700' : 'text-amber-700'
                              }`}
                            >
                              {prod.onu || 'Pending'}
                            </span>
                          </div>
                          <div>
                            <span className="block text-[10px] text-slate-400">Fiber</span>
                            <span
                              className={`font-semibold ${
                                fiberDone ? 'text-emerald-700' : 'text-amber-700'
                              }`}
                            >
                              {prod.fiber || 'Pending'}
                            </span>
                          </div>
                          <div>
                            <span className="block text-[10px] text-slate-400">TJ</span>
                            <span
                              className={`font-semibold ${
                                tjDone ? 'text-emerald-700' : 'text-amber-700'
                              }`}
                            >
                              {prod.tj || 'Pending'}
                            </span>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Call By (Active Account)
                  </label>
                  <input
                    type="text"
                    readOnly
                    value={activeUser.name}
                    className="w-full px-3 py-2 text-xs rounded-xl bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Account Status
                  </label>
                  <select
                    value={callForm.status}
                    onChange={(e) =>
                      setCallForm({
                        ...callForm,
                        status: e.target.value as PhoneCallStatus,
                      })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    <option value="Expired">Expired</option>
                    <option value="Lock">Lock</option>
                  </select>
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between gap-2 mb-1">
                  <label className="block text-xs font-medium text-slate-700">
                    1st Call Remarks
                  </label>
                  {isFirstRemarkLocked && (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-semibold bg-amber-50 text-amber-800 border border-amber-200/80">
                      <Lock className="w-2.5 h-2.5" />
                      Locked after 1st Save
                    </span>
                  )}
                </div>
                <textarea
                  rows={2}
                  readOnly={isFirstRemarkLocked}
                  tabIndex={isFirstRemarkLocked ? -1 : undefined}
                  aria-readonly={isFirstRemarkLocked}
                  value={modalEffectiveFirstRemarks}
                  onChange={(e) => {
                    if (isFirstRemarkLocked) return;
                    setCallForm({ ...callForm, firstCallRemarks: e.target.value });
                  }}
                  placeholder="Enter summary of 1st call outcome..."
                  className={`w-full px-3 py-2 text-xs rounded-xl resize-none ${
                    isFirstRemarkLocked
                      ? 'bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed'
                      : 'glass-input'
                  }`}
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  2nd Call Remarks
                </label>
                <textarea
                  rows={2}
                  value={callForm.secondCallRemarks}
                  onChange={(e) =>
                    setCallForm({ ...callForm, secondCallRemarks: e.target.value })
                  }
                  placeholder="Enter follow-up 2nd call notes (if applicable)..."
                  className="glass-input w-full px-3 py-2 text-xs rounded-xl resize-none"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Reason *
                  </label>
                  <select
                    required
                    value={callForm.reason}
                    onChange={(e) =>
                      setCallForm({ ...callForm, reason: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    <option value="">Select Reason</option>
                    {categories.callReasons.map((r) => (
                      <option key={r} value={r}>
                        {r}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Call Date &amp; Time (Locked)
                  </label>
                  <div className="relative">
                    <input
                      type="text"
                      readOnly
                      tabIndex={-1}
                      aria-readonly="true"
                      value={formatPortalDateTime(callForm.callDateTime)}
                      className="w-full pl-3 pr-8 py-2 text-xs rounded-xl bg-slate-100/90 border border-slate-200/80 text-slate-600 cursor-not-allowed font-mono"
                    />
                    <Lock className="w-3.5 h-3.5 text-slate-400 absolute right-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  </div>
                </div>
              </div>

              {isNoResponseReason(callForm.reason) && (
                <div className="rounded-xl bg-amber-50/85 border border-amber-200 px-3.5 py-2.5 text-xs text-amber-900 flex items-start gap-2">
                  <RotateCcw className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                  <span>
                    <strong>No Response Selected:</strong> A persistent{' '}
                    <strong>Call Again</strong> alert &amp; notification will be sent to{' '}
                    <strong>{activeUser.name}</strong> until this subscriber is called again.
                  </span>
                </div>
              )}

              {isFollowUpReason(callForm.reason) && (
                <div className="rounded-xl bg-rose-50/80 border border-rose-200 p-3.5 space-y-2">
                  <label className="block text-xs font-semibold text-rose-900">
                    Follow-Up Call Date *
                  </label>
                  <input
                    type="date"
                    required
                    value={toHtmlDateInputValue(callForm.followUpDate)}
                    onChange={(e) =>
                      setCallForm({ ...callForm, followUpDate: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                  <p className="text-[11px] text-rose-700">
                    On this date, both <strong>{activeUser.name}</strong> and team members will receive a persistent web notification until the follow-up call is placed.
                  </p>
                </div>
              )}

              {!callModalRecord.doneForTask && (
                <label
                  className={`flex items-start gap-2.5 p-3 rounded-xl border ${
                    modalDoneEval?.allowed
                      ? 'bg-emerald-50/70 border-emerald-200/70 cursor-pointer'
                      : 'bg-slate-100/85 border-slate-200/80 cursor-not-allowed'
                  }`}
                >
                  <input
                    type="checkbox"
                    disabled={!modalDoneEval?.allowed}
                    checked={Boolean(modalDoneEval?.allowed && callForm.markDoneToTask)}
                    onChange={(e) => {
                      if (!modalDoneEval?.allowed) return;
                      setCallForm({
                        ...callForm,
                        markDoneToTask: e.target.checked,
                      });
                    }}
                    className="mt-0.5 h-4 w-4 rounded accent-emerald-600 cursor-pointer disabled:cursor-not-allowed"
                  />
                  <div className="text-xs leading-snug">
                    <span
                      className={`font-medium flex items-center gap-1.5 ${
                        modalDoneEval?.allowed ? 'text-emerald-900' : 'text-slate-600'
                      }`}
                    >
                      {!modalDoneEval?.allowed && (
                        <Lock className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                      )}
                      Mark Done (✓) — move to Task List &amp; remove from Phone Call sheet
                    </span>
                    {!modalDoneEval?.allowed && modalDoneEval?.reasonText && (
                      <p className="text-[11px] font-medium text-amber-800 mt-1">
                        {modalDoneEval.reasonText}
                      </p>
                    )}
                  </div>
                </label>
              )}

              <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  onClick={() => setCallModalRecord(null)}
                  className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm cursor-pointer"
                >
                  Save Call Update
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Row-2 Billing Sheet Upload & Column Mapping Modal */}
      {uploadModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Upload Phone Call Billing Sheet"
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-4xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between gap-3">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900 flex items-center gap-2">
                  <FileSpreadsheet className="w-5 h-5 text-[#0071e3]" />
                  Upload Billing Sheet (Row 2 Headers)
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Skips Row 1, automatically maps all 29 billing columns on Row 2, and imports data from Row 3+ with Duplicate Username Guard.
                </p>
              </div>
              <button
                type="button"
                onClick={() => {
                  setUploadModalOpen(false);
                  setUploadWorkbook(null);
                  setUploadError('');
                }}
                aria-label="Close upload dialog"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-6 overflow-y-auto portal-scroll space-y-5">
              {/* Dropzone + Template Download */}
              <div className="rounded-2xl border-2 border-dashed border-blue-200 bg-blue-50/40 p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div>
                  <p className="text-sm font-semibold text-slate-900">
                    {uploadFileName
                      ? `Loaded: ${uploadFileName}`
                      : 'Select Excel (.xlsx / .xls) or CSV billing dump'}
                  </p>
                  <p className="text-xs text-slate-600 mt-1">
                    Expected Row 2 columns: SN, Cust ID, Username, Name, Package, Balance, Exp Date, Last Logout, Mobile, Created, Status, Flat/Level, House, Road, Area, IP, POP, Group, Net Bill, VLAN/Box, NID, Email, Discount, Bill Cycle, Remarks, DoB, Used Months, District, Thana.
                  </p>
                  <p className="text-[11px] font-medium text-[#0071e3] mt-1">
                    Duplicate protection checks Username only — the same Cust ID with different Usernames is allowed. Only rows with{' '}
                    <strong className="text-slate-900">Status = Expired or Lock</strong> are imported (Active/other rows are skipped).
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={handleDownloadUploadTemplate}
                    className="px-3 py-2 text-xs font-semibold text-slate-700 bg-white hover:bg-slate-50 border border-blue-200/80 rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Row-2 Template
                  </button>
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {uploadFileName ? 'Choose Another File' : 'Browse File'}
                  </button>
                </div>
              </div>

              {uploadError && (
                <div className="rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2.5 text-xs text-rose-700 font-medium">
                  {uploadError}
                </div>
              )}

              {/* Supported 29-Column Reference Grid */}
              <div>
                <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                  <p className="text-xs font-semibold text-slate-700">
                    29-Column Billing Schema Mapping
                    {parsedUpload && (
                      <span className="ml-2 font-mono text-[#0071e3]">
                        ({parsedUpload.matchedHeaders.length}/{PHONE_CALL_SHEET_HEADERS.length} matched on Row {parsedUpload.headerRowNumber})
                      </span>
                    )}
                  </p>
                  {uploadWorkbook && (
                    <div className="flex items-center gap-2 text-xs">
                      <span className="text-slate-500">Header Row:</span>
                      <select
                        aria-label="Select header row number"
                        value={headerRowOverride}
                        onChange={(e) =>
                          setHeaderRowOverride(
                            e.target.value as 'auto' | '1' | '2' | '3'
                          )
                        }
                        className="glass-input px-2.5 py-1 text-xs rounded-lg"
                      >
                        <option value="auto">Auto (Row 2 Priority)</option>
                        <option value="2">Row 2 (Skip Row 1)</option>
                        <option value="1">Row 1</option>
                        <option value="3">Row 3</option>
                      </select>
                    </div>
                  )}
                </div>

                <div className="flex flex-wrap gap-1.5">
                  {PHONE_CALL_SHEET_HEADERS.map((col) => {
                    const matched = parsedUpload?.matchedHeaders.includes(col);
                    return (
                      <span
                        key={col}
                        className={`px-2 py-0.5 rounded-md text-[11px] font-medium border ${
                          parsedUpload
                            ? matched
                              ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                              : 'bg-slate-100/70 text-slate-400 border-slate-200/70'
                            : 'bg-white/80 text-slate-700 border-blue-100'
                        }`}
                      >
                        {matched && '✓ '}
                        {col}
                      </span>
                    );
                  })}
                </div>
              </div>

              {/* Preview Table when file loaded */}
              {parsedUpload && (
                <div className="space-y-3">
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                    <div className="rounded-xl bg-emerald-50/80 border border-emerald-200/70 px-3.5 py-2.5">
                      <p className="text-emerald-700 font-medium">New to Import</p>
                      <p className="font-display text-xl font-bold text-emerald-800 tabular-nums mt-0.5">
                        {parsedUpload.imported.length}
                      </p>
                    </div>
                    <div className="rounded-xl bg-amber-50/80 border border-amber-200/70 px-3.5 py-2.5">
                      <p className="text-amber-700 font-medium">Duplicates (Not Updated)</p>
                      <p className="font-display text-xl font-bold text-amber-800 tabular-nums mt-0.5">
                        {parsedUpload.skippedDuplicates}
                      </p>
                    </div>
                    <div className="rounded-xl bg-rose-50/80 border border-rose-200/70 px-3.5 py-2.5">
                      <p className="text-rose-700 font-medium">Missing / Check Active</p>
                      <p className="font-display text-xl font-bold text-rose-800 tabular-nums mt-0.5">
                        {parsedUpload.missingFromUpload.length}
                      </p>
                    </div>
                    <div className="rounded-xl bg-slate-50 border border-slate-200/70 px-3.5 py-2.5">
                      <p className="text-slate-600 font-medium">Detected Header Row</p>
                      <p className="font-display text-xl font-bold text-slate-800 tabular-nums mt-0.5">
                        Row {parsedUpload.headerRowNumber}
                      </p>
                    </div>
                  </div>

                  {parsedUpload.duplicateUsernames.length > 0 && (
                    <div className="rounded-xl bg-amber-50/80 border border-amber-200/80 px-3.5 py-2.5 text-xs text-amber-900">
                      <p className="font-semibold">
                        Duplicate Usernames Blocked ({parsedUpload.duplicateUsernames.length}) — existing records will NOT be overwritten:
                      </p>
                      <p className="font-mono text-[11px] text-amber-800 mt-1 break-all">
                        {parsedUpload.duplicateUsernames.slice(0, 12).join(', ')}
                        {parsedUpload.duplicateUsernames.length > 12
                          ? ` +${parsedUpload.duplicateUsernames.length - 12} more`
                          : ''}
                      </p>
                    </div>
                  )}

                  {parsedUpload.skippedNonEligibleStatus > 0 && (
                    <div className="rounded-xl bg-blue-50/85 border border-blue-200/80 px-3.5 py-2.5 text-xs text-blue-900">
                      Skipped <strong>{parsedUpload.skippedNonEligibleStatus}</strong> row(s) because their Status is not <strong>Expired</strong> or <strong>Lock</strong> (e.g. Active / Online / Other).
                    </div>
                  )}

                  {parsedUpload.skippedMissingUsername > 0 && (
                    <div className="rounded-xl bg-slate-50 border border-slate-200/80 px-3.5 py-2.5 text-xs text-slate-700">
                      Skipped {parsedUpload.skippedMissingUsername} row(s) with an empty Username (Cust ID alone is never used as Username).
                    </div>
                  )}

                  {parsedUpload.missingFromUpload.length > 0 && (
                    <div className="rounded-xl bg-rose-50/80 border border-rose-200/80 px-3.5 py-2.5 text-xs text-rose-900">
                      <p className="font-semibold">
                        Not Updated / Missing From This Upload ({parsedUpload.missingFromUpload.length}) — verify in billing software:
                      </p>
                      <p className="text-[11px] text-rose-700 mt-0.5">
                        These existing Expired/Lock subscribers did not appear in this uploaded file (they may have renewed/activated):{' '}
                        <span className="font-mono font-semibold">
                          {parsedUpload.missingFromUpload
                            .slice(0, 10)
                            .map((m) => m.username)
                            .join(', ')}
                          {parsedUpload.missingFromUpload.length > 10
                            ? ` +${parsedUpload.missingFromUpload.length - 10} more`
                            : ''}
                        </span>
                      </p>
                    </div>
                  )}

                  {parsedUpload.imported.length > 0 && (
                    <div className="rounded-2xl border border-slate-200/80 overflow-hidden">
                      <div className="px-3.5 py-2 bg-slate-50/80 border-b border-slate-200/70 text-[11px] font-semibold text-slate-600">
                        Preview (First {Math.min(5, parsedUpload.imported.length)} of{' '}
                        {parsedUpload.imported.length} mapped rows)
                      </div>
                      <div className="overflow-x-auto portal-scroll">
                        <table className="w-full text-left border-collapse text-xs min-w-[780px]">
                          <thead>
                            <tr className="border-b border-slate-200/70 text-[11px] text-slate-500">
                              <th className="py-2 px-3">SN</th>
                              <th className="py-2 px-3">Cust ID</th>
                              <th className="py-2 px-3">Username</th>
                              <th className="py-2 px-3">Name</th>
                              <th className="py-2 px-3">Package</th>
                              <th className="py-2 px-3">Mobile</th>
                              <th className="py-2 px-3">Status</th>
                              <th className="py-2 px-3">Address (Mapped)</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/50">
                            {parsedUpload.imported.slice(0, 5).map((r) => (
                              <tr key={r.id}>
                                <td className="py-2 px-3 font-mono">{r.sn}</td>
                                <td className="py-2 px-3 font-mono">{r.custId}</td>
                                <td className="py-2 px-3 font-mono font-semibold text-slate-900">
                                  {r.username}
                                </td>
                                <td className="py-2 px-3">{r.name}</td>
                                <td className="py-2 px-3">{r.packageName || '—'}</td>
                                <td className="py-2 px-3 font-mono">{r.mobile}</td>
                                <td className="py-2 px-3 font-semibold">{r.status}</td>
                                <td className="py-2 px-3 max-w-[200px] truncate">
                                  {r.address || '—'}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              )}

              <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  onClick={() => {
                    setUploadModalOpen(false);
                    setUploadWorkbook(null);
                  }}
                  className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  disabled={
                    !parsedUpload ||
                    (parsedUpload.imported.length === 0 &&
                      parsedUpload.missingFromUpload.length === 0 &&
                      parsedUpload.skippedDuplicates === 0)
                  }
                  onClick={handleConfirmUploadImport}
                  className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  {parsedUpload && parsedUpload.imported.length > 0
                    ? `Import ${parsedUpload.imported.length} & Run Check`
                    : 'Run Reconciliation Check'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Add Customer Modal with Live Duplicate Username Detection */}
      {addModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Add Phone Call Customer"
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-2xl max-h-[90vh] rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900">
                  Add Subscriber to Call Queue
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Duplicate Username is blocked automatically (same Cust ID with a unique Username is allowed)
                </p>
              </div>
              <button
                type="button"
                onClick={() => setAddModalOpen(false)}
                aria-label="Close add customer dialog"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form
              onSubmit={handleCreateCustomer}
              className="p-6 overflow-y-auto portal-scroll space-y-4"
            >
              {addError && (
                <div
                  role="alert"
                  className="px-4 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700"
                >
                  {addError}
                </div>
              )}

              {duplicateMatch && (
                <div
                  role="alert"
                  data-testid="duplicate-username-warning"
                  className="px-4 py-3 rounded-xl bg-rose-50 border border-rose-200 flex items-start gap-2.5 text-xs text-rose-800"
                >
                  <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                  <div>
                    <p className="font-semibold">
                      Duplicate Username Blocked: "{duplicateMatch.username}"
                    </p>
                    <p className="mt-0.5 text-rose-700">
                      Already registered as SN #{duplicateMatch.sn} · {duplicateMatch.name} ·{' '}
                      {duplicateMatch.status} · {duplicateMatch.mobile}
                    </p>
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Username * (Unique)
                  </label>
                  <input
                    type="text"
                    required
                    value={newCustomer.username}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, username: e.target.value })
                    }
                    placeholder="e.g. net_hasib09"
                    className={`glass-input w-full px-3 py-2 text-xs rounded-xl font-mono ${
                      duplicateMatch ? 'border-rose-400 bg-rose-50/40' : ''
                    }`}
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Cust ID (Shared ID Allowed)
                  </label>
                  <input
                    type="text"
                    value={newCustomer.custId}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, custId: e.target.value })
                    }
                    placeholder="e.g. 1250 or 5420"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Status *
                  </label>
                  <select
                    value={newCustomer.status}
                    onChange={(e) =>
                      setNewCustomer({
                        ...newCustomer,
                        status: e.target.value as PhoneCallStatus,
                      })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    <option value="Expired">Expired</option>
                    <option value="Lock">Lock</option>
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Customer Name *
                  </label>
                  <input
                    type="text"
                    required
                    value={newCustomer.name}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, name: e.target.value })
                    }
                    placeholder="Full name"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Mobile *
                  </label>
                  <input
                    type="text"
                    required
                    value={newCustomer.mobile}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, mobile: e.target.value })
                    }
                    placeholder="017XX-XXXXXX"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Package
                  </label>
                  <select
                    value={newCustomer.packageName}
                    onChange={(e) =>
                      setNewCustomer({
                        ...newCustomer,
                        packageName: e.target.value,
                      })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  >
                    {categories.plans.map((p) => (
                      <option key={p} value={p}>
                        {p}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Balance
                  </label>
                  <input
                    type="number"
                    value={newCustomer.balance}
                    onChange={(e) =>
                      setNewCustomer({
                        ...newCustomer,
                        balance: Number(e.target.value),
                      })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    EXP Date
                  </label>
                  <input
                    type="date"
                    value={toHtmlDateInputValue(newCustomer.expDate)}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, expDate: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    POP / VLAN Box
                  </label>
                  <input
                    type="text"
                    value={newCustomer.pop}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, pop: e.target.value })
                    }
                    placeholder="POP-Uttara-01"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Flat/Level
                  </label>
                  <input
                    type="text"
                    value={newCustomer.flatLevel}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, flatLevel: e.target.value })
                    }
                    placeholder="4B"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    House
                  </label>
                  <input
                    type="text"
                    value={newCustomer.house}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, house: e.target.value })
                    }
                    placeholder="14"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Road
                  </label>
                  <input
                    type="text"
                    value={newCustomer.road}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, road: e.target.value })
                    }
                    placeholder="7"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Area
                  </label>
                  <input
                    type="text"
                    value={newCustomer.area}
                    onChange={(e) =>
                      setNewCustomer({ ...newCustomer, area: e.target.value })
                    }
                    placeholder="Uttara Sector 7"
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl"
                  />
                </div>
              </div>

              <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  onClick={() => setAddModalOpen(false)}
                  className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={Boolean(duplicateMatch)}
                  className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
                >
                  Add Subscriber
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Full 29-Column Customer Detail Modal */}
      {detailRecord && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label={`Full 29-column profile for ${detailRecord.username}`}
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-3xl max-h-[88vh] rounded-3xl overflow-hidden flex flex-col">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
              <div>
                <h2 className="font-display text-lg font-bold text-slate-900">
                  {detailRecord.name}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5 font-mono">
                  {detailRecord.custId} · {detailRecord.username} · {detailRecord.status}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDetailRecord(null)}
                aria-label="Close detail dialog"
                className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-6 overflow-y-auto portal-scroll grid grid-cols-2 sm:grid-cols-3 gap-x-6 gap-y-4 text-xs">
              {(
                [
                  ['SN', detailRecord.sn],
                  ['Cust ID', detailRecord.custId],
                  ['Username', detailRecord.username],
                  ['Name', detailRecord.name],
                  ['Package', detailRecord.packageName],
                  ['Balance', detailRecord.balance],
                  ['Exp Date', formatPortalDate(detailRecord.expDate)],
                  ['Last Logout', formatPortalDate(detailRecord.lastLogout)],
                  ['Mobile', detailRecord.mobile],
                  ['Created', formatPortalDate(detailRecord.created)],
                  ['Status', detailRecord.status],
                  ['Flat/Level', detailRecord.flatLevel],
                  ['House', detailRecord.house],
                  ['Road', detailRecord.road],
                  ['Area', detailRecord.area],
                  ['IP', detailRecord.ip],
                  ['POP', detailRecord.pop],
                  ['Group', detailRecord.group],
                  ['Net Bill', detailRecord.netBill],
                  ['VLAN/Box', detailRecord.vlanBox],
                  ['NID', detailRecord.nid],
                  ['Email', detailRecord.email],
                  ['Discount', detailRecord.discount],
                  ['Bill Cycle', detailRecord.billCycle],
                  ['Remarks', detailRecord.remarks],
                  ['DoB', formatPortalDate(detailRecord.dob)],
                  ['Used Months', detailRecord.usedMonths],
                  ['District', detailRecord.district],
                  ['Thana', detailRecord.thana],
                ] as const
              ).map(([label, val]) => (
                <div key={label} className="border-b border-slate-200/60 pb-2">
                  <p className="text-[11px] text-slate-400">{label}</p>
                  <p className="font-medium text-slate-800 mt-0.5 break-words">
                    {val === '' || val === undefined ? '—' : String(val)}
                  </p>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Clear Phone Call Browser Cache Modal (Never touches Google Sheet) */}
      {clearModalOpen && onClearQueue && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Clear Phone Call Cache"
          className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-md rounded-3xl overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
              <h2 className="font-display text-base font-bold text-slate-900">
                Clear Browser Cache Only
              </h2>
              <button
                type="button"
                onClick={() => setClearModalOpen(false)}
                aria-label="Close clear cache dialog"
                className="p-1.5 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-6 space-y-4">
              <p className="text-xs text-slate-600 leading-relaxed">
                This will remove all <span className="font-semibold text-slate-900">{records.length}</span> cached Phone Call row(s) from your browser storage only.
              </p>
              <div className="rounded-xl bg-emerald-50/85 border border-emerald-200/80 p-3 text-xs text-emerald-900 leading-snug">
                Your <span className="font-mono font-semibold">Phone Call</span> data inside Google Sheet will NOT be deleted and can be pulled back anytime via Sync Sheet / Pull Sheet.
              </div>
              <div className="flex items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => setClearModalOpen(false)}
                  className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  disabled={isSyncing}
                  onClick={() => {
                    setClearModalOpen(false);
                    setMissingCheckList([]);
                    setImportFeedback('');
                    void onClearQueue();
                  }}
                  className="px-4 py-2 text-xs font-semibold text-white bg-rose-600 hover:bg-rose-700 rounded-xl cursor-pointer disabled:opacity-60"
                >
                  Clear Browser Cache
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
