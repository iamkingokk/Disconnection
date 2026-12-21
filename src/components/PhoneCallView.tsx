import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowUpDown,
  Building2,
  CalendarClock,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  Lock,
  PhoneCall,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Settings,
  Upload,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import {
  MONTHS,
  MonthKey,
  OfficeBadgeColor,
  OfficeSequenceRule,
  PHONE_CALL_SHEET_HEADERS,
  PhoneCallRecord,
  PhoneCallStatus,
  RoleDefinition,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  ParsedPhoneCallUpload,
  composeCustomerAddress,
  createPhoneCallUploadTemplateWorkbook,
  createPhoneCallWorkbook,
  findDuplicateUsername,
  getMonthKeyFromDate,
  getNextSerialNumber,
  getPhoneCallMonth,
  getVisiblePhoneCallsForUser,
  isFollowUpReason,
  isNoResponseReason,
  parsePhoneCallUploadSheet,
  resolveOfficeByCustId,
  sortPhoneCallsByExpDate,
} from '../utils/portalLogic';

const OFFICE_BADGE_STYLES: Record<OfficeBadgeColor, string> = {
  blue: 'bg-blue-50 text-[#0071e3] border-blue-200/80',
  emerald: 'bg-emerald-50 text-emerald-700 border-emerald-200/80',
  violet: 'bg-violet-50 text-violet-700 border-violet-200/80',
  amber: 'bg-amber-50 text-amber-800 border-amber-200/80',
  rose: 'bg-rose-50 text-rose-700 border-rose-200/80',
  cyan: 'bg-cyan-50 text-cyan-800 border-cyan-200/80',
};

interface PhoneCallViewProps {
  records: PhoneCallRecord[];
  categories: SystemCategories;
  officeRules: OfficeSequenceRule[];
  users: UserAccount[];
  roles: RoleDefinition[];
  activeUser: UserAccount;
  canLogCall: boolean;
  canAddCustomer: boolean;
  canManageOfficeRules: boolean;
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
  onJumpToOfficeSettings: () => void;
  onAddCustomer: (record: PhoneCallRecord) => void;
  onBulkImport: (
    records: PhoneCallRecord[],
    skippedCount: number,
    duplicateUsernames: string[],
    missingRecords: PhoneCallRecord[]
  ) => void;
  onSyncSheets: () => void;
  externalCallRecordId?: string | null;
  onClearExternalCallRecord?: () => void;
  isSyncing: boolean;
}

function toLocalDateTimeInput(iso?: string): string {
  const date = iso ? new Date(iso) : new Date();
  const safe = Number.isNaN(date.getTime()) ? new Date() : date;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${safe.getFullYear()}-${pad(safe.getMonth() + 1)}-${pad(safe.getDate())}T${pad(safe.getHours())}:${pad(safe.getMinutes())}`;
}

export const PhoneCallView: React.FC<PhoneCallViewProps> = ({
  records,
  categories,
  officeRules,
  users,
  roles,
  activeUser,
  canLogCall,
  canAddCustomer,
  canManageOfficeRules,
  canExport,
  canSync,
  onLogCall,
  onMarkDoneToTask,
  onMarkActiveOutside,
  onJumpToTaskList,
  onJumpToOfficeSettings,
  onAddCustomer,
  onBulkImport,
  onSyncSheets,
  externalCallRecordId,
  onClearExternalCallRecord,
  isSyncing,
}) => {
  const [selectedMonth, setSelectedMonth] = useState<MonthKey | 'All'>(() =>
    getMonthKeyFromDate()
  );
  const [officeFilter, setOfficeFilter] = useState<string>('All');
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
    callDateTime: toLocalDateTimeInput(),
    markDoneToTask: false,
  });

  // Row-2 Billing Sheet Upload Modal state
  const [uploadModalOpen, setUploadModalOpen] = useState(false);
  const [uploadWorkbook, setUploadWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [uploadFileName, setUploadFileName] = useState('');
  const [headerRowOverride, setHeaderRowOverride] = useState<'auto' | '1' | '2' | '3'>('auto');
  const [uploadError, setUploadError] = useState('');

  const [detailRecord, setDetailRecord] = useState<PhoneCallRecord | null>(null);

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

  // Strict office-level isolation: assigned users ONLY ever see calls from their assigned office(s)
  const accessScope = useMemo(
    () => getVisiblePhoneCallsForUser(records, activeUser, roles, officeRules),
    [records, activeUser, roles, officeRules]
  );

  const scopedRecords = accessScope.visibleRecords;
  const visibleOfficeRules = accessScope.allowedOffices;

  // Reset office filter cleanly whenever operator or allowed offices change
  useEffect(() => {
    if (accessScope.canViewAllOffices) {
      setOfficeFilter('All');
    } else if (visibleOfficeRules.length === 1) {
      setOfficeFilter(visibleOfficeRules[0].id);
    } else {
      setOfficeFilter('All');
    }
  }, [activeUser.id, accessScope.canViewAllOffices, visibleOfficeRules]);

  const officeStats = useMemo(() => {
    const countsById = new Map<string, number>();
    let unmapped = 0;
    for (const rule of visibleOfficeRules) {
      countsById.set(rule.id, 0);
    }
    for (const r of scopedRecords) {
      const matched = resolveOfficeByCustId(r.custId, officeRules);
      if (matched && countsById.has(matched.id)) {
        countsById.set(matched.id, (countsById.get(matched.id) ?? 0) + 1);
      } else if (accessScope.canViewAllOffices) {
        unmapped += 1;
      }
    }
    return { countsById, unmapped };
  }, [scopedRecords, visibleOfficeRules, officeRules, accessScope.canViewAllOffices]);

  const selectedOfficeRule = useMemo(
    () => visibleOfficeRules.find((r) => r.id === officeFilter) ?? null,
    [officeFilter, visibleOfficeRules]
  );

  const selectedOfficeStaffNames = useMemo(() => {
    if (!selectedOfficeRule) return [];
    return users
      .filter(
        (u) =>
          u.active &&
          (selectedOfficeRule.assignedUserIds.includes(u.id) ||
            u.assignedOfficeId === selectedOfficeRule.id)
      )
      .map((u) => u.name);
  }, [selectedOfficeRule, users]);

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
        callDateTime: toLocalDateTimeInput(),
        markDoneToTask: false,
      });
    }
    onClearExternalCallRecord?.();
  }, [externalCallRecordId, records, categories.callReasons, onClearExternalCallRecord]);

  const monthActiveCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const m of MONTHS) map[m] = 0;
    for (const r of scopedRecords) {
      const matchedOffice = resolveOfficeByCustId(r.custId, officeRules);
      if (officeFilter === '__unmapped__') {
        if (matchedOffice) continue;
      } else if (officeFilter !== 'All') {
        if (matchedOffice?.id !== officeFilter) continue;
      }
      const m = getPhoneCallMonth(r);
      map[m] = (map[m] ?? 0) + 1;
    }
    return map;
  }, [scopedRecords, officeRules, officeFilter]);

  const counts = useMemo(() => {
    let expired = 0;
    let lock = 0;
    for (const r of scopedRecords) {
      const matchedOffice = resolveOfficeByCustId(r.custId, officeRules);
      if (officeFilter === '__unmapped__') {
        if (matchedOffice) continue;
      } else if (officeFilter !== 'All') {
        if (matchedOffice?.id !== officeFilter) continue;
      }
      if (selectedMonth !== 'All' && getPhoneCallMonth(r) !== selectedMonth) {
        continue;
      }
      if (r.status === 'Expired') expired += 1;
      if (r.status === 'Lock') lock += 1;
    }
    return { all: expired + lock, expired, lock };
  }, [scopedRecords, officeRules, officeFilter, selectedMonth]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    const matched = scopedRecords
      .filter((r) => {
        const matchedOffice = resolveOfficeByCustId(r.custId, officeRules);
        if (officeFilter === '__unmapped__') return !matchedOffice;
        if (officeFilter !== 'All') return matchedOffice?.id === officeFilter;
        return true;
      })
      .filter((r) =>
        selectedMonth === 'All' ? true : getPhoneCallMonth(r) === selectedMonth
      )
      .filter((r) => (statusFilter === 'All' ? true : r.status === statusFilter))
      .filter((r) => (reasonFilter === 'All' ? true : r.reason === reasonFilter))
      .filter((r) => {
        if (!q) return true;
        const addr = composeCustomerAddress(r).toLowerCase();
        const officeName = (
          resolveOfficeByCustId(r.custId, officeRules)?.officeName ?? ''
        ).toLowerCase();
        return (
          r.username.toLowerCase().includes(q) ||
          r.name.toLowerCase().includes(q) ||
          r.custId.toLowerCase().includes(q) ||
          officeName.includes(q) ||
          r.mobile.toLowerCase().includes(q) ||
          addr.includes(q) ||
          r.callBy.toLowerCase().includes(q) ||
          r.firstCallRemarks.toLowerCase().includes(q) ||
          r.secondCallRemarks.toLowerCase().includes(q)
        );
      });
    // Strictly sort by Exp Date chronologically (1 -> 2 -> 3 ...)
    return sortPhoneCallsByExpDate(matched);
  }, [
    scopedRecords,
    officeRules,
    officeFilter,
    selectedMonth,
    statusFilter,
    reasonFilter,
    search,
  ]);

  const newCustomerMappedOffice = useMemo(
    () =>
      newCustomer.custId.trim()
        ? resolveOfficeByCustId(newCustomer.custId, officeRules)
        : null,
    [newCustomer.custId, officeRules]
  );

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
      callDateTime: toLocalDateTimeInput(),
      markDoneToTask: precheckDone || Boolean(rec.doneForTask),
    });
  };

  const handleRequestDone = (row: PhoneCallRecord) => {
    const hasReason = Boolean(row.reason.trim());
    const hasRemarks = Boolean(
      row.firstCallRemarks.trim() || row.secondCallRemarks.trim()
    );
    if (!hasReason || !hasRemarks) {
      openCallModal(
        row,
        'Reason and Call Remarks are required before marking Done and moving to Task List.',
        true
      );
      return;
    }
    onMarkDoneToTask(row.id);
  };

  const handleSaveCall = (e: React.FormEvent) => {
    e.preventDefault();
    if (!callModalRecord) return;
    setCallFormError('');

    const trimmedFirst = callForm.firstCallRemarks.trim();
    const trimmedSecond = callForm.secondCallRemarks.trim();
    if (!callForm.reason.trim()) {
      setCallFormError('Please select a Call Reason before saving.');
      return;
    }
    if (!trimmedFirst && !trimmedSecond) {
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

    const parsedDate = callForm.callDateTime
      ? new Date(callForm.callDateTime)
      : new Date();
    const calledAtIso = Number.isNaN(parsedDate.getTime())
      ? new Date().toISOString()
      : parsedDate.toISOString();

    onLogCall(callModalRecord.id, {
      status: callForm.status,
      firstCallRemarks: trimmedFirst,
      secondCallRemarks: trimmedSecond,
      reason: callForm.reason,
      callBy: activeUser.name,
      lastCalledAt: calledAtIso,
      followUpDate: isFollowUpReason(callForm.reason)
        ? callForm.followUpDate
        : undefined,
      markDoneToTask: callForm.markDoneToTask && !callModalRecord.doneForTask,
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

    const record: PhoneCallRecord = {
      id: `call-${Date.now()}`,
      sn: nextSn,
      custId: newCustomer.custId.trim() || `CID-${10600 + nextSn}`,
      username: newCustomer.username.trim(),
      name: newCustomer.name.trim(),
      packageName: newCustomer.packageName,
      balance: Number(newCustomer.balance) || 0,
      expDate: newCustomer.expDate,
      month: getPhoneCallMonth({ expDate: newCustomer.expDate }),
      lastLogout: '',
      mobile: newCustomer.mobile.trim(),
      created: new Date().toISOString().slice(0, 10),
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
    const wb = createPhoneCallWorkbook(filteredRecords, officeRules);
    const officeSuffix = selectedOfficeRule
      ? `${selectedOfficeRule.officeName.replace(/\s+/g, '_')}_`
      : '';
    const suffix = statusFilter === 'All' ? 'All' : statusFilter;
    XLSX.writeFile(
      wb,
      `Phone_Call_${officeSuffix}${suffix}_${new Date().toISOString().slice(0, 10)}.xlsx`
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

    // Filter missing-from-upload list to only offices visible to the active user
    const allowedIds = new Set(visibleOfficeRules.map((o) => o.id));
    const scopedMissing = accessScope.canViewAllOffices
      ? parsedUpload.missingFromUpload
      : parsedUpload.missingFromUpload.filter((m) => {
          const off = resolveOfficeByCustId(m.custId, officeRules);
          return Boolean(off && allowedIds.has(off.id));
        });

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
      `Imported ${parsedUpload.imported.length} new`,
    ];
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

      {/* Office-Wise Calling Bar (Strictly Scoped to Active User's Assigned Office(s)) */}
      <div className="glass-panel rounded-2xl p-3 space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div
            role="tablist"
            aria-label="Filter subscribers by office"
            className="flex flex-wrap items-center gap-1.5"
          >
            {(accessScope.canViewAllOffices || visibleOfficeRules.length > 1) && (
              <button
                type="button"
                role="tab"
                aria-selected={officeFilter === 'All'}
                onClick={() => setOfficeFilter('All')}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                  officeFilter === 'All'
                    ? 'bg-[#0071e3] text-white shadow-xs'
                    : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                }`}
              >
                <Building2 className="w-3.5 h-3.5" />
                {accessScope.canViewAllOffices
                  ? `All Offices (${scopedRecords.length})`
                  : `My Offices (${scopedRecords.length})`}
              </button>
            )}

            {visibleOfficeRules.map((rule) => {
              const count = officeStats.countsById.get(rule.id) ?? 0;
              const isSelected = officeFilter === rule.id;
              return (
                <button
                  key={rule.id}
                  type="button"
                  role="tab"
                  aria-selected={isSelected}
                  onClick={() => setOfficeFilter(rule.id)}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap flex items-center gap-1.5 ${
                    isSelected
                      ? 'bg-[#0071e3] text-white shadow-xs'
                      : 'bg-white/75 text-slate-700 hover:bg-blue-50 border border-slate-200/70'
                  }`}
                >
                  <Building2 className="w-3.5 h-3.5 opacity-80" />
                  <span>{rule.officeName}</span>
                  <span
                    className={`font-mono text-[11px] tabular-nums px-1.5 rounded-full ${
                      isSelected
                        ? 'bg-white/25 text-white'
                        : 'bg-blue-50 text-[#0071e3]'
                    }`}
                  >
                    {count}
                  </span>
                </button>
              );
            })}

            {accessScope.canViewAllOffices && officeStats.unmapped > 0 && (
              <button
                type="button"
                role="tab"
                aria-selected={officeFilter === '__unmapped__'}
                onClick={() => setOfficeFilter('__unmapped__')}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-all cursor-pointer whitespace-nowrap ${
                  officeFilter === '__unmapped__'
                    ? 'bg-slate-800 text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                Unmapped ({officeStats.unmapped})
              </button>
            )}

            {!accessScope.canViewAllOffices && visibleOfficeRules.length === 0 && (
              <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-amber-50 text-amber-800 border border-amber-200/80">
                <Lock className="w-3.5 h-3.5" />
                No office assigned to {activeUser.name}
              </span>
            )}
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {accessScope.isRestrictedToAssignedOffices &&
              visibleOfficeRules.length > 0 && (
                <span className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-[11px] font-semibold bg-emerald-50/90 text-emerald-800 border border-emerald-200/80 whitespace-nowrap">
                  <Lock className="w-3 h-3" />
                  Assigned Office Only
                </span>
              )}
            {canManageOfficeRules && (
              <button
                type="button"
                onClick={onJumpToOfficeSettings}
                title="Configure Office Cust ID ranges in Settings"
                className="px-2.5 py-1.5 rounded-xl text-xs font-medium text-slate-600 hover:text-[#0071e3] bg-white/80 hover:bg-white border border-slate-200/80 inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
              >
                <Settings className="w-3.5 h-3.5" />
                Office Settings
              </button>
            )}
          </div>
        </div>

        {selectedOfficeRule && (
          <div className="pt-2 border-t border-slate-200/60 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <div className="flex flex-wrap items-center gap-2">
              <span
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold border ${OFFICE_BADGE_STYLES[selectedOfficeRule.color]}`}
              >
                <Building2 className="w-3 h-3" />
                {selectedOfficeRule.officeName}
              </span>
              <span className="inline-flex items-center gap-1 text-slate-700">
                <Users className="w-3.5 h-3.5 text-[#0071e3]" />
                Assigned Callers:{' '}
                <strong>
                  {selectedOfficeStaffNames.length > 0
                    ? selectedOfficeStaffNames.join(', ')
                    : 'Any Call Agent'}
                </strong>
              </span>
            </div>
            <span className="text-[11px] text-slate-500 font-mono tabular-nums">
              {counts.all} subscriber{counts.all === 1 ? '' : 's'}
            </span>
          </div>
        )}
      </div>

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
            {missingCheckList.map((item) => {
              const off = resolveOfficeByCustId(item.custId, officeRules);
              return (
                <div
                  key={item.id}
                  className="px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 text-xs"
                >
                  <div className="min-w-0">
                    <span className="font-semibold text-slate-900">
                      {item.name}
                    </span>{' '}
                    <span className="font-mono text-[11px] text-slate-500">
                      (@{item.username} · Cust ID: {item.custId} · Exp: {item.expDate || '—'})
                    </span>
                    {off && (
                      <span className="ml-2 text-[10px] font-semibold text-slate-600 bg-slate-100 px-1.5 py-0.5 rounded">
                        {off.officeName}
                      </span>
                    )}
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
              );
            })}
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
          All Months ({scopedRecords.filter((r) => {
            const o = resolveOfficeByCustId(r.custId, officeRules);
            if (officeFilter === '__unmapped__') return !o;
            if (officeFilter !== 'All') return o?.id === officeFilter;
            return true;
          }).length})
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

      {/* Filter Bar: Expired / Lock Segmented Control + Search + Reason */}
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

        {/* Reason Filter */}
        <select
          aria-label="Filter by Call Reason"
          value={reasonFilter}
          onChange={(e) => setReasonFilter(e.target.value)}
          className="glass-input px-3 py-2 text-xs rounded-xl text-slate-700 shrink-0"
        >
          <option value="All">All Reasons</option>
          {categories.callReasons.map((reason) => (
            <option key={reason} value={reason}>
              {reason}
            </option>
          ))}
        </select>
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
                <th className="py-3 px-3 whitespace-nowrap">Office</th>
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
                  <td colSpan={16} className="py-12 px-6 text-center">
                    <p className="text-sm font-semibold text-slate-700">
                      No matching Expired or Lock subscribers
                    </p>
                    <p className="text-xs text-slate-500 mt-1">
                      Try clearing your search query or switching office / status filter.
                    </p>
                  </td>
                </tr>
              ) : (
                filteredRecords.map((row) => {
                  const addr = composeCustomerAddress(row);
                  const rowOffice = resolveOfficeByCustId(row.custId, officeRules);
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
                        {rowOffice ? (
                          <span
                            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold border ${OFFICE_BADGE_STYLES[rowOffice.color]}`}
                          >
                            {rowOffice.officeName}
                          </span>
                        ) : (
                          <span className="text-[11px] text-slate-400">Unmapped</span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-semibold text-slate-900 whitespace-nowrap">
                        {row.username}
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
                      <td className="py-2.5 px-3 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                        {row.expDate}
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
                              <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-rose-700 font-mono">
                                <CalendarClock className="w-3 h-3" />
                                Follow-up: {row.followUpDate}
                              </span>
                            )}
                        </div>
                      </td>
                      <td className="py-2 px-3 text-center whitespace-nowrap">
                        <button
                          type="button"
                          disabled={!canLogCall}
                          onClick={() => handleRequestDone(row)}
                          aria-label={`Mark ${row.username} done and move to Task List`}
                          title="Mark Done (✓) — requires Reason & Remarks, moves subscriber to Task List and removes from Phone Call queue"
                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold text-slate-600 bg-white/90 hover:bg-emerald-50 hover:text-emerald-700 border border-slate-200 hover:border-emerald-300 transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          Done
                        </button>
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
          <div className="glass-popover w-full max-w-lg rounded-3xl overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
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

            <form onSubmit={handleSaveCall} className="p-6 space-y-4">
              {callFormError && (
                <div
                  role="alert"
                  className="rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2.5 text-xs font-medium text-rose-700 flex items-center gap-2"
                >
                  <AlertTriangle className="w-4 h-4 shrink-0" />
                  <span>{callFormError}</span>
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
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  1st Call Remarks
                </label>
                <textarea
                  rows={2}
                  value={callForm.firstCallRemarks}
                  onChange={(e) =>
                    setCallForm({ ...callForm, firstCallRemarks: e.target.value })
                  }
                  placeholder="Enter summary of 1st call outcome..."
                  className="glass-input w-full px-3 py-2 text-xs rounded-xl resize-none"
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
                    Call Date &amp; Time
                  </label>
                  <input
                    type="datetime-local"
                    value={callForm.callDateTime}
                    onChange={(e) =>
                      setCallForm({ ...callForm, callDateTime: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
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
                    value={callForm.followUpDate}
                    onChange={(e) =>
                      setCallForm({ ...callForm, followUpDate: e.target.value })
                    }
                    className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
                  />
                  <p className="text-[11px] text-rose-700">
                    On this date, both <strong>{activeUser.name}</strong> and everyone in this branch office will receive a persistent web notification until the follow-up call is placed.
                  </p>
                </div>
              )}

              {!callModalRecord.doneForTask && (
                <label className="flex items-center gap-2.5 p-3 rounded-xl bg-emerald-50/70 border border-emerald-200/70 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={callForm.markDoneToTask}
                    onChange={(e) =>
                      setCallForm({
                        ...callForm,
                        markDoneToTask: e.target.checked,
                      })
                    }
                    className="h-4 w-4 rounded accent-emerald-600 cursor-pointer"
                  />
                  <span className="text-xs font-medium text-emerald-900">
                    Mark Done (✓) — move to Task List &amp; remove from Phone Call sheet
                  </span>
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
                              <th className="py-2 px-3">Office (Auto)</th>
                              <th className="py-2 px-3">Username</th>
                              <th className="py-2 px-3">Name</th>
                              <th className="py-2 px-3">Package</th>
                              <th className="py-2 px-3">Mobile</th>
                              <th className="py-2 px-3">Status</th>
                              <th className="py-2 px-3">Address (Mapped)</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/50">
                            {parsedUpload.imported.slice(0, 5).map((r) => {
                              const mappedOffice = resolveOfficeByCustId(
                                r.custId,
                                officeRules
                              );
                              return (
                                <tr key={r.id}>
                                  <td className="py-2 px-3 font-mono">{r.sn}</td>
                                  <td className="py-2 px-3 font-mono">{r.custId}</td>
                                  <td className="py-2 px-3 whitespace-nowrap">
                                    {mappedOffice ? (
                                      <span
                                        className={`px-2 py-0.5 rounded-full text-[10px] font-semibold border ${OFFICE_BADGE_STYLES[mappedOffice.color]}`}
                                      >
                                        {mappedOffice.officeName}
                                      </span>
                                    ) : (
                                      <span className="text-[11px] text-slate-400">
                                        Unmapped
                                      </span>
                                    )}
                                  </td>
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
                              );
                            })}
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
                  Automatic duplicate Username protection prevents double entries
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
                    Cust ID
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
                  {newCustomer.custId.trim() && (
                    <p className="mt-1 text-[11px] font-medium text-slate-500">
                      Office:{' '}
                      {newCustomerMappedOffice ? (
                        <span className="text-[#0071e3] font-semibold">
                          {newCustomerMappedOffice.officeName}
                        </span>
                      ) : (
                        <span className="text-amber-600">Outside configured ranges</span>
                      )}
                    </p>
                  )}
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
                    value={newCustomer.expDate}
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
                  ['Exp Date', detailRecord.expDate],
                  ['Last Logout', detailRecord.lastLogout],
                  ['Mobile', detailRecord.mobile],
                  ['Created', detailRecord.created],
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
                  ['DoB', detailRecord.dob],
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
    </div>
  );
};
