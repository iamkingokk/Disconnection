import React, { useEffect, useState } from 'react';
import {
  BellRing,
  Building2,
  Check,
  KeyRound,
  Lock,
  Pencil,
  Plus,
  Search,
  Shield,
  SlidersHorizontal,
  Trash2,
  Unlock,
  UserCheck,
  X,
} from 'lucide-react';
import {
  ALL_PERMISSIONS,
  MONTHS,
  MonthKey,
  MonthLockMode,
  MonthLockSetting,
  OfficeBadgeColor,
  OfficeSequenceRule,
  PermissionKey,
  RoleDefinition,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  findOverlappingOfficeRule,
  formatCustIdRange,
  isMonthSheetLocked,
  resolveOfficeByCustId,
} from '../utils/portalLogic';
import { WebPushPermissionState } from '../utils/webPush';

export type SettingsTab =
  | 'categories'
  | 'office_sequences'
  | 'roles'
  | 'month_locks';

const OFFICE_COLOR_BADGES: Record<OfficeBadgeColor, string> = {
  blue: 'bg-blue-50 text-[#0071e3] border-blue-200/80',
  emerald: 'bg-emerald-50 text-emerald-700 border-emerald-200/80',
  violet: 'bg-violet-50 text-violet-700 border-violet-200/80',
  amber: 'bg-amber-50 text-amber-800 border-amber-200/80',
  rose: 'bg-rose-50 text-rose-700 border-rose-200/80',
  cyan: 'bg-cyan-50 text-cyan-800 border-cyan-200/80',
};

interface SettingsViewProps {
  initialSubTab?: SettingsTab;
  categories: SystemCategories;
  onUpdateCategories: (
    next: SystemCategories,
    renamed?: { key: keyof SystemCategories; oldValue: string; newValue: string }
  ) => void;
  officeRules: OfficeSequenceRule[];
  onUpdateOfficeRules: (next: OfficeSequenceRule[]) => void;
  roles: RoleDefinition[];
  onUpdateRoles: (next: RoleDefinition[]) => void;
  users: UserAccount[];
  activeUser: UserAccount;
  onUpdateUsers: (next: UserAccount[]) => void;
  onSwitchUser: (userId: string) => void;
  monthLocks: Record<MonthKey, MonthLockSetting>;
  onUpdateMonthLocks: (next: Record<MonthKey, MonthLockSetting>) => void;
  webPushEnabled: boolean;
  webPushPermission: WebPushPermissionState;
  onEnableWebPush: () => Promise<void>;
  onToggleWebPush: (enabled: boolean) => void;
  onTestWebPush: () => void;
  canManageCategories: boolean;
  canManageRoles: boolean;
  canManageMonthLocks: boolean;
}

const CATEGORY_SECTIONS: {
  key: keyof SystemCategories;
  title: string;
  description: string;
  placeholder: string;
}[] = [
  {
    key: 'plans',
    title: 'Plans / Packages',
    description: 'Appears in Product Collection Plan and Phone Call Package dropdowns.',
    placeholder: 'e.g. 60 Mbps Ultra',
  },
  {
    key: 'reasonsForLeaving',
    title: 'Reasons for Leaving',
    description: 'Used in Product Collection and Dashboard churn analytics.',
    placeholder: 'e.g. Office Relocated',
  },
  {
    key: 'lineCategories',
    title: 'Line Categories',
    description: 'Fiber, Fiber Console, CAT, CAT Console, or custom line types.',
    placeholder: 'e.g. Dedicated Fiber',
  },
  {
    key: 'openByStaff',
    title: 'Open By Technicians',
    description: 'Dropdown options for assigning field recovery staff in Product Collection.',
    placeholder: 'e.g. Ashikur Rahman',
  },
  {
    key: 'callReasons',
    title: 'Phone Call Reasons',
    description: 'Dropdown reasons available when logging 1st and 2nd calls.',
    placeholder: 'e.g. Payment Link Sent',
  },
  {
    key: 'equipmentStatuses',
    title: 'Equipment Status Options',
    description: 'Dropdown values for ONU, Fiber, TJ, and Adapter columns.',
    placeholder: 'e.g. Returned to Office',
  },
];

export const SettingsView: React.FC<SettingsViewProps> = ({
  initialSubTab,
  categories,
  onUpdateCategories,
  officeRules,
  onUpdateOfficeRules,
  roles,
  onUpdateRoles,
  users,
  activeUser,
  onUpdateUsers,
  onSwitchUser,
  monthLocks,
  onUpdateMonthLocks,
  webPushEnabled,
  webPushPermission,
  onEnableWebPush,
  onToggleWebPush,
  onTestWebPush,
  canManageCategories,
  canManageRoles,
  canManageMonthLocks,
}) => {
  const [subTab, setSubTab] = useState<SettingsTab>(initialSubTab ?? 'categories');
  const [categoryInputs, setCategoryInputs] = useState<Record<string, string>>({});

  // Office Cust ID sequence management state
  const [newOfficeName, setNewOfficeName] = useState('');
  const [newOfficeStart, setNewOfficeStart] = useState('');
  const [newOfficeEnd, setNewOfficeEnd] = useState('');
  const [newOfficeColor, setNewOfficeColor] = useState<OfficeBadgeColor>('amber');
  const [officeFormError, setOfficeFormError] = useState('');
  const [testCustIdInput, setTestCustIdInput] = useState('');
  const [editingOffice, setEditingOffice] = useState<{
    id: string;
    officeName: string;
    startCustId: string;
    endCustId: string;
    color: OfficeBadgeColor;
  } | null>(null);

  // Inline category editing state
  const [editingCategory, setEditingCategory] = useState<{
    key: keyof SystemCategories;
    oldValue: string;
    draft: string;
  } | null>(null);

  // User inline editing & per-user permission modal state
  const [editingUser, setEditingUser] = useState<{
    id: string;
    name: string;
    email: string;
    department: string;
    roleId: string;
    active: boolean;
  } | null>(null);
  const [permModalUserId, setPermModalUserId] = useState<string | null>(null);

  useEffect(() => {
    if (initialSubTab) {
      setSubTab(initialSubTab);
    }
  }, [initialSubTab]);

  // Role creation state
  const [newRoleName, setNewRoleName] = useState('');
  const [newRoleDesc, setNewRoleDesc] = useState('');

  // User creation state
  const [newUserName, setNewUserName] = useState('');
  const [newUserEmail, setNewUserEmail] = useState('');
  const [newUserDept, setNewUserDept] = useState('');
  const [newUserRoleId, setNewUserRoleId] = useState(roles[0]?.id ?? '');

  const handleAddCategoryOption = (key: keyof SystemCategories) => {
    const val = (categoryInputs[key] ?? '').trim();
    if (!val) return;
    if (
      categories[key].some((item) => item.toLowerCase() === val.toLowerCase())
    ) {
      return;
    }
    onUpdateCategories({
      ...categories,
      [key]: [...categories[key], val],
    });
    setCategoryInputs((prev) => ({ ...prev, [key]: '' }));
  };

  const handleRemoveCategoryOption = (
    key: keyof SystemCategories,
    value: string
  ) => {
    onUpdateCategories({
      ...categories,
      [key]: categories[key].filter((item) => item !== value),
    });
  };

  const handleSaveCategoryEdit = () => {
    if (!editingCategory) return;
    const trimmed = editingCategory.draft.trim();
    if (!trimmed) return;
    if (trimmed === editingCategory.oldValue) {
      setEditingCategory(null);
      return;
    }
    const duplicate = categories[editingCategory.key].some(
      (item) =>
        item !== editingCategory.oldValue &&
        item.toLowerCase() === trimmed.toLowerCase()
    );
    if (duplicate) return;

    onUpdateCategories(
      {
        ...categories,
        [editingCategory.key]: categories[editingCategory.key].map((item) =>
          item === editingCategory.oldValue ? trimmed : item
        ),
      },
      {
        key: editingCategory.key,
        oldValue: editingCategory.oldValue,
        newValue: trimmed,
      }
    );
    setEditingCategory(null);
  };

  const handleSaveEditedUser = () => {
    if (!editingUser || !editingUser.name.trim() || !editingUser.email.trim()) return;
    onUpdateUsers(
      users.map((u) =>
        u.id === editingUser.id
          ? {
              ...u,
              name: editingUser.name.trim(),
              email: editingUser.email.trim(),
              department: editingUser.department.trim() || 'Operations',
              roleId: editingUser.roleId,
              active: u.id === activeUser.id ? true : editingUser.active,
            }
          : u
      )
    );
    setEditingUser(null);
  };

  const handleDeleteUser = (userId: string) => {
    if (userId === activeUser.id) return;
    onUpdateUsers(users.filter((u) => u.id !== userId));
  };

  const permModalUser = permModalUserId
    ? users.find((u) => u.id === permModalUserId) ?? null
    : null;

  const handleToggleUserCustomMode = (user: UserAccount, enableCustom: boolean) => {
    const rolePerms =
      roles.find((r) => r.id === user.roleId)?.permissions ?? [];
    onUpdateUsers(
      users.map((u) =>
        u.id === user.id
          ? {
              ...u,
              customPermissions: enableCustom ? [...rolePerms] : undefined,
            }
          : u
      )
    );
  };

  const handleToggleUserPermission = (user: UserAccount, perm: PermissionKey) => {
    const basePerms =
      user.customPermissions ??
      roles.find((r) => r.id === user.roleId)?.permissions ??
      [];
    const exists = basePerms.includes(perm);
    const nextPerms = exists
      ? basePerms.filter((p) => p !== perm)
      : [...basePerms, perm];
    onUpdateUsers(
      users.map((u) =>
        u.id === user.id ? { ...u, customPermissions: nextPerms } : u
      )
    );
  };

  const handleMonthLockModeChange = (month: MonthKey, mode: MonthLockMode) => {
    onUpdateMonthLocks({
      ...monthLocks,
      [month]: {
        ...(monthLocks[month] ?? { month, mode: 'auto' }),
        month,
        mode,
      },
    });
  };

  const handleMonthControllerChange = (month: MonthKey, userId: string) => {
    const matched = users.find((u) => u.id === userId);
    onUpdateMonthLocks({
      ...monthLocks,
      [month]: {
        ...(monthLocks[month] ?? { month, mode: 'auto' }),
        month,
        assignedControllerUserId: matched?.id,
        assignedControllerName: matched?.name,
      },
    });
  };

  const handleAddOfficeRule = (e: React.FormEvent) => {
    e.preventDefault();
    setOfficeFormError('');
    const name = newOfficeName.trim();
    const start = Number.parseInt(newOfficeStart.replace(/[^0-9]/g, ''), 10);
    const end = Number.parseInt(newOfficeEnd.replace(/[^0-9]/g, ''), 10);
    if (!name || Number.isNaN(start) || Number.isNaN(end)) {
      setOfficeFormError('Enter Office Name, Start Cust ID, and End Cust ID.');
      return;
    }
    if (start < 0 || end < start) {
      setOfficeFormError('End Cust ID must be greater than or equal to Start Cust ID.');
      return;
    }
    const overlap = findOverlappingOfficeRule(officeRules, start, end);
    if (overlap) {
      setOfficeFormError(
        `Range ${formatCustIdRange(start, end)} overlaps with "${overlap.officeName}" (${formatCustIdRange(overlap.startCustId, overlap.endCustId)}).`
      );
      return;
    }
    const rule: OfficeSequenceRule = {
      id: `office-${Date.now()}`,
      officeName: name,
      startCustId: start,
      endCustId: end,
      assignedUserIds: [],
      color: newOfficeColor,
    };
    onUpdateOfficeRules(
      [...officeRules, rule].sort((a, b) => a.startCustId - b.startCustId)
    );
    setNewOfficeName('');
    setNewOfficeStart('');
    setNewOfficeEnd('');
  };

  const handleSaveOfficeEdit = () => {
    if (!editingOffice) return;
    setOfficeFormError('');
    const name = editingOffice.officeName.trim();
    const start = Number.parseInt(
      editingOffice.startCustId.replace(/[^0-9]/g, ''),
      10
    );
    const end = Number.parseInt(
      editingOffice.endCustId.replace(/[^0-9]/g, ''),
      10
    );
    if (!name || Number.isNaN(start) || Number.isNaN(end) || end < start) {
      setOfficeFormError(
        'Enter a valid Office Name and Cust ID range (End >= Start).'
      );
      return;
    }
    const overlap = findOverlappingOfficeRule(
      officeRules,
      start,
      end,
      editingOffice.id
    );
    if (overlap) {
      setOfficeFormError(
        `Range ${formatCustIdRange(start, end)} overlaps with "${overlap.officeName}" (${formatCustIdRange(overlap.startCustId, overlap.endCustId)}).`
      );
      return;
    }
    onUpdateOfficeRules(
      officeRules
        .map((r) =>
          r.id === editingOffice.id
            ? {
                ...r,
                officeName: name,
                startCustId: start,
                endCustId: end,
                color: editingOffice.color,
              }
            : r
        )
        .sort((a, b) => a.startCustId - b.startCustId)
    );
    setEditingOffice(null);
  };

  const handleToggleOfficeStaff = (officeId: string, userId: string) => {
    onUpdateOfficeRules(
      officeRules.map((rule) => {
        if (rule.id !== officeId) return rule;
        const exists = rule.assignedUserIds.includes(userId);
        return {
          ...rule,
          assignedUserIds: exists
            ? rule.assignedUserIds.filter((id) => id !== userId)
            : [...rule.assignedUserIds, userId],
        };
      })
    );
  };

  const handleDeleteOfficeRule = (officeId: string) => {
    onUpdateOfficeRules(officeRules.filter((r) => r.id !== officeId));
  };

  const testedOfficeMatch = testCustIdInput.trim()
    ? resolveOfficeByCustId(testCustIdInput, officeRules)
    : null;

  const handleTogglePermission = (roleId: string, perm: PermissionKey) => {
    onUpdateRoles(
      roles.map((r) => {
        if (r.id !== roleId) return r;
        const exists = r.permissions.includes(perm);
        return {
          ...r,
          permissions: exists
            ? r.permissions.filter((p) => p !== perm)
            : [...r.permissions, perm],
        };
      })
    );
  };

  const handleAddRole = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newRoleName.trim()) return;
    const role: RoleDefinition = {
      id: `role-${Date.now()}`,
      name: newRoleName.trim(),
      description: newRoleDesc.trim() || 'Custom portal role',
      permissions: ['view_dashboard'],
    };
    onUpdateRoles([...roles, role]);
    setNewRoleName('');
    setNewRoleDesc('');
  };

  const handleAddUser = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newUserName.trim() || !newUserEmail.trim()) return;
    const user: UserAccount = {
      id: `usr-${Date.now()}`,
      name: newUserName.trim(),
      email: newUserEmail.trim(),
      roleId: newUserRoleId || roles[0]?.id || '',
      department: newUserDept.trim() || 'Operations',
      active: true,
    };
    onUpdateUsers([...users, user]);
    setNewUserName('');
    setNewUserEmail('');
    setNewUserDept('');
  };

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col xl:flex-row xl:items-end justify-between gap-4">
        <div className="min-w-0">
          <h1 className="font-display text-2xl sm:text-[28px] font-bold tracking-tight text-slate-900">
            System Settings
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Configure dropdown categories, user control &amp; permissions, 1–31 month sheet locks, and Web Push alerts
          </p>
        </div>

        {/* Sub-tab Segmented Bar */}
        <div
          role="tablist"
          aria-label="Settings sections"
          className="inline-flex items-center p-1 rounded-2xl glass-panel self-start xl:shrink-0 max-w-full overflow-x-auto portal-scroll"
        >
          {(
            [
              { id: 'categories', label: 'Dropdown Categories', icon: SlidersHorizontal },
              { id: 'office_sequences', label: 'Office Cust IDs', icon: Building2 },
              { id: 'roles', label: 'User Control & Permissions', icon: Shield },
              { id: 'month_locks', label: 'Month Locks & Push', icon: Lock },
            ] as const
          ).map((t) => {
            const Icon = t.icon;
            const active = subTab === t.id;
            return (
              <button
                key={t.id}
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => setSubTab(t.id)}
                className={`px-3.5 py-2 rounded-xl text-xs font-semibold flex items-center gap-1.5 transition-all whitespace-nowrap cursor-pointer ${
                  active
                    ? 'bg-[#0071e3] text-white shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Icon className="w-3.5 h-3.5" />
                {t.label}
              </button>
            );
          })}
        </div>
      </div>

      {/* TAB 1: DROPDOWN CATEGORIES */}
      {subTab === 'categories' && (
        <div className="space-y-4">
          {!canManageCategories && (
            <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
              Your active role ({roles.find((r) => r.id === activeUser.roleId)?.name}) has view-only access to dropdown categories. Switch to Super Admin or Operations Manager to edit.
            </div>
          )}

          <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
            {CATEGORY_SECTIONS.map((section) => {
              const items = categories[section.key];
              return (
                <section
                  key={section.key}
                  className="glass-panel rounded-2xl p-5 flex flex-col justify-between"
                >
                  <div>
                    <div className="flex items-baseline justify-between gap-2">
                      <h2 className="font-display text-base font-bold text-slate-900">
                        {section.title}
                      </h2>
                      <span className="font-mono text-xs tabular-nums text-slate-400">
                        {items.length} options
                      </span>
                    </div>
                    <p className="text-xs text-slate-500 mt-0.5">
                      {section.description}
                    </p>

                    <ul className="mt-4 divide-y divide-slate-200/60 max-h-72 overflow-y-auto portal-scroll">
                      {items.map((opt) => {
                        const isEditing =
                          editingCategory?.key === section.key &&
                          editingCategory.oldValue === opt;
                        return (
                          <li
                            key={opt}
                            className="py-2 flex items-center justify-between gap-2 text-xs text-slate-800"
                          >
                            {isEditing ? (
                              <div className="flex-1 flex items-center gap-1.5">
                                <input
                                  type="text"
                                  autoFocus
                                  value={editingCategory.draft}
                                  onChange={(e) =>
                                    setEditingCategory({
                                      ...editingCategory,
                                      draft: e.target.value,
                                    })
                                  }
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      handleSaveCategoryEdit();
                                    } else if (e.key === 'Escape') {
                                      setEditingCategory(null);
                                    }
                                  }}
                                  aria-label={`Edit ${opt} in ${section.title}`}
                                  className="glass-input flex-1 px-2.5 py-1 text-xs rounded-lg"
                                />
                                <button
                                  type="button"
                                  onClick={handleSaveCategoryEdit}
                                  aria-label={`Save edit for ${opt}`}
                                  className="p-1.5 rounded-lg bg-[#0071e3] text-white hover:bg-[#0062c4] cursor-pointer"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingCategory(null)}
                                  aria-label="Cancel edit"
                                  className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 cursor-pointer"
                                >
                                  <X className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            ) : (
                              <>
                                <span className="font-medium truncate">{opt}</span>
                                {canManageCategories && (
                                  <div className="flex items-center gap-1 shrink-0">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setEditingCategory({
                                          key: section.key,
                                          oldValue: opt,
                                          draft: opt,
                                        })
                                      }
                                      aria-label={`Edit ${opt} in ${section.title}`}
                                      title={`Edit ${opt}`}
                                      className="p-1 rounded-lg text-slate-400 hover:text-[#0071e3] hover:bg-blue-50 transition-colors cursor-pointer"
                                    >
                                      <Pencil className="w-3.5 h-3.5" />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleRemoveCategoryOption(section.key, opt)
                                      }
                                      aria-label={`Remove ${opt} from ${section.title}`}
                                      title={`Remove ${opt}`}
                                      className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                                    >
                                      <X className="w-3.5 h-3.5" />
                                    </button>
                                  </div>
                                )}
                              </>
                            )}
                          </li>
                        );
                      })}
                    </ul>
                  </div>

                  {canManageCategories && (
                    <form
                      onSubmit={(e) => {
                        e.preventDefault();
                        handleAddCategoryOption(section.key);
                      }}
                      className="mt-4 pt-3 border-t border-slate-200/60 flex items-center gap-2"
                    >
                      <input
                        type="text"
                        value={categoryInputs[section.key] ?? ''}
                        onChange={(e) =>
                          setCategoryInputs((prev) => ({
                            ...prev,
                            [section.key]: e.target.value,
                          }))
                        }
                        placeholder={section.placeholder}
                        aria-label={`New option for ${section.title}`}
                        className="glass-input flex-1 px-3 py-2 text-xs rounded-xl"
                      />
                      <button
                        type="submit"
                        className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl whitespace-nowrap cursor-pointer"
                      >
                        Add
                      </button>
                    </form>
                  )}
                </section>
              );
            })}
          </div>
        </div>
      )}

      {/* TAB 2: OFFICE CUST ID SEQUENCES */}
      {subTab === 'office_sequences' && (
        <div className="space-y-6">
          {!canManageCategories && (
            <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
              Your active role has view-only access to Office Cust ID ranges. Switch to Super Admin or Operations Manager to edit ranges or assign calling staff.
            </div>
          )}

          {/* Live Cust ID -> Office Lookup Tester */}
          <section className="glass-panel rounded-2xl p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div>
              <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
                <Building2 className="w-4 h-4 text-[#0071e3]" />
                Cust ID Sequence → Office Mapping
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Define Cust ID number ranges per office (e.g., <span className="font-mono font-semibold text-slate-700">01 – 3999</span> → Head Office, <span className="font-mono font-semibold text-slate-700">5000 – 5999</span> → Sonadanga Office). Phone Call automatically assigns every subscriber to its office for office-wise calling.
              </p>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={testCustIdInput}
                  onChange={(e) => setTestCustIdInput(e.target.value)}
                  placeholder="Test Cust ID (e.g. 5240)"
                  aria-label="Test Cust ID office lookup"
                  className="glass-input pl-8 pr-3 py-2 text-xs rounded-xl font-mono w-48"
                />
              </div>
              {testCustIdInput.trim() && (
                <span
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold border whitespace-nowrap ${
                    testedOfficeMatch
                      ? OFFICE_COLOR_BADGES[testedOfficeMatch.color]
                      : 'bg-slate-100 text-slate-500 border-slate-200'
                  }`}
                >
                  {testedOfficeMatch ? `→ ${testedOfficeMatch.officeName}` : 'No Matching Office'}
                </span>
              )}
            </div>
          </section>

          {/* Office Ranges Table & Calling Staff Assignment */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h2 className="font-display text-base font-bold text-slate-900">
                  Configured Office Cust ID Ranges ({officeRules.length})
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Assign which calling agents handle each office — updates Phone Call office tabs immediately
                </p>
              </div>
            </div>

            {officeFormError && (
              <div
                role="alert"
                className="rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2.5 text-xs font-medium text-rose-700"
              >
                {officeFormError}
              </div>
            )}

            <div className="overflow-x-auto portal-scroll">
              <table className="w-full text-left border-collapse min-w-[780px]">
                <thead>
                  <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500">
                    <th className="py-2.5 px-3">Office Name</th>
                    <th className="py-2.5 px-3">Cust ID Sequence</th>
                    <th className="py-2.5 px-3">Assigned Calling Staff</th>
                    <th className="py-2.5 px-3 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/50 text-xs">
                  {officeRules.map((rule) => {
                    const isEditing = editingOffice?.id === rule.id;
                    return (
                      <tr key={rule.id} className="hover:bg-blue-50/40 align-middle">
                        <td className="py-3 px-3">
                          {isEditing ? (
                            <div className="flex items-center gap-2">
                              <input
                                type="text"
                                value={editingOffice.officeName}
                                onChange={(e) =>
                                  setEditingOffice({
                                    ...editingOffice,
                                    officeName: e.target.value,
                                  })
                                }
                                className="glass-input px-2.5 py-1 text-xs rounded-lg w-40"
                              />
                              <select
                                value={editingOffice.color}
                                onChange={(e) =>
                                  setEditingOffice({
                                    ...editingOffice,
                                    color: e.target.value as OfficeBadgeColor,
                                  })
                                }
                                className="glass-input px-2 py-1 text-xs rounded-lg"
                              >
                                <option value="blue">Blue</option>
                                <option value="emerald">Emerald</option>
                                <option value="violet">Violet</option>
                                <option value="amber">Amber</option>
                                <option value="rose">Rose</option>
                                <option value="cyan">Cyan</option>
                              </select>
                            </div>
                          ) : (
                            <span
                              className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-semibold border ${OFFICE_COLOR_BADGES[rule.color]}`}
                            >
                              <Building2 className="w-3 h-3" />
                              {rule.officeName}
                            </span>
                          )}
                        </td>

                        <td className="py-3 px-3 whitespace-nowrap">
                          {isEditing ? (
                            <div className="inline-flex items-center gap-1.5">
                              <input
                                type="text"
                                value={editingOffice.startCustId}
                                onChange={(e) =>
                                  setEditingOffice({
                                    ...editingOffice,
                                    startCustId: e.target.value,
                                  })
                                }
                                placeholder="01"
                                className="glass-input px-2 py-1 text-xs rounded-lg font-mono w-20"
                              />
                              <span className="text-slate-400">–</span>
                              <input
                                type="text"
                                value={editingOffice.endCustId}
                                onChange={(e) =>
                                  setEditingOffice({
                                    ...editingOffice,
                                    endCustId: e.target.value,
                                  })
                                }
                                placeholder="3999"
                                className="glass-input px-2 py-1 text-xs rounded-lg font-mono w-24"
                              />
                            </div>
                          ) : (
                            <span className="font-mono font-semibold text-slate-800 bg-slate-100/90 px-2.5 py-1 rounded-lg">
                              {formatCustIdRange(rule.startCustId, rule.endCustId)}
                            </span>
                          )}
                        </td>

                        <td className="py-3 px-3">
                          <div className="flex flex-wrap gap-1.5">
                            {users
                              .filter((u) => u.active)
                              .map((u) => {
                                const selected = rule.assignedUserIds.includes(u.id);
                                return (
                                  <button
                                    key={u.id}
                                    type="button"
                                    disabled={!canManageCategories}
                                    onClick={() =>
                                      handleToggleOfficeStaff(rule.id, u.id)
                                    }
                                    className={`px-2 py-0.5 rounded-full text-[11px] font-medium border transition-colors cursor-pointer disabled:cursor-not-allowed ${
                                      selected
                                        ? 'bg-[#0071e3] text-white border-[#0071e3]'
                                        : 'bg-white/80 text-slate-500 border-slate-200 hover:border-blue-300 hover:text-slate-800'
                                    }`}
                                  >
                                    {selected && '✓ '}
                                    {u.name}
                                  </button>
                                );
                              })}
                          </div>
                        </td>

                        <td className="py-3 px-3 text-right whitespace-nowrap">
                          {isEditing ? (
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={handleSaveOfficeEdit}
                                className="px-2.5 py-1 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-lg cursor-pointer"
                              >
                                Save
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  setEditingOffice(null);
                                  setOfficeFormError('');
                                }}
                                className="px-2 py-1 text-xs text-slate-600 hover:bg-slate-100 rounded-lg cursor-pointer"
                              >
                                Cancel
                              </button>
                            </div>
                          ) : (
                            canManageCategories && (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => {
                                    setOfficeFormError('');
                                    setEditingOffice({
                                      id: rule.id,
                                      officeName: rule.officeName,
                                      startCustId:
                                        rule.startCustId < 10
                                          ? String(rule.startCustId).padStart(2, '0')
                                          : String(rule.startCustId),
                                      endCustId: String(rule.endCustId),
                                      color: rule.color,
                                    });
                                  }}
                                  aria-label={`Edit office ${rule.officeName}`}
                                  className="p-1.5 rounded-lg text-slate-400 hover:text-[#0071e3] hover:bg-blue-50 cursor-pointer"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeleteOfficeRule(rule.id)}
                                  aria-label={`Delete office ${rule.officeName}`}
                                  className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            )
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {canManageCategories && (
              <form
                onSubmit={handleAddOfficeRule}
                className="pt-4 border-t border-slate-200/60 grid grid-cols-1 sm:grid-cols-5 gap-2.5"
              >
                <input
                  type="text"
                  required
                  value={newOfficeName}
                  onChange={(e) => setNewOfficeName(e.target.value)}
                  placeholder="Office Name (e.g. Khulna Office)"
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                />
                <input
                  type="text"
                  required
                  value={newOfficeStart}
                  onChange={(e) => setNewOfficeStart(e.target.value)}
                  placeholder="From Cust ID (e.g. 6000)"
                  className="glass-input px-3 py-2 text-xs rounded-xl font-mono"
                />
                <input
                  type="text"
                  required
                  value={newOfficeEnd}
                  onChange={(e) => setNewOfficeEnd(e.target.value)}
                  placeholder="To Cust ID (e.g. 6999)"
                  className="glass-input px-3 py-2 text-xs rounded-xl font-mono"
                />
                <select
                  value={newOfficeColor}
                  onChange={(e) =>
                    setNewOfficeColor(e.target.value as OfficeBadgeColor)
                  }
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                >
                  <option value="blue">Blue Badge</option>
                  <option value="emerald">Emerald Badge</option>
                  <option value="violet">Violet Badge</option>
                  <option value="amber">Amber Badge</option>
                  <option value="rose">Rose Badge</option>
                  <option value="cyan">Cyan Badge</option>
                </select>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl inline-flex items-center justify-center gap-1.5 cursor-pointer whitespace-nowrap"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add Office Range
                </button>
              </form>
            )}
          </section>
        </div>
      )}

      {/* TAB 3: ROLES, PERMISSIONS & TEAM ACCOUNTS */}
      {subTab === 'roles' && (
        <div className="space-y-6">
          {!canManageRoles && (
            <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
              Your active role has read-only access to Role &amp; User management. Switch to Super Admin in the left sidebar account menu to modify permissions.
            </div>
          )}

          {/* User Control — Staff Accounts, Edit, Delete & Per-User Permissions */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-4">
              <div>
                <h2 className="font-display text-base font-bold text-slate-900">
                  User Control &amp; Active Operator
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Add, edit, activate/deactivate staff accounts, assign roles, or customize per-user permissions
                </p>
              </div>
            </div>

            <div className="overflow-x-auto portal-scroll">
              <table className="w-full text-left border-collapse min-w-[820px]">
                <thead>
                  <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500">
                    <th className="py-2.5 px-3">Name</th>
                    <th className="py-2.5 px-3">Email</th>
                    <th className="py-2.5 px-3">Department</th>
                    <th className="py-2.5 px-3">Office</th>
                    <th className="py-2.5 px-3">Assigned Role</th>
                    <th className="py-2.5 px-3">Permissions</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/50 text-xs">
                  {users.map((user) => {
                    const isCurrent = user.id === activeUser.id;
                    const isEditingRow = editingUser?.id === user.id;
                    const hasCustom = Array.isArray(user.customPermissions);
                    const effPermCount = hasCustom
                      ? user.customPermissions!.length
                      : roles.find((r) => r.id === user.roleId)?.permissions.length ?? 0;

                    return (
                      <tr key={user.id} className="hover:bg-blue-50/40">
                        <td className="py-2.5 px-3 font-semibold text-slate-900">
                          {isEditingRow ? (
                            <input
                              type="text"
                              value={editingUser.name}
                              onChange={(e) =>
                                setEditingUser({ ...editingUser, name: e.target.value })
                              }
                              className="glass-input px-2 py-1 text-xs rounded-lg w-36"
                            />
                          ) : (
                            user.name
                          )}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-600">
                          {isEditingRow ? (
                            <input
                              type="email"
                              value={editingUser.email}
                              onChange={(e) =>
                                setEditingUser({ ...editingUser, email: e.target.value })
                              }
                              className="glass-input px-2 py-1 text-xs rounded-lg w-44"
                            />
                          ) : (
                            user.email
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-slate-600">
                          {isEditingRow ? (
                            <input
                              type="text"
                              value={editingUser.department}
                              onChange={(e) =>
                                setEditingUser({
                                  ...editingUser,
                                  department: e.target.value,
                                })
                              }
                              className="glass-input px-2 py-1 text-xs rounded-lg w-32"
                            />
                          ) : (
                            user.department
                          )}
                        </td>
                        <td className="py-2.5 px-3">
                          {canManageRoles ? (
                            <select
                              aria-label={`Primary office for ${user.name}`}
                              value={user.assignedOfficeId ?? ''}
                              onChange={(e) =>
                                onUpdateUsers(
                                  users.map((u) =>
                                    u.id === user.id
                                      ? {
                                          ...u,
                                          assignedOfficeId: e.target.value || undefined,
                                        }
                                      : u
                                  )
                                )
                              }
                              className="glass-input px-2 py-1 text-xs rounded-lg"
                            >
                              <option value="">All Offices</option>
                              {officeRules.map((o) => (
                                <option key={o.id} value={o.id}>
                                  {o.officeName}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <span className="text-slate-700">
                              {officeRules.find((o) => o.id === user.assignedOfficeId)
                                ?.officeName ?? 'All Offices'}
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3">
                          {isEditingRow ? (
                            <select
                              value={editingUser.roleId}
                              onChange={(e) =>
                                setEditingUser({ ...editingUser, roleId: e.target.value })
                              }
                              className="glass-input px-2 py-1 text-xs rounded-lg"
                            >
                              {roles.map((r) => (
                                <option key={r.id} value={r.id}>
                                  {r.name}
                                </option>
                              ))}
                            </select>
                          ) : canManageRoles ? (
                            <select
                              aria-label={`Role for ${user.name}`}
                              value={user.roleId}
                              onChange={(e) =>
                                onUpdateUsers(
                                  users.map((u) =>
                                    u.id === user.id
                                      ? { ...u, roleId: e.target.value }
                                      : u
                                  )
                                )
                              }
                              className="glass-input px-2.5 py-1 text-xs rounded-lg"
                            >
                              {roles.map((r) => (
                                <option key={r.id} value={r.id}>
                                  {r.name}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <span className="text-slate-700">
                              {roles.find((r) => r.id === user.roleId)?.name ?? 'Staff'}
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3">
                          <button
                            type="button"
                            disabled={!canManageRoles}
                            onClick={() => setPermModalUserId(user.id)}
                            className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold border transition-colors cursor-pointer disabled:opacity-60 ${
                              hasCustom
                                ? 'bg-blue-50 text-[#0071e3] border-blue-200 hover:bg-blue-100'
                                : 'bg-white/80 text-slate-600 border-slate-200/80 hover:bg-white'
                            }`}
                          >
                            <KeyRound className="w-3 h-3" />
                            {hasCustom ? `Custom (${effPermCount})` : `Role (${effPermCount})`}
                          </button>
                        </td>
                        <td className="py-2.5 px-3">
                          {isEditingRow && !isCurrent ? (
                            <label className="inline-flex items-center gap-1.5 text-xs cursor-pointer">
                              <input
                                type="checkbox"
                                checked={editingUser.active}
                                onChange={(e) =>
                                  setEditingUser({
                                    ...editingUser,
                                    active: e.target.checked,
                                  })
                                }
                                className="accent-[#0071e3]"
                              />
                              Active
                            </label>
                          ) : (
                            <span
                              className={`text-[11px] font-semibold px-2 py-0.5 rounded-full ${
                                user.active
                                  ? 'bg-emerald-50 text-emerald-700'
                                  : 'bg-slate-100 text-slate-500'
                              }`}
                            >
                              {user.active ? 'Active' : 'Disabled'}
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            {isEditingRow ? (
                              <>
                                <button
                                  type="button"
                                  onClick={handleSaveEditedUser}
                                  className="px-2.5 py-1 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-lg cursor-pointer"
                                >
                                  Save
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingUser(null)}
                                  className="px-2 py-1 text-xs text-slate-600 hover:bg-slate-100 rounded-lg cursor-pointer"
                                >
                                  Cancel
                                </button>
                              </>
                            ) : (
                              <>
                                {isCurrent ? (
                                  <span className="inline-flex items-center gap-1 text-xs font-semibold text-[#0071e3] mr-1">
                                    <UserCheck className="w-3.5 h-3.5" />
                                    Active
                                  </span>
                                ) : user.active ? (
                                  <button
                                    type="button"
                                    onClick={() => onSwitchUser(user.id)}
                                    className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-lg cursor-pointer whitespace-nowrap"
                                  >
                                    Switch To
                                  </button>
                                ) : null}
                                {canManageRoles && (
                                  <>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setEditingUser({
                                          id: user.id,
                                          name: user.name,
                                          email: user.email,
                                          department: user.department,
                                          roleId: user.roleId,
                                          active: user.active,
                                        })
                                      }
                                      aria-label={`Edit user ${user.name}`}
                                      className="p-1.5 rounded-lg text-slate-400 hover:text-[#0071e3] hover:bg-blue-50 cursor-pointer"
                                    >
                                      <Pencil className="w-3.5 h-3.5" />
                                    </button>
                                    {!isCurrent && (
                                      <button
                                        type="button"
                                        onClick={() => handleDeleteUser(user.id)}
                                        aria-label={`Delete user ${user.name}`}
                                        className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 cursor-pointer"
                                      >
                                        <Trash2 className="w-3.5 h-3.5" />
                                      </button>
                                    )}
                                  </>
                                )}
                              </>
                            )}
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {canManageRoles && (
              <form
                onSubmit={handleAddUser}
                className="mt-4 pt-4 border-t border-slate-200/60 grid grid-cols-1 sm:grid-cols-5 gap-2.5"
              >
                <input
                  type="text"
                  required
                  value={newUserName}
                  onChange={(e) => setNewUserName(e.target.value)}
                  placeholder="Staff full name"
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                />
                <input
                  type="email"
                  required
                  value={newUserEmail}
                  onChange={(e) => setNewUserEmail(e.target.value)}
                  placeholder="Email address"
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                />
                <input
                  type="text"
                  value={newUserDept}
                  onChange={(e) => setNewUserDept(e.target.value)}
                  placeholder="Department"
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                />
                <select
                  value={newUserRoleId}
                  onChange={(e) => setNewUserRoleId(e.target.value)}
                  className="glass-input px-3 py-2 text-xs rounded-xl"
                >
                  {roles.map((r) => (
                    <option key={r.id} value={r.id}>
                      {r.name}
                    </option>
                  ))}
                </select>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer whitespace-nowrap"
                >
                  Add Staff Account
                </button>
              </form>
            )}
          </section>

          {/* Role Permission Matrix */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6">
            <div className="mb-4">
              <h2 className="font-display text-base font-bold text-slate-900">
                Role Permission Matrix
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Granular access controls applied immediately across Product Collection, Phone Call, Export, and Settings
              </p>
            </div>

            <div className="overflow-x-auto portal-scroll">
              <table className="w-full text-left border-collapse min-w-[740px]">
                <thead>
                  <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500">
                    <th className="py-2.5 px-3">Permission</th>
                    {roles.map((role) => (
                      <th key={role.id} className="py-2.5 px-3 text-center whitespace-nowrap">
                        {role.name}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/50 text-xs">
                  {ALL_PERMISSIONS.map((perm) => (
                    <tr key={perm.key} className="hover:bg-blue-50/40">
                      <td className="py-2.5 px-3">
                        <span className="font-medium text-slate-800">
                          {perm.label}
                        </span>
                        <span className="ml-2 text-[11px] text-slate-400">
                          {perm.group}
                        </span>
                      </td>
                      {roles.map((role) => {
                        const checked = role.permissions.includes(perm.key);
                        return (
                          <td key={role.id} className="py-2.5 px-3 text-center">
                            <input
                              type="checkbox"
                              checked={checked}
                              disabled={!canManageRoles}
                              onChange={() =>
                                handleTogglePermission(role.id, perm.key)
                              }
                              aria-label={`${perm.label} for ${role.name}`}
                              className="h-4 w-4 rounded accent-[#0071e3] cursor-pointer disabled:cursor-not-allowed"
                            />
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {canManageRoles && (
              <form
                onSubmit={handleAddRole}
                className="mt-4 pt-4 border-t border-slate-200/60 flex flex-col sm:flex-row gap-2.5"
              >
                <input
                  type="text"
                  required
                  value={newRoleName}
                  onChange={(e) => setNewRoleName(e.target.value)}
                  placeholder="New role name (e.g. Billing Auditor)"
                  className="glass-input flex-1 px-3 py-2 text-xs rounded-xl"
                />
                <input
                  type="text"
                  value={newRoleDesc}
                  onChange={(e) => setNewRoleDesc(e.target.value)}
                  placeholder="Short description"
                  className="glass-input flex-1 px-3 py-2 text-xs rounded-xl"
                />
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl whitespace-nowrap cursor-pointer"
                >
                  Create Role
                </button>
              </form>
            )}
          </section>

          {/* Per-User Custom Permissions Modal */}
          {permModalUser && (
            <div
              role="dialog"
              aria-modal="true"
              aria-label={`Permissions for ${permModalUser.name}`}
              className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-sm flex items-center justify-center p-4"
            >
              <div className="glass-popover w-full max-w-2xl max-h-[88vh] rounded-3xl overflow-hidden flex flex-col">
                <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between">
                  <div>
                    <h3 className="font-display text-base font-bold text-slate-900">
                      User Permissions — {permModalUser.name}
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Role: {roles.find((r) => r.id === permModalUser.roleId)?.name ?? 'Staff'} ·{' '}
                      {permModalUser.email}
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setPermModalUserId(null)}
                    aria-label="Close permissions dialog"
                    className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>

                <div className="p-6 overflow-y-auto portal-scroll space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-2xl bg-blue-50/70 border border-blue-100 p-3.5 text-xs">
                    <div>
                      <p className="font-semibold text-slate-900">
                        Permission Mode:{' '}
                        {Array.isArray(permModalUser.customPermissions)
                          ? 'Custom Per-User Override'
                          : 'Inherited from Role'}
                      </p>
                      <p className="text-[11px] text-slate-600 mt-0.5">
                        Enable custom override to grant or revoke individual permissions for this user.
                      </p>
                    </div>
                    <div className="flex items-center gap-2">
                      {Array.isArray(permModalUser.customPermissions) ? (
                        <button
                          type="button"
                          onClick={() =>
                            handleToggleUserCustomMode(permModalUser, false)
                          }
                          className="px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 cursor-pointer"
                        >
                          Reset to Role Defaults
                        </button>
                      ) : (
                        <button
                          type="button"
                          onClick={() =>
                            handleToggleUserCustomMode(permModalUser, true)
                          }
                          className="px-3 py-1.5 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer"
                        >
                          Customize User Permissions
                        </button>
                      )}
                    </div>
                  </div>

                  <div className="divide-y divide-slate-200/60 border border-slate-200/70 rounded-2xl bg-white/75">
                    {ALL_PERMISSIONS.map((perm) => {
                      const effectiveList =
                        permModalUser.customPermissions ??
                        roles.find((r) => r.id === permModalUser.roleId)
                          ?.permissions ??
                        [];
                      const checked = effectiveList.includes(perm.key);
                      return (
                        <label
                          key={perm.key}
                          className="px-4 py-2.5 flex items-center justify-between gap-3 text-xs cursor-pointer hover:bg-blue-50/40"
                        >
                          <div>
                            <span className="font-medium text-slate-800">
                              {perm.label}
                            </span>
                            <span className="ml-2 text-[11px] text-slate-400">
                              {perm.group}
                            </span>
                          </div>
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() =>
                              handleToggleUserPermission(permModalUser, perm.key)
                            }
                            className="h-4 w-4 rounded accent-[#0071e3] cursor-pointer"
                          />
                        </label>
                      );
                    })}
                  </div>
                </div>

                <div className="px-6 py-3.5 border-t border-slate-200/70 flex justify-end">
                  <button
                    type="button"
                    onClick={() => setPermModalUserId(null)}
                    className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer"
                  >
                    Done
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* TAB 3: 1-31 MONTH LOCKS & WEB PUSH NOTIFICATIONS */}
      {subTab === 'month_locks' && (
        <div className="space-y-6">
          {/* Web Push Notifications Settings Card */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div>
                <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
                  <BellRing className="w-4 h-4 text-[#0071e3]" />
                  Web Push &amp; Inside-Software Live Notifications
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Instantly alert team members inside the portal and via browser push when calls are logged (agent, user, reason, call date), tasks are created, or collection rows are updated.
                </p>
              </div>
              <span
                className={`self-start sm:self-center text-[11px] font-semibold px-2.5 py-1 rounded-full ${
                  webPushPermission === 'granted'
                    ? 'bg-emerald-50 text-emerald-700'
                    : webPushPermission === 'denied'
                    ? 'bg-rose-50 text-rose-700'
                    : 'bg-amber-50 text-amber-700'
                }`}
              >
                Browser Permission:{' '}
                {webPushPermission === 'granted'
                  ? 'Granted'
                  : webPushPermission === 'denied'
                  ? 'Blocked'
                  : webPushPermission === 'unsupported'
                  ? 'Unsupported'
                  : 'Not Requested'}
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-3 pt-1">
              {webPushPermission !== 'granted' ? (
                <button
                  type="button"
                  disabled={webPushPermission === 'unsupported'}
                  onClick={() => void onEnableWebPush()}
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-xs cursor-pointer disabled:opacity-50"
                >
                  Enable Browser Web Push
                </button>
              ) : (
                <label className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl bg-white/80 border border-blue-200/80 text-xs font-medium text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={webPushEnabled}
                    onChange={(e) => onToggleWebPush(e.target.checked)}
                    className="h-4 w-4 rounded accent-[#0071e3] cursor-pointer"
                  />
                  Browser Web Push Active
                </label>
              )}

              <button
                type="button"
                onClick={onTestWebPush}
                className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl cursor-pointer"
              >
                Send Test Notification
              </button>
            </div>
          </section>

          {/* 1-31 Month Sheet Lock & Assigned Controller Rules */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6">
            <div className="mb-4">
              <h2 className="font-display text-base font-bold text-slate-900">
                Jan – Dec Monthly Sheet Lock Logic (Day 1–31)
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                In <strong className="text-slate-700">Auto (1–31)</strong> mode, each monthly Product Collection sheet stays open during its 1–31 window and automatically locks when the month closes. Even when locked, each row&apos;s <strong className="text-slate-700">Assigned User</strong> (and optional Month Controller below) retains edit control.
              </p>
            </div>

            {!canManageMonthLocks && (
              <div className="mb-4 rounded-xl bg-amber-50/80 border border-amber-200/70 px-3.5 py-2.5 text-xs text-amber-800">
                Your active account has read-only access to Month Lock configuration.
              </div>
            )}

            <div className="overflow-x-auto portal-scroll">
              <table className="w-full text-left border-collapse min-w-[740px]">
                <thead>
                  <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500">
                    <th className="py-2.5 px-3">Month Sheet</th>
                    <th className="py-2.5 px-3">1–31 Active Window</th>
                    <th className="py-2.5 px-3">Current Status</th>
                    <th className="py-2.5 px-3">Lock Policy</th>
                    <th className="py-2.5 px-3">Assigned Month Controller</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/50 text-xs">
                  {MONTHS.map((m) => {
                    const setting = monthLocks[m] ?? { month: m, mode: 'auto' as const };
                    const evalInfo = isMonthSheetLocked(m, monthLocks);
                    return (
                      <tr key={m} className="hover:bg-blue-50/40">
                        <td className="py-2.5 px-3 font-semibold text-slate-900">
                          {m}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-600 whitespace-nowrap">
                          {evalInfo.windowLabel}
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap">
                          {evalInfo.locked ? (
                            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-700 border border-amber-200/70">
                              <Lock className="w-3 h-3" />
                              Locked
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200/70">
                              <Unlock className="w-3 h-3" />
                              Open
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3">
                          <select
                            aria-label={`Lock policy for ${m}`}
                            disabled={!canManageMonthLocks}
                            value={setting.mode}
                            onChange={(e) =>
                              handleMonthLockModeChange(
                                m,
                                e.target.value as MonthLockMode
                              )
                            }
                            className="glass-input px-2.5 py-1 text-xs rounded-lg disabled:opacity-60"
                          >
                            <option value="auto">Auto (1–31 Window)</option>
                            <option value="locked">Force Locked</option>
                            <option value="unlocked">Unlocked Override</option>
                          </select>
                        </td>
                        <td className="py-2.5 px-3">
                          <select
                            aria-label={`Month controller for ${m}`}
                            disabled={!canManageMonthLocks}
                            value={setting.assignedControllerUserId ?? ''}
                            onChange={(e) =>
                              handleMonthControllerChange(m, e.target.value)
                            }
                            className="glass-input px-2.5 py-1 text-xs rounded-lg disabled:opacity-60"
                          >
                            <option value="">Row Assignees Only</option>
                            {users
                              .filter((u) => u.active)
                              .map((u) => (
                                <option key={u.id} value={u.id}>
                                  {u.name}
                                </option>
                              ))}
                          </select>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}
    </div>
  );
};
