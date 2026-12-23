import React, { useEffect, useState } from 'react';
import {
  BellRing,
  Check,
  KeyRound,
  Lock,
  Pencil,
  RefreshCw,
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
  PAGE_PERMISSION_MATRIX,
  PermissionKey,
  ReasonDoneRule,
  RoleDefinition,
  SystemCategories,
  UserAccount,
} from '../types/portal';
import {
  getAccessibleNavTabs,
  getReasonDoneRule,
  isMonthSheetLocked,
} from '../utils/portalLogic';
import { hashStaffPassword } from '../services/authApi';
import { FIXED_ADMIN_ACCOUNT, isFixedAdminUser } from '../data/seedData';
import { WebPushPermissionState } from '../utils/webPush';

export type SettingsTab =
  | 'categories'
  | 'roles'
  | 'month_locks';

type ArrayCategoryKey = Exclude<keyof SystemCategories, 'callReasonRules'>;

interface SettingsViewProps {
  initialSubTab?: SettingsTab;
  categories: SystemCategories;
  onUpdateCategories: (
    next: SystemCategories,
    renamed?: { key: ArrayCategoryKey; oldValue: string; newValue: string }
  ) => void;
  roles: RoleDefinition[];
  onUpdateRoles: (next: RoleDefinition[]) => void;
  users: UserAccount[];
  activeUser: UserAccount;
  onUpdateUsers: (next: UserAccount[]) => void;
  monthLocks: Record<MonthKey, MonthLockSetting>;
  onUpdateMonthLocks: (next: Record<MonthKey, MonthLockSetting>) => void;
  webPushEnabled: boolean;
  webPushPermission: WebPushPermissionState;
  onEnableWebPush: () => Promise<void>;
  onToggleWebPush: (enabled: boolean) => void;
  onTestWebPush: () => void;
  canViewSettings?: boolean;
  canManageCategories: boolean;
  canManageRoles: boolean;
  canManageMonthLocks: boolean;
  canSyncCategories?: boolean;
  isSyncingCategories?: boolean;
  onSyncCategories?: () => void;
  usersSyncStatus?: 'connected' | 'error' | 'unconfigured';
  usersSyncMessage?: string;
  usersSyncLastAt?: string;
  usersSyncConfigured?: boolean;
  isSyncingUsers?: boolean;
  onSyncUsers?: () => void;
  onFullSheetSync?: () => void;
  hasPendingAutoSync?: boolean;
  onOpenGoogleSheetApi?: () => void;
}

const CATEGORY_SECTIONS: {
  key: ArrayCategoryKey;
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
  roles,
  onUpdateRoles,
  users,
  activeUser,
  onUpdateUsers,
  monthLocks,
  onUpdateMonthLocks,
  webPushEnabled,
  webPushPermission,
  onEnableWebPush,
  onToggleWebPush,
  onTestWebPush,
  canViewSettings = false,
  canManageCategories,
  canManageRoles,
  canManageMonthLocks,
  canSyncCategories = false,
  isSyncingCategories = false,
  onSyncCategories,
  usersSyncStatus = 'unconfigured',
  usersSyncMessage,
  usersSyncLastAt,
  usersSyncConfigured = false,
  isSyncingUsers = false,
  onSyncUsers,
  onFullSheetSync,
  hasPendingAutoSync = false,
  onOpenGoogleSheetApi,
}) => {
  const [subTab, setSubTab] = useState<SettingsTab>(initialSubTab ?? 'categories');
  const [categoryInputs, setCategoryInputs] = useState<Record<string, string>>({});

  // Inline category editing state
  const [editingCategory, setEditingCategory] = useState<{
    key: ArrayCategoryKey;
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
  const [selectedRoleId, setSelectedRoleId] = useState<string>(
    roles[0]?.id ?? 'role-super-admin'
  );

  const [profileName, setProfileName] = useState(activeUser.name);
  const [profileEmail, setProfileEmail] = useState(activeUser.email);
  const [profileNewPassword, setProfileNewPassword] = useState('');
  const [profileConfirmPassword, setProfileConfirmPassword] = useState('');
  const [profileError, setProfileError] = useState('');
  const [profileSuccess, setProfileSuccess] = useState('');

  const [profileBusy, setProfileBusy] = useState(false);

  useEffect(() => {
    setProfileName(activeUser.name);
    setProfileEmail(activeUser.email);
  }, [activeUser.id, activeUser.name, activeUser.email]);

  const isActiveFixedAdmin = isFixedAdminUser(activeUser);

  const handleSaveProfile = async (e: React.FormEvent) => {
    e.preventDefault();
    setProfileError('');
    setProfileSuccess('');

    const cleanName = isActiveFixedAdmin ? FIXED_ADMIN_ACCOUNT.name : profileName.trim();
    const cleanEmail = isActiveFixedAdmin ? FIXED_ADMIN_ACCOUNT.email : profileEmail.trim();
    if (!cleanName) {
      setProfileError('Name cannot be empty.');
      return;
    }
    if (!cleanEmail) {
      setProfileError('Username / Email cannot be empty.');
      return;
    }
    const duplicate = users.find(
      (u) =>
        u.id !== activeUser.id &&
        u.email.trim().toLowerCase() === cleanEmail.toLowerCase()
    );
    if (duplicate) {
      setProfileError('This username / email is already used by another account.');
      return;
    }

    let nextPasswordHash = activeUser.passwordHash;
    if (profileNewPassword.trim()) {
      if (profileNewPassword.trim() !== profileConfirmPassword.trim()) {
        setProfileError('New password and confirmation do not match.');
        return;
      }
      if (profileNewPassword.trim().length < 6) {
        setProfileError('Password must be at least 6 characters long.');
        return;
      }
      setProfileBusy(true);
      const hashed = await hashStaffPassword(profileNewPassword.trim());
      setProfileBusy(false);
      if (hashed.ok && hashed.passwordHash) {
        nextPasswordHash = hashed.passwordHash;
      } else {
        setProfileError(hashed.error || 'Failed to hash password.');
        return;
      }
    }

    const updatedUsers = users.map((u) =>
      u.id === activeUser.id
        ? {
            ...u,
            name: cleanName,
            email: cleanEmail,
            passwordHash: nextPasswordHash,
          }
        : u
    );

    onUpdateUsers(updatedUsers);
    setProfileNewPassword('');
    setProfileConfirmPassword('');
    setProfileSuccess('Profile and login credentials updated successfully!');
  };

  useEffect(() => {
    if (!roles.some((r) => r.id === selectedRoleId) && roles[0]) {
      setSelectedRoleId(roles[0].id);
    }
  }, [roles, selectedRoleId]);

  const allowedSettingsTabs: {
    id: SettingsTab;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }[] = [
    ...(canViewSettings || canManageCategories
      ? [{ id: 'categories' as const, label: 'Dropdown Categories', icon: SlidersHorizontal }]
      : []),
    ...(canManageRoles
      ? [{ id: 'roles' as const, label: 'User Control & Permissions', icon: Shield }]
      : []),
    ...(canManageMonthLocks
      ? [{ id: 'month_locks' as const, label: 'Month Locks & Push', icon: Lock }]
      : []),
  ];

  useEffect(() => {
    if (
      initialSubTab &&
      allowedSettingsTabs.some((t) => t.id === initialSubTab)
    ) {
      setSubTab(initialSubTab);
      return;
    }
    if (
      allowedSettingsTabs.length > 0 &&
      !allowedSettingsTabs.some((t) => t.id === subTab)
    ) {
      setSubTab(allowedSettingsTabs[0].id);
    }
  }, [
    initialSubTab,
    canViewSettings,
    canManageCategories,
    canManageRoles,
    canManageMonthLocks,
  ]);

  // Role creation state
  const [newRoleName, setNewRoleName] = useState('');
  const [newRoleDesc, setNewRoleDesc] = useState('');

  // User creation state
  const [newUserName, setNewUserName] = useState('');
  const [newUserEmail, setNewUserEmail] = useState('');
  const [newUserDept, setNewUserDept] = useState('');
  const [newUserRoleId, setNewUserRoleId] = useState(roles[0]?.id ?? '');
  const [newUserPassword, setNewUserPassword] = useState('');
  const [addingUserBusy, setAddingUserBusy] = useState(false);
  const [userFormError, setUserFormError] = useState('');
  const [userFormSuccess, setUserFormSuccess] = useState('');

  const handleAddCategoryOption = (key: ArrayCategoryKey) => {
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
    key: ArrayCategoryKey,
    value: string
  ) => {
    const nextRules = { ...(categories.callReasonRules ?? {}) };
    if (key === 'callReasons') {
      delete nextRules[value];
    }
    onUpdateCategories({
      ...categories,
      [key]: categories[key].filter((item) => item !== value),
      ...(key === 'callReasons' ? { callReasonRules: nextRules } : {}),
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

    const nextRules = { ...(categories.callReasonRules ?? {}) };
    if (
      editingCategory.key === 'callReasons' &&
      nextRules[editingCategory.oldValue]
    ) {
      nextRules[trimmed] = nextRules[editingCategory.oldValue];
      delete nextRules[editingCategory.oldValue];
    }

    onUpdateCategories(
      {
        ...categories,
        [editingCategory.key]: categories[editingCategory.key].map((item) =>
          item === editingCategory.oldValue ? trimmed : item
        ),
        ...(editingCategory.key === 'callReasons'
          ? { callReasonRules: nextRules }
          : {}),
      },
      {
        key: editingCategory.key,
        oldValue: editingCategory.oldValue,
        newValue: trimmed,
      }
    );
    setEditingCategory(null);
  };

  const handleChangeReasonRule = (reason: string, rule: ReasonDoneRule) => {
    onUpdateCategories({
      ...categories,
      callReasonRules: {
        ...(categories.callReasonRules ?? {}),
        [reason]: rule,
      },
    });
  };

  const handleSaveEditedUser = () => {
    if (!editingUser || !editingUser.name.trim() || !editingUser.email.trim()) return;
    if (isFixedAdminUser(editingUser)) {
      setEditingUser(null);
      return;
    }
    const cleanEmail = editingUser.email.trim();
    const duplicate = users.find(
      (u) =>
        u.id !== editingUser.id &&
        u.email.trim().toLowerCase() === cleanEmail.toLowerCase()
    );
    if (duplicate) {
      setUserFormError('This username / email is already used by another account.');
      return;
    }
    setUserFormError('');
    onUpdateUsers(
      users.map((u) =>
        u.id === editingUser.id
          ? {
              ...u,
              name: editingUser.name.trim(),
              email: cleanEmail,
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
    const target = users.find((u) => u.id === userId);
    if (userId === activeUser.id || isFixedAdminUser(target)) return;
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

  const handleToggleRoleGroupPermissions = (
    roleId: string,
    groupKeys: PermissionKey[],
    grantAll: boolean
  ) => {
    onUpdateRoles(
      roles.map((r) => {
        if (r.id !== roleId) return r;
        if (grantAll) {
          const merged = Array.from(new Set([...r.permissions, ...groupKeys]));
          return { ...r, permissions: merged };
        }
        const removeSet = new Set(groupKeys);
        return {
          ...r,
          permissions: r.permissions.filter((p) => !removeSet.has(p)),
        };
      })
    );
  };

  const handleUpdateRoleMeta = (
    roleId: string,
    patch: { name?: string; description?: string }
  ) => {
    onUpdateRoles(
      roles.map((r) => (r.id === roleId ? { ...r, ...patch } : r))
    );
  };

  const handleDeleteRole = (roleId: string) => {
    if (roleId === 'role-super-admin' || roles.length <= 1) return;
    const fallbackRole =
      roles.find((r) => r.id !== roleId && r.id !== 'role-super-admin') ??
      roles.find((r) => r.id !== roleId);
    if (fallbackRole) {
      onUpdateUsers(
        users.map((u) =>
          u.roleId === roleId ? { ...u, roleId: fallbackRole.id } : u
        )
      );
    }
    onUpdateRoles(roles.filter((r) => r.id !== roleId));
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
    setSelectedRoleId(role.id);
    setNewRoleName('');
    setNewRoleDesc('');
  };

  const handleAddUser = async (e: React.FormEvent) => {
    e.preventDefault();
    setUserFormError('');
    setUserFormSuccess('');
    const cleanName = newUserName.trim();
    const cleanEmail = newUserEmail.trim();
    if (!cleanName || !cleanEmail) {
      setUserFormError('Staff full name and username/email are required.');
      return;
    }
    const duplicate = users.find(
      (u) => u.email.trim().toLowerCase() === cleanEmail.toLowerCase()
    );
    if (duplicate) {
      setUserFormError('This username / email already exists.');
      return;
    }
    let passwordHash: string | undefined;
    if (newUserPassword.trim().length > 0) {
      if (newUserPassword.trim().length < 6) {
        setUserFormError('Initial password must be at least 6 characters long.');
        return;
      }
      setAddingUserBusy(true);
      const hashed = await hashStaffPassword(newUserPassword.trim());
      setAddingUserBusy(false);
      if (!hashed.ok || !hashed.passwordHash) {
        setUserFormError(
          hashed.error || 'Could not hash password. Check server connection and retry.'
        );
        return;
      }
      passwordHash = hashed.passwordHash;
    }
    const user: UserAccount = {
      id: `usr-${Date.now()}`,
      name: cleanName,
      email: cleanEmail,
      roleId: newUserRoleId || roles[0]?.id || 'role-call-agent',
      department: newUserDept.trim() || 'Operations',
      active: true,
      ...(passwordHash ? { passwordHash } : {}),
    };
    onUpdateUsers([...users, user]);
    setUserFormSuccess(
      usersSyncConfigured
        ? `Added "${cleanName}" (${cleanEmail}) — syncing to Google Sheet...`
        : `Added "${cleanName}" (${cleanEmail}) locally only — connect Google Sheet URL to sync.`
    );
    setNewUserName('');
    setNewUserEmail('');
    setNewUserDept('');
    setNewUserPassword('');
  };

  const handleResetUserPassword = (userId: string) => {
    onUpdateUsers(
      users.map((u) =>
        u.id === userId ? { ...u, passwordHash: undefined } : u
      )
    );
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

        {/* Sub-tab Segmented Bar (Filtered by Role Permissions) */}
        <div
          role="tablist"
          aria-label="Settings sections"
          className="inline-flex items-center p-1 rounded-2xl glass-panel self-start xl:shrink-0 max-w-full overflow-x-auto portal-scroll"
        >
          {allowedSettingsTabs.map((t) => {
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

      {/* My Account & Login Credentials (Username & Password) */}
      <section className="glass-panel rounded-2xl p-5 sm:p-6 border border-blue-200/80 bg-blue-50/40">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-4">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
              <UserCheck className="w-5 h-5 text-[#0071e3]" />
              My Account &amp; Login Credentials (Username &amp; Password)
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Update your personal display name, login username/email, or change your account password.
            </p>
          </div>
          <span className="inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-semibold bg-[#0071e3]/10 text-[#0071e3]">
            {roles.find((r) => r.id === activeUser.roleId)?.name ?? 'Staff'}
          </span>
        </div>

        {profileError && (
          <div role="alert" className="mb-4 px-4 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700">
            {profileError}
          </div>
        )}

        {profileSuccess && (
          <div role="alert" className="mb-4 px-4 py-2.5 rounded-xl bg-emerald-50 border border-emerald-200 text-xs font-medium text-emerald-700 flex items-center gap-2">
            <Check className="w-4 h-4" />
            {profileSuccess}
          </div>
        )}

        <form onSubmit={handleSaveProfile} className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Your Full Name *
              </label>
              <input
                type="text"
                required
                disabled={isActiveFixedAdmin}
                value={profileName}
                onChange={(e) => setProfileName(e.target.value)}
                className="glass-input w-full px-3 py-2 text-xs rounded-xl disabled:opacity-70 disabled:bg-slate-100/80 disabled:cursor-not-allowed"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Username / Email *
              </label>
              <input
                type="text"
                required
                disabled={isActiveFixedAdmin}
                value={profileEmail}
                onChange={(e) => setProfileEmail(e.target.value)}
                className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono disabled:opacity-70 disabled:bg-slate-100/80 disabled:cursor-not-allowed"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                New Password (Leave blank to keep current)
              </label>
              <input
                type="password"
                value={profileNewPassword}
                onChange={(e) => setProfileNewPassword(e.target.value)}
                placeholder="••••••••"
                className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Confirm New Password
              </label>
              <input
                type="password"
                value={profileConfirmPassword}
                onChange={(e) => setProfileConfirmPassword(e.target.value)}
                placeholder="••••••••"
                className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
              />
            </div>
          </div>

          <div className="flex justify-end pt-2">
            <button
              type="submit"
              disabled={profileBusy}
              className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm cursor-pointer inline-flex items-center gap-1.5 disabled:opacity-60"
            >
              <Check className="w-4 h-4" />
              {profileBusy ? 'Saving...' : 'Update My Credentials'}
            </button>
          </div>
        </form>
      </section>

      {/* TAB 1: DROPDOWN CATEGORIES */}
      {subTab === 'categories' && (
        <div className="space-y-4">
          {!canManageCategories && (
            <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
              Your active role ({roles.find((r) => r.id === activeUser.roleId)?.name}) has view-only access to dropdown categories. Switch to Super Admin or Operations Manager to edit.
            </div>
          )}

          <div className="glass-panel rounded-2xl px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="min-w-0">
              <p className="text-xs font-semibold text-slate-900">
                Google Sheet &ldquo;Settings&rdquo; Tab Sync
              </p>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Plans / Packages, Reasons for Leaving, Line Categories, Open By Technicians, Phone Call Reasons, Equipment Statuses, and Reason Rules sync with your Google Sheet &ldquo;Settings&rdquo; tab.
              </p>
            </div>
            {canManageCategories && canSyncCategories && onSyncCategories && (
              <button
                type="button"
                disabled={isSyncingCategories}
                onClick={onSyncCategories}
                className="px-3.5 py-2 rounded-xl text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] inline-flex items-center gap-1.5 whitespace-nowrap self-start sm:self-center cursor-pointer disabled:opacity-55"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${isSyncingCategories ? 'animate-spin' : ''}`}
                />
                {isSyncingCategories ? 'Syncing...' : 'Sync Options to Google Sheet'}
              </button>
            )}
          </div>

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

          {/* Call Reason Mark-Done Permission Rules */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
                  <Lock className="w-4 h-4 text-[#0071e3]" />
                  Phone Call Reason — Mark Done Permissions
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Control which Call Reasons block the <strong className="text-slate-700">Done → Task</strong> button (both on the front Phone Call table and inside the Log Call popup) until steps are completed.
                </p>
              </div>
              {!(canManageCategories || canManageRoles) && (
                <span className="text-[11px] font-medium text-amber-700 bg-amber-50 border border-amber-200 px-2.5 py-1 rounded-lg">
                  View-only role
                </span>
              )}
            </div>

            <div className="divide-y divide-slate-200/60 rounded-2xl bg-white/75 border border-blue-100/80 overflow-hidden">
              {categories.callReasons.map((reason) => {
                const activeRule = getReasonDoneRule(
                  reason,
                  categories.callReasonRules
                );
                const editable = canManageCategories || canManageRoles;
                return (
                  <div
                    key={reason}
                    className="px-4 py-3 flex flex-col md:flex-row md:items-center justify-between gap-3 text-xs"
                  >
                    <div className="min-w-0">
                      <p className="font-semibold text-slate-900">{reason}</p>
                      <p className="text-[11px] text-slate-500 mt-0.5">
                        {activeRule === 'block_done'
                          ? 'Mark Done is locked everywhere while this Reason is active.'
                          : activeRule === 'require_second_call'
                          ? 'Cannot mark Done (front table or popup) until both 1st Call & 2nd Call Remarks are saved.'
                          : 'Mark Done allowed once Reason & Remarks are entered.'}
                      </p>
                    </div>

                    <div
                      role="group"
                      aria-label={`Mark Done rule for ${reason}`}
                      className="inline-flex items-center p-1 rounded-xl bg-slate-100/90 border border-slate-200/80 shrink-0 self-start md:self-auto"
                    >
                      {(
                        [
                          { id: 'allow_anytime', label: 'Allow Done' },
                          { id: 'require_second_call', label: 'Require 2nd Call Step' },
                          { id: 'block_done', label: 'Block Mark Done' },
                        ] as const
                      ).map((opt) => {
                        const selected = activeRule === opt.id;
                        return (
                          <button
                            key={opt.id}
                            type="button"
                            disabled={!editable}
                            aria-pressed={selected}
                            onClick={() => handleChangeReasonRule(reason, opt.id)}
                            className={`px-2.5 py-1.5 rounded-lg text-[11px] font-semibold transition-all whitespace-nowrap cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed ${
                              selected
                                ? opt.id === 'block_done'
                                  ? 'bg-rose-600 text-white shadow-sm'
                                  : opt.id === 'require_second_call'
                                  ? 'bg-amber-600 text-white shadow-sm'
                                  : 'bg-[#0071e3] text-white shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            {opt.label}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </section>
        </div>
      )}

      {/* TAB 3: ROLES, PERMISSIONS & TEAM ACCOUNTS */}
      {subTab === 'roles' && (
        <div className="space-y-6">
          {!canManageRoles && (
            <div className="glass-panel rounded-2xl px-4 py-3 text-xs text-amber-800 bg-amber-50/70">
              Your active role has read-only access to Role &amp; User management. Sign in as Super Admin to modify permissions.
            </div>
          )}

          {/* Role-Wise Permissions Inspector & Editor */}
          {(() => {
            const activeEditedRole =
              roles.find((r) => r.id === selectedRoleId) ?? roles[0];
            const groupedPermissions = ALL_PERMISSIONS.reduce<
              Record<string, typeof ALL_PERMISSIONS>
            >((acc, perm) => {
              if (!acc[perm.group]) acc[perm.group] = [];
              acc[perm.group].push(perm);
              return acc;
            }, {});
            const rolePreviewTabs = activeEditedRole
              ? getAccessibleNavTabs(
                  {
                    id: 'preview',
                    name: 'Preview',
                    email: 'preview@fiberflow.net',
                    roleId: activeEditedRole.id,
                    department: 'Operations',
                    active: true,
                  },
                  roles
                )
              : [];

            return (
              <section className="glass-panel rounded-2xl p-5 sm:p-6 space-y-5">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                  <div>
                    <h2 className="font-display text-base font-bold text-slate-900 flex items-center gap-2">
                      <Shield className="w-4 h-4 text-[#0071e3]" />
                      Role-Wise Permissions
                    </h2>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Select any role below to inspect and toggle module-wise access and unlocked navigation pages.
                    </p>
                  </div>
                  {activeEditedRole && (
                    <span className="text-[11px] font-mono font-semibold text-[#0071e3] bg-blue-50/90 border border-blue-200/80 px-3 py-1 rounded-xl self-start sm:self-auto">
                      {activeEditedRole.permissions.length} / {ALL_PERMISSIONS.length} permissions enabled
                    </span>
                  )}
                </div>

                {/* Role Selector Cards */}
                <div
                  role="tablist"
                  aria-label="Select role to configure permissions"
                  className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5"
                >
                  {roles.map((role) => {
                    const selected = role.id === activeEditedRole?.id;
                    const memberCount = users.filter(
                      (u) => u.roleId === role.id
                    ).length;
                    return (
                      <button
                        key={role.id}
                        type="button"
                        role="tab"
                        aria-selected={selected}
                        onClick={() => setSelectedRoleId(role.id)}
                        className={`text-left p-3.5 rounded-2xl border transition-all cursor-pointer ${
                          selected
                            ? 'bg-[#0071e3] text-white border-[#0071e3] shadow-sm'
                            : 'bg-white/80 text-slate-800 border-slate-200/80 hover:border-blue-300 hover:bg-blue-50/40'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="font-display text-xs font-bold truncate">
                            {role.name}
                          </span>
                          <span
                            className={`text-[10px] font-mono px-1.5 py-0.5 rounded-md ${
                              selected
                                ? 'bg-white/20 text-white'
                                : 'bg-slate-100 text-slate-600'
                            }`}
                          >
                            {memberCount} user{memberCount === 1 ? '' : 's'}
                          </span>
                        </div>
                        <p
                          className={`text-[11px] mt-1 line-clamp-1 ${
                            selected ? 'text-blue-100' : 'text-slate-500'
                          }`}
                        >
                          {role.permissions.length} permissions active
                        </p>
                      </button>
                    );
                  })}
                </div>

                {activeEditedRole && (
                  <div className="rounded-2xl bg-white/75 border border-blue-100/90 p-4 sm:p-5 space-y-4">
                    <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-end">
                      <div className="lg:col-span-4">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Role Name
                        </label>
                        <input
                          type="text"
                          disabled={!canManageRoles || activeEditedRole.id === 'role-super-admin'}
                          value={activeEditedRole.name}
                          onChange={(e) =>
                            handleUpdateRoleMeta(activeEditedRole.id, {
                              name: e.target.value,
                            })
                          }
                          className="glass-input w-full px-3 py-1.5 text-xs font-semibold rounded-xl disabled:opacity-65"
                        />
                      </div>
                      <div className="lg:col-span-6">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Role Description
                        </label>
                        <input
                          type="text"
                          disabled={!canManageRoles}
                          value={activeEditedRole.description}
                          onChange={(e) =>
                            handleUpdateRoleMeta(activeEditedRole.id, {
                              description: e.target.value,
                            })
                          }
                          className="glass-input w-full px-3 py-1.5 text-xs rounded-xl disabled:opacity-65"
                        />
                      </div>
                      <div className="lg:col-span-2 flex justify-end">
                        {canManageRoles &&
                          activeEditedRole.id !== 'role-super-admin' &&
                          roles.length > 1 && (
                            <button
                              type="button"
                              onClick={() => handleDeleteRole(activeEditedRole.id)}
                              className="px-3 py-1.5 text-xs font-semibold text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              Delete Role
                            </button>
                          )}
                      </div>
                    </div>

                    {/* Navbar Pages Unlocked Preview */}
                    <div className="rounded-xl bg-blue-50/60 border border-blue-100 px-3.5 py-2.5 flex flex-wrap items-center gap-2 text-[11px]">
                      <span className="font-semibold text-slate-700">
                        Visible Navbar Pages ({rolePreviewTabs.length}):
                      </span>
                      {rolePreviewTabs.length === 0 ? (
                        <span className="text-rose-600 font-medium">No pages accessible</span>
                      ) : (
                        <span className="font-medium text-[#0071e3]">
                          {rolePreviewTabs
                            .map((t) => t.replace(/_/g, ' '))
                            .map((s) => s.replace(/\b\w/g, (c) => c.toUpperCase()))
                            .join(' · ')}
                        </span>
                      )}
                    </div>

                    {/* Page-Wise View / Add / Edit Permission Matrix */}
                    <div className="rounded-2xl border border-slate-200/80 bg-white/95 overflow-hidden">
                      <div className="px-4 py-3 border-b border-slate-200/70 flex flex-col sm:flex-row sm:items-center justify-between gap-2 bg-slate-50/60">
                        <div>
                          <h3 className="text-xs font-bold text-slate-900">
                            Page-Wise Permissions (View / Add / Edit)
                          </h3>
                          <p className="text-[11px] text-slate-500 mt-0.5">
                            Set individual View, Add, and Edit permissions per page. Product Collection row deletion is permanently disabled for every role.
                          </p>
                        </div>
                        {canManageRoles &&
                          activeEditedRole.id !== 'role-super-admin' && (
                            <div className="flex items-center gap-2 shrink-0">
                              <button
                                type="button"
                                onClick={() =>
                                  handleToggleRoleGroupPermissions(
                                    activeEditedRole.id,
                                    PAGE_PERMISSION_MATRIX.map((r) => r.viewKey).filter(
                                      (k): k is PermissionKey => Boolean(k)
                                    ),
                                    true
                                  )
                                }
                                className="px-2.5 py-1 text-[11px] font-semibold text-[#0071e3] bg-blue-50 hover:bg-blue-100 rounded-lg cursor-pointer"
                              >
                                Grant All View
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  handleToggleRoleGroupPermissions(
                                    activeEditedRole.id,
                                    ALL_PERMISSIONS.map((p) => p.key),
                                    false
                                  )
                                }
                                className="px-2.5 py-1 text-[11px] font-semibold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-lg cursor-pointer"
                              >
                                Clear All
                              </button>
                            </div>
                          )}
                      </div>

                      <div className="overflow-x-auto portal-scroll">
                        <table className="w-full text-left border-collapse min-w-[700px]">
                          <thead>
                            <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500 bg-white">
                              <th className="py-2.5 px-3.5">Page / Module</th>
                              <th className="py-2.5 px-3 text-center w-20">View</th>
                              <th className="py-2.5 px-3 text-center w-20">Add</th>
                              <th className="py-2.5 px-3 text-center w-20">Edit</th>
                              <th className="py-2.5 px-3 text-center w-24">Delete</th>
                              <th className="py-2.5 px-3.5">Extra Controls</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/50 text-xs">
                            {PAGE_PERMISSION_MATRIX.map((row) => {
                              const rolePerms = activeEditedRole.permissions;
                              const isLockedSuperAdmin =
                                !canManageRoles ||
                                activeEditedRole.id === 'role-super-admin';

                              const renderToggleCell = (
                                permKey: PermissionKey | undefined,
                                actionLabel: string
                              ) => {
                                if (!permKey) {
                                  return (
                                    <span className="text-slate-300 select-none">—</span>
                                  );
                                }
                                const checked = rolePerms.includes(permKey);
                                return (
                                  <input
                                    type="checkbox"
                                    checked={checked}
                                    disabled={isLockedSuperAdmin}
                                    onChange={() =>
                                      handleTogglePermission(activeEditedRole.id, permKey)
                                    }
                                    aria-label={`${row.pageLabel} ${actionLabel} (${activeEditedRole.name})`}
                                    className="h-4 w-4 rounded accent-[#0071e3] cursor-pointer disabled:cursor-not-allowed"
                                  />
                                );
                              };

                              return (
                                <tr key={row.pageId} className="hover:bg-blue-50/35">
                                  <td className="py-2.5 px-3.5">
                                    <p className="font-semibold text-slate-900">
                                      {row.pageLabel}
                                    </p>
                                    {row.note && (
                                      <p className="text-[10px] text-rose-600 font-medium mt-0.5">
                                        {row.note}
                                      </p>
                                    )}
                                  </td>
                                  <td className="py-2.5 px-3 text-center">
                                    {renderToggleCell(row.viewKey, 'View')}
                                  </td>
                                  <td className="py-2.5 px-3 text-center">
                                    {renderToggleCell(row.addKey, 'Add')}
                                  </td>
                                  <td className="py-2.5 px-3 text-center">
                                    {renderToggleCell(row.editKey, 'Edit')}
                                  </td>
                                  <td className="py-2.5 px-3 text-center">
                                    {row.pageId === 'product_collection' ? (
                                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-semibold bg-rose-50 text-rose-700 border border-rose-200/80">
                                        <Lock className="w-2.5 h-2.5" />
                                        Disabled
                                      </span>
                                    ) : (
                                      <span className="text-slate-300 select-none">—</span>
                                    )}
                                  </td>
                                  <td className="py-2.5 px-3.5">
                                    {row.extraKeys && row.extraKeys.length > 0 ? (
                                      <div className="flex flex-wrap items-center gap-3">
                                        {row.extraKeys.map((extra) => {
                                          const checked = rolePerms.includes(extra.key);
                                          return (
                                            <label
                                              key={extra.key}
                                              className={`inline-flex items-center gap-1.5 text-[11px] font-medium text-slate-700 ${
                                                isLockedSuperAdmin
                                                  ? 'opacity-75'
                                                  : 'cursor-pointer'
                                              }`}
                                            >
                                              <input
                                                type="checkbox"
                                                checked={checked}
                                                disabled={isLockedSuperAdmin}
                                                onChange={() =>
                                                  handleTogglePermission(
                                                    activeEditedRole.id,
                                                    extra.key
                                                  )
                                                }
                                                aria-label={`${row.pageLabel} ${extra.label} (${activeEditedRole.name})`}
                                                className="h-3.5 w-3.5 rounded accent-[#0071e3] cursor-pointer disabled:cursor-not-allowed"
                                              />
                                              <span>{extra.label}</span>
                                            </label>
                                          );
                                        })}
                                      </div>
                                    ) : (
                                      <span className="text-slate-300 text-[11px]">—</span>
                                    )}
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>

                    {/* Detailed Module-Grouped Permissions Grid */}
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
                      {Object.entries(groupedPermissions).map(([groupName, groupPerms]) => {
                        const groupKeys = groupPerms.map((p) => p.key);
                        const allEnabled = groupKeys.every((k) =>
                          activeEditedRole.permissions.includes(k)
                        );
                        return (
                          <div
                            key={groupName}
                            className="rounded-2xl border border-slate-200/80 bg-white/90 p-3.5 space-y-2.5"
                          >
                            <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-200/60">
                              <span className="text-xs font-bold text-slate-800">
                                {groupName}
                              </span>
                              {canManageRoles &&
                                activeEditedRole.id !== 'role-super-admin' && (
                                  <button
                                    type="button"
                                    onClick={() =>
                                      handleToggleRoleGroupPermissions(
                                        activeEditedRole.id,
                                        groupKeys,
                                        !allEnabled
                                      )
                                    }
                                    className="text-[11px] font-semibold text-[#0071e3] hover:underline cursor-pointer"
                                  >
                                    {allEnabled ? 'Clear Group' : 'Enable All'}
                                  </button>
                                )}
                            </div>
                            <div className="space-y-2">
                              {groupPerms.map((perm) => {
                                const checked = activeEditedRole.permissions.includes(
                                  perm.key
                                );
                                const disabled =
                                  !canManageRoles ||
                                  activeEditedRole.id === 'role-super-admin';
                                return (
                                  <label
                                    key={perm.key}
                                    className={`flex items-center justify-between gap-3 text-xs ${
                                      disabled ? 'opacity-75' : 'cursor-pointer'
                                    }`}
                                  >
                                    <span className="text-slate-700 leading-snug">
                                      {perm.label}
                                    </span>
                                    <input
                                      type="checkbox"
                                      checked={checked}
                                      disabled={disabled}
                                      onChange={() =>
                                        handleTogglePermission(
                                          activeEditedRole.id,
                                          perm.key
                                        )
                                      }
                                      aria-label={`${perm.label} (${activeEditedRole.name})`}
                                      className="h-4 w-4 rounded accent-[#0071e3] cursor-pointer disabled:cursor-not-allowed shrink-0"
                                    />
                                  </label>
                                );
                              })}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}

                {canManageRoles && (
                  <form
                    onSubmit={handleAddRole}
                    className="pt-2 border-t border-slate-200/60 flex flex-col sm:flex-row gap-2.5"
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
                      Create New Role
                    </button>
                  </form>
                )}
              </section>
            );
          })()}

          {/* User Control — Staff Accounts, Credentials & Per-User Overrides */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6">
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3 mb-4">
              <div>
                <h2 className="font-display text-base font-bold text-slate-900">
                  User Control &amp; Login Accounts
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Add, edit, activate/deactivate staff accounts, assign roles, reset passwords, or set custom per-user overrides
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {usersSyncConfigured && onSyncUsers && (
                  <button
                    type="button"
                    disabled={isSyncingUsers}
                    onClick={onSyncUsers}
                    className="px-3.5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-55 whitespace-nowrap"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${isSyncingUsers ? 'animate-spin' : ''}`}
                    />
                    {isSyncingUsers ? 'Syncing...' : 'Sync Users & Roles'}
                  </button>
                )}
                {usersSyncConfigured && onFullSheetSync && (
                  <button
                    type="button"
                    disabled={isSyncingUsers}
                    onClick={onFullSheetSync}
                    className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/90 hover:bg-white border border-blue-200 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-55 whitespace-nowrap"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${isSyncingUsers ? 'animate-spin' : ''}`}
                    />
                    Full Sheet Sync
                  </button>
                )}
                {!usersSyncConfigured && onOpenGoogleSheetApi && (
                  <button
                    type="button"
                    onClick={onOpenGoogleSheetApi}
                    className="px-3.5 py-2 text-xs font-semibold text-amber-800 bg-amber-50 hover:bg-amber-100 border border-amber-200 rounded-xl cursor-pointer whitespace-nowrap"
                  >
                    Connect Google Sheet
                  </button>
                )}
              </div>
            </div>

            <div
              className={`mb-4 px-3.5 py-2.5 rounded-xl border text-xs flex flex-col sm:flex-row sm:items-center justify-between gap-2 ${
                !usersSyncConfigured
                  ? 'bg-amber-50/80 border-amber-200 text-amber-800'
                  : usersSyncStatus === 'error'
                  ? 'bg-rose-50/90 border-rose-200 text-rose-700'
                  : usersSyncStatus === 'connected'
                  ? 'bg-emerald-50/80 border-emerald-200 text-emerald-800'
                  : 'bg-slate-50 border-slate-200 text-slate-600'
              }`}
            >
              <div className="min-w-0">
                <strong className="font-semibold">
                  {!usersSyncConfigured
                    ? 'Google Sheet Not Connected:'
                    : usersSyncStatus === 'error'
                    ? 'Google Sheet Sync Error:'
                    : usersSyncStatus === 'connected'
                    ? 'Google Sheet Live (Auto-Sync 10s):'
                    : 'Google Sheet Pending:'}
                </strong>{' '}
                <span>
                  {usersSyncMessage ||
                    (!usersSyncConfigured
                      ? 'Go to Google Sheet API and paste your Web App /exec URL so users & roles sync automatically.'
                      : 'Ready to sync Users & Roles.')}
                </span>
                {usersSyncConfigured && hasPendingAutoSync && (
                  <span className="ml-2 text-amber-700 font-semibold">
                    (Pending changes — auto-syncing in next 10s)
                  </span>
                )}
              </div>
              {usersSyncLastAt && (
                <span className="font-mono text-[11px] opacity-80 shrink-0">
                  Last sync: {new Date(usersSyncLastAt).toLocaleTimeString()}
                </span>
              )}
            </div>

            <div className="overflow-x-auto portal-scroll">
              <table className="w-full text-left border-collapse min-w-[880px]">
                <thead>
                  <tr className="border-b border-slate-200/70 text-[11px] font-semibold text-slate-500">
                    <th className="py-2.5 px-3">Name</th>
                    <th className="py-2.5 px-3">Username / Email</th>
                    <th className="py-2.5 px-3">Department</th>
                    <th className="py-2.5 px-3">Assigned Role</th>
                    <th className="py-2.5 px-3">Permissions</th>
                    <th className="py-2.5 px-3">Password</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/50 text-xs">
                  {users.map((user) => {
                    const isCurrent = user.id === activeUser.id;
                    const isFixedAdmin = isFixedAdminUser(user);
                    const isEditingRow = !isFixedAdmin && editingUser?.id === user.id;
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
                            <span className="inline-flex items-center gap-1.5">
                              {user.name}
                              {isFixedAdmin && (
                                <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-blue-50 text-[#0071e3] border border-blue-200/80">
                                  Fixed Admin
                                </span>
                              )}
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-600">
                          {isEditingRow ? (
                            <input
                              type="text"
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
                          ) : canManageRoles && !isFixedAdmin ? (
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
                            <span className="text-slate-700 font-medium">
                              {roles.find((r) => r.id === user.roleId)?.name ?? 'Staff'}
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3">
                          <button
                            type="button"
                            disabled={!canManageRoles || isFixedAdmin}
                            onClick={() => setPermModalUserId(user.id)}
                            className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold border transition-colors cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed ${
                              hasCustom
                                ? 'bg-blue-50 text-[#0071e3] border-blue-200 hover:bg-blue-100'
                                : 'bg-white/80 text-slate-600 border-slate-200/80 hover:bg-white'
                            }`}
                          >
                            <KeyRound className="w-3 h-3" />
                            {hasCustom ? `Custom (${effPermCount})` : `Role (${effPermCount})`}
                          </button>
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap">
                          {user.passwordHash ? (
                            <div className="inline-flex items-center gap-1.5">
                              <span className="text-[11px] font-semibold text-emerald-700">
                                Configured
                              </span>
                              {canManageRoles && (
                                <button
                                  type="button"
                                  onClick={() => handleResetUserPassword(user.id)}
                                  title="Clear password so user creates a new password on next sign-in"
                                  className="text-[10px] font-semibold text-slate-500 hover:text-rose-600 underline cursor-pointer"
                                >
                                  Reset
                                </button>
                              )}
                            </div>
                          ) : (
                            <span className="text-[11px] font-medium text-amber-700">
                              Setup on login
                            </span>
                          )}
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
                                {isCurrent && (
                                  <span className="inline-flex items-center gap-1 text-xs font-semibold text-[#0071e3] mr-1">
                                    <UserCheck className="w-3.5 h-3.5" />
                                    Signed In
                                  </span>
                                )}
                                {canManageRoles && !isFixedAdmin && (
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
              <div className="mt-4 pt-4 border-t border-slate-200/60 space-y-2.5">
                {userFormError && (
                  <div
                    role="alert"
                    className="px-3.5 py-2 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700"
                  >
                    {userFormError}
                  </div>
                )}
                {userFormSuccess && (
                  <div
                    role="status"
                    className="px-3.5 py-2 rounded-xl bg-emerald-50 border border-emerald-200 text-xs font-medium text-emerald-700 flex items-center gap-2"
                  >
                    <Check className="w-3.5 h-3.5 shrink-0" />
                    {userFormSuccess}
                  </div>
                )}
                <form
                  onSubmit={(e) => void handleAddUser(e)}
                  className="grid grid-cols-1 sm:grid-cols-6 gap-2.5"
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
                    type="text"
                    required
                    value={newUserEmail}
                    onChange={(e) => setNewUserEmail(e.target.value)}
                    placeholder="Username or email"
                    className="glass-input px-3 py-2 text-xs rounded-xl font-mono"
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
                  <input
                    type="password"
                    value={newUserPassword}
                    onChange={(e) => setNewUserPassword(e.target.value)}
                    placeholder="Password (min 6, optional)"
                    className="glass-input px-3 py-2 text-xs rounded-xl"
                  />
                  <button
                    type="submit"
                    disabled={addingUserBusy}
                    className="px-4 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl cursor-pointer whitespace-nowrap disabled:opacity-50"
                  >
                    {addingUserBusy ? 'Saving...' : 'Add Staff Account'}
                  </button>
                </form>
              </div>
            )}
          </section>

          {/* Role Permission Matrix Overview */}
          <section className="glass-panel rounded-2xl p-5 sm:p-6">
            <div className="mb-4">
              <h2 className="font-display text-base font-bold text-slate-900">
                Role Comparison Matrix
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Side-by-side matrix of all permissions across active roles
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
                        const disabled =
                          !canManageRoles || role.id === 'role-super-admin';
                        return (
                          <td key={role.id} className="py-2.5 px-3 text-center">
                            <input
                              type="checkbox"
                              checked={checked}
                              disabled={disabled}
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
                  Web-Based Push Notifications (Call Reminders)
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Send browser push alerts when scheduled Follow-Up Calls, No Response recalls, Turn Off reconnection dates, or Pending Product callback reminders become due.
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
                  Reminder Web Push Active
                </label>
              )}

              <button
                type="button"
                onClick={onTestWebPush}
                className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white/80 hover:bg-white border border-blue-200/80 rounded-xl cursor-pointer"
              >
                Send Test Reminder Push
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
