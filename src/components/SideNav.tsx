import React, { useEffect, useRef, useState } from 'react';
import {
  BarChart3,
  BellRing,
  Check,
  ChevronsUpDown,
  ClipboardList,
  Clock,
  FileSpreadsheet,
  LayoutDashboard,
  Lock,
  Menu,
  Package,
  PanelLeftClose,
  PanelLeftOpen,
  PhoneCall,
  Radio,
  Settings,
  X,
} from 'lucide-react';
import {
  NavTab,
  RoleDefinition,
  UserAccount,
} from '../types/portal';
import { ActivePortalAlerts } from '../utils/portalLogic';
import { WebPushPermissionState } from '../utils/webPush';

interface SideNavProps {
  activeTab: NavTab;
  onSelectTab: (tab: NavTab) => void;
  pendingTaskCount: number;
  pendingProductCount: number;
  canAccessPendingProduct: boolean;
  connectedSheetsCount: number;
  activeAlerts: ActivePortalAlerts;
  webPushEnabled: boolean;
  webPushPermission: WebPushPermissionState;
  onEnableWebPush: () => Promise<void>;
  onToggleWebPush: (enabled: boolean) => void;
  users: UserAccount[];
  roles: RoleDefinition[];
  activeUser: UserAccount;
  onSwitchUser: (userId: string) => void;
}

const NAV_ITEMS: {
  id: NavTab;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}[] = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
  { id: 'phone_call', label: 'Phone Call', icon: PhoneCall },
  { id: 'task_list', label: 'Task List', icon: ClipboardList },
  { id: 'product_collection', label: 'Product Collection', icon: Package },
  { id: 'pending_product', label: 'Pending Product', icon: Clock },
  { id: 'call_reminders', label: 'Call Reminders', icon: BellRing },
  { id: 'call_report', label: 'Call Report', icon: BarChart3 },
  { id: 'google_sheet_api', label: 'Google Sheet API', icon: FileSpreadsheet },
  { id: 'settings', label: 'Settings', icon: Settings },
];

export const SideNav: React.FC<SideNavProps> = ({
  activeTab,
  onSelectTab,
  pendingTaskCount,
  pendingProductCount,
  canAccessPendingProduct,
  connectedSheetsCount,
  activeAlerts,
  webPushEnabled,
  webPushPermission,
  onEnableWebPush,
  onToggleWebPush,
  users,
  roles,
  activeUser,
  onSwitchUser,
}) => {
  const [collapsed, setCollapsed] = useState(false);
  const [accountOpen, setAccountOpen] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const desktopAccountRef = useRef<HTMLDivElement>(null);
  const mobileAccountRef = useRef<HTMLDivElement>(null);

  const activeRole = roles.find((r) => r.id === activeUser.roleId);

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      const inAccount =
        desktopAccountRef.current?.contains(target) ||
        mobileAccountRef.current?.contains(target);
      if (!inAccount) {
        setAccountOpen(false);
      }
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setAccountOpen(false);
        setMobileMenuOpen(false);
      }
    };

    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, []);

  const initials = activeUser.name
    .split(' ')
    .map((part) => part[0])
    .slice(0, 2)
    .join('')
    .toUpperCase();

  const renderAccountMenu = (positionClass: string) => (
    <div
      role="menu"
      aria-label="Switch active operator account"
      className={`glass-popover w-72 rounded-2xl overflow-hidden z-50 ${positionClass}`}
    >
      <div className="px-4 py-3 border-b border-slate-200/70">
        <p className="text-xs font-semibold text-slate-900">{activeUser.name}</p>
        <p className="text-xs text-slate-500 mt-0.5">
          {activeRole?.name ?? 'Staff'} · {activeUser.department}
        </p>
        <p className="text-[11px] text-slate-400 mt-1">
          Auto-stamps Input By &amp; Call By entries
        </p>
      </div>
      <div className="p-1.5 max-h-64 overflow-y-auto portal-scroll">
        {users
          .filter((u) => u.active)
          .map((user) => {
            const roleName =
              roles.find((r) => r.id === user.roleId)?.name ?? 'Staff';
            const selected = user.id === activeUser.id;
            return (
              <button
                key={user.id}
                type="button"
                onClick={() => {
                  onSwitchUser(user.id);
                  setAccountOpen(false);
                }}
                className={`w-full px-3 py-2 rounded-xl text-left flex items-center justify-between gap-2 transition-colors cursor-pointer ${
                  selected
                    ? 'bg-blue-50/90 text-[#0071e3]'
                    : 'hover:bg-slate-100/80 text-slate-700'
                }`}
              >
                <div className="min-w-0">
                  <p className="text-xs font-semibold truncate">{user.name}</p>
                  <p className="text-[11px] text-slate-500 truncate">{roleName}</p>
                </div>
                {selected && <Check className="w-4 h-4 shrink-0" />}
              </button>
            );
          })}
      </div>
    </div>
  );

  const getBadgeCount = (id: NavTab): number => {
    if (id === 'task_list') return pendingTaskCount;
    if (id === 'pending_product') return pendingProductCount;
    if (id === 'call_reminders') return activeAlerts.totalCount;
    return 0;
  };

  return (
    <>
      {/* Desktop / Tablet Persistent Left Sidebar */}
      <aside
        aria-label="Primary sidebar"
        className={`hidden sm:flex flex-col shrink-0 sticky top-0 h-screen z-30 glass-sidebar transition-[width] duration-200 ease-out ${
          collapsed ? 'w-[72px]' : 'w-[228px] lg:w-[252px]'
        }`}
      >
        {/* Zone 1: Brand + Collapse Toggle */}
        <div
          className={`border-b border-blue-100/80 flex items-center ${
            collapsed
              ? 'flex-col justify-center gap-2 py-3.5 px-2'
              : 'justify-between gap-2 h-16 px-4'
          }`}
        >
          <button
            type="button"
            onClick={() => onSelectTab('dashboard')}
            title="FiberFlow Dashboard"
            className="flex items-center gap-2.5 text-left group cursor-pointer min-w-0"
          >
            <span className="h-8 w-8 rounded-xl bg-gradient-to-br from-[#0071e3] to-sky-500 text-white flex items-center justify-center shadow-sm shadow-blue-500/25 shrink-0">
              <Radio className="w-4 h-4" />
            </span>
            {!collapsed && (
              <span className="min-w-0">
                <span className="block font-display text-[17px] font-bold tracking-tight text-slate-900 group-hover:text-[#0071e3] transition-colors leading-tight truncate">
                  FiberFlow
                </span>
                <span className="block text-[10px] font-medium uppercase tracking-wider text-slate-400 leading-tight mt-0.5 truncate">
                  ISP Operations
                </span>
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => setCollapsed((prev) => !prev)}
            aria-label={collapsed ? 'Expand sidebar' : 'Collapse sidebar'}
            title={collapsed ? 'Expand sidebar' : 'Collapse sidebar'}
            className="h-8 w-8 rounded-lg flex items-center justify-center text-slate-400 hover:text-[#0071e3] hover:bg-blue-50/90 transition-colors shrink-0 cursor-pointer"
          >
            {collapsed ? (
              <PanelLeftOpen className="w-4 h-4" />
            ) : (
              <PanelLeftClose className="w-4 h-4" />
            )}
          </button>
        </div>

        {/* Zone 2: Vertical Navigation Links */}
        <nav
          aria-label="Primary navigation"
          className="flex-1 overflow-y-auto portal-scroll px-3 py-4 flex flex-col gap-1"
        >
          {!collapsed && (
            <p className="px-3 pb-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              Navigation
            </p>
          )}
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            const badgeCount = getBadgeCount(item.id);
            const showBadge = badgeCount > 0;
            const showApiDot =
              item.id === 'google_sheet_api' && connectedSheetsCount > 0;
            const isLockedPendingPage =
              item.id === 'pending_product' && !canAccessPendingProduct;

            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onSelectTab(item.id)}
                aria-current={isActive ? 'page' : undefined}
                aria-label={collapsed ? item.label : undefined}
                title={collapsed ? item.label : undefined}
                className={`relative w-full rounded-xl text-sm font-medium transition-all flex items-center cursor-pointer ${
                  collapsed
                    ? 'h-11 justify-center px-0'
                    : 'px-3 py-2.5 justify-between gap-2'
                } ${
                  isActive
                    ? 'bg-[#0071e3] text-white shadow-[0_6px_16px_-6px_rgba(0,113,227,0.55)]'
                    : 'text-slate-600 hover:bg-blue-50/90 hover:text-slate-900'
                }`}
              >
                <span className="flex items-center gap-3 min-w-0">
                  <Icon className="w-[18px] h-[18px] shrink-0" />
                  {!collapsed && <span className="truncate">{item.label}</span>}
                </span>

                {showApiDot && (
                  <span
                    className={`h-2 w-2 rounded-full shrink-0 ${
                      collapsed ? 'absolute top-2.5 right-2.5' : ''
                    } ${isActive ? 'bg-emerald-300' : 'bg-emerald-500'}`}
                  />
                )}

                {!collapsed && isLockedPendingPage && (
                  <Lock className="w-3.5 h-3.5 opacity-60 shrink-0" />
                )}

                {showBadge &&
                  !isLockedPendingPage &&
                  (collapsed ? (
                    <span className="absolute top-1.5 right-2 min-w-[16px] h-4 px-1 rounded-full bg-amber-500 text-white text-[10px] font-bold font-mono tabular-nums flex items-center justify-center">
                      {badgeCount > 99 ? '99+' : badgeCount}
                    </span>
                  ) : (
                    <span
                      className={`min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center shrink-0 ${
                        isActive
                          ? 'bg-white/25 text-white'
                          : item.id === 'call_reminders'
                          ? 'bg-rose-100 text-rose-800'
                          : 'bg-amber-100 text-amber-800'
                      }`}
                    >
                      {badgeCount > 99 ? '99+' : badgeCount}
                    </span>
                  ))}
              </button>
            );
          })}
        </nav>

        {/* Zone 3: Reminder Web Push Quick Toggle + Active Account Switcher */}
        <div className="border-t border-blue-100/80 p-3 flex flex-col gap-2">
          {!collapsed && (
            <div className="px-2.5 py-2 rounded-xl bg-blue-50/65 border border-blue-100 flex items-center justify-between gap-2 text-[11px]">
              <span className="flex items-center gap-1.5 text-slate-700 font-medium truncate">
                <BellRing className="w-3.5 h-3.5 text-[#0071e3] shrink-0" />
                <span className="truncate">Reminder Push</span>
              </span>
              {webPushPermission === 'granted' ? (
                <button
                  type="button"
                  onClick={() => onToggleWebPush(!webPushEnabled)}
                  className={`px-2 py-0.5 rounded-full font-semibold cursor-pointer transition-colors shrink-0 ${
                    webPushEnabled
                      ? 'bg-emerald-100 text-emerald-800 hover:bg-emerald-200'
                      : 'bg-slate-200 text-slate-600 hover:bg-slate-300'
                  }`}
                >
                  {webPushEnabled ? 'ON' : 'OFF'}
                </button>
              ) : webPushPermission === 'denied' ? (
                <span className="text-rose-600 font-semibold shrink-0">Blocked</span>
              ) : webPushPermission === 'unsupported' ? (
                <span className="text-slate-400 shrink-0">N/A</span>
              ) : (
                <button
                  type="button"
                  onClick={() => void onEnableWebPush()}
                  className="px-2 py-0.5 rounded-full bg-[#0071e3] text-white font-semibold hover:bg-[#0062c4] cursor-pointer shrink-0"
                >
                  Enable
                </button>
              )}
            </div>
          )}

          {/* Active Account Switcher */}
          <div className="relative" ref={desktopAccountRef}>
            <button
              type="button"
              onClick={() => setAccountOpen((prev) => !prev)}
              aria-label={`Active account: ${activeUser.name}`}
              aria-expanded={accountOpen}
              title={
                collapsed
                  ? `${activeUser.name} (${activeRole?.name ?? 'Staff'})`
                  : undefined
              }
              className={`w-full rounded-xl bg-white/75 hover:bg-white border border-blue-200/70 flex items-center transition-colors cursor-pointer ${
                collapsed ? 'h-10 justify-center p-1' : 'p-2 gap-2.5 text-left'
              }`}
            >
              <span className="h-7 w-7 rounded-full bg-[#0071e3] text-white text-[11px] font-semibold flex items-center justify-center shrink-0">
                {initials}
              </span>
              {!collapsed && (
                <>
                  <span className="min-w-0 flex-1">
                    <span className="block text-xs font-semibold text-slate-900 truncate leading-tight">
                      {activeUser.name}
                    </span>
                    <span className="block text-[11px] text-slate-500 truncate leading-tight mt-0.5">
                      {activeRole?.name ?? 'Staff'}
                    </span>
                  </span>
                  <ChevronsUpDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                </>
              )}
            </button>

            {accountOpen &&
              renderAccountMenu('absolute left-full bottom-0 ml-3')}
          </div>
        </div>
      </aside>

      {/* Mobile Compact Header (< sm) */}
      <header className="sm:hidden glass-nav sticky top-0 z-30">
        <div className="px-4 h-14 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => {
                setMobileMenuOpen(true);
                setAccountOpen(false);
              }}
              aria-label="Open navigation drawer"
              className="h-9 w-9 rounded-xl flex items-center justify-center text-slate-700 hover:bg-blue-50 transition-colors cursor-pointer shrink-0"
            >
              <Menu className="w-5 h-5" />
            </button>

            <button
              type="button"
              onClick={() => onSelectTab('dashboard')}
              className="flex items-center gap-2 font-display text-[17px] font-bold tracking-tight text-slate-900 hover:text-[#0071e3] transition-colors whitespace-nowrap cursor-pointer"
            >
              <span className="h-7 w-7 rounded-lg bg-gradient-to-br from-[#0071e3] to-sky-500 text-white flex items-center justify-center shadow-sm shadow-blue-500/20 shrink-0">
                <Radio className="w-3.5 h-3.5" />
              </span>
              FiberFlow
            </button>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => onSelectTab('call_reminders')}
              aria-label={`Call Reminders${
                activeAlerts.totalCount > 0 ? `, ${activeAlerts.totalCount} active` : ''
              }`}
              className={`relative h-9 w-9 rounded-full flex items-center justify-center transition-colors cursor-pointer ${
                activeTab === 'call_reminders'
                  ? 'bg-[#0071e3] text-white'
                  : activeAlerts.totalCount > 0
                  ? 'text-amber-600 bg-amber-50/90 hover:bg-amber-100'
                  : 'text-slate-700 hover:bg-blue-50/90 hover:text-[#0071e3]'
              }`}
            >
              <BellRing className="w-[18px] h-[18px]" />
              {activeAlerts.totalCount > 0 && (
                <span className="absolute top-1 right-1 min-w-[16px] h-4 px-1 rounded-full bg-rose-600 text-white text-[10px] font-semibold font-mono tabular-nums flex items-center justify-center">
                  {activeAlerts.totalCount > 99 ? '99+' : activeAlerts.totalCount}
                </span>
              )}
            </button>

            <div className="relative" ref={mobileAccountRef}>
              <button
                type="button"
                onClick={() => setAccountOpen((prev) => !prev)}
                aria-label={`Active account: ${activeUser.name}`}
                aria-expanded={accountOpen}
                className="h-9 pl-1.5 pr-2 rounded-full bg-white/75 hover:bg-white border border-blue-200/70 flex items-center gap-1.5 transition-colors cursor-pointer"
              >
                <span className="h-6 w-6 rounded-full bg-[#0071e3] text-white text-[11px] font-semibold flex items-center justify-center shrink-0">
                  {initials}
                </span>
                <ChevronsUpDown className="w-3.5 h-3.5 text-slate-500 shrink-0" />
              </button>

              {accountOpen && renderAccountMenu('absolute right-0 mt-2')}
            </div>
          </div>
        </div>
      </header>

      {/* Mobile Slide-Over Left Drawer */}
      {mobileMenuOpen && (
        <div className="sm:hidden fixed inset-0 z-50 flex">
          <button
            type="button"
            aria-label="Close navigation drawer"
            onClick={() => setMobileMenuOpen(false)}
            className="fixed inset-0 bg-slate-900/30 backdrop-blur-[2px] cursor-pointer"
          />
          <aside
            aria-label="Mobile navigation drawer"
            className="relative z-10 w-72 max-w-[82vw] h-full glass-popover border-r border-blue-100/80 flex flex-col"
          >
            <div className="h-14 px-4 border-b border-blue-100/80 flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <span className="h-8 w-8 rounded-xl bg-gradient-to-br from-[#0071e3] to-sky-500 text-white flex items-center justify-center shadow-sm shadow-blue-500/25">
                  <Radio className="w-4 h-4" />
                </span>
                <div>
                  <p className="font-display text-base font-bold tracking-tight text-slate-900 leading-tight">
                    FiberFlow
                  </p>
                  <p className="text-[10px] font-medium uppercase tracking-wider text-slate-400">
                    ISP Operations
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="Close navigation menu"
                className="h-8 w-8 rounded-lg flex items-center justify-center text-slate-500 hover:bg-blue-50 hover:text-slate-900 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <nav
              aria-label="Mobile navigation"
              className="flex-1 overflow-y-auto px-3 py-4 flex flex-col gap-1"
            >
              <p className="px-3 pb-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
                Navigation
              </p>
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const isActive = activeTab === item.id;
                const badgeCount = getBadgeCount(item.id);
                const isLockedPendingPage =
                  item.id === 'pending_product' && !canAccessPendingProduct;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => {
                      onSelectTab(item.id);
                      setMobileMenuOpen(false);
                    }}
                    aria-current={isActive ? 'page' : undefined}
                    className={`w-full text-left px-3 py-2.5 rounded-xl text-sm font-medium transition-all flex items-center justify-between gap-2 cursor-pointer ${
                      isActive
                        ? 'bg-[#0071e3] text-white shadow-[0_6px_16px_-6px_rgba(0,113,227,0.55)]'
                        : 'text-slate-700 hover:bg-blue-50'
                    }`}
                  >
                    <span className="flex items-center gap-3">
                      <Icon className="w-[18px] h-[18px] shrink-0" />
                      <span>{item.label}</span>
                    </span>
                    {isLockedPendingPage ? (
                      <Lock className="w-3.5 h-3.5 opacity-60 shrink-0" />
                    ) : (
                      badgeCount > 0 && (
                        <span
                          className={`min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center ${
                            isActive
                              ? 'bg-white/25 text-white'
                              : item.id === 'call_reminders'
                              ? 'bg-rose-100 text-rose-800'
                              : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {badgeCount > 99 ? '99+' : badgeCount}
                        </span>
                      )
                    )}
                  </button>
                );
              })}
            </nav>

            <div className="p-3 border-t border-blue-100/80 space-y-2">
              <div className="px-3 py-2.5 rounded-xl bg-blue-50/70 border border-blue-100 flex items-center gap-2.5">
                <span className="h-8 w-8 rounded-full bg-[#0071e3] text-white text-xs font-semibold flex items-center justify-center shrink-0">
                  {initials}
                </span>
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-slate-900 truncate">
                    {activeUser.name}
                  </p>
                  <p className="text-[11px] text-slate-500 truncate">
                    {activeRole?.name ?? 'Staff'} · {activeUser.department}
                  </p>
                </div>
              </div>
            </div>
          </aside>
        </div>
      )}
    </>
  );
};
