import React, { useEffect, useRef, useState } from 'react';
import {
  BarChart3,
  Bell,
  BellRing,
  Check,
  CheckCheck,
  ChevronsUpDown,
  ClipboardList,
  FileSpreadsheet,
  LayoutDashboard,
  Menu,
  Package,
  PanelLeftClose,
  PanelLeftOpen,
  PhoneCall,
  Radio,
  RefreshCw,
  Settings,
  Trash2,
  X,
} from 'lucide-react';
import {
  NavTab,
  NotificationCategory,
  NotificationItem,
  OfficeSequenceRule,
  PhoneCallRecord,
  ProductCollectionRecord,
  RoleDefinition,
  UserAccount,
} from '../types/portal';
import {
  ActivePortalAlerts,
  formatPortalDateTime,
} from '../utils/portalLogic';
import { WebPushPermissionState } from '../utils/webPush';
import { ActiveCallRemindersPanel } from './LiveAlertsBanner';

interface SideNavProps {
  activeTab: NavTab;
  onSelectTab: (tab: NavTab) => void;
  pendingTaskCount: number;
  connectedSheetsCount: number;
  activeAlerts: ActivePortalAlerts;
  officeRules: OfficeSequenceRule[];
  onCallSubscriberNow: (callRecord: PhoneCallRecord) => void;
  onCompleteTurnOffReconnect: (productId: string) => void;
  onJumpToReconnectRecord: (product: ProductCollectionRecord) => void;
  notifications: NotificationItem[];
  onMarkRead: (id: string) => void;
  onMarkAllRead: () => void;
  onClearNotifications: () => void;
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
  { id: 'call_report', label: 'Call Report', icon: BarChart3 },
  { id: 'google_sheet_api', label: 'Google Sheet API', icon: FileSpreadsheet },
  { id: 'settings', label: 'Settings', icon: Settings },
];

function formatRelativeTime(iso: string): string {
  return formatPortalDateTime(iso);
}

export const SideNav: React.FC<SideNavProps> = ({
  activeTab,
  onSelectTab,
  pendingTaskCount,
  connectedSheetsCount,
  activeAlerts,
  officeRules,
  onCallSubscriberNow,
  onCompleteTurnOffReconnect,
  onJumpToReconnectRecord,
  notifications,
  onMarkRead,
  onMarkAllRead,
  onClearNotifications,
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
  const [remindersOpen, setRemindersOpen] = useState(false);
  const [notifOpen, setNotifOpen] = useState(false);
  const [notifFilter, setNotifFilter] = useState<'all' | NotificationCategory>('all');
  const [accountOpen, setAccountOpen] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const desktopRemindersRef = useRef<HTMLDivElement>(null);
  const mobileRemindersRef = useRef<HTMLDivElement>(null);
  const desktopNotifRef = useRef<HTMLDivElement>(null);
  const mobileNotifRef = useRef<HTMLDivElement>(null);
  const desktopAccountRef = useRef<HTMLDivElement>(null);
  const mobileAccountRef = useRef<HTMLDivElement>(null);

  const unreadCount = notifications.filter((n) => !n.read).length;
  const activeRole = roles.find((r) => r.id === activeUser.roleId);

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      const inReminders =
        desktopRemindersRef.current?.contains(target) ||
        mobileRemindersRef.current?.contains(target);
      if (!inReminders) {
        setRemindersOpen(false);
      }

      const inNotif =
        desktopNotifRef.current?.contains(target) ||
        mobileNotifRef.current?.contains(target);
      if (!inNotif) {
        setNotifOpen(false);
      }

      const inAccount =
        desktopAccountRef.current?.contains(target) ||
        mobileAccountRef.current?.contains(target);
      if (!inAccount) {
        setAccountOpen(false);
      }
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setRemindersOpen(false);
        setNotifOpen(false);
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

  const filteredNotifs =
    notifFilter === 'all'
      ? notifications
      : notifications.filter((n) => n.category === notifFilter);

  const initials = activeUser.name
    .split(' ')
    .map((part) => part[0])
    .slice(0, 2)
    .join('')
    .toUpperCase();

  const renderNotificationsPanel = (positionClass: string) => (
    <div
      role="dialog"
      aria-label="Live activity notifications"
      className={`glass-popover rounded-2xl overflow-hidden z-50 ${positionClass}`}
    >
      <div className="px-4 py-3.5 border-b border-slate-200/70 flex items-center justify-between">
        <div>
          <h2 className="text-sm font-semibold text-slate-900">
            Live Activity Feed
          </h2>
          <p className="text-xs text-slate-500 tabular-nums">
            {unreadCount} unread · {notifications.length} total updates
          </p>
        </div>
        <div className="flex items-center gap-1">
          {unreadCount > 0 && (
            <button
              type="button"
              onClick={onMarkAllRead}
              className="px-2.5 py-1.5 text-xs font-medium text-[#0071e3] hover:bg-blue-50 rounded-lg transition-colors flex items-center gap-1 whitespace-nowrap cursor-pointer"
            >
              <CheckCheck className="w-3.5 h-3.5" />
              Mark all read
            </button>
          )}
          {notifications.length > 0 && (
            <button
              type="button"
              onClick={onClearNotifications}
              aria-label="Clear all notifications"
              className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      {/* Web Push Quick Status Strip */}
      <div className="px-4 py-2 border-b border-slate-200/60 bg-blue-50/45 flex items-center justify-between gap-2 text-[11px]">
        <span className="flex items-center gap-1.5 text-slate-700 font-medium">
          <BellRing className="w-3.5 h-3.5 text-[#0071e3]" />
          Web Push Alerts
        </span>
        {webPushPermission === 'granted' ? (
          <button
            type="button"
            onClick={() => onToggleWebPush(!webPushEnabled)}
            className={`px-2 py-0.5 rounded-full font-semibold cursor-pointer transition-colors ${
              webPushEnabled
                ? 'bg-emerald-100 text-emerald-800 hover:bg-emerald-200'
                : 'bg-slate-200 text-slate-600 hover:bg-slate-300'
            }`}
          >
            {webPushEnabled ? 'ON' : 'OFF'}
          </button>
        ) : webPushPermission === 'denied' ? (
          <span className="text-rose-600 font-semibold">Blocked in Browser</span>
        ) : webPushPermission === 'unsupported' ? (
          <span className="text-slate-400">In-App Only</span>
        ) : (
          <button
            type="button"
            onClick={() => void onEnableWebPush()}
            className="px-2.5 py-0.5 rounded-full bg-[#0071e3] text-white font-semibold hover:bg-[#0062c4] cursor-pointer"
          >
            Enable Push
          </button>
        )}
      </div>

      {/* Category Filter Bar */}
      <div className="px-3 py-2 border-b border-slate-200/60 bg-white/50 flex items-center gap-1 overflow-x-auto">
        {(
          [
            { id: 'all', label: 'All' },
            { id: 'phone_call', label: 'Phone Calls' },
            { id: 'task_list', label: 'Task List' },
            { id: 'product_collection', label: 'Collection' },
            { id: 'system', label: 'System' },
          ] as const
        ).map((f) => (
          <button
            key={f.id}
            type="button"
            onClick={() => setNotifFilter(f.id)}
            className={`px-2.5 py-1 text-xs font-medium rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
              notifFilter === f.id
                ? 'bg-[#0071e3] text-white'
                : 'text-slate-600 hover:bg-blue-50 hover:text-slate-900'
            }`}
          >
            {f.label}
          </button>
        ))}
      </div>

      <div className="max-h-[380px] overflow-y-auto portal-scroll divide-y divide-slate-200/60">
        {filteredNotifs.length === 0 ? (
          <div className="py-10 px-4 text-center">
            <p className="text-sm font-medium text-slate-600">
              No notifications in this view
            </p>
            <p className="text-xs text-slate-400 mt-1">
              Call logs, collection updates, and sheet sync events appear here live.
            </p>
          </div>
        ) : (
          filteredNotifs.map((item) => (
            <div
              key={item.id}
              className={`px-4 py-3 flex items-start gap-3 transition-colors ${
                item.read ? 'bg-transparent' : 'bg-blue-50/50'
              }`}
            >
              <div
                className={`mt-0.5 h-8 w-8 rounded-xl shrink-0 flex items-center justify-center ${
                  item.category === 'phone_call'
                    ? 'bg-blue-100/90 text-[#0071e3]'
                    : item.category === 'task_list'
                    ? 'bg-amber-100/90 text-amber-700'
                    : item.category === 'product_collection'
                    ? 'bg-sky-100/90 text-sky-700'
                    : 'bg-slate-100 text-slate-600'
                }`}
              >
                {item.category === 'phone_call' ? (
                  <PhoneCall className="w-4 h-4" />
                ) : item.category === 'task_list' ? (
                  <ClipboardList className="w-4 h-4" />
                ) : item.category === 'product_collection' ? (
                  <Package className="w-4 h-4" />
                ) : (
                  <RefreshCw className="w-4 h-4" />
                )}
              </div>
              <div className="min-w-0 flex-1">
                <div className="flex items-start justify-between gap-2">
                  <p className="text-xs font-semibold text-slate-900 leading-snug">
                    {item.title}
                  </p>
                  {!item.read && (
                    <button
                      type="button"
                      onClick={() => onMarkRead(item.id)}
                      aria-label={`Mark "${item.title}" as read`}
                      className="text-[11px] font-medium text-[#0071e3] hover:underline shrink-0 cursor-pointer"
                    >
                      Read
                    </button>
                  )}
                </div>
                <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">
                  {item.detail}
                </p>
                <div className="mt-1.5 flex items-center gap-1.5 text-[11px] text-slate-400">
                  <span className="font-medium text-slate-500">{item.actorName}</span>
                  <span aria-hidden="true">·</span>
                  <span className="font-mono tabular-nums">
                    {formatRelativeTime(item.timestamp)}
                  </span>
                </div>
              </div>
            </div>
          ))
        )}
      </div>
    </div>
  );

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
            const showTaskBadge = item.id === 'task_list' && pendingTaskCount > 0;
            const showApiDot =
              item.id === 'google_sheet_api' && connectedSheetsCount > 0;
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
                {showTaskBadge &&
                  (collapsed ? (
                    <span className="absolute top-1.5 right-2 min-w-[16px] h-4 px-1 rounded-full bg-amber-500 text-white text-[10px] font-bold font-mono tabular-nums flex items-center justify-center">
                      {pendingTaskCount}
                    </span>
                  ) : (
                    <span
                      className={`min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center shrink-0 ${
                        isActive
                          ? 'bg-white/25 text-white'
                          : 'bg-amber-100 text-amber-800'
                      }`}
                    >
                      {pendingTaskCount}
                    </span>
                  ))}
              </button>
            );
          })}
        </nav>

        {/* Zone 3: Active Call Reminders + Notifications + Active Account Switcher */}
        <div className="border-t border-blue-100/80 p-3 flex flex-col gap-2">
          {/* Active Call Reminders */}
          <div className="relative" ref={desktopRemindersRef}>
            <button
              type="button"
              onClick={() => {
                setRemindersOpen((prev) => !prev);
                setNotifOpen(false);
                setAccountOpen(false);
              }}
              aria-label={`Active Call Reminders${
                activeAlerts.totalCount > 0 ? `, ${activeAlerts.totalCount} active` : ''
              }`}
              aria-expanded={remindersOpen}
              title={
                collapsed
                  ? `Call Reminders (${activeAlerts.totalCount} active)`
                  : undefined
              }
              className={`relative w-full rounded-xl flex items-center transition-colors cursor-pointer ${
                collapsed
                  ? 'h-10 justify-center'
                  : 'px-3 py-2.5 justify-between gap-2'
              } ${
                remindersOpen
                  ? 'bg-amber-100 text-amber-950 border border-amber-300/90 shadow-xs'
                  : activeAlerts.totalCount > 0
                  ? 'bg-amber-50/90 hover:bg-amber-100/80 text-amber-900 border border-amber-200/80'
                  : 'text-slate-700 hover:bg-blue-50/90 hover:text-[#0071e3]'
              }`}
            >
              <span className="flex items-center gap-3 min-w-0">
                <span className="relative shrink-0">
                  <BellRing
                    className={`w-[18px] h-[18px] ${
                      activeAlerts.totalCount > 0 ? 'text-amber-600' : ''
                    }`}
                  />
                  {activeAlerts.totalCount > 0 && !collapsed && (
                    <span className="absolute -top-0.5 -right-0.5 h-2 w-2 rounded-full bg-rose-500 animate-pulse" />
                  )}
                </span>
                {!collapsed && (
                  <span className="text-sm font-medium truncate">
                    Call Reminders
                  </span>
                )}
              </span>

              {activeAlerts.totalCount > 0 ? (
                collapsed ? (
                  <span className="absolute top-1.5 right-2 min-w-[16px] h-4 px-1 rounded-full bg-amber-500 text-white text-[10px] font-semibold font-mono tabular-nums flex items-center justify-center">
                    {activeAlerts.totalCount > 99 ? '99+' : activeAlerts.totalCount}
                  </span>
                ) : (
                  <span className="min-w-[20px] h-5 px-1.5 rounded-full bg-amber-500 text-white text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center shrink-0">
                    {activeAlerts.totalCount > 99 ? '99+' : activeAlerts.totalCount}
                  </span>
                )
              ) : (
                !collapsed && (
                  <span className="min-w-[20px] h-5 px-1.5 rounded-full bg-slate-100 text-slate-500 text-[11px] font-mono tabular-nums flex items-center justify-center shrink-0">
                    0
                  </span>
                )
              )}
            </button>

            {remindersOpen && (
              <ActiveCallRemindersPanel
                alerts={activeAlerts}
                officeRules={officeRules}
                positionClass="absolute left-full bottom-0 ml-3 w-[430px] max-w-[calc(100vw-110px)]"
                onCallSubscriberNow={onCallSubscriberNow}
                onCompleteTurnOffReconnect={onCompleteTurnOffReconnect}
                onJumpToReconnectRecord={onJumpToReconnectRecord}
                onClose={() => setRemindersOpen(false)}
              />
            )}
          </div>

          {/* Notification Bell */}
          <div className="relative" ref={desktopNotifRef}>
            <button
              type="button"
              onClick={() => {
                setNotifOpen((prev) => !prev);
                setRemindersOpen(false);
                setAccountOpen(false);
              }}
              aria-label={`Notifications${unreadCount > 0 ? `, ${unreadCount} unread` : ''}`}
              aria-expanded={notifOpen}
              title={collapsed ? `Notifications (${unreadCount} unread)` : undefined}
              className={`relative w-full rounded-xl flex items-center transition-colors cursor-pointer ${
                collapsed
                  ? 'h-10 justify-center'
                  : 'px-3 py-2.5 justify-between gap-2'
              } ${
                notifOpen
                  ? 'bg-blue-50 text-[#0071e3]'
                  : 'text-slate-700 hover:bg-blue-50/90 hover:text-[#0071e3]'
              }`}
            >
              <span className="flex items-center gap-3 min-w-0">
                <Bell className="w-[18px] h-[18px] shrink-0" />
                {!collapsed && (
                  <span className="text-sm font-medium truncate">
                    Notifications
                  </span>
                )}
              </span>

              {unreadCount > 0 &&
                (collapsed ? (
                  <span className="absolute top-1.5 right-2 min-w-[16px] h-4 px-1 rounded-full bg-[#0071e3] text-white text-[10px] font-semibold font-mono tabular-nums flex items-center justify-center">
                    {unreadCount > 99 ? '99+' : unreadCount}
                  </span>
                ) : (
                  <span className="min-w-[20px] h-5 px-1.5 rounded-full bg-[#0071e3] text-white text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center shrink-0">
                    {unreadCount > 99 ? '99+' : unreadCount}
                  </span>
                ))}
            </button>

            {notifOpen &&
              renderNotificationsPanel(
                'absolute left-full bottom-0 ml-3 w-[410px] max-w-[calc(100vw-110px)]'
              )}
          </div>

          {/* Active Account Switcher */}
          <div className="relative" ref={desktopAccountRef}>
            <button
              type="button"
              onClick={() => {
                setAccountOpen((prev) => !prev);
                setRemindersOpen(false);
                setNotifOpen(false);
              }}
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
                setRemindersOpen(false);
                setNotifOpen(false);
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
            <div className="relative" ref={mobileRemindersRef}>
              <button
                type="button"
                onClick={() => {
                  setRemindersOpen((prev) => !prev);
                  setNotifOpen(false);
                  setAccountOpen(false);
                }}
                aria-label={`Active Call Reminders${
                  activeAlerts.totalCount > 0 ? `, ${activeAlerts.totalCount} active` : ''
                }`}
                aria-expanded={remindersOpen}
                className={`relative h-9 w-9 rounded-full flex items-center justify-center transition-colors cursor-pointer ${
                  activeAlerts.totalCount > 0
                    ? 'text-amber-600 bg-amber-50/90 hover:bg-amber-100'
                    : 'text-slate-700 hover:bg-blue-50/90 hover:text-[#0071e3]'
                }`}
              >
                <BellRing className="w-[18px] h-[18px]" />
                {activeAlerts.totalCount > 0 && (
                  <span className="absolute top-1 right-1 min-w-[16px] h-4 px-1 rounded-full bg-amber-500 text-white text-[10px] font-semibold font-mono tabular-nums flex items-center justify-center">
                    {activeAlerts.totalCount > 99 ? '99+' : activeAlerts.totalCount}
                  </span>
                )}
              </button>

              {remindersOpen && (
                <ActiveCallRemindersPanel
                  alerts={activeAlerts}
                  officeRules={officeRules}
                  positionClass="fixed left-3 right-3 top-16"
                  onCallSubscriberNow={onCallSubscriberNow}
                  onCompleteTurnOffReconnect={onCompleteTurnOffReconnect}
                  onJumpToReconnectRecord={onJumpToReconnectRecord}
                  onClose={() => setRemindersOpen(false)}
                />
              )}
            </div>

            <div className="relative" ref={mobileNotifRef}>
              <button
                type="button"
                onClick={() => {
                  setNotifOpen((prev) => !prev);
                  setRemindersOpen(false);
                  setAccountOpen(false);
                }}
                aria-label={`Notifications${unreadCount > 0 ? `, ${unreadCount} unread` : ''}`}
                aria-expanded={notifOpen}
                className="relative h-9 w-9 rounded-full flex items-center justify-center text-slate-700 hover:bg-blue-50/90 hover:text-[#0071e3] transition-colors cursor-pointer"
              >
                <Bell className="w-[18px] h-[18px]" />
                {unreadCount > 0 && (
                  <span className="absolute top-1 right-1 min-w-[16px] h-4 px-1 rounded-full bg-[#0071e3] text-white text-[10px] font-semibold font-mono tabular-nums flex items-center justify-center">
                    {unreadCount > 99 ? '99+' : unreadCount}
                  </span>
                )}
              </button>

              {notifOpen &&
                renderNotificationsPanel('fixed left-3 right-3 top-16')}
            </div>

            <div className="relative" ref={mobileAccountRef}>
              <button
                type="button"
                onClick={() => {
                  setAccountOpen((prev) => !prev);
                  setRemindersOpen(false);
                  setNotifOpen(false);
                }}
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
                const showTaskBadge =
                  item.id === 'task_list' && pendingTaskCount > 0;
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
                    {showTaskBadge && (
                      <span
                        className={`min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold font-mono tabular-nums flex items-center justify-center ${
                          isActive
                            ? 'bg-white/25 text-white'
                            : 'bg-amber-100 text-amber-800'
                        }`}
                      >
                        {pendingTaskCount}
                      </span>
                    )}
                  </button>
                );
              })}
            </nav>

            <div className="p-3 border-t border-blue-100/80 space-y-2">
              <button
                type="button"
                onClick={() => {
                  setMobileMenuOpen(false);
                  setRemindersOpen(true);
                }}
                className={`w-full px-3 py-2.5 rounded-xl flex items-center justify-between gap-2 text-xs font-semibold transition-colors cursor-pointer ${
                  activeAlerts.totalCount > 0
                    ? 'bg-amber-50/95 border border-amber-200/80 text-amber-900'
                    : 'bg-slate-50 border border-slate-200/70 text-slate-700'
                }`}
              >
                <span className="flex items-center gap-2.5">
                  <BellRing
                    className={`w-4 h-4 ${
                      activeAlerts.totalCount > 0 ? 'text-amber-600' : 'text-slate-500'
                    }`}
                  />
                  Call Reminders
                </span>
                <span
                  className={`min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-mono tabular-nums flex items-center justify-center ${
                    activeAlerts.totalCount > 0
                      ? 'bg-amber-500 text-white'
                      : 'bg-slate-200 text-slate-600'
                  }`}
                >
                  {activeAlerts.totalCount}
                </span>
              </button>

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
