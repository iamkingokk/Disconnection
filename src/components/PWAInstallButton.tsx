import React, { useState } from 'react';
import { Download, Share2, X } from 'lucide-react';
import { usePWAInstall } from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  variant?: 'sidebar' | 'compact' | 'card';
  collapsed?: boolean;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({
  variant = 'sidebar',
  collapsed = false,
}) => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  const handleClick = () => {
    if (isInstallable) {
      void install();
      return;
    }
    if (isIOS) {
      setShowIOSGuide(true);
    }
  };

  if (!isInstallable && !isIOS) {
    return null;
  }

  const buttonNode =
    variant === 'compact' ? (
      <button
        type="button"
        onClick={handleClick}
        aria-label="Install SpeedNet App"
        title="Install SpeedNet App"
        className="h-9 px-2.5 rounded-full bg-[#0071e3] hover:bg-[#0062c4] text-white text-xs font-semibold flex items-center gap-1.5 shadow-xs transition-colors cursor-pointer shrink-0"
      >
        <Download className="w-3.5 h-3.5 shrink-0" />
        <span>Install</span>
      </button>
    ) : variant === 'card' ? (
      <button
        type="button"
        onClick={handleClick}
        className="w-full py-2.5 px-4 rounded-xl border border-blue-200 bg-white/85 hover:bg-blue-50 text-xs font-semibold text-[#0071e3] flex items-center justify-center gap-2 transition-colors cursor-pointer shadow-xs"
      >
        <Download className="w-4 h-4 shrink-0" />
        <span>{isIOS ? 'Add App Shortcut (iOS)' : 'Install App Shortcut'}</span>
      </button>
    ) : (
      <button
        type="button"
        onClick={handleClick}
        aria-label="Install App"
        title={collapsed ? 'Install App Shortcut' : undefined}
        className={`w-full rounded-xl bg-[#0071e3] hover:bg-[#0062c4] text-white text-xs font-semibold flex items-center transition-colors cursor-pointer shadow-xs ${
          collapsed ? 'h-9 justify-center' : 'px-3 py-2 justify-center gap-2'
        }`}
      >
        <Download className="w-3.5 h-3.5 shrink-0" />
        {!collapsed && <span>Install App</span>}
      </button>
    );

  return (
    <>
      {buttonNode}

      {showIOSGuide && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Install on iPhone or iPad"
          className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-sm flex items-center justify-center p-4"
        >
          <div className="glass-popover w-full max-w-sm rounded-3xl p-5 space-y-4 shadow-xl">
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="font-display text-base font-bold text-slate-900">
                  Install SpeedNet Shortcut
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Add to your iPhone / iPad home screen
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                aria-label="Close install guide"
                className="p-1.5 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <ol className="space-y-2 text-xs text-slate-700 list-decimal pl-4">
              <li>
                Tap the{' '}
                <span className="inline-flex items-center gap-1 font-semibold text-[#0071e3]">
                  <Share2 className="w-3.5 h-3.5" /> Share
                </span>{' '}
                button in Safari&apos;s toolbar.
              </li>
              <li>
                Scroll down and tap <strong>Add to Home Screen</strong>.
              </li>
              <li>
                Tap <strong>Add</strong> to launch SpeedNet Khulna Disconnection
                Portal like a native app.
              </li>
            </ol>

            <button
              type="button"
              onClick={() => setShowIOSGuide(false)}
              className="w-full py-2 rounded-xl bg-[#0071e3] hover:bg-[#0062c4] text-white text-xs font-semibold cursor-pointer"
            >
              Got It
            </button>
          </div>
        </div>
      )}
    </>
  );
};
