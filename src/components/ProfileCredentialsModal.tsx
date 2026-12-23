import React, { useState } from 'react';
import { Check, KeyRound, UserCheck, X } from 'lucide-react';
import { UserAccount } from '../types/portal';
import { hashStaffPassword } from '../services/authApi';

interface ProfileCredentialsModalProps {
  isOpen: boolean;
  onClose: () => void;
  activeUser: UserAccount;
  users: UserAccount[];
  onUpdateUsers: (next: UserAccount[]) => void;
  notifyToast: (title: string, detail: string) => void;
}

export const ProfileCredentialsModal: React.FC<ProfileCredentialsModalProps> = ({
  isOpen,
  onClose,
  activeUser,
  users,
  onUpdateUsers,
  notifyToast,
}) => {
  const [name, setName] = useState(activeUser.name);
  const [email, setEmail] = useState(activeUser.email);
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  if (!isOpen) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');

    if (!name.trim()) {
      setError('Name cannot be empty.');
      return;
    }
    if (!email.trim()) {
      setError('Username / Email cannot be empty.');
      return;
    }

    let nextPasswordHash = activeUser.passwordHash;
    if (newPassword.trim()) {
      if (newPassword.trim() !== confirmPassword.trim()) {
        setError('New password and confirmation do not match.');
        return;
      }
      if (newPassword.trim().length < 4) {
        setError('Password must be at least 4 characters.');
        return;
      }
      setBusy(true);
      const hashed = await hashStaffPassword(newPassword.trim());
      setBusy(false);
      if (hashed.ok && hashed.passwordHash) {
        nextPasswordHash = hashed.passwordHash;
      } else {
        setError(hashed.error || 'Failed to hash password.');
        return;
      }
    }

    const updatedUsers = users.map((u) =>
      u.id === activeUser.id
        ? {
            ...u,
            name: name.trim(),
            email: email.trim(),
            passwordHash: nextPasswordHash,
          }
        : u
    );

    onUpdateUsers(updatedUsers);
    notifyToast(
      'Credentials Updated Successfully',
      `Username & password updated for ${name.trim()}`
    );
    onClose();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Change Username & Password"
      className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-sm flex items-center justify-center p-4"
    >
      <div className="glass-popover w-full max-w-md rounded-3xl overflow-hidden flex flex-col shadow-2xl">
        <div className="px-6 py-4 border-b border-slate-200/70 flex items-center justify-between gap-3 bg-blue-50/50">
          <div>
            <h2 className="font-display text-lg font-bold text-slate-900 flex items-center gap-2">
              <KeyRound className="w-5 h-5 text-[#0071e3]" />
              Change Username &amp; Password
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Update your personal login credentials securely
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close dialog"
            className="p-2 rounded-full text-slate-500 hover:bg-slate-100 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          {error && (
            <div
              role="alert"
              className="px-4 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700"
            >
              {error}
            </div>
          )}

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Full Name *
            </label>
            <input
              type="text"
              required
              value={name}
              onChange={(e) => setName(e.target.value)}
              className="glass-input w-full px-3 py-2 text-xs rounded-xl"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Username / Email *
            </label>
            <input
              type="text"
              required
              value={email}
              onChange={(e) => setEmail(e.target.value)}
              className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                New Password
              </label>
              <input
                type="password"
                value={newPassword}
                onChange={(e) => setNewPassword(e.target.value)}
                placeholder="Leave blank to keep"
                className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Confirm Password
              </label>
              <input
                type="password"
                value={confirmPassword}
                onChange={(e) => setConfirmPassword(e.target.value)}
                placeholder="Confirm password"
                className="glass-input w-full px-3 py-2 text-xs rounded-xl font-mono"
              />
            </div>
          </div>

          <div className="pt-3 border-t border-slate-200/70 flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={busy}
              className="px-5 py-2 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm cursor-pointer inline-flex items-center gap-1.5 disabled:opacity-60"
            >
              <Check className="w-4 h-4" />
              {busy ? 'Saving...' : 'Save Credentials'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
