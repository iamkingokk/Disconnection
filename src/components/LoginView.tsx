import React, { useState } from 'react';
import {
  Eye,
  EyeOff,
  Lock,
  Mail,
  Radio,
} from 'lucide-react';
import { UserAccount } from '../types/portal';
import {
  loginWithPassword,
  setInitialAccountPassword,
} from '../services/authApi';
import { PWAInstallButton } from './PWAInstallButton';

interface LoginViewProps {
  users: UserAccount[];
  isCheckingSession: boolean;
  onAuthenticated: (user: UserAccount, newPasswordHash?: string) => void;
}

export const LoginView: React.FC<LoginViewProps> = ({
  users,
  isCheckingSession,
  onAuthenticated,
}) => {
  const [emailInput, setEmailInput] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg('');

    const normEmail = emailInput.trim().toLowerCase();
    if (!normEmail || !password) {
      setErrorMsg('Please enter your email/username and password.');
      return;
    }

    const matchedUser =
      users.find((u) => u.email.trim().toLowerCase() === normEmail) ?? null;

    if (!matchedUser || !matchedUser.active) {
      setErrorMsg('Invalid email/username or password.');
      return;
    }

    if (password.length < 6) {
      setErrorMsg('Password must be at least 6 characters long.');
      return;
    }

    setSubmitting(true);
    if (!matchedUser.passwordHash) {
      const setupRes = await setInitialAccountPassword(matchedUser, password);
      setSubmitting(false);
      if (!setupRes.ok) {
        setErrorMsg(setupRes.error || 'Unable to sign in.');
        return;
      }
      onAuthenticated(matchedUser, setupRes.passwordHash);
      return;
    }

    const res = await loginWithPassword(matchedUser, password);
    setSubmitting(false);
    if (!res.ok) {
      setErrorMsg(res.error || 'Invalid email or password.');
      return;
    }
    onAuthenticated(matchedUser);
  };

  if (isCheckingSession) {
    return (
      <div className="min-h-screen apple-glass-canvas flex items-center justify-center p-6">
        <div className="glass-panel rounded-3xl p-8 max-w-sm w-full text-center space-y-3">
          <div className="h-11 w-11 rounded-2xl bg-[#0071e3] text-white flex items-center justify-center mx-auto shadow-sm">
            <Radio className="w-5 h-5 animate-pulse" />
          </div>
          <p className="font-display text-base font-bold text-slate-900">
            Restoring Session...
          </p>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen apple-glass-canvas flex flex-col justify-center items-center px-4 py-10">
      <div className="w-full max-w-sm space-y-5">
        <div className="text-center space-y-2">
          <div className="h-12 w-12 rounded-2xl bg-gradient-to-br from-[#0071e3] to-sky-500 text-white flex items-center justify-center mx-auto shadow-md shadow-blue-500/25">
            <Radio className="w-6 h-6" />
          </div>
          <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-slate-900">
            SpeedNet Khulna Disconnection Portal
          </h1>
          <p className="text-xs text-slate-600">
            Sign in with your email/username and password
          </p>
        </div>

        <div className="glass-panel rounded-3xl p-6 sm:p-7 shadow-xl shadow-blue-950/5">
          <form onSubmit={handleSubmit} className="space-y-4">
            <div>
              <label
                htmlFor="login-email"
                className="block text-xs font-semibold text-slate-700 mb-1.5"
              >
                Email or Username
              </label>
              <div className="relative">
                <Mail className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="login-email"
                  type="text"
                  required
                  autoComplete="username"
                  value={emailInput}
                  onChange={(e) => {
                    setEmailInput(e.target.value);
                    setErrorMsg('');
                  }}
                  placeholder="Enter your email or username"
                  className="glass-input w-full pl-10 pr-3.5 py-2.5 text-xs rounded-xl text-slate-900"
                />
              </div>
            </div>

            <div>
              <label
                htmlFor="login-password"
                className="block text-xs font-semibold text-slate-700 mb-1.5"
              >
                Password
              </label>
              <div className="relative">
                <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  id="login-password"
                  type={showPassword ? 'text' : 'password'}
                  required
                  autoComplete="current-password"
                  value={password}
                  onChange={(e) => {
                    setPassword(e.target.value);
                    setErrorMsg('');
                  }}
                  placeholder="Enter your password"
                  className="glass-input w-full pl-10 pr-10 py-2.5 text-xs rounded-xl text-slate-900"
                />
                <button
                  type="button"
                  onClick={() => setShowPassword((prev) => !prev)}
                  aria-label={showPassword ? 'Hide password' : 'Show password'}
                  className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                >
                  {showPassword ? (
                    <EyeOff className="w-4 h-4" />
                  ) : (
                    <Eye className="w-4 h-4" />
                  )}
                </button>
              </div>
            </div>

            {errorMsg && (
              <div
                role="alert"
                className="rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2.5 text-xs font-medium text-rose-700"
              >
                {errorMsg}
              </div>
            )}

            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 text-xs font-semibold text-white bg-[#0071e3] hover:bg-[#0062c4] rounded-xl shadow-sm transition-colors cursor-pointer disabled:opacity-55"
            >
              {submitting ? 'Signing In...' : 'Sign In'}
            </button>
          </form>
        </div>

        <PWAInstallButton variant="card" />
      </div>
    </div>
  );
};
