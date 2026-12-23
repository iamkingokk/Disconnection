import { UserAccount } from '../types/portal';

export interface AuthSessionInfo {
  userId: string;
  email: string;
  roleId: string;
  exp?: number;
}

export interface AuthApiResult {
  ok: boolean;
  authenticated?: boolean;
  session?: AuthSessionInfo | null;
  passwordHash?: string;
  error?: string;
}

export async function fetchAuthSession(): Promise<AuthApiResult> {
  try {
    const res = await fetch('/api/auth', {
      method: 'GET',
      credentials: 'include',
      cache: 'no-store',
    });
    const data = (await res.json()) as AuthApiResult;
    if (!res.ok) {
      return { ok: false, authenticated: false, error: data.error || 'Session check failed.' };
    }
    return data;
  } catch {
    return { ok: false, authenticated: false, error: 'Unable to verify session.' };
  }
}

export async function loginWithPassword(
  user: UserAccount,
  password: string
): Promise<AuthApiResult> {
  try {
    const res = await fetch('/api/auth', {
      method: 'POST',
      credentials: 'include',
      cache: 'no-store',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        action: 'login',
        user: {
          id: user.id,
          email: user.email,
          roleId: user.roleId,
          passwordHash: user.passwordHash ?? '',
        },
        password,
      }),
    });
    const data = (await res.json()) as AuthApiResult;
    if (!res.ok || !data.ok) {
      return { ok: false, error: data.error || 'Sign in failed.' };
    }
    return data;
  } catch {
    return { ok: false, error: 'Network error while signing in.' };
  }
}

export async function setInitialAccountPassword(
  user: UserAccount,
  password: string
): Promise<AuthApiResult> {
  try {
    const res = await fetch('/api/auth', {
      method: 'POST',
      credentials: 'include',
      cache: 'no-store',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        action: 'set-password',
        user: {
          id: user.id,
          email: user.email,
          roleId: user.roleId,
          passwordHash: user.passwordHash ?? '',
        },
        password,
      }),
    });
    const data = (await res.json()) as AuthApiResult;
    if (!res.ok || !data.ok) {
      return { ok: false, error: data.error || 'Failed to save password.' };
    }
    return data;
  } catch {
    return { ok: false, error: 'Network error while saving password.' };
  }
}

export async function hashStaffPassword(password: string): Promise<AuthApiResult> {
  try {
    const res = await fetch('/api/auth', {
      method: 'POST',
      credentials: 'include',
      cache: 'no-store',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        action: 'hash-password',
        password,
      }),
    });
    const data = (await res.json()) as AuthApiResult;
    if (!res.ok || !data.ok) {
      return { ok: false, error: data.error || 'Failed to hash password.' };
    }
    return data;
  } catch {
    return { ok: false, error: 'Network error while hashing password.' };
  }
}

export async function logoutAuthSession(): Promise<void> {
  try {
    await fetch('/api/auth', {
      method: 'POST',
      credentials: 'include',
      cache: 'no-store',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'logout' }),
    });
  } catch {
    // Best-effort clear cookie
  }
}
