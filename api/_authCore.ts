import crypto from 'crypto';

export const SESSION_COOKIE_NAME = 'fiberflow_session';
const SESSION_TTL_SECONDS = 60 * 60 * 24 * 30; // 30 days
const PBKDF2_ITERATIONS = 120000;
const PBKDF2_KEYLEN = 32;
const PBKDF2_DIGEST = 'sha256';

export interface SessionPayload {
  userId: string;
  email: string;
  roleId: string;
  exp: number;
}

declare global {
  var __fiberflowDevSessionSecret: string | undefined;
}

function getSessionSecret(): string | null {
  const configured =
    process.env.SESSION_SECRET?.trim() || process.env.AUTH_SECRET?.trim();
  if (configured) return configured;

  if (process.env.NODE_ENV === 'production') {
    return null;
  }

  if (!globalThis.__fiberflowDevSessionSecret) {
    globalThis.__fiberflowDevSessionSecret = crypto.randomBytes(32).toString('hex');
  }
  return globalThis.__fiberflowDevSessionSecret;
}

export function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto
    .pbkdf2Sync(password, salt, PBKDF2_ITERATIONS, PBKDF2_KEYLEN, PBKDF2_DIGEST)
    .toString('hex');
  return `pbkdf2$${PBKDF2_ITERATIONS}$${salt}$${derived}`;
}

export function verifyPassword(password: string, storedHash: string): boolean {
  if (!password || !storedHash) return false;
  const parts = storedHash.split('$');
  if (parts.length !== 4 || parts[0] !== 'pbkdf2') return false;
  const iterations = Number.parseInt(parts[1], 10);
  const salt = parts[2];
  const expectedHex = parts[3];
  if (!Number.isFinite(iterations) || iterations < 10000 || !salt || !expectedHex) {
    return false;
  }
  const actualBuf = crypto.pbkdf2Sync(
    password,
    salt,
    iterations,
    PBKDF2_KEYLEN,
    PBKDF2_DIGEST
  );
  const expectedBuf = Buffer.from(expectedHex, 'hex');
  if (actualBuf.length !== expectedBuf.length) return false;
  return crypto.timingSafeEqual(actualBuf, expectedBuf);
}

export function signSessionToken(
  user: { id: string; email: string; roleId: string }
): string | null {
  const secret = getSessionSecret();
  if (!secret) return null;

  const payload: SessionPayload = {
    userId: user.id,
    email: user.email,
    roleId: user.roleId,
    exp: Math.floor(Date.now() / 1000) + SESSION_TTL_SECONDS,
  };
  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const sig = crypto
    .createHmac('sha256', secret)
    .update(payloadB64)
    .digest('base64url');
  return `${payloadB64}.${sig}`;
}

export function verifySessionToken(token: string | undefined | null): SessionPayload | null {
  if (!token || typeof token !== 'string') return null;
  const secret = getSessionSecret();
  if (!secret) return null;

  const dotIdx = token.indexOf('.');
  if (dotIdx <= 0) return null;
  const payloadB64 = token.slice(0, dotIdx);
  const providedSig = token.slice(dotIdx + 1);
  if (!payloadB64 || !providedSig) return null;

  const expectedSig = crypto
    .createHmac('sha256', secret)
    .update(payloadB64)
    .digest('base64url');

  const a = Buffer.from(providedSig, 'utf8');
  const b = Buffer.from(expectedSig, 'utf8');
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) {
    return null;
  }

  try {
    const decoded = JSON.parse(
      Buffer.from(payloadB64, 'base64url').toString('utf8')
    ) as Partial<SessionPayload>;
    if (
      typeof decoded.userId !== 'string' ||
      typeof decoded.email !== 'string' ||
      typeof decoded.roleId !== 'string' ||
      typeof decoded.exp !== 'number'
    ) {
      return null;
    }
    if (decoded.exp < Math.floor(Date.now() / 1000)) {
      return null;
    }
    return decoded as SessionPayload;
  } catch {
    return null;
  }
}

export function parseCookieHeader(cookieHeader: string | undefined): Record<string, string> {
  const result: Record<string, string> = {};
  if (!cookieHeader) return result;
  const pairs = cookieHeader.split(';');
  for (const pair of pairs) {
    const eqIdx = pair.indexOf('=');
    if (eqIdx <= 0) continue;
    const key = pair.slice(0, eqIdx).trim();
    const val = pair.slice(eqIdx + 1).trim();
    if (!key) continue;
    try {
      result[key] = decodeURIComponent(val);
    } catch {
      result[key] = val;
    }
  }
  return result;
}

export function buildSessionCookieHeader(
  token: string,
  isSecureContext: boolean,
  clear = false
): string {
  const maxAge = clear ? 0 : SESSION_TTL_SECONDS;
  const value = clear ? '' : encodeURIComponent(token);
  if (isSecureContext) {
    return `${SESSION_COOKIE_NAME}=${value}; Path=/; Max-Age=${maxAge}; HttpOnly; Secure; SameSite=None; Partitioned`;
  }
  return `${SESSION_COOKIE_NAME}=${value}; Path=/; Max-Age=${maxAge}; HttpOnly; SameSite=Lax`;
}

export function isRequestHttps(req: {
  secure?: boolean;
  headers?: Record<string, string | string[] | undefined>;
}): boolean {
  if (req.secure) return true;
  const fwdProto = req.headers?.['x-forwarded-proto'];
  if (typeof fwdProto === 'string' && fwdProto.toLowerCase().includes('https')) {
    return true;
  }
  if (Array.isArray(fwdProto) && fwdProto.some((p) => p.toLowerCase().includes('https'))) {
    return true;
  }
  return process.env.NODE_ENV === 'production';
}
