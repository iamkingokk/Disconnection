import {
  buildSessionCookieHeader,
  hashPassword,
  isRequestHttps,
  parseCookieHeader,
  SESSION_COOKIE_NAME,
  signSessionToken,
  verifyPassword,
  verifySessionToken,
} from './_authCore.js';

interface VercelLikeRequest {
  method?: string;
  body?: unknown;
  headers?: Record<string, string | string[] | undefined>;
}

interface VercelLikeResponse {
  setHeader: (name: string, value: string) => void;
  status: (code: number) => { json: (body: unknown) => void };
}

function getHeaderString(
  headers: Record<string, string | string[] | undefined> | undefined,
  name: string
): string | undefined {
  const raw = headers?.[name];
  if (typeof raw === 'string') return raw;
  if (Array.isArray(raw)) return raw[0];
  return undefined;
}

export default function handler(req: VercelLikeRequest, res: VercelLikeResponse) {
  res.setHeader(
    'Cache-Control',
    'no-store, no-cache, must-revalidate, proxy-revalidate'
  );
  res.setHeader('Pragma', 'no-cache');

  const isHttps = isRequestHttps({ headers: req.headers });

  if (req.method === 'GET') {
    const cookies = parseCookieHeader(getHeaderString(req.headers, 'cookie'));
    const session = verifySessionToken(cookies[SESSION_COOKIE_NAME]);
    if (!session) {
      res.status(200).json({ ok: true, authenticated: false, session: null });
      return;
    }
    res.status(200).json({
      ok: true,
      authenticated: true,
      session: {
        userId: session.userId,
        email: session.email,
        roleId: session.roleId,
        exp: session.exp,
      },
    });
    return;
  }

  if (req.method !== 'POST') {
    res.status(405).json({ ok: false, error: 'Method Not Allowed' });
    return;
  }

  let body: Record<string, unknown> = {};
  if (typeof req.body === 'string') {
    try {
      body = JSON.parse(req.body) as Record<string, unknown>;
    } catch {
      res.status(400).json({ ok: false, error: 'Invalid JSON payload.' });
      return;
    }
  } else if (req.body && typeof req.body === 'object') {
    body = req.body as Record<string, unknown>;
  }

  const action = String(body.action ?? '').trim();

  if (action === 'logout') {
    res.setHeader('Set-Cookie', buildSessionCookieHeader('', isHttps, true));
    res.status(200).json({ ok: true, authenticated: false });
    return;
  }

  if (action === 'hash-password') {
    const password = typeof body.password === 'string' ? body.password : '';
    if (password.length < 6) {
      res.status(400).json({
        ok: false,
        error: 'Password must be at least 6 characters long.',
      });
      return;
    }
    res.status(200).json({
      ok: true,
      passwordHash: hashPassword(password),
    });
    return;
  }

  const userObj =
    body.user && typeof body.user === 'object'
      ? (body.user as Record<string, unknown>)
      : null;

  if (!userObj || typeof userObj.id !== 'string' || typeof userObj.email !== 'string') {
    res.status(400).json({ ok: false, error: 'Valid user account payload is required.' });
    return;
  }

  const password = typeof body.password === 'string' ? body.password : '';
  const storedHash =
    typeof userObj.passwordHash === 'string' ? userObj.passwordHash : '';

  if (action === 'set-password') {
    if (storedHash) {
      res.status(409).json({
        ok: false,
        error: 'Password is already configured for this account. Please sign in normally.',
      });
      return;
    }
    if (password.length < 6) {
      res.status(400).json({
        ok: false,
        error: 'Please choose a password with at least 6 characters.',
      });
      return;
    }
    const newHash = hashPassword(password);
    const token = signSessionToken({
      id: String(userObj.id),
      email: String(userObj.email),
      roleId: String(userObj.roleId ?? ''),
    });
    if (!token) {
      res.status(503).json({
        ok: false,
        error: 'Server SESSION_SECRET is not configured. Add SESSION_SECRET in environment variables.',
      });
      return;
    }
    res.setHeader('Set-Cookie', buildSessionCookieHeader(token, isHttps, false));
    res.status(200).json({
      ok: true,
      authenticated: true,
      passwordHash: newHash,
      session: {
        userId: String(userObj.id),
        email: String(userObj.email),
        roleId: String(userObj.roleId ?? ''),
      },
    });
    return;
  }

  if (action === 'login') {
    if (!storedHash) {
      res.status(400).json({
        ok: false,
        error: 'No password has been set for this account yet. Create a password first.',
      });
      return;
    }
    if (!verifyPassword(password, storedHash)) {
      res.status(401).json({
        ok: false,
        error: 'Invalid email or password.',
      });
      return;
    }
    const token = signSessionToken({
      id: String(userObj.id),
      email: String(userObj.email),
      roleId: String(userObj.roleId ?? ''),
    });
    if (!token) {
      res.status(503).json({
        ok: false,
        error: 'Server SESSION_SECRET is not configured. Add SESSION_SECRET in environment variables.',
      });
      return;
    }
    res.setHeader('Set-Cookie', buildSessionCookieHeader(token, isHttps, false));
    res.status(200).json({
      ok: true,
      authenticated: true,
      session: {
        userId: String(userObj.id),
        email: String(userObj.email),
        roleId: String(userObj.roleId ?? ''),
      },
    });
    return;
  }

  res.status(400).json({ ok: false, error: 'Unsupported auth action.' });
}
