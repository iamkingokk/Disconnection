import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
import {
  buildSessionCookieHeader,
  hashPassword,
  isRequestHttps,
  parseCookieHeader,
  SESSION_COOKIE_NAME,
  signSessionToken,
  verifyPassword,
  verifySessionToken,
} from './api/_authCore.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const ALLOWED_GAS_HOSTS = new Set([
  'script.google.com',
  'script.googleusercontent.com',
]);

function validateInitialGasUrl(rawUrl: string): URL | null {
  try {
    const parsed = new URL(rawUrl.trim());
    if (parsed.protocol !== 'https:') return null;
    if (parsed.hostname !== 'script.google.com') return null;
    if (!/^\/macros\/(s|u\/\d+\/s)\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(parsed.pathname)) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

function validateRedirectGasUrl(rawUrl: string, base: URL): URL | null {
  try {
    const parsed = new URL(rawUrl, base);
    if (parsed.protocol !== 'https:') return null;
    if (!ALLOWED_GAS_HOSTS.has(parsed.hostname)) return null;
    return parsed;
  } catch {
    return null;
  }
}

async function fetchGoogleAppsScript(
  targetUrl: URL,
  method: 'GET' | 'POST',
  payload?: unknown
): Promise<{ status: number; data: unknown }> {
  let currentUrl = targetUrl;
  let currentMethod: 'GET' | 'POST' = method;
  let currentBody = method === 'POST' ? JSON.stringify(payload ?? {}) : undefined;

  for (let hop = 0; hop < 5; hop += 1) {
    const response = await fetch(currentUrl.toString(), {
      method: currentMethod,
      headers: currentMethod === 'POST' ? { 'Content-Type': 'text/plain;charset=utf-8' } : undefined,
      body: currentBody,
      redirect: 'manual',
      signal: AbortSignal.timeout(60000),
    });

    if (response.status >= 300 && response.status < 400) {
      const location = response.headers.get('location');
      if (!location) {
        return { status: 502, data: { ok: false, error: 'Apps Script redirect missing Location header.' } };
      }
      const nextUrl = validateRedirectGasUrl(location, currentUrl);
      if (!nextUrl) {
        return { status: 400, data: { ok: false, error: 'Blocked redirect outside Google Apps Script hosts.' } };
      }
      currentUrl = nextUrl;
      // Google Apps Script 302 redirects POST responses to a GET URL on script.googleusercontent.com
      if (response.status === 302 || response.status === 303) {
        currentMethod = 'GET';
        currentBody = undefined;
      }
      continue;
    }

    const rawText = await response.text();
    try {
      const json = JSON.parse(rawText);
      return { status: response.status, data: json };
    } catch {
      const lower = rawText.toLowerCase();
      const looksLikeAuthOrHtml =
        lower.includes('accounts.google.com') ||
        lower.includes('servicelogin') ||
        lower.includes('<!doctype html') ||
        lower.includes('<html');
      return {
        status: response.ok ? 502 : response.status,
        data: {
          ok: false,
          raw: rawText.slice(0, 600),
          error: looksLikeAuthOrHtml
            ? 'Google Apps Script returned an HTML login/error page instead of JSON. In Apps Script Deploy → Manage deployments, set "Who has access" to "Anyone" and deploy a new version.'
            : 'Google Apps Script returned a non-JSON response. Ensure deployment access is set to "Anyone".',
        },
      };
    }
  }

  return { status: 502, data: { ok: false, error: 'Too many redirects from Google Apps Script.' } };
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '15mb' }));
  app.use('/api', (_req, res, next) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    next();
  });

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, service: 'fiberflow-portal' });
  });

  app.get('/api/auth', (req, res) => {
    const cookies = parseCookieHeader(req.headers.cookie);
    const session = verifySessionToken(cookies[SESSION_COOKIE_NAME]);
    if (!session) {
      res.json({ ok: true, authenticated: false, session: null });
      return;
    }
    res.json({
      ok: true,
      authenticated: true,
      session: {
        userId: session.userId,
        email: session.email,
        roleId: session.roleId,
        exp: session.exp,
      },
    });
  });

  app.post('/api/auth', (req, res) => {
    const isHttps = isRequestHttps({
      secure: req.secure,
      headers: req.headers,
    });
    const body = (req.body ?? {}) as Record<string, unknown>;
    const action = String(body.action ?? '').trim();

    if (action === 'logout') {
      res.setHeader('Set-Cookie', buildSessionCookieHeader('', isHttps, true));
      res.json({ ok: true, authenticated: false });
      return;
    }

    if (action === 'hash-password') {
      const password = typeof body.password === 'string' ? body.password : '';
      if (password.length < 6) {
        res.status(400).json({ ok: false, error: 'Password must be at least 6 characters long.' });
        return;
      }
      res.json({ ok: true, passwordHash: hashPassword(password) });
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
    const storedHash = typeof userObj.passwordHash === 'string' ? userObj.passwordHash : '';

    if (action === 'set-password') {
      if (storedHash) {
        res.status(409).json({
          ok: false,
          error: 'Password is already configured for this account. Please sign in normally.',
        });
        return;
      }
      if (password.length < 6) {
        res.status(400).json({ ok: false, error: 'Please choose a password with at least 6 characters.' });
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
          error: 'Server SESSION_SECRET is not configured.',
        });
        return;
      }
      res.setHeader('Set-Cookie', buildSessionCookieHeader(token, isHttps, false));
      res.json({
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
        res.status(401).json({ ok: false, error: 'Invalid email or password.' });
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
          error: 'Server SESSION_SECRET is not configured.',
        });
        return;
      }
      res.setHeader('Set-Cookie', buildSessionCookieHeader(token, isHttps, false));
      res.json({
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
  });

  const getEnvGasUrl = (): URL | null => {
    const raw =
      process.env.APPS_SCRIPT_URL?.trim() ||
      process.env.VITE_APPS_SCRIPT_URL?.trim() ||
      '';
    if (!raw) return null;
    return validateInitialGasUrl(raw);
  };

  app.get('/api/gas-proxy', (_req, res) => {
    const envUrl = getEnvGasUrl();
    res.json({
      ok: true,
      configured: Boolean(envUrl),
      webAppUrl: envUrl ? envUrl.toString() : '',
    });
  });

  app.post('/api/gas-proxy', async (req, res) => {
    const { url, method = 'POST', payload } = req.body ?? {};
    const rawUrl = typeof url === 'string' ? url.trim() : '';
    const validUrl =
      !rawUrl || rawUrl === '__ENV__'
        ? getEnvGasUrl()
        : validateInitialGasUrl(rawUrl) ?? getEnvGasUrl();
    if (!validUrl) {
      res.status(400).json({
        ok: false,
        error:
          'Missing or invalid Google Apps Script Web App URL. Paste your https://script.google.com/macros/s/.../exec URL or set APPS_SCRIPT_URL in environment variables.',
      });
      return;
    }

    const safeMethod = method === 'GET' ? 'GET' : 'POST';
    try {
      const result = await fetchGoogleAppsScript(validUrl, safeMethod, payload);
      res.status(result.status >= 200 && result.status < 600 ? result.status : 502).json(result.data);
    } catch (err) {
      const message = err instanceof Error && err.name === 'TimeoutError'
        ? 'Google Apps Script request timed out after 60 seconds.'
        : 'Unable to reach Google Apps Script Web App endpoint.';
      res.status(502).json({ ok: false, error: message });
    }
  });

  const isProduction = process.env.NODE_ENV === 'production';
  if (!isProduction) {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  const PORT = Number(process.env.PORT) || 3000;
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`FiberFlow Portal running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
