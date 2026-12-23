import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';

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
  app.use(express.json({ limit: '15mb' }));
  app.use('/api', (_req, res, next) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    next();
  });

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, service: 'fiberflow-portal' });
  });

  app.post('/api/gas-proxy', async (req, res) => {
    const { url, method = 'POST', payload } = req.body ?? {};
    if (typeof url !== 'string') {
      res.status(400).json({ ok: false, error: 'Missing Google Apps Script Web App URL.' });
      return;
    }
    const validUrl = validateInitialGasUrl(url);
    if (!validUrl) {
      res.status(400).json({
        ok: false,
        error: 'Invalid URL. Only HTTPS Google Apps Script Web App URLs (https://script.google.com/macros/s/.../exec) are permitted.',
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
