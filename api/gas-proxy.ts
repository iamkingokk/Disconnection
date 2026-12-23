const ALLOWED_GAS_HOSTS = new Set([
  'script.google.com',
  'script.googleusercontent.com',
]);

function validateInitialGasUrl(rawUrl: string): URL | null {
  try {
    const parsed = new URL(rawUrl.trim());
    if (parsed.protocol !== 'https:') return null;
    if (parsed.hostname !== 'script.google.com') return null;
    if (
      !/^\/macros\/(s|u\/\d+\/s)\/[A-Za-z0-9_-]+\/(exec|dev)$/.test(
        parsed.pathname
      )
    ) {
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
      headers:
        currentMethod === 'POST'
          ? { 'Content-Type': 'text/plain;charset=utf-8' }
          : undefined,
      body: currentBody,
      redirect: 'manual',
      signal: AbortSignal.timeout(60000),
    });

    if (response.status >= 300 && response.status < 400) {
      const location = response.headers.get('location');
      if (!location) {
        return {
          status: 502,
          data: {
            ok: false,
            error: 'Apps Script redirect missing Location header.',
          },
        };
      }
      const nextUrl = validateRedirectGasUrl(location, currentUrl);
      if (!nextUrl) {
        return {
          status: 400,
          data: {
            ok: false,
            error: 'Blocked redirect outside Google Apps Script hosts.',
          },
        };
      }
      currentUrl = nextUrl;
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

  return {
    status: 502,
    data: { ok: false, error: 'Too many redirects from Google Apps Script.' },
  };
}

interface VercelLikeRequest {
  method?: string;
  body?: unknown;
}

interface VercelLikeResponse {
  setHeader: (name: string, value: string) => void;
  status: (code: number) => { json: (body: unknown) => void };
}

export default async function handler(
  req: VercelLikeRequest,
  res: VercelLikeResponse
) {
  res.setHeader(
    'Cache-Control',
    'no-store, no-cache, must-revalidate, proxy-revalidate'
  );
  res.setHeader('Pragma', 'no-cache');

  if (req.method !== 'POST') {
    res.status(405).json({ ok: false, error: 'Method Not Allowed' });
    return;
  }

  let parsedBody: Record<string, unknown> = {};
  if (typeof req.body === 'string') {
    try {
      parsedBody = JSON.parse(req.body) as Record<string, unknown>;
    } catch {
      res.status(400).json({ ok: false, error: 'Invalid JSON payload.' });
      return;
    }
  } else if (req.body && typeof req.body === 'object') {
    parsedBody = req.body as Record<string, unknown>;
  }

  const { url, method = 'POST', payload } = parsedBody;
  if (typeof url !== 'string') {
    res
      .status(400)
      .json({ ok: false, error: 'Missing Google Apps Script Web App URL.' });
    return;
  }

  const validUrl = validateInitialGasUrl(url);
  if (!validUrl) {
    res.status(400).json({
      ok: false,
      error:
        'Invalid URL. Only HTTPS Google Apps Script Web App URLs (https://script.google.com/macros/s/.../exec) are permitted.',
    });
    return;
  }

  const safeMethod = method === 'GET' ? 'GET' : 'POST';
  try {
    const result = await fetchGoogleAppsScript(validUrl, safeMethod, payload);
    const outStatus =
      result.status >= 200 && result.status < 600 ? result.status : 502;
    res.status(outStatus).json(result.data);
  } catch (err) {
    const message =
      err instanceof Error && err.name === 'TimeoutError'
        ? 'Google Apps Script request timed out after 60 seconds.'
        : 'Unable to reach Google Apps Script Web App endpoint.';
    res.status(502).json({ ok: false, error: message });
  }
}
