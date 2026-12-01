import {
  normalizeAppsScriptUrl,
  parseAppsScriptResponse,
  type ParsedAppsScriptResponse,
} from '../src/utils/sheetLogic.ts';
import type { TabKey } from '../src/types/sheets.ts';

const VALID_TARGETS = new Set<TabKey>(['NTT', 'HARIAN', 'HIU', 'INFOCOM']);
const ALLOWED_REDIRECT_HOSTS = new Set([
  'script.google.com',
  'script.googleusercontent.com',
]);

const MAX_REDIRECTS = 5;
const MAX_RESPONSE_BYTES = 100_000;
const REQUEST_TIMEOUT_MS = 25_000;

export const AUTH_REQUIRED_MESSAGE =
  'Webhook Google Apps Script meminta login Google (redirect ke accounts.google.com) sehingga doPost tidak dijalankan. Buka Apps Script > Terapkan (Deploy) > Kelola deployment > Edit > setel "Jalankan sebagai (Execute as)" = Saya (Me) dan "Yang memiliki akses (Who has access)" = Siapa saja (Anyone), lalu salin URL /exec baru.';

/**
 * Validates that a user-supplied URL is strictly an HTTPS Google Apps Script Web App `/exec` URL.
 * Blocks non-HTTPS schemes, non-allowlisted hosts, credentials, and private/metadata addresses.
 */
export function validateAppsScriptWebhookUrl(rawUrl: string): {
  ok: true;
  url: string;
} | {
  ok: false;
  error: string;
} {
  const cleaned = normalizeAppsScriptUrl(rawUrl);
  if (!cleaned) {
    return {
      ok: false,
      error: 'URL Webhook kosong atau format URL tidak valid.',
    };
  }

  let parsed: URL;
  try {
    parsed = new URL(cleaned);
  } catch {
    return {
      ok: false,
      error: 'Format URL Webhook tidak valid.',
    };
  }

  if (parsed.protocol !== 'https:') {
    return {
      ok: false,
      error: 'URL Webhook wajib menggunakan protokol HTTPS.',
    };
  }

  if (parsed.username || parsed.password) {
    return {
      ok: false,
      error: 'URL Webhook tidak boleh mengandung kredensial.',
    };
  }

  if (parsed.hostname.toLowerCase() !== 'script.google.com') {
    return {
      ok: false,
      error:
        'Host URL Webhook tidak diizinkan. Hanya URL Google Apps Script (https://script.google.com/macros/s/.../exec) yang didukung.',
    };
  }

  if (!/^\/macros\/(?:u\/\d+\/)?s\/[A-Za-z0-9_-]+\/exec$/i.test(parsed.pathname)) {
    return {
      ok: false,
      error:
        'Path URL Google Apps Script tidak valid. Pastikan URL berbentuk https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec.',
    };
  }

  return { ok: true, url: parsed.toString() };
}

export function isAuthRedirectHost(hostname: string): boolean {
  const h = hostname.toLowerCase();
  return h === 'accounts.google.com' || h.endsWith('.accounts.google.com');
}

export function isAllowedRedirectHost(hostname: string): boolean {
  return ALLOWED_REDIRECT_HOSTS.has(hostname.toLowerCase());
}

async function readTextWithLimit(
  response: Response,
  maxBytes: number
): Promise<string> {
  const text = await response.text();
  if (text.length > maxBytes) {
    return text.slice(0, maxBytes);
  }
  return text;
}

export interface UpstreamFetchResult {
  httpStatus: number;
  ok: boolean;
  authRequired: boolean;
  finalUrl: string;
  responseText: string;
}

/**
 * Executes an HTTP request to Google Apps Script while manually validating every redirect hop
 * against the strict Google Apps Script host allowlist and detecting Google Sign-In redirects.
 */
export async function fetchAppsScriptWithValidatedRedirects(params: {
  url: string;
  method: 'GET' | 'POST';
  body?: string;
  fetchImpl?: typeof fetch;
}): Promise<UpstreamFetchResult> {
  const fetchFn = params.fetchImpl ?? fetch;
  let currentUrl = params.url;
  let currentMethod: 'GET' | 'POST' = params.method;
  let currentBody: string | undefined = params.body;

  for (let hop = 0; hop <= MAX_REDIRECTS; hop++) {
    const res = await fetchFn(currentUrl, {
      method: currentMethod,
      redirect: 'manual',
      headers:
        currentMethod === 'POST'
          ? {
              'Content-Type': 'text/plain;charset=utf-8',
              Accept: 'application/json, text/plain, */*',
            }
          : {
              Accept: 'application/json, text/plain, */*',
            },
      body: currentMethod === 'POST' ? currentBody : undefined,
      signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });

    if (res.status >= 300 && res.status < 400) {
      const location = res.headers.get('location');
      if (!location) {
        return {
          httpStatus: res.status,
          ok: false,
          authRequired: false,
          finalUrl: currentUrl,
          responseText: '',
        };
      }

      let nextUrl: URL;
      try {
        nextUrl = new URL(location, currentUrl);
      } catch {
        return {
          httpStatus: 502,
          ok: false,
          authRequired: false,
          finalUrl: currentUrl,
          responseText: 'Redirect URL dari Apps Script tidak valid.',
        };
      }

      if (isAuthRedirectHost(nextUrl.hostname)) {
        return {
          httpStatus: 401,
          ok: false,
          authRequired: true,
          finalUrl: nextUrl.toString(),
          responseText: AUTH_REQUIRED_MESSAGE,
        };
      }

      if (nextUrl.protocol !== 'https:' || !isAllowedRedirectHost(nextUrl.hostname)) {
        return {
          httpStatus: 502,
          ok: false,
          authRequired: false,
          finalUrl: nextUrl.toString(),
          responseText: `Redirect ke host tidak dikenal (${nextUrl.hostname}) diblokir.`,
        };
      }

      currentUrl = nextUrl.toString();
      // Per RFC 7231 & Apps Script Web App behavior, 301/302/303 after POST switches to GET on echo URL
      if (res.status === 301 || res.status === 302 || res.status === 303) {
        currentMethod = 'GET';
        currentBody = undefined;
      }
      continue;
    }

    const responseText = await readTextWithLimit(res, MAX_RESPONSE_BYTES);
    const looksLikeGoogleSignIn =
      /accounts\.google\.com\/v3\/signin|ServiceLogin|Sign in - Google Accounts/i.test(
        responseText
      );

    if (looksLikeGoogleSignIn) {
      return {
        httpStatus: 401,
        ok: false,
        authRequired: true,
        finalUrl: currentUrl,
        responseText: AUTH_REQUIRED_MESSAGE,
      };
    }

    return {
      httpStatus: res.status,
      ok: res.ok,
      authRequired: false,
      finalUrl: currentUrl,
      responseText,
    };
  }

  return {
    httpStatus: 502,
    ok: false,
    authRequired: false,
    finalUrl: currentUrl,
    responseText: 'Terlalu banyak redirect dari Google Apps Script.',
  };
}

export interface WebhookProxyResponse {
  ok: boolean;
  authRequired: boolean;
  httpStatus: number;
  url: string;
  sheet: string;
  inserted: number;
  startRow: number | null;
  skipped: number;
  datesProcessed: number | null;
  message: string;
  rawResponse: string;
}

export async function forwardWebhookPost(params: {
  rawUrl: string;
  target: string;
  tabName: string;
  rows: unknown[];
  fetchImpl?: typeof fetch;
}): Promise<WebhookProxyResponse> {
  const urlCheck = validateAppsScriptWebhookUrl(params.rawUrl);
  if (!urlCheck.ok) {
    return {
      ok: false,
      authRequired: false,
      httpStatus: 400,
      url: '',
      sheet: params.tabName || '',
      inserted: 0,
      startRow: null,
      skipped: 0,
      datesProcessed: null,
      message: urlCheck.error,
      rawResponse: '',
    };
  }

  if (!VALID_TARGETS.has(params.target as TabKey)) {
    return {
      ok: false,
      authRequired: false,
      httpStatus: 400,
      url: urlCheck.url,
      sheet: params.tabName || '',
      inserted: 0,
      startRow: null,
      skipped: 0,
      datesProcessed: null,
      message: `Parameter target tidak valid: ${String(params.target || '')}`,
      rawResponse: '',
    };
  }

  if (!Array.isArray(params.rows) || params.rows.length === 0) {
    return {
      ok: false,
      authRequired: false,
      httpStatus: 400,
      url: urlCheck.url,
      sheet: params.tabName || '',
      inserted: 0,
      startRow: null,
      skipped: 0,
      datesProcessed: null,
      message: 'Array rows kosong — pengiriman dibatalkan.',
      rawResponse: '',
    };
  }

  const requestBody = JSON.stringify({
    target: params.target,
    tabName: params.tabName,
    rows: params.rows,
  });

  const upstream = await fetchAppsScriptWithValidatedRedirects({
    url: urlCheck.url,
    method: 'POST',
    body: requestBody,
    fetchImpl: params.fetchImpl,
  });

  if (upstream.authRequired) {
    return {
      ok: false,
      authRequired: true,
      httpStatus: upstream.httpStatus,
      url: urlCheck.url,
      sheet: params.tabName,
      inserted: 0,
      startRow: null,
      skipped: 0,
      datesProcessed: null,
      message: AUTH_REQUIRED_MESSAGE,
      rawResponse: `Redirect ke Google Sign-In (${upstream.finalUrl.slice(0, 140)})`,
    };
  }

  const parsed: ParsedAppsScriptResponse = parseAppsScriptResponse({
    ok: upstream.ok,
    status: upstream.httpStatus,
    responseText: upstream.responseText,
    fallbackTabName: params.tabName,
    sentRowCount: params.rows.length,
  });

  let datesProcessed: number | null = null;
  try {
    const rawObj = JSON.parse(upstream.responseText) as Record<string, unknown>;
    if (typeof rawObj?.datesProcessed === 'number' && Number.isFinite(rawObj.datesProcessed)) {
      datesProcessed = rawObj.datesProcessed;
    }
  } catch {
    // ignore non-JSON
  }

  return {
    ok: parsed.ok,
    authRequired: false,
    httpStatus: upstream.httpStatus,
    url: urlCheck.url,
    sheet: parsed.sheet,
    inserted: parsed.inserted,
    startRow: parsed.startRow,
    skipped: parsed.skipped,
    datesProcessed,
    message: parsed.message,
    rawResponse: parsed.rawResponse,
  };
}

export interface WebhookTestResponse {
  ok: boolean;
  authRequired: boolean;
  httpStatus: number;
  url: string;
  message: string;
  rawResponse: string;
}

export async function testAppsScriptWebhook(params: {
  rawUrl: string;
  fetchImpl?: typeof fetch;
}): Promise<WebhookTestResponse> {
  const urlCheck = validateAppsScriptWebhookUrl(params.rawUrl);
  if (!urlCheck.ok) {
    return {
      ok: false,
      authRequired: false,
      httpStatus: 400,
      url: '',
      message: urlCheck.error,
      rawResponse: '',
    };
  }

  const upstream = await fetchAppsScriptWithValidatedRedirects({
    url: urlCheck.url,
    method: 'GET',
    fetchImpl: params.fetchImpl,
  });

  if (upstream.authRequired) {
    return {
      ok: false,
      authRequired: true,
      httpStatus: upstream.httpStatus,
      url: urlCheck.url,
      message: AUTH_REQUIRED_MESSAGE,
      rawResponse: `Redirect ke Google Sign-In (${upstream.finalUrl.slice(0, 140)})`,
    };
  }

  const trimmed = upstream.responseText.trim();
  try {
    const parsed = JSON.parse(trimmed) as Record<string, unknown>;
    const statusStr = String(parsed.status ?? '').toLowerCase();
    const isOnline =
      upstream.ok &&
      statusStr !== 'error' &&
      parsed.ok !== false &&
      parsed.success !== false;
    const msg =
      typeof parsed.message === 'string' && parsed.message.trim()
        ? parsed.message.trim()
        : isOnline
        ? 'Webhook Apps Script online dan dapat diakses tanpa login.'
        : `Webhook mengembalikan status: ${statusStr || 'error'}`;
    return {
      ok: isOnline,
      authRequired: false,
      httpStatus: upstream.httpStatus,
      url: urlCheck.url,
      message: msg,
      rawResponse: trimmed.slice(0, 400),
    };
  } catch {
    const isHtml = /^</.test(trimmed) || /<html|<!doctype/i.test(trimmed);
    return {
      ok: false,
      authRequired: false,
      httpStatus: upstream.httpStatus,
      url: urlCheck.url,
      message: isHtml
        ? `Webhook mengembalikan halaman HTML bukan JSON (HTTP ${upstream.httpStatus}). Pastikan Web App dideploy dengan akses "Siapa saja (Anyone)".`
        : `Respons tidak valid (HTTP ${upstream.httpStatus}): ${trimmed.slice(0, 160)}`,
      rawResponse: trimmed.slice(0, 400),
    };
  }
}
