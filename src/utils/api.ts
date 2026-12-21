import { revokeClientSessionToken } from './client-auth.ts';
import { ClientHttpError, handleClientApiRequest, handleClientDownload } from './client-api.ts';
import { isSupabaseConfigured } from './supabase-sync.ts';

let authToken: string | null = null;
let onUnauthorizedCallback: (() => void) | null = null;
let onConnectionIssueCallback: ((message: string | null) => void) | null = null;

type ApiExecutionMode = 'server' | 'client';
let detectedMode: ApiExecutionMode | null = null;
let detectPromise: Promise<ApiExecutionMode> | null = null;

export const SERVER_UNREACHABLE_ERROR =
  'تعذر الاتصال بالخادم حالياً. لم يتم التحويل تلقائياً إلى التخزين المحلي لحماية بياناتك. يرجى التحقق من الاتصال وإعادة المحاولة.';

export const SERVER_NON_JSON_404_ERROR =
  'الخادم أعاد استجابة غير متوقعة (404 غير بصيغة JSON). لم يتم التحويل تلقائياً إلى الوضع المحلي. يرجى التأكد من تشغيل بوابة الخادم وإعادة المحاولة.';

export function setAuthToken(token: string | null) {
  if (!token && authToken) {
    revokeClientSessionToken(authToken);
  }
  authToken = token;
}

export function setOnUnauthorized(cb: (() => void) | null) {
  onUnauthorizedCallback = cb;
}

export function setOnConnectionIssue(cb: ((message: string | null) => void) | null) {
  onConnectionIssueCallback = cb;
}

function notifyConnectionIssue(message: string | null) {
  if (onConnectionIssueCallback) {
    onConnectionIssueCallback(message);
  }
}

function isExplicitClientModeEnabled(): boolean {
  const flag = String(import.meta.env.VITE_LOCAL_CLIENT_MODE || '').trim().toLowerCase();
  return isSupabaseConfigured() || flag === 'true';
}

async function resolveExecutionMode(): Promise<ApiExecutionMode> {
  if (isExplicitClientModeEnabled()) {
    detectedMode = 'client';
    return 'client';
  }
  if (detectedMode) return detectedMode;
  if (detectPromise) return detectPromise;

  detectPromise = (async (): Promise<ApiExecutionMode> => {
    try {
      const res = await fetch('/api/health', { method: 'GET', cache: 'no-store' });
      const contentType = res.headers.get('content-type') || '';
      if (res.ok && contentType.includes('application/json')) {
        const data = (await res.json()) as { status?: string };
        if (data && data.status === 'ok') {
          detectedMode = 'server';
          notifyConnectionIssue(null);
          return 'server';
        }
      }
      const errMsg =
        res.status === 404 && !contentType.includes('application/json')
          ? SERVER_NON_JSON_404_ERROR
          : SERVER_UNREACHABLE_ERROR;
      notifyConnectionIssue(errMsg);
      throw new Error(errMsg);
    } catch (err) {
      detectPromise = null;
      const msg = err instanceof Error && (err.message === SERVER_NON_JSON_404_ERROR || err.message === SERVER_UNREACHABLE_ERROR)
        ? err.message
        : SERVER_UNREACHABLE_ERROR;
      notifyConnectionIssue(msg);
      throw new Error(msg);
    }
  })();

  return detectPromise;
}

const DEFAULT_REQUEST_TIMEOUT_MS = 75_000;
const CLIENT_SUPABASE_REQUEST_TIMEOUT_MS = 450_000;
const REQUEST_TIMEOUT_ERROR =
  'انتهت مهلة تحميل البيانات من الخادم/Supabase. يرجى التحقق من الاتصال بالإنترنت وإعادة المحاولة.';

function raceWithTimeout<T>(promise: Promise<T>, timeoutMs: number): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => {
      reject(new Error(REQUEST_TIMEOUT_ERROR));
    }, timeoutMs);
    promise.then(
      (val) => {
        clearTimeout(timer);
        resolve(val);
      },
      (err) => {
        clearTimeout(timer);
        reject(err);
      }
    );
  });
}

async function invokeClientApi<T>(url: string, options: RequestInit): Promise<T> {
  try {
    const timeoutMs = isSupabaseConfigured()
      ? CLIENT_SUPABASE_REQUEST_TIMEOUT_MS
      : DEFAULT_REQUEST_TIMEOUT_MS;
    return await raceWithTimeout(
      handleClientApiRequest<T>(url, options, authToken),
      timeoutMs
    );
  } catch (err) {
    if (err instanceof ClientHttpError && err.status === 401) {
      authToken = null;
      if (onUnauthorizedCallback) {
        onUnauthorizedCallback();
      }
    }
    throw err;
  }
}

export async function apiRequest<T>(url: string, options: RequestInit = {}): Promise<T> {
  const mode = await resolveExecutionMode();

  if (mode === 'client') {
    return invokeClientApi<T>(url, options);
  }

  const headers = new Headers(options.headers || {});
  if (authToken) {
    headers.set('Authorization', `Bearer ${authToken}`);
  }
  if (!(options.body instanceof FormData) && !headers.has('Content-Type') && options.body) {
    headers.set('Content-Type', 'application/json');
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), DEFAULT_REQUEST_TIMEOUT_MS);
  let res: Response;
  try {
    res = await fetch(url, {
      ...options,
      headers,
      signal: options.signal ?? controller.signal,
    });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      notifyConnectionIssue(REQUEST_TIMEOUT_ERROR);
      throw new Error(REQUEST_TIMEOUT_ERROR);
    }
    notifyConnectionIssue(SERVER_UNREACHABLE_ERROR);
    throw new Error(SERVER_UNREACHABLE_ERROR);
  } finally {
    clearTimeout(timer);
  }

  const contentType = res.headers.get('content-type') || '';
  if (res.status === 404 && !contentType.includes('application/json')) {
    notifyConnectionIssue(SERVER_NON_JSON_404_ERROR);
    throw new Error(SERVER_NON_JSON_404_ERROR);
  }

  notifyConnectionIssue(null);

  if (res.status === 401) {
    authToken = null;
    if (onUnauthorizedCallback) {
      onUnauthorizedCallback();
    }
  }

  if (contentType.includes('application/json')) {
    const data = await res.json();
    if (!res.ok) {
      throw new Error(data?.error || `خطأ في الطلب (${res.status})`);
    }
    return data as T;
  }

  const text = await res.text();
  if (!res.ok) {
    throw new Error(text || `خطأ في الطلب (${res.status})`);
  }

  try {
    return JSON.parse(text) as T;
  } catch {
    throw new Error('استجابة غير صالحة من الخادم (ليست بصيغة JSON)');
  }
}

export async function downloadProtectedFile(url: string, fallbackFilename: string): Promise<void> {
  const mode = await resolveExecutionMode();

  if (mode === 'client') {
    const { blob, filename } = await handleClientDownload(url, fallbackFilename, authToken);
    const objectUrl = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = objectUrl;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(objectUrl);
    return;
  }

  const headers = new Headers();
  if (authToken) {
    headers.set('Authorization', `Bearer ${authToken}`);
  }

  let res: Response;
  try {
    res = await fetch(url, { headers });
  } catch {
    notifyConnectionIssue(SERVER_UNREACHABLE_ERROR);
    throw new Error(SERVER_UNREACHABLE_ERROR);
  }

  const contentType = res.headers.get('content-type') || '';
  if (res.status === 404 && !contentType.includes('application/json')) {
    notifyConnectionIssue(SERVER_NON_JSON_404_ERROR);
    throw new Error(SERVER_NON_JSON_404_ERROR);
  }

  notifyConnectionIssue(null);

  if (!res.ok) {
    let msg = `تعذر تنزيل الملف (${res.status})`;
    try {
      const json = await res.json();
      if (json.error) msg = json.error;
    } catch {
      // ignore
    }
    throw new Error(msg);
  }
  const blob = await res.blob();
  const objectUrl = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = objectUrl;
  a.download = fallbackFilename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(objectUrl);
}
