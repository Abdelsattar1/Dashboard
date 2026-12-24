import { createClient, type SupabaseClient } from '@supabase/supabase-js';
import type Database from 'better-sqlite3';
import type {
  CommissionRulesConfig,
  ImportBatchHistoryItem,
  RepTargetMode,
  SupabaseDeltaSyncSummary,
  SupabaseSyncProgress,
  UserProfile,
  UserRole,
} from '../types/bi.ts';
import type { DepartmentManagerRule } from './dept-manager-rules.ts';
import { normalizeRoleClient } from './client-auth.ts';
import { canonicalCompareCode } from './normalize.ts';

let cachedSupabase: SupabaseClient | null = null;

export function getSupabaseConfig(): { url: string; anonKey: string } {
  const url = String(import.meta.env.VITE_SUPABASE_URL || '').trim();
  const anonKey = String(import.meta.env.VITE_SUPABASE_ANON_KEY || '').trim();
  return { url, anonKey };
}

export function isSupabaseConfigured(): boolean {
  const { url, anonKey } = getSupabaseConfig();
  return Boolean(url && anonKey && /^https?:\/\//i.test(url));
}

let testSupabaseOverride: SupabaseClient | null = null;

/** Test-only hook to inject an in-memory mock Supabase client during unit/runtime tests. */
export function __setSupabaseClientForTest(client: SupabaseClient | null): void {
  testSupabaseOverride = client;
}

export function getSupabaseClient(): SupabaseClient {
  if (testSupabaseOverride) return testSupabaseOverride;
  if (cachedSupabase) return cachedSupabase;
  const { url, anonKey } = getSupabaseConfig();
  if (!url || !anonKey) {
    throw new Error('متغيرات البيئة VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY غير مضبوطة.');
  }
  cachedSupabase = createClient(url, anonKey, {
    auth: {
      persistSession: true,
      autoRefreshToken: true,
      detectSessionInUrl: false,
    },
  });
  return cachedSupabase;
}

function formatSupabaseError(err: { code?: string; message?: string } | null | undefined, fallback: string): Error {
  if (!err) return new Error(fallback);
  if (err.code === '42P01' || err.code === 'PGRST205') {
    return new Error(
      'جداول Supabase غير منشأة أو تحتاج تحديث Schema (قم بتشغيل كود SQL المحدّث مع NOTIFY pgrst, \'reload schema\'; في Supabase SQL Editor).'
    );
  }
  const msg = String(err.message || '');
  if (err.code === '57014' || /canceling statement due to statement timeout|statement timeout/i.test(msg)) {
    return new Error(
      'تجاوز استعلام قاعدة البيانات مهلة التنفيذ في Supabase (statement timeout). يرجى تشغيل آخر نسخة من supabase/migrations/step3_supabase_auth_rls.sql في Supabase SQL Editor لتسريع سياسات RLS والفهارس ثم إعادة المحاولة.'
    );
  }
  if (
    err.code === '42703' ||
    err.code === 'PGRST204' ||
    err.code === '42P10' ||
    /composite_key|occurrence_index|content_hash|ON CONFLICT/i.test(msg)
  ) {
    return new Error(
      'تحتاج قاعدة بيانات Supabase إلى تشغيل كود SQL المحدّث (لتفعيل أعمدة Delta Sync: composite_key, occurrence_index, content_hash والفهرس الفريد uq_sales_records_identity).'
    );
  }
  return new Error(msg || fallback);
}

function isMissingTableError(err: { code?: string; message?: string } | null | undefined): boolean {
  if (!err) return false;
  return err.code === '42P01' || err.code === 'PGRST205';
}

function isRetryableSupabaseError(err: { code?: string; message?: string } | null | undefined): boolean {
  if (!err) return false;
  const code = String(err.code || '').trim();
  const msg = String(err.message || '').toLowerCase();
  if (code === '57014' || code === '57P01' || code === '08003' || code === '08006') {
    return true;
  }
  return (
    msg.includes('statement timeout') ||
    msg.includes('canceling statement') ||
    msg.includes('timeout') ||
    msg.includes('timed out') ||
    msg.includes('504') ||
    msg.includes('502') ||
    msg.includes('503') ||
    msg.includes('522') ||
    msg.includes('524') ||
    msg.includes('fetch failed') ||
    msg.includes('network') ||
    msg.includes('econnreset')
  );
}

function sleepMs(ms: number, signal?: AbortSignal, label = 'انتظار إعادة المحاولة'): Promise<void> {
  if (signal?.aborted) {
    return Promise.reject(createAbortError(label));
  }
  return new Promise((resolve, reject) => {
    const onAbort = () => {
      clearTimeout(timer);
      reject(createAbortError(label));
    };
    const timer = setTimeout(() => {
      if (signal) signal.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    if (signal) {
      signal.addEventListener('abort', onAbort, { once: true });
    }
  });
}

function createAbortError(label: string): Error {
  const err = new Error(`تم إلغاء الاتصال أثناء: ${label}`);
  err.name = 'AbortError';
  return err;
}

function isAbortLikeError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { name?: string; message?: string };
  return e.name === 'AbortError' || String(e.message || '').includes('تم إلغاء الاتصال');
}

function createLinkedAbortController(parentSignal?: AbortSignal): {
  controller: AbortController;
  cleanup: () => void;
} {
  const controller = new AbortController();
  if (!parentSignal) {
    return { controller, cleanup: () => {} };
  }
  if (parentSignal.aborted) {
    controller.abort();
    return { controller, cleanup: () => {} };
  }
  const onAbort = () => controller.abort();
  parentSignal.addEventListener('abort', onAbort, { once: true });
  return {
    controller,
    cleanup: () => parentSignal.removeEventListener('abort', onAbort),
  };
}

function attachAbortSignal<T>(query: T, signal?: AbortSignal): T {
  if (
    signal &&
    query &&
    typeof query === 'object' &&
    'abortSignal' in query &&
    typeof (query as { abortSignal?: unknown }).abortSignal === 'function'
  ) {
    return (query as unknown as { abortSignal: (sig: AbortSignal) => T }).abortSignal(signal);
  }
  return query;
}

export function withTimeout<T>(
  promise: Promise<T>,
  timeoutMs: number,
  label: string,
  signal?: AbortSignal,
  onTimeoutOrAbort?: () => void
): Promise<T> {
  if (signal?.aborted) {
    onTimeoutOrAbort?.();
    return Promise.reject(createAbortError(label));
  }
  return new Promise<T>((resolve, reject) => {
    let settled = false;
    const finish = (fn: () => void) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (signal) signal.removeEventListener('abort', onAbort);
      fn();
    };
    const onAbort = () => {
      onTimeoutOrAbort?.();
      finish(() => reject(createAbortError(label)));
    };
    const timer = setTimeout(() => {
      onTimeoutOrAbort?.();
      const secs = Math.max(1, Math.round(timeoutMs / 1000));
      finish(() =>
        reject(new Error(`انتهت مهلة الاتصال (${secs} ثانية) أثناء: ${label}. تحقق من الاتصال أو سياسات RLS في Supabase.`))
      );
    }, timeoutMs);
    if (signal) {
      signal.addEventListener('abort', onAbort, { once: true });
    }
    promise.then(
      (val) => finish(() => resolve(val)),
      (err) => finish(() => reject(err))
    );
  });
}

export async function executeWithTimeoutRetry<T>(
  operation: (attemptSignal: AbortSignal) => Promise<{ data?: T; error: { code?: string; message?: string } | null }>,
  opts: {
    maxRetries?: number;
    allowRetry?: boolean;
    baseDelayMs?: number;
    timeoutMs?: number;
    label?: string;
    signal?: AbortSignal;
    onRetry?: (attempt: number, err: { code?: string; message?: string }) => void;
  } = {}
): Promise<T> {
  const maxRetries = opts.allowRetry === false ? 0 : (opts.maxRetries ?? 2);
  const baseDelayMs = opts.baseDelayMs ?? 600;
  const timeoutMs = opts.timeoutMs ?? 15_000;
  const label = opts.label ?? 'استعلام Supabase';
  const signal = opts.signal;
  let lastErr: { code?: string; message?: string } | null = null;
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    if (signal?.aborted) {
      throw createAbortError(label);
    }
    const { controller: attemptController, cleanup } = createLinkedAbortController(signal);
    try {
      const res = await withTimeout(
        operation(attemptController.signal),
        timeoutMs,
        label,
        attemptController.signal,
        () => attemptController.abort()
      );
      if (!res.error) {
        return res.data as T;
      }
      lastErr = res.error;
      if (!isRetryableSupabaseError(res.error) || attempt >= maxRetries || signal?.aborted) {
        throw formatSupabaseError(res.error, `تعذر تنفيذ العملية في Supabase (${label})`);
      }
      const nextAttempt = attempt + 1;
      opts.onRetry?.(nextAttempt, res.error);
      await sleepMs(baseDelayMs * Math.pow(2, attempt) + Math.floor(Math.random() * 200), signal, label);
    } catch (err) {
      attemptController.abort();
      if (isAbortLikeError(err) && signal?.aborted) {
        throw createAbortError(label);
      }
      if (isAbortLikeError(err) && !signal?.aborted && attempt >= maxRetries) {
        throw createAbortError(label);
      }
      const errObj =
        err && typeof err === 'object'
          ? (err as { code?: string; message?: string })
          : { message: String(err) };
      if (!isRetryableSupabaseError(errObj) || attempt >= maxRetries || signal?.aborted) {
        if (err instanceof Error) throw err;
        throw formatSupabaseError(errObj, `تعذر تنفيذ العملية في Supabase (${label})`);
      }
      lastErr = errObj;
      const nextAttempt = attempt + 1;
      opts.onRetry?.(nextAttempt, errObj);
      await sleepMs(baseDelayMs * Math.pow(2, attempt) + Math.floor(Math.random() * 200), signal, label);
    } finally {
      cleanup();
    }
  }
  throw formatSupabaseError(lastErr, `تعذر تنفيذ العملية في Supabase بعد عدة محاولات (${label})`);
}

type SyncProgressListener = (progress: SupabaseSyncProgress) => void;
const syncProgressListeners = new Set<SyncProgressListener>();

export function subscribeSupabaseSyncProgress(listener: SyncProgressListener): () => void {
  syncProgressListeners.add(listener);
  return () => {
    syncProgressListeners.delete(listener);
  };
}

let lastSupabaseSyncStage = '';
let lastSupabaseSyncProgressAt = 0;

export function getLastSupabaseSyncStage(): string {
  return lastSupabaseSyncStage;
}

export function getLastSupabaseSyncProgressAt(): number {
  return lastSupabaseSyncProgressAt;
}

function setSyncStage(stage: string, message?: string, percent = 0): void {
  lastSupabaseSyncStage = stage;
  lastSupabaseSyncProgressAt = Date.now();
  if (message) {
    emitSyncProgress({
      phase: 'rehydrating',
      message,
      percent,
    });
  }
}

function emitSyncProgress(progress: SupabaseSyncProgress, localListener?: SyncProgressListener): void {
  localListener?.(progress);
  for (const listener of syncProgressListeners) {
    try {
      listener(progress);
    } catch {
      // Ignore UI listener errors
    }
  }
}

export interface SalesDeltaIncomingRow {
  composite_key: string;
  occurrence_index: number;
  content_hash: string;
  [key: string]: unknown;
}

export interface SalesDeltaRemoteRow {
  id: number;
  composite_key: string | null;
  occurrence_index: number | null;
  content_hash: string | null;
}

export interface SalesDeltaPlan<T extends SalesDeltaIncomingRow> {
  toUpsert: T[];
  newCount: number;
  modifiedCount: number;
  unchangedCount: number;
  staleIds: number[];
}

export function computeSalesDeltaPlan<T extends SalesDeltaIncomingRow>(
  incomingRows: T[],
  existingRemoteRows: SalesDeltaRemoteRow[]
): SalesDeltaPlan<T> {
  const dedupedIncoming = new Map<string, T>();
  for (const row of incomingRows) {
    const ck = String(row.composite_key || '').trim();
    const occ = Number(row.occurrence_index || 1);
    if (!ck) continue;
    dedupedIncoming.set(`${ck}\u0000${occ}`, row);
  }

  const existingByKey = new Map<string, { id: number; content_hash: string }>();
  const staleIds: number[] = [];

  for (const rem of existingRemoteRows) {
    const ck = String(rem.composite_key || '').trim();
    const occ = Number(rem.occurrence_index || 1);
    if (!ck || ck.startsWith('LEGACY::')) {
      staleIds.push(Number(rem.id));
      continue;
    }
    const key = `${ck}\u0000${occ}`;
    if (existingByKey.has(key)) {
      staleIds.push(Number(rem.id));
      continue;
    }
    existingByKey.set(key, {
      id: Number(rem.id),
      content_hash: String(rem.content_hash || ''),
    });
  }

  const toUpsert: T[] = [];
  let newCount = 0;
  let modifiedCount = 0;
  let unchangedCount = 0;

  for (const [key, inc] of dedupedIncoming.entries()) {
    const existing = existingByKey.get(key);
    if (!existing) {
      newCount++;
      toUpsert.push(inc);
    } else {
      existingByKey.delete(key);
      if (existing.content_hash !== String(inc.content_hash || '')) {
        modifiedCount++;
        toUpsert.push(inc);
      } else {
        unchangedCount++;
      }
    }
  }

  for (const leftover of existingByKey.values()) {
    staleIds.push(leftover.id);
  }

  return {
    toUpsert,
    newCount,
    modifiedCount,
    unchangedCount,
    staleIds,
  };
}

export interface SupabaseAppUserRow {
  id: number;
  username: string;
  full_name: string;
  email: string | null;
  role: string;
  allowed_sectors: string[] | string;
  must_change_password: boolean;
  is_active: boolean;
  created_at: string;
}

const DISABLED_BROWSER_USER_AUTH_MSG =
  'تم تعطيل الوصول المباشر لجدول المستخدمين وكلمات المرور من المتصفح لأسباب أمنية. يرجى استخدام بوابة الخادم (Server API) أو Supabase Auth مع Edge Functions.';

function createDisabledUserAccessError(): Error {
  return new Error(DISABLED_BROWSER_USER_AUTH_MSG);
}

export function mapSupabaseUser(row: SupabaseAppUserRow): UserProfile {
  let allowedSectors: string[] = [];
  if (Array.isArray(row.allowed_sectors)) {
    allowedSectors = row.allowed_sectors.map((s) => String(s));
  } else if (typeof row.allowed_sectors === 'string') {
    try {
      const parsed = JSON.parse(row.allowed_sectors);
      if (Array.isArray(parsed)) allowedSectors = parsed.map((s) => String(s));
    } catch {
      allowedSectors = [];
    }
  }
  return {
    id: Number(row.id),
    username: row.username,
    fullName: row.full_name,
    email: row.email ?? null,
    role: normalizeRoleClient(row.role),
    allowedSectors,
    isActive: Boolean(row.is_active),
    mustChangePassword: Boolean(row.must_change_password),
    createdAt: row.created_at,
  };
}

function isPermissionDeniedError(err: { code?: string; message?: string } | null | undefined): boolean {
  if (!err) return false;
  const code = String(err.code || '').trim();
  const msg = String(err.message || '').toLowerCase();
  return code === '42501' || msg.includes('permission denied') || msg.includes('row-level security');
}

export interface SupabaseProfileRpcRow {
  app_user_id: number;
  auth_uid: string;
  username: string;
  full_name: string;
  email: string | null;
  role: string;
  allowed_sectors: string[] | string;
  is_active: boolean;
  created_at: string;
}

function mapAuthProfileRow(row: SupabaseProfileRpcRow): UserProfile {
  let allowedSectors: string[] = [];
  if (Array.isArray(row.allowed_sectors)) {
    allowedSectors = row.allowed_sectors.map((s) => String(s)).filter(Boolean);
  } else if (typeof row.allowed_sectors === 'string') {
    try {
      const parsed = JSON.parse(row.allowed_sectors);
      if (Array.isArray(parsed)) allowedSectors = parsed.map((s) => String(s)).filter(Boolean);
    } catch {
      allowedSectors = [];
    }
  }
  return {
    id: Number(row.app_user_id),
    authUid: row.auth_uid,
    username: row.username || (row.email ? row.email.split('@')[0] : 'user'),
    fullName: row.full_name || row.username || 'مستخدم',
    email: row.email ?? null,
    role: normalizeRoleClient(row.role),
    allowedSectors,
    isActive: Boolean(row.is_active),
    mustChangePassword: false,
    createdAt: row.created_at || new Date().toISOString(),
  };
}

export async function supabaseFetchMyProfile(): Promise<UserProfile> {
  const sb = getSupabaseClient();
  let rpcErr: { code?: string; message?: string } | null = null;
  try {
    const rpcRes = await withTimeout(
      Promise.resolve(sb.rpc('get_my_profile')),
      12_000,
      'قراءة ملف الصلاحيات (get_my_profile)'
    );
    if (!rpcRes.error && Array.isArray(rpcRes.data) && rpcRes.data.length > 0) {
      return mapAuthProfileRow(rpcRes.data[0] as SupabaseProfileRpcRow);
    }
    rpcErr = rpcRes.error;
  } catch (err) {
    // Allow direct table fallback if RPC stalled or was not yet reloaded
    rpcErr = { message: err instanceof Error ? err.message : String(err) };
  }

  if (
    rpcErr &&
    !isMissingTableError(rpcErr) &&
    rpcErr.code !== 'PGRST202' &&
    !String(rpcErr.message || '').includes('انتهت مهلة الاتصال')
  ) {
    throw formatSupabaseError(rpcErr, 'تعذر قراءة صلاحيات المستخدم من Supabase');
  }

  const { data: userData, error: userErr } = await withTimeout(
    sb.auth.getUser(),
    10_000,
    'التحقق من مستخدم الجلسة (auth.getUser)'
  );
  if (userErr || !userData.user) {
    throw new Error('لا توجد جلسة مصادقة نشطة في Supabase Auth.');
  }
  const { data: profileRow, error: profileErr } = await withTimeout(
    Promise.resolve(
      sb
        .from('user_profiles')
        .select('app_user_id, auth_uid, username, full_name, email, role, allowed_sectors, is_active, created_at')
        .eq('auth_uid', userData.user.id)
        .maybeSingle()
    ),
    12_000,
    'قراءة جدول user_profiles'
  );

  if (profileErr) {
    throw formatSupabaseError(
      profileErr,
      'تعذر قراءة ملف الصلاحيات. تأكد من تشغيل سكربت step3_supabase_auth_rls.sql في Supabase SQL Editor.'
    );
  }
  if (!profileRow) {
    throw new Error(
      'حسابك مسجّل في Supabase Auth لكن لا يوجد له ملف صلاحيات في user_profiles بعد. شغّل step3_supabase_auth_rls.sql.'
    );
  }
  return mapAuthProfileRow(profileRow as SupabaseProfileRpcRow);
}

export async function supabaseSignInWithPassword(
  email: string,
  password: string
): Promise<{ accessToken: string; user: UserProfile }> {
  const sb = getSupabaseClient();
  const cleanEmail = email.trim().toLowerCase();
  if (!cleanEmail || !password) {
    throw new Error('يرجى إدخال البريد الإلكتروني وكلمة المرور');
  }
  const { data, error } = await withTimeout(
    sb.auth.signInWithPassword({
      email: cleanEmail,
      password,
    }),
    15_000,
    'تسجيل الدخول عبر Supabase Auth'
  );
  if (error || !data.session?.access_token) {
    const rawMsg = String(error?.message || '').toLowerCase();
    if (rawMsg.includes('invalid login credentials')) {
      throw new Error('بيانات الدخول غير صحيحة. تأكد من البريد الإلكتروني وكلمة المرور.');
    }
    if (rawMsg.includes('email not confirmed')) {
      throw new Error('يرجى تأكيد البريد الإلكتروني أولاً من لوحة تحكم Supabase Auth.');
    }
    throw new Error(error?.message || 'تعذر تسجيل الدخول عبر Supabase Auth');
  }

  const profile = await supabaseFetchMyProfile();
  if (!profile.isActive) {
    await withTimeout(sb.auth.signOut(), 5_000, 'تسجيل الخروج').catch(() => {});
    throw new Error('تم إيقاف هذا الحساب. يرجى التواصل مع مدير النظام.');
  }
  return {
    accessToken: data.session.access_token,
    user: profile,
  };
}

export async function supabaseGetCurrentSession(): Promise<{ accessToken: string; user: UserProfile } | null> {
  if (!isSupabaseConfigured()) return null;
  const sb = getSupabaseClient();
  let sessionData: Awaited<ReturnType<typeof sb.auth.getSession>>;
  try {
    sessionData = await withTimeout(sb.auth.getSession(), 10_000, 'التحقق من الجلسة الحالية');
  } catch {
    return null;
  }
  const { data, error } = sessionData;
  if (error || !data.session?.access_token) return null;
  try {
    const profile = await supabaseFetchMyProfile();
    if (!profile.isActive) {
      await withTimeout(sb.auth.signOut(), 5_000, 'تسجيل الخروج').catch(() => {});
      return null;
    }
    return {
      accessToken: data.session.access_token,
      user: profile,
    };
  } catch {
    return null;
  }
}

export async function supabaseSignOut(): Promise<void> {
  if (!isSupabaseConfigured()) return;
  const sb = getSupabaseClient();
  await sb.auth.signOut();
}

export async function supabaseChangeOwnPassword(newPassword: string, currentPassword: string): Promise<void> {
  const makeBadRequest = (msg: string) => {
    const err = new Error(msg) as Error & { status?: number };
    err.status = 400;
    return err;
  };
  if (!currentPassword) {
    throw makeBadRequest('كلمة المرور الحالية غير صحيحة');
  }
  const sb = getSupabaseClient();
  const { data: userData, error: userErr } = await sb.auth.getUser();
  const email = String(userData?.user?.email || '').trim().toLowerCase();
  if (userErr || !email) {
    const err = new Error('تعذر التحقق من الجلسة الحالية.') as Error & { status?: number };
    err.status = 401;
    throw err;
  }
  const { url, anonKey } = getSupabaseConfig();
  if (!url || !anonKey) {
    throw new Error('متغيرات البيئة VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY غير مضبوطة.');
  }
  const tempClient = createClient(url, anonKey, {
    auth: {
      persistSession: false,
      autoRefreshToken: false,
      detectSessionInUrl: false,
      storageKey: 'sb-password-verify-temp',
    },
  });
  const { error: verifyErr } = await tempClient.auth.signInWithPassword({
    email,
    password: currentPassword,
  });
  if (verifyErr) {
    throw makeBadRequest('كلمة المرور الحالية غير صحيحة');
  }
  const { error } = await sb.auth.updateUser({ password: newPassword });
  if (error) throw formatSupabaseError(error, 'تعذر تحديث كلمة المرور في Supabase Auth');
}

export async function supabaseAdminListProfiles(): Promise<UserProfile[]> {
  const sb = getSupabaseClient();
  const { data, error } = await sb.rpc('admin_list_user_profiles');
  if (error) throw formatSupabaseError(error, 'تعذر تحميل ملفات المستخدمين');
  return ((data || []) as SupabaseProfileRpcRow[]).map(mapAuthProfileRow);
}

export async function supabaseAdminUpdateProfile(
  authUid: string,
  patch: {
    fullName?: string;
    role?: UserRole;
    allowedSectors?: string[];
    isActive?: boolean;
  }
): Promise<UserProfile> {
  const sb = getSupabaseClient();
  const { data, error } = await sb.rpc('admin_update_user_profile', {
    p_auth_uid: authUid,
    p_full_name: patch.fullName ?? null,
    p_role: patch.role ?? null,
    p_allowed_sectors: patch.allowedSectors ?? null,
    p_is_active: typeof patch.isActive === 'boolean' ? patch.isActive : null,
  });
  if (error) throw formatSupabaseError(error, 'تعذر تحديث صلاحيات المستخدم');
  if (!Array.isArray(data) || data.length === 0) {
    throw new Error('لم يتم العثور على ملف المستخدم المحدّث');
  }
  return mapAuthProfileRow(data[0] as SupabaseProfileRpcRow);
}

export async function supabaseListAvailableSectors(): Promise<string[]> {
  if (!isSupabaseConfigured()) return [];
  const sb = getSupabaseClient();
  try {
    const { data, error } = await withTimeout(
      Promise.resolve(sb.rpc('list_available_sectors')),
      10_000,
      'جلب قائمة القطاعات المتاحة (list_available_sectors)'
    );
    if (!error && Array.isArray(data)) {
      const names = data
        .map((row: { sector_name?: string | null }) => String(row?.sector_name || '').trim())
        .filter(Boolean);
      return Array.from(new Set(names));
    }
  } catch {
    // Fall back to direct RLS-scoped query below
  }

  // Fallback for environments before step3 RPC reload: read active batch sectors directly via RLS
  const activeBatchRes = await withTimeout(
    Promise.resolve(
      sb
        .from('import_batches')
        .select('id')
        .eq('status', 'active')
        .order('id', { ascending: false })
        .limit(1)
    ),
    10_000,
    'قراءة الدفعة النشطة لجلب القطاعات'
  );
  if (activeBatchRes.error) {
    if (isPermissionDeniedError(activeBatchRes.error) || isMissingTableError(activeBatchRes.error)) return [];
    throw formatSupabaseError(activeBatchRes.error, 'تعذر تحميل قائمة القطاعات المتاحة');
  }
  const activeBatchId = Array.isArray(activeBatchRes.data) && activeBatchRes.data[0]
    ? Number((activeBatchRes.data[0] as { id: number }).id)
    : null;

  let query = sb.from('sectors').select('sector_name');
  if (activeBatchId !== null) query = query.eq('batch_id', activeBatchId);
  const secRes = await withTimeout(Promise.resolve(query), 10_000, 'قراءة جدول sectors');
  if (secRes.error) {
    if (isPermissionDeniedError(secRes.error) || isMissingTableError(secRes.error)) return [];
    throw formatSupabaseError(secRes.error, 'تعذر تحميل قائمة القطاعات المتاحة');
  }
  const names = ((secRes.data || []) as Array<{ sector_name?: string | null }>)
    .map((r) => String(r.sector_name || '').trim())
    .filter(Boolean);
  return Array.from(new Set(names)).sort((a, b) => a.localeCompare(b, 'ar'));
}

export async function supabaseTestConnection(): Promise<{ ok: boolean; userCount: number; message: string }> {
  if (!isSupabaseConfigured()) {
    return {
      ok: false,
      userCount: 0,
      message: 'متغيرات VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY غير مضبوطة في بيئة النشر.',
    };
  }
  const sb = getSupabaseClient();
  const { count, error } = await sb.from('import_batches').select('id', { count: 'exact', head: true });
  if (error) {
    return {
      ok: false,
      userCount: 0,
      message: formatSupabaseError(error, 'تعذر الاتصال بـ Supabase').message,
    };
  }
  return {
    ok: true,
    userCount: 0,
    message: `تم الاتصال بنجاح بـ Supabase السحابية (${count ?? 0} دفعة بيانات مسجلة).`,
  };
}

export async function supabaseCheckNeedsSetup(): Promise<{ needsSetup: boolean }> {
  throw createDisabledUserAccessError();
}

export async function supabaseFindUserByUsername(_username: string): Promise<SupabaseAppUserRow | null> {
  throw createDisabledUserAccessError();
}

export async function supabaseFindUserById(_id: number): Promise<SupabaseAppUserRow | null> {
  throw createDisabledUserAccessError();
}

export async function supabaseListUsers(): Promise<UserProfile[]> {
  throw createDisabledUserAccessError();
}

export async function supabaseCreateUser(_input: {
  username: string;
  fullName: string;
  email: string | null;
  role: UserRole;
  allowedSectors: string[];
  mustChangePassword: boolean;
}): Promise<UserProfile> {
  throw createDisabledUserAccessError();
}

export async function supabaseUpdateUser(
  _id: number,
  _patch: {
    full_name?: string;
    email?: string | null;
    role?: UserRole;
    allowed_sectors?: string[];
    is_active?: boolean;
    must_change_password?: boolean;
  }
): Promise<UserProfile> {
  throw createDisabledUserAccessError();
}

export async function supabaseDeleteUser(_id: number): Promise<void> {
  throw createDisabledUserAccessError();
}

export async function fetchAllPaged<T extends { id: number }>(
  table: string,
  batchId?: number,
  opts?: { timeoutMs?: number; maxRetries?: number; signal?: AbortSignal; pageSize?: number }
): Promise<T[]> {
  const sb = getSupabaseClient();
  const pageSize = Math.max(1, opts?.pageSize ?? 1000);
  let lastId: number | null = null;
  const out: T[] = [];
  const seenIds = new Set<number>();
  const timeoutMs = opts?.timeoutMs ?? 20_000;
  const maxRetries = opts?.maxRetries ?? 1;
  const signal = opts?.signal;
  let pageNo = 1;
  while (true) {
    if (signal?.aborted) throw createAbortError(`مزامنة جدول ${table}`);
    setSyncStage(pageNo === 1 ? table : `${table} (صفحة ${pageNo})`);
    const chunk = await executeWithTimeoutRetry(
      async (attemptSignal) => {
        let query = sb
          .from(table)
          .select('*')
          .order('id', { ascending: true })
          .limit(pageSize);
        if (lastId !== null) {
          query = query.gt('id', lastId);
        }
        if (typeof batchId === 'number') {
          query = query.eq('batch_id', batchId);
        }
        const { data, error } = await attachAbortSignal(query, attemptSignal);
        return { data: (data || []) as T[], error };
      },
      { timeoutMs, maxRetries, signal, label: `مزامنة جدول ${table} (صفحة ${pageNo})` }
    );
    for (const row of chunk) {
      const rowId = Number(row.id);
      if (!seenIds.has(rowId)) {
        seenIds.add(rowId);
        out.push(row);
      }
    }
    if (chunk.length < pageSize) break;
    const nextLastId = Number(chunk[chunk.length - 1].id);
    if (!Number.isFinite(nextLastId) || (lastId !== null && nextLastId <= lastId)) {
      break;
    }
    lastId = nextLastId;
    pageNo++;
  }
  return out;
}

/**
 * Fetches rows scoped to `batchId`.
 * Fails closed against accidental batch mixing (`allowUnfilteredFallback` defaults to `false`).
 * Callers syncing globally-unique master tables under Delta Sync may opt in explicitly with `allowUnfilteredFallback: true`.
 */
export async function fetchBatchScopedOrFallback<T extends { id: number; batch_id: number }>(
  table: string,
  batchId: number,
  opts?: { timeoutMs?: number; maxRetries?: number; signal?: AbortSignal; allowUnfilteredFallback?: boolean; pageSize?: number }
): Promise<T[]> {
  const scoped = await fetchAllPaged<T>(table, batchId, opts);
  if (scoped.length > 0 || opts?.allowUnfilteredFallback !== true) {
    return scoped;
  }
  return fetchAllPaged<T>(table, undefined, opts);
}

const SALES_RECORDS_SYNC_COLUMNS = [
  'id',
  'batch_id',
  'source_type',
  'doc_number',
  'billing_date',
  'payer_code',
  'payer_name',
  'sold_to_code',
  'sold_to_name',
  'item_code',
  'item_name',
  'rep_code',
  'quantity',
  'sales_value',
  'net_sales_value',
  'tax_value',
  'resolved_sector',
  'resolved_department',
  'resolved_chain_name',
  'resolved_branch_code',
  'resolved_branch_name',
  'resolved_rep_code',
  'resolved_rep_name',
  'resolved_item_name',
  'is_return',
  'composite_key',
  'occurrence_index',
  'content_hash',
].join(',');

function isStatementTimeoutError(err: { code?: string; message?: string } | null | undefined): boolean {
  if (!err) return false;
  const code = String(err.code || '').trim();
  const msg = String(err.message || '').toLowerCase();
  return (
    code === '57014' ||
    msg.includes('statement timeout') ||
    msg.includes('canceling statement')
  );
}

function isMissingColumnError(err: { code?: string; message?: string } | null | undefined): boolean {
  if (!err) return false;
  const code = String(err.code || '').trim();
  return code === '42703' || code === 'PGRST204';
}

export function buildDisjointKeysetRanges(
  minId: number,
  maxId: number,
  workerCount = 3
): Array<{ startExclusive: number; endInclusive: number | null }> {
  if (!Number.isFinite(minId) || !Number.isFinite(maxId) || maxId < minId || workerCount <= 1) {
    return [{ startExclusive: minId - 1, endInclusive: null }];
  }
  const span = maxId - minId + 1;
  const count = Math.min(workerCount, span);
  const ranges: Array<{ startExclusive: number; endInclusive: number | null }> = [];
  for (let i = 0; i < count; i++) {
    const startExclusive =
      i === 0 ? minId - 1 : minId + Math.floor((i * span) / count) - 1;
    // Open-ended upper bound on the final worker captures concurrent inserts with id > maxId.
    const endInclusive =
      i === count - 1 ? null : minId + Math.floor(((i + 1) * span) / count) - 1;
    ranges.push({ startExclusive, endInclusive });
  }
  return ranges;
}

export function mergeUniqueRowsById<T extends { id: number }>(parts: T[][]): T[] {
  const byId = new Map<number, T>();
  for (const part of parts) {
    for (const row of part) {
      byId.set(Number(row.id), row);
    }
  }
  return Array.from(byId.values()).sort((a, b) => Number(a.id) - Number(b.id));
}

export async function fetchSalesRecordsFast<T extends { id: number }>(
  opts?: {
    timeoutMs?: number;
    maxRetries?: number;
    signal?: AbortSignal;
    expectedCount?: number;
    pageSizeSteps?: number[];
    parallelThreshold?: number;
  }
): Promise<T[]> {
  const sb = getSupabaseClient();
  const timeoutMs = opts?.timeoutMs ?? 20_000;
  const maxRetries = opts?.maxRetries ?? 2;
  const signal = opts?.signal;
  const pageSizeSteps =
    opts?.pageSizeSteps && opts.pageSizeSteps.length > 0
      ? opts.pageSizeSteps
      : [1000, 500, 250, 125, 50];
  const parallelThreshold = opts?.parallelThreshold ?? 2000;
  let selectColumns = SALES_RECORDS_SYNC_COLUMNS;
  let loadedCount = 0;
  const expectedTotal =
    typeof opts?.expectedCount === 'number' && opts.expectedCount > 0 ? opts.expectedCount : null;

  const reportProgress = (labelSuffix?: string) => {
    const progressLabel = expectedTotal
      ? `sales_records (${loadedCount}/${expectedTotal} سجل)`
      : `sales_records (${loadedCount} سجل)`;
    const pct = expectedTotal ? Math.min(95, Math.round((loadedCount / expectedTotal) * 90)) : 0;
    const msg = expectedTotal
      ? `جارٍ تحميل بيانات المبيعات (${loadedCount.toLocaleString('en-US')} من ~${expectedTotal.toLocaleString('en-US')})...`
      : `جارٍ تحميل بيانات المبيعات (${loadedCount.toLocaleString('en-US')} سجل${labelSuffix ? ` — ${labelSuffix}` : ''})...`;
    setSyncStage(progressLabel, msg, pct);
  };

  // Pure keyset worker over a disjoint PK range (startExclusive, endInclusive | null).
  // Uses zero OFFSET, aborts underlying PostgREST requests on timeout/cancel, and auto-shrinks chunk size on 57014.
  const fetchKeysetRange = async (
    rangeIdx: number,
    startExclusive: number,
    endInclusive: number | null,
    workerSignal: AbortSignal
  ): Promise<T[]> => {
    let pageSizeIdx = 0;
    let lastId = startExclusive;
    let pageNo = 1;
    const rangeOut: T[] = [];

    while (true) {
      if (workerSignal.aborted) throw createAbortError('sales_records');
      let chunk: T[] = [];
      let attempt = 0;
      while (true) {
        if (workerSignal.aborted) throw createAbortError('sales_records');
        const activeSize = pageSizeSteps[pageSizeIdx];
        const { controller: attemptController, cleanup } = createLinkedAbortController(workerSignal);
        try {
          let query = sb
            .from('sales_records')
            .select(selectColumns)
            .gt('id', lastId)
            .order('id', { ascending: true })
            .limit(activeSize);
          if (endInclusive !== null) {
            query = query.lte('id', endInclusive);
          }
          const res = await withTimeout(
            Promise.resolve(attachAbortSignal(query, attemptController.signal)),
            timeoutMs,
            `sales_records (نطاق ${rangeIdx + 1}, صفحة ${pageNo}, حجم ${activeSize})`,
            attemptController.signal,
            () => attemptController.abort()
          );

          if (!res.error) {
            chunk = (res.data || []) as unknown as T[];
            rangeOut.push(...chunk);
            loadedCount += chunk.length;
            reportProgress();
            if (chunk.length < activeSize) {
              return rangeOut;
            }
            break;
          }

          if (isMissingColumnError(res.error) && selectColumns !== '*') {
            selectColumns = '*';
            continue;
          }

          if (isStatementTimeoutError(res.error) && pageSizeIdx < pageSizeSteps.length - 1) {
            pageSizeIdx++;
            await sleepMs(250, workerSignal, 'sales_records');
            continue;
          }

          if (isRetryableSupabaseError(res.error) && attempt < maxRetries) {
            attempt++;
            await sleepMs(500 * attempt, workerSignal, 'sales_records');
            continue;
          }

          throw formatSupabaseError(res.error, `تعذر مزامنة جدول sales_records (صفحة ${pageNo})`);
        } catch (err) {
          attemptController.abort();
          if (isAbortLikeError(err) || workerSignal.aborted) {
            throw createAbortError('sales_records');
          }
          const errObj =
            err && typeof err === 'object'
              ? (err as { code?: string; message?: string })
              : { message: String(err) };
          if (isStatementTimeoutError(errObj) && pageSizeIdx < pageSizeSteps.length - 1) {
            pageSizeIdx++;
            await sleepMs(250, workerSignal, 'sales_records');
            continue;
          }
          if (isRetryableSupabaseError(errObj) && attempt < maxRetries) {
            attempt++;
            await sleepMs(500 * attempt, workerSignal, 'sales_records');
            continue;
          }
          if (err instanceof Error) throw err;
          throw formatSupabaseError(errObj, `تعذر مزامنة جدول sales_records (صفحة ${pageNo})`);
        } finally {
          cleanup();
        }
      }

      const nextLastId = Number(chunk[chunk.length - 1].id);
      if (!Number.isFinite(nextLastId) || nextLastId <= lastId) {
        break;
      }
      lastId = nextLastId;
      if (endInclusive !== null && lastId >= endInclusive) {
        break;
      }
      pageNo++;
    }
    return rangeOut;
  };

  if (signal?.aborted) throw createAbortError('sales_records');
  reportProgress();

  // Probe PK bounds (2 O(1) index-only lookups) to partition large tables across 3 disjoint keyset workers.
  let minId: number | null = null;
  let maxId: number | null = null;
  const { controller: probeController, cleanup: cleanupProbe } = createLinkedAbortController(signal);
  try {
    const [minRes, maxRes] = await Promise.all([
      withTimeout(
        Promise.resolve(
          attachAbortSignal(
            sb.from('sales_records').select('id').order('id', { ascending: true }).limit(1),
            probeController.signal
          )
        ),
        10_000,
        'sales_records (min id)',
        probeController.signal,
        () => probeController.abort()
      ),
      withTimeout(
        Promise.resolve(
          attachAbortSignal(
            sb.from('sales_records').select('id').order('id', { ascending: false }).limit(1),
            probeController.signal
          )
        ),
        10_000,
        'sales_records (max id)',
        probeController.signal,
        () => probeController.abort()
      ),
    ]);
    const rawMin = minRes.data?.[0]?.id;
    const rawMax = maxRes.data?.[0]?.id;
    if (!minRes.error && !maxRes.error && rawMin !== undefined && rawMin !== null && rawMax !== undefined && rawMax !== null) {
      minId = Number(rawMin);
      maxId = Number(rawMax);
    }
  } catch (err) {
    probeController.abort();
    if (isAbortLikeError(err) || signal?.aborted) throw createAbortError('sales_records');
    // Fallback to single sequential keyset worker below
  } finally {
    cleanupProbe();
  }

  const { controller: workersController, cleanup: cleanupWorkers } = createLinkedAbortController(signal);
  try {
    if (
      minId !== null &&
      maxId !== null &&
      Number.isFinite(minId) &&
      Number.isFinite(maxId) &&
      maxId - minId >= parallelThreshold
    ) {
      const ranges = buildDisjointKeysetRanges(minId, maxId, 3);
      const parts = await Promise.all(
        ranges.map((r, idx) =>
          fetchKeysetRange(idx, r.startExclusive, r.endInclusive, workersController.signal).catch((err) => {
            workersController.abort();
            throw err;
          })
        )
      );
      return mergeUniqueRowsById(parts);
    }

    const single = await fetchKeysetRange(0, -1, null, workersController.signal);
    return mergeUniqueRowsById([single]);
  } finally {
    cleanupWorkers();
  }
}

async function insertInChunks(table: string, rows: Record<string, unknown>[], chunkSize = 200): Promise<void> {
  if (rows.length === 0) return;
  const sb = getSupabaseClient();
  for (let i = 0; i < rows.length; i += chunkSize) {
    const slice = rows.slice(i, i + chunkSize);
    // Non-idempotent INSERT: never retry automatically after timeout to prevent duplicate rows.
    await executeWithTimeoutRetry(
      async (attemptSignal) => {
        const { error } = await attachAbortSignal(sb.from(table).insert(slice), attemptSignal);
        return { data: null, error };
      },
      { allowRetry: false, label: `إدراج دفعة في جدول ${table}` }
    );
  }
}

async function upsertInChunks(
  table: string,
  rows: Record<string, unknown>[],
  onConflict: string,
  chunkSize = 200
): Promise<void> {
  if (rows.length === 0) return;
  const sb = getSupabaseClient();
  for (let i = 0; i < rows.length; i += chunkSize) {
    const slice = rows.slice(i, i + chunkSize);
    await executeWithTimeoutRetry(async (attemptSignal) => {
      const { error } = await attachAbortSignal(
        sb.from(table).upsert(slice, { onConflict }),
        attemptSignal
      );
      return { data: null, error };
    });
  }
}

function dedupeByKey<T>(rows: T[], keyFn: (row: T) => string): T[] {
  const map = new Map<string, T>();
  for (const row of rows) {
    const k = keyFn(row);
    if (!k) continue;
    map.set(k, row);
  }
  return Array.from(map.values());
}

function extractMonthKey(billingDate: string | null | undefined): string {
  const d = String(billingDate || '').trim();
  const m = d.match(/^(\d{4})-(\d{2})(?:-\d{2})?/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    if (y >= 1990 && y <= 2099 && mo >= 1 && mo <= 12) {
      return `${m[1]}-${m[2]}`;
    }
  }
  return 'UNSPECIFIED';
}

export async function syncSupabaseToLocalDb(
  db: Database.Database,
  opts?: { forceBatch?: boolean; isAdmin?: boolean; authorizedSectors?: string[]; signal?: AbortSignal }
): Promise<{ batchHydrated: boolean; batchCleared: boolean }> {
  const sb = getSupabaseClient();
  const signal = opts?.signal;
  const allowedSectorSet = new Set(
    (opts?.authorizedSectors || []).map((s) => String(s || '').trim()).filter(Boolean)
  );
  const hasWildcardSectorAccess = Array.from(allowedSectorSet).some(
    (s) => s.toLowerCase() === 'all' || s === 'الكل'
  );
  const enforceSectorFilter = opts?.isAdmin === false && !hasWildcardSectorAccess;
  const canIncludeSector = (sectorName: string | null | undefined): boolean => {
    if (!enforceSectorFilter) return true;
    if (allowedSectorSet.size === 0) return false;
    const clean = String(sectorName || '').trim();
    if (!clean) return false;
    return allowedSectorSet.has(clean);
  };

  // Users without any assigned sector see an empty local snapshot instead of failing or loading unauthorized rows
  if (enforceSectorFilter && allowedSectorSet.size === 0) {
    return { batchHydrated: false, batchCleared: false };
  }

  const fetchOptionalPaged = async <T extends { id: number }>(
    table: string,
    fetchOpts?: { timeoutMs?: number; maxRetries?: number; batchId?: number; signal?: AbortSignal }
  ): Promise<{ ok: boolean; rows: T[] }> => {
    try {
      const rows = await fetchAllPaged<T>(table, fetchOpts?.batchId, {
        timeoutMs: fetchOpts?.timeoutMs ?? 15_000,
        maxRetries: fetchOpts?.maxRetries ?? 1,
        signal: fetchOpts?.signal ?? signal,
      });
      return { ok: true, rows };
    } catch (err) {
      if (isAbortLikeError(err) || signal?.aborted) {
        throw err;
      }
      const msg = err instanceof Error ? err.message.toLowerCase() : '';
      const errObj = err && typeof err === 'object' ? (err as { code?: string; message?: string }) : { message: msg };
      if (
        isMissingTableError(errObj) ||
        isPermissionDeniedError(errObj) ||
        msg.includes('جداول supabase') ||
        msg.includes('permission denied') ||
        msg.includes('row-level security') ||
        msg.includes('42501') ||
        msg.includes('pgrst205') ||
        msg.includes('pgrst202')
      ) {
        console.warn(`[Supabase sync] Skipping restricted/unavailable optional table "${table}":`, msg);
        return { ok: false, rows: [] };
      }
      console.warn(`[Supabase sync] Optional table "${table}" failed:`, msg);
      return { ok: false, rows: [] };
    }
  };

  const fetchOptionalSingleList = async <T>(
    label: string,
    queryFn: (attemptSignal: AbortSignal) => PromiseLike<{ data: T[] | null; error: { code?: string; message?: string } | null }>
  ): Promise<{ data: T[]; error: { code?: string; message?: string } | null }> => {
    const { controller: attemptController, cleanup } = createLinkedAbortController(signal);
    try {
      const res = await withTimeout(
        Promise.resolve(queryFn(attemptController.signal)),
        12_000,
        label,
        attemptController.signal,
        () => attemptController.abort()
      );
      if (res.error && (isMissingTableError(res.error) || isPermissionDeniedError(res.error))) {
        console.warn(`[Supabase sync] Skipping restricted/unavailable "${label}":`, res.error.message || res.error.code);
        return { data: [], error: { code: res.error.code || 'UNAVAILABLE', message: res.error.message || 'unavailable' } };
      }
      if (res.error) {
        console.warn(`[Supabase sync] Non-fatal error on "${label}":`, res.error.message || res.error.code);
        return { data: [], error: res.error };
      }
      return { data: res.data || [], error: null };
    } catch (err) {
      attemptController.abort();
      if (isAbortLikeError(err) || signal?.aborted) {
        throw err;
      }
      console.warn(`[Supabase sync] Timeout/network error on "${label}":`, err instanceof Error ? err.message : String(err));
      return { data: [], error: { message: err instanceof Error ? err.message : String(err) } };
    } finally {
      cleanup();
    }
  };

  setSyncStage('import_batches', 'جارٍ التحقق من الدفعة النشطة...');

  // Kick off lightweight config/target reads AND active batch lookup in parallel so Wave 2 never waits on slow optional tables.
  const wave1Promise = Promise.all([
    fetchOptionalPaged<{
      id: number;
      target_key: string;
      sector_name: string;
      job_title: string;
      employee_name: string;
      category_name: string;
      period_key?: string | null;
      target_value: number;
      updated_at: string;
    }>('item_category_targets'),
    fetchOptionalPaged<{
      id: number;
      rep_code: string;
      period_key?: string | null;
      rep_name: string;
      sector_name: string;
      target_value: number;
      updated_at: string;
    }>('rep_manual_targets'),
    fetchOptionalSingleList('app_settings', (sig) => attachAbortSignal(sb.from('app_settings').select('*'), sig)),
    fetchOptionalSingleList('competitions', (sig) => attachAbortSignal(sb.from('competitions').select('*').order('id', { ascending: true }), sig)),
    fetchOptionalPaged<{
      id: number;
      competition_id: number;
      sector?: string | null;
      item_code: string;
      item_name: string;
      equivalent_factor: number;
      item_group?: number | null;
    }>('competition_items'),
    fetchOptionalPaged<{
      id: number;
      competition_id: number;
      participant_key: string;
      target_qty: number;
      industrial_target_qty: number;
      commercial_target_qty: number;
    }>('competition_targets'),
    fetchOptionalSingleList('runtime_error_logs', (sig) =>
      attachAbortSignal(sb.from('runtime_error_logs').select('*').eq('resolved', false).order('id', { ascending: false }).limit(100), sig)
    ),
    fetchOptionalSingleList('audit_fix_backups', (sig) =>
      attachAbortSignal(sb.from('audit_fix_backups').select('*').order('id', { ascending: false }).limit(30), sig)
    ),
  ]);

  let activeBatchData: Record<string, unknown> | null = null;
  try {
    activeBatchData = await executeWithTimeoutRetry(
      async (attemptSignal) => {
        const res = await attachAbortSignal(
          sb
            .from('import_batches')
            .select('*')
            .eq('status', 'active')
            .order('id', { ascending: false })
            .limit(1)
            .maybeSingle(),
          attemptSignal
        );
        return { data: res.data, error: res.error };
      },
      { timeoutMs: 12_000, maxRetries: 1, signal, label: 'قراءة الدفعة النشطة (import_batches)' }
    );
  } catch (err) {
    wave1Promise.catch(() => undefined);
    throw err;
  }

  const activeBatchRes = { data: activeBatchData, error: null };

  const remoteBatch = activeBatchRes.data as
    | {
        id: number;
        batch_uuid: string;
        filename: string;
        imported_by_id: number | null;
        imported_by_name: string;
        status: 'active' | 'archived';
        vf05n_count: number;
        vf05n_sales_total: number;
        vf05n_net_sales_total?: number;
        vf05n_tax_total: number;
        zsales_count: number;
        zsales_sales_total: number;
        zsales_net_sales_total?: number;
        zsales_tax_total: number;
        unlinked_branch_count: number;
        unlinked_sector_count: number;
        has_category_targets_sheet: boolean;
        validation_report: unknown;
        created_at: string;
      }
    | null;

  const localActiveBatch = db
    .prepare(`SELECT id, batch_uuid FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number; batch_uuid: string } | undefined;

  const shouldHydrateBatch = Boolean(
    remoteBatch && (opts?.forceBatch || !localActiveBatch || localActiveBatch.batch_uuid !== remoteBatch.batch_uuid)
  );
  const shouldClearBatch = Boolean(!remoteBatch && localActiveBatch);

  let batchSectors: Array<{ id: number; batch_id: number; sector_code: string; sector_name: string; monthly_target: number; is_original_sector: boolean }> = [];
  let batchSectorPeriodTargets: Array<{ id: number; batch_id: number; sector_name: string; period_key: string; monthly_target: number }> = [];
  let batchChains: Array<{ id: number; batch_id: number; chain_code: string; chain_name: string; department_name: string; sector_name: string; supervisor_name: string }> = [];
  let batchBranches: Array<{
    id: number;
    batch_id: number;
    branch_code: string;
    branch_name: string;
    sector_name: string;
    branch_target: number;
    chain_code: string | null;
    chain_name: string;
    rep_code: string | null;
    rep_name: string;
    supervisor_name: string;
    period_key?: string;
  }> = [];
  let batchReps: Array<{ id: number; batch_id: number; rep_code: string; rep_name: string; sector_name: string | null; supervisor_name: string | null; monthly_target: number; rep_status?: string | null }> = [];
  let batchItems: Array<{
    id: number;
    batch_id: number;
    item_code: string;
    item_name: string;
    category_name: string | null;
    brand_name: string | null;
    unit_name: string | null;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
  }> = [];
  let batchCatTargets: Array<{
    id: number;
    batch_id: number;
    sector_name: string;
    job_title: string;
    employee_code: string;
    employee_name: string;
    category_name: string;
    target_value: number;
  }> = [];
  let batchEntityPeriods: Array<{
    id: number;
    batch_id: number;
    entity_type: 'chain' | 'branch' | 'rep';
    entity_code: string;
    entity_name: string;
    period_key: string;
    effective_from: string;
    effective_to: string;
    sector_name: string;
    department_name: string;
    chain_code: string;
    chain_name: string;
    supervisor_name: string;
    rep_code: string;
    rep_name: string;
    monthly_target: number;
  }> = [];
  let batchSales: Array<{
    id: number;
    batch_id: number;
    source_type: string;
    doc_number: string | null;
    billing_date: string | null;
    payer_code: string | null;
    payer_name: string | null;
    sold_to_code: string | null;
    sold_to_name: string | null;
    item_code: string | null;
    item_name: string | null;
    rep_code: string | null;
    quantity: number;
    sales_value: number;
    net_sales_value?: number;
    tax_value: number;
    resolved_sector: string | null;
    resolved_department: string | null;
    resolved_chain_name: string | null;
    resolved_branch_code: string | null;
    resolved_branch_name: string | null;
    resolved_rep_code: string | null;
    resolved_rep_name: string | null;
    resolved_item_name: string | null;
    is_return: boolean;
    composite_key?: string | null;
    occurrence_index?: number | null;
    content_hash?: string | null;
  }> = [];

  const wave2Promise = (async () => {
    if (!shouldHydrateBatch || !remoteBatch) return;
    // Wait for Wave 1 optional reads to settle before pulling master tables + sales_records
    // so we never hit Postgres with 15+ simultaneous queries that trigger statement_timeout.
    await wave1Promise;
    setSyncStage('tables', 'جارٍ تحميل الجداول الأساسية...');
    const [rawSectors, rawSecPeriodTargets, rawChains, rawBranches] = await Promise.all([
      fetchBatchScopedOrFallback<(typeof batchSectors)[number]>('sectors', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
      fetchOptionalPaged<(typeof batchSectorPeriodTargets)[number]>('sector_period_targets', { timeoutMs: 15_000, maxRetries: 1, batchId: remoteBatch.id, signal }),
      fetchBatchScopedOrFallback<(typeof batchChains)[number]>('departments_chains', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
      fetchBatchScopedOrFallback<(typeof batchBranches)[number]>('branches', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
    ]);
    const [rawReps, rawItems, rawCatTargets, rawEntityPeriods] = await Promise.all([
      fetchBatchScopedOrFallback<(typeof batchReps)[number]>('sales_reps', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
      fetchBatchScopedOrFallback<(typeof batchItems)[number]>('items', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
      fetchBatchScopedOrFallback<(typeof batchCatTargets)[number]>('category_targets', remoteBatch.id, { timeoutMs: 15_000, maxRetries: 1, signal, allowUnfilteredFallback: true }),
      fetchOptionalPaged<(typeof batchEntityPeriods)[number]>('entity_period_sectors', { timeoutMs: 15_000, maxRetries: 1, batchId: remoteBatch.id, signal }),
    ]);
    const expectedSalesCount = Number(remoteBatch.vf05n_count || 0) + Number(remoteBatch.zsales_count || 0);
    // Fetch sales_records with full DB headroom so Postgres never trips statement_timeout (57014).
    const rawSales = await fetchSalesRecordsFast<(typeof batchSales)[number]>({
      timeoutMs: 20_000,
      maxRetries: 2,
      signal,
      expectedCount: expectedSalesCount,
    });

    const byBatchAsc = <T extends { batch_id: number; id: number }>(arr: T[]) =>
      [...arr].sort((a, b) => a.batch_id - b.batch_id || a.id - b.id);

    const activeOnlyOrMerged = <T extends { batch_id: number; id: number }>(
      rows: T[],
      keyFn: (row: T) => string
    ): T[] => {
      const hasCurrentBatchRows = rows.some((r) => r.batch_id === remoteBatch.id);
      if (hasCurrentBatchRows) {
        return dedupeByKey(
          byBatchAsc(rows.filter((r) => r.batch_id === remoteBatch.id)),
          keyFn
        );
      }
      return dedupeByKey(byBatchAsc(rows), keyFn);
    };

    batchSectors = activeOnlyOrMerged(rawSectors, (s) => s.sector_name).filter((s) => canIncludeSector(s.sector_name));
    batchSectorPeriodTargets = rawSecPeriodTargets.ok
      ? dedupeByKey(
          byBatchAsc(rawSecPeriodTargets.rows.filter((sp) => sp.batch_id === remoteBatch.id)),
          (sp) => `${sp.sector_name}::${sp.period_key || ''}`
        ).filter((sp) => canIncludeSector(sp.sector_name))
      : [];
    batchChains = activeOnlyOrMerged(rawChains, (c) => c.chain_code).filter((c) => canIncludeSector(c.sector_name));
    batchBranches = activeOnlyOrMerged(
      rawBranches,
      (b) => `${b.branch_code}::${b.sector_name}::${b.period_key || ''}`
    ).filter((b) => canIncludeSector(b.sector_name));
    batchReps = activeOnlyOrMerged(rawReps, (r) => canonicalCompareCode(r.rep_code) || r.rep_code).filter((r) => canIncludeSector(r.sector_name));
    batchItems = activeOnlyOrMerged(rawItems, (it) => it.item_code);
    batchCatTargets = activeOnlyOrMerged(
      rawCatTargets,
      (ct) => `${(ct.sector_name || '').trim()}\u0000${(ct.job_title || '').trim()}\u0000${(ct.employee_name || '').trim()}\u0000${(ct.category_name || '').trim()}`
    ).filter((ct) => canIncludeSector(ct.sector_name));
    batchEntityPeriods = rawEntityPeriods.ok
      ? activeOnlyOrMerged(
          rawEntityPeriods.rows,
          (ep) => `${ep.entity_type}\u0000${ep.entity_code}\u0000${ep.period_key}\u0000${ep.effective_from}\u0000${ep.effective_to}`
        ).filter((ep) => canIncludeSector(ep.sector_name))
      : [];

    // Delta-synced sales rows carry a real composite_key and stay globally unique across (composite_key, occurrence_index),
    // so Unchanged rows keep their prior batch_id while New/Modified rows receive remoteBatch.id.
    // Legacy rows (empty or LEGACY:: composite_key) fall back to latest batch_id per month.
    const deltaSalesMap = new Map<string, (typeof batchSales)[number]>();
    const deltaMonths = new Set<string>();
    const legacySales: typeof batchSales = [];

    for (const sr of byBatchAsc(rawSales)) {
      if (!canIncludeSector(sr.resolved_sector)) continue;
      const ck = String(sr.composite_key || '').trim();
      if (ck && !ck.startsWith('LEGACY::')) {
        const occ = Number(sr.occurrence_index || 1);
        deltaSalesMap.set(`${ck}\u0000${occ}`, sr);
        deltaMonths.add(extractMonthKey(sr.billing_date));
      } else {
        legacySales.push(sr);
      }
    }

    const monthOwnerBatch = new Map<string, number>();
    for (const sr of legacySales) {
      const m = extractMonthKey(sr.billing_date);
      if (deltaMonths.has(m)) continue;
      const prevOwner = monthOwnerBatch.get(m);
      if (prevOwner === remoteBatch.id) continue;
      if (sr.batch_id === remoteBatch.id || prevOwner === undefined || sr.batch_id > prevOwner) {
        monthOwnerBatch.set(m, sr.batch_id);
      }
    }

    batchSales = [
      ...Array.from(deltaSalesMap.values()),
      ...legacySales.filter((sr) => {
        const m = extractMonthKey(sr.billing_date);
        return !deltaMonths.has(m) && sr.batch_id === monthOwnerBatch.get(m);
      }),
    ];
  })();

  const [
    [
      catTargetsRes,
      repManualTargetsRes,
      appSettingsRes,
      compsRes,
      compItemsRes,
      compTargetsRes,
      errorsRes,
      backupsRes,
    ],
  ] = await Promise.all([wave1Promise, wave2Promise]);

  if (signal?.aborted) {
    throw createAbortError('حفظ البيانات محلياً');
  }

  const scopedCatTargets = catTargetsRes.rows.filter((ct) => canIncludeSector(ct.sector_name));
  const scopedRepManualTargets = {
    ok: repManualTargetsRes.ok,
    rows: repManualTargetsRes.rows.filter((rt) => canIncludeSector(rt.sector_name)),
  };

  setSyncStage('sqlite_commit', 'جارٍ تحديث قاعدة البيانات المحلية...');

  db.pragma('foreign_keys = OFF');
  try {
    const tx = db.transaction(() => {
      // 1. Security: never pull remote users or password hashes into local SQLite.
      // 2. Sync item_category_targets only when fetch succeeded (never wipe local cache on partial/failed sync)
      if (catTargetsRes.ok) {
        db.prepare(`DELETE FROM item_category_targets`).run();
        const insCatT = db.prepare(
          `INSERT INTO item_category_targets (id, target_key, sector_name, job_title, employee_name, category_name, period_key, target_value, updated_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const ct of scopedCatTargets) {
          insCatT.run(
            ct.id,
            ct.target_key,
            ct.sector_name,
            ct.job_title,
            ct.employee_name,
            ct.category_name,
            String(ct.period_key || '').trim(),
            ct.target_value,
            ct.updated_at
          );
        }
      }

      // 2b. Sync rep_manual_targets & app_settings (if fetches succeeded)
      if (scopedRepManualTargets.ok) {
        db.prepare(`DELETE FROM rep_manual_targets`).run();
        const insRepManual = db.prepare(
          `INSERT INTO rep_manual_targets (id, rep_code, period_key, rep_name, sector_name, target_value, updated_at)
           VALUES (?, ?, ?, ?, ?, ?, ?)`
        );
        for (const rm of scopedRepManualTargets.rows) {
          insRepManual.run(
            rm.id,
            rm.rep_code,
            String(rm.period_key || '').trim(),
            rm.rep_name,
            rm.sector_name,
            rm.target_value,
            rm.updated_at
          );
        }
      }
      if (!appSettingsRes.error) {
        db.prepare(`DELETE FROM app_settings`).run();
        const insSetting = db.prepare(
          `INSERT INTO app_settings (id, setting_key, setting_value, updated_at)
           VALUES (?, ?, ?, ?)`
        );
        for (const st of (appSettingsRes.data || []) as Array<{
          id: number;
          setting_key: string;
          setting_value: string;
          updated_at: string;
        }>) {
          insSetting.run(st.id, st.setting_key, st.setting_value, st.updated_at);
        }
      }

      // 3. Sync competitions + items + targets atomically only when all three fetches succeeded
      if (!compsRes.error && compItemsRes.ok && compTargetsRes.ok) {
        db.prepare(`DELETE FROM competition_targets`).run();
        db.prepare(`DELETE FROM competition_items`).run();
        db.prepare(`DELETE FROM competitions`).run();
        const insComp = db.prepare(
          `INSERT INTO competitions (id, name, is_active, group1_label, group2_label, sector_group_labels, created_by_id, created_at, updated_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const c of (compsRes.data || []) as Array<{
          id: number;
          name: string;
          is_active: boolean;
          group1_label?: string | null;
          group2_label?: string | null;
          sector_group_labels?: Record<string, unknown> | string | null;
          created_by_id: number | null;
          created_at: string;
          updated_at: string;
        }>) {
          const g1 = String(c.group1_label || '').trim();
          const g2 = String(c.group2_label || '').trim();
          let sglJson = '{}';
          if (typeof c.sector_group_labels === 'string') {
            sglJson = c.sector_group_labels.trim() || '{}';
          } else if (c.sector_group_labels && typeof c.sector_group_labels === 'object') {
            sglJson = JSON.stringify(c.sector_group_labels);
          }
          insComp.run(c.id, c.name, c.is_active ? 1 : 0, g1, g2, sglJson, c.created_by_id ?? null, c.created_at, c.updated_at);
        }
        const insCompItem = db.prepare(
          `INSERT INTO competition_items (id, competition_id, sector, item_code, item_name, equivalent_factor, item_group)
           VALUES (?, ?, ?, ?, ?, ?, ?)`
        );
        for (const ci of compItemsRes.rows) {
          const g = ci.item_group === 1 || ci.item_group === 2 ? ci.item_group : 0;
          insCompItem.run(ci.id, ci.competition_id, String(ci.sector || '').trim(), ci.item_code, ci.item_name, ci.equivalent_factor, g);
        }
        const insCompTarget = db.prepare(
          `INSERT INTO competition_targets (id, competition_id, participant_key, target_qty, industrial_target_qty, commercial_target_qty)
           VALUES (?, ?, ?, ?, ?, ?)`
        );
        for (const ct of compTargetsRes.rows) {
          insCompTarget.run(ct.id, ct.competition_id, ct.participant_key, ct.target_qty, ct.industrial_target_qty, ct.commercial_target_qty);
        }
      }

      // 4. Sync runtime errors & backups only when their respective fetch succeeded
      if (!errorsRes.error) {
        db.prepare(`DELETE FROM runtime_error_logs`).run();
        const insErr = db.prepare(
          `INSERT INTO runtime_error_logs (id, kind, tab_name, message, stack, source_url, line_no, col_no, user_id, username, resolved, ai_analysis, occurred_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const e of (errorsRes.data || []) as Array<{
          id: number;
          kind: string;
          tab_name: string;
          message: string;
          stack: string;
          source_url: string;
          line_no: number;
          col_no: number;
          user_id: number | null;
          username: string;
          resolved: boolean;
          ai_analysis: string;
          occurred_at: string;
        }>) {
          const lowerErr = `${e.message || ''}\n${e.stack || ''}\n${e.source_url || ''}`.toLowerCase();
          const isBenignWs =
            lowerErr.includes('websocket closed without opened') ||
            (lowerErr.includes('@vite/client') && lowerErr.includes('websocket'));
          insErr.run(
            e.id,
            e.kind,
            e.tab_name,
            e.message,
            e.stack,
            e.source_url,
            e.line_no,
            e.col_no,
            e.user_id ?? null,
            e.username,
            e.resolved || isBenignWs ? 1 : 0,
            e.ai_analysis,
            e.occurred_at
          );
        }
      }

      if (!backupsRes.error) {
        db.prepare(`DELETE FROM audit_fix_backups`).run();
        const insBackup = db.prepare(
          `INSERT INTO audit_fix_backups (id, finding_code, action_type, action_label, summary, snapshot_json, created_by_id, created_by_name, created_at, restored_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const b of (backupsRes.data || []) as Array<{
          id: number;
          finding_code: string;
          action_type: string;
          action_label: string;
          summary: string;
          snapshot_json: unknown;
          created_by_id: number | null;
          created_by_name: string;
          created_at: string;
          restored_at: string | null;
        }>) {
          insBackup.run(
            b.id,
            b.finding_code,
            b.action_type,
            b.action_label,
            b.summary,
            typeof b.snapshot_json === 'string' ? b.snapshot_json : JSON.stringify(b.snapshot_json || {}),
            b.created_by_id ?? null,
            b.created_by_name,
            b.created_at,
            b.restored_at ?? null
          );
        }
      }

      // 5. Hydrate active import batch if needed
      if (shouldClearBatch || shouldHydrateBatch) {
        db.prepare(`DELETE FROM sales_records`).run();
        db.prepare(`DELETE FROM entity_period_sectors`).run();
        db.prepare(`DELETE FROM category_targets`).run();
        db.prepare(`DELETE FROM items`).run();
        db.prepare(`DELETE FROM sales_reps`).run();
        db.prepare(`DELETE FROM branches`).run();
        db.prepare(`DELETE FROM departments_chains`).run();
        db.prepare(`DELETE FROM sector_period_targets`).run();
        db.prepare(`DELETE FROM sectors`).run();
        db.prepare(`DELETE FROM import_batches`).run();
      }

      if (shouldHydrateBatch && remoteBatch) {
        db.prepare(
          `INSERT INTO import_batches (
            id, batch_uuid, filename, imported_by_id, imported_by_name, status,
            vf05n_count, vf05n_sales_total, vf05n_net_sales_total, vf05n_tax_total,
            zsales_count, zsales_sales_total, zsales_net_sales_total, zsales_tax_total,
            unlinked_branch_count, unlinked_sector_count, has_category_targets_sheet, validation_report, created_at
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).run(
          remoteBatch.id,
          remoteBatch.batch_uuid,
          remoteBatch.filename,
          remoteBatch.imported_by_id ?? null,
          remoteBatch.imported_by_name,
          remoteBatch.status,
          remoteBatch.vf05n_count,
          remoteBatch.vf05n_sales_total,
          remoteBatch.vf05n_net_sales_total ?? 0,
          remoteBatch.vf05n_tax_total,
          remoteBatch.zsales_count,
          remoteBatch.zsales_sales_total,
          remoteBatch.zsales_net_sales_total ?? 0,
          remoteBatch.zsales_tax_total,
          remoteBatch.unlinked_branch_count,
          remoteBatch.unlinked_sector_count,
          remoteBatch.has_category_targets_sheet ? 1 : 0,
          typeof remoteBatch.validation_report === 'string'
            ? remoteBatch.validation_report
            : JSON.stringify(remoteBatch.validation_report || {}),
          remoteBatch.created_at
        );

        const insSec = db.prepare(
          `INSERT INTO sectors (id, batch_id, sector_code, sector_name, monthly_target, is_original_sector) VALUES (?, ?, ?, ?, ?, ?)`
        );
        for (const s of batchSectors) {
          insSec.run(s.id, remoteBatch.id, s.sector_code, s.sector_name, s.monthly_target, s.is_original_sector ? 1 : 0);
        }

        const insSecPeriodTarget = db.prepare(
          `INSERT INTO sector_period_targets (id, batch_id, sector_name, period_key, monthly_target) VALUES (?, ?, ?, ?, ?)`
        );
        for (const sp of batchSectorPeriodTargets) {
          insSecPeriodTarget.run(sp.id, remoteBatch.id, sp.sector_name, String(sp.period_key || '').trim(), sp.monthly_target);
        }

        const insCh = db.prepare(
          `INSERT INTO departments_chains (id, batch_id, chain_code, chain_name, department_name, sector_name, supervisor_name) VALUES (?, ?, ?, ?, ?, ?, ?)`
        );
        for (const c of batchChains) {
          insCh.run(c.id, remoteBatch.id, c.chain_code, c.chain_name, c.department_name, c.sector_name, c.supervisor_name);
        }

        const insBr = db.prepare(
          `INSERT INTO branches (id, batch_id, branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name, period_key) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const b of batchBranches) {
          insBr.run(
            b.id,
            remoteBatch.id,
            b.branch_code,
            b.branch_name,
            b.sector_name,
            b.branch_target,
            b.chain_code,
            b.chain_name,
            b.rep_code,
            b.rep_name,
            b.supervisor_name,
            b.period_key || ''
          );
        }

        const insRep = db.prepare(
          `INSERT INTO sales_reps (id, batch_id, rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status) VALUES (?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const r of batchReps) {
          insRep.run(
            r.id,
            remoteBatch.id,
            r.rep_code,
            r.rep_name,
            r.sector_name,
            r.supervisor_name,
            r.monthly_target,
            r.rep_status ?? null
          );
        }

        const insIt = db.prepare(
          `INSERT INTO items (id, batch_id, item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const it of batchItems) {
          insIt.run(
            it.id,
            remoteBatch.id,
            it.item_code,
            it.item_name,
            it.category_name,
            it.brand_name,
            it.unit_name,
            it.chains_category,
            it.army_category,
            it.top_retail_category
          );
        }

        const insCt = db.prepare(
          `INSERT INTO category_targets (id, batch_id, sector_name, job_title, employee_code, employee_name, category_name, target_value) VALUES (?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const ct of batchCatTargets) {
          insCt.run(ct.id, remoteBatch.id, ct.sector_name, ct.job_title, ct.employee_code, ct.employee_name, ct.category_name, ct.target_value);
        }

        const insEp = db.prepare(
          `INSERT INTO entity_period_sectors (
            id, batch_id, entity_type, entity_code, entity_name, period_key, effective_from, effective_to,
            sector_name, department_name, chain_code, chain_name, supervisor_name, rep_code, rep_name, monthly_target
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const ep of batchEntityPeriods) {
          insEp.run(
            ep.id,
            remoteBatch.id,
            ep.entity_type,
            ep.entity_code,
            ep.entity_name || '',
            ep.period_key || '',
            ep.effective_from || '',
            ep.effective_to || '',
            ep.sector_name || '',
            ep.department_name || '',
            ep.chain_code || '',
            ep.chain_name || '',
            ep.supervisor_name || '',
            ep.rep_code || '',
            ep.rep_name || '',
            Number(ep.monthly_target || 0)
          );
        }

        const insSale = db.prepare(
          `INSERT INTO sales_records (
            id, batch_id, source_type, doc_number, billing_date,
            payer_code, payer_name, sold_to_code, sold_to_name,
            item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value,
            resolved_sector, resolved_department, resolved_chain_name,
            resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name,
            is_return, composite_key, occurrence_index, content_hash
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        );
        for (const sr of batchSales) {
          insSale.run(
            sr.id,
            remoteBatch.id,
            sr.source_type,
            sr.doc_number,
            sr.billing_date,
            sr.payer_code,
            sr.payer_name,
            sr.sold_to_code,
            sr.sold_to_name,
            sr.item_code,
            sr.item_name,
            sr.rep_code,
            sr.quantity,
            sr.sales_value,
            sr.net_sales_value ?? 0,
            sr.tax_value,
            sr.resolved_sector,
            sr.resolved_department,
            sr.resolved_chain_name,
            sr.resolved_branch_code,
            sr.resolved_branch_name,
            sr.resolved_rep_code,
            sr.resolved_rep_name,
            sr.resolved_item_name,
            sr.is_return ? 1 : 0,
            String(sr.composite_key || ''),
            Number(sr.occurrence_index || 1),
            String(sr.content_hash || '')
          );
        }
      }
    });
    tx();
    setSyncStage('done');
    return { batchHydrated: shouldHydrateBatch, batchCleared: shouldClearBatch };
  } finally {
    db.pragma('foreign_keys = ON');
  }
}

async function fetchSalesComparisonRowsForPeriods(
  validMonthPrefixes: string[],
  hasUnspecified: boolean,
  onRetry: (attempt: number) => void
): Promise<SalesDeltaRemoteRow[]> {
  const sb = getSupabaseClient();
  const pageSize = 1000;
  const out: SalesDeltaRemoteRow[] = [];

  for (const period of validMonthPrefixes) {
    let lastId = 0;
    while (true) {
      const chunk = await executeWithTimeoutRetry<SalesDeltaRemoteRow[]>(
        async () => {
          const { data, error } = await sb
            .from('sales_records')
            .select('id, composite_key, occurrence_index, content_hash')
            .gte('billing_date', period)
            .lte('billing_date', `${period}-99`)
            .gt('id', lastId)
            .order('id', { ascending: true })
            .limit(pageSize);
          return { data: (data || []) as SalesDeltaRemoteRow[], error };
        },
        {
          onRetry: (attempt) => onRetry(attempt),
        }
      );
      out.push(...chunk);
      if (chunk.length < pageSize) break;
      lastId = Number(chunk[chunk.length - 1].id);
    }
  }

  if (hasUnspecified) {
    let lastId = 0;
    while (true) {
      const chunk = await executeWithTimeoutRetry<SalesDeltaRemoteRow[]>(
        async () => {
          const { data, error } = await sb
            .from('sales_records')
            .select('id, composite_key, occurrence_index, content_hash')
            .or('billing_date.is.null,billing_date.eq.,billing_date.eq.UNSPECIFIED')
            .gt('id', lastId)
            .order('id', { ascending: true })
            .limit(pageSize);
          return { data: (data || []) as SalesDeltaRemoteRow[], error };
        },
        {
          onRetry: (attempt) => onRetry(attempt),
        }
      );
      out.push(...chunk);
      if (chunk.length < pageSize) break;
      lastId = Number(chunk[chunk.length - 1].id);
    }
  }

  return out;
}

export async function supabasePushCommittedBatch(
  db: Database.Database,
  localBatchId: number,
  onProgress?: SyncProgressListener
): Promise<{ batch: ImportBatchHistoryItem; deltaSummary: SupabaseDeltaSyncSummary }> {
  const sb = getSupabaseClient();
  let retriesCount = 0;

  emitSyncProgress(
    {
      phase: 'preparing',
      message: 'جاري تجهيز حزمة البيانات للمزامنة السحابية...',
      percent: 5,
    },
    onProgress
  );

  const batchRow = db.prepare(`SELECT * FROM import_batches WHERE id = ?`).get(localBatchId) as {
    id: number;
    batch_uuid: string;
    filename: string;
    imported_by_id: number | null;
    imported_by_name: string;
    vf05n_count: number;
    vf05n_sales_total: number;
    vf05n_net_sales_total: number;
    vf05n_tax_total: number;
    zsales_count: number;
    zsales_sales_total: number;
    zsales_net_sales_total: number;
    zsales_tax_total: number;
    unlinked_branch_count: number;
    unlinked_sector_count: number;
    has_category_targets_sheet: number;
    validation_report: string;
    created_at: string;
  };

  const sectors = db.prepare(`SELECT sector_code, sector_name, monthly_target, is_original_sector FROM sectors WHERE batch_id = ?`).all(localBatchId) as Array<{
    sector_code: string;
    sector_name: string;
    monthly_target: number;
    is_original_sector: number;
  }>;
  const sectorPeriodTargets = db
    .prepare(`SELECT sector_name, period_key, monthly_target FROM sector_period_targets WHERE batch_id = ?`)
    .all(localBatchId) as Array<{
    sector_name: string;
    period_key: string;
    monthly_target: number;
  }>;
  const chains = db
    .prepare(`SELECT chain_code, chain_name, department_name, sector_name, supervisor_name FROM departments_chains WHERE batch_id = ?`)
    .all(localBatchId) as Array<Record<string, unknown>>;
  const branches = db
    .prepare(`SELECT branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name, period_key FROM branches WHERE batch_id = ?`)
    .all(localBatchId) as Array<Record<string, unknown>>;
  const reps = db
    .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status FROM sales_reps WHERE batch_id = ?`)
    .all(localBatchId) as Array<Record<string, unknown>>;
  const items = db
    .prepare(`SELECT item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category FROM items WHERE batch_id = ?`)
    .all(localBatchId) as Array<Record<string, unknown>>;
  const catTargets = db
    .prepare(`SELECT sector_name, job_title, employee_code, employee_name, category_name, target_value FROM category_targets WHERE batch_id = ?`)
    .all(localBatchId) as Array<Record<string, unknown>>;
  const entityPeriods = db
    .prepare(
      `SELECT entity_type, entity_code, entity_name, period_key, effective_from, effective_to, sector_name, department_name, chain_code, chain_name, supervisor_name, rep_code, rep_name, monthly_target
       FROM entity_period_sectors WHERE batch_id = ?`
    )
    .all(localBatchId) as Array<Record<string, unknown>>;
  const sales = db
    .prepare(
      `SELECT source_type, doc_number, billing_date, payer_code, payer_name, sold_to_code, sold_to_name, item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value, resolved_sector, resolved_department, resolved_chain_name, resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name, is_return, composite_key, occurrence_index, content_hash
       FROM sales_records WHERE batch_id = ?`
    )
    .all(localBatchId) as Array<Record<string, unknown>>;

  // Archive existing active batches in Supabase
  await executeWithTimeoutRetry(async (attemptSignal) => {
    const { error } = await attachAbortSignal(
      sb.from('import_batches').update({ status: 'archived' }).eq('status', 'active'),
      attemptSignal
    );
    return { data: null, error };
  });

  let parsedValidation: Record<string, unknown> = {};
  try {
    parsedValidation = JSON.parse(batchRow.validation_report || '{}') as Record<string, unknown>;
  } catch {
    parsedValidation = {};
  }

  const insertedBatch = await executeWithTimeoutRetry<Record<string, unknown>>(
    async (attemptSignal) => {
      const { data, error } = await attachAbortSignal(
        sb
          .from('import_batches')
          .insert({
            batch_uuid: batchRow.batch_uuid,
            filename: batchRow.filename,
            imported_by_id: batchRow.imported_by_id,
            imported_by_name: batchRow.imported_by_name,
            status: 'active',
            vf05n_count: batchRow.vf05n_count,
            vf05n_sales_total: batchRow.vf05n_sales_total,
            vf05n_net_sales_total: batchRow.vf05n_net_sales_total ?? 0,
            vf05n_tax_total: batchRow.vf05n_tax_total,
            zsales_count: batchRow.zsales_count,
            zsales_sales_total: batchRow.zsales_sales_total,
            zsales_net_sales_total: batchRow.zsales_net_sales_total ?? 0,
            zsales_tax_total: batchRow.zsales_tax_total,
            unlinked_branch_count: batchRow.unlinked_branch_count,
            unlinked_sector_count: batchRow.unlinked_sector_count,
            has_category_targets_sheet: batchRow.has_category_targets_sheet === 1,
            validation_report: parsedValidation,
            created_at: batchRow.created_at,
          })
          .select('*')
          .single(),
        attemptSignal
      );
      return { data: data as Record<string, unknown>, error };
    },
    { allowRetry: false, label: 'إنشاء سجل الدفعة (import_batches)' }
  );

  const remoteBatchId = Number((insertedBatch as { id: number }).id);

  // 1. Upsert Master Reference Data without duplicating existing entities
  emitSyncProgress(
    {
      phase: 'master_data',
      message: 'جاري تحديث البيانات التعريفية (القطاعات، السلاسل، الفروع، المناديب، الأصناف)...',
      percent: 15,
    },
    onProgress
  );

  const upsertSectors = dedupeByKey(
    sectors.map((s) => ({
      batch_id: remoteBatchId,
      sector_code: s.sector_code,
      sector_name: s.sector_name,
      monthly_target: s.monthly_target,
      is_original_sector: s.is_original_sector === 1,
    })),
    (s) => String(s.sector_name)
  );
  await upsertInChunks('sectors', upsertSectors, 'sector_name');

  if (sectorPeriodTargets.length > 0) {
    try {
      const upsertSecPeriods = dedupeByKey(
        sectorPeriodTargets
          .filter((sp) => /^\d{4}-\d{2}$/.test(String(sp.period_key || '').trim()))
          .map((sp) => ({
            batch_id: remoteBatchId,
            sector_name: sp.sector_name,
            period_key: String(sp.period_key || '').trim(),
            monthly_target: sp.monthly_target,
          })),
        (sp) => `${sp.batch_id}::${sp.sector_name}::${sp.period_key}`
      );
      if (upsertSecPeriods.length > 0) {
        await upsertInChunks('sector_period_targets', upsertSecPeriods, 'batch_id,sector_name,period_key');
      }
    } catch (spErr) {
      const msg = spErr instanceof Error ? spErr.message : '';
      if (!msg.includes('جداول Supabase')) throw spErr;
    }
  }

  const upsertChains = dedupeByKey(
    chains.map((c): Record<string, unknown> => ({ ...c, batch_id: remoteBatchId })),
    (c) => String(c.chain_code || '')
  );
  await upsertInChunks('departments_chains', upsertChains, 'chain_code');

  const upsertBranches = dedupeByKey(
    branches.map((b): Record<string, unknown> => ({
      ...b,
      period_key: String(b.period_key || ''),
      batch_id: remoteBatchId,
    })),
    (b) => `${String(b.branch_code || '')}::${String(b.sector_name || '')}::${String(b.period_key || '')}`
  );
  try {
    await upsertInChunks('branches', upsertBranches, 'branch_code,sector_name,period_key');
  } catch {
    const legacyBranches = dedupeByKey(
      branches.map(({ period_key: _pk, ...rest }): Record<string, unknown> => ({ ...rest, batch_id: remoteBatchId })),
      (b) => String(b.branch_code || '')
    );
    await upsertInChunks('branches', legacyBranches, 'branch_code');
  }

  const upsertReps = dedupeByKey(
    reps.map((r): Record<string, unknown> => ({ ...r, batch_id: remoteBatchId })),
    (r) => canonicalCompareCode(String(r.rep_code || '')) || String(r.rep_code || '')
  );
  try {
    await upsertInChunks('sales_reps', upsertReps, 'rep_code');
  } catch {
    const legacyReps = dedupeByKey(
      reps.map(({ rep_status: _rs, ...rest }): Record<string, unknown> => ({ ...rest, batch_id: remoteBatchId })),
      (r) => canonicalCompareCode(String(r.rep_code || '')) || String(r.rep_code || '')
    );
    await upsertInChunks('sales_reps', legacyReps, 'rep_code');
  }

  const upsertItems = dedupeByKey(
    items.map((it): Record<string, unknown> => ({ ...it, batch_id: remoteBatchId })),
    (it) => String(it.item_code || '')
  );
  await upsertInChunks('items', upsertItems, 'item_code');

  const upsertCatTargets = dedupeByKey(
    catTargets.map((ct): Record<string, unknown> => ({
      ...ct,
      sector_name: String(ct.sector_name || '').trim(),
      job_title: String(ct.job_title || '').trim(),
      employee_name: String(ct.employee_name || '').trim(),
      category_name: String(ct.category_name || '').trim(),
      batch_id: remoteBatchId,
    })),
    (ct) => `${String(ct.sector_name)}\u0000${String(ct.job_title)}\u0000${String(ct.employee_name)}\u0000${String(ct.category_name)}`
  );
  await upsertInChunks('category_targets', upsertCatTargets, 'sector_name,job_title,employee_name,category_name');
  if (batchRow.has_category_targets_sheet === 1 || upsertCatTargets.length > 0) {
    await executeWithTimeoutRetry(async () => {
      const { error } = await sb.from('category_targets').delete().neq('batch_id', remoteBatchId);
      return { data: null, error };
    });
  }

  if (entityPeriods.length > 0) {
    try {
      await insertInChunks(
        'entity_period_sectors',
        entityPeriods.map((ep) => ({
          ...ep,
          batch_id: remoteBatchId,
        }))
      );
    } catch (epErr) {
      const msg = epErr instanceof Error ? epErr.message : '';
      if (!msg.includes('جداول Supabase')) throw epErr;
    }
  }

  // 2. True Delta Sync on sales_records for overlapping months only (no full-month DELETE)
  const incSummary = parsedValidation.incrementalSummary as
    | { replacedPeriods?: unknown; addedPeriods?: unknown }
    | undefined;
  let incomingPeriods: string[] = [];
  if (incSummary) {
    const repP = Array.isArray(incSummary.replacedPeriods) ? incSummary.replacedPeriods : [];
    const addP = Array.isArray(incSummary.addedPeriods) ? incSummary.addedPeriods : [];
    incomingPeriods = Array.from(new Set([...repP, ...addP].map((p) => String(p || '').trim()).filter(Boolean)));
  }
  if (incomingPeriods.length === 0) {
    incomingPeriods = Array.from(
      new Set(sales.map((sr) => extractMonthKey(sr.billing_date as string | null | undefined)))
    ).filter(Boolean);
  }

  const validMonthPrefixes = incomingPeriods.filter((p) => /^\d{4}-\d{2}$/.test(p));
  const hasUnspecified = incomingPeriods.includes('UNSPECIFIED');
  const incomingSet = new Set(incomingPeriods);
  const incomingPeriodSales = sales
    .filter((sr) => incomingSet.has(extractMonthKey(sr.billing_date as string | null | undefined)))
    .map((sr) => ({
      ...sr,
      batch_id: remoteBatchId,
      is_return: Boolean(sr.is_return),
      composite_key: String(sr.composite_key || ''),
      occurrence_index: Number(sr.occurrence_index || 1),
      content_hash: String(sr.content_hash || ''),
    }));

  emitSyncProgress(
    {
      phase: 'fetching_existing',
      message: `جاري جلب بصمات السجلات السحابية للأشهر (${incomingPeriods.join('، ')}) للمقارنة التفاضلية...`,
      percent: 30,
      totalRows: incomingPeriodSales.length,
    },
    onProgress
  );

  const existingRemoteRows = await fetchSalesComparisonRowsForPeriods(validMonthPrefixes, hasUnspecified, (attempt) => {
    retriesCount++;
    emitSyncProgress(
      {
        phase: 'fetching_existing',
        message: `إعادة محاولة قراءة بصمات السجلات بسبب بطء الشبكة/مهلة الاستعلام (محاولة ${attempt})...`,
        percent: 35,
        retryAttempt: attempt,
      },
      onProgress
    );
  });

  emitSyncProgress(
    {
      phase: 'diffing',
      message: 'جاري مطابقة المفاتيح المركّبة وبصمة المحتوى (تحديد الجديد والمعدّل)...',
      percent: 45,
      totalRows: incomingPeriodSales.length,
    },
    onProgress
  );

  const deltaPlan = computeSalesDeltaPlan(incomingPeriodSales, existingRemoteRows);

  emitSyncProgress(
    {
      phase: 'upserting_sales',
      message:
        deltaPlan.toUpsert.length > 0
          ? `جاري رفع ${deltaPlan.toUpsert.length} سجل (${deltaPlan.newCount} جديد، ${deltaPlan.modifiedCount} معدّل) وتجاهل ${deltaPlan.unchangedCount} سجل غير متغير...`
          : `كافة السجلات (${deltaPlan.unchangedCount}) مطابقة تماماً دون تغيير.`,
      percent: 50,
      currentChunk: 0,
      totalChunks: Math.ceil(deltaPlan.toUpsert.length / 200),
      processedRows: 0,
      totalRows: deltaPlan.toUpsert.length,
      newCount: deltaPlan.newCount,
      modifiedCount: deltaPlan.modifiedCount,
      unchangedCount: deltaPlan.unchangedCount,
      deletedCount: deltaPlan.staleIds.length,
    },
    onProgress
  );

  // Sequential chunked upsert (200 rows/chunk) with retry & adaptive sub-chunking on statement timeout
  const DELTA_CHUNK_SIZE = 200;
  let chunksSent = 0;
  let processedRows = 0;
  const totalChunks = Math.ceil(deltaPlan.toUpsert.length / DELTA_CHUNK_SIZE);

  const upsertSliceAdaptive = async (
    slice: Record<string, unknown>[],
    chunkIdxLabel: number
  ): Promise<void> => {
    try {
      await executeWithTimeoutRetry(
        async () => {
          const { error } = await sb
            .from('sales_records')
            .upsert(slice, { onConflict: 'composite_key,occurrence_index' });
          return { data: null, error };
        },
        {
          maxRetries: 3,
          baseDelayMs: 800,
          onRetry: (attempt) => {
            retriesCount++;
            emitSyncProgress(
              {
                phase: 'upserting_sales',
                message: `إعادة محاولة رفع الدفعة ${chunkIdxLabel} من ${totalChunks} بسبب مهلة الاستعلام (محاولة ${attempt})...`,
                percent: Math.min(84, 50 + Math.round((processedRows / Math.max(1, deltaPlan.toUpsert.length)) * 34)),
                currentChunk: chunkIdxLabel,
                totalChunks,
                processedRows,
                totalRows: deltaPlan.toUpsert.length,
                newCount: deltaPlan.newCount,
                modifiedCount: deltaPlan.modifiedCount,
                unchangedCount: deltaPlan.unchangedCount,
                deletedCount: deltaPlan.staleIds.length,
                retryAttempt: attempt,
              },
              onProgress
            );
          },
        }
      );
      chunksSent++;
      processedRows += slice.length;
    } catch (err) {
      const errObj =
        err && typeof err === 'object'
          ? (err as { code?: string; message?: string })
          : { message: String(err) };
      if (slice.length > 50 && isRetryableSupabaseError(errObj)) {
        const mid = Math.ceil(slice.length / 2);
        await upsertSliceAdaptive(slice.slice(0, mid), chunkIdxLabel);
        await upsertSliceAdaptive(slice.slice(mid), chunkIdxLabel);
        return;
      }
      throw err;
    }
  };

  for (let i = 0; i < deltaPlan.toUpsert.length; i += DELTA_CHUNK_SIZE) {
    const chunkIndex = Math.floor(i / DELTA_CHUNK_SIZE) + 1;
    const slice = deltaPlan.toUpsert.slice(i, i + DELTA_CHUNK_SIZE);
    await upsertSliceAdaptive(slice, chunkIndex);
    emitSyncProgress(
      {
        phase: 'upserting_sales',
        message: `تمت مزامنة الدفعة ${chunkIndex} من ${totalChunks} (${processedRows} / ${deltaPlan.toUpsert.length} سجل متغير)...`,
        percent: Math.min(85, 50 + Math.round((processedRows / Math.max(1, deltaPlan.toUpsert.length)) * 35)),
        currentChunk: chunkIndex,
        totalChunks,
        processedRows,
        totalRows: deltaPlan.toUpsert.length,
        newCount: deltaPlan.newCount,
        modifiedCount: deltaPlan.modifiedCount,
        unchangedCount: deltaPlan.unchangedCount,
        deletedCount: deltaPlan.staleIds.length,
      },
      onProgress
    );
  }

  // Delete only obsolete/removed rows for the uploaded periods by PK ID in small chunks of 200
  if (deltaPlan.staleIds.length > 0) {
    const totalDelChunks = Math.ceil(deltaPlan.staleIds.length / DELTA_CHUNK_SIZE);
    for (let i = 0; i < deltaPlan.staleIds.length; i += DELTA_CHUNK_SIZE) {
      const delIdx = Math.floor(i / DELTA_CHUNK_SIZE) + 1;
      const idSlice = deltaPlan.staleIds.slice(i, i + DELTA_CHUNK_SIZE);
      emitSyncProgress(
        {
          phase: 'cleaning_stale',
          message: `تنظيف السجلات المحذوفة أو القديمة (دفعة ${delIdx} من ${totalDelChunks})...`,
          percent: 88,
          deletedCount: deltaPlan.staleIds.length,
        },
        onProgress
      );
      await executeWithTimeoutRetry(async () => {
        const { error } = await sb.from('sales_records').delete().in('id', idSlice);
        return { data: null, error };
      });
    }
  }

  emitSyncProgress(
    {
      phase: 'rehydrating',
      message: 'جاري تحديث النسخة المحلية من السحابة...',
      percent: 93,
      newCount: deltaPlan.newCount,
      modifiedCount: deltaPlan.modifiedCount,
      unchangedCount: deltaPlan.unchangedCount,
      deletedCount: deltaPlan.staleIds.length,
    },
    onProgress
  );

  await syncSupabaseToLocalDb(db, { forceBatch: true });

  const deltaSummary: SupabaseDeltaSyncSummary = {
    totalCompared: incomingPeriodSales.length,
    newCount: deltaPlan.newCount,
    modifiedCount: deltaPlan.modifiedCount,
    unchangedCount: deltaPlan.unchangedCount,
    deletedCount: deltaPlan.staleIds.length,
    chunksSent,
    retriesCount,
    periodsSynced: incomingPeriods,
  };

  emitSyncProgress(
    {
      phase: 'completed',
      message: `اكتملت المزامنة التفاضلية: ${deltaPlan.newCount} جديد، ${deltaPlan.modifiedCount} معدّل، ${deltaPlan.unchangedCount} غير متغير.`,
      percent: 100,
      newCount: deltaPlan.newCount,
      modifiedCount: deltaPlan.modifiedCount,
      unchangedCount: deltaPlan.unchangedCount,
      deletedCount: deltaPlan.staleIds.length,
    },
    onProgress
  );

  return {
    batch: {
      id: remoteBatchId,
      batchUuid: batchRow.batch_uuid,
      filename: batchRow.filename,
      importedByName: batchRow.imported_by_name,
      status: 'active',
      vf05nCount: batchRow.vf05n_count,
      vf05nSalesTotal: batchRow.vf05n_sales_total,
      vf05nNetSalesTotal: batchRow.vf05n_net_sales_total ?? 0,
      vf05nTaxTotal: batchRow.vf05n_tax_total,
      zsalesCount: batchRow.zsales_count,
      zsalesSalesTotal: batchRow.zsales_sales_total,
      zsalesNetSalesTotal: batchRow.zsales_net_sales_total ?? 0,
      zsalesTaxTotal: batchRow.zsales_tax_total,
      unlinkedBranchCount: batchRow.unlinked_branch_count,
      unlinkedSectorCount: batchRow.unlinked_sector_count,
      createdAt: batchRow.created_at,
    },
    deltaSummary,
  };
}

export async function supabaseListImportBatches(): Promise<ImportBatchHistoryItem[]> {
  const sb = getSupabaseClient();
  const { data, error } = await sb.from('import_batches').select('*').order('id', { ascending: false });
  if (error) throw formatSupabaseError(error, 'تعذر تحميل سجل الاستيراد');
  return ((data || []) as Array<{
    id: number;
    batch_uuid: string;
    filename: string;
    imported_by_name: string;
    status: 'active' | 'archived';
    vf05n_count: number;
    vf05n_sales_total: number;
    vf05n_net_sales_total?: number;
    vf05n_tax_total: number;
    zsales_count: number;
    zsales_sales_total: number;
    zsales_net_sales_total?: number;
    zsales_tax_total: number;
    unlinked_branch_count: number;
    unlinked_sector_count: number;
    created_at: string;
  }>).map((r) => ({
    id: Number(r.id),
    batchUuid: r.batch_uuid,
    filename: r.filename,
    importedByName: r.imported_by_name,
    status: r.status,
    vf05nCount: r.vf05n_count,
    vf05nSalesTotal: r.vf05n_sales_total,
    vf05nNetSalesTotal: r.vf05n_net_sales_total ?? 0,
    vf05nTaxTotal: r.vf05n_tax_total,
    zsalesCount: r.zsales_count,
    zsalesSalesTotal: r.zsales_sales_total,
    zsalesNetSalesTotal: r.zsales_net_sales_total ?? 0,
    zsalesTaxTotal: r.zsales_tax_total,
    unlinkedBranchCount: r.unlinked_branch_count,
    unlinkedSectorCount: r.unlinked_sector_count,
    createdAt: r.created_at,
  }));
}

export async function supabaseRollbackToBatch(db: Database.Database, batchId: number): Promise<ImportBatchHistoryItem> {
  const sb = getSupabaseClient();
  const { data: target, error: findErr } = await sb.from('import_batches').select('*').eq('id', batchId).maybeSingle();
  if (findErr) throw formatSupabaseError(findErr, 'تعذر العثور على النسخة');
  if (!target) throw new Error('النسخة المحددة غير موجودة');

  const { error: archErr } = await sb.from('import_batches').update({ status: 'archived' }).eq('status', 'active');
  if (archErr) throw formatSupabaseError(archErr, 'تعذر تحديث حالة النسخ');

  const { error: actErr } = await sb.from('import_batches').update({ status: 'active' }).eq('id', batchId);
  if (actErr) throw formatSupabaseError(actErr, 'تعذر تفعيل النسخة المحددة');

  await syncSupabaseToLocalDb(db, { forceBatch: true });

  const r = target as {
    id: number;
    batch_uuid: string;
    filename: string;
    imported_by_name: string;
    vf05n_count: number;
    vf05n_sales_total: number;
    vf05n_net_sales_total?: number;
    vf05n_tax_total: number;
    zsales_count: number;
    zsales_sales_total: number;
    zsales_net_sales_total?: number;
    zsales_tax_total: number;
    unlinked_branch_count: number;
    unlinked_sector_count: number;
    created_at: string;
  };
  return {
    id: Number(r.id),
    batchUuid: r.batch_uuid,
    filename: r.filename,
    importedByName: r.imported_by_name,
    status: 'active',
    vf05nCount: r.vf05n_count,
    vf05nSalesTotal: r.vf05n_sales_total,
    vf05nNetSalesTotal: r.vf05n_net_sales_total ?? 0,
    vf05nTaxTotal: r.vf05n_tax_total,
    zsalesCount: r.zsales_count,
    zsalesSalesTotal: r.zsales_sales_total,
    zsalesNetSalesTotal: r.zsales_net_sales_total ?? 0,
    zsalesTaxTotal: r.zsales_tax_total,
    unlinkedBranchCount: r.unlinked_branch_count,
    unlinkedSectorCount: r.unlinked_sector_count,
    createdAt: r.created_at,
  };
}

export async function supabaseSyncItemCategoryTargetsFromDb(db: Database.Database): Promise<void> {
  const sb = getSupabaseClient();
  const rows = db
    .prepare(`SELECT target_key, sector_name, job_title, employee_name, category_name, period_key, target_value, updated_at FROM item_category_targets`)
    .all() as Array<{
    target_key: string;
    sector_name: string;
    job_title: string;
    employee_name: string;
    category_name: string;
    period_key: string;
    target_value: number;
    updated_at: string;
  }>;
  if (rows.length === 0) return;
  for (let i = 0; i < rows.length; i += 300) {
    const slice = rows.slice(i, i + 300);
    const { error } = await sb.from('item_category_targets').upsert(slice, { onConflict: 'target_key' });
    if (error) {
      const errMsg = String(error.message || '').toLowerCase();
      if (errMsg.includes('period_key') || String((error as { code?: string }).code || '') === '42703') {
        const legacySlice = slice.map(({ period_key: _pk, ...rest }) => rest);
        const { error: legacyErr } = await sb.from('item_category_targets').upsert(legacySlice, { onConflict: 'target_key' });
        if (legacyErr) throw formatSupabaseError(legacyErr, 'تعذر مزامنة أهداف الفئات مع Supabase');
      } else {
        throw formatSupabaseError(error, 'تعذر مزامنة أهداف الفئات مع Supabase');
      }
    }
  }
}

export async function supabaseUpsertRepManualTargetsFromDb(
  db: Database.Database,
  repCodes?: string[],
  periodKey?: string
): Promise<void> {
  const sb = getSupabaseClient();
  let cleanPeriod = '';
  if (periodKey !== undefined) {
    cleanPeriod = String(periodKey || '').trim();
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(cleanPeriod)) {
      throw new Error(
        'لا يمكن مزامنة الأهداف اليدوية بدون تحديد شهر صريح (period_key بصيغة YYYY-MM).'
      );
    }
  }
  const allRows = (
    cleanPeriod
      ? db
          .prepare(
            `SELECT rep_code, period_key, rep_name, sector_name, target_value, updated_at
             FROM rep_manual_targets
             WHERE period_key = ?`
          )
          .all(cleanPeriod)
      : db
          .prepare(
            `SELECT rep_code, period_key, rep_name, sector_name, target_value, updated_at
             FROM rep_manual_targets`
          )
          .all()
  ) as Array<{
    rep_code: string;
    period_key: string;
    rep_name: string;
    sector_name: string;
    target_value: number;
    updated_at: string;
  }>;
  const codeSet = repCodes && repCodes.length > 0 ? new Set(repCodes) : null;
  const rows = codeSet ? allRows.filter((r) => codeSet.has(r.rep_code)) : allRows;
  if (rows.length === 0) return;
  for (let i = 0; i < rows.length; i += 300) {
    const slice = rows.slice(i, i + 300);
    const missingPeriod = slice.find((r) => !/^\d{4}-\d{2}$/.test(String(r.period_key || '').trim()));
    if (missingPeriod) {
      throw new Error(
        `لا يمكن مزامنة هدف المندوب (${missingPeriod.rep_code}) بدون تحديد شهر صريح (period_key بصيغة YYYY-MM).`
      );
    }
    const { error } = await sb.from('rep_manual_targets').upsert(slice, { onConflict: 'rep_code,period_key' });
    if (error) {
      const errMsg = String(error.message || '').toLowerCase();
      const errCode = String((error as { code?: string }).code || '');
      if (errMsg.includes('period_key') || errMsg.includes('on conflict') || errCode === '42703' || errCode === '42P10') {
        throw new Error(
          'تم إيقاف المسار القديم للمزامنة (onConflict: rep_code بدون period_key). يرجى تحديث مخطط قاعدة البيانات في Supabase لتفعيل العزل الشهري (UNIQUE(rep_code, period_key)).'
        );
      }
      throw formatSupabaseError(error, 'تعذر حفظ الأهداف اليدوية للمناديب في Supabase');
    }
  }
}

export async function supabaseSaveRepTargetMode(mode: RepTargetMode): Promise<void> {
  const sb = getSupabaseClient();
  const { error } = await sb.from('app_settings').upsert(
    {
      setting_key: 'rep_target_mode',
      setting_value: mode === 'manual' ? 'manual' : 'auto',
      updated_at: new Date().toISOString(),
    },
    { onConflict: 'setting_key' }
  );
  if (error) throw formatSupabaseError(error, 'تعذر حفظ وضع أهداف المناديب في Supabase');
}

export async function supabaseSaveCommissionRules(rules: CommissionRulesConfig): Promise<void> {
  const sb = getSupabaseClient();
  const { error } = await sb.from('app_settings').upsert(
    {
      setting_key: 'commission_rules',
      setting_value: JSON.stringify(rules),
      updated_at: rules.updatedAt || new Date().toISOString(),
    },
    { onConflict: 'setting_key' }
  );
  if (error) throw formatSupabaseError(error, 'تعذر حفظ قواعد العمولات في Supabase');
}

export async function supabaseSaveDepartmentManagerRules(rules: DepartmentManagerRule[]): Promise<void> {
  const sb = getSupabaseClient();
  const { error } = await sb.from('app_settings').upsert(
    {
      setting_key: 'department_manager_rules',
      setting_value: JSON.stringify(rules),
      updated_at: new Date().toISOString(),
    },
    { onConflict: 'setting_key' }
  );
  if (error) throw formatSupabaseError(error, 'تعذر حفظ قواعد مديري الإدارات في Supabase');
}

export async function supabaseCreateCompetition(
  db: Database.Database,
  createdById: number,
  name: string,
  items: Array<{ sector?: string; itemCode: string; itemName: string; equivalentFactor: number; itemGroup?: 0 | 1 | 2 }>,
  labels?: {
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: Record<string, { group1Label?: string; group2Label?: string }>;
  }
): Promise<number> {
  const sb = getSupabaseClient();
  const now = new Date().toISOString();
  const { data: comp, error } = await sb
    .from('competitions')
    .insert({
      name,
      is_active: true,
      group1_label: String(labels?.group1Label || '').trim(),
      group2_label: String(labels?.group2Label || '').trim(),
      sector_group_labels: labels?.sectorGroupLabels ?? {},
      created_by_id: createdById,
      created_at: now,
      updated_at: now,
    })
    .select('id')
    .single();
  if (error) throw formatSupabaseError(error, 'تعذر إنشاء المسابقة في Supabase');
  const compId = Number((comp as { id: number }).id);
  if (items.length > 0) {
    const { error: itemErr } = await sb.from('competition_items').insert(
      items.map((it) => ({
        competition_id: compId,
        sector: String(it.sector || '').trim(),
        item_code: it.itemCode,
        item_name: it.itemName,
        equivalent_factor: it.equivalentFactor,
        item_group: it.itemGroup === 1 || it.itemGroup === 2 ? it.itemGroup : 0,
      }))
    );
    if (itemErr) throw formatSupabaseError(itemErr, 'تعذر حفظ أصناف المسابقة في Supabase');
  }
  await syncSupabaseToLocalDb(db);
  return compId;
}

export async function supabaseUpdateCompetition(
  db: Database.Database,
  compId: number,
  patch: {
    name?: string;
    isActive?: boolean;
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: Record<string, { group1Label?: string; group2Label?: string }>;
    sectorScope?: string;
    items?: Array<{ sector?: string; itemCode: string; itemName: string; equivalentFactor: number; itemGroup?: 0 | 1 | 2 }>;
  }
): Promise<void> {
  const sb = getSupabaseClient();
  const updateObj: Record<string, unknown> = { updated_at: new Date().toISOString() };
  if (patch.name !== undefined) updateObj.name = patch.name;
  if (patch.isActive !== undefined) updateObj.is_active = patch.isActive;
  if (patch.group1Label !== undefined) updateObj.group1_label = String(patch.group1Label || '').trim();
  if (patch.group2Label !== undefined) updateObj.group2_label = String(patch.group2Label || '').trim();
  if (patch.sectorGroupLabels !== undefined) updateObj.sector_group_labels = patch.sectorGroupLabels ?? {};
  const { error } = await sb.from('competitions').update(updateObj).eq('id', compId);
  if (error) throw formatSupabaseError(error, 'تعذر تحديث المسابقة في Supabase');

  if (patch.items !== undefined) {
    const hasScopedSector = patch.sectorScope !== undefined;
    const pSector = hasScopedSector ? String(patch.sectorScope || '').trim() : null;
    const rpcItems = patch.items.map((it) => ({
      sector: hasScopedSector ? pSector : String(it.sector || '').trim(),
      item_code: it.itemCode,
      item_name: it.itemName,
      equivalent_factor: it.equivalentFactor,
      item_group: it.itemGroup === 1 || it.itemGroup === 2 ? it.itemGroup : 0,
    }));

    const { error: rpcErr } = await sb.rpc('replace_competition_items', {
      p_comp_id: compId,
      p_sector: pSector,
      p_items: rpcItems,
    });
    if (rpcErr) {
      const rpcCode = String((rpcErr as { code?: string }).code || '');
      const rpcMsg = String(rpcErr.message || '').toLowerCase();
      if (rpcCode === 'PGRST202' || rpcCode === '42883' || rpcMsg.includes('replace_competition_items')) {
        let delQuery = sb.from('competition_items').delete().eq('competition_id', compId);
        if (hasScopedSector) {
          delQuery = delQuery.eq('sector', pSector!);
        }
        const { error: delErr } = await delQuery;
        if (delErr) throw formatSupabaseError(delErr, 'تعذر تحديث أصناف المسابقة');
        if (rpcItems.length > 0) {
          const { error: insErr } = await sb.from('competition_items').insert(
            rpcItems.map((it) => ({
              competition_id: compId,
              sector: String(it.sector || '').trim(),
              item_code: it.item_code,
              item_name: it.item_name,
              equivalent_factor: it.equivalent_factor,
              item_group: it.item_group,
            }))
          );
          if (insErr) throw formatSupabaseError(insErr, 'تعذر حفظ أصناف المسابقة الجديدة');
        }
      } else {
        throw formatSupabaseError(rpcErr, 'تعذر حفظ أصناف المسابقة في Supabase');
      }
    }
  }
  await syncSupabaseToLocalDb(db);
}

export async function supabaseDeleteCompetition(db: Database.Database, compId: number): Promise<void> {
  const sb = getSupabaseClient();
  const { error } = await sb.from('competitions').delete().eq('id', compId);
  if (error) throw formatSupabaseError(error, 'تعذر حذف المسابقة من Supabase');
  await syncSupabaseToLocalDb(db);
}

export async function supabaseSyncCompetitionTargetsFromDb(
  db: Database.Database,
  compId: number,
  onlyKeys?: string[]
): Promise<void> {
  const sb = getSupabaseClient();
  type TargetSyncRow = {
    competition_id: number;
    participant_key: string;
    target_qty: number;
    industrial_target_qty: number;
    commercial_target_qty: number;
  };
  let rows: TargetSyncRow[] = [];
  if (onlyKeys !== undefined) {
    const cleanKeys = Array.from(new Set(onlyKeys.map((k) => String(k || '').trim()).filter(Boolean)));
    if (cleanKeys.length === 0) return;
    for (let i = 0; i < cleanKeys.length; i += 300) {
      const keySlice = cleanKeys.slice(i, i + 300);
      const placeholders = keySlice.map(() => '?').join(', ');
      const chunk = db
        .prepare(
          `SELECT competition_id, participant_key, target_qty, industrial_target_qty, commercial_target_qty
           FROM competition_targets
           WHERE competition_id = ? AND participant_key IN (${placeholders})`
        )
        .all(compId, ...keySlice) as TargetSyncRow[];
      rows.push(...chunk);
    }
  } else {
    rows = db
      .prepare(`SELECT competition_id, participant_key, target_qty, industrial_target_qty, commercial_target_qty FROM competition_targets WHERE competition_id = ?`)
      .all(compId) as TargetSyncRow[];
  }
  if (rows.length === 0) return;
  for (let i = 0; i < rows.length; i += 300) {
    const slice = rows.slice(i, i + 300);
    const { error } = await sb.from('competition_targets').upsert(slice, { onConflict: 'competition_id,participant_key' });
    if (error) throw formatSupabaseError(error, 'تعذر مزامنة أهداف المسابقة مع Supabase');
  }
}

export async function supabaseInsertRuntimeError(err: {
  kind: string;
  tabName: string;
  message: string;
  stack: string;
  sourceUrl: string;
  lineNo: number;
  colNo: number;
  userId: number | null;
  username: string;
  occurredAt: string;
}): Promise<void> {
  const sb = getSupabaseClient();
  await sb.from('runtime_error_logs').insert({
    kind: err.kind,
    tab_name: err.tabName,
    message: err.message,
    stack: err.stack,
    source_url: err.sourceUrl,
    line_no: err.lineNo,
    col_no: err.colNo,
    user_id: err.userId,
    username: err.username,
    resolved: false,
    ai_analysis: '',
    occurred_at: err.occurredAt,
  });
}
