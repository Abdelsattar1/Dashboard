import {
  getDynamicActiveSectors,
  handleCommitImport,
  handleGenerateImportTemplate,
  handleGetBranchesAnalytics,
  handleGetCommissionRules,
  handleGetCommissions,
  handleGetDashboard,
  handleGetDepartmentManagerRules,
  handleGetImportHistory,
  handleGetItemsAnalytics,
  handleGetRepsAnalytics,
  handleGetReturnsBonus,
  handleGetSectors,
  handleGetSectorsAnalytics,
  handleGetTimeline,
  handleGetTransactions,
  handlePutCommissionRules,
  handlePutDepartmentManagerRules,
  handlePutItemCategoryTargets,
  handlePutRepManualTargets,
  handlePutRepTargetMode,
  handleRollbackImport,
  handleValidateImport,
  HandlerHttpError,
  hasAllSectorsMarker,
  parseStrictUserRole,
  sanitizeSectorsInput,
} from '../../core/handlers/index.ts';
import type {
  ItemCategoryTargetInput,
  RepManualTargetInput,
} from '../../server/analytics-engine.ts';
import {
  createCompetition,
  DEFAULT_COMP_GROUP1_LABEL,
  DEFAULT_COMP_GROUP2_LABEL,
  deleteCompetition,
  getAvailableCatalogItems,
  getCompetitionAnalytics,
  listCompetitions,
  saveCompetitionTargets,
  toStoredCompetitionGroupLabel,
  updateCompetition,
  type CompetitionItemInput,
  type CompetitionTargetInput,
} from '../../server/competitions-engine.ts';
import {
  executeAutoFix,
  recordRuntimeError,
  rollbackAutoFix,
  runSmartAudit,
} from '../../server/smart-audit-core.ts';
import { normalizeSectorQueryInput } from './sector-filter.ts';
import type {
  AutoFixActionType,
  CompetitionSectorGroupLabels,
  SalesSource,
  UserProfile,
  UserRole,
} from '../types/bi.ts';
import {
  clearActiveSupabaseSession,
  hasAnyAdminAccountClient,
  hashPasswordClient,
  issueClientSessionToken,
  mapClientUserRow,
  resolveClientSessionUser,
  setActiveSupabaseSession,
  verifyPasswordClient,
  type ClientDbUserRow,
} from './client-auth.ts';
import { exportClientDbBytes, getClientDb, persistClientDb } from './client-db.ts';
import { AuthorizationError } from './errors.ts';
import {
  getLastSupabaseSyncProgressAt,
  getLastSupabaseSyncStage,
  isSupabaseConfigured,
  supabaseAdminListProfiles,
  supabaseAdminUpdateProfile,
  supabaseChangeOwnPassword,
  supabaseCreateCompetition,
  supabaseDeleteCompetition,
  supabaseGetCurrentSession,
  supabaseInsertRuntimeError,
  supabaseListAvailableSectors,
  supabaseListImportBatches,
  supabasePushCommittedBatch,
  supabaseRollbackToBatch,
  supabaseSaveCommissionRules,
  supabaseSaveDepartmentManagerRules,
  supabaseSaveRepTargetMode,
  supabaseSignInWithPassword,
  supabaseSyncCompetitionTargetsFromDb,
  supabaseSyncItemCategoryTargetsFromDb,
  supabaseTestConnection,
  supabaseUpdateCompetition,
  supabaseUpsertRepManualTargetsFromDb,
  syncSupabaseToLocalDb,
} from './supabase-sync.ts';
import type Database from 'better-sqlite3';

export class ClientHttpError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

function runSharedHandler<R>(fn: () => R): R {
  try {
    return fn();
  } catch (err) {
    if (err instanceof HandlerHttpError) {
      throw new ClientHttpError(err.status, err.message);
    }
    throw err;
  }
}

const ALLOWED_AUTOFIX_ACTIONS = new Set<AutoFixActionType>([
  'FIX_NON_FINITE_NUMBERS',
  'FIX_DUPLICATE_BRANCH_RECORDS',
  'FIX_DUPLICATE_ITEM_CATALOG',
  'FIX_SYNC_COMPETITION_TARGET_TOTALS',
  'FIX_CANONICALIZE_TARGETS_AND_SCOPES',
  'FIX_RESOLVE_RUNTIME_ERRORS',
]);

function parseJsonBody<T>(body: BodyInit | null | undefined): T {
  if (!body) return {} as T;
  if (typeof body === 'string') {
    return JSON.parse(body) as T;
  }
  return {} as T;
}

function requireUser(user: UserProfile | null): UserProfile {
  if (!user) {
    throw new ClientHttpError(401, 'مطلوب تسجيل الدخول للوصول إلى هذه البيانات');
  }
  return user;
}

function requireAdminUser(user: UserProfile | null): UserProfile {
  const u = requireUser(user);
  if (u.role !== 'admin') {
    throw new ClientHttpError(403, 'هذه العملية متاحة لمدير النظام (Admin) فقط');
  }
  return u;
}

function requireTargetEditorUser(user: UserProfile | null): UserProfile {
  const u = requireUser(user);
  if (u.role !== 'admin' && u.role !== 'sector_manager') {
    throw new ClientHttpError(403, 'تعديل الأهداف متاح للأدمن ومدير القطاع أو الإدارة فقط');
  }
  return u;
}

const CLOUD_SYNC_THROTTLE_MS = 15_000;
const CLOUD_SYNC_TIMEOUT_MS = 45_000; // Inactivity/stall timeout when no new rows/pages arrive
const CLOUD_SYNC_MAX_DURATION_MS = 420_000; // Absolute 7-minute safety ceiling for very large batches
let lastCloudSyncAt = 0;
let cloudSyncInFlight: Promise<void> | null = null;
let cloudSyncAbortController: AbortController | null = null;

function buildCloudSyncTimeoutError(): Error {
  const stage = getLastSupabaseSyncStage();
  const detail = stage ? ` (آخر مرحلة: ${stage})` : '';
  return new Error(
    `انتهت مهلة مزامنة البيانات مع Supabase${detail}. يرجى التحقق من الاتصال أو سياسات RLS وإعادة المحاولة.`
  );
}

/**
 * Resolves when `promise` settles, or rejects only if NO forward sync progress
 * occurs for `stallTimeoutMs` OR total elapsed time exceeds `maxDurationMs`.
 */
function raceSyncWithProgressWatchdog<T>(
  promise: Promise<T>,
  stallTimeoutMs: number,
  maxDurationMs: number,
  onTimeout?: () => void
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const startedAt = Date.now();
    let settled = false;
    const interval = setInterval(() => {
      if (settled) return;
      const now = Date.now();
      const lastProgress = Math.max(startedAt, getLastSupabaseSyncProgressAt());
      if (now - lastProgress >= stallTimeoutMs || now - startedAt >= maxDurationMs) {
        settled = true;
        clearInterval(interval);
        onTimeout?.();
        reject(buildCloudSyncTimeoutError());
      }
    }, 2_000);
    promise.then(
      (val) => {
        if (settled) return;
        settled = true;
        clearInterval(interval);
        resolve(val);
      },
      (err) => {
        if (settled) return;
        settled = true;
        clearInterval(interval);
        reject(err);
      }
    );
  });
}

async function ensureCloudSynced(
  db: Database.Database,
  opts?: { force?: boolean; forceBatch?: boolean; user?: UserProfile | null }
): Promise<void> {
  if (!isSupabaseConfigured()) return;
  const now = Date.now();
  if (!opts?.force && !opts?.forceBatch && now - lastCloudSyncAt < CLOUD_SYNC_THROTTLE_MS) {
    return;
  }
  if (cloudSyncInFlight) {
    await raceSyncWithProgressWatchdog(cloudSyncInFlight, CLOUD_SYNC_TIMEOUT_MS, CLOUD_SYNC_MAX_DURATION_MS);
    return;
  }
  const controller = new AbortController();
  cloudSyncAbortController = controller;
  const syncPromise = (async () => {
    try {
      const u = opts?.user ?? null;
      const res = await raceSyncWithProgressWatchdog(
        syncSupabaseToLocalDb(db, {
          forceBatch: opts?.forceBatch,
          isAdmin: u ? u.role === 'admin' : undefined,
          authorizedSectors: u ? u.allowedSectors : undefined,
          signal: controller.signal,
        }),
        CLOUD_SYNC_TIMEOUT_MS,
        CLOUD_SYNC_MAX_DURATION_MS,
        () => controller.abort()
      );
      lastCloudSyncAt = Date.now();
      if (res?.batchHydrated || res?.batchCleared) {
        // Persist hydrated batch to IndexedDB so subsequent reloads skip re-downloading all sales_records
        void persistClientDb().catch((err) => {
          console.warn('[Client DB] Failed to persist hydrated cloud batch:', err);
        });
      }
    } finally {
      if (cloudSyncAbortController === controller) {
        cloudSyncAbortController = null;
      }
      cloudSyncInFlight = null;
    }
  })();
  cloudSyncInFlight = syncPromise;
  await syncPromise;
}

export async function handleClientApiRequest<T>(
  rawUrl: string,
  options: RequestInit = {},
  authToken: string | null
): Promise<T> {
  const db = await getClientDb();
  const useSupabase = isSupabaseConfigured();

  const parsedUrl = new URL(rawUrl, 'http://localhost');
  const pathname = parsedUrl.pathname;
  const searchParams = parsedUrl.searchParams;
  const method = (options.method || 'GET').toUpperCase();

  // ==================== HEALTH & AUTH ====================
  if (pathname === '/api/health' && method === 'GET') {
    return { status: 'ok', mode: useSupabase ? 'supabase' : 'client' } as T;
  }

  if (pathname === '/api/auth/status' && method === 'GET') {
    if (useSupabase) {
      return {
        needsSetup: false,
        hasEnvPasscode: false,
        clientMode: true,
        supabaseConfigured: true,
        authProvider: 'supabase',
      } as T;
    }

    return {
      needsSetup: !hasAnyAdminAccountClient(db),
      hasEnvPasscode: false,
      clientMode: true,
      supabaseConfigured: false,
      authProvider: 'local',
    } as T;
  }

  if (pathname === '/api/auth/setup-admin' && method === 'POST') {
    const { username, fullName, email, password } = parseJsonBody<{
      username?: string;
      fullName?: string;
      email?: string;
      password?: string;
    }>(options.body);

    const cleanUsername = String(username || '').trim().toLowerCase();
    const cleanName = String(fullName || '').trim();
    const cleanPass = String(password || '');

    if (!cleanUsername || cleanUsername.length < 3) {
      throw new ClientHttpError(400, 'يجب أن يكون اسم المستخدم 3 أحرف على الأقل');
    }
    if (!cleanName) {
      throw new ClientHttpError(400, 'يرجى إدخال الاسم الكامل');
    }
    if (cleanPass.length < 8) {
      throw new ClientHttpError(400, 'يجب أن تكون كلمة المرور 8 أحرف على الأقل');
    }

    const pwHash = await hashPasswordClient(cleanPass);

    if (useSupabase) {
      throw new ClientHttpError(
        403,
        'تم إيقاف إنشاء حساب المدير مباشرة من المتصفح على Supabase لحماية جدول المستخدمين. استخدم بوابة الخادم (Server API) أو Supabase Auth.'
      );
    }

    if (hasAnyAdminAccountClient(db)) {
      throw new ClientHttpError(403, 'تم إعداد حساب مدير النظام مسبقًا. يرجى تسجيل الدخول.');
    }

    const now = new Date().toISOString();
    const resInsert = db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (?, ?, ?, 'admin', ?, ?, 0, 1, ?)`
      )
      .run(
        cleanUsername,
        cleanName,
        email ? String(email).trim() : null,
        JSON.stringify(['ALL']),
        pwHash,
        now
      );

    await persistClientDb();
    const createdRow = db
      .prepare('SELECT * FROM users WHERE id = ?')
      .get(Number(resInsert.lastInsertRowid)) as ClientDbUserRow;
    const profile = mapClientUserRow(createdRow);
    const token = issueClientSessionToken(profile.id);
    return { token, user: profile } as T;
  }

  if (pathname === '/api/auth/login' && method === 'POST') {
    const { username, email, password } = parseJsonBody<{
      username?: string;
      email?: string;
      password?: string;
    }>(options.body);
    const cleanEmailOrUser = String(email || username || '').trim().toLowerCase();
    const cleanPass = String(password || '');

    if (!cleanEmailOrUser || !cleanPass) {
      throw new ClientHttpError(
        400,
        useSupabase
          ? 'يرجى إدخال البريد الإلكتروني وكلمة المرور'
          : 'يرجى إدخال اسم المستخدم وكلمة المرور'
      );
    }

    if (useSupabase) {
      try {
        const { accessToken, user } = await supabaseSignInWithPassword(cleanEmailOrUser, cleanPass);
        setActiveSupabaseSession(accessToken, user);
        // Reset throttle so the initial dashboard load executes a single guarded sync with timeout & error UI
        lastCloudSyncAt = 0;
        return { token: accessToken, user } as T;
      } catch (err) {
        if (err instanceof ClientHttpError) throw err;
        throw new ClientHttpError(401, err instanceof Error ? err.message : 'تعذر تسجيل الدخول عبر Supabase Auth');
      }
    }

    const row = db
      .prepare('SELECT * FROM users WHERE lower(username) = ?')
      .get(cleanEmailOrUser) as ClientDbUserRow | undefined;

    if (!row || row.is_active !== 1) {
      throw new ClientHttpError(401, 'بيانات الدخول غير صحيحة أو الحساب غير مفعل');
    }

    const ok = await verifyPasswordClient(cleanPass, row.password_hash);
    if (!ok) {
      throw new ClientHttpError(401, 'بيانات الدخول غير صحيحة');
    }

    const profile = mapClientUserRow(row);
    const token = issueClientSessionToken(profile.id);
    return { token, user: profile } as T;
  }

  let currentUser = resolveClientSessionUser(db, authToken);
  if (useSupabase && !currentUser) {
    const activeSess = await supabaseGetCurrentSession();
    if (activeSess) {
      setActiveSupabaseSession(activeSess.accessToken, activeSess.user);
      currentUser = activeSess.user;
    }
  }

  if (
    useSupabase &&
    currentUser &&
    method === 'GET' &&
    !pathname.startsWith('/api/admin/supabase-status') &&
    !pathname.startsWith('/api/auth/') &&
    pathname !== '/api/sectors'
  ) {
    await ensureCloudSynced(db, { user: currentUser });
  }

  if (pathname === '/api/auth/me' && method === 'GET') {
    if (useSupabase) {
      const activeSess = await supabaseGetCurrentSession();
      if (!activeSess) {
        clearActiveSupabaseSession(authToken);
        throw new ClientHttpError(401, 'انتهت صلاحية الجلسة. يرجى تسجيل الدخول مرة أخرى.');
      }
      setActiveSupabaseSession(activeSess.accessToken, activeSess.user);
      return { user: activeSess.user } as T;
    }
    const u = requireUser(currentUser);
    return { user: u } as T;
  }

  if (pathname === '/api/auth/change-password' && method === 'POST') {
    const u = requireUser(currentUser);
    const { currentPassword, newPassword } = parseJsonBody<{ currentPassword?: string; newPassword?: string }>(
      options.body
    );
    if (!newPassword || newPassword.length < 8) {
      throw new ClientHttpError(400, 'كلمة المرور الجديدة يجب أن لا تقل عن 8 أحرف');
    }
    if (useSupabase) {
      await supabaseChangeOwnPassword(newPassword);
      return { success: true, user: u } as T;
    }
    const row = db.prepare('SELECT * FROM users WHERE id = ?').get(u.id) as ClientDbUserRow | undefined;
    if (!row || !(await verifyPasswordClient(String(currentPassword || ''), row.password_hash))) {
      throw new ClientHttpError(400, 'كلمة المرور الحالية غير صحيحة');
    }
    if (row.must_change_password === 1 && String(currentPassword || '') === newPassword) {
      throw new ClientHttpError(400, 'كلمة المرور الجديدة يجب أن تختلف عن كلمة المرور المبدئية');
    }
    const nextHash = await hashPasswordClient(newPassword);
    db.prepare('UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?').run(nextHash, u.id);
    await persistClientDb();
    const updated = db
      .prepare(
        `SELECT id, username, full_name, email, role, allowed_sectors, must_change_password, is_active, created_at
         FROM users WHERE id = ?`
      )
      .get(u.id) as Omit<ClientDbUserRow, 'password_hash'>;
    return { success: true, user: mapClientUserRow(updated) } as T;
  }

  // ==================== ANALYTICS ====================
  const ctx = { db, user: currentUser };
  const extractClientSector = () => {
    const secAll = searchParams.getAll('sector');
    const secsAll = searchParams.getAll('sectors');
    return normalizeSectorQueryInput(
      secAll.length > 0 ? secAll : undefined,
      secsAll.length > 0 ? secsAll : undefined
    );
  };
  const extractAnalyticsInput = () => ({
    source: searchParams.get('source') as SalesSource | null,
    startDate: searchParams.get('startDate')?.trim() || undefined,
    endDate: searchParams.get('endDate')?.trim() || undefined,
    sector: extractClientSector(),
  });

  if (pathname === '/api/analytics/dashboard' && method === 'GET') {
    return runSharedHandler(() => handleGetDashboard(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/sectors' && method === 'GET') {
    return runSharedHandler(() => handleGetSectorsAnalytics(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/branches' && method === 'GET') {
    return runSharedHandler(() => handleGetBranchesAnalytics(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/reps' && method === 'GET') {
    return runSharedHandler(() =>
      handleGetRepsAnalytics(ctx, {
        ...extractAnalyticsInput(),
        targetMode: searchParams.get('targetMode'),
      })
    ) as T;
  }

  if (pathname === '/api/analytics/reps/target-mode' && method === 'PUT') {
    const body = parseJsonBody<{ targetMode?: string }>(options.body);
    const result = runSharedHandler(() => handlePutRepTargetMode(ctx, body));
    if (useSupabase) {
      await supabaseSaveRepTargetMode(result.targetMode);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
  }

  if (pathname === '/api/analytics/reps/manual-targets' && method === 'PUT') {
    const body = parseJsonBody<{
      targets?: RepManualTargetInput[];
      startDate?: string;
      endDate?: string;
      periodKey?: string;
    }>(options.body);
    const { savedCodes } = runSharedHandler(() => handlePutRepManualTargets(ctx, body));
    if (useSupabase) {
      await supabaseUpsertRepManualTargetsFromDb(db, savedCodes);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return { success: true } as T;
  }

  if (pathname === '/api/analytics/items' && method === 'GET') {
    return runSharedHandler(() =>
      handleGetItemsAnalytics(ctx, {
        ...extractAnalyticsInput(),
        jobTitle: searchParams.get('jobTitle')?.trim() || undefined,
      })
    ) as T;
  }

  if (pathname === '/api/analytics/item-category-targets' && method === 'PUT') {
    const body = parseJsonBody<{
      targets?: ItemCategoryTargetInput[];
      startDate?: string;
      endDate?: string;
      periodKey?: string;
    }>(options.body);
    const result = runSharedHandler(() => handlePutItemCategoryTargets(ctx, body));
    if (useSupabase) {
      await supabaseSyncItemCategoryTargetsFromDb(db);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
  }

  if (pathname === '/api/analytics/timeline' && method === 'GET') {
    return runSharedHandler(() => handleGetTimeline(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/transactions' && method === 'GET') {
    const exportAllRaw = searchParams.get('exportAll');
    return runSharedHandler(() =>
      handleGetTransactions(ctx, {
        ...extractAnalyticsInput(),
        search: searchParams.get('search') || undefined,
        linkStatus: searchParams.get('linkStatus'),
        page: Number(searchParams.get('page') || 1),
        pageSize: Number(searchParams.get('pageSize') || 50),
        exportAll: exportAllRaw === '1' || exportAllRaw === 'true',
      })
    ) as T;
  }

  if (pathname === '/api/analytics/returns-bonus' && method === 'GET') {
    return runSharedHandler(() => handleGetReturnsBonus(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/commissions' && method === 'GET') {
    return runSharedHandler(() => handleGetCommissions(ctx, extractAnalyticsInput())) as T;
  }

  if (pathname === '/api/analytics/commission-rules' && method === 'GET') {
    return runSharedHandler(() => handleGetCommissionRules(ctx)) as T;
  }

  if (pathname === '/api/analytics/commission-rules' && method === 'PUT') {
    const body = parseJsonBody<{ rules?: unknown }>(options.body);
    const result = runSharedHandler(() => handlePutCommissionRules(ctx, body));
    if (useSupabase) {
      await supabaseSaveCommissionRules(result.rules);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
  }

  if (pathname === '/api/analytics/department-manager-rules' && method === 'GET') {
    return runSharedHandler(() => handleGetDepartmentManagerRules(ctx)) as T;
  }

  if (pathname === '/api/analytics/department-manager-rules' && method === 'PUT') {
    const body = parseJsonBody<{ rules?: unknown }>(options.body);
    const result = runSharedHandler(() => handlePutDepartmentManagerRules(ctx, body));
    if (useSupabase) {
      await supabaseSaveDepartmentManagerRules(result.rules);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
  }

  // ==================== COMPETITIONS ====================
  if (pathname === '/api/competitions' && method === 'GET') {
    requireUser(currentUser);
    return {
      competitions: listCompetitions(db),
      catalogItems: getAvailableCatalogItems(db),
    } as T;
  }

  if (pathname === '/api/competitions/analytics' && method === 'GET') {
    const u = requireUser(currentUser);
    const compIdRaw = searchParams.get('competitionId') ? Number(searchParams.get('competitionId')) : null;
    const compId = compIdRaw && Number.isInteger(compIdRaw) && compIdRaw > 0 ? compIdRaw : null;
    const sector = extractClientSector();
    const startDate = searchParams.get('startDate')?.trim() || undefined;
    const endDate = searchParams.get('endDate')?.trim() || undefined;
    return getCompetitionAnalytics(db, u, compId, { sector, startDate, endDate }) as T;
  }

  const compAnalyticsMatch = pathname.match(/^\/api\/competitions\/(\d+)\/analytics$/);
  if (compAnalyticsMatch && method === 'GET') {
    const u = requireUser(currentUser);
    const compId = Number(compAnalyticsMatch[1]);
    const sector = extractClientSector();
    const startDate = searchParams.get('startDate')?.trim() || undefined;
    const endDate = searchParams.get('endDate')?.trim() || undefined;
    return getCompetitionAnalytics(db, u, compId > 0 ? compId : null, { sector, startDate, endDate }) as T;
  }

  if (pathname === '/api/competitions' && method === 'POST') {
    const u = requireAdminUser(currentUser);
    const { name, items, group1Label, group2Label, sectorGroupLabels } = parseJsonBody<{
      name?: string;
      items?: CompetitionItemInput[];
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: CompetitionSectorGroupLabels;
    }>(options.body);
    try {
      const created = createCompetition(
        db,
        { id: u.id },
        { name: String(name || ''), items, group1Label, group2Label, sectorGroupLabels }
      );
      if (useSupabase) {
        const remoteCompId = await supabaseCreateCompetition(db, u.id, created.name, created.items, {
          group1Label: toStoredCompetitionGroupLabel(created.group1Label, DEFAULT_COMP_GROUP1_LABEL),
          group2Label: toStoredCompetitionGroupLabel(created.group2Label, DEFAULT_COMP_GROUP2_LABEL),
          sectorGroupLabels: created.sectorGroupLabels ?? {},
        });
        lastCloudSyncAt = Date.now();
        await persistClientDb();
        const syncedList = listCompetitions(db);
        const syncedComp = syncedList.find((c) => c.id === remoteCompId) || created;
        return { competition: syncedComp } as T;
      }
      await persistClientDb();
      return { competition: created } as T;
    } catch (err) {
      if (err instanceof ClientHttpError) throw err;
      if (err instanceof AuthorizationError) throw new ClientHttpError(403, err.message);
      throw new ClientHttpError(400, err instanceof Error ? err.message : 'تعذر إنشاء المسابقة');
    }
  }

  const compItemMatch = pathname.match(/^\/api\/competitions\/(\d+)$/);
  if (compItemMatch && method === 'PUT') {
    requireAdminUser(currentUser);
    const compId = Number(compItemMatch[1]);
    const { name, isActive, items, sectorScope, group1Label, group2Label, sectorGroupLabels } = parseJsonBody<{
      name?: string;
      isActive?: boolean;
      items?: CompetitionItemInput[];
      sectorScope?: string;
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: CompetitionSectorGroupLabels;
    }>(options.body);
    try {
      const updated = updateCompetition(db, compId, {
        name,
        isActive,
        items,
        sectorScope,
        group1Label,
        group2Label,
        sectorGroupLabels,
      });
      if (useSupabase) {
        const cleanScope = sectorScope !== undefined ? String(sectorScope || '').trim() : undefined;
        const remoteItems =
          items !== undefined
            ? cleanScope !== undefined
              ? updated.items.filter((it) => String(it.sector || '').trim() === cleanScope)
              : updated.items
            : undefined;
        await supabaseUpdateCompetition(db, compId, {
          name: updated.name,
          isActive: updated.isActive,
          group1Label: toStoredCompetitionGroupLabel(updated.group1Label, DEFAULT_COMP_GROUP1_LABEL),
          group2Label: toStoredCompetitionGroupLabel(updated.group2Label, DEFAULT_COMP_GROUP2_LABEL),
          sectorGroupLabels: updated.sectorGroupLabels ?? {},
          sectorScope: cleanScope,
          items: remoteItems,
        });
        lastCloudSyncAt = Date.now();
      }
      await persistClientDb();
      return { competition: updated } as T;
    } catch (err) {
      if (err instanceof ClientHttpError) throw err;
      if (err instanceof AuthorizationError) throw new ClientHttpError(403, err.message);
      throw new ClientHttpError(400, err instanceof Error ? err.message : 'تعذر تحديث المسابقة');
    }
  }

  if (compItemMatch && method === 'DELETE') {
    requireAdminUser(currentUser);
    const compId = Number(compItemMatch[1]);
    try {
      deleteCompetition(db, compId);
      if (useSupabase) {
        await supabaseDeleteCompetition(db, compId);
        lastCloudSyncAt = Date.now();
      }
      await persistClientDb();
      return { success: true } as T;
    } catch (err) {
      if (err instanceof ClientHttpError) throw err;
      if (err instanceof AuthorizationError) throw new ClientHttpError(403, err.message);
      throw new ClientHttpError(404, err instanceof Error ? err.message : 'تعذر حذف المسابقة');
    }
  }

  const compTargetsMatch = pathname.match(/^\/api\/competitions\/(\d+)\/targets$/);
  if (compTargetsMatch && method === 'PUT') {
    const u = requireTargetEditorUser(currentUser);
    const compId = Number(compTargetsMatch[1]);
    const { targets } = parseJsonBody<{ targets?: CompetitionTargetInput[] }>(options.body);
    if (!Array.isArray(targets)) {
      throw new ClientHttpError(400, 'صيغة الأهداف غير صالحة');
    }
    try {
      saveCompetitionTargets(db, compId, targets, u);
      if (useSupabase) {
        await supabaseSyncCompetitionTargetsFromDb(db, compId);
        lastCloudSyncAt = Date.now();
      }
      await persistClientDb();
      return { success: true } as T;
    } catch (err) {
      if (err instanceof AuthorizationError) {
        throw new ClientHttpError(403, err.message);
      }
      throw new ClientHttpError(400, err instanceof Error ? err.message : 'تعذر حفظ الأهداف الكمية');
    }
  }

  // ==================== EXCEL IMPORT ====================
  if (pathname === '/api/import/validate' && method === 'POST') {
    requireAdminUser(currentUser);
    if (!(options.body instanceof FormData)) {
      throw new ClientHttpError(400, 'لم يتم إرفاق ملف Excel صالح');
    }
    const file = options.body.get('file');
    if (!(file instanceof File) || file.size === 0) {
      throw new ClientHttpError(400, 'لم يتم إرفاق ملف Excel صالح');
    }
    if (useSupabase) {
      await ensureCloudSynced(db, { force: true });
    }
    const arrBuf = await file.arrayBuffer();
    const report = runSharedHandler(() =>
      handleValidateImport(ctx, { bytes: new Uint8Array(arrBuf), filename: file.name })
    );
    await persistClientDb();
    return report as T;
  }

  if (pathname === '/api/import/commit' && method === 'POST') {
    requireAdminUser(currentUser);
    const { validationToken } = parseJsonBody<{ validationToken?: string }>(options.body);
    if (useSupabase) {
      await ensureCloudSynced(db, { force: true });
    }
    const { batch } = runSharedHandler(() => handleCommitImport(ctx, { validationToken }));
    if (useSupabase) {
      const { batch: remoteBatch, deltaSummary } = await supabasePushCommittedBatch(db, batch.id);
      lastCloudSyncAt = Date.now();
      await persistClientDb();
      return { success: true, batch: remoteBatch, deltaSummary } as T;
    }
    await persistClientDb();
    return { success: true, batch } as T;
  }

  if (pathname === '/api/import/history' && method === 'GET') {
    requireAdminUser(currentUser);
    if (useSupabase) {
      const batches = await supabaseListImportBatches();
      return { batches } as T;
    }
    return runSharedHandler(() => handleGetImportHistory(ctx)) as T;
  }

  const rollbackBatchMatch = pathname.match(/^\/api\/import\/rollback\/(\d+)$/);
  if (rollbackBatchMatch && method === 'POST') {
    requireAdminUser(currentUser);
    const batchId = Number(rollbackBatchMatch[1]);
    try {
      if (useSupabase) {
        const restored = await supabaseRollbackToBatch(db, batchId);
        lastCloudSyncAt = Date.now();
        await persistClientDb();
        return { success: true, batch: restored } as T;
      }
      const result = runSharedHandler(() => handleRollbackImport(ctx, { batchId }));
      await persistClientDb();
      return result as T;
    } catch (err) {
      if (err instanceof ClientHttpError) throw err;
      throw new ClientHttpError(404, err instanceof Error ? err.message : 'تعذر استرجاع النسخة');
    }
  }

  // ==================== DYNAMIC SECTORS ====================
  if (pathname === '/api/sectors' && method === 'GET') {
    requireUser(currentUser);
    if (useSupabase) {
      const remoteSectors = await supabaseListAvailableSectors();
      return runSharedHandler(() => handleGetSectors(ctx, { sourceSectors: remoteSectors })) as T;
    }
    return runSharedHandler(() => handleGetSectors(ctx)) as T;
  }

  // ==================== USER MANAGEMENT ====================
  if (pathname === '/api/users' && method === 'GET') {
    requireAdminUser(currentUser);
    if (useSupabase) {
      const [users, availableSectors] = await Promise.all([
        supabaseAdminListProfiles(),
        supabaseListAvailableSectors(),
      ]);
      return { users, availableSectors } as T;
    }
    const rows = db
      .prepare(
        `SELECT id, username, full_name, email, role, allowed_sectors, must_change_password, is_active, created_at
         FROM users ORDER BY id ASC`
      )
      .all() as Array<Omit<ClientDbUserRow, 'password_hash'>>;
    return { users: rows.map(mapClientUserRow), availableSectors: getDynamicActiveSectors(db) } as T;
  }

  if (pathname === '/api/users' && method === 'POST') {
    requireAdminUser(currentUser);
    const { username, fullName, email, role, allowedSectors, password, mustChangePassword } = parseJsonBody<{
      username?: string;
      fullName?: string;
      email?: string;
      role?: string;
      allowedSectors?: string[];
      password?: string;
      mustChangePassword?: boolean;
    }>(options.body);

    const cleanUsername = String(username || '').trim().toLowerCase();
    const cleanName = String(fullName || '').trim();
    const cleanPass = String(password || '');
    const cleanRole = parseStrictUserRole(role ?? 'standard_user');
    const forceFirstChange = typeof mustChangePassword === 'boolean' ? mustChangePassword : true;

    if (!cleanRole) throw new ClientHttpError(400, 'الدور الوظيفي المحدد غير صالح');
    if (!cleanUsername || cleanUsername.length < 3) {
      throw new ClientHttpError(400, 'اسم المستخدم يجب أن يكون 3 أحرف على الأقل');
    }
    if (!cleanName) throw new ClientHttpError(400, 'يرجى إدخال الاسم الكامل');
    if (cleanPass.length < 8) {
      throw new ClientHttpError(400, 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف');
    }

    const availableSectors = getDynamicActiveSectors(db);
    const sectors =
      cleanRole === 'admin'
        ? ['ALL']
        : sanitizeSectorsInput(allowedSectors, availableSectors, { allowAllMarker: false });
    if (cleanRole !== 'admin' && sectors.length === 0) {
      throw new ClientHttpError(
        400,
        availableSectors.length === 0
          ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
          : 'يرجى تحديد قطاع واحد صالح على الأقل لهذا المستخدم من قائمة القطاعات المعتمدة'
      );
    }

    const pwHash = await hashPasswordClient(cleanPass);

    if (useSupabase) {
      throw new ClientHttpError(
        403,
        'تم تعطيل إدارة المستخدمين مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
      );
    }

    const exists = db.prepare('SELECT id FROM users WHERE lower(username) = ?').get(cleanUsername);
    if (exists) throw new ClientHttpError(409, 'اسم المستخدم مسجل بالفعل');

    const now = new Date().toISOString();
    const resInsert = db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)`
      )
      .run(
        cleanUsername,
        cleanName,
        email ? String(email).trim() : null,
        cleanRole,
        JSON.stringify(sectors),
        pwHash,
        forceFirstChange ? 1 : 0,
        now
      );

    await persistClientDb();
    const created = db
      .prepare('SELECT * FROM users WHERE id = ?')
      .get(Number(resInsert.lastInsertRowid)) as ClientDbUserRow;
    return { user: mapClientUserRow(created) } as T;
  }

  const resetPwMatch = pathname.match(/^\/api\/users\/(\d+)\/reset-password$/);
  if (resetPwMatch && method === 'POST') {
    requireAdminUser(currentUser);
    const targetId = Number(resetPwMatch[1]);
    const { temporaryPassword } = parseJsonBody<{ temporaryPassword?: string }>(options.body);
    const cleanPass = String(temporaryPassword || '');
    if (cleanPass.length < 8) {
      throw new ClientHttpError(400, 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف');
    }
    const existing = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as ClientDbUserRow | undefined;
    if (!existing) throw new ClientHttpError(404, 'المستخدم غير موجود');

    const nextHash = await hashPasswordClient(cleanPass);
    if (useSupabase) {
      throw new ClientHttpError(
        403,
        'تم تعطيل إعادة تعيين كلمات المرور مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
      );
    }

    db.prepare('UPDATE users SET password_hash = ?, must_change_password = 1 WHERE id = ?').run(nextHash, targetId);
    await persistClientDb();
    const updated = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as ClientDbUserRow;
    return { user: mapClientUserRow(updated) } as T;
  }

  const userPatchMatch = pathname.match(/^\/api\/users\/(\d+)$/);
  if (userPatchMatch && method === 'PATCH') {
    const admin = requireAdminUser(currentUser);
    const targetId = Number(userPatchMatch[1]);
    if (useSupabase) {
      const profiles = await supabaseAdminListProfiles();
      const targetProfile = profiles.find((p) => p.id === targetId);
      if (!targetProfile || !targetProfile.authUid) {
        throw new ClientHttpError(404, 'ملف المستخدم غير موجود');
      }
      const { fullName, role, allowedSectors, isActive } = parseJsonBody<{
        fullName?: string;
        role?: string;
        allowedSectors?: string[];
        isActive?: boolean;
      }>(options.body);
      let nextRole: UserRole = targetProfile.role;
      if (role !== undefined) {
        const parsed = parseStrictUserRole(role);
        if (!parsed) throw new ClientHttpError(400, 'الدور الوظيفي المحدد غير صالح');
        nextRole = parsed;
      }
      const nextActive = typeof isActive === 'boolean' ? isActive : targetProfile.isActive;
      if (targetId === admin.id && (nextRole !== 'admin' || !nextActive)) {
        throw new ClientHttpError(400, 'لا يمكنك تعطيل حسابك أو خفض صلاحيتك أثناء تسجيل الدخول');
      }
      let nextSectorsList = targetProfile.allowedSectors;
      if (nextRole === 'admin') {
        nextSectorsList = ['ALL'];
      } else if (allowedSectors !== undefined) {
        const availableSectors = await supabaseListAvailableSectors();
        const cleaned = sanitizeSectorsInput(allowedSectors, availableSectors, { allowAllMarker: false });
        if (Array.isArray(allowedSectors) && allowedSectors.length > 0 && cleaned.length === 0) {
          throw new ClientHttpError(
            400,
            availableSectors.length === 0
              ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
              : 'القطاعات المحددة غير موجودة في قائمة القطاعات المعتمدة'
          );
        }
        nextSectorsList = cleaned;
      }
      const updated = await supabaseAdminUpdateProfile(targetProfile.authUid, {
        fullName: fullName ? String(fullName).trim() : undefined,
        role: nextRole,
        allowedSectors: nextSectorsList,
        isActive: nextActive,
      });
      return { user: updated } as T;
    }

    const existing = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as ClientDbUserRow | undefined;
    if (!existing) throw new ClientHttpError(404, 'المستخدم غير موجود');

    const { fullName, email, role, allowedSectors, isActive, newPassword, mustChangePassword } = parseJsonBody<{
      fullName?: string;
      email?: string | null;
      role?: string;
      allowedSectors?: string[];
      isActive?: boolean;
      newPassword?: string;
      mustChangePassword?: boolean;
    }>(options.body);

    let nextRole: UserRole =
      existing.role === 'admin'
        ? 'admin'
        : existing.role === 'sector_manager'
          ? 'sector_manager'
          : 'standard_user';
    if (role !== undefined) {
      const parsed = parseStrictUserRole(role);
      if (!parsed) throw new ClientHttpError(400, 'الدور الوظيفي المحدد غير صالح');
      nextRole = parsed;
    }

    const nextActive = typeof isActive === 'boolean' ? (isActive ? 1 : 0) : existing.is_active;
    if (targetId === admin.id && (nextRole !== 'admin' || nextActive === 0)) {
      throw new ClientHttpError(400, 'لا يمكنك تعطيل حسابك أو خفض صلاحيتك أثناء تسجيل الدخول');
    }

    const availableSectors = getDynamicActiveSectors(db);
    let nextSectorsList: string[] = [];
    if (nextRole === 'admin') {
      nextSectorsList = ['ALL'];
    } else if (allowedSectors !== undefined) {
      const cleaned = sanitizeSectorsInput(allowedSectors, availableSectors, { allowAllMarker: false });
      if (cleaned.length === 0) {
        throw new ClientHttpError(
          400,
          availableSectors.length === 0
            ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
            : 'يرجى تحديد قطاع واحد صالح على الأقل لهذا المستخدم من قائمة القطاعات المعتمدة'
        );
      }
      nextSectorsList = cleaned;
    } else {
      let existingList: string[] = [];
      try {
        const parsed = JSON.parse(existing.allowed_sectors);
        if (Array.isArray(parsed)) {
          existingList = sanitizeSectorsInput(parsed, availableSectors, { allowAllMarker: false });
        }
      } catch {
        existingList = [];
      }
      if (existingList.length === 0) {
        throw new ClientHttpError(
          400,
          availableSectors.length === 0
            ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
            : 'يرجى تحديد قطاع واحد صالح على الأقل لهذا المستخدم من قائمة القطاعات المعتمدة'
        );
      }
      nextSectorsList = existingList;
    }
    const nextSectorsJson = JSON.stringify(nextSectorsList);

    if (newPassword && newPassword.length > 0 && newPassword.length < 8) {
      throw new ClientHttpError(400, 'كلمة المرور الجديدة يجب أن تكون 8 أحرف على الأقل');
    }
    const hasNewPass = Boolean(newPassword && newPassword.length >= 8);
    const nextHash = hasNewPass ? await hashPasswordClient(newPassword!) : existing.password_hash;
    const nextMustChange =
      typeof mustChangePassword === 'boolean'
        ? mustChangePassword
          ? 1
          : 0
        : hasNewPass
          ? 0
          : existing.must_change_password;

    const nextFullName = fullName ? String(fullName).trim() : existing.full_name;
    const nextEmail = email !== undefined ? (email ? String(email).trim() : null) : existing.email;

    if (useSupabase) {
      throw new ClientHttpError(
        403,
        'تم تعطيل تحديث المستخدمين مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
      );
    }

    db.prepare(
      `UPDATE users
       SET full_name = ?, email = ?, role = ?, allowed_sectors = ?, is_active = ?, password_hash = ?, must_change_password = ?
       WHERE id = ?`
    ).run(nextFullName, nextEmail, nextRole, nextSectorsJson, nextActive, nextHash, nextMustChange, targetId);

    await persistClientDb();
    const updated = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as ClientDbUserRow;
    return { user: mapClientUserRow(updated) } as T;
  }

  if (userPatchMatch && method === 'DELETE') {
    const admin = requireAdminUser(currentUser);
    const targetId = Number(userPatchMatch[1]);
    if (targetId === admin.id) {
      throw new ClientHttpError(400, 'لا يمكنك حذف حسابك النشط');
    }
    if (useSupabase) {
      throw new ClientHttpError(
        403,
        'تم تعطيل حذف المستخدمين مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
      );
    }
    db.prepare('DELETE FROM users WHERE id = ?').run(targetId);
    await persistClientDb();
    return { success: true } as T;
  }

  // ==================== SUPABASE STATUS ====================
  if (pathname === '/api/admin/supabase-status' && method === 'GET') {
    requireAdminUser(currentUser);
    const result = await supabaseTestConnection();
    return {
      configured: useSupabase,
      ...result,
    } as T;
  }

  // ==================== SMART AUDITOR & RUNTIME ERRORS ====================
  if (pathname === '/api/audit/runtime-errors' && method === 'POST') {
    const u = requireUser(currentUser);
    const body = parseJsonBody<{
      kind?: string;
      tabName?: string;
      message?: string;
      stack?: string;
      sourceUrl?: string;
      lineNo?: number;
      colNo?: number;
    }>(options.body);
    if (!String(body.message || '').trim()) {
      throw new ClientHttpError(400, 'رسالة الخطأ مطلوبة');
    }
    const log = recordRuntimeError(db, { id: u.id, username: u.username }, body);
    if (useSupabase && log.id > 0) {
      supabaseInsertRuntimeError({
        kind: log.kind,
        tabName: log.tabName,
        message: log.message,
        stack: log.stack,
        sourceUrl: log.sourceUrl,
        lineNo: log.lineNo,
        colNo: log.colNo,
        userId: u.id,
        username: u.username,
        occurredAt: log.occurredAt,
      }).catch(() => {});
    }
    await persistClientDb();
    return { recorded: true, id: log.id } as T;
  }

  if ((pathname === '/api/admin/audit/latest' && method === 'GET') || (pathname === '/api/admin/audit/run' && method === 'POST')) {
    const admin = requireAdminUser(currentUser);
    const report = runSmartAudit(db, admin, { aiConfigured: false });
    await persistClientDb();
    return { report } as T;
  }

  if (pathname === '/api/admin/audit/ai-analyze' && method === 'POST') {
    const admin = requireAdminUser(currentUser);
    const report = runSmartAudit(db, admin, { aiConfigured: false });
    return {
      usedAi: false,
      aiSummary:
        'يعمل المراجع الذكي في وضع المتصفح المحلي بمحرك القواعد الكامل بدون الحاجة إلى خادم خارجي.',
      report,
    } as T;
  }

  if (pathname === '/api/admin/audit/autofix' && method === 'POST') {
    const admin = requireAdminUser(currentUser);
    const { actionType, findingCode } = parseJsonBody<{ actionType?: string; findingCode?: string }>(options.body);
    if (!actionType || !ALLOWED_AUTOFIX_ACTIONS.has(actionType as AutoFixActionType)) {
      throw new ClientHttpError(400, 'نوع الإصلاح التلقائي غير مدعوم');
    }
    const result = executeAutoFix(db, admin, actionType as AutoFixActionType, findingCode, {
      aiConfigured: false,
    });
    await persistClientDb();
    return result as T;
  }

  const auditRollbackMatch = pathname.match(/^\/api\/admin\/audit\/rollback\/(\d+)$/);
  if (auditRollbackMatch && method === 'POST') {
    const admin = requireAdminUser(currentUser);
    const backupId = Number(auditRollbackMatch[1]);
    const result = rollbackAutoFix(db, admin, backupId, { aiConfigured: false });
    await persistClientDb();
    return result as T;
  }

  throw new ClientHttpError(404, `المسار غير معروف: ${pathname}`);
}

export async function handleClientDownload(
  rawUrl: string,
  fallbackFilename: string,
  authToken: string | null
): Promise<{ blob: Blob; filename: string }> {
  const db = await getClientDb();
  const currentUser = resolveClientSessionUser(db, authToken);
  requireAdminUser(currentUser);

  const parsedUrl = new URL(rawUrl, 'http://localhost');
  if (parsedUrl.pathname === '/api/import/template') {
    const bytes = runSharedHandler(() => handleGenerateImportTemplate({ db, user: currentUser }));
    return {
      blob: new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      filename: fallbackFilename || 'FMCG_Sales_Template.xlsx',
    };
  }

  if (parsedUrl.pathname === '/api/admin/export-project-zip') {
    const bytes = exportClientDbBytes();
    if (!bytes) {
      throw new ClientHttpError(400, 'لا توجد بيانات محفوظة للتصدير بعد');
    }
    return {
      blob: new Blob([bytes.buffer as ArrayBuffer], { type: 'application/octet-stream' }),
      filename: 'fmcg-sales-database-backup.sqlite',
    };
  }

  throw new ClientHttpError(404, 'تعذر العثور على الملف المطلوب');
}
