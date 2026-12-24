import {
  handleAiAnalyzeAudit,
  handleAuditAutofix,
  handleAuditRollback,
  handleChangeOwnPassword,
  handleCommitImport,
  handleCreateCompetition,
  handleCreateUser,
  handleDeleteCompetition,
  handleDeleteUser,
  handleExportProjectZip,
  handleGenerateImportTemplate,
  handleGetAuthMe,
  handleGetAuthStatus,
  handleGetBranchesAnalytics,
  handleGetCommissionRules,
  handleGetCommissions,
  handleGetCompetitionAnalytics,
  handleGetDashboard,
  handleGetDepartmentManagerRules,
  handleGetImportHistory,
  handleGetItemsAnalytics,
  handleGetRepsAnalytics,
  handleGetReturnsBonus,
  handleGetSectors,
  handleGetSectorsAnalytics,
  handleGetSupabaseStatus,
  handleGetTimeline,
  handleGetTransactions,
  handleHealthCheck,
  handleListCompetitions,
  handleListUsers,
  handleLogin,
  handlePutCommissionRules,
  handlePutCompetitionTargets,
  handlePutDepartmentManagerRules,
  handlePutItemCategoryTargets,
  handlePutRepManualTargets,
  handlePutRepTargetMode,
  handleRecordRuntimeError,
  handleResetUserPassword,
  handleRollbackImport,
  handleRunSmartAudit,
  handleSetupAdmin,
  handleUpdateCompetition,
  handleUpdateSupabaseUser,
  handleUpdateUser,
  handleValidateImport,
  HandlerHttpError,
} from '../../core/handlers/index.ts';
import type {
  ItemCategoryTargetInput,
  RepManualTargetInput,
} from '../../server/analytics-engine.ts';
import {
  DEFAULT_COMP_GROUP1_LABEL,
  DEFAULT_COMP_GROUP2_LABEL,
  listCompetitions,
  toStoredCompetitionGroupLabel,
  type CompetitionItemInput,
  type CompetitionTargetInput,
} from '../../server/competitions-engine.ts';
import { normalizeSectorQueryInput } from './sector-filter.ts';
import type {
  CompetitionSectorGroupLabels,
  SalesSource,
  UserProfile,
} from '../types/bi.ts';
import {
  clearActiveSupabaseSession,
  hashPasswordClient,
  issueClientSessionToken,
  resolveClientSessionUser,
  setActiveSupabaseSession,
  verifyPasswordClient,
} from './client-auth.ts';
import { clearClientDbCache, exportClientDbBytes, getClientDb, persistClientDb } from './client-db.ts';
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

async function runSharedHandlerAsync<R>(fn: () => Promise<R>): Promise<R> {
  try {
    return await fn();
  } catch (err) {
    if (err instanceof HandlerHttpError) {
      throw new ClientHttpError(err.status, err.message);
    }
    throw err;
  }
}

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

const CLOUD_SYNC_THROTTLE_MS = 15_000;
const CLOUD_SYNC_TIMEOUT_MS = 45_000; // Inactivity/stall timeout when no new rows/pages arrive
const CLOUD_SYNC_MAX_DURATION_MS = 420_000; // Absolute 7-minute safety ceiling for very large batches
let lastCloudSyncAt = 0;
let cloudSyncInFlight: Promise<void> | null = null;
let cloudSyncAbortController: AbortController | null = null;

export async function purgeCloudCache(): Promise<void> {
  if (!isSupabaseConfigured()) return;
  if (cloudSyncAbortController) {
    try {
      cloudSyncAbortController.abort();
    } catch {
      // Ignore abort errors
    }
    cloudSyncAbortController = null;
  }
  if (cloudSyncInFlight) {
    try {
      await cloudSyncInFlight;
    } catch {
      // Ignore in-flight sync errors while purging cache
    }
  }
  lastCloudSyncAt = 0;
  await clearClientDbCache();
}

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
    return handleHealthCheck({ mode: useSupabase ? 'supabase' : 'client' }) as T;
  }

  if (pathname === '/api/auth/status' && method === 'GET') {
    return runSharedHandler(() =>
      handleGetAuthStatus(
        { db, user: null },
        {
          hasEnvPasscode: false,
          clientMode: true,
          supabaseConfigured: useSupabase,
          authProvider: useSupabase ? 'supabase' : 'local',
        }
      )
    ) as T;
  }

  if (pathname === '/api/auth/setup-admin' && method === 'POST') {
    const body = parseJsonBody<{
      username?: string;
      fullName?: string;
      email?: string;
      password?: string;
    }>(options.body);

    const result = await runSharedHandlerAsync(() =>
      handleSetupAdmin({ db, user: null }, body, {
        hashPassword: hashPasswordClient,
        signToken: (profile) => issueClientSessionToken(profile.id),
        blockedReason: useSupabase
          ? 'تم إيقاف إنشاء حساب المدير مباشرة من المتصفح على Supabase لحماية جدول المستخدمين. استخدم بوابة الخادم (Server API) أو Supabase Auth.'
          : undefined,
      })
    );
    await persistClientDb();
    return result as T;
  }

  if (pathname === '/api/auth/login' && method === 'POST') {
    const body = parseJsonBody<{
      username?: string;
      email?: string;
      password?: string;
    }>(options.body);

    const result = await runSharedHandlerAsync(() =>
      handleLogin({ db, user: null }, body, {
        verifyPassword: verifyPasswordClient,
        signToken: (profile) => issueClientSessionToken(profile.id),
        supabaseSignIn: useSupabase
          ? async (email, password) => {
              const { accessToken, user } = await supabaseSignInWithPassword(email, password);
              setActiveSupabaseSession(accessToken, user);
              lastCloudSyncAt = 0;
              return { token: accessToken, user };
            }
          : undefined,
      })
    );
    return result as T;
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
      return runSharedHandler(() => handleGetAuthMe({ db, user: activeSess.user })) as T;
    }
    return runSharedHandler(() => handleGetAuthMe({ db, user: currentUser })) as T;
  }

  if (pathname === '/api/auth/change-password' && method === 'POST') {
    const body = parseJsonBody<{ currentPassword?: string; newPassword?: string }>(options.body);
    const result = await runSharedHandlerAsync(() =>
      handleChangeOwnPassword({ db, user: currentUser }, body, {
        hashPassword: hashPasswordClient,
        verifyPassword: verifyPasswordClient,
        supabaseChangePassword: useSupabase ? supabaseChangeOwnPassword : undefined,
      })
    );
    if (!useSupabase) {
      await persistClientDb();
    }
    return result as T;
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
    const { savedCodes, periodKey } = runSharedHandler(() => handlePutRepManualTargets(ctx, body));
    if (useSupabase && savedCodes.length > 0) {
      const explicitPeriod = String(periodKey || '').trim();
      if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(explicitPeriod)) {
        throw new ClientHttpError(
          400,
          'يرجى اختيار شهر صريح (period_key بصيغة YYYY-MM) قبل حفظ ومزامنة الأهداف اليدوية.'
        );
      }
      await supabaseUpsertRepManualTargetsFromDb(db, savedCodes, explicitPeriod);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return { success: true, periodKey: periodKey || undefined } as T;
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
    return runSharedHandler(() => handleListCompetitions(ctx)) as T;
  }

  if (pathname === '/api/competitions/analytics' && method === 'GET') {
    return runSharedHandler(() =>
      handleGetCompetitionAnalytics(ctx, {
        competitionId: searchParams.get('competitionId'),
        sector: extractClientSector(),
        startDate: searchParams.get('startDate')?.trim() || undefined,
        endDate: searchParams.get('endDate')?.trim() || undefined,
      })
    ) as T;
  }

  const compAnalyticsMatch = pathname.match(/^\/api\/competitions\/(\d+)\/analytics$/);
  if (compAnalyticsMatch && method === 'GET') {
    return runSharedHandler(() =>
      handleGetCompetitionAnalytics(ctx, {
        competitionId: Number(compAnalyticsMatch[1]),
        sector: extractClientSector(),
        startDate: searchParams.get('startDate')?.trim() || undefined,
        endDate: searchParams.get('endDate')?.trim() || undefined,
      })
    ) as T;
  }

  if (pathname === '/api/competitions' && method === 'POST') {
    const body = parseJsonBody<{
      name?: string;
      items?: CompetitionItemInput[];
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: CompetitionSectorGroupLabels;
    }>(options.body);
    const { competition: created } = runSharedHandler(() => handleCreateCompetition(ctx, body));
    if (useSupabase) {
      const remoteCompId = await supabaseCreateCompetition(db, currentUser!.id, created.name, created.items, {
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
  }

  const compItemMatch = pathname.match(/^\/api\/competitions\/(\d+)$/);
  if (compItemMatch && method === 'PUT') {
    const compId = Number(compItemMatch[1]);
    const body = parseJsonBody<{
      name?: string;
      isActive?: boolean;
      items?: CompetitionItemInput[];
      sectorScope?: string;
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: CompetitionSectorGroupLabels;
    }>(options.body);
    const { competition: updated } = runSharedHandler(() =>
      handleUpdateCompetition(ctx, { competitionId: compId, ...body })
    );
    if (useSupabase) {
      const cleanScope = body.sectorScope !== undefined ? String(body.sectorScope || '').trim() : undefined;
      const remoteItems =
        body.items !== undefined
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
  }

  if (compItemMatch && method === 'DELETE') {
    const compId = Number(compItemMatch[1]);
    const result = runSharedHandler(() => handleDeleteCompetition(ctx, { competitionId: compId }));
    if (useSupabase) {
      await supabaseDeleteCompetition(db, compId);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
  }

  const compTargetsMatch = pathname.match(/^\/api\/competitions\/(\d+)\/targets$/);
  if (compTargetsMatch && method === 'PUT') {
    const compId = Number(compTargetsMatch[1]);
    const body = parseJsonBody<{ targets?: CompetitionTargetInput[] }>(options.body);
    const result = runSharedHandler(() =>
      handlePutCompetitionTargets(ctx, { competitionId: compId, targets: body.targets })
    );
    if (useSupabase) {
      const onlyKeys = (body.targets ?? [])
        .map((t) => String(t?.participantKey || '').trim())
        .filter(Boolean);
      await supabaseSyncCompetitionTargetsFromDb(db, compId, onlyKeys);
      lastCloudSyncAt = Date.now();
    }
    await persistClientDb();
    return result as T;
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
    if (useSupabase) {
      requireAdminUser(currentUser);
      const [users, availableSectors] = await Promise.all([
        supabaseAdminListProfiles(),
        supabaseListAvailableSectors(),
      ]);
      return runSharedHandler(() =>
        handleListUsers(ctx, { remoteUsers: users, remoteAvailableSectors: availableSectors })
      ) as T;
    }
    return runSharedHandler(() => handleListUsers(ctx)) as T;
  }

  if (pathname === '/api/users' && method === 'POST') {
    const body = parseJsonBody<{
      username?: string;
      fullName?: string;
      email?: string | null;
      role?: string;
      allowedSectors?: string[];
      password?: string;
      mustChangePassword?: boolean;
    }>(options.body);

    const result = await runSharedHandlerAsync(() =>
      handleCreateUser(ctx, body, {
        hashPassword: hashPasswordClient,
        disabledReason: useSupabase
          ? 'تم تعطيل إدارة المستخدمين مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
          : undefined,
      })
    );
    await persistClientDb();
    return result as T;
  }

  const resetPwMatch = pathname.match(/^\/api\/users\/(\d+)\/reset-password$/);
  if (resetPwMatch && method === 'POST') {
    const targetId = Number(resetPwMatch[1]);
    const body = parseJsonBody<{ temporaryPassword?: string }>(options.body);
    const result = await runSharedHandlerAsync(() =>
      handleResetUserPassword(
        ctx,
        { targetId, temporaryPassword: body.temporaryPassword },
        {
          hashPassword: hashPasswordClient,
          disabledReason: useSupabase
            ? 'تم تعطيل إعادة تعيين كلمات المرور مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
            : undefined,
        }
      )
    );
    await persistClientDb();
    return result as T;
  }

  const userPatchMatch = pathname.match(/^\/api\/users\/(\d+)$/);
  if (userPatchMatch && method === 'PATCH') {
    const targetId = Number(userPatchMatch[1]);
    const body = parseJsonBody<{
      fullName?: string;
      email?: string | null;
      role?: string;
      allowedSectors?: string[];
      isActive?: boolean;
      newPassword?: string;
      mustChangePassword?: boolean;
    }>(options.body);

    if (useSupabase) {
      return (await runSharedHandlerAsync(() =>
        handleUpdateSupabaseUser(
          ctx,
          {
            targetId,
            fullName: body.fullName,
            role: body.role,
            allowedSectors: body.allowedSectors,
            isActive: body.isActive,
          },
          {
            listProfiles: supabaseAdminListProfiles,
            listAvailableSectors: supabaseListAvailableSectors,
            updateProfile: supabaseAdminUpdateProfile,
          }
        )
      )) as T;
    }

    const result = await runSharedHandlerAsync(() =>
      handleUpdateUser(ctx, { targetId, ...body }, { hashPassword: hashPasswordClient })
    );
    await persistClientDb();
    return result as T;
  }

  if (userPatchMatch && method === 'DELETE') {
    const targetId = Number(userPatchMatch[1]);
    const result = runSharedHandler(() =>
      handleDeleteUser(
        ctx,
        { targetId },
        {
          disabledReason: useSupabase
            ? 'تم تعطيل حذف المستخدمين مباشرة من المتصفح على Supabase. استخدم بوابة الخادم أو Edge Function محمية.'
            : undefined,
        }
      )
    );
    await persistClientDb();
    return result as T;
  }

  // ==================== SUPABASE STATUS ====================
  if (pathname === '/api/admin/supabase-status' && method === 'GET') {
    return (await runSharedHandlerAsync(() =>
      handleGetSupabaseStatus(ctx, {
        configured: useSupabase,
        checkFn: supabaseTestConnection,
      })
    )) as T;
  }

  // ==================== SMART AUDITOR & RUNTIME ERRORS ====================
  if (pathname === '/api/audit/runtime-errors' && method === 'POST') {
    const body = parseJsonBody<{
      kind?: string;
      tabName?: string;
      message?: string;
      stack?: string;
      sourceUrl?: string;
      lineNo?: number;
      colNo?: number;
    }>(options.body);
    const { recorded, id, log } = runSharedHandler(() => handleRecordRuntimeError(ctx, body));
    if (useSupabase && log.id > 0) {
      supabaseInsertRuntimeError({
        kind: log.kind,
        tabName: log.tabName,
        message: log.message,
        stack: log.stack,
        sourceUrl: log.sourceUrl,
        lineNo: log.lineNo,
        colNo: log.colNo,
        userId: currentUser!.id,
        username: currentUser!.username,
        occurredAt: log.occurredAt,
      }).catch(() => {});
    }
    await persistClientDb();
    return { recorded, id } as T;
  }

  if ((pathname === '/api/admin/audit/latest' && method === 'GET') || (pathname === '/api/admin/audit/run' && method === 'POST')) {
    const result = runSharedHandler(() => handleRunSmartAudit(ctx, { aiConfigured: false }));
    await persistClientDb();
    return result as T;
  }

  if (pathname === '/api/admin/audit/ai-analyze' && method === 'POST') {
    return (await runSharedHandlerAsync(() =>
      handleAiAnalyzeAudit(ctx, { aiConfigured: false })
    )) as T;
  }

  if (pathname === '/api/admin/audit/autofix' && method === 'POST') {
    const body = parseJsonBody<{ actionType?: string; findingCode?: string }>(options.body);
    const result = runSharedHandler(() =>
      handleAuditAutofix(ctx, body, { aiConfigured: false })
    );
    await persistClientDb();
    return result as T;
  }

  const auditRollbackMatch = pathname.match(/^\/api\/admin\/audit\/rollback\/(\d+)$/);
  if (auditRollbackMatch && method === 'POST') {
    const backupId = Number(auditRollbackMatch[1]);
    const result = runSharedHandler(() =>
      handleAuditRollback(ctx, { backupId }, { aiConfigured: false })
    );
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
  const ctx = { db, user: currentUser };

  const parsedUrl = new URL(rawUrl, 'http://localhost');
  if (parsedUrl.pathname === '/api/import/template') {
    const bytes = runSharedHandler(() => handleGenerateImportTemplate(ctx));
    return {
      blob: new Blob([bytes.buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      filename: fallbackFilename || 'FMCG_Sales_Template.xlsx',
    };
  }

  if (parsedUrl.pathname === '/api/admin/export-project-zip') {
    const payload = await runSharedHandlerAsync(() =>
      handleExportProjectZip(ctx, {
        buildExport: async () => {
          const bytes = exportClientDbBytes();
          if (!bytes) {
            throw new HandlerHttpError(400, 'لا توجد بيانات محفوظة للتصدير بعد');
          }
          return {
            bytes,
            filename: 'fmcg-sales-database-backup.sqlite',
            contentType: 'application/octet-stream',
          };
        },
      })
    );
    return {
      blob: new Blob([payload.bytes.buffer as ArrayBuffer], { type: payload.contentType }),
      filename: payload.filename,
    };
  }

  throw new ClientHttpError(404, 'تعذر العثور على الملف المطلوب');
}
