import 'dotenv/config';
import crypto from 'crypto';
import express from 'express';
import fs from 'fs';
import http from 'http';
import JSZip from 'jszip';
import multer from 'multer';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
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
  handleUpdateUser,
  handleValidateImport,
  normalizeHandlerError,
} from './core/handlers/index.ts';
import type {
  ItemCategoryTargetInput,
  RepManualTargetInput,
} from './server/analytics-engine.ts';
import type {
  CompetitionItemInput,
  CompetitionTargetInput,
} from './server/competitions-engine.ts';
import {
  assertProductionSessionSecret,
  createAuthMiddleware,
  hashPassword,
  requireAdmin,
  requireTargetEditor,
  signToken,
  verifyPassword,
  type AuthenticatedRequest,
} from './server/auth.ts';
import { initDatabase } from './server/db.ts';
import { enrichAuditWithGemini } from './server/smart-auditor.ts';
import { normalizeSectorQueryInput } from './src/utils/sector-filter.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const isProd = process.argv.includes('--prod') || process.env.NODE_ENV === 'production';

function resolveServerPort(): number {
  const portArgIdx = process.argv.indexOf('--port');
  if (portArgIdx !== -1 && process.argv[portArgIdx + 1]) {
    const parsed = Number(process.argv[portArgIdx + 1]);
    if (Number.isFinite(parsed) && parsed > 0) return parsed;
  }
  const envPort = Number(process.env.PORT);
  const nginxPort = Number(process.env.NGINX_PORT || 8080);
  if (!isProd && (!Number.isFinite(envPort) || envPort <= 0 || envPort === nginxPort)) {
    return Number(process.env.DEFAULT_APP_PORT || 3000);
  }
  return Number.isFinite(envPort) && envPort > 0 ? envPort : 3000;
}

const PORT = resolveServerPort();

function timingSafeEnvPasscodeEqual(provided: string, expected: string): boolean {
  const a = crypto.createHash('sha256').update(provided, 'utf8').digest();
  const b = crypto.createHash('sha256').update(expected, 'utf8').digest();
  return crypto.timingSafeEqual(a, b);
}

function sendRouteError(
  res: express.Response,
  err: unknown,
  fallbackMsg: string,
  options?: { treatNotFoundAs404?: boolean; treatConflictAs409?: boolean }
): void {
  const normalized = normalizeHandlerError(err, fallbackMsg, options);
  res.status(normalized.status).json({ error: normalized.message });
}

async function startServer() {
  assertProductionSessionSecret();
  const db = initDatabase();
  const app = express();
  const httpServer = http.createServer(app);
  app.use(express.json({ limit: '5mb' }));

  const ctxFor = (req: AuthenticatedRequest) => ({ db, user: req.user ?? null });

  app.get('/api/health', (_req, res) => {
    res.json(handleHealthCheck());
  });

  const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 50 * 1024 * 1024 },
    fileFilter: (_req, file, cb) => {
      const ext = path.extname(file.originalname).toLowerCase();
      if (ext !== '.xlsx' && ext !== '.xls') {
        cb(new Error('يرجى رفع ملف Excel بصيغة .xlsx فقط'));
        return;
      }
      cb(null, true);
    },
  });

  const requireAuth = createAuthMiddleware(db);

  // ==================== AUTH ROUTES ====================
  app.get('/api/auth/status', (_req, res) => {
    try {
      const hasEnvPasscode = Boolean(process.env.ADMIN_PASSCODE && process.env.ADMIN_PASSCODE.trim().length > 0);
      res.json(handleGetAuthStatus({ db, user: null }, { hasEnvPasscode }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر التحقق من حالة تهيئة النظام');
    }
  });

  app.post('/api/auth/setup-admin', async (req, res) => {
    try {
      const body = (req.body || {}) as {
        username?: string;
        fullName?: string;
        email?: string;
        password?: string;
      };
      const result = await handleSetupAdmin({ db, user: null }, body, {
        hashPassword,
        signToken: (profile) => signToken({ id: profile.id, username: profile.username, role: profile.role }),
      });
      res.status(201).json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر إعداد حساب مدير النظام');
    }
  });

  const LOGIN_MAX_ATTEMPTS = 5;
  const LOGIN_WINDOW_MS = 15 * 60 * 1000;
  const loginAttempts = new Map<string, { count: number; resetAt: number }>();

  app.post('/api/auth/login', async (req, res) => {
    const body = (req.body || {}) as { username?: string; email?: string; password?: string };
    const ip = String(req.ip || req.socket?.remoteAddress || 'unknown').trim();
    const identifier = String(body.email || body.username || '').trim().toLowerCase();
    const rateKey = `${ip}::${identifier}`;
    const now = Date.now();
    if (loginAttempts.size > 500) {
      for (const [k, v] of loginAttempts) {
        if (now >= v.resetAt) loginAttempts.delete(k);
      }
    }
    const existingAttempt = loginAttempts.get(rateKey);
    const attemptEntry =
      !existingAttempt || now >= existingAttempt.resetAt
        ? { count: 0, resetAt: now + LOGIN_WINDOW_MS }
        : existingAttempt;
    if (attemptEntry.count >= LOGIN_MAX_ATTEMPTS) {
      res.status(429).json({
        error: 'تم تجاوز الحد الأقصى لمحاولات تسجيل الدخول. يرجى المحاولة بعد 15 دقيقة.',
      });
      return;
    }
    attemptEntry.count += 1;
    loginAttempts.set(rateKey, attemptEntry);

    try {
      const envPasscode = process.env.ADMIN_PASSCODE?.trim();
      const result = await handleLogin({ db, user: null }, body, {
        verifyPassword,
        verifyEnvPasscode: envPasscode
          ? (plain) => timingSafeEnvPasscodeEqual(plain, envPasscode)
          : undefined,
        signToken: (profile) => signToken({ id: profile.id, username: profile.username, role: profile.role }),
      });
      loginAttempts.delete(rateKey);
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر تسجيل الدخول');
    }
  });

  app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetAuthMe(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر قراءة بيانات الحساب الحالي');
    }
  });

  app.post('/api/auth/change-password', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as { currentPassword?: string; newPassword?: string };
      const result = await handleChangeOwnPassword(ctxFor(req), body, {
        hashPassword,
        verifyPassword,
      });
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر تغيير كلمة المرور');
    }
  });

  // ==================== ANALYTICS ROUTES ====================
  const buildFilter = (req: AuthenticatedRequest) => ({
    source: typeof req.query.source === 'string' ? req.query.source : undefined,
    startDate: typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined,
    endDate: typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined,
    sector: normalizeSectorQueryInput(req.query.sector, req.query.sectors),
  });

  app.get('/api/analytics/dashboard', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetDashboard(ctxFor(req), buildFilter(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل ملخص لوحة القيادة');
    }
  });

  app.get('/api/analytics/sectors', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetSectorsAnalytics(ctxFor(req), buildFilter(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل القطاعات');
    }
  });

  app.get('/api/analytics/branches', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      const result = handleGetBranchesAnalytics(ctxFor(req), buildFilter(req));
      if (result.diagnostics.differenceCount !== 0 || result.diagnostics.consolidatedDuplicateNameCount > 0) {
        console.log('[Branches/Reps Diagnostics]', JSON.stringify(result.diagnostics));
      }
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل الفروع');
    }
  });

  app.get('/api/analytics/reps', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(
        handleGetRepsAnalytics(ctxFor(req), {
          ...buildFilter(req),
          targetMode: typeof req.query.targetMode === 'string' ? req.query.targetMode : undefined,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل المناديب');
    }
  });

  app.put('/api/analytics/reps/target-mode', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handlePutRepTargetMode(ctxFor(req), req.body as { targetMode?: string }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحديث وضع أهداف المناديب');
    }
  });

  app.put('/api/analytics/reps/manual-targets', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      const body = req.body as {
        targets?: RepManualTargetInput[];
        startDate?: string;
        endDate?: string;
        periodKey?: string;
      };
      handlePutRepManualTargets(ctxFor(req), body);
      res.json({ success: true });
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ الأهداف اليدوية للمناديب');
    }
  });

  app.get('/api/analytics/items', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(
        handleGetItemsAnalytics(ctxFor(req), {
          ...buildFilter(req),
          jobTitle: typeof req.query.jobTitle === 'string' ? req.query.jobTitle : undefined,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل الأصناف');
    }
  });

  app.put('/api/analytics/item-category-targets', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      const body = req.body as {
        targets?: ItemCategoryTargetInput[];
        startDate?: string;
        endDate?: string;
        periodKey?: string;
      };
      res.json(handlePutItemCategoryTargets(ctxFor(req), body));
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ أهداف الفئات');
    }
  });

  app.get('/api/analytics/department-manager-rules', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetDepartmentManagerRules(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل قواعد مديري الإدارات');
    }
  });

  app.put('/api/analytics/department-manager-rules', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handlePutDepartmentManagerRules(ctxFor(req), req.body as { rules?: unknown }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ قواعد مديري الإدارات');
    }
  });

  app.get('/api/analytics/timeline', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetTimeline(ctxFor(req), buildFilter(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل السلسلة الزمنية');
    }
  });

  app.get('/api/analytics/transactions', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(
        handleGetTransactions(ctxFor(req), {
          ...buildFilter(req),
          search: typeof req.query.search === 'string' ? req.query.search : undefined,
          linkStatus: typeof req.query.linkStatus === 'string' ? req.query.linkStatus : 'all',
          page: Number(req.query.page || 1),
          pageSize: Number(req.query.pageSize || 50),
          exportAll: req.query.exportAll === '1' || req.query.exportAll === 'true',
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل سجل المعاملات');
    }
  });

  app.get('/api/analytics/returns-bonus', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetReturnsBonus(ctxFor(req), buildFilter(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل المرتجعات والبونص');
    }
  });

  app.get('/api/analytics/commissions', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetCommissions(ctxFor(req), buildFilter(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل العمولات');
    }
  });

  app.get('/api/analytics/commission-rules', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetCommissionRules(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل قواعد العمولات');
    }
  });

  app.put('/api/analytics/commission-rules', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handlePutCommissionRules(ctxFor(req), req.body as { rules?: unknown }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ قواعد العمولات');
    }
  });

  // ==================== COMPETITIONS ROUTES ====================
  app.get('/api/competitions', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleListCompetitions(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل قائمة المسابقات');
    }
  });

  app.get('/api/competitions/analytics', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(
        handleGetCompetitionAnalytics(ctxFor(req), {
          competitionId: typeof req.query.competitionId === 'string' ? req.query.competitionId : null,
          sector: normalizeSectorQueryInput(req.query.sector, req.query.sectors),
          startDate: typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined,
          endDate: typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.get('/api/competitions/:id/analytics', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(
        handleGetCompetitionAnalytics(ctxFor(req), {
          competitionId: req.params.id,
          sector: normalizeSectorQueryInput(req.query.sector, req.query.sectors),
          startDate: typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined,
          endDate: typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل تحليل المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.post('/api/competitions', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        name?: string;
        items?: CompetitionItemInput[];
        group1Label?: string;
        group2Label?: string;
        sectorGroupLabels?: Record<string, { group1Label: string; group2Label: string }>;
      };
      res.status(201).json(handleCreateCompetition(ctxFor(req), body));
    } catch (err) {
      sendRouteError(res, err, 'تعذر إنشاء المسابقة');
    }
  });

  app.put('/api/competitions/:id', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        name?: string;
        isActive?: boolean;
        items?: CompetitionItemInput[];
        sectorScope?: string;
        group1Label?: string;
        group2Label?: string;
        sectorGroupLabels?: Record<string, { group1Label: string; group2Label: string }>;
      };
      res.json(
        handleUpdateCompetition(ctxFor(req), {
          competitionId: Number(req.params.id),
          ...body,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحديث المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.delete('/api/competitions/:id', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleDeleteCompetition(ctxFor(req), { competitionId: Number(req.params.id) }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر حذف المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.put('/api/competitions/:id/targets', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as { targets?: CompetitionTargetInput[] };
      res.json(
        handlePutCompetitionTargets(ctxFor(req), {
          competitionId: Number(req.params.id),
          targets: body.targets,
        })
      );
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ الأهداف الكمية', { treatNotFoundAs404: true });
    }
  });

  // ==================== EXCEL IMPORT & VERSIONING ROUTES ====================
  app.post('/api/import/validate', requireAuth, requireAdmin, upload.single('file'), (req: AuthenticatedRequest, res) => {
    if (!req.file || !req.file.buffer || req.file.buffer.length === 0) {
      res.status(400).json({ error: 'لم يتم إرفاق ملف Excel صالح' });
      return;
    }
    try {
      const decodedFilename = Buffer.from(req.file.originalname, 'latin1').toString('utf8');
      const filename = /[\u0600-\u06FF]/.test(decodedFilename) ? decodedFilename : req.file.originalname;
      res.json(handleValidateImport(ctxFor(req), { bytes: req.file.buffer, filename }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحليل ملف Excel');
    }
  });

  app.post('/api/import/commit', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleCommitImport(ctxFor(req), req.body as { validationToken?: string }));
    } catch (err) {
      sendRouteError(res, err, 'فشل اعتماد البيانات');
    }
  });

  app.get('/api/import/history', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetImportHistory(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل سجل الاستيراد');
    }
  });

  app.post('/api/import/rollback/:batchId', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleRollbackImport(ctxFor(req), { batchId: Number(req.params.batchId) }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر استرجاع النسخة', { treatNotFoundAs404: true });
    }
  });

  app.get('/api/import/template', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      const buffer = Buffer.from(handleGenerateImportTemplate(ctxFor(req)));
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="FMCG_Sales_Template.xlsx"');
      res.send(buffer);
    } catch (err) {
      sendRouteError(res, err, 'تعذر إنشاء قالب Excel');
    }
  });

  app.get('/api/sectors', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetSectors(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل القطاعات');
    }
  });

  // ==================== USER MANAGEMENT ROUTES ====================
  app.get('/api/users', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleListUsers(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل المستخدمين والقطاعات');
    }
  });

  app.post('/api/users', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        username?: string;
        fullName?: string;
        email?: string | null;
        role?: string;
        allowedSectors?: string[];
        password?: string;
        mustChangePassword?: boolean;
      };
      const result = await handleCreateUser(ctxFor(req), body, { hashPassword });
      res.status(201).json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر إنشاء المستخدم الجديد', { treatConflictAs409: true });
    }
  });

  app.post('/api/users/:id/reset-password', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as { temporaryPassword?: string };
      const result = await handleResetUserPassword(
        ctxFor(req),
        { targetId: Number(req.params.id), temporaryPassword: body.temporaryPassword },
        { hashPassword }
      );
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر إعادة تعيين كلمة المرور', { treatNotFoundAs404: true });
    }
  });

  app.patch('/api/users/:id', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        fullName?: string;
        email?: string | null;
        role?: string;
        allowedSectors?: string[];
        isActive?: boolean;
        newPassword?: string;
        mustChangePassword?: boolean;
      };
      const result = await handleUpdateUser(
        ctxFor(req),
        { targetId: Number(req.params.id), ...body },
        { hashPassword }
      );
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحديث بيانات المستخدم', { treatNotFoundAs404: true });
    }
  });

  app.delete('/api/users/:id', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleDeleteUser(ctxFor(req), { targetId: Number(req.params.id) }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر حذف المستخدم', { treatNotFoundAs404: true });
    }
  });

  app.get('/api/admin/supabase-status', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const url = String(process.env.VITE_SUPABASE_URL || '').trim();
      const anonKey = String(process.env.VITE_SUPABASE_ANON_KEY || '').trim();
      const configured = Boolean(url && anonKey && /^https?:\/\//i.test(url));
      res.json(await handleGetSupabaseStatus(ctxFor(req), { configured }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر التحقق من حالة الاتصال بـ Supabase');
    }
  });

  // ==================== SMART AUDITOR & RUNTIME ERROR MONITORING ROUTES ====================
  // Any authenticated user's client runtime errors are recorded silently for Admin inspection
  app.post('/api/audit/runtime-errors', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        kind?: string;
        tabName?: string;
        message?: string;
        stack?: string;
        sourceUrl?: string;
        lineNo?: number;
        colNo?: number;
      };
      const { recorded, id } = handleRecordRuntimeError(ctxFor(req), body);
      res.status(201).json({ recorded, id });
    } catch (err) {
      sendRouteError(res, err, 'تعذر تسجيل الخطأ البرمجي');
    }
  });

  app.get('/api/admin/audit/latest', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleRunSmartAudit(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تشغيل المراجعة الذكية');
    }
  });

  app.post('/api/admin/audit/run', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleRunSmartAudit(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تشغيل المراجعة الذكية');
    }
  });

  app.post('/api/admin/audit/ai-analyze', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const result = await handleAiAnalyzeAudit(ctxFor(req), {
        runAiFn: () => enrichAuditWithGemini(db, req.user!),
      });
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر إجراء التحليل الإضافي عبر الذكاء الاصطناعي');
    }
  });

  app.post('/api/admin/audit/autofix', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as { actionType?: string; findingCode?: string };
      res.json(handleAuditAutofix(ctxFor(req), body));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تنفيذ الإصلاح التلقائي');
    }
  });

  app.post('/api/admin/audit/rollback/:backupId', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleAuditRollback(ctxFor(req), { backupId: Number(req.params.backupId) }));
    } catch (err) {
      sendRouteError(res, err, 'تعذر استعادة النسخة الاحتياطية', { treatNotFoundAs404: true });
    }
  });

  // ==================== EXPORT PROJECT ZIP FOR WINDOWS 10 ====================
  app.get('/api/admin/export-project-zip', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const payload = await handleExportProjectZip(ctxFor(req), {
        buildExport: async () => {
          const zip = new JSZip();
          const rootDir = __dirname;
          const includeRoots = [
            'package.json',
            'tsconfig.json',
            'vite.config.ts',
            'index.html',
            'metadata.json',
            'vercel.json',
            '.env.example',
            'server.ts',
            'core',
            'src',
            'server',
            'supabase',
            'tests',
          ];

          const addPathToZip = (relPath: string) => {
            const abs = path.resolve(rootDir, relPath);
            if (!abs.startsWith(rootDir + path.sep) || !fs.existsSync(abs)) return;
            const stat = fs.statSync(abs);
            if (stat.isDirectory()) {
              for (const entry of fs.readdirSync(abs)) {
                if (entry === 'node_modules' || entry === 'dist' || entry === '.git') continue;
                addPathToZip(path.join(relPath, entry));
              }
            } else {
              zip.file(relPath.replace(/\\/g, '/'), fs.readFileSync(abs));
            }
          };

          for (const item of includeRoots) {
            addPathToZip(item);
          }

          zip.file(
            'README_WINDOWS.txt',
            [
              'Sales Performance Dashboard - Windows 10 Setup Guide',
              '====================================================',
              '1. Install Node.js v20+ or v22+ LTS from https://nodejs.org',
              '2. Open Command Prompt (CMD) or PowerShell inside this folder',
              '3. Run: npm install',
              '4. Run: npm run build',
              '5. Run: npm start',
              '6. Open browser at: http://localhost:3000',
              '',
              'Run calculation verification tests anytime via: npm test',
            ].join('\r\n')
          );

          const zipBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
          return {
            bytes: zipBuf,
            filename: 'sales-performance-dashboard.zip',
            contentType: 'application/zip',
          };
        },
      });
      res.setHeader('Content-Type', payload.contentType);
      res.setHeader('Content-Disposition', `attachment; filename="${payload.filename}"`);
      res.send(Buffer.from(payload.bytes));
    } catch (err) {
      sendRouteError(res, err, 'تعذر إنشاء ملف ZIP');
    }
  });

  // Error handler for multer & API routes
  app.use((err: unknown, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    if (res.headersSent) return;
    const errObj = err as { status?: number; statusCode?: number; name?: string; message?: string };
    const isClientErr =
      errObj?.name === 'MulterError' ||
      errObj?.name === 'SyntaxError' ||
      (typeof errObj?.status === 'number' && errObj.status >= 400 && errObj.status < 500) ||
      (typeof errObj?.statusCode === 'number' && errObj.statusCode >= 400 && errObj.statusCode < 500);
    const status = isClientErr ? Number(errObj?.status || errObj?.statusCode || 400) : 500;
    const msg = isClientErr && errObj?.message
      ? errObj.message
      : status >= 500
        ? 'حدث خطأ داخلي في الخادم'
        : 'طلب غير صالح';
    res.status(status).json({ error: msg });
  });

  // ==================== VITE / STATIC SERVING ====================
  if (!isProd) {
    let viteMiddleware: express.RequestHandler | null = null;
    const hmrDisabled = process.env.DISABLE_HMR === 'true';
    const viteReady = createViteServer({
      server: {
        middlewareMode: true,
        hmr: hmrDisabled ? false : { server: httpServer },
      },
      appType: 'spa',
    })
      .then((vite) => {
        viteMiddleware = vite.middlewares;
        return vite;
      })
      .catch((err) => {
        console.error('Failed to initialize Vite dev middleware:', err);
        throw err;
      });

    app.use(async (req, res, next) => {
      try {
        if (!viteMiddleware) {
          await viteReady;
        }
        viteMiddleware!(req, res, next);
      } catch (err) {
        next(err);
      }
    });
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  httpServer.listen(PORT, '0.0.0.0', () => {
    console.log(`Sales Performance BI Server running at http://localhost:${PORT}`);
  });
}

startServer();
