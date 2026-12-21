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
  getDynamicActiveSectors as getDynamicActiveSectorsShared,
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
  parseStrictUserRole,
  sanitizeSectorsInput,
} from './core/handlers/index.ts';
import type {
  ItemCategoryTargetInput,
  RepManualTargetInput,
} from './server/analytics-engine.ts';
import {
  createCompetition,
  deleteCompetition,
  getAvailableCatalogItems,
  getCompetitionAnalytics,
  listCompetitions,
  saveCompetitionTargets,
  updateCompetition,
  type CompetitionItemInput,
  type CompetitionTargetInput,
} from './server/competitions-engine.ts';
import {
  assertProductionSessionSecret,
  AuthorizationError,
  createAuthMiddleware,
  hashPassword,
  mapDbUserToProfile,
  requireAdmin,
  requireTargetEditor,
  signToken,
  verifyPassword,
  type AuthenticatedRequest,
  type DbUserRow,
} from './server/auth.ts';
import { initDatabase } from './server/db.ts';
import {
  enrichAuditWithGemini,
  executeAutoFix,
  recordRuntimeError,
  rollbackAutoFix,
  runSmartAudit,
} from './server/smart-auditor.ts';
import type { AutoFixActionType, UserRole } from './src/types/bi.ts';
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

const VALIDATION_ERROR_PATTERN =
  /(غير صالح|غير صالحة|مطلوب|انتهت صلاحية|YYYY-MM|صيغة|ورقة|عمود|فشل قراءة|مفقودة|تعدد الأشهر|لا يمكن|يجب |invalid|required|missing|must be|period_key|expired|format|duplicate|already exists)/i;

function sendRouteError(
  res: express.Response,
  err: unknown,
  fallbackMsg: string,
  options?: { treatNotFoundAs404?: boolean }
): void {
  if (err instanceof AuthorizationError) {
    res.status(403).json({ error: err.message });
    return;
  }

  const errObj = err as { statusCode?: unknown; status?: unknown; code?: unknown; name?: unknown; message?: unknown } | null;
  const explicitStatus =
    typeof errObj?.statusCode === 'number'
      ? errObj.statusCode
      : typeof errObj?.status === 'number'
        ? errObj.status
        : null;
  if (explicitStatus && explicitStatus >= 400 && explicitStatus < 500) {
    res.status(explicitStatus).json({
      error: err instanceof Error && err.message ? err.message : fallbackMsg,
    });
    return;
  }

  const errName = typeof errObj?.name === 'string' ? errObj.name : '';
  const errCode = typeof errObj?.code === 'string' ? errObj.code : '';
  const isInternalRuntimeError =
    errName === 'SqliteError' ||
    errName === 'TypeError' ||
    errName === 'ReferenceError' ||
    errName === 'RangeError' ||
    errCode.startsWith('SQLITE_');

  if (!isInternalRuntimeError && err instanceof Error) {
    const msg = err.message || '';
    if (options?.treatNotFoundAs404 && /(غير موجود|not found)/i.test(msg)) {
      res.status(404).json({ error: msg || fallbackMsg });
      return;
    }
    if (VALIDATION_ERROR_PATTERN.test(msg)) {
      res.status(400).json({ error: msg || fallbackMsg });
      return;
    }
  }

  console.error('[server-error]', fallbackMsg, err);
  res.status(500).json({ error: fallbackMsg });
}

async function startServer() {
  assertProductionSessionSecret();
  const db = initDatabase();
  const app = express();
  const httpServer = http.createServer(app);
  app.use(express.json({ limit: '5mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ status: 'ok' });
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
    const adminCountRow = db
      .prepare(`SELECT COUNT(*) AS cnt FROM users WHERE role = 'admin' AND is_active = 1`)
      .get() as { cnt: number };
    const hasEnvPasscode = Boolean(process.env.ADMIN_PASSCODE && process.env.ADMIN_PASSCODE.trim().length > 0);
    res.json({
      needsSetup: adminCountRow.cnt === 0,
      hasEnvPasscode,
    });
  });

  app.post('/api/auth/setup-admin', (req, res) => {
    const existingAdmin = db
      .prepare(`SELECT COUNT(*) AS cnt FROM users WHERE role = 'admin'`)
      .get() as { cnt: number };

    if (existingAdmin.cnt > 0) {
      res.status(403).json({ error: 'تم إعداد حساب مدير النظام مسبقًا. يرجى تسجيل الدخول.' });
      return;
    }

    const { username, fullName, email, password } = req.body as {
      username?: string;
      fullName?: string;
      email?: string;
      password?: string;
    };

    const cleanUsername = String(username || '').trim().toLowerCase();
    const cleanName = String(fullName || '').trim();
    const cleanPass = String(password || '');

    if (!cleanUsername || cleanUsername.length < 3) {
      res.status(400).json({ error: 'يجب أن يكون اسم المستخدم 3 أحرف على الأقل' });
      return;
    }
    if (!cleanName) {
      res.status(400).json({ error: 'يرجى إدخال الاسم الكامل' });
      return;
    }
    if (cleanPass.length < 8) {
      res.status(400).json({ error: 'يجب أن تكون كلمة المرور 8 أحرف على الأقل' });
      return;
    }

    const now = new Date().toISOString();
    const pwHash = hashPassword(cleanPass);

    const result = db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (?, ?, ?, 'admin', ?, ?, 0, 1, ?)`
      )
      .run(cleanUsername, cleanName, email ? String(email).trim() : null, JSON.stringify(['ALL']), pwHash, now);

    const createdRow = db
      .prepare('SELECT * FROM users WHERE id = ?')
      .get(Number(result.lastInsertRowid)) as DbUserRow;
    const profile = mapDbUserToProfile(createdRow);
    const token = signToken({ id: profile.id, username: profile.username, role: profile.role });

    res.status(201).json({ token, user: profile });
  });

  app.post('/api/auth/login', (req, res) => {
    const { username, password } = req.body as { username?: string; password?: string };
    const cleanUsername = String(username || '').trim().toLowerCase();
    const cleanPass = String(password || '');

    if (!cleanUsername || !cleanPass) {
      res.status(400).json({ error: 'يرجى إدخال اسم المستخدم وكلمة المرور' });
      return;
    }

    const row = db
      .prepare('SELECT * FROM users WHERE lower(username) = ?')
      .get(cleanUsername) as DbUserRow | undefined;

    if (!row || row.is_active !== 1) {
      res.status(401).json({ error: 'بيانات الدخول غير صحيحة أو الحساب غير مفعل' });
      return;
    }

    const envPasscode = process.env.ADMIN_PASSCODE?.trim();
    const envMatches = Boolean(
      envPasscode && row.role === 'admin' && timingSafeEnvPasscodeEqual(cleanPass, envPasscode)
    );
    const hashMatches = verifyPassword(cleanPass, row.password_hash);

    if (!envMatches && !hashMatches) {
      res.status(401).json({ error: 'بيانات الدخول غير صحيحة' });
      return;
    }

    const profile = mapDbUserToProfile(row);
    const token = signToken({ id: profile.id, username: profile.username, role: profile.role });
    res.json({ token, user: profile });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
    res.json({ user: req.user });
  });

  app.post('/api/auth/change-password', requireAuth, (req: AuthenticatedRequest, res) => {
    const { currentPassword, newPassword } = req.body as { currentPassword?: string; newPassword?: string };
    if (!newPassword || newPassword.length < 8) {
      res.status(400).json({ error: 'كلمة المرور الجديدة يجب أن لا تقل عن 8 أحرف' });
      return;
    }
    const row = db.prepare('SELECT * FROM users WHERE id = ?').get(req.user!.id) as DbUserRow | undefined;
    if (!row || !verifyPassword(String(currentPassword || ''), row.password_hash)) {
      res.status(400).json({ error: 'كلمة المرور الحالية غير صحيحة' });
      return;
    }
    if (row.must_change_password === 1 && String(currentPassword || '') === newPassword) {
      res.status(400).json({ error: 'كلمة المرور الجديدة يجب أن تختلف عن كلمة المرور المبدئية' });
      return;
    }
    db.prepare('UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?').run(
      hashPassword(newPassword),
      req.user!.id
    );
    const updatedRow = db.prepare('SELECT * FROM users WHERE id = ?').get(req.user!.id) as DbUserRow;
    res.json({ success: true, user: mapDbUserToProfile(updatedRow) });
  });

  // ==================== ANALYTICS ROUTES ====================
  const buildFilter = (req: AuthenticatedRequest) => ({
    source: typeof req.query.source === 'string' ? req.query.source : undefined,
    startDate: typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined,
    endDate: typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined,
    sector: normalizeSectorQueryInput(req.query.sector, req.query.sectors),
  });
  const ctxFor = (req: AuthenticatedRequest) => ({ db, user: req.user ?? null });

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
  app.get('/api/competitions', requireAuth, (_req, res) => {
    const competitions = listCompetitions(db);
    const catalogItems = getAvailableCatalogItems(db);
    res.json({ competitions, catalogItems });
  });

  app.get('/api/competitions/analytics', requireAuth, (req: AuthenticatedRequest, res) => {
    const compIdRaw = req.query.competitionId ? Number(req.query.competitionId) : null;
    const compId = compIdRaw && Number.isInteger(compIdRaw) && compIdRaw > 0 ? compIdRaw : null;
    const sector = normalizeSectorQueryInput(req.query.sector, req.query.sectors);
    const startDate = typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined;
    const endDate = typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined;

    const data = getCompetitionAnalytics(db, req.user!, compId, { sector, startDate, endDate });
    res.json(data);
  });

  app.get('/api/competitions/:id/analytics', requireAuth, (req: AuthenticatedRequest, res) => {
    const compIdRaw = Number(req.params.id);
    const compId = Number.isInteger(compIdRaw) && compIdRaw > 0 ? compIdRaw : null;
    const sector = normalizeSectorQueryInput(req.query.sector, req.query.sectors);
    const startDate = typeof req.query.startDate === 'string' ? req.query.startDate.trim() : undefined;
    const endDate = typeof req.query.endDate === 'string' ? req.query.endDate.trim() : undefined;

    const data = getCompetitionAnalytics(db, req.user!, compId, { sector, startDate, endDate });
    res.json(data);
  });

  app.post('/api/competitions', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const { name, items, group1Label, group2Label, sectorGroupLabels } = req.body as {
      name?: string;
      items?: CompetitionItemInput[];
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: Record<string, { group1Label: string; group2Label: string }>;
    };
    try {
      const created = createCompetition(
        db,
        { id: req.user!.id },
        { name: String(name || ''), items, group1Label, group2Label, sectorGroupLabels }
      );
      res.status(201).json({ competition: created });
    } catch (err) {
      sendRouteError(res, err, 'تعذر إنشاء المسابقة');
    }
  });

  app.put('/api/competitions/:id', requireAuth, requireAdmin, (req, res) => {
    const compId = Number(req.params.id);
    if (!Number.isInteger(compId) || compId <= 0) {
      res.status(400).json({ error: 'معرف المسابقة غير صالح' });
      return;
    }
    const { name, isActive, items, sectorScope, group1Label, group2Label, sectorGroupLabels } = req.body as {
      name?: string;
      isActive?: boolean;
      items?: CompetitionItemInput[];
      sectorScope?: string;
      group1Label?: string;
      group2Label?: string;
      sectorGroupLabels?: Record<string, { group1Label: string; group2Label: string }>;
    };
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
      res.json({ competition: updated });
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحديث المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.delete('/api/competitions/:id', requireAuth, requireAdmin, (req, res) => {
    const compId = Number(req.params.id);
    if (!Number.isInteger(compId) || compId <= 0) {
      res.status(400).json({ error: 'معرف المسابقة غير صالح' });
      return;
    }
    try {
      deleteCompetition(db, compId);
      res.json({ success: true });
    } catch (err) {
      sendRouteError(res, err, 'تعذر حذف المسابقة', { treatNotFoundAs404: true });
    }
  });

  app.put('/api/competitions/:id/targets', requireAuth, requireTargetEditor, (req: AuthenticatedRequest, res) => {
    const compId = Number(req.params.id);
    if (!Number.isInteger(compId) || compId <= 0) {
      res.status(400).json({ error: 'معرف المسابقة غير صالح' });
      return;
    }
    const { targets } = req.body as {
      targets?: CompetitionTargetInput[];
    };
    if (!Array.isArray(targets)) {
      res.status(400).json({ error: 'صيغة الأهداف غير صالحة' });
      return;
    }
    try {
      saveCompetitionTargets(db, compId, targets, req.user!);
      res.json({ success: true });
    } catch (err) {
      sendRouteError(res, err, 'تعذر حفظ الأهداف الكمية');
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

  const getDynamicActiveSectors = (): string[] => getDynamicActiveSectorsShared(db);

  app.get('/api/sectors', requireAuth, (req: AuthenticatedRequest, res) => {
    try {
      res.json(handleGetSectors(ctxFor(req)));
    } catch (err) {
      sendRouteError(res, err, 'تعذر تحميل القطاعات');
    }
  });

  // ==================== USER MANAGEMENT ROUTES ====================
  app.get('/api/users', requireAuth, requireAdmin, (_req, res) => {
    const rows = db.prepare('SELECT * FROM users ORDER BY id ASC').all() as DbUserRow[];
    res.json({ users: rows.map(mapDbUserToProfile), availableSectors: getDynamicActiveSectors() });
  });

  app.post('/api/users', requireAuth, requireAdmin, (req, res) => {
    const { username, fullName, email, role, allowedSectors, password, mustChangePassword } = req.body as {
      username?: string;
      fullName?: string;
      email?: string;
      role?: string;
      allowedSectors?: string[];
      password?: string;
      mustChangePassword?: boolean;
    };

    const cleanUsername = String(username || '').trim().toLowerCase();
    const cleanName = String(fullName || '').trim();
    const cleanPass = String(password || '');
    const cleanRole = parseStrictUserRole(role ?? 'standard_user');
    const forceFirstChange = typeof mustChangePassword === 'boolean' ? mustChangePassword : true;

    if (!cleanRole) {
      res.status(400).json({ error: 'الدور الوظيفي المحدد غير صالح' });
      return;
    }
    if (!cleanUsername || cleanUsername.length < 3) {
      res.status(400).json({ error: 'اسم المستخدم يجب أن يكون 3 أحرف على الأقل' });
      return;
    }
    if (!cleanName) {
      res.status(400).json({ error: 'يرجى إدخال الاسم الكامل' });
      return;
    }
    if (cleanPass.length < 8) {
      res.status(400).json({ error: 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف' });
      return;
    }

    const exists = db.prepare('SELECT id FROM users WHERE lower(username) = ?').get(cleanUsername);
    if (exists) {
      res.status(409).json({ error: 'اسم المستخدم مسجل بالفعل' });
      return;
    }

    const availableSectors = getDynamicActiveSectors();
    const sectors = cleanRole === 'admin' ? ['ALL'] : sanitizeSectorsInput(allowedSectors, availableSectors);
    if (cleanRole !== 'admin' && sectors.length === 0) {
      res.status(400).json({ error: 'يرجى تحديد قطاع واحد على الأقل لهذا المستخدم' });
      return;
    }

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
        hashPassword(cleanPass),
        forceFirstChange ? 1 : 0,
        now
      );

    const created = db.prepare('SELECT * FROM users WHERE id = ?').get(Number(resInsert.lastInsertRowid)) as DbUserRow;
    res.status(201).json({ user: mapDbUserToProfile(created) });
  });

  app.post('/api/users/:id/reset-password', requireAuth, requireAdmin, (req, res) => {
    const targetId = Number(req.params.id);
    const { temporaryPassword } = req.body as { temporaryPassword?: string };
    const cleanPass = String(temporaryPassword || '');
    if (cleanPass.length < 8) {
      res.status(400).json({ error: 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف' });
      return;
    }
    const existing = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as DbUserRow | undefined;
    if (!existing) {
      res.status(404).json({ error: 'المستخدم غير موجود' });
      return;
    }
    db.prepare('UPDATE users SET password_hash = ?, must_change_password = 1 WHERE id = ?').run(
      hashPassword(cleanPass),
      targetId
    );
    const updated = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as DbUserRow;
    res.json({ user: mapDbUserToProfile(updated) });
  });

  app.patch('/api/users/:id', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const targetId = Number(req.params.id);
    const existing = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as DbUserRow | undefined;
    if (!existing) {
      res.status(404).json({ error: 'المستخدم غير موجود' });
      return;
    }

    const { fullName, email, role, allowedSectors, isActive, newPassword, mustChangePassword } = req.body as {
      fullName?: string;
      email?: string | null;
      role?: string;
      allowedSectors?: string[];
      isActive?: boolean;
      newPassword?: string;
      mustChangePassword?: boolean;
    };

    let nextRole: UserRole =
      existing.role === 'admin'
        ? 'admin'
        : existing.role === 'sector_manager'
          ? 'sector_manager'
          : 'standard_user';

    if (role !== undefined) {
      const parsed = parseStrictUserRole(role);
      if (!parsed) {
        res.status(400).json({ error: 'الدور الوظيفي المحدد غير صالح' });
        return;
      }
      nextRole = parsed;
    }

    const nextActive = typeof isActive === 'boolean' ? (isActive ? 1 : 0) : existing.is_active;

    if (targetId === req.user!.id && (nextRole !== 'admin' || nextActive === 0)) {
      res.status(400).json({ error: 'لا يمكنك تعطيل حسابك أو خفض صلاحيتك أثناء تسجيل الدخول' });
      return;
    }

    const availableSectors = getDynamicActiveSectors();
    let nextSectorsJson = existing.allowed_sectors;
    if (nextRole === 'admin') {
      nextSectorsJson = JSON.stringify(['ALL']);
    } else if (allowedSectors !== undefined) {
      const cleaned = sanitizeSectorsInput(allowedSectors, availableSectors);
      if (cleaned.length === 0) {
        res.status(400).json({ error: 'يرجى تحديد قطاع واحد على الأقل لهذا المستخدم' });
        return;
      }
      nextSectorsJson = JSON.stringify(cleaned);
    } else {
      // Ensure existing sectors are non-empty when demoting from admin without explicit sector list
      let existingList: string[] = [];
      try {
        const parsed = JSON.parse(existing.allowed_sectors);
        if (Array.isArray(parsed)) existingList = sanitizeSectorsInput(parsed, availableSectors);
      } catch {
        existingList = [];
      }
      if (existingList.length === 0) {
        res.status(400).json({ error: 'يرجى تحديد قطاع واحد على الأقل لهذا المستخدم' });
        return;
      }
      nextSectorsJson = JSON.stringify(existingList);
    }

    if (newPassword && newPassword.length > 0 && newPassword.length < 8) {
      res.status(400).json({ error: 'كلمة المرور الجديدة يجب أن تكون 8 أحرف على الأقل' });
      return;
    }
    const hasNewPass = Boolean(newPassword && newPassword.length >= 8);
    const nextHash = hasNewPass ? hashPassword(newPassword!) : existing.password_hash;
    const nextMustChange =
      typeof mustChangePassword === 'boolean'
        ? mustChangePassword
          ? 1
          : 0
        : hasNewPass
          ? 0
          : existing.must_change_password;

    db.prepare(
      `UPDATE users
       SET full_name = ?, email = ?, role = ?, allowed_sectors = ?, is_active = ?, password_hash = ?, must_change_password = ?
       WHERE id = ?`
    ).run(
      fullName ? String(fullName).trim() : existing.full_name,
      email !== undefined ? (email ? String(email).trim() : null) : existing.email,
      nextRole,
      nextSectorsJson,
      nextActive,
      nextHash,
      nextMustChange,
      targetId
    );

    const updated = db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as DbUserRow;
    res.json({ user: mapDbUserToProfile(updated) });
  });

  app.delete('/api/users/:id', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const targetId = Number(req.params.id);
    if (targetId === req.user!.id) {
      res.status(400).json({ error: 'لا يمكنك حذف حسابك النشط' });
      return;
    }
    db.prepare('DELETE FROM users WHERE id = ?').run(targetId);
    res.json({ success: true });
  });

  app.get('/api/admin/supabase-status', requireAuth, requireAdmin, (_req, res) => {
    const url = String(process.env.VITE_SUPABASE_URL || '').trim();
    const anonKey = String(process.env.VITE_SUPABASE_ANON_KEY || '').trim();
    const configured = Boolean(url && anonKey && /^https?:\/\//i.test(url));
    res.json({
      configured,
      ok: configured,
      userCount: 0,
      message: configured
        ? 'تم العثور على متغيرات VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY.'
        : 'يعمل التطبيق حالياً على قاعدة SQLite المحلية. للربط السحابي المشترك على Vercel، أضف متغيرات VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY ونفذ كود SQL المرفق.',
    });
  });

  // ==================== SMART AUDITOR & RUNTIME ERROR MONITORING ROUTES ====================
  const ALLOWED_AUTOFIX_ACTIONS = new Set<AutoFixActionType>([
    'FIX_NON_FINITE_NUMBERS',
    'FIX_DUPLICATE_BRANCH_RECORDS',
    'FIX_DUPLICATE_ITEM_CATALOG',
    'FIX_SYNC_COMPETITION_TARGET_TOTALS',
    'FIX_CANONICALIZE_TARGETS_AND_SCOPES',
    'FIX_RESOLVE_RUNTIME_ERRORS',
  ]);

  // Any authenticated user's client runtime errors are recorded silently for Admin inspection
  app.post('/api/audit/runtime-errors', requireAuth, (req: AuthenticatedRequest, res) => {
    const body = (req.body || {}) as {
      kind?: string;
      tabName?: string;
      message?: string;
      stack?: string;
      sourceUrl?: string;
      lineNo?: number;
      colNo?: number;
    };
    const msg = String(body.message || '').trim();
    if (!msg) {
      res.status(400).json({ error: 'رسالة الخطأ مطلوبة' });
      return;
    }
    const log = recordRuntimeError(
      db,
      req.user ? { id: req.user.id, username: req.user.username } : undefined,
      body
    );
    res.status(201).json({ recorded: true, id: log.id });
  });

  app.get('/api/admin/audit/latest', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const report = runSmartAudit(db, req.user!);
    res.json({ report });
  });

  app.post('/api/admin/audit/run', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const report = runSmartAudit(db, req.user!);
    res.json({ report });
  });

  app.post('/api/admin/audit/ai-analyze', requireAuth, requireAdmin, async (req: AuthenticatedRequest, res) => {
    try {
      const result = await enrichAuditWithGemini(db, req.user!);
      res.json(result);
    } catch (err) {
      res.status(502).json({
        error: err instanceof Error ? err.message : 'تعذر إجراء التحليل الإضافي عبر الذكاء الاصطناعي',
      });
    }
  });

  app.post('/api/admin/audit/autofix', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const { actionType, findingCode } = req.body as { actionType?: string; findingCode?: string };
    if (!actionType || !ALLOWED_AUTOFIX_ACTIONS.has(actionType as AutoFixActionType)) {
      res.status(400).json({ error: 'نوع الإصلاح التلقائي غير مدعوم' });
      return;
    }
    try {
      const result = executeAutoFix(db, req.user!, actionType as AutoFixActionType, findingCode);
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر تنفيذ الإصلاح التلقائي');
    }
  });

  app.post('/api/admin/audit/rollback/:backupId', requireAuth, requireAdmin, (req: AuthenticatedRequest, res) => {
    const backupId = Number(req.params.backupId);
    if (!Number.isInteger(backupId) || backupId <= 0) {
      res.status(400).json({ error: 'معرف النسخة الاحتياطية غير صالح' });
      return;
    }
    try {
      const result = rollbackAutoFix(db, req.user!, backupId);
      res.json(result);
    } catch (err) {
      sendRouteError(res, err, 'تعذر استعادة النسخة الاحتياطية', { treatNotFoundAs404: true });
    }
  });

  // ==================== EXPORT PROJECT ZIP FOR WINDOWS 10 ====================
  app.get('/api/admin/export-project-zip', requireAuth, requireAdmin, async (_req, res) => {
    try {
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
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', 'attachment; filename="sales-performance-dashboard.zip"');
      res.send(zipBuf);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'تعذر إنشاء ملف ZIP' });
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
