import {
  executeAutoFix,
  recordRuntimeError,
  rollbackAutoFix,
  runSmartAudit,
} from '../../server/smart-audit-core.ts';
import type { AutoFixActionType } from '../../src/types/bi.ts';
import {
  HandlerHttpError,
  normalizeHandlerError,
  requireHandlerAdmin,
  requireHandlerUser,
  type HandlerContext,
} from './types.ts';

export const ALLOWED_AUTOFIX_ACTIONS = new Set<AutoFixActionType>([
  'FIX_NON_FINITE_NUMBERS',
  'FIX_DUPLICATE_BRANCH_RECORDS',
  'FIX_DUPLICATE_ITEM_CATALOG',
  'FIX_SYNC_COMPETITION_TARGET_TOTALS',
  'FIX_CANONICALIZE_TARGETS_AND_SCOPES',
  'FIX_RESOLVE_RUNTIME_ERRORS',
]);

export function handleHealthCheck(opts?: { mode?: 'server' | 'client' | 'supabase' }) {
  if (opts?.mode) {
    return { status: 'ok' as const, mode: opts.mode };
  }
  return { status: 'ok' as const };
}

export async function handleGetSupabaseStatus(
  ctx: HandlerContext,
  opts: {
    configured: boolean;
    checkFn?: () => Promise<{ ok: boolean; userCount: number; message: string }>;
  }
): Promise<{ configured: boolean; ok: boolean; userCount: number; message: string }> {
  requireHandlerAdmin(ctx.user);

  if (opts.checkFn) {
    try {
      const res = await opts.checkFn();
      return {
        configured: opts.configured,
        ...res,
      };
    } catch (err) {
      throw normalizeHandlerError(err, 'تعذر التحقق من حالة الاتصال بـ Supabase');
    }
  }

  return {
    configured: opts.configured,
    ok: opts.configured,
    userCount: 0,
    message: opts.configured
      ? 'تم العثور على متغيرات VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY.'
      : 'يعمل التطبيق حالياً على قاعدة SQLite المحلية. للربط السحابي المشترك على Vercel، أضف متغيرات VITE_SUPABASE_URL و VITE_SUPABASE_ANON_KEY ونفذ كود SQL المرفق.',
  };
}

export function handleRecordRuntimeError(
  ctx: HandlerContext,
  input: {
    kind?: string;
    tabName?: string;
    message?: string;
    stack?: string;
    sourceUrl?: string;
    lineNo?: number;
    colNo?: number;
  }
) {
  const u = requireHandlerUser(ctx.user);
  const msg = String(input.message || '').trim();
  if (!msg) {
    throw new HandlerHttpError(400, 'رسالة الخطأ مطلوبة');
  }
  try {
    const log = recordRuntimeError(ctx.db, { id: u.id, username: u.username }, input);
    return { recorded: true as const, id: log.id, log };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تسجيل الخطأ البرمجي');
  }
}

export function handleRunSmartAudit(
  ctx: HandlerContext,
  opts?: { aiConfigured?: boolean }
) {
  const admin = requireHandlerAdmin(ctx.user);
  try {
    const report = runSmartAudit(
      ctx.db,
      admin,
      opts?.aiConfigured !== undefined ? { aiConfigured: opts.aiConfigured } : undefined
    );
    return { report };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تشغيل المراجعة الذكية');
  }
}

export async function handleAiAnalyzeAudit<T = unknown>(
  ctx: HandlerContext,
  opts?: {
    runAiFn?: () => Promise<T>;
    aiConfigured?: boolean;
  }
) {
  const admin = requireHandlerAdmin(ctx.user);

  if (opts?.runAiFn) {
    try {
      return await opts.runAiFn();
    } catch (err) {
      const normalized = normalizeHandlerError(
        err,
        'تعذر إجراء التحليل الإضافي عبر الذكاء الاصطناعي'
      );
      throw new HandlerHttpError(502, normalized.message);
    }
  }

  try {
    const report = runSmartAudit(ctx.db, admin, {
      aiConfigured: opts?.aiConfigured ?? false,
    });
    return {
      usedAi: false,
      aiSummary:
        'يعمل المراجع الذكي في وضع المتصفح المحلي بمحرك القواعد الكامل بدون الحاجة إلى خادم خارجي.',
      report,
    };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تشغيل المراجعة الذكية');
  }
}

export function handleAuditAutofix(
  ctx: HandlerContext,
  input: { actionType?: string; findingCode?: string },
  opts?: { aiConfigured?: boolean }
) {
  const admin = requireHandlerAdmin(ctx.user);
  if (!input.actionType || !ALLOWED_AUTOFIX_ACTIONS.has(input.actionType as AutoFixActionType)) {
    throw new HandlerHttpError(400, 'نوع الإصلاح التلقائي غير مدعوم');
  }
  try {
    return executeAutoFix(
      ctx.db,
      admin,
      input.actionType as AutoFixActionType,
      input.findingCode,
      opts?.aiConfigured !== undefined ? { aiConfigured: opts.aiConfigured } : undefined
    );
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تنفيذ الإصلاح التلقائي');
  }
}

export function handleAuditRollback(
  ctx: HandlerContext,
  input: { backupId: number },
  opts?: { aiConfigured?: boolean }
) {
  const admin = requireHandlerAdmin(ctx.user);
  const backupId = Number(input.backupId);
  if (!Number.isInteger(backupId) || backupId <= 0) {
    throw new HandlerHttpError(400, 'معرف النسخة الاحتياطية غير صالح');
  }
  try {
    return rollbackAutoFix(
      ctx.db,
      admin,
      backupId,
      opts?.aiConfigured !== undefined ? { aiConfigured: opts.aiConfigured } : undefined
    );
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر استعادة النسخة الاحتياطية', { treatNotFoundAs404: true });
  }
}

export async function handleExportProjectZip(
  ctx: HandlerContext,
  opts: {
    buildExport: () => Promise<{ bytes: Uint8Array; filename: string; contentType: string }>;
  }
): Promise<{ bytes: Uint8Array; filename: string; contentType: string }> {
  requireHandlerAdmin(ctx.user);
  try {
    return await opts.buildExport();
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر إنشاء ملف التصدير');
  }
}
