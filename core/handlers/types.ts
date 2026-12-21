import type Database from 'better-sqlite3';
import { canonicalizeSectorName } from '../../server/excel-engine.ts';
import { AuthorizationError } from '../../src/utils/errors.ts';
import type { SalesSource, UserProfile, UserRole } from '../../src/types/bi.ts';

export class HandlerHttpError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.name = 'HandlerHttpError';
    this.status = status;
  }
}

export interface HandlerContext {
  db: Database.Database;
  user: UserProfile | null;
}

export function requireHandlerUser(user: UserProfile | null): UserProfile {
  if (!user) {
    throw new HandlerHttpError(401, 'مطلوب تسجيل الدخول للوصول إلى هذه البيانات');
  }
  return user;
}

export function requireHandlerAdmin(user: UserProfile | null): UserProfile {
  const u = requireHandlerUser(user);
  if (u.role !== 'admin') {
    throw new HandlerHttpError(403, 'هذه العملية متاحة لمدير النظام (Admin) فقط');
  }
  return u;
}

export function requireHandlerTargetEditor(user: UserProfile | null): UserProfile {
  const u = requireHandlerUser(user);
  if (u.role !== 'admin' && u.role !== 'sector_manager') {
    throw new HandlerHttpError(403, 'تعديل الأهداف متاح للأدمن ومدير القطاع أو الإدارة فقط');
  }
  return u;
}

export function parseSalesSource(raw: unknown): SalesSource {
  return raw === 'ZSALES' ? 'ZSALES' : 'VF05N';
}

export function hasAllSectorsMarker(list: string[]): boolean {
  return list.some((s) => {
    const clean = s.trim();
    return clean === 'الكل' || clean.toLowerCase() === 'all';
  });
}

export function parseStrictUserRole(raw: unknown): UserRole | null {
  if (raw === 'admin' || raw === 'sector_manager' || raw === 'standard_user') {
    return raw;
  }
  return null;
}

export function sanitizeSectorsInput(
  raw: unknown,
  availableSectors: string[] = [],
  opts?: { allowAllMarker?: boolean }
): string[] {
  if (!Array.isArray(raw)) return [];
  const list = raw.map((s) => String(s || '').trim()).filter(Boolean);
  if (list.length === 0) return [];
  if (hasAllSectorsMarker(list)) {
    return opts?.allowAllMarker ? ['ALL'] : [];
  }
  const canonical = list.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean);
  // Fail closed: if no authoritative sectors list is available, never accept arbitrary user-supplied names.
  if (!Array.isArray(availableSectors) || availableSectors.length === 0) {
    return [];
  }
  const allowedSet = new Set(
    availableSectors.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean)
  );
  if (allowedSet.size === 0) {
    return [];
  }
  return Array.from(new Set(canonical.filter((s) => allowedSet.has(s))));
}

/**
 * Reads active sectors dynamically from the `sectors` table of the active batch.
 * Contains zero hardcoded sector names so new or renamed sectors appear automatically.
 * Throws HandlerHttpError(500) on database failure instead of masking errors as [].
 */
export function getDynamicActiveSectors(db: Database.Database): string[] {
  try {
    const activeBatch = db
      .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
      .get() as { id: number } | undefined;
    const rows = (
      activeBatch
        ? db
            .prepare(
              `SELECT DISTINCT TRIM(sector_name) AS sector_name
               FROM sectors
               WHERE batch_id = ? AND TRIM(COALESCE(sector_name, '')) <> ''
               ORDER BY TRIM(sector_name) ASC`
            )
            .all(activeBatch.id)
        : db
            .prepare(
              `SELECT DISTINCT TRIM(sector_name) AS sector_name
               FROM sectors
               WHERE TRIM(COALESCE(sector_name, '')) <> ''
               ORDER BY TRIM(sector_name) ASC`
            )
            .all()
    ) as Array<{ sector_name: string }>;
    return Array.from(
      new Set(
        rows
          .map((r) => canonicalizeSectorName(r.sector_name).trim())
          .filter(Boolean)
      )
    );
  } catch (err) {
    console.error('[sectors-error] Failed to query active sectors from database', err);
    throw new HandlerHttpError(500, 'تعذر قراءة قائمة القطاعات من قاعدة البيانات');
  }
}

const VALIDATION_ERROR_PATTERN =
  /(غير صالح|غير صالحة|مطلوب|انتهت صلاحية|YYYY-MM|صيغة|ورقة|عمود|فشل قراءة|مفقودة|تعدد الأشهر|لا يمكن|يجب |invalid|required|missing|must be|period_key|expired|format|لم يتم إرفاق|يرجى تحديد|أقل من|على الأقل)/i;

const CONFLICT_ERROR_PATTERN =
  /(مسجل بالفعل|موجود بالفعل|مكرر|تعارض|already exists|duplicate|conflict)/i;

const NOT_FOUND_ERROR_PATTERN = /(غير موجود|غير موجودة|not found)/i;

const INTERNAL_DB_LEAK_PATTERN =
  /(SQLITE_|SELECT\s|INSERT\s|UPDATE\s|DELETE\s|FROM\s+public\.|\bat\s+\S+:\d+:\d+|stack\b|constraint failed)/i;

const ALLOWED_CLIENT_STATUSES = new Set([400, 401, 403, 404, 409, 422]);

export function normalizeHandlerError(
  err: unknown,
  fallbackMessage: string,
  opts?: { treatNotFoundAs404?: boolean; treatConflictAs409?: boolean }
): HandlerHttpError {
  if (err instanceof HandlerHttpError) {
    if (err.status >= 500) {
      console.error('[handler-error]', fallbackMessage, err);
      const safeMessage = INTERNAL_DB_LEAK_PATTERN.test(err.message)
        ? fallbackMessage
        : err.message || fallbackMessage;
      return new HandlerHttpError(err.status, safeMessage);
    }
    return err;
  }
  if (err instanceof AuthorizationError) {
    return new HandlerHttpError(403, err.message || 'غير مصرح بتنفيذ هذه العملية');
  }

  const errObj = err as {
    name?: unknown;
    code?: unknown;
    status?: unknown;
    statusCode?: unknown;
  } | null;

  const explicitStatus =
    typeof errObj?.statusCode === 'number'
      ? errObj.statusCode
      : typeof errObj?.status === 'number'
        ? errObj.status
        : null;

  const errName = typeof errObj?.name === 'string' ? errObj.name : '';
  const errCode = typeof errObj?.code === 'string' ? errObj.code : '';
  const message = err instanceof Error ? err.message : '';

  const isInternalRuntimeError =
    errName === 'SqliteError' ||
    errName === 'TypeError' ||
    errName === 'ReferenceError' ||
    errName === 'RangeError' ||
    errName === 'SyntaxError' ||
    errName === 'URIError' ||
    errName === 'EvalError' ||
    errCode.startsWith('SQLITE_');

  if (isInternalRuntimeError) {
    console.error('[handler-error]', fallbackMessage, err);
    return new HandlerHttpError(500, fallbackMessage);
  }

  if (explicitStatus !== null) {
    if (ALLOWED_CLIENT_STATUSES.has(explicitStatus)) {
      const safeMsg =
        !message || INTERNAL_DB_LEAK_PATTERN.test(message) ? fallbackMessage : message;
      return new HandlerHttpError(explicitStatus, safeMsg);
    }
    if (explicitStatus >= 500 && explicitStatus <= 599) {
      console.error('[handler-error]', fallbackMessage, err);
      return new HandlerHttpError(500, fallbackMessage);
    }
  }

  if (message && !INTERNAL_DB_LEAK_PATTERN.test(message)) {
    if (opts?.treatNotFoundAs404 && NOT_FOUND_ERROR_PATTERN.test(message)) {
      return new HandlerHttpError(404, message);
    }
    if (
      (opts?.treatConflictAs409 !== false && CONFLICT_ERROR_PATTERN.test(message)) &&
      !/SQLITE_/i.test(errCode)
    ) {
      return new HandlerHttpError(409, message);
    }
    if (VALIDATION_ERROR_PATTERN.test(message)) {
      return new HandlerHttpError(400, message);
    }
  }

  console.error('[handler-error]', fallbackMessage, err);
  return new HandlerHttpError(500, fallbackMessage);
}
