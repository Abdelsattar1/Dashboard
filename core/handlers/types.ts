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

export function sanitizeSectorsInput(raw: unknown, availableSectors: string[] = []): string[] {
  if (!Array.isArray(raw)) return [];
  const list = raw.map((s) => String(s || '').trim()).filter(Boolean);
  if (hasAllSectorsMarker(list)) {
    return ['ALL'];
  }
  const canonical = list.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean);
  if (availableSectors.length === 0) {
    return Array.from(new Set(canonical));
  }
  const allowedSet = new Set(
    availableSectors.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean)
  );
  return Array.from(new Set(canonical.filter((s) => allowedSet.has(s))));
}

/**
 * Reads active sectors dynamically from the `sectors` table of the active batch.
 * Contains zero hardcoded sector names so new or renamed sectors appear automatically.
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
  } catch {
    return [];
  }
}

const VALIDATION_ERROR_PATTERN =
  /(غير صالح|غير صالحة|مطلوب|انتهت صلاحية|YYYY-MM|صيغة|ورقة|عمود|فشل قراءة|مفقودة|تعدد الأشهر|لا يمكن|يجب |invalid|required|missing|must be|period_key|expired|format|duplicate|already exists)/i;

export function normalizeHandlerError(
  err: unknown,
  fallbackMessage: string,
  opts?: { treatNotFoundAs404?: boolean }
): HandlerHttpError {
  if (err instanceof HandlerHttpError) {
    return err;
  }
  if (err instanceof AuthorizationError) {
    return new HandlerHttpError(403, err.message);
  }
  const errObj = err as { name?: unknown; code?: unknown } | null;
  const errName = typeof errObj?.name === 'string' ? errObj.name : '';
  const errCode = typeof errObj?.code === 'string' ? errObj.code : '';
  const isInternalRuntimeError =
    errName === 'SqliteError' ||
    errName === 'TypeError' ||
    errName === 'ReferenceError' ||
    errName === 'RangeError' ||
    errCode.startsWith('SQLITE_');

  const message = err instanceof Error ? err.message : fallbackMessage;
  if (isInternalRuntimeError) {
    return new HandlerHttpError(500, fallbackMessage);
  }
  if (opts?.treatNotFoundAs404 && /غير موجود|not found/i.test(message)) {
    return new HandlerHttpError(404, message);
  }
  if (VALIDATION_ERROR_PATTERN.test(message)) {
    return new HandlerHttpError(400, message || fallbackMessage);
  }
  return new HandlerHttpError(400, message || fallbackMessage);
}
