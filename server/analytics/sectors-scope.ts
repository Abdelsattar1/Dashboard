import type Database from 'better-sqlite3';
import type { UserProfile } from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalizeSectorName,
  normalizeArabic,
} from '../excel-engine.ts';
import { parseSectorFilter } from '../../src/utils/sector-filter.ts';
import {
  type AnalyticsFilterParams,
  extractValidMonthKey,
  getActiveBatch,
  getBatchRealMonths,
} from './core-utils.ts';

export function resolveTargetPeriodKeyForWrite(
  db: Database.Database,
  batchId: number | null,
  opts?: { startDate?: string; endDate?: string; periodKey?: string }
): string {
  const explicit = extractValidMonthKey(opts?.periodKey);
  if (explicit) return explicit;
  const startM = extractValidMonthKey(opts?.startDate);
  const endM = extractValidMonthKey(opts?.endDate);
  if (startM && endM && startM === endM) return startM;
  if (startM && endM && startM !== endM) {
    throw new Error('يرجى تحديد شهر واحد صريح (YYYY-MM) عند حفظ الأهداف بدلاً من نطاق متعدد الشهور لتجنب تداخل الفترات.');
  }
  if (endM && !startM) return endM;
  if (startM && !endM) return startM;
  if (!startM && !endM && batchId !== null) {
    const months = getBatchRealMonths(db, batchId);
    if (months.length === 1) return months[0];
    if (months.length > 1) {
      throw new Error(
        `الدفعة النشطة تحتوي على أكثر من شهر (${months.join('، ')}). يرجى تمرير period_key صريح بصيغة YYYY-MM عند حفظ الأهداف لتجنب إنشاء هدف عام متداخل.`
      );
    }
  }
  return '';
}

export function resolveTargetPeriodKeyForDisplay(
  db: Database.Database,
  batchId: number | null,
  opts?: { startDate?: string; endDate?: string; periodKey?: string }
): string {
  const explicit = extractValidMonthKey(opts?.periodKey);
  if (explicit) return explicit;
  const startM = extractValidMonthKey(opts?.startDate);
  const endM = extractValidMonthKey(opts?.endDate);
  if (startM && endM && startM === endM) return startM;
  if (endM && !startM) return endM;
  if (startM && !endM) return startM;
  if (!startM && !endM && batchId !== null) {
    const months = getBatchRealMonths(db, batchId);
    if (months.length === 1) return months[0];
  }
  return '';
}

export function resolveSectorTargetsForScope(
  db: Database.Database,
  batchId: number,
  params?: { startDate?: string; endDate?: string }
): Map<string, { target: number; isOriginal: boolean }> {
  const dbSectors = db
    .prepare(`SELECT sector_name, monthly_target, is_original_sector FROM sectors WHERE batch_id = ?`)
    .all(batchId) as Array<{ sector_name: string; monthly_target: number; is_original_sector: number }>;

  const result = new Map<string, { target: number; isOriginal: boolean }>();

  let secPeriodRows: Array<{ sector_name: string; period_key: string; monthly_target: number }> = [];
  try {
    secPeriodRows = db
      .prepare(`SELECT sector_name, COALESCE(period_key, '') AS period_key, monthly_target FROM sector_period_targets WHERE batch_id = ?`)
      .all(batchId) as Array<{ sector_name: string; period_key: string; monthly_target: number }>;
  } catch {
    secPeriodRows = [];
  }

  if (secPeriodRows.length === 0) {
    for (const s of dbSectors) {
      result.set(s.sector_name, {
        target: Number(s.monthly_target || 0),
        isOriginal: s.is_original_sector === 1,
      });
    }
    return result;
  }

  const sectorsWithPeriodRows = new Set<string>();
  for (const s of dbSectors) {
    result.set(s.sector_name, {
      target: 0,
      isOriginal: s.is_original_sector === 1,
    });
  }

  const startM = extractValidMonthKey(params?.startDate);
  const endM = extractValidMonthKey(params?.endDate);

  for (const sp of secPeriodRows) {
    const secName = canonicalizeSectorName(sp.sector_name) || sp.sector_name.trim();
    if (!secName) continue;
    sectorsWithPeriodRows.add(secName);
    const pKey = extractValidMonthKey(sp.period_key);
    if (!pKey) continue;
    if (startM && pKey < startM) continue;
    if (endM && pKey > endM) continue;
    const prev = result.get(secName) ?? {
      target: 0,
      isOriginal: ORIGINAL_SECTORS.includes(secName as (typeof ORIGINAL_SECTORS)[number]),
    };
    prev.target = Number((prev.target + Number(sp.monthly_target || 0)).toFixed(2));
    result.set(secName, prev);
  }

  if (!startM && !endM) {
    for (const s of dbSectors) {
      if (!sectorsWithPeriodRows.has(s.sector_name)) {
        result.set(s.sector_name, {
          target: Number(s.monthly_target || 0),
          isOriginal: s.is_original_sector === 1,
        });
      }
    }
  }

  return result;
}

export function loadActiveSectorsFromDb(db?: Database.Database, batchId?: number | null): string[] {
  if (db) {
    try {
      let targetBatchId = batchId ?? null;
      if (targetBatchId === null) {
        const active = getActiveBatch(db);
        targetBatchId = active?.id ?? null;
      }
      if (targetBatchId !== null) {
        const rows = db
          .prepare(`SELECT DISTINCT sector_name FROM sectors WHERE batch_id = ?`)
          .all(targetBatchId) as Array<{ sector_name: string }>;
        const dbSet = new Set<string>();
        for (const r of rows) {
          const canon = canonicalizeSectorName(r.sector_name);
          if (canon) dbSet.add(canon);
        }
        if (dbSet.size > 0) {
          const orderedOriginals = ORIGINAL_SECTORS.filter((s) => dbSet.has(s));
          const customSectors = Array.from(dbSet).filter(
            (s) => !(ORIGINAL_SECTORS as readonly string[]).includes(s)
          );
          return [...orderedOriginals, ...customSectors];
        }
      }
    } catch {
      // Fallback to baseline original sectors only if table/batch is unavailable
    }
  }
  return [...ORIGINAL_SECTORS];
}

export function resolveAuthorizedSectors(
  user: UserProfile,
  db?: Database.Database,
  batchId?: number | null
): string[] {
  if (user.role === 'admin') {
    return loadActiveSectorsFromDb(db, batchId);
  }
  const normalized = (Array.isArray(user.allowedSectors) ? user.allowedSectors : [])
    .map((s) => canonicalizeSectorName(s))
    .filter(Boolean);
  if (normalized.some((s) => normalizeArabic(s) === 'الكل' || normalizeArabic(s) === 'all')) {
    return loadActiveSectorsFromDb(db, batchId);
  }
  return Array.from(new Set(normalized));
}

export function buildScopeFilter(
  user: UserProfile,
  params: AnalyticsFilterParams,
  batchId: number,
  alias = 'sr',
  db?: Database.Database
): { sql: string; args: unknown[]; authorizedSectors: string[] } {
  const conditions: string[] = [`${alias}.batch_id = ?`, `${alias}.source_type = ?`];
  const args: unknown[] = [batchId, params.source];

  const isAdmin = user.role === 'admin';
  const authorizedSectors = resolveAuthorizedSectors(user, db, batchId);

  if (!isAdmin) {
    if (authorizedSectors.length === 0) {
      conditions.push('1 = 0');
    } else {
      const placeholders = authorizedSectors.map(() => '?').join(', ');
      conditions.push(`${alias}.resolved_sector IN (${placeholders})`);
      args.push(...authorizedSectors);
    }
  }

  const sectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);

  if (sectorFilter.mode === 'UNLINKED') {
    if (isAdmin) {
      conditions.push(`${alias}.resolved_sector IS NULL`);
    } else {
      conditions.push('1 = 0');
    }
  } else if (sectorFilter.mode === 'MULTI') {
    const effectiveSelected = isAdmin
      ? sectorFilter.sectors
      : sectorFilter.sectors.filter((s) => authorizedSectors.includes(s));
    if (effectiveSelected.length === 0) {
      conditions.push('1 = 0');
    } else if (effectiveSelected.length === 1) {
      conditions.push(`${alias}.resolved_sector = ?`);
      args.push(effectiveSelected[0]);
    } else {
      const placeholders = effectiveSelected.map(() => '?').join(', ');
      conditions.push(`${alias}.resolved_sector IN (${placeholders})`);
      args.push(...effectiveSelected);
    }
  }

  if (params.startDate) {
    conditions.push(`${alias}.billing_date >= ?`);
    args.push(params.startDate);
  }
  if (params.endDate) {
    conditions.push(`${alias}.billing_date <= ?`);
    args.push(params.endDate);
  }

  return {
    sql: conditions.join(' AND '),
    args,
    authorizedSectors,
  };
}
