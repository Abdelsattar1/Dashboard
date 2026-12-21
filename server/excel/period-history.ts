import type Database from 'better-sqlite3';
import {
  canonicalCompareCode,
  canonicalizeSectorName,
  normalizeArabic,
  normalizeCode,
} from './sheet-utils.ts';

export interface EntityPeriodHistoryEntry {
  entityType: 'chain' | 'branch' | 'rep';
  entityCode: string;
  entityName: string;
  periodKey: string;
  effectiveFrom: string;
  effectiveTo: string;
  sectorName: string;
  departmentName: string;
  chainCode: string;
  chainName: string;
  supervisorName: string;
  repCode: string;
  repName: string;
  monthlyTarget: number;
  isExplicitHistory?: boolean;
  hasExplicitDept?: boolean;
  seq?: number;
}

export interface PeriodHistoryIndex {
  entries: EntityPeriodHistoryEntry[];
  resolve: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name: string | null | undefined,
    monthKey: string,
    billingDate: string,
    sectorHint?: string
  ) => EntityPeriodHistoryEntry | undefined;
  resolveByPeriodOnly: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name: string | null | undefined,
    monthKey: string,
    billingDate: string,
    sectorHint?: string
  ) => EntityPeriodHistoryEntry | undefined;
  getAllForEntity: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ) => EntityPeriodHistoryEntry[];
  getLatest: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ) => EntityPeriodHistoryEntry | undefined;
}

function getEffectiveOrderStamp(entry: { periodKey: string; effectiveFrom: string; seq?: number }): string {
  if (entry.effectiveFrom) return entry.effectiveFrom;
  if (entry.periodKey && entry.periodKey !== 'UNSPECIFIED') return `${entry.periodKey}-01`;
  return '';
}

function pickBestPeriodEntry(
  candidates: EntityPeriodHistoryEntry[],
  monthKey: string,
  billingDate: string,
  explicitOnly = false,
  sectorHint?: string
): EntityPeriodHistoryEntry | undefined {
  if (candidates.length === 0) return undefined;
  let pool = explicitOnly
    ? candidates.filter((c) => Boolean(c.isExplicitHistory || c.periodKey || c.effectiveFrom))
    : candidates;
  if (pool.length === 0) return undefined;
  const cleanHint = sectorHint ? canonicalizeSectorName(sectorHint) : '';
  if (cleanHint) {
    const sectorPool = pool.filter((c) => canonicalizeSectorName(c.sectorName) === cleanHint);
    if (sectorPool.length > 0) {
      pool = sectorPool;
    }
  }

  const cleanDate = /^\d{4}-\d{2}-\d{2}$/.test(billingDate) ? billingDate : '';
  const cleanMonth =
    monthKey && monthKey !== 'UNSPECIFIED' && /^\d{4}-\d{2}$/.test(monthKey)
      ? monthKey
      : cleanDate
        ? cleanDate.slice(0, 7)
        : '';
  const effDate = cleanDate || (cleanMonth ? `${cleanMonth}-15` : '');

  if (!cleanMonth && !effDate) {
    const defaults = pool.filter((c) => !c.periodKey && !c.effectiveFrom);
    if (defaults.length > 0) return defaults[defaults.length - 1];
    return [...pool].sort((a, b) => {
      const cmp = getEffectiveOrderStamp(b).localeCompare(getEffectiveOrderStamp(a));
      if (cmp !== 0) return cmp;
      return (b.seq ?? 0) - (a.seq ?? 0);
    })[0];
  }

  // 1. Exact effective-date range match (`effectiveFrom <= effDate <= effectiveTo`)
  const rangeMatches = pool.filter((c) => {
    if (!c.effectiveFrom) return false;
    if (effDate < c.effectiveFrom) return false;
    if (c.effectiveTo && effDate > c.effectiveTo) return false;
    return true;
  });
  if (rangeMatches.length > 0) {
    rangeMatches.sort((a, b) => {
      const fromCmp = b.effectiveFrom.localeCompare(a.effectiveFrom);
      if (fromCmp !== 0) return fromCmp;
      const toScoreA = a.effectiveTo ? 1 : 0;
      const toScoreB = b.effectiveTo ? 1 : 0;
      if (toScoreA !== toScoreB) return toScoreB - toScoreA;
      return (b.seq ?? 0) - (a.seq ?? 0);
    });
    return rangeMatches[0];
  }

  // 2. Exact month (`periodKey === cleanMonth`) without violating effectiveFrom/effectiveTo
  if (cleanMonth) {
    const exactMonthMatches = pool.filter((c) => {
      if (c.periodKey !== cleanMonth) return false;
      if (c.effectiveFrom && effDate < c.effectiveFrom) return false;
      if (c.effectiveTo && effDate > c.effectiveTo) return false;
      return true;
    });
    if (exactMonthMatches.length > 0) {
      exactMonthMatches.sort((a, b) => (b.seq ?? 0) - (a.seq ?? 0));
      return exactMonthMatches[0];
    }

    // 3. Most recent prior explicit period <= cleanMonth (open-ended forward carry-forward)
    const priorMatches = pool.filter((c) => {
      if (!c.periodKey || c.periodKey === 'UNSPECIFIED') return false;
      if (c.periodKey > cleanMonth) return false;
      if (c.effectiveFrom && effDate < c.effectiveFrom) return false;
      if (c.effectiveTo && effDate > c.effectiveTo) return false;
      return true;
    });
    if (priorMatches.length > 0) {
      priorMatches.sort((a, b) => {
        const pCmp = b.periodKey.localeCompare(a.periodKey);
        if (pCmp !== 0) return pCmp;
        const fromCmp = (b.effectiveFrom || '').localeCompare(a.effectiveFrom || '');
        if (fromCmp !== 0) return fromCmp;
        return (b.seq ?? 0) - (a.seq ?? 0);
      });
      return priorMatches[0];
    }
  }

  if (explicitOnly) return undefined;

  // 4. Default / unbounded master entry (`periodKey === '' && effectiveFrom === ''`)
  const defaultMatches = pool.filter((c) => !c.periodKey && !c.effectiveFrom);
  if (defaultMatches.length > 0) {
    return defaultMatches[defaultMatches.length - 1];
  }

  return undefined;
}

export function createPeriodHistoryIndex(rawEntries: EntityPeriodHistoryEntry[]): PeriodHistoryIndex {
  const entries = rawEntries.map((e, idx) => ({
    ...e,
    seq: e.seq ?? idx,
  }));

  const byExactCode = new Map<string, EntityPeriodHistoryEntry[]>();
  const byCanonCode = new Map<string, EntityPeriodHistoryEntry[]>();
  const byNormName = new Map<string, EntityPeriodHistoryEntry[]>();

  const pushBucket = (map: Map<string, EntityPeriodHistoryEntry[]>, key: string, val: EntityPeriodHistoryEntry) => {
    if (!key) return;
    const arr = map.get(key) ?? [];
    arr.push(val);
    map.set(key, arr);
  };

  for (const e of entries) {
    const exact = normalizeCode(e.entityCode);
    const canon = canonicalCompareCode(e.entityCode);
    const normName = normalizeArabic(e.entityName);
    if (exact) pushBucket(byExactCode, `${e.entityType}::${exact}`, e);
    if (canon) pushBucket(byCanonCode, `${e.entityType}::${canon}`, e);
    if (normName) pushBucket(byNormName, `${e.entityType}::${normName}`, e);
  }

  const getAllForEntity = (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ): EntityPeriodHistoryEntry[] => {
    const exact = normalizeCode(code || '');
    if (exact) {
      const m1 = byExactCode.get(`${entityType}::${exact}`);
      if (m1 && m1.length > 0) return m1;
      const canon = canonicalCompareCode(exact);
      if (canon) {
        const m2 = byCanonCode.get(`${entityType}::${canon}`);
        if (m2 && m2.length > 0) return m2;
      }
    }
    const normN = normalizeArabic(name || '');
    if (normN) {
      const m3 = byNormName.get(`${entityType}::${normN}`);
      if (m3 && m3.length > 0) return m3;
    }
    return [];
  };

  return {
    entries,
    resolve: (entityType, code, name, monthKey, billingDate, sectorHint) => {
      const candidates = getAllForEntity(entityType, code, name);
      return pickBestPeriodEntry(candidates, monthKey, billingDate, false, sectorHint);
    },
    resolveByPeriodOnly: (entityType, code, name, monthKey, billingDate, sectorHint) => {
      const candidates = getAllForEntity(entityType, code, name);
      return pickBestPeriodEntry(candidates, monthKey, billingDate, true, sectorHint);
    },
    getAllForEntity,
    getLatest: (entityType, code, name) => {
      const candidates = getAllForEntity(entityType, code, name);
      if (candidates.length === 0) return undefined;
      return [...candidates].sort((a, b) => {
        const cmp = getEffectiveOrderStamp(b).localeCompare(getEffectiveOrderStamp(a));
        if (cmp !== 0) return cmp;
        return (b.seq ?? 0) - (a.seq ?? 0);
      })[0];
    },
  };
}

export function loadEntityPeriodIndex(db: Database.Database, batchId: number): PeriodHistoryIndex {
  try {
    const rows = db
      .prepare(
        `SELECT entity_type, entity_code, entity_name, period_key, effective_from, effective_to,
                sector_name, department_name, chain_code, chain_name, supervisor_name,
                rep_code, rep_name, COALESCE(monthly_target, 0) AS monthly_target
         FROM entity_period_sectors
         WHERE batch_id = ?
         ORDER BY id ASC`
      )
      .all(batchId) as Array<{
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
    }>;
    return createPeriodHistoryIndex(
      rows.map((r, idx) => ({
        entityType: r.entity_type,
        entityCode: r.entity_code,
        entityName: r.entity_name || '',
        periodKey: r.period_key || '',
        effectiveFrom: r.effective_from || '',
        effectiveTo: r.effective_to || '',
        sectorName: canonicalizeSectorName(r.sector_name || ''),
        departmentName: r.department_name || '',
        chainCode: r.chain_code || '',
        chainName: r.chain_name || '',
        supervisorName: r.supervisor_name || '',
        repCode: r.rep_code || '',
        repName: r.rep_name || '',
        monthlyTarget: Number(r.monthly_target || 0),
        isExplicitHistory: Boolean(r.period_key || r.effective_from),
        seq: idx,
      }))
    );
  } catch {
    return createPeriodHistoryIndex([]);
  }
}
