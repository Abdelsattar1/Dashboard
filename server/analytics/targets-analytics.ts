import type Database from 'better-sqlite3';
import type {
  ItemCategoriesAnalyticsResponse,
  ItemCategoryAnalysisRow,
  RepMetricRow,
  RepTargetMode,
  SalesSource,
  UserProfile,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalCompareCode,
  canonicalizeSectorName,
  loadEntityPeriodIndex,
  normalizeArabic,
  normalizeCode,
  stripLeadingZeros,
  type EntityPeriodHistoryEntry,
} from '../excel-engine.ts';
import { AuthorizationError } from '../../src/utils/errors.ts';
import {
  getDepartmentManagerRules,
  matchDepartmentManagerRule,
  resolveDepartmentManagerSectorsWithRules,
} from '../../src/utils/dept-manager-rules.ts';
import { parseSectorFilter } from '../../src/utils/sector-filter.ts';
import {
  type AnalyticsFilterParams,
  calculateAchievementPct,
  extractValidMonthKey,
  getActiveBatch,
  getBatchRealMonths,
} from './core-utils.ts';
import {
  buildScopeFilter,
  loadActiveSectorsFromDb,
  resolveAuthorizedSectors,
  resolveTargetPeriodKeyForDisplay,
  resolveTargetPeriodKeyForWrite,
} from './sectors-scope.ts';

export interface RepManualTargetInput {
  repCode: string;
  repName?: string;
  sectorName?: string;
  targetValue: number;
}

export function getSavedRepTargetMode(db: Database.Database): RepTargetMode {
  try {
    const row = db
      .prepare(`SELECT setting_value FROM app_settings WHERE setting_key = 'rep_target_mode' LIMIT 1`)
      .get() as { setting_value?: string } | undefined;
    return row?.setting_value === 'manual' ? 'manual' : 'auto';
  } catch {
    return 'auto';
  }
}

export function saveRepTargetMode(
  db: Database.Database,
  mode: RepTargetMode,
  user?: UserProfile
): RepTargetMode {
  if (user && user.role !== 'admin' && user.role !== 'sector_manager') {
    throw new AuthorizationError('صلاحية تغيير وضع أهداف المناديب متاحة للأدمن ومدير القطاع أو الإدارة فقط');
  }
  const cleanMode: RepTargetMode = mode === 'manual' ? 'manual' : 'auto';
  const now = new Date().toISOString();
  db.prepare(
    `INSERT INTO app_settings (setting_key, setting_value, updated_at)
     VALUES ('rep_target_mode', ?, ?)
     ON CONFLICT(setting_key) DO UPDATE SET
       setting_value = excluded.setting_value,
       updated_at = excluded.updated_at`
  ).run(cleanMode, now);
  return cleanMode;
}

export function saveRepManualTargets(
  db: Database.Database,
  targets: RepManualTargetInput[],
  user?: UserProfile,
  opts?: { startDate?: string; endDate?: string; periodKey?: string }
): string[] {
  if (user && user.role !== 'admin' && user.role !== 'sector_manager') {
    throw new AuthorizationError('صلاحية إدخال وتعديل أهداف المناديب متاحة للأدمن ومدير القطاع أو الإدارة فقط');
  }

  const activeBatch = getActiveBatch(db);
  const repSectorMap = new Map<string, string>();
  if (activeBatch) {
    const repRows = db
      .prepare(`SELECT rep_code, COALESCE(sector_name, '') AS sector_name FROM sales_reps WHERE batch_id = ?`)
      .all(activeBatch.id) as Array<{ rep_code: string; sector_name: string }>;
    for (const r of repRows) {
      const code = normalizeCode(r.rep_code);
      const sec = canonicalizeSectorName(r.sector_name);
      if (code && sec && !repSectorMap.has(code)) {
        repSectorMap.set(code, sec);
      }
    }
    const brRows = db
      .prepare(`SELECT COALESCE(rep_code, '') AS rep_code, sector_name FROM branches WHERE batch_id = ? AND COALESCE(rep_code, '') != ''`)
      .all(activeBatch.id) as Array<{ rep_code: string; sector_name: string }>;
    for (const b of brRows) {
      const code = normalizeCode(b.rep_code);
      const sec = canonicalizeSectorName(b.sector_name);
      if (code && sec && !repSectorMap.has(code)) {
        repSectorMap.set(code, sec);
      }
    }
  }

  const authSet = user && user.role !== 'admin' ? new Set(resolveAuthorizedSectors(user, db, activeBatch?.id ?? null)) : null;
  if (authSet) {
    for (const item of targets) {
      const rawCode = String(item.repCode || '').trim();
      if (!rawCode || rawCode === 'UNLINKED' || rawCode === 'غير محدد') continue;
      const repCode = normalizeCode(rawCode) || rawCode;
      const resolvedSector =
        repSectorMap.get(repCode) ||
        canonicalizeSectorName(String(item.sectorName || '').trim()) ||
        '';
      if (!resolvedSector || !authSet.has(resolvedSector)) {
        throw new AuthorizationError('غير مصرح لك بتعديل أهداف مندوب خارج نطاق قطاعاتك المصرح بها');
      }
    }
  }

  const periodKey = resolveTargetPeriodKeyForWrite(db, activeBatch?.id ?? null, opts);
  const now = new Date().toISOString();
  const savedCodes: string[] = [];

  const tx = db.transaction(() => {
    const stmt = db.prepare(
      `INSERT INTO rep_manual_targets (
        rep_code, period_key, rep_name, sector_name, target_value, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?)
      ON CONFLICT(rep_code, period_key) DO UPDATE SET
        rep_name = COALESCE(NULLIF(excluded.rep_name, ''), rep_manual_targets.rep_name),
        sector_name = COALESCE(NULLIF(excluded.sector_name, ''), rep_manual_targets.sector_name),
        target_value = excluded.target_value,
        updated_at = excluded.updated_at`
    );

    for (const item of targets) {
      const rawCode = String(item.repCode || '').trim();
      if (!rawCode || rawCode === 'UNLINKED' || rawCode === 'غير محدد') continue;
      const repCode = normalizeCode(rawCode) || rawCode;

      const resolvedSector =
        repSectorMap.get(repCode) ||
        canonicalizeSectorName(String(item.sectorName || '').trim()) ||
        '';

      if (authSet && (!resolvedSector || !authSet.has(resolvedSector))) {
        throw new AuthorizationError('غير مصرح لك بتعديل أهداف مندوب خارج نطاق قطاعاتك المصرح بها');
      }

      const rawVal = item.targetValue === undefined || item.targetValue === null ? 0 : Number(item.targetValue);
      if (!Number.isFinite(rawVal) || rawVal < 0) {
        throw new Error(`قيمة الهدف اليدوي غير صالحة للمندوب ${item.repName || repCode}`);
      }

      const cleanVal = Number(rawVal.toFixed(2));
      const cleanName = String(item.repName || '').trim();
      stmt.run(repCode, periodKey, cleanName, resolvedSector, cleanVal, now);
      savedCodes.push(repCode);
    }
  });

  tx();
  return Array.from(new Set(savedCodes));
}

export function getRepsAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams & { targetMode?: RepTargetMode }
): RepMetricRow[] {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) return [];
  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);
  const effectiveMode: RepTargetMode =
    params.targetMode === 'manual' ? 'manual' : params.targetMode === 'auto' ? 'auto' : getSavedRepTargetMode(db);

  const repSectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const repSelectedSet = new Set(repSectorFilter.sectors);

  const manualExactMap = new Map<string, number>();
  const manualTrimmedMap = new Map<string, number>();
  const manualSectorExactMap = new Map<string, string>();
  const manualSectorTrimmedMap = new Map<string, string>();
  try {
    let manualRows: Array<{ rep_code: string; period_key: string; sector_name: string; target_value: number }> = [];
    try {
      manualRows = db
        .prepare(`SELECT rep_code, COALESCE(period_key, '') AS period_key, COALESCE(sector_name, '') AS sector_name, target_value FROM rep_manual_targets`)
        .all() as Array<{ rep_code: string; period_key: string; sector_name: string; target_value: number }>;
    } catch {
      const legacyRows = db
        .prepare(`SELECT rep_code, COALESCE(sector_name, '') AS sector_name, target_value FROM rep_manual_targets`)
        .all() as Array<{ rep_code: string; sector_name: string; target_value: number }>;
      manualRows = legacyRows.map((r) => ({ ...r, period_key: '' }));
    }

    const startM = extractValidMonthKey(params.startDate);
    const endM = extractValidMonthKey(params.endDate);
    const singleM = startM && endM && startM === endM ? startM : '';
    const batchMonthsSet = new Set(getBatchRealMonths(db, activeBatch.id));

    const groupedByRep = new Map<
      string,
      { trimmed: string; sector: string; periodVals: Map<string, number>; globalVal: number | null }
    >();

    for (const mr of manualRows) {
      const exact = normalizeCode(mr.rep_code) || String(mr.rep_code || '').trim();
      if (!exact) continue;
      const trimmed = stripLeadingZeros(exact);

      const cleanSec = mr.sector_name && mr.sector_name.trim() && mr.sector_name.trim() !== 'غير محدد'
        ? canonicalizeSectorName(mr.sector_name.trim())
        : '';
      if (cleanSec) {
        manualSectorExactMap.set(exact, cleanSec);
        if (trimmed && !manualSectorTrimmedMap.has(trimmed)) {
          manualSectorTrimmedMap.set(trimmed, cleanSec);
        }
      }

      const val = Number(mr.target_value);
      if (!Number.isFinite(val) || val < 0) continue;
      const cleanVal = Number(val.toFixed(2));
      const pKey = extractValidMonthKey(mr.period_key);

      let entry = groupedByRep.get(exact);
      if (!entry) {
        entry = { trimmed, sector: cleanSec, periodVals: new Map<string, number>(), globalVal: null };
        groupedByRep.set(exact, entry);
      }
      if (pKey) {
        entry.periodVals.set(pKey, cleanVal);
      } else {
        entry.globalVal = cleanVal;
      }
    }

    for (const [exact, entry] of groupedByRep.entries()) {
      let resolvedVal: number | null = null;
      if (singleM) {
        if (entry.periodVals.has(singleM)) {
          resolvedVal = entry.periodVals.get(singleM)!;
        } else if (entry.globalVal !== null) {
          resolvedVal = entry.globalVal;
        }
      } else if (startM || endM) {
        let sum = 0;
        let matchedAny = false;
        for (const [pKey, v] of entry.periodVals.entries()) {
          if (startM && pKey < startM) continue;
          if (endM && pKey > endM) continue;
          sum += v;
          matchedAny = true;
        }
        if (matchedAny) resolvedVal = Number(sum.toFixed(2));
        else if (entry.globalVal !== null) resolvedVal = entry.globalVal;
      } else {
        let sum = 0;
        let matchedAny = false;
        for (const [pKey, v] of entry.periodVals.entries()) {
          if (batchMonthsSet.size > 0 && !batchMonthsSet.has(pKey)) continue;
          sum += v;
          matchedAny = true;
        }
        if (matchedAny) resolvedVal = Number(sum.toFixed(2));
        else if (entry.globalVal !== null) resolvedVal = entry.globalVal;
      }

      if (resolvedVal !== null) {
        manualExactMap.set(exact, resolvedVal);
        if (entry.trimmed && !manualTrimmedMap.has(entry.trimmed)) {
          manualTrimmedMap.set(entry.trimmed, resolvedVal);
        }
      }
    }
  } catch {
    // rep_manual_targets may not exist yet in custom unit test mocks
  }
  const resolveManualTarget = (repCode: string): number | null => {
    const exact = normalizeCode(repCode) || String(repCode || '').trim();
    if (!exact) return null;
    if (manualExactMap.has(exact)) return manualExactMap.get(exact)!;
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && manualTrimmedMap.has(trimmed)) return manualTrimmedMap.get(trimmed)!;
    return null;
  };
  const resolveManualSector = (repCode: string): string => {
    const exact = normalizeCode(repCode) || String(repCode || '').trim();
    if (!exact) return '';
    if (manualSectorExactMap.has(exact)) return manualSectorExactMap.get(exact)!;
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && manualSectorTrimmedMap.has(trimmed)) return manualSectorTrimmedMap.get(trimmed)!;
    return '';
  };

  const repDefs = db
    .prepare(
      `SELECT rep_code, rep_name, sector_name, supervisor_name, COALESCE(monthly_target, 0) AS monthly_target
       FROM sales_reps
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string;
    supervisor_name: string;
    monthly_target: number;
  }>;

  const repDefByExact = new Map<string, (typeof repDefs)[number]>();
  const repDefByTrimmed = new Map<string, (typeof repDefs)[number]>();
  for (const d of repDefs) {
    const exact = normalizeCode(d.rep_code);
    if (exact) {
      const prevExact = repDefByExact.get(exact);
      if (!prevExact || (!prevExact.sector_name?.trim() && d.sector_name?.trim())) {
        repDefByExact.set(exact, d);
      }
      const trimmed = stripLeadingZeros(exact);
      if (trimmed) {
        const prevTrim = repDefByTrimmed.get(trimmed);
        if (!prevTrim || (!prevTrim.sector_name?.trim() && d.sector_name?.trim())) {
          repDefByTrimmed.set(trimmed, d);
        }
      }
    }
  }
  const resolveRepDef = (code: string) => {
    const exact = normalizeCode(code);
    if (!exact) return undefined;
    return repDefByExact.get(exact) ?? repDefByTrimmed.get(stripLeadingZeros(exact));
  };

  // Aggregate branch targets & unique targeted branches (branch_target > 0) per rep within authorized/selected sectors
  // Deduplicates by BOTH branch_code (preserving leading zeros) AND normalized branch_name per rep/supervisor/sector.
  // Also tracks ALL branch sectors globally per rep so we always know which sector a rep actually belongs to.
  const branchRows = db
    .prepare(
      `SELECT
        branch_code,
        COALESCE(branch_name, '') AS branch_name,
        COALESCE(rep_code, '') AS rep_code,
        COALESCE(rep_name, '') AS rep_name,
        sector_name,
        branch_target,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(period_key, '') AS period_key
       FROM branches
       WHERE batch_id = ? AND COALESCE(rep_code, '') != ''`
    )
    .all(activeBatch.id) as Array<{
    branch_code: string;
    branch_name: string;
    rep_code: string;
    rep_name: string;
    sector_name: string;
    branch_target: number;
    supervisor_name: string;
    period_key: string;
  }>;

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  const histSectorsByRep = new Map<string, Set<string>>();
  const histRepEntriesByCode = new Map<string, EntityPeriodHistoryEntry[]>();
  const histBranchEntriesByRepAndSec = new Map<string, EntityPeriodHistoryEntry[]>();

  const registerHistRepSector = (repCodeRaw: string, secRaw: string) => {
    const canonRep = canonicalCompareCode(repCodeRaw);
    const sec = canonicalizeSectorName(secRaw);
    if (!canonRep || !sec) return;
    let s = histSectorsByRep.get(canonRep);
    if (!s) {
      s = new Set<string>();
      histSectorsByRep.set(canonRep, s);
    }
    s.add(sec);
  };

  for (const h of periodIdx.entries) {
    const sec = canonicalizeSectorName(h.sectorName);
    if (!sec) continue;
    if (h.entityType === 'rep') {
      const canonRep = canonicalCompareCode(h.entityCode);
      if (!canonRep) continue;
      registerHistRepSector(canonRep, sec);
      const list = histRepEntriesByCode.get(canonRep) ?? [];
      list.push(h);
      histRepEntriesByCode.set(canonRep, list);
    } else if (h.entityType === 'branch' && h.repCode) {
      const canonRep = canonicalCompareCode(h.repCode);
      if (!canonRep) continue;
      registerHistRepSector(canonRep, sec);
      const key = `${canonRep}::${sec}`;
      const list = histBranchEntriesByRepAndSec.get(key) ?? [];
      list.push(h);
      histBranchEntriesByRepAndSec.set(key, list);
    }
  }

  interface RepBranchMeta {
    repName: string;
    target: number;
    branchGroups: Map<string, { target: number }>;
    targetBranchKeys: Set<string>;
    supervisors: Set<string>;
    sectors: Set<string>;
  }
  const repBranchMetaMap = new Map<string, RepBranchMeta>();
  const repBranchMetaTrimmedMap = new Map<string, RepBranchMeta>();
  const allBranchSectorStatsExact = new Map<string, Map<string, { targetSum: number; count: number }>>();
  const allBranchSectorStatsTrimmed = new Map<string, Map<string, { targetSum: number; count: number }>>();
  const repBranchScopeEndMonth =
    params.endDate && /^\d{4}-\d{2}/.test(params.endDate.trim()) ? params.endDate.trim().slice(0, 7) : '';
  const repBranchSectorMaxPeriod = new Map<string, string>();
  const repBranchGlobalMaxPeriod = new Map<string, string>();
  const recordRepBranchPeriod = (canonB: string, sec: string, pKey: string) => {
    if (!canonB || !sec || !/^\d{4}-\d{2}$/.test(pKey)) return;
    if (repBranchScopeEndMonth && pKey > repBranchScopeEndMonth) return;
    const prevSec = repBranchSectorMaxPeriod.get(`${canonB}::${sec}`) || '';
    if (pKey > prevSec) repBranchSectorMaxPeriod.set(`${canonB}::${sec}`, pKey);
    const prevGlob = repBranchGlobalMaxPeriod.get(canonB) || '';
    if (pKey > prevGlob) repBranchGlobalMaxPeriod.set(canonB, pKey);
  };
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'branch') continue;
    const canonB = canonicalCompareCode(h.entityCode);
    const sec = canonicalizeSectorName(h.sectorName);
    const pKey = String(h.periodKey || (h.effectiveFrom ? h.effectiveFrom.slice(0, 7) : '')).trim();
    recordRepBranchPeriod(canonB, sec, pKey);
  }
  for (const b of branchRows) {
    const canonB = canonicalCompareCode(b.branch_code);
    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const pKey = String(b.period_key || '').trim();
    recordRepBranchPeriod(canonB, sec, pKey);
  }

  // Deduplicate branchRows by (branch_code, sector_name) picking the latest in-scope period_key row (matching getBranchesAnalytics)
  const pickedRepBranchRows = new Map<string, (typeof branchRows)[number]>();
  for (const b of branchRows) {
    const normBranchCode = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    const canonB = canonicalCompareCode(normBranchCode);
    if (!normBranchCode || !canonB) continue;
    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const key = `${canonB}::${sec}`;
    const existing = pickedRepBranchRows.get(key);
    if (!existing) {
      pickedRepBranchRows.set(key, b);
    } else {
      const pCur = String(b.period_key || '').trim();
      const pOld = String(existing.period_key || '').trim();
      const curInScope = !repBranchScopeEndMonth || !pCur || pCur <= repBranchScopeEndMonth;
      const oldInScope = !repBranchScopeEndMonth || !pOld || pOld <= repBranchScopeEndMonth;
      if ((curInScope && !oldInScope) || (curInScope === oldInScope && pCur >= pOld)) {
        pickedRepBranchRows.set(key, b);
      }
    }
  }

  for (const b of pickedRepBranchRows.values()) {
    const normBranchCode = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    const canonBCode = canonicalCompareCode(normBranchCode);
    if (!normBranchCode || !canonBCode) continue;

    const normRep = normalizeCode(b.rep_code);
    if (!normRep) continue;
    const defMatch = resolveRepDef(normRep);
    const canonicalRepKey = defMatch ? normalizeCode(defMatch.rep_code) : normRep;
    const trimmedKey = stripLeadingZeros(canonicalRepKey);

    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const secMaxPeriod = repBranchSectorMaxPeriod.get(`${canonBCode}::${sec}`) || '';
    const globMaxPeriod = repBranchGlobalMaxPeriod.get(canonBCode) || '';
    const isSupersededSector = Boolean(secMaxPeriod && globMaxPeriod && secMaxPeriod < globMaxPeriod);
    const targetVal = Number(b.branch_target);
    const safeTarget = !isSupersededSector && Number.isFinite(targetVal) && targetVal > 0 ? targetVal : 0;

    // Track global branch sector membership (across all sectors, regardless of selectedSector)
    if (sec) {
      let statsMap = allBranchSectorStatsExact.get(canonicalRepKey);
      if (!statsMap) {
        statsMap = new Map();
        allBranchSectorStatsExact.set(canonicalRepKey, statsMap);
      }
      const prevStat = statsMap.get(sec) ?? { targetSum: 0, count: 0 };
      prevStat.targetSum += safeTarget;
      prevStat.count += 1;
      statsMap.set(sec, prevStat);

      if (trimmedKey) {
        let trimStats = allBranchSectorStatsTrimmed.get(trimmedKey);
        if (!trimStats) {
          trimStats = statsMap;
          allBranchSectorStatsTrimmed.set(trimmedKey, trimStats);
        }
      }
    }

    if (repSectorFilter.mode === 'UNLINKED') continue;
    if (user.role !== 'admin' && !scope.authorizedSectors.includes(sec)) continue;
    if (repSectorFilter.mode === 'MULTI' && !repSelectedSet.has(sec)) continue;

    let meta = repBranchMetaMap.get(canonicalRepKey);
    if (!meta) {
      meta = {
        repName: (defMatch?.rep_name || b.rep_name || canonicalRepKey).trim(),
        target: 0,
        branchGroups: new Map(),
        targetBranchKeys: new Set(),
        supervisors: new Set(),
        sectors: new Set(),
      };
      repBranchMetaMap.set(canonicalRepKey, meta);
      if (trimmedKey && !repBranchMetaTrimmedMap.has(trimmedKey)) {
        repBranchMetaTrimmedMap.set(trimmedKey, meta);
      }
    }

    const cleanBranchName = (b.branch_name || '').trim() || normBranchCode;
    const normBranchName = normalizeArabic(cleanBranchName);
    const supervisorLabel = b.supervisor_name.trim() || 'غير محدد';
    const normSup = normalizeArabic(supervisorLabel);
    const groupKey = normBranchName
      ? `${sec}::${normSup}::${normBranchName}`
      : `code::${sec}::${normBranchCode}`;

    const existingGroup = meta.branchGroups.get(groupKey) ?? { target: 0 };
    existingGroup.target += safeTarget;
    meta.branchGroups.set(groupKey, existingGroup);

    if (sec) meta.sectors.add(sec);
    if (b.supervisor_name && b.supervisor_name.trim()) {
      meta.supervisors.add(b.supervisor_name.trim());
    }
  }

  for (const meta of repBranchMetaMap.values()) {
    let sumTarget = 0;
    for (const [groupKey, group] of meta.branchGroups.entries()) {
      if (group.target > 0) {
        sumTarget += group.target;
        meta.targetBranchKeys.add(groupKey);
      }
    }
    meta.target = sumTarget;
  }

  const pickHistRepEntry = (repKey: string, targetSec: string, maxDate?: string): EntityPeriodHistoryEntry | undefined => {
    const canonRep = canonicalCompareCode(repKey);
    const list = histRepEntriesByCode.get(canonRep)?.filter((e) => canonicalizeSectorName(e.sectorName) === targetSec);
    if (!list || list.length === 0) return undefined;
    const cleanDate = maxDate && /^\d{4}-\d{2}-\d{2}$/.test(maxDate) ? maxDate : '';
    const cleanMonth = cleanDate ? cleanDate.slice(0, 7) : '';
    if (cleanMonth) {
      const exactM = list.find((e) => e.periodKey === cleanMonth);
      if (exactM) return exactM;
    }
    const sorted = [...list].sort((a, b) => {
      const stampA = a.effectiveFrom || (a.periodKey ? `${a.periodKey}-01` : '');
      const stampB = b.effectiveFrom || (b.periodKey ? `${b.periodKey}-01` : '');
      const cmp = stampB.localeCompare(stampA);
      if (cmp !== 0) return cmp;
      return (b.seq ?? 0) - (a.seq ?? 0);
    });
    return sorted[0];
  };

  const computeHistBranchMetaForSector = (repKey: string, targetSec: string): RepBranchMeta | undefined => {
    const canonRep = canonicalCompareCode(repKey);
    const list = histBranchEntriesByRepAndSec.get(`${canonRep}::${targetSec}`);
    if (!list || list.length === 0) return undefined;

    // Deduplicate by exact normalized branch code, keeping the latest period entry
    const latestByBranchCode = new Map<string, EntityPeriodHistoryEntry>();
    for (const h of list) {
      const normB = normalizeCode(h.entityCode) || h.entityCode;
      if (!normB) continue;
      const prev = latestByBranchCode.get(normB);
      if (!prev) {
        latestByBranchCode.set(normB, h);
      } else {
        const stampPrev = prev.effectiveFrom || (prev.periodKey ? `${prev.periodKey}-01` : '');
        const stampCur = h.effectiveFrom || (h.periodKey ? `${h.periodKey}-01` : '');
        if (stampCur > stampPrev || (stampCur === stampPrev && (h.seq ?? 0) >= (prev.seq ?? 0))) {
          latestByBranchCode.set(normB, h);
        }
      }
    }

    const meta: RepBranchMeta = {
      repName: '',
      target: 0,
      branchGroups: new Map(),
      targetBranchKeys: new Set(),
      supervisors: new Set(),
      sectors: new Set([targetSec]),
    };

    for (const [normBranchCode, h] of latestByBranchCode.entries()) {
      if (!meta.repName && h.repName) meta.repName = h.repName.trim();
      const safeTarget = Number.isFinite(h.monthlyTarget) && h.monthlyTarget > 0 ? h.monthlyTarget : 0;
      const cleanBranchName = (h.entityName || '').trim() || normBranchCode;
      const normBranchName = normalizeArabic(cleanBranchName);
      const supervisorLabel = (h.supervisorName || '').trim() || 'غير محدد';
      const normSup = normalizeArabic(supervisorLabel);
      const groupKey = normBranchName
        ? `${targetSec}::${normSup}::${normBranchName}`
        : `code::${normBranchCode}`;

      const existingGroup = meta.branchGroups.get(groupKey) ?? { target: 0 };
      existingGroup.target += safeTarget;
      meta.branchGroups.set(groupKey, existingGroup);

      if (h.supervisorName && h.supervisorName.trim() && h.supervisorName.trim() !== 'غير محدد') {
        meta.supervisors.add(h.supervisorName.trim());
      }
    }

    let sumTarget = 0;
    for (const [groupKey, group] of meta.branchGroups.entries()) {
      if (group.target > 0) {
        sumTarget += group.target;
        meta.targetBranchKeys.add(groupKey);
      }
    }
    meta.target = sumTarget;
    return meta;
  };

  const resolveBranchHomeSector = (repKey: string): string => {
    const stats =
      allBranchSectorStatsExact.get(repKey) ??
      allBranchSectorStatsTrimmed.get(stripLeadingZeros(repKey));
    if (!stats || stats.size === 0) return '';
    let bestSector = '';
    let bestTarget = -1;
    let bestCount = -1;
    for (const [sec, st] of stats.entries()) {
      if (
        st.targetSum > bestTarget ||
        (st.targetSum === bestTarget && st.count > bestCount)
      ) {
        bestSector = sec;
        bestTarget = st.targetSum;
        bestCount = st.count;
      }
    }
    return bestSector;
  };

  const resolveRepHomeSector = (
    repKey: string,
    def?: (typeof repDefs)[number]
  ): string => {
    const rawDefSec = def?.sector_name?.trim() || '';
    if (rawDefSec && rawDefSec !== 'غير محدد') {
      return canonicalizeSectorName(rawDefSec);
    }
    const branchHome = resolveBranchHomeSector(repKey);
    if (branchHome) return branchHome;
    const manualSec = resolveManualSector(repKey);
    if (manualSec) return manualSec;
    return '';
  };

  const isTargetEligibleForScope = (
    isUnlinked: boolean,
    homeSector: string,
    fallbackSalesSector: string
  ): boolean => {
    if (isUnlinked || repSectorFilter.mode === 'UNLINKED') return false;
    if (repSectorFilter.mode === 'MULTI') {
      if (homeSector) {
        if (!repSelectedSet.has(homeSector)) return false;
        return user.role === 'admin' || scope.authorizedSectors.includes(homeSector);
      }
      // Unmastered rep with no sector in sales_reps/branches/manual_targets
      const cleanSalesSec =
        fallbackSalesSector && fallbackSalesSector !== 'غير محدد'
          ? canonicalizeSectorName(fallbackSalesSector)
          : '';
      return user.role === 'admin' || !cleanSalesSec || scope.authorizedSectors.includes(cleanSalesSec);
    }
    // ALL
    if (user.role === 'admin') return true;
    if (homeSector) return scope.authorizedSectors.includes(homeSector);
    return true;
  };

  const rows = db
    .prepare(
      `SELECT
        COALESCE(NULLIF(sr.resolved_rep_code, ''), 'UNLINKED') AS rep_code,
        MAX(sr.resolved_rep_name) AS resolved_rep_name,
        MAX(sr.resolved_sector) AS sector_name,
        COUNT(DISTINCT NULLIF(sr.resolved_sector, '')) AS distinct_sectors,
        MAX(NULLIF(sr.billing_date, '')) AS max_billing_date,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax,
        COUNT(*) AS record_count,
        SUM(CASE WHEN sr.is_return = 1 THEN 1 ELSE 0 END) AS return_count
       FROM sales_records sr
       WHERE ${scope.sql}
       GROUP BY COALESCE(NULLIF(sr.resolved_rep_code, ''), 'UNLINKED')
       ORDER BY sales DESC`
    )
    .all(...scope.args) as Array<{
    rep_code: string;
    resolved_rep_name: string | null;
    sector_name: string | null;
    distinct_sectors: number;
    max_billing_date: string | null;
    sales: number;
    tax: number;
    record_count: number;
    return_count: number;
  }>;

  interface AggRepBucket {
    repCode: string;
    repName: string;
    sectorName: string;
    supervisorName: string;
    sales: number;
    tax: number;
    autoTarget: number;
    manualTarget: number | null;
    isExternalSector: boolean;
    recordCount: number;
    returnCount: number;
    branchCount: number;
  }

  const repBuckets = new Map<string, AggRepBucket>();
  const hasDateNarrowing = Boolean(params.startDate || params.endDate);

  for (const r of rows) {
    const isUnlinked = r.rep_code === 'UNLINKED';
    const def = isUnlinked ? undefined : resolveRepDef(r.rep_code);
    const key = isUnlinked ? 'UNLINKED' : normalizeCode(def?.rep_code || r.rep_code) || r.rep_code;

    const existing = repBuckets.get(key);
    if (!existing) {
      const currentBranchMeta = isUnlinked
        ? undefined
        : repBranchMetaMap.get(key) ?? repBranchMetaTrimmedMap.get(stripLeadingZeros(key));

      const homeSector = isUnlinked ? '' : resolveRepHomeSector(key, def);
      const canonRepKey = isUnlinked ? '' : canonicalCompareCode(key);
      const histSectors = canonRepKey ? histSectorsByRep.get(canonRepKey) : undefined;
      const maxDate = (r.max_billing_date || '').trim();
      const maxMonthKey = /^\d{4}-\d{2}/.test(maxDate) ? maxDate.slice(0, 7) : 'UNSPECIFIED';
      const salesSecClean =
        r.sector_name && r.sector_name !== 'غير محدد' ? canonicalizeSectorName(r.sector_name) : '';

      // Detect historical sector membership when:
      // 1. Filtering to an earlier sector where this rep belonged in an earlier period, OR
      // 2. Narrowed by date range in 'ALL' view to an earlier single-sector period.
      let effectiveHistSector = '';
      if (!isUnlinked) {
        if (
          repSectorFilter.mode === 'MULTI' &&
          (!homeSector || !repSelectedSet.has(homeSector)) &&
          histSectors
        ) {
          const matchingHist =
            (salesSecClean && repSelectedSet.has(salesSecClean) && histSectors.has(salesSecClean)
              ? salesSecClean
              : repSectorFilter.sectors.find((s) => histSectors.has(s))) ?? '';
          if (matchingHist) {
            effectiveHistSector = matchingHist;
          }
        } else if (
          (repSectorFilter.mode === 'ALL' || (repSectorFilter.mode === 'MULTI' && repSelectedSet.has(salesSecClean))) &&
          hasDateNarrowing &&
          r.distinct_sectors === 1 &&
          salesSecClean &&
          salesSecClean !== homeSector
        ) {
          const pRep = periodIdx.resolveByPeriodOnly('rep', key, def?.rep_name, maxMonthKey, maxDate);
          if (
            histSectors?.has(salesSecClean) ||
            (pRep?.sectorName && canonicalizeSectorName(pRep.sectorName) === salesSecClean)
          ) {
            effectiveHistSector = salesSecClean;
          }
        }
      }

      if (effectiveHistSector) {
        const histRep = pickHistRepEntry(key, effectiveHistSector, maxDate);
        const histBranchMeta = computeHistBranchMetaForSector(key, effectiveHistSector);
        const branchMeta = histBranchMeta && (histBranchMeta.target > 0 || histBranchMeta.supervisors.size > 0 || histBranchMeta.targetBranchKeys.size > 0)
          ? histBranchMeta
          : currentBranchMeta;
        const targetEligible = user.role === 'admin' || scope.authorizedSectors.includes(effectiveHistSector);
        const isExternalSector = !targetEligible;
        const branchSup =
          branchMeta && branchMeta.supervisors.size > 0
            ? Array.from(branchMeta.supervisors).join('، ')
            : '';
        const histTarget =
          branchMeta && branchMeta.target > 0
            ? branchMeta.target
            : histRep && histRep.monthlyTarget > 0
              ? histRep.monthlyTarget
              : def && def.monthly_target > 0
                ? def.monthly_target
                : 0;
        const autoTargetVal = targetEligible ? histTarget : 0;
        const manualVal = targetEligible ? resolveManualTarget(key) : null;

        repBuckets.set(key, {
          repCode: key,
          repName: (histRep?.repName || histRep?.entityName || def?.rep_name || r.resolved_rep_name || r.rep_code).trim(),
          sectorName: effectiveHistSector,
          supervisorName: (histRep?.supervisorName && histRep.supervisorName !== 'غير محدد' ? histRep.supervisorName : '') || branchSup || def?.supervisor_name?.trim() || '-',
          sales: r.sales,
          tax: r.tax,
          autoTarget: autoTargetVal,
          manualTarget: manualVal,
          isExternalSector,
          recordCount: r.record_count,
          returnCount: r.return_count,
          branchCount: branchMeta ? branchMeta.targetBranchKeys.size : 0,
        });
      } else {
        const branchMeta = currentBranchMeta;
        const branchSup =
          branchMeta && branchMeta.supervisors.size > 0
            ? Array.from(branchMeta.supervisors).join('، ')
            : '';
        const targetEligible = isTargetEligibleForScope(isUnlinked, homeSector, r.sector_name || '');
        const isExternalSector = !isUnlinked && repSectorFilter.mode !== 'UNLINKED' && !targetEligible;

        const defTargetMatchesScope =
          targetEligible &&
          def &&
          def.monthly_target > 0 &&
          (user.role === 'admin' || !homeSector || scope.authorizedSectors.includes(homeSector)) &&
          (repSectorFilter.mode === 'ALL' || !homeSector || repSelectedSet.has(homeSector));

        const autoTargetVal = !targetEligible
          ? 0
          : branchMeta && branchMeta.target > 0
            ? branchMeta.target
            : defTargetMatchesScope
              ? def!.monthly_target
              : 0;
        const manualVal = targetEligible ? resolveManualTarget(key) : null;

        repBuckets.set(key, {
          repCode: isUnlinked ? 'غير محدد' : key,
          repName: isUnlinked
            ? 'سجلات بدون كود مندوب'
            : def?.rep_name || r.resolved_rep_name || r.rep_code,
          sectorName: isUnlinked
            ? r.sector_name || 'غير محدد'
            : homeSector || r.sector_name || 'غير محدد',
          supervisorName: def?.supervisor_name?.trim() || branchSup || '-',
          sales: r.sales,
          tax: r.tax,
          autoTarget: autoTargetVal,
          manualTarget: manualVal,
          isExternalSector,
          recordCount: r.record_count,
          returnCount: r.return_count,
          branchCount: branchMeta ? branchMeta.targetBranchKeys.size : 0,
        });
      }
    } else {
      existing.sales += r.sales;
      existing.tax += r.tax;
      existing.recordCount += r.record_count;
      existing.returnCount += r.return_count;
    }
  }

  // Ensure defined reps belonging to the selected/authorized sector stay visible even if 0 sales in a narrowed date range
  if (repSectorFilter.mode !== 'UNLINKED') {
    for (const d of repDefs) {
      const key = normalizeCode(d.rep_code);
      if (!key || repBuckets.has(key)) continue;
      const branchMeta = repBranchMetaMap.get(key) ?? repBranchMetaTrimmedMap.get(stripLeadingZeros(key));
      const homeSector = resolveRepHomeSector(key, d);
      const inAuth = user.role === 'admin' || !homeSector || scope.authorizedSectors.includes(homeSector);
      const inSelected = repSectorFilter.mode === 'ALL' || (homeSector !== '' && repSelectedSet.has(homeSector));
      if (!inAuth || !inSelected) continue;

      const hasBranchTarget = (branchMeta?.target ?? 0) > 0;
      const hasDefTarget = d.monthly_target > 0;
      const manualVal = resolveManualTarget(key);
      const hasManualTargetInScope = effectiveMode === 'manual' && manualVal !== null && manualVal > 0;
      if (!hasBranchTarget && !hasDefTarget && !hasManualTargetInScope) continue;

      const branchSup =
        branchMeta && branchMeta.supervisors.size > 0
          ? Array.from(branchMeta.supervisors).join('، ')
          : '';
      const autoTargetVal = hasBranchTarget ? branchMeta!.target : hasDefTarget ? d.monthly_target : 0;
      repBuckets.set(key, {
        repCode: key,
        repName: d.rep_name || key,
        sectorName: homeSector || (branchMeta ? Array.from(branchMeta.sectors)[0] : '') || 'غير محدد',
        supervisorName: d.supervisor_name?.trim() || branchSup || '-',
        sales: 0,
        tax: 0,
        autoTarget: autoTargetVal,
        manualTarget: manualVal,
        isExternalSector: false,
        recordCount: 0,
        returnCount: 0,
        branchCount: branchMeta ? branchMeta.targetBranchKeys.size : 0,
      });
    }

    for (const [key, branchMeta] of repBranchMetaMap.entries()) {
      if (repBuckets.has(key) || branchMeta.target <= 0) continue;
      const def = resolveRepDef(key);
      const homeSector = resolveRepHomeSector(key, def);
      if (repSectorFilter.mode === 'MULTI' && homeSector && !repSelectedSet.has(homeSector)) continue;
      if (user.role !== 'admin' && homeSector && !scope.authorizedSectors.includes(homeSector)) continue;

      const branchSup = branchMeta.supervisors.size > 0 ? Array.from(branchMeta.supervisors).join('، ') : '-';
      const manualVal = resolveManualTarget(key);
      repBuckets.set(key, {
        repCode: key,
        repName: branchMeta.repName || key,
        sectorName: homeSector || Array.from(branchMeta.sectors)[0] || 'غير محدد',
        supervisorName: branchSup,
        sales: 0,
        tax: 0,
        autoTarget: branchMeta.target,
        manualTarget: manualVal,
        isExternalSector: false,
        recordCount: 0,
        returnCount: 0,
        branchCount: branchMeta.targetBranchKeys.size,
      });
    }
  }

  const result: RepMetricRow[] = Array.from(repBuckets.values()).map((b) => {
    const sales = Number(b.sales.toFixed(2));
    const tax = Number(b.tax.toFixed(2));
    const isUnlinkedRow = b.repCode === 'غير محدد';
    const zeroedTarget = isUnlinkedRow || b.isExternalSector;
    const autoTarget = zeroedTarget ? 0 : Number(b.autoTarget.toFixed(2));
    const manualTarget = zeroedTarget
      ? null
      : b.manualTarget !== null
        ? Number(b.manualTarget.toFixed(2))
        : null;
    const target = zeroedTarget
      ? 0
      : effectiveMode === 'manual'
        ? manualTarget ?? 0
        : autoTarget;
    return {
      repCode: b.repCode,
      repName: b.repName,
      sectorName: b.sectorName,
      supervisorName: b.supervisorName,
      sales,
      tax,
      target,
      autoTarget,
      manualTarget,
      isExternalSector: b.isExternalSector,
      achievementPct: calculateAchievementPct(sales, target, tax),
      recordCount: b.recordCount,
      returnCount: b.returnCount,
      branchCount: Math.trunc(b.branchCount),
    };
  });

  result.sort((a, b) => b.sales - a.sales);
  return result;
}

function isSalesRepJobTitle(jobTitle: string): boolean {
  const norm = normalizeArabic(jobTitle);
  return norm.includes('مندوب');
}

export function isSupervisorJobTitle(jobTitle: string): boolean {
  const norm = normalizeArabic(jobTitle);
  return norm.includes('مشرف');
}

export function isDepartmentManagerJobTitle(jobTitle: string): boolean {
  const noSpace = normalizeArabic(jobTitle).replace(/\s+/g, '');
  return (
    noSpace === 'مديراداره' ||
    noSpace === 'مديرالاداره' ||
    noSpace.includes('مديراداره') ||
    noSpace.includes('مديرالاداره')
  );
}

function normalizeCategoryText(raw: string): string {
  return normalizeArabic(raw).replace(/\s+/g, '');
}

const UNCLASSIFIED_CAT_NORM = normalizeCategoryText('غير مصنف');

function normalizeKeySegmentPreserveSpaces(raw: string): string {
  return normalizeArabic(raw)
    .replace(/::/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function buildLegacyCompactTargetKey(
  sectorName: string,
  jobTitle: string,
  employeeName: string,
  categoryName: string
): string {
  const rawSector = String(sectorName || '').trim();
  const canonSec = rawSector.includes('+')
    ? rawSector
        .split('+')
        .map((part) => canonicalizeSectorName(part.trim()) || part.trim())
        .filter(Boolean)
        .join('+')
    : canonicalizeSectorName(rawSector) || rawSector;

  return [
    normalizeArabic(canonSec).replace(/\s+/g, ''),
    normalizeArabic(jobTitle).replace(/\s+/g, ''),
    normalizeArabic(employeeName).replace(/\s+/g, ''),
    normalizeCategoryText(categoryName),
  ].join('::');
}

export function buildItemCategoryTargetKey(
  sectorName: string,
  jobTitle: string,
  employeeName: string,
  categoryName: string,
  periodKey = ''
): string {
  const rawSector = String(sectorName || '').trim();
  const canonSec = rawSector.includes('+')
    ? rawSector
        .split('+')
        .map((part) => canonicalizeSectorName(part.trim()) || part.trim())
        .filter(Boolean)
        .join('+')
    : canonicalizeSectorName(rawSector) || rawSector;

  const segments = [
    normalizeKeySegmentPreserveSpaces(canonSec),
    normalizeKeySegmentPreserveSpaces(jobTitle),
    normalizeKeySegmentPreserveSpaces(employeeName),
    normalizeKeySegmentPreserveSpaces(categoryName),
  ];
  const cleanPeriod = extractValidMonthKey(periodKey);
  if (cleanPeriod) {
    segments.push(cleanPeriod);
  }
  return segments.join('::');
}

export function loadScopedItemCategoryTargetResolver(
  db: Database.Database,
  batchId: number,
  params?: { startDate?: string; endDate?: string }
): (sectorName: string, jobTitle: string, employeeName: string, categoryName: string) => number {
  let rows: Array<{
    target_key: string;
    sector_name: string;
    job_title: string;
    employee_name: string;
    category_name: string;
    period_key: string;
    target_value: number;
  }> = [];
  try {
    rows = db
      .prepare(
        `SELECT target_key, sector_name, job_title, employee_name, category_name, COALESCE(period_key, '') AS period_key, target_value
         FROM item_category_targets`
      )
      .all() as typeof rows;
  } catch {
    try {
      const legacy = db
        .prepare(`SELECT target_key, sector_name, job_title, employee_name, category_name, target_value FROM item_category_targets`)
        .all() as Array<{
        target_key: string;
        sector_name: string;
        job_title: string;
        employee_name: string;
        category_name: string;
        target_value: number;
      }>;
      rows = legacy.map((r) => ({ ...r, period_key: '' }));
    } catch {
      rows = [];
    }
  }

  const periodByBaseKey = new Map<string, Map<string, number>>();
  const globalByBaseKey = new Map<string, number>();
  const legacyCompactGlobalMap = new Map<string, number>();

  for (const r of rows) {
    const val = Number(r.target_value || 0);
    if (!Number.isFinite(val)) continue;
    const baseKey = buildItemCategoryTargetKey(r.sector_name, r.job_title, r.employee_name, r.category_name);
    const pKey = extractValidMonthKey(r.period_key);
    if (pKey) {
      let pMap = periodByBaseKey.get(baseKey);
      if (!pMap) {
        pMap = new Map<string, number>();
        periodByBaseKey.set(baseKey, pMap);
      }
      pMap.set(pKey, val);
    } else {
      globalByBaseKey.set(baseKey, val);
      const compactKey = buildLegacyCompactTargetKey(r.sector_name, r.job_title, r.employee_name, r.category_name);
      if (!legacyCompactGlobalMap.has(compactKey)) {
        legacyCompactGlobalMap.set(compactKey, val);
      }
      if (r.target_key && !globalByBaseKey.has(r.target_key)) {
        globalByBaseKey.set(r.target_key, val);
      }
    }
  }

  const startM = extractValidMonthKey(params?.startDate);
  const endM = extractValidMonthKey(params?.endDate);
  const singleM = startM && endM && startM === endM ? startM : '';
  const batchMonthsSet = new Set(getBatchRealMonths(db, batchId));

  return (sectorName: string, jobTitle: string, employeeName: string, categoryName: string): number => {
    const baseKey = buildItemCategoryTargetKey(sectorName, jobTitle, employeeName, categoryName);
    const pMap = periodByBaseKey.get(baseKey);
    const legacyKey = buildLegacyCompactTargetKey(sectorName, jobTitle, employeeName, categoryName);

    if (singleM) {
      if (pMap && pMap.has(singleM)) {
        return Number(pMap.get(singleM) ?? 0);
      }
      if (globalByBaseKey.has(baseKey)) return Number(globalByBaseKey.get(baseKey) ?? 0);
      if (legacyCompactGlobalMap.has(legacyKey)) return Number(legacyCompactGlobalMap.get(legacyKey) ?? 0);
      return 0;
    }

    if (startM || endM) {
      if (pMap && pMap.size > 0) {
        let sum = 0;
        let matched = false;
        for (const [pKey, v] of pMap.entries()) {
          if (startM && pKey < startM) continue;
          if (endM && pKey > endM) continue;
          sum += v;
          matched = true;
        }
        if (matched) return Number(sum.toFixed(2));
      }
      if (globalByBaseKey.has(baseKey)) return Number(globalByBaseKey.get(baseKey) ?? 0);
      if (legacyCompactGlobalMap.has(legacyKey)) return Number(legacyCompactGlobalMap.get(legacyKey) ?? 0);
      return 0;
    }

    if (pMap && pMap.size > 0) {
      let sum = 0;
      let matched = false;
      for (const [pKey, v] of pMap.entries()) {
        if (batchMonthsSet.size > 0 && !batchMonthsSet.has(pKey)) continue;
        sum += v;
        matched = true;
      }
      if (matched) return Number(sum.toFixed(2));
    }
    if (globalByBaseKey.has(baseKey)) return Number(globalByBaseKey.get(baseKey) ?? 0);
    if (legacyCompactGlobalMap.has(legacyKey)) return Number(legacyCompactGlobalMap.get(legacyKey) ?? 0);
    return 0;
  };
}

export interface ItemCategoryTargetInput {
  sectorName: string;
  jobTitle: string;
  employeeName: string;
  categoryName: string;
  targetValue: number;
  periodKey?: string;
}

export function saveItemCategoryTargets(
  db: Database.Database,
  targets: ItemCategoryTargetInput[],
  user?: UserProfile,
  opts?: { startDate?: string; endDate?: string; periodKey?: string }
): void {
  if (user && user.role !== 'admin') {
    if (user.role !== 'sector_manager') {
      throw new AuthorizationError('صلاحية إدخال وتعديل الأهداف متاحة للأدمن ومدير القطاع أو الإدارة فقط');
    }
    const authSet = new Set(resolveAuthorizedSectors(user, db, null));
    for (const item of targets) {
      const rawSec = String(item.sectorName || '').trim();
      const parts = rawSec
        .split('+')
        .map((p) => canonicalizeSectorName(p.trim()))
        .filter(Boolean);
      if (parts.length === 0 || parts.some((s) => !authSet.has(s))) {
        throw new AuthorizationError('غير مصرح لك بتعديل أهداف قطاع خارج نطاق صلاحياتك');
      }
    }
  }

  const activeBatch = getActiveBatch(db);
  let cachedBatchWritePeriod: string | null = null;
  const getBatchWritePeriod = (): string => {
    if (cachedBatchWritePeriod === null) {
      cachedBatchWritePeriod = resolveTargetPeriodKeyForWrite(db, activeBatch?.id ?? null, opts);
    }
    return cachedBatchWritePeriod;
  };
  const deptRules = getDepartmentManagerRules(db);
  const now = new Date().toISOString();
  const tx = db.transaction(() => {
    const stmt = db.prepare(
      `INSERT INTO item_category_targets (
        target_key, sector_name, job_title, employee_name, category_name, period_key, target_value, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(target_key) DO UPDATE SET
        sector_name = excluded.sector_name,
        job_title = excluded.job_title,
        employee_name = excluded.employee_name,
        category_name = excluded.category_name,
        period_key = excluded.period_key,
        target_value = excluded.target_value,
        updated_at = excluded.updated_at`
    );

    for (const item of targets) {
      const sectorName = String(item.sectorName || '').trim();
      const jobTitle = String(item.jobTitle || '').trim();
      const employeeName = String(item.employeeName || '').trim();
      const categoryName = String(item.categoryName || '').trim();
      if (!sectorName || !jobTitle || !employeeName || !categoryName) continue;

      // Managers configured with autoRollup=true derive targets automatically from sector subordinates; skip manual overrides for them
      if (isDepartmentManagerJobTitle(jobTitle)) {
        const matchedRule = matchDepartmentManagerRule(deptRules, employeeName);
        if (matchedRule?.autoRollup === true) {
          continue;
        }
      }

      const rawVal = item.targetValue === undefined || item.targetValue === null ? 0 : Number(item.targetValue);
      if (!Number.isFinite(rawVal) || rawVal < 0) {
        throw new Error(`قيمة الهدف غير صالحة لـ ${employeeName} (${categoryName})`);
      }

      const cleanVal = Number(rawVal.toFixed(2));
      const itemPeriod = extractValidMonthKey(item.periodKey) || getBatchWritePeriod();
      const key = buildItemCategoryTargetKey(sectorName, jobTitle, employeeName, categoryName, itemPeriod);
      stmt.run(key, sectorName, jobTitle, employeeName, categoryName, itemPeriod, cleanVal, now);
    }
  });
  tx();
}

export function getItemCategoriesAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams & { jobTitle?: string }
): ItemCategoriesAnalyticsResponse {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return {
      rows: [],
      jobTitleOptions: [],
      hasCategoryTargetsSheet: false,
      effectiveSource: params.source,
    };
  }

  // If VF05N lacks Material item_code rows, use ZSALES for item-level analysis (never summing both)
  const hasItemsInRequested = db
    .prepare(
      `SELECT 1 AS ok FROM sales_records WHERE batch_id = ? AND source_type = ? AND COALESCE(item_code, '') != '' LIMIT 1`
    )
    .get(activeBatch.id, params.source) as { ok: number } | undefined;

  const effectiveSource: SalesSource =
    !hasItemsInRequested && params.source === 'VF05N' ? 'ZSALES' : params.source;

  // Query all authorized sectors in date/source scope so multi-sector `مدير ادارة` & auto-rollups work even under single-sector filter
  const scope = buildScopeFilter(user, { ...params, source: effectiveSource, sector: 'ALL' }, activeBatch.id, 'sr', db);
  const authorizedSectors =
    user.role === 'admin' ? loadActiveSectorsFromDb(db, activeBatch.id) : scope.authorizedSectors;
  const authSectorSet = new Set(authorizedSectors);

  const catSectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const catSelectedSet = new Set(catSectorFilter.sectors);

  const selectedJobTitle =
    params.jobTitle && params.jobTitle !== 'ALL' && params.jobTitle !== 'undefined' && params.jobTitle !== 'null'
      ? params.jobTitle.trim()
      : 'ALL';
  const selectedJobNorm = selectedJobTitle === 'ALL' ? '' : normalizeArabic(selectedJobTitle);

  // 1. Load Items and build sector-specific category mapping
  const itemRows = db
    .prepare(
      `SELECT
        item_code,
        item_name,
        COALESCE(category_name, '') AS category_name,
        COALESCE(chains_category, '') AS chains_category,
        COALESCE(army_category, '') AS army_category,
        COALESCE(top_retail_category, '') AS top_retail_category
       FROM items
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    item_code: string;
    item_name: string;
    category_name: string;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
  }>;

  const itemByExact = new Map<string, (typeof itemRows)[number]>();
  const itemByTrimmed = new Map<string, (typeof itemRows)[number]>();
  for (const it of itemRows) {
    const exact = normalizeCode(it.item_code);
    if (exact) {
      if (!itemByExact.has(exact)) itemByExact.set(exact, it);
      const trimmed = stripLeadingZeros(exact);
      if (trimmed && !itemByTrimmed.has(trimmed)) itemByTrimmed.set(trimmed, it);
    }
  }

  // Strictly use sector-specific classification columns (`تصنيف السلاسل`, `تصنيف الجيش`, `التوب ريتيل`)
  // Never fall back to `التصنيف A` (`it.category_name`)
  const getItemCategoryForSector = (it: (typeof itemRows)[number], sectorName: string): string => {
    const canonSec = canonicalizeSectorName(sectorName);
    const normSec = normalizeArabic(sectorName);
    if (
      canonSec === 'التوريد المباشر' ||
      canonSec === 'التوريد المركزي' ||
      normSec.includes('سلاسل') ||
      normSec.includes('مباشر') ||
      normSec.includes('مركزي')
    ) {
      return it.chains_category.trim();
    }
    if (canonSec === 'الجيش' || normSec.includes('جيش')) {
      return it.army_category.trim();
    }
    if (
      canonSec === 'التوب ريتيل' ||
      (normSec.includes('توب') && normSec.includes('ريتيل')) ||
      (normSec.includes('تجزئ') && normSec.includes('مميز'))
    ) {
      return it.top_retail_category.trim();
    }
    return (it.chains_category || it.army_category || it.top_retail_category).trim();
  };

  // Precompute defined categories per sector & unified `تصنيف السلاسل` from `تعريف الاصناف`
  const sectorCategoriesMap = new Map<string, Map<string, string>>();
  const allChainsCategoriesMap = new Map<string, string>();
  for (const sec of ORIGINAL_SECTORS) {
    const catMap = new Map<string, string>();
    for (const it of itemRows) {
      const rawCat = getItemCategoryForSector(it, sec);
      if (rawCat) {
        const norm = normalizeCategoryText(rawCat);
        if (norm && !catMap.has(norm)) {
          catMap.set(norm, rawCat.replace(/\s+/g, ' ').trim());
        }
      }
      const rawChainCat = it.chains_category.trim();
      if (rawChainCat) {
        const normChain = normalizeCategoryText(rawChainCat);
        if (normChain && !allChainsCategoriesMap.has(normChain)) {
          allChainsCategoriesMap.set(normChain, rawChainCat.replace(/\s+/g, ' ').trim());
        }
      }
    }
    sectorCategoriesMap.set(sec, catMap);
  }

  // 2. Load Sales Reps, Chains/Supervisors, and Branches metadata (strictly sector-aware)
  const repRows = db
    .prepare(
      `SELECT rep_code, rep_name, COALESCE(sector_name, '') AS sector_name, COALESCE(supervisor_name, '') AS supervisor_name
       FROM sales_reps
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;

  const repBySecExact = new Map<string, (typeof repRows)[number]>();
  const repBySecTrimmed = new Map<string, (typeof repRows)[number]>();
  const repByExact = new Map<string, (typeof repRows)[number]>();
  const repByTrimmed = new Map<string, (typeof repRows)[number]>();
  const repByNormName = new Map<string, (typeof repRows)[number]>();

  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const exact = normalizeCode(r.rep_code);
    const trimmed = stripLeadingZeros(exact);
    if (exact) {
      if (sec) {
        if (!repBySecExact.has(`${sec}::${exact}`)) repBySecExact.set(`${sec}::${exact}`, r);
        if (trimmed && !repBySecTrimmed.has(`${sec}::${trimmed}`)) repBySecTrimmed.set(`${sec}::${trimmed}`, r);
      }
      if (!repByExact.has(exact)) repByExact.set(exact, r);
      if (trimmed && !repByTrimmed.has(trimmed)) repByTrimmed.set(trimmed, r);
    }
    const normName = normalizeArabic(r.rep_name);
    if (normName && !repByNormName.has(normName)) {
      repByNormName.set(normName, r);
    }
  }

  const resolveRep = (code: string, sectorHint?: string) => {
    const exact = normalizeCode(code);
    if (!exact) return undefined;
    const trimmed = stripLeadingZeros(exact);
    if (sectorHint) {
      const secMatch =
        repBySecExact.get(`${sectorHint}::${exact}`) ??
        (trimmed ? repBySecTrimmed.get(`${sectorHint}::${trimmed}`) : undefined);
      if (secMatch) return secMatch;
    }
    return repByExact.get(exact) ?? (trimmed ? repByTrimmed.get(trimmed) : undefined);
  };

  const chainRows = db
    .prepare(
      `SELECT chain_code, chain_name, department_name, sector_name, COALESCE(supervisor_name, '') AS supervisor_name
       FROM departments_chains
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    chain_code: string;
    chain_name: string;
    department_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;

  const chainByExact = new Map<string, (typeof chainRows)[number]>();
  const chainByTrimmed = new Map<string, (typeof chainRows)[number]>();
  const chainByNormName = new Map<string, (typeof chainRows)[number]>();
  const chainSupervisorsBySector = new Map<string, Map<string, string>>(); // sec -> Map<normSup, displaySup>
  const departmentsBySector = new Map<string, Set<string>>();
  const chainsBySector = new Map<string, Set<string>>();

  for (const c of chainRows) {
    const exact = normalizeCode(c.chain_code);
    if (exact) {
      if (!chainByExact.has(exact)) chainByExact.set(exact, c);
      const trimmed = stripLeadingZeros(exact);
      if (trimmed && !chainByTrimmed.has(trimmed)) chainByTrimmed.set(trimmed, c);
    }
    const normChain = normalizeArabic(c.chain_name);
    if (normChain && !chainByNormName.has(normChain)) chainByNormName.set(normChain, c);

    const sec = canonicalizeSectorName(c.sector_name);
    const supClean = c.supervisor_name.trim();
    const supNorm = normalizeArabic(supClean);
    if (sec && supNorm && supClean !== 'غير محدد') {
      const sMap = chainSupervisorsBySector.get(sec) ?? new Map<string, string>();
      if (!sMap.has(supNorm)) sMap.set(supNorm, supClean);
      chainSupervisorsBySector.set(sec, sMap);
    }
    const deptNorm = normalizeArabic(c.department_name);
    if (sec && deptNorm) {
      const dSet = departmentsBySector.get(sec) ?? new Set<string>();
      dSet.add(deptNorm);
      departmentsBySector.set(sec, dSet);
    }
    if (sec && normChain) {
      const cSet = chainsBySector.get(sec) ?? new Set<string>();
      cSet.add(normChain);
      chainsBySector.set(sec, cSet);
    }
  }

  const repSupRepsMap = new Map<string, Set<string>>();
  const repSupDisplayMap = new Map<string, Map<string, string>>();
  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const supClean = r.supervisor_name.trim();
    const supNorm = normalizeArabic(supClean);
    const repKey = normalizeCode(r.rep_code);
    if (sec && supNorm && supClean !== 'غير محدد') {
      const dispMap = repSupDisplayMap.get(sec) ?? new Map<string, string>();
      if (!dispMap.has(supNorm)) dispMap.set(supNorm, supClean);
      repSupDisplayMap.set(sec, dispMap);
      if (repKey) {
        const k = `${sec}::${supNorm}`;
        const set = repSupRepsMap.get(k) ?? new Set<string>();
        set.add(repKey);
        repSupRepsMap.set(k, set);
      }
    }
  }

  const branchRows = db
    .prepare(
      `SELECT sector_name, COALESCE(rep_code, '') AS rep_code, COALESCE(supervisor_name, '') AS supervisor_name
       FROM branches
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{ sector_name: string; rep_code: string; supervisor_name: string }>;
  const branchSupRepsMap = new Map<string, Set<string>>();
  const branchSupDisplayMap = new Map<string, Map<string, string>>();
  const branchSupByRepMap = new Map<string, string>();
  for (const b of branchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    const supClean = b.supervisor_name.trim();
    const supNorm = normalizeArabic(supClean);
    const repDef = resolveRep(b.rep_code, sec);
    const repKey = normalizeCode(repDef?.rep_code || b.rep_code);
    if (sec && supNorm && supClean !== 'غير محدد') {
      const dispMap = branchSupDisplayMap.get(sec) ?? new Map<string, string>();
      if (!dispMap.has(supNorm)) dispMap.set(supNorm, supClean);
      branchSupDisplayMap.set(sec, dispMap);
      if (repKey) {
        const k = `${sec}::${supNorm}`;
        const set = branchSupRepsMap.get(k) ?? new Set<string>();
        set.add(repKey);
        branchSupRepsMap.set(k, set);
        if (!branchSupByRepMap.has(`${sec}::${repKey}`)) {
          branchSupByRepMap.set(`${sec}::${repKey}`, supClean);
        }
      }
    }
  }

  // 3. Load Saved In-App Targets (`item_category_targets`) isolated by period and Roster-Only Role Metadata
  // NOTE: Excel `category_targets.target_value` is intentionally IGNORED! Targets come strictly from `item_category_targets`.
  const targetWritePeriod = resolveTargetPeriodKeyForDisplay(db, activeBatch.id, params);
  const resolveSavedCatTarget = loadScopedItemCategoryTargetResolver(db, activeBatch.id, params);

  const rawCatRoster = db
    .prepare(
      `SELECT DISTINCT sector_name, job_title, employee_code, employee_name, category_name
       FROM category_targets
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    sector_name: string;
    job_title: string;
    employee_code: string;
    employee_name: string;
    category_name: string;
  }>;

  const supervisorSectorLookup = new Map<string, string>();
  for (const [sec, sups] of chainSupervisorsBySector.entries()) {
    for (const s of sups.keys()) {
      if (!supervisorSectorLookup.has(s)) supervisorSectorLookup.set(s, sec);
    }
  }

  const deptRules = getDepartmentManagerRules(db);
  const resolvedRoster = rawCatRoster.map((ct) => {
    const jobTitle = ct.job_title.trim();
    const employeeName = ct.employee_name.trim() || normalizeCode(ct.employee_code);
    const isDeptMgr = isDepartmentManagerJobTitle(jobTitle);
    const managedSectors = isDeptMgr
      ? resolveDepartmentManagerSectorsWithRules(employeeName, ct.sector_name, deptRules).sectors
      : [];

    let sec = ct.sector_name ? canonicalizeSectorName(ct.sector_name) : '';
    const normCode = normalizeCode(ct.employee_code);
    const normName = normalizeArabic(ct.employee_name);
    if (!sec && !isDeptMgr) {
      const repMatch =
        (normCode ? resolveRep(normCode) : undefined) ?? (normName ? repByNormName.get(normName) : undefined);
      if (repMatch && repMatch.sector_name) {
        sec = canonicalizeSectorName(repMatch.sector_name);
      } else if (normName && supervisorSectorLookup.has(normName)) {
        sec = supervisorSectorLookup.get(normName)!;
      }
    }
    return {
      sectorName: sec,
      rawSectorName: ct.sector_name,
      managedSectors,
      isDepartmentManager: isDeptMgr,
      employeeCode: normCode,
      employeeName,
      jobTitle,
      categoryName: ct.category_name.replace(/\s+/g, ' ').trim(),
    };
  });

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'chain') continue;
    const sec = canonicalizeSectorName(h.sectorName);
    if (!sec) continue;
    const supClean = (h.supervisorName || '').trim();
    const supNorm = normalizeArabic(supClean);
    if (supNorm && supClean !== 'غير محدد') {
      const sMap = chainSupervisorsBySector.get(sec) ?? new Map<string, string>();
      if (!sMap.has(supNorm)) sMap.set(supNorm, supClean);
      chainSupervisorsBySector.set(sec, sMap);
    }
    const deptNorm = normalizeArabic(h.departmentName || '');
    if (deptNorm) {
      const dSet = departmentsBySector.get(sec) ?? new Set<string>();
      dSet.add(deptNorm);
      departmentsBySector.set(sec, dSet);
    }
    const normChain = normalizeArabic(h.chainName || h.entityName || '');
    if (normChain) {
      const cSet = chainsBySector.get(sec) ?? new Set<string>();
      cSet.add(normChain);
      chainsBySector.set(sec, cSet);
    }
  }

  // 4. Query sales aggregated strictly by (sector, billing_date, branch, payer, rep, item) within active scope
  const salesRows = db
    .prepare(
      `SELECT
        COALESCE(sr.resolved_sector, 'غير مرتبط بقطاع') AS sector_name,
        COALESCE(sr.billing_date, '') AS billing_date,
        COALESCE(sr.resolved_branch_code, sr.sold_to_code, '') AS branch_code,
        COALESCE(sr.payer_code, '') AS payer_code,
        COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), '') AS chain_name,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '') AS rep_code,
        COALESCE(NULLIF(sr.resolved_rep_name, ''), '') AS rep_name,
        COALESCE(sr.item_code, '') AS item_code,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax
       FROM sales_records sr
       WHERE ${scope.sql}
       GROUP BY sr.resolved_sector, COALESCE(sr.billing_date, ''), COALESCE(sr.resolved_branch_code, sr.sold_to_code, ''), sr.payer_code, COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), ''), COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, ''), COALESCE(NULLIF(sr.resolved_rep_name, ''), ''), sr.item_code`
    )
    .all(...scope.args) as Array<{
    sector_name: string;
    billing_date: string;
    branch_code: string;
    payer_code: string;
    chain_name: string;
    rep_code: string;
    rep_name: string;
    item_code: string;
    sales: number;
    tax: number;
  }>;

  interface SalesTaxBucket {
    sales: number;
    tax: number;
  }
  const addBucket = (map: Map<string, SalesTaxBucket>, key: string, sales: number, tax: number) => {
    const b = map.get(key) ?? { sales: 0, tax: 0 };
    b.sales += sales;
    b.tax += tax;
    map.set(key, b);
  };

  const sectorCatAgg = new Map<string, SalesTaxBucket>();
  const sectorChainsCatAgg = new Map<string, SalesTaxBucket>();
  const sectorActiveCats = new Map<string, Map<string, string>>();
  const repCatAgg = new Map<string, SalesTaxBucket>();
  const unlinkedRepCatAgg = new Map<string, SalesTaxBucket>();
  const supCatAgg = new Map<string, SalesTaxBucket>();
  const deptCatAgg = new Map<string, SalesTaxBucket>();
  const chainCatAgg = new Map<string, SalesTaxBucket>();

  const activeRepsBySector = new Map<string, Map<string, { repCode: string; repName: string }>>();
  const activeRepUnclassifiedCatsBySector = new Map<string, Map<string, string>>();

  for (const r of salesRows) {
    const sec = r.sector_name === 'غير مرتبط بقطاع' ? r.sector_name : canonicalizeSectorName(r.sector_name);
    const bDate = (r.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const normItem = normalizeCode(r.item_code);
    const itemDef = normItem ? itemByExact.get(normItem) ?? itemByTrimmed.get(stripLeadingZeros(normItem)) : undefined;
    const rawCat = itemDef ? getItemCategoryForSector(itemDef, sec) : '';
    const cleanCat = rawCat ? rawCat.replace(/\s+/g, ' ').trim() : 'غير مصنف';
    const normCat = normalizeCategoryText(cleanCat) || UNCLASSIFIED_CAT_NORM;

    addBucket(sectorCatAgg, `${sec}::${normCat}`, r.sales, r.tax);
    if (r.sales !== 0 || r.tax !== 0) {
      const secActiveMap = sectorActiveCats.get(sec) ?? new Map<string, string>();
      if (!secActiveMap.has(normCat)) {
        secActiveMap.set(normCat, cleanCat);
      }
      sectorActiveCats.set(sec, secActiveMap);
    }

    // Unified `تصنيف السلاسل` aggregation per sector (used by `مدير ادارة`)
    const rawChainsCat = itemDef ? itemDef.chains_category.trim() : '';
    const cleanChainsCat = rawChainsCat ? rawChainsCat.replace(/\s+/g, ' ').trim() : 'غير مصنف';
    const normChainsCat = normalizeCategoryText(cleanChainsCat) || UNCLASSIFIED_CAT_NORM;
    addBucket(sectorChainsCatAgg, `${sec}::${normChainsCat}`, r.sales, r.tax);

    // Resolve period-aware branch / chain / rep strictly matching `sec`
    const periodBranch = r.branch_code ? periodIdx.resolveByPeriodOnly('branch', r.branch_code, '', mKey, bDate) : undefined;
    const effPeriodBranch =
      periodBranch && (!periodBranch.sectorName || canonicalizeSectorName(periodBranch.sectorName) === sec)
        ? periodBranch
        : undefined;
    const periodChain = periodIdx.resolveByPeriodOnly(
      'chain',
      r.payer_code || effPeriodBranch?.chainCode,
      r.chain_name || effPeriodBranch?.chainName,
      mKey,
      bDate
    );
    const effPeriodChain =
      periodChain && (!periodChain.sectorName || canonicalizeSectorName(periodChain.sectorName) === sec)
        ? periodChain
        : undefined;

    const rawRep = normalizeCode(r.rep_code);
    const periodRep = rawRep ? periodIdx.resolveByPeriodOnly('rep', rawRep, r.rep_name, mKey, bDate) : undefined;
    const effPeriodRep =
      periodRep && (!periodRep.sectorName || canonicalizeSectorName(periodRep.sectorName) === sec)
        ? periodRep
        : undefined;
    const repDef = rawRep ? resolveRep(rawRep, sec) : undefined;
    const repKey = repDef ? normalizeCode(repDef.rep_code) : rawRep;
    if (repKey) {
      addBucket(repCatAgg, `${sec}::${repKey}::${normCat}`, r.sales, r.tax);
      const secReps = activeRepsBySector.get(sec) ?? new Map<string, { repCode: string; repName: string }>();
      if (!secReps.has(repKey)) {
        secReps.set(repKey, {
          repCode: repKey,
          repName: (effPeriodRep?.repName || effPeriodRep?.entityName || repDef?.rep_name || r.rep_name || repKey).trim(),
        });
      }
      activeRepsBySector.set(sec, secReps);
    } else if (r.sales !== 0 || r.tax !== 0) {
      addBucket(unlinkedRepCatAgg, `${sec}::${normCat}`, r.sales, r.tax);
    }

    if (normCat === UNCLASSIFIED_CAT_NORM) {
      const unMap = activeRepUnclassifiedCatsBySector.get(sec) ?? new Map<string, string>();
      unMap.set(normCat, cleanCat);
      activeRepUnclassifiedCatsBySector.set(sec, unMap);
    }

    // Resolve chain -> supervisor & department strictly inside `sec` for this period
    const normPayer = normalizeCode(r.payer_code);
    const chainDef =
      (normPayer ? chainByExact.get(normPayer) ?? chainByTrimmed.get(stripLeadingZeros(normPayer)) : undefined) ??
      (r.chain_name ? chainByNormName.get(normalizeArabic(r.chain_name)) : undefined);
    const rawChainSup =
      (effPeriodChain?.supervisorName && effPeriodChain.supervisorName.trim() !== 'غير محدد'
        ? effPeriodChain.supervisorName
        : '') ||
      (chainDef && (!chainDef.sector_name || canonicalizeSectorName(chainDef.sector_name) === sec) && chainDef.supervisor_name.trim() !== 'غير محدد'
        ? chainDef.supervisor_name
        : '');
    const rawRepSup =
      (effPeriodRep?.supervisorName && effPeriodRep.supervisorName.trim() !== 'غير محدد'
        ? effPeriodRep.supervisorName
        : '') ||
      (repDef && (!repDef.sector_name || canonicalizeSectorName(repDef.sector_name) === sec) && repDef.supervisor_name.trim() !== 'غير محدد'
        ? repDef.supervisor_name
        : '');
    const resolvedSupName =
      rawChainSup ||
      (effPeriodBranch?.supervisorName && effPeriodBranch.supervisorName.trim() !== 'غير محدد'
        ? effPeriodBranch.supervisorName
        : '') ||
      rawRepSup ||
      (repKey ? branchSupByRepMap.get(`${sec}::${repKey}`) || '' : '') ||
      (chainDef?.supervisor_name && chainDef.supervisor_name.trim() !== 'غير محدد' ? chainDef.supervisor_name : '');
    const supNorm = normalizeArabic(resolvedSupName);
    if (supNorm) {
      addBucket(supCatAgg, `${sec}::${supNorm}::${normCat}`, r.sales, r.tax);
    }
    const effDept =
      effPeriodChain?.departmentName ||
      (chainDef && (!chainDef.sector_name || canonicalizeSectorName(chainDef.sector_name) === sec)
        ? chainDef.department_name
        : '') ||
      chainDef?.department_name ||
      '';
    const deptNorm = normalizeArabic(effDept);
    if (deptNorm) {
      addBucket(deptCatAgg, `${sec}::${deptNorm}::${normCat}`, r.sales, r.tax);
    }
    const effChainName = effPeriodChain?.chainName || effPeriodBranch?.chainName || chainDef?.chain_name || r.chain_name || '';
    const chainNorm = normalizeArabic(effChainName);
    if (chainNorm) {
      addBucket(chainCatAgg, `${sec}::${chainNorm}::${normCat}`, r.sales, r.tax);
    }
  }

  // 5. Sector visibility helpers
  const isSectorVisible = (sec: string): boolean => {
    if (!sec) return catSectorFilter.mode === 'ALL';
    if (user.role !== 'admin' && !authSectorSet.has(sec)) return false;
    if (catSectorFilter.mode === 'UNLINKED') return false;
    if (catSectorFilter.mode === 'MULTI' && !catSelectedSet.has(sec)) return false;
    return true;
  };
  const isDeptManagerVisible = (managedSectors: string[]): boolean => {
    if (catSectorFilter.mode === 'UNLINKED') return false;
    const authManaged =
      user.role === 'admin' ? managedSectors : managedSectors.filter((s) => authSectorSet.has(s));
    if (authManaged.length === 0) return false;
    if (catSectorFilter.mode === 'ALL') return true;
    return authManaged.some((s) => catSelectedSet.has(s));
  };

  // 6. Build full authorized matrix across all 4 tiers BEFORE applying jobTitle/sector display filters
  //    so `رافت محمد` always resolves Central Supply's per-category auto-target cleanly without double-counting!
  interface InternalMatrixRow {
    targetKey: string;
    sectorName: string;
    managedSectors: string[];
    isDepartmentManager: boolean;
    roleTier: 'dept_mgr' | 'sec_mgr' | 'sup' | 'rep';
    jobTitle: string;
    employeeCode: string;
    employeeName: string;
    categoryName: string;
    normCat: string;
    sales: number;
    tax: number;
    target: number;
    isAutoTarget: boolean;
  }

  const allMatrixRows: InternalMatrixRow[] = [];

  // 6A. Sector-scoped Rep rows (every rep in authorized sector x every category of that sector)
  for (const sec of authorizedSectors) {
    const secCatsMap = sectorCategoriesMap.get(sec) ?? new Map<string, string>();
    const secRepRoster = resolvedRoster.filter(
      (ct) => isSalesRepJobTitle(ct.jobTitle) && (!ct.sectorName || ct.sectorName === sec)
    );
    const repJobLabel = secRepRoster.find((ct) => ct.sectorName === sec)?.jobTitle || secRepRoster[0]?.jobTitle || 'مندوب مبيعات';

    const secRepsMap = new Map<string, { repKey: string; repCode: string; repName: string }>();
    for (const r of repRows) {
      if (canonicalizeSectorName(r.sector_name) !== sec) continue;
      const rk = normalizeCode(r.rep_code);
      if (!rk || secRepsMap.has(rk)) continue;
      secRepsMap.set(rk, {
        repKey: rk,
        repCode: rk,
        repName: r.rep_name.trim() || rk,
      });
    }
    for (const ct of secRepRoster) {
      if (ct.sectorName && ct.sectorName !== sec) continue;
      const resolved =
        (ct.employeeCode ? resolveRep(ct.employeeCode, sec) : undefined) ??
        repByNormName.get(normalizeArabic(ct.employeeName));
      if (resolved && resolved.sector_name && canonicalizeSectorName(resolved.sector_name) !== sec) continue;
      const rk = resolved
        ? normalizeCode(resolved.rep_code)
        : ct.employeeCode || normalizeArabic(ct.employeeName);
      if (!rk || secRepsMap.has(rk)) continue;
      secRepsMap.set(rk, {
        repKey: rk,
        repCode: resolved?.rep_code || ct.employeeCode,
        repName: resolved?.rep_name || ct.employeeName,
      });
    }
    const activeInSec = activeRepsBySector.get(sec);
    if (activeInSec) {
      for (const [rk, info] of activeInSec.entries()) {
        if (!secRepsMap.has(rk)) {
          secRepsMap.set(rk, {
            repKey: rk,
            repCode: info.repCode,
            repName: info.repName,
          });
        }
      }
    }

    const hasUnclassified = (activeRepUnclassifiedCatsBySector.get(sec)?.size ?? 0) > 0;

    for (const rep of secRepsMap.values()) {
      for (const [normCat, displayCat] of secCatsMap.entries()) {
        const st = repCatAgg.get(`${sec}::${rep.repKey}::${normCat}`);
        const sales = Number((st?.sales ?? 0).toFixed(2));
        const tax = Number((st?.tax ?? 0).toFixed(2));
        const targetKey = buildItemCategoryTargetKey(sec, repJobLabel, rep.repName, displayCat, targetWritePeriod);
        const primaryVal = resolveSavedCatTarget(sec, repJobLabel, rep.repName, displayCat);
        const fallbackVal = primaryVal !== 0 ? primaryVal : resolveSavedCatTarget(sec, 'مندوب مبيعات', rep.repName, displayCat);
        const target = Number(fallbackVal.toFixed(2));

        allMatrixRows.push({
          targetKey,
          sectorName: sec,
          managedSectors: [sec],
          isDepartmentManager: false,
          roleTier: 'rep',
          jobTitle: repJobLabel,
          employeeCode: rep.repCode,
          employeeName: rep.repName,
          categoryName: displayCat,
          normCat,
          sales,
          tax,
          target,
          isAutoTarget: false,
        });
      }

      if (hasUnclassified && !secCatsMap.has(UNCLASSIFIED_CAT_NORM)) {
        const unBucket = repCatAgg.get(`${sec}::${rep.repKey}::${UNCLASSIFIED_CAT_NORM}`);
        if (unBucket && (unBucket.sales !== 0 || unBucket.tax !== 0)) {
          const sales = Number(unBucket.sales.toFixed(2));
          const tax = Number(unBucket.tax.toFixed(2));
          const targetKey = buildItemCategoryTargetKey(sec, repJobLabel, rep.repName, 'غير مصنف', targetWritePeriod);
          const primaryVal = resolveSavedCatTarget(sec, repJobLabel, rep.repName, 'غير مصنف');
          const fallbackVal = primaryVal !== 0 ? primaryVal : resolveSavedCatTarget(sec, 'مندوب مبيعات', rep.repName, 'غير مصنف');
          const target = Number(fallbackVal.toFixed(2));
          allMatrixRows.push({
            targetKey,
            sectorName: sec,
            managedSectors: [sec],
            isDepartmentManager: false,
            roleTier: 'rep',
            jobTitle: repJobLabel,
            employeeCode: rep.repCode,
            employeeName: rep.repName,
            categoryName: 'غير مصنف',
            normCat: UNCLASSIFIED_CAT_NORM,
            sales,
            tax,
            target,
            isAutoTarget: false,
          });
        }
      }
    }

    // Capture any active sales in `sec` that had an empty/missing `rep_code` so rep totals match exact sector totals
    const secActiveCatsMap = sectorActiveCats.get(sec);
    if (secActiveCatsMap) {
      for (const [normCat, activeDisplayCat] of secActiveCatsMap.entries()) {
        const unlinkedBucket = unlinkedRepCatAgg.get(`${sec}::${normCat}`);
        if (!unlinkedBucket || (Math.abs(unlinkedBucket.sales) <= 0.005 && Math.abs(unlinkedBucket.tax) <= 0.005)) {
          continue;
        }
        const displayCat = secCatsMap.get(normCat) ?? activeDisplayCat ?? 'غير مصنف';
        const sales = Number(unlinkedBucket.sales.toFixed(2));
        const tax = Number(unlinkedBucket.tax.toFixed(2));
        const targetKey = buildItemCategoryTargetKey(sec, repJobLabel, 'فواتير بدون كود مندوب', displayCat, targetWritePeriod);
        const target = Number(resolveSavedCatTarget(sec, repJobLabel, 'فواتير بدون كود مندوب', displayCat).toFixed(2));
        allMatrixRows.push({
          targetKey,
          sectorName: sec,
          managedSectors: [sec],
          isDepartmentManager: false,
          roleTier: 'rep',
          jobTitle: repJobLabel,
          employeeCode: 'غير محدد',
          employeeName: 'فواتير بدون كود مندوب',
          categoryName: displayCat,
          normCat,
          sales,
          tax,
          target,
          isAutoTarget: false,
        });
      }
    }
  }

  // 6B. Sector-scoped Supervisors (`مشرف قطاع` / `مشرف مبيعات`) & Sector Managers (`مدير قطاع` / `قائد قطاع الجيش`)
  //     Strictly use ONLY the categories assigned to each manager/supervisor in `category_targets` (when present)
  //     so managers in the same sector/job title do NOT inherit each other's categories or duplicate sector totals.
  interface SectorStaffMember {
    sectorName: string;
    roleTier: 'sec_mgr' | 'sup';
    jobTitle: string;
    employeeCode: string;
    employeeName: string;
    assignedCategories: Map<string, string>;
    hasExplicitCategories: boolean;
  }
  const sectorStaffMap = new Map<string, SectorStaffMember>();

  const registerSectorStaff = (
    sec: string,
    roleTier: 'sec_mgr' | 'sup',
    jobTitle: string,
    employeeCode: string,
    employeeName: string,
    categoryName?: string
  ) => {
    if (!sec || !authSectorSet.has(sec)) return;
    const cleanName = employeeName.trim() || employeeCode;
    const normEmp = normalizeArabic(cleanName);
    if (!normEmp || cleanName === 'غير محدد') return;
    const dedupKey =
      roleTier === 'sup'
        ? `${sec}::SUP::${normEmp}`
        : `${sec}::${normalizeArabic(jobTitle)}::${normEmp}`;
    let staff = sectorStaffMap.get(dedupKey);
    if (!staff) {
      staff = {
        sectorName: sec,
        roleTier,
        jobTitle: jobTitle.trim(),
        employeeCode,
        employeeName: cleanName,
        assignedCategories: new Map<string, string>(),
        hasExplicitCategories: false,
      };
      sectorStaffMap.set(dedupKey, staff);
    }
    if (categoryName) {
      const normCat = normalizeCategoryText(categoryName);
      if (normCat) {
        staff.hasExplicitCategories = true;
        if (!staff.assignedCategories.has(normCat)) {
          const canonicalDisplay = sectorCategoriesMap.get(sec)?.get(normCat) ?? categoryName;
          staff.assignedCategories.set(normCat, canonicalDisplay);
        }
      }
    }
  };

  // Register non-rep, non-dept-manager roster entries from `category_targets` WITH their assigned categories
  const secSupervisorJobLabel = new Map<string, string>();
  for (const ct of resolvedRoster) {
    if (ct.isDepartmentManager || isSalesRepJobTitle(ct.jobTitle)) continue;
    if (!ct.sectorName || !authSectorSet.has(ct.sectorName)) continue;
    const tier: 'sec_mgr' | 'sup' = isSupervisorJobTitle(ct.jobTitle) ? 'sup' : 'sec_mgr';
    if (tier === 'sup' && !secSupervisorJobLabel.has(ct.sectorName)) {
      secSupervisorJobLabel.set(ct.sectorName, ct.jobTitle.trim());
    }
    registerSectorStaff(ct.sectorName, tier, ct.jobTitle, ct.employeeCode, ct.employeeName, ct.categoryName);
  }

  // Supplement supervisors from `departments_chains`, and if a sector still lacks supervisors, fall back to `branches`/`sales_reps`
  for (const sec of authorizedSectors) {
    const supJobTitle = secSupervisorJobLabel.get(sec) || 'مشرف قطاع';
    const chainSups = chainSupervisorsBySector.get(sec);
    if (chainSups) {
      for (const displaySup of chainSups.values()) {
        registerSectorStaff(sec, 'sup', supJobTitle, '', displaySup);
      }
    }
    const hasSupForSec = Array.from(sectorStaffMap.values()).some(
      (s) => s.sectorName === sec && s.roleTier === 'sup'
    );
    if (!hasSupForSec) {
      const brSups = branchSupDisplayMap.get(sec);
      if (brSups) {
        for (const displaySup of brSups.values()) {
          registerSectorStaff(sec, 'sup', supJobTitle, '', displaySup);
        }
      }
      const rSups = repSupDisplayMap.get(sec);
      if (rSups) {
        for (const displaySup of rSups.values()) {
          registerSectorStaff(sec, 'sup', supJobTitle, '', displaySup);
        }
      }
    }
  }

  const staffRenderedCats = new Map<SectorStaffMember, Map<string, string>>();
  const tierCategoryAssigneeCount = new Map<string, number>();
  const tierCategoryHasDeptChainAttr = new Map<string, boolean>();
  const staffBySectorJob = new Map<string, { sectorName: string; roleTier: 'sec_mgr' | 'sup'; jobTitle: string; members: SectorStaffMember[] }>();

  for (const staff of sectorStaffMap.values()) {
    const catsToRender = staff.hasExplicitCategories
      ? staff.assignedCategories
      : sectorCategoriesMap.get(staff.sectorName) ?? new Map<string, string>();
    staffRenderedCats.set(staff, catsToRender);

    const normJob = normalizeArabic(staff.jobTitle);
    const secJobKey = `${staff.sectorName}::${normJob}`;
    let grp = staffBySectorJob.get(secJobKey);
    if (!grp) {
      grp = {
        sectorName: staff.sectorName,
        roleTier: staff.roleTier,
        jobTitle: staff.jobTitle,
        members: [],
      };
      staffBySectorJob.set(secJobKey, grp);
    }
    grp.members.push(staff);

    const empNorm = normalizeArabic(staff.employeeName);
    const hasDeptChainMatch =
      staff.roleTier === 'sec_mgr' &&
      ((departmentsBySector.get(staff.sectorName)?.has(empNorm) ?? false) ||
        (chainsBySector.get(staff.sectorName)?.has(empNorm) ?? false));

    for (const normCat of catsToRender.keys()) {
      const k = `${staff.sectorName}::${normJob}::${normCat}`;
      tierCategoryAssigneeCount.set(k, (tierCategoryAssigneeCount.get(k) ?? 0) + 1);
      if (hasDeptChainMatch) {
        tierCategoryHasDeptChainAttr.set(k, true);
      }
    }
  }

  const assignedFallbackCatKeys = new Set<string>();

  const lookupSectorStaffSalesTax = (staff: SectorStaffMember, normCat: string): SalesTaxBucket => {
    const sec = staff.sectorName;
    const empNorm = normalizeArabic(staff.employeeName);
    const normJob = normalizeArabic(staff.jobTitle);
    const groupCatKey = `${sec}::${normJob}::${normCat}`;
    const assigneeCount = tierCategoryAssigneeCount.get(groupCatKey) ?? 0;

    // If ONLY ONE employee in this `(sector, jobTitle)` owns `normCat`, they account for the full
    // sector sales & tax of that category so sector totals stay identical across Rep / Supervisor / Manager.
    if (assigneeCount <= 1) {
      return sectorCatAgg.get(`${sec}::${normCat}`) ?? { sales: 0, tax: 0 };
    }

    if (staff.roleTier === 'sup') {
      const isChainSup = chainSupervisorsBySector.get(sec)?.has(empNorm) ?? false;
      const branchReps = branchSupRepsMap.get(`${sec}::${empNorm}`);
      const repSupReps = repSupRepsMap.get(`${sec}::${empNorm}`);
      if (isChainSup) {
        return supCatAgg.get(`${sec}::${empNorm}::${normCat}`) ?? { sales: 0, tax: 0 };
      }
      let totalSales = 0;
      let totalTax = 0;
      if (branchReps) {
        for (const rk of branchReps) {
          const b = repCatAgg.get(`${sec}::${rk}::${normCat}`);
          if (b) {
            totalSales += b.sales;
            totalTax += b.tax;
          }
        }
        return { sales: totalSales, tax: totalTax };
      }
      if (repSupReps) {
        for (const rk of repSupReps) {
          const b = repCatAgg.get(`${sec}::${rk}::${normCat}`);
          if (b) {
            totalSales += b.sales;
            totalTax += b.tax;
          }
        }
        return { sales: totalSales, tax: totalTax };
      }
      return supCatAgg.get(`${sec}::${empNorm}::${normCat}`) ?? { sales: 0, tax: 0 };
    }

    if (departmentsBySector.get(sec)?.has(empNorm)) {
      return deptCatAgg.get(`${sec}::${empNorm}::${normCat}`) ?? { sales: 0, tax: 0 };
    }
    if (chainsBySector.get(sec)?.has(empNorm)) {
      return chainCatAgg.get(`${sec}::${empNorm}::${normCat}`) ?? { sales: 0, tax: 0 };
    }
    // If other managers in this `(sec, jobTitle, normCat)` use dept/chain matching, this manager doesn't match any dept/chain
    if (tierCategoryHasDeptChainAttr.get(groupCatKey)) {
      return { sales: 0, tax: 0 };
    }
    // Otherwise avoid double-counting sector total across multiple unattributed managers
    if (assignedFallbackCatKeys.has(groupCatKey)) {
      return { sales: 0, tax: 0 };
    }
    assignedFallbackCatKeys.add(groupCatKey);
    return sectorCatAgg.get(`${sec}::${normCat}`) ?? { sales: 0, tax: 0 };
  };

  for (const grp of staffBySectorJob.values()) {
    const sec = grp.sectorName;
    const renderedSumByCat = new Map<string, SalesTaxBucket>();

    for (const staff of grp.members) {
      const catsToRender = staffRenderedCats.get(staff) ?? new Map<string, string>();
      for (const [normCat, displayCat] of catsToRender.entries()) {
        const st = lookupSectorStaffSalesTax(staff, normCat);
        const sales = Number(st.sales.toFixed(2));
        const tax = Number(st.tax.toFixed(2));
        addBucket(renderedSumByCat, normCat, sales, tax);
        const targetKey = buildItemCategoryTargetKey(staff.sectorName, staff.jobTitle, staff.employeeName, displayCat, targetWritePeriod);
        const target = Number(resolveSavedCatTarget(staff.sectorName, staff.jobTitle, staff.employeeName, displayCat).toFixed(2));

        allMatrixRows.push({
          targetKey,
          sectorName: staff.sectorName,
          managedSectors: [staff.sectorName],
          isDepartmentManager: false,
          roleTier: staff.roleTier,
          jobTitle: staff.jobTitle,
          employeeCode: staff.employeeCode,
          employeeName: staff.employeeName,
          categoryName: displayCat,
          normCat,
          sales,
          tax,
          target,
          isAutoTarget: false,
        });
      }
    }

    // Reconcile any active sector categories (including `'غير مصنف'` or unattributed chain/supervisor sales)
    // so total sales & tax for `(sec, jobTitle)` ALWAYS equal 100% of `sec` sector totals!
    const secActiveMap = sectorActiveCats.get(sec);
    if (secActiveMap && secActiveMap.size > 0) {
      const nonExplicitMember = grp.members.find((m) => !m.hasExplicitCategories);
      for (const [normCat, activeDisplayCat] of secActiveMap.entries()) {
        const expected = sectorCatAgg.get(`${sec}::${normCat}`);
        if (!expected) continue;
        const isCoveredByGroup =
          normCat === UNCLASSIFIED_CAT_NORM ||
          renderedSumByCat.has(normCat) ||
          grp.members.some((m) => !m.hasExplicitCategories);
        if (!isCoveredByGroup) continue;
        const rendered = renderedSumByCat.get(normCat) ?? { sales: 0, tax: 0 };
        const diffSales = Number((expected.sales - rendered.sales).toFixed(2));
        const diffTax = Number((expected.tax - rendered.tax).toFixed(2));
        if (Math.abs(diffSales) <= 0.005 && Math.abs(diffTax) <= 0.005) continue;

        const canonicalDisplay =
          sectorCategoriesMap.get(sec)?.get(normCat) ??
          activeDisplayCat ??
          (normCat === UNCLASSIFIED_CAT_NORM ? 'غير مصنف' : normCat);

        const targetOwner = rendered.sales === 0 && rendered.tax === 0 && nonExplicitMember ? nonExplicitMember : null;
        const employeeCode = targetOwner ? targetOwner.employeeCode : '';
        const employeeName = targetOwner
          ? targetOwner.employeeName
          : normCat === UNCLASSIFIED_CAT_NORM
            ? 'فواتير غير مصنفة'
            : 'غير مسند لموظف';
        const jobTitleForRow = targetOwner ? targetOwner.jobTitle : grp.jobTitle;
        const targetKey = buildItemCategoryTargetKey(sec, jobTitleForRow, employeeName, canonicalDisplay, targetWritePeriod);
        const target = Number(resolveSavedCatTarget(sec, jobTitleForRow, employeeName, canonicalDisplay).toFixed(2));

        allMatrixRows.push({
          targetKey,
          sectorName: sec,
          managedSectors: [sec],
          isDepartmentManager: false,
          roleTier: grp.roleTier,
          jobTitle: jobTitleForRow,
          employeeCode,
          employeeName,
          categoryName: canonicalDisplay,
          normCat,
          sales: diffSales,
          tax: diffTax,
          target,
          isAutoTarget: false,
        });
      }
    }
  }

  // 6C. Compute per-sector, per-category waterfall auto-targets for any autoRollup=true department manager
  // Priority per category: `مدير قطاع` > `مشرف قطاع` > `مندوب مبيعات` (prevents multi-level double counting!)
  const sectorAutoTargetByCat = new Map<string, Map<string, number>>();
  const sectorCatSums = new Map<string, Map<string, { secMgr: number; sup: number; rep: number }>>();
  for (const row of allMatrixRows) {
    if (row.roleTier === 'dept_mgr') continue;
    let catMap = sectorCatSums.get(row.sectorName);
    if (!catMap) {
      catMap = new Map();
      sectorCatSums.set(row.sectorName, catMap);
    }
    const entry = catMap.get(row.normCat) ?? { secMgr: 0, sup: 0, rep: 0 };
    if (row.roleTier === 'sec_mgr') entry.secMgr += row.target;
    else if (row.roleTier === 'sup') entry.sup += row.target;
    else if (row.roleTier === 'rep') entry.rep += row.target;
    catMap.set(row.normCat, entry);
  }
  for (const [sec, catMap] of sectorCatSums.entries()) {
    const resolvedMap = new Map<string, number>();
    for (const [normCat, sums] of catMap.entries()) {
      const resolved = sums.secMgr > 0 ? sums.secMgr : sums.sup > 0 ? sums.sup : sums.rep;
      resolvedMap.set(normCat, Number(resolved.toFixed(2)));
    }
    sectorAutoTargetByCat.set(sec, resolvedMap);
  }

  // 6D. Department Managers (`مدير إدارة` / `مدير ادارة`)
  interface DeptMgrDef {
    jobTitle: string;
    employeeCode: string;
    employeeName: string;
    managedSectors: string[];
    sectorLabel: string;
    autoRollup: boolean;
    assignedCategories: Map<string, string>;
    hasExplicitCategories: boolean;
  }
  const deptMgrMap = new Map<string, DeptMgrDef>();
  const registerDeptMgr = (
    rawName: string,
    rawCode: string,
    rawJobTitle: string,
    rawSectorName: string,
    categoryName?: string
  ) => {
    const cleanName = rawName.trim() || rawCode;
    const noSpace = normalizeArabic(cleanName).replace(/\s+/g, '');
    if (!noSpace) return;
    let dm = deptMgrMap.get(noSpace);
    if (!dm) {
      const { sectors: managedSectors, matchedRule } = resolveDepartmentManagerSectorsWithRules(
        cleanName,
        rawSectorName,
        deptRules
      );
      const autoRollup = matchedRule ? Boolean(matchedRule.autoRollup) : false;
      const sectorLabel = matchedRule?.sectorLabel || managedSectors.join(' + ');

      dm = {
        jobTitle: rawJobTitle.trim() || 'مدير إدارة',
        employeeCode: rawCode,
        employeeName: cleanName,
        managedSectors,
        sectorLabel,
        autoRollup,
        assignedCategories: new Map<string, string>(),
        hasExplicitCategories: false,
      };
      deptMgrMap.set(noSpace, dm);
    }
    if (categoryName) {
      const normCat = normalizeCategoryText(categoryName);
      if (normCat) {
        dm.hasExplicitCategories = true;
        if (!dm.assignedCategories.has(normCat)) {
          const canonicalDisplay =
            (dm.managedSectors.length === 1
              ? sectorCategoriesMap.get(dm.managedSectors[0])?.get(normCat)
              : undefined) ??
            allChainsCategoriesMap.get(normCat) ??
            categoryName;
          dm.assignedCategories.set(normCat, canonicalDisplay);
        }
      }
    }
  };

  for (const ct of resolvedRoster) {
    if (ct.isDepartmentManager) {
      registerDeptMgr(ct.employeeName, ct.employeeCode, ct.jobTitle, ct.rawSectorName, ct.categoryName);
    }
  }

  // Fallback: ensure configured department manager rules appear whenever their managed sectors exist in active batch
  const batchSectorsRows = db
    .prepare(`SELECT sector_name FROM sectors WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{ sector_name: string }>;
  const activeSectorsPresent = new Set<string>([
    ...batchSectorsRows.map((s) => canonicalizeSectorName(s.sector_name)),
    ...repRows.map((r) => canonicalizeSectorName(r.sector_name)),
    ...Array.from(activeRepsBySector.keys()),
  ]);

  for (const rule of deptRules) {
    const alreadyRegistered = Array.from(deptMgrMap.values()).some(
      (d) => matchDepartmentManagerRule([rule], d.employeeName) !== null
    );
    if (alreadyRegistered) continue;
    if (rule.sectors.some((s) => activeSectorsPresent.has(s) && authSectorSet.has(s))) {
      registerDeptMgr(rule.defaultDisplayName, '', 'مدير إدارة', rule.sectorLabel);
    }
  }

  for (const dm of deptMgrMap.values()) {
    if (user.role !== 'admin' && !dm.managedSectors.every((s) => authSectorSet.has(s))) {
      continue;
    }
    const authManaged = dm.managedSectors;
    if (authManaged.length === 0) continue;

    const fallbackCats =
      dm.managedSectors.length === 1
        ? sectorCategoriesMap.get(dm.managedSectors[0]) ?? allChainsCategoriesMap
        : allChainsCategoriesMap;
    const catsMap = dm.hasExplicitCategories ? dm.assignedCategories : fallbackCats;

    for (const [normCat, displayCat] of catsMap.entries()) {
      let totalSales = 0;
      let totalTax = 0;
      for (const sec of authManaged) {
        const b = sectorChainsCatAgg.get(`${sec}::${normCat}`);
        if (b) {
          totalSales += b.sales;
          totalTax += b.tax;
        }
      }
      const sales = Number(totalSales.toFixed(2));
      const tax = Number(totalTax.toFixed(2));
      const targetKey = buildItemCategoryTargetKey(dm.sectorLabel, dm.jobTitle, dm.employeeName, displayCat, targetWritePeriod);

      let target = 0;
      if (dm.autoRollup) {
        for (const sec of authManaged) {
          target += sectorAutoTargetByCat.get(sec)?.get(normCat) ?? 0;
        }
        target = Number(target.toFixed(2));
      } else {
        target = Number(resolveSavedCatTarget(dm.sectorLabel, dm.jobTitle, dm.employeeName, displayCat).toFixed(2));
      }

      allMatrixRows.push({
        targetKey,
        sectorName: dm.sectorLabel,
        managedSectors: dm.managedSectors,
        isDepartmentManager: true,
        roleTier: 'dept_mgr',
        jobTitle: dm.jobTitle,
        employeeCode: dm.employeeCode,
        employeeName: dm.employeeName,
        categoryName: displayCat,
        normCat,
        sales,
        tax,
        target,
        isAutoTarget: dm.autoRollup,
      });
    }
  }

  // 7. Filter by selectedSector & collect cascading jobTitleOptions, then filter by selectedJobTitle
  const sectorScopedRows = allMatrixRows.filter((row) =>
    row.isDepartmentManager
      ? isDeptManagerVisible(row.managedSectors)
      : isSectorVisible(row.sectorName)
  );

  const jobTitleMap = new Map<string, string>();
  for (const row of sectorScopedRows) {
    const normJob = normalizeArabic(row.jobTitle);
    if (normJob && !jobTitleMap.has(normJob)) {
      jobTitleMap.set(normJob, row.jobTitle);
    }
  }
  const jobTitleOptions = Array.from(jobTitleMap.values());

  const outputRows: ItemCategoryAnalysisRow[] = [];
  for (const row of sectorScopedRows) {
    if (selectedJobNorm && normalizeArabic(row.jobTitle) !== selectedJobNorm) continue;
    outputRows.push({
      targetKey: row.targetKey,
      sectorName: row.sectorName,
      jobTitle: row.jobTitle,
      employeeCode: row.employeeCode,
      employeeName: row.employeeName,
      categoryName: row.categoryName,
      sales: row.sales,
      tax: row.tax,
      target: row.target,
      achievementPct: calculateAchievementPct(row.sales, row.target, row.tax),
      isAutoTarget: row.isAutoTarget,
    });
  }

  outputRows.sort((a, b) => {
    const secCmp = a.sectorName.localeCompare(b.sectorName, 'ar');
    if (secCmp !== 0) return secCmp;
    const jobCmp = a.jobTitle.localeCompare(b.jobTitle, 'ar');
    if (jobCmp !== 0) return jobCmp;
    const empCmp = a.employeeName.localeCompare(b.employeeName, 'ar');
    if (empCmp !== 0) return empCmp;
    const salesDiff = b.sales - a.sales;
    if (salesDiff !== 0) return salesDiff;
    return a.categoryName.localeCompare(b.categoryName, 'ar');
  });

  return {
    rows: outputRows,
    jobTitleOptions,
    hasCategoryTargetsSheet: true,
    effectiveSource,
  };
}
