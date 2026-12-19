import type Database from 'better-sqlite3';
import type {
  ActiveBatchInfo,
  AggregationMetricRow,
  BranchMetricRow,
  BranchRepBreakdown,
  BranchRepDiagnostics,
  CommissionParticipantRow,
  CommissionRulesConfig,
  CommissionsAnalyticsResponse,
  DashboardSummaryResponse,
  DepartmentChainRow,
  ItemCategoriesAnalyticsResponse,
  ItemCategoryAnalysisRow,
  ItemMetricRow,
  RepMetricRow,
  RepTargetMode,
  ReturnsBonusAnalyticsResponse,
  ReturnsBonusRecordRow,
  ReturnsBonusScopeBucket,
  SalesSource,
  SalesTransactionRow,
  SectorMetricRow,
  TimelinePoint,
  UnlinkedRecordRow,
  UserProfile,
} from '../src/types/bi.ts';
import {
  canonicalCompareCode,
  canonicalizeSectorName,
  extractMonthKey,
  loadEntityPeriodIndex,
  normalizeArabic,
  normalizeCode,
  ORIGINAL_SECTORS,
  stripLeadingZeros,
  type EntityPeriodHistoryEntry,
} from './excel-engine.ts';
import { AuthorizationError } from '../src/utils/errors.ts';
import {
  getDepartmentManagerRules,
  matchDepartmentManagerRule,
  resolveDepartmentManagerSectorsWithRules,
} from '../src/utils/dept-manager-rules.ts';
import {
  COMMISSION_ROLE_LABELS,
  createDefaultCommissionRules,
  evaluateCommissionForParticipant,
  sanitizeCommissionRules,
} from '../src/utils/commissions.ts';
import { parseSectorFilter } from '../src/utils/sector-filter.ts';

export function calculateAchievementPct(sales: number, target: number, tax: number): number | null {
  const denominator = target - tax;
  if (denominator <= 0) {
    return null;
  }
  return Number(((sales / denominator) * 100).toFixed(2));
}

export function computeMeanAndMedian(values: readonly number[]): {
  count: number;
  mean: number | null;
  median: number | null;
} {
  const clean: number[] = [];
  for (const v of values) {
    if (typeof v === 'number' && Number.isFinite(v)) {
      clean.push(v);
    }
  }
  const count = clean.length;
  if (count === 0) {
    return { count: 0, mean: null, median: null };
  }
  let sum = 0;
  for (let i = 0; i < count; i++) {
    sum += clean[i];
  }
  const meanVal = sum / count;
  clean.sort((a, b) => a - b);
  const mid = Math.floor(count / 2);
  const medianVal = count % 2 === 1 ? clean[mid] : (clean[mid - 1] + clean[mid]) / 2;
  return {
    count,
    mean: Number.isFinite(meanVal) ? Number(meanVal.toFixed(2)) : null,
    median: Number.isFinite(medianVal) ? Number(medianVal.toFixed(2)) : null,
  };
}

export interface AnalyticsFilterParams {
  source: SalesSource;
  startDate?: string;
  endDate?: string;
  sector?: string | string[];
}

interface BatchDbRow {
  id: number;
  batch_uuid: string;
  filename: string;
  imported_by_name: string;
  created_at: string;
  vf05n_count: number;
  vf05n_sales_total: number;
  vf05n_net_sales_total: number;
  vf05n_tax_total: number;
  zsales_count: number;
  zsales_sales_total: number;
  zsales_net_sales_total: number;
  zsales_tax_total: number;
  unlinked_branch_count: number;
  unlinked_sector_count: number;
}

function getActiveBatch(db: Database.Database): ActiveBatchInfo | null {
  const row = db
    .prepare(`SELECT * FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as BatchDbRow | undefined;

  if (!row) return null;

  return {
    id: row.id,
    batchUuid: row.batch_uuid,
    filename: row.filename,
    importedByName: row.imported_by_name,
    createdAt: row.created_at,
    vf05nCount: row.vf05n_count,
    vf05nSalesTotal: row.vf05n_sales_total,
    vf05nNetSalesTotal: row.vf05n_net_sales_total ?? 0,
    vf05nTaxTotal: row.vf05n_tax_total,
    zsalesCount: row.zsales_count,
    zsalesSalesTotal: row.zsales_sales_total,
    zsalesNetSalesTotal: row.zsales_net_sales_total ?? 0,
    zsalesTaxTotal: row.zsales_tax_total,
    unlinkedBranchCount: row.unlinked_branch_count,
    unlinkedSectorCount: row.unlinked_sector_count,
  };
}

function extractValidMonthKey(raw?: string | null): string {
  const s = String(raw || '').trim();
  return /^\d{4}-\d{2}/.test(s) ? s.slice(0, 7) : '';
}

function getBatchRealMonths(db: Database.Database, batchId: number): string[] {
  try {
    const rows = db
      .prepare(
        `SELECT DISTINCT substr(billing_date, 1, 7) AS m
         FROM sales_records
         WHERE batch_id = ? AND billing_date IS NOT NULL AND length(trim(billing_date)) >= 7
         ORDER BY m ASC`
      )
      .all(batchId) as Array<{ m: string }>;
    return rows.map((r) => String(r.m || '').trim()).filter((m) => /^\d{4}-\d{2}$/.test(m));
  } catch {
    return [];
  }
}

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

function resolveTargetPeriodKeyForDisplay(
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

function resolveSectorTargetsForScope(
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

function loadActiveSectorsFromDb(db?: Database.Database, batchId?: number | null): string[] {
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

function resolveAuthorizedSectors(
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

function buildScopeFilter(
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

export function getDashboardSummary(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): DashboardSummaryResponse {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return {
      hasData: false,
      activeBatch: null,
      source: params.source,
      dateRange: { minDate: null, maxDate: null },
      kpis: {
        privateMarketsSales: 0,
        privateMarketsNetSales: 0,
        privateMarketsTarget: 0,
        privateMarketsTax: 0,
        privateMarketsVariance: 0,
        privateMarketsAchievementPct: null,
        directAndArmySales: 0,
        directAndArmyNetSales: 0,
        directAndArmyTarget: 0,
        directAndArmyAchievementPct: null,
        chainsSectorSales: 0,
        chainsSectorNetSales: 0,
        chainsSectorTarget: 0,
        chainsSectorAchievementPct: null,
        unlinkedSectorSales: 0,
        unlinkedSectorNetSales: 0,
        unlinkedSectorCount: 0,
        unlinkedBranchSales: 0,
        unlinkedBranchNetSales: 0,
        unlinkedBranchCount: 0,
        totalSourceRecords: 0,
        totalSourceSales: 0,
        totalSourceNetSales: 0,
        totalSourceTax: 0,
      },
      sectors: [],
      aggregations: [],
      timeline: [],
      sourceComparison: null,
      salesStats: {
        recordCount: 0,
        monthCount: 0,
        grossMean: null,
        grossMedian: null,
        netMean: null,
        netMedian: null,
      },
    };
  }

  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  const dateBounds = db
    .prepare(
      `SELECT MIN(billing_date) AS min_date, MAX(billing_date) AS max_date
       FROM sales_records sr
       WHERE ${scope.sql} AND billing_date != ''`
    )
    .get(...scope.args) as { min_date: string | null; max_date: string | null };

  // Fetch sector targets isolated by period (`sector_period_targets` with fallback to `sectors`)
  const targetBySector = resolveSectorTargetsForScope(db, activeBatch.id, params);

  // Group sales by resolved_sector
  const groupedSales = db
    .prepare(
      `SELECT
        resolved_sector AS sector_name,
        COALESCE(SUM(sales_value), 0) AS sales,
        COALESCE(SUM(net_sales_value), 0) AS net_sales,
        COALESCE(SUM(tax_value), 0) AS tax,
        COUNT(*) AS record_count,
        SUM(CASE WHEN is_return = 1 THEN 1 ELSE 0 END) AS return_count,
        COALESCE(SUM(CASE WHEN is_return = 1 THEN sales_value ELSE 0 END), 0) AS return_value
       FROM sales_records sr
       WHERE ${scope.sql}
       GROUP BY resolved_sector`
    )
    .all(...scope.args) as Array<{
    sector_name: string | null;
    sales: number;
    net_sales: number;
    tax: number;
    record_count: number;
    return_count: number;
    return_value: number;
  }>;

  const salesBySector = new Map<
    string,
    { sales: number; netSales: number; tax: number; count: number; returnCount: number; returnValue: number }
  >();
  let unlinkedSectorSales = 0;
  let unlinkedSectorNetSales = 0;
  let unlinkedSectorCount = 0;
  let unlinkedSectorTax = 0;

  for (const row of groupedSales) {
    if (!row.sector_name) {
      unlinkedSectorSales += row.sales;
      unlinkedSectorNetSales += row.net_sales;
      unlinkedSectorTax += row.tax;
      unlinkedSectorCount += row.record_count;
    } else {
      salesBySector.set(row.sector_name, {
        sales: row.sales,
        netSales: row.net_sales,
        tax: row.tax,
        count: row.record_count,
        returnCount: row.return_count,
        returnValue: row.return_value,
      });
    }
  }

  const sectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const selectedSectorSet = new Set(sectorFilter.sectors);

  // Determine which original sectors are visible to this user & filter
  const visibleOriginalSectors = ORIGINAL_SECTORS.filter((sName) => {
    if (user.role !== 'admin' && !scope.authorizedSectors.includes(sName)) return false;
    if (sectorFilter.mode === 'UNLINKED') return false;
    if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(sName)) return false;
    return true;
  });

  // Also check any non-original sector present in sales or DB sectors table (if authorized / admin)
  const extraSectorNames = new Set<string>();
  for (const name of [...Array.from(salesBySector.keys()), ...Array.from(targetBySector.keys())]) {
    if (!ORIGINAL_SECTORS.includes(name as (typeof ORIGINAL_SECTORS)[number])) {
      if (user.role !== 'admin' && !scope.authorizedSectors.includes(name)) continue;
      if (sectorFilter.mode === 'UNLINKED') continue;
      if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(name)) continue;
      extraSectorNames.add(name);
    }
  }

  const sectorRows: SectorMetricRow[] = [];
  for (const sName of [...visibleOriginalSectors, ...Array.from(extraSectorNames)]) {
    const agg = salesBySector.get(sName) ?? { sales: 0, netSales: 0, tax: 0, count: 0, returnCount: 0, returnValue: 0 };
    const targetInfo = targetBySector.get(sName) ?? {
      target: 0,
      isOriginal: ORIGINAL_SECTORS.includes(sName as (typeof ORIGINAL_SECTORS)[number]),
    };
    const sales = Number(agg.sales.toFixed(2));
    const netSales = Number(agg.netSales.toFixed(2));
    const tax = Number(agg.tax.toFixed(2));
    const target = Number(targetInfo.target.toFixed(2));
    const variance = Number((sales - target).toFixed(2));

    sectorRows.push({
      sectorName: sName,
      sales,
      netSales,
      tax,
      target,
      variance,
      achievementPct: calculateAchievementPct(sales, target, tax),
      recordCount: agg.count,
      returnCount: agg.returnCount,
      returnValue: Number(agg.returnValue.toFixed(2)),
      isOriginalSector: targetInfo.isOriginal,
    });
  }

  // Helper to compute executive aggregations ONLY from authorized original sectors (no double counting)
  const sumSectors = (names: readonly string[]) => {
    let sales = 0;
    let netSales = 0;
    let tax = 0;
    let target = 0;
    let countIncluded = 0;
    for (const name of names) {
      if (user.role !== 'admin' && !scope.authorizedSectors.includes(name)) continue;
      if (sectorFilter.mode === 'UNLINKED') continue;
      if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(name)) continue;
      const row = sectorRows.find((r) => r.sectorName === name);
      if (row) {
        sales += row.sales;
        netSales += row.netSales;
        tax += row.tax;
        target += row.target;
        countIncluded++;
      }
    }
    sales = Number(sales.toFixed(2));
    netSales = Number(netSales.toFixed(2));
    tax = Number(tax.toFixed(2));
    target = Number(target.toFixed(2));
    return {
      sales,
      netSales,
      tax,
      target,
      variance: Number((sales - target).toFixed(2)),
      achievementPct: calculateAchievementPct(sales, target, tax),
      isPartial: countIncluded < names.length,
    };
  };

  const privateMarkets = sumSectors(['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش']);
  const directAndArmy = sumSectors(['التوريد المباشر', 'التوب ريتيل', 'الجيش']);
  const chainsSector = sumSectors(['التوريد المباشر', 'التوريد المركزي']);

  const aggregations: AggregationMetricRow[] = [
    {
      key: 'private_markets',
      title: 'إجمالي الأسواق الخاصة',
      subtitle: 'مجموع القطاعات الأربعة الأصلية',
      includedSectors: ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش'],
      sales: privateMarkets.sales,
      netSales: privateMarkets.netSales,
      tax: privateMarkets.tax,
      target: privateMarkets.target,
      variance: privateMarkets.variance,
      achievementPct: privateMarkets.achievementPct,
      isPartialForUser: privateMarkets.isPartial,
    },
    {
      key: 'direct_and_army',
      title: 'إجمالي المباشر والجيش',
      subtitle: 'التوريد المباشر + التوب ريتيل + الجيش',
      includedSectors: ['التوريد المباشر', 'التوب ريتيل', 'الجيش'],
      sales: directAndArmy.sales,
      netSales: directAndArmy.netSales,
      tax: directAndArmy.tax,
      target: directAndArmy.target,
      variance: directAndArmy.variance,
      achievementPct: directAndArmy.achievementPct,
      isPartialForUser: directAndArmy.isPartial,
    },
    {
      key: 'chains_sector',
      title: 'إجمالي قطاع السلاسل',
      subtitle: 'التوريد المباشر + التوريد المركزي',
      includedSectors: ['التوريد المباشر', 'التوريد المركزي'],
      sales: chainsSector.sales,
      netSales: chainsSector.netSales,
      tax: chainsSector.tax,
      target: chainsSector.target,
      variance: chainsSector.variance,
      achievementPct: chainsSector.achievementPct,
      isPartialForUser: chainsSector.isPartial,
    },
  ];

  // Unlinked branches within scope
  const unlinkedBranchRow = db
    .prepare(
      `SELECT COUNT(*) AS cnt, COALESCE(SUM(sales_value), 0) AS sales, COALESCE(SUM(net_sales_value), 0) AS net_sales
       FROM sales_records sr
       WHERE ${scope.sql} AND sr.resolved_branch_code IS NULL`
    )
    .get(...scope.args) as { cnt: number; sales: number; net_sales: number };

  const totalScopeRow = db
    .prepare(
      `SELECT COUNT(*) AS cnt, COALESCE(SUM(sales_value), 0) AS sales, COALESCE(SUM(net_sales_value), 0) AS net_sales, COALESCE(SUM(tax_value), 0) AS tax
       FROM sales_records sr
       WHERE ${scope.sql}`
    )
    .get(...scope.args) as { cnt: number; sales: number; net_sales: number; tax: number };

  // Timeline
  const timeline = getTimelineSeries(db, user, params);

  // Source comparison (admin sees full batch comparison; sector user sees their authorized scope comparison across VF05N vs ZSALES)
  const buildSourceSum = (src: SalesSource) => {
    const srcScope = buildScopeFilter(user, { ...params, source: src }, activeBatch.id, 'sr', db);
    const row = db
      .prepare(
        `SELECT
          COUNT(*) AS cnt,
          COALESCE(SUM(sales_value), 0) AS sales,
          COALESCE(SUM(net_sales_value), 0) AS net_sales,
          COALESCE(SUM(tax_value), 0) AS tax,
          SUM(CASE WHEN is_return = 1 THEN 1 ELSE 0 END) AS return_cnt
         FROM sales_records sr
         WHERE ${srcScope.sql}`
      )
      .get(...srcScope.args) as { cnt: number; sales: number; net_sales: number; tax: number; return_cnt: number };

    return {
      count: row.cnt,
      salesTotal: Number(row.sales.toFixed(2)),
      netSalesTotal: Number(row.net_sales.toFixed(2)),
      taxTotal: Number(row.tax.toFixed(2)),
      returnCount: row.return_cnt || 0,
    };
  };

  const vfComp = buildSourceSum('VF05N');
  const zsComp = buildSourceSum('ZSALES');
  const salesDiff = Number((vfComp.salesTotal - zsComp.salesTotal).toFixed(2));
  const netSalesDiff = Number((vfComp.netSalesTotal - zsComp.netSalesTotal).toFixed(2));
  const taxDiff = Number((vfComp.taxTotal - zsComp.taxTotal).toFixed(2));

  // Aggregate monthly totals (Year-Month extracted from billing_date, excluding invalid/empty dates)
  // on the exact same filtered sales_records scope as the primary sales card, then compute Mean & Median
  const primaryStatsPlaceholders = ORIGINAL_SECTORS.map(() => '?').join(', ');
  const statsSql =
    sectorFilter.mode === 'UNLINKED'
      ? `SELECT sr.billing_date AS b_date,
                COALESCE(SUM(sr.sales_value), 0) AS sales_sum,
                COALESCE(SUM(sr.net_sales_value), 0) AS net_sales_sum
         FROM sales_records sr
         WHERE ${scope.sql}
         GROUP BY sr.billing_date`
      : `SELECT sr.billing_date AS b_date,
                COALESCE(SUM(sr.sales_value), 0) AS sales_sum,
                COALESCE(SUM(sr.net_sales_value), 0) AS net_sales_sum
         FROM sales_records sr
         WHERE ${scope.sql} AND sr.resolved_sector IN (${primaryStatsPlaceholders})
         GROUP BY sr.billing_date`;
  const statsArgs =
    sectorFilter.mode === 'UNLINKED' ? scope.args : [...scope.args, ...ORIGINAL_SECTORS];

  const statsRows = db.prepare(statsSql).all(...statsArgs) as Array<{
    b_date: string | null;
    sales_sum: unknown;
    net_sales_sum: unknown;
  }>;
  const monthlyTotals = new Map<string, { gross: number; net: number }>();
  for (const r of statsRows) {
    const monthKey = extractMonthKey(r.b_date);
    if (monthKey === 'UNSPECIFIED') continue;
    const g = typeof r.sales_sum === 'number' ? r.sales_sum : Number(r.sales_sum);
    const n = typeof r.net_sales_sum === 'number' ? r.net_sales_sum : Number(r.net_sales_sum);
    const prev = monthlyTotals.get(monthKey) ?? { gross: 0, net: 0 };
    if (Number.isFinite(g)) prev.gross += g;
    if (Number.isFinite(n)) prev.net += n;
    monthlyTotals.set(monthKey, prev);
  }
  const monthlyGrossValues: number[] = [];
  const monthlyNetValues: number[] = [];
  for (const m of monthlyTotals.values()) {
    monthlyGrossValues.push(Number(m.gross.toFixed(2)));
    monthlyNetValues.push(Number(m.net.toFixed(2)));
  }
  const grossStats = computeMeanAndMedian(monthlyGrossValues);
  const netStats = computeMeanAndMedian(monthlyNetValues);

  return {
    hasData: true,
    activeBatch,
    source: params.source,
    dateRange: {
      minDate: dateBounds.min_date,
      maxDate: dateBounds.max_date,
    },
    kpis: {
      privateMarketsSales: privateMarkets.sales,
      privateMarketsNetSales: privateMarkets.netSales,
      privateMarketsTarget: privateMarkets.target,
      privateMarketsTax: privateMarkets.tax,
      privateMarketsVariance: privateMarkets.variance,
      privateMarketsAchievementPct: privateMarkets.achievementPct,
      directAndArmySales: directAndArmy.sales,
      directAndArmyNetSales: directAndArmy.netSales,
      directAndArmyTarget: directAndArmy.target,
      directAndArmyAchievementPct: directAndArmy.achievementPct,
      chainsSectorSales: chainsSector.sales,
      chainsSectorNetSales: chainsSector.netSales,
      chainsSectorTarget: chainsSector.target,
      chainsSectorAchievementPct: chainsSector.achievementPct,
      unlinkedSectorSales: Number(unlinkedSectorSales.toFixed(2)),
      unlinkedSectorNetSales: Number(unlinkedSectorNetSales.toFixed(2)),
      unlinkedSectorCount,
      unlinkedBranchSales: Number(unlinkedBranchRow.sales.toFixed(2)),
      unlinkedBranchNetSales: Number(unlinkedBranchRow.net_sales.toFixed(2)),
      unlinkedBranchCount: unlinkedBranchRow.cnt,
      totalSourceRecords: totalScopeRow.cnt,
      totalSourceSales: Number(totalScopeRow.sales.toFixed(2)),
      totalSourceNetSales: Number(totalScopeRow.net_sales.toFixed(2)),
      totalSourceTax: Number(totalScopeRow.tax.toFixed(2)),
    },
    sectors: sectorRows,
    aggregations,
    timeline,
    salesStats: {
      recordCount: grossStats.count,
      monthCount: grossStats.count,
      grossMean: grossStats.mean,
      grossMedian: grossStats.median,
      netMean: netStats.mean,
      netMedian: netStats.median,
    },
    sourceComparison: {
      vf05n: vfComp,
      zsales: zsComp,
      salesDifference: salesDiff,
      netSalesDifference: netSalesDiff,
      taxDifference: taxDiff,
      isMatched: Math.abs(salesDiff) <= 0.05 && vfComp.count > 0 && zsComp.count > 0,
    },
  };
}

function classifyCommercialIndustrial(rawCategory: string | null | undefined): 'commercial' | 'industrial' | 'other' {
  const norm = normalizeArabic(rawCategory || '');
  if (!norm) return 'other';
  if (norm.includes('تجاري')) return 'commercial';
  if (norm.includes('صناعي')) return 'industrial';
  return 'other';
}

export function getDepartmentsChainsBreakdown(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): DepartmentChainRow[] {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) return [];
  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  const hasItemRow = db
    .prepare(`SELECT 1 AS ok FROM sales_records sr WHERE ${scope.sql} AND sr.item_code != '' LIMIT 1`)
    .get(...scope.args) as { ok: number } | undefined;
  const sourceHasItems = Boolean(hasItemRow);

  interface DeptChainDef {
    chain_code: string;
    chain_name: string;
    department_name: string;
    sector_name: string;
    supervisor_name: string;
  }

  const chainDefs = db
    .prepare(
      `SELECT chain_code, chain_name, department_name, sector_name, supervisor_name
       FROM departments_chains
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as DeptChainDef[];

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  const histChainBySecExact = new Map<string, EntityPeriodHistoryEntry>();
  const histChainBySecTrimmed = new Map<string, EntityPeriodHistoryEntry>();
  const histChainBySecNormName = new Map<string, EntityPeriodHistoryEntry>();
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'chain') continue;
    const sec = canonicalizeSectorName(h.sectorName);
    if (!sec) continue;
    const exact = normalizeCode(h.entityCode);
    const trimmed = stripLeadingZeros(exact);
    const normN = normalizeArabic(h.chainName || h.entityName);
    if (exact) histChainBySecExact.set(`${sec}::${exact}`, h);
    if (trimmed) histChainBySecTrimmed.set(`${sec}::${trimmed}`, h);
    if (normN) histChainBySecNormName.set(`${sec}::${normN}`, h);
  }
  const resolveHistoricalChainForSector = (
    sec: string,
    rawCode: string,
    rawName?: string | null
  ): EntityPeriodHistoryEntry | undefined => {
    if (!sec || sec === 'غير مرتبط بقطاع') return undefined;
    const exact = normalizeCode(rawCode);
    if (exact) {
      const m1 = histChainBySecExact.get(`${sec}::${exact}`);
      if (m1) return m1;
      const m2 = histChainBySecTrimmed.get(`${sec}::${stripLeadingZeros(exact)}`);
      if (m2) return m2;
    }
    const normN = normalizeArabic(rawName || '');
    if (normN) {
      const m3 = histChainBySecNormName.get(`${sec}::${normN}`);
      if (m3) return m3;
    }
    return undefined;
  };

  const chainByExactCode = new Map<string, DeptChainDef>();
  const chainByTrimmedCode = new Map<string, DeptChainDef>();
  const chainByNormName = new Map<string, DeptChainDef>();

  for (const dc of chainDefs) {
    const exactCode = normalizeCode(dc.chain_code);
    if (exactCode && !chainByExactCode.has(exactCode)) {
      chainByExactCode.set(exactCode, dc);
    }
    const trimmed = stripLeadingZeros(exactCode);
    if (trimmed && !chainByTrimmedCode.has(trimmed)) {
      chainByTrimmedCode.set(trimmed, dc);
    }
    const normName = normalizeArabic(dc.chain_name);
    if (normName && !chainByNormName.has(normName)) {
      chainByNormName.set(normName, dc);
    }
  }

  const resolveChainDef = (rawCode: string, rawName?: string | null): DeptChainDef | undefined => {
    const exact = normalizeCode(rawCode);
    if (exact) {
      const m1 = chainByExactCode.get(exact);
      if (m1) return m1;
      const m2 = chainByTrimmedCode.get(stripLeadingZeros(exact));
      if (m2) return m2;
    }
    const normN = normalizeArabic(rawName || '');
    if (normN) {
      const m3 = chainByNormName.get(normN);
      if (m3) return m3;
    }
    return undefined;
  };

  const rows = db
    .prepare(
      `SELECT
        COALESCE(sr.payer_code, '') AS payer_code,
        COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), '') AS raw_chain_name,
        COALESCE(MAX(NULLIF(sr.resolved_department, '')), '') AS raw_department,
        COALESCE(sr.resolved_sector, 'غير مرتبط بقطاع') AS sector_name,
        COALESCE(sr.billing_date, '') AS billing_date,
        COALESCE(NULLIF(TRIM(rep.supervisor_name), ''), '') AS rep_supervisor,
        COALESCE(it.category_name, '') AS item_category,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.net_sales_value), 0) AS net_sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax,
        COUNT(*) AS record_count
       FROM sales_records sr
       LEFT JOIN sales_reps rep
         ON rep.batch_id = sr.batch_id AND rep.rep_code = sr.resolved_rep_code
       LEFT JOIN items it
         ON it.batch_id = sr.batch_id AND it.item_code = sr.item_code
       WHERE ${scope.sql}
       GROUP BY sr.payer_code, COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), ''), sr.resolved_sector, COALESCE(sr.billing_date, ''), COALESCE(NULLIF(TRIM(rep.supervisor_name), ''), ''), COALESCE(it.category_name, '')`
    )
    .all(...scope.args) as Array<{
    payer_code: string;
    raw_chain_name: string;
    raw_department: string;
    sector_name: string;
    billing_date: string;
    rep_supervisor: string;
    item_category: string;
    sales: number;
    net_sales: number;
    tax: number;
    record_count: number;
  }>;

  // Consolidate rows per (sector_name, supervisor_name, normalized_chain_name)
  interface AggChain {
    chainCode: string;
    chainName: string;
    departmentName: string;
    sectorName: string;
    supervisorName: string;
    commercialSales: number;
    industrialSales: number;
    sales: number;
    netSales: number;
    tax: number;
    recordCount: number;
  }

  interface AggChainWithKey extends AggChain {
    codeSet: Set<string>;
  }

  const chainMap = new Map<string, AggChainWithKey>();
  const masterKeyByDef = new WeakMap<DeptChainDef, string>();

  const buildUnifiedChainKey = (
    sectorName: string,
    supervisorName: string,
    chainName: string,
    fallbackCode: string
  ): string => {
    const canonSec = sectorName === 'غير مرتبط بقطاع' ? sectorName : canonicalizeSectorName(sectorName) || 'غير مرتبط بقطاع';
    const normSup = normalizeArabic(supervisorName) || 'غير محدد';
    const normChain = normalizeArabic(chainName);
    return `unified::${canonSec}::${normSup}::${normChain || normalizeCode(fallbackCode) || fallbackCode}`;
  };

  const sectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const selectedSectorSet = new Set(sectorFilter.sectors);

  // Master List: Pre-seed ALL chains/supervisors defined in `تعريف الإدارات والقطاعات` (filtered only by RBAC & sector filter)
  // consolidated by normalized chain name within each (sector, supervisor) so multi-code chains appear as one unified row.
  for (const dc of chainDefs) {
    const dcSector = canonicalizeSectorName(dc.sector_name) || 'غير مرتبط بقطاع';
    if (user.role !== 'admin' && !scope.authorizedSectors.includes(dcSector)) continue;
    if (sectorFilter.mode === 'UNLINKED') {
      if (dcSector !== 'غير مرتبط بقطاع') continue;
    } else if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(dcSector)) {
      continue;
    }

    const exactCode = normalizeCode(dc.chain_code) || dc.chain_code;
    const dcName = (dc.chain_name || exactCode).trim();
    const dcDept = dc.department_name || 'غير مصنف';
    const dcSupervisor = (dc.supervisor_name && dc.supervisor_name.trim()) || 'غير محدد';
    const masterKey = buildUnifiedChainKey(dcSector, dcSupervisor, dcName, exactCode);

    const existing = chainMap.get(masterKey);
    if (!existing) {
      const codeSet = new Set<string>();
      if (exactCode) codeSet.add(exactCode);
      chainMap.set(masterKey, {
        chainCode: exactCode,
        chainName: dcName,
        departmentName: dcDept,
        sectorName: dcSector,
        supervisorName: dcSupervisor,
        commercialSales: 0,
        industrialSales: 0,
        sales: 0,
        netSales: 0,
        tax: 0,
        recordCount: 0,
        codeSet,
      });
    } else if (exactCode && !existing.codeSet.has(exactCode)) {
      existing.codeSet.add(exactCode);
      existing.chainCode = Array.from(existing.codeSet).join(', ');
    }
    masterKeyByDef.set(dc, masterKey);
  }

  // Fold sales_records into sector-aware unified chain rows (never overwriting historical r.sector_name with current dcMatch.sector_name)
  for (const r of rows) {
    const dcMatch = resolveChainDef(r.payer_code, r.raw_chain_name);
    const rowSector =
      r.sector_name && r.sector_name !== 'غير مرتبط بقطاع'
        ? canonicalizeSectorName(r.sector_name)
        : r.sector_name === 'غير مرتبط بقطاع'
          ? 'غير مرتبط بقطاع'
          : canonicalizeSectorName(dcMatch?.sector_name || '') || 'غير مرتبط بقطاع';

    const dcMatchesRowSector = Boolean(dcMatch && canonicalizeSectorName(dcMatch.sector_name) === rowSector);
    const bDate = (r.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const exactPeriodChain = periodIdx.resolveByPeriodOnly('chain', r.payer_code, r.raw_chain_name, mKey, bDate);
    const histChain =
      (exactPeriodChain && canonicalizeSectorName(exactPeriodChain.sectorName) === rowSector
        ? exactPeriodChain
        : undefined) ?? resolveHistoricalChainForSector(rowSector, r.payer_code, r.raw_chain_name);

    const periodRep =
      r.rep_supervisor || !bDate
        ? undefined
        : periodIdx.resolveByPeriodOnly('rep', '', '', mKey, bDate);

    const resolvedCode =
      (dcMatchesRowSector ? dcMatch?.chain_code : undefined) ||
      histChain?.chainCode ||
      histChain?.entityCode ||
      normalizeCode(r.payer_code) ||
      r.payer_code;
    const resolvedName = (
      (dcMatchesRowSector ? dcMatch?.chain_name : undefined) ||
      histChain?.chainName ||
      histChain?.entityName ||
      r.raw_chain_name ||
      dcMatch?.chain_name ||
      resolvedCode
    ).trim();
    const resolvedDept =
      (dcMatchesRowSector ? dcMatch?.department_name : undefined) ||
      histChain?.departmentName ||
      r.raw_department ||
      (dcMatch?.department_name ?? '') ||
      'غير مصنف';
    const resolvedSupervisor =
      (dcMatchesRowSector && dcMatch?.supervisor_name && dcMatch.supervisor_name.trim()) ||
      (histChain?.supervisorName && histChain.supervisorName.trim()) ||
      (r.rep_supervisor && r.rep_supervisor.trim()) ||
      (periodRep?.supervisorName && periodRep.supervisorName.trim()) ||
      'غير محدد';

    const masterKey = dcMatchesRowSector && dcMatch ? masterKeyByDef.get(dcMatch) : undefined;
    const key = masterKey ?? buildUnifiedChainKey(rowSector, resolvedSupervisor, resolvedName, resolvedCode);

    let existing = chainMap.get(key);
    if (!existing) {
      const codeSet = new Set<string>();
      if (resolvedCode) codeSet.add(resolvedCode);
      existing = {
        chainCode: resolvedCode,
        chainName: resolvedName,
        departmentName: resolvedDept,
        sectorName: rowSector,
        supervisorName: resolvedSupervisor,
        commercialSales: 0,
        industrialSales: 0,
        sales: 0,
        netSales: 0,
        tax: 0,
        recordCount: 0,
        codeSet,
      };
      chainMap.set(key, existing);
    } else {
      if (existing.supervisorName === 'غير محدد' && resolvedSupervisor !== 'غير محدد') {
        existing.supervisorName = resolvedSupervisor;
      }
      if (resolvedCode && !existing.codeSet.has(resolvedCode)) {
        existing.codeSet.add(resolvedCode);
        existing.chainCode = Array.from(existing.codeSet).join(', ');
      }
    }

    const cls = classifyCommercialIndustrial(r.item_category);
    if (cls === 'commercial') existing.commercialSales += r.sales;
    else if (cls === 'industrial') existing.industrialSales += r.sales;

    existing.sales += r.sales;
    existing.netSales += r.net_sales;
    existing.tax += r.tax;
    existing.recordCount += r.record_count;
  }

  // If the active source (e.g. VF05N) does not contain Material item codes, derive Commercial/Industrial split per (sector, unified chain) from ZSALES
  if (!sourceHasItems && params.source === 'VF05N') {
    const zsScope = buildScopeFilter(user, { ...params, source: 'ZSALES' }, activeBatch.id, 'sr', db);
    const zsRows = db
      .prepare(
        `SELECT
          COALESCE(sr.payer_code, '') AS payer_code,
          COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), '') AS raw_chain_name,
          COALESCE(sr.resolved_sector, 'غير مرتبط بقطاع') AS sector_name,
          COALESCE(sr.billing_date, '') AS billing_date,
          COALESCE(NULLIF(TRIM(rep.supervisor_name), ''), '') AS rep_supervisor,
          COALESCE(it.category_name, '') AS item_category,
          COALESCE(SUM(sr.sales_value), 0) AS sales
         FROM sales_records sr
         LEFT JOIN sales_reps rep
           ON rep.batch_id = sr.batch_id AND rep.rep_code = sr.resolved_rep_code
         LEFT JOIN items it
           ON it.batch_id = sr.batch_id AND it.item_code = sr.item_code
         WHERE ${zsScope.sql}
         GROUP BY sr.payer_code, COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), ''), sr.resolved_sector, COALESCE(sr.billing_date, ''), COALESCE(NULLIF(TRIM(rep.supervisor_name), ''), ''), COALESCE(it.category_name, '')`
      )
      .all(...zsScope.args) as Array<{
      payer_code: string;
      raw_chain_name: string;
      sector_name: string;
      billing_date: string;
      rep_supervisor: string;
      item_category: string;
      sales: number;
    }>;

    const zsSplitMap = new Map<string, { commercial: number; industrial: number; total: number }>();
    for (const zr of zsRows) {
      const dcMatch = resolveChainDef(zr.payer_code, zr.raw_chain_name);
      const rowSector =
        zr.sector_name && zr.sector_name !== 'غير مرتبط بقطاع'
          ? canonicalizeSectorName(zr.sector_name)
          : zr.sector_name === 'غير مرتبط بقطاع'
            ? 'غير مرتبط بقطاع'
            : canonicalizeSectorName(dcMatch?.sector_name || '') || 'غير مرتبط بقطاع';
      const dcMatchesRowSector = Boolean(dcMatch && canonicalizeSectorName(dcMatch.sector_name) === rowSector);
      const bDate = (zr.billing_date || '').trim();
      const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
      const exactPeriodChain = periodIdx.resolveByPeriodOnly('chain', zr.payer_code, zr.raw_chain_name, mKey, bDate);
      const histChain =
        (exactPeriodChain && canonicalizeSectorName(exactPeriodChain.sectorName) === rowSector
          ? exactPeriodChain
          : undefined) ?? resolveHistoricalChainForSector(rowSector, zr.payer_code, zr.raw_chain_name);

      const resolvedCode =
        (dcMatchesRowSector ? dcMatch?.chain_code : undefined) ||
        histChain?.chainCode ||
        histChain?.entityCode ||
        normalizeCode(zr.payer_code) ||
        zr.payer_code;
      const resolvedName = (
        (dcMatchesRowSector ? dcMatch?.chain_name : undefined) ||
        histChain?.chainName ||
        histChain?.entityName ||
        zr.raw_chain_name ||
        dcMatch?.chain_name ||
        resolvedCode
      ).trim();
      const resolvedSupervisor =
        (dcMatchesRowSector && dcMatch?.supervisor_name && dcMatch.supervisor_name.trim()) ||
        (histChain?.supervisorName && histChain.supervisorName.trim()) ||
        (zr.rep_supervisor && zr.rep_supervisor.trim()) ||
        'غير محدد';
      const masterKey = dcMatchesRowSector && dcMatch ? masterKeyByDef.get(dcMatch) : undefined;
      const k = masterKey ?? buildUnifiedChainKey(rowSector, resolvedSupervisor, resolvedName, resolvedCode);

      const entry = zsSplitMap.get(k) ?? { commercial: 0, industrial: 0, total: 0 };
      const cls = classifyCommercialIndustrial(zr.item_category);
      if (cls === 'commercial') entry.commercial += zr.sales;
      else if (cls === 'industrial') entry.industrial += zr.sales;
      entry.total += zr.sales;
      zsSplitMap.set(k, entry);
    }

    for (const [key, chain] of chainMap.entries()) {
      if (chain.sales === 0) continue;
      const zs = zsSplitMap.get(key);
      if (zs && zs.total !== 0) {
        if (Math.abs(zs.total - chain.sales) <= 0.05) {
          chain.commercialSales = zs.commercial;
          chain.industrialSales = zs.industrial;
        } else {
          const ratio = chain.sales / zs.total;
          chain.commercialSales = zs.commercial * ratio;
          chain.industrialSales = zs.industrial * ratio;
        }
      }
    }
  }

  const sectorTotals = new Map<string, number>();
  const supervisorTotals = new Map<string, number>();
  for (const c of chainMap.values()) {
    sectorTotals.set(c.sectorName, (sectorTotals.get(c.sectorName) ?? 0) + c.sales);
    const normSup = normalizeArabic(c.supervisorName) || c.supervisorName;
    supervisorTotals.set(normSup, (supervisorTotals.get(normSup) ?? 0) + c.sales);
  }

  const result: DepartmentChainRow[] = Array.from(chainMap.values()).map((c) => {
    const secTotal = sectorTotals.get(c.sectorName) ?? 0;
    const normSup = normalizeArabic(c.supervisorName) || c.supervisorName;
    const supTotal = supervisorTotals.get(normSup) ?? 0;
    return {
      chainCode: c.chainCode,
      chainName: c.chainName,
      departmentName: c.departmentName,
      sectorName: c.sectorName,
      supervisorName: c.supervisorName,
      commercialSales: Number(c.commercialSales.toFixed(2)),
      industrialSales: Number(c.industrialSales.toFixed(2)),
      sales: Number(c.sales.toFixed(2)),
      netSales: Number(c.netSales.toFixed(2)),
      tax: Number(c.tax.toFixed(2)),
      recordCount: c.recordCount,
      shareOfSectorPct: secTotal !== 0 ? Number(((c.sales / secTotal) * 100).toFixed(2)) : 0,
      shareOfSupervisorPct: supTotal !== 0 ? Number(((c.sales / supTotal) * 100).toFixed(1)) : 0,
    };
  });

  // Sort supervisors by total sales descending ('غير محدد' last), and chains within each supervisor by sales descending
  result.sort((a, b) => {
    if (a.supervisorName !== b.supervisorName) {
      if (a.supervisorName === 'غير محدد') return 1;
      if (b.supervisorName === 'غير محدد') return -1;
      const supDiff = (supervisorTotals.get(b.supervisorName) ?? 0) - (supervisorTotals.get(a.supervisorName) ?? 0);
      if (supDiff !== 0) return supDiff;
      return a.supervisorName.localeCompare(b.supervisorName, 'ar');
    }
    const salesDiff = b.sales - a.sales;
    if (salesDiff !== 0) return salesDiff;
    return a.chainName.localeCompare(b.chainName, 'ar');
  });

  return result;
}

export function getBranchesAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): {
  branches: BranchMetricRow[];
  unlinkedRecords: UnlinkedRecordRow[];
  totalUnlinkedSales: number;
  totalUnlinkedNetSales: number;
  totalUnlinkedCount: number;
  diagnostics: BranchRepDiagnostics;
} {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return {
      branches: [],
      unlinkedRecords: [],
      totalUnlinkedSales: 0,
      totalUnlinkedNetSales: 0,
      totalUnlinkedCount: 0,
      diagnostics: {
        totalTargetedAssignedBranches: 0,
        previousInflatedCountInBranchesView: 0,
        differenceCount: 0,
        consolidatedDuplicateNameCount: 0,
        consolidatedDuplicateNames: [],
        repDiscrepancies: [],
      },
    };
  }

  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  // Get branch master & targets defined in `تعريف الفروع و الاهداف`
  const definedBranches = db
    .prepare(
      `SELECT
        branch_code,
        branch_name,
        sector_name,
        branch_target,
        COALESCE(chain_code, '') AS chain_code,
        COALESCE(chain_name, '') AS chain_name,
        COALESCE(rep_code, '') AS rep_code,
        COALESCE(rep_name, '') AS rep_name,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(period_key, '') AS period_key
       FROM branches
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    branch_code: string;
    branch_name: string;
    sector_name: string;
    branch_target: number;
    chain_code: string;
    chain_name: string;
    rep_code: string;
    rep_name: string;
    supervisor_name: string;
    period_key: string;
  }>;

  // Load `departments_chains` lookup maps
  const chainDefs = db
    .prepare(
      `SELECT chain_code, chain_name, sector_name, COALESCE(supervisor_name, '') AS supervisor_name
       FROM departments_chains
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    chain_code: string;
    chain_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;

  type BranchChainDef = (typeof chainDefs)[number] & { normName: string; canonicalSector: string };
  const chainByExactCode = new Map<string, BranchChainDef>();
  const chainByTrimmedCode = new Map<string, BranchChainDef>();
  const chainByNormName = new Map<string, BranchChainDef>();
  const chainsBySector = new Map<string, BranchChainDef[]>();
  const allNormalizedChains: BranchChainDef[] = [];

  for (const dc of chainDefs) {
    const normName = normalizeArabic(dc.chain_name);
    const canonicalSector = canonicalizeSectorName(dc.sector_name);
    const enriched: BranchChainDef = { ...dc, normName, canonicalSector };
    allNormalizedChains.push(enriched);

    const exact = normalizeCode(dc.chain_code);
    if (exact) {
      if (!chainByExactCode.has(exact)) chainByExactCode.set(exact, enriched);
      const trimmed = stripLeadingZeros(exact);
      if (trimmed && !chainByTrimmedCode.has(trimmed)) chainByTrimmedCode.set(trimmed, enriched);
    }
    if (normName && !chainByNormName.has(normName)) {
      chainByNormName.set(normName, enriched);
    }
    const secList = chainsBySector.get(canonicalSector) ?? [];
    secList.push(enriched);
    chainsBySector.set(canonicalSector, secList);
  }
  for (const list of chainsBySector.values()) {
    list.sort((a, b) => b.normName.length - a.normName.length);
  }
  allNormalizedChains.sort((a, b) => b.normName.length - a.normName.length);

  // Load `sales_reps` lookup maps
  const repRows = db
    .prepare(`SELECT rep_code, rep_name, COALESCE(supervisor_name, '') AS supervisor_name FROM sales_reps WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{ rep_code: string; rep_name: string; supervisor_name: string }>;
  const repByExactCode = new Map<string, (typeof repRows)[number]>();
  const repByTrimmedCode = new Map<string, (typeof repRows)[number]>();
  for (const r of repRows) {
    const exact = normalizeCode(r.rep_code);
    if (exact) {
      if (!repByExactCode.has(exact)) repByExactCode.set(exact, r);
      const trimmed = stripLeadingZeros(exact);
      if (trimmed && !repByTrimmedCode.has(trimmed)) repByTrimmedCode.set(trimmed, r);
    }
  }
  const resolveRepDef = (rawRepCode: string) => {
    const exact = normalizeCode(rawRepCode);
    if (!exact) return undefined;
    return repByExactCode.get(exact) ?? repByTrimmedCode.get(stripLeadingZeros(exact));
  };
  const pickDisplayRepCode = (rawCode: string, defCode?: string): string => {
    const normRaw = normalizeCode(rawCode);
    const normDef = normalizeCode(defCode || '');
    if (!normRaw) return normDef;
    if (!normDef) return normRaw;
    if (canonicalCompareCode(normRaw) === canonicalCompareCode(normDef)) {
      if (/^0+/.test(normRaw) && normRaw.length > normDef.length) return normRaw;
      return normDef;
    }
    return normDef;
  };

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  const branchDistinctSectors = new Map<string, Set<string>>();
  const chainDistinctSectors = new Map<string, Set<string>>();
  const histBranchBySecExact = new Map<string, EntityPeriodHistoryEntry>();
  const histBranchBySecTrimmed = new Map<string, EntityPeriodHistoryEntry>();
  for (const h of periodIdx.entries) {
    const sec = canonicalizeSectorName(h.sectorName);
    if (!sec) continue;
    const canonCode = canonicalCompareCode(h.entityCode);
    if (h.entityType === 'branch') {
      if (canonCode) {
        const s = branchDistinctSectors.get(canonCode) ?? new Set<string>();
        s.add(sec);
        branchDistinctSectors.set(canonCode, s);
      }
      const exact = normalizeCode(h.entityCode);
      const trimmed = stripLeadingZeros(exact);
      if (exact) histBranchBySecExact.set(`${sec}::${exact}`, h);
      if (trimmed) histBranchBySecTrimmed.set(`${sec}::${trimmed}`, h);
    } else if (h.entityType === 'chain' && canonCode) {
      const s = chainDistinctSectors.get(canonCode) ?? new Set<string>();
      s.add(sec);
      chainDistinctSectors.set(canonCode, s);
    }
  }

  const defBranchByExact = new Map<string, (typeof definedBranches)[number]>();
  const defBranchByTrimmed = new Map<string, (typeof definedBranches)[number]>();
  const defBranchBySecExact = new Map<string, (typeof definedBranches)[number]>();
  const defBranchBySecTrimmed = new Map<string, (typeof definedBranches)[number]>();
  const scopeEndMonthForLookup =
    params.endDate && /^\d{4}-\d{2}/.test(params.endDate.trim()) ? params.endDate.trim().slice(0, 7) : '';
  const sortedDefinedBranchesForLookup = [...definedBranches].sort((a, b) => {
    const pA = String(a.period_key || '').trim();
    const pB = String(b.period_key || '').trim();
    const aInScope = !scopeEndMonthForLookup || !pA || pA <= scopeEndMonthForLookup;
    const bInScope = !scopeEndMonthForLookup || !pB || pB <= scopeEndMonthForLookup;
    if (aInScope !== bInScope) return aInScope ? -1 : 1;
    return pB.localeCompare(pA);
  });
  for (const b of sortedDefinedBranchesForLookup) {
    const exact = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    if (!exact) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    const canon = canonicalCompareCode(exact);
    if (canon && sec) {
      const s = branchDistinctSectors.get(canon) ?? new Set<string>();
      s.add(sec);
      branchDistinctSectors.set(canon, s);
    }
    if (!defBranchByExact.has(exact)) defBranchByExact.set(exact, b);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !defBranchByTrimmed.has(trimmed)) defBranchByTrimmed.set(trimmed, b);
    if (sec) {
      if (!defBranchBySecExact.has(`${sec}::${exact}`)) defBranchBySecExact.set(`${sec}::${exact}`, b);
      if (trimmed && !defBranchBySecTrimmed.has(`${sec}::${trimmed}`)) {
        defBranchBySecTrimmed.set(`${sec}::${trimmed}`, b);
      }
    }
  }
  const resolveDefBranch = (code: string, sectorHint?: string) => {
    const exact = normalizeCode(code) || String(code ?? '').trim();
    if (!exact) return undefined;
    const trimmed = stripLeadingZeros(exact);
    const sec = sectorHint ? canonicalizeSectorName(sectorHint) : '';
    if (sec) {
      const secMatch = defBranchBySecExact.get(`${sec}::${exact}`) ?? (trimmed ? defBranchBySecTrimmed.get(`${sec}::${trimmed}`) : undefined);
      if (secMatch) return secMatch;
    }
    return defBranchByExact.get(exact) ?? defBranchByTrimmed.get(trimmed);
  };

  // Query sales grouped by (branch, billing_date, resolved_sector, rep) joining on resolved_branch_code within date/source scope
  const branchScopeConditions: string[] = [`sr.batch_id = ?`, `sr.source_type = ?`, `sr.resolved_branch_code IS NOT NULL`];
  const branchScopeArgs: unknown[] = [activeBatch.id, params.source];
  if (params.startDate) {
    branchScopeConditions.push(`sr.billing_date >= ?`);
    branchScopeArgs.push(params.startDate);
  }
  if (params.endDate) {
    branchScopeConditions.push(`sr.billing_date <= ?`);
    branchScopeArgs.push(params.endDate);
  }

  const salesRows = db
    .prepare(
      `SELECT
        sr.resolved_branch_code AS branch_code,
        COALESCE(sr.billing_date, '') AS billing_date,
        COALESCE(sr.resolved_sector, '') AS resolved_sector,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), '') AS rep_code,
        COALESCE(MAX(NULLIF(sr.resolved_rep_name, '')), '') AS rep_name,
        COALESCE(MAX(NULLIF(sr.payer_code, '')), '') AS payer_code,
        COALESCE(MAX(NULLIF(sr.resolved_chain_name, '')), '') AS resolved_chain_name,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.net_sales_value), 0) AS net_sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax,
        COUNT(*) AS record_count,
        SUM(CASE WHEN sr.is_return = 1 THEN 1 ELSE 0 END) AS return_count
       FROM sales_records sr
       WHERE ${branchScopeConditions.join(' AND ')}
       GROUP BY sr.resolved_branch_code, COALESCE(sr.billing_date, ''), COALESCE(sr.resolved_sector, ''), COALESCE(NULLIF(sr.resolved_rep_code, ''), '')`
    )
    .all(...branchScopeArgs) as Array<{
    branch_code: string;
    billing_date: string;
    resolved_sector: string;
    rep_code: string;
    rep_name: string;
    payer_code: string;
    resolved_chain_name: string;
    sales: number;
    net_sales: number;
    tax: number;
    record_count: number;
    return_count: number;
  }>;

  interface BranchAggBucket {
    sectorName: string;
    sales: number;
    netSales: number;
    tax: number;
    recordCount: number;
    returnCount: number;
    payerCode: string;
    chainName: string;
    periodMeta?: EntityPeriodHistoryEntry;
    reps: Map<string, BranchRepBreakdown>;
  }
  const branchSalesByCodeAndSector = new Map<string, Map<string, BranchAggBucket>>();
  const branchSalesTrimmedByCodeAndSector = new Map<string, Map<string, BranchAggBucket>>();

  for (const row of salesRows) {
    const normBranchCode = normalizeCode(row.branch_code) || row.branch_code;
    const trimmedBranchCode = stripLeadingZeros(normBranchCode);
    const canonBCode = canonicalCompareCode(normBranchCode);
    const defB = resolveDefBranch(normBranchCode, row.resolved_sector);

    const bDate = (row.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const periodBranch = periodIdx.resolveByPeriodOnly('branch', normBranchCode, defB?.branch_name, mKey, bDate, row.resolved_sector);
    const chainLookupCode = row.payer_code || defB?.chain_code || '';
    const chainLookupName = row.resolved_chain_name || defB?.chain_name || '';
    const periodChain = periodIdx.resolveByPeriodOnly('chain', chainLookupCode, chainLookupName, mKey, bDate);

    const branchIsMultiSector = (branchDistinctSectors.get(canonBCode)?.size ?? 0) > 1;
    const chainCanon = canonicalCompareCode(chainLookupCode);
    const chainIsMultiSector = Boolean(chainCanon && (chainDistinctSectors.get(chainCanon)?.size ?? 0) > 1);

    let rowSector = '';
    if (periodBranch?.isExplicitHistory && periodBranch.sectorName) {
      rowSector = canonicalizeSectorName(periodBranch.sectorName);
    } else if (chainIsMultiSector && (periodChain?.sectorName || row.resolved_sector)) {
      rowSector = canonicalizeSectorName(periodChain?.sectorName || row.resolved_sector);
    } else if (branchIsMultiSector && row.resolved_sector) {
      rowSector = canonicalizeSectorName(row.resolved_sector);
    } else if (defB?.sector_name) {
      rowSector = canonicalizeSectorName(defB.sector_name);
    } else {
      rowSector = canonicalizeSectorName(row.resolved_sector || 'التوريد المباشر');
    }
    if (!rowSector) rowSector = 'التوريد المباشر';

    let secMap = branchSalesByCodeAndSector.get(normBranchCode);
    if (!secMap) {
      secMap = new Map();
      branchSalesByCodeAndSector.set(normBranchCode, secMap);
    }
    if (trimmedBranchCode && !branchSalesTrimmedByCodeAndSector.has(trimmedBranchCode)) {
      branchSalesTrimmedByCodeAndSector.set(trimmedBranchCode, secMap);
    }

    let bucket = secMap.get(rowSector);
    if (!bucket) {
      bucket = {
        sectorName: rowSector,
        sales: 0,
        netSales: 0,
        tax: 0,
        recordCount: 0,
        returnCount: 0,
        payerCode: periodBranch?.chainCode || periodChain?.chainCode || row.payer_code,
        chainName: periodBranch?.chainName || periodChain?.chainName || row.resolved_chain_name,
        periodMeta: periodBranch,
        reps: new Map(),
      };
      secMap.set(rowSector, bucket);
    }
    bucket.sales += row.sales;
    bucket.netSales += row.net_sales;
    bucket.tax += row.tax;
    bucket.recordCount += row.record_count;
    bucket.returnCount += row.return_count;
    if (!bucket.payerCode && row.payer_code) bucket.payerCode = row.payer_code;
    if (!bucket.chainName && row.resolved_chain_name) bucket.chainName = row.resolved_chain_name;
    if (!bucket.periodMeta && periodBranch) bucket.periodMeta = periodBranch;

    const cleanRepCode = normalizeCode(row.rep_code);
    if (cleanRepCode) {
      const repKey = canonicalCompareCode(cleanRepCode);
      const repDef = resolveRepDef(cleanRepCode);
      const displayRepCode = pickDisplayRepCode(cleanRepCode, repDef?.rep_code);
      const repDisplay = (repDef?.rep_name || row.rep_name || displayRepCode).trim();
      const existingRep = bucket.reps.get(repKey) ?? {
        repCode: displayRepCode,
        repName: repDisplay,
        sales: 0,
        netSales: 0,
        tax: 0,
        recordCount: 0,
      };
      if (/^0+/.test(displayRepCode) && displayRepCode.length > existingRep.repCode.length) {
        existingRep.repCode = displayRepCode;
      }
      if ((!existingRep.repName || existingRep.repName === existingRep.repCode) && repDisplay) {
        existingRep.repName = repDisplay;
      }
      existingRep.sales += row.sales;
      existingRep.netSales += row.net_sales;
      existingRep.tax += row.tax;
      existingRep.recordCount += row.record_count;
      bucket.reps.set(repKey, existingRep);
    }
  }

  // Batch-wide fallback payer lookup per branch (for legacy batches where branches.chain_code is empty or date filter/ZSALES hides VF05N rows)
  const batchBranchChainFallback = new Map<string, { payerCode: string; chainName: string }>();
  if (definedBranches.some((b) => !b.chain_code)) {
    const fbRows = db
      .prepare(
        `SELECT
          resolved_branch_code AS branch_code,
          MAX(NULLIF(payer_code, '')) AS payer_code,
          MAX(NULLIF(resolved_chain_name, '')) AS chain_name
         FROM sales_records
         WHERE batch_id = ? AND source_type = 'VF05N' AND resolved_branch_code IS NOT NULL
         GROUP BY resolved_branch_code`
      )
      .all(activeBatch.id) as Array<{ branch_code: string; payer_code: string | null; chain_name: string | null }>;
    for (const r of fbRows) {
      if (r.payer_code || r.chain_name) {
        batchBranchChainFallback.set(r.branch_code, {
          payerCode: r.payer_code ?? '',
          chainName: r.chain_name ?? '',
        });
      }
    }
  }

  const resolveChainForBranch = (
    branchCode: string,
    branchName: string,
    sector: string,
    storedChainCode: string,
    storedChainName: string,
    salesPayerCode?: string,
    salesChainName?: string
  ): BranchChainDef | undefined => {
    const lookupByCode = (code: string) => {
      const exact = normalizeCode(code);
      if (!exact) return undefined;
      return chainByExactCode.get(exact) ?? chainByTrimmedCode.get(stripLeadingZeros(exact));
    };

    if (storedChainCode) {
      const m = lookupByCode(storedChainCode);
      if (m) return m;
    }
    if (storedChainName) {
      const m = chainByNormName.get(normalizeArabic(storedChainName));
      if (m) return m;
    }
    if (salesPayerCode) {
      const m = lookupByCode(salesPayerCode);
      if (m) return m;
    }
    if (salesChainName) {
      const m = chainByNormName.get(normalizeArabic(salesChainName));
      if (m) return m;
    }
    const selfMatch = lookupByCode(branchCode);
    if (selfMatch) return selfMatch;

    // Prefix/alias fallback on normalized branch name for legacy batches without chain_code
    const normBranch = normalizeArabic(branchName);
    if (!normBranch) return undefined;

    const candidates = chainsBySector.get(sector) ?? allNormalizedChains;
    for (const c of candidates) {
      if (c.normName && (normBranch === c.normName || normBranch.startsWith(`${c.normName} `))) {
        return c;
      }
    }
    // Common Arabic spelling variations between SAP branch names & chain sheet (e.g. سبنيس vs سبينس, سعودى vs سعودى ماركت)
    const firstWord = normBranch.split(' ')[0];
    if (firstWord && firstWord.length >= 4) {
      for (const c of candidates) {
        if (c.normName && (c.normName === firstWord || c.normName.startsWith(`${firstWord} `))) {
          return c;
        }
      }
      if (firstWord === 'سبنيس' || firstWord === 'سبينيس' || firstWord === 'سبينس') {
        const sp = candidates.find((c) => c.normName === 'سبينس' || c.normName === 'سبينيس' || c.normName === 'سبنيس');
        if (sp) return sp;
      }
    }
    return undefined;
  };

  interface ConsolidatedBranchBucket {
    codeSet: Set<string>;
    branchName: string;
    sectorName: string;
    supervisorName: string;
    chainCode: string;
    chainName: string;
    assignedRepCode: string;
    assignedRepName: string;
    repMap: Map<string, BranchRepBreakdown>;
    target: number;
    sales: number;
    netSales: number;
    tax: number;
    recordCount: number;
    returnCount: number;
  }

  const scopeEndMonth =
    params.endDate && /^\d{4}-\d{2}/.test(params.endDate.trim()) ? params.endDate.trim().slice(0, 7) : '';
  const branchSectorMaxPeriod = new Map<string, string>();
  const branchGlobalMaxPeriod = new Map<string, string>();
  const recordBranchPeriodRank = (canonB: string, sec: string, pKey: string) => {
    if (!canonB || !sec || !/^\d{4}-\d{2}$/.test(pKey)) return;
    if (scopeEndMonth && pKey > scopeEndMonth) return;
    const prevSec = branchSectorMaxPeriod.get(`${canonB}::${sec}`) || '';
    if (pKey > prevSec) branchSectorMaxPeriod.set(`${canonB}::${sec}`, pKey);
    const prevGlob = branchGlobalMaxPeriod.get(canonB) || '';
    if (pKey > prevGlob) branchGlobalMaxPeriod.set(canonB, pKey);
  };
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'branch') continue;
    const canonB = canonicalCompareCode(h.entityCode);
    const sec = canonicalizeSectorName(h.sectorName);
    const pKey = String(h.periodKey || (h.effectiveFrom ? h.effectiveFrom.slice(0, 7) : '')).trim();
    recordBranchPeriodRank(canonB, sec, pKey);
  }
  for (const b of definedBranches) {
    const canonB = canonicalCompareCode(b.branch_code);
    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const pKey = String(b.period_key || '').trim();
    recordBranchPeriodRank(canonB, sec, pKey);
  }

  // Keep one representative row per (branch_code, sector_name), selecting the latest in-scope period_key when multiple periods exist
  const pickedBranchByCodeSector = new Map<string, (typeof definedBranches)[number]>();
  for (const b of definedBranches) {
    const normBranchCode = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    const canonB = canonicalCompareCode(normBranchCode);
    if (!normBranchCode || !canonB) continue;
    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const key = `${canonB}::${sec}`;
    const existing = pickedBranchByCodeSector.get(key);
    if (!existing) {
      pickedBranchByCodeSector.set(key, b);
    } else {
      const pCur = String(b.period_key || '').trim();
      const pOld = String(existing.period_key || '').trim();
      const curInScope = !scopeEndMonth || !pCur || pCur <= scopeEndMonth;
      const oldInScope = !scopeEndMonth || !pOld || pOld <= scopeEndMonth;
      if ((curInScope && !oldInScope) || (curInScope === oldInScope && pCur >= pOld)) {
        pickedBranchByCodeSector.set(key, b);
      }
    }
  }
  const effectiveDefinedBranches = Array.from(pickedBranchByCodeSector.values());
  const definedSectorsByBranch = new Map<string, Set<string>>();
  for (const b of effectiveDefinedBranches) {
    const canonB = canonicalCompareCode(b.branch_code);
    const sec = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    if (!canonB || !sec) continue;
    const set = definedSectorsByBranch.get(canonB) ?? new Set<string>();
    set.add(sec);
    definedSectorsByBranch.set(canonB, set);
  }

  const emittedSalesOnlyBranches = new Set<string>();
  const consolidatedMap = new Map<string, ConsolidatedBranchBucket>();
  const branchSectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const branchSelectedSet = new Set(branchSectorFilter.sectors);

  for (const b of effectiveDefinedBranches) {
    // Preserve leading zeros in branch_code and emit each (branch_code, sector_name) pair without dropping multi-sector branches
    const normBranchCode = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    const canonBCode = canonicalCompareCode(normBranchCode);
    if (!normBranchCode || !canonBCode) continue;

    const currentSector = canonicalizeSectorName(b.sector_name || 'التوريد المباشر');
    const salesSecMap =
      branchSalesByCodeAndSector.get(normBranchCode) ??
      branchSalesTrimmedByCodeAndSector.get(stripLeadingZeros(normBranchCode));

    const sectorsToEmit = new Set<string>([currentSector]);
    if (salesSecMap && !emittedSalesOnlyBranches.has(canonBCode)) {
      emittedSalesOnlyBranches.add(canonBCode);
      const defSecs = definedSectorsByBranch.get(canonBCode);
      for (const sec of salesSecMap.keys()) {
        if (!defSecs || !defSecs.has(sec)) {
          sectorsToEmit.add(sec);
        }
      }
    }

    for (const sector of sectorsToEmit) {
      if (user.role !== 'admin' && !scope.authorizedSectors.includes(sector)) continue;
      if (branchSectorFilter.mode === 'UNLINKED') continue;
      if (branchSectorFilter.mode === 'MULTI' && !branchSelectedSet.has(sector)) continue;

      const s = salesSecMap?.get(sector);
      const isCurrentSector = sector === currentSector;
      const batchFb = batchBranchChainFallback.get(b.branch_code);
      const sales = s?.sales ?? 0;
      const netSales = s?.netSales ?? 0;
      const tax = s?.tax ?? 0;
      const rawTarget = Number(b.branch_target);
      const secMaxPeriod = branchSectorMaxPeriod.get(`${canonBCode}::${sector}`) || '';
      const globMaxPeriod = branchGlobalMaxPeriod.get(canonBCode) || '';
      const isSupersededSector = Boolean(secMaxPeriod && globMaxPeriod && secMaxPeriod < globMaxPeriod);
      // Zero target for historical sectors superseded by a later-period transfer so incremental transfers never double-count targets
      const target =
        isCurrentSector && !isSupersededSector && Number.isFinite(rawTarget) && rawTarget > 0 ? rawTarget : 0;

      const histMeta =
        s?.periodMeta ??
        histBranchBySecExact.get(`${sector}::${normBranchCode}`) ??
        histBranchBySecTrimmed.get(`${sector}::${stripLeadingZeros(normBranchCode)}`);

      const effChainCodeInput = isCurrentSector
        ? b.chain_code
        : histMeta?.chainCode || s?.payerCode || b.chain_code;
      const effChainNameInput = isCurrentSector
        ? b.chain_name
        : histMeta?.chainName || s?.chainName || b.chain_name;

      const hasStoredChain = Boolean(effChainCodeInput.trim() || effChainNameInput.trim());
      const chainDef = resolveChainForBranch(
        b.branch_code,
        b.branch_name,
        sector,
        effChainCodeInput,
        effChainNameInput,
        hasStoredChain ? undefined : s?.payerCode || batchFb?.payerCode,
        hasStoredChain ? undefined : s?.chainName || batchFb?.chainName
      );

      const rawAssignedRepCode = normalizeCode(
        isCurrentSector ? b.rep_code : histMeta?.repCode || b.rep_code
      );
      const assignedRepDef = rawAssignedRepCode ? resolveRepDef(rawAssignedRepCode) : undefined;
      const assignedRepCode = pickDisplayRepCode(rawAssignedRepCode, assignedRepDef?.rep_code);
      const assignedRepName = (
        (isCurrentSector ? b.rep_name : histMeta?.repName || b.rep_name) ||
        assignedRepDef?.rep_name ||
        assignedRepCode ||
        ''
      ).trim();

      // Always prefer `كود الادارة` / `اسم الادارة` recorded per branch in `تعريف الفروع و الاهداف` (or period history if transferred)
      const chainCode =
        normalizeCode(effChainCodeInput) || chainDef?.chain_code || s?.payerCode || batchFb?.payerCode || '';
      const chainName =
        (effChainNameInput.trim() || chainDef?.chain_name || s?.chainName || batchFb?.chainName || '').trim() || 'غير محدد';
      // Supervisor comes strictly from `اسم المشرف` on that branch row (or historical branch record in that sector)
      const rawSup = isCurrentSector ? b.supervisor_name : histMeta?.supervisorName || b.supervisor_name;
      const supervisorName = rawSup.trim() || 'غير محدد';

      const cleanBranchName = (b.branch_name || '').trim() || normBranchCode;
      const normBranchName = normalizeArabic(cleanBranchName);
      const normSup = normalizeArabic(supervisorName);
      const assignedRepKey = canonicalCompareCode(assignedRepCode);
      // Consolidate distinct codes sharing the same normalized branch name under the same (sector, supervisor, assignedRep)
      const unifiedKey = normBranchName
        ? `${sector}::${normSup}::${assignedRepKey}::${normBranchName}`
        : `code::${sector}::${normBranchCode}`;

      let bucket = consolidatedMap.get(unifiedKey);
      if (!bucket) {
        bucket = {
          codeSet: new Set([normBranchCode]),
          branchName: cleanBranchName,
          sectorName: sector,
          supervisorName,
          chainCode,
          chainName,
          assignedRepCode,
          assignedRepName,
          repMap: new Map(),
          target: 0,
          sales: 0,
          netSales: 0,
          tax: 0,
          recordCount: 0,
          returnCount: 0,
        };
        consolidatedMap.set(unifiedKey, bucket);
      } else {
        bucket.codeSet.add(normBranchCode);
        if (bucket.chainName === 'غير محدد' && chainName !== 'غير محدد') {
          bucket.chainName = chainName;
          bucket.chainCode = chainCode;
        }
        if (!bucket.assignedRepName && assignedRepName) {
          bucket.assignedRepName = assignedRepName;
        }
      }

      bucket.target += target;
      bucket.sales += sales;
      bucket.netSales += netSales;
      bucket.tax += tax;
      bucket.recordCount += s?.recordCount ?? 0;
      bucket.returnCount += s?.returnCount ?? 0;

      if (s) {
        for (const rb of s.reps.values()) {
          const rbKey = canonicalCompareCode(rb.repCode);
          const preferredCode =
            rbKey === assignedRepKey && /^0+/.test(assignedRepCode) && assignedRepCode.length > rb.repCode.length
              ? assignedRepCode
              : rb.repCode;
          const existingRb = bucket.repMap.get(rbKey);
          if (!existingRb) {
            bucket.repMap.set(rbKey, { ...rb, repCode: preferredCode });
          } else {
            if (/^0+/.test(preferredCode) && preferredCode.length > existingRb.repCode.length) {
              existingRb.repCode = preferredCode;
            }
            existingRb.sales += rb.sales;
            existingRb.netSales += rb.netSales;
            existingRb.tax += rb.tax;
            existingRb.recordCount += rb.recordCount;
          }
        }
      }
    }
  }

  const branches: BranchMetricRow[] = [];
  const consolidatedDuplicateNames: BranchRepDiagnostics['consolidatedDuplicateNames'] = [];

  for (const bucket of consolidatedMap.values()) {
    const sales = Number(bucket.sales.toFixed(2));
    const netSales = Number(bucket.netSales.toFixed(2));
    const tax = Number(bucket.tax.toFixed(2));
    const target = Number(bucket.target.toFixed(2));
    const codes = Array.from(bucket.codeSet);

    if (codes.length > 1) {
      consolidatedDuplicateNames.push({
        branchName: bucket.branchName,
        sectorName: bucket.sectorName,
        supervisorName: bucket.supervisorName,
        repCode: bucket.assignedRepCode,
        branchCodes: codes,
        combinedSales: sales,
        combinedTarget: target,
      });
    }

    const repBreakdowns: BranchRepBreakdown[] = Array.from(bucket.repMap.values())
      .map((rb) => ({
        repCode: rb.repCode,
        repName: rb.repName,
        sales: Number(rb.sales.toFixed(2)),
        netSales: Number(rb.netSales.toFixed(2)),
        tax: Number(rb.tax.toFixed(2)),
        recordCount: rb.recordCount,
      }))
      .sort((a, bRep) => bRep.sales - a.sales);

    branches.push({
      branchCode: codes.join(', '),
      branchName: bucket.branchName,
      sectorName: bucket.sectorName,
      supervisorName: bucket.supervisorName,
      chainCode: bucket.chainCode,
      chainName: bucket.chainName,
      assignedRepCode: bucket.assignedRepCode,
      assignedRepName: bucket.assignedRepName,
      repBreakdowns,
      target,
      sales,
      netSales,
      tax,
      variance: Number((sales - target).toFixed(2)),
      achievementPct: target > 0 ? calculateAchievementPct(sales, target, tax) : null,
      recordCount: bucket.recordCount,
      returnCount: bucket.returnCount,
    });
  }

  branches.sort((a, b) => {
    const chainCmp = a.chainName.localeCompare(b.chainName, 'ar');
    if (chainCmp !== 0) return chainCmp;
    return a.branchName.localeCompare(b.branchName, 'ar');
  });

  // Diagnostics comparing strict assigned branches (target > 0) vs cross-rep invoice matches
  const repDiagMap = new Map<
    string,
    {
      repCode: string;
      repName: string;
      expectedAssignedTargetedCount: number;
      extraCrossRepBranches: BranchRepDiagnostics['repDiscrepancies'][number]['extraCrossRepBranches'];
    }
  >();

  for (const br of branches) {
    if (br.target <= 0) continue;
    const assignedKey = canonicalCompareCode(br.assignedRepCode);
    if (assignedKey) {
      const entry = repDiagMap.get(assignedKey) ?? {
        repCode: normalizeCode(br.assignedRepCode) || assignedKey,
        repName: br.assignedRepName || assignedKey,
        expectedAssignedTargetedCount: 0,
        extraCrossRepBranches: [],
      };
      entry.expectedAssignedTargetedCount += 1;
      repDiagMap.set(assignedKey, entry);
    }

    for (const rb of br.repBreakdowns) {
      const rbKey = canonicalCompareCode(rb.repCode);
      if (!rbKey || rbKey === assignedKey) continue;
      if (!assignedKey) continue;
      const entry = repDiagMap.get(rbKey) ?? {
        repCode: normalizeCode(rb.repCode) || rbKey,
        repName: rb.repName || rbKey,
        expectedAssignedTargetedCount: 0,
        extraCrossRepBranches: [],
      };
      entry.extraCrossRepBranches.push({
        branchCode: br.branchCode,
        branchName: br.branchName,
        target: br.target,
        assignedRepCode: normalizeCode(br.assignedRepCode) || assignedKey,
        assignedRepName: br.assignedRepName || assignedKey,
        supervisorName: br.supervisorName,
      });
      repDiagMap.set(rbKey, entry);
    }
  }

  let totalTargetedAssignedBranches = 0;
  let previousInflatedCountInBranchesView = 0;
  const repDiscrepancies: BranchRepDiagnostics['repDiscrepancies'] = [];

  for (const entry of repDiagMap.values()) {
    if (entry.expectedAssignedTargetedCount === 0 && entry.extraCrossRepBranches.length === 0) continue;
    const prevCount = entry.expectedAssignedTargetedCount + entry.extraCrossRepBranches.length;
    if (entry.expectedAssignedTargetedCount > 0) {
      totalTargetedAssignedBranches += entry.expectedAssignedTargetedCount;
      previousInflatedCountInBranchesView += prevCount;
    }
    if (entry.extraCrossRepBranches.length > 0) {
      repDiscrepancies.push({
        repCode: entry.repCode,
        repName: entry.repName,
        expectedAssignedTargetedCount: entry.expectedAssignedTargetedCount,
        previousBranchesViewCount: prevCount,
        extraCount: entry.extraCrossRepBranches.length,
        extraCrossRepBranches: entry.extraCrossRepBranches,
      });
    }
  }

  const diagnostics: BranchRepDiagnostics = {
    totalTargetedAssignedBranches,
    previousInflatedCountInBranchesView,
    differenceCount: previousInflatedCountInBranchesView - totalTargetedAssignedBranches,
    consolidatedDuplicateNameCount: consolidatedDuplicateNames.length,
    consolidatedDuplicateNames,
    repDiscrepancies,
  };

  const unlinkedRows = db
    .prepare(
      `SELECT
        sr.id, sr.doc_number, sr.billing_date, sr.payer_code, sr.payer_name,
        sr.sold_to_code, sr.sold_to_name, sr.resolved_sector,
        COALESCE(sr.rep_code, '') AS raw_rep_code,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '') AS rep_code,
        COALESCE(NULLIF(sr.resolved_rep_name, ''), '') AS rep_name,
        sr.sales_value, sr.net_sales_value, sr.tax_value, sr.item_code, sr.item_name
       FROM sales_records sr
       WHERE ${scope.sql} AND sr.resolved_branch_code IS NULL
       ORDER BY sr.sales_value DESC`
    )
    .all(...scope.args) as Array<{
    id: number;
    doc_number: string;
    billing_date: string;
    payer_code: string;
    payer_name: string;
    sold_to_code: string;
    sold_to_name: string;
    resolved_sector: string | null;
    raw_rep_code: string;
    rep_code: string;
    rep_name: string;
    sales_value: number;
    net_sales_value: number;
    tax_value: number;
    item_code: string;
    item_name: string;
  }>;

  let totalUnlinkedSales = 0;
  let totalUnlinkedNetSales = 0;
  const unlinkedRecords: UnlinkedRecordRow[] = unlinkedRows.map((r) => {
    totalUnlinkedSales += r.sales_value;
    totalUnlinkedNetSales += r.net_sales_value ?? 0;
    const rawRepCode = normalizeCode(r.raw_rep_code || r.rep_code);
    const resolvedCode = normalizeCode(r.rep_code);
    const repDef = (resolvedCode ? resolveRepDef(resolvedCode) : undefined) ?? (rawRepCode ? resolveRepDef(rawRepCode) : undefined);
    const displayRepCode = pickDisplayRepCode(rawRepCode, repDef?.rep_code || resolvedCode);
    const displayRepName = (r.rep_name || repDef?.rep_name || '').trim();
    return {
      id: r.id,
      docNumber: r.doc_number,
      billingDate: r.billing_date,
      payerCode: r.payer_code,
      payerName: r.payer_name,
      soldToCode: r.sold_to_code,
      soldToName: r.sold_to_name,
      resolvedSector: r.resolved_sector,
      repCode: displayRepCode,
      repName: displayRepName,
      salesValue: Number(r.sales_value.toFixed(2)),
      netSalesValue: Number((r.net_sales_value ?? 0).toFixed(2)),
      taxValue: Number(r.tax_value.toFixed(2)),
      itemCode: r.item_code,
      itemName: r.item_name,
    };
  });

  return {
    branches,
    unlinkedRecords,
    totalUnlinkedSales: Number(totalUnlinkedSales.toFixed(2)),
    totalUnlinkedNetSales: Number(totalUnlinkedNetSales.toFixed(2)),
    totalUnlinkedCount: unlinkedRecords.length,
    diagnostics,
  };
}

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

export function getItemsAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): ItemMetricRow[] {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) return [];
  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  const itemDefs = db
    .prepare(`SELECT item_code, item_name, category_name, brand_name FROM items WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{
    item_code: string;
    item_name: string;
    category_name: string;
    brand_name: string;
  }>;
  const itemDefMap = new Map(itemDefs.map((it) => [it.item_code, it]));

  const rows = db
    .prepare(
      `SELECT
        COALESCE(NULLIF(sr.item_code, ''), 'UNLINKED') AS item_code,
        MAX(sr.resolved_item_name) AS resolved_item_name,
        MAX(sr.item_name) AS raw_item_name,
        COALESCE(SUM(sr.quantity), 0) AS quantity,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax,
        COUNT(*) AS record_count,
        SUM(CASE WHEN sr.is_return = 1 THEN 1 ELSE 0 END) AS return_count,
        COALESCE(SUM(CASE WHEN sr.is_return = 1 THEN sr.sales_value ELSE 0 END), 0) AS return_value
       FROM sales_records sr
       WHERE ${scope.sql}
       GROUP BY COALESCE(NULLIF(sr.item_code, ''), 'UNLINKED')
       ORDER BY sales DESC`
    )
    .all(...scope.args) as Array<{
    item_code: string;
    resolved_item_name: string | null;
    raw_item_name: string | null;
    quantity: number;
    sales: number;
    tax: number;
    record_count: number;
    return_count: number;
    return_value: number;
  }>;

  return rows.map((r) => {
    const def = itemDefMap.get(r.item_code);
    return {
      itemCode: r.item_code === 'UNLINKED' ? 'غير محدد' : r.item_code,
      itemName:
        r.item_code === 'UNLINKED'
          ? 'سجلات بدون كود صنف'
          : def?.item_name || r.resolved_item_name || r.raw_item_name || r.item_code,
      categoryName: def?.category_name || '-',
      brandName: def?.brand_name || '-',
      quantity: Number(r.quantity.toFixed(2)),
      sales: Number(r.sales.toFixed(2)),
      tax: Number(r.tax.toFixed(2)),
      recordCount: r.record_count,
      returnCount: r.return_count,
      returnValue: Number(r.return_value.toFixed(2)),
    };
  });
}

function isSalesRepJobTitle(jobTitle: string): boolean {
  const norm = normalizeArabic(jobTitle);
  return norm.includes('مندوب');
}

function isSupervisorJobTitle(jobTitle: string): boolean {
  const norm = normalizeArabic(jobTitle);
  return norm.includes('مشرف');
}

function isDepartmentManagerJobTitle(jobTitle: string): boolean {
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

function loadScopedItemCategoryTargetResolver(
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

export function getTimelineSeries(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): TimelinePoint[] {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) return [];
  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  const rows = db
    .prepare(
      `SELECT
        CASE WHEN sr.billing_date = '' OR sr.billing_date IS NULL THEN 'غير مؤرخ' ELSE sr.billing_date END AS b_date,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax,
        COALESCE(SUM(CASE WHEN sr.sales_value >= 0 THEN sr.sales_value ELSE 0 END), 0) AS gross_sales,
        COALESCE(SUM(CASE WHEN sr.sales_value < 0 THEN sr.sales_value ELSE 0 END), 0) AS returns_value,
        COUNT(*) AS record_count
       FROM sales_records sr
       WHERE ${scope.sql}
       GROUP BY b_date
       ORDER BY b_date ASC`
    )
    .all(...scope.args) as Array<{
    b_date: string;
    sales: number;
    tax: number;
    gross_sales: number;
    returns_value: number;
    record_count: number;
  }>;

  let cumulative = 0;
  return rows.map((r) => {
    cumulative += r.sales;
    return {
      date: r.b_date,
      sales: Number(r.sales.toFixed(2)),
      tax: Number(r.tax.toFixed(2)),
      grossSales: Number(r.gross_sales.toFixed(2)),
      returnsValue: Number(r.returns_value.toFixed(2)),
      recordCount: r.record_count,
      cumulativeSales: Number(cumulative.toFixed(2)),
    };
  });
}

export interface TransactionsQueryParams extends AnalyticsFilterParams {
  search?: string;
  linkStatus?: 'all' | 'linked' | 'unlinked_branch' | 'unlinked_sector' | 'returns';
  page?: number;
  pageSize?: number;
  exportAll?: boolean;
}

export function getSalesTransactions(
  db: Database.Database,
  user: UserProfile,
  params: TransactionsQueryParams
): { rows: SalesTransactionRow[]; totalCount: number; page: number; pageSize: number } {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return { rows: [], totalCount: 0, page: 1, pageSize: 50 };
  }

  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);
  const extraConds: string[] = [scope.sql];
  const extraArgs: unknown[] = [...scope.args];

  if (params.linkStatus === 'linked') {
    extraConds.push('sr.resolved_sector IS NOT NULL AND sr.resolved_branch_code IS NOT NULL');
  } else if (params.linkStatus === 'unlinked_branch') {
    extraConds.push('sr.resolved_branch_code IS NULL');
  } else if (params.linkStatus === 'unlinked_sector') {
    extraConds.push('sr.resolved_sector IS NULL');
  } else if (params.linkStatus === 'returns') {
    extraConds.push('sr.is_return = 1');
  }

  if (params.search && params.search.trim()) {
    const q = `%${params.search.trim()}%`;
    extraConds.push(
      `(sr.doc_number LIKE ? OR sr.payer_code LIKE ? OR sr.payer_name LIKE ? OR sr.sold_to_code LIKE ? OR sr.sold_to_name LIKE ? OR sr.item_code LIKE ? OR sr.item_name LIKE ? OR sr.resolved_branch_name LIKE ? OR sr.resolved_chain_name LIKE ?)`
    );
    for (let i = 0; i < 9; i++) extraArgs.push(q);
  }

  const whereClause = extraConds.join(' AND ');
  const countRow = db
    .prepare(`SELECT COUNT(*) AS total FROM sales_records sr WHERE ${whereClause}`)
    .get(...extraArgs) as { total: number };

  const exportAll = Boolean(params.exportAll);
  const pageSize = exportAll
    ? Math.max(countRow.total, 1)
    : Math.min(Math.max(params.pageSize ?? 50, 10), 200);
  const page = exportAll ? 1 : Math.max(params.page ?? 1, 1);
  const offset = (page - 1) * pageSize;

  const baseSelect = `SELECT
        sr.id, sr.source_type, sr.doc_number, sr.billing_date,
        sr.payer_code, sr.payer_name, sr.sold_to_code, sr.sold_to_name,
        sr.item_code, COALESCE(sr.resolved_item_name, sr.item_name) AS item_name,
        COALESCE(sr.resolved_rep_code, sr.rep_code) AS rep_code,
        COALESCE(sr.resolved_rep_name, '') AS rep_name,
        sr.quantity, sr.sales_value, sr.net_sales_value, sr.tax_value,
        sr.resolved_sector, sr.resolved_department, sr.resolved_chain_name,
        sr.resolved_branch_code, sr.resolved_branch_name, sr.is_return
       FROM sales_records sr
       WHERE ${whereClause}
       ORDER BY sr.billing_date DESC, sr.id DESC`;

  const dbRows = (exportAll
    ? db.prepare(baseSelect).all(...extraArgs)
    : db.prepare(`${baseSelect}\n       LIMIT ? OFFSET ?`).all(...extraArgs, pageSize, offset)) as Array<{
    id: number;
    source_type: SalesSource;
    doc_number: string;
    billing_date: string;
    payer_code: string;
    payer_name: string;
    sold_to_code: string;
    sold_to_name: string;
    item_code: string;
    item_name: string;
    rep_code: string;
    rep_name: string;
    quantity: number;
    sales_value: number;
    net_sales_value: number;
    tax_value: number;
    resolved_sector: string | null;
    resolved_department: string | null;
    resolved_chain_name: string | null;
    resolved_branch_code: string | null;
    resolved_branch_name: string | null;
    is_return: number;
  }>;

  return {
    rows: dbRows.map((r) => ({
      id: r.id,
      sourceType: r.source_type,
      docNumber: r.doc_number,
      billingDate: r.billing_date,
      payerCode: r.payer_code,
      payerName: r.payer_name,
      soldToCode: r.sold_to_code,
      soldToName: r.sold_to_name,
      itemCode: r.item_code,
      itemName: r.item_name,
      repCode: r.rep_code,
      repName: r.rep_name,
      quantity: r.quantity,
      salesValue: Number(r.sales_value.toFixed(2)),
      netSalesValue: Number((r.net_sales_value ?? 0).toFixed(2)),
      taxValue: Number(r.tax_value.toFixed(2)),
      resolvedSector: r.resolved_sector,
      resolvedDepartment: r.resolved_department,
      resolvedChainName: r.resolved_chain_name,
      resolvedBranchCode: r.resolved_branch_code,
      resolvedBranchName: r.resolved_branch_name,
      isReturn: r.is_return === 1,
    })),
    totalCount: countRow.total,
    page,
    pageSize,
  };
}

export function getReturnsBonusAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): ReturnsBonusAnalyticsResponse {
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return {
      hasData: false,
      source: params.source,
      rows: [],
      scopeBuckets: [],
    };
  }

  const scope = buildScopeFilter(user, params, activeBatch.id, 'sr', db);

  const branchRows = db
    .prepare(
      `SELECT
        branch_code,
        branch_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(chain_code, '') AS chain_code,
        COALESCE(chain_name, '') AS chain_name,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(rep_code, '') AS rep_code,
        COALESCE(rep_name, '') AS rep_name
       FROM branches
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    branch_code: string;
    branch_name: string;
    sector_name: string;
    chain_code: string;
    chain_name: string;
    supervisor_name: string;
    rep_code: string;
    rep_name: string;
  }>;

  const branchByExact = new Map<string, (typeof branchRows)[number]>();
  const branchByTrimmed = new Map<string, (typeof branchRows)[number]>();
  const branchBySecExact = new Map<string, (typeof branchRows)[number]>();
  const branchBySecTrimmed = new Map<string, (typeof branchRows)[number]>();
  for (const b of branchRows) {
    const exact = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    if (!exact) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    if (!branchByExact.has(exact)) branchByExact.set(exact, b);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !branchByTrimmed.has(trimmed)) branchByTrimmed.set(trimmed, b);
    if (sec) {
      if (!branchBySecExact.has(`${sec}::${exact}`)) branchBySecExact.set(`${sec}::${exact}`, b);
      if (trimmed && !branchBySecTrimmed.has(`${sec}::${trimmed}`)) {
        branchBySecTrimmed.set(`${sec}::${trimmed}`, b);
      }
    }
  }
  const resolveBranch = (code: string, sectorHint?: string) => {
    const exact = normalizeCode(code) || String(code || '').trim();
    if (!exact) return undefined;
    const trimmed = stripLeadingZeros(exact);
    const sec = sectorHint ? canonicalizeSectorName(sectorHint) : '';
    if (sec) {
      const m = branchBySecExact.get(`${sec}::${exact}`) ?? (trimmed ? branchBySecTrimmed.get(`${sec}::${trimmed}`) : undefined);
      if (m) return m;
    }
    return branchByExact.get(exact) ?? branchByTrimmed.get(trimmed);
  };

  const chainRows = db
    .prepare(
      `SELECT
        chain_code,
        chain_name,
        COALESCE(department_name, '') AS department_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(supervisor_name, '') AS supervisor_name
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
  for (const c of chainRows) {
    const exact = normalizeCode(c.chain_code);
    if (exact) {
      if (!chainByExact.has(exact)) chainByExact.set(exact, c);
      const trimmed = stripLeadingZeros(exact);
      if (trimmed && !chainByTrimmed.has(trimmed)) chainByTrimmed.set(trimmed, c);
    }
    const normName = normalizeArabic(c.chain_name);
    if (normName && !chainByNormName.has(normName)) chainByNormName.set(normName, c);
  }

  const repRows = db
    .prepare(
      `SELECT
        rep_code,
        rep_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(supervisor_name, '') AS supervisor_name
       FROM sales_reps
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;

  const repByExact = new Map<string, (typeof repRows)[number]>();
  const repByTrimmed = new Map<string, (typeof repRows)[number]>();
  for (const r of repRows) {
    const exact = normalizeCode(r.rep_code);
    if (!exact) continue;
    if (!repByExact.has(exact)) repByExact.set(exact, r);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !repByTrimmed.has(trimmed)) repByTrimmed.set(trimmed, r);
  }
  const resolveRep = (code: string) => {
    const exact = normalizeCode(code);
    if (!exact) return undefined;
    return repByExact.get(exact) ?? repByTrimmed.get(stripLeadingZeros(exact));
  };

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
    if (!exact) continue;
    if (!itemByExact.has(exact)) itemByExact.set(exact, it);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !itemByTrimmed.has(trimmed)) itemByTrimmed.set(trimmed, it);
  }
  const resolveItem = (code: string) => {
    const exact = normalizeCode(code);
    if (!exact) return undefined;
    return itemByExact.get(exact) ?? itemByTrimmed.get(stripLeadingZeros(exact));
  };

  const resolveCategoryLabel = (item: (typeof itemRows)[number] | undefined, sectorName: string): string => {
    if (!item) return 'غير مصنف';
    const canonSec = canonicalizeSectorName(sectorName);
    if (canonSec === 'الجيش') {
      return (item.army_category || item.chains_category || item.category_name || 'غير مصنف').trim();
    }
    if (canonSec === 'التوب ريتيل') {
      return (item.top_retail_category || item.chains_category || item.category_name || 'غير مصنف').trim();
    }
    return (item.chains_category || item.category_name || item.army_category || item.top_retail_category || 'غير مصنف').trim();
  };

  const salesRecords = db
    .prepare(
      `SELECT
        sr.id,
        sr.source_type,
        sr.doc_number,
        sr.billing_date,
        sr.payer_code,
        sr.payer_name,
        sr.sold_to_code,
        sr.sold_to_name,
        sr.item_code,
        COALESCE(sr.resolved_item_name, sr.item_name) AS item_name,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '') AS rep_code,
        COALESCE(sr.resolved_rep_name, '') AS rep_name,
        sr.quantity,
        sr.sales_value,
        COALESCE(sr.net_sales_value, 0) AS net_sales_value,
        sr.tax_value,
        COALESCE(sr.resolved_sector, '') AS resolved_sector,
        COALESCE(sr.resolved_department, '') AS resolved_department,
        COALESCE(sr.resolved_chain_name, '') AS resolved_chain_name,
        COALESCE(sr.resolved_branch_code, '') AS resolved_branch_code,
        COALESCE(sr.resolved_branch_name, '') AS resolved_branch_name,
        sr.is_return
       FROM sales_records sr
       WHERE ${scope.sql}
       ORDER BY sr.billing_date DESC, sr.id DESC`
    )
    .all(...scope.args) as Array<{
    id: number;
    source_type: SalesSource;
    doc_number: string;
    billing_date: string;
    payer_code: string;
    payer_name: string;
    sold_to_code: string;
    sold_to_name: string;
    item_code: string;
    item_name: string;
    rep_code: string;
    rep_name: string;
    quantity: number;
    sales_value: number;
    net_sales_value: number;
    tax_value: number;
    resolved_sector: string;
    resolved_department: string;
    resolved_chain_name: string;
    resolved_branch_code: string;
    resolved_branch_name: string;
    is_return: number;
  }>;

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  const itemUnitStats = new Map<string, { sumSales: number; sumQty: number }>();
  const scopeBucketMap = new Map<string, ReturnsBonusScopeBucket>();

  interface PendingRow {
    row: ReturnsBonusRecordRow;
    itemNormKey: string;
  }
  const pendingRows: PendingRow[] = [];

  for (const sr of salesRecords) {
    const branchKey = sr.resolved_branch_code || sr.sold_to_code;
    const bDate = (sr.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const sectorHint = sr.resolved_sector ? canonicalizeSectorName(sr.resolved_sector) : '';

    const rawPeriodBranch = periodIdx.resolveByPeriodOnly(
      'branch',
      branchKey,
      sr.resolved_branch_name || sr.sold_to_name,
      mKey,
      bDate
    );
    const effPeriodBranch =
      rawPeriodBranch && (!sectorHint || !rawPeriodBranch.sectorName || canonicalizeSectorName(rawPeriodBranch.sectorName) === sectorHint)
        ? rawPeriodBranch
        : undefined;

    const rawPeriodChain = periodIdx.resolveByPeriodOnly(
      'chain',
      sr.payer_code || effPeriodBranch?.chainCode,
      sr.resolved_chain_name || sr.payer_name || effPeriodBranch?.chainName,
      mKey,
      bDate
    );
    const effPeriodChain =
      rawPeriodChain && (!sectorHint || !rawPeriodChain.sectorName || canonicalizeSectorName(rawPeriodChain.sectorName) === sectorHint)
        ? rawPeriodChain
        : undefined;

    const rawPeriodRep = sr.rep_code
      ? periodIdx.resolveByPeriodOnly('rep', sr.rep_code, sr.rep_name, mKey, bDate)
      : undefined;
    const effPeriodRep =
      rawPeriodRep && (!sectorHint || !rawPeriodRep.sectorName || canonicalizeSectorName(rawPeriodRep.sectorName) === sectorHint)
        ? rawPeriodRep
        : undefined;

    const branchDef = resolveBranch(branchKey, sectorHint);
    const payerKey = normalizeCode(sr.payer_code);
    const chainDef =
      (payerKey ? chainByExact.get(payerKey) ?? chainByTrimmed.get(stripLeadingZeros(payerKey)) : undefined) ??
      (sr.resolved_chain_name ? chainByNormName.get(normalizeArabic(sr.resolved_chain_name)) : undefined) ??
      (branchDef?.chain_code
        ? chainByExact.get(normalizeCode(branchDef.chain_code)) ??
          chainByTrimmed.get(stripLeadingZeros(normalizeCode(branchDef.chain_code)))
        : undefined);
    const repDef = sr.rep_code ? resolveRep(sr.rep_code) : undefined;
    const itemDef = sr.item_code ? resolveItem(sr.item_code) : undefined;

    const sectorName =
      canonicalizeSectorName(sr.resolved_sector || effPeriodBranch?.sectorName || branchDef?.sector_name || '') ||
      'غير مرتبط بقطاع';
    const chainName =
      (
        sr.resolved_chain_name ||
        effPeriodBranch?.chainName ||
        effPeriodChain?.chainName ||
        branchDef?.chain_name ||
        chainDef?.chain_name ||
        ''
      ).trim() || 'غير محدد';
    const chainCode =
      normalizeCode(
        effPeriodBranch?.chainCode ||
          effPeriodChain?.chainCode ||
          branchDef?.chain_code ||
          chainDef?.chain_code ||
          sr.payer_code ||
          ''
      ) || '';
    const departmentName =
      (sr.resolved_department || effPeriodChain?.departmentName || chainDef?.department_name || '').trim() ||
      'غير محدد';

    const matchSec = (rawS?: string) => !sectorHint || !rawS || canonicalizeSectorName(rawS) === sectorHint;
    const supervisorName =
      (effPeriodBranch?.supervisorName && effPeriodBranch.supervisorName.trim() !== 'غير محدد'
        ? effPeriodBranch.supervisorName
        : '') ||
      (effPeriodChain?.supervisorName && effPeriodChain.supervisorName.trim() !== 'غير محدد'
        ? effPeriodChain.supervisorName
        : '') ||
      (effPeriodRep?.supervisorName && effPeriodRep.supervisorName.trim() !== 'غير محدد'
        ? effPeriodRep.supervisorName
        : '') ||
      (branchDef && matchSec(branchDef.sector_name) && branchDef.supervisor_name.trim() !== 'غير محدد'
        ? branchDef.supervisor_name
        : '') ||
      (chainDef && matchSec(chainDef.sector_name) && chainDef.supervisor_name.trim() !== 'غير محدد'
        ? chainDef.supervisor_name
        : '') ||
      (repDef && matchSec(repDef.sector_name) && repDef.supervisor_name.trim() !== 'غير محدد'
        ? repDef.supervisor_name
        : '') ||
      (branchDef?.supervisor_name && branchDef.supervisor_name.trim() !== 'غير محدد' ? branchDef.supervisor_name : '') ||
      (chainDef?.supervisor_name && chainDef.supervisor_name.trim() !== 'غير محدد' ? chainDef.supervisor_name : '') ||
      (repDef?.supervisor_name && repDef.supervisor_name.trim() !== 'غير محدد' ? repDef.supervisor_name : '') ||
      'غير محدد';
    const branchCode = normalizeCode(sr.resolved_branch_code || branchDef?.branch_code || sr.sold_to_code) || '-';
    const branchName =
      (sr.resolved_branch_name || effPeriodBranch?.entityName || branchDef?.branch_name || sr.sold_to_name || '').trim() ||
      'غير مرتبط بفرع';

    // Preserve leading zeros for display while normalizing formatted numbers/whitespace
    const rawRepCode = normalizeCode(
      effPeriodRep?.repCode || repDef?.rep_code || sr.rep_code || effPeriodBranch?.repCode || branchDef?.rep_code || ''
    );
    const repCode = rawRepCode || '-';
    const repName =
      (
        sr.rep_name ||
        effPeriodRep?.repName ||
        effPeriodBranch?.repName ||
        repDef?.rep_name ||
        branchDef?.rep_name ||
        ''
      ).trim() || (repCode !== '-' ? repCode : 'غير محدد');

    const itemCode = normalizeCode(sr.item_code) || '-';
    const itemName = (sr.item_name || itemDef?.item_name || '').trim() || itemCode || 'غير محدد';
    const categoryName = resolveCategoryLabel(itemDef, sectorName);

    const qty = Number.isFinite(Number(sr.quantity)) ? Number(sr.quantity) : 0;
    const sales = Number.isFinite(Number(sr.sales_value)) ? Number(sr.sales_value) : 0;
    const netSales = Number.isFinite(Number(sr.net_sales_value)) ? Number(sr.net_sales_value) : 0;
    const tax = Number.isFinite(Number(sr.tax_value)) ? Number(sr.tax_value) : 0;

    // Accumulate item average selling price from positive paid records
    const itemNormKey = stripLeadingZeros(normalizeCode(sr.item_code)) || normalizeArabic(itemName);
    if (sales > 0.005 && qty > 0 && itemNormKey) {
      const prev = itemUnitStats.get(itemNormKey) ?? { sumSales: 0, sumQty: 0 };
      prev.sumSales += sales;
      prev.sumQty += qty;
      itemUnitStats.set(itemNormKey, prev);
    }

    // Scope bucket aggregation for exact KPI denominators under cascading filters
    const bKey = `${sectorName}::${normalizeArabic(supervisorName)}::${normalizeArabic(chainName)}::${canonicalCompareCode(repCode) || '-'}`;
    let bucket = scopeBucketMap.get(bKey);
    if (!bucket) {
      bucket = {
        sectorName,
        supervisorName,
        chainName,
        repCode,
        grossPositiveSales: 0,
        grossPositiveNetSales: 0,
        grossPositiveQty: 0,
        allSalesTotal: 0,
        allNetSalesTotal: 0,
        allQtyTotal: 0,
      };
      scopeBucketMap.set(bKey, bucket);
    }
    if (sales > 0) bucket.grossPositiveSales += sales;
    if (netSales > 0) bucket.grossPositiveNetSales += netSales;
    if (qty > 0 && sales > 0.005) bucket.grossPositiveQty += qty;
    bucket.allSalesTotal += sales;
    bucket.allNetSalesTotal += netSales;
    bucket.allQtyTotal += qty;

    const isReturnFlag = sr.is_return === 1;
    const isNegativeQty = qty < -0.0001;
    const isNegativeValue = sales < -0.005 || netSales < -0.005;
    const isZeroSales = qty > 0.0001 && Math.abs(sales) <= 0.005;
    const isZeroNetSales = qty > 0.0001 && Math.abs(netSales) <= 0.005;

    if (isReturnFlag || isNegativeQty || isNegativeValue || isZeroSales || isZeroNetSales) {
      pendingRows.push({
        itemNormKey,
        row: {
          id: sr.id,
          billingDate: sr.billing_date || 'غير مؤرخ',
          docNumber: sr.doc_number || '-',
          sourceType: sr.source_type,
          sectorName,
          departmentName,
          chainCode,
          chainName,
          supervisorName,
          branchCode,
          branchName,
          repCode,
          repName,
          itemCode,
          itemName,
          categoryName,
          quantity: Number(qty.toFixed(3)),
          salesValue: Number(sales.toFixed(2)),
          netSalesValue: Number(netSales.toFixed(2)),
          taxValue: Number(tax.toFixed(2)),
          isReturnFlag,
          isNegativeQty,
          isNegativeValue,
          isZeroSales,
          isZeroNetSales,
          estimatedUnitPrice: 0,
        },
      });
    }
  }

  const rows: ReturnsBonusRecordRow[] = pendingRows.map(({ row, itemNormKey }) => {
    const unitStat = itemNormKey ? itemUnitStats.get(itemNormKey) : undefined;
    const estPrice =
      unitStat && unitStat.sumQty > 0 ? Number((unitStat.sumSales / unitStat.sumQty).toFixed(2)) : 0;
    return {
      ...row,
      estimatedUnitPrice: estPrice,
    };
  });

  const scopeBuckets: ReturnsBonusScopeBucket[] = Array.from(scopeBucketMap.values()).map((b) => ({
    ...b,
    grossPositiveSales: Number(b.grossPositiveSales.toFixed(2)),
    grossPositiveNetSales: Number(b.grossPositiveNetSales.toFixed(2)),
    grossPositiveQty: Number(b.grossPositiveQty.toFixed(3)),
    allSalesTotal: Number(b.allSalesTotal.toFixed(2)),
    allNetSalesTotal: Number(b.allNetSalesTotal.toFixed(2)),
    allQtyTotal: Number(b.allQtyTotal.toFixed(3)),
  }));

  return {
    hasData: salesRecords.length > 0,
    source: params.source,
    rows,
    scopeBuckets,
  };
}

export function getSavedCommissionRules(db: Database.Database): CommissionRulesConfig {
  try {
    const row = db
      .prepare(`SELECT setting_value, updated_at FROM app_settings WHERE setting_key = 'commission_rules' LIMIT 1`)
      .get() as { setting_value?: string; updated_at?: string } | undefined;
    if (!row?.setting_value) {
      return createDefaultCommissionRules();
    }
    const parsed = JSON.parse(row.setting_value);
    const sanitized = sanitizeCommissionRules(parsed);
    if (!sanitized.updatedAt && row.updated_at) {
      sanitized.updatedAt = row.updated_at;
    }
    return sanitized;
  } catch {
    return createDefaultCommissionRules();
  }
}

export function saveCommissionRules(
  db: Database.Database,
  rules: unknown,
  user?: UserProfile
): CommissionRulesConfig {
  if (user && user.role !== 'admin' && user.role !== 'sector_manager') {
    throw new AuthorizationError('صلاحية حفظ قواعد العمولات متاحة للأدمن ومدير القطاع أو الإدارة فقط');
  }
  const now = new Date().toISOString();
  const sanitized = sanitizeCommissionRules(rules);
  sanitized.updatedAt = now;
  const serialized = JSON.stringify(sanitized);

  db.prepare(
    `INSERT INTO app_settings (setting_key, setting_value, updated_at)
     VALUES ('commission_rules', ?, ?)
     ON CONFLICT(setting_key) DO UPDATE SET
       setting_value = excluded.setting_value,
       updated_at = excluded.updated_at`
  ).run(serialized, now);

  return sanitized;
}

export function getCommissionsAnalytics(
  db: Database.Database,
  user: UserProfile,
  params: AnalyticsFilterParams
): CommissionsAnalyticsResponse {
  const rules = getSavedCommissionRules(db);
  const repTargetMode = getSavedRepTargetMode(db);
  const activeBatch = getActiveBatch(db);
  if (!activeBatch) {
    return {
      hasData: false,
      source: params.source,
      participants: [],
      rules,
      repTargetMode,
    };
  }

  const authorizedSectors = resolveAuthorizedSectors(user, db, activeBatch.id);
  const authSet = new Set(authorizedSectors);
  const commSectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const commSelectedSet = new Set(commSectorFilter.sectors);

  if (commSectorFilter.mode === 'UNLINKED') {
    return {
      hasData: true,
      source: params.source,
      participants: [],
      rules,
      repTargetMode,
    };
  }

  const participants: CommissionParticipantRow[] = [];

  // Load master tables for enrichment & Supervisor/Manager aggregation
  const branchRows = db
    .prepare(
      `SELECT
        branch_code,
        COALESCE(branch_name, '') AS branch_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(branch_target, 0) AS branch_target,
        COALESCE(chain_code, '') AS chain_code,
        COALESCE(chain_name, '') AS chain_name,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(rep_code, '') AS rep_code,
        COALESCE(rep_name, '') AS rep_name,
        COALESCE(period_key, '') AS period_key
       FROM branches
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    branch_code: string;
    branch_name: string;
    sector_name: string;
    branch_target: number;
    chain_code: string;
    chain_name: string;
    supervisor_name: string;
    rep_code: string;
    rep_name: string;
    period_key: string;
  }>;

  const chainRows = db
    .prepare(
      `SELECT
        chain_code,
        chain_name,
        COALESCE(department_name, '') AS department_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(supervisor_name, '') AS supervisor_name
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

  const repDefRows = db
    .prepare(
      `SELECT
        rep_code,
        rep_name,
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(monthly_target, 0) AS monthly_target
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

  const periodIdx = loadEntityPeriodIndex(db, activeBatch.id);
  const commScopeEndMonth = extractValidMonthKey(params.endDate);
  const commBranchSectorMaxPeriod = new Map<string, string>();
  const commBranchGlobalMaxPeriod = new Map<string, string>();
  const recordCommBranchPeriod = (canonB: string, sec: string, pKey: string) => {
    if (!canonB || !sec || !/^\d{4}-\d{2}$/.test(pKey)) return;
    if (commScopeEndMonth && pKey > commScopeEndMonth) return;
    const prevSec = commBranchSectorMaxPeriod.get(`${canonB}::${sec}`) || '';
    if (pKey > prevSec) commBranchSectorMaxPeriod.set(`${canonB}::${sec}`, pKey);
    const prevGlob = commBranchGlobalMaxPeriod.get(canonB) || '';
    if (pKey > prevGlob) commBranchGlobalMaxPeriod.set(canonB, pKey);
  };
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'branch') continue;
    const canonB = canonicalCompareCode(h.entityCode);
    const sec = canonicalizeSectorName(h.sectorName);
    const pKey = String(h.periodKey || (h.effectiveFrom ? h.effectiveFrom.slice(0, 7) : '')).trim();
    recordCommBranchPeriod(canonB, sec, pKey);
  }
  for (const b of branchRows) {
    const canonB = canonicalCompareCode(b.branch_code);
    const sec = canonicalizeSectorName(b.sector_name);
    const pKey = String(b.period_key || '').trim();
    recordCommBranchPeriod(canonB, sec, pKey);
  }

  // Deduplicate branchRows by (branch_code, sector_name) picking the latest in-scope period_key row
  // and zeroing superseded historical targets (matching getBranchesAnalytics & getRepsAnalytics)
  const pickedCommBranchRowsMap = new Map<string, (typeof branchRows)[number] & { effectiveTarget: number }>();
  for (const b of branchRows) {
    const normB = normalizeCode(b.branch_code) || String(b.branch_code ?? '').trim();
    const canonB = canonicalCompareCode(normB);
    if (!normB || !canonB) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    const key = `${canonB}::${sec}`;
    const existing = pickedCommBranchRowsMap.get(key);
    let chosen = b;
    if (existing) {
      const pCur = String(b.period_key || '').trim();
      const pOld = String(existing.period_key || '').trim();
      const curInScope = !commScopeEndMonth || !pCur || pCur <= commScopeEndMonth;
      const oldInScope = !commScopeEndMonth || !pOld || pOld <= commScopeEndMonth;
      if (!((curInScope && !oldInScope) || (curInScope === oldInScope && pCur >= pOld))) {
        chosen = existing;
      }
    }
    const secMaxPeriod = commBranchSectorMaxPeriod.get(`${canonB}::${sec}`) || '';
    const globMaxPeriod = commBranchGlobalMaxPeriod.get(canonB) || '';
    const isSupersededSector = Boolean(secMaxPeriod && globMaxPeriod && secMaxPeriod < globMaxPeriod);
    const rawT = Number(chosen.branch_target);
    const effectiveTarget = !isSupersededSector && Number.isFinite(rawT) && rawT > 0 ? rawT : 0;
    pickedCommBranchRowsMap.set(key, { ...chosen, effectiveTarget });
  }
  const dedupedBranchRows = Array.from(pickedCommBranchRowsMap.values());

  const branchByExact = new Map<string, (typeof branchRows)[number]>();
  const branchByTrimmed = new Map<string, (typeof branchRows)[number]>();
  const branchBySecExact = new Map<string, (typeof branchRows)[number]>();
  const branchBySecTrimmed = new Map<string, (typeof branchRows)[number]>();
  const repChainsMap = new Map<string, Set<string>>();
  const sectorChainsMap = new Map<string, Set<string>>();

  const sortedDedupedBranchRows = [...dedupedBranchRows].sort((a, b) =>
    String(b.period_key || '').trim().localeCompare(String(a.period_key || '').trim())
  );
  for (const b of sortedDedupedBranchRows) {
    const exactB = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    const sec = canonicalizeSectorName(b.sector_name);
    if (exactB) {
      if (!branchByExact.has(exactB)) branchByExact.set(exactB, b);
      const trimB = stripLeadingZeros(exactB);
      if (trimB && !branchByTrimmed.has(trimB)) branchByTrimmed.set(trimB, b);
      if (sec) {
        if (!branchBySecExact.has(`${sec}::${exactB}`)) branchBySecExact.set(`${sec}::${exactB}`, b);
        if (trimB && !branchBySecTrimmed.has(`${sec}::${trimB}`)) {
          branchBySecTrimmed.set(`${sec}::${trimB}`, b);
        }
      }
    }
    const ch = b.chain_name.trim();
    if (sec && ch && ch !== 'غير محدد') {
      const sSet = sectorChainsMap.get(sec) ?? new Set<string>();
      sSet.add(ch);
      sectorChainsMap.set(sec, sSet);
    }
    const rk = canonicalCompareCode(b.rep_code);
    if (rk && ch && ch !== 'غير محدد') {
      const repChainKey = sec ? `${sec}::${rk}` : rk;
      const rSet = repChainsMap.get(repChainKey) ?? new Set<string>();
      rSet.add(ch);
      repChainsMap.set(repChainKey, rSet);
    }
  }

  const chainByExact = new Map<string, (typeof chainRows)[number]>();
  const chainByTrimmed = new Map<string, (typeof chainRows)[number]>();
  const chainByNormName = new Map<string, (typeof chainRows)[number]>();
  for (const c of chainRows) {
    const exactC = normalizeCode(c.chain_code);
    if (exactC) {
      if (!chainByExact.has(exactC)) chainByExact.set(exactC, c);
      const trimC = stripLeadingZeros(exactC);
      if (trimC && !chainByTrimmed.has(trimC)) chainByTrimmed.set(trimC, c);
    }
    const normN = normalizeArabic(c.chain_name);
    if (normN && !chainByNormName.has(normN)) chainByNormName.set(normN, c);
    const sec = canonicalizeSectorName(c.sector_name);
    const ch = c.chain_name.trim();
    if (sec && ch && ch !== 'غير محدد') {
      const sSet = sectorChainsMap.get(sec) ?? new Set<string>();
      sSet.add(ch);
      sectorChainsMap.set(sec, sSet);
    }
  }

  const repDefByExact = new Map<string, (typeof repDefRows)[number]>();
  const repDefByTrimmed = new Map<string, (typeof repDefRows)[number]>();
  for (const r of repDefRows) {
    const exactR = normalizeCode(r.rep_code);
    if (!exactR) continue;
    if (!repDefByExact.has(exactR)) repDefByExact.set(exactR, r);
    const trimR = stripLeadingZeros(exactR);
    if (trimR && !repDefByTrimmed.has(trimR)) repDefByTrimmed.set(trimR, r);
  }

  // Build period-aware branch index keyed by (branch_code + sector_name + period_key)
  // sorted descending by period_key so latest in-scope definition wins
  const branchPeriodsBySecCanon = new Map<string, Array<(typeof branchRows)[number]>>();
  const branchPeriodsByCanon = new Map<string, Array<(typeof branchRows)[number]>>();
  for (const b of branchRows) {
    const canonB = canonicalCompareCode(b.branch_code);
    if (!canonB) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    if (sec) {
      const sArr = branchPeriodsBySecCanon.get(`${sec}::${canonB}`) ?? [];
      sArr.push(b);
      branchPeriodsBySecCanon.set(`${sec}::${canonB}`, sArr);
    }
    const gArr = branchPeriodsByCanon.get(canonB) ?? [];
    gArr.push(b);
    branchPeriodsByCanon.set(canonB, gArr);
  }
  const sortDescByPeriod = (arr: Array<(typeof branchRows)[number]>) => {
    arr.sort((a, b) => String(b.period_key || '').trim().localeCompare(String(a.period_key || '').trim()));
  };
  for (const arr of branchPeriodsBySecCanon.values()) sortDescByPeriod(arr);
  for (const arr of branchPeriodsByCanon.values()) sortDescByPeriod(arr);

  const pickLatestBranchRow = (
    list: Array<(typeof branchRows)[number]> | undefined,
    periodHint?: string
  ): (typeof branchRows)[number] | undefined => {
    if (!list || list.length === 0) return undefined;
    const cleanHint = periodHint && /^\d{4}-\d{2}$/.test(periodHint) ? periodHint : '';
    if (cleanHint) {
      const inScope = list.find((item) => {
        const pk = String(item.period_key || '').trim();
        return !pk || !/^\d{4}-\d{2}$/.test(pk) || pk <= cleanHint;
      });
      if (inScope) return inScope;
    }
    return list[0];
  };

  const resolveBranch = (code: string, sectorHint?: string, periodHint?: string) => {
    const exact = normalizeCode(code) || String(code || '').trim();
    if (!exact) return undefined;
    const canon = canonicalCompareCode(exact);
    const trimmed = stripLeadingZeros(exact);
    const sec = sectorHint ? canonicalizeSectorName(sectorHint) : '';
    if (sec && canon) {
      const secMatch = pickLatestBranchRow(branchPeriodsBySecCanon.get(`${sec}::${canon}`), periodHint);
      if (secMatch) return secMatch;
      const m = branchBySecExact.get(`${sec}::${exact}`) ?? (trimmed ? branchBySecTrimmed.get(`${sec}::${trimmed}`) : undefined);
      if (m) return m;
    }
    if (canon) {
      const globalMatch = pickLatestBranchRow(branchPeriodsByCanon.get(canon), periodHint);
      if (globalMatch) return globalMatch;
    }
    return branchByExact.get(exact) ?? branchByTrimmed.get(trimmed);
  };
  const resolveRep = (code: string) => {
    const exact = normalizeCode(code);
    if (!exact) return undefined;
    return repDefByExact.get(exact) ?? repDefByTrimmed.get(stripLeadingZeros(exact));
  };

  // Query all scoped sales records (across all authorized sectors in date/source scope)
  const fullAuthScope = buildScopeFilter(user, { ...params, sector: 'ALL' }, activeBatch.id, 'sr', db);
  const scopedSalesRows = db
    .prepare(
      `SELECT
        COALESCE(sr.resolved_sector, '') AS resolved_sector,
        COALESCE(sr.billing_date, '') AS billing_date,
        COALESCE(sr.resolved_branch_code, sr.sold_to_code, '') AS branch_code,
        COALESCE(sr.payer_code, '') AS payer_code,
        COALESCE(sr.resolved_chain_name, '') AS chain_name,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '') AS rep_code,
        COALESCE(SUM(sr.sales_value), 0) AS sales,
        COALESCE(SUM(sr.tax_value), 0) AS tax
       FROM sales_records sr
       WHERE ${fullAuthScope.sql}
       GROUP BY
        COALESCE(sr.resolved_sector, ''),
        COALESCE(sr.billing_date, ''),
        COALESCE(sr.resolved_branch_code, sr.sold_to_code, ''),
        COALESCE(sr.payer_code, ''),
        COALESCE(sr.resolved_chain_name, ''),
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '')`
    )
    .all(...fullAuthScope.args) as Array<{
    resolved_sector: string;
    billing_date: string;
    branch_code: string;
    payer_code: string;
    chain_name: string;
    rep_code: string;
    sales: number;
    tax: number;
  }>;

  const sectorSalesMap = new Map<string, { sales: number; tax: number }>();
  const supervisorSalesMap = new Map<string, { sales: number; tax: number }>();
  const supervisorDisplayByNormKey = new Map<string, string>();
  const supervisorHistChainsMap = new Map<string, Set<string>>();

  for (const r of scopedSalesRows) {
    const bDate = (r.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const rawPeriodBranch = r.branch_code ? periodIdx.resolveByPeriodOnly('branch', r.branch_code, '', mKey, bDate, r.resolved_sector) : undefined;
    const branchDef = resolveBranch(r.branch_code, rawPeriodBranch?.sectorName || r.resolved_sector, mKey);
    // Prioritize Branches Definition tab (`branches` / `entity_period_sectors` branch rows) as Single Source of Truth
    const sec = canonicalizeSectorName(rawPeriodBranch?.sectorName || branchDef?.sector_name || r.resolved_sector || '');
    if (!sec) continue;

    if (user.role !== 'admin' && !authSet.has(sec)) continue;
    if (commSectorFilter.mode === 'MULTI' && !commSelectedSet.has(sec)) continue;

    const effPeriodBranch =
      rawPeriodBranch && (!rawPeriodBranch.sectorName || canonicalizeSectorName(rawPeriodBranch.sectorName) === sec)
        ? rawPeriodBranch
        : undefined;
    const rawPeriodChain = periodIdx.resolveByPeriodOnly(
      'chain',
      r.payer_code || effPeriodBranch?.chainCode,
      r.chain_name || effPeriodBranch?.chainName,
      mKey,
      bDate
    );
    const effPeriodChain =
      rawPeriodChain && (!rawPeriodChain.sectorName || canonicalizeSectorName(rawPeriodChain.sectorName) === sec)
        ? rawPeriodChain
        : undefined;
    const rawPeriodRep = r.rep_code ? periodIdx.resolveByPeriodOnly('rep', r.rep_code, '', mKey, bDate) : undefined;
    const effPeriodRep =
      rawPeriodRep && (!rawPeriodRep.sectorName || canonicalizeSectorName(rawPeriodRep.sectorName) === sec)
        ? rawPeriodRep
        : undefined;

    const secBucket = sectorSalesMap.get(sec) ?? { sales: 0, tax: 0 };
    secBucket.sales += r.sales;
    secBucket.tax += r.tax;
    sectorSalesMap.set(sec, secBucket);

    const payerKey = normalizeCode(r.payer_code);
    const chainDef =
      (payerKey ? chainByExact.get(payerKey) ?? chainByTrimmed.get(stripLeadingZeros(payerKey)) : undefined) ??
      (r.chain_name ? chainByNormName.get(normalizeArabic(r.chain_name)) : undefined);
    const repDef = r.rep_code ? resolveRep(r.rep_code) : undefined;

    const chName = (r.chain_name || effPeriodBranch?.chainName || effPeriodChain?.chainName || branchDef?.chain_name || chainDef?.chain_name || '').trim();
    const rk = canonicalCompareCode(repDef?.rep_code || r.rep_code);
    if (rk && chName && chName !== 'غير محدد') {
      const repChainKey = `${sec}::${rk}`;
      const rSet = repChainsMap.get(repChainKey) ?? new Set<string>();
      rSet.add(chName);
      repChainsMap.set(repChainKey, rSet);
    }

    const matchSec = (rawS?: string) => !rawS || canonicalizeSectorName(rawS) === sec;
    const supName =
      (effPeriodBranch?.supervisorName && effPeriodBranch.supervisorName.trim() !== 'غير محدد'
        ? effPeriodBranch.supervisorName
        : '') ||
      (branchDef && matchSec(branchDef.sector_name) && branchDef.supervisor_name.trim() !== 'غير محدد'
        ? branchDef.supervisor_name
        : '') ||
      (branchDef?.supervisor_name && branchDef.supervisor_name.trim() !== 'غير محدد' ? branchDef.supervisor_name : '') ||
      (effPeriodChain?.supervisorName && effPeriodChain.supervisorName.trim() !== 'غير محدد'
        ? effPeriodChain.supervisorName
        : '') ||
      (effPeriodRep?.supervisorName && effPeriodRep.supervisorName.trim() !== 'غير محدد'
        ? effPeriodRep.supervisorName
        : '') ||
      (chainDef && matchSec(chainDef.sector_name) && chainDef.supervisor_name.trim() !== 'غير محدد'
        ? chainDef.supervisor_name
        : '') ||
      (repDef && matchSec(repDef.sector_name) && repDef.supervisor_name.trim() !== 'غير محدد'
        ? repDef.supervisor_name
        : '') ||
      (chainDef?.supervisor_name && chainDef.supervisor_name.trim() !== 'غير محدد' ? chainDef.supervisor_name : '') ||
      (repDef?.supervisor_name && repDef.supervisor_name.trim() !== 'غير محدد' ? repDef.supervisor_name : '');
    const supNorm = normalizeArabic(supName);
    if (supNorm) {
      const supKey = `${sec}::${supNorm}`;
      const sb = supervisorSalesMap.get(supKey) ?? { sales: 0, tax: 0 };
      sb.sales += r.sales;
      sb.tax += r.tax;
      supervisorSalesMap.set(supKey, sb);
      if (!supervisorDisplayByNormKey.has(supKey)) {
        supervisorDisplayByNormKey.set(supKey, supName.trim());
      }
      if (chName && chName !== 'غير محدد') {
        const chSet = supervisorHistChainsMap.get(supKey) ?? new Set<string>();
        chSet.add(chName);
        supervisorHistChainsMap.set(supKey, chSet);
      }
    }
  }

  // 1. Sales Reps (`مندوب بيع`)
  const repMetrics = getRepsAnalytics(db, user, { ...params, targetMode: repTargetMode });
  for (const rep of repMetrics) {
    if (rep.repCode === 'UNLINKED' || rep.repCode === 'غير محدد' || rep.isExternalSector) continue;
    const sec = canonicalizeSectorName(rep.sectorName || '');
    if (commSectorFilter.mode === 'MULTI' && !commSelectedSet.has(sec)) continue;
    const sales = Number(rep.sales.toFixed(2));
    const tax = Number(rep.tax.toFixed(2));
    const target = Number(rep.target.toFixed(2));
    const netAfterTaxSales = Number((sales - tax).toFixed(2));
    const achievementPct = calculateAchievementPct(sales, target, tax);
    const canonRepLookup = canonicalCompareCode(rep.repCode);
    const chainSet = (sec ? repChainsMap.get(`${sec}::${canonRepLookup}`) : undefined) ?? repChainsMap.get(canonRepLookup);
    const evaluated = evaluateCommissionForParticipant(
      {
        roleKind: 'sales_rep',
        target,
        sales,
        tax,
        netAfterTaxSales,
        achievementPct,
      },
      rules
    );
    participants.push({
      participantKey: `rep::${sec}::${rep.repCode}`,
      employeeCode: rep.repCode,
      employeeName: rep.repName,
      roleKind: 'sales_rep',
      roleLabel: COMMISSION_ROLE_LABELS.sales_rep,
      sectorName: sec || rep.sectorName || 'غير محدد',
      managedSectors: sec ? [sec] : [],
      supervisorName: rep.supervisorName || 'غير محدد',
      chainNames: chainSet ? Array.from(chainSet).sort((a, b) => a.localeCompare(b, 'ar')) : [],
      repCode: rep.repCode,
      target,
      sales,
      tax,
      netAfterTaxSales,
      achievementPct,
      ...evaluated,
    });
  }

  // Load `category_targets` & `item_category_targets` for Supervisor codes & Department Managers
  const catTargetRoster = db
    .prepare(
      `SELECT DISTINCT
        COALESCE(sector_name, '') AS sector_name,
        COALESCE(job_title, '') AS job_title,
        COALESCE(employee_code, '') AS employee_code,
        COALESCE(employee_name, '') AS employee_name,
        COALESCE(category_name, '') AS category_name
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

  const resolveSavedCatTarget = loadScopedItemCategoryTargetResolver(db, activeBatch.id, params);

  // 2. Supervisors (`مشرف`)
  interface SupEntry {
    sectorName: string;
    supervisorName: string;
    employeeCode: string;
    branchGroups: Map<string, number>;
    repMonthlyTargetSum: number;
    seenRepKeys: Set<string>;
    chainNames: Set<string>;
    catTargetSum: number;
  }
  const supMap = new Map<string, SupEntry>();
  const ensureSup = (sec: string, displaySup: string): SupEntry | null => {
    const cleanSup = displaySup.trim();
    const normSup = normalizeArabic(cleanSup);
    if (!sec || !normSup || cleanSup === 'غير محدد') return null;
    if (user.role !== 'admin' && !authSet.has(sec)) return null;
    if (commSectorFilter.mode === 'MULTI' && !commSelectedSet.has(sec)) return null;
    const key = `${sec}::${normSup}`;
    let entry = supMap.get(key);
    if (!entry) {
      entry = {
        sectorName: sec,
        supervisorName: cleanSup,
        employeeCode: '-',
        branchGroups: new Map<string, number>(),
        repMonthlyTargetSum: 0,
        seenRepKeys: new Set<string>(),
        chainNames: new Set<string>(),
        catTargetSum: 0,
      };
      supMap.set(key, entry);
    }
    return entry;
  };

  const seenSupBranches = new Set<string>();
  for (const b of dedupedBranchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    const entry = ensureSup(sec, b.supervisor_name);
    if (!entry) continue;
    const exactB = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    const supBranchKey = `${sec}::${exactB}`;
    if (!exactB || seenSupBranches.has(supBranchKey)) continue;
    seenSupBranches.add(supBranchKey);
    const normBName = normalizeArabic(b.branch_name || exactB);
    const grpKey = `${sec}::${normalizeArabic(entry.supervisorName)}::${normBName || exactB}`;
    const tVal = b.effectiveTarget;
    entry.branchGroups.set(grpKey, (entry.branchGroups.get(grpKey) ?? 0) + tVal);
    if (b.chain_name && b.chain_name.trim() && b.chain_name.trim() !== 'غير محدد') {
      entry.chainNames.add(b.chain_name.trim());
    }
  }

  for (const c of chainRows) {
    const sec = canonicalizeSectorName(c.sector_name);
    const entry = ensureSup(sec, c.supervisor_name);
    if (!entry) continue;
    if (c.chain_name && c.chain_name.trim() && c.chain_name.trim() !== 'غير محدد') {
      entry.chainNames.add(c.chain_name.trim());
    }
  }

  for (const r of repDefRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const entry = ensureSup(sec, r.supervisor_name);
    if (!entry) continue;
    const rk = canonicalCompareCode(r.rep_code);
    if (rk && !entry.seenRepKeys.has(rk)) {
      entry.seenRepKeys.add(rk);
      const mt = Number(r.monthly_target);
      if (Number.isFinite(mt) && mt > 0) entry.repMonthlyTargetSum += mt;
    }
  }

  for (const ct of catTargetRoster) {
    if (!isSupervisorJobTitle(ct.job_title)) continue;
    const sec = canonicalizeSectorName(ct.sector_name);
    const entry = ensureSup(sec, ct.employee_name);
    if (!entry) continue;
    const code = normalizeCode(ct.employee_code);
    if (code && entry.employeeCode === '-') {
      entry.employeeCode = code;
    }
    if (ct.category_name) {
      entry.catTargetSum += resolveSavedCatTarget(sec, ct.job_title, ct.employee_name, ct.category_name);
    }
  }

  // Also ensure historical supervisors who have active sales in `supervisorSalesMap` appear in commissions
  for (const [supKey, displaySup] of supervisorDisplayByNormKey.entries()) {
    const sepIdx = supKey.indexOf('::');
    if (sepIdx <= 0) continue;
    const sec = supKey.slice(0, sepIdx);
    const entry = ensureSup(sec, displaySup);
    if (!entry) continue;
    const chSet = supervisorHistChainsMap.get(supKey);
    if (chSet) {
      for (const ch of chSet) entry.chainNames.add(ch);
    }
  }

  for (const [supKey, entry] of supMap.entries()) {
    let branchTargetSum = 0;
    for (const v of entry.branchGroups.values()) branchTargetSum += v;
    const resolvedTarget = Number(
      (branchTargetSum > 0
        ? branchTargetSum
        : entry.repMonthlyTargetSum > 0
          ? entry.repMonthlyTargetSum
          : entry.catTargetSum
      ).toFixed(2)
    );
    const salesBucket = supervisorSalesMap.get(supKey) ?? { sales: 0, tax: 0 };
    const sales = Number(salesBucket.sales.toFixed(2));
    const tax = Number(salesBucket.tax.toFixed(2));
    const netAfterTaxSales = Number((sales - tax).toFixed(2));
    const achievementPct = calculateAchievementPct(sales, resolvedTarget, tax);

    const evaluated = evaluateCommissionForParticipant(
      {
        roleKind: 'supervisor',
        target: resolvedTarget,
        sales,
        tax,
        netAfterTaxSales,
        achievementPct,
      },
      rules
    );

    participants.push({
      participantKey: `sup::${supKey}`,
      employeeCode: entry.employeeCode,
      employeeName: entry.supervisorName,
      roleKind: 'supervisor',
      roleLabel: COMMISSION_ROLE_LABELS.supervisor,
      sectorName: entry.sectorName,
      managedSectors: [entry.sectorName],
      supervisorName: entry.supervisorName,
      chainNames: Array.from(entry.chainNames).sort((a, b) => a.localeCompare(b, 'ar')),
      repCode: '',
      target: resolvedTarget,
      sales,
      tax,
      netAfterTaxSales,
      achievementPct,
      ...evaluated,
    });
  }

  // 3. Department Managers (`مدير إدارة`) including multi-sector managers
  const scopedSectorTargets = resolveSectorTargetsForScope(db, activeBatch.id, params);
  const dbSectorTargetMap = new Map<string, number>();
  for (const [secName, info] of scopedSectorTargets.entries()) {
    const canon = canonicalizeSectorName(secName);
    if (canon) dbSectorTargetMap.set(canon, Number(info.target || 0));
  }
  const dbSectorRows = db
    .prepare(`SELECT sector_name FROM sectors WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{ sector_name: string }>;

  const branchTargetBySector = new Map<string, number>();
  const seenDeptBranches = new Set<string>();
  for (const b of dedupedBranchRows) {
    const exactB = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    const sec = canonicalizeSectorName(b.sector_name);
    const deptBranchKey = `${sec}::${exactB}`;
    if (!exactB || !sec || seenDeptBranches.has(deptBranchKey)) continue;
    seenDeptBranches.add(deptBranchKey);
    const tVal = b.effectiveTarget;
    if (tVal > 0) {
      branchTargetBySector.set(sec, (branchTargetBySector.get(sec) ?? 0) + tVal);
    }
  }

  const commDeptRules = getDepartmentManagerRules(db);
  interface DeptMgrEntry {
    employeeCode: string;
    employeeName: string;
    jobTitle: string;
    managedSectors: string[];
    sectorLabel: string;
    catTargetSum: number;
    seenCatKeys: Set<string>;
  }
  const deptMgrMap = new Map<string, DeptMgrEntry>();

  const registerDeptMgr = (rawName: string, rawCode: string, rawJob: string, rawSec: string, catName?: string) => {
    const cleanName = rawName.trim() || rawCode;
    const noSpace = normalizeArabic(cleanName).replace(/\s+/g, '');
    if (!noSpace) return;
    let entry = deptMgrMap.get(noSpace);
    if (!entry) {
      const { sectors: managedSectors, matchedRule } = resolveDepartmentManagerSectorsWithRules(
        cleanName,
        rawSec,
        commDeptRules
      );
      const sectorLabel = matchedRule?.sectorLabel || managedSectors.join(' + ');
      entry = {
        employeeCode: normalizeCode(rawCode) || '-',
        employeeName: cleanName,
        jobTitle: rawJob.trim() || 'مدير إدارة',
        managedSectors,
        sectorLabel,
        catTargetSum: 0,
        seenCatKeys: new Set<string>(),
      };
      deptMgrMap.set(noSpace, entry);
    } else if (entry.employeeCode === '-' && normalizeCode(rawCode)) {
      entry.employeeCode = normalizeCode(rawCode);
    }
    if (catName) {
      const tKey = buildItemCategoryTargetKey(entry.sectorLabel, entry.jobTitle, entry.employeeName, catName);
      if (!entry.seenCatKeys.has(tKey)) {
        entry.seenCatKeys.add(tKey);
        entry.catTargetSum += resolveSavedCatTarget(entry.sectorLabel, entry.jobTitle, entry.employeeName, catName);
      }
    }
  };

  for (const ct of catTargetRoster) {
    if (!isDepartmentManagerJobTitle(ct.job_title)) continue;
    registerDeptMgr(ct.employee_name, ct.employee_code, ct.job_title, ct.sector_name, ct.category_name);
  }

  const presentSectors = new Set<string>([
    ...dbSectorRows.map((s) => canonicalizeSectorName(s.sector_name)),
    ...repDefRows.map((r) => canonicalizeSectorName(r.sector_name)),
    ...Array.from(sectorSalesMap.keys()),
  ]);

  for (const rule of commDeptRules) {
    const alreadyRegistered = Array.from(deptMgrMap.values()).some(
      (d) => matchDepartmentManagerRule([rule], d.employeeName) !== null
    );
    if (alreadyRegistered) continue;
    if (rule.sectors.some((s) => presentSectors.has(s) && authSet.has(s))) {
      registerDeptMgr(rule.defaultDisplayName, '', 'مدير إدارة', rule.sectorLabel);
    }
  }

  for (const [key, dm] of deptMgrMap.entries()) {
    if (user.role !== 'admin' && !dm.managedSectors.every((s) => authSet.has(s))) continue;
    if (commSectorFilter.mode === 'MULTI' && !dm.managedSectors.some((s) => commSelectedSet.has(s))) continue;

    const effectiveSectors =
      commSectorFilter.mode === 'MULTI'
        ? dm.managedSectors.filter((s) => commSelectedSet.has(s))
        : dm.managedSectors;
    let totalSales = 0;
    let totalTax = 0;
    const chainsSet = new Set<string>();
    for (const sec of effectiveSectors) {
      const sb = sectorSalesMap.get(sec);
      if (sb) {
        totalSales += sb.sales;
        totalTax += sb.tax;
      }
      const chSet = sectorChainsMap.get(sec);
      if (chSet) {
        for (const ch of chSet) chainsSet.add(ch);
      }
    }

    let sectorTargetSum = 0;
    for (const sec of effectiveSectors) {
      const sTarget = dbSectorTargetMap.get(sec) ?? 0;
      const bTarget = branchTargetBySector.get(sec) ?? 0;
      sectorTargetSum += sTarget > 0 ? sTarget : bTarget;
    }

    const isFullManagedScope =
      effectiveSectors.length === dm.managedSectors.length &&
      dm.managedSectors.every((s) => effectiveSectors.includes(s));

    // If viewing full scope for this dept manager and explicit category targets exist (> 0), prefer explicit sum; else use sector targets
    const targetVal =
      isFullManagedScope && dm.catTargetSum > 0 ? dm.catTargetSum : sectorTargetSum;

    const sales = Number(totalSales.toFixed(2));
    const tax = Number(totalTax.toFixed(2));
    const target = Number(targetVal.toFixed(2));
    const netAfterTaxSales = Number((sales - tax).toFixed(2));
    const achievementPct = calculateAchievementPct(sales, target, tax);

    const sectorDisplay = isFullManagedScope
      ? dm.sectorLabel
      : `${effectiveSectors.join(' + ')} (ضمن: ${dm.sectorLabel})`;

    const evaluated = evaluateCommissionForParticipant(
      {
        roleKind: 'department_manager',
        target,
        sales,
        tax,
        netAfterTaxSales,
        achievementPct,
      },
      rules
    );

    participants.push({
      participantKey: `dept_mgr::${key}`,
      employeeCode: dm.employeeCode || '-',
      employeeName: dm.employeeName,
      roleKind: 'department_manager',
      roleLabel: COMMISSION_ROLE_LABELS.department_manager,
      sectorName: sectorDisplay,
      managedSectors: dm.managedSectors,
      supervisorName: '—',
      chainNames: Array.from(chainsSet).sort((a, b) => a.localeCompare(b, 'ar')),
      repCode: '',
      target,
      sales,
      tax,
      netAfterTaxSales,
      achievementPct,
      ...evaluated,
    });
  }

  return {
    hasData: true,
    source: params.source,
    participants,
    rules,
    repTargetMode,
  };
}

