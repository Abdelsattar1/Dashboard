import type Database from 'better-sqlite3';
import type {
  AggregationMetricRow,
  BranchMetricRow,
  BranchRepBreakdown,
  BranchRepDiagnostics,
  DashboardSummaryResponse,
  DepartmentChainRow,
  ItemMetricRow,
  SalesSource,
  SalesTransactionRow,
  SectorMetricRow,
  TimelinePoint,
  UnlinkedRecordRow,
  UserProfile,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalCompareCode,
  canonicalizeSectorName,
  extractMonthKey,
  loadEntityPeriodIndex,
  normalizeArabic,
  normalizeArabicName,
  normalizeCode,
  stripLeadingZeros,
  type EntityPeriodHistoryEntry,
} from '../excel-engine.ts';
import { parseSectorFilter } from '../../src/utils/sector-filter.ts';
import {
  type AnalyticsFilterParams,
  calculateAchievementPct,
  classifyCommercialIndustrial,
  computeMeanAndMedian,
  getActiveBatch,
} from './core-utils.ts';
import {
  buildScopeFilter,
  resolveSectorTargetsForScope,
} from './sectors-scope.ts';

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
    const normSup = normalizeArabicName(c.supervisorName) || c.supervisorName;
    supervisorTotals.set(normSup, (supervisorTotals.get(normSup) ?? 0) + c.sales);
  }

  const result: DepartmentChainRow[] = Array.from(chainMap.values()).map((c) => {
    const secTotal = sectorTotals.get(c.sectorName) ?? 0;
    const normSup = normalizeArabicName(c.supervisorName) || c.supervisorName;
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
    const normA = normalizeArabicName(a.supervisorName) || a.supervisorName;
    const normB = normalizeArabicName(b.supervisorName) || b.supervisorName;
    if (normA !== normB) {
      if (a.supervisorName === 'غير محدد') return 1;
      if (b.supervisorName === 'غير محدد') return -1;
      const supDiff = (supervisorTotals.get(normB) ?? 0) - (supervisorTotals.get(normA) ?? 0);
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
