import type Database from 'better-sqlite3';
import type {
  ReturnsBonusAnalyticsResponse,
  ReturnsBonusRecordRow,
  ReturnsBonusScopeBucket,
  SalesSource,
  UserProfile,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalCompareCode,
  canonicalizeSectorName,
  loadEntityPeriodIndex,
  normalizeArabic,
  normalizeArabicName,
  normalizeCode,
  stripLeadingZeros,
} from '../excel-engine.ts';
import { parseSectorFilter } from '../../src/utils/sector-filter.ts';
import {
  type AnalyticsFilterParams,
  getActiveBatch,
} from './core-utils.ts';
import { buildScopeFilter } from './sectors-scope.ts';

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
    const bKey = `${sectorName}::${normalizeArabicName(supervisorName)}::${normalizeArabicName(chainName)}::${canonicalCompareCode(repCode) || '-'}`;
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
