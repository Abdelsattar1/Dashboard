import type Database from 'better-sqlite3';
import type { ActiveBatchInfo, SalesSource } from '../../src/types/bi.ts';
import { normalizeArabic } from '../excel-engine.ts';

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

export interface BatchDbRow {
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

export function getActiveBatch(db: Database.Database): ActiveBatchInfo | null {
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

export function extractValidMonthKey(raw?: string | null): string {
  const s = String(raw || '').trim();
  return /^\d{4}-\d{2}/.test(s) ? s.slice(0, 7) : '';
}

export function getBatchRealMonths(db: Database.Database, batchId: number): string[] {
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

export function classifyCommercialIndustrial(rawCategory: string | null | undefined): 'commercial' | 'industrial' | 'other' {
  const norm = normalizeArabic(rawCategory || '');
  if (!norm) return 'other';
  if (norm.includes('تجاري')) return 'commercial';
  if (norm.includes('صناعي')) return 'industrial';
  return 'other';
}
