import { normalizeArabicName } from './normalize.ts';

export type SupervisorAttributionMode =
  | 'default'
  | 'branch_assigned_both_groups'
  | 'full_sector_both_groups'
  | 'sector_class_filter';

export type SupervisorItemClassFilter = 'industrial' | 'commercial';

export interface SupervisorAttributionRule {
  mode: SupervisorAttributionMode;
  itemClass?: SupervisorItemClassFilter;
  /** Optional display label describing the applied rule for UI/audit clarity */
  ruleLabel?: string;
}

const DIRECT_SUPPLY_NORM = normalizeArabicName('التوريد المباشر');
const ARMY_NORM = normalizeArabicName('الجيش');
const TOP_RETAIL_NORM = normalizeArabicName('التوب ريتيل');
const CENTRAL_SUPPLY_NORM = normalizeArabicName('التوريد المركزي');

const DIRECT_SUPPLY_BRANCH_SUPERVISORS = new Set<string>([
  normalizeArabicName('محمد مجدي'),
  normalizeArabicName('محمد عبدالمحسن'),
]);

const ARMY_FULL_SECTOR_SUPERVISORS = new Set<string>([
  normalizeArabicName('كامل حسن'),
]);

const TOP_RETAIL_FULL_SECTOR_SUPERVISORS = new Set<string>([
  normalizeArabicName('أحمد زينهم'),
]);

const CENTRAL_SUPPLY_INDUSTRIAL_SUPERVISORS = new Set<string>([
  normalizeArabicName('كمال رضا'),
]);

const CENTRAL_SUPPLY_COMMERCIAL_SUPERVISORS = new Set<string>([
  normalizeArabicName('أحمد سيد'),
]);

const DEFAULT_RULE: SupervisorAttributionRule = { mode: 'default' };

/**
 * Resolves the authoritative sales-attribution rule strictly scoped by
 * `(sectorName, supervisorName)` using unified Arabic name normalization.
 *
 * Rules:
 * - Direct Supply (`التوريد المباشر`) — `محمد مجدي`, `محمد عبدالمحسن`:
 *   strictly bound to each supervisor's assigned branches, summing BOTH competition groups.
 * - Army (`الجيش`) — `كامل حسن` & Top Retail (`التوب ريتيل`) — `أحمد زينهم`:
 *   sector-level assignment covering BOTH competition groups across the entire sector.
 * - Central Supply (`التوريد المركزي`):
 *   - `كمال رضا`: items classified as «صناعي» (chains classification / item class A).
 *   - `أحمد سيد`: items classified as «تجاري» (item definitions).
 */
export function resolveSupervisorAttributionRule(
  sectorName: string | null | undefined,
  supervisorName: string | null | undefined
): SupervisorAttributionRule {
  const secNorm = normalizeArabicName(sectorName);
  const supNorm = normalizeArabicName(supervisorName);
  if (!secNorm || !supNorm) return DEFAULT_RULE;

  if (secNorm === DIRECT_SUPPLY_NORM && DIRECT_SUPPLY_BRANCH_SUPERVISORS.has(supNorm)) {
    return {
      mode: 'branch_assigned_both_groups',
      ruleLabel: 'مبيعات الفروع المعيّنة للمشرف (المجموعتان)',
    };
  }

  if (secNorm === ARMY_NORM && ARMY_FULL_SECTOR_SUPERVISORS.has(supNorm)) {
    return {
      mode: 'full_sector_both_groups',
      ruleLabel: 'مبيعات قطاع الجيش بالكامل (المجموعتان)',
    };
  }

  if (secNorm === TOP_RETAIL_NORM && TOP_RETAIL_FULL_SECTOR_SUPERVISORS.has(supNorm)) {
    return {
      mode: 'full_sector_both_groups',
      ruleLabel: 'مبيعات قطاع التوب ريتيل بالكامل (المجموعتان)',
    };
  }

  if (secNorm === CENTRAL_SUPPLY_NORM && CENTRAL_SUPPLY_INDUSTRIAL_SUPERVISORS.has(supNorm)) {
    return {
      mode: 'sector_class_filter',
      itemClass: 'industrial',
      ruleLabel: 'أصناف صناعي (تصنيف السلاسل المعتمد)',
    };
  }

  if (secNorm === CENTRAL_SUPPLY_NORM && CENTRAL_SUPPLY_COMMERCIAL_SUPERVISORS.has(supNorm)) {
    return {
      mode: 'sector_class_filter',
      itemClass: 'commercial',
      ruleLabel: 'أصناف تجاري (تعريف الأصناف)',
    };
  }

  return DEFAULT_RULE;
}

export function classifyItemClassText(rawText: string | null | undefined): 'industrial' | 'commercial' | 'other' {
  const norm = normalizeArabicName(rawText);
  if (!norm) return 'other';
  if (norm.includes('صناعي')) return 'industrial';
  if (norm.includes('تجاري')) return 'commercial';
  return 'other';
}

export interface ItemClassificationInput {
  chainsCategory?: string | null;
  categoryName?: string | null;
  classAType?: 'industrial' | 'commercial' | 'other' | null;
}

/**
 * Determines whether an item matches Central Supply's «صناعي» or «تجاري» supervisor rules:
 * - For `industrial` (`كمال رضا`): prioritizes explicit `chains_category` classification («صناعي»/«تجاري»),
 *   falling back to `category_name` / `classAType`.
 * - For `commercial` (`أحمد سيد`): uses `تعريف الأصناف` (`category_name` / `classAType`).
 */
export function matchesSupervisorItemClass(
  item: ItemClassificationInput | undefined,
  requiredClass: SupervisorItemClassFilter
): boolean {
  if (!item) return false;
  const classA: 'industrial' | 'commercial' | 'other' =
    item.classAType === 'industrial' || item.classAType === 'commercial'
      ? item.classAType
      : classifyItemClassText(item.categoryName);

  if (requiredClass === 'industrial') {
    const chainCls = classifyItemClassText(item.chainsCategory);
    if (chainCls !== 'other') return chainCls === 'industrial';
    return classA === 'industrial';
  }

  return classA === 'commercial';
}

export function isMeaningfulSupervisorName(name: string | null | undefined): boolean {
  const norm = normalizeArabicName(name);
  return Boolean(norm && norm !== normalizeArabicName('غير محدد') && norm !== '-');
}
