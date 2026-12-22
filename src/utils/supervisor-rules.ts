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

const DIRECT_SUPPLY_INDUSTRIAL_MANAGERS = new Set<string>([
  normalizeArabicName('حازم السيد'),
]);

const DIRECT_SUPPLY_COMMERCIAL_MANAGERS = new Set<string>([
  normalizeArabicName('محمد فؤاد'),
  normalizeArabicName('محمد فواد'),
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
 * - Direct Supply (`التوريد المباشر`):
 *   - Supervisors `محمد مجدي`, `محمد عبدالمحسن`: strictly bound to assigned branches, summing BOTH groups.
 *   - Sector managers: `حازم السيد` = «صناعي» only, `محمد فؤاد` = «تجاري» only (item definitions).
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

  if (secNorm === DIRECT_SUPPLY_NORM && DIRECT_SUPPLY_INDUSTRIAL_MANAGERS.has(supNorm)) {
    return {
      mode: 'sector_class_filter',
      itemClass: 'industrial',
      ruleLabel: 'أصناف صناعي فقط (تعريفات الأصناف)',
    };
  }

  if (secNorm === DIRECT_SUPPLY_NORM && DIRECT_SUPPLY_COMMERCIAL_MANAGERS.has(supNorm)) {
    return {
      mode: 'sector_class_filter',
      itemClass: 'commercial',
      ruleLabel: 'أصناف تجاري فقط (تعريفات الأصناف)',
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

export type ExclusiveSupervisorItemClass = 'industrial' | 'commercial' | 'unclassified';

/**
 * Mutually-exclusive pre-aggregation classifier for Central Supply items:
 * 1. Explicit `chains_category` text containing «صناعي» or «تجاري» (normalized via `normalizeArabicName`).
 * 2. Fallback to item definition `category_name` / `classAType` («صناعي» or «تجاري»).
 * 3. Otherwise `'unclassified'` (counted in sector total, never duplicated or silently dropped).
 *
 * Guarantees: industrial + commercial + unclassified === 100% of Central Supply rows (zero overlap).
 */
export function classifySupervisorItemClassExclusive(
  item: ItemClassificationInput | undefined
): ExclusiveSupervisorItemClass {
  if (!item) return 'unclassified';

  const chainCls = classifyItemClassText(item.chainsCategory);
  if (chainCls === 'industrial') return 'industrial';
  if (chainCls === 'commercial') return 'commercial';

  const classA: 'industrial' | 'commercial' | 'other' =
    item.classAType === 'industrial' || item.classAType === 'commercial'
      ? item.classAType
      : classifyItemClassText(item.categoryName);

  if (classA === 'industrial') return 'industrial';
  if (classA === 'commercial') return 'commercial';
  return 'unclassified';
}

/**
 * Determines whether an item matches Central Supply's mutually-exclusive «صناعي» or «تجاري» bucket.
 */
export function matchesSupervisorItemClass(
  item: ItemClassificationInput | undefined,
  requiredClass: SupervisorItemClassFilter
): boolean {
  return classifySupervisorItemClassExclusive(item) === requiredClass;
}

export function isMeaningfulSupervisorName(name: string | null | undefined): boolean {
  const norm = normalizeArabicName(name);
  return Boolean(norm && norm !== normalizeArabicName('غير محدد') && norm !== '-');
}

const ACTIVE_REP_STATUS_NORM = normalizeArabicName('نشط');
const INACTIVE_REP_STATUS_NORM = normalizeArabicName('غير نشط');

export type RepStatusClassification = 'active' | 'inactive' | 'unknown' | 'legacy_unset';

/**
 * Normalizes a sales rep status string via `normalizeArabicName`.
 */
export function normalizeRepStatus(raw: string | null | undefined): string {
  return normalizeArabicName(raw);
}

/**
 * Classifies a `sales_reps.rep_status` value under strict Fail-Closed semantics:
 * - `'active'`: normalized value strictly equals `نشط`
 * - `'inactive'`: normalized value equals `غير نشط` (or starts with `غير نشط `)
 * - `'unknown'`: empty string (column present, blank cell) or any unrecognized status text (excluded!)
 * - `'legacy_unset'`: SQL `NULL` / `undefined` (legacy workbook imported without a `حالة المندوب` column)
 */
export function classifyRepStatus(raw: string | null | undefined): RepStatusClassification {
  if (raw === null || raw === undefined) return 'legacy_unset';
  const norm = normalizeRepStatus(raw);
  if (!norm) return 'unknown';
  if (norm === ACTIVE_REP_STATUS_NORM) return 'active';
  if (norm === INACTIVE_REP_STATUS_NORM || norm.startsWith(`${INACTIVE_REP_STATUS_NORM} `)) {
    return 'inactive';
  }
  return 'unknown';
}

/**
 * Returns true ONLY when the normalized status explicitly equals `نشط`.
 */
export function isActiveRepStatus(raw: string | null | undefined): boolean {
  return classifyRepStatus(raw) === 'active';
}

