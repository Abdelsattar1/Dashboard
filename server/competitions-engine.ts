import type Database from 'better-sqlite3';
import type {
  ClassAType,
  CompetitionAnalyticsResponse,
  CompetitionAttributionDiagnostics,
  CompetitionCatalogItem,
  CompetitionDirectSupplyManagerDiagnosticRow,
  CompetitionDirectSupplyReconciliation,
  CompetitionExtraGroupDefinition,
  CompetitionExtraGroupMetric,
  CompetitionExtraGroupSummary,
  CompetitionItemConfig,
  CompetitionParticipantItemBreakdown,
  CompetitionParticipantRow,
  CompetitionSectorGroupLabels,
  CompetitionSummary,
  UserProfile,
} from '../src/types/bi.ts';
import {
  canonicalCompareCode,
  canonicalizeSectorName,
  loadEntityPeriodIndex,
  normalizeArabic,
  normalizeArabicName,
  normalizeCode,
  ORIGINAL_SECTORS,
  stripLeadingZeros,
} from './excel-engine.ts';
import { AuthorizationError } from '../src/utils/errors.ts';
import { parseSectorFilter } from '../src/utils/sector-filter.ts';
import {
  getDepartmentManagerRules,
  resolveDepartmentManagerSectorsWithRules,
} from '../src/utils/dept-manager-rules.ts';
import {
  classifyRepStatus,
  classifySupervisorItemClassExclusive,
  isMeaningfulSupervisorName,
  resolveSupervisorAttributionRule,
} from '../src/utils/supervisor-rules.ts';

export const DEFAULT_COMP_GROUP1_LABEL = 'أصناف الصناعى';
export const DEFAULT_COMP_GROUP2_LABEL = 'الأصناف التجارى';
const MAX_COMP_GROUP_LABEL_LENGTH = 120;

export function toStoredCompetitionGroupLabel(raw: unknown, defaultLabel: string): string {
  if (typeof raw !== 'string') return '';
  const clean = raw.trim().slice(0, MAX_COMP_GROUP_LABEL_LENGTH);
  if (!clean || clean === defaultLabel) return '';
  return clean;
}

export function resolveCompetitionGroupLabel(raw: unknown, defaultLabel: string): string {
  if (typeof raw !== 'string') return defaultLabel;
  const clean = raw.trim().slice(0, MAX_COMP_GROUP_LABEL_LENGTH);
  return clean || defaultLabel;
}

export function normalizeCompetitionSectorGroupLabels(raw: unknown): CompetitionSectorGroupLabels {
  let obj: Record<string, unknown> | null = null;
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return {};
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        obj = parsed as Record<string, unknown>;
      }
    } catch {
      return {};
    }
  } else if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
    obj = raw as Record<string, unknown>;
  }
  if (!obj) return {};

  const out: CompetitionSectorGroupLabels = {};
  for (const [rawSec, rawVal] of Object.entries(obj)) {
    if (rawSec === '__proto__' || rawSec === 'constructor' || rawSec === 'prototype') continue;
    const secKey = normalizeCompetitionItemSector(rawSec);
    if (!secKey || secKey === '__proto__' || secKey === 'constructor' || secKey === 'prototype') continue;
    if (!rawVal || typeof rawVal !== 'object' || Array.isArray(rawVal)) continue;
    const pair = rawVal as { group1Label?: unknown; group2Label?: unknown };
    const g1 = toStoredCompetitionGroupLabel(pair.group1Label, DEFAULT_COMP_GROUP1_LABEL);
    const g2 = toStoredCompetitionGroupLabel(pair.group2Label, DEFAULT_COMP_GROUP2_LABEL);
    if (!g1 && !g2) continue;
    out[secKey] = {
      group1Label: g1,
      group2Label: g2,
    };
  }
  return out;
}

export function normalizeCompetitionItemGroup(raw: unknown): 0 | 1 | 2 {
  if (raw === 1 || raw === '1') return 1;
  if (raw === 2 || raw === '2') return 2;
  return 0;
}

export function classifyClassA(rawClassA: string): ClassAType {
  const norm = normalizeArabic(rawClassA).replace(/\s+/g, '');
  if (!norm) return 'other';
  if (norm.includes('صناعي') || norm.includes('صناع')) return 'industrial';
  if (norm.includes('تجاري') || norm.includes('تجار')) return 'commercial';
  return 'other';
}

export function normalizeCompetitionItemSector(rawSector?: string): string {
  const clean = String(rawSector || '').trim();
  if (!clean) return '';
  return canonicalizeSectorName(clean) || clean;
}

function normalizeCategoryText(raw: string): string {
  return normalizeArabic(raw)
    .replace(/\s+(?:و|&|\+|\/|\\)\s+/g, '+')
    .replace(/[+&/\\،,\-–—]+/g, '+')
    .replace(/\s+/g, '');
}

const UNCLASSIFIED_CAT_NORM = normalizeCategoryText('غير مصنف');

function isSupervisorJobTitle(jobTitle: string): boolean {
  return normalizeArabic(jobTitle).includes('مشرف');
}

function isSalesRepJobTitle(jobTitle: string): boolean {
  return normalizeArabic(jobTitle).includes('مندوب');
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

function getItemCategoryForSector(
  item: { chainsCategory: string; armyCategory: string; topRetailCategory: string },
  sectorName: string
): string {
  const canonSec = canonicalizeSectorName(sectorName);
  const normSec = normalizeArabic(sectorName);
  if (
    canonSec === 'التوريد المباشر' ||
    canonSec === 'التوريد المركزي' ||
    normSec.includes('سلاسل') ||
    normSec.includes('مباشر') ||
    normSec.includes('مركزي')
  ) {
    return item.chainsCategory;
  }
  if (canonSec === 'الجيش' || normSec.includes('جيش')) {
    return item.armyCategory;
  }
  if (
    canonSec === 'التوب ريتيل' ||
    (normSec.includes('توب') && normSec.includes('ريتيل')) ||
    (normSec.includes('تجزئ') && normSec.includes('مميز'))
  ) {
    return item.topRetailCategory;
  }
  return item.chainsCategory || item.armyCategory || item.topRetailCategory;
}

function resolveAuthorizedSectors(user: UserProfile): string[] {
  if (user.role === 'admin') {
    return [...ORIGINAL_SECTORS];
  }
  const normalized = (Array.isArray(user.allowedSectors) ? user.allowedSectors : [])
    .map((s) => canonicalizeSectorName(s))
    .filter(Boolean);
  if (normalized.some((s) => normalizeArabic(s) === 'الكل' || normalizeArabic(s) === 'all')) {
    return [...ORIGINAL_SECTORS];
  }
  return Array.from(new Set(normalized));
}

function roundQty(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Number(val.toFixed(3));
}

export function calculateQtyAchievementPct(soldQty: number, targetQty: number): number | null {
  if (!Number.isFinite(soldQty) || !Number.isFinite(targetQty) || targetQty <= 0) return null;
  const pct = (soldQty / targetQty) * 100;
  if (!Number.isFinite(pct)) return null;
  return Number(pct.toFixed(2));
}

function getActiveBatchId(db: Database.Database): number | null {
  const row = db
    .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number } | undefined;
  return row ? row.id : null;
}

export function getAvailableCatalogItems(db: Database.Database): CompetitionCatalogItem[] {
  const batchId = getActiveBatchId(db);
  if (!batchId) return [];

  const rows = db
    .prepare(
      `SELECT
        item_code,
        item_name,
        COALESCE(category_name, '') AS category_name,
        COALESCE(chains_category, '') AS chains_category,
        COALESCE(army_category, '') AS army_category,
        COALESCE(top_retail_category, '') AS top_retail_category,
        COALESCE(unit_name, '') AS unit_name
       FROM items
       WHERE batch_id = ?
       ORDER BY item_name ASC, item_code ASC`
    )
    .all(batchId) as Array<{
    item_code: string;
    item_name: string;
    category_name: string;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
    unit_name: string;
  }>;

  const seen = new Set<string>();
  const catalog: CompetitionCatalogItem[] = [];
  for (const r of rows) {
    const code = normalizeCode(r.item_code);
    if (!code || seen.has(code)) continue;
    seen.add(code);
    const classA = r.category_name.trim();
    catalog.push({
      itemCode: code,
      itemName: r.item_name.trim() || code,
      categoryName: classA,
      classAType: classifyClassA(classA),
      chainsCategory: r.chains_category.trim(),
      armyCategory: r.army_category.trim(),
      topRetailCategory: r.top_retail_category.trim(),
      unitName: r.unit_name.trim(),
    });
  }
  return catalog;
}

export function listCompetitions(db: Database.Database): CompetitionSummary[] {
  const compRows = db
    .prepare(
      `SELECT id, name, is_active, COALESCE(group1_label, '') AS group1_label,
              COALESCE(group2_label, '') AS group2_label,
              COALESCE(sector_group_labels, '{}') AS sector_group_labels,
              created_at, updated_at
       FROM competitions
       ORDER BY id DESC`
    )
    .all() as Array<{
    id: number;
    name: string;
    is_active: number;
    group1_label: string;
    group2_label: string;
    sector_group_labels: string;
    created_at: string;
    updated_at: string;
  }>;

  if (compRows.length === 0) return [];

  const batchId = getActiveBatchId(db);
  const activeItemMetaMap = new Map<string, { itemName: string; classificationA: string; classAType: ClassAType }>();
  const activeItemMetaTrimmedMap = new Map<
    string,
    { itemName: string; classificationA: string; classAType: ClassAType }
  >();
  if (batchId) {
    const itemRows = db
      .prepare(`SELECT item_code, item_name, COALESCE(category_name, '') AS category_name FROM items WHERE batch_id = ?`)
      .all(batchId) as Array<{ item_code: string; item_name: string; category_name: string }>;
    for (const ir of itemRows) {
      const code = normalizeCode(ir.item_code);
      if (!code) continue;
      const classA = ir.category_name.trim();
      const meta = {
        itemName: (ir.item_name || code).trim(),
        classificationA: classA,
        classAType: classifyClassA(classA),
      };
      if (!activeItemMetaMap.has(code)) {
        activeItemMetaMap.set(code, meta);
      }
      const trimmed = stripLeadingZeros(code);
      if (trimmed && !activeItemMetaTrimmedMap.has(trimmed)) {
        activeItemMetaTrimmedMap.set(trimmed, meta);
      }
    }
  }

  const allItems = db
    .prepare(
      `SELECT competition_id, COALESCE(sector, '') AS sector, item_code, item_name, equivalent_factor,
              COALESCE(item_group, 0) AS item_group
       FROM competition_items
       ORDER BY id ASC`
    )
    .all() as Array<{
    competition_id: number;
    sector: string;
    item_code: string;
    item_name: string;
    equivalent_factor: number;
    item_group: number;
  }>;

  const targetCounts = db
    .prepare(`SELECT competition_id, COUNT(*) AS cnt FROM competition_targets GROUP BY competition_id`)
    .all() as Array<{ competition_id: number; cnt: number }>;

  const itemsByComp = new Map<number, CompetitionItemConfig[]>();
  for (const it of allItems) {
    const list = itemsByComp.get(it.competition_id) ?? [];
    const code = normalizeCode(it.item_code);
    const meta = activeItemMetaMap.get(code) ?? activeItemMetaTrimmedMap.get(stripLeadingZeros(code));
    list.push({
      sector: normalizeCompetitionItemSector(it.sector),
      itemCode: code,
      itemName: meta?.itemName || it.item_name || code,
      equivalentFactor: Number(it.equivalent_factor),
      itemGroup: normalizeCompetitionItemGroup(it.item_group),
      classificationA: meta?.classificationA ?? '',
      classAType: meta?.classAType ?? 'other',
    });
    itemsByComp.set(it.competition_id, list);
  }

  const targetCountMap = new Map<number, number>();
  for (const tc of targetCounts) {
    targetCountMap.set(tc.competition_id, tc.cnt);
  }

  return compRows.map((c) => {
    const sectorGroupLabels = normalizeCompetitionSectorGroupLabels(c.sector_group_labels);
    return {
      id: c.id,
      name: c.name,
      isActive: c.is_active === 1,
      group1Label: resolveCompetitionGroupLabel(c.group1_label, DEFAULT_COMP_GROUP1_LABEL),
      group2Label: resolveCompetitionGroupLabel(c.group2_label, DEFAULT_COMP_GROUP2_LABEL),
      ...(Object.keys(sectorGroupLabels).length > 0 ? { sectorGroupLabels } : {}),
      items: itemsByComp.get(c.id) ?? [],
      targetCount: targetCountMap.get(c.id) ?? 0,
      createdAt: c.created_at,
      updatedAt: c.updated_at,
    };
  });
}

export interface CompetitionItemInput {
  sector?: string;
  itemCode: string;
  itemName?: string;
  equivalentFactor?: number;
  itemGroup?: 0 | 1 | 2;
}

export function createCompetition(
  db: Database.Database,
  user: { id: number },
  input: {
    name: string;
    items?: CompetitionItemInput[];
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: CompetitionSectorGroupLabels;
  }
): CompetitionSummary {
  const cleanName = String(input.name || '').trim();
  if (!cleanName) {
    throw new Error('اسم المسابقة مطلوب');
  }

  const storedGroup1Label = toStoredCompetitionGroupLabel(input.group1Label, DEFAULT_COMP_GROUP1_LABEL);
  const storedGroup2Label = toStoredCompetitionGroupLabel(input.group2Label, DEFAULT_COMP_GROUP2_LABEL);
  const storedSectorLabelsJson = JSON.stringify(normalizeCompetitionSectorGroupLabels(input.sectorGroupLabels));

  const now = new Date().toISOString();
  const tx = db.transaction(() => {
    const res = db
      .prepare(
        `INSERT INTO competitions (name, is_active, group1_label, group2_label, sector_group_labels, created_by_id, created_at, updated_at)
         VALUES (?, 1, ?, ?, ?, ?, ?, ?)`
      )
      .run(cleanName, storedGroup1Label, storedGroup2Label, storedSectorLabelsJson, user.id, now, now);

    const compId = Number(res.lastInsertRowid);
    if (Array.isArray(input.items) && input.items.length > 0) {
      upsertCompetitionItemsTx(db, compId, input.items);
    }
    return compId;
  });

  const compId = tx();
  return listCompetitions(db).find((c) => c.id === compId)!;
}

function upsertCompetitionItemsTx(
  db: Database.Database,
  competitionId: number,
  items: CompetitionItemInput[],
  sectorScope?: string
): void {
  const hasScopedSector = sectorScope !== undefined;
  const scopedSector = hasScopedSector ? normalizeCompetitionItemSector(sectorScope) : '';
  if (hasScopedSector) {
    db.prepare(`DELETE FROM competition_items WHERE competition_id = ? AND sector = ?`).run(
      competitionId,
      scopedSector
    );
  } else {
    db.prepare(`DELETE FROM competition_items WHERE competition_id = ?`).run(competitionId);
  }

  const insertItem = db.prepare(
    `INSERT INTO competition_items (competition_id, sector, item_code, item_name, equivalent_factor, item_group)
     VALUES (?, ?, ?, ?, ?, ?)`
  );
  const seen = new Set<string>();
  for (const raw of items) {
    const code = normalizeCode(raw.itemCode);
    if (!code) continue;
    const itemSector = hasScopedSector ? scopedSector : normalizeCompetitionItemSector(raw.sector);
    const dedupKey = `${itemSector}::${code}`;
    if (seen.has(dedupKey)) continue;
    seen.add(dedupKey);
    const factorNum =
      raw.equivalentFactor === undefined || raw.equivalentFactor === null
        ? 1
        : Number(raw.equivalentFactor);
    if (!Number.isFinite(factorNum) || factorNum < 0) {
      throw new Error(`معامل الشدة غير صالح للصنف ${code}`);
    }
    const itemGroup = normalizeCompetitionItemGroup(raw.itemGroup);
    insertItem.run(competitionId, itemSector, code, String(raw.itemName || code).trim(), factorNum, itemGroup);
  }
}

export function updateCompetition(
  db: Database.Database,
  competitionId: number,
  input: {
    name?: string;
    isActive?: boolean;
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: CompetitionSectorGroupLabels;
    items?: CompetitionItemInput[];
    sectorScope?: string;
  }
): CompetitionSummary {
  const existing = db
    .prepare(
      `SELECT id, name, is_active, COALESCE(group1_label, '') AS group1_label,
              COALESCE(group2_label, '') AS group2_label,
              COALESCE(sector_group_labels, '{}') AS sector_group_labels
       FROM competitions WHERE id = ?`
    )
    .get(competitionId) as
    | {
        id: number;
        name: string;
        is_active: number;
        group1_label: string;
        group2_label: string;
        sector_group_labels: string;
      }
    | undefined;
  if (!existing) {
    throw new Error('المسابقة غير موجودة');
  }

  const nextName = input.name !== undefined ? String(input.name).trim() : existing.name;
  if (!nextName) {
    throw new Error('اسم المسابقة مطلوب');
  }
  const nextActive = input.isActive !== undefined ? (input.isActive ? 1 : 0) : existing.is_active;
  const nextGroup1Label =
    input.group1Label !== undefined
      ? toStoredCompetitionGroupLabel(input.group1Label, DEFAULT_COMP_GROUP1_LABEL)
      : existing.group1_label;
  const nextGroup2Label =
    input.group2Label !== undefined
      ? toStoredCompetitionGroupLabel(input.group2Label, DEFAULT_COMP_GROUP2_LABEL)
      : existing.group2_label;
  const nextSectorLabelsJson =
    input.sectorGroupLabels !== undefined
      ? JSON.stringify(normalizeCompetitionSectorGroupLabels(input.sectorGroupLabels))
      : existing.sector_group_labels || '{}';
  const now = new Date().toISOString();

  const tx = db.transaction(() => {
    db.prepare(
      `UPDATE competitions
       SET name = ?, is_active = ?, group1_label = ?, group2_label = ?, sector_group_labels = ?, updated_at = ?
       WHERE id = ?`
    ).run(nextName, nextActive, nextGroup1Label, nextGroup2Label, nextSectorLabelsJson, now, competitionId);
    if (Array.isArray(input.items)) {
      upsertCompetitionItemsTx(db, competitionId, input.items, input.sectorScope);
    }
  });
  tx();

  return listCompetitions(db).find((c) => c.id === competitionId)!;
}

export function deleteCompetition(db: Database.Database, competitionId: number): void {
  const res = db.prepare(`DELETE FROM competitions WHERE id = ?`).run(competitionId);
  if (res.changes === 0) {
    throw new Error('المسابقة غير موجودة');
  }
}

export interface CompetitionTargetInput {
  participantKey: string;
  targetQty?: number;
  industrialTargetQty?: number;
  commercialTargetQty?: number;
}

export function saveCompetitionTargets(
  db: Database.Database,
  competitionId: number,
  targets: CompetitionTargetInput[],
  user?: UserProfile
): void {
  const exists = db.prepare(`SELECT id FROM competitions WHERE id = ?`).get(competitionId);
  if (!exists) {
    throw new Error('المسابقة غير موجودة');
  }

  if (user && user.role !== 'admin') {
    if (user.role !== 'sector_manager') {
      throw new AuthorizationError('صلاحية تعديل أهداف المسابقات متاحة للأدمن ومدير القطاع أو الإدارة فقط');
    }
    const authSet = new Set(resolveAuthorizedSectors(user));
    for (const row of targets) {
      const key = String(row.participantKey || '').trim();
      if (!key) continue;
      const parts = key.split('::');
      const prefix = parts[0];
      const rawSec = parts[1];
      if (!['REP', 'SUP', 'SEC_MGR'].includes(prefix) || !rawSec) {
        throw new AuthorizationError('غير مصرح لك بتعديل هذا الهدف خارج نطاق صلاحياتك');
      }
      const canonSec = canonicalizeSectorName(rawSec);
      if (!canonSec || !authSet.has(canonSec)) {
        throw new AuthorizationError('غير مصرح لك بتعديل أهداف قطاع خارج نطاق صلاحياتك');
      }
    }
  }

  const now = new Date().toISOString();
  const tx = db.transaction(() => {
    const upsertStmt = db.prepare(
      `INSERT INTO competition_targets (
         competition_id, participant_key, target_qty, industrial_target_qty, commercial_target_qty
       )
       VALUES (?, ?, ?, ?, ?)
       ON CONFLICT(competition_id, participant_key)
       DO UPDATE SET
         target_qty = excluded.target_qty,
         industrial_target_qty = excluded.industrial_target_qty,
         commercial_target_qty = excluded.commercial_target_qty`
    );
    for (const row of targets) {
      const key = String(row.participantKey || '').trim();
      if (!key) continue;

      const hasSplit = row.industrialTargetQty !== undefined || row.commercialTargetQty !== undefined;
      if (hasSplit) {
        const indQty = Number(row.industrialTargetQty ?? 0);
        const comQty = Number(row.commercialTargetQty ?? 0);
        if (!Number.isFinite(indQty) || indQty < 0) {
          throw new Error(`قيمة هدف أصناف الصناعى غير صالحة للمشارك ${key}`);
        }
        if (!Number.isFinite(comQty) || comQty < 0) {
          throw new Error(`قيمة هدف الأصناف التجارى غير صالحة للمشارك ${key}`);
        }
        const cleanInd = roundQty(indQty);
        const cleanCom = roundQty(comQty);
        const total = roundQty(cleanInd + cleanCom);
        upsertStmt.run(competitionId, key, total, cleanInd, cleanCom);
      } else {
        const qty = Number(row.targetQty ?? 0);
        if (!Number.isFinite(qty) || qty < 0) {
          throw new Error(`قيمة الهدف الكمي غير صالحة للمشارك ${key}`);
        }
        upsertStmt.run(competitionId, key, roundQty(qty), 0, 0);
      }
    }
    db.prepare(`UPDATE competitions SET updated_at = ? WHERE id = ?`).run(now, competitionId);
  });
  tx();
}

export interface CompetitionFilterParams {
  sector?: string;
  startDate?: string;
  endDate?: string;
}

interface SplitBucket {
  ind: number;
  com: number;
  total: number;
}

const ZERO_SPLIT: SplitBucket = { ind: 0, com: 0, total: 0 };

function addSplitBucket(map: Map<string, SplitBucket>, key: string, ind: number, com: number, total: number): void {
  const b = map.get(key) ?? { ind: 0, com: 0, total: 0 };
  b.ind += ind;
  b.com += com;
  b.total += total;
  map.set(key, b);
}

function addItemBreakdownBucket(
  nestedMap: Map<string, Map<string, CompetitionParticipantItemBreakdown>>,
  bucketKey: string,
  sectorName: string,
  rule: { itemCode: string; itemName: string; equivalentFactor: number; itemGroup: 0 | 1 | 2; classAType: ClassAType },
  rawQty: number,
  stdQty: number
): void {
  let itemMap = nestedMap.get(bucketKey);
  if (!itemMap) {
    itemMap = new Map<string, CompetitionParticipantItemBreakdown>();
    nestedMap.set(bucketKey, itemMap);
  }
  const itemKey = `${sectorName}::${rule.itemCode}`;
  const existing = itemMap.get(itemKey);
  if (existing) {
    existing.rawQty += rawQty;
    existing.standardQty += stdQty;
  } else {
    itemMap.set(itemKey, {
      itemCode: rule.itemCode,
      itemName: rule.itemName,
      sectorName,
      itemGroup: rule.itemGroup,
      classAType: rule.classAType,
      equivalentFactor: rule.equivalentFactor,
      rawQty,
      standardQty: stdQty,
    });
  }
}

function mergeItemBreakdownMaps(
  target: Map<string, CompetitionParticipantItemBreakdown>,
  source?: Map<string, CompetitionParticipantItemBreakdown>
): void {
  if (!source) return;
  for (const [k, v] of source.entries()) {
    const existing = target.get(k);
    if (existing) {
      existing.rawQty += v.rawQty;
      existing.standardQty += v.standardQty;
    } else {
      target.set(k, { ...v });
    }
  }
}

function finalizeItemBreakdownList(
  map: Map<string, CompetitionParticipantItemBreakdown>
): CompetitionParticipantItemBreakdown[] {
  const list: CompetitionParticipantItemBreakdown[] = [];
  for (const v of map.values()) {
    const rQty = roundQty(v.rawQty);
    const sQty = roundQty(v.standardQty);
    if (Math.abs(rQty) < 0.0001 && Math.abs(sQty) < 0.0001) continue;
    list.push({
      ...v,
      rawQty: rQty,
      standardQty: sQty,
    });
  }
  list.sort((a, b) => {
    const diff = b.standardQty - a.standardQty;
    if (diff !== 0) return diff;
    return a.itemName.localeCompare(b.itemName, 'ar');
  });
  return list;
}

interface TargetSplit {
  ind: number;
  com: number;
  total: number;
}

export function getCompetitionAnalytics(
  db: Database.Database,
  user: UserProfile,
  competitionId: number | null,
  params: CompetitionFilterParams = {}
): CompetitionAnalyticsResponse {
  const competitions = listCompetitions(db);
  const catalogItems = getAvailableCatalogItems(db);
  const authorizedSectors = resolveAuthorizedSectors(user);
  const batchId = getActiveBatchId(db);

  const sectorSet = new Set<string>(user.role === 'admin' ? ORIGINAL_SECTORS : authorizedSectors);
  const activeDbSectorsSet = new Set<string>();
  if (batchId) {
    const batchSectors = db
      .prepare(`SELECT DISTINCT sector_name FROM sectors WHERE batch_id = ?`)
      .all(batchId) as Array<{ sector_name: string }>;
    for (const bs of batchSectors) {
      const canon = canonicalizeSectorName(bs.sector_name);
      if (!canon) continue;
      activeDbSectorsSet.add(canon);
      if (user.role === 'admin' || authorizedSectors.includes(canon)) {
        sectorSet.add(canon);
      }
    }
  }
  const availableSectors = [
    ...ORIGINAL_SECTORS.filter((s) => sectorSet.has(s)),
    ...Array.from(sectorSet).filter((s) => !(ORIGINAL_SECTORS as readonly string[]).includes(s)),
  ];

  const selectedComp =
    (competitionId ? competitions.find((c) => c.id === competitionId) : undefined) ??
    competitions[0] ??
    null;

  if (!selectedComp) {
    return {
      competition: null,
      competitions: [],
      catalogItems,
      participants: [],
      availableSectors,
      summary: {
        totalSelectedItems: 0,
        totalTeamMembers: 0,
        totalStandardSoldQty: 0,
        totalTargetQty: 0,
        overallAchievementPct: null,
        totalIndustrialSoldQty: 0,
        totalCommercialSoldQty: 0,
        totalIndustrialTargetQty: 0,
        totalCommercialTargetQty: 0,
        industrialAchievementPct: null,
        commercialAchievementPct: null,
      },
    };
  }

  if (!batchId) {
    return {
      competition: selectedComp,
      competitions,
      catalogItems,
      participants: [],
      availableSectors,
      summary: {
        totalSelectedItems: selectedComp.items.length,
        totalTeamMembers: 0,
        totalStandardSoldQty: 0,
        totalTargetQty: 0,
        overallAchievementPct: null,
        totalIndustrialSoldQty: 0,
        totalCommercialSoldQty: 0,
        totalIndustrialTargetQty: 0,
        totalCommercialTargetQty: 0,
        industrialAchievementPct: null,
        commercialAchievementPct: null,
      },
    };
  }

  const sectorFilter = parseSectorFilter(params.sector, canonicalizeSectorName);
  const selectedSectorSet = new Set(sectorFilter.sectors);

  const visibleSectors =
    sectorFilter.mode === 'UNLINKED'
      ? []
      : availableSectors.filter((sec) => {
          if (user.role !== 'admin' && !authorizedSectors.includes(sec)) return false;
          if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(sec)) return false;
          return true;
        });
  const visibleSectorsSet = new Set<string>(visibleSectors);

  const isSectorVisible = (sec: string): boolean => {
    if (!sec) return sectorFilter.mode === 'ALL';
    if (user.role !== 'admin' && !authorizedSectors.includes(sec)) return false;
    if (sectorFilter.mode === 'UNLINKED') return false;
    if (sectorFilter.mode === 'MULTI' && !selectedSectorSet.has(sec)) return false;
    return true;
  };

  // Load saved targets (split industrial + commercial + total)
  const targetRows = db
    .prepare(
      `SELECT participant_key, target_qty, COALESCE(industrial_target_qty, 0) AS industrial_target_qty, COALESCE(commercial_target_qty, 0) AS commercial_target_qty
       FROM competition_targets
       WHERE competition_id = ?`
    )
    .all(selectedComp.id) as Array<{
    participant_key: string;
    target_qty: number;
    industrial_target_qty: number;
    commercial_target_qty: number;
  }>;

  const savedTargetMap = new Map<string, TargetSplit>();
  for (const tr of targetRows) {
    const ind = roundQty(Number(tr.industrial_target_qty || 0));
    const com = roundQty(Number(tr.commercial_target_qty || 0));
    const total = ind > 0 || com > 0 ? roundQty(ind + com) : roundQty(Number(tr.target_qty || 0));
    savedTargetMap.set(tr.participant_key, { ind, com, total });
  }
  const getSavedTarget = (key: string, legacyKey?: string): TargetSplit => {
    return (
      savedTargetMap.get(key) ??
      (legacyKey ? savedTargetMap.get(legacyKey) : undefined) ?? { ind: 0, com: 0, total: 0 }
    );
  };

  // Load items catalog (`التصنيف A` -> category_name, plus sector-specific categories)
  const itemRows = db
    .prepare(
      `SELECT
        item_code,
        COALESCE(item_name, '') AS item_name,
        COALESCE(category_name, '') AS category_name,
        COALESCE(chains_category, '') AS chains_category,
        COALESCE(army_category, '') AS army_category,
        COALESCE(top_retail_category, '') AS top_retail_category
       FROM items
       WHERE batch_id = ?`
    )
    .all(batchId) as Array<{
    item_code: string;
    item_name: string;
    category_name: string;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
  }>;

  interface ItemMeta {
    itemName: string;
    categoryName: string;
    classAType: ClassAType;
    chainsCategory: string;
    armyCategory: string;
    topRetailCategory: string;
  }
  const itemByExact = new Map<string, ItemMeta>();
  const itemByTrimmed = new Map<string, ItemMeta>();
  for (const it of itemRows) {
    const exact = normalizeCode(it.item_code);
    if (!exact) continue;
    const cleanChains = it.chains_category.replace(/\s+/g, ' ').trim();
    const cleanArmy = it.army_category.replace(/\s+/g, ' ').trim();
    const cleanTopRetail = it.top_retail_category.replace(/\s+/g, ' ').trim();
    const meta: ItemMeta = {
      itemName: (it.item_name || exact).trim(),
      categoryName: (it.category_name || '').trim(),
      classAType: classifyClassA(it.category_name),
      chainsCategory: cleanChains,
      armyCategory: cleanArmy,
      topRetailCategory: cleanTopRetail,
    };
    if (!itemByExact.has(exact)) itemByExact.set(exact, meta);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !itemByTrimmed.has(trimmed)) itemByTrimmed.set(trimmed, meta);
  }

  // Precompute defined categories per sector
  const sectorCategoriesMap = new Map<string, Map<string, string>>();
  for (const sec of ORIGINAL_SECTORS) {
    const catMap = new Map<string, string>();
    for (const meta of itemByExact.values()) {
      const rawCat = getItemCategoryForSector(meta, sec).trim();
      if (rawCat) {
        const norm = normalizeCategoryText(rawCat);
        if (norm && !catMap.has(norm)) {
          catMap.set(norm, rawCat.replace(/\s+/g, ' ').trim());
        }
      }
    }
    sectorCategoriesMap.set(sec, catMap);
  }

  // Load hierarchy metadata from active batch (strictly sector-aware; latest id wins)
  const repRows = db
    .prepare(
      `SELECT rep_code, rep_name, COALESCE(sector_name, '') AS sector_name, COALESCE(supervisor_name, '') AS supervisor_name, rep_status
       FROM sales_reps
       WHERE batch_id = ?
       ORDER BY id DESC`
    )
    .all(batchId) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string;
    supervisor_name: string;
    rep_status: string | null;
  }>;

  const hasExplicitRepStatusColumn = repRows.some(
    (r) => r.rep_status !== null && r.rep_status !== undefined
  );
  const latestRepStatusBySecCode = new Map<string, string | null>();
  const latestRepStatusByCode = new Map<string, string | null>();

  const repBySecExact = new Map<string, (typeof repRows)[number]>();
  const repBySecTrimmed = new Map<string, (typeof repRows)[number]>();
  const repByExact = new Map<string, (typeof repRows)[number]>();
  const repByTrimmed = new Map<string, (typeof repRows)[number]>();
  const repByNormName = new Map<string, (typeof repRows)[number]>();
  const repBySecNormName = new Map<string, (typeof repRows)[number]>();

  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const exact = normalizeCode(r.rep_code);
    const trimmed = stripLeadingZeros(exact);
    const canonCode = canonicalCompareCode(r.rep_code);
    if (canonCode) {
      if (sec && !latestRepStatusBySecCode.has(`${sec}::${canonCode}`)) {
        latestRepStatusBySecCode.set(`${sec}::${canonCode}`, r.rep_status ?? null);
      }
      if (!latestRepStatusByCode.has(canonCode)) {
        latestRepStatusByCode.set(canonCode, r.rep_status ?? null);
      }
    }
    if (exact) {
      if (sec) {
        if (!repBySecExact.has(`${sec}::${exact}`)) repBySecExact.set(`${sec}::${exact}`, r);
        if (trimmed && !repBySecTrimmed.has(`${sec}::${trimmed}`)) repBySecTrimmed.set(`${sec}::${trimmed}`, r);
      }
      if (!repByExact.has(exact)) repByExact.set(exact, r);
      if (trimmed && !repByTrimmed.has(trimmed)) repByTrimmed.set(trimmed, r);
    }
    const normName = normalizeArabic(r.rep_name);
    if (normName) {
      if (sec && !repBySecNormName.has(`${sec}::${normName}`)) repBySecNormName.set(`${sec}::${normName}`, r);
      if (!repByNormName.has(normName)) repByNormName.set(normName, r);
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
    .all(batchId) as Array<{
    chain_code: string;
    chain_name: string;
    department_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;

  const chainByExact = new Map<string, (typeof chainRows)[number]>();
  const chainByTrimmed = new Map<string, (typeof chainRows)[number]>();
  const chainByNormName = new Map<string, (typeof chainRows)[number]>();
  const chainSupExists = new Set<string>(); // `${sec}::${supNorm}`
  const chainSectorsBySupNorm = new Map<string, Set<string>>();
  const supervisorSectorLookup = new Map<string, string>();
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
      chainSupExists.add(`${sec}::${supNorm}`);
      const secSet = chainSectorsBySupNorm.get(supNorm) ?? new Set<string>();
      secSet.add(sec);
      chainSectorsBySupNorm.set(supNorm, secSet);
      if (!supervisorSectorLookup.has(supNorm)) supervisorSectorLookup.set(supNorm, sec);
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

  const periodIdx = loadEntityPeriodIndex(db, batchId);
  for (const h of periodIdx.entries) {
    if (h.entityType !== 'chain') continue;
    const sec = canonicalizeSectorName(h.sectorName);
    if (!sec) continue;
    const supClean = (h.supervisorName || '').trim();
    const supNorm = normalizeArabic(supClean);
    if (supNorm && supClean !== 'غير محدد') {
      chainSupExists.add(`${sec}::${supNorm}`);
      const secSet = chainSectorsBySupNorm.get(supNorm) ?? new Set<string>();
      secSet.add(sec);
      chainSectorsBySupNorm.set(supNorm, secSet);
      if (!supervisorSectorLookup.has(supNorm)) supervisorSectorLookup.set(supNorm, sec);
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

  const rawBranchRows = db
    .prepare(
      `SELECT
        COALESCE(branch_code, '') AS branch_code,
        sector_name,
        COALESCE(chain_code, '') AS chain_code,
        COALESCE(chain_name, '') AS chain_name,
        COALESCE(rep_code, '') AS rep_code,
        COALESCE(supervisor_name, '') AS supervisor_name,
        COALESCE(period_key, '') AS period_key
       FROM branches
       WHERE batch_id = ?`
    )
    .all(batchId) as Array<{
    branch_code: string;
    sector_name: string;
    chain_code: string;
    chain_name: string;
    rep_code: string;
    supervisor_name: string;
    period_key: string;
  }>;

  const compScopeEndMonth =
    params.endDate && /^\d{4}-\d{2}/.test(params.endDate.trim()) ? params.endDate.trim().slice(0, 7) : '';
  const pickedCompBranchesMap = new Map<string, (typeof rawBranchRows)[number]>();
  const branchRowsWithoutCode: Array<(typeof rawBranchRows)[number]> = [];
  for (const b of rawBranchRows) {
    const normB = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    const canonB = canonicalCompareCode(normB);
    const sec = canonicalizeSectorName(b.sector_name);
    if (!canonB) {
      branchRowsWithoutCode.push(b);
      continue;
    }
    const key = `${canonB}::${sec}`;
    const existing = pickedCompBranchesMap.get(key);
    if (!existing) {
      pickedCompBranchesMap.set(key, b);
    } else {
      const pCur = String(b.period_key || '').trim();
      const pOld = String(existing.period_key || '').trim();
      const curInScope = !compScopeEndMonth || !pCur || pCur <= compScopeEndMonth;
      const oldInScope = !compScopeEndMonth || !pOld || pOld <= compScopeEndMonth;
      if ((curInScope && !oldInScope) || (curInScope === oldInScope && pCur >= pOld)) {
        pickedCompBranchesMap.set(key, b);
      }
    }
  }
  const branchRows = [...Array.from(pickedCompBranchesMap.values()), ...branchRowsWithoutCode].sort((a, b) =>
    String(b.period_key || '').trim().localeCompare(String(a.period_key || '').trim())
  );

  const compBranchBySecExact = new Map<string, (typeof rawBranchRows)[number]>();
  const compBranchBySecTrimmed = new Map<string, (typeof rawBranchRows)[number]>();
  const compBranchByExact = new Map<string, (typeof rawBranchRows)[number]>();
  const compBranchByTrimmed = new Map<string, (typeof rawBranchRows)[number]>();
  const branchSupRepsMap = new Map<string, Set<string>>();
  const branchSupByRepMap = new Map<string, string>();
  // Detect distinct (chain_code / normalized chain_name / branch_code) -> Set<normalizedSupervisorName>
  // from `branches` (`تعريف الفروع و الاهداف`).
  // Multiple branches under the same chain & supervisor collapse to size === 1 (zero double counting).
  // Chains/branches assigned to >1 distinct supervisor have size > 1 and are flagged as shared/conflicting.
  const branchSupsBySecCode = new Map<string, Set<string>>();
  const chainCodeSupsBySec = new Map<string, Set<string>>();
  const chainNameSupsBySec = new Map<string, Set<string>>();
  for (const b of rawBranchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    if (!sec || !isMeaningfulSupervisorName(b.supervisor_name)) continue;
    const supNorm = normalizeArabicName(b.supervisor_name);

    const canonB = canonicalCompareCode(normalizeCode(b.branch_code) || String(b.branch_code || '').trim());
    if (canonB) {
      const k = `${sec}::${canonB}`;
      const set = branchSupsBySecCode.get(k) ?? new Set<string>();
      set.add(supNorm);
      branchSupsBySecCode.set(k, set);
    }

    const canonChainCode = canonicalCompareCode(normalizeCode(b.chain_code) || String(b.chain_code || '').trim());
    if (canonChainCode) {
      const ck = `${sec}::${canonChainCode}`;
      const cSet = chainCodeSupsBySec.get(ck) ?? new Set<string>();
      cSet.add(supNorm);
      chainCodeSupsBySec.set(ck, cSet);
    }

    const normChainName = normalizeArabicName(b.chain_name);
    if (normChainName) {
      const nk = `${sec}::${normChainName}`;
      const nSet = chainNameSupsBySec.get(nk) ?? new Set<string>();
      nSet.add(supNorm);
      chainNameSupsBySec.set(nk, nSet);
    }
  }
  const supDefinedBranchSets = new Map<string, Set<string>>(); // `${sec}::${supNorm}` -> unique assigned branch codes
  for (const b of branchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    const exactB = normalizeCode(b.branch_code) || String(b.branch_code || '').trim();
    const canonB = canonicalCompareCode(exactB);
    if (exactB) {
      const trimB = stripLeadingZeros(exactB);
      if (!compBranchByExact.has(exactB)) compBranchByExact.set(exactB, b);
      if (trimB && !compBranchByTrimmed.has(trimB)) compBranchByTrimmed.set(trimB, b);
      if (sec) {
        if (!compBranchBySecExact.has(`${sec}::${exactB}`)) compBranchBySecExact.set(`${sec}::${exactB}`, b);
        if (trimB && !compBranchBySecTrimmed.has(`${sec}::${trimB}`)) {
          compBranchBySecTrimmed.set(`${sec}::${trimB}`, b);
        }
      }
    }
    const supClean = b.supervisor_name.trim();
    const supNorm = normalizeArabicName(supClean);
    const repDef = resolveRep(b.rep_code, sec);
    const repKey = normalizeCode(repDef?.rep_code || b.rep_code);
    if (sec && supNorm && supClean !== 'غير محدد') {
      const k = `${sec}::${supNorm}`;
      if (canonB && (branchSupsBySecCode.get(`${sec}::${canonB}`)?.size ?? 0) === 1) {
        const bSet = supDefinedBranchSets.get(k) ?? new Set<string>();
        bSet.add(canonB);
        supDefinedBranchSets.set(k, bSet);
      }
      const set = branchSupRepsMap.get(k) ?? new Set<string>();
      if (repKey) {
        set.add(repKey);
        if (!branchSupByRepMap.has(`${sec}::${repKey}`)) {
          branchSupByRepMap.set(`${sec}::${repKey}`, supClean);
        }
      }
      branchSupRepsMap.set(k, set);
    }
  }

  const repSupRepsMap = new Map<string, Set<string>>();
  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const supClean = r.supervisor_name.trim();
    const supNorm = normalizeArabic(supClean);
    const repKey = normalizeCode(r.rep_code);
    if (sec && supNorm && supClean !== 'غير محدد') {
      if (!supervisorSectorLookup.has(supNorm)) supervisorSectorLookup.set(supNorm, sec);
      if (repKey) {
        const k = `${sec}::${supNorm}`;
        const set = repSupRepsMap.get(k) ?? new Set<string>();
        set.add(repKey);
        repSupRepsMap.set(k, set);
      }
    }
  }

  for (const b of branchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    const supClean = b.supervisor_name.trim();
    const supNorm = normalizeArabic(supClean);
    if (sec && supNorm && supClean !== 'غير محدد' && !supervisorSectorLookup.has(supNorm)) {
      supervisorSectorLookup.set(supNorm, sec);
    }
  }

  // Load roster + assigned categories from `category_targets`
  const catTargetRoles = db
    .prepare(
      `SELECT DISTINCT sector_name, job_title, employee_code, employee_name, COALESCE(category_name, '') AS category_name
       FROM category_targets
       WHERE batch_id = ?`
    )
    .all(batchId) as Array<{
    sector_name: string;
    job_title: string;
    employee_code: string;
    employee_name: string;
    category_name: string;
  }>;

  // Track explicit supervisor sector assignments from `category_targets` so stale cross-sector branch rows never overwrite them
  const preCatTargetSectorsBySupNorm = new Map<string, Set<string>>();
  for (const ct of catTargetRoles) {
    if (isSalesRepJobTitle(ct.job_title) || isDepartmentManagerJobTitle(ct.job_title) || !isSupervisorJobTitle(ct.job_title)) {
      continue;
    }
    const cleanName = ct.employee_name.trim() || normalizeCode(ct.employee_code);
    const normName = normalizeArabic(cleanName);
    const explicitSec = ct.sector_name ? canonicalizeSectorName(ct.sector_name) : '';
    if (explicitSec && normName && cleanName !== 'غير محدد') {
      const set = preCatTargetSectorsBySupNorm.get(normName) ?? new Set<string>();
      set.add(explicitSec);
      preCatTargetSectorsBySupNorm.set(normName, set);
    }
  }

  // Build per-sector item equivalent factor lookup (with legacy sector='' fallback only for unconfigured sectors)
  interface SectorCompItemRule {
    sector: string;
    itemCode: string;
    itemName: string;
    equivalentFactor: number;
    itemGroup: 0 | 1 | 2;
    classAType: ClassAType;
  }
  const factorBySectorExact = new Map<string, SectorCompItemRule>();
  const factorBySectorTrimmed = new Map<string, SectorCompItemRule>();
  const sectorsWithExplicitItems = new Set<string>();
  const legacyFactorByExact = new Map<string, SectorCompItemRule>();
  const legacyFactorByTrimmed = new Map<string, SectorCompItemRule>();

  for (const ci of selectedComp.items) {
    const exact = normalizeCode(ci.itemCode);
    if (!exact) continue;
    const trimmed = stripLeadingZeros(exact);
    const itemMeta = itemByExact.get(exact) ?? (trimmed ? itemByTrimmed.get(trimmed) : undefined);
    const sec = normalizeCompetitionItemSector(ci.sector);
    const rule: SectorCompItemRule = {
      sector: sec,
      itemCode: exact,
      itemName: itemMeta?.itemName || ci.itemName || exact,
      equivalentFactor: Number(ci.equivalentFactor),
      itemGroup: normalizeCompetitionItemGroup(ci.itemGroup),
      classAType: itemMeta?.classAType ?? ci.classAType ?? 'other',
    };
    if (sec) {
      sectorsWithExplicitItems.add(sec);
      factorBySectorExact.set(`${sec}::${exact}`, rule);
      if (trimmed && !factorBySectorTrimmed.has(`${sec}::${trimmed}`)) {
        factorBySectorTrimmed.set(`${sec}::${trimmed}`, rule);
      }
    } else {
      legacyFactorByExact.set(exact, rule);
      if (trimmed && !legacyFactorByTrimmed.has(trimmed)) {
        legacyFactorByTrimmed.set(trimmed, rule);
      }
    }
  }

  const resolveCompItemRule = (sec: string, rawItem: string): SectorCompItemRule | undefined => {
    if (!sec || !rawItem) return undefined;
    const trimmed = stripLeadingZeros(rawItem);
    const explicit =
      factorBySectorExact.get(`${sec}::${rawItem}`) ??
      (trimmed ? factorBySectorTrimmed.get(`${sec}::${trimmed}`) : undefined);
    if (explicit) return explicit;
    if (sectorsWithExplicitItems.has(sec)) return undefined;
    return legacyFactorByExact.get(rawItem) ?? (trimmed ? legacyFactorByTrimmed.get(trimmed) : undefined);
  };

  // Query Zsales_Price (2) (`source_type = 'ZSALES'`) within authorized sectors and date range
  const salesConds: string[] = [`sr.batch_id = ?`, `sr.source_type = 'ZSALES'`];
  const salesArgs: unknown[] = [batchId];
  if (user.role !== 'admin') {
    if (authorizedSectors.length === 0) {
      salesConds.push(`1 = 0`);
    } else {
      salesConds.push(`sr.resolved_sector IN (${authorizedSectors.map(() => '?').join(', ')})`);
      salesArgs.push(...authorizedSectors);
    }
  }
  if (params.startDate) {
    salesConds.push(`sr.billing_date >= ?`);
    salesArgs.push(params.startDate);
  }
  if (params.endDate) {
    salesConds.push(`sr.billing_date <= ?`);
    salesArgs.push(params.endDate);
  }

  const zsalesRows = db
    .prepare(
      `SELECT
        COALESCE(sr.resolved_sector, '') AS sector_name,
        COALESCE(sr.billing_date, '') AS billing_date,
        COALESCE(sr.resolved_branch_code, sr.sold_to_code, '') AS branch_code,
        COALESCE(sr.payer_code, '') AS payer_code,
        COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), '') AS chain_name,
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, '') AS rep_code,
        COALESCE(NULLIF(sr.resolved_rep_name, ''), '') AS rep_name,
        COALESCE(sr.item_code, '') AS item_code,
        COALESCE(SUM(sr.quantity), 0) AS qty
       FROM sales_records sr
       WHERE ${salesConds.join(' AND ')}
       GROUP BY sr.resolved_sector, COALESCE(sr.billing_date, ''), COALESCE(sr.resolved_branch_code, sr.sold_to_code, ''), sr.payer_code, COALESCE(NULLIF(sr.resolved_chain_name, ''), NULLIF(sr.payer_name, ''), ''), COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, ''), COALESCE(NULLIF(sr.resolved_rep_name, ''), ''), sr.item_code`
    )
    .all(...salesArgs) as Array<{
    sector_name: string;
    billing_date: string;
    branch_code: string;
    payer_code: string;
    chain_name: string;
    rep_code: string;
    rep_name: string;
    item_code: string;
    qty: number;
  }>;

  const sectorSplitMap = new Map<string, SplitBucket>(); // sec
  const sectorCatSplitMap = new Map<string, SplitBucket>(); // `${sec}::${normSectorCat}`
  const deptCatSplitMap = new Map<string, SplitBucket>(); // `${sec}::${deptNorm}::${normSectorCat}`
  const chainCatSplitMap = new Map<string, SplitBucket>(); // `${sec}::${chainNorm}::${normSectorCat}`
  const repSplitMap = new Map<string, SplitBucket>(); // `${sec}::${repKey}`
  const repCatSplitMap = new Map<string, SplitBucket>(); // `${sec}::${repKey}::${normSectorCat}`
  const supSplitMap = new Map<string, SplitBucket>(); // `${sec}::${supNorm}`
  const supCatSplitMap = new Map<string, SplitBucket>(); // `${sec}::${supNorm}::${normSectorCat}`
  const branchSupSplitMap = new Map<string, SplitBucket>(); // `${sec}::${branchSupNorm}` (strictly branch-assigned, no chain/rep fallback)
  const sectorClassSplitMap = new Map<string, SplitBucket>(); // `${sec}::industrial` | `${sec}::commercial`

  const sectorItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const sectorCatItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const deptCatItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const chainCatItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const repItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const repCatItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const supItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const supCatItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const branchSupItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();
  const sectorClassItemsMap = new Map<string, Map<string, CompetitionParticipantItemBreakdown>>();

  const activeRepsBySector = new Map<string, Map<string, { repCode: string; repName: string }>>();
  const DIRECT_SUPPLY_CANON = 'التوريد المباشر';
  const CENTRAL_SUPPLY_CANON = 'التوريد المركزي';
  const rawTotalBySector = new Map<string, number>();
  const sharedBranchCodesSet = new Set<string>();
  const unlinkedBranchCodesSet = new Set<string>();
  let sharedRecordCount = 0;
  let unlinkedRecordCount = 0;
  let sharedStandardQty = 0;
  let sharedIndustrialQty = 0;
  let sharedCommercialQty = 0;
  let unlinkedStandardQty = 0;
  let unlinkedIndustrialQty = 0;
  let unlinkedCommercialQty = 0;
  let centralSupplyUnclassifiedQty = 0;
  let centralSupplyUnclassifiedCount = 0;
  let directSupplyUnclassifiedQty = 0;
  let directSupplyUnclassifiedCount = 0;
  let directIndRawMatchCount = 0;
  let directIndNormMatchCount = 0;
  let directComRawMatchCount = 0;
  let directComNormMatchCount = 0;

  for (const r of zsalesRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    if (!sec) continue;
    const bDate = (r.billing_date || '').trim();
    const mKey = /^\d{4}-\d{2}/.test(bDate) ? bDate.slice(0, 7) : 'UNSPECIFIED';
    const rawItem = normalizeCode(r.item_code);
    const compRule = resolveCompItemRule(sec, rawItem);

    const rawPeriodBranch = r.branch_code ? periodIdx.resolveByPeriodOnly('branch', r.branch_code, '', mKey, bDate) : undefined;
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

    const rawRep = normalizeCode(r.rep_code);
    const rawPeriodRep = rawRep ? periodIdx.resolveByPeriodOnly('rep', rawRep, r.rep_name, mKey, bDate) : undefined;
    const effPeriodRep =
      rawPeriodRep && (!rawPeriodRep.sectorName || canonicalizeSectorName(rawPeriodRep.sectorName) === sec)
        ? rawPeriodRep
        : undefined;
    const repDef = rawRep ? resolveRep(rawRep, sec) : undefined;
    const repKey = repDef ? normalizeCode(repDef.rep_code) : rawRep;
    if (repKey) {
      const secReps = activeRepsBySector.get(sec) ?? new Map<string, { repCode: string; repName: string }>();
      if (!secReps.has(repKey)) {
        secReps.set(repKey, {
          repCode: repKey,
          repName: (effPeriodRep?.repName || effPeriodRep?.entityName || repDef?.rep_name || r.rep_name || repKey).trim(),
        });
      }
      activeRepsBySector.set(sec, secReps);
    }

    if (!compRule) continue; // Item not in this sector's competition
    const rawQty = Number(r.qty || 0);
    const stdQty = rawQty * compRule.equivalentFactor;
    const itemMeta = rawItem
      ? itemByExact.get(rawItem) ?? itemByTrimmed.get(stripLeadingZeros(rawItem))
      : undefined;
    const classAType = itemMeta?.classAType ?? compRule.classAType ?? 'other';
    const effectiveGroup: 0 | 1 | 2 =
      compRule.itemGroup === 1 || compRule.itemGroup === 2
        ? compRule.itemGroup
        : classAType === 'industrial'
          ? 1
          : classAType === 'commercial'
            ? 2
            : 0;
    const indAdd = effectiveGroup === 1 ? stdQty : 0;
    const comAdd = effectiveGroup === 2 ? stdQty : 0;
    const rawSectorCat = itemMeta ? getItemCategoryForSector(itemMeta, sec).trim() : '';
    const normSectorCat = rawSectorCat ? normalizeCategoryText(rawSectorCat) : UNCLASSIFIED_CAT_NORM;
    const breakdownRule = {
      itemCode: compRule.itemCode,
      itemName: compRule.itemName,
      equivalentFactor: compRule.equivalentFactor,
      itemGroup: effectiveGroup,
      classAType,
    };

    addSplitBucket(sectorSplitMap, sec, indAdd, comAdd, stdQty);
    addSplitBucket(sectorCatSplitMap, `${sec}::${normSectorCat}`, indAdd, comAdd, stdQty);
    rawTotalBySector.set(sec, (rawTotalBySector.get(sec) ?? 0) + stdQty);

    addItemBreakdownBucket(sectorItemsMap, sec, sec, breakdownRule, rawQty, stdQty);
    addItemBreakdownBucket(sectorCatItemsMap, `${sec}::${normSectorCat}`, sec, breakdownRule, rawQty, stdQty);

    // Mutually-exclusive pre-aggregation classification (zero overlap, zero silent drop)
    const itemClsInput = {
      chainsCategory: itemMeta?.chainsCategory,
      categoryName: itemMeta?.categoryName,
      classAType,
    };
    const exclusiveClass = classifySupervisorItemClassExclusive(itemClsInput);
    if (sec === DIRECT_SUPPLY_CANON) {
      const rawChainsText = itemMeta?.chainsCategory || '';
      const rawCatText = itemMeta?.categoryName || '';
      if (rawChainsText.includes('صناعي') || rawCatText.includes('صناعي')) {
        directIndRawMatchCount += 1;
      }
      if (rawChainsText.includes('تجاري') || rawCatText.includes('تجاري')) {
        directComRawMatchCount += 1;
      }
      if (exclusiveClass === 'industrial') {
        directIndNormMatchCount += 1;
      } else if (exclusiveClass === 'commercial') {
        directComNormMatchCount += 1;
      }
    }
    if (exclusiveClass === 'industrial') {
      addSplitBucket(sectorClassSplitMap, `${sec}::industrial`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(sectorClassItemsMap, `${sec}::industrial`, sec, breakdownRule, rawQty, stdQty);
    } else if (exclusiveClass === 'commercial') {
      addSplitBucket(sectorClassSplitMap, `${sec}::commercial`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(sectorClassItemsMap, `${sec}::commercial`, sec, breakdownRule, rawQty, stdQty);
    } else if (sec === CENTRAL_SUPPLY_CANON) {
      centralSupplyUnclassifiedQty += stdQty;
      centralSupplyUnclassifiedCount += 1;
    } else if (sec === DIRECT_SUPPLY_CANON) {
      directSupplyUnclassifiedQty += stdQty;
      directSupplyUnclassifiedCount += 1;
    }

    if (repKey) {
      addSplitBucket(repSplitMap, `${sec}::${repKey}`, indAdd, comAdd, stdQty);
      addSplitBucket(repCatSplitMap, `${sec}::${repKey}::${normSectorCat}`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(repItemsMap, `${sec}::${repKey}`, sec, breakdownRule, rawQty, stdQty);
      addItemBreakdownBucket(repCatItemsMap, `${sec}::${repKey}::${normSectorCat}`, sec, breakdownRule, rawQty, stdQty);
    }

    const normPayer = normalizeCode(r.payer_code);
    const chainDef =
      (normPayer ? chainByExact.get(normPayer) ?? chainByTrimmed.get(stripLeadingZeros(normPayer)) : undefined) ??
      (r.chain_name ? chainByNormName.get(normalizeArabic(r.chain_name)) : undefined);
    const normBranchCode = normalizeCode(r.branch_code) || String(r.branch_code || '').trim();
    const trimBranchCode = stripLeadingZeros(normBranchCode);
    const branchDef = normBranchCode
      ? compBranchBySecExact.get(`${sec}::${normBranchCode}`) ??
        (trimBranchCode ? compBranchBySecTrimmed.get(`${sec}::${trimBranchCode}`) : undefined) ??
        compBranchByExact.get(normBranchCode) ??
        (trimBranchCode ? compBranchByTrimmed.get(trimBranchCode) : undefined)
      : undefined;
    const isSupConsistentWithSector = (name: string): boolean => {
      const clean = name.trim();
      if (!clean || clean === 'غير محدد') return false;
      const supN = normalizeArabic(clean);
      const ctSecs = preCatTargetSectorsBySupNorm.get(supN);
      return !ctSecs || ctSecs.has(sec);
    };
    const rawBranchSup =
      (effPeriodBranch?.supervisorName && isSupConsistentWithSector(effPeriodBranch.supervisorName)
        ? effPeriodBranch.supervisorName
        : '') ||
      (branchDef &&
      (!branchDef.sector_name || canonicalizeSectorName(branchDef.sector_name) === sec) &&
      isSupConsistentWithSector(branchDef.supervisor_name)
        ? branchDef.supervisor_name
        : '');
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
      rawBranchSup ||
      rawChainSup ||
      rawRepSup ||
      (repKey ? branchSupByRepMap.get(`${sec}::${repKey}`) || '' : '') ||
      (chainDef?.supervisor_name && chainDef.supervisor_name.trim() !== 'غير محدد' ? chainDef.supervisor_name : '');
    const canonBranchCode = canonicalCompareCode(normBranchCode);
    const branchAssignedSups = canonBranchCode ? branchSupsBySecCode.get(`${sec}::${canonBranchCode}`) : undefined;
    const isSharedBranch = Boolean(branchAssignedSups && branchAssignedSups.size > 1);
    const branchSupNorm =
      !isSharedBranch && isMeaningfulSupervisorName(rawBranchSup) ? normalizeArabicName(rawBranchSup) : '';

    if (sec === DIRECT_SUPPLY_CANON) {
      // Priority for Zsales_Price (which lacks VF05N branch codes):
      // 1. كود الادارة (`payer_code` -> `branches.chain_code`, canonicalized)
      // 2. اسم الادارة المطبّع (`chain_name` -> `branches.chain_name`, normalized via `normalizeArabicName`)
      // 3. كود الفرع (`branch_code`, only if present and chain didn't match)
      const canonChainCode = canonicalCompareCode(normPayer);
      const normChainNameKey = normalizeArabicName(r.chain_name || effPeriodChain?.chainName || chainDef?.chain_name || '');
      const chainCodeMatch = canonChainCode ? chainCodeSupsBySec.get(`${sec}::${canonChainCode}`) : undefined;
      const chainNameMatch =
        !chainCodeMatch && normChainNameKey ? chainNameSupsBySec.get(`${sec}::${normChainNameKey}`) : undefined;
      const fallbackBranchMatch = !chainCodeMatch && !chainNameMatch ? branchAssignedSups : undefined;
      const directMatchedSups = chainCodeMatch ?? chainNameMatch ?? fallbackBranchMatch;
      const entityLabel =
        (chainCodeMatch ? normPayer || canonChainCode : '') ||
        (chainNameMatch ? (r.chain_name || effPeriodChain?.chainName || '').trim() : '') ||
        normBranchCode ||
        normPayer ||
        normChainNameKey ||
        '(بدون كود إدارة)';

      if (directMatchedSups && directMatchedSups.size > 1) {
        sharedBranchCodesSet.add(entityLabel);
        sharedRecordCount += 1;
        sharedStandardQty += stdQty;
        sharedIndustrialQty += indAdd;
        sharedCommercialQty += comAdd;
      } else if (directMatchedSups && directMatchedSups.size === 1) {
        const [directSupNorm] = directMatchedSups;
        addSplitBucket(branchSupSplitMap, `${sec}::${directSupNorm}`, indAdd, comAdd, stdQty);
        addItemBreakdownBucket(branchSupItemsMap, `${sec}::${directSupNorm}`, sec, breakdownRule, rawQty, stdQty);
      } else {
        unlinkedBranchCodesSet.add(entityLabel);
        unlinkedRecordCount += 1;
        unlinkedStandardQty += stdQty;
        unlinkedIndustrialQty += indAdd;
        unlinkedCommercialQty += comAdd;
      }
    } else if (branchSupNorm) {
      addSplitBucket(branchSupSplitMap, `${sec}::${branchSupNorm}`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(branchSupItemsMap, `${sec}::${branchSupNorm}`, sec, breakdownRule, rawQty, stdQty);
    }
    const supNorm = normalizeArabicName(resolvedSupName);
    if (supNorm) {
      addSplitBucket(supSplitMap, `${sec}::${supNorm}`, indAdd, comAdd, stdQty);
      addSplitBucket(supCatSplitMap, `${sec}::${supNorm}::${normSectorCat}`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(supItemsMap, `${sec}::${supNorm}`, sec, breakdownRule, rawQty, stdQty);
      addItemBreakdownBucket(supCatItemsMap, `${sec}::${supNorm}::${normSectorCat}`, sec, breakdownRule, rawQty, stdQty);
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
      addSplitBucket(deptCatSplitMap, `${sec}::${deptNorm}::${normSectorCat}`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(deptCatItemsMap, `${sec}::${deptNorm}::${normSectorCat}`, sec, breakdownRule, rawQty, stdQty);
    }
    const effChainName = effPeriodChain?.chainName || effPeriodBranch?.chainName || chainDef?.chain_name || r.chain_name || '';
    const chainNorm = normalizeArabic(effChainName);
    if (chainNorm) {
      addSplitBucket(chainCatSplitMap, `${sec}::${chainNorm}::${normSectorCat}`, indAdd, comAdd, stdQty);
      addItemBreakdownBucket(chainCatItemsMap, `${sec}::${chainNorm}::${normSectorCat}`, sec, breakdownRule, rawQty, stdQty);
    }
  }

  // ==================== BUILD TEAM HIERARCHY & PARTICIPANT LIST ====================
  // Note: Compute all authorized-sector subordinates first so `مدير إدارة` auto-rollup works even when filtered to one managed sector.
  const authSet = new Set(user.role === 'admin' ? availableSectors : authorizedSectors);

  // A. Sales Reps across all authorized sectors
  //    Sales Reps are NOT restricted by `category_targets` — every rep sees 100% of their actual competition sales split by Class A (`صناعى` / `تجارى`).
  interface InternalRep {
    participantKey: string;
    employeeCode: string;
    employeeName: string;
    sectorName: string;
    target: TargetSplit;
    sold: SplitBucket;
    achievedItems: CompetitionParticipantItemBreakdown[];
  }
  const allAuthReps: InternalRep[] = [];
  const repSeenBySec = new Set<string>();
  const repNormNamesBySec = new Map<string, Set<string>>();
  const markRepSeen = (sec: string, rk: string, name: string) => {
    repSeenBySec.add(`${sec}::${rk}`);
    const normName = normalizeArabic(name);
    if (normName) {
      const nSet = repNormNamesBySec.get(sec) ?? new Set<string>();
      nSet.add(normName);
      repNormNamesBySec.set(sec, nSet);
    }
  };

  const hasActiveRepRoster = repRows.length > 0;
  const isSectorActiveInBatch = (sec: string): boolean =>
    activeDbSectorsSet.size === 0 || activeDbSectorsSet.has(sec);
  const findRosterRepInSector = (sec: string, rk: string): (typeof repRows)[number] | undefined => {
    const exact = normalizeCode(rk);
    if (!exact) return undefined;
    const trimmed = stripLeadingZeros(exact);
    return (
      repBySecExact.get(`${sec}::${exact}`) ??
      (trimmed ? repBySecTrimmed.get(`${sec}::${trimmed}`) : undefined)
    );
  };
  const excludedInactiveRepKeysBySec = new Map<string, Set<string>>();
  const excludedUnknownStatusRepKeysBySec = new Map<string, Set<string>>();
  const excludedUnlistedRepKeysBySec = new Map<string, Set<string>>();
  const recordExcludedRep = (
    bucket: Map<string, Set<string>>,
    sec: string,
    rk: string
  ) => {
    if (!sec || !rk) return;
    const key = canonicalCompareCode(rk) || rk;
    const set = bucket.get(sec) ?? new Set<string>();
    set.add(key);
    bucket.set(sec, set);
  };
  const resolveCanonicalRepStatus = (
    sec: string,
    rk: string
  ): { found: boolean; status: string | null } => {
    const canonCode = canonicalCompareCode(rk);
    if (canonCode) {
      if (sec && latestRepStatusBySecCode.has(`${sec}::${canonCode}`)) {
        return { found: true, status: latestRepStatusBySecCode.get(`${sec}::${canonCode}`) ?? null };
      }
      if (latestRepStatusByCode.has(canonCode)) {
        return { found: true, status: latestRepStatusByCode.get(canonCode) ?? null };
      }
    }
    return { found: false, status: null };
  };
  const isRepAllowedByStatus = (status: string | null): boolean => {
    const statusCls = classifyRepStatus(status);
    if (statusCls === 'active') return true;
    if (statusCls === 'legacy_unset') return !hasExplicitRepStatusColumn;
    return false;
  };
  const isRepAllowedInSector = (sec: string, rk: string): boolean => {
    if (!isSectorActiveInBatch(sec)) return false;
    if (!hasActiveRepRoster) return true;
    const rosterRep = findRosterRepInSector(sec, rk);
    if (!rosterRep) {
      const globalStatus = resolveCanonicalRepStatus('', rk);
      if (globalStatus.found && classifyRepStatus(globalStatus.status) === 'inactive') {
        recordExcludedRep(excludedInactiveRepKeysBySec, sec, rk);
      } else {
        recordExcludedRep(excludedUnlistedRepKeysBySec, sec, rk);
      }
      return false;
    }
    if (isRepAllowedByStatus(rosterRep.rep_status)) return true;
    const statusCls = classifyRepStatus(rosterRep.rep_status);
    if (statusCls === 'inactive') {
      recordExcludedRep(excludedInactiveRepKeysBySec, sec, rosterRep.rep_code || rk);
    } else {
      recordExcludedRep(excludedUnknownStatusRepKeysBySec, sec, rosterRep.rep_code || rk);
    }
    return false;
  };

  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    if (!sec || !authSet.has(sec) || !isSectorActiveInBatch(sec)) continue;
    const rk = normalizeCode(r.rep_code);
    if (!rk) continue;
    // Fail-Closed: exclude reps whose latest explicit `rep_status` is not «نشط» (keeps historical sales totals intact)
    const canonicalStatus = resolveCanonicalRepStatus(sec, rk);
    const effStatus = canonicalStatus.found ? canonicalStatus.status : r.rep_status;
    if (!isRepAllowedByStatus(effStatus)) {
      const statusCls = classifyRepStatus(effStatus);
      if (statusCls === 'inactive') {
        recordExcludedRep(excludedInactiveRepKeysBySec, sec, rk);
      } else {
        recordExcludedRep(excludedUnknownStatusRepKeysBySec, sec, rk);
      }
      continue;
    }
    const dedupKey = `${sec}::${rk}`;
    if (repSeenBySec.has(dedupKey)) continue;
    const repName = r.rep_name.trim() || rk;
    markRepSeen(sec, rk, repName);
    const participantKey = `REP::${sec}::${rk}`;
    const legacyKey = `REP::${rk}`;
    allAuthReps.push({
      participantKey,
      employeeCode: rk,
      employeeName: repName,
      sectorName: sec,
      target: getSavedTarget(participantKey, legacyKey),
      sold: repSplitMap.get(dedupKey) ?? ZERO_SPLIT,
      achievedItems: finalizeItemBreakdownList(repItemsMap.get(dedupKey) ?? new Map()),
    });
  }
  for (const [sec, map] of activeRepsBySector.entries()) {
    if (!authSet.has(sec) || !isSectorActiveInBatch(sec)) continue;
    for (const [rk, info] of map.entries()) {
      // Exclude inactive/unknown-status/unlisted reps when an active `sales_reps` roster exists.
      // Their historical sales remain intact inside `sales_records` and `sectorSplitMap` totals!
      if (!isRepAllowedInSector(sec, rk)) continue;
      const dedupKey = `${sec}::${rk}`;
      if (repSeenBySec.has(dedupKey)) continue;
      markRepSeen(sec, rk, info.repName);
      const participantKey = `REP::${sec}::${rk}`;
      const legacyKey = `REP::${rk}`;
      allAuthReps.push({
        participantKey,
        employeeCode: rk,
        employeeName: info.repName,
        sectorName: sec,
        target: getSavedTarget(participantKey, legacyKey),
        sold: repSplitMap.get(dedupKey) ?? ZERO_SPLIT,
        achievedItems: finalizeItemBreakdownList(repItemsMap.get(dedupKey) ?? new Map()),
      });
    }
  }
  for (const ct of catTargetRoles) {
    if (!isSalesRepJobTitle(ct.job_title)) continue;
    const rawCode = normalizeCode(ct.employee_code);
    const empName = ct.employee_name.trim() || rawCode;
    const normName = normalizeArabic(empName);
    let sec = ct.sector_name ? canonicalizeSectorName(ct.sector_name) : '';
    const matchedRep =
      (rawCode ? resolveRep(rawCode, sec || undefined) : undefined) ??
      (sec && normName ? repBySecNormName.get(`${sec}::${normName}`) : undefined) ??
      (normName ? repByNormName.get(normName) : undefined);
    if (!sec && matchedRep?.sector_name) {
      sec = canonicalizeSectorName(matchedRep.sector_name);
    }
    if (!sec || !authSet.has(sec) || !isSectorActiveInBatch(sec)) continue;
    if (matchedRep && matchedRep.sector_name && canonicalizeSectorName(matchedRep.sector_name) !== sec) continue;
    const rk = matchedRep ? normalizeCode(matchedRep.rep_code) : rawCode || normName;
    if (!rk) continue;
    // Skip inactive/unknown-status/unlisted reps from `category_targets` when an active `sales_reps` roster exists
    if (!isRepAllowedInSector(sec, rk)) continue;
    const dedupKey = `${sec}::${rk}`;
    if (repSeenBySec.has(dedupKey)) continue;
    if (normName && repNormNamesBySec.get(sec)?.has(normName)) continue;
    const displayName = (matchedRep?.rep_name || empName).trim() || rk;
    markRepSeen(sec, rk, displayName);
    const participantKey = `REP::${sec}::${rk}`;
    const legacyKey = `REP::${rk}`;
    allAuthReps.push({
      participantKey,
      employeeCode: rk,
      employeeName: displayName,
      sectorName: sec,
      target: getSavedTarget(participantKey, legacyKey),
      sold: repSplitMap.get(dedupKey) ?? ZERO_SPLIT,
      achievedItems: finalizeItemBreakdownList(repItemsMap.get(dedupKey) ?? new Map()),
    });
  }

  // B. Supervisors (`مشرف قطاع` / `مشرف مبيعات`) across all authorized sectors
  //    When present in `category_targets` with assigned categories, scoped STRICTLY to their assigned categories in their sector!
  interface InternalSup {
    participantKey: string;
    employeeCode: string;
    employeeName: string;
    roleLabel: string;
    sectorName: string;
    normName: string;
    assignedCats: Map<string, string>;
    hasExplicitCategories: boolean;
    target: TargetSplit;
    sold: SplitBucket;
    achievedItems: CompetitionParticipantItemBreakdown[];
  }
  const supMap = new Map<string, InternalSup>();
  const registerSupervisor = (
    sec: string,
    rawName: string,
    roleLabel = 'مشرف قطاع',
    rawCode = '',
    rawCategory = ''
  ) => {
    const cleanName = rawName.trim() || normalizeCode(rawCode);
    const norm = normalizeArabic(cleanName);
    if (!sec || !norm || cleanName === 'غير محدد' || !authSet.has(sec)) return;
    const key = `${sec}::${norm}`;
    let sp = supMap.get(key);
    if (!sp) {
      const participantKey = `SUP::${sec}::${norm}`;
      sp = {
        participantKey,
        employeeCode: normalizeCode(rawCode),
        employeeName: cleanName,
        roleLabel: roleLabel || 'مشرف قطاع',
        sectorName: sec,
        normName: norm,
        assignedCats: new Map<string, string>(),
        hasExplicitCategories: false,
        target: getSavedTarget(participantKey),
        sold: { ind: 0, com: 0, total: 0 },
        achievedItems: [],
      };
      supMap.set(key, sp);
    } else if (!sp.employeeCode && rawCode) {
      sp.employeeCode = normalizeCode(rawCode);
    }
    const cleanCat = rawCategory.replace(/\s+/g, ' ').trim();
    const normCat = normalizeCategoryText(cleanCat);
    if (cleanCat && normCat) {
      sp.hasExplicitCategories = true;
      if (!sp.assignedCats.has(normCat)) {
        const canonicalDisplay = sectorCategoriesMap.get(sec)?.get(normCat) ?? cleanCat;
        sp.assignedCats.set(normCat, canonicalDisplay);
      }
    }
  };

  const catSupSectors = new Set<string>();
  const catTargetSectorsBySupNorm = new Map<string, Set<string>>();

  for (const ct of catTargetRoles) {
    if (!isSalesRepJobTitle(ct.job_title) && !isDepartmentManagerJobTitle(ct.job_title) && isSupervisorJobTitle(ct.job_title)) {
      const cleanName = ct.employee_name.trim() || normalizeCode(ct.employee_code);
      const normName = normalizeArabic(cleanName);
      const explicitSec = ct.sector_name ? canonicalizeSectorName(ct.sector_name) : '';
      const sec = explicitSec || (normName ? supervisorSectorLookup.get(normName) ?? '' : '');
      if (sec && normName && cleanName !== 'غير محدد') {
        catSupSectors.add(sec);
        const set = catTargetSectorsBySupNorm.get(normName) ?? new Set<string>();
        set.add(sec);
        catTargetSectorsBySupNorm.set(normName, set);
      }
      registerSupervisor(
        sec,
        ct.employee_name,
        ct.job_title.trim() || 'مشرف قطاع',
        ct.employee_code,
        ct.category_name
      );
    }
  }

  // Fallback Step 1: Supplement from `departments_chains` ONLY for sectors that do NOT define explicit supervisors in `category_targets`,
  // and never register a supervisor into a sector that contradicts their explicit `category_targets` sector.
  for (const c of chainRows) {
    const sec = canonicalizeSectorName(c.sector_name);
    const supNorm = normalizeArabic(c.supervisor_name);
    if (!sec || !supNorm || catSupSectors.has(sec)) continue;
    const catSecs = catTargetSectorsBySupNorm.get(supNorm);
    if (catSecs && !catSecs.has(sec)) continue;
    registerSupervisor(sec, c.supervisor_name, 'مشرف قطاع');
  }

  // Fallback Step 2: Only if a sector STILL has zero supervisors after `category_targets` and `departments_chains`,
  // fall back to `branches` and `sales_reps` (excluding anyone belonging to other sectors in `category_targets` or `departments_chains`).
  const sectorsCoveredBeforeBranchRepFallback = new Set(Array.from(supMap.values()).map((sp) => sp.sectorName));
  for (const b of branchRows) {
    const sec = canonicalizeSectorName(b.sector_name);
    const supNorm = normalizeArabic(b.supervisor_name);
    if (!sec || !supNorm || sectorsCoveredBeforeBranchRepFallback.has(sec)) continue;
    const catSecs = catTargetSectorsBySupNorm.get(supNorm);
    if (catSecs && !catSecs.has(sec)) continue;
    const chainSecs = chainSectorsBySupNorm.get(supNorm);
    if (chainSecs && !chainSecs.has(sec)) continue;
    registerSupervisor(sec, b.supervisor_name, 'مشرف قطاع');
  }
  for (const r of repRows) {
    const sec = canonicalizeSectorName(r.sector_name);
    const supNorm = normalizeArabic(r.supervisor_name);
    if (!sec || !supNorm || sectorsCoveredBeforeBranchRepFallback.has(sec)) continue;
    const catSecs = catTargetSectorsBySupNorm.get(supNorm);
    if (catSecs && !catSecs.has(sec)) continue;
    const chainSecs = chainSectorsBySupNorm.get(supNorm);
    if (chainSecs && !chainSecs.has(sec)) continue;
    registerSupervisor(sec, r.supervisor_name, 'مشرف قطاع');
  }

  // Track category assignee multiplicity among explicit-category supervisors per `(sector, normCat)`
  const supCatAssigneeCount = new Map<string, number>();
  const supCatHasAttr = new Map<string, boolean>();
  for (const sp of supMap.values()) {
    if (!sp.hasExplicitCategories) continue;
    const key = `${sp.sectorName}::${sp.normName}`;
    const hasAttr = chainSupExists.has(key) || branchSupRepsMap.has(key) || repSupRepsMap.has(key);
    for (const normCat of sp.assignedCats.keys()) {
      const k = `${sp.sectorName}::${normCat}`;
      supCatAssigneeCount.set(k, (supCatAssigneeCount.get(k) ?? 0) + 1);
      if (hasAttr) {
        supCatHasAttr.set(k, true);
      }
    }
  }

  const assignedSupFallbackKeys = new Set<string>();
  for (const sp of supMap.values()) {
    const sec = sp.sectorName;
    const key = `${sec}::${sp.normName}`;
    const spItems = new Map<string, CompetitionParticipantItemBreakdown>();
    const attrRule = resolveSupervisorAttributionRule(sec, sp.employeeName);

    if (attrRule.mode === 'branch_assigned_both_groups') {
      // Direct Supply (`محمد مجدي`, `محمد عبدالمحسن`): strictly their own assigned branches, BOTH groups
      const b = branchSupSplitMap.get(key);
      sp.sold = b ? { ind: b.ind, com: b.com, total: b.total } : { ind: 0, com: 0, total: 0 };
      mergeItemBreakdownMaps(spItems, branchSupItemsMap.get(key));
      sp.achievedItems = finalizeItemBreakdownList(spItems);
      sp.hasExplicitCategories = false;
      sp.assignedCats.clear();
      continue;
    }

    if (attrRule.mode === 'full_sector_both_groups') {
      // Army (`كامل حسن`) & Top Retail (`أحمد زينهم`): full sector sales across BOTH groups
      const s = sectorSplitMap.get(sec);
      sp.sold = s ? { ind: s.ind, com: s.com, total: s.total } : { ind: 0, com: 0, total: 0 };
      mergeItemBreakdownMaps(spItems, sectorItemsMap.get(sec));
      sp.achievedItems = finalizeItemBreakdownList(spItems);
      sp.hasExplicitCategories = false;
      sp.assignedCats.clear();
      continue;
    }

    if (attrRule.mode === 'sector_class_filter' && attrRule.itemClass) {
      // Central Supply (`كمال رضا` = صناعي, `أحمد سيد` = تجاري)
      const clsKey = `${sec}::${attrRule.itemClass}`;
      const c = sectorClassSplitMap.get(clsKey);
      sp.sold = c ? { ind: c.ind, com: c.com, total: c.total } : { ind: 0, com: 0, total: 0 };
      mergeItemBreakdownMaps(spItems, sectorClassItemsMap.get(clsKey));
      sp.achievedItems = finalizeItemBreakdownList(spItems);
      sp.hasExplicitCategories = false;
      sp.assignedCats.clear();
      continue;
    }

    if (sp.hasExplicitCategories) {
      const sum: SplitBucket = { ind: 0, com: 0, total: 0 };
      for (const normCat of sp.assignedCats.keys()) {
        const groupCatKey = `${sec}::${normCat}`;
        const assigneeCount = supCatAssigneeCount.get(groupCatKey) ?? 0;
        if (assigneeCount <= 1) {
          const b = sectorCatSplitMap.get(groupCatKey);
          if (b) {
            sum.ind += b.ind;
            sum.com += b.com;
            sum.total += b.total;
          }
          mergeItemBreakdownMaps(spItems, sectorCatItemsMap.get(groupCatKey));
        } else if (chainSupExists.has(key)) {
          const b = supCatSplitMap.get(`${key}::${normCat}`);
          if (b) {
            sum.ind += b.ind;
            sum.com += b.com;
            sum.total += b.total;
          }
          mergeItemBreakdownMaps(spItems, supCatItemsMap.get(`${key}::${normCat}`));
        } else if (branchSupRepsMap.has(key)) {
          for (const rk of branchSupRepsMap.get(key)!) {
            const rb = repCatSplitMap.get(`${sec}::${rk}::${normCat}`);
            if (rb) {
              sum.ind += rb.ind;
              sum.com += rb.com;
              sum.total += rb.total;
            }
            mergeItemBreakdownMaps(spItems, repCatItemsMap.get(`${sec}::${rk}::${normCat}`));
          }
        } else if (repSupRepsMap.has(key)) {
          for (const rk of repSupRepsMap.get(key)!) {
            const rb = repCatSplitMap.get(`${sec}::${rk}::${normCat}`);
            if (rb) {
              sum.ind += rb.ind;
              sum.com += rb.com;
              sum.total += rb.total;
            }
            mergeItemBreakdownMaps(spItems, repCatItemsMap.get(`${sec}::${rk}::${normCat}`));
          }
        } else if (supCatHasAttr.get(groupCatKey)) {
          const b = supCatSplitMap.get(`${key}::${normCat}`);
          if (b) {
            sum.ind += b.ind;
            sum.com += b.com;
            sum.total += b.total;
          }
          mergeItemBreakdownMaps(spItems, supCatItemsMap.get(`${key}::${normCat}`));
        } else if (!assignedSupFallbackKeys.has(groupCatKey)) {
          assignedSupFallbackKeys.add(groupCatKey);
          const b = sectorCatSplitMap.get(groupCatKey);
          if (b) {
            sum.ind += b.ind;
            sum.com += b.com;
            sum.total += b.total;
          }
          mergeItemBreakdownMaps(spItems, sectorCatItemsMap.get(groupCatKey));
        }
      }
      sp.sold = sum;
      sp.achievedItems = finalizeItemBreakdownList(spItems);
    } else {
      const sold: SplitBucket = { ind: 0, com: 0, total: 0 };
      if (chainSupExists.has(key)) {
        const s = supSplitMap.get(key);
        if (s) {
          sold.ind = s.ind;
          sold.com = s.com;
          sold.total = s.total;
        }
        mergeItemBreakdownMaps(spItems, supItemsMap.get(key));
      } else if (branchSupRepsMap.has(key)) {
        for (const rk of branchSupRepsMap.get(key)!) {
          const rs = repSplitMap.get(`${sec}::${rk}`);
          if (rs) {
            sold.ind += rs.ind;
            sold.com += rs.com;
            sold.total += rs.total;
          }
          mergeItemBreakdownMaps(spItems, repItemsMap.get(`${sec}::${rk}`));
        }
      } else if (repSupRepsMap.has(key)) {
        for (const rk of repSupRepsMap.get(key)!) {
          const rs = repSplitMap.get(`${sec}::${rk}`);
          if (rs) {
            sold.ind += rs.ind;
            sold.com += rs.com;
            sold.total += rs.total;
          }
          mergeItemBreakdownMaps(spItems, repItemsMap.get(`${sec}::${rk}`));
        }
      } else {
        const s = supSplitMap.get(key);
        if (s) {
          sold.ind = s.ind;
          sold.com = s.com;
          sold.total = s.total;
        }
        mergeItemBreakdownMaps(spItems, supItemsMap.get(key));
      }
      sp.sold = sold;
      sp.achievedItems = finalizeItemBreakdownList(spItems);
    }
  }

  // C. Sector Managers (`مدير قطاع` / `قائد قطاع الجيش`) across ALL authorized sectors
  //    Scoped STRICTLY to their assigned categories from `category_targets` using each sector's category column!
  interface InternalSecMgr {
    participantKey: string;
    employeeCode: string;
    employeeName: string;
    normName: string;
    roleLabel: string;
    sectorName: string;
    assignedCats: Map<string, string>; // normCat -> displayCat
    hasExplicitCategories: boolean;
    target: TargetSplit;
    sold: SplitBucket;
    achievedItems: CompetitionParticipantItemBreakdown[];
  }
  const secMgrMap = new Map<string, InternalSecMgr>();
  for (const ct of catTargetRoles) {
    if (isSalesRepJobTitle(ct.job_title) || isDepartmentManagerJobTitle(ct.job_title) || isSupervisorJobTitle(ct.job_title)) {
      continue;
    }
    const sec = canonicalizeSectorName(ct.sector_name);
    const empName = ct.employee_name.trim() || normalizeCode(ct.employee_code);
    const normEmp = normalizeArabic(empName);
    if (!sec || !normEmp || empName === 'غير محدد' || !authSet.has(sec)) continue;
    const dedup = `${sec}::${normEmp}`;
    let mgr = secMgrMap.get(dedup);
    if (!mgr) {
      const participantKey = `SEC_MGR::${sec}::${normEmp}`;
      mgr = {
        participantKey,
        employeeCode: normalizeCode(ct.employee_code),
        employeeName: empName,
        normName: normEmp,
        roleLabel: ct.job_title.trim() || 'مدير قطاع',
        sectorName: sec,
        assignedCats: new Map<string, string>(),
        hasExplicitCategories: false,
        target: getSavedTarget(participantKey),
        sold: { ind: 0, com: 0, total: 0 },
        achievedItems: [],
      };
      secMgrMap.set(dedup, mgr);
    }
    const rawCat = ct.category_name.replace(/\s+/g, ' ').trim();
    const normCat = normalizeCategoryText(rawCat);
    if (rawCat && normCat) {
      mgr.hasExplicitCategories = true;
      if (!mgr.assignedCats.has(normCat)) {
        const canonicalDisplay = sectorCategoriesMap.get(sec)?.get(normCat) ?? rawCat;
        mgr.assignedCats.set(normCat, canonicalDisplay);
      }
    }
  }

  // Track category assignee multiplicity within each `(sector, jobTitle)` across ALL sectors
  const secMgrCatAssigneeCount = new Map<string, number>();
  const secMgrCatHasDeptChainAttr = new Map<string, boolean>();
  for (const mgr of secMgrMap.values()) {
    const roleNorm = normalizeArabic(mgr.roleLabel);
    const hasDeptChainMatch =
      (departmentsBySector.get(mgr.sectorName)?.has(mgr.normName) ?? false) ||
      (chainsBySector.get(mgr.sectorName)?.has(mgr.normName) ?? false);
    const catsToCheck = mgr.hasExplicitCategories
      ? mgr.assignedCats
      : sectorCategoriesMap.get(mgr.sectorName) ?? new Map<string, string>();
    for (const normCat of catsToCheck.keys()) {
      const k = `${mgr.sectorName}::${roleNorm}::${normCat}`;
      secMgrCatAssigneeCount.set(k, (secMgrCatAssigneeCount.get(k) ?? 0) + 1);
      if (hasDeptChainMatch) {
        secMgrCatHasDeptChainAttr.set(k, true);
      }
    }
  }

  const assignedSecMgrFallbackKeys = new Set<string>();
  for (const mgr of secMgrMap.values()) {
    const mgrItems = new Map<string, CompetitionParticipantItemBreakdown>();
    const attrRule = resolveSupervisorAttributionRule(mgr.sectorName, mgr.employeeName);

    if (attrRule.mode === 'sector_class_filter' && attrRule.itemClass) {
      // Strictly filter by mutually-exclusive item definition class (e.g. Direct Supply: حازم السيد=صناعي, محمد فؤاد=تجاري).
      // Zero fallback to full sector/group total when no items match!
      const clsKey = `${mgr.sectorName}::${attrRule.itemClass}`;
      const c = sectorClassSplitMap.get(clsKey);
      mgr.sold = c ? { ind: c.ind, com: c.com, total: c.total } : { ind: 0, com: 0, total: 0 };
      mergeItemBreakdownMaps(mgrItems, sectorClassItemsMap.get(clsKey));
      mgr.achievedItems = finalizeItemBreakdownList(mgrItems);
      mgr.hasExplicitCategories = false;
      mgr.assignedCats.clear();
      continue;
    }

    if (mgr.hasExplicitCategories) {
      const roleNorm = normalizeArabic(mgr.roleLabel);
      const sum: SplitBucket = { ind: 0, com: 0, total: 0 };
      for (const normCat of mgr.assignedCats.keys()) {
        const groupCatKey = `${mgr.sectorName}::${roleNorm}::${normCat}`;
        const assigneeCount = secMgrCatAssigneeCount.get(groupCatKey) ?? 0;
        let bucket: SplitBucket | undefined;
        let itemBucket: Map<string, CompetitionParticipantItemBreakdown> | undefined;
        if (assigneeCount <= 1) {
          bucket = sectorCatSplitMap.get(`${mgr.sectorName}::${normCat}`);
          itemBucket = sectorCatItemsMap.get(`${mgr.sectorName}::${normCat}`);
        } else if (departmentsBySector.get(mgr.sectorName)?.has(mgr.normName)) {
          bucket = deptCatSplitMap.get(`${mgr.sectorName}::${mgr.normName}::${normCat}`);
          itemBucket = deptCatItemsMap.get(`${mgr.sectorName}::${mgr.normName}::${normCat}`);
        } else if (chainsBySector.get(mgr.sectorName)?.has(mgr.normName)) {
          bucket = chainCatSplitMap.get(`${mgr.sectorName}::${mgr.normName}::${normCat}`);
          itemBucket = chainCatItemsMap.get(`${mgr.sectorName}::${mgr.normName}::${normCat}`);
        } else if (secMgrCatHasDeptChainAttr.get(groupCatKey) || mgr.sectorName === DIRECT_SUPPLY_CANON) {
          // Never fall back to full category/sector total for unattributed Direct Supply sector managers
          bucket = undefined;
          itemBucket = undefined;
        } else if (!assignedSecMgrFallbackKeys.has(groupCatKey)) {
          assignedSecMgrFallbackKeys.add(groupCatKey);
          bucket = sectorCatSplitMap.get(`${mgr.sectorName}::${normCat}`);
          itemBucket = sectorCatItemsMap.get(`${mgr.sectorName}::${normCat}`);
        }
        if (bucket) {
          sum.ind += bucket.ind;
          sum.com += bucket.com;
          sum.total += bucket.total;
        }
        mergeItemBreakdownMaps(mgrItems, itemBucket);
      }
      mgr.sold = sum;
      mgr.achievedItems = finalizeItemBreakdownList(mgrItems);
    } else if (mgr.sectorName === DIRECT_SUPPLY_CANON) {
      // Zero silent fallback to full Direct Supply sector total when no rule/categories match
      mgr.sold = { ind: 0, com: 0, total: 0 };
      mgr.achievedItems = [];
    } else {
      mgr.sold = sectorSplitMap.get(mgr.sectorName) ?? ZERO_SPLIT;
      mgr.achievedItems = finalizeItemBreakdownList(sectorItemsMap.get(mgr.sectorName) ?? new Map());
    }
  }

  // Per-sector target totals by hierarchy level (used by `مدير إدارة` auto-rollup)
  // Group 1 (`ind`) and Group 2 (`com`) are resolved independently so a target > 0 in one group
  // at a higher tier never zeroes out or blocks targets entered for the other group at lower tiers.
  const sectorRollupTarget = (sec: string): TargetSplit => {
    let secMgrInd = 0;
    let secMgrCom = 0;
    let secMgrTotal = 0;
    for (const sm of secMgrMap.values()) {
      if (sm.sectorName === sec) {
        secMgrInd += sm.target.ind;
        secMgrCom += sm.target.com;
        secMgrTotal += sm.target.total;
      }
    }

    let supInd = 0;
    let supCom = 0;
    let supTotal = 0;
    for (const sp of supMap.values()) {
      if (sp.sectorName === sec) {
        supInd += sp.target.ind;
        supCom += sp.target.com;
        supTotal += sp.target.total;
      }
    }

    let repInd = 0;
    let repCom = 0;
    let repTotal = 0;
    for (const rp of allAuthReps) {
      if (rp.sectorName === sec) {
        repInd += rp.target.ind;
        repCom += rp.target.com;
        repTotal += rp.target.total;
      }
    }

    const ind = roundQty(secMgrInd > 0 ? secMgrInd : supInd > 0 ? supInd : repInd);
    const com = roundQty(secMgrCom > 0 ? secMgrCom : supCom > 0 ? supCom : repCom);
    const total =
      ind > 0 || com > 0
        ? roundQty(ind + com)
        : roundQty(secMgrTotal > 0 ? secMgrTotal : supTotal > 0 ? supTotal : repTotal);
    return { ind, com, total };
  };

  // D. Department Managers (`مدير إدارة`)
  //    Aggregates directly from each managed sector's competition items (`sectorSplitMap` / `sectorItemsMap`)
  //    and strictly respects active visible sectors (`visibleSectorsSet`).
  interface InternalDeptMgr {
    participantKey: string;
    employeeCode: string;
    employeeName: string;
    roleLabel: string;
    allManagedSectors: string[];
    managedSectors: string[];
  }
  const deptMgrMap = new Map<string, InternalDeptMgr>();
  const deptRules = getDepartmentManagerRules(db);

  const registerDeptMgr = (
    rawName: string,
    rawCode: string,
    roleLabel: string,
    rawSector: string
  ) => {
    const cleanName = rawName.trim() || normalizeCode(rawCode);
    const noSpace = normalizeArabic(cleanName).replace(/\s+/g, '');
    if (!noSpace) return;
    const rowSectors = resolveDepartmentManagerSectorsWithRules(cleanName, rawSector, deptRules).sectors;
    let dm = deptMgrMap.get(noSpace);
    if (!dm) {
      dm = {
        participantKey: `DEPT_MGR::${normalizeArabic(cleanName)}`,
        employeeCode: normalizeCode(rawCode),
        employeeName: cleanName,
        roleLabel: roleLabel || 'مدير إدارة',
        allManagedSectors: [...rowSectors],
        managedSectors: rowSectors.filter((s) => authSet.has(s)),
      };
      deptMgrMap.set(noSpace, dm);
    } else {
      if (!dm.employeeCode && rawCode) {
        dm.employeeCode = normalizeCode(rawCode);
      }
      for (const s of rowSectors) {
        if (!dm.allManagedSectors.includes(s)) {
          dm.allManagedSectors.push(s);
        }
        if (authSet.has(s) && !dm.managedSectors.includes(s)) {
          dm.managedSectors.push(s);
        }
      }
    }
  };

  for (const ct of catTargetRoles) {
    if (isDepartmentManagerJobTitle(ct.job_title)) {
      registerDeptMgr(ct.employee_name, ct.employee_code, ct.job_title.trim(), ct.sector_name);
    }
  }
  // Fallback: if workbook has no `اهداف الفئات` sheet, include configured department manager rules whose sectors exist
  if (deptMgrMap.size === 0) {
    const sectorsPresent = new Set<string>([
      ...allAuthReps.map((r) => r.sectorName),
      ...Array.from(sectorSplitMap.keys()),
    ]);
    for (const rule of deptRules) {
      if (rule.sectors.some((s) => sectorsPresent.has(s))) {
        registerDeptMgr(rule.defaultDisplayName, '', 'مدير إدارة', rule.sectorLabel);
      }
    }
  }

  // ==================== DYNAMIC LABEL-DRIVEN GROUP PARTITIONING ====================
  // Dynamically groups all active (sector, slot) pairs across visible sectors by their normalized group label:
  // - Normalizes Arabic spelling variants (ي/ى, أ/إ/آ, ة/ه), punctuation, digit-unit spacing (200جم vs 200 جم),
  //   and accidental metric prefixes ("مبيعات "/"هدف ").
  // - Reconciles phrasing variants of the same group (e.g. omitted word like "الكبوس 200 جم انواع" vs
  //   "الكبوس شاى 200 جم انواع") when item sets match and numeric identifiers agree, preferring the fuller label.
  // - Distinct active sector group labels (e.g. الجيش Group 2) automatically promote into extraGroups (Group 3+)
  //   with completely independent sales, target rollup, and achievement % calculation.
  // - Inactive sectors without overrides/items/sales/targets never spawn phantom extra groups.
  const normGroupLabelKey = (label: string): string => {
    let clean = normalizeArabic(label)
      .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
      .replace(/(\d)([\u0600-\u06FFa-z])/gi, '$1 $2')
      .replace(/([\u0600-\u06FFa-z])(\d)/gi, '$1 $2')
      .replace(/[-–—_/\\|+،,.:;()[\]{}«»"']+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    for (const prefix of ['نسبه تحقيق ', 'مبيعات ', 'هدف ']) {
      if (clean.startsWith(prefix) && clean.length > prefix.length) {
        clean = clean.slice(prefix.length).trim();
        break;
      }
    }
    return clean;
  };

  const baseCompGroup1LabelRaw = resolveCompetitionGroupLabel(
    selectedComp.group1Label,
    DEFAULT_COMP_GROUP1_LABEL
  );
  const baseCompGroup2LabelRaw = resolveCompetitionGroupLabel(
    selectedComp.group2Label,
    DEFAULT_COMP_GROUP2_LABEL
  );

  const resolveRawSectorLabels = (sec: string): { g1: string; g2: string } => {
    const ov = selectedComp.sectorGroupLabels?.[sec];
    return {
      g1: resolveCompetitionGroupLabel(ov?.group1Label, baseCompGroup1LabelRaw),
      g2: resolveCompetitionGroupLabel(ov?.group2Label, baseCompGroup2LabelRaw),
    };
  };

  const secHasExplicitOverride = (sec: string, slot: 1 | 2): boolean => {
    const ov = selectedComp.sectorGroupLabels?.[sec];
    if (!ov) return false;
    const raw = slot === 1 ? ov.group1Label : ov.group2Label;
    return Boolean((raw || '').trim());
  };

  const itemMatchesSlot = (ci: CompetitionItemConfig, slot: 1 | 2): boolean => {
    const exact = normalizeCode(ci.itemCode);
    const trimmed = stripLeadingZeros(exact);
    const meta = exact ? itemByExact.get(exact) ?? (trimmed ? itemByTrimmed.get(trimmed) : undefined) : undefined;
    const classAType = meta?.classAType ?? ci.classAType ?? 'other';
    const g =
      ci.itemGroup === 1 || ci.itemGroup === 2
        ? ci.itemGroup
        : classAType === 'industrial'
          ? 1
          : classAType === 'commercial'
            ? 2
            : 0;
    return g === slot;
  };

  const getSlotItemCodeSet = (sec: string, slot: 1 | 2): Set<string> => {
    const codes = new Set<string>();
    const useExplicit = sectorsWithExplicitItems.has(sec);
    for (const ci of selectedComp.items) {
      const ciSec = normalizeCompetitionItemSector(ci.sector);
      if (useExplicit ? ciSec !== sec : Boolean(ciSec)) continue;
      if (!itemMatchesSlot(ci, slot)) continue;
      const code = stripLeadingZeros(normalizeCode(ci.itemCode)) || normalizeCode(ci.itemCode);
      if (code) codes.add(code);
    }
    return codes;
  };

  const secHasSlotActivity = (sec: string, slot: 1 | 2): boolean => {
    const ss = sectorSplitMap.get(sec);
    const rt = sectorRollupTarget(sec);
    if (slot === 1) {
      if ((ss?.ind ?? 0) !== 0 || rt.ind > 0) return true;
    } else {
      if ((ss?.com ?? 0) !== 0 || rt.com > 0) return true;
    }
    if (sectorsWithExplicitItems.has(sec)) {
      return selectedComp.items.some(
        (ci) => normalizeCompetitionItemSector(ci.sector) === sec && itemMatchesSlot(ci, slot)
      );
    }
    return selectedComp.items.some((ci) => !normalizeCompetitionItemSector(ci.sector) && itemMatchesSlot(ci, slot));
  };

  // Reconcile minor phrasing differences (e.g. omitted word like "الكبوس 200 جم انواع" vs "الكبوس شاى 200 جم انواع")
  // when numeric qualifiers match, labels never co-occur on the same sector, and configured item sets agree.
  const defaultG1Norm = normGroupLabelKey(DEFAULT_COMP_GROUP1_LABEL);
  const defaultG2Norm = normGroupLabelKey(DEFAULT_COMP_GROUP2_LABEL);

  interface LabelClusterMeta {
    key: string;
    display: string;
    tokens: string[];
    numSig: string;
    isDefault: boolean;
    sectors: Set<string>;
    coOccur: Set<string>;
    itemCodes: Set<string>;
  }

  const labelClusters = new Map<string, LabelClusterMeta>();
  const sectorPoolForCanon = Array.from(new Set<string>([...ORIGINAL_SECTORS, ...visibleSectors]));
  for (const sec of sectorPoolForCanon) {
    const s1Active = secHasSlotActivity(sec, 1) || secHasExplicitOverride(sec, 1);
    const s2Active = secHasSlotActivity(sec, 2) || secHasExplicitOverride(sec, 2);
    const { g1, g2 } = resolveRawSectorLabels(sec);
    const k1 = normGroupLabelKey(g1);
    const k2 = normGroupLabelKey(g2);

    const registerSlotMeta = (slot: 1 | 2, rawDisplay: string, k: string) => {
      if (!k) return;
      const cleanDisplay = rawDisplay.trim().replace(/^(?:نسبة تحقيق|مبيعات|هدف)\s+/u, '').trim() || rawDisplay.trim();
      const toks = k.split(' ').filter(Boolean);
      const numSig = toks.filter((t) => /^\d+$/.test(t)).join(',');
      let entry = labelClusters.get(k);
      if (!entry) {
        entry = {
          key: k,
          display: cleanDisplay,
          tokens: toks,
          numSig,
          isDefault: k === defaultG1Norm || k === defaultG2Norm,
          sectors: new Set<string>(),
          coOccur: new Set<string>(),
          itemCodes: new Set<string>(),
        };
        labelClusters.set(k, entry);
      } else if (cleanDisplay.length > entry.display.length && !rawDisplay.trim().startsWith('مبيعات ')) {
        entry.display = cleanDisplay;
      }
      entry.sectors.add(sec);
      for (const code of getSlotItemCodeSet(sec, slot)) {
        entry.itemCodes.add(code);
      }
    };

    if (s1Active) registerSlotMeta(1, g1, k1);
    if (s2Active) registerSlotMeta(2, g2, k2);
    if (s1Active && s2Active && k1 && k2 && k1 !== k2) {
      labelClusters.get(k1)?.coOccur.add(k2);
      labelClusters.get(k2)?.coOccur.add(k1);
    }
  }

  const canonicalKeyAlias = new Map<string, string>();
  const canonicalDisplayByKey = new Map<string, string>();
  for (const [k, meta] of labelClusters.entries()) {
    canonicalDisplayByKey.set(k, meta.display);
  }

  const resolveRootKey = (k: string): string => {
    let cur = k;
    const seen = new Set<string>();
    while (canonicalKeyAlias.has(cur) && !seen.has(cur)) {
      seen.add(cur);
      cur = canonicalKeyAlias.get(cur)!;
    }
    return cur;
  };

  const nonDefaultClusters = Array.from(labelClusters.values())
    .filter((c) => !c.isDefault && c.tokens.length >= 2)
    .sort((a, b) => b.tokens.length - a.tokens.length || b.sectors.size - a.sectors.size);

  for (let i = 0; i < nonDefaultClusters.length; i++) {
    for (let j = i + 1; j < nonDefaultClusters.length; j++) {
      const aRootKey = resolveRootKey(nonDefaultClusters[i].key);
      const bRootKey = resolveRootKey(nonDefaultClusters[j].key);
      if (aRootKey === bRootKey) continue;
      const aMeta = labelClusters.get(aRootKey)!;
      const bMeta = labelClusters.get(bRootKey)!;
      if (aMeta.coOccur.has(bRootKey) || bMeta.coOccur.has(aRootKey)) continue;
      if (aMeta.numSig !== bMeta.numSig) continue;

      const setA = new Set(aMeta.tokens);
      const setB = new Set(bMeta.tokens);
      let inter = 0;
      for (const t of setA) {
        if (setB.has(t)) inter++;
      }
      const minLen = Math.min(setA.size, setB.size);
      const maxLen = Math.max(setA.size, setB.size);
      if (minLen < 2 || maxLen === 0) continue;

      const isSubset = inter === minLen && inter / maxLen >= 0.65;
      const tokenJaccard = inter / (setA.size + setB.size - inter);
      const isCloseReorder = minLen >= 3 && tokenJaccard >= 0.75;
      if (!isSubset && !isCloseReorder) continue;

      // Verify item-set agreement when both groups have configured items
      if (aMeta.itemCodes.size > 0 && bMeta.itemCodes.size > 0) {
        let itemInter = 0;
        for (const c of aMeta.itemCodes) {
          if (bMeta.itemCodes.has(c)) itemInter++;
        }
        const itemUnion = aMeta.itemCodes.size + bMeta.itemCodes.size - itemInter;
        const itemJaccard = itemUnion > 0 ? itemInter / itemUnion : 0;
        if (itemJaccard < 0.65) continue;
      } else if (!(minLen >= 3 && inter / maxLen >= 0.75)) {
        continue;
      }

      // Winner = richer/fuller token set (e.g. "الكبوس شاى 200 جم انواع" beats truncated "الكبوس 200 جم انواع")
      const aWins =
        aMeta.tokens.length !== bMeta.tokens.length
          ? aMeta.tokens.length > bMeta.tokens.length
          : aMeta.sectors.size >= bMeta.sectors.size;
      const winnerKey = aWins ? aRootKey : bRootKey;
      const loserKey = aWins ? bRootKey : aRootKey;
      canonicalKeyAlias.set(loserKey, winnerKey);
      const winnerMeta = labelClusters.get(winnerKey)!;
      const loserMeta = labelClusters.get(loserKey)!;
      for (const s of loserMeta.sectors) winnerMeta.sectors.add(s);
      for (const c of loserMeta.itemCodes) winnerMeta.itemCodes.add(c);
      for (const co of loserMeta.coOccur) winnerMeta.coOccur.add(co);
    }
  }

  const canonicalizeLabel = (rawLabel: string): string => {
    const k = normGroupLabelKey(rawLabel);
    if (!k) return rawLabel;
    const rootK = resolveRootKey(k);
    return canonicalDisplayByKey.get(rootK) ?? rawLabel;
  };

  const baseCompGroup1Label = canonicalizeLabel(baseCompGroup1LabelRaw);
  const baseCompGroup2Label = canonicalizeLabel(baseCompGroup2LabelRaw);

  const resolveVisibleSectorLabels = (sec: string): { g1: string; g2: string } => {
    const raw = resolveRawSectorLabels(sec);
    return {
      g1: canonicalizeLabel(raw.g1),
      g2: canonicalizeLabel(raw.g2),
    };
  };

  const pickMajorityActiveLabel = (secs: string[], slot: 1 | 2, fallbackLabel: string): string => {
    if (secs.length === 0) return fallbackLabel;
    const counts = new Map<string, { label: string; count: number }>();
    for (const s of secs) {
      const lbl = slot === 1 ? resolveVisibleSectorLabels(s).g1 : resolveVisibleSectorLabels(s).g2;
      const k = normGroupLabelKey(lbl);
      const entry = counts.get(k);
      if (entry) {
        entry.count++;
      } else {
        counts.set(k, { label: lbl, count: 1 });
      }
    }
    let best = fallbackLabel;
    let bestCount = -1;
    for (const entry of counts.values()) {
      if (entry.count > bestCount) {
        bestCount = entry.count;
        best = entry.label;
      }
    }
    return best;
  };

  let primaryGroup1Label = baseCompGroup1Label;
  let primaryGroup2Label = baseCompGroup2Label;
  const group1Sectors: string[] = [];
  const group2Sectors: string[] = [];
  const group1SectorSlots: Record<string, 1 | 2> = {};
  const group2SectorSlots: Record<string, 1 | 2> = {};
  const extraGroupDefs: CompetitionExtraGroupDefinition[] = [];
  type SlotDestination = { kind: 'primary1' } | { kind: 'primary2' } | { kind: 'extra'; key: string };
  const slotDestMap = new Map<string, SlotDestination>();

  if (visibleSectors.length === 1) {
    const singleSec = visibleSectors[0];
    const singleLabels = resolveVisibleSectorLabels(singleSec);
    primaryGroup1Label = singleLabels.g1;
    primaryGroup2Label = singleLabels.g2;
    group1Sectors.push(singleSec);
    group2Sectors.push(singleSec);
    group1SectorSlots[singleSec] = 1;
    group2SectorSlots[singleSec] = 2;
    slotDestMap.set(`${singleSec}::1`, { kind: 'primary1' });
    slotDestMap.set(`${singleSec}::2`, { kind: 'primary2' });
  } else if (visibleSectors.length > 1) {
    const activeCompSectors = visibleSectors.filter(
      (s) =>
        secHasSlotActivity(s, 1) ||
        secHasSlotActivity(s, 2) ||
        secHasExplicitOverride(s, 1) ||
        secHasExplicitOverride(s, 2)
    );

    const baseG1Key = normGroupLabelKey(baseCompGroup1Label);
    const activeUsingBaseG1 = activeCompSectors.some(
      (s) => normGroupLabelKey(resolveVisibleSectorLabels(s).g1) === baseG1Key
    );
    if (!activeUsingBaseG1 && activeCompSectors.length > 0) {
      const slot1Pool = activeCompSectors.filter((s) => secHasSlotActivity(s, 1) || secHasExplicitOverride(s, 1));
      primaryGroup1Label = pickMajorityActiveLabel(
        slot1Pool.length > 0 ? slot1Pool : activeCompSectors,
        1,
        baseCompGroup1Label
      );
    }

    const baseG2Key = normGroupLabelKey(baseCompGroup2Label);
    const activeUsingBaseG2 = activeCompSectors.some(
      (s) => normGroupLabelKey(resolveVisibleSectorLabels(s).g2) === baseG2Key
    );
    if (!activeUsingBaseG2 && activeCompSectors.length > 0) {
      const slot2Pool = activeCompSectors.filter((s) => secHasSlotActivity(s, 2) || secHasExplicitOverride(s, 2));
      primaryGroup2Label = pickMajorityActiveLabel(
        slot2Pool.length > 0 ? slot2Pool : activeCompSectors,
        2,
        baseCompGroup2Label
      );
    }

    const primaryG1Key = normGroupLabelKey(primaryGroup1Label);
    const primaryG2Key = normGroupLabelKey(primaryGroup2Label);
    const extraDefByKey = new Map<string, CompetitionExtraGroupDefinition>();

    for (const sec of visibleSectors) {
      const { g1, g2 } = resolveVisibleSectorLabels(sec);
      const slotPairs: Array<{ slot: 1 | 2; label: string }> = [
        { slot: 1, label: g1 },
        { slot: 2, label: g2 },
      ];

      for (const { slot, label } of slotPairs) {
        const lKey = normGroupLabelKey(label);
        const isActiveSlot = secHasSlotActivity(sec, slot) || secHasExplicitOverride(sec, slot);

        if (lKey === primaryG1Key && (slot === 1 || primaryG1Key !== primaryG2Key)) {
          slotDestMap.set(`${sec}::${slot}`, { kind: 'primary1' });
          if (!group1Sectors.includes(sec)) group1Sectors.push(sec);
          group1SectorSlots[sec] = slot;
        } else if (lKey === primaryG2Key) {
          slotDestMap.set(`${sec}::${slot}`, { kind: 'primary2' });
          if (!group2Sectors.includes(sec)) group2Sectors.push(sec);
          group2SectorSlots[sec] = slot;
        } else if (isActiveSlot) {
          const extraKey = `g::${lKey}`;
          slotDestMap.set(`${sec}::${slot}`, { kind: 'extra', key: extraKey });
          let def = extraDefByKey.get(extraKey);
          if (!def) {
            def = { key: extraKey, label, slot, sectors: [], sectorSlots: {} };
            extraDefByKey.set(extraKey, def);
            extraGroupDefs.push(def);
          }
          if (!def.sectors.includes(sec)) def.sectors.push(sec);
          def.sectorSlots![sec] = slot;
        } else {
          // Inactive sector with fallback default label stays silently in its default primary slot (0/0)
          if (slot === 1) {
            slotDestMap.set(`${sec}::1`, { kind: 'primary1' });
            if (!group1Sectors.includes(sec)) group1Sectors.push(sec);
            group1SectorSlots[sec] = 1;
          } else {
            slotDestMap.set(`${sec}::2`, { kind: 'primary2' });
            if (!group2Sectors.includes(sec)) group2Sectors.push(sec);
            group2SectorSlots[sec] = 2;
          }
        }
      }
    }
  }

  // ==================== ASSEMBLE FILTERED PARTICIPANTS ====================
  const participants: CompetitionParticipantRow[] = [];

  const toRow = (base: {
    participantKey: string;
    employeeCode: string;
    employeeName: string;
    roleLabel: string;
    roleKind: CompetitionParticipantRow['roleKind'];
    sectorName: string;
    managedSectors: string[];
    assignedCategories: string[];
    isAutoTarget: boolean;
    target: TargetSplit;
    sold: SplitBucket;
    industrialApplicable: boolean;
    commercialApplicable: boolean;
    extraGroups: CompetitionExtraGroupMetric[];
    achievedItems: CompetitionParticipantItemBreakdown[];
  }): CompetitionParticipantRow => {
    const indSold = roundQty(base.sold.ind);
    const comSold = roundQty(base.sold.com);
    const totalSold = roundQty(base.sold.total);
    const indTarget = roundQty(base.target.ind);
    const comTarget = roundQty(base.target.com);
    const totalTarget = roundQty(base.target.total);
    const remaining = totalTarget > 0 ? Math.max(0, roundQty(totalTarget - totalSold)) : 0;

    return {
      participantKey: base.participantKey,
      employeeCode: base.employeeCode,
      employeeName: base.employeeName,
      roleLabel: base.roleLabel,
      roleKind: base.roleKind,
      sectorName: base.sectorName,
      managedSectors: base.managedSectors,
      assignedCategories: base.assignedCategories,
      isAutoTarget: base.isAutoTarget,
      targetQty: totalTarget,
      soldStandardQty: totalSold,
      remainingQty: remaining,
      achievementPct: calculateQtyAchievementPct(totalSold, totalTarget),
      industrialSoldQty: indSold,
      commercialSoldQty: comSold,
      industrialTargetQty: indTarget,
      commercialTargetQty: comTarget,
      industrialAchievementPct: base.industrialApplicable ? calculateQtyAchievementPct(indSold, indTarget) : null,
      commercialAchievementPct: base.commercialApplicable ? calculateQtyAchievementPct(comSold, comTarget) : null,
      industrialApplicable: base.industrialApplicable,
      commercialApplicable: base.commercialApplicable,
      ...(extraGroupDefs.length > 0 ? { extraGroups: base.extraGroups } : {}),
      achievedItems: base.achievedItems,
    };
  };

  const buildSingleSectorSplitAndExtras = (
    sec: string,
    rawSold: SplitBucket,
    rawTarget: TargetSplit
  ): {
    sold: SplitBucket;
    target: TargetSplit;
    industrialApplicable: boolean;
    commercialApplicable: boolean;
    extraGroups: CompetitionExtraGroupMetric[];
  } => {
    const dest1 = slotDestMap.get(`${sec}::1`) ?? { kind: 'primary1' as const };
    const dest2 = slotDestMap.get(`${sec}::2`) ?? { kind: 'primary2' as const };

    let indSold = 0;
    let indTarget = 0;
    let comSold = 0;
    let comTarget = 0;
    let industrialApplicable = extraGroupDefs.length === 0;
    let commercialApplicable = extraGroupDefs.length === 0;
    const extraAcc = new Map<string, { applicable: boolean; sold: number; target: number }>();

    const routeSlot = (dest: SlotDestination, sVal: number, tVal: number) => {
      if (dest.kind === 'primary1') {
        industrialApplicable = true;
        indSold += sVal;
        indTarget += tVal;
      } else if (dest.kind === 'primary2') {
        commercialApplicable = true;
        comSold += sVal;
        comTarget += tVal;
      } else {
        const cur = extraAcc.get(dest.key) ?? { applicable: false, sold: 0, target: 0 };
        cur.applicable = true;
        cur.sold += sVal;
        cur.target += tVal;
        extraAcc.set(dest.key, cur);
      }
    };

    routeSlot(dest1, rawSold.ind, rawTarget.ind);
    routeSlot(dest2, rawSold.com, rawTarget.com);

    const extraGroups: CompetitionExtraGroupMetric[] = extraGroupDefs.map((def) => {
      const acc = extraAcc.get(def.key);
      if (!acc || !acc.applicable) {
        return {
          key: def.key,
          label: def.label,
          slot: def.sectorSlots?.[sec] ?? def.slot,
          applicable: false,
          soldQty: 0,
          targetQty: 0,
          achievementPct: null,
        };
      }
      const sQty = roundQty(acc.sold);
      const tQty = roundQty(acc.target);
      return {
        key: def.key,
        label: def.label,
        slot: def.sectorSlots?.[sec] ?? def.slot,
        applicable: true,
        soldQty: sQty,
        targetQty: tQty,
        achievementPct: calculateQtyAchievementPct(sQty, tQty),
      };
    });
    return {
      sold: { ind: indSold, com: comSold, total: rawSold.total },
      target: { ind: indTarget, com: comTarget, total: rawTarget.total },
      industrialApplicable,
      commercialApplicable,
      extraGroups,
    };
  };

  for (const dm of deptMgrMap.values()) {
    if (user.role !== 'admin' && !dm.allManagedSectors.every((s) => authSet.has(s))) continue;
    if (dm.managedSectors.length === 0) continue;

    const activeManagedSectors =
      sectorFilter.mode === 'UNLINKED'
        ? []
        : dm.managedSectors.filter((sec) => visibleSectorsSet.has(sec));
    if (activeManagedSectors.length === 0) continue;

    const target: TargetSplit = { ind: 0, com: 0, total: 0 };
    const sold: SplitBucket = { ind: 0, com: 0, total: 0 };
    const extraAccum = new Map<string, { applicable: boolean; sold: number; target: number }>();
    for (const def of extraGroupDefs) {
      extraAccum.set(def.key, { applicable: false, sold: 0, target: 0 });
    }
    let industrialApplicable = extraGroupDefs.length === 0;
    let commercialApplicable = extraGroupDefs.length === 0;
    const dmItems = new Map<string, CompetitionParticipantItemBreakdown>();

    const routeManagedSlot = (dest: SlotDestination, sVal: number, tVal: number) => {
      if (dest.kind === 'primary1') {
        industrialApplicable = true;
        sold.ind += sVal;
        target.ind += tVal;
      } else if (dest.kind === 'primary2') {
        commercialApplicable = true;
        sold.com += sVal;
        target.com += tVal;
      } else {
        const acc = extraAccum.get(dest.key);
        if (acc) {
          acc.applicable = true;
          acc.sold += sVal;
          acc.target += tVal;
        }
      }
    };

    for (const sec of activeManagedSectors) {
      const rt = sectorRollupTarget(sec);
      const ss = sectorSplitMap.get(sec) ?? ZERO_SPLIT;
      target.total += rt.total;
      sold.total += ss.total;

      routeManagedSlot(slotDestMap.get(`${sec}::1`) ?? { kind: 'primary1' }, ss.ind, rt.ind);
      routeManagedSlot(slotDestMap.get(`${sec}::2`) ?? { kind: 'primary2' }, ss.com, rt.com);

      mergeItemBreakdownMaps(dmItems, sectorItemsMap.get(sec));
    }

    const extraGroups: CompetitionExtraGroupMetric[] = extraGroupDefs.map((def) => {
      const acc = extraAccum.get(def.key)!;
      const sQty = roundQty(acc.sold);
      const tQty = roundQty(acc.target);
      return {
        key: def.key,
        label: def.label,
        slot: def.slot,
        applicable: acc.applicable,
        soldQty: sQty,
        targetQty: tQty,
        achievementPct: acc.applicable ? calculateQtyAchievementPct(sQty, tQty) : null,
      };
    });

    participants.push(
      toRow({
        participantKey: dm.participantKey,
        employeeCode: dm.employeeCode,
        employeeName: dm.employeeName,
        roleLabel: dm.roleLabel,
        roleKind: 'department_manager',
        sectorName: activeManagedSectors.join(' + '),
        managedSectors: activeManagedSectors,
        assignedCategories: [],
        isAutoTarget: true,
        target,
        sold,
        industrialApplicable,
        commercialApplicable,
        extraGroups,
        achievedItems: finalizeItemBreakdownList(dmItems),
      })
    );
  }

  for (const sm of secMgrMap.values()) {
    if (!isSectorVisible(sm.sectorName)) continue;
    const part = buildSingleSectorSplitAndExtras(sm.sectorName, sm.sold, sm.target);
    participants.push(
      toRow({
        participantKey: sm.participantKey,
        employeeCode: sm.employeeCode,
        employeeName: sm.employeeName,
        roleLabel: sm.roleLabel,
        roleKind: 'sector_manager',
        sectorName: sm.sectorName,
        managedSectors: [sm.sectorName],
        assignedCategories: sm.hasExplicitCategories ? Array.from(sm.assignedCats.values()) : [],
        isAutoTarget: false,
        target: part.target,
        sold: part.sold,
        industrialApplicable: part.industrialApplicable,
        commercialApplicable: part.commercialApplicable,
        extraGroups: part.extraGroups,
        achievedItems: sm.achievedItems,
      })
    );
  }

  for (const sp of supMap.values()) {
    if (!isSectorVisible(sp.sectorName)) continue;
    const part = buildSingleSectorSplitAndExtras(sp.sectorName, sp.sold, sp.target);
    participants.push(
      toRow({
        participantKey: sp.participantKey,
        employeeCode: sp.employeeCode,
        employeeName: sp.employeeName,
        roleLabel: sp.roleLabel,
        roleKind: 'supervisor',
        sectorName: sp.sectorName,
        managedSectors: [sp.sectorName],
        assignedCategories: sp.hasExplicitCategories ? Array.from(sp.assignedCats.values()) : [],
        isAutoTarget: false,
        target: part.target,
        sold: part.sold,
        industrialApplicable: part.industrialApplicable,
        commercialApplicable: part.commercialApplicable,
        extraGroups: part.extraGroups,
        achievedItems: sp.achievedItems,
      })
    );
  }

  for (const rp of allAuthReps) {
    if (!isSectorVisible(rp.sectorName)) continue;
    const part = buildSingleSectorSplitAndExtras(rp.sectorName, rp.sold, rp.target);
    participants.push(
      toRow({
        participantKey: rp.participantKey,
        employeeCode: rp.employeeCode,
        employeeName: rp.employeeName,
        roleLabel: 'مندوب مبيعات',
        roleKind: 'sales_rep',
        sectorName: rp.sectorName,
        managedSectors: [rp.sectorName],
        assignedCategories: [],
        isAutoTarget: false,
        target: part.target,
        sold: part.sold,
        industrialApplicable: part.industrialApplicable,
        commercialApplicable: part.commercialApplicable,
        extraGroups: part.extraGroups,
        achievedItems: rp.achievedItems,
      })
    );
  }

  // Final Fail-Closed safety gate on the assembled participants list (BEFORE sorting, counting, or exporting).
  // Guarantees NO `sales_rep` with status != «نشط» (when status column exists) or marked «غير نشط» anywhere
  // in `sales_reps` can ever survive from saved targets, category_targets, or historical rows.
  const finalParticipants = participants.filter((p) => {
    if (p.roleKind !== 'sales_rep') return true;
    if (!hasActiveRepRoster) return true;
    const resolvedStatus = resolveCanonicalRepStatus(p.sectorName, p.employeeCode);
    if (!resolvedStatus.found) {
      recordExcludedRep(excludedUnlistedRepKeysBySec, p.sectorName, p.employeeCode);
      return false;
    }
    const statusCls = classifyRepStatus(resolvedStatus.status);
    if (statusCls === 'inactive') {
      recordExcludedRep(excludedInactiveRepKeysBySec, p.sectorName, p.employeeCode);
      return false;
    }
    if (hasExplicitRepStatusColumn && statusCls !== 'active') {
      recordExcludedRep(excludedUnknownStatusRepKeysBySec, p.sectorName, p.employeeCode);
      return false;
    }
    return true;
  });
  participants.length = 0;
  participants.push(...finalParticipants);

  const roleOrder: Record<CompetitionParticipantRow['roleKind'], number> = {
    department_manager: 0,
    sector_manager: 1,
    supervisor: 2,
    sales_rep: 3,
  };

  participants.sort((a, b) => {
    const rDiff = roleOrder[a.roleKind] - roleOrder[b.roleKind];
    if (rDiff !== 0) return rDiff;
    const sDiff = b.soldStandardQty - a.soldStandardQty;
    if (sDiff !== 0) return sDiff;
    return a.employeeName.localeCompare(b.employeeName, 'ar');
  });

  // Non-overlapping summary across visible sectors
  let totalStandardSoldQty = 0;
  let totalIndustrialSoldQty = 0;
  let totalCommercialSoldQty = 0;
  let totalTargetQty = 0;
  let totalIndustrialTargetQty = 0;
  let totalCommercialTargetQty = 0;
  const summaryExtraAccum = new Map<string, { sold: number; target: number; itemCount: number }>();
  for (const def of extraGroupDefs) {
    summaryExtraAccum.set(def.key, { sold: 0, target: 0, itemCount: 0 });
  }

  const routeSummarySlot = (dest: SlotDestination, sVal: number, tVal: number) => {
    if (dest.kind === 'primary1') {
      totalIndustrialSoldQty += sVal;
      totalIndustrialTargetQty += tVal;
    } else if (dest.kind === 'primary2') {
      totalCommercialSoldQty += sVal;
      totalCommercialTargetQty += tVal;
    } else {
      const acc = summaryExtraAccum.get(dest.key);
      if (acc) {
        acc.sold += sVal;
        acc.target += tVal;
      }
    }
  };

  for (const sec of visibleSectors) {
    const ss = sectorSplitMap.get(sec);
    const rt = sectorRollupTarget(sec);
    if (ss) {
      totalStandardSoldQty += ss.total;
    }
    totalTargetQty += rt.total;

    routeSummarySlot(slotDestMap.get(`${sec}::1`) ?? { kind: 'primary1' }, ss?.ind ?? 0, rt.ind);
    routeSummarySlot(slotDestMap.get(`${sec}::2`) ?? { kind: 'primary2' }, ss?.com ?? 0, rt.com);
  }

  const roundedSoldTotal = roundQty(totalStandardSoldQty);
  const roundedIndSoldTotal = roundQty(totalIndustrialSoldQty);
  const roundedComSoldTotal = roundQty(totalCommercialSoldQty);
  const roundedTargetTotal = roundQty(totalTargetQty);
  const roundedIndTargetTotal = roundQty(totalIndustrialTargetQty);
  const roundedComTargetTotal = roundQty(totalCommercialTargetQty);

  const visibleFallbackToLegacy = visibleSectors.some((sec) => !sectorsWithExplicitItems.has(sec));
  const filteredSelectedItems =
    sectorFilter.mode === 'UNLINKED'
      ? []
      : sectorFilter.mode === 'ALL'
        ? selectedComp.items.filter((ci) => {
            const sec = normalizeCompetitionItemSector(ci.sector);
            if (!sec) return visibleFallbackToLegacy;
            return true;
          })
        : selectedComp.items.filter((ci) => {
            const sec = normalizeCompetitionItemSector(ci.sector);
            if (!sec) return visibleFallbackToLegacy;
            return visibleSectorsSet.has(sec);
          });

  let group1ItemCount = 0;
  let group2ItemCount = 0;
  for (const ci of filteredSelectedItems) {
    const sec = normalizeCompetitionItemSector(ci.sector);
    const exactCode = normalizeCode(ci.itemCode);
    const trimmedCode = stripLeadingZeros(exactCode);
    const meta = exactCode
      ? itemByExact.get(exactCode) ?? (trimmedCode ? itemByTrimmed.get(trimmedCode) : undefined)
      : undefined;
    const classAType = meta?.classAType ?? ci.classAType ?? 'other';
    const effGroup =
      ci.itemGroup === 1 || ci.itemGroup === 2
        ? ci.itemGroup
        : classAType === 'industrial'
          ? 1
          : classAType === 'commercial'
            ? 2
            : 0;
    if (effGroup !== 1 && effGroup !== 2) continue;
    if (!sec) {
      if (effGroup === 1) group1ItemCount++;
      else group2ItemCount++;
      continue;
    }
    const dest = slotDestMap.get(`${sec}::${effGroup}`);
    if (!dest || dest.kind === 'primary1') {
      if (!dest && effGroup === 2) group2ItemCount++;
      else group1ItemCount++;
    } else if (dest.kind === 'primary2') {
      group2ItemCount++;
    } else {
      const acc = summaryExtraAccum.get(dest.key);
      if (acc) acc.itemCount++;
    }
  }

  const summaryExtraGroups: CompetitionExtraGroupSummary[] = extraGroupDefs.map((def) => {
    const acc = summaryExtraAccum.get(def.key)!;
    const sQty = roundQty(acc.sold);
    const tQty = roundQty(acc.target);
    return {
      key: def.key,
      label: def.label,
      slot: def.slot,
      sectors: def.sectors,
      itemCount: acc.itemCount,
      soldQty: sQty,
      targetQty: tQty,
      achievementPct: calculateQtyAchievementPct(sQty, tQty),
    };
  });

  let visibleRawTotalStandardQty = 0;
  for (const sec of visibleSectors) {
    visibleRawTotalStandardQty += rawTotalBySector.get(sec) ?? 0;
  }
  const roundedVisibleRawTotal = roundQty(visibleRawTotalStandardQty);
  const directVisible = visibleSectorsSet.has(DIRECT_SUPPLY_CANON);
  const centralVisible = visibleSectorsSet.has(CENTRAL_SUPPLY_CANON);
  const supervisorDiagRows = Array.from(supMap.values())
    .filter((sp) => isSectorVisible(sp.sectorName))
    .map((sp) => {
      const rule = resolveSupervisorAttributionRule(sp.sectorName, sp.employeeName);
      const bCount = supDefinedBranchSets.get(`${sp.sectorName}::${sp.normName}`)?.size ?? 0;
      return {
        sectorName: sp.sectorName,
        supervisorName: sp.employeeName,
        branchCount: bCount,
        mode: rule.mode,
        soldStandardQty: roundQty(sp.sold.total),
      };
    });

  const directSupplyManagerDiagRows: CompetitionDirectSupplyManagerDiagnosticRow[] = [];
  if (directVisible) {
    for (const sm of secMgrMap.values()) {
      if (sm.sectorName !== DIRECT_SUPPLY_CANON) continue;
      const rule = resolveSupervisorAttributionRule(sm.sectorName, sm.employeeName);
      if (rule.mode !== 'sector_class_filter' || !rule.itemClass) continue;
      directSupplyManagerDiagRows.push({
        employeeName: sm.employeeName,
        roleKind: 'sector_manager',
        requiredClass: rule.itemClass,
        rawMatchedRowCount: rule.itemClass === 'industrial' ? directIndRawMatchCount : directComRawMatchCount,
        normalizedMatchedRowCount: rule.itemClass === 'industrial' ? directIndNormMatchCount : directComNormMatchCount,
        soldStandardQty: roundQty(sm.sold.total),
      });
    }
    for (const sp of supMap.values()) {
      if (sp.sectorName !== DIRECT_SUPPLY_CANON) continue;
      const rule = resolveSupervisorAttributionRule(sp.sectorName, sp.employeeName);
      if (rule.mode !== 'sector_class_filter' || !rule.itemClass) continue;
      directSupplyManagerDiagRows.push({
        employeeName: sp.employeeName,
        roleKind: 'supervisor',
        requiredClass: rule.itemClass,
        rawMatchedRowCount: rule.itemClass === 'industrial' ? directIndRawMatchCount : directComRawMatchCount,
        normalizedMatchedRowCount: rule.itemClass === 'industrial' ? directIndNormMatchCount : directComNormMatchCount,
        soldStandardQty: roundQty(sp.sold.total),
      });
    }
  }

  let inactiveRepCount = 0;
  let unknownRepStatusCount = 0;
  let unlistedRepCount = 0;
  for (const sec of visibleSectors) {
    inactiveRepCount += excludedInactiveRepKeysBySec.get(sec)?.size ?? 0;
    unknownRepStatusCount += excludedUnknownStatusRepKeysBySec.get(sec)?.size ?? 0;
    unlistedRepCount += excludedUnlistedRepKeysBySec.get(sec)?.size ?? 0;
  }
  const excludedRepCount = inactiveRepCount + unknownRepStatusCount + unlistedRepCount;

  let directSupplyReconciliation: CompetitionDirectSupplyReconciliation | undefined;
  if (directVisible) {
    const dsSectorTotalQty = roundQty(sectorSplitMap.get(DIRECT_SUPPLY_CANON)?.total ?? 0);
    const dsSupRows = supervisorDiagRows.filter(
      (s) => s.sectorName === DIRECT_SUPPLY_CANON && s.mode === 'branch_assigned_both_groups'
    );
    const dsSupSumQty = roundQty(dsSupRows.reduce((acc, s) => acc + s.soldStandardQty, 0));
    const dsSupDiffQty = roundQty(dsSectorTotalQty - dsSupSumQty);

    const dsMgrRows = directSupplyManagerDiagRows.filter((m) => m.roleKind === 'sector_manager');
    const dsMgrSumQty = roundQty(dsMgrRows.reduce((acc, m) => acc + m.soldStandardQty, 0));
    const dsMgrDiffQty = roundQty(dsSectorTotalQty - dsMgrSumQty);

    directSupplyReconciliation = {
      sectorTotalQty: dsSectorTotalQty,
      supervisorSumQty: dsSupSumQty,
      supervisorDiffQty: dsSupDiffQty,
      supervisorsMatchSectorTotal: Math.abs(dsSupDiffQty) <= 0.01,
      sectorManagerSumQty: dsMgrSumQty,
      sectorManagerDiffQty: dsMgrDiffQty,
      sectorManagersMatchSectorTotal: Math.abs(dsMgrDiffQty) <= 0.01,
      sharedStandardQty: roundQty(sharedStandardQty),
      unlinkedStandardQty: roundQty(unlinkedStandardQty),
      unclassifiedStandardQty: roundQty(directSupplyUnclassifiedQty),
      supervisorNames: dsSupRows.map((s) => s.supervisorName),
      sectorManagerNames: dsMgrRows.map((m) => m.employeeName),
    };
  }

  const attributionDiagnostics: CompetitionAttributionDiagnostics = {
    rawTotalStandardQty: roundedVisibleRawTotal,
    uniqueSectorTotalStandardQty: roundedSoldTotal,
    invariantOk: Math.abs(roundedVisibleRawTotal - roundedSoldTotal) <= 0.01,
    sharedBranchCodes: directVisible ? Array.from(sharedBranchCodesSet).sort() : [],
    unlinkedBranchCodes: directVisible ? Array.from(unlinkedBranchCodesSet).sort() : [],
    sharedRecordCount: directVisible ? sharedRecordCount : 0,
    unlinkedRecordCount: directVisible ? unlinkedRecordCount : 0,
    sharedStandardQty: directVisible ? roundQty(sharedStandardQty) : 0,
    unlinkedStandardQty: directVisible ? roundQty(unlinkedStandardQty) : 0,
    sharedIndustrialQty: directVisible ? roundQty(sharedIndustrialQty) : 0,
    sharedCommercialQty: directVisible ? roundQty(sharedCommercialQty) : 0,
    unlinkedIndustrialQty: directVisible ? roundQty(unlinkedIndustrialQty) : 0,
    unlinkedCommercialQty: directVisible ? roundQty(unlinkedCommercialQty) : 0,
    centralSupplyUnclassifiedQty: centralVisible ? roundQty(centralSupplyUnclassifiedQty) : 0,
    centralSupplyUnclassifiedCount: centralVisible ? centralSupplyUnclassifiedCount : 0,
    directSupplyUnclassifiedQty: directVisible ? roundQty(directSupplyUnclassifiedQty) : 0,
    directSupplyUnclassifiedCount: directVisible ? directSupplyUnclassifiedCount : 0,
    excludedRepCount,
    inactiveRepCount,
    unknownRepStatusCount,
    unlistedRepCount,
    directSupplyManagers: directSupplyManagerDiagRows,
    ...(directSupplyReconciliation ? { directSupplyReconciliation } : {}),
    supervisors: supervisorDiagRows,
  };

  return {
    competition: selectedComp,
    competitions,
    catalogItems,
    participants,
    availableSectors,
    attributionDiagnostics,
    groupDefinitions: {
      group1Label: primaryGroup1Label,
      group2Label: primaryGroup2Label,
      group1Sectors,
      group2Sectors,
      group1SectorSlots,
      group2SectorSlots,
      extraGroups: extraGroupDefs,
    },
    summary: {
      totalSelectedItems: filteredSelectedItems.length,
      totalTeamMembers: participants.length,
      totalStandardSoldQty: roundedSoldTotal,
      totalTargetQty: roundedTargetTotal,
      overallAchievementPct: calculateQtyAchievementPct(roundedSoldTotal, roundedTargetTotal),
      totalIndustrialSoldQty: roundedIndSoldTotal,
      totalCommercialSoldQty: roundedComSoldTotal,
      totalIndustrialTargetQty: roundedIndTargetTotal,
      totalCommercialTargetQty: roundedComTargetTotal,
      industrialAchievementPct: calculateQtyAchievementPct(roundedIndSoldTotal, roundedIndTargetTotal),
      commercialAchievementPct: calculateQtyAchievementPct(roundedComSoldTotal, roundedComTargetTotal),
      group1ItemCount,
      group2ItemCount,
      ...(summaryExtraGroups.length > 0 ? { extraGroups: summaryExtraGroups } : {}),
    },
  };
}
