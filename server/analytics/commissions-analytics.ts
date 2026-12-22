import type Database from 'better-sqlite3';
import type {
  CommissionParticipantRow,
  CommissionRulesConfig,
  CommissionsAnalyticsResponse,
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
import { AuthorizationError } from '../../src/utils/errors.ts';
import {
  COMMISSION_ROLE_LABELS,
  createDefaultCommissionRules,
  evaluateCommissionForParticipant,
  sanitizeCommissionRules,
} from '../../src/utils/commissions.ts';
import {
  getDepartmentManagerRules,
  matchDepartmentManagerRule,
  resolveDepartmentManagerSectorsWithRules,
} from '../../src/utils/dept-manager-rules.ts';
import {
  classifySupervisorItemClassExclusive,
  isMeaningfulSupervisorName,
  resolveSupervisorAttributionRule,
} from '../../src/utils/supervisor-rules.ts';
import { parseSectorFilter } from '../../src/utils/sector-filter.ts';
import {
  type AnalyticsFilterParams,
  calculateAchievementPct,
  extractValidMonthKey,
  getActiveBatch,
} from './core-utils.ts';
import {
  getBranchesAnalytics,
} from './sales-analytics.ts';
import {
  buildItemCategoryTargetKey,
  getItemCategoriesAnalytics,
  getRepsAnalytics,
  getSavedRepTargetMode,
  isDepartmentManagerJobTitle,
  isSupervisorJobTitle,
  loadScopedItemCategoryTargetResolver,
} from './targets-analytics.ts';
import {
  buildScopeFilter,
  resolveAuthorizedSectors,
  resolveSectorTargetsForScope,
} from './sectors-scope.ts';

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

  const itemDefRows = db
    .prepare(
      `SELECT item_code, COALESCE(category_name, '') AS category_name, COALESCE(chains_category, '') AS chains_category
       FROM items
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    item_code: string;
    category_name: string;
    chains_category: string;
  }>;
  const itemClassByExact = new Map<string, { categoryName: string; chainsCategory: string }>();
  const itemClassByTrimmed = new Map<string, { categoryName: string; chainsCategory: string }>();
  for (const it of itemDefRows) {
    const exact = normalizeCode(it.item_code);
    if (!exact) continue;
    const entry = { categoryName: it.category_name, chainsCategory: it.chains_category };
    if (!itemClassByExact.has(exact)) itemClassByExact.set(exact, entry);
    const trimmed = stripLeadingZeros(exact);
    if (trimmed && !itemClassByTrimmed.has(trimmed)) itemClassByTrimmed.set(trimmed, entry);
  }
  const branchSupsBySecCode = new Map<string, Set<string>>();
  const chainCodeSupsBySec = new Map<string, Set<string>>();
  const chainNameSupsBySec = new Map<string, Set<string>>();
  for (const b of branchRows) {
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
        COALESCE(sr.item_code, '') AS item_code,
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
        COALESCE(NULLIF(sr.resolved_rep_code, ''), sr.rep_code, ''),
        COALESCE(sr.item_code, '')`
    )
    .all(...fullAuthScope.args) as Array<{
    resolved_sector: string;
    billing_date: string;
    branch_code: string;
    payer_code: string;
    chain_name: string;
    rep_code: string;
    item_code: string;
    sales: number;
    tax: number;
  }>;

  const sectorSalesMap = new Map<string, { sales: number; tax: number }>();
  const supervisorSalesMap = new Map<string, { sales: number; tax: number }>();
  const branchSupSalesMap = new Map<string, { sales: number; tax: number }>();
  const sectorClassSalesMap = new Map<string, { sales: number; tax: number }>();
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

    const normItemCode = normalizeCode(r.item_code);
    const itemCls = normItemCode
      ? itemClassByExact.get(normItemCode) ?? itemClassByTrimmed.get(stripLeadingZeros(normItemCode))
      : undefined;
    // Mutually-exclusive pre-aggregation classification (zero overlap)
    const exclusiveClass = classifySupervisorItemClassExclusive(itemCls);
    if (exclusiveClass === 'industrial') {
      const k = `${sec}::industrial`;
      const b = sectorClassSalesMap.get(k) ?? { sales: 0, tax: 0 };
      b.sales += r.sales;
      b.tax += r.tax;
      sectorClassSalesMap.set(k, b);
    } else if (exclusiveClass === 'commercial') {
      const k = `${sec}::commercial`;
      const b = sectorClassSalesMap.get(k) ?? { sales: 0, tax: 0 };
      b.sales += r.sales;
      b.tax += r.tax;
      sectorClassSalesMap.set(k, b);
    }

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
    const canonB = canonicalCompareCode(normalizeCode(r.branch_code) || String(r.branch_code || '').trim());
    const canonChainCode = canonicalCompareCode(payerKey);
    const normChainNameKey = normalizeArabicName(r.chain_name || effPeriodChain?.chainName || chainDef?.chain_name || '');
    const chainCodeMatch = canonChainCode ? chainCodeSupsBySec.get(`${sec}::${canonChainCode}`) : undefined;
    const chainNameMatch =
      !chainCodeMatch && normChainNameKey ? chainNameSupsBySec.get(`${sec}::${normChainNameKey}`) : undefined;
    const branchMatch = canonB ? branchSupsBySecCode.get(`${sec}::${canonB}`) : undefined;
    const isDirectSupply = sec === canonicalizeSectorName('التوريد المباشر');
    const directMatchedSups = isDirectSupply ? chainCodeMatch ?? chainNameMatch ?? branchMatch : undefined;
    const branchSupNorm = isDirectSupply
      ? directMatchedSups && directMatchedSups.size === 1
        ? Array.from(directMatchedSups)[0]
        : ''
      : (() => {
          const isSharedBranch = Boolean(branchMatch && branchMatch.size > 1);
          const strictBranchSup =
            (effPeriodBranch?.supervisorName && isMeaningfulSupervisorName(effPeriodBranch.supervisorName)
              ? effPeriodBranch.supervisorName
              : '') ||
            (branchDef && matchSec(branchDef.sector_name) && isMeaningfulSupervisorName(branchDef.supervisor_name)
              ? branchDef.supervisor_name
              : '') ||
            (branchDef?.supervisor_name && isMeaningfulSupervisorName(branchDef.supervisor_name)
              ? branchDef.supervisor_name
              : '');
          return !isSharedBranch ? normalizeArabicName(strictBranchSup) : '';
        })();
    if (branchSupNorm) {
      const bKey = `${sec}::${branchSupNorm}`;
      const bb = branchSupSalesMap.get(bKey) ?? { sales: 0, tax: 0 };
      bb.sales += r.sales;
      bb.tax += r.tax;
      branchSupSalesMap.set(bKey, bb);
    }
    const supNorm = normalizeArabicName(supName);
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
    const attrRule = resolveSupervisorAttributionRule(entry.sectorName, entry.supervisorName);
    const salesBucket =
      attrRule.mode === 'branch_assigned_both_groups'
        ? (branchSupSalesMap.get(supKey) ?? { sales: 0, tax: 0 })
        : attrRule.mode === 'full_sector_both_groups'
          ? (sectorSalesMap.get(entry.sectorName) ?? { sales: 0, tax: 0 })
          : attrRule.mode === 'sector_class_filter' && attrRule.itemClass
            ? (sectorClassSalesMap.get(`${entry.sectorName}::${attrRule.itemClass}`) ?? { sales: 0, tax: 0 })
            : (supervisorSalesMap.get(supKey) ?? { sales: 0, tax: 0 });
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
      const attrRule = resolveSupervisorAttributionRule(sec, dm.employeeName);
      const sb =
        attrRule.mode === 'sector_class_filter' && attrRule.itemClass
          ? sectorClassSalesMap.get(`${sec}::${attrRule.itemClass}`)
          : sectorSalesMap.get(sec);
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


