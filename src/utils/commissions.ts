import type {
  CommissionBasis,
  CommissionParticipantRow,
  CommissionRoleKind,
  CommissionRoleRule,
  CommissionRulesConfig,
} from '../types/bi.ts';

export const COMMISSION_ROLE_ORDER: CommissionRoleKind[] = [
  'sales_rep',
  'supervisor',
  'department_manager',
];

export const COMMISSION_ROLE_LABELS: Record<CommissionRoleKind, string> = {
  sales_rep: 'مندوب بيع',
  supervisor: 'مشرف',
  department_manager: 'مدير إدارة',
};

export function createDefaultCommissionRules(): CommissionRulesConfig {
  return {
    updatedAt: '',
    roles: {
      sales_rep: {
        roleKind: 'sales_rep',
        roleLabel: 'مندوب بيع',
        enabled: true,
        minAchievementPct: 80,
        baseRatePct: 0.5,
        highThresholdPct: 100,
        highRatePct: 0.75,
        fixedBonusOnTarget: 0,
        basis: 'sales',
      },
      supervisor: {
        roleKind: 'supervisor',
        roleLabel: 'مشرف',
        enabled: true,
        minAchievementPct: 85,
        baseRatePct: 0.25,
        highThresholdPct: 100,
        highRatePct: 0.4,
        fixedBonusOnTarget: 0,
        basis: 'sales',
      },
      department_manager: {
        roleKind: 'department_manager',
        roleLabel: 'مدير إدارة',
        enabled: true,
        minAchievementPct: 90,
        baseRatePct: 0.15,
        highThresholdPct: 100,
        highRatePct: 0.25,
        fixedBonusOnTarget: 0,
        basis: 'sales',
      },
    },
  };
}

function clampFinite(val: unknown, fallback: number, min = 0, max = 1_000_000_000): number {
  const num = Number(val);
  if (!Number.isFinite(num)) return fallback;
  return Math.min(max, Math.max(min, Number(num.toFixed(4))));
}

function sanitizeBasis(raw: unknown, fallback: CommissionBasis): CommissionBasis {
  return raw === 'net_after_tax' ? 'net_after_tax' : raw === 'sales' ? 'sales' : fallback;
}

export function sanitizeCommissionRules(input: unknown): CommissionRulesConfig {
  const defaults = createDefaultCommissionRules();
  if (!input || typeof input !== 'object') {
    return defaults;
  }

  const obj = input as Partial<CommissionRulesConfig>;
  const rawRoles = (obj.roles && typeof obj.roles === 'object' ? obj.roles : {}) as Partial<
    Record<CommissionRoleKind, Partial<CommissionRoleRule>>
  >;

  const nextRoles: Record<CommissionRoleKind, CommissionRoleRule> = {
    sales_rep: { ...defaults.roles.sales_rep },
    supervisor: { ...defaults.roles.supervisor },
    department_manager: { ...defaults.roles.department_manager },
  };

  for (const kind of COMMISSION_ROLE_ORDER) {
    const def = defaults.roles[kind];
    const r = rawRoles[kind];
    if (!r || typeof r !== 'object') continue;
    const minAch = clampFinite(r.minAchievementPct, def.minAchievementPct, 0, 1000);
    const highThreshold = Math.max(minAch, clampFinite(r.highThresholdPct, def.highThresholdPct, 0, 1000));
    nextRoles[kind] = {
      roleKind: kind,
      roleLabel: COMMISSION_ROLE_LABELS[kind],
      enabled: typeof r.enabled === 'boolean' ? r.enabled : def.enabled,
      minAchievementPct: minAch,
      baseRatePct: clampFinite(r.baseRatePct, def.baseRatePct, 0, 100),
      highThresholdPct: highThreshold,
      highRatePct: clampFinite(r.highRatePct, def.highRatePct, 0, 100),
      fixedBonusOnTarget: clampFinite(r.fixedBonusOnTarget, def.fixedBonusOnTarget, 0, 10_000_000),
      basis: sanitizeBasis(r.basis, def.basis),
    };
  }

  return {
    updatedAt: typeof obj.updatedAt === 'string' ? obj.updatedAt : '',
    roles: nextRoles,
  };
}

export function evaluateCommissionForParticipant(
  row: Pick<
    CommissionParticipantRow,
    'roleKind' | 'target' | 'sales' | 'tax' | 'netAfterTaxSales' | 'achievementPct'
  >,
  rules: CommissionRulesConfig
): {
  eligible: boolean;
  tierLabel: string;
  appliedRatePct: number;
  fixedBonusApplied: number;
  commissionAmount: number;
} {
  const rule = rules.roles[row.roleKind] ?? createDefaultCommissionRules().roles[row.roleKind];
  const calcBase =
    rule.basis === 'net_after_tax'
      ? Math.max(0, Number.isFinite(row.netAfterTaxSales) ? row.netAfterTaxSales : row.sales - row.tax)
      : Math.max(0, Number.isFinite(row.sales) ? row.sales : 0);

  if (!rule.enabled) {
    return {
      eligible: false,
      tierLabel: 'مستبعد من القواعد',
      appliedRatePct: 0,
      fixedBonusApplied: 0,
      commissionAmount: 0,
    };
  }

  if (!Number.isFinite(row.target) || row.target <= 0 || row.achievementPct === null || !Number.isFinite(row.achievementPct)) {
    return {
      eligible: false,
      tierLabel: 'لا يوجد تارجت محدد',
      appliedRatePct: 0,
      fixedBonusApplied: 0,
      commissionAmount: 0,
    };
  }

  if (row.achievementPct < rule.minAchievementPct) {
    return {
      eligible: false,
      tierLabel: `غير مستحق (أقل من ${rule.minAchievementPct}%)`,
      appliedRatePct: 0,
      fixedBonusApplied: 0,
      commissionAmount: 0,
    };
  }

  if (row.achievementPct >= rule.highThresholdPct) {
    const rate = rule.highRatePct;
    const bonus = rule.fixedBonusOnTarget;
    const commissionAmount = Number(Math.max(0, calcBase * (rate / 100) + bonus).toFixed(2));
    return {
      eligible: true,
      tierLabel: `شريحة التميز (≥ ${rule.highThresholdPct}%)`,
      appliedRatePct: rate,
      fixedBonusApplied: bonus,
      commissionAmount,
    };
  }

  const rate = rule.baseRatePct;
  const commissionAmount = Number(Math.max(0, calcBase * (rate / 100)).toFixed(2));
  return {
    eligible: true,
    tierLabel: `الشريحة الأساسية (${rule.minAchievementPct}% - ${rule.highThresholdPct}%)`,
    appliedRatePct: rate,
    fixedBonusApplied: 0,
    commissionAmount,
  };
}

export interface CommissionSummaryKpis {
  totalTarget: number;
  totalSales: number;
  totalTax: number;
  totalCommission: number;
  overallAchievementPct: number | null;
  commissionToSalesPct: number | null;
  eligibleCount: number;
  ineligibleCount: number;
  withTargetCount: number;
  isDeduplicated: boolean;
}

export function computeCommissionSummaryKpis(
  participants: readonly CommissionParticipantRow[],
  roleFilter: 'ALL' | CommissionRoleKind = 'ALL'
): CommissionSummaryKpis {
  const distinctRoles = new Set<CommissionRoleKind>();
  for (const p of participants) {
    distinctRoles.add(p.roleKind);
  }
  const isDeduplicated = roleFilter === 'ALL' && distinctRoles.size > 1;

  let totalTarget = 0;
  let totalSales = 0;
  let totalTax = 0;
  let totalCommission = 0;
  let eligibleCount = 0;
  let ineligibleCount = 0;
  let withTargetCount = 0;

  if (!isDeduplicated) {
    for (const p of participants) {
      totalTarget += p.target;
      totalSales += p.sales;
      totalTax += p.tax;
      totalCommission += p.commissionAmount;
      if (p.target > 0) withTargetCount += 1;
      if (p.eligible) eligibleCount += 1;
      else ineligibleCount += 1;
    }
  } else {
    const coveredBySup = new Set<string>();
    const coveredByRep = new Set<string>();
    const normSecKey = (v: string) => String(v || '').trim();
    for (const p of participants) {
      const secs =
        p.managedSectors.length > 0
          ? p.managedSectors.map(normSecKey).filter(Boolean)
          : normSecKey(p.sectorName)
            ? [normSecKey(p.sectorName)]
            : [];
      if (p.roleKind === 'supervisor') {
        for (const s of secs) coveredBySup.add(s);
      } else if (p.roleKind === 'sales_rep') {
        for (const s of secs) coveredByRep.add(s);
      }
    }

    for (const p of participants) {
      totalCommission += p.commissionAmount;
      if (p.target > 0) withTargetCount += 1;
      if (p.eligible) eligibleCount += 1;
      else ineligibleCount += 1;

      const sec = normSecKey(p.sectorName);
      const coveredSectors =
        p.managedSectors.length > 0 ? p.managedSectors.map(normSecKey).filter(Boolean) : sec ? [sec] : [];
      let includeVolume = false;
      if (p.roleKind === 'supervisor') {
        includeVolume = true;
      } else if (p.roleKind === 'sales_rep') {
        includeVolume = coveredSectors.length === 0 || coveredSectors.every((s) => !coveredBySup.has(s));
      } else {
        includeVolume =
          coveredSectors.length === 0 ||
          coveredSectors.every((s) => !coveredBySup.has(s) && !coveredByRep.has(s));
      }

      if (includeVolume) {
        totalTarget += p.target;
        totalSales += p.sales;
        totalTax += p.tax;
      }
    }
  }

  const denom = totalTarget - totalTax;
  const overallAchievementPct = denom > 0 ? Number(((totalSales / denom) * 100).toFixed(2)) : null;
  const commissionToSalesPct = totalSales > 0 ? Number(((totalCommission / totalSales) * 100).toFixed(2)) : null;

  return {
    totalTarget: Number(totalTarget.toFixed(2)),
    totalSales: Number(totalSales.toFixed(2)),
    totalTax: Number(totalTax.toFixed(2)),
    totalCommission: Number(totalCommission.toFixed(2)),
    overallAchievementPct,
    commissionToSalesPct,
    eligibleCount,
    ineligibleCount,
    withTargetCount,
    isDeduplicated,
  };
}

