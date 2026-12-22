import type Database from 'better-sqlite3';
import type {
  ComprehensiveAuditReport,
  DiagnosticIssueExample,
  DiagnosticLevelKey,
  ValidationDiagnosticLevel,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalCompareCode,
  canonicalizeSectorName,
  extractMonthKey,
  normalizeArabic,
  normalizeCode,
} from './sheet-utils.ts';
import {
  loadEntityPeriodIndex,
  type PeriodHistoryIndex,
} from './period-history.ts';

export interface AuditChainEntry {
  chainCode: string;
  chainName: string;
  departmentName: string;
  sectorName: string;
  supervisorName: string;
  hasExplicitDept?: boolean;
}

export interface AuditEffBranch {
  branchCode: string;
  branchName: string;
  sectorName: string;
  branchTarget: number;
  chainCode: string;
  chainName: string;
  repCode: string;
  repName: string;
  supervisorName: string;
  periodKey?: string;
}

export interface AuditEffRep {
  repCode: string;
  repName: string;
  sectorName: string;
  supervisorName: string;
  monthlyTarget: number;
  repStatus?: string | null;
}

export interface AuditItemDef {
  itemCode: string;
  itemName: string;
  categoryName: string;
  brandName: string;
  unitName: string;
  chainsCategory: string;
  armyCategory: string;
  topRetailCategory: string;
}

export interface AuditCategoryTarget {
  sectorName: string;
  jobTitle: string;
  employeeCode: string;
  employeeName: string;
  categoryName: string;
  targetValue: number;
}

export interface AuditCompItem {
  compName: string;
  sector: string;
  itemCode: string;
  itemName: string;
  equivalentFactor: number;
}

export interface AuditSalesRow {
  sourceType: 'VF05N' | 'ZSALES';
  billingDate: string;
  monthKey: string;
  payerCode: string;
  payerName: string;
  soldToCode: string;
  soldToName: string;
  itemCode: string;
  itemName: string;
  repCode: string;
  salesValue: number;
  resolvedSector: string | null;
}

export interface ComprehensiveAuditInputs {
  effSectorsSet: Set<string>;
  effChainsMap: Map<string, AuditChainEntry>;
  effChainsTrimmed: Map<string, AuditChainEntry>;
  effChainsByName: Map<string, AuditChainEntry>;
  effBranchesMap: Map<string, AuditEffBranch>;
  effBranchesByCode: Map<string, AuditEffBranch>;
  effBranchesTrimmed: Map<string, AuditEffBranch>;
  effBranchesBySectorCode: Map<string, AuditEffBranch>;
  effRepsMap: Map<string, AuditEffRep>;
  effRepsTrimmed: Map<string, AuditEffRep>;
  effItemsMap: Map<string, AuditItemDef>;
  effItemsTrimmed: Map<string, AuditItemDef>;
  effCatTargets: AuditCategoryTarget[];
  activeCompItems: AuditCompItem[];
  workbookPeriodLookup: PeriodHistoryIndex;
  vf05nRows: AuditSalesRow[];
  zsalesRows: AuditSalesRow[];
  invalidCatTargetKeys?: Set<string>;
}

const normAuditCatText = (v: string) =>
  normalizeArabic(
    String(v || '')
      .replace(/\s+(?:و|&|\+|\/|\\)\s+/g, '+')
      .replace(/[+&/\\،,\-–—]+/g, '+')
  ).replace(/\s+/g, '');

const classifyAuditClassA = (raw: string): 'industrial' | 'commercial' | 'other' => {
  const norm = normalizeArabic(raw || '');
  if (!norm) return 'other';
  if (norm.includes('صناع') || norm.includes('industrial')) return 'industrial';
  if (norm.includes('تجار') || norm.includes('commercial')) return 'commercial';
  return 'other';
};

const isValidAuditSup = (s: string | null | undefined) => {
  const clean = String(s || '').trim();
  return Boolean(clean) && clean !== 'غير محدد';
};

const isAuditDeptMgrTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مدير ادار') || n.includes('department manager');
};
const isAuditSupTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مشرف') || n.includes('supervisor');
};
const isAuditRepTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مندوب') || n.includes('sales rep') || n.includes('rep');
};

export function computeComprehensiveAuditReport(inputs: ComprehensiveAuditInputs): ComprehensiveAuditReport {
  const {
    effSectorsSet,
    effChainsMap,
    effChainsTrimmed,
    effChainsByName,
    effBranchesMap,
    effBranchesByCode,
    effBranchesTrimmed,
    effBranchesBySectorCode,
    effRepsMap,
    effRepsTrimmed,
    effItemsMap,
    effItemsTrimmed,
    effCatTargets,
    activeCompItems,
    workbookPeriodLookup,
    vf05nRows,
    zsalesRows,
  } = inputs;
  const invalidCatTargetKeys = inputs.invalidCatTargetKeys ?? new Set<string>();

  interface LevelBucket {
    salesAffected: number;
    masterAffected: number;
    salesValue: number;
    examples: Map<string, DiagnosticIssueExample>;
    resolvedExamples: Map<string, DiagnosticIssueExample>;
  }
  const createBucket = (): LevelBucket => ({
    salesAffected: 0,
    masterAffected: 0,
    salesValue: 0,
    examples: new Map(),
    resolvedExamples: new Map(),
  });
  const addIssueExample = (
    bucket: LevelBucket,
    key: string,
    codeOrName: string,
    issueType: string,
    detail: string,
    recordDelta: number,
    salesDelta: number
  ) => {
    const existing = bucket.examples.get(key);
    if (existing) {
      existing.recordCount += recordDelta;
      existing.salesValue += salesDelta;
    } else {
      bucket.examples.set(key, {
        codeOrName,
        issueType,
        detail,
        recordCount: recordDelta,
        salesValue: salesDelta,
      });
    }
  };
  const addResolvedExample = (
    bucket: LevelBucket,
    key: string,
    codeOrName: string,
    issueType: string,
    detail: string,
    recordDelta: number,
    salesDelta: number
  ) => {
    const existing = bucket.resolvedExamples.get(key);
    if (existing) {
      existing.recordCount += recordDelta;
      existing.salesValue += salesDelta;
    } else {
      bucket.resolvedExamples.set(key, {
        codeOrName,
        issueType,
        detail,
        recordCount: recordDelta,
        salesValue: salesDelta,
      });
    }
  };

  const sectorBucket = createBucket();
  const deptBucket = createBucket();
  const supBucket = createBucket();
  const repBucket = createBucket();
  const branchBucket = createBucket();
  const itemBucket = createBucket();

  const lookupChain = (payerCode: string, payerName: string): AuditChainEntry | undefined => {
    const code = normalizeCode(payerCode);
    const canon = code ? canonicalCompareCode(code) : '';
    return (
      (code ? effChainsMap.get(code) ?? (canon ? effChainsTrimmed.get(canon) : undefined) : undefined) ??
      (payerName ? effChainsByName.get(normalizeArabic(payerName)) : undefined) ??
      (code ? effChainsByName.get(normalizeArabic(code)) : undefined)
    );
  };
  const lookupBranch = (soldToCode: string, sectorHint?: string, periodHint?: string): AuditEffBranch | undefined => {
    const code = normalizeCode(soldToCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    const sec = sectorHint ? canonicalizeSectorName(sectorHint) : '';
    const cleanHint = periodHint && /^\d{4}-\d{2}$/.test(periodHint) ? periodHint : '';
    // Prefer exact (branch_code + sector_name + latest period_key <= periodHint) from effBranchesMap
    if (canon) {
      let bestMatch: AuditEffBranch | undefined;
      let bestPeriod = '';
      for (const candidate of effBranchesMap.values()) {
        if (canonicalCompareCode(candidate.branchCode) !== canon) continue;
        const candSec = canonicalizeSectorName(candidate.sectorName);
        if (sec && candSec !== sec) continue;
        const pKey = String(candidate.periodKey || '').trim();
        if (cleanHint && /^\d{4}-\d{2}$/.test(pKey) && pKey > cleanHint) continue;
        if (!bestMatch || pKey >= bestPeriod) {
          bestMatch = candidate;
          bestPeriod = pKey;
        }
      }
      if (bestMatch) return bestMatch;
    }
    if (sec && canon) {
      const secMatch = effBranchesBySectorCode.get(`${sec}::${canon}`);
      if (secMatch) return secMatch;
    }
    if (canon && cleanHint) {
      let bestAnySec: AuditEffBranch | undefined;
      let bestAnyPeriod = '';
      for (const candidate of effBranchesMap.values()) {
        if (canonicalCompareCode(candidate.branchCode) !== canon) continue;
        const pKey = String(candidate.periodKey || '').trim();
        if (/^\d{4}-\d{2}$/.test(pKey) && pKey > cleanHint) continue;
        if (!bestAnySec || pKey >= bestAnyPeriod) {
          bestAnySec = candidate;
          bestAnyPeriod = pKey;
        }
      }
      if (bestAnySec) return bestAnySec;
    }
    return effBranchesByCode.get(code) ?? (canon ? effBranchesTrimmed.get(canon) : undefined);
  };
  const lookupRep = (repCode: string): AuditEffRep | undefined => {
    const code = normalizeCode(repCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    return effRepsMap.get(code) ?? (canon ? effRepsTrimmed.get(canon) : undefined);
  };
  const lookupItem = (itemCode: string): AuditItemDef | undefined => {
    const code = normalizeCode(itemCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    return effItemsMap.get(code) ?? (canon ? effItemsTrimmed.get(canon) : undefined);
  };

  const allSalesRows = [...vf05nRows, ...zsalesRows];
  const seenSectorsWithSales = new Set<string>();
  const hasExplicitCatTargets = effCatTargets.length > 0;
  const catTargetSectorsAvailable = new Set<string>();
  const catTargetNormCatsBySector = new Map<string, Set<string>>();
  const supAssignedSectorsInCatTargets = new Map<string, Set<string>>();
  const normPersonKey = (raw: string) => normalizeArabic(raw).replace(/\s+/g, '');

  const extractSectorsFromField = (rawSector: string): string[] => {
    const trimmed = String(rawSector || '').trim();
    if (!trimmed) return [];
    if (/[+/\\،,&]/.test(trimmed)) {
      const parts = trimmed
        .split(/[+/\\،,&]+/)
        .map((p) => canonicalizeSectorName(p))
        .filter(Boolean);
      if (parts.length > 0) return Array.from(new Set(parts));
    }
    const single = canonicalizeSectorName(trimmed);
    return single ? [single] : [];
  };

  const supSectorFallbackLookup = new Map<string, string>();
  for (const c of effChainsMap.values()) {
    const sn = normPersonKey(c.supervisorName);
    const sec = canonicalizeSectorName(c.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }
  for (const r of effRepsMap.values()) {
    const sn = normPersonKey(r.supervisorName);
    const sec = canonicalizeSectorName(r.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }
  for (const b of effBranchesMap.values()) {
    const sn = normPersonKey(b.supervisorName);
    const sec = canonicalizeSectorName(b.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }

  for (const ct of effCatTargets) {
    const secs = extractSectorsFromField(ct.sectorName);
    const resolvedSecs =
      secs.length > 0
        ? secs
        : !isAuditDeptMgrTitle(ct.jobTitle) && !isAuditRepTitle(ct.jobTitle)
          ? (() => {
              const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
              return fb ? [fb] : [];
            })()
          : [];
    for (const sec of resolvedSecs) {
      catTargetSectorsAvailable.add(sec);
      const normCat = normAuditCatText(ct.categoryName);
      if (normCat) {
        const set = catTargetNormCatsBySector.get(sec) ?? new Set<string>();
        set.add(normCat);
        catTargetNormCatsBySector.set(sec, set);
      }
      if (isAuditSupTitle(ct.jobTitle) || (!isAuditDeptMgrTitle(ct.jobTitle) && !isAuditRepTitle(ct.jobTitle))) {
        const supN = normPersonKey(ct.employeeName);
        if (supN) {
          const sSet = supAssignedSectorsInCatTargets.get(supN) ?? new Set<string>();
          sSet.add(sec);
          supAssignedSectorsInCatTargets.set(supN, sSet);
        }
      }
    }
  }

  const itemNormCatsBySector = new Map<string, Set<string>>();
  const allDefinedChainsNormCats = new Set<string>();
  const allDefinedItemNormCats = new Set<string>();
  for (const it of effItemsMap.values()) {
    const cChain = normAuditCatText(it.chainsCategory);
    if (cChain) {
      allDefinedChainsNormCats.add(cChain);
      allDefinedItemNormCats.add(cChain);
      for (const sec of ['التوريد المباشر', 'التوريد المركزي']) {
        const sSet = itemNormCatsBySector.get(sec) ?? new Set<string>();
        sSet.add(cChain);
        itemNormCatsBySector.set(sec, sSet);
      }
    }
    const cArmy = normAuditCatText(it.armyCategory || it.chainsCategory);
    if (cArmy) {
      allDefinedItemNormCats.add(cArmy);
      const sSet = itemNormCatsBySector.get('الجيش') ?? new Set<string>();
      sSet.add(cArmy);
      itemNormCatsBySector.set('الجيش', sSet);
    }
    const cTop = normAuditCatText(it.topRetailCategory || it.chainsCategory);
    if (cTop) {
      allDefinedItemNormCats.add(cTop);
      const sSet = itemNormCatsBySector.get('التوب ريتيل') ?? new Set<string>();
      sSet.add(cTop);
      itemNormCatsBySector.set('التوب ريتيل', sSet);
    }
  }

  const isMultiSectorScope = (rawSector: string): boolean => {
    const trimmed = String(rawSector || '').trim();
    if (!trimmed) return true;
    const n = normalizeArabic(trimmed);
    if (
      n === 'الكل' ||
      n === 'all' ||
      n.includes('كل القطاعات') ||
      n.includes('جميع القطاعات') ||
      n.includes('متعدد القطاعات') ||
      n === 'متعدد'
    ) {
      return true;
    }
    if (/[+/\\،,&]/.test(trimmed)) {
      const parts = trimmed
        .split(/[+/\\،,&]+/)
        .map((p) => canonicalizeSectorName(p))
        .filter(Boolean);
      if (parts.length >= 2 && parts.every((p) => effSectorsSet.has(p))) {
        return true;
      }
    }
    return false;
  };

  const matchesCategorySet = (nCat: string, catSet: Set<string> | undefined): boolean => {
    if (!nCat || !catSet || catSet.size === 0) return false;
    if (catSet.has(nCat)) return true;
    if (nCat.includes('+')) {
      const parts = nCat.split('+').filter(Boolean);
      if (parts.length > 0 && parts.every((p) => catSet.has(p))) return true;
    }
    return false;
  };

  const soldFlaggedItemKeys = new Set<string>();

  for (const r of allSalesRows) {
    const isVf = r.sourceType === 'VF05N';
    const periodChain = workbookPeriodLookup.resolve('chain', r.payerCode, r.payerName, r.monthKey, r.billingDate);
    const flatChain = lookupChain(r.payerCode, r.payerName);
    const chainDef: AuditChainEntry | undefined = periodChain
      ? {
          chainCode: periodChain.chainCode || periodChain.entityCode,
          chainName: periodChain.chainName || periodChain.entityName,
          departmentName: periodChain.departmentName,
          sectorName: periodChain.sectorName,
          supervisorName: periodChain.supervisorName,
          hasExplicitDept: periodChain.hasExplicitDept ?? Boolean(periodChain.departmentName.trim()),
        }
      : flatChain;

    const rowSecHint = r.resolvedSector || chainDef?.sectorName || '';
    const periodBranch = isVf
      ? workbookPeriodLookup.resolve('branch', r.soldToCode, r.soldToName, r.monthKey, r.billingDate, rowSecHint)
      : undefined;
    const flatBranch = isVf ? lookupBranch(r.soldToCode, rowSecHint, r.monthKey) : undefined;
    const branchDef: AuditEffBranch | undefined = periodBranch
      ? {
          branchCode: periodBranch.entityCode,
          branchName: periodBranch.entityName,
          sectorName: periodBranch.sectorName,
          branchTarget: periodBranch.monthlyTarget,
          chainCode: periodBranch.chainCode,
          chainName: periodBranch.chainName,
          repCode: periodBranch.repCode,
          repName: periodBranch.repName,
          supervisorName: periodBranch.supervisorName,
          periodKey: periodBranch.periodKey,
        }
      : flatBranch;

    const effectiveRepCode = normalizeCode(r.repCode || branchDef?.repCode || '');
    const periodRep = workbookPeriodLookup.resolve('rep', effectiveRepCode, '', r.monthKey, r.billingDate);
    const flatRep = lookupRep(effectiveRepCode);
    const repDef: AuditEffRep | undefined = periodRep
      ? {
          repCode: periodRep.repCode || periodRep.entityCode,
          repName: periodRep.repName || periodRep.entityName,
          sectorName: periodRep.sectorName,
          supervisorName: periodRep.supervisorName,
          monthlyTarget: periodRep.monthlyTarget,
        }
      : flatRep;

    // Prioritize Branches Definition tab (`branches` / `periodBranch`) as Single Source of Truth
    const resolvedSec = canonicalizeSectorName(branchDef?.sectorName || r.resolvedSector || chainDef?.sectorName || '');
    if (resolvedSec) seenSectorsWithSales.add(resolvedSec);

    if (!resolvedSec) {
      sectorBucket.salesAffected++;
      sectorBucket.salesValue += r.salesValue;
      const idKey = normalizeCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون كود)';
      addIssueExample(
        sectorBucket,
        `UNLINKED::${idKey}`,
        r.payerCode ? `${r.payerCode} - ${r.payerName || 'بدون اسم'}` : r.payerName || '(بدون كود عميل)',
        'سجل مبيعات غير مرتبط بقطاع',
        `المصدر ${r.sourceType}: كود العميل/السلسلة غير معرف في تعريف الادارات والقطاعات`,
        1,
        r.salesValue
      );
    } else if (!effSectorsSet.has(resolvedSec)) {
      sectorBucket.salesAffected++;
      sectorBucket.salesValue += r.salesValue;
      addIssueExample(
        sectorBucket,
        `UNKNOWN_SEC::${resolvedSec}`,
        resolvedSec,
        'قطاع غير معرف في جدول القطاعات',
        `ورد في ${r.sourceType} وغير مدرج في ورقة القطاعات`,
        1,
        r.salesValue
      );
    }

    if (!chainDef) {
      deptBucket.salesAffected++;
      deptBucket.salesValue += r.salesValue;
      const idKey = normalizeCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون كود)';
      addIssueExample(
        deptBucket,
        `NO_CHAIN::${idKey}`,
        r.payerCode ? `${r.payerCode} - ${r.payerName || 'بدون اسم'}` : r.payerName || '(بدون كود عميل)',
        'عميل/سلسلة غير مرتبط بإدارة',
        `المصدر ${r.sourceType}: لا يوجد تعريف في جدول الإدارات والسلاسل`,
        1,
        r.salesValue
      );
    } else if (chainDef.hasExplicitDept === false || !String(chainDef.departmentName || '').trim()) {
      deptBucket.salesAffected++;
      deptBucket.salesValue += r.salesValue;
      addIssueExample(
        deptBucket,
        `EMPTY_DEPT::${chainDef.chainCode}`,
        `${chainDef.chainCode} - ${chainDef.chainName}`,
        'سلسلة بدون اسم إدارة محدد',
        `القطاع: ${chainDef.sectorName || 'غير محدد'} — عمود الإدارة فارغ`,
        1,
        r.salesValue
      );
    }

    // Prioritize Branches Definition tab supervisor over chain/rep fallback
    const resolvedSup =
      (isValidAuditSup(branchDef?.supervisorName) ? branchDef!.supervisorName.trim() : '') ||
      (isValidAuditSup(chainDef?.supervisorName) ? chainDef!.supervisorName.trim() : '') ||
      (isValidAuditSup(repDef?.supervisorName) ? repDef!.supervisorName.trim() : '');
    if (!resolvedSup) {
      supBucket.salesAffected++;
      supBucket.salesValue += r.salesValue;
      const entLabel = chainDef
        ? `${chainDef.chainName} (${chainDef.chainCode})`
        : r.payerCode || r.payerName || '(بدون جهة)';
      addIssueExample(
        supBucket,
        `NO_SUP::${normalizeCode(chainDef?.chainCode || r.payerCode || entLabel)}`,
        entLabel,
        'سجل مبيعات بدون مشرف قطاع',
        `المصدر ${r.sourceType} (${resolvedSec || 'قطاع غير محدد'}) — لم يُحدد مشرف على السلسلة أو الفرع أو المندوب`,
        1,
        r.salesValue
      );
    }

    if (!effectiveRepCode) {
      repBucket.salesAffected++;
      repBucket.salesValue += r.salesValue;
      addIssueExample(
        repBucket,
        `MISSING_REP_CODE::${r.sourceType}`,
        `(${r.sourceType}) بدون كود مندوب`,
        'كود مندوب مفقود في سجل المبيعات',
        'العمود الخاص بكود المندوب فارغ ولا يوجد إسناد على الفرع',
        1,
        r.salesValue
      );
    } else if (!repDef) {
      repBucket.salesAffected++;
      repBucket.salesValue += r.salesValue;
      addIssueExample(
        repBucket,
        `UNKNOWN_REP::${effectiveRepCode}`,
        effectiveRepCode,
        'مندوب غير معرف في تعريف مندوبى البيع',
        `المصدر ${r.sourceType} (${resolvedSec || 'غير محدد'}) — الكود غير مسجل بجدول المناديب`,
        1,
        r.salesValue
      );
    }

    if (isVf) {
      if (!normalizeCode(r.soldToCode)) {
        branchBucket.salesAffected++;
        branchBucket.salesValue += r.salesValue;
        addIssueExample(
          branchBucket,
          'VF_EMPTY_BRANCH',
          '(بدون كود فرع)',
          'سجل VF05N بدون Sold-to Party',
          'عمود كود الفرع فارغ في ورقة VF05N (2)',
          1,
          r.salesValue
        );
      } else if (!branchDef) {
        branchBucket.salesAffected++;
        branchBucket.salesValue += r.salesValue;
        const bKey = normalizeCode(r.soldToCode);
        addIssueExample(
          branchBucket,
          `UNKNOWN_BRANCH::${bKey}`,
          `${bKey}${r.soldToName ? ` - ${r.soldToName}` : ''}`,
          'فرع غير معرف في تعريف الفروع و الاهداف',
          `غير مرتبط بجدول الفروع (${resolvedSec || 'غير محدد'})`,
          1,
          r.salesValue
        );
      }
    }

    if (!isVf) {
      const iCode = normalizeCode(r.itemCode);
      const itemDef = lookupItem(iCode);
      if (!iCode) {
        itemBucket.salesAffected++;
        itemBucket.salesValue += r.salesValue;
        addIssueExample(
          itemBucket,
          'ZS_EMPTY_ITEM',
          '(بدون كود صنف)',
          'سجل مبيعات بدون كود صنف',
          'عمود Material فارغ في Zsales_Price (2)',
          1,
          r.salesValue
        );
      } else if (!itemDef) {
        itemBucket.salesAffected++;
        itemBucket.salesValue += r.salesValue;
        soldFlaggedItemKeys.add(iCode);
        addIssueExample(
          itemBucket,
          `UNKNOWN_ITEM::${iCode}`,
          `${iCode}${r.itemName ? ` - ${r.itemName}` : ''}`,
          'صنف غير معرف في تعريف الاصناف',
          'الصنف ورد في Zsales_Price (2) وغير موجود بجدول الأصناف',
          1,
          r.salesValue
        );
      } else {
        const classA = classifyAuditClassA(itemDef.categoryName);
        const needsSectorCat =
          resolvedSec === 'التوب ريتيل'
            ? !String(itemDef.topRetailCategory || '').trim()
            : resolvedSec === 'الجيش'
              ? !String(itemDef.armyCategory || '').trim()
              : resolvedSec === 'التوريد المباشر' || resolvedSec === 'التوريد المركزي'
                ? !String(itemDef.chainsCategory || '').trim()
                : false;
        if (classA === 'other' || needsSectorCat) {
          itemBucket.salesAffected++;
          itemBucket.salesValue += r.salesValue;
          soldFlaggedItemKeys.add(normalizeCode(itemDef.itemCode));
          if (classA === 'other') {
            addIssueExample(
              itemBucket,
              `NO_CLASS_A::${itemDef.itemCode}`,
              `${itemDef.itemCode} - ${itemDef.itemName}`,
              'نقص التصنيف A (صناعي / تجاري)',
              `القيمة الحالية: "${itemDef.categoryName || 'فارغ'}"`,
              1,
              r.salesValue
            );
          } else {
            const secColLabel =
              resolvedSec === 'التوب ريتيل'
                ? 'التوب ريتيل'
                : resolvedSec === 'الجيش'
                  ? 'تصنيف الجيش'
                  : 'تصنيف السلاسل';
            addIssueExample(
              itemBucket,
              `NO_SEC_CAT::${itemDef.itemCode}::${resolvedSec}`,
              `${itemDef.itemCode} - ${itemDef.itemName}`,
              `نقص ${secColLabel}`,
              `الصنف مباع في قطاع ${resolvedSec} بدون تحديد الفئة الخاصة بالقطاع`,
              1,
              r.salesValue
            );
          }
        }
      }
    }
  }

  for (const c of effChainsMap.values()) {
    const sec = canonicalizeSectorName(c.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_CHAIN_SEC::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'سلسلة بقطاع غير معرف',
        `تعريف الادارات والقطاعات: "${c.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }
  for (const b of effBranchesMap.values()) {
    const sec = canonicalizeSectorName(b.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_BRANCH_SEC::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بقطاع غير معرف',
        `تعريف الفروع: "${b.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }
  for (const r of effRepsMap.values()) {
    const sec = canonicalizeSectorName(r.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_REP_SEC::${r.repCode}`,
        `${r.repCode} - ${r.repName}`,
        'مندوب بدون قطاع معرف',
        `تعريف مندوبى البيع: "${r.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }

  for (const c of effChainsMap.values()) {
    if (c.hasExplicitDept === false || !String(c.departmentName || '').trim()) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `M_CHAIN_DEPT::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'تعريف سلسلة بدون إدارة',
        `ورقة تعريف الادارات والقطاعات — القطاع: ${c.sectorName || 'غير محدد'}`,
        1,
        0
      );
    }
  }
  for (const ct of effCatTargets) {
    if (!isAuditDeptMgrTitle(ct.jobTitle)) continue;
    const multiSector = isMultiSectorScope(ct.sectorName);
    const sec = multiSector ? '' : canonicalizeSectorName(ct.sectorName);
    const empDisplay = ct.employeeName || ct.employeeCode || '(بدون اسم)';
    const hasValidEmp =
      Boolean(ct.employeeCode.trim()) ||
      (Boolean(ct.employeeName.trim()) && normalizeArabic(ct.employeeName) !== normalizeArabic(ct.jobTitle));

    if (!hasValidEmp) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_NO_EMP::${ct.categoryName}::${ct.sectorName}`,
        `${ct.jobTitle} (${ct.categoryName || 'بدون فئة'})`,
        'سجل مدير إدارة بدون اسم أو كود موظف',
        `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec || ct.sectorName || 'غير محدد'}`,
        1,
        0
      );
    }

    if (!multiSector && (!sec || !effSectorsSet.has(sec))) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_SEC::${empDisplay}`,
        empDisplay,
        'مدير إدارة بقطاع غير معرف',
        `أهداف الفئات: "${ct.sectorName || 'فارغ'}"`,
        1,
        0
      );
    } else if (hasExplicitCatTargets) {
      const nCat = normAuditCatText(ct.categoryName);
      if (!nCat) {
        deptBucket.masterAffected++;
        addIssueExample(
          deptBucket,
          `CT_DM_EMPTY_CAT::${empDisplay}`,
          empDisplay,
          'مدير إدارة بدون فئة محددة',
          `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec}`,
          1,
          0
        );
      } else if (effItemsMap.size > 0) {
        const secCats = sec ? itemNormCatsBySector.get(sec) : undefined;
        const matchesItem = multiSector
          ? matchesCategorySet(nCat, allDefinedItemNormCats)
          : matchesCategorySet(nCat, secCats) || matchesCategorySet(nCat, allDefinedChainsNormCats);
        if (!matchesItem) {
          deptBucket.masterAffected++;
          addIssueExample(
            deptBucket,
            `CT_DM_CAT::${empDisplay}::${nCat}`,
            `${empDisplay} (${ct.categoryName})`,
            'فئة غير مطابقة لمدير الإدارة',
            multiSector
              ? `الفئة "${ct.categoryName}" غير موجودة في جدول الأصناف (نطاق متعدد القطاعات)`
              : `الفئة "${ct.categoryName}" غير موجودة في أصناف قطاع ${sec}`,
            1,
            0
          );
        }
      }
    }

    const ctKey = `${ct.sectorName}\u0000${ct.jobTitle}\u0000${ct.employeeName}\u0000${ct.categoryName}`;
    if (invalidCatTargetKeys.has(ctKey) || !Number.isFinite(ct.targetValue) || ct.targetValue < 0) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_BAD_TARGET::${empDisplay}::${ct.categoryName}`,
        `${empDisplay} (${ct.categoryName})`,
        'قيمة هدف غير صالحة لمدير الإدارة',
        `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec || ct.sectorName} — يجب أن يكون الهدف رقماً >= 0`,
        1,
        0
      );
    }
  }

  // Build approved branch sector registry (Single Source of Truth from `تعريف الفروع و الاهداف` / `branches`)
  const approvedBranchSectorsBySup = new Map<string, Set<string>>();
  for (const b of effBranchesMap.values()) {
    if (!isValidAuditSup(b.supervisorName)) continue;
    const bSec = canonicalizeSectorName(b.sectorName);
    const supN = normPersonKey(b.supervisorName);
    if (!bSec || !supN || !effSectorsSet.has(bSec)) continue;
    const set = approvedBranchSectorsBySup.get(supN) ?? new Set<string>();
    set.add(bSec);
    approvedBranchSectorsBySup.set(supN, set);
  }

  for (const c of effChainsMap.values()) {
    if (!isValidAuditSup(c.supervisorName)) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `M_CHAIN_SUP::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'سلسلة بدون مشرف قطاع',
        `تعريف الادارات والقطاعات (${c.sectorName || 'غير محدد'})`,
        1,
        0
      );
    } else {
      const supN = normPersonKey(c.supervisorName);
      const ctSecs = supAssignedSectorsInCatTargets.get(supN);
      const cSec = canonicalizeSectorName(c.sectorName);
      if (ctSecs && cSec && !ctSecs.has(cSec)) {
        const branchBacked = approvedBranchSectorsBySup.get(supN)?.has(cSec) ?? false;
        if (branchBacked) {
          addResolvedExample(
            supBucket,
            `SUP_ALIGNED_CHAIN::${supN}::${cSec}`,
            `${c.supervisorName} (${c.chainName})`,
            'مطابق بعد تطبيق تعريف الفروع',
            `تم اعتماد قطاع السلسلة (${cSec}) وفق تعريف الفروع المعتمد بدلاً من (${Array.from(ctSecs).join('، ')}) في أهداف الفئات`,
            1,
            0
          );
        } else {
          supBucket.masterAffected++;
          addIssueExample(
            supBucket,
            `SUP_CROSS_CHAIN::${supN}::${cSec}`,
            `${c.supervisorName} (${c.chainName})`,
            'تعارض قطاع المشرف مع أهداف الفئات',
            `مسجل على سلسلة في ${cSec} بينما قطاعه في أهداف الفئات: ${Array.from(ctSecs).join('، ')}`,
            1,
            0
          );
        }
      }
    }
  }
  for (const b of effBranchesMap.values()) {
    if (!isValidAuditSup(b.supervisorName)) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `M_BR_SUP::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بدون مشرف قطاع',
        `تعريف الفروع (${b.sectorName || 'غير محدد'})`,
        1,
        0
      );
    } else {
      const supN = normPersonKey(b.supervisorName);
      const ctSecs = supAssignedSectorsInCatTargets.get(supN);
      const bSec = canonicalizeSectorName(b.sectorName);
      if (ctSecs && bSec && !ctSecs.has(bSec)) {
        if (effSectorsSet.has(bSec)) {
          addResolvedExample(
            supBucket,
            `SUP_ALIGNED_BR::${supN}::${bSec}`,
            `${b.supervisorName} (فرع ${b.branchCode})`,
            'مطابق بعد تطبيق تعريف الفروع',
            `تم اعتماد ربط الفرع (${bSec} / ${b.supervisorName}) وفق تعريف الفروع المعتمد بدلاً من (${Array.from(ctSecs).join('، ')}) في أهداف الفئات`,
            1,
            0
          );
        } else {
          supBucket.masterAffected++;
          addIssueExample(
            supBucket,
            `SUP_CROSS_BR::${supN}::${bSec}`,
            `${b.supervisorName} (فرع ${b.branchCode})`,
            'تعارض قطاع المشرف على الفرع مع أهداف الفئات',
            `مسجل على فرع في ${bSec} بينما قطاعه في أهداف الفئات: ${Array.from(ctSecs).join('، ')}`,
            1,
            0
          );
        }
      }
    }
  }
  for (const ct of effCatTargets) {
    if (isAuditDeptMgrTitle(ct.jobTitle) || isAuditRepTitle(ct.jobTitle)) continue;
    const secs = extractSectorsFromField(ct.sectorName);
    const resolvedSecs =
      secs.length > 0
        ? secs
        : (() => {
            const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
            return fb ? [fb] : [];
          })();
    const sec = resolvedSecs[0] || '';
    if (!ct.jobTitle || ct.jobTitle === 'غير محدد') {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `CT_NO_JOB::${ct.employeeName}`,
        ct.employeeName || ct.employeeCode || '(بدون اسم)',
        'مسمى وظيفي غير محدد في أهداف الفئات',
        `القطاع: ${sec || 'غير محدد'} — الفئة: ${ct.categoryName}`,
        1,
        0
      );
    } else if (resolvedSecs.length === 0 || !resolvedSecs.every((s) => effSectorsSet.has(s))) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `CT_NO_SEC::${ct.employeeName}::${ct.jobTitle}`,
        `${ct.employeeName} (${ct.jobTitle})`,
        'مشرف / مدير قطاع بدون قطاع معرف',
        `أهداف الفئات: "${ct.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }

  // Note: A sales rep in `تعريف مندوبى البيع` does not have to be tied to a single fixed supervisor
  for (const b of effBranchesMap.values()) {
    const bRep = normalizeCode(b.repCode);
    if (bRep && !lookupRep(bRep)) {
      repBucket.masterAffected++;
      addIssueExample(
        repBucket,
        `M_BR_UNK_REP::${bRep}`,
        `${bRep} (فرع ${b.branchCode})`,
        'كود مندوب بالفرع غير معرف بجدول المناديب',
        `الفرع "${b.branchName}" يشير لمندوب غير مسجل في تعريف مندوبى البيع`,
        1,
        0
      );
    }
  }

  for (const b of effBranchesMap.values()) {
    const chCode = normalizeCode(b.chainCode);
    const sameCodeChain = !chCode ? lookupChain(b.branchCode, b.chainName || b.branchName) : undefined;
    const resolvedChain = chCode ? lookupChain(chCode, b.chainName) : sameCodeChain;
    if (!chCode && !sameCodeChain) {
      branchBucket.masterAffected++;
      addIssueExample(
        branchBucket,
        `M_BR_NO_CHAIN::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بدون كود سلسلة/إدارة',
        `القطاع: ${b.sectorName || 'غير محدد'}`,
        1,
        0
      );
    } else if (chCode && !resolvedChain) {
      branchBucket.masterAffected++;
      addIssueExample(
        branchBucket,
        `M_BR_UNK_CHAIN::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'كود السلسلة المرتبط بالفرع غير معرف',
        `كود السلسلة "${chCode}" غير موجود في تعريف الادارات والقطاعات`,
        1,
        0
      );
    }
  }

  for (const it of effItemsMap.values()) {
    const code = normalizeCode(it.itemCode);
    if (soldFlaggedItemKeys.has(code)) continue;
    if (classifyAuditClassA(it.categoryName) === 'other') {
      itemBucket.masterAffected++;
      addIssueExample(
        itemBucket,
        `M_NO_CLASS_A::${code}`,
        `${code} - ${it.itemName}`,
        'صنف بجدول الأصناف بدون التصنيف A',
        `التصنيف الحالي: "${it.categoryName || 'فارغ'}" (يجب أن يكون صناعى أو تجارى)`,
        1,
        0
      );
    }
  }
  if (effItemsMap.size > 0) {
    for (const ct of effCatTargets) {
      if (isAuditRepTitle(ct.jobTitle)) continue;
      const nCat = normAuditCatText(ct.categoryName);
      if (!nCat) continue;
      const isDmMulti = isAuditDeptMgrTitle(ct.jobTitle) && isMultiSectorScope(ct.sectorName);
      if (isDmMulti) {
        if (!matchesCategorySet(nCat, allDefinedItemNormCats)) {
          itemBucket.masterAffected++;
          addIssueExample(
            itemBucket,
            `CT_CAT_NOMATCH::MULTI::${nCat}`,
            `${ct.categoryName} (نطاق متعدد القطاعات)`,
            'فئة في أهداف الفئات غير مطابقة لفئات الأصناف',
            `مسندة إلى "${ct.employeeName}" (${ct.jobTitle}) ولا تطابق أي صنف معرف في جدول الأصناف`,
            1,
            0
          );
        }
        continue;
      }
      const secs = extractSectorsFromField(ct.sectorName);
      const resolvedSecs =
        secs.length > 0
          ? secs
          : (() => {
              const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
              return fb ? [fb] : [];
            })();
      if (resolvedSecs.length === 0) continue;
      const matched = resolvedSecs.some((sec) => {
        const secCats = itemNormCatsBySector.get(sec);
        const isDirectOrCentral = sec === 'التوريد المباشر' || sec === 'التوريد المركزي';
        return (
          matchesCategorySet(nCat, secCats) ||
          (isDirectOrCentral && matchesCategorySet(nCat, allDefinedChainsNormCats))
        );
      });
      if (!matched) {
        const secLabel = resolvedSecs.join(' + ');
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `CT_CAT_NOMATCH::${secLabel}::${nCat}`,
          `${ct.categoryName} (${secLabel})`,
          'فئة في أهداف الفئات غير مطابقة لفئات الأصناف',
          `مسندة إلى "${ct.employeeName}" (${ct.jobTitle}) ولا تطابق أي صنف في ${secLabel}`,
          1,
          0
        );
      }
    }
  }
  for (const ci of activeCompItems) {
    const matchedItem = lookupItem(ci.itemCode);
    const secScope = ci.sector || 'ALL';
    const secSuffix = ci.sector ? ` — القطاع: ${ci.sector}` : '';
    if (!matchedItem) {
      itemBucket.masterAffected++;
      addIssueExample(
        itemBucket,
        `COMP_UNK_ITEM::${secScope}::${ci.itemCode}`,
        `${ci.itemCode} - ${ci.itemName}`,
        'صنف بالمسابقة غير معرف في تعريف الاصناف',
        `المسابقة: ${ci.compName}${secSuffix}`,
        1,
        0
      );
    } else {
      if (!Number.isFinite(ci.equivalentFactor) || ci.equivalentFactor <= 0) {
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `COMP_BAD_FACTOR::${secScope}::${ci.itemCode}`,
          `${ci.itemCode} - ${matchedItem.itemName}`,
          'معامل الشدة المعيارية مفقود أو غير صالح',
          `المسابقة: ${ci.compName}${secSuffix} — القيمة الحالية: ${ci.equivalentFactor}`,
          1,
          0
        );
      }
      if (classifyAuditClassA(matchedItem.categoryName) === 'other') {
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `COMP_NO_CLASS_A::${secScope}::${ci.itemCode}`,
          `${ci.itemCode} - ${matchedItem.itemName}`,
          'صنف بالمسابقة بدون تصنيف A (صناعي / تجاري)',
          `المسابقة: ${ci.compName}${secSuffix}`,
          1,
          0
        );
      }
    }
  }

  const finalizeLevel = (
    key: DiagnosticLevelKey,
    title: string,
    subtitle: string,
    checkedRecords: number,
    bucket: LevelBucket,
    cleanSummary: string
  ): ValidationDiagnosticLevel => {
    const examplesArr = Array.from(bucket.examples.values())
      .map((ex) => ({
        ...ex,
        salesValue: Number(ex.salesValue.toFixed(2)),
      }))
      .sort((a, b) => {
        const valDiff = Math.abs(b.salesValue) - Math.abs(a.salesValue);
        if (Math.abs(valDiff) > 0.01) return valDiff;
        return b.recordCount - a.recordCount;
      });
    const resolvedArr = Array.from(bucket.resolvedExamples.values())
      .map((ex) => ({
        ...ex,
        salesValue: Number(ex.salesValue.toFixed(2)),
      }))
      .sort((a, b) => b.recordCount - a.recordCount);
    const resolvedCount = resolvedArr.reduce((acc, ex) => acc + ex.recordCount, 0);
    const affectedRecords = bucket.salesAffected + bucket.masterAffected;
    const affectedSalesValue = Number(bucket.salesValue.toFixed(2));
    const distinctIssueCount = examplesArr.length;
    const hasIssues = affectedRecords > 0 || distinctIssueCount > 0;
    const baseSummary = !hasIssues
      ? cleanSummary
      : bucket.salesAffected > 0 && bucket.masterAffected > 0
        ? `تم رصد ${bucket.salesAffected} سجل مبيعات متأثر و${bucket.masterAffected} تعريف مرجعي ناقص (${distinctIssueCount} حالة).`
        : bucket.salesAffected > 0
          ? `تم رصد ${bucket.salesAffected} سجل مبيعات متأثر موزعة على ${distinctIssueCount} قيمة/كود غير مطابق.`
          : `تم رصد ${bucket.masterAffected} سجل مرجعي ناقص أو غير مطابق (${distinctIssueCount} حالة).`;
    const summaryMessage =
      resolvedCount > 0
        ? `${baseSummary} (تمت مواءمة ${resolvedCount} سجل تلقائياً وفق تعريف الفروع المعتمد).`
        : baseSummary;

    return {
      key,
      title,
      subtitle,
      status: hasIssues ? 'warning' : 'clean',
      hasIssues,
      checkedRecords,
      affectedRecords,
      affectedSalesValue,
      distinctIssueCount,
      summaryMessage,
      examples: examplesArr,
      ...(resolvedCount > 0 ? { resolvedCount, resolvedExamples: resolvedArr } : {}),
    };
  };

  const levels: ValidationDiagnosticLevel[] = [
    finalizeLevel(
      'sector',
      '1. القطاع (Sectors)',
      'مطابقة سجلات المبيعات والجداول التعريفية مع جدول القطاعات المعتمد',
      allSalesRows.length + effChainsMap.size + effBranchesMap.size + effRepsMap.size,
      sectorBucket,
      'جميع السجلات والتعريفات مرتبطة بقطاعات معتمدة ومعرفة دون نقص.'
    ),
    finalizeLevel(
      'department',
      '2. الإدارة (Departments / مدير إدارة)',
      'التحقق من ربط العملاء والسلاسل بالإدارات وسلامة تعريفات مدير الإدارة',
      allSalesRows.length + effChainsMap.size,
      deptBucket,
      'جميع السلاسل وسجلات المبيعات مرتبطة بإدارات معرفة ومطابقة.'
    ),
    finalizeLevel(
      'supervision',
      '3. باقي المستويات الإدارية والإشرافية (مدير قطاع / مشرف قطاع)',
      'فحص إسناد المشرفين ومديري القطاعات ومطابقة قطاعاتهم مع أهداف الفئات',
      allSalesRows.length + effChainsMap.size + effBranchesMap.size + effCatTargets.length,
      supBucket,
      'جميع السجلات والمستويات الإشرافية مسندة بمشرفين ومديرين متطابقين.'
    ),
    finalizeLevel(
      'sales_rep',
      '4. المندوب (Sales Reps)',
      'مطابقة أكواد المناديب في المبيعات والفروع مع جدول تعريف مندوبى البيع',
      allSalesRows.length + effRepsMap.size,
      repBucket,
      'جميع أكواد المناديب في الفواتير والفروع معرفة ومطابقة بجدول المناديب.'
    ),
    finalizeLevel(
      'branch',
      '5. الفرع (Branches / Sold-to Party)',
      'مطابقة أكواد الفروع في VF05N (2) وربط الفروع بالسلاسل والقطاعات',
      vf05nRows.length + effBranchesMap.size,
      branchBucket,
      'جميع فروع VF05N (2) وجدول الفروع معرفة ومرتبطة بالسلاسل بنجاح.'
    ),
    finalizeLevel(
      'items_categories',
      '6. الأصناف والفئات والتصنيف A ومعامل الشدة',
      'فحص أصناف Zsales_Price (2) والتصنيف (صناعي/تجاري) وفئات القطاعات ومعامل الشدة المعيارية',
      zsalesRows.length + effItemsMap.size + activeCompItems.length,
      itemBucket,
      'جميع الأصناف والفئات والتصنيف A ومعاملات الشدة المعيارية سليمة ومطابقة.'
    ),
  ];

  const cleanLevelsCount = levels.filter((l) => !l.hasIssues).length;
  const warningLevelsCount = levels.length - cleanLevelsCount;
  const totalAffectedRecords = levels.reduce((acc, l) => acc + l.affectedRecords, 0);

  return {
    checkedAt: new Date().toISOString(),
    totalSalesRecordsScanned: allSalesRows.length,
    totalMasterEntitiesScanned:
      effSectorsSet.size +
      effChainsMap.size +
      effBranchesMap.size +
      effRepsMap.size +
      effItemsMap.size +
      effCatTargets.length,
    cleanLevelsCount,
    warningLevelsCount,
    totalAffectedRecords,
    hasAnyIssues: warningLevelsCount > 0,
    levels,
  };
}

export function buildActiveBatchComprehensiveAudit(
  db: Database.Database
): ComprehensiveAuditReport | undefined {
  const activeBatch = db
    .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number } | undefined;
  if (!activeBatch) return undefined;

  const effSectorsSet = new Set<string>(ORIGINAL_SECTORS);
  const sectorRows = db
    .prepare(`SELECT sector_name FROM sectors WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{ sector_name: string }>;
  for (const s of sectorRows) {
    const canon = canonicalizeSectorName(s.sector_name);
    if (canon) effSectorsSet.add(canon);
  }

  const effChainsMap = new Map<string, AuditChainEntry>();
  const effChainsTrimmed = new Map<string, AuditChainEntry>();
  const effChainsByName = new Map<string, AuditChainEntry>();
  const chainRows = db
    .prepare(
      `SELECT chain_code, chain_name, department_name, sector_name, supervisor_name FROM departments_chains WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    chain_code: string;
    chain_name: string;
    department_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;
  for (const c of chainRows) {
    const code = normalizeCode(c.chain_code);
    if (!code) continue;
    const dept = String(c.department_name || '').trim();
    const entry: AuditChainEntry = {
      chainCode: code,
      chainName: c.chain_name || code,
      departmentName: dept,
      sectorName: canonicalizeSectorName(c.sector_name),
      supervisorName: c.supervisor_name || '',
      hasExplicitDept: Boolean(dept),
    };
    effChainsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effChainsTrimmed.set(trimmed, entry);
    const nName = normalizeArabic(entry.chainName);
    if (nName) effChainsByName.set(nName, entry);
  }

  const effBranchesMap = new Map<string, AuditEffBranch>();
  const effBranchesByCode = new Map<string, AuditEffBranch>();
  const effBranchesTrimmed = new Map<string, AuditEffBranch>();
  const effBranchesBySectorCode = new Map<string, AuditEffBranch>();
  const branchRows = db
    .prepare(
      `SELECT branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name,
              COALESCE(period_key, '') AS period_key
       FROM branches WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    branch_code: string;
    branch_name: string;
    sector_name: string;
    branch_target: number;
    chain_code: string | null;
    chain_name: string;
    rep_code: string | null;
    rep_name: string;
    supervisor_name: string;
    period_key: string;
  }>;
  // Sort ascending by period_key so latest period always wins in flat/sector lookup maps
  const sortedBranchRows = [...branchRows].sort((a, b) =>
    String(a.period_key || '').trim().localeCompare(String(b.period_key || '').trim())
  );
  for (const b of sortedBranchRows) {
    const code = normalizeCode(b.branch_code);
    if (!code) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    const canon = canonicalCompareCode(code);
    const pKey = String(b.period_key || '').trim();
    const entry: AuditEffBranch = {
      branchCode: code,
      branchName: b.branch_name || code,
      sectorName: sec,
      branchTarget: Number(b.branch_target || 0),
      chainCode: normalizeCode(b.chain_code || ''),
      chainName: b.chain_name || '',
      repCode: normalizeCode(b.rep_code || ''),
      repName: b.rep_name || '',
      supervisorName: b.supervisor_name || '',
      periodKey: pKey,
    };
    effBranchesMap.set(`${canon}::${sec}::${pKey}`, entry);
    if (sec && canon) {
      effBranchesBySectorCode.set(`${sec}::${canon}`, entry);
    }
    effBranchesByCode.set(code, entry);
    if (canon) effBranchesTrimmed.set(canon, entry);
  }

  const effRepsMap = new Map<string, AuditEffRep>();
  const effRepsTrimmed = new Map<string, AuditEffRep>();
  const repRows = db
    .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status FROM sales_reps WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string | null;
    supervisor_name: string | null;
    monthly_target: number;
    rep_status: string | null;
  }>;
  for (const r of repRows) {
    const code = normalizeCode(r.rep_code);
    if (!code) continue;
    const entry: AuditEffRep = {
      repCode: code,
      repName: r.rep_name || code,
      sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
      supervisorName: r.supervisor_name || '',
      monthlyTarget: Number(r.monthly_target || 0),
      repStatus: r.rep_status ?? null,
    };
    effRepsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effRepsTrimmed.set(trimmed, entry);
  }

  const effItemsMap = new Map<string, AuditItemDef>();
  const effItemsTrimmed = new Map<string, AuditItemDef>();
  const itemRows = db
    .prepare(
      `SELECT item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category
       FROM items WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    item_code: string;
    item_name: string;
    category_name: string | null;
    brand_name: string | null;
    unit_name: string | null;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
  }>;
  for (const it of itemRows) {
    const code = normalizeCode(it.item_code);
    if (!code) continue;
    const entry: AuditItemDef = {
      itemCode: code,
      itemName: it.item_name || code,
      categoryName: it.category_name || '',
      brandName: it.brand_name || '',
      unitName: it.unit_name || '',
      chainsCategory: it.chains_category || '',
      armyCategory: it.army_category || '',
      topRetailCategory: it.top_retail_category || '',
    };
    effItemsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effItemsTrimmed.set(trimmed, entry);
  }

  const catTargetRows = db
    .prepare(`SELECT sector_name, job_title, employee_code, employee_name, category_name, target_value FROM category_targets WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{
    sector_name: string;
    job_title: string;
    employee_code: string;
    employee_name: string;
    category_name: string;
    target_value: number;
  }>;
  const effCatTargetsMap = new Map<string, AuditCategoryTarget>();
  for (const ct of catTargetRows) {
    const cleanCt: AuditCategoryTarget = {
      sectorName: (ct.sector_name || '').trim(),
      jobTitle: (ct.job_title || '').trim(),
      employeeCode: (ct.employee_code || '').trim(),
      employeeName: (ct.employee_name || '').trim(),
      categoryName: (ct.category_name || '').trim(),
      targetValue: Number(ct.target_value || 0),
    };
    const k = `${cleanCt.sectorName}\u0000${cleanCt.jobTitle}\u0000${cleanCt.employeeName}\u0000${cleanCt.categoryName}`;
    effCatTargetsMap.set(k, cleanCt);
  }

  let activeCompItems: AuditCompItem[] = [];
  try {
    const compRows = db
      .prepare(
        `SELECT c.name AS comp_name, COALESCE(ci.sector, '') AS sector, ci.item_code, ci.item_name, ci.equivalent_factor
         FROM competition_items ci
         JOIN competitions c ON c.id = ci.competition_id
         WHERE c.is_active = 1`
      )
      .all() as Array<{
      comp_name: string;
      sector: string;
      item_code: string;
      item_name: string;
      equivalent_factor: number;
    }>;
    activeCompItems = compRows.map((row) => ({
      compName: row.comp_name,
      sector: canonicalizeSectorName(row.sector) || String(row.sector || '').trim(),
      itemCode: normalizeCode(row.item_code),
      itemName: row.item_name || row.item_code,
      equivalentFactor: Number(row.equivalent_factor),
    }));
  } catch {
    // ignore optional competition lookup failure
  }

  const workbookPeriodLookup = loadEntityPeriodIndex(db, activeBatch.id);

  const salesDbRows = db
    .prepare(
      `SELECT source_type, billing_date, payer_code, payer_name, sold_to_code, sold_to_name,
              item_code, item_name, rep_code, resolved_rep_code, sales_value, resolved_sector
       FROM sales_records
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    source_type: 'VF05N' | 'ZSALES';
    billing_date: string | null;
    payer_code: string | null;
    payer_name: string | null;
    sold_to_code: string | null;
    sold_to_name: string | null;
    item_code: string | null;
    item_name: string | null;
    rep_code: string | null;
    resolved_rep_code: string | null;
    sales_value: number;
    resolved_sector: string | null;
  }>;

  const vf05nRows: AuditSalesRow[] = [];
  const zsalesRows: AuditSalesRow[] = [];
  for (const r of salesDbRows) {
    const bDate = String(r.billing_date || '');
    const row: AuditSalesRow = {
      sourceType: r.source_type === 'ZSALES' ? 'ZSALES' : 'VF05N',
      billingDate: bDate,
      monthKey: extractMonthKey(bDate),
      payerCode: normalizeCode(r.payer_code || ''),
      payerName: String(r.payer_name || ''),
      soldToCode: normalizeCode(r.sold_to_code || ''),
      soldToName: String(r.sold_to_name || ''),
      itemCode: normalizeCode(r.item_code || ''),
      itemName: String(r.item_name || ''),
      repCode: normalizeCode(r.rep_code || r.resolved_rep_code || ''),
      salesValue: Number(r.sales_value || 0),
      resolvedSector: r.resolved_sector ? canonicalizeSectorName(r.resolved_sector) : null,
    };
    if (row.sourceType === 'VF05N') vf05nRows.push(row);
    else zsalesRows.push(row);
  }

  return computeComprehensiveAuditReport({
    effSectorsSet,
    effChainsMap,
    effChainsTrimmed,
    effChainsByName,
    effBranchesMap,
    effBranchesByCode,
    effBranchesTrimmed,
    effBranchesBySectorCode,
    effRepsMap,
    effRepsTrimmed,
    effItemsMap,
    effItemsTrimmed,
    effCatTargets: Array.from(effCatTargetsMap.values()),
    activeCompItems,
    workbookPeriodLookup,
    vf05nRows,
    zsalesRows,
  });
}
