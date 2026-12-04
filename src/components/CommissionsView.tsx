import React, { useEffect, useMemo, useState } from 'react';
import { ArrowUpDown, Award, CheckCircle2, RotateCcw, Save, Search, Settings2, Users } from 'lucide-react';
import type {
  CommissionBasis,
  CommissionParticipantRow,
  CommissionRoleKind,
  CommissionRulesConfig,
  CommissionsAnalyticsResponse,
  SalesSource,
} from '../types/bi';
import { apiRequest } from '../utils/api';
import {
  COMMISSION_ROLE_ORDER,
  createDefaultCommissionRules,
  evaluateCommissionForParticipant,
  sanitizeCommissionRules,
} from '../utils/commissions';
import {
  buildActiveFilterMeta,
  buildExportFilename,
  exportToExcel,
  exportToPdf,
  type ExportColumn,
} from '../utils/exporters';
import { formatEGP, formatPctOneDecimal } from '../utils/format';
import { parseSectorFilter, reconcileCascadingFilterValue } from '../utils/sector-filter';
import { ExportButtons } from './ExportButtons';
import { SectorMultiSelect } from './SectorMultiSelect';

interface CommissionsViewProps {
  data: CommissionsAnalyticsResponse | null;
  loading: boolean;
  canEditTargets: boolean;
  authorizedSectors: string[];
  source: SalesSource;
  selectedSector: string;
  startDate: string;
  endDate: string;
  onSectorChange: (sector: string) => void;
  onRulesSaved: (rules: CommissionRulesConfig) => void;
}

type RoleFilter = 'ALL' | CommissionRoleKind;
type EligibilityFilter = 'ALL' | 'eligible' | 'ineligible';
type SortKey = 'employeeCode' | 'employeeName' | 'roleLabel' | 'sectorName' | 'target' | 'sales' | 'achievementPct' | 'commissionAmount';

function normalizeText(input: string): string {
  return String(input || '')
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ')
    .trim()
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function normalizeCodeCmp(code: string): string {
  const cleaned = String(code || '')
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, '')
    .trim()
    .replace(/^'+/, '')
    .trim();
  if (!cleaned || cleaned === '-') return '';
  return /^0+$/.test(cleaned) ? '0' : cleaned.replace(/^0+/, '').toUpperCase();
}

export const CommissionsView: React.FC<CommissionsViewProps> = ({
  data,
  loading,
  canEditTargets,
  authorizedSectors,
  source,
  selectedSector,
  startDate,
  endDate,
  onSectorChange,
  onRulesSaved,
}) => {
  const [rulesDraft, setRulesDraft] = useState<CommissionRulesConfig>(() =>
    data?.rules ? sanitizeCommissionRules(data.rules) : createDefaultCommissionRules()
  );
  const [rulesPanelOpen, setRulesPanelOpen] = useState(true);
  const [savingRules, setSavingRules] = useState(false);
  const [saveMessage, setSaveMessage] = useState<string | null>(null);
  const [saveError, setSaveError] = useState<string | null>(null);

  const [supervisorFilter, setSupervisorFilter] = useState('ALL');
  const [chainFilter, setChainFilter] = useState('ALL');
  const [repFilter, setRepFilter] = useState('ALL');
  const [roleFilter, setRoleFilter] = useState<RoleFilter>('ALL');
  const [eligibilityFilter, setEligibilityFilter] = useState<EligibilityFilter>('ALL');
  const [search, setSearch] = useState('');
  const [sortKey, setSortKey] = useState<SortKey>('commissionAmount');
  const [sortAsc, setSortAsc] = useState(false);

  useEffect(() => {
    if (data?.rules) {
      setRulesDraft(sanitizeCommissionRules(data.rules));
    }
  }, [data?.rules]);

  const parsedEffectiveSector = useMemo(() => {
    const parsed = parseSectorFilter(selectedSector);
    return parsed.mode === 'UNLINKED' ? parseSectorFilter('ALL') : parsed;
  }, [selectedSector]);
  const effectiveSector = parsedEffectiveSector.raw;

  // Child filters reconcile cleanly against updated cascaded options below so active filters survive multi-sector updates

  // Re-evaluate all participants live whenever rulesDraft changes
  const evaluatedParticipants = useMemo<CommissionParticipantRow[]>(() => {
    const raw = data?.participants ?? [];
    return raw.map((p) => ({
      ...p,
      ...evaluateCommissionForParticipant(p, rulesDraft),
    }));
  }, [data?.participants, rulesDraft]);

  const sectorOptions = useMemo(() => {
    const set = new Set<string>(authorizedSectors);
    for (const p of evaluatedParticipants) {
      for (const s of p.managedSectors) {
        if (s) set.add(s);
      }
    }
    return Array.from(set);
  }, [authorizedSectors, evaluatedParticipants]);

  const participantsBySector = useMemo(() => {
    if (parsedEffectiveSector.mode === 'ALL') return evaluatedParticipants;
    const selectedSet = new Set(parsedEffectiveSector.sectors);
    return evaluatedParticipants.filter(
      (p) => p.managedSectors.some((s) => selectedSet.has(s)) || selectedSet.has(p.sectorName)
    );
  }, [evaluatedParticipants, parsedEffectiveSector]);

  const supervisorOptions = useMemo(() => {
    const map = new Map<string, string>();
    for (const p of participantsBySector) {
      const disp = (p.supervisorName || '').trim();
      if (!disp || disp === '—' || disp === 'غير محدد') continue;
      const norm = normalizeText(disp);
      if (norm && !map.has(norm)) map.set(norm, disp);
    }
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'ar'));
  }, [participantsBySector]);

  const participantsBySupervisor = useMemo(() => {
    if (supervisorFilter === 'ALL') return participantsBySector;
    const targetNorm = normalizeText(supervisorFilter);
    return participantsBySector.filter(
      (p) =>
        p.roleKind === 'department_manager' ||
        normalizeText(p.supervisorName) === targetNorm ||
        (p.roleKind === 'supervisor' && normalizeText(p.employeeName) === targetNorm)
    );
  }, [participantsBySector, supervisorFilter]);

  const chainOptions = useMemo(() => {
    const map = new Map<string, string>();
    for (const p of participantsBySupervisor) {
      for (const ch of p.chainNames) {
        const disp = ch.trim();
        const norm = normalizeText(disp);
        if (norm && !map.has(norm)) map.set(norm, disp);
      }
    }
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'ar'));
  }, [participantsBySupervisor]);

  const participantsByChain = useMemo(() => {
    if (chainFilter === 'ALL') return participantsBySupervisor;
    const targetNorm = normalizeText(chainFilter);
    return participantsBySupervisor.filter((p) =>
      p.chainNames.some((ch) => normalizeText(ch) === targetNorm)
    );
  }, [participantsBySupervisor, chainFilter]);

  const repOptions = useMemo(() => {
    const map = new Map<string, { code: string; name: string }>();
    for (const p of participantsByChain) {
      if (p.roleKind !== 'sales_rep') continue;
      const cmp = normalizeCodeCmp(p.employeeCode);
      const key = cmp || `NAME::${normalizeText(p.employeeName)}`;
      if (!map.has(key)) {
        map.set(key, { code: p.employeeCode || '-', name: p.employeeName });
      }
    }
    return Array.from(map.entries())
      .map(([key, v]) => ({ key, ...v }))
      .sort((a, b) => a.name.localeCompare(b.name, 'ar'));
  }, [participantsByChain]);

  useEffect(() => {
    if (loading || supervisorFilter === 'ALL') return;
    const nextSup = reconcileCascadingFilterValue(supervisorFilter, supervisorOptions, normalizeText);
    if (nextSup !== supervisorFilter) {
      setSupervisorFilter(nextSup);
    }
  }, [loading, supervisorOptions, supervisorFilter]);

  useEffect(() => {
    if (loading || chainFilter === 'ALL') return;
    const nextChain = reconcileCascadingFilterValue(chainFilter, chainOptions, normalizeText);
    if (nextChain !== chainFilter) {
      setChainFilter(nextChain);
    }
  }, [loading, chainOptions, chainFilter]);

  useEffect(() => {
    if (loading || repFilter === 'ALL') return;
    if (!repOptions.some((r) => r.key === repFilter)) {
      setRepFilter('ALL');
    }
  }, [loading, repOptions, repFilter]);

  const filteredParticipants = useMemo(() => {
    const q = normalizeText(search);
    return participantsByChain.filter((p) => {
      if (repFilter !== 'ALL') {
        if (p.roleKind !== 'sales_rep') return false;
        if (repFilter.startsWith('NAME::')) {
          if (`NAME::${normalizeText(p.employeeName)}` !== repFilter) return false;
        } else if (normalizeCodeCmp(p.employeeCode) !== repFilter) {
          return false;
        }
      }
      if (roleFilter !== 'ALL' && p.roleKind !== roleFilter) return false;
      if (eligibilityFilter === 'eligible' && !p.eligible) return false;
      if (eligibilityFilter === 'ineligible' && p.eligible) return false;
      if (q) {
        const haystack = normalizeText(
          `${p.employeeCode} ${p.employeeName} ${p.roleLabel} ${p.sectorName} ${p.supervisorName} ${p.tierLabel} ${p.chainNames.join(' ')}`
        );
        if (!haystack.includes(q)) return false;
      }
      return true;
    });
  }, [participantsByChain, repFilter, roleFilter, eligibilityFilter, search]);

  const sortedParticipants = useMemo(() => {
    const arr = [...filteredParticipants];
    const roleWeight: Record<CommissionRoleKind, number> = {
      department_manager: 1,
      supervisor: 2,
      sales_rep: 3,
    };
    arr.sort((a, b) => {
      let cmp = 0;
      if (sortKey === 'employeeCode') cmp = a.employeeCode.localeCompare(b.employeeCode, 'en', { numeric: true });
      else if (sortKey === 'employeeName') cmp = a.employeeName.localeCompare(b.employeeName, 'ar');
      else if (sortKey === 'roleLabel') cmp = roleWeight[a.roleKind] - roleWeight[b.roleKind];
      else if (sortKey === 'sectorName') cmp = a.sectorName.localeCompare(b.sectorName, 'ar');
      else if (sortKey === 'target') cmp = a.target - b.target;
      else if (sortKey === 'sales') cmp = a.sales - b.sales;
      else if (sortKey === 'achievementPct') cmp = (a.achievementPct ?? -1) - (b.achievementPct ?? -1);
      else cmp = a.commissionAmount - b.commissionAmount;
      if (cmp === 0) {
        return a.employeeName.localeCompare(b.employeeName, 'ar');
      }
      return sortAsc ? cmp : -cmp;
    });
    return arr;
  }, [filteredParticipants, sortKey, sortAsc]);

  const kpis = useMemo(() => {
    let totalTarget = 0;
    let totalSales = 0;
    let totalTax = 0;
    let totalCommission = 0;
    let eligibleCount = 0;
    let ineligibleCount = 0;
    let withTargetCount = 0;

    for (const p of sortedParticipants) {
      totalTarget += p.target;
      totalSales += p.sales;
      totalTax += p.tax;
      totalCommission += p.commissionAmount;
      if (p.target > 0) withTargetCount += 1;
      if (p.eligible) eligibleCount += 1;
      else ineligibleCount += 1;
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
    };
  }, [sortedParticipants]);

  const updateRoleRule = <K extends keyof CommissionRulesConfig['roles'][CommissionRoleKind]>(
    roleKind: CommissionRoleKind,
    field: K,
    value: CommissionRulesConfig['roles'][CommissionRoleKind][K]
  ) => {
    setSaveMessage(null);
    setSaveError(null);
    setRulesDraft((prev) => ({
      ...prev,
      roles: {
        ...prev.roles,
        [roleKind]: {
          ...prev.roles[roleKind],
          [field]: value,
        },
      },
    }));
  };

  const handleSaveRules = async () => {
    setSavingRules(true);
    setSaveMessage(null);
    setSaveError(null);
    try {
      const sanitized = sanitizeCommissionRules(rulesDraft);
      const res = await apiRequest<{ success: boolean; rules: CommissionRulesConfig }>(
        '/api/analytics/commission-rules',
        {
          method: 'PUT',
          body: JSON.stringify({ rules: sanitized }),
        }
      );
      setRulesDraft(res.rules);
      onRulesSaved(res.rules);
      setSaveMessage('تم حفظ قواعد العمولات وتطبيقها بنجاح.');
    } catch (err) {
      setSaveError(err instanceof Error ? err.message : 'تعذر حفظ قواعد العمولات');
    } finally {
      setSavingRules(false);
    }
  };

  const handleResetDefaults = () => {
    setSaveMessage(null);
    setSaveError(null);
    setRulesDraft(createDefaultCommissionRules());
  };

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) setSortAsc(!sortAsc);
    else {
      setSortKey(key);
      setSortAsc(key === 'employeeName' || key === 'roleLabel' || key === 'sectorName' || key === 'employeeCode');
    }
  };

  const buildFilterMeta = () => {
    const selectedRepObj = repOptions.find((r) => r.key === repFilter);
    return buildActiveFilterMeta({
      source,
      sector: effectiveSector,
      startDate,
      endDate,
      extra: [
        {
          label: 'المشرف',
          value: supervisorFilter !== 'ALL' ? supervisorFilter : 'الكل',
          fileTag: supervisorFilter !== 'ALL' ? supervisorFilter : null,
        },
        {
          label: 'السلسلة/الإدارة',
          value: chainFilter !== 'ALL' ? chainFilter : 'الكل',
          fileTag: chainFilter !== 'ALL' ? chainFilter : null,
        },
        {
          label: 'المندوب',
          value: selectedRepObj ? `${selectedRepObj.name} (${selectedRepObj.code})` : 'الكل',
          fileTag: selectedRepObj ? selectedRepObj.name : null,
        },
        {
          label: 'الدور الوظيفي',
          value: roleFilter !== 'ALL' ? rulesDraft.roles[roleFilter].roleLabel : 'جميع الأدوار',
          fileTag: roleFilter !== 'ALL' ? rulesDraft.roles[roleFilter].roleLabel : null,
        },
        {
          label: 'حالة الاستحقاق',
          value:
            eligibilityFilter === 'eligible'
              ? 'المستحقون فقط'
              : eligibilityFilter === 'ineligible'
                ? 'غير المستحقين فقط'
                : 'الكل',
          fileTag: eligibilityFilter !== 'ALL' ? eligibilityFilter : null,
        },
        ...(search.trim() ? [{ label: 'بحث', value: search.trim() }] : []),
      ],
    });
  };

  const handleExportExcel = () => {
    const { summary, fileTags } = buildFilterMeta();
    const columns: ExportColumn[] = [
      { header: 'الكود', key: 'employeeCode', type: 'string', minWidth: 14 },
      { header: 'الاسم', key: 'employeeName', type: 'string', minWidth: 24 },
      { header: 'الدور الوظيفي', key: 'roleLabel', type: 'string', minWidth: 15 },
      { header: 'القطاع / النطاق', key: 'sectorName', type: 'string', minWidth: 28 },
      { header: 'التارجت (EGP)', key: 'target', type: 'currency', minWidth: 18 },
      { header: 'المبيعات المحققة (EGP)', key: 'sales', type: 'currency', minWidth: 18 },
      { header: 'نسبة التحقيق (%)', key: 'achievementPct', type: 'percent', minWidth: 16 },
      { header: 'حالة الاستحقاق / الشريحة', key: 'tierLabel', type: 'string', minWidth: 26 },
      { header: 'نسبة العمولة المطبقة (%)', key: 'appliedRatePct', type: 'percent', minWidth: 16 },
      { header: 'قيمة العمولة (EGP)', key: 'commissionAmount', type: 'currency', minWidth: 18 },
    ];

    const rulesSummaryPairs = COMMISSION_ROLE_ORDER.map((rk) => {
      const r = rulesDraft.roles[rk];
      return {
        label: `قاعدة (${r.roleLabel})`,
        value: r.enabled
          ? `حد أدنى ${r.minAchievementPct}% → ${r.baseRatePct}% | تميز ≥ ${r.highThresholdPct}% → ${r.highRatePct}%${
              r.fixedBonusOnTarget > 0 ? ` + ${formatEGP(r.fixedBonusOnTarget)}` : ''
            }`
          : 'مستبعد من القواعد',
        type: 'string' as const,
      };
    });

    exportToExcel({
      filename: buildExportFilename('تحضير_العمولات', fileTags, 'xlsx'),
      sheets: [
        {
          name: 'تحضير العمولات',
          title: 'كشف تحضير العمولات — لوحة أداء المبيعات FMCG',
          subtitle: summary.join(' | '),
          summaryPairs: [
            { label: 'إجمالي التارجت المستهدف (EGP)', value: kpis.totalTarget, type: 'currency' },
            { label: 'إجمالي المبيعات المحققة (EGP)', value: kpis.totalSales, type: 'currency' },
            { label: 'نسبة التحقيق الإجمالية (%)', value: kpis.overallAchievementPct, type: 'percent' },
            { label: 'إجمالي العمولات المستحقة (EGP)', value: kpis.totalCommission, type: 'currency' },
            { label: 'نسبة العمولات إلى المبيعات (%)', value: kpis.commissionToSalesPct, type: 'percent' },
            { label: 'عدد المستحقين', value: kpis.eligibleCount, type: 'integer' },
            { label: 'عدد غير المستحقين', value: kpis.ineligibleCount, type: 'integer' },
            ...rulesSummaryPairs,
          ],
          columns,
          rows: sortedParticipants.map((p) => ({
            employeeCode: p.employeeCode,
            employeeName: p.employeeName,
            roleLabel: p.roleLabel,
            sectorName: p.sectorName,
            target: p.target,
            sales: p.sales,
            achievementPct: p.achievementPct,
            tierLabel: p.tierLabel,
            appliedRatePct: p.appliedRatePct,
            commissionAmount: p.commissionAmount,
          })),
          totalRow: {
            employeeCode: `الإجمالي (${sortedParticipants.length})`,
            employeeName: '',
            roleLabel: '',
            sectorName: '',
            target: kpis.totalTarget,
            sales: kpis.totalSales,
            achievementPct: kpis.overallAchievementPct,
            tierLabel: `مستحق: ${kpis.eligibleCount} | غير مستحق: ${kpis.ineligibleCount}`,
            appliedRatePct: kpis.commissionToSalesPct,
            commissionAmount: kpis.totalCommission,
          },
        },
      ],
    });
  };

  const handleExportPdf = async () => {
    const { summary, fileTags } = buildFilterMeta();
    const columns: ExportColumn[] = [
      { header: 'الكود', key: 'employeeCode', type: 'string' },
      { header: 'الاسم', key: 'employeeName', type: 'string' },
      { header: 'الدور الوظيفي', key: 'roleLabel', type: 'string' },
      { header: 'القطاع / النطاق', key: 'sectorName', type: 'string' },
      { header: 'التارجت', key: 'target', type: 'currency' },
      { header: 'المبيعات المحققة', key: 'sales', type: 'currency' },
      { header: 'التحقيق (%)', key: 'achievementPct', type: 'percent' },
      { header: 'الشريحة / الحالة', key: 'tierLabel', type: 'string' },
      { header: 'العمولة (EGP)', key: 'commissionAmount', type: 'currency' },
    ];

    await exportToPdf({
      filename: buildExportFilename('تحضير_العمولات', fileTags, 'pdf'),
      tabTitle: 'تحضير العمولات',
      filtersSummary: summary,
      orientation: 'landscape',
      kpis: [
        { label: 'إجمالي التارجت المستهدف', value: formatEGP(kpis.totalTarget) },
        {
          label: 'إجمالي المبيعات المحققة',
          value: formatEGP(kpis.totalSales),
          sublabel: `التحقيق: ${kpis.overallAchievementPct !== null ? `${kpis.overallAchievementPct}%` : '—'}`,
          tone: 'accent',
        },
        {
          label: 'إجمالي العمولات المستحقة',
          value: formatEGP(kpis.totalCommission),
          tone: 'positive',
        },
        {
          label: 'المستحقون / غير المستحقين',
          value: `${kpis.eligibleCount} / ${kpis.ineligibleCount}`,
        },
      ],
      tables: [
        {
          title: 'تفاصيل استحقاق العمولات حسب الدور الوظيفي',
          columns,
          rows: sortedParticipants.map((p) => ({
            employeeCode: p.employeeCode,
            employeeName: p.employeeName,
            roleLabel: p.roleLabel,
            sectorName: p.sectorName,
            target: p.target,
            sales: p.sales,
            achievementPct: p.achievementPct,
            tierLabel: p.tierLabel,
            commissionAmount: p.commissionAmount,
          })),
          totalRow: {
            employeeCode: `الإجمالي (${sortedParticipants.length})`,
            employeeName: '',
            roleLabel: '',
            sectorName: '',
            target: kpis.totalTarget,
            sales: kpis.totalSales,
            achievementPct: kpis.overallAchievementPct,
            tierLabel: `مستحق: ${kpis.eligibleCount}`,
            commissionAmount: kpis.totalCommission,
          },
        },
      ],
    });
  };

  if (loading && !data) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 text-center text-sm text-slate-500">
        جاري تحميل بيانات تحضير العمولات...
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Top 4 KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="text-xs font-semibold text-slate-700 mb-1.5">إجمالي التارجت المستهدف</div>
          <div className="text-xl font-bold text-slate-900 font-num tabular-nums" dir="ltr">
            {formatEGP(kpis.totalTarget)}
          </div>
          <div className="mt-1.5 text-[11px] text-slate-500">
            عدد الموظفين بتارجت محدد:{' '}
            <strong className="font-num tabular-nums text-slate-700">{kpis.withTargetCount}</strong> من{' '}
            <strong className="font-num tabular-nums text-slate-700">{sortedParticipants.length}</strong>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs mb-1.5">
            <span className="font-semibold text-slate-700">إجمالي المبيعات المحققة</span>
            <span className="font-num tabular-nums font-bold text-teal-700" dir="ltr">
              {kpis.overallAchievementPct !== null ? formatPctOneDecimal(kpis.overallAchievementPct) : '—'}
            </span>
          </div>
          <div className="text-xl font-bold text-slate-900 font-num tabular-nums" dir="ltr">
            {formatEGP(kpis.totalSales)}
          </div>
          <div className="mt-1.5 text-[11px] text-slate-500">
            الضريبة المخصومة في معادلة التارجت:{' '}
            <strong className="font-num tabular-nums text-slate-700" dir="ltr">
              {formatEGP(kpis.totalTax)}
            </strong>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs mb-1.5">
            <span className="font-semibold text-slate-700">إجمالي العمولات المستحقة</span>
            <Award className="w-4 h-4 text-emerald-700 shrink-0" />
          </div>
          <div className="text-xl font-bold text-emerald-700 font-num tabular-nums" dir="ltr">
            {formatEGP(kpis.totalCommission)}
          </div>
          <div className="mt-1.5 text-[11px] text-slate-500">
            نسبة العمولة للمبيعات:{' '}
            <strong className="font-num tabular-nums text-emerald-700" dir="ltr">
              {kpis.commissionToSalesPct !== null ? formatPctOneDecimal(kpis.commissionToSalesPct) : '—'}
            </strong>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs mb-1.5">
            <span className="font-semibold text-slate-700">المستحقون مقابل غير المستحقين</span>
            <Users className="w-4 h-4 text-slate-500 shrink-0" />
          </div>
          <div className="text-xl font-bold font-num tabular-nums flex items-baseline gap-2" dir="ltr">
            <span className="text-emerald-700">{kpis.eligibleCount}</span>
            <span className="text-slate-300 text-sm">/</span>
            <span className="text-slate-500">{kpis.ineligibleCount}</span>
          </div>
          <div className="mt-1.5 text-[11px] text-slate-500">
            مستحق للعمولة مقابل غير مستحق حسب القواعد النشطة
          </div>
        </div>
      </div>

      {/* Editable Commission Rules Panel */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
          <button
            type="button"
            onClick={() => setRulesPanelOpen((o) => !o)}
            className="inline-flex items-center gap-2 text-xs font-bold text-slate-800 cursor-pointer"
          >
            <Settings2 className="w-4 h-4 text-teal-700 shrink-0" />
            <span>قواعد احتساب العمولات (تعديل وحساب فوري)</span>
            <span className="text-[11px] font-normal text-slate-500">
              {rulesPanelOpen ? 'إخفاء' : 'عرض وتعديل'}
            </span>
          </button>

          <div className="flex flex-wrap items-center gap-2">
            {saveMessage && (
              <span className="inline-flex items-center gap-1 text-xs text-emerald-700 font-semibold">
                <CheckCircle2 className="w-3.5 h-3.5" />
                {saveMessage}
              </span>
            )}
            {saveError && <span className="text-xs text-rose-700 font-semibold">{saveError}</span>}
            <button
              type="button"
              onClick={handleResetDefaults}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 rounded-lg cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>استعادة الافتراضي</span>
            </button>
            {canEditTargets && (
              <button
                type="button"
                disabled={savingRules}
                onClick={handleSaveRules}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-teal-700 hover:bg-teal-800 text-white rounded-lg cursor-pointer disabled:opacity-50 whitespace-nowrap"
              >
                <Save className="w-3.5 h-3.5" />
                <span>{savingRules ? 'جاري الحفظ...' : 'حفظ القواعد'}</span>
              </button>
            )}
          </div>
        </div>

        {rulesPanelOpen && (
          <div className="p-4 overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-slate-500">
                  <th className="py-1.5 px-2 text-right font-semibold whitespace-nowrap">تفعيل</th>
                  <th className="py-1.5 px-2 text-right font-semibold whitespace-nowrap">الدور الوظيفي</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">الحد الأدنى للتحقيق (%)</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">النسبة الأساسية (%)</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">شريحة التميز (%)</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">نسبة التميز (%)</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">مكافأة ثابتة عند التميز (EGP)</th>
                  <th className="py-1.5 px-2 text-center font-semibold whitespace-nowrap">وعاء الاحتساب</th>
                </tr>
              </thead>
              <tbody>
                {COMMISSION_ROLE_ORDER.map((rk) => {
                  const rule = rulesDraft.roles[rk];
                  return (
                    <tr key={rk} className="border-b border-slate-100 last:border-0">
                      <td className="py-2 px-2">
                        <input
                          type="checkbox"
                          checked={rule.enabled}
                          onChange={(e) => updateRoleRule(rk, 'enabled', e.target.checked)}
                          aria-label={`تفعيل عمولة ${rule.roleLabel}`}
                          className="rounded border-slate-300 text-teal-700 focus:ring-teal-600 cursor-pointer"
                        />
                      </td>
                      <td className="py-2 px-2 font-bold text-slate-800 whitespace-nowrap">{rule.roleLabel}</td>
                      <td className="py-2 px-2 text-center">
                        <input
                          type="number"
                          step="0.5"
                          min="0"
                          max="1000"
                          dir="ltr"
                          value={rule.minAchievementPct}
                          onChange={(e) => updateRoleRule(rk, 'minAchievementPct', Number(e.target.value) || 0)}
                          className="w-20 px-2 py-1 text-center font-num border border-slate-300 rounded-lg text-slate-800"
                        />
                      </td>
                      <td className="py-2 px-2 text-center">
                        <input
                          type="number"
                          step="0.05"
                          min="0"
                          max="100"
                          dir="ltr"
                          value={rule.baseRatePct}
                          onChange={(e) => updateRoleRule(rk, 'baseRatePct', Number(e.target.value) || 0)}
                          className="w-20 px-2 py-1 text-center font-num border border-slate-300 rounded-lg text-slate-800"
                        />
                      </td>
                      <td className="py-2 px-2 text-center">
                        <input
                          type="number"
                          step="0.5"
                          min="0"
                          max="1000"
                          dir="ltr"
                          value={rule.highThresholdPct}
                          onChange={(e) => updateRoleRule(rk, 'highThresholdPct', Number(e.target.value) || 0)}
                          className="w-20 px-2 py-1 text-center font-num border border-slate-300 rounded-lg text-slate-800"
                        />
                      </td>
                      <td className="py-2 px-2 text-center">
                        <input
                          type="number"
                          step="0.05"
                          min="0"
                          max="100"
                          dir="ltr"
                          value={rule.highRatePct}
                          onChange={(e) => updateRoleRule(rk, 'highRatePct', Number(e.target.value) || 0)}
                          className="w-20 px-2 py-1 text-center font-num border border-slate-300 rounded-lg text-slate-800"
                        />
                      </td>
                      <td className="py-2 px-2 text-center">
                        <input
                          type="number"
                          step="50"
                          min="0"
                          dir="ltr"
                          value={rule.fixedBonusOnTarget}
                          onChange={(e) => updateRoleRule(rk, 'fixedBonusOnTarget', Number(e.target.value) || 0)}
                          className="w-24 px-2 py-1 text-center font-num border border-slate-300 rounded-lg text-slate-800"
                        />
                      </td>
                      <td className="py-2 px-2 text-center">
                        <select
                          value={rule.basis}
                          onChange={(e) => updateRoleRule(rk, 'basis', e.target.value as CommissionBasis)}
                          className="px-2 py-1 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
                        >
                          <option value="sales">إجمالي المبيعات</option>
                          <option value="net_after_tax">صافي بعد الضريبة</option>
                        </select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Filters + Export Bar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2.5 flex-1">
            {authorizedSectors.length > 1 && (
              <SectorMultiSelect
                compact
                ariaLabel="القطاع"
                allLabel="جميع القطاعات"
                options={sectorOptions}
                value={effectiveSector}
                onChange={onSectorChange}
              />
            )}

            <select
              aria-label="المشرف"
              value={supervisorFilter}
              onChange={(e) => {
                setSupervisorFilter(e.target.value);
              }}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="ALL">جميع المشرفين ({supervisorOptions.length})</option>
              {supervisorOptions.map((sup) => (
                <option key={sup} value={sup}>
                  {sup}
                </option>
              ))}
            </select>

            <select
              aria-label="السلسلة أو الإدارة"
              value={chainFilter}
              onChange={(e) => {
                setChainFilter(e.target.value);
              }}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="ALL">جميع السلاسل / الإدارات ({chainOptions.length})</option>
              {chainOptions.map((ch) => (
                <option key={ch} value={ch}>
                  {ch}
                </option>
              ))}
            </select>

            <select
              aria-label="مندوب البيع"
              value={repFilter}
              onChange={(e) => setRepFilter(e.target.value)}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="ALL">جميع المناديب ({repOptions.length})</option>
              {repOptions.map((rep) => (
                <option key={rep.key} value={rep.key}>
                  {rep.name} ({rep.code})
                </option>
              ))}
            </select>

            <select
              aria-label="الدور الوظيفي"
              value={roleFilter}
              onChange={(e) => setRoleFilter(e.target.value as RoleFilter)}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="ALL">جميع الأدوار الوظيفية</option>
              <option value="sales_rep">مندوب بيع</option>
              <option value="supervisor">مشرف</option>
              <option value="department_manager">مدير إدارة</option>
            </select>

            <select
              aria-label="حالة الاستحقاق"
              value={eligibilityFilter}
              onChange={(e) => setEligibilityFilter(e.target.value as EligibilityFilter)}
              className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="ALL">الكل (مستحق + غير مستحق)</option>
              <option value="eligible">المستحقون فقط</option>
              <option value="ineligible">غير المستحقين فقط</option>
            </select>
          </div>

          <ExportButtons
            onExportExcel={handleExportExcel}
            onExportPdf={handleExportPdf}
            disabled={sortedParticipants.length === 0}
          />
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <div className="relative flex-1 min-w-[220px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="بحث بالكود، الاسم، القطاع، الدور، أو الشريحة..."
              className="w-full pr-8 pl-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-600"
            />
          </div>
          {(supervisorFilter !== 'ALL' ||
            chainFilter !== 'ALL' ||
            repFilter !== 'ALL' ||
            roleFilter !== 'ALL' ||
            eligibilityFilter !== 'ALL' ||
            search.trim() !== '') && (
            <button
              type="button"
              onClick={() => {
                setSupervisorFilter('ALL');
                setChainFilter('ALL');
                setRepFilter('ALL');
                setRoleFilter('ALL');
                setEligibilityFilter('ALL');
                setSearch('');
              }}
              className="px-2.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 underline cursor-pointer whitespace-nowrap"
            >
              تصفير الفلاتر
            </button>
          )}
        </div>
      </div>

      {/* Participants Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
              <tr>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('employeeCode')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الكود</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('employeeName')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الاسم</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('roleLabel')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الدور الوظيفي</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('sectorName')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>القطاع / النطاق</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('target')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>التارجت</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('sales')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>المبيعات المحققة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('achievementPct')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>نسبة التحقيق (%)</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">حالة الاستحقاق / الشريحة</th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('commissionAmount')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>قيمة العمولة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
              </tr>
            </thead>
            <tbody>
              {sortedParticipants.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 text-center text-slate-500">
                    لا توجد بيانات عمولات مطابقة للفلاتر الحالية
                  </td>
                </tr>
              ) : (
                sortedParticipants.map((p) => (
                  <tr key={p.participantKey} className="border-b border-slate-100 hover:bg-slate-50/70">
                    <td className="py-2.5 px-3 font-num tabular-nums text-slate-700 whitespace-nowrap" dir="ltr">
                      {p.employeeCode || '-'}
                    </td>
                    <td className="py-2.5 px-3">
                      <div className="font-semibold text-slate-900">{p.employeeName}</div>
                      {p.roleKind === 'sales_rep' && p.supervisorName && p.supervisorName !== 'غير محدد' && (
                        <div className="text-[11px] text-slate-500">المشرف: {p.supervisorName}</div>
                      )}
                    </td>
                    <td className="py-2.5 px-3 font-medium text-slate-700 whitespace-nowrap">{p.roleLabel}</td>
                    <td className="py-2.5 px-3 text-slate-700">{p.sectorName}</td>
                    <td className="py-2.5 px-3 text-center font-num tabular-nums text-slate-700 whitespace-nowrap" dir="ltr">
                      {formatEGP(p.target)}
                    </td>
                    <td className="py-2.5 px-3 text-center font-num tabular-nums font-semibold text-slate-900 whitespace-nowrap" dir="ltr">
                      {formatEGP(p.sales)}
                    </td>
                    <td
                      className={`py-2.5 px-3 text-center font-num tabular-nums font-bold whitespace-nowrap ${
                        p.achievementPct === null
                          ? 'text-slate-400'
                          : p.achievementPct >= 100
                            ? 'text-emerald-700'
                            : p.achievementPct >= 80
                              ? 'text-teal-700'
                              : 'text-rose-700'
                      }`}
                      dir="ltr"
                    >
                      {p.achievementPct !== null ? formatPctOneDecimal(p.achievementPct) : '—'}
                    </td>
                    <td className="py-2.5 px-3">
                      <span
                        className={`font-semibold ${
                          p.eligible ? 'text-emerald-700' : 'text-slate-500'
                        }`}
                      >
                        {p.tierLabel}
                      </span>
                      {p.eligible && p.appliedRatePct > 0 && (
                        <span className="text-[11px] font-num text-slate-500 mr-1.5" dir="ltr">
                          ({p.appliedRatePct}%)
                        </span>
                      )}
                    </td>
                    <td
                      className={`py-2.5 px-3 text-center font-num tabular-nums font-bold whitespace-nowrap ${
                        p.commissionAmount > 0 ? 'text-emerald-700' : 'text-slate-400'
                      }`}
                      dir="ltr"
                    >
                      {formatEGP(p.commissionAmount)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
            {sortedParticipants.length > 0 && (
              <tfoot className="bg-slate-100/90 border-t-2 border-slate-300 font-bold text-slate-900">
                <tr>
                  <td colSpan={4} className="py-2.5 px-3">
                    الإجمالي ({sortedParticipants.length} موظف)
                  </td>
                  <td className="py-2.5 px-3 text-center font-num tabular-nums" dir="ltr">
                    {formatEGP(kpis.totalTarget)}
                  </td>
                  <td className="py-2.5 px-3 text-center font-num tabular-nums" dir="ltr">
                    {formatEGP(kpis.totalSales)}
                  </td>
                  <td className="py-2.5 px-3 text-center font-num tabular-nums text-teal-800" dir="ltr">
                    {kpis.overallAchievementPct !== null ? formatPctOneDecimal(kpis.overallAchievementPct) : '—'}
                  </td>
                  <td className="py-2.5 px-3 text-xs text-slate-600">
                    مستحق: {kpis.eligibleCount} · غير مستحق: {kpis.ineligibleCount}
                  </td>
                  <td className="py-2.5 px-3 text-center font-num tabular-nums text-emerald-800" dir="ltr">
                    {formatEGP(kpis.totalCommission)}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
    </div>
  );
};
