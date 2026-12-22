import React, { useEffect, useMemo, useState } from 'react';
import { ArrowUpDown, ChevronLeft, ChevronRight, Gift, RotateCcw, Search, SlidersHorizontal } from 'lucide-react';
import type {
  ReturnsBonusAnalyticsResponse,
  ReturnsBonusDetectionMode,
  ReturnsBonusRecordRow,
  SalesSource,
} from '../types/bi';
import {
  buildActiveFilterMeta,
  buildExportFilename,
  exportToExcel,
  exportToPdf,
  type ExportColumn,
} from '../utils/exporters';
import { formatEGP, formatNum, formatPctOneDecimal } from '../utils/format';
import { canonicalCompareCode, normalizeArabicName as normalizeText } from '../utils/normalize';
import { parseSectorFilter, reconcileCascadingFilterValue } from '../utils/sector-filter';
import { ExportButtons } from './ExportButtons';
import { SectorMultiSelect } from './SectorMultiSelect';

interface ReturnsBonusViewProps {
  data: ReturnsBonusAnalyticsResponse | null;
  loading: boolean;
  authorizedSectors: string[];
  source: SalesSource;
  selectedSector: string;
  startDate: string;
  endDate: string;
  onSectorChange: (sector: string) => void;
}

type MovementFilter = 'ALL' | 'return' | 'bonus';
type TopEntityTab = 'categories' | 'branches' | 'reps';
type SortKey = 'date' | 'sector' | 'branch' | 'rep' | 'item' | 'quantity' | 'value' | 'impactPct';

interface EnrichedReturnBonusRow extends ReturnsBonusRecordRow {
  isReturnComputed: boolean;
  isBonusComputed: boolean;
  movementType: 'return' | 'bonus' | 'return_and_bonus';
  movementLabel: string;
  absReturnQty: number;
  absReturnValue: number;
  bonusQty: number;
  displayBonusValue: number;
  effectiveDisplayValue: number;
  impactPct: number;
}

interface TopBreakdownRow {
  key: string;
  code: string;
  name: string;
  sectorName: string;
  returnCount: number;
  returnQty: number;
  returnValue: number;
  bonusCount: number;
  bonusQty: number;
  bonusValue: number;
  totalAffectedValue: number;
  sharePct: number;
}

function normalizeCodeCmp(code: string): string {
  const trimmed = String(code || '').trim();
  if (!trimmed || trimmed === '-') return '';
  return canonicalCompareCode(trimmed);
}

const PAGE_SIZE = 50;

export const ReturnsBonusView: React.FC<ReturnsBonusViewProps> = ({
  data,
  loading,
  authorizedSectors,
  source,
  selectedSector,
  startDate,
  endDate,
  onSectorChange,
}) => {
  const [supervisorFilter, setSupervisorFilter] = useState('ALL');
  const [chainFilter, setChainFilter] = useState('ALL');
  const [repFilter, setRepFilter] = useState('ALL');
  const [movementFilter, setMovementFilter] = useState<MovementFilter>('ALL');
  const [search, setSearch] = useState('');
  const [bonusMode, setBonusMode] = useState<ReturnsBonusDetectionMode>('zero_sales_or_net');
  const [estimateBonusValue, setEstimateBonusValue] = useState(true);
  const [topEntityTab, setTopEntityTab] = useState<TopEntityTab>('categories');
  const [sortKey, setSortKey] = useState<SortKey>('value');
  const [sortAsc, setSortAsc] = useState(false);
  const [page, setPage] = useState(1);

  const parsedEffectiveSector = useMemo(() => {
    const parsed = parseSectorFilter(selectedSector);
    return parsed.mode === 'UNLINKED' ? parseSectorFilter('ALL') : parsed;
  }, [selectedSector]);
  const effectiveSector = parsedEffectiveSector.raw;
  const selectedSectorSet = useMemo(() => new Set(parsedEffectiveSector.sectors), [parsedEffectiveSector]);

  useEffect(() => {
    setPage(1);
  }, [effectiveSector, supervisorFilter, chainFilter, repFilter, movementFilter, search, bonusMode, estimateBonusValue, source, startDate, endDate]);

  const rawRows = data?.rows ?? [];
  const scopeBuckets = data?.scopeBuckets ?? [];

  const sectorOptions = useMemo(() => {
    const set = new Set<string>(authorizedSectors);
    for (const r of rawRows) {
      if (r.sectorName && r.sectorName !== 'غير مرتبط بقطاع') set.add(r.sectorName);
    }
    for (const b of scopeBuckets) {
      if (b.sectorName && b.sectorName !== 'غير مرتبط بقطاع') set.add(b.sectorName);
    }
    return Array.from(set);
  }, [authorizedSectors, rawRows, scopeBuckets]);

  const rowsBySector = useMemo(() => {
    if (parsedEffectiveSector.mode === 'ALL') return rawRows;
    return rawRows.filter((r) => selectedSectorSet.has(r.sectorName));
  }, [rawRows, parsedEffectiveSector, selectedSectorSet]);

  const supervisorOptions = useMemo(() => {
    const map = new Map<string, string>();
    for (const b of scopeBuckets) {
      if (parsedEffectiveSector.mode !== 'ALL' && !selectedSectorSet.has(b.sectorName)) continue;
      const disp = (b.supervisorName || '').trim();
      const norm = normalizeText(disp);
      if (norm && !map.has(norm)) map.set(norm, disp);
    }
    for (const r of rowsBySector) {
      const disp = (r.supervisorName || '').trim();
      const norm = normalizeText(disp);
      if (norm && !map.has(norm)) map.set(norm, disp);
    }
    return Array.from(map.values()).sort((a, b) => {
      if (a === 'غير محدد') return 1;
      if (b === 'غير محدد') return -1;
      return a.localeCompare(b, 'ar');
    });
  }, [scopeBuckets, rowsBySector, parsedEffectiveSector, selectedSectorSet]);

  const rowsBySupervisor = useMemo(() => {
    if (supervisorFilter === 'ALL') return rowsBySector;
    const targetNorm = normalizeText(supervisorFilter);
    return rowsBySector.filter((r) => normalizeText(r.supervisorName) === targetNorm);
  }, [rowsBySector, supervisorFilter]);

  const chainOptions = useMemo(() => {
    const map = new Map<string, string>();
    const targetSup = supervisorFilter === 'ALL' ? '' : normalizeText(supervisorFilter);
    for (const b of scopeBuckets) {
      if (parsedEffectiveSector.mode !== 'ALL' && !selectedSectorSet.has(b.sectorName)) continue;
      if (targetSup && normalizeText(b.supervisorName) !== targetSup) continue;
      const disp = (b.chainName || '').trim();
      const norm = normalizeText(disp);
      if (norm && !map.has(norm)) map.set(norm, disp);
    }
    for (const r of rowsBySupervisor) {
      const disp = (r.chainName || '').trim();
      const norm = normalizeText(disp);
      if (norm && !map.has(norm)) map.set(norm, disp);
    }
    return Array.from(map.values()).sort((a, b) => {
      if (a === 'غير محدد') return 1;
      if (b === 'غير محدد') return -1;
      return a.localeCompare(b, 'ar');
    });
  }, [scopeBuckets, rowsBySupervisor, parsedEffectiveSector, selectedSectorSet, supervisorFilter]);

  const rowsByChain = useMemo(() => {
    if (chainFilter === 'ALL') return rowsBySupervisor;
    const targetNorm = normalizeText(chainFilter);
    return rowsBySupervisor.filter((r) => normalizeText(r.chainName) === targetNorm);
  }, [rowsBySupervisor, chainFilter]);

  const repOptions = useMemo(() => {
    const map = new Map<string, { code: string; name: string }>();
    for (const r of rowsByChain) {
      const code = (r.repCode || '').trim();
      const cmp = normalizeCodeCmp(code);
      const name = (r.repName || '').trim();
      if (!cmp && (!name || name === 'غير محدد')) continue;
      const key = cmp || `NAME::${normalizeText(name)}`;
      if (!map.has(key)) {
        map.set(key, { code: code || '-', name: name || code || 'غير محدد' });
      }
    }
    return Array.from(map.entries())
      .map(([key, info]) => ({ key, ...info }))
      .sort((a, b) => a.name.localeCompare(b.name, 'ar'));
  }, [rowsByChain]);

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

  // Compute gross sales denominator & total net sales across the exact active cascading scope
  const scopeDenominator = useMemo(() => {
    const targetSup = supervisorFilter === 'ALL' ? '' : normalizeText(supervisorFilter);
    const targetChain = chainFilter === 'ALL' ? '' : normalizeText(chainFilter);
    const targetRepCmp = repFilter !== 'ALL' && !repFilter.startsWith('NAME::') ? repFilter : '';

    let grossPositiveSales = 0;
    let grossPositiveNetSales = 0;
    let grossPositiveQty = 0;
    let allSalesTotal = 0;

    for (const b of scopeBuckets) {
      if (parsedEffectiveSector.mode !== 'ALL' && !selectedSectorSet.has(b.sectorName)) continue;
      if (targetSup && normalizeText(b.supervisorName) !== targetSup) continue;
      if (targetChain && normalizeText(b.chainName) !== targetChain) continue;
      if (repFilter !== 'ALL') {
        if (targetRepCmp && normalizeCodeCmp(b.repCode) !== targetRepCmp) continue;
        if (!targetRepCmp) {
          // Name-based fallback match: match rows below if rep code absent
          const matchingRepRow = rowsByChain.some(
            (r) =>
              `NAME::${normalizeText(r.repName)}` === repFilter &&
              normalizeText(r.supervisorName) === normalizeText(b.supervisorName) &&
              normalizeText(r.chainName) === normalizeText(b.chainName)
          );
          if (!matchingRepRow) continue;
        }
      }
      grossPositiveSales += b.grossPositiveSales;
      grossPositiveNetSales += b.grossPositiveNetSales;
      grossPositiveQty += b.grossPositiveQty;
      allSalesTotal += b.allSalesTotal;
    }

    return {
      grossPositiveSales: Number(grossPositiveSales.toFixed(2)),
      grossPositiveNetSales: Number(grossPositiveNetSales.toFixed(2)),
      grossPositiveQty: Number(grossPositiveQty.toFixed(3)),
      allSalesTotal: Number(allSalesTotal.toFixed(2)),
    };
  }, [scopeBuckets, parsedEffectiveSector, selectedSectorSet, supervisorFilter, chainFilter, repFilter, rowsByChain]);

  // Classify rows cleanly using configurable rules
  const classifiedRows = useMemo<EnrichedReturnBonusRow[]>(() => {
    const q = normalizeText(search);
    const grossDenom = scopeDenominator.grossPositiveSales;

    const list: EnrichedReturnBonusRow[] = [];
    for (const r of rowsByChain) {
      if (repFilter !== 'ALL') {
        if (repFilter.startsWith('NAME::')) {
          if (`NAME::${normalizeText(r.repName)}` !== repFilter) continue;
        } else if (normalizeCodeCmp(r.repCode) !== repFilter) {
          continue;
        }
      }

      const isReturn = r.isReturnFlag || r.isNegativeQty || r.isNegativeValue;
      const matchesBonusRule =
        !isReturn &&
        r.quantity > 0.0001 &&
        (bonusMode === 'zero_sales_or_net'
          ? r.isZeroSales || r.isZeroNetSales
          : r.isZeroSales && r.isZeroNetSales);

      if (!isReturn && !matchesBonusRule) continue;

      if (movementFilter === 'return' && !isReturn) continue;
      if (movementFilter === 'bonus' && !matchesBonusRule) continue;

      if (q) {
        const haystack = normalizeText(
          `${r.docNumber} ${r.billingDate} ${r.sectorName} ${r.chainName} ${r.branchCode} ${r.branchName} ${r.repCode} ${r.repName} ${r.itemCode} ${r.itemName} ${r.categoryName}`
        );
        if (!haystack.includes(q)) continue;
      }

      const absReturnQty = isReturn ? Math.abs(r.quantity) : 0;
      const absReturnValue = isReturn
        ? r.salesValue < -0.005
          ? Math.abs(r.salesValue)
          : r.netSalesValue < -0.005
            ? Math.abs(r.netSalesValue)
            : 0
        : 0;

      const bonusQty = matchesBonusRule ? r.quantity : 0;
      const estimatedBonusVal = matchesBonusRule
        ? r.salesValue > 0.005
          ? r.salesValue
          : Number((r.quantity * r.estimatedUnitPrice).toFixed(2))
        : 0;
      const recordedBonusVal = matchesBonusRule ? Math.max(0, r.salesValue) : 0;
      const displayBonusValue = estimateBonusValue ? estimatedBonusVal : recordedBonusVal;

      const effectiveDisplayValue = isReturn
        ? -Number(absReturnValue.toFixed(2))
        : Number(displayBonusValue.toFixed(2));
      const impactDenominator = grossDenom > 0 ? grossDenom : 0;
      const impactVal = isReturn ? absReturnValue : displayBonusValue;
      const impactPct = impactDenominator > 0 ? Number(((impactVal / impactDenominator) * 100).toFixed(2)) : 0;

      list.push({
        ...r,
        isReturnComputed: isReturn,
        isBonusComputed: matchesBonusRule,
        movementType: isReturn && matchesBonusRule ? 'return_and_bonus' : isReturn ? 'return' : 'bonus',
        movementLabel: isReturn ? 'مرتجع' : 'بونص / مجاني',
        absReturnQty: Number(absReturnQty.toFixed(3)),
        absReturnValue: Number(absReturnValue.toFixed(2)),
        bonusQty: Number(bonusQty.toFixed(3)),
        displayBonusValue: Number(displayBonusValue.toFixed(2)),
        effectiveDisplayValue,
        impactPct,
      });
    }

    return list;
  }, [
    rowsByChain,
    repFilter,
    bonusMode,
    movementFilter,
    search,
    estimateBonusValue,
    scopeDenominator.grossPositiveSales,
  ]);

  const sortedRows = useMemo(() => {
    const arr = [...classifiedRows];
    arr.sort((a, b) => {
      let cmp = 0;
      if (sortKey === 'date') cmp = a.billingDate.localeCompare(b.billingDate);
      else if (sortKey === 'sector') cmp = a.sectorName.localeCompare(b.sectorName, 'ar');
      else if (sortKey === 'branch') cmp = a.branchName.localeCompare(b.branchName, 'ar');
      else if (sortKey === 'rep') cmp = a.repName.localeCompare(b.repName, 'ar');
      else if (sortKey === 'item') cmp = a.itemName.localeCompare(b.itemName, 'ar');
      else if (sortKey === 'quantity') cmp = Math.abs(a.quantity) - Math.abs(b.quantity);
      else if (sortKey === 'impactPct') cmp = a.impactPct - b.impactPct;
      else cmp = Math.abs(a.effectiveDisplayValue) - Math.abs(b.effectiveDisplayValue);
      return sortAsc ? cmp : -cmp;
    });
    return arr;
  }, [classifiedRows, sortKey, sortAsc]);

  const totalPages = Math.max(1, Math.ceil(sortedRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pagedRows = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return sortedRows.slice(start, start + PAGE_SIZE);
  }, [sortedRows, safePage]);

  // KPI aggregations over classifiedRows & scopeDenominator
  const kpis = useMemo(() => {
    let returnCount = 0;
    let returnQty = 0;
    let returnValue = 0;
    let bonusCount = 0;
    let bonusQty = 0;
    let bonusValue = 0;

    const catMap = new Map<string, TopBreakdownRow>();
    const branchMap = new Map<string, TopBreakdownRow>();
    const repMap = new Map<string, TopBreakdownRow>();

    const grossSales = scopeDenominator.grossPositiveSales;
    const grossQty = scopeDenominator.grossPositiveQty;

    const bump = (
      map: Map<string, TopBreakdownRow>,
      key: string,
      code: string,
      name: string,
      sec: string,
      r: EnrichedReturnBonusRow
    ) => {
      let cur = map.get(key);
      if (!cur) {
        cur = {
          key,
          code,
          name,
          sectorName: sec,
          returnCount: 0,
          returnQty: 0,
          returnValue: 0,
          bonusCount: 0,
          bonusQty: 0,
          bonusValue: 0,
          totalAffectedValue: 0,
          sharePct: 0,
        };
        map.set(key, cur);
      }
      if (r.isReturnComputed) {
        cur.returnCount += 1;
        cur.returnQty += r.absReturnQty;
        cur.returnValue += r.absReturnValue;
      }
      if (r.isBonusComputed) {
        cur.bonusCount += 1;
        cur.bonusQty += r.bonusQty;
        cur.bonusValue += r.displayBonusValue;
      }
      cur.totalAffectedValue = cur.returnValue + cur.bonusValue;
      cur.sharePct = grossSales > 0 ? Number(((cur.totalAffectedValue / grossSales) * 100).toFixed(2)) : 0;
    };

    for (const r of classifiedRows) {
      if (r.isReturnComputed) {
        returnCount += 1;
        returnQty += r.absReturnQty;
        returnValue += r.absReturnValue;
      }
      if (r.isBonusComputed) {
        bonusCount += 1;
        bonusQty += r.bonusQty;
        bonusValue += r.displayBonusValue;
      }
      bump(catMap, normalizeText(r.categoryName) || 'غيرمصنف', r.categoryName, r.categoryName, r.sectorName, r);
      bump(
        branchMap,
        normalizeCodeCmp(r.branchCode) || normalizeText(r.branchName),
        r.branchCode,
        r.branchName,
        r.sectorName,
        r
      );
      bump(
        repMap,
        normalizeCodeCmp(r.repCode) || normalizeText(r.repName),
        r.repCode,
        r.repName,
        r.sectorName,
        r
      );
    }

    const sortTop = (m: Map<string, TopBreakdownRow>) =>
      Array.from(m.values()).sort(
        (a, b) => b.totalAffectedValue - a.totalAffectedValue || b.returnQty + b.bonusQty - (a.returnQty + a.bonusQty)
      );

    const topCategories = sortTop(catMap);
    const topBranches = sortTop(branchMap);
    const topReps = sortTop(repMap);

    const returnPctOfGross = grossSales > 0 ? Number(((returnValue / grossSales) * 100).toFixed(2)) : null;
    const bonusPctOfGrossSales = grossSales > 0 ? Number(((bonusValue / grossSales) * 100).toFixed(2)) : null;
    const bonusPctOfGrossQty = grossQty > 0 ? Number(((bonusQty / grossQty) * 100).toFixed(2)) : null;

    // Net sales after returns = grossPositiveSales - returnValue (equals ERP recorded net total)
    const netAfterReturns = Number((grossSales - returnValue).toFixed(2));
    const netAfterReturnsAndBonus = Number((netAfterReturns - bonusValue).toFixed(2));

    return {
      grossSales,
      grossQty,
      returnCount,
      returnQty: Number(returnQty.toFixed(3)),
      returnValue: Number(returnValue.toFixed(2)),
      returnPctOfGross,
      bonusCount,
      bonusQty: Number(bonusQty.toFixed(3)),
      bonusValue: Number(bonusValue.toFixed(2)),
      bonusPctOfGrossSales,
      bonusPctOfGrossQty,
      netAfterReturns,
      netAfterReturnsAndBonus,
      topCategories,
      topBranches,
      topReps,
    };
  }, [classifiedRows, scopeDenominator]);

  const activeTopList =
    topEntityTab === 'categories' ? kpis.topCategories : topEntityTab === 'branches' ? kpis.topBranches : kpis.topReps;
  const topLeader = activeTopList[0] ?? null;

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) setSortAsc(!sortAsc);
    else {
      setSortKey(key);
      setSortAsc(key === 'sector' || key === 'branch' || key === 'rep' || key === 'item');
    }
  };

  const resetLocalFilters = () => {
    if (authorizedSectors.length > 1) onSectorChange('ALL');
    setSupervisorFilter('ALL');
    setChainFilter('ALL');
    setRepFilter('ALL');
    setMovementFilter('ALL');
    setSearch('');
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
          label: 'نوع الحركة',
          value:
            movementFilter === 'return'
              ? 'المرتجعات فقط'
              : movementFilter === 'bonus'
                ? 'البونص / المجاني فقط'
                : 'المرتجعات والبونص',
          fileTag: movementFilter !== 'ALL' ? movementFilter : null,
        },
        ...(search.trim() ? [{ label: 'بحث', value: search.trim() }] : []),
      ],
    });
  };

  const handleExportExcel = () => {
    const { summary, fileTags } = buildFilterMeta();
    const columns: ExportColumn[] = [
      { header: 'التاريخ', key: 'billingDate', type: 'string', minWidth: 13 },
      { header: 'رقم المستند', key: 'docNumber', type: 'string', minWidth: 15 },
      { header: 'القطاع', key: 'sectorName', type: 'string', minWidth: 18 },
      { header: 'السلسلة / الإدارة', key: 'chainName', type: 'string', minWidth: 20 },
      { header: 'المشرف', key: 'supervisorName', type: 'string', minWidth: 18 },
      { header: 'كود الفرع', key: 'branchCode', type: 'string', minWidth: 14 },
      { header: 'اسم الفرع', key: 'branchName', type: 'string', minWidth: 24 },
      { header: 'كود المندوب', key: 'repCode', type: 'string', minWidth: 14 },
      { header: 'اسم المندوب', key: 'repName', type: 'string', minWidth: 22 },
      { header: 'كود الصنف', key: 'itemCode', type: 'string', minWidth: 15 },
      { header: 'اسم الصنف', key: 'itemName', type: 'string', minWidth: 28 },
      { header: 'الفئة', key: 'categoryName', type: 'string', minWidth: 18 },
      { header: 'الكمية', key: 'quantity', type: 'qty', minWidth: 13 },
      { header: 'القيمة المسجلة (EGP)', key: 'salesValue', type: 'currency', minWidth: 18 },
      { header: 'القيمة المؤثرة (EGP)', key: 'effectiveDisplayValue', type: 'currency', minWidth: 18 },
      { header: 'النوع', key: 'movementLabel', type: 'string', minWidth: 15 },
      { header: 'نسبة التأثير (%)', key: 'impactPct', type: 'percent', minWidth: 15 },
    ];

    const totalQty = sortedRows.reduce((s, r) => s + r.quantity, 0);
    const totalRecordedSales = sortedRows.reduce((s, r) => s + r.salesValue, 0);
    const totalEffectiveValue = sortedRows.reduce((s, r) => s + r.effectiveDisplayValue, 0);
    const totalImpactPct =
      kpis.grossSales > 0
        ? Number((((kpis.returnValue + kpis.bonusValue) / kpis.grossSales) * 100).toFixed(2))
        : 0;

    exportToExcel({
      filename: buildExportFilename('تحليل_المرتجعات_والبونص', fileTags, 'xlsx'),
      sheets: [
        {
          name: 'تحليل المرتجعات والبونص',
          title: 'تقرير تحليل المرتجعات والبونص — لوحة أداء المبيعات FMCG',
          subtitle: summary.join(' | '),
          summaryPairs: [
            { label: 'إجمالي المبيعات الموجبة (الإجمالي قبل المرتجع)', value: kpis.grossSales, type: 'currency' },
            { label: 'عدد حركات المرتجع', value: kpis.returnCount, type: 'integer' },
            { label: 'إجمالي كمية المرتجعات', value: kpis.returnQty, type: 'qty' },
            { label: 'إجمالي قيمة المرتجعات (EGP)', value: kpis.returnValue, type: 'currency' },
            { label: 'نسبة المرتجعات من إجمالي المبيعات (%)', value: kpis.returnPctOfGross, type: 'percent' },
            { label: 'عدد حركات البونص / المجاني', value: kpis.bonusCount, type: 'integer' },
            { label: 'إجمالي كمية البونص / المجاني', value: kpis.bonusQty, type: 'qty' },
            {
              label: estimateBonusValue ? 'القيمة التقديرية للبونص (EGP)' : 'القيمة المسجلة للبونص (EGP)',
              value: kpis.bonusValue,
              type: 'currency',
            },
            { label: 'نسبة البونص من إجمالي المبيعات (%)', value: kpis.bonusPctOfGrossSales, type: 'percent' },
            { label: 'صافي المبيعات الفعلي بعد المرتجعات (EGP)', value: kpis.netAfterReturns, type: 'currency' },
            {
              label: 'صافي المبيعات بعد المرتجعات والبونص (EGP)',
              value: kpis.netAfterReturnsAndBonus,
              type: 'currency',
            },
            {
              label: 'أعلى فئة في المرتجعات والبونص',
              value: kpis.topCategories[0]
                ? `${kpis.topCategories[0].name} (${formatEGP(kpis.topCategories[0].totalAffectedValue)})`
                : '—',
              type: 'string',
            },
            {
              label: 'أعلى فرع في المرتجعات والبونص',
              value: kpis.topBranches[0]
                ? `${kpis.topBranches[0].name} (${formatEGP(kpis.topBranches[0].totalAffectedValue)})`
                : '—',
              type: 'string',
            },
            {
              label: 'أعلى مندوب في المرتجعات والبونص',
              value: kpis.topReps[0]
                ? `${kpis.topReps[0].name} (${formatEGP(kpis.topReps[0].totalAffectedValue)})`
                : '—',
              type: 'string',
            },
          ],
          columns,
          rows: sortedRows.map((r) => ({
            billingDate: r.billingDate,
            docNumber: r.docNumber,
            sectorName: r.sectorName,
            chainName: r.chainName,
            supervisorName: r.supervisorName,
            branchCode: r.branchCode,
            branchName: r.branchName,
            repCode: r.repCode,
            repName: r.repName,
            itemCode: r.itemCode,
            itemName: r.itemName,
            categoryName: r.categoryName,
            quantity: r.quantity,
            salesValue: r.salesValue,
            effectiveDisplayValue: r.effectiveDisplayValue,
            movementLabel: r.movementLabel,
            impactPct: r.impactPct,
          })),
          totalRow: {
            billingDate: `الإجمالي (${sortedRows.length} سجل)`,
            docNumber: '',
            sectorName: '',
            chainName: '',
            supervisorName: '',
            branchCode: '',
            branchName: '',
            repCode: '',
            repName: '',
            itemCode: '',
            itemName: '',
            categoryName: '',
            quantity: Number(totalQty.toFixed(3)),
            salesValue: Number(totalRecordedSales.toFixed(2)),
            effectiveDisplayValue: Number(totalEffectiveValue.toFixed(2)),
            movementLabel: '',
            impactPct: totalImpactPct,
          },
        },
      ],
    });
  };

  const handleExportPdf = async () => {
    const { summary, fileTags } = buildFilterMeta();
    const columns: ExportColumn[] = [
      { header: 'التاريخ / المستند', key: 'dateDoc', type: 'string' },
      { header: 'القطاع / السلسلة', key: 'sectorChain', type: 'string' },
      { header: 'الفرع', key: 'branchName', type: 'string' },
      { header: 'المندوب', key: 'repName', type: 'string' },
      { header: 'الصنف / الفئة', key: 'itemCat', type: 'string' },
      { header: 'الكمية', key: 'quantity', type: 'qty' },
      { header: 'القيمة (EGP)', key: 'effectiveDisplayValue', type: 'currency' },
      { header: 'النوع', key: 'movementLabel', type: 'string' },
      { header: 'التأثير (%)', key: 'impactPct', type: 'percent' },
    ];

    const PDF_MAX_ROWS = 400;
    const pdfRows = sortedRows.slice(0, PDF_MAX_ROWS);
    const isTruncated = sortedRows.length > PDF_MAX_ROWS;
    const pdfTotalQty = pdfRows.reduce((s, r) => s + r.quantity, 0);
    const pdfTotalEffectiveValue = pdfRows.reduce((s, r) => s + r.effectiveDisplayValue, 0);
    const pdfImpactPct =
      kpis.grossSales > 0 ? Number(((pdfTotalEffectiveValue / kpis.grossSales) * 100).toFixed(2)) : 0;
    const pdfFiltersSummary = isTruncated
      ? [...summary, `تنبيه PDF: يعرض أول ${pdfRows.length} من أصل ${sortedRows.length} حركة (استخدم Excel لتصدير الكل)`]
      : summary;

    await exportToPdf({
      filename: buildExportFilename('تحليل_المرتجعات_والبونص', fileTags, 'pdf'),
      tabTitle: 'تحليل المرتجعات والبونص',
      filtersSummary: pdfFiltersSummary,
      orientation: 'landscape',
      kpis: [
        {
          label: 'إجمالي المرتجعات',
          value: formatEGP(kpis.returnValue),
          sublabel: `كمية ${formatNum(kpis.returnQty)} · ${kpis.returnPctOfGross !== null ? `${kpis.returnPctOfGross}%` : '—'}`,
          tone: 'negative',
        },
        {
          label: 'إجمالي البونص / المجاني',
          value: formatEGP(kpis.bonusValue),
          sublabel: `كمية ${formatNum(kpis.bonusQty)} · ${kpis.bonusPctOfGrossSales !== null ? `${kpis.bonusPctOfGrossSales}%` : '—'}`,
          tone: 'accent',
        },
        {
          label: 'صافي المبيعات بعد المرتجع',
          value: formatEGP(kpis.netAfterReturns),
          sublabel: `من إجمالي ${formatEGP(kpis.grossSales)}`,
          tone: 'positive',
        },
        {
          label: 'صافي بعد المرتجع والبونص',
          value: formatEGP(kpis.netAfterReturnsAndBonus),
          sublabel: `${sortedRows.length} حركة مؤثرة`,
        },
      ],
      tables: [
        {
          title: isTruncated
            ? `تفاصيل حركات المرتجعات والبونص (أول ${pdfRows.length} من أصل ${sortedRows.length} سجل)`
            : 'تفاصيل حركات المرتجعات والبونص',
          columns,
          rows: pdfRows.map((r) => ({
            dateDoc: `${r.billingDate} · ${r.docNumber}`,
            sectorChain: `${r.sectorName} · ${r.chainName}`,
            branchName: `${r.branchName} (${r.branchCode})`,
            repName: `${r.repName} (${r.repCode})`,
            itemCat: `${r.itemName} · ${r.categoryName}`,
            quantity: r.quantity,
            effectiveDisplayValue: r.effectiveDisplayValue,
            movementLabel: r.movementLabel,
            impactPct: r.impactPct,
          })),
          totalRow: {
            dateDoc: isTruncated
              ? `إجمالي المعروض (${pdfRows.length} من ${sortedRows.length})`
              : `الإجمالي (${pdfRows.length})`,
            sectorChain: '',
            branchName: '',
            repName: '',
            itemCat: '',
            quantity: Number(pdfTotalQty.toFixed(3)),
            effectiveDisplayValue: Number(pdfTotalEffectiveValue.toFixed(2)),
            movementLabel: '',
            impactPct: pdfImpactPct,
          },
        },
      ],
    });
  };

  if (loading && !data) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-10 text-center text-sm text-slate-500">
        جاري تحميل تحليل المرتجعات والبونص...
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Top KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs text-slate-500 mb-1.5">
            <span className="font-semibold text-slate-700">إجمالي المرتجعات</span>
            <RotateCcw className="w-4 h-4 text-rose-600 shrink-0" />
          </div>
          <div className="text-xl font-bold text-rose-700 font-num tabular-nums" dir="ltr">
            {formatEGP(kpis.returnValue)}
          </div>
          <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
            <span>
              الكمية: <strong className="font-num tabular-nums text-slate-700">{formatNum(kpis.returnQty)}</strong> ·{' '}
              <strong className="font-num tabular-nums text-slate-700">{kpis.returnCount}</strong> سجل
            </span>
            <span className="font-num tabular-nums font-semibold text-rose-700" dir="ltr">
              {kpis.returnPctOfGross !== null ? `${formatPctOneDecimal(kpis.returnPctOfGross)} من الإجمالي` : '—'}
            </span>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs text-slate-500 mb-1.5">
            <span className="font-semibold text-slate-700">إجمالي البونص / المجاني</span>
            <Gift className="w-4 h-4 text-teal-700 shrink-0" />
          </div>
          <div className="text-xl font-bold text-teal-800 font-num tabular-nums" dir="ltr">
            {formatEGP(kpis.bonusValue)}
          </div>
          <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
            <span>
              الكمية: <strong className="font-num tabular-nums text-slate-700">{formatNum(kpis.bonusQty)}</strong> ·{' '}
              <strong className="font-num tabular-nums text-slate-700">{kpis.bonusCount}</strong> سجل
            </span>
            <span className="font-num tabular-nums font-semibold text-teal-700" dir="ltr">
              {kpis.bonusPctOfGrossSales !== null
                ? `${formatPctOneDecimal(kpis.bonusPctOfGrossSales)} من الإجمالي`
                : '—'}
            </span>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between text-xs text-slate-500 mb-1.5">
            <span className="font-semibold text-slate-700">صافي المبيعات الفعلي</span>
            <span className="text-[11px] font-medium text-slate-500">بعد المرتجع والبونص</span>
          </div>
          <div className="text-xl font-bold text-slate-900 font-num tabular-nums" dir="ltr">
            {formatEGP(estimateBonusValue ? kpis.netAfterReturnsAndBonus : kpis.netAfterReturns)}
          </div>
          <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
            <span>
              بعد المرتجع فقط:{' '}
              <strong className="font-num tabular-nums text-slate-700" dir="ltr">
                {formatEGP(kpis.netAfterReturns)}
              </strong>
            </span>
            <span>
              الموجب:{' '}
              <strong className="font-num tabular-nums text-slate-700" dir="ltr">
                {formatEGP(kpis.grossSales)}
              </strong>
            </span>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex items-center justify-between gap-2 text-xs mb-1.5">
            <span className="font-semibold text-slate-700">الأعلى تأثراً</span>
            <div className="inline-flex border border-slate-200 rounded-lg overflow-hidden text-[11px]">
              <button
                type="button"
                onClick={() => setTopEntityTab('categories')}
                className={`px-2 py-0.5 cursor-pointer whitespace-nowrap ${
                  topEntityTab === 'categories' ? 'bg-slate-900 text-white font-semibold' : 'bg-white text-slate-600'
                }`}
              >
                فئة
              </button>
              <button
                type="button"
                onClick={() => setTopEntityTab('branches')}
                className={`px-2 py-0.5 cursor-pointer whitespace-nowrap ${
                  topEntityTab === 'branches' ? 'bg-slate-900 text-white font-semibold' : 'bg-white text-slate-600'
                }`}
              >
                فرع
              </button>
              <button
                type="button"
                onClick={() => setTopEntityTab('reps')}
                className={`px-2 py-0.5 cursor-pointer whitespace-nowrap ${
                  topEntityTab === 'reps' ? 'bg-slate-900 text-white font-semibold' : 'bg-white text-slate-600'
                }`}
              >
                مندوب
              </button>
            </div>
          </div>
          <div className="text-sm font-bold text-slate-900 truncate" title={topLeader?.name || '—'}>
            {topLeader ? topLeader.name : 'لا توجد حركات'}
          </div>
          <div className="mt-1.5 flex items-center justify-between gap-2 text-[11px] text-slate-500">
            <span className="font-num tabular-nums text-slate-700 font-semibold" dir="ltr">
              {topLeader ? formatEGP(topLeader.totalAffectedValue) : '—'}
            </span>
            <span className="font-num tabular-nums text-slate-600" dir="ltr">
              {topLeader
                ? `مرتجع ${formatNum(topLeader.returnQty)} · بونص ${formatNum(topLeader.bonusQty)}`
                : ''}
            </span>
          </div>
        </div>
      </div>

      {/* Detection Rule Strip + Cascading Filters */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3">
          <div className="flex flex-wrap items-center gap-3 text-xs">
            <span className="inline-flex items-center gap-1.5 font-semibold text-slate-700 whitespace-nowrap">
              <SlidersHorizontal className="w-3.5 h-3.5 text-teal-700" />
              قواعد تمييز البونص والمرتجع:
            </span>
            <span className="text-slate-600">المرتجع: إشارة مرتجع أو كمية/قيمة سالبة</span>
            <span className="text-slate-300">|</span>
            <select
              aria-label="قاعدة احتساب البونص"
              value={bonusMode}
              onChange={(e) => setBonusMode(e.target.value as ReturnsBonusDetectionMode)}
              className="px-2.5 py-1 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
            >
              <option value="zero_sales_or_net">البونص: كمية موجبة وقيمة البيع أو الصافي = 0</option>
              <option value="zero_sales_and_net">البونص: كمية موجبة وتصفير البيع والصافي معاً</option>
            </select>
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer select-none whitespace-nowrap">
              <input
                type="checkbox"
                checked={estimateBonusValue}
                onChange={(e) => setEstimateBonusValue(e.target.checked)}
                className="rounded border-slate-300 text-teal-700 focus:ring-teal-600"
              />
              <span>تقدير قيمة البونص بمتوسط سعر الصنف</span>
            </label>
          </div>

          <ExportButtons
            onExportExcel={handleExportExcel}
            onExportPdf={handleExportPdf}
            disabled={sortedRows.length === 0}
          />
        </div>

        {/* Cascading Filters */}
        <div className="flex flex-wrap items-center gap-2.5">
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
            aria-label="نوع الحركة"
            value={movementFilter}
            onChange={(e) => setMovementFilter(e.target.value as MovementFilter)}
            className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700"
          >
            <option value="ALL">الكل (مرتجع + بونص)</option>
            <option value="return">المرتجعات فقط</option>
            <option value="bonus">البونص / المجاني فقط</option>
          </select>

          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="بحث برقم الفاتورة، الصنف، الفئة، الفرع، أو المندوب..."
              className="w-full pr-8 pl-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-600"
            />
          </div>

          {(supervisorFilter !== 'ALL' ||
            chainFilter !== 'ALL' ||
            repFilter !== 'ALL' ||
            movementFilter !== 'ALL' ||
            search.trim() !== '') && (
            <button
              type="button"
              onClick={resetLocalFilters}
              className="px-2.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 underline cursor-pointer whitespace-nowrap"
            >
              تصفير الفلاتر
            </button>
          )}
        </div>
      </div>

      {/* Top 3 Breakdown Summary Strip */}
      {activeTopList.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
            <h3 className="text-xs font-bold text-slate-800">
              أكثر 5{' '}
              {topEntityTab === 'categories' ? 'فئات' : topEntityTab === 'branches' ? 'فروع' : 'مناديب'}{' '}
              تأثراً بالمرتجعات والبونص في النطاق الحالي
            </h3>
            <span className="text-[11px] text-slate-500">
              مرتب حسب إجمالي الأثر المالي (مرتجع + بونص)
            </span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-slate-500">
                  <th className="py-1.5 px-2 text-right font-semibold">الاسم</th>
                  <th className="py-1.5 px-2 text-right font-semibold">القطاع</th>
                  <th className="py-1.5 px-2 text-center font-semibold">كمية المرتجع</th>
                  <th className="py-1.5 px-2 text-center font-semibold">قيمة المرتجع</th>
                  <th className="py-1.5 px-2 text-center font-semibold">كمية البونص</th>
                  <th className="py-1.5 px-2 text-center font-semibold">قيمة البونص</th>
                  <th className="py-1.5 px-2 text-center font-semibold">إجمالي الأثر</th>
                  <th className="py-1.5 px-2 text-center font-semibold">النسبة من المبيعات</th>
                </tr>
              </thead>
              <tbody>
                {activeTopList.slice(0, 5).map((item) => (
                  <tr key={item.key} className="border-b border-slate-100 last:border-0 hover:bg-slate-50/70">
                    <td className="py-1.5 px-2 font-semibold text-slate-800">
                      {item.name}
                      {item.code && item.code !== item.name && item.code !== '-' && (
                        <span className="text-[11px] font-num text-slate-400 mr-1.5" dir="ltr">
                          ({item.code})
                        </span>
                      )}
                    </td>
                    <td className="py-1.5 px-2 text-slate-600">{item.sectorName}</td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums text-rose-700" dir="ltr">
                      {formatNum(item.returnQty)}
                    </td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums text-rose-700" dir="ltr">
                      {formatEGP(item.returnValue)}
                    </td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums text-teal-700" dir="ltr">
                      {formatNum(item.bonusQty)}
                    </td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums text-teal-700" dir="ltr">
                      {formatEGP(item.bonusValue)}
                    </td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums font-bold text-slate-900" dir="ltr">
                      {formatEGP(item.totalAffectedValue)}
                    </td>
                    <td className="py-1.5 px-2 text-center font-num tabular-nums text-slate-700" dir="ltr">
                      {formatPctOneDecimal(item.sharePct)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Detailed Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <div className="text-xs font-bold text-slate-800">
            تفاصيل حركات المرتجعات والبونص ({sortedRows.length} سجل مطابق)
          </div>
          {sortedRows.length > PAGE_SIZE && (
            <div className="flex items-center gap-2 text-xs text-slate-600">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1 border border-slate-300 rounded-lg disabled:opacity-40 cursor-pointer"
                aria-label="الصفحة السابقة"
              >
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
              <span className="font-num tabular-nums">
                صفحة {safePage} من {totalPages}
              </span>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1 border border-slate-300 rounded-lg disabled:opacity-40 cursor-pointer"
                aria-label="الصفحة التالية"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
              </button>
            </div>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
              <tr>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('date')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>التاريخ / الفترة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('sector')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>القطاع / السلسلة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('branch')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الفرع</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('rep')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>المندوب</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('item')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الصنف / الفئة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('quantity')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>الكمية</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('value')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>القيمة</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">النوع</th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => toggleSort('impactPct')}
                    className="inline-flex items-center gap-1 cursor-pointer"
                  >
                    <span>نسبة التأثير (%)</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
              </tr>
            </thead>
            <tbody>
              {pagedRows.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 text-center text-slate-500">
                    لا توجد حركات مرتجع أو بونص مطابقة للفلاتر والقواعد الحالية
                  </td>
                </tr>
              ) : (
                pagedRows.map((row) => (
                  <tr key={row.id} className="border-b border-slate-100 hover:bg-slate-50/70">
                    <td className="py-2 px-3 whitespace-nowrap">
                      <div className="font-num tabular-nums font-semibold text-slate-800" dir="ltr">
                        {row.billingDate}
                      </div>
                      <div className="text-[11px] font-num text-slate-400" dir="ltr">
                        {row.docNumber}
                      </div>
                    </td>
                    <td className="py-2 px-3">
                      <div className="font-semibold text-slate-800">{row.sectorName}</div>
                      <div className="text-[11px] text-slate-500">
                        {row.chainName} · {row.supervisorName}
                      </div>
                    </td>
                    <td className="py-2 px-3">
                      <div className="font-medium text-slate-800">{row.branchName}</div>
                      <div className="text-[11px] font-num text-slate-400" dir="ltr">
                        {row.branchCode}
                      </div>
                    </td>
                    <td className="py-2 px-3">
                      <div className="font-medium text-slate-800">{row.repName}</div>
                      <div className="text-[11px] font-num text-slate-400" dir="ltr">
                        {row.repCode}
                      </div>
                    </td>
                    <td className="py-2 px-3">
                      <div className="font-medium text-slate-800">{row.itemName}</div>
                      <div className="text-[11px] text-slate-500">
                        {row.categoryName} · <span className="font-num">{row.itemCode}</span>
                      </div>
                    </td>
                    <td
                      className={`py-2 px-3 text-center font-num tabular-nums font-semibold ${
                        row.quantity < 0 ? 'text-rose-700' : 'text-slate-800'
                      }`}
                      dir="ltr"
                    >
                      {formatNum(row.quantity)}
                    </td>
                    <td
                      className={`py-2 px-3 text-center font-num tabular-nums font-semibold ${
                        row.isReturnComputed ? 'text-rose-700' : 'text-teal-800'
                      }`}
                      dir="ltr"
                    >
                      {formatEGP(row.effectiveDisplayValue)}
                      {row.isBonusComputed && estimateBonusValue && Math.abs(row.salesValue) <= 0.005 && (
                        <div className="text-[10px] font-normal text-slate-400" dir="rtl">
                          تقديري (مسجل 0)
                        </div>
                      )}
                    </td>
                    <td className="py-2 px-3 text-center whitespace-nowrap">
                      <span
                        className={`font-semibold ${
                          row.isReturnComputed ? 'text-rose-700' : 'text-teal-700'
                        }`}
                      >
                        {row.movementLabel}
                      </span>
                    </td>
                    <td className="py-2 px-3 text-center font-num tabular-nums text-slate-700" dir="ltr">
                      {formatPctOneDecimal(row.impactPct)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
