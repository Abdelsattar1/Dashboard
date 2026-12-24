import React, { useEffect, useMemo, useState } from 'react';
import {
  ArrowUpDown,
  Check,
  ChevronDown,
  ChevronUp,
  Copy,
  Info,
  Plus,
  Save,
  Search,
  Trash2,
  Trophy,
  X,
} from 'lucide-react';
import type {
  ClassAType,
  CompetitionAnalyticsResponse,
  CompetitionCatalogItem,
  CompetitionExtraGroupDefinition,
  CompetitionExtraGroupMetric,
  CompetitionItemConfig,
  CompetitionParticipantRow,
  CompetitionSectorGroupLabels,
  SalesSource,
} from '../types/bi';
import { apiRequest } from '../utils/api';
import { normalizeArabicName } from '../utils/normalize';
import {
  buildActiveFilterMeta,
  buildExportFilename,
  exportToExcel,
  exportToPdf,
  type ExportColumn,
  type ExportRowData,
} from '../utils/exporters';
import { formatNum, formatWholeQty } from '../utils/format';
import { parseSectorFilter } from '../utils/sector-filter';
import { ExportButtons } from './ExportButtons';

interface CompetitionsViewProps {
  data: CompetitionAnalyticsResponse | null;
  loading: boolean;
  isAdmin: boolean;
  canEditTargets: boolean;
  requestedSource: SalesSource;
  selectedSector: string;
  startDate: string;
  endDate: string;
  selectedCompetitionId: number | null;
  onSelectCompetition: (id: number | null) => void;
  onRefresh: () => void;
}

type RoleFilter = 'ALL' | CompetitionParticipantRow['roleKind'];
type SortKey =
  | 'default'
  | 'industrialSoldQty'
  | 'commercialSoldQty'
  | 'industrialTargetQty'
  | 'commercialTargetQty'
  | 'industrialAchievementPct'
  | 'commercialAchievementPct'
  | `extraSold:${string}`
  | `extraTarget:${string}`
  | `extraAch:${string}`;

interface TargetSplitDraft {
  ind: string;
  com: string;
}

interface ItemDraft {
  sector: string;
  itemCode: string;
  itemName: string;
  factorStr: string;
  itemGroup: 1 | 2;
}

const DEFAULT_SECTORS = ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش'];
const DEFAULT_GROUP1_LABEL = 'أصناف الصناعى';
const DEFAULT_GROUP2_LABEL = 'الأصناف التجارى';
const EMPTY_COMPETITIONS: CompetitionAnalyticsResponse['competitions'] = [];
const EMPTY_CATALOG_ITEMS: CompetitionCatalogItem[] = [];
const EMPTY_PARTICIPANTS: CompetitionParticipantRow[] = [];

function resolveGroupLabelText(raw: string | undefined, fallback: string): string {
  const clean = (raw || '').trim();
  return clean || fallback;
}

function prefixMetricLabel(prefix: string, groupLabel: string): string {
  const clean = groupLabel.trim();
  if (!clean) return prefix.trim();
  const trimmedPrefix = prefix.trim();
  if (clean.startsWith(trimmedPrefix)) return clean;
  return `${prefix}${clean}`;
}

function compactGroupLabel(label: string): string {
  const clean = label.replace(/\s+/g, ' ').trim();
  const stripped = clean
    .replace(/^(?:الأصناف|الاصناف|أصناف|اصناف|مجموعة)\s+/u, '')
    .trim();
  return stripped || clean;
}

function formatQty(value: number | null | undefined): string {
  return formatWholeQty(value);
}

function formatFactor(value: number | null | undefined): string {
  if (value === null || value === undefined || !Number.isFinite(value)) return '—';
  return value.toLocaleString('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 3,
  });
}

function roundWholeQty(val: number | null | undefined): number | null {
  if (val === null || val === undefined || !Number.isFinite(val)) return null;
  return Math.round(val);
}

function formatAchievement(pct: number | null | undefined): string {
  if (pct === null || pct === undefined || !Number.isFinite(pct)) return '—';
  return `${pct.toLocaleString('en-US', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  })}%`;
}

function roundQty(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Number(val.toFixed(3));
}

function safeAchievementPct(sold: number, target: number): number | null {
  if (!Number.isFinite(sold) || !Number.isFinite(target) || target <= 0) return null;
  const pct = (sold / target) * 100;
  if (!Number.isFinite(pct)) return null;
  return Number(pct.toFixed(2));
}

function resolveEffectiveItemGroup(
  itemGroup: 0 | 1 | 2 | undefined,
  classAType: ClassAType | undefined
): 0 | 1 | 2 {
  if (itemGroup === 1 || itemGroup === 2) return itemGroup;
  if (classAType === 'industrial') return 1;
  if (classAType === 'commercial') return 2;
  return 0;
}

function formatOriginClassALabel(classAType: ClassAType | undefined, raw?: string): string {
  if (classAType === 'industrial') return 'صناعى';
  if (classAType === 'commercial') return 'تجارى';
  return raw?.trim() || '';
}

function formatAssignedGroupLabel(
  itemGroup: 0 | 1 | 2 | undefined,
  classAType: ClassAType | undefined,
  group1Label: string = DEFAULT_GROUP1_LABEL,
  group2Label: string = DEFAULT_GROUP2_LABEL,
  raw?: string
): string {
  const effectiveGroup = resolveEffectiveItemGroup(itemGroup, classAType);
  if (effectiveGroup === 1) return group1Label;
  if (effectiveGroup === 2) return group2Label;
  return raw?.trim() || '—';
}

function getSectorItemCategoryLabel(cat: CompetitionCatalogItem | undefined, selectedSector: string): string {
  if (!cat) return '';
  const parsed = parseSectorFilter(selectedSector);
  const single = parsed.mode === 'MULTI' && parsed.sectors.length === 1 ? parsed.sectors[0] : '';
  if (single === 'التوب ريتيل') return cat.topRetailCategory || cat.chainsCategory || '';
  if (single === 'الجيش') return cat.armyCategory || cat.chainsCategory || '';
  return cat.chainsCategory || cat.topRetailCategory || cat.armyCategory || '';
}

function getRowRawSlotTargets(
  p: CompetitionParticipantRow,
  groupDefs?: CompetitionAnalyticsResponse['groupDefinitions']
): { slot1: number; slot2: number } {
  const sec = p.sectorName;
  const g1Slot = sec && groupDefs?.group1SectorSlots?.[sec];
  const g2Slot = sec && groupDefs?.group2SectorSlots?.[sec];

  const getValForRawSlot = (rawSlot: 1 | 2): number | undefined => {
    if (g1Slot === rawSlot && p.industrialApplicable !== false) return p.industrialTargetQty ?? 0;
    if (g2Slot === rawSlot && p.commercialApplicable !== false) return p.commercialTargetQty ?? 0;
    const extraDef = groupDefs?.extraGroups?.find(
      (d) => (d.sectorSlots?.[sec] ?? (d.sectors.includes(sec) ? d.slot : undefined)) === rawSlot
    );
    if (extraDef) {
      const m = p.extraGroups?.find((eg) => eg.key === extraDef.key && eg.applicable);
      if (m) return m.targetQty;
    }
    const fallbackExtra = p.extraGroups?.find((eg) => eg.slot === rawSlot && eg.applicable);
    if (fallbackExtra) return fallbackExtra.targetQty;
    return undefined;
  };

  return {
    slot1: getValForRawSlot(1) ?? (p.industrialApplicable !== false ? (p.industrialTargetQty ?? 0) : 0),
    slot2: getValForRawSlot(2) ?? (p.commercialApplicable !== false ? (p.commercialTargetQty ?? 0) : 0),
  };
}

function computeSectorRollupSplitFromList(
  rows: Array<{
    roleKind: CompetitionParticipantRow['roleKind'];
    sectorName: string;
    industrialTargetQty: number;
    commercialTargetQty: number;
  }>,
  sector: string
): { ind: number; com: number; total: number } {
  let secMgrInd = 0;
  let secMgrCom = 0;
  let supInd = 0;
  let supCom = 0;
  let repInd = 0;
  let repCom = 0;

  for (const r of rows) {
    if (r.sectorName !== sector) continue;
    if (r.roleKind === 'sector_manager') {
      secMgrInd += r.industrialTargetQty;
      secMgrCom += r.commercialTargetQty;
    } else if (r.roleKind === 'supervisor') {
      supInd += r.industrialTargetQty;
      supCom += r.commercialTargetQty;
    } else if (r.roleKind === 'sales_rep') {
      repInd += r.industrialTargetQty;
      repCom += r.commercialTargetQty;
    }
  }

  const ind = roundQty(secMgrInd > 0 ? secMgrInd : supInd > 0 ? supInd : repInd);
  const com = roundQty(secMgrCom > 0 ? secMgrCom : supCom > 0 ? supCom : repCom);
  return { ind, com, total: roundQty(ind + com) };
}

export const CompetitionsView: React.FC<CompetitionsViewProps> = ({
  data,
  loading,
  isAdmin,
  canEditTargets,
  requestedSource,
  selectedSector,
  startDate,
  endDate,
  onSelectCompetition,
  onRefresh,
}) => {
  const competition = data?.competition ?? null;
  const competitions = data?.competitions ?? EMPTY_COMPETITIONS;
  const catalogItems = data?.catalogItems ?? EMPTY_CATALOG_ITEMS;
  const participants = data?.participants ?? EMPTY_PARTICIPANTS;
  const availableSectors = useMemo(
    () => (data?.availableSectors && data.availableSectors.length > 0 ? data.availableSectors : DEFAULT_SECTORS),
    [data?.availableSectors]
  );

  // Competition create/rename/delete UI state
  const [creatingNew, setCreatingNew] = useState(false);
  const [newCompName, setNewCompName] = useState('');
  const [renamingComp, setRenamingComp] = useState(false);
  const [renameDraft, setRenameDraft] = useState('');
  const [confirmDeleteId, setConfirmDeleteId] = useState<number | null>(null);
  const [busyAction, setBusyAction] = useState(false);
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Per-sector item selection + standard strength factor drafts + custom group label drafts
  const [showItemsPanel, setShowItemsPanel] = useState(false);
  const [activeConfigSector, setActiveConfigSector] = useState<string>(DEFAULT_SECTORS[0]);
  const [copySourceSector, setCopySourceSector] = useState<string>('');
  const [itemSearch, setItemSearch] = useState('');
  const [defaultAddGroup, setDefaultAddGroup] = useState<1 | 2>(1);
  const [selectedItemDrafts, setSelectedItemDrafts] = useState<ItemDraft[]>([]);
  const [dirtySectors, setDirtySectors] = useState<string[]>([]);
  const [compGroup1Draft, setCompGroup1Draft] = useState<string>(DEFAULT_GROUP1_LABEL);
  const [compGroup2Draft, setCompGroup2Draft] = useState<string>(DEFAULT_GROUP2_LABEL);
  const [sectorGroupLabelsDraft, setSectorGroupLabelsDraft] = useState<CompetitionSectorGroupLabels>({});
  const [labelsDirty, setLabelsDirty] = useState(false);

  // Dual target qty drafts per participantKey (`صناعى` & `تجارى`)
  const [targetDrafts, setTargetDrafts] = useState<Record<string, TargetSplitDraft>>({});
  const [targetsDirty, setTargetsDirty] = useState(false);

  // Table filter, sort & expandable participant item breakdown
  const [roleFilter, setRoleFilter] = useState<RoleFilter>('ALL');
  const [searchText, setSearchText] = useState('');
  const [sortKey, setSortKey] = useState<SortKey>('default');
  const [sortAsc, setSortAsc] = useState(false);
  const [expandedParticipants, setExpandedParticipants] = useState<Record<string, boolean>>({});

  // Keep activeConfigSector aligned with availableSectors & single global sector filter
  useEffect(() => {
    const parsed = parseSectorFilter(selectedSector);
    if (parsed.mode === 'MULTI' && parsed.sectors.length === 1 && availableSectors.includes(parsed.sectors[0])) {
      setActiveConfigSector(parsed.sectors[0]);
      return;
    }
    if (!availableSectors.includes(activeConfigSector) && availableSectors.length > 0) {
      setActiveConfigSector(availableSectors[0]);
    }
  }, [selectedSector, availableSectors, activeConfigSector]);

  // Sync local item drafts & custom group labels whenever competition changes
  useEffect(() => {
    if (!competition) {
      setSelectedItemDrafts((prev) => (prev.length === 0 ? prev : []));
      setDirtySectors((prev) => (prev.length === 0 ? prev : []));
      setCompGroup1Draft(DEFAULT_GROUP1_LABEL);
      setCompGroup2Draft(DEFAULT_GROUP2_LABEL);
      setSectorGroupLabelsDraft({});
      setLabelsDirty(false);
      setRenamingComp((prev) => (prev ? false : prev));
      setConfirmDeleteId((prev) => (prev !== null ? null : prev));
      return;
    }
    setSelectedItemDrafts(
      competition.items.map((it) => ({
        sector: it.sector || '',
        itemCode: it.itemCode,
        itemName: it.itemName,
        factorStr: String(it.equivalentFactor),
        itemGroup:
          it.itemGroup === 1 || it.itemGroup === 2
            ? it.itemGroup
            : it.classAType === 'commercial'
              ? 2
              : 1,
      }))
    );
    setDirtySectors([]);
    setCompGroup1Draft(resolveGroupLabelText(competition.group1Label, DEFAULT_GROUP1_LABEL));
    setCompGroup2Draft(resolveGroupLabelText(competition.group2Label, DEFAULT_GROUP2_LABEL));
    setSectorGroupLabelsDraft(competition.sectorGroupLabels ?? {});
    setLabelsDirty(false);
    setRenameDraft(competition.name);
    setRenamingComp(false);
    setConfirmDeleteId(null);
    if (competition.items.length === 0 && isAdmin) {
      setShowItemsPanel(true);
    }
  }, [competition?.id, competition?.updatedAt, isAdmin]);

  // Sync local dual target drafts when participants load/refresh (preserving slot 1/2 even when mapped to Group 3+ or cross-slot)
  useEffect(() => {
    const next: Record<string, TargetSplitDraft> = {};
    for (const p of participants) {
      if (!p.isAutoTarget) {
        const rawSlots = getRowRawSlotTargets(p, data?.groupDefinitions);
        next[p.participantKey] = {
          ind: String(rawSlots.slot1),
          com: String(rawSlots.slot2),
        };
      }
    }
    setTargetDrafts((prev) => {
      const prevKeys = Object.keys(prev);
      const nextKeys = Object.keys(next);
      if (
        prevKeys.length === nextKeys.length &&
        nextKeys.every((k) => prev[k]?.ind === next[k].ind && prev[k]?.com === next[k].com)
      ) {
        return prev;
      }
      return next;
    });
    setTargetsDirty((prev) => (prev ? false : prev));
  }, [competition?.id, participants, data?.groupDefinitions]);

  // Catalog lookup map
  const catalogByCode = useMemo(() => {
    const map = new Map<string, CompetitionCatalogItem>();
    for (const item of catalogItems) {
      map.set(item.itemCode, item);
    }
    return map;
  }, [catalogItems]);

  const countsBySector = useMemo(() => {
    const map = new Map<string, number>();
    for (const sec of availableSectors) {
      map.set(sec, 0);
    }
    for (const it of selectedItemDrafts) {
      map.set(it.sector, (map.get(it.sector) ?? 0) + 1);
    }
    return map;
  }, [availableSectors, selectedItemDrafts]);

  const activeSectorDrafts = useMemo(
    () => selectedItemDrafts.filter((it) => it.sector === activeConfigSector),
    [selectedItemDrafts, activeConfigSector]
  );

  const legacyUntaggedDrafts = useMemo(
    () => selectedItemDrafts.filter((it) => !it.sector),
    [selectedItemDrafts]
  );

  const copySourceOptions = useMemo(() => {
    const opts = availableSectors
      .filter((sec) => sec !== activeConfigSector)
      .map((sec) => ({
        sector: sec,
        label: `${sec} (${formatNum(countsBySector.get(sec) ?? 0)} صنف)`,
        count: countsBySector.get(sec) ?? 0,
      }));
    if (legacyUntaggedDrafts.length > 0) {
      opts.push({
        sector: '__LEGACY__',
        label: `الأصناف العامة السابقة (${formatNum(legacyUntaggedDrafts.length)} صنف)`,
        count: legacyUntaggedDrafts.length,
      });
    }
    return opts;
  }, [availableSectors, activeConfigSector, countsBySector, legacyUntaggedDrafts.length]);

  useEffect(() => {
    if (copySourceOptions.some((o) => o.sector === copySourceSector && o.count > 0)) {
      return;
    }
    const firstWithItems = copySourceOptions.find((o) => o.count > 0);
    setCopySourceSector(firstWithItems?.sector ?? copySourceOptions[0]?.sector ?? '');
  }, [copySourceOptions, copySourceSector]);

  const selectedDraftByCode = useMemo(() => {
    const map = new Map<string, ItemDraft>();
    for (const it of activeSectorDrafts) {
      map.set(it.itemCode, it);
    }
    return map;
  }, [activeSectorDrafts]);

  // Respect top-level selectedSector filter for KPI cards and exports
  const visibleSelectedDrafts = useMemo(() => {
    const parsed = parseSectorFilter(selectedSector);
    if (parsed.mode === 'UNLINKED') return [];
    const visibleSectors = parsed.mode === 'ALL' ? availableSectors : parsed.sectors;
    const targetSet = new Set(visibleSectors);
    const explicitSectors = new Set(selectedItemDrafts.map((d) => d.sector).filter(Boolean));
    const hasUnconfiguredVisibleSector =
      visibleSectors.length === 0
        ? explicitSectors.size === 0
        : visibleSectors.some((sec) => !explicitSectors.has(sec));
    return selectedItemDrafts.filter((d) => {
      if (!d.sector) return hasUnconfiguredVisibleSector;
      return parsed.mode === 'ALL' ? true : targetSet.has(d.sector);
    });
  }, [selectedItemDrafts, selectedSector, availableSectors]);

  const baseCompGroup1Label = useMemo(
    () => resolveGroupLabelText(compGroup1Draft, DEFAULT_GROUP1_LABEL),
    [compGroup1Draft]
  );
  const baseCompGroup2Label = useMemo(
    () => resolveGroupLabelText(compGroup2Draft, DEFAULT_GROUP2_LABEL),
    [compGroup2Draft]
  );

  const resolveLabelsForSector = (sec?: string): { g1: string; g2: string } => {
    const key = (sec || '').trim();
    if (key && Object.prototype.hasOwnProperty.call(sectorGroupLabelsDraft, key)) {
      const ov = sectorGroupLabelsDraft[key];
      return {
        g1: resolveGroupLabelText(ov?.group1Label, baseCompGroup1Label),
        g2: resolveGroupLabelText(ov?.group2Label, baseCompGroup2Label),
      };
    }
    return { g1: baseCompGroup1Label, g2: baseCompGroup2Label };
  };

  const extraGroupDefs = useMemo<CompetitionExtraGroupDefinition[]>(() => {
    const serverDefs = data?.groupDefinitions?.extraGroups ?? [];
    if (serverDefs.length === 0) return [];
    return serverDefs.map((def) => {
      if (!labelsDirty || def.sectors.length === 0) return def;
      const sampleSec = def.sectors[0];
      const sampleSlot = def.sectorSlots?.[sampleSec] ?? def.slot;
      const ov = sectorGroupLabelsDraft[sampleSec];
      if (!ov) return def;
      const liveLabel =
        sampleSlot === 1
          ? resolveGroupLabelText(ov.group1Label, baseCompGroup1Label)
          : resolveGroupLabelText(ov.group2Label, baseCompGroup2Label);
      return liveLabel === def.label ? def : { ...def, label: liveLabel };
    });
  }, [data?.groupDefinitions?.extraGroups, labelsDirty, sectorGroupLabelsDraft, baseCompGroup1Label, baseCompGroup2Label]);

  const group1SectorSlots = useMemo<Record<string, 1 | 2>>(() => {
    const serverSlots = data?.groupDefinitions?.group1SectorSlots;
    if (serverSlots) return serverSlots;
    const out: Record<string, 1 | 2> = {};
    for (const sec of data?.groupDefinitions?.group1Sectors ?? []) out[sec] = 1;
    return out;
  }, [data?.groupDefinitions?.group1SectorSlots, data?.groupDefinitions?.group1Sectors]);

  const group2SectorSlots = useMemo<Record<string, 1 | 2>>(() => {
    const serverSlots = data?.groupDefinitions?.group2SectorSlots;
    if (serverSlots) return serverSlots;
    const out: Record<string, 1 | 2> = {};
    for (const sec of data?.groupDefinitions?.group2Sectors ?? []) out[sec] = 2;
    return out;
  }, [data?.groupDefinitions?.group2SectorSlots, data?.groupDefinitions?.group2Sectors]);

  const resolveSlotDest = useMemo(() => {
    return (sec: string, rawSlot: 1 | 2): { kind: 'primary1' } | { kind: 'primary2' } | { kind: 'extra'; key: string } => {
      if (!sec || extraGroupDefs.length === 0) {
        return rawSlot === 1 ? { kind: 'primary1' } : { kind: 'primary2' };
      }
      if (group1SectorSlots[sec] === rawSlot) return { kind: 'primary1' };
      if (group2SectorSlots[sec] === rawSlot) return { kind: 'primary2' };
      const matchingExtra = extraGroupDefs.find(
        (d) => (d.sectorSlots?.[sec] ?? (d.sectors.includes(sec) ? d.slot : undefined)) === rawSlot
      );
      if (matchingExtra) return { kind: 'extra', key: matchingExtra.key };
      return rawSlot === 1 ? { kind: 'primary1' } : { kind: 'primary2' };
    };
  }, [extraGroupDefs, group1SectorSlots, group2SectorSlots]);

  const { displayGroup1Label, displayGroup2Label } = useMemo(() => {
    if (!labelsDirty && data?.groupDefinitions) {
      return {
        displayGroup1Label: data.groupDefinitions.group1Label || baseCompGroup1Label,
        displayGroup2Label: data.groupDefinitions.group2Label || baseCompGroup2Label,
      };
    }
    const parsed = parseSectorFilter(selectedSector);
    if (parsed.mode === 'MULTI' && parsed.sectors.length === 1) {
      const ov = sectorGroupLabelsDraft[parsed.sectors[0]];
      if (ov) {
        return {
          displayGroup1Label: resolveGroupLabelText(ov.group1Label, baseCompGroup1Label),
          displayGroup2Label: resolveGroupLabelText(ov.group2Label, baseCompGroup2Label),
        };
      }
    }
    return {
      displayGroup1Label: baseCompGroup1Label,
      displayGroup2Label: baseCompGroup2Label,
    };
  }, [selectedSector, sectorGroupLabelsDraft, baseCompGroup1Label, baseCompGroup2Label, labelsDirty, data?.groupDefinitions]);

  const selectedGroupCounts = useMemo(() => {
    let group1 = 0;
    let group2 = 0;
    const extraCounts: Record<string, number> = {};
    for (const def of extraGroupDefs) {
      extraCounts[def.key] = 0;
    }
    for (const it of visibleSelectedDrafts) {
      const cat = catalogByCode.get(it.itemCode);
      const effGroup = resolveEffectiveItemGroup(it.itemGroup, cat?.classAType);
      if (effGroup !== 1 && effGroup !== 2) continue;
      const dest = resolveSlotDest(it.sector || '', effGroup);
      if (dest.kind === 'primary1') {
        group1++;
      } else if (dest.kind === 'primary2') {
        group2++;
      } else {
        extraCounts[dest.key] = (extraCounts[dest.key] ?? 0) + 1;
      }
    }
    return { group1, group2, extraCounts };
  }, [visibleSelectedDrafts, catalogByCode, extraGroupDefs, resolveSlotDest]);

  const activeSectorHasCustomLabels = Object.prototype.hasOwnProperty.call(
    sectorGroupLabelsDraft,
    activeConfigSector
  );
  const activeSectorGroup1Label = activeSectorHasCustomLabels
    ? resolveGroupLabelText(sectorGroupLabelsDraft[activeConfigSector]?.group1Label, baseCompGroup1Label)
    : baseCompGroup1Label;
  const activeSectorGroup2Label = activeSectorHasCustomLabels
    ? resolveGroupLabelText(sectorGroupLabelsDraft[activeConfigSector]?.group2Label, baseCompGroup2Label)
    : baseCompGroup2Label;

  const filteredCatalog = useMemo(() => {
    const q = itemSearch.trim().toLowerCase();
    if (!q) return catalogItems;
    return catalogItems.filter(
      (it) =>
        it.itemName.toLowerCase().includes(q) ||
        it.itemCode.toLowerCase().includes(q) ||
        it.categoryName.toLowerCase().includes(q) ||
        it.chainsCategory.toLowerCase().includes(q) ||
        it.armyCategory.toLowerCase().includes(q) ||
        it.topRetailCategory.toLowerCase().includes(q)
    );
  }, [catalogItems, itemSearch]);

  const markActiveSectorDirty = () => {
    setDirtySectors((prev) => (prev.includes(activeConfigSector) ? prev : [...prev, activeConfigSector]));
  };

  const toggleCatalogItem = (item: CompetitionCatalogItem) => {
    if (!isAdmin) return;
    setFeedback(null);
    markActiveSectorDirty();
    setSelectedItemDrafts((prev) => {
      if (prev.some((x) => x.sector === activeConfigSector && x.itemCode === item.itemCode)) {
        return prev.filter((x) => !(x.sector === activeConfigSector && x.itemCode === item.itemCode));
      }
      return [
        ...prev,
        {
          sector: activeConfigSector,
          itemCode: item.itemCode,
          itemName: item.itemName,
          factorStr: '1',
          itemGroup: defaultAddGroup,
        },
      ];
    });
  };

  const selectAllFilteredCatalog = () => {
    if (!isAdmin) return;
    setFeedback(null);
    markActiveSectorDirty();
    setSelectedItemDrafts((prev) => {
      const existing = new Set(
        prev.filter((x) => x.sector === activeConfigSector).map((x) => x.itemCode)
      );
      const additions: ItemDraft[] = filteredCatalog
        .filter((it) => !existing.has(it.itemCode))
        .map((it) => ({
          sector: activeConfigSector,
          itemCode: it.itemCode,
          itemName: it.itemName,
          factorStr: '1',
          itemGroup: defaultAddGroup,
        }));
      return [...prev, ...additions];
    });
  };

  const clearSelectedItems = () => {
    if (!isAdmin) return;
    setFeedback(null);
    markActiveSectorDirty();
    setSelectedItemDrafts((prev) => prev.filter((x) => x.sector !== activeConfigSector));
  };

  const updateFactorStr = (itemCode: string, val: string) => {
    setFeedback(null);
    markActiveSectorDirty();
    setSelectedItemDrafts((prev) =>
      prev.map((it) =>
        it.sector === activeConfigSector && it.itemCode === itemCode ? { ...it, factorStr: val } : it
      )
    );
  };

  const updateItemGroup = (itemCode: string, group: 1 | 2) => {
    if (!isAdmin) return;
    setFeedback(null);
    markActiveSectorDirty();
    setSelectedItemDrafts((prev) =>
      prev.map((it) =>
        it.sector === activeConfigSector && it.itemCode === itemCode ? { ...it, itemGroup: group } : it
      )
    );
  };

  const handleCopyItemsFromSector = () => {
    if (!isAdmin || !copySourceSector) return;
    const isLegacySource = copySourceSector === '__LEGACY__';
    const sourceItems = isLegacySource
      ? legacyUntaggedDrafts
      : selectedItemDrafts.filter((it) => it.sector === copySourceSector);
    if (sourceItems.length === 0) {
      setFeedback({
        type: 'error',
        text: isLegacySource
          ? 'لا توجد أصناف عامة سابقة لنسخها'
          : `لا توجد أصناف محددة في قطاع ${copySourceSector} لنسخها`,
      });
      return;
    }
    setSelectedItemDrafts((prev) => [
      ...prev.filter((it) => it.sector !== activeConfigSector),
      ...sourceItems.map((it) => ({
        sector: activeConfigSector,
        itemCode: it.itemCode,
        itemName: it.itemName,
        factorStr: it.factorStr,
        itemGroup: it.itemGroup,
      })),
    ]);
    markActiveSectorDirty();
    setFeedback({
      type: 'success',
      text: `تم نسخ ${formatNum(sourceItems.length)} صنف إلى قطاع «${activeConfigSector}». اضغط حفظ لاعتماد التعديلات.`,
    });
  };

  const handleCreateCompetition = async (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newCompName.trim();
    if (!clean) {
      setFeedback({ type: 'error', text: 'يرجى إدخال اسم المسابقة أولاً' });
      return;
    }
    setBusyAction(true);
    setFeedback(null);
    try {
      const res = await apiRequest<{ competition: { id: number; name: string } }>('/api/competitions', {
        method: 'POST',
        body: JSON.stringify({ name: clean, items: [] }),
      });
      setNewCompName('');
      setCreatingNew(false);
      setShowItemsPanel(true);
      onSelectCompetition(res.competition.id);
      onRefresh();
      setFeedback({ type: 'success', text: `تم إنشاء المسابقة «${res.competition.name}» بنجاح` });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر إنشاء المسابقة' });
    } finally {
      setBusyAction(false);
    }
  };

  const handleSaveRename = async () => {
    if (!competition) return;
    const clean = renameDraft.trim();
    if (!clean) {
      setFeedback({ type: 'error', text: 'اسم المسابقة لا يمكن أن يكون فارغاً' });
      return;
    }
    setBusyAction(true);
    setFeedback(null);
    try {
      await apiRequest(`/api/competitions/${competition.id}`, {
        method: 'PUT',
        body: JSON.stringify({ name: clean }),
      });
      setRenamingComp(false);
      onRefresh();
      setFeedback({ type: 'success', text: 'تم تحديث اسم المسابقة' });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر تحديث اسم المسابقة' });
    } finally {
      setBusyAction(false);
    }
  };

  const handleDeleteCompetition = async (compId: number) => {
    setBusyAction(true);
    setFeedback(null);
    try {
      await apiRequest(`/api/competitions/${compId}`, { method: 'DELETE' });
      setConfirmDeleteId(null);
      onSelectCompetition(null);
      onRefresh();
      setFeedback({ type: 'success', text: 'تم حذف المسابقة' });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر حذف المسابقة' });
    } finally {
      setBusyAction(false);
    }
  };

  const buildLabelsPayload = () => {
    const baseG1 = resolveGroupLabelText(compGroup1Draft, DEFAULT_GROUP1_LABEL);
    const baseG2 = resolveGroupLabelText(compGroup2Draft, DEFAULT_GROUP2_LABEL);
    const sanitizedSectorLabels: CompetitionSectorGroupLabels = {};
    for (const [sec, pair] of Object.entries(sectorGroupLabelsDraft)) {
      if (!sec || !pair) continue;
      const g1 = (pair.group1Label || '').trim();
      const g2 = (pair.group2Label || '').trim();
      const storedG1 = g1 === DEFAULT_GROUP1_LABEL || g1 === baseG1 ? '' : g1;
      const storedG2 = g2 === DEFAULT_GROUP2_LABEL || g2 === baseG2 ? '' : g2;
      if (!storedG1 && !storedG2) continue;
      sanitizedSectorLabels[sec] = {
        group1Label: storedG1,
        group2Label: storedG2,
      };
    }
    return {
      group1Label: compGroup1Draft.trim(),
      group2Label: compGroup2Draft.trim(),
      sectorGroupLabels: sanitizedSectorLabels,
    };
  };

  const handleSaveGroupLabelsOnly = async () => {
    if (!competition) return;
    setBusyAction(true);
    setFeedback(null);
    try {
      await apiRequest(`/api/competitions/${competition.id}`, {
        method: 'PUT',
        body: JSON.stringify(buildLabelsPayload()),
      });
      setLabelsDirty(false);
      onRefresh();
      setFeedback({ type: 'success', text: 'تم حفظ مسميات المجموعات وانعكاسها على كامل الشاشة والتصدير' });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر حفظ مسميات المجموعات' });
    } finally {
      setBusyAction(false);
    }
  };

  const handleSaveItems = async () => {
    if (!competition) return;
    if (dirtySectors.length === 0 && labelsDirty) {
      await handleSaveGroupLabelsOnly();
      return;
    }
    const sectorsToSave = dirtySectors.length > 0 ? dirtySectors : [activeConfigSector];
    const payloadsBySector: Array<{ sector: string; items: CompetitionItemConfig[] }> = [];

    for (const sec of sectorsToSave) {
      const draftsForSec = selectedItemDrafts.filter((d) => d.sector === sec);
      const secItems: CompetitionItemConfig[] = [];
      for (const draft of draftsForSec) {
        const parsed = draft.factorStr.trim() === '' ? 1 : Number(draft.factorStr);
        if (!Number.isFinite(parsed) || parsed < 0) {
          setFeedback({
            type: 'error',
            text: `معامل الشدة المعيارية غير صالح للصنف ${draft.itemName} (${draft.itemCode}) في قطاع ${sec || 'العام'}`,
          });
          return;
        }
        secItems.push({
          sector: sec,
          itemCode: draft.itemCode,
          itemName: draft.itemName,
          equivalentFactor: parsed,
          itemGroup: draft.itemGroup,
        });
      }
      payloadsBySector.push({ sector: sec, items: secItems });
    }

    const labelsPayload = buildLabelsPayload();
    setBusyAction(true);
    setFeedback(null);
    try {
      for (let idx = 0; idx < payloadsBySector.length; idx++) {
        const entry = payloadsBySector[idx];
        await apiRequest(`/api/competitions/${competition.id}`, {
          method: 'PUT',
          body: JSON.stringify({
            sectorScope: entry.sector,
            items: entry.items,
            ...(idx === 0 ? labelsPayload : {}),
          }),
        });
      }
      setDirtySectors([]);
      setLabelsDirty(false);
      onRefresh();
      setFeedback({
        type: 'success',
        text:
          sectorsToSave.length === 1
            ? `تم حفظ أصناف ومسميات قطاع «${sectorsToSave[0] || 'العام'}» مع الاحتفاظ بباقي القطاعات`
            : `تم حفظ أصناف ومسميات ${formatNum(sectorsToSave.length)} قطاعات بنجاح`,
      });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر حفظ الأصناف' });
    } finally {
      setBusyAction(false);
    }
  };

  const handleClearLegacyUntaggedItems = async () => {
    if (!competition || !isAdmin) return;
    setBusyAction(true);
    setFeedback(null);
    try {
      await apiRequest(`/api/competitions/${competition.id}`, {
        method: 'PUT',
        body: JSON.stringify({ sectorScope: '', items: [] }),
      });
      setSelectedItemDrafts((prev) => prev.filter((it) => it.sector !== ''));
      setDirtySectors((prev) => prev.filter((s) => s !== ''));
      onRefresh();
      setFeedback({
        type: 'success',
        text: 'تم حذف الأصناف العامة السابقة، وأصبحت المسابقة تعتمد على أصناف كل قطاع فقط.',
      });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر حذف الأصناف القديمة' });
    } finally {
      setBusyAction(false);
    }
  };

  const handleSaveTargets = async () => {
    if (!competition) return;
    const targetsPayload: Array<{
      participantKey: string;
      industrialTargetQty: number;
      commercialTargetQty: number;
    }> = [];

    for (const p of participants) {
      if (p.isAutoTarget) continue;
      const draft = targetDrafts[p.participantKey];
      const rawSlots = getRowRawSlotTargets(p, data?.groupDefinitions);
      const rawInd = (draft?.ind ?? String(rawSlots.slot1)).trim();
      const rawCom = (draft?.com ?? String(rawSlots.slot2)).trim();
      const parsedInd = rawInd === '' ? 0 : Number(rawInd);
      const parsedCom = rawCom === '' ? 0 : Number(rawCom);
      const getSlotLabel = (rawSlot: 1 | 2): string => {
        const dest = resolveSlotDest(p.sectorName, rawSlot);
        if (dest.kind === 'primary1') return displayGroup1Label;
        if (dest.kind === 'primary2') return displayGroup2Label;
        return extraGroupDefs.find((d) => d.key === dest.key)?.label ?? (rawSlot === 1 ? displayGroup1Label : displayGroup2Label);
      };
      const slot1Label = getSlotLabel(1);
      const slot2Label = getSlotLabel(2);
      if (!Number.isFinite(parsedInd) || parsedInd < 0) {
        setFeedback({
          type: 'error',
          text: `قيمة ${prefixMetricLabel('هدف ', slot1Label)} غير صالحة للمشارك ${p.employeeName}`,
        });
        return;
      }
      if (!Number.isFinite(parsedCom) || parsedCom < 0) {
        setFeedback({
          type: 'error',
          text: `قيمة ${prefixMetricLabel('هدف ', slot2Label)} غير صالحة للمشارك ${p.employeeName}`,
        });
        return;
      }
      targetsPayload.push({
        participantKey: p.participantKey,
        industrialTargetQty: roundQty(parsedInd),
        commercialTargetQty: roundQty(parsedCom),
      });
    }

    setBusyAction(true);
    setFeedback(null);
    try {
      await apiRequest(`/api/competitions/${competition.id}/targets`, {
        method: 'PUT',
        body: JSON.stringify({ targets: targetsPayload }),
      });
      setTargetsDirty(false);
      onRefresh();
      const allGroupLabels = [
        displayGroup1Label,
        displayGroup2Label,
        ...extraGroupDefs.map((d) => d.label),
      ].join(' و');
      setFeedback({
        type: 'success',
        text: `تم حفظ أهداف ${allGroupLabels} وتحديث إجماليات مديري الإدارات`,
      });
    } catch (err) {
      setFeedback({ type: 'error', text: err instanceof Error ? err.message : 'تعذر حفظ الأهداف الكمية' });
    } finally {
      setBusyAction(false);
    }
  };

  // Compute live participants with instant client-side recalculation for all group targets, %s, and مدير إدارة rollup
  const liveParticipants = useMemo(() => {
    const subRowsOld = participants.filter((p) => !p.isAutoTarget);
    const subRowsOldForRollup = subRowsOld.map((p) => {
      const slots = getRowRawSlotTargets(p, data?.groupDefinitions);
      return {
        roleKind: p.roleKind,
        sectorName: p.sectorName,
        industrialTargetQty: slots.slot1,
        commercialTargetQty: slots.slot2,
      };
    });

    const subRowsNew = subRowsOld.map((p) => {
      const draft = targetDrafts[p.participantKey];
      const rawSlots = getRowRawSlotTargets(p, data?.groupDefinitions);
      const rawInd = draft?.ind;
      const rawCom = draft?.com;
      const parsedInd = rawInd === undefined ? rawSlots.slot1 : rawInd.trim() === '' ? 0 : Number(rawInd);
      const parsedCom = rawCom === undefined ? rawSlots.slot2 : rawCom.trim() === '' ? 0 : Number(rawCom);
      const validInd = Number.isFinite(parsedInd) && parsedInd >= 0 ? roundQty(parsedInd) : rawSlots.slot1;
      const validCom = Number.isFinite(parsedCom) && parsedCom >= 0 ? roundQty(parsedCom) : rawSlots.slot2;
      return {
        ...p,
        liveIndTarget: validInd,
        liveComTarget: validCom,
      };
    });

    const newSplitByKey = new Map<string, { ind: number; com: number }>();
    for (const sr of subRowsNew) {
      newSplitByKey.set(sr.participantKey, { ind: sr.liveIndTarget, com: sr.liveComTarget });
    }

    const sectorsInView = Array.from(new Set(subRowsOld.map((r) => r.sectorName).filter(Boolean)));
    const deltaBySector = new Map<string, { ind: number; com: number }>();
    for (const sec of sectorsInView) {
      const oldRoll = computeSectorRollupSplitFromList(subRowsOldForRollup, sec);
      const newRoll = computeSectorRollupSplitFromList(
        subRowsNew.map((r) => ({
          roleKind: r.roleKind,
          sectorName: r.sectorName,
          industrialTargetQty: r.liveIndTarget,
          commercialTargetQty: r.liveComTarget,
        })),
        sec
      );
      deltaBySector.set(sec, {
        ind: newRoll.ind - oldRoll.ind,
        com: newRoll.com - oldRoll.com,
      });
    }

    return participants.map((p) => {
      const indApplicable = p.industrialApplicable !== false;
      const comApplicable = p.commercialApplicable !== false;
      let industrialTargetQty = indApplicable ? p.industrialTargetQty : 0;
      let commercialTargetQty = comApplicable ? p.commercialTargetQty : 0;
      let nextExtraGroups: CompetitionExtraGroupMetric[] | undefined = p.extraGroups;

      if (p.isAutoTarget) {
        let deltaInd = 0;
        let deltaCom = 0;
        const deltaExtraByKey = new Map<string, number>();
        const applyManagedDelta = (
          dest: ReturnType<typeof resolveSlotDest>,
          deltaVal: number
        ) => {
          if (dest.kind === 'primary1') {
            deltaInd += deltaVal;
          } else if (dest.kind === 'primary2') {
            deltaCom += deltaVal;
          } else {
            deltaExtraByKey.set(dest.key, (deltaExtraByKey.get(dest.key) ?? 0) + deltaVal);
          }
        };

        for (const sec of p.managedSectors) {
          const d = deltaBySector.get(sec);
          if (!d) continue;
          applyManagedDelta(resolveSlotDest(sec, 1), d.ind);
          applyManagedDelta(resolveSlotDest(sec, 2), d.com);
        }
        industrialTargetQty = indApplicable ? Math.max(0, roundQty(p.industrialTargetQty + deltaInd)) : 0;
        commercialTargetQty = comApplicable ? Math.max(0, roundQty(p.commercialTargetQty + deltaCom)) : 0;

        if (p.extraGroups && p.extraGroups.length > 0) {
          nextExtraGroups = p.extraGroups.map((eg) => {
            const matchingLabel = extraGroupDefs.find((d) => d.key === eg.key)?.label ?? eg.label;
            if (!eg.applicable) {
              return matchingLabel === eg.label ? eg : { ...eg, label: matchingLabel };
            }
            const nextTarget = Math.max(0, roundQty(eg.targetQty + (deltaExtraByKey.get(eg.key) ?? 0)));
            return {
              ...eg,
              label: matchingLabel,
              targetQty: nextTarget,
              achievementPct: safeAchievementPct(eg.soldQty, nextTarget),
            };
          });
        }
      } else {
        const split = newSplitByKey.get(p.participantKey);
        if (split) {
          const pG1Slot = group1SectorSlots[p.sectorName] ?? 1;
          const pG2Slot = group2SectorSlots[p.sectorName] ?? 2;
          industrialTargetQty = indApplicable ? (pG1Slot === 1 ? split.ind : split.com) : 0;
          commercialTargetQty = comApplicable ? (pG2Slot === 1 ? split.ind : split.com) : 0;
          if (p.extraGroups && p.extraGroups.length > 0) {
            nextExtraGroups = p.extraGroups.map((eg) => {
              const def = extraGroupDefs.find((d) => d.key === eg.key);
              const matchingLabel = def?.label ?? eg.label;
              if (!eg.applicable) {
                return matchingLabel === eg.label ? eg : { ...eg, label: matchingLabel };
              }
              const rawSlot = def?.sectorSlots?.[p.sectorName] ?? eg.slot;
              const nextTarget = rawSlot === 1 ? split.ind : split.com;
              return {
                ...eg,
                label: matchingLabel,
                targetQty: nextTarget,
                achievementPct: safeAchievementPct(eg.soldQty, nextTarget),
              };
            });
          }
        }
      }

      const extraTargetSum = (nextExtraGroups ?? []).reduce(
        (acc, eg) => acc + (eg.applicable ? eg.targetQty : 0),
        0
      );
      const targetQty =
        industrialTargetQty > 0 || commercialTargetQty > 0 || extraTargetSum > 0
          ? roundQty(industrialTargetQty + commercialTargetQty + extraTargetSum)
          : p.targetQty;
      const remainingQty = targetQty > 0 ? Math.max(0, roundQty(targetQty - p.soldStandardQty)) : 0;

      return {
        ...p,
        industrialTargetQty,
        commercialTargetQty,
        targetQty,
        remainingQty,
        achievementPct: safeAchievementPct(p.soldStandardQty, targetQty),
        industrialAchievementPct: indApplicable
          ? safeAchievementPct(p.industrialSoldQty, industrialTargetQty)
          : null,
        commercialAchievementPct: comApplicable
          ? safeAchievementPct(p.commercialSoldQty, commercialTargetQty)
          : null,
        ...(nextExtraGroups ? { extraGroups: nextExtraGroups } : {}),
      };
    });
  }, [participants, targetDrafts, extraGroupDefs, group1SectorSlots, group2SectorSlots, resolveSlotDest, data?.groupDefinitions]);

  // Base non-overlapping summary across visible sectors (used when roleFilter === 'ALL' and no search query)
  const baseSectorSummary = useMemo(() => {
    const subRows = liveParticipants.filter((p) => !p.isAutoTarget);
    const subRowsForRollup = subRows.map((p) => {
      const slots = getRowRawSlotTargets(p, data?.groupDefinitions);
      return {
        roleKind: p.roleKind,
        sectorName: p.sectorName,
        industrialTargetQty: slots.slot1,
        commercialTargetQty: slots.slot2,
      };
    });
    const sectors = Array.from(new Set(subRows.map((p) => p.sectorName).filter(Boolean)));
    let totalIndTarget = 0;
    let totalComTarget = 0;
    const extraTargetByKey: Record<string, number> = {};
    for (const def of extraGroupDefs) {
      extraTargetByKey[def.key] = 0;
    }

    const addTargetDest = (dest: ReturnType<typeof resolveSlotDest>, val: number) => {
      if (dest.kind === 'primary1') totalIndTarget += val;
      else if (dest.kind === 'primary2') totalComTarget += val;
      else extraTargetByKey[dest.key] = (extraTargetByKey[dest.key] ?? 0) + val;
    };

    for (const sec of sectors) {
      const r = computeSectorRollupSplitFromList(subRowsForRollup, sec);
      addTargetDest(resolveSlotDest(sec, 1), r.ind);
      addTargetDest(resolveSlotDest(sec, 2), r.com);
    }

    const extraGroupsSummary = extraGroupDefs.map((def) => {
      const serverEg = data?.summary.extraGroups?.find((eg) => eg.key === def.key);
      const soldQty = serverEg?.soldQty ?? 0;
      const targetQty = roundQty(extraTargetByKey[def.key] ?? serverEg?.targetQty ?? 0);
      return {
        key: def.key,
        label: def.label,
        slot: def.slot,
        sectors: def.sectors,
        itemCount: selectedGroupCounts.extraCounts[def.key] ?? serverEg?.itemCount ?? 0,
        soldQty,
        targetQty,
        achievementPct: safeAchievementPct(Math.round(soldQty), Math.round(targetQty)),
      };
    });

    const extraTargetTotal = extraGroupsSummary.reduce((acc, g) => acc + g.targetQty, 0);
    const extraSoldTotal = extraGroupsSummary.reduce((acc, g) => acc + g.soldQty, 0);
    const roundedIndTarget = roundQty(totalIndTarget);
    const roundedComTarget = roundQty(totalComTarget);
    const roundedTarget = roundQty(roundedIndTarget + roundedComTarget + extraTargetTotal);

    const indSoldTotal = data?.summary.totalIndustrialSoldQty ?? 0;
    const comSoldTotal = data?.summary.totalCommercialSoldQty ?? 0;
    const serverSoldTotal = data?.summary.totalStandardSoldQty ?? 0;
    const groupedSoldTotal = roundQty(indSoldTotal + comSoldTotal + extraSoldTotal);
    // Keep overall sold unified with the displayed group cards whenever they cover all items
    const soldTotal = Math.abs(groupedSoldTotal - serverSoldTotal) <= 0.05 ? groupedSoldTotal : serverSoldTotal;

    const dispIndSold = Math.round(indSoldTotal);
    const dispComSold = Math.round(comSoldTotal);
    const dispSold = Math.round(soldTotal);
    const dispIndTarget = Math.round(roundedIndTarget);
    const dispComTarget = Math.round(roundedComTarget);
    const dispTarget = Math.round(roundedTarget);

    return {
      totalIndustrialSoldQty: indSoldTotal,
      totalCommercialSoldQty: comSoldTotal,
      totalStandardSoldQty: soldTotal,
      totalIndustrialTargetQty: roundedIndTarget,
      totalCommercialTargetQty: roundedComTarget,
      totalTargetQty: roundedTarget,
      industrialAchievementPct: safeAchievementPct(dispIndSold, dispIndTarget),
      commercialAchievementPct: safeAchievementPct(dispComSold, dispComTarget),
      overallAchievementPct: safeAchievementPct(dispSold, dispTarget),
      extraGroups: extraGroupsSummary,
    };
  }, [
    liveParticipants,
    extraGroupDefs,
    resolveSlotDest,
    selectedGroupCounts.extraCounts,
    data?.groupDefinitions,
    data?.summary.totalIndustrialSoldQty,
    data?.summary.totalCommercialSoldQty,
    data?.summary.totalStandardSoldQty,
    data?.summary.extraGroups,
  ]);

  const filteredRows = useMemo(() => {
    const q = normalizeArabicName(searchText);
    const list = liveParticipants.filter((r) => {
      if (roleFilter !== 'ALL' && r.roleKind !== roleFilter) return false;
      if (!q) return true;
      return (
        normalizeArabicName(r.employeeName).includes(q) ||
        normalizeArabicName(r.roleLabel).includes(q) ||
        normalizeArabicName(r.sectorName).includes(q) ||
        normalizeArabicName(r.employeeCode).includes(q) ||
        r.assignedCategories.some((c) => normalizeArabicName(c).includes(q))
      );
    });

    if (sortKey === 'default') return list;

    const getSortValue = (row: typeof list[number]): number => {
      if (sortKey.startsWith('extraSold:')) {
        const ek = sortKey.slice('extraSold:'.length);
        return row.extraGroups?.find((eg) => eg.key === ek && eg.applicable)?.soldQty ?? -Infinity;
      }
      if (sortKey.startsWith('extraTarget:')) {
        const ek = sortKey.slice('extraTarget:'.length);
        return row.extraGroups?.find((eg) => eg.key === ek && eg.applicable)?.targetQty ?? -Infinity;
      }
      if (sortKey.startsWith('extraAch:')) {
        const ek = sortKey.slice('extraAch:'.length);
        return row.extraGroups?.find((eg) => eg.key === ek && eg.applicable)?.achievementPct ?? -Infinity;
      }
      switch (sortKey) {
        case 'industrialSoldQty':
          return row.industrialApplicable === false ? -Infinity : row.industrialSoldQty;
        case 'commercialSoldQty':
          return row.commercialApplicable === false ? -Infinity : row.commercialSoldQty;
        case 'industrialTargetQty':
          return row.industrialApplicable === false ? -Infinity : row.industrialTargetQty;
        case 'commercialTargetQty':
          return row.commercialApplicable === false ? -Infinity : row.commercialTargetQty;
        case 'industrialAchievementPct':
          return row.industrialApplicable === false ? -Infinity : (row.industrialAchievementPct ?? -Infinity);
        case 'commercialAchievementPct':
          return row.commercialApplicable === false ? -Infinity : (row.commercialAchievementPct ?? -Infinity);
        default:
          return 0;
      }
    };

    return [...list].sort((a, b) => {
      const av = getSortValue(a);
      const bv = getSortValue(b);
      return sortAsc ? av - bv : bv - av;
    });
  }, [liveParticipants, roleFilter, searchText, sortKey, sortAsc]);

  const toggleSort = (k: SortKey) => {
    if (sortKey === k) {
      setSortAsc(!sortAsc);
    } else {
      setSortKey(k);
      setSortAsc(false);
    }
  };

  const exportTotals = useMemo(() => {
    const buildExtraTotals = (
      soldMap: Record<string, number>,
      targetMap: Record<string, number>
    ) =>
      extraGroupDefs.map((def) => {
        const soldQty = roundQty(soldMap[def.key] ?? 0);
        const targetQty = roundQty(targetMap[def.key] ?? 0);
        return {
          key: def.key,
          label: def.label,
          slot: def.slot,
          sectors: def.sectors,
          itemCount: selectedGroupCounts.extraCounts[def.key] ?? 0,
          soldQty,
          targetQty,
          achievementPct: safeAchievementPct(Math.round(soldQty), Math.round(targetQty)),
        };
      });

    const distinctRoles = new Set(filteredRows.map((r) => r.roleKind));
    // Single Source of Truth: Supervisor rows are strictly for display/analysis and MUST NOT be summed as the sector total.
    if (
      !searchText.trim() &&
      (roleFilter === 'supervisor' ||
        roleFilter === 'department_manager' ||
        roleFilter === 'sector_manager' ||
        (distinctRoles.size === 1 && !distinctRoles.has('sales_rep')))
    ) {
      return {
        industrialSoldQty: baseSectorSummary.totalIndustrialSoldQty,
        commercialSoldQty: baseSectorSummary.totalCommercialSoldQty,
        totalStandardSoldQty: baseSectorSummary.totalStandardSoldQty,
        industrialTargetQty: baseSectorSummary.totalIndustrialTargetQty,
        commercialTargetQty: baseSectorSummary.totalCommercialTargetQty,
        totalTargetQty: baseSectorSummary.totalTargetQty,
        industrialAchievementPct: baseSectorSummary.industrialAchievementPct,
        commercialAchievementPct: baseSectorSummary.commercialAchievementPct,
        overallAchievementPct: baseSectorSummary.overallAchievementPct,
        extraGroups: baseSectorSummary.extraGroups,
        isDeduplicated: true,
      };
    }

    if (roleFilter !== 'ALL' || distinctRoles.size <= 1) {
      let industrialSoldQty = 0;
      let commercialSoldQty = 0;
      let totalStandardSoldQty = 0;
      let industrialTargetQty = 0;
      let commercialTargetQty = 0;
      let totalTargetQty = 0;
      const extraSoldMap: Record<string, number> = {};
      const extraTargetMap: Record<string, number> = {};

      for (const r of filteredRows) {
        if (r.industrialApplicable !== false) {
          industrialSoldQty += r.industrialSoldQty;
          industrialTargetQty += r.industrialTargetQty;
        }
        if (r.commercialApplicable !== false) {
          commercialSoldQty += r.commercialSoldQty;
          commercialTargetQty += r.commercialTargetQty;
        }
        totalStandardSoldQty += r.soldStandardQty;
        totalTargetQty += r.targetQty;
        for (const eg of r.extraGroups ?? []) {
          if (!eg.applicable) continue;
          extraSoldMap[eg.key] = (extraSoldMap[eg.key] ?? 0) + eg.soldQty;
          extraTargetMap[eg.key] = (extraTargetMap[eg.key] ?? 0) + eg.targetQty;
        }
      }
      industrialSoldQty = roundQty(industrialSoldQty);
      commercialSoldQty = roundQty(commercialSoldQty);
      totalStandardSoldQty = roundQty(totalStandardSoldQty);
      industrialTargetQty = roundQty(industrialTargetQty);
      commercialTargetQty = roundQty(commercialTargetQty);
      totalTargetQty = roundQty(totalTargetQty);
      return {
        industrialSoldQty,
        commercialSoldQty,
        totalStandardSoldQty,
        industrialTargetQty,
        commercialTargetQty,
        totalTargetQty,
        industrialAchievementPct: safeAchievementPct(Math.round(industrialSoldQty), Math.round(industrialTargetQty)),
        commercialAchievementPct: safeAchievementPct(Math.round(commercialSoldQty), Math.round(commercialTargetQty)),
        overallAchievementPct: safeAchievementPct(Math.round(totalStandardSoldQty), Math.round(totalTargetQty)),
        extraGroups: buildExtraTotals(extraSoldMap, extraTargetMap),
        isDeduplicated: false,
      };
    }

    if (!searchText.trim()) {
      return {
        industrialSoldQty: baseSectorSummary.totalIndustrialSoldQty,
        commercialSoldQty: baseSectorSummary.totalCommercialSoldQty,
        totalStandardSoldQty: baseSectorSummary.totalStandardSoldQty,
        industrialTargetQty: baseSectorSummary.totalIndustrialTargetQty,
        commercialTargetQty: baseSectorSummary.totalCommercialTargetQty,
        totalTargetQty: baseSectorSummary.totalTargetQty,
        industrialAchievementPct: baseSectorSummary.industrialAchievementPct,
        commercialAchievementPct: baseSectorSummary.commercialAchievementPct,
        overallAchievementPct: baseSectorSummary.overallAchievementPct,
        extraGroups: baseSectorSummary.extraGroups,
        isDeduplicated: true,
      };
    }

    const singleSectors = new Set(
      filteredRows.filter((r) => r.roleKind !== 'department_manager').map((r) => r.sectorName).filter(Boolean)
    );
    let industrialTargetQty = 0;
    let commercialTargetQty = 0;
    let totalTargetQty = 0;
    let industrialSoldQty = 0;
    let commercialSoldQty = 0;
    let totalStandardSoldQty = 0;
    const extraSoldMap: Record<string, number> = {};
    const extraTargetMap: Record<string, number> = {};

    if (singleSectors.size > 0) {
      const rollupInput = filteredRows.map((r) => {
        const slots = getRowRawSlotTargets(r, data?.groupDefinitions);
        return {
          roleKind: r.roleKind,
          sectorName: r.sectorName,
          industrialTargetQty: slots.slot1,
          commercialTargetQty: slots.slot2,
        };
      });
      const routeSearchTarget = (dest: ReturnType<typeof resolveSlotDest>, val: number) => {
        if (dest.kind === 'primary1') industrialTargetQty += val;
        else if (dest.kind === 'primary2') commercialTargetQty += val;
        else extraTargetMap[dest.key] = (extraTargetMap[dest.key] ?? 0) + val;
      };
      for (const sec of singleSectors) {
        const roll = computeSectorRollupSplitFromList(rollupInput, sec);
        totalTargetQty += roll.total;
        routeSearchTarget(resolveSlotDest(sec, 1), roll.ind);
        routeSearchTarget(resolveSlotDest(sec, 2), roll.com);

        const secRows = filteredRows.filter((r) => r.sectorName === sec && r.roleKind !== 'department_manager');
        const repRows = secRows.filter((r) => r.roleKind === 'sales_rep');
        const supRows = secRows.filter((r) => r.roleKind === 'supervisor');
        const secMgrRows = secRows.filter((r) => r.roleKind === 'sector_manager');
        const tierRows = repRows.length > 0 ? repRows : supRows.length > 0 ? supRows : secMgrRows;
        for (const tr of tierRows) {
          if (tr.industrialApplicable !== false) industrialSoldQty += tr.industrialSoldQty;
          if (tr.commercialApplicable !== false) commercialSoldQty += tr.commercialSoldQty;
          totalStandardSoldQty += tr.soldStandardQty;
          for (const eg of tr.extraGroups ?? []) {
            if (!eg.applicable) continue;
            extraSoldMap[eg.key] = (extraSoldMap[eg.key] ?? 0) + eg.soldQty;
          }
        }
      }
    } else {
      for (const r of filteredRows) {
        if (r.industrialApplicable !== false) {
          industrialTargetQty += r.industrialTargetQty;
          industrialSoldQty += r.industrialSoldQty;
        }
        if (r.commercialApplicable !== false) {
          commercialTargetQty += r.commercialTargetQty;
          commercialSoldQty += r.commercialSoldQty;
        }
        totalTargetQty += r.targetQty;
        totalStandardSoldQty += r.soldStandardQty;
        for (const eg of r.extraGroups ?? []) {
          if (!eg.applicable) continue;
          extraSoldMap[eg.key] = (extraSoldMap[eg.key] ?? 0) + eg.soldQty;
          extraTargetMap[eg.key] = (extraTargetMap[eg.key] ?? 0) + eg.targetQty;
        }
      }
    }
    industrialSoldQty = roundQty(industrialSoldQty);
    commercialSoldQty = roundQty(commercialSoldQty);
    totalStandardSoldQty = roundQty(totalStandardSoldQty);
    industrialTargetQty = roundQty(industrialTargetQty);
    commercialTargetQty = roundQty(commercialTargetQty);
    totalTargetQty = roundQty(totalTargetQty);
    return {
      industrialSoldQty,
      commercialSoldQty,
      totalStandardSoldQty,
      industrialTargetQty,
      commercialTargetQty,
      totalTargetQty,
      industrialAchievementPct: safeAchievementPct(Math.round(industrialSoldQty), Math.round(industrialTargetQty)),
      commercialAchievementPct: safeAchievementPct(Math.round(commercialSoldQty), Math.round(commercialTargetQty)),
      overallAchievementPct: safeAchievementPct(Math.round(totalStandardSoldQty), Math.round(totalTargetQty)),
      extraGroups: buildExtraTotals(extraSoldMap, extraTargetMap),
      isDeduplicated: true,
    };
  }, [filteredRows, roleFilter, searchText, baseSectorSummary, extraGroupDefs, resolveSlotDest, data?.groupDefinitions, selectedGroupCounts.extraCounts]);

  // Keep KPI summary cards 100% consistent with active filters (sector, date range, roleFilter, searchText)
  const liveSummary = useMemo(
    () => ({
      totalSelectedItems: visibleSelectedDrafts.length,
      totalIndustrialSoldQty: exportTotals.industrialSoldQty,
      totalCommercialSoldQty: exportTotals.commercialSoldQty,
      totalStandardSoldQty: exportTotals.totalStandardSoldQty,
      totalIndustrialTargetQty: exportTotals.industrialTargetQty,
      totalCommercialTargetQty: exportTotals.commercialTargetQty,
      totalTargetQty: exportTotals.totalTargetQty,
      industrialAchievementPct: exportTotals.industrialAchievementPct,
      commercialAchievementPct: exportTotals.commercialAchievementPct,
      overallAchievementPct: exportTotals.overallAchievementPct,
      extraGroups: exportTotals.extraGroups,
    }),
    [visibleSelectedDrafts.length, exportTotals]
  );

  const getExportMeta = () => {
    const roleFilterLabels: Record<RoleFilter, string> = {
      ALL: 'جميع الأدوار الوظيفية',
      department_manager: 'مدير إدارة',
      sector_manager: 'مدير قطاع',
      supervisor: 'مشرف قطاع',
      sales_rep: 'مندوب مبيعات',
    };

    const meta = buildActiveFilterMeta({
      source: 'ZSALES',
      sector: selectedSector,
      startDate,
      endDate,
      extra: [
        ...(competition ? [{ label: 'المسابقة', value: competition.name, fileTag: competition.name }] : []),
        roleFilter !== 'ALL'
          ? { label: 'الدور الوظيفي', value: roleFilterLabels[roleFilter], fileTag: roleFilterLabels[roleFilter] }
          : { label: 'الدور الوظيفي', value: 'جميع الأدوار الوظيفية' },
        ...(searchText.trim() ? [{ label: 'بحث', value: searchText.trim(), fileTag: searchText.trim() }] : []),
      ],
    });

    const colGroup1Sales = prefixMetricLabel('مبيعات ', displayGroup1Label);
    const colGroup2Sales = prefixMetricLabel('مبيعات ', displayGroup2Label);
    const colGroup1Target = prefixMetricLabel('هدف ', displayGroup1Label);
    const colGroup2Target = prefixMetricLabel('هدف ', displayGroup2Label);
    const colGroup1Ach = prefixMetricLabel('نسبة تحقيق ', displayGroup1Label);
    const colGroup2Ach = prefixMetricLabel('نسبة تحقيق ', displayGroup2Label);

    const extraSalesCols: ExportColumn[] = extraGroupDefs.map((def, idx) => ({
      header: prefixMetricLabel('مبيعات ', def.label),
      key: `extraSold_${idx}`,
      type: 'integer',
      minWidth: 18,
    }));
    const extraTargetCols: ExportColumn[] = extraGroupDefs.map((def, idx) => ({
      header: prefixMetricLabel('هدف ', def.label),
      key: `extraTarget_${idx}`,
      type: 'integer',
      minWidth: 16,
    }));
    const extraAchCols: ExportColumn[] = extraGroupDefs.map((def, idx) => ({
      header: prefixMetricLabel('نسبة تحقيق ', def.label),
      key: `extraAch_${idx}`,
      type: 'percent',
      minWidth: 16,
    }));

    const columns: ExportColumn[] = [
      { header: 'الاسم', key: 'employeeName', type: 'string', minWidth: 22 },
      { header: 'المسمى الوظيفي / الدور', key: 'roleLabel', type: 'string', minWidth: 16 },
      { header: 'القطاع', key: 'sectorName', type: 'string', minWidth: 18 },
      { header: 'الكود', key: 'employeeCode', type: 'string', minWidth: 12 },
      { header: colGroup1Sales, key: 'industrialSoldQty', type: 'integer', minWidth: 18 },
      { header: colGroup2Sales, key: 'commercialSoldQty', type: 'integer', minWidth: 18 },
      ...extraSalesCols,
      { header: colGroup1Target, key: 'industrialTargetQty', type: 'integer', minWidth: 16 },
      { header: colGroup2Target, key: 'commercialTargetQty', type: 'integer', minWidth: 16 },
      ...extraTargetCols,
      { header: colGroup1Ach, key: 'industrialAchievementPct', type: 'percent', minWidth: 16 },
      { header: colGroup2Ach, key: 'commercialAchievementPct', type: 'percent', minWidth: 16 },
      ...extraAchCols,
      { header: 'الأصناف المحققة (وفق القطاع)', key: 'achievedItemsSummary', type: 'string', minWidth: 34 },
    ];

    const exportRows: ExportRowData[] = filteredRows.map((r) => {
      const rowObj: ExportRowData = {
        employeeName:
          r.assignedCategories.length > 0
            ? `${r.employeeName} (${r.assignedCategories.join('، ')})`
            : r.employeeName,
        roleLabel: r.roleLabel,
        sectorName: r.sectorName,
        employeeCode: r.employeeCode || '—',
        industrialSoldQty: r.industrialApplicable === false ? null : roundWholeQty(r.industrialSoldQty),
        commercialSoldQty: r.commercialApplicable === false ? null : roundWholeQty(r.commercialSoldQty),
        industrialTargetQty: r.industrialApplicable === false ? null : roundWholeQty(r.industrialTargetQty),
        commercialTargetQty: r.commercialApplicable === false ? null : roundWholeQty(r.commercialTargetQty),
        industrialAchievementPct: r.industrialApplicable === false ? null : r.industrialAchievementPct,
        commercialAchievementPct: r.commercialApplicable === false ? null : r.commercialAchievementPct,
        achievedItemsSummary:
          r.achievedItems && r.achievedItems.length > 0
            ? r.achievedItems
                .map(
                  (it) =>
                    `${it.itemName}${r.managedSectors.length > 1 ? ` [${it.sectorName}]` : ''}: ${formatQty(it.standardQty)}`
                )
                .join(' | ')
            : '—',
      };
      extraGroupDefs.forEach((def, idx) => {
        const m = r.extraGroups?.find((eg) => eg.key === def.key);
        rowObj[`extraSold_${idx}`] = m?.applicable ? roundWholeQty(m.soldQty) : null;
        rowObj[`extraTarget_${idx}`] = m?.applicable ? roundWholeQty(m.targetQty) : null;
        rowObj[`extraAch_${idx}`] = m?.applicable ? m.achievementPct : null;
      });
      return rowObj;
    });

    const totalRow: ExportRowData | null =
      filteredRows.length > 0
        ? (() => {
            const tr: ExportRowData = {
              employeeName: exportTotals.isDeduplicated
                ? `الإجمالي غير المكرر (${formatNum(filteredRows.length)} مشارك)`
                : `الإجمالي (${formatNum(filteredRows.length)} مشارك)`,
              roleLabel: '',
              sectorName: '',
              employeeCode: '',
              industrialSoldQty: roundWholeQty(exportTotals.industrialSoldQty),
              commercialSoldQty: roundWholeQty(exportTotals.commercialSoldQty),
              industrialTargetQty: roundWholeQty(exportTotals.industrialTargetQty),
              commercialTargetQty: roundWholeQty(exportTotals.commercialTargetQty),
              industrialAchievementPct: exportTotals.industrialAchievementPct,
              commercialAchievementPct: exportTotals.commercialAchievementPct,
              achievedItemsSummary: '',
            };
            extraGroupDefs.forEach((def, idx) => {
              const m = exportTotals.extraGroups.find((eg) => eg.key === def.key);
              tr[`extraSold_${idx}`] = roundWholeQty(m?.soldQty ?? 0);
              tr[`extraTarget_${idx}`] = roundWholeQty(m?.targetQty ?? 0);
              tr[`extraAch_${idx}`] = m?.achievementPct ?? null;
            });
            return tr;
          })()
        : null;

    const itemRows = visibleSelectedDrafts.map((it) => {
      const cat = catalogByCode.get(it.itemCode);
      const factorNum = Number(it.factorStr);
      const secLabels = resolveLabelsForSector(it.sector);
      return {
        sector: it.sector || 'عام (كل القطاعات)',
        itemCode: it.itemCode,
        itemName: it.itemName,
        classA: formatAssignedGroupLabel(it.itemGroup, cat?.classAType, secLabels.g1, secLabels.g2, cat?.categoryName),
        category: getSectorItemCategoryLabel(cat, it.sector || selectedSector) || '—',
        factor: Number.isFinite(factorNum) ? factorNum : 1,
      };
    });

    return {
      meta,
      columns,
      exportRows,
      totalRow,
      itemRows,
      colGroup1Sales,
      colGroup2Sales,
      colGroup1Target,
      colGroup2Target,
      colGroup1Ach,
      colGroup2Ach,
    };
  };

  const handleExportExcel = () => {
    if (!competition) return;
    const {
      meta,
      columns,
      exportRows,
      totalRow,
      itemRows,
      colGroup1Sales,
      colGroup2Sales,
      colGroup1Target,
      colGroup2Target,
      colGroup1Ach,
      colGroup2Ach,
    } = getExportMeta();

    const parsedSec = parseSectorFilter(selectedSector);
    const singleSec = parsedSec.mode === 'MULTI' && parsedSec.sectors.length === 1 ? parsedSec.sectors[0] : '';
    const itemCategoryHeader =
      singleSec === 'التوب ريتيل'
        ? 'تصنيف التوب ريتيل'
        : singleSec === 'الجيش'
          ? 'تصنيف الجيش'
          : 'الفئة / التصنيف';

    const itemColumns: ExportColumn[] = [
      { header: 'القطاع', key: 'sector', type: 'string', minWidth: 18 },
      { header: 'كود الصنف', key: 'itemCode', type: 'string', minWidth: 16 },
      { header: 'اسم الصنف', key: 'itemName', type: 'string', minWidth: 32 },
      { header: 'المجموعة المختارة', key: 'classA', type: 'string', minWidth: 22 },
      { header: itemCategoryHeader, key: 'category', type: 'string', minWidth: 20 },
      { header: 'معامل الشدة المعيارية', key: 'factor', type: 'qty', minWidth: 20 },
    ];

    const itemsSummaryText =
      visibleSelectedDrafts.length > 0
        ? visibleSelectedDrafts
            .map((i) => `${i.sector ? `[${i.sector}] ` : ''}${i.itemName} (×${i.factorStr || '1'})`)
            .join('، ')
        : 'لا توجد أصناف مختارة';

    const extraSummaryPairs = liveSummary.extraGroups.flatMap((eg) => [
      { label: prefixMetricLabel('مبيعات ', eg.label), value: roundWholeQty(eg.soldQty), type: 'integer' as const },
      { label: prefixMetricLabel('هدف ', eg.label), value: roundWholeQty(eg.targetQty), type: 'integer' as const },
      { label: prefixMetricLabel('نسبة تحقيق ', eg.label), value: eg.achievementPct, type: 'percent' as const },
    ]);

    exportToExcel({
      filename: buildExportFilename('مسابقات', meta.fileTags, 'xlsx'),
      sheets: [
        {
          name: 'أداء المسابقة',
          title: `مسابقة: ${competition.name}`,
          subtitle: `${meta.summary.join(' | ')} — الأصناف: ${itemsSummaryText}`,
          summaryPairs: [
            { label: 'اسم المسابقة', value: competition.name, type: 'string' },
            { label: 'الأصناف المختارة بالمسابقة', value: liveSummary.totalSelectedItems, type: 'integer' },
            { label: colGroup1Sales, value: roundWholeQty(liveSummary.totalIndustrialSoldQty), type: 'integer' },
            { label: colGroup1Target, value: roundWholeQty(liveSummary.totalIndustrialTargetQty), type: 'integer' },
            { label: colGroup1Ach, value: liveSummary.industrialAchievementPct, type: 'percent' },
            { label: colGroup2Sales, value: roundWholeQty(liveSummary.totalCommercialSoldQty), type: 'integer' },
            { label: colGroup2Target, value: roundWholeQty(liveSummary.totalCommercialTargetQty), type: 'integer' },
            { label: colGroup2Ach, value: liveSummary.commercialAchievementPct, type: 'percent' },
            ...extraSummaryPairs,
          ],
          columns,
          rows: exportRows,
          totalRow,
        },
        {
          name: 'الأصناف والشدة المعيارية',
          title: `الأصناف المختارة ومعاملات الشدة المعيارية حسب القطاع — ${competition.name}`,
          subtitle: `عدد السجلات: ${formatNum(itemRows.length)}`,
          columns: itemColumns,
          rows: itemRows,
        },
      ],
    });
  };

  const handleExportPdf = async () => {
    if (!competition) return;
    const { meta, columns, exportRows, totalRow } = getExportMeta();
    const pdfColumns = columns.filter((c) => c.key !== 'achievedItemsSummary');
    const itemStrings =
      visibleSelectedDrafts.length > 0
        ? visibleSelectedDrafts.map((it) => {
            const cat = catalogByCode.get(it.itemCode);
            const secLabels = resolveLabelsForSector(it.sector);
            const assignedGroupLabel = formatAssignedGroupLabel(
              it.itemGroup,
              cat?.classAType,
              secLabels.g1,
              secLabels.g2,
              cat?.categoryName
            );
            const secPrefix = it.sector ? `[${it.sector}] ` : '[عام] ';
            return `${secPrefix}${it.itemName} (${it.itemCode} · ${assignedGroupLabel}) × معامل ${it.factorStr || '1'}`;
          })
        : ['لم يتم اختيار أصناف بعد'];

    const itemCountBreakdownParts = [
      `${displayGroup1Label}: ${formatNum(selectedGroupCounts.group1)}`,
      `${displayGroup2Label}: ${formatNum(selectedGroupCounts.group2)}`,
      ...extraGroupDefs.map((d) => `${d.label}: ${formatNum(selectedGroupCounts.extraCounts[d.key] ?? 0)}`),
    ];
    const groupTitleNames = [
      displayGroup1Label,
      displayGroup2Label,
      ...extraGroupDefs.map((d) => d.label),
    ].join(' / ');

    await exportToPdf({
      filename: buildExportFilename('مسابقات', meta.fileTags, 'pdf'),
      tabTitle: `مسابقات — ${competition.name}`,
      filtersSummary: meta.summary,
      orientation: 'landscape',
      kpis: [
        {
          label: 'الأصناف المختارة بالمسابقة',
          value: formatNum(liveSummary.totalSelectedItems),
          sublabel: itemCountBreakdownParts.join(' · '),
        },
        {
          label: `${displayGroup1Label} (مبيعات / هدف)`,
          value: formatQty(liveSummary.totalIndustrialSoldQty),
          sublabel: `الهدف: ${formatQty(liveSummary.totalIndustrialTargetQty)} · التحقيق: ${formatAchievement(liveSummary.industrialAchievementPct)}`,
          tone:
            liveSummary.industrialAchievementPct !== null && liveSummary.industrialAchievementPct >= 100
              ? 'positive'
              : 'accent',
        },
        {
          label: `${displayGroup2Label} (مبيعات / هدف)`,
          value: formatQty(liveSummary.totalCommercialSoldQty),
          sublabel: `الهدف: ${formatQty(liveSummary.totalCommercialTargetQty)} · التحقيق: ${formatAchievement(liveSummary.commercialAchievementPct)}`,
          tone:
            liveSummary.commercialAchievementPct !== null && liveSummary.commercialAchievementPct >= 100
              ? 'positive'
              : 'accent',
        },
        ...liveSummary.extraGroups.map((eg) => ({
          label: `${eg.label} (مبيعات / هدف)`,
          value: formatQty(eg.soldQty),
          sublabel: `الهدف: ${formatQty(eg.targetQty)} · التحقيق: ${formatAchievement(eg.achievementPct)}`,
          tone: (eg.achievementPct !== null && eg.achievementPct >= 100 ? 'positive' : 'accent') as
            | 'positive'
            | 'accent',
        })),
        {
          label: 'نسبة التحقيق الإجمالية',
          value: formatAchievement(liveSummary.overallAchievementPct),
          sublabel: `${formatQty(liveSummary.totalStandardSoldQty)} ÷ ${formatQty(liveSummary.totalTargetQty)}`,
          tone:
            liveSummary.overallAchievementPct !== null && liveSummary.overallAchievementPct >= 100
              ? 'positive'
              : 'accent',
        },
      ],
      infoBlocks: [
        {
          title: `أصناف المسابقة ومعاملات الشدة المعيارية حسب القطاع (${formatNum(visibleSelectedDrafts.length)} صنف)`,
          items: itemStrings,
        },
      ],
      tables: [
        {
          title: `جدول أداء المسابقة بالكميات (${groupTitleNames})`,
          columns: pdfColumns,
          rows: exportRows,
          totalRow,
        },
      ],
    });
  };

  if (loading && !data) {
    return <div className="h-64 bg-white border border-slate-200 rounded-xl animate-pulse" />;
  }

  return (
    <div className="space-y-5">
      {/* Zsales quantity source notice */}
      {requestedSource === 'VF05N' && (
        <div className="bg-slate-50 border border-slate-200 rounded-xl px-4 py-3 text-xs text-slate-700 flex items-center gap-2.5">
          <Info className="w-4 h-4 text-teal-700 shrink-0" />
          <span>
            تُحتسب كميات المسابقات (<span className="font-semibold font-num">QTY</span>) حصريًا من شيت{' '}
            <span className="font-semibold">Zsales_Price (2)</span> وتُضرب تلقائيًا في معامل الشدة المعيارية المحدد لكل صنف،
            مع تقسيمها وفق <span className="font-semibold">توزيع المجموعات ومسمياتها المحددة لكل قطاع</span>.
          </span>
        </div>
      )}

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`px-4 py-3 rounded-xl border text-xs font-medium flex items-center justify-between gap-3 ${
            feedback.type === 'success'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-rose-50 border-rose-200 text-rose-900'
          }`}
        >
          <span>{feedback.text}</span>
          <button
            onClick={() => setFeedback(null)}
            className="p-1 hover:opacity-75 cursor-pointer"
            aria-label="إغلاق التنبيه"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Competition Management Bar */}
      <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-3">
            <div className="flex items-center gap-2">
              <Trophy className="w-4 h-4 text-teal-700 shrink-0" />
              <span className="text-sm font-bold text-slate-900">المسابقة النشطة:</span>
            </div>

            {competitions.length > 0 ? (
              <select
                aria-label="اختيار المسابقة"
                value={competition?.id ?? ''}
                onChange={(e) => {
                  const id = Number(e.target.value);
                  onSelectCompetition(Number.isFinite(id) && id > 0 ? id : null);
                }}
                className="px-3 py-2 text-xs font-semibold border border-slate-300 rounded-lg bg-white text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 min-w-[220px]"
              >
                {competitions.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.name} ({c.items.length} صنف)
                  </option>
                ))}
              </select>
            ) : (
              <span className="text-xs text-slate-500">لا توجد مسابقات منشأة بعد</span>
            )}

            {isAdmin && competition && !renamingComp && (
              <button
                onClick={() => {
                  setRenameDraft(competition.name);
                  setRenamingComp(true);
                }}
                className="px-2.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                تعديل الاسم
              </button>
            )}

            {isAdmin && competition && renamingComp && (
              <div className="flex items-center gap-2">
                <input
                  type="text"
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  className="px-3 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600 w-52"
                />
                <button
                  onClick={handleSaveRename}
                  disabled={busyAction}
                  className="px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-lg cursor-pointer disabled:opacity-50"
                >
                  حفظ
                </button>
                <button
                  onClick={() => setRenamingComp(false)}
                  className="px-2.5 py-1.5 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
                >
                  إلغاء
                </button>
              </div>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {competition && (
              <button
                onClick={() => setShowItemsPanel((v) => !v)}
                className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-semibold border border-slate-300 rounded-lg bg-white text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                <span>
                  {isAdmin
                    ? `إدارة أصناف القطاعات (${formatNum(visibleSelectedDrafts.length)})`
                    : `عرض أصناف القطاعات (${formatNum(visibleSelectedDrafts.length)})`}
                </span>
                {showItemsPanel ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
              </button>
            )}

            {isAdmin && !creatingNew && (
              <button
                onClick={() => {
                  setCreatingNew(true);
                  setFeedback(null);
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-lg transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>إنشاء مسابقة جديدة</span>
              </button>
            )}

            {isAdmin && competition && confirmDeleteId !== competition.id && (
              <button
                onClick={() => setConfirmDeleteId(competition.id)}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-rose-700 border border-rose-200 rounded-lg hover:bg-rose-50 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>حذف</span>
              </button>
            )}

            {isAdmin && competition && confirmDeleteId === competition.id && (
              <div className="flex items-center gap-2 bg-rose-50 border border-rose-200 px-3 py-1.5 rounded-lg text-xs">
                <span className="text-rose-900 font-semibold">تأكيد الحذف؟</span>
                <button
                  onClick={() => handleDeleteCompetition(competition.id)}
                  disabled={busyAction}
                  className="px-2.5 py-1 bg-rose-700 text-white rounded font-semibold hover:bg-rose-800 cursor-pointer"
                >
                  نعم، احذف
                </button>
                <button
                  onClick={() => setConfirmDeleteId(null)}
                  className="px-2 py-1 text-slate-700 hover:text-slate-900 cursor-pointer"
                >
                  تراجع
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Inline Create Competition Form */}
        {isAdmin && creatingNew && (
          <form onSubmit={handleCreateCompetition} className="pt-3 border-t border-slate-200 flex flex-wrap items-center gap-3">
            <input
              type="text"
              value={newCompName}
              onChange={(e) => setNewCompName(e.target.value)}
              placeholder="اسم المسابقة (مثال: مسابقة الشدة المعيارية - البسكويت والويفر)"
              className="flex-1 min-w-[260px] px-3.5 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600"
              autoFocus
            />
            <button
              type="submit"
              disabled={busyAction}
              className="px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-lg cursor-pointer disabled:opacity-50"
            >
              إنشاء واختيار الأصناف
            </button>
            <button
              type="button"
              onClick={() => {
                setCreatingNew(false);
                setNewCompName('');
              }}
              className="px-3 py-2 text-xs font-semibold text-slate-600 hover:text-slate-900 cursor-pointer"
            >
              إلغاء
            </button>
          </form>
        )}
      </div>

      {/* Empty state when no competition exists */}
      {!competition ? (
        <div className="bg-white border border-slate-200 rounded-xl p-10 text-center space-y-3">
          <Trophy className="w-8 h-8 text-slate-400 mx-auto" />
          <div className="text-sm font-bold text-slate-900">لم يتم إنشاء أي مسابقة بعد</div>
          <p className="text-xs text-slate-500 max-w-md mx-auto">
            أنشئ مسابقة جديدة وحدد مجموعة الأصناف ومعامل الشدة المعيارية ومسميات المجموعات ثم وزّع الأهداف مباشرة على فريق المبيعات.
          </p>
          {isAdmin && !creatingNew && (
            <button
              onClick={() => setCreatingNew(true)}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-lg cursor-pointer"
            >
              <Plus className="w-4 h-4" />
              <span>إنشاء أول مسابقة</span>
            </button>
          )}
        </div>
      ) : (
        <>
          {/* Dynamic Summary Strip (4 cards normally, 5+ cards when Group 3 exists) */}
          <div
            className={`grid grid-cols-1 sm:grid-cols-2 ${
              liveSummary.extraGroups.length === 0
                ? 'lg:grid-cols-4'
                : liveSummary.extraGroups.length === 1
                  ? 'lg:grid-cols-5'
                  : 'lg:grid-cols-3 xl:grid-cols-6'
            } gap-4`}
          >
            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <div className="text-xs font-medium text-slate-500">الأصناف المختارة بالمسابقة</div>
              <div className="text-2xl font-bold text-slate-900 font-num tabular-nums mt-1.5" dir="ltr">
                {formatNum(liveSummary.totalSelectedItems)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 leading-relaxed">
                <span>
                  {displayGroup1Label}: <span className="font-num font-semibold text-slate-700">{formatNum(selectedGroupCounts.group1)}</span>
                </span>
                {' · '}
                <span>
                  {displayGroup2Label}: <span className="font-num font-semibold text-slate-700">{formatNum(selectedGroupCounts.group2)}</span>
                </span>
                {extraGroupDefs.map((def) => (
                  <React.Fragment key={def.key}>
                    {' · '}
                    <span>
                      {def.label}: <span className="font-num font-semibold text-slate-700">{formatNum(selectedGroupCounts.extraCounts[def.key] ?? 0)}</span>
                    </span>
                  </React.Fragment>
                ))}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <div className="text-xs font-medium text-slate-500 truncate" title={prefixMetricLabel('مبيعات ', displayGroup1Label)}>
                {prefixMetricLabel('مبيعات ', displayGroup1Label)}
              </div>
              <div className="text-2xl font-bold text-slate-900 font-num tabular-nums mt-1.5" dir="ltr">
                {formatQty(liveSummary.totalIndustrialSoldQty)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                الهدف: <span className="font-num font-semibold text-slate-700">{formatQty(liveSummary.totalIndustrialTargetQty)}</span>
                {' · '}
                التحقيق:{' '}
                <span className="font-num font-semibold text-teal-700">
                  {formatAchievement(liveSummary.industrialAchievementPct)}
                </span>
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <div className="text-xs font-medium text-slate-500 truncate" title={prefixMetricLabel('مبيعات ', displayGroup2Label)}>
                {prefixMetricLabel('مبيعات ', displayGroup2Label)}
              </div>
              <div className="text-2xl font-bold text-slate-900 font-num tabular-nums mt-1.5" dir="ltr">
                {formatQty(liveSummary.totalCommercialSoldQty)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                الهدف: <span className="font-num font-semibold text-slate-700">{formatQty(liveSummary.totalCommercialTargetQty)}</span>
                {' · '}
                التحقيق:{' '}
                <span className="font-num font-semibold text-teal-700">
                  {formatAchievement(liveSummary.commercialAchievementPct)}
                </span>
              </div>
            </div>

            {liveSummary.extraGroups.map((eg) => (
              <div key={eg.key} className="bg-white border border-slate-200 rounded-xl p-4">
                <div className="text-xs font-medium text-slate-500 truncate" title={prefixMetricLabel('مبيعات ', eg.label)}>
                  {prefixMetricLabel('مبيعات ', eg.label)}
                </div>
                <div className="text-2xl font-bold text-slate-900 font-num tabular-nums mt-1.5" dir="ltr">
                  {formatQty(eg.soldQty)}
                </div>
                <div className="text-[11px] text-slate-500 mt-1">
                  الهدف: <span className="font-num font-semibold text-slate-700">{formatQty(eg.targetQty)}</span>
                  {' · '}
                  التحقيق:{' '}
                  <span className="font-num font-semibold text-teal-700">
                    {formatAchievement(eg.achievementPct)}
                  </span>
                </div>
              </div>
            ))}

            <div className="bg-white border border-slate-200 rounded-xl p-4">
              <div className="text-xs font-medium text-slate-500">نسبة التحقيق الإجمالية</div>
              <div
                className={`text-2xl font-bold font-num tabular-nums mt-1.5 ${
                  liveSummary.overallAchievementPct === null
                    ? 'text-slate-400'
                    : liveSummary.overallAchievementPct >= 100
                      ? 'text-emerald-700'
                      : 'text-teal-700'
                }`}
                dir="ltr"
              >
                {formatAchievement(liveSummary.overallAchievementPct)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                المبيعات <span className="font-num font-semibold">{formatQty(liveSummary.totalStandardSoldQty)}</span>
                {' ÷ '}
                الهدف <span className="font-num font-semibold">{formatQty(liveSummary.totalTargetQty)}</span>
              </div>
            </div>
          </div>

          {/* Item Multi-Select + Standard Strength Factors Panel (Per Sector) */}
          {showItemsPanel && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-4">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">
                    أصناف المسابقة ومعامل الشدة المعيارية — قطاع: <span className="text-teal-700">{activeConfigSector}</span>
                  </h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    اختر الأصناف ووزّعها يدوياً بين المجموعتين حسب خطة كل قطاع دون التقيد بالتصنيف الأصلي للصنف، وحدد معامل الشدة المعيارية لكل صنف.
                  </p>
                </div>
                {isAdmin && (
                  <button
                    onClick={handleSaveItems}
                    disabled={busyAction}
                    className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors cursor-pointer disabled:opacity-50 ${
                      dirtySectors.length > 0 || labelsDirty
                        ? 'bg-teal-700 hover:bg-teal-800 text-white'
                        : 'bg-slate-800 hover:bg-slate-900 text-white'
                    }`}
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>
                      {dirtySectors.length > 0 || labelsDirty
                        ? `حفظ أصناف ومسميات قطاع «${activeConfigSector}» *`
                        : `حفظ أصناف قطاع «${activeConfigSector}»`}
                    </span>
                  </button>
                )}
              </div>

              {/* Sector Tabs + Copy From Another Sector */}
              <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2" role="tablist" aria-label="اختيار قطاع المسابقة">
                  {availableSectors.map((sec) => {
                    const isActive = sec === activeConfigSector;
                    const count = countsBySector.get(sec) ?? 0;
                    const isDirty = dirtySectors.includes(sec);
                    return (
                      <button
                        key={sec}
                        type="button"
                        role="tab"
                        aria-selected={isActive}
                        onClick={() => setActiveConfigSector(sec)}
                        className={`inline-flex items-center gap-2 px-3 py-1.5 text-xs font-semibold rounded-lg border transition-colors cursor-pointer ${
                          isActive
                            ? 'bg-teal-700 text-white border-teal-700'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        <span>{sec}</span>
                        <span
                          className={`px-1.5 py-0.5 text-[11px] font-num tabular-nums rounded ${
                            isActive
                              ? 'bg-teal-800 text-teal-50'
                              : count > 0
                                ? 'bg-teal-50 text-teal-800'
                                : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {formatNum(count)}
                          {isDirty ? '*' : ''}
                        </span>
                      </button>
                    );
                  })}
                </div>

                {isAdmin && copySourceOptions.length > 0 && (
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-[11px] font-semibold text-slate-600">نسخ الأصناف من:</span>
                    <select
                      aria-label="نسخ الأصناف من قطاع آخر"
                      value={copySourceSector}
                      onChange={(e) => setCopySourceSector(e.target.value)}
                      className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600"
                    >
                      {copySourceOptions.map((opt) => (
                        <option key={opt.sector} value={opt.sector}>
                          {opt.label}
                        </option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={handleCopyItemsFromSector}
                      disabled={busyAction || !copySourceSector}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 hover:bg-teal-100 border border-teal-200 rounded-lg cursor-pointer disabled:opacity-50"
                    >
                      <Copy className="w-3.5 h-3.5" />
                      <span>نسخ إلى {activeConfigSector}</span>
                    </button>
                  </div>
                )}
              </div>

              {/* Custom Group Labels Editor */}
              {isAdmin && (
                <div className="px-5 py-3.5 bg-white border-b border-slate-200 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <div className="text-xs font-bold text-slate-800">
                        تسمية مجموعات المسابقة{' '}
                        <span className="font-normal text-slate-500">
                          (تنعكس مباشرة على توزيع الأصناف، الكروت، الجدول والتصدير)
                        </span>
                      </div>
                    </div>

                    <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={activeSectorHasCustomLabels}
                        onChange={(e) => {
                          setFeedback(null);
                          setLabelsDirty(true);
                          if (e.target.checked) {
                            setSectorGroupLabelsDraft((prev) => ({
                              ...prev,
                              [activeConfigSector]: {
                                group1Label: baseCompGroup1Label,
                                group2Label: baseCompGroup2Label,
                              },
                            }));
                          } else {
                            setSectorGroupLabelsDraft((prev) => {
                              const next = { ...prev };
                              delete next[activeConfigSector];
                              return next;
                            });
                          }
                        }}
                        className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                      />
                      <span>تخصيص مسميات مستقلة لقطاع «{activeConfigSector}»</span>
                    </label>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
                    <div className="md:col-span-5">
                      <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                        اسم المجموعة الأولى (بديل: أصناف الصناعى)
                        {activeSectorHasCustomLabels && (
                          <span className="text-teal-700 mr-1">· لقطاع {activeConfigSector}</span>
                        )}
                      </label>
                      <input
                        type="text"
                        maxLength={120}
                        value={
                          activeSectorHasCustomLabels
                            ? (sectorGroupLabelsDraft[activeConfigSector]?.group1Label ?? '')
                            : compGroup1Draft
                        }
                        onChange={(e) => {
                          const val = e.target.value;
                          setFeedback(null);
                          setLabelsDirty(true);
                          if (activeSectorHasCustomLabels) {
                            setSectorGroupLabelsDraft((prev) => ({
                              ...prev,
                              [activeConfigSector]: {
                                group1Label: val,
                                group2Label: prev[activeConfigSector]?.group2Label ?? baseCompGroup2Label,
                              },
                            }));
                          } else {
                            setCompGroup1Draft(val);
                          }
                        }}
                        placeholder={`مثال: كرواسون طعوم انواع (الافتراضي: ${DEFAULT_GROUP1_LABEL})`}
                        className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600"
                      />
                    </div>

                    <div className="md:col-span-5">
                      <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                        اسم المجموعة الثانية (بديل: الأصناف التجارى)
                        {activeSectorHasCustomLabels && (
                          <span className="text-teal-700 mr-1">· لقطاع {activeConfigSector}</span>
                        )}
                      </label>
                      <input
                        type="text"
                        maxLength={120}
                        value={
                          activeSectorHasCustomLabels
                            ? (sectorGroupLabelsDraft[activeConfigSector]?.group2Label ?? '')
                            : compGroup2Draft
                        }
                        onChange={(e) => {
                          const val = e.target.value;
                          setFeedback(null);
                          setLabelsDirty(true);
                          if (activeSectorHasCustomLabels) {
                            setSectorGroupLabelsDraft((prev) => ({
                              ...prev,
                              [activeConfigSector]: {
                                group1Label: prev[activeConfigSector]?.group1Label ?? baseCompGroup1Label,
                                group2Label: val,
                              },
                            }));
                          } else {
                            setCompGroup2Draft(val);
                          }
                        }}
                        placeholder={`مثال: مجموعة أصناف ثانية (الافتراضي: ${DEFAULT_GROUP2_LABEL})`}
                        className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600"
                      />
                    </div>

                    <div className="md:col-span-2 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={handleSaveGroupLabelsOnly}
                        disabled={busyAction || !labelsDirty}
                        className={`w-full inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors cursor-pointer disabled:opacity-50 ${
                          labelsDirty
                            ? 'bg-teal-700 hover:bg-teal-800 text-white'
                            : 'bg-slate-100 text-slate-500 border border-slate-200'
                        }`}
                      >
                        <Save className="w-3.5 h-3.5" />
                        <span>حفظ المسميات</span>
                      </button>
                    </div>
                  </div>

                  {Object.keys(sectorGroupLabelsDraft).length > 0 && (
                    <div className="pt-1 flex flex-wrap items-center gap-x-4 gap-y-1.5 text-[11px] text-slate-600">
                      <span className="font-semibold text-slate-700">مسميات مخصصة حالياً:</span>
                      {Object.entries(sectorGroupLabelsDraft).map(([sec, pair]) => {
                        const secG1 = resolveGroupLabelText(pair?.group1Label, baseCompGroup1Label);
                        const secG2 = resolveGroupLabelText(pair?.group2Label, baseCompGroup2Label);
                        return (
                          <span key={sec} className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => setActiveConfigSector(sec)}
                              className="font-semibold text-teal-800 hover:underline cursor-pointer"
                            >
                              {sec}:
                            </button>
                            <span className="text-slate-600">
                              {secG1} / {secG2}
                            </span>
                            <button
                              type="button"
                              onClick={() => {
                                setFeedback(null);
                                setLabelsDirty(true);
                                setSectorGroupLabelsDraft((prev) => {
                                  const next = { ...prev };
                                  delete next[sec];
                                  return next;
                                });
                              }}
                              title={`إرجاع قطاع ${sec} إلى المسمى العام`}
                              className="text-rose-700 hover:underline cursor-pointer"
                            >
                              (توحيد مع العام)
                            </button>
                          </span>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}

              {/* Legacy untagged items notice (from older versions before per-sector split) */}
              {legacyUntaggedDrafts.length > 0 && (
                <div className="px-5 py-3 bg-amber-50 border-b border-amber-200 flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
                  <div className="flex items-center gap-2">
                    <Info className="w-4 h-4 text-amber-700 shrink-0" />
                    <span>
                      توجد{' '}
                      <span className="font-num font-bold">{formatNum(legacyUntaggedDrafts.length)}</span> أصناف عامة قديمة غير مصنفة لقطاع معين؛ تُطبق تلقائياً على القطاعات التي لم تُحدَّد لها أصناف مستقلة بعد.
                    </span>
                  </div>
                  {isAdmin && (
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          setSelectedItemDrafts((prev) => [
                            ...prev.filter((it) => it.sector !== activeConfigSector),
                            ...legacyUntaggedDrafts.map((it) => ({
                              sector: activeConfigSector,
                              itemCode: it.itemCode,
                              itemName: it.itemName,
                              factorStr: it.factorStr,
                              itemGroup: it.itemGroup,
                            })),
                          ]);
                          markActiveSectorDirty();
                          setFeedback({
                            type: 'success',
                            text: `تم استيراد ${formatNum(legacyUntaggedDrafts.length)} صنف إلى قطاع «${activeConfigSector}». اضغط حفظ لاعتمادها.`,
                          });
                        }}
                        className="px-2.5 py-1 bg-white border border-amber-300 rounded font-semibold text-amber-900 hover:bg-amber-100 cursor-pointer"
                      >
                        نسخ لقطاع «{activeConfigSector}»
                      </button>
                      <button
                        type="button"
                        onClick={handleClearLegacyUntaggedItems}
                        disabled={busyAction}
                        className="px-2.5 py-1 bg-amber-700 text-white rounded font-semibold hover:bg-amber-800 cursor-pointer disabled:opacity-50"
                      >
                        إلغاء الأصناف العامة القديمة
                      </button>
                    </div>
                  )}
                </div>
              )}

              <div className="grid grid-cols-1 lg:grid-cols-12 divide-y lg:divide-y-0 lg:divide-x lg:divide-x-reverse divide-slate-200">
                {/* Multi-select Item Picker */}
                {isAdmin && (
                  <div className="lg:col-span-5 p-4 space-y-3">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-bold text-slate-800">
                        قائمة تعريف الأصناف ({formatNum(catalogItems.length)})
                      </span>
                      <div className="flex items-center gap-2 text-[11px]">
                        <button
                          type="button"
                          onClick={selectAllFilteredCatalog}
                          className="text-teal-700 hover:underline font-semibold cursor-pointer"
                        >
                          تحديد الظاهر
                        </button>
                        <span className="text-slate-300">|</span>
                        <button
                          type="button"
                          onClick={clearSelectedItems}
                          className="text-slate-600 hover:text-rose-700 hover:underline cursor-pointer"
                        >
                          مسح القطاع
                        </button>
                      </div>
                    </div>

                    <div className="relative">
                      <Search className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2" />
                      <input
                        type="text"
                        value={itemSearch}
                        onChange={(e) => setItemSearch(e.target.value)}
                        placeholder="بحث سريع باسم الصنف أو الكود أو التصنيف الأصلي..."
                        className="w-full pr-9 pl-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600"
                      />
                    </div>

                    <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-2">
                      <span className="text-[11px] font-semibold text-slate-600 whitespace-nowrap">
                        إضافة الأصناف الجديدة إلى:
                      </span>
                      <div className="inline-flex items-center rounded-lg bg-slate-200/70 p-0.5 gap-0.5 max-w-full">
                        <button
                          type="button"
                          onClick={() => setDefaultAddGroup(1)}
                          className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[140px] ${
                            defaultAddGroup === 1
                              ? 'bg-white text-teal-800 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                          title={activeSectorGroup1Label}
                        >
                          {activeSectorGroup1Label}
                        </button>
                        <button
                          type="button"
                          onClick={() => setDefaultAddGroup(2)}
                          className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[140px] ${
                            defaultAddGroup === 2
                              ? 'bg-white text-teal-800 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                          title={activeSectorGroup2Label}
                        >
                          {activeSectorGroup2Label}
                        </button>
                      </div>
                    </div>

                    <div className="max-h-80 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-100">
                      {filteredCatalog.length === 0 ? (
                        <div className="p-6 text-center text-xs text-slate-500">
                          لا توجد أصناف مطابقة للبحث في جدول تعريف الأصناف
                        </div>
                      ) : (
                        filteredCatalog.map((item) => {
                          const selectedDraft = selectedDraftByCode.get(item.itemCode);
                          const checked = Boolean(selectedDraft);
                          const originClassA = formatOriginClassALabel(item.classAType, item.categoryName);
                          const sectorCat = getSectorItemCategoryLabel(item, activeConfigSector);
                          const subParts = [
                            item.itemCode,
                            originClassA ? `التصنيف الأصلي: ${originClassA}` : '',
                            sectorCat,
                            item.unitName,
                          ]
                            .filter(Boolean)
                            .join(' · ');
                          return (
                            <div
                              key={item.itemCode}
                              className={`px-3 py-2.5 text-xs transition-colors ${
                                checked ? 'bg-teal-50/60' : 'hover:bg-slate-50'
                              }`}
                            >
                              <label className="flex items-start gap-3 cursor-pointer">
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  onChange={() => toggleCatalogItem(item)}
                                  className="mt-0.5 h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                                />
                                <div className="min-w-0 flex-1">
                                  <div className="font-semibold text-slate-900 truncate">{item.itemName}</div>
                                  <div className="text-[11px] text-slate-500 font-num mt-0.5 truncate">{subParts}</div>
                                </div>
                                {checked && <Check className="w-3.5 h-3.5 text-teal-700 shrink-0 mt-0.5" />}
                              </label>
                              {checked && selectedDraft && (
                                <div className="mt-2 pr-7 flex flex-wrap items-center justify-between gap-2">
                                  <span className="text-[11px] text-slate-500 whitespace-nowrap">المجموعة بالمسابقة:</span>
                                  <div className="inline-flex items-center rounded-lg bg-slate-200/70 p-0.5 gap-0.5">
                                    <button
                                      type="button"
                                      onClick={() => updateItemGroup(item.itemCode, 1)}
                                      className={`px-2 py-0.5 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[120px] ${
                                        selectedDraft.itemGroup === 1
                                          ? 'bg-white text-teal-800 shadow-sm'
                                          : 'text-slate-600 hover:text-slate-900'
                                      }`}
                                      title={activeSectorGroup1Label}
                                    >
                                      {activeSectorGroup1Label}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => updateItemGroup(item.itemCode, 2)}
                                      className={`px-2 py-0.5 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[120px] ${
                                        selectedDraft.itemGroup === 2
                                          ? 'bg-white text-teal-800 shadow-sm'
                                          : 'text-slate-600 hover:text-slate-900'
                                      }`}
                                      title={activeSectorGroup2Label}
                                    >
                                      {activeSectorGroup2Label}
                                    </button>
                                  </div>
                                </div>
                              )}
                            </div>
                          );
                        })
                      )}
                    </div>
                  </div>
                )}

                {/* Selected Items & Standard Strength Factor Inputs */}
                <div className={`${isAdmin ? 'lg:col-span-7' : 'lg:col-span-12'} p-4 space-y-3`}>
                  <div className="flex items-center justify-between flex-wrap gap-2">
                    <span className="text-xs font-bold text-slate-800">
                      أصناف قطاع «{activeConfigSector}» المختارة ({formatNum(activeSectorDrafts.length)})
                    </span>
                    <span className="text-[11px] text-slate-500">
                      اختر المجموعة ومعامل الشدة المعيارية لكل صنف بحرية (حتى 3 أرقام عشرية)
                    </span>
                  </div>

                  {activeSectorDrafts.length === 0 ? (
                    <div className="border border-dashed border-slate-300 rounded-lg p-8 text-center text-xs text-slate-500">
                      لا توجد أصناف محددة لقطاع «{activeConfigSector}» حالياً. اختر أصنافاً من القائمة أو انسخها من قطاع آخر.
                    </div>
                  ) : (
                    <div className="max-h-96 overflow-y-auto border border-slate-200 rounded-lg">
                      <table className="w-full text-xs text-right">
                        <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 font-semibold sticky top-0 z-10">
                          <tr>
                            <th className="py-2.5 px-3 whitespace-nowrap">كود الصنف</th>
                            <th className="py-2.5 px-3">اسم الصنف</th>
                            <th className="py-2.5 px-3 whitespace-nowrap">المجموعة المختارة</th>
                            <th className="py-2.5 px-3 whitespace-nowrap">معامل الشدة المعيارية</th>
                            {isAdmin && <th className="py-2.5 px-3 text-center whitespace-nowrap">إزالة</th>}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {activeSectorDrafts.map((item) => {
                            const cat = catalogByCode.get(item.itemCode);
                            const originClassA = formatOriginClassALabel(cat?.classAType, cat?.categoryName);
                            const sectorCat = getSectorItemCategoryLabel(cat, activeConfigSector);
                            const secondaryMeta = [
                              originClassA ? `التصنيف الأصلي: ${originClassA}` : '',
                              sectorCat,
                            ]
                              .filter(Boolean)
                              .join(' · ');
                            return (
                              <tr key={`${item.sector}::${item.itemCode}`} className="hover:bg-slate-50/70">
                                <td className="py-2 px-3 font-num text-slate-600 whitespace-nowrap" dir="ltr">
                                  {item.itemCode}
                                </td>
                                <td className="py-2 px-3 font-medium text-slate-900">
                                  <div>{item.itemName}</div>
                                  {secondaryMeta && (
                                    <div className="text-[11px] text-slate-500 font-normal mt-0.5">{secondaryMeta}</div>
                                  )}
                                </td>
                                <td className="py-2 px-3 whitespace-nowrap">
                                  {isAdmin ? (
                                    <div
                                      className="inline-flex items-center rounded-lg bg-slate-100 border border-slate-200 p-0.5 gap-0.5"
                                      role="group"
                                      aria-label={`اختيار مجموعة الصنف ${item.itemName}`}
                                    >
                                      <button
                                        type="button"
                                        onClick={() => updateItemGroup(item.itemCode, 1)}
                                        className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[130px] ${
                                          item.itemGroup === 1
                                            ? 'bg-teal-700 text-white shadow-sm'
                                            : 'text-slate-600 hover:text-slate-900'
                                        }`}
                                        title={activeSectorGroup1Label}
                                      >
                                        {activeSectorGroup1Label}
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => updateItemGroup(item.itemCode, 2)}
                                        className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-colors cursor-pointer truncate max-w-[130px] ${
                                          item.itemGroup === 2
                                            ? 'bg-teal-700 text-white shadow-sm'
                                            : 'text-slate-600 hover:text-slate-900'
                                        }`}
                                        title={activeSectorGroup2Label}
                                      >
                                        {activeSectorGroup2Label}
                                      </button>
                                    </div>
                                  ) : (
                                    <span className="font-semibold text-slate-700">
                                      {formatAssignedGroupLabel(
                                        item.itemGroup,
                                        cat?.classAType,
                                        activeSectorGroup1Label,
                                        activeSectorGroup2Label,
                                        cat?.categoryName
                                      )}
                                    </span>
                                  )}
                                </td>
                                <td className="py-2 px-3 whitespace-nowrap">
                                  {isAdmin ? (
                                    <input
                                      type="number"
                                      step="0.001"
                                      min="0"
                                      aria-label={`معامل الشدة المعيارية للصنف ${item.itemName}`}
                                      value={item.factorStr}
                                      onChange={(e) => updateFactorStr(item.itemCode, e.target.value)}
                                      className="w-28 px-2.5 py-1.5 text-xs font-num tabular-nums border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600 bg-white"
                                      dir="ltr"
                                    />
                                  ) : (
                                    <span className="font-num tabular-nums font-semibold text-slate-800" dir="ltr">
                                      {item.factorStr}
                                    </span>
                                  )}
                                </td>
                                {isAdmin && (
                                  <td className="py-2 px-3 text-center">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        markActiveSectorDirty();
                                        setSelectedItemDrafts((prev) =>
                                          prev.filter(
                                            (x) => !(x.sector === activeConfigSector && x.itemCode === item.itemCode)
                                          )
                                        );
                                      }}
                                      className="p-1 text-slate-400 hover:text-rose-700 cursor-pointer"
                                      aria-label={`إزالة ${item.itemName}`}
                                    >
                                      <X className="w-4 h-4" />
                                    </button>
                                  </td>
                                )}
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            </div>
          )}

          {/* Leaderboard Performance Table */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-4">
              <div>
                <h3 className="text-sm font-bold text-slate-900">جدول أداء المسابقة بالكميات</h3>
                <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1">
                  <span>
                    المشاركون الظاهرون:{' '}
                    <span className="font-num font-semibold text-slate-700">{formatNum(filteredRows.length)}</span>
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>
                    القطاع:{' '}
                    <span className="font-semibold text-slate-700">
                      {selectedSector === 'ALL' ? 'جميع القطاعات' : selectedSector}
                    </span>
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>المصدر: Zsales_Price (2)</span>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <select
                  aria-label="تصفية الدور الوظيفي"
                  value={roleFilter}
                  onChange={(e) => setRoleFilter(e.target.value as RoleFilter)}
                  className="px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-600"
                >
                  <option value="ALL">جميع الأدوار الوظيفية</option>
                  <option value="department_manager">مدير إدارة</option>
                  <option value="sector_manager">مدير قطاع</option>
                  <option value="supervisor">مشرف قطاع</option>
                  <option value="sales_rep">مندوب مبيعات</option>
                </select>

                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute right-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={searchText}
                    onChange={(e) => setSearchText(e.target.value)}
                    placeholder="بحث بالاسم أو القطاع..."
                    className="pr-9 pl-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600 w-56"
                  />
                </div>

                {canEditTargets && (
                  <button
                    onClick={handleSaveTargets}
                    disabled={busyAction}
                    className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-lg transition-colors cursor-pointer disabled:opacity-50 ${
                      targetsDirty
                        ? 'bg-teal-700 hover:bg-teal-800 text-white'
                        : 'bg-slate-800 hover:bg-slate-900 text-white'
                    }`}
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>{targetsDirty ? 'حفظ الأهداف الكمية *' : 'حفظ الأهداف الكمية'}</span>
                  </button>
                )}

                <ExportButtons
                  onExportExcel={handleExportExcel}
                  onExportPdf={handleExportPdf}
                  disabled={loading || !competition || filteredRows.length === 0}
                />
              </div>
            </div>

            {data?.attributionDiagnostics &&
              (data.attributionDiagnostics.sharedRecordCount > 0 ||
                data.attributionDiagnostics.unlinkedRecordCount > 0 ||
                data.attributionDiagnostics.centralSupplyUnclassifiedCount > 0 ||
                (data.attributionDiagnostics.directSupplyUnclassifiedCount ?? 0) > 0 ||
                (data.attributionDiagnostics.excludedRepCount ?? 0) > 0) && (
                <div className="mx-5 my-3 px-3.5 py-2.5 rounded-lg border border-amber-200 bg-amber-50/90 text-amber-900 text-xs flex flex-wrap items-center gap-x-4 gap-y-1">
                  <span className="font-semibold inline-flex items-center gap-1">
                    <Info className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                    تنبيه «غير مربوط / مشترك» (محسوب مرة واحدة في إجمالي القطاع بدون تكرار):
                  </span>
                  {data.attributionDiagnostics.sharedRecordCount > 0 && (
                    <span>
                      إدارات / فروع مشتركة:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.sharedBranchCodes.length)}
                      </span>{' '}
                      كيان /{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.sharedRecordCount)}
                      </span>{' '}
                      سجل ({formatQty(data.attributionDiagnostics.sharedStandardQty)})
                    </span>
                  )}
                  {data.attributionDiagnostics.unlinkedRecordCount > 0 && (
                    <span>
                      إدارات / فروع غير مربوطة بمشرف:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.unlinkedBranchCodes.length)}
                      </span>{' '}
                      كيان /{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.unlinkedRecordCount)}
                      </span>{' '}
                      سجل ({formatQty(data.attributionDiagnostics.unlinkedStandardQty)})
                    </span>
                  )}
                  {data.attributionDiagnostics.centralSupplyUnclassifiedCount > 0 && (
                    <span>
                      أصناف مركزي غير مصنّفة:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.centralSupplyUnclassifiedCount)}
                      </span>{' '}
                      سجل ({formatQty(data.attributionDiagnostics.centralSupplyUnclassifiedQty)})
                    </span>
                  )}
                  {(data.attributionDiagnostics.directSupplyUnclassifiedCount ?? 0) > 0 && (
                    <span>
                      أصناف مباشر غير مصنّفة:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.directSupplyUnclassifiedCount ?? 0)}
                      </span>{' '}
                      سجل ({formatQty(data.attributionDiagnostics.directSupplyUnclassifiedQty ?? 0)})
                    </span>
                  )}
                  {(data.attributionDiagnostics.inactiveRepCount ?? 0) > 0 && (
                    <span>
                      مناديب غير نشطين مستبعدون:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.inactiveRepCount ?? 0)}
                      </span>
                    </span>
                  )}
                  {(data.attributionDiagnostics.unknownRepStatusCount ?? 0) > 0 && (
                    <span>
                      مناديب بحالة فارغة/غير معروفة:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.unknownRepStatusCount ?? 0)}
                      </span>
                    </span>
                  )}
                  {(data.attributionDiagnostics.unlistedRepCount ?? 0) > 0 && (
                    <span>
                      مناديب غير مدرجين في جدول التعريف:{' '}
                      <span className="font-num font-semibold">
                        {formatNum(data.attributionDiagnostics.unlistedRepCount ?? 0)}
                      </span>
                    </span>
                  )}
                </div>
              )}

            <div className="w-full overflow-x-hidden">
              {(() => {
                const extraCount = extraGroupDefs.length;
                const namePct = Math.max(15, 20 - extraCount * 1.5);
                const rolePct = Math.max(9, 12 - extraCount);
                const remPct = 100 - namePct - rolePct;
                const groupCount = 2 + extraCount;
                const totalWeight = groupCount * (1 + 1.15 + 1.05);
                const soldColPct = (remPct * 1) / totalWeight;
                const targetColPct = (remPct * 1.15) / totalWeight;
                const achColPct = (remPct * 1.05) / totalWeight;
                const shortG1 = compactGroupLabel(displayGroup1Label);
                const shortG2 = compactGroupLabel(displayGroup2Label);
                return (
              <table className="w-full table-fixed text-xs text-right border-collapse">
                <colgroup>
                  <col style={{ width: `${namePct}%` }} />
                  <col style={{ width: `${rolePct}%` }} />
                  <col style={{ width: `${soldColPct}%` }} />
                  <col style={{ width: `${soldColPct}%` }} />
                  {extraGroupDefs.map((def) => (
                    <col key={`col-sold-${def.key}`} style={{ width: `${soldColPct}%` }} />
                  ))}
                  <col style={{ width: `${targetColPct}%` }} />
                  <col style={{ width: `${targetColPct}%` }} />
                  {extraGroupDefs.map((def) => (
                    <col key={`col-target-${def.key}`} style={{ width: `${targetColPct}%` }} />
                  ))}
                  <col style={{ width: `${achColPct}%` }} />
                  <col style={{ width: `${achColPct}%` }} />
                  {extraGroupDefs.map((def) => (
                    <col key={`col-ach-${def.key}`} style={{ width: `${achColPct}%` }} />
                  ))}
                </colgroup>
                <thead className="bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600">
                  <tr>
                    <th className="py-2 px-1.5 text-right leading-tight">الاسم</th>
                    <th className="py-2 px-1.5 text-right leading-tight">المسمى / الدور</th>
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('مبيعات ', displayGroup1Label)}>
                      <button
                        onClick={() => toggleSort('industrialSoldQty')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`مبيعات ${shortG1}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('مبيعات ', displayGroup2Label)}>
                      <button
                        onClick={() => toggleSort('commercialSoldQty')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`مبيعات ${shortG2}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    {extraGroupDefs.map((def) => {
                      const shortExtra = compactGroupLabel(def.label);
                      return (
                        <th key={`th-sold-${def.key}`} className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('مبيعات ', def.label)}>
                          <button
                            onClick={() => toggleSort(`extraSold:${def.key}`)}
                            className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                          >
                            <span className="line-clamp-2">{`مبيعات ${shortExtra}`}</span>
                            <ArrowUpDown className="w-3 h-3 shrink-0" />
                          </button>
                        </th>
                      );
                    })}
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('هدف ', displayGroup1Label)}>
                      <button
                        onClick={() => toggleSort('industrialTargetQty')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`هدف ${shortG1}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('هدف ', displayGroup2Label)}>
                      <button
                        onClick={() => toggleSort('commercialTargetQty')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`هدف ${shortG2}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    {extraGroupDefs.map((def) => {
                      const shortExtra = compactGroupLabel(def.label);
                      return (
                        <th key={`th-target-${def.key}`} className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('هدف ', def.label)}>
                          <button
                            onClick={() => toggleSort(`extraTarget:${def.key}`)}
                            className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                          >
                            <span className="line-clamp-2">{`هدف ${shortExtra}`}</span>
                            <ArrowUpDown className="w-3 h-3 shrink-0" />
                          </button>
                        </th>
                      );
                    })}
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('نسبة تحقيق ', displayGroup1Label)}>
                      <button
                        onClick={() => toggleSort('industrialAchievementPct')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`تحقيق ${shortG1}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    <th className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('نسبة تحقيق ', displayGroup2Label)}>
                      <button
                        onClick={() => toggleSort('commercialAchievementPct')}
                        className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                      >
                        <span className="line-clamp-2">{`تحقيق ${shortG2}`}</span>
                        <ArrowUpDown className="w-3 h-3 shrink-0" />
                      </button>
                    </th>
                    {extraGroupDefs.map((def) => {
                      const shortExtra = compactGroupLabel(def.label);
                      return (
                        <th key={`th-ach-${def.key}`} className="py-2 px-1.5 text-center leading-tight" title={prefixMetricLabel('نسبة تحقيق ', def.label)}>
                          <button
                            onClick={() => toggleSort(`extraAch:${def.key}`)}
                            className="inline-flex items-center justify-center gap-0.5 max-w-full cursor-pointer hover:text-slate-900 leading-tight"
                          >
                            <span className="line-clamp-2">{`تحقيق ${shortExtra}`}</span>
                            <ArrowUpDown className="w-3 h-3 shrink-0" />
                          </button>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredRows.length === 0 ? (
                    <tr>
                      <td colSpan={8 + extraGroupDefs.length * 3} className="py-10 text-center text-xs text-slate-500">
                        لا توجد نتائج مطابقة للفلاتر المحددة
                      </td>
                    </tr>
                  ) : (
                    filteredRows.map((r) => {
                      const draft = targetDrafts[r.participantKey];
                      const rawSlots = getRowRawSlotTargets(r, data?.groupDefinitions);
                      const achievedList = r.achievedItems ?? [];
                      const isExpanded = Boolean(expandedParticipants[r.participantKey]);
                      const indApplicable = r.industrialApplicable !== false;
                      const comApplicable = r.commercialApplicable !== false;
                      const g1RawSlot = group1SectorSlots[r.sectorName] ?? 1;
                      const g2RawSlot = group2SectorSlots[r.sectorName] ?? 2;
                      return (
                        <React.Fragment key={r.participantKey}>
                          <tr
                            className={
                              r.roleKind === 'department_manager'
                                ? 'bg-slate-50/70 hover:bg-slate-100/70'
                                : 'hover:bg-slate-50/70'
                            }
                          >
                            <td className="py-2 px-1.5 min-w-0">
                              <div className="font-semibold text-slate-900 leading-tight truncate" title={r.employeeName}>
                                {r.employeeName}
                              </div>
                              <div className="text-[10px] text-slate-500 mt-0.5 truncate" title={`${r.sectorName}${r.employeeCode ? ` · ${r.employeeCode}` : ''}`}>
                                {r.sectorName}
                                {r.employeeCode ? ` · ${r.employeeCode}` : ''}
                              </div>
                              {r.assignedCategories.length > 0 && (
                                <div className="text-[10px] text-teal-800 mt-0.5 line-clamp-2 leading-tight" title={`الفئات: ${r.assignedCategories.join('، ')}`}>
                                  الفئات: {r.assignedCategories.join('، ')}
                                </div>
                              )}
                              {achievedList.length > 0 && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setExpandedParticipants((prev) => ({
                                      ...prev,
                                      [r.participantKey]: !prev[r.participantKey],
                                    }))
                                  }
                                  className="mt-0.5 inline-flex items-center gap-0.5 text-[10px] font-semibold text-teal-700 hover:text-teal-900 cursor-pointer"
                                >
                                  <span>أصناف محققة ({formatNum(achievedList.length)})</span>
                                  {isExpanded ? (
                                    <ChevronUp className="w-3 h-3 shrink-0" />
                                  ) : (
                                    <ChevronDown className="w-3 h-3 shrink-0" />
                                  )}
                                </button>
                              )}
                            </td>

                            <td className="py-2 px-1.5 min-w-0">
                              <div className="text-[11px] font-semibold text-slate-800 leading-tight truncate" title={r.roleLabel}>
                                {r.roleLabel}
                              </div>
                              {r.isAutoTarget && (
                                <div className="text-[10px] text-teal-700 mt-0.5 leading-tight line-clamp-2">
                                  تجميع تلقائي
                                </div>
                              )}
                            </td>

                            <td
                              className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                !indApplicable
                                  ? 'text-slate-400'
                                  : r.industrialSoldQty === 0
                                    ? 'text-slate-500'
                                    : 'text-slate-900'
                              }`}
                              dir="ltr"
                            >
                              {indApplicable ? formatQty(r.industrialSoldQty) : '—'}
                            </td>

                            <td
                              className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                !comApplicable
                                  ? 'text-slate-400'
                                  : r.commercialSoldQty === 0
                                    ? 'text-slate-500'
                                    : 'text-slate-900'
                              }`}
                              dir="ltr"
                            >
                              {comApplicable ? formatQty(r.commercialSoldQty) : '—'}
                            </td>

                            {extraGroupDefs.map((def) => {
                              const m = r.extraGroups?.find((eg) => eg.key === def.key);
                              const isApp = Boolean(m?.applicable);
                              return (
                                <td
                                  key={`cell-sold-${r.participantKey}-${def.key}`}
                                  className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                    !isApp
                                      ? 'text-slate-400'
                                      : m!.soldQty === 0
                                        ? 'text-slate-500'
                                        : 'text-slate-900'
                                  }`}
                                  dir="ltr"
                                >
                                  {isApp ? formatQty(m!.soldQty) : '—'}
                                </td>
                              );
                            })}

                            <td className="py-2 px-1.5 text-center">
                              {!indApplicable ? (
                                <span className="font-num tabular-nums font-semibold text-slate-400 inline-block" dir="ltr">
                                  —
                                </span>
                              ) : r.isAutoTarget || !canEditTargets ? (
                                <span
                                  className="font-num tabular-nums font-semibold text-slate-900 inline-block"
                                  dir="ltr"
                                >
                                  {formatQty(r.industrialTargetQty)}
                                </span>
                              ) : (
                                <input
                                  type="number"
                                  step="0.001"
                                  min="0"
                                  aria-label={`${prefixMetricLabel('هدف ', displayGroup1Label)} لـ ${r.employeeName}`}
                                  value={
                                    g1RawSlot === 1
                                      ? (draft?.ind ?? String(rawSlots.slot1))
                                      : (draft?.com ?? String(rawSlots.slot2))
                                  }
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setFeedback(null);
                                    setTargetsDirty(true);
                                    setTargetDrafts((prev) => ({
                                      ...prev,
                                      [r.participantKey]:
                                        g1RawSlot === 1
                                          ? {
                                              ind: val,
                                              com: prev[r.participantKey]?.com ?? String(rawSlots.slot2),
                                            }
                                          : {
                                              ind: prev[r.participantKey]?.ind ?? String(rawSlots.slot1),
                                              com: val,
                                            },
                                    }));
                                  }}
                                  className="w-16 xl:w-20 max-w-full px-1.5 py-1 text-[11px] font-num tabular-nums border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600 bg-white text-center"
                                  dir="ltr"
                                />
                              )}
                            </td>

                            <td className="py-2 px-1.5 text-center">
                              {!comApplicable ? (
                                <span className="font-num tabular-nums font-semibold text-slate-400 inline-block" dir="ltr">
                                  —
                                </span>
                              ) : r.isAutoTarget || !canEditTargets ? (
                                <span
                                  className="font-num tabular-nums font-semibold text-slate-900 inline-block"
                                  dir="ltr"
                                >
                                  {formatQty(r.commercialTargetQty)}
                                </span>
                              ) : (
                                <input
                                  type="number"
                                  step="0.001"
                                  min="0"
                                  aria-label={`${prefixMetricLabel('هدف ', displayGroup2Label)} لـ ${r.employeeName}`}
                                  value={
                                    g2RawSlot === 1
                                      ? (draft?.ind ?? String(rawSlots.slot1))
                                      : (draft?.com ?? String(rawSlots.slot2))
                                  }
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setFeedback(null);
                                    setTargetsDirty(true);
                                    setTargetDrafts((prev) => ({
                                      ...prev,
                                      [r.participantKey]:
                                        g2RawSlot === 1
                                          ? {
                                              ind: val,
                                              com: prev[r.participantKey]?.com ?? String(rawSlots.slot2),
                                            }
                                          : {
                                              ind: prev[r.participantKey]?.ind ?? String(rawSlots.slot1),
                                              com: val,
                                            },
                                    }));
                                  }}
                                  className="w-16 xl:w-20 max-w-full px-1.5 py-1 text-[11px] font-num tabular-nums border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600 bg-white text-center"
                                  dir="ltr"
                                />
                              )}
                            </td>

                            {extraGroupDefs.map((def) => {
                              const m = r.extraGroups?.find((eg) => eg.key === def.key);
                              const isApp = Boolean(m?.applicable);
                              const egRawSlot = def.sectorSlots?.[r.sectorName] ?? def.slot;
                              return (
                                <td key={`cell-target-${r.participantKey}-${def.key}`} className="py-2 px-1.5 text-center">
                                  {!isApp ? (
                                    <span className="font-num tabular-nums font-semibold text-slate-400 inline-block" dir="ltr">
                                      —
                                    </span>
                                  ) : r.isAutoTarget || !canEditTargets ? (
                                    <span
                                      className="font-num tabular-nums font-semibold text-slate-900 inline-block"
                                      dir="ltr"
                                    >
                                      {formatQty(m!.targetQty)}
                                    </span>
                                  ) : (
                                    <input
                                      type="number"
                                      step="0.001"
                                      min="0"
                                      aria-label={`${prefixMetricLabel('هدف ', def.label)} لـ ${r.employeeName}`}
                                      value={
                                        egRawSlot === 1
                                          ? (draft?.ind ?? String(rawSlots.slot1))
                                          : (draft?.com ?? String(rawSlots.slot2))
                                      }
                                      onChange={(e) => {
                                        const val = e.target.value;
                                        setFeedback(null);
                                        setTargetsDirty(true);
                                        setTargetDrafts((prev) => ({
                                          ...prev,
                                          [r.participantKey]:
                                            egRawSlot === 1
                                              ? {
                                                  ind: val,
                                                  com: prev[r.participantKey]?.com ?? String(rawSlots.slot2),
                                                }
                                              : {
                                                  ind: prev[r.participantKey]?.ind ?? String(rawSlots.slot1),
                                                  com: val,
                                                },
                                        }));
                                      }}
                                      className="w-16 xl:w-20 max-w-full px-1.5 py-1 text-[11px] font-num tabular-nums border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600 bg-white text-center"
                                      dir="ltr"
                                    />
                                  )}
                                </td>
                              );
                            })}

                            <td
                              className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                !indApplicable || r.industrialAchievementPct === null
                                  ? 'text-slate-400'
                                  : r.industrialAchievementPct >= 100
                                    ? 'text-emerald-700'
                                    : 'text-teal-700'
                              }`}
                              dir="ltr"
                            >
                              {indApplicable ? formatAchievement(r.industrialAchievementPct) : '—'}
                            </td>

                            <td
                              className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                !comApplicable || r.commercialAchievementPct === null
                                  ? 'text-slate-400'
                                  : r.commercialAchievementPct >= 100
                                    ? 'text-emerald-700'
                                    : 'text-teal-700'
                              }`}
                              dir="ltr"
                            >
                              {comApplicable ? formatAchievement(r.commercialAchievementPct) : '—'}
                            </td>

                            {extraGroupDefs.map((def) => {
                              const m = r.extraGroups?.find((eg) => eg.key === def.key);
                              const isApp = Boolean(m?.applicable);
                              const pct = m?.achievementPct ?? null;
                              return (
                                <td
                                  key={`cell-ach-${r.participantKey}-${def.key}`}
                                  className={`py-2 px-1.5 text-center font-num tabular-nums font-semibold truncate ${
                                    !isApp || pct === null
                                      ? 'text-slate-400'
                                      : pct >= 100
                                        ? 'text-emerald-700'
                                        : 'text-teal-700'
                                  }`}
                                  dir="ltr"
                                >
                                  {isApp ? formatAchievement(pct) : '—'}
                                </td>
                              );
                            })}
                          </tr>
                          {isExpanded && achievedList.length > 0 && (
                            <tr className="bg-slate-50/90">
                              <td colSpan={8 + extraGroupDefs.length * 3} className="px-3 py-2">
                                <div className="border border-slate-200 rounded-lg bg-white overflow-hidden">
                                  <div className="px-3 py-1.5 bg-slate-100/80 border-b border-slate-200 text-[11px] font-bold text-slate-700 flex items-center justify-between">
                                    <span className="truncate">تفاصيل أصناف المسابقة المحققة — {r.employeeName} ({r.sectorName})</span>
                                    <span className="font-num shrink-0 mr-2">{formatNum(achievedList.length)} صنف</span>
                                  </div>
                                  <table className="w-full table-fixed text-[11px] text-right border-collapse">
                                    <thead className="bg-slate-50 text-[10px] text-slate-500 border-b border-slate-100">
                                      <tr>
                                        {r.managedSectors.length > 1 && <th className="py-1.5 px-1.5 w-[14%]">القطاع</th>}
                                        <th className="py-1.5 px-1.5 w-[14%]">كود الصنف</th>
                                        <th className="py-1.5 px-1.5">اسم الصنف</th>
                                        <th className="py-1.5 px-1.5 w-[16%]">المجموعة</th>
                                        <th className="py-1.5 px-1.5 w-[12%] text-center">الكمية الفعلية</th>
                                        <th className="py-1.5 px-1.5 w-[11%] text-center">معامل الشدة</th>
                                        <th className="py-1.5 px-1.5 w-[13%] text-center">المعيارية</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {achievedList.map((it) => {
                                        const itemSecLabels = resolveLabelsForSector(it.sectorName);
                                        return (
                                        <tr key={`${it.sectorName}::${it.itemCode}`}>
                                          {r.managedSectors.length > 1 && (
                                            <td className="py-1.5 px-1.5 text-slate-600 truncate" title={it.sectorName}>{it.sectorName}</td>
                                          )}
                                          <td className="py-1.5 px-1.5 font-num text-slate-500 truncate" dir="ltr">
                                            {it.itemCode}
                                          </td>
                                          <td className="py-1.5 px-1.5 font-medium text-slate-900 truncate" title={it.itemName}>{it.itemName}</td>
                                          <td className="py-1.5 px-1.5 text-slate-700 truncate">
                                            {formatAssignedGroupLabel(it.itemGroup, it.classAType, itemSecLabels.g1, itemSecLabels.g2)}
                                          </td>
                                          <td className="py-1.5 px-1.5 text-center font-num tabular-nums text-slate-700" dir="ltr">
                                            {formatQty(it.rawQty)}
                                          </td>
                                          <td className="py-1.5 px-1.5 text-center font-num tabular-nums text-slate-600" dir="ltr">
                                            ×{formatFactor(it.equivalentFactor)}
                                          </td>
                                            <td className="py-1.5 px-1.5 text-center font-num tabular-nums font-semibold text-teal-800" dir="ltr">
                                              {formatQty(it.standardQty)}
                                            </td>
                                          </tr>
                                        );
                                      })}
                                    </tbody>
                                  </table>
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })
                  )}
                </tbody>
                {filteredRows.length > 0 && (
                  <tfoot className="bg-sky-50 border-t-2 border-slate-300 font-bold text-slate-900 text-[11px]">
                    <tr>
                      <td colSpan={2} className="py-2 px-1.5 truncate" title={exportTotals.isDeduplicated
                          ? `الإجمالي غير المكرر (${formatNum(filteredRows.length)} مشارك)`
                          : `الإجمالي (${formatNum(filteredRows.length)} مشارك)`}>
                        {exportTotals.isDeduplicated
                          ? `الإجمالي غير المكرر (${formatNum(filteredRows.length)} مشارك)`
                          : `الإجمالي (${formatNum(filteredRows.length)} مشارك)`}
                      </td>
                      <td className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                        {formatQty(exportTotals.industrialSoldQty)}
                      </td>
                      <td className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                        {formatQty(exportTotals.commercialSoldQty)}
                      </td>
                      {extraGroupDefs.map((def) => {
                        const m = exportTotals.extraGroups.find((eg) => eg.key === def.key);
                        return (
                          <td key={`tfoot-sold-${def.key}`} className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                            {formatQty(m?.soldQty ?? 0)}
                          </td>
                        );
                      })}
                      <td className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                        {formatQty(exportTotals.industrialTargetQty)}
                      </td>
                      <td className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                        {formatQty(exportTotals.commercialTargetQty)}
                      </td>
                      {extraGroupDefs.map((def) => {
                        const m = exportTotals.extraGroups.find((eg) => eg.key === def.key);
                        return (
                          <td key={`tfoot-target-${def.key}`} className="py-2 px-1.5 text-center font-num tabular-nums truncate" dir="ltr">
                            {formatQty(m?.targetQty ?? 0)}
                          </td>
                        );
                      })}
                      <td className="py-2 px-1.5 text-center font-num tabular-nums text-teal-900 truncate" dir="ltr">
                        {formatAchievement(exportTotals.industrialAchievementPct)}
                      </td>
                      <td className="py-2 px-1.5 text-center font-num tabular-nums text-teal-900 truncate" dir="ltr">
                        {formatAchievement(exportTotals.commercialAchievementPct)}
                      </td>
                      {extraGroupDefs.map((def) => {
                        const m = exportTotals.extraGroups.find((eg) => eg.key === def.key);
                        return (
                          <td key={`tfoot-ach-${def.key}`} className="py-2 px-1.5 text-center font-num tabular-nums text-teal-900 truncate" dir="ltr">
                            {formatAchievement(m?.achievementPct ?? null)}
                          </td>
                        );
                      })}
                    </tr>
                  </tfoot>
                )}
              </table>
                );
              })()}
            </div>
          </div>
        </>
      )}
    </div>
  );
};
