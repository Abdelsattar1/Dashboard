import {
  getBranchesAnalytics,
  getCommissionsAnalytics,
  getDashboardSummary,
  getDepartmentsChainsBreakdown,
  getItemCategoriesAnalytics,
  getItemsAnalytics,
  getRepsAnalytics,
  getReturnsBonusAnalytics,
  getSalesTransactions,
  getSavedCommissionRules,
  getSavedRepTargetMode,
  getTimelineSeries,
  resolveTargetPeriodKeyForWrite,
  saveCommissionRules,
  saveItemCategoryTargets,
  saveRepManualTargets,
  saveRepTargetMode,
  type ItemCategoryTargetInput,
  type RepManualTargetInput,
} from '../../server/analytics-engine.ts';
import { getActiveBatch } from '../../server/analytics/core-utils.ts';
import {
  getDepartmentManagerRules,
  saveDepartmentManagerRules,
} from '../../src/utils/dept-manager-rules.ts';
import type { RepTargetMode, SalesSource } from '../../src/types/bi.ts';
import {
  HandlerHttpError,
  normalizeHandlerError,
  parseSalesSource,
  requireHandlerTargetEditor,
  requireHandlerUser,
  type HandlerContext,
} from './types.ts';

export interface AnalyticsFilterInput {
  source?: SalesSource | string | null;
  startDate?: string;
  endDate?: string;
  sector?: string | string[];
}

export interface RepsAnalyticsInput extends AnalyticsFilterInput {
  targetMode?: string | null;
}

export interface ItemsAnalyticsInput extends AnalyticsFilterInput {
  jobTitle?: string;
}

export interface TransactionsFilterInput extends AnalyticsFilterInput {
  search?: string;
  linkStatus?: string | null;
  page?: number;
  pageSize?: number;
  exportAll?: boolean;
}

function normalizeFilterDates(input: AnalyticsFilterInput) {
  return {
    source: parseSalesSource(input.source),
    startDate: input.startDate?.trim() || undefined,
    endDate: input.endDate?.trim() || undefined,
    sector: input.sector,
  };
}

export function handleGetDashboard(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  return getDashboardSummary(ctx.db, u, normalizeFilterDates(input));
}

export function handleGetSectorsAnalytics(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  const filter = normalizeFilterDates(input);
  const summary = getDashboardSummary(ctx.db, u, filter);
  const chains = getDepartmentsChainsBreakdown(ctx.db, u, filter);
  return { sectors: summary.sectors, aggregations: summary.aggregations, chains };
}

export function handleGetBranchesAnalytics(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  return getBranchesAnalytics(ctx.db, u, normalizeFilterDates(input));
}

export function handleGetRepsAnalytics(ctx: HandlerContext, input: RepsAnalyticsInput) {
  const u = requireHandlerUser(ctx.user);
  const filter = normalizeFilterDates(input);
  const rawMode = String(input.targetMode || '').trim();
  const targetMode: RepTargetMode =
    rawMode === 'manual' || rawMode === 'auto' ? rawMode : getSavedRepTargetMode(ctx.db);
  const reps = getRepsAnalytics(ctx.db, u, { ...filter, targetMode });
  const { diagnostics } = getBranchesAnalytics(ctx.db, u, filter);
  return { reps, targetMode, diagnostics };
}

export function handlePutRepTargetMode(
  ctx: HandlerContext,
  input: { targetMode?: string }
) {
  const u = requireHandlerTargetEditor(ctx.user);
  if (input.targetMode !== 'auto' && input.targetMode !== 'manual') {
    throw new HandlerHttpError(400, 'وضع الأهداف غير صالح (يجب أن يكون auto أو manual)');
  }
  try {
    const saved = saveRepTargetMode(ctx.db, input.targetMode, u);
    return { success: true as const, targetMode: saved };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحديث وضع أهداف المناديب');
  }
}

export function handlePutRepManualTargets(
  ctx: HandlerContext,
  input: {
    targets?: RepManualTargetInput[];
    startDate?: string;
    endDate?: string;
    periodKey?: string;
  }
) {
  const u = requireHandlerTargetEditor(ctx.user);
  if (!Array.isArray(input.targets)) {
    throw new HandlerHttpError(400, 'صيغة أهداف المناديب غير صالحة');
  }
  try {
    const savedCodes = saveRepManualTargets(ctx.db, input.targets, u, {
      startDate: input.startDate,
      endDate: input.endDate,
      periodKey: input.periodKey,
    });
    const activeBatch = getActiveBatch(ctx.db);
    const periodKey = resolveTargetPeriodKeyForWrite(ctx.db, activeBatch?.id ?? null, {
      startDate: input.startDate,
      endDate: input.endDate,
      periodKey: input.periodKey,
    });
    return { success: true as const, savedCodes, periodKey };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حفظ الأهداف اليدوية للمناديب');
  }
}

export function handleGetItemsAnalytics(ctx: HandlerContext, input: ItemsAnalyticsInput) {
  const u = requireHandlerUser(ctx.user);
  const filter = normalizeFilterDates(input);
  const jobTitle = input.jobTitle?.trim() || undefined;
  const categoryAnalysis = getItemCategoriesAnalytics(ctx.db, u, { ...filter, jobTitle });
  const items = getItemsAnalytics(ctx.db, u, filter);
  return { ...categoryAnalysis, items };
}

export function handlePutItemCategoryTargets(
  ctx: HandlerContext,
  input: {
    targets?: ItemCategoryTargetInput[];
    startDate?: string;
    endDate?: string;
    periodKey?: string;
  }
) {
  const u = requireHandlerTargetEditor(ctx.user);
  if (!Array.isArray(input.targets)) {
    throw new HandlerHttpError(400, 'صيغة أهداف الفئات غير صالحة');
  }
  try {
    saveItemCategoryTargets(ctx.db, input.targets, u, {
      startDate: input.startDate,
      endDate: input.endDate,
      periodKey: input.periodKey,
    });
    return { success: true as const };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حفظ أهداف الفئات');
  }
}

export function handleGetTimeline(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  const series = getTimelineSeries(ctx.db, u, normalizeFilterDates(input));
  return { series };
}

export function handleGetTransactions(ctx: HandlerContext, input: TransactionsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  const filter = normalizeFilterDates(input);
  const linkStatusRaw = String(input.linkStatus || 'all');
  const linkStatus = ['all', 'linked', 'unlinked_branch', 'unlinked_sector', 'returns'].includes(
    linkStatusRaw
  )
    ? (linkStatusRaw as 'all' | 'linked' | 'unlinked_branch' | 'unlinked_sector' | 'returns')
    : 'all';
  return getSalesTransactions(ctx.db, u, {
    ...filter,
    search: input.search || undefined,
    linkStatus,
    page: Number(input.page || 1),
    pageSize: Number(input.pageSize || 50),
    exportAll: Boolean(input.exportAll),
  });
}

export function handleGetReturnsBonus(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  return getReturnsBonusAnalytics(ctx.db, u, normalizeFilterDates(input));
}

export function handleGetCommissions(ctx: HandlerContext, input: AnalyticsFilterInput) {
  const u = requireHandlerUser(ctx.user);
  return getCommissionsAnalytics(ctx.db, u, normalizeFilterDates(input));
}

export function handleGetCommissionRules(ctx: HandlerContext) {
  requireHandlerUser(ctx.user);
  return { rules: getSavedCommissionRules(ctx.db) };
}

export function handlePutCommissionRules(
  ctx: HandlerContext,
  input: { rules?: unknown } | unknown
) {
  const u = requireHandlerTargetEditor(ctx.user);
  try {
    const payload =
      input && typeof input === 'object' && 'rules' in input
        ? (input as { rules?: unknown }).rules ?? input
        : input;
    const saved = saveCommissionRules(ctx.db, payload, u);
    return { success: true as const, rules: saved };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حفظ قواعد العمولات');
  }
}

export function handleGetDepartmentManagerRules(ctx: HandlerContext) {
  requireHandlerUser(ctx.user);
  return { rules: getDepartmentManagerRules(ctx.db) };
}

export function handlePutDepartmentManagerRules(
  ctx: HandlerContext,
  input: { rules?: unknown } | unknown
) {
  const u = requireHandlerTargetEditor(ctx.user);
  try {
    const payload =
      input && typeof input === 'object' && 'rules' in input
        ? (input as { rules?: unknown }).rules ?? input
        : input;
    const saved = saveDepartmentManagerRules(ctx.db, payload, u);
    return { success: true as const, rules: saved };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حفظ قواعد مديري الإدارات');
  }
}
