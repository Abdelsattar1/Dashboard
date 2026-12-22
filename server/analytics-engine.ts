// Thin facade over modular analytics engine components in server/analytics/*.
// Preserves full backward compatibility for all existing imports.
export {
  calculateAchievementPct,
  computeMeanAndMedian,
  type AnalyticsFilterParams,
} from './analytics/core-utils.ts';

export {
  buildScopeFilter,
  loadActiveSectorsFromDb,
  resolveAuthorizedSectors,
  resolveSectorTargetsForScope,
  resolveTargetPeriodKeyForDisplay,
  resolveTargetPeriodKeyForWrite,
} from './analytics/sectors-scope.ts';

export {
  getBranchesAnalytics,
  getDashboardSummary,
  getDepartmentsChainsBreakdown,
  getItemsAnalytics,
  getSalesTransactions,
  getTimelineSeries,
  type TransactionsQueryParams,
} from './analytics/sales-analytics.ts';

export {
  buildItemCategoryTargetKey,
  getItemCategoriesAnalytics,
  getRepsAnalytics,
  getSavedRepTargetMode,
  saveItemCategoryTargets,
  saveRepManualTargets,
  saveRepTargetMode,
  type ItemCategoryTargetInput,
  type RepManualTargetInput,
} from './analytics/targets-analytics.ts';

export { getReturnsBonusAnalytics } from './analytics/returns-bonus-analytics.ts';

export {
  getCommissionsAnalytics,
  getSavedCommissionRules,
  saveCommissionRules,
} from './analytics/commissions-analytics.ts';

export { normalizeArabicName } from '../src/utils/normalize.ts';
export {
  matchesSupervisorItemClass,
  resolveSupervisorAttributionRule,
  type SupervisorAttributionMode,
  type SupervisorAttributionRule,
  type SupervisorItemClassFilter,
} from '../src/utils/supervisor-rules.ts';
