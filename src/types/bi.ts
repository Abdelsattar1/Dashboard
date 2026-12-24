export type SalesSource = 'VF05N' | 'ZSALES';
export type UserRole = 'admin' | 'sector_manager' | 'standard_user';

export interface UserProfile {
  id: number;
  authUid?: string;
  username: string;
  fullName: string;
  email: string | null;
  role: UserRole;
  allowedSectors: string[];
  isActive: boolean;
  mustChangePassword?: boolean;
  createdAt: string;
}

export interface AuthStatusResponse {
  needsSetup: boolean;
  hasEnvPasscode: boolean;
  clientMode?: boolean;
  supabaseConfigured?: boolean;
  authProvider?: 'local' | 'supabase';
  supabaseSetupError?: string;
}

export interface SupabaseStatusResponse {
  configured: boolean;
  ok: boolean;
  userCount: number;
  message: string;
}

export interface ChangePasswordResponse {
  success: boolean;
  user?: UserProfile;
}

export interface LoginResponse {
  token: string;
  user: UserProfile;
}

export interface SectorMetricRow {
  sectorName: string;
  sales: number;
  netSales: number;
  tax: number;
  target: number;
  variance: number;
  achievementPct: number | null;
  recordCount: number;
  returnCount: number;
  returnValue: number;
  isOriginalSector: boolean;
}

export interface AggregationMetricRow {
  key: 'private_markets' | 'direct_and_army' | 'chains_sector';
  title: string;
  subtitle: string;
  includedSectors: string[];
  sales: number;
  netSales: number;
  tax: number;
  target: number;
  variance: number;
  achievementPct: number | null;
  isPartialForUser: boolean;
}

export interface SourceMismatchSectorRow {
  sectorName: string;
  vf05nCount: number;
  vf05nSales: number;
  zsalesCount: number;
  zsalesSales: number;
  diff: number;
  severity: 'matched' | 'rounding' | 'material';
}

export interface SourceMismatchBillingTypeRow {
  key: string;
  label: string;
  kind: 'sales' | 'return' | 'mixed';
  vf05nCount: number;
  vf05nSales: number;
  zsalesCount: number;
  zsalesSales: number;
  diff: number;
}

export interface SourceMismatchEntityRow {
  code: string;
  name: string;
  sectorName: string;
  subLabel?: string;
  vf05nCount: number;
  vf05nSales: number;
  zsalesCount: number;
  zsalesSales: number;
  diff: number;
}

export interface SourceMismatchDocSample {
  key: string;
  kind: 'vf05n_only' | 'zsales_only' | 'material_diff' | 'rounding_diff';
  sectorName: string;
  entityLabel: string;
  repName: string;
  billingType: string;
  vf05nCount: number;
  zsalesCount: number;
  vf05nSales: number;
  zsalesSales: number;
  diff: number;
}

export interface SourceMismatchBreakdown {
  totalDiff: number;
  classification: 'rounding' | 'material' | 'mixed';
  roundingThreshold: number;
  hasBillingTypeColumn: boolean;
  salesVsReturns: {
    positiveSales: {
      vf05nCount: number;
      vf05nSales: number;
      zsalesCount: number;
      zsalesSales: number;
      diff: number;
    };
    returns: {
      vf05nCount: number;
      vf05nSales: number;
      zsalesCount: number;
      zsalesSales: number;
      diff: number;
    };
  };
  bySector: SourceMismatchSectorRow[];
  byBillingType: SourceMismatchBillingTypeRow[];
  topAffectedReps: SourceMismatchEntityRow[];
  totalAffectedRepsCount: number;
  topAffectedEntities: SourceMismatchEntityRow[];
  totalAffectedEntitiesCount: number;
  entityScopeLabel: string;
  docReconciliation: {
    mode: 'document' | 'reference' | 'unavailable';
    modeLabel: string;
    totalMatchedExactCount: number;
    roundingDiffCount: number;
    roundingDiffTotal: number;
    materialDiffCount: number;
    materialDiffTotal: number;
    vf05nOnlyCount: number;
    vf05nOnlyTotal: number;
    zsalesOnlyCount: number;
    zsalesOnlyTotal: number;
    sampleItems: SourceMismatchDocSample[];
  };
}

export interface SourceComparisonSummary {
  vf05n: {
    count: number;
    salesTotal: number;
    netSalesTotal: number;
    taxTotal: number;
    returnCount: number;
  };
  zsales: {
    count: number;
    salesTotal: number;
    netSalesTotal: number;
    taxTotal: number;
    returnCount: number;
  };
  salesDifference: number;
  netSalesDifference: number;
  taxDifference: number;
  isMatched: boolean;
  mismatchBreakdown?: SourceMismatchBreakdown;
}

export interface ActiveBatchInfo {
  id: number;
  batchUuid: string;
  filename: string;
  importedByName: string;
  createdAt: string;
  vf05nCount: number;
  vf05nSalesTotal: number;
  vf05nNetSalesTotal: number;
  vf05nTaxTotal: number;
  zsalesCount: number;
  zsalesSalesTotal: number;
  zsalesNetSalesTotal: number;
  zsalesTaxTotal: number;
  unlinkedBranchCount: number;
  unlinkedSectorCount: number;
}

export interface DashboardSummaryResponse {
  hasData: boolean;
  activeBatch: ActiveBatchInfo | null;
  source: SalesSource;
  dateRange: {
    minDate: string | null;
    maxDate: string | null;
  };
  kpis: {
    privateMarketsSales: number;
    privateMarketsNetSales: number;
    privateMarketsTarget: number;
    privateMarketsTax: number;
    privateMarketsVariance: number;
    privateMarketsAchievementPct: number | null;
    directAndArmySales: number;
    directAndArmyNetSales: number;
    directAndArmyTarget: number;
    directAndArmyAchievementPct: number | null;
    chainsSectorSales: number;
    chainsSectorNetSales: number;
    chainsSectorTarget: number;
    chainsSectorAchievementPct: number | null;
    unlinkedSectorSales: number;
    unlinkedSectorNetSales: number;
    unlinkedSectorCount: number;
    unlinkedBranchSales: number;
    unlinkedBranchNetSales: number;
    unlinkedBranchCount: number;
    totalSourceRecords: number;
    totalSourceSales: number;
    totalSourceNetSales: number;
    totalSourceTax: number;
  };
  sectors: SectorMetricRow[];
  aggregations: AggregationMetricRow[];
  timeline: TimelinePoint[];
  sourceComparison: SourceComparisonSummary | null;
  salesStats?: {
    recordCount: number;
    monthCount?: number;
    grossMean: number | null;
    grossMedian: number | null;
    netMean: number | null;
    netMedian: number | null;
  };
}

export interface DepartmentChainRow {
  chainCode: string;
  chainName: string;
  departmentName: string;
  sectorName: string;
  supervisorName: string;
  commercialSales: number;
  industrialSales: number;
  sales: number;
  netSales: number;
  tax: number;
  recordCount: number;
  shareOfSectorPct: number;
  shareOfSupervisorPct: number;
}

export interface BranchRepBreakdown {
  repCode: string;
  repName: string;
  sales: number;
  netSales: number;
  tax: number;
  recordCount: number;
}

export interface BranchMetricRow {
  branchCode: string;
  branchName: string;
  sectorName: string;
  supervisorName: string;
  chainCode: string;
  chainName: string;
  assignedRepCode: string;
  assignedRepName: string;
  repBreakdowns: BranchRepBreakdown[];
  target: number;
  sales: number;
  netSales: number;
  tax: number;
  variance: number;
  achievementPct: number | null;
  recordCount: number;
  returnCount: number;
}

export interface UnlinkedRecordRow {
  id: number;
  docNumber: string;
  billingDate: string;
  payerCode: string;
  payerName: string;
  soldToCode: string;
  soldToName: string;
  resolvedSector: string | null;
  repCode?: string;
  repName?: string;
  salesValue: number;
  netSalesValue: number;
  taxValue: number;
  itemCode: string;
  itemName: string;
}

export type RepTargetMode = 'auto' | 'manual';

export interface RepMetricRow {
  repCode: string;
  repName: string;
  sectorName: string;
  supervisorName: string;
  sales: number;
  tax: number;
  target: number;
  autoTarget: number;
  manualTarget: number | null;
  isExternalSector?: boolean;
  achievementPct: number | null;
  recordCount: number;
  returnCount: number;
  branchCount: number;
}

export interface RepsAnalyticsResponse {
  reps: RepMetricRow[];
  targetMode: RepTargetMode;
  diagnostics: BranchRepDiagnostics;
}

export interface BranchRepDiagnostics {
  totalTargetedAssignedBranches: number;
  previousInflatedCountInBranchesView: number;
  differenceCount: number;
  consolidatedDuplicateNameCount: number;
  consolidatedDuplicateNames: Array<{
    branchName: string;
    sectorName: string;
    supervisorName: string;
    repCode: string;
    branchCodes: string[];
    combinedSales: number;
    combinedTarget: number;
  }>;
  repDiscrepancies: Array<{
    repCode: string;
    repName: string;
    expectedAssignedTargetedCount: number;
    previousBranchesViewCount: number;
    extraCount: number;
    extraCrossRepBranches: Array<{
      branchCode: string;
      branchName: string;
      target: number;
      assignedRepCode: string;
      assignedRepName: string;
      supervisorName: string;
    }>;
  }>;
}

export interface ItemMetricRow {
  itemCode: string;
  itemName: string;
  categoryName: string;
  brandName: string;
  quantity: number;
  sales: number;
  tax: number;
  recordCount: number;
  returnCount: number;
  returnValue: number;
}

export interface ItemCategoryAnalysisRow {
  targetKey: string;
  sectorName: string;
  jobTitle: string;
  employeeCode: string;
  employeeName: string;
  categoryName: string;
  sales: number;
  tax: number;
  target: number;
  achievementPct: number | null;
  isAutoTarget: boolean;
}

export interface ItemCategoriesAnalyticsResponse {
  rows: ItemCategoryAnalysisRow[];
  jobTitleOptions: string[];
  hasCategoryTargetsSheet: boolean;
  effectiveSource: SalesSource;
}

export interface TimelinePoint {
  date: string;
  sales: number;
  tax: number;
  grossSales: number;
  returnsValue: number;
  recordCount: number;
  cumulativeSales: number;
}

export interface SalesTransactionRow {
  id: number;
  sourceType: SalesSource;
  docNumber: string;
  billingDate: string;
  payerCode: string;
  payerName: string;
  soldToCode: string;
  soldToName: string;
  itemCode: string;
  itemName: string;
  repCode: string;
  repName: string;
  quantity: number;
  salesValue: number;
  netSalesValue: number;
  taxValue: number;
  resolvedSector: string | null;
  resolvedDepartment: string | null;
  resolvedChainName: string | null;
  resolvedBranchCode: string | null;
  resolvedBranchName: string | null;
  isReturn: boolean;
}

export interface ValidationIssue {
  severity: 'error' | 'warning';
  sheet: string;
  code: string;
  message: string;
  details?: string[];
}

export interface SheetCheckSummary {
  sheetName: string;
  found: boolean;
  rowCount: number;
  detectedColumns: string[];
  missingColumns: string[];
}

export interface ImportPeriodSummary {
  period: string;
  vf05nCount: number;
  vf05nSalesTotal: number;
  vf05nNetSalesTotal: number;
  zsalesCount: number;
  zsalesSalesTotal: number;
  zsalesNetSalesTotal: number;
  action: 'replace' | 'add';
}

export type DiagnosticLevelKey =
  | 'sector'
  | 'department'
  | 'supervision'
  | 'sales_rep'
  | 'branch'
  | 'items_categories';

export interface DiagnosticIssueExample {
  codeOrName: string;
  issueType: string;
  detail: string;
  recordCount: number;
  salesValue: number;
}

export interface ValidationDiagnosticLevel {
  key: DiagnosticLevelKey;
  title: string;
  subtitle: string;
  status: 'clean' | 'warning';
  hasIssues: boolean;
  checkedRecords: number;
  affectedRecords: number;
  affectedSalesValue: number;
  distinctIssueCount: number;
  summaryMessage: string;
  examples: DiagnosticIssueExample[];
  resolvedCount?: number;
  resolvedExamples?: DiagnosticIssueExample[];
}

export interface ComprehensiveAuditReport {
  checkedAt: string;
  totalSalesRecordsScanned: number;
  totalMasterEntitiesScanned: number;
  cleanLevelsCount: number;
  warningLevelsCount: number;
  totalAffectedRecords: number;
  hasAnyIssues: boolean;
  levels: ValidationDiagnosticLevel[];
}

export interface ImportValidationReport {
  validationToken: string;
  filename: string;
  valid: boolean;
  canCommit: boolean;
  errors: ValidationIssue[];
  warnings: ValidationIssue[];
  sheets: SheetCheckSummary[];
  comparison: SourceComparisonSummary;
  periodsDetected?: ImportPeriodSummary[];
  incrementalSummary?: {
    replacedPeriods: string[];
    addedPeriods: string[];
    retainedPeriods: string[];
  };
  linkStats: {
    vf05nTotalRows: number;
    vf05nSectorLinkedRows: number;
    vf05nSectorUnlinkedRows: number;
    vf05nBranchLinkedRows: number;
    vf05nBranchUnlinkedRows: number;
    unlinkedBranchCodes: Array<{ soldToCode: string; soldToName: string; rowCount: number; salesTotal: number }>;
    unlinkedSectorCodes: Array<{ payerCode: string; payerName: string; rowCount: number; salesTotal: number }>;
  };
  targetsSummary: {
    sectors: Array<{ sectorName: string; target: number }>;
    totalSectorTargets: number;
    directBranchesTargetTotal: number;
    directBranchCount: number;
  };
  usersFound: Array<{ username: string; fullName: string; role: UserRole; allowedSectors: string[] }>;
  comprehensiveAudit?: ComprehensiveAuditReport;
}

export interface ImportBatchHistoryItem {
  id: number;
  batchUuid: string;
  filename: string;
  importedByName: string;
  status: 'active' | 'archived';
  vf05nCount: number;
  vf05nSalesTotal: number;
  vf05nNetSalesTotal: number;
  vf05nTaxTotal: number;
  zsalesCount: number;
  zsalesSalesTotal: number;
  zsalesNetSalesTotal: number;
  zsalesTaxTotal: number;
  unlinkedBranchCount: number;
  unlinkedSectorCount: number;
  createdAt: string;
}

export type ClassAType = 'industrial' | 'commercial' | 'other';

export interface CompetitionCatalogItem {
  itemCode: string;
  itemName: string;
  categoryName: string;
  classAType: ClassAType;
  chainsCategory: string;
  armyCategory: string;
  topRetailCategory: string;
  unitName: string;
}

export interface CompetitionItemConfig {
  sector: string;
  itemCode: string;
  itemName: string;
  equivalentFactor: number;
  itemGroup?: 0 | 1 | 2;
  classificationA?: string;
  classAType?: ClassAType;
}

export interface CompetitionParticipantItemBreakdown {
  itemCode: string;
  itemName: string;
  sectorName: string;
  itemGroup?: 0 | 1 | 2;
  classAType: ClassAType;
  equivalentFactor: number;
  rawQty: number;
  standardQty: number;
}

export interface CompetitionGroupLabels {
  group1Label: string;
  group2Label: string;
}

export type CompetitionSectorGroupLabels = Record<string, CompetitionGroupLabels>;

export interface CompetitionSummary {
  id: number;
  name: string;
  isActive: boolean;
  group1Label: string;
  group2Label: string;
  sectorGroupLabels?: CompetitionSectorGroupLabels;
  items: CompetitionItemConfig[];
  targetCount: number;
  createdAt: string;
  updatedAt: string;
}

export interface CompetitionExtraGroupDefinition {
  key: string;
  label: string;
  slot: 1 | 2;
  sectors: string[];
  sectorSlots?: Record<string, 1 | 2>;
}

export interface CompetitionExtraGroupMetric {
  key: string;
  label: string;
  slot: 1 | 2;
  applicable: boolean;
  soldQty: number;
  targetQty: number;
  achievementPct: number | null;
}

export interface CompetitionExtraGroupSummary {
  key: string;
  label: string;
  slot: 1 | 2;
  sectors: string[];
  itemCount: number;
  soldQty: number;
  targetQty: number;
  achievementPct: number | null;
}

export interface CompetitionParticipantRow {
  participantKey: string;
  employeeCode: string;
  employeeName: string;
  roleLabel: string;
  roleKind: 'department_manager' | 'sector_manager' | 'supervisor' | 'sales_rep';
  sectorName: string;
  managedSectors: string[];
  assignedCategories: string[];
  isAutoTarget: boolean;
  targetQty: number;
  soldStandardQty: number;
  remainingQty: number;
  achievementPct: number | null;
  industrialSoldQty: number;
  commercialSoldQty: number;
  industrialTargetQty: number;
  commercialTargetQty: number;
  industrialAchievementPct: number | null;
  commercialAchievementPct: number | null;
  industrialApplicable?: boolean;
  commercialApplicable?: boolean;
  extraGroups?: CompetitionExtraGroupMetric[];
  achievedItems?: CompetitionParticipantItemBreakdown[];
}

export interface CompetitionSupervisorDiagnosticRow {
  sectorName: string;
  supervisorName: string;
  branchCount: number;
  mode: string;
  soldStandardQty: number;
}

export interface CompetitionDirectSupplyManagerDiagnosticRow {
  employeeName: string;
  roleKind: 'sector_manager' | 'supervisor';
  requiredClass: 'industrial' | 'commercial';
  rawMatchedRowCount: number;
  normalizedMatchedRowCount: number;
  soldStandardQty: number;
}

export interface CompetitionDirectSupplyReconciliation {
  sectorTotalQty: number;
  supervisorSumQty: number;
  supervisorDiffQty: number;
  supervisorsMatchSectorTotal: boolean;
  sectorManagerSumQty: number;
  sectorManagerDiffQty: number;
  sectorManagersMatchSectorTotal: boolean;
  sharedStandardQty: number;
  unlinkedStandardQty: number;
  unclassifiedStandardQty: number;
  supervisorNames: string[];
  sectorManagerNames: string[];
}

export interface CompetitionAttributionDiagnostics {
  rawTotalStandardQty: number;
  uniqueSectorTotalStandardQty: number;
  invariantOk: boolean;
  sharedBranchCodes: string[];
  unlinkedBranchCodes: string[];
  sharedRecordCount: number;
  unlinkedRecordCount: number;
  sharedStandardQty: number;
  unlinkedStandardQty: number;
  sharedIndustrialQty: number;
  sharedCommercialQty: number;
  unlinkedIndustrialQty: number;
  unlinkedCommercialQty: number;
  centralSupplyUnclassifiedQty: number;
  centralSupplyUnclassifiedCount: number;
  directSupplyUnclassifiedQty?: number;
  directSupplyUnclassifiedCount?: number;
  excludedRepCount?: number;
  inactiveRepCount?: number;
  unknownRepStatusCount?: number;
  unlistedRepCount?: number;
  directSupplyManagers?: CompetitionDirectSupplyManagerDiagnosticRow[];
  directSupplyReconciliation?: CompetitionDirectSupplyReconciliation;
  supervisors: CompetitionSupervisorDiagnosticRow[];
}

export interface CompetitionAnalyticsResponse {
  competition: CompetitionSummary | null;
  competitions: CompetitionSummary[];
  catalogItems: CompetitionCatalogItem[];
  participants: CompetitionParticipantRow[];
  availableSectors?: string[];
  attributionDiagnostics?: CompetitionAttributionDiagnostics;
  groupDefinitions?: {
    group1Label: string;
    group2Label: string;
    group1Sectors: string[];
    group2Sectors: string[];
    group1SectorSlots?: Record<string, 1 | 2>;
    group2SectorSlots?: Record<string, 1 | 2>;
    extraGroups: CompetitionExtraGroupDefinition[];
  };
  summary: {
    totalSelectedItems: number;
    totalTeamMembers: number;
    totalStandardSoldQty: number;
    totalTargetQty: number;
    overallAchievementPct: number | null;
    totalIndustrialSoldQty: number;
    totalCommercialSoldQty: number;
    totalIndustrialTargetQty: number;
    totalCommercialTargetQty: number;
    industrialAchievementPct: number | null;
    commercialAchievementPct: number | null;
    group1ItemCount?: number;
    group2ItemCount?: number;
    extraGroups?: CompetitionExtraGroupSummary[];
  };
}

export type AuditSeverity = 'critical' | 'high' | 'medium' | 'low';
export type AuditCategory = 'numeric_integrity' | 'data_consistency' | 'rbac_permissions' | 'runtime_error';
export type AuditFixType = 'auto_fixable' | 'code_fix_required' | 'info';

export type AutoFixActionType =
  | 'FIX_NON_FINITE_NUMBERS'
  | 'FIX_DUPLICATE_BRANCH_RECORDS'
  | 'FIX_DUPLICATE_ITEM_CATALOG'
  | 'FIX_SYNC_COMPETITION_TARGET_TOTALS'
  | 'FIX_CANONICALIZE_TARGETS_AND_SCOPES'
  | 'FIX_RESOLVE_RUNTIME_ERRORS';

export interface AuditFinding {
  id: string;
  code: string;
  title: string;
  description: string;
  severity: AuditSeverity;
  category: AuditCategory;
  fixType: AuditFixType;
  affectedArea: string;
  details: string[];
  autoFixAction?: AutoFixActionType;
  autoFixLabel?: string;
  readyPrompt?: string;
  aiInsight?: string;
}

export interface RuntimeErrorLog {
  id: number;
  kind: 'runtime_error' | 'unhandled_rejection' | 'react_error';
  tabName: string;
  message: string;
  stack: string;
  sourceUrl: string;
  lineNo: number;
  colNo: number;
  username: string;
  resolved: boolean;
  aiAnalysis: string;
  occurredAt: string;
}

export interface AuditFixBackup {
  id: number;
  findingCode: string;
  actionType: string;
  actionLabel: string;
  summary: string;
  createdByName: string;
  createdAt: string;
  restoredAt: string | null;
}

export interface SmartAuditReport {
  runId: number;
  ranAt: string;
  triggeredByName: string;
  healthScore: number;
  aiConfigured: boolean;
  aiSummary: string;
  activeBatchId: number | null;
  activeBatchFilename: string | null;
  checksExecuted: Array<{
    key: string;
    label: string;
    passed: boolean;
    issueCount: number;
  }>;
  summaryCounts: {
    total: number;
    critical: number;
    high: number;
    medium: number;
    low: number;
    autoFixable: number;
    codeFixRequired: number;
    unresolvedRuntimeErrors: number;
  };
  findings: AuditFinding[];
  runtimeErrors: RuntimeErrorLog[];
  backups: AuditFixBackup[];
  comprehensiveAudit?: ComprehensiveAuditReport;
}

export type ReturnsBonusDetectionMode = 'zero_sales_or_net' | 'zero_sales_and_net';

export interface ReturnsBonusRecordRow {
  id: number;
  billingDate: string;
  docNumber: string;
  sourceType: SalesSource;
  sectorName: string;
  departmentName: string;
  chainCode: string;
  chainName: string;
  supervisorName: string;
  branchCode: string;
  branchName: string;
  repCode: string;
  repName: string;
  itemCode: string;
  itemName: string;
  categoryName: string;
  quantity: number;
  salesValue: number;
  netSalesValue: number;
  taxValue: number;
  isReturnFlag: boolean;
  isNegativeQty: boolean;
  isNegativeValue: boolean;
  isZeroSales: boolean;
  isZeroNetSales: boolean;
  estimatedUnitPrice: number;
}

export interface ReturnsBonusScopeBucket {
  sectorName: string;
  supervisorName: string;
  chainName: string;
  repCode: string;
  grossPositiveSales: number;
  grossPositiveNetSales: number;
  grossPositiveQty: number;
  allSalesTotal: number;
  allNetSalesTotal: number;
  allQtyTotal: number;
}

export interface ReturnsBonusAnalyticsResponse {
  hasData: boolean;
  source: SalesSource;
  rows: ReturnsBonusRecordRow[];
  scopeBuckets: ReturnsBonusScopeBucket[];
}

export type CommissionRoleKind = 'sales_rep' | 'supervisor' | 'department_manager';
export type CommissionBasis = 'sales' | 'net_after_tax';

export interface CommissionRoleRule {
  roleKind: CommissionRoleKind;
  roleLabel: string;
  enabled: boolean;
  minAchievementPct: number;
  baseRatePct: number;
  highThresholdPct: number;
  highRatePct: number;
  fixedBonusOnTarget: number;
  basis: CommissionBasis;
}

export interface CommissionRulesConfig {
  updatedAt: string;
  roles: Record<CommissionRoleKind, CommissionRoleRule>;
}

export interface CommissionParticipantRow {
  participantKey: string;
  employeeCode: string;
  employeeName: string;
  roleKind: CommissionRoleKind;
  roleLabel: string;
  sectorName: string;
  managedSectors: string[];
  supervisorName: string;
  chainNames: string[];
  repCode: string;
  target: number;
  sales: number;
  tax: number;
  netAfterTaxSales: number;
  achievementPct: number | null;
  eligible: boolean;
  tierLabel: string;
  appliedRatePct: number;
  fixedBonusApplied: number;
  commissionAmount: number;
}

export interface CommissionsAnalyticsResponse {
  hasData: boolean;
  source: SalesSource;
  participants: CommissionParticipantRow[];
  rules: CommissionRulesConfig;
  repTargetMode: RepTargetMode;
}

export interface SupabaseDeltaSyncSummary {
  totalCompared: number;
  newCount: number;
  modifiedCount: number;
  unchangedCount: number;
  deletedCount: number;
  chunksSent: number;
  retriesCount: number;
  periodsSynced: string[];
}

export interface SupabaseSyncProgress {
  phase:
    | 'preparing'
    | 'master_data'
    | 'fetching_existing'
    | 'diffing'
    | 'upserting_sales'
    | 'cleaning_stale'
    | 'rehydrating'
    | 'completed';
  message: string;
  percent: number;
  currentChunk?: number;
  totalChunks?: number;
  processedRows?: number;
  totalRows?: number;
  newCount?: number;
  modifiedCount?: number;
  unchangedCount?: number;
  deletedCount?: number;
  retryAttempt?: number;
}

