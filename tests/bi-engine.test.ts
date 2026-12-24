import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import Database from 'better-sqlite3';
import * as XLSX from 'xlsx';
import { formatWholeQty } from '../src/utils/format.ts';
import {
  classifyRepStatus,
  isActiveRepStatus,
  normalizeRepStatus,
} from '../src/utils/supervisor-rules.ts';
import {
  buildItemCategoryTargetKey,
  calculateAchievementPct,
  computeMeanAndMedian,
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
  matchesSupervisorItemClass,
  normalizeArabicName,
  resolveSupervisorAttributionRule,
  resolveTargetPeriodKeyForWrite,
  saveCommissionRules,
  saveItemCategoryTargets,
  saveRepManualTargets,
  saveRepTargetMode,
} from '../server/analytics-engine.ts';
import {
  AuthorizationError,
  hashPassword,
  mapDbUserToProfile,
  verifyPassword,
  type DbUserRow,
} from '../server/auth.ts';
import {
  calculateQtyAchievementPct,
  classifyClassA,
  createCompetition,
  DEFAULT_COMP_GROUP1_LABEL,
  DEFAULT_COMP_GROUP2_LABEL,
  deleteCompetition,
  getAvailableCatalogItems,
  getCompetitionAnalytics,
  listCompetitions,
  saveCompetitionTargets,
  updateCompetition,
} from '../server/competitions-engine.ts';
import { initDatabase } from '../server/db.ts';
import {
  assignSalesDeltaMetadata,
  buildSalesCompositeKey,
  buildSalesContentHash,
  canonicalCompareCode,
  canonicalizeSectorName,
  commitValidatedImport,
  excelSerialToIsoDate,
  getActiveSalesPeriods,
  normalizeCode,
  rollbackToBatch,
  sha256Hex,
  stripLeadingZeros,
  validateExcelBuffer,
} from '../server/excel-engine.ts';
import { executeAutoFix, recordRuntimeError, rollbackAutoFix, runSmartAudit } from '../server/smart-auditor.ts';
import type { UserProfile } from '../src/types/bi.ts';
import { buildActiveFilterMeta } from '../src/utils/exporters.ts';
import {
  encodeSectorFilter,
  formatSectorFilterExportTag,
  formatSectorFilterSummary,
  normalizeSectorQueryInput,
  parseSectorFilter,
  reconcileCascadingFilterValue,
} from '../src/utils/sector-filter.ts';
import { computeCommissionSummaryKpis } from '../src/utils/commissions.ts';
import { getDepartmentManagerRules, saveDepartmentManagerRules } from '../src/utils/dept-manager-rules.ts';
import {
  getDynamicActiveSectors,
  handleAiAnalyzeAudit,
  handleAuditAutofix,
  handleAuditRollback,
  handleChangeOwnPassword,
  handleCommitImport,
  handleCreateCompetition,
  handleCreateUser,
  handleDeleteCompetition,
  handleDeleteUser,
  handleExportProjectZip,
  handleGetAuthMe,
  handleGetAuthStatus,
  handleGetCompetitionAnalytics,
  handleGetDashboard,
  handleGetSectors,
  handleGetSupabaseStatus,
  handleHealthCheck,
  handleListCompetitions,
  handleListUsers,
  handleLogin,
  handlePutCompetitionTargets,
  handlePutRepManualTargets,
  handlePutRepTargetMode,
  handleRecordRuntimeError,
  handleResetUserPassword,
  handleRunSmartAudit,
  handleSetupAdmin,
  handleUpdateCompetition,
  handleUpdateSupabaseUser,
  handleUpdateUser,
  HandlerHttpError,
  normalizeHandlerError,
  sanitizeSectorsInput,
} from '../core/handlers/index.ts';
import {
  __setSupabaseClientForTest,
  buildDisjointKeysetRanges,
  computeSalesDeltaPlan,
  executeWithTimeoutRetry,
  fetchAllPaged,
  fetchBatchScopedOrFallback,
  fetchSalesRecordsFast,
  mergeUniqueRowsById,
  supabaseUpsertRepManualTargetsFromDb,
  syncSupabaseToLocalDb,
} from '../src/utils/supabase-sync.ts';

const SUPABASE_SCHEMA_SQL = fs.readFileSync(
  path.join(process.cwd(), 'supabase', 'schema.sql'),
  'utf8'
);

function buildReferenceTestWorkbook(): Buffer {
  const wb = XLSX.utils.book_new();

  // 1. Sectors
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['SEC-1', 'التوريد المباشر'],
      ['SEC-2', 'التوريد المركزي'],
      ['SEC-3', 'التوب ريتيل'],
      ['SEC-4', 'الجيش'],
    ]),
    'القطاعات'
  );

  // 2. Sector Targets (Total = 65,100,000)
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 15000000],
      ['التوريد المركزي', 25300000],
      ['التوب ريتيل', 13800000],
      ['الجيش', 11000000],
    ]),
    'اهداف القطاعات'
  );

  // 3. Chains & Departments (Payer -> Sector) - preserving leading zeros!
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'],
      ['001001', 'عملاء التوريد المباشر', 'إدارة المباشر', 'التوريد المباشر'],
      ['002001', 'سلسلة هايبر المركزي', 'إدارة السلاسل', 'التوريد المركزي'],
      ['003001', 'سلسلة التوب ريتيل', 'إدارة التوب ريتيل', 'التوب ريتيل'],
      ['004001', 'منافذ الجيش', 'إدارة الجيش', 'الجيش'],
    ]),
    'تعريف الادارات والقطاعات'
  );

  // 4. Branches & Targets (Direct Supply ONLY, sum = 15,000,000)
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'],
      ['000501', 'فرع القاهرة المباشر', 'التوريد المباشر', 9000000],
      ['000502', 'فرع الإسكندرية المباشر', 'التوريد المباشر', 6000000],
    ]),
    'تعريف الفروع و الاهداف'
  );

  // 5. Reps
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'المشرف'],
      ['REP01', 'أحمد محمود', 'التوريد المباشر', 'خالد علي'],
      ['REP02', 'محمد حسن', 'التوريد المركزي', 'خالد علي'],
    ]),
    'تعريف مندوبى البيع'
  );

  // 6. Items
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'المجموعة', 'العلامة التجارية', 'الوحدة'],
      ['SKU001', 'منتج غذائي أ', 'أغذية', 'العلامة الأولى', 'كرتونة'],
      ['SKU002', 'منتج استهلاكي ب', 'مشروبات', 'العلامة الثانية', 'كرتونة'],
    ]),
    'تعريف الاصناف'
  );

  // 7. Users
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
      ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ['direct.user', 'مدير المباشر', 'direct@company.com', 'مستخدم قطاعي', 'التوريد المباشر'],
    ]),
    'تعريف المستخدمين'
  );

  // 8 & 9. Build 1,193 rows: 1,178 branch-linked + 15 unlinked branch rows
  // Total sales = 52,171,054.36, Total tax = 211,626.87, including negative return rows!
  const salesHeader = [
    'Billing Document',
    'Billing Date',
    'Payer',
    'Name of Payer',
    'Sold-to Party',
    'Name of Sold-to Party',
    'Material',
    'Material Description',
    'Sales Employee',
    'Billed Quantity',
    'New Growth Value BD&T',
    'Tax Amount',
  ];

  const salesRows: unknown[][] = [salesHeader];
  // Distribute across 1193 rows:
  // First 1177 linked rows of 40,000 each = 47,080,000
  // 1 return linked row = -50,000
  // 15 unlinked branch rows (Sold-to '999999' not in branches) totaling 5,141,054.36
  // Total = 47,080,000 - 50,000 + 5,141,054.36 = 52,171,054.36!
  const payers = ['001001', '002001', '003001', '004001'];
  for (let i = 0; i < 1177; i++) {
    const payer = payers[i % 4];
    const soldTo = i % 2 === 0 ? '000501' : '000502';
    const tax = i === 0 ? 111626.87 : 0;
    salesRows.push([
      `INV${String(i + 1).padStart(5, '0')}`,
      '2026-11-10',
      payer,
      `عميل ${payer}`,
      soldTo,
      `فرع ${soldTo}`,
      i % 2 === 0 ? 'SKU001' : 'SKU002',
      'صنف اختباري',
      i % 2 === 0 ? 'REP01' : 'REP02',
      10,
      40000,
      tax,
    ]);
  }
  // 1 negative return row (linked to branch 000501, payer 001001)
  salesRows.push([
    'RET0001',
    '2026-11-11',
    '001001',
    'عملاء التوريد المباشر',
    '000501',
    'فرع القاهرة المباشر',
    'SKU001',
    'صنف اختباري',
    'REP01',
    -2,
    -50000,
    0,
  ]);
  // 15 unlinked branch rows (Sold-to Party = '009999' not in branch master!)
  for (let j = 0; j < 15; j++) {
    const val = j === 0 ? 141054.36 : 357142.85714285716;
    const tax = j === 0 ? 100000 : 0;
    salesRows.push([
      `UNL${String(j + 1).padStart(4, '0')}`,
      '2026-11-12',
      '002001',
      'سلسلة هايبر المركزي',
      '009999',
      'نقطة توزيع غير مسجلة',
      'SKU002',
      'صنف اختباري',
      'REP02',
      5,
      Number(val.toFixed(2)),
      tax,
    ]);
  }

  // Adjust exact penny on row 1 of unlinked if rounding shifted by 0.01
  let currentTotal = 0;
  for (let r = 1; r < salesRows.length; r++) {
    currentTotal += Number(salesRows[r][10]);
  }
  const diff = Number((52171054.36 - currentTotal).toFixed(2));
  salesRows[salesRows.length - 1][10] = Number((Number(salesRows[salesRows.length - 1][10]) + diff).toFixed(2));

  // Build Zsales_Price (2) using Customer (instead of Payer), Sales Emp., Material, and NO Sold-to Party
  const zsalesHeader = [
    'Billing Document',
    'Billing Date',
    'Customer',
    'Customer Name',
    'Material',
    'Material Description',
    'Sales Emp.',
    'Billed Quantity',
    'New Growth Value BD&T',
    'Tax Amount',
  ];
  const zsalesRows: unknown[][] = [
    zsalesHeader,
    ...salesRows.slice(1).map((r) => [r[0], r[1], r[2], r[3], r[6], r[7], r[8], r[9], r[10], r[11]]),
  ];

  const wsVf = XLSX.utils.aoa_to_sheet(salesRows);
  const wsZs = XLSX.utils.aoa_to_sheet(zsalesRows);

  // Force string cell type on leading-zero codes and test numeric Excel serial date + SAP DD.MM.YYYY date
  for (let r = 1; r < salesRows.length; r++) {
    for (const colIdx of [2, 4]) {
      const ref = XLSX.utils.encode_cell({ r, c: colIdx });
      if (wsVf[ref]) {
        wsVf[ref].t = 's';
        wsVf[ref].v = String(salesRows[r][colIdx]);
      }
    }
    const zsCustRef = XLSX.utils.encode_cell({ r, c: 2 });
    if (wsZs[zsCustRef]) {
      wsZs[zsCustRef].t = 's';
      wsZs[zsCustRef].v = String(zsalesRows[r][2]);
    }
    if (r === 1) {
      wsVf[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 'n', v: 46336 };
      wsZs[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 'n', v: 46336 };
    } else if (r === 2) {
      wsVf[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 's', v: '10.11.2026' };
      wsZs[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 's', v: '10.11.2026' };
    }
  }

  XLSX.utils.book_append_sheet(wb, wsVf, 'VF05N (2)');
  XLSX.utils.book_append_sheet(wb, wsZs, 'Zsales_Price (2)');

  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
}

function runTests() {
  console.log('Running Sales BI Engine Verification Tests...');
  assert.equal(excelSerialToIsoDate(46336), '2026-11-10', 'Excel serial date 46336 must convert to 2026-11-10');

  const createSeededTestDb = () => {
    const freshDb = initDatabase(':memory:');
    freshDb
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, created_at)
         VALUES ('admin', 'مدير النظام', 'admin@test.com', 'admin', '[]', 'salt:hash', '2026-11-23T00:00:00Z')`
      )
      .run();
    return freshDb;
  };

  let db = createSeededTestDb();

  const adminUser: UserProfile = {
    id: 1,
    username: 'admin',
    fullName: 'مدير النظام',
    email: 'admin@test.com',
    role: 'admin',
    allowedSectors: ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش'],
    isActive: true,
    createdAt: '2026-11-23T00:00:00Z',
  };

  const directUser: UserProfile = {
    id: 2,
    username: 'direct.user',
    fullName: 'مستخدم المباشر',
    email: 'direct@test.com',
    role: 'standard_user',
    allowedSectors: ['التوريد المباشر'],
    isActive: true,
    createdAt: '2026-11-23T00:00:00Z',
  };

  // 1. Validate Excel Buffer
  const xlsxBuf = buildReferenceTestWorkbook();
  const report = validateExcelBuffer(xlsxBuf, 'Reference_Test.xlsx');

  assert.equal(report.canCommit, true, 'Expected workbook to pass validation');
  assert.equal(report.comparison.vf05n.count, 1193, 'Expected 1,193 rows in VF05N');
  assert.equal(report.comparison.zsales.count, 1193, 'Expected 1,193 rows in Zsales_Price');
  assert.equal(report.comparison.vf05n.salesTotal, 52171054.36, 'VF05N total must match 52,171,054.36');
  assert.equal(report.comparison.zsales.salesTotal, 52171054.36, 'Zsales_Price total must match 52,171,054.36');
  assert.equal(report.comparison.vf05n.taxTotal, 211626.87, 'Tax total must match 211,626.87');
  assert.equal(report.comparison.isMatched, true, 'VF05N and Zsales_Price totals must match');
  assert.equal(report.linkStats.vf05nBranchLinkedRows, 1178, 'Expected 1,178 branch-linked rows');
  assert.equal(report.linkStats.vf05nBranchUnlinkedRows, 15, 'Expected 15 unlinked branch rows');
  assert.equal(report.targetsSummary.totalSectorTargets, 65100000, 'Expected total sector targets = 65,100,000');
  assert.equal(report.targetsSummary.directBranchesTargetTotal, 15000000, 'Expected direct branch targets = 15,000,000');

  // 2. Commit Batch 1
  const batch1 = commitValidatedImport(db, report.validationToken, { id: 1, fullName: 'مدير النظام' });
  assert.equal(batch1.status, 'active');

  // 3. Verify Dashboard Calculation (Single Source, No Double Counting, Exact Formula)
  const dashVf = getDashboardSummary(db, adminUser, { source: 'VF05N' });
  const dashZs = getDashboardSummary(db, adminUser, { source: 'ZSALES' });

  assert.equal(dashVf.kpis.privateMarketsSales, 52171054.36, 'Must NOT sum VF05N and Zsales_Price together');
  assert.equal(dashZs.kpis.privateMarketsSales, 52171054.36, 'ZSALES must also equal 52,171,054.36');
  assert.equal(dashVf.kpis.privateMarketsTarget, 65100000, 'Target must remain 65,100,000 (branch targets not double-added)');
  assert.equal(dashVf.kpis.privateMarketsTax, 211626.87);

  // Verify Achievement Formula: Sales / (Target - Tax) * 100
  const expectedAch = calculateAchievementPct(52171054.36, 65100000, 211626.87);
  assert.equal(dashVf.kpis.privateMarketsAchievementPct, expectedAch);
  assert.equal(calculateAchievementPct(1000, 500, 600), null, 'Zero or negative denominator must return null');

  // Verify overlapping aggregations do NOT inflate Private Markets total and carry accurate tax sums
  const aggPrivate = dashVf.aggregations.find((a) => a.key === 'private_markets')!;
  const aggDirectArmy = dashVf.aggregations.find((a) => a.key === 'direct_and_army')!;
  const aggChains = dashVf.aggregations.find((a) => a.key === 'chains_sector')!;
  assert.equal(aggPrivate.sales, 52171054.36);
  assert.equal(aggPrivate.tax, 211626.87, 'Private markets subtotal must sum all 4 sectors tax');
  const sumSectorTax = Number(dashVf.sectors.reduce((acc, s) => acc + s.tax, 0).toFixed(2));
  assert.equal(sumSectorTax, 211626.87, 'Sum of per-sector tax must equal total tax');
  const expectedDirectArmyTax = Number(
    dashVf.sectors
      .filter((s) => ['التوريد المباشر', 'التوب ريتيل', 'الجيش'].includes(s.sectorName))
      .reduce((acc, s) => acc + s.tax, 0)
      .toFixed(2)
  );
  assert.equal(aggDirectArmy.tax, expectedDirectArmyTax, 'Direct & Army subtotal tax must match its 3 sectors');
  const expectedChainsTax = Number(
    dashVf.sectors
      .filter((s) => ['التوريد المباشر', 'التوريد المركزي'].includes(s.sectorName))
      .reduce((acc, s) => acc + s.tax, 0)
      .toFixed(2)
  );
  assert.equal(aggChains.tax, expectedChainsTax, 'Chains subtotal tax must match its 2 sectors');
  assert.ok(aggDirectArmy.sales < aggPrivate.sales);
  assert.ok(aggChains.sales < aggPrivate.sales);

  // 4. Verify Leading-Zero Code Preservation & Unlinked Branch Handling (15 records never guessed)
  const branchesRes = getBranchesAnalytics(db, adminUser, { source: 'VF05N' });
  assert.equal(branchesRes.totalUnlinkedCount, 15, '15 unlinked branch records preserved accurately');
  assert.ok(branchesRes.branches.some((b) => b.branchCode === '000501'), 'Leading zero on branch code 000501 preserved');

  // 5. Verify Negative Return Handling preserved
  const directSectorRow = dashVf.sectors.find((s) => s.sectorName === 'التوريد المباشر')!;
  assert.equal(directSectorRow.returnCount, 1, 'Return record counted');
  assert.equal(directSectorRow.returnValue, -50000, 'Negative return value preserved with original sign');

  // 6. Verify Backend Sector RBAC & Multi-Sector Aggregation (never restricted to allowedSectors[0])
  assert.equal(dashVf.sectors.length, 4, 'Admin with ALL filter must see all 4 original sectors');

  const directDash = getDashboardSummary(db, directUser, { source: 'VF05N' });
  assert.equal(directDash.sectors.length, 1, 'Single-sector user only sees authorized sector');
  assert.equal(directDash.sectors[0].sectorName, 'التوريد المباشر');
  assert.equal(directDash.kpis.privateMarketsTarget, 15000000, 'Sector user only sees target of authorized sector');

  const multiSectorUser: UserProfile = {
    id: 3,
    username: 'chains.mgr',
    fullName: 'مدير السلاسل',
    email: 'chains@test.com',
    role: 'sector_manager',
    allowedSectors: ['التوريد المباشر', 'التوريد المركزي'],
    isActive: true,
    createdAt: '2026-11-23T00:00:00Z',
  };
  const multiDash = getDashboardSummary(db, multiSectorUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(multiDash.sectors.length, 2, 'Multi-sector user must see ALL authorized sectors, not allowedSectors[0]');
  const expectedMultiSales = Number(
    (
      dashVf.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.sales +
      dashVf.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.sales
    ).toFixed(2)
  );
  assert.equal(multiDash.kpis.privateMarketsSales, expectedMultiSales, 'Must aggregate sales of ALL authorized sectors');
  assert.equal(multiDash.kpis.privateMarketsTarget, 40300000, 'Must aggregate targets of ALL authorized sectors');

  const multiFilteredDash = getDashboardSummary(db, multiSectorUser, { source: 'VF05N', sector: 'التوريد المركزي' });
  assert.equal(multiFilteredDash.sectors.length, 1, 'Manual sector filter narrows to selected authorized sector');
  assert.equal(multiFilteredDash.sectors[0].sectorName, 'التوريد المركزي');

  const unauthorizedFilteredDash = getDashboardSummary(db, multiSectorUser, { source: 'VF05N', sector: 'الجيش' });
  assert.equal(unauthorizedFilteredDash.sectors.length, 0, 'Unauthorized manual sector filter must return empty');

  const allKeywordUser: UserProfile = {
    ...multiSectorUser,
    id: 4,
    allowedSectors: ['الكل'],
  };
  const allKeywordDash = getDashboardSummary(db, allKeywordUser, { source: 'VF05N' });
  assert.equal(allKeywordDash.sectors.length, 4, 'User with الكل permission must see all 4 sectors');

  // 7. Verify SAP header aliases (New Total Tax, Total Tax, Billing Dt., Qty, Sales Employee Code, الصلاحيات)
  const sapWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر'], ['S2', 'التوريد المركزي'], ['S3', 'التوب ريتيل'], ['S4', 'الجيش']]), 'القطاعات');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 1000], ['التوريد المركزي', 2000], ['التوب ريتيل', 3000], ['الجيش', 4000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'], ['101', 'عميل', 'إدارة', 'التوريد المباشر']]), 'تعريف الادارات والقطاعات');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ['501', 'فرع', 'التوريد المباشر', 1000]]), 'تعريف الفروع و الاهداف');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب', 'التوريد المباشر']]), 'تعريف مندوبى البيع');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف'], ['M1', 'صنف']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'التوريد المباشر']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'Material', 'New Total Tax', 'New Growth Value BD&T'], ['501', '101', '2026-11-15', 'R1', 'M1', 140, 1000]]), 'VF05N (2)');
  XLSX.utils.book_append_sheet(sapWb, XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'], [46341, '101', 'M1', 'R1', 5, 140, 1000]]), 'Zsales_Price (2)');
  const sapReport = validateExcelBuffer(XLSX.write(sapWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'SAP_Headers.xlsx');
  assert.equal(sapReport.canCommit, true, 'SAP headers workbook must validate cleanly');
  assert.equal(sapReport.comparison.vf05n.taxTotal, 140, 'New Total Tax must be parsed');
  assert.equal(sapReport.comparison.zsales.taxTotal, 140, 'Total Tax must be parsed');

  // Verify flexible Arabic/VAT tax column aliases with spaces, commas, and currency suffixes
  const taxAliasWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 10000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'], ['101', 'عميل', 'إدارة', 'التوريد المباشر']]), 'تعريف الادارات والقطاعات');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ['501', 'فرع', 'التوريد المباشر', 10000]]), 'تعريف الفروع و الاهداف');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب', 'التوريد المباشر']]), 'تعريف مندوبى البيع');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف'], ['M1', 'صنف']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'التوريد المباشر']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Material', ' قيمة الضريبة ', 'New Growth Value BD&T'], ['501', '101', '2026-11-15', 'M1', '1,250.50 EGP', '10,000.00']]), 'VF05N (2)');
  XLSX.utils.book_append_sheet(taxAliasWb, XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', ' VAT ', 'New Growth Value BD&T'], [46341, '101', 'M1', 'R1', ' 1,250.50 ج.م ', 10000]]), 'Zsales_Price (2)');
  const taxAliasReport = validateExcelBuffer(XLSX.write(taxAliasWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Tax_Aliases.xlsx');
  assert.equal(taxAliasReport.canCommit, true, 'Flexible Arabic/VAT tax headers must validate');
  assert.equal(taxAliasReport.comparison.vf05n.taxTotal, 1250.5, 'Arabic قيمة الضريبة with currency/commas must parse');
  assert.equal(taxAliasReport.comparison.zsales.taxTotal, 1250.5, 'VAT header with Arabic currency/spaces must parse');

  // 8. Verify Snapshot Versioning & Rollback
  const report2 = validateExcelBuffer(xlsxBuf, 'Batch_2.xlsx');
  const batch2 = commitValidatedImport(db, report2.validationToken, { id: 1, fullName: 'مدير النظام' });
  assert.equal(batch2.id, 2);
  const restored = rollbackToBatch(db, batch1.id);
  assert.equal(restored.id, 1);
  assert.equal(restored.status, 'active');

  // 9. Verify Hierarchical Supervisor-Grouped Chains Breakdown, التصنيف A (تجاري/صناعي), Negative Share %, & VF05N Fallback Split
  db = createSeededTestDb();
  const supWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المركزي', 2000000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['C101', 'سلسلة ألفا', 'التوريد المركزي', 'محمد عبدالمحسن'],
      ['C102', 'سلسلة بيتا (مرتجعات)', 'التوريد المركزي', 'محمد عبدالمحسن'],
      ['C201', 'سلسلة جاما', 'التوريد المركزي', 'محمد مجدى'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'],
      ['B1', 'فرع رئيسي', 'التوريد المركزي', 2000000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'اسم القطاع'],
      ['R1', 'مندوب 1', 'التوريد المركزي'],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'التصنيف B'],
      ['IT_COM', 'صنف تجاري 1', 'تجارى', 'بقالة'],
      ['IT_IND', 'صنف صناعي 1', 'صناعى', 'شركات'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الصلاحيات'],
      ['u1', 'الكل'],
    ]),
    'تعريف المستخدمين'
  );

  // VF05N (2) intentionally WITHOUT Material column (matching real SAP VF05N export)
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['B1', 'C101', '2026-11-16', 'R1', 14000, 1000000],
      ['B1', 'C102', '2026-11-16', 'R1', -180, -12830],
      ['B1', 'C201', '2026-11-16', 'R1', 7000, 500000],
    ]),
    'VF05N (2)'
  );

  // Zsales_Price (2) WITH Material column splitting C101 (600k تجارى / 400k صناعى), C102 (-12,830 تجارى), C201 (500k صناعى)
  XLSX.utils.book_append_sheet(
    supWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46342, 'C101', 'IT_COM', 'R1', 10, 8400, 600000],
      [46342, 'C101', 'IT_IND', 'R1', 5, 5600, 400000],
      [46342, 'C102', 'IT_COM', 'R1', -1, -180, -12830],
      [46342, 'C201', 'IT_IND', 'R1', 8, 7000, 500000],
    ]),
    'Zsales_Price (2)'
  );

  const supReport = validateExcelBuffer(XLSX.write(supWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Supervisor_Split.xlsx');
  assert.equal(supReport.canCommit, true, 'Supervisor commercial/industrial workbook must validate');
  commitValidatedImport(db, supReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  for (const src of ['ZSALES', 'VF05N'] as const) {
    const chainsOut = getDepartmentsChainsBreakdown(db, adminUser, { source: src });
    assert.equal(chainsOut.length, 3, `[${src}] Expected 3 chain rows`);

    const c101 = chainsOut.find((c) => c.chainCode === 'C101')!;
    const c102 = chainsOut.find((c) => c.chainCode === 'C102')!;
    const c201 = chainsOut.find((c) => c.chainCode === 'C201')!;

    assert.equal(c101.supervisorName, 'محمد عبدالمحسن');
    assert.equal(c101.commercialSales, 600000, `[${src}] C101 commercialSales mismatch`);
    assert.equal(c101.industrialSales, 400000, `[${src}] C101 industrialSales mismatch`);
    assert.equal(c101.sales, 1000000);
    assert.equal(c101.tax, 14000);

    // Supervisor total = 1,000,000 - 12,830 = 987,170 -> C102 share = -12,830 / 987,170 * 100 = -1.3%
    assert.equal(c102.supervisorName, 'محمد عبدالمحسن');
    assert.equal(c102.commercialSales, -12830);
    assert.equal(c102.industrialSales, 0);
    assert.equal(c102.shareOfSupervisorPct, -1.3, `[${src}] Negative return shareOfSupervisorPct must be -1.3`);
    assert.equal(c101.shareOfSupervisorPct, 101.3, `[${src}] Positive shareOfSupervisorPct must be 101.3`);

    assert.equal(c201.supervisorName, 'محمد مجدى');
    assert.equal(c201.commercialSales, 0);
    assert.equal(c201.industrialSales, 500000);
    assert.equal(c201.shareOfSupervisorPct, 100);
  }

  // 10. Verify "تعريف الإدارات والقطاعات" (with Hamza), Leading-Zero Payer matching, Chain Name fallback, and "غير محدد" only for unmatched rows
  db = createSeededTestDb();
  const hamzaWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['القطاع'], ['التوب ريتيل']]), 'القطاعات');
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوب ريتيل', 1000000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(
    hamzaWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['0064000030', 'سلسلة أصفار بادئة', 'التوب ريتيل', 'حازم السيد'],
      ['0064000099', 'أولاد رجب المعادي', 'التوب ريتيل', 'مصطفى مناع'],
      ['0064000100', 'سلسلة بدون مبيعات', 'التوب ريتيل', 'مصطفى مناع'],
      ['0064000200', 'سلسلة مشرف صفري', 'التوب ريتيل', 'مشرف بدون مبيعات'],
    ]),
    'تعريف الإدارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ['B1', 'فرع', 'التوب ريتيل', 1000000]]), 'تعريف الفروع و الاهداف');
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب', 'التوب ريتيل']]), 'تعريف مندوبى البيع');
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(hamzaWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    hamzaWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Name of Payer', 'Billing Date', 'New Total Tax', 'New Growth Value BD&T'],
      // Numeric Payer missing leading zeros vs '0064000030' in master sheet
      ['B1', 64000030, 'عميل مختلف الاسم', '2026-11-17', 1400, 100000],
      // Empty Payer code but matching chain name ('اولاد رجب المعادى' normalized hamza/yeh)
      ['B1', '', 'اولاد رجب المعادى', '2026-11-17', 700, 50000],
      // Unmatched chain code not present in تعريف الإدارات والقطاعات
      ['B1', '99999999', 'عميل غير معرف', '2026-11-17', 0, 25000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    hamzaWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Customer Name', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46343, 64000030, 'عميل مختلف الاسم', 'M1', 'R1', 10, 1400, 100000],
      [46343, '', 'اولاد رجب المعادى', 'M1', 'R1', 5, 700, 50000],
      [46343, '99999999', 'عميل غير معرف', 'M1', 'R1', 2, 0, 25000],
    ]),
    'Zsales_Price (2)'
  );

  const hamzaReport = validateExcelBuffer(XLSX.write(hamzaWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Hamza_LeadingZeros.xlsx');
  assert.equal(hamzaReport.canCommit, true, 'Workbook with تعريف الإدارات والقطاعات and leading zero tolerance must validate');
  commitValidatedImport(db, hamzaReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const hamzaChains = getDepartmentsChainsBreakdown(db, adminUser, { source: 'VF05N' });
  const lzChain = hamzaChains.find((c) => c.chainCode === '0064000030')!;
  assert.ok(lzChain, 'Chain 0064000030 must resolve via leading-zero tolerance');
  assert.equal(lzChain.supervisorName, 'حازم السيد');
  assert.equal(lzChain.commercialSales, 100000);

  const nameChain = hamzaChains.find((c) => c.chainCode === '0064000099')!;
  assert.ok(nameChain, 'Chain 0064000099 must resolve via normalized chain name السلسلة');
  assert.equal(nameChain.supervisorName, 'مصطفى مناع');
  assert.equal(nameChain.commercialSales, 50000);

  const zeroChainSameSup = hamzaChains.find((c) => c.chainCode === '0064000100')!;
  assert.ok(zeroChainSameSup, 'Zero-sales master chain 0064000100 must remain visible');
  assert.equal(zeroChainSameSup.supervisorName, 'مصطفى مناع');
  assert.equal(zeroChainSameSup.sales, 0);
  assert.equal(zeroChainSameSup.tax, 0);
  assert.equal(zeroChainSameSup.shareOfSupervisorPct, 0);

  const zeroSupChain = hamzaChains.find((c) => c.chainCode === '0064000200')!;
  assert.ok(zeroSupChain, 'Zero-sales supervisor master chain 0064000200 must remain visible');
  assert.equal(zeroSupChain.supervisorName, 'مشرف بدون مبيعات');
  assert.equal(zeroSupChain.sales, 0);
  assert.equal(zeroSupChain.shareOfSupervisorPct, 0);

  // Even in an empty date window with zero sales records, all 4 master chains must still appear with 0s
  const emptyWindowChains = getDepartmentsChainsBreakdown(db, adminUser, {
    source: 'VF05N',
    startDate: '2099-01-01',
    endDate: '2099-01-31',
  });
  assert.equal(emptyWindowChains.length, 4, 'All 4 master chains must still appear when filtered date range has 0 sales');
  assert.ok(emptyWindowChains.every((c) => c.sales === 0 && c.tax === 0 && c.shareOfSupervisorPct === 0));

  const unmatchedChain = hamzaChains.find((c) => c.chainCode === '99999999')!;
  assert.ok(unmatchedChain, 'Unmatched chain 99999999 present');
  assert.equal(unmatchedChain.supervisorName, 'غير محدد', 'Unmatched chain must show غير محدد');

  // 11. Verify Multi-Code Chain Consolidation by Normalized Chain Name within Supervisor (e.g. ال اس جى across 64001238 & 64001380)
  db = createSeededTestDb();
  const multiCodeWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(multiCodeWb, XLSX.utils.aoa_to_sheet([['القطاع'], ['التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(multiCodeWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 2000000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(
    multiCodeWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['64001238', 'ال اس جى', 'التوريد المباشر', 'محمد مجدى'],
      ['64001380', 'ال اس جي ', 'التوريد المباشر', 'محمد مجدي'],
      ['64009999', 'سلسلة اخرى', 'التوريد المباشر', 'محمد مجدى'],
      ['64008888', 'سلسلة صفرية موحدة', 'التوريد المباشر', 'محمد مجدى'],
      ['64008889', 'سلسلة  صفرية  موحدة', 'التوريد المباشر', 'محمد مجدى'],
    ]),
    'تعريف الإدارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(multiCodeWb, XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ['B1', 'فرع', 'التوريد المباشر', 2000000]]), 'تعريف الفروع و الاهداف');
  XLSX.utils.book_append_sheet(multiCodeWb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب', 'التوريد المباشر']]), 'تعريف مندوبى البيع');
  XLSX.utils.book_append_sheet(
    multiCodeWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'التصنيف A'],
      ['M_COM', 'صنف تجاري', 'تجارى'],
      ['M_IND', 'صنف صناعي', 'صناعى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(multiCodeWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    multiCodeWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'New Total Tax', 'New Growth Value BD&T'],
      ['B1', '64001238', '2026-11-18', 1000, 300000],
      ['B1', '64001380', '2026-11-18', 500, 200000],
      ['B1', '64009999', '2026-11-18', 2500, 500000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    multiCodeWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46344, '64001238', 'M_COM', 'R1', 10, 1000, 300000],
      [46344, '64001380', 'M_IND', 'R1', 5, 500, 200000],
      [46344, '64009999', 'M_COM', 'R1', 20, 2500, 500000],
    ]),
    'Zsales_Price (2)'
  );

  const multiCodeReport = validateExcelBuffer(XLSX.write(multiCodeWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'MultiCode_Unified.xlsx');
  assert.equal(multiCodeReport.canCommit, true);
  commitValidatedImport(db, multiCodeReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  for (const src of ['ZSALES', 'VF05N'] as const) {
    const unified = getDepartmentsChainsBreakdown(db, adminUser, { source: src });
    // 5 master rows consolidate into 3 unified rows: ال اس جى (1), سلسلة اخرى (1), سلسلة صفرية موحدة (1)
    assert.equal(unified.length, 3, `[${src}] Expected 3 unified chain rows under محمد مجدى`);
    const lsg = unified.find((c) => c.chainName.includes('اس ج'))!;
    assert.ok(lsg, `[${src}] Unified ال اس جى row must exist`);
    assert.equal(lsg.commercialSales, 300000, `[${src}] ال اس جى commercialSales must sum code 64001238`);
    assert.equal(lsg.industrialSales, 200000, `[${src}] ال اس جى industrialSales must sum code 64001380`);
    assert.equal(lsg.sales, 500000, `[${src}] ال اس جى total sales must merge both codes`);
    assert.equal(lsg.tax, 1500, `[${src}] ال اس جى tax must sum both codes`);
    assert.equal(lsg.shareOfSupervisorPct, 50, `[${src}] 500k / 1M supervisor total = 50.0%`);
    assert.ok(lsg.chainCode.includes('64001238') && lsg.chainCode.includes('64001380'));

    const zeroUnified = unified.find((c) => c.chainCode.includes('64008888'))!;
    assert.ok(zeroUnified, `[${src}] Consolidated zero-sales chain must remain visible`);
    assert.equal(zeroUnified.sales, 0);
    assert.equal(zeroUnified.shareOfSupervisorPct, 0);
  }

  // 12. Verify Branches Analytics with كود الادارة / اسم الادارة / اسم المشرف / إجمالى الهدف, repBreakdowns, target === 0 -> null, and >= 70.5% boundary
  db = createSeededTestDb();
  const brWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(brWb, XLSX.utils.aoa_to_sheet([['القطاع'], ['التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(brWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 500000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(
    brWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['64000059', 'البنيان', 'التوريد المباشر', 'محمد عبدالمحسن'],
    ]),
    'تعريف الإدارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    brWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف التجارى', 'هدف الصناعى', 'إجمالى الهدف'],
      ['التوريد المباشر', '64000209', 'البنيان الثورة', '64000059', 'البنيان', '102342', 'عبدالله الملا - عقود', 'محمد عبدالمحسن', 100000, 30000, 130000],
      ['التوريد المباشر', '64000264', 'البنيان زهراء عين شمس', '64000059', 'البنيان', '102342', 'عبدالله الملا - عقود', 'محمد عبدالمحسن', 40000, 15000, 55000],
      ['التوريد المباشر', '64000164', 'البنيان المطرية', '64000059', 'البنيان', '102342', 'عبدالله الملا - عقود', 'محمد عبدالمحسن', 23000, 10000, 33000],
      ['التوريد المباشر', '64000170', 'البنيان الزيتون مركزى', '64000059', 'البنيان', '102342', 'عبدالله الملا - عقود', 'محمد عبدالمحسن', 0, 0, 0],
      ['التوريد المباشر', '64000999', 'البنيان حد 70.4', '64000059', 'البنيان', '101179', 'مندوب اخر', 'محمد عبدالمحسن', 100000, 0, 100000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    brWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع'],
      ['102342', 'عبدالله الملا - عقود', 'التوريد المباشر'],
      ['101222', 'مندوب مساعد', 'التوريد المباشر'],
      ['101179', 'مندوب اخر', 'التوريد المباشر'],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(brWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(brWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    brWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['64000209', '64000059', '2026-11-18', '102342', 337.99, 91549.89],
      ['64000264', '64000059', '2026-11-18', '102342', 0, 9156],
      ['64000264', '64000059', '2026-11-18', '101222', 0, 594],
      ['64000999', '64000059', '2026-11-18', '101179', 0, 70400],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    brWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46344, '64000059', 'M1', '102342', 10, 337.99, 171699.89],
    ]),
    'Zsales_Price (2)'
  );

  const brReport = validateExcelBuffer(XLSX.write(brWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Branches_Analysis.xlsx');
  assert.equal(brReport.canCommit, true, 'Branches analysis workbook must validate cleanly');
  commitValidatedImport(db, brReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const brOut = getBranchesAnalytics(db, adminUser, { source: 'VF05N' }).branches;
  assert.equal(brOut.length, 5, 'All 5 defined branches including zero-sales and zero-target must be present');

  const thawra = brOut.find((b) => b.branchCode === '64000209')!;
  assert.equal(thawra.chainCode, '64000059');
  assert.equal(thawra.chainName, 'البنيان');
  assert.equal(thawra.supervisorName, 'محمد عبدالمحسن');
  assert.equal(thawra.assignedRepCode, '102342');
  assert.equal(thawra.assignedRepName, 'عبدالله الملا - عقود');
  assert.equal(thawra.target, 130000);
  assert.equal(thawra.achievementPct, 70.61);
  assert.ok(thawra.achievementPct! >= 70.5, '70.61% must pass >= 70.5% efficiency threshold');

  const zahraa = brOut.find((b) => b.branchCode === '64000264')!;
  assert.equal(zahraa.sales, 9750, 'Multi-rep supplies must sum to branch total 9,750');
  assert.equal(zahraa.repBreakdowns.length, 2, 'Both rep 102342 and 101222 recorded in repBreakdowns');

  const matariya = brOut.find((b) => b.branchCode === '64000164')!;
  assert.equal(matariya.sales, 0);
  assert.equal(matariya.target, 33000);
  assert.equal(matariya.achievementPct, 0, 'Zero sales with positive target -> 0%');

  const zaytounCentral = brOut.find((b) => b.branchCode === '64000170')!;
  assert.equal(zaytounCentral.target, 0);
  assert.equal(zaytounCentral.achievementPct, null, 'Target === 0 must produce null achievementPct for blank cell rendering');

  const edge704 = brOut.find((b) => b.branchCode === '64000999')!;
  assert.equal(edge704.achievementPct, 70.4);
  assert.ok(edge704.achievementPct! < 70.5, '70.40% must NOT pass >= 70.5% efficiency threshold');

  // 13. Verify strict branch-row Supervisor truth (no override from chain or rep), leading-zero Sold-to Party matching, & sector join by branch_code
  db = createSeededTestDb();
  const supIsoWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع'],
      ['التوريد المباشر'],
      ['الجيش'],
      ['التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 500000],
      ['الجيش', 100000],
      ['التوب ريتيل', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['0064000021', 'سعودى ماركت', 'التوريد المباشر', 'محمد عبدالمحسن'],
      ['0064000888', 'إدارة توب ريتيل', 'التوب ريتيل', 'مشرف التوب ريتيل'],
    ]),
    'تعريف الإدارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف التجارى', 'هدف الصناعى', 'إجمالى الهدف'],
      // Same chain + same rep, different supervisors on each branch row
      ['التوريد المباشر', '0064000081', 'سعودى دستريكت', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'محمد عبدالمحسن', 50000, 0, 50000],
      ['التوريد المباشر', '0064000082', 'سعودى سموحة', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'أحمد سمير', 60000, 0, 60000],
      // Empty supervisor cell on branch row -> MUST remain 'غير محدد' (never inferred from chain/rep)
      ['التوريد المباشر', '0064000083', 'سعودى غير مسند لمشرف', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', '', 40000, 0, 40000],
      // Branch sector = الجيش while VF05N Payer = التوب ريتيل -> branch sales must still appear under الجيش
      ['الجيش', '0064000666', 'نادي الصيد', '0064000888', 'نادي الصيد إدارة', '101071', 'مندوب الجيش', 'كامل حسن', 100000, 0, 100000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف'],
      ['102342', 'عبدالله الملا', 'التوريد المباشر', 'خالد علي'],
      ['101071', 'مندوب الجيش', 'الجيش', 'كامل حسن'],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(supIsoWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(supIsoWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      // Numeric Sold-to missing leading zeros vs '0064000082'
      [64000082, '0064000021', '2026-11-19', '102342', 140, 45000],
      ['0064000666', '0064000888', '2026-11-19', '101071', 0, 8958.08],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    supIsoWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46345, '0064000021', 'M1', '102342', 10, 140, 53958.08],
    ]),
    'Zsales_Price (2)'
  );

  const supIsoReport = validateExcelBuffer(XLSX.write(supIsoWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Branch_Supervisor_Truth.xlsx');
  assert.equal(supIsoReport.canCommit, true);
  commitValidatedImport(db, supIsoReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const supIsoBranches = getBranchesAnalytics(db, adminUser, { source: 'VF05N' }).branches;
  const brA = supIsoBranches.find((b) => b.branchCode === '0064000081')!;
  const brB = supIsoBranches.find((b) => b.branchCode === '0064000082')!;
  const brC = supIsoBranches.find((b) => b.branchCode === '0064000083')!;
  assert.equal(brA.supervisorName, 'محمد عبدالمحسن');
  assert.equal(brB.supervisorName, 'أحمد سمير', 'Branch supervisor must come from تعريف الفروع والأهداف, never chain or rep');
  assert.equal(brB.sales, 45000, 'Numeric Sold-to 64000082 must link to leading-zero branch 0064000082');
  assert.equal(brB.tax, 140);
  assert.equal(brC.supervisorName, 'غير محدد', 'Empty supervisor cell must NOT be inferred from chain or rep');

  const armyOnlyBranches = getBranchesAnalytics(db, adminUser, { source: 'VF05N', sector: 'الجيش' }).branches;
  assert.equal(armyOnlyBranches.length, 1);
  assert.equal(armyOnlyBranches[0].branchCode, '0064000666');
  assert.equal(armyOnlyBranches[0].sales, 8958.08, 'Branch sales must join on branch_code even when Payer sector differs');

  // 14. Verify Sales Reps Target aggregation & Achievement % = Sales / (Target - Tax)
  db = createSeededTestDb();
  const repsWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([['القطاع'], ['التوريد المباشر'], ['الجيش']]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 200000],
      ['الجيش', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف'],
      ['0064000021', 'سعودى ماركت', 'التوريد المباشر', 'محمد عبدالمحسن'],
      ['0064000777', 'منافذ الجيش', 'الجيش', 'كامل حسن'],
    ]),
    'تعريف الإدارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف التجارى', 'هدف الصناعى', 'إجمالى الهدف'],
      ['التوريد المباشر', '0064000081', 'سعودى 1', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'محمد عبدالمحسن', 80000, 20000, 100000],
      ['التوريد المباشر', '0064000082', 'سعودى 2', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'محمد عبدالمحسن', 50000, 0, 50000],
      // Zero-target and empty-target branches assigned to 102342 MUST NOT be counted in الفروع
      ['التوريد المباشر', '0064000084', 'سعودى بلا هدف 1', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'محمد عبدالمحسن', 0, 0, 0],
      ['التوريد المباشر', '0064000085', 'سعودى بلا هدف 2', '0064000021', 'سعودى ماركت', '102342', 'عبدالله الملا', 'محمد عبدالمحسن', '', '', ''],
      ['الجيش', '0064000771', 'منفذ الجيش 1', '0064000777', 'منافذ الجيش', '101071', 'مندوب الجيش', 'كامل حسن', 100000, 0, 100000],
      // Branch whose target is less than tax (tests negative/zero denominator safety)
      ['التوريد المباشر', '0064000099', 'فرع ضريبة أعلى', '0064000021', 'سعودى ماركت', '109999', 'مندوب عجز', 'محمد عبدالمحسن', 500, 0, 500],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['102342', 'عبدالله الملا', 'التوريد المباشر', 'محمد عبدالمحسن', 0],
      ['101071', 'مندوب الجيش', 'الجيش', 'كامل حسن', 0],
      ['108888', 'مندوب بدون فروع', 'التوريد المباشر', 'محمد عبدالمحسن', 75000],
      ['109999', 'مندوب عجز', 'التوريد المباشر', 'محمد عبدالمحسن', 0],
      ['107777', 'مندوب بلا هدف', 'التوريد المباشر', 'محمد عبدالمحسن', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(repsWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(repsWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['0064000081', '0064000021', '2026-11-19', '102342', 140, 45000],
      ['0064000771', '0064000777', '2026-11-19', '101071', 250, 75000],
      ['0064000099', '0064000021', '2026-11-19', '109999', 600, 1200],
      // Rep 107777 invoiced a targeted branch & zero-target branch, but owns 0 branches with target > 0
      ['0064000082', '0064000021', '2026-11-19', '107777', 100, 5000],
      ['0064000084', '0064000021', '2026-11-19', '107777', 0, 1000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    repsWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46345, '0064000021', 'M1', '102342', 10, 140, 45000],
      [46345, '0064000777', 'M1', '101071', 15, 250, 75000],
    ]),
    'Zsales_Price (2)'
  );

  const repsReport = validateExcelBuffer(XLSX.write(repsWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Reps_Achievement.xlsx');
  assert.equal(repsReport.canCommit, true);
  commitValidatedImport(db, repsReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const repsAllVf = getRepsAnalytics(db, adminUser, { source: 'VF05N' });
  const rep102342 = repsAllVf.find((r) => r.repCode === '102342')!;
  assert.ok(rep102342, 'Rep 102342 must be present');
  assert.equal(rep102342.target, 150000, 'Rep 102342 target must sum 100k + 50k from assigned branches');
  assert.equal(rep102342.sales, 45000);
  assert.equal(rep102342.tax, 140);
  // 45000 / (150000 - 140) * 100 = 30.03%
  assert.equal(rep102342.achievementPct, 30.03);
  assert.equal(rep102342.branchCount, 2, 'Only unique assigned branches with target > 0 must count (exclude 0 and empty target branches)');
  assert.ok(Number.isInteger(rep102342.branchCount));

  // Verify fallback monthly_target from sales_reps when rep has no branch targets
  const repFallback = repsAllVf.find((r) => r.repCode === '108888')!;
  assert.ok(repFallback);
  assert.equal(repFallback.target, 75000);
  assert.equal(repFallback.sales, 0);
  assert.equal(repFallback.achievementPct, 0);
  assert.equal(repFallback.branchCount, 0);

  // Verify safe null (never NaN / Infinity) when target === 0 or (target - tax) <= 0, and branchCount === 0
  const repNoTarget = repsAllVf.find((r) => r.repCode === '107777')!;
  assert.equal(repNoTarget.target, 0);
  assert.equal(repNoTarget.achievementPct, null, 'Zero target must safely return null achievementPct');
  assert.equal(repNoTarget.branchCount, 0, 'Rep with 0 assigned targeted branches must show 0 even if selling to other branches');

  const repNegDenom = repsAllVf.find((r) => r.repCode === '109999')!;
  assert.equal(repNegDenom.target, 500);
  assert.equal(repNegDenom.tax, 600);
  assert.equal(repNegDenom.achievementPct, null, 'Negative (Target - Tax) denominator must safely return null');
  assert.equal(repNegDenom.branchCount, 1);
  assert.equal(calculateAchievementPct(1000, 500, 500), null, 'Zero (Target - Tax) denominator must safely return null');

  // Verify ZSALES consistency with VF05N for target, achievementPct, and branchCount
  const repsAllZs = getRepsAnalytics(db, adminUser, { source: 'ZSALES' });
  const rep102342Zs = repsAllZs.find((r) => r.repCode === '102342')!;
  assert.equal(rep102342Zs.target, 150000);
  assert.equal(rep102342Zs.achievementPct, 30.03);
  assert.equal(rep102342Zs.branchCount, 2);

  // Verify rep target and targeted branch count preserved during zero-sales date filter & safe 0.0% achievement
  const repsEmptyDate = getRepsAnalytics(db, adminUser, { source: 'VF05N', startDate: '2099-01-01', endDate: '2099-01-31' });
  const repEmpty102342 = repsEmptyDate.find((r) => r.repCode === '102342')!;
  assert.ok(repEmpty102342, 'Rep with target must remain visible in narrowed date range');
  assert.equal(repEmpty102342.sales, 0);
  assert.equal(repEmpty102342.target, 150000);
  assert.equal(repEmpty102342.achievementPct, 0);
  assert.equal(repEmpty102342.branchCount, 2);

  // Verify rep filtered by sector (الجيش -> 101071 target = 100,000, sales = 75,000, tax = 250 -> 75.19%, branchCount = 1)
  const repsArmy = getRepsAnalytics(db, adminUser, { source: 'VF05N', sector: 'الجيش' });
  assert.equal(repsArmy.length, 1);
  assert.equal(repsArmy[0].repCode, '101071');
  assert.equal(repsArmy[0].target, 100000);
  assert.equal(repsArmy[0].achievementPct, 75.19);
  assert.equal(repsArmy[0].branchCount, 1);

  // =========================================================================
  // 15. Item Categories Analysis (`تحليل فئات الأصناف`) + Sector Classifications + Category Targets
  // =========================================================================
  db = createSeededTestDb();
  const catWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
      ['S3', 'التجزئة المميزة'], // Variant name -> canonical 'التوب ريتيل'
      ['S4', 'الجيش'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 500000],
      ['التوريد المركزي', 400000],
      ['التوب ريتيل', 300000],
      ['الجيش', 200000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000021', 'سلسلة المباشر', 'ادارة المباشر', 'أحمد زينهم', 'التوريد المباشر'],
      ['0064000022', 'سلسلة المركزي', 'ادارة المركزي', 'كامل حسن', 'التوريد المركزي'],
      ['0064000023', 'سلسلة التوب ريتيل', 'ادارة التجزئة', 'محمد مجدى', 'التجزئة المميزة'],
      ['0064000024', 'منافذ الجيش', 'ادارة الجيش', 'كمال رضا', 'الجيش'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'الهدف', 'القطاع'],
      ['0064000081', 'فرع المباشر', 100000, 'التوريد المباشر'],
      ['0064000082', 'فرع المركزي', 100000, 'التوريد المركزي'],
      ['0064000083', 'فرع التوب', 100000, 'التوب ريتيل'],
      ['0064000084', 'فرع الجيش', 100000, 'الجيش'],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['201', 'أحمد مباشر', 'التوريد المباشر', 'أحمد زينهم', 0],
      ['202', 'خالد مباشر', 'التوريد المباشر', 'أحمد زينهم', 0],
      ['203', 'سالم مركزي', 'التوريد المركزي', 'كامل حسن', 0],
      ['204', 'طارق جيش', 'الجيش', 'كمال رضا', 0],
      ['205', 'ياسر توب', 'التجزئة المميزة', 'محمد مجدى', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['ITM-1', 'أرز بسمتي', 'تجارى', '  بقوليات  و  أرز ', 'حصص تموينية', 'بقالة فاخرة'],
      ['ITM-2', 'مكرونة فاخرة', 'تجارى', 'مكرونات', 'مكرونات الجيش', 'معكرونة مستوردة'],
      ['ITM-3', 'زيت عباد', 'تجارى', 'زيوت', 'زيوت الجيش', 'زيوت فاخرة'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  // VF05N intentionally has NO Material codes to assert automatic fallback to ZSALES
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['0064000081', '0064000021', '2026-11-20', '201', 500, 30000],
      ['0064000084', '0064000024', '2026-11-20', '204', 200, 10000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46346, '0064000021', 'ITM-1', '201', 100, 500, 30000], // احمد مباشر -> بقوليات و ارز
      [46346, '0064000022', 'ITM-2', '203', 50, 100, 15000],  // سالم مركزي -> مكرونات (السلاسل)
      [46346, '0064000023', 'ITM-3', '205', 40, 80, 12000],   // ياسر توب -> زيوت فاخرة (التوب ريتيل)
      [46346, '0064000024', 'ITM-1', '204', 60, 200, 10000],  // طارق جيش -> حصص تموينية (الجيش)
    ]),
    'Zsales_Price (2)'
  );
  // Long-format `اهداف الفئات` sheet (WITHOUT hamza!) + Arabic variant spelling (`بقوليات وارز` without hamza/spaces)
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'المسمى الوظيفي', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مدير قطاع', 'MGR-1', 'طارق مدير المباشر', 'بقوليات وارز', 60500],
      ['التوريد المباشر', 'مدير قطاع', 'MGR-1', 'طارق مدير المباشر', 'مكرونات', 20000],
      ['التوريد المباشر', 'مدير قطاع', 'MGR-2', 'محمد فؤاد', 'زيوت', 10000],
      ['التوريد المباشر', 'مشرف مبيعات', '', 'احمد زينهم', 'بقوليات و أرز', 50500],
      ['التوريد المباشر', 'مندوب مبيعات', '201', 'أحمد مباشر', 'بقوليات و ارز', 40500],
      ['التوريد المباشر', 'مندوب مبيعات', '201', 'أحمد مباشر', 'زيوت', 0],
      ['الجيش', 'قائد قطاع الجيش', 'ARMY-M1', 'سعيد جيش', 'حصص تموينية', 20200],
    ]),
    'اهداف الفئات'
  );
  // Wide-matrix `أهداف الفئات` sheet (categories as numeric columns + sector/job inferred from sheet name)
  XLSX.utils.book_append_sheet(
    catWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم الموظف', 'القطاع', 'مكرونات الجيش', 'زيوت الجيش'],
      ['كمال رضا', 'الجيش', 15000, 5000],
    ]),
    'أهداف الفئات - مشرف مبيعات'
  );

  const catReport = validateExcelBuffer(
    XLSX.write(catWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Category_Targets.xlsx'
  );
  assert.equal(catReport.canCommit, true, `Category workbook errors: ${JSON.stringify(catReport.errors)}`);
  commitValidatedImport(db, catReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // 15a. Cascading Job Titles depend on selected Sector; Excel `category_targets.target_value` MUST be ignored!
  const directAll = getItemCategoriesAnalytics(db, adminUser, { source: 'VF05N', sector: 'التوريد المباشر' });
  assert.equal(directAll.effectiveSource, 'ZSALES', 'Must auto-fallback from VF05N to ZSALES when VF05N has no Material codes');
  assert.ok(directAll.jobTitleOptions.includes('مدير قطاع'));
  assert.ok(directAll.jobTitleOptions.includes('مشرف مبيعات'));
  assert.ok(directAll.jobTitleOptions.includes('مندوب مبيعات'));
  assert.ok(!directAll.jobTitleOptions.includes('قائد قطاع الجيش'), 'Army job title must NOT leak into Direct Supply dropdown');
  assert.ok(
    directAll.rows.every((r) => r.target === 0),
    'Imported Excel `اهداف الفئات` numeric targets MUST be ignored (all initial targets must be 0)'
  );

  const armyAll = getItemCategoriesAnalytics(db, adminUser, { source: 'ZSALES', sector: 'الجيش' });
  assert.ok(armyAll.jobTitleOptions.includes('قائد قطاع الجيش'));
  assert.ok(armyAll.jobTitleOptions.includes('مشرف قطاع') || armyAll.jobTitleOptions.includes('مشرف مبيعات'));
  assert.ok(armyAll.jobTitleOptions.includes('مندوب مبيعات'));
  assert.ok(!armyAll.jobTitleOptions.includes('مدير قطاع'));

  // 15b. Save direct in-app targets via (القطاع + المسمى الوظيفي + اسم الموظف + الفئة) & verify all 3 categories exist (including 0-sales!)
  saveItemCategoryTargets(db, [
    { sectorName: 'التوريد المباشر', jobTitle: 'مدير قطاع', employeeName: 'طارق مدير المباشر', categoryName: 'بقوليات و أرز', targetValue: 60500 },
    { sectorName: 'التوريد المباشر', jobTitle: 'مدير قطاع', employeeName: 'طارق مدير المباشر', categoryName: 'مكرونات', targetValue: 20000 },
    { sectorName: 'التوريد المباشر', jobTitle: 'مشرف مبيعات', employeeName: 'احمد زينهم', categoryName: 'بقوليات و أرز', targetValue: 50500 },
    { sectorName: 'التوريد المباشر', jobTitle: 'مندوب مبيعات', employeeName: 'أحمد مباشر', categoryName: 'بقوليات و أرز', targetValue: 40500 },
    { sectorName: 'الجيش', jobTitle: 'قائد قطاع الجيش', employeeName: 'سعيد جيش', categoryName: 'حصص تموينية', targetValue: 20200 },
    { sectorName: 'الجيش', jobTitle: 'مشرف مبيعات', employeeName: 'كمال رضا', categoryName: 'مكرونات الجيش', targetValue: 15000 },
    { sectorName: 'الجيش', jobTitle: 'مشرف مبيعات', employeeName: 'كمال رضا', categoryName: 'زيوت الجيش', targetValue: 5000 },
  ]);

  const directMgr = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مدير قطاع',
  });
  const tariqRows = directMgr.rows.filter((r) => r.employeeName === 'طارق مدير المباشر');
  const fouadRows = directMgr.rows.filter((r) => r.employeeName === 'محمد فؤاد');
  assert.equal(tariqRows.length, 2, 'طارق مدير المباشر must see ONLY his 2 assigned categories');
  assert.equal(fouadRows.length, 1, 'محمد فؤاد must see ONLY his 1 assigned category (زيوت)');
  assert.ok(!tariqRows.some((r) => r.categoryName === 'زيوت'), 'طارق must NOT inherit محمد فؤاد category');
  assert.ok(!fouadRows.some((r) => r.categoryName.includes('بقوليات')), 'محمد فؤاد must NOT duplicate طارق sales/categories');
  assert.equal(fouadRows[0].categoryName, 'زيوت');
  assert.equal(fouadRows[0].sales, 0);
  assert.equal(fouadRows[0].tax, 0);

  const mgrGrains = tariqRows.find((r) => r.categoryName.includes('بقوليات'))!;
  assert.equal(mgrGrains.sectorName, 'التوريد المباشر');
  assert.equal(mgrGrains.sales, 30000);
  assert.equal(mgrGrains.tax, 500);
  assert.equal(mgrGrains.target, 60500);
  assert.equal(mgrGrains.isAutoTarget, false);
  // 30000 / (60500 - 500) * 100 = 50.0%
  assert.equal(mgrGrains.achievementPct, 50);

  const mgrPasta = tariqRows.find((r) => r.categoryName === 'مكرونات')!;
  assert.equal(mgrPasta.sales, 0, 'Zero-sales assigned category for manager must NOT be filtered out');
  assert.equal(mgrPasta.target, 20000);
  assert.equal(mgrPasta.achievementPct, 0);

  // 15c. Supervisor (`مشرف مبيعات` with Arabic hamza normalization): restricted to his 1 assigned category
  const directSup = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مشرف مبيعات',
  });
  assert.equal(directSup.rows.length, 1, 'Supervisor must see ONLY his assigned categories');
  const supGrains = directSup.rows.find((r) => r.categoryName.includes('بقوليات'))!;
  assert.equal(supGrains.employeeName, 'احمد زينهم');
  assert.equal(supGrains.sales, 30000);
  assert.equal(supGrains.tax, 500);
  // 30000 / (50500 - 500) * 100 = 60.0%
  assert.equal(supGrains.achievementPct, 60);

  // 15d. `مندوب مبيعات` in `التوريد المباشر`: 2 reps x 3 Chains categories = 6 rows (preserving ALL 0-sales rows!)
  const directReps = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مندوب مبيعات',
  });
  assert.equal(directReps.rows.length, 6, 'Each rep in Direct Supply must get all 3 `تصنيف السلاسل` categories');
  const rep201Grains = directReps.rows.find((r) => r.employeeCode === '201' && r.categoryName.includes('بقوليات'))!;
  assert.equal(rep201Grains.sectorName, 'التوريد المباشر');
  assert.equal(rep201Grains.sales, 30000);
  assert.equal(rep201Grains.tax, 500);
  assert.equal(rep201Grains.target, 40500);
  assert.equal(rep201Grains.achievementPct, 75);

  const rep201Oils = directReps.rows.find((r) => r.employeeCode === '201' && r.categoryName === 'زيوت')!;
  assert.equal(rep201Oils.sales, 0);
  assert.equal(rep201Oils.target, 0);
  assert.equal(rep201Oils.achievementPct, null, 'Target 0 must return null achievementPct (never NaN or Infinity)');

  const rep202Rows = directReps.rows.filter((r) => r.employeeCode === '202');
  assert.equal(rep202Rows.length, 3, 'Zero-sales rep 202 must still appear for all 3 sector categories');
  assert.ok(rep202Rows.every((r) => r.sales === 0));

  // 15e. Central Supply uses `تصنيف السلاسل`, Top Retail (`التجزئة المميزة` -> `التوب ريتيل`) uses `التوب ريتيل`, Army uses `تصنيف الجيش`
  const centralReps = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المركزي',
    jobTitle: 'مندوب مبيعات',
  });
  assert.ok(centralReps.rows.some((r) => r.categoryName === 'مكرونات' && r.sales === 15000));

  const topRetailReps = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوب ريتيل',
    jobTitle: 'مندوب مبيعات',
  });
  assert.equal(topRetailReps.rows.length, 3);
  assert.ok(topRetailReps.rows.some((r) => r.categoryName === 'زيوت فاخرة' && r.sales === 12000));

  const armyMgr = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'الجيش',
    jobTitle: 'قائد قطاع الجيش',
  });
  assert.equal(armyMgr.rows.length, 1, 'Army sector manager must see ONLY his 1 assigned category');
  const armyRations = armyMgr.rows.find((r) => r.categoryName === 'حصص تموينية')!;
  assert.equal(armyRations.sales, 10000);
  assert.equal(armyRations.tax, 200);
  assert.equal(armyRations.target, 20200);
  assert.equal(armyRations.achievementPct, 50);

  const armySup = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'الجيش',
    jobTitle: 'مشرف مبيعات',
  });
  assert.equal(armySup.rows.length, 2, 'Army supervisor must see ONLY his 2 assigned categories');
  assert.ok(armySup.rows.some((r) => r.categoryName === 'مكرونات الجيش' && r.target === 15000 && r.sales === 0));
  assert.ok(armySup.rows.some((r) => r.categoryName === 'زيوت الجيش' && r.target === 5000 && r.sales === 0));

  // Verify Class A (`التصنيف A`: 'تجارى' / 'صناعى') NEVER appears in Item Categories Analysis
  const allCatAnalysis = getItemCategoriesAnalytics(db, adminUser, { source: 'ZSALES', sector: 'ALL' });
  assert.ok(!allCatAnalysis.rows.some((r) => r.categoryName === 'تجارى' || r.categoryName === 'صناعى'), 'Class A must never appear in Item Categories Analysis');

  // Verify DB persisted has_category_targets_sheet = 1 for hamza-free `اهداف الفئات`
  const dbBatchFlag = db.prepare(`SELECT has_category_targets_sheet FROM import_batches WHERE status = 'active'`).get() as { has_category_targets_sheet: number };
  assert.equal(dbBatchFlag.has_category_targets_sheet, 1);

  // =========================================================================
  // 16. Department Managers (`مدير ادارة` / `مدير إدارة`) + Matrix Isolation:
  //     - Excel targets are ignored
  //     - رافت محمد: auto-computed per category from Central Supply (avoiding double counting!)
  //     - عبدالستار مصطفى: strictly manual in-app editable (NEVER auto-summed from Direct+Army+TopRetail!)
  // =========================================================================
  db = createSeededTestDb();
  const dmWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
      ['S3', 'التوب ريتيل'],
      ['S4', 'الجيش'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 500000],
      ['التوريد المركزي', 400000],
      ['التوب ريتيل', 300000],
      ['الجيش', 200000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000021', 'سلسلة المباشر', 'ادارة المباشر', 'محمد مجدى', 'التوريد المباشر'],
      ['0064000022', 'سلسلة المركزي', 'ادارة المركزي', 'كمال رضا', 'التوريد المركزي'],
      ['0064000023', 'سلسلة التوب ريتيل', 'ادارة التجزئة', 'أحمد زينهم', 'التوب ريتيل'],
      ['0064000024', 'منافذ الجيش', 'ادارة الجيش', 'كامل حسن', 'الجيش'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'الهدف', 'القطاع'],
      ['0064000081', 'فرع المباشر', 100000, 'التوريد المباشر'],
      ['0064000082', 'فرع المركزي', 100000, 'التوريد المركزي'],
      ['0064000083', 'فرع التوب', 100000, 'التوب ريتيل'],
      ['0064000084', 'فرع الجيش', 100000, 'الجيش'],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['301', 'مندوب مباشر', 'التوريد المباشر', 'محمد مجدى', 0],
      ['302', 'مندوب مركزي', 'التوريد المركزي', 'كمال رضا', 0],
      ['303', 'مندوب توب', 'التوب ريتيل', 'أحمد زينهم', 0],
      ['304', 'مندوب جيش', 'الجيش', 'كامل حسن', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  // Note: ITM-A & ITM-B have DIFFERENT category names in `تصنيف الجيش` and `التوب ريتيل` vs `تصنيف السلاسل`!
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['ITM-A', 'بسكويت سادة', 'تجارى', 'بسكويت + حلويات', 'بسكويت أنواع', 'كيك + حلويات'],
      ['ITM-B', 'كيك شيكولاتة', 'تجارى', 'كيك + كرواسون', 'كيك أنواع', 'كيك + حلويات'],
      ['ITM-C', 'قهوة', 'تجارى', 'مشروبات ساخنة', 'متنوع', 'مشروبات ساخنة'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['0064000081', '0064000021', '2026-11-21', '301', 100, 10000],
      ['0064000082', '0064000022', '2026-11-21', '302', 200, 20000],
      ['0064000083', '0064000023', '2026-11-21', '303', 300, 30000],
      ['0064000084', '0064000024', '2026-11-21', '304', 400, 40000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46347, '0064000021', 'ITM-A', '301', 10, 100, 10000],
      [46347, '0064000022', 'ITM-A', '302', 20, 200, 20000],
      [46347, '0064000023', 'ITM-A', '303', 30, 300, 30000],
      [46347, '0064000024', 'ITM-A', '304', 40, 400, 40000],
      [46347, '0064000024', 'ITM-B', '304', 15, 0, 15000],
    ]),
    'Zsales_Price (2)'
  );
  // Excel sheet includes bogus targets to assert they are completely ignored by the app!
  XLSX.utils.book_append_sheet(
    dmWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المركزي', 'مدير إدارة', 'رأفت محمد', 'بسكويت + حلويات', 999999],
      ['التوريد المركزي', 'مدير إدارة', 'رأفت محمد', 'مشروبات ساخنة', 111111],
      ['التوريد المركزي', 'مدير قطاع', 'مصطفى مناع', 'بسكويت + حلويات', 888888],
      ['التوريد المركزي', 'مدير قطاع', 'محمد الملا', 'مشروبات ساخنة', 666666],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'بسكويت + حلويات', 777777],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'كيك + كرواسون', 555555],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'مشروبات ساخنة', 444444],
    ]),
    'اهداف الفئات'
  );

  const dmReport = validateExcelBuffer(
    XLSX.write(dmWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Dept_Managers.xlsx'
  );
  assert.equal(dmReport.canCommit, true, `Dept managers workbook errors: ${JSON.stringify(dmReport.errors)}`);
  commitValidatedImport(db, dmReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // 16a. Initially after import, NO Excel targets are used -> all targets in dmWb are 0 until entered in-app
  const dmInitial = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'ALL',
    jobTitle: 'مدير ادارة',
  });
  assert.ok(dmInitial.rows.every((r) => r.target === 0), 'Excel targets 999999 / 777777 MUST be ignored');

  // 16b. Save Central Supply rep + supervisor targets -> رافت محمد auto-computes without double counting!
  // Also save Direct Supply rep target -> عبدالستار مصطفى MUST remain 0 (NO auto-rollup!)
  saveItemCategoryTargets(db, [
    { sectorName: 'التوريد المركزي', jobTitle: 'مندوب مبيعات', employeeName: 'مندوب مركزي', categoryName: 'بسكويت + حلويات', targetValue: 30000 },
    { sectorName: 'التوريد المركزي', jobTitle: 'مشرف قطاع', employeeName: 'كمال رضا', categoryName: 'بسكويت + حلويات', targetValue: 40200 },
    { sectorName: 'التوريد المركزي', jobTitle: 'مشرف قطاع', employeeName: 'كمال رضا', categoryName: 'مشروبات ساخنة', targetValue: 10000 },
    { sectorName: 'التوريد المباشر', jobTitle: 'مندوب مبيعات', employeeName: 'مندوب مباشر', categoryName: 'بسكويت + حلويات', targetValue: 55000 },
  ]);

  const centralDm = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المركزي',
    jobTitle: 'مدير ادارة',
  });
  assert.ok(centralDm.jobTitleOptions.some((j) => j.includes('مدير')));
  assert.equal(centralDm.rows.length, 2, 'رافت محمد must see ONLY his 2 assigned Central Supply categories');
  assert.ok(centralDm.rows.every((r) => (r.employeeName.includes('رافت') || r.employeeName.includes('رأفت')) && r.isAutoTarget === true));

  const rafatBiscuit = centralDm.rows.find((r) => r.categoryName === 'بسكويت + حلويات')!;
  assert.equal(rafatBiscuit.sectorName, 'التوريد المركزي');
  assert.equal(rafatBiscuit.sales, 20000);
  assert.equal(rafatBiscuit.tax, 200);
  // Waterfall prefers supervisor sum (40,200) over rep sum (30,000) -> 40,200 (NO 70,200 double counting!)
  assert.equal(rafatBiscuit.target, 40200);
  assert.equal(rafatBiscuit.achievementPct, 50);

  const rafatZero = centralDm.rows.find((r) => r.categoryName === 'مشروبات ساخنة')!;
  assert.equal(rafatZero.sales, 0);
  assert.equal(rafatZero.target, 10000);
  assert.equal(rafatZero.achievementPct, 0);

  // When a Central Supply Sector Manager (`مدير قطاع`) target is entered (e.g. 50,200), رافت محمد automatically updates to 50,200!
  saveItemCategoryTargets(db, [
    { sectorName: 'التوريد المركزي', jobTitle: 'مدير قطاع', employeeName: 'مصطفى مناع', categoryName: 'بسكويت + حلويات', targetValue: 50200 },
  ]);
  const centralDmUpdated = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المركزي',
    jobTitle: 'مدير ادارة',
  });
  assert.equal(
    centralDmUpdated.rows.find((r) => r.categoryName === 'بسكويت + حلويات')!.target,
    50200,
    'رافت محمد must auto-update when Central Supply مدير قطاع target is saved without double counting'
  );

  // Reset مصطفى مناع to 0 -> reverts cleanly to supervisor sum (40,200)
  saveItemCategoryTargets(db, [
    { sectorName: 'التوريد المركزي', jobTitle: 'مدير قطاع', employeeName: 'مصطفى مناع', categoryName: 'بسكويت + حلويات', targetValue: 0 },
  ]);

  // 16c. عبدالستار مصطفى MUST remain 0 until edited directly (never auto-summed from Direct+Army+TopRetail!),
  //      and then uses his directly saved targets!
  const abdelBeforeEdit = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مدير ادارة',
  });
  assert.ok(abdelBeforeEdit.rows.every((r) => r.isAutoTarget === false && r.target === 0), 'عبدالستار مصطفى must NOT auto-sum subordinate sectors');

  saveItemCategoryTargets(db, [
    { sectorName: 'التوريد المباشر + الجيش + التوب ريتيل', jobTitle: 'مدير ادارة', employeeName: 'عبد الستار مصطفي', categoryName: 'بسكويت + حلويات', targetValue: 160800 },
    { sectorName: 'التوريد المباشر + الجيش + التوب ريتيل', jobTitle: 'مدير ادارة', employeeName: 'عبد الستار مصطفي', categoryName: 'كيك + كرواسون', targetValue: 30000 },
    { sectorName: 'التوريد المباشر + الجيش + التوب ريتيل', jobTitle: 'مدير ادارة', employeeName: 'عبد الستار مصطفي', categoryName: 'مشروبات ساخنة', targetValue: 25000 },
  ]);

  for (const sec of ['التوريد المباشر', 'الجيش', 'التوب ريتيل'] as const) {
    const abdelRes = getItemCategoriesAnalytics(db, adminUser, {
      source: 'ZSALES',
      sector: sec,
      jobTitle: 'مدير ادارة',
    });
    assert.ok(abdelRes.jobTitleOptions.some((j) => j.includes('مدير')), `مدير ادارة must appear under ${sec}`);
    assert.equal(abdelRes.rows.length, 3, `عبدالستار مصطفى must show all 3 categories under ${sec}`);
    assert.ok(abdelRes.rows.every((r) => r.employeeName.includes('عبد') && r.isAutoTarget === false));

    const biscuitRow = abdelRes.rows.find((r) => r.categoryName === 'بسكويت + حلويات')!;
    assert.equal(biscuitRow.sales, 80000, `Under ${sec}, عبدالستار must sum Direct+Army+TopRetail using تصنيف السلاسل`);
    assert.equal(biscuitRow.tax, 800);
    assert.equal(biscuitRow.target, 160800);
    assert.equal(biscuitRow.achievementPct, 50);

    const cakeRow = abdelRes.rows.find((r) => r.categoryName === 'كيك + كرواسون')!;
    assert.equal(cakeRow.sales, 15000);
    assert.equal(cakeRow.target, 30000);
    assert.equal(cakeRow.achievementPct, 50);

    const zeroHotRow = abdelRes.rows.find((r) => r.categoryName === 'مشروبات ساخنة')!;
    assert.equal(zeroHotRow.sales, 0);
    assert.equal(zeroHotRow.target, 25000);
    assert.equal(zeroHotRow.achievementPct, 0);
  }

  // Verify Central Supply `مدير قطاع` separation: مصطفى مناع sees only `بسكويت + حلويات`, محمد الملا sees only `مشروبات ساخنة`
  const centralSecMgrs = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المركزي',
    jobTitle: 'مدير قطاع',
  });
  assert.equal(centralSecMgrs.rows.length, 2);
  const mostafaRow = centralSecMgrs.rows.find((r) => r.employeeName === 'مصطفى مناع')!;
  const mullaRow = centralSecMgrs.rows.find((r) => r.employeeName === 'محمد الملا')!;
  assert.equal(mostafaRow.categoryName, 'بسكويت + حلويات');
  assert.equal(mostafaRow.sales, 20000);
  assert.equal(mullaRow.categoryName, 'مشروبات ساخنة');
  assert.equal(mullaRow.sales, 0);

  // 16d. Under `ALL` sectors + `مدير ادارة`, BOTH رافت محمد (2 assigned rows) and عبدالستار مصطفى (3 assigned rows) appear = 5 rows
  const allDm = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'ALL',
    jobTitle: 'مدير ادارة',
  });
  assert.equal(allDm.rows.length, 5);

  // 16e. Verify in-app saved targets persist even after committing a fresh Excel import!
  const dmReportPersistence = validateExcelBuffer(
    XLSX.write(dmWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Dept_Managers_Reimport.xlsx'
  );
  commitValidatedImport(db, dmReportPersistence.validationToken, { id: 1, fullName: 'مدير النظام' });
  const afterReimportAbdel = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مدير ادارة',
  });
  assert.equal(
    afterReimportAbdel.rows.find((r) => r.categoryName === 'بسكويت + حلويات')!.target,
    160800,
    'In-app saved category targets must survive new Excel imports'
  );

  // =========================================================================
  // 17. Quantity-Based Competitions (`مسابقات`):
  //     - Multi-select catalog items from `تعريف الاصناف`
  //     - Standard strength factor (`معامل الشدة المعيارية`) up to 3 decimals (0.333, 0.667, 1.25)
  //     - `QTY * factor` pulled strictly from Zsales_Price (2)
  //     - Editable targets persisted across reloads & new imports
  //     - Auto-rollup target for مديري الإدارات (رافت محمد & عبدالستار مصطفى)
  //     - Zero-quantity participants retained with 0 (never dropped), safe remaining/pct
  // =========================================================================
  const catalog = getAvailableCatalogItems(db);
  assert.equal(catalog.length, 3);
  assert.ok(catalog.some((c) => c.itemCode === 'ITM-A'));

  const comp1 = createCompetition(
    db,
    { id: 1 },
    {
      name: 'مسابقة الشدة المعيارية',
      items: [
        { itemCode: 'ITM-A', itemName: 'بسكويت سادة', equivalentFactor: 0.333 },
        { itemCode: 'ITM-B', itemName: 'كيك شيكولاتة', equivalentFactor: 1.25 },
      ],
    }
  );
  assert.equal(comp1.items.length, 2);
  assert.equal(comp1.items.find((i) => i.itemCode === 'ITM-A')!.equivalentFactor, 0.333);
  assert.equal(comp1.items.find((i) => i.itemCode === 'ITM-B')!.equivalentFactor, 1.25);

  // 17a. Verify QTY * equivalentFactor from Zsales_Price (2)
  const compAnalytics1 = getCompetitionAnalytics(db, adminUser, comp1.id, { sector: 'ALL' });
  const rep301 = compAnalytics1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '301')!;
  const rep302 = compAnalytics1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '302')!;
  const rep303 = compAnalytics1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '303')!;
  const rep304 = compAnalytics1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '304')!;

  assert.equal(rep301.soldStandardQty, 3.33); // 10 * 0.333
  assert.equal(rep302.soldStandardQty, 6.66); // 20 * 0.333
  assert.equal(rep303.soldStandardQty, 9.99); // 30 * 0.333
  assert.equal(rep304.soldStandardQty, 32.07); // 40 * 0.333 + 15 * 1.25 = 13.32 + 18.75

  // With target = 0 -> safe null achievementPct and remainingQty = 0
  assert.equal(rep301.targetQty, 0);
  assert.equal(rep301.remainingQty, 0);
  assert.equal(rep301.achievementPct, null);
  assert.equal(calculateQtyAchievementPct(10, 0), null);

  // 17b. Save targets for reps and verify live rollup for مديري الإدارات + remainingQty + %
  saveCompetitionTargets(db, comp1.id, [
    { participantKey: rep301.participantKey, targetQty: 10 },
    { participantKey: rep302.participantKey, targetQty: 10 },
    { participantKey: rep303.participantKey, targetQty: 20 },
    { participantKey: rep304.participantKey, targetQty: 50 },
  ]);

  const compAnalyticsWithTargets = getCompetitionAnalytics(db, adminUser, comp1.id, { sector: 'ALL' });
  const rep301After = compAnalyticsWithTargets.participants.find((p) => p.participantKey === rep301.participantKey)!;
  assert.equal(rep301After.targetQty, 10);
  assert.equal(rep301After.remainingQty, 6.67);
  assert.equal(rep301After.achievementPct, 33.3);

  const rep304After = compAnalyticsWithTargets.participants.find((p) => p.participantKey === rep304.participantKey)!;
  assert.equal(rep304After.targetQty, 50);
  assert.equal(rep304After.remainingQty, 17.93);
  assert.equal(rep304After.achievementPct, 64.14);

  const rafatComp = compAnalyticsWithTargets.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('رافت')
  ) ?? compAnalyticsWithTargets.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('رأفت')
  )!;
  assert.equal(rafatComp.isAutoTarget, true);
  assert.equal(rafatComp.targetQty, 10); // rep302 target
  assert.equal(rafatComp.soldStandardQty, 6.66);
  assert.equal(rafatComp.remainingQty, 3.34);
  assert.equal(rafatComp.achievementPct, 66.6);

  const abdelComp = compAnalyticsWithTargets.participants.find(
    (p) => p.roleKind === 'department_manager' && (p.employeeName.includes('عبدالستار') || p.employeeName.includes('عبد الستار'))
  )!;
  assert.equal(abdelComp.isAutoTarget, true);
  assert.equal(abdelComp.targetQty, 80); // 10 + 20 + 50
  assert.equal(abdelComp.soldStandardQty, 45.39); // 3.33 + 9.99 + 32.07
  assert.equal(abdelComp.remainingQty, 34.61);
  assert.equal(abdelComp.achievementPct, 56.74);

  // When target is already exceeded -> remainingQty stays safely 0 (no negative remaining)
  saveCompetitionTargets(db, comp1.id, [{ participantKey: rep301.participantKey, targetQty: 2 }]);
  const exceededRes = getCompetitionAnalytics(db, adminUser, comp1.id, { sector: 'التوريد المباشر' });
  const rep301Exceeded = exceededRes.participants.find((p) => p.participantKey === rep301.participantKey)!;
  assert.equal(rep301Exceeded.remainingQty, 0);
  assert.equal(rep301Exceeded.achievementPct, 166.5);
  // Restore rep301 target to 10 and test sector filter scoping
  saveCompetitionTargets(db, comp1.id, [{ participantKey: rep301.participantKey, targetQty: 10 }]);
  const directScoped = getCompetitionAnalytics(db, adminUser, comp1.id, { sector: 'التوريد المباشر' });
  const abdelDirectScoped = directScoped.participants.find(
    (p) => p.roleKind === 'department_manager' && (p.employeeName.includes('عبدالستار') || p.employeeName.includes('عبد الستار'))
  )!;
  assert.ok(abdelDirectScoped, 'Direct Supply sector filter must include عبدالستار مصطفى');
  assert.equal(abdelDirectScoped.sectorName, 'التوريد المباشر');
  assert.equal(abdelDirectScoped.targetQty, 10, 'When filtered to التوريد المباشر, department manager target must reflect ONLY التوريد المباشر');
  assert.equal(abdelDirectScoped.soldStandardQty, 3.33, 'When filtered to التوريد المباشر, department manager sold qty must reflect ONLY التوريد المباشر');
  assert.ok(!directScoped.participants.some((p) => p.roleKind === 'department_manager' && (p.employeeName.includes('رافت') || p.employeeName.includes('رأفت'))));

  // 17c. Zero-quantity preservation: competition with ITM-C (0 sales) keeps every participant with 0
  const zeroComp = createCompetition(
    db,
    { id: 1 },
    {
      name: 'مسابقة بدون مبيعات',
      items: [{ itemCode: 'ITM-C', itemName: 'قهوة', equivalentFactor: 0.667 }],
    }
  );
  const zeroRes = getCompetitionAnalytics(db, adminUser, zeroComp.id, { sector: 'ALL' });
  assert.ok(zeroRes.participants.length >= 10, 'Zero-qty participants must never be excluded');
  assert.ok(zeroRes.participants.every((p) => p.soldStandardQty === 0));

  // 17d. Update competition factor to 0.667 & persist across a new Excel batch commit
  const updatedComp = updateCompetition(db, comp1.id, {
    items: [{ itemCode: 'ITM-A', itemName: 'بسكويت سادة', equivalentFactor: 0.667 }],
  });
  assert.equal(updatedComp.items.length, 1);
  assert.equal(updatedComp.items[0].equivalentFactor, 0.667);

  const dmReport2 = validateExcelBuffer(
    XLSX.write(dmWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Dept_Managers_Reloaded.xlsx'
  );
  commitValidatedImport(db, dmReport2.validationToken, { id: 1, fullName: 'مدير النظام' });
  const afterNewImport = getCompetitionAnalytics(db, adminUser, comp1.id, { sector: 'ALL' });
  const rep301Reloaded = afterNewImport.participants.find((p) => p.participantKey === rep301.participantKey)!;
  assert.equal(rep301Reloaded.targetQty, 10, 'Saved competition targets must survive new Excel imports');
  assert.equal(rep301Reloaded.soldStandardQty, 6.67, '10 * 0.667 must recalculate cleanly after update & new import');

  deleteCompetition(db, zeroComp.id);
  assert.equal(listCompetitions(db).length, 1);

  // =========================================================================
  // 18. Branch & Rep Deduplication, Consolidated Same-Name Multi-Code Branches,
  //     Supervisor Isolation, Leading Zeros, & Cross-Rep Diagnostics
  // =========================================================================
  db = createSeededTestDb();
  const dedupWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 500000],
      ['التوريد المركزي', 300000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000050', 'ال اس جى', 'ادارة المباشر', 'محمد مجدى', 'التوريد المباشر'],
      ['0064000051', 'سبينس', 'ادارة المباشر', 'محمد عبدالمحسن', 'التوريد المباشر'],
      ['0064000052', 'الشريف للجملة', 'ادارة المركزي', 'كمال رضا', 'التوريد المركزي'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      // Same branch name (`ال اس جى`) with TWO codes & leading zeros for rep 101385: one has sales, other has target
      ['التوريد المباشر', '0064001238', 'ال اس جى', '0064000050', 'ال اس جى', '101385', 'محمد منصور', 'محمد مجدى', 0],
      ['التوريد المباشر', '0064001383', 'ال اس جي', '0064000050', 'ال اس جى', '101385', 'محمد منصور', 'محمد مجدى', 50000],
      // Same branch name (`سبينس المنصورة`) with TWO codes where BOTH have target > 0 for rep 101385 -> must count as 1 unique branch!
      ['التوريد المباشر', '0064001266', 'سبينس المنصورة', '0064000051', 'سبينس', '101385', 'محمد منصور', 'محمد عبدالمحسن', 10000],
      ['التوريد المباشر', '0064001269', 'سبينس المنصوره', '0064000051', 'سبينس', '101385', 'محمد منصور', 'محمد عبدالمحسن', 20000],
      // Branch assigned to rep 103309 (`معاز محمود`), which another rep (103209) bills to in VF05N -> must NOT inflate 103209!
      ['التوريد المباشر', '0064000349', 'اسواق فتح الله', '0064000050', 'فتح الله', '103309', 'معاز محمود', 'محمد مجدى', 60000],
      // Same branch name (`الشريف للجملة`) under TWO DIFFERENT supervisors -> must NOT merge across supervisors!
      ['التوريد المركزي', '0064000044', 'الشريف للجملة', '0064000052', 'الشريف', '', '', 'احمد زينهم', 0],
      ['التوريد المركزي', '0064000463', 'الشريف للجمله', '0064000052', 'الشريف', '', '', 'كمال رضا', 0],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['101385', 'محمد منصور', 'التوريد المباشر', 'محمد مجدى', 0],
      ['103309', 'معاز محمود', 'التوريد المباشر', 'محمد مجدى', 0],
      ['103209', 'عمر خالد', 'التوريد المباشر', 'محمد عبدالمحسن', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(dedupWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      // Sales split across both `ال اس جى` codes:
      ['0064001238', '0064000050', '2026-11-22', '101385', 500, 40000],
      ['0064001383', '0064000050', '2026-11-22', '101385', 100, 15000],
      // Cross-rep supply: rep 103209 bills to rep 103309's branch `0064000349`
      ['0064000349', '0064000050', '2026-11-22', '103209', 0, 12000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    dedupWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      [46348, '0064000050', 'M1', '101385', 10, 600, 67000],
    ]),
    'Zsales_Price (2)'
  );

  const dedupReport = validateExcelBuffer(
    XLSX.write(dedupWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Dedup_Branches.xlsx'
  );
  assert.equal(dedupReport.canCommit, true, `Dedup workbook errors: ${JSON.stringify(dedupReport.errors)}`);
  commitValidatedImport(db, dedupReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const dedupBranchesRes = getBranchesAnalytics(db, adminUser, { source: 'VF05N' });
  // 7 raw rows -> `ال اس جى` (2->1) and `سبينس المنصورة` (2->1) consolidate -> 5 rows total!
  // `الشريف للجملة` (2 different supervisors) MUST stay 2 separate rows!
  assert.equal(dedupBranchesRes.branches.length, 5, 'Duplicate names under same rep/supervisor must consolidate; different supervisors must NOT merge');

  const lsg = dedupBranchesRes.branches.find((b) => b.branchName.includes('ال اس'))!;
  assert.ok(lsg.branchCode.includes('0064001238') && lsg.branchCode.includes('0064001383'), 'Leading zeros preserved on consolidated branch codes');
  assert.equal(lsg.sales, 55000, 'Sales across both `ال اس جى` codes must sum without duplication');
  assert.equal(lsg.tax, 600);
  assert.equal(lsg.target, 50000);

  const spinneysMans = dedupBranchesRes.branches.find((b) => b.branchName.includes('سبينس'))!;
  assert.equal(spinneysMans.target, 30000, 'Targets across merged codes sum once without duplication');

  const sharifRows = dedupBranchesRes.branches.filter((b) => b.branchName.includes('الشريف'));
  assert.equal(sharifRows.length, 2, 'Branches under distinct supervisors must never be merged');

  const dedupReps = getRepsAnalytics(db, adminUser, { source: 'VF05N' });
  const repMansour = dedupReps.find((r) => r.repCode === '101385')!;
  // 4 raw rows in Excel across 2 unique normalized branch names (`ال اس جى` + `سبينس المنصورة`), both with combined target > 0 -> branchCount === 2!
  assert.equal(repMansour.branchCount, 2, 'Rep 101385 must count exactly 2 unique branches despite 4 branch codes');
  assert.equal(repMansour.target, 80000); // 50,000 + 30,000

  const repOmar = dedupReps.find((r) => r.repCode === '103209')!;
  assert.equal(repOmar.branchCount, 0, 'Cross-rep invoice on 0064000349 must NOT inflate rep 103209 branchCount');

  assert.equal(dedupBranchesRes.diagnostics.totalTargetedAssignedBranches, 3); // 2 (101385) + 1 (103309)
  assert.equal(dedupBranchesRes.diagnostics.consolidatedDuplicateNameCount, 2);
  assert.ok(dedupBranchesRes.diagnostics.repDiscrepancies.some((d) => d.repCode === '103209' && d.extraCount === 1));

  // Verify exact parity between sum(getRepsAnalytics.branchCount) and getBranchesAnalytics.diagnostics.totalTargetedAssignedBranches
  const dedupRepsSum = dedupReps.reduce((acc, r) => acc + r.branchCount, 0);
  assert.equal(
    dedupRepsSum,
    dedupBranchesRes.diagnostics.totalTargetedAssignedBranches,
    'Sum of getRepsAnalytics branchCount must exactly match totalTargetedAssignedBranches'
  );
  // Even though rep 103209 had a cross-rep VF05N invoice (differenceCount === 1), Smart Audit must NOT falsely raise BRANCH_REP_COUNT_DIFF
  const dedupAudit = runSmartAudit(db, adminUser);
  assert.ok(
    !dedupAudit.findings.some((f) => f.code === 'BRANCH_REP_COUNT_DIFF'),
    'Smart Audit must not flag prevented cross-rep invoices when getBranchesAnalytics and getRepsAnalytics agree'
  );

  // Edge case: rep_code with leading zeros in branches vs sales_reps + empty vs 'غير محدد' supervisor + rep absent from sales_reps with 0 sales
  const edgeRepDb = createSeededTestDb();
  const edgeRepWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(edgeRepWb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(edgeRepWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 200000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(
    edgeRepWb,
    XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'], ['0010', 'سلسلة', 'ادارة', 'مشرف', 'التوريد المباشر']]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    edgeRepWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', '000901', 'فرع التوحيد', '0010', 'سلسلة', '00103309', 'معاز محمود', '', 25000],
      ['التوريد المباشر', '000902', 'فرع التوحيد', '0010', 'سلسلة', '103309', 'معاز محمود', 'غير محدد', 15000],
      // Rep '009999' is NOT in sales_reps and has 0 sales, yet has a targeted branch -> must still align between getBranchesAnalytics & getRepsAnalytics
      ['التوريد المباشر', '000903', 'فرع جديد', '0010', 'سلسلة', '009999', 'مندوب غير مدرج', 'مشرف', 30000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    edgeRepWb,
    XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['103309', 'معاز محمود', 'التوريد المباشر']]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(edgeRepWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ['M1', 'صنف', 'تجارى']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(edgeRepWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    edgeRepWb,
    XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'], ['000901', '0010', '2026-11-22', '103309', 140, 10000]]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    edgeRepWb,
    XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'], [46348, '0010', 'M1', '103309', 10, 140, 10000]]),
    'Zsales_Price (2)'
  );
  const edgeRepReport = validateExcelBuffer(XLSX.write(edgeRepWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Edge_Rep_Branches.xlsx');
  assert.equal(edgeRepReport.canCommit, true);
  commitValidatedImport(edgeRepDb, edgeRepReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  const edgeBranchesRes = getBranchesAnalytics(edgeRepDb, adminUser, { source: 'VF05N' });
  const edgeRepsRes = getRepsAnalytics(edgeRepDb, adminUser, { source: 'VF05N' });
  assert.equal(edgeBranchesRes.diagnostics.totalTargetedAssignedBranches, 2);
  assert.equal(edgeRepsRes.reduce((s, r) => s + r.branchCount, 0), 2);
  assert.equal(edgeRepsRes.find((r) => r.repCode === '103309')?.branchCount, 1);
  assert.equal(edgeRepsRes.find((r) => r.repCode === '103309')?.target, 40000);
  assert.equal(edgeRepsRes.find((r) => r.repCode === '009999')?.branchCount, 1);
  assert.equal(runSmartAudit(edgeRepDb, adminUser).findings.some((f) => f.code === 'BRANCH_REP_COUNT_DIFF'), false);

  // =========================================================================
  // 19. Unified Sector Sales & Tax Totals Across ALL Job Titles (`مندوب` / `مشرف` / `مدير قطاع`)
  //     Even when geographical chain supervisors in `departments_chains` sell ALL categories or omit a category-only supervisor!
  // =========================================================================
  db = createSeededTestDb();
  const unifiedWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 500000],
      ['التوريد المركزي', 500000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      // In Direct Supply, two chain supervisors divide CHAINS geographically while each chain sells ALL categories!
      ['0064000001', 'سلسلة الراية', 'محمد مجدى', 'محمد مجدى', 'التوريد المباشر'],
      ['0064000002', 'سلسلة سبينس', 'محمد عبدالمحسن', 'محمد عبدالمحسن', 'التوريد المباشر'],
      // In Central Supply, ONLY `كمال رضا` is listed on the chain (`أحمد سيد` is NOT listed on any chain!)
      ['0064000003', 'سلسلة كازيون', 'كمال رضا', 'كمال رضا', 'التوريد المركزي'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'الهدف', 'القطاع'],
      ['0064000101', 'فرع 1', 10000, 'التوريد المباشر'],
      ['0064000102', 'فرع 2', 10000, 'التوريد المركزي'],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['401', 'مندوب مباشر 1', 'التوريد المباشر', '', 0],
      ['402', 'مندوب مباشر 2', 'التوريد المباشر', '', 0],
      ['403', 'مندوب مركزي 1', 'التوريد المركزي', '', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['U-1', 'بسكويت', 'تجارى', 'بسكويت + حلويات', '', ''],
      ['U-2', 'كيك', 'تجارى', 'كيك + كرواسون', '', ''],
      ['U-3', 'قهوة', 'تجارى', 'مشروبات ساخنة', '', ''],
      ['U-4', 'متنوع', 'تجارى', 'متنوع', '', ''],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['0064000101', '0064000001', '2026-11-23', '401', 1100, 110000],
      ['0064000102', '0064000003', '2026-11-23', '403', 500, 50000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Direct Supply cross-chain sales: both `محمد مجدى` chain (0064000001) & `محمد عبدالمحسن` chain (0064000002) sell both categories!
      [46349, '0064000001', 'U-1', '401', 10, 400, 40000],
      [46349, '0064000002', 'U-1', '402', 5, 100, 10000], // U-1 total = 50,000 sales / 500 tax
      [46349, '0064000001', 'U-3', '401', 10, 200, 20000],
      [46349, '0064000002', 'U-3', '402', 15, 400, 40000], // U-3 total = 60,000 sales / 600 tax
      // Central Supply: all billed on `كمال رضا` chain (`0064000003`), split between `بسكويت + حلويات` (35k) and `مشروبات ساخنة` (15k)
      [46349, '0064000003', 'U-1', '403', 35, 350, 35000],
      [46349, '0064000003', 'U-3', '403', 15, 150, 15000],
    ]),
    'Zsales_Price (2)'
  );
  XLSX.utils.book_append_sheet(
    unifiedWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مدير قطاع', 'حازم السيد', 'بسكويت + حلويات', 0],
      ['التوريد المباشر', 'مدير قطاع', 'حازم السيد', 'كيك + كرواسون', 0],
      ['التوريد المباشر', 'مدير قطاع', 'محمد فؤاد', 'مشروبات ساخنة', 0],
      ['التوريد المباشر', 'مدير قطاع', 'محمد فؤاد', 'متنوع', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'محمد مجدى', 'بسكويت + حلويات', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'محمد مجدى', 'كيك + كرواسون', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'محمد عبدالمحسن', 'مشروبات ساخنة', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'محمد عبدالمحسن', 'متنوع', 0],
      ['التوريد المركزي', 'مدير قطاع', 'مصطفى مناع', 'بسكويت + حلويات', 0],
      ['التوريد المركزي', 'مدير قطاع', 'محمد الملا', 'مشروبات ساخنة', 0],
      ['التوريد المركزي', 'مشرف قطاع', 'كمال رضا', 'بسكويت + حلويات', 0],
      ['التوريد المركزي', 'مشرف قطاع', 'أحمد سيد', 'مشروبات ساخنة', 0],
      ['التوريد المركزي', 'مدير إدارة', 'رافت محمد', 'بسكويت + حلويات', 0],
      ['التوريد المركزي', 'مدير إدارة', 'رافت محمد', 'مشروبات ساخنة', 0],
    ]),
    'اهداف الفئات'
  );

  const unifiedReport = validateExcelBuffer(
    XLSX.write(unifiedWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Unified_Totals.xlsx'
  );
  assert.equal(unifiedReport.canCommit, true, `Unified workbook errors: ${JSON.stringify(unifiedReport.errors)}`);
  commitValidatedImport(db, unifiedReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const sumRows = (rows: Array<{ sales: number; tax: number }>) => ({
    sales: Number(rows.reduce((acc, r) => acc + r.sales, 0).toFixed(2)),
    tax: Number(rows.reduce((acc, r) => acc + r.tax, 0).toFixed(2)),
  });

  // Direct Supply: Rep === Supervisor === Sector Manager === (110,000 sales, 1,100 tax)
  for (const jt of ['مندوب مبيعات', 'مشرف قطاع', 'مدير قطاع'] as const) {
    const res = getItemCategoriesAnalytics(db, adminUser, {
      source: 'ZSALES',
      sector: 'التوريد المباشر',
      jobTitle: jt,
    });
    const tot = sumRows(res.rows);
    assert.equal(tot.sales, 110000, `Direct Supply sales under ${jt} must equal exact sector total 110,000`);
    assert.equal(tot.tax, 1100, `Direct Supply tax under ${jt} must equal exact sector total 1,100`);
  }

  // Verify Direct Supply Supervisors keep ONLY their assigned categories & capture 100% of cross-chain sales
  const directSupUnified = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    jobTitle: 'مشرف قطاع',
  });
  assert.equal(directSupUnified.rows.find((r) => r.employeeName === 'محمد مجدى' && r.categoryName === 'بسكويت + حلويات')!.sales, 50000);
  assert.equal(directSupUnified.rows.find((r) => r.employeeName === 'محمد مجدى' && r.categoryName === 'كيك + كرواسون')!.sales, 0);
  assert.equal(directSupUnified.rows.find((r) => r.employeeName === 'محمد عبدالمحسن' && r.categoryName === 'مشروبات ساخنة')!.sales, 60000);
  assert.equal(directSupUnified.rows.find((r) => r.employeeName === 'محمد عبدالمحسن' && r.categoryName === 'متنوع')!.sales, 0);

  // Central Supply: Rep === Supervisor === Sector Manager === Department Manager === (50,000 sales, 500 tax)
  for (const jt of ['مندوب مبيعات', 'مشرف قطاع', 'مدير قطاع', 'مدير إدارة'] as const) {
    const res = getItemCategoriesAnalytics(db, adminUser, {
      source: 'ZSALES',
      sector: 'التوريد المركزي',
      jobTitle: jt,
    });
    const tot = sumRows(res.rows);
    assert.equal(tot.sales, 50000, `Central Supply sales under ${jt} must equal exact sector total 50,000`);
    assert.equal(tot.tax, 500, `Central Supply tax under ${jt} must equal exact sector total 500`);
  }
  const centralSupUnified = getItemCategoriesAnalytics(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المركزي',
    jobTitle: 'مشرف قطاع',
  });
  assert.equal(centralSupUnified.rows.find((r) => r.employeeName === 'أحمد سيد' && r.categoryName === 'مشروبات ساخنة')!.sales, 15000);
  assert.equal(centralSupUnified.rows.find((r) => r.employeeName === 'كمال رضا' && r.categoryName === 'بسكويت + حلويات')!.sales, 35000);

  // 20. Verify 3-Role RBAC (admin, sector_manager, standard_user), sector-scoped target writes, Excel role parsing & SQLite migration
  const directMgrUser: UserProfile = {
    id: 10,
    username: 'direct.mgr',
    fullName: 'مدير التوريد المباشر',
    email: null,
    role: 'sector_manager',
    allowedSectors: ['التوريد المباشر'],
    isActive: true,
    createdAt: '2026-11-26T00:00:00Z',
  };
  const directStandardUser: UserProfile = {
    id: 11,
    username: 'direct.viewer',
    fullName: 'مستخدم التوريد المباشر',
    email: null,
    role: 'standard_user',
    allowedSectors: ['التوريد المباشر'],
    isActive: true,
    createdAt: '2026-11-26T00:00:00Z',
  };

  // Both sector_manager and standard_user only see their authorized sector in items analytics
  const mgrItemsView = getItemCategoriesAnalytics(db, directMgrUser, { source: 'ZSALES' });
  assert.ok(mgrItemsView.rows.length > 0);
  assert.ok(mgrItemsView.rows.every((r) => r.sectorName === 'التوريد المباشر'));

  const viewerItemsView = getItemCategoriesAnalytics(db, directStandardUser, { source: 'ZSALES' });
  assert.equal(viewerItemsView.rows.length, mgrItemsView.rows.length);

  // sector_manager CAN save targets inside their authorized sector
  saveItemCategoryTargets(
    db,
    [
      {
        sectorName: 'التوريد المباشر',
        jobTitle: 'مدير قطاع',
        employeeName: 'حازم السيد',
        categoryName: 'بسكويت + حلويات',
        targetValue: 75000,
      },
    ],
    directMgrUser
  );
  const afterMgrSave = getItemCategoriesAnalytics(db, directMgrUser, { source: 'ZSALES', jobTitle: 'مدير قطاع' });
  assert.equal(
    afterMgrSave.rows.find((r) => r.employeeName === 'حازم السيد' && r.categoryName === 'بسكويت + حلويات')?.target,
    75000
  );

  // sector_manager MUST be rejected (403 AuthorizationError) for sectors outside their scope
  assert.throws(
    () =>
      saveItemCategoryTargets(
        db,
        [
          {
            sectorName: 'التوريد المركزي',
            jobTitle: 'مدير قطاع',
            employeeName: 'مصطفى مناع',
            categoryName: 'بسكويت + حلويات',
            targetValue: 99999,
          },
        ],
        directMgrUser
      ),
    AuthorizationError
  );
  assert.throws(
    () =>
      saveItemCategoryTargets(
        db,
        [
          {
            sectorName: 'التوريد المباشر + الجيش + التوب ريتيل',
            jobTitle: 'مدير إدارة',
            employeeName: 'عبدالستار مصطفى',
            categoryName: 'بسكويت + حلويات',
            targetValue: 99999,
          },
        ],
        directMgrUser
      ),
    AuthorizationError
  );

  // standard_user MUST be rejected (403 AuthorizationError) from modifying targets even in their own sector
  assert.throws(
    () =>
      saveItemCategoryTargets(
        db,
        [
          {
            sectorName: 'التوريد المباشر',
            jobTitle: 'مدير قطاع',
            employeeName: 'حازم السيد',
            categoryName: 'بسكويت + حلويات',
            targetValue: 12345,
          },
        ],
        directStandardUser
      ),
    AuthorizationError
  );

  // Competition targets RBAC check
  const rbacComp = createCompetition(db, { id: 1 }, { name: 'مسابقة الصلاحيات', items: [{ itemCode: 'U-1', equivalentFactor: 1 }] });
  saveCompetitionTargets(db, rbacComp.id, [{ participantKey: 'REP::التوريد المباشر::401', targetQty: 150 }], directMgrUser);
  assert.throws(
    () =>
      saveCompetitionTargets(
        db,
        rbacComp.id,
        [{ participantKey: 'REP::التوريد المركزي::403', targetQty: 200 }],
        directMgrUser
      ),
    AuthorizationError
  );
  assert.throws(
    () =>
      saveCompetitionTargets(
        db,
        rbacComp.id,
        [{ participantKey: 'REP::التوريد المباشر::401', targetQty: 300 }],
        directStandardUser
      ),
    AuthorizationError
  );

  // Excel users sheet parses 3 roles accurately
  const rolesWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 1000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'], ['101', 'عميل', 'إدارة', 'التوريد المباشر']]), 'تعريف الادارات والقطاعات');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ['501', 'فرع', 'التوريد المباشر', 1000]]), 'تعريف الفروع و الاهداف');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب', 'التوريد المباشر']]), 'تعريف مندوبى البيع');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف'], ['M1', 'صنف']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(
    rolesWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'الدور', 'الصلاحيات'],
      ['sys.admin', 'مدير النظام', 'أدمن', 'الكل'],
      ['sec.mgr', 'مدير المباشر', 'مدير قطاع', 'التوريد المباشر'],
      ['std.view', 'مستخدم المباشر', 'مستخدم', 'التوريد المباشر'],
    ]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'Material', 'New Total Tax', 'New Growth Value BD&T'], ['501', '101', '2026-11-15', 'R1', 'M1', 14, 100]]), 'VF05N (2)');
  XLSX.utils.book_append_sheet(rolesWb, XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'], [46341, '101', 'M1', 'R1', 1, 14, 100]]), 'Zsales_Price (2)');
  const rolesReport = validateExcelBuffer(XLSX.write(rolesWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Roles_Test.xlsx');
  assert.equal(rolesReport.usersFound.find((u) => u.username === 'sys.admin')?.role, 'admin');
  assert.equal(rolesReport.usersFound.find((u) => u.username === 'sec.mgr')?.role, 'sector_manager');
  assert.equal(rolesReport.usersFound.find((u) => u.username === 'std.view')?.role, 'standard_user');

  // Legacy SQLite database with CHECK(role IN ('admin', 'sector_user')) migrates cleanly via initDatabase
  const tmpDbPath = path.join(os.tmpdir(), `rbac_migrate_${Date.now()}.db`);
  try {
    const legacyDb = new Database(tmpDbPath);
    legacyDb.exec(`
      CREATE TABLE users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        full_name TEXT NOT NULL,
        email TEXT,
        role TEXT NOT NULL CHECK(role IN ('admin', 'sector_user')),
        allowed_sectors TEXT NOT NULL DEFAULT '[]',
        password_hash TEXT NOT NULL,
        must_change_password INTEGER NOT NULL DEFAULT 0,
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
      );
      INSERT INTO users (username, full_name, role, allowed_sectors, password_hash, created_at)
      VALUES
        ('old.admin', 'Old Admin', 'admin', '[]', 'salt:hash', '2026-11-01T00:00:00Z'),
        ('old.user', 'Old Sector User', 'sector_user', '["التوريد المباشر"]', 'salt:hash', '2026-11-01T00:00:00Z');
    `);
    legacyDb.close();

    const migratedDb = initDatabase(tmpDbPath);
    const oldAdminRow = migratedDb.prepare(`SELECT role FROM users WHERE username = 'old.admin'`).get() as { role: string };
    const oldUserRow = migratedDb.prepare(`SELECT role FROM users WHERE username = 'old.user'`).get() as { role: string };
    assert.equal(oldAdminRow.role, 'admin');
    assert.equal(oldUserRow.role, 'standard_user');
    migratedDb
      .prepare(
        `INSERT INTO users (username, full_name, role, allowed_sectors, password_hash, created_at)
         VALUES ('new.mgr', 'Sector Manager', 'sector_manager', '["التوريد المباشر"]', 'salt:hash', '2026-11-26T00:00:00Z')`
      )
      .run();
    migratedDb.close();
  } finally {
    if (fs.existsSync(tmpDbPath)) fs.unlinkSync(tmpDbPath);
  }

  // =========================================================================
  // 21. Competitions Class A Split (`صناعى` / `تجارى`), Sector-Manager Category
  //     Isolation in المباشر/المركزي vs Full-Sector in الجيش/التوب ريتيل,
  //     Dual Targets Persistence, & Department Manager Rollup
  // =========================================================================
  assert.equal(classifyClassA('صناعى'), 'industrial');
  assert.equal(classifyClassA('صناعي'), 'industrial');
  assert.equal(classifyClassA('أصناف صناعية'), 'industrial');
  assert.equal(classifyClassA('تجارى'), 'commercial');
  assert.equal(classifyClassA('تجاري'), 'commercial');
  assert.equal(classifyClassA('أصناف تجارية'), 'commercial');
  assert.equal(classifyClassA(''), 'other');

  db = createSeededTestDb();
  const classAWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
      ['S3', 'الجيش'],
      ['S4', 'التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 1000],
      ['التوريد المركزي', 1000],
      ['الجيش', 1000],
      ['التوب ريتيل', 1000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['C1', 'سلسلة المباشر', 'ادارة المباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ['C2', 'سلسلة المركزي', 'ادارة المركزي', 'مشرف مركزي', 'التوريد المركزي'],
      ['C3', 'سلسلة الجيش', 'ادارة الجيش', 'مشرف جيش', 'الجيش'],
      ['C4', 'سلسلة التوب', 'ادارة التوب', 'مشرف توب', 'التوب ريتيل'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'الهدف', 'القطاع'],
      ['B1', 'فرع مباشر', 1000, 'التوريد المباشر'],
      ['B2', 'فرع مركزي', 1000, 'التوريد المركزي'],
      ['B3', 'فرع جيش', 1000, 'الجيش'],
      ['B4', 'فرع توب', 1000, 'التوب ريتيل'],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['R-D', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 0],
      ['R-C', 'مندوب مركزي', 'التوريد المركزي', 'مشرف مركزي', 0],
      ['R-A', 'مندوب جيش', 'الجيش', 'مشرف جيش', 0],
      ['R-T', 'مندوب توب', 'التوب ريتيل', 'مشرف توب', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['IND-1', 'دقيق صناعى 50ك', 'صناعى', 'بسكويت + حلويات', 'جيش صناعى', 'توب صناعى'],
      ['COM-1', 'بسكويت تجارى', 'تجاري', 'بسكويت + حلويات', 'جيش تجارى', 'توب تجارى'],
      ['IND-2', 'خامات كيك صناعى', 'صناعي', 'كيك + كرواسون', 'جيش صناعى', 'توب صناعى'],
      ['COM-2', 'قهوة تجارى', 'تجارى', 'مشروبات ساخنة', 'جيش تجارى', 'توب تجارى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['B1', 'C1', '2026-11-22', 'R-D', 100, 1000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Direct supply: IND-1 (بسكويت + حلويات, 10 * 0.5 = 5), COM-1 (بسكويت + حلويات, 12 * 1 = 12), IND-2 (كيك + كرواسون, 6 * 1 = 6)
      [46348, 'C1', 'IND-1', 'R-D', 10, 0, 100],
      [46348, 'C1', 'COM-1', 'R-D', 12, 0, 120],
      [46348, 'C1', 'IND-2', 'R-D', 6, 0, 60],
      // Central supply: COM-2 (مشروبات ساخنة, 20 * 0.25 = 5), IND-1 (بسكويت + حلويات, 4 * 0.5 = 2)
      [46348, 'C2', 'COM-2', 'R-C', 20, 0, 200],
      [46348, 'C2', 'IND-1', 'R-C', 4, 0, 40],
      // Army: IND-1 (8 * 0.5 = 4), COM-2 (10 * 0.25 = 2.5)
      [46348, 'C3', 'IND-1', 'R-A', 8, 0, 80],
      [46348, 'C3', 'COM-2', 'R-A', 10, 0, 100],
      // Top Retail: IND-2 (3 * 1 = 3), COM-1 (9 * 1 = 9)
      [46348, 'C4', 'IND-2', 'R-T', 3, 0, 30],
      [46348, 'C4', 'COM-1', 'R-T', 9, 0, 90],
    ]),
    'Zsales_Price (2)'
  );
  XLSX.utils.book_append_sheet(
    classAWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مدير قطاع', 'حازم السيد', 'بسكويت + حلويات', 0],
      ['التوريد المباشر', 'مدير قطاع', 'محمد فؤاد', 'كيك + كرواسون', 0],
      ['التوريد المركزي', 'مدير قطاع', 'مصطفى مناع', 'بسكويت + حلويات', 0],
      ['التوريد المركزي', 'مدير قطاع', 'محمد الملا', 'مشروبات ساخنة', 0],
      ['الجيش', 'مدير قطاع', 'قائد الجيش', 'جيش صناعى', 0],
      ['الجيش', 'مدير قطاع', 'قائد الجيش', 'جيش تجارى', 0],
      ['التوب ريتيل', 'مدير قطاع', 'مدير التوب', 'توب صناعى', 0],
      ['التوب ريتيل', 'مدير قطاع', 'مدير التوب', 'توب تجارى', 0],
      ['التوريد المركزي', 'مدير إدارة', 'رأفت محمد', 'بسكويت + حلويات', 0],
      ['التوريد المركزي', 'مدير إدارة', 'رأفت محمد', 'مشروبات ساخنة', 0],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'بسكويت + حلويات', 0],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'كيك + كرواسون', 0],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير ادارة', 'عبد الستار مصطفي', 'مشروبات ساخنة', 0],
    ]),
    'اهداف الفئات'
  );

  const classAReport = validateExcelBuffer(
    XLSX.write(classAWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'ClassA_Competitions.xlsx'
  );
  assert.equal(classAReport.canCommit, true);
  commitValidatedImport(db, classAReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const classAComp = createCompetition(
    db,
    { id: 1 },
    {
      name: 'مسابقة التصنيف A',
      items: [
        { itemCode: 'IND-1', itemName: 'دقيق صناعى 50ك', equivalentFactor: 0.5 },
        { itemCode: 'COM-1', itemName: 'بسكويت تجارى', equivalentFactor: 1 },
        { itemCode: 'IND-2', itemName: 'خامات كيك صناعى', equivalentFactor: 1 },
        { itemCode: 'COM-2', itemName: 'قهوة تجارى', equivalentFactor: 0.25 },
      ],
    }
  );

  const caRes1 = getCompetitionAnalytics(db, adminUser, classAComp.id, { sector: 'ALL' });

  // Sales Reps: full industrial & commercial split
  const repD = caRes1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === 'R-D')!;
  assert.equal(repD.industrialSoldQty, 11); // IND-1 (5) + IND-2 (6)
  assert.equal(repD.commercialSoldQty, 12); // COM-1 (12)
  assert.equal(repD.industrialAchievementPct, null); // 0 target -> null, never NaN
  assert.equal(repD.commercialAchievementPct, null);

  const repC = caRes1.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === 'R-C')!;
  assert.equal(repC.industrialSoldQty, 2); // IND-1 (2)
  assert.equal(repC.commercialSoldQty, 5); // COM-2 (5)

  // Sector Managers in التوريد المباشر: حازم السيد = «صناعي» only, محمد فؤاد = «تجاري» only (item definitions)
  const hazem = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'حازم السيد')!;
  const fouad = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'محمد فؤاد')!;
  assert.deepEqual(hazem.assignedCategories, []);
  assert.equal(hazem.industrialSoldQty, 11); // IND-1 (5) + IND-2 (6)
  assert.equal(hazem.commercialSoldQty, 0);
  assert.deepEqual(fouad.assignedCategories, []);
  assert.equal(fouad.industrialSoldQty, 0);
  assert.equal(fouad.commercialSoldQty, 12); // COM-1 (12)

  // Sector Managers in التوريد المركزي: scoped strictly to their assigned categories!
  const mostafaManna = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'مصطفى مناع')!;
  const mulla = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'محمد الملا')!;
  assert.equal(mostafaManna.industrialSoldQty, 2); // IND-1
  assert.equal(mostafaManna.commercialSoldQty, 0);
  assert.equal(mulla.industrialSoldQty, 0);
  assert.equal(mulla.commercialSoldQty, 5); // COM-2

  // Sector Managers in الجيش & التوب ريتيل: scoped to their assigned categories in category_targets
  const armySecMgrCA = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'قائد الجيش')!;
  const topSecMgrCA = caRes1.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'مدير التوب')!;
  assert.deepEqual(armySecMgrCA.assignedCategories, ['جيش صناعى', 'جيش تجارى']);
  assert.equal(armySecMgrCA.industrialSoldQty, 4);
  assert.equal(armySecMgrCA.commercialSoldQty, 2.5);
  assert.deepEqual(topSecMgrCA.assignedCategories, ['توب صناعى', 'توب تجارى']);
  assert.equal(topSecMgrCA.industrialSoldQty, 3);
  assert.equal(topSecMgrCA.commercialSoldQty, 9);

  // Department Managers: full scope split into industrial & commercial
  const abdelCA = caRes1.participants.find((p) => p.roleKind === 'department_manager' && p.employeeName.includes('عبد'))!;
  const rafatCA = caRes1.participants.find(
    (p) => p.roleKind === 'department_manager' && (p.employeeName.includes('رافت') || p.employeeName.includes('رأفت'))
  )!;
  assert.equal(abdelCA.industrialSoldQty, 18); // 11 Direct + 4 Army + 3 TopRetail
  assert.equal(abdelCA.commercialSoldQty, 23.5); // 12 Direct + 2.5 Army + 9 TopRetail
  assert.equal(rafatCA.industrialSoldQty, 2);
  assert.equal(rafatCA.commercialSoldQty, 5);

  // Save dual Industrial + Commercial targets directly -> check DB persistence, % calc, & مدير إدارة rollup!
  saveCompetitionTargets(db, classAComp.id, [
    { participantKey: hazem.participantKey, industrialTargetQty: 22, commercialTargetQty: 0 },
    { participantKey: fouad.participantKey, industrialTargetQty: 0, commercialTargetQty: 24 },
    { participantKey: armySecMgrCA.participantKey, industrialTargetQty: 8, commercialTargetQty: 5 },
    { participantKey: topSecMgrCA.participantKey, industrialTargetQty: 6, commercialTargetQty: 18 },
    { participantKey: repC.participantKey, industrialTargetQty: 4, commercialTargetQty: 10 },
  ]);

  const caResAfter = getCompetitionAnalytics(db, adminUser, classAComp.id, { sector: 'ALL' });
  const hazemAfter = caResAfter.participants.find((p) => p.participantKey === hazem.participantKey)!;
  assert.equal(hazemAfter.industrialTargetQty, 22);
  assert.equal(hazemAfter.commercialTargetQty, 0);
  assert.equal(hazemAfter.industrialAchievementPct, 50); // 11 / 22
  assert.equal(hazemAfter.commercialAchievementPct, null); // 0 target -> null (division-by-zero protected)

  const fouadAfter = caResAfter.participants.find((p) => p.participantKey === fouad.participantKey)!;
  assert.equal(fouadAfter.industrialAchievementPct, null);
  assert.equal(fouadAfter.commercialAchievementPct, 50); // 12 / 24

  const abdelAfter = caResAfter.participants.find((p) => p.participantKey === abdelCA.participantKey)!;
  assert.equal(abdelAfter.industrialTargetQty, 36); // Direct (22+0) + Army (8) + Top (6)
  assert.equal(abdelAfter.commercialTargetQty, 47); // Direct (0+24) + Army (5) + Top (18)
  assert.equal(abdelAfter.industrialAchievementPct, 50); // 18 / 36
  assert.equal(abdelAfter.commercialAchievementPct, 50); // 23.5 / 47

  const rafatAfter = caResAfter.participants.find((p) => p.participantKey === rafatCA.participantKey)!;
  assert.equal(rafatAfter.industrialTargetQty, 4); // repC industrial target
  assert.equal(rafatAfter.commercialTargetQty, 10); // repC commercial target
  assert.equal(rafatAfter.industrialAchievementPct, 50); // 2 / 4
  assert.equal(rafatAfter.commercialAchievementPct, 50); // 5 / 10

  // Verify summary totals across visible sectors
  assert.equal(caResAfter.summary.totalIndustrialSoldQty, 20); // 18 + 2
  assert.equal(caResAfter.summary.totalCommercialSoldQty, 28.5); // 23.5 + 5
  assert.equal(caResAfter.summary.totalIndustrialTargetQty, 40); // 36 + 4
  assert.equal(caResAfter.summary.totalCommercialTargetQty, 57); // 47 + 10
  assert.equal(caResAfter.summary.industrialAchievementPct, 50);
  assert.equal(caResAfter.summary.commercialAchievementPct, 50);

  // Verify dual competition targets survive a new Excel import
  const classAReimport = validateExcelBuffer(
    XLSX.write(classAWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'ClassA_Competitions_Reimport.xlsx'
  );
  commitValidatedImport(db, classAReimport.validationToken, { id: 1, fullName: 'مدير النظام' });
  const caResReloaded = getCompetitionAnalytics(db, adminUser, classAComp.id, { sector: 'ALL' });
  assert.equal(
    caResReloaded.participants.find((p) => p.participantKey === hazem.participantKey)!.industrialTargetQty,
    22
  );
  assert.equal(
    caResReloaded.participants.find((p) => p.participantKey === hazem.participantKey)!.commercialTargetQty,
    0
  );

  // =========================================================================
  // 22. Smart Auditor (`المراجع الذكي`): Runtime Error Monitor, System Audit,
  //     Safe Auto-Fix with Backup Snapshot, and Exact Rollback Restoration
  // =========================================================================
  // Ensure at least one active admin exists in `users` for RBAC check
  db.prepare(
    `INSERT OR IGNORE INTO users (username, full_name, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
     VALUES ('smart_admin', 'مدير المراجعة', 'admin', ?, 'hash', 0, 1, ?)`
  ).run(JSON.stringify(['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش']), new Date().toISOString());

  // 22a. Clean audit pass check (no runtime errors, no numeric corruption, RBAC probes pass)
  const cleanAudit = runSmartAudit(db, adminUser);
  assert.ok(cleanAudit.checksExecuted.find((c) => c.key === 'numeric_integrity')!.passed);
  assert.ok(cleanAudit.checksExecuted.find((c) => c.key === 'rbac_permissions')!.passed);
  assert.ok(cleanAudit.checksExecuted.find((c) => c.key === 'runtime_errors')!.passed);

  // 22b. Runtime error capture & 60s deduplication + readyPrompt generation
  const errLog1 = recordRuntimeError(
    db,
    { id: 1, username: 'smart_admin' },
    {
      kind: 'runtime_error',
      tabName: 'مسابقات',
      message: 'Maximum update depth exceeded inside CompetitionsView',
      stack: 'Error: Maximum update depth exceeded\n  at CompetitionsView (CompetitionsView.tsx:120)',
    }
  );
  const errLogDup = recordRuntimeError(
    db,
    { id: 1, username: 'smart_admin' },
    {
      kind: 'runtime_error',
      tabName: 'مسابقات',
      message: 'Maximum update depth exceeded inside CompetitionsView',
      stack: 'Error: Maximum update depth exceeded\n  at CompetitionsView (CompetitionsView.tsx:120)',
    }
  );
  assert.equal(errLogDup.id, errLog1.id, 'Identical errors within 60s must deduplicate');

  const auditWithErr = runSmartAudit(db, adminUser);
  const runtimeFinding = auditWithErr.findings.find((f) => f.id === `RUNTIME_ERR_${errLog1.id}`)!;
  assert.ok(runtimeFinding, 'Runtime error finding must surface in Admin Smart Audit');
  assert.equal(runtimeFinding.severity, 'critical');
  assert.ok(runtimeFinding.readyPrompt && runtimeFinding.readyPrompt.includes('مسابقات'));

  // 22c. Inject negative/non-finite target, duplicate branch row, and competition total desync -> detect -> autofix -> rollback
  db.prepare(`INSERT INTO item_category_targets (target_key, sector_name, job_title, employee_name, category_name, target_value, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)`)
    .run('bad::key::1', 'التوريد المباشر', 'مندوب مبيعات', 'اختبار', 'بسكويت + حلويات', -500, new Date().toISOString());

  const activeBatchRow = db.prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`).get() as { id: number };
  const sampleBranch = db.prepare(`SELECT * FROM branches WHERE batch_id = ? LIMIT 1`).get(activeBatchRow.id) as {
    batch_id: number;
    branch_code: string;
    branch_name: string;
    sector_name: string;
    branch_target: number;
    chain_code: string | null;
    chain_name: string;
    rep_code: string | null;
    rep_name: string;
    supervisor_name: string;
  };
  db.prepare(
    `INSERT INTO branches (batch_id, branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  ).run(
    sampleBranch.batch_id,
    sampleBranch.branch_code,
    sampleBranch.branch_name,
    sampleBranch.sector_name,
    250,
    sampleBranch.chain_code,
    sampleBranch.chain_name,
    sampleBranch.rep_code,
    sampleBranch.rep_name,
    sampleBranch.supervisor_name
  );
  const countBranchesBeforeFix = (db.prepare(`SELECT COUNT(*) AS cnt FROM branches WHERE batch_id = ?`).get(activeBatchRow.id) as { cnt: number }).cnt;

  db.prepare(`UPDATE competition_targets SET target_qty = 999 WHERE competition_id = ? AND industrial_target_qty > 0`).run(classAComp.id);

  const dirtyAudit = runSmartAudit(db, adminUser);
  assert.ok(dirtyAudit.findings.some((f) => f.code === 'NUM_DB_NON_FINITE'), 'Must detect negative/non-finite DB numeric values');
  assert.ok(dirtyAudit.findings.some((f) => f.code === 'DUP_BRANCH_ROWS'), 'Must detect duplicate branch codes');
  assert.ok(dirtyAudit.findings.some((f) => f.code === 'COMP_TARGET_TOTAL_DESYNC'), 'Must detect desynced competition target totals');

  const fixNumRes = executeAutoFix(db, adminUser, 'FIX_NON_FINITE_NUMBERS', 'NUM_DB_NON_FINITE');
  assert.ok(fixNumRes.backupId > 0);
  const fixedTargetRow = db.prepare(`SELECT target_value FROM item_category_targets WHERE target_key = 'bad::key::1'`).get() as { target_value: number };
  assert.equal(fixedTargetRow.target_value, 0, 'Negative target must be sanitized to 0');

  const fixDupBrRes = executeAutoFix(db, adminUser, 'FIX_DUPLICATE_BRANCH_RECORDS', 'DUP_BRANCH_ROWS');
  const countBranchesAfterFix = (db.prepare(`SELECT COUNT(*) AS cnt FROM branches WHERE batch_id = ?`).get(activeBatchRow.id) as { cnt: number }).cnt;
  assert.equal(countBranchesAfterFix, countBranchesBeforeFix - 1, 'Duplicate branch row must be merged & removed');
  assert.ok(!fixDupBrRes.report.findings.some((f) => f.code === 'DUP_BRANCH_ROWS'));

  const fixCompSync = executeAutoFix(db, adminUser, 'FIX_SYNC_COMPETITION_TARGET_TOTALS', 'COMP_TARGET_TOTAL_DESYNC');
  assert.ok(!fixCompSync.report.findings.some((f) => f.code === 'COMP_TARGET_TOTAL_DESYNC'));

  const fixErrArchive = executeAutoFix(db, adminUser, 'FIX_RESOLVE_RUNTIME_ERRORS', 'RUNTIME_ERR_ARCHIVE');
  assert.equal(fixErrArchive.report.runtimeErrors.length, 0);

  // Verify Rollback restores exact pre-fix state
  const rollbackNum = rollbackAutoFix(db, adminUser, fixNumRes.backupId);
  const restoredTargetRow = db.prepare(`SELECT target_value FROM item_category_targets WHERE target_key = 'bad::key::1'`).get() as { target_value: number };
  assert.equal(restoredTargetRow.target_value, -500, 'Rollback must restore exact pre-fix numeric snapshot');
  assert.ok(rollbackNum.report.backups.find((b) => b.id === fixNumRes.backupId)!.restoredAt !== null);

  const rollbackDupBr = rollbackAutoFix(db, adminUser, fixDupBrRes.backupId);
  const countBranchesAfterRollback = (db.prepare(`SELECT COUNT(*) AS cnt FROM branches WHERE batch_id = ?`).get(activeBatchRow.id) as { cnt: number }).cnt;
  assert.equal(countBranchesAfterRollback, countBranchesBeforeFix, 'Rollback must restore exact pre-fix branch rows');
  assert.ok(rollbackDupBr.report.findings.some((f) => f.code === 'DUP_BRANCH_ROWS'));

  // =========================================================================
  // 23. Temporary Password, Mandatory First-Login Change & Admin Reset + Supabase SQL Verification
  // =========================================================================
  const tempPw1 = 'TempPass#2026';
  const permPw = 'MyNewSecurePass#99';
  const tempPw2 = 'ResetTemp#7788';

  const insertTempRes = db
    .prepare(
      `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
       VALUES (?, ?, ?, 'sector_manager', ?, ?, 1, 1, ?)`
    )
    .run(
      'first_login_user',
      'موظف أول دخول',
      'first@company.com',
      JSON.stringify(['التوريد المباشر']),
      hashPassword(tempPw1),
      new Date().toISOString()
    );
  const createdTempRow = db.prepare(`SELECT * FROM users WHERE id = ?`).get(Number(insertTempRes.lastInsertRowid)) as DbUserRow;
  const createdProfile = mapDbUserToProfile(createdTempRow);
  assert.equal(createdProfile.mustChangePassword, true, 'Newly created user with temp password must require password change');
  assert.equal(verifyPassword(tempPw1, createdTempRow.password_hash), true);

  // User completes mandatory password change -> hash updates and must_change_password becomes 0
  db.prepare(`UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?`).run(
    hashPassword(permPw),
    createdProfile.id
  );
  const changedRow = db.prepare(`SELECT * FROM users WHERE id = ?`).get(createdProfile.id) as DbUserRow;
  const changedProfile = mapDbUserToProfile(changedRow);
  assert.equal(changedProfile.mustChangePassword, false, 'Completing first-login change must clear mustChangePassword');
  assert.equal(verifyPassword(tempPw1, changedRow.password_hash), false, 'Temporary password must no longer match');
  assert.equal(verifyPassword(permPw, changedRow.password_hash), true, 'New permanent password must match');

  // Admin resets password -> new temp hash saved and must_change_password becomes 1 again
  db.prepare(`UPDATE users SET password_hash = ?, must_change_password = 1 WHERE id = ?`).run(
    hashPassword(tempPw2),
    createdProfile.id
  );
  const resetRow = db.prepare(`SELECT * FROM users WHERE id = ?`).get(createdProfile.id) as DbUserRow;
  const resetProfile = mapDbUserToProfile(resetRow);
  assert.equal(resetProfile.mustChangePassword, true, 'Admin password reset must re-enable mustChangePassword');
  assert.equal(verifyPassword(tempPw2, resetRow.password_hash), true);
  assert.equal(verifyPassword(permPw, resetRow.password_hash), false);

  // Verify embedded Supabase SQL schema defines required tables, billing_date index (without sales_period), unique indexes & must_change_password flag
  for (const tbl of ['app_users', 'import_batches', 'sectors', 'branches', 'sales_records', 'item_category_targets', 'competitions', 'competition_targets']) {
    assert.ok(SUPABASE_SCHEMA_SQL.includes(`CREATE TABLE IF NOT EXISTS public.${tbl}`), `Supabase schema must define ${tbl}`);
  }
  assert.ok(SUPABASE_SCHEMA_SQL.includes('must_change_password BOOLEAN NOT NULL DEFAULT TRUE'));
  assert.ok(!SUPABASE_SCHEMA_SQL.includes('sales_period'), 'Supabase schema must NOT reference sales_period');
  for (const idx of [
    'uq_sectors_name',
    'uq_departments_chains_code',
    'uq_branches_code',
    'uq_sales_reps_code',
    'uq_items_code',
    'uq_category_targets_key',
    'idx_sales_billing_date',
  ]) {
    assert.ok(SUPABASE_SCHEMA_SQL.includes(idx), `Supabase schema must define index ${idx}`);
  }

  // =========================================================================
  // 24. Incremental Master Data Upsert (No Duplicates) & Monthly Sales
  //     Partitioning (Replace Matching Month Only, Preserve Other Months)
  // =========================================================================
  const incDb = createSeededTestDb();

  // Assert local SQLite sales_records table does NOT contain a sales_period column
  const sqliteSalesCols = incDb.prepare(`PRAGMA table_info(sales_records)`).all() as Array<{ name: string }>;
  assert.ok(!sqliteSalesCols.some((c) => c.name === 'sales_period'), 'Local sales_records must NOT contain sales_period');

  const buildMonthlyWb = (opts: {
    branches: Array<[string, string, string, number]>;
    items: Array<[string, string, string]>;
    vfRows: Array<[string, string, string | number, string, string, number, number]>;
    zsRows: Array<[string | number, string, string, string, number, number, number]>;
  }) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر']]), 'القطاعات');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 1000000]]), 'اهداف القطاعات');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['001001', 'سلسلة المباشر', 'ادارة المباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'], ...opts.branches]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع'], ['R1', 'مندوب أول', 'التوريد المباشر']]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف', 'التصنيف A'], ...opts.items]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');

    const vfHeader = ['Sold-to Party', 'Payer', 'Billing Date', 'Material', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([vfHeader, ...opts.vfRows]), 'VF05N (2)');

    const zsHeader = ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([zsHeader, ...opts.zsRows]), 'Zsales_Price (2)');

    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  // Upload 1: October 2026 (`2026-10`), 2 branches (`000501`, `000502`), 2 items (`ITM-1`, `ITM-2`)
  const octBuf = buildMonthlyWb({
    branches: [
      ['000501', 'فرع أكتوبر الأول', 'التوريد المباشر', 100000],
      ['000502', 'فرع أكتوبر الثاني', 'التوريد المباشر', 50000],
    ],
    items: [
      ['ITM-1', 'صنف قديم 1', 'تجارى'],
      ['ITM-2', 'صنف قديم 2', 'صناعى'],
    ],
    vfRows: [
      ['000501', '001001', '2026-10-12', 'ITM-1', 'R1', 140, 10000],
      ['000502', '001001', '20.10.2026', 'ITM-2', 'R1', 70, 5000],
    ],
    zsRows: [
      ['12.10.2026', '001001', 'ITM-1', 'R1', 10, 140, 10000],
      ['2026-10-20', '001001', 'ITM-2', 'R1', 5, 70, 5000],
    ],
  });

  const octReport = validateExcelBuffer(octBuf, 'Oct_2026.xlsx', getActiveSalesPeriods(incDb));
  assert.equal(octReport.canCommit, true);
  assert.equal(octReport.periodsDetected?.length, 1);
  assert.equal(octReport.periodsDetected?.[0].period, '2026-10');
  assert.equal(octReport.periodsDetected?.[0].action, 'add');
  const octBatch = commitValidatedImport(incDb, octReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  assert.equal(octBatch.vf05nSalesTotal, 15000);
  assert.deepEqual(getActiveSalesPeriods(incDb), ['2026-10']);

  // Upload 2: November 2026 (`2026-11`, extracted from Billing Date in VF05N (2) & Billing Dt. serial/string in Zsales_Price (2)),
  //           updates existing branch `000501` (name & target), adds new branch `000503` (omits `000502`),
  //           updates item `ITM-1`, adds item `ITM-3` -> MUST NOT duplicate `000501` or `ITM-1` and MUST preserve `2026-10`!
  const novBuf = buildMonthlyWb({
    branches: [
      ['000501', 'فرع محدث اسمياً', 'التوريد المباشر', 120000],
      ['000503', 'فرع نوفمبر الجديد', 'التوريد المباشر', 80000],
    ],
    items: [
      ['ITM-1', 'صنف محدث 1', 'تجارى'],
      ['ITM-3', 'صنف جديد 3', 'صناعى'],
    ],
    vfRows: [['000503', '001001', '15/11/2026', 'ITM-3', 'R1', 280, 20000]],
    zsRows: [[46341, '001001', 'ITM-3', 'R1', 20, 280, 20000]],
  });

  const novReport = validateExcelBuffer(novBuf, 'Nov_2026.xlsx', getActiveSalesPeriods(incDb));
  assert.equal(novReport.canCommit, true);
  assert.equal(novReport.periodsDetected?.[0].period, '2026-11');
  assert.equal(novReport.periodsDetected?.[0].action, 'add', '2026-11 is a brand new month so action must be add');
  const novBatch = commitValidatedImport(incDb, novReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Verify cumulative sales = Oct (15,000) + Nov (20,000) = 35,000 across BOTH VF05N and ZSALES!
  assert.equal(novBatch.vf05nSalesTotal, 35000, 'Cumulative VF05N sales must combine Oct + Nov');
  assert.equal(novBatch.zsalesSalesTotal, 35000, 'Cumulative ZSALES sales must combine Oct + Nov');
  assert.deepEqual(getActiveSalesPeriods(incDb).sort(), ['2026-10', '2026-11']);

  const afterNovDash = getDashboardSummary(incDb, adminUser, { source: 'VF05N' });
  assert.equal(afterNovDash.kpis.privateMarketsSales, 35000);
  const octOnlyDash = getDashboardSummary(incDb, adminUser, { source: 'VF05N', startDate: '2026-10-01', endDate: '2026-10-31' });
  assert.equal(octOnlyDash.kpis.privateMarketsSales, 15000, 'October sales must remain untouched when November is added');
  const novOnlyDash = getDashboardSummary(incDb, adminUser, { source: 'VF05N', startDate: '2026-11-01', endDate: '2026-11-30' });
  assert.equal(novOnlyDash.kpis.privateMarketsSales, 20000, 'November synthesized billing date 2026-11-01 must filter cleanly');

  // Verify Master Data Upsert: NO duplicate branches or items, updated fields reflected, unmentioned prior rows kept
  const mergedBranchesDb = incDb
    .prepare(`SELECT branch_code, branch_name, branch_target FROM branches WHERE batch_id = ? ORDER BY branch_code`)
    .all(novBatch.id) as Array<{ branch_code: string; branch_name: string; branch_target: number }>;
  assert.equal(mergedBranchesDb.length, 3, 'Master Upsert must contain 3 unique branches (000501 updated, 000502 kept, 000503 added)');
  assert.equal(mergedBranchesDb.find((b) => b.branch_code === '000501')!.branch_name, 'فرع محدث اسمياً');
  assert.equal(mergedBranchesDb.find((b) => b.branch_code === '000501')!.branch_target, 120000);
  assert.equal(mergedBranchesDb.find((b) => b.branch_code === '000502')!.branch_name, 'فرع أكتوبر الثاني');
  assert.equal(mergedBranchesDb.find((b) => b.branch_code === '000503')!.branch_name, 'فرع نوفمبر الجديد');

  const mergedItemsDb = incDb
    .prepare(`SELECT item_code, item_name FROM items WHERE batch_id = ? ORDER BY item_code`)
    .all(novBatch.id) as Array<{ item_code: string; item_name: string }>;
  assert.equal(mergedItemsDb.length, 3, 'Master Upsert must contain 3 unique items without duplicates');
  assert.equal(mergedItemsDb.find((i) => i.item_code === 'ITM-1')!.item_name, 'صنف محدث 1');

  // Upload 3: Corrected November 2026 (`2026-11`) -> MUST replace ONLY `2026-11` (20,000 -> 25,000) and preserve `2026-10` (15,000)!
  const novFixBuf = buildMonthlyWb({
    branches: [['000503', 'فرع نوفمبر الجديد', 'التوريد المباشر', 90000]],
    items: [['ITM-3', 'صنف جديد 3', 'صناعى']],
    vfRows: [['000503', '001001', '2026-11-18', 'ITM-3', 'R1', 350, 25000]],
    zsRows: [['2026-11-18', '001001', 'ITM-3', 'R1', 25, 350, 25000]],
  });

  const novFixReport = validateExcelBuffer(novFixBuf, 'Nov_2026_Fixed.xlsx', getActiveSalesPeriods(incDb));
  assert.equal(novFixReport.canCommit, true);
  assert.equal(novFixReport.periodsDetected?.[0].period, '2026-11');
  assert.equal(novFixReport.periodsDetected?.[0].action, 'replace', 'Existing month 2026-11 must be flagged for replacement');
  const novFixBatch = commitValidatedImport(incDb, novFixReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Total must be Oct (15,000) + Corrected Nov (25,000) = 40,000 (NOT 15k + 20k + 25k = 60k, and NOT wiped to 25k!)
  assert.equal(novFixBatch.vf05nSalesTotal, 40000, 'Re-uploading Nov must replace ONLY Nov and retain Oct');
  assert.equal(novFixBatch.zsalesSalesTotal, 40000, 'Re-uploading Nov must replace ONLY Nov in ZSALES too');
  const octPreserved = getDashboardSummary(incDb, adminUser, { source: 'VF05N', startDate: '2026-10-01', endDate: '2026-10-31' });
  assert.equal(octPreserved.kpis.privateMarketsSales, 15000, 'October data must still be 15,000');
  const novReplaced = getDashboardSummary(incDb, adminUser, { source: 'VF05N', startDate: '2026-11-01', endDate: '2026-11-30' });
  assert.equal(novReplaced.kpis.privateMarketsSales, 25000, 'November data must reflect replaced 25,000');

  // =========================================================================
  // 25. Dual Sales Metrics in Cards:
  //     - Old calculation preserved: sales / privateMarketsSales / targets / achievements
  //       strictly read "New Growth Value BD&T" ("إجمالي قيمة المبيعات")
  //     - New calculation added alongside: netSales / privateMarketsNetSales
  //       strictly read "New Net Value BT" (VF05N) & "Net Value Without TA" (ZSALES) ("صافي قيمة المبيعات")
  //     - Single-sector, All-sector, Branch-level Cards, Monthly Replacement, Master Upsert & SQL
  // =========================================================================
  const netDb = createSeededTestDb();
  const buildDualSalesWb = (opts: {
    vfDirectGross: number;
    vfCentralGross: number;
    vfDirectNet: number;
    vfCentralNet: number;
    zsDirectGross: number;
    zsCentralGross: number;
    zsDirectNet: number;
    zsCentralNet: number;
    billingDateStr: string;
    billingDtStr: string;
  }) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S1', 'التوريد المباشر'],
        ['S2', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 200000],
        ['التوريد المركزي', 150000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['0064000021', 'سلسلة المباشر', 'إدارة المباشر', 'مشرف 1', 'التوريد المباشر'],
        ['0064000022', 'سلسلة المركزي', 'إدارة المركزي', 'مشرف 2', 'التوريد المركزي'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'الهدف'],
        ['0064000901', 'فرع مباشر 1', 'التوريد المباشر', '0064000021', 'سلسلة المباشر', '501', 'مندوب 1', 'مشرف 1', 100000],
        ['0064000902', 'فرع مركزي 1', 'التوريد المركزي', '0064000022', 'سلسلة المركزي', '502', 'مندوب 2', 'مشرف 2', 100000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع'],
        ['501', 'مندوب 1', 'التوريد المباشر'],
        ['502', 'مندوب 2', 'التوريد المركزي'],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'التصنيف A'],
        ['ITM-N1', 'صنف صافي 1', 'تجارى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الصلاحيات'],
        ['u1', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    // Both "New Growth Value BD&T" (old method) AND "New Net Value BT" (new method)
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Material', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
        ['0064000901', '0064000021', opts.billingDateStr, 'ITM-N1', '501', 140, opts.vfDirectGross, opts.vfDirectNet],
        ['0064000902', '0064000022', opts.billingDateStr, 'ITM-N1', '502', 200, opts.vfCentralGross, opts.vfCentralNet],
      ]),
      'VF05N (2)'
    );
    // Both "New Growth Value BD&T" (old method) AND "Net Value Without TA" (new method)
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
        [opts.billingDtStr, '0064000021', 'ITM-N1', '501', 10, 140, opts.zsDirectGross, opts.zsDirectNet],
        [opts.billingDtStr, '0064000022', 'ITM-N1', '502', 20, 200, opts.zsCentralGross, opts.zsCentralNet],
      ]),
      'Zsales_Price (2)'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const netNovBuf = buildDualSalesWb({
    vfDirectGross: 25000,
    vfCentralGross: 15000,
    vfDirectNet: 12000,
    vfCentralNet: 8000,
    zsDirectGross: 26000,
    zsCentralGross: 16000,
    zsDirectNet: 12500,
    zsCentralNet: 8500,
    billingDateStr: '2026-11-10',
    billingDtStr: '10.11.2026',
  });
  const netNovReport = validateExcelBuffer(netNovBuf, 'Dual_Sales_Nov.xlsx', getActiveSalesPeriods(netDb));
  assert.equal(netNovReport.canCommit, true);
  assert.equal(netNovReport.comparison.vf05n.salesTotal, 40000);
  assert.equal(netNovReport.comparison.vf05n.netSalesTotal, 20000);
  assert.equal(netNovReport.comparison.zsales.salesTotal, 42000);
  assert.equal(netNovReport.comparison.zsales.netSalesTotal, 21000);
  commitValidatedImport(netDb, netNovReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Verify VF05N keeps old sales from "New Growth Value BD&T" (25000+15000=40000) AND netSales from "New Net Value BT" (12000+8000=20000)
  const netDashVfAll = getDashboardSummary(netDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(netDashVfAll.kpis.privateMarketsSales, 40000);
  assert.equal(netDashVfAll.kpis.privateMarketsNetSales, 20000);
  assert.equal(netDashVfAll.kpis.directAndArmySales, 25000);
  assert.equal(netDashVfAll.kpis.directAndArmyNetSales, 12000);
  assert.equal(netDashVfAll.kpis.chainsSectorSales, 40000);
  assert.equal(netDashVfAll.kpis.chainsSectorNetSales, 20000);
  // Achievement % and variance must still be calculated from the old method ("New Growth Value BD&T")
  assert.equal(netDashVfAll.kpis.privateMarketsVariance, 40000 - 350000);
  assert.equal(
    netDashVfAll.kpis.privateMarketsAchievementPct,
    calculateAchievementPct(40000, 350000, 340)
  );
  assert.equal(netDashVfAll.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.sales, 25000);
  assert.equal(netDashVfAll.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.netSales, 12000);
  assert.equal(netDashVfAll.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.sales, 15000);
  assert.equal(netDashVfAll.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.netSales, 8000);

  // Verify single-sector filter dynamically aggregates BOTH values for that sector
  const netDashVfDirect = getDashboardSummary(netDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر' });
  assert.equal(netDashVfDirect.kpis.privateMarketsSales, 25000);
  assert.equal(netDashVfDirect.kpis.privateMarketsNetSales, 12000);
  assert.equal(netDashVfDirect.sectors.length, 1);

  // Verify branch totals carry BOTH sales (old) and netSales (new)
  const netBranchesVf = getBranchesAnalytics(netDb, adminUser, { source: 'VF05N', sector: 'ALL' }).branches;
  assert.equal(netBranchesVf.reduce((acc, b) => acc + b.sales, 0), 40000);
  assert.equal(netBranchesVf.reduce((acc, b) => acc + b.netSales, 0), 20000);
  assert.equal(netBranchesVf.find((b) => b.branchCode === '0064000901')!.sales, 25000);
  assert.equal(netBranchesVf.find((b) => b.branchCode === '0064000901')!.netSales, 12000);
  assert.equal(netBranchesVf.find((b) => b.branchCode === '0064000902')!.sales, 15000);
  assert.equal(netBranchesVf.find((b) => b.branchCode === '0064000902')!.netSales, 8000);

  // Verify ZSALES keeps old sales from "New Growth Value BD&T" (26000+16000=42000) AND netSales from "Net Value Without TA" (12500+8500=21000)
  const netDashZsAll = getDashboardSummary(netDb, adminUser, { source: 'ZSALES', sector: 'ALL' });
  assert.equal(netDashZsAll.kpis.privateMarketsSales, 42000);
  assert.equal(netDashZsAll.kpis.privateMarketsNetSales, 21000);
  assert.equal(netDashZsAll.kpis.directAndArmySales, 26000);
  assert.equal(netDashZsAll.kpis.directAndArmyNetSales, 12500);
  const netChainsZs = getDepartmentsChainsBreakdown(netDb, adminUser, { source: 'ZSALES', sector: 'التوريد المركزي' });
  assert.equal(netChainsZs.reduce((acc, c) => acc + c.sales, 0), 16000);
  assert.equal(netChainsZs.reduce((acc, c) => acc + c.netSales, 0), 8500);

  // Add December 2026 (`2026-12`), verify cumulative totals for BOTH, then replace November (`2026-11`) only
  const netDecBuf = buildDualSalesWb({
    vfDirectGross: 10000,
    vfCentralGross: 6000,
    vfDirectNet: 5000,
    vfCentralNet: 3000,
    zsDirectGross: 11000,
    zsCentralGross: 7000,
    zsDirectNet: 5500,
    zsCentralNet: 3500,
    billingDateStr: '2026-12-05',
    billingDtStr: '05.12.2026',
  });
  const netDecReport = validateExcelBuffer(netDecBuf, 'Dual_Sales_Dec.xlsx', getActiveSalesPeriods(netDb));
  assert.equal(netDecReport.periodsDetected?.[0].period, '2026-12');
  assert.equal(netDecReport.periodsDetected?.[0].action, 'add');
  commitValidatedImport(netDb, netDecReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'VF05N' }).kpis.privateMarketsSales, 56000);
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'VF05N' }).kpis.privateMarketsNetSales, 28000);
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'ZSALES' }).kpis.privateMarketsSales, 60000);
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'ZSALES' }).kpis.privateMarketsNetSales, 30000);

  // Replace 2026-11 with corrected values -> 2026-12 must stay intact for BOTH metrics!
  const netNovFixBuf = buildDualSalesWb({
    vfDirectGross: 30000,
    vfCentralGross: 20000,
    vfDirectNet: 14000,
    vfCentralNet: 9000,
    zsDirectGross: 31000,
    zsCentralGross: 21000,
    zsDirectNet: 14500,
    zsCentralNet: 9500,
    billingDateStr: '2026-11-22',
    billingDtStr: '22.11.2026',
  });
  const netNovFixReport = validateExcelBuffer(netNovFixBuf, 'Dual_Sales_Nov_Fix.xlsx', getActiveSalesPeriods(netDb));
  assert.equal(netNovFixReport.periodsDetected?.[0].action, 'replace');
  commitValidatedImport(netDb, netNovFixReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // VF05N cumulative gross = (30000+20000) + (10000+6000) = 66000; net = (14000+9000) + (5000+3000) = 31000
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'VF05N' }).kpis.privateMarketsSales, 66000);
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'VF05N' }).kpis.privateMarketsNetSales, 31000);
  // ZSALES cumulative gross = (31000+21000) + (11000+7000) = 70000; net = (14500+9500) + (5500+3500) = 33000
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'ZSALES' }).kpis.privateMarketsSales, 70000);
  assert.equal(getDashboardSummary(netDb, adminUser, { source: 'ZSALES' }).kpis.privateMarketsNetSales, 33000);
  assert.equal(
    getDashboardSummary(netDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31' }).kpis.privateMarketsSales,
    16000
  );
  assert.equal(
    getDashboardSummary(netDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31' }).kpis.privateMarketsNetSales,
    8000
  );

  // Verify SUPABASE_SCHEMA_SQL includes new net_sales_value columns & idempotent ALTER TABLE statements
  assert.ok(SUPABASE_SCHEMA_SQL.includes('net_sales_value DOUBLE PRECISION'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('vf05n_net_sales_total DOUBLE PRECISION'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('zsales_net_sales_total DOUBLE PRECISION'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('ADD COLUMN IF NOT EXISTS net_sales_value'));

  // =========================================================================
  // 26. Reps Auto vs Manual Target Mode Switch + Persistent Upsert + RBAC
  // =========================================================================
  // Default mode must be 'auto' using branch-aggregated targets
  assert.equal(getSavedRepTargetMode(netDb), 'auto');
  const autoRepsInit = getRepsAnalytics(netDb, adminUser, { source: 'VF05N' });
  const rep501Auto = autoRepsInit.find((r) => r.repCode === '501')!;
  const rep502Auto = autoRepsInit.find((r) => r.repCode === '502')!;
  assert.equal(rep501Auto.autoTarget, 100000);
  assert.equal(rep501Auto.manualTarget, null);
  assert.equal(rep501Auto.target, 100000);
  assert.equal(rep502Auto.autoTarget, 100000);
  assert.equal(rep502Auto.target, 100000);

  // Switch to 'manual' and save manual targets for rep 501 (then upsert a new value)
  assert.equal(saveRepTargetMode(netDb, 'manual', adminUser), 'manual');
  assert.equal(getSavedRepTargetMode(netDb), 'manual');

  saveRepManualTargets(
    netDb,
    [{ repCode: '501', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 110000 }],
    adminUser,
    { periodKey: '2026-12' }
  );
  // Update (Upsert) same rep_code with a revised value -> must overwrite cleanly with 1 row
  saveRepManualTargets(
    netDb,
    [{ repCode: '501', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 125000 }],
    adminUser,
    { periodKey: '2026-12' }
  );
  const manualRowCount = (netDb.prepare(`SELECT COUNT(*) AS c FROM rep_manual_targets WHERE rep_code = '501'`).get() as { c: number }).c;
  assert.equal(manualRowCount, 1, 'Repeated manual target edit must Upsert cleanly without duplicates');

  const manualReps = getRepsAnalytics(netDb, adminUser, { source: 'VF05N' });
  const rep501Manual = manualReps.find((r) => r.repCode === '501')!;
  const rep502Manual = manualReps.find((r) => r.repCode === '502')!;
  assert.equal(rep501Manual.autoTarget, 100000);
  assert.equal(rep501Manual.manualTarget, 125000);
  assert.equal(rep501Manual.target, 125000);
  assert.equal(rep501Manual.achievementPct, calculateAchievementPct(rep501Manual.sales, 125000, rep501Manual.tax));
  // Unedited rep 502 keeps null manualTarget & evaluates 0 in manual mode while retaining autoTarget
  assert.equal(rep502Manual.manualTarget, null);
  assert.equal(rep502Manual.target, 0);
  assert.equal(rep502Manual.autoTarget, 100000);
  assert.equal(rep502Manual.achievementPct, null);

  // Switch back to 'auto' -> must restore branch-aggregated target AND preserve saved manual value in DB!
  assert.equal(saveRepTargetMode(netDb, 'auto', adminUser), 'auto');
  const backToAuto = getRepsAnalytics(netDb, adminUser, { source: 'VF05N' });
  const rep501BackAuto = backToAuto.find((r) => r.repCode === '501')!;
  assert.equal(rep501BackAuto.target, 100000);
  assert.equal(rep501BackAuto.manualTarget, 125000, 'Saved manual value must stay preserved while in auto mode');

  // Re-import a new Excel batch -> manual value must STILL survive in DB and restore when switching back to 'manual'!
  const repReimportReport = validateExcelBuffer(netNovFixBuf, 'Dual_Sales_Reimport_Check.xlsx', getActiveSalesPeriods(netDb));
  commitValidatedImport(netDb, repReimportReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  assert.equal(saveRepTargetMode(netDb, 'manual', adminUser), 'manual');
  const afterImportManual = getRepsAnalytics(netDb, adminUser, { source: 'VF05N' }).find((r) => r.repCode === '501')!;
  assert.equal(afterImportManual.manualTarget, 125000);
  assert.equal(afterImportManual.target, 125000);

  // RBAC: standard_user cannot change mode or manual targets; sector_manager restricted to authorized sector only
  const sectorMgrDirectUser: UserProfile = {
    id: 99,
    username: 'mgr.direct',
    fullName: 'مدير مباشر',
    email: null,
    role: 'sector_manager',
    allowedSectors: ['التوريد المباشر'],
    isActive: true,
    createdAt: '2026-11-28T00:00:00Z',
  };
  assert.throws(
    () => saveRepTargetMode(netDb, 'auto', directUser),
    (err: unknown) => err instanceof AuthorizationError
  );
  assert.throws(
    () =>
      saveRepManualTargets(
        netDb,
        [{ repCode: '501', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 99999 }],
        directUser
      ),
    (err: unknown) => err instanceof AuthorizationError
  );
  assert.throws(
    () =>
      saveRepManualTargets(
        netDb,
        [{ repCode: '502', repName: 'مندوب مركزي', sectorName: 'التوريد المركزي', targetValue: 99999 }],
        sectorMgrDirectUser
      ),
    (err: unknown) => err instanceof AuthorizationError
  );
  saveRepManualTargets(
    netDb,
    [{ repCode: '501', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 130000 }],
    sectorMgrDirectUser,
    { periodKey: '2026-12' }
  );
  assert.equal(
    getRepsAnalytics(netDb, adminUser, { source: 'VF05N' }).find((r) => r.repCode === '501')!.target,
    130000
  );

  // Verify SUPABASE_SCHEMA_SQL includes new rep manual target tables, RLS & PostgREST schema reload
  assert.ok(SUPABASE_SCHEMA_SQL.includes('CREATE TABLE IF NOT EXISTS public.rep_manual_targets'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('CREATE TABLE IF NOT EXISTS public.app_settings'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes("NOTIFY pgrst, 'reload schema';"));

  // =========================================================================
  // 27. Cross-Sector Rep Sales Visibility with Zeroed Target in Foreign Sector
  // =========================================================================
  const crossSecDb = createSeededTestDb();
  const crossSecWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 200000],
      ['التوريد المركزي', 300000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000031', 'سلسلة مباشر', 'ادارة مباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ['0064000032', 'سلسلة مركزي', 'ادارة مركزي', 'مشرف مركزي', 'التوريد المركزي'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', '0064000911', 'فرع مباشر 1', '0064000031', 'سلسلة مباشر', '601', 'مندوب مباشر', 'مشرف مباشر', 100000],
      ['التوريد المركزي', '0064000912', 'فرع مركزي 1', '0064000032', 'سلسلة مركزي', '602', 'مندوب مركزي', 'مشرف مركزي', 150000],
      // Branch rep '603' not listed in sales_reps -> home sector must still resolve from branches ('التوريد المركزي')
      ['التوريد المركزي', '0064000913', 'فرع مركزي 2', '0064000032', 'سلسلة مركزي', '603', 'مندوب فرع فقط', 'مشرف مركزي', 80000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'الهدف'],
      ['601', 'مندوب مباشر', 'التوريد المباشر', 0],
      ['602', 'مندوب مركزي', 'التوريد المركزي', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'التصنيف A'],
      ['ITM-C1', 'صنف 1', 'تجارى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Material', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      // 601 sells in Direct
      ['0064000911', '0064000031', '2026-11-10', 'ITM-C1', '601', 100, 30000, 25000],
      // 602 (Central rep) records cross-sector sales + return in Direct (on Direct branch) AND sales in Central
      ['0064000911', '0064000031', '2026-11-11', 'ITM-C1', '602', 50, 12000, 10000],
      ['0064000911', '0064000031', '2026-11-12', 'ITM-C1', '602', -10, -2000, -1700],
      ['0064000912', '0064000032', '2026-11-12', 'ITM-C1', '602', 200, 50000, 42000],
      // 603 (Central branch-only rep, absent from sales_reps) records cross-sector sales in Direct
      ['0064000911', '0064000031', '2026-11-13', 'ITM-C1', '603', 30, 5000, 4000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    crossSecWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['10.11.2026', '0064000031', 'ITM-C1', '601', 10, 100, 30000, 25000],
    ]),
    'Zsales_Price (2)'
  );
  const crossSecReport = validateExcelBuffer(XLSX.write(crossSecWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Cross_Sector_Reps.xlsx');
  assert.equal(crossSecReport.canCommit, true);
  commitValidatedImport(crossSecDb, crossSecReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Save manual targets for 601 (Direct), 602 (Central), 603 (Central)
  saveRepManualTargets(
    crossSecDb,
    [
      { repCode: '601', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 115000 },
      { repCode: '602', repName: 'مندوب مركزي', sectorName: 'التوريد المركزي', targetValue: 180000 },
      { repCode: '603', repName: 'مندوب فرع فقط', sectorName: 'التوريد المركزي', targetValue: 90000 },
    ],
    adminUser
  );

  // 1) Selecting 'التوريد المباشر' in AUTO mode:
  const directAuto = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر', targetMode: 'auto' });
  const r601DirectAuto = directAuto.find((r) => r.repCode === '601')!;
  const r602DirectAuto = directAuto.find((r) => r.repCode === '602')!;
  const r603DirectAuto = directAuto.find((r) => r.repCode === '603')!;
  assert.ok(r602DirectAuto, 'Cross-sector rep 602 must appear in Direct sector tab when having sales there');
  assert.equal(r602DirectAuto.sales, 10000); // 12000 - 2000 in Direct ONLY
  assert.equal(r602DirectAuto.tax, 40); // 50 - 10 in Direct ONLY
  assert.equal(r602DirectAuto.recordCount, 2);
  assert.equal(r602DirectAuto.returnCount, 1);
  assert.equal(r602DirectAuto.target, 0, 'External rep 602 must have target=0 in Direct sector (auto mode)');
  assert.equal(r602DirectAuto.autoTarget, 0);
  assert.equal(r602DirectAuto.achievementPct, null);
  assert.equal(r602DirectAuto.isExternalSector, true);
  assert.equal(r603DirectAuto.target, 0, 'Branch-only external rep 603 must also have target=0 in Direct sector');
  assert.equal(r603DirectAuto.isExternalSector, true);
  assert.equal(r601DirectAuto.target, 100000);
  assert.equal(r601DirectAuto.isExternalSector, false);
  // Sector total target in Direct must ONLY include 601 (100,000), never 602 or 603
  assert.equal(directAuto.reduce((s, r) => s + r.target, 0), 100000);

  // 2) Selecting 'التوريد المباشر' in MANUAL mode:
  const directManual = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر', targetMode: 'manual' });
  const r602DirectManual = directManual.find((r) => r.repCode === '602')!;
  const r603DirectManual = directManual.find((r) => r.repCode === '603')!;
  const r601DirectManual = directManual.find((r) => r.repCode === '601')!;
  assert.equal(r602DirectManual.sales, 10000);
  assert.equal(r602DirectManual.target, 0, 'External rep 602 must have target=0 in Direct sector (manual mode too)');
  assert.equal(r602DirectManual.manualTarget, null);
  assert.equal(r602DirectManual.isExternalSector, true);
  assert.equal(r603DirectManual.target, 0);
  assert.equal(r601DirectManual.target, 115000);
  assert.equal(directManual.reduce((s, r) => s + r.target, 0), 115000);

  // 3) Selecting rep's home sector 'التوريد المركزي':
  const centralAuto = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي', targetMode: 'auto' });
  const r602CentralAuto = centralAuto.find((r) => r.repCode === '602')!;
  const r603CentralAuto = centralAuto.find((r) => r.repCode === '603')!;
  assert.equal(r602CentralAuto.sales, 50000);
  assert.equal(r602CentralAuto.tax, 200);
  assert.equal(r602CentralAuto.target, 150000);
  assert.equal(r602CentralAuto.isExternalSector, false);
  assert.equal(r603CentralAuto.sales, 0);
  assert.equal(r603CentralAuto.target, 80000);
  assert.equal(centralAuto.reduce((s, r) => s + r.target, 0), 230000);

  const centralManual = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي', targetMode: 'manual' });
  assert.equal(centralManual.find((r) => r.repCode === '602')!.target, 180000);
  assert.equal(centralManual.find((r) => r.repCode === '603')!.target, 90000);
  assert.equal(centralManual.reduce((s, r) => s + r.target, 0), 270000);

  // 4) Selecting 'ALL' sectors: single row per rep, combined sales across sectors, full target without duplication
  const allAuto = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'ALL', targetMode: 'auto' });
  assert.equal(allAuto.filter((r) => r.repCode === '602').length, 1, 'Rep 602 must not duplicate in ALL sectors view');
  const r602AllAuto = allAuto.find((r) => r.repCode === '602')!;
  assert.equal(r602AllAuto.sales, 60000); // 10000 + 50000
  assert.equal(r602AllAuto.tax, 240); // 40 + 200
  assert.equal(r602AllAuto.target, 150000);
  assert.equal(r602AllAuto.isExternalSector, false);
  assert.equal(allAuto.reduce((s, r) => s + r.target, 0), 330000); // 100000 + 150000 + 80000

  const allManual = getRepsAnalytics(crossSecDb, adminUser, { source: 'VF05N', sector: 'ALL', targetMode: 'manual' });
  assert.equal(allManual.find((r) => r.repCode === '602')!.target, 180000);
  assert.equal(allManual.reduce((s, r) => s + r.target, 0), 385000); // 115000 + 180000 + 90000

  // =========================================================================
  // 28. Unified Sector Totals in `التوب ريتيل` & `الجيش` Across ALL Job Titles
  //     (Including Unclassified Items, Multi-Supervisor Invoices, and Unlinked Invoices)
  // =========================================================================
  const catParityDb = createSeededTestDb();
  const catParityWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S3', 'التوب ريتيل'],
      ['S4', 'الجيش'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوب ريتيل', 500000],
      ['الجيش', 800000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000051', 'سلسلة ريتيل أ', 'ادارة ريتيل', 'مشرف ريتيل 1', 'التوب ريتيل'],
      ['0064000052', 'سلسلة ريتيل ب', 'ادارة ريتيل', '', 'التوب ريتيل'],
      ['0064000053', 'سلسلة جيش أ', 'ادارة جيش', 'مشرف جيش 1', 'الجيش'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوب ريتيل', '0064000951', 'فرع ريتيل 1', '0064000051', 'سلسلة ريتيل أ', '701', 'مندوب ريتيل', 'مشرف ريتيل 1', 100000],
      ['الجيش', '0064000952', 'فرع جيش 1', '0064000053', 'سلسلة جيش أ', '702', 'مندوب جيش', 'مشرف جيش 1', 200000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'الهدف'],
      ['701', 'مندوب ريتيل', 'التوب ريتيل', 0],
      ['702', 'مندوب جيش', 'الجيش', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['P-TR1', 'صنف ريتيل مصنف', 'تجارى', 'بسكويت', '', 'منتجات مميزة'],
      // Item with EMPTY `التوب ريتيل` & `تصنيف الجيش` -> falls back to `'غير مصنف'`
      ['P-UNCAT', 'صنف غير مصنف بالقطاعات', 'تجارى', 'بسكويت', '', ''],
      ['P-AR1', 'صنف جيش مصنف', 'صناعى', 'شيكولاتة', 'حصص جيش', ''],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['0064000951', '0064000051', '2026-11-24', '701', 1181.47, 118146.9],
      ['0064000952', '0064000053', '2026-11-24', '702', 2306.57, 230656.8],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Top Retail: classified (100,000) + unclassified item P-UNCAT (10,000) + unknown item P-UNKNOWN with empty rep (8,146.90) -> total = 118,146.90
      ['24.11.2026', '0064000051', 'P-TR1', '701', 100, 1000, 100000],
      ['24.11.2026', '0064000052', 'P-UNCAT', '701', 10, 100, 10000],
      ['24.11.2026', '0064000052', 'P-UNKNOWN', '', 5, 81.47, 8146.9],
      // Army: classified (200,000) + unclassified P-UNCAT (30,656.80) -> total = 230,656.80
      ['24.11.2026', '0064000053', 'P-AR1', '702', 200, 2000, 200000],
      ['24.11.2026', '0064000053', 'P-UNCAT', '702', 30, 306.57, 30656.8],
    ]),
    'Zsales_Price (2)'
  );
  XLSX.utils.book_append_sheet(
    catParityWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوب ريتيل', 'مدير قطاع', 'مدير التوب ريتيل', 'منتجات مميزة', 0],
      ['التوب ريتيل', 'مشرف قطاع', 'مشرف ريتيل 1', 'منتجات مميزة', 0],
      ['التوب ريتيل', 'مشرف قطاع', 'مشرف ريتيل 2', 'منتجات مميزة', 0],
      ['الجيش', 'مدير قطاع', 'مدير الجيش', 'حصص جيش', 0],
      ['الجيش', 'مشرف قطاع', 'مشرف جيش 1', 'حصص جيش', 0],
    ]),
    'اهداف الفئات'
  );
  const catParityReport = validateExcelBuffer(
    XLSX.write(catParityWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Category_Parity_Fix.xlsx'
  );
  assert.equal(catParityReport.canCommit, true);
  commitValidatedImport(catParityDb, catParityReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const catParityDash = getDashboardSummary(catParityDb, adminUser, { source: 'ZSALES', sector: 'ALL' });
  const trDashSec = catParityDash.sectors.find((s) => s.sectorName === 'التوب ريتيل')!;
  const arDashSec = catParityDash.sectors.find((s) => s.sectorName === 'الجيش')!;
  assert.equal(trDashSec.sales, 118146.9);
  assert.equal(arDashSec.sales, 230656.8);

  for (const jt of ['مندوب مبيعات', 'مشرف قطاع', 'مدير قطاع'] as const) {
    const trCats = getItemCategoriesAnalytics(catParityDb, adminUser, { source: 'ZSALES', sector: 'التوب ريتيل', jobTitle: jt });
    const arCats = getItemCategoriesAnalytics(catParityDb, adminUser, { source: 'ZSALES', sector: 'الجيش', jobTitle: jt });
    assert.equal(
      Number(trCats.rows.reduce((s, r) => s + r.sales, 0).toFixed(2)),
      trDashSec.sales,
      `Top Retail sales under ${jt} must strictly match sector total ${trDashSec.sales}`
    );
    assert.equal(
      Number(trCats.rows.reduce((s, r) => s + r.tax, 0).toFixed(2)),
      trDashSec.tax,
      `Top Retail tax under ${jt} must strictly match sector total ${trDashSec.tax}`
    );
    assert.equal(
      Number(arCats.rows.reduce((s, r) => s + r.sales, 0).toFixed(2)),
      arDashSec.sales,
      `Army sales under ${jt} must strictly match sector total ${arDashSec.sales}`
    );
    assert.equal(
      Number(arCats.rows.reduce((s, r) => s + r.tax, 0).toFixed(2)),
      arDashSec.tax,
      `Army tax under ${jt} must strictly match sector total ${arDashSec.tax}`
    );
  }

  const parityAudit = runSmartAudit(catParityDb, adminUser);
  assert.equal(
    parityAudit.findings.some((f) => f.code === 'SECTOR_TOTALS_MISMATCH'),
    false,
    'Smart Audit must report zero SECTOR_TOTALS_MISMATCH after reconciling unclassified/unattributed category rows'
  );

  // 29. Pre-Commit Source Mismatch Breakdown (VF05N vs Zsales_Price)
  const mmWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 100000],
      ['التوب ريتيل', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['0064000071', 'سلسلة مبيعات 1', 'ادارة 1', 'مشرف 1', 'التوريد المباشر'],
      ['0064000072', 'سلسلة ريتيل 2', 'ادارة 2', 'مشرف 2', 'التوب ريتيل'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', '0064000871', 'فرع مباشر 1', '0064000071', 'سلسلة مبيعات 1', '801', 'مندوب مباشر 1', 'مشرف 1', 50000],
      ['التوب ريتيل', '0064000872', 'فرع ريتيل 2', '0064000072', 'سلسلة ريتيل 2', '802', 'مندوب ريتيل 2', 'مشرف 2', 50000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'الهدف'],
      ['801', 'مندوب مباشر 1', 'التوريد المباشر', 0],
      ['802', 'مندوب ريتيل 2', 'التوب ريتيل', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['M-1', 'صنف 1', 'تجارى', 'فئة 1', '', 'ريتيل 1'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Type', 'Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Net Value BT', 'New Growth Value BD&T'],
      ['INV-1001', 'ZF2', '0064000871', '0064000071', '2026-11-20', '801', 100, 9000, 10000], // exact match
      ['INV-1002', 'ZF2', '0064000871', '0064000071', '2026-11-21', '801', 50, 4500.40, 5000.40], // rounding diff (+0.40)
      ['INV-1003', 'ZRE', '0064000872', '0064000072', '2026-11-22', '802', -20, -1800, -2000], // return only in VF05N (-2000)
      ['INV-1004', 'ZF2', '0064000872', '0064000072', '2026-11-23', '802', 80, 7200, 8000], // material diff (VF05N=8000 vs Zsales=7000)
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    mmWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Type', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'Net Value Without TA', 'New Growth Value BD&T'],
      ['INV-1001', 'ZF2', '2026-11-20', '0064000071', 'M-1', '801', 10, 100, 9000, 10000],
      ['INV-1002', 'ZF2', '2026-11-21', '0064000071', 'M-1', '801', 5, 50, 4500, 5000],
      ['INV-1004', 'ZF2', '2026-11-23', '0064000072', 'M-1', '802', 8, 70, 6300, 7000],
      ['INV-1005', 'ZF2', '2026-11-24', '0064000072', 'M-1', '802', 3, 30, 2700, 3000], // sales only in Zsales (+3000)
    ]),
    'Zsales_Price (2)'
  );

  const mmReport = validateExcelBuffer(
    XLSX.write(mmWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Mismatch_Breakdown.xlsx'
  );
  assert.equal(mmReport.canCommit, true, 'Source mismatch warning must NOT block commit');
  assert.ok(
    mmReport.warnings.some((w) => w.code === 'SOURCE_TOTAL_MISMATCH'),
    'SOURCE_TOTAL_MISMATCH warning must be generated'
  );
  const bd = mmReport.comparison.mismatchBreakdown!;
  assert.ok(bd, 'mismatchBreakdown must be populated when SOURCE_TOTAL_MISMATCH occurs');
  // VF05N total = 10000 + 5000.40 - 2000 + 8000 = 21000.40; Zsales = 10000 + 5000 + 7000 + 3000 = 25000 => diff = -3999.60
  assert.equal(bd.totalDiff, -3999.6);
  assert.equal(bd.classification, 'mixed', 'Must detect both material and rounding differences');
  assert.equal(bd.docReconciliation.mode, 'document');
  assert.equal(bd.docReconciliation.totalMatchedExactCount, 1);
  assert.equal(bd.docReconciliation.roundingDiffCount, 1);
  assert.equal(bd.docReconciliation.roundingDiffTotal, 0.4);
  assert.equal(bd.docReconciliation.materialDiffCount, 1);
  assert.equal(bd.docReconciliation.materialDiffTotal, 1000);
  assert.equal(bd.docReconciliation.vf05nOnlyCount, 1);
  assert.equal(bd.docReconciliation.vf05nOnlyTotal, -2000);
  assert.equal(bd.docReconciliation.zsalesOnlyCount, 1);
  assert.equal(bd.docReconciliation.zsalesOnlyTotal, 3000);

  const directSecBd = bd.bySector.find((s) => s.sectorName === 'التوريد المباشر')!;
  const retailSecBd = bd.bySector.find((s) => s.sectorName === 'التوب ريتيل')!;
  assert.equal(directSecBd.diff, 0.4);
  assert.equal(directSecBd.severity, 'rounding');
  assert.equal(retailSecBd.diff, -4000);
  assert.equal(retailSecBd.severity, 'material');

  assert.equal(bd.salesVsReturns.returns.vf05nCount, 1);
  assert.equal(bd.salesVsReturns.returns.zsalesCount, 0);
  assert.equal(bd.salesVsReturns.returns.diff, -2000);
  assert.equal(bd.salesVsReturns.positiveSales.diff, -1999.6);
  assert.ok(bd.byBillingType.some((b) => b.key === 'ZRE' && b.kind === 'return' && b.diff === -2000));
  assert.equal(bd.topAffectedReps[0].code, '802');
  assert.equal(bd.topAffectedReps[0].diff, -4000);
  assert.equal(bd.topAffectedEntities[0].code, '0064000072');
  assert.equal(bd.topAffectedEntities[0].diff, -4000);

  // Also verify matched report leaves mismatchBreakdown undefined
  assert.equal(catParityReport.comparison.mismatchBreakdown, undefined);

  // =========================================================================
  // 30. Competitions Role-Based Class A Qty Calculation & Sector Filtering:
  //     - Leadership (مشرف قطاع -> مدير قطاع -> مدير إدارة): STRICTLY scoped
  //       to their assigned categories in `category_targets` AND authorized/filtered sector
  //     - Sales Reps (مندوب مبيعات): NOT restricted by `category_targets` —
  //       sums ALL actual Zsales_Price (2) competition items sold, split into صناعى / تجارى
  // =========================================================================
  const roleCompDb = createSeededTestDb();
  const roleCompWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
      ['S3', 'الجيش'],
      ['S4', 'التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 100000],
      ['التوريد المركزي', 100000],
      ['الجيش', 100000],
      ['التوب ريتيل', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['CH-D1', 'سلسلة مباشر أ', 'ادارة مباشر أ', 'مشرف مباشر 1', 'التوريد المباشر'],
      ['CH-D2', 'سلسلة مباشر ب', 'ادارة مباشر ب', 'مشرف مباشر 2', 'التوريد المباشر'],
      ['CH-C1', 'سلسلة مركزي', 'ادارة مركزي', 'مشرف مركزي', 'التوريد المركزي'],
      ['CH-A1', 'سلسلة جيش', 'ادارة جيش', 'مشرف جيش', 'الجيش'],
      ['CH-T1', 'سلسلة توب', 'ادارة توب', 'مشرف توب', 'التوب ريتيل'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', 'BR-D1', 'فرع مباشر 1', 'CH-D1', 'سلسلة مباشر أ', 'REP-D1', 'مندوب مباشر 1', 'مشرف مباشر 1', 1000],
      ['التوريد المباشر', 'BR-D2', 'فرع مباشر 2', 'CH-D2', 'سلسلة مباشر ب', 'REP-D2', 'مندوب مباشر 2', 'مشرف مباشر 2', 1000],
      ['التوريد المركزي', 'BR-C1', 'فرع مركزي 1', 'CH-C1', 'سلسلة مركزي', 'REP-C1', 'مندوب مركزي 1', 'مشرف مركزي', 1000],
      ['الجيش', 'BR-A1', 'فرع جيش 1', 'CH-A1', 'سلسلة جيش', 'REP-A1', 'مندوب جيش 1', 'مشرف جيش', 1000],
      ['التوب ريتيل', 'BR-T1', 'فرع توب 1', 'CH-T1', 'سلسلة توب', 'REP-T1', 'مندوب توب 1', 'مشرف توب', 1000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['REP-D1', 'مندوب مباشر 1', 'التوريد المباشر', 'مشرف مباشر 1', 0],
      ['REP-D2', 'مندوب مباشر 2', 'التوريد المباشر', 'مشرف مباشر 2', 0],
      ['REP-C1', 'مندوب مركزي 1', 'التوريد المركزي', 'مشرف مركزي', 0],
      ['REP-A1', 'مندوب جيش 1', 'الجيش', 'مشرف جيش', 0],
      ['REP-T1', 'مندوب توب 1', 'التوب ريتيل', 'مشرف توب', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['C-IND1', 'صناعي بسكويت', 'صناعى', 'فئة بسكويت', 'جيش صناعى أ', 'توب بسكويت'],
      ['C-COM1', 'تجاري بسكويت', 'تجاري', 'فئة بسكويت', 'جيش تجارى أ', 'توب بسكويت'],
      ['C-IND2', 'صناعي كيك', 'صناعي', 'فئة كيك', 'جيش صناعى ب', 'توب كيك'],
      ['C-COM2', 'تجاري مشروبات', 'تجارى', 'فئة مشروبات', 'جيش تجارى ب', 'توب مشروبات'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['BR-D1', 'CH-D1', '2026-11-25', 'REP-D1', 100, 1000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Direct REP-D1 (مشرف مباشر 1): C-IND1 (10 * 1 = 10), C-COM1 (8 * 1 = 8), C-IND2 (6 * 0.5 = 3), C-COM2 (4 * 2 = 8)
      ['2026-11-25', 'CH-D1', 'C-IND1', 'REP-D1', 10, 0, 100],
      ['2026-11-25', 'CH-D1', 'C-COM1', 'REP-D1', 8, 0, 80],
      ['2026-11-25', 'CH-D1', 'C-IND2', 'REP-D1', 6, 0, 60],
      ['2026-11-25', 'CH-D1', 'C-COM2', 'REP-D1', 4, 0, 40],
      // Direct REP-D2 (مشرف مباشر 2): C-IND1 (5 * 1 = 5), C-COM2 (3 * 2 = 6)
      ['2026-11-26', 'CH-D2', 'C-IND1', 'REP-D2', 5, 0, 50],
      ['2026-11-26', 'CH-D2', 'C-COM2', 'REP-D2', 3, 0, 30],
      // Central REP-C1: C-IND1 (2 * 1 = 2), C-COM2 (5 * 2 = 10)
      ['2026-11-25', 'CH-C1', 'C-IND1', 'REP-C1', 2, 0, 20],
      ['2026-11-25', 'CH-C1', 'C-COM2', 'REP-C1', 5, 0, 50],
      // Army REP-A1: C-IND1 (7 * 1 = 7, جيش صناعى أ), C-IND2 (4 * 0.5 = 2, جيش صناعى ب), C-COM1 (9 * 1 = 9, جيش تجارى أ), C-COM2 (1 * 2 = 2, جيش تجارى ب)
      ['2026-11-25', 'CH-A1', 'C-IND1', 'REP-A1', 7, 0, 70],
      ['2026-11-25', 'CH-A1', 'C-IND2', 'REP-A1', 4, 0, 40],
      ['2026-11-25', 'CH-A1', 'C-COM1', 'REP-A1', 9, 0, 90],
      ['2026-11-25', 'CH-A1', 'C-COM2', 'REP-A1', 1, 0, 10],
      // Top Retail REP-T1: C-IND1 (4 * 1 = 4, توب بسكويت), C-COM1 (6 * 1 = 6, توب بسكويت), C-COM2 (2 * 2 = 4, توب مشروبات)
      ['2026-11-25', 'CH-T1', 'C-IND1', 'REP-T1', 4, 0, 40],
      ['2026-11-25', 'CH-T1', 'C-COM1', 'REP-T1', 6, 0, 60],
      ['2026-11-25', 'CH-T1', 'C-COM2', 'REP-T1', 2, 0, 20],
    ]),
    'Zsales_Price (2)'
  );
  XLSX.utils.book_append_sheet(
    roleCompWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      // Two Direct Supply supervisors both have `فئة بسكويت`, only sup 1 also has `فئة كيك`
      ['التوريد المباشر', 'مشرف قطاع', 'SUP-D1', 'مشرف مباشر 1', 'فئة بسكويت', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'SUP-D1', 'مشرف مباشر 1', 'فئة كيك', 0],
      ['التوريد المباشر', 'مشرف قطاع', 'SUP-D2', 'مشرف مباشر 2', 'فئة بسكويت', 0],
      // Army supervisor & sector manager assigned ONLY `جيش صناعى أ` and `جيش تجارى أ` (excludes ب!)
      ['الجيش', 'مشرف قطاع', 'SUP-A1', 'مشرف جيش', 'جيش صناعى أ', 0],
      ['الجيش', 'مدير قطاع', 'MGR-A1', 'مدير قطاع الجيش', 'جيش صناعى أ', 0],
      ['الجيش', 'مدير قطاع', 'MGR-A1', 'مدير قطاع الجيش', 'جيش تجارى أ', 0],
      // Top Retail sector manager assigned ONLY `توب بسكويت` (excludes `توب مشروبات`)
      ['التوب ريتيل', 'مدير قطاع', 'MGR-T1', 'مدير قطاع التوب', 'توب بسكويت', 0],
      // Dept Mgr عبدالستار مصطفى assigned ONLY `فئة بسكويت` (excludes `فئة كيك` & `فئة مشروبات`!)
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير إدارة', 'DM-1', 'عبد الستار مصطفى', 'فئة بسكويت', 0],
      // Dept Mgr رأفت محمد assigned ONLY `فئة مشروبات` in Central (excludes `فئة بسكويت`!)
      ['التوريد المركزي', 'مدير إدارة', 'DM-2', 'رأفت محمد', 'فئة مشروبات', 0],
      // Sales Rep REP-D1 appears in `category_targets` with ONLY `فئة بسكويت` -> MUST STILL see ALL items sold!
      ['التوريد المباشر', 'مندوب مبيعات', 'REP-D1', 'مندوب مباشر 1', 'فئة بسكويت', 0],
    ]),
    'اهداف الفئات'
  );

  const roleCompReport = validateExcelBuffer(
    XLSX.write(roleCompWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Role_Scoped_Competitions.xlsx'
  );
  assert.equal(roleCompReport.canCommit, true);
  commitValidatedImport(roleCompDb, roleCompReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const roleComp = createCompetition(
    roleCompDb,
    { id: 1 },
    {
      name: 'مسابقة ضبط الأدوار والفئات',
      items: [
        { itemCode: 'C-IND1', itemName: 'صناعي بسكويت', equivalentFactor: 1 },
        { itemCode: 'C-COM1', itemName: 'تجاري بسكويت', equivalentFactor: 1 },
        { itemCode: 'C-IND2', itemName: 'صناعي كيك', equivalentFactor: 0.5 },
        { itemCode: 'C-COM2', itemName: 'تجاري مشروبات', equivalentFactor: 2 },
      ],
    }
  );

  const rcAll = getCompetitionAnalytics(roleCompDb, adminUser, roleComp.id, { sector: 'ALL' });

  // 1) Sales Reps are NOT restricted by `category_targets` -> REP-D1 gets ALL 4 items he actually sold!
  const rcRepD1 = rcAll.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === 'REP-D1')!;
  assert.deepEqual(rcRepD1.assignedCategories, [], 'Sales rep must never be restricted by category_targets');
  assert.equal(rcRepD1.industrialSoldQty, 13, 'REP-D1 industrial: C-IND1(10) + C-IND2(3) = 13');
  assert.equal(rcRepD1.commercialSoldQty, 16, 'REP-D1 commercial: C-COM1(8) + C-COM2(8) = 16');

  // 2) Supervisors (`مشرف قطاع`) are scoped by `category_targets` + their supervised chains/sector
  const rcSupD1 = rcAll.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'مشرف مباشر 1')!;
  const rcSupD2 = rcAll.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'مشرف مباشر 2')!;
  // `مشرف مباشر 1` has `فئة بسكويت` (shared with D2 -> chain D1 only: ind=10, com=8) + `فئة كيك` (sole assignee: ind=3, com=0) => ind=13, com=8 (excludes `فئة مشروبات` com=8!)
  assert.deepEqual(rcSupD1.assignedCategories, ['فئة بسكويت', 'فئة كيك']);
  assert.equal(rcSupD1.industrialSoldQty, 13);
  assert.equal(rcSupD1.commercialSoldQty, 8);
  // `مشرف مباشر 2` has ONLY `فئة بسكويت` (chain D2 only: ind=5, com=0; excludes `فئة مشروبات` com=6!)
  assert.deepEqual(rcSupD2.assignedCategories, ['فئة بسكويت']);
  assert.equal(rcSupD2.industrialSoldQty, 5);
  assert.equal(rcSupD2.commercialSoldQty, 0);

  const rcSupArmy = rcAll.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'مشرف جيش')!;
  assert.deepEqual(rcSupArmy.assignedCategories, ['جيش صناعى أ']);
  assert.equal(rcSupArmy.industrialSoldQty, 7, 'Army supervisor must only count C-IND1 (جيش صناعى أ), NOT C-IND2');
  assert.equal(rcSupArmy.commercialSoldQty, 0);

  // 3) Sector Managers (`مدير قطاع`) across Army & Top Retail strictly respect `category_targets`
  const rcMgrArmy = rcAll.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'مدير قطاع الجيش')!;
  assert.deepEqual(rcMgrArmy.assignedCategories, ['جيش صناعى أ', 'جيش تجارى أ']);
  assert.equal(rcMgrArmy.industrialSoldQty, 7, 'Army sector manager excludes C-IND2 (جيش صناعى ب)');
  assert.equal(rcMgrArmy.commercialSoldQty, 9, 'Army sector manager excludes C-COM2 (جيش تجارى ب)');

  const rcMgrTop = rcAll.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'مدير قطاع التوب')!;
  assert.deepEqual(rcMgrTop.assignedCategories, ['توب بسكويت']);
  assert.equal(rcMgrTop.industrialSoldQty, 4);
  assert.equal(rcMgrTop.commercialSoldQty, 6, 'Top Retail sector manager excludes C-COM2 (توب مشروبات)');

  // 4) Department Managers (`مدير إدارة`) aggregate directly from each managed sector's competition items under `ALL` AND single-sector filter!
  const rcDmAbdelAll = rcAll.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('عبد')
  )!;
  assert.deepEqual(rcDmAbdelAll.assignedCategories, []);
  // Direct (18 ind, 22 com) + Army (9 ind, 11 com) + Top (4 ind, 10 com) => 31 ind, 43 com!
  assert.equal(rcDmAbdelAll.industrialSoldQty, 31);
  assert.equal(rcDmAbdelAll.commercialSoldQty, 43);

  const rcDmRafatAll = rcAll.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('رأفت')
  )!;
  assert.deepEqual(rcDmRafatAll.assignedCategories, []);
  assert.equal(rcDmRafatAll.industrialSoldQty, 2, 'رأفت must sum Central Supply competition Group 1 items (C-IND1=2)');
  assert.equal(rcDmRafatAll.commercialSoldQty, 10, 'رأفت must sum Central Supply competition Group 2 items (C-COM2=10)');

  // Filter by `sector: 'التوريد المباشر'` -> excludes Central/Army/Top participants & scopes عبدالستار to Direct ONLY!
  const rcDirectOnly = getCompetitionAnalytics(roleCompDb, adminUser, roleComp.id, { sector: 'التوريد المباشر' });
  assert.ok(rcDirectOnly.participants.every((p) => p.sectorName === 'التوريد المباشر'));
  const rcDmAbdelDirect = rcDirectOnly.participants.find((p) => p.roleKind === 'department_manager')!;
  assert.equal(rcDmAbdelDirect.industrialSoldQty, 18, 'Direct-filtered عبدالستار must count ONLY Direct competition Group 1 (10+5+3=18)');
  assert.equal(rcDmAbdelDirect.commercialSoldQty, 22, 'Direct-filtered عبدالستار must count ONLY Direct competition Group 2 (8+8+6=22)');

  // Date range filter (`2026-11-26` only -> only REP-D2 has sales on that date!)
  const rcDateFiltered = getCompetitionAnalytics(roleCompDb, adminUser, roleComp.id, {
    sector: 'التوريد المباشر',
    startDate: '2026-11-26',
    endDate: '2026-11-26',
  });
  assert.equal(rcDateFiltered.summary.totalIndustrialSoldQty, 5);
  assert.equal(rcDateFiltered.summary.totalCommercialSoldQty, 6);
  assert.equal(rcDateFiltered.participants.find((p) => p.employeeCode === 'REP-D1')!.industrialSoldQty, 0);
  assert.equal(rcDateFiltered.participants.find((p) => p.employeeCode === 'REP-D2')!.commercialSoldQty, 6);

  // =========================================================================
  // 31. Regression: Central Supply Supervisor Roster Isolation & Category Qty
  //     - `احمد زينهم` on Central branches / prior-import category_targets must NOT appear in Central Supply
  //     - `أحمد سيد` assigned ["متنوع", "مشروبات باردة", "مشروبات ساخنة"] (with Arabic variants)
  //       must calculate exact commercial sold qty (`849.708`) and summary total (`849.708`)
  // =========================================================================
  const regDb = createSeededTestDb();
  const buildCentralRegWb = (includeStaleZeinhomInCentralCatTargets: boolean) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S1', 'التوريد المباشر'],
        ['S2', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 100000],
        ['التوريد المركزي', 100000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['CH-Z1', 'سلسلة مباشر', 'ادارة مباشر', 'احمد زينهم', 'التوريد المباشر'],
        ['CH-C10', 'الشريف للجملة', 'ادارة مركزي', 'كمال رضا', 'التوريد المركزي'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
        ['التوريد المباشر', 'BR-Z1', 'فرع مباشر 1', 'CH-Z1', 'سلسلة مباشر', 'REP-Z1', 'مندوب مباشر', 'احمد زينهم', 1000],
        // Stale branch row mentioning `احمد زينهم` under `التوريد المركزي` (like Group 18)
        ['التوريد المركزي', 'BR-C10', 'الشريف للجملة', 'CH-C10', 'الشريف للجملة', 'REP-C10', 'مندوب مركزي', 'احمد زينهم', 0],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['REP-Z1', 'مندوب مباشر', 'التوريد المباشر', 'احمد زينهم', 0],
        ['REP-C10', 'مندوب مركزي', 'التوريد المركزي', 'احمد زينهم', 0],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
        ['COM-V1', 'صنف متنوع', 'تجارى', 'متنوع'],
        ['COM-C1', 'مشروب بارد 1', 'تجارى', 'مشروبات  بارده'],
        ['COM-C2', 'مشروب بارد 2', 'تجاري', 'مشروبات باردة'],
        ['COM-H1', 'مشروب ساخن', 'تجارى', 'مشروبات ساخنه'],
        ['IND-B1', 'بسكويت صناعى', 'صناعى', 'بسكويت'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['BR-C10', 'CH-C10', '2026-11-28', 'REP-C10', 100, 1000],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        // Total Commercial in التوريد المركزي: 200*1 + 150*1.5 + 100*2.24708 + 199.999999999...?
        // Exact sum = 200*1 + 250*1 + 150*1.5 + 174.708*1 = 200 + 250 + 225 + 174.708 = 849.708!
        ['2026-11-28', 'CH-C10', 'COM-V1', 'REP-C10', 200, 0, 2000],
        ['2026-11-28', 'CH-C10', 'COM-C1', 'REP-C10', 250, 0, 2500],
        ['2026-11-28', 'CH-C10', 'COM-C2', 'REP-C10', 150, 0, 1500],
        ['2026-11-28', 'CH-C10', 'COM-H1', 'REP-C10', 174.708, 0, 1747],
        ['2026-11-28', 'CH-C10', 'IND-B1', 'REP-C10', 10, 0, 100],
      ]),
      'Zsales_Price (2)'
    );

    const catRows: Array<[string, string, string, string, string, number]> = [
      ['التوريد المباشر', 'مشرف قطاع', 'SUP-Z', 'احمد زينهم', 'متنوع', 0],
      ['التوريد المركزي', 'مشرف قطاع', 'SUP-AS', 'احمد سيد', 'متنوع', 0],
      ['التوريد المركزي', 'مشرف قطاع', 'SUP-AS', 'أحمد سيد', 'مشروبات باردة', 0],
      ['التوريد المركزي', 'مشرف قطاع', 'SUP-AS', 'أحمد سيد', 'مشروبات ساخنة', 0],
    ];
    if (includeStaleZeinhomInCentralCatTargets) {
      catRows.push(['التوريد المركزي', 'مشرف قطاع', 'SUP-Z', 'احمد زينهم', 'متنوع', 0]);
    }
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'], ...catRows]),
      'اهداف الفئات'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  // First import had stale `احمد زينهم` in Central `category_targets`, second re-import removes him
  const regRep1 = validateExcelBuffer(buildCentralRegWb(true), 'Old_Central.xlsx');
  assert.equal(regRep1.canCommit, true);
  commitValidatedImport(regDb, regRep1.validationToken, { id: 1, fullName: 'مدير النظام' });

  const regRep2 = validateExcelBuffer(buildCentralRegWb(false), 'Updated_Central.xlsx');
  assert.equal(regRep2.canCommit, true);
  commitValidatedImport(regDb, regRep2.validationToken, { id: 1, fullName: 'مدير النظام' });

  const regComp = createCompetition(
    regDb,
    { id: 1 },
    {
      name: 'مسابقة التوريد المركزي',
      items: [
        { itemCode: 'COM-V1', itemName: 'صنف متنوع', equivalentFactor: 1 },
        { itemCode: 'COM-C1', itemName: 'مشروب بارد 1', equivalentFactor: 1 },
        { itemCode: 'COM-C2', itemName: 'مشروب بارد 2', equivalentFactor: 1.5 },
        { itemCode: 'COM-H1', itemName: 'مشروب ساخن', equivalentFactor: 1 },
      ],
    }
  );

  const centralSupsRes = getCompetitionAnalytics(regDb, adminUser, regComp.id, { sector: 'التوريد المركزي' });
  const centralSups = centralSupsRes.participants.filter((p) => p.roleKind === 'supervisor');
  assert.equal(
    centralSups.some((p) => p.employeeName.includes('زينهم')),
    false,
    'احمد زينهم must NEVER appear under التوريد المركزي from stale category_targets or branches/reps'
  );
  assert.equal(centralSups.length, 1, 'Only legitimate Central Supply supervisor أحمد سيد should appear');
  const ahmedSayed = centralSups[0];
  assert.equal(ahmedSayed.commercialSoldQty, 849.708, 'أحمد سيد must match exact 849.708 commercial sold qty');
  assert.equal(centralSupsRes.summary.totalCommercialSoldQty, 849.708);

  // Also verify احمد زينهم STILL appears normally in his actual sector (`التوريد المباشر`)
  const directSupsRes = getCompetitionAnalytics(regDb, adminUser, regComp.id, { sector: 'التوريد المباشر' });
  assert.ok(
    directSupsRes.participants.some((p) => p.roleKind === 'supervisor' && p.employeeName.includes('زينهم')),
    'احمد زينهم must still appear under his rightful sector التوريد المباشر'
  );

  // =========================================================================
  // 32. Regression: Top Retail (`التوب ريتيل`) Competition Calculation Accuracy
  //     - `أحمد زينهم` (`مشرف قطاع`) assigned ["كيك + حلويات", "متنوع", "مشروبات باردة", "مشروبات ساخنة"]
  //     - 9 competition items (5 صناعى, 4 تجارى) with per-item equivalentFactor
  //     - Handles category variants ("كيك & حلويات", "کیک + حلويات", "مشروبات بارده"),
  //       Unicode minus returns ("−10"), trailing minus returns ("4-"), chains with blank supervisor,
  //       excludes other sectors and out-of-category items from supervisor totals,
  //       and computes exact summary & achievement percentages
  // =========================================================================
  const topCompDb = createSeededTestDb();
  const buildTopRetailWb = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S1', 'التوريد المباشر'],
        ['S3', 'التوب ريتيل'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 50000],
        ['التوب ريتيل', 250000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['TR-C1', 'سلسلة التوب 1', 'ادارة التوب', 'أحمد زينهم', 'التوب ريتيل'],
        ['TR-C2', 'سلسلة التوب 2', 'ادارة التوب', 'غير محدد', 'التوب ريتيل'],
        ['DR-C1', 'سلسلة مباشر', 'ادارة مباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
        ['التوب ريتيل', 'TR-B1', 'فرع توب 1', 'TR-C1', 'سلسلة التوب 1', 'REP-TR1', 'مندوب توب 1', 'أحمد زينهم', 10000],
        ['التوب ريتيل', 'TR-B2', 'فرع توب 2', 'TR-C2', 'سلسلة التوب 2', 'REP-TR1', 'مندوب توب 1', '', 5000],
        ['التوريد المباشر', 'DR-B1', 'فرع مباشر 1', 'DR-C1', 'سلسلة مباشر', 'REP-DR1', 'مندوب مباشر', 'مشرف مباشر', 5000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['REP-TR1', 'مندوب توب 1', 'التوب ريتيل', 'أحمد زينهم', 15000],
        ['REP-DR1', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 5000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف التوب ريتيل'],
        // 5 Industrial items within أحمد زينهم's 4 categories (testing normalization variants)
        ['TR-IND-1', 'صنف صناعي كيك 1', 'صناعى', 'بسكويت', 'كيك + حلويات'],
        ['TR-IND-2', 'صنف صناعي كيك 2', 'صناعى', 'بسكويت', 'كيك & حلويات'],
        ['TR-IND-3', 'صنف صناعي كيك 3', 'صناعي', 'بسكويت', 'کیک + حلويات'],
        ['TR-IND-4', 'صنف صناعي متنوع', 'صناعى', 'بسكويت', 'متنوع'],
        ['TR-IND-5', 'صنف صناعي بارد', 'صناعى', 'بسكويت', 'مشروبات  بارده'],
        // 4 Commercial items within أحمد زينهم's 4 categories
        ['TR-COM-1', 'صنف تجاري ساخن 1', 'تجارى', 'مشروبات', 'مشروبات ساخنة'],
        ['TR-COM-2', 'صنف تجاري ساخن 2', 'تجارى', 'مشروبات', 'مشروبات ساخنه'],
        ['TR-COM-3', 'صنف تجاري بارد', 'تجاري', 'مشروبات', 'مشروبات باردة'],
        ['TR-COM-4', 'صنف تجاري متنوع', 'تجارى', 'مشروبات', 'متنوع'],
        // Excluded from أحمد زينهم's assigned categories (even though in Top Retail)
        ['TR-OUT-IND', 'صنف صناعي خارج الفئات', 'صناعى', 'بسكويت', 'ويفر'],
        // Non-competition item
        ['TR-NON-COMP', 'صنف غير مسابقة', 'تجارى', 'متنوع', 'متنوع'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['TR-B1', 'TR-C1', '2026-11-28', 'REP-TR1', 100, 1000],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        // 5 Industrial in Top Retail:
        // TR-IND-1 (factor 1.5): 100 - 10 (Unicode minus) = 90 => 90 * 1.5 = 135
        ['2026-11-28', 'TR-C1', 'TR-IND-1', 'REP-TR1', 100, 0, 1000],
        ['2026-11-28', 'TR-C1', 'TR-IND-1', 'REP-TR1', '\u221210', 0, -100],
        // TR-IND-2 (factor 2): 50 on TR-C2 (blank supervisor chain in Top Retail) => 50 * 2 = 100
        ['2026-11-28', 'TR-C2', 'TR-IND-2', 'REP-TR1', 50, 0, 500],
        // TR-IND-3 (factor 0.5): 80 => 80 * 0.5 = 40
        ['2026-11-28', 'TR-C1', 'TR-IND-3', 'REP-TR1', 80, 0, 400],
        // TR-IND-4 (factor 1.25): 40 => 40 * 1.25 = 50
        ['2026-11-28', 'TR-C1', 'TR-IND-4', 'REP-TR1', 40, 0, 400],
        // TR-IND-5 (factor 1): 60.5 - 4 (trailing minus) = 56.5 => 56.5 * 1 = 56.5
        ['2026-11-28', 'TR-C1', 'TR-IND-5', 'REP-TR1', 60.5, 0, 605],
        ['2026-11-28', 'TR-C1', 'TR-IND-5', 'REP-TR1', '4-', 0, -40],
        // Expected Industrial for أحمد زينهم = 135 + 100 + 40 + 50 + 56.5 = 381.5

        // 4 Commercial in Top Retail:
        // TR-COM-1 (factor 1): 120 => 120
        ['2026-11-28', 'TR-C1', 'TR-COM-1', 'REP-TR1', 120, 0, 1200],
        // TR-COM-2 (factor 1.5): 40 => 60
        ['2026-11-28', 'TR-C2', 'TR-COM-2', 'REP-TR1', 40, 0, 400],
        // TR-COM-3 (factor 2): 30.25 => 60.5
        ['2026-11-28', 'TR-C1', 'TR-COM-3', 'REP-TR1', 30.25, 0, 302.5],
        // TR-COM-4 (factor 0.5): 99.416 => 49.708
        ['2026-11-28', 'TR-C1', 'TR-COM-4', 'REP-TR1', 99.416, 0, 994.16],
        // Expected Commercial for أحمد زينهم = 120 + 60 + 60.5 + 49.708 = 290.208

        // Same item in التوريد المباشر must NOT leak into التوب ريتيل
        ['2026-11-28', 'DR-C1', 'TR-IND-1', 'REP-DR1', 500, 0, 5000],
        ['2026-11-28', 'DR-C1', 'TR-COM-1', 'REP-DR1', 300, 0, 3000],

        // Out-of-category item (ignored by topRetailComp, included by topCompWithOutCat)
        ['2026-11-28', 'TR-C1', 'TR-OUT-IND', 'REP-TR1', 100, 0, 1000],

        // Non-competition item must NOT be counted
        ['2026-11-28', 'TR-C1', 'TR-NON-COMP', 'REP-TR1', 999, 0, 9990],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'كيك + حلويات', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'متنوع', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'مشروبات باردة', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'مشروبات ساخنة', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'SUP-DR', 'مشرف مباشر', 'بسكويت', 0],
      ]),
      'اهداف الفئات'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const topRetailRep = validateExcelBuffer(buildTopRetailWb(), 'Top_Retail_Comp.xlsx');
  assert.equal(topRetailRep.canCommit, true);
  commitValidatedImport(topCompDb, topRetailRep.validationToken, { id: 1, fullName: 'مدير النظام' });

  const topRetailComp = createCompetition(
    topCompDb,
    { id: 1 },
    {
      name: 'مسابقة التوب ريتيل 9 أصناف',
      items: [
        { itemCode: 'TR-IND-1', itemName: 'صنف صناعي كيك 1', equivalentFactor: 1.5 },
        { itemCode: 'TR-IND-2', itemName: 'صنف صناعي كيك 2', equivalentFactor: 2 },
        { itemCode: 'TR-IND-3', itemName: 'صنف صناعي كيك 3', equivalentFactor: 0.5 },
        { itemCode: 'TR-IND-4', itemName: 'صنف صناعي متنوع', equivalentFactor: 1.25 },
        { itemCode: 'TR-IND-5', itemName: 'صنف صناعي بارد', equivalentFactor: 1 },
        { itemCode: 'TR-COM-1', itemName: 'صنف تجاري ساخن 1', equivalentFactor: 1 },
        { itemCode: 'TR-COM-2', itemName: 'صنف تجاري ساخن 2', equivalentFactor: 1.5 },
        { itemCode: 'TR-COM-3', itemName: 'صنف تجاري بارد', equivalentFactor: 2 },
        { itemCode: 'TR-COM-4', itemName: 'صنف تجاري متنوع', equivalentFactor: 0.5 },
      ],
    }
  );

  // Set targets on أحمد زينهم and verify exact sold qtys + achievement % + KPI summary
  saveCompetitionTargets(topCompDb, topRetailComp.id, [
    {
      participantKey: 'SUP::التوب ريتيل::احمد زينهم',
      industrialTargetQty: 763,
      commercialTargetQty: 580.416,
    },
  ]);

  const topRes = getCompetitionAnalytics(topCompDb, adminUser, topRetailComp.id, { sector: 'التوب ريتيل' });
  const topSups = topRes.participants.filter((p) => p.roleKind === 'supervisor');
  assert.equal(topSups.length, 1);
  const zeinhomTop = topSups[0];
  assert.equal(zeinhomTop.employeeName, 'أحمد زينهم');
  assert.equal(zeinhomTop.industrialSoldQty, 381.5, 'أحمد زينهم industrial qty must equal exact SUM(QTY * factor) = 381.5');
  assert.equal(zeinhomTop.commercialSoldQty, 290.208, 'أحمد زينهم commercial qty must equal exact SUM(QTY * factor) = 290.208');
  assert.equal(zeinhomTop.soldStandardQty, 671.708);
  assert.equal(zeinhomTop.industrialAchievementPct, 50);
  assert.equal(zeinhomTop.commercialAchievementPct, 50);
  assert.equal(zeinhomTop.achievementPct, 50);

  assert.equal(topRes.summary.totalSelectedItems, 9);
  assert.equal(topRes.summary.totalIndustrialSoldQty, 381.5);
  assert.equal(topRes.summary.totalCommercialSoldQty, 290.208);
  assert.equal(topRes.summary.totalStandardSoldQty, 671.708);
  assert.equal(topRes.summary.overallAchievementPct, 50);

  // Competition including out-of-category item (`TR-OUT-IND` = ويفر) verifies supervisor excludes it while sector summary includes it
  const topCompWithOutCat = createCompetition(
    topCompDb,
    { id: 1 },
    {
      name: 'مسابقة التوب ريتيل مع صنف خارج الفئة',
      items: [
        { itemCode: 'TR-IND-1', itemName: 'صنف صناعي كيك 1', equivalentFactor: 1.5 },
        { itemCode: 'TR-OUT-IND', itemName: 'صنف صناعي خارج الفئات', equivalentFactor: 1 },
      ],
    }
  );
  const topOutRes = getCompetitionAnalytics(topCompDb, adminUser, topCompWithOutCat.id, { sector: 'التوب ريتيل' });
  const zeinhomOut = topOutRes.participants.find((p) => p.roleKind === 'supervisor')!;
  assert.equal(zeinhomOut.industrialSoldQty, 235, 'أحمد زينهم in التوب ريتيل now gets full sector sales (both groups), including TR-OUT-IND');
  assert.equal(topOutRes.summary.totalIndustrialSoldQty, 235, 'Sector summary includes all selected competition items sold in التوب ريتيل');

  // =========================================================================
  // 33. Comprehensive 6-Level Pre-Commit Diagnostic Audit
  //     - Clean workbook reports 6/6 clean levels
  //     - Workbook with gaps across all 6 levels (sector, department, supervision,
  //       sales_rep, branch, items_categories + DB competition factor check)
  //       reports exact affected counts, EGP values, and concrete examples
  //       while keeping canCommit === true (non-blocking)
  // =========================================================================
  assert.ok(topRetailRep.comprehensiveAudit, 'comprehensiveAudit must be present on every validation report');
  assert.equal(topRetailRep.comprehensiveAudit!.levels.length, 6);
  // Note: buildTopRetailWb intentionally sets `غير محدد` / blank supervisor on TR-C2 / TR-B2, so supervision catches it while the other 5 levels are clean!
  assert.equal(topRetailRep.comprehensiveAudit!.cleanLevelsCount, 5);
  assert.equal(topRetailRep.comprehensiveAudit!.warningLevelsCount, 1);
  assert.equal(topRetailRep.comprehensiveAudit!.levels.find((l) => l.key === 'supervision')?.hasIssues, true);

  // Completely clean workbook -> 6/6 clean levels
  const cleanRep = validateExcelBuffer(
    buildCentralRegWb(false).length ? (() => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S3', 'التوب ريتيل']]), 'القطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوب ريتيل', 100000]]), 'اهداف القطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'], ['C-1', 'سلسلة 1', 'إدارة 1', 'أحمد زينهم', 'التوب ريتيل']]), 'تعريف الادارات والقطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'], ['التوب ريتيل', 'B-1', 'فرع 1', 'C-1', 'سلسلة 1', 'R-1', 'مندوب 1', 'أحمد زينهم', 5000]]), 'تعريف الفروع و الاهداف');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'], ['R-1', 'مندوب 1', 'التوب ريتيل', 'أحمد زينهم', 5000]]), 'تعريف مندوبى البيع');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف التوب ريتيل'], ['I-1', 'صنف 1', 'صناعى', 'بسكويت', 'كيك + حلويات']]), 'تعريف الاصناف');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'], ['B-1', 'C-1', '2026-11-28', 'R-1', 100, 1000]]), 'VF05N (2)');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'], ['2026-11-28', 'C-1', 'I-1', 'R-1', 10, 100, 1000]]), 'Zsales_Price (2)');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'], ['التوب ريتيل', 'مشرف قطاع', 'SUP-1', 'أحمد زينهم', 'كيك + حلويات', 0]]), 'اهداف الفئات');
      return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
    })() : Buffer.alloc(0),
    'Clean_6_Of_6.xlsx'
  );
  assert.equal(cleanRep.comprehensiveAudit!.cleanLevelsCount, 6);
  assert.equal(cleanRep.comprehensiveAudit!.warningLevelsCount, 0);
  assert.equal(cleanRep.comprehensiveAudit!.hasAnyIssues, false);

  // Sales rep without a fixed supervisor in `تعريف مندوبى البيع` must NOT be treated as an error or audit issue
  const repNoSupRep = validateExcelBuffer(
    (() => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S3', 'التوب ريتيل']]), 'القطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوب ريتيل', 100000]]), 'اهداف القطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'], ['C-1', 'سلسلة 1', 'إدارة 1', 'أحمد زينهم', 'التوب ريتيل']]), 'تعريف الادارات والقطاعات');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'], ['التوب ريتيل', 'B-1', 'فرع 1', 'C-1', 'سلسلة 1', 'R-1', 'مندوب 1', 'أحمد زينهم', 5000]]), 'تعريف الفروع و الاهداف');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'], ['R-1', 'مندوب 1', 'التوب ريتيل', '', 5000]]), 'تعريف مندوبى البيع');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف التوب ريتيل'], ['I-1', 'صنف 1', 'صناعى', 'بسكويت', 'كيك + حلويات']]), 'تعريف الاصناف');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'], ['B-1', 'C-1', '2026-11-28', 'R-1', 100, 1000]]), 'VF05N (2)');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'], ['2026-11-28', 'C-1', 'I-1', 'R-1', 10, 100, 1000]]), 'Zsales_Price (2)');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'], ['التوب ريتيل', 'مشرف قطاع', 'SUP-1', 'أحمد زينهم', 'كيك + حلويات', 0]]), 'اهداف الفئات');
      return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
    })(),
    'Clean_RepNoSup.xlsx'
  );
  assert.equal(repNoSupRep.errors.length, 0);
  assert.equal(repNoSupRep.canCommit, true);
  assert.equal(repNoSupRep.comprehensiveAudit!.cleanLevelsCount, 6);
  assert.equal(repNoSupRep.comprehensiveAudit!.warningLevelsCount, 0);
  assert.equal(repNoSupRep.comprehensiveAudit!.levels.find((l) => l.key === 'sales_rep')?.hasIssues, false);

  // Inject an active competition with a zero-factor item in topCompDb to verify Level 6 checks active competitions via db
  topCompDb
    .prepare(
      `INSERT INTO competition_items (competition_id, item_code, item_name, equivalent_factor)
       VALUES (?, 'COMP-ZERO-FAC', 'صنف بمعامل صفر', 0)`
    )
    .run(topRetailComp.id);

  const buildAuditGapsWb = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S3', 'التوب ريتيل'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوب ريتيل', 100000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['CH-OK', 'سلسلة سليمة', 'إدارة التجزئة', 'أحمد زينهم', 'التوب ريتيل'],
        ['CH-NODEPT', 'سلسلة بلا إدارة', '', 'أحمد زينهم', 'التوب ريتيل'],
        ['CH-NOSUP', 'سلسلة بلا مشرف', 'إدارة التجزئة', 'غير محدد', 'التوب ريتيل'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
        ['التوب ريتيل', 'BR-OK', 'فرع سليم', 'CH-OK', 'سلسلة سليمة', 'REP-OK', 'مندوب سليم', 'أحمد زينهم', 5000],
        ['التوب ريتيل', 'BR-NOSUP', 'فرع بلا مشرف', 'CH-NOSUP', 'سلسلة بلا مشرف', 'REP-NOSUP', 'مندوب بلا مشرف', '', 2000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['REP-OK', 'مندوب سليم', 'التوب ريتيل', 'أحمد زينهم', 5000],
        ['REP-NOSUP', 'مندوب بلا مشرف', 'التوب ريتيل', '', 2000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف التوب ريتيل'],
        ['IT-OK', 'صنف سليم', 'صناعى', 'بسكويت', 'كيك + حلويات'],
        ['IT-NOCLASS', 'صنف بلا تصنيف', '', 'بسكويت', 'كيك + حلويات'],
        ['IT-NOSECCAT', 'صنف بلا فئة توب', 'تجارى', 'مشروبات', ''],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['BR-OK', 'CH-OK', '2026-11-28', 'REP-OK', 100, 1000],
        ['BR-UNKNOWN', 'UNL-CH', '2026-11-28', 'REP-UNKNOWN', 50, 1250],
        ['BR-OK', 'CH-NODEPT', '2026-11-28', 'REP-OK', 20, 500],
        ['BR-NOSUP', 'CH-NOSUP', '2026-11-28', 'REP-NOSUP', 10, 300],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-11-28', 'CH-OK', 'IT-OK', 'REP-OK', 10, 100, 1000],
        ['2026-11-28', 'UNL-CH', 'ITEM-404', 'REP-UNKNOWN', 5, 50, 750],
        ['2026-11-28', 'CH-OK', 'IT-NOCLASS', 'REP-OK', 4, 20, 400],
        ['2026-11-28', 'CH-OK', 'IT-NOSECCAT', 'REP-OK', 3, 15, 350],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'كيك + حلويات', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'فئة غير موجودة بالاصناف', 0],
      ]),
      'اهداف الفئات'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const auditRep = validateExcelBuffer(buildAuditGapsWb(), 'Audit_Gaps.xlsx', [], topCompDb);
  assert.equal(auditRep.canCommit, true, 'Diagnostic 6-level audit must NEVER block canCommit');
  const audit = auditRep.comprehensiveAudit!;
  assert.ok(audit);
  assert.equal(audit.levels.length, 6);
  assert.equal(audit.warningLevelsCount, 6, 'All 6 levels should flag the deliberate test gaps');
  assert.equal(audit.cleanLevelsCount, 0);

  const lvlByKey = Object.fromEntries(audit.levels.map((l) => [l.key, l]));
  assert.ok(lvlByKey.sector.hasIssues && lvlByKey.sector.affectedSalesValue === 2000);
  assert.ok(lvlByKey.sector.examples.some((ex) => ex.codeOrName.includes('UNL-CH')));

  assert.ok(lvlByKey.department.hasIssues);
  assert.ok(lvlByKey.department.examples.some((ex) => ex.codeOrName.includes('CH-NODEPT')));

  assert.ok(lvlByKey.supervision.hasIssues);
  assert.ok(lvlByKey.supervision.examples.some((ex) => ex.codeOrName.includes('CH-NOSUP')));

  assert.ok(lvlByKey.sales_rep.hasIssues && lvlByKey.sales_rep.affectedSalesValue === 2000);
  assert.ok(lvlByKey.sales_rep.examples.some((ex) => ex.codeOrName.includes('REP-UNKNOWN')));

  assert.ok(lvlByKey.branch.hasIssues && lvlByKey.branch.affectedSalesValue === 1250);
  assert.ok(lvlByKey.branch.examples.some((ex) => ex.codeOrName.includes('BR-UNKNOWN')));

  assert.ok(lvlByKey.items_categories.hasIssues);
  assert.ok(lvlByKey.items_categories.examples.some((ex) => ex.codeOrName.includes('ITEM-404')));
  assert.ok(lvlByKey.items_categories.examples.some((ex) => ex.codeOrName.includes('IT-NOCLASS')));
  assert.ok(lvlByKey.items_categories.examples.some((ex) => ex.codeOrName.includes('IT-NOSECCAT')));
  assert.ok(lvlByKey.items_categories.examples.some((ex) => ex.codeOrName.includes('COMP-ZERO-FAC')));

  // =========================================================================
  // 34. Code Normalization Across Sheets + Same-Code Branch/Chain + Multi-Sector مدير إدارة
  // =========================================================================
  assert.equal(normalizeCode("  '001050 "), '001050');
  assert.equal(stripLeadingZeros("  '001050 "), '1050');
  assert.equal(canonicalCompareCode("  '001050 "), '1050');
  assert.equal(normalizeCode('1,050.00'), '1050');
  assert.equal(normalizeCode('1.05E+3'), '1050');
  assert.equal(canonicalCompareCode('  br-01 '), 'BR-01');

  const buildNormAndMultiSectorWb = (badDeptMgrRows = false): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['SEC-1', 'التوريد المباشر'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهرى'],
        ['التوريد المباشر', 50000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        // Chain code with leading apostrophe, leading zeros, and whitespace
        [" '001050 ", 'سلسلة النور', 'ادارة المباشر', 'التوريد المباشر', 'أحمد زينهم'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود السلسلة', 'كود المندوب', 'اسم المشرف', 'الهدف'],
        // Branch shares exact same code (1050 vs '001050) with chain/dept and leaves chain code blank
        [1050, 'فرع النور الرئيسي', 'التوريد المباشر', '', '  00700 ', 'أحمد زينهم', 25000],
        // Branch formatted with comma & decimal .00 referencing chain in scientific notation 1.05E+3
        ['1,051.00', 'فرع النور 2', 'التوريد المباشر', '1.05E+3', '0700.0', 'أحمد زينهم', 25000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['700', 'محمد حسن', 'التوريد المباشر', 'أحمد زينهم', 50000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
        ["'0004501", 'بسكويت سادة', 'صناعى', 'بسكويت', 'بسكويت', 'بسكويت'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['1,050.00', '1.05E+3', '2026-11-28', '700.00', 140, 1000],
        ['001051', ' 1050 ', '2026-11-28', "'00700", 70, 500],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-11-28', ' 1050 ', '4.501E+3', '00700', 10, 140, 1000],
        ['2026-11-28', '001050', '4,501.00', ' 700 ', 5, 70, 500],
      ]),
      'Zsales_Price (2)'
    );
    const catRows = badDeptMgrRows
      ? [
          ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
          ['', 'مدير إدارة', 'DM-1', 'عبدالستار مصطفى', 'فئة غير صالحة تماما', 5000],
          ['', 'مدير إدارة', 'DM-1', 'عبدالستار مصطفى', 'بسكويت', 'قيمة نصية'],
          ['', 'مدير إدارة', '', '', 'بسكويت', 1000],
        ]
      : [
          ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
          ['', 'مدير إدارة', 'DM-1', 'عبدالستار مصطفى', 'بسكويت', 0],
        ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(catRows), 'اهداف الفئات');
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const cleanNormRep = validateExcelBuffer(buildNormAndMultiSectorWb(false), 'Norm_MultiSector_Clean.xlsx');
  assert.equal(cleanNormRep.canCommit, true);
  assert.equal(
    cleanNormRep.comprehensiveAudit!.cleanLevelsCount,
    6,
    `All 6 audit levels must be clean when codes normalize cleanly & multi-sector مدير إدارة has valid row; got warnings: ${JSON.stringify(cleanNormRep.comprehensiveAudit!.levels.filter((l) => l.hasIssues))}`
  );
  assert.equal(cleanNormRep.comprehensiveAudit!.warningLevelsCount, 0);
  assert.equal(cleanNormRep.linkStats.vf05nSectorUnlinkedRows, 0);
  assert.equal(cleanNormRep.linkStats.vf05nBranchUnlinkedRows, 0);

  const badDmRep = validateExcelBuffer(buildNormAndMultiSectorWb(true), 'Norm_MultiSector_InvalidFields.xlsx');
  assert.equal(badDmRep.canCommit, true);
  const badDmLevels = Object.fromEntries(badDmRep.comprehensiveAudit!.levels.map((l) => [l.key, l]));
  assert.ok(
    !badDmLevels.department.examples.some((ex) => ex.issueType.includes('قطاع غير معرف')),
    'Multi-sector مدير إدارة with blank sector MUST NOT trigger قطاع غير معرف false warning'
  );
  assert.ok(
    badDmLevels.department.examples.some((ex) => ex.issueType.includes('فئة غير مطابقة')),
    'Multi-sector مدير إدارة must still validate category name against defined items'
  );
  assert.ok(
    badDmLevels.department.examples.some((ex) => ex.issueType.includes('قيمة هدف غير صالحة')),
    'Multi-sector مدير إدارة must still validate numeric target value'
  );
  assert.ok(
    badDmLevels.department.examples.some((ex) => ex.issueType.includes('بدون اسم أو كود موظف')),
    'Multi-sector مدير إدارة must still validate employee identity presence'
  );
  assert.ok(
    badDmLevels.items_categories.examples.some((ex) => ex.codeOrName.includes('فئة غير صالحة تماما')),
    'Level 6 items_categories must also catch invalid category on multi-sector مدير إدارة'
  );

  // =========================================================================
  // 35. Compound Categories, Multi-Sector Supervisor Inference, Branch `الإدارة` & Doc Leading Zeros
  // =========================================================================
  const buildDiagnosticEdgeWb = (): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['SEC-1', 'التوريد المباشر'],
        ['SEC-2', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهرى'],
        ['التوريد المباشر', 50000],
        ['التوريد المركزي', 50000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['1050', 'سلسلة النور', 'ادارة المباشر', 'التوريد المباشر', 'عبد الستار علي'],
        ['2050', 'سلسلة المركز', 'ادارة المركزي', 'التوريد المركزي', 'عبدالستار علي'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود السلسلة', 'الإدارة', 'كود المندوب', 'اسم المشرف', 'الهدف'],
        // Branch uses dash placeholder '-' for كود السلسلة while `الإدارة` holds chain name 'سلسلة النور'
        ['1050', 'فرع النور', 'التوريد المباشر', '-', 'سلسلة النور', '700', 'عبد الستار علي', 25000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['700', 'محمد حسن', 'التوريد المباشر', 'عبد الستار علي', 50000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
        ['4501', 'بسكويت سادة', 'صناعى', 'بسكويت', 'بسكويت', 'بسكويت'],
        ['4502', 'حلاوة طحينية', 'تجارى', 'حلويات', 'حلويات', 'حلويات'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['0090012345', '1050', '1050', '2026-11-28', '700', 140, 1005],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['90012345', '2026-11-28', '1050', '4501', '700', 10, 140, 1000],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        // Supervisor spans two sectors (`التوريد المباشر + التوريد المركزي`) & assigned compound category `بسكويت + حلويات`
        ['التوريد المباشر + التوريد المركزي', 'مشرف قطاع', 'SUP-1', 'عبدالستار علي', 'بسكويت + حلويات', 10000],
      ]),
      'اهداف الفئات'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const edgeRep = validateExcelBuffer(buildDiagnosticEdgeWb(), 'Diagnostic_Edge.xlsx');
  assert.equal(edgeRep.canCommit, true);
  assert.equal(
    edgeRep.comprehensiveAudit!.cleanLevelsCount,
    6,
    `All 6 audit levels should be clean for compound category, compound supervisor sector, branch الإدارة name, & Arabic space normalization; got: ${JSON.stringify(edgeRep.comprehensiveAudit!.levels.filter((l) => l.hasIssues))}`
  );
  // Also verify Billing Document '0090012345' vs '90012345' reconciles as a single material_diff doc (NOT vf05n_only + zsales_only)
  const docRec = edgeRep.comparison.mismatchBreakdown?.docReconciliation;
  assert.ok(docRec);
  assert.equal(docRec.vf05nOnlyCount, 0, 'Leading-zero doc 0090012345 must match 90012345');
  assert.equal(docRec.zsalesOnlyCount, 0, 'Leading-zero doc 90012345 must match 0090012345');
  assert.equal(docRec.materialDiffCount, 1);

  // =========================================================================
  // 36. Transactions exportAll (multi-page > 50 rows with active filters)
  // =========================================================================
  db = createSeededTestDb();
  const txWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 100000],
      ['التوريد المركزي', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'],
      ['C1', 'سلسلة 1', 'إدارة 1', 'التوريد المباشر'],
      ['C2', 'سلسلة 2', 'إدارة 2', 'التوريد المركزي'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف'],
      ['B1', 'فرع 1', 'التوريد المباشر', 50000],
      ['B2', 'فرع 2', 'التوريد المركزي', 50000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع'],
      ['R1', 'مندوب 1', 'التوريد المباشر'],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف'],
      ['M1', 'صنف ألف'],
      ['M2', 'صنف باء'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(txWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    txWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'Material', 'New Total Tax', 'New Growth Value BD&T'],
      ['B1', 'C1', '2026-11-15', 'R1', 'M1', 14, 100],
    ]),
    'VF05N (2)'
  );
  const zRows: Array<Array<string | number>> = [
    ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
  ];
  for (let i = 1; i <= 125; i++) {
    zRows.push([`DOC-${String(i).padStart(4, '0')}`, '2026-11-15', 'C1', 'M1', 'R1', 2, 14, 100]);
  }
  for (let i = 1; i <= 15; i++) {
    zRows.push([`OTH-${String(i).padStart(4, '0')}`, '2026-11-20', 'C2', 'M2', 'R1', 3, 21, 150]);
  }
  XLSX.utils.book_append_sheet(txWb, XLSX.utils.aoa_to_sheet(zRows), 'Zsales_Price (2)');
  const txReport = validateExcelBuffer(XLSX.write(txWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'TxExportAll.xlsx');
  assert.equal(txReport.canCommit, true);
  commitValidatedImport(db, txReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const pagedTx = getSalesTransactions(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    startDate: '2026-11-01',
    endDate: '2026-11-18',
    search: 'DOC-',
    linkStatus: 'all',
    page: 1,
    pageSize: 50,
  });
  assert.equal(pagedTx.totalCount, 125);
  assert.equal(pagedTx.rows.length, 50);

  const exportedAllTx = getSalesTransactions(db, adminUser, {
    source: 'ZSALES',
    sector: 'التوريد المباشر',
    startDate: '2026-11-01',
    endDate: '2026-11-18',
    search: 'DOC-',
    linkStatus: 'all',
    exportAll: true,
  });
  assert.equal(exportedAllTx.totalCount, 125);
  assert.equal(exportedAllTx.rows.length, 125);
  assert.equal(
    exportedAllTx.rows.reduce((sum, r) => sum + r.quantity, 0),
    250
  );
  assert.equal(
    exportedAllTx.rows.reduce((sum, r) => sum + r.salesValue, 0),
    12500
  );

  // =========================================================================
  // 37. Branch Rep Code Normalization (leading zeros preserved + multi-rep + unlinked rep)
  // =========================================================================
  db = createSeededTestDb();
  const repNormWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(repNormWb, XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['S1', 'التوريد المباشر']]), 'القطاعات');
  XLSX.utils.book_append_sheet(repNormWb, XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 100000]]), 'اهداف القطاعات');
  XLSX.utils.book_append_sheet(
    repNormWb,
    XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع'], ['C1', 'سلسلة النيل', 'إدارة 1', 'التوريد المباشر']]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    repNormWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'الهدف'],
      ['B1', 'فرع بصفر بادئ', 'التوريد المباشر', 'C1', 'سلسلة النيل', "'00105", 'أحمد علي', 10000],
      ['B2', 'فرع متعدد المناديب', 'التوريد المباشر', 'C1', 'سلسلة النيل', '105', 'أحمد علي', 10000],
      ['B3', 'فرع بدون مندوب', 'التوريد المباشر', 'C1', 'سلسلة النيل', '', '', 5000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    repNormWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع'],
      ['105', 'أحمد علي', 'التوريد المباشر'],
      ['206', 'محمد حسن', 'التوريد المباشر'],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(repNormWb, XLSX.utils.aoa_to_sheet([['كود الصنف', 'اسم الصنف'], ['M1', 'صنف 1']]), 'تعريف الاصناف');
  XLSX.utils.book_append_sheet(repNormWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    repNormWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'Material', 'New Total Tax', 'New Growth Value BD&T'],
      ['D1', 'B1', 'C1', '2026-11-15', '105', 'M1', 14, 1000],
      ['D2', 'B1', 'C1', '2026-11-15', '00105', 'M1', 7, 500],
      ['D3', 'B2', 'C1', '2026-11-15', '105', 'M1', 14, 1000],
      ['D4', 'B2', 'C1', '2026-11-15', '206', 'M1', 7, 500],
      ['D5', 'B-UNLINKED', 'C1', '2026-11-15', ' 00105 ', 'M1', 0, 300],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    repNormWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      ['D1', '2026-11-15', 'C1', 'M1', '105', 10, 14, 1000],
    ]),
    'Zsales_Price (2)'
  );

  const repNormRep = validateExcelBuffer(XLSX.write(repNormWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'BranchRepNorm.xlsx');
  assert.equal(repNormRep.canCommit, true);
  commitValidatedImport(db, repNormRep.validationToken, { id: 1, fullName: 'مدير النظام' });

  const brNormOut = getBranchesAnalytics(db, adminUser, { source: 'VF05N', sector: 'ALL' });
  const b1 = brNormOut.branches.find((b) => b.branchCode === 'B1')!;
  assert.equal(b1.assignedRepCode, '00105', 'Intentional leading zeros must be preserved in display code');
  assert.equal(b1.assignedRepName, 'أحمد علي');
  assert.equal(b1.repBreakdowns.length, 1, '105 and 00105 must unify in repBreakdowns rather than duplicating');
  assert.equal(b1.repBreakdowns[0].repCode, '00105');

  const b2 = brNormOut.branches.find((b) => b.branchCode === 'B2')!;
  assert.equal(b2.assignedRepCode, '105');
  assert.equal(b2.assignedRepName, 'أحمد علي');
  assert.equal(b2.repBreakdowns.length, 2);

  const b3 = brNormOut.branches.find((b) => b.branchCode === 'B3')!;
  assert.equal(b3.assignedRepCode, '');
  assert.equal(b3.assignedRepName, '');
  assert.equal(b3.repBreakdowns.length, 0);

  assert.equal(brNormOut.unlinkedRecords.length, 1);
  assert.equal(brNormOut.unlinkedRecords[0].repCode, '00105');
  assert.equal(brNormOut.unlinkedRecords[0].repName, 'أحمد علي');

  // =========================================================================
  // 38. Returns & Bonus Analytics (`تحليل المرتجعات والبونص`)
  // =========================================================================
  db = createSeededTestDb();
  const rbWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'الجيش'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 20000],
      ['الجيش', 10000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['C1', 'سلسلة النيل', 'إدارة التوريد', 'خالد مشرف', 'التوريد المباشر'],
      ['C2', 'سلسلة الجيش', 'إدارة الجيش', 'طارق مشرف', 'الجيش'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'اسم المشرف', 'كود المندوب', 'اسم المندوب', 'الهدف'],
      ['B1', 'فرع النيل 1', 'التوريد المباشر', 'C1', 'سلسلة النيل', 'خالد مشرف', "'00105", 'أحمد علي', 10000],
      ['B2', 'فرع الجيش 1', 'الجيش', 'C2', 'سلسلة الجيش', 'طارق مشرف', '205', 'كريم سالم', 5000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['00105', 'أحمد علي', 'التوريد المباشر', 'خالد مشرف', 0],
      ['205', 'كريم سالم', 'الجيش', 'طارق مشرف', 0],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'تصنيف السلاسل', 'تصنيف الجيش'],
      ['ITM-1', 'بسكويت سادة', 'بسكويت', 'جيش بسكويت'],
      ['ITM-2', 'كيك شوكولاتة', 'كيك', 'جيش كيك'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(rbWb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'Material', 'Qty', 'New Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['INV-1', 'B1', 'C1', '2026-11-10', '00105', 'ITM-1', 100, 0, 10000, 9000], // avg unit price = 100
      ['RET-1', 'B1', 'C1', '2026-11-11', '00105', 'ITM-1', -10, 0, -1000, -900], // return
      ['BON-1', 'B1', 'C1', '2026-11-12', '00105', 'ITM-1', 5, 0, 0, 0], // bonus (5 * 100 = 500 estimated)
      ['INV-2', 'B2', 'C2', '2026-11-13', '205', 'ITM-2', 50, 0, 5000, 4500],
      ['RET-2', 'B2', 'C2', '2026-11-14', '205', 'ITM-2', -5, 0, -500, -450], // army return
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    rbWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['INV-1', '2026-11-10', 'C1', 'ITM-1', '00105', 100, 0, 10000, 9000],
      ['RET-1', '2026-11-11', 'C1', 'ITM-1', '00105', -10, 0, -1000, -900],
      ['BON-1', '2026-11-12', 'C1', 'ITM-1', '00105', 5, 0, 0, 0],
      ['INV-2', '2026-11-13', 'C2', 'ITM-2', '205', 50, 0, 5000, 4500],
      ['RET-2', '2026-11-14', 'C2', 'ITM-2', '205', -5, 0, -500, -450],
    ]),
    'Zsales_Price (2)'
  );

  const rbReport = validateExcelBuffer(XLSX.write(rbWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'ReturnsBonus.xlsx');
  assert.equal(rbReport.canCommit, true);
  commitValidatedImport(db, rbReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const rbAdmin = getReturnsBonusAnalytics(db, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(rbAdmin.hasData, true);
  assert.equal(rbAdmin.rows.length, 3, 'Should detect 2 returns + 1 bonus row');
  const bonRow = rbAdmin.rows.find((r) => r.docNumber === 'BON-1')!;
  assert.equal(bonRow.isZeroSales, true);
  assert.equal(bonRow.isZeroNetSales, true);
  assert.equal(bonRow.isReturnFlag, false);
  assert.equal(bonRow.estimatedUnitPrice, 100, 'Average item unit price must estimate bonus value cleanly');
  assert.equal(bonRow.repCode, '00105', 'Rep code leading zeros must be preserved');
  assert.equal(bonRow.supervisorName, 'خالد مشرف');
  assert.equal(bonRow.categoryName, 'بسكويت');

  const retRow = rbAdmin.rows.find((r) => r.docNumber === 'RET-1')!;
  assert.equal(retRow.isReturnFlag, true);
  assert.equal(retRow.isNegativeQty, true);
  assert.equal(retRow.isNegativeValue, true);
  assert.equal(retRow.salesValue, -1000);

  const totalGrossFromBuckets = rbAdmin.scopeBuckets.reduce((s, b) => s + b.grossPositiveSales, 0);
  assert.equal(totalGrossFromBuckets, 15000, 'Scope buckets must hold exact positive gross sales (10000 + 5000)');

  // Verify RBAC isolation on Returns & Bonus
  const rbDirectUser = getReturnsBonusAnalytics(db, directUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(rbDirectUser.rows.length, 2, 'Direct supply user must only see Direct Supply return & bonus rows');
  assert.ok(rbDirectUser.rows.every((r) => r.sectorName === 'التوريد المباشر'));

  // =========================================================================
  // 39. Commission Preparation (`تحضير العمولات`) & Multi-Role Rules Engine
  // =========================================================================
  const commDefault = getCommissionsAnalytics(db, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(commDefault.hasData, true);

  // Sales Rep `أحمد علي` (`00105`): sales = 10000 - 1000 = 9000, target = 10000 => 90%
  const commRep1 = commDefault.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '00105')!;
  assert.ok(commRep1);
  assert.equal(commRep1.sales, 9000);
  assert.equal(commRep1.target, 10000);
  assert.equal(commRep1.achievementPct, 90);
  // Default sales_rep rule: min 80% -> 0.5%, high >= 100% -> 0.75%. At 90%, commission = 9000 * 0.5% = 45
  assert.equal(commRep1.eligible, true);
  assert.equal(commRep1.commissionAmount, 45);

  // Supervisor `خالد مشرف` in التوريد المباشر: sales = 9000, target = 10000 => 90%
  const commSup1 = commDefault.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'خالد مشرف')!;
  assert.ok(commSup1);
  assert.equal(commSup1.sales, 9000);
  assert.equal(commSup1.target, 10000);
  assert.equal(commSup1.achievementPct, 90);
  // Default supervisor rule: min 85% -> 0.25%. At 90%, commission = 9000 * 0.25% = 22.5
  assert.equal(commSup1.eligible, true);
  assert.equal(commSup1.commissionAmount, 22.5);

  // Multi-sector Department Manager `عبدالستار مصطفى`: التوريد المباشر (9000 / 20000) + الجيش (4500 / 10000) = 13500 / 30000 => 45%
  const commAbdel = commDefault.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('عبدالستار')
  )!;
  assert.ok(commAbdel);
  assert.equal(commAbdel.sales, 13500);
  assert.equal(commAbdel.target, 30000);
  assert.equal(commAbdel.achievementPct, 45);
  assert.equal(commAbdel.eligible, false, '45% is below default 90% min threshold for department_manager');
  assert.equal(commAbdel.commissionAmount, 0);

  // Save custom commission rules & verify persistence + standard_user authorization guard
  const customRules = getSavedCommissionRules(db);
  customRules.roles.sales_rep.highThresholdPct = 90;
  customRules.roles.sales_rep.highRatePct = 1.0;
  customRules.roles.sales_rep.fixedBonusOnTarget = 250;
  customRules.roles.department_manager.minAchievementPct = 40;
  customRules.roles.department_manager.baseRatePct = 0.5;

  assert.throws(
    () => saveCommissionRules(db, customRules, directUser),
    AuthorizationError,
    'Standard user must NOT be allowed to persist global commission rules'
  );

  const savedCustom = saveCommissionRules(db, customRules, adminUser);
  assert.equal(savedCustom.roles.sales_rep.fixedBonusOnTarget, 250);

  const commUpdated = getCommissionsAnalytics(db, adminUser, { source: 'VF05N', sector: 'ALL' });
  const repAfterCustom = commUpdated.participants.find((p) => p.roleKind === 'sales_rep' && p.employeeCode === '00105')!;
  // At 90% >= highThreshold 90%: 9000 * 1.0% + 250 = 340
  assert.equal(repAfterCustom.commissionAmount, 340);

  const abdelAfterCustom = commUpdated.participants.find(
    (p) => p.roleKind === 'department_manager' && p.employeeName.includes('عبدالستار')
  )!;
  // At 45% >= 40%: 13500 * 0.5% = 67.5
  assert.equal(abdelAfterCustom.eligible, true);
  assert.equal(abdelAfterCustom.commissionAmount, 67.5);

  // =========================================================================
  // 40. Mid-Year Sector Transfers via Incremental Monthly Uploads (Jan -> Feb)
  // =========================================================================
  const trDb = createSeededTestDb();

  // Month 1 (2026-01): Chain 0064000777, Branch 0064000111, Rep 00501 are in Direct Supply (`التوريد المباشر`)
  const janWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['SEC-1', 'التوريد المباشر'],
      ['SEC-2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 50000],
      ['التوريد المركزي', 80000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
      ['0064000777', 'سلسلة العهد', 'إدارة 1', 'التوريد المباشر', 'مشرف أول'],
      ['0064000888', 'سلسلة ثابتة', 'إدارة 2', 'التوريد المركزي', 'مشرف ثاني'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
      ['التوريد المباشر', '0064000111', 'فرع العهد 1', '64000777', 'سلسلة العهد', '00501', 'مندوب منقول', 'مشرف أول', 40000],
      ['التوريد المركزي', '0064000222', 'فرع ثابت', '64000888', 'سلسلة ثابتة', '502', 'مندوب ثابت', 'مشرف ثاني', 20000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
      ['00501', 'مندوب منقول', 'التوريد المباشر', 'مشرف أول', 40000],
      ['502', 'مندوب ثابت', 'التوريد المركزي', 'مشرف ثاني', 20000],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التجزئة المميزة', 'تصنيف A'],
      ['ITM-COM', 'صنف تجاري', 'بسكويت', 'بسكويت', 'بسكويت', 'تجارى'],
      ['ITM-IND', 'صنف صناعي', 'ويفر', 'ويفر', 'ويفر', 'صناعى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
      ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ['direct.user', 'مدير المباشر', 'direct@company.com', 'مستخدم قطاعي', 'التوريد المباشر'],
    ]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مشرف مبيعات', '11', 'مشرف أول', 'بسكويت', 0],
      ['التوريد المباشر', 'مشرف مبيعات', '11', 'مشرف أول', 'ويفر', 0],
    ]),
    'اهداف الفئات'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['INV-JAN-1', '0064000777', '0064000111', '2026-01-15', '501', 'ITM-COM', 500, 0, 50000, 45000],
      ['RET-JAN-1', '0064000777', '0064000111', '2026-01-20', '00501', 'ITM-COM', -5, 0, -500, -450],
      ['BON-JAN-1', '0064000777', '0064000111', '2026-01-21', '00501', 'ITM-COM', 2, 0, 0, 0],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    janWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['ZS-JAN-1', '2026-01-15', '0064000777', 'ITM-COM', '00501', 300, 0, 30000, 27000],
      ['ZS-JAN-2', '2026-01-16', '0064000777', 'ITM-IND', '501', 200, 0, 20000, 18000],
    ]),
    'Zsales_Price (2)'
  );

  const janReport = validateExcelBuffer(XLSX.write(janWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'Jan2026.xlsx', [], trDb);
  assert.equal(janReport.canCommit, true, `Jan transfer workbook should validate cleanly: ${JSON.stringify(janReport.errors)}`);
  commitValidatedImport(trDb, janReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Month 2 (2026-02): Chain 0064000777, Branch 0064000111, Rep 00501 transfer to Central Supply (`التوريد المركزي`) under `مشرف ثاني`
  const febWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['SEC-1', 'التوريد المباشر'],
      ['SEC-2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 50000],
      ['التوريد المركزي', 80000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
      ['0064000777', 'سلسلة العهد', 'إدارة 2', 'التوريد المركزي', 'مشرف ثاني'],
      ['0064000888', 'سلسلة ثابتة', 'إدارة 2', 'التوريد المركزي', 'مشرف ثاني'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
      ['التوريد المركزي', '0064000111', 'فرع العهد 1', '64000777', 'سلسلة العهد', '00501', 'مندوب منقول', 'مشرف ثاني', 60000],
      ['التوريد المركزي', '0064000222', 'فرع ثابت', '64000888', 'سلسلة ثابتة', '502', 'مندوب ثابت', 'مشرف ثاني', 20000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
      ['00501', 'مندوب منقول', 'التوريد المركزي', 'مشرف ثاني', 60000],
      ['502', 'مندوب ثابت', 'التوريد المركزي', 'مشرف ثاني', 20000],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التجزئة المميزة', 'تصنيف A'],
      ['ITM-COM', 'صنف تجاري', 'بسكويت', 'بسكويت', 'بسكويت', 'تجارى'],
      ['ITM-IND', 'صنف صناعي', 'ويفر', 'ويفر', 'ويفر', 'صناعى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
      ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ['direct.user', 'مدير المباشر', 'direct@company.com', 'مستخدم قطاعي', 'التوريد المباشر'],
    ]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مشرف مبيعات', '11', 'مشرف أول', 'بسكويت', 0],
      ['التوريد المباشر', 'مشرف مبيعات', '11', 'مشرف أول', 'ويفر', 0],
      ['التوريد المركزي', 'مشرف مبيعات', '22', 'مشرف ثاني', 'بسكويت', 0],
      ['التوريد المركزي', 'مشرف مبيعات', '22', 'مشرف ثاني', 'ويفر', 0],
    ]),
    'اهداف الفئات'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['INV-FEB-1', '0064000777', '0064000111', '2026-02-10', '00501', 'ITM-COM', 700, 0, 70000, 63000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    febWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['ZS-FEB-1', '2026-02-10', '0064000777', 'ITM-COM', '00501', 700, 0, 70000, 63000],
    ]),
    'Zsales_Price (2)'
  );

  const febReport = validateExcelBuffer(
    XLSX.write(febWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'Feb2026.xlsx',
    getActiveSalesPeriods(trDb),
    trDb
  );
  assert.equal(febReport.canCommit, true, `Feb transfer workbook should validate cleanly: ${JSON.stringify(febReport.errors)}`);
  commitValidatedImport(trDb, febReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const activePeriodsTr = getActiveSalesPeriods(trDb);
  assert.deepEqual(activePeriodsTr.sort(), ['2026-01', '2026-02']);

  // Dashboard Summary across full year must preserve Jan under Direct (49,500) & Feb under Central (70,000)
  const trSummaryAll = getDashboardSummary(trDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  const trDirCard = trSummaryAll.sectors.find((s) => s.sectorName === 'التوريد المباشر')!;
  const trCenCard = trSummaryAll.sectors.find((s) => s.sectorName === 'التوريد المركزي')!;
  assert.equal(trDirCard.sales, 49500, 'Jan sales must stay attributed to التوريد المباشر');
  assert.equal(trCenCard.sales, 70000, 'Feb sales must be attributed to التوريد المركزي');

  // Filtering dashboard strictly to Jan should credit 100% to Direct and 0 to Central
  const trSummaryJan = getDashboardSummary(trDb, adminUser, {
    source: 'VF05N',
    sector: 'ALL',
    startDate: '2026-01-01',
    endDate: '2026-01-31',
  });
  assert.equal(trSummaryJan.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.sales, 49500);
  assert.equal(trSummaryJan.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.sales, 0);

  // RBAC: Standard user of Direct Supply must see ONLY Jan's 49,500 and never Feb's 70,000
  const trDirectRbac = getDashboardSummary(trDb, directUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(trDirectRbac.kpis.privateMarketsSales, 49500);
  assert.equal(trDirectRbac.sectors.length, 1);

  // Chains Breakdown: Direct filter vs Central filter vs ALL
  const trChainsDir = getDepartmentsChainsBreakdown(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر' });
  assert.equal(trChainsDir.length, 1);
  assert.equal(trChainsDir[0].supervisorName, 'مشرف أول');
  assert.equal(trChainsDir[0].sales, 49500);
  assert.equal(trChainsDir[0].commercialSales, 49500);

  const trChainsDirZs = getDepartmentsChainsBreakdown(trDb, adminUser, { source: 'ZSALES', sector: 'التوريد المباشر' });
  assert.equal(trChainsDirZs.length, 1);
  assert.equal(trChainsDirZs[0].supervisorName, 'مشرف أول');
  assert.equal(trChainsDirZs[0].commercialSales, 30000);
  assert.equal(trChainsDirZs[0].industrialSales, 20000);

  const trChainsCen = getDepartmentsChainsBreakdown(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي' });
  const movedChainCen = trChainsCen.find((c) => c.chainName === 'سلسلة العهد')!;
  assert.ok(movedChainCen);
  assert.equal(movedChainCen.supervisorName, 'مشرف ثاني');
  assert.equal(movedChainCen.sales, 70000);
  assert.equal(movedChainCen.commercialSales, 70000);

  const trChainsAll = getDepartmentsChainsBreakdown(trDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(trChainsAll.filter((c) => c.chainName === 'سلسلة العهد').length, 2, 'ALL chains view must keep 1 period-row per sector');

  // Branches Analytics: Direct filter vs Central filter vs ALL (no target double counting + diagnostics parity)
  const trBranchesDir = getBranchesAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر' });
  assert.equal(trBranchesDir.branches.length, 1);
  assert.equal(trBranchesDir.branches[0].sales, 49500);
  assert.equal(trBranchesDir.branches[0].supervisorName, 'مشرف أول');
  assert.equal(trBranchesDir.branches[0].target, 0, 'Transferred-out historical branch row must not double-count current target');

  const trBranchesCen = getBranchesAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي' });
  const movedBrCen = trBranchesCen.branches.find((b) => b.branchCode === '0064000111')!;
  assert.equal(movedBrCen.sales, 70000);
  assert.equal(movedBrCen.supervisorName, 'مشرف ثاني');
  assert.equal(movedBrCen.target, 60000);

  const trBranchesAll = getBranchesAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  const movedBrRowsAll = trBranchesAll.branches.filter((b) => b.branchCode === '0064000111');
  assert.equal(movedBrRowsAll.length, 2);
  assert.equal(movedBrRowsAll.reduce((s, r) => s + r.target, 0), 60000);
  assert.equal(movedBrRowsAll.reduce((s, r) => s + r.sales, 0), 119500);

  // Reps Analytics: Direct filter (non-external + Jan target 40k), Central filter (60k), ALL narrowed Jan, and ALL full year
  const trRepsDir = getRepsAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر', targetMode: 'auto' });
  const rep501Dir = trRepsDir.find((r) => r.repCode === '00501')!;
  assert.ok(rep501Dir);
  assert.equal(rep501Dir.isExternalSector, false, 'Transferred rep must NOT be treated as external guest in historical sector');
  assert.equal(rep501Dir.sectorName, 'التوريد المباشر');
  assert.equal(rep501Dir.supervisorName, 'مشرف أول');
  assert.equal(rep501Dir.sales, 49500);
  assert.equal(rep501Dir.target, 40000);

  const trRepsCen = getRepsAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي', targetMode: 'auto' });
  const rep501Cen = trRepsCen.find((r) => r.repCode === '00501')!;
  assert.equal(rep501Cen.isExternalSector, false);
  assert.equal(rep501Cen.sectorName, 'التوريد المركزي');
  assert.equal(rep501Cen.supervisorName, 'مشرف ثاني');
  assert.equal(rep501Cen.sales, 70000);
  assert.equal(rep501Cen.target, 60000);

  const trRepsAllJan = getRepsAnalytics(trDb, adminUser, {
    source: 'VF05N',
    sector: 'ALL',
    startDate: '2026-01-01',
    endDate: '2026-01-31',
    targetMode: 'auto',
  });
  const rep501JanAll = trRepsAllJan.find((r) => r.repCode === '00501')!;
  assert.equal(rep501JanAll.sectorName, 'التوريد المباشر');
  assert.equal(rep501JanAll.supervisorName, 'مشرف أول');
  assert.equal(rep501JanAll.target, 40000);

  const trRepsAll = getRepsAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'ALL', targetMode: 'auto' });
  assert.equal(trRepsAll.filter((r) => r.repCode === '00501').length, 1, 'ALL view must stay deduplicated per repCode');
  assert.equal(
    trRepsAll.reduce((s, r) => s + r.branchCount, 0),
    trBranchesAll.diagnostics.totalTargetedAssignedBranches,
    'Smart Auditor BRANCH_REP_COUNT_DIFF parity must remain exact'
  );

  // Transactions exportAll parity per sector
  const trTxDir = getSalesTransactions(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر', exportAll: true });
  assert.equal(trTxDir.rows.length, 3);
  assert.ok(trTxDir.rows.every((r) => r.billingDate.startsWith('2026-01')));
  const trTxCen = getSalesTransactions(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المركزي', exportAll: true });
  assert.equal(trTxCen.rows.length, 1);
  assert.equal(trTxCen.rows[0].docNumber, 'INV-FEB-1');

  // Item Categories Analytics: supervisor rows in both sectors reflect exact historical sales
  const trCatDir = getItemCategoriesAnalytics(trDb, adminUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر',
    jobTitle: 'مشرف مبيعات',
  });
  const sup1CatSales = trCatDir.rows
    .filter((r) => r.employeeName === 'مشرف أول')
    .reduce((s, r) => s + r.sales, 0);
  assert.equal(Number(sup1CatSales.toFixed(2)), 49500);

  // Returns & Bonus Analytics
  const trRbDir = getReturnsBonusAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'التوريد المباشر' });
  assert.equal(trRbDir.rows.length, 2, 'Jan return and bonus must both stay attributed to Direct Supply');
  assert.ok(trRbDir.rows.every((r) => r.supervisorName === 'مشرف أول'));

  // Commissions Analytics
  const trComm = getCommissionsAnalytics(trDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  const trSup1Comm = trComm.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'مشرف أول')!;
  const trSup2Comm = trComm.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'مشرف ثاني')!;
  assert.ok(trSup1Comm);
  assert.equal(trSup1Comm.sectorName, 'التوريد المباشر');
  assert.equal(trSup1Comm.sales, 49500);
  assert.equal(trSup2Comm.sectorName, 'التوريد المركزي');
  assert.equal(trSup2Comm.sales, 70000);

  // Competitions Analytics
  const trComp = createCompetition(trDb, { id: 1 }, {
    name: 'مسابقة النقل القطاعي',
    items: [
      { itemCode: 'ITM-COM', itemName: 'صنف تجاري', equivalentFactor: 1 },
      { itemCode: 'ITM-IND', itemName: 'صنف صناعي', equivalentFactor: 1 },
    ],
  });
  const trCompDir = getCompetitionAnalytics(trDb, adminUser, trComp.id, {
    sector: 'التوريد المباشر',
  });
  const compSup1 = trCompDir.participants.find((r) => r.roleKind === 'supervisor' && r.employeeName === 'مشرف أول')!;
  assert.ok(compSup1);
  assert.equal(compSup1.commercialSoldQty, 300);
  assert.equal(compSup1.industrialSoldQty, 200);
  assert.equal(compSup1.soldStandardQty, 500);

  // =========================================================================
  // 41. Single Full-Year Workbook with Period Columns & `سجل نقل القطاعات` Sheet
  // =========================================================================
  const fyDb = createSeededTestDb();

  const fyWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['SEC-1', 'التوريد المباشر'],
      ['SEC-2', 'التوريد المركزي'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 50000],
      ['التوريد المركزي', 60000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف', 'تاريخ السريان'],
      ['0064000900', 'سلسلة التحول', 'إدارة يناير', 'التوريد المباشر', 'مشرف يناير', '2026-01-01'],
      ['0064000900', 'سلسلة التحول', 'إدارة مارس', 'التوريد المركزي', 'مشرف مارس', '2026-03-01'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
      ['التوريد المركزي', '0064000910', 'فرع التحول', '0064000900', 'سلسلة التحول', '900', 'مندوب التحول', 'مشرف مارس', 60000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
      ['900', 'مندوب التحول', 'التوريد المركزي', 'مشرف مارس', 60000],
    ]),
    'تعريف مندوبى البيع'
  );
  // Optional transfer history sheet covering Jan-Feb effective range before March move
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['نوع الكيان', 'كود الكيان', 'اسم الكيان', 'القطاع', 'اسم المشرف', 'من تاريخ', 'إلى تاريخ'],
      ['فرع', '0064000910', 'فرع التحول', 'التوريد المباشر', 'مشرف يناير', '2026-01-01', '2026-02-28'],
      ['مندوب', '900', 'مندوب التحول', 'التوريد المباشر', 'مشرف يناير', '2026-01-01', '2026-02-28'],
    ]),
    'سجل نقل القطاعات'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التجزئة المميزة', 'تصنيف A'],
      ['ITM-900', 'صنف سنوي', 'بسكويت', 'بسكويت', 'بسكويت', 'تجارى'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
      ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ['direct.user', 'مدير المباشر', 'direct@company.com', 'مستخدم قطاعي', 'التوريد المباشر'],
    ]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['التوريد المباشر', 'مشرف مبيعات', '91', 'مشرف يناير', 'بسكويت', 0],
      ['التوريد المركزي', 'مشرف مبيعات', '92', 'مشرف مارس', 'بسكويت', 0],
    ]),
    'اهداف الفئات'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['FY-JAN', '0064000900', '0064000910', '2026-01-15', '900', 'ITM-900', 300, 0, 30000, 27000],
      ['FY-FEB', '0064000900', '0064000910', '2026-02-15', '900', 'ITM-900', 200, 0, 20000, 18000],
      ['FY-MAR', '0064000900', '0064000910', '2026-03-15', '900', 'ITM-900', 600, 0, 60000, 54000],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    fyWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['FY-ZS-1', '2026-01-15', '0064000900', 'ITM-900', '900', 300, 0, 30000, 27000],
      ['FY-ZS-2', '2026-02-15', '0064000900', 'ITM-900', '900', 200, 0, 20000, 18000],
      ['FY-ZS-3', '2026-03-15', '0064000900', 'ITM-900', '900', 600, 0, 60000, 54000],
    ]),
    'Zsales_Price (2)'
  );

  const fyReport = validateExcelBuffer(XLSX.write(fyWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer, 'FullYearTransfers.xlsx', [], fyDb);
  assert.equal(fyReport.canCommit, true, `Full-year workbook with transfer history sheet should validate cleanly: ${JSON.stringify(fyReport.errors)}`);
  commitValidatedImport(fyDb, fyReport.validationToken, { id: 1, fullName: 'مدير النظام' });

  const fySummary = getDashboardSummary(fyDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(fySummary.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.sales, 50000, 'Jan + Feb must resolve to التوريد المباشر');
  assert.equal(fySummary.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.sales, 60000, 'Mar must resolve to التوريد المركزي');

  const fyAudit = runSmartAudit(fyDb, adminUser);
  assert.equal(fyAudit.summaryCounts.total, 0, `Smart Audit should pass cleanly on transferred entities (${fyAudit.aiSummary})`);

  // =========================================================================
  // 42. Multi-Sector & Multi-Period Branch Definitions in Pre-Upload Check
  //     (No false DUPLICATE_BRANCH_CODE when Sector or Period differs;
  //      genuine warning only when full composite key matches)
  // =========================================================================
  const multiSecBranchDb = createSeededTestDb();
  const multiSecCodes = ['64000621', '64000646', '64000773', '64000806', '64001071'];
  const buildMultiSecBranchWb = (opts: { includePeriodCol: boolean; addTrueDuplicate?: boolean }) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['SEC-1', 'التوريد المباشر'],
        ['SEC-2', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 100000],
        ['التوريد المركزي', 150000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['00770001', 'سلسلة مباشر', 'إدارة مباشر', 'التوريد المباشر', 'مشرف مباشر'],
        ['00770002', 'سلسلة مركزي', 'إدارة مركزي', 'التوريد المركزي', 'مشرف مركزي'],
      ]),
      'تعريف الادارات والقطاعات'
    );

    const branchHeader = opts.includePeriodCol
      ? ['القطاع', 'الفترة', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع']
      : ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'];

    const branchRowsAoA: (string | number)[][] = [branchHeader];
    multiSecCodes.forEach((code, idx) => {
      if (opts.includePeriodCol) {
        branchRowsAoA.push(['التوريد المباشر', '2026-01', code, `فرع منقول ${idx + 1}`, '00770001', 'سلسلة مباشر', '801', 'مندوب مباشر', 'مشرف مباشر', 10000]);
        // Same branch code & SAME sector in a DIFFERENT period (`2026-02`), plus cross-sector transfer in `2026-03`
        if (idx === 0) {
          branchRowsAoA.push(['التوريد المباشر', '2026-02', code, `فرع منقول ${idx + 1}`, '00770001', 'سلسلة مباشر', '801', 'مندوب مباشر', 'مشرف مباشر', 12000]);
        }
        branchRowsAoA.push(['التوريد المركزي', '2026-03', `00${code}`, `فرع منقول ${idx + 1}`, '00770002', 'سلسلة مركزي', '802', 'مندوب مركزي', 'مشرف مركزي', 20000]);
      } else {
        branchRowsAoA.push(['التوريد المباشر', code, `فرع متعدد ${idx + 1}`, '00770001', 'سلسلة مباشر', '801', 'مندوب مباشر', 'مشرف مباشر', 10000]);
        branchRowsAoA.push(['التوريد المركزي', `00${code}`, `فرع متعدد ${idx + 1}`, '00770002', 'سلسلة مركزي', '802', 'مندوب مركزي', 'مشرف مركزي', 20000]);
      }
    });
    if (opts.addTrueDuplicate) {
      if (opts.includePeriodCol) {
        branchRowsAoA.push(['التوريد المباشر', '2026-01', '0064000621', 'فرع منقول 1 مكرر', '00770001', 'سلسلة مباشر', '801', 'مندوب مباشر', 'مشرف مباشر', 5000]);
      } else {
        branchRowsAoA.push(['التوريد المباشر', '0064000621', 'فرع متعدد 1 مكرر', '00770001', 'سلسلة مباشر', '801', 'مندوب مباشر', 'مشرف مباشر', 5000]);
      }
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(branchRowsAoA), 'تعريف الفروع و الاهداف');

    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
        ['801', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 50000],
        ['802', 'مندوب مركزي', 'التوريد المركزي', 'مشرف مركزي', 100000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التجزئة المميزة', 'تصنيف A'],
        ['ITM-MS1', 'صنف متعدد القطاعات', 'بسكويت', 'بسكويت', 'بسكويت', 'تجارى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
        ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مشرف مبيعات', '71', 'مشرف مباشر', 'بسكويت', 0],
        ['التوريد المركزي', 'مشرف مبيعات', '72', 'مشرف مركزي', 'بسكويت', 0],
      ]),
      'اهداف الفئات'
    );

    const vfRows: (string | number)[][] = [
      ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
    ];
    const zsRows: (string | number)[][] = [
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
    ];
    multiSecCodes.forEach((code, idx) => {
      vfRows.push([`MS-VF-DIR-${idx}`, '00770001', code, '2026-01-15', '801', 'ITM-MS1', 100, 0, 10000, 9000]);
      vfRows.push([`MS-VF-CEN-${idx}`, '00770002', code, '2026-03-15', '802', 'ITM-MS1', 200, 0, 20000, 18000]);
      zsRows.push([`MS-ZS-DIR-${idx}`, '2026-01-15', '00770001', 'ITM-MS1', '801', 100, 0, 10000, 9000]);
      zsRows.push([`MS-ZS-CEN-${idx}`, '2026-03-15', '00770002', 'ITM-MS1', '802', 200, 0, 20000, 18000]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(vfRows), 'VF05N (2)');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(zsRows), 'Zsales_Price (2)');
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  // 42a. Same 5 branch codes across 2 different sectors (NO period column) -> NO DUPLICATE_BRANCH_CODE warning!
  const msNoPeriodReport = validateExcelBuffer(
    buildMultiSecBranchWb({ includePeriodCol: false }),
    'MultiSectorBranches_NoPeriod.xlsx',
    [],
    multiSecBranchDb
  );
  assert.equal(msNoPeriodReport.canCommit, true);
  assert.equal(
    msNoPeriodReport.warnings.some((w) => w.code === 'DUPLICATE_BRANCH_CODE'),
    false,
    `Multi-sector branch rows must NOT trigger DUPLICATE_BRANCH_CODE warning: ${JSON.stringify(msNoPeriodReport.warnings)}`
  );
  const msBatch = commitValidatedImport(multiSecBranchDb, msNoPeriodReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  const msDbRows = multiSecBranchDb
    .prepare(`SELECT branch_code, sector_name FROM branches WHERE batch_id = ?`)
    .all(msBatch.id) as Array<{ branch_code: string; sector_name: string }>;
  assert.equal(msDbRows.length, 10, 'All 5 branches x 2 sectors (10 rows) must be stored in branches without overwrite');

  const msDash = getDashboardSummary(multiSecBranchDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(msDash.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.sales, 50000);
  assert.equal(msDash.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.sales, 100000);

  const msBranchesAll = getBranchesAnalytics(multiSecBranchDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.equal(msBranchesAll.branches.length, 10, 'Branches analytics must display all 10 (branch, sector) rows');
  const br621Rows = msBranchesAll.branches.filter((b) => canonicalCompareCode(b.branchCode) === '64000621');
  assert.equal(br621Rows.length, 2);
  assert.equal(br621Rows.find((b) => b.sectorName === 'التوريد المباشر')!.assignedRepCode, '801');
  assert.equal(br621Rows.find((b) => b.sectorName === 'التوريد المباشر')!.sales, 10000);
  assert.equal(br621Rows.find((b) => b.sectorName === 'التوريد المركزي')!.assignedRepCode, '802');
  assert.equal(br621Rows.find((b) => b.sectorName === 'التوريد المركزي')!.sales, 20000);

  const msRepsAll = getRepsAnalytics(multiSecBranchDb, adminUser, { source: 'VF05N', sector: 'ALL', targetMode: 'auto' });
  assert.equal(
    msRepsAll.reduce((s, r) => s + r.branchCount, 0),
    msBranchesAll.diagnostics.totalTargetedAssignedBranches,
    'Multi-sector branches must maintain exact BRANCH_REP_COUNT_DIFF === 0 parity'
  );
  const msAudit = runSmartAudit(multiSecBranchDb, adminUser);
  assert.equal(
    msAudit.findings.some((f) => f.code === 'DUP_BRANCH_ROWS' || f.code === 'BRANCH_REP_COUNT_DIFF'),
    false,
    `Smart Audit must not flag DUP_BRANCH_ROWS or BRANCH_REP_COUNT_DIFF on multi-sector branches: ${JSON.stringify(msAudit.findings)}`
  );

  // 42b. With `الفترة` column (same branch + same sector in 2026-01 & 2026-02, plus Central in 2026-03) -> NO warning, time-aware attribution!
  const msPeriodDb = createSeededTestDb();
  const msWithPeriodReport = validateExcelBuffer(
    buildMultiSecBranchWb({ includePeriodCol: true }),
    'MultiSectorBranches_WithPeriod.xlsx',
    [],
    msPeriodDb
  );
  assert.equal(msWithPeriodReport.canCommit, true);
  assert.equal(
    msWithPeriodReport.warnings.some((w) => w.code === 'DUPLICATE_BRANCH_CODE'),
    false,
    `Different periods in same/other sector must NOT trigger DUPLICATE_BRANCH_CODE warning: ${JSON.stringify(msWithPeriodReport.warnings)}`
  );
  const msPeriodBatch = commitValidatedImport(msPeriodDb, msWithPeriodReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  const msPeriodRows = msPeriodDb
    .prepare(`SELECT branch_code, sector_name, period_key FROM branches WHERE batch_id = ?`)
    .all(msPeriodBatch.id) as Array<{ branch_code: string; sector_name: string; period_key: string }>;
  assert.equal(msPeriodRows.length, 11, 'All 11 composite (branch, sector, period_key) rows must be persisted');
  const msPeriodAudit = runSmartAudit(msPeriodDb, adminUser);
  assert.equal(
    msPeriodAudit.findings.some((f) => f.code === 'DUP_BRANCH_ROWS' || f.code === 'BRANCH_REP_COUNT_DIFF'),
    false,
    `Smart Audit must pass cleanly when branches span multiple periods & sectors: ${JSON.stringify(msPeriodAudit.findings)}`
  );

  // 42c. True duplicate on FULL composite key (`64000621` + SAME sector + SAME period) -> MUST still warn!
  const msTrueDupNoPeriod = validateExcelBuffer(
    buildMultiSecBranchWb({ includePeriodCol: false, addTrueDuplicate: true }),
    'MultiSectorBranches_TrueDup.xlsx',
    []
  );
  assert.equal(
    msTrueDupNoPeriod.warnings.some((w) => w.code === 'DUPLICATE_BRANCH_CODE'),
    true,
    'Exact duplicate on full composite key (branchCode + sectorName + periodKey) must still trigger DUPLICATE_BRANCH_CODE warning'
  );
  const msTrueDupWithPeriod = validateExcelBuffer(
    buildMultiSecBranchWb({ includePeriodCol: true, addTrueDuplicate: true }),
    'MultiSectorBranches_TrueDupPeriod.xlsx',
    []
  );
  assert.equal(
    msTrueDupWithPeriod.warnings.some((w) => w.code === 'DUPLICATE_BRANCH_CODE'),
    true,
    'Exact duplicate on full composite key including period must still trigger DUPLICATE_BRANCH_CODE warning'
  );

  // =========================================================================
  // 43. Multi-Select Sectors: utilities, exports, RBAC, mid-year transfers & all engines
  // =========================================================================
  const parsedEmpty = parseSectorFilter(undefined);
  assert.equal(parsedEmpty.mode, 'ALL');
  const parsedUnlinked = parseSectorFilter('UNLINKED');
  assert.equal(parsedUnlinked.mode, 'UNLINKED');
  const parsedMulti = parseSectorFilter([' التوريد المباشر ', 'توب ريتيل', 'التوريد المباشر'], canonicalizeSectorName);
  assert.equal(parsedMulti.mode, 'MULTI');
  assert.deepEqual(parsedMulti.sectors, ['التوريد المباشر', 'التوب ريتيل']);
  assert.equal(encodeSectorFilter(['توب ريتيل', 'الجيش'], canonicalizeSectorName), 'التوب ريتيل,الجيش');
  assert.equal(
    normalizeSectorQueryInput(['التوريد المباشر', 'التوب ريتيل']),
    'التوريد المباشر,التوب ريتيل'
  );
  assert.equal(formatSectorFilterSummary('التوريد المباشر,التوب ريتيل'), 'التوريد المباشر + التوب ريتيل');
  assert.equal(
    formatSectorFilterSummary('التوريد المباشر,التوريد المركزي,التوب ريتيل', { maxInline: 2 }),
    '3 قطاعات: التوريد المباشر، التوريد المركزي (+1)'
  );
  assert.equal(formatSectorFilterExportTag('التوريد المباشر,التوب ريتيل'), 'التوريد المباشر_التوب ريتيل');

  const multiExportMeta = buildActiveFilterMeta({
    source: 'VF05N',
    sector: 'التوريد المباشر,التوب ريتيل',
    startDate: '2026-01-01',
    endDate: '2026-03-31',
  });
  assert.equal(
    multiExportMeta.summary.some((s) => s.includes('التوريد المباشر + التوب ريتيل')),
    true,
    'Export filter meta must list all selected sectors'
  );
  assert.equal(
    multiExportMeta.fileTags.includes('التوريد المباشر_التوب ريتيل'),
    true,
    'Export filename tag must reflect selected sectors'
  );
  // Cascading filter reconciliation preserves still-valid child selections across multi-sector updates
  assert.equal(
    reconcileCascadingFilterValue('ALL', ['مشرف مباشر', 'مشرف ريتيل']),
    'ALL'
  );
  assert.equal(
    reconcileCascadingFilterValue('مشرف مباشر', ['مشرف مباشر', 'مشرف ريتيل']),
    'مشرف مباشر',
    'Adding another sector must preserve still-valid supervisor/chain selection'
  );
  assert.equal(
    reconcileCascadingFilterValue('مشرف ريتيل', ['مشرف مباشر']),
    'ALL',
    'Removing the sector owning a supervisor must reset that child filter to ALL'
  );

  // Build self-contained 4-sector workbook including mid-year sector transfer & returns/bonus & competition
  const msAnalyticsDb = createSeededTestDb();
  const buildAllFourSectorsWb = (): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الموظف', 'الاسم', 'كود المجموعه', 'اسم المجموعه', 'النوع', 'كود القطاع', 'القطاع'],
        ['41', 'يوسف عصام', '91', 'مجموعة مباشر', 'مدير قطاع', 'S1', 'التوريد المباشر'],
        ['42', 'كريم فوزي', '92', 'مجموعة مركزي', 'مدير قطاع', 'S2', 'التوريد المركزي'],
        ['43', 'طارق نبيل', '93', 'مجموعة ريتيل', 'مدير قطاع', 'S3', 'التوب ريتيل'],
        ['44', 'عمر شريف', '94', 'مجموعة جيش', 'مدير قطاع', 'S4', 'الجيش'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهري'],
        ['التوريد المباشر', 20000],
        ['التوريد المركزي', 30000],
        ['التوب ريتيل', 40000],
        ['الجيش', 15000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['00880001', 'ادارة مباشر 1', 'ادارة مباشر 1', 'التوريد المباشر', 'مشرف مباشر'],
        ['00880002', 'ادارة مركزي 1', 'ادارة مركزي 1', 'التوريد المركزي', 'مشرف مركزي'],
        ['00880003', 'ادارة ريتيل 1', 'ادارة ريتيل 1', 'التوب ريتيل', 'مشرف ريتيل'],
        ['00880004', 'ادارة جيش 1', 'ادارة جيش 1', 'الجيش', 'مشرف جيش'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
        ['901', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 20000],
        ['902', 'مندوب مركزي', 'التوريد المركزي', 'مشرف مركزي', 30000],
        ['903', 'مندوب ريتيل', 'التوب ريتيل', 'مشرف ريتيل', 40000],
        ['904', 'مندوب جيش', 'الجيش', 'مشرف جيش', 15000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الفترة', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        // Branch 77001 starts in Direct (2026-01), moves to Central (2026-02)
        ['التوريد المباشر', '2026-01', '77001', 'فرع انتقال 1', '00880001', 'ادارة مباشر 1', '901', 'مندوب مباشر', 'مشرف مباشر', 10000],
        ['التوريد المركزي', '2026-02', '77001', 'فرع انتقال 1', '00880002', 'ادارة مركزي 1', '902', 'مندوب مركزي', 'مشرف مركزي', 15000],
        ['التوريد المركزي', '2026-01', '77002', 'فرع مركزي', '00880002', 'ادارة مركزي 1', '902', 'مندوب مركزي', 'مشرف مركزي', 15000],
        ['التوب ريتيل', '2026-01', '77003', 'فرع ريتيل', '00880003', 'ادارة ريتيل 1', '903', 'مندوب ريتيل', 'مشرف ريتيل', 40000],
        ['الجيش', '2026-01', '77004', 'فرع جيش', '00880004', 'ادارة جيش 1', '904', 'مندوب جيش', 'مشرف جيش', 15000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف التجزئة المميزة', 'تصنيف الجيش', 'تصنيف A'],
        ['ITM-4S-1', 'صنف قياسي 1', 'منظفات', 'تصنيف ريتيل 1', 'تصنيف جيش 1', 'صناعى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
        ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مشرف مبيعات', '81', 'مشرف مباشر', 'منظفات', 0],
        ['التوريد المركزي', 'مشرف مبيعات', '82', 'مشرف مركزي', 'منظفات', 0],
        ['التوب ريتيل', 'مشرف مبيعات', '83', 'مشرف ريتيل', 'تصنيف ريتيل 1', 0],
        ['الجيش', 'مشرف مبيعات', '84', 'مشرف جيش', 'تصنيف جيش 1', 0],
      ]),
      'اهداف الفئات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
        ['4S-VF-1', '00880001', '77001', '2026-01-10', '901', 'ITM-4S-1', 100, 1000, 12000, 11000],
        ['4S-VF-1R', '00880001', '77001', '2026-01-11', '901', 'ITM-4S-1', -10, -100, -1200, -1100],
        ['4S-VF-2', '00880002', '77001', '2026-02-12', '902', 'ITM-4S-1', 200, 2000, 25000, 23000],
        ['4S-VF-2B', '00880002', '77002', '2026-02-14', '902', 'ITM-4S-1', 20, 0, 0, 0],
        ['4S-VF-3', '00880003', '77003', '2026-01-15', '903', 'ITM-4S-1', 300, 3000, 36000, 33000],
        ['4S-VF-4', '00880004', '77004', '2026-01-20', '904', 'ITM-4S-1', 150, 1500, 15000, 13500],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
        ['4S-ZS-1', '2026-01-10', '00880001', 'ITM-4S-1', '901', 100, 1000, 12000, 11000],
        ['4S-ZS-3', '2026-01-15', '00880003', 'ITM-4S-1', '903', 300, 3000, 36000, 33000],
      ]),
      'Zsales_Price (2)'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const msAnalyticsRep = validateExcelBuffer(buildAllFourSectorsWb(), 'FourSectorsMulti.xlsx', [], msAnalyticsDb);
  assert.equal(msAnalyticsRep.canCommit, true, `Validation errors: ${JSON.stringify(msAnalyticsRep.errors)}`);
  commitValidatedImport(msAnalyticsDb, msAnalyticsRep.validationToken, { id: 1, fullName: 'مدير النظام' });

  const comboStr = 'التوريد المباشر,التوب ريتيل';
  const comboArr = ['التوريد المباشر', 'التوب ريتيل'];

  // Dashboard multi-select matches sum of Direct (10800 net of return) + Top Retail (36000) = 46800
  const dashMulti = getDashboardSummary(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboStr });
  assert.equal(dashMulti.sectors.length, 2);
  assert.equal(dashMulti.kpis.privateMarketsSales, 46800);
  assert.equal(dashMulti.kpis.privateMarketsTarget, 60000);
  const dashMultiArr = getDashboardSummary(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboArr });
  assert.equal(dashMultiArr.kpis.privateMarketsSales, dashMulti.kpis.privateMarketsSales);

  // Departments / Chains breakdown multi-select
  const chainsMulti = getDepartmentsChainsBreakdown(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboStr });
  assert.equal(chainsMulti.length, 2);
  assert.equal(
    chainsMulti.every((c) => c.sectorName === 'التوريد المباشر' || c.sectorName === 'التوب ريتيل'),
    true
  );

  // Branches multi-select (respecting mid-year sector attribution)
  const branchesDirectCentral = getBranchesAnalytics(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر,التوريد المركزي',
  });
  // Branch 77001 appears in Direct (10800) AND in Central (25000), plus Branch 77002 in Central (0 bonus only)
  assert.equal(
    branchesDirectCentral.branches.filter((b) => b.branchCode === '77001').length,
    2,
    'Selecting Direct+Central must show both period sector rows for transferred branch 77001'
  );
  const branchesRetailArmy = getBranchesAnalytics(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: 'التوب ريتيل,الجيش',
  });
  assert.equal(branchesRetailArmy.branches.length, 2);
  assert.equal(
    branchesRetailArmy.branches.reduce((s, b) => s + b.sales, 0),
    51000
  );

  // Reps multi-select
  const repsMulti = getRepsAnalytics(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: comboStr,
    targetMode: 'auto',
  });
  assert.equal(repsMulti.length, 2);
  assert.equal(
    repsMulti.map((r) => r.repCode).sort().join(','),
    '901,903'
  );
  assert.equal(repsMulti.reduce((s, r) => s + r.sales, 0), 46800);

  // Items & Item Categories multi-select
  const itemCatsMulti = getItemCategoriesAnalytics(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboStr });
  const sectorScopedItemCats = itemCatsMulti.rows.filter((r) => r.jobTitle !== 'مدير إدارة');
  assert.equal(sectorScopedItemCats.length > 0, true);
  assert.equal(
    sectorScopedItemCats.every((r) => r.sectorName === 'التوريد المباشر' || r.sectorName === 'التوب ريتيل'),
    true
  );
  assert.equal(
    itemCatsMulti.rows.some((r) => r.sectorName === 'التوريد المركزي'),
    false,
    'Central-only rows (including Rafat) must be excluded when Direct + Top Retail are selected'
  );
  const itemsMulti = getItemsAnalytics(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboStr });
  assert.equal(itemsMulti.length, 1);
  assert.equal(itemsMulti[0].sales, 46800);

  // Timeline multi-select
  const timelineMulti = getTimelineSeries(msAnalyticsDb, adminUser, { source: 'VF05N', sector: comboStr });
  assert.equal(
    Number(timelineMulti.reduce((s, t) => s + t.sales, 0).toFixed(2)),
    46800
  );

  // Sales Transactions multi-select + exportAll
  const txMulti = getSalesTransactions(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: comboStr,
    exportAll: true,
    page: 1,
    pageSize: 1,
  });
  assert.equal(txMulti.totalCount, 3, 'Direct (2 rows incl return) + Retail (1 row) = 3 rows');
  assert.equal(txMulti.rows.length, 3, 'exportAll must return all 3 matching multi-sector rows');

  // Returns & Bonus multi-select
  const rbDirectCentral = getReturnsBonusAnalytics(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر,التوريد المركزي',
  });
  assert.equal(rbDirectCentral.rows.length, 2, 'Should include 1 return from Direct + 1 bonus from Central');
  assert.equal(rbDirectCentral.scopeBuckets.every((b) => b.sectorName === 'التوريد المباشر' || b.sectorName === 'التوريد المركزي'), true);

  // Commissions multi-select
  const commMulti = getCommissionsAnalytics(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: comboStr,
  });
  assert.equal(
    commMulti.participants.every((p) => p.managedSectors.some((s) => s === 'التوريد المباشر' || s === 'التوب ريتيل')),
    true
  );
  assert.equal(commMulti.participants.filter((p) => p.roleKind === 'sales_rep').length, 2);

  // Competitions multi-select
  const createdComp = createCompetition(msAnalyticsDb, adminUser, {
    name: 'مسابقة اختبار قطاعات متعددة',
    items: [{ itemCode: 'ITM-4S-1', itemName: 'صنف قياسي 1', equivalentFactor: 1 }],
  });
  const compMulti = getCompetitionAnalytics(msAnalyticsDb, adminUser, createdComp.id, {
    startDate: '2026-01-01',
    endDate: '2026-03-31',
    sector: comboStr,
  });
  const compSectorScoped = compMulti.participants.filter((p) => p.roleKind !== 'department_manager');
  assert.equal(compSectorScoped.length > 0, true);
  assert.equal(
    compSectorScoped.every((p) => p.sectorName === 'التوريد المباشر' || p.sectorName === 'التوب ريتيل'),
    true
  );
  assert.equal(
    compMulti.participants.every((p) =>
      p.managedSectors.some((s) => s === 'التوريد المباشر' || s === 'التوب ريتيل')
    ),
    true
  );
  assert.equal(compMulti.summary.totalStandardSoldQty, 400, '100 ZSALES Direct + 300 Retail = 400');

  // Non-admin RBAC intersection when requesting multi-sector including an unauthorized sector
  const limitedTwoSectorUser: UserProfile = {
    id: 99,
    username: 'two_sec_mgr',
    fullName: 'مدير قطاعين',
    email: 'two_sec_mgr@test.local',
    role: 'sector_manager',
    allowedSectors: ['التوريد المباشر', 'التوب ريتيل'],
    mustChangePassword: false,
    isActive: true,
    createdAt: '',
  };
  const rbacMultiDash = getDashboardSummary(msAnalyticsDb, limitedTwoSectorUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر,التوريد المركزي', // Central is NOT authorized for this user!
  });
  assert.equal(rbacMultiDash.sectors.length, 1);
  assert.equal(rbacMultiDash.sectors[0].sectorName, 'التوريد المباشر');
  assert.equal(rbacMultiDash.kpis.privateMarketsSales, 10800);

  // =========================================================================
  // 44. 6-Level Diagnostic Audit returns ALL unmatched codes (>20, no cap)
  // =========================================================================
  const buildManyUnmatchedBranchesWb = (): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الموظف', 'الاسم', 'كود المجموعه', 'اسم المجموعه', 'النوع', 'كود القطاع', 'القطاع'],
        ['41', 'يوسف عصام', '91', 'مجموعة مباشر', 'مدير قطاع', 'S1', 'التوريد المباشر'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهري'],
        ['التوريد المباشر', 50000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['00880001', 'ادارة مباشر 1', 'ادارة مباشر 1', 'التوريد المباشر', 'مشرف مباشر'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
        ['901', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 50000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['التوريد المباشر', '64000001', 'فرع معرف', '00880001', 'ادارة مباشر 1', '901', 'مندوب مباشر', 'مشرف مباشر', 50000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف A'],
        ['ITM-AUD-1', 'صنف فحص', 'منظفات', 'صناعى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
        ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    const vfRows: unknown[][] = [
      ['Billing Document', 'Payer', 'Sold-to Party', 'Sold-to Name', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['DOC-KNOWN', '00880001', '64000001', 'فرع معرف', '2026-01-05', '901', 'ITM-AUD-1', 10, 100, 1000, 900],
    ];
    for (let i = 1; i <= 35; i++) {
      const bCode = String(65000000 + i);
      const val = i * 100;
      vfRows.push([`DOC-UNK-${i}`, '00880001', bCode, `فرع غير معرف ${i}`, '2026-01-10', '901', 'ITM-AUD-1', i, val * 0.1, val, val * 0.9]);
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(vfRows), 'VF05N (2)');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
        ['DOC-KNOWN', '2026-01-05', '00880001', 'ITM-AUD-1', '901', 10, 100, 1000, 900],
      ]),
      'Zsales_Price (2)'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const auditFullDb = createSeededTestDb();
  const auditFullRep = validateExcelBuffer(buildManyUnmatchedBranchesWb(), 'FullAudit35.xlsx', [], auditFullDb);
  const branchLevel = auditFullRep.comprehensiveAudit?.levels.find((l) => l.key === 'branch');
  assert.ok(branchLevel, 'Branch diagnostic level must be present');
  assert.equal(branchLevel.distinctIssueCount, 35, 'All 35 distinct unmatched branches must be counted');
  assert.equal(
    branchLevel.examples.length,
    35,
    '6-Level Diagnostic Audit must return ALL 35 unmatched branch examples without 20-row truncation'
  );
  assert.equal(
    branchLevel.examples[0].codeOrName.startsWith('65000035'),
    true,
    'Unmatched branch list must be sorted descending by financial impact'
  );
  assert.equal(
    branchLevel.examples[34].codeOrName.startsWith('65000001'),
    true,
    'Lowest financial impact unmatched branch must be at the end of the full list'
  );

  // =========================================================================
  // 45. Smart Auditor (runSmartAudit) exposes full 6-Level Audit for active batch
  // =========================================================================
  assert.equal(auditFullRep.canCommit, true);
  commitValidatedImport(auditFullDb, auditFullRep.validationToken, { id: 1, fullName: 'مدير النظام' });
  const smartAuditRes = runSmartAudit(auditFullDb, adminUser);
  assert.ok(smartAuditRes.comprehensiveAudit, 'runSmartAudit must include comprehensiveAudit for active batch');
  assert.equal(smartAuditRes.comprehensiveAudit.levels.length, 6, 'All 6 audit levels must be present');
  const smartBranchLevel = smartAuditRes.comprehensiveAudit.levels.find((l) => l.key === 'branch');
  assert.ok(smartBranchLevel, 'Branch level must exist in Smart Audit report');
  assert.equal(smartBranchLevel.distinctIssueCount, 35, 'Active-batch Smart Audit must count all 35 unmatched branches');
  assert.equal(smartBranchLevel.examples.length, 35, 'Active-batch Smart Audit must return ALL 35 examples (no 20-row slice)');
  assert.equal(
    smartBranchLevel.examples[0].codeOrName.startsWith('65000035'),
    true,
    'Active-batch Smart Audit examples must be sorted descending by financial impact'
  );
  assert.equal(
    smartBranchLevel.examples[34].codeOrName.startsWith('65000001'),
    true,
    'Lowest impact branch must appear last in full Smart Audit list'
  );
  assert.equal(
    smartBranchLevel.affectedSalesValue,
    63000,
    'Sum of 100+200+...+3500 must equal 63,000 EGP'
  );

  // =========================================================================
  // 46. Main Dashboard Monthly Mean & Median (Gross & Net) + Filters + RBAC + Edge Cases
  // =========================================================================
  assert.deepEqual(computeMeanAndMedian([]), { count: 0, mean: null, median: null });
  assert.deepEqual(computeMeanAndMedian([Number.NaN, Number.POSITIVE_INFINITY]), { count: 0, mean: null, median: null });
  assert.deepEqual(computeMeanAndMedian([1234.56]), { count: 1, mean: 1234.56, median: 1234.56 });
  assert.deepEqual(computeMeanAndMedian([100, 500, 200]), { count: 3, mean: 266.67, median: 200 });
  assert.deepEqual(computeMeanAndMedian([100, 10, 50, 20]), { count: 4, mean: 45, median: 35 });

  // msAnalyticsDb has 2 months in VF05N: 2026-01 (gross 61800, net 56400) and 2026-02 (gross 25000, net 23000)
  const dashStatsAll = getDashboardSummary(msAnalyticsDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.deepEqual(dashStatsAll.salesStats, {
    recordCount: 2,
    monthCount: 2,
    grossMean: 43400,
    grossMedian: 43400,
    netMean: 39700,
    netMedian: 39700,
  });

  // Multi-sector (Direct + Top Retail) has only 1 month (2026-01): gross 46800, net 42900
  const dashStatsMulti = getDashboardSummary(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر,التوب ريتيل',
  });
  assert.deepEqual(dashStatsMulti.salesStats, {
    recordCount: 1,
    monthCount: 1,
    grossMean: 46800,
    grossMedian: 46800,
    netMean: 42900,
    netMedian: 42900,
  });

  // RBAC restricted user requesting Direct + Central sees only Direct (2026-01: gross 10800, net 9900)
  const dashStatsRbac = getDashboardSummary(msAnalyticsDb, limitedTwoSectorUser, {
    source: 'VF05N',
    sector: 'التوريد المباشر,التوريد المركزي',
  });
  assert.deepEqual(dashStatsRbac.salesStats, {
    recordCount: 1,
    monthCount: 1,
    grossMean: 10800,
    grossMedian: 10800,
    netMean: 9900,
    netMedian: 9900,
  });

  // Empty date filter returns nulls safely with no NaN
  const dashStatsEmptyDate = getDashboardSummary(msAnalyticsDb, adminUser, {
    source: 'VF05N',
    sector: 'ALL',
    startDate: '2027-01-01',
    endDate: '2027-01-31',
  });
  assert.deepEqual(dashStatsEmptyDate.salesStats, {
    recordCount: 0,
    monthCount: 0,
    grossMean: null,
    grossMedian: null,
    netMean: null,
    netMedian: null,
  });

  // Odd-month distribution (3 months) + invalid/empty billing_date exclusion
  const msActiveBatch = msAnalyticsDb
    .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number };
  msAnalyticsDb
    .prepare(
      `INSERT INTO sales_records (
        batch_id, source_type, doc_number, billing_date,
        payer_code, payer_name, sold_to_code, sold_to_name,
        item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value,
        resolved_sector, resolved_department, resolved_chain_name,
        resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name,
        is_return
      ) VALUES (?, 'VF05N', ?, ?, '00880001', 'ادارة مباشر 1', '77001', 'فرع انتقال 1', 'ITM-4S-1', 'صنف', '901', 100, ?, ?, 0, 'التوريد المباشر', 'ادارة مباشر 1', 'ادارة مباشر 1', '77001', 'فرع انتقال 1', '901', 'مندوب مباشر', 'صنف', 0)`
    )
    .run(msActiveBatch.id, '4S-VF-MAR', '2026-03-10', 100000, 90000);
  msAnalyticsDb
    .prepare(
      `INSERT INTO sales_records (
        batch_id, source_type, doc_number, billing_date,
        payer_code, payer_name, sold_to_code, sold_to_name,
        item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value,
        resolved_sector, resolved_department, resolved_chain_name,
        resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name,
        is_return
      ) VALUES (?, 'VF05N', ?, ?, '00880001', 'ادارة مباشر 1', '77001', 'فرع انتقال 1', 'ITM-4S-1', 'صنف', '901', 100, ?, ?, 0, 'التوريد المباشر', 'ادارة مباشر 1', 'ادارة مباشر 1', '77001', 'فرع انتقال 1', '901', 'مندوب مباشر', 'صنف', 0)`
    )
    .run(msActiveBatch.id, '4S-VF-BADDATE', '', 999999, 888888);

  const dashStats3Months = getDashboardSummary(msAnalyticsDb, adminUser, { source: 'VF05N', sector: 'ALL' });
  assert.deepEqual(dashStats3Months.salesStats, {
    recordCount: 3,
    monthCount: 3,
    grossMean: 62266.67,
    grossMedian: 61800,
    netMean: 56466.67,
    netMedian: 56400,
  });

  // 47. Delta Sync: Composite Key, Occurrence Index, Content Hash, SQLite Carry-over, Schema & Delta Plan
  assert.equal(sha256Hex('abc'), 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad');

  const keyA = buildSalesCompositeKey({
    sourceType: 'VF05N',
    billingDate: '2026-04-12',
    docNumber: '00901234.0',
    payerCode: '004500',
    soldToCode: '0007701',
    itemCode: '00ITM-1',
    repCode: '٠٩٠١',
  });
  const keyB = buildSalesCompositeKey({
    sourceType: 'vf05n',
    billingDate: '2026-04-12',
    docNumber: '901234',
    payerCode: '4500',
    soldToCode: '7701',
    itemCode: 'itm-1',
    repCode: '901',
  });
  const keyZs = buildSalesCompositeKey({
    sourceType: 'ZSALES',
    billingDate: '2026-04-12',
    docNumber: '901234',
    payerCode: '4500',
    soldToCode: '7701',
    itemCode: 'ITM-1',
    repCode: '901',
  });
  assert.equal(keyA, keyB, 'Canonical normalization should produce identical composite keys across formatting variants');
  assert.equal(keyA, 'VF05N|2026-04-12|901234|4500|7701|ITM-1|901');
  assert.notEqual(keyA, keyZs, 'Distinct source types must generate distinct composite keys');

  const longKey = buildSalesCompositeKey({
    sourceType: 'VF05N',
    billingDate: '2026-04-12',
    docNumber: 'D'.repeat(120),
    payerName: 'س'.repeat(120),
    soldToName: 'ف'.repeat(120),
    itemName: 'ص'.repeat(120),
    repCode: '901',
  });
  assert.equal(longKey.startsWith('K#'), true);
  assert.equal(longKey.length, 66);

  const baseHashRow = {
    quantity: 10,
    salesValue: 2500.5,
    netSalesValue: 2193.42,
    taxValue: 307.08,
    isReturn: 0,
    payerName: 'سلسلة   الاختبار',
    soldToName: 'فرع رقم ١',
    itemName: 'صنف  أ',
    resolvedSector: 'التوريد المباشر',
    resolvedDepartment: 'ادارة مباشر',
    resolvedChainName: 'سلسلة الاختبار',
    resolvedBranchCode: '007701',
    resolvedBranchName: 'فرع رقم 1',
    resolvedRepCode: '0901',
    resolvedRepName: 'أحمد علي',
    resolvedItemName: 'صنف أ',
  };
  const h1 = buildSalesContentHash(baseHashRow);
  const h2 = buildSalesContentHash({
    ...baseHashRow,
    payerName: 'سلسلة الاختبار',
    resolvedBranchCode: '7701',
    resolvedRepCode: '901',
    resolvedRepName: 'احمد علي',
  });
  assert.equal(h1, h2, 'Insignificant whitespace/hamza/zero-padding must preserve content_hash');

  const hQtyChanged = buildSalesContentHash({ ...baseHashRow, quantity: 11 });
  const hSectorChanged = buildSalesContentHash({ ...baseHashRow, resolvedSector: 'التوريد المركزي' });
  assert.notEqual(hQtyChanged, h1, 'Quantity edit must invalidate content_hash');
  assert.notEqual(hSectorChanged, h1, 'Resolved sector change must invalidate content_hash');

  const metaRows = assignSalesDeltaMetadata([
    {
      sourceType: 'VF05N',
      billingDate: '2026-05-03',
      docNumber: '55001',
      payerCode: '100',
      soldToCode: '200',
      itemCode: 'ITM-A',
      repCode: '10',
      quantity: 2,
      salesValue: 500,
      netSalesValue: 450,
      taxValue: 50,
      isReturn: 0,
    },
    {
      sourceType: 'VF05N',
      billingDate: '2026-05-03',
      docNumber: '0055001',
      payerCode: '100',
      soldToCode: '200',
      itemCode: 'ITM-A',
      repCode: '010',
      quantity: 3,
      salesValue: 750,
      netSalesValue: 675,
      taxValue: 75,
      isReturn: 0,
    },
    {
      sourceType: 'VF05N',
      billingDate: '2026-05-03',
      docNumber: '55001',
      payerCode: '100',
      soldToCode: '200',
      itemCode: 'ITM-A',
      repCode: '10',
      quantity: 1,
      salesValue: 250,
      netSalesValue: 225,
      taxValue: 25,
      isReturn: 0,
    },
  ]);
  assert.deepEqual(
    metaRows.map((r) => r.occurrenceIndex),
    [1, 2, 3],
    'Duplicate composite keys in the same sheet must receive sequential occurrence_index 1, 2, 3'
  );
  assert.equal(metaRows[0].compositeKey, metaRows[1].compositeKey);

  // Verify SQLite persistence of composite_key, occurrence_index, content_hash across commits & carry-over
  const deltaDb = createSeededTestDb();
  const buildDeltaWorkbook = (mode: 'may' | 'june'): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الموظف', 'الاسم', 'كود المجموعه', 'اسم المجموعه', 'النوع', 'كود القطاع', 'القطاع'],
        ['41', 'يوسف عصام', '91', 'مجموعة مباشر', 'مدير قطاع', 'S1', 'التوريد المباشر'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهري'],
        ['التوريد المباشر', 100000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات'],
        ['admin', 'مدير النظام', 'admin@company.com', 'مدير', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['3001', 'ادارة مباشر', 'ادارة مباشر', 'التوريد المباشر', 'مشرف ١'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
        ['101', 'مندوب ١', 'التوريد المباشر', 'مشرف ١', 50000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الفترة', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['التوريد المباشر', '2026-05', '7001', 'فرع ١', '3001', 'ادارة مباشر', '101', 'مندوب ١', 'مشرف ١', 50000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف التجزئة المميزة', 'تصنيف الجيش', 'تصنيف A'],
        ['ITM1', 'صنف ١', 'فئة أ', 'فئة أ', 'فئة أ', 'صناعى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(
        mode === 'may'
          ? [
              ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
              ['INV-1', '3001', '7001', '2026-05-01', '101', 'ITM1', 5, 100, 1000, 900],
              ['INV-1', '3001', '7001', '2026-05-01', '101', 'ITM1', 2, 40, 400, 360],
            ]
          : [
              ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
              ['INV-JUN-1', '3001', '7001', '2026-06-05', '101', 'ITM1', 6, 120, 1200, 1080],
            ]
      ),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(
        mode === 'may'
          ? [
              ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
              ['INV-Z1', '2026-05-02', '3001', 'ITM1', '101', 4, 80, 800, 720],
            ]
          : [
              ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
              ['INV-JUN-Z1', '2026-06-06', '3001', 'ITM1', '101', 1, 20, 200, 180],
            ]
      ),
      'Zsales_Price (2)'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const mayBuf = buildDeltaWorkbook('may');
  const mayParsed = validateExcelBuffer(mayBuf, 'may-2026.xlsx', [], deltaDb);
  assert.equal(mayParsed.canCommit, true, `May errors: ${JSON.stringify(mayParsed.errors)}`);

  const batchMay = commitValidatedImport(deltaDb, mayParsed.validationToken, { id: 1, fullName: 'admin' });
  const storedMayRows = deltaDb
    .prepare(
      `SELECT source_type, composite_key, occurrence_index, content_hash
       FROM sales_records WHERE batch_id = ? ORDER BY id ASC`
    )
    .all(batchMay.id) as Array<{ source_type: string; composite_key: string; occurrence_index: number; content_hash: string }>;
  assert.equal(storedMayRows.length, 3);
  assert.deepEqual(
    storedMayRows.map((r) => r.occurrence_index),
    [1, 2, 1]
  );
  assert.equal(storedMayRows[0].composite_key, storedMayRows[1].composite_key);
  assert.equal(storedMayRows[0].content_hash.length, 64);

  // Commit June workbook and ensure May rows carry over with preserved composite_key/occurrence_index/content_hash
  const juneBuf = buildDeltaWorkbook('june');
  const juneParsed = validateExcelBuffer(juneBuf, 'june-2026.xlsx', ['2026-05'], deltaDb);
  assert.equal(juneParsed.canCommit, true, `June errors: ${JSON.stringify(juneParsed.errors)}`);
  const batchJune = commitValidatedImport(deltaDb, juneParsed.validationToken, { id: 1, fullName: 'admin' });
  const storedJuneRows = deltaDb
    .prepare(`SELECT composite_key, occurrence_index, content_hash FROM sales_records WHERE batch_id = ?`)
    .all(batchJune.id) as Array<{ composite_key: string; occurrence_index: number; content_hash: string }>;
  assert.equal(storedJuneRows.length, 5);
  assert.equal(storedJuneRows.every((r) => Boolean(r.composite_key) && r.occurrence_index >= 1 && r.content_hash.length === 64), true);

  // Delta Plan classification: New, Modified, Unchanged, Stale (removed + LEGACY:: + duplicate)
  const deltaPlan = computeSalesDeltaPlan(
    [
      { composite_key: 'K1', occurrence_index: 1, content_hash: 'H_UNCHANGED', sales_value: 100 },
      { composite_key: 'K1', occurrence_index: 2, content_hash: 'H_MODIFIED_NEW', sales_value: 250 },
      { composite_key: 'K2', occurrence_index: 1, content_hash: 'H_NEW', sales_value: 300 },
      { composite_key: 'K2', occurrence_index: 1, content_hash: 'H_NEW', sales_value: 300 }, // defensive dedupe
    ],
    [
      { id: 10, composite_key: 'K1', occurrence_index: 1, content_hash: 'H_UNCHANGED' },
      { id: 11, composite_key: 'K1', occurrence_index: 2, content_hash: 'H_MODIFIED_OLD' },
      { id: 12, composite_key: 'K_REMOVED', occurrence_index: 1, content_hash: 'H_OLD' },
      { id: 13, composite_key: 'LEGACY::13', occurrence_index: 1, content_hash: '' },
    ]
  );
  assert.equal(deltaPlan.unchangedCount, 1);
  assert.equal(deltaPlan.modifiedCount, 1);
  assert.equal(deltaPlan.newCount, 1);
  assert.equal(deltaPlan.toUpsert.length, 2);
  assert.deepEqual(
    deltaPlan.staleIds.sort((a, b) => a - b),
    [12, 13]
  );

  // Supabase SQL schema contains Delta Sync columns, unique index, billing_date index & PostgREST reload
  assert.equal(SUPABASE_SCHEMA_SQL.includes("composite_key TEXT NOT NULL DEFAULT ''"), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('occurrence_index INTEGER NOT NULL DEFAULT 1'), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes("content_hash TEXT NOT NULL DEFAULT ''"), true);
  assert.equal(
    SUPABASE_SCHEMA_SQL.includes(
      'CREATE UNIQUE INDEX IF NOT EXISTS uq_sales_records_identity ON public.sales_records (composite_key, occurrence_index);'
    ),
    true
  );
  assert.equal(SUPABASE_SCHEMA_SQL.includes('idx_sales_billing_date'), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes("NOTIFY pgrst, 'reload schema';"), true);

  // Legacy SQLite DB upgrade regression test (pre-Delta-Sync sales_records without composite_key/occurrence_index/content_hash)
  const legacyTmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'sales-bi-legacy-'));
  const legacyDbFile = path.join(legacyTmpDir, 'legacy.db');
  const legacyRaw = new Database(legacyDbFile);
  legacyRaw.exec(`
    CREATE TABLE users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      full_name TEXT NOT NULL,
      email TEXT,
      role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
      allowed_sectors TEXT NOT NULL DEFAULT '[]',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL
    );
    CREATE TABLE import_batches (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_uuid TEXT UNIQUE NOT NULL,
      filename TEXT NOT NULL,
      imported_by_id INTEGER REFERENCES users(id),
      imported_by_name TEXT NOT NULL,
      status TEXT NOT NULL CHECK(status IN ('active', 'archived')),
      vf05n_count INTEGER NOT NULL DEFAULT 0,
      vf05n_sales_total REAL NOT NULL DEFAULT 0,
      vf05n_tax_total REAL NOT NULL DEFAULT 0,
      zsales_count INTEGER NOT NULL DEFAULT 0,
      zsales_sales_total REAL NOT NULL DEFAULT 0,
      zsales_tax_total REAL NOT NULL DEFAULT 0,
      unlinked_branch_count INTEGER NOT NULL DEFAULT 0,
      unlinked_sector_count INTEGER NOT NULL DEFAULT 0,
      validation_report TEXT NOT NULL DEFAULT '{}',
      created_at TEXT NOT NULL
    );
    CREATE TABLE sales_records (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      source_type TEXT NOT NULL CHECK(source_type IN ('VF05N', 'ZSALES')),
      doc_number TEXT,
      billing_date TEXT,
      resolved_sector TEXT,
      resolved_branch_code TEXT
    );
  `);
  legacyRaw.close();
  const upgradedDb = initDatabase(legacyDbFile);
  const upgradedCols = (upgradedDb.prepare(`PRAGMA table_info(sales_records)`).all() as Array<{ name: string }>).map(
    (c) => c.name
  );
  assert.equal(upgradedCols.includes('composite_key'), true);
  assert.equal(upgradedCols.includes('occurrence_index'), true);
  assert.equal(upgradedCols.includes('content_hash'), true);
  upgradedDb.close();
  fs.rmSync(legacyTmpDir, { recursive: true, force: true });

  // =========================================================================
  // 48. Per-Sector Competition Items: SQLite Migration, sectorScope Update, Analytics Isolation & Supabase SQL
  // =========================================================================
  // 48A. Legacy SQLite competition_items migration from UNIQUE(competition_id, item_code) -> UNIQUE(competition_id, sector, item_code)
  const legacyCompDir = fs.mkdtempSync(path.join(os.tmpdir(), 'sales-bi-comp-legacy-'));
  const legacyCompFile = path.join(legacyCompDir, 'legacy-comp.db');
  const legacyCompRaw = new Database(legacyCompFile);
  legacyCompRaw.exec(`
    CREATE TABLE users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      full_name TEXT NOT NULL,
      email TEXT,
      role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
      allowed_sectors TEXT NOT NULL DEFAULT '[]',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL
    );
    INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
    VALUES ('admin', 'admin', NULL, 'admin', '[]', 'x', 0, 1, '2026-01-01T00:00:00Z');
    CREATE TABLE competitions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_by_id INTEGER REFERENCES users(id),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );
    INSERT INTO competitions (id, name, is_active, created_by_id, created_at, updated_at)
    VALUES (1, 'Legacy Comp', 1, 1, '2026-01-01T00:00:00Z', '2026-01-01T00:00:00Z');
    CREATE TABLE competition_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      competition_id INTEGER NOT NULL REFERENCES competitions(id) ON DELETE CASCADE,
      item_code TEXT NOT NULL,
      item_name TEXT NOT NULL DEFAULT '',
      equivalent_factor REAL NOT NULL DEFAULT 1,
      UNIQUE(competition_id, item_code)
    );
    INSERT INTO competition_items (competition_id, item_code, item_name, equivalent_factor)
    VALUES (1, 'LEGACY-01', 'صنف قديم', 1.5);
  `);
  legacyCompRaw.close();

  const upgradedCompDb = initDatabase(legacyCompFile);
  const upgradedCompCols = (
    upgradedCompDb.prepare(`PRAGMA table_info(competition_items)`).all() as Array<{ name: string }>
  ).map((c) => c.name);
  assert.equal(upgradedCompCols.includes('sector'), true);
  const legacyItemRow = upgradedCompDb
    .prepare(`SELECT sector, item_code, equivalent_factor FROM competition_items WHERE competition_id = 1`)
    .get() as { sector: string; item_code: string; equivalent_factor: number };
  assert.equal(legacyItemRow.sector, '');
  assert.equal(legacyItemRow.item_code, 'LEGACY-01');
  assert.equal(legacyItemRow.equivalent_factor, 1.5);

  // Inserting identical item_code for two different sectors in the same competition must now succeed
  upgradedCompDb
    .prepare(
      `INSERT INTO competition_items (competition_id, sector, item_code, item_name, equivalent_factor)
       VALUES (1, 'التوريد المباشر', 'SAME-CODE', 'صنف مشترك', 2),
              (1, 'الجيش', 'SAME-CODE', 'صنف مشترك', 5)`
    )
    .run();
  const sameCodeRows = upgradedCompDb
    .prepare(`SELECT sector, equivalent_factor FROM competition_items WHERE competition_id = 1 AND item_code = 'SAME-CODE' ORDER BY sector`)
    .all() as Array<{ sector: string; equivalent_factor: number }>;
  assert.equal(sameCodeRows.length, 2);
  upgradedCompDb.close();
  fs.rmSync(legacyCompDir, { recursive: true, force: true });

  // 48B. Per-sector competition calculations, sectorScope saving & achievedItems breakdown
  const secCompDir = fs.mkdtempSync(path.join(os.tmpdir(), 'sales-bi-comp-sec-'));
  const secCompDb = initDatabase(path.join(secCompDir, 'sec-comp.db'));
  secCompDb
    .prepare(
      `INSERT INTO users (id, username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
       VALUES (1, 'admin', 'admin', NULL, 'admin', '["التوريد المباشر","الجيش","التوب ريتيل"]', 'x', 0, 1, '2026-01-01T00:00:00Z')`
    )
    .run();

  const secWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'الجيش'],
      ['S3', 'التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 100000],
      ['الجيش', 100000],
      ['التوب ريتيل', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['CD1', 'سلسلة مباشر', 'إدارة مباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ['CA1', 'سلسلة جيش', 'إدارة جيش', 'مشرف جيش', 'الجيش'],
      ['CT1', 'سلسلة توب', 'إدارة توب', 'مشرف توب', 'التوب ريتيل'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', 'BD1', 'فرع مباشر 1', 'CD1', 'سلسلة مباشر', 'RD1', 'مندوب مباشر', 'مشرف مباشر', 1000],
      ['الجيش', 'BA1', 'فرع جيش 1', 'CA1', 'سلسلة جيش', 'RA1', 'مندوب جيش', 'مشرف جيش', 1000],
      ['التوب ريتيل', 'BT1', 'فرع توب 1', 'CT1', 'سلسلة توب', 'RT1', 'مندوب توب', 'مشرف توب', 1000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['RD1', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 1000],
      ['RA1', 'مندوب جيش', 'الجيش', 'مشرف جيش', 1000],
      ['RT1', 'مندوب توب', 'التوب ريتيل', 'مشرف توب', 1000],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التوب ريتيل'],
      ['IT-DIRECT', 'صنف مباشر فقط', 'صناعى', 'بسكويت', 'بسكويت', 'بسكويت'],
      ['IT-ARMY', 'صنف جيش فقط', 'تجارى', 'ويفر', 'ويفر', 'ويفر'],
      ['IT-SHARED', 'صنف مشترك بمعاملين', 'صناعى', 'بسكويت', 'بسكويت', 'بسكويت'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['BD1', 'CD1', '2026-11-10', 'RD1', 10, 100],
      ['BA1', 'CA1', '2026-11-10', 'RA1', 10, 100],
      ['BT1', 'CT1', '2026-11-10', 'RT1', 10, 100],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    secWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Direct rep sells Direct item (10), Army-only item (50 -> MUST BE IGNORED), and Shared item (4)
      ['2026-11-10', 'CD1', 'IT-DIRECT', 'RD1', 10, 10, 100],
      ['2026-11-10', 'CD1', 'IT-ARMY', 'RD1', 50, 10, 100],
      ['2026-11-10', 'CD1', 'IT-SHARED', 'RD1', 4, 10, 100],
      // Army rep sells Army item (5), Direct-only item (80 -> MUST BE IGNORED), and Shared item (3)
      ['2026-11-10', 'CA1', 'IT-ARMY', 'RA1', 5, 10, 100],
      ['2026-11-10', 'CA1', 'IT-DIRECT', 'RA1', 80, 10, 100],
      ['2026-11-10', 'CA1', 'IT-SHARED', 'RA1', 3, 10, 100],
      // Top Retail rep sells all three items, but Top Retail has 0 configured competition items -> MUST BE 0
      ['2026-11-10', 'CT1', 'IT-DIRECT', 'RT1', 12, 10, 100],
      ['2026-11-10', 'CT1', 'IT-ARMY', 'RT1', 12, 10, 100],
      ['2026-11-10', 'CT1', 'IT-SHARED', 'RT1', 12, 10, 100],
    ]),
    'Zsales_Price (2)'
  );
  const secWbBuf = XLSX.write(secWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  const secVal = validateExcelBuffer(secWbBuf, 'Sector_Comp.xlsx', [], secCompDb);
  assert.equal(secVal.canCommit, true);
  commitValidatedImport(secCompDb, secVal.validationToken, { id: 1, fullName: 'admin' });

  const perSecComp = createCompetition(
    secCompDb,
    { id: 1 },
    {
      name: 'مسابقة حسب القطاع',
      items: [
        { sector: 'التوريد المباشر', itemCode: 'IT-DIRECT', itemName: 'صنف مباشر فقط', equivalentFactor: 2 },
        { sector: 'التوريد المباشر', itemCode: 'IT-SHARED', itemName: 'صنف مشترك بمعاملين', equivalentFactor: 3 },
        { sector: 'الجيش', itemCode: 'IT-ARMY', itemName: 'صنف جيش فقط', equivalentFactor: 1 },
        { sector: 'الجيش', itemCode: 'IT-SHARED', itemName: 'صنف مشترك بمعاملين', equivalentFactor: 1 },
      ],
    }
  );
  // Scoped update to Army only must preserve Direct items and apply Army's new factors
  const updatedPerSec = updateCompetition(secCompDb, perSecComp.id, {
    sectorScope: 'الجيش',
    items: [
      { sector: 'الجيش', itemCode: 'IT-ARMY', itemName: 'صنف جيش فقط', equivalentFactor: 4 },
      { sector: 'الجيش', itemCode: 'IT-SHARED', itemName: 'صنف مشترك بمعاملين', equivalentFactor: 5 },
    ],
  });
  assert.equal(updatedPerSec.items.filter((i) => i.sector === 'التوريد المباشر').length, 2);
  assert.equal(updatedPerSec.items.filter((i) => i.sector === 'الجيش').length, 2);

  const secAdminUser: UserProfile = {
    id: 1,
    username: 'admin',
    fullName: 'admin',
    email: null,
    role: 'admin',
    allowedSectors: ['التوريد المباشر', 'الجيش', 'التوب ريتيل'],
    mustChangePassword: false,
    isActive: true,
    createdAt: '',
  };
  const secRes = getCompetitionAnalytics(secCompDb, secAdminUser, perSecComp.id, { sector: 'ALL' });
  assert.ok((secRes.availableSectors ?? []).includes('التوريد المباشر'));
  assert.ok((secRes.availableSectors ?? []).includes('الجيش'));

  const repDirect = secRes.participants.find((p) => p.participantKey === 'REP::التوريد المباشر::RD1')!;
  const repArmy = secRes.participants.find((p) => p.participantKey === 'REP::الجيش::RA1')!;
  const repTop = secRes.participants.find((p) => p.participantKey === 'REP::التوب ريتيل::RT1')!;
  const deptMgr = secRes.participants.find((p) => p.roleKind === 'department_manager')!;

  // Direct: IT-DIRECT (10 * 2 = 20) + IT-SHARED (4 * 3 = 12) = 32 industrial, 0 commercial
  assert.equal(repDirect.industrialSoldQty, 32);
  assert.equal(repDirect.commercialSoldQty, 0);
  assert.equal(repDirect.soldStandardQty, 32);
  assert.equal((repDirect.achievedItems ?? []).length, 2);
  assert.equal(repDirect.achievedItems!.some((a) => a.itemCode === 'IT-ARMY'), false);

  // Army: IT-SHARED (3 * 5 = 15 industrial) + IT-ARMY (5 * 4 = 20 commercial) = 35 total
  assert.equal(repArmy.industrialSoldQty, 15);
  assert.equal(repArmy.commercialSoldQty, 20);
  assert.equal(repArmy.soldStandardQty, 35);
  assert.equal((repArmy.achievedItems ?? []).length, 2);
  assert.equal(repArmy.achievedItems!.some((a) => a.itemCode === 'IT-DIRECT'), false);

  // Top Retail has 0 configured competition items -> must NOT fall back to Direct/Army items
  assert.equal(repTop.soldStandardQty, 0);
  assert.equal((repTop.achievedItems ?? []).length, 0);

  // Department Manager rolls up Direct + Army with each sector's own items/factors (32 + 15 = 47 ind, 20 com)
  assert.equal(deptMgr.industrialSoldQty, 47);
  assert.equal(deptMgr.commercialSoldQty, 20);
  assert.equal(deptMgr.soldStandardQty, 67);
  assert.equal((deptMgr.achievedItems ?? []).length, 4);

  // Filtering to Direct only returns 2 selected items
  const directFiltered = getCompetitionAnalytics(secCompDb, secAdminUser, perSecComp.id, { sector: 'التوريد المباشر' });
  assert.equal(directFiltered.summary.totalSelectedItems, 2);
  assert.equal(directFiltered.summary.totalStandardSoldQty, 32);

  secCompDb.close();
  fs.rmSync(secCompDir, { recursive: true, force: true });

  // Supabase SQL schema contains per-sector competition_items column & unique constraint
  assert.equal(SUPABASE_SCHEMA_SQL.includes("sector TEXT NOT NULL DEFAULT ''"), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('UNIQUE (competition_id, sector, item_code)'), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('uq_competition_items_sector_code'), true);

  // 49. Customizable Competition Group Labels + Legacy Migration + Calculation Stability
  const labelTmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmcg-comp-labels-'));
  const legacyLabelsDbPath = path.join(labelTmpDir, 'legacy.db');
  const rawLegacyDb = new Database(legacyLabelsDbPath);
  rawLegacyDb.exec(`
    CREATE TABLE users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      full_name TEXT NOT NULL,
      email TEXT,
      role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
      allowed_sectors TEXT NOT NULL DEFAULT '[]',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL
    );
    INSERT INTO users (id, username, full_name, role, password_hash, created_at)
    VALUES (1, 'admin', 'Admin', 'admin', 'x', '2026-11-01T00:00:00Z');
    CREATE TABLE competitions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_by_id INTEGER REFERENCES users(id),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );
    INSERT INTO competitions (id, name, is_active, created_by_id, created_at, updated_at)
    VALUES (1, 'مسابقة قديمة بدون مسميات', 1, 1, '2026-11-01T00:00:00Z', '2026-11-01T00:00:00Z');
  `);
  rawLegacyDb.close();

  const migratedLabelsDb = initDatabase(legacyLabelsDbPath);
  const legacyList = listCompetitions(migratedLabelsDb);
  assert.equal(legacyList.length, 1);
  assert.equal(legacyList[0].group1Label, DEFAULT_COMP_GROUP1_LABEL);
  assert.equal(legacyList[0].group2Label, DEFAULT_COMP_GROUP2_LABEL);
  assert.equal(legacyList[0].sectorGroupLabels, undefined);

  const customComp = createCompetition(
    migratedLabelsDb,
    { id: 1 },
    {
      name: 'مسابقة الكرواسون',
      group1Label: '  كرواسون طعوم انواع  ',
      group2Label: 'مجموعة أصناف ثانية',
      sectorGroupLabels: {
        الجيش: { group1Label: 'كرواسون الجيش', group2Label: 'تجارى الجيش' },
      },
      items: [
        { sector: 'التوريد المباشر', itemCode: 'IT-1', itemName: 'صنف ١', equivalentFactor: 2 },
      ],
    }
  );
  assert.equal(customComp.group1Label, 'كرواسون طعوم انواع');
  assert.equal(customComp.group2Label, 'مجموعة أصناف ثانية');
  assert.deepEqual(customComp.sectorGroupLabels, {
    الجيش: { group1Label: 'كرواسون الجيش', group2Label: 'تجارى الجيش' },
  });

  // Updating labels only preserves existing items; clearing labels falls back to defaults
  const clearedComp = updateCompetition(migratedLabelsDb, customComp.id, {
    group1Label: '',
    group2Label: '   ',
    sectorGroupLabels: {},
  });
  assert.equal(clearedComp.group1Label, DEFAULT_COMP_GROUP1_LABEL);
  assert.equal(clearedComp.group2Label, DEFAULT_COMP_GROUP2_LABEL);
  assert.equal(clearedComp.sectorGroupLabels, undefined);
  assert.equal(clearedComp.items.length, 1);
  assert.equal(clearedComp.items[0].itemCode, 'IT-1');

  // Verify analytics response preserves custom labels and underlying calculation fields
  const analyticsCustom = updateCompetition(migratedLabelsDb, customComp.id, {
    group1Label: 'مجموعة أصناف أولى',
    group2Label: 'مجموعة أصناف ثانية',
  });
  assert.equal(analyticsCustom.group1Label, 'مجموعة أصناف أولى');
  const compAnalytics = getCompetitionAnalytics(
    migratedLabelsDb,
    {
      id: 1,
      username: 'admin',
      fullName: 'Admin',
      email: null,
      role: 'admin',
      allowedSectors: ['التوريد المباشر'],
      mustChangePassword: false,
      isActive: true,
      createdAt: '',
    },
    customComp.id,
    { sector: 'ALL' }
  );
  assert.equal(compAnalytics.competition?.group1Label, 'مجموعة أصناف أولى');
  assert.equal(compAnalytics.competition?.group2Label, 'مجموعة أصناف ثانية');

  migratedLabelsDb.close();
  fs.rmSync(labelTmpDir, { recursive: true, force: true });

  // Supabase SQL schema contains custom competition group label columns & upgrade statement
  assert.equal(SUPABASE_SCHEMA_SQL.includes("group1_label TEXT NOT NULL DEFAULT ''"), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes("group2_label TEXT NOT NULL DEFAULT ''"), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes("sector_group_labels JSONB NOT NULL DEFAULT '{}'::jsonb"), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('ALTER TABLE public.competitions'), true);

  // 50. Manual Competition Item Group Override (Breaking Class A Restriction) + SQLite Migration
  const manualGrpTmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmcg-comp-manual-grp-'));
  const manualGrpDbPath = path.join(manualGrpTmpDir, 'manual-group.db');
  // Seed legacy competition_items schema (with sector, without item_group) to verify auto-migration
  const rawOldItemsDb = new Database(manualGrpDbPath);
  rawOldItemsDb.exec(`
    CREATE TABLE users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      full_name TEXT NOT NULL,
      email TEXT,
      role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
      allowed_sectors TEXT NOT NULL DEFAULT '[]',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL
    );
    INSERT INTO users (id, username, full_name, role, password_hash, created_at)
    VALUES (1, 'admin', 'Admin', 'admin', 'x', '2026-11-01T00:00:00Z');
    CREATE TABLE competitions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      group1_label TEXT NOT NULL DEFAULT '',
      group2_label TEXT NOT NULL DEFAULT '',
      sector_group_labels TEXT NOT NULL DEFAULT '{}',
      is_active INTEGER NOT NULL DEFAULT 1,
      created_by_id INTEGER REFERENCES users(id),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );
    CREATE TABLE competition_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      competition_id INTEGER NOT NULL REFERENCES competitions(id) ON DELETE CASCADE,
      sector TEXT NOT NULL DEFAULT '',
      item_code TEXT NOT NULL,
      item_name TEXT NOT NULL,
      equivalent_factor REAL NOT NULL DEFAULT 1,
      UNIQUE(competition_id, sector, item_code)
    );
    INSERT INTO competitions (id, name, is_active, created_by_id, created_at, updated_at)
    VALUES (1, 'مسابقة قديمة بدون عمود مجموعة', 1, 1, '2026-11-01T00:00:00Z', '2026-11-01T00:00:00Z');
    INSERT INTO competition_items (competition_id, sector, item_code, item_name, equivalent_factor)
    VALUES (1, 'التوريد المباشر', 'IND-1', 'صنف صناعي أول', 2);
  `);
  rawOldItemsDb.close();

  const manualGrpDb = initDatabase(manualGrpDbPath);
  const compItemsCols = manualGrpDb.prepare(`PRAGMA table_info(competition_items)`).all() as Array<{ name: string }>;
  assert.equal(compItemsCols.some((c) => c.name === 'item_group'), true);
  const migratedOldComp = listCompetitions(manualGrpDb).find((c) => c.id === 1)!;
  assert.equal(migratedOldComp.items[0].itemGroup, 0);

  // Import workbook with 2 Class-A Industrial items + 1 Class-A Commercial item
  const mgWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['كود القطاع', 'القطاع'], ['SEC-1', 'التوريد المباشر']]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['القطاع', 'الهدف'], ['التوريد المباشر', 100000]]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'], ['C1', 'سلسلة مباشر', 'إدارة مباشر', 'مشرف 1', 'التوريد المباشر']]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', 'B1', 'فرع مباشر', 'C1', 'سلسلة مباشر', 'RM1', 'مندوب 1', 'مشرف 1', 1000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'], ['RM1', 'مندوب 1', 'التوريد المباشر', 'مشرف 1', 1000]]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'تصنيف التوب ريتيل'],
      ['IND-1', 'كرواسون شيكولاتة', 'صناعى', 'كرواسون', 'كرواسون', 'كرواسون'],
      ['IND-2', 'كرواسون جبنة', 'صناعى', 'كرواسون', 'كرواسون', 'كرواسون'],
      ['COM-1', 'صنف تجاري قديم', 'تجارى', 'تجاري', 'تجاري', 'تجاري'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'], ['B1', 'C1', '2026-11-12', 'RM1', 10, 100]]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    mgWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // IND-1 (Class A: صناعي): Qty 10
      ['2026-11-12', 'C1', 'IND-1', 'RM1', 10, 10, 100],
      // IND-2 (Class A: صناعي): Qty 7 -> manually placed in Group 2!
      ['2026-11-12', 'C1', 'IND-2', 'RM1', 7, 10, 100],
      // COM-1 (Class A: تجاري): Qty 5 -> manually placed in Group 1!
      ['2026-11-12', 'C1', 'COM-1', 'RM1', 5, 10, 100],
    ]),
    'Zsales_Price (2)'
  );
  const mgBuf = XLSX.write(mgWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  const mgVal = validateExcelBuffer(mgBuf, 'Manual_Group_Comp.xlsx', [], manualGrpDb);
  assert.equal(mgVal.canCommit, true);
  commitValidatedImport(manualGrpDb, mgVal.validationToken, { id: 1, fullName: 'admin' });

  const manualComp = createCompetition(
    manualGrpDb,
    { id: 1 },
    {
      name: 'مسابقة توزيع حر',
      group1Label: 'مجموعة أصناف أولى',
      group2Label: 'مجموعة أصناف ثانية',
      items: [
        // Two Class A industrial items split across Group 1 and Group 2 + 1 Commercial item placed in Group 1
        { sector: 'التوريد المباشر', itemCode: 'IND-1', itemName: 'كرواسون شيكولاتة', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'التوريد المباشر', itemCode: 'IND-2', itemName: 'كرواسون جبنة', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'التوريد المباشر', itemCode: 'COM-1', itemName: 'صنف تجاري قديم', equivalentFactor: 4, itemGroup: 1 },
      ],
    }
  );
  assert.equal(manualComp.items.find((i) => i.itemCode === 'IND-1')?.itemGroup, 1);
  assert.equal(manualComp.items.find((i) => i.itemCode === 'IND-2')?.itemGroup, 2);
  assert.equal(manualComp.items.find((i) => i.itemCode === 'COM-1')?.itemGroup, 1);

  const mgAdmin: UserProfile = {
    id: 1,
    username: 'admin',
    fullName: 'Admin',
    email: null,
    role: 'admin',
    allowedSectors: ['التوريد المباشر'],
    mustChangePassword: false,
    isActive: true,
    createdAt: '',
  };
  const mgAnalytics = getCompetitionAnalytics(manualGrpDb, mgAdmin, manualComp.id, { sector: 'التوريد المباشر' });
  const mgRep = mgAnalytics.participants.find((p) => p.participantKey === 'REP::التوريد المباشر::RM1')!;

  // Group 1 = IND-1 (10 * 2 = 20) + COM-1 (5 * 4 = 20) = 40
  assert.equal(mgRep.industrialSoldQty, 40);
  // Group 2 = IND-2 (7 * 3 = 21) -> even though IND-2 is Class A 'صناعى'!
  assert.equal(mgRep.commercialSoldQty, 21);
  assert.equal(mgRep.soldStandardQty, 61);
  assert.equal(mgRep.achievedItems?.find((i) => i.itemCode === 'IND-1')?.itemGroup, 1);
  assert.equal(mgRep.achievedItems?.find((i) => i.itemCode === 'IND-2')?.itemGroup, 2);
  assert.equal(mgRep.achievedItems?.find((i) => i.itemCode === 'COM-1')?.itemGroup, 1);

  // Verify legacy itemGroup = 0 falls back to Class A classification cleanly
  updateCompetition(manualGrpDb, manualComp.id, {
    sectorScope: 'التوريد المباشر',
    items: [
      { sector: 'التوريد المباشر', itemCode: 'IND-1', itemName: 'كرواسون شيكولاتة', equivalentFactor: 2, itemGroup: 0 },
      { sector: 'التوريد المباشر', itemCode: 'COM-1', itemName: 'صنف تجاري قديم', equivalentFactor: 4, itemGroup: 0 },
    ],
  });
  const legacyFallbackAnalytics = getCompetitionAnalytics(manualGrpDb, mgAdmin, manualComp.id, { sector: 'التوريد المباشر' });
  const legacyFallbackRep = legacyFallbackAnalytics.participants.find((p) => p.participantKey === 'REP::التوريد المباشر::RM1')!;
  assert.equal(legacyFallbackRep.industrialSoldQty, 20);
  assert.equal(legacyFallbackRep.commercialSoldQty, 20);
  assert.equal(legacyFallbackRep.achievedItems?.find((i) => i.itemCode === 'IND-1')?.itemGroup, 1);
  assert.equal(legacyFallbackRep.achievedItems?.find((i) => i.itemCode === 'COM-1')?.itemGroup, 2);

  manualGrpDb.close();
  fs.rmSync(manualGrpTmpDir, { recursive: true, force: true });

  // Supabase SQL schema contains item_group column & upgrade statement
  assert.equal(SUPABASE_SCHEMA_SQL.includes('item_group SMALLINT NOT NULL DEFAULT 0'), true);

  // 51. Regression: Multi-sector DEPT_MGR includes Army Group 2 sales + decoupled Group 1/Group 2 target rollup
  const dmArmyTmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'fmcg-dept-mgr-army-g2-'));
  const dmArmyDb = initDatabase(path.join(dmArmyTmpDir, 'dept-mgr-army.db'));
  dmArmyDb
    .prepare(
      `INSERT INTO users (id, username, full_name, role, password_hash, created_at)
       VALUES (1, 'admin', 'Admin', 'admin', 'x', '2026-11-01T00:00:00Z')`
    )
    .run();

  const daWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S2', 'الجيش'],
      ['S3', 'التوب ريتيل'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف'],
      ['التوريد المباشر', 100000],
      ['الجيش', 100000],
      ['التوب ريتيل', 100000],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
      ['CD1', 'سلسلة مباشر', 'إدارة مباشر', 'مشرف مباشر', 'التوريد المباشر'],
      ['CA1', 'سلسلة جيش', 'إدارة جيش', 'مشرف جيش', 'الجيش'],
      ['CT1', 'سلسلة توب', 'إدارة توب', 'مشرف توب', 'التوب ريتيل'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      ['التوريد المباشر', 'BD1', 'فرع مباشر', 'CD1', 'سلسلة مباشر', 'RD1', 'مندوب مباشر', 'مشرف مباشر', 1000],
      ['الجيش', 'BA1', 'فرع جيش', 'CA1', 'سلسلة جيش', 'RA1', 'مندوب جيش', 'مشرف جيش', 1000],
      ['التوب ريتيل', 'BT1', 'فرع توب', 'CT1', 'سلسلة توب', 'RT1', 'مندوب توب', 'مشرف توب', 1000],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
      ['RD1', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', 1000],
      ['RA1', 'مندوب جيش', 'الجيش', 'مشرف جيش', 1000],
      ['RT1', 'مندوب توب', 'التوب ريتيل', 'مشرف توب', 1000],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['DA-1', 'صنف مباشر أول', 'صناعى', 'بسكويت', 'جيش صناعى', 'توب بسكويت'],
      // Army Group 2 item has a chains_category NOT matching DEPT_MGR's `بسكويت` in category_targets!
      ['DA-ARMY-G2', 'صنف جيش مجموعة ثانية', 'تجارى', 'حلويات مختلفة', 'جيش مجموعة ثانية', 'توب بسكويت'],
      ['DA-TOP-1', 'صنف توب ريتيل', 'صناعى', 'بسكويت', 'جيش صناعى', 'توب بسكويت'],
    ]),
    'تعريف الاصناف'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
      ['الجيش', 'مدير قطاع', 'MA1', 'قائد قطاع الجيش', 'جيش صناعى', 0],
      ['التوريد المباشر + الجيش + التوب ريتيل', 'مدير إدارة', 'DM1', 'عبدالستار مصطفى', 'بسكويت', 0],
    ]),
    'اهداف الفئات'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
      ['BD1', 'CD1', '2026-11-15', 'RD1', 10, 100],
      ['BA1', 'CA1', '2026-11-15', 'RA1', 10, 100],
      ['BT1', 'CT1', '2026-11-15', 'RT1', 10, 100],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    daWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
      // Direct: Group 1 = 10 * 2 = 20
      ['2026-11-15', 'CD1', 'DA-1', 'RD1', 10, 10, 100],
      // Army: Group 1 = 5 * 2 = 10, Group 2 = 8 * 3 = 24
      ['2026-11-15', 'CA1', 'DA-1', 'RA1', 5, 10, 100],
      ['2026-11-15', 'CA1', 'DA-ARMY-G2', 'RA1', 8, 10, 100],
      // Top Retail: Group 1 = 4 * 1 = 4
      ['2026-11-15', 'CT1', 'DA-TOP-1', 'RT1', 4, 10, 100],
    ]),
    'Zsales_Price (2)'
  );

  const daVal = validateExcelBuffer(
    XLSX.write(daWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    'DeptMgr_Army_G2.xlsx',
    [],
    dmArmyDb
  );
  assert.equal(daVal.canCommit, true);
  commitValidatedImport(dmArmyDb, daVal.validationToken, { id: 1, fullName: 'admin' });

  const daComp = createCompetition(
    dmArmyDb,
    { id: 1 },
    {
      name: 'مسابقة مدير الإدارة والجيش',
      sectorGroupLabels: {
        الجيش: { group1Label: 'مجموعة جيش 1', group2Label: 'مجموعة جيش 2' },
      },
      items: [
        { sector: 'التوريد المباشر', itemCode: 'DA-1', itemName: 'صنف مباشر أول', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'الجيش', itemCode: 'DA-1', itemName: 'صنف مباشر أول', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'الجيش', itemCode: 'DA-ARMY-G2', itemName: 'صنف جيش مجموعة ثانية', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'التوب ريتيل', itemCode: 'DA-TOP-1', itemName: 'صنف توب ريتيل', equivalentFactor: 1, itemGroup: 1 },
      ],
    }
  );

  const daAdmin: UserProfile = {
    id: 1,
    username: 'admin',
    fullName: 'Admin',
    email: null,
    role: 'admin',
    allowedSectors: ['التوريد المباشر', 'الجيش', 'التوب ريتيل'],
    mustChangePassword: false,
    isActive: true,
    createdAt: '',
  };

  // Decoupled target test:
  // In الجيش: SEC_MGR has Group 1 target = 20 and Group 2 target = 0, while REP has Group 2 target = 48!
  // Previously `secMgrInd > 0` stopped sectorRollupTarget from reading Army Group 2 target from REP/SUP!
  const beforeTargets = getCompetitionAnalytics(dmArmyDb, daAdmin, daComp.id, { sector: 'ALL' });
  const secMgrArmyKey = beforeTargets.participants.find((p) => p.roleKind === 'sector_manager' && p.sectorName === 'الجيش')!.participantKey;
  const repArmyKey = beforeTargets.participants.find((p) => p.roleKind === 'sales_rep' && p.sectorName === 'الجيش')!.participantKey;
  const repDirectKey = beforeTargets.participants.find((p) => p.roleKind === 'sales_rep' && p.sectorName === 'التوريد المباشر')!.participantKey;
  const repTopKey = beforeTargets.participants.find((p) => p.roleKind === 'sales_rep' && p.sectorName === 'التوب ريتيل')!.participantKey;

  saveCompetitionTargets(dmArmyDb, daComp.id, [
    { participantKey: repDirectKey, industrialTargetQty: 40, commercialTargetQty: 0 },
    { participantKey: secMgrArmyKey, industrialTargetQty: 20, commercialTargetQty: 0 },
    { participantKey: repArmyKey, industrialTargetQty: 15, commercialTargetQty: 48 },
    { participantKey: repTopKey, industrialTargetQty: 8, commercialTargetQty: 0 },
  ]);

  const daAll = getCompetitionAnalytics(dmArmyDb, daAdmin, daComp.id, { sector: 'ALL' });
  const daDmRows = daAll.participants.filter((p) => p.roleKind === 'department_manager');
  assert.equal(daDmRows.length, 1, 'Multi-sector DEPT_MGR remains a single combined row');
  const daDm = daDmRows[0];
  assert.deepEqual(daDm.managedSectors, ['التوريد المباشر', 'الجيش', 'التوب ريتيل']);
  // Distinct Army group labels are separated into extraGroups instead of being zeroed or wrongly merged:
  // Direct (20) + Top (4) = 24 in Group 1; Army G1 (10) & Army G2 (24) in extraGroups!
  assert.equal(daDm.industrialSoldQty, 24);
  assert.equal(daDm.commercialSoldQty, 0);
  assert.equal(daDm.soldStandardQty, 58);
  assert.equal(daDm.industrialTargetQty, 48);
  assert.equal(daDm.commercialTargetQty, 0);
  assert.equal(daDm.targetQty, 116);
  assert.equal(daDm.industrialAchievementPct, 50);
  const daArmyExtra1 = daDm.extraGroups?.find((eg) => eg.label === 'مجموعة جيش 1');
  const daArmyExtra2 = daDm.extraGroups?.find((eg) => eg.label === 'مجموعة جيش 2');
  assert.equal(daArmyExtra1?.soldQty, 10);
  assert.equal(daArmyExtra1?.targetQty, 20);
  assert.equal(daArmyExtra1?.achievementPct, 50);
  assert.equal(daArmyExtra2?.soldQty, 24);
  assert.equal(daArmyExtra2?.targetQty, 48);
  assert.equal(daArmyExtra2?.achievementPct, 50);
  assert.equal(daDm.achievedItems?.some((i) => i.sectorName === 'الجيش' && i.itemCode === 'DA-ARMY-G2'), true);

  // Filtered to الجيش alone: still shows Army G1 (10/20 = 50%) & G2 (24/48 = 50%) as 2 groups (no extraGroups)
  const daArmyOnly = getCompetitionAnalytics(dmArmyDb, daAdmin, daComp.id, { sector: 'الجيش' });
  const daDmArmy = daArmyOnly.participants.find((p) => p.roleKind === 'department_manager')!;
  assert.equal(daDmArmy.industrialSoldQty, 10);
  assert.equal(daDmArmy.commercialSoldQty, 24);
  assert.equal(daDmArmy.industrialTargetQty, 20);
  assert.equal(daDmArmy.commercialTargetQty, 48);
  assert.equal(daDmArmy.industrialAchievementPct, 50);
  assert.equal(daDmArmy.commercialAchievementPct, 50);
  assert.equal(daArmyOnly.groupDefinitions?.extraGroups.length, 0);
  assert.equal(daArmyOnly.competition?.sectorGroupLabels?.['الجيش']?.group2Label, 'مجموعة جيش 2');

  // ------------------------------------------------------------------
  // 52. Multi-Sector Group 3 Promotion ("بسكويت بالتمر انواع 5ج" for الجيش alongside shared G1 & Direct/TopRetail G2)
  // ------------------------------------------------------------------
  const g3Comp = createCompetition(
    dmArmyDb,
    { id: 1 },
    {
      name: 'مسابقة المجموعات الثلاث',
      group1Label: 'كرواسون انواع طعوم',
      group2Label: 'الكبوس شاى 200 جم انواع',
      sectorGroupLabels: {
        الجيش: { group1Label: '', group2Label: 'بسكويت بالتمر انواع 5ج' },
      },
      items: [
        // Direct Supply: G1 = DA-1 (x2), G2 (الكبوس) = DA-TOP-1 (Wait: add sales below via DA-1/DA-TOP-1/DA-ARMY-G2)
        // Re-use existing DA-1, DA-TOP-1, DA-ARMY-G2:
        // Direct Supply sold DA-1 = 10*2 = 20 (G1). Make DA-1 in Army = 5*2 = 10 (G1).
        // Make DA-TOP-1 in Top Retail = 4*3 = 12 (G2: الكبوس), and DA-ARMY-G2 in Army = 8*3 = 24 (G3: بسكويت بالتمر)
        { sector: 'التوريد المباشر', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'التوب ريتيل', itemCode: 'DA-TOP-1', itemName: 'الكبوس شاى', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'الجيش', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'الجيش', itemCode: 'DA-ARMY-G2', itemName: 'بسكويت بالتمر انواع 5ج', equivalentFactor: 3, itemGroup: 2 },
      ],
    }
  );

  saveCompetitionTargets(dmArmyDb, g3Comp.id, [
    { participantKey: repDirectKey, industrialTargetQty: 40, commercialTargetQty: 10 },
    { participantKey: repTopKey, industrialTargetQty: 0, commercialTargetQty: 24 },
    { participantKey: secMgrArmyKey, industrialTargetQty: 20, commercialTargetQty: 0 },
    { participantKey: repArmyKey, industrialTargetQty: 15, commercialTargetQty: 48 },
  ]);

  const g3All = getCompetitionAnalytics(dmArmyDb, daAdmin, g3Comp.id, { sector: 'ALL' });
  assert.equal(g3All.groupDefinitions?.group1Label, 'كرواسون انواع طعوم');
  assert.equal(g3All.groupDefinitions?.group2Label, 'الكبوس شاى 200 جم انواع');
  assert.equal(g3All.groupDefinitions?.extraGroups.length, 1);
  const g3Def = g3All.groupDefinitions!.extraGroups[0];
  assert.equal(g3Def.label, 'بسكويت بالتمر انواع 5ج');
  assert.equal(g3Def.slot, 2);
  assert.deepEqual(g3Def.sectors, ['الجيش']);

  const g3Dm = g3All.participants.find((p) => p.roleKind === 'department_manager')!;
  // Group 1 (كرواسون): Direct (20) + Army (10) = 30; Target = Direct(40) + Army(20) = 60 -> 50%
  assert.equal(g3Dm.industrialSoldQty, 30);
  assert.equal(g3Dm.industrialTargetQty, 60);
  assert.equal(g3Dm.industrialAchievementPct, 50);
  // Group 2 (الكبوس شاى 200 جم انواع): Top Retail (12); Target = Direct(10) + Top(24) = 34 -> 35.29% (NOT mixed with Army!)
  assert.equal(g3Dm.commercialSoldQty, 12);
  assert.equal(g3Dm.commercialTargetQty, 34);
  assert.equal(g3Dm.commercialAchievementPct, 35.29);
  // Group 3 (بسكويت بالتمر انواع 5ج): Army G2 = 24; Target = 48 -> 50%
  assert.equal(g3Dm.extraGroups?.length, 1);
  assert.equal(g3Dm.extraGroups![0].label, 'بسكويت بالتمر انواع 5ج');
  assert.equal(g3Dm.extraGroups![0].applicable, true);
  assert.equal(g3Dm.extraGroups![0].soldQty, 24);
  assert.equal(g3Dm.extraGroups![0].targetQty, 48);
  assert.equal(g3Dm.extraGroups![0].achievementPct, 50);
  // Overall row totals = G1 + G2 + G3
  assert.equal(g3Dm.soldStandardQty, 66);
  assert.equal(g3Dm.targetQty, 142);

  // Army Rep row: Group 2 (الكبوس) is N/A, Group 3 (بسكويت بالتمر) is applicable and holds 24 / 48 (50%)
  const g3ArmyRep = g3All.participants.find((p) => p.participantKey === repArmyKey)!;
  assert.equal(g3ArmyRep.industrialApplicable, true);
  assert.equal(g3ArmyRep.commercialApplicable, false);
  assert.equal(g3ArmyRep.extraGroups![0].applicable, true);
  assert.equal(g3ArmyRep.extraGroups![0].soldQty, 24);
  assert.equal(g3ArmyRep.extraGroups![0].targetQty, 48);
  assert.equal(g3ArmyRep.extraGroups![0].achievementPct, 50);

  // Top Retail Rep row: Group 2 (الكبوس) is applicable, Group 3 (بسكويت بالتمر) is N/A
  const g3TopRep = g3All.participants.find((p) => p.participantKey === repTopKey)!;
  assert.equal(g3TopRep.commercialApplicable, true);
  assert.equal(g3TopRep.commercialSoldQty, 12);
  assert.equal(g3TopRep.extraGroups![0].applicable, false);

  // Summary matches DEPT_MGR totals across all 3 groups
  assert.equal(g3All.summary.totalIndustrialSoldQty, 30);
  assert.equal(g3All.summary.totalIndustrialTargetQty, 60);
  assert.equal(g3All.summary.totalCommercialSoldQty, 12);
  assert.equal(g3All.summary.totalCommercialTargetQty, 34);
  assert.equal(g3All.summary.extraGroups?.length, 1);
  assert.equal(g3All.summary.extraGroups![0].label, 'بسكويت بالتمر انواع 5ج');
  assert.equal(g3All.summary.extraGroups![0].itemCount, 1);
  assert.equal(g3All.summary.extraGroups![0].soldQty, 24);
  assert.equal(g3All.summary.extraGroups![0].targetQty, 48);
  assert.equal(g3All.summary.extraGroups![0].achievementPct, 50);
  assert.equal(g3All.summary.totalStandardSoldQty, 66);
  assert.equal(g3All.summary.totalTargetQty, 142);

  // ------------------------------------------------------------------
  // 53. Dynamic Label-Driven Partitioning Edge Cases:
  //     a) Per-sector overrides without global label + inactive 4th sector spawns NO phantom extra group
  //     b) Cross-slot identical label merging (Army swaps slot 1/slot 2 labels & still merges by label!)
  //     c) Identical 2 groups across all sectors hides Group 3+ completely
  // ------------------------------------------------------------------
  dmArmyDb
    .prepare(
      `INSERT INTO branches (batch_id, branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name)
       VALUES ((SELECT MAX(id) FROM import_batches WHERE status = 'active'), 'B-INACTIVE', 'فرع خامل', 'قطاع خامل', 0, '', '', '', '', '')`
    )
    .run();

  const dynComp = createCompetition(
    dmArmyDb,
    { id: 1 },
    {
      name: 'مسابقة المسميات الديناميكية',
      sectorGroupLabels: {
        'التوريد المباشر': { group1Label: 'كرواسون انواع طعوم', group2Label: 'الكبوس شاى 200 جم انواع' },
        'التوب ريتيل': { group1Label: 'كرواسون انواع طعوم', group2Label: 'الكبوس شاى 200 جم انواع' },
        // Army puts unique group in slot 1 & shared Group 1 label in slot 2!
        الجيش: { group1Label: 'بسكويت بالتمر انواع 5ج', group2Label: 'كرواسون انواع طعوم' },
      },
      items: [
        { sector: 'التوريد المباشر', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'التوب ريتيل', itemCode: 'DA-TOP-1', itemName: 'الكبوس شاى', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'الجيش', itemCode: 'DA-ARMY-G2', itemName: 'بسكويت بالتمر انواع 5ج', equivalentFactor: 3, itemGroup: 1 },
        { sector: 'الجيش', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 2 },
      ],
    }
  );

  saveCompetitionTargets(dmArmyDb, dynComp.id, [
    { participantKey: repDirectKey, industrialTargetQty: 40, commercialTargetQty: 10 },
    { participantKey: repTopKey, industrialTargetQty: 0, commercialTargetQty: 24 },
    { participantKey: secMgrArmyKey, industrialTargetQty: 0, commercialTargetQty: 20 },
    { participantKey: repArmyKey, industrialTargetQty: 48, commercialTargetQty: 15 },
  ]);

  const dynAll = getCompetitionAnalytics(dmArmyDb, daAdmin, dynComp.id, { sector: 'ALL' });
  assert.equal(dynAll.groupDefinitions?.group1Label, 'كرواسون انواع طعوم');
  assert.equal(dynAll.groupDefinitions?.group2Label, 'الكبوس شاى 200 جم انواع');
  assert.equal(dynAll.groupDefinitions?.group1SectorSlots?.['الجيش'], 2);
  // Inactive 4th sector must NOT spawn a phantom extra group
  assert.equal(dynAll.groupDefinitions?.extraGroups.length, 1);
  assert.equal(dynAll.groupDefinitions?.extraGroups[0].label, 'بسكويت بالتمر انواع 5ج');
  assert.equal(dynAll.groupDefinitions?.extraGroups[0].sectorSlots?.['الجيش'], 1);

  const dynDm = dynAll.participants.find((p) => p.roleKind === 'department_manager')!;
  // Group 1 (كرواسون): Direct (slot 1: 20) + Army (slot 2: 10) = 30; Target = 40 + 20 = 60 -> 50%
  assert.equal(dynDm.industrialSoldQty, 30);
  assert.equal(dynDm.industrialTargetQty, 60);
  assert.equal(dynDm.industrialAchievementPct, 50);
  // Group 2 (الكبوس شاى): Top Retail (12), Target = 10 + 24 = 34 -> 35.29%
  assert.equal(dynDm.commercialSoldQty, 12);
  assert.equal(dynDm.commercialTargetQty, 34);
  assert.equal(dynDm.commercialAchievementPct, 35.29);
  // Group 3 (بسكويت بالتمر): Army (slot 1: 24), Target = 48 -> 50%
  assert.equal(dynDm.extraGroups?.length, 1);
  assert.equal(dynDm.extraGroups![0].label, 'بسكويت بالتمر انواع 5ج');
  assert.equal(dynDm.extraGroups![0].soldQty, 24);
  assert.equal(dynDm.extraGroups![0].targetQty, 48);
  assert.equal(dynDm.extraGroups![0].achievementPct, 50);

  // Clearing per-sector overrides so all sectors share the same 2 groups automatically hides Group 3
  updateCompetition(dmArmyDb, dynComp.id, {
    group1Label: 'كرواسون انواع طعوم',
    group2Label: 'الكبوس شاى 200 جم انواع',
    sectorGroupLabels: {},
  });
  const dynUnified = getCompetitionAnalytics(dmArmyDb, daAdmin, dynComp.id, { sector: 'ALL' });
  assert.equal(dynUnified.groupDefinitions?.extraGroups.length, 0);
  assert.equal(dynUnified.summary.extraGroups, undefined);

  // ------------------------------------------------------------------
  // 54. Phrasing & Normalization Unification ("الكبوس 200 جم انواع" + "الكبوس شاى 200 جم انواع")
  //     When Direct / Top Retail share the exact same items with slight phrasing/spacing/ي-vs-ى diffs,
  //     the engine unifies them into ONE canonical column ("الكبوس شاى 200 جم انواع") with merged sales/targets,
  //     while preserving Army's distinct Group 2 ("بسكويت بالتمر انواع 5ج") as Group 3.
  // ------------------------------------------------------------------
  const teaVarComp = createCompetition(
    dmArmyDb,
    { id: 1 },
    {
      name: 'مسابقة توحيد مسمى الشاي',
      group1Label: 'كرواسون انواع طعوم',
      group2Label: 'الكبوس 200 جم انواع',
      sectorGroupLabels: {
        'التوريد المباشر': { group1Label: '', group2Label: 'الكبوس شاى 200 جم انواع' },
        'التوب ريتيل': { group1Label: '', group2Label: 'الكبوس شاي 200جم انواع' },
        الجيش: { group1Label: '', group2Label: 'بسكويت بالتمر انواع 5ج' },
      },
      items: [
        { sector: 'التوريد المباشر', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'التوريد المباشر', itemCode: 'DA-TOP-1', itemName: 'الكبوس شاى', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'التوب ريتيل', itemCode: 'DA-TOP-1', itemName: 'الكبوس شاى', equivalentFactor: 3, itemGroup: 2 },
        { sector: 'الجيش', itemCode: 'DA-1', itemName: 'كرواسون', equivalentFactor: 2, itemGroup: 1 },
        { sector: 'الجيش', itemCode: 'DA-ARMY-G2', itemName: 'بسكويت بالتمر انواع 5ج', equivalentFactor: 3, itemGroup: 2 },
      ],
    }
  );

  saveCompetitionTargets(dmArmyDb, teaVarComp.id, [
    { participantKey: repDirectKey, industrialTargetQty: 40, commercialTargetQty: 16 },
    { participantKey: repTopKey, industrialTargetQty: 0, commercialTargetQty: 24 },
    { participantKey: secMgrArmyKey, industrialTargetQty: 20, commercialTargetQty: 0 },
    { participantKey: repArmyKey, industrialTargetQty: 15, commercialTargetQty: 48 },
  ]);

  const teaVarAll = getCompetitionAnalytics(dmArmyDb, daAdmin, teaVarComp.id, { sector: 'ALL' });
  assert.equal(teaVarAll.groupDefinitions?.group1Label, 'كرواسون انواع طعوم');
  assert.equal(teaVarAll.groupDefinitions?.group2Label, 'الكبوس شاى 200 جم انواع');
  // Must have ONLY 1 extra group (بسكويت بالتمر) — NO duplicate "الكبوس 200 جم انواع" column!
  assert.equal(teaVarAll.groupDefinitions?.extraGroups.length, 1);
  assert.equal(teaVarAll.groupDefinitions?.extraGroups[0].label, 'بسكويت بالتمر انواع 5ج');

  const teaVarDm = teaVarAll.participants.find((p) => p.roleKind === 'department_manager')!;
  assert.equal(teaVarDm.commercialSoldQty, 12);
  assert.equal(teaVarDm.commercialTargetQty, 40); // Direct(16) + TopRetail(24) merged into single column!
  assert.equal(teaVarDm.commercialAchievementPct, 30); // 12 / 40 = 30%
  assert.equal(teaVarDm.extraGroups?.length, 1);
  assert.equal(teaVarDm.extraGroups![0].soldQty, 24);
  assert.equal(teaVarDm.extraGroups![0].targetQty, 48);

  dmArmyDb.close();
  fs.rmSync(dmArmyTmpDir, { recursive: true, force: true });

  // ------------------------------------------------------------------
  // 55. Monthly Period Isolation (`YYYY-MM`) for Sector, Category & Rep Targets
  //     (Month 11 vs Month 12 never overwrite or bleed into each other, and `الهدف الشهري` is never parsed as a period!)
  // ------------------------------------------------------------------
  const isoDb = createSeededTestDb();
  const buildMonthWb = (
    monthPrefix: string,
    directTarget: number,
    centralTarget: number,
    catTarget: number,
    repTarget: number
  ): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الموظف', 'الاسم', 'كود المجموعه', 'اسم المجموعه', 'النوع', 'كود القطاع', 'القطاع'],
        ['51', 'مدير مباشر', '61', 'م1', 'مدير قطاع', 'S1', 'التوريد المباشر'],
        ['52', 'مدير مركزي', '62', 'م2', 'مدير قطاع', 'S2', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف الشهري'],
        ['التوريد المباشر', directTarget],
        ['التوريد المركزي', centralTarget],
        ['التوب ريتيل', 0],
        ['الجيش', 0],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
        ['00910001', 'سلسلة مباشر', 'إدارة مباشر', 'التوريد المباشر', 'مشرف مباشر'],
        ['00920001', 'سلسلة مركزي', 'إدارة مركزي', 'التوريد المركزي', 'مشرف مركزي'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['9901', 'فرع مباشر', 'التوريد المباشر', '00910001', 'سلسلة مباشر', 'R91', 'مندوب مباشر', 'مشرف مباشر', directTarget],
        ['9902', 'فرع مركزي', 'التوريد المركزي', '00920001', 'سلسلة مركزي', 'R92', 'مندوب مركزي', 'مشرف مركزي', centralTarget],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف الشهري'],
        ['R91', 'مندوب مباشر', 'التوريد المباشر', 'مشرف مباشر', repTarget],
        ['R92', 'مندوب مركزي', 'التوريد المركزي', 'مشرف مركزي', centralTarget],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'اسم الصنف', 'تصنيف السلاسل', 'تصنيف A'],
        ['SKU-ISO', 'صنف عزل', 'مقرمشات', 'صناعى'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الوظيفة', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مندوب مبيعات', 'R91', 'مندوب مباشر', 'مقرمشات', catTarget],
      ]),
      'اهداف الفئات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['admin', 'الكل']]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
        [`DOC-${monthPrefix}-1`, '00910001', '9901', `${monthPrefix}-10`, 'R91', 'SKU-ISO', 10, 140, 5000, 4860],
        [`DOC-${monthPrefix}-2`, '00920001', '9902', `${monthPrefix}-10`, 'R92', 'SKU-ISO', 20, 280, 10000, 9720],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
        [`ZDOC-${monthPrefix}-1`, `${monthPrefix}-10`, '00910001', 'SKU-ISO', 'R91', 10, 140, 5000, 4860],
        [`ZDOC-${monthPrefix}-2`, `${monthPrefix}-10`, '00920001', 'SKU-ISO', 'R92', 20, 280, 10000, 9720],
      ]),
      'Zsales_Price (2)'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  const repM11 = validateExcelBuffer(buildMonthWb('2026-11', 10000, 20000, 3000, 11000), 'M11.xlsx', [], isoDb);
  assert.equal(repM11.canCommit, true);
  commitValidatedImport(isoDb, repM11.validationToken, { id: 1, fullName: 'مدير النظام' });

  const repM12 = validateExcelBuffer(buildMonthWb('2026-12', 15000, 25000, 4500, 16000), 'M12.xlsx', [], isoDb);
  assert.equal(repM12.canCommit, true);
  commitValidatedImport(isoDb, repM12.validationToken, { id: 1, fullName: 'مدير النظام' });

  const secPeriods = isoDb
    .prepare(`SELECT sector_name, period_key, monthly_target FROM sector_period_targets ORDER BY period_key, sector_name`)
    .all() as Array<{ sector_name: string; period_key: string; monthly_target: number }>;
  assert.equal(
    secPeriods.every((p) => p.period_key === '2026-11' || p.period_key === '2026-12'),
    true,
    `No phantom period from 'الهدف الشهري' allowed: ${JSON.stringify(secPeriods)}`
  );

  const dashNov = getDashboardSummary(isoDb, adminUser, { source: 'VF05N', startDate: '2026-11-01', endDate: '2026-11-30' });
  const dashDec = getDashboardSummary(isoDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31' });
  const dashBoth = getDashboardSummary(isoDb, adminUser, { source: 'VF05N' });
  assert.equal(dashNov.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.target, 10000);
  assert.equal(dashNov.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.target, 20000);
  assert.equal(dashDec.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.target, 15000);
  assert.equal(dashDec.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.target, 25000);
  assert.equal(dashBoth.sectors.find((s) => s.sectorName === 'التوريد المباشر')!.target, 25000);
  assert.equal(dashBoth.sectors.find((s) => s.sectorName === 'التوريد المركزي')!.target, 45000);

  // Manual rep target isolation by period (2026-11 vs 2026-12)
  saveRepTargetMode(isoDb, 'manual', adminUser);
  saveRepManualTargets(
    isoDb,
    [{ repCode: 'R91', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 12345 }],
    adminUser,
    { periodKey: '2026-11' }
  );
  saveRepManualTargets(
    isoDb,
    [{ repCode: 'R91', repName: 'مندوب مباشر', sectorName: 'التوريد المباشر', targetValue: 67890 }],
    adminUser,
    { periodKey: '2026-12' }
  );
  const repsNov = getRepsAnalytics(isoDb, adminUser, { source: 'VF05N', startDate: '2026-11-01', endDate: '2026-11-30', targetMode: 'manual' });
  const repsDec = getRepsAnalytics(isoDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31', targetMode: 'manual' });
  assert.equal(repsNov.find((r) => r.repCode === 'R91')!.target, 12345);
  assert.equal(repsDec.find((r) => r.repCode === 'R91')!.target, 67890);

  // Category target isolation by period (2026-11 vs 2026-12)
  saveItemCategoryTargets(
    isoDb,
    [{ sectorName: 'التوريد المباشر', jobTitle: 'مندوب مبيعات', employeeName: 'مندوب مباشر', categoryName: 'مقرمشات', targetValue: 3333, periodKey: '2026-11' }],
    adminUser
  );
  saveItemCategoryTargets(
    isoDb,
    [{ sectorName: 'التوريد المباشر', jobTitle: 'مندوب مبيعات', employeeName: 'مندوب مباشر', categoryName: 'مقرمشات', targetValue: 7777, periodKey: '2026-12' }],
    adminUser
  );
  const catsNov = getItemCategoriesAnalytics(isoDb, adminUser, { source: 'VF05N', startDate: '2026-11-01', endDate: '2026-11-30' });
  const catsDec = getItemCategoriesAnalytics(isoDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31' });
  assert.equal(catsNov.rows.find((r) => r.employeeName === 'مندوب مباشر')!.target, 3333);
  assert.equal(catsDec.rows.find((r) => r.employeeName === 'مندوب مباشر')!.target, 7777);

  // ------------------------------------------------------------------
  // 56. Space-Preserving Category Target Key & Zero Collision (`أ ب` vs `أب`)
  // ------------------------------------------------------------------
  assert.notEqual(
    buildItemCategoryTargetKey('التوريد المباشر', 'مندوب مبيعات', 'مندوب', 'أ ب', '2026-11'),
    buildItemCategoryTargetKey('التوريد المباشر', 'مندوب مبيعات', 'مندوب', 'أب', '2026-11'),
    'Spaces must be preserved in item_category_targets keys to prevent collision'
  );

  // ------------------------------------------------------------------
  // 57. Commissions Summary Deduplication Helper (`ALL` vs filtered role) & Branch Dedup
  // ------------------------------------------------------------------
  const commRes = getCommissionsAnalytics(isoDb, adminUser, { source: 'VF05N', startDate: '2026-12-01', endDate: '2026-12-31' });
  const kpisAll = computeCommissionSummaryKpis(commRes.participants, 'ALL');
  const kpisRepOnly = computeCommissionSummaryKpis(
    commRes.participants.filter((p) => p.roleKind === 'sales_rep'),
    'sales_rep'
  );
  assert.equal(kpisAll.isDeduplicated, true);
  assert.equal(kpisRepOnly.isDeduplicated, false);
  // Deduplicated target in 'ALL' must never sum dept_mgr + sec_mgr + sup + rep all together
  const rawParticipantTargetSum = commRes.participants.reduce((s, p) => s + p.target, 0);
  assert.ok(kpisAll.totalTarget < rawParticipantTargetSum || commRes.participants.length <= 1);

  // ------------------------------------------------------------------
  // 58. Competition Legacy `sector = ''` Exclusion When Explicit Sector Items Exist
  // ------------------------------------------------------------------
  const legComp = createCompetition(
    isoDb,
    { id: 1 },
    {
      name: 'مسابقة عزل الأصناف الموروثة',
      items: [
        { sector: 'التوريد المباشر', itemCode: 'SKU-ISO', itemName: 'صنف عزل', equivalentFactor: 1, itemGroup: 1 },
      ],
    }
  );
  // Inject a legacy fallback item with sector = '' on the same competition
  isoDb
    .prepare(
      `INSERT INTO competition_items (competition_id, sector, item_code, item_name, equivalent_factor, item_group)
       VALUES (?, '', 'SKU-ISO', 'صنف موروث', 5, 2)`
    )
    .run(legComp.id);
  const legResAll = getCompetitionAnalytics(isoDb, adminUser, legComp.id, {
    sector: 'ALL',
    startDate: '2026-12-01',
    endDate: '2026-12-31',
  });
  const directRepLeg = legResAll.participants.find((p) => p.employeeCode === 'R91');
  assert.ok(directRepLeg);
  // Must ONLY count the explicit sector item (group 1: 10*1 = 10) and NEVER double-count legacy sector = '' item in group 2!
  assert.equal(directRepLeg!.industrialSoldQty, 10);
  assert.equal(directRepLeg!.commercialSoldQty, 0);

  // ------------------------------------------------------------------
  // 59. Dynamic `department_manager_rules` & `autoRollup: false` Manual Overrides
  // ------------------------------------------------------------------
  saveDepartmentManagerRules(
    isoDb,
    [
      ...getDepartmentManagerRules(isoDb),
      {
        matchNames: ['مدير مخصص'],
        defaultDisplayName: 'مدير مخصص',
        sectors: ['التوريد المباشر'],
        sectorLabel: 'التوريد المباشر',
        autoRollup: false,
      },
    ],
    adminUser
  );
  const savedRules = getDepartmentManagerRules(isoDb);
  assert.equal(savedRules.some((r) => r.defaultDisplayName === 'مدير مخصص' && r.autoRollup === false), true);
  saveItemCategoryTargets(
    isoDb,
    [
      {
        sectorName: 'التوريد المباشر',
        jobTitle: 'مدير إدارة',
        employeeName: 'مدير مخصص',
        categoryName: 'مقرمشات',
        targetValue: 9191,
        periodKey: '2026-12',
      },
    ],
    adminUser
  );
  const catsCustomMgr = getItemCategoriesAnalytics(isoDb, adminUser, {
    source: 'VF05N',
    startDate: '2026-12-01',
    endDate: '2026-12-31',
  });
  const customMgrRow = catsCustomMgr.rows.find((r) => r.employeeName === 'مدير مخصص');
  assert.ok(customMgrRow, 'Dynamic custom department manager rule must emit analytics row');
  assert.equal(customMgrRow!.isAutoTarget, false);
  assert.equal(customMgrRow!.target, 9191);

  isoDb.close();

  // ------------------------------------------------------------------
  // 60. Supabase Schema Parity, Atomic RPC & Hardened Security Checks
  // ------------------------------------------------------------------
  const supabaseSqlBridgeSrc = fs.readFileSync(
    path.join(process.cwd(), 'src', 'utils', 'supabase-sql.ts'),
    'utf8'
  );
  assert.ok(
    supabaseSqlBridgeSrc.includes("import schemaSql from '../../supabase/schema.sql?raw';"),
    'src/utils/supabase-sql.ts must import supabase/schema.sql via Vite ?raw as Single Source of Truth'
  );
  assert.equal(
    supabaseSqlBridgeSrc.includes('CREATE TABLE IF NOT EXISTS'),
    false,
    'src/utils/supabase-sql.ts must NOT duplicate SQL DDL inline'
  );
  assert.equal(SUPABASE_SCHEMA_SQL.includes('CREATE OR REPLACE FUNCTION public.replace_competition_items'), true);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('CREATE POLICY "allow_app_access"'), false);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('GRANT ALL PRIVILEGES'), false);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('1522186'), false);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('sales_period'), false);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('CREATE INDEX IF NOT EXISTS idx_sales_batch_source'), false);
  assert.equal(SUPABASE_SCHEMA_SQL.includes('CREATE INDEX IF NOT EXISTS idx_comp_items_comp '), false);

  // ------------------------------------------------------------------
  // 61. Single Source of Truth: Approved Branch Definitions Reconcile Validator & Engines
  // ------------------------------------------------------------------
  const ssotDb = createSeededTestDb();
  const buildSsotWb = (periodKey: string, brSector: string, brSup: string, includeUndefinedBranch = false): Buffer => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S1', 'التوريد المركزي'],
        ['S2', 'التوب ريتيل'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المركزي', 50000],
        ['التوب ريتيل', 50000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['CH-S1', 'سلسلة مركزي', 'إدارة مركزي', brSup, brSector],
        ['CH-S2', 'سلسلة توب', 'إدارة توب', 'مشرف توب', 'التوب ريتيل'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    const brRows: Array<Array<string | number>> = [
      ['الفترة', 'القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
      [periodKey, brSector, 'BR-SSOT-1', 'فرع المرجع', 'CH-S1', 'سلسلة مركزي', 'REP-S1', 'مندوب 1', brSup, periodKey === '2026-11' ? 12000 : 18000],
      [periodKey, 'التوب ريتيل', 'BR-SSOT-2', 'فرع توب', 'CH-S2', 'سلسلة توب', 'REP-S2', 'مندوب 2', 'مشرف توب', 10000],
    ];
    if (includeUndefinedBranch) {
      brRows.push([periodKey, 'التوريد المركزي', 'BR-NOSUP-X', 'فرع بدون مشرف', 'CH-S1', 'سلسلة مركزي', 'REP-S1', 'مندوب 1', '', 5000]);
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(brRows), 'تعريف الفروع و الاهداف');
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['REP-S1', 'مندوب 1', brSector, brSup, 12000],
        ['REP-S2', 'مندوب 2', 'التوب ريتيل', 'مشرف توب', 10000],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف التوب ريتيل'],
        ['IT-S1', 'صنف 1', 'صناعى', 'بسكويت', 'كيك + حلويات'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    const bDate = `${periodKey}-15`;
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['BR-SSOT-1', 'CH-S1', bDate, 'REP-S1', 100, 1000],
        ['BR-SSOT-2', 'CH-S2', bDate, 'REP-S2', 50, 500],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        [bDate, 'CH-S1', 'IT-S1', 'REP-S1', 10, 100, 1000],
        [bDate, 'CH-S2', 'IT-S1', 'REP-S2', 5, 50, 500],
      ]),
      'Zsales_Price (2)'
    );
    // Intentionally assign supervisor `مشرف مشترك` under `التوب ريتيل` in `category_targets`, while branch is defined in `التوريد المركزي`
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-SHARED', 'مشرف مشترك', 'كيك + حلويات', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-T', 'مشرف توب', 'كيك + حلويات', 0],
      ]),
      'اهداف الفئات'
    );
    return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  };

  // Month 11 import: branch in `التوريد المركزي` supervised by `مشرف مشترك` while `category_targets` lists `التوب ريتيل`
  const ssotRep1 = validateExcelBuffer(buildSsotWb('2026-11', 'التوريد المركزي', 'مشرف مشترك'), 'SSOT_Nov.xlsx', [], ssotDb);
  assert.equal(ssotRep1.canCommit, true);
  const ssotSup1 = ssotRep1.comprehensiveAudit!.levels.find((l) => l.key === 'supervision')!;
  assert.equal(ssotSup1.hasIssues, false, 'Branch definition SSOT must auto-align category_targets mismatch without unresolved warning');
  assert.equal(ssotSup1.affectedRecords, 0);
  assert.ok((ssotSup1.resolvedCount ?? 0) > 0, 'Auto-aligned branch/chain items must be tracked in resolvedCount');
  assert.ok(ssotSup1.resolvedExamples?.some((ex) => ex.issueType === 'مطابق بعد تطبيق تعريف الفروع' && ex.codeOrName.includes('BR-SSOT-1')));
  commitValidatedImport(ssotDb, ssotRep1.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Re-validate Month 12 updating branch sector/supervisor -> stays clean & idempotent, never alters Month 11
  const ssotRep2 = validateExcelBuffer(
    buildSsotWb('2026-12', 'التوب ريتيل', 'مشرف توب'),
    'SSOT_Dec.xlsx',
    getActiveSalesPeriods(ssotDb),
    ssotDb
  );
  assert.equal(ssotRep2.canCommit, true);
  const ssotSup2 = ssotRep2.comprehensiveAudit!.levels.find((l) => l.key === 'supervision')!;
  assert.equal(ssotSup2.hasIssues, false, 'Re-import for month 12 must not raise false conflict with month 11 branch rows');
  commitValidatedImport(ssotDb, ssotRep2.validationToken, { id: 1, fullName: 'مدير النظام' });

  // Verify Month 11 branch definition & target remain completely isolated and untouched
  const novBranches = getBranchesAnalytics(ssotDb, adminUser, {
    source: 'VF05N',
    startDate: '2026-11-01',
    endDate: '2026-11-30',
  });
  const novRef = novBranches.branches.find((b) => b.branchCode === 'BR-SSOT-1');
  assert.ok(novRef, 'Month 11 branch BR-SSOT-1 must still exist');
  assert.equal(novRef!.sectorName, 'التوريد المركزي');
  assert.equal(novRef!.supervisorName, 'مشرف مشترك');
  assert.equal(novRef!.target, 12000);

  // Verify Month 12 branch analytics reflects updated approved definition
  const decBranches = getBranchesAnalytics(ssotDb, adminUser, {
    source: 'VF05N',
    startDate: '2026-12-01',
    endDate: '2026-12-31',
  });
  const decRef = decBranches.branches.find((b) => b.branchCode === 'BR-SSOT-1' && b.sectorName === 'التوب ريتيل');
  assert.ok(decRef, 'Month 12 branch BR-SSOT-1 must reflect updated sector التوب ريتيل');
  assert.equal(decRef!.supervisorName, 'مشرف توب');
  assert.equal(decRef!.target, 18000);

  // Truly undefined supervisor on a branch must STILL raise a clear unresolved warning
  const ssotRepUndef = validateExcelBuffer(
    buildSsotWb('2026-12', 'التوب ريتيل', 'مشرف توب', true),
    'SSOT_Dec_Undef.xlsx',
    getActiveSalesPeriods(ssotDb),
    ssotDb
  );
  const ssotSupUndef = ssotRepUndef.comprehensiveAudit!.levels.find((l) => l.key === 'supervision')!;
  assert.equal(ssotSupUndef.hasIssues, true, 'Branch missing supervisor must still trigger an unresolved warning');
  assert.ok(ssotSupUndef.examples.some((ex) => ex.codeOrName.includes('BR-NOSUP-X')));

  ssotDb.close();

  // ------------------------------------------------------------------
  // 62. Step 1 Architectural Safeguards: Strict period_key, staged_imports TTL, dynamic DB sectors
  // ------------------------------------------------------------------
  const ttlDb = createSeededTestDb();
  const ttlWb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['كود القطاع', 'القطاع'],
      ['S1', 'التوريد المباشر'],
      ['S-NEW', 'قطاع تجريبي مخصص'],
    ]),
    'القطاعات'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['القطاع', 'الهدف', 'الفترة'],
      ['التوريد المباشر', 50000, '2026-11'],
      ['قطاع تجريبي مخصص', 12000, '2026-11'],
    ]),
    'اهداف القطاعات'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['كود العميل', 'اسم السلسلة', 'الإدارة', 'القطاع', 'المشرف'],
      ['C1', 'سلسلة ١', 'إدارة ١', 'التوريد المباشر', 'مشرف ١'],
    ]),
    'تعريف الادارات والقطاعات'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الفرع', 'اسم الفرع', 'القطاع', 'الهدف', 'كود السلسلة', 'اسم السلسلة', 'كود المندوب', 'اسم المندوب', 'المشرف'],
      ['B1', 'فرع ١', 'التوريد المباشر', 50000, 'C1', 'سلسلة ١', 'R1', 'مندوب ١', 'مشرف ١'],
    ]),
    'تعريف الفروع و الاهداف'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['كود المندوب', 'اسم المندوب', 'القطاع', 'المشرف', 'الهدف'],
      ['R1', 'مندوب ١', 'التوريد المباشر', 'مشرف ١', 50000],
    ]),
    'تعريف مندوبى البيع'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Payer', 'Sold-to Party', 'Billing Dt.', 'Sales Emp.', 'Material', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'New Net Value BT'],
      ['D1', 'C1', 'B1', '2026-11-15', 'R1', '', 1, 140, 1000, 860],
    ]),
    'VF05N (2)'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['Billing Document', 'Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T', 'Net Value Without TA'],
      ['Z1', '2026-11-15', 'C1', 'IT1', 'R1', 1, 140, 1000, 860],
    ]),
    'Zsales_Price (2)'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['اسم المستخدم', 'الاسم الكامل', 'الدور', 'القطاعات'],
      ['admin', 'مدير النظام', 'admin', 'الكل'],
    ]),
    'تعريف المستخدمين'
  );
  XLSX.utils.book_append_sheet(
    ttlWb,
    XLSX.utils.aoa_to_sheet([
      ['كود الصنف', 'اسم الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
      ['IT1', 'صنف تجريبي', 'تجارى', 'مقرمشات', 'مقرمشات', 'مقرمشات'],
    ]),
    'تعريف الاصناف'
  );
  const ttlBuf = XLSX.write(ttlWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  const ttlReport = validateExcelBuffer(ttlBuf, 'TTL_Test.xlsx', [], ttlDb);
  assert.equal(ttlReport.canCommit, true);
  const stagedRow = ttlDb
    .prepare(`SELECT validation_token, expires_at_ms FROM staged_imports WHERE validation_token = ?`)
    .get(ttlReport.validationToken) as { validation_token: string; expires_at_ms: number } | undefined;
  assert.ok(stagedRow, 'Validated import must be persisted inside staged_imports table');
  assert.ok(stagedRow!.expires_at_ms > Date.now(), 'staged_imports row must have a future TTL expiry');

  // Expired token must be rejected and pruned
  const expiredReport = validateExcelBuffer(ttlBuf, 'Expired_Test.xlsx', [], ttlDb);
  ttlDb.prepare(`UPDATE staged_imports SET expires_at_ms = ? WHERE validation_token = ?`).run(Date.now() - 1000, expiredReport.validationToken);
  assert.throws(
    () => commitValidatedImport(ttlDb, expiredReport.validationToken, { id: 1, fullName: 'مدير النظام' }),
    /انتهت صلاحية/
  );

  // Committing valid token removes it from staged_imports and exposes custom DB sector to admin
  commitValidatedImport(ttlDb, ttlReport.validationToken, { id: 1, fullName: 'مدير النظام' });
  const afterCommitRow = ttlDb
    .prepare(`SELECT validation_token FROM staged_imports WHERE validation_token = ?`)
    .get(ttlReport.validationToken);
  assert.equal(afterCommitRow, undefined, 'Committed staged import token must be removed from staged_imports');

  const dashWithCustomSector = getDashboardSummary(ttlDb, adminUser, {
    source: 'VF05N',
    startDate: '2026-11-01',
    endDate: '2026-11-30',
  });
  assert.ok(
    dashWithCustomSector.sectors.some((s) => s.sectorName === 'قطاع تجريبي مخصص' && s.target === 12000),
    'Admin dashboard must dynamically reflect custom sector rows stored in sectors/sector_period_targets'
  );

  // Zero empty period_key rows allowed in sector_period_targets
  const emptyPeriodRows = ttlDb
    .prepare(`SELECT COUNT(*) AS cnt FROM sector_period_targets WHERE trim(COALESCE(period_key, '')) = ''`)
    .get() as { cnt: number };
  assert.equal(emptyPeriodRows.cnt, 0, 'sector_period_targets must never contain empty period_key rows');

  // Multi-month batch must require explicit period_key instead of writing empty global target
  const activeTtlBatch = ttlDb.prepare(`SELECT id FROM import_batches WHERE status = 'active' LIMIT 1`).get() as { id: number };
  ttlDb.prepare(
    `INSERT INTO sales_records (batch_id, source_type, doc_number, billing_date, payer_code, sold_to_code, sales_value, net_sales_value, tax_value, composite_key, occurrence_index, content_hash)
     VALUES (?, 'VF05N', 'D-DEC', '2026-12-10', 'C1', 'B1', 500, 430, 70, 'CK-DEC', 1, 'H-DEC')`
  ).run(activeTtlBatch.id);
  assert.throws(
    () => resolveTargetPeriodKeyForWrite(ttlDb, activeTtlBatch.id, undefined),
    /YYYY-MM/,
    'Multi-month batch must require explicit period_key instead of writing empty global target'
  );
  assert.throws(
    () => resolveTargetPeriodKeyForWrite(ttlDb, activeTtlBatch.id, { startDate: '2026-11-01', endDate: '2026-12-31' }),
    /YYYY-MM/,
    'Multi-month date range must throw instead of silently writing empty global target'
  );
  assert.equal(
    resolveTargetPeriodKeyForWrite(ttlDb, activeTtlBatch.id, { periodKey: '2026-12' }),
    '2026-12',
    'Explicit single-month periodKey must pass cleanly'
  );
  ttlDb.close();

  // ------------------------------------------------------------------
  // 63. Step 2 Security Hardening, Idempotent Migration & No Silent Fallback
  // ------------------------------------------------------------------
  const migrationSql = fs.readFileSync(
    path.join(process.cwd(), 'supabase', 'migrations', 'step1_and_step2_security.sql'),
    'utf8'
  );
  assert.ok(SUPABASE_SCHEMA_SQL.includes('CREATE TABLE IF NOT EXISTS public.staged_imports'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('idx_staged_imports_expires'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('chk_sector_period_targets_period_key'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('REVOKE USAGE ON SCHEMA public FROM anon;'));
  assert.ok(SUPABASE_SCHEMA_SQL.includes('service_role_only'));
  assert.equal(SUPABASE_SCHEMA_SQL.includes('TO anon, authenticated'), false, 'No RLS policy or GRANT may expose tables to anon');
  assert.equal(SUPABASE_SCHEMA_SQL.includes('USING (id > 0);'), false, 'No table may use anon-open USING (id > 0) read policy');
  assert.equal(SUPABASE_SCHEMA_SQL.includes('GRANT ALL PRIVILEGES'), false);

  assert.ok(migrationSql.includes('CREATE TABLE IF NOT EXISTS public.staged_imports'));
  assert.ok(migrationSql.includes('idx_staged_imports_expires'));
  assert.ok(migrationSql.includes('sector_period_targets'));
  assert.ok(migrationSql.includes('service_role_only'));
  assert.ok(migrationSql.includes("NOTIFY pgrst, 'reload schema';"));
  assert.equal(migrationSql.includes('TO anon, authenticated'), false);

  const supabaseSyncSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'utils', 'supabase-sync.ts'), 'utf8');
  const supabaseSyncCodeOnly = supabaseSyncSrc.replace(/^\s*\/\/.*$/gm, '');
  assert.equal(supabaseSyncCodeOnly.includes("from('app_users')"), false, 'Browser supabase-sync must never query app_users directly');
  assert.equal(supabaseSyncCodeOnly.includes('password_hash'), false, 'Browser supabase-sync must never reference password_hash');

  const clientAuthSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'utils', 'client-auth.ts'), 'utf8');
  assert.equal(clientAuthSrc.includes('SELECT * FROM users'), false, 'Session resolver must not select password_hash via SELECT *');

  const apiSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'utils', 'api.ts'), 'utf8');
  const clientModeAssignments = (apiSrc.match(/detectedMode\s*=\s*'client'/g) || []).length;
  assert.equal(clientModeAssignments, 1, 'detectedMode may only become client inside explicit configuration branch');
  assert.ok(apiSrc.includes('SERVER_UNREACHABLE_ERROR'));
  assert.ok(apiSrc.includes('SERVER_NON_JSON_404_ERROR'));

  const serverSrc = fs.readFileSync(path.join(process.cwd(), 'server.ts'), 'utf8');
  assert.equal(serverSrc.includes('Admin@2026'), false, 'Hardcoded default password must not exist');
  assert.ok(serverSrc.includes('timingSafeEnvPasscodeEqual'));
  assert.ok(serverSrc.includes('function sendRouteError'));
  assert.ok(serverSrc.includes('const normalized = normalizeHandlerError(err, fallbackMsg, options);'));
  assert.ok(serverSrc.includes('res.status(normalized.status).json({ error: normalized.message });'));

  // ------------------------------------------------------------------
  // 64. Step 3 Supabase Auth, user_profiles Trigger, Sector RLS & LoginView
  // ------------------------------------------------------------------
  const authMigrationSql = fs.readFileSync(
    path.join(process.cwd(), 'supabase', 'migrations', 'step3_supabase_auth_rls.sql'),
    'utf8'
  );
  assert.ok(authMigrationSql.includes('76c8cb31-495f-44a8-b128-752e2cd9a3e2'));
  assert.ok(authMigrationSql.includes('CREATE TABLE IF NOT EXISTS public.user_profiles'));
  assert.ok(authMigrationSql.includes('handle_new_auth_user'));
  assert.ok(authMigrationSql.includes('CREATE OR REPLACE FUNCTION public.has_sector_access'));
  assert.ok(authMigrationSql.includes('CREATE OR REPLACE FUNCTION public.get_my_profile'));
  assert.ok(authMigrationSql.includes('CREATE OR REPLACE FUNCTION public.admin_list_user_profiles'));
  assert.ok(authMigrationSql.includes('CREATE OR REPLACE FUNCTION public.admin_update_user_profile'));
  assert.ok(authMigrationSql.includes("NOTIFY pgrst, 'reload schema';"));
  assert.ok(
    authMigrationSql.includes('has_sector_access(resolved_sector)') ||
      authMigrationSql.includes('current_user_allowed_sectors()) ? trim(resolved_sector)'),
    'sales_records RLS must strictly scope reads by resolved_sector'
  );
  assert.ok(authMigrationSql.includes('CREATE OR REPLACE FUNCTION public.list_available_sectors()'));
  assert.ok(authMigrationSql.includes(`'["ALL"]'::jsonb`));
  const authMigrationCodeOnly = authMigrationSql.replace(/^\s*--.*$/gm, '');
  assert.equal(authMigrationCodeOnly.includes('password_hash'), false, 'Auth migration must not reference password_hash in SQL');
  for (const hardcodedSector of ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش']) {
    assert.equal(
      authMigrationCodeOnly.includes(hardcodedSector),
      false,
      `step3_supabase_auth_rls.sql must not hardcode sector name: ${hardcodedSector}`
    );
  }

  assert.ok(supabaseSyncSrc.includes('persistSession: true'));
  assert.ok(supabaseSyncSrc.includes('autoRefreshToken: true'));
  assert.ok(supabaseSyncSrc.includes('supabaseSignInWithPassword'));
  assert.ok(supabaseSyncSrc.includes('supabaseGetCurrentSession'));
  assert.ok(supabaseSyncSrc.includes('supabaseSignOut'));
  assert.ok(supabaseSyncSrc.includes('supabaseFetchMyProfile'));
  assert.ok(supabaseSyncSrc.includes('supabaseListAvailableSectors'));
  assert.ok(supabaseSyncSrc.includes('canIncludeSector'));
  assert.ok(supabaseSyncSrc.includes('hasWildcardSectorAccess'));

  const loginViewSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'components', 'LoginView.tsx'), 'utf8');
  assert.equal(loginViewSrc.includes('تهيئة جداول Supabase مطلوبة'), false, 'LoginView must not show old schema setup banner');
  assert.ok(loginViewSrc.includes('البريد الإلكتروني'));

  const appSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'App.tsx'), 'utf8');
  assert.ok(appSrc.includes('supabaseGetCurrentSession'));
  assert.ok(appSrc.includes('supabaseSignOut'));
  assert.ok(appSrc.includes('isPendingSectorAssignment'));
  assert.equal(appSrc.includes('const ALL_SECTORS'), false, 'App.tsx must not hardcode ALL_SECTORS');
  assert.ok(appSrc.includes("'/api/sectors'"));

  const importAdminSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'components', 'ImportAdminView.tsx'), 'utf8');
  assert.equal(importAdminSrc.includes('const ALL_SECTORS'), false, 'ImportAdminView.tsx must not hardcode ALL_SECTORS');
  assert.ok(importAdminSrc.includes("allowedSectors: newRole === 'admin' ? ['ALL']"));
  assert.ok(importAdminSrc.includes("allowedSectors: editRole === 'admin' ? ['ALL']"));

  const clientApiSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'utils', 'client-api.ts'), 'utf8');
  assert.equal(clientApiSrc.includes('ORIGINAL_SECTORS'), false, 'client-api.ts must not use hardcoded ORIGINAL_SECTORS');
  assert.ok(clientApiSrc.includes("'/api/sectors'"));
  assert.equal(serverSrc.includes('ORIGINAL_SECTORS'), false, 'server.ts must not use hardcoded ORIGINAL_SECTORS');
  assert.ok(serverSrc.includes("'/api/sectors'"));

  // ------------------------------------------------------------------
  // 65. Initial Load Timeout, Non-Hanging Sync & Visible Error Recovery
  // ------------------------------------------------------------------
  assert.ok(supabaseSyncSrc.includes('function withTimeout'), 'supabase-sync must enforce hard client-side timeouts');
  assert.ok(supabaseSyncSrc.includes("sb.rpc('get_my_profile')"), 'supabase-sync must keep get_my_profile RPC with timeout');
  assert.ok(supabaseSyncSrc.includes('fetchOptionalSingleList'), 'supabase-sync must handle optional table errors without hanging');
  assert.ok(supabaseSyncSrc.includes('isMissingTableError(errObj)'), 'fetchOptionalPaged must gracefully handle missing/restricted tables');
  assert.ok(supabaseSyncSrc.includes('fetchSalesRecordsFast'), 'supabase-sync must fetch sales_records with adaptive keyset pagination');
  assert.ok(supabaseSyncSrc.includes('isStatementTimeoutError'), 'supabase-sync must adapt chunk size on Postgres 57014 statement timeout');
  assert.ok(supabaseSyncSrc.includes('fetchBatchScopedOrFallback'), 'supabase-sync must scope master tables to active batch first');
  assert.ok(supabaseSyncSrc.includes('getLastSupabaseSyncStage'), 'supabase-sync must expose live stage for timeout diagnostics');
  assert.ok(supabaseSyncSrc.includes('batchHydrated'), 'supabase-sync must signal when batch was hydrated for IndexedDB persistence');

  const clientDbSrc = fs.readFileSync(path.join(process.cwd(), 'src', 'utils', 'client-db.ts'), 'utf8');
  assert.ok(clientDbSrc.includes('req.onblocked'), 'client-db openIdb must handle blocked events');
  assert.ok(clientDbSrc.includes('initPromise = null;'), 'client-db must clear failed initPromise for recovery');

  assert.ok(apiSrc.includes('DEFAULT_REQUEST_TIMEOUT_MS'), 'api.ts must enforce request timeouts');
  assert.ok(apiSrc.includes('new AbortController()'), 'api.ts must abort stalled server fetch calls');

  assert.ok(clientApiSrc.includes('CLOUD_SYNC_TIMEOUT_MS'), 'client-api must bound cloudSyncInFlight duration');
  assert.ok(clientApiSrc.includes('controller.abort()'), 'client-api must abort timed-out background syncs');
  assert.ok(clientApiSrc.includes('res?.batchHydrated'), 'client-api must persist hydrated cloud batch to IndexedDB');
  assert.ok(clientApiSrc.includes("pathname !== '/api/sectors'"), '/api/sectors must not wait on full batch cloud sync');

  const step3SqlSrc = fs.readFileSync(path.join(process.cwd(), 'supabase', 'migrations', 'step3_supabase_auth_rls.sql'), 'utf8');
  assert.ok(step3SqlSrc.includes('(SELECT public.is_app_admin())'), 'step3 SQL must wrap is_app_admin() with InitPlan SELECT caching');
  assert.ok(step3SqlSrc.includes('current_user_allowed_sectors()'), 'step3 SQL must expose InitPlan-cached current_user_allowed_sectors()');
  assert.ok(step3SqlSrc.includes('idx_sales_records_batch_id_id'), 'step3 SQL must index sales_records(batch_id, id)');

  assert.ok(appSrc.includes('sectionError'), 'App.tsx must surface load errors instead of swallowing them');
  assert.ok(appSrc.includes('إعادة المحاولة'), 'App.tsx must offer a retry button on load error');
  assert.ok(appSrc.includes('watchdogTimer'), 'App.tsx must stop skeleton loading if a request ever stalls');

  // ------------------------------------------------------------------
  // 66. Step 3 Unified API Handlers (core/handlers/*) & Zero Node Leakage
  // ------------------------------------------------------------------
  const handlerFiles = [
    'index.ts',
    'types.ts',
    'analytics-handlers.ts',
    'sectors-handlers.ts',
    'import-handlers.ts',
    'auth-users-handlers.ts',
    'competitions-handlers.ts',
    'system-audit-handlers.ts',
  ];
  const forbiddenNodeRuntimeImport =
    /(?:from\s+['"](?:node:|fs['"]|path['"]|crypto['"]|express['"]|multer['"]|dotenv['"])|require\s*\(|^\s*import\s+(?!type\b)[^;]*['"]better-sqlite3['"])/m;
  for (const hf of handlerFiles) {
    const src = fs.readFileSync(path.join(process.cwd(), 'core', 'handlers', hf), 'utf8');
    assert.equal(
      forbiddenNodeRuntimeImport.test(src),
      false,
      `core/handlers/${hf} must NOT import Node-only runtime modules`
    );
  }
  assert.ok(
    clientApiSrc.includes("from '../../core/handlers/index.ts'"),
    'client-api.ts must delegate shared routes to core/handlers/index.ts'
  );
  assert.ok(
    serverSrc.includes("from './core/handlers/index.ts'"),
    'server.ts must delegate shared routes to core/handlers/index.ts'
  );

  // Direct RBAC & runtime smoke checks against shared handlers
  const hDb = createSeededTestDb();
  assert.throws(
    () => handleGetDashboard({ db: hDb, user: null }, { source: 'VF05N' }),
    (err: unknown) => err instanceof HandlerHttpError && err.status === 401
  );
  assert.throws(
    () =>
      handlePutRepTargetMode(
        { db: hDb, user: { ...adminUser, role: 'standard_user' } },
        { targetMode: 'manual' }
      ),
    (err: unknown) => err instanceof HandlerHttpError && err.status === 403
  );
  assert.throws(
    () =>
      handleCommitImport(
        { db: hDb, user: { ...adminUser, role: 'sector_manager' } },
        { validationToken: 'tok' }
      ),
    (err: unknown) => err instanceof HandlerHttpError && err.status === 403
  );
  const internalErr = Object.assign(new Error('SQLITE_ERROR: boom'), { name: 'SqliteError', code: 'SQLITE_ERROR' });
  const mappedInternal = normalizeHandlerError(internalErr, 'فشل داخلي');
  assert.equal(mappedInternal.status, 500, 'normalizeHandlerError must preserve HTTP 500 for internal runtime errors');
  assert.ok(Array.isArray(handleGetSectors({ db: hDb, user: adminUser }).sectors));
  assert.ok(handleGetDashboard({ db: hDb, user: adminUser }, { source: 'VF05N' }).kpis !== undefined);
  hDb.close();

  console.log('Sync BI Engine tests PASSED (66/66 assertion groups verified).');
}

async function runAsyncReliabilityTests() {
  // ------------------------------------------------------------------
  // 67. Error Normalization, Dynamic Sectors, Supabase Sync Abort/Paging,
  //     XLSX ESM Import & RLS Consistency
  // ------------------------------------------------------------------
  const origConsoleError = console.error;
  const origConsoleWarn = console.warn;
  console.error = () => undefined;
  console.warn = () => undefined;

  try {
    // 67a. normalizeHandlerError HTTP status separation & zero DB/stack leak
    const fallbackMsg = 'تعذر تنفيذ الطلب حالياً';
    assert.equal(normalizeHandlerError(new HandlerHttpError(401, 'غير مصرح'), fallbackMsg).status, 401);
    assert.equal(normalizeHandlerError(new HandlerHttpError(403, 'ممنوع'), fallbackMsg).status, 403);
    assert.equal(normalizeHandlerError(new HandlerHttpError(404, 'غير موجود'), fallbackMsg).status, 404);
    assert.equal(normalizeHandlerError(new HandlerHttpError(400, 'مدخل غير صالح'), fallbackMsg).status, 400);
    assert.equal(normalizeHandlerError(new HandlerHttpError(409, 'تعارض'), fallbackMsg).status, 409);

    assert.equal(
      normalizeHandlerError(new Error('المستخدم غير موجود'), fallbackMsg, { treatNotFoundAs404: true }).status,
      404
    );
    assert.equal(
      normalizeHandlerError(new Error('اسم المستخدم مسجل بالفعل'), fallbackMsg).status,
      409
    );
    assert.equal(
      normalizeHandlerError(new Error('صيغة التاريخ غير صالحة YYYY-MM'), fallbackMsg).status,
      400
    );

    const leakedErrors: unknown[] = [
      new Error('Unexpected internal crash at /srv/app/db.ts:91:14'),
      new Error('SELECT * FROM public.user_profiles WHERE auth_uid = 123'),
      new TypeError('Cannot read properties of undefined (reading "id")'),
      new ReferenceError('foo is not defined'),
      new RangeError('Maximum call stack size exceeded'),
      Object.assign(new Error('SQLITE_CONSTRAINT: UNIQUE constraint failed: users.username'), {
        name: 'SqliteError',
        code: 'SQLITE_CONSTRAINT',
      }),
      new HandlerHttpError(500, 'SQLITE_ERROR: SELECT secret FROM app_users'),
    ];
    for (const err of leakedErrors) {
      const normalized = normalizeHandlerError(err, fallbackMsg);
      assert.equal(normalized.status, 500, `Expected 500 for internal error: ${String(err)}`);
      assert.equal(normalized.message, fallbackMsg, 'Client message must not leak stack traces or DB internals');
      assert.equal(/SQLITE_|SELECT\s|at\s+\S+:\d+:\d+|TypeError|ReferenceError/i.test(normalized.message), false);
    }

    // 67b. Dynamic sectors: DB errors vs empty table & strict fail-closed validation
    const secDb = initDatabase(':memory:');
    assert.deepEqual(getDynamicActiveSectors(secDb), [], 'Empty DB with no sectors should return []');

    // Insert dynamic sectors without an active batch
    const archivedBatchId = Number(
      secDb
        .prepare(
          `INSERT INTO import_batches (batch_uuid, filename, imported_by_name, status, created_at) VALUES ('b-arch', 'old.xlsx', 'admin', 'archived', ?)`
        )
        .run(new Date().toISOString()).lastInsertRowid
    );
    secDb.prepare(`INSERT INTO sectors (batch_id, sector_code, sector_name) VALUES (?, 'S1', 'قطاع ديناميكي قديم')`).run(archivedBatchId);
    assert.deepEqual(getDynamicActiveSectors(secDb), ['قطاع ديناميكي قديم'], 'No active batch reads existing distinct sectors');

    // Add active batch with brand new dynamic sectors (zero hardcoded names)
    const activeBatchId = Number(
      secDb
        .prepare(
          `INSERT INTO import_batches (batch_uuid, filename, imported_by_name, status, created_at) VALUES ('b-act', 'new.xlsx', 'admin', 'active', ?)`
        )
        .run(new Date().toISOString()).lastInsertRowid
    );
    secDb.prepare(`INSERT INTO sectors (batch_id, sector_code, sector_name) VALUES (?, 'D1', 'قطاع الصيدليات')`).run(activeBatchId);
    secDb.prepare(`INSERT INTO sectors (batch_id, sector_code, sector_name) VALUES (?, 'D2', 'قطاع الفنادق')`).run(activeBatchId);
    secDb.prepare(`INSERT INTO sectors (batch_id, sector_code, sector_name) VALUES (?, 'D3', 'قطاع المطاعم')`).run(activeBatchId);
    assert.deepEqual(getDynamicActiveSectors(secDb), ['قطاع الصيدليات', 'قطاع الفنادق', 'قطاع المطاعم']);

    // sanitizeSectorsInput fail-closed cases
    assert.deepEqual(sanitizeSectorsInput(['قطاع وهمي'], []), [], 'Empty availableSectors must fail closed');
    assert.deepEqual(sanitizeSectorsInput(['ALL'], ['قطاع الصيدليات'], { allowAllMarker: false }), [], 'Non-admin ALL rejected');
    assert.deepEqual(sanitizeSectorsInput(['الكل'], ['قطاع الصيدليات'], { allowAllMarker: false }), [], 'Non-admin الكل rejected');
    assert.deepEqual(sanitizeSectorsInput(['ALL'], [], { allowAllMarker: true }), ['ALL'], 'Admin ALL allowed');
    assert.deepEqual(
      sanitizeSectorsInput(['قطاع الصيدليات', 'قطاع غير موجود'], ['قطاع الصيدليات', 'قطاع الفنادق'], { allowAllMarker: false }),
      ['قطاع الصيدليات']
    );

    const makeTestUser = (role: UserProfile['role'], allowedSectors: string[]): UserProfile => ({
      id: 99,
      username: 'tester',
      fullName: 'Tester',
      email: 't@example.com',
      role,
      allowedSectors,
      mustChangePassword: false,
      isActive: true,
      createdAt: new Date().toISOString(),
    });

    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('admin', ['ALL']) }).sectors,
      ['قطاع الصيدليات', 'قطاع الفنادق', 'قطاع المطاعم']
    );
    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('sector_manager', ['قطاع الفنادق']) }).sectors,
      ['قطاع الفنادق']
    );
    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('sector_manager', ['قطاع الفنادق', 'قطاع المطاعم']) }).sectors,
      ['قطاع الفنادق', 'قطاع المطاعم']
    );
    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('standard_user', ['قطاع الصيدليات']) }).sectors,
      ['قطاع الصيدليات']
    );
    assert.deepEqual(handleGetSectors({ db: secDb, user: makeTestUser('standard_user', []) }).sectors, []);
    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('standard_user', ['قطاع غير موجود']) }).sectors,
      []
    );
    assert.deepEqual(
      handleGetSectors({ db: secDb, user: makeTestUser('standard_user', ['قطاع الصيدليات']) }, { sourceSectors: [] }).sectors,
      [],
      'Empty authoritative sourceSectors must never fall back to userSet'
    );
    assert.throws(
      () =>
        handleGetSectors(
          { db: secDb, user: makeTestUser('admin', ['ALL']) },
          { sourceSectors: null as unknown as string[] }
        ),
      (err: unknown) => err instanceof HandlerHttpError && err.status === 500
    );

    // DB failure in getDynamicActiveSectors / handleGetSectors must throw 500 (never [])
    secDb.close();
    assert.throws(
      () => getDynamicActiveSectors(secDb),
      (err: unknown) => err instanceof HandlerHttpError && err.status === 500
    );
    assert.throws(
      () => handleGetSectors({ db: secDb, user: makeTestUser('admin', ['ALL']) }),
      (err: unknown) => err instanceof HandlerHttpError && err.status === 500
    );

    // 67c. Disjoint keyset ranges & merge deduplication (including id === 0)
    const rangesZero = buildDisjointKeysetRanges(0, 9, 3);
    assert.equal(rangesZero.length, 3);
    assert.equal(rangesZero[0].startExclusive, -1, 'id === 0 must be included by worker 0');
    assert.equal(rangesZero[rangesZero.length - 1].endInclusive, null, 'Last worker must be open-ended');
    for (let i = 1; i < rangesZero.length; i++) {
      assert.equal(
        rangesZero[i].startExclusive,
        rangesZero[i - 1].endInclusive,
        'Adjacent keyset worker ranges must be exact without gaps or overlap'
      );
    }
    const merged = mergeUniqueRowsById([
      [{ id: 3 }, { id: 1 }, { id: 2 }],
      [{ id: 2 }, { id: 0 }, { id: 4 }],
    ]);
    assert.deepEqual(
      merged.map((r) => r.id),
      [0, 1, 2, 3, 4]
    );

    // Helper: create a chainable mock PostgREST query builder respecting abortSignal
    const createMockQuery = (
      executor: (state: {
        table: string;
        filters: Record<string, unknown>;
        gtId: number | null;
        lteId: number | null;
        orderAsc: boolean;
        limitVal: number | null;
        signal: AbortSignal | null;
        maybeSingle: boolean;
      }) => Promise<{ data: unknown; error: unknown }> | { data: unknown; error: unknown }
    ) => {
      return {
        from(table: string) {
          const state = {
            table,
            filters: {} as Record<string, unknown>,
            gtId: null as number | null,
            lteId: null as number | null,
            orderAsc: true,
            limitVal: null as number | null,
            signal: null as AbortSignal | null,
            maybeSingle: false,
          };
          const builder: Record<string, unknown> = {
            select() { return builder; },
            eq(col: string, val: unknown) { state.filters[col] = val; return builder; },
            gt(col: string, val: number) { if (col === 'id') state.gtId = val; return builder; },
            lte(col: string, val: number) { if (col === 'id') state.lteId = val; return builder; },
            order(_col: string, opts?: { ascending?: boolean }) { state.orderAsc = opts?.ascending !== false; return builder; },
            limit(n: number) { state.limitVal = n; return builder; },
            maybeSingle() { state.maybeSingle = true; return builder; },
            abortSignal(sig: AbortSignal) { state.signal = sig; return builder; },
            then(onFulfilled: (v: unknown) => unknown, onRejected?: (e: unknown) => unknown) {
              return Promise.resolve(executor(state)).then(onFulfilled, onRejected);
            },
          };
          return builder;
        },
      } as unknown as Parameters<typeof __setSupabaseClientForTest>[0];
    };

    try {
      // 67d. executeWithTimeoutRetry: aborts previous attempt before retry & respects allowRetry: false
      const attemptSignals: AbortSignal[] = [];
      let concurrentCount = 0;
      let maxConcurrent = 0;
      let retryCalls = 0;
      const retryResult = await executeWithTimeoutRetry(
        async (sig) => {
          retryCalls++;
          attemptSignals.push(sig);
          concurrentCount++;
          maxConcurrent = Math.max(maxConcurrent, concurrentCount);
          try {
            if (retryCalls === 1) {
              await new Promise((resolve) => setTimeout(resolve, 120));
            }
            return { data: 'ok', error: null };
          } finally {
            concurrentCount--;
          }
        },
        { timeoutMs: 25, maxRetries: 1, label: 'test-timeout' }
      );
      assert.equal(retryResult, 'ok');
      assert.equal(retryCalls, 2);
      assert.equal(attemptSignals[0].aborted, true, 'Timed-out attempt signal must be aborted before retry');
      assert.equal(maxConcurrent, 1, 'Retry must never overlap the timed-out attempt');

      let nonIdemCalls = 0;
      await assert.rejects(() =>
        executeWithTimeoutRetry(
          async () => {
            nonIdemCalls++;
            await new Promise((resolve) => setTimeout(resolve, 80));
            return { data: null, error: null };
          },
          { timeoutMs: 20, maxRetries: 2, allowRetry: false, label: 'non-idempotent-insert' }
        )
      );
      assert.equal(nonIdemCalls, 1, 'Non-idempotent operation with allowRetry=false must never retry');

      // 67e. fetchAllPaged (< pageSize, > pageSize, deduplication)
      const allRows = [{ id: 1 }, { id: 2 }, { id: 2 }, { id: 3 }, { id: 4 }, { id: 5 }];
      __setSupabaseClientForTest(
        createMockQuery((st) => {
          let rows = allRows.slice();
          if (st.gtId !== null) rows = rows.filter((r) => r.id > st.gtId!);
          if (st.limitVal !== null) rows = rows.slice(0, st.limitVal);
          return { data: rows, error: null };
        })
      );
      const pagedSmall = await fetchAllPaged<{ id: number }>('items', undefined, { pageSize: 10 });
      assert.deepEqual(pagedSmall.map((r) => r.id), [1, 2, 3, 4, 5]);
      const pagedMulti = await fetchAllPaged<{ id: number }>('items', undefined, { pageSize: 2 });
      assert.deepEqual(pagedMulti.map((r) => r.id), [1, 2, 3, 4, 5]);

      // 67f. fetchBatchScopedOrFallback defaults to NO cross-batch mixing
      const mixedRows = [
        { id: 10, batch_id: 1 },
        { id: 20, batch_id: 2 },
      ];
      __setSupabaseClientForTest(
        createMockQuery((st) => {
          let rows = mixedRows.slice();
          if (typeof st.filters.batch_id === 'number') {
            rows = rows.filter((r) => r.batch_id === st.filters.batch_id);
          }
          if (st.gtId !== null) rows = rows.filter((r) => r.id > st.gtId!);
          if (st.limitVal !== null) rows = rows.slice(0, st.limitVal);
          return { data: rows, error: null };
        })
      );
      const strictScoped = await fetchBatchScopedOrFallback('branches', 99);
      assert.equal(strictScoped.length, 0, 'Default allowUnfilteredFallback=false must not mix other batches');
      const explicitFallback = await fetchBatchScopedOrFallback('branches', 99, { allowUnfilteredFallback: true });
      assert.equal(explicitFallback.length, 2, 'Explicit allowUnfilteredFallback=true may fetch master fallback');

      // 67g. fetchSalesRecordsFast: multi-worker parallel fetch + 57014 shrink + sibling abort on error
      const salesFixture = Array.from({ length: 12 }, (_, idx) => ({ id: idx }));
      let shrunkSizesSeen: number[] = [];
      let triggered57014 = false;
      __setSupabaseClientForTest(
        createMockQuery((st) => {
          let rows = salesFixture.slice();
          if (st.gtId !== null) rows = rows.filter((r) => r.id > st.gtId!);
          if (st.lteId !== null) rows = rows.filter((r) => r.id <= st.lteId!);
          rows.sort((a, b) => (st.orderAsc ? a.id - b.id : b.id - a.id));
          if (st.limitVal !== null) {
            shrunkSizesSeen.push(st.limitVal);
            if (!triggered57014 && st.gtId === -1 && st.lteId !== null && st.limitVal === 4) {
              triggered57014 = true;
              return { data: null, error: { code: '57014', message: 'canceling statement due to statement timeout' } };
            }
            rows = rows.slice(0, st.limitVal);
          }
          return { data: rows, error: null };
        })
      );
      const fastRows = await fetchSalesRecordsFast<{ id: number }>({
        parallelThreshold: 2,
        pageSizeSteps: [4, 2, 1],
        maxRetries: 2,
      });
      assert.deepEqual(fastRows.map((r) => r.id), salesFixture.map((r) => r.id));
      assert.ok(shrunkSizesSeen.includes(2), '57014 timeout must shrink keyset chunk size');

      // Sibling abort on single-worker failure
      const observedWorkerSignals: AbortSignal[] = [];
      __setSupabaseClientForTest(
        createMockQuery((st) => {
          if (st.limitVal === 1) {
            return { data: [st.orderAsc ? { id: 1 } : { id: 30 }], error: null };
          }
          if (st.signal) observedWorkerSignals.push(st.signal);
          if (st.gtId !== null && st.gtId > 0) {
            return { data: null, error: { code: 'PGRST001', message: 'boom worker' } };
          }
          return new Promise((resolve) => {
            st.signal?.addEventListener('abort', () => resolve({ data: null, error: { message: 'aborted' } }), { once: true });
          });
        })
      );
      await assert.rejects(() => fetchSalesRecordsFast({ parallelThreshold: 2, maxRetries: 0 }));
      assert.ok(
        observedWorkerSignals.some((s) => s.aborted),
        'Sibling worker signal must be aborted when another worker fails'
      );

      // 67h. syncSupabaseToLocalDb: failed optional fetch must NOT wipe local cached rows,
      //      and failed sales_records fetch must throw without wiping cached active batch
      const cacheDb = initDatabase(':memory:');
      cacheDb
        .prepare(
          `INSERT INTO item_category_targets (id, target_key, sector_name, job_title, employee_name, category_name, period_key, target_value, updated_at)
           VALUES (1, 'k1', 'قطاع الصيدليات', 'مندوب', 'أحمد', 'عصائر', '2025-01', 1000, ?)`
        )
        .run(new Date().toISOString());
      cacheDb
        .prepare(
          `INSERT INTO import_batches (id, batch_uuid, filename, imported_by_name, status, created_at) VALUES (5, 'uuid-5', 'f.xlsx', 'admin', 'active', ?)`
        )
        .run(new Date().toISOString());

      __setSupabaseClientForTest(
        createMockQuery((st) => {
          if (st.table === 'import_batches' && st.maybeSingle) {
            return {
              data: {
                id: 9,
                batch_uuid: 'uuid-9',
                filename: 'new.xlsx',
                imported_by_id: 1,
                imported_by_name: 'admin',
                status: 'active',
                vf05n_count: 1,
                vf05n_sales_total: 100,
                vf05n_net_sales_total: 90,
                vf05n_tax_total: 10,
                zsales_count: 0,
                zsales_sales_total: 0,
                zsales_net_sales_total: 0,
                zsales_tax_total: 0,
                unlinked_branch_count: 0,
                unlinked_sector_count: 0,
                has_category_targets_sheet: false,
                validation_report: {},
                created_at: new Date().toISOString(),
              },
              error: null,
            };
          }
          if (st.table === 'item_category_targets') {
            return { data: null, error: { code: '500', message: 'optional table down' } };
          }
          if (st.table === 'sales_records') {
            return { data: null, error: { code: '500', message: 'sales down' } };
          }
          return { data: [], error: null };
        })
      );
      await assert.rejects(() =>
        syncSupabaseToLocalDb(cacheDb, {
          forceBatch: true,
          isAdmin: true,
          authorizedSectors: ['ALL'],
        })
      );
      assert.equal(
        (cacheDb.prepare(`SELECT COUNT(*) AS c FROM item_category_targets`).get() as { c: number }).c,
        1,
        'Failed sync must preserve existing item_category_targets cache'
      );
      assert.equal(
        (cacheDb.prepare(`SELECT batch_uuid FROM import_batches WHERE status = 'active'`).get() as { batch_uuid: string }).batch_uuid,
        'uuid-5',
        'Failed sales_records sync must never wipe or overwrite cached active batch'
      );
      cacheDb.close();
    } finally {
      __setSupabaseClientForTest(null);
    }

    // 67i. XLSX ESM import check (eliminates IMPORT_IS_UNDEFINED warning)
    const sheetUtilsSrc = fs.readFileSync(path.join(process.cwd(), 'server', 'excel', 'sheet-utils.ts'), 'utf8');
    assert.equal(sheetUtilsSrc.includes('XLSXModule'), false, 'sheet-utils.ts must not probe XLSXModule.default');
    assert.ok(sheetUtilsSrc.includes("import * as XLSX from 'xlsx';"), 'sheet-utils.ts must use clean namespace import');
    assert.equal(typeof XLSX.utils.book_new, 'function');

    // 67j. RLS consistency across schema.sql, step1_and_step2, step3, and step4
    const step4Sql = fs.readFileSync(
      path.join(process.cwd(), 'supabase', 'migrations', 'step4_sync_rls_consistency.sql'),
      'utf8'
    );
    const step12Sql = fs.readFileSync(
      path.join(process.cwd(), 'supabase', 'migrations', 'step1_and_step2_security.sql'),
      'utf8'
    );
    for (const [label, sql] of [
      ['schema.sql', SUPABASE_SCHEMA_SQL],
      ['step4_sync_rls_consistency.sql', step4Sql],
    ] as const) {
      assert.equal(
        sql.includes('USING (auth.uid() IS NOT NULL AND id > 0)'),
        false,
        `${label} must not contain broad auth.uid()-only policies`
      );
      for (const token of [
        'public.is_app_admin()',
        'public.is_active_app_user()',
        'public.is_target_editor()',
        'public.has_sector_access(',
        'public.current_user_allowed_sectors()',
        'idx_sales_records_batch_id_id',
        'service_role_only',
      ]) {
        assert.ok(sql.includes(token), `${label} must include ${token}`);
      }
      for (const hardcoded of ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش']) {
        assert.equal(sql.includes(hardcoded), false, `${label} must not hardcode sector name: ${hardcoded}`);
      }
    }
    assert.ok(SUPABASE_SCHEMA_SQL.includes('CREATE TABLE IF NOT EXISTS public.user_profiles'));
    assert.ok(SUPABASE_SCHEMA_SQL.includes('CREATE OR REPLACE FUNCTION public.list_available_sectors()'));
    assert.ok(
      step12Sql.includes("IF to_regclass('public.user_profiles') IS NOT NULL THEN"),
      'step1_and_step2_security.sql must not downgrade step3/step4 policies when re-run'
    );

    // ------------------------------------------------------------------
    // 68. Shared Handlers (auth/users, competitions, system/audit) RBAC & HTTP Status Tests
    // ------------------------------------------------------------------
    const uDb = initDatabase(':memory:');
    try {
      const nowIso = new Date().toISOString();
      const dynamicSectorA = 'قطاع اختبار ألف';
      const dynamicSectorB = 'قطاع اختبار باء';
      uDb.prepare(
        `INSERT INTO import_batches (batch_uuid, filename, imported_by_name, status, created_at)
         VALUES ('uuid-g68', 'test.xlsx', 'admin', 'active', ?)`
      ).run(nowIso);
      const g68BatchId = Number(
        (uDb.prepare(`SELECT id FROM import_batches ORDER BY id DESC LIMIT 1`).get() as { id: number }).id
      );
      uDb.prepare(`INSERT INTO sectors (batch_id, sector_code, sector_name) VALUES (?, 'SA', ?), (?, 'SB', ?)`).run(
        g68BatchId,
        dynamicSectorA,
        g68BatchId,
        dynamicSectorB
      );

      const signMockToken = (profile: UserProfile) => `tok-${profile.id}-${profile.role}`;
      const expectHttpError = (fn: () => unknown, status: number, label: string) => {
        assert.throws(
          fn,
          (err: unknown) => err instanceof HandlerHttpError && err.status === status,
          label
        );
      };
      const expectHttpErrorAsync = async (fn: () => Promise<unknown>, status: number, label: string) => {
        await assert.rejects(
          fn,
          (err: unknown) => err instanceof HandlerHttpError && err.status === status,
          label
        );
      };

      // 68a. Auth lifecycle (status, setup, login, me, change password)
      const statusBefore = handleGetAuthStatus({ db: uDb, user: null }, { hasEnvPasscode: false, clientMode: false, supabaseConfigured: false, authProvider: 'local' });
      assert.equal(statusBefore.needsSetup, true, 'fresh DB must need setup');
      assert.equal(statusBefore.supabaseConfigured, false);
      const statusSupa = handleGetAuthStatus({ db: uDb, user: null }, { supabaseConfigured: true });
      assert.equal(statusSupa.needsSetup, false, 'supabase mode must skip local setup');
      assert.equal(statusSupa.authProvider, 'supabase');

      await expectHttpErrorAsync(
        () => handleSetupAdmin({ db: uDb, user: null }, { username: 'ab', fullName: 'Admin', password: 'Password123!' }, { hashPassword, signToken: signMockToken }),
        400,
        'setupAdmin must reject username < 3 chars with 400'
      );
      await expectHttpErrorAsync(
        () => handleSetupAdmin({ db: uDb, user: null }, { username: 'rootadmin', fullName: '', password: 'Password123!' }, { hashPassword, signToken: signMockToken }),
        400,
        'setupAdmin must reject missing fullName with 400'
      );
      await expectHttpErrorAsync(
        () => handleSetupAdmin({ db: uDb, user: null }, { username: 'rootadmin', fullName: 'Admin', password: 'short' }, { hashPassword, signToken: signMockToken }),
        400,
        'setupAdmin must reject short password with 400'
      );
      await expectHttpErrorAsync(
        () => handleSetupAdmin({ db: uDb, user: null }, { username: 'rootadmin', fullName: 'Admin', password: 'Password123!' }, { hashPassword, signToken: signMockToken, blockedReason: 'disabled in cloud' }),
        403,
        'setupAdmin must honor blockedReason with 403'
      );

      const setupRes = await handleSetupAdmin(
        { db: uDb, user: null },
        { username: 'RootAdmin', fullName: 'المدير العام', email: 'admin@example.com', password: 'Password123!' },
        { hashPassword, signToken: signMockToken }
      );
      assert.equal(setupRes.user.role, 'admin');
      assert.equal(setupRes.user.username, 'rootadmin');
      assert.equal('password_hash' in setupRes.user, false, 'user response must never expose password_hash');
      const g68Admin = setupRes.user;

      const statusAfter = handleGetAuthStatus({ db: uDb, user: null });
      assert.equal(statusAfter.needsSetup, false, 'needsSetup must flip to false after admin creation');

      await expectHttpErrorAsync(
        () => handleSetupAdmin({ db: uDb, user: null }, { username: 'admin2', fullName: 'Second', password: 'Password123!' }, { hashPassword, signToken: signMockToken }),
        403,
        'second setupAdmin must return 403'
      );

      await expectHttpErrorAsync(
        () => handleLogin({ db: uDb, user: null }, { username: '', password: '' }, { verifyPassword, signToken: signMockToken }),
        400,
        'login with missing credentials must return 400'
      );
      await expectHttpErrorAsync(
        () => handleLogin({ db: uDb, user: null }, { username: 'rootadmin', password: 'WrongPassword!' }, { verifyPassword, signToken: signMockToken }),
        401,
        'login with wrong password must return 401'
      );
      const loginOk = await handleLogin(
        { db: uDb, user: null },
        { username: 'rootadmin', password: 'Password123!' },
        { verifyPassword, signToken: signMockToken }
      );
      assert.equal(loginOk.token, signMockToken(g68Admin));

      expectHttpError(() => handleGetAuthMe({ db: uDb, user: null }), 401, 'auth/me without user must return 401');
      assert.equal(handleGetAuthMe({ db: uDb, user: g68Admin }).user.id, g68Admin.id);

      await expectHttpErrorAsync(
        () => handleChangeOwnPassword({ db: uDb, user: null }, { currentPassword: 'Password123!', newPassword: 'NewPassword123!' }, { hashPassword, verifyPassword }),
        401,
        'changeOwnPassword without user must return 401'
      );
      await expectHttpErrorAsync(
        () => handleChangeOwnPassword({ db: uDb, user: g68Admin }, { currentPassword: 'Password123!', newPassword: 'short' }, { hashPassword, verifyPassword }),
        400,
        'changeOwnPassword with short new password must return 400'
      );
      await expectHttpErrorAsync(
        () => handleChangeOwnPassword({ db: uDb, user: g68Admin }, { currentPassword: 'wrong', newPassword: 'NewPassword123!' }, { hashPassword, verifyPassword }),
        400,
        'changeOwnPassword with wrong current password must return 400'
      );

      // 68b. Users RBAC, dynamic sector validation, anti-self-elevation, 404/409
      const managerProfile: UserProfile = {
        id: 901,
        username: 'mgr',
        fullName: 'مدير قطاع',
        email: null,
        role: 'sector_manager',
        allowedSectors: [dynamicSectorA],
        mustChangePassword: false,
        isActive: true,
        createdAt: nowIso,
      };
      const viewerProfile: UserProfile = {
        ...managerProfile,
        id: 902,
        username: 'viewer',
        fullName: 'مستخدم عادي',
        role: 'standard_user',
      };

      expectHttpError(() => handleListUsers({ db: uDb, user: null }), 401, 'listUsers unauth -> 401');
      expectHttpError(() => handleListUsers({ db: uDb, user: managerProfile }), 403, 'listUsers sector_manager -> 403');
      expectHttpError(() => handleListUsers({ db: uDb, user: viewerProfile }), 403, 'listUsers standard_user -> 403');

      const listedInit = handleListUsers({ db: uDb, user: g68Admin });
      assert.deepEqual(listedInit.availableSectors, [dynamicSectorA, dynamicSectorB]);
      assert.equal(listedInit.users.length, 1);

      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: managerProfile }, { username: 'newu', fullName: 'X', role: 'standard_user', allowedSectors: [dynamicSectorA], password: 'Password123!' }, { hashPassword }),
        403,
        'createUser non-admin -> 403'
      );
      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: g68Admin }, { username: 'badrole', fullName: 'X', role: 'superadmin', allowedSectors: [dynamicSectorA], password: 'Password123!' }, { hashPassword }),
        400,
        'createUser invalid role -> 400'
      );
      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: g68Admin }, { username: 'noall', fullName: 'X', role: 'sector_manager', allowedSectors: ['ALL'], password: 'Password123!' }, { hashPassword }),
        400,
        'createUser non-admin with ALL marker -> 400'
      );
      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: g68Admin }, { username: 'ghostsec', fullName: 'X', role: 'standard_user', allowedSectors: ['قطاع غير موجود'], password: 'Password123!' }, { hashPassword }),
        400,
        'createUser unknown sector -> 400'
      );
      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: g68Admin }, { username: 'rootadmin', fullName: 'Dup', role: 'standard_user', allowedSectors: [dynamicSectorA], password: 'Password123!' }, { hashPassword }),
        409,
        'createUser duplicate username -> 409'
      );
      await expectHttpErrorAsync(
        () => handleCreateUser({ db: uDb, user: g68Admin }, { username: 'cloudblocked', fullName: 'Cloud', role: 'standard_user', allowedSectors: [dynamicSectorA], password: 'Password123!' }, { hashPassword, disabledReason: 'cloud only' }),
        403,
        'createUser disabledReason -> 403'
      );

      const createdUserRes = await handleCreateUser(
        { db: uDb, user: g68Admin },
        { username: 'emp1', fullName: 'موظف أول', role: 'sector_manager', allowedSectors: [dynamicSectorA], password: 'TempPassword1!' },
        { hashPassword }
      );
      assert.equal(createdUserRes.user.role, 'sector_manager');
      assert.equal(createdUserRes.user.mustChangePassword, true);
      assert.deepEqual(createdUserRes.user.allowedSectors, [dynamicSectorA]);
      assert.equal('password_hash' in createdUserRes.user, false);

      // Login inactive check & must_change_password cannot reuse temp password
      await expectHttpErrorAsync(
        () => handleChangeOwnPassword({ db: uDb, user: createdUserRes.user }, { currentPassword: 'TempPassword1!', newPassword: 'TempPassword1!' }, { hashPassword, verifyPassword }),
        400,
        'changeOwnPassword must reject reusing temp password'
      );
      const changedOk = await handleChangeOwnPassword(
        { db: uDb, user: createdUserRes.user },
        { currentPassword: 'TempPassword1!', newPassword: 'FinalPassword9!' },
        { hashPassword, verifyPassword }
      );
      assert.equal(changedOk.user.mustChangePassword, false);

      // Reset password
      await expectHttpErrorAsync(
        () => handleResetUserPassword({ db: uDb, user: viewerProfile }, { targetId: createdUserRes.user.id, temporaryPassword: 'ResetPassword1!' }, { hashPassword }),
        403,
        'resetPassword non-admin -> 403'
      );
      await expectHttpErrorAsync(
        () => handleResetUserPassword({ db: uDb, user: g68Admin }, { targetId: 0, temporaryPassword: 'ResetPassword1!' }, { hashPassword }),
        400,
        'resetPassword bad id -> 400'
      );
      await expectHttpErrorAsync(
        () => handleResetUserPassword({ db: uDb, user: g68Admin }, { targetId: 99999, temporaryPassword: 'ResetPassword1!' }, { hashPassword }),
        404,
        'resetPassword missing user -> 404'
      );
      const resetOk = await handleResetUserPassword(
        { db: uDb, user: g68Admin },
        { targetId: createdUserRes.user.id, temporaryPassword: 'ResetPassword1!' },
        { hashPassword }
      );
      assert.equal(resetOk.user.mustChangePassword, true);

      // Update user & anti-self-demotion/deactivation
      await expectHttpErrorAsync(
        () => handleUpdateUser({ db: uDb, user: g68Admin }, { targetId: g68Admin.id, role: 'standard_user' }, { hashPassword }),
        400,
        'admin cannot self-demote'
      );
      await expectHttpErrorAsync(
        () => handleUpdateUser({ db: uDb, user: g68Admin }, { targetId: g68Admin.id, isActive: false }, { hashPassword }),
        400,
        'admin cannot self-deactivate'
      );
      await expectHttpErrorAsync(
        () => handleUpdateUser({ db: uDb, user: g68Admin }, { targetId: 99999, fullName: 'Ghost' }, { hashPassword }),
        404,
        'updateUser missing user -> 404'
      );
      const updatedUserRes = await handleUpdateUser(
        { db: uDb, user: g68Admin },
        { targetId: createdUserRes.user.id, allowedSectors: [dynamicSectorB], isActive: false },
        { hashPassword }
      );
      assert.equal(updatedUserRes.user.isActive, false);
      assert.deepEqual(updatedUserRes.user.allowedSectors, [dynamicSectorB]);
      await expectHttpErrorAsync(
        () => handleLogin({ db: uDb, user: null }, { username: 'emp1', password: 'ResetPassword1!' }, { verifyPassword, signToken: signMockToken }),
        401,
        'inactive user cannot login -> 401'
      );

      // Supabase profile update handler (allows explicit [] revoke, rejects invalid non-empty sectors, blocks self-demote)
      const supaTarget: UserProfile = {
        ...managerProfile,
        id: 50,
        authUid: 'uid-50',
      };
      const supaAdmin: UserProfile = {
        ...g68Admin,
        id: 1,
        authUid: 'uid-1',
      };
      await expectHttpErrorAsync(
        () =>
          handleUpdateSupabaseUser(
            { db: uDb, user: managerProfile },
            { targetId: 50, role: 'standard_user' },
            {
              listProfiles: async () => [supaAdmin, supaTarget],
              listAvailableSectors: async () => [dynamicSectorA],
              updateProfile: async (_uid, patch) => ({ ...supaTarget, ...patch }),
            }
          ),
        403,
        'updateSupabaseUser non-admin -> 403'
      );
      await expectHttpErrorAsync(
        () =>
          handleUpdateSupabaseUser(
            { db: uDb, user: supaAdmin },
            { targetId: 1, role: 'standard_user' },
            {
              listProfiles: async () => [supaAdmin, supaTarget],
              listAvailableSectors: async () => [dynamicSectorA],
              updateProfile: async (_uid, patch) => ({ ...supaAdmin, ...patch }),
            }
          ),
        400,
        'updateSupabaseUser self-demote -> 400'
      );
      await expectHttpErrorAsync(
        () =>
          handleUpdateSupabaseUser(
            { db: uDb, user: supaAdmin },
            { targetId: 50, allowedSectors: ['قطاع غير مسجل'] },
            {
              listProfiles: async () => [supaAdmin, supaTarget],
              listAvailableSectors: async () => [dynamicSectorA],
              updateProfile: async (_uid, patch) => ({ ...supaTarget, ...patch }),
            }
          ),
        400,
        'updateSupabaseUser invalid non-empty sector -> 400'
      );
      await expectHttpErrorAsync(
        () =>
          handleUpdateSupabaseUser(
            { db: uDb, user: supaAdmin },
            { targetId: 999, allowedSectors: [dynamicSectorA] },
            {
              listProfiles: async () => [supaAdmin, supaTarget],
              listAvailableSectors: async () => [dynamicSectorA],
              updateProfile: async (_uid, patch) => ({ ...supaTarget, ...patch }),
            }
          ),
        404,
        'updateSupabaseUser missing profile -> 404'
      );
      const revokedRes = await handleUpdateSupabaseUser(
        { db: uDb, user: supaAdmin },
        { targetId: 50, allowedSectors: [] },
        {
          listProfiles: async () => [supaAdmin, supaTarget],
          listAvailableSectors: async () => [dynamicSectorA],
          updateProfile: async (_uid, patch) => ({ ...supaTarget, ...patch }),
        }
      );
      assert.deepEqual(revokedRes.user.allowedSectors, [], 'explicit empty allowedSectors must revoke access');

      // Delete user
      expectHttpError(() => handleDeleteUser({ db: uDb, user: g68Admin }, { targetId: g68Admin.id }), 400, 'admin cannot delete self');
      expectHttpError(() => handleDeleteUser({ db: uDb, user: managerProfile }, { targetId: createdUserRes.user.id }), 403, 'deleteUser non-admin -> 403');
      expectHttpError(() => handleDeleteUser({ db: uDb, user: g68Admin }, { targetId: 99999 }), 404, 'deleteUser missing -> 404');
      expectHttpError(() => handleDeleteUser({ db: uDb, user: g68Admin }, { targetId: createdUserRes.user.id }, { disabledReason: 'cloud only' }), 403, 'deleteUser disabledReason -> 403');
      assert.equal(handleDeleteUser({ db: uDb, user: g68Admin }, { targetId: createdUserRes.user.id }).success, true);

      // 68c. Competitions handlers RBAC & 400/404
      expectHttpError(() => handleListCompetitions({ db: uDb, user: null }), 401, 'listCompetitions unauth -> 401');
      assert.ok(Array.isArray(handleListCompetitions({ db: uDb, user: viewerProfile }).competitions));
      expectHttpError(() => handleGetCompetitionAnalytics({ db: uDb, user: null }, {}), 401, 'compAnalytics unauth -> 401');
      assert.ok(handleGetCompetitionAnalytics({ db: uDb, user: viewerProfile }, {}) !== undefined);

      expectHttpError(() => handleCreateCompetition({ db: uDb, user: managerProfile }, { name: 'مسابقة' }), 403, 'createCompetition non-admin -> 403');
      expectHttpError(() => handleCreateCompetition({ db: uDb, user: g68Admin }, { name: '   ' }), 400, 'createCompetition blank name -> 400');
      const createdComp = handleCreateCompetition({ db: uDb, user: g68Admin }, { name: 'مسابقة الربع الأول' }).competition;
      assert.ok(createdComp.id > 0);

      expectHttpError(() => handleUpdateCompetition({ db: uDb, user: viewerProfile }, { competitionId: createdComp.id, name: 'x' }), 403, 'updateCompetition non-admin -> 403');
      expectHttpError(() => handleUpdateCompetition({ db: uDb, user: g68Admin }, { competitionId: 0, name: 'x' }), 400, 'updateCompetition bad id -> 400');
      expectHttpError(() => handleUpdateCompetition({ db: uDb, user: g68Admin }, { competitionId: 99999, name: 'x' }), 404, 'updateCompetition missing -> 404');
      assert.equal(handleUpdateCompetition({ db: uDb, user: g68Admin }, { competitionId: createdComp.id, name: 'مسابقة محدثة' }).competition.name, 'مسابقة محدثة');

      expectHttpError(() => handlePutCompetitionTargets({ db: uDb, user: null }, { competitionId: createdComp.id, targets: [] }), 401, 'putCompTargets unauth -> 401');
      expectHttpError(() => handlePutCompetitionTargets({ db: uDb, user: viewerProfile }, { competitionId: createdComp.id, targets: [] }), 403, 'putCompTargets standard_user -> 403');
      expectHttpError(() => handlePutCompetitionTargets({ db: uDb, user: managerProfile }, { competitionId: 0, targets: [] }), 400, 'putCompTargets bad id -> 400');
      expectHttpError(() => handlePutCompetitionTargets({ db: uDb, user: managerProfile }, { competitionId: createdComp.id, targets: 'invalid' as unknown as [] }), 400, 'putCompTargets non-array targets -> 400');
      expectHttpError(() => handlePutCompetitionTargets({ db: uDb, user: g68Admin }, { competitionId: 99999, targets: [] }), 404, 'putCompTargets missing comp -> 404');
      assert.equal(handlePutCompetitionTargets({ db: uDb, user: managerProfile }, { competitionId: createdComp.id, targets: [] }).success, true);

      expectHttpError(() => handleDeleteCompetition({ db: uDb, user: managerProfile }, { competitionId: createdComp.id }), 403, 'deleteCompetition non-admin -> 403');
      expectHttpError(() => handleDeleteCompetition({ db: uDb, user: g68Admin }, { competitionId: -5 }), 400, 'deleteCompetition bad id -> 400');
      expectHttpError(() => handleDeleteCompetition({ db: uDb, user: g68Admin }, { competitionId: 99999 }), 404, 'deleteCompetition missing -> 404');
      assert.equal(handleDeleteCompetition({ db: uDb, user: g68Admin }, { competitionId: createdComp.id }).success, true);

      // 68d. System & Audit handlers RBAC, safe 500/502 scrubbing
      assert.deepEqual(handleHealthCheck({ mode: 'client' }), { status: 'ok', mode: 'client' });

      await expectHttpErrorAsync(
        () => handleGetSupabaseStatus({ db: uDb, user: null }, { configured: false }),
        401,
        'supabaseStatus unauth -> 401'
      );
      await expectHttpErrorAsync(
        () => handleGetSupabaseStatus({ db: uDb, user: managerProfile }, { configured: false }),
        403,
        'supabaseStatus non-admin -> 403'
      );
      await assert.rejects(
        () =>
          handleGetSupabaseStatus(
            { db: uDb, user: g68Admin },
            {
              configured: true,
              checkFn: async () => {
                throw new Error('SELECT secret FROM pg_shadow\n    at internal.ts:42');
              },
            }
          ),
        (err: unknown) =>
          err instanceof HandlerHttpError &&
          err.status === 500 &&
          !err.message.includes('pg_shadow') &&
          !err.message.includes('internal.ts'),
        'supabaseStatus must scrub internal DB/stack details on 500'
      );

      expectHttpError(() => handleRecordRuntimeError({ db: uDb, user: null }, { message: 'boom' }), 401, 'recordRuntimeError unauth -> 401');
      expectHttpError(() => handleRecordRuntimeError({ db: uDb, user: viewerProfile }, { message: '   ' }), 400, 'recordRuntimeError empty msg -> 400');
      const recRes = handleRecordRuntimeError({ db: uDb, user: viewerProfile }, { kind: 'error', tabName: 'dashboard', message: 'Runtime boom test' });
      assert.equal(recRes.recorded, true);
      assert.ok(recRes.id > 0);

      expectHttpError(() => handleRunSmartAudit({ db: uDb, user: managerProfile }), 403, 'runSmartAudit non-admin -> 403');
      expectHttpError(() => handleRunSmartAudit({ db: uDb, user: viewerProfile }), 403, 'runSmartAudit viewer -> 403');
      const auditRes = handleRunSmartAudit({ db: uDb, user: g68Admin }, { aiConfigured: false });
      assert.ok(auditRes.report !== undefined);

      await expectHttpErrorAsync(() => handleAiAnalyzeAudit({ db: uDb, user: managerProfile }), 403, 'aiAnalyzeAudit non-admin -> 403');
      const aiFallback = (await handleAiAnalyzeAudit({ db: uDb, user: g68Admin }, { aiConfigured: false })) as { usedAi: boolean };
      assert.equal(aiFallback.usedAi, false);
      await assert.rejects(
        () =>
          handleAiAnalyzeAudit(
            { db: uDb, user: g68Admin },
            {
              runAiFn: async () => {
                throw new Error('SQLITE_ERROR: secret stack\n    at model.ts:9');
              },
            }
          ),
        (err: unknown) =>
          err instanceof HandlerHttpError &&
          err.status === 502 &&
          !err.message.includes('SQLITE_ERROR') &&
          !err.message.includes('model.ts'),
        'aiAnalyzeAudit failure must return 502 with scrubbed message'
      );

      expectHttpError(() => handleAuditAutofix({ db: uDb, user: managerProfile }, { actionType: 'FIX_RESOLVE_RUNTIME_ERRORS' }), 403, 'auditAutofix non-admin -> 403');
      expectHttpError(() => handleAuditAutofix({ db: uDb, user: g68Admin }, { actionType: 'DROP_ALL_TABLES' }), 400, 'auditAutofix invalid action -> 400');

      expectHttpError(() => handleAuditRollback({ db: uDb, user: managerProfile }, { backupId: 1 }), 403, 'auditRollback non-admin -> 403');
      expectHttpError(() => handleAuditRollback({ db: uDb, user: g68Admin }, { backupId: 0 }), 400, 'auditRollback bad id -> 400');
      expectHttpError(() => handleAuditRollback({ db: uDb, user: g68Admin }, { backupId: 99999 }), 404, 'auditRollback missing id -> 404');

      await expectHttpErrorAsync(
        () =>
          handleExportProjectZip(
            { db: uDb, user: null },
            { buildExport: async () => ({ bytes: new Uint8Array([1]), filename: 'x.zip', contentType: 'application/zip' }) }
          ),
        401,
        'exportProjectZip unauth -> 401'
      );
      await expectHttpErrorAsync(
        () =>
          handleExportProjectZip(
            { db: uDb, user: managerProfile },
            { buildExport: async () => ({ bytes: new Uint8Array([1]), filename: 'x.zip', contentType: 'application/zip' }) }
          ),
        403,
        'exportProjectZip non-admin -> 403'
      );
      const exportOk = await handleExportProjectZip(
        { db: uDb, user: g68Admin },
        { buildExport: async () => ({ bytes: new Uint8Array([1, 2, 3]), filename: 'backup.zip', contentType: 'application/zip' }) }
      );
      assert.equal(exportOk.filename, 'backup.zip');

      // Closed DB -> safe 500
      uDb.close();
      expectHttpError(() => handleListUsers({ db: uDb, user: g68Admin }), 500, 'closed DB in listUsers -> 500');
    } finally {
      try {
        uDb.close();
      } catch {
        // already closed
      }
    }
  } finally {
    console.error = origConsoleError;
    console.warn = origConsoleWarn;
  }

  // =========================================================================
  // 69. Unified Arabic Name Normalization (`normalizeArabicName`) &
  //     Supervisor Attribution Rules Across All 4 Sectors / 6 Named Supervisors
  //     (Direct Supply branch-assigned both groups, Army/Top Retail full sector
  //      both groups, Central Supply industrial/commercial, unlinked/empty branch
  //      Fail-Closed, commissions parity, RLS isolation, normalized sort parity)
  // =========================================================================
  {
    // 69A. normalizeArabicName unit tests
    assert.equal(normalizeArabicName('  أَحْمَدُ   سَيِّد  '), 'احمد سيد');
    assert.equal(normalizeArabicName('إبراهيم\u200Bآدم'), 'ابراهيم ادم');
    assert.equal(normalizeArabicName('محمد مجدى'), normalizeArabicName('محمد مجدي'));
    assert.equal(normalizeArabicName('محمد\u00A0عبدالمحسن'), normalizeArabicName('  محمد   عبدالمحسن '));
    assert.equal(normalizeArabicName('إدارة القاهرة الكبرى'), normalizeArabicName('اداره القاهره الكبري'));
    assert.equal(normalizeArabicName('کمال رضا'), normalizeArabicName('كمال رضا'));
    assert.equal(normalizeArabicName('مـحمد  سعيـد'), 'محمد سعيد');
    assert.equal(normalizeArabicName(null), '');
    assert.equal(normalizeArabicName(undefined), '');
    assert.equal(normalizeArabicName('   '), '');

    // 69B. Rule resolution scoping (never misfires in unrelated sectors)
    assert.equal(resolveSupervisorAttributionRule('التوريد المباشر', 'محمد مجدى').mode, 'branch_assigned_both_groups');
    assert.equal(resolveSupervisorAttributionRule('التوريد المباشر', '  محمد   عبدالمحسن ').mode, 'branch_assigned_both_groups');
    assert.equal(resolveSupervisorAttributionRule('الجيش', 'كامل حسن').mode, 'full_sector_both_groups');
    assert.equal(resolveSupervisorAttributionRule('التوب ريتيل', 'احمد زينهم').mode, 'full_sector_both_groups');
    assert.equal(resolveSupervisorAttributionRule('التوريد المركزي', 'كمال رضا').mode, 'sector_class_filter');
    assert.equal(resolveSupervisorAttributionRule('التوريد المركزي', 'كمال رضا').itemClass, 'industrial');
    assert.equal(resolveSupervisorAttributionRule('التوريد المركزي', 'احمد سيد').mode, 'sector_class_filter');
    assert.equal(resolveSupervisorAttributionRule('التوريد المركزي', 'احمد سيد').itemClass, 'commercial');
    // Unrelated sector -> default
    assert.equal(resolveSupervisorAttributionRule('التوب ريتيل', 'محمد مجدي').mode, 'default');
    assert.equal(resolveSupervisorAttributionRule('الجيش', 'كمال رضا').mode, 'default');

    // 69C. Item class matching helper
    assert.equal(matchesSupervisorItemClass({ chainsCategory: 'صناعي - كيك', classAType: 'commercial' }, 'industrial'), true);
    assert.equal(matchesSupervisorItemClass({ chainsCategory: 'تجاري - مشروبات', classAType: 'industrial' }, 'industrial'), false);
    assert.equal(matchesSupervisorItemClass({ chainsCategory: 'بسكويت + حلويات', classAType: 'industrial' }, 'industrial'), true);
    assert.equal(matchesSupervisorItemClass({ categoryName: 'تجارى', classAType: 'commercial' }, 'commercial'), true);
    assert.equal(matchesSupervisorItemClass({ categoryName: 'صناعى', classAType: 'industrial' }, 'commercial'), false);
    assert.equal(matchesSupervisorItemClass(undefined, 'industrial'), false);

    // 69D. End-to-end runtime workbook across ALL 4 sectors & ALL 6 supervisors
    const g69Db = initDatabase(':memory:');
    g69Db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, created_at)
         VALUES ('admin', 'مدير النظام', 'admin@test.com', 'admin', '[]', 'salt:hash', '2026-12-01T00:00:00Z')`
      )
      .run();
    const adminUser: UserProfile = {
      id: 1,
      username: 'admin.g69',
      fullName: 'مدير النظام',
      email: null,
      role: 'admin',
      allowedSectors: ['الكل'],
      isActive: true,
      createdAt: '2026-12-01T00:00:00Z',
    };
    const g69Wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'القطاع'],
        ['S1', 'التوريد المباشر'],
        ['S2', 'التوريد المركزي'],
        ['S3', 'التوب ريتيل'],
        ['S4', 'الجيش'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 200000],
        ['التوريد المركزي', 200000],
        ['التوب ريتيل', 200000],
        ['الجيش', 200000],
      ]),
      'اهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الادارة', 'اسم المشرف', 'القطاع'],
        ['D-C1', 'سلسلة مباشر 1', 'إدارة المباشر', 'محمد مجدى', 'التوريد المباشر'],
        ['D-C2', 'سلسلة مباشر 2', 'إدارة المباشر', 'محمد عبدالمحسن', 'التوريد المباشر'],
        ['D-C3', 'سلسلة بدون مشرف', 'إدارة المباشر', '', 'التوريد المباشر'],
        ['C-C1', 'سلسلة مركزي 1', 'إدارة المركزي', 'كمال رضا', 'التوريد المركزي'],
        ['T-C1', 'سلسلة توب 1', 'إدارة التوب', 'أحمد زينهم', 'التوب ريتيل'],
        ['T-C2', 'سلسلة توب 2', 'إدارة التوب', '', 'التوب ريتيل'],
        ['A-C1', 'سلسلة جيش 1', 'إدارة الجيش', 'كامل حسن', 'الجيش'],
        ['A-C2', 'سلسلة جيش 2', 'إدارة الجيش', '', 'الجيش'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف'],
        // Direct Supply: branch D-B1 -> محمد مجدي, branch D-B2 -> محمد عبدالمحسن, branch D-B3 -> empty supervisor (unlinked)
        ['التوريد المباشر', 'D-B1', 'فرع مجدي', 'D-C1', 'سلسلة مباشر 1', 'RD1', 'مندوب مباشر 1', 'محمد مجدي', 50000],
        ['التوريد المباشر', 'D-B2', 'فرع عبدالمحسن', 'D-C2', 'سلسلة مباشر 2', 'RD1', 'مندوب مباشر 1', 'محمد عبدالمحسن', 50000],
        ['التوريد المباشر', 'D-B3', 'فرع بدون مشرف', 'D-C3', 'سلسلة بدون مشرف', 'RD1', 'مندوب مباشر 1', '', 10000],
        // Central Supply
        ['التوريد المركزي', 'C-B1', 'فرع مركزي 1', 'C-C1', 'سلسلة مركزي 1', 'RC1', 'مندوب مركزي 1', 'كمال رضا', 50000],
        // Top Retail
        ['التوب ريتيل', 'T-B1', 'فرع توب 1', 'T-C1', 'سلسلة توب 1', 'RT1', 'مندوب توب 1', 'أحمد زينهم', 50000],
        ['التوب ريتيل', 'T-B2', 'فرع توب 2', 'T-C2', 'سلسلة توب 2', 'RT2', 'مندوب توب 2', '', 50000],
        // Army
        ['الجيش', 'A-B1', 'فرع جيش 1', 'A-C1', 'سلسلة جيش 1', 'RA1', 'مندوب جيش 1', 'كامل حسن', 50000],
        ['الجيش', 'A-B2', 'فرع جيش 2', 'A-C2', 'سلسلة جيش 2', 'RA2', 'مندوب جيش 2', '', 50000],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف', 'الهدف'],
        ['RD1', 'مندوب مباشر 1', 'التوريد المباشر', 'محمد مجدى', 0],
        ['RC1', 'مندوب مركزي 1', 'التوريد المركزي', 'كمال رضا', 0],
        ['RT1', 'مندوب توب 1', 'التوب ريتيل', 'أحمد زينهم', 0],
        ['RT2', 'مندوب توب 2', 'التوب ريتيل', '', 0],
        ['RA1', 'مندوب جيش 1', 'الجيش', 'كامل حسن', 0],
        ['RA2', 'مندوب جيش 2', 'الجيش', '', 0],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل'],
        ['G69-IND', 'صنف صناعي', 'صناعى', 'صناعي - بسكويت', 'بسكويت الجيش', 'بسكويت توب'],
        ['G69-COM', 'صنف تجاري', 'تجارى', 'مشروبات ساخنة', 'مشروبات الجيش', 'مشروبات توب'],
        // Chain explicitly classifies this item as «صناعي» while item def says «تجارى»
        ['G69-MIX', 'صنف مختلط', 'تجارى', 'صناعي - خاص', 'متنوع', 'متنوع'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(g69Wb, XLSX.utils.aoa_to_sheet([['اسم المستخدم', 'الصلاحيات'], ['u1', 'الكل']]), 'تعريف المستخدمين');
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['D-B1', 'D-C1', '2026-12-01', 'RD1', 100, 1000],
        ['D-B2', 'D-C2', '2026-12-01', 'RD1', 200, 2000],
        ['C-B1', 'C-C1', '2026-12-01', 'RC1', 300, 3000],
        ['T-B1', 'T-C1', '2026-12-01', 'RT1', 400, 4000],
        ['A-B1', 'A-C1', '2026-12-01', 'RA1', 500, 5000],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Sold-to Party', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        // Direct Supply: D-B1 (مجدي) gets BOTH G69-IND (100) + G69-COM (50) = 150
        ['2026-12-01', 'D-B1', 'D-C1', 'G69-IND', 'RD1', 100, 10, 1000],
        ['2026-12-01', 'D-B1', 'D-C1', 'G69-COM', 'RD1', 50, 5, 500],
        // Direct Supply: D-B2 (عبدالمحسن) gets BOTH G69-IND (30) + G69-COM (70) = 100
        ['2026-12-01', 'D-B2', 'D-C2', 'G69-IND', 'RD1', 30, 3, 300],
        ['2026-12-01', 'D-B2', 'D-C2', 'G69-COM', 'RD1', 70, 7, 700],
        // Direct Supply: D-B3 (unlinked chain D-C3 with NO supervisor) must NOT leak to مجدي
        ['2026-12-01', 'D-B3', 'D-C3', 'G69-IND', 'RD1', 999, 99, 9990],
        // Central Supply: G69-IND (40, industrial) + G69-COM (60, commercial) + G69-MIX (25, chain=صناعي, classA=تجاري)
        ['2026-12-01', 'C-B1', 'C-C1', 'G69-IND', 'RC1', 40, 4, 400],
        ['2026-12-01', 'C-B1', 'C-C1', 'G69-COM', 'RC1', 60, 6, 600],
        ['2026-12-01', 'C-B1', 'C-C1', 'G69-MIX', 'RC1', 25, 2.5, 250],
        // Top Retail: T-B1 (أحمد زينهم) + T-B2 (blank supervisor) -> full sector for أحمد زينهم
        ['2026-12-01', 'T-B1', 'T-C1', 'G69-IND', 'RT1', 80, 8, 800],
        ['2026-12-01', 'T-B2', 'T-C2', 'G69-COM', 'RT2', 45, 4.5, 450],
        // Army: A-B1 (كامل حسن) + A-B2 (blank supervisor) -> full sector for كامل حسن
        ['2026-12-01', 'A-B1', 'A-C1', 'G69-IND', 'RA1', 120, 12, 1200],
        ['2026-12-01', 'A-B2', 'A-C2', 'G69-COM', 'RA2', 55, 5.5, 550],
      ]),
      'Zsales_Price (2)'
    );
    // Intentionally assign single-group categories in `اهداف الفئات` to prove rules override restriction!
    XLSX.utils.book_append_sheet(
      g69Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مشرف قطاع', 'SUP-MM', 'محمد مجدى', 'بسكويت', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'SUP-MA', 'محمد عبدالمحسن', 'مشروبات ساخنة', 0],
        ['التوريد المركزي', 'مشرف قطاع', 'SUP-KR', 'كمال رضا', 'بسكويت', 0],
        ['التوريد المركزي', 'مشرف قطاع', 'SUP-AS', 'احمد سيد', 'مشروبات ساخنة', 0],
        ['التوب ريتيل', 'مشرف قطاع', 'SUP-AZ', 'أحمد زينهم', 'بسكويت توب', 0],
        ['الجيش', 'مشرف قطاع', 'SUP-KH', 'كامل حسن', 'بسكويت الجيش', 0],
      ]),
      'اهداف الفئات'
    );

    const g69Rep = validateExcelBuffer(
      XLSX.write(g69Wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Supervisor_Rules_G69.xlsx'
    );
    assert.equal(g69Rep.canCommit, true, `G69 errors: ${JSON.stringify(g69Rep.errors)}`);
    commitValidatedImport(g69Db, g69Rep.validationToken, { id: 1, fullName: 'مدير النظام' });

    const g69Comp = createCompetition(
      g69Db,
      { id: 1 },
      {
        name: 'مسابقة قواعد المشرفين 69',
        items: [
          { itemCode: 'G69-IND', itemName: 'صنف صناعي', equivalentFactor: 1 },
          { itemCode: 'G69-COM', itemName: 'صنف تجاري', equivalentFactor: 1 },
          { itemCode: 'G69-MIX', itemName: 'صنف مختلط', equivalentFactor: 1 },
        ],
      }
    );

    const g69All = getCompetitionAnalytics(g69Db, adminUser, g69Comp.id, { sector: 'ALL' });
    const findSup = (sec: string, name: string) =>
      g69All.participants.find(
        (p) =>
          p.roleKind === 'supervisor' &&
          p.sectorName === sec &&
          normalizeArabicName(p.employeeName) === normalizeArabicName(name)
      )!;

    // 1. Direct Supply: BOTH supervisors get BOTH groups STRICTLY on their own branches; unlinked branch D-B3 excluded!
    const mm = findSup('التوريد المباشر', 'محمد مجدي');
    const ma = findSup('التوريد المباشر', 'محمد عبدالمحسن');
    assert.ok(mm && ma, 'Both Direct Supply supervisors must be present');
    assert.equal(mm.industrialSoldQty, 100, 'محمد مجدي industrial qty from branch D-B1 only (no D-B3 leak)');
    assert.equal(mm.commercialSoldQty, 50, 'محمد مجدي commercial qty from branch D-B1 (not restricted to 1 group)');
    assert.equal(mm.soldStandardQty, 150);
    assert.equal(ma.industrialSoldQty, 30, 'محمد عبدالمحسن industrial qty from branch D-B2 (not restricted to 1 group)');
    assert.equal(ma.commercialSoldQty, 70, 'محمد عبدالمحسن commercial qty from branch D-B2 only');
    assert.equal(ma.soldStandardQty, 100);

    // 2. Central Supply (mutually-exclusive pre-aggregation!): كمال رضا = صناعي (40 + 25 = 65), أحمد سيد = تجاري (60 only -> NO overlap on G69-MIX!)
    const kr = findSup('التوريد المركزي', 'كمال رضا');
    const asSup = findSup('التوريد المركزي', 'أحمد سيد');
    assert.ok(kr && asSup, 'Both Central Supply supervisors must be present');
    assert.equal(kr.soldStandardQty, 65, 'كمال رضا gets G69-IND (40) + G69-MIX (25 classified صناعي in chains_category)');
    assert.equal(asSup.soldStandardQty, 60, 'أحمد سيد gets G69-COM (60) ONLY — G69-MIX must NOT be double-counted');

    // 3. Top Retail: أحمد زينهم gets FULL sector across BOTH groups (including T-B2 blank supervisor)
    const az = findSup('التوب ريتيل', 'احمد زينهم');
    assert.ok(az);
    assert.equal(az.industrialSoldQty, 80);
    assert.equal(az.commercialSoldQty, 45);
    assert.equal(az.soldStandardQty, 125);

    // 4. Army: كامل حسن gets FULL sector across BOTH groups (including A-B2 blank supervisor)
    const kh = findSup('الجيش', 'كامل حسن');
    assert.ok(kh);
    assert.equal(kh.industrialSoldQty, 120);
    assert.equal(kh.commercialSoldQty, 55);
    assert.equal(kh.soldStandardQty, 175);

    // 5. Commissions parity with ZSALES (mutually exclusive & zero overlap)
    const g69Comm = getCommissionsAnalytics(g69Db, adminUser, { source: 'ZSALES', sector: 'ALL' });
    const findCommSup = (sec: string, name: string) =>
      g69Comm.participants.find(
        (p) =>
          p.roleKind === 'supervisor' &&
          p.sectorName === sec &&
          normalizeArabicName(p.employeeName) === normalizeArabicName(name)
      )!;
    assert.equal(findCommSup('التوريد المباشر', 'محمد مجدي').sales, 1500, 'Commissions: محمد مجدي strictly branch D-B1 (1000+500)');
    assert.equal(findCommSup('التوريد المباشر', 'محمد عبدالمحسن').sales, 1000, 'Commissions: محمد عبدالمحسن strictly branch D-B2 (300+700)');
    assert.equal(findCommSup('التوريد المركزي', 'كمال رضا').sales, 650, 'Commissions: كمال رضا صناعي (400+250)');
    assert.equal(findCommSup('التوريد المركزي', 'أحمد سيد').sales, 600, 'Commissions: أحمد سيد تجاري (600 only — zero overlap)');
    assert.equal(findCommSup('التوب ريتيل', 'أحمد زينهم').sales, 1250, 'Commissions: أحمد زينهم full sector (800+450)');
    assert.equal(findCommSup('الجيش', 'كامل حسن').sales, 1750, 'Commissions: كامل حسن full sector (1200+550)');

    // 6. RLS / Fail-Closed isolation: Army-only user cannot see any other sector supervisor
    const armyOnlyUser: UserProfile = {
      id: 690,
      username: 'army.only',
      fullName: 'مشرف الجيش',
      email: null,
      role: 'sector_manager',
      allowedSectors: ['الجيش'],
      isActive: true,
      createdAt: '2026-12-01T00:00:00Z',
    };
    const armyView = getCompetitionAnalytics(g69Db, armyOnlyUser, g69Comp.id, { sector: 'ALL' });
    assert.ok(armyView.participants.every((p) => p.sectorName === 'الجيش'));
    assert.equal(armyView.participants.some((p) => normalizeArabicName(p.employeeName) === normalizeArabicName('محمد مجدي')), false);
    assert.equal(armyView.participants.some((p) => normalizeArabicName(p.employeeName) === normalizeArabicName('كمال رضا')), false);

    // 7. getDepartmentsChainsBreakdown normalized supervisor sorting (no undefined lookup mismatch)
    const chainsSorted = getDepartmentsChainsBreakdown(g69Db, adminUser, { source: 'ZSALES', sector: 'التوريد المباشر' });
    assert.ok(chainsSorted.length >= 2);
    assert.equal(
      normalizeArabicName(chainsSorted[0].supervisorName),
      normalizeArabicName('محمد مجدي'),
      'Supervisor with higher total sales (D-C1 incl. D-B3 = 11490) must sort first using normalized key'
    );

    // 8. Group 70 — Single Source of Truth Invariant Checks (NO duplication across supervisors, shared/unlinked flagged, cross-tab parity)
    const g69Diag = g69All.attributionDiagnostics!;
    assert.ok(g69Diag, 'attributionDiagnostics must be returned');
    assert.equal(g69Diag.invariantOk, true, 'Raw rows sum must equal unique sector total');
    assert.equal(g69Diag.rawTotalStandardQty, g69All.summary.totalStandardSoldQty);
    assert.equal(g69Diag.uniqueSectorTotalStandardQty, g69All.summary.totalStandardSoldQty);
    assert.equal(g69Diag.unlinkedBranchCodes.includes('D-B3'), true, 'Unlinked branch/chain D-B3 must be flagged');
    assert.equal(g69Diag.unlinkedStandardQty, 999);

    // Exact unique sum from raw sales_records (NO duplication)
    const rawUniqueRow = g69Db
      .prepare(`SELECT COALESCE(SUM(quantity), 0) AS qty FROM sales_records WHERE source_type = 'ZSALES'`)
      .get() as { qty: number };
    assert.equal(
      g69All.summary.totalStandardSoldQty,
      rawUniqueRow.qty,
      'Invariant: competition card total MUST equal unique raw sales_records sum (no duplication)'
    );

    // Per-sector invariants
    const g69Direct = getCompetitionAnalytics(g69Db, adminUser, g69Comp.id, { sector: 'التوريد المباشر' });
    const directDiag = g69Direct.attributionDiagnostics!;
    assert.equal(
      Number((mm.soldStandardQty + ma.soldStandardQty + directDiag.sharedStandardQty + directDiag.unlinkedStandardQty).toFixed(3)),
      g69Direct.summary.totalStandardSoldQty,
      'Invariant (Direct Supply): مجدي + عبدالمحسن + shared + unlinked === sectorTotal'
    );
    assert.ok(mm.soldStandardQty + ma.soldStandardQty <= g69Direct.summary.totalStandardSoldQty);

    const g69Central = getCompetitionAnalytics(g69Db, adminUser, g69Comp.id, { sector: 'التوريد المركزي' });
    const centralDiag = g69Central.attributionDiagnostics!;
    assert.equal(
      Number((kr.soldStandardQty + asSup.soldStandardQty + centralDiag.centralSupplyUnclassifiedQty).toFixed(3)),
      g69Central.summary.totalStandardSoldQty,
      'Invariant (Central Supply): كمال رضا + أحمد سيد + unclassified === sectorTotal (mutually exclusive)'
    );
    assert.ok(kr.soldStandardQty + asSup.soldStandardQty <= g69Central.summary.totalStandardSoldQty);

    // Cross-tab invariant: competition total in sales EGP never exceeds dashboard / chains / branches / reps sector totals
    const dashZs = getDashboardSummary(g69Db, adminUser, { source: 'ZSALES', sector: 'ALL' });
    const chainsAllZs = getDepartmentsChainsBreakdown(g69Db, adminUser, { source: 'ZSALES', sector: 'ALL' });
    const branchesAllZs = getBranchesAnalytics(g69Db, adminUser, { source: 'ZSALES', sector: 'ALL' });
    const repsAllZs = getRepsAnalytics(g69Db, adminUser, { source: 'ZSALES', sector: 'ALL' });
    const sumChainsSales = Number(chainsAllZs.reduce((a, r) => a + r.sales, 0).toFixed(2));
    const sumBranchesSales = Number(branchesAllZs.branches.reduce((a, r) => a + r.sales, 0).toFixed(2));
    const sumRepsSales = Number(repsAllZs.reduce((a, r) => a + r.sales, 0).toFixed(2));
    assert.equal(sumChainsSales, dashZs.kpis.totalSourceSales, 'Chains total must match Dashboard ZSALES total');
    assert.equal(sumBranchesSales, dashZs.kpis.totalSourceSales, 'Branches total must match Dashboard ZSALES total');
    assert.equal(sumRepsSales, dashZs.kpis.totalSourceSales, 'Reps total must match Dashboard ZSALES total');

    // Inject a REAL conflicting/shared branch assignment in `branches` (same D-B1 assigned to BOTH مجدي & عبدالمحسن)
    g69Db
      .prepare(
        `INSERT INTO branches (batch_id, branch_code, branch_name, sector_name, chain_code, chain_name, rep_code, rep_name, supervisor_name, branch_target)
         SELECT id, 'D-B1', 'فرع مجدي مشترك', 'التوريد المباشر', 'D-C1', 'سلسلة مباشر 1', 'RD1', 'مندوب مباشر 1', 'محمد عبدالمحسن', 0
         FROM import_batches WHERE status = 'active' LIMIT 1`
      )
      .run();
    const g69Shared = getCompetitionAnalytics(g69Db, adminUser, g69Comp.id, { sector: 'التوريد المباشر' });
    const sharedDiag = g69Shared.attributionDiagnostics!;
    const mmShared = g69Shared.participants.find(
      (p) => p.roleKind === 'supervisor' && normalizeArabicName(p.employeeName) === normalizeArabicName('محمد مجدي')
    )!;
    const maShared = g69Shared.participants.find(
      (p) => p.roleKind === 'supervisor' && normalizeArabicName(p.employeeName) === normalizeArabicName('محمد عبدالمحسن')
    )!;
    assert.equal(sharedDiag.sharedBranchCodes.includes('D-C1'), true, 'Conflicting chain D-C1 must be flagged as shared');
    assert.equal(sharedDiag.sharedStandardQty, 150, 'Shared chain D-C1 qty (100+50=150) counted once in shared bucket');
    assert.equal(mmShared.soldStandardQty, 0, 'Shared branch D-B1 must NOT be attributed to محمد مجدي');
    assert.equal(maShared.soldStandardQty, 100, 'محمد عبدالمحسن keeps ONLY uncontested branch D-B2 (100)');
    assert.equal(
      mmShared.soldStandardQty + maShared.soldStandardQty + sharedDiag.sharedStandardQty + sharedDiag.unlinkedStandardQty,
      g69Shared.summary.totalStandardSoldQty,
      'Invariant holds even with conflicting/shared branch: total === 1249'
    );
    assert.equal(g69Shared.summary.totalStandardSoldQty, 1249, 'Grand Direct Supply total must remain 1249 (counted ONCE)');
    g69Db.close();
  }

  // Group 71: Direct Supply Sector Managers (حازم السيد = صناعي فقط, محمد فؤاد = تجاري فقط)
  //           with zero fallback to sector/group total, Arabic normalization row counts before/after,
  //           and branch-based Direct Supply supervisors preserved.
  {
    assert.deepEqual(resolveSupervisorAttributionRule('التوريد المباشر', 'حازم السيد'), {
      mode: 'sector_class_filter',
      itemClass: 'industrial',
      ruleLabel: 'أصناف صناعي فقط (تعريفات الأصناف)',
    });
    assert.deepEqual(resolveSupervisorAttributionRule('التوريد المباشر', 'محمد فؤاد'), {
      mode: 'sector_class_filter',
      itemClass: 'commercial',
      ruleLabel: 'أصناف تجاري فقط (تعريفات الأصناف)',
    });
    assert.equal(
      resolveSupervisorAttributionRule('التوريد المباشر', 'محمد فواد').itemClass,
      'commercial',
      'Arabic normalization must match محمد فواد without hamza'
    );
    assert.equal(
      resolveSupervisorAttributionRule('التوب ريتيل', 'حازم السيد').mode,
      'default',
      'Rule must stay strictly scoped to التوريد المباشر'
    );

    const g71Db = initDatabase(':memory:');
    g71Db
      .prepare(
        `INSERT INTO users (id, username, full_name, email, password_hash, role, allowed_sectors, is_active, created_at)
         VALUES (1, 'admin', 'مدير النظام', 'admin@test.local', 'hash', 'admin', '["ALL"]', 1, '2026-11-15T00:00:00.000Z')`
      )
      .run();
    const adminUser: UserProfile = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: 'admin@test.local',
      role: 'admin',
      allowedSectors: ['ALL'],
      isActive: true,
      createdAt: '',
    };

    const g71Wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'اسم القطاع'],
        ['DS', 'التوريد المباشر'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 50000],
      ]),
      'أهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الإدارة', 'القطاع', 'اسم المشرف'],
        ['DS-C1', 'سلسلة مباشر 1', 'إدارة مباشر', 'التوريد المباشر', 'محمد مجدي'],
        ['DS-C2', 'سلسلة مباشر 2', 'إدارة مباشر', 'التوريد المباشر', 'محمد عبدالمحسن'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'كود السلسلة', 'اسم السلسلة', 'القطاع', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['DS-B1', 'فرع مجدي 1', 'DS-C1', 'سلسلة مباشر 1', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدي', 0],
        ['DS-B2', 'فرع عبدالمحسن 1', 'DS-C2', 'سلسلة مباشر 2', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد عبدالمحسن', 0],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف'],
        ['RD1', 'مندوب 1', 'التوريد المباشر', 'محمد مجدي'],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
        ['I-RAW', 'صنف صناعي صريح', 'صناعي', 'بسكويت'],
        ['I-MAQ', 'صنف صناعى ألف مقصورة', 'صناعى', 'كيك'],
        ['C-RAW', 'صنف تجاري صريح', 'تجاري', 'مشروبات'],
        ['C-MAQ', 'صنف تجارى ألف مقصورة', 'تجارى', 'متنوع'],
        ['U-NONE', 'صنف غير مصنف', 'اخرى', 'عام'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الصلاحيات'],
        ['admin', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['DS-B1', 'DS-C1', '2026-11-15', 'RD1', 0, 1000],
      ]),
      'VF05N (2)'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Sold-to Party', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-11-15', 'DS-C1', 'DS-B1', 'I-RAW', 'RD1', 100, 0, 1000],
        ['2026-11-15', 'DS-C2', 'DS-B2', 'I-MAQ', 'RD1', 200, 0, 2000],
        ['2026-11-15', 'DS-C1', 'DS-B1', 'C-RAW', 'RD1', 40, 0, 400],
        ['2026-11-15', 'DS-C2', 'DS-B2', 'C-MAQ', 'RD1', 60, 0, 600],
        ['2026-11-15', 'DS-C1', 'DS-B1', 'U-NONE', 'RD1', 50, 0, 500],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      g71Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مدير قطاع', 'حازم السيد', 'بسكويت', 0],
        ['التوريد المباشر', 'مدير قطاع', 'محمد فؤاد', 'كيك', 0],
        ['التوريد المباشر', 'مدير قطاع', 'مدير غير مربوط', '', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'محمد مجدي', 'بسكويت', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'محمد عبدالمحسن', 'كيك', 0],
      ]),
      'اهداف الفئات'
    );

    const g71Report = validateExcelBuffer(
      XLSX.write(g71Wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group71_DirectSupply_Managers.xlsx'
    );
    assert.equal(g71Report.canCommit, true, `Group 71 errors: ${JSON.stringify(g71Report.errors)}`);
    commitValidatedImport(g71Db, g71Report.validationToken, { id: 1, fullName: 'مدير النظام' });
    g71Db
      .prepare(
        `INSERT INTO category_targets (batch_id, sector_name, job_title, employee_code, employee_name, category_name, target_value)
         SELECT id, 'التوريد المباشر', 'مدير قطاع', 'U-MGR', 'مدير غير مربوط', '', 0
         FROM import_batches WHERE status = 'active' LIMIT 1`
      )
      .run();

    const g71Comp = createCompetition(
      g71Db,
      { id: 1 },
      {
        name: 'مسابقة مديري المباشر 71',
        items: [
          { itemCode: 'I-RAW', itemName: 'صنف صناعي صريح', equivalentFactor: 1, itemGroup: 1 },
          { itemCode: 'I-MAQ', itemName: 'صنف صناعى ألف مقصورة', equivalentFactor: 1, itemGroup: 1 },
          { itemCode: 'C-RAW', itemName: 'صنف تجاري صريح', equivalentFactor: 1, itemGroup: 2 },
          { itemCode: 'C-MAQ', itemName: 'صنف تجارى ألف مقصورة', equivalentFactor: 1, itemGroup: 2 },
          { itemCode: 'U-NONE', itemName: 'صنف غير مصنف', equivalentFactor: 1, itemGroup: 1 },
        ],
      }
    );

    const g71Res = getCompetitionAnalytics(g71Db, adminUser, g71Comp.id, { sector: 'التوريد المباشر' });
    const g71Hazem = g71Res.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'حازم السيد')!;
    const g71Fouad = g71Res.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'محمد فؤاد')!;
    const g71Unknown = g71Res.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'مدير غير مربوط')!;
    const g71Magdy = g71Res.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'محمد مجدي')!;
    const g71Mohsen = g71Res.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'محمد عبدالمحسن')!;

    // Sector total = 100 + 200 + 40 + 60 + 50 = 450
    assert.equal(g71Res.summary.totalStandardSoldQty, 450);
    // حازم السيد = industrial ONLY (I-RAW 100 + I-MAQ 200 = 300)
    assert.equal(g71Hazem.soldStandardQty, 300);
    assert.equal(g71Hazem.industrialSoldQty, 300);
    assert.equal(g71Hazem.commercialSoldQty, 0);
    // محمد فؤاد = commercial ONLY (C-RAW 40 + C-MAQ 60 = 100)
    assert.equal(g71Fouad.soldStandardQty, 100);
    assert.equal(g71Fouad.industrialSoldQty, 0);
    assert.equal(g71Fouad.commercialSoldQty, 100);
    // Unattributed Direct Supply sector manager MUST get 0 (NEVER fallback to 450 sector total!)
    assert.equal(g71Unknown.soldStandardQty, 0, 'Must NEVER fall back to full sector total for unattributed Direct Supply manager');
    // Supervisors remain branch-assigned across BOTH groups!
    assert.equal(g71Magdy.soldStandardQty, 190, 'محمد مجدي = DS-B1 (100 + 40 + 50 = 190)');
    assert.equal(g71Mohsen.soldStandardQty, 260, 'محمد عبدالمحسن = DS-B2 (200 + 60 = 260)');
    assert.equal(g71Magdy.soldStandardQty + g71Mohsen.soldStandardQty, 450);

    // Exact Direct Supply invariant & normalization row-count verification
    const d71 = g71Res.attributionDiagnostics!;
    assert.equal(d71.invariantOk, true);
    assert.equal(d71.directSupplyUnclassifiedCount, 1);
    assert.equal(d71.directSupplyUnclassifiedQty, 50);
    assert.equal(g71Hazem.soldStandardQty + g71Fouad.soldStandardQty + (d71.directSupplyUnclassifiedQty ?? 0), 450);

    const hazemDiag = d71.directSupplyManagers!.find((m) => m.employeeName === 'حازم السيد')!;
    const fouadDiag = d71.directSupplyManagers!.find((m) => m.employeeName === 'محمد فؤاد')!;
    assert.equal(hazemDiag.rawMatchedRowCount, 1, 'Before normalization: only I-RAW matches literal صناعي');
    assert.equal(hazemDiag.normalizedMatchedRowCount, 2, 'After normalizeArabicName: both I-RAW and I-MAQ (صناعى) match');
    assert.equal(fouadDiag.rawMatchedRowCount, 1, 'Before normalization: only C-RAW matches literal تجاري');
    assert.equal(fouadDiag.normalizedMatchedRowCount, 2, 'After normalizeArabicName: both C-RAW and C-MAQ (تجارى) match');
    console.log('[Group 71 Direct Supply Manager Normalization Check]', JSON.stringify(d71.directSupplyManagers));

    // Zero-fallback test: when competition contains ONLY unclassified items, حازم & محمد فؤاد MUST be 0 (NOT sector/group total!)
    const g71EmptyClassComp = createCompetition(
      g71Db,
      { id: 1 },
      {
        name: 'مسابقة غير مصنفة فقط 71',
        items: [{ itemCode: 'U-NONE', itemName: 'صنف غير مصنف', equivalentFactor: 1, itemGroup: 1 }],
      }
    );
    const g71UnclassRes = getCompetitionAnalytics(g71Db, adminUser, g71EmptyClassComp.id, { sector: 'التوريد المباشر' });
    assert.equal(g71UnclassRes.summary.totalStandardSoldQty, 50);
    assert.equal(
      g71UnclassRes.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'حازم السيد')!.soldStandardQty,
      0,
      'حازم السيد MUST be 0 when no industrial items match (never fallback to 50)'
    );
    assert.equal(
      g71UnclassRes.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'محمد فؤاد')!.soldStandardQty,
      0,
      'محمد فؤاد MUST be 0 when no commercial items match (never fallback to 50)'
    );

    g71Db.close();
  }

  // Group 72: Zsales_Price WITHOUT `Sold-to Party` (real SAP shape) linked to `branches` (`تعريف الفروع و الاهداف`)
  //           via كود الادارة (priority #1, leading-zero safe) and normalized اسم الادارة (fallback #2),
  //           with multi-branch deduplication and shared-chain conflict alert!
  {
    const g72Db = initDatabase(':memory:');
    g72Db
      .prepare(
        `INSERT INTO users (id, username, full_name, email, password_hash, role, allowed_sectors, is_active, created_at)
         VALUES (1, 'admin', 'مدير النظام', 'admin@test.local', 'hash', 'admin', '["ALL"]', 1, '2026-11-15T00:00:00.000Z')`
      )
      .run();
    const adminUser: UserProfile = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: 'admin@test.local',
      role: 'admin',
      allowedSectors: ['ALL'],
      isActive: true,
      createdAt: '',
    };

    const g72Wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'اسم القطاع'],
        ['DS', 'التوريد المباشر'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 50000],
      ]),
      'أهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الإدارة', 'القطاع', 'اسم المشرف'],
        ['701', 'سلسلة الفتح', 'إدارة مباشر', 'التوريد المباشر', ''],
        ['702', 'سلسلة النور', 'إدارة مباشر', 'التوريد المباشر', ''],
        ['703', 'سلسلة مشتركة', 'إدارة مباشر', 'التوريد المباشر', ''],
        ['704', 'سلسلة الأمل', 'إدارة مباشر', 'التوريد المباشر', ''],
        ['999999', 'سلسله الامل', 'إدارة مباشر', 'التوريد المباشر', ''],
        ['888888', 'سلسلة غير معروفة', 'إدارة مباشر', 'التوريد المباشر', ''],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'القطاع', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        // 3 branches under chain 701 -> محمد مجدي (MUST NOT multiply by 3!)
        ['BR-1', 'فرع الفتح 1', '701', 'سلسلة الفتح', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدي', 0],
        ['BR-2', 'فرع الفتح 2', '701', 'سلسلة الفتح', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدى', 0],
        ['BR-3', 'فرع الفتح 3', '701', 'سلسلة الفتح', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدي', 0],
        // 2 branches under chain 702 -> محمد عبدالمحسن (leading zero safe against 000702!)
        ['BR-4', 'فرع النور 1', '702', 'سلسلة النور', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد عبدالمحسن', 0],
        ['BR-5', 'فرع النور 2', '702', 'سلسلة النور', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد عبدالمحسن', 0],
        // Chain 703 genuinely shared between BOTH supervisors!
        ['BR-6', 'فرع مشترك أ', '703', 'سلسلة مشتركة', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدي', 0],
        ['BR-7', 'فرع مشترك ب', '703', 'سلسلة مشتركة', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد عبدالمحسن', 0],
        // Chain matched by normalized name (سلسله الامل vs سلسلة الأمل) when payer_code differs
        ['BR-8', 'فرع الأمل', '704', 'سلسلة الأمل', 'التوريد المباشر', 'RD1', 'مندوب 1', 'محمد مجدي', 0],
      ]),
      'تعريف الفروع و الاهداف'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف'],
        ['RD1', 'مندوب 1', 'التوريد المباشر', ''],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
        ['P-IND', 'صنف صناعى', 'صناعى', 'بسكويت'],
        ['P-COM', 'صنف تجارى', 'تجارى', 'مشروبات'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الصلاحيات'],
        ['admin', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['BR-1', '701', '2026-12-10', 'RD1', 0, 1000],
      ]),
      'VF05N (2)'
    );
    // NO `Sold-to Party` column in Zsales_Price (2) — only `Customer` (كود الادارة) & `Name 1` (اسم الادارة)!
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Name 1', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-12-10', '000701', 'سلسلة الفتح', 'P-IND', 'RD1', 120, 0, 1200],
        ['2026-12-10', '000701', 'سلسلة الفتح', 'P-COM', 'RD1', 80, 0, 800],
        ['2026-12-10', '000702', 'سلسلة النور', 'P-IND', 'RD1', 60, 0, 600],
        ['2026-12-10', '000702', 'سلسلة النور', 'P-COM', 'RD1', 90, 0, 900],
        ['2026-12-10', '000703', 'سلسلة مشتركة', 'P-IND', 'RD1', 50, 0, 500],
        ['2026-12-10', '999999', 'سلسله الامل', 'P-COM', 'RD1', 40, 0, 400],
        ['2026-12-10', '888888', 'سلسلة غير معروفة', 'P-IND', 'RD1', 10, 0, 100],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      g72Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مدير قطاع', 'حازم السيد', 'بسكويت', 0],
        ['التوريد المباشر', 'مدير قطاع', 'محمد فؤاد', 'مشروبات', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'محمد مجدي', 'بسكويت', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'محمد عبدالمحسن', 'مشروبات', 0],
      ]),
      'اهداف الفئات'
    );

    const g72Report = validateExcelBuffer(
      XLSX.write(g72Wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group72_ChainCode_Zsales.xlsx'
    );
    assert.equal(g72Report.canCommit, true, `Group 72 errors: ${JSON.stringify(g72Report.errors)}`);
    commitValidatedImport(g72Db, g72Report.validationToken, { id: 1, fullName: 'مدير النظام' });

    const g72Comp = createCompetition(
      g72Db,
      { id: 1 },
      {
        name: 'مسابقة ربط الإدارات 72',
        items: [
          { itemCode: 'P-IND', itemName: 'صنف صناعى', equivalentFactor: 1, itemGroup: 1 },
          { itemCode: 'P-COM', itemName: 'صنف تجارى', equivalentFactor: 1, itemGroup: 2 },
        ],
      }
    );

    const g72Res = getCompetitionAnalytics(g72Db, adminUser, g72Comp.id, { sector: 'التوريد المباشر' });
    const g72Magdy = g72Res.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'محمد مجدي')!;
    const g72Mohsen = g72Res.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName === 'محمد عبدالمحسن')!;
    const g72Hazem = g72Res.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'حازم السيد')!;
    const g72Fouad = g72Res.participants.find((p) => p.roleKind === 'sector_manager' && p.employeeName === 'محمد فؤاد')!;
    const d72 = g72Res.attributionDiagnostics!;

    // Total = (120 + 80) + (60 + 90) + 50 + 40 + 10 = 450
    assert.equal(g72Res.summary.totalStandardSoldQty, 450, 'Grand sector total must be exactly 450 (zero double counting)');
    // محمد مجدي = chain 701 (120 + 80 = 200, NOT 600!) + normalized chain name (سلسله الامل = 40) = 240
    assert.equal(g72Magdy.soldStandardQty, 240, 'محمد مجدي linked by كود الادارة 000701 + normalized اسم الادارة سلسله الامل (deduped across 3 branches)');
    assert.equal(g72Magdy.industrialSoldQty, 120);
    assert.equal(g72Magdy.commercialSoldQty, 120);
    // محمد عبدالمحسن = chain 702 (60 + 90 = 150, NOT 300!)
    assert.equal(g72Mohsen.soldStandardQty, 150, 'محمد عبدالمحسن linked by كود الادارة 000702 (deduped across 2 branches)');
    assert.equal(g72Mohsen.industrialSoldQty, 60);
    assert.equal(g72Mohsen.commercialSoldQty, 90);
    // Shared chain 703 flagged once (50), unlinked chain 888888 flagged once (10)
    assert.equal(d72.sharedBranchCodes.includes('000703'), true, 'Shared chain 703 must appear in shared alert');
    assert.equal(d72.sharedStandardQty, 50);
    assert.equal(d72.unlinkedStandardQty, 10);
    // Exact invariant: مجدي + عبدالمحسن + shared + unlinked === 450
    assert.equal(
      g72Magdy.soldStandardQty + g72Mohsen.soldStandardQty + d72.sharedStandardQty + d72.unlinkedStandardQty,
      450,
      'Invariant holds: 240 + 150 + 50 + 10 === 450'
    );
    // Sector managers stay strictly industrial/commercial: حازم (120+60+50+10 = 240), فؤاد (80+90+40 = 210)
    assert.equal(g72Hazem.soldStandardQty, 240);
    assert.equal(g72Fouad.soldStandardQty, 210);
    assert.equal(g72Hazem.soldStandardQty + g72Fouad.soldStandardQty, 450);

    // Commissions parity on the exact same chain-level attribution
    const g72Comm = getCommissionsAnalytics(g72Db, adminUser, { source: 'ZSALES', sector: 'التوريد المباشر' });
    const commMagdy = g72Comm.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName.includes('مجد'))!;
    const commMohsen = g72Comm.participants.find((p) => p.roleKind === 'supervisor' && p.employeeName.includes('عبدالمحسن'))!;
    assert.equal(commMagdy.sales, 2400, 'Commissions: محمد مجدي = 1200 + 800 + 400 = 2400');
    assert.equal(commMohsen.sales, 1500, 'Commissions: محمد عبدالمحسن = 600 + 900 = 1500');

    g72Db.close();
  }

  // Group 73: Whole-integer quantity display (no decimals, rounded after sum)
  //           & filtering out inactive / departed / transferred / out-of-sector sales reps
  {
    assert.equal(formatWholeQty(1234.49), '1,234');
    assert.equal(formatWholeQty(1234.5), '1,235');
    assert.equal(formatWholeQty(9784.134), '9,784');
    assert.equal(formatWholeQty(0), '0');
    assert.equal(formatWholeQty(null), '—');
    assert.equal(formatWholeQty(10.4 + 10.4), '21', 'Rounding happens after sum, not before');

    const g73Db = initDatabase(':memory:');
    g73Db
      .prepare(
        `INSERT INTO users (id, username, full_name, email, password_hash, role, allowed_sectors, is_active, created_at)
         VALUES (1, 'admin', 'مدير النظام', 'admin@test.local', 'hash', 'admin', '["ALL"]', 1, '2026-11-15T00:00:00.000Z')`
      )
      .run();
    const adminUser: UserProfile = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: 'admin@test.local',
      role: 'admin',
      allowedSectors: ['ALL'],
      isActive: true,
      createdAt: '',
    };

    const g73Wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'اسم القطاع'],
        ['DS', 'التوريد المباشر'],
        ['CS', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 10000],
        ['التوريد المركزي', 10000],
      ]),
      'أهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الإدارة', 'القطاع', 'اسم المشرف'],
        ['C-1', 'سلسلة مباشر', 'إدارة مباشر', 'التوريد المباشر', 'محمد مجدي'],
        ['C-2', 'سلسلة مركزي', 'إدارة مركزي', 'التوريد المركزي', 'كمال رضا'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'القطاع', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['B-1', 'فرع مباشر', 'C-1', 'سلسلة مباشر', 'التوريد المباشر', 'R-ACTIVE', 'مندوب نشط', 'محمد مجدي', 0],
        ['B-2', 'فرع مركزي', 'C-2', 'سلسلة مركزي', 'التوريد المركزي', 'R-MOVED', 'مندوب منقول', 'كمال رضا', 0],
      ]),
      'تعريف الفروع و الاهداف'
    );
    // Active roster: R-ACTIVE in التوريد المباشر, R-MOVED now in التوريد المركزي, R-OLD NOT in roster at all!
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'القطاع', 'اسم المشرف'],
        ['R-ACTIVE', 'مندوب نشط', 'التوريد المباشر', 'محمد مجدي'],
        ['R-MOVED', 'مندوب منقول', 'التوريد المركزي', 'كمال رضا'],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
        ['ITM-D', 'صنف عشري', 'صناعى', 'بسكويت'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الصلاحيات'],
        ['admin', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['B-1', 'C-1', '2026-12-01', 'R-ACTIVE', 0, 100],
      ]),
      'VF05N (2)'
    );
    // Historical Zsales_Price has decimal quantities AND sales from R-ACTIVE, R-OLD (departed), and R-MOVED (now in Central Supply)
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-12-01', 'C-1', 'ITM-D', 'R-ACTIVE', 10.4, 0, 104],
        ['2026-12-01', 'C-1', 'ITM-D', 'R-OLD', 10.4, 0, 104],
        ['2026-12-01', 'C-1', 'ITM-D', 'R-MOVED', 5.4, 0, 54],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      g73Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مندوب مبيعات', 'R-OLD', 'مندوب مغادر', 'بسكويت', 0],
        ['التوريد المباشر', 'مشرف قطاع', 'SUP-1', 'محمد مجدي', 'بسكويت', 0],
      ]),
      'اهداف الفئات'
    );

    const g73Report = validateExcelBuffer(
      XLSX.write(g73Wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group73_WholeQty_ActiveReps.xlsx'
    );
    assert.equal(g73Report.canCommit, true, `Group 73 errors: ${JSON.stringify(g73Report.errors)}`);
    commitValidatedImport(g73Db, g73Report.validationToken, { id: 1, fullName: 'مدير النظام' });

    const g73Comp = createCompetition(
      g73Db,
      { id: 1 },
      {
        name: 'مسابقة الكميات الصحيحة والمناديب النشطين 73',
        items: [{ itemCode: 'ITM-D', itemName: 'صنف عشري', equivalentFactor: 1, itemGroup: 1 }],
      }
    );

    // Filter to Direct Supply
    const g73Direct = getCompetitionAnalytics(g73Db, adminUser, g73Comp.id, { sector: 'التوريد المباشر' });
    const directRepCodes = g73Direct.participants
      .filter((p) => p.roleKind === 'sales_rep')
      .map((p) => p.employeeCode);
    assert.deepEqual(directRepCodes, ['R-ACTIVE'], 'Only active rep R-ACTIVE must appear in Direct Supply table (exclude R-OLD & transferred R-MOVED)');
    // Historical sales of R-OLD (10.4) & R-MOVED (5.4) remain intact inside sector total with decimal precision!
    assert.equal(g73Direct.summary.totalStandardSoldQty, 26.2, 'Exact decimal sum preserved internally: 10.4 + 10.4 + 5.4 = 26.2');
    assert.equal(formatWholeQty(g73Direct.summary.totalStandardSoldQty), '26', 'Displayed as whole integer without decimals');

    // Across ALL sectors: R-OLD never appears; R-MOVED appears ONLY in its current sector (التوريد المركزي)
    const g73All = getCompetitionAnalytics(g73Db, adminUser, g73Comp.id, { sector: 'ALL' });
    const allRepEntries = g73All.participants
      .filter((p) => p.roleKind === 'sales_rep')
      .map((p) => `${p.sectorName}::${p.employeeCode}`);
    assert.equal(allRepEntries.includes('التوريد المباشر::R-ACTIVE'), true);
    assert.equal(allRepEntries.includes('التوريد المركزي::R-MOVED'), true);
    assert.equal(allRepEntries.includes('التوريد المباشر::R-MOVED'), false, 'Transferred rep must NOT appear in old sector');
    assert.equal(allRepEntries.some((e) => e.endsWith('::R-OLD')), false, 'Departed rep must NOT appear anywhere in competitions table');

    g73Db.close();
  }

  // Group 74: Sales rep definition table `حالة المندوب` Fail-Closed filtering in competitions
  // Verifies:
  // 1. Only reps with normalized status === `نشط` appear in competitions participants.
  // 2. `غير نشط` (including names like `- عقود`), empty status, unknown status, and missing rep codes are excluded (Fail-Closed).
  // 3. Primary matching key normalizes `كود المندوب` (e.g. '00105' matches '105').
  // 4. Historical sector totals remain intact from deduplicated `Zsales_Price` records.
  // 5. Review counters (`inactiveRepCount`, `unknownRepStatusCount`, `unlistedRepCount`, `excludedRepCount`) respect RLS.
  {
    assert.equal(normalizeRepStatus('  نَشِط  '), 'نشط');
    assert.equal(classifyRepStatus('نشط'), 'active');
    assert.equal(classifyRepStatus('  نَشِط  '), 'active');
    assert.equal(isActiveRepStatus('نشط'), true);
    assert.equal(classifyRepStatus('غير نشط'), 'inactive');
    assert.equal(classifyRepStatus('غير نشط - عقود'), 'inactive');
    assert.equal(isActiveRepStatus('غير نشط'), false);
    assert.equal(classifyRepStatus(''), 'unknown');
    assert.equal(classifyRepStatus('   '), 'unknown');
    assert.equal(classifyRepStatus('موقوف'), 'unknown');
    assert.equal(isActiveRepStatus(''), false);
    assert.equal(isActiveRepStatus('موقوف'), false);
    assert.equal(classifyRepStatus(null), 'legacy_unset');
    assert.equal(classifyRepStatus(undefined), 'legacy_unset');

    const g74Db = initDatabase(':memory:');
    g74Db
      .prepare(
        `INSERT INTO users (id, username, full_name, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (1, 'admin', 'مدير النظام', 'admin', '[]', 'x', 0, 1, '2026-12-01T00:00:00.000Z')`
      )
      .run();
    const adminUser = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: null,
      role: 'admin' as const,
      allowedSectors: [] as string[],
      mustChangePassword: false,
      isActive: true,
      createdAt: '2026-12-01T00:00:00.000Z',
    };
    const centralMgr = {
      id: 2,
      username: 'central',
      fullName: 'مدير المركزي',
      email: null,
      role: 'sector_manager' as const,
      allowedSectors: ['التوريد المركزي'],
      mustChangePassword: false,
      isActive: true,
      createdAt: '2026-12-01T00:00:00.000Z',
    };

    const g74Wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود القطاع', 'اسم القطاع'],
        ['DS', 'التوريد المباشر'],
        ['CS', 'التوريد المركزي'],
      ]),
      'القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['القطاع', 'الهدف'],
        ['التوريد المباشر', 10000],
        ['التوريد المركزي', 10000],
      ]),
      'أهداف القطاعات'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود السلسلة', 'اسم السلسلة', 'الإدارة', 'القطاع', 'اسم المشرف'],
        ['C-1', 'سلسلة مباشر', 'إدارة مباشر', 'التوريد المباشر', 'محمد مجدي'],
        ['C-2', 'سلسلة مركزي', 'إدارة مركزي', 'التوريد المركزي', 'كمال رضا'],
      ]),
      'تعريف الادارات والقطاعات'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'القطاع', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
        ['B-1', 'فرع مباشر', 'C-1', 'سلسلة مباشر', 'التوريد المباشر', '00105', 'علي محمود', 'محمد مجدي', 0],
        ['B-2', 'فرع مركزي', 'C-2', 'سلسلة مركزي', 'التوريد المركزي', '201', 'مندوب مركزي', 'كمال رضا', 0],
      ]),
      'تعريف الفروع و الاهداف'
    );
    // Uses exact requested columns: كود المندوب، اسم المندوب، اسم القطاع، حالة المندوب
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود المندوب', 'اسم المندوب', 'اسم القطاع', 'حالة المندوب'],
        ['00105', 'علي محمود', 'التوريد المباشر', 'نشط'],
        ['106', 'سالم أحمد', 'التوريد المباشر', '  نَشِط  '],
        ['107', 'خالد إبراهيم', 'التوريد المباشر', 'غير نشط'],
        ['108', 'أحمد حسن - عقود', 'التوريد المباشر', 'غير نشط'],
        ['109', 'يوسف فارغ', 'التوريد المباشر', ''],
        ['110', 'طارق موقوف', 'التوريد المباشر', 'موقوف'],
        ['201', 'مندوب مركزي', 'التوريد المركزي', 'نشط'],
      ]),
      'تعريف مندوبى البيع'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
        ['ITM-S', 'صنف حالة', 'صناعى', 'بسكويت'],
      ]),
      'تعريف الاصناف'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم المستخدم', 'الصلاحيات'],
        ['admin', 'الكل'],
      ]),
      'تعريف المستخدمين'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
        ['B-1', 'C-1', '2026-12-01', '105', 0, 100],
      ]),
      'VF05N (2)'
    );
    // Zsales_Price uses '105' (no leading zeros) to verify code normalization against '00105'
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
        ['2026-12-01', 'C-1', 'ITM-S', '105', 10, 0, 100],
        ['2026-12-01', 'C-1', 'ITM-S', '106', 12, 0, 120],
        ['2026-12-01', 'C-1', 'ITM-S', '107', 20, 0, 200],
        ['2026-12-01', 'C-1', 'ITM-S', '108', 30, 0, 300],
        ['2026-12-01', 'C-1', 'ITM-S', '109', 15, 0, 150],
        ['2026-12-01', 'C-1', 'ITM-S', '110', 18, 0, 180],
        ['2026-12-01', 'C-1', 'ITM-S', '999', 25, 0, 250],
        ['2026-12-01', 'C-2', 'ITM-S', '201', 7, 0, 70],
      ]),
      'Zsales_Price (2)'
    );
    XLSX.utils.book_append_sheet(
      g74Wb,
      XLSX.utils.aoa_to_sheet([
        ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
        ['التوريد المباشر', 'مندوب مبيعات', '107', 'خالد إبراهيم', 'بسكويت', 0],
        ['التوريد المباشر', 'مندوب مبيعات', '108', 'أحمد حسن - عقود', 'بسكويت', 0],
        ['التوريد المباشر', 'مندوب مبيعات', '109', 'يوسف فارغ', 'بسكويت', 0],
        ['التوريد المباشر', 'مندوب مبيعات', '999', 'غير مدرج', 'بسكويت', 0],
      ]),
      'اهداف الفئات'
    );

    const g74Report = validateExcelBuffer(
      XLSX.write(g74Wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group74_RepStatus_FailClosed.xlsx'
    );
    assert.equal(g74Report.canCommit, true, `Group 74 errors: ${JSON.stringify(g74Report.errors)}`);
    commitValidatedImport(g74Db, g74Report.validationToken, { id: 1, fullName: 'مدير النظام' });

    // Verify stored rep_status values in DB
    const storedStatuses = g74Db
      .prepare(`SELECT rep_code, rep_status FROM sales_reps ORDER BY rep_code`)
      .all() as Array<{ rep_code: string; rep_status: string | null }>;
    const statusByCode = new Map(storedStatuses.map((r) => [r.rep_code, r.rep_status]));
    assert.equal(statusByCode.get('00105'), 'نشط');
    assert.equal(statusByCode.get('106'), 'نشط');
    assert.equal(statusByCode.get('107'), 'غير نشط');
    assert.equal(statusByCode.get('108'), 'غير نشط');
    assert.equal(statusByCode.get('109'), '');
    assert.equal(statusByCode.get('110'), 'موقوف');

    const g74Comp = createCompetition(
      g74Db,
      { id: 1 },
      {
        name: 'مسابقة تصفية حالة المندوب 74',
        items: [{ itemCode: 'ITM-S', itemName: 'صنف حالة', equivalentFactor: 1, itemGroup: 1 }],
      }
    );

    const g74Direct = getCompetitionAnalytics(g74Db, adminUser, g74Comp.id, { sector: 'التوريد المباشر' });
    const g74DirectReps = g74Direct.participants
      .filter((p) => p.roleKind === 'sales_rep')
      .sort((a, b) => a.employeeCode.localeCompare(b.employeeCode));
    assert.deepEqual(
      g74DirectReps.map((p) => p.employeeCode),
      ['00105', '106'],
      'Only active reps (نشط) may appear; inactive, - عقود, blank, unknown, and unlisted reps must be excluded'
    );
    assert.equal(
      g74DirectReps.find((p) => p.employeeCode === '00105')?.soldStandardQty,
      10,
      'Leading-zero code 00105 must match Zsales_Price rep 105'
    );
    assert.equal(
      g74DirectReps.find((p) => p.employeeCode === '106')?.soldStandardQty,
      12
    );
    // Historical sector total preserved intact: 10+12+20+30+15+18+25 = 130
    assert.equal(g74Direct.summary.totalStandardSoldQty, 130, 'Historical Direct Supply sector total must remain intact');
    assert.equal(g74Direct.attributionDiagnostics?.invariantOk, true);
    assert.equal(g74Direct.attributionDiagnostics?.inactiveRepCount, 2, '107 and 108 counted as inactive');
    assert.equal(g74Direct.attributionDiagnostics?.unknownRepStatusCount, 2, '109 (blank) and 110 (موقوف) counted as unknown status');
    assert.equal(g74Direct.attributionDiagnostics?.unlistedRepCount, 1, '999 counted as unlisted');
    assert.equal(g74Direct.attributionDiagnostics?.excludedRepCount, 5);

    // RLS check: Central Supply manager sees only rep 201 and zero Direct Supply excluded counters
    const g74Central = getCompetitionAnalytics(g74Db, centralMgr, g74Comp.id, { sector: 'ALL' });
    assert.deepEqual(
      g74Central.participants.filter((p) => p.roleKind === 'sales_rep').map((p) => p.employeeCode),
      ['201']
    );
    assert.equal(g74Central.summary.totalStandardSoldQty, 7);
    assert.equal(g74Central.attributionDiagnostics?.excludedRepCount, 0);

    g74Db.close();
  }

  // Group 75: Re-import status update + final Fail-Closed gate for the 7 reported inactive rep codes
  // (101572, 101325, 101172, 101069, 101377, 101694, 101316) even with saved targets, category_targets,
  // leading-zero duplicate codes, and historical sales + Direct Supply reconciliation check + unified rounded KPI ratio.
  {
    const g75Db = initDatabase(':memory:');
    g75Db
      .prepare(
        `INSERT INTO users (id, username, full_name, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (1, 'admin', 'مدير النظام', 'admin', '[]', 'x', 0, 1, '2026-12-01T00:00:00.000Z')`
      )
      .run();
    const adminUser = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: null,
      role: 'admin' as const,
      allowedSectors: ['ALL'],
      mustChangePassword: false,
      isActive: true,
      createdAt: '2026-12-01T00:00:00.000Z',
    };

    const reportedInactive = [
      { code: '101572', legacyCode: '0101572', name: 'إبراهيم سالم', qty: 10 },
      { code: '101325', legacyCode: '101325', name: 'أحمد عاطف', qty: 12 },
      { code: '101172', legacyCode: '101172', name: 'طارق الكرداسي', qty: 14 },
      { code: '101069', legacyCode: '101069', name: 'محمد عبدالمحسن', qty: 16 },
      { code: '101377', legacyCode: '101377', name: 'محمد عمر', qty: 18 },
      { code: '101694', legacyCode: '101694', name: 'محمد مجدي', qty: 20 },
      { code: '101316', legacyCode: '101316', name: 'يوسف عصام', qty: 22 },
    ];

    const buildG75Workbook = (statusVal: string, useLegacyCodes: boolean) => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['كود القطاع', 'اسم القطاع'],
          ['DS', 'التوريد المباشر'],
        ]),
        'القطاعات'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['القطاع', 'الهدف'],
          ['التوريد المباشر', 2800],
        ]),
        'أهداف القطاعات'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['كود السلسلة', 'اسم السلسلة', 'الإدارة', 'القطاع', 'اسم المشرف'],
          ['C-MAGDY', 'سلسلة مجدي', 'إدارة مباشر', 'التوريد المباشر', 'محمد مجدي'],
          ['C-ABDEL', 'سلسلة عبدالمحسن', 'إدارة مباشر', 'التوريد المباشر', 'محمد عبدالمحسن'],
          ['C-SHARED', 'سلسلة مشتركة', 'إدارة مباشر', 'التوريد المباشر', 'محمد مجدي'],
        ]),
        'تعريف الادارات والقطاعات'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['كود الفرع', 'اسم الفرع', 'كود الادارة', 'اسم الادارة', 'القطاع', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'هدف الفرع'],
          ['B-1', 'فرع مجدي', 'C-MAGDY', 'سلسلة مجدي', 'التوريد المباشر', '101800', 'مندوب نشط 1', 'محمد مجدي', 0],
          ['B-2', 'فرع عبدالمحسن', 'C-ABDEL', 'سلسلة عبدالمحسن', 'التوريد المباشر', '101801', 'مندوب نشط 2', 'محمد عبدالمحسن', 0],
          ['B-3', 'فرع مشترك أ', 'C-SHARED', 'سلسلة مشتركة', 'التوريد المباشر', '101800', 'مندوب نشط 1', 'محمد مجدي', 0],
          ['B-4', 'فرع مشترك ب', 'C-SHARED', 'سلسلة مشتركة', 'التوريد المباشر', '101801', 'مندوب نشط 2', 'محمد عبدالمحسن', 0],
        ]),
        'تعريف الفروع و الاهداف'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['كود المندوب', 'اسم المندوب', 'اسم القطاع', 'حالة المندوب'],
          ...reportedInactive.map((r) => [
            useLegacyCodes ? r.legacyCode : r.code,
            r.name,
            'التوريد المباشر',
            statusVal,
          ]),
          ['101800', 'مندوب نشط 1', 'التوريد المباشر', 'نشط'],
          ['101801', 'مندوب نشط 2', 'التوريد المباشر', 'نشط'],
        ]),
        'تعريف مندوبى البيع'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['كود الصنف', 'الصنف', 'التصنيف A', 'تصنيف السلاسل'],
          ['ITM-G1', 'صنف صناعي', 'صناعى', 'بسكويت'],
          ['ITM-G2', 'صنف تجاري', 'تجارى', 'كيك'],
        ]),
        'تعريف الاصناف'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['اسم المستخدم', 'الصلاحيات'],
          ['admin', 'الكل'],
        ]),
        'تعريف المستخدمين'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['Sold-to Party', 'Payer', 'Billing Date', 'Sales Employee Code', 'New Total Tax', 'New Growth Value BD&T'],
          ['B-1', 'C-MAGDY', '2026-12-01', '101800', 0, 100],
        ]),
        'VF05N (2)'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['Billing Dt.', 'Customer', 'Material', 'Sales Emp.', 'Qty', 'Total Tax', 'New Growth Value BD&T'],
          ...reportedInactive.map((r) => ['2026-12-01', 'C-MAGDY', 'ITM-G1', r.code, r.qty, 0, r.qty * 10]),
          ['2026-12-01', 'C-MAGDY', 'ITM-G1', '101800', 100, 0, 1000],
          ['2026-12-01', 'C-ABDEL', 'ITM-G2', '101801', 200, 0, 2000],
          ['2026-12-01', 'C-SHARED', 'ITM-G1', '101800', 50, 0, 500],
        ]),
        'Zsales_Price (2)'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([
          ['اسم القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف'],
          ['التوريد المباشر', 'مشرف قطاع', 'SUP-1', 'محمد مجدي', 'بسكويت', 0],
          ['التوريد المباشر', 'مشرف قطاع', 'SUP-2', 'محمد عبدالمحسن', 'كيك', 0],
          ['التوريد المباشر', 'مدير قطاع', 'MGR-1', 'حازم السيد', 'بسكويت', 0],
          ['التوريد المباشر', 'مدير قطاع', 'MGR-2', 'محمد فؤاد', 'كيك', 0],
          ...reportedInactive.map((r) => ['التوريد المباشر', 'مندوب مبيعات', r.code, r.name, 'بسكويت', 0]),
        ]),
        'اهداف الفئات'
      );
      return wb;
    };

    // Import 1: all 7 reps initially active (with legacy leading zero '0101572')
    const rep1 = validateExcelBuffer(
      XLSX.write(buildG75Workbook('نشط', true), { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group75_Batch1_Active.xlsx',
      [],
      g75Db
    );
    assert.equal(rep1.canCommit, true, `Group 75 batch 1 errors: ${JSON.stringify(rep1.errors)}`);
    commitValidatedImport(g75Db, rep1.validationToken, { id: 1, fullName: 'مدير النظام' });

    const g75Comp = createCompetition(
      g75Db,
      { id: 1 },
      {
        name: 'مسابقة التحقق من استبعاد غير النشطين 75',
        items: [
          { itemCode: 'ITM-G1', itemName: 'صنف صناعي', equivalentFactor: 1, itemGroup: 1 },
          { itemCode: 'ITM-G2', itemName: 'صنف تجاري', equivalentFactor: 1, itemGroup: 2 },
        ],
      }
    );

    // Save explicit competition targets for ALL 7 reps (including legacy REP::101572 format)
    saveCompetitionTargets(
      g75Db,
      g75Comp.id,
      reportedInactive.map((r) => ({
        participantKey: `REP::التوريد المباشر::${r.code}`,
        targetQty: 500,
        industrialTargetQty: 300,
        commercialTargetQty: 200,
      }))
    );

    // Import 2: update all 7 reps to 'غير نشط' (with normalized '101572' code)
    const rep2 = validateExcelBuffer(
      XLSX.write(buildG75Workbook('غير نشط', false), { type: 'buffer', bookType: 'xlsx' }) as Buffer,
      'Group75_Batch2_Inactive.xlsx',
      ['2026-12'],
      g75Db
    );
    assert.equal(rep2.canCommit, true, `Group 75 batch 2 errors: ${JSON.stringify(rep2.errors)}`);
    commitValidatedImport(g75Db, rep2.validationToken, { id: 1, fullName: 'مدير النظام' });

    // Confirm zero duplicate leading-zero rows in sales_reps after re-import
    const activeBatchRow = g75Db
      .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
      .get() as { id: number };
    const dup101572 = g75Db
      .prepare(`SELECT rep_code, rep_status FROM sales_reps WHERE batch_id = ? AND ltrim(rep_code, '0') = '101572'`)
      .all(activeBatchRow.id) as Array<{ rep_code: string; rep_status: string | null }>;
    assert.equal(dup101572.length, 1, '0101572 and 101572 must collapse into a single row on re-import');
    assert.equal(dup101572[0].rep_status, 'غير نشط');

    const g75Res = getCompetitionAnalytics(g75Db, adminUser, g75Comp.id, { sector: 'التوريد المباشر' });
    const g75RepCodes = g75Res.participants
      .filter((p) => p.roleKind === 'sales_rep')
      .map((p) => p.employeeCode)
      .sort();
    assert.deepEqual(
      g75RepCodes,
      ['101800', '101801'],
      'All 7 reported inactive reps MUST be excluded even with saved targets, category_targets, and prior active batch'
    );
    assert.equal(g75Res.summary.totalTeamMembers, g75Res.participants.length, 'Participant count matches filtered list');
    // Historical sector total preserved intact: (10+12+14+16+18+20+22) + 100 + 200 + 50 = 462
    assert.equal(g75Res.summary.totalStandardSoldQty, 462, 'Historical Direct Supply total remains intact');
    assert.equal(g75Res.attributionDiagnostics?.inactiveRepCount, 7);

    // Direct Supply supervisors (`محمد مجدي` & `محمد عبدالمحسن`) remain present as supervisors (not wiped by sales_rep status gate)
    const dsSupNames = g75Res.participants
      .filter((p) => p.roleKind === 'supervisor')
      .map((p) => p.employeeName)
      .sort();
    assert.equal(dsSupNames.includes('محمد مجدي'), true);
    assert.equal(dsSupNames.includes('محمد عبدالمحسن'), true);

    // Verify Direct Supply reconciliation check logs exact match/mismatch and shared chain amount
    const recon = g75Res.attributionDiagnostics?.directSupplyReconciliation;
    assert.ok(recon, 'directSupplyReconciliation must be populated for Direct Supply');
    console.log('[Group 75 Direct Supply Reconciliation]', JSON.stringify(recon));
    assert.equal(recon!.sectorTotalQty, 462);
    assert.equal(recon!.supervisorSumQty, 412, '10+12+14+16+18+20+22+100 (C-MAGDY) + 200 (C-ABDEL) = 412');
    assert.equal(recon!.sharedStandardQty, 50, 'Shared chain C-SHARED = 50');
    assert.equal(recon!.supervisorDiffQty, 50, 'Exact diff between sector total and supervisor rows = shared chain (50)');
    assert.equal(recon!.supervisorsMatchSectorTotal, false);
    assert.equal(recon!.sectorManagerSumQty, 462, 'حازم السيد (صناعي) + محمد فؤاد (تجاري) = 462');
    assert.equal(recon!.sectorManagersMatchSectorTotal, true);

    // Unified rounded KPI ratio consistency (e.g. 2,081.5 / 2,800 displayed as 2,082 / 2,800 -> 74.4%)
    const unifiedPct = calculateQtyAchievementPct(Math.round(2081.5), Math.round(2800));
    assert.equal(unifiedPct, 74.36);
    assert.equal(unifiedPct!.toFixed(1), '74.4');

    g75Db.close();
  }

  // ------------------------------------------------------------------
  // 76. Manual Rep Target Period Scoping (Single Month + Legacy Empty Row)
  // ------------------------------------------------------------------
  {
    const g76Db = initDatabase(':memory:');
    const g76Admin: UserProfile = {
      id: 1,
      username: 'admin',
      fullName: 'مدير النظام',
      email: 'admin@test.local',
      role: 'admin',
      allowedSectors: ['ALL'],
      isActive: true,
      createdAt: '2026-12-24T00:00:00Z',
    };
    const nowIso = '2026-12-24T00:00:00Z';
    const b76Id = Number(
      g76Db
        .prepare(
          `INSERT INTO import_batches (batch_uuid, filename, imported_by_name, status, created_at)
           VALUES ('b76-uuid', 'g76.xlsx', 'admin', 'active', ?)`
        )
        .run(nowIso).lastInsertRowid
    );
    g76Db
      .prepare(
        `INSERT INTO sales_reps (batch_id, rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status)
         VALUES (?, '101179', 'مندوب تجريبي', 'التوريد المباشر', 'محمد مجدي', 1000, 'نشط')`
      )
      .run(b76Id);
    // Simulate legacy empty period_key row previously hydrated from Supabase
    g76Db
      .prepare(
        `INSERT INTO rep_manual_targets (rep_code, period_key, rep_name, sector_name, target_value, updated_at)
         VALUES ('101179', '', 'مندوب تجريبي', 'التوريد المباشر', 50000, ?)`
      )
      .run(nowIso);

    const putRes = handlePutRepManualTargets(
      { db: g76Db, user: g76Admin },
      {
        targets: [{ repCode: '101179', repName: 'مندوب تجريبي', sectorName: 'التوريد المباشر', targetValue: 75000 }],
        startDate: '2026-12-01',
        endDate: '2026-12-31',
      }
    );
    assert.deepEqual(putRes, { success: true, savedCodes: ['101179'], periodKey: '2026-12' });

    const capturedUpserts: Array<{ rows: Array<Record<string, unknown>>; opts: Record<string, unknown> }> = [];
    const mockSb76 = {
      from(table: string) {
        assert.equal(table, 'rep_manual_targets');
        return {
          async upsert(rows: Array<Record<string, unknown>>, opts: Record<string, unknown>) {
            capturedUpserts.push({ rows, opts });
            return { error: null };
          },
        };
      },
    };
    try {
      __setSupabaseClientForTest(mockSb76 as never);
      await supabaseUpsertRepManualTargetsFromDb(g76Db, putRes.savedCodes, putRes.periodKey);
      assert.equal(capturedUpserts.length, 1);
      assert.equal(capturedUpserts[0].rows.length, 1, 'Must sync ONLY the explicit period_key row, ignoring legacy empty row');
      assert.equal(capturedUpserts[0].rows[0].rep_code, '101179');
      assert.equal(capturedUpserts[0].rows[0].period_key, '2026-12');
      assert.equal(capturedUpserts[0].rows[0].target_value, 75000);
      assert.deepEqual(capturedUpserts[0].opts, { onConflict: 'rep_code,period_key' });

      // Calling without explicit periodKey must still fail closed on legacy empty-period row
      await assert.rejects(
        () => supabaseUpsertRepManualTargetsFromDb(g76Db, putRes.savedCodes),
        /period_key/
      );
      // Multi-month range must be rejected cleanly
      assert.throws(
        () =>
          handlePutRepManualTargets(
            { db: g76Db, user: g76Admin },
            {
              targets: [{ repCode: '101179', repName: 'مندوب تجريبي', sectorName: 'التوريد المباشر', targetValue: 80000 }],
              startDate: '2026-11-01',
              endDate: '2026-12-31',
            }
          ),
        /YYYY-MM/
      );
    } finally {
      __setSupabaseClientForTest(null);
      g76Db.close();
    }
  }

  console.log('All Sales BI Engine tests PASSED (76/76 assertion groups verified).');
}

runTests();
runAsyncReliabilityTests().catch((err) => {
  console.error('Async reliability tests FAILED:', err);
  process.exit(1);
});




