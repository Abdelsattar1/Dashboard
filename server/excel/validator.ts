import type Database from 'better-sqlite3';
import type * as XLSXModule from 'xlsx';
import type {
  ComprehensiveAuditReport,
  ImportPeriodSummary,
  ImportValidationReport,
  SheetCheckSummary,
  SourceMismatchBillingTypeRow,
  SourceMismatchBreakdown,
  SourceMismatchDocSample,
  SourceMismatchEntityRow,
  SourceMismatchSectorRow,
  UserRole,
  ValidationIssue,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  REQUIRED_SHEETS,
  XLSX,
  canonicalCompareCode,
  canonicalizeSectorName,
  extractBillingMonthAndDate,
  extractMonthKey,
  extractSheetTable,
  findColumnHeader,
  findPeriodColumnHeader,
  findSheetByName,
  normalizeArabic,
  normalizeCode,
  normalizeHeader,
  parseNumericValue,
  parseSalesPeriodFromCell,
  readCellAsCode,
  readCellAsDate,
  readCellAsNumber,
  readCellAsText,
  type ParsedSheetTable,
} from './sheet-utils.ts';
import {
  createPeriodHistoryIndex,
  loadEntityPeriodIndex,
  type EntityPeriodHistoryEntry,
} from './period-history.ts';
import { assignSalesDeltaMetadata } from './delta-hash.ts';
import {
  computeComprehensiveAuditReport,
  type AuditCategoryTarget,
  type AuditChainEntry,
  type AuditCompItem,
  type AuditEffBranch,
  type AuditEffRep,
  type AuditItemDef,
} from './comprehensive-audit.ts';
import {
  pruneExpiredStages,
  saveStagedImport,
  type ParsedSalesRow,
} from './staging-store.ts';
import { normalizeRepStatus } from '../../src/utils/supervisor-rules.ts';

export function validateExcelBuffer(
  buffer: Uint8Array | ArrayBuffer,
  filename: string,
  existingPeriods: string[] = [],
  db?: Database.Database
): ImportValidationReport {
  pruneExpiredStages(db);

  const errors: ValidationIssue[] = [];
  const warnings: ValidationIssue[] = [];
  const sheetsSummary: SheetCheckSummary[] = [];

  let wb: XLSXModule.WorkBook;
  try {
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    wb = XLSX.read(bytes, { type: 'array', cellDates: false });
  } catch (err) {
    const token = globalThis.crypto.randomUUID();
    const msg = err instanceof Error ? err.message : 'ملف Excel غير صالح';
    errors.push({
      severity: 'error',
      sheet: 'المصنف',
      code: 'INVALID_WORKBOOK',
      message: `تعذر قراءة ملف Excel: ${msg}`,
    });
    return {
      validationToken: token,
      filename,
      valid: false,
      canCommit: false,
      errors,
      warnings,
      sheets: [],
      comparison: {
        vf05n: { count: 0, salesTotal: 0, netSalesTotal: 0, taxTotal: 0, returnCount: 0 },
        zsales: { count: 0, salesTotal: 0, netSalesTotal: 0, taxTotal: 0, returnCount: 0 },
        salesDifference: 0,
        netSalesDifference: 0,
        taxDifference: 0,
        isMatched: false,
      },
      periodsDetected: [],
      linkStats: {
        vf05nTotalRows: 0,
        vf05nSectorLinkedRows: 0,
        vf05nSectorUnlinkedRows: 0,
        vf05nBranchLinkedRows: 0,
        vf05nBranchUnlinkedRows: 0,
        unlinkedBranchCodes: [],
        unlinkedSectorCodes: [],
      },
      targetsSummary: {
        sectors: [],
        totalSectorTargets: 0,
        directBranchesTargetTotal: 0,
        directBranchCount: 0,
      },
      usersFound: [],
    };
  }

  // 1. Check presence of all 9 required sheets
  const sheetTables = new Map<string, ParsedSheetTable>();
  const sheetHints: Record<string, string[]> = {
    'VF05N (2)': ['New Growth Value BD&T', 'New Net Value BT', 'New Total Tax', 'Payer', 'Sold-to Party', 'Billing Date', 'Material', 'الفترة', 'الشهر', 'Period', 'Month'],
    'Zsales_Price (2)': ['New Growth Value BD&T', 'Net Value Without TA', 'Total Tax', 'Customer', 'Sales Emp.', 'Material', 'Billing Dt.', 'Billing Date', 'الفترة', 'الشهر', 'Period', 'Month'],
    'القطاعات': ['القطاع', 'اسم القطاع', 'Sector'],
    'اهداف القطاعات': ['القطاع', 'الهدف', 'المستهدف', 'Target'],
    'تعريف المستخدمين': ['اسم المستخدم', 'المستخدم', 'الصلاحية', 'القطاع', 'القطاعات'],
    'تعريف الفروع و الاهداف': ['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف', 'الهدف', 'الفرع'],
    'تعريف الادارات والقطاعات': ['كود السلسلة', 'السلسلة', 'اسم السلسلة', 'الادارة', 'القطاع', 'اسم المشرف'],
    'تعريف مندوبى البيع': ['كود المندوب', 'اسم المندوب', 'المندوب'],
    'تعريف الاصناف': ['كود الصنف', 'اسم الصنف', 'Material', 'الصنف'],
  };

  for (const reqSheet of REQUIRED_SHEETS) {
    const found = findSheetByName(wb, reqSheet);
    if (!found) {
      errors.push({
        severity: 'error',
        sheet: reqSheet,
        code: 'MISSING_SHEET',
        message: `ورقة العمل المطلوبة "${reqSheet}" غير موجودة في الملف.`,
      });
      sheetsSummary.push({
        sheetName: reqSheet,
        found: false,
        rowCount: 0,
        detectedColumns: [],
        missingColumns: [],
      });
    } else {
      if (found.actualName !== reqSheet) {
        warnings.push({
          severity: 'warning',
          sheet: reqSheet,
          code: 'SHEET_NAME_WHITESPACE',
          message: `تم العثور على الورقة باسم "${found.actualName}" ومطابقتها مع "${reqSheet}".`,
        });
      }
      const table = extractSheetTable(found.ws, sheetHints[reqSheet] ?? []);
      sheetTables.set(reqSheet, table);
      sheetsSummary.push({
        sheetName: reqSheet,
        found: true,
        rowCount: table.rows.length,
        detectedColumns: table.headers,
        missingColumns: [],
      });
    }
  }

  // Helper to update missingColumns on sheetsSummary
  const markMissingCols = (sheetName: string, missing: string[]) => {
    const item = sheetsSummary.find((s) => s.sheetName === sheetName);
    if (item) {
      item.missingColumns.push(...missing);
    }
  };

  // 2. Parse reference tables first (Sectors, Sector Targets, Chains/Departments, Branches, Reps, Items, Users)
  const sectorTargetMap = new Map<string, number>();
  const sectorsList: Array<{ sectorCode: string; sectorName: string; monthlyTarget: number; isOriginal: number }> = [];

  const sectorsTable = sheetTables.get('القطاعات');
  if (sectorsTable) {
    const colSector = findColumnHeader(sectorsTable.headers, ['القطاع', 'اسم القطاع', 'Sector', 'Sector Name']);
    const colCode = findColumnHeader(sectorsTable.headers, ['كود القطاع', 'Sector Code', 'الكود']);
    if (!colSector) {
      markMissingCols('القطاعات', ['القطاع']);
      errors.push({
        severity: 'error',
        sheet: 'القطاعات',
        code: 'MISSING_COLUMN',
        message: 'عمود "القطاع" مفقود في ورقة القطاعات.',
      });
    } else {
      const seen = new Set<string>();
      for (const row of sectorsTable.rows) {
        const name = canonicalizeSectorName(readCellAsText(row[colSector]));
        if (!name) continue;
        if (seen.has(name)) {
          warnings.push({
            severity: 'warning',
            sheet: 'القطاعات',
            code: 'DUPLICATE_SECTOR',
            message: `تكرار اسم القطاع "${name}" في ورقة القطاعات.`,
          });
          continue;
        }
        seen.add(name);
        const code = colCode ? readCellAsCode(row[colCode]) || name : name;
        const isOrig = ORIGINAL_SECTORS.includes(name as (typeof ORIGINAL_SECTORS)[number]) ? 1 : 0;
        sectorsList.push({ sectorCode: code, sectorName: name, monthlyTarget: 0, isOriginal: isOrig });
      }
    }
  }

  const sectorTargetsTable = sheetTables.get('اهداف القطاعات');
  const explicitSectorPeriodTargetMap = new Map<string, { sectorName: string; periodKey: string; monthlyTarget: number }>();
  let sectorTargetMissingPeriodCount = 0;
  if (sectorTargetsTable) {
    const colSector = findColumnHeader(sectorTargetsTable.headers, ['القطاع', 'اسم القطاع', 'Sector']);
    const colTarget = findColumnHeader(sectorTargetsTable.headers, ['الهدف', 'المستهدف', 'الهدف الشهري', 'Target', 'Monthly Target']);
    const colTargetPeriod = findPeriodColumnHeader(sectorTargetsTable.headers, [colSector, colTarget]);
    const missing: string[] = [];
    if (!colSector) missing.push('القطاع');
    if (!colTarget) missing.push('الهدف');
    if (missing.length > 0) {
      markMissingCols('اهداف القطاعات', missing);
      errors.push({
        severity: 'error',
        sheet: 'اهداف القطاعات',
        code: 'MISSING_COLUMN',
        message: `أعمدة مطلوبة مفقودة في ورقة اهداف القطاعات: ${missing.join('، ')}`,
      });
    } else if (colSector && colTarget) {
      for (const row of sectorTargetsTable.rows) {
        const sName = canonicalizeSectorName(readCellAsText(row[colSector]));
        if (!sName) continue;
        const tVal = readCellAsNumber(row[colTarget]);
        if (tVal === null) {
          errors.push({
            severity: 'error',
            sheet: 'اهداف القطاعات',
            code: 'INVALID_NUMBER',
            message: `قيمة هدف غير رقمية للقطاع "${sName}".`,
          });
        } else {
          const pKey = colTargetPeriod ? parseSalesPeriodFromCell(row[colTargetPeriod]) : '';
          if (pKey && /^\d{4}-\d{2}$/.test(pKey)) {
            explicitSectorPeriodTargetMap.set(`${sName}::${pKey}`, {
              sectorName: sName,
              periodKey: pKey,
              monthlyTarget: tVal,
            });
            sectorTargetMap.set(sName, tVal);
          } else {
            sectorTargetMissingPeriodCount += 1;
            sectorTargetMap.set(sName, tVal);
          }
        }
      }
    }
  }

  // Merge targets into sectorsList (ensure all 4 original sectors exist if present in targets)
  for (const [sName, target] of sectorTargetMap.entries()) {
    const existing = sectorsList.find((s) => s.sectorName === sName);
    if (existing) {
      existing.monthlyTarget = target;
    } else {
      const isOrig = ORIGINAL_SECTORS.includes(sName as (typeof ORIGINAL_SECTORS)[number]) ? 1 : 0;
      sectorsList.push({ sectorCode: sName, sectorName: sName, monthlyTarget: target, isOriginal: isOrig });
    }
  }

  // Shared helper to detect optional Period & Effective-Date columns on master sheets
  const findPeriodEffectiveColumns = (headers: string[]) => ({
    colPeriod: findPeriodColumnHeader(headers),
    colEffectiveFrom: findColumnHeader(headers, [
      'تاريخ السريان',
      'سريان من',
      'من تاريخ',
      'بداية السريان',
      'تاريخ التحويل',
      'تاريخ التفعيل',
      'Effective Date',
      'Effective From',
      'Valid From',
      'Start Date',
      'From Date',
    ]),
    colEffectiveTo: findColumnHeader(headers, [
      'إلى تاريخ',
      'الى تاريخ',
      'نهاية السريان',
      'سريان حتى',
      'حتى تاريخ',
      'Effective To',
      'Valid To',
      'End Date',
      'To Date',
    ]),
  });

  const extractPeriodEffectiveRange = (
    row: Record<string, XLSXModule.CellObject | undefined>,
    cols: ReturnType<typeof findPeriodEffectiveColumns>
  ): { periodKey: string; effectiveFrom: string; effectiveTo: string } => {
    let periodKey = cols.colPeriod ? parseSalesPeriodFromCell(row[cols.colPeriod]) : '';
    let effectiveFrom = cols.colEffectiveFrom ? readCellAsDate(row[cols.colEffectiveFrom]).trim() : '';
    if (effectiveFrom && !/^\d{4}-\d{2}-\d{2}$/.test(effectiveFrom)) {
      const pFrom = parseSalesPeriodFromCell(row[cols.colEffectiveFrom!]);
      effectiveFrom = pFrom ? `${pFrom}-01` : '';
    }
    let effectiveTo = cols.colEffectiveTo ? readCellAsDate(row[cols.colEffectiveTo]).trim() : '';
    if (effectiveTo && !/^\d{4}-\d{2}-\d{2}$/.test(effectiveTo)) {
      const pTo = parseSalesPeriodFromCell(row[cols.colEffectiveTo!]);
      effectiveTo = pTo ? `${pTo}-31` : '';
    }
    if (!periodKey && effectiveFrom) {
      const mk = extractMonthKey(effectiveFrom);
      if (mk !== 'UNSPECIFIED') periodKey = mk;
    }
    return { periodKey, effectiveFrom, effectiveTo };
  };

  const periodHistoryEntries: EntityPeriodHistoryEntry[] = [];

  // Parse Chains & Departments (`تعريف الادارات والقطاعات`)
  type ChainEntry = {
    chainCode: string;
    chainName: string;
    departmentName: string;
    sectorName: string;
    supervisorName: string;
    hasExplicitDept?: boolean;
  };
  const chainMap = new Map<string, ChainEntry>();
  const chainTrimmedMap = new Map<string, ChainEntry>();
  const chainByNameMap = new Map<string, ChainEntry>();
  const chainsList: ChainEntry[] = [];
  const chainsTable = sheetTables.get('تعريف الادارات والقطاعات');
  if (chainsTable) {
    const colCode = findColumnHeader(chainsTable.headers, ['كود السلسلة', 'كود العميل', 'Payer', 'Chain Code']);
    const rawColChain = findColumnHeader(chainsTable.headers, ['السلسلة', 'اسم السلسلة', 'Chain Name', 'Name of Payer']);
    const colChain = rawColChain && rawColChain !== colCode ? rawColChain : null;
    const colDept = findColumnHeader(chainsTable.headers, ['الادارة', 'الإدارة', 'Department', 'القناة']);
    const colSector = findColumnHeader(chainsTable.headers, ['القطاع', 'اسم القطاع', 'Sector']);
    const colSup = findColumnHeader(chainsTable.headers, ['اسم المشرف', 'المشرف', 'مدير المنطقة', 'Supervisor', 'مشرف']);
    const periodCols = findPeriodEffectiveColumns(chainsTable.headers);
    const hasPeriodCols = Boolean(periodCols.colPeriod || periodCols.colEffectiveFrom);

    const missing: string[] = [];
    if (!colCode) missing.push('كود السلسلة');
    if (!colSector) missing.push('القطاع');
    if (missing.length > 0) {
      markMissingCols('تعريف الادارات والقطاعات', missing);
      errors.push({
        severity: 'error',
        sheet: 'تعريف الادارات والقطاعات',
        code: 'MISSING_COLUMN',
        message: `أعمدة مطلوبة مفقودة في ورقة تعريف الادارات والقطاعات: ${missing.join('، ')}`,
      });
    } else if (colCode && colSector) {
      const dupes: string[] = [];
      const seenChainRowKeys = new Set<string>();
      const latestOrderByChain = new Map<string, string>();
      for (const row of chainsTable.rows) {
        const code = readCellAsCode(row[colCode]);
        const sector = canonicalizeSectorName(readCellAsText(row[colSector]));
        const chainName = colChain ? readCellAsText(row[colChain]) : code;
        const deptName = colDept ? readCellAsText(row[colDept]) : '';
        const supervisorName = colSup ? readCellAsText(row[colSup]) : '';
        const { periodKey, effectiveFrom, effectiveTo } = extractPeriodEffectiveRange(row, periodCols);
        if (!code) {
          warnings.push({
            severity: 'warning',
            sheet: 'تعريف الادارات والقطاعات',
            code: 'MISSING_CHAIN_CODE',
            message: 'يوجد صف بدون كود سلسلة في ورقة تعريف الادارات والقطاعات.',
          });
          continue;
        }
        const rowUniqKey = `${canonicalCompareCode(code)}::${periodKey}::${effectiveFrom}::${effectiveTo}`;
        if (hasPeriodCols ? seenChainRowKeys.has(rowUniqKey) : chainMap.has(code)) {
          dupes.push(code);
          continue;
        }
        seenChainRowKeys.add(rowUniqKey);

        const resolvedDept = deptName || supervisorName || sector;
        const entry: ChainEntry = {
          chainCode: code,
          chainName: chainName || code,
          departmentName: resolvedDept,
          sectorName: sector,
          supervisorName,
          hasExplicitDept: colDept ? Boolean(deptName.trim()) : true,
        };

        const isExplicit = Boolean(periodKey || effectiveFrom);
        periodHistoryEntries.push({
          entityType: 'chain',
          entityCode: code,
          entityName: entry.chainName,
          periodKey,
          effectiveFrom,
          effectiveTo,
          sectorName: entry.sectorName,
          departmentName: entry.departmentName,
          chainCode: code,
          chainName: entry.chainName,
          supervisorName: entry.supervisorName,
          repCode: '',
          repName: '',
          monthlyTarget: 0,
          isExplicitHistory: isExplicit,
          hasExplicitDept: entry.hasExplicitDept,
        });

        const orderStamp = effectiveFrom || (periodKey ? `${periodKey}-01` : '');
        const prevStamp = latestOrderByChain.get(code) ?? '';
        if (!chainMap.has(code) || (orderStamp && orderStamp >= prevStamp)) {
          if (orderStamp) latestOrderByChain.set(code, orderStamp);
          const existingIdx = chainsList.findIndex((c) => c.chainCode === code);
          if (existingIdx >= 0) {
            chainsList[existingIdx] = entry;
          } else {
            chainsList.push(entry);
          }
          chainMap.set(code, entry);
          const trimmedCode = canonicalCompareCode(code);
          if (trimmedCode) chainTrimmedMap.set(trimmedCode, entry);
          const normName = normalizeArabic(entry.chainName);
          if (normName) chainByNameMap.set(normName, entry);
        }
      }
      if (dupes.length > 0) {
        warnings.push({
          severity: 'warning',
          sheet: 'تعريف الادارات والقطاعات',
          code: 'DUPLICATE_CHAIN_CODE',
          message: `تم اكتشاف ${dupes.length} أكواد سلاسل مكررة في تعريف الادارات والقطاعات (تم اعتماد أول سجل لكل كود).`,
          details: dupes.slice(0, 15),
        });
      }
    }
  }

  // Parse Branches & Targets (`تعريف الفروع و الاهداف`)
  type ParsedBranchDef = {
    branchCode: string;
    branchName: string;
    sectorName: string;
    branchTarget: number;
    chainCode: string;
    chainName: string;
    repCode: string;
    repName: string;
    supervisorName: string;
    periodKey: string;
  };
  const branchMap = new Map<string, ParsedBranchDef>();
  const branchTrimmedMap = new Map<string, ParsedBranchDef>();
  const branchBySectorMap = new Map<string, ParsedBranchDef>();
  const branchesList: ParsedBranchDef[] = [];
  const branchesTable = sheetTables.get('تعريف الفروع و الاهداف');
  if (branchesTable) {
    const colCode = findColumnHeader(branchesTable.headers, ['كود الفرع', 'Branch Code', 'Sold-to Party', 'Sold-To']);
    const colName = findColumnHeader(branchesTable.headers, ['اسم الفرع', 'الفرع', 'Branch Name']);
    const colTarget = findColumnHeader(branchesTable.headers, ['إجمالى الهدف', 'اجمالي الهدف', 'الهدف', 'المستهدف', 'هدف الفرع', 'Target']);
    const colSector = findColumnHeader(branchesTable.headers, ['القطاع', 'Sector']);
    const colChain = findColumnHeader(branchesTable.headers, ['كود السلسلة', 'كود الادارة', 'كود الإدارة', 'Payer', 'Chain Code']);
    const rawColChainName = findColumnHeader(branchesTable.headers, ['اسم السلسلة', 'اسم الادارة', 'اسم الإدارة', 'السلسلة', 'Chain Name', 'الادارة', 'الإدارة']);
    const colChainName = rawColChainName && rawColChainName !== colChain ? rawColChainName : null;
    const colRep = findColumnHeader(branchesTable.headers, ['كود المندوب', 'Rep Code']);
    const colRepName = findColumnHeader(branchesTable.headers, ['اسم المندوب', 'Rep Name']);
    const colSup = findColumnHeader(branchesTable.headers, ['اسم المشرف', 'المشرف', 'مدير المنطقة', 'Supervisor']);
    const periodCols = findPeriodEffectiveColumns(branchesTable.headers);

    const missing: string[] = [];
    if (!colCode) missing.push('كود الفرع');
    if (!colName) missing.push('اسم الفرع');
    if (missing.length > 0) {
      markMissingCols('تعريف الفروع و الاهداف', missing);
      errors.push({
        severity: 'error',
        sheet: 'تعريف الفروع و الاهداف',
        code: 'MISSING_COLUMN',
        message: `أعمدة مطلوبة مفقودة في ورقة تعريف الفروع و الاهداف: ${missing.join('، ')}`,
      });
    } else if (colCode && colName) {
      const dupes: string[] = [];
      const seenBranchRowKeys = new Set<string>();
      const latestOrderByBranch = new Map<string, string>();
      const sheetChainPeriodIdx = createPeriodHistoryIndex(periodHistoryEntries.filter((e) => e.entityType === 'chain'));
      for (const row of branchesTable.rows) {
        const code = readCellAsCode(row[colCode]);
        const name = readCellAsText(row[colName]);
        if (!code) continue;
        const sector = colSector ? canonicalizeSectorName(readCellAsText(row[colSector])) || 'التوريد المباشر' : 'التوريد المباشر';
        const { periodKey, effectiveFrom, effectiveTo } = extractPeriodEffectiveRange(row, periodCols);
        const canonCode = canonicalCompareCode(code);
        const rowUniqKey = `${canonCode}::${sector}::${periodKey}::${effectiveFrom}::${effectiveTo}`;
        if (seenBranchRowKeys.has(rowUniqKey)) {
          dupes.push(code);
          continue;
        }
        seenBranchRowKeys.add(rowUniqKey);

        const target = colTarget ? (readCellAsNumber(row[colTarget]) ?? 0) : 0;
        const rawChainCell = colChain ? readCellAsCode(row[colChain]) : '';
        const rawChainCode = /^[-–—]+$/.test(rawChainCell) || rawChainCell === 'غير محدد' ? '' : rawChainCell;
        const rawChainName = colChainName ? readCellAsText(row[colChainName]) : '';
        const periodChainDef = sheetChainPeriodIdx.resolve(
          'chain',
          rawChainCode || (!rawChainCode ? code : ''),
          rawChainName,
          periodKey,
          effectiveFrom,
          sector
        );
        const flatChainDef =
          (rawChainCode ? chainMap.get(rawChainCode) : undefined) ??
          (rawChainCode ? chainTrimmedMap.get(canonicalCompareCode(rawChainCode)) : undefined) ??
          (rawChainCode ? chainByNameMap.get(normalizeArabic(rawChainCode)) : undefined) ??
          (rawChainName ? chainByNameMap.get(normalizeArabic(rawChainName)) : undefined) ??
          (!rawChainCode ? (chainMap.get(code) ?? chainTrimmedMap.get(canonCode)) : undefined);
        const resolvedChainCode = periodChainDef?.chainCode || flatChainDef?.chainCode || rawChainCode || '';
        const resolvedChainName = rawChainName || (!colChainName ? (periodChainDef?.chainName || flatChainDef?.chainName || '') : '');
        // Supervisor MUST come strictly from `تعريف الفروع و الاهداف` (`اسم المشرف`) — never inferred from chain or rep
        const resolvedSupervisor = colSup ? readCellAsText(row[colSup]) : '';
        const rowPeriodStorageKey = periodKey || effectiveFrom || '';

        const entry: ParsedBranchDef = {
          branchCode: code,
          branchName: name || code,
          sectorName: sector,
          branchTarget: target,
          chainCode: resolvedChainCode,
          chainName: resolvedChainName,
          repCode: colRep ? readCellAsCode(row[colRep]) : '',
          repName: colRepName ? readCellAsText(row[colRepName]) : '',
          supervisorName: resolvedSupervisor,
          periodKey: rowPeriodStorageKey,
        };

        periodHistoryEntries.push({
          entityType: 'branch',
          entityCode: code,
          entityName: entry.branchName,
          periodKey,
          effectiveFrom,
          effectiveTo,
          sectorName: entry.sectorName,
          departmentName: periodChainDef?.departmentName || flatChainDef?.departmentName || '',
          chainCode: entry.chainCode,
          chainName: entry.chainName,
          supervisorName: entry.supervisorName,
          repCode: entry.repCode,
          repName: entry.repName,
          monthlyTarget: entry.branchTarget,
          isExplicitHistory: Boolean(periodKey || effectiveFrom),
        });

        const existingIdx = branchesList.findIndex(
          (b) =>
            canonicalCompareCode(b.branchCode) === canonCode &&
            canonicalizeSectorName(b.sectorName) === sector &&
            (b.periodKey || '') === rowPeriodStorageKey
        );
        if (existingIdx >= 0) {
          branchesList[existingIdx] = entry;
        } else {
          branchesList.push(entry);
        }

        if (canonCode) {
          branchBySectorMap.set(`${sector}::${canonCode}`, entry);
        }

        const orderStamp = effectiveFrom || (periodKey ? `${periodKey}-01` : '');
        const prevStamp = latestOrderByBranch.get(code) ?? '';
        if (!branchMap.has(code) || (orderStamp && orderStamp >= prevStamp)) {
          if (orderStamp) latestOrderByBranch.set(code, orderStamp);
          branchMap.set(code, entry);
          if (canonCode) branchTrimmedMap.set(canonCode, entry);
        }
      }
      if (dupes.length > 0) {
        warnings.push({
          severity: 'warning',
          sheet: 'تعريف الفروع و الاهداف',
          code: 'DUPLICATE_BRANCH_CODE',
          message: `تم اكتشاف ${dupes.length} أكواد فروع مكررة في تعريف الفروع و الاهداف.`,
          details: dupes.slice(0, 15),
        });
      }
    }
  }

  // Parse Sales Reps (`تعريف مندوبى البيع`)
  type ParsedRepEntry = {
    repCode: string;
    repName: string;
    sectorName: string;
    supervisorName: string;
    monthlyTarget: number;
    repStatus: string | null;
  };
  const repMap = new Map<string, ParsedRepEntry>();
  const repTrimmedMap = new Map<string, ParsedRepEntry>();
  const repsList: ParsedRepEntry[] = [];
  const repsTable = sheetTables.get('تعريف مندوبى البيع');
  if (repsTable) {
    const colCode = findColumnHeader(repsTable.headers, ['كود المندوب', 'Rep Code', 'Sales Employee', 'Sales Rep']);
    const colName = findColumnHeader(repsTable.headers, ['اسم المندوب', 'المندوب', 'Rep Name']);
    const colSector = findColumnHeader(repsTable.headers, ['اسم القطاع', 'القطاع', 'Sector']);
    const colSup = findColumnHeader(repsTable.headers, ['اسم المشرف', 'المشرف', 'مدير المنطقة', 'Supervisor', 'مشرف']);
    const colTarget = findColumnHeader(repsTable.headers, ['إجمالى الهدف', 'اجمالي الهدف', 'هدف المندوب', 'الهدف', 'المستهدف', 'Target']);
    const colStatus = findColumnHeader(repsTable.headers, [
      'حالة المندوب',
      'حاله المندوب',
      'وضع المندوب',
      'الحالة',
      'الحاله',
      'Rep Status',
      'Status',
    ]);
    const periodCols = findPeriodEffectiveColumns(repsTable.headers);
    const hasPeriodCols = Boolean(periodCols.colPeriod || periodCols.colEffectiveFrom);

    const missing: string[] = [];
    if (!colCode) missing.push('كود المندوب');
    if (!colName) missing.push('اسم المندوب');
    if (missing.length > 0) {
      markMissingCols('تعريف مندوبى البيع', missing);
      errors.push({
        severity: 'error',
        sheet: 'تعريف مندوبى البيع',
        code: 'MISSING_COLUMN',
        message: `أعمدة مطلوبة مفقودة في ورقة تعريف مندوبى البيع: ${missing.join('، ')}`,
      });
    } else if (colCode && colName) {
      const dupes: string[] = [];
      const seenRepRowKeys = new Set<string>();
      const latestOrderByRep = new Map<string, string>();
      for (const row of repsTable.rows) {
        const code = normalizeCode(readCellAsCode(row[colCode]));
        const name = readCellAsText(row[colName]).replace(/\s+/g, ' ').trim();
        if (!code) continue;
        const { periodKey, effectiveFrom, effectiveTo } = extractPeriodEffectiveRange(row, periodCols);
        const rowUniqKey = `${canonicalCompareCode(code)}::${periodKey}::${effectiveFrom}::${effectiveTo}`;
        if (hasPeriodCols ? seenRepRowKeys.has(rowUniqKey) : repMap.has(code)) {
          dupes.push(code);
          continue;
        }
        seenRepRowKeys.add(rowUniqKey);

        const rawSector = colSector ? readCellAsText(row[colSector]).replace(/\s+/g, ' ').trim() : '';
        const entry: ParsedRepEntry = {
          repCode: code,
          repName: name || code,
          sectorName: rawSector ? canonicalizeSectorName(rawSector) : '',
          supervisorName: colSup ? readCellAsText(row[colSup]).replace(/\s+/g, ' ').trim() : '',
          monthlyTarget: colTarget ? (readCellAsNumber(row[colTarget]) ?? 0) : 0,
          repStatus: colStatus ? normalizeRepStatus(readCellAsText(row[colStatus])) : null,
        };

        periodHistoryEntries.push({
          entityType: 'rep',
          entityCode: code,
          entityName: entry.repName,
          periodKey,
          effectiveFrom,
          effectiveTo,
          sectorName: entry.sectorName,
          departmentName: '',
          chainCode: '',
          chainName: '',
          supervisorName: entry.supervisorName,
          repCode: code,
          repName: entry.repName,
          monthlyTarget: entry.monthlyTarget,
          isExplicitHistory: Boolean(periodKey || effectiveFrom),
        });

        const orderStamp = effectiveFrom || (periodKey ? `${periodKey}-01` : '');
        const prevStamp = latestOrderByRep.get(code) ?? '';
        if (!repMap.has(code) || (orderStamp && orderStamp >= prevStamp)) {
          if (orderStamp) latestOrderByRep.set(code, orderStamp);
          const existingIdx = repsList.findIndex((r) => r.repCode === code);
          if (existingIdx >= 0) {
            repsList[existingIdx] = entry;
          } else {
            repsList.push(entry);
          }
          repMap.set(code, entry);
          const trimmedRepCode = canonicalCompareCode(code);
          if (trimmedRepCode) repTrimmedMap.set(trimmedRepCode, entry);
        }
      }
      if (dupes.length > 0) {
        warnings.push({
          severity: 'warning',
          sheet: 'تعريف مندوبى البيع',
          code: 'DUPLICATE_REP_CODE',
          message: `تكرار ${dupes.length} أكواد مناديب في تعريف مندوبى البيع.`,
          details: dupes.slice(0, 15),
        });
      }
    }
  }

  // Parse Optional Transfer History Sheet (`سجل نقل القطاعات` / `تحويلات القطاعات` / `تاريخ القطاعات`)
  const transferSheetNames = wb.SheetNames.filter((sName) => {
    const norm = normalizeArabic(sName);
    return (
      norm.includes('نقل القطاع') ||
      norm.includes('تحويلات القطاع') ||
      norm.includes('تحويل القطاع') ||
      norm.includes('تاريخ القطاع') ||
      norm.includes('سجل التحويلات') ||
      norm.includes('سجل الانتقال') ||
      norm.includes('تغيير القطاع') ||
      norm.includes('تغييرات القطاع') ||
      norm.includes('sector transfer') ||
      norm.includes('sector history')
    );
  });
  for (const tSheetName of transferSheetNames) {
    const ws = wb.Sheets[tSheetName];
    if (!ws) continue;
    const tTable = extractSheetTable(ws, [
      'نوع الكيان',
      'الكيان',
      'الكود',
      'كود العميل',
      'كود السلسلة',
      'كود الفرع',
      'كود المندوب',
      'القطاع',
      'تاريخ السريان',
      'الفترة',
      'الشهر',
    ]);
    sheetsSummary.push({
      sheetName: tSheetName,
      found: true,
      rowCount: tTable.rows.length,
      detectedColumns: tTable.headers,
      missingColumns: [],
    });
    if (tTable.rows.length === 0) continue;

    const colEntityType = findColumnHeader(tTable.headers, ['نوع الكيان', 'الكيان', 'النوع', 'Entity Type', 'Type']);
    const colCode = findColumnHeader(tTable.headers, [
      'كود الكيان',
      'الكود',
      'كود العميل',
      'كود السلسلة',
      'كود الفرع',
      'كود المندوب',
      'Payer',
      'Sold-to Party',
      'Code',
    ]);
    const colName = findColumnHeader(tTable.headers, [
      'اسم الكيان',
      'الاسم',
      'اسم السلسلة',
      'اسم الفرع',
      'اسم المندوب',
      'Name',
    ]);
    const colSector = findColumnHeader(tTable.headers, ['القطاع الفعلي', 'القطاع الجديد', 'القطاع', 'Sector']);
    const colDept = findColumnHeader(tTable.headers, ['الادارة', 'الإدارة', 'Department']);
    const colSup = findColumnHeader(tTable.headers, ['اسم المشرف', 'المشرف', 'Supervisor']);
    const colChainCode = findColumnHeader(tTable.headers, ['كود السلسلة', 'كود الادارة', 'Chain Code']);
    const colChainName = findColumnHeader(tTable.headers, ['اسم السلسلة', 'السلسلة', 'Chain Name']);
    const colRepCode = findColumnHeader(tTable.headers, ['كود المندوب', 'Rep Code']);
    const colRepName = findColumnHeader(tTable.headers, ['اسم المندوب', 'Rep Name']);
    const periodCols = findPeriodEffectiveColumns(tTable.headers);

    if (!colCode || !colSector) continue;

    for (const row of tTable.rows) {
      const code = readCellAsCode(row[colCode]);
      const sectorName = canonicalizeSectorName(readCellAsText(row[colSector]));
      if (!code || !sectorName) continue;

      const rawType = colEntityType ? normalizeArabic(readCellAsText(row[colEntityType])) : '';
      let entityType: 'chain' | 'branch' | 'rep' = 'chain';
      if (rawType.includes('فرع') || rawType.includes('branch') || rawType.includes('sold')) {
        entityType = 'branch';
      } else if (rawType.includes('مندوب') || rawType.includes('rep')) {
        entityType = 'rep';
      } else if (colEntityType === null && colCode) {
        const hdr = normalizeArabic(colCode);
        if (hdr.includes('فرع')) entityType = 'branch';
        else if (hdr.includes('مندوب')) entityType = 'rep';
      }

      const name = (colName ? readCellAsText(row[colName]) : '') || code;
      const { periodKey, effectiveFrom, effectiveTo } = extractPeriodEffectiveRange(row, periodCols);
      const deptName = colDept ? readCellAsText(row[colDept]) : '';
      const supName = colSup ? readCellAsText(row[colSup]) : '';
      const chainCodeVal = colChainCode ? readCellAsCode(row[colChainCode]) : entityType === 'chain' ? code : '';
      const chainNameVal = colChainName ? readCellAsText(row[colChainName]) : entityType === 'chain' ? name : '';
      const repCodeVal = colRepCode ? readCellAsCode(row[colRepCode]) : entityType === 'rep' ? code : '';
      const repNameVal = colRepName ? readCellAsText(row[colRepName]) : entityType === 'rep' ? name : '';

      periodHistoryEntries.push({
        entityType,
        entityCode: code,
        entityName: name,
        periodKey,
        effectiveFrom,
        effectiveTo,
        sectorName,
        departmentName: deptName || supName || sectorName,
        chainCode: chainCodeVal,
        chainName: chainNameVal,
        supervisorName: supName,
        repCode: repCodeVal,
        repName: repNameVal,
        monthlyTarget: 0,
        isExplicitHistory: true,
        hasExplicitDept: true,
      });
    }
  }

  // Enrich branch repName from parsed repMap ONLY if `اسم المندوب` was blank in `تعريف الفروع و الاهداف` (never override supervisor!)
  for (const b of branchesList) {
    if (b.repCode && !b.repName) {
      const repDef = repMap.get(b.repCode) ?? repTrimmedMap.get(canonicalCompareCode(b.repCode));
      if (repDef) {
        b.repName = repDef.repName;
      }
    }
  }

  // Build period-aware lookup combining workbook history entries + any prior active DB period history (if available)
  const combinedHistoryForParse: EntityPeriodHistoryEntry[] = [];
  if (db) {
    try {
      const prevBatch = db
        .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
        .get() as { id: number } | undefined;
      if (prevBatch) {
        const dbHist = loadEntityPeriodIndex(db, prevBatch.id);
        for (const e of dbHist.entries) {
          combinedHistoryForParse.push(e);
        }
      }
    } catch {
      // ignore optional DB lookup
    }
  }
  for (const e of periodHistoryEntries) {
    combinedHistoryForParse.push(e);
  }
  const workbookPeriodLookup = createPeriodHistoryIndex(combinedHistoryForParse);
  const workbookOnlyPeriodLookup = createPeriodHistoryIndex(periodHistoryEntries);

  // Parse Items (`تعريف الاصناف`)
  interface ParsedItemDef {
    itemCode: string;
    itemName: string;
    categoryName: string;
    brandName: string;
    unitName: string;
    chainsCategory: string;
    armyCategory: string;
    topRetailCategory: string;
  }
  const itemMap = new Map<string, ParsedItemDef>();
  const itemTrimmedMap = new Map<string, ParsedItemDef>();
  const itemsList: ParsedItemDef[] = [];
  const itemsTable = sheetTables.get('تعريف الاصناف');
  if (itemsTable) {
    const colCode = findColumnHeader(itemsTable.headers, ['كود الصنف', 'Material', 'Item Code', 'SKU']);
    const colName = findColumnHeader(itemsTable.headers, ['اسم الصنف', 'الصنف', 'Material Description', 'Item Name']);
    const colClassA = findColumnHeader(itemsTable.headers, [
      'التصنيف A',
      'التصنيف أ',
      'تصنيف A',
      'التصنيفA',
      'Classification A',
      'Class A',
    ]);
    const colCat =
      colClassA ?? findColumnHeader(itemsTable.headers, ['التصنيف', 'المجموعة', 'الفئة', 'Category']);
    const colChainsCat = findColumnHeader(itemsTable.headers, [
      'تصنيف السلاسل',
      'فئة السلاسل',
      'تصنيف سلاسل',
      'السلاسل',
      'Chains Category',
    ]);
    const colArmyCat = findColumnHeader(itemsTable.headers, [
      'تصنيف الجيش',
      'فئة الجيش',
      'تصنيف جيش',
      'الجيش',
      'Army Category',
    ]);
    const colTopRetailCat = findColumnHeader(itemsTable.headers, [
      'التوب ريتيل',
      'تصنيف التوب ريتيل',
      'فئة التوب ريتيل',
      'فئات التوب ريتيل',
      'توب ريتيل',
      'التوب ريتل',
      'توب ريتل',
      'التجزئة المميزة',
      'التجزئه المميزه',
      'تصنيف التجزئة المميزة',
      'فئات التجزئة المميزة',
      'تجزئة مميزة',
      'Top Retail',
      'Top Retail Category',
    ]);
    const colBrand = findColumnHeader(itemsTable.headers, ['العلامة التجارية', 'الماركة', 'Brand']);
    const colUnit = findColumnHeader(itemsTable.headers, ['الوحدة', 'Unit']);

    const missing: string[] = [];
    if (!colCode) missing.push('كود الصنف');
    if (!colName) missing.push('اسم الصنف');
    if (missing.length > 0) {
      markMissingCols('تعريف الاصناف', missing);
      errors.push({
        severity: 'error',
        sheet: 'تعريف الاصناف',
        code: 'MISSING_COLUMN',
        message: `أعمدة مطلوبة مفقودة في ورقة تعريف الاصناف: ${missing.join('، ')}`,
      });
    } else if (colCode && colName) {
      const dupes: string[] = [];
      for (const row of itemsTable.rows) {
        const code = readCellAsCode(row[colCode]);
        const name = readCellAsText(row[colName]);
        if (!code) continue;
        if (itemMap.has(code)) {
          dupes.push(code);
          continue;
        }
        const entry: ParsedItemDef = {
          itemCode: code,
          itemName: name || code,
          categoryName: colCat ? readCellAsText(row[colCat]) : '',
          brandName: colBrand ? readCellAsText(row[colBrand]) : '',
          unitName: colUnit ? readCellAsText(row[colUnit]) : '',
          chainsCategory: colChainsCat ? readCellAsText(row[colChainsCat]) : '',
          armyCategory: colArmyCat ? readCellAsText(row[colArmyCat]) : '',
          topRetailCategory: colTopRetailCat ? readCellAsText(row[colTopRetailCat]) : '',
        };
        itemMap.set(code, entry);
        const trimmedItemCode = canonicalCompareCode(code);
        if (trimmedItemCode && !itemTrimmedMap.has(trimmedItemCode)) {
          itemTrimmedMap.set(trimmedItemCode, entry);
        }
        itemsList.push(entry);
      }
      if (dupes.length > 0) {
        warnings.push({
          severity: 'warning',
          sheet: 'تعريف الاصناف',
          code: 'DUPLICATE_ITEM_CODE',
          message: `تكرار ${dupes.length} أكواد أصناف في تعريف الاصناف.`,
          details: dupes.slice(0, 15),
        });
      }
    }
  }

  // Parse Optional Category Targets Sheets (`أهداف الفئات` / `اهداف الفئات ...`)
  const categoryTargetsList: Array<{
    sectorName: string;
    jobTitle: string;
    employeeCode: string;
    employeeName: string;
    categoryName: string;
    targetValue: number;
  }> = [];
  const invalidCatTargetKeys = new Set<string>();

  const requiredNormSet = new Set(REQUIRED_SHEETS.map((s) => normalizeArabic(s)));
  const categoryTargetSheets = wb.SheetNames.filter((sName) => {
    const norm = normalizeArabic(sName);
    if (requiredNormSet.has(norm)) return false;
    const noSpace = norm.replace(/\s+/g, '');
    return (
      norm.includes('اهداف الفئ') ||
      norm.includes('اهداف فئ') ||
      norm.includes('هدف الفئ') ||
      norm.includes('هدف فئ') ||
      noSpace.includes('اهدافالفئ') ||
      noSpace.includes('اهداففئ') ||
      noSpace.includes('هدفالفئ') ||
      noSpace.includes('هدففئ')
    );
  });

  const inferSectorFromName = (name: string): string => {
    const norm = normalizeArabic(name);
    if (norm.includes('مباشر') && norm.includes('توريد')) return 'التوريد المباشر';
    if (norm.includes('مركزي') && norm.includes('توريد')) return 'التوريد المركزي';
    if ((norm.includes('توب') && norm.includes('ريتيل')) || (norm.includes('تجزئ') && norm.includes('مميز'))) {
      return 'التوب ريتيل';
    }
    if (norm.includes('جيش')) return 'الجيش';
    return '';
  };

  const inferJobTitleFromSheetName = (sheetName: string): string => {
    const cleaned = sheetName
      .replace(/أهداف\s*الفئات|اهداف\s*الفئات|أهداف\s*فئات|اهداف\s*فئات|هدف\s*الفئات|أهداف\s*الفئة|اهداف\s*الفئة/gi, '')
      .replace(/[-–—_:|/\\]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    const norm = normalizeArabic(cleaned);
    if (!norm) return '';
    if (norm === 'التوريد المباشر' || norm === 'التوريد المركزي' || norm === 'التوب ريتيل' || norm === 'الجيش') {
      return '';
    }
    return cleaned;
  };

  for (const catSheetName of categoryTargetSheets) {
    const ws = wb.Sheets[catSheetName];
    if (!ws) continue;
    const table = extractSheetTable(ws, [
      'القطاع',
      'المسمى الوظيفى',
      'المسمى الوظيفي',
      'المسمى',
      'الوظيفة',
      'المستوى الإدارى',
      'اسم الموظف',
      'الموظف',
      'الاسم',
      'كود الموظف',
      'كود المندوب',
      'اسم المندوب',
      'اسم المشرف',
      'الفئة',
      'الفئه',
      'الهدف',
      'المستهدف',
    ]);
    sheetsSummary.push({
      sheetName: catSheetName,
      found: true,
      rowCount: table.rows.length,
      detectedColumns: table.headers,
      missingColumns: [],
    });
    if (table.rows.length === 0) continue;

    const colSector = findColumnHeader(table.headers, ['القطاع', 'اسم القطاع', 'Sector']);
    const colJobTitle = findColumnHeader(table.headers, [
      'المسمى الوظيفى',
      'المسمى الوظيفي',
      'المسمي الوظيفي',
      'المسمى',
      'المسمي',
      'الوظيفة',
      'الوظيفه',
      'المستوى الادارى',
      'المستوى الاداري',
      'المستوى الإداري',
      'المستوى الوظيفى',
      'المستوى',
      'الصفة',
      'الدور',
      'Job Title',
      'Title',
      'Position',
      'Role',
      'Level',
    ]);
    const colEmpCode = findColumnHeader(table.headers, [
      'كود الموظف',
      'كود المندوب',
      'كود المشرف',
      'كود المدير',
      'الكود',
      'Employee Code',
      'Rep Code',
    ]);
    const colEmpName = findColumnHeader(table.headers, [
      'اسم الموظف',
      'الموظف',
      'اسم المسئول',
      'اسم المسؤول',
      'المسئول',
      'المسؤول',
      'اسم المندوب',
      'المندوب',
      'اسم المشرف',
      'المشرف',
      'اسم المدير',
      'المدير',
      'مدير القطاع',
      'رئيس القطاع',
      'الاسم',
      'اسم',
      'Employee Name',
      'Employee',
      'Rep Name',
      'Supervisor',
      'Manager',
      'Name',
    ]);
    const colCategory = findColumnHeader(table.headers, [
      'الفئة',
      'الفئه',
      'فئة',
      'فئه',
      'الفئات',
      'فئة الصنف',
      'فئه الصنف',
      'اسم الفئة',
      'اسم الفئه',
      'تصنيف الفئة',
      'تصنيف الصنف',
      'التصنيف',
      'Category',
      'Item Category',
    ]);
    const colTarget = findColumnHeader(table.headers, [
      'الهدف',
      'هدف',
      'هدف الفئة',
      'هدف الفئه',
      'المستهدف',
      'مستهدف',
      'قيمة الهدف',
      'اجمالى الهدف',
      'اجمالي الهدف',
      'الهدف الشهرى',
      'الهدف الشهري',
      'Target',
      'Category Target',
    ]);

    const fallbackSheetSector = inferSectorFromName(catSheetName);
    const fallbackSheetJob = inferJobTitleFromSheetName(catSheetName);
    const parseCategoryTargetSector = (rawSec: string): string => {
      const trimmed = String(rawSec || '').trim();
      if (!trimmed) return fallbackSheetSector;
      if (/[+/\\،,&]/.test(trimmed)) {
        const parts = trimmed
          .split(/[+/\\،,&]+/)
          .map((p) => canonicalizeSectorName(p))
          .filter(Boolean);
        if (parts.length >= 2) {
          return Array.from(new Set(parts)).join(' + ');
        }
      }
      return canonicalizeSectorName(trimmed) || fallbackSheetSector;
    };

    if (colCategory && colTarget) {
      // Long format: one row per (employee/role, category, target)
      for (const row of table.rows) {
        const rawSector = colSector ? readCellAsText(row[colSector]) : '';
        const sectorName = parseCategoryTargetSector(rawSector);
        const empCode = colEmpCode ? readCellAsCode(row[colEmpCode]) : '';
        const rawJobTitle =
          (colJobTitle ? readCellAsText(row[colJobTitle]) : '') ||
          fallbackSheetJob ||
          (empCode ? 'مندوب مبيعات' : 'غير محدد');
        const empName =
          (colEmpName ? readCellAsText(row[colEmpName]) : '') ||
          empCode ||
          (rawJobTitle !== 'غير محدد' ? rawJobTitle : '');
        const categoryName = readCellAsText(row[colCategory]);
        if (!categoryName || (!empName && !empCode)) continue;
        const rawTargetText = readCellAsText(row[colTarget]);
        const parsedTarget = readCellAsNumber(row[colTarget]);
        if (rawTargetText && !/^[-–—]+$/.test(rawTargetText) && parsedTarget === null) {
          const ctKey = `${sectorName.trim()}\u0000${rawJobTitle.trim()}\u0000${empName.trim()}\u0000${categoryName.trim()}`;
          invalidCatTargetKeys.add(ctKey);
        }
        const targetVal = parsedTarget ?? 0;
        categoryTargetsList.push({
          sectorName,
          jobTitle: rawJobTitle,
          employeeCode: empCode,
          employeeName: empName,
          categoryName,
          targetValue: targetVal,
        });
      }
    } else if (colEmpName || colEmpCode || colJobTitle) {
      // Wide matrix format: category names are column headers with numeric target cells
      const metaHeaders = new Set<string>(
        [colSector, colJobTitle, colEmpCode, colEmpName, colTarget].filter(Boolean) as string[]
      );
      const ignoredNorms = new Set([
        'الاجمالي',
        'اجمالي',
        'اجمالي الهدف',
        'المجموع',
        'total',
        'sum',
        'ملاحظات',
        'notes',
      ]);
      const catHeaders = table.headers.filter((h) => {
        if (metaHeaders.has(h)) return false;
        const n = normalizeHeader(h);
        if (!n || ignoredNorms.has(n)) return false;
        return table.rows.some((r) => readCellAsNumber(r[h]) !== null);
      });

      for (const row of table.rows) {
        const rawSector = colSector ? readCellAsText(row[colSector]) : '';
        const sectorName = parseCategoryTargetSector(rawSector);
        const empCode = colEmpCode ? readCellAsCode(row[colEmpCode]) : '';
        const rawJobTitle =
          (colJobTitle ? readCellAsText(row[colJobTitle]) : '') ||
          fallbackSheetJob ||
          (empCode ? 'مندوب مبيعات' : 'غير محدد');
        const empName =
          (colEmpName ? readCellAsText(row[colEmpName]) : '') ||
          empCode ||
          (rawJobTitle !== 'غير محدد' ? rawJobTitle : '');
        if (!empName && !empCode) continue;

        for (const catHeader of catHeaders) {
          const val = readCellAsNumber(row[catHeader]);
          if (val === null) continue;
          categoryTargetsList.push({
            sectorName,
            jobTitle: rawJobTitle,
            employeeCode: empCode,
            employeeName: empName,
            categoryName: catHeader.trim(),
            targetValue: val,
          });
        }
      }
    }
  }

  // Deduplicate parsed category targets by natural key so DB upserts remain unique
  const categoryTargetDedupMap = new Map<string, (typeof categoryTargetsList)[number]>();
  for (const ct of categoryTargetsList) {
    const cleanCt = {
      sectorName: ct.sectorName.trim(),
      jobTitle: ct.jobTitle.trim(),
      employeeCode: ct.employeeCode.trim(),
      employeeName: ct.employeeName.trim(),
      categoryName: ct.categoryName.trim(),
      targetValue: ct.targetValue,
    };
    const key = `${cleanCt.sectorName}\u0000${cleanCt.jobTitle}\u0000${cleanCt.employeeName}\u0000${cleanCt.categoryName}`;
    categoryTargetDedupMap.set(key, cleanCt);
  }
  const dedupedCategoryTargetsList = Array.from(categoryTargetDedupMap.values());

  // Parse Users (`تعريف المستخدمين`)
  const importedUsers: Array<{ username: string; fullName: string; email: string | null; role: UserRole; allowedSectors: string[] }> = [];
  const usersTable = sheetTables.get('تعريف المستخدمين');
  if (usersTable) {
    const colUser = findColumnHeader(usersTable.headers, ['اسم المستخدم', 'المستخدم', 'Username', 'كود المستخدم', 'Email', 'البريد الإلكتروني']);
    const colName = findColumnHeader(usersTable.headers, ['الاسم', 'الاسم الكامل', 'Full Name', 'اسم الموظف']);
    const colEmail = findColumnHeader(usersTable.headers, ['البريد الإلكتروني', 'Email', 'البريد']);
    const colRole = findColumnHeader(usersTable.headers, ['الدور', 'Role', 'نوع الصلاحية', 'الدور الوظيفي', 'الصلاحية', 'الصلاحيات']);
    const colSectors = findColumnHeader(usersTable.headers, ['القطاعات المسموحة', 'القطاعات', 'القطاع', 'Allowed Sectors', 'Sector', 'الصلاحيات']);

    if (!colUser && !colName) {
      markMissingCols('تعريف المستخدمين', ['اسم المستخدم']);
      errors.push({
        severity: 'error',
        sheet: 'تعريف المستخدمين',
        code: 'MISSING_COLUMN',
        message: 'عمود اسم المستخدم مفقود في ورقة تعريف المستخدمين.',
      });
    } else {
      const seenUsers = new Set<string>();
      for (const row of usersTable.rows) {
        const rawUser = colUser ? readCellAsText(row[colUser]) : '';
        const rawName = colName ? readCellAsText(row[colName]) : rawUser;
        const username = (rawUser || rawName).trim().toLowerCase().replace(/\s+/g, '.');
        if (!username) continue;
        if (seenUsers.has(username)) continue;
        seenUsers.add(username);

        const rawRole = colRole ? normalizeArabic(readCellAsText(row[colRole])) : '';
        const isAdmin =
          rawRole.includes('ادمن') ||
          rawRole.includes('admin') ||
          rawRole.includes('مدير نظام') ||
          rawRole.includes('مدير النظام') ||
          rawRole.includes('مدير عام') ||
          rawRole === 'الكل' ||
          rawRole === 'all';

        const isSectorManager =
          !isAdmin &&
          (rawRole.includes('مدير قطاع') ||
            rawRole.includes('مدير ادارة') ||
            rawRole.includes('مدير الادارة') ||
            rawRole.includes('مدير ادار') ||
            rawRole.includes('sector_manager') ||
            rawRole.includes('manager') ||
            rawRole.includes('مدير'));

        const role: UserRole = isAdmin
          ? 'admin'
          : isSectorManager
            ? 'sector_manager'
            : 'standard_user';

        const rawSectors = colSectors ? readCellAsText(row[colSectors]) : '';
        const allowedSectors = isAdmin
          ? [...ORIGINAL_SECTORS]
          : rawSectors
              .split(/[,،;|/]/)
              .map((s) => canonicalizeSectorName(s))
              .filter((s) => ORIGINAL_SECTORS.includes(s as (typeof ORIGINAL_SECTORS)[number]));

        importedUsers.push({
          username,
          fullName: rawName || username,
          email: colEmail ? readCellAsText(row[colEmail]) || null : null,
          role,
          allowedSectors,
        });
      }
    }
  }

  // 3. Parse Sales Sheets (`VF05N (2)` and `Zsales_Price (2)`)
  const parseSalesSheet = (sheetName: 'VF05N (2)' | 'Zsales_Price (2)', sourceType: 'VF05N' | 'ZSALES') => {
    const table = sheetTables.get(sheetName);
    const records: ParsedSalesRow[] = [];
    if (!table) return records;

    const isZsales = sourceType === 'ZSALES';

    const colSales = findColumnHeader(table.headers, [
      'New Growth Value BD&T',
      'New Growth Value BD & T',
      'New Growth Value',
    ]);
    const colNetSales = isZsales
      ? findColumnHeader(table.headers, [
          'Net Value Without TA',
          'Net Value Without Tax',
          'Net Value W/O TA',
        ])
      : findColumnHeader(table.headers, [
          'New Net Value BT',
          'New Net Value B&T',
          'Net Value BT',
        ]);
    const colTax = isZsales
      ? findColumnHeader(table.headers, [
          'Total Tax',
          'New Total Tax',
          'Output Tax',
          'Tax Amount',
          'Tax Value',
          'VAT Amount',
          'VAT Value',
          'VAT',
          'Tax',
          'قيمة الضريبة',
          'إجمالي الضريبة',
          'اجمالي الضريبة',
          'ضريبة القيمة المضافة',
          'الضريبة',
          'ضريبة',
          'MWSBP',
        ])
      : findColumnHeader(table.headers, [
          'New Total Tax',
          'Total Tax',
          'Output Tax',
          'Tax Amount',
          'Tax Value',
          'VAT Amount',
          'VAT Value',
          'VAT',
          'Tax',
          'قيمة الضريبة',
          'إجمالي الضريبة',
          'اجمالي الضريبة',
          'ضريبة القيمة المضافة',
          'الضريبة',
          'ضريبة',
          'MWSBP',
        ]);
    const colPayer = isZsales
      ? findColumnHeader(table.headers, ['Customer', 'Customer Code', 'كود العميل', 'كود السلسلة'])
      : findColumnHeader(table.headers, ['Payer', 'Payer Code', 'كود السلسلة']);
    const colPayerName = isZsales
      ? findColumnHeader(table.headers, ['Customer Name', 'Name of Customer', 'Name 1', 'اسم العميل', 'اسم السلسلة'])
      : findColumnHeader(table.headers, ['Name of Payer', 'Payer Name', 'اسم السلسلة']);
    const colSoldTo = findColumnHeader(table.headers, ['Sold-to Party', 'Sold-To Party', 'Sold to party', 'Sold-To', 'كود الفرع']);
    const colSoldToName = findColumnHeader(table.headers, ['Name of Sold-to Party', 'Sold-to Party Name', 'Sold-To Name', 'اسم الفرع']);
    const colDate = isZsales
      ? findColumnHeader(table.headers, ['Billing Dt.', 'Billing Dt', 'Billing Date', 'Document Date', 'Date', 'التاريخ', 'تاريخ الفاتورة'])
      : findColumnHeader(table.headers, ['Billing Date', 'Billing Dt.', 'Billing Dt', 'Document Date', 'Date', 'التاريخ', 'تاريخ الفاتورة']);
    const colPeriod = findPeriodColumnHeader(table.headers, [colDate]);
    const colDoc = findColumnHeader(table.headers, [
      'Billing Document',
      'Billing Doc.',
      'Billing Doc',
      'Invoice No',
      'Invoice Number',
      'Invoice',
      'Doc Number',
      'VBELN',
      'رقم الفاتورة',
      'رقم المستند',
      'Document',
    ]);
    const colBillingType = findColumnHeader(table.headers, [
      'Billing Type',
      'Bill. Type',
      'Bill Type',
      'FKART',
      'نوع الفاتورة',
      'نوع المستند',
    ]);
    const colItem = findColumnHeader(table.headers, ['Material', 'Material Code', 'Item Code', 'كود الصنف']);
    const colItemName = findColumnHeader(table.headers, ['Material Description', 'Item Name', 'Description', 'اسم الصنف']);
    const colRep = findColumnHeader(table.headers, ['Sales Emp.', 'Sales Emp', 'Sales Employee Code', 'Sales Employee', 'Sales Rep', 'Rep Code', 'كود المندوب']);
    const colQty = findColumnHeader(table.headers, [
      'Billed Quantity',
      'Qty',
      'Quantity',
      'الكمية',
      'Billed Qty',
      'Actual Invoiced Quantity',
      'Invoiced Quantity',
      'Sales Qty',
      'الكمية المفوترة',
    ]);

    const missing: string[] = [];
    if (!colSales) missing.push('New Growth Value BD&T');
    if (isZsales) {
      if (!colPayer) missing.push('Customer');
      if (!colRep) missing.push('Sales Emp.');
      if (!colItem) missing.push('Material');
    } else {
      if (!colPayer) missing.push('Payer');
      if (!colSoldTo) missing.push('Sold-to Party');
    }

    if (missing.length > 0) {
      markMissingCols(sheetName, missing);
      errors.push({
        severity: 'error',
        sheet: sheetName,
        code: 'MISSING_COLUMN',
        message: `أعمدة أساسية مفقودة في ورقة ${sheetName}: ${missing.join('، ')}`,
      });
      return records;
    }

    if (!colNetSales) {
      const expectedNetCol = isZsales ? 'Net Value Without TA' : 'New Net Value BT';
      warnings.push({
        severity: 'warning',
        sheet: sheetName,
        code: 'NET_SALES_COLUMN_NOT_FOUND',
        message: `لم يتم العثور على عمود صافي قيمة المبيعات (${expectedNetCol}) في ورقة ${sheetName}، سيتم احتساب صافي قيمة المبيعات كـ 0 لهذه الورقة.`,
      });
    }

    if (!colTax) {
      warnings.push({
        severity: 'warning',
        sheet: sheetName,
        code: 'TAX_COLUMN_NOT_FOUND',
        message: `لم يتم العثور على عمود للضريبة في ورقة ${sheetName}، سيتم احتساب الضريبة كـ 0 لهذه الورقة.`,
      });
    }

    if (table.rows.length === 0) {
      errors.push({
        severity: 'error',
        sheet: sheetName,
        code: 'EMPTY_SALES_SHEET',
        message: `ورقة المبيعات "${sheetName}" فارغة لا تحتوي على أي سجلات.`,
      });
      return records;
    }

    let invalidSalesRows = 0;
    let invalidNetSalesRows = 0;
    for (const row of table.rows) {
      const salesNum = readCellAsNumber(row[colSales!]);
      if (salesNum === null) {
        invalidSalesRows++;
        continue;
      }
      let netSalesNum = 0;
      if (colNetSales) {
        const netCell = row[colNetSales];
        const hasNetContent = netCell !== undefined && netCell.v !== undefined && netCell.v !== null && String(netCell.v).trim() !== '';
        if (hasNetContent) {
          const parsedNet = readCellAsNumber(netCell);
          if (parsedNet === null) {
            invalidNetSalesRows++;
            continue;
          }
          netSalesNum = parsedNet;
        }
      }
      const taxNum = colTax ? (readCellAsNumber(row[colTax]) ?? 0) : 0;
      const qtyNum = colQty ? (readCellAsNumber(row[colQty]) ?? 0) : 0;

      const payerCode = readCellAsCode(row[colPayer!]);
      const payerName = colPayerName ? readCellAsText(row[colPayerName]) : '';
      const soldToCode = colSoldTo ? readCellAsCode(row[colSoldTo]) : '';
      const soldToName = colSoldToName ? readCellAsText(row[colSoldToName]) : '';
      const docNumber = colDoc ? readCellAsCode(row[colDoc]) : '';
      const billingType = colBillingType ? readCellAsText(row[colBillingType]).toUpperCase() : '';
      const rawBillingDate = colDate ? readCellAsDate(row[colDate]) : '';
      const { monthKey, billingDate } = extractBillingMonthAndDate(
        rawBillingDate,
        colDate ? row[colDate] : undefined,
        colPeriod ? row[colPeriod] : undefined
      );
      const itemCode = colItem ? readCellAsCode(row[colItem]) : '';
      const itemName = colItemName ? readCellAsText(row[colItemName]) : '';
      const rawRepCode = colRep ? readCellAsCode(row[colRep]) : '';

      // Join 1: Payer (or Customer in Zsales_Price) -> Period/Effective-Date Chain/Department -> Sector
      // Priority: explicit period/effective-date entry for (monthKey, billingDate) -> workbook flat/default chain -> prior DB history if carried over
      const periodChainMatch = workbookOnlyPeriodLookup.resolve('chain', payerCode, payerName, monthKey, billingDate);
      const flatChainMatch =
        (payerCode ? chainMap.get(payerCode) : undefined) ??
        (payerCode ? chainTrimmedMap.get(canonicalCompareCode(payerCode)) : undefined) ??
        (payerName ? chainByNameMap.get(normalizeArabic(payerName)) : undefined);
      const chainMatch =
        periodChainMatch ??
        flatChainMatch ??
        workbookPeriodLookup.resolve('chain', payerCode, payerName, monthKey, billingDate);

      // Join 2: Sold-to Party -> Period/Effective-Date & Sector Branch (VF05N only; Zsales_Price has no Sold-to Party)
      const chainSectorHint = chainMatch?.sectorName ? canonicalizeSectorName(chainMatch.sectorName) : '';
      const periodBranchMatch = soldToCode
        ? workbookOnlyPeriodLookup.resolveByPeriodOnly('branch', soldToCode, soldToName, monthKey, billingDate, chainSectorHint)
        : undefined;
      const sectorBranchMatch =
        soldToCode && chainSectorHint
          ? branchBySectorMap.get(`${chainSectorHint}::${canonicalCompareCode(soldToCode)}`)
          : undefined;
      const flatBranchMatch =
        sectorBranchMatch ??
        (soldToCode ? branchMap.get(soldToCode) : undefined) ??
        (soldToCode ? branchTrimmedMap.get(canonicalCompareCode(soldToCode)) : undefined);
      const branchMatch =
        periodBranchMatch ??
        sectorBranchMatch ??
        (soldToCode ? workbookOnlyPeriodLookup.resolve('branch', soldToCode, soldToName, monthKey, billingDate, chainSectorHint) : undefined) ??
        flatBranchMatch ??
        (soldToCode ? workbookPeriodLookup.resolve('branch', soldToCode, soldToName, monthKey, billingDate, chainSectorHint) : undefined);

      // Join 3: Rep code (Sales Emp. / Sales Employee or period-resolved branch metadata)
      const effectiveRepCode = rawRepCode || (periodBranchMatch?.repCode ?? flatBranchMatch?.repCode ?? (branchMatch && 'repCode' in branchMatch ? branchMatch.repCode : '')) || '';
      const periodRepMatch = effectiveRepCode
        ? workbookOnlyPeriodLookup.resolve('rep', effectiveRepCode, '', monthKey, billingDate)
        : undefined;
      const flatRepMatch = effectiveRepCode
        ? repMap.get(effectiveRepCode) ?? repTrimmedMap.get(canonicalCompareCode(effectiveRepCode))
        : undefined;
      const repMatch =
        periodRepMatch ??
        flatRepMatch ??
        (effectiveRepCode ? workbookPeriodLookup.resolve('rep', effectiveRepCode, '', monthKey, billingDate) : undefined);

      // Join 4: Item code (Material)
      const itemMatch = itemCode
        ? itemMap.get(itemCode) ?? itemTrimmedMap.get(canonicalCompareCode(itemCode))
        : undefined;

      // Explicit branch transfer override: if branch has an explicit period/effective-date transfer record for this date, prefer its sector/chain when present
      const explicitBranchTransfer =
        periodBranchMatch && periodBranchMatch.isExplicitHistory && periodBranchMatch.sectorName
          ? periodBranchMatch
          : undefined;
      const resolvedSector = explicitBranchTransfer
        ? explicitBranchTransfer.sectorName
        : chainMatch
          ? chainMatch.sectorName
          : null;
      const resolvedDepartment =
        (explicitBranchTransfer?.departmentName || chainMatch?.departmentName || null);
      const resolvedChainName =
        (explicitBranchTransfer?.chainName || chainMatch?.chainName || null);
      const resolvedChainCode: string =
        explicitBranchTransfer?.chainCode ||
        (chainMatch ? chainMatch.chainCode : '') ||
        '';

      const repRec = repMatch as { repCode?: string; repName?: string; entityCode?: string; entityName?: string } | undefined;
      const resolvedRepCodeVal: string | null =
        (repRec?.repCode || repRec?.entityCode || effectiveRepCode || '').trim() || null;
      const resolvedRepNameVal: string | null =
        (repRec?.repName || repRec?.entityName || '').trim() || null;

      records.push({
        sourceType,
        docNumber,
        billingType,
        billingDate,
        monthKey,
        payerCode: payerCode || resolvedChainCode || '',
        payerName,
        soldToCode,
        soldToName,
        itemCode,
        itemName: itemName || itemMatch?.itemName || '',
        repCode: effectiveRepCode,
        quantity: qtyNum,
        salesValue: salesNum,
        netSalesValue: netSalesNum,
        taxValue: taxNum,
        resolvedSector,
        resolvedDepartment,
        resolvedChainName,
        resolvedBranchCode: branchMatch ? ('branchCode' in branchMatch ? branchMatch.branchCode : branchMatch.entityCode) : null,
        resolvedBranchName: branchMatch ? ('branchName' in branchMatch ? branchMatch.branchName : branchMatch.entityName) : null,
        resolvedRepCode: resolvedRepCodeVal,
        resolvedRepName: resolvedRepNameVal,
        resolvedItemName: itemMatch ? itemMatch.itemName : itemName || null,
        isReturn: salesNum < 0 ? 1 : 0,
        compositeKey: '',
        occurrenceIndex: 1,
        contentHash: '',
      });
    }

    if (invalidSalesRows > 0) {
      errors.push({
        severity: 'error',
        sheet: sheetName,
        code: 'INVALID_SALES_VALUES',
        message: `تم العثور على ${invalidSalesRows} صفوف تحتوي على قيم غير رقمية في عمود ${colSales} داخل ورقة ${sheetName}.`,
      });
    }
    if (invalidNetSalesRows > 0) {
      errors.push({
        severity: 'error',
        sheet: sheetName,
        code: 'INVALID_NET_SALES_VALUES',
        message: `تم العثور على ${invalidNetSalesRows} صفوف تحتوي على قيم غير رقمية في عمود ${colNetSales} داخل ورقة ${sheetName}.`,
      });
    }

    assignSalesDeltaMetadata(records);
    return records;
  };

  const vf05nRows = parseSalesSheet('VF05N (2)', 'VF05N');
  const zsalesRows = parseSalesSheet('Zsales_Price (2)', 'ZSALES');

  const summarizeRows = (rows: ParsedSalesRow[]) => {
    let salesTotal = 0;
    let netSalesTotal = 0;
    let taxTotal = 0;
    let returnCount = 0;
    for (const r of rows) {
      salesTotal += r.salesValue;
      netSalesTotal += r.netSalesValue;
      taxTotal += r.taxValue;
      if (r.salesValue < 0) returnCount++;
    }
    return {
      count: rows.length,
      salesTotal: Number(salesTotal.toFixed(2)),
      netSalesTotal: Number(netSalesTotal.toFixed(2)),
      taxTotal: Number(taxTotal.toFixed(2)),
      returnCount,
    };
  };

  const vf05nSum = summarizeRows(vf05nRows);
  const zsalesSum = summarizeRows(zsalesRows);
  const salesDiff = Number((vf05nSum.salesTotal - zsalesSum.salesTotal).toFixed(2));
  const netSalesDiff = Number((vf05nSum.netSalesTotal - zsalesSum.netSalesTotal).toFixed(2));
  const taxDiff = Number((vf05nSum.taxTotal - zsalesSum.taxTotal).toFixed(2));
  const isMatched = Math.abs(salesDiff) <= 0.05 && vf05nSum.count > 0 && zsalesSum.count > 0;

  const ROUNDING_EPSILON = 1.0;
  let mismatchBreakdown: SourceMismatchBreakdown | undefined;

  if (vf05nSum.count > 0 && zsalesSum.count > 0 && Math.abs(salesDiff) > 0.05) {
    warnings.push({
      severity: 'warning',
      sheet: 'VF05N (2) / Zsales_Price (2)',
      code: 'SOURCE_TOTAL_MISMATCH',
      message: `يوجد فرق بقيمة ${salesDiff.toLocaleString('en-US', { minimumFractionDigits: 2 })} EGP بين إجمالي مبيعات VF05N (${vf05nSum.salesTotal.toLocaleString('en-US')}) وZsales_Price (${zsalesSum.salesTotal.toLocaleString('en-US')}).`,
    });

    // Single-pass O(N) breakdown in memory to explain exact source of discrepancy before commit
    const sectorAgg = new Map<
      string,
      { vfCount: number; vfSales: number; zsCount: number; zsSales: number }
    >();
    const repAgg = new Map<
      string,
      { code: string; name: string; sectorName: string; vfCount: number; vfSales: number; zsCount: number; zsSales: number }
    >();
    const entityAgg = new Map<
      string,
      {
        code: string;
        name: string;
        sectorName: string;
        vfCount: number;
        vfSales: number;
        zsCount: number;
        zsSales: number;
        vfBranches: Map<string, { label: string; absSales: number }>;
      }
    >();

    const vfHasBillingType = vf05nRows.some((r) => Boolean(r.billingType));
    const zsHasBillingType = zsalesRows.some((r) => Boolean(r.billingType));
    const bothHaveBillingType = vfHasBillingType && zsHasBillingType;
    const hasBillingTypeColumn = vfHasBillingType || zsHasBillingType;

    const billingTypeAgg = new Map<
      string,
      { label: string; hasPos: boolean; hasNeg: boolean; vfCount: number; vfSales: number; zsCount: number; zsSales: number }
    >();
    const observedVfSalesTypes = new Set<string>();
    const observedVfReturnTypes = new Set<string>();
    const observedZsSalesTypes = new Set<string>();
    const observedZsReturnTypes = new Set<string>();

    const positiveSales = { vf05nCount: 0, vf05nSales: 0, zsalesCount: 0, zsalesSales: 0, diff: 0 };
    const returnsSummary = { vf05nCount: 0, vf05nSales: 0, zsalesCount: 0, zsalesSales: 0, diff: 0 };

    const vfHasDoc = vf05nRows.some((r) => Boolean(r.docNumber));
    const zsHasDoc = zsalesRows.some((r) => Boolean(r.docNumber));
    const vfHasRef = vf05nRows.some((r) => Boolean((r.payerCode || r.payerName) && (r.billingDate || r.monthKey !== 'UNSPECIFIED')));
    const zsHasRef = zsalesRows.some((r) => Boolean((r.payerCode || r.payerName) && (r.billingDate || r.monthKey !== 'UNSPECIFIED')));
    const matchMode: 'document' | 'reference' | 'unavailable' =
      vfHasDoc && zsHasDoc ? 'document' : vfHasRef && zsHasRef ? 'reference' : 'unavailable';
    const matchModeLabel =
      matchMode === 'document'
        ? 'مطابقة حسب رقم الفاتورة / المستند (Billing Document)'
        : matchMode === 'reference'
          ? 'مطابقة حسب المرجع المشترك (كود العميل + التاريخ)'
          : 'تعذر المطابقة الفردية لعدم توفر رقم مستند أو مرجع مشترك';

    const docAgg = new Map<
      string,
      {
        key: string;
        sectorName: string;
        entityLabel: string;
        repName: string;
        billingType: string;
        vfCount: number;
        zsCount: number;
        vfSales: number;
        zsSales: number;
      }
    >();

    const accumulateRow = (r: ParsedSalesRow, isVf: boolean) => {
      const sec = r.resolvedSector || 'غير مرتبط بقطاع';
      const secEntry = sectorAgg.get(sec) ?? { vfCount: 0, vfSales: 0, zsCount: 0, zsSales: 0 };
      if (isVf) {
        secEntry.vfCount++;
        secEntry.vfSales += r.salesValue;
      } else {
        secEntry.zsCount++;
        secEntry.zsSales += r.salesValue;
      }
      sectorAgg.set(sec, secEntry);

      // Sales vs Returns
      const isRet = r.salesValue < 0;
      if (isRet) {
        if (isVf) {
          returnsSummary.vf05nCount++;
          returnsSummary.vf05nSales += r.salesValue;
          if (r.billingType) observedVfReturnTypes.add(r.billingType);
        } else {
          returnsSummary.zsalesCount++;
          returnsSummary.zsalesSales += r.salesValue;
          if (r.billingType) observedZsReturnTypes.add(r.billingType);
        }
      } else {
        if (isVf) {
          positiveSales.vf05nCount++;
          positiveSales.vf05nSales += r.salesValue;
          if (r.billingType) observedVfSalesTypes.add(r.billingType);
        } else {
          positiveSales.zsalesCount++;
          positiveSales.zsalesSales += r.salesValue;
          if (r.billingType) observedZsSalesTypes.add(r.billingType);
        }
      }

      // Billing Type bucket
      const btKey = bothHaveBillingType
        ? r.billingType || (isRet ? 'UNSPECIFIED_RET' : 'UNSPECIFIED_SALES')
        : isRet
          ? '__RETURNS__'
          : '__SALES__';
      const btLabel = bothHaveBillingType
        ? r.billingType
          ? `${r.billingType} (${isRet ? 'مرتجع' : 'مبيعات'})`
          : isRet
            ? 'مرتجعات (نوع غير محدد)'
            : 'فواتير مبيعات (نوع غير محدد)'
        : isRet
          ? 'مرتجعات / إشعارات دائنة (-)'
          : 'فواتير مبيعات (+)';
      const btEntry = billingTypeAgg.get(btKey) ?? {
        label: btLabel,
        hasPos: false,
        hasNeg: false,
        vfCount: 0,
        vfSales: 0,
        zsCount: 0,
        zsSales: 0,
      };
      if (isRet) btEntry.hasNeg = true;
      else btEntry.hasPos = true;
      if (isVf) {
        btEntry.vfCount++;
        btEntry.vfSales += r.salesValue;
      } else {
        btEntry.zsCount++;
        btEntry.zsSales += r.salesValue;
      }
      billingTypeAgg.set(btKey, btEntry);

      // Rep bucket
      const repCode = normalizeCode(r.resolvedRepCode || r.repCode || '');
      const repKey = (repCode ? canonicalCompareCode(repCode) : '') || '(بدون كود)';
      const repEntry = repAgg.get(repKey) ?? {
        code: repCode || repKey,
        name: r.resolvedRepName || (repCode ? `مندوب ${repCode}` : 'بدون كود مندوب'),
        sectorName: sec,
        vfCount: 0,
        vfSales: 0,
        zsCount: 0,
        zsSales: 0,
      };
      if (repEntry.sectorName === 'غير مرتبط بقطاع' && sec !== 'غير مرتبط بقطاع') {
        repEntry.sectorName = sec;
      }
      if (isVf) {
        repEntry.vfCount++;
        repEntry.vfSales += r.salesValue;
      } else {
        repEntry.zsCount++;
        repEntry.zsSales += r.salesValue;
      }
      repAgg.set(repKey, repEntry);

      // Payer / Chain + VF05N Branches bucket
      const entCode = canonicalCompareCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون كود عميل)';
      const entName = r.resolvedChainName || r.payerName || r.payerCode || entCode;
      const entEntry = entityAgg.get(entCode) ?? {
        code: r.payerCode || entCode,
        name: entName,
        sectorName: sec,
        vfCount: 0,
        vfSales: 0,
        zsCount: 0,
        zsSales: 0,
        vfBranches: new Map<string, { label: string; absSales: number }>(),
      };
      if (isVf) {
        entEntry.vfCount++;
        entEntry.vfSales += r.salesValue;
        const brCode = r.resolvedBranchCode || r.soldToCode;
        const brName = r.resolvedBranchName || r.soldToName || brCode;
        if (brCode || brName) {
          const bKey = brCode || brName;
          const curBr = entEntry.vfBranches.get(bKey) ?? {
            label: brName && brCode && brName !== brCode ? `${brName} (${brCode})` : brName || brCode,
            absSales: 0,
          };
          curBr.absSales += Math.abs(r.salesValue);
          entEntry.vfBranches.set(bKey, curBr);
        }
      } else {
        entEntry.zsCount++;
        entEntry.zsSales += r.salesValue;
      }
      entityAgg.set(entCode, entEntry);

      // Doc / Reference matching
      if (matchMode !== 'unavailable') {
        const canonDoc = canonicalCompareCode(r.docNumber);
        const dKey =
          matchMode === 'document'
            ? canonDoc || '(بدون رقم مستند)'
            : `${canonicalCompareCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون عميل)'} · ${r.billingDate || r.monthKey}`;
        const dEntry = docAgg.get(dKey) ?? {
          key: matchMode === 'document' ? normalizeCode(r.docNumber) || dKey : dKey,
          sectorName: sec,
          entityLabel: r.resolvedBranchName || r.resolvedChainName || r.payerName || r.payerCode || 'غير محدد',
          repName: r.resolvedRepName || r.repCode || 'غير محدد',
          billingType: r.billingType || (isRet ? 'مرتجع' : 'مبيعات'),
          vfCount: 0,
          zsCount: 0,
          vfSales: 0,
          zsSales: 0,
        };
        if (dEntry.sectorName === 'غير مرتبط بقطاع' && sec !== 'غير مرتبط بقطاع') {
          dEntry.sectorName = sec;
        }
        if (isVf) {
          dEntry.vfCount++;
          dEntry.vfSales += r.salesValue;
          if (r.resolvedBranchName) dEntry.entityLabel = r.resolvedBranchName;
        } else {
          dEntry.zsCount++;
          dEntry.zsSales += r.salesValue;
        }
        docAgg.set(dKey, dEntry);
      }
    };

    for (const r of vf05nRows) accumulateRow(r, true);
    for (const r of zsalesRows) accumulateRow(r, false);

    positiveSales.vf05nSales = Number(positiveSales.vf05nSales.toFixed(2));
    positiveSales.zsalesSales = Number(positiveSales.zsalesSales.toFixed(2));
    positiveSales.diff = Number((positiveSales.vf05nSales - positiveSales.zsalesSales).toFixed(2));

    returnsSummary.vf05nSales = Number(returnsSummary.vf05nSales.toFixed(2));
    returnsSummary.zsalesSales = Number(returnsSummary.zsalesSales.toFixed(2));
    returnsSummary.diff = Number((returnsSummary.vf05nSales - returnsSummary.zsalesSales).toFixed(2));

    const bySector: SourceMismatchSectorRow[] = Array.from(sectorAgg.entries())
      .map(([sectorName, s]) => {
        const vfSales = Number(s.vfSales.toFixed(2));
        const zsSales = Number(s.zsSales.toFixed(2));
        const diff = Number((vfSales - zsSales).toFixed(2));
        const absDiff = Math.abs(diff);
        const severity: SourceMismatchSectorRow['severity'] =
          absDiff <= 0.05 ? 'matched' : absDiff <= ROUNDING_EPSILON ? 'rounding' : 'material';
        return {
          sectorName,
          vf05nCount: s.vfCount,
          vf05nSales: vfSales,
          zsalesCount: s.zsCount,
          zsalesSales: zsSales,
          diff,
          severity,
        };
      })
      .sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));

    const byBillingType: SourceMismatchBillingTypeRow[] = Array.from(billingTypeAgg.entries())
      .map(([key, b]) => {
        const vfSales = Number(b.vfSales.toFixed(2));
        const zsSales = Number(b.zsSales.toFixed(2));
        const diff = Number((vfSales - zsSales).toFixed(2));
        let label = b.label;
        if (!bothHaveBillingType && hasBillingTypeColumn) {
          const tags: string[] = [];
          const vfTags = key === '__RETURNS__' ? observedVfReturnTypes : observedVfSalesTypes;
          const zsTags = key === '__RETURNS__' ? observedZsReturnTypes : observedZsSalesTypes;
          if (vfTags.size > 0) tags.push(`VF05N: ${Array.from(vfTags).slice(0, 4).join(', ')}`);
          if (zsTags.size > 0) tags.push(`Zsales: ${Array.from(zsTags).slice(0, 4).join(', ')}`);
          if (tags.length > 0) label = `${label} (${tags.join(' | ')})`;
        }
        const kind: SourceMismatchBillingTypeRow['kind'] =
          b.hasPos && b.hasNeg ? 'mixed' : b.hasNeg ? 'return' : 'sales';
        return {
          key,
          label,
          kind,
          vf05nCount: b.vfCount,
          vf05nSales: vfSales,
          zsalesCount: b.zsCount,
          zsalesSales: zsSales,
          diff,
        };
      })
      .sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));

    const allAffectedReps: SourceMismatchEntityRow[] = Array.from(repAgg.values())
      .map((rp) => {
        const vfSales = Number(rp.vfSales.toFixed(2));
        const zsSales = Number(rp.zsSales.toFixed(2));
        const diff = Number((vfSales - zsSales).toFixed(2));
        return {
          code: rp.code,
          name: rp.name,
          sectorName: rp.sectorName,
          vf05nCount: rp.vfCount,
          vf05nSales: vfSales,
          zsalesCount: rp.zsCount,
          zsalesSales: zsSales,
          diff,
        };
      })
      .filter((rp) => Math.abs(rp.diff) > 0.01)
      .sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));

    const allAffectedEntities: SourceMismatchEntityRow[] = Array.from(entityAgg.values())
      .map((ent) => {
        const vfSales = Number(ent.vfSales.toFixed(2));
        const zsSales = Number(ent.zsSales.toFixed(2));
        const diff = Number((vfSales - zsSales).toFixed(2));
        const sortedBranches = Array.from(ent.vfBranches.values()).sort((a, b) => b.absSales - a.absSales);
        const branchHint =
          sortedBranches.length > 0
            ? `فروع VF05N: ${sortedBranches
                .slice(0, 2)
                .map((b) => b.label)
                .join('، ')}${sortedBranches.length > 2 ? ` (+${sortedBranches.length - 2})` : ''}`
            : undefined;
        return {
          code: ent.code,
          name: ent.name,
          sectorName: ent.sectorName,
          subLabel: branchHint,
          vf05nCount: ent.vfCount,
          vf05nSales: vfSales,
          zsalesCount: ent.zsCount,
          zsalesSales: zsSales,
          diff,
        };
      })
      .filter((ent) => Math.abs(ent.diff) > 0.01)
      .sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));

    let totalMatchedExactCount = 0;
    let roundingDiffCount = 0;
    let roundingDiffTotal = 0;
    let materialDiffCount = 0;
    let materialDiffTotal = 0;
    let vf05nOnlyCount = 0;
    let vf05nOnlyTotal = 0;
    let zsalesOnlyCount = 0;
    let zsalesOnlyTotal = 0;
    const discrepantDocs: SourceMismatchDocSample[] = [];

    for (const d of docAgg.values()) {
      const vfSales = Number(d.vfSales.toFixed(2));
      const zsSales = Number(d.zsSales.toFixed(2));
      const diff = Number((vfSales - zsSales).toFixed(2));
      const absDiff = Math.abs(diff);

      if (d.vfCount > 0 && d.zsCount === 0) {
        vf05nOnlyCount++;
        vf05nOnlyTotal += vfSales;
        discrepantDocs.push({
          key: d.key,
          kind: 'vf05n_only',
          sectorName: d.sectorName,
          entityLabel: d.entityLabel,
          repName: d.repName,
          billingType: d.billingType,
          vf05nCount: d.vfCount,
          zsalesCount: 0,
          vf05nSales: vfSales,
          zsalesSales: 0,
          diff,
        });
      } else if (d.zsCount > 0 && d.vfCount === 0) {
        zsalesOnlyCount++;
        zsalesOnlyTotal += zsSales;
        discrepantDocs.push({
          key: d.key,
          kind: 'zsales_only',
          sectorName: d.sectorName,
          entityLabel: d.entityLabel,
          repName: d.repName,
          billingType: d.billingType,
          vf05nCount: 0,
          zsalesCount: d.zsCount,
          vf05nSales: 0,
          zsalesSales: zsSales,
          diff,
        });
      } else if (absDiff <= 0.01) {
        totalMatchedExactCount++;
      } else if (absDiff <= ROUNDING_EPSILON) {
        roundingDiffCount++;
        roundingDiffTotal += diff;
        discrepantDocs.push({
          key: d.key,
          kind: 'rounding_diff',
          sectorName: d.sectorName,
          entityLabel: d.entityLabel,
          repName: d.repName,
          billingType: d.billingType,
          vf05nCount: d.vfCount,
          zsalesCount: d.zsCount,
          vf05nSales: vfSales,
          zsalesSales: zsSales,
          diff,
        });
      } else {
        materialDiffCount++;
        materialDiffTotal += diff;
        discrepantDocs.push({
          key: d.key,
          kind: 'material_diff',
          sectorName: d.sectorName,
          entityLabel: d.entityLabel,
          repName: d.repName,
          billingType: d.billingType,
          vf05nCount: d.vfCount,
          zsalesCount: d.zsCount,
          vf05nSales: vfSales,
          zsalesSales: zsSales,
          diff,
        });
      }
    }

    const kindPriority: Record<SourceMismatchDocSample['kind'], number> = {
      vf05n_only: 0,
      zsales_only: 1,
      material_diff: 2,
      rounding_diff: 3,
    };
    discrepantDocs.sort((a, b) => {
      const aMat = a.kind === 'rounding_diff' ? 1 : 0;
      const bMat = b.kind === 'rounding_diff' ? 1 : 0;
      if (aMat !== bMat) return aMat - bMat;
      const diffDelta = Math.abs(b.diff) - Math.abs(a.diff);
      if (Math.abs(diffDelta) > 0.01) return diffDelta;
      return kindPriority[a.kind] - kindPriority[b.kind];
    });

    const hasMaterial =
      vf05nOnlyCount > 0 ||
      zsalesOnlyCount > 0 ||
      materialDiffCount > 0 ||
      (matchMode === 'unavailable' && Math.abs(salesDiff) > ROUNDING_EPSILON);
    const hasRounding = roundingDiffCount > 0 || (matchMode === 'unavailable' && Math.abs(salesDiff) <= ROUNDING_EPSILON);
    const overallClassification: SourceMismatchBreakdown['classification'] =
      hasMaterial && hasRounding ? 'mixed' : hasMaterial ? 'material' : 'rounding';

    mismatchBreakdown = {
      totalDiff: salesDiff,
      classification: overallClassification,
      roundingThreshold: ROUNDING_EPSILON,
      hasBillingTypeColumn,
      salesVsReturns: {
        positiveSales,
        returns: returnsSummary,
      },
      bySector,
      byBillingType,
      topAffectedReps: allAffectedReps.slice(0, 15),
      totalAffectedRepsCount: allAffectedReps.length,
      topAffectedEntities: allAffectedEntities.slice(0, 15),
      totalAffectedEntitiesCount: allAffectedEntities.length,
      entityScopeLabel: 'السلاسل / الفروع والعملاء (Payer / Customer)',
      docReconciliation: {
        mode: matchMode,
        modeLabel: matchModeLabel,
        totalMatchedExactCount,
        roundingDiffCount,
        roundingDiffTotal: Number(roundingDiffTotal.toFixed(2)),
        materialDiffCount,
        materialDiffTotal: Number(materialDiffTotal.toFixed(2)),
        vf05nOnlyCount,
        vf05nOnlyTotal: Number(vf05nOnlyTotal.toFixed(2)),
        zsalesOnlyCount,
        zsalesOnlyTotal: Number(zsalesOnlyTotal.toFixed(2)),
        sampleItems: discrepantDocs.slice(0, 25),
      },
    };
  }

  // Link diagnostics on VF05N
  let vf05nSectorLinked = 0;
  let vf05nBranchLinked = 0;
  const unlinkedBranchAgg = new Map<string, { soldToCode: string; soldToName: string; rowCount: number; salesTotal: number }>();
  const unlinkedSectorAgg = new Map<string, { payerCode: string; payerName: string; rowCount: number; salesTotal: number }>();

  for (const r of vf05nRows) {
    if (r.resolvedSector) {
      vf05nSectorLinked++;
    } else {
      const key = r.payerCode || '(بدون كود)';
      const cur = unlinkedSectorAgg.get(key) ?? {
        payerCode: key,
        payerName: r.payerName || 'غير محدد',
        rowCount: 0,
        salesTotal: 0,
      };
      cur.rowCount++;
      cur.salesTotal += r.salesValue;
      unlinkedSectorAgg.set(key, cur);
    }

    if (r.resolvedBranchCode) {
      vf05nBranchLinked++;
    } else {
      const key = r.soldToCode || '(بدون كود)';
      const cur = unlinkedBranchAgg.get(key) ?? {
        soldToCode: key,
        soldToName: r.soldToName || 'غير محدد',
        rowCount: 0,
        salesTotal: 0,
      };
      cur.rowCount++;
      cur.salesTotal += r.salesValue;
      unlinkedBranchAgg.set(key, cur);
    }
  }

  const unlinkedBranchCodes = Array.from(unlinkedBranchAgg.values()).sort((a, b) => b.rowCount - a.rowCount);
  const unlinkedSectorCodes = Array.from(unlinkedSectorAgg.values()).sort((a, b) => b.rowCount - a.rowCount);

  if (unlinkedBranchCodes.length > 0) {
    const totalUnlinked = vf05nRows.length - vf05nBranchLinked;
    warnings.push({
      severity: 'warning',
      sheet: 'VF05N (2)',
      code: 'UNLINKED_BRANCHES',
      message: `تم ربط ${vf05nBranchLinked} سجلًا بالفروع من أصل ${vf05nRows.length}، وهناك ${totalUnlinked} سجلًا غير مرتبط بفرع (سيتم عرضها ضمن السجلات غير المرتبطة دون إسناد تخميني).`,
      details: unlinkedBranchCodes
        .slice(0, 15)
        .map((u) => `كود ${u.soldToCode} (${u.soldToName}): ${u.rowCount} سجل - ${u.salesTotal.toFixed(2)} EGP`),
    });
  }

  if (unlinkedSectorCodes.length > 0) {
    const totalUnlinked = vf05nRows.length - vf05nSectorLinked;
    warnings.push({
      severity: 'warning',
      sheet: 'VF05N (2)',
      code: 'UNLINKED_SECTORS',
      message: `يوجد ${totalUnlinked} سجلًا في VF05N غير مرتبط بقطاع عبر عمود Payer (كود السلسلة).`,
      details: unlinkedSectorCodes
        .slice(0, 15)
        .map((u) => `Payer ${u.payerCode} (${u.payerName}): ${u.rowCount} سجل - ${u.salesTotal.toFixed(2)} EGP`),
    });
  }

  const existingPeriodSet = new Set(existingPeriods.map((p) => String(p || '').trim()).filter(Boolean));
  const periodMap = new Map<string, ImportPeriodSummary>();
  for (const r of [...vf05nRows, ...zsalesRows]) {
    const key = r.monthKey || extractMonthKey(r.billingDate);
    const cur = periodMap.get(key) ?? {
      period: key,
      vf05nCount: 0,
      vf05nSalesTotal: 0,
      vf05nNetSalesTotal: 0,
      zsalesCount: 0,
      zsalesSalesTotal: 0,
      zsalesNetSalesTotal: 0,
      action: existingPeriodSet.has(key) ? ('replace' as const) : ('add' as const),
    };
    if (r.sourceType === 'VF05N') {
      cur.vf05nCount += 1;
      cur.vf05nSalesTotal = Number((cur.vf05nSalesTotal + r.salesValue).toFixed(2));
      cur.vf05nNetSalesTotal = Number((cur.vf05nNetSalesTotal + r.netSalesValue).toFixed(2));
    } else {
      cur.zsalesCount += 1;
      cur.zsalesSalesTotal = Number((cur.zsalesSalesTotal + r.salesValue).toFixed(2));
      cur.zsalesNetSalesTotal = Number((cur.zsalesNetSalesTotal + r.netSalesValue).toFixed(2));
    }
    periodMap.set(key, cur);
  }
  const periodsDetected = Array.from(periodMap.values()).sort((a, b) => {
    if (a.period === 'UNSPECIFIED') return 1;
    if (b.period === 'UNSPECIFIED') return -1;
    return a.period.localeCompare(b.period);
  });

  const hasGlobalCategoryTargetsSheet = categoryTargetSheets.some((sName) => inferSectorFromName(sName) === '');
  const categoryTargetSectors = Array.from(
    new Set(
      [
        ...categoryTargetSheets.map((sName) => inferSectorFromName(sName)).filter(Boolean),
        ...dedupedCategoryTargetsList.map((ct) => canonicalizeSectorName(ct.sectorName)).filter(Boolean),
      ]
    )
  );

  // ==================== COMPREHENSIVE 6-LEVEL DIAGNOSTIC AUDIT (NON-BLOCKING) ====================
  const buildComprehensiveAudit = (): ComprehensiveAuditReport => {
    const effSectorsSet = new Set<string>(ORIGINAL_SECTORS);
    for (const s of sectorsList) {
      const canon = canonicalizeSectorName(s.sectorName);
      if (canon) effSectorsSet.add(canon);
    }

    const effChainsMap = new Map<string, AuditChainEntry>();
    const effChainsTrimmed = new Map<string, AuditChainEntry>();
    const effChainsByName = new Map<string, AuditChainEntry>();
    const addEffChain = (entry: AuditChainEntry) => {
      const key = normalizeCode(entry.chainCode);
      if (!key) return;
      effChainsMap.set(key, entry);
      const trimmed = canonicalCompareCode(key);
      if (trimmed) effChainsTrimmed.set(trimmed, entry);
      const nName = normalizeArabic(entry.chainName);
      if (nName) effChainsByName.set(nName, entry);
    };

    const effBranchesMap = new Map<string, AuditEffBranch>();
    const effBranchesByCode = new Map<string, AuditEffBranch>();
    const effBranchesTrimmed = new Map<string, AuditEffBranch>();
    const effBranchesBySectorCode = new Map<string, AuditEffBranch>();
    const addEffBranch = (entry: AuditEffBranch) => {
      const key = normalizeCode(entry.branchCode);
      if (!key) return;
      const sec = canonicalizeSectorName(entry.sectorName);
      const canon = canonicalCompareCode(key);
      const pKey = String(entry.periodKey || '').trim();
      effBranchesMap.set(`${canon}::${sec}::${pKey}`, entry);
      if (sec && canon) {
        const prevSec = effBranchesBySectorCode.get(`${sec}::${canon}`);
        if (!prevSec || pKey >= String(prevSec.periodKey || '').trim()) {
          effBranchesBySectorCode.set(`${sec}::${canon}`, entry);
        }
      }
      const prevCode = effBranchesByCode.get(key);
      if (!prevCode || pKey >= String(prevCode.periodKey || '').trim()) {
        effBranchesByCode.set(key, entry);
      }
      if (canon) {
        const prevTrim = effBranchesTrimmed.get(canon);
        if (!prevTrim || pKey >= String(prevTrim.periodKey || '').trim()) {
          effBranchesTrimmed.set(canon, entry);
        }
      }
    };

    const effRepsMap = new Map<string, AuditEffRep>();
    const effRepsTrimmed = new Map<string, AuditEffRep>();
    const addEffRep = (entry: AuditEffRep) => {
      const key = normalizeCode(entry.repCode);
      if (!key) return;
      effRepsMap.set(key, entry);
      const trimmed = canonicalCompareCode(key);
      if (trimmed) effRepsTrimmed.set(trimmed, entry);
    };

    const effItemsMap = new Map<string, AuditItemDef>();
    const effItemsTrimmed = new Map<string, AuditItemDef>();
    const addEffItem = (entry: AuditItemDef) => {
      const key = normalizeCode(entry.itemCode);
      if (!key) return;
      effItemsMap.set(key, entry);
      const trimmed = canonicalCompareCode(key);
      if (trimmed) effItemsTrimmed.set(trimmed, entry);
    };

    const effCatTargetsMap = new Map<string, AuditCategoryTarget>();
    let activeCompItems: AuditCompItem[] = [];

    if (db) {
      try {
        const prevBatch = db
          .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
          .get() as { id: number } | undefined;
        if (prevBatch) {
          const prevSectors = db
            .prepare(`SELECT sector_name FROM sectors WHERE batch_id = ?`)
            .all(prevBatch.id) as Array<{ sector_name: string }>;
          for (const s of prevSectors) {
            const canon = canonicalizeSectorName(s.sector_name);
            if (canon) effSectorsSet.add(canon);
          }

          const prevChains = db
            .prepare(`SELECT chain_code, chain_name, department_name, sector_name, supervisor_name FROM departments_chains WHERE batch_id = ?`)
            .all(prevBatch.id) as Array<{
            chain_code: string;
            chain_name: string;
            department_name: string;
            sector_name: string;
            supervisor_name: string;
          }>;
          for (const c of prevChains) {
            const dept = String(c.department_name || '').trim();
            addEffChain({
              chainCode: normalizeCode(c.chain_code),
              chainName: c.chain_name || c.chain_code,
              departmentName: dept,
              sectorName: canonicalizeSectorName(c.sector_name),
              supervisorName: c.supervisor_name || '',
              hasExplicitDept: Boolean(dept),
            });
          }

          const prevBranches = db
            .prepare(
              `SELECT branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name,
                      COALESCE(period_key, '') AS period_key
               FROM branches WHERE batch_id = ?`
            )
            .all(prevBatch.id) as Array<{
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
          const sortedPrevBranches = [...prevBranches].sort((a, b) =>
            String(a.period_key || '').trim().localeCompare(String(b.period_key || '').trim())
          );
          const incomingMonthKeys = new Set(
            periodsDetected.map((p) => p.period).filter((p) => /^\d{4}-\d{2}$/.test(p))
          );
          const maxIncomingMonth = Array.from(incomingMonthKeys).sort().pop() || '';
          for (const b of sortedPrevBranches) {
            const pKey = String(b.period_key || '').trim();
            // Do not let future-period rows contaminate an earlier-period validation audit
            if (maxIncomingMonth && /^\d{4}-\d{2}$/.test(pKey) && pKey > maxIncomingMonth) {
              continue;
            }
            addEffBranch({
              branchCode: normalizeCode(b.branch_code),
              branchName: b.branch_name || b.branch_code,
              sectorName: canonicalizeSectorName(b.sector_name),
              branchTarget: Number(b.branch_target || 0),
              chainCode: normalizeCode(b.chain_code || ''),
              chainName: b.chain_name || '',
              repCode: normalizeCode(b.rep_code || ''),
              repName: b.rep_name || '',
              supervisorName: b.supervisor_name || '',
              periodKey: pKey,
            });
          }

          const prevReps = db
            .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status FROM sales_reps WHERE batch_id = ?`)
            .all(prevBatch.id) as Array<{
            rep_code: string;
            rep_name: string;
            sector_name: string | null;
            supervisor_name: string | null;
            monthly_target: number;
            rep_status: string | null;
          }>;
          for (const r of prevReps) {
            addEffRep({
              repCode: normalizeCode(r.rep_code),
              repName: r.rep_name || r.rep_code,
              sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
              supervisorName: r.supervisor_name || '',
              monthlyTarget: Number(r.monthly_target || 0),
              repStatus: r.rep_status ?? null,
            });
          }

          const prevItems = db
            .prepare(
              `SELECT item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category
               FROM items WHERE batch_id = ?`
            )
            .all(prevBatch.id) as Array<{
            item_code: string;
            item_name: string;
            category_name: string | null;
            brand_name: string | null;
            unit_name: string | null;
            chains_category: string;
            army_category: string;
            top_retail_category: string;
          }>;
          for (const it of prevItems) {
            addEffItem({
              itemCode: normalizeCode(it.item_code),
              itemName: it.item_name || it.item_code,
              categoryName: it.category_name || '',
              brandName: it.brand_name || '',
              unitName: it.unit_name || '',
              chainsCategory: it.chains_category || '',
              armyCategory: it.army_category || '',
              topRetailCategory: it.top_retail_category || '',
            });
          }

          const prevCatTargets = db
            .prepare(`SELECT sector_name, job_title, employee_code, employee_name, category_name, target_value FROM category_targets WHERE batch_id = ?`)
            .all(prevBatch.id) as Array<{
            sector_name: string;
            job_title: string;
            employee_code: string;
            employee_name: string;
            category_name: string;
            target_value: number;
          }>;
          const replacedCatSectors = new Set(categoryTargetSectors);
          const hasCatSheet = categoryTargetSheets.length > 0;
          if (!hasCatSheet || !hasGlobalCategoryTargetsSheet) {
            for (const ct of prevCatTargets) {
              const canonSec = canonicalizeSectorName(ct.sector_name || '');
              if (hasCatSheet && canonSec && replacedCatSectors.has(canonSec)) continue;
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
          }
        }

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
        // Ignore optional DB lookup failure during validation
      }
    }

    for (const c of chainsList) addEffChain(c);
    for (const b of branchesList) addEffBranch(b);
    for (const r of repsList) addEffRep(r);
    for (const it of itemsList) addEffItem(it);
    for (const ct of dedupedCategoryTargetsList) {
      const k = `${ct.sectorName}\u0000${ct.jobTitle}\u0000${ct.employeeName}\u0000${ct.categoryName}`;
      effCatTargetsMap.set(k, ct);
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
      invalidCatTargetKeys,
    });
  };

  const comprehensiveAudit = buildComprehensiveAudit();

  const totalSectorTargets = sectorsList.reduce((acc, s) => acc + s.monthlyTarget, 0);
  const directBranchesTargetTotal = branchesList.reduce((acc, b) => acc + b.branchTarget, 0);

  const validationToken = globalThis.crypto.randomUUID();
  const canCommit = errors.length === 0;

  const report: ImportValidationReport = {
    validationToken,
    filename,
    valid: canCommit,
    canCommit,
    errors,
    warnings,
    sheets: sheetsSummary,
    comparison: {
      vf05n: vf05nSum,
      zsales: zsalesSum,
      salesDifference: salesDiff,
      netSalesDifference: netSalesDiff,
      taxDifference: taxDiff,
      isMatched,
      mismatchBreakdown,
    },
    periodsDetected,
    linkStats: {
      vf05nTotalRows: vf05nRows.length,
      vf05nSectorLinkedRows: vf05nSectorLinked,
      vf05nSectorUnlinkedRows: vf05nRows.length - vf05nSectorLinked,
      vf05nBranchLinkedRows: vf05nBranchLinked,
      vf05nBranchUnlinkedRows: vf05nRows.length - vf05nBranchLinked,
      unlinkedBranchCodes,
      unlinkedSectorCodes,
    },
    targetsSummary: {
      sectors: sectorsList.map((s) => ({ sectorName: s.sectorName, target: s.monthlyTarget })),
      totalSectorTargets: Number(totalSectorTargets.toFixed(2)),
      directBranchesTargetTotal: Number(directBranchesTargetTotal.toFixed(2)),
      directBranchCount: branchesList.length,
    },
    usersFound: importedUsers.map((u) => ({
      username: u.username,
      fullName: u.fullName,
      role: u.role,
      allowedSectors: u.allowedSectors,
    })),
    comprehensiveAudit,
  };

  const distinctRealIncomingMonths = periodsDetected
    .map((p) => p.period)
    .filter((p) => /^\d{4}-\d{2}$/.test(p));
  if (sectorTargetMissingPeriodCount > 0 && distinctRealIncomingMonths.length > 1) {
    warnings.push({
      severity: 'warning',
      sheet: 'اهداف القطاعات',
      code: 'SECTOR_TARGET_MISSING_PERIOD',
      message: `تم رصد ${sectorTargetMissingPeriodCount} صف في «اهداف القطاعات» بدون تحديد عمود الفترة (YYYY-MM) رغم وجود أكثر من شهر في الملف (${distinctRealIncomingMonths.join('، ')}). يُنصح بتحديد الشهر صراحةً لكل هدف قطاع لضمان العزل الشهري التام.`,
    });
  }

  if (canCommit) {
    saveStagedImport(db, {
      validationToken,
      filename,
      createdAtMs: Date.now(),
      report,
      sectors: sectorsList,
      sectorPeriodTargets: Array.from(explicitSectorPeriodTargetMap.values()),
      chains: chainsList,
      branches: branchesList,
      reps: repsList,
      items: itemsList,
      categoryTargets: dedupedCategoryTargetsList,
      entityPeriodHistory: periodHistoryEntries,
      hasCategoryTargetsSheet: categoryTargetSheets.length > 0,
      hasGlobalCategoryTargetsSheet,
      categoryTargetSectors,
      salesRecords: [...vf05nRows, ...zsalesRows],
      importedUsers,
    });
  }

  return report;
}
