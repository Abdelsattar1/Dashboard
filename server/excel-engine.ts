// Thin facade over modular excel engine components in server/excel/*.
// Preserves full backward compatibility for all existing imports.
export {
  ORIGINAL_SECTORS,
  REQUIRED_SHEETS,
  canonicalCompareCode,
  canonicalizeSectorName,
  excelSerialToIsoDate,
  extractBillingMonthAndDate,
  extractMonthKey,
  getActiveSalesPeriods,
  normalizeArabic,
  normalizeArabicName,
  normalizeCode,
  parseNumericValue,
  parseSalesPeriodFromCell,
  stripLeadingZeros,
} from './excel/sheet-utils.ts';

export {
  createPeriodHistoryIndex,
  loadEntityPeriodIndex,
  type EntityPeriodHistoryEntry,
  type PeriodHistoryIndex,
} from './excel/period-history.ts';

export {
  assignSalesDeltaMetadata,
  buildSalesCompositeKey,
  buildSalesContentHash,
  sha256Hex,
} from './excel/delta-hash.ts';

export {
  buildActiveBatchComprehensiveAudit,
  computeComprehensiveAuditReport,
  type AuditCategoryTarget,
  type AuditChainEntry,
  type AuditCompItem,
  type AuditEffBranch,
  type AuditEffRep,
  type AuditItemDef,
  type AuditSalesRow,
  type ComprehensiveAuditInputs,
} from './excel/comprehensive-audit.ts';

export { validateExcelBuffer } from './excel/validator.ts';
export { commitValidatedImport, rollbackToBatch } from './excel/importer.ts';
export { generateStandardTemplateWorkbook } from './excel/template-builder.ts';
