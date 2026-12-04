import type {
  ComprehensiveAuditReport,
  ValidationDiagnosticLevel,
} from '../types/bi';
import {
  buildExportFilename,
  exportToExcel,
  type ExcelSheetSpec,
  type ExportColumn,
  type ExportRowData,
} from './exporters';
import { formatDateTime, formatNum } from './format';

export type ValidationDiagnosticExample = ValidationDiagnosticLevel['examples'][number];

export function sortAuditExamples(
  examples: ValidationDiagnosticExample[]
): ValidationDiagnosticExample[] {
  return [...examples].sort(
    (a, b) =>
      Math.abs(b.salesValue) - Math.abs(a.salesValue) ||
      b.recordCount - a.recordCount ||
      String(a.codeOrName || '').localeCompare(String(b.codeOrName || ''), 'ar')
  );
}

const AUDIT_LEVEL_COLUMNS: ExportColumn[] = [
  { header: 'الكود / الاسم المحدد', key: 'codeOrName', type: 'string', minWidth: 28 },
  { header: 'نوع الخلل أو النقص', key: 'issueType', type: 'string', minWidth: 28 },
  { header: 'التفاصيل والمصدر', key: 'detail', type: 'string', minWidth: 42 },
  { header: 'عدد السجلات المتأثرة', key: 'recordCount', type: 'integer', minWidth: 18 },
  { header: 'القيمة المالية المتأثرة', key: 'salesValue', type: 'currency', minWidth: 22 },
];

export function exportAuditLevelToExcel(
  lvl: ValidationDiagnosticLevel,
  sourceName?: string
): void {
  const sortedExamples = sortAuditExamples(lvl.examples);
  const rows: ExportRowData[] = sortedExamples.map((ex) => ({
    codeOrName: ex.codeOrName,
    issueType: ex.issueType,
    detail: ex.detail,
    recordCount: ex.recordCount,
    salesValue: ex.salesValue,
  }));
  const totalRecordCount = sortedExamples.reduce((s, ex) => s + ex.recordCount, 0);
  const totalSalesValue = Number(sortedExamples.reduce((s, ex) => s + ex.salesValue, 0).toFixed(2));
  const sourceTag = sourceName ? sourceName.replace(/\.[^.]+$/, '') : undefined;

  exportToExcel({
    filename: buildExportFilename(`فحص_${lvl.title}`, sourceTag ? [sourceTag] : [], 'xlsx'),
    sheets: [
      {
        name: lvl.title,
        title: `تقرير الفحص التشخيصي — ${lvl.title}`,
        subtitle: `${lvl.subtitle}${sourceName ? ` | المصدر: ${sourceName}` : ''}`,
        summaryPairs: [
          { label: 'مصدر البيانات المفحوص', value: sourceName || 'الدفعة النشطة الحالية', type: 'string' },
          { label: 'إجمالي السجلات المفحوصة', value: lvl.checkedRecords, type: 'integer' },
          { label: 'عدد القيم / الأكواد غير المطابقة', value: sortedExamples.length, type: 'integer' },
          { label: 'إجمالي السجلات المتأثرة', value: totalRecordCount, type: 'integer' },
          { label: 'إجمالي القيمة المالية المتأثرة', value: totalSalesValue, type: 'currency' },
        ],
        columns: AUDIT_LEVEL_COLUMNS,
        rows,
        totalRow: {
          codeOrName: `الإجمالي (${formatNum(sortedExamples.length)} قيمة / كود)`,
          issueType: lvl.title,
          detail: 'إجمالي القيم والسجلات غير المطابقة في هذا المستوى',
          recordCount: totalRecordCount,
          salesValue: totalSalesValue,
        },
      },
    ],
  });
}

export function exportFullComprehensiveAuditToExcel(
  audit: ComprehensiveAuditReport,
  sourceName?: string
): void {
  const displaySource = sourceName || 'الدفعة النشطة الحالية';
  const totalFinancialImpact = Number(
    audit.levels.reduce((s, l) => s + l.affectedSalesValue, 0).toFixed(2)
  );
  const totalDistinctIssues = audit.levels.reduce((s, l) => s + l.examples.length, 0);

  const summarySheet: ExcelSheetSpec = {
    name: 'ملخص المستويات الستة',
    title: 'تقرير الفحص التشخيصي الشامل لمستويات النظام الستة',
    subtitle: `مصدر البيانات: ${displaySource} | تاريخ الفحص: ${formatDateTime(audit.checkedAt)}`,
    summaryPairs: [
      { label: 'مصدر البيانات المفحوص', value: displaySource, type: 'string' },
      { label: 'المستويات السليمة', value: `${audit.cleanLevelsCount} / ${audit.levels.length}`, type: 'string' },
      { label: 'المستويات ذات الملاحظات', value: audit.warningLevelsCount, type: 'integer' },
      { label: 'إجمالي سجلات المبيعات المفحوصة', value: audit.totalSalesRecordsScanned, type: 'integer' },
      { label: 'إجمالي المراجع التعريفية المفحوصة', value: audit.totalMasterEntitiesScanned, type: 'integer' },
      { label: 'إجمالي الأكواد / الحالات غير المطابقة', value: totalDistinctIssues, type: 'integer' },
      { label: 'إجمالي السجلات المتأثرة', value: audit.totalAffectedRecords, type: 'integer' },
      { label: 'إجمالي القيمة المالية المتأثرة', value: totalFinancialImpact, type: 'currency' },
    ],
    columns: [
      { header: 'المستوى', key: 'title', type: 'string', minWidth: 32 },
      { header: 'الحالة', key: 'status', type: 'string', minWidth: 18 },
      { header: 'السجلات المفحوصة', key: 'checkedRecords', type: 'integer', minWidth: 16 },
      { header: 'السجلات المتأثرة', key: 'affectedRecords', type: 'integer', minWidth: 16 },
      { header: 'عدد الحالات غير المطابقة', key: 'distinctIssueCount', type: 'integer', minWidth: 18 },
      { header: 'القيمة المالية المتأثرة', key: 'affectedSalesValue', type: 'currency', minWidth: 20 },
      { header: 'الوصف', key: 'subtitle', type: 'string', minWidth: 34 },
      { header: 'ملخص النتيجة', key: 'summaryMessage', type: 'string', minWidth: 38 },
    ],
    rows: audit.levels.map((l) => ({
      title: l.title,
      status: l.hasIssues ? 'توجد ملاحظات' : 'سليم ومطابق',
      checkedRecords: l.checkedRecords,
      affectedRecords: l.affectedRecords,
      distinctIssueCount: l.examples.length,
      affectedSalesValue: l.affectedSalesValue,
      subtitle: l.subtitle,
      summaryMessage: l.summaryMessage,
    })),
    totalRow: {
      title: 'الإجمالي العام',
      status: audit.hasAnyIssues ? `${audit.warningLevelsCount} مستويات بملاحظات` : 'الكل سليم',
      checkedRecords: audit.levels.reduce((s, l) => s + l.checkedRecords, 0),
      affectedRecords: audit.totalAffectedRecords,
      distinctIssueCount: totalDistinctIssues,
      affectedSalesValue: totalFinancialImpact,
      subtitle: '',
      summaryMessage: '',
    },
  };

  const sheets: ExcelSheetSpec[] = [summarySheet];

  const consolidatedRows: ExportRowData[] = [];
  for (const lvl of audit.levels) {
    if (lvl.examples.length === 0) continue;
    const sortedExamples = sortAuditExamples(lvl.examples);
    for (const ex of sortedExamples) {
      consolidatedRows.push({
        levelTitle: lvl.title,
        codeOrName: ex.codeOrName,
        issueType: ex.issueType,
        detail: ex.detail,
        recordCount: ex.recordCount,
        salesValue: ex.salesValue,
      });
    }
  }

  if (consolidatedRows.length > 0) {
    const consolidatedTotalRecords = consolidatedRows.reduce(
      (s, r) => s + Number(r.recordCount || 0),
      0
    );
    const consolidatedTotalSales = Number(
      consolidatedRows.reduce((s, r) => s + Number(r.salesValue || 0), 0).toFixed(2)
    );
    sheets.push({
      name: 'كافة الملاحظات المجمعة',
      title: 'كافة القيم والأكواد غير المطابقة عبر جميع مستويات الفحص',
      subtitle: `مصدر البيانات: ${displaySource} | إجمالي البنود: ${formatNum(consolidatedRows.length)}`,
      columns: [
        { header: 'مستوى الفحص', key: 'levelTitle', type: 'string', minWidth: 30 },
        ...AUDIT_LEVEL_COLUMNS,
      ],
      rows: consolidatedRows,
      totalRow: {
        levelTitle: `الإجمالي (${formatNum(consolidatedRows.length)} بند)`,
        codeOrName: '',
        issueType: '',
        detail: '',
        recordCount: consolidatedTotalRecords,
        salesValue: consolidatedTotalSales,
      },
    });
  }

  for (const lvl of audit.levels) {
    if (lvl.examples.length === 0) continue;
    const sortedExamples = sortAuditExamples(lvl.examples);
    const lvlRecords = sortedExamples.reduce((s, ex) => s + ex.recordCount, 0);
    const lvlSales = Number(sortedExamples.reduce((s, ex) => s + ex.salesValue, 0).toFixed(2));
    sheets.push({
      name: lvl.title,
      title: lvl.title,
      subtitle: `${lvl.subtitle} | ${lvl.summaryMessage}`,
      summaryPairs: [
        { label: 'عدد القيم / الأكواد غير المطابقة', value: sortedExamples.length, type: 'integer' },
        { label: 'إجمالي السجلات المتأثرة', value: lvlRecords, type: 'integer' },
        { label: 'إجمالي القيمة المالية المتأثرة', value: lvlSales, type: 'currency' },
      ],
      columns: AUDIT_LEVEL_COLUMNS,
      rows: sortedExamples.map((ex) => ({
        codeOrName: ex.codeOrName,
        issueType: ex.issueType,
        detail: ex.detail,
        recordCount: ex.recordCount,
        salesValue: ex.salesValue,
      })),
      totalRow: {
        codeOrName: `الإجمالي (${formatNum(sortedExamples.length)} قيمة / كود)`,
        issueType: lvl.title,
        detail: 'مجموع هذا المستوى',
        recordCount: lvlRecords,
        salesValue: lvlSales,
      },
    });
  }

  const baseName = sourceName ? sourceName.replace(/\.[^.]+$/, '') : undefined;
  exportToExcel({
    filename: buildExportFilename('تقرير_الفحص_الشامل_6_مستويات', baseName ? [baseName] : [], 'xlsx'),
    sheets,
  });
}
