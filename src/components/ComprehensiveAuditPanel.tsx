import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  ShieldCheck,
} from 'lucide-react';
import type { ComprehensiveAuditReport } from '../types/bi';
import {
  exportAuditLevelToExcel,
  exportFullComprehensiveAuditToExcel,
  sortAuditExamples,
} from '../utils/audit-exporters';
import { formatEGP, formatNum } from '../utils/format';

interface ComprehensiveAuditPanelProps {
  audit: ComprehensiveAuditReport;
  sourceName?: string;
  title?: string;
  subtitleNote?: string;
  collapsible?: boolean;
  defaultPanelOpen?: boolean;
  defaultExpandWarningLevels?: boolean;
  variant?: 'embedded' | 'card';
}

export const ComprehensiveAuditPanel: React.FC<ComprehensiveAuditPanelProps> = ({
  audit,
  sourceName,
  title = 'الفحص التشخيصي الشامل لمستويات النظام الستة',
  subtitleNote,
  collapsible = false,
  defaultPanelOpen = true,
  defaultExpandWarningLevels = true,
  variant = 'card',
}) => {
  const [panelOpen, setPanelOpen] = useState(defaultPanelOpen);
  const [expandedLevels, setExpandedLevels] = useState<Record<string, boolean>>({});
  const [expandedResolved, setExpandedResolved] = useState<Record<string, boolean>>({});

  useEffect(() => {
    setPanelOpen(defaultPanelOpen);
    if (defaultExpandWarningLevels) {
      const next: Record<string, boolean> = {};
      for (const lvl of audit.levels) {
        if (lvl.hasIssues && lvl.examples.length > 0) {
          next[lvl.key] = true;
        }
      }
      setExpandedLevels(next);
    } else {
      setExpandedLevels({});
    }
  }, [audit, defaultPanelOpen, defaultExpandWarningLevels]);

  const wrapperClass =
    variant === 'embedded'
      ? 'p-5 border-b border-slate-200 bg-slate-50/40 space-y-3'
      : 'bg-white border border-slate-200 rounded-xl p-5 space-y-4';

  return (
    <div className={wrapperClass}>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-start gap-2.5">
          <ShieldCheck
            className={`w-5 h-5 shrink-0 mt-0.5 ${
              audit.hasAnyIssues ? 'text-amber-600' : 'text-emerald-700'
            }`}
          />
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h5
                className={
                  variant === 'embedded'
                    ? 'text-xs font-bold text-slate-900'
                    : 'text-sm font-bold text-slate-900'
                }
              >
                {title}
              </h5>
              <span
                className={`px-2 py-0.5 rounded-md text-[11px] font-bold border ${
                  audit.hasAnyIssues
                    ? 'bg-amber-50 text-amber-900 border-amber-200'
                    : 'bg-emerald-50 text-emerald-800 border-emerald-200'
                }`}
              >
                {audit.cleanLevelsCount} / {audit.levels.length} مستويات سليمة
              </span>
              {subtitleNote && (
                <span className="text-[11px] text-slate-500">{subtitleNote}</span>
              )}
            </div>
            <p className="text-[11px] text-slate-500 mt-0.5 font-num">
              تم فحص {formatNum(audit.totalSalesRecordsScanned)} سجل مبيعات و
              {formatNum(audit.totalMasterEntitiesScanned)} مرجع تعريفي مقابل الجداول المعتمدة في النظام.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => exportFullComprehensiveAuditToExcel(audit, sourceName)}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-bold bg-emerald-700 text-white rounded-lg hover:bg-emerald-800 transition-colors cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>تصدير تقرير الفحص الكامل Excel</span>
          </button>

          {collapsible && (
            <button
              type="button"
              onClick={() => setPanelOpen((v) => !v)}
              className="inline-flex items-center gap-1 px-3 py-1.5 text-[11px] font-bold bg-white border border-slate-300 text-slate-700 rounded-lg hover:bg-slate-50 cursor-pointer"
            >
              <span>{panelOpen ? 'طي التقرير التشخيصي' : 'عرض التقرير التشخيصي'}</span>
              {panelOpen ? (
                <ChevronUp className="w-3.5 h-3.5" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" />
              )}
            </button>
          )}
        </div>
      </div>

      {(!collapsible || panelOpen) && (
        <div className="grid grid-cols-1 gap-2.5">
          {audit.levels.map((lvl) => {
            const isExpanded = Boolean(expandedLevels[lvl.key]);
            const isResolvedExpanded = Boolean(expandedResolved[lvl.key]);
            const sortedExamples = sortAuditExamples(lvl.examples);
            const resolvedExamples = lvl.resolvedExamples ? sortAuditExamples(lvl.resolvedExamples) : [];
            const resolvedCount = lvl.resolvedCount ?? 0;
            const levelTotalRecords = sortedExamples.reduce((s, ex) => s + ex.recordCount, 0);
            const levelTotalSales = sortedExamples.reduce((s, ex) => s + ex.salesValue, 0);

            return (
              <div
                key={lvl.key}
                className={`rounded-xl border bg-white overflow-hidden ${
                  lvl.hasIssues ? 'border-amber-200' : 'border-emerald-200/80'
                }`}
              >
                <div className="p-3.5 flex flex-wrap items-center justify-between gap-3">
                  <div className="flex items-start gap-2.5 min-w-0">
                    {lvl.hasIssues ? (
                      <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                    ) : (
                      <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
                    )}
                    <div className="min-w-0">
                      <div className="flex flex-wrap items-center gap-2">
                        <span className="text-xs font-bold text-slate-900">{lvl.title}</span>
                        <span
                          className={`px-2 py-0.5 rounded text-[10px] font-bold border ${
                            lvl.hasIssues
                              ? 'bg-amber-50 text-amber-900 border-amber-200'
                              : 'bg-emerald-50 text-emerald-800 border-emerald-200'
                          }`}
                        >
                          {lvl.hasIssues ? 'توجد سجلات غير معرفة / غير متطابقة' : 'سليم ومطابق'}
                        </span>
                        {resolvedCount > 0 && (
                          <span className="px-2 py-0.5 rounded text-[10px] font-bold border bg-sky-50 text-sky-800 border-sky-200">
                            مطابق بعد تطبيق تعريف الفروع ({formatNum(resolvedCount)})
                          </span>
                        )}
                      </div>
                      <div className="text-[11px] text-slate-500 mt-0.5">{lvl.subtitle}</div>
                      <div
                        className={`text-[11px] font-medium mt-1 ${
                          lvl.hasIssues ? 'text-amber-900' : 'text-emerald-800'
                        }`}
                      >
                        {lvl.summaryMessage}
                      </div>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-3 text-[11px] font-num shrink-0">
                    <div className="text-right">
                      <div className="text-slate-400 text-[10px]">المتأثر / المفحوص</div>
                      <div className={`font-bold ${lvl.hasIssues ? 'text-amber-900' : 'text-slate-700'}`}>
                        {formatNum(lvl.affectedRecords)} / {formatNum(lvl.checkedRecords)}
                      </div>
                    </div>
                    <div className="text-right">
                      <div className="text-slate-400 text-[10px]">القيمة المالية المتأثرة</div>
                      <div
                        className={`font-bold ${
                          lvl.affectedSalesValue !== 0 ? 'text-rose-700' : 'text-slate-600'
                        }`}
                        dir="ltr"
                      >
                        {lvl.affectedSalesValue !== 0 ? formatEGP(lvl.affectedSalesValue) : '—'}
                      </div>
                    </div>
                    {resolvedExamples.length > 0 && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedResolved((prev) => ({
                            ...prev,
                            [lvl.key]: !prev[lvl.key],
                          }))
                        }
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border border-sky-300 bg-sky-50/70 hover:bg-sky-100 text-sky-900 rounded-md cursor-pointer"
                      >
                        <span>
                          {isResolvedExpanded
                            ? `إخفاء المواءمة (${formatNum(resolvedExamples.length)})`
                            : `عرض المواءمة (${formatNum(resolvedExamples.length)})`}
                        </span>
                        {isResolvedExpanded ? (
                          <ChevronUp className="w-3.5 h-3.5" />
                        ) : (
                          <ChevronDown className="w-3.5 h-3.5" />
                        )}
                      </button>
                    )}
                    {sortedExamples.length > 0 && (
                      <div className="flex flex-wrap items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => exportAuditLevelToExcel(lvl, sourceName)}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 rounded-md cursor-pointer"
                          title="تصدير كافة القيم والأكواد غير المطابقة في هذا المستوى إلى Excel"
                        >
                          <FileSpreadsheet className="w-3.5 h-3.5" />
                          <span>تصدير Excel</span>
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            setExpandedLevels((prev) => ({
                              ...prev,
                              [lvl.key]: !prev[lvl.key],
                            }))
                          }
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border border-amber-300 bg-amber-50/70 hover:bg-amber-100 text-amber-900 rounded-md cursor-pointer"
                        >
                          <span>
                            {isExpanded
                              ? `إخفاء الأمثلة (${formatNum(sortedExamples.length)})`
                              : `عرض الكل (${formatNum(sortedExamples.length)})`}
                          </span>
                          {isExpanded ? (
                            <ChevronUp className="w-3.5 h-3.5" />
                          ) : (
                            <ChevronDown className="w-3.5 h-3.5" />
                          )}
                        </button>
                      </div>
                    )}
                  </div>
                </div>

                {isExpanded && sortedExamples.length > 0 && (
                  <div className="border-t border-amber-100 bg-slate-50/60">
                    <div className="max-h-[420px] overflow-auto">
                      <table className="w-full text-[11px] text-right border-collapse">
                        <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 border-b border-slate-200 shadow-[0_1px_0_0_rgba(226,232,240,1)]">
                          <tr>
                            <th className="py-2 px-3">#</th>
                            <th className="py-2 px-3">الكود / الاسم المحدد</th>
                            <th className="py-2 px-3">نوع الخلل أو النقص</th>
                            <th className="py-2 px-3">التفاصيل والمصدر</th>
                            <th className="py-2 px-2.5">السجلات المتأثرة</th>
                            <th className="py-2 px-3">القيمة المالية</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 bg-white">
                          {sortedExamples.map((ex, idx) => (
                            <tr key={`${lvl.key}-${idx}`} className="hover:bg-slate-50/70">
                              <td className="py-2 px-3 font-num text-slate-400">{idx + 1}</td>
                              <td className="py-2 px-3 font-bold font-num text-slate-900">
                                {ex.codeOrName}
                              </td>
                              <td className="py-2 px-3">
                                <span className="px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-900 font-semibold text-[10px]">
                                  {ex.issueType}
                                </span>
                              </td>
                              <td className="py-2 px-3 text-slate-600">{ex.detail}</td>
                              <td className="py-2 px-2.5 font-num font-semibold text-slate-800">
                                {formatNum(ex.recordCount)}
                              </td>
                              <td className="py-2 px-3 font-num font-semibold text-slate-800" dir="ltr">
                                {ex.salesValue !== 0 ? formatEGP(ex.salesValue) : '—'}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                        <tfoot className="sticky bottom-0 z-10 bg-slate-100/95 text-slate-900 font-bold border-t border-slate-200">
                          <tr>
                            <td className="py-2 px-3" colSpan={4}>
                              الإجمالي ({formatNum(sortedExamples.length)} قيمة / كود غير مطابق)
                            </td>
                            <td className="py-2 px-2.5 font-num">{formatNum(levelTotalRecords)}</td>
                            <td className="py-2 px-3 font-num" dir="ltr">
                              {levelTotalSales !== 0 ? formatEGP(levelTotalSales) : '—'}
                            </td>
                          </tr>
                        </tfoot>
                      </table>
                    </div>
                  </div>
                )}
                {isResolvedExpanded && resolvedExamples.length > 0 && (
                  <div className="border-t border-sky-100 bg-sky-50/30">
                    <div className="max-h-[300px] overflow-auto">
                      <table className="w-full text-[11px] text-right border-collapse">
                        <thead className="sticky top-0 z-10 bg-sky-50 text-sky-900 border-b border-sky-200">
                          <tr>
                            <th className="py-2 px-3">#</th>
                            <th className="py-2 px-3">الكود / الاسم المحدد</th>
                            <th className="py-2 px-3">الحالة</th>
                            <th className="py-2 px-3">التفاصيل والمصدر المعتمد</th>
                            <th className="py-2 px-2.5">عدد السجلات</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-sky-100 bg-white">
                          {resolvedExamples.map((ex, idx) => (
                            <tr key={`${lvl.key}-res-${idx}`} className="hover:bg-sky-50/40">
                              <td className="py-2 px-3 font-num text-slate-400">{idx + 1}</td>
                              <td className="py-2 px-3 font-bold font-num text-slate-900">
                                {ex.codeOrName}
                              </td>
                              <td className="py-2 px-3">
                                <span className="px-1.5 py-0.5 rounded bg-sky-50 border border-sky-200 text-sky-900 font-semibold text-[10px]">
                                  {ex.issueType}
                                </span>
                              </td>
                              <td className="py-2 px-3 text-slate-600">{ex.detail}</td>
                              <td className="py-2 px-2.5 font-num font-semibold text-slate-800">
                                {formatNum(ex.recordCount)}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
