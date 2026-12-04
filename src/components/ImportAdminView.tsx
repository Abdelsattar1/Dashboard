import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  ArchiveRestore,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Cloud,
  Copy,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FolderArchive,
  History,
  KeyRound,
  Plus,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  Trash2,
  Upload,
  Users,
  Wand2,
  XCircle,
} from 'lucide-react';
import type {
  ComprehensiveAuditReport,
  ImportBatchHistoryItem,
  ImportValidationReport,
  SourceMismatchDocSample,
  SupabaseStatusResponse,
  UserProfile,
  UserRole,
  ValidationDiagnosticLevel,
} from '../types/bi';
import { apiRequest, downloadProtectedFile } from '../utils/api';
import {
  buildExportFilename,
  exportToExcel,
  type ExcelSheetSpec,
  type ExportColumn,
  type ExportRowData,
} from '../utils/exporters';
import { formatDateTime, formatEGP, formatNum } from '../utils/format';
import { getRoleLabel, getRolePermissionsHint } from '../utils/roles';
import { SUPABASE_SCHEMA_SQL } from '../utils/supabase-sql';

const ALL_SECTORS = ['التوريد المباشر', 'التوريد المركزي', 'التوب ريتيل', 'الجيش'] as const;

export type ImportAdminSubTab = 'import' | 'history' | 'users' | 'supabase' | 'export';

function generateTempPassword(): string {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789!@#$';
  const buf = new Uint8Array(10);
  window.crypto.getRandomValues(buf);
  return Array.from(buf, (b) => chars[b % chars.length]).join('');
}

interface ImportAdminViewProps {
  currentUser: UserProfile;
  initialTab?: ImportAdminSubTab;
  onDataUpdated: () => void;
}

export const ImportAdminView: React.FC<ImportAdminViewProps> = ({
  currentUser,
  initialTab = 'import',
  onDataUpdated,
}) => {
  const [activeTab, setActiveTab] = useState<ImportAdminSubTab>(initialTab);

  useEffect(() => {
    setActiveTab(initialTab);
  }, [initialTab]);

  // Import state
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [validating, setValidating] = useState(false);
  const [committing, setCommitting] = useState(false);
  const [report, setReport] = useState<ImportValidationReport | null>(null);
  const [importMessage, setImportMessage] = useState<{ type: 'success' | 'error'; text: string } | null>(null);
  const [mismatchPanelOpen, setMismatchPanelOpen] = useState(true);
  const [mismatchTab, setMismatchTab] = useState<'all' | 'sectors' | 'billing' | 'entities' | 'docs'>('all');
  const [auditPanelOpen, setAuditPanelOpen] = useState(true);
  const [expandedAuditLevels, setExpandedAuditLevels] = useState<Record<string, boolean>>({});

  // History state
  const [batches, setBatches] = useState<ImportBatchHistoryItem[]>([]);
  const [loadingBatches, setLoadingBatches] = useState(false);

  // Users state
  const [users, setUsers] = useState<UserProfile[]>([]);
  const [loadingUsers, setLoadingUsers] = useState(false);
  const [userError, setUserError] = useState<string | null>(null);
  const [userSuccess, setUserSuccess] = useState<string | null>(null);
  const [newUsername, setNewUsername] = useState('');
  const [newFullName, setNewFullName] = useState('');
  const [newEmail, setNewEmail] = useState('');
  const [newRole, setNewRole] = useState<UserRole>('standard_user');
  const [newSectors, setNewSectors] = useState<string[]>(['التوريد المباشر']);
  const [newPassword, setNewPassword] = useState('');
  const [newMustChangePassword, setNewMustChangePassword] = useState(true);
  const [showNewPassword, setShowNewPassword] = useState(false);
  const [copiedNewPw, setCopiedNewPw] = useState(false);
  const [editingUserId, setEditingUserId] = useState<number | null>(null);
  const [editFullName, setEditFullName] = useState('');
  const [editPassword, setEditPassword] = useState('');
  const [editSectors, setEditSectors] = useState<string[]>([]);
  const [editRole, setEditRole] = useState<UserRole>('standard_user');

  // Password reset state
  const [resetUserId, setResetUserId] = useState<number | null>(null);
  const [resetTempPassword, setResetTempPassword] = useState('');
  const [resetSaving, setResetSaving] = useState(false);

  // Supabase tab state
  const [sbStatus, setSbStatus] = useState<SupabaseStatusResponse | null>(null);
  const [sbLoading, setSbLoading] = useState(false);
  const [copiedSql, setCopiedSql] = useState(false);

  const loadHistory = async () => {
    setLoadingBatches(true);
    try {
      const res = await apiRequest<{ batches?: ImportBatchHistoryItem[] }>('/api/import/history');
      setBatches(Array.isArray(res?.batches) ? res.batches : []);
    } catch {
      setBatches([]);
    } finally {
      setLoadingBatches(false);
    }
  };

  const loadUsers = async () => {
    setLoadingUsers(true);
    try {
      const res = await apiRequest<{ users?: UserProfile[] }>('/api/users');
      setUsers(Array.isArray(res?.users) ? res.users : []);
    } catch {
      setUsers([]);
    } finally {
      setLoadingUsers(false);
    }
  };

  const loadSupabaseStatus = async () => {
    setSbLoading(true);
    try {
      const res = await apiRequest<SupabaseStatusResponse>('/api/admin/supabase-status');
      setSbStatus(res);
    } catch (err) {
      setSbStatus({
        configured: false,
        ok: false,
        userCount: 0,
        message: err instanceof Error ? err.message : 'تعذر فحص حالة Supabase',
      });
    } finally {
      setSbLoading(false);
    }
  };

  useEffect(() => {
    if (activeTab === 'history') loadHistory();
    if (activeTab === 'users') loadUsers();
    if (activeTab === 'supabase') loadSupabaseStatus();
  }, [activeTab]);

  const handleValidateFile = async (file: File) => {
    setSelectedFile(file);
    setReport(null);
    setImportMessage(null);
    setMismatchPanelOpen(true);
    setMismatchTab('all');
    setAuditPanelOpen(true);
    setExpandedAuditLevels({});
    setValidating(true);

    try {
      const fd = new FormData();
      fd.append('file', file);
      const res = await apiRequest<ImportValidationReport>('/api/import/validate', {
        method: 'POST',
        body: fd,
      });
      if (!res || !Array.isArray(res.sheets)) {
        throw new Error('استجابة الفحص من الخادم غير مكتملة');
      }
      const nextExpanded: Record<string, boolean> = {};
      for (const lvl of res.comprehensiveAudit?.levels ?? []) {
        if (lvl.hasIssues) {
          nextExpanded[lvl.key] = true;
        }
      }
      setExpandedAuditLevels(nextExpanded);
      setReport({
        ...res,
        errors: Array.isArray(res.errors) ? res.errors : [],
        warnings: Array.isArray(res.warnings) ? res.warnings : [],
        periodsDetected: Array.isArray(res.periodsDetected) ? res.periodsDetected : [],
        sheets: res.sheets.map((s) => ({
          ...s,
          detectedColumns: Array.isArray(s.detectedColumns) ? s.detectedColumns : [],
          missingColumns: Array.isArray(s.missingColumns) ? s.missingColumns : [],
        })),
        usersFound: Array.isArray(res.usersFound) ? res.usersFound : [],
      });
    } catch (err) {
      setImportMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'فشل فحص ملف Excel',
      });
    } finally {
      setValidating(false);
    }
  };

  const handleCommitImport = async () => {
    if (!report || !report.canCommit) return;
    setCommitting(true);
    setImportMessage(null);

    try {
      const committed = await apiRequest<{ success: boolean; batch?: ImportBatchHistoryItem }>('/api/import/commit', {
        method: 'POST',
        body: JSON.stringify({ validationToken: report.validationToken }),
      });
      const periodLabels = (report.periodsDetected ?? [])
        .map((p) => (p.period === 'UNSPECIFIED' ? 'فترة غير محددة' : p.period))
        .join('، ');
      setImportMessage({
        type: 'success',
        text: `تم اعتماد وحفظ "${report.filename}" بنجاح (تحديث البيانات التعريفية بدون تكرار${
          periodLabels ? `، ومعالجة أشهر: ${periodLabels}` : ''
        })${committed?.batch ? ` — إجمالي السجلات التراكمي: ${formatNum(committed.batch.vf05nCount)}` : ''}.`,
      });
      setReport(null);
      setSelectedFile(null);
      onDataUpdated();
      loadHistory();
    } catch (err) {
      setImportMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'تعذر اعتماد البيانات',
      });
    } finally {
      setCommitting(false);
    }
  };

  const handleRollback = async (batchId: number) => {
    setImportMessage(null);
    try {
      await apiRequest(`/api/import/rollback/${batchId}`, { method: 'POST' });
      setImportMessage({ type: 'success', text: 'تم استرجاع النسخة المحددة وتفعيلها بنجاح.' });
      await loadHistory();
      onDataUpdated();
    } catch (err) {
      setImportMessage({
        type: 'error',
        text: err instanceof Error ? err.message : 'فشل استرجاع النسخة',
      });
    }
  };

  const handleCreateUser = async (e: React.FormEvent) => {
    e.preventDefault();
    setUserError(null);
    setUserSuccess(null);
    if (newRole !== 'admin' && newSectors.length === 0) {
      setUserError('يرجى تحديد قطاع واحد على الأقل لهذا المستخدم');
      return;
    }
    try {
      await apiRequest('/api/users', {
        method: 'POST',
        body: JSON.stringify({
          username: newUsername,
          fullName: newFullName,
          email: newEmail || undefined,
          role: newRole,
          allowedSectors: newRole === 'admin' ? [...ALL_SECTORS] : newSectors,
          password: newPassword,
          mustChangePassword: newMustChangePassword,
        }),
      });
      setUserSuccess(
        `تم إنشاء حساب «${newFullName.trim() || newUsername.trim()}» بنجاح.${
          newMustChangePassword ? ' سيُطلب منه تعيين كلمة مرور جديدة عند أول دخول.' : ''
        }`
      );
      setNewUsername('');
      setNewFullName('');
      setNewEmail('');
      setNewPassword('');
      setNewMustChangePassword(true);
      setNewRole('standard_user');
      setNewSectors(['التوريد المباشر']);
      await loadUsers();
    } catch (err) {
      setUserError(err instanceof Error ? err.message : 'تعذر إنشاء المستخدم');
    }
  };

  const handleResetUserPassword = async (u: UserProfile) => {
    setUserError(null);
    setUserSuccess(null);
    if (resetTempPassword.length < 8) {
      setUserError('كلمة المرور المبدئية الجديدة يجب أن لا تقل عن 8 أحرف');
      return;
    }
    setResetSaving(true);
    try {
      await apiRequest(`/api/users/${u.id}/reset-password`, {
        method: 'POST',
        body: JSON.stringify({ temporaryPassword: resetTempPassword }),
      });
      setUserSuccess(
        `تم تعيين كلمة مرور مبدئية جديدة للمستخدم «${u.fullName}»، وسيُلزم بتغييرها فور تسجيل الدخول التالي.`
      );
      setResetUserId(null);
      setResetTempPassword('');
      await loadUsers();
    } catch (err) {
      setUserError(err instanceof Error ? err.message : 'تعذر إعادة تعيين كلمة المرور');
    } finally {
      setResetSaving(false);
    }
  };

  const handleSaveUserEdit = async (userId: number) => {
    setUserError(null);
    setUserSuccess(null);
    if (editRole !== 'admin' && editSectors.length === 0) {
      setUserError('يرجى تحديد قطاع واحد على الأقل للمستخدم');
      return;
    }
    try {
      await apiRequest(`/api/users/${userId}`, {
        method: 'PATCH',
        body: JSON.stringify({
          fullName: editFullName.trim() || undefined,
          role: editRole,
          allowedSectors: editRole === 'admin' ? [...ALL_SECTORS] : editSectors,
          newPassword: editPassword || undefined,
        }),
      });
      setEditingUserId(null);
      setEditPassword('');
      setUserSuccess('تم تحديث صلاحيات وبيانات المستخدم بنجاح.');
      await loadUsers();
    } catch (err) {
      setUserError(err instanceof Error ? err.message : 'تعذر تحديث المستخدم');
    }
  };

  const handleToggleUserActive = async (u: UserProfile) => {
    setUserError(null);
    setUserSuccess(null);
    try {
      await apiRequest(`/api/users/${u.id}`, {
        method: 'PATCH',
        body: JSON.stringify({ isActive: !u.isActive }),
      });
      await loadUsers();
    } catch (err) {
      setUserError(err instanceof Error ? err.message : 'تعذر تغيير حالة الحساب');
    }
  };

  const handleDeleteUser = async (u: UserProfile) => {
    setUserError(null);
    setUserSuccess(null);
    try {
      await apiRequest(`/api/users/${u.id}`, { method: 'DELETE' });
      setUserSuccess(`تم حذف الحساب «${u.fullName}».`);
      await loadUsers();
    } catch (err) {
      setUserError(err instanceof Error ? err.message : 'تعذر حذف المستخدم');
    }
  };

  const toggleSectorInList = (list: string[], setter: (v: string[]) => void, sector: string) => {
    if (list.includes(sector)) setter(list.filter((s) => s !== sector));
    else setter([...list, sector]);
  };

  const handleExportAuditLevelExcel = (lvl: ValidationDiagnosticLevel) => {
    const columns: ExportColumn[] = [
      { header: 'الكود / الاسم المحدد', key: 'codeOrName', type: 'string', minWidth: 28 },
      { header: 'نوع الخلل أو النقص', key: 'issueType', type: 'string', minWidth: 28 },
      { header: 'التفاصيل والمصدر', key: 'detail', type: 'string', minWidth: 40 },
      { header: 'عدد السجلات المتأثرة', key: 'recordCount', type: 'integer', minWidth: 16 },
      { header: 'القيمة المالية المتأثرة', key: 'salesValue', type: 'currency', minWidth: 20 },
    ];
    const rows: ExportRowData[] = lvl.examples.map((ex) => ({
      codeOrName: ex.codeOrName,
      issueType: ex.issueType,
      detail: ex.detail,
      recordCount: ex.recordCount,
      salesValue: ex.salesValue,
    }));
    const totalRecordCount = lvl.examples.reduce((s, ex) => s + ex.recordCount, 0);
    const totalSalesValue = Number(lvl.examples.reduce((s, ex) => s + ex.salesValue, 0).toFixed(2));
    const sourceTag = report?.filename ? report.filename.replace(/\.[^.]+$/, '') : undefined;

    exportToExcel({
      filename: buildExportFilename(`فحص_${lvl.title}`, [sourceTag], 'xlsx'),
      sheets: [
        {
          name: lvl.title,
          title: `تقرير الفحص التشخيصي — ${lvl.title}`,
          subtitle: `${lvl.subtitle}${report?.filename ? ` | الملف: ${report.filename}` : ''}`,
          summaryPairs: [
            { label: 'اسم الملف المفحوص', value: report?.filename || '—', type: 'string' },
            { label: 'إجمالي السجلات المفحوصة', value: lvl.checkedRecords, type: 'integer' },
            { label: 'عدد القيم / الأكواد غير المطابقة', value: lvl.examples.length, type: 'integer' },
            { label: 'إجمالي السجلات المتأثرة', value: totalRecordCount, type: 'integer' },
            { label: 'إجمالي القيمة المالية المتأثرة', value: totalSalesValue, type: 'currency' },
          ],
          columns,
          rows,
          totalRow: {
            codeOrName: `الإجمالي (${formatNum(lvl.examples.length)} قيمة / كود)`,
            issueType: lvl.title,
            detail: 'إجمالي القيم والسجلات غير المطابقة في هذا المستوى',
            recordCount: totalRecordCount,
            salesValue: totalSalesValue,
          },
        },
      ],
    });
  };

  const handleExportFullAuditExcel = (audit: ComprehensiveAuditReport, filename: string) => {
    const levelCols: ExportColumn[] = [
      { header: 'الكود / الاسم المحدد', key: 'codeOrName', type: 'string', minWidth: 28 },
      { header: 'نوع الخلل أو النقص', key: 'issueType', type: 'string', minWidth: 28 },
      { header: 'التفاصيل والمصدر', key: 'detail', type: 'string', minWidth: 40 },
      { header: 'عدد السجلات المتأثرة', key: 'recordCount', type: 'integer', minWidth: 16 },
      { header: 'القيمة المالية المتأثرة', key: 'salesValue', type: 'currency', minWidth: 20 },
    ];

    const totalFinancialImpact = Number(
      audit.levels.reduce((s, l) => s + l.affectedSalesValue, 0).toFixed(2)
    );
    const totalDistinctIssues = audit.levels.reduce((s, l) => s + l.examples.length, 0);

    const summarySheet: ExcelSheetSpec = {
      name: 'ملخص المستويات الستة',
      title: 'تقرير الفحص التشخيصي الشامل لمستويات النظام الستة',
      subtitle: `الملف المفحوص: ${filename || '—'} | تاريخ الفحص: ${formatDateTime(audit.checkedAt)}`,
      summaryPairs: [
        { label: 'اسم الملف المفحوص', value: filename || '—', type: 'string' },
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
      for (const ex of lvl.examples) {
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
        subtitle: `الملف المفحوص: ${filename || '—'} | إجمالي البنود: ${formatNum(consolidatedRows.length)}`,
        columns: [
          { header: 'مستوى الفحص', key: 'levelTitle', type: 'string', minWidth: 30 },
          ...levelCols,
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
      const lvlRecords = lvl.examples.reduce((s, ex) => s + ex.recordCount, 0);
      const lvlSales = Number(lvl.examples.reduce((s, ex) => s + ex.salesValue, 0).toFixed(2));
      sheets.push({
        name: lvl.title,
        title: lvl.title,
        subtitle: `${lvl.subtitle} | ${lvl.summaryMessage}`,
        summaryPairs: [
          { label: 'عدد القيم / الأكواد غير المطابقة', value: lvl.examples.length, type: 'integer' },
          { label: 'إجمالي السجلات المتأثرة', value: lvlRecords, type: 'integer' },
          { label: 'إجمالي القيمة المالية المتأثرة', value: lvlSales, type: 'currency' },
        ],
        columns: levelCols,
        rows: lvl.examples.map((ex) => ({
          codeOrName: ex.codeOrName,
          issueType: ex.issueType,
          detail: ex.detail,
          recordCount: ex.recordCount,
          salesValue: ex.salesValue,
        })),
        totalRow: {
          codeOrName: `الإجمالي (${formatNum(lvl.examples.length)} قيمة / كود)`,
          issueType: lvl.title,
          detail: 'مجموع هذا المستوى',
          recordCount: lvlRecords,
          salesValue: lvlSales,
        },
      });
    }

    const baseName = filename ? filename.replace(/\.[^.]+$/, '') : undefined;
    exportToExcel({
      filename: buildExportFilename('تقرير_الفحص_الشامل_6_مستويات', [baseName], 'xlsx'),
      sheets,
    });
  };

  return (
    <div className="space-y-6">
      {/* Navigation Sub-tabs */}
      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 border border-slate-200 rounded-xl w-fit">
        <button
          onClick={() => setActiveTab('import')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'import' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <Upload className="w-3.5 h-3.5" />
          <span>استيراد البيانات (Excel)</span>
        </button>
        <button
          onClick={() => setActiveTab('history')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'history' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <History className="w-3.5 h-3.5" />
          <span>سجل النسخ والاسترجاع</span>
        </button>
        <button
          onClick={() => setActiveTab('users')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'users' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <Users className="w-3.5 h-3.5" />
          <span>المستخدمون والصلاحيات</span>
        </button>
        <button
          onClick={() => setActiveTab('supabase')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'supabase' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <Cloud className="w-3.5 h-3.5" />
          <span>ربط Supabase و SQL</span>
        </button>
        <button
          onClick={() => setActiveTab('export')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === 'export' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <FolderArchive className="w-3.5 h-3.5" />
          <span>تصدير المشروع ZIP</span>
        </button>
      </div>

      {importMessage && (
        <div
          className={`p-4 rounded-xl border text-sm font-medium flex items-center gap-2.5 ${
            importMessage.type === 'success'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-rose-50 border-rose-200 text-rose-900'
          }`}
        >
          {importMessage.type === 'success' ? (
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0" />
          ) : (
            <XCircle className="w-5 h-5 text-rose-700 shrink-0" />
          )}
          <span>{importMessage.text}</span>
        </div>
      )}

      {/* TAB 1: EXCEL IMPORT & VALIDATION */}
      {activeTab === 'import' && (
        <div className="space-y-6">
          <div className="bg-white border border-slate-200 rounded-xl p-6">
            <div className="flex flex-wrap items-start justify-between gap-4 mb-5">
              <div>
                <h3 className="text-base font-bold text-slate-900">استيراد بيانات المبيعات من ملف Excel (.xlsx)</h3>
                <p className="text-xs text-slate-500 mt-1 leading-relaxed">
                  يتم تحديث البيانات التعريفية (الفروع، الإدارات، القطاعات، المناديب، والأصناف) بنظام Upsert دون تكرار، مع استخراج الشهر والسنة لكل سجل مبيعات لاستبدال الشهر الموجود فقط أو إضافة الأشهر الجديدة وتراكمها مع الأشهر السابقة.
                </p>
              </div>
              <button
                onClick={() => downloadProtectedFile('/api/import/template', 'FMCG_Sales_Template.xlsx')}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold border border-slate-300 rounded-lg text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" />
                <span>تنزيل قالب Excel القياسي</span>
              </button>
            </div>

            <label
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                const file = e.dataTransfer.files?.[0];
                if (file) handleValidateFile(file);
              }}
              className="flex flex-col items-center justify-center border-2 border-dashed border-slate-300 hover:border-teal-600 rounded-xl p-8 bg-slate-50/70 transition-colors cursor-pointer"
            >
              <FileSpreadsheet className="w-9 h-9 text-teal-700 mb-3" />
              <span className="text-sm font-semibold text-slate-900 mb-1">
                {validating
                  ? 'جاري قراءة وفحص أوراق العمل التسع...'
                  : selectedFile
                    ? `الملف المحدد: ${selectedFile.name}`
                    : 'اختر ملف Excel (.xlsx) من جهازك أو اسحبه وأفلته هنا'}
              </span>
              <span className="text-xs text-slate-500">
                يحافظ النظام على أكواد الفروع والسلاسل كما هي مع الأصفار البادئة (Leading Zeros)
              </span>
              <input
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  e.target.value = '';
                  if (file) handleValidateFile(file);
                }}
              />
            </label>
          </div>

          {/* Validation Report Preview */}
          {report && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-4">
                <div>
                  <div className="flex items-center gap-2">
                    {report.canCommit ? (
                      <CheckCircle2 className="w-5 h-5 text-emerald-700" />
                    ) : (
                      <XCircle className="w-5 h-5 text-rose-700" />
                    )}
                    <h4 className="text-sm font-bold text-slate-900">
                      تقرير فحص الملف: {report.filename}
                    </h4>
                  </div>
                  <p className="text-xs text-slate-500 mt-1">
                    {report.canCommit
                      ? 'اجتاز الملف الفحص الأساسي بنجاح. راجع الإجماليات والتحذيرات أدناه ثم اضغط اعتماد.'
                      : 'يحتوي الملف على أخطاء تمنع الاعتماد. لن يتم المساس بالبيانات الحالية.'}
                  </p>
                </div>

                <div className="flex items-center gap-3">
                  <button
                    onClick={() => {
                      setReport(null);
                      setSelectedFile(null);
                    }}
                    className="px-4 py-2 text-xs font-semibold text-slate-700 border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    إلغاء
                  </button>
                  <button
                    onClick={handleCommitImport}
                    disabled={!report.canCommit || committing}
                    className="px-5 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-40 rounded-lg transition-colors cursor-pointer"
                  >
                    {committing ? 'جاري الحفظ...' : 'اعتماد وحفظ البيانات'}
                  </button>
                </div>
              </div>

              {/* Errors & Warnings */}
              {((report.errors?.length ?? 0) > 0 || (report.warnings?.length ?? 0) > 0) && (
                <div className="p-5 border-b border-slate-200 space-y-3 bg-slate-50/50">
                  {(report.errors ?? []).map((err, i) => (
                    <div key={`err-${i}`} className="p-3 bg-rose-50 border border-rose-200 rounded-lg text-xs text-rose-900">
                      <div className="font-bold mb-0.5">
                        خطأ [{err.sheet}]: {err.message}
                      </div>
                      {Array.isArray(err.details) && err.details.length > 0 && (
                        <ul className="list-disc list-inside text-[11px] mt-1 space-y-0.5">
                          {err.details.map((d, idx) => (
                            <li key={idx}>{d}</li>
                          ))}
                        </ul>
                      )}
                    </div>
                  ))}
                  {(report.warnings ?? []).map((warn, i) => {
                    const breakdown =
                      warn.code === 'SOURCE_TOTAL_MISMATCH' ? report.comparison?.mismatchBreakdown : undefined;
                    const docKindBadge = (kind: SourceMismatchDocSample['kind']) => {
                      if (kind === 'vf05n_only') return { text: 'في VF05N فقط', cls: 'bg-rose-50 text-rose-800 border-rose-200' };
                      if (kind === 'zsales_only') return { text: 'في Zsales فقط', cls: 'bg-indigo-50 text-indigo-800 border-indigo-200' };
                      if (kind === 'rounding_diff') return { text: 'تقريب بسيط', cls: 'bg-sky-50 text-sky-800 border-sky-200' };
                      return { text: 'فرق جوهري', cls: 'bg-amber-50 text-amber-900 border-amber-200' };
                    };

                    return (
                      <div key={`warn-${i}`} className="space-y-2.5">
                        <div className="p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-950">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <div className="font-semibold flex items-center gap-1.5">
                              <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                              <span>
                                تحذير [{warn.sheet}]: {warn.message}
                              </span>
                            </div>
                            {breakdown && (
                              <button
                                type="button"
                                onClick={() => setMismatchPanelOpen((v) => !v)}
                                className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-bold bg-white border border-amber-300 text-amber-900 rounded-md hover:bg-amber-100 transition-colors cursor-pointer"
                              >
                                <span>{mismatchPanelOpen ? 'إخفاء تحليل مصدر الفرق' : 'عرض تحليل مصدر الفرق'}</span>
                                {mismatchPanelOpen ? (
                                  <ChevronUp className="w-3.5 h-3.5" />
                                ) : (
                                  <ChevronDown className="w-3.5 h-3.5" />
                                )}
                              </button>
                            )}
                          </div>
                          {Array.isArray(warn.details) && warn.details.length > 0 && (
                            <ul className="list-disc list-inside text-[11px] mt-1.5 space-y-0.5 text-amber-900">
                              {warn.details.map((d, idx) => (
                                <li key={idx}>{d}</li>
                              ))}
                            </ul>
                          )}
                        </div>

                        {breakdown && mismatchPanelOpen && (
                          <div className="bg-white border border-amber-200 rounded-xl p-4 space-y-4 text-xs shadow-xs">
                            {/* Header + Classification Badge + Sub-section Filter */}
                            <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-200">
                              <div className="flex flex-wrap items-center gap-2">
                                <h5 className="text-xs font-bold text-slate-900">
                                  تحليل تفصيلي لمصدر الفرق (قبل الحفظ في ذاكرة المتصفح)
                                </h5>
                                <span
                                  className={`px-2 py-0.5 rounded-md text-[11px] font-bold border ${
                                    breakdown.classification === 'rounding'
                                      ? 'bg-sky-50 text-sky-800 border-sky-200'
                                      : breakdown.classification === 'mixed'
                                        ? 'bg-amber-50 text-amber-900 border-amber-200'
                                        : 'bg-rose-50 text-rose-800 border-rose-200'
                                  }`}
                                >
                                  {breakdown.classification === 'rounding'
                                    ? `فروق تقريب بسيطة (≤ ${breakdown.roundingThreshold} EGP)`
                                    : breakdown.classification === 'mixed'
                                      ? 'فروق جوهرية + فروق تقريب'
                                      : 'فرق جوهري يتطلب المراجعة'}
                                </span>
                              </div>

                              <div className="flex flex-wrap items-center gap-1 bg-slate-100 p-0.5 rounded-lg border border-slate-200">
                                {[
                                  { id: 'all' as const, label: 'عرض الكل' },
                                  { id: 'sectors' as const, label: `القطاعات (${breakdown.bySector.length})` },
                                  { id: 'billing' as const, label: `الفواتير والمرتجعات (${breakdown.byBillingType.length})` },
                                  {
                                    id: 'entities' as const,
                                    label: `المناديب والفروع (${breakdown.totalAffectedRepsCount + breakdown.totalAffectedEntitiesCount})`,
                                  },
                                  {
                                    id: 'docs' as const,
                                    label: `مطابقة المستندات (${breakdown.docReconciliation.sampleItems.length})`,
                                  },
                                ].map((t) => (
                                  <button
                                    key={t.id}
                                    type="button"
                                    onClick={() => setMismatchTab(t.id)}
                                    className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-colors cursor-pointer ${
                                      mismatchTab === t.id
                                        ? 'bg-white text-teal-800 shadow-xs'
                                        : 'text-slate-600 hover:text-slate-900'
                                    }`}
                                  >
                                    {t.label}
                                  </button>
                                ))}
                              </div>
                            </div>

                            {/* 1. Document / Reference Reconciliation Summary Strip */}
                            <div className="space-y-2">
                              <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
                                <span className="font-semibold text-slate-800">
                                  ملخص المطابقة: {breakdown.docReconciliation.modeLabel}
                                </span>
                                {breakdown.docReconciliation.mode !== 'unavailable' && (
                                  <span className="font-num">
                                    المستندات المتطابقة تماماً: <strong className="text-emerald-700">{formatNum(breakdown.docReconciliation.totalMatchedExactCount)}</strong>
                                  </span>
                                )}
                              </div>

                              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
                                <div className="p-2.5 rounded-lg border border-rose-200 bg-rose-50/50">
                                  <div className="text-[11px] text-rose-800 font-semibold">موجود في VF05N فقط (جوهري)</div>
                                  <div className="mt-1 flex items-baseline justify-between font-num">
                                    <span className="font-bold text-slate-900">{formatEGP(breakdown.docReconciliation.vf05nOnlyTotal)}</span>
                                    <span className="text-[11px] text-slate-600">{formatNum(breakdown.docReconciliation.vf05nOnlyCount)} سجل</span>
                                  </div>
                                </div>
                                <div className="p-2.5 rounded-lg border border-indigo-200 bg-indigo-50/50">
                                  <div className="text-[11px] text-indigo-800 font-semibold">موجود في Zsales فقط (جوهري)</div>
                                  <div className="mt-1 flex items-baseline justify-between font-num">
                                    <span className="font-bold text-slate-900">{formatEGP(breakdown.docReconciliation.zsalesOnlyTotal)}</span>
                                    <span className="text-[11px] text-slate-600">{formatNum(breakdown.docReconciliation.zsalesOnlyCount)} سجل</span>
                                  </div>
                                </div>
                                <div className="p-2.5 rounded-lg border border-amber-200 bg-amber-50/50">
                                  <div className="text-[11px] text-amber-900 font-semibold">فواتير مشتركة بفروق جوهرية (&gt; {breakdown.roundingThreshold} EGP)</div>
                                  <div className="mt-1 flex items-baseline justify-between font-num">
                                    <span className="font-bold text-slate-900">{formatEGP(breakdown.docReconciliation.materialDiffTotal)}</span>
                                    <span className="text-[11px] text-slate-600">{formatNum(breakdown.docReconciliation.materialDiffCount)} فاتورة</span>
                                  </div>
                                </div>
                                <div className="p-2.5 rounded-lg border border-sky-200 bg-sky-50/50">
                                  <div className="text-[11px] text-sky-900 font-semibold">فروق تقريب بسيطة (≤ {breakdown.roundingThreshold} EGP)</div>
                                  <div className="mt-1 flex items-baseline justify-between font-num">
                                    <span className="font-bold text-slate-900">{formatEGP(breakdown.docReconciliation.roundingDiffTotal)}</span>
                                    <span className="text-[11px] text-slate-600">{formatNum(breakdown.docReconciliation.roundingDiffCount)} فاتورة</span>
                                  </div>
                                </div>
                              </div>
                            </div>

                            {/* 2. Sector Comparison Table */}
                            {(mismatchTab === 'all' || mismatchTab === 'sectors') && (
                              <div className="border border-slate-200 rounded-lg overflow-hidden">
                                <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 font-bold text-slate-800">
                                  1. مقارنة الفرق حسب القطاعات
                                </div>
                                <div className="overflow-x-auto">
                                  <table className="w-full text-[11px] text-right border-collapse">
                                    <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                                      <tr>
                                        <th className="py-2 px-3">القطاع</th>
                                        <th className="py-2 px-2.5">VF05N (سجل)</th>
                                        <th className="py-2 px-2.5">إجمالي VF05N</th>
                                        <th className="py-2 px-2.5">Zsales (سجل)</th>
                                        <th className="py-2 px-2.5">إجمالي Zsales_Price</th>
                                        <th className="py-2 px-2.5">الفرق</th>
                                        <th className="py-2 px-3">الحالة</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {breakdown.bySector.map((row) => (
                                        <tr key={row.sectorName} className="hover:bg-slate-50/70">
                                          <td className="py-2 px-3 font-semibold text-slate-900">{row.sectorName}</td>
                                          <td className="py-2 px-2.5 font-num">{formatNum(row.vf05nCount)}</td>
                                          <td className="py-2 px-2.5 font-num" dir="ltr">{formatEGP(row.vf05nSales)}</td>
                                          <td className="py-2 px-2.5 font-num">{formatNum(row.zsalesCount)}</td>
                                          <td className="py-2 px-2.5 font-num" dir="ltr">{formatEGP(row.zsalesSales)}</td>
                                          <td
                                            className={`py-2 px-2.5 font-num font-bold ${
                                              row.severity === 'matched'
                                                ? 'text-emerald-700'
                                                : row.severity === 'rounding'
                                                  ? 'text-sky-700'
                                                  : 'text-rose-700'
                                            }`}
                                            dir="ltr"
                                          >
                                            {formatEGP(row.diff)}
                                          </td>
                                          <td className="py-2 px-3">
                                            {row.severity === 'matched' ? (
                                              <span className="text-emerald-700 font-semibold">متطابق</span>
                                            ) : row.severity === 'rounding' ? (
                                              <span className="text-sky-700 font-semibold">تقريب بسيط</span>
                                            ) : (
                                              <span className="text-rose-700 font-semibold">فرق جوهري</span>
                                            )}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </div>
                            )}

                            {/* 3. Billing Types & Sales vs Returns */}
                            {(mismatchTab === 'all' || mismatchTab === 'billing') && (
                              <div className="border border-slate-200 rounded-lg overflow-hidden">
                                <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                                  <span className="font-bold text-slate-800">
                                    2. تحليل أنواع الفواتير والمرتجعات (Billing Type / Sales vs Returns)
                                  </span>
                                  <span className="text-[11px] text-slate-500">
                                    {breakdown.hasBillingTypeColumn
                                      ? 'مستند إلى عمود Billing Type والقيم السالبة'
                                      : 'مصنف تلقائياً حسب إشارة الفاتورة (مبيعات موجبة مقابل مرتجعات سالبة)'}
                                  </span>
                                </div>

                                <div className="p-3 grid grid-cols-1 md:grid-cols-2 gap-3 bg-slate-50/40 border-b border-slate-200">
                                  <div className="p-2.5 bg-white border border-slate-200 rounded-lg flex items-center justify-between gap-2">
                                    <div>
                                      <div className="font-bold text-emerald-800">فواتير المبيعات الموجبة (+)</div>
                                      <div className="text-[11px] text-slate-600 font-num mt-0.5">
                                        VF05N: {formatNum(breakdown.salesVsReturns.positiveSales.vf05nCount)} سجل ({formatEGP(breakdown.salesVsReturns.positiveSales.vf05nSales)})
                                      </div>
                                      <div className="text-[11px] text-slate-600 font-num">
                                        Zsales: {formatNum(breakdown.salesVsReturns.positiveSales.zsalesCount)} سجل ({formatEGP(breakdown.salesVsReturns.positiveSales.zsalesSales)})
                                      </div>
                                    </div>
                                    <div className="text-left font-num">
                                      <div className="text-[10px] text-slate-500">فرق المبيعات</div>
                                      <div
                                        className={`font-bold ${
                                          Math.abs(breakdown.salesVsReturns.positiveSales.diff) <= 0.05
                                            ? 'text-emerald-700'
                                            : 'text-rose-700'
                                        }`}
                                        dir="ltr"
                                      >
                                        {formatEGP(breakdown.salesVsReturns.positiveSales.diff)}
                                      </div>
                                    </div>
                                  </div>

                                  <div className="p-2.5 bg-white border border-slate-200 rounded-lg flex items-center justify-between gap-2">
                                    <div>
                                      <div className="font-bold text-rose-800">المرتجعات / الإشعارات الدائنة (-)</div>
                                      <div className="text-[11px] text-slate-600 font-num mt-0.5">
                                        VF05N: {formatNum(breakdown.salesVsReturns.returns.vf05nCount)} سجل ({formatEGP(breakdown.salesVsReturns.returns.vf05nSales)})
                                      </div>
                                      <div className="text-[11px] text-slate-600 font-num">
                                        Zsales: {formatNum(breakdown.salesVsReturns.returns.zsalesCount)} سجل ({formatEGP(breakdown.salesVsReturns.returns.zsalesSales)})
                                      </div>
                                    </div>
                                    <div className="text-left font-num">
                                      <div className="text-[10px] text-slate-500">فرق المرتجعات</div>
                                      <div
                                        className={`font-bold ${
                                          Math.abs(breakdown.salesVsReturns.returns.diff) <= 0.05
                                            ? 'text-emerald-700'
                                            : 'text-rose-700'
                                        }`}
                                        dir="ltr"
                                      >
                                        {formatEGP(breakdown.salesVsReturns.returns.diff)}
                                      </div>
                                    </div>
                                  </div>
                                </div>

                                <div className="overflow-x-auto">
                                  <table className="w-full text-[11px] text-right border-collapse">
                                    <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                                      <tr>
                                        <th className="py-2 px-3">نوع الفاتورة / الحركة</th>
                                        <th className="py-2 px-2">التصنيف</th>
                                        <th className="py-2 px-2">VF05N (سجل)</th>
                                        <th className="py-2 px-2.5">إجمالي VF05N</th>
                                        <th className="py-2 px-2">Zsales (سجل)</th>
                                        <th className="py-2 px-2.5">إجمالي Zsales</th>
                                        <th className="py-2 px-3">الفرق</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-slate-100">
                                      {breakdown.byBillingType.map((bt) => (
                                        <tr key={bt.key} className="hover:bg-slate-50/70">
                                          <td className="py-2 px-3 font-semibold text-slate-900">{bt.label}</td>
                                          <td className="py-2 px-2">
                                            <span
                                              className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                                bt.kind === 'return'
                                                  ? 'bg-rose-50 text-rose-800'
                                                  : bt.kind === 'mixed'
                                                    ? 'bg-amber-50 text-amber-800'
                                                    : 'bg-emerald-50 text-emerald-800'
                                              }`}
                                            >
                                              {bt.kind === 'return' ? 'مرتجعات' : bt.kind === 'mixed' ? 'مختلط' : 'مبيعات'}
                                            </span>
                                          </td>
                                          <td className="py-2 px-2 font-num">{formatNum(bt.vf05nCount)}</td>
                                          <td className="py-2 px-2.5 font-num" dir="ltr">{formatEGP(bt.vf05nSales)}</td>
                                          <td className="py-2 px-2 font-num">{formatNum(bt.zsalesCount)}</td>
                                          <td className="py-2 px-2.5 font-num" dir="ltr">{formatEGP(bt.zsalesSales)}</td>
                                          <td
                                            className={`py-2 px-3 font-num font-bold ${
                                              Math.abs(bt.diff) <= 0.05 ? 'text-emerald-700' : 'text-rose-700'
                                            }`}
                                            dir="ltr"
                                          >
                                            {formatEGP(bt.diff)}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </div>
                            )}

                            {/* 4. Top Affected Reps & Entities (Chains / Branches) */}
                            {(mismatchTab === 'all' || mismatchTab === 'entities') && (
                              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                                {/* Top Affected Reps */}
                                <div className="border border-slate-200 rounded-lg overflow-hidden">
                                  <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                                    <span className="font-bold text-slate-800">3أ. المناديب الأكثر تأثراً بالفرق</span>
                                    <span className="text-[11px] text-slate-500 font-num">
                                      أعلى {breakdown.topAffectedReps.length} من {formatNum(breakdown.totalAffectedRepsCount)}
                                    </span>
                                  </div>
                                  <div className="overflow-x-auto">
                                    <table className="w-full text-[11px] text-right border-collapse">
                                      <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                                        <tr>
                                          <th className="py-2 px-2.5">المندوب / القطاع</th>
                                          <th className="py-2 px-2">VF05N (سجل)</th>
                                          <th className="py-2 px-2">Zsales (سجل)</th>
                                          <th className="py-2 px-2.5">الفرق</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-100">
                                        {breakdown.topAffectedReps.length === 0 ? (
                                          <tr>
                                            <td colSpan={4} className="py-4 text-center text-slate-500">
                                              لا توجد فروق على مستوى المناديب
                                            </td>
                                          </tr>
                                        ) : (
                                          breakdown.topAffectedReps.map((rp) => (
                                            <tr key={rp.code} className="hover:bg-slate-50/70">
                                              <td className="py-2 px-2.5">
                                                <div className="font-semibold text-slate-900">
                                                  {rp.name}{' '}
                                                  <span className="text-[10px] font-num text-slate-500">({rp.code})</span>
                                                </div>
                                                <div className="text-[10px] text-slate-500">{rp.sectorName}</div>
                                              </td>
                                              <td className="py-2 px-2 font-num">
                                                <div>{formatEGP(rp.vf05nSales)}</div>
                                                <div className="text-[10px] text-slate-500">{formatNum(rp.vf05nCount)} سجل</div>
                                              </td>
                                              <td className="py-2 px-2 font-num">
                                                <div>{formatEGP(rp.zsalesSales)}</div>
                                                <div className="text-[10px] text-slate-500">{formatNum(rp.zsalesCount)} سجل</div>
                                              </td>
                                              <td className="py-2 px-2.5 font-num font-bold text-rose-700" dir="ltr">
                                                {formatEGP(rp.diff)}
                                              </td>
                                            </tr>
                                          ))
                                        )}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>

                                {/* Top Affected Chains / Branches */}
                                <div className="border border-slate-200 rounded-lg overflow-hidden">
                                  <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                                    <span className="font-bold text-slate-800">3ب. الفروع والعملاء الأكثر تأثراً</span>
                                    <span className="text-[11px] text-slate-500 font-num">
                                      أعلى {breakdown.topAffectedEntities.length} من {formatNum(breakdown.totalAffectedEntitiesCount)}
                                    </span>
                                  </div>
                                  <div className="overflow-x-auto">
                                    <table className="w-full text-[11px] text-right border-collapse">
                                      <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                                        <tr>
                                          <th className="py-2 px-2.5">العميل / الفروع المرتبطة</th>
                                          <th className="py-2 px-2">VF05N (سجل)</th>
                                          <th className="py-2 px-2">Zsales (سجل)</th>
                                          <th className="py-2 px-2.5">الفرق</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-100">
                                        {breakdown.topAffectedEntities.length === 0 ? (
                                          <tr>
                                            <td colSpan={4} className="py-4 text-center text-slate-500">
                                              لا توجد فروق على مستوى الفروع / العملاء
                                            </td>
                                          </tr>
                                        ) : (
                                          breakdown.topAffectedEntities.map((ent) => (
                                            <tr key={`${ent.code}-${ent.name}`} className="hover:bg-slate-50/70">
                                              <td className="py-2 px-2.5">
                                                <div className="font-semibold text-slate-900">
                                                  {ent.name}{' '}
                                                  <span className="text-[10px] font-num text-slate-500">({ent.code})</span>
                                                </div>
                                                <div className="text-[10px] text-slate-500">
                                                  {ent.sectorName}
                                                  {ent.subLabel ? ` · ${ent.subLabel}` : ''}
                                                </div>
                                              </td>
                                              <td className="py-2 px-2 font-num">
                                                <div>{formatEGP(ent.vf05nSales)}</div>
                                                <div className="text-[10px] text-slate-500">{formatNum(ent.vf05nCount)} سجل</div>
                                              </td>
                                              <td className="py-2 px-2 font-num">
                                                <div>{formatEGP(ent.zsalesSales)}</div>
                                                <div className="text-[10px] text-slate-500">{formatNum(ent.zsalesCount)} سجل</div>
                                              </td>
                                              <td className="py-2 px-2.5 font-num font-bold text-rose-700" dir="ltr">
                                                {formatEGP(ent.diff)}
                                              </td>
                                            </tr>
                                          ))
                                        )}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>
                              </div>
                            )}

                            {/* 5. Document / Reference Matching Details */}
                            {(mismatchTab === 'all' || mismatchTab === 'docs') && (
                              <div className="border border-slate-200 rounded-lg overflow-hidden">
                                <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                                  <span className="font-bold text-slate-800">
                                    4. السجلات المفقودة أو المختلفة عند المطابقة ({breakdown.docReconciliation.modeLabel})
                                  </span>
                                  <span className="text-[11px] text-slate-500 font-num">
                                    عرض أهم {breakdown.docReconciliation.sampleItems.length} فاتورة/مرجع غير متطابق
                                  </span>
                                </div>
                                {breakdown.docReconciliation.sampleItems.length === 0 ? (
                                  <div className="p-4 text-center text-[11px] text-slate-500">
                                    {breakdown.docReconciliation.mode === 'unavailable'
                                      ? 'لا تتوفر أعمدة رقم فاتورة أو مرجع مشترك للمطابقة الفردية بين الورقتين.'
                                      : 'جميع الفواتير والمراجع متطابقة ضمن حد التحمل.'}
                                  </div>
                                ) : (
                                  <div className="overflow-x-auto">
                                    <table className="w-full text-[11px] text-right border-collapse">
                                      <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                                        <tr>
                                          <th className="py-2 px-3">رقم المستند / المرجع</th>
                                          <th className="py-2 px-2">نوع الاختلاف</th>
                                          <th className="py-2 px-2.5">القطاع / الجهة والمندوب</th>
                                          <th className="py-2 px-2">النوع</th>
                                          <th className="py-2 px-2.5">VF05N</th>
                                          <th className="py-2 px-2.5">Zsales</th>
                                          <th className="py-2 px-3">الفرق</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-slate-100">
                                        {breakdown.docReconciliation.sampleItems.map((doc) => {
                                          const badge = docKindBadge(doc.kind);
                                          return (
                                            <tr key={`${doc.kind}-${doc.key}`} className="hover:bg-slate-50/70">
                                              <td className="py-2 px-3 font-num font-bold text-slate-900">{doc.key}</td>
                                              <td className="py-2 px-2">
                                                <span className={`px-1.5 py-0.5 rounded border text-[10px] font-bold ${badge.cls}`}>
                                                  {badge.text}
                                                </span>
                                              </td>
                                              <td className="py-2 px-2.5">
                                                <div className="font-medium text-slate-800">{doc.entityLabel}</div>
                                                <div className="text-[10px] text-slate-500">
                                                  {doc.sectorName} · {doc.repName}
                                                </div>
                                              </td>
                                              <td className="py-2 px-2 text-slate-700">{doc.billingType}</td>
                                              <td className="py-2 px-2.5 font-num" dir="ltr">
                                                {formatEGP(doc.vf05nSales)}
                                                <span className="text-[10px] text-slate-400 mr-1">({doc.vf05nCount})</span>
                                              </td>
                                              <td className="py-2 px-2.5 font-num" dir="ltr">
                                                {formatEGP(doc.zsalesSales)}
                                                <span className="text-[10px] text-slate-400 mr-1">({doc.zsalesCount})</span>
                                              </td>
                                              <td
                                                className={`py-2 px-3 font-num font-bold ${
                                                  doc.kind === 'rounding_diff' ? 'text-sky-700' : 'text-rose-700'
                                                }`}
                                                dir="ltr"
                                              >
                                                {formatEGP(doc.diff)}
                                              </td>
                                            </tr>
                                          );
                                        })}
                                      </tbody>
                                    </table>
                                  </div>
                                )}
                              </div>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}

              {/* Metrics Comparison Preview */}
              <div className="p-5 grid grid-cols-1 md:grid-cols-4 gap-4 border-b border-slate-200 text-xs">
                <div>
                  <div className="text-slate-500 mb-1">VF05N (2) — إجمالي قيمة المبيعات (New Growth Value BD&amp;T)</div>
                  <div className="text-sm font-bold font-num text-slate-900">{formatEGP(report.comparison?.vf05n?.salesTotal)}</div>
                  <div className="text-teal-800 font-semibold mt-0.5 font-num">
                    صافي قيمة المبيعات (New Net Value BT): {formatEGP(report.comparison?.vf05n?.netSalesTotal ?? 0)}
                  </div>
                  <div className="text-slate-500 mt-0.5 font-num">
                    الضريبة: {formatEGP(report.comparison?.vf05n?.taxTotal)} · {formatNum(report.comparison?.vf05n?.count)} سجل
                  </div>
                </div>
                <div>
                  <div className="text-slate-500 mb-1">Zsales_Price (2) — إجمالي قيمة المبيعات (New Growth Value BD&amp;T)</div>
                  <div className="text-sm font-bold font-num text-slate-900">{formatEGP(report.comparison?.zsales?.salesTotal)}</div>
                  <div className="text-teal-800 font-semibold mt-0.5 font-num">
                    صافي قيمة المبيعات (Net Value Without TA): {formatEGP(report.comparison?.zsales?.netSalesTotal ?? 0)}
                  </div>
                  <div className="text-slate-500 mt-0.5 font-num">
                    الضريبة: {formatEGP(report.comparison?.zsales?.taxTotal)} · {formatNum(report.comparison?.zsales?.count)} سجل
                  </div>
                </div>
                <div>
                  <div className="text-slate-500 mb-1">الربط بالقطاعات والفروع</div>
                  <div className="text-sm font-bold font-num text-slate-900">
                    الفروع: {formatNum(report.linkStats?.vf05nBranchLinkedRows)} / {formatNum(report.linkStats?.vf05nTotalRows)}
                  </div>
                  <div className="text-slate-500 mt-0.5 font-num">
                    القطاعات: {formatNum(report.linkStats?.vf05nSectorLinkedRows)} / {formatNum(report.linkStats?.vf05nTotalRows)}
                  </div>
                </div>
                <div>
                  <div className="text-slate-500 mb-1">أهداف القطاعات</div>
                  <div className="text-sm font-bold font-num text-slate-900">{formatEGP(report.targetsSummary?.totalSectorTargets)}</div>
                  <div className="text-slate-500 mt-0.5 font-num">
                    فروع التوريد المباشر: {formatEGP(report.targetsSummary?.directBranchesTargetTotal)}
                  </div>
                </div>
              </div>

              {/* Comprehensive 6-Level Diagnostic Audit (Non-blocking) */}
              {report.comprehensiveAudit && (
                <div className="p-5 border-b border-slate-200 bg-slate-50/40 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="flex items-start gap-2.5">
                      <ShieldCheck
                        className={`w-5 h-5 shrink-0 mt-0.5 ${
                          report.comprehensiveAudit.hasAnyIssues ? 'text-amber-600' : 'text-emerald-700'
                        }`}
                      />
                      <div>
                        <div className="flex flex-wrap items-center gap-2">
                          <h5 className="text-xs font-bold text-slate-900">
                            الفحص التشخيصي الشامل لمستويات النظام الستة (قبل الاعتماد)
                          </h5>
                          <span
                            className={`px-2 py-0.5 rounded-md text-[11px] font-bold border ${
                              report.comprehensiveAudit.hasAnyIssues
                                ? 'bg-amber-50 text-amber-900 border-amber-200'
                                : 'bg-emerald-50 text-emerald-800 border-emerald-200'
                            }`}
                          >
                            {report.comprehensiveAudit.cleanLevelsCount} / {report.comprehensiveAudit.levels.length} مستويات سليمة
                          </span>
                          <span className="text-[11px] text-slate-500">
                            تنبيه تشخيصي لا يمنع الاعتماد أو الإلغاء
                          </span>
                        </div>
                        <p className="text-[11px] text-slate-500 mt-0.5 font-num">
                          تم فحص {formatNum(report.comprehensiveAudit.totalSalesRecordsScanned)} سجل مبيعات و
                          {formatNum(report.comprehensiveAudit.totalMasterEntitiesScanned)} مرجع تعريفي مقابل الجداول المعتمدة في النظام.
                        </p>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => handleExportFullAuditExcel(report.comprehensiveAudit!, report.filename)}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-bold bg-emerald-700 text-white rounded-lg hover:bg-emerald-800 cursor-pointer"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5" />
                        <span>تصدير تقرير الفحص الكامل Excel</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => setAuditPanelOpen((v) => !v)}
                        className="inline-flex items-center gap-1 px-3 py-1.5 text-[11px] font-bold bg-white border border-slate-300 text-slate-700 rounded-lg hover:bg-slate-50 cursor-pointer"
                      >
                        <span>{auditPanelOpen ? 'طي التقرير التشخيصي' : 'عرض التقرير التشخيصي'}</span>
                        {auditPanelOpen ? (
                          <ChevronUp className="w-3.5 h-3.5" />
                        ) : (
                          <ChevronDown className="w-3.5 h-3.5" />
                        )}
                      </button>
                    </div>
                  </div>

                  {auditPanelOpen && (
                    <div className="grid grid-cols-1 gap-2.5">
                      {report.comprehensiveAudit.levels.map((lvl) => {
                        const isExpanded = Boolean(expandedAuditLevels[lvl.key]);
                        const levelTotalRecords = lvl.examples.reduce((s, ex) => s + ex.recordCount, 0);
                        const levelTotalSales = lvl.examples.reduce((s, ex) => s + ex.salesValue, 0);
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
                                  <div className={`font-bold ${lvl.affectedSalesValue !== 0 ? 'text-rose-700' : 'text-slate-600'}`} dir="ltr">
                                    {lvl.affectedSalesValue !== 0 ? formatEGP(lvl.affectedSalesValue) : '—'}
                                  </div>
                                </div>
                                {lvl.examples.length > 0 && (
                                  <div className="flex flex-wrap items-center gap-1.5">
                                    <button
                                      type="button"
                                      onClick={() => handleExportAuditLevelExcel(lvl)}
                                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 rounded-md cursor-pointer"
                                      title="تصدير كافة القيم والأكواد غير المطابقة في هذا المستوى إلى Excel"
                                    >
                                      <FileSpreadsheet className="w-3.5 h-3.5" />
                                      <span>تصدير Excel</span>
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setExpandedAuditLevels((prev) => ({
                                          ...prev,
                                          [lvl.key]: !prev[lvl.key],
                                        }))
                                      }
                                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border border-amber-300 bg-amber-50/70 hover:bg-amber-100 text-amber-900 rounded-md cursor-pointer"
                                    >
                                      <span>
                                        {isExpanded
                                          ? `إخفاء القائمة (${formatNum(lvl.examples.length)})`
                                          : `عرض الكل (${formatNum(lvl.examples.length)})`}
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

                            {isExpanded && lvl.examples.length > 0 && (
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
                                      {lvl.examples.map((ex, idx) => (
                                        <tr key={`${lvl.key}-${idx}`} className="hover:bg-slate-50/70">
                                          <td className="py-2 px-3 font-num text-slate-400">{idx + 1}</td>
                                          <td className="py-2 px-3 font-bold font-num text-slate-900">{ex.codeOrName}</td>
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
                                          الإجمالي ({formatNum(lvl.examples.length)} قيمة / كود غير مطابق)
                                        </td>
                                        <td className="py-2 px-2.5 font-num">
                                          {formatNum(levelTotalRecords)}
                                        </td>
                                        <td className="py-2 px-3 font-num" dir="ltr">
                                          {levelTotalSales !== 0 ? formatEGP(levelTotalSales) : '—'}
                                        </td>
                                      </tr>
                                    </tfoot>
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
              )}

              {/* Monthly Periods Breakdown & Update Policy */}
              {(report.periodsDetected?.length ?? 0) > 0 && (
                <div className="p-5 border-b border-slate-200 bg-slate-50/60">
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
                    <h5 className="text-xs font-bold text-slate-800">
                      الأشهر المكتشفة في الملف وآلية الحفظ التراكمي
                    </h5>
                    <span className="text-[11px] text-slate-500">
                      تحديث البيانات التعريفية بالدمج (Upsert بدون تكرار) + معالجة كل شهر على حدة
                    </span>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
                    {(report.periodsDetected ?? []).map((p) => (
                      <div
                        key={p.period}
                        className="p-3 bg-white border border-slate-200 rounded-lg text-xs flex flex-col gap-1.5"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="font-bold font-num text-slate-900">
                            {p.period === 'UNSPECIFIED' ? 'فترة غير محددة' : p.period}
                          </span>
                          <span
                            className={`px-2 py-0.5 rounded-md text-[11px] font-semibold ${
                              p.action === 'replace'
                                ? 'bg-amber-50 text-amber-800 border border-amber-200'
                                : 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                            }`}
                          >
                            {p.action === 'replace' ? 'استبدال الشهر الموجود فقط' : 'إضافة شهر جديد (حفظ السابق)'}
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-600 font-num flex items-center justify-between gap-2">
                          <span>VF05N: {formatNum(p.vf05nCount)} سجل</span>
                          <span>إجمالي: {formatEGP(p.vf05nSalesTotal)} · صافي: {formatEGP(p.vf05nNetSalesTotal ?? 0)}</span>
                        </div>
                        <div className="text-[11px] text-slate-600 font-num flex items-center justify-between gap-2">
                          <span>Zsales: {formatNum(p.zsalesCount)} سجل</span>
                          <span>إجمالي: {formatEGP(p.zsalesSalesTotal)} · صافي: {formatEGP(p.zsalesNetSalesTotal ?? 0)}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* 9 Sheets Table */}
              <div className="overflow-x-auto">
                <table className="w-full text-xs text-right">
                  <thead className="bg-slate-50 border-b border-slate-200 font-semibold text-slate-600">
                    <tr>
                      <th className="py-2.5 px-4">ورقة العمل المطلوبة</th>
                      <th className="py-2.5 px-4">الحالة</th>
                      <th className="py-2.5 px-4">عدد الصفوف</th>
                      <th className="py-2.5 px-4">الأعمدة المكتشفة / المفقودة</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(report.sheets ?? []).map((s) => {
                      const missingCols = Array.isArray(s.missingColumns) ? s.missingColumns : [];
                      const detectedCols = Array.isArray(s.detectedColumns) ? s.detectedColumns : [];
                      return (
                        <tr key={s.sheetName}>
                          <td className="py-2.5 px-4 font-semibold text-slate-900">{s.sheetName}</td>
                          <td className="py-2.5 px-4">
                            {s.found && missingCols.length === 0 ? (
                              <span className="text-emerald-700 font-semibold">سليمة</span>
                            ) : (
                              <span className="text-rose-700 font-semibold">ناقصة</span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 font-num text-slate-700">{formatNum(s.rowCount)}</td>
                          <td className="py-2.5 px-4 text-slate-600">
                            {missingCols.length > 0 ? (
                              <span className="text-rose-700 font-medium">مفقود: {missingCols.join('، ')}</span>
                            ) : (
                              <span>{detectedCols.slice(0, 6).join(' · ')}{detectedCols.length > 6 ? ' ...' : ''}</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {/* TAB 2: SNAPSHOT HISTORY & ROLLBACK */}
      {activeTab === 'history' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="p-5 border-b border-slate-200">
            <h3 className="text-sm font-bold text-slate-900">سجل عمليات الاستيراد والنسخ المحفوظة</h3>
            <p className="text-xs text-slate-500 mt-0.5">
              يتم الاحتفاظ بجميع النسخ السابقة في قاعدة البيانات مع إمكانية التراجع الفوري لأي نسخة سابقة.
            </p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs text-right">
              <thead className="bg-slate-50 border-b border-slate-200 font-semibold text-slate-600">
                <tr>
                  <th className="py-3 px-4">#</th>
                  <th className="py-3 px-4">اسم الملف</th>
                  <th className="py-3 px-4">تاريخ الاستيراد</th>
                  <th className="py-3 px-4">بواسطة</th>
                  <th className="py-3 px-4">إجمالي VF05N</th>
                  <th className="py-3 px-4">الضريبة</th>
                  <th className="py-3 px-4">السجلات / غير المرتبط</th>
                  <th className="py-3 px-4">الحالة</th>
                  <th className="py-3 px-4">إجراء</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {loadingBatches ? (
                  <tr>
                    <td colSpan={9} className="py-8 text-center text-slate-500">جاري التحميل...</td>
                  </tr>
                ) : batches.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="py-8 text-center text-slate-500">لا توجد عمليات استيراد مسجلة بعد</td>
                  </tr>
                ) : (
                  batches.map((b) => (
                    <tr key={b.id} className="hover:bg-slate-50/70">
                      <td className="py-3 px-4 font-num text-slate-500">{b.id}</td>
                      <td className="py-3 px-4 font-semibold text-slate-900">{b.filename}</td>
                      <td className="py-3 px-4 font-num text-slate-600">{formatDateTime(b.createdAt)}</td>
                      <td className="py-3 px-4 text-slate-700">{b.importedByName}</td>
                      <td className="py-3 px-4 font-num font-semibold text-slate-900">{formatEGP(b.vf05nSalesTotal)}</td>
                      <td className="py-3 px-4 font-num text-slate-600">{formatEGP(b.vf05nTaxTotal)}</td>
                      <td className="py-3 px-4 font-num text-slate-600">
                        {formatNum(b.vf05nCount)} سجل · {formatNum(b.unlinkedBranchCount)} غير مرتبط
                      </td>
                      <td className="py-3 px-4">
                        {b.status === 'active' ? (
                          <span className="text-emerald-700 font-bold">النسخة النشطة</span>
                        ) : (
                          <span className="text-slate-500">مؤرشفة</span>
                        )}
                      </td>
                      <td className="py-3 px-4">
                        {b.status !== 'active' && (
                          <button
                            onClick={() => handleRollback(b.id)}
                            className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-teal-800 border border-teal-300 bg-teal-50 hover:bg-teal-100 rounded-lg cursor-pointer"
                          >
                            <ArchiveRestore className="w-3.5 h-3.5" />
                            <span>استرجاع هذه النسخة</span>
                          </button>
                        )}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 3: USER MANAGEMENT & SECTOR RBAC */}
      {activeTab === 'users' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          {/* Create User Form */}
          <div className="bg-white border border-slate-200 rounded-xl p-5">
            <h3 className="text-sm font-bold text-slate-900 mb-1">إضافة مستخدم جديد</h3>
            <p className="text-xs text-slate-500 mb-4">
              تُحفظ كلمات المرور مشفرة تلقائياً، مع إلزام المستخدم بتعيين كلمة مرور دائمة عند أول دخول.
            </p>

            {userError && (
              <div className="mb-3 p-2.5 bg-rose-50 border border-rose-200 rounded-lg text-xs text-rose-800">
                {userError}
              </div>
            )}
            {userSuccess && (
              <div className="mb-3 p-2.5 bg-emerald-50 border border-emerald-200 rounded-lg text-xs text-emerald-800">
                {userSuccess}
              </div>
            )}

            <form onSubmit={handleCreateUser} className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">اسم المستخدم</label>
                <input
                  type="text"
                  required
                  dir="ltr"
                  value={newUsername}
                  onChange={(e) => setNewUsername(e.target.value)}
                  placeholder="user.direct"
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg text-left"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">الاسم الكامل</label>
                <input
                  type="text"
                  required
                  value={newFullName}
                  onChange={(e) => setNewFullName(e.target.value)}
                  placeholder="الاسم الكامل"
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">البريد الإلكتروني</label>
                <input
                  type="email"
                  dir="ltr"
                  value={newEmail}
                  onChange={(e) => setNewEmail(e.target.value)}
                  placeholder="user@company.com"
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg text-left"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">الدور الوظيفي والصلاحيات</label>
                <select
                  value={newRole}
                  onChange={(e) => setNewRole(e.target.value as UserRole)}
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg bg-white"
                >
                  <option value="standard_user">مستخدم قياسي (عرض وتصدير فقط)</option>
                  <option value="sector_manager">مدير قطاع / مدير إدارة (عرض + تصدير + تعديل الأهداف)</option>
                  <option value="admin">أدمن / مدير نظام (صلاحية كاملة + رفع Excel)</option>
                </select>
                <p className="text-[11px] text-slate-500 mt-1">{getRolePermissionsHint(newRole)}</p>
              </div>

              {newRole !== 'admin' && (
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1.5">القطاعات المصرح بها</label>
                  <div className="space-y-1.5">
                    {ALL_SECTORS.map((sec) => (
                      <label key={sec} className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={newSectors.includes(sec)}
                          onChange={() => toggleSectorInList(newSectors, setNewSectors, sec)}
                          className="rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                        />
                        <span>{sec}</span>
                      </label>
                    ))}
                  </div>
                </div>
              )}

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="block text-xs font-semibold text-slate-700">كلمة المرور المبدئية (8 أحرف+)</label>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        const gen = generateTempPassword();
                        setNewPassword(gen);
                        setShowNewPassword(true);
                      }}
                      className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded hover:bg-teal-100 cursor-pointer"
                    >
                      <Wand2 className="w-3 h-3" />
                      <span>توليد</span>
                    </button>
                    {newPassword && (
                      <button
                        type="button"
                        onClick={() => {
                          navigator.clipboard.writeText(newPassword).then(() => {
                            setCopiedNewPw(true);
                            setTimeout(() => setCopiedNewPw(false), 2000);
                          }).catch(() => {});
                        }}
                        className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-slate-700 bg-slate-100 border border-slate-200 rounded hover:bg-slate-200 cursor-pointer"
                      >
                        {copiedNewPw ? <Check className="w-3 h-3 text-emerald-700" /> : <Copy className="w-3 h-3" />}
                        <span>{copiedNewPw ? 'نُسخت' : 'نسخ'}</span>
                      </button>
                    )}
                  </div>
                </div>
                <div className="relative">
                  <input
                    type={showNewPassword ? 'text' : 'password'}
                    required
                    minLength={8}
                    dir="ltr"
                    value={newPassword}
                    onChange={(e) => setNewPassword(e.target.value)}
                    placeholder="••••••••"
                    className="w-full pl-9 pr-3 py-2 text-xs border border-slate-300 rounded-lg text-left"
                  />
                  <button
                    type="button"
                    onClick={() => setShowNewPassword((v) => !v)}
                    className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                    aria-label="إظهار أو إخفاء كلمة المرور"
                  >
                    {showNewPassword ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                  </button>
                </div>
              </div>

              <label className="flex items-start gap-2 text-xs text-slate-700 cursor-pointer pt-1">
                <input
                  type="checkbox"
                  checked={newMustChangePassword}
                  onChange={(e) => setNewMustChangePassword(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                />
                <span>إلزام المستخدم بتغيير كلمة المرور عند أول دخول (must_change_password)</span>
              </label>

              <button
                type="submit"
                className="w-full inline-flex items-center justify-center gap-1.5 px-4 py-2 bg-teal-700 hover:bg-teal-800 text-white text-xs font-semibold rounded-lg cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                <span>إنشاء المستخدم</span>
              </button>
            </form>
          </div>

          {/* Users Table */}
          <div className="lg:col-span-2 bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="p-5 border-b border-slate-200">
              <h3 className="text-sm font-bold text-slate-900">المستخدمون المسجلون وصلاحيات الوصول</h3>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs text-right">
                <thead className="bg-slate-50 border-b border-slate-200 font-semibold text-slate-600">
                  <tr>
                    <th className="py-3 px-4">المستخدم</th>
                    <th className="py-3 px-4">الدور</th>
                    <th className="py-3 px-4">القطاعات المسموحة</th>
                    <th className="py-3 px-4">الحالة</th>
                    <th className="py-3 px-4">إجراءات</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {loadingUsers ? (
                    <tr>
                      <td colSpan={5} className="py-8 text-center text-slate-500">جاري التحميل...</td>
                    </tr>
                  ) : (
                    users.map((u) => (
                      <React.Fragment key={u.id}>
                        <tr className="hover:bg-slate-50/70">
                          <td className="py-3 px-4">
                            <div className="font-semibold text-slate-900">{u.fullName}</div>
                            <div className="font-num text-slate-500">{u.username}</div>
                          </td>
                          <td className="py-3 px-4 text-slate-700 font-medium whitespace-nowrap">
                            {getRoleLabel(u.role)}
                          </td>
                          <td className="py-3 px-4 text-slate-600">
                            {u.role === 'admin'
                              ? 'جميع القطاعات'
                              : (Array.isArray(u.allowedSectors) ? u.allowedSectors.join(' · ') : '') || 'لا يوجد'}
                          </td>
                          <td className="py-3 px-4">
                            <div className="space-y-1">
                              <button
                                onClick={() => handleToggleUserActive(u)}
                                disabled={u.id === currentUser.id}
                                className={`font-semibold cursor-pointer disabled:opacity-50 ${
                                  u.isActive ? 'text-emerald-700' : 'text-rose-700'
                                }`}
                              >
                                {u.isActive ? 'مفعل' : 'موقوف'}
                              </button>
                              <div className="text-[11px] font-medium">
                                {u.mustChangePassword ? (
                                  <span className="text-amber-700">بانتظار تغيير كلمة المرور</span>
                                ) : (
                                  <span className="text-slate-500">كلمة مرور دائمة</span>
                                )}
                              </div>
                            </div>
                          </td>
                          <td className="py-3 px-4">
                            <div className="flex flex-wrap items-center gap-1.5">
                              <button
                                onClick={() => {
                                  if (editingUserId === u.id) {
                                    setEditingUserId(null);
                                  } else {
                                    setResetUserId(null);
                                    setEditingUserId(u.id);
                                    setEditFullName(u.fullName);
                                    setEditRole(u.role);
                                    setEditSectors(
                                      Array.isArray(u.allowedSectors) && u.allowedSectors.length > 0
                                        ? u.allowedSectors
                                        : ['التوريد المباشر']
                                    );
                                    setEditPassword('');
                                  }
                                }}
                                className="inline-flex items-center gap-1 px-2.5 py-1 border border-slate-300 rounded text-slate-700 hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                              >
                                <KeyRound className="w-3 h-3" />
                                <span>تعديل الصلاحيات</span>
                              </button>
                              <button
                                onClick={() => {
                                  if (resetUserId === u.id) {
                                    setResetUserId(null);
                                  } else {
                                    setEditingUserId(null);
                                    setResetUserId(u.id);
                                    setResetTempPassword(generateTempPassword());
                                  }
                                }}
                                className="inline-flex items-center gap-1 px-2.5 py-1 border border-amber-300 bg-amber-50/70 rounded text-amber-900 hover:bg-amber-100 cursor-pointer whitespace-nowrap"
                              >
                                <RotateCcw className="w-3 h-3" />
                                <span>إعادة تعيين كلمة المرور</span>
                              </button>
                              {u.id !== currentUser.id && (
                                <button
                                  onClick={() => handleDeleteUser(u)}
                                  className="p-1.5 text-rose-700 hover:bg-rose-50 rounded cursor-pointer"
                                  title="حذف المستخدم"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>
                        {resetUserId === u.id && (
                          <tr className="bg-amber-50/50">
                            <td colSpan={5} className="p-4 border-t border-amber-100">
                              <div className="flex flex-wrap items-end gap-3">
                                <div>
                                  <label className="block text-[11px] font-semibold text-amber-950 mb-1">
                                    كلمة المرور المبدئية الجديدة للمستخدم «{u.fullName}» (8 أحرف+)
                                  </label>
                                  <input
                                    type="text"
                                    dir="ltr"
                                    value={resetTempPassword}
                                    onChange={(e) => setResetTempPassword(e.target.value)}
                                    className="px-3 py-1.5 text-xs font-num border border-amber-300 rounded bg-white text-left min-w-[210px]"
                                  />
                                </div>
                                <button
                                  type="button"
                                  onClick={() => setResetTempPassword(generateTempPassword())}
                                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold border border-slate-300 bg-white rounded hover:bg-slate-50 cursor-pointer"
                                >
                                  <Wand2 className="w-3.5 h-3.5" />
                                  <span>توليد جديدة</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => navigator.clipboard.writeText(resetTempPassword).catch(() => {})}
                                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold border border-slate-300 bg-white rounded hover:bg-slate-50 cursor-pointer"
                                >
                                  <Copy className="w-3.5 h-3.5" />
                                  <span>نسخ</span>
                                </button>
                                <button
                                  type="button"
                                  disabled={resetSaving}
                                  onClick={() => handleResetUserPassword(u)}
                                  className="px-4 py-1.5 bg-amber-700 hover:bg-amber-800 text-white text-xs font-semibold rounded cursor-pointer disabled:opacity-50"
                                >
                                  {resetSaving ? 'جاري التعيين...' : 'حفظ وإلزام بالتغيير عند الدخول التالي'}
                                </button>
                              </div>
                            </td>
                          </tr>
                        )}
                        {editingUserId === u.id && (
                          <tr className="bg-slate-50">
                            <td colSpan={5} className="p-4">
                              <div className="flex flex-wrap items-end gap-4">
                                <div>
                                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">الاسم الكامل</label>
                                  <input
                                    type="text"
                                    value={editFullName}
                                    onChange={(e) => setEditFullName(e.target.value)}
                                    className="px-3 py-1.5 text-xs border border-slate-300 rounded bg-white"
                                  />
                                </div>
                                <div>
                                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">الدور والصلاحية</label>
                                  <select
                                    value={editRole}
                                    onChange={(e) => setEditRole(e.target.value as UserRole)}
                                    disabled={u.id === currentUser.id}
                                    className="px-3 py-1.5 text-xs border border-slate-300 rounded bg-white"
                                  >
                                    <option value="standard_user">مستخدم قياسي (عرض وتصدير)</option>
                                    <option value="sector_manager">مدير قطاع / إدارة (تعديل الأهداف)</option>
                                    <option value="admin">أدمن (صلاحية كاملة)</option>
                                  </select>
                                </div>
                                {editRole !== 'admin' && (
                                  <div className="flex flex-wrap items-center gap-3">
                                    {ALL_SECTORS.map((sec) => (
                                      <label key={sec} className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                                        <input
                                          type="checkbox"
                                          checked={editSectors.includes(sec)}
                                          onChange={() => toggleSectorInList(editSectors, setEditSectors, sec)}
                                        />
                                        <span>{sec}</span>
                                      </label>
                                    ))}
                                  </div>
                                )}
                                <div>
                                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">كلمة مرور دائمة (اختياري)</label>
                                  <input
                                    type="password"
                                    dir="ltr"
                                    value={editPassword}
                                    onChange={(e) => setEditPassword(e.target.value)}
                                    placeholder="اتركه فارغًا دون تغيير"
                                    className="px-3 py-1.5 text-xs border border-slate-300 rounded bg-white text-left"
                                  />
                                </div>
                                <button
                                  onClick={() => handleSaveUserEdit(u.id)}
                                  className="px-4 py-1.5 bg-teal-700 text-white text-xs font-semibold rounded hover:bg-teal-800 cursor-pointer"
                                >
                                  حفظ التعديلات
                                </button>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 4: SUPABASE CLOUD DATABASE SETUP & SQL */}
      {activeTab === 'supabase' && (
        <div className="space-y-6 max-w-5xl">
          <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div>
                <h3 className="text-base font-bold text-slate-900">حالة الربط مع قاعدة بيانات Supabase السحابية</h3>
                <p className="text-xs text-slate-500 mt-1">
                  مشاركة المستخدمين وكلمات المرور وبيانات ملفات Excel وأهداف الفئات والمسابقات بين جميع الأجهزة على Vercel.
                </p>
              </div>
              <button
                type="button"
                onClick={loadSupabaseStatus}
                disabled={sbLoading}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold border border-slate-300 rounded-lg text-slate-700 hover:bg-slate-50 cursor-pointer disabled:opacity-50"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${sbLoading ? 'animate-spin' : ''}`} />
                <span>اختبار الاتصال بـ Supabase</span>
              </button>
            </div>

            {sbStatus && (
              <div
                className={`p-4 rounded-xl border text-xs flex items-start gap-3 ${
                  sbStatus.ok
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-950'
                    : sbStatus.configured
                      ? 'bg-amber-50 border-amber-200 text-amber-950'
                      : 'bg-slate-50 border-slate-200 text-slate-800'
                }`}
              >
                {sbStatus.ok ? (
                  <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
                ) : (
                  <AlertTriangle className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
                )}
                <div className="space-y-1">
                  <div className="font-bold">
                    {sbStatus.ok
                      ? 'متصل بنجاح بـ Supabase السحابية'
                      : sbStatus.configured
                        ? 'متغيرات البيئة مضبوطة ولكن يتطلب تشغيل كود SQL'
                        : 'وضع التخزين المحلي (لم يتم ربط Supabase بعد)'}
                  </div>
                  <p className="leading-relaxed">{sbStatus.message}</p>
                </div>
              </div>
            )}

            <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 text-xs text-slate-700 space-y-2">
              <div className="font-bold text-slate-900">خطوات الربط السحابي على Vercel و Supabase:</div>
              <ol className="list-decimal list-inside space-y-1.5 leading-relaxed">
                <li>أنشئ مشروعاً جديداً على <span className="font-semibold">Supabase.com</span>.</li>
                <li>افتح <span className="font-semibold">SQL Editor</span> في لوحة Supabase، والصق كود SQL أدناه ثم اضغط <span className="font-semibold">Run</span> لإنشاء كافة الجداول.</li>
                <li>من <span className="font-semibold">Project Settings → API</span> انسخ القيم التالية فقط وأضفها في <span className="font-semibold">Vercel Environment Variables</span>:
                  <div className="mt-1.5 grid grid-cols-1 md:grid-cols-2 gap-2 font-num" dir="ltr">
                    <div className="bg-white border border-slate-200 rounded px-3 py-1.5">VITE_SUPABASE_URL</div>
                    <div className="bg-white border border-slate-200 rounded px-3 py-1.5">VITE_SUPABASE_ANON_KEY</div>
                  </div>
                </li>
                <li>أعد نشر المشروع (<span className="font-semibold">Redeploy</span>) على Vercel ليبدأ المزامنة الفورية بين جميع الأجهزة.</li>
              </ol>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="p-4 border-b border-slate-200 flex items-center justify-between gap-4">
              <div>
                <h4 className="text-sm font-bold text-slate-900">كود إنشاء جداول Supabase (supabase/schema.sql)</h4>
                <p className="text-xs text-slate-500 mt-0.5">
                  يشمل جداول المستخدمين (app_users)، الدفعات، القطاعات، الفروع، المبيعات، أهداف الفئات، المسابقات، وسجل المراجع الذكي.
                </p>
              </div>
              <button
                type="button"
                onClick={() => {
                  navigator.clipboard.writeText(SUPABASE_SCHEMA_SQL).then(() => {
                    setCopiedSql(true);
                    setTimeout(() => setCopiedSql(false), 2500);
                  }).catch(() => {});
                }}
                className="inline-flex items-center gap-1.5 px-4 py-2 bg-teal-700 hover:bg-teal-800 text-white text-xs font-semibold rounded-lg cursor-pointer shrink-0"
              >
                {copiedSql ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                <span>{copiedSql ? 'تم نسخ كود SQL!' : 'نسخ كود SQL'}</span>
              </button>
            </div>
            <pre
              dir="ltr"
              className="p-4 bg-slate-950 text-slate-100 text-[11px] font-mono overflow-x-auto max-h-[420px] leading-relaxed text-left"
            >
              {SUPABASE_SCHEMA_SQL}
            </pre>
          </div>
        </div>
      )}

      {/* TAB 4: PROJECT ZIP EXPORT FOR WINDOWS 10 */}
      {activeTab === 'export' && (
        <div className="bg-white border border-slate-200 rounded-xl p-6 max-w-3xl space-y-5">
          <div>
            <h3 className="text-base font-bold text-slate-900">تصدير المشروع كاملًا (ZIP) للتشغيل على Windows 10</h3>
            <p className="text-xs text-slate-600 mt-1">
              يجمع هذا الخيار جميع ملفات الكود المصدري للواجهة والخادم وقاعدة البيانات SQLite والاختبارات في ملف مضغوط واحد جاهز للتشغيل المحلي.
            </p>
          </div>

          <button
            onClick={() => downloadProtectedFile('/api/admin/export-project-zip', 'sales-performance-dashboard.zip')}
            className="inline-flex items-center gap-2 px-5 py-2.5 bg-teal-700 hover:bg-teal-800 text-white text-sm font-semibold rounded-lg transition-colors cursor-pointer"
          >
            <Download className="w-4 h-4" />
            <span>تحميل حزمة المشروع (ZIP)</span>
          </button>

          <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 text-xs text-slate-700 space-y-2">
            <div className="font-bold text-slate-900">خطوات التشغيل على Windows 10 بعد فك الضغط:</div>
            <ol className="list-decimal list-inside space-y-1.5">
              <li>تثبيت Node.js (الإصدار 20 أو 22 LTS).</li>
              <li>فتح موجه الأوامر (CMD أو PowerShell) داخل مجلد المشروع.</li>
              <li>
                تثبيت المكتبات: <code className="font-num bg-white px-1.5 py-0.5 border border-slate-200 rounded">npm install</code>
              </li>
              <li>
                بناء الواجهة: <code className="font-num bg-white px-1.5 py-0.5 border border-slate-200 rounded">npm run build</code>
              </li>
              <li>
                تشغيل النظام: <code className="font-num bg-white px-1.5 py-0.5 border border-slate-200 rounded">npm start</code> ثم فتح{' '}
                <code className="font-num bg-white px-1.5 py-0.5 border border-slate-200 rounded">http://localhost:3000</code>
              </li>
              <li>
                تشغيل اختبارات التحقق الحسابي: <code className="font-num bg-white px-1.5 py-0.5 border border-slate-200 rounded">npm test</code>
              </li>
            </ol>
          </div>
        </div>
      )}
    </div>
  );
};
