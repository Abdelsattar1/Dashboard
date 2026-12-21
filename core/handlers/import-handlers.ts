import {
  commitValidatedImport,
  generateStandardTemplateWorkbook,
  getActiveSalesPeriods,
  rollbackToBatch,
  validateExcelBuffer,
} from '../../server/excel-engine.ts';
import type { ImportBatchHistoryItem } from '../../src/types/bi.ts';
import {
  HandlerHttpError,
  normalizeHandlerError,
  requireHandlerAdmin,
  type HandlerContext,
} from './types.ts';

export function handleValidateImport(
  ctx: HandlerContext,
  input: { bytes: Uint8Array; filename: string }
) {
  requireHandlerAdmin(ctx.user);
  if (!input.bytes || input.bytes.byteLength === 0) {
    throw new HandlerHttpError(400, 'لم يتم إرفاق ملف Excel صالح');
  }
  try {
    const existingPeriods = getActiveSalesPeriods(ctx.db);
    return validateExcelBuffer(input.bytes, input.filename, existingPeriods, ctx.db);
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحليل ملف Excel');
  }
}

export function handleCommitImport(
  ctx: HandlerContext,
  input: { validationToken?: string }
) {
  const u = requireHandlerAdmin(ctx.user);
  if (!input.validationToken) {
    throw new HandlerHttpError(400, 'رمز التحقق مطلوب لاعتماد الاستيراد');
  }
  try {
    const batch = commitValidatedImport(ctx.db, input.validationToken, {
      id: u.id,
      fullName: u.fullName,
    });
    return { success: true as const, batch };
  } catch (err) {
    throw normalizeHandlerError(err, 'فشل اعتماد البيانات');
  }
}

export function handleGetImportHistory(ctx: HandlerContext): { batches: ImportBatchHistoryItem[] } {
  requireHandlerAdmin(ctx.user);
  const rows = ctx.db.prepare(`SELECT * FROM import_batches ORDER BY id DESC`).all() as Array<{
    id: number;
    batch_uuid: string;
    filename: string;
    imported_by_name: string;
    status: 'active' | 'archived';
    vf05n_count: number;
    vf05n_sales_total: number;
    vf05n_net_sales_total?: number;
    vf05n_tax_total: number;
    zsales_count: number;
    zsales_sales_total: number;
    zsales_net_sales_total?: number;
    zsales_tax_total: number;
    unlinked_branch_count: number;
    unlinked_sector_count: number;
    created_at: string;
  }>;
  const batches: ImportBatchHistoryItem[] = rows.map((r) => ({
    id: r.id,
    batchUuid: r.batch_uuid,
    filename: r.filename,
    importedByName: r.imported_by_name,
    status: r.status,
    vf05nCount: r.vf05n_count,
    vf05nSalesTotal: r.vf05n_sales_total,
    vf05nNetSalesTotal: r.vf05n_net_sales_total ?? 0,
    vf05nTaxTotal: r.vf05n_tax_total,
    zsalesCount: r.zsales_count,
    zsalesSalesTotal: r.zsales_sales_total,
    zsalesNetSalesTotal: r.zsales_net_sales_total ?? 0,
    zsalesTaxTotal: r.zsales_tax_total,
    unlinkedBranchCount: r.unlinked_branch_count,
    unlinkedSectorCount: r.unlinked_sector_count,
    createdAt: r.created_at,
  }));
  return { batches };
}

export function handleRollbackImport(ctx: HandlerContext, input: { batchId: number }) {
  requireHandlerAdmin(ctx.user);
  if (!Number.isInteger(input.batchId) || input.batchId <= 0) {
    throw new HandlerHttpError(400, 'معرف النسخة غير صالح');
  }
  try {
    const restored = rollbackToBatch(ctx.db, input.batchId);
    return { success: true as const, batch: restored };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر استرجاع النسخة', { treatNotFoundAs404: true });
  }
}

export function handleGenerateImportTemplate(ctx: HandlerContext): Uint8Array {
  requireHandlerAdmin(ctx.user);
  return generateStandardTemplateWorkbook();
}
