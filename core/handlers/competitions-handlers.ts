import {
  createCompetition,
  deleteCompetition,
  getAvailableCatalogItems,
  getCompetitionAnalytics,
  listCompetitions,
  saveCompetitionTargets,
  updateCompetition,
  type CompetitionItemInput,
  type CompetitionTargetInput,
} from '../../server/competitions-engine.ts';
import type { CompetitionSectorGroupLabels } from '../../src/types/bi.ts';
import {
  HandlerHttpError,
  normalizeHandlerError,
  requireHandlerAdmin,
  requireHandlerTargetEditor,
  requireHandlerUser,
  type HandlerContext,
} from './types.ts';

function parsePositiveCompetitionId(raw: unknown): number {
  const compId = Number(raw);
  if (!Number.isInteger(compId) || compId <= 0) {
    throw new HandlerHttpError(400, 'معرف المسابقة غير صالح');
  }
  return compId;
}

export function handleListCompetitions(ctx: HandlerContext) {
  requireHandlerUser(ctx.user);
  try {
    return {
      competitions: listCompetitions(ctx.db),
      catalogItems: getAvailableCatalogItems(ctx.db),
    };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحميل قائمة المسابقات');
  }
}

export function handleGetCompetitionAnalytics(
  ctx: HandlerContext,
  input: {
    competitionId?: number | string | null;
    sector?: string;
    startDate?: string;
    endDate?: string;
  }
) {
  const u = requireHandlerUser(ctx.user);
  const compIdRaw =
    input.competitionId !== undefined && input.competitionId !== null && input.competitionId !== ''
      ? Number(input.competitionId)
      : null;
  const compId = compIdRaw && Number.isInteger(compIdRaw) && compIdRaw > 0 ? compIdRaw : null;

  try {
    return getCompetitionAnalytics(ctx.db, u, compId, {
      sector: input.sector,
      startDate: input.startDate?.trim() || undefined,
      endDate: input.endDate?.trim() || undefined,
    });
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحميل تحليل المسابقة', { treatNotFoundAs404: true });
  }
}

export function handleCreateCompetition(
  ctx: HandlerContext,
  input: {
    name?: string;
    items?: CompetitionItemInput[];
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: CompetitionSectorGroupLabels;
  }
) {
  const u = requireHandlerAdmin(ctx.user);
  try {
    const created = createCompetition(
      ctx.db,
      { id: u.id },
      {
        name: String(input.name || ''),
        items: input.items,
        group1Label: input.group1Label,
        group2Label: input.group2Label,
        sectorGroupLabels: input.sectorGroupLabels,
      }
    );
    return { competition: created };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر إنشاء المسابقة');
  }
}

export function handleUpdateCompetition(
  ctx: HandlerContext,
  input: {
    competitionId: number;
    name?: string;
    isActive?: boolean;
    items?: CompetitionItemInput[];
    sectorScope?: string;
    group1Label?: string;
    group2Label?: string;
    sectorGroupLabels?: CompetitionSectorGroupLabels;
  }
) {
  requireHandlerAdmin(ctx.user);
  const compId = parsePositiveCompetitionId(input.competitionId);
  try {
    const updated = updateCompetition(ctx.db, compId, {
      name: input.name,
      isActive: input.isActive,
      items: input.items,
      sectorScope: input.sectorScope,
      group1Label: input.group1Label,
      group2Label: input.group2Label,
      sectorGroupLabels: input.sectorGroupLabels,
    });
    return { competition: updated };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحديث المسابقة', { treatNotFoundAs404: true });
  }
}

export function handleDeleteCompetition(
  ctx: HandlerContext,
  input: { competitionId: number }
): { success: true } {
  requireHandlerAdmin(ctx.user);
  const compId = parsePositiveCompetitionId(input.competitionId);
  try {
    deleteCompetition(ctx.db, compId);
    return { success: true };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حذف المسابقة', { treatNotFoundAs404: true });
  }
}

export function handlePutCompetitionTargets(
  ctx: HandlerContext,
  input: {
    competitionId: number;
    targets?: CompetitionTargetInput[];
  }
): { success: true } {
  const u = requireHandlerTargetEditor(ctx.user);
  const compId = parsePositiveCompetitionId(input.competitionId);
  if (!Array.isArray(input.targets)) {
    throw new HandlerHttpError(400, 'صيغة الأهداف غير صالحة');
  }
  try {
    saveCompetitionTargets(ctx.db, compId, input.targets, u);
    return { success: true };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حفظ الأهداف الكمية', { treatNotFoundAs404: true });
  }
}
