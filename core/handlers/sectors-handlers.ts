import { canonicalizeSectorName } from '../../server/excel-engine.ts';
import {
  HandlerHttpError,
  getDynamicActiveSectors,
  hasAllSectorsMarker,
  requireHandlerUser,
  type HandlerContext,
} from './types.ts';

/**
 * Returns dynamically available sectors scoped by the caller's RBAC profile.
 * Admins or wildcard `ALL` users see all active sectors from the `sectors` table
 * (or supplied `sourceSectors` when fetched via Supabase RPC).
 * Non-admin users only see sectors present in both the authoritative list and their allowedSectors.
 * Throws HandlerHttpError(500) if reading sectors fails instead of returning unverified fallback names.
 */
export function handleGetSectors(
  ctx: HandlerContext,
  options?: { sourceSectors?: string[] }
): { sectors: string[] } {
  const u = requireHandlerUser(ctx.user);

  let available: string[];
  if (options && 'sourceSectors' in options) {
    if (!Array.isArray(options.sourceSectors)) {
      throw new HandlerHttpError(500, 'تعذر قراءة قائمة القطاعات من المصدر المعتمد');
    }
    available = Array.from(
      new Set(
        options.sourceSectors
          .map((s) => canonicalizeSectorName(String(s || '')).trim())
          .filter(Boolean)
      )
    );
  } else {
    available = getDynamicActiveSectors(ctx.db);
  }

  if (u.role === 'admin' || hasAllSectorsMarker(u.allowedSectors)) {
    return { sectors: available };
  }

  const userSet = new Set(
    u.allowedSectors.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean)
  );
  if (userSet.size === 0 || available.length === 0) {
    return { sectors: [] };
  }
  const intersected = available.filter((s) =>
    userSet.has(canonicalizeSectorName(s).trim())
  );
  return { sectors: intersected };
}
