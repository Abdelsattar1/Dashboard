import { canonicalizeSectorName } from '../../server/excel-engine.ts';
import {
  getDynamicActiveSectors,
  hasAllSectorsMarker,
  requireHandlerUser,
  type HandlerContext,
} from './types.ts';

/**
 * Returns dynamically available sectors scoped by the caller's RBAC profile.
 * Admins or wildcard `ALL` users see all active sectors from the `sectors` table
 * (or supplied `sourceSectors` when fetched via Supabase RPC).
 */
export function handleGetSectors(
  ctx: HandlerContext,
  options?: { sourceSectors?: string[] }
): { sectors: string[] } {
  const u = requireHandlerUser(ctx.user);
  const available = Array.isArray(options?.sourceSectors)
    ? options!.sourceSectors
    : getDynamicActiveSectors(ctx.db);

  if (u.role === 'admin' || hasAllSectorsMarker(u.allowedSectors)) {
    return { sectors: available };
  }

  const userSet = new Set(
    u.allowedSectors.map((s) => canonicalizeSectorName(s).trim()).filter(Boolean)
  );
  const intersected = available.filter((s) =>
    userSet.has(canonicalizeSectorName(s).trim())
  );
  return { sectors: intersected.length > 0 ? intersected : Array.from(userSet) };
}
