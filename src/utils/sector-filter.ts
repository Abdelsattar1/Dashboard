export interface ParsedSectorFilter {
  mode: 'ALL' | 'UNLINKED' | 'MULTI';
  sectors: string[];
  raw: string;
}

const EMPTY_MARKERS = new Set(['', 'ALL', 'undefined', 'null']);

export function normalizeSectorQueryInput(primary: unknown, secondary?: unknown): string | undefined {
  const raw = primary !== undefined && primary !== null && String(primary).trim() !== '' ? primary : secondary;
  if (raw === undefined || raw === null) return undefined;

  if (Array.isArray(raw)) {
    const items = raw
      .flatMap((entry) => String(entry ?? '').split(','))
      .map((s) => s.trim())
      .filter((s) => s.length > 0 && s !== 'undefined' && s !== 'null');
    if (items.length === 0) return undefined;
    if (items.includes('ALL')) return 'ALL';
    if (items.length === 1 && items[0] === 'UNLINKED') return 'UNLINKED';
    const filtered = items.filter((s) => s !== 'UNLINKED');
    return filtered.length > 0 ? Array.from(new Set(filtered)).join(',') : 'UNLINKED';
  }

  const trimmed = String(raw).trim();
  return trimmed && trimmed !== 'undefined' && trimmed !== 'null' ? trimmed : undefined;
}

export function parseSectorFilter(
  input?: string | string[] | null,
  canonicalizer?: (raw: string) => string
): ParsedSectorFilter {
  if (input === undefined || input === null) {
    return { mode: 'ALL', sectors: [], raw: 'ALL' };
  }

  const tokens = (Array.isArray(input) ? input : String(input).split(','))
    .flatMap((part) => String(part ?? '').split(','))
    .map((s) => s.trim())
    .filter((s) => !EMPTY_MARKERS.has(s));

  if (tokens.length === 0) {
    return { mode: 'ALL', sectors: [], raw: 'ALL' };
  }

  if (tokens.includes('UNLINKED') && tokens.every((t) => t === 'UNLINKED')) {
    return { mode: 'UNLINKED', sectors: [], raw: 'UNLINKED' };
  }

  const seen = new Set<string>();
  const sectors: string[] = [];
  for (const token of tokens) {
    if (token === 'UNLINKED') continue;
    const resolved = canonicalizer ? canonicalizer(token) : token;
    const clean = (resolved || token).trim();
    if (!clean || EMPTY_MARKERS.has(clean) || seen.has(clean)) continue;
    seen.add(clean);
    sectors.push(clean);
  }

  if (sectors.length === 0) {
    return { mode: 'ALL', sectors: [], raw: 'ALL' };
  }

  return {
    mode: 'MULTI',
    sectors,
    raw: sectors.join(','),
  };
}

export function encodeSectorFilter(sectors: string[], canonicalizer?: (raw: string) => string): string {
  const parsed = parseSectorFilter(sectors, canonicalizer);
  return parsed.raw;
}

export function matchesSectorFilter(
  sectorValue: string | null | undefined,
  filterInput: string | string[] | ParsedSectorFilter | null | undefined,
  canonicalizer?: (raw: string) => string
): boolean {
  const parsed =
    filterInput && typeof filterInput === 'object' && !Array.isArray(filterInput) && 'mode' in filterInput
      ? filterInput
      : parseSectorFilter(filterInput, canonicalizer);

  if (parsed.mode === 'ALL') return true;
  const cleanVal = (sectorValue || '').trim();
  const canonVal = cleanVal && cleanVal !== 'غير مرتبط بقطاع' && canonicalizer ? canonicalizer(cleanVal) : cleanVal;

  if (parsed.mode === 'UNLINKED') {
    return !canonVal || canonVal === 'غير مرتبط بقطاع';
  }
  return Boolean(canonVal && parsed.sectors.includes(canonVal));
}

export function formatSectorFilterSummary(
  input?: string | string[] | null,
  options?: {
    allLabel?: string;
    unlinkedLabel?: string;
    separator?: string;
    maxInline?: number;
  }
): string {
  const parsed = parseSectorFilter(input);
  if (parsed.mode === 'ALL') {
    return options?.allLabel ?? 'جميع القطاعات';
  }
  if (parsed.mode === 'UNLINKED') {
    return options?.unlinkedLabel ?? 'سجلات غير مرتبطة بقطاع';
  }
  const sep = options?.separator ?? ' + ';
  const maxInline = options?.maxInline;
  if (maxInline && maxInline > 0 && parsed.sectors.length > maxInline) {
    const shown = parsed.sectors.slice(0, maxInline).join('، ');
    const remaining = parsed.sectors.length - maxInline;
    return `${parsed.sectors.length} قطاعات: ${shown} (+${remaining})`;
  }
  return parsed.sectors.join(sep);
}

export function formatSectorFilterExportTag(input?: string | string[] | null): string | null {
  const parsed = parseSectorFilter(input);
  if (parsed.mode === 'ALL') return null;
  if (parsed.mode === 'UNLINKED') return 'غير_مرتبط_بقطاع';
  if (parsed.sectors.length === 1) return parsed.sectors[0];
  if (parsed.sectors.length === 2) return `${parsed.sectors[0]}_${parsed.sectors[1]}`;
  return `${parsed.sectors.length}_قطاعات_${parsed.sectors[0]}`;
}

export function reconcileCascadingFilterValue(
  currentValue: string,
  validValues: readonly string[],
  normalizer?: (v: string) => string
): string {
  if (!currentValue || currentValue === 'ALL') return 'ALL';
  const norm = normalizer ?? ((v: string) => v.trim());
  const target = norm(currentValue);
  if (!target) return 'ALL';
  const match = validValues.find((v) => norm(v) === target);
  return match !== undefined ? match : 'ALL';
}

