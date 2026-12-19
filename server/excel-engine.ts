import type Database from 'better-sqlite3';
import * as XLSXModule from 'xlsx';
import type {
  ComprehensiveAuditReport,
  DiagnosticIssueExample,
  DiagnosticLevelKey,
  ImportBatchHistoryItem,
  ImportPeriodSummary,
  ImportValidationReport,
  SheetCheckSummary,
  SourceMismatchBillingTypeRow,
  SourceMismatchBreakdown,
  SourceMismatchDocSample,
  SourceMismatchEntityRow,
  SourceMismatchSectorRow,
  UserRole,
  ValidationDiagnosticLevel,
  ValidationIssue,
} from '../src/types/bi.ts';
import {
  canonicalCompareCode,
  normalizeArabic,
  normalizeCode,
  stripLeadingZeros,
} from '../src/utils/normalize.ts';

export { canonicalCompareCode, normalizeArabic, normalizeCode, stripLeadingZeros };

const XLSX = (
  (XLSXModule as unknown as { default?: typeof XLSXModule }).default &&
  typeof (XLSXModule as unknown as { default?: typeof XLSXModule }).default?.read === 'function'
    ? (XLSXModule as unknown as { default: typeof XLSXModule }).default
    : XLSXModule
) as typeof XLSXModule;

export const REQUIRED_SHEETS = [
  'VF05N (2)',
  'Zsales_Price (2)',
  'القطاعات',
  'اهداف القطاعات',
  'تعريف المستخدمين',
  'تعريف الفروع و الاهداف',
  'تعريف الادارات والقطاعات',
  'تعريف مندوبى البيع',
  'تعريف الاصناف',
] as const;

export const ORIGINAL_SECTORS = [
  'التوريد المباشر',
  'التوريد المركزي',
  'التوب ريتيل',
  'الجيش',
] as const;

export function canonicalizeSectorName(raw: string): string {
  const trimmed = String(raw || '').replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ').trim();
  if (!trimmed) return '';
  const norm = normalizeArabic(trimmed);
  for (const s of ORIGINAL_SECTORS) {
    if (normalizeArabic(s) === norm) {
      return s;
    }
  }
  if (norm.includes('مباشر') && norm.includes('توريد')) return 'التوريد المباشر';
  if (norm.includes('مركزي') && norm.includes('توريد')) return 'التوريد المركزي';
  if ((norm.includes('توب') && norm.includes('ريتيل')) || (norm.includes('تجزئ') && norm.includes('مميز'))) return 'التوب ريتيل';
  if (norm === 'الجيش' || norm.includes('جيش')) return 'الجيش';
  return trimmed;
}

function normalizeHeader(h: string): string {
  return normalizeArabic(String(h || '').replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ').replace(/[._:-]+/g, ' '));
}

function readCellAsText(cell: XLSXModule.CellObject | undefined): string {
  if (!cell || cell.v === undefined || cell.v === null) return '';
  const clean = (val: string) => val.replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ').replace(/\s+/g, ' ').trim();
  if (cell.t === 's') return clean(String(cell.v));
  if (cell.t === 'n') {
    if (cell.w !== undefined && cell.w !== null) {
      const w = clean(String(cell.w));
      if (/^0\d+$/.test(w) || /^\d+$/.test(w)) {
        return w;
      }
    }
    return clean(String(cell.v));
  }
  if (cell.t === 'd' && cell.v instanceof Date) {
    return cell.v.toISOString().slice(0, 10);
  }
  return clean(String(cell.w ?? cell.v));
}

function readCellAsCode(cell: XLSXModule.CellObject | undefined): string {
  if (!cell || cell.v === undefined || cell.v === null) return '';
  if (cell.t === 's') return normalizeCode(String(cell.v));
  if (cell.t === 'n') {
    const numVal = Number(cell.v);
    if (cell.w !== undefined && cell.w !== null) {
      const rawW = String(cell.w);
      const wNorm = normalizeCode(rawW);
      if (/^\d+$/.test(wNorm) && (!/[eE]/.test(rawW) || Number(wNorm) === numVal)) {
        return wNorm;
      }
    }
    if (Number.isFinite(numVal) && Math.abs(numVal - Math.round(numVal)) < 1e-9 && Math.abs(numVal) <= Number.MAX_SAFE_INTEGER) {
      return normalizeCode(String(Math.round(numVal)));
    }
    return normalizeCode(String(cell.v));
  }
  return normalizeCode(String(cell.w ?? cell.v));
}

export function parseNumericValue(raw: unknown): number | null {
  if (raw === undefined || raw === null || raw === '') return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  let s = String(raw).trim();
  if (!s) return null;

  // Convert Arabic/Persian digits to Western 0-9, normalize Unicode minus signs, and clean invisible marks
  s = s
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .replace(/[\u2212\u2013\u2014]/g, '-')
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, '')
    .trim();

  let negative = false;
  if (s.endsWith('-')) {
    negative = true;
    s = s.slice(0, -1).trim();
  } else if (s.startsWith('(') && s.endsWith(')')) {
    negative = true;
    s = s.slice(1, -1).trim();
  }

  s = s.replace(/[,\s]/g, '').replace(/(?:EGP|L\.?E\.?|SAR|USD|ج\.?م\.?|جنيه|\$|£|€)/gi, '');
  if (!/^[-+]?\d*(\.\d+)?$/.test(s) || s === '-' || s === '+' || s === '.') {
    return null;
  }
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return negative ? -Math.abs(num) : num;
}

function readCellAsNumber(cell: XLSXModule.CellObject | undefined): number | null {
  if (!cell) return null;
  if (cell.t === 'n' && cell.v !== undefined && cell.v !== null) {
    return Number.isFinite(Number(cell.v)) ? Number(cell.v) : null;
  }
  const raw = cell.v !== undefined && cell.v !== null && cell.v !== '' ? cell.v : cell.w;
  return parseNumericValue(raw);
}

export function excelSerialToIsoDate(serial: number): string {
  if (!Number.isFinite(serial) || serial < 1 || serial > 2958465) {
    return '';
  }
  const wholeDays = Math.floor(serial);
  // Excel's 1900 date system treats 1900 as a leap year (serial 60 = 1900-02-29)
  const utcDays = wholeDays >= 60 ? wholeDays - 25569 : wholeDays - 25568;
  const dt = new Date(utcDays * 86400000);
  if (Number.isNaN(dt.getTime())) return '';
  return dt.toISOString().slice(0, 10);
}

function readCellAsDate(cell: XLSXModule.CellObject | undefined): string {
  if (!cell || cell.v === undefined || cell.v === null) return '';
  if (cell.t === 'n' && typeof cell.v === 'number') {
    const parseDateCode = XLSX?.SSF?.parse_date_code;
    if (typeof parseDateCode === 'function') {
      const parsed = parseDateCode(cell.v);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        const mm = String(parsed.m).padStart(2, '0');
        const dd = String(parsed.d).padStart(2, '0');
        return `${parsed.y}-${mm}-${dd}`;
      }
    }
    const iso = excelSerialToIsoDate(cell.v);
    if (iso) return iso;
  }
  if (cell.t === 'd' && cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
    return cell.v.toISOString().slice(0, 10);
  }
  const str = String(cell.w ?? cell.v)
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ')
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .trim();
  if (!str) return '';

  // Match DD.MM.YYYY or DD/MM/YYYY (or MM/DD/YYYY if second part > 12)
  const dmy = str.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$/);
  if (dmy) {
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[2]);
    const yearRaw = dmy[3];
    const yyyy = yearRaw.length === 2 ? `20${yearRaw}` : yearRaw;
    if (p2 > 12 && p1 <= 12) {
      return `${yyyy}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
    }
    return `${yyyy}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
  }

  // Match YYYY-MM-DD or YYYY/MM/DD
  const ymd = str.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})/);
  if (ymd) {
    const yyyy = ymd[1];
    const mm = ymd[2].padStart(2, '0');
    const dd = ymd[3].padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }

  return str;
}

const ARABIC_MONTH_MAP: Array<[string, number]> = [
  ['يناير', 1],
  ['فبراير', 2],
  ['مارس', 3],
  ['ابريل', 4],
  ['مايو', 5],
  ['يونيو', 6],
  ['يونيه', 6],
  ['يوليو', 7],
  ['يوليه', 7],
  ['اغسطس', 8],
  ['سبتمبر', 9],
  ['اكتوبر', 10],
  ['نوفمبر', 11],
  ['ديسمبر', 12],
  ['january', 1],
  ['jan', 1],
  ['february', 2],
  ['feb', 2],
  ['march', 3],
  ['mar', 3],
  ['april', 4],
  ['apr', 4],
  ['may', 5],
  ['june', 6],
  ['jun', 6],
  ['july', 7],
  ['jul', 7],
  ['august', 8],
  ['aug', 8],
  ['september', 9],
  ['sept', 9],
  ['sep', 9],
  ['october', 10],
  ['oct', 10],
  ['november', 11],
  ['nov', 11],
  ['december', 12],
  ['dec', 12],
];

function isValidYearMonth(year: number, month: number): boolean {
  return Number.isInteger(year) && year >= 1990 && year <= 2099 && Number.isInteger(month) && month >= 1 && month <= 12;
}

export function parseSalesPeriodFromCell(cell: XLSXModule.CellObject | undefined): string {
  if (!cell || cell.v === undefined || cell.v === null) return '';

  if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
    const intVal = Math.trunc(cell.v);
    if (intVal === cell.v && intVal >= 199001 && intVal <= 209912) {
      const y = Math.floor(intVal / 100);
      const m = intVal % 100;
      if (isValidYearMonth(y, m)) {
        return `${y}-${String(m).padStart(2, '0')}`;
      }
    }
    const iso = readCellAsDate(cell);
    if (/^\d{4}-\d{2}/.test(iso)) {
      return iso.slice(0, 7);
    }
  }

  if (cell.t === 'd' && cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
    return cell.v.toISOString().slice(0, 7);
  }

  const rawText = String(cell.w ?? cell.v)
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ')
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .trim();
  if (!rawText) return '';

  // YYYY-MM or YYYY/MM or YYYY-MM-DD
  const ym = rawText.match(/^(\d{4})[./-](\d{1,2})(?:[./-]\d{1,2})?/);
  if (ym) {
    const y = Number(ym[1]);
    const m = Number(ym[2]);
    if (isValidYearMonth(y, m)) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // MM/YYYY or MM-YYYY
  const my = rawText.match(/^(\d{1,2})[./-](\d{4})$/);
  if (my) {
    const m = Number(my[1]);
    const y = Number(my[2]);
    if (isValidYearMonth(y, m)) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // DD/MM/YYYY or DD.MM.YYYY
  const dmy = rawText.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$/);
  if (dmy) {
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[2]);
    const yearRaw = dmy[3];
    const y = Number(yearRaw.length === 2 ? `20${yearRaw}` : yearRaw);
    const m = p2 > 12 && p1 <= 12 ? p1 : p2;
    if (isValidYearMonth(y, m)) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // YYYYMM compact text
  const compact = rawText.match(/^(20\d{2}|19\d{2})(\d{2})$/);
  if (compact) {
    const y = Number(compact[1]);
    const m = Number(compact[2]);
    if (isValidYearMonth(y, m)) {
      return `${y}-${String(m).padStart(2, '0')}`;
    }
  }

  // Named Arabic/English month + year (e.g. "نوفمبر 2026", "Nov-2026", "2026 نوفمبر")
  const norm = normalizeArabic(rawText);
  const yearMatch = norm.match(/\b(19\d{2}|20\d{2})\b/);
  if (yearMatch) {
    const y = Number(yearMatch[1]);
    for (const [label, m] of ARABIC_MONTH_MAP) {
      if (norm.includes(label) && isValidYearMonth(y, m)) {
        return `${y}-${String(m).padStart(2, '0')}`;
      }
    }
  }

  return '';
}

export function extractMonthKey(billingDate: string | null | undefined): string {
  const trimmed = String(billingDate || '').trim();
  const m = trimmed.match(/^(\d{4})-(\d{2})(?:-\d{2})?/);
  if (m && isValidYearMonth(Number(m[1]), Number(m[2]))) {
    return `${m[1]}-${m[2]}`;
  }
  return 'UNSPECIFIED';
}

export function extractBillingMonthAndDate(
  billingDate: string,
  rawDateCell?: XLSXModule.CellObject,
  rawPeriodCell?: XLSXModule.CellObject
): { monthKey: string; billingDate: string } {
  let fromDate = '';
  const trimmedDate = String(billingDate || '').trim();
  const isoMatch = trimmedDate.match(/^(\d{4})-(\d{2})(?:-\d{2})?$/);
  if (isoMatch && isValidYearMonth(Number(isoMatch[1]), Number(isoMatch[2]))) {
    fromDate = `${isoMatch[1]}-${isoMatch[2]}`;
  } else if (rawDateCell) {
    fromDate = parseSalesPeriodFromCell(rawDateCell);
  }

  const fromPeriod = rawPeriodCell ? parseSalesPeriodFromCell(rawPeriodCell) : '';
  const monthKey = fromDate || fromPeriod || 'UNSPECIFIED';

  let normalizedDate = trimmedDate;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(normalizedDate) && monthKey !== 'UNSPECIFIED') {
    normalizedDate = `${monthKey}-01`;
  }

  return { monthKey, billingDate: normalizedDate };
}

export function getActiveSalesPeriods(db: Database.Database): string[] {
  const active = db
    .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number } | undefined;
  if (!active) return [];
  const rows = db
    .prepare(`SELECT DISTINCT billing_date FROM sales_records WHERE batch_id = ?`)
    .all(active.id) as Array<{ billing_date: string | null }>;
  const periods = new Set<string>();
  for (const r of rows) {
    periods.add(extractMonthKey(r.billing_date));
  }
  return Array.from(periods).sort();
}

interface ParsedSheetTable {
  headers: string[];
  headerRowIndex: number;
  rows: Array<Record<string, XLSXModule.CellObject | undefined>>;
}

function extractSheetTable(ws: XLSXModule.WorkSheet, hintKeywords: string[]): ParsedSheetTable {
  const ref = ws['!ref'];
  if (!ref) {
    return { headers: [], headerRowIndex: 0, rows: [] };
  }
  const range = XLSX.utils.decode_range(ref);
  const maxScanRow = Math.min(range.e.r, range.s.r + 12);

  let bestHeaderRow = range.s.r;
  let bestScore = -1;

  for (let r = range.s.r; r <= maxScanRow; r++) {
    let score = 0;
    let nonEmpty = 0;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr] as XLSXModule.CellObject | undefined;
      const val = readCellAsText(cell);
      if (val) {
        nonEmpty++;
        const norm = normalizeHeader(val);
        if (hintKeywords.some((kw) => norm.includes(normalizeHeader(kw)))) {
          score += 3;
        }
      }
    }
    const totalScore = (nonEmpty >= 2 ? 100 : 0) + score * 10 + nonEmpty;
    if (nonEmpty > 0 && score > 0 && totalScore > bestScore) {
      bestScore = totalScore;
      bestHeaderRow = r;
    } else if (bestScore === -1 && nonEmpty > 0) {
      bestHeaderRow = r;
      bestScore = nonEmpty;
    }
  }

  const headers: string[] = [];
  const colIndices: number[] = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: bestHeaderRow, c });
    const headerText = readCellAsText(ws[addr] as XLSXModule.CellObject | undefined);
    if (headerText) {
      headers.push(headerText);
      colIndices.push(c);
    }
  }

  const rows: Array<Record<string, XLSXModule.CellObject | undefined>> = [];
  for (let r = bestHeaderRow + 1; r <= range.e.r; r++) {
    const rowObj: Record<string, XLSXModule.CellObject | undefined> = {};
    let hasAnyValue = false;
    for (let i = 0; i < headers.length; i++) {
      const c = colIndices[i];
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr] as XLSXModule.CellObject | undefined;
      rowObj[headers[i]] = cell;
      if (cell && cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== '') {
        hasAnyValue = true;
      }
    }
    if (hasAnyValue) {
      rows.push(rowObj);
    }
  }

  return { headers, headerRowIndex: bestHeaderRow, rows };
}

function findColumnHeader(headers: string[], aliases: string[]): string | null {
  const normMap = new Map<string, string>();
  const noSpaceMap = new Map<string, string>();
  for (const h of headers) {
    const nh = normalizeHeader(h);
    normMap.set(nh, h);
    noSpaceMap.set(nh.replace(/\s+/g, ''), h);
  }
  for (const alias of aliases) {
    const na = normalizeHeader(alias);
    const match = normMap.get(na) ?? noSpaceMap.get(na.replace(/\s+/g, ''));
    if (match) return match;
  }
  // Partial fallback only for multi-word unambiguous aliases
  for (const alias of aliases) {
    const normAlias = normalizeHeader(alias);
    if (normAlias.length < 4) continue;
    for (const [normH, origH] of normMap.entries()) {
      if (normH.includes(normAlias)) return origH;
    }
  }
  return null;
}

const NON_PERIOD_HEADER_KEYWORDS = ['هدف', 'مستهدف', 'target', 'قيمه', 'value', 'مبيعات', 'sales', 'ضريب', 'tax', 'كمي', 'qty', 'quantity'];

function findPeriodColumnHeader(
  headers: string[],
  excludedHeaders: Array<string | null | undefined> = []
): string | null {
  const excludedSet = new Set(excludedHeaders.filter((h): h is string => Boolean(h)));
  const candidates = headers.filter((h) => {
    if (excludedSet.has(h)) return false;
    const nh = normalizeHeader(h);
    return !NON_PERIOD_HEADER_KEYWORDS.some((kw) => nh.includes(kw));
  });
  return findColumnHeader(candidates, [
    'الفترة',
    'الشهر',
    'الشهر/السنة',
    'الشهر والسنة',
    'الشهر - السنة',
    'تاريخ الفترة',
    'Period',
    'Month',
    'Fiscal Period',
    'Year-Month',
    'Year Month',
    'CalMonth',
    'Billing Month',
    'Billing Period',
    'Posting Period',
  ]);
}

function findSheetByName(wb: XLSXModule.WorkBook, targetName: string): { actualName: string; ws: XLSXModule.WorkSheet } | null {
  if (wb.Sheets[targetName]) {
    return { actualName: targetName, ws: wb.Sheets[targetName] };
  }
  const normTarget = normalizeArabic(targetName);
  for (const name of wb.SheetNames) {
    if (normalizeArabic(name) === normTarget) {
      return { actualName: name, ws: wb.Sheets[name] };
    }
  }
  return null;
}

export interface EntityPeriodHistoryEntry {
  entityType: 'chain' | 'branch' | 'rep';
  entityCode: string;
  entityName: string;
  periodKey: string;
  effectiveFrom: string;
  effectiveTo: string;
  sectorName: string;
  departmentName: string;
  chainCode: string;
  chainName: string;
  supervisorName: string;
  repCode: string;
  repName: string;
  monthlyTarget: number;
  isExplicitHistory?: boolean;
  hasExplicitDept?: boolean;
  seq?: number;
}

export interface PeriodHistoryIndex {
  entries: EntityPeriodHistoryEntry[];
  resolve: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name: string | null | undefined,
    monthKey: string,
    billingDate: string,
    sectorHint?: string
  ) => EntityPeriodHistoryEntry | undefined;
  resolveByPeriodOnly: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name: string | null | undefined,
    monthKey: string,
    billingDate: string,
    sectorHint?: string
  ) => EntityPeriodHistoryEntry | undefined;
  getAllForEntity: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ) => EntityPeriodHistoryEntry[];
  getLatest: (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ) => EntityPeriodHistoryEntry | undefined;
}

function getEffectiveOrderStamp(entry: { periodKey: string; effectiveFrom: string; seq?: number }): string {
  if (entry.effectiveFrom) return entry.effectiveFrom;
  if (entry.periodKey && entry.periodKey !== 'UNSPECIFIED') return `${entry.periodKey}-01`;
  return '';
}

function pickBestPeriodEntry(
  candidates: EntityPeriodHistoryEntry[],
  monthKey: string,
  billingDate: string,
  explicitOnly = false,
  sectorHint?: string
): EntityPeriodHistoryEntry | undefined {
  if (candidates.length === 0) return undefined;
  let pool = explicitOnly
    ? candidates.filter((c) => Boolean(c.isExplicitHistory || c.periodKey || c.effectiveFrom))
    : candidates;
  if (pool.length === 0) return undefined;
  const cleanHint = sectorHint ? canonicalizeSectorName(sectorHint) : '';
  if (cleanHint) {
    const sectorPool = pool.filter((c) => canonicalizeSectorName(c.sectorName) === cleanHint);
    if (sectorPool.length > 0) {
      pool = sectorPool;
    }
  }

  const cleanDate = /^\d{4}-\d{2}-\d{2}$/.test(billingDate) ? billingDate : '';
  const cleanMonth =
    monthKey && monthKey !== 'UNSPECIFIED' && /^\d{4}-\d{2}$/.test(monthKey)
      ? monthKey
      : cleanDate
        ? cleanDate.slice(0, 7)
        : '';
  const effDate = cleanDate || (cleanMonth ? `${cleanMonth}-15` : '');

  if (!cleanMonth && !effDate) {
    const defaults = pool.filter((c) => !c.periodKey && !c.effectiveFrom);
    if (defaults.length > 0) return defaults[defaults.length - 1];
    return [...pool].sort((a, b) => {
      const cmp = getEffectiveOrderStamp(b).localeCompare(getEffectiveOrderStamp(a));
      if (cmp !== 0) return cmp;
      return (b.seq ?? 0) - (a.seq ?? 0);
    })[0];
  }

  // 1. Exact effective-date range match (`effectiveFrom <= effDate <= effectiveTo`)
  const rangeMatches = pool.filter((c) => {
    if (!c.effectiveFrom) return false;
    if (effDate < c.effectiveFrom) return false;
    if (c.effectiveTo && effDate > c.effectiveTo) return false;
    return true;
  });
  if (rangeMatches.length > 0) {
    rangeMatches.sort((a, b) => {
      const fromCmp = b.effectiveFrom.localeCompare(a.effectiveFrom);
      if (fromCmp !== 0) return fromCmp;
      const toScoreA = a.effectiveTo ? 1 : 0;
      const toScoreB = b.effectiveTo ? 1 : 0;
      if (toScoreA !== toScoreB) return toScoreB - toScoreA;
      return (b.seq ?? 0) - (a.seq ?? 0);
    });
    return rangeMatches[0];
  }

  // 2. Exact month (`periodKey === cleanMonth`) without violating effectiveFrom/effectiveTo
  if (cleanMonth) {
    const exactMonthMatches = pool.filter((c) => {
      if (c.periodKey !== cleanMonth) return false;
      if (c.effectiveFrom && effDate < c.effectiveFrom) return false;
      if (c.effectiveTo && effDate > c.effectiveTo) return false;
      return true;
    });
    if (exactMonthMatches.length > 0) {
      exactMonthMatches.sort((a, b) => (b.seq ?? 0) - (a.seq ?? 0));
      return exactMonthMatches[0];
    }

    // 3. Most recent prior explicit period <= cleanMonth (open-ended forward carry-forward)
    const priorMatches = pool.filter((c) => {
      if (!c.periodKey || c.periodKey === 'UNSPECIFIED') return false;
      if (c.periodKey > cleanMonth) return false;
      if (c.effectiveFrom && effDate < c.effectiveFrom) return false;
      if (c.effectiveTo && effDate > c.effectiveTo) return false;
      return true;
    });
    if (priorMatches.length > 0) {
      priorMatches.sort((a, b) => {
        const pCmp = b.periodKey.localeCompare(a.periodKey);
        if (pCmp !== 0) return pCmp;
        const fromCmp = (b.effectiveFrom || '').localeCompare(a.effectiveFrom || '');
        if (fromCmp !== 0) return fromCmp;
        return (b.seq ?? 0) - (a.seq ?? 0);
      });
      return priorMatches[0];
    }
  }

  if (explicitOnly) return undefined;

  // 4. Default / unbounded master entry (`periodKey === '' && effectiveFrom === ''`)
  const defaultMatches = pool.filter((c) => !c.periodKey && !c.effectiveFrom);
  if (defaultMatches.length > 0) {
    return defaultMatches[defaultMatches.length - 1];
  }

  return undefined;
}

export function createPeriodHistoryIndex(rawEntries: EntityPeriodHistoryEntry[]): PeriodHistoryIndex {
  const entries = rawEntries.map((e, idx) => ({
    ...e,
    seq: e.seq ?? idx,
  }));

  const byExactCode = new Map<string, EntityPeriodHistoryEntry[]>();
  const byCanonCode = new Map<string, EntityPeriodHistoryEntry[]>();
  const byNormName = new Map<string, EntityPeriodHistoryEntry[]>();

  const pushBucket = (map: Map<string, EntityPeriodHistoryEntry[]>, key: string, val: EntityPeriodHistoryEntry) => {
    if (!key) return;
    const arr = map.get(key) ?? [];
    arr.push(val);
    map.set(key, arr);
  };

  for (const e of entries) {
    const exact = normalizeCode(e.entityCode);
    const canon = canonicalCompareCode(e.entityCode);
    const normName = normalizeArabic(e.entityName);
    if (exact) pushBucket(byExactCode, `${e.entityType}::${exact}`, e);
    if (canon) pushBucket(byCanonCode, `${e.entityType}::${canon}`, e);
    if (normName) pushBucket(byNormName, `${e.entityType}::${normName}`, e);
  }

  const getAllForEntity = (
    entityType: 'chain' | 'branch' | 'rep',
    code: string | null | undefined,
    name?: string | null
  ): EntityPeriodHistoryEntry[] => {
    const exact = normalizeCode(code || '');
    if (exact) {
      const m1 = byExactCode.get(`${entityType}::${exact}`);
      if (m1 && m1.length > 0) return m1;
      const canon = canonicalCompareCode(exact);
      if (canon) {
        const m2 = byCanonCode.get(`${entityType}::${canon}`);
        if (m2 && m2.length > 0) return m2;
      }
    }
    const normN = normalizeArabic(name || '');
    if (normN) {
      const m3 = byNormName.get(`${entityType}::${normN}`);
      if (m3 && m3.length > 0) return m3;
    }
    return [];
  };

  return {
    entries,
    resolve: (entityType, code, name, monthKey, billingDate, sectorHint) => {
      const candidates = getAllForEntity(entityType, code, name);
      return pickBestPeriodEntry(candidates, monthKey, billingDate, false, sectorHint);
    },
    resolveByPeriodOnly: (entityType, code, name, monthKey, billingDate, sectorHint) => {
      const candidates = getAllForEntity(entityType, code, name);
      return pickBestPeriodEntry(candidates, monthKey, billingDate, true, sectorHint);
    },
    getAllForEntity,
    getLatest: (entityType, code, name) => {
      const candidates = getAllForEntity(entityType, code, name);
      if (candidates.length === 0) return undefined;
      return [...candidates].sort((a, b) => {
        const cmp = getEffectiveOrderStamp(b).localeCompare(getEffectiveOrderStamp(a));
        if (cmp !== 0) return cmp;
        return (b.seq ?? 0) - (a.seq ?? 0);
      })[0];
    },
  };
}

export function loadEntityPeriodIndex(db: Database.Database, batchId: number): PeriodHistoryIndex {
  try {
    const rows = db
      .prepare(
        `SELECT entity_type, entity_code, entity_name, period_key, effective_from, effective_to,
                sector_name, department_name, chain_code, chain_name, supervisor_name,
                rep_code, rep_name, COALESCE(monthly_target, 0) AS monthly_target
         FROM entity_period_sectors
         WHERE batch_id = ?
         ORDER BY id ASC`
      )
      .all(batchId) as Array<{
      entity_type: 'chain' | 'branch' | 'rep';
      entity_code: string;
      entity_name: string;
      period_key: string;
      effective_from: string;
      effective_to: string;
      sector_name: string;
      department_name: string;
      chain_code: string;
      chain_name: string;
      supervisor_name: string;
      rep_code: string;
      rep_name: string;
      monthly_target: number;
    }>;
    return createPeriodHistoryIndex(
      rows.map((r, idx) => ({
        entityType: r.entity_type,
        entityCode: r.entity_code,
        entityName: r.entity_name || '',
        periodKey: r.period_key || '',
        effectiveFrom: r.effective_from || '',
        effectiveTo: r.effective_to || '',
        sectorName: canonicalizeSectorName(r.sector_name || ''),
        departmentName: r.department_name || '',
        chainCode: r.chain_code || '',
        chainName: r.chain_name || '',
        supervisorName: r.supervisor_name || '',
        repCode: r.rep_code || '',
        repName: r.rep_name || '',
        monthlyTarget: Number(r.monthly_target || 0),
        isExplicitHistory: Boolean(r.period_key || r.effective_from),
        seq: idx,
      }))
    );
  } catch {
    return createPeriodHistoryIndex([]);
  }
}

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

const utf8TextEncoder = typeof TextEncoder !== 'undefined' ? new TextEncoder() : null;

function encodeUtf8Bytes(input: string): Uint8Array {
  if (utf8TextEncoder) {
    return utf8TextEncoder.encode(input);
  }
  const encoded = unescape(encodeURIComponent(input));
  const out = new Uint8Array(encoded.length);
  for (let i = 0; i < encoded.length; i++) {
    out[i] = encoded.charCodeAt(i);
  }
  return out;
}

export function sha256Hex(input: string): string {
  const bytes = encodeUtf8Bytes(input);
  const bitLen = bytes.length * 8;
  const paddedLen = Math.ceil((bytes.length + 9) / 64) * 64;
  const padded = new Uint8Array(paddedLen);
  padded.set(bytes);
  padded[bytes.length] = 0x80;
  const view = new DataView(padded.buffer);
  view.setUint32(paddedLen - 8, Math.floor(bitLen / 0x100000000), false);
  view.setUint32(paddedLen - 4, bitLen >>> 0, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);
  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const w15 = w[i - 15];
      const w2 = w[i - 2];
      const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
      const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + S1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  return [h0, h1, h2, h3, h4, h5, h6, h7].map((x) => x.toString(16).padStart(8, '0')).join('');
}

function cleanCompositeSegment(val: string): string {
  return val.replace(/\|/g, ' ').replace(/\s+/g, ' ').trim();
}

function normalizeDeltaNumber(val: number | null | undefined, decimals = 4): string {
  const num = Number(val ?? 0);
  if (!Number.isFinite(num) || Math.abs(num) < 1e-9) {
    return (0).toFixed(decimals);
  }
  return num.toFixed(decimals);
}

export function buildSalesCompositeKey(row: {
  sourceType: string;
  billingDate?: string | null;
  monthKey?: string | null;
  docNumber?: string | null;
  payerCode?: string | null;
  payerName?: string | null;
  soldToCode?: string | null;
  soldToName?: string | null;
  itemCode?: string | null;
  itemName?: string | null;
  repCode?: string | null;
}): string {
  const source = String(row.sourceType || '').trim().toUpperCase();
  const cleanDate = String(row.billingDate || '').trim();
  const cleanMonth = String(row.monthKey || '').trim() || extractMonthKey(cleanDate);
  const datePart = cleanDate || cleanMonth || 'UNSPECIFIED';
  const docPart = canonicalCompareCode(row.docNumber || '');
  const payerPart = canonicalCompareCode(row.payerCode || '') || normalizeArabic(row.payerName || '');
  const soldToPart = canonicalCompareCode(row.soldToCode || '') || normalizeArabic(row.soldToName || '');
  const itemPart = canonicalCompareCode(row.itemCode || '') || normalizeArabic(row.itemName || '');
  const repPart = canonicalCompareCode(row.repCode || '');

  const rawKey = [
    source,
    datePart,
    docPart,
    payerPart,
    soldToPart,
    itemPart,
    repPart,
  ]
    .map(cleanCompositeSegment)
    .join('|');

  return rawKey.length > 320 ? `K#${sha256Hex(rawKey)}` : rawKey;
}

export function buildSalesContentHash(row: {
  quantity?: number | null;
  salesValue?: number | null;
  netSalesValue?: number | null;
  taxValue?: number | null;
  isReturn?: number | boolean | null;
  payerName?: string | null;
  soldToName?: string | null;
  itemName?: string | null;
  resolvedSector?: string | null;
  resolvedDepartment?: string | null;
  resolvedChainName?: string | null;
  resolvedBranchCode?: string | null;
  resolvedBranchName?: string | null;
  resolvedRepCode?: string | null;
  resolvedRepName?: string | null;
  resolvedItemName?: string | null;
}): string {
  const payload = [
    normalizeDeltaNumber(row.quantity, 4),
    normalizeDeltaNumber(row.salesValue, 4),
    normalizeDeltaNumber(row.netSalesValue, 4),
    normalizeDeltaNumber(row.taxValue, 4),
    row.isReturn ? '1' : '0',
    normalizeArabic(row.payerName || ''),
    normalizeArabic(row.soldToName || ''),
    normalizeArabic(row.itemName || ''),
    canonicalizeSectorName(row.resolvedSector || ''),
    normalizeArabic(row.resolvedDepartment || ''),
    normalizeArabic(row.resolvedChainName || ''),
    canonicalCompareCode(row.resolvedBranchCode || ''),
    normalizeArabic(row.resolvedBranchName || ''),
    canonicalCompareCode(row.resolvedRepCode || ''),
    normalizeArabic(row.resolvedRepName || ''),
    normalizeArabic(row.resolvedItemName || ''),
  ].join('\u0001');
  return sha256Hex(payload);
}

export function assignSalesDeltaMetadata<
  T extends {
    sourceType: string;
    billingDate?: string | null;
    monthKey?: string | null;
    docNumber?: string | null;
    payerCode?: string | null;
    payerName?: string | null;
    soldToCode?: string | null;
    soldToName?: string | null;
    itemCode?: string | null;
    itemName?: string | null;
    repCode?: string | null;
    quantity?: number | null;
    salesValue?: number | null;
    netSalesValue?: number | null;
    taxValue?: number | null;
    isReturn?: number | boolean | null;
    resolvedSector?: string | null;
    resolvedDepartment?: string | null;
    resolvedChainName?: string | null;
    resolvedBranchCode?: string | null;
    resolvedBranchName?: string | null;
    resolvedRepCode?: string | null;
    resolvedRepName?: string | null;
    resolvedItemName?: string | null;
    compositeKey?: string;
    occurrenceIndex?: number;
    contentHash?: string;
  },
>(rows: T[]): Array<T & { compositeKey: string; occurrenceIndex: number; contentHash: string }> {
  const occurrenceCounter = new Map<string, number>();
  for (const row of rows) {
    const compositeKey = buildSalesCompositeKey(row);
    const nextOcc = (occurrenceCounter.get(compositeKey) ?? 0) + 1;
    occurrenceCounter.set(compositeKey, nextOcc);
    row.compositeKey = compositeKey;
    row.occurrenceIndex = nextOcc;
    row.contentHash = buildSalesContentHash(row);
  }
  return rows as Array<T & { compositeKey: string; occurrenceIndex: number; contentHash: string }>;
}

interface ParsedSalesRow {
  sourceType: 'VF05N' | 'ZSALES';
  docNumber: string;
  billingType?: string;
  billingDate: string;
  monthKey: string;
  payerCode: string;
  payerName: string;
  soldToCode: string;
  soldToName: string;
  itemCode: string;
  itemName: string;
  repCode: string;
  quantity: number;
  salesValue: number;
  netSalesValue: number;
  taxValue: number;
  resolvedSector: string | null;
  resolvedDepartment: string | null;
  resolvedChainName: string | null;
  resolvedBranchCode: string | null;
  resolvedBranchName: string | null;
  resolvedRepCode: string | null;
  resolvedRepName: string | null;
  resolvedItemName: string | null;
  isReturn: number;
  compositeKey: string;
  occurrenceIndex: number;
  contentHash: string;
}

export interface AuditChainEntry {
  chainCode: string;
  chainName: string;
  departmentName: string;
  sectorName: string;
  supervisorName: string;
  hasExplicitDept?: boolean;
}

export interface AuditEffBranch {
  branchCode: string;
  branchName: string;
  sectorName: string;
  branchTarget: number;
  chainCode: string;
  chainName: string;
  repCode: string;
  repName: string;
  supervisorName: string;
  periodKey?: string;
}

export interface AuditEffRep {
  repCode: string;
  repName: string;
  sectorName: string;
  supervisorName: string;
  monthlyTarget: number;
}

export interface AuditItemDef {
  itemCode: string;
  itemName: string;
  categoryName: string;
  brandName: string;
  unitName: string;
  chainsCategory: string;
  armyCategory: string;
  topRetailCategory: string;
}

export interface AuditCategoryTarget {
  sectorName: string;
  jobTitle: string;
  employeeCode: string;
  employeeName: string;
  categoryName: string;
  targetValue: number;
}

export interface AuditCompItem {
  compName: string;
  sector: string;
  itemCode: string;
  itemName: string;
  equivalentFactor: number;
}

export interface AuditSalesRow {
  sourceType: 'VF05N' | 'ZSALES';
  billingDate: string;
  monthKey: string;
  payerCode: string;
  payerName: string;
  soldToCode: string;
  soldToName: string;
  itemCode: string;
  itemName: string;
  repCode: string;
  salesValue: number;
  resolvedSector: string | null;
}

export interface ComprehensiveAuditInputs {
  effSectorsSet: Set<string>;
  effChainsMap: Map<string, AuditChainEntry>;
  effChainsTrimmed: Map<string, AuditChainEntry>;
  effChainsByName: Map<string, AuditChainEntry>;
  effBranchesMap: Map<string, AuditEffBranch>;
  effBranchesByCode: Map<string, AuditEffBranch>;
  effBranchesTrimmed: Map<string, AuditEffBranch>;
  effBranchesBySectorCode: Map<string, AuditEffBranch>;
  effRepsMap: Map<string, AuditEffRep>;
  effRepsTrimmed: Map<string, AuditEffRep>;
  effItemsMap: Map<string, AuditItemDef>;
  effItemsTrimmed: Map<string, AuditItemDef>;
  effCatTargets: AuditCategoryTarget[];
  activeCompItems: AuditCompItem[];
  workbookPeriodLookup: PeriodHistoryIndex;
  vf05nRows: AuditSalesRow[];
  zsalesRows: AuditSalesRow[];
  invalidCatTargetKeys?: Set<string>;
}

const normAuditCatText = (v: string) =>
  normalizeArabic(
    String(v || '')
      .replace(/\s+(?:و|&|\+|\/|\\)\s+/g, '+')
      .replace(/[+&/\\،,\-–—]+/g, '+')
  ).replace(/\s+/g, '');

const classifyAuditClassA = (raw: string): 'industrial' | 'commercial' | 'other' => {
  const norm = normalizeArabic(raw || '');
  if (!norm) return 'other';
  if (norm.includes('صناع') || norm.includes('industrial')) return 'industrial';
  if (norm.includes('تجار') || norm.includes('commercial')) return 'commercial';
  return 'other';
};

const isValidAuditSup = (s: string | null | undefined) => {
  const clean = String(s || '').trim();
  return Boolean(clean) && clean !== 'غير محدد';
};

const isAuditDeptMgrTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مدير ادار') || n.includes('department manager');
};
const isAuditSupTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مشرف') || n.includes('supervisor');
};
const isAuditRepTitle = (raw: string) => {
  const n = normalizeArabic(raw);
  return n.includes('مندوب') || n.includes('sales rep') || n.includes('rep');
};

export function computeComprehensiveAuditReport(inputs: ComprehensiveAuditInputs): ComprehensiveAuditReport {
  const {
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
    effCatTargets,
    activeCompItems,
    workbookPeriodLookup,
    vf05nRows,
    zsalesRows,
  } = inputs;
  const invalidCatTargetKeys = inputs.invalidCatTargetKeys ?? new Set<string>();

  interface LevelBucket {
    salesAffected: number;
    masterAffected: number;
    salesValue: number;
    examples: Map<string, DiagnosticIssueExample>;
    resolvedExamples: Map<string, DiagnosticIssueExample>;
  }
  const createBucket = (): LevelBucket => ({
    salesAffected: 0,
    masterAffected: 0,
    salesValue: 0,
    examples: new Map(),
    resolvedExamples: new Map(),
  });
  const addIssueExample = (
    bucket: LevelBucket,
    key: string,
    codeOrName: string,
    issueType: string,
    detail: string,
    recordDelta: number,
    salesDelta: number
  ) => {
    const existing = bucket.examples.get(key);
    if (existing) {
      existing.recordCount += recordDelta;
      existing.salesValue += salesDelta;
    } else {
      bucket.examples.set(key, {
        codeOrName,
        issueType,
        detail,
        recordCount: recordDelta,
        salesValue: salesDelta,
      });
    }
  };
  const addResolvedExample = (
    bucket: LevelBucket,
    key: string,
    codeOrName: string,
    issueType: string,
    detail: string,
    recordDelta: number,
    salesDelta: number
  ) => {
    const existing = bucket.resolvedExamples.get(key);
    if (existing) {
      existing.recordCount += recordDelta;
      existing.salesValue += salesDelta;
    } else {
      bucket.resolvedExamples.set(key, {
        codeOrName,
        issueType,
        detail,
        recordCount: recordDelta,
        salesValue: salesDelta,
      });
    }
  };

  const sectorBucket = createBucket();
  const deptBucket = createBucket();
  const supBucket = createBucket();
  const repBucket = createBucket();
  const branchBucket = createBucket();
  const itemBucket = createBucket();

  const lookupChain = (payerCode: string, payerName: string): AuditChainEntry | undefined => {
    const code = normalizeCode(payerCode);
    const canon = code ? canonicalCompareCode(code) : '';
    return (
      (code ? effChainsMap.get(code) ?? (canon ? effChainsTrimmed.get(canon) : undefined) : undefined) ??
      (payerName ? effChainsByName.get(normalizeArabic(payerName)) : undefined) ??
      (code ? effChainsByName.get(normalizeArabic(code)) : undefined)
    );
  };
  const lookupBranch = (soldToCode: string, sectorHint?: string, periodHint?: string): AuditEffBranch | undefined => {
    const code = normalizeCode(soldToCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    const sec = sectorHint ? canonicalizeSectorName(sectorHint) : '';
    const cleanHint = periodHint && /^\d{4}-\d{2}$/.test(periodHint) ? periodHint : '';
    // Prefer exact (branch_code + sector_name + latest period_key <= periodHint) from effBranchesMap
    if (canon) {
      let bestMatch: AuditEffBranch | undefined;
      let bestPeriod = '';
      for (const candidate of effBranchesMap.values()) {
        if (canonicalCompareCode(candidate.branchCode) !== canon) continue;
        const candSec = canonicalizeSectorName(candidate.sectorName);
        if (sec && candSec !== sec) continue;
        const pKey = String(candidate.periodKey || '').trim();
        if (cleanHint && /^\d{4}-\d{2}$/.test(pKey) && pKey > cleanHint) continue;
        if (!bestMatch || pKey >= bestPeriod) {
          bestMatch = candidate;
          bestPeriod = pKey;
        }
      }
      if (bestMatch) return bestMatch;
    }
    if (sec && canon) {
      const secMatch = effBranchesBySectorCode.get(`${sec}::${canon}`);
      if (secMatch) return secMatch;
    }
    if (canon && cleanHint) {
      let bestAnySec: AuditEffBranch | undefined;
      let bestAnyPeriod = '';
      for (const candidate of effBranchesMap.values()) {
        if (canonicalCompareCode(candidate.branchCode) !== canon) continue;
        const pKey = String(candidate.periodKey || '').trim();
        if (/^\d{4}-\d{2}$/.test(pKey) && pKey > cleanHint) continue;
        if (!bestAnySec || pKey >= bestAnyPeriod) {
          bestAnySec = candidate;
          bestAnyPeriod = pKey;
        }
      }
      if (bestAnySec) return bestAnySec;
    }
    return effBranchesByCode.get(code) ?? (canon ? effBranchesTrimmed.get(canon) : undefined);
  };
  const lookupRep = (repCode: string): AuditEffRep | undefined => {
    const code = normalizeCode(repCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    return effRepsMap.get(code) ?? (canon ? effRepsTrimmed.get(canon) : undefined);
  };
  const lookupItem = (itemCode: string): AuditItemDef | undefined => {
    const code = normalizeCode(itemCode);
    if (!code) return undefined;
    const canon = canonicalCompareCode(code);
    return effItemsMap.get(code) ?? (canon ? effItemsTrimmed.get(canon) : undefined);
  };

  const allSalesRows = [...vf05nRows, ...zsalesRows];
  const seenSectorsWithSales = new Set<string>();
  const hasExplicitCatTargets = effCatTargets.length > 0;
  const catTargetSectorsAvailable = new Set<string>();
  const catTargetNormCatsBySector = new Map<string, Set<string>>();
  const supAssignedSectorsInCatTargets = new Map<string, Set<string>>();
  const normPersonKey = (raw: string) => normalizeArabic(raw).replace(/\s+/g, '');

  const extractSectorsFromField = (rawSector: string): string[] => {
    const trimmed = String(rawSector || '').trim();
    if (!trimmed) return [];
    if (/[+/\\،,&]/.test(trimmed)) {
      const parts = trimmed
        .split(/[+/\\،,&]+/)
        .map((p) => canonicalizeSectorName(p))
        .filter(Boolean);
      if (parts.length > 0) return Array.from(new Set(parts));
    }
    const single = canonicalizeSectorName(trimmed);
    return single ? [single] : [];
  };

  const supSectorFallbackLookup = new Map<string, string>();
  for (const c of effChainsMap.values()) {
    const sn = normPersonKey(c.supervisorName);
    const sec = canonicalizeSectorName(c.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }
  for (const r of effRepsMap.values()) {
    const sn = normPersonKey(r.supervisorName);
    const sec = canonicalizeSectorName(r.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }
  for (const b of effBranchesMap.values()) {
    const sn = normPersonKey(b.supervisorName);
    const sec = canonicalizeSectorName(b.sectorName);
    if (sn && sec && !supSectorFallbackLookup.has(sn)) supSectorFallbackLookup.set(sn, sec);
  }

  for (const ct of effCatTargets) {
    const secs = extractSectorsFromField(ct.sectorName);
    const resolvedSecs =
      secs.length > 0
        ? secs
        : !isAuditDeptMgrTitle(ct.jobTitle) && !isAuditRepTitle(ct.jobTitle)
          ? (() => {
              const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
              return fb ? [fb] : [];
            })()
          : [];
    for (const sec of resolvedSecs) {
      catTargetSectorsAvailable.add(sec);
      const normCat = normAuditCatText(ct.categoryName);
      if (normCat) {
        const set = catTargetNormCatsBySector.get(sec) ?? new Set<string>();
        set.add(normCat);
        catTargetNormCatsBySector.set(sec, set);
      }
      if (isAuditSupTitle(ct.jobTitle) || (!isAuditDeptMgrTitle(ct.jobTitle) && !isAuditRepTitle(ct.jobTitle))) {
        const supN = normPersonKey(ct.employeeName);
        if (supN) {
          const sSet = supAssignedSectorsInCatTargets.get(supN) ?? new Set<string>();
          sSet.add(sec);
          supAssignedSectorsInCatTargets.set(supN, sSet);
        }
      }
    }
  }

  const itemNormCatsBySector = new Map<string, Set<string>>();
  const allDefinedChainsNormCats = new Set<string>();
  const allDefinedItemNormCats = new Set<string>();
  for (const it of effItemsMap.values()) {
    const cChain = normAuditCatText(it.chainsCategory);
    if (cChain) {
      allDefinedChainsNormCats.add(cChain);
      allDefinedItemNormCats.add(cChain);
      for (const sec of ['التوريد المباشر', 'التوريد المركزي']) {
        const sSet = itemNormCatsBySector.get(sec) ?? new Set<string>();
        sSet.add(cChain);
        itemNormCatsBySector.set(sec, sSet);
      }
    }
    const cArmy = normAuditCatText(it.armyCategory || it.chainsCategory);
    if (cArmy) {
      allDefinedItemNormCats.add(cArmy);
      const sSet = itemNormCatsBySector.get('الجيش') ?? new Set<string>();
      sSet.add(cArmy);
      itemNormCatsBySector.set('الجيش', sSet);
    }
    const cTop = normAuditCatText(it.topRetailCategory || it.chainsCategory);
    if (cTop) {
      allDefinedItemNormCats.add(cTop);
      const sSet = itemNormCatsBySector.get('التوب ريتيل') ?? new Set<string>();
      sSet.add(cTop);
      itemNormCatsBySector.set('التوب ريتيل', sSet);
    }
  }

  const isMultiSectorScope = (rawSector: string): boolean => {
    const trimmed = String(rawSector || '').trim();
    if (!trimmed) return true;
    const n = normalizeArabic(trimmed);
    if (
      n === 'الكل' ||
      n === 'all' ||
      n.includes('كل القطاعات') ||
      n.includes('جميع القطاعات') ||
      n.includes('متعدد القطاعات') ||
      n === 'متعدد'
    ) {
      return true;
    }
    if (/[+/\\،,&]/.test(trimmed)) {
      const parts = trimmed
        .split(/[+/\\،,&]+/)
        .map((p) => canonicalizeSectorName(p))
        .filter(Boolean);
      if (parts.length >= 2 && parts.every((p) => effSectorsSet.has(p))) {
        return true;
      }
    }
    return false;
  };

  const matchesCategorySet = (nCat: string, catSet: Set<string> | undefined): boolean => {
    if (!nCat || !catSet || catSet.size === 0) return false;
    if (catSet.has(nCat)) return true;
    if (nCat.includes('+')) {
      const parts = nCat.split('+').filter(Boolean);
      if (parts.length > 0 && parts.every((p) => catSet.has(p))) return true;
    }
    return false;
  };

  const soldFlaggedItemKeys = new Set<string>();

  for (const r of allSalesRows) {
    const isVf = r.sourceType === 'VF05N';
    const periodChain = workbookPeriodLookup.resolve('chain', r.payerCode, r.payerName, r.monthKey, r.billingDate);
    const flatChain = lookupChain(r.payerCode, r.payerName);
    const chainDef: AuditChainEntry | undefined = periodChain
      ? {
          chainCode: periodChain.chainCode || periodChain.entityCode,
          chainName: periodChain.chainName || periodChain.entityName,
          departmentName: periodChain.departmentName,
          sectorName: periodChain.sectorName,
          supervisorName: periodChain.supervisorName,
          hasExplicitDept: periodChain.hasExplicitDept ?? Boolean(periodChain.departmentName.trim()),
        }
      : flatChain;

    const rowSecHint = r.resolvedSector || chainDef?.sectorName || '';
    const periodBranch = isVf
      ? workbookPeriodLookup.resolve('branch', r.soldToCode, r.soldToName, r.monthKey, r.billingDate, rowSecHint)
      : undefined;
    const flatBranch = isVf ? lookupBranch(r.soldToCode, rowSecHint, r.monthKey) : undefined;
    const branchDef: AuditEffBranch | undefined = periodBranch
      ? {
          branchCode: periodBranch.entityCode,
          branchName: periodBranch.entityName,
          sectorName: periodBranch.sectorName,
          branchTarget: periodBranch.monthlyTarget,
          chainCode: periodBranch.chainCode,
          chainName: periodBranch.chainName,
          repCode: periodBranch.repCode,
          repName: periodBranch.repName,
          supervisorName: periodBranch.supervisorName,
          periodKey: periodBranch.periodKey,
        }
      : flatBranch;

    const effectiveRepCode = normalizeCode(r.repCode || branchDef?.repCode || '');
    const periodRep = workbookPeriodLookup.resolve('rep', effectiveRepCode, '', r.monthKey, r.billingDate);
    const flatRep = lookupRep(effectiveRepCode);
    const repDef: AuditEffRep | undefined = periodRep
      ? {
          repCode: periodRep.repCode || periodRep.entityCode,
          repName: periodRep.repName || periodRep.entityName,
          sectorName: periodRep.sectorName,
          supervisorName: periodRep.supervisorName,
          monthlyTarget: periodRep.monthlyTarget,
        }
      : flatRep;

    // Prioritize Branches Definition tab (`branches` / `periodBranch`) as Single Source of Truth
    const resolvedSec = canonicalizeSectorName(branchDef?.sectorName || r.resolvedSector || chainDef?.sectorName || '');
    if (resolvedSec) seenSectorsWithSales.add(resolvedSec);

    if (!resolvedSec) {
      sectorBucket.salesAffected++;
      sectorBucket.salesValue += r.salesValue;
      const idKey = normalizeCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون كود)';
      addIssueExample(
        sectorBucket,
        `UNLINKED::${idKey}`,
        r.payerCode ? `${r.payerCode} - ${r.payerName || 'بدون اسم'}` : r.payerName || '(بدون كود عميل)',
        'سجل مبيعات غير مرتبط بقطاع',
        `المصدر ${r.sourceType}: كود العميل/السلسلة غير معرف في تعريف الادارات والقطاعات`,
        1,
        r.salesValue
      );
    } else if (!effSectorsSet.has(resolvedSec)) {
      sectorBucket.salesAffected++;
      sectorBucket.salesValue += r.salesValue;
      addIssueExample(
        sectorBucket,
        `UNKNOWN_SEC::${resolvedSec}`,
        resolvedSec,
        'قطاع غير معرف في جدول القطاعات',
        `ورد في ${r.sourceType} وغير مدرج في ورقة القطاعات`,
        1,
        r.salesValue
      );
    }

    if (!chainDef) {
      deptBucket.salesAffected++;
      deptBucket.salesValue += r.salesValue;
      const idKey = normalizeCode(r.payerCode) || normalizeArabic(r.payerName) || '(بدون كود)';
      addIssueExample(
        deptBucket,
        `NO_CHAIN::${idKey}`,
        r.payerCode ? `${r.payerCode} - ${r.payerName || 'بدون اسم'}` : r.payerName || '(بدون كود عميل)',
        'عميل/سلسلة غير مرتبط بإدارة',
        `المصدر ${r.sourceType}: لا يوجد تعريف في جدول الإدارات والسلاسل`,
        1,
        r.salesValue
      );
    } else if (chainDef.hasExplicitDept === false || !String(chainDef.departmentName || '').trim()) {
      deptBucket.salesAffected++;
      deptBucket.salesValue += r.salesValue;
      addIssueExample(
        deptBucket,
        `EMPTY_DEPT::${chainDef.chainCode}`,
        `${chainDef.chainCode} - ${chainDef.chainName}`,
        'سلسلة بدون اسم إدارة محدد',
        `القطاع: ${chainDef.sectorName || 'غير محدد'} — عمود الإدارة فارغ`,
        1,
        r.salesValue
      );
    }

    // Prioritize Branches Definition tab supervisor over chain/rep fallback
    const resolvedSup =
      (isValidAuditSup(branchDef?.supervisorName) ? branchDef!.supervisorName.trim() : '') ||
      (isValidAuditSup(chainDef?.supervisorName) ? chainDef!.supervisorName.trim() : '') ||
      (isValidAuditSup(repDef?.supervisorName) ? repDef!.supervisorName.trim() : '');
    if (!resolvedSup) {
      supBucket.salesAffected++;
      supBucket.salesValue += r.salesValue;
      const entLabel = chainDef
        ? `${chainDef.chainName} (${chainDef.chainCode})`
        : r.payerCode || r.payerName || '(بدون جهة)';
      addIssueExample(
        supBucket,
        `NO_SUP::${normalizeCode(chainDef?.chainCode || r.payerCode || entLabel)}`,
        entLabel,
        'سجل مبيعات بدون مشرف قطاع',
        `المصدر ${r.sourceType} (${resolvedSec || 'قطاع غير محدد'}) — لم يُحدد مشرف على السلسلة أو الفرع أو المندوب`,
        1,
        r.salesValue
      );
    }

    if (!effectiveRepCode) {
      repBucket.salesAffected++;
      repBucket.salesValue += r.salesValue;
      addIssueExample(
        repBucket,
        `MISSING_REP_CODE::${r.sourceType}`,
        `(${r.sourceType}) بدون كود مندوب`,
        'كود مندوب مفقود في سجل المبيعات',
        'العمود الخاص بكود المندوب فارغ ولا يوجد إسناد على الفرع',
        1,
        r.salesValue
      );
    } else if (!repDef) {
      repBucket.salesAffected++;
      repBucket.salesValue += r.salesValue;
      addIssueExample(
        repBucket,
        `UNKNOWN_REP::${effectiveRepCode}`,
        effectiveRepCode,
        'مندوب غير معرف في تعريف مندوبى البيع',
        `المصدر ${r.sourceType} (${resolvedSec || 'غير محدد'}) — الكود غير مسجل بجدول المناديب`,
        1,
        r.salesValue
      );
    }

    if (isVf) {
      if (!normalizeCode(r.soldToCode)) {
        branchBucket.salesAffected++;
        branchBucket.salesValue += r.salesValue;
        addIssueExample(
          branchBucket,
          'VF_EMPTY_BRANCH',
          '(بدون كود فرع)',
          'سجل VF05N بدون Sold-to Party',
          'عمود كود الفرع فارغ في ورقة VF05N (2)',
          1,
          r.salesValue
        );
      } else if (!branchDef) {
        branchBucket.salesAffected++;
        branchBucket.salesValue += r.salesValue;
        const bKey = normalizeCode(r.soldToCode);
        addIssueExample(
          branchBucket,
          `UNKNOWN_BRANCH::${bKey}`,
          `${bKey}${r.soldToName ? ` - ${r.soldToName}` : ''}`,
          'فرع غير معرف في تعريف الفروع و الاهداف',
          `غير مرتبط بجدول الفروع (${resolvedSec || 'غير محدد'})`,
          1,
          r.salesValue
        );
      }
    }

    if (!isVf) {
      const iCode = normalizeCode(r.itemCode);
      const itemDef = lookupItem(iCode);
      if (!iCode) {
        itemBucket.salesAffected++;
        itemBucket.salesValue += r.salesValue;
        addIssueExample(
          itemBucket,
          'ZS_EMPTY_ITEM',
          '(بدون كود صنف)',
          'سجل مبيعات بدون كود صنف',
          'عمود Material فارغ في Zsales_Price (2)',
          1,
          r.salesValue
        );
      } else if (!itemDef) {
        itemBucket.salesAffected++;
        itemBucket.salesValue += r.salesValue;
        soldFlaggedItemKeys.add(iCode);
        addIssueExample(
          itemBucket,
          `UNKNOWN_ITEM::${iCode}`,
          `${iCode}${r.itemName ? ` - ${r.itemName}` : ''}`,
          'صنف غير معرف في تعريف الاصناف',
          'الصنف ورد في Zsales_Price (2) وغير موجود بجدول الأصناف',
          1,
          r.salesValue
        );
      } else {
        const classA = classifyAuditClassA(itemDef.categoryName);
        const needsSectorCat =
          resolvedSec === 'التوب ريتيل'
            ? !String(itemDef.topRetailCategory || '').trim()
            : resolvedSec === 'الجيش'
              ? !String(itemDef.armyCategory || '').trim()
              : resolvedSec === 'التوريد المباشر' || resolvedSec === 'التوريد المركزي'
                ? !String(itemDef.chainsCategory || '').trim()
                : false;
        if (classA === 'other' || needsSectorCat) {
          itemBucket.salesAffected++;
          itemBucket.salesValue += r.salesValue;
          soldFlaggedItemKeys.add(normalizeCode(itemDef.itemCode));
          if (classA === 'other') {
            addIssueExample(
              itemBucket,
              `NO_CLASS_A::${itemDef.itemCode}`,
              `${itemDef.itemCode} - ${itemDef.itemName}`,
              'نقص التصنيف A (صناعي / تجاري)',
              `القيمة الحالية: "${itemDef.categoryName || 'فارغ'}"`,
              1,
              r.salesValue
            );
          } else {
            const secColLabel =
              resolvedSec === 'التوب ريتيل'
                ? 'التوب ريتيل'
                : resolvedSec === 'الجيش'
                  ? 'تصنيف الجيش'
                  : 'تصنيف السلاسل';
            addIssueExample(
              itemBucket,
              `NO_SEC_CAT::${itemDef.itemCode}::${resolvedSec}`,
              `${itemDef.itemCode} - ${itemDef.itemName}`,
              `نقص ${secColLabel}`,
              `الصنف مباع في قطاع ${resolvedSec} بدون تحديد الفئة الخاصة بالقطاع`,
              1,
              r.salesValue
            );
          }
        }
      }
    }
  }

  for (const c of effChainsMap.values()) {
    const sec = canonicalizeSectorName(c.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_CHAIN_SEC::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'سلسلة بقطاع غير معرف',
        `تعريف الادارات والقطاعات: "${c.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }
  for (const b of effBranchesMap.values()) {
    const sec = canonicalizeSectorName(b.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_BRANCH_SEC::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بقطاع غير معرف',
        `تعريف الفروع: "${b.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }
  for (const r of effRepsMap.values()) {
    const sec = canonicalizeSectorName(r.sectorName);
    if (!sec || !effSectorsSet.has(sec)) {
      sectorBucket.masterAffected++;
      addIssueExample(
        sectorBucket,
        `M_REP_SEC::${r.repCode}`,
        `${r.repCode} - ${r.repName}`,
        'مندوب بدون قطاع معرف',
        `تعريف مندوبى البيع: "${r.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }

  for (const c of effChainsMap.values()) {
    if (c.hasExplicitDept === false || !String(c.departmentName || '').trim()) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `M_CHAIN_DEPT::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'تعريف سلسلة بدون إدارة',
        `ورقة تعريف الادارات والقطاعات — القطاع: ${c.sectorName || 'غير محدد'}`,
        1,
        0
      );
    }
  }
  for (const ct of effCatTargets) {
    if (!isAuditDeptMgrTitle(ct.jobTitle)) continue;
    const multiSector = isMultiSectorScope(ct.sectorName);
    const sec = multiSector ? '' : canonicalizeSectorName(ct.sectorName);
    const empDisplay = ct.employeeName || ct.employeeCode || '(بدون اسم)';
    const hasValidEmp =
      Boolean(ct.employeeCode.trim()) ||
      (Boolean(ct.employeeName.trim()) && normalizeArabic(ct.employeeName) !== normalizeArabic(ct.jobTitle));

    if (!hasValidEmp) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_NO_EMP::${ct.categoryName}::${ct.sectorName}`,
        `${ct.jobTitle} (${ct.categoryName || 'بدون فئة'})`,
        'سجل مدير إدارة بدون اسم أو كود موظف',
        `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec || ct.sectorName || 'غير محدد'}`,
        1,
        0
      );
    }

    if (!multiSector && (!sec || !effSectorsSet.has(sec))) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_SEC::${empDisplay}`,
        empDisplay,
        'مدير إدارة بقطاع غير معرف',
        `أهداف الفئات: "${ct.sectorName || 'فارغ'}"`,
        1,
        0
      );
    } else if (hasExplicitCatTargets) {
      const nCat = normAuditCatText(ct.categoryName);
      if (!nCat) {
        deptBucket.masterAffected++;
        addIssueExample(
          deptBucket,
          `CT_DM_EMPTY_CAT::${empDisplay}`,
          empDisplay,
          'مدير إدارة بدون فئة محددة',
          `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec}`,
          1,
          0
        );
      } else if (effItemsMap.size > 0) {
        const secCats = sec ? itemNormCatsBySector.get(sec) : undefined;
        const matchesItem = multiSector
          ? matchesCategorySet(nCat, allDefinedItemNormCats)
          : matchesCategorySet(nCat, secCats) || matchesCategorySet(nCat, allDefinedChainsNormCats);
        if (!matchesItem) {
          deptBucket.masterAffected++;
          addIssueExample(
            deptBucket,
            `CT_DM_CAT::${empDisplay}::${nCat}`,
            `${empDisplay} (${ct.categoryName})`,
            'فئة غير مطابقة لمدير الإدارة',
            multiSector
              ? `الفئة "${ct.categoryName}" غير موجودة في جدول الأصناف (نطاق متعدد القطاعات)`
              : `الفئة "${ct.categoryName}" غير موجودة في أصناف قطاع ${sec}`,
            1,
            0
          );
        }
      }
    }

    const ctKey = `${ct.sectorName}\u0000${ct.jobTitle}\u0000${ct.employeeName}\u0000${ct.categoryName}`;
    if (invalidCatTargetKeys.has(ctKey) || !Number.isFinite(ct.targetValue) || ct.targetValue < 0) {
      deptBucket.masterAffected++;
      addIssueExample(
        deptBucket,
        `CT_DM_BAD_TARGET::${empDisplay}::${ct.categoryName}`,
        `${empDisplay} (${ct.categoryName})`,
        'قيمة هدف غير صالحة لمدير الإدارة',
        `النطاق: ${multiSector ? 'نطاق متعدد القطاعات' : sec || ct.sectorName} — يجب أن يكون الهدف رقماً >= 0`,
        1,
        0
      );
    }
  }

  // Build approved branch sector registry (Single Source of Truth from `تعريف الفروع و الاهداف` / `branches`)
  const approvedBranchSectorsBySup = new Map<string, Set<string>>();
  for (const b of effBranchesMap.values()) {
    if (!isValidAuditSup(b.supervisorName)) continue;
    const bSec = canonicalizeSectorName(b.sectorName);
    const supN = normPersonKey(b.supervisorName);
    if (!bSec || !supN || !effSectorsSet.has(bSec)) continue;
    const set = approvedBranchSectorsBySup.get(supN) ?? new Set<string>();
    set.add(bSec);
    approvedBranchSectorsBySup.set(supN, set);
  }

  for (const c of effChainsMap.values()) {
    if (!isValidAuditSup(c.supervisorName)) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `M_CHAIN_SUP::${c.chainCode}`,
        `${c.chainCode} - ${c.chainName}`,
        'سلسلة بدون مشرف قطاع',
        `تعريف الادارات والقطاعات (${c.sectorName || 'غير محدد'})`,
        1,
        0
      );
    } else {
      const supN = normPersonKey(c.supervisorName);
      const ctSecs = supAssignedSectorsInCatTargets.get(supN);
      const cSec = canonicalizeSectorName(c.sectorName);
      if (ctSecs && cSec && !ctSecs.has(cSec)) {
        const branchBacked = approvedBranchSectorsBySup.get(supN)?.has(cSec) ?? false;
        if (branchBacked) {
          addResolvedExample(
            supBucket,
            `SUP_ALIGNED_CHAIN::${supN}::${cSec}`,
            `${c.supervisorName} (${c.chainName})`,
            'مطابق بعد تطبيق تعريف الفروع',
            `تم اعتماد قطاع السلسلة (${cSec}) وفق تعريف الفروع المعتمد بدلاً من (${Array.from(ctSecs).join('، ')}) في أهداف الفئات`,
            1,
            0
          );
        } else {
          supBucket.masterAffected++;
          addIssueExample(
            supBucket,
            `SUP_CROSS_CHAIN::${supN}::${cSec}`,
            `${c.supervisorName} (${c.chainName})`,
            'تعارض قطاع المشرف مع أهداف الفئات',
            `مسجل على سلسلة في ${cSec} بينما قطاعه في أهداف الفئات: ${Array.from(ctSecs).join('، ')}`,
            1,
            0
          );
        }
      }
    }
  }
  for (const b of effBranchesMap.values()) {
    if (!isValidAuditSup(b.supervisorName)) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `M_BR_SUP::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بدون مشرف قطاع',
        `تعريف الفروع (${b.sectorName || 'غير محدد'})`,
        1,
        0
      );
    } else {
      const supN = normPersonKey(b.supervisorName);
      const ctSecs = supAssignedSectorsInCatTargets.get(supN);
      const bSec = canonicalizeSectorName(b.sectorName);
      if (ctSecs && bSec && !ctSecs.has(bSec)) {
        if (effSectorsSet.has(bSec)) {
          addResolvedExample(
            supBucket,
            `SUP_ALIGNED_BR::${supN}::${bSec}`,
            `${b.supervisorName} (فرع ${b.branchCode})`,
            'مطابق بعد تطبيق تعريف الفروع',
            `تم اعتماد ربط الفرع (${bSec} / ${b.supervisorName}) وفق تعريف الفروع المعتمد بدلاً من (${Array.from(ctSecs).join('، ')}) في أهداف الفئات`,
            1,
            0
          );
        } else {
          supBucket.masterAffected++;
          addIssueExample(
            supBucket,
            `SUP_CROSS_BR::${supN}::${bSec}`,
            `${b.supervisorName} (فرع ${b.branchCode})`,
            'تعارض قطاع المشرف على الفرع مع أهداف الفئات',
            `مسجل على فرع في ${bSec} بينما قطاعه في أهداف الفئات: ${Array.from(ctSecs).join('، ')}`,
            1,
            0
          );
        }
      }
    }
  }
  for (const ct of effCatTargets) {
    if (isAuditDeptMgrTitle(ct.jobTitle) || isAuditRepTitle(ct.jobTitle)) continue;
    const secs = extractSectorsFromField(ct.sectorName);
    const resolvedSecs =
      secs.length > 0
        ? secs
        : (() => {
            const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
            return fb ? [fb] : [];
          })();
    const sec = resolvedSecs[0] || '';
    if (!ct.jobTitle || ct.jobTitle === 'غير محدد') {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `CT_NO_JOB::${ct.employeeName}`,
        ct.employeeName || ct.employeeCode || '(بدون اسم)',
        'مسمى وظيفي غير محدد في أهداف الفئات',
        `القطاع: ${sec || 'غير محدد'} — الفئة: ${ct.categoryName}`,
        1,
        0
      );
    } else if (resolvedSecs.length === 0 || !resolvedSecs.every((s) => effSectorsSet.has(s))) {
      supBucket.masterAffected++;
      addIssueExample(
        supBucket,
        `CT_NO_SEC::${ct.employeeName}::${ct.jobTitle}`,
        `${ct.employeeName} (${ct.jobTitle})`,
        'مشرف / مدير قطاع بدون قطاع معرف',
        `أهداف الفئات: "${ct.sectorName || 'فارغ'}"`,
        1,
        0
      );
    }
  }

  // Note: A sales rep in `تعريف مندوبى البيع` does not have to be tied to a single fixed supervisor
  for (const b of effBranchesMap.values()) {
    const bRep = normalizeCode(b.repCode);
    if (bRep && !lookupRep(bRep)) {
      repBucket.masterAffected++;
      addIssueExample(
        repBucket,
        `M_BR_UNK_REP::${bRep}`,
        `${bRep} (فرع ${b.branchCode})`,
        'كود مندوب بالفرع غير معرف بجدول المناديب',
        `الفرع "${b.branchName}" يشير لمندوب غير مسجل في تعريف مندوبى البيع`,
        1,
        0
      );
    }
  }

  for (const b of effBranchesMap.values()) {
    const chCode = normalizeCode(b.chainCode);
    const sameCodeChain = !chCode ? lookupChain(b.branchCode, b.chainName || b.branchName) : undefined;
    const resolvedChain = chCode ? lookupChain(chCode, b.chainName) : sameCodeChain;
    if (!chCode && !sameCodeChain) {
      branchBucket.masterAffected++;
      addIssueExample(
        branchBucket,
        `M_BR_NO_CHAIN::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'فرع بدون كود سلسلة/إدارة',
        `القطاع: ${b.sectorName || 'غير محدد'}`,
        1,
        0
      );
    } else if (chCode && !resolvedChain) {
      branchBucket.masterAffected++;
      addIssueExample(
        branchBucket,
        `M_BR_UNK_CHAIN::${b.branchCode}`,
        `${b.branchCode} - ${b.branchName}`,
        'كود السلسلة المرتبط بالفرع غير معرف',
        `كود السلسلة "${chCode}" غير موجود في تعريف الادارات والقطاعات`,
        1,
        0
      );
    }
  }

  for (const it of effItemsMap.values()) {
    const code = normalizeCode(it.itemCode);
    if (soldFlaggedItemKeys.has(code)) continue;
    if (classifyAuditClassA(it.categoryName) === 'other') {
      itemBucket.masterAffected++;
      addIssueExample(
        itemBucket,
        `M_NO_CLASS_A::${code}`,
        `${code} - ${it.itemName}`,
        'صنف بجدول الأصناف بدون التصنيف A',
        `التصنيف الحالي: "${it.categoryName || 'فارغ'}" (يجب أن يكون صناعى أو تجارى)`,
        1,
        0
      );
    }
  }
  if (effItemsMap.size > 0) {
    for (const ct of effCatTargets) {
      if (isAuditRepTitle(ct.jobTitle)) continue;
      const nCat = normAuditCatText(ct.categoryName);
      if (!nCat) continue;
      const isDmMulti = isAuditDeptMgrTitle(ct.jobTitle) && isMultiSectorScope(ct.sectorName);
      if (isDmMulti) {
        if (!matchesCategorySet(nCat, allDefinedItemNormCats)) {
          itemBucket.masterAffected++;
          addIssueExample(
            itemBucket,
            `CT_CAT_NOMATCH::MULTI::${nCat}`,
            `${ct.categoryName} (نطاق متعدد القطاعات)`,
            'فئة في أهداف الفئات غير مطابقة لفئات الأصناف',
            `مسندة إلى "${ct.employeeName}" (${ct.jobTitle}) ولا تطابق أي صنف معرف في جدول الأصناف`,
            1,
            0
          );
        }
        continue;
      }
      const secs = extractSectorsFromField(ct.sectorName);
      const resolvedSecs =
        secs.length > 0
          ? secs
          : (() => {
              const fb = supSectorFallbackLookup.get(normPersonKey(ct.employeeName));
              return fb ? [fb] : [];
            })();
      if (resolvedSecs.length === 0) continue;
      const matched = resolvedSecs.some((sec) => {
        const secCats = itemNormCatsBySector.get(sec);
        const isDirectOrCentral = sec === 'التوريد المباشر' || sec === 'التوريد المركزي';
        return (
          matchesCategorySet(nCat, secCats) ||
          (isDirectOrCentral && matchesCategorySet(nCat, allDefinedChainsNormCats))
        );
      });
      if (!matched) {
        const secLabel = resolvedSecs.join(' + ');
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `CT_CAT_NOMATCH::${secLabel}::${nCat}`,
          `${ct.categoryName} (${secLabel})`,
          'فئة في أهداف الفئات غير مطابقة لفئات الأصناف',
          `مسندة إلى "${ct.employeeName}" (${ct.jobTitle}) ولا تطابق أي صنف في ${secLabel}`,
          1,
          0
        );
      }
    }
  }
  for (const ci of activeCompItems) {
    const matchedItem = lookupItem(ci.itemCode);
    const secScope = ci.sector || 'ALL';
    const secSuffix = ci.sector ? ` — القطاع: ${ci.sector}` : '';
    if (!matchedItem) {
      itemBucket.masterAffected++;
      addIssueExample(
        itemBucket,
        `COMP_UNK_ITEM::${secScope}::${ci.itemCode}`,
        `${ci.itemCode} - ${ci.itemName}`,
        'صنف بالمسابقة غير معرف في تعريف الاصناف',
        `المسابقة: ${ci.compName}${secSuffix}`,
        1,
        0
      );
    } else {
      if (!Number.isFinite(ci.equivalentFactor) || ci.equivalentFactor <= 0) {
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `COMP_BAD_FACTOR::${secScope}::${ci.itemCode}`,
          `${ci.itemCode} - ${matchedItem.itemName}`,
          'معامل الشدة المعيارية مفقود أو غير صالح',
          `المسابقة: ${ci.compName}${secSuffix} — القيمة الحالية: ${ci.equivalentFactor}`,
          1,
          0
        );
      }
      if (classifyAuditClassA(matchedItem.categoryName) === 'other') {
        itemBucket.masterAffected++;
        addIssueExample(
          itemBucket,
          `COMP_NO_CLASS_A::${secScope}::${ci.itemCode}`,
          `${ci.itemCode} - ${matchedItem.itemName}`,
          'صنف بالمسابقة بدون تصنيف A (صناعي / تجاري)',
          `المسابقة: ${ci.compName}${secSuffix}`,
          1,
          0
        );
      }
    }
  }

  const finalizeLevel = (
    key: DiagnosticLevelKey,
    title: string,
    subtitle: string,
    checkedRecords: number,
    bucket: LevelBucket,
    cleanSummary: string
  ): ValidationDiagnosticLevel => {
    const examplesArr = Array.from(bucket.examples.values())
      .map((ex) => ({
        ...ex,
        salesValue: Number(ex.salesValue.toFixed(2)),
      }))
      .sort((a, b) => {
        const valDiff = Math.abs(b.salesValue) - Math.abs(a.salesValue);
        if (Math.abs(valDiff) > 0.01) return valDiff;
        return b.recordCount - a.recordCount;
      });
    const resolvedArr = Array.from(bucket.resolvedExamples.values())
      .map((ex) => ({
        ...ex,
        salesValue: Number(ex.salesValue.toFixed(2)),
      }))
      .sort((a, b) => b.recordCount - a.recordCount);
    const resolvedCount = resolvedArr.reduce((acc, ex) => acc + ex.recordCount, 0);
    const affectedRecords = bucket.salesAffected + bucket.masterAffected;
    const affectedSalesValue = Number(bucket.salesValue.toFixed(2));
    const distinctIssueCount = examplesArr.length;
    const hasIssues = affectedRecords > 0 || distinctIssueCount > 0;
    const baseSummary = !hasIssues
      ? cleanSummary
      : bucket.salesAffected > 0 && bucket.masterAffected > 0
        ? `تم رصد ${bucket.salesAffected} سجل مبيعات متأثر و${bucket.masterAffected} تعريف مرجعي ناقص (${distinctIssueCount} حالة).`
        : bucket.salesAffected > 0
          ? `تم رصد ${bucket.salesAffected} سجل مبيعات متأثر موزعة على ${distinctIssueCount} قيمة/كود غير مطابق.`
          : `تم رصد ${bucket.masterAffected} سجل مرجعي ناقص أو غير مطابق (${distinctIssueCount} حالة).`;
    const summaryMessage =
      resolvedCount > 0
        ? `${baseSummary} (تمت مواءمة ${resolvedCount} سجل تلقائياً وفق تعريف الفروع المعتمد).`
        : baseSummary;

    return {
      key,
      title,
      subtitle,
      status: hasIssues ? 'warning' : 'clean',
      hasIssues,
      checkedRecords,
      affectedRecords,
      affectedSalesValue,
      distinctIssueCount,
      summaryMessage,
      examples: examplesArr,
      ...(resolvedCount > 0 ? { resolvedCount, resolvedExamples: resolvedArr } : {}),
    };
  };

  const levels: ValidationDiagnosticLevel[] = [
    finalizeLevel(
      'sector',
      '1. القطاع (Sectors)',
      'مطابقة سجلات المبيعات والجداول التعريفية مع جدول القطاعات المعتمد',
      allSalesRows.length + effChainsMap.size + effBranchesMap.size + effRepsMap.size,
      sectorBucket,
      'جميع السجلات والتعريفات مرتبطة بقطاعات معتمدة ومعرفة دون نقص.'
    ),
    finalizeLevel(
      'department',
      '2. الإدارة (Departments / مدير إدارة)',
      'التحقق من ربط العملاء والسلاسل بالإدارات وسلامة تعريفات مدير الإدارة',
      allSalesRows.length + effChainsMap.size,
      deptBucket,
      'جميع السلاسل وسجلات المبيعات مرتبطة بإدارات معرفة ومطابقة.'
    ),
    finalizeLevel(
      'supervision',
      '3. باقي المستويات الإدارية والإشرافية (مدير قطاع / مشرف قطاع)',
      'فحص إسناد المشرفين ومديري القطاعات ومطابقة قطاعاتهم مع أهداف الفئات',
      allSalesRows.length + effChainsMap.size + effBranchesMap.size + effCatTargets.length,
      supBucket,
      'جميع السجلات والمستويات الإشرافية مسندة بمشرفين ومديرين متطابقين.'
    ),
    finalizeLevel(
      'sales_rep',
      '4. المندوب (Sales Reps)',
      'مطابقة أكواد المناديب في المبيعات والفروع مع جدول تعريف مندوبى البيع',
      allSalesRows.length + effRepsMap.size,
      repBucket,
      'جميع أكواد المناديب في الفواتير والفروع معرفة ومطابقة بجدول المناديب.'
    ),
    finalizeLevel(
      'branch',
      '5. الفرع (Branches / Sold-to Party)',
      'مطابقة أكواد الفروع في VF05N (2) وربط الفروع بالسلاسل والقطاعات',
      vf05nRows.length + effBranchesMap.size,
      branchBucket,
      'جميع فروع VF05N (2) وجدول الفروع معرفة ومرتبطة بالسلاسل بنجاح.'
    ),
    finalizeLevel(
      'items_categories',
      '6. الأصناف والفئات والتصنيف A ومعامل الشدة',
      'فحص أصناف Zsales_Price (2) والتصنيف (صناعي/تجاري) وفئات القطاعات ومعامل الشدة المعيارية',
      zsalesRows.length + effItemsMap.size + activeCompItems.length,
      itemBucket,
      'جميع الأصناف والفئات والتصنيف A ومعاملات الشدة المعيارية سليمة ومطابقة.'
    ),
  ];

  const cleanLevelsCount = levels.filter((l) => !l.hasIssues).length;
  const warningLevelsCount = levels.length - cleanLevelsCount;
  const totalAffectedRecords = levels.reduce((acc, l) => acc + l.affectedRecords, 0);

  return {
    checkedAt: new Date().toISOString(),
    totalSalesRecordsScanned: allSalesRows.length,
    totalMasterEntitiesScanned:
      effSectorsSet.size +
      effChainsMap.size +
      effBranchesMap.size +
      effRepsMap.size +
      effItemsMap.size +
      effCatTargets.length,
    cleanLevelsCount,
    warningLevelsCount,
    totalAffectedRecords,
    hasAnyIssues: warningLevelsCount > 0,
    levels,
  };
}

export function buildActiveBatchComprehensiveAudit(
  db: Database.Database
): ComprehensiveAuditReport | undefined {
  const activeBatch = db
    .prepare(`SELECT id FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
    .get() as { id: number } | undefined;
  if (!activeBatch) return undefined;

  const effSectorsSet = new Set<string>(ORIGINAL_SECTORS);
  const sectorRows = db
    .prepare(`SELECT sector_name FROM sectors WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{ sector_name: string }>;
  for (const s of sectorRows) {
    const canon = canonicalizeSectorName(s.sector_name);
    if (canon) effSectorsSet.add(canon);
  }

  const effChainsMap = new Map<string, AuditChainEntry>();
  const effChainsTrimmed = new Map<string, AuditChainEntry>();
  const effChainsByName = new Map<string, AuditChainEntry>();
  const chainRows = db
    .prepare(
      `SELECT chain_code, chain_name, department_name, sector_name, supervisor_name FROM departments_chains WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    chain_code: string;
    chain_name: string;
    department_name: string;
    sector_name: string;
    supervisor_name: string;
  }>;
  for (const c of chainRows) {
    const code = normalizeCode(c.chain_code);
    if (!code) continue;
    const dept = String(c.department_name || '').trim();
    const entry: AuditChainEntry = {
      chainCode: code,
      chainName: c.chain_name || code,
      departmentName: dept,
      sectorName: canonicalizeSectorName(c.sector_name),
      supervisorName: c.supervisor_name || '',
      hasExplicitDept: Boolean(dept),
    };
    effChainsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effChainsTrimmed.set(trimmed, entry);
    const nName = normalizeArabic(entry.chainName);
    if (nName) effChainsByName.set(nName, entry);
  }

  const effBranchesMap = new Map<string, AuditEffBranch>();
  const effBranchesByCode = new Map<string, AuditEffBranch>();
  const effBranchesTrimmed = new Map<string, AuditEffBranch>();
  const effBranchesBySectorCode = new Map<string, AuditEffBranch>();
  const branchRows = db
    .prepare(
      `SELECT branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name,
              COALESCE(period_key, '') AS period_key
       FROM branches WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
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
  // Sort ascending by period_key so latest period always wins in flat/sector lookup maps
  const sortedBranchRows = [...branchRows].sort((a, b) =>
    String(a.period_key || '').trim().localeCompare(String(b.period_key || '').trim())
  );
  for (const b of sortedBranchRows) {
    const code = normalizeCode(b.branch_code);
    if (!code) continue;
    const sec = canonicalizeSectorName(b.sector_name);
    const canon = canonicalCompareCode(code);
    const pKey = String(b.period_key || '').trim();
    const entry: AuditEffBranch = {
      branchCode: code,
      branchName: b.branch_name || code,
      sectorName: sec,
      branchTarget: Number(b.branch_target || 0),
      chainCode: normalizeCode(b.chain_code || ''),
      chainName: b.chain_name || '',
      repCode: normalizeCode(b.rep_code || ''),
      repName: b.rep_name || '',
      supervisorName: b.supervisor_name || '',
      periodKey: pKey,
    };
    effBranchesMap.set(`${canon}::${sec}::${pKey}`, entry);
    if (sec && canon) {
      effBranchesBySectorCode.set(`${sec}::${canon}`, entry);
    }
    effBranchesByCode.set(code, entry);
    if (canon) effBranchesTrimmed.set(canon, entry);
  }

  const effRepsMap = new Map<string, AuditEffRep>();
  const effRepsTrimmed = new Map<string, AuditEffRep>();
  const repRows = db
    .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target FROM sales_reps WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{
    rep_code: string;
    rep_name: string;
    sector_name: string | null;
    supervisor_name: string | null;
    monthly_target: number;
  }>;
  for (const r of repRows) {
    const code = normalizeCode(r.rep_code);
    if (!code) continue;
    const entry: AuditEffRep = {
      repCode: code,
      repName: r.rep_name || code,
      sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
      supervisorName: r.supervisor_name || '',
      monthlyTarget: Number(r.monthly_target || 0),
    };
    effRepsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effRepsTrimmed.set(trimmed, entry);
  }

  const effItemsMap = new Map<string, AuditItemDef>();
  const effItemsTrimmed = new Map<string, AuditItemDef>();
  const itemRows = db
    .prepare(
      `SELECT item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category
       FROM items WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    item_code: string;
    item_name: string;
    category_name: string | null;
    brand_name: string | null;
    unit_name: string | null;
    chains_category: string;
    army_category: string;
    top_retail_category: string;
  }>;
  for (const it of itemRows) {
    const code = normalizeCode(it.item_code);
    if (!code) continue;
    const entry: AuditItemDef = {
      itemCode: code,
      itemName: it.item_name || code,
      categoryName: it.category_name || '',
      brandName: it.brand_name || '',
      unitName: it.unit_name || '',
      chainsCategory: it.chains_category || '',
      armyCategory: it.army_category || '',
      topRetailCategory: it.top_retail_category || '',
    };
    effItemsMap.set(code, entry);
    const trimmed = canonicalCompareCode(code);
    if (trimmed) effItemsTrimmed.set(trimmed, entry);
  }

  const catTargetRows = db
    .prepare(`SELECT sector_name, job_title, employee_code, employee_name, category_name, target_value FROM category_targets WHERE batch_id = ?`)
    .all(activeBatch.id) as Array<{
    sector_name: string;
    job_title: string;
    employee_code: string;
    employee_name: string;
    category_name: string;
    target_value: number;
  }>;
  const effCatTargetsMap = new Map<string, AuditCategoryTarget>();
  for (const ct of catTargetRows) {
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

  let activeCompItems: AuditCompItem[] = [];
  try {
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
    // ignore optional competition lookup failure
  }

  const workbookPeriodLookup = loadEntityPeriodIndex(db, activeBatch.id);

  const salesDbRows = db
    .prepare(
      `SELECT source_type, billing_date, payer_code, payer_name, sold_to_code, sold_to_name,
              item_code, item_name, rep_code, resolved_rep_code, sales_value, resolved_sector
       FROM sales_records
       WHERE batch_id = ?`
    )
    .all(activeBatch.id) as Array<{
    source_type: 'VF05N' | 'ZSALES';
    billing_date: string | null;
    payer_code: string | null;
    payer_name: string | null;
    sold_to_code: string | null;
    sold_to_name: string | null;
    item_code: string | null;
    item_name: string | null;
    rep_code: string | null;
    resolved_rep_code: string | null;
    sales_value: number;
    resolved_sector: string | null;
  }>;

  const vf05nRows: AuditSalesRow[] = [];
  const zsalesRows: AuditSalesRow[] = [];
  for (const r of salesDbRows) {
    const bDate = String(r.billing_date || '');
    const row: AuditSalesRow = {
      sourceType: r.source_type === 'ZSALES' ? 'ZSALES' : 'VF05N',
      billingDate: bDate,
      monthKey: extractMonthKey(bDate),
      payerCode: normalizeCode(r.payer_code || ''),
      payerName: String(r.payer_name || ''),
      soldToCode: normalizeCode(r.sold_to_code || ''),
      soldToName: String(r.sold_to_name || ''),
      itemCode: normalizeCode(r.item_code || ''),
      itemName: String(r.item_name || ''),
      repCode: normalizeCode(r.rep_code || r.resolved_rep_code || ''),
      salesValue: Number(r.sales_value || 0),
      resolvedSector: r.resolved_sector ? canonicalizeSectorName(r.resolved_sector) : null,
    };
    if (row.sourceType === 'VF05N') vf05nRows.push(row);
    else zsalesRows.push(row);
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
  });
}

interface StagedImportPayload {
  validationToken: string;
  filename: string;
  createdAtMs: number;
  report: ImportValidationReport;
  sectors: Array<{ sectorCode: string; sectorName: string; monthlyTarget: number; isOriginal: number }>;
  sectorPeriodTargets: Array<{ sectorName: string; periodKey: string; monthlyTarget: number }>;
  chains: Array<{ chainCode: string; chainName: string; departmentName: string; sectorName: string; supervisorName: string }>;
  branches: Array<{
    branchCode: string;
    branchName: string;
    sectorName: string;
    branchTarget: number;
    chainCode: string;
    chainName: string;
    repCode: string;
    repName: string;
    supervisorName: string;
    periodKey?: string;
  }>;
  reps: Array<{ repCode: string; repName: string; sectorName: string; supervisorName: string; monthlyTarget: number }>;
  items: Array<{
    itemCode: string;
    itemName: string;
    categoryName: string;
    brandName: string;
    unitName: string;
    chainsCategory: string;
    armyCategory: string;
    topRetailCategory: string;
  }>;
  categoryTargets: Array<{
    sectorName: string;
    jobTitle: string;
    employeeCode: string;
    employeeName: string;
    categoryName: string;
    targetValue: number;
  }>;
  entityPeriodHistory: EntityPeriodHistoryEntry[];
  hasCategoryTargetsSheet: boolean;
  hasGlobalCategoryTargetsSheet: boolean;
  categoryTargetSectors: string[];
  salesRecords: ParsedSalesRow[];
  importedUsers: Array<{ username: string; fullName: string; email: string | null; role: UserRole; allowedSectors: string[] }>;
}

const STAGED_IMPORT_TTL_MS = 1000 * 60 * 30;
const stagedImportsFallback = new Map<string, StagedImportPayload>();

function ensureStagedImportsTable(db: Database.Database): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS staged_imports (
      validation_token TEXT PRIMARY KEY,
      filename TEXT NOT NULL DEFAULT '',
      payload_json TEXT NOT NULL,
      created_at_ms INTEGER NOT NULL,
      expires_at_ms INTEGER NOT NULL
    );
    CREATE INDEX IF NOT EXISTS idx_staged_imports_expires ON staged_imports(expires_at_ms);
  `);
}

function pruneExpiredStages(db?: Database.Database): void {
  const now = Date.now();
  for (const [k, v] of stagedImportsFallback.entries()) {
    if (now - v.createdAtMs > STAGED_IMPORT_TTL_MS) {
      stagedImportsFallback.delete(k);
    }
  }
  if (db) {
    try {
      ensureStagedImportsTable(db);
      db.prepare(`DELETE FROM staged_imports WHERE expires_at_ms <= ?`).run(now);
    } catch {
      // Ignore prune failures on read-only handles
    }
  }
}

function saveStagedImport(db: Database.Database | undefined, payload: StagedImportPayload): void {
  if (db) {
    ensureStagedImportsTable(db);
    const expiresAtMs = payload.createdAtMs + STAGED_IMPORT_TTL_MS;
    db.prepare(
      `INSERT OR REPLACE INTO staged_imports (validation_token, filename, payload_json, created_at_ms, expires_at_ms)
       VALUES (?, ?, ?, ?, ?)`
    ).run(
      payload.validationToken,
      payload.filename,
      JSON.stringify(payload),
      payload.createdAtMs,
      expiresAtMs
    );
    return;
  }
  stagedImportsFallback.set(payload.validationToken, payload);
}

function loadStagedImport(db: Database.Database, validationToken: string): StagedImportPayload | null {
  pruneExpiredStages(db);
  const now = Date.now();
  try {
    ensureStagedImportsTable(db);
    const row = db
      .prepare(
        `SELECT payload_json FROM staged_imports WHERE validation_token = ? AND expires_at_ms > ? LIMIT 1`
      )
      .get(validationToken, now) as { payload_json: string } | undefined;
    if (row?.payload_json) {
      return JSON.parse(row.payload_json) as StagedImportPayload;
    }
  } catch {
    // Fall back to in-memory map if DB storage read fails
  }
  const mem = stagedImportsFallback.get(validationToken);
  if (mem && now - mem.createdAtMs <= STAGED_IMPORT_TTL_MS) {
    return mem;
  }
  return null;
}

function deleteStagedImport(db: Database.Database, validationToken: string): void {
  stagedImportsFallback.delete(validationToken);
  try {
    ensureStagedImportsTable(db);
    db.prepare(`DELETE FROM staged_imports WHERE validation_token = ?`).run(validationToken);
  } catch {
    // Ignore cleanup errors after commit
  }
}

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
  const repMap = new Map<string, { repCode: string; repName: string; sectorName: string; supervisorName: string; monthlyTarget: number }>();
  const repTrimmedMap = new Map<string, { repCode: string; repName: string; sectorName: string; supervisorName: string; monthlyTarget: number }>();
  const repsList: Array<{ repCode: string; repName: string; sectorName: string; supervisorName: string; monthlyTarget: number }> = [];
  const repsTable = sheetTables.get('تعريف مندوبى البيع');
  if (repsTable) {
    const colCode = findColumnHeader(repsTable.headers, ['كود المندوب', 'Rep Code', 'Sales Employee', 'Sales Rep']);
    const colName = findColumnHeader(repsTable.headers, ['اسم المندوب', 'المندوب', 'Rep Name']);
    const colSector = findColumnHeader(repsTable.headers, ['القطاع', 'Sector']);
    const colSup = findColumnHeader(repsTable.headers, ['اسم المشرف', 'المشرف', 'مدير المنطقة', 'Supervisor', 'مشرف']);
    const colTarget = findColumnHeader(repsTable.headers, ['إجمالى الهدف', 'اجمالي الهدف', 'هدف المندوب', 'الهدف', 'المستهدف', 'Target']);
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
        const code = readCellAsCode(row[colCode]);
        const name = readCellAsText(row[colName]);
        if (!code) continue;
        const { periodKey, effectiveFrom, effectiveTo } = extractPeriodEffectiveRange(row, periodCols);
        const rowUniqKey = `${canonicalCompareCode(code)}::${periodKey}::${effectiveFrom}::${effectiveTo}`;
        if (hasPeriodCols ? seenRepRowKeys.has(rowUniqKey) : repMap.has(code)) {
          dupes.push(code);
          continue;
        }
        seenRepRowKeys.add(rowUniqKey);

        const entry = {
          repCode: code,
          repName: name || code,
          sectorName: colSector ? canonicalizeSectorName(readCellAsText(row[colSector])) : '',
          supervisorName: colSup ? readCellAsText(row[colSup]) : '',
          monthlyTarget: colTarget ? (readCellAsNumber(row[colTarget]) ?? 0) : 0,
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
    const colSoldTo = isZsales
      ? null
      : findColumnHeader(table.headers, ['Sold-to Party', 'Sold-To Party', 'Sold to party', 'Sold-To', 'كود الفرع']);
    const colSoldToName = isZsales
      ? null
      : findColumnHeader(table.headers, ['Name of Sold-to Party', 'Sold-to Party Name', 'Sold-To Name', 'اسم الفرع']);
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
            .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target FROM sales_reps WHERE batch_id = ?`)
            .all(prevBatch.id) as Array<{
            rep_code: string;
            rep_name: string;
            sector_name: string | null;
            supervisor_name: string | null;
            monthly_target: number;
          }>;
          for (const r of prevReps) {
            addEffRep({
              repCode: normalizeCode(r.rep_code),
              repName: r.rep_name || r.rep_code,
              sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
              supervisorName: r.supervisor_name || '',
              monthlyTarget: Number(r.monthly_target || 0),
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

export function commitValidatedImport(
  db: Database.Database,
  validationToken: string,
  user: { id: number; fullName: string }
): ImportBatchHistoryItem {
  const staged = loadStagedImport(db, validationToken);
  if (!staged) {
    throw new Error('انتهت صلاحية جلسة الفحص أو الرمز غير صالح. يرجى إعادة فحص الملف.');
  }

  const now = new Date().toISOString();
  const batchUuid = globalThis.crypto.randomUUID();
  const { report } = staged;

  const tx = db.transaction(() => {
    const prevBatch = db
      .prepare(`SELECT id, has_category_targets_sheet FROM import_batches WHERE status = 'active' ORDER BY id DESC LIMIT 1`)
      .get() as { id: number; has_category_targets_sheet: number } | undefined;

    // 1. Merge / Upsert Master Reference Data by natural unique keys (never duplicate, preserve unmentioned entries)
    const mergedSectorsMap = new Map<string, StagedImportPayload['sectors'][number]>();
    const mergedChainsMap = new Map<string, StagedImportPayload['chains'][number]>();
    const mergedBranchesMap = new Map<string, StagedImportPayload['branches'][number]>();
    const mergedRepsMap = new Map<string, StagedImportPayload['reps'][number]>();
    const mergedItemsMap = new Map<string, StagedImportPayload['items'][number]>();
    const mergedCatTargetsMap = new Map<string, StagedImportPayload['categoryTargets'][number]>();

    if (prevBatch) {
      const prevSectors = db
        .prepare(`SELECT sector_code, sector_name, monthly_target, is_original_sector FROM sectors WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{
        sector_code: string;
        sector_name: string;
        monthly_target: number;
        is_original_sector: number;
      }>;
      for (const s of prevSectors) {
        const key = canonicalizeSectorName(s.sector_name);
        if (!key) continue;
        mergedSectorsMap.set(key, {
          sectorCode: s.sector_code,
          sectorName: key,
          monthlyTarget: s.monthly_target,
          isOriginal: s.is_original_sector,
        });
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
        const key = normalizeCode(c.chain_code);
        if (!key) continue;
        mergedChainsMap.set(key, {
          chainCode: key,
          chainName: c.chain_name,
          departmentName: c.department_name,
          sectorName: canonicalizeSectorName(c.sector_name),
          supervisorName: c.supervisor_name || '',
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
      for (const b of prevBranches) {
        const key = normalizeCode(b.branch_code);
        if (!key) continue;
        const sec = canonicalizeSectorName(b.sector_name);
        const pKey = String(b.period_key || '').trim();
        const compositeKey = `${canonicalCompareCode(key)}::${sec}::${pKey}`;
        mergedBranchesMap.set(compositeKey, {
          branchCode: key,
          branchName: b.branch_name,
          sectorName: sec,
          branchTarget: b.branch_target,
          chainCode: normalizeCode(b.chain_code || ''),
          chainName: b.chain_name || '',
          repCode: normalizeCode(b.rep_code || ''),
          repName: b.rep_name || '',
          supervisorName: b.supervisor_name || '',
          periodKey: pKey,
        });
      }

      const prevReps = db
        .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target FROM sales_reps WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{
        rep_code: string;
        rep_name: string;
        sector_name: string | null;
        supervisor_name: string | null;
        monthly_target: number;
      }>;
      for (const r of prevReps) {
        const key = normalizeCode(r.rep_code);
        if (!key) continue;
        mergedRepsMap.set(key, {
          repCode: key,
          repName: r.rep_name,
          sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
          supervisorName: r.supervisor_name || '',
          monthlyTarget: r.monthly_target,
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
        const key = normalizeCode(it.item_code);
        if (!key) continue;
        mergedItemsMap.set(key, {
          itemCode: key,
          itemName: it.item_name,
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
      const replacedCatSectors = new Set(staged.categoryTargetSectors);
      // Only carry over prior batch category_targets if the uploaded workbook omitted category_targets sheets,
      // or for sectors not covered when only sector-specific category_targets sheets were uploaded.
      if (!staged.hasCategoryTargetsSheet || !staged.hasGlobalCategoryTargetsSheet) {
        for (const ct of prevCatTargets) {
          const canonSec = canonicalizeSectorName(ct.sector_name || '');
          if (staged.hasCategoryTargetsSheet && canonSec && replacedCatSectors.has(canonSec)) {
            continue;
          }
          const cleanCt = {
            sectorName: (ct.sector_name || '').trim(),
            jobTitle: (ct.job_title || '').trim(),
            employeeCode: (ct.employee_code || '').trim(),
            employeeName: (ct.employee_name || '').trim(),
            categoryName: (ct.category_name || '').trim(),
            targetValue: ct.target_value,
          };
          const key = `${cleanCt.sectorName}\u0000${cleanCt.jobTitle}\u0000${cleanCt.employeeName}\u0000${cleanCt.categoryName}`;
          mergedCatTargetsMap.set(key, cleanCt);
        }
      }
    }

    // Apply Upserts from newly staged Excel payload (updates matching natural keys, inserts new ones once)
    for (const s of staged.sectors) {
      const key = canonicalizeSectorName(s.sectorName);
      if (!key) continue;
      mergedSectorsMap.set(key, { ...s, sectorName: key });
    }
    for (const c of staged.chains) {
      const key = normalizeCode(c.chainCode);
      if (!key) continue;
      mergedChainsMap.set(key, { ...c, chainCode: key });
    }
    for (const b of staged.branches) {
      const key = normalizeCode(b.branchCode);
      if (!key) continue;
      const sec = canonicalizeSectorName(b.sectorName);
      const pKey = String(b.periodKey || '').trim();
      const compositeKey = `${canonicalCompareCode(key)}::${sec}::${pKey}`;
      mergedBranchesMap.set(compositeKey, { ...b, branchCode: key, sectorName: sec, periodKey: pKey });
    }
    for (const r of staged.reps) {
      const key = normalizeCode(r.repCode);
      if (!key) continue;
      mergedRepsMap.set(key, { ...r, repCode: key });
    }
    for (const it of staged.items) {
      const key = normalizeCode(it.itemCode);
      if (!key) continue;
      mergedItemsMap.set(key, { ...it, itemCode: key });
    }
    for (const ct of staged.categoryTargets) {
      const cleanCt = {
        sectorName: ct.sectorName.trim(),
        jobTitle: ct.jobTitle.trim(),
        employeeCode: ct.employeeCode.trim(),
        employeeName: ct.employeeName.trim(),
        categoryName: ct.categoryName.trim(),
        targetValue: ct.targetValue,
      };
      const key = `${cleanCt.sectorName}\u0000${cleanCt.jobTitle}\u0000${cleanCt.employeeName}\u0000${cleanCt.categoryName}`;
      mergedCatTargetsMap.set(key, cleanCt);
    }

    const mergedSectors = Array.from(mergedSectorsMap.values());
    const mergedChains = Array.from(mergedChainsMap.values());
    const mergedBranches = Array.from(mergedBranchesMap.values());
    const mergedReps = Array.from(mergedRepsMap.values());
    const mergedItems = Array.from(mergedItemsMap.values());
    const mergedCatTargets = Array.from(mergedCatTargetsMap.values());

    // Helper lookup maps on merged catalog for re-linking carried-over historical sales rows
    const chainTrimmedLookup = new Map<string, StagedImportPayload['chains'][number]>();
    const chainByNameLookup = new Map<string, StagedImportPayload['chains'][number]>();
    for (const c of mergedChains) {
      const trimmed = canonicalCompareCode(c.chainCode);
      if (trimmed && !chainTrimmedLookup.has(trimmed)) chainTrimmedLookup.set(trimmed, c);
      const normName = normalizeArabic(c.chainName);
      if (normName && !chainByNameLookup.has(normName)) chainByNameLookup.set(normName, c);
    }
    const branchExactLookup = new Map<string, StagedImportPayload['branches'][number]>();
    const branchTrimmedLookup = new Map<string, StagedImportPayload['branches'][number]>();
    const branchBySectorLookup = new Map<string, StagedImportPayload['branches'][number]>();
    // Sort ascending by periodKey so latest period always wins in flat/sector branch lookups
    const sortedMergedBranches = [...mergedBranches].sort((a, b) =>
      String(a.periodKey || '').trim().localeCompare(String(b.periodKey || '').trim())
    );
    for (const b of sortedMergedBranches) {
      branchExactLookup.set(b.branchCode, b);
      const trimmed = canonicalCompareCode(b.branchCode);
      if (trimmed) branchTrimmedLookup.set(trimmed, b);
      if (trimmed && b.sectorName) {
        branchBySectorLookup.set(`${canonicalizeSectorName(b.sectorName)}::${trimmed}`, b);
      }
    }
    const repTrimmedLookup = new Map<string, StagedImportPayload['reps'][number]>();
    for (const rp of mergedReps) {
      const trimmed = canonicalCompareCode(rp.repCode);
      if (trimmed && !repTrimmedLookup.has(trimmed)) repTrimmedLookup.set(trimmed, rp);
    }
    const itemTrimmedLookup = new Map<string, StagedImportPayload['items'][number]>();
    for (const it of mergedItems) {
      const trimmed = canonicalCompareCode(it.itemCode);
      if (trimmed && !itemTrimmedLookup.has(trimmed)) itemTrimmedLookup.set(trimmed, it);
    }

    // 2. Partition Sales Records by extracted Year-Month (from billing_date):
    //    Replace ONLY overlapping periods present in the uploaded file; preserve all other periods!
    const incomingPeriods = Array.from(new Set(staged.salesRecords.map((r) => r.monthKey || extractMonthKey(r.billingDate))));
    const incomingPeriodSet = new Set(incomingPeriods);
    const prevPeriodSet = new Set<string>();
    const retainedSales: ParsedSalesRow[] = [];

    // Collect retained period history entries from previous active batch (synthesizing snapshots for legacy batches if needed)
    let prevPeriodHistoryEntries: EntityPeriodHistoryEntry[] = [];
    if (prevBatch) {
      prevPeriodHistoryEntries = loadEntityPeriodIndex(db, prevBatch.id).entries;
    }

    const prevSalesRows = prevBatch
      ? (db
          .prepare(
            `SELECT source_type, doc_number, billing_date, payer_code, payer_name,
                    sold_to_code, sold_to_name, item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value,
                    resolved_sector, resolved_department, resolved_chain_name,
                    resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name,
                    is_return,
                    COALESCE(composite_key, '') AS composite_key,
                    COALESCE(occurrence_index, 1) AS occurrence_index,
                    COALESCE(content_hash, '') AS content_hash
             FROM sales_records WHERE batch_id = ?`
          )
          .all(prevBatch.id) as Array<{
          source_type: 'VF05N' | 'ZSALES';
          doc_number: string | null;
          billing_date: string | null;
          payer_code: string | null;
          payer_name: string | null;
          sold_to_code: string | null;
          sold_to_name: string | null;
          item_code: string | null;
          item_name: string | null;
          rep_code: string | null;
          quantity: number;
          sales_value: number;
          net_sales_value: number;
          tax_value: number;
          resolved_sector: string | null;
          resolved_department: string | null;
          resolved_chain_name: string | null;
          resolved_branch_code: string | null;
          resolved_branch_name: string | null;
          resolved_rep_code: string | null;
          resolved_rep_name: string | null;
          resolved_item_name: string | null;
          is_return: number;
          composite_key: string;
          occurrence_index: number;
          content_hash: string;
        }>)
      : [];

    for (const r of prevSalesRows) {
      const bDate = (r.billing_date || '').trim();
      const monthKey = extractMonthKey(bDate);
      prevPeriodSet.add(monthKey);
    }

    if (prevBatch && prevPeriodHistoryEntries.length === 0) {
      // Legacy batch migration: synthesize period-bound snapshots for all previous periods from prevBatch master definitions
      const legacyPrevChainDept = new Map<string, string>();
      const prevChainsRows = db
        .prepare(`SELECT chain_code, chain_name, department_name, sector_name, supervisor_name FROM departments_chains WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{
        chain_code: string;
        chain_name: string;
        department_name: string;
        sector_name: string;
        supervisor_name: string;
      }>;
      const prevBranchesRows = db
        .prepare(`SELECT branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name FROM branches WHERE batch_id = ?`)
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
      }>;
      const prevRepsRows = db
        .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target FROM sales_reps WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{
        rep_code: string;
        rep_name: string;
        sector_name: string | null;
        supervisor_name: string | null;
        monthly_target: number;
      }>;
      for (const c of prevChainsRows) {
        const cc = canonicalCompareCode(c.chain_code);
        if (cc) legacyPrevChainDept.set(cc, c.department_name || '');
      }
      const targetPeriods = Array.from(prevPeriodSet).filter((p) => p && p !== 'UNSPECIFIED');
      const snapshotPeriods = targetPeriods.length > 0 ? targetPeriods : [''];
      for (const p of snapshotPeriods) {
        const effFrom = p ? `${p}-01` : '';
        const effTo = p ? `${p}-31` : '';
        for (const c of prevChainsRows) {
          prevPeriodHistoryEntries.push({
            entityType: 'chain',
            entityCode: normalizeCode(c.chain_code),
            entityName: c.chain_name,
            periodKey: p,
            effectiveFrom: effFrom,
            effectiveTo: effTo,
            sectorName: canonicalizeSectorName(c.sector_name),
            departmentName: c.department_name || '',
            chainCode: normalizeCode(c.chain_code),
            chainName: c.chain_name,
            supervisorName: c.supervisor_name || '',
            repCode: '',
            repName: '',
            monthlyTarget: 0,
            isExplicitHistory: Boolean(p),
          });
        }
        for (const b of prevBranchesRows) {
          prevPeriodHistoryEntries.push({
            entityType: 'branch',
            entityCode: normalizeCode(b.branch_code),
            entityName: b.branch_name,
            periodKey: p,
            effectiveFrom: effFrom,
            effectiveTo: effTo,
            sectorName: canonicalizeSectorName(b.sector_name),
            departmentName: legacyPrevChainDept.get(canonicalCompareCode(b.chain_code || '')) || '',
            chainCode: normalizeCode(b.chain_code || ''),
            chainName: b.chain_name || '',
            supervisorName: b.supervisor_name || '',
            repCode: normalizeCode(b.rep_code || ''),
            repName: b.rep_name || '',
            monthlyTarget: Number(b.branch_target || 0),
            isExplicitHistory: Boolean(p),
          });
        }
        for (const rp of prevRepsRows) {
          prevPeriodHistoryEntries.push({
            entityType: 'rep',
            entityCode: normalizeCode(rp.rep_code),
            entityName: rp.rep_name,
            periodKey: p,
            effectiveFrom: effFrom,
            effectiveTo: effTo,
            sectorName: rp.sector_name ? canonicalizeSectorName(rp.sector_name) : '',
            departmentName: '',
            chainCode: '',
            chainName: '',
            supervisorName: rp.supervisor_name || '',
            repCode: normalizeCode(rp.rep_code),
            repName: rp.rep_name,
            monthlyTarget: Number(rp.monthly_target || 0),
            isExplicitHistory: Boolean(p),
          });
        }
      }
    }

    // Track which entities are freshly updated in staged flat master data so old flat defaults don't linger twice
    const stagedChainFlatKeys = new Set(staged.chains.map((c) => canonicalCompareCode(c.chainCode)).filter(Boolean));
    const stagedBranchFlatKeys = new Set(staged.branches.map((b) => canonicalCompareCode(b.branchCode)).filter(Boolean));
    const stagedRepFlatKeys = new Set(staged.reps.map((r) => canonicalCompareCode(r.repCode)).filter(Boolean));

    const retainedHistoryEntries = prevPeriodHistoryEntries.filter((e) => {
      if (e.periodKey && incomingPeriodSet.has(e.periodKey)) return false;
      if (!e.periodKey && !e.effectiveFrom) {
        const cc = canonicalCompareCode(e.entityCode);
        if (e.entityType === 'chain' && stagedChainFlatKeys.has(cc)) return false;
        if (e.entityType === 'branch' && stagedBranchFlatKeys.has(cc)) return false;
        if (e.entityType === 'rep' && stagedRepFlatKeys.has(cc)) return false;
      }
      return true;
    });

    const retainedHistoryLookup = createPeriodHistoryIndex(retainedHistoryEntries);

    for (const r of prevSalesRows) {
      const bDate = (r.billing_date || '').trim();
      const monthKey = extractMonthKey(bDate);
      if (incomingPeriodSet.has(monthKey)) {
        // Replaced by the newly uploaded data for this period
        continue;
      }

      const pCode = normalizeCode(r.payer_code || '');
      const pName = r.payer_name || '';
      const sCode = normalizeCode(r.sold_to_code || '');
      const rCode = normalizeCode(r.rep_code || '');
      const iCode = normalizeCode(r.item_code || '');

      const histChainMatch = retainedHistoryLookup.resolve('chain', pCode, pName, monthKey, bDate);
      const flatChainMatch =
        (pCode ? mergedChainsMap.get(pCode) : undefined) ??
        (pCode ? chainTrimmedLookup.get(canonicalCompareCode(pCode)) : undefined) ??
        (pName ? chainByNameLookup.get(normalizeArabic(pName)) : undefined);

      const retainedSecHint =
        histChainMatch?.sectorName ||
        (r.resolved_sector ? canonicalizeSectorName(r.resolved_sector) : '') ||
        flatChainMatch?.sectorName ||
        '';
      const histBranchMatch = sCode
        ? retainedHistoryLookup.resolve('branch', sCode, r.sold_to_name || '', monthKey, bDate, retainedSecHint)
        : undefined;
      const flatBranchMatch =
        (sCode && retainedSecHint ? branchBySectorLookup.get(`${retainedSecHint}::${canonicalCompareCode(sCode)}`) : undefined) ??
        (sCode ? branchExactLookup.get(sCode) : undefined) ??
        (sCode ? branchTrimmedLookup.get(canonicalCompareCode(sCode)) : undefined);

      const effectiveRepCode = rCode || histBranchMatch?.repCode || r.resolved_rep_code || flatBranchMatch?.repCode || '';
      const histRepMatch = effectiveRepCode
        ? retainedHistoryLookup.resolve('rep', effectiveRepCode, '', monthKey, bDate)
        : undefined;
      const flatRepMatch = effectiveRepCode
        ? mergedRepsMap.get(effectiveRepCode) ?? repTrimmedLookup.get(canonicalCompareCode(effectiveRepCode))
        : undefined;

      const itemMatch = iCode
        ? mergedItemsMap.get(iCode) ?? itemTrimmedLookup.get(canonicalCompareCode(iCode))
        : undefined;

      const explicitHistBranch =
        histBranchMatch && histBranchMatch.isExplicitHistory && histBranchMatch.sectorName
          ? histBranchMatch
          : undefined;

      // CRITICAL: Never overwrite a prior period's already-resolved historical sector with newer batch's master sector!
      // Only enrich from flat merged maps if historical sector/branch/rep was previously unlinked (null/empty).
      const preservedSector = r.resolved_sector ? canonicalizeSectorName(r.resolved_sector) : '';
      const resolvedSector =
        explicitHistBranch?.sectorName ||
        histChainMatch?.sectorName ||
        preservedSector ||
        flatChainMatch?.sectorName ||
        null;
      const resolvedDepartment =
        explicitHistBranch?.departmentName ||
        histChainMatch?.departmentName ||
        r.resolved_department ||
        flatChainMatch?.departmentName ||
        null;
      const resolvedChainName =
        explicitHistBranch?.chainName ||
        histChainMatch?.chainName ||
        r.resolved_chain_name ||
        flatChainMatch?.chainName ||
        null;

      const resolvedBranchCode =
        histBranchMatch?.entityCode ||
        r.resolved_branch_code ||
        flatBranchMatch?.branchCode ||
        null;
      const resolvedBranchName =
        histBranchMatch?.entityName ||
        r.resolved_branch_name ||
        flatBranchMatch?.branchName ||
        null;

      const resolvedRepCodeVal =
        histRepMatch?.repCode ||
        histRepMatch?.entityCode ||
        r.resolved_rep_code ||
        effectiveRepCode ||
        flatRepMatch?.repCode ||
        null;
      const resolvedRepNameVal =
        histRepMatch?.repName ||
        histRepMatch?.entityName ||
        r.resolved_rep_name ||
        flatRepMatch?.repName ||
        null;

      const retainedRow: ParsedSalesRow = {
        sourceType: r.source_type,
        docNumber: r.doc_number || '',
        billingDate: bDate,
        monthKey,
        payerCode: pCode || flatChainMatch?.chainCode || '',
        payerName: pName,
        soldToCode: sCode,
        soldToName: r.sold_to_name || '',
        itemCode: iCode,
        itemName: r.item_name || itemMatch?.itemName || '',
        repCode: effectiveRepCode,
        quantity: r.quantity,
        salesValue: r.sales_value,
        netSalesValue: r.net_sales_value ?? 0,
        taxValue: r.tax_value,
        resolvedSector,
        resolvedDepartment,
        resolvedChainName,
        resolvedBranchCode,
        resolvedBranchName,
        resolvedRepCode: resolvedRepCodeVal,
        resolvedRepName: resolvedRepNameVal,
        resolvedItemName: itemMatch ? itemMatch.itemName : r.item_name || r.resolved_item_name,
        isReturn: r.is_return,
        compositeKey: r.composite_key && !r.composite_key.startsWith('LEGACY::') ? r.composite_key : '',
        occurrenceIndex: Number(r.occurrence_index || 1),
        contentHash: r.content_hash || '',
      };
      if (!retainedRow.compositeKey) {
        retainedRow.compositeKey = buildSalesCompositeKey(retainedRow);
      }
      if (!retainedRow.contentHash) {
        retainedRow.contentHash = buildSalesContentHash(retainedRow);
      }
      retainedSales.push(retainedRow);
    }

    // Ensure unique (compositeKey, occurrenceIndex) across all carried-over retainedSales (handles legacy backfills safely)
    const retainedSeenOcc = new Map<string, Set<number>>();
    const retainedNextOcc = new Map<string, number>();
    for (const r of retainedSales) {
      let seen = retainedSeenOcc.get(r.compositeKey);
      if (!seen) {
        seen = new Set<number>();
        retainedSeenOcc.set(r.compositeKey, seen);
      }
      if (!r.occurrenceIndex || r.occurrenceIndex < 1 || seen.has(r.occurrenceIndex)) {
        let next = Math.max(retainedNextOcc.get(r.compositeKey) ?? 0, 0) + 1;
        while (seen.has(next)) next++;
        r.occurrenceIndex = next;
        retainedNextOcc.set(r.compositeKey, next);
      }
      seen.add(r.occurrenceIndex);
      if ((retainedNextOcc.get(r.compositeKey) ?? 0) < r.occurrenceIndex) {
        retainedNextOcc.set(r.compositeKey, r.occurrenceIndex);
      }
    }

    // Build complete entity_period_sectors list for the new batch (retained history + staged history + per-period snapshots)
    const mergedHistoryEntries: EntityPeriodHistoryEntry[] = [...retainedHistoryEntries, ...staged.entityPeriodHistory];
    const stagedHistoryIdx = createPeriodHistoryIndex(staged.entityPeriodHistory);
    const hasPeriodSpecificEntry = (
      list: EntityPeriodHistoryEntry[],
      type: 'chain' | 'branch' | 'rep',
      code: string,
      period: string,
      sectorName?: string
    ): boolean => {
      const canon = canonicalCompareCode(code);
      if (!canon) return false;
      const targetSec = sectorName ? canonicalizeSectorName(sectorName) : '';
      const midDate = `${period}-15`;
      return list.some((e) => {
        if (e.entityType !== type || canonicalCompareCode(e.entityCode) !== canon) return false;
        if (targetSec && canonicalizeSectorName(e.sectorName) !== targetSec) return false;
        if (e.periodKey === period) return true;
        if (e.effectiveFrom && e.effectiveFrom <= midDate && (!e.effectiveTo || e.effectiveTo >= midDate)) return true;
        return false;
      });
    };

    const incomingRealPeriods = incomingPeriods.filter((p) => p && p !== 'UNSPECIFIED');
    // Track branches that already have an explicit period/range entry (from `سجل نقل القطاعات`, dated branch rows, or prevBatch)
    // so synthetic stamping never overwrites explicit historical periods, while undated multi-sector branch rows stamp all their sectors cleanly.
    const preExistingBranchPeriods = new Set<string>();
    for (const p of incomingRealPeriods) {
      const midDate = `${p}-15`;
      for (const e of mergedHistoryEntries) {
        if (e.entityType !== 'branch') continue;
        const cc = canonicalCompareCode(e.entityCode);
        if (!cc) continue;
        if (e.periodKey === p || (e.effectiveFrom && e.effectiveFrom <= midDate && (!e.effectiveTo || e.effectiveTo >= midDate))) {
          preExistingBranchPeriods.add(`${cc}::${p}`);
        }
      }
    }

    const stagedBranchCodesSet = new Set(
      staged.branches.map((b) => canonicalCompareCode(b.branchCode)).filter(Boolean)
    );
    for (const p of incomingRealPeriods) {
      const midDate = `${p}-15`;
      const effFrom = `${p}-01`;
      const effTo = `${p}-31`;
      for (const c of mergedChains) {
        if (hasPeriodSpecificEntry(mergedHistoryEntries, 'chain', c.chainCode, p)) continue;
        const resolved = stagedHistoryIdx.resolve('chain', c.chainCode, c.chainName, p, midDate);
        mergedHistoryEntries.push({
          entityType: 'chain',
          entityCode: c.chainCode,
          entityName: resolved?.entityName || c.chainName,
          periodKey: p,
          effectiveFrom: effFrom,
          effectiveTo: effTo,
          sectorName: resolved?.sectorName || c.sectorName,
          departmentName: resolved?.departmentName || c.departmentName || '',
          chainCode: c.chainCode,
          chainName: resolved?.chainName || c.chainName,
          supervisorName: resolved?.supervisorName || c.supervisorName || '',
          repCode: '',
          repName: '',
          monthlyTarget: 0,
          isExplicitHistory: true,
        });
      }
      for (const b of mergedBranches) {
        const bCanon = canonicalCompareCode(b.branchCode);
        if (b.periodKey && b.periodKey !== p) continue;
        if (preExistingBranchPeriods.has(`${bCanon}::${p}`)) continue;
        const inStagedForBranch = stagedBranchCodesSet.has(bCanon);
        const matchesStagedRow =
          !inStagedForBranch ||
          staged.branches.some(
            (sb) =>
              canonicalCompareCode(sb.branchCode) === bCanon &&
              canonicalizeSectorName(sb.sectorName) === canonicalizeSectorName(b.sectorName)
          );
        if (!matchesStagedRow) continue;
        if (hasPeriodSpecificEntry(mergedHistoryEntries, 'branch', b.branchCode, p, b.sectorName)) continue;
        const resolved = stagedHistoryIdx.resolve('branch', b.branchCode, b.branchName, p, midDate, b.sectorName);
        const branchChain = b.chainCode
          ? mergedChainsMap.get(b.chainCode) ?? chainTrimmedLookup.get(canonicalCompareCode(b.chainCode))
          : undefined;
        mergedHistoryEntries.push({
          entityType: 'branch',
          entityCode: b.branchCode,
          entityName: resolved?.entityName || b.branchName,
          periodKey: p,
          effectiveFrom: effFrom,
          effectiveTo: effTo,
          sectorName: resolved?.sectorName || b.sectorName,
          departmentName: resolved?.departmentName || branchChain?.departmentName || '',
          chainCode: resolved?.chainCode || b.chainCode || '',
          chainName: resolved?.chainName || b.chainName || '',
          supervisorName: resolved?.supervisorName || b.supervisorName || '',
          repCode: resolved?.repCode || b.repCode || '',
          repName: resolved?.repName || b.repName || '',
          monthlyTarget: Number((resolved?.monthlyTarget ?? b.branchTarget) || 0),
          isExplicitHistory: true,
        });
      }
      for (const rp of mergedReps) {
        if (hasPeriodSpecificEntry(mergedHistoryEntries, 'rep', rp.repCode, p)) continue;
        const resolved = stagedHistoryIdx.resolve('rep', rp.repCode, rp.repName, p, midDate);
        mergedHistoryEntries.push({
          entityType: 'rep',
          entityCode: rp.repCode,
          entityName: resolved?.entityName || rp.repName,
          periodKey: p,
          effectiveFrom: effFrom,
          effectiveTo: effTo,
          sectorName: resolved?.sectorName || rp.sectorName || '',
          departmentName: '',
          chainCode: '',
          chainName: '',
          supervisorName: resolved?.supervisorName || rp.supervisorName || '',
          repCode: rp.repCode,
          repName: resolved?.repName || rp.repName,
          monthlyTarget: Number((resolved?.monthlyTarget ?? rp.monthlyTarget) || 0),
          isExplicitHistory: true,
        });
      }
    }

    // Deduplicate entity_period_sectors entries preserving latest occurrence per (entityType, code, sector, period, range)
    const dedupedPeriodMap = new Map<string, EntityPeriodHistoryEntry>();
    for (const h of mergedHistoryEntries) {
      const cc = canonicalCompareCode(h.entityCode) || normalizeArabic(h.entityName);
      if (!cc) continue;
      const hSec = canonicalizeSectorName(h.sectorName || '');
      const dKey = `${h.entityType}::${cc}::${hSec}::${h.periodKey || ''}::${h.effectiveFrom || ''}::${h.effectiveTo || ''}`;
      dedupedPeriodMap.set(dKey, h);
    }
    const finalPeriodHistoryEntries = Array.from(dedupedPeriodMap.values());

    const replacedPeriods = incomingPeriods.filter((p) => prevPeriodSet.has(p)).sort();
    const addedPeriods = incomingPeriods.filter((p) => !prevPeriodSet.has(p)).sort();
    const retainedPeriods = Array.from(prevPeriodSet)
      .filter((p) => !incomingPeriodSet.has(p))
      .sort();

    const allSalesRecords = [...retainedSales, ...staged.salesRecords];

    let vf05nCount = 0;
    let vf05nSalesTotal = 0;
    let vf05nNetSalesTotal = 0;
    let vf05nTaxTotal = 0;
    let zsalesCount = 0;
    let zsalesSalesTotal = 0;
    let zsalesNetSalesTotal = 0;
    let zsalesTaxTotal = 0;
    let unlinkedBranchCount = 0;
    let unlinkedSectorCount = 0;

    for (const r of allSalesRecords) {
      if (r.sourceType === 'VF05N') {
        vf05nCount++;
        vf05nSalesTotal += r.salesValue;
        vf05nNetSalesTotal += r.netSalesValue;
        vf05nTaxTotal += r.taxValue;
        if (!r.resolvedBranchCode) unlinkedBranchCount++;
        if (!r.resolvedSector) unlinkedSectorCount++;
      } else {
        zsalesCount++;
        zsalesSalesTotal += r.salesValue;
        zsalesNetSalesTotal += r.netSalesValue;
        zsalesTaxTotal += r.taxValue;
      }
    }

    vf05nSalesTotal = Number(vf05nSalesTotal.toFixed(2));
    vf05nNetSalesTotal = Number(vf05nNetSalesTotal.toFixed(2));
    vf05nTaxTotal = Number(vf05nTaxTotal.toFixed(2));
    zsalesSalesTotal = Number(zsalesSalesTotal.toFixed(2));
    zsalesNetSalesTotal = Number(zsalesNetSalesTotal.toFixed(2));
    zsalesTaxTotal = Number(zsalesTaxTotal.toFixed(2));

    const finalReport: ImportValidationReport = {
      ...report,
      periodsDetected: (report.periodsDetected ?? []).map((p) => ({
        ...p,
        action: prevPeriodSet.has(p.period) ? 'replace' : 'add',
      })),
      incrementalSummary: {
        replacedPeriods,
        addedPeriods,
        retainedPeriods,
      },
    };

    const hasCatTargetsFlag = (prevBatch?.has_category_targets_sheet === 1) || staged.hasCategoryTargetsSheet ? 1 : 0;

    // Archive existing active batches without deleting them!
    db.prepare(`UPDATE import_batches SET status = 'archived' WHERE status = 'active'`).run();

    const batchRes = db
      .prepare(
        `INSERT INTO import_batches (
          batch_uuid, filename, imported_by_id, imported_by_name, status,
          vf05n_count, vf05n_sales_total, vf05n_net_sales_total, vf05n_tax_total,
          zsales_count, zsales_sales_total, zsales_net_sales_total, zsales_tax_total,
          unlinked_branch_count, unlinked_sector_count, has_category_targets_sheet, validation_report, created_at
        ) VALUES (?, ?, ?, ?, 'active', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
      )
      .run(
        batchUuid,
        staged.filename,
        user.id,
        user.fullName,
        vf05nCount,
        vf05nSalesTotal,
        vf05nNetSalesTotal,
        vf05nTaxTotal,
        zsalesCount,
        zsalesSalesTotal,
        zsalesNetSalesTotal,
        zsalesTaxTotal,
        unlinkedBranchCount,
        unlinkedSectorCount,
        hasCatTargetsFlag,
        JSON.stringify(finalReport),
        now
      );

    const batchId = Number(batchRes.lastInsertRowid);

    const insertSector = db.prepare(
      `INSERT INTO sectors (batch_id, sector_code, sector_name, monthly_target, is_original_sector) VALUES (?, ?, ?, ?, ?)`
    );
    for (const s of mergedSectors) {
      insertSector.run(batchId, s.sectorCode, s.sectorName, s.monthlyTarget, s.isOriginal);
    }

    // Store per-period sector targets (`sector_period_targets`) isolated by month (`YYYY-MM`)
    const sectorPeriodTargetMap = new Map<string, { sectorName: string; periodKey: string; monthlyTarget: number }>();
    if (prevBatch) {
      const prevSecPeriodRows = db
        .prepare(`SELECT sector_name, period_key, monthly_target FROM sector_period_targets WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{ sector_name: string; period_key: string; monthly_target: number }>;
      if (prevSecPeriodRows.length > 0) {
        for (const sp of prevSecPeriodRows) {
          const sName = canonicalizeSectorName(sp.sector_name);
          const pKey = String(sp.period_key || '').trim();
          if (!sName || !pKey || incomingPeriodSet.has(pKey)) continue;
          sectorPeriodTargetMap.set(`${sName}::${pKey}`, {
            sectorName: sName,
            periodKey: pKey,
            monthlyTarget: Number(sp.monthly_target || 0),
          });
        }
      } else {
        const prevRealPeriods = Array.from(prevPeriodSet).filter((p) => p && p !== 'UNSPECIFIED' && !incomingPeriodSet.has(p));
        const prevSecRows = db
          .prepare(`SELECT sector_name, monthly_target FROM sectors WHERE batch_id = ?`)
          .all(prevBatch.id) as Array<{ sector_name: string; monthly_target: number }>;
        for (const pKey of prevRealPeriods) {
          for (const ps of prevSecRows) {
            const sName = canonicalizeSectorName(ps.sector_name);
            if (!sName) continue;
            sectorPeriodTargetMap.set(`${sName}::${pKey}`, {
              sectorName: sName,
              periodKey: pKey,
              monthlyTarget: Number(ps.monthly_target || 0),
            });
          }
        }
      }
    }

    const explicitSecPeriods = new Set<string>();
    for (const sp of staged.sectorPeriodTargets ?? []) {
      const sName = canonicalizeSectorName(sp.sectorName);
      const pKey = String(sp.periodKey || '').trim();
      if (!sName || !pKey) continue;
      sectorPeriodTargetMap.set(`${sName}::${pKey}`, {
        sectorName: sName,
        periodKey: pKey,
        monthlyTarget: Number(sp.monthlyTarget || 0),
      });
      explicitSecPeriods.add(`${sName}::${pKey}`);
    }

    if (incomingRealPeriods.length === 1) {
      const pKey = incomingRealPeriods[0];
      for (const s of mergedSectors) {
        if (!explicitSecPeriods.has(`${s.sectorName}::${pKey}`)) {
          const stagedSec = staged.sectors.find((ss) => canonicalizeSectorName(ss.sectorName) === s.sectorName);
          const tVal = stagedSec ? stagedSec.monthlyTarget : s.monthlyTarget;
          sectorPeriodTargetMap.set(`${s.sectorName}::${pKey}`, {
            sectorName: s.sectorName,
            periodKey: pKey,
            monthlyTarget: Number(tVal || 0),
          });
        }
      }
    } else if (incomingRealPeriods.length > 1) {
      const stagedPeriodsBySector = new Map<string, Set<string>>();
      for (const rec of staged.salesRecords) {
        const sec = rec.resolvedSector ? canonicalizeSectorName(rec.resolvedSector) : '';
        const pKey = extractMonthKey(rec.billingDate);
        if (!sec || !pKey || pKey === 'UNSPECIFIED') continue;
        const set = stagedPeriodsBySector.get(sec) ?? new Set<string>();
        set.add(pKey);
        stagedPeriodsBySector.set(sec, set);
      }
      const latestIncomingPeriod = [...incomingRealPeriods].sort().pop()!;
      for (const s of mergedSectors) {
        const stagedSec = staged.sectors.find((ss) => canonicalizeSectorName(ss.sectorName) === s.sectorName);
        if (!stagedSec) continue;
        const activePeriodsForSec = stagedPeriodsBySector.get(s.sectorName);
        const targetPeriods =
          activePeriodsForSec && activePeriodsForSec.size > 0
            ? Array.from(activePeriodsForSec)
            : [latestIncomingPeriod];
        for (const pKey of targetPeriods) {
          if (!explicitSecPeriods.has(`${s.sectorName}::${pKey}`)) {
            sectorPeriodTargetMap.set(`${s.sectorName}::${pKey}`, {
              sectorName: s.sectorName,
              periodKey: pKey,
              monthlyTarget: Number(stagedSec.monthlyTarget || 0),
            });
          }
        }
      }
    }

    const insertSecPeriodTarget = db.prepare(
      `INSERT INTO sector_period_targets (batch_id, sector_name, period_key, monthly_target) VALUES (?, ?, ?, ?)`
    );
    for (const sp of sectorPeriodTargetMap.values()) {
      const cleanPeriod = String(sp.periodKey || '').trim();
      if (!/^\d{4}-\d{2}$/.test(cleanPeriod)) continue;
      insertSecPeriodTarget.run(batchId, sp.sectorName, cleanPeriod, sp.monthlyTarget);
    }

    const insertChain = db.prepare(
      `INSERT INTO departments_chains (batch_id, chain_code, chain_name, department_name, sector_name, supervisor_name) VALUES (?, ?, ?, ?, ?, ?)`
    );
    for (const c of mergedChains) {
      insertChain.run(batchId, c.chainCode, c.chainName, c.departmentName, c.sectorName, c.supervisorName);
    }

    const insertBranch = db.prepare(
      `INSERT INTO branches (batch_id, branch_code, branch_name, sector_name, branch_target, chain_code, chain_name, rep_code, rep_name, supervisor_name, period_key) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (const b of mergedBranches) {
      insertBranch.run(
        batchId,
        b.branchCode,
        b.branchName,
        b.sectorName,
        b.branchTarget,
        b.chainCode,
        b.chainName,
        b.repCode,
        b.repName,
        b.supervisorName,
        b.periodKey || ''
      );
    }

    const insertRep = db.prepare(
      `INSERT INTO sales_reps (batch_id, rep_code, rep_name, sector_name, supervisor_name, monthly_target) VALUES (?, ?, ?, ?, ?, ?)`
    );
    for (const r of mergedReps) {
      insertRep.run(batchId, r.repCode, r.repName, r.sectorName, r.supervisorName, r.monthlyTarget);
    }

    const insertItem = db.prepare(
      `INSERT INTO items (batch_id, item_code, item_name, category_name, brand_name, unit_name, chains_category, army_category, top_retail_category) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (const it of mergedItems) {
      insertItem.run(
        batchId,
        it.itemCode,
        it.itemName,
        it.categoryName,
        it.brandName,
        it.unitName,
        it.chainsCategory,
        it.armyCategory,
        it.topRetailCategory
      );
    }

    const insertCatTarget = db.prepare(
      `INSERT INTO category_targets (batch_id, sector_name, job_title, employee_code, employee_name, category_name, target_value) VALUES (?, ?, ?, ?, ?, ?, ?)`
    );
    for (const ct of mergedCatTargets) {
      insertCatTarget.run(batchId, ct.sectorName, ct.jobTitle, ct.employeeCode, ct.employeeName, ct.categoryName, ct.targetValue);
    }

    const insertEntityPeriod = db.prepare(
      `INSERT INTO entity_period_sectors (
        batch_id, entity_type, entity_code, entity_name, period_key, effective_from, effective_to,
        sector_name, department_name, chain_code, chain_name, supervisor_name, rep_code, rep_name, monthly_target
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (const h of finalPeriodHistoryEntries) {
      insertEntityPeriod.run(
        batchId,
        h.entityType,
        h.entityCode,
        h.entityName,
        h.periodKey || '',
        h.effectiveFrom || '',
        h.effectiveTo || '',
        h.sectorName,
        h.departmentName || '',
        h.chainCode || '',
        h.chainName || '',
        h.supervisorName || '',
        h.repCode || '',
        h.repName || '',
        h.monthlyTarget ?? 0
      );
    }

    const insertSale = db.prepare(
      `INSERT INTO sales_records (
        batch_id, source_type, doc_number, billing_date,
        payer_code, payer_name, sold_to_code, sold_to_name,
        item_code, item_name, rep_code, quantity, sales_value, net_sales_value, tax_value,
        resolved_sector, resolved_department, resolved_chain_name,
        resolved_branch_code, resolved_branch_name, resolved_rep_code, resolved_rep_name, resolved_item_name,
        is_return, composite_key, occurrence_index, content_hash
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );

    for (const rec of allSalesRecords) {
      insertSale.run(
        batchId,
        rec.sourceType,
        rec.docNumber,
        rec.billingDate,
        rec.payerCode,
        rec.payerName,
        rec.soldToCode,
        rec.soldToName,
        rec.itemCode,
        rec.itemName,
        rec.repCode,
        rec.quantity,
        rec.salesValue,
        rec.netSalesValue,
        rec.taxValue,
        rec.resolvedSector,
        rec.resolvedDepartment,
        rec.resolvedChainName,
        rec.resolvedBranchCode,
        rec.resolvedBranchName,
        rec.resolvedRepCode,
        rec.resolvedRepName,
        rec.resolvedItemName,
        rec.isReturn,
        rec.compositeKey,
        rec.occurrenceIndex,
        rec.contentHash
      );
    }

    return {
      id: batchId,
      batchUuid,
      filename: staged.filename,
      importedByName: user.fullName,
      status: 'active' as const,
      vf05nCount,
      vf05nSalesTotal,
      vf05nNetSalesTotal,
      vf05nTaxTotal,
      zsalesCount,
      zsalesSalesTotal,
      zsalesNetSalesTotal,
      zsalesTaxTotal,
      unlinkedBranchCount,
      unlinkedSectorCount,
      createdAt: now,
    };
  });

  const batch = tx();
  deleteStagedImport(db, validationToken);
  return batch;
}

export function rollbackToBatch(db: Database.Database, batchId: number): ImportBatchHistoryItem {
  const target = db.prepare('SELECT * FROM import_batches WHERE id = ?').get(batchId) as
    | {
        id: number;
        batch_uuid: string;
        filename: string;
        imported_by_name: string;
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
      }
    | undefined;

  if (!target) {
    throw new Error('النسخة المطلوبة غير موجودة');
  }

  const tx = db.transaction(() => {
    db.prepare(`UPDATE import_batches SET status = 'archived' WHERE status = 'active'`).run();
    db.prepare(`UPDATE import_batches SET status = 'active' WHERE id = ?`).run(batchId);
  });
  tx();

  return {
    id: target.id,
    batchUuid: target.batch_uuid,
    filename: target.filename,
    importedByName: target.imported_by_name,
    status: 'active',
    vf05nCount: target.vf05n_count,
    vf05nSalesTotal: target.vf05n_sales_total,
    vf05nNetSalesTotal: target.vf05n_net_sales_total ?? 0,
    vf05nTaxTotal: target.vf05n_tax_total,
    zsalesCount: target.zsales_count,
    zsalesSalesTotal: target.zsales_sales_total,
    zsalesNetSalesTotal: target.zsales_net_sales_total ?? 0,
    zsalesTaxTotal: target.zsales_tax_total,
    unlinkedBranchCount: target.unlinked_branch_count,
    unlinkedSectorCount: target.unlinked_sector_count,
    createdAt: target.created_at,
  };
}

export function generateStandardTemplateWorkbook(): Uint8Array {
  const wb = XLSX.utils.book_new();

  const sheetsData: Record<string, string[][]> = {
    'VF05N (2)': [
      ['Billing Document', 'Billing Date', 'Payer', 'Name of Payer', 'Sold-to Party', 'Name of Sold-to Party', 'Material', 'Material Description', 'Sales Employee', 'Billed Quantity', 'New Growth Value BD&T', 'New Net Value BT', 'New Total Tax'],
    ],
    'Zsales_Price (2)': [
      ['Billing Document', 'Billing Dt.', 'Customer', 'Customer Name', 'Material', 'Material Description', 'Sales Emp.', 'Billed Quantity', 'New Growth Value BD&T', 'Net Value Without TA', 'Total Tax'],
    ],
    'القطاعات': [['كود القطاع', 'القطاع']],
    'اهداف القطاعات': [['القطاع', 'الهدف']],
    'تعريف المستخدمين': [['اسم المستخدم', 'الاسم الكامل', 'البريد الإلكتروني', 'الصلاحية', 'القطاعات']],
    'تعريف الفروع و الاهداف': [['كود الفرع', 'اسم الفرع', 'القطاع', 'كود الادارة', 'اسم الادارة', 'كود المندوب', 'اسم المندوب', 'اسم المشرف', 'إجمالى الهدف']],
    'تعريف الادارات والقطاعات': [['كود السلسلة', 'السلسلة', 'القطاع', 'اسم المشرف']],
    'تعريف مندوبى البيع': [['كود المندوب', 'اسم المندوب', 'القطاع', 'المشرف']],
    'تعريف الاصناف': [['كود الصنف', 'اسم الصنف', 'التصنيف A', 'تصنيف السلاسل', 'تصنيف الجيش', 'التوب ريتيل', 'العلامة التجارية', 'الوحدة']],
    'أهداف الفئات': [['القطاع', 'المسمى الوظيفى', 'كود الموظف', 'اسم الموظف', 'الفئة', 'الهدف']],
  };

  for (const [name, rows] of Object.entries(sheetsData)) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }

  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer);
}
