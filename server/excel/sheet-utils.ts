import type Database from 'better-sqlite3';
import * as XLSXModule from 'xlsx';
import {
  canonicalCompareCode,
  normalizeArabic,
  normalizeCode,
  stripLeadingZeros,
} from '../../src/utils/normalize.ts';

export { canonicalCompareCode, normalizeArabic, normalizeCode, stripLeadingZeros };

export const XLSX = (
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

export function normalizeHeader(h: string): string {
  return normalizeArabic(String(h || '').replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ').replace(/[._:-]+/g, ' '));
}

export function readCellAsText(cell: XLSXModule.CellObject | undefined): string {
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

export function readCellAsCode(cell: XLSXModule.CellObject | undefined): string {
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

export function readCellAsNumber(cell: XLSXModule.CellObject | undefined): number | null {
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

export function readCellAsDate(cell: XLSXModule.CellObject | undefined): string {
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

export interface ParsedSheetTable {
  headers: string[];
  headerRowIndex: number;
  rows: Array<Record<string, XLSXModule.CellObject | undefined>>;
}

export function extractSheetTable(ws: XLSXModule.WorkSheet, hintKeywords: string[]): ParsedSheetTable {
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

export function findColumnHeader(headers: string[], aliases: string[]): string | null {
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

export function findPeriodColumnHeader(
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

export function findSheetByName(wb: XLSXModule.WorkBook, targetName: string): { actualName: string; ws: XLSXModule.WorkSheet } | null {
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
