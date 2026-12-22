export function normalizeArabicName(input: string | null | undefined): string {
  if (input === null || input === undefined) return '';
  return String(input)
    .replace(/[\u00A0\u061C\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, ' ')
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآٱ]/g, 'ا')
    .replace(/[ىی]/g, 'ي')
    .replace(/ک/g, 'ك')
    .replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

export function normalizeArabic(input: string): string {
  return normalizeArabicName(input);
}

export function normalizeArabicCompact(input: string): string {
  return normalizeArabicName(input).replace(/\s+/g, '');
}

export function normalizeCode(raw: string): string {
  const cleaned = String(raw || '')
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, '')
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .trim()
    .replace(/^'+/, '')
    .trim();
  if (!cleaned || cleaned === '-') return '';
  if (/^\d{1,3}(?:,\d{3})+(?:\.0+)?$/.test(cleaned)) {
    return cleaned.replace(/,/g, '').replace(/\.0+$/, '');
  }
  if (/^\d+\.0+$/.test(cleaned)) {
    return cleaned.replace(/\.0+$/, '');
  }
  if (/^(?:\d+\.\d+[eE][+-]?\d+|\d+[eE]\+\d+)$/.test(cleaned)) {
    const num = Number(cleaned);
    if (Number.isFinite(num) && Number.isInteger(num) && num >= 0 && num <= Number.MAX_SAFE_INTEGER) {
      return String(num);
    }
  }
  return cleaned;
}

export function stripLeadingZeros(code: string): string {
  const norm = normalizeCode(code);
  if (!norm) return '';
  if (/^0+$/.test(norm)) return '0';
  return norm.replace(/^0+/, '');
}

export function canonicalCompareCode(raw: string): string {
  const stripped = stripLeadingZeros(raw);
  if (!stripped) return '';
  return stripped.replace(/\s+/g, ' ').toUpperCase();
}
