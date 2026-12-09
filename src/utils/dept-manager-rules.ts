import type Database from 'better-sqlite3';
import type { UserProfile } from '../types/bi.ts';
import { AuthorizationError } from './errors.ts';
import { normalizeArabic, normalizeArabicCompact } from './normalize.ts';

export const DEPARTMENT_MANAGER_RULES_KEY = 'department_manager_rules';

const CANONICAL_SECTORS = [
  'التوريد المباشر',
  'التوريد المركزي',
  'التوب ريتيل',
  'الجيش',
] as const;

export interface DepartmentManagerRule {
  matchNames: string[];
  defaultDisplayName: string;
  sectors: string[];
  sectorLabel: string;
  autoRollup: boolean;
}

function canonicalizeRuleSectorName(raw: string): string {
  const trimmed = String(raw || '').replace(/[\u00A0\u200B-\u200F\uFEFF]/g, ' ').trim();
  if (!trimmed) return '';
  const norm = normalizeArabic(trimmed);
  for (const s of CANONICAL_SECTORS) {
    if (normalizeArabic(s) === norm) return s;
  }
  if (norm.includes('مباشر') && norm.includes('توريد')) return 'التوريد المباشر';
  if (norm.includes('مركزي') && norm.includes('توريد')) return 'التوريد المركزي';
  if ((norm.includes('توب') && norm.includes('ريتيل')) || (norm.includes('تجزئ') && norm.includes('مميز'))) {
    return 'التوب ريتيل';
  }
  if (norm === 'الجيش' || norm.includes('جيش')) return 'الجيش';
  return trimmed;
}

export function createDefaultDepartmentManagerRules(): DepartmentManagerRule[] {
  return [
    {
      matchNames: ['رافت محمد'],
      defaultDisplayName: 'رافت محمد',
      sectors: ['التوريد المركزي'],
      sectorLabel: 'التوريد المركزي',
      autoRollup: true,
    },
    {
      matchNames: ['عبدالستار مصطفى'],
      defaultDisplayName: 'عبدالستار مصطفى',
      sectors: ['التوريد المباشر', 'الجيش', 'التوب ريتيل'],
      sectorLabel: 'التوريد المباشر + الجيش + التوب ريتيل',
      autoRollup: false,
    },
  ];
}

export function sanitizeDepartmentManagerRules(input: unknown): DepartmentManagerRule[] {
  if (!Array.isArray(input)) {
    return createDefaultDepartmentManagerRules();
  }
  const out: DepartmentManagerRule[] = [];
  for (const item of input) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Partial<DepartmentManagerRule>;
    const rawNames = Array.isArray(obj.matchNames)
      ? obj.matchNames.map((n) => String(n || '').trim()).filter(Boolean)
      : [];
    const defaultDisplayName = String(obj.defaultDisplayName || rawNames[0] || '').trim();
    const matchNames = Array.from(new Set(rawNames.length > 0 ? rawNames : defaultDisplayName ? [defaultDisplayName] : []));
    const sectors = Array.from(
      new Set(
        (Array.isArray(obj.sectors) ? obj.sectors : [])
          .map((s) => canonicalizeRuleSectorName(String(s || '')))
          .filter(Boolean)
      )
    );
    if (matchNames.length === 0 || sectors.length === 0) continue;
    const sectorLabel = String(obj.sectorLabel || '').trim() || sectors.join(' + ');
    out.push({
      matchNames,
      defaultDisplayName: defaultDisplayName || matchNames[0],
      sectors,
      sectorLabel,
      autoRollup: Boolean(obj.autoRollup),
    });
  }
  return out.length > 0 ? out : createDefaultDepartmentManagerRules();
}

export function getDepartmentManagerRules(db?: Database.Database): DepartmentManagerRule[] {
  if (!db) return createDefaultDepartmentManagerRules();
  try {
    const row = db
      .prepare(`SELECT setting_value FROM app_settings WHERE setting_key = ?`)
      .get(DEPARTMENT_MANAGER_RULES_KEY) as { setting_value: string } | undefined;
    if (!row?.setting_value) {
      return createDefaultDepartmentManagerRules();
    }
    const parsed = JSON.parse(row.setting_value);
    return sanitizeDepartmentManagerRules(parsed);
  } catch {
    return createDefaultDepartmentManagerRules();
  }
}

export function saveDepartmentManagerRules(
  db: Database.Database,
  rules: unknown,
  user?: UserProfile
): DepartmentManagerRule[] {
  if (user && user.role !== 'admin' && user.role !== 'sector_manager') {
    throw new AuthorizationError('صلاحية تعديل قواعد مديري الإدارات متاحة للأدمن ومدير القطاع فقط');
  }
  const clean = sanitizeDepartmentManagerRules(rules);
  const now = new Date().toISOString();
  db.prepare(
    `INSERT INTO app_settings (setting_key, setting_value, updated_at)
     VALUES (?, ?, ?)
     ON CONFLICT(setting_key) DO UPDATE SET
       setting_value = excluded.setting_value,
       updated_at = excluded.updated_at`
  ).run(DEPARTMENT_MANAGER_RULES_KEY, JSON.stringify(clean), now);
  return clean;
}

export function matchDepartmentManagerRule(
  rules: readonly DepartmentManagerRule[],
  employeeName: string
): DepartmentManagerRule | null {
  const empCompact = normalizeArabicCompact(employeeName);
  if (!empCompact) return null;
  for (const rule of rules) {
    for (const pattern of rule.matchNames) {
      const pCompact = normalizeArabicCompact(pattern);
      if (!pCompact) continue;
      if (empCompact.includes(pCompact) || pCompact.includes(empCompact)) {
        return rule;
      }
    }
  }
  return null;
}

export function parseSectorTokensFromLabel(rawSectorName: string): string[] {
  const normSec = normalizeArabic(rawSectorName);
  const matched: string[] = [];
  if (normSec.includes('مباشر')) matched.push('التوريد المباشر');
  if (normSec.includes('مركزي')) matched.push('التوريد المركزي');
  if ((normSec.includes('توب') && normSec.includes('ريتيل')) || (normSec.includes('تجزئ') && normSec.includes('مميز'))) {
    matched.push('التوب ريتيل');
  }
  if (normSec.includes('جيش')) matched.push('الجيش');
  if (matched.length > 0) return matched;
  const canon = rawSectorName ? canonicalizeRuleSectorName(rawSectorName) : '';
  return canon ? [canon] : [...CANONICAL_SECTORS];
}

export function resolveDepartmentManagerSectorsWithRules(
  employeeName: string,
  rawSectorName: string,
  rules: readonly DepartmentManagerRule[]
): { sectors: string[]; matchedRule: DepartmentManagerRule | null } {
  const matchedRule = matchDepartmentManagerRule(rules, employeeName);
  if (matchedRule && matchedRule.sectors.length > 0) {
    return { sectors: [...matchedRule.sectors], matchedRule };
  }
  return { sectors: parseSectorTokensFromLabel(rawSectorName), matchedRule: null };
}
