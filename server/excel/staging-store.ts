import type Database from 'better-sqlite3';
import type { ImportValidationReport, UserRole } from '../../src/types/bi.ts';
import type { EntityPeriodHistoryEntry } from './period-history.ts';

export interface ParsedSalesRow {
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

export interface StagedImportPayload {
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
  reps: Array<{
    repCode: string;
    repName: string;
    sectorName: string;
    supervisorName: string;
    monthlyTarget: number;
    repStatus?: string | null;
  }>;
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

export const STAGED_IMPORT_TTL_MS = 1000 * 60 * 30;
const stagedImportsFallback = new Map<string, StagedImportPayload>();

export function ensureStagedImportsTable(db: Database.Database): void {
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

export function pruneExpiredStages(db?: Database.Database): void {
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

export function saveStagedImport(db: Database.Database | undefined, payload: StagedImportPayload): void {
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

export function loadStagedImport(db: Database.Database, validationToken: string): StagedImportPayload | null {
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

export function deleteStagedImport(db: Database.Database, validationToken: string): void {
  stagedImportsFallback.delete(validationToken);
  try {
    ensureStagedImportsTable(db);
    db.prepare(`DELETE FROM staged_imports WHERE validation_token = ?`).run(validationToken);
  } catch {
    // Ignore cleanup errors after commit
  }
}
