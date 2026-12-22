import Database from 'better-sqlite3';
import fs from 'fs';
import path from 'path';
import {
  createDefaultDepartmentManagerRules,
  DEPARTMENT_MANAGER_RULES_KEY,
} from '../src/utils/dept-manager-rules.ts';

let dbInstance: Database.Database | null = null;

export function getDbPath(): string {
  const configured = process.env.SQLITE_DB_PATH?.trim();
  if (configured) {
    return path.resolve(process.cwd(), configured);
  }
  return path.resolve(process.cwd(), 'data', 'sales_bi.db');
}

export function initDatabase(customPath?: string): Database.Database {
  if (dbInstance && !customPath) {
    return dbInstance;
  }

  const dbPath = customPath ?? getDbPath();
  if (dbPath !== ':memory:') {
    const dir = path.dirname(dbPath);
    if (!fs.existsSync(dir)) {
      fs.mkdirSync(dir, { recursive: true });
    }
  }

  const db = new Database(dbPath);
  db.pragma('journal_mode = WAL');
  db.pragma('foreign_keys = ON');

  db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      full_name TEXT NOT NULL,
      email TEXT,
      role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
      allowed_sectors TEXT NOT NULL DEFAULT '[]',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS import_batches (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_uuid TEXT UNIQUE NOT NULL,
      filename TEXT NOT NULL,
      imported_by_id INTEGER REFERENCES users(id),
      imported_by_name TEXT NOT NULL,
      status TEXT NOT NULL CHECK(status IN ('active', 'archived')),
      vf05n_count INTEGER NOT NULL DEFAULT 0,
      vf05n_sales_total REAL NOT NULL DEFAULT 0,
      vf05n_net_sales_total REAL NOT NULL DEFAULT 0,
      vf05n_tax_total REAL NOT NULL DEFAULT 0,
      zsales_count INTEGER NOT NULL DEFAULT 0,
      zsales_sales_total REAL NOT NULL DEFAULT 0,
      zsales_net_sales_total REAL NOT NULL DEFAULT 0,
      zsales_tax_total REAL NOT NULL DEFAULT 0,
      unlinked_branch_count INTEGER NOT NULL DEFAULT 0,
      unlinked_sector_count INTEGER NOT NULL DEFAULT 0,
      has_category_targets_sheet INTEGER NOT NULL DEFAULT 0,
      validation_report TEXT NOT NULL DEFAULT '{}',
      created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS sectors (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      sector_code TEXT NOT NULL,
      sector_name TEXT NOT NULL,
      monthly_target REAL NOT NULL DEFAULT 0,
      is_original_sector INTEGER NOT NULL DEFAULT 1
    );

    CREATE TABLE IF NOT EXISTS sector_period_targets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      sector_name TEXT NOT NULL,
      period_key TEXT NOT NULL DEFAULT '',
      monthly_target REAL NOT NULL DEFAULT 0,
      UNIQUE(batch_id, sector_name, period_key)
    );

    CREATE TABLE IF NOT EXISTS departments_chains (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      chain_code TEXT NOT NULL,
      chain_name TEXT NOT NULL,
      department_name TEXT NOT NULL,
      sector_name TEXT NOT NULL,
      supervisor_name TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS branches (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      branch_code TEXT NOT NULL,
      branch_name TEXT NOT NULL,
      sector_name TEXT NOT NULL,
      branch_target REAL NOT NULL DEFAULT 0,
      chain_code TEXT,
      chain_name TEXT NOT NULL DEFAULT '',
      rep_code TEXT,
      rep_name TEXT NOT NULL DEFAULT '',
      supervisor_name TEXT NOT NULL DEFAULT '',
      period_key TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS sales_reps (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      rep_code TEXT NOT NULL,
      rep_name TEXT NOT NULL,
      sector_name TEXT,
      supervisor_name TEXT,
      monthly_target REAL NOT NULL DEFAULT 0,
      rep_status TEXT
    );

    CREATE TABLE IF NOT EXISTS items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      item_code TEXT NOT NULL,
      item_name TEXT NOT NULL,
      category_name TEXT,
      brand_name TEXT,
      unit_name TEXT,
      chains_category TEXT NOT NULL DEFAULT '',
      army_category TEXT NOT NULL DEFAULT '',
      top_retail_category TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS category_targets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      sector_name TEXT NOT NULL DEFAULT '',
      job_title TEXT NOT NULL,
      employee_code TEXT NOT NULL DEFAULT '',
      employee_name TEXT NOT NULL,
      category_name TEXT NOT NULL,
      target_value REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS competitions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      group1_label TEXT NOT NULL DEFAULT '',
      group2_label TEXT NOT NULL DEFAULT '',
      sector_group_labels TEXT NOT NULL DEFAULT '{}',
      created_by_id INTEGER REFERENCES users(id),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS competition_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      competition_id INTEGER NOT NULL REFERENCES competitions(id) ON DELETE CASCADE,
      sector TEXT NOT NULL DEFAULT '',
      item_code TEXT NOT NULL,
      item_name TEXT NOT NULL DEFAULT '',
      equivalent_factor REAL NOT NULL DEFAULT 1,
      item_group INTEGER NOT NULL DEFAULT 0,
      UNIQUE(competition_id, sector, item_code)
    );

    CREATE TABLE IF NOT EXISTS competition_targets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      competition_id INTEGER NOT NULL REFERENCES competitions(id) ON DELETE CASCADE,
      participant_key TEXT NOT NULL,
      target_qty REAL NOT NULL DEFAULT 0,
      industrial_target_qty REAL NOT NULL DEFAULT 0,
      commercial_target_qty REAL NOT NULL DEFAULT 0,
      UNIQUE(competition_id, participant_key)
    );

    CREATE TABLE IF NOT EXISTS item_category_targets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      target_key TEXT UNIQUE NOT NULL,
      sector_name TEXT NOT NULL,
      job_title TEXT NOT NULL,
      employee_name TEXT NOT NULL,
      category_name TEXT NOT NULL,
      period_key TEXT NOT NULL DEFAULT '',
      target_value REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS rep_manual_targets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      rep_code TEXT NOT NULL,
      period_key TEXT NOT NULL DEFAULT '',
      rep_name TEXT NOT NULL DEFAULT '',
      sector_name TEXT NOT NULL DEFAULT '',
      target_value REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL,
      UNIQUE(rep_code, period_key)
    );

    CREATE TABLE IF NOT EXISTS app_settings (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      setting_key TEXT UNIQUE NOT NULL,
      setting_value TEXT NOT NULL DEFAULT '',
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS sales_records (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      source_type TEXT NOT NULL CHECK(source_type IN ('VF05N', 'ZSALES')),
      doc_number TEXT,
      billing_date TEXT,
      payer_code TEXT,
      payer_name TEXT,
      sold_to_code TEXT,
      sold_to_name TEXT,
      item_code TEXT,
      item_name TEXT,
      rep_code TEXT,
      quantity REAL NOT NULL DEFAULT 0,
      sales_value REAL NOT NULL DEFAULT 0,
      net_sales_value REAL NOT NULL DEFAULT 0,
      tax_value REAL NOT NULL DEFAULT 0,
      resolved_sector TEXT,
      resolved_department TEXT,
      resolved_chain_name TEXT,
      resolved_branch_code TEXT,
      resolved_branch_name TEXT,
      resolved_rep_code TEXT,
      resolved_rep_name TEXT,
      resolved_item_name TEXT,
      is_return INTEGER NOT NULL DEFAULT 0,
      composite_key TEXT NOT NULL DEFAULT '',
      occurrence_index INTEGER NOT NULL DEFAULT 1,
      content_hash TEXT NOT NULL DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS runtime_error_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      kind TEXT NOT NULL DEFAULT 'runtime_error',
      tab_name TEXT NOT NULL DEFAULT '',
      message TEXT NOT NULL,
      stack TEXT NOT NULL DEFAULT '',
      source_url TEXT NOT NULL DEFAULT '',
      line_no INTEGER NOT NULL DEFAULT 0,
      col_no INTEGER NOT NULL DEFAULT 0,
      user_id INTEGER,
      username TEXT NOT NULL DEFAULT '',
      resolved INTEGER NOT NULL DEFAULT 0,
      ai_analysis TEXT NOT NULL DEFAULT '',
      occurred_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS audit_runs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      triggered_by_id INTEGER REFERENCES users(id),
      triggered_by_name TEXT NOT NULL DEFAULT '',
      health_score INTEGER NOT NULL DEFAULT 100,
      total_findings INTEGER NOT NULL DEFAULT 0,
      critical_count INTEGER NOT NULL DEFAULT 0,
      high_count INTEGER NOT NULL DEFAULT 0,
      medium_count INTEGER NOT NULL DEFAULT 0,
      low_count INTEGER NOT NULL DEFAULT 0,
      findings_json TEXT NOT NULL DEFAULT '[]',
      ai_summary TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS audit_fix_backups (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      finding_code TEXT NOT NULL,
      action_type TEXT NOT NULL,
      action_label TEXT NOT NULL,
      summary TEXT NOT NULL,
      snapshot_json TEXT NOT NULL,
      created_by_id INTEGER REFERENCES users(id),
      created_by_name TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL,
      restored_at TEXT
    );

    CREATE TABLE IF NOT EXISTS entity_period_sectors (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      batch_id INTEGER NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
      entity_type TEXT NOT NULL CHECK(entity_type IN ('chain', 'branch', 'rep')),
      entity_code TEXT NOT NULL,
      entity_name TEXT NOT NULL DEFAULT '',
      period_key TEXT NOT NULL DEFAULT '',
      effective_from TEXT NOT NULL DEFAULT '',
      effective_to TEXT NOT NULL DEFAULT '',
      sector_name TEXT NOT NULL DEFAULT '',
      department_name TEXT NOT NULL DEFAULT '',
      chain_code TEXT NOT NULL DEFAULT '',
      chain_name TEXT NOT NULL DEFAULT '',
      supervisor_name TEXT NOT NULL DEFAULT '',
      rep_code TEXT NOT NULL DEFAULT '',
      rep_name TEXT NOT NULL DEFAULT '',
      monthly_target REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS staged_imports (
      validation_token TEXT PRIMARY KEY,
      filename TEXT NOT NULL DEFAULT '',
      payload_json TEXT NOT NULL,
      created_at_ms INTEGER NOT NULL,
      expires_at_ms INTEGER NOT NULL
    );

    CREATE INDEX IF NOT EXISTS idx_sales_sector ON sales_records(batch_id, source_type, resolved_sector);
    CREATE INDEX IF NOT EXISTS idx_sales_branch ON sales_records(batch_id, source_type, resolved_branch_code);
    CREATE INDEX IF NOT EXISTS idx_sales_date ON sales_records(batch_id, source_type, billing_date);
    CREATE INDEX IF NOT EXISTS idx_branches_batch ON branches(batch_id, branch_code);
    CREATE INDEX IF NOT EXISTS idx_chains_batch ON departments_chains(batch_id, chain_code);
    CREATE INDEX IF NOT EXISTS idx_cat_targets_batch ON category_targets(batch_id, sector_name, job_title);
    CREATE INDEX IF NOT EXISTS idx_sector_period_targets_batch ON sector_period_targets(batch_id, period_key, sector_name);
    CREATE INDEX IF NOT EXISTS idx_entity_period_sectors_lookup ON entity_period_sectors(batch_id, entity_type, entity_code, period_key);
    CREATE INDEX IF NOT EXISTS idx_comp_targets_comp ON competition_targets(competition_id);
    CREATE INDEX IF NOT EXISTS idx_runtime_errors_resolved ON runtime_error_logs(resolved, occurred_at);
    CREATE INDEX IF NOT EXISTS idx_audit_runs_created ON audit_runs(created_at);
    CREATE INDEX IF NOT EXISTS idx_audit_backups_created ON audit_fix_backups(created_at);
    CREATE INDEX IF NOT EXISTS idx_staged_imports_expires ON staged_imports(expires_at_ms);
  `);

  db.prepare(
    `INSERT OR IGNORE INTO app_settings (setting_key, setting_value, updated_at) VALUES (?, ?, ?)`
  ).run(
    DEPARTMENT_MANAGER_RULES_KEY,
    JSON.stringify(createDefaultDepartmentManagerRules()),
    new Date().toISOString()
  );

  // Idempotent migration for existing SQLite databases missing supervisor_name on departments_chains
  const chainCols = db.prepare(`PRAGMA table_info(departments_chains)`).all() as Array<{ name: string }>;
  if (!chainCols.some((c) => c.name === 'supervisor_name')) {
    db.exec(`ALTER TABLE departments_chains ADD COLUMN supervisor_name TEXT NOT NULL DEFAULT ''`);
  }

  // Idempotent migration for existing SQLite databases missing chain_name / rep_name / supervisor_name on branches
  const branchCols = db.prepare(`PRAGMA table_info(branches)`).all() as Array<{ name: string }>;
  if (!branchCols.some((c) => c.name === 'chain_name')) {
    db.exec(`ALTER TABLE branches ADD COLUMN chain_name TEXT NOT NULL DEFAULT ''`);
  }
  if (!branchCols.some((c) => c.name === 'rep_name')) {
    db.exec(`ALTER TABLE branches ADD COLUMN rep_name TEXT NOT NULL DEFAULT ''`);
  }
  if (!branchCols.some((c) => c.name === 'supervisor_name')) {
    db.exec(`ALTER TABLE branches ADD COLUMN supervisor_name TEXT NOT NULL DEFAULT ''`);
  }
  if (!branchCols.some((c) => c.name === 'period_key')) {
    db.exec(`ALTER TABLE branches ADD COLUMN period_key TEXT NOT NULL DEFAULT ''`);
  }

  // Idempotent migration for existing SQLite databases missing monthly_target / rep_status on sales_reps
  const repCols = db.prepare(`PRAGMA table_info(sales_reps)`).all() as Array<{ name: string }>;
  if (!repCols.some((c) => c.name === 'monthly_target')) {
    db.exec(`ALTER TABLE sales_reps ADD COLUMN monthly_target REAL NOT NULL DEFAULT 0`);
  }
  if (!repCols.some((c) => c.name === 'rep_status')) {
    db.exec(`ALTER TABLE sales_reps ADD COLUMN rep_status TEXT`);
  }

  // Idempotent migration for existing SQLite databases missing sector classification columns on items
  const itemCols = db.prepare(`PRAGMA table_info(items)`).all() as Array<{ name: string }>;
  if (!itemCols.some((c) => c.name === 'chains_category')) {
    db.exec(`ALTER TABLE items ADD COLUMN chains_category TEXT NOT NULL DEFAULT ''`);
  }
  if (!itemCols.some((c) => c.name === 'army_category')) {
    db.exec(`ALTER TABLE items ADD COLUMN army_category TEXT NOT NULL DEFAULT ''`);
  }
  if (!itemCols.some((c) => c.name === 'top_retail_category')) {
    db.exec(`ALTER TABLE items ADD COLUMN top_retail_category TEXT NOT NULL DEFAULT ''`);
  }

  // Idempotent migration for has_category_targets_sheet and net sales totals on import_batches
  const batchCols = db.prepare(`PRAGMA table_info(import_batches)`).all() as Array<{ name: string }>;
  if (!batchCols.some((c) => c.name === 'has_category_targets_sheet')) {
    db.exec(`ALTER TABLE import_batches ADD COLUMN has_category_targets_sheet INTEGER NOT NULL DEFAULT 0`);
  }
  if (!batchCols.some((c) => c.name === 'vf05n_net_sales_total')) {
    db.exec(`ALTER TABLE import_batches ADD COLUMN vf05n_net_sales_total REAL NOT NULL DEFAULT 0`);
  }
  if (!batchCols.some((c) => c.name === 'zsales_net_sales_total')) {
    db.exec(`ALTER TABLE import_batches ADD COLUMN zsales_net_sales_total REAL NOT NULL DEFAULT 0`);
  }

  // Idempotent migration for net_sales_value and Delta Sync columns on sales_records
  const salesCols = db.prepare(`PRAGMA table_info(sales_records)`).all() as Array<{ name: string }>;
  if (!salesCols.some((c) => c.name === 'net_sales_value')) {
    db.exec(`ALTER TABLE sales_records ADD COLUMN net_sales_value REAL NOT NULL DEFAULT 0`);
  }
  if (!salesCols.some((c) => c.name === 'composite_key')) {
    db.exec(`ALTER TABLE sales_records ADD COLUMN composite_key TEXT NOT NULL DEFAULT ''`);
  }
  if (!salesCols.some((c) => c.name === 'occurrence_index')) {
    db.exec(`ALTER TABLE sales_records ADD COLUMN occurrence_index INTEGER NOT NULL DEFAULT 1`);
  }
  if (!salesCols.some((c) => c.name === 'content_hash')) {
    db.exec(`ALTER TABLE sales_records ADD COLUMN content_hash TEXT NOT NULL DEFAULT ''`);
  }
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_sales_billing_date ON sales_records(billing_date);
    CREATE INDEX IF NOT EXISTS idx_sales_identity ON sales_records(batch_id, composite_key, occurrence_index);
    CREATE UNIQUE INDEX IF NOT EXISTS uq_sales_batch_identity
      ON sales_records(batch_id, composite_key, occurrence_index)
      WHERE composite_key != '';
  `);

  // Idempotent migration for group1_label / group2_label / sector_group_labels on competitions
  const compCols = db.prepare(`PRAGMA table_info(competitions)`).all() as Array<{ name: string }>;
  if (!compCols.some((c) => c.name === 'group1_label')) {
    db.exec(`ALTER TABLE competitions ADD COLUMN group1_label TEXT NOT NULL DEFAULT ''`);
  }
  if (!compCols.some((c) => c.name === 'group2_label')) {
    db.exec(`ALTER TABLE competitions ADD COLUMN group2_label TEXT NOT NULL DEFAULT ''`);
  }
  if (!compCols.some((c) => c.name === 'sector_group_labels')) {
    db.exec(`ALTER TABLE competitions ADD COLUMN sector_group_labels TEXT NOT NULL DEFAULT '{}'`);
  }

  // Idempotent migration for industrial_target_qty / commercial_target_qty on competition_targets
  const compTargetCols = db.prepare(`PRAGMA table_info(competition_targets)`).all() as Array<{ name: string }>;
  if (!compTargetCols.some((c) => c.name === 'industrial_target_qty')) {
    db.exec(`ALTER TABLE competition_targets ADD COLUMN industrial_target_qty REAL NOT NULL DEFAULT 0`);
  }
  if (!compTargetCols.some((c) => c.name === 'commercial_target_qty')) {
    db.exec(`ALTER TABLE competition_targets ADD COLUMN commercial_target_qty REAL NOT NULL DEFAULT 0`);
  }

  // Idempotent migration: upgrade competition_items to include sector, item_group, and UNIQUE(competition_id, sector, item_code)
  const compItemCols = db.prepare(`PRAGMA table_info(competition_items)`).all() as Array<{ name: string }>;
  const hasCompItemSector = compItemCols.some((c) => c.name === 'sector');
  const hasCompItemGroup = compItemCols.some((c) => c.name === 'item_group');
  const compItemsSchemaRow = db
    .prepare(`SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'competition_items'`)
    .get() as { sql?: string } | undefined;
  const compItemsSchemaSql = compItemsSchemaRow?.sql ?? '';
  const hasPerSectorUnique = /UNIQUE\s*\(\s*competition_id\s*,\s*sector\s*,\s*item_code\s*\)/i.test(compItemsSchemaSql);
  if (compItemsSchemaSql && (!hasCompItemSector || !hasPerSectorUnique)) {
    db.pragma('foreign_keys = OFF');
    try {
      const migrateCompItems = db.transaction(() => {
        const sectorExpr = hasCompItemSector ? `COALESCE(trim(sector), '')` : `''`;
        const groupExpr = hasCompItemGroup ? `COALESCE(item_group, 0)` : `0`;
        db.exec(`
          CREATE TABLE competition_items_migrated (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            competition_id INTEGER NOT NULL REFERENCES competitions(id) ON DELETE CASCADE,
            sector TEXT NOT NULL DEFAULT '',
            item_code TEXT NOT NULL,
            item_name TEXT NOT NULL DEFAULT '',
            equivalent_factor REAL NOT NULL DEFAULT 1,
            item_group INTEGER NOT NULL DEFAULT 0,
            UNIQUE(competition_id, sector, item_code)
          );
          INSERT OR IGNORE INTO competition_items_migrated (
            id, competition_id, sector, item_code, item_name, equivalent_factor, item_group
          )
          SELECT
            id,
            competition_id,
            ${sectorExpr},
            item_code,
            COALESCE(item_name, ''),
            COALESCE(equivalent_factor, 1),
            ${groupExpr}
          FROM competition_items
          ORDER BY id DESC;
          DROP TABLE competition_items;
          ALTER TABLE competition_items_migrated RENAME TO competition_items;
        `);
      });
      migrateCompItems();
    } finally {
      db.pragma('foreign_keys = ON');
    }
  } else if (compItemsSchemaSql && !hasCompItemGroup) {
    db.exec(`ALTER TABLE competition_items ADD COLUMN item_group INTEGER NOT NULL DEFAULT 0`);
  }
  db.exec(`
    DROP INDEX IF EXISTS idx_sales_batch_source;
    DROP INDEX IF EXISTS idx_comp_items_comp;
    DROP INDEX IF EXISTS idx_comp_items_comp_sector;
    DROP INDEX IF EXISTS idx_item_cat_targets_key;
    DROP INDEX IF EXISTS idx_app_settings_key;
    DROP INDEX IF EXISTS idx_rep_manual_targets_code;
  `);

  // Idempotent migration: add period_key on item_category_targets
  const itemCatCols = db.prepare(`PRAGMA table_info(item_category_targets)`).all() as Array<{ name: string }>;
  if (!itemCatCols.some((c) => c.name === 'period_key')) {
    db.exec(`ALTER TABLE item_category_targets ADD COLUMN period_key TEXT NOT NULL DEFAULT ''`);
  }
  db.exec(`CREATE INDEX IF NOT EXISTS idx_item_cat_targets_period ON item_category_targets(period_key, target_key);`);

  // Idempotent migration: upgrade rep_manual_targets to include period_key and UNIQUE(rep_code, period_key)
  const repManualCols = db.prepare(`PRAGMA table_info(rep_manual_targets)`).all() as Array<{ name: string }>;
  const hasRepManualPeriod = repManualCols.some((c) => c.name === 'period_key');
  const repManualSchemaRow = db
    .prepare(`SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'rep_manual_targets'`)
    .get() as { sql?: string } | undefined;
  const repManualSchemaSql = repManualSchemaRow?.sql ?? '';
  const hasRepManualPeriodUnique = /UNIQUE\s*\(\s*rep_code\s*,\s*period_key\s*\)/i.test(repManualSchemaSql);
  if (repManualSchemaSql && (!hasRepManualPeriod || !hasRepManualPeriodUnique)) {
    const migrateRepManual = db.transaction(() => {
      const periodExpr = hasRepManualPeriod ? `COALESCE(trim(period_key), '')` : `''`;
      db.exec(`
        CREATE TABLE rep_manual_targets_migrated (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          rep_code TEXT NOT NULL,
          period_key TEXT NOT NULL DEFAULT '',
          rep_name TEXT NOT NULL DEFAULT '',
          sector_name TEXT NOT NULL DEFAULT '',
          target_value REAL NOT NULL DEFAULT 0,
          updated_at TEXT NOT NULL,
          UNIQUE(rep_code, period_key)
        );
        INSERT OR IGNORE INTO rep_manual_targets_migrated (
          id, rep_code, period_key, rep_name, sector_name, target_value, updated_at
        )
        SELECT
          id,
          rep_code,
          ${periodExpr},
          COALESCE(rep_name, ''),
          COALESCE(sector_name, ''),
          COALESCE(target_value, 0),
          updated_at
        FROM rep_manual_targets
        ORDER BY id DESC;
        DROP TABLE rep_manual_targets;
        ALTER TABLE rep_manual_targets_migrated RENAME TO rep_manual_targets;
      `);
    });
    migrateRepManual();
  }

  // Idempotent migration: upgrade users table CHECK constraint to ('admin', 'sector_manager', 'standard_user')
  const usersSchemaRow = db
    .prepare(`SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'users'`)
    .get() as { sql?: string } | undefined;
  const usersSchemaSql = usersSchemaRow?.sql ?? '';
  if (
    usersSchemaSql &&
    (!usersSchemaSql.includes("'sector_manager'") || !usersSchemaSql.includes("'standard_user'"))
  ) {
    db.pragma('foreign_keys = OFF');
    try {
      const migrateUsers = db.transaction(() => {
        db.exec(`
          CREATE TABLE users_migrated (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            full_name TEXT NOT NULL,
            email TEXT,
            role TEXT NOT NULL CHECK(role IN ('admin', 'sector_manager', 'standard_user')),
            allowed_sectors TEXT NOT NULL DEFAULT '[]',
            password_hash TEXT NOT NULL,
            must_change_password INTEGER NOT NULL DEFAULT 0,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
          );
          INSERT INTO users_migrated (
            id, username, full_name, email, role, allowed_sectors,
            password_hash, must_change_password, is_active, created_at
          )
          SELECT
            id,
            username,
            full_name,
            email,
            CASE
              WHEN role = 'admin' THEN 'admin'
              WHEN role = 'sector_manager' THEN 'sector_manager'
              ELSE 'standard_user'
            END,
            allowed_sectors,
            password_hash,
            must_change_password,
            is_active,
            created_at
          FROM users;
          DROP TABLE users;
          ALTER TABLE users_migrated RENAME TO users;
        `);
      });
      migrateUsers();
    } finally {
      db.pragma('foreign_keys = ON');
    }
  }

  if (!customPath) {
    dbInstance = db;
  }
  return db;
}

export function getDb(): Database.Database {
  if (!dbInstance) {
    return initDatabase();
  }
  return dbInstance;
}
