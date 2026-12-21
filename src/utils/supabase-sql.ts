import schemaSql from '../../supabase/schema.sql?raw';

/**
 * Single Source of Truth for the Supabase PostgreSQL base schema.
 * Inlined directly from `supabase/schema.sql` at build time by Vite `?raw`
 * with zero manual duplication and zero Node.js runtime dependencies.
 *
 * Apply subsequent idempotent migrations in order:
 * - `supabase/migrations/step1_and_step2_security.sql`
 * - `supabase/migrations/step3_supabase_auth_rls.sql`
 */
export const SUPABASE_SCHEMA_SQL: string = schemaSql;
