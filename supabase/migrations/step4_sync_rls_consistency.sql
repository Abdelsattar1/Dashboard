-- =========================================================================
-- Idempotent Migration: Step 4 — RLS Consistency & Lockdown Reconciliation
-- Safe to re-run multiple times in Supabase Dashboard -> SQL Editor
-- Execution order:
--   1. supabase/schema.sql (for fresh projects)
--   2. supabase/migrations/step1_and_step2_security.sql
--   3. supabase/migrations/step3_supabase_auth_rls.sql
--   4. supabase/migrations/step4_sync_rls_consistency.sql (this file)
--
-- Guarantees that app_users & staged_imports stay service_role_only,
-- zero anon access exists anywhere, replace_competition_items is locked down,
-- and all 19 business tables enforce strict InitPlan role/sector-scoped RLS
-- aligned 100% with supabase/schema.sql and step3_supabase_auth_rls.sql.
-- Does NOT hardcode any admin UID or sector names.
-- =========================================================================

-- 1. Ensure service_role_only policy & zero anon/authenticated grants on sensitive tables
DO $$
DECLARE
  sensitive_tbl TEXT;
BEGIN
  FOREACH sensitive_tbl IN ARRAY ARRAY['app_users', 'staged_imports'] LOOP
    IF to_regclass('public.' || sensitive_tbl) IS NOT NULL THEN
      EXECUTE format('ALTER TABLE public.%I ENABLE ROW LEVEL SECURITY;', sensitive_tbl);
      EXECUTE format('REVOKE ALL PRIVILEGES ON public.%I FROM anon, authenticated;', sensitive_tbl);
      EXECUTE format('GRANT SELECT, INSERT, UPDATE, DELETE ON public.%I TO service_role;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "allow_app_access" ON public.%I;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_read" ON public.%I;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_insert" ON public.%I;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_update" ON public.%I;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_delete" ON public.%I;', sensitive_tbl);
      EXECUTE format('DROP POLICY IF EXISTS "service_role_only" ON public.%I;', sensitive_tbl);
      EXECUTE format(
        'CREATE POLICY "service_role_only" ON public.%I FOR ALL TO service_role USING (true) WITH CHECK (true);',
        sensitive_tbl
      );
    END IF;
  END LOOP;
END $$;

-- 2. Verify required security-definer helpers exist before reinstalling strict RLS
DO $$
BEGIN
  IF to_regclass('public.user_profiles') IS NULL
    OR to_regprocedure('public.is_app_admin()') IS NULL
    OR to_regprocedure('public.is_active_app_user()') IS NULL
    OR to_regprocedure('public.is_target_editor()') IS NULL
    OR to_regprocedure('public.has_sector_access(text)') IS NULL
    OR to_regprocedure('public.current_user_allowed_sectors()') IS NULL THEN
    RAISE EXCEPTION 'Run step3_supabase_auth_rls.sql (or updated supabase/schema.sql) before step4_sync_rls_consistency.sql';
  END IF;
END $$;

-- 3. Schema & RPC privileges lockdown
REVOKE USAGE ON SCHEMA public FROM anon;
GRANT USAGE ON SCHEMA public TO authenticated, service_role;
GRANT USAGE, SELECT ON ALL SEQUENCES IN SCHEMA public TO authenticated, service_role;

DO $$
BEGIN
  IF to_regprocedure('public.replace_competition_items(bigint,text,jsonb)') IS NOT NULL THEN
    REVOKE EXECUTE ON FUNCTION public.replace_competition_items(BIGINT, TEXT, JSONB) FROM PUBLIC, anon;
    GRANT EXECUTE ON FUNCTION public.replace_competition_items(BIGINT, TEXT, JSONB) TO authenticated, service_role;
  END IF;
END $$;

-- 4. Reconcile user_profiles RLS
ALTER TABLE public.user_profiles ENABLE ROW LEVEL SECURITY;
REVOKE ALL PRIVILEGES ON public.user_profiles FROM anon, authenticated;
GRANT SELECT ON public.user_profiles TO authenticated;
GRANT SELECT, INSERT, UPDATE, DELETE ON public.user_profiles TO service_role;

DROP POLICY IF EXISTS "user_profiles_select_self_or_admin" ON public.user_profiles;
DROP POLICY IF EXISTS "user_profiles_admin_update" ON public.user_profiles;
DROP POLICY IF EXISTS "user_profiles_service_role_all" ON public.user_profiles;

CREATE POLICY "user_profiles_select_self_or_admin"
  ON public.user_profiles FOR SELECT TO authenticated
  USING (auth_uid = (SELECT auth.uid()) OR (SELECT public.is_app_admin()));

CREATE POLICY "user_profiles_admin_update"
  ON public.user_profiles FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin()))
  WITH CHECK ((SELECT public.is_app_admin()));

CREATE POLICY "user_profiles_service_role_all"
  ON public.user_profiles FOR ALL TO service_role
  USING (true) WITH CHECK (true);

-- 5. Reset & reconcile all 19 business tables to InitPlan role/sector-scoped RLS
DO $$
DECLARE
  tbl TEXT;
BEGIN
  FOREACH tbl IN ARRAY ARRAY[
    'import_batches', 'sectors', 'sector_period_targets', 'departments_chains', 'branches',
    'sales_reps', 'items', 'category_targets', 'entity_period_sectors', 'sales_records',
    'item_category_targets', 'rep_manual_targets', 'app_settings',
    'competitions', 'competition_items', 'competition_targets',
    'runtime_error_logs', 'audit_runs', 'audit_fix_backups'
  ] LOOP
    IF to_regclass('public.' || tbl) IS NOT NULL THEN
      EXECUTE format('ALTER TABLE public.%I ENABLE ROW LEVEL SECURITY;', tbl);
      EXECUTE format('REVOKE ALL PRIVILEGES ON public.%I FROM anon;', tbl);
      EXECUTE format('GRANT SELECT, INSERT, UPDATE, DELETE ON public.%I TO authenticated, service_role;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "allow_app_access" ON public.%I;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_read" ON public.%I;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_insert" ON public.%I;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_update" ON public.%I;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "rls_delete" ON public.%I;', tbl);
      EXECUTE format('DROP POLICY IF EXISTS "service_role_only" ON public.%I;', tbl);
    END IF;
  END LOOP;
END $$;

DO $$
BEGIN
  IF to_regclass('public.sales_records') IS NOT NULL THEN
    CREATE INDEX IF NOT EXISTS idx_sales_records_batch_id_id ON public.sales_records (batch_id, id);
    CREATE INDEX IF NOT EXISTS idx_sales_records_resolved_sector ON public.sales_records (resolved_sector);
  END IF;
END $$;

CREATE POLICY "rls_read" ON public.import_batches FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.import_batches FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(batch_uuid)) > 0 AND status IN ('active', 'archived'));
CREATE POLICY "rls_update" ON public.import_batches FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(batch_uuid)) > 0 AND status IN ('active', 'archived'));
CREATE POLICY "rls_delete" ON public.import_batches FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.sectors FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.sectors FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(sector_name)) > 0);
CREATE POLICY "rls_update" ON public.sectors FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(sector_name)) > 0);
CREATE POLICY "rls_delete" ON public.sectors FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.sector_period_targets FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.sector_period_targets FOR INSERT TO authenticated
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND batch_id > 0 AND length(trim(sector_name)) > 0);
CREATE POLICY "rls_update" ON public.sector_period_targets FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name)))
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND batch_id > 0 AND length(trim(sector_name)) > 0);
CREATE POLICY "rls_delete" ON public.sector_period_targets FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.departments_chains FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.departments_chains FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(chain_code)) > 0);
CREATE POLICY "rls_update" ON public.departments_chains FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(chain_code)) > 0);
CREATE POLICY "rls_delete" ON public.departments_chains FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.branches FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.branches FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(branch_code)) > 0);
CREATE POLICY "rls_update" ON public.branches FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(branch_code)) > 0);
CREATE POLICY "rls_delete" ON public.branches FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.sales_reps FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.sales_reps FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(rep_code)) > 0);
CREATE POLICY "rls_update" ON public.sales_reps FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(rep_code)) > 0);
CREATE POLICY "rls_delete" ON public.sales_reps FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.items FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.items FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(item_code)) > 0);
CREATE POLICY "rls_update" ON public.items FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(item_code)) > 0);
CREATE POLICY "rls_delete" ON public.items FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.category_targets FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.category_targets FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(category_name)) > 0);
CREATE POLICY "rls_update" ON public.category_targets FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND length(trim(category_name)) > 0);
CREATE POLICY "rls_delete" ON public.category_targets FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.entity_period_sectors FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.entity_period_sectors FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND entity_type IN ('chain', 'branch', 'rep') AND length(trim(entity_code)) > 0);
CREATE POLICY "rls_update" ON public.entity_period_sectors FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND entity_type IN ('chain', 'branch', 'rep') AND length(trim(entity_code)) > 0);
CREATE POLICY "rls_delete" ON public.entity_period_sectors FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.sales_records FOR SELECT TO authenticated
  USING (
    (SELECT public.is_app_admin())
    OR (
      (SELECT public.is_active_app_user())
      AND resolved_sector IS NOT NULL
      AND trim(resolved_sector) <> ''
      AND (
        (SELECT public.current_user_allowed_sectors()) ? trim(resolved_sector)
        OR (SELECT public.current_user_allowed_sectors()) ? 'ALL'
        OR (SELECT public.current_user_allowed_sectors()) ? 'الكل'
      )
    )
  );
CREATE POLICY "rls_insert" ON public.sales_records FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND source_type IN ('VF05N', 'ZSALES'));
CREATE POLICY "rls_update" ON public.sales_records FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND batch_id > 0 AND source_type IN ('VF05N', 'ZSALES'));
CREATE POLICY "rls_delete" ON public.sales_records FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.item_category_targets FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.item_category_targets FOR INSERT TO authenticated
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND length(trim(target_key)) > 0 AND target_value >= 0);
CREATE POLICY "rls_update" ON public.item_category_targets FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name)))
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND length(trim(target_key)) > 0 AND target_value >= 0);
CREATE POLICY "rls_delete" ON public.item_category_targets FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.rep_manual_targets FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()) OR public.has_sector_access(sector_name));
CREATE POLICY "rls_insert" ON public.rep_manual_targets FOR INSERT TO authenticated
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND length(trim(rep_code)) > 0 AND target_value >= 0);
CREATE POLICY "rls_update" ON public.rep_manual_targets FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name)))
  WITH CHECK (((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor()) AND public.has_sector_access(sector_name))) AND length(trim(rep_code)) > 0 AND target_value >= 0);
CREATE POLICY "rls_delete" ON public.rep_manual_targets FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.app_settings FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.app_settings FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_target_editor()) AND length(trim(setting_key)) > 0);
CREATE POLICY "rls_update" ON public.app_settings FOR UPDATE TO authenticated
  USING ((SELECT public.is_target_editor())) WITH CHECK ((SELECT public.is_target_editor()) AND length(trim(setting_key)) > 0);
CREATE POLICY "rls_delete" ON public.app_settings FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.competitions FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.competitions FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(name)) > 0);
CREATE POLICY "rls_update" ON public.competitions FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(name)) > 0);
CREATE POLICY "rls_delete" ON public.competitions FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.competition_items FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.competition_items FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND competition_id > 0 AND length(trim(item_code)) > 0);
CREATE POLICY "rls_update" ON public.competition_items FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND competition_id > 0 AND length(trim(item_code)) > 0);
CREATE POLICY "rls_delete" ON public.competition_items FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.competition_targets FOR SELECT TO authenticated
  USING ((SELECT public.is_active_app_user()));
CREATE POLICY "rls_insert" ON public.competition_targets FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_target_editor()) AND competition_id > 0 AND length(trim(participant_key)) > 0);
CREATE POLICY "rls_update" ON public.competition_targets FOR UPDATE TO authenticated
  USING ((SELECT public.is_target_editor())) WITH CHECK ((SELECT public.is_target_editor()) AND competition_id > 0 AND length(trim(participant_key)) > 0);
CREATE POLICY "rls_delete" ON public.competition_targets FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.runtime_error_logs FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()));
CREATE POLICY "rls_insert" ON public.runtime_error_logs FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_active_app_user()) AND length(trim(message)) > 0);
CREATE POLICY "rls_update" ON public.runtime_error_logs FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(message)) > 0);
CREATE POLICY "rls_delete" ON public.runtime_error_logs FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.audit_runs FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()));
CREATE POLICY "rls_insert" ON public.audit_runs FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND health_score >= 0);
CREATE POLICY "rls_update" ON public.audit_runs FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND health_score >= 0);
CREATE POLICY "rls_delete" ON public.audit_runs FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

CREATE POLICY "rls_read" ON public.audit_fix_backups FOR SELECT TO authenticated
  USING ((SELECT public.is_app_admin()));
CREATE POLICY "rls_insert" ON public.audit_fix_backups FOR INSERT TO authenticated
  WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(finding_code)) > 0);
CREATE POLICY "rls_update" ON public.audit_fix_backups FOR UPDATE TO authenticated
  USING ((SELECT public.is_app_admin())) WITH CHECK ((SELECT public.is_app_admin()) AND length(trim(finding_code)) > 0);
CREATE POLICY "rls_delete" ON public.audit_fix_backups FOR DELETE TO authenticated
  USING ((SELECT public.is_app_admin()));

NOTIFY pgrst, 'reload schema';
