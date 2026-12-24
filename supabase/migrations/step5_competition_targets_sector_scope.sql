BEGIN;
DROP POLICY IF EXISTS "rls_insert" ON public.competition_targets;
DROP POLICY IF EXISTS "rls_update" ON public.competition_targets;
CREATE POLICY "rls_insert" ON public.competition_targets FOR INSERT TO authenticated
WITH CHECK (competition_id > 0 AND length(trim(participant_key)) > 0 AND (
  (SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor())
  AND split_part(participant_key,'::',1) IN ('REP','SUP','SEC_MGR')
  AND public.has_sector_access(split_part(participant_key,'::',2)))));
CREATE POLICY "rls_update" ON public.competition_targets FOR UPDATE TO authenticated
USING ((SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor())
  AND split_part(participant_key,'::',1) IN ('REP','SUP','SEC_MGR')
  AND public.has_sector_access(split_part(participant_key,'::',2))))
WITH CHECK (competition_id > 0 AND length(trim(participant_key)) > 0 AND (
  (SELECT public.is_app_admin()) OR ((SELECT public.is_target_editor())
  AND split_part(participant_key,'::',1) IN ('REP','SUP','SEC_MGR')
  AND public.has_sector_access(split_part(participant_key,'::',2)))));
COMMIT;
