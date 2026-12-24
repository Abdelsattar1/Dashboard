import type Database from 'better-sqlite3';
import type {
  ImportBatchHistoryItem,
  ImportValidationReport,
} from '../../src/types/bi.ts';
import {
  ORIGINAL_SECTORS,
  canonicalCompareCode,
  canonicalizeSectorName,
  extractMonthKey,
  normalizeArabic,
  normalizeCode,
} from './sheet-utils.ts';
import {
  createPeriodHistoryIndex,
  loadEntityPeriodIndex,
  type EntityPeriodHistoryEntry,
} from './period-history.ts';
import {
  buildSalesCompositeKey,
  buildSalesContentHash,
} from './delta-hash.ts';
import {
  deleteStagedImport,
  loadStagedImport,
  type ParsedSalesRow,
  type StagedImportPayload,
} from './staging-store.ts';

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
        .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status FROM sales_reps WHERE batch_id = ? ORDER BY id ASC`)
        .all(prevBatch.id) as Array<{
        rep_code: string;
        rep_name: string;
        sector_name: string | null;
        supervisor_name: string | null;
        monthly_target: number;
        rep_status: string | null;
      }>;
      for (const r of prevReps) {
        const key = normalizeCode(r.rep_code);
        if (!key) continue;
        const canonKey = canonicalCompareCode(key) || key;
        mergedRepsMap.set(canonKey, {
          repCode: key,
          repName: r.rep_name,
          sectorName: r.sector_name ? canonicalizeSectorName(r.sector_name) : '',
          supervisorName: r.supervisor_name || '',
          monthlyTarget: r.monthly_target,
          repStatus: r.rep_status ?? null,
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
      const canonKey = canonicalCompareCode(key) || key;
      mergedRepsMap.set(canonKey, { ...r, repCode: key });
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
        .prepare(`SELECT rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status FROM sales_reps WHERE batch_id = ?`)
        .all(prevBatch.id) as Array<{
        rep_code: string;
        rep_name: string;
        sector_name: string | null;
        supervisor_name: string | null;
        monthly_target: number;
        rep_status: string | null;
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
        ? mergedRepsMap.get(canonicalCompareCode(effectiveRepCode) || effectiveRepCode) ??
          repTrimmedLookup.get(canonicalCompareCode(effectiveRepCode))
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
      `INSERT INTO sales_reps (batch_id, rep_code, rep_name, sector_name, supervisor_name, monthly_target, rep_status) VALUES (?, ?, ?, ?, ?, ?, ?)`
    );
    for (const r of mergedReps) {
      insertRep.run(
        batchId,
        r.repCode,
        r.repName,
        r.sectorName,
        r.supervisorName,
        r.monthlyTarget,
        r.repStatus === undefined ? null : r.repStatus
      );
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
