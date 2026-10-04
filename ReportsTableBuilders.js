// ============================================================
// ReportsTableBuilders.js (2026-09-15) - manual, zero-argument, one-per-Block
// (or one-per-family) entry points for the consolidated sheet-formula
// tables and rollup backfills defined in ReportsCode.js. Split out of that
// file because Apps Script's editor Run button can't pass arguments to a
// function, so every Block needs its OWN thin wrapper - which meant
// ReportsCode.js had ~130 near-identically-named functions (one
// buildXTablesChamba()/backfillXChamba() per family) drowning out the
// actual logic when searching for a function by name. Apps Script merges
// every .gs/.js file into one global namespace, so moving these here
// changes nothing about how they run - it's a pure reorganization. The
// REAL, parameterized implementation each wrapper below calls into (the
// *ForBlock_/*OneBlock_ function, and the underlying formula-building
// logic) still lives in ReportsCode.js; only the mechanical per-Block/
// per-family dispatch shims live here.
// ============================================================


// ---- DISTRICT ROLLUP BACKFILL - start/stop/reset (ReportsCode.js: startDistrictRollupBackfill's trigger, backfillDistrictRollupOneBlock_, backfillDistrictRollupForBlock_) ----
/** Run this ONCE from the editor to start: backfills every Block's District-benchmark data, fully automatically (via a time-driven trigger) - no need to keep clicking Run. Since 2026-10-01 the trigger stays installed and redoes any Block whose marks changed (epoch-based "done" flag), so no routine re-run is needed; use stopDistrictRollupBackfill() to pause it. Up-to-date Blocks are skipped - use resetDistrictRollupBackfill() below first for a full recompute. */
function startDistrictRollupBackfill() { requireEditorContext_(); return startDistrictRollupBackfill_(); } // Utilities.js - editor/menu entry point; code calls startDistrictRollupBackfill_ directly
function startDistrictRollupBackfill_() {
  ensureDistrictRollupBackfillTrigger_();
  backfillAllDistrictRollupsAutoResume_();
}

/** Removes the trigger - pauses BOTH an in-progress backfill AND the ongoing keep-fresh loop (the District rollup then goes stale as marks change). Already-backfilled Blocks are unaffected; re-run startDistrictRollupBackfill() later to continue. */
function stopDistrictRollupBackfill() {
  requireEditorContext_();
  removeDistrictRollupBackfillTrigger_();
  Logger.log('District rollup backfill trigger removed.');
}

/** Clears every Block's "done" flag/progress so the NEXT startDistrictRollupBackfill() run recomputes everything from scratch - run this from the editor when you want a full refresh rather than the incremental catch-up startDistrictRollupBackfill() does on its own. Does NOT clear the DistrictAverageRollup sheet's existing rows - they're simply overwritten in place as each Block is redone. */
function resetDistrictRollupBackfill() { requireEditorContext_(); return resetDistrictRollupBackfill_(); } // Utilities.js - editor/menu entry point; code calls resetDistrictRollupBackfill_ directly
function resetDistrictRollupBackfill_() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { clearDistrictRollupBackfillDoneForBlock_(block); clearDistrictRollupBackfillProgress_(block); }); // GenerateDummyMarks.gs
  Logger.log('District rollup backfill flags cleared for all Blocks - run startDistrictRollupBackfill() to recompute.');
}

// ---- DISTRICT ROLLUP CLEANUP - drops the dead schema-v1 rows left behind by the rebuild (2026-09-30) ----
/**
 * Which DistrictAverageRollup rows are dead: anything that isn't a proper
 * current-schema row. Two kinds - (1) old schema-v1 rows, which have no
 * Version in column I, and (2) junk 'block'/'district' rows that
 * finalizeDistrictRollupBlockTotals_/finalizeDistrictRollupTotals_ (ReportsCode.js)
 * built out of those v1 rows while they were still in the sheet (they read
 * a subject name like "English" as the Class). A live row has Version ==
 * DISTRICT_ROLLUP_SCHEMA_VERSION_ AND a real Class (PP1-PP3 or 1-12).
 * (3) A 'school' row of a school closed by the 2026-09-30 merge (`closed`
 * = getMergedSchoolsMap_(), Utilities.js - empty until the merged-schools
 * filter is switched on) is dead too, or the block/district totals would
 * keep adding it in.
 */
function isLiveDistrictRollupRow_(r, closed) {
  if (closed) {
    const m = /^school_(\d+)_/.exec(String(r[0] || ''));
    if (m && closed[m[1]]) return false;
  }
  return Number(r[8]) === DISTRICT_ROLLUP_SCHEMA_VERSION_ && /^(PP[123]|[1-9]|1[0-2])$/.test(String(r[3] || '').trim());
}

/** Read-only: logs how many DistrictAverageRollup rows are live vs dead and shows a few dead ones. Run this first. */
function previewOldDistrictRollupRows() {
  requireEditorContext_();
  const sheet = getOrCreateDistrictRollupSheet_(); // ReportsCode.js
  const n = sheet.getLastRow() - 1;
  if (n < 1) { Logger.log('DistrictAverageRollup has no data rows.'); return; }
  const values = sheet.getRange(2, 1, n, DISTRICT_ROLLUP_HEADERS_.length).getValues();
  const closed = getMergedSchoolsMap_(); // Utilities.js
  const dead = values.filter(function (r) { return !isLiveDistrictRollupRow_(r, closed); });
  Logger.log('DistrictAverageRollup: ' + n + ' data rows - ' + (n - dead.length) + ' live, ' + dead.length + ' dead (would be deleted).');
  dead.slice(0, 5).forEach(function (r) { Logger.log('  dead example: ' + r[0] + ' | Class=' + r[3] + ' | Version=' + r[8]); });
}

/**
 * Deletes every dead row (see isLiveDistrictRollupRow_) from DistrictAverageRollup.
 * Refuses to run while the district backfill trigger exists: the backfill
 * keeps a key -> row-number index, and deleting rows would shift every row
 * number under it. Live rows are written back to the top FIRST (each only
 * moves up, from data already in memory), then the leftover tail is
 * deleted, so an interruption can't lose a live row. Run
 * previewOldDistrictRollupRows() first.
 */
function deleteOldDistrictRollupRows() {
  requireEditorContext_();
  const busy = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === DISTRICT_ROLLUP_BACKFILL_TRIGGER_FN_; }); // ReportsCode.js
  if (busy) throw new Error('The district rollup backfill is still running (its trigger exists) - wait until it finishes, then run this again.');
  const sheet = getOrCreateDistrictRollupSheet_(); // ReportsCode.js
  const lastRow = sheet.getLastRow();
  const n = lastRow - 1;
  if (n < 1) { Logger.log('DistrictAverageRollup has no data rows.'); return; }
  const width = DISTRICT_ROLLUP_HEADERS_.length;
  // Plain numbers first, so a leftover date-formatted SumMaxMarks cell can't come back as a Date and get written back as one.
  sheet.getRange(2, 7, n, 3).setNumberFormat('0.##');
  const values = sheet.getRange(2, 1, n, width).getValues();
  const closed = getMergedSchoolsMap_(); // Utilities.js
  const live = values.filter(function (r) { return isLiveDistrictRollupRow_(r, closed); });
  const removed = n - live.length;
  if (!removed) { Logger.log('Nothing to delete - all ' + n + ' rows are live.'); return; }
  if (!live.length) throw new Error('No live rows found at all - refusing to delete everything. Check that the district backfill finished.');
  sheet.getRange(2, 1, live.length, width).setValues(live);
  const firstDead = live.length + 2;
  sheet.getRange(firstDead, 1, lastRow - firstDead + 1, width).clearContent();
  const maxRows = sheet.getMaxRows();
  if (maxRows - firstDead + 1 > 0 && firstDead <= maxRows - 1) sheet.deleteRows(firstDead, maxRows - firstDead + 1); // always leaves the live rows + header
  bumpDistrictRollupEpoch_(); // ReportsCode.js - so getDistrictRollupData_'s cache reloads
  Logger.log('Deleted ' + removed + ' dead rows; ' + live.length + ' live rows remain.');
}

// ---- DISTRICT ROLLUP BACKFILL - one-Block-at-a-time wrappers (call backfillDistrictRollupOneBlock_, ReportsCode.js) ----
function backfillDistrictBanikhet()   { requireEditorContext_(); backfillDistrictRollupOneBlock_('BANIKHET'); }
function backfillDistrictBharmour()   { requireEditorContext_(); backfillDistrictRollupOneBlock_('BHARMOUR'); }
function backfillDistrictChamba()     { requireEditorContext_(); backfillDistrictRollupOneBlock_('CHAMBA'); }
function backfillDistrictChowari()    { requireEditorContext_(); backfillDistrictRollupOneBlock_('CHOWARI'); }
function backfillDistrictGarola()     { requireEditorContext_(); backfillDistrictRollupOneBlock_('GAROLA'); }
function backfillDistrictGehra()      { requireEditorContext_(); backfillDistrictRollupOneBlock_('GEHRA'); }
function backfillDistrictHardaspura() { requireEditorContext_(); backfillDistrictRollupOneBlock_('HARDASPURA'); }
function backfillDistrictKalhel()     { requireEditorContext_(); backfillDistrictRollupOneBlock_('KALHEL'); }
function backfillDistrictKiani()      { requireEditorContext_(); backfillDistrictRollupOneBlock_('KIANI'); }
function backfillDistrictMehla()      { requireEditorContext_(); backfillDistrictRollupOneBlock_('MEHLA'); }
function backfillDistrictPangi()      { requireEditorContext_(); backfillDistrictRollupOneBlock_('PANGI'); }
function backfillDistrictSalooni()    { requireEditorContext_(); backfillDistrictRollupOneBlock_('SALOONI'); }
function backfillDistrictSihunta()    { requireEditorContext_(); backfillDistrictRollupOneBlock_('SIHUNTA'); }
function backfillDistrictSundla()     { requireEditorContext_(); backfillDistrictRollupOneBlock_('SUNDLA'); }
function backfillDistrictTissa()      { requireEditorContext_(); backfillDistrictRollupOneBlock_('TISSA'); }

// ---- RICH ROLLUP BACKFILL - start/stop/reset (ReportsCode.js: backfillRichRollupOneBlock_, backfillRichRollupForBlock_) ----
/** Run this ONCE from the editor to start - see startDistrictRollupBackfill's matching comment above for the general pattern this mirrors. Already-done Blocks are skipped on a re-run - use resetRichRollupBackfill() first for a full recompute. */
function startRichRollupBackfill() {
  requireEditorContext_();
  ensureRichRollupBackfillTrigger_();
  backfillAllRichRollupsAutoResume_();
}

/** Cancels an in-progress backfill - run this from the editor. */
function stopRichRollupBackfill() {
  requireEditorContext_();
  removeRichRollupBackfillTrigger_();
  Logger.log('[RICH ROLLUP] backfill trigger removed.');
}

/** Clears every Block's "done"/progress flags so the NEXT startRichRollupBackfill() recomputes everything from scratch - run this when you want a full refresh, or after DISTRICT_RICH_ROLLUP_SCHEMA_VERSION_ ever changes (this rollup, like MarksRollup, does NOT auto-detect a stale schema version on read - a manual reset is required, same known characteristic documented on resetMarksRollupBackfill above). Does NOT clear the sheet's existing rows - they're overwritten in place as each Block is redone. */
function resetRichRollupBackfill() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { clearRichRollupBackfillDoneForBlock_(block); clearRichRollupBackfillProgress_(block); }); // GenerateDummyMarks.gs
  Logger.log('[RICH ROLLUP] backfill flags cleared for all Blocks - run startRichRollupBackfill() to recompute.');
}

// ---- RICH ROLLUP BACKFILL - one-Block-at-a-time wrappers (call backfillRichRollupOneBlock_, ReportsCode.js) ----
function backfillRichRollupBanikhet()   { requireEditorContext_(); backfillRichRollupOneBlock_('BANIKHET'); }
function backfillRichRollupBharmour()   { requireEditorContext_(); backfillRichRollupOneBlock_('BHARMOUR'); }
function backfillRichRollupChamba()     { requireEditorContext_(); backfillRichRollupOneBlock_('CHAMBA'); }
function backfillRichRollupChowari()    { requireEditorContext_(); backfillRichRollupOneBlock_('CHOWARI'); }
function backfillRichRollupGarola()     { requireEditorContext_(); backfillRichRollupOneBlock_('GAROLA'); }
function backfillRichRollupGehra()      { requireEditorContext_(); backfillRichRollupOneBlock_('GEHRA'); }
function backfillRichRollupHardaspura() { requireEditorContext_(); backfillRichRollupOneBlock_('HARDASPURA'); }
function backfillRichRollupKalhel()     { requireEditorContext_(); backfillRichRollupOneBlock_('KALHEL'); }
function backfillRichRollupKiani()      { requireEditorContext_(); backfillRichRollupOneBlock_('KIANI'); }
function backfillRichRollupMehla()      { requireEditorContext_(); backfillRichRollupOneBlock_('MEHLA'); }
function backfillRichRollupPangi()      { requireEditorContext_(); backfillRichRollupOneBlock_('PANGI'); }
function backfillRichRollupSalooni()    { requireEditorContext_(); backfillRichRollupOneBlock_('SALOONI'); }
function backfillRichRollupSihunta()    { requireEditorContext_(); backfillRichRollupOneBlock_('SIHUNTA'); }
function backfillRichRollupSundla()     { requireEditorContext_(); backfillRichRollupOneBlock_('SUNDLA'); }
function backfillRichRollupTissa()      { requireEditorContext_(); backfillRichRollupOneBlock_('TISSA'); }

// ---- GRADE BAND CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildGradeBandConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildGradeBandConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely (see the comment above buildGradeBandConsolidatedTablesForBlock_ for why a new Subject/Exam no longer needs a re-run at all). */
function buildGradeBandTablesAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildGradeBandConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[GRADE BAND TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildGradeBandConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as backfillRichRollupBanikhet()/etc.
 */
function buildGradeBandTablesBanikhet()   { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('BANIKHET'); }
function buildGradeBandTablesBharmour()   { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('BHARMOUR'); }
function buildGradeBandTablesChamba()     { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('CHAMBA'); }
function buildGradeBandTablesChowari()    { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('CHOWARI'); }
function buildGradeBandTablesGarola()     { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('GAROLA'); }
function buildGradeBandTablesGehra()      { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('GEHRA'); }
function buildGradeBandTablesHardaspura() { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('HARDASPURA'); }
function buildGradeBandTablesKalhel()     { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('KALHEL'); }
function buildGradeBandTablesKiani()      { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('KIANI'); }
function buildGradeBandTablesMehla()      { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('MEHLA'); }
function buildGradeBandTablesPangi()      { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('PANGI'); }
function buildGradeBandTablesSalooni()    { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('SALOONI'); }
function buildGradeBandTablesSihunta()    { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('SIHUNTA'); }
function buildGradeBandTablesSundla()     { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('SUNDLA'); }
function buildGradeBandTablesTissa()      { requireEditorContext_(); buildGradeBandConsolidatedTablesForBlock_('TISSA'); }

// ---- SUBJECT AVERAGE CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildSubjectAvgConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildSubjectAvgConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildSubjectAvgTablesAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildSubjectAvgConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[SUBJECT AVG TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildSubjectAvgConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildSubjectAvgTablesBanikhet()   { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('BANIKHET'); }
function buildSubjectAvgTablesBharmour()   { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('BHARMOUR'); }
function buildSubjectAvgTablesChamba()     { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('CHAMBA'); }
function buildSubjectAvgTablesChowari()    { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('CHOWARI'); }
function buildSubjectAvgTablesGarola()     { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('GAROLA'); }
function buildSubjectAvgTablesGehra()      { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('GEHRA'); }
function buildSubjectAvgTablesHardaspura() { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('HARDASPURA'); }
function buildSubjectAvgTablesKalhel()     { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('KALHEL'); }
function buildSubjectAvgTablesKiani()      { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('KIANI'); }
function buildSubjectAvgTablesMehla()      { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('MEHLA'); }
function buildSubjectAvgTablesPangi()      { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('PANGI'); }
function buildSubjectAvgTablesSalooni()    { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('SALOONI'); }
function buildSubjectAvgTablesSihunta()    { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('SIHUNTA'); }
function buildSubjectAvgTablesSundla()     { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('SUNDLA'); }
function buildSubjectAvgTablesTissa()      { requireEditorContext_(); buildSubjectAvgConsolidatedTablesForBlock_('TISSA'); }

// ---- GRADE BAND BY CATEGORY/GENDER CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildGradeBandCrossConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildGradeBandCrossConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildGradeBandCrossTablesAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildGradeBandCrossConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[GRADE BAND CROSS TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildGradeBandCrossConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildGradeBandCrossTablesBanikhet()   { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('BANIKHET'); }
function buildGradeBandCrossTablesBharmour()   { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('BHARMOUR'); }
function buildGradeBandCrossTablesChamba()     { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('CHAMBA'); }
function buildGradeBandCrossTablesChowari()    { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('CHOWARI'); }
function buildGradeBandCrossTablesGarola()     { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('GAROLA'); }
function buildGradeBandCrossTablesGehra()      { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('GEHRA'); }
function buildGradeBandCrossTablesHardaspura() { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('HARDASPURA'); }
function buildGradeBandCrossTablesKalhel()     { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('KALHEL'); }
function buildGradeBandCrossTablesKiani()      { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('KIANI'); }
function buildGradeBandCrossTablesMehla()      { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('MEHLA'); }
function buildGradeBandCrossTablesPangi()      { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('PANGI'); }
function buildGradeBandCrossTablesSalooni()    { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('SALOONI'); }
function buildGradeBandCrossTablesSihunta()    { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('SIHUNTA'); }
function buildGradeBandCrossTablesSundla()     { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('SUNDLA'); }
function buildGradeBandCrossTablesTissa()      { requireEditorContext_(); buildGradeBandCrossConsolidatedTablesForBlock_('TISSA'); }

// ---- CLASS-WISE STRENGTH (APPEARED) CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildClassStrengthConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildClassStrengthConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildClassStrengthTablesAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildClassStrengthConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[CLASS STRENGTH TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildClassStrengthConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildClassStrengthTablesBanikhet()   { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('BANIKHET'); }
function buildClassStrengthTablesBharmour()   { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('BHARMOUR'); }
function buildClassStrengthTablesChamba()     { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('CHAMBA'); }
function buildClassStrengthTablesChowari()    { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('CHOWARI'); }
function buildClassStrengthTablesGarola()     { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('GAROLA'); }
function buildClassStrengthTablesGehra()      { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('GEHRA'); }
function buildClassStrengthTablesHardaspura() { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('HARDASPURA'); }
function buildClassStrengthTablesKalhel()     { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('KALHEL'); }
function buildClassStrengthTablesKiani()      { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('KIANI'); }
function buildClassStrengthTablesMehla()      { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('MEHLA'); }
function buildClassStrengthTablesPangi()      { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('PANGI'); }
function buildClassStrengthTablesSalooni()    { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('SALOONI'); }
function buildClassStrengthTablesSihunta()    { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('SIHUNTA'); }
function buildClassStrengthTablesSundla()     { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('SUNDLA'); }
function buildClassStrengthTablesTissa()      { requireEditorContext_(); buildClassStrengthConsolidatedTablesForBlock_('TISSA'); }

// ---- ALL 4 CONSOLIDATED TABLE FAMILIES, ONE BLOCK AT A TIME - one-Block-at-a-time wrappers (call buildAllConsolidatedTablesForBlock_, ReportsCode.js) ----
/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - same zero-argument-per-Block
 * convention as every other build*Tables<Block>() function above, just
 * covering all 4 table families in one run instead of one. Run all 15 of
 * these (one click each) to roll every table family out to every Block.
 */
function buildAllConsolidatedTablesBanikhet()   { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('BANIKHET'); }
function buildAllConsolidatedTablesBharmour()   { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('BHARMOUR'); }
function buildAllConsolidatedTablesChamba()     { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('CHAMBA'); }
function buildAllConsolidatedTablesChowari()    { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('CHOWARI'); }
function buildAllConsolidatedTablesGarola()     { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('GAROLA'); }
function buildAllConsolidatedTablesGehra()      { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('GEHRA'); }
function buildAllConsolidatedTablesHardaspura() { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('HARDASPURA'); }
function buildAllConsolidatedTablesKalhel()     { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('KALHEL'); }
function buildAllConsolidatedTablesKiani()      { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('KIANI'); }
function buildAllConsolidatedTablesMehla()      { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('MEHLA'); }
function buildAllConsolidatedTablesPangi()      { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('PANGI'); }
function buildAllConsolidatedTablesSalooni()    { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('SALOONI'); }
function buildAllConsolidatedTablesSihunta()    { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('SIHUNTA'); }
function buildAllConsolidatedTablesSundla()     { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('SUNDLA'); }
function buildAllConsolidatedTablesTissa()      { requireEditorContext_(); buildAllConsolidatedTablesForBlock_('TISSA'); }

// ---- MARKS ROLLUP (per-School-Class) BACKFILL - start/stop/reset + one-Block-at-a-time wrappers (call backfillMarksRollupForBlock_, ReportsCode.js) ----
/** Run this ONCE from the editor to start: backfills every Block's rollup data, fully automatically (via a time-driven trigger), until done - no need to keep clicking Run. Safe to run again later (e.g. after real data changes) - already-done Blocks are skipped, not recomputed, unless you clear their flags first (see the Script Properties ROLLUP_BACKFILL_DONE_* / stopMarksRollupBackfill below). */
function startMarksRollupBackfill() { requireEditorContext_(); return startMarksRollupBackfill_(); } // Utilities.js - editor/menu entry point; code calls startMarksRollupBackfill_ directly
function startMarksRollupBackfill_() {
  ensureRollupBackfillTrigger_();
  backfillAllMarksRollupsAutoResume_();
}

/** Cancels an in-progress backfill (e.g. to stop early) - run this from the editor. Already-backfilled Blocks/Schools are unaffected; re-run startMarksRollupBackfill() later to continue where it left off. */
function stopMarksRollupBackfill() {
  requireEditorContext_();
  removeRollupBackfillTrigger_();
  Logger.log('Rollup backfill trigger removed.');
}

/**
 * Clears every Block's "done" flag/progress so the NEXT
 * startMarksRollupBackfill() run recomputes every row from scratch - run
 * this from the editor before re-running the backfill whenever
 * ROLLUP_SCHEMA_VERSION_ has been bumped (2026-09-10, found live: the
 * "done" flags this backfill sets are NOT schema-version-aware, so a
 * Block already marked done under an OLDER schema version stays marked
 * done forever, and startMarksRollupBackfill() would skip it entirely -
 * meaning its rows stay stuck at the old version, permanently falling
 * back to a live scan in readMarksRollupForClass_ - "stale schema
 * version" in the logs - until a real marks save happens to touch that
 * exact School+Class again). Does NOT clear the MarksRollup sheets
 * themselves - each row is simply overwritten in place with the current
 * schema version as its Block is redone.
 */
function resetMarksRollupBackfill() { requireEditorContext_(); return resetMarksRollupBackfill_(); } // Utilities.js - editor/menu entry point; code calls resetMarksRollupBackfill_ directly
function resetMarksRollupBackfill_() {
  const props = PropertiesService.getScriptProperties();
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { clearRollupBackfillProgress_(block); props.deleteProperty(rollupBackfillDoneKey_(block)); }); // GenerateDummyMarks.gs
  Logger.log('Marks rollup backfill flags cleared for all Blocks - run startMarksRollupBackfill() to recompute every row under the current schema version.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME alternative to the trigger above (2026-09-09,
 * requested after the dummy generator's own trigger caused enough
 * confusion that a simpler, fully manual path was worth having too) - no
 * trigger, no LockService, nothing running in the background. Select one
 * of these from the editor's function dropdown, click Run, watch it finish
 * (View > Executions for progress/timing), then run the next one. Each
 * call is itself still safely resumable if IT alone times out (same
 * getRollupBackfillProgress_/setRollupBackfillProgress_ per-School
 * progress tracking as the trigger path) - just click Run on the SAME
 * function again and it continues from the School it stopped at, instead
 * of starting that Block over. Do NOT run these while
 * startMarksRollupBackfill's trigger is also active (stopMarksRollupBackfill
 * first) - not because it's unsafe (both paths ultimately call the same
 * idempotent backfillMarksRollupForBlock_), just to avoid two things
 * working on the district at once and making progress harder to follow.
 */
function backfillRollupBanikhet()   { requireEditorContext_(); backfillMarksRollupForBlock_('BANIKHET', Date.now()); }
function backfillRollupBharmour()   { requireEditorContext_(); backfillMarksRollupForBlock_('BHARMOUR', Date.now()); }
function backfillRollupChamba()     { requireEditorContext_(); backfillMarksRollupForBlock_('CHAMBA', Date.now()); }
function backfillRollupChowari()    { requireEditorContext_(); backfillMarksRollupForBlock_('CHOWARI', Date.now()); }
function backfillRollupGarola()     { requireEditorContext_(); backfillMarksRollupForBlock_('GAROLA', Date.now()); }
function backfillRollupGehra()      { requireEditorContext_(); backfillMarksRollupForBlock_('GEHRA', Date.now()); }
function backfillRollupHardaspura() { requireEditorContext_(); backfillMarksRollupForBlock_('HARDASPURA', Date.now()); }
function backfillRollupKalhel()     { requireEditorContext_(); backfillMarksRollupForBlock_('KALHEL', Date.now()); }
function backfillRollupKiani()      { requireEditorContext_(); backfillMarksRollupForBlock_('KIANI', Date.now()); }
function backfillRollupMehla()      { requireEditorContext_(); backfillMarksRollupForBlock_('MEHLA', Date.now()); }
function backfillRollupPangi()      { requireEditorContext_(); backfillMarksRollupForBlock_('PANGI', Date.now()); }
function backfillRollupSalooni()    { requireEditorContext_(); backfillMarksRollupForBlock_('SALOONI', Date.now()); }
function backfillRollupSihunta()    { requireEditorContext_(); backfillMarksRollupForBlock_('SIHUNTA', Date.now()); }
function backfillRollupSundla()     { requireEditorContext_(); backfillMarksRollupForBlock_('SUNDLA', Date.now()); }
function backfillRollupTissa()      { requireEditorContext_(); backfillMarksRollupForBlock_('TISSA', Date.now()); }

/** Clears every "already done" flag of the consolidated tables for BANIKHET (2026-10-04) so the next buildGradeBandTablesBanikhet() / buildGradeBandCrossTablesBanikhet() rebuilds every table from scratch instead of skipping the ones flagged done. Needed after fixing the Marks column layout, which does not change the marks epoch. */
function resetConsolidatedTablesBuildBanikhet() { requireEditorContext_(); resetConsolidatedTablesBuildForBlock_('BANIKHET'); }
