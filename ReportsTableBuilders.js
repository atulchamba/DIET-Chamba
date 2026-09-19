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
/** Run this ONCE from the editor to start: backfills every Block's District-benchmark data, fully automatically (via a time-driven trigger), until done - no need to keep clicking Run. Already-done Blocks are skipped on a re-run - use resetDistrictRollupBackfill() below first if you want a full recompute (e.g. after a marking window closes). */
function startDistrictRollupBackfill() {
  ensureDistrictRollupBackfillTrigger_();
  backfillAllDistrictRollupsAutoResume();
}

/** Cancels an in-progress backfill (e.g. to stop early) - run this from the editor. Already-backfilled Blocks are unaffected; re-run startDistrictRollupBackfill() later to continue where it left off. */
function stopDistrictRollupBackfill() {
  removeDistrictRollupBackfillTrigger_();
  Logger.log('District rollup backfill trigger removed.');
}

/** Clears every Block's "done" flag/progress so the NEXT startDistrictRollupBackfill() run recomputes everything from scratch - run this from the editor when you want a full refresh rather than the incremental catch-up startDistrictRollupBackfill() does on its own. Does NOT clear the DistrictAverageRollup sheet's existing rows - they're simply overwritten in place as each Block is redone. */
function resetDistrictRollupBackfill() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { clearDistrictRollupBackfillDoneForBlock_(block); clearDistrictRollupBackfillProgress_(block); }); // GenerateDummyMarks.gs
  Logger.log('District rollup backfill flags cleared for all Blocks - run startDistrictRollupBackfill() to recompute.');
}

// ---- DISTRICT ROLLUP BACKFILL - one-Block-at-a-time wrappers (call backfillDistrictRollupOneBlock_, ReportsCode.js) ----
function backfillDistrictBanikhet()   { backfillDistrictRollupOneBlock_('BANIKHET'); }
function backfillDistrictBharmour()   { backfillDistrictRollupOneBlock_('BHARMOUR'); }
function backfillDistrictChamba()     { backfillDistrictRollupOneBlock_('CHAMBA'); }
function backfillDistrictChowari()    { backfillDistrictRollupOneBlock_('CHOWARI'); }
function backfillDistrictGarola()     { backfillDistrictRollupOneBlock_('GAROLA'); }
function backfillDistrictGehra()      { backfillDistrictRollupOneBlock_('GEHRA'); }
function backfillDistrictHardaspura() { backfillDistrictRollupOneBlock_('HARDASPURA'); }
function backfillDistrictKalhel()     { backfillDistrictRollupOneBlock_('KALHEL'); }
function backfillDistrictKiani()      { backfillDistrictRollupOneBlock_('KIANI'); }
function backfillDistrictMehla()      { backfillDistrictRollupOneBlock_('MEHLA'); }
function backfillDistrictPangi()      { backfillDistrictRollupOneBlock_('PANGI'); }
function backfillDistrictSalooni()    { backfillDistrictRollupOneBlock_('SALOONI'); }
function backfillDistrictSihunta()    { backfillDistrictRollupOneBlock_('SIHUNTA'); }
function backfillDistrictSundla()     { backfillDistrictRollupOneBlock_('SUNDLA'); }
function backfillDistrictTissa()      { backfillDistrictRollupOneBlock_('TISSA'); }

// ---- RICH ROLLUP BACKFILL - start/stop/reset (ReportsCode.js: backfillRichRollupOneBlock_, backfillRichRollupForBlock_) ----
/** Run this ONCE from the editor to start - see startDistrictRollupBackfill's matching comment above for the general pattern this mirrors. Already-done Blocks are skipped on a re-run - use resetRichRollupBackfill() first for a full recompute. */
function startRichRollupBackfill() {
  ensureRichRollupBackfillTrigger_();
  backfillAllRichRollupsAutoResume();
}

/** Cancels an in-progress backfill - run this from the editor. */
function stopRichRollupBackfill() {
  removeRichRollupBackfillTrigger_();
  Logger.log('[RICH ROLLUP] backfill trigger removed.');
}

/** Clears every Block's "done"/progress flags so the NEXT startRichRollupBackfill() recomputes everything from scratch - run this when you want a full refresh, or after DISTRICT_RICH_ROLLUP_SCHEMA_VERSION_ ever changes (this rollup, like MarksRollup, does NOT auto-detect a stale schema version on read - a manual reset is required, same known characteristic documented on resetMarksRollupBackfill above). Does NOT clear the sheet's existing rows - they're overwritten in place as each Block is redone. */
function resetRichRollupBackfill() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { clearRichRollupBackfillDoneForBlock_(block); clearRichRollupBackfillProgress_(block); }); // GenerateDummyMarks.gs
  Logger.log('[RICH ROLLUP] backfill flags cleared for all Blocks - run startRichRollupBackfill() to recompute.');
}

// ---- RICH ROLLUP BACKFILL - one-Block-at-a-time wrappers (call backfillRichRollupOneBlock_, ReportsCode.js) ----
function backfillRichRollupBanikhet()   { backfillRichRollupOneBlock_('BANIKHET'); }
function backfillRichRollupBharmour()   { backfillRichRollupOneBlock_('BHARMOUR'); }
function backfillRichRollupChamba()     { backfillRichRollupOneBlock_('CHAMBA'); }
function backfillRichRollupChowari()    { backfillRichRollupOneBlock_('CHOWARI'); }
function backfillRichRollupGarola()     { backfillRichRollupOneBlock_('GAROLA'); }
function backfillRichRollupGehra()      { backfillRichRollupOneBlock_('GEHRA'); }
function backfillRichRollupHardaspura() { backfillRichRollupOneBlock_('HARDASPURA'); }
function backfillRichRollupKalhel()     { backfillRichRollupOneBlock_('KALHEL'); }
function backfillRichRollupKiani()      { backfillRichRollupOneBlock_('KIANI'); }
function backfillRichRollupMehla()      { backfillRichRollupOneBlock_('MEHLA'); }
function backfillRichRollupPangi()      { backfillRichRollupOneBlock_('PANGI'); }
function backfillRichRollupSalooni()    { backfillRichRollupOneBlock_('SALOONI'); }
function backfillRichRollupSihunta()    { backfillRichRollupOneBlock_('SIHUNTA'); }
function backfillRichRollupSundla()     { backfillRichRollupOneBlock_('SUNDLA'); }
function backfillRichRollupTissa()      { backfillRichRollupOneBlock_('TISSA'); }

// ---- GRADE BAND CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildGradeBandConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildGradeBandConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely (see the comment above buildGradeBandConsolidatedTablesForBlock_ for why a new Subject/Exam no longer needs a re-run at all). */
function buildGradeBandTablesAllBlocks() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildGradeBandConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[GRADE BAND TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildGradeBandConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as backfillRichRollupBanikhet()/etc.
 */
function buildGradeBandTablesBanikhet()   { buildGradeBandConsolidatedTablesForBlock_('BANIKHET'); }
function buildGradeBandTablesBharmour()   { buildGradeBandConsolidatedTablesForBlock_('BHARMOUR'); }
function buildGradeBandTablesChamba()     { buildGradeBandConsolidatedTablesForBlock_('CHAMBA'); }
function buildGradeBandTablesChowari()    { buildGradeBandConsolidatedTablesForBlock_('CHOWARI'); }
function buildGradeBandTablesGarola()     { buildGradeBandConsolidatedTablesForBlock_('GAROLA'); }
function buildGradeBandTablesGehra()      { buildGradeBandConsolidatedTablesForBlock_('GEHRA'); }
function buildGradeBandTablesHardaspura() { buildGradeBandConsolidatedTablesForBlock_('HARDASPURA'); }
function buildGradeBandTablesKalhel()     { buildGradeBandConsolidatedTablesForBlock_('KALHEL'); }
function buildGradeBandTablesKiani()      { buildGradeBandConsolidatedTablesForBlock_('KIANI'); }
function buildGradeBandTablesMehla()      { buildGradeBandConsolidatedTablesForBlock_('MEHLA'); }
function buildGradeBandTablesPangi()      { buildGradeBandConsolidatedTablesForBlock_('PANGI'); }
function buildGradeBandTablesSalooni()    { buildGradeBandConsolidatedTablesForBlock_('SALOONI'); }
function buildGradeBandTablesSihunta()    { buildGradeBandConsolidatedTablesForBlock_('SIHUNTA'); }
function buildGradeBandTablesSundla()     { buildGradeBandConsolidatedTablesForBlock_('SUNDLA'); }
function buildGradeBandTablesTissa()      { buildGradeBandConsolidatedTablesForBlock_('TISSA'); }

// ---- SUBJECT AVERAGE CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildSubjectAvgConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildSubjectAvgConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildSubjectAvgTablesAllBlocks() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildSubjectAvgConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[SUBJECT AVG TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildSubjectAvgConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildSubjectAvgTablesBanikhet()   { buildSubjectAvgConsolidatedTablesForBlock_('BANIKHET'); }
function buildSubjectAvgTablesBharmour()   { buildSubjectAvgConsolidatedTablesForBlock_('BHARMOUR'); }
function buildSubjectAvgTablesChamba()     { buildSubjectAvgConsolidatedTablesForBlock_('CHAMBA'); }
function buildSubjectAvgTablesChowari()    { buildSubjectAvgConsolidatedTablesForBlock_('CHOWARI'); }
function buildSubjectAvgTablesGarola()     { buildSubjectAvgConsolidatedTablesForBlock_('GAROLA'); }
function buildSubjectAvgTablesGehra()      { buildSubjectAvgConsolidatedTablesForBlock_('GEHRA'); }
function buildSubjectAvgTablesHardaspura() { buildSubjectAvgConsolidatedTablesForBlock_('HARDASPURA'); }
function buildSubjectAvgTablesKalhel()     { buildSubjectAvgConsolidatedTablesForBlock_('KALHEL'); }
function buildSubjectAvgTablesKiani()      { buildSubjectAvgConsolidatedTablesForBlock_('KIANI'); }
function buildSubjectAvgTablesMehla()      { buildSubjectAvgConsolidatedTablesForBlock_('MEHLA'); }
function buildSubjectAvgTablesPangi()      { buildSubjectAvgConsolidatedTablesForBlock_('PANGI'); }
function buildSubjectAvgTablesSalooni()    { buildSubjectAvgConsolidatedTablesForBlock_('SALOONI'); }
function buildSubjectAvgTablesSihunta()    { buildSubjectAvgConsolidatedTablesForBlock_('SIHUNTA'); }
function buildSubjectAvgTablesSundla()     { buildSubjectAvgConsolidatedTablesForBlock_('SUNDLA'); }
function buildSubjectAvgTablesTissa()      { buildSubjectAvgConsolidatedTablesForBlock_('TISSA'); }

// ---- GRADE BAND BY CATEGORY/GENDER CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildGradeBandCrossConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildGradeBandCrossConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildGradeBandCrossTablesAllBlocks() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildGradeBandCrossConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[GRADE BAND CROSS TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildGradeBandCrossConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildGradeBandCrossTablesBanikhet()   { buildGradeBandCrossConsolidatedTablesForBlock_('BANIKHET'); }
function buildGradeBandCrossTablesBharmour()   { buildGradeBandCrossConsolidatedTablesForBlock_('BHARMOUR'); }
function buildGradeBandCrossTablesChamba()     { buildGradeBandCrossConsolidatedTablesForBlock_('CHAMBA'); }
function buildGradeBandCrossTablesChowari()    { buildGradeBandCrossConsolidatedTablesForBlock_('CHOWARI'); }
function buildGradeBandCrossTablesGarola()     { buildGradeBandCrossConsolidatedTablesForBlock_('GAROLA'); }
function buildGradeBandCrossTablesGehra()      { buildGradeBandCrossConsolidatedTablesForBlock_('GEHRA'); }
function buildGradeBandCrossTablesHardaspura() { buildGradeBandCrossConsolidatedTablesForBlock_('HARDASPURA'); }
function buildGradeBandCrossTablesKalhel()     { buildGradeBandCrossConsolidatedTablesForBlock_('KALHEL'); }
function buildGradeBandCrossTablesKiani()      { buildGradeBandCrossConsolidatedTablesForBlock_('KIANI'); }
function buildGradeBandCrossTablesMehla()      { buildGradeBandCrossConsolidatedTablesForBlock_('MEHLA'); }
function buildGradeBandCrossTablesPangi()      { buildGradeBandCrossConsolidatedTablesForBlock_('PANGI'); }
function buildGradeBandCrossTablesSalooni()    { buildGradeBandCrossConsolidatedTablesForBlock_('SALOONI'); }
function buildGradeBandCrossTablesSihunta()    { buildGradeBandCrossConsolidatedTablesForBlock_('SIHUNTA'); }
function buildGradeBandCrossTablesSundla()     { buildGradeBandCrossConsolidatedTablesForBlock_('SUNDLA'); }
function buildGradeBandCrossTablesTissa()      { buildGradeBandCrossConsolidatedTablesForBlock_('TISSA'); }

// ---- CLASS-WISE STRENGTH (APPEARED) CONSOLIDATED TABLES - all-Blocks + one-Block-at-a-time wrappers (call buildClassStrengthConsolidatedTablesForBlock_, ReportsCode.js) ----
/** Runs buildClassStrengthConsolidatedTablesForBlock_ for every Block - run this once from the editor to bootstrap every Block, and again only if a Class gains/loses its Marks sheet entirely. */
function buildClassStrengthTablesAllBlocks() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { buildClassStrengthConsolidatedTablesForBlock_(block); }); // GenerateDummyMarks.gs; this file, above
  Logger.log('[CLASS STRENGTH TABLES] every Block processed.');
}

/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - Apps Script's editor Run button
 * can't pass arguments to a function, so buildClassStrengthConsolidatedTablesForBlock_
 * (which takes one) can't be run directly from the dropdown - same
 * zero-argument-per-Block convention as buildGradeBandTablesBanikhet()/etc.
 */
function buildClassStrengthTablesBanikhet()   { buildClassStrengthConsolidatedTablesForBlock_('BANIKHET'); }
function buildClassStrengthTablesBharmour()   { buildClassStrengthConsolidatedTablesForBlock_('BHARMOUR'); }
function buildClassStrengthTablesChamba()     { buildClassStrengthConsolidatedTablesForBlock_('CHAMBA'); }
function buildClassStrengthTablesChowari()    { buildClassStrengthConsolidatedTablesForBlock_('CHOWARI'); }
function buildClassStrengthTablesGarola()     { buildClassStrengthConsolidatedTablesForBlock_('GAROLA'); }
function buildClassStrengthTablesGehra()      { buildClassStrengthConsolidatedTablesForBlock_('GEHRA'); }
function buildClassStrengthTablesHardaspura() { buildClassStrengthConsolidatedTablesForBlock_('HARDASPURA'); }
function buildClassStrengthTablesKalhel()     { buildClassStrengthConsolidatedTablesForBlock_('KALHEL'); }
function buildClassStrengthTablesKiani()      { buildClassStrengthConsolidatedTablesForBlock_('KIANI'); }
function buildClassStrengthTablesMehla()      { buildClassStrengthConsolidatedTablesForBlock_('MEHLA'); }
function buildClassStrengthTablesPangi()      { buildClassStrengthConsolidatedTablesForBlock_('PANGI'); }
function buildClassStrengthTablesSalooni()    { buildClassStrengthConsolidatedTablesForBlock_('SALOONI'); }
function buildClassStrengthTablesSihunta()    { buildClassStrengthConsolidatedTablesForBlock_('SIHUNTA'); }
function buildClassStrengthTablesSundla()     { buildClassStrengthConsolidatedTablesForBlock_('SUNDLA'); }
function buildClassStrengthTablesTissa()      { buildClassStrengthConsolidatedTablesForBlock_('TISSA'); }

// ---- ALL 4 CONSOLIDATED TABLE FAMILIES, ONE BLOCK AT A TIME - one-Block-at-a-time wrappers (call buildAllConsolidatedTablesForBlock_, ReportsCode.js) ----
/**
 * MANUAL, ONE-BLOCK-AT-A-TIME wrappers - same zero-argument-per-Block
 * convention as every other build*Tables<Block>() function above, just
 * covering all 4 table families in one run instead of one. Run all 15 of
 * these (one click each) to roll every table family out to every Block.
 */
function buildAllConsolidatedTablesBanikhet()   { buildAllConsolidatedTablesForBlock_('BANIKHET'); }
function buildAllConsolidatedTablesBharmour()   { buildAllConsolidatedTablesForBlock_('BHARMOUR'); }
function buildAllConsolidatedTablesChamba()     { buildAllConsolidatedTablesForBlock_('CHAMBA'); }
function buildAllConsolidatedTablesChowari()    { buildAllConsolidatedTablesForBlock_('CHOWARI'); }
function buildAllConsolidatedTablesGarola()     { buildAllConsolidatedTablesForBlock_('GAROLA'); }
function buildAllConsolidatedTablesGehra()      { buildAllConsolidatedTablesForBlock_('GEHRA'); }
function buildAllConsolidatedTablesHardaspura() { buildAllConsolidatedTablesForBlock_('HARDASPURA'); }
function buildAllConsolidatedTablesKalhel()     { buildAllConsolidatedTablesForBlock_('KALHEL'); }
function buildAllConsolidatedTablesKiani()      { buildAllConsolidatedTablesForBlock_('KIANI'); }
function buildAllConsolidatedTablesMehla()      { buildAllConsolidatedTablesForBlock_('MEHLA'); }
function buildAllConsolidatedTablesPangi()      { buildAllConsolidatedTablesForBlock_('PANGI'); }
function buildAllConsolidatedTablesSalooni()    { buildAllConsolidatedTablesForBlock_('SALOONI'); }
function buildAllConsolidatedTablesSihunta()    { buildAllConsolidatedTablesForBlock_('SIHUNTA'); }
function buildAllConsolidatedTablesSundla()     { buildAllConsolidatedTablesForBlock_('SUNDLA'); }
function buildAllConsolidatedTablesTissa()      { buildAllConsolidatedTablesForBlock_('TISSA'); }

// ---- MARKS ROLLUP (per-School-Class) BACKFILL - start/stop/reset + one-Block-at-a-time wrappers (call backfillMarksRollupForBlock_, ReportsCode.js) ----
/** Run this ONCE from the editor to start: backfills every Block's rollup data, fully automatically (via a time-driven trigger), until done - no need to keep clicking Run. Safe to run again later (e.g. after real data changes) - already-done Blocks are skipped, not recomputed, unless you clear their flags first (see the Script Properties ROLLUP_BACKFILL_DONE_* / stopMarksRollupBackfill below). */
function startMarksRollupBackfill() {
  ensureRollupBackfillTrigger_();
  backfillAllMarksRollupsAutoResume();
}

/** Cancels an in-progress backfill (e.g. to stop early) - run this from the editor. Already-backfilled Blocks/Schools are unaffected; re-run startMarksRollupBackfill() later to continue where it left off. */
function stopMarksRollupBackfill() {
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
function resetMarksRollupBackfill() {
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
function backfillRollupBanikhet()   { backfillMarksRollupForBlock_('BANIKHET', Date.now()); }
function backfillRollupBharmour()   { backfillMarksRollupForBlock_('BHARMOUR', Date.now()); }
function backfillRollupChamba()     { backfillMarksRollupForBlock_('CHAMBA', Date.now()); }
function backfillRollupChowari()    { backfillMarksRollupForBlock_('CHOWARI', Date.now()); }
function backfillRollupGarola()     { backfillMarksRollupForBlock_('GAROLA', Date.now()); }
function backfillRollupGehra()      { backfillMarksRollupForBlock_('GEHRA', Date.now()); }
function backfillRollupHardaspura() { backfillMarksRollupForBlock_('HARDASPURA', Date.now()); }
function backfillRollupKalhel()     { backfillMarksRollupForBlock_('KALHEL', Date.now()); }
function backfillRollupKiani()      { backfillMarksRollupForBlock_('KIANI', Date.now()); }
function backfillRollupMehla()      { backfillMarksRollupForBlock_('MEHLA', Date.now()); }
function backfillRollupPangi()      { backfillMarksRollupForBlock_('PANGI', Date.now()); }
function backfillRollupSalooni()    { backfillMarksRollupForBlock_('SALOONI', Date.now()); }
function backfillRollupSihunta()    { backfillMarksRollupForBlock_('SIHUNTA', Date.now()); }
function backfillRollupSundla()     { backfillMarksRollupForBlock_('SUNDLA', Date.now()); }
function backfillRollupTissa()      { backfillMarksRollupForBlock_('TISSA', Date.now()); }
