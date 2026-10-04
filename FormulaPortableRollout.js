/**
 * ============================================================
 * ROLL OUT THE PORTABLE "Grade…" TABLES TO ALL BLOCKS (FormulaPortableRollout.js) - 2026-10-04
 * ============================================================
 * The portable tables (FormulaPortable.js) were proven identical to the script-built tables on a copy of BANIKHET. This file puts them in every
 * Block's own spreadsheet, under these names (the script-built GradeBand… value tables are not touched):
 *     GradeHelper, GradeByCluster, GradeByBlock, GradeGenderByBlock, GradeCategoryByBlock, GradeGenderByCluster, GradeCategoryByCluster
 * and then removes the old column-letter formula sheets (GradeBand…F, GradeBandHelperF, GradeBandHelper2F). SubjectsRef / ExamsRef stay (the new
 * tables use them for their Subject / Exam labels).
 *
 *   startPortableRolloutAllBlocks()   - run ONCE (this file). Builds Block after Block, by itself, every 10 minutes, until all 15 are done; pauses the
 *                                       script-built tables' rebuild loop meanwhile and switches it back on at the end. Run it again to resume.
 *   rolloutPortableTablesBanikhet() / ...Chamba() / ...  - one Block only (same machinery)
 *   showPortableRolloutStatus()       - what is done / in progress / failed
 *   stopPortableRollout()             - stop now; progress is kept
 * Per Block: check the Marks headers are not damaged -> build the helper + six tables (resumable) -> delete the old formula sheets -> remember the
 * Block's structure so the nightly refresh (FormulaRefresh.js) does not rebuild it needlessly.
 * Log lines start with "[PORTABLE ROLLOUT ...]".
 *
 * The nightly refresh also keeps these tables current: a changed structure rebuilds the Block; otherwise it compares the number of rows each table
 * should have (rows exist only for combinations with at least one counted student) with what the table has, and rebuilds the rows when they differ
 * (portableRowsUpToDate_ below).
 * ============================================================
 */

const PORTABLE_ROLLOUT_STATE_PROP_ = 'FT_PORTABLE_ROLLOUT';
const PORTABLE_ROLLOUT_TRIGGER_FN_ = 'portableRolloutAutoResume';
const PORTABLE_ROLLOUT_LOCK_KEY_ = 'PORTABLE_ROLLOUT_LOCK';
const PORTABLE_ROLLOUT_MAX_FAILS_ = 3;
const PORTABLE_ROLLOUT_INTERVAL_MIN_ = 10;
const PORTABLE_ROLLOUT_TRIGGER_MODE_PROP_ = 'FT_PORTABLE_ROLLOUT_TRIGGER_MIN';
const PORTABLE_ROLLOUT_ORDER_ = ['CHAMBA', 'SALOONI', 'TISSA', 'KALHEL', 'HARDASPURA', 'SUNDLA', 'CHOWARI', 'BANIKHET', 'SIHUNTA', 'KIANI', 'MEHLA', 'GEHRA', 'BHARMOUR', 'GAROLA', 'PANGI'];
const PORTABLE_OLD_FORMULA_SHEETS_ = ['GradeBandByClusterF', 'GradeBandByBlockF', 'GradeBandGenderByBlockF', 'GradeBandCategoryByBlockF', 'GradeBandGenderByClusterF', 'GradeBandCategoryByClusterF',
  'GradeBandHelperF', 'GradeBandHelper2F'];

/** Forgets any half-finished build progress of this Block's portable tables, so the next build starts from a fresh helper. */
function portableResetProgressForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  PropertiesService.getScriptProperties().deleteProperty('FT_PORTABLE_' + ss.getId());
}

/** One resumable build step (FormulaPortable.js). Returns true when the helper and all six tables are written. opts: { reuseHelper } */
function portableBuildStepForBlock_(block, opts) {
  return buildPortableTablesInSpreadsheet_(formulaTableBlockSpreadsheet_(block), block, opts); // FormulaPortable.js
}

/** Deletes the old column-letter formula sheets of a Block. Returns the names removed. */
function retireOldFormulaSheetsForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block);
  const removed = [];
  PORTABLE_OLD_FORMULA_SHEETS_.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.deleteSheet(sh); removed.push(name); }
  });
  Logger.log('[PORTABLE ROLLOUT ' + block + '] old formula sheets removed: ' + (removed.join(', ') || 'none (already gone)') + '.');
  return removed;
}

/** True when every portable table has exactly the number of rows the Block's data calls for. Reads the existing helper; writes nothing. */
function portableRowsUpToDate_(block) {
  const ss = formulaTableBlockSpreadsheet_(block);
  const plan = buildPortableTablesInSpreadsheet_(ss, block, { planOnly: true, reuseHelper: true }); // FormulaPortable.js
  let ok = true;
  plan.forEach(function (p) {
    const sh = ss.getSheetByName(p.sheet);
    const have = sh ? Math.max(sh.getLastRow() - 1, 0) : -1;
    if (have !== p.rows) { ok = false; Logger.log('[PORTABLE CHECK ' + block + '] "' + p.sheet + '" has ' + have + ' row(s), should have ' + p.rows + '.'); }
  });
  return ok;
}

function portableRolloutLoadState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PORTABLE_ROLLOUT_STATE_PROP_) || 'null'); } catch (e) { return null; }
}
function portableRolloutSaveState_(s) { PropertiesService.getScriptProperties().setProperty(PORTABLE_ROLLOUT_STATE_PROP_, JSON.stringify(s)); }
// the mode property records the interval the CURRENT trigger was created with, so a trigger left over from an earlier interval is replaced
function portableRolloutEnsureTrigger_() {
  const props = PropertiesService.getScriptProperties();
  const exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === PORTABLE_ROLLOUT_TRIGGER_FN_; });
  if (exists && props.getProperty(PORTABLE_ROLLOUT_TRIGGER_MODE_PROP_) === String(PORTABLE_ROLLOUT_INTERVAL_MIN_)) return;
  portableRolloutRemoveTrigger_();
  ScriptApp.newTrigger(PORTABLE_ROLLOUT_TRIGGER_FN_).timeBased().everyMinutes(PORTABLE_ROLLOUT_INTERVAL_MIN_).create();
  props.setProperty(PORTABLE_ROLLOUT_TRIGGER_MODE_PROP_, String(PORTABLE_ROLLOUT_INTERVAL_MIN_));
}
function portableRolloutRemoveTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === PORTABLE_ROLLOUT_TRIGGER_FN_) ScriptApp.deleteTrigger(t); });
  PropertiesService.getScriptProperties().deleteProperty(PORTABLE_ROLLOUT_TRIGGER_MODE_PROP_);
}

function startPortableRollout_(blocks) {
  let state = portableRolloutLoadState_();
  if (!state) {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty(FORMULA_ROLLOUT_STATE_PROP_) || props.getProperty(FORMULA_REFRESH_STATE_PROP_)) { // FormulaRolloutAuto.js / FormulaRefresh.js
      Logger.log('[PORTABLE ROLLOUT] NOT started: the old formula rollout or the nightly refresh is running. Stop it first (stopFormulaRolloutAllBlocks() in FormulaRolloutAuto.js / stopFormulaTablesRefresh() in FormulaRefresh.js).');
      return;
    }
    const loopWasOn = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_; }); // ReportsCode.js
    if (loopWasOn) removeConsolidatedTablesBuildTrigger_(); // ReportsCode.js
    state = { order: blocks.slice(), done: {}, failed: {}, fails: {}, started: {}, built: {}, pausedLoop: loopWasOn, startedAt: new Date().toISOString() };
    portableRolloutSaveState_(state);
    Logger.log('[PORTABLE ROLLOUT] started for ' + blocks.join(', ') + (loopWasOn ? ' (the script-built tables\' rebuild loop is paused until the end).' : '.'));
  } else Logger.log('[PORTABLE ROLLOUT] already in progress - resuming.');
  portableRolloutEnsureTrigger_();
  portableRolloutAutoResume_();
}

function startPortableRolloutAllBlocks() { requireEditorContext_(); startPortableRollout_(PORTABLE_ROLLOUT_ORDER_); }

/** The trigger's entry point. */
function portableRolloutAutoResume(e) { requireTriggerOrEditor_(e); return portableRolloutAutoResume_(); } // Utilities.js - trigger handler; code calls portableRolloutAutoResume_ directly

function portableRolloutAutoResume_() {
  if (!tryAcquirePropertyLock_(PORTABLE_ROLLOUT_LOCK_KEY_, 7 * 60 * 1000)) { Logger.log('[PORTABLE ROLLOUT] another run is still in progress - skipping this firing.'); return; } // Utilities.js
  try {
    const state = portableRolloutLoadState_();
    if (!state) { portableRolloutRemoveTrigger_(); return; }
    portableRolloutEnsureTrigger_(); // converts a trigger left over from an earlier interval to the current one
    const t0 = Date.now();
    for (let guard = 0; guard < 4; guard++) {
      const block = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; })[0];
      if (!block) break;
      if (guard > 0 && Date.now() - t0 > 60 * 1000) break; // a fresh step needs up to ~5 minutes - leave it to the next firing
      try {
        if (!state.built[block]) {
          const damaged = repairMarksHeadersForBlock_(block, false); // FormulaRepair.js - read-only count
          if (damaged) throw new Error(damaged + ' damaged Marks header cell(s) - run applyRepairMarksHeadersAllBlocks() (FormulaRepair.js) first');
          if (!state.started[block]) { portableResetProgressForBlock_(block); state.started[block] = true; portableRolloutSaveState_(state); }
          if (portableBuildStepForBlock_(block, {})) { state.built[block] = true; Logger.log('[PORTABLE ROLLOUT ' + block + '] tables built.'); }
        } else {
          retireOldFormulaSheetsForBlock_(block);
          formulaShapeStore_(block); // FormulaRefresh.js - so the nightly refresh sees this Block as up to date
          state.done[block] = true;
          Logger.log('[PORTABLE ROLLOUT ' + block + '] DONE.');
        }
        state.fails[block] = 0;
      } catch (err) {
        state.fails[block] = (state.fails[block] || 0) + 1;
        Logger.log('[PORTABLE ROLLOUT ' + block + '] ERROR (attempt ' + state.fails[block] + ' of ' + PORTABLE_ROLLOUT_MAX_FAILS_ + '): ' + err);
        if (state.fails[block] >= PORTABLE_ROLLOUT_MAX_FAILS_) { state.failed[block] = String(err).slice(0, 300); Logger.log('[PORTABLE ROLLOUT ' + block + '] giving up on this Block - moving on.'); }
      }
      portableRolloutSaveState_(state);
      if (!state.built[block] && !state.done[block] && !state.failed[block]) break; // still building: next firing continues it
    }
    const remaining = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; });
    if (!remaining.length) {
      portableRolloutRemoveTrigger_();
      if (state.pausedLoop) { ensureConsolidatedTablesBuildTrigger_(); Logger.log('[PORTABLE ROLLOUT] the script-built tables\' rebuild loop is switched back on.'); } // ReportsCode.js
      PropertiesService.getScriptProperties().deleteProperty(PORTABLE_ROLLOUT_STATE_PROP_);
      const failed = Object.keys(state.failed);
      Logger.log('[PORTABLE ROLLOUT] ALL BLOCKS PROCESSED. Done: ' + Object.keys(state.done).join(', ') + '. ' + (failed.length ? 'FAILED: ' + failed.map(function (b) { return b + ' (' + state.failed[b] + ')'; }).join('; ') + ' - fix and run startPortableRolloutAllBlocks() again.' : 'No failures.'));
    } else {
      Logger.log('[PORTABLE ROLLOUT] ' + Object.keys(state.done).length + ' of ' + state.order.length + ' Block(s) done; next: ' + remaining[0] + (state.built[remaining[0]] ? ' (finishing)' : ' (building)') + '. The next run follows in ' + PORTABLE_ROLLOUT_INTERVAL_MIN_ + ' minutes.');
    }
  } finally {
    releasePropertyLock_(PORTABLE_ROLLOUT_LOCK_KEY_); // Utilities.js
  }
}

function showPortableRolloutStatus() {
  requireEditorContext_();
  const state = portableRolloutLoadState_();
  if (!state) { Logger.log('[PORTABLE ROLLOUT STATUS] no rollout in progress.'); return; }
  state.order.forEach(function (b) {
    Logger.log('[PORTABLE ROLLOUT STATUS] ' + b + ': ' + (state.done[b] ? 'DONE' : state.failed[b] ? 'FAILED (' + state.failed[b] + ')' : state.built[b] ? 'built, finishing' : state.started[b] ? 'building' : 'waiting'));
  });
}

function stopPortableRollout() {
  requireEditorContext_();
  const state = portableRolloutLoadState_();
  portableRolloutRemoveTrigger_();
  if (state && state.pausedLoop) { ensureConsolidatedTablesBuildTrigger_(); state.pausedLoop = false; portableRolloutSaveState_(state); } // ReportsCode.js
  Logger.log('[PORTABLE ROLLOUT] stopped. Progress is kept; run startPortableRolloutAllBlocks() to resume.');
}

/** One Block only (same machinery; refuses while another rollout is running). */
function rolloutPortableTablesBanikhet()   { requireEditorContext_(); startPortableRollout_(['BANIKHET']); }
function rolloutPortableTablesBharmour()   { requireEditorContext_(); startPortableRollout_(['BHARMOUR']); }
function rolloutPortableTablesChamba()     { requireEditorContext_(); startPortableRollout_(['CHAMBA']); }
function rolloutPortableTablesChowari()    { requireEditorContext_(); startPortableRollout_(['CHOWARI']); }
function rolloutPortableTablesGarola()     { requireEditorContext_(); startPortableRollout_(['GAROLA']); }
function rolloutPortableTablesGehra()      { requireEditorContext_(); startPortableRollout_(['GEHRA']); }
function rolloutPortableTablesHardaspura() { requireEditorContext_(); startPortableRollout_(['HARDASPURA']); }
function rolloutPortableTablesKalhel()     { requireEditorContext_(); startPortableRollout_(['KALHEL']); }
function rolloutPortableTablesKiani()      { requireEditorContext_(); startPortableRollout_(['KIANI']); }
function rolloutPortableTablesMehla()      { requireEditorContext_(); startPortableRollout_(['MEHLA']); }
function rolloutPortableTablesPangi()      { requireEditorContext_(); startPortableRollout_(['PANGI']); }
function rolloutPortableTablesSalooni()    { requireEditorContext_(); startPortableRollout_(['SALOONI']); }
function rolloutPortableTablesSihunta()    { requireEditorContext_(); startPortableRollout_(['SIHUNTA']); }
function rolloutPortableTablesSundla()     { requireEditorContext_(); startPortableRollout_(['SUNDLA']); }
function rolloutPortableTablesTissa()      { requireEditorContext_(); startPortableRollout_(['TISSA']); }

/**
 * Clears the leftover state of the OLD formula rollout (FormulaRolloutAuto.js) and of an unfinished nightly refresh run (FormulaRefresh.js), which
 * stay saved after "stop" and make startPortableRolloutAllBlocks() refuse to start. Safe: both only record progress of work this rollout replaces.
 */
function clearOldFormulaRolloutState() {
  requireEditorContext_();
  const props = PropertiesService.getScriptProperties();
  const had = [];
  if (props.getProperty(FORMULA_ROLLOUT_STATE_PROP_)) had.push('old formula rollout'); // FormulaRolloutAuto.js
  if (props.getProperty(FORMULA_REFRESH_STATE_PROP_)) had.push('nightly refresh run'); // FormulaRefresh.js
  formulaRolloutRemoveTrigger_(); // FormulaRolloutAuto.js
  formulaRefreshRemoveContinuation_(); // FormulaRefresh.js
  props.deleteProperty(FORMULA_ROLLOUT_STATE_PROP_);
  props.deleteProperty(FORMULA_REFRESH_STATE_PROP_);
  Logger.log('[PORTABLE ROLLOUT] cleared: ' + (had.join(' and ') || 'nothing was saved') + '. Now run startPortableRolloutAllBlocks() or rolloutPortableTablesBanikhet().');
}
