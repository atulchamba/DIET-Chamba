/**
 * ============================================================
 * FORMULA TABLES - ALL BLOCKS, ONE CLICK, AUTO-RESUME (FormulaRolloutAuto.js) - 2026-10-02
 * ============================================================
 * startFormulaRolloutAllBlocks() - run it ONCE from the editor. It installs a time-driven trigger (every 10 minutes) that
 * works through the 13 Blocks that are not done yet (all 15; PANGI and CHAMBA are redone so they get the newer layout), biggest first, using the
 * per-Block step logic of FormulaRollout.js (formulaRolloutForBlock_: migration, cluster grade table, Block/Gender/
 * Category tables, Cluster Gender/Category tables, comparison). Each trigger run does one step (a quick step may be
 * followed by the next one in the same run); when every Block is done - or has failed 3 times in a row and been
 * skipped - the trigger removes itself and the log says so. Nothing else to click.
 *
 * While it runs, the script-built tables' rebuild loop (startConsolidatedTablesBuild, ReportsCode.js) is PAUSED - it
 * competes for the same spreadsheets, especially BANIKHET and TISSA - and it is switched back on at the end if it was
 * running before.
 *
 * Related (all in this file, run from the editor):
 *   showFormulaRolloutStatus()  - what is done / in progress / failed
 *   stopFormulaRolloutAllBlocks() - stop now (progress is kept; start again to resume) and restore the rebuild loop
 * Watch progress in the Apps Script editor under Executions (function formulaRolloutAutoResume), log lines "[ROLLOUT ...]".
 * ============================================================
 */

const FORMULA_ROLLOUT_ORDER_ = ['CHAMBA', 'SALOONI', 'TISSA', 'KALHEL', 'HARDASPURA', 'SUNDLA', 'CHOWARI', 'BANIKHET', 'SIHUNTA', 'KIANI', 'MEHLA', 'GEHRA', 'BHARMOUR', 'GAROLA', 'PANGI']; // all 15 (CHAMBA and PANGI were built by hand in the pilot; they are redone here so they get the lookup labels and helper headings too)
const FORMULA_ROLLOUT_STATE_PROP_ = 'FT_ROLLOUT_ALL_STATE';
const FORMULA_ROLLOUT_TRIGGER_FN_ = 'formulaRolloutAutoResume';
const FORMULA_ROLLOUT_LOCK_KEY_ = 'FORMULA_ROLLOUT_LOCK';
const FORMULA_ROLLOUT_MAX_FAILS_ = 3;
const FORMULA_ROLLOUT_CHAIN_IF_UNDER_MS_ = 20 * 1000; // start another step in the same run only if the last one was this quick

function formulaRolloutLoadState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(FORMULA_ROLLOUT_STATE_PROP_) || 'null'); } catch (e) { return null; }
}
function formulaRolloutSaveState_(state) { PropertiesService.getScriptProperties().setProperty(FORMULA_ROLLOUT_STATE_PROP_, JSON.stringify(state)); }

// Apps Script's everyMinutes() only accepts 1, 5, 10, 15 or 30, so the rollout uses a repeating trigger every 10 minutes. The mode property
// records which interval the CURRENT trigger was created with, so a trigger left over from an earlier version (5 minutes, or the short-lived
// 8-minute one-shot chain) is replaced on the next run.
const FORMULA_ROLLOUT_INTERVAL_MIN_ = 10;
const FORMULA_ROLLOUT_TRIGGER_MODE_PROP_ = 'FT_ROLLOUT_TRIGGER_MODE';
function formulaRolloutEnsureTrigger_(minutes) {
  const every = minutes || FORMULA_ROLLOUT_INTERVAL_MIN_; // 10 for the all-Blocks rollout, 1 for a single-Block rebuild (state.intervalMin)
  const props = PropertiesService.getScriptProperties();
  const mode = 'every' + every + 'min';
  const exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === FORMULA_ROLLOUT_TRIGGER_FN_; });
  if (exists && props.getProperty(FORMULA_ROLLOUT_TRIGGER_MODE_PROP_) === mode) return;
  formulaRolloutRemoveTrigger_();
  ScriptApp.newTrigger(FORMULA_ROLLOUT_TRIGGER_FN_).timeBased().everyMinutes(every).create();
  props.setProperty(FORMULA_ROLLOUT_TRIGGER_MODE_PROP_, mode);
}
function formulaRolloutRemoveTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === FORMULA_ROLLOUT_TRIGGER_FN_) ScriptApp.deleteTrigger(t); });
  PropertiesService.getScriptProperties().deleteProperty(FORMULA_ROLLOUT_TRIGGER_MODE_PROP_);
}

/** Puts the script-built tables' rebuild loop back if the rollout paused it. */
function formulaRolloutRestoreLoop_(state) {
  if (state && state.pausedLoop) {
    ensureConsolidatedTablesBuildTrigger_(); // ReportsCode.js
    Logger.log('[ROLLOUT] the script-built tables\' rebuild loop is switched back on.');
  }
}

/** Run ONCE from the editor: starts (or resumes) the rollout for all remaining Blocks. */
function startFormulaRolloutAllBlocks() {
  requireEditorContext_(); // Utilities.js
  let state = formulaRolloutLoadState_();
  if (!state) {
    const loopWasOn = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_; }); // ReportsCode.js
    if (loopWasOn) removeConsolidatedTablesBuildTrigger_(); // ReportsCode.js
    state = { order: FORMULA_ROLLOUT_ORDER_.slice(), done: {}, failed: {}, fails: {}, pausedLoop: loopWasOn, startedAt: new Date().toISOString() };
    formulaRolloutSaveState_(state);
    Logger.log('[ROLLOUT] started for ' + state.order.length + ' Block(s): ' + state.order.join(', ') + (loopWasOn ? ' (the script-built tables\' rebuild loop is paused until the end).' : '.'));
  } else {
    // a rollout saved before the list changed: append any Block that is missing, keep all progress
    const added = FORMULA_ROLLOUT_ORDER_.filter(function (b) { return state.order.indexOf(b) === -1; });
    if (added.length) { state.order = state.order.concat(added); formulaRolloutSaveState_(state); }
    Logger.log('[ROLLOUT] already in progress - resuming' + (added.length ? ' (added to the list: ' + added.join(', ') + ')' : '') + '.');
  }
  formulaRolloutEnsureTrigger_();
  formulaRolloutAutoResume_();
}

/** The trigger's entry point. */
function formulaRolloutAutoResume(e) { requireTriggerOrEditor_(e); return formulaRolloutAutoResume_(); } // Utilities.js - trigger handler; code calls formulaRolloutAutoResume_ directly

function formulaRolloutAutoResume_() {
  const state0 = formulaRolloutLoadState_();
  formulaRolloutEnsureTrigger_(state0 && state0.intervalMin ? state0.intervalMin : 0); // also converts a trigger left over from an earlier version to the current interval
  if (!tryAcquirePropertyLock_(FORMULA_ROLLOUT_LOCK_KEY_, 7 * 60 * 1000)) { // Utilities.js
    Logger.log('[ROLLOUT] another run is still in progress - skipping this firing.');
    return;
  }
  try {
    const state = formulaRolloutLoadState_();
    if (!state) { formulaRolloutRemoveTrigger_(); Logger.log('[ROLLOUT] nothing in progress - trigger removed.'); return; }
    const t0 = Date.now();
    let lastStepMs = 0;
    for (let guard = 0; guard < 6; guard++) { // a few quick steps per run, at most
      const block = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; })[0];
      if (!block) break;
      const s0 = Date.now();
      let blockDone = false;
      try {
        blockDone = formulaRolloutForBlock_(block); // FormulaRollout.js - ONE step
        state.fails[block] = 0;
      } catch (err) {
        state.fails[block] = (state.fails[block] || 0) + 1;
        Logger.log('[ROLLOUT ' + block + '] ERROR in this step (attempt ' + state.fails[block] + ' of ' + FORMULA_ROLLOUT_MAX_FAILS_ + '): ' + err);
        if (state.fails[block] >= FORMULA_ROLLOUT_MAX_FAILS_) {
          state.failed[block] = String(err).slice(0, 300);
          Logger.log('[ROLLOUT ' + block + '] giving up on this Block after ' + FORMULA_ROLLOUT_MAX_FAILS_ + ' failed attempts - moving on. Re-run it by hand later: rolloutFormulaTables<Block>() in FormulaRollout.js.');
        }
      }
      if (blockDone) state.done[block] = true;
      formulaRolloutSaveState_(state);
      lastStepMs = Date.now() - s0;
      if (lastStepMs > FORMULA_ROLLOUT_CHAIN_IF_UNDER_MS_ || Date.now() - t0 > FORMULA_ROLLOUT_CHAIN_IF_UNDER_MS_) break; // slow step: leave the rest to the next firing
    }
    const remaining = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; });
    if (!remaining.length) {
      formulaRolloutRemoveTrigger_();
      formulaRolloutRestoreLoop_(state);
      PropertiesService.getScriptProperties().deleteProperty(FORMULA_ROLLOUT_STATE_PROP_);
      const failedList = Object.keys(state.failed);
      Logger.log('[ROLLOUT] ALL BLOCKS PROCESSED. Done: ' + Object.keys(state.done).join(', ') + '. ' + (failedList.length ? 'FAILED (re-run by hand): ' + failedList.map(function (b) { return b + ' (' + state.failed[b] + ')'; }).join('; ') + '.' : 'No failures.') + ' Trigger removed.');
    } else {
      Logger.log('[ROLLOUT] ' + Object.keys(state.done).length + ' of ' + state.order.length + ' Block(s) done; next: ' + remaining[0] + '. The next run follows in ' + (state.intervalMin || FORMULA_ROLLOUT_INTERVAL_MIN_) + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(FORMULA_ROLLOUT_LOCK_KEY_); // Utilities.js
  }
}

/**
 * ONE CLICK, ONE BLOCK: rebuilds all formula tables of a single Block from scratch, in the right order (migration check, cluster grade table,
 * Block/Gender/Category tables, Cluster Gender/Category tables, comparison) with the same resumable machinery as the all-Blocks rollout, but
 * checking every MINUTE (a single Block, so no need to wait 10). Refuses to start while an all-Blocks rollout or another single-Block rebuild
 * is running (stopFormulaRolloutAllBlocks() first). Watch the log lines "[ROLLOUT <BLOCK>]"; it ends with "ALL BLOCKS PROCESSED".
 */
function startFormulaRebuildForBlock_(block) {
  if (formulaRolloutLoadState_()) {
    Logger.log('[REBUILD ' + block + '] NOT started: an all-Blocks rollout or another rebuild is still running. Check showFormulaRolloutStatus() or stop it with stopFormulaRolloutAllBlocks() (both in FormulaRolloutAuto.js).');
    return;
  }
  const props = PropertiesService.getScriptProperties();
  ['FT_ROLLOUT_' + block, 'FT_PROGRESS_' + block + '_block', 'FT_PROGRESS_' + block + '_cluster'].forEach(function (k) { props.deleteProperty(k); }); // a fresh start, not a leftover resume point
  formulaRolloutSaveState_({ order: [block], done: {}, failed: {}, fails: {}, pausedLoop: false, intervalMin: 1, startedAt: new Date().toISOString() });
  Logger.log('[REBUILD ' + block + '] started - runs by itself every minute until finished.');
  formulaRolloutAutoResume_();
}
/** Same as startFormulaRebuildForBlock_ for SEVERAL Blocks, one after the other (still one click, checked every minute). */
function startFormulaRebuildForBlocks_(blocks) {
  if (formulaRolloutLoadState_()) {
    Logger.log('[REBUILD] NOT started: an all-Blocks rollout or another rebuild is still running. Check showFormulaRolloutStatus() or stop it with stopFormulaRolloutAllBlocks() (both in FormulaRolloutAuto.js).');
    return;
  }
  const props = PropertiesService.getScriptProperties();
  blocks.forEach(function (b) { ['FT_ROLLOUT_' + b, 'FT_PROGRESS_' + b + '_block', 'FT_PROGRESS_' + b + '_cluster'].forEach(function (k) { props.deleteProperty(k); }); });
  formulaRolloutSaveState_({ order: blocks.slice(), done: {}, failed: {}, fails: {}, pausedLoop: false, intervalMin: 1, startedAt: new Date().toISOString() });
  Logger.log('[REBUILD] started for ' + blocks.join(', ') + ' - runs by itself every minute until finished.');
  formulaRolloutAutoResume_();
}
/** The three Blocks the all-Blocks rollout did not finish: BANIKHET (was failing until its leftover formula was cleared) plus CHAMBA and PANGI (built before the newer rules and layout). */
function rebuildFormulaTablesBanikhetChambaPangi() { requireEditorContext_(); startFormulaRebuildForBlocks_(['BANIKHET', 'PANGI', 'CHAMBA']); }
function rebuildFormulaTablesBanikhet()   { requireEditorContext_(); startFormulaRebuildForBlock_('BANIKHET'); }
function rebuildFormulaTablesBharmour()   { requireEditorContext_(); startFormulaRebuildForBlock_('BHARMOUR'); }
function rebuildFormulaTablesChamba()     { requireEditorContext_(); startFormulaRebuildForBlock_('CHAMBA'); }
function rebuildFormulaTablesChowari()    { requireEditorContext_(); startFormulaRebuildForBlock_('CHOWARI'); }
function rebuildFormulaTablesGarola()     { requireEditorContext_(); startFormulaRebuildForBlock_('GAROLA'); }
function rebuildFormulaTablesGehra()      { requireEditorContext_(); startFormulaRebuildForBlock_('GEHRA'); }
function rebuildFormulaTablesHardaspura() { requireEditorContext_(); startFormulaRebuildForBlock_('HARDASPURA'); }
function rebuildFormulaTablesKalhel()     { requireEditorContext_(); startFormulaRebuildForBlock_('KALHEL'); }
function rebuildFormulaTablesKiani()      { requireEditorContext_(); startFormulaRebuildForBlock_('KIANI'); }
function rebuildFormulaTablesMehla()      { requireEditorContext_(); startFormulaRebuildForBlock_('MEHLA'); }
function rebuildFormulaTablesPangi()      { requireEditorContext_(); startFormulaRebuildForBlock_('PANGI'); }
function rebuildFormulaTablesSalooni()    { requireEditorContext_(); startFormulaRebuildForBlock_('SALOONI'); }
function rebuildFormulaTablesSihunta()    { requireEditorContext_(); startFormulaRebuildForBlock_('SIHUNTA'); }
function rebuildFormulaTablesSundla()     { requireEditorContext_(); startFormulaRebuildForBlock_('SUNDLA'); }
function rebuildFormulaTablesTissa()      { requireEditorContext_(); startFormulaRebuildForBlock_('TISSA'); }

/** Logs what is done, in progress and failed. Read-only. */
function showFormulaRolloutStatus() {
  requireEditorContext_();
  const state = formulaRolloutLoadState_();
  if (!state) { Logger.log('[ROLLOUT STATUS] no rollout in progress.'); return; }
  const props = PropertiesService.getScriptProperties();
  state.order.forEach(function (b) {
    const step = props.getProperty('FT_ROLLOUT_' + b);
    const status = state.done[b] ? 'DONE' : state.failed[b] ? 'FAILED (' + state.failed[b] + ')' : 'waiting / in progress' + (step !== null ? ' (at step ' + (Number(step) + 1) + ' of ' + FORMULA_ROLLOUT_STEPS_.length + ')' : '');
    Logger.log('[ROLLOUT STATUS] ' + b + ': ' + status);
  });
  Logger.log('[ROLLOUT STATUS] trigger installed: ' + ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === FORMULA_ROLLOUT_TRIGGER_FN_; }));
}

/** Stops the rollout now. Progress is kept (start again to resume); the rebuild loop is restored if it was paused. */
function stopFormulaRolloutAllBlocks() {
  requireEditorContext_();
  const state = formulaRolloutLoadState_();
  formulaRolloutRemoveTrigger_();
  formulaRolloutRestoreLoop_(state);
  if (state) { state.pausedLoop = false; formulaRolloutSaveState_(state); } // loop is back on; starting again will pause it afresh only for a NEW rollout
  Logger.log('[ROLLOUT] stopped. Per-Block progress is kept; run startFormulaRolloutAllBlocks() (FormulaRolloutAuto.js) to resume.');
}
