/**
 * ============================================================
 * NIGHTLY SELF-REFRESH OF THE FORMULA TABLES (FormulaRefresh.js) - 2026-10-03
 * ============================================================
 * The formula tables (GradeBandByClusterF, GradeBandByBlockF, GradeBandGenderBy*F, GradeBandCategoryBy*F and the helper sheets
 * GradeBandHelperF / GradeBandHelper2F) update their COUNTS by themselves, but their STRUCTURE - which subjects, exams, clusters,
 * categories and genders get a row, and which Marks columns the helper blocks read - is written by the builders. This job keeps
 * the structure current without anyone running anything:
 *
 *   every night (daily trigger, ~1 a.m.):  formulaRefreshDailyStart()
 *     -> starts a run over all 15 Blocks, continued every 5 minutes by formulaRefreshAutoResume() until finished
 *     -> per Block: refresh the local SubjectsRef / ExamsRef copies (FormulaRefs.js), compute the Block's "shape" signature
 *        (subjects with Grade columns per class, active exams, every cluster/gender/category/exam combination that has rows),
 *        compare with the signature stored at the last build; if it differs - or there is none yet - rebuild that Block's
 *        formula tables (cluster grade table, Block/Gender/Category tables, Cluster Gender/Category tables) and store the new one.
 *   A Block with no Grade columns yet (not migrated) is skipped. Renames need no rebuild (labels are lookups); new/deleted
 *   subjects and exams, and new cluster/category/gender combinations, are picked up by the shape check.
 *
 * Skips the night if the one-off all-Blocks rollout (FormulaRolloutAuto.js) is still running.
 *
 * Editor functions in this file:
 *   installFormulaTablesNightlyRefresh()  - run ONCE: installs the daily trigger
 *   removeFormulaTablesNightlyRefresh()   - removes the daily trigger
 *   refreshFormulaTablesNow()             - starts a full refresh run right now (same as the nightly one)
 *   showFormulaRefreshStatus()            - what the current run has done / is doing
 *   stopFormulaTablesRefresh()            - abandons the current run
 * Log lines start with "[REFRESH ...]"; in Executions look for formulaRefreshAutoResume / formulaRefreshDailyStart.
 * ============================================================
 */

const FORMULA_REFRESH_STATE_PROP_ = 'FT_REFRESH_STATE';
const FORMULA_REFRESH_CONT_FN_ = 'formulaRefreshAutoResume';
const FORMULA_REFRESH_DAILY_FN_ = 'formulaRefreshDailyStart';
const FORMULA_REFRESH_LOCK_KEY_ = 'FORMULA_REFRESH_LOCK';
const FORMULA_SHAPE_PROP_PREFIX_ = 'FT_SHAPE_';
const FORMULA_SHAPE_VERSION_ = 'layout7'; // bump to force every Block to rebuild once (e.g. after a change to the table layout). layout5: blanks count as Below Basic and rows follow the exams' offered subjects, like the script-built tables
const FORMULA_REFRESH_MAX_ITERS_ = 60;
const FORMULA_REFRESH_STEPS_ = [ // 2026-10-04: the portable Grade tables (FormulaPortable.js / FormulaPortableRollout.js) replace the old column-letter formula tables
  { name: 'Grade tables (portable)', run: function (b, reuse) { const done = portableBuildStepForBlock_(b, { reuseHelper: !!reuse }); if (done) retireOldFormulaSheetsForBlock_(b); return done; } }, // FormulaPortableRollout.js
  { name: 'GradeFacts (report source)', run: function (b, reuse) { if (reuse) return true; buildFactsInSpreadsheet_(formulaTableBlockSpreadsheet_(b), b); return true; } } // FormulaFacts.js - rewritten only when the structure changed; new rows need nothing
];

/** { sig, gradeCols }: gradeCols = how many "<Subject> - Grade" columns the Block has (0 = not migrated yet); sig = hash of the Block's structure. */
function formulaShapeSignature_(block) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const examName = examNameById_(getActiveExams()); // ReportsCode.js / Markscode.js
  const md5 = function (s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s)); };
  const parts = [FORMULA_SHAPE_VERSION_, Object.keys(examName).sort().join(','), getFormulaOffering_().signature()]; // FormulaRefs.js - includes which subjects each exam offers per class
  const unspec = function (labels, raw) { const t = marksCodeToLabel_(labels, raw); return t === '' ? 'Unspecified' : t; }; // Markscode.js
  let gradeCols = 0;
  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    const sheet = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
    if (!sheet || sheet.getLastRow() < 2) return;
    const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const subjects = [];
    for (let i = 2; i < hdr.length; i++) {
      if (isGradeColName_(hdr[i]) && / - Max Marks$/.test(String(hdr[i - 1] || ''))) subjects.push(String(hdr[i - 2])); // Markscode.js
    }
    gradeCols += subjects.length;
    const iCl = hdr.indexOf('Cluster'), iGe = hdr.indexOf('Gender'), iCa = hdr.indexOf('Social Category'), iEx = hdr.indexOf('Exam ID');
    let tupleHash = '';
    if (iCl !== -1 && iGe !== -1 && iCa !== -1 && iEx !== -1) {
      const n = sheet.getLastRow() - 1;
      const col = function (idx) { return sheet.getRange(2, idx + 1, n, 1).getValues(); };
      const cls = col(iCl), ges = col(iGe), cas = col(iCa), exs = col(iEx);
      const seen = {};
      for (let r = 0; r < n; r++) {
        const ex = String(exs[r][0] || '').trim();
        if (!ex || !examName[ex]) continue;
        seen[String(cls[r][0] || '').trim() + '|' + unspec(MARKS_GENDER_LABELS_, ges[r][0]) + '|' + unspec(MARKS_SOCIAL_CATEGORY_LABELS_, cas[r][0]) + '|' + ex] = 1;
      }
      tupleHash = md5(Object.keys(seen).sort().join('\n'));
    }
    parts.push(c + '|' + subjects.join(';') + '|' + tupleHash);
  });
  return { sig: md5(parts.join('\n')), gradeCols: gradeCols };
}

/** Records the Block's CURRENT structure as "the one the formula tables were built for" (called at the end of a rollout, so the nightly check does not rebuild it needlessly). */
function formulaShapeStore_(block) {
  const shape = formulaShapeSignature_(block);
  if (shape.gradeCols) PropertiesService.getScriptProperties().setProperty(FORMULA_SHAPE_PROP_PREFIX_ + block, shape.sig);
}

function formulaRefreshLoadState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(FORMULA_REFRESH_STATE_PROP_) || 'null'); } catch (e) { return null; }
}
function formulaRefreshSaveState_(s) { PropertiesService.getScriptProperties().setProperty(FORMULA_REFRESH_STATE_PROP_, JSON.stringify(s)); }
function formulaRefreshEnsureContinuation_() {
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === FORMULA_REFRESH_CONT_FN_; })) {
    ScriptApp.newTrigger(FORMULA_REFRESH_CONT_FN_).timeBased().everyMinutes(5).create();
  }
}
function formulaRefreshRemoveContinuation_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === FORMULA_REFRESH_CONT_FN_) ScriptApp.deleteTrigger(t); });
}

function formulaRefreshBegin_() {
  if (PropertiesService.getScriptProperties().getProperty(FORMULA_ROLLOUT_STATE_PROP_) || PropertiesService.getScriptProperties().getProperty(PORTABLE_ROLLOUT_STATE_PROP_)) { // FormulaRolloutAuto.js / FormulaPortableRollout.js
    Logger.log('[REFRESH] the all-Blocks rollout is still running - skipping this refresh.');
    return false;
  }
  if (formulaRefreshLoadState_()) { Logger.log('[REFRESH] a refresh run is already in progress - continuing it.'); }
  else {
    formulaRefreshSaveState_({ order: DUMMY_MARKS_BLOCKS_.slice(), done: {}, rebuilt: [], skipped: [], failed: {}, fails: {}, pending: {}, chk: {}, reuse: {}, sig: {}, step: {}, iters: {}, startedAt: new Date().toISOString() }); // GenerateDummyMarks.js
    Logger.log('[REFRESH] started for ' + DUMMY_MARKS_BLOCKS_.length + ' Block(s).');
  }
  formulaRefreshEnsureContinuation_();
  return true;
}

/** The daily trigger's entry point. */
function formulaRefreshDailyStart(e) {
  requireTriggerOrEditor_(e); // Utilities.js
  if (formulaRefreshBegin_()) formulaRefreshAutoResume_();
}

/** The 5-minute continuation trigger's entry point. */
function formulaRefreshAutoResume(e) { requireTriggerOrEditor_(e); return formulaRefreshAutoResume_(); } // Utilities.js - trigger handler; code calls formulaRefreshAutoResume_ directly

function formulaRefreshAutoResume_() {
  if (!tryAcquirePropertyLock_(FORMULA_REFRESH_LOCK_KEY_, 7 * 60 * 1000)) { Logger.log('[REFRESH] another run is still in progress - skipping this firing.'); return; } // Utilities.js
  try {
    const state = formulaRefreshLoadState_();
    if (!state) { formulaRefreshRemoveContinuation_(); return; }
    const props = PropertiesService.getScriptProperties();
    const t0 = Date.now();
    for (let guard = 0; guard < 40; guard++) {
      const block = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; })[0];
      if (!block) break;
      const elapsed = Date.now() - t0;
      try {
        state.chk = state.chk || {}; state.reuse = state.reuse || {};
        if (state.chk[block]) {
          // 1b. same structure: does every portable table still have exactly the rows the data calls for? (a mark entered for a new combination needs a new row)
          if (elapsed > 120 * 1000) break;
          delete state.chk[block];
          if (portableRowsUpToDate_(block)) { state.done[block] = true; Logger.log('[REFRESH ' + block + '] structure and rows unchanged - nothing to do.'); } // FormulaPortableRollout.js
          else { state.pending[block] = true; state.reuse[block] = true; state.step[block] = 0; state.iters[block] = 0; Logger.log('[REFRESH ' + block + '] the tables need other rows - rebuilding them (the helper is kept).'); }
        } else if (!state.pending[block]) {
          // 1. is this Block's structure the same as at its last build?
          if (elapsed > 150 * 1000) break; // a signature takes up to ~1 min on a big Block - leave it to the next firing
          syncFormulaReferenceSheetsForBlock_(block); // FormulaRefs.js
          const shape = formulaShapeSignature_(block);
          if (!shape.gradeCols) { state.done[block] = true; state.skipped.push(block); Logger.log('[REFRESH ' + block + '] no Grade columns yet (not migrated) - skipped.'); }
          else if (props.getProperty(FORMULA_SHAPE_PROP_PREFIX_ + block) === shape.sig) { state.chk[block] = true; state.sig[block] = shape.sig; Logger.log('[REFRESH ' + block + '] structure unchanged - checking the table rows next.'); }
          else { portableResetProgressForBlock_(block); state.pending[block] = true; state.reuse[block] = false; state.sig[block] = shape.sig; state.step[block] = 0; state.iters[block] = 0; Logger.log('[REFRESH ' + block + '] structure changed (or never built) - rebuilding the formula tables.'); } // FormulaPortableRollout.js
        } else {
          // 2. rebuild: one step at a time (each step has its own 4.5-minute budget)
          if (elapsed > 20 * 1000) break;
          const si = state.step[block] || 0;
          state.iters[block] = (state.iters[block] || 0) + 1;
          if (state.iters[block] > FORMULA_REFRESH_MAX_ITERS_) throw new Error('rebuild did not finish after ' + FORMULA_REFRESH_MAX_ITERS_ + ' runs');
          Logger.log('[REFRESH ' + block + '] step ' + (si + 1) + ' of ' + FORMULA_REFRESH_STEPS_.length + ': ' + FORMULA_REFRESH_STEPS_[si].name + ' ...');
          if (FORMULA_REFRESH_STEPS_[si].run(block, state.reuse[block])) {
            if (si + 1 >= FORMULA_REFRESH_STEPS_.length) {
              props.setProperty(FORMULA_SHAPE_PROP_PREFIX_ + block, state.sig[block]);
              state.done[block] = true; state.rebuilt.push(block); delete state.pending[block];
              Logger.log('[REFRESH ' + block + '] rebuilt - structure saved.');
            } else { state.step[block] = si + 1; }
          }
        }
        state.fails[block] = 0;
      } catch (err) {
        state.fails[block] = (state.fails[block] || 0) + 1;
        Logger.log('[REFRESH ' + block + '] ERROR (attempt ' + state.fails[block] + ' of 3): ' + err);
        if (state.fails[block] >= 3) { state.failed[block] = String(err).slice(0, 300); Logger.log('[REFRESH ' + block + '] giving up for tonight.'); }
      }
      formulaRefreshSaveState_(state);
    }
    const remaining = state.order.filter(function (b) { return !state.done[b] && !state.failed[b]; });
    if (!remaining.length) {
      formulaRefreshRemoveContinuation_();
      props.deleteProperty(FORMULA_REFRESH_STATE_PROP_);
      const failed = Object.keys(state.failed);
      Logger.log('[REFRESH] FINISHED. Rebuilt: ' + (state.rebuilt.join(', ') || 'none') + '. Skipped (not migrated): ' + (state.skipped.join(', ') || 'none') + '. ' + (failed.length ? 'FAILED: ' + failed.map(function (b) { return b + ' (' + state.failed[b] + ')'; }).join('; ') + '.' : 'No failures.'));
    } else {
      formulaRefreshSaveState_(state);
      Logger.log('[REFRESH] ' + Object.keys(state.done).length + ' of ' + state.order.length + ' Block(s) checked; next: ' + remaining[0] + '. Continues in 5 minutes.');
    }
  } finally {
    releasePropertyLock_(FORMULA_REFRESH_LOCK_KEY_); // Utilities.js
  }
}

/** Run ONCE from the editor: installs the daily (about 1 a.m.) trigger. */
function installFormulaTablesNightlyRefresh() {
  requireEditorContext_();
  if (ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === FORMULA_REFRESH_DAILY_FN_; })) { Logger.log('[REFRESH] the nightly trigger is already installed.'); return; }
  ScriptApp.newTrigger(FORMULA_REFRESH_DAILY_FN_).timeBased().atHour(1).everyDays(1).create();
  Logger.log('[REFRESH] nightly trigger installed (about 1 a.m., the script\'s time zone).');
}
function removeFormulaTablesNightlyRefresh() {
  requireEditorContext_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === FORMULA_REFRESH_DAILY_FN_) ScriptApp.deleteTrigger(t); });
  Logger.log('[REFRESH] nightly trigger removed.');
}

/** Starts a full refresh run right now. */
function refreshFormulaTablesNow() {
  requireEditorContext_();
  if (formulaRefreshBegin_()) formulaRefreshAutoResume_();
}

function showFormulaRefreshStatus() {
  requireEditorContext_();
  const state = formulaRefreshLoadState_();
  if (!state) { Logger.log('[REFRESH STATUS] no refresh run in progress.'); return; }
  state.order.forEach(function (b) {
    Logger.log('[REFRESH STATUS] ' + b + ': ' + (state.done[b] ? 'checked' : state.failed[b] ? 'FAILED (' + state.failed[b] + ')' : state.pending[b] ? 'rebuilding (step ' + ((state.step[b] || 0) + 1) + ' of ' + FORMULA_REFRESH_STEPS_.length + ')' : 'waiting'));
  });
}

function stopFormulaTablesRefresh() {
  requireEditorContext_();
  formulaRefreshRemoveContinuation_();
  PropertiesService.getScriptProperties().deleteProperty(FORMULA_REFRESH_STATE_PROP_);
  Logger.log('[REFRESH] current run abandoned. The nightly trigger (if installed) will start a fresh one.');
}
