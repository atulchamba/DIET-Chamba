/**
 * ============================================================
 * FORMULA TABLES - ONE-FUNCTION-PER-BLOCK ROLLOUT (FormulaRollout.js) - 2026-10-02
 * ============================================================
 * Runs, for ONE Block, everything the Pangi/Chamba pilot did by hand, one step per run:
 *   1. Marks sheets migration           (MarksSheetsMigration.js - text labels + Grade columns)
 *   2. Cluster grade table              (FormulaTables.js        - GradeBandByClusterF)
 *   3. Block / Gender / Category tables (FormulaTablesBlock.js   - scope "block")
 *   4. Cluster Gender / Category tables (FormulaTablesBlock.js   - scope "cluster")
 *   5. Comparison with the script-built tables (log only)
 * Each run does the CURRENT step only (every step has its own 4.5-5 minute budget, so two steps in one run could hit
 * Apps Script's 6-minute limit). When a step finishes the log says so and the next run moves on; when a step is not
 * finished (time budget) the next run simply continues it. Keep running the SAME function until the log says
 * "ALL STEPS DONE". Progress is a Script Property, FT_ROLLOUT_<BLOCK>.
 *
 *   rolloutFormulaTables<Block>()   - this file; one per Block (PANGI and CHAMBA were done by hand)
 *
 * For BANIKHET and TISSA first run stopConsolidatedTablesBuild() (ReportsCode.js) - the script-built tables' rebuild
 * loop is still working in those two spreadsheets - and startConsolidatedTablesBuild() (ReportsCode.js) afterwards.
 * ============================================================
 */

const FORMULA_ROLLOUT_STEPS_ = [
  { name: 'Marks sheets migration (text labels + Grade columns)', run: function (b) { return marksSheetsMigrationForBlock_(b, true); } }, // MarksSheetsMigration.js
  { name: 'Cluster grade table (GradeBandByClusterF)', run: function (b) { return buildGradeBandByClusterFormulasForBlock_(b); } }, // FormulaTables.js
  { name: 'Block, Gender and Category tables', run: function (b) { return buildGradeBandFormulaTablesForBlock_(b, 'block'); } }, // FormulaTablesBlock.js
  { name: 'Cluster Gender and Category tables', run: function (b) { return buildGradeBandFormulaTablesForBlock_(b, 'cluster'); } }, // FormulaTablesBlock.js
  { name: 'Comparison with the script-built tables (log only)', run: function (b) {
      compareGradeBandByClusterFormulasForBlock_(b); // FormulaTables.js
      compareGradeBandFormulaTablesForBlock_(b, 'block'); // FormulaTablesBlock.js
      compareGradeBandFormulaTablesForBlock_(b, 'cluster');
      formulaShapeStore_(b); // FormulaRefresh.js - remember this structure so the nightly refresh does not rebuild the Block needlessly
      return true;
    } }
];

function formulaRolloutForBlock_(block) {
  const props = PropertiesService.getScriptProperties();
  const key = 'FT_ROLLOUT_' + block;
  let idx = Number(props.getProperty(key) || '0');
  if (!(idx >= 0 && idx < FORMULA_ROLLOUT_STEPS_.length)) idx = 0;
  const step = FORMULA_ROLLOUT_STEPS_[idx];
  Logger.log('[ROLLOUT ' + block + '] step ' + (idx + 1) + ' of ' + FORMULA_ROLLOUT_STEPS_.length + ': ' + step.name + ' ...');
  const finished = step.run(block);
  if (!finished) {
    Logger.log('[ROLLOUT ' + block + '] step ' + (idx + 1) + ' NOT finished yet - run the same function again to continue it.');
    return false;
  }
  if (idx + 1 >= FORMULA_ROLLOUT_STEPS_.length) {
    props.deleteProperty(key);
    Logger.log('[ROLLOUT ' + block + '] ALL STEPS DONE. Read the COMPARE lines above; the Block is ready.');
    return true; // whole Block finished (used by FormulaRolloutAuto.js)
  }
  props.setProperty(key, String(idx + 1));
  Logger.log('[ROLLOUT ' + block + '] step ' + (idx + 1) + ' finished. Run the same function again for step ' + (idx + 2) + ': ' + FORMULA_ROLLOUT_STEPS_[idx + 1].name + '.');
  return false;
}

function rolloutFormulaTablesBanikhet()   { requireEditorContext_(); formulaRolloutForBlock_('BANIKHET'); }
function rolloutFormulaTablesBharmour()   { requireEditorContext_(); formulaRolloutForBlock_('BHARMOUR'); }
function rolloutFormulaTablesChowari()    { requireEditorContext_(); formulaRolloutForBlock_('CHOWARI'); }
function rolloutFormulaTablesGarola()     { requireEditorContext_(); formulaRolloutForBlock_('GAROLA'); }
function rolloutFormulaTablesGehra()      { requireEditorContext_(); formulaRolloutForBlock_('GEHRA'); }
function rolloutFormulaTablesHardaspura() { requireEditorContext_(); formulaRolloutForBlock_('HARDASPURA'); }
function rolloutFormulaTablesKalhel()     { requireEditorContext_(); formulaRolloutForBlock_('KALHEL'); }
function rolloutFormulaTablesKiani()      { requireEditorContext_(); formulaRolloutForBlock_('KIANI'); }
function rolloutFormulaTablesMehla()      { requireEditorContext_(); formulaRolloutForBlock_('MEHLA'); }
function rolloutFormulaTablesSalooni()    { requireEditorContext_(); formulaRolloutForBlock_('SALOONI'); }
function rolloutFormulaTablesSihunta()    { requireEditorContext_(); formulaRolloutForBlock_('SIHUNTA'); }
function rolloutFormulaTablesSundla()     { requireEditorContext_(); formulaRolloutForBlock_('SUNDLA'); }
function rolloutFormulaTablesTissa()      { requireEditorContext_(); formulaRolloutForBlock_('TISSA'); }
function rolloutFormulaTablesChamba()     { requireEditorContext_(); formulaRolloutForBlock_('CHAMBA'); }
function rolloutFormulaTablesPangi()      { requireEditorContext_(); formulaRolloutForBlock_('PANGI'); }

/**
 * Compares EVERY formula table of a Block with its script-built twin (cluster grade table, Block / Gender / Category tables, Cluster Gender /
 * Category tables) - log only, changes nothing. Needs the formula tables to have been built for that Block (rolloutFormulaTables<Block>()).
 */
function compareAllFormulaTablesForBlock_(block) {
  compareGradeBandByClusterFormulasForBlock_(block);        // FormulaTables.js
  compareGradeBandFormulaTablesForBlock_(block, 'block');   // FormulaTablesBlock.js
  compareGradeBandFormulaTablesForBlock_(block, 'cluster'); // FormulaTablesBlock.js
}
function compareAllFormulaTablesBanikhet()   { requireEditorContext_(); compareAllFormulaTablesForBlock_('BANIKHET'); }
function compareAllFormulaTablesBharmour()   { requireEditorContext_(); compareAllFormulaTablesForBlock_('BHARMOUR'); }
function compareAllFormulaTablesChamba()     { requireEditorContext_(); compareAllFormulaTablesForBlock_('CHAMBA'); }
function compareAllFormulaTablesChowari()    { requireEditorContext_(); compareAllFormulaTablesForBlock_('CHOWARI'); }
function compareAllFormulaTablesGarola()     { requireEditorContext_(); compareAllFormulaTablesForBlock_('GAROLA'); }
function compareAllFormulaTablesGehra()      { requireEditorContext_(); compareAllFormulaTablesForBlock_('GEHRA'); }
function compareAllFormulaTablesHardaspura() { requireEditorContext_(); compareAllFormulaTablesForBlock_('HARDASPURA'); }
function compareAllFormulaTablesKalhel()     { requireEditorContext_(); compareAllFormulaTablesForBlock_('KALHEL'); }
function compareAllFormulaTablesKiani()      { requireEditorContext_(); compareAllFormulaTablesForBlock_('KIANI'); }
function compareAllFormulaTablesMehla()      { requireEditorContext_(); compareAllFormulaTablesForBlock_('MEHLA'); }
function compareAllFormulaTablesPangi()      { requireEditorContext_(); compareAllFormulaTablesForBlock_('PANGI'); }
function compareAllFormulaTablesSalooni()    { requireEditorContext_(); compareAllFormulaTablesForBlock_('SALOONI'); }
function compareAllFormulaTablesSihunta()    { requireEditorContext_(); compareAllFormulaTablesForBlock_('SIHUNTA'); }
function compareAllFormulaTablesSundla()     { requireEditorContext_(); compareAllFormulaTablesForBlock_('SUNDLA'); }
function compareAllFormulaTablesTissa()      { requireEditorContext_(); compareAllFormulaTablesForBlock_('TISSA'); }
