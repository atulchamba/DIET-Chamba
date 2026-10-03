/**
 * ============================================================
 * REMOVE LEFTOVER FORMULAS FROM THE SCRIPT-BUILT TABLES (FormulaCleanup.js) - 2026-10-04
 * ============================================================
 * The script-built consolidated tables (GradeBandBy*, GradeBandGenderBy*, GradeBandCategoryBy*, SubjectAvgBy*, ClassStrengthBy*) hold plain VALUES
 * that the script writes. BANIKHET's GradeBandGenderByCluster still had a leftover giant LET(...) formula in cell L1 (from the formula-based
 * experiment of September) that reads every Marks sheet and spills a duplicate of the table into columns L:U. Sheets recalculates it on EVERY
 * structural change to any Marks sheet, which made each column insert/delete there take ~70 seconds and made BANIKHET's migration time out.
 *
 * This finds formula cells in those script-built table sheets and - only on apply - clears just that one cell (the spilled copy disappears with it).
 * The script's own values are never touched. Safe to repeat.
 *
 *   previewClearLeftoverTableFormulasBanikhet()   - lists them; changes nothing
 *   applyClearLeftoverTableFormulasBanikhet()     - clears them
 *   previewClearLeftoverTableFormulasAllBlocks()  - read-only scan of every Block for the same leftovers
 * ============================================================
 */

function scriptTableSheetNames_() {
  const names = {};
  [GRADE_BAND_TABLE_SHEET_NAMES_, SUBJECT_AVG_TABLE_SHEET_NAMES_, CLASS_STRENGTH_TABLE_SHEET_NAMES_].forEach(function (m) { // ReportsCode.js
    Object.keys(m).forEach(function (k) { names[m[k]] = true; });
  });
  Object.keys(GRADE_BAND_CROSS_TABLE_DEFS_).forEach(function (ck) { // ReportsCode.js
    const sn = GRADE_BAND_CROSS_TABLE_DEFS_[ck].sheetNames;
    Object.keys(sn).forEach(function (k) { names[sn[k]] = true; });
  });
  return Object.keys(names);
}

/** Returns the number of leftover formula cells found (and cleared when apply). */
function clearLeftoverTableFormulasForBlock_(block, apply) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const label = '[LEFTOVER ' + block + '] ';
  let found = 0, cleared = 0;
  scriptTableSheetNames_().forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 1 || lastCol < 1) return;
    for (let r = 1; r <= lastRow; r += 3000) {
      const n = Math.min(3000, lastRow - r + 1);
      const fs = sh.getRange(r, 1, n, lastCol).getFormulas();
      for (let i = 0; i < n; i++) for (let j = 0; j < lastCol; j++) {
        if (!fs[i][j]) continue;
        found++;
        const cell = sh.getRange(r + i, j + 1);
        Logger.log(label + '"' + name + '" ' + cell.getA1Notation() + ': ' + fs[i][j].replace(/\s+/g, ' ').slice(0, 110) + '...' + (apply ? ' -> clearing' : ''));
        if (apply) { cell.clearContent(); cleared++; }
      }
    }
  });
  Logger.log(label + found + ' leftover formula cell(s) found' + (apply ? ', ' + cleared + ' cleared.' : ' (preview - nothing changed).'));
  return found;
}

function previewClearLeftoverTableFormulasBanikhet() { requireEditorContext_(); clearLeftoverTableFormulasForBlock_('BANIKHET', false); }
function applyClearLeftoverTableFormulasBanikhet()   { requireEditorContext_(); clearLeftoverTableFormulasForBlock_('BANIKHET', true); }

/** Read-only scan of every Block. Stops at ~4 minutes; run again for the rest (it starts from the first Block each time, so use the log). */
function previewClearLeftoverTableFormulasAllBlocks() {
  requireEditorContext_();
  const start = Date.now();
  let total = 0;
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 4 * 60 * 1000) { Logger.log('[LEFTOVER] time budget reached before ' + DUMMY_MARKS_BLOCKS_[i] + '.'); break; }
    try { total += clearLeftoverTableFormulasForBlock_(DUMMY_MARKS_BLOCKS_[i], false); }
    catch (e) { Logger.log('[LEFTOVER ' + DUMMY_MARKS_BLOCKS_[i] + '] ERROR ' + e); }
  }
  Logger.log('[LEFTOVER] scan finished: ' + total + ' leftover formula cell(s) in total.');
}
