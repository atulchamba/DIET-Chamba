/**
 * ============================================================
 * ADD HEADINGS TO THE FORMULA-TABLE HELPER SHEETS (FormulaHelperHeadings.js) - 2026-10-03
 * ============================================================
 * The helper sheets GradeBandHelperF (FormulaTables.js) and GradeBandHelper2F (FormulaTablesBlock.js) were first built
 * with a title in row 1 and the QUERY results starting in row 2, with no column headings. The builders now write
 * row 1 = "Class | Subject" title, row 2 = headings (Cluster | Gender | Category | Exam ID | Band | Count), row 3 = the QUERY.
 *
 * This retrofits the helper sheets that were built BEFORE that change, IN PLACE, without rebuilding anything: it inserts
 * one row under the titles (Sheets moves the QUERY formulas down by itself and re-points every formula in the tables that
 * reads the helper) and writes the headings into the new row. Safe to repeat - a sheet that already has headings is skipped.
 *
 *   addGradeBandHelperHeadingsPangi()      - this file
 *   addGradeBandHelperHeadingsChamba()     - this file
 *   addGradeBandHelperHeadingsAllBlocks()  - this file; every Block, resumable: run it again until the log says ALL DONE
 * ============================================================
 */

function addHelperHeadingsForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const jobs = [
    { sheet: FORMULA_TABLE_HELPER_SHEET_, heads: ['Cluster', 'Exam ID', 'Band', 'Count'], probe: FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_ },   // FormulaTables.js
    { sheet: FORMULA_TABLE_HELPER2_SHEET_, heads: ['Cluster', 'Gender', 'Category', 'Exam ID', 'Band', 'Count'], probe: GRADE_BAND_TABLE_SHEET_NAMES_.block + 'F' } // FormulaTablesBlock.js / ReportsCode.js
  ];
  let changed = 0;
  jobs.forEach(function (job) {
    const sh = ss.getSheetByName(job.sheet);
    if (!sh || sh.getLastColumn() < 1) return;
    const lastCol = sh.getLastColumn();
    const row2 = sh.getRange(2, 1, 1, lastCol).getFormulas()[0];
    if (!row2.some(function (f) { return /^=QUERY\(/i.test(String(f)); })) return; // already has headings (or is empty)
    sh.insertRowAfter(1); // the QUERY formulas move to row 3; references to them from the tables are shifted by Sheets
    const titles = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const head = titles.map(function () { return ''; });
    titles.forEach(function (t, k) { if (String(t) !== '') job.heads.forEach(function (h, i) { head[k + i] = h; }); });
    sh.getRange(2, 1, 1, lastCol).setValues([head]);
    sh.setFrozenRows(2);
    sh.getRange(1, 1, 2, lastCol).setFontWeight('bold');
    SpreadsheetApp.flush();
    changed++;
    // sanity check: a table formula that reads this helper must now point at row 3 and below
    const probeSheet = ss.getSheetByName(job.probe);
    if (probeSheet && probeSheet.getLastRow() >= 2) {
      const f = probeSheet.getRange(2, 1, 1, probeSheet.getLastColumn()).getFormulas()[0].filter(String)[0] || '';
      if (f && f.indexOf("'" + job.sheet + "'!") !== -1 && !/\$3:\$/.test(f)) {
        Logger.log('[HEADINGS] ' + block + ': WARNING - "' + job.probe + '" still points at row 2 of "' + job.sheet + '" (' + f.slice(0, 120) + '...). Rebuild this Block with rolloutFormulaTables<Block>() (FormulaRollout.js).');
      }
    }
  });
  return changed;
}

function addGradeBandHelperHeadingsPangi()  { requireEditorContext_(); Logger.log('[HEADINGS] PANGI: ' + addHelperHeadingsForBlock_('PANGI') + ' helper sheet(s) updated.'); }
function addGradeBandHelperHeadingsChamba() { requireEditorContext_(); Logger.log('[HEADINGS] CHAMBA: ' + addHelperHeadingsForBlock_('CHAMBA') + ' helper sheet(s) updated.'); }

function addGradeBandHelperHeadingsAllBlocks() {
  requireEditorContext_();
  const start = Date.now();
  let updated = 0, checked = 0, stopped = false;
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 4 * 60 * 1000) { stopped = true; break; }
    const block = DUMMY_MARKS_BLOCKS_[i];
    try { const n = addHelperHeadingsForBlock_(block); updated += n; if (n) Logger.log('[HEADINGS] ' + block + ': ' + n + ' helper sheet(s) updated.'); }
    catch (e) { Logger.log('[HEADINGS] ' + block + ': ERROR ' + e); }
    checked++;
  }
  Logger.log('[HEADINGS] ' + checked + ' Block(s) checked, ' + updated + ' helper sheet(s) updated' + (stopped ? ' - time budget reached, run this again to continue.' : ' - ALL DONE.'));
}
