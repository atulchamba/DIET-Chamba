/**
 * ============================================================
 * REPAIR DAMAGED MARKS-SHEET HEADERS (FormulaRepair.js) - 2026-10-04
 * ============================================================
 * BUG (mine, fixed the same day): MarksSheetsMigration.js wrote a Marks_ClassN header row with setFormulas(); setFormulas turns EVERY text into a
 * formula, so headers such as "Student ID" became the formula "=Student ID" (shown as #ERROR! / #NAME?) in every sheet where that write ran
 * (BANIKHET, from about 00:30 on 4 Oct). The data rows were not touched, but the marks entry and the reports find columns by header name, so
 * they cannot work for such a sheet until the headers are restored.
 *
 * The formula still contains the original text, so nothing is lost: for every header cell that holds a formula which is NOT one of our Grade
 * array formulas (those always start with "={"), the "=" is removed and the text put back as plain text. The Grade formulas are left as they are
 * and recalculate by themselves once the headers they read are text again. Safe to repeat: a clean sheet changes nothing.
 *
 *   previewRepairMarksHeadersBanikhet()    - lists what it would restore; changes nothing
 *   applyRepairMarksHeadersBanikhet()      - restores the headers
 *   previewRepairMarksHeadersAllBlocks()   - read-only scan of every Block for the same damage
 *   applyRepairMarksHeadersAllBlocks()     - repairs every Block that has it (run again if it says it stopped early)
 * After a repair run applyMarksSheets<Block>() (MarksSheetsMigration.js) once more to fill any blank Grade columns that were waiting.
 * ============================================================
 */

function repairMarksHeadersForBlock_(block, apply) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' header repair, ' + block + ': ';
  let scanned = 0, sheetsDamaged = 0, cellsDamaged = 0;
  ss.getSheets().forEach(function (sh) {
    if (sh.getName().indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class') !== 0) return; // Markscode.js
    const lc = sh.getLastColumn();
    if (lc < 1) return;
    scanned++;
    const range = sh.getRange(1, 1, 1, lc);
    const hf = range.getFormulas()[0];
    const hv = range.getValues()[0];
    const fixed = hv.slice();
    const restored = [];
    for (let i = 0; i < lc; i++) {
      const f = hf[i];
      if (!f) continue;
      if (/^=\s*\{/.test(f)) { fixed[i] = f; continue; } // one of our Grade array formulas - keep it as a formula
      fixed[i] = f.replace(/^=/, '');                    // a header that was turned into a formula - put the text back
      restored.push(fixed[i]);
    }
    if (!restored.length) return;
    sheetsDamaged++; cellsDamaged += restored.length;
    Logger.log(label + sh.getName() + ': ' + restored.length + ' header(s) ' + (apply ? 'restored' : 'to restore') + ', e.g. ' + JSON.stringify(restored.slice(0, 6)));
    if (apply) range.setValues([fixed]); // setValues: text stays text, "={...}" strings stay formulas
  });
  if (apply && cellsDamaged) { SpreadsheetApp.flush(); clearAllCaches_(); } // Utilities.js
  Logger.log(label + scanned + ' Marks sheet(s) checked, ' + sheetsDamaged + ' damaged, ' + cellsDamaged + ' header cell(s) ' + (apply ? 'restored.' : 'to restore (preview - nothing changed).'));
  return cellsDamaged;
}

function previewRepairMarksHeadersBanikhet() { requireEditorContext_(); repairMarksHeadersForBlock_('BANIKHET', false); }
function applyRepairMarksHeadersBanikhet()   { requireEditorContext_(); repairMarksHeadersForBlock_('BANIKHET', true); }

function repairMarksHeadersAllBlocks_(apply) {
  const start = Date.now();
  let total = 0, checked = 0, stopped = false;
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 4 * 60 * 1000) { stopped = true; break; }
    try { total += repairMarksHeadersForBlock_(DUMMY_MARKS_BLOCKS_[i], apply); } catch (e) { Logger.log('[HEADER REPAIR] ' + DUMMY_MARKS_BLOCKS_[i] + ': ERROR ' + e); }
    checked++;
  }
  Logger.log('[HEADER REPAIR] ' + checked + ' Block(s) checked, ' + total + ' damaged header cell(s) ' + (apply ? 'restored' : 'found') + (stopped ? ' - time budget reached, run again to continue.' : ' - ALL DONE.'));
}
function previewRepairMarksHeadersAllBlocks() { requireEditorContext_(); repairMarksHeadersAllBlocks_(false); }
function applyRepairMarksHeadersAllBlocks()   { requireEditorContext_(); repairMarksHeadersAllBlocks_(true); }
