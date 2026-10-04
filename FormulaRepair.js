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

// ---------------------------------------------------------------------------------------------------------------------------
// STRAY EMPTY COLUMNS (2026-10-04): failed Marks-migration runs on BANIKHET left blank columns (no header, no data) between the subject
// columns - one run inserted a column for a Grade formula, was cut off, and the next run inserted another. This removes ONLY columns that are
// completely empty (blank header, no value, no formula in any row) and that are not a placeholder right after a "- Max Marks" column (those wait
// for their Grade formula, which applyMarksSheets<Block>() writes). Safe to repeat.
//   previewRemoveStrayEmptyColumnsBanikhet() / applyRemoveStrayEmptyColumnsBanikhet()   - FormulaRepair.js
//   previewRemoveStrayEmptyColumnsAllBlocks()                                           - read-only scan of every Block
// ---------------------------------------------------------------------------------------------------------------------------
function removeStrayEmptyColumnsForBlock_(block, apply) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' stray empty columns, ' + block + ': ';
  const start = Date.now();
  let sheetsAffected = 0, found = 0, removed = 0, stopped = false;
  const sheets = ss.getSheets().filter(function (sh) { return sh.getName().indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class') === 0; }); // Markscode.js
  for (let si = 0; si < sheets.length; si++) {
    if (apply && Date.now() - start > 4 * 60 * 1000) { stopped = true; break; }
    const sh = sheets[si];
    const lc = sh.getLastColumn(), lastRow = sh.getLastRow();
    if (lc < 2) continue;
    const hv = sh.getRange(1, 1, 1, lc).getValues()[0];
    const hf = sh.getRange(1, 1, 1, lc).getFormulas()[0];
    const candidates = [];
    for (let i = 1; i < lc; i++) {
      if (String(hv[i] === null ? '' : hv[i]).trim() !== '' || hf[i]) continue;
      if (/ - Max Marks$/.test(String(hv[i - 1] || ''))) continue; // a placeholder waiting for its Grade formula
      candidates.push(i);
    }
    if (!candidates.length) continue;
    // keep only the columns that are empty in EVERY row (value and formula)
    const empty = [];
    if (lastRow < 2) candidates.forEach(function (i) { empty.push(i); });
    else {
      const vals = sh.getRange(2, 1, lastRow - 1, lc).getValues();
      candidates.forEach(function (i) {
        for (let r = 0; r < vals.length; r++) if (vals[r][i] !== '' && vals[r][i] !== null) return;
        const fs = sh.getRange(2, i + 1, lastRow - 1, 1).getFormulas();
        for (let r = 0; r < fs.length; r++) if (fs[r][0]) return;
        empty.push(i);
      });
    }
    if (!empty.length) { Logger.log(label + sh.getName() + ': ' + candidates.length + ' blank-header column(s) hold data - left alone.'); continue; }
    sheetsAffected++; found += empty.length;
    Logger.log(label + sh.getName() + ': ' + empty.length + ' empty column(s) at ' + empty.map(function (i) { return marksColLetter_(i); }).join(', ') + (apply ? ' - removing' : ' (preview)') + '.'); // Markscode.js
    if (apply) {
      for (let k = empty.length - 1; k >= 0; k--) { // right to left so earlier positions stay valid
        if (Date.now() - start > 4 * 60 * 1000) { stopped = true; break; }
        sh.deleteColumn(empty[k] + 1); removed++;
      }
      if (stopped) break;
    }
  }
  Logger.log(label + sheets.length + ' Marks sheet(s) scanned, ' + sheetsAffected + ' with stray empty columns, ' + found + ' empty column(s) ' + (apply ? 'found, ' + removed + ' removed' : 'found (preview - nothing changed)') + (stopped ? ' - STOPPED EARLY, run again.' : '.'));
  if (apply && removed) { SpreadsheetApp.flush(); clearAllCaches_(); } // Utilities.js
  return found;
}
function previewRemoveStrayEmptyColumnsBanikhet() { requireEditorContext_(); removeStrayEmptyColumnsForBlock_('BANIKHET', false); }
function applyRemoveStrayEmptyColumnsBanikhet()   { requireEditorContext_(); removeStrayEmptyColumnsForBlock_('BANIKHET', true); }
function previewRemoveStrayEmptyColumnsAllBlocks() {
  requireEditorContext_();
  let total = 0;
  DUMMY_MARKS_BLOCKS_.forEach(function (b) { try { total += removeStrayEmptyColumnsForBlock_(b, false); } catch (e) { Logger.log('[STRAY] ' + b + ': ERROR ' + e); } }); // GenerateDummyMarks.js
  Logger.log('[STRAY] scan finished: ' + total + ' empty column(s) in all Blocks together.');
}

/** Removes the stray empty columns from every Block that has them (BANIKHET and GAROLA at the time of writing). Time-budgeted; run again if it says it stopped early. Safe to repeat. */
function applyRemoveStrayEmptyColumnsAllBlocks() {
  requireEditorContext_();
  const start = Date.now();
  let total = 0, stopped = false;
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 3.5 * 60 * 1000) { stopped = true; break; }
    try { total += removeStrayEmptyColumnsForBlock_(DUMMY_MARKS_BLOCKS_[i], true); } catch (e) { Logger.log('[STRAY] ' + DUMMY_MARKS_BLOCKS_[i] + ': ERROR ' + e); }
  }
  Logger.log('[STRAY] ' + total + ' empty column(s) found and removed' + (stopped ? ' - time budget reached, run again to finish the remaining Blocks.' : ' - ALL DONE.'));
}
function applyRemoveStrayEmptyColumnsGarola() { requireEditorContext_(); removeStrayEmptyColumnsForBlock_('GAROLA', true); }
