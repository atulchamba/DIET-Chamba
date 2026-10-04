/**
 * ============================================================
 * ONE-TIME MARKS SHEETS MIGRATION (MarksSheetsMigration.js) - 2026-10-01
 * ============================================================
 * Two changes to every Marks_Class<N> sheet in every Block spreadsheet:
 *   1. Section / Gender / Social Category: the numeric codes (1,2,3...) become text
 *      (A-E / Male-Female-Transgender / SC-ST-OBC-General) - maps in Markscode.js
 *      (MARKS_SECTION_LABELS_ etc.). The Students sheet keeps its codes.
 *   2. A "<Subject> - Grade" column after every "<Subject> - Max Marks" column: ONE spilling
 *      header-cell formula per Subject (subjectGradeHeaderFormula_, Markscode.js) that shows
 *      Below Basic (0-40%) / Basic (40-60%) / Proficient (60-80%) / Advanced (80-100%).
 * New rows/sheets already get both from the code (ensureRosterRows_, getOrCreateMarksSheet_).
 *
 * Same convention as SchoolMergeMigration.js: run by hand from the editor, one Block at a
 * time; every PREVIEW is read-only. Both steps are IDEMPOTENT (text stays text, an existing
 * Grade column is skipped), so a run that stops on the time budget is simply run again.
 *
 *   previewMarksSheets<Block>()  -> read the log
 *   applyMarksSheets<Block>()    -> do it for that Block
 * AFTER ALL 15 BLOCKS: rebuild the MarksRollup (resetMarksRollupBackfill()+startMarksRollupBackfill())
 * - its stored cells are keyed by the old Section codes - and clearAllCaches_ runs here per Block.
 * TRY ONE SMALL BLOCK FIRST (e.g. Tissa) and open a Marks_Class sheet to check the Grade column.
 * ============================================================
 */

const MARKS_SHEETS_MIGRATION_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // 4.5 min (was 5): FormulaRolloutAuto.js may start it up to ~20s into a trigger run

function marksSheetsMigrationForBlock_(block, apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' Marks sheets, ' + block + ': ';
  const start = Date.now();
  const codes = schoolCodesInBlocks_([block]); // ReportsCode.js
  if (!codes.length) { Logger.log(label + 'no Schools in this Block - nothing to do.'); return true; }
  const ss = getDataSpreadsheetForSchool_(codes[0]); // Markscode.js
  const prefix = MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class';
  const sheets = ss.getSheets().filter(function (s) { return s.getName().indexOf(prefix) === 0; });
  const labelCols = [
    { header: 'Section', map: MARKS_SECTION_LABELS_ },
    { header: 'Gender', map: MARKS_GENDER_LABELS_ },
    { header: 'Social Category', map: MARKS_SOCIAL_CATEGORY_LABELS_ }
  ];
  let cellsChanged = 0, gradeColsAdded = 0, gradeHeadersUpgraded = 0, sheetsDone = 0, stoppedEarly = false;

  for (let si = 0; si < sheets.length; si++) {
    if (Date.now() - start > MARKS_SHEETS_MIGRATION_TIME_BUDGET_MS_) { stoppedEarly = true; Logger.log(label + 'time budget reached before ' + sheets[si].getName() + ' - run this again to continue.'); break; }
    const sheet = sheets[si];
    const lastRow = sheet.getLastRow();
    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    const ts0 = Date.now(); // timing of each phase of this sheet is logged at its end (BANIKHET was slow and we need to see which call)
    // 1. codes -> text
    labelCols.forEach(function (lc) {
      const ci = headers.indexOf(lc.header);
      if (ci === -1 || lastRow < 2) return;
      const range = sheet.getRange(2, ci + 1, lastRow - 1, 1);
      const values = range.getValues();
      let changed = 0;
      const out = values.map(function (r) {
        const next = marksCodeToLabel_(lc.map, r[0]);
        if (next !== String(r[0] === null || r[0] === undefined ? '' : r[0]).trim()) changed++;
        else return [r[0]]; // already text/blank - leave the cell exactly as it was
        return [next];
      });
      if (changed) {
        cellsChanged += changed;
        if (apply) range.setValues(out);
      }
    });

    const tLabels = Date.now() - ts0;
    // 2. Grade columns - done with as FEW calls as possible. Each Grade header is an array formula, and writing the headers one at a time made
    // Sheets recalculate every existing Grade formula of the sheet on each write; on a big Block (BANIKHET, Class 11/12: ~25 columns) one such
    // write took long enough to time out (2026-10-04). So:
    //   a) every Max Marks column with no Grade column after it gets a BLANK column inserted (cheap: no formula yet),
    //   b) then ALL header formulas of the sheet are written together, in ONE call: the Grade formula for each blank column that follows a
    //      Max Marks column (just inserted here, or by an earlier run that was cut off), and the follow-the-subject formula for any old Grade
    //      header that still has its title typed in.
    const fillGradeHeaders = function () {
      const lc = sheet.getLastColumn();
      const hv = sheet.getRange(1, 1, 1, lc).getValues()[0];
      const hf = sheet.getRange(1, 1, 1, lc).getFormulas()[0];
      const row = hv.map(function (v, i) { return hf[i] ? hf[i] : v; }); // formulas stay formulas, values stay values
      let filled = 0, upgraded = 0;
      for (let i = 1; i < hv.length - 1; i++) {
        if (!/ - Max Marks$/.test(String(hv[i] || ''))) continue;
        const subj = String(hv[i - 1] || '');
        if (String(hv[i]).replace(/ - Max Marks$/, '') !== subj) continue; // not the usual marks|max pair - leave alone
        if (hv[i + 1] === '') { row[i + 1] = subjectGradeHeaderFormula_(subj, i - 1, i); filled++; } // Markscode.js
        else if (isGradeColName_(hv[i + 1]) && String(hf[i + 1]).indexOf('& " - Grade"') === -1) { row[i + 1] = subjectGradeHeaderFormula_(subj, i - 1, i); upgraded++; }
      }
      if ((filled || upgraded) && apply) sheet.getRange(1, 1, 1, lc).setValues([row]); // setValues, NOT setFormulas: setFormulas turns plain header text into formulas ("=Student ID") - that corrupted BANIKHET (2026-10-04); setValues keeps text as text and still makes "=..." strings formulas
      return { filled: filled, upgraded: upgraded };
    };
    const tf1 = Date.now();
    const first = fillGradeHeaders(); // leftovers of a cut-off run, and old typed-in titles
    const tFill1 = Date.now() - tf1;
    gradeHeadersUpgraded += first.upgraded;
    if (apply) gradeColsAdded += first.filled;

    const toAdd = [];
    for (let i = 1; i < headers.length; i++) {
      const h = String(headers[i] || '');
      if (!/ - Max Marks$/.test(h)) continue;
      const subject = h.replace(/ - Max Marks$/, '');
      if (headers[i - 1] !== subject) continue; // not the usual marks|max pair - leave alone
      if (headers[i + 1] === subjectGradeColName_(subject) || headers[i + 1] === '') continue; // already has its Grade column (or a blank one waiting for its formula)
      toAdd.push({ subject: subject, maxIdx: i });
    }
    toAdd.reverse(); // right to left so earlier positions stay valid
    const ti0 = Date.now();
    let addedHere = 0, cutShort = false;
    for (let k = 0; k < toAdd.length; k++) {
      if (apply && Date.now() - start > MARKS_SHEETS_MIGRATION_TIME_BUDGET_MS_) { cutShort = true; break; }
      gradeColsAdded++; addedHere++;
      if (apply) sheet.insertColumnsAfter(toAdd[k].maxIdx + 1, 1);
    }
    const tIns = Date.now() - ti0;
    const tf2 = Date.now();
    if (apply && addedHere) fillGradeHeaders(); // the formulas for the columns just inserted - ONE call
    const tFill2 = Date.now() - tf2;
    Logger.log(label + sheet.getName() + ' timing: read/convert labels ' + tLabels + ' ms; header check/fix ' + tFill1 + ' ms; ' + addedHere + ' column insert(s) ' + tIns + ' ms; header formulas ' + tFill2 + ' ms; sheet ' + sheet.getMaxRows() + ' x ' + sheet.getMaxColumns() + '.');
    if (cellsChanged || toAdd.length || first.filled) Logger.log(label + sheet.getName() + ': ' + (addedHere + (apply ? first.filled : 0)) + ' Grade column(s) ' + (apply ? 'added' : 'to add') + (toAdd.length > addedHere ? ' (' + (toAdd.length - addedHere) + ' more waiting)' : '') + (cutShort ? ' - time budget reached mid-sheet, run again to continue.' : '.'));
    if (cutShort) { stoppedEarly = true; break; }
    sheetsDone++;
  }
  Logger.log(label + sheetsDone + '/' + sheets.length + ' sheet(s) checked, ' + cellsChanged + ' Section/Gender/Category cell(s) ' + (apply ? 'converted' : 'to convert') + ', ' + gradeColsAdded + ' Grade column(s) ' + (apply ? 'added' : 'to add') + ', ' + gradeHeadersUpgraded + ' Grade header(s) ' + (apply ? 'upgraded' : 'to upgrade') + (stoppedEarly ? ' - STOPPED EARLY, run again.' : '.'));
  if (apply && (cellsChanged || gradeColsAdded || gradeHeadersUpgraded)) { SpreadsheetApp.flush(); clearAllCaches_(); } // Utilities.js
  return !stoppedEarly; // true = every sheet checked (used by FormulaRollout.js)
}

// One pair per Block, same names as buildAllConsolidatedTables<Block>() (ReportsTableBuilders.js).
function previewMarksSheetsBanikhet()   { requireEditorContext_(); marksSheetsMigrationForBlock_('BANIKHET', false); }
function applyMarksSheetsBanikhet()     { requireEditorContext_(); marksSheetsMigrationForBlock_('BANIKHET', true); }
function previewMarksSheetsBharmour()   { requireEditorContext_(); marksSheetsMigrationForBlock_('BHARMOUR', false); }
function applyMarksSheetsBharmour()     { requireEditorContext_(); marksSheetsMigrationForBlock_('BHARMOUR', true); }
function previewMarksSheetsChamba()     { requireEditorContext_(); marksSheetsMigrationForBlock_('CHAMBA', false); }
function applyMarksSheetsChamba()       { requireEditorContext_(); marksSheetsMigrationForBlock_('CHAMBA', true); }
function previewMarksSheetsChowari()    { requireEditorContext_(); marksSheetsMigrationForBlock_('CHOWARI', false); }
function applyMarksSheetsChowari()      { requireEditorContext_(); marksSheetsMigrationForBlock_('CHOWARI', true); }
function previewMarksSheetsGarola()     { requireEditorContext_(); marksSheetsMigrationForBlock_('GAROLA', false); }
function applyMarksSheetsGarola()       { requireEditorContext_(); marksSheetsMigrationForBlock_('GAROLA', true); }
function previewMarksSheetsGehra()      { requireEditorContext_(); marksSheetsMigrationForBlock_('GEHRA', false); }
function applyMarksSheetsGehra()        { requireEditorContext_(); marksSheetsMigrationForBlock_('GEHRA', true); }
function previewMarksSheetsHardaspura() { requireEditorContext_(); marksSheetsMigrationForBlock_('HARDASPURA', false); }
function applyMarksSheetsHardaspura()   { requireEditorContext_(); marksSheetsMigrationForBlock_('HARDASPURA', true); }
function previewMarksSheetsKalhel()     { requireEditorContext_(); marksSheetsMigrationForBlock_('KALHEL', false); }
function applyMarksSheetsKalhel()       { requireEditorContext_(); marksSheetsMigrationForBlock_('KALHEL', true); }
function previewMarksSheetsKiani()      { requireEditorContext_(); marksSheetsMigrationForBlock_('KIANI', false); }
function applyMarksSheetsKiani()        { requireEditorContext_(); marksSheetsMigrationForBlock_('KIANI', true); }
function previewMarksSheetsMehla()      { requireEditorContext_(); marksSheetsMigrationForBlock_('MEHLA', false); }
function applyMarksSheetsMehla()        { requireEditorContext_(); marksSheetsMigrationForBlock_('MEHLA', true); }
function previewMarksSheetsPangi()      { requireEditorContext_(); marksSheetsMigrationForBlock_('PANGI', false); }
function applyMarksSheetsPangi()        { requireEditorContext_(); marksSheetsMigrationForBlock_('PANGI', true); }
function previewMarksSheetsSalooni()    { requireEditorContext_(); marksSheetsMigrationForBlock_('SALOONI', false); }
function applyMarksSheetsSalooni()      { requireEditorContext_(); marksSheetsMigrationForBlock_('SALOONI', true); }
function previewMarksSheetsSihunta()    { requireEditorContext_(); marksSheetsMigrationForBlock_('SIHUNTA', false); }
function applyMarksSheetsSihunta()      { requireEditorContext_(); marksSheetsMigrationForBlock_('SIHUNTA', true); }
function previewMarksSheetsSundla()     { requireEditorContext_(); marksSheetsMigrationForBlock_('SUNDLA', false); }
function applyMarksSheetsSundla()       { requireEditorContext_(); marksSheetsMigrationForBlock_('SUNDLA', true); }
function previewMarksSheetsTissa()      { requireEditorContext_(); marksSheetsMigrationForBlock_('TISSA', false); }
function applyMarksSheetsTissa()        { requireEditorContext_(); marksSheetsMigrationForBlock_('TISSA', true); }
