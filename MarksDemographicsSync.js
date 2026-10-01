/**
 * ============================================================
 * MARKS DEMOGRAPHICS SYNC (MarksDemographicsSync.js) - 2026-10-02
 * ============================================================
 * Every Marks_ClassN row keeps its own copy of the student's Gender and Social Category, taken when the row was
 * created (ensureRosterRows_, Markscode.js). If the Students sheet is corrected later, those copies go stale, and
 * the formula tables (FormulaTablesBlock.js) - which count by the copy on the Marks row - then disagree with the
 * script-built tables, which read the Students sheet (CHAMBA: 2 ST students in Class 12).
 *
 * This copies the CURRENT Gender / Social Category from the Students sheet (same Block spreadsheet, matched by
 * Student ID) onto the Marks rows, as TEXT (A.. / Male.. / SC..). Conservative: a blank in the Students sheet never
 * overwrites a value on a Marks row (it is only counted and reported). Nothing else on the rows changes.
 *
 * Run by hand from the editor, one Block at a time: previewSyncMarksDemographics<Block>() reads and logs only;
 * applySyncMarksDemographics<Block>() writes. Safe to repeat. Re-run it whenever the Students sheet's Gender or
 * Social Category is corrected in bulk.
 * ============================================================
 */

function syncMarksDemographicsForBlock_(block, apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' demographics sync, ' + block + ': ';
  const start = Date.now();
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const stuSheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.js
  if (!stuSheet) { Logger.log(label + 'no Students sheet in this Block\'s spreadsheet.'); return; }
  const sv = stuSheet.getDataRange().getValues();
  const sh = sv[0];
  const sId = sh.indexOf('Student ID'), sGe = sh.indexOf('Gender'), sCa = sh.indexOf('Social Category');
  if (sId === -1) { Logger.log(label + 'Students sheet has no "Student ID" column.'); return; }

  const gender = {}, category = {};
  sv.slice(1).forEach(function (r) {
    const id = normalizeCode_(r[sId]); // Markscode.js
    if (!id) return;
    if (sGe !== -1 && !gender.hasOwnProperty(id)) gender[id] = marksCodeToLabel_(MARKS_GENDER_LABELS_, r[sGe]); // Markscode.js
    if (sCa !== -1 && !category.hasOwnProperty(id)) category[id] = marksCodeToLabel_(MARKS_SOCIAL_CATEGORY_LABELS_, r[sCa]);
  });

  let sheetsDone = 0, rowsScanned = 0, genderChanged = 0, categoryChanged = 0, skippedBlankInStudents = 0, noStudent = 0, stoppedEarly = false;
  const sheets = ss.getSheets().filter(function (s) { return s.getName().indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class') === 0; });
  for (let si = 0; si < sheets.length; si++) {
    if (Date.now() - start > MARKS_SHEETS_MIGRATION_TIME_BUDGET_MS_) { stoppedEarly = true; Logger.log(label + 'time budget reached before ' + sheets[si].getName() + ' - run this again to continue.'); break; }
    const sheet = sheets[si];
    const lastRow = sheet.getLastRow();
    sheetsDone++;
    if (lastRow < 2) continue;
    const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const mId = hdr.indexOf('Student ID'), mGe = hdr.indexOf('Gender'), mCa = hdr.indexOf('Social Category');
    if (mId === -1) continue;
    const n = lastRow - 1;
    const ids = sheet.getRange(2, mId + 1, n, 1).getValues();
    const apply1 = function (mCol, source, tag) {
      if (mCol === -1) return 0;
      const range = sheet.getRange(2, mCol + 1, n, 1);
      const vals = range.getValues();
      let changed = 0;
      for (let r = 0; r < n; r++) {
        const id = normalizeCode_(ids[r][0]);
        if (!source.hasOwnProperty(id)) { noStudent++; continue; }
        const want = source[id], have = String(vals[r][0] === null ? '' : vals[r][0]).trim();
        if (want === '') { if (have !== '') skippedBlankInStudents++; continue; }
        if (want !== have) { vals[r][0] = want; changed++; }
      }
      if (changed && apply) range.setValues(vals);
      return changed;
    };
    rowsScanned += n;
    genderChanged += apply1(mGe, gender, 'gender');
    categoryChanged += apply1(mCa, category, 'category');
  }
  Logger.log(label + sheetsDone + '/' + sheets.length + ' sheet(s), ' + rowsScanned + ' row(s) scanned: ' + genderChanged + ' Gender cell(s) ' + (apply ? 'updated' : 'to update') + ', ' + categoryChanged + ' Social Category cell(s) ' + (apply ? 'updated' : 'to update') + '; ' + skippedBlankInStudents + ' cell(s) left alone because the Students sheet is blank; ' + noStudent + ' lookup(s) with no matching student' + (stoppedEarly ? ' - STOPPED EARLY, run again.' : '.'));
  if (apply && (genderChanged || categoryChanged)) { SpreadsheetApp.flush(); clearAllCaches_(); } // Utilities.js
}

function previewSyncMarksDemographicsBanikhet()   { requireEditorContext_(); syncMarksDemographicsForBlock_('BANIKHET', false); }
function applySyncMarksDemographicsBanikhet()     { requireEditorContext_(); syncMarksDemographicsForBlock_('BANIKHET', true); }
function previewSyncMarksDemographicsBharmour()   { requireEditorContext_(); syncMarksDemographicsForBlock_('BHARMOUR', false); }
function applySyncMarksDemographicsBharmour()     { requireEditorContext_(); syncMarksDemographicsForBlock_('BHARMOUR', true); }
function previewSyncMarksDemographicsChamba()     { requireEditorContext_(); syncMarksDemographicsForBlock_('CHAMBA', false); }
function applySyncMarksDemographicsChamba()       { requireEditorContext_(); syncMarksDemographicsForBlock_('CHAMBA', true); }
function previewSyncMarksDemographicsChowari()    { requireEditorContext_(); syncMarksDemographicsForBlock_('CHOWARI', false); }
function applySyncMarksDemographicsChowari()      { requireEditorContext_(); syncMarksDemographicsForBlock_('CHOWARI', true); }
function previewSyncMarksDemographicsGarola()     { requireEditorContext_(); syncMarksDemographicsForBlock_('GAROLA', false); }
function applySyncMarksDemographicsGarola()       { requireEditorContext_(); syncMarksDemographicsForBlock_('GAROLA', true); }
function previewSyncMarksDemographicsGehra()      { requireEditorContext_(); syncMarksDemographicsForBlock_('GEHRA', false); }
function applySyncMarksDemographicsGehra()        { requireEditorContext_(); syncMarksDemographicsForBlock_('GEHRA', true); }
function previewSyncMarksDemographicsHardaspura() { requireEditorContext_(); syncMarksDemographicsForBlock_('HARDASPURA', false); }
function applySyncMarksDemographicsHardaspura()   { requireEditorContext_(); syncMarksDemographicsForBlock_('HARDASPURA', true); }
function previewSyncMarksDemographicsKalhel()     { requireEditorContext_(); syncMarksDemographicsForBlock_('KALHEL', false); }
function applySyncMarksDemographicsKalhel()       { requireEditorContext_(); syncMarksDemographicsForBlock_('KALHEL', true); }
function previewSyncMarksDemographicsKiani()      { requireEditorContext_(); syncMarksDemographicsForBlock_('KIANI', false); }
function applySyncMarksDemographicsKiani()        { requireEditorContext_(); syncMarksDemographicsForBlock_('KIANI', true); }
function previewSyncMarksDemographicsMehla()      { requireEditorContext_(); syncMarksDemographicsForBlock_('MEHLA', false); }
function applySyncMarksDemographicsMehla()        { requireEditorContext_(); syncMarksDemographicsForBlock_('MEHLA', true); }
function previewSyncMarksDemographicsPangi()      { requireEditorContext_(); syncMarksDemographicsForBlock_('PANGI', false); }
function applySyncMarksDemographicsPangi()        { requireEditorContext_(); syncMarksDemographicsForBlock_('PANGI', true); }
function previewSyncMarksDemographicsSalooni()    { requireEditorContext_(); syncMarksDemographicsForBlock_('SALOONI', false); }
function applySyncMarksDemographicsSalooni()      { requireEditorContext_(); syncMarksDemographicsForBlock_('SALOONI', true); }
function previewSyncMarksDemographicsSihunta()    { requireEditorContext_(); syncMarksDemographicsForBlock_('SIHUNTA', false); }
function applySyncMarksDemographicsSihunta()      { requireEditorContext_(); syncMarksDemographicsForBlock_('SIHUNTA', true); }
function previewSyncMarksDemographicsSundla()     { requireEditorContext_(); syncMarksDemographicsForBlock_('SUNDLA', false); }
function applySyncMarksDemographicsSundla()       { requireEditorContext_(); syncMarksDemographicsForBlock_('SUNDLA', true); }
function previewSyncMarksDemographicsTissa()      { requireEditorContext_(); syncMarksDemographicsForBlock_('TISSA', false); }
function applySyncMarksDemographicsTissa()        { requireEditorContext_(); syncMarksDemographicsForBlock_('TISSA', true); }
