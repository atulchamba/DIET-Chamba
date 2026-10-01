/**
 * ============================================================
 * ONE-TIME DATA MIGRATION UTILITIES (DataMigrations.gs)
 * ============================================================
 * Two unrelated one-off maintenance jobs, bundled here because both are
 * "run once by hand from the editor, then forget about it" - same
 * disposable-file convention as GenerateDummyMarks.gs/RunImportsPerBlock.gs/
 * Setupblockspreadsheets.gs. Delete this file once both jobs have been run
 * everywhere they're needed; it has no role in serving the app afterward.
 *
 * JOB 1 - Stream backfill for Class 11/12 + dummy-data repair (2026-09-11):
 *   Companion to the studentTakesSubject_/subjectStreamMatches_ fix in
 *   Markscode.gs, which stopped a Stream-scoped Compulsory subject (e.g.
 *   "Public Administration" appearing as 3 separate Subjects-sheet rows,
 *   one per Arts/Science/Commerce, each with its own per-exam Maximum
 *   Marks) from silently enrolling every student in every Stream's row.
 *   That fix only works once each Class 11/12 student actually has a
 *   Stream value - see assignRandomStreamsForBlock_. Existing DUMMY marks
 *   rows for those two Classes were written before the fix, so their
 *   Stream-scoped subject cells may hold a value/Maximum-Marks pair from
 *   the wrong Stream - see fixClass1112MarksForStreamsForBlock_, which
 *   ONLY ever touches rows whose "Last Updated By" is DUMMY_MARKER_
 *   (GenerateDummyMarks.gs) - a real Teacher-saved row is never modified.
 *   This is deliberately narrower/faster than the full
 *   regenerateDummyDataThenRollups() pipeline (GenerateDummyMarks.gs):
 *   it only touches Classes 11-12 and only corrects existing rows in
 *   place instead of deleting and rewriting everything. It does NOT
 *   refresh MarksRollup/DistrictAverageRollup - those only update via a
 *   real saveMarksGrid call or the backfill functions, so run
 *   resetMarksRollupBackfill()+startMarksRollupBackfill() and the
 *   District equivalents (ReportsCode.gs) afterward, same as always.
 *
 * JOB 2 - Legacy pre-primary Marks sheet rename (2026-09-11):
 *   The 2026-09-05 PP3/PP2/PP1 rename (see classSortValue_'s comment,
 *   Markscode.gs) changed how pre-primary Classes are IDENTIFIED in code
 *   (formerly -3/-2/-1), but never renamed the Marks_Class<N> sheet TABS
 *   that were already created under the old scheme - those are still
 *   literally named "Marks_Class-1"/"Marks_Class-2"/"Marks_Class-3" in
 *   each Block spreadsheet (and the central one, for any Block not yet
 *   onboarded to its own). Left as-is, marksSheetName_ would never find
 *   them again (it now asks for "Marks_ClassPP1" etc.) and would silently
 *   create a brand new, empty sheet alongside the old one on next use.
 *   renameLegacyPrePrimaryMarksSheets() renames the old tabs in place so
 *   their existing data carries over under the name the code now expects.
 *
 * JOB 3 - Subject column rename, generic (2026-09-12):
 *   Companion to a Subjects-sheet rename (Subject Name column, changed by
 *   hand) - Marks_Class<N> sheets' own column headers don't auto-rename
 *   when a Subjects-sheet row's Name changes (same gap that broke EVS
 *   once before, see CLAUDE.md's Key Learnings), so the OLD column name
 *   has to be renamed in place too, everywhere it exists, or every report
 *   would start reading zero data for it. renameSubjectColumnEverywhere_()
 *   does this across every Block (plus the central spreadsheet) - but
 *   SKIPS (and logs) any sheet where the NEW name already exists alongside
 *   the OLD one, since renaming there would create two identically-named
 *   columns - the exact duplicate-column bug this project spent a long
 *   session fixing earlier this same day. That case needs a human decision
 *   (which column's data to actually keep, via diagnoseSubjectColumnOverlapEverywhere_/
 *   resolveSubjectColumnDuplicateEverywhere_) rather than an automatic merge.
 *   Two rename jobs use this generic core so far: "Science and Technology"
 *   -> "Science" (renameScienceAndTechnologyColumns() etc.) and
 *   "Environmental Studies (EVS)" -> "EVS" (renameEVSColumns() etc.).
 *
 * JOB 4 - Orphaned Marks_Class<N> column cleanup, generic (2026-09-12):
 *   A column left over in Marks_ClassN sheets with NO corresponding
 *   Subject Name in the Subjects sheet at all (found by hand while
 *   reviewing sheets during the JOB 3 EVS work) - unlike JOB 3, there's no
 *   "new name" to rename into, just a diagnose-then-delete-if-still-empty
 *   pair (diagnoseOrphanedSubjectColumnEverywhere_/
 *   deleteEmptySubjectColumnEverywhere_). Currently used for the orphaned
 *   "Social Science / Social Studies" column
 *   (diagnoseSocialScienceOrphanColumn()/deleteSocialScienceOrphanColumnIfEmpty()).
 */

// ============================================================
// JOB 1 - Stream backfill (Students) + dummy marks repair (Marks_Class11/12)
// ============================================================

const STREAM_VALUES_ = ['Arts', 'Science', 'Commerce'];
// Only Classes 11-12 have Stream-specific Subjects-sheet rows today - see
// the live "Public Administration" example (3 rows, one per Stream) this
// whole job exists to fix. Extend this list if another Class later gets
// its own Stream-scoped subjects.
const STREAM_TARGET_CLASSES_ = ['11', '12'];

/**
 * Ensures a "Stream" column exists on this Block's Students sheet, then
 * randomly assigns Arts/Science/Commerce to every ACTIVE Class 11/12
 * student whose Stream cell is currently blank (never overwrites a Stream
 * that's already set, so re-running this is safe). Returns the number of
 * students newly assigned.
 */
function assignRandomStreamsForBlock_(block) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const id = blockMap[block.trim().toLowerCase()];
  if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return 0; }

  let ss;
  try {
    ss = SpreadsheetApp.openById(id);
  } catch (e) {
    Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
    return 0;
  }

  const sheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.gs
  if (!sheet) { Logger.log('Block "' + block + '": no "' + MARKS_CONFIG.STUDENTS_SHEET + '" sheet - skipping.'); return 0; }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) { Logger.log('Block "' + block + '": Students sheet has no data rows - skipping.'); return 0; }

  let headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idx = colIndexes_(headers, ['Class', 'Status']); // Markscode.gs
  let idxStream = headers.indexOf('Stream');
  if (idxStream === -1) {
    idxStream = headers.length;
    sheet.getRange(1, idxStream + 1).setValue('Stream');
    Logger.log('Block "' + block + '": added new "Stream" column to Students sheet at column ' + (idxStream + 1) + '.');
  }

  // Re-read the full data range AFTER any column insert above, so the
  // Stream column (existing or freshly added) is included.
  const width = Math.max(lastCol, idxStream + 1);
  const data = sheet.getRange(2, 1, lastRow - 1, width).getValues();

  let assigned = 0;
  data.forEach(row => {
    if (String(row[idx['Status']] || '').trim().toLowerCase() !== 'active') return;
    const classNum = normalizeClassNum_(row[idx['Class']]); // Markscode.gs
    if (STREAM_TARGET_CLASSES_.indexOf(classNum) === -1) return;
    if (String(row[idxStream] || '').trim() !== '') return; // never overwrite an existing Stream
    row[idxStream] = STREAM_VALUES_[Math.floor(Math.random() * STREAM_VALUES_.length)];
    assigned++;
  });

  if (assigned > 0) {
    sheet.getRange(2, 1, data.length, width).setValues(data);
  }
  Logger.log('Block "' + block + '": assigned Stream to ' + assigned + ' Class ' + STREAM_TARGET_CLASSES_.join('/') + ' student(s).');
  return assigned;
}

/**
 * For Marks_Class11 and Marks_Class12 in this Block, finds every Subject
 * Name that has more than one Subjects-sheet row for that (Class, Exam)
 * AND at least one of those rows has a non-blank Stream - i.e. exactly the
 * "Public Administration"-style collision studentTakesSubject_/
 * subjectStreamMatches_ (Markscode.gs) now resolves per-student. For every
 * DUMMY row (Last Updated By === DUMMY_MARKER_, GenerateDummyMarks.gs -
 * a real Teacher-saved row is NEVER touched) touching one of those Subject
 * Names, re-derives which Stream-specific row actually matches that
 * student (using the Stream assigned by assignRandomStreamsForBlock_) and
 * rewrites the shared column + its paired "<Subject> - Max Marks" column
 * to match - or clears both if the student's Stream doesn't match any of
 * the candidates. Returns the number of cells corrected.
 */
function fixClass1112MarksForStreamsForBlock_(block) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const id = blockMap[block.trim().toLowerCase()];
  if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return 0; }

  let ss;
  try {
    ss = SpreadsheetApp.openById(id);
  } catch (e) {
    Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
    return 0;
  }

  const studentsSheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.gs
  if (!studentsSheet) { Logger.log('Block "' + block + '": no "' + MARKS_CONFIG.STUDENTS_SHEET + '" sheet - skipping.'); return 0; }

  // Student ID -> Stream, for every student in this Block (built fresh so
  // it reflects any Stream just assigned by assignRandomStreamsForBlock_).
  const sHeaders = studentsSheet.getRange(1, 1, 1, studentsSheet.getLastColumn()).getValues()[0];
  const sIdx = colIndexes_(sHeaders, ['Student ID']); // Markscode.gs
  const idxStream = sHeaders.indexOf('Stream');
  const streamByStudentId = {};
  if (idxStream !== -1 && studentsSheet.getLastRow() > 1) {
    studentsSheet.getRange(2, 1, studentsSheet.getLastRow() - 1, studentsSheet.getLastColumn()).getValues().forEach(r => {
      const sid = normalizeCode_(r[sIdx['Student ID']]); // Markscode.gs
      if (sid) streamByStudentId[sid] = String(r[idxStream] || '').trim();
    });
  }

  let totalFixed = 0;
  STREAM_TARGET_CLASSES_.forEach(classNum => {
    totalFixed += fixOneClassMarksForStreams_(ss, block, classNum, streamByStudentId);
  });
  return totalFixed;
}

/** Per-(Class,ExamName) cache within one fixClass1112MarksForStreamsForBlock_ call - avoids recomputing getSubjectsForClassExam_/filterSubjectsForExam_ once per row. */
function fixOneClassMarksForStreams_(ss, block, classNum, streamByStudentId) {
  const sheetName = marksSheetName_(classNum); // Markscode.gs
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) { Logger.log('Block "' + block + '": no "' + sheetName + '" sheet - nothing to fix.'); return 0; }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return 0;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idx = colIndexes_(headers, ['Student ID', 'Exam Name', 'Last Updated By']); // Markscode.gs
  const idxMigrated = headers.indexOf('Migrated');
  const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const affectedGroupsByExamName = {}; // examName -> { subjectName: [subjectRow, ...] }
  let fixed = 0;

  data.forEach(row => {
    if (String(row[idx['Last Updated By']] || '').trim() !== DUMMY_MARKER_) return; // GenerateDummyMarks.gs - never touch a real Teacher-saved row
    const examName = String(row[idx['Exam Name']] || '').trim();
    if (!examName) return;

    if (!affectedGroupsByExamName[examName]) {
      affectedGroupsByExamName[examName] = computeAffectedSubjectGroups_(classNum, examName);
    }
    const affected = affectedGroupsByExamName[examName];
    const subjectNames = Object.keys(affected);
    if (subjectNames.length === 0) return;

    const studentId = normalizeCode_(row[idx['Student ID']]); // Markscode.gs
    const stream = streamByStudentId[studentId] || '';
    const isMigratedRow = idxMigrated !== -1 && row[idxMigrated] === 'Migrated';

    subjectNames.forEach(subjectName => {
      const ci = headers.indexOf(subjectName);
      const maxCi = headers.indexOf(subjectMaxMarksColName_(subjectName)); // Markscode.gs
      if (ci === -1) return;

      const match = affected[subjectName].find(c => subjectStreamMatches_({ stream: stream }, c)); // Markscode.gs
      if (match) {
        row[ci] = isMigratedRow ? 'Migrated' : dummyMarkValue_(match.maxMarks); // GenerateDummyMarks.gs
        if (maxCi !== -1) row[maxCi] = match.maxMarks;
      } else {
        // Student's Stream (still blank, or doesn't match any candidate) -
        // not actually enrolled in any of the Stream-duplicated rows for
        // this Subject Name, so the cell shouldn't hold a value at all.
        row[ci] = '';
        if (maxCi !== -1) row[maxCi] = '';
      }
      fixed++;
    });
  });

  if (fixed > 0) sheet.getRange(2, 1, data.length, lastCol).setValues(data);
  Logger.log('Block "' + block + '", ' + sheetName + ': corrected ' + fixed + ' cell(s) across Stream-duplicated subjects.');
  return fixed;
}

/**
 * Subject Names that have more than one Subjects-sheet row for this
 * (Class, Exam) with at least one non-blank Stream - the exact shape of
 * the "Public Administration" collision. Mirrors the SAME
 * getSubjectsForClassExam_ + filterSubjectsForExam_ pipeline the real app
 * and the dummy generator both use (Markscode.gs/GenerateDummyMarks.gs),
 * so the candidate list here matches what originally produced these rows -
 * falls back to the unfiltered list (with a warning) if the Exam is no
 * longer active, since filterSubjectsForExam_ needs the Exam object.
 */
function computeAffectedSubjectGroups_(classNum, examName) {
  let subjects = getSubjectsForClassExam_(classNum, examName); // Markscode.gs
  const exam = getActiveExams().find(e => e.examName === examName); // Markscode.gs
  if (exam) {
    subjects = filterSubjectsForExam_(subjects, exam); // Markscode.gs
  } else {
    Logger.log('Class ' + classNum + ', Exam "' + examName + '": not currently active - using the unfiltered Subjects list (Exams.Subjects restriction, if any, can\'t be re-applied).');
  }

  const byName = {};
  subjects.forEach(s => { (byName[s.name] = byName[s.name] || []).push(s); });

  const affected = {};
  Object.keys(byName).forEach(name => {
    const rows = byName[name];
    if (rows.length > 1 && rows.some(r => r.stream)) affected[name] = rows;
  });
  return affected;
}

function fixStreamsAndMarksForBlock_(block) {
  const assigned = assignRandomStreamsForBlock_(block);
  const fixed = fixClass1112MarksForStreamsForBlock_(block);
  Logger.log('Block "' + block + '": DONE - ' + assigned + ' Stream(s) assigned, ' + fixed + ' Marks cell(s) corrected.');
}

// One manual per-Block entry point each (same convention as
// dummyMarksBanikhet() etc., GenerateDummyMarks.gs) in case the all-Blocks
// version below runs into Apps Script's 6-minute execution cap.
function fixStreamsBanikhet()   { requireEditorContext_(); fixStreamsAndMarksForBlock_('BANIKHET'); }
function fixStreamsBharmour()   { requireEditorContext_(); fixStreamsAndMarksForBlock_('BHARMOUR'); }
function fixStreamsChamba()     { requireEditorContext_(); fixStreamsAndMarksForBlock_('CHAMBA'); }
function fixStreamsChowari()    { requireEditorContext_(); fixStreamsAndMarksForBlock_('CHOWARI'); }
function fixStreamsGarola()     { requireEditorContext_(); fixStreamsAndMarksForBlock_('GAROLA'); }
function fixStreamsGehra()      { requireEditorContext_(); fixStreamsAndMarksForBlock_('GEHRA'); }
function fixStreamsHardaspura() { requireEditorContext_(); fixStreamsAndMarksForBlock_('HARDASPURA'); }
function fixStreamsKalhel()     { requireEditorContext_(); fixStreamsAndMarksForBlock_('KALHEL'); }
function fixStreamsKiani()      { requireEditorContext_(); fixStreamsAndMarksForBlock_('KIANI'); }
function fixStreamsMehla()      { requireEditorContext_(); fixStreamsAndMarksForBlock_('MEHLA'); }
function fixStreamsPangi()      { requireEditorContext_(); fixStreamsAndMarksForBlock_('PANGI'); }
function fixStreamsSalooni()    { requireEditorContext_(); fixStreamsAndMarksForBlock_('SALOONI'); }
function fixStreamsSihunta()    { requireEditorContext_(); fixStreamsAndMarksForBlock_('SIHUNTA'); }
function fixStreamsSundla()     { requireEditorContext_(); fixStreamsAndMarksForBlock_('SUNDLA'); }
function fixStreamsTissa()      { requireEditorContext_(); fixStreamsAndMarksForBlock_('TISSA'); }

/**
 * All 15 Blocks in one execution - try this first. Only touches Classes
 * 11-12 (unlike regenerateDummyDataThenRollups()'s full 12-Class sweep),
 * so it should comfortably fit under the 6-minute cap; if it doesn't,
 * Apps Script just throws a timeout partway through - safe to re-run
 * (assignRandomStreamsForBlock_ never overwrites an existing Stream, and
 * fixClass1112MarksForStreamsForBlock_ only ever recomputes from scratch,
 * never accumulates), or fall back to the 15 per-Block functions above for
 * whichever Blocks didn't finish.
 */
function fixStreamsAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(block => fixStreamsAndMarksForBlock_(block)); // GenerateDummyMarks.gs
  Logger.log('fixStreamsAllBlocks: all ' + DUMMY_MARKS_BLOCKS_.length + ' Blocks processed.');
}

/**
 * READ-ONLY diagnostic (2026-09-12) - the header Stream filter on Reports.html
 * (Subject-wise Average Marks / School Overview) still isn't filtering
 * Subjects correctly. Rather than keep guessing blind, this dumps the
 * ACTUAL live data both sides of that filter depend on, so the next fix is
 * grounded in what's really in the sheets right now:
 *   1. Every Subjects-sheet row whose Classes includes '11' or '12' -
 *      Subject Name, Compulsory, and Stream exactly as stored (a stray
 *      space or wrong case here is invisible in the Sheets UI but breaks
 *      subjectStreamMatches_'s comparison).
 *   2. How many Class 11/12 Students, per Block (plus the central
 *      spreadsheet), actually carry each distinct Stream value - including
 *      blank, so a Stream that exists in Subjects but was never actually
 *      assigned to any Student (or was assigned under a different string)
 *      shows up as zero here instead of silently producing empty charts.
 * Makes no changes at all.
 */
function diagnoseStreamFilterData() {
  requireEditorContext_();
  const raw = getAllSubjectsRaw_(); // Markscode.gs
  const headers = raw.headers;
  const idxName = headers.indexOf('Subject Name');
  const idxClasses = headers.indexOf('Classes');
  const idxCompulsory = headers.indexOf('Compulsory');
  const idxStream = headers.indexOf('Stream');
  Logger.log('--- Subjects sheet rows for Classes 11/12 ---');
  raw.rows.forEach(function (r) {
    const classesList = String(r[idxClasses] || '').split(';').map(function (s) { return s.trim(); });
    if (classesList.indexOf('11') === -1 && classesList.indexOf('12') === -1) return;
    const streamRaw = idxStream === -1 ? '(no Stream column)' : r[idxStream];
    Logger.log('Subject "' + r[idxName] + '" | Classes="' + r[idxClasses] + '" | Compulsory="' + (idxCompulsory === -1 ? '(no column)' : r[idxCompulsory]) + '" | Stream=[' + JSON.stringify(streamRaw) + ']');
  });

  Logger.log('--- Class 11/12 Student Stream value counts ---');
  const blockMap = getBlockDataMap_(); // Markscode.gs
  function tallyOne_(ss, label) {
    const sheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.gs
    if (!sheet) return;
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastRow < 2) return;
    const sheetHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const idxClass = sheetHeaders.indexOf('Class');
    const idxStreamS = sheetHeaders.indexOf('Stream');
    if (idxClass === -1) return;
    const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const counts = {};
    let matchedRows = 0;
    data.forEach(function (r) {
      const classNum = normalizeCode_(r[idxClass]); // Markscode.gs
      if (STREAM_TARGET_CLASSES_.indexOf(classNum) === -1) return;
      matchedRows++;
      const streamVal = idxStreamS === -1 ? '(no Stream column)' : '[' + JSON.stringify(r[idxStreamS]) + ']';
      counts[streamVal] = (counts[streamVal] || 0) + 1;
    });
    if (matchedRows === 0) return;
    Logger.log(label + ': ' + matchedRows + ' Class 11/12 Student row(s) - ' + Object.keys(counts).map(function (k) { return k + '=' + counts[k]; }).join(', '));
  }
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try { ss = SpreadsheetApp.openById(id); } catch (e) { Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e); return; }
    tallyOne_(ss, 'Block "' + block + '"');
  });
  tallyOne_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');
  Logger.log('diagnoseStreamFilterData: done.');
}

// ============================================================
// JOB 2 - Rename legacy pre-primary Marks sheets (-1/-2/-3 -> PP1/PP2/PP3)
// ============================================================

const LEGACY_PRE_PRIMARY_RENAME_MAP_ = {
  'Marks_Class-1': 'Marks_ClassPP1',
  'Marks_Class-2': 'Marks_ClassPP2',
  'Marks_Class-3': 'Marks_ClassPP3'
};

/**
 * Renames any old-scheme "Marks_Class-1/-2/-3" tabs to the current
 * "Marks_ClassPP1/PP2/PP3" naming (see this file's header comment) in ONE
 * spreadsheet. If the new name already exists too (e.g. a fresh empty one
 * got auto-created by getOrCreateMarksSheet_ after the code-side rename,
 * before this job ran), the old sheet is renamed to a "(legacy)"-suffixed
 * name instead of overwriting/deleting anything - flagged for manual
 * review rather than risking silently losing whichever sheet had real
 * data, since only a person can judge which one to keep/merge.
 */
function renameLegacyPrePrimaryMarksSheetsIn_(ss, label) {
  Object.keys(LEGACY_PRE_PRIMARY_RENAME_MAP_).forEach(oldName => {
    const sheet = ss.getSheetByName(oldName);
    if (!sheet) return; // nothing to rename here
    const newName = LEGACY_PRE_PRIMARY_RENAME_MAP_[oldName];
    if (ss.getSheetByName(newName)) {
      const fallback = oldName + ' (legacy, needs manual merge)';
      sheet.setName(fallback);
      Logger.log(label + ': "' + newName + '" already exists - renamed "' + oldName + '" to "' + fallback + '" instead. Review both sheets by hand before deleting either.');
      return;
    }
    sheet.setName(newName);
    Logger.log(label + ': renamed "' + oldName + '" to "' + newName + '".');
  });
}

/** Run once. Covers every Block's own spreadsheet plus the central spreadsheet (the fallback storage location for any Block not yet onboarded to its own - see getDataSpreadsheetForSchool_, Markscode.gs). */
function renameLegacyPrePrimaryMarksSheets() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    renameLegacyPrePrimaryMarksSheetsIn_(ss, 'Block "' + block + '"');
  });
  renameLegacyPrePrimaryMarksSheetsIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');
  Logger.log('renameLegacyPrePrimaryMarksSheets: done.');
}

/**
 * READ-ONLY diagnostic (2026-09-16) - renameLegacyPrePrimaryMarksSheets()
 * found zero "Marks_Class-1/-2/-3" tabs anywhere (every Block + central
 * logged nothing to rename), yet the consolidated tables built from
 * "Marks_ClassPP1/2/3" still come up empty for those three Classes. This
 * checks, per Block + central, whether EITHER naming scheme's sheet
 * exists at all and how many rows it has, to tell "sheet doesn't exist
 * yet" apart from "sheet exists under the expected name but is empty" or
 * "data is stuck under some other name entirely".
 */
function diagnosePrePrimaryMarksSheetsEverywhere() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const classSuffixes = ['PP1', 'PP2', 'PP3', '-1', '-2', '-3'];
  function check(ss, label) {
    classSuffixes.forEach(c => {
      const name = 'Marks_Class' + c;
      const sheet = ss.getSheetByName(name);
      Logger.log(label + ': "' + name + '" - ' + (sheet ? ('EXISTS, lastRow=' + sheet.getLastRow() + ', lastCol=' + sheet.getLastColumn()) : 'not found'));
    });
  }
  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    check(ss, 'Block "' + block + '"');
  });
  check(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');
  Logger.log('diagnosePrePrimaryMarksSheetsEverywhere: done.');
}

/**
 * READ-ONLY diagnostic (2026-09-16) - diagnosePrePrimaryMarksSheetsEverywhere
 * ruled out the legacy-sheet-name theory: every Block's Marks_ClassPP1/2/3
 * sheets already exist with hundreds of real rows each. So the "PP1/PP2/PP3
 * data missing from the script-built consolidated tables" symptom must come
 * from somewhere else - the next suspect is getSubjectsForClassExam_
 * (Markscode.gs), which only returns a Subject for a Class if the Subjects
 * sheet's "Classes" column (semicolon-separated) contains that Class's
 * EXACT string. If the Subjects sheet was set up before the PP3/PP2/PP1
 * rename and still lists the old encoding (or omits pre-primary entirely),
 * every Exam's subject list for classNum "PP1"/"PP2"/"PP3" comes back
 * empty, and computeSubjectAverageCellsForSchools_ (ReportsCode.gs) skips
 * every row for that Class regardless of how much real Marks data exists -
 * exactly matching the symptom. This logs, for every Subjects-sheet row,
 * its Classes column raw value, and separately confirms whether "PP1"/
 * "PP2"/"PP3" appear ANYWHERE in that column at all.
 */
function diagnoseSubjectsClassesColumnForPrePrimary() {
  requireEditorContext_();
  const raw = getAllSubjectsRaw_(); // Markscode.gs
  const headers = raw.headers;
  const idxName = headers.indexOf('Subject Name');
  const idxClasses = headers.indexOf('Classes');
  if (idxClasses === -1) { Logger.log('Subjects sheet has no "Classes" column at all (headers: ' + headers.join(', ') + ').'); return; }
  const ppTokensFound = { PP1: false, PP2: false, PP3: false };
  raw.rows.forEach(r => {
    const classesRaw = String(r[idxClasses] || '');
    const tokens = classesRaw.split(';').map(s => s.trim());
    ['PP1', 'PP2', 'PP3'].forEach(pp => { if (tokens.indexOf(pp) !== -1) ppTokensFound[pp] = true; });
    Logger.log('Subject "' + (idxName !== -1 ? r[idxName] : '?') + '" | Classes="' + classesRaw + '"');
  });
  Logger.log('Summary - PP1 found in any Classes column: ' + ppTokensFound.PP1 + ', PP2: ' + ppTokensFound.PP2 + ', PP3: ' + ppTokensFound.PP3);
  Logger.log('diagnoseSubjectsClassesColumnForPrePrimary: done (' + raw.rows.length + ' Subjects-sheet row(s) scanned).');
}

const PRE_PRIMARY_CLASS_TOKEN_RENAME_ = { '-1': 'PP1', '-2': 'PP2', '-3': 'PP3' };

/**
 * Fixes the root cause diagnosePrePrimaryMarksSheetsEverywhere/
 * diagnoseSubjectsClassesColumnForPrePrimary found (2026-09-16): the
 * Subjects sheet's "Classes" column (semicolon-separated per row) still
 * lists pre-primary Classes under the OLD "-1"/"-2"/"-3" encoding, never
 * updated by the 2026-09-05 PP3/PP2/PP1 rename (see classSortValue_'s
 * comment, Markscode.gs). getSubjectsForClassExam_ (Markscode.gs) matches
 * a Subjects row to a Class by an EXACT token match against this column,
 * so it finds ZERO Subjects for classNum "PP1"/"PP2"/"PP3" - the
 * consolidated tables (and the live Reports paths) then skip those three
 * Classes entirely, even though Marks_ClassPP1/2/3 already hold real data
 * (confirmed separately, diagnosePrePrimaryMarksSheetsEverywhere above).
 * Rewrites each Classes-column token "-1"/"-2"/"-3" in place to "PP1"/
 * "PP2"/"PP3", leaving every other token in that same cell untouched.
 */
function renamePrePrimaryClassesInSubjectsSheet() {
  requireEditorContext_();
  const sheet = mustGetSheet_(MARKS_CONFIG.SUBJECTS_SHEET); // Markscode.gs
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxClasses = headers.indexOf('Classes');
  if (idxClasses === -1) { Logger.log('Subjects sheet has no "Classes" column - nothing to do.'); return; }
  let changedRows = 0;
  for (let r = 1; r < values.length; r++) {
    const raw = String(values[r][idxClasses] || '');
    if (!raw) continue;
    const tokens = raw.split(';').map(s => s.trim());
    let changed = false;
    const renamed = tokens.map(t => {
      if (PRE_PRIMARY_CLASS_TOKEN_RENAME_[t]) { changed = true; return PRE_PRIMARY_CLASS_TOKEN_RENAME_[t]; }
      return t;
    });
    if (changed) {
      sheet.getRange(r + 1, idxClasses + 1).setValue(renamed.join(';'));
      changedRows++;
      Logger.log('Row ' + (r + 1) + ': Classes "' + raw + '" -> "' + renamed.join(';') + '"');
    }
  }
  clearMarksCaches_(); // Markscode.gs - Subjects sheet is cached (getAllSubjectsRaw_); without this, reports keep reading the pre-fix cached copy until it naturally expires
  Logger.log('renamePrePrimaryClassesInSubjectsSheet: done (' + changedRows + ' row(s) updated).');
}

// ============================================================
// JOB 3 - Subject column rename (Marks_Class<N> sheets, to match a
// Subjects-sheet Name rename) - GENERIC core (2026-09-12, generalized
// once the exact same need came up twice: "Science and Technology" ->
// "Science", then "Environmental Studies (EVS)" -> "EVS") + one set of
// thin, runnable wrapper functions per actual rename job below. Every
// core function scans ALL of a spreadsheet's Marks_Class<N> sheets
// (whichever Classes happen to have the old name - no need to know or
// guess which ones ahead of time), across every Block plus the central
// spreadsheet (the fallback storage location for any Block not yet
// onboarded to its own - see getDataSpreadsheetForSchool_, Markscode.gs).
// ============================================================

/**
 * Renames oldName (and its paired "... - Max Marks" column, see
 * subjectMaxMarksColName_, Markscode.gs) to newName in ONE spreadsheet's
 * every Marks_Class<N> sheet. Skips (and logs) a sheet where newName
 * already exists alongside oldName - run diagnoseSubjectColumnOverlap_
 * for that pair to see whether the two columns' data actually conflicts
 * before deciding how to reconcile them; never renames/merges
 * automatically in that case. Returns { renamed, skipped }.
 */
function renameSubjectColumnIn_(ss, label, oldName, newName) {
  let renamed = 0, skipped = 0;
  ss.getSheets().forEach(function (sheet) {
    const name = sheet.getName();
    if (name.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs - only Marks_Class<N> sheets
    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) return;
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const oldIdx = headers.indexOf(oldName);
    if (oldIdx === -1) return; // this sheet doesn't have the old column at all

    if (headers.indexOf(newName) !== -1) {
      Logger.log(label + ', ' + name + ': BOTH "' + oldName + '" and "' + newName + '" columns already exist - skipped. Decide by hand (see diagnoseSubjectColumnOverlap_) which column\'s data to keep before merging these.');
      skipped++;
      return;
    }

    sheet.getRange(1, oldIdx + 1).setValue(newName);
    const oldMaxName = subjectMaxMarksColName_(oldName); // Markscode.gs
    const newMaxName = subjectMaxMarksColName_(newName); // Markscode.gs
    const oldMaxIdx = headers.indexOf(oldMaxName);
    if (oldMaxIdx !== -1 && headers.indexOf(newMaxName) === -1) {
      sheet.getRange(1, oldMaxIdx + 1).setValue(newMaxName);
    }
    Logger.log(label + ', ' + name + ': renamed "' + oldName + '" to "' + newName + '".');
    renamed++;
  });
  return { renamed: renamed, skipped: skipped };
}

/** Runs renameSubjectColumnIn_ across every Block plus the central spreadsheet. jobLabel is just what gets printed in the final summary log line. */
function renameSubjectColumnEverywhere_(oldName, newName, jobLabel) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  let totalRenamed = 0, totalSkipped = 0;

  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    const result = renameSubjectColumnIn_(ss, 'Block "' + block + '"', oldName, newName);
    totalRenamed += result.renamed;
    totalSkipped += result.skipped;
  });

  const centralResult = renameSubjectColumnIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', oldName, newName);
  totalRenamed += centralResult.renamed;
  totalSkipped += centralResult.skipped;

  Logger.log(jobLabel + ': done - ' + totalRenamed + ' column(s) renamed, ' + totalSkipped + ' sheet(s) skipped (needs manual review - see log lines above for which ones).');
}

/**
 * READ-ONLY diagnostic - run this to understand a "BOTH... already exist"
 * skip from renameSubjectColumnEverywhere_ before deciding how to
 * reconcile it. Reports, per Marks_Class<N> sheet where oldName AND
 * newName both exist, how many (Student, Exam) rows have a value in ONLY
 * oldName, ONLY newName, BOTH with the SAME value (safe either way), BOTH
 * with DIFFERENT values (a real conflict - up to 5 examples logged per
 * sheet), or neither - plus how often the two columns' own "- Max Marks"
 * snapshot disagrees on a shared row (a sign they may be genuinely
 * different subject configurations, not just a naming duplicate of the
 * same one). Makes no changes at all.
 */
function diagnoseSubjectColumnOverlapIn_(ss, label, oldName, newName) {
  const oldMaxName = subjectMaxMarksColName_(oldName); // Markscode.gs
  const newMaxName = subjectMaxMarksColName_(newName); // Markscode.gs
  ss.getSheets().forEach(function (sheet) {
    const sheetName = sheet.getName();
    if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastCol === 0 || lastRow < 2) return;
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const oldIdx = headers.indexOf(oldName), newIdx = headers.indexOf(newName);
    if (oldIdx === -1 || newIdx === -1) return; // this sheet isn't one of the duplicated ones
    const oldMaxIdx = headers.indexOf(oldMaxName), newMaxIdx = headers.indexOf(newMaxName);
    const idxStudentId = headers.indexOf('Student ID'), idxExamName = headers.indexOf('Exam Name');

    const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    let onlyOld = 0, onlyNew = 0, bothSame = 0, bothDifferent = 0, neither = 0, maxMarksDiffer = 0;
    const sampleConflicts = [];
    data.forEach(function (row) {
      const oldVal = row[oldIdx], newVal = row[newIdx];
      const oldBlank = oldVal === '' || oldVal === null || oldVal === undefined;
      const newBlank = newVal === '' || newVal === null || newVal === undefined;
      if (oldBlank && newBlank) { neither++; return; }
      if (!oldBlank && newBlank) { onlyOld++; return; }
      if (oldBlank && !newBlank) { onlyNew++; return; }
      if (String(oldVal) === String(newVal)) {
        bothSame++;
      } else {
        bothDifferent++;
        if (sampleConflicts.length < 5) {
          sampleConflicts.push('Student ' + (idxStudentId !== -1 ? row[idxStudentId] : '?') + ', Exam ' + (idxExamName !== -1 ? row[idxExamName] : '?') + ': "' + oldName + '"=' + oldVal + ' vs "' + newName + '"=' + newVal);
        }
      }
      if (oldMaxIdx !== -1 && newMaxIdx !== -1 && row[oldMaxIdx] !== row[newMaxIdx]) maxMarksDiffer++;
    });

    Logger.log(label + ', ' + sheetName + ' (' + data.length + ' rows): only "' + oldName + '"=' + onlyOld + ', only "' + newName + '"=' + onlyNew + ', both same value=' + bothSame + ', BOTH DIFFERENT VALUES=' + bothDifferent + ', neither=' + neither + ', Max Marks differs on a shared row=' + maxMarksDiffer + (sampleConflicts.length ? ' | sample conflicts: ' + sampleConflicts.join(' ; ') : ''));
  });
}

/** Runs diagnoseSubjectColumnOverlapIn_ across every Block plus the central spreadsheet. */
function diagnoseSubjectColumnOverlapEverywhere_(oldName, newName, jobLabel) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    diagnoseSubjectColumnOverlapIn_(ss, 'Block "' + block + '"', oldName, newName);
  });
  diagnoseSubjectColumnOverlapIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', oldName, newName);
  Logger.log(jobLabel + ': done - see log lines above for each sheet.');
}

/**
 * Run once a diagnose pass confirmed newName is completely empty
 * everywhere it coexists with oldName (0 rows with a newName value, 0
 * conflicts of any kind). Deletes that empty newName column (and its
 * paired "- Max Marks" column, also confirmed empty) from each such
 * sheet, then renames oldName (and its own Max Marks column) to newName -
 * the same rename renameSubjectColumnEverywhere_ already does elsewhere,
 * now unblocked since the name collision is gone.
 *
 * Re-verifies newName is still empty itself before deleting anything,
 * rather than trusting the earlier diagnostic run blindly - skips (and
 * logs) any sheet where it turns out to have real data after all, in case
 * something changed between the two runs.
 */
function resolveSubjectColumnDuplicateIn_(ss, label, oldName, newName) {
  const oldMaxName = subjectMaxMarksColName_(oldName); // Markscode.gs
  const newMaxName = subjectMaxMarksColName_(newName); // Markscode.gs
  let resolved = 0, skipped = 0;
  ss.getSheets().forEach(function (sheet) {
    const sheetName = sheet.getName();
    if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastCol === 0) return;
    let headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const oldIdx = headers.indexOf(oldName), newIdx = headers.indexOf(newName);
    if (oldIdx === -1 || newIdx === -1) return; // not one of the duplicated sheets

    if (lastRow >= 2) {
      const newColValues = sheet.getRange(2, newIdx + 1, lastRow - 1, 1).getValues();
      const hasData = newColValues.some(function (r) { return r[0] !== '' && r[0] !== null && r[0] !== undefined; });
      if (hasData) {
        Logger.log(label + ', ' + sheetName + ': "' + newName + '" now has real data - SKIPPED. Re-run the matching diagnose function to see what changed before proceeding by hand.');
        skipped++;
        return;
      }
    }

    // Delete newName (and its Max Marks pair, if present) - higher column
    // index first, so deleting one doesn't shift the other's position out
    // from under it.
    const newMaxIdx = headers.indexOf(newMaxName);
    const toDelete = [newIdx];
    if (newMaxIdx !== -1) toDelete.push(newMaxIdx);
    const newGradeIdx = headers.indexOf(subjectGradeColName_(newName)); // Markscode.gs - its Grade formula column would otherwise be left pointing at deleted cells (#REF!)
    if (newGradeIdx !== -1) toDelete.push(newGradeIdx);
    toDelete.sort(function (a, b) { return b - a; }).forEach(function (idx) { sheet.deleteColumn(idx + 1); });

    // Columns shifted after the delete - re-read headers before renaming.
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const oldIdx2 = headers.indexOf(oldName);
    sheet.getRange(1, oldIdx2 + 1).setValue(newName);
    const oldMaxIdx2 = headers.indexOf(oldMaxName);
    if (oldMaxIdx2 !== -1) sheet.getRange(1, oldMaxIdx2 + 1).setValue(newMaxName);

    Logger.log(label + ', ' + sheetName + ': deleted the empty "' + newName + '" column and renamed "' + oldName + '" to "' + newName + '".');
    resolved++;
  });
  return { resolved: resolved, skipped: skipped };
}

/** Runs resolveSubjectColumnDuplicateIn_ across every Block plus the central spreadsheet. */
function resolveSubjectColumnDuplicateEverywhere_(oldName, newName, jobLabel) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  let totalResolved = 0, totalSkipped = 0;

  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    const result = resolveSubjectColumnDuplicateIn_(ss, 'Block "' + block + '"', oldName, newName);
    totalResolved += result.resolved;
    totalSkipped += result.skipped;
  });

  const centralResult = resolveSubjectColumnDuplicateIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', oldName, newName);
  totalResolved += centralResult.resolved;
  totalSkipped += centralResult.skipped;

  Logger.log(jobLabel + ': done - ' + totalResolved + ' sheet(s) resolved, ' + totalSkipped + ' skipped.');
}

// ---- "Science and Technology" -> "Science" (2026-09-12) ----
/** Run once, after renaming "Science and Technology" to "Science" in the Subjects sheet by hand. */
function renameScienceAndTechnologyColumns() { requireEditorContext_(); renameSubjectColumnEverywhere_('Science and Technology', 'Science', 'renameScienceAndTechnologyColumns'); }
/** READ-ONLY - see diagnoseSubjectColumnOverlapIn_'s own comment for what this reports. */
function diagnoseScienceAndTechnologyOverlap() { requireEditorContext_(); diagnoseSubjectColumnOverlapEverywhere_('Science and Technology', 'Science', 'diagnoseScienceAndTechnologyOverlap'); }
/** Run once a diagnoseScienceAndTechnologyOverlap() pass confirms "Science" is completely empty everywhere it coexists with "Science and Technology". */
function resolveScienceAndTechnologyDuplicateColumns() { requireEditorContext_(); resolveSubjectColumnDuplicateEverywhere_('Science and Technology', 'Science', 'resolveScienceAndTechnologyDuplicateColumns'); }

// ---- "Environmental Studies (EVS)" -> "EVS" (2026-09-12) ----
// This EXACT rename was already attempted once before, live (see
// defaultAvgSubjects_'s own comment, Reports.html) - it was reverted
// because the Marks_Class<N> column headers never got renamed to match,
// so every report started reading zero data for the Subject. This time,
// run renameEVSColumns() (and diagnoseEVSOverlap_()/resolveEVSDuplicateColumns()
// if it reports a collision) BEFORE - or in the same sitting as - the
// Subjects-sheet rename, so the two never fall out of sync again.
/** Run once, after renaming "Environmental Studies (EVS)" to "EVS" in the Subjects sheet by hand. */
function renameEVSColumns() { requireEditorContext_(); renameSubjectColumnEverywhere_('Environmental Studies (EVS)', 'EVS', 'renameEVSColumns'); }
/** READ-ONLY - see diagnoseSubjectColumnOverlapIn_'s own comment for what this reports. */
function diagnoseEVSOverlap() { requireEditorContext_(); diagnoseSubjectColumnOverlapEverywhere_('Environmental Studies (EVS)', 'EVS', 'diagnoseEVSOverlap'); }
/** Run once a diagnoseEVSOverlap() pass confirms "EVS" is completely empty everywhere it coexists with "Environmental Studies (EVS)". */
function resolveEVSDuplicateColumns() { requireEditorContext_(); resolveSubjectColumnDuplicateEverywhere_('Environmental Studies (EVS)', 'EVS', 'resolveEVSDuplicateColumns'); }

// ============================================================
// JOB 4 - Orphaned Marks_Class<N> column cleanup (2026-09-12): a column
// left over in Marks_ClassN sheets with no corresponding Subject Name in
// the Subjects sheet at all (as opposed to JOB 3's case, where a NEW name
// coexists alongside the old one). Same "diagnose read-only, then delete
// only if still verified empty" safety pattern as JOB 3.
// ============================================================

/**
 * READ-ONLY diagnostic - reports, for colName (and its paired "... - Max
 * Marks" column), every Marks_Class<N> sheet across every Block plus the
 * central spreadsheet that HAS that column, how many rows it has, and how
 * many of those rows actually have a non-blank value in it. A column with
 * 0 non-blank rows everywhere is safe to delete via
 * deleteEmptySubjectColumnEverywhere_; any non-zero count means real data
 * would be lost and needs a human decision first (rename it to a current
 * Subject instead of deleting, or move the data by hand).
 */
function diagnoseOrphanedSubjectColumnIn_(ss, label, colName) {
  const maxName = subjectMaxMarksColName_(colName); // Markscode.gs
  ss.getSheets().forEach(function (sheet) {
    const sheetName = sheet.getName();
    if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastCol === 0) return;
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const idx = headers.indexOf(colName);
    if (idx === -1) return; // this sheet doesn't have the column at all
    const maxIdx = headers.indexOf(maxName);

    let nonBlank = 0, rowCount = 0;
    if (lastRow >= 2) {
      const colValues = sheet.getRange(2, idx + 1, lastRow - 1, 1).getValues();
      rowCount = colValues.length;
      colValues.forEach(function (r) { if (r[0] !== '' && r[0] !== null && r[0] !== undefined) nonBlank++; });
    }
    Logger.log(label + ', ' + sheetName + ' (' + rowCount + ' rows): "' + colName + '" column present' + (maxIdx !== -1 ? ' (with its Max Marks pair)' : ' (no Max Marks pair column)') + ', non-blank values=' + nonBlank + (nonBlank > 0 ? ' - HAS REAL DATA, do not delete without reviewing it first' : ' - empty, safe to delete'));
  });
}

/** Runs diagnoseOrphanedSubjectColumnIn_ across every Block plus the central spreadsheet. */
function diagnoseOrphanedSubjectColumnEverywhere_(colName, jobLabel) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    diagnoseOrphanedSubjectColumnIn_(ss, 'Block "' + block + '"', colName);
  });
  diagnoseOrphanedSubjectColumnIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', colName);
  Logger.log(jobLabel + ': done - see log lines above for each sheet. Only proceed to the matching delete function if EVERY line above says "empty, safe to delete".');
}

/**
 * Deletes colName (and its paired "... - Max Marks" column, if present)
 * from ONE spreadsheet's every Marks_Class<N> sheet - but ONLY after
 * re-verifying the column is still completely empty right now, regardless
 * of what an earlier diagnose run found (a real Teacher save could have
 * added data in between). Skips (and logs) any sheet where that
 * re-check finds real data. Returns { deleted, skipped }.
 */
function deleteEmptySubjectColumnIn_(ss, label, colName) {
  const maxName = subjectMaxMarksColName_(colName); // Markscode.gs
  let deleted = 0, skipped = 0;
  ss.getSheets().forEach(function (sheet) {
    const sheetName = sheet.getName();
    if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastCol === 0) return;
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const idx = headers.indexOf(colName);
    if (idx === -1) return; // this sheet doesn't have the column at all

    if (lastRow >= 2) {
      const colValues = sheet.getRange(2, idx + 1, lastRow - 1, 1).getValues();
      const hasData = colValues.some(function (r) { return r[0] !== '' && r[0] !== null && r[0] !== undefined; });
      if (hasData) {
        Logger.log(label + ', ' + sheetName + ': "' + colName + '" now has real data - SKIPPED. Re-run the matching diagnose function to see what changed before proceeding by hand.');
        skipped++;
        return;
      }
    }

    const maxIdx = headers.indexOf(maxName);
    const toDelete = [idx];
    if (maxIdx !== -1) toDelete.push(maxIdx);
    const gradeIdx = headers.indexOf(subjectGradeColName_(colName)); // Markscode.gs - delete its Grade column too, or it is left showing #REF!
    if (gradeIdx !== -1) toDelete.push(gradeIdx);
    toDelete.sort(function (a, b) { return b - a; }).forEach(function (i) { sheet.deleteColumn(i + 1); });

    Logger.log(label + ', ' + sheetName + ': deleted the empty "' + colName + '" column' + (maxIdx !== -1 ? ' and its Max Marks pair' : '') + '.');
    deleted++;
  });
  return { deleted: deleted, skipped: skipped };
}

/** Runs deleteEmptySubjectColumnIn_ across every Block plus the central spreadsheet. */
function deleteEmptySubjectColumnEverywhere_(colName, jobLabel) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  let totalDeleted = 0, totalSkipped = 0;

  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    const result = deleteEmptySubjectColumnIn_(ss, 'Block "' + block + '"', colName);
    totalDeleted += result.deleted;
    totalSkipped += result.skipped;
  });

  const centralResult = deleteEmptySubjectColumnIn_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', colName);
  totalDeleted += centralResult.deleted;
  totalSkipped += centralResult.skipped;

  Logger.log(jobLabel + ': done - ' + totalDeleted + ' sheet(s) had the column deleted, ' + totalSkipped + ' skipped (had real data - see log lines above).');
}

// ---- "Social Science / Social Studies" orphaned column (2026-09-12) ----
// No Subject named this exists in the Subjects sheet at all - unlike JOB
// 3's cases, this isn't a rename-in-progress, so there's no "new name" to
// merge into. If diagnoseSocialScienceOrphanColumn() finds real data,
// STOP and figure out by hand where it should go (e.g. a current Subject
// it should be renamed to) before ever running the delete function.
/** READ-ONLY - see diagnoseOrphanedSubjectColumnIn_'s own comment for what this reports. */
function diagnoseSocialScienceOrphanColumn() { requireEditorContext_(); diagnoseOrphanedSubjectColumnEverywhere_('Social Science / Social Studies', 'diagnoseSocialScienceOrphanColumn'); }
/** Run once diagnoseSocialScienceOrphanColumn() confirms the column is completely empty everywhere. */
function deleteSocialScienceOrphanColumnIfEmpty() { requireEditorContext_(); deleteEmptySubjectColumnEverywhere_('Social Science / Social Studies', 'deleteSocialScienceOrphanColumnIfEmpty'); }

// ============================================================
// JOB 5 - READ-ONLY diagnostic (2026-09-12): "GCPS BAGDHAR shows No marks
// recorded yet" even though marks genuinely exist for it - calls
// computeSubjectAverageCellsForClass_ (ReportsCode.gs) DIRECTLY, bypassing
// both the CacheService report cache AND the persisted MarksRollup sheet,
// to see whether the underlying LIVE computation itself is broken for this
// School, or whether this is a stale-cache artifact (a wrong result that
// got cached before today's fixes and hasn't been evicted/recomputed yet).
// ============================================================

/**
 * Finds a School Code by name (contains, case-insensitive) within one
 * Block, off the same Block -> Cluster -> [{name, code}] tree the School
 * dropdown itself is built from (getLocationHierarchy_, Utilities.gs).
 * Throws with a clear message (rather than silently misidentifying a
 * different School) if zero or more than one match is found - see
 * diagnoseSchoolOverviewLive's own comment for why this exists: a School
 * Code copied from the wrong place (the logged-in user's OWN School, shown
 * in the identity strip, instead of whichever School is actually selected
 * in the report's own dropdown) diagnosed the wrong School entirely once
 * already.
 */
function findSchoolCodeByName_(block, nameContains) {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const blockData = tree[block] || tree[Object.keys(tree).find(function (b) { return b.trim().toUpperCase() === block.trim().toUpperCase(); }) || ''];
  if (!blockData) throw new Error('findSchoolCodeByName_: no Block "' + block + '" in the location hierarchy.');
  const needle = nameContains.trim().toLowerCase();
  const matches = [];
  Object.keys(blockData).forEach(function (cluster) {
    blockData[cluster].forEach(function (s) {
      if (String(s.name || '').toLowerCase().indexOf(needle) !== -1) matches.push(s);
    });
  });
  if (matches.length === 0) throw new Error('findSchoolCodeByName_: no School matching "' + nameContains + '" in Block "' + block + '".');
  if (matches.length > 1) throw new Error('findSchoolCodeByName_: ' + matches.length + ' Schools match "' + nameContains + '" in Block "' + block + '" - ' + matches.map(function (s) { return s.name + ' (' + s.code + ')'; }).join(', ') + ' - narrow the search.');
  return matches[0].code;
}

/** READ-ONLY - logs, per Class this School has active students in, how many Exams found any Subject data at all and which Subject Names were found. Bypasses cache/rollup entirely - always a fresh live scan. */
function diagnoseSchoolOverviewLive() {
  requireEditorContext_();
  const schoolCode = findSchoolCodeByName_('BANIKHET', 'GCPS BAGDHAR'); // this file, above - GCPS BAGDHAR (2010102101), Block BANIKHET - not to be confused with GSSS BAGDHAR (2010102102), the other Block BANIKHET school "BAGDHAR" alone matches too. The School reported live as showing "No marks recorded yet" despite marks existing (2026-09-12 correction: an earlier version of this function hardcoded '2011304303', which is actually the logged-in Super User's OWN School, GSSS BAIRAGARH in TISSA - a different School entirely, misdiagnosed by reading the wrong on-screen code)
  Logger.log('diagnoseSchoolOverviewLive: resolved GCPS BAGDHAR to School Code ' + schoolCode);
  const roster = getActiveStudentsForSchool_(schoolCode); // Markscode.gs, cached
  const classNums = Array.from(new Set(roster.map(function (s) { return s.classNum; }))).filter(isValidClassNum_); // Markscode.gs
  Logger.log('diagnoseSchoolOverviewLive: School ' + schoolCode + ' - ' + roster.length + ' active student(s) across Classes: ' + classNums.join(', '));
  classNums.forEach(function (classNum) {
    const result = computeSubjectAverageCellsForClass_(schoolCode, classNum); // ReportsCode.gs - LIVE scan, no cache/rollup involved
    const examIdsWithData = Object.keys(result.dataByExamId).filter(function (examId) { return Object.keys(result.dataByExamId[examId]).length > 0; });
    Logger.log('Class ' + classNum + ': subjectNames=[' + result.subjectNames.join(', ') + '], Exam(s) with data=[' + examIdsWithData.join(', ') + '] (of ' + Object.keys(result.dataByExamId).length + ' active Exam(s) total)');
  });
  Logger.log('diagnoseSchoolOverviewLive: done.');
}

/**
 * READ-ONLY - one level deeper than diagnoseSchoolOverviewLive(): that
 * diagnostic showed Classes 6-10 finding ZERO Subject data (subjectNames=
 * [], no Exam had any data) while Classes 11-12 work correctly. Before
 * assuming that's a code bug, this checks the layer BELOW
 * computeSubjectAverageCellsForClass_ - getSubjectsForClassExam_
 * (Markscode.gs) itself - since a Class whose Subjects-sheet rows simply
 * don't exist/match (e.g. the "Classes" column doesn't actually list "6"
 * anywhere, or none of its rows have a value under the active Exam's
 * column) would produce this EXACT same empty result with NO code bug
 * involved at all - computeSubjectAverageCellsForClass_'s very first guard
 * (`if (!subjects || subjects.length === 0) return;`) would skip every
 * row before ever reaching anything this session actually changed. Logs
 * the Subjects sheet's own header row (to see the exact Exam column
 * names/"Classes" column), every active Exam's examId/examName, and how
 * many Subjects-sheet rows getSubjectsForClassExam_ returns for each of
 * Classes 6/7/8/9/10/11 against every active Exam.
 */
function diagnoseSubjectsConfigForClasses() {
  requireEditorContext_();
  const raw = getAllSubjectsRaw_(); // Markscode.gs
  Logger.log('Subjects sheet headers: [' + raw.headers.join(', ') + ']');
  Logger.log('Subjects sheet has ' + raw.rows.length + ' data row(s) total.');

  const exams = getActiveExams(); // Markscode.gs
  Logger.log('Active Exams (' + exams.length + '): ' + exams.map(function (e) { return e.examId + '="' + e.examName + '"'; }).join(', '));

  const idxClasses = raw.headers.indexOf('Classes');
  ['6', '7', '8', '9', '10', '11'].forEach(function (classNum) {
    const rowsForClass = raw.rows.filter(function (r) { return String(r[idxClasses] || '').split(';').map(function (s) { return s.trim(); }).indexOf(classNum) !== -1; });
    Logger.log('Class ' + classNum + ': ' + rowsForClass.length + ' Subjects-sheet row(s) list this Class at all.');
    exams.forEach(function (exam) {
      const subjects = getSubjectsForClassExam_(classNum, exam.examName); // Markscode.gs
      Logger.log('  Exam "' + exam.examName + '" (' + exam.examId + '): getSubjectsForClassExam_ returns ' + subjects.length + ' Subject(s)' + (subjects.length ? ' - ' + subjects.map(function (s) { return s.name; }).join(', ') : ''));
    });
  });
  Logger.log('diagnoseSubjectsConfigForClasses: done.');
}

/**
 * READ-ONLY - one level deeper still. diagnoseSubjectsConfigForClasses()
 * confirmed the Subjects sheet itself is fine for Classes 6-10 (real rows,
 * real per-Exam Max Marks). But computeSubjectAverageCellsForClass_'s row-
 * processing loop for Class 9 processed 3128 rows in 13ms and found ZERO
 * Subject data - far too fast for real per-row work across 10 Subjects
 * each, which is the signature of an early guard bailing out on EVERY row
 * immediately (`if (col['Exam ID'] !== undefined) {...}` gates the WHOLE
 * loop - if the Marks_Class9 sheet has no column literally named "Exam
 * ID", the loop body never runs at all for any row, regardless of how
 * many rows exist). This checks that directly: getMarksSheetRows_'s own
 * (post-EXCLUDED_MARKS_REPORT_COLS_-projection) headers for Classes 6/9/11
 * side by side, plus whether 'Exam ID'/'School Code'/'Student ID'/
 * 'Section' resolve to a real column index in each.
 */
function diagnoseMarksSheetHeadersForClasses() {
  requireEditorContext_();
  const schoolCode = findSchoolCodeByName_('BANIKHET', 'GCPS BAGDHAR'); // this file, above
  ['6', '9', '11'].forEach(function (classNum) {
    const sheetData = getMarksSheetRows_(schoolCode, classNum); // ReportsCode.gs
    if (!sheetData) { Logger.log('Class ' + classNum + ': getMarksSheetRows_ returned null (no Marks_Class' + classNum + ' sheet found at all).'); return; }
    const col = {};
    sheetData.headers.forEach(function (h, i) { col[h] = i; });
    Logger.log('Class ' + classNum + ': headers (' + sheetData.headers.length + ') = [' + sheetData.headers.join(', ') + ']');
    ['Exam ID', 'School Code', 'Student ID', 'Section'].forEach(function (name) {
      Logger.log('  "' + name + '" -> ' + (col[name] !== undefined ? 'column index ' + col[name] : 'NOT FOUND'));
    });
  });
  Logger.log('diagnoseMarksSheetHeadersForClasses: done.');
}

/**
 * READ-ONLY - the header check ruled out a missing/misnamed column, so
 * this checks the remaining candidate: filterSubjectsForExam_ (Markscode.gs)
 * narrows which Subject columns an Exam includes via its own "Subjects
 * Allowed"/"Subjects Restricted" columns on the Exams sheet (both blank =
 * no restriction, every Subject normally offered for that Class/Exam
 * passes through - see getActiveExams's own comment on this). If one of
 * these got populated with only Class 11/12 Subject Names (plausible,
 * given how much Class 11/12 Subjects-sheet editing happened this same
 * session), EVERY other Class's Subjects would be silently filtered out
 * of EVERY Exam uniformly - exactly the "Classes 6-10 empty, 11-12 fine"
 * pattern seen live, and it would explain why diagnoseSubjectsConfigForClasses()
 * (which calls getSubjectsForClassExam_ directly, BEFORE
 * filterSubjectsForExam_ ever runs) found real data while the actual
 * report pipeline (which always applies filterSubjectsForExam_ afterward)
 * does not.
 */
function diagnoseExamSubjectRestrictions() {
  requireEditorContext_();
  const values = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET).getDataRange().getValues(); // Utilities.gs
  const headers = values[0];
  const idx = colIndexes_(headers, ['Exam ID', 'Exam Name']); // Markscode.gs
  const idxSubjectsAllowed = headers.indexOf('Subjects Allowed');
  const idxSubjectsRestricted = headers.indexOf('Subjects Restricted');
  const idxClassesAllowed = headers.indexOf('Classes Allowed');
  const idxClassesRestricted = headers.indexOf('Classes Restricted');
  Logger.log('Exams sheet: "Subjects Allowed" col ' + (idxSubjectsAllowed === -1 ? 'NOT FOUND' : 'found') + ', "Subjects Restricted" col ' + (idxSubjectsRestricted === -1 ? 'NOT FOUND' : 'found') + ', "Classes Allowed" col ' + (idxClassesAllowed === -1 ? 'NOT FOUND' : 'found') + ', "Classes Restricted" col ' + (idxClassesRestricted === -1 ? 'NOT FOUND' : 'found'));
  values.slice(1).forEach(function (r) {
    if (!r[idx['Exam ID']]) return;
    Logger.log('Exam "' + r[idx['Exam Name']] + '" (' + r[idx['Exam ID']] + '): Subjects Allowed=[' + (idxSubjectsAllowed !== -1 ? r[idxSubjectsAllowed] : '(no column)') + '] | Subjects Restricted=[' + (idxSubjectsRestricted !== -1 ? r[idxSubjectsRestricted] : '(no column)') + '] | Classes Allowed=[' + (idxClassesAllowed !== -1 ? r[idxClassesAllowed] : '(no column)') + '] | Classes Restricted=[' + (idxClassesRestricted !== -1 ? r[idxClassesRestricted] : '(no column)') + ']');
  });
  Logger.log('diagnoseExamSubjectRestrictions: done.');
}

/**
 * READ-ONLY - both earlier layers (raw Subjects-sheet rows,
 * filterSubjectsForExam_'s Exam-level restrictions) checked out fine, so
 * this checks the ONE remaining piece: resolveApplicableSubjectsForStudent_
 * (this file's own JOB 3 core / ReportsCode.gs's own copy) resolves each
 * Subject Name via subjectStreamMatches_(student, subject) - which requires
 * an EXACT match if `subject.stream` is non-blank (Markscode.gs). Neither
 * earlier diagnostic actually logged each Subject's `.stream` value - this
 * does, for Classes 6/9/11 side by side, PLUS a real Student's own `.stream`
 * value from each of those Classes, and runs subjectStreamMatches_ directly
 * so a mismatch shows up unambiguously instead of being inferred.
 */
function diagnoseStreamMatchForLowerClasses() {
  requireEditorContext_();
  const schoolCode = findSchoolCodeByName_('BANIKHET', 'GCPS BAGDHAR'); // this file, above
  const roster = getActiveStudentsForSchool_(schoolCode); // Markscode.gs, cached
  ['6', '9', '11'].forEach(function (classNum) {
    const subjects = getSubjectsForClassExam_(classNum, 'Unit Test 1'); // Markscode.gs
    Logger.log('Class ' + classNum + ' Subjects (Name | Stream): ' + subjects.map(function (s) { return s.name + '=[' + JSON.stringify(s.stream) + ']'; }).join(', '));
    const sampleStudent = roster.find(function (s) { return s.classNum === classNum; });
    if (!sampleStudent) { Logger.log('Class ' + classNum + ': no active Student found to sample.'); return; }
    Logger.log('Class ' + classNum + ' sample Student ' + sampleStudent.studentId + ': stream=[' + JSON.stringify(sampleStudent.stream) + ']');
    subjects.forEach(function (s) {
      Logger.log('  subjectStreamMatches_(sample Student, "' + s.name + '") = ' + subjectStreamMatches_(sampleStudent, s)); // Markscode.gs
    });
  });
  Logger.log('diagnoseStreamMatchForLowerClasses: done.');
}

// ============================================================
// JOB 6 - Add a "School Name" column to every Block's Students sheet
// (2026-09-16, explicit user request)
// ============================================================

/**
 * Flattens getLocationHierarchy_()'s Block -> Cluster -> [schools] tree
 * into a single { normalizedSchoolCode: schoolName } map, built ONCE -
 * same O(1)-per-row technique as Setupblockspreadsheets.gs's own
 * buildSchoolToBlockMap_ (that file's comment explains why: re-walking the
 * whole tree per row via getSchoolMeta_ is what caused a prior "Exceeded
 * maximum execution time" on this same kind of per-student loop).
 */
function buildSchoolToNameMap_() {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const map = {};
  for (const block in tree) {
    for (const cluster in tree[block]) {
      tree[block][cluster].forEach(s => { map[normalizeCode_(s.code)] = s.name; }); // Markscode.gs
    }
  }
  return map;
}

/**
 * One-time backfill: appends a "School Name" column as the LAST column of
 * every Block's (+ central's) "Students" sheet, filled in for every
 * existing row via a School Code -> name lookup against the shared
 * location hierarchy. Idempotent - if "School Name" already exists
 * anywhere in that sheet's header (e.g. a re-run), the SAME column is
 * refreshed in place instead of appending a duplicate.
 *
 * Deliberately writes directly to each live Students sheet rather than
 * going through importStudentsFromSourceSheet's full clear+rewrite
 * (Setupblockspreadsheets.gs) - that path rewrites the header to
 * BLOCK_SETUP_CONFIG.STUDENTS_HEADER and clears every data row, which
 * would wipe this column out again on the next full re-import (the same
 * pre-existing exposure the hand-added "Stream" column already has,
 * since neither is part of STUDENTS_HEADER) - not fixed here since it
 * wasn't asked for; flag it if durability against a future re-import
 * matters.
 */
function addSchoolNameColumnToStudentsEverywhere() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const nameByCode = buildSchoolToNameMap_(); // this file, above
  let totalUpdated = 0;

  function processSheet(ss, label) {
    const sheet = ss.getSheetByName('Students');
    if (!sheet) { Logger.log(label + ': no "Students" sheet - skipping.'); return; }
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 1 || lastCol < 1) { Logger.log(label + ': "Students" sheet is empty - skipping.'); return; }

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
    let nameColIdx = headers.indexOf('School Name'); // 0-based
    if (nameColIdx === -1) {
      nameColIdx = lastCol; // append as a new last column (0-based lastCol == column lastCol+1, one past the current last)
      sheet.getRange(1, nameColIdx + 1).setValue('School Name');
    }

    if (lastRow < 2) { Logger.log(label + ': "Students" sheet has a header only, no student rows - column added, nothing to fill.'); return; }

    const idxSchoolCode = headers.indexOf('School Code');
    if (idxSchoolCode === -1) { Logger.log(label + ': no "School Code" column found - cannot look up names, skipping fill.'); return; }

    const codes = sheet.getRange(2, idxSchoolCode + 1, lastRow - 1, 1).getValues();
    const names = codes.map(r => [nameByCode[normalizeCode_(r[0])] || '']); // Markscode.gs
    sheet.getRange(2, nameColIdx + 1, names.length, 1).setValues(names);

    const missing = names.filter(n => !n[0]).length;
    totalUpdated += names.length;
    Logger.log(label + ': "School Name" filled for ' + names.length + ' row(s)' + (missing ? ' (' + missing + ' unresolved School Code(s) left blank)' : '') + '.');
  }

  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    processSheet(ss, 'Block "' + block + '"');
  });
  processSheet(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');

  Logger.log('addSchoolNameColumnToStudentsEverywhere: done (' + totalUpdated + ' row(s) updated across every sheet).');
}

/**
 * Flattens getLocationHierarchy_()'s Block -> Cluster -> [schools] tree
 * into a single { normalizedSchoolCode: {name, block, cluster} } map,
 * built ONCE - same technique/reasoning as buildSchoolToNameMap_ above,
 * reused here so "Block Name" + "Cluster Name" can both be backfilled off
 * one per-row lookup instead of two.
 */
function buildSchoolLocationMap_() {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const map = {};
  for (const block in tree) {
    for (const cluster in tree[block]) {
      tree[block][cluster].forEach(s => { map[normalizeCode_(s.code)] = { name: s.name, block: block, cluster: cluster }; }); // Markscode.gs
    }
  }
  return map;
}

/**
 * One-time backfill (2026-09-16, explicit user request): appends "Block
 * Name" and "Cluster Name" as two new LAST columns (in that order) of
 * every Block's (+ central's) "Students" sheet, filled in for every
 * existing row via the same School Code lookup as
 * addSchoolNameColumnToStudentsEverywhere above (same file, same caveat -
 * neither column is part of BLOCK_SETUP_CONFIG.STUDENTS_HEADER, so a
 * future full importStudentsFromSourceSheet re-import would wipe both out
 * again). Idempotent per column - reuses an existing "Block Name"/
 * "Cluster Name" column in place instead of appending a duplicate if
 * either is already present (e.g. a re-run).
 */
function addBlockClusterColumnsToStudentsEverywhere() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const locByCode = buildSchoolLocationMap_(); // this file, above
  const COLUMNS_ = [
    { header: 'Block Name', pick: function (loc) { return loc.block; } },
    { header: 'Cluster Name', pick: function (loc) { return loc.cluster; } }
  ];
  let totalUpdated = 0;

  function processSheet(ss, label) {
    const sheet = ss.getSheetByName('Students');
    if (!sheet) { Logger.log(label + ': no "Students" sheet - skipping.'); return; }
    let lastRow = sheet.getLastRow();
    let lastCol = sheet.getLastColumn();
    if (lastRow < 1 || lastCol < 1) { Logger.log(label + ': "Students" sheet is empty - skipping.'); return; }

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
    const idxSchoolCode = headers.indexOf('School Code');
    if (idxSchoolCode === -1) { Logger.log(label + ': no "School Code" column found - cannot look up Block/Cluster, skipping.'); return; }

    const colIdxByHeader = {};
    COLUMNS_.forEach(c => {
      let idx = headers.indexOf(c.header);
      if (idx === -1) {
        idx = lastCol; // append as a new last column
        sheet.getRange(1, idx + 1).setValue(c.header);
        lastCol++;
        headers.push(c.header);
      }
      colIdxByHeader[c.header] = idx;
    });

    if (lastRow < 2) { Logger.log(label + ': "Students" sheet has a header only, no student rows - column(s) added, nothing to fill.'); return; }

    const codes = sheet.getRange(2, idxSchoolCode + 1, lastRow - 1, 1).getValues();
    const missing = codes.filter(r => !locByCode[normalizeCode_(r[0])]).length; // Markscode.gs
    COLUMNS_.forEach(c => {
      const values = codes.map(r => {
        const loc = locByCode[normalizeCode_(r[0])]; // Markscode.gs
        return [loc ? c.pick(loc) : ''];
      });
      sheet.getRange(2, colIdxByHeader[c.header] + 1, values.length, 1).setValues(values);
    });

    totalUpdated += codes.length;
    Logger.log(label + ': "Block Name"/"Cluster Name" filled for ' + codes.length + ' row(s)' + (missing ? ' (' + missing + ' unresolved School Code(s) left blank)' : '') + '.');
  }

  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    processSheet(ss, 'Block "' + block + '"');
  });
  processSheet(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');

  Logger.log('addBlockClusterColumnsToStudentsEverywhere: done (' + totalUpdated + ' row(s) updated across every sheet).');
}

// ============================================================
// JOB 7 - Remove every Marks_Class<N> Subject-marks column (+ its paired
// "... - Max Marks" column) whose Subject Name no longer exists in the
// Subjects sheet at all (2026-09-17, explicit user request) - the GENERIC
// version of JOB 4 above, which only ever checked one hardcoded column
// name at a time. Same "diagnose read-only first, delete only if still
// verified empty at delete time" safety pattern - a Subject that's gone
// from Subjects but still has real Teacher-entered marks under it needs a
// human decision (rename it back, or move the data), not a silent delete.
// ============================================================

/** The set of every current Subject Name in the Subjects sheet, built once - tells which Marks_Class<N> columns are orphaned. */
function currentSubjectNameSet_() {
  const raw = getAllSubjectsRaw_(); // Markscode.gs
  const idxName = raw.headers.indexOf('Subject Name');
  const set = {};
  raw.rows.forEach(r => { const n = String(r[idxName] || '').trim(); if (n) set[n] = true; });
  return set;
}

/**
 * For ONE Marks_Class<N> sheet, finds every Subject-marks column (any
 * header H whose paired "H - Max Marks" column also exists somewhere in
 * this same sheet - subjectMaxMarksColName_'s convention, Markscode.gs)
 * whose name is NOT in validNames. Returns [{ name, colIdx, maxColIdx }]
 * (0-based column indexes).
 */
function findOrphanedSubjectColumnsIn_(sheet, validNames) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return [];
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const fixedCols = {};
  MARKS_CONFIG.MARKS_META_COLS.concat(MARKS_CONFIG.EXAM_COLS).concat(MARKS_CONFIG.MARKS_TRAILER_COLS).forEach(c => { fixedCols[c] = true; }); // Markscode.gs
  const orphans = [];
  headers.forEach((h, i) => {
    if (!h || fixedCols[h]) return;
    const maxName = subjectMaxMarksColName_(h); // Markscode.gs
    const maxIdx = headers.indexOf(maxName);
    if (maxIdx === -1) return; // not a recognized Subject-marks column (no Max Marks pair anywhere in this sheet) - not this job's concern
    if (validNames[h]) return; // still a real current Subject - keep
    orphans.push({ name: h, colIdx: i, maxColIdx: maxIdx });
  });
  return orphans;
}

/** READ-ONLY - logs, for every Marks_Class<N> sheet across every Block (+ central), every orphaned Subject-marks column found and how many rows actually have data in it. Review every "HAS REAL DATA" line before running deleteOrphanedSubjectColumnsEverywhere. */
function diagnoseOrphanedSubjectColumnsEverywhere() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const validNames = currentSubjectNameSet_(); // this file, above
  let totalOrphanColumns = 0, totalWithData = 0;

  function processSheet(ss, label) {
    ss.getSheets().forEach(sheet => {
      const sheetName = sheet.getName();
      if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
      const orphans = findOrphanedSubjectColumnsIn_(sheet, validNames); // this file, above
      if (!orphans.length) return;
      const lastRow = sheet.getLastRow();
      orphans.forEach(o => {
        let nonBlank = 0;
        if (lastRow >= 2) {
          sheet.getRange(2, o.colIdx + 1, lastRow - 1, 1).getValues().forEach(r => { if (r[0] !== '' && r[0] !== null && r[0] !== undefined) nonBlank++; });
        }
        totalOrphanColumns++;
        if (nonBlank > 0) totalWithData++;
        Logger.log(label + ', ' + sheetName + ': orphaned Subject column "' + o.name + '" - non-blank values=' + nonBlank + (nonBlank > 0 ? ' - HAS REAL DATA, review before deleting' : ' - empty, safe to delete'));
      });
    });
  }

  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    processSheet(ss, 'Block "' + block + '"');
  });
  processSheet(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');

  Logger.log('diagnoseOrphanedSubjectColumnsEverywhere: done - ' + totalOrphanColumns + ' orphaned column(s) found, ' + totalWithData + ' of them have real data (review those before running deleteOrphanedSubjectColumnsEverywhere).');
}

/** Deletes every orphaned Subject-marks column (+ paired Max Marks column) - re-verifies emptiness at delete time regardless of what diagnoseOrphanedSubjectColumnsEverywhere found earlier, skipping (and logging) any that now has real data rather than ever deleting it. Run the diagnose function first and review its output. */
function deleteOrphanedSubjectColumnsEverywhere() {
  requireEditorContext_();
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const validNames = currentSubjectNameSet_(); // this file, above
  let totalDeleted = 0, totalSkipped = 0;

  function processSheet(ss, label) {
    ss.getSheets().forEach(sheet => {
      const sheetName = sheet.getName();
      if (sheetName.indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) !== 0) return; // Markscode.gs
      const orphans = findOrphanedSubjectColumnsIn_(sheet, validNames); // this file, above
      if (!orphans.length) return;
      const lastRow = sheet.getLastRow();
      const toDeleteCols = [];
      orphans.forEach(o => {
        let hasData = false;
        if (lastRow >= 2) {
          hasData = sheet.getRange(2, o.colIdx + 1, lastRow - 1, 1).getValues().some(r => r[0] !== '' && r[0] !== null && r[0] !== undefined);
        }
        if (hasData) {
          Logger.log(label + ', ' + sheetName + ': "' + o.name + '" now has real data - SKIPPED. Re-run diagnoseOrphanedSubjectColumnsEverywhere to see what changed before proceeding by hand.');
          totalSkipped++;
          return;
        }
        toDeleteCols.push(o.colIdx, o.maxColIdx);
        const g = gradeColIdxAfterMax_(sheet, o.maxColIdx); // its Grade column (Markscode.gs), if any
        if (g !== -1) toDeleteCols.push(g);
        totalDeleted++;
        Logger.log(label + ', ' + sheetName + ': deleting orphaned column "' + o.name + '" and its Max Marks pair.');
      });
      // Highest index first, so an earlier delete never shifts a later target's index out from under it.
      Array.from(new Set(toDeleteCols)).sort((a, b) => b - a).forEach(i => sheet.deleteColumn(i + 1));
    });
  }

  DUMMY_MARKS_BLOCKS_.forEach(block => { // GenerateDummyMarks.gs
    const id = blockMap[block.trim().toLowerCase()];
    if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }
    let ss;
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
      return;
    }
    processSheet(ss, 'Block "' + block + '"');
  });
  processSheet(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet');

  Logger.log('deleteOrphanedSubjectColumnsEverywhere: done - ' + totalDeleted + ' column-pair(s) deleted, ' + totalSkipped + ' skipped (had real data - see log lines above).');
}

// ============================================================
// JOB 7b - AUTO-RESUME version of the above (2026-09-17) - a single
// deleteColumn() call on a large Marks_Class<N> sheet routinely takes
// 15-20+ seconds (observed live: BANIKHET alone didn't finish inside one
// 6-minute execution), and 272 orphaned columns were found across every
// Block - way more than one execution can get through. Same self-
// rescheduling time-driven trigger pattern as GenerateDummyMarks.gs's
// generateDummyMarksAllBlocksAutoResume: each firing does as much as fits
// in its own time budget, then either reschedules itself or removes
// itself once a full pass finds nothing left to do anywhere.
// ============================================================

const ORPHAN_COLS_AUTO_RESUME_TRIGGER_FN_ = 'deleteOrphanedSubjectColumnsAutoResume';
const ORPHAN_COLS_AUTO_RESUME_INTERVAL_MINUTES_ = 10;
const ORPHAN_COLS_BUILD_TIME_BUDGET_MS_ = 5 * 60 * 1000; // comfortably under Apps Script's ~6-minute execution cap

function orphanColsDoneKey_(block) { return 'ORPHAN_COLS_DONE_' + String(block || '').trim().toUpperCase(); }
function isOrphanColsDoneForBlock_(block) { return PropertiesService.getScriptProperties().getProperty(orphanColsDoneKey_(block)) === '1'; }
function markOrphanColsDoneForBlock_(block) { PropertiesService.getScriptProperties().setProperty(orphanColsDoneKey_(block), '1'); }
function clearOrphanColsDoneForBlock_(block) { PropertiesService.getScriptProperties().deleteProperty(orphanColsDoneKey_(block)); }

function ensureOrphanColsAutoResumeTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === ORPHAN_COLS_AUTO_RESUME_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(ORPHAN_COLS_AUTO_RESUME_TRIGGER_FN_).timeBased().everyMinutes(ORPHAN_COLS_AUTO_RESUME_INTERVAL_MINUTES_).create();
}
function removeOrphanColsAutoResumeTrigger_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === ORPHAN_COLS_AUTO_RESUME_TRIGGER_FN_) ScriptApp.deleteTrigger(t); });
}

/**
 * Deletes orphaned Subject-marks columns from ONE spreadsheet, stopping
 * early (before starting the NEXT sheet) once deadlineMs has passed -
 * lets a Block with many slow deleteColumn() calls span multiple
 * auto-resume passes without losing progress (each column already
 * deleted stays deleted; this only ever re-checks headers fresh on
 * re-entry, same as deleteEmptySubjectColumnIn_ above). Returns
 * { deleted, skipped, fullyDone } - fullyDone is true only if every
 * Marks_Class<N> sheet in this spreadsheet was actually checked this call.
 */
function deleteOrphanedSubjectColumnsInBudgeted_(ss, label, validNames, deadlineMs) {
  let deleted = 0, skipped = 0, fullyDone = true;
  const sheets = ss.getSheets().filter(sh => sh.getName().indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX) === 0); // Markscode.gs
  for (const sheet of sheets) {
    if (Date.now() > deadlineMs) { fullyDone = false; break; }
    const sheetName = sheet.getName();
    const orphans = findOrphanedSubjectColumnsIn_(sheet, validNames); // this file, above
    if (!orphans.length) continue;
    const lastRow = sheet.getLastRow();
    const toDeleteCols = [];
    orphans.forEach(o => {
      let hasData = false;
      if (lastRow >= 2) {
        hasData = sheet.getRange(2, o.colIdx + 1, lastRow - 1, 1).getValues().some(r => r[0] !== '' && r[0] !== null && r[0] !== undefined);
      }
      if (hasData) {
        Logger.log(label + ', ' + sheetName + ': "' + o.name + '" now has real data - SKIPPED.');
        skipped++;
        return;
      }
      toDeleteCols.push(o.colIdx, o.maxColIdx);
      const g = gradeColIdxAfterMax_(sheet, o.maxColIdx); // its Grade column (Markscode.gs), if any
      if (g !== -1) toDeleteCols.push(g);
      deleted++;
    });
    const uniqueCols = Array.from(new Set(toDeleteCols)).sort((a, b) => b - a);
    uniqueCols.forEach(i => sheet.deleteColumn(i + 1));
    if (uniqueCols.length) Logger.log(label + ', ' + sheetName + ': deleted ' + uniqueCols.length + ' column(s) of orphaned subject(s) (marks, Max Marks, and Grade where present).');
  }
  return { deleted, skipped, fullyDone };
}

/**
 * The trigger's own entry point - also safe to run manually. Does one
 * execution's worth of work across every Block (+ central), then
 * reschedules itself if anything is left, or removes itself once a full
 * pass finds every Block fully done. Guarded with tryAcquirePropertyLock_
 * (Utilities.gs, NOT LockService - same reasoning as
 * generateDummyMarksAllBlocksAutoResume, GenerateDummyMarks.gs) against a
 * manual run coinciding with a scheduled trigger firing.
 */
function deleteOrphanedSubjectColumnsAutoResume(e) { requireTriggerOrEditor_(e); return deleteOrphanedSubjectColumnsAutoResume_(); } // Utilities.js - trigger handler; code calls deleteOrphanedSubjectColumnsAutoResume_ directly
function deleteOrphanedSubjectColumnsAutoResume_() {
  ensureOrphanColsAutoResumeTrigger_();
  const lockKey = 'ORPHAN_COLS_AUTO_RESUME_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, 6.5 * 60 * 1000)) {
    Logger.log('Auto-resume: another run is already in progress - skipping this firing.');
    return;
  }
  try {
    const deadlineMs = Date.now() + ORPHAN_COLS_BUILD_TIME_BUDGET_MS_;
    const blockMap = getBlockDataMap_(); // Markscode.gs
    const validNames = currentSubjectNameSet_(); // this file, above
    let totalDeleted = 0, totalSkipped = 0, allDone = true;

    for (const block of DUMMY_MARKS_BLOCKS_) { // GenerateDummyMarks.gs
      if (isOrphanColsDoneForBlock_(block)) continue;
      if (Date.now() > deadlineMs) { allDone = false; break; }
      const id = blockMap[block.trim().toLowerCase()];
      if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); markOrphanColsDoneForBlock_(block); continue; }
      let ss;
      try {
        ss = SpreadsheetApp.openById(id);
      } catch (e) {
        Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
        continue;
      }
      const result = deleteOrphanedSubjectColumnsInBudgeted_(ss, 'Block "' + block + '"', validNames, deadlineMs); // this file, above
      totalDeleted += result.deleted;
      totalSkipped += result.skipped;
      if (result.fullyDone) {
        markOrphanColsDoneForBlock_(block);
        Logger.log('Block "' + block + '": fully done.');
      } else {
        allDone = false;
      }
    }

    if (!isOrphanColsDoneForBlock_('CENTRAL') && Date.now() <= deadlineMs) {
      const result = deleteOrphanedSubjectColumnsInBudgeted_(SpreadsheetApp.getActiveSpreadsheet(), 'Central spreadsheet', validNames, deadlineMs); // this file, above
      totalDeleted += result.deleted;
      totalSkipped += result.skipped;
      if (result.fullyDone) {
        markOrphanColsDoneForBlock_('CENTRAL');
        Logger.log('Central spreadsheet: fully done.');
      } else {
        allDone = false;
      }
    } else if (!isOrphanColsDoneForBlock_('CENTRAL')) {
      allDone = false;
    }

    if (allDone) {
      removeOrphanColsAutoResumeTrigger_();
      Logger.log('Auto-resume: every Block + central fully done - COMPLETE (' + totalDeleted + ' deleted, ' + totalSkipped + ' skipped this pass). Trigger removed.');
    } else {
      Logger.log('Auto-resume: deleted ' + totalDeleted + ' column-pair(s), skipped ' + totalSkipped + ' this pass - more remain, will fire again in ' + ORPHAN_COLS_AUTO_RESUME_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}

/** Run this ONCE from the editor to start: clears every Block's (+ central's) "done" flag for a fresh full sweep, then works through them a little at a time, fully automatically (via a time-driven trigger), until every orphaned Subject-marks column is gone everywhere - no need to keep clicking Run. */
function startOrphanedSubjectColumnsCleanup() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.concat(['CENTRAL']).forEach(b => clearOrphanColsDoneForBlock_(b)); // GenerateDummyMarks.gs; this file, above
  ensureOrphanColsAutoResumeTrigger_();
  deleteOrphanedSubjectColumnsAutoResume_(); // do the first chunk right now instead of waiting for the first scheduled tick
}

/** Cancels an in-progress auto-resume run - run this from the editor if you want to stop early. Whichever Blocks already finished stay finished; re-run startOrphanedSubjectColumnsCleanup() to do a fresh full sweep again later, or deleteOrphanedSubjectColumnsAutoResume() to resume this same in-progress sweep without resetting "done" flags. */
function stopOrphanedSubjectColumnsCleanup() {
  requireEditorContext_();
  removeOrphanColsAutoResumeTrigger_();
  Logger.log('Auto-resume trigger removed. Any already-finished Blocks are unaffected.');
}

/** Index (0-based) of the "<Subject> - Grade" column sitting right after the Max Marks column at maxColIdx, or -1 (also -1 when maxColIdx is -1). */
function gradeColIdxAfterMax_(sheet, maxColIdx) {
  if (maxColIdx < 0) return -1;
  return isGradeColName_(sheet.getRange(1, maxColIdx + 2).getValue()) ? maxColIdx + 1 : -1; // isGradeColName_: Markscode.js
}
