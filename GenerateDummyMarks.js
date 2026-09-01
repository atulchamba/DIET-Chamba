/**
 * ============================================================
 * DUMMY MARKS DATA GENERATOR (GenerateDummyMarks.gs)
 * ============================================================
 * ONE-TIME test-data helper, explicitly requested (2026-09-01) to populate
 * Test 1-4 marks for every active student, every subject they take, across
 * every Block - for exercising the Marks Collection / Verify Responses UI
 * against realistic-scale data. Delete this file once no longer needed; it
 * has no role in serving the app afterward (same convention as
 * RunImportsPerBlock.gs/Setupblockspreadsheets.gs).
 *
 * Mirrors the EXACT schema/creation logic the real app uses
 * (getOrCreateMarksSheet_, Markscode.gs) so the sheets this produces are
 * indistinguishable in structure from ones a real save would create - only
 * getOrCreateMarksSheet_ itself decides the header/column layout, this file
 * never hand-rolls it. Every dummy row's "Last Updated By" is set to
 * DUMMY_MARKER_ below (never a real email) specifically so these rows stay
 * easy to find and bulk-delete later - filter any Marks_Class<N> sheet on
 * that column.
 *
 * Marks are uniformly random within [0, Maximum Marks] for every subject a
 * student is actually enrolled in (compulsory subjects for everyone in the
 * class; electives only for students whose own Students.Subjects lists that
 * Subject Code - studentTakesSubject_, Markscode.gs) - the same enrollment
 * rule getMarksGrid/saveMarksGrid already enforce - and skips any (School,
 * Class) an exam's own location restriction excludes (examLocationEligible_,
 * Markscode.gs). Idempotent: re-running skips any (Student, Exam) row
 * already written by a previous run, so a partial/interrupted run can just
 * be re-run rather than needing cleanup first.
 *
 * USAGE - pick ONE of these two ways to run it, same convention as
 * RunImportsPerBlock.gs:
 *
 * A) One Block at a time (safest, easiest to watch progress/logs for each
 *    Block individually): select a single function below from the editor's
 *    function dropdown (e.g. dummyMarksBanikhet) and run it.
 *
 * B) All 15 in one script execution via generateDummyMarksAllBlocks() -
 *    still chunked per-Block/per-Class internally, but chains all 15 in a
 *    single run/single execution-time budget. If your account's execution
 *    time limit is tight, prefer running the individual functions in (A)
 *    instead, spread across multiple runs.
 */

const DUMMY_MARKS_TARGET_EXAM_NAMES_ = ['Test 1', 'Test 2', 'Test 3', 'Test 4'];
const DUMMY_MARKER_ = 'DUMMY_DATA_GENERATOR';

function dummyMarksBanikhet()   { generateDummyMarksForBlock_('BANIKHET'); }
function dummyMarksBharmour()   { generateDummyMarksForBlock_('BHARMOUR'); }
function dummyMarksChamba()     { generateDummyMarksForBlock_('CHAMBA'); }
function dummyMarksChowari()    { generateDummyMarksForBlock_('CHOWARI'); }
function dummyMarksGarola()     { generateDummyMarksForBlock_('GAROLA'); }
function dummyMarksGehra()      { generateDummyMarksForBlock_('GEHRA'); }
function dummyMarksHardaspura() { generateDummyMarksForBlock_('HARDASPURA'); }
function dummyMarksKalhel()     { generateDummyMarksForBlock_('KALHEL'); }
function dummyMarksKiani()      { generateDummyMarksForBlock_('KIANI'); }
function dummyMarksMehla()      { generateDummyMarksForBlock_('MEHLA'); }
function dummyMarksPangi()      { generateDummyMarksForBlock_('PANGI'); }
function dummyMarksSalooni()    { generateDummyMarksForBlock_('SALOONI'); }
function dummyMarksSihunta()    { generateDummyMarksForBlock_('SIHUNTA'); }
function dummyMarksSundla()     { generateDummyMarksForBlock_('SUNDLA'); }
function dummyMarksTissa()      { generateDummyMarksForBlock_('TISSA'); }

/**
 * Runs all 15 Block dummy-marks generations back-to-back in a single
 * execution. Logs progress after each Block/Class so if it DOES time out
 * partway through, you can see from View > Logs (Execution log) exactly
 * which Blocks finished, and just run the remaining individual functions
 * above for the rest - already-written (Student, Exam) rows are skipped on
 * re-run, so nothing gets duplicated.
 */
function generateDummyMarksAllBlocks() {
  const blocks = [
    'BANIKHET', 'BHARMOUR', 'CHAMBA', 'CHOWARI', 'GAROLA', 'GEHRA', 'HARDASPURA',
    'KALHEL', 'KIANI', 'MEHLA', 'PANGI', 'SALOONI', 'SIHUNTA', 'SUNDLA', 'TISSA'
  ];
  blocks.forEach(block => generateDummyMarksForBlock_(block));
  Logger.log('All 15 Block dummy-marks runs complete.');
}

/**
 * Does the actual work for one Block: for each Class that has active
 * students, ensures Marks_Class<N> exists (getOrCreateMarksSheet_) with
 * every subject column any of Test 1-4 needs, then appends one row per
 * (student, exam) with random marks for every subject that student takes -
 * batched into a SINGLE setValues() call per Class rather than per-row/
 * per-cell writes (the same lock-contention/N+1 lesson applied to
 * saveVerification and saveSurveyFromBuilder earlier tonight - this
 * function holds no lock at all, but the same "batch, don't loop Sheets API
 * calls" principle still matters at this row count).
 */
function generateDummyMarksForBlock_(block) {
  const blockMap = getBlockDataMap_(); // Markscode.gs
  const id = blockMap[block.trim().toLowerCase()];
  if (!id) { Logger.log('Block "' + block + '": no row in BlockDataSheets - skipping.'); return; }

  let ss;
  try {
    ss = SpreadsheetApp.openById(id);
  } catch (e) {
    Logger.log('Block "' + block + '": could not open spreadsheet ' + id + ' - ' + e);
    return;
  }

  const studentsSheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.gs
  if (!studentsSheet) { Logger.log('Block "' + block + '": no "' + MARKS_CONFIG.STUDENTS_SHEET + '" sheet - skipping.'); return; }

  const exams = getActiveExams().filter(e => DUMMY_MARKS_TARGET_EXAM_NAMES_.indexOf(e.name) !== -1); // Markscode.gs
  if (exams.length === 0) { Logger.log('No active exams named Test 1-4 found - nothing to do for Block "' + block + '".'); return; }
  if (exams.length < DUMMY_MARKS_TARGET_EXAM_NAMES_.length) {
    Logger.log('Warning: only found ' + exams.length + ' of the 4 target exams active (' + exams.map(e => e.name).join(', ') + ') - check the Exams sheet if this is unexpected.');
  }

  const values = studentsSheet.getDataRange().getValues();
  const headers = values[0] || [];
  // colIndexes_ THROWS (not -1) on a missing column - caught here so a
  // malformed Students sheet in one Block just gets skipped/logged rather
  // than aborting the whole run (matters most for generateDummyMarksAllBlocks(),
  // which shouldn't let one bad Block stop the other 14).
  let idx;
  try {
    idx = colIndexes_(headers, ['Student ID', 'Name', 'School Code', 'Class', 'Section', 'Gender', 'Status']); // Markscode.gs
  } catch (e) {
    Logger.log('Block "' + block + '": Students sheet missing required columns - skipping. (' + e.message + ')');
    return;
  }
  const idxRoll = headers.indexOf('Roll Number');
  const idxSubjects = headers.indexOf('Subjects');

  // Group active students by Class, carrying everything
  // studentTakesSubject_/ensureRosterRows_'s row-building logic needs per
  // student.
  const byClass = {};
  values.slice(1).forEach(r => {
    if (String(r[idx['Status']] || '').trim().toLowerCase() !== 'active') return;
    const classNum = normalizeCode_(r[idx['Class']]); // Markscode.gs
    if (!classNum) return;
    if (!byClass[classNum]) byClass[classNum] = [];
    byClass[classNum].push({
      studentId: normalizeCode_(r[idx['Student ID']]),
      name: String(r[idx['Name']] || '').trim(),
      schoolCode: normalizeCode_(r[idx['School Code']]),
      section: String(r[idx['Section']] || '').trim(),
      gender: String(r[idx['Gender']] || '').trim(),
      rollNumber: idxRoll !== -1 ? String(r[idxRoll] || '').trim() : '',
      electives: idxSubjects !== -1 ? parseRoleList_(r[idxSubjects]) : [] // Utilities.gs
    });
  });

  const classNums = Object.keys(byClass).filter(c => isValidClassNum_(c)); // Markscode.gs
  Logger.log('Block "' + block + '": ' + classNums.length + ' Class(es) with active students: ' + classNums.join(', '));

  const schoolMetaCache = {};
  const locationEligibleCache = {}; // "examId|schoolCode|classNum" -> bool

  classNums.forEach(classNum => {
    const roster = byClass[classNum];
    Logger.log('Block "' + block + '", Class ' + classNum + ': starting - ' + roster.length + ' active student(s) in roster.');

    // Union of subjects across all 4 target exams, so the sheet gets every
    // needed column in ONE getOrCreateMarksSheet_ call - subjectsByExamId
    // keyed by exam so the per-exam mark-writing loop below doesn't
    // recompute it per student.
    const subjectsByExamId = {};
    const unionByName = {};
    exams.forEach(exam => {
      const subj = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.name), exam); // Markscode.gs
      subjectsByExamId[exam.examId] = subj;
      subj.forEach(s => { unionByName[s.name] = s; });
    });
    const unionSubjects = Object.keys(unionByName).map(n => unionByName[n]);
    Logger.log('Block "' + block + '", Class ' + classNum + ': ' + unionSubjects.length + ' subject column(s) needed across Test 1-4.');
    if (unionSubjects.length === 0) {
      Logger.log('Block "' + block + '", Class ' + classNum + ': no subjects configured for Test 1-4 - skipping.');
      return;
    }

    const sheet = getOrCreateMarksSheet_(roster[0].schoolCode, classNum, unionSubjects); // Markscode.gs
    Logger.log('Block "' + block + '", Class ' + classNum + ': sheet ready (' + sheet.getName() + '), building header index.');
    const sheetHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col = {};
    sheetHeaders.forEach((h, i) => { col[h] = i; });

    // Existing studentId|examId rows - re-running this function skips rows
    // a previous run already wrote, instead of duplicating them.
    const existingKeys = {};
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues().forEach(r => {
        const sid = normalizeCode_(r[col['Student ID']]);
        const eid = String(r[col['Exam ID']] || '').trim();
        if (sid && eid) existingKeys[sid + '|' + eid] = true;
      });
    }
    Logger.log('Block "' + block + '", Class ' + classNum + ': ' + (lastRow > 1 ? lastRow - 1 : 0) + ' existing row(s) found; building rows to append.');

    const now = new Date();
    const toAppend = [];
    exams.forEach(exam => {
      const subjectsForExam = subjectsByExamId[exam.examId];
      if (subjectsForExam.length === 0) return;
      Logger.log('Block "' + block + '", Class ' + classNum + ', Exam "' + exam.name + '": processing ' + roster.length + ' student(s).');

      let processed = 0;
      roster.forEach(stu => {
        processed++;
        if (processed % 500 === 0) Logger.log('Block "' + block + '", Class ' + classNum + ', Exam "' + exam.name + '": ' + processed + '/' + roster.length + ' students processed so far.');
        const key = stu.studentId + '|' + exam.examId;
        if (existingKeys[key]) return;

        const eligKey = exam.examId + '|' + stu.schoolCode + '|' + classNum;
        if (!(eligKey in locationEligibleCache)) {
          locationEligibleCache[eligKey] = examLocationEligible_(exam, stu.schoolCode, classNum).ok; // Markscode.gs
        }
        if (!locationEligibleCache[eligKey]) return;

        if (!schoolMetaCache[stu.schoolCode]) schoolMetaCache[stu.schoolCode] = getSchoolMeta_(stu.schoolCode); // Markscode.gs
        const schoolMeta = schoolMetaCache[stu.schoolCode];

        const row = new Array(sheetHeaders.length).fill('');
        row[col['Student ID']] = stu.studentId;
        row[col['Student Name']] = stu.name;
        row[col['School Code']] = stu.schoolCode;
        row[col['School Name']] = schoolMeta.name;
        row[col['Block']] = schoolMeta.block;
        row[col['Cluster']] = schoolMeta.cluster;
        row[col['Section']] = stu.section;
        row[col['Gender']] = stu.gender;
        row[col['Status']] = 'Active';
        row[col['Exam ID']] = exam.examId;
        row[col['Exam Name']] = exam.name;

        subjectsForExam.forEach(s => {
          if (!studentTakesSubject_(stu, s)) return; // Markscode.gs
          const ci = col[s.name];
          if (ci === undefined) return;
          row[ci] = Math.floor(Math.random() * (s.maxMarks + 1));
        });

        row[col['Last Updated By']] = DUMMY_MARKER_;
        row[col['Last Updated On']] = now;

        toAppend.push(row);
        existingKeys[key] = true;
      });
    });

    if (toAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, sheetHeaders.length).setValues(toAppend);
    }
    Logger.log('Block "' + block + '", Class ' + classNum + ': ' + toAppend.length + ' row(s) written (' + roster.length + ' students x up to ' + exams.length + ' exams).');
  });

  Logger.log('Block "' + block + '" complete.');
}
