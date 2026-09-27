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
 * Marks are mostly a uniformly random number within [0, Maximum Marks]
 * (~85% of cells), with the rest split evenly across a blank cell (not yet
 * entered) and the same special status values the real Marks Collection UI
 * accepts instead of a number (MARKS_CONFIG.STATUS_VALUES, Markscode.gs -
 * Pending/Absent/Migrated/Leave, matched case-insensitively by
 * saveMarksGrid) - see dummyMarkValue_ below. This is for every subject a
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
 * B) All 15, fully automatically, via a self-rescheduling trigger: run
 *    startDummyDataRegeneration() once (deletes existing dummy data, then
 *    generates fresh) or generateDummyMarksAllBlocksAutoResume() (generate
 *    only, no delete) - see the AUTO-RESUME REGENERATION section below.
 *    (2026-09-10 - the old single-execution generateDummyMarksAllBlocks()/
 *    regenerateDummyMarksAllBlocks(), which just chained all 15 Blocks with
 *    no way to resume after a timeout, were removed once this trigger-based
 *    path existed - it does the same job without the "routinely exceeds
 *    Apps Script's 6-minute cap" problem those had.)
 */

// Matches the Exams sheet's real "Exam Name" values (2026-09-08, "No
// active exams named Test 1-4 found" reported live for every Block) -
// confirmed directly against the live Exams sheet: rows are named "Unit
// Test 1".."Unit Test 4" (Exam ID "Test_1".."Test_4"), never bare "Test 1"
// etc. - that bare form never existed, this was wrong from the start.
const DUMMY_MARKS_TARGET_EXAM_NAMES_ = ['Unit Test 1', 'Unit Test 2', 'Unit Test 3', 'Unit Test 4'];
const DUMMY_MARKER_ = 'DUMMY_DATA_GENERATOR';
const DUMMY_MARKS_BLOCKS_ = [
  'BANIKHET', 'BHARMOUR', 'CHAMBA', 'CHOWARI', 'GAROLA', 'GEHRA', 'HARDASPURA',
  'KALHEL', 'KIANI', 'MEHLA', 'PANGI', 'SALOONI', 'SIHUNTA', 'SUNDLA', 'TISSA'
]; // single source of truth - deleteDummyMarksAllBlocks/the auto-resume trigger below all use this SAME list

/**
 * One Subject cell's dummy value - ~85% a plain random number 0-maxMarks,
 * the remaining ~15% split evenly across a blank cell (not yet entered) and
 * MARKS_CONFIG.STATUS_VALUES itself (Markscode.gs - currently Pending/
 * Absent/Migrated/Leave), so generated data actually exercises how every
 * report/dashboard handles a realistic mix of numeric and non-numeric
 * cells, not just numbers. Reads STATUS_VALUES directly rather than
 * hardcoding the list, so this stays in sync if that config ever changes.
 */
function dummyMarkValue_(maxMarks) {
  const r = Math.random();
  if (r < 0.85) return Math.floor(Math.random() * (maxMarks + 1));
  const options = [''].concat(MARKS_CONFIG.STATUS_VALUES); // Markscode.gs - ['', 'Pending', 'Absent', 'Migrated', 'Leave']
  const bucketSize = 0.15 / options.length;
  const idx = Math.min(Math.floor((r - 0.85) / bucketSize), options.length - 1);
  return options[idx];
}

function dummyMarksBanikhet()   { requireEditorContext_(); generateDummyMarksForBlock_('BANIKHET'); }
function dummyMarksBharmour()   { requireEditorContext_(); generateDummyMarksForBlock_('BHARMOUR'); }
function dummyMarksChamba()     { requireEditorContext_(); generateDummyMarksForBlock_('CHAMBA'); }
function dummyMarksChowari()    { requireEditorContext_(); generateDummyMarksForBlock_('CHOWARI'); }
function dummyMarksGarola()     { requireEditorContext_(); generateDummyMarksForBlock_('GAROLA'); }
function dummyMarksGehra()      { requireEditorContext_(); generateDummyMarksForBlock_('GEHRA'); }
function dummyMarksHardaspura() { requireEditorContext_(); generateDummyMarksForBlock_('HARDASPURA'); }
function dummyMarksKalhel()     { requireEditorContext_(); generateDummyMarksForBlock_('KALHEL'); }
function dummyMarksKiani()      { requireEditorContext_(); generateDummyMarksForBlock_('KIANI'); }
function dummyMarksMehla()      { requireEditorContext_(); generateDummyMarksForBlock_('MEHLA'); }
function dummyMarksPangi()      { requireEditorContext_(); generateDummyMarksForBlock_('PANGI'); }
function dummyMarksSalooni()    { requireEditorContext_(); generateDummyMarksForBlock_('SALOONI'); }
function dummyMarksSihunta()    { requireEditorContext_(); generateDummyMarksForBlock_('SIHUNTA'); }
function dummyMarksSundla()     { requireEditorContext_(); generateDummyMarksForBlock_('SUNDLA'); }
function dummyMarksTissa()      { requireEditorContext_(); generateDummyMarksForBlock_('TISSA'); }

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
/**
 * Returns the total number of NEW (student, exam) rows actually written
 * this call, across every Class in this Block - 0 if nothing was written
 * (either because everything was already up to date, or the Block/Students
 * sheet/exams couldn't be found). The auto-resume trigger below
 * (generateDummyMarksAllBlocksAutoResume, 2026-09-09) uses this return
 * value across all 15 Blocks to detect "nothing left to do anywhere" and
 * remove itself.
 */
function generateDummyMarksForBlock_(block) {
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

  // Matched against exam.examName (the raw "Exam Name" column), NOT
  // exam.name (2026-09-03 - exam.name prefers a custom Title once one is
  // set, e.g. "This is the title, the Name of this Exam is Test 1", which
  // would never match "Test 1" here - this exact gap is what silently
  // broke a full regeneration run before this fix, and was ALSO already
  // breaking real Teachers' Marks entry for the same reason, see
  // getActiveExams', Markscode.gs).
  const exams = getActiveExams().filter(e => DUMMY_MARKS_TARGET_EXAM_NAMES_.indexOf(e.examName) !== -1); // Markscode.gs
  if (exams.length === 0) { Logger.log('No active exams named Test 1-4 found - nothing to do for Block "' + block + '".'); return 0; }
  if (exams.length < DUMMY_MARKS_TARGET_EXAM_NAMES_.length) {
    Logger.log('Warning: only found ' + exams.length + ' of the 4 target exams active (' + exams.map(e => e.examName).join(', ') + ') - check the Exams sheet if this is unexpected.');
  }

  const values = studentsSheet.getDataRange().getValues();
  const headers = values[0] || [];
  // colIndexes_ THROWS (not -1) on a missing column - caught here so a
  // malformed Students sheet in one Block just gets skipped/logged rather
  // than aborting the whole run (matters most for generateDummyMarksAllBlocksAutoResume(),
  // which shouldn't let one bad Block stop the other 14).
  let idx;
  try {
    idx = colIndexes_(headers, ['Student ID', 'Name', 'School Code', 'Class', 'Section', 'Gender', 'Status']); // Markscode.gs
  } catch (e) {
    Logger.log('Block "' + block + '": Students sheet missing required columns - skipping. (' + e.message + ')');
    return 0;
  }
  const idxRoll = headers.indexOf('Roll Number');
  const idxSubjects = headers.indexOf('Subjects');
  const idxCategory = headers.indexOf('Social Category');
  // Optional column - see studentTakesSubject_'s stream-matching rule,
  // Markscode.gs (2026-09-11 fix for Stream-scoped Compulsory subjects
  // like Class 11/12's "Public Administration" appearing once per Stream).
  const idxStream = headers.indexOf('Stream');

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
      socialCategory: idxCategory !== -1 ? String(r[idxCategory] || '').trim() : '',
      electives: idxSubjects !== -1 ? parseRoleList_(r[idxSubjects]) : [], // Utilities.gs
      stream: idxStream !== -1 ? String(r[idxStream] || '').trim() : ''
    });
  });

  const classNums = Object.keys(byClass).filter(c => isValidClassNum_(c)); // Markscode.gs
  Logger.log('Block "' + block + '": ' + classNums.length + ' Class(es) with active students: ' + classNums.join(', '));

  const schoolMetaCache = {};
  const locationEligibleCache = {}; // "examId|schoolCode|classNum" -> bool
  let totalWrittenThisBlock = 0;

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
      const subj = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); // Markscode.gs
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
        row[col['Roll Number']] = stu.rollNumber;
        row[col['School Code']] = stu.schoolCode;
        row[col['School Name']] = schoolMeta.name;
        row[col['Block']] = schoolMeta.block;
        row[col['Cluster']] = schoolMeta.cluster;
        row[col['Section']] = stu.section;
        row[col['Gender']] = stu.gender;
        row[col['Social Category']] = stu.socialCategory;
        row[col['Status']] = 'Active';
        row[col['Exam ID']] = exam.examId;
        row[col['Exam Name']] = exam.examName;

        subjectsForExam.forEach(s => {
          if (!studentTakesSubject_(stu, s)) return; // Markscode.gs
          const ci = col[s.name];
          if (ci === undefined) return;
          row[ci] = dummyMarkValue_(s.maxMarks);
          // Paired "<Subject> - Max Marks" column (2026-09-03,
          // subjectMaxMarksColName_, Markscode.gs) - this row's own
          // reference copy, written every time regardless of whether the
          // mark itself came out numeric or blank/a status word.
          const maxCi = col[subjectMaxMarksColName_(s.name)];
          if (maxCi !== undefined) row[maxCi] = s.maxMarks;
        });

        // Migrated-row enforcement (2026-09-10, "if a student is marked
        // Migrated in one Subject, it should be marked Migrated in all
        // the subjects of that exam" - requested live) - mirrors
        // saveMarksGrid's own real-save enforcement (Markscode.gs,
        // "Migrated-row enforcement" comment there) exactly: a genuine
        // Teacher save already guarantees this, but this generator writes
        // straight via setValues(), bypassing saveMarksGrid entirely - so
        // it needs the SAME rule applied by hand here, or dummyMarkValue_'s
        // independent per-Subject randomness could otherwise produce a row
        // no real save could ever leave behind (Migrated in one Subject,
        // a real number in another for the same Exam).
        const isMigratedRow = subjectsForExam.some(s => { const ci = col[s.name]; return ci !== undefined && row[ci] === 'Migrated'; });
        if (isMigratedRow) {
          subjectsForExam.forEach(s => {
            if (!studentTakesSubject_(stu, s)) return; // Markscode.gs
            const ci = col[s.name];
            if (ci === undefined) return;
            row[ci] = 'Migrated';
            const maxCi = col[subjectMaxMarksColName_(s.name)];
            if (maxCi !== undefined) row[maxCi] = s.maxMarks;
          });
          if (col['Migrated'] !== undefined) row[col['Migrated']] = 'Migrated';
        }

        row[col['Last Updated By']] = DUMMY_MARKER_;
        row[col['Last Updated On']] = now;

        toAppend.push(row);
        existingKeys[key] = true;
      });
    });

    totalWrittenThisBlock += toAppend.length;
    if (toAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, sheetHeaders.length).setValues(toAppend);
    }
    Logger.log('Block "' + block + '", Class ' + classNum + ': ' + toAppend.length + ' row(s) written (' + roster.length + ' students x up to ' + exams.length + ' exams).');
    // Deliberately NOT calling refreshMarksRollupForClass_ here (removed
    // 2026-09-09, same day it was added) - real live evidence (clasp logs)
    // showed calling it once per distinct School in a Class re-fetches and
    // re-parses the SAME shared, cached Marks_ClassN sheet data once per
    // School (computeSubjectAverageCellsForClass_ -> getMarksSheetRows_
    // are both keyed by Block+Class, not School - the "cache HIT" is real,
    // but even a hit costs tens-to-hundreds of ms to deserialize a large
    // cached blob, and a Block with 100+ Schools in one Class multiplies
    // that hundreds of times over, per Class - easily adding minutes per
    // Block and making this generator's own executions run long enough to
    // routinely collide with a manual run's LockService check). Dummy-
    // generated data now falls back to a live scan for reports (same speed
    // as before the rollup feature existed) until a REAL saveMarksGrid
    // happens for that School+Class - the production rollup path itself
    // (saveMarksGrid, Markscode.gs) is untouched and unaffected by this;
    // only this one-time throwaway test-data script's OWN attempt to also
    // pre-populate it is being removed, since it was never worth this cost
    // for a script whose only job is generating random test numbers.
  });

  // Pre-existing gap, fixed 2026-09-09 while adding the rollup refresh
  // above: this generator writes marks directly via setValues(), entirely
  // bypassing saveMarksGrid's own epoch bump (Markscode.gs) - meaning a
  // previously-cached report for this Block could otherwise keep serving
  // stale data for up to MARKS_CONFIG.CACHE_SECONDS after a regeneration.
  // One bump per Block run is enough (every School's report cache in this
  // Block keys on this same Block epoch - see blockMarksEpoch_/
  // bumpBlockMarksEpoch_, Markscode.gs).
  bumpBlockMarksEpoch_(block); // Markscode.gs - also what keeps the consolidated Block/Cluster tables self-refreshing (2026-09-17, see isConsolidatedTablesBuildDoneForBlock_'s comment, ReportsCode.gs) - nothing extra to call for that here either.
  Logger.log('Block "' + block + '" complete - ' + totalWrittenThisBlock + ' row(s) written this call.');
  markDummyGenDoneForBlock_(block); // this file, above - reaching this line means every Class in this Block was fully processed, so future passes can skip re-scanning it entirely
  return totalWrittenThisBlock;
}

/**
 * Deletes every dummy-generated row (DUMMY_MARKER_ in "Last Updated By")
 * from every Marks_Class<N> sheet in one Block's spreadsheet (2026-09-08,
 * "delete the dummy data and rewrite it" - requested live). Reads each
 * Class sheet ONCE, filters out dummy rows in memory, then rewrites the
 * data range in a SINGLE setValues() call - not one deleteRow() per row,
 * which would mean thousands of individual API calls at this data's scale.
 * A real Teacher's own save is untouched - only a row whose "Last Updated
 * By" is EXACTLY DUMMY_MARKER_ is removed, never anything else.
 */
function deleteDummyMarksForBlock_(block) {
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

  const sheets = ss.getSheets().filter(sh => sh.getName().indexOf('Marks_Class') === 0);
  Logger.log('Block "' + block + '": ' + sheets.length + ' Marks_Class* sheet(s) found.');

  sheets.forEach(sheet => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log('Block "' + block + '", ' + sheet.getName() + ': no data rows - skipping.'); return; }
    const numCols = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, numCols).getValues()[0];
    const idxUpdatedBy = headers.indexOf('Last Updated By');
    if (idxUpdatedBy === -1) { Logger.log('Block "' + block + '", ' + sheet.getName() + ': no "Last Updated By" column - skipping.'); return; }

    const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    const kept = values.filter(r => String(r[idxUpdatedBy] || '').trim() !== DUMMY_MARKER_);
    const removedCount = values.length - kept.length;
    if (removedCount === 0) { Logger.log('Block "' + block + '", ' + sheet.getName() + ': no dummy rows found.'); return; }

    sheet.getRange(2, 1, values.length, numCols).clearContent();
    if (kept.length > 0) sheet.getRange(2, 1, kept.length, numCols).setValues(kept);
    Logger.log('Block "' + block + '", ' + sheet.getName() + ': removed ' + removedCount + ' dummy row(s), kept ' + kept.length + ' real row(s).');
  });

  clearDummyGenDoneForBlock_(block); // this file, above - undo any "done" flag so a future regeneration doesn't wrongly skip this Block's now-deleted data
  // 2026-09-17: this function never bumped the Block's marks epoch at all
  // (unlike generateDummyMarksForBlock_, above) - a real pre-existing gap
  // for report-cache staleness too, not just the consolidated tables below,
  // since nothing else here changes blockMarksEpoch_/bumpBlockMarksEpoch_'s
  // (Markscode.gs) stored value after a deletion. One cheap bump fixes
  // both: report caches AND isConsolidatedTablesBuildDoneForBlock_'s
  // (ReportsCode.gs) epoch comparison both now correctly see this Block as
  // stale after a deletion, same as after a generation.
  bumpBlockMarksEpoch_(block); // Markscode.gs
  Logger.log('Block "' + block + '" dummy-data deletion complete.');
}

/** Runs deleteDummyMarksForBlock_ across all 15 Blocks in one execution - cheap (2 Sheets API calls per Class sheet, no per-row deletes), so unlike the generator this shouldn't need per-Block chunking for execution-time reasons. */
function deleteDummyMarksAllBlocks() {
  requireEditorContext_();
  DUMMY_MARKS_BLOCKS_.forEach(block => deleteDummyMarksForBlock_(block));
  Logger.log('All 15 Blocks: dummy-data deletion complete.');
}

// "Delete every existing dummy row, then generate a fresh set" - see
// startDummyDataRegeneration() below (AUTO-RESUME REGENERATION section) -
// the trigger-based replacement for what used to be a plain
// regenerateDummyMarksAllBlocks() convenience wrapper (removed 2026-09-10,
// superseded once that trigger existed - the plain version had no way to
// resume the generation half after an execution-time timeout, which
// startDummyDataRegeneration()'s auto-resume trigger fixes).

/**
 * ============================================================
 * AUTO-RESUME REGENERATION (2026-09-09) - regenerateDummyMarksAllBlocks/
 * generateDummyMarksAllBlocks routinely exceed Apps Script's 6-minute
 * per-execution cap across 15 Blocks worth of data, needing the editor's
 * Run button clicked over and over to finish - tedious. This wraps the
 * SAME per-Block logic in a self-rescheduling time-driven trigger instead:
 * each firing does as much work as it fits in one execution, then either
 * reschedules itself (generateDummyMarksForBlock_ reported new rows
 * written somewhere) or removes itself (every Block reported 0 - nothing
 * left to do) - no manual re-running needed. DUMMY_AUTO_RESUME_INTERVAL_
 * MINUTES_ is deliberately longer than the 6-minute execution cap so two
 * firings can never genuinely overlap in normal operation; LockService
 * below is just belt-and-suspenders (e.g. a manual run colliding with a
 * scheduled one) - correctness doesn't depend on it, since
 * generateDummyMarksForBlock_ is already idempotent (skips any (Student,
 * Exam) row already written).
 * ============================================================
 */
const DUMMY_AUTO_RESUME_TRIGGER_FN_ = 'generateDummyMarksAllBlocksAutoResume';
const DUMMY_AUTO_RESUME_INTERVAL_MINUTES_ = 10;
// Checked/set by regenerateDummyDataThenRollups_ and
// generateDummyMarksAllBlocksAutoResume's own "COMPLETE" branch below -
// see regenerateDummyDataThenRollups_'s own comment for the full flow.
const CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_ = 'CHAIN_ROLLUPS_AFTER_DUMMY_GEN';

/**
 * "Done" flag per Block (2026-09-09, fixing a real live report - progress
 * appeared stuck re-processing the same 2-3 Blocks every pass). Root
 * cause: generateDummyMarksForBlock_ re-reads and re-scans a Block's
 * ENTIRE roster and every existing Marks_ClassN row on EVERY pass just to
 * confirm there's nothing left to write - for a large enough Block, that
 * confirmation scan alone can consume most/all of a pass's time budget,
 * so the auto-resume loop never gets far enough into DUMMY_MARKS_BLOCKS_
 * to even START a later Block. A Script Property flag lets a fully-done
 * Block be skipped in O(1) instead of being re-scanned from scratch every
 * ~10 minutes. Safe to key off "did generateDummyMarksForBlock_ return
 * normally" (see where this is set, below) - it iterates every Class in
 * one call with no early-exit that leaves work undone; the only way it
 * DOESN'T fully finish a Block is being killed by the platform for
 * exceeding execution time, in which case control never reaches the line
 * that sets this flag anyway.
 */
function dummyGenDoneKey_(block) {
  return 'DUMMY_GEN_DONE_' + String(block || '').trim().toUpperCase();
}
function isDummyGenDoneForBlock_(block) {
  return PropertiesService.getScriptProperties().getProperty(dummyGenDoneKey_(block)) === '1';
}
function markDummyGenDoneForBlock_(block) {
  PropertiesService.getScriptProperties().setProperty(dummyGenDoneKey_(block), '1');
}
function clearDummyGenDoneForBlock_(block) {
  PropertiesService.getScriptProperties().deleteProperty(dummyGenDoneKey_(block));
}

/**
 * Run this ONCE from the editor to start: deletes existing dummy data,
 * then works through all 15 Blocks a little at a time, fully automatically
 * (via a time-driven trigger), until done - no need to keep clicking Run.
 *
 * Trigger scheduled BEFORE deletion (not after) - deleteDummyMarksAllBlocks
 * is normally fast, but now that Classes are fully populated from a prior
 * run, a slow/large enough Block spreadsheet could in principle still push
 * this past the 6-minute cap; scheduling first means even that gets a
 * retry instead of silently stalling. One known limitation this doesn't
 * fully solve: the trigger's own handler (generateDummyMarksAllBlocksAuto
 * Resume) only RESUMES GENERATION, not deletion - if deletion itself times
 * out partway through, whichever Block(s) it didn't reach keep their OLD
 * dummy rows (generation will just skip them as already-existing, not
 * corrupt anything) until you notice and re-run deleteDummyMarksForBlock_
 * for that specific Block by hand.
 */
function startDummyDataRegeneration() {
  requireEditorContext_();
  ensureDummyAutoResumeTrigger_();
  deleteDummyMarksAllBlocks();
  generateDummyMarksAllBlocksAutoResume_(); // do the first chunk right now instead of waiting for the first scheduled tick
}

/**
 * ONE-STOP regeneration (2026-09-10, "I would like to have only one
 * function for that" - requested live, combining startDummyDataRegeneration()
 * above with the follow-up MarksRollup/DistrictAverageRollup backfill
 * steps, ReportsCode.gs, that used to be a separate manual step after
 * rewriting dummy data). Run this ONE function from the editor - deletes
 * every existing dummy row, regenerates fresh dummy marks (both via
 * startDummyDataRegeneration()'s own auto-resume trigger, exactly as
 * before), and once that generation has FULLY finished (which may take
 * several 10-minute passes), automatically resets and starts both rollup
 * backfills too, so MarksRollup/DistrictAverageRollup come back in sync
 * with the new dummy data without you having to notice generation
 * finished and go run those 3 functions by hand.
 *
 * Why this doesn't just call the rollup backfills directly, right here:
 * they'd be reading marks data the dummy-gen trigger hasn't written yet -
 * generation can take several passes to actually finish across all 15
 * Blocks. Instead this only sets a Script Property flag
 * (CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_, above); generateDummyMarksAllBlocksAutoResume's
 * own "every Block done - COMPLETE" branch below checks that flag and
 * only THEN (once generation is genuinely, fully done) resets and starts
 * both rollup backfills - each of which then does its own real work over
 * its own subsequent firings, fully independently of this one.
 */
function regenerateDummyDataThenRollups() {
  requireEditorContext_();
  PropertiesService.getScriptProperties().setProperty(CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_, '1');
  startDummyDataRegeneration();
}

/** Cancels an in-progress auto-resume run (e.g. if you want to stop early) - run this from the editor. Whichever Blocks already finished regenerating stay as they are; re-run startDummyDataRegeneration() to pick up again later (it re-deletes first, so don't use this mid-way through if you want to KEEP the partial progress - just let it keep running instead, or re-run generateDummyMarksAllBlocksAutoResume() manually without deleting). */
function stopDummyDataRegeneration() {
  requireEditorContext_();
  removeDummyAutoResumeTrigger_();
  Logger.log('Auto-resume trigger removed. Any already-regenerated Blocks are unaffected.');
}

function ensureDummyAutoResumeTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === DUMMY_AUTO_RESUME_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(DUMMY_AUTO_RESUME_TRIGGER_FN_).timeBased().everyMinutes(DUMMY_AUTO_RESUME_INTERVAL_MINUTES_).create();
}

function removeDummyAutoResumeTrigger_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === DUMMY_AUTO_RESUME_TRIGGER_FN_) ScriptApp.deleteTrigger(t);
  });
}

/**
 * The trigger's own entry point - also safe to run manually (e.g. to
 * resume a partially-completed run WITHOUT re-deleting first, unlike
 * startDummyDataRegeneration()). Does one execution's worth of work across
 * all 15 Blocks, then reschedules itself if anything is left, or removes
 * itself once every Block reports zero new rows written.
 *
 * The trigger is ensured FIRST, before any work or the lock (2026-09-09
 * fix - a real "Exceeded maximum execution time" kill was observed live,
 * and since ensureDummyAutoResumeTrigger_ used to only run AFTER the work
 * loop finished, a timed-out execution never reached it - no trigger ever
 * got scheduled, so the whole auto-resume mechanism silently died on its
 * very first timeout).
 *
 * Guard kept against two truly concurrent executions (briefly removed,
 * then reinstated same day after checking the actual docs instead of
 * assuming - see https://developers.google.com/apps-script/reference/lock/lock:
 * "The lock is automatically released when the script terminates" -
 * unqualified, so this covers an abrupt timeout-kill too, not just a
 * normal return). It's still needed: a MANUAL run (e.g. to kick off/
 * resume without re-deleting) could coincide with a SCHEDULED trigger
 * firing at the same moment - generateDummyMarksForBlock_'s existingKeys
 * idempotency check only protects against SEQUENTIAL re-runs, not two
 * truly concurrent executions both reading the same sheet state before
 * either writes, which could silently overwrite each other's newly-
 * appended rows.
 *
 * Uses tryAcquirePropertyLock_ (Utilities.gs), NOT LockService.getScriptLock()
 * (2026-09-10, "received this message in exam data entry screen" - a live
 * Teacher's marks save failed with "Could not update the roster right now
 * - another save is in progress", root-caused to THIS function holding
 * the same GLOBAL script lock for its entire run, every
 * DUMMY_AUTO_RESUME_INTERVAL_MINUTES_ minutes - completely unrelated to a
 * Teacher's own save, but blocking it anyway purely by sharing one
 * project-wide lock. See tryAcquirePropertyLock_'s own comment for the
 * full reasoning - this now uses its own dedicated flag instead).
 */
function generateDummyMarksAllBlocksAutoResume(e) { requireTriggerOrEditor_(e); return generateDummyMarksAllBlocksAutoResume_(); } // Utilities.js - trigger handler; code calls generateDummyMarksAllBlocksAutoResume_ directly
function generateDummyMarksAllBlocksAutoResume_() {
  ensureDummyAutoResumeTrigger_();
  const lockKey = 'DUMMY_GEN_AUTO_RESUME_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, 6.5 * 60 * 1000)) { // Utilities.gs - stale threshold comfortably above Apps Script's own ~6-minute execution cap, well under this trigger's own 10-minute interval
    Logger.log('Auto-resume: another run is already in progress - skipping this firing.');
    return;
  }
  try {
    let totalWritten = 0;
    DUMMY_MARKS_BLOCKS_.forEach(block => {
      // Skip a Block already confirmed fully done WITHOUT re-scanning it
      // (2026-09-09 fix - see dummyGenDoneKey_ and its comment block,
      // above) - this is what lets a pass actually reach and start LATER
      // Blocks instead of burning its whole time budget re-verifying
      // early ones that finished passes ago.
      if (isDummyGenDoneForBlock_(block)) {
        Logger.log('Block "' + block + '": already fully done (skipped, not re-scanned).');
        return;
      }
      totalWritten += (generateDummyMarksForBlock_(block) || 0);
    });
    if (totalWritten === 0) {
      removeDummyAutoResumeTrigger_();
      Logger.log('Auto-resume: every Block reports nothing left to write - COMPLETE. Trigger removed.');
      // Chain into the rollup backfills (2026-09-10) - only reached here
      // once dummy generation has genuinely finished (see
      // regenerateDummyDataThenRollups_'s own comment above for the full
      // flow) - never on a plain startDummyDataRegeneration()/manual run,
      // since the flag is only ever set by regenerateDummyDataThenRollups_.
      if (PropertiesService.getScriptProperties().getProperty(CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_) === '1') {
        PropertiesService.getScriptProperties().deleteProperty(CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_);
        Logger.log('Dummy data regeneration complete - starting MarksRollup/DistrictAverageRollup backfills to bring them back in sync...');
        resetMarksRollupBackfill_(); // ReportsCode.gs
        startMarksRollupBackfill_(); // ReportsCode.gs - schedules its own trigger + does its first chunk now
        resetDistrictRollupBackfill_(); // ReportsCode.gs
        startDistrictRollupBackfill_(); // ReportsCode.gs - same as above
      }
    } else {
      Logger.log('Auto-resume: wrote ' + totalWritten + ' row(s) this pass - more may remain, will fire again in ' + DUMMY_AUTO_RESUME_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}

/**
 * ONE-TIME RECOVERY (2026-09-16) - the first regenerateDummyDataThenRollups()
 * call got killed by Apps Script's ~6-minute execution cap partway through
 * deleteDummyMarksAllBlocks() (only BANIKHET through part of KALHEL had
 * their old dummy rows actually removed - see this file's own
 * "if deletion itself times out partway through" caveat on
 * startDummyDataRegeneration(), above), while the auto-resume trigger's
 * OWN generation pass was already running CONCURRENTLY over the same
 * Block order (its first firing happened automatically ~79s after the
 * deletion run started, well before deletion could finish even one Block
 * beyond BANIKHET). So every Block except BANIKHET (whose deletion
 * finished cleanly, seconds before generation could have reached it) may
 * hold a mix of still-stale old dummy rows and/or rows generation wrote
 * concurrently against a half-cleared sheet.
 *
 * Deletes dummy rows again for every Block except BANIKHET, to guarantee
 * a clean slate everywhere else without discarding BANIKHET's
 * already-good regenerated data. Safe/idempotent per Block (an
 * already-clean Block just logs "no dummy rows found") - re-run this
 * again if it times out partway through, same as deleteDummyMarksAllBlocks()
 * itself would need.
 */
function deleteDummyMarksExceptBanikhet_() {
  DUMMY_MARKS_BLOCKS_.filter(b => b !== 'BANIKHET').forEach(block => deleteDummyMarksForBlock_(block));
  Logger.log('deleteDummyMarksExceptBanikhet_: done.');
}

/** Runnable wrapper - Apps Script's editor Run dropdown hides any function whose name ends in "_", so this is the one to actually select/run. */
function runDeleteDummyMarksExceptBanikhet() { requireEditorContext_(); deleteDummyMarksExceptBanikhet_(); }

/**
 * Run this ONCE after deleteDummyMarksExceptBanikhet_() has confirmed every
 * non-BANIKHET Block is clean (no more "removed N dummy row(s)" lines,
 * only "no dummy rows found") - resumes generation via the SAME auto-resume
 * trigger mechanism as startDummyDataRegeneration(), but WITHOUT its
 * deletion step (which would otherwise wipe BANIKHET's already-good data
 * again). The CHAIN_ROLLUPS_AFTER_DUMMY_GEN_PROP_ flag set by the original
 * regenerateDummyDataThenRollups() call is untouched, so the rollup
 * backfills still auto-start once this generation pass genuinely finishes
 * everywhere.
 */
function resumeDummyGenerationAfterCleanup_() {
  ensureDummyAutoResumeTrigger_();
  generateDummyMarksAllBlocksAutoResume_();
}

/** Runnable wrapper - Apps Script's editor Run dropdown hides any function whose name ends in "_", so this is the one to actually select/run. */
function runResumeDummyGenerationAfterCleanup() { requireEditorContext_(); resumeDummyGenerationAfterCleanup_(); }
