/**
 * ============================================================
 * FORMULA-DRIVEN CONSOLIDATED TABLES - PILOT (FormulaTables.js) - 2026-10-01
 * ============================================================
 * Pilot of replacing the script-built GradeBandByCluster table (ReportsCode.js,
 * buildGradeBandConsolidatedTablesForBlock_) with a sheet whose NUMBERS are native
 * Sheets formulas over the per-subject "<Subject> - Grade" columns now in every
 * Marks_ClassN sheet (Markscode.js, subjectGradeHeaderFormula_). A saved mark changes a
 * Grade cell and the counts update by themselves - no rebuild job.
 *
 * ADDITIVE: writes a NEW sheet "GradeBandByClusterF" in the Block's data spreadsheet and
 * changes nothing else; the existing "GradeBandByCluster" stays as is, for comparison.
 *
 * Same columns as GradeBandByCluster:
 *   Cluster | Class | Subject | Exam Name | Below Basic (0-40%) | Basic (40-60%) |
 *   Proficient (60-80%) | Advanced (80-100%) | Total Students
 * The ROW LIST (which Cluster/Class/Subject/Exam combinations exist) is written by this script
 * from the Marks sheets; the five number columns on each row are formulas, e.g.
 *   =COUNTIFS(Marks_Class7!$G$2:$G, $A2, Marks_Class7!$N$2:$N, $D2, Marks_Class7!$Q$2:$Q, E$1)
 * (the band label in the header cell is the criterion). Run the builder again when a new Exam,
 * Subject or Cluster appears; the counts themselves never need a re-run.
 *
 * KNOWN DIFFERENCE from the script-built table (decided 2026-10-01): Absent/Pending/Leave count as Below Basic (added to that column below); BLANK cells do not (a blank can also mean "does not take this elective"). The script-built table counts a blank as 0 too, so expect it to be higher by exactly the blank cells. [older note follows] that one counts a non-numeric mark
 * (Absent/Pending/blank-with-status) as 0 marks ("Below Basic"); the Grade column is BLANK for
 * those, so the formula table counts only students with a real numeric mark. Expect the
 * formula table's totals to be lower by exactly those students - see compare...() below.
 *
 * Run order (Pangi pilot):
 *   1. buildGradeBandByClusterFormulasPangi()    - this file
 *   2. compareGradeBandByClusterFormulasPangi()  - this file; read the log
 * ============================================================
 */

const FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_ = 'GradeBandByClusterF';
const FORMULA_TABLE_BAND_LABELS_ = ['Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)'];

function formulaTableBlockSpreadsheet_(block) {
  const codes = schoolCodesInBlocks_([block]); // ReportsCode.js
  if (!codes.length) throw new Error('No Schools found for Block ' + block);
  return getDataSpreadsheetForSchool_(codes[0]); // Markscode.js
}

/**
 * OLD design (kept for reference, no longer called): five COUNTIFS per row, each rescanning whole
 * Marks_ClassN columns. Fine for PANGI (428 rows) but CHAMBA (128 schools, 35k Marks rows) timed out
 * ("Service Spreadsheets timed out") while writing/calculating them. Replaced below by a helper-sheet design.
 */
function buildGradeBandByClusterFormulasForBlockCountifs_(block) {
  const ss = formulaTableBlockSpreadsheet_(block);
  const headers = ['Cluster', 'Class', 'Subject', 'Exam Name'].concat(FORMULA_TABLE_BAND_LABELS_).concat(['Total Students']);
  const keyRows = [];   // [cluster, classLabel, subject, exam]
  const formulaRows = []; // [E..I formulas]

  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    const sheet = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
    if (!sheet || sheet.getLastRow() < 2) return;
    const lastCol = sheet.getLastColumn();
    const hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const iCluster = hdr.indexOf('Cluster'), iExam = hdr.indexOf('Exam Name');
    if (iCluster === -1 || iExam === -1) return;

    // distinct (Cluster, Exam Name) pairs that really have rows in this class
    const n = sheet.getLastRow() - 1;
    const clusters = sheet.getRange(2, iCluster + 1, n, 1).getValues();
    const exams = sheet.getRange(2, iExam + 1, n, 1).getValues();
    const pairs = {};
    for (let r = 0; r < n; r++) {
      const cl = String(clusters[r][0] || '').trim(), ex = String(exams[r][0] || '').trim();
      if (cl && ex) pairs[cl + '\u0001' + ex] = [cl, ex];
    }
    const pairList = Object.keys(pairs).map(function (k) { return pairs[k]; })
      .sort(function (a, b) { return a[0].localeCompare(b[0]) || a[1].localeCompare(b[1]); });

    const q = "'" + sheet.getName().replace(/'/g, "''") + "'!";
    const colRange = function (idx0) { const L = marksColLetter_(idx0); return q + '$' + L + '$2:$' + L; }; // Markscode.js
    const clusterRange = colRange(iCluster), examRange = colRange(iExam);
    const classLabel = gradeBandTableClassLabel_(c); // ReportsCode.js

    for (let i = 2; i < hdr.length; i++) {
      if (!isGradeColName_(hdr[i]) || !/ - Max Marks$/.test(String(hdr[i - 1] || ''))) continue; // Markscode.js
      const subject = String(hdr[i - 2]);
      const gradeRange = colRange(i);
      const marksRange = colRange(i - 2); // the subject's own marks column - holds the status words
      pairList.forEach(function (p) {
        const row = keyRows.length + 2; // sheet row this will land on
        keyRows.push([p[0], classLabel, subject, p[1]]);
        const f = [];
        for (let b = 0; b < 4; b++) {
          const bandHeaderCell = marksColLetter_(4 + b) + '$1'; // E..H row 1 holds the band label
          let formula = '=COUNTIFS(' + clusterRange + ',$A' + row + ',' + examRange + ',$D' + row + ',' + gradeRange + ',' + bandHeaderCell + ')';
          if (b === 0) {
            // Absent / Pending / Leave count as 0 marks, i.e. Below Basic (decided 2026-10-01, same rule as
            // numericMarksForAverage_, ReportsCode.js). Blank cells and Migrated / Not Opted do NOT count.
            ['Absent', 'Pending', 'Leave'].forEach(function (word) {
              formula += '+COUNTIFS(' + clusterRange + ',$A' + row + ',' + examRange + ',$D' + row + ',' + marksRange + ',"' + word + '")';
            });
          }
          f.push(formula);
        }
        f.push('=SUM(E' + row + ':H' + row + ')');
        formulaRows.push(f);
      });
    }
  });

  if (!keyRows.length) { // no Grade columns yet in this Block - an empty sheet would only confuse
    Logger.log('[FORMULA TABLE] ' + block + ': NOTHING WRITTEN - no "<Subject> - Grade" columns found in its Marks_ClassN sheets. Run applyMarksSheets for this Block (MarksSheetsMigration.js) first.');
    return;
  }
  let out = ss.getSheetByName(FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_);
  if (out) out.clear(); else out = ss.insertSheet(FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_);
  const needRows = keyRows.length + 1;
  if (out.getMaxRows() < needRows) out.insertRowsAfter(out.getMaxRows(), needRows - out.getMaxRows());
  out.getRange(1, 1, 1, headers.length).setValues([headers]);
  out.setFrozenRows(1);
  if (keyRows.length) {
    out.getRange(2, 1, keyRows.length, 4).setValues(keyRows);
    out.getRange(2, 5, formulaRows.length, 5).setFormulas(formulaRows);
  }
  SpreadsheetApp.flush();
  Logger.log('[FORMULA TABLE] ' + block + ': "' + FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_ + '" written - ' + keyRows.length + ' row(s), ' + (formulaRows.length * 5) + ' formula(s).');
}

/** Compares the formula table against the script-built GradeBandByCluster, row by row. */
function compareGradeBandByClusterFormulasForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block);
  const a = ss.getSheetByName(GRADE_BAND_TABLE_SHEET_NAMES_.cluster); // ReportsCode.js - script-built
  const f = ss.getSheetByName(FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_);
  if (!a) { Logger.log('[COMPARE] ' + block + ': no script-built "' + GRADE_BAND_TABLE_SHEET_NAMES_.cluster + '" sheet to compare with yet.'); return; }
  if (!f) { Logger.log('[COMPARE] ' + block + ': run the builder first - no "' + FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_ + '" sheet.'); return; }
  SpreadsheetApp.flush();
  const read = function (sh) {
    const v = sh.getDataRange().getValues(), m = {};
    v.slice(1).forEach(function (r) { if (r[0] !== '') m[[r[0], r[1], r[2], r[3]].join('|')] = r.slice(4, 9).map(Number); });
    return m;
  };
  const A = read(a), F = read(f);
  let same = 0, differ = 0, onlyScript = 0, onlyFormula = 0, totalScript = 0, totalFormula = 0;
  const samples = [], sampDiffer = [], sampOnlyScript = [], sampOnlyFormula = [], sampUnexplained = [];
  let explainedByBlanks = 0, unexplained = 0;
  Object.keys(A).forEach(function (k) {
    totalScript += A[k][4];
    if (!F[k]) { onlyScript++; if (sampOnlyScript.length < 10) sampOnlyScript.push('only in SCRIPT table: ' + k + '  script=' + A[k].join('/')); return; }
    totalFormula += F[k][4];
    if (A[k].join(',') === F[k].join(',')) same++;
    else {
      differ++;
      // "Explained": Basic/Proficient/Advanced identical and the script's Below Basic is >= the formula's - i.e. the
      // gap is only students with a blank mark cell, which the formula table deliberately does not count.
      const sa = A[k], fo = F[k];
      if (sa[1] === fo[1] && sa[2] === fo[2] && sa[3] === fo[3] && sa[0] >= fo[0]) explainedByBlanks++;
      else { unexplained++; if (sampUnexplained.length < 10) sampUnexplained.push('UNEXPLAINED: ' + k + '  script=' + sa.join('/') + '  formula=' + fo.join('/')); }
      if (sampDiffer.length < 6) sampDiffer.push(k + '  script=' + sa.join('/') + '  formula=' + fo.join('/'));
    }
  });
  Object.keys(F).forEach(function (k) { if (!A[k]) { onlyFormula++; if (sampOnlyFormula.length < 10) sampOnlyFormula.push('only in FORMULA table: ' + k + '  formula=' + F[k].join('/')); } });
  sampUnexplained.concat(sampOnlyScript).concat(sampOnlyFormula).concat(sampDiffer).forEach(function (s) { samples.push(s); });
  Logger.log('[COMPARE] ' + block + ': ' + same + ' row(s) identical, ' + differ + ' differ, ' + onlyScript + ' only in the script table, ' + onlyFormula + ' only in the formula table. Total Students (matching rows): script ' + totalScript + ' vs formula ' + totalFormula + '.');
  Logger.log('[COMPARE] Of the ' + differ + ' differing row(s): ' + explainedByBlanks + ' are explained by blank cells only (Basic/Proficient/Advanced identical, script Below Basic >= formula), ' + unexplained + ' are NOT explained.');
  samples.forEach(function (s) { Logger.log('[COMPARE]   ' + s); });
}

function buildGradeBandByClusterFormulasPangi()   { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('PANGI'); }
function compareGradeBandByClusterFormulasPangi() { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('PANGI'); }

/**
 * Diagnostic for the COMPARE difference: for ONE Class/Subject/Exam in a Block, counts what is in the
 * marks cells - real numbers vs each status word (Absent/Pending/...) vs blank - so we can see which of
 * those the script-built table counts as "Below Basic" and the formula table (Grade column) does not.
 */
function diagnoseGradeBandDifferenceForBlock_(block, classNum, subject, examName) {
  const ss = formulaTableBlockSpreadsheet_(block);
  const sheet = ss.getSheetByName(marksSheetName_(classNum)); // Markscode.js
  if (!sheet) { Logger.log('[DIAGNOSE] no sheet for class ' + classNum); return; }
  const values = sheet.getDataRange().getValues();
  const hdr = values[0];
  const iSub = hdr.indexOf(subject), iExam = hdr.indexOf('Exam Name'), iMig = hdr.indexOf('Migrated'), iGrade = hdr.indexOf(subject + ' - Grade');
  if (iSub === -1 || iExam === -1) { Logger.log('[DIAGNOSE] column "' + subject + '" or "Exam Name" not found'); return; }
  let numeric = 0, blank = 0, migratedRows = 0, gradeFilled = 0;
  const words = {};
  values.slice(1).forEach(function (r) {
    if (String(r[iExam]).trim() !== examName) return;
    if (iMig !== -1 && String(r[iMig]).trim().toLowerCase() === 'migrated') { migratedRows++; return; }
    const v = r[iSub];
    if (iGrade !== -1 && String(r[iGrade]).trim() !== '') gradeFilled++;
    if (v === '' || v === null) blank++;
    else if (typeof v === 'number') numeric++;
    else { const w = String(v).trim(); words[w] = (words[w] || 0) + 1; }
  });
  diagnoseLastBlank_ = blank;
  Logger.log('[DIAGNOSE] ' + block + ' Class ' + classNum + ' / ' + subject + ' / ' + examName + ': numeric marks=' + numeric + ', blank=' + blank + ', words=' + JSON.stringify(words) + ', migrated rows skipped=' + migratedRows + ', rows with a Grade=' + gradeFilled + '.');
}

function diagnoseGradeBandDifferencePangi() { requireEditorContext_(); diagnoseGradeBandDifferenceForBlock_('PANGI', '1', 'English', 'Unit Test 1'); }

let diagnoseLastBlank_ = 0; // set by diagnoseGradeBandDifferenceForBlock_ for the caller below

/**
 * Tests the explanation "the whole remaining gap is blank cells" on the 12 Class 1 rows whose
 * script-vs-formula gap was printed by compareGradeBandByClusterFormulasPangi (script total minus
 * formula total): each row's blank-cell count should equal its gap.
 */
function diagnoseBlankGapsPangi() {
  requireEditorContext_();
  const expectedGap = {
    'English|Unit Test 1': 8, 'Hindi|Unit Test 1': 3, 'Mathematics|Unit Test 1': 1, 'EVS|Unit Test 1': 1,
    'English|Unit Test 2': 1, 'Hindi|Unit Test 2': 1, 'Mathematics|Unit Test 2': 1, 'EVS|Unit Test 2': 1,
    'English|Unit Test 3': 3, 'Hindi|Unit Test 3': 7, 'Mathematics|Unit Test 3': 3, 'EVS|Unit Test 3': 7
  };
  let ok = 0, bad = 0;
  Object.keys(expectedGap).forEach(function (k) {
    const parts = k.split('|');
    diagnoseGradeBandDifferenceForBlock_('PANGI', '1', parts[0], parts[1]);
    if (diagnoseLastBlank_ === expectedGap[k]) ok++; else { bad++; Logger.log('[BLANK-GAP] MISMATCH ' + k + ': blank cells=' + diagnoseLastBlank_ + ' but gap=' + expectedGap[k]); }
  });
  Logger.log('[BLANK-GAP] ' + ok + ' of ' + (ok + bad) + ' rows: blank-cell count equals the script-vs-formula gap exactly.');
}

/**
 * Logs every Block's size (Schools, and Marks rows in each Class sheet, summed) so the biggest Block
 * can be picked for the formula-table pilot. Read-only. Run from the editor.
 */
function logBlockSizesForFormulaPilot() {
  requireEditorContext_();
  const out = [];
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { // GenerateDummyMarks.js
    try {
      const codes = schoolCodesInBlocks_([block]); // ReportsCode.js
      if (!codes.length) { out.push({ block: block, schools: 0, rows: 0, gradeCols: 0 }); return; }
      const ss = getDataSpreadsheetForSchool_(codes[0]); // Markscode.js
      let rows = 0, gradeCols = 0;
      ss.getSheets().forEach(function (sh) {
        if (sh.getName().indexOf(MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class') !== 0) return; // Markscode.js
        rows += Math.max(0, sh.getLastRow() - 1);
        const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
        hdr.forEach(function (h) { if (isGradeColName_(h)) gradeCols++; }); // Markscode.js
      });
      out.push({ block: block, schools: codes.length, rows: rows, gradeCols: gradeCols });
    } catch (e) { out.push({ block: block, schools: -1, rows: -1, gradeCols: -1, err: String(e) }); }
  });
  out.sort(function (a, b) { return b.rows - a.rows; });
  out.forEach(function (o) {
    Logger.log('[BLOCK SIZE] ' + o.block + ': ' + o.schools + ' school(s), ' + o.rows + ' Marks row(s) in total, ' + o.gradeCols + ' Grade column(s) already added' + (o.err ? ' - ERROR ' + o.err : '') + '.');
  });
}

// One build + one compare function per Block (the pilot started with Pangi, above).
function buildGradeBandByClusterFormulasBanikhet()   { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('BANIKHET'); }
function compareGradeBandByClusterFormulasBanikhet() { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('BANIKHET'); }
function buildGradeBandByClusterFormulasBharmour()   { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('BHARMOUR'); }
function compareGradeBandByClusterFormulasBharmour() { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('BHARMOUR'); }
function buildGradeBandByClusterFormulasChamba()     { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('CHAMBA'); }
function compareGradeBandByClusterFormulasChamba()   { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('CHAMBA'); }
function buildGradeBandByClusterFormulasChowari()    { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('CHOWARI'); }
function compareGradeBandByClusterFormulasChowari()  { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('CHOWARI'); }
function buildGradeBandByClusterFormulasGarola()     { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('GAROLA'); }
function compareGradeBandByClusterFormulasGarola()   { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('GAROLA'); }
function buildGradeBandByClusterFormulasGehra()      { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('GEHRA'); }
function compareGradeBandByClusterFormulasGehra()    { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('GEHRA'); }
function buildGradeBandByClusterFormulasHardaspura()   { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('HARDASPURA'); }
function compareGradeBandByClusterFormulasHardaspura() { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('HARDASPURA'); }
function buildGradeBandByClusterFormulasKalhel()     { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('KALHEL'); }
function compareGradeBandByClusterFormulasKalhel()   { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('KALHEL'); }
function buildGradeBandByClusterFormulasKiani()      { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('KIANI'); }
function compareGradeBandByClusterFormulasKiani()    { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('KIANI'); }
function buildGradeBandByClusterFormulasMehla()      { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('MEHLA'); }
function compareGradeBandByClusterFormulasMehla()    { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('MEHLA'); }
function buildGradeBandByClusterFormulasSalooni()    { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('SALOONI'); }
function compareGradeBandByClusterFormulasSalooni()  { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('SALOONI'); }
function buildGradeBandByClusterFormulasSihunta()    { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('SIHUNTA'); }
function compareGradeBandByClusterFormulasSihunta()  { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('SIHUNTA'); }
function buildGradeBandByClusterFormulasSundla()     { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('SUNDLA'); }
function compareGradeBandByClusterFormulasSundla()   { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('SUNDLA'); }
function buildGradeBandByClusterFormulasTissa()      { requireEditorContext_(); buildGradeBandByClusterFormulasForBlock_('TISSA'); }
function compareGradeBandByClusterFormulasTissa()    { requireEditorContext_(); compareGradeBandByClusterFormulasForBlock_('TISSA'); }

// ---------------------------------------------------------------------------------------------
// v2 (2026-10-02): HELPER-SHEET design - scales to the big Blocks. (v3, same day: groups by Exam ID.)
// One QUERY per (Class, Subject) summarises that subject once, into a small long table on a helper
// sheet "GradeBandHelperF" (Cluster | Exam ID | Band | Count - a few hundred rows at most). The main
// table's number cells are then cheap SUMIFS over that small helper block, not a scan of 35,000 Marks
// rows. The QUERY's third column is the Grade, or "Below Basic" for a mark of Absent / Pending / Leave
// (the rule decided 2026-10-01); blanks, Migrated and Not Opted are left out.
//
// v3: rows are keyed by EXAM ID, not by the Exam Name stored on each Marks row (that text goes stale
// when an exam is renamed - CHAMBA showed "Test 5" next to "Unit Test 5"). The Exam Name column shows
// the exam's CURRENT name (Exams sheet via getActiveExams, Markscode.js); the Exam ID sits in column J,
// which the SUMIFS read. An Exam ID that is not an active exam (e.g. a deleted test exam) gets no row,
// same as the script-built table. If an exam is renamed later, run the builder again.
// ---------------------------------------------------------------------------------------------
const FORMULA_TABLE_HELPER_SHEET_ = 'GradeBandHelperF';

function buildGradeBandByClusterFormulasForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block);
  syncFormulaReferenceSheetsForBlock_(block); // FormulaRefs.js - local SubjectsRef / ExamsRef that the Subject and Exam Name cells look up
  const info = getFormulaRefInfo_(); // FormulaRefs.js
  const offering = getFormulaOffering_(); // FormulaRefs.js - which subject/exam combinations the script-built tables report
  const headers = ['Cluster', 'Class', 'Subject', 'Exam Name'].concat(FORMULA_TABLE_BAND_LABELS_).concat(['Total Students', 'Exam ID']);
  const examName = examNameById_(getActiveExams()); // ReportsCode.js / Markscode.js - { examId: current exam name }
  const keyRows = [], examIds = [], subjCodes = [];
  const formulaRows = [];
  const helperLabels = [], helperFormulas = []; // one cell per helper column (sparse)
  let helperCols = 0;
  const H = "'" + FORMULA_TABLE_HELPER_SHEET_ + "'!";

  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    const sheet = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
    if (!sheet || sheet.getLastRow() < 2) return;
    const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const iCluster = hdr.indexOf('Cluster'), iExam = hdr.indexOf('Exam ID'), iMig = hdr.indexOf('Migrated');
    if (iCluster === -1 || iExam === -1) return;

    const n = sheet.getLastRow() - 1;
    const clusters = sheet.getRange(2, iCluster + 1, n, 1).getValues();
    const exams = sheet.getRange(2, iExam + 1, n, 1).getValues();
    const pairs = {};
    for (let r = 0; r < n; r++) {
      const cl = String(clusters[r][0] || '').trim(), ex = String(exams[r][0] || '').trim();
      if (cl && ex && examName[ex]) pairs[cl + '\u0001' + ex] = [cl, ex];
    }
    const pairList = Object.keys(pairs).map(function (k) { return pairs[k]; })
      .sort(function (a, b) { return a[0].localeCompare(b[0]) || String(examName[a[1]]).localeCompare(String(examName[b[1]])); });

    const q = "'" + sheet.getName().replace(/'/g, "''") + "'!";
    const colRange = function (idx0) { const L = marksColLetter_(idx0); return q + '$' + L + '$2:$' + L; }; // Markscode.js
    const classLabel = gradeBandTableClassLabel_(c); // ReportsCode.js

    for (let i = 2; i < hdr.length; i++) {
      if (!isGradeColName_(hdr[i]) || !/ - Max Marks$/.test(String(hdr[i - 1] || ''))) continue; // Markscode.js
      const subject = String(hdr[i - 2]);
      const g = colRange(i), m = colRange(i - 2);
      const derived = formulaDerivedBandExpr_(g, m, colRange(iExam), iMig !== -1 ? colRange(iMig) : '', offering.blanksCountable(c, subject)); // FormulaRefs.js - same rules as the script-built tables
      const h0 = helperCols; helperCols += 5; // 4 columns used + 1 gap
      helperLabels[h0] = classLabel + ' | ' + subject;
      helperFormulas[h0] = '=QUERY({' + colRange(iCluster) + ',' + colRange(iExam) + ',' + derived + '},"select Col1, Col2, Col3, count(Col3) where Col3 <> \'\' group by Col1, Col2, Col3",0)';
      const rng = function (k) { const L = marksColLetter_(h0 + k); return H + '$' + L + '$3:$' + L; }; // data starts on row 3 (row 1 = block title, row 2 = headings)
      const hCluster = rng(0), hExam = rng(1), hBand = rng(2), hCount = rng(3);
      pairList.forEach(function (p) {
        if (!offering.isOffered(c, subject, p[1])) return; // the exam does not offer this subject for this class (as in the script-built table)
        const row = keyRows.length + 2;
        keyRows.push([p[0], classLabel, subject, examName[p[1]]]);
        examIds.push([p[1]]);
        subjCodes.push(info.codeFor(c, subject)); // FormulaRefs.js
        const f = [];
        for (let b = 0; b < 4; b++) {
          f.push('=SUMIFS(' + hCount + ',' + hCluster + ',$A' + row + ',' + hExam + ',$J' + row + ',' + hBand + ',' + marksColLetter_(4 + b) + '$1)');
        }
        f.push('=SUM(E' + row + ':H' + row + ')');
        formulaRows.push(f);
      });
    }
  });

  if (!keyRows.length) {
    Logger.log('[FORMULA TABLE] ' + block + ': NOTHING WRITTEN - no "<Subject> - Grade" columns found in its Marks_ClassN sheets. Run applyMarksSheets for this Block (MarksSheetsMigration.js) first.');
    return;
  }

  // 1. helper sheet first
  let helper = ss.getSheetByName(FORMULA_TABLE_HELPER_SHEET_);
  if (helper) helper.clear(); else helper = ss.insertSheet(FORMULA_TABLE_HELPER_SHEET_);
  if (helper.getMaxColumns() < helperCols) helper.insertColumnsAfter(helper.getMaxColumns(), helperCols - helper.getMaxColumns());
  const labelRow = [], headRow = [], formulaRow = [];
  for (let k = 0; k < helperCols; k++) { labelRow.push(helperLabels[k] || ''); headRow.push(''); formulaRow.push(helperFormulas[k] || ''); }
  const HEADS = ['Cluster', 'Exam ID', 'Band', 'Count'];
  for (let k = 0; k < helperCols; k++) { if (helperLabels[k]) for (let i = 0; i < HEADS.length; i++) headRow[k + i] = HEADS[i]; }
  helper.getRange(1, 1, 2, helperCols).setValues([labelRow, headRow]); // row 1 = "Class | Subject" title, row 2 = column headings
  helper.getRange(3, 1, 1, helperCols).setFormulas([formulaRow]);       // row 3 = the QUERY, results spill from here
  helper.setFrozenRows(2);
  helper.getRange(1, 1, 2, helperCols).setFontWeight('bold');
  SpreadsheetApp.flush();

  // 2. main table: keys + Exam ID, then formulas in chunks so no single call has to finish a huge recalculation
  let out = ss.getSheetByName(FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_);
  if (out) out.clear(); else out = ss.insertSheet(FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_);
  const needRows = keyRows.length + 1;
  if (out.getMaxRows() < needRows) out.insertRowsAfter(out.getMaxRows(), needRows - out.getMaxRows());
  if (out.getMaxColumns() < headers.length) out.insertColumnsAfter(out.getMaxColumns(), headers.length - out.getMaxColumns());
  out.getRange(1, 1, 1, headers.length).setValues([headers]);
  out.setFrozenRows(1);
  out.getRange(2, 1, keyRows.length, 4).setValues(keyRows);
  out.getRange(2, 10, examIds.length, 1).setNumberFormat('@').setValues(examIds); // text, so an ID like 001 is not turned into a number
  // Subject and Exam Name are LOOKUPS (by Subject Code / Exam ID) in the local reference sheets, so a rename elsewhere shows up here by itself
  out.getRange(2, 3, keyRows.length, 1).setFormulas(keyRows.map(function (k, i) { return [formulaSubjectLabel_(subjCodes[i], k[2])]; })); // FormulaRefs.js
  out.getRange(2, 4, keyRows.length, 1).setFormulas(keyRows.map(function (k, i) { return [formulaExamLabel_('$J' + (i + 2), k[3])]; }));
  const CHUNK = 300;
  for (let s = 0; s < formulaRows.length; s += CHUNK) {
    const part = formulaRows.slice(s, s + CHUNK);
    out.getRange(2 + s, 5, part.length, 5).setFormulas(part);
    SpreadsheetApp.flush();
  }
  Logger.log('[FORMULA TABLE] ' + block + ': "' + FORMULA_TABLE_SHEET_GRADEBAND_CLUSTER_ + '" written - ' + keyRows.length + ' row(s), ' + (formulaRows.length * 5) + ' formula(s); helper sheet "' + FORMULA_TABLE_HELPER_SHEET_ + '" has ' + (helperCols / 5) + ' summary block(s).');
  return true; // used by FormulaRollout.js
}
