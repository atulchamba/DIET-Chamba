/**
 * ============================================================
 * "GradeFacts" - FORMULA-DRIVEN REPLACEMENT FOR THE MARKS ROLLUPS (FormulaFacts.js) - 2026-10-05 - TRIAL ON A COPY OF BANIKHET
 * ============================================================
 * GOAL: stop maintaining MarksRollup / DistrictAverageRollup / the Rich rollup (they cost time on every save and in background backfills). Sheets
 * formulas recalculate by themselves the moment a mark is entered, so the numbers the reports need can simply be READ from a formula sheet.
 *
 * The sheet "GradeFacts" (one per Block, written once, identical formula text in every Block) has one block of 11 columns per (Class, Subject) of the
 * Subjects/Exams configuration (the same layout as GradeHelper). Each block's header-cell formula reads that class's Marks_ClassN sheet BY HEADER NAME
 * and spills one row per distinct combination of
 *     School Code | Section | Gender | Category | Stream | Exam ID | Bucket (b0..b90 = 10-point percentage bucket) | N | Sum of marks | Passes
 * where a "fact" is one student's entered mark in that subject and exam. Same rules as the report code with blanks skipped (decided 2026-10-05):
 *   - a number counts as it is; Absent / Pending / Leave count as 0; a blank, Migrated, Not Opted - or a Migrated row - does not count;
 *   - percentage = mark / the row's "<Subject> - Max Marks" x 100; pass = at least PASS_THRESHOLD_PCT_ (35).
 * From those rows the reader (readFactsResultForClass_) rebuilds the SAME cell shape computeSubjectAverageCellsForSchools_ (ReportsCode.js) returns:
 * overall / byCategory / byGender / byCategoryGender sums and counts, band counts (overall and by category / gender), the 10-bucket histogram and the
 * pass / fail counts. NOT in it: lowPerformers / topPerformers (named students - they come from one school's own Marks rows) and the "appeared"
 * student sets used for Class Strength (a union across subjects, which per-subject blocks cannot give).
 *
 * TRIAL (live Blocks are not touched; everything runs on a COPY of Banikhet):
 *   1. createBanikhetTestCopy()             - FormulaPortable.js (also removes the Grade tables from the copy; GradeFacts does not need them)
 *   2. buildFactsInBanikhetTestCopy()       - this file. Writes GradeFacts and waits until it has calculated. Run again if it says so.
 *   3. compareFactsInBanikhetTestCopy()     - this file. For every class: live script cells (skipBlanks) versus cells rebuilt from GradeFacts, every school
 *                                             of the Block. Resumable: run again until it says ALL DONE.
 *   4. deleteBanikhetTestCopy()             - FormulaPortable.js
 * ============================================================
 */

const FACTS_SHEET_ = 'GradeFacts';
const FACTS_BLOCK_WIDTH_ = 11; // 10 columns + 1 gap
const FACTS_CMP_PROP_ = 'FT_FACTS_CMP_NEXT';

/** One block per (class, subject), the same for every Block (from the configuration, not from the Block's sheets). */
function factsLayout_(offering) {
  const layout = [], idx = {};
  let cols = 0;
  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    offering.subjectNames(c).forEach(function (subject) { // FormulaRefs.js
      idx[c + '|' + subject] = cols;
      layout.push({ c: c, subject: subject, h0: cols });
      cols += FACTS_BLOCK_WIDTH_;
    });
  });
  return { layout: layout, idx: idx, cols: cols };
}

/** The spill formula of ONE (class, subject) block. Shows nothing (not an error) if the Block lacks the sheet or the subject. */
function factsFormula_(c, subject) {
  const q = "'" + marksSheetName_(c).replace(/'/g, "''") + "'!"; // Markscode.js
  const colIn = function (qq, name) { return 'INDEX(' + qq + '$A$2:$ZZ,0,MATCH("' + String(name).replace(/[~*?]/g, '~$&').replace(/"/g, '""') + '",' + qq + '$1:$1,0))'; };
  const col = function (name) { return colIn(q, name); };
  // Class 11/12: the Marks rows carry no Stream, so (like the script, which takes it from the active roster) the student's Stream is looked up in the Students sheet - only for an Active student.
  const qs = "'" + MARKS_CONFIG.STUDENTS_SHEET.replace(/'/g, "''") + "'!"; // Markscode.js
  const streamExpr = (c === '11' || c === '12')
    ? 'ARRAYFORMULA(IFERROR(XLOOKUP(' + col('Student ID') + '&"",' + colIn(qs, 'Student ID') + '&"",IF(LOWER(TRIM(' + colIn(qs, 'Status') + '&""))="active",' + colIn(qs, 'Stream') + '&"",""),""),""))'
    : 'IFERROR(' + col('Stream') + ',ARRAYFORMULA(LEFT(schoolV&"",0)))';
  const lab = function (x) { return 'ARRAYFORMULA(IF(' + x + '&""="","(blank)",' + x + '&""))'; };
  return '=IFERROR(LET(schoolV,' + col('School Code') + ',sectionV,' + col('Section') + ',genderV,' + col('Gender') + ',categoryV,' + col('Social Category')
    + ',streamV,' + streamExpr + ',examV,' + col('Exam ID') + ',migV,' + col('Migrated')
    + ',marksV,' + col(subject) + ',maxV,' + col(subject + ' - Max Marks') + ','
    + 'valV,ARRAYFORMULA(IF(examV="","",IF(migV="Migrated","",IF(ISNUMBER(marksV),marksV,IF((marksV="Absent")+(marksV="Pending")+(marksV="Leave")>0,0,""))))),'
    + 'pctV,ARRAYFORMULA(IF(valV="","",IFERROR(valV/maxV*100,""))),'
    + 'bucketV,ARRAYFORMULA(IF(pctV="","","b"&IF(pctV>=90,90,IF(pctV<0,0,FLOOR(pctV/10)*10)))),'
    + 'passV,ARRAYFORMULA(IF(pctV="",0,(pctV>=' + PASS_THRESHOLD_PCT_ + ')*1)),' // ReportsCode.js
    + 'QUERY(FILTER({' + [lab('schoolV'), lab('sectionV'), lab('genderV'), lab('categoryV'), lab('streamV'), 'ARRAYFORMULA(examV&"")', 'bucketV', 'valV', 'passV'].join(',') + '},bucketV<>""),'
    + '"select Col1,Col2,Col3,Col4,Col5,Col6,Col7,count(Col8),sum(Col8),sum(Col9) group by Col1,Col2,Col3,Col4,Col5,Col6,Col7",0)),"")';
}

function buildFactsInSpreadsheet_(ss, block) {
  const offering = getFormulaOffering_(); // FormulaRefs.js
  const L = factsLayout_(offering);
  let sh = ss.getSheetByName(FACTS_SHEET_);
  if (sh) sh.clear(); else sh = ss.insertSheet(FACTS_SHEET_);
  if (sh.getMaxColumns() < L.cols) sh.insertColumnsAfter(sh.getMaxColumns(), L.cols - sh.getMaxColumns());
  const HEADS = ['School Code', 'Section', 'Gender', 'Category', 'Stream', 'Exam ID', 'Bucket', 'N', 'Sum Marks', 'Passes'];
  const title = [], head = [], formulas = [];
  for (let k = 0; k < L.cols; k++) { title.push(''); head.push(''); formulas.push(''); }
  L.layout.forEach(function (b) {
    title[b.h0] = gradeBandTableClassLabel_(b.c) + ' | ' + b.subject; // ReportsCode.js
    HEADS.forEach(function (h, i) { head[b.h0 + i] = h; });
    formulas[b.h0] = factsFormula_(b.c, b.subject);
  });
  sh.getRange(1, 1, 3, L.cols).setValues([title, head, formulas]); // setValues: text stays text, "=..." strings become formulas
  sh.setFrozenRows(2);
  sh.getRange(1, 1, 2, L.cols).setFontWeight('bold');
  SpreadsheetApp.flush();
  let loading = true;
  for (let attempt = 0; attempt < 12 && loading; attempt++) {
    Utilities.sleep(5000);
    SpreadsheetApp.flush();
    const lr = Math.max(sh.getLastRow(), 3);
    const vals = sh.getRange(3, 1, Math.min(lr - 2, 50), L.cols).getValues();
    loading = vals.some(function (r) { return r.some(function (v) { return v === 'Loading...'; }); });
  }
  const row3 = sh.getRange(3, 1, 1, L.cols).getValues()[0];
  let errs = 0, sample = '';
  L.layout.forEach(function (b) { const v = row3[b.h0]; if (typeof v === 'string' && v.charAt(0) === '#') { errs++; if (!sample) sample = b.c + '/' + b.subject + ' = ' + v; } });
  Logger.log('[FACTS ' + block + '] "' + FACTS_SHEET_ + '" written: ' + L.layout.length + ' block(s), ' + sh.getLastRow() + ' row(s) after calculation; ' + errs + ' block(s) show an error' + (sample ? ' (e.g. ' + sample + ')' : '') + (loading ? '; STILL CALCULATING - run the compare in a few minutes' : '') + '.');
}

// ---------------------------------------------------------------- the reader: rebuilds the report cells from GradeFacts

/**
 * Same result shape as computeSubjectAverageCellsForSchools_ (ReportsCode.js) for the given schools of ONE Block spreadsheet `ss`, class `classNum`:
 * { dataByExamId: {examId: {subject: {section: cell}}}, appearedByExamSection: {} (not available here), subjectNames }.
 * lowPerformers / topPerformers are empty arrays (see the header comment).
 */
function readFactsResultForClass_(ss, classNum, schoolCodes) {
  const offering = getFormulaOffering_(); // FormulaRefs.js
  const L = factsLayout_(offering);
  const sh = ss.getSheetByName(FACTS_SHEET_);
  if (!sh) throw new Error('This Block has no "' + FACTS_SHEET_ + '" sheet yet.');
  const target = {};
  schoolCodes.forEach(function (c) { target[normalizeCode_(c)] = true; }); // Markscode.js
  const exams = getActiveExams(); // Markscode.js
  const dataByExamId = {};
  const subjectsByExamId = {};
  exams.forEach(function (ex) {
    dataByExamId[ex.examId] = {};
    subjectsByExamId[ex.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, ex.examName), ex); // Markscode.js
  });
  const subjectNamesSet = {};
  const blocks = L.layout.filter(function (b) { return b.c === classNum; });
  const lastRow = sh.getLastRow();
  if (blocks.length && lastRow >= 3) {
    const first = blocks[0].h0, last = blocks[blocks.length - 1].h0 + FACTS_BLOCK_WIDTH_ - 1;
    const data = sh.getRange(3, first + 1, lastRow - 2, last - first).getValues();
    blocks.forEach(function (b) {
      const off = b.h0 - first;
      for (let r = 1; r < data.length; r++) { // row 0 is the QUERY label row (count / sum / sum), not data
        const row = data[r];
        const school = String(row[off] === null ? '' : row[off]);
        if (school === '') break; // end of this block's spill
        if (!target[normalizeCode_(school)]) continue;
        const n = Number(row[off + 7]) || 0;
        if (!n) continue;
        const clean = function (v) { const t = String(v === null ? '' : v); return t === '(blank)' ? '' : t; };
        const examId = clean(row[off + 5]).trim();
        const subjects = subjectsByExamId[examId];
        if (!subjects) continue;
        const stream = clean(row[off + 4]);
        const candidates = subjects.filter(function (s) { return s.name === b.subject; });
        const s = candidates.find(function (cd) { return subjectStreamMatches_({ stream: stream }, cd); }); // Markscode.js - the student's Stream must match one of this subject's rows
        if (!s) continue;
        const section = marksCodeToLabel_(MARKS_SECTION_LABELS_, clean(row[off + 1])); // Markscode.js
        const gender = genderLabel_(clean(row[off + 2])); // ReportsCode.js
        const category = socialCategoryLabel_(clean(row[off + 3])); // ReportsCode.js
        const bucketKey = clean(row[off + 6]);
        const sum = Number(row[off + 8]) || 0, passes = Number(row[off + 9]) || 0;
        const bandKey = gradeBandForPercentage_(Number(bucketKey.slice(1)) + 0.0001).key; // ReportsCode.js - a bucket never straddles a band edge
        const bySubject = dataByExamId[examId];
        if (!bySubject[s.name]) bySubject[s.name] = {};
        if (!bySubject[s.name][section]) {
          const hist = {}; PCT_HISTOGRAM_BUCKETS_.forEach(function (x) { hist[x.key] = 0; });
          const bands = {}; GRADE_BANDS_.forEach(function (x) { bands[x.key] = 0; });
          bySubject[s.name][section] = { maxMarks: s.maxMarks, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: hist, bandCounts: bands, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformers: [], topPerformers: [], passCount: 0, failCount: 0 };
        }
        subjectNamesSet[s.name] = true;
        const cell = bySubject[s.name][section];
        cell.overall.sumMarks += sum; cell.overall.count += n;
        const addG = function (obj, key) { if (!obj[key]) obj[key] = { sumMarks: 0, count: 0 }; obj[key].sumMarks += sum; obj[key].count += n; };
        addG(cell.byCategory, category); addG(cell.byGender, gender);
        if (!cell.byCategoryGender[category]) cell.byCategoryGender[category] = {};
        addG(cell.byCategoryGender[category], gender);
        cell.histBuckets[bucketKey] = (cell.histBuckets[bucketKey] || 0) + n;
        cell.bandCounts[bandKey] += n;
        const addB = function (obj, key) { if (!obj[key]) { obj[key] = {}; GRADE_BANDS_.forEach(function (x) { obj[key][x.key] = 0; }); } obj[key][bandKey] += n; };
        addB(cell.bandCountsByCategory, category); addB(cell.bandCountsByGender, gender);
        cell.passCount += passes; cell.failCount += n - passes;
      }
    });
  }
  const appeared = {};
  exams.forEach(function (ex) { appeared[ex.examId] = {}; });
  return { dataByExamId: dataByExamId, appearedByExamSection: appeared, subjectNames: Object.keys(subjectNamesSet).sort() };
}

// ---------------------------------------------------------------- compare: live script cells (skipBlanks) versus cells rebuilt from GradeFacts

/** Canonical text of a cell's comparable fields (sorted keys, numbers rounded) - performer lists and "appeared" are not compared. */
function factsCellCanon_(cell) {
  const norm = function (v) {
    if (typeof v === 'number') return Math.round(v * 1e6) / 1e6;
    if (Array.isArray(v)) return v.map(norm);
    if (v && typeof v === 'object') { const o = {}; Object.keys(v).sort().forEach(function (k) { o[k] = norm(v[k]); }); return o; }
    return v;
  };
  const fields = ['maxMarks', 'overall', 'byCategory', 'byGender', 'byCategoryGender', 'histBuckets', 'bandCounts', 'bandCountsByCategory', 'bandCountsByGender', 'passCount', 'failCount'];
  const o = {};
  fields.forEach(function (f) { o[f] = norm(cell[f]); });
  return o;
}

function compareFactsInSpreadsheet_(ss, block) {
  const start = Date.now();
  const codes = schoolCodesInBlocks_([block]); // ReportsCode.js
  const classes = GRADE_BAND_TABLE_CLASS_LIST_.filter(function (c) { const s = ss.getSheetByName(marksSheetName_(c)); return s && s.getLastRow() >= 2; });
  const props = PropertiesService.getScriptProperties();
  let next = Number(props.getProperty(FACTS_CMP_PROP_ + ss.getId()) || '0');
  for (let ci = next; ci < classes.length; ci++) {
    if (Date.now() - start > 4 * 60 * 1000) { props.setProperty(FACTS_CMP_PROP_ + ss.getId(), String(ci)); Logger.log('[FACTS COMPARE ' + block + '] time budget reached at class ' + classes[ci] + ' - run the same function again to continue.'); return false; }
    const c = classes[ci];
    const live = computeSubjectAverageCellsForSchools_(codes, c, true); // ReportsCode.js - the script's cells, blanks skipped
    const facts = readFactsResultForClass_(ss, c, codes);
    let same = 0, differ = 0, onlyLive = 0, onlyFacts = 0, nLive = 0, nFacts = 0;
    const ex = [];
    const walk = function (res, fn) {
      Object.keys(res.dataByExamId).forEach(function (e) {
        Object.keys(res.dataByExamId[e]).forEach(function (s) {
          Object.keys(res.dataByExamId[e][s]).forEach(function (sec) { fn(e + '|' + s + '|' + sec, res.dataByExamId[e][s][sec]); });
        });
      });
    };
    const L = {}, F = {};
    walk(live, function (k, cell) { L[k] = cell; nLive += cell.overall.count; });
    walk(facts, function (k, cell) { F[k] = cell; nFacts += cell.overall.count; });
    Object.keys(L).forEach(function (k) {
      if (!F[k]) { onlyLive++; if (ex.length < 4) ex.push('only in SCRIPT: ' + k + ' count=' + L[k].overall.count); return; }
      const a = JSON.stringify(factsCellCanon_(L[k])), b = JSON.stringify(factsCellCanon_(F[k]));
      if (a === b) same++;
      else {
        differ++;
        if (ex.length < 4) {
          const ca = factsCellCanon_(L[k]), cb = factsCellCanon_(F[k]);
          const fld = Object.keys(ca).filter(function (f) { return JSON.stringify(ca[f]) !== JSON.stringify(cb[f]); });
          ex.push('DIFFERENT: ' + k + ' fields=' + fld.join(',') + ' script=' + JSON.stringify(ca[fld[0]]).slice(0, 120) + ' facts=' + JSON.stringify(cb[fld[0]]).slice(0, 120));
        }
      }
    });
    Object.keys(F).forEach(function (k) { if (!L[k]) { onlyFacts++; if (ex.length < 4) ex.push('only in FACTS: ' + k + ' count=' + F[k].overall.count); } });
    Logger.log('[FACTS COMPARE ' + block + '] Class ' + c + ': ' + same + ' identical cell(s), ' + differ + ' different, ' + onlyLive + ' only in script, ' + onlyFacts + ' only in facts; students counted: script ' + nLive + ' vs facts ' + nFacts + '.');
    ex.forEach(function (s) { Logger.log('[FACTS COMPARE ' + block + '] Class ' + c + ':   ' + s); });
    props.setProperty(FACTS_CMP_PROP_ + ss.getId(), String(ci + 1));
  }
  props.deleteProperty(FACTS_CMP_PROP_ + ss.getId());
  Logger.log('[FACTS COMPARE ' + block + '] ALL DONE.');
  return true;
}

// ---------------------------------------------------------------- entry points (BANIKHET test copy)

function buildFactsInBanikhetTestCopy()   { requireEditorContext_(); buildFactsInSpreadsheet_(portableTestCopySpreadsheet_('BANIKHET'), 'BANIKHET'); } // portableTestCopySpreadsheet_: FormulaPortable.js
function compareFactsInBanikhetTestCopy() { requireEditorContext_(); compareFactsInSpreadsheet_(portableTestCopySpreadsheet_('BANIKHET'), 'BANIKHET'); }

// ---------------------------------------------------------------- diagnostic: why is GradeFacts empty? (shows the real error the IFERROR hides)
/**
 * diagnoseFactsInBanikhetTestCopy() - read-only for the data; uses a scratch sheet "zz_facts_probe" in the TEST COPY only. It logs the state of GradeFacts
 * (rows, how many blocks produced output) and evaluates ONE block's formula (Class 5 English) WITHOUT the outer IFERROR, so the actual Sheets error shows.
 */
function diagnoseFactsInBanikhetTestCopy() {
  requireEditorContext_();
  const ss = portableTestCopySpreadsheet_('BANIKHET'); // FormulaPortable.js
  const facts = ss.getSheetByName(FACTS_SHEET_);
  if (!facts) Logger.log('[FACTS DIAG] there is no "' + FACTS_SHEET_ + '" sheet in the test copy - run buildFactsInBanikhetTestCopy() first.');
  else {
    const lr = facts.getLastRow(), lc = facts.getLastColumn();
    const row3 = lr >= 3 ? facts.getRange(3, 1, 1, lc).getValues()[0] : [];
    let withOutput = 0, errs = 0, loading = 0; const sample = [];
    for (let k = 0; k < row3.length; k += FACTS_BLOCK_WIDTH_) {
      const v = row3[k];
      if (v !== '' && v !== null) withOutput++;
      if (typeof v === 'string' && v.charAt(0) === '#') { errs++; if (sample.length < 3) sample.push(v); }
      if (v === 'Loading...') loading++;
    }
    Logger.log('[FACTS DIAG] GradeFacts: ' + lr + ' row(s), ' + lc + ' column(s); ' + withOutput + ' block(s) show output in row 3, ' + errs + ' error(s) ' + JSON.stringify(sample) + ', ' + loading + ' still loading.');
  }
  let probe = ss.getSheetByName('zz_facts_probe');
  if (probe) probe.clear(); else probe = ss.insertSheet('zz_facts_probe');
  const f = factsFormula_('5', 'English').replace(/^=IFERROR\(/, '=').replace(/,""\)$/, '');
  probe.getRange(1, 1).setFormula(f);
  SpreadsheetApp.flush();
  for (let i = 0; i < 6; i++) { if (probe.getRange(1, 1).getValue() !== 'Loading...') break; Utilities.sleep(4000); SpreadsheetApp.flush(); }
  const out = probe.getRange(1, 1, Math.min(Math.max(probe.getLastRow(), 1), 5), 10).getValues();
  Logger.log('[FACTS DIAG] probe formula length ' + f.length + ' chars. Result rows: ' + probe.getLastRow() + '. First rows: ' + JSON.stringify(out));
  Logger.log('[FACTS DIAG] probe formula starts: ' + f.slice(0, 300));
  ss.deleteSheet(probe);
}

/**
 * diagnoseFactsClass11InBanikhetTestCopy() - read-only. Why does the facts side find nothing for Class 11 / 12? Logs, for Class 11 and 12: the first
 * facts block's rows (so you can see whether the formula produced anything), the distinct Stream values found in the facts, and the Stream / maxMarks of the
 * configured subject rows (what subjectStreamMatches_ compares against).
 */
function diagnoseFactsClass11InBanikhetTestCopy() {
  requireEditorContext_();
  const ss = portableTestCopySpreadsheet_('BANIKHET'); // FormulaPortable.js
  const sh = ss.getSheetByName(FACTS_SHEET_);
  if (!sh) { Logger.log('[FACTS DIAG11] no GradeFacts sheet in the test copy.'); return; }
  const offering = getFormulaOffering_(); // FormulaRefs.js
  const L = factsLayout_(offering);
  const exams = getActiveExams(); // Markscode.js
  ['11', '12'].forEach(function (c) {
    const blocks = L.layout.filter(function (b) { return b.c === c; });
    Logger.log('[FACTS DIAG11] Class ' + c + ': ' + blocks.length + ' subject block(s): ' + blocks.map(function (b) { return b.subject; }).join(', '));
    const lr = sh.getLastRow();
    let shown = 0;
    blocks.forEach(function (b) {
      if (shown >= 2) return;
      const data = sh.getRange(3, b.h0 + 1, Math.max(lr - 2, 1), 10).getValues();
      const streams = {};
      let rows = 0;
      for (let r = 1; r < data.length; r++) { if (data[r][0] === '') break; rows++; streams[data[r][4]] = (streams[data[r][4]] || 0) + 1; }
      Logger.log('[FACTS DIAG11] Class ' + c + ' "' + b.subject + '": ' + rows + ' fact row(s); Stream values in facts: ' + JSON.stringify(streams) + '; first rows: ' + JSON.stringify(data.slice(0, 3)));
      shown++;
    });
    const ex = exams[0];
    const subs = filterSubjectsForExam_(getSubjectsForClassExam_(c, ex.examName), ex); // Markscode.js
    Logger.log('[FACTS DIAG11] Class ' + c + ' configured subject rows for exam ' + ex.examName + ': ' + JSON.stringify(subs.slice(0, 8).map(function (s) { return { name: s.name, stream: s.stream, max: s.maxMarks }; })));
  });
}

// ---------------------------------------------------------------- live Blocks: write GradeFacts into the real Block spreadsheets (one-click, resumable)
const FACTS_LIVE_NEXT_PROP_ = 'FT_FACTS_LIVE_NEXT';

/**
 * buildGradeFactsAllBlocks() - writes (or refreshes) the "GradeFacts" formula sheet in every Block's spreadsheet. Each Block takes about a minute (mostly waiting
 * for Sheets to calculate). Time-budgeted: if it says it stopped early, run it again - it continues with the next Block. Safe to repeat. The nightly refresh
 * (FormulaRefresh.js) keeps GradeFacts current afterwards when the subjects / exams configuration changes.
 */
function buildGradeFactsAllBlocks() {
  requireEditorContext_();
  const props = PropertiesService.getScriptProperties();
  const start = Date.now();
  let i = Number(props.getProperty(FACTS_LIVE_NEXT_PROP_) || '0');
  for (; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 3.5 * 60 * 1000) { props.setProperty(FACTS_LIVE_NEXT_PROP_, String(i)); Logger.log('[FACTS LIVE] time budget reached before ' + DUMMY_MARKS_BLOCKS_[i] + ' - run buildGradeFactsAllBlocks() again.'); return; }
    const block = DUMMY_MARKS_BLOCKS_[i];
    try { buildFactsInSpreadsheet_(formulaTableBlockSpreadsheet_(block), block); } // FormulaTables.js
    catch (e) { Logger.log('[FACTS LIVE] ' + block + ': ERROR ' + e); }
  }
  props.deleteProperty(FACTS_LIVE_NEXT_PROP_);
  Logger.log('[FACTS LIVE] ALL DONE - GradeFacts written in ' + DUMMY_MARKS_BLOCKS_.length + ' Block(s).');
}
function buildGradeFactsBanikhet() { requireEditorContext_(); buildFactsInSpreadsheet_(formulaTableBlockSpreadsheet_('BANIKHET'), 'BANIKHET'); } // FormulaTables.js
