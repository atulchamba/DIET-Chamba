/**
 * ============================================================
 * PORTABLE (HEADER-BASED) FORMULA TABLES - TESTED ON A COPY OF BANIKHET (FormulaPortable.js) - 2026-10-04
 * ============================================================
 * The formula tables built so far (FormulaTables.js / FormulaTablesBlock.js) read the Marks sheets by COLUMN LETTER ($Q$2:$Q), written per Block from that
 * Block's own header row. That ties every formula to the exact column order of one Block (and made the Marks migration dangerous). These "portable"
 * versions find every Marks column by its HEADER NAME instead:
 *     INDEX('Marks_Class7'!$A$2:$ZZ, 0, MATCH("English - Grade", 'Marks_Class7'!$1:$1, 0))
 * so the formula text does not depend on which columns a Block has or in which order, and survives column inserts/renames.
 *
 * What is the SAME in every Block (and so portable): the helper sheet "GradeBandHelperP" - one block per (Class, Subject) taken from the Subjects /
 * Exams configuration, not from the Block's sheets - and every number formula (SUMIFS over the helper). What is still written per Block: the row lists of
 * the six tables (which clusters / genders / categories / exams / subjects have rows in that Block) and the Subject / Exam labels' lookup codes.
 *
 * Six tables (same layouts as the script-built ones, names with suffix P): GradeBandByClusterP, GradeBandByBlockP, GradeBandGenderByBlockP,
 * GradeBandCategoryByBlockP, GradeBandGenderByClusterP, GradeBandCategoryByClusterP.
 *
 * THIS IS BEING TRIED ONLY ON A COPY OF BANIKHET'S SPREADSHEET - the live Block is never touched by anything in this file:
 *   1. createBanikhetTestCopy()                      - copies the file, removes every old formula sheet from the COPY. Refuses while the live
 *                                                      Banikhet Marks headers are damaged (applyRepairMarksHeadersBanikhet(), FormulaRepair.js).
 *   2. buildPortableTablesInBanikhetTestCopy()       - builds the helper + six tables in the copy; resumable: run again until it says ALL DONE
 *   3. comparePortableTablesInBanikhetTestCopy()     - compares each table with the script-built one in the copy
 *   4. deleteBanikhetTestCopy()                      - moves the copy to the Drive bin when you are finished
 * ============================================================
 */

const PORTABLE_HELPER_SHEET_ = 'GradeHelper';
/** The portable table's name for a script-built table's name: GradeBandByCluster -> GradeByCluster (the old column-letter formula tables ended in F, the first portable trial in P). */
function portableTableName_(scriptSheetName) { return String(scriptSheetName).replace(/^GradeBand/, 'Grade'); }
const PORTABLE_TIME_BUDGET_MS_ = 4.5 * 60 * 1000;
const PORTABLE_TEST_COPY_PROP_PREFIX_ = 'FT_TEST_COPY_';
const PORTABLE_REMOVE_SHEETS_ = ['GradeBandByClusterF', 'GradeBandByBlockF', 'GradeBandGenderByBlockF', 'GradeBandCategoryByBlockF', 'GradeBandGenderByClusterF', 'GradeBandCategoryByClusterF',
  'GradeBandHelperF', 'GradeBandHelper2F', 'SubjectsRef', 'ExamsRef', 'zz_diag_tmp', 'zz_diag_tmp2',
  'GradeBandByClusterP', 'GradeBandByBlockP', 'GradeBandGenderByBlockP', 'GradeBandCategoryByBlockP', 'GradeBandGenderByClusterP', 'GradeBandCategoryByClusterP', 'GradeBandHelperP',
  'GradeByCluster', 'GradeByBlock', 'GradeGenderByBlock', 'GradeCategoryByBlock', 'GradeGenderByCluster', 'GradeCategoryByCluster', 'GradeHelper'];

function portableTestCopySpreadsheet_(block) {
  const id = PropertiesService.getScriptProperties().getProperty(PORTABLE_TEST_COPY_PROP_PREFIX_ + block);
  if (!id) throw new Error('There is no test copy of ' + block + ' yet - run create' + block.charAt(0) + block.slice(1).toLowerCase() + 'TestCopy() (FormulaPortable.js) first.');
  return SpreadsheetApp.openById(id);
}

function portableSpecs_() {
  const defs = GRADE_BAND_CROSS_TABLE_DEFS_; // ReportsCode.js
  const cross = function (crossKey, scopeKey) {
    const d = defs[crossKey], withCluster = scopeKey === 'cluster';
    return { sheet: portableTableName_(d.sheetNames[scopeKey]), scriptSheet: d.sheetNames[scopeKey],
      keyCols: (withCluster ? ['Cluster'] : []).concat(['Class', d.crossColLabel, 'Subject', 'Exam Name']),
      dims: (withCluster ? ['cluster'] : []).concat([crossKey]), crossLabel: d.crossColLabel };
  };
  return [
    { sheet: portableTableName_(GRADE_BAND_TABLE_SHEET_NAMES_.cluster), scriptSheet: GRADE_BAND_TABLE_SHEET_NAMES_.cluster, keyCols: ['Cluster', 'Class', 'Subject', 'Exam Name'], dims: ['cluster'], crossLabel: '' },
    { sheet: portableTableName_(GRADE_BAND_TABLE_SHEET_NAMES_.block), scriptSheet: GRADE_BAND_TABLE_SHEET_NAMES_.block, keyCols: ['Class', 'Subject', 'Exam Name'], dims: [], crossLabel: '' },
    cross('gender', 'block'), cross('category', 'block'), cross('gender', 'cluster'), cross('category', 'cluster')
  ];
}

// ---------------------------------------------------------------- 1. the test copy

function createTestCopyOfBlock_(block) {
  const damaged = repairMarksHeadersForBlock_(block, false); // FormulaRepair.js - read-only count
  if (damaged) {
    Logger.log('[TESTCOPY ' + block + '] NOT created: the live ' + block + ' Marks sheets still have ' + damaged + ' damaged header cell(s). Run applyRepairMarksHeaders' + block.charAt(0) + block.slice(1).toLowerCase() + '() (FormulaRepair.js) first - a copy would inherit them.');
    return;
  }
  const src = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const copyFile = DriveApp.getFileById(src.getId()).makeCopy('TEST COPY - ' + src.getName() + ' - portable formula tables (' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') + ')');
  const ss = SpreadsheetApp.openById(copyFile.getId());
  PropertiesService.getScriptProperties().setProperty(PORTABLE_TEST_COPY_PROP_PREFIX_ + block, copyFile.getId());
  const removed = [];
  PORTABLE_REMOVE_SHEETS_.forEach(function (n) { const sh = ss.getSheetByName(n); if (sh) { ss.deleteSheet(sh); removed.push(n); } });
  Logger.log('[TESTCOPY ' + block + '] copy created: ' + copyFile.getName() + ' - ' + ss.getUrl());
  Logger.log('[TESTCOPY ' + block + '] removed from the COPY: ' + (removed.join(', ') || 'no formula sheets (there were none)') + '. The live file was not changed.');
}

function trashTestCopyOfBlock_(block) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PORTABLE_TEST_COPY_PROP_PREFIX_ + block);
  if (!id) { Logger.log('[TESTCOPY ' + block + '] no test copy recorded.'); return; }
  DriveApp.getFileById(id).setTrashed(true);
  props.deleteProperty(PORTABLE_TEST_COPY_PROP_PREFIX_ + block);
  props.deleteProperty('FT_PORTABLE_' + id);
  Logger.log('[TESTCOPY ' + block + '] the test copy was moved to the Drive bin.');
}

// ---------------------------------------------------------------- 2. the portable formulas

/** The helper formula for ONE (class, subject): every Marks column is found by header name. Shows nothing (not an error) if the Block lacks the sheet or the subject. */
function portableHelperFormula_(c, subject, countBlanks, streams) {
  const q = "'" + marksSheetName_(c).replace(/'/g, "''") + "'!"; // Markscode.js
  const col = function (name) { return 'INDEX(' + q + '$A$2:$ZZ,0,MATCH("' + String(name).replace(/[~*?]/g, '~$&').replace(/"/g, '""') + '",' + q + '$1:$1,0))'; };
  let blankPart = countBlanks ? '(marksV="")+' : '';
  let streamVar = '';
  if (!countBlanks && streams && streams.length) { // a blank mark counts only for a row whose Stream takes this subject
    streamVar = ',streamV,' + col('Stream');
    blankPart = '((marksV="")*(' + streams.map(function (s) { return '(LOWER(TRIM(streamV))="' + String(s).replace(/"/g, '""') + '")'; }).join('+') + '))+';
  }
  return '=IFERROR(LET(clusterV,' + col('Cluster') + ',genderV,' + col('Gender') + ',categoryV,' + col('Social Category') + ',examV,' + col('Exam ID') + ',migV,' + col('Migrated')
    + ',marksV,' + col(subject) + ',gradeV,' + col(subject + ' - Grade') + streamVar + ','
    + 'QUERY({clusterV,ARRAYFORMULA(IF(genderV="","Unspecified",genderV)),ARRAYFORMULA(IF(categoryV="","Unspecified",categoryV)),examV,'
    + 'ARRAYFORMULA(IF(gradeV<>"",gradeV,IF(examV="","",IF(migV="Migrated","",IF((' + blankPart + '(marksV="Absent")+(marksV="Pending")+(marksV="Leave"))>0,"' + FORMULA_TABLE_BAND_LABELS_[0] + '","")))))},'
    + '"select Col1, Col2, Col3, Col4, Col5, count(Col5) where Col5 <> \'\' group by Col1, Col2, Col3, Col4, Col5",0)),"")';
}

/**
 * Writes the helper sheet if it is not written yet (progress flag in the same Script Property the table build uses), waits for it to calculate, and
 * returns pos[class|subject][table sheet][tuple key] = true for every combination that has at least one counted student (2026-10-04).
 */
function ensurePortableHelperAndReadRows_(ss, block, layout, helperCols, offering, specs, reuseHelper) {
  const props = PropertiesService.getScriptProperties();
  const propKey = 'FT_PORTABLE_' + ss.getId();
  let prog = null;
  try { prog = JSON.parse(props.getProperty(propKey) || 'null'); } catch (e) { prog = null; }
  if (!prog) prog = { helperDone: false, specs: {} };
  let helper = ss.getSheetByName(PORTABLE_HELPER_SHEET_);
  if (reuseHelper && helper && helper.getLastRow() >= 3) prog.helperDone = true; // a check/rebuild of the rows only: the helper's formulas are live and already current
  if (!prog.helperDone || !helper) {
    if (helper) helper.clear(); else helper = ss.insertSheet(PORTABLE_HELPER_SHEET_);
    if (helper.getMaxColumns() < helperCols) helper.insertColumnsAfter(helper.getMaxColumns(), helperCols - helper.getMaxColumns());
    const HEADS = ['Cluster', 'Gender', 'Category', 'Exam ID', 'Band', 'Count'];
    const titleRow = [], headRow = [], formulaRow = [];
    for (let k = 0; k < helperCols; k++) { titleRow.push(''); headRow.push(''); formulaRow.push(''); }
    layout.forEach(function (b) {
      titleRow[b.h0] = gradeBandTableClassLabel_(b.c) + ' | ' + b.subject;
      HEADS.forEach(function (h, i) { headRow[b.h0 + i] = h; });
      formulaRow[b.h0] = portableHelperFormula_(b.c, b.subject, false, null) /* 2026-10-04: a blank mark is not counted anywhere - same rule as the script tables (skipBlanks, ReportsCode.js) */;
    });
    helper.getRange(1, 1, 3, helperCols).setValues([titleRow, headRow, formulaRow]); // setValues: text stays text, "=..." strings become formulas
    helper.setFrozenRows(2);
    helper.getRange(1, 1, 2, helperCols).setFontWeight('bold');
    SpreadsheetApp.flush();
    prog.helperDone = true; prog.specs = {}; props.setProperty(propKey, JSON.stringify(prog));
    const row3 = helper.getRange(3, 1, 1, helperCols).getValues()[0];
    let errs = 0, sample = '';
    layout.forEach(function (b) { const v = row3[b.h0]; if (typeof v === 'string' && v.charAt(0) === '#') { errs++; if (!sample) sample = b.c + '/' + b.subject + ' = ' + v; } });
    Logger.log('[PORTABLE ' + block + '] helper written (' + layout.length + ' blocks); first-row check: ' + errs + ' block(s) show an error' + (sample ? ' (e.g. ' + sample + ')' : '') + '.');
  }

  // read the grouped rows; wait while Sheets still shows 'Loading...'
  let vals = null;
  for (let attempt = 0; attempt < 8; attempt++) {
    SpreadsheetApp.flush();
    const lr = Math.max(helper.getLastRow(), 3);
    vals = helper.getRange(3, 1, lr - 2, helperCols).getValues();
    let loading = false;
    for (let r = 0; r < vals.length && !loading; r++) for (let k = 0; k < helperCols; k++) if (vals[r][k] === 'Loading...') { loading = true; break; }
    if (!loading) break;
    Utilities.sleep(4000);
  }
  const pos = {};
  let kept = 0;
  layout.forEach(function (b) {
    const m = {};
    specs.forEach(function (sp) { m[sp.sheet] = {}; });
    for (let r = 0; r < vals.length; r++) {
      const ex = String(vals[r][b.h0 + 3] === null ? '' : vals[r][b.h0 + 3]).trim();
      if (!ex) continue;
      const cl = String(vals[r][b.h0] === null ? '' : vals[r][b.h0]).trim(), ge = String(vals[r][b.h0 + 1]).trim(), ca = String(vals[r][b.h0 + 2]).trim();
      specs.forEach(function (sp) {
        const t = []; let skip = false;
        sp.dims.forEach(function (d) { if (d === 'cluster') { if (!cl) skip = true; t.push(cl); } else if (d === 'gender') t.push(ge); else t.push(ca); });
        if (skip) return;
        t.push(ex);
        m[sp.sheet][t.join('')] = true; kept++;
      });
    }
    pos[b.c + '|' + b.subject.toLowerCase()] = m;
  });
  Logger.log('[PORTABLE ' + block + '] helper read: ' + vals.length + ' row(s); ' + kept + ' counted combination(s) across the six tables.');
  return pos;
}

/**
 * Builds (or continues) the helper + six tables in `ss`. Returns true when everything is written. Progress is kept in a Script Property keyed by the
 * spreadsheet id; the time budget stops it before Apps Script's hard limit - run the same function again.
 */
function buildPortableTablesInSpreadsheet_(ss, block, opts) {
  opts = opts || {}; // planOnly: return [{sheet, rows}] without writing the tables; reuseHelper: keep the existing helper sheet (FormulaPortableRollout.js, nightly row check)
  const startedAt = Date.now();
  syncFormulaReferenceSheetsForBlock_(block, ss); // FormulaRefs.js - SubjectsRef / ExamsRef inside THIS spreadsheet
  const refInfo = getFormulaRefInfo_();
  const offering = getFormulaOffering_();
  const examName = examNameById_(getActiveExams()); // ReportsCode.js / Markscode.js
  const specs = portableSpecs_();
  specs.forEach(function (sp) { sp.keys = []; sp.exams = []; sp.formulas = []; sp.subjCodes = []; });
  const H = "'" + PORTABLE_HELPER_SHEET_ + "'!";
  const unspec = function (labels, raw) { const t = marksCodeToLabel_(labels, raw); return t === '' ? 'Unspecified' : t; }; // Markscode.js

  // 1. the helper layout: one block per (class, subject) of the Subjects/Exams configuration - identical in every Block
  const layout = [], layoutIdx = {};
  let helperCols = 0;
  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    offering.subjectNames(c).forEach(function (subject) { // FormulaRefs.js
      layoutIdx[c + '|' + subject.toLowerCase()] = helperCols;
      layout.push({ c: c, subject: subject, h0: helperCols });
      helperCols += 7; // 6 columns used + 1 gap
    });
  });

  // 1b. the helper first (resumable): its grouped output tells which (subject, cluster, gender, category, exam) combinations have at least one
  // COUNTED student, so a table gets exactly the rows the script-built table has - no all-zero rows (2026-10-04)
  const pos = ensurePortableHelperAndReadRows_(ss, block, layout, helperCols, offering, specs, opts.reuseHelper);

  // 2. the row lists - from THIS Block's data
  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) {
    const sheet = ss.getSheetByName(marksSheetName_(c));
    if (!sheet || sheet.getLastRow() < 2) return;
    const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const iCl = hdr.indexOf('Cluster'), iGe = hdr.indexOf('Gender'), iCa = hdr.indexOf('Social Category'), iEx = hdr.indexOf('Exam ID');
    if (iCl === -1 || iGe === -1 || iCa === -1 || iEx === -1) return;
    const n = sheet.getLastRow() - 1;
    const colVals = function (idx) { return sheet.getRange(2, idx + 1, n, 1).getValues(); };
    const cls = colVals(iCl), ges = colVals(iGe), cas = colVals(iCa), exs = colVals(iEx);
    specs.forEach(function (sp) { sp.tuples = {}; });
    for (let r = 0; r < n; r++) {
      const ex = String(exs[r][0] || '').trim();
      if (!ex || !examName[ex]) continue;
      const cl = String(cls[r][0] || '').trim();
      const ge = unspec(MARKS_GENDER_LABELS_, ges[r][0]), ca = unspec(MARKS_SOCIAL_CATEGORY_LABELS_, cas[r][0]);
      specs.forEach(function (sp) {
        const vals = []; let skip = false;
        sp.dims.forEach(function (d) { if (d === 'cluster') { if (!cl) skip = true; vals.push(cl); } else if (d === 'gender') vals.push(ge); else vals.push(ca); });
        if (skip) return;
        vals.push(ex);
        sp.tuples[vals.join('\u0001')] = vals;
      });
    }
    specs.forEach(function (sp) {
      sp.tupleList = Object.keys(sp.tuples).map(function (k) { return sp.tuples[k]; }).sort(function (a, b) {
        for (let k = 0; k < a.length - 1; k++) { const d = String(a[k]).localeCompare(String(b[k])); if (d) return d; }
        return String(examName[a[a.length - 1]]).localeCompare(String(examName[b[b.length - 1]]));
      });
    });
    const classLabel = gradeBandTableClassLabel_(c); // ReportsCode.js
    offering.subjectNames(c).forEach(function (subject) {
      if (hdr.indexOf(subject + ' - Grade') === -1) return; // this Block's sheet has no such subject
      const h0 = layoutIdx[c + '|' + subject.toLowerCase()];
      const rng = function (k) { const L = marksColLetter_(h0 + k); return H + '$' + L + '$3:$' + L; }; // Markscode.js
      const hCol = { cluster: rng(0), gender: rng(1), category: rng(2), exam: rng(3), band: rng(4), count: rng(5) };
      specs.forEach(function (sp) {
        const nK = sp.keyCols.length;
        const iClassK = sp.keyCols.indexOf('Class'), iSubjK = sp.keyCols.indexOf('Subject'), iExamK = sp.keyCols.indexOf('Exam Name');
        const iClusterK = sp.keyCols.indexOf('Cluster'), iCrossK = sp.crossLabel ? sp.keyCols.indexOf(sp.crossLabel) : -1;
        const examIdLetter = marksColLetter_(nK + 5);
        sp.tupleList.forEach(function (t) {
          if (!offering.isOffered(c, subject, t[t.length - 1])) return;
          const pm = pos[c + '|' + subject.toLowerCase()];
          if (!pm || !pm[sp.sheet][t.join('\u0001')]) return; // no counted student for this combination - the script table has no such row either
          const row = sp.keys.length + 2;
          const key = new Array(nK);
          key[iClassK] = classLabel; key[iSubjK] = subject; key[iExamK] = examName[t[t.length - 1]];
          let dimCriteria = '';
          sp.dims.forEach(function (d, di) {
            if (d === 'cluster') { key[iClusterK] = t[di]; dimCriteria += ',' + hCol.cluster + ',$' + marksColLetter_(iClusterK) + row; }
            else { key[iCrossK] = t[di]; dimCriteria += ',' + hCol[d] + ',$' + marksColLetter_(iCrossK) + row; }
          });
          sp.keys.push(key); sp.exams.push([t[t.length - 1]]); sp.subjCodes.push(refInfo.codeFor(c, subject));
          const f = [];
          for (let b = 0; b < 4; b++) f.push('=SUMIFS(' + hCol.count + ',' + hCol.exam + ',$' + examIdLetter + row + ',' + hCol.band + ',' + marksColLetter_(nK + b) + '$1' + dimCriteria + ')');
          f.push('=SUM(' + marksColLetter_(nK) + row + ':' + marksColLetter_(nK + 3) + row + ')');
          sp.formulas.push(f);
        });
      });
    });
  });
  Logger.log('[PORTABLE ' + block + '] plan ready in ' + Math.round((Date.now() - startedAt) / 1000) + ' s: helper ' + layout.length + ' block(s) x 7 columns; rows: ' + specs.map(function (sp) { return sp.sheet + ' ' + sp.keys.length; }).join(', ') + '.');

  if (opts.planOnly) return specs.map(function (sp) { return { sheet: sp.sheet, rows: sp.keys.length }; });

  // 3. write - resumable
  const props = PropertiesService.getScriptProperties();
  const propKey = 'FT_PORTABLE_' + ss.getId();
  let prog = null;
  try { prog = JSON.parse(props.getProperty(propKey) || 'null'); } catch (e) { prog = null; }
  if (!prog) prog = { helperDone: false, specs: {} };
  const save = function () { props.setProperty(propKey, JSON.stringify(prog)); };
  const overBudget = function () { return Date.now() - startedAt > PORTABLE_TIME_BUDGET_MS_; };

  // (the helper sheet was already written/refreshed by ensurePortableHelperAndReadRows_ above)

  for (let si = 0; si < specs.length; si++) {
    const sp = specs[si];
    const nK = sp.keyCols.length;
    const headers = sp.keyCols.concat(FORMULA_TABLE_BAND_LABELS_).concat(['Total Students', 'Exam ID']);
    let st = prog.specs[sp.sheet];
    let out = ss.getSheetByName(sp.sheet);
    if (!st || st.rows !== sp.keys.length || !out) {
      if (out) out.clear(); else out = ss.insertSheet(sp.sheet);
      if (out.getMaxColumns() < headers.length) out.insertColumnsAfter(out.getMaxColumns(), headers.length - out.getMaxColumns());
      out.getRange(1, 1, 1, headers.length).setValues([headers]);
      out.setFrozenRows(1);
      st = { rows: sp.keys.length, done: 0 };
      if (sp.keys.length) {
        if (out.getMaxRows() < sp.keys.length + 1) out.insertRowsAfter(out.getMaxRows(), sp.keys.length + 1 - out.getMaxRows());
        out.getRange(2, 1, sp.keys.length, nK).setValues(sp.keys);
        out.getRange(2, nK + 6, sp.exams.length, 1).setNumberFormat('@').setValues(sp.exams);
      }
      prog.specs[sp.sheet] = st; save();
    }
    const iSubjK = sp.keyCols.indexOf('Subject'), iExamK = sp.keyCols.indexOf('Exam Name'), examIdL = marksColLetter_(nK + 5);
    const CHUNK = 300;
    while (st.done < sp.formulas.length) {
      if (overBudget()) { Logger.log('[PORTABLE ' + block + '] TIME BUDGET reached in "' + sp.sheet + '" at row ' + st.done + ' of ' + sp.formulas.length + ' - run the same function again to continue.'); return false; }
      const lo = st.done, hi = Math.min(st.done + CHUNK, sp.formulas.length);
      out.getRange(2 + lo, nK + 1, hi - lo, 5).setValues(sp.formulas.slice(lo, hi));
      out.getRange(2 + lo, iSubjK + 1, hi - lo, 1).setValues(sp.keys.slice(lo, hi).map(function (k, i) { return [formulaSubjectLabel_(sp.subjCodes[lo + i], k[iSubjK])]; }));
      out.getRange(2 + lo, iExamK + 1, hi - lo, 1).setValues(sp.keys.slice(lo, hi).map(function (k, i) { return [formulaExamLabel_('$' + examIdL + (2 + lo + i), k[iExamK])]; }));
      SpreadsheetApp.flush();
      st.done = hi; save();
    }
    Logger.log('[PORTABLE ' + block + '] "' + sp.sheet + '" complete - ' + sp.keys.length + ' row(s), ' + (sp.formulas.length * 5) + ' formula(s).');
  }
  props.deleteProperty(propKey);
  Logger.log('[PORTABLE ' + block + '] ALL DONE.');
  return true;
}

// ---------------------------------------------------------------- 3. compare

function comparePortableTablesInSpreadsheet_(ss, block) {
  SpreadsheetApp.flush();
  portableSpecs_().forEach(function (sp) {
    const a = ss.getSheetByName(sp.scriptSheet), f = ss.getSheetByName(sp.sheet);
    const tag = '[PORTABLE COMPARE ' + sp.sheet + '] ' + block + ': ';
    if (!a) { Logger.log(tag + 'no script-built "' + sp.scriptSheet + '" to compare with.'); return; }
    if (!f) { Logger.log(tag + 'not built yet.'); return; }
    const nK = sp.keyCols.length;
    const read = function (sh) {
      const v = sh.getDataRange().getValues(), m = {};
      v.slice(1).forEach(function (r) { if (r[0] !== '') m[r.slice(0, nK).join('|')] = r.slice(nK, nK + 5).map(Number); });
      return m;
    };
    const A = read(a), F = read(f);
    let same = 0, explained = 0, unexplained = 0, onlyS = 0, onlyF = 0, zeroOnlyF = 0, tS = 0, tF = 0;
    const sU = [], sOS = [], sOF = [];
    Object.keys(A).forEach(function (k) {
      tS += A[k][4];
      if (!F[k]) { onlyS++; if (sOS.length < 5) sOS.push('only in SCRIPT: ' + k + '  ' + A[k].join('/')); return; }
      tF += F[k][4];
      const x = A[k], y = F[k];
      if (x.join(',') === y.join(',')) same++;
      else if (x[1] === y[1] && x[2] === y[2] && x[3] === y[3] && x[0] >= y[0]) explained++;
      else { unexplained++; if (sU.length < 6) sU.push('UNEXPLAINED: ' + k + '  script=' + x.join('/') + '  portable=' + y.join('/')); }
    });
    Object.keys(F).forEach(function (k) { if (!A[k]) { onlyF++; if (F[k][4] === 0) zeroOnlyF++; if (sOF.length < 4) sOF.push('only in PORTABLE: ' + k + '  ' + F[k].join('/')); } });
    Logger.log(tag + same + ' identical, ' + explained + ' differ only by blank cells (stream-scoped Class 11/12 subjects), ' + unexplained + ' NOT explained, ' + onlyS + ' only in script table, ' + onlyF + ' only in portable table (' + zeroOnlyF + ' of them all zeros). Total Students (matching rows): script ' + tS + ' vs portable ' + tF + '.');
    sU.concat(sOS).concat(sOF).forEach(function (s) { Logger.log(tag + '  ' + s); });
  });
}

// ---------------------------------------------------------------- entry points (BANIKHET)

function createBanikhetTestCopy()                    { requireEditorContext_(); createTestCopyOfBlock_('BANIKHET'); }
function buildPortableTablesInBanikhetTestCopy()     { requireEditorContext_(); buildPortableTablesInSpreadsheet_(portableTestCopySpreadsheet_('BANIKHET'), 'BANIKHET'); }
function comparePortableTablesInBanikhetTestCopy()   { requireEditorContext_(); comparePortableTablesInSpreadsheet_(portableTestCopySpreadsheet_('BANIKHET'), 'BANIKHET'); }
function deleteBanikhetTestCopy()                    { requireEditorContext_(); trashTestCopyOfBlock_('BANIKHET'); }

// ---------------------------------------------------------------- 3. diagnostic: why do the script and portable counts differ for one class + exam?
/**
 * diagnoseBanikhetClass5UnitTest1() - read-only. For Banikhet's Marks_Class5 and the exam "Unit Test 1" it counts the Marks rows and shows how many
 * of them the SCRIPT would ignore: students that are not Active in the Students sheet, whose Students-sheet Class is not 5, or that are missing from
 * the Students sheet, plus duplicate Student IDs. The portable formulas count every Marks row of the exam. (2026-10-04)
 */
function diagnoseBanikhetClass5UnitTest1() { requireEditorContext_(); diagnoseClassExamCounts_('BANIKHET', '5', 'Unit Test 1', 'English'); }
function diagnoseClassExamCounts_(block, classNum, examNameWanted, subject) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const exam = getActiveExams().filter(function (e) { return e.examName === examNameWanted; })[0]; // Markscode.js
  if (!exam) { Logger.log('[DIAG] exam "' + examNameWanted + '" not found among the active exams.'); return; }
  const norm = function (v) { return String(v === null || v === undefined ? '' : v).trim().toUpperCase(); };
  const m = ss.getSheetByName(marksSheetName_(classNum)).getDataRange().getValues();
  const mh = m[0].map(String), iId = mh.indexOf('Student ID'), iEx = mh.indexOf('Exam ID'), iSub = mh.indexOf(subject), iGr = mh.indexOf(subject + ' - Grade'), iMig = mh.indexOf('Migrated'), iSt = mh.indexOf('Status'), iSc = mh.indexOf('School Code');
  const s = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET).getDataRange().getValues();
  const sh = s[0].map(String), sId = sh.indexOf('Student ID'), sCl = sh.indexOf('Class'), sSt = sh.indexOf('Status'), sSc = sh.indexOf('School Code');
  const stu = {};
  s.slice(1).forEach(function (r) { stu[norm(r[sId])] = { cls: norm(r[sCl]), status: norm(r[sSt]), school: norm(r[sSc]) }; });
  const t = { rows: 0, graded: 0, migrated: 0, notInStudents: 0, inactive: 0, otherClass: 0, wouldCount: 0, dupRows: 0, schoolMismatch: 0 };
  const pairs = {}, seen = {}, statusVals = {}, classVals = {}, marksStatus = {};
  m.slice(1).forEach(function (r) {
    if (String(r[iEx]).trim() !== String(exam.examId).trim()) return;
    t.rows++;
    if (String(r[iGr] || '') !== '') t.graded++;
    if (iMig !== -1 && String(r[iMig]) === 'Migrated') t.migrated++;
    if (iSt !== -1) marksStatus[norm(r[iSt])] = (marksStatus[norm(r[iSt])] || 0) + 1;
    const id = norm(r[iId]);
    if (seen[id]) t.dupRows++; seen[id] = true;
    const st = stu[id];
    if (!st) { t.notInStudents++; return; }
    statusVals[st.status] = (statusVals[st.status] || 0) + 1;
    classVals[st.cls] = (classVals[st.cls] || 0) + 1;
    if (st.status !== 'ACTIVE') { t.inactive++; return; }
    if (st.cls !== norm(classNum)) { t.otherClass++; return; }
    if (iSc !== -1 && st.school !== norm(r[iSc])) { t.schoolMismatch++; const pk = 'Marks:' + norm(r[iSc]) + ' -> Students:' + st.school + ' [Marks cluster: ' + String(r[mh.indexOf('Cluster')] || '') + ']'; pairs[pk] = (pairs[pk] || 0) + 1; }
    t.wouldCount++;
  });
  Logger.log('[DIAG ' + block + ' Class ' + classNum + ' ' + examNameWanted + '] ' + JSON.stringify(t));
  Logger.log('[DIAG] Students-sheet Status of these Marks rows: ' + JSON.stringify(statusVals) + '; Students-sheet Class: ' + JSON.stringify(classVals) + '; Marks Status column: ' + JSON.stringify(marksStatus));
  Logger.log('[DIAG] school-code mismatches (Marks row vs Students sheet), top 12: ' + JSON.stringify(Object.keys(pairs).sort(function (a, b) { return pairs[b] - pairs[a]; }).slice(0, 12).map(function (k) { return k + ' x' + pairs[k]; })));
  Logger.log('[DIAG] wouldCount = Active and in Class ' + classNum + ' - compare with the script\'s Total Students (210 for English). The portable table counts "rows" with a grade/absent word (' + t.rows + ' rows here).');
}

// ---------------------------------------------------------------- diagnostic: do the pre-primary classes (PP1-PP3) have any marks? (2026-10-05)
/**
 * diagnosePrePrimaryMarksAllBlocks() - read-only. For every Block and each of PP1, PP2, PP3 it logs: whether the Marks_Class sheet exists, how many
 * rows it has, how many marks cells in its subject columns are filled, and how many Students-sheet rows are in that class. It also logs, once, which
 * subjects the active exams offer for each PP class (the Subjects sheet's per-exam Max Marks) - if that is 0, no Marks column is ever created for PP.
 * Stops at ~4 minutes; run again if it says so (it starts from the first Block each time).
 */
function diagnosePrePrimaryMarksAllBlocks() {
  requireEditorContext_();
  const start = Date.now();
  const offering = getFormulaOffering_(); // FormulaRefs.js
  ['PP1', 'PP2', 'PP3'].forEach(function (c) {
    Logger.log('[PP] ' + c + ': the active exams offer ' + offering.subjectNames(c).length + ' subject(s)' + (offering.subjectNames(c).length ? ': ' + offering.subjectNames(c).join(', ') : '') + '.');
  });
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 4 * 60 * 1000) { Logger.log('[PP] time budget reached before ' + DUMMY_MARKS_BLOCKS_[i] + ' - run again for the rest.'); return; }
    const block = DUMMY_MARKS_BLOCKS_[i];
    try {
      const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
      const stu = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET);
      const sv = stu && stu.getLastRow() >= 2 ? stu.getDataRange().getValues() : [];
      const iCls = sv.length ? sv[0].map(String).indexOf('Class') : -1;
      const parts = ['PP1', 'PP2', 'PP3'].map(function (c) {
        const sh = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
        let students = 0;
        if (iCls !== -1) sv.slice(1).forEach(function (r) { if (formulaClassKey_(r[iCls]) === c) students++; }); // FormulaRefs.js
        if (!sh) return c + ': no sheet, ' + students + ' student(s)';
        const rows = Math.max(sh.getLastRow() - 1, 0);
        if (!rows) return c + ': sheet empty, ' + students + ' student(s)';
        const v = sh.getDataRange().getValues(), h = v[0].map(String);
        let filled = 0, subjectCols = 0;
        for (let k = 0; k + 1 < h.length; k++) {
          if (!/ - Max Marks$/.test(h[k + 1])) continue;
          subjectCols++;
          for (let r = 1; r < v.length; r++) if (v[r][k] !== '' && v[r][k] !== null) filled++;
        }
        return c + ': ' + rows + ' row(s), ' + subjectCols + ' subject column(s), ' + filled + ' filled mark cell(s), ' + students + ' student(s)';
      });
      Logger.log('[PP] ' + block + ' | ' + parts.join(' | '));
    } catch (e) { Logger.log('[PP] ' + block + ': ERROR ' + e); }
  }
  Logger.log('[PP] finished.');
}
