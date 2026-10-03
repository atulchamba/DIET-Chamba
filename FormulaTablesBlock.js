// =============================================================================================
// BLOCK-LEVEL, GENDER and CATEGORY formula tables (FormulaTablesBlock.js) - 2026-10-02
// =============================================================================================
// Same idea as GradeBandByClusterF (FormulaTables.js: a helper sheet of per-subject QUERY summaries + SUMIFS),
// but ONE helper block per (Class, Subject) now groups by Cluster, Gender, Social Category, Exam ID and Band,
// so every table below reads the SAME helper sheet "GradeBandHelper2F":
//   scope 'block'   : GradeBandByBlockF, GradeBandGenderByBlockF, GradeBandCategoryByBlockF
//   scope 'cluster' : GradeBandGenderByClusterF, GradeBandCategoryByClusterF   (many more rows - run these only
//                     after the 'block' scope has proven fine on that Block)
// Column layouts match the script-built tables (ReportsCode.js, GRADE_BAND_CROSS_TABLE_DEFS_) with one extra
// "Exam ID" column at the end that the formulas read; the Exam Name shows the exam's CURRENT name.
// Gender / Category come from the value stored on each Marks row (text since the 2026-10-01 migration; blank shows
// as "Unspecified"), whereas the script-built tables read the Students sheet - so a student whose Gender/Category
// was corrected after the marks row was created can differ; the compare log reports such rows as NOT explained.
// Same counting rules as GradeBandByClusterF: Absent/Pending/Leave count as Below Basic; blanks, Migrated and
// Not Opted do not.
//
// Run order (per Block), all functions in this file:
//   buildGradeBandBlockTablesFormulas<Block>()   then   compareGradeBandBlockTablesFormulas<Block>()
//   buildGradeBandClusterCrossFormulas<Block>()  then   compareGradeBandClusterCrossFormulas<Block>()
// =============================================================================================
const FORMULA_TABLE_HELPER2_SHEET_ = 'GradeBandHelper2F';
const FORMULA_TABLE_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // stop voluntarily before Apps Script's 6-minute hard limit

function formulaTableSpecs_(scope) {
  const defs = GRADE_BAND_CROSS_TABLE_DEFS_; // ReportsCode.js
  const cross = function (crossKey, scopeKey) {
    const d = defs[crossKey], withCluster = scopeKey === 'cluster';
    return {
      sheet: d.sheetNames[scopeKey] + 'F', scriptSheet: d.sheetNames[scopeKey],
      keyCols: (withCluster ? ['Cluster'] : []).concat(['Class', d.crossColLabel, 'Subject', 'Exam Name']),
      dims: (withCluster ? ['cluster'] : []).concat([crossKey]), crossLabel: d.crossColLabel
    };
  };
  if (scope === 'block') {
    return [
      { sheet: GRADE_BAND_TABLE_SHEET_NAMES_.block + 'F', scriptSheet: GRADE_BAND_TABLE_SHEET_NAMES_.block, keyCols: ['Class', 'Subject', 'Exam Name'], dims: [], crossLabel: '' },
      cross('gender', 'block'), cross('category', 'block')
    ];
  }
  return [cross('gender', 'cluster'), cross('category', 'cluster')];
}

function buildGradeBandFormulaTablesForBlock_(block, scope) {
  const startedAt = Date.now();
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const specs = formulaTableSpecs_(scope);
  const examName = examNameById_(getActiveExams()); // ReportsCode.js / Markscode.js
  const H = "'" + FORMULA_TABLE_HELPER2_SHEET_ + "'!";
  const unspec = function (labels, raw) { const t = marksCodeToLabel_(labels, raw); return t === '' ? 'Unspecified' : t; }; // Markscode.js
  syncFormulaReferenceSheetsForBlock_(block); // FormulaRefs.js - local SubjectsRef / ExamsRef that the Subject and Exam Name cells look up
  const refInfo = getFormulaRefInfo_(); // FormulaRefs.js
  const offering = getFormulaOffering_(); // FormulaRefs.js - which subject/exam combinations the script-built tables report
  specs.forEach(function (sp) { sp.keys = []; sp.exams = []; sp.formulas = []; sp.subjCodes = []; });
  const helperLabels = [], helperFormulas = [];
  let helperCols = 0;

  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    const sheet = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
    if (!sheet || sheet.getLastRow() < 2) return;
    const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const iCl = hdr.indexOf('Cluster'), iGe = hdr.indexOf('Gender'), iCa = hdr.indexOf('Social Category'), iEx = hdr.indexOf('Exam ID'), iMig = hdr.indexOf('Migrated');
    if (iCl === -1 || iGe === -1 || iCa === -1 || iEx === -1) return;
    const n = sheet.getLastRow() - 1;
    const colVals = function (idx) { return sheet.getRange(2, idx + 1, n, 1).getValues(); };
    const cls = colVals(iCl), ges = colVals(iGe), cas = colVals(iCa), exs = colVals(iEx);

    // distinct dimension tuples per table spec
    specs.forEach(function (sp) { sp.tuples = {}; });
    for (let r = 0; r < n; r++) {
      const ex = String(exs[r][0] || '').trim();
      if (!ex || !examName[ex]) continue;
      const cl = String(cls[r][0] || '').trim();
      const ge = unspec(MARKS_GENDER_LABELS_, ges[r][0]), ca = unspec(MARKS_SOCIAL_CATEGORY_LABELS_, cas[r][0]); // Markscode.js
      specs.forEach(function (sp) {
        const vals = [];
        let skip = false;
        sp.dims.forEach(function (d) {
          if (d === 'cluster') { if (!cl) skip = true; vals.push(cl); }
          else if (d === 'gender') vals.push(ge);
          else vals.push(ca);
        });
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

    const q = "'" + sheet.getName().replace(/'/g, "''") + "'!";
    const colRange = function (idx0) { const L = marksColLetter_(idx0); return q + '$' + L + '$2:$' + L; }; // Markscode.js
    const classLabel = gradeBandTableClassLabel_(c); // ReportsCode.js

    for (let i = 2; i < hdr.length; i++) {
      if (!isGradeColName_(hdr[i]) || !/ - Max Marks$/.test(String(hdr[i - 1] || ''))) continue; // Markscode.js
      const subject = String(hdr[i - 2]);
      const g = colRange(i), m = colRange(i - 2);
      const derived = formulaDerivedBandExpr_(g, m, colRange(iEx), iMig !== -1 ? colRange(iMig) : '', offering.blanksCountable(c, subject)); // FormulaRefs.js - same rules as the script-built tables
      const geCol = 'ARRAYFORMULA(IF(' + colRange(iGe) + '="","Unspecified",' + colRange(iGe) + '))';
      const caCol = 'ARRAYFORMULA(IF(' + colRange(iCa) + '="","Unspecified",' + colRange(iCa) + '))';
      const h0 = helperCols; helperCols += 7; // 6 columns used + 1 gap
      helperLabels[h0] = classLabel + ' | ' + subject;
      helperFormulas[h0] = '=QUERY({' + colRange(iCl) + ',' + geCol + ',' + caCol + ',' + colRange(iEx) + ',' + derived + '},"select Col1, Col2, Col3, Col4, Col5, count(Col5) where Col5 <> \'\' group by Col1, Col2, Col3, Col4, Col5",0)';
      const rng = function (k) { const L = marksColLetter_(h0 + k); return H + '$' + L + '$3:$' + L; }; // data starts on row 3 (row 1 = block title, row 2 = headings)
      const hCol = { cluster: rng(0), gender: rng(1), category: rng(2), exam: rng(3), band: rng(4), count: rng(5) };

      specs.forEach(function (sp) {
        const nK = sp.keyCols.length;
        const iClassK = sp.keyCols.indexOf('Class'), iSubjK = sp.keyCols.indexOf('Subject'), iExamK = sp.keyCols.indexOf('Exam Name');
        const iClusterK = sp.keyCols.indexOf('Cluster'), iCrossK = sp.crossLabel ? sp.keyCols.indexOf(sp.crossLabel) : -1;
        const examIdLetter = marksColLetter_(nK + 5);
        sp.tupleList.forEach(function (t) {
          if (!offering.isOffered(c, subject, t[t.length - 1])) return; // the exam does not offer this subject for this class (as in the script-built tables)
          const row = sp.keys.length + 2;
          const key = new Array(nK);
          key[iClassK] = classLabel; key[iSubjK] = subject; key[iExamK] = examName[t[t.length - 1]];
          let dimCriteria = '';
          sp.dims.forEach(function (d, di) {
            if (d === 'cluster') { key[iClusterK] = t[di]; dimCriteria += ',' + hCol.cluster + ',$' + marksColLetter_(iClusterK) + row; }
            else { key[iCrossK] = t[di]; dimCriteria += ',' + hCol[d] + ',$' + marksColLetter_(iCrossK) + row; }
          });
          sp.keys.push(key);
          sp.exams.push([t[t.length - 1]]);
          sp.subjCodes.push(refInfo.codeFor(c, subject)); // FormulaRefs.js
          const f = [];
          for (let b = 0; b < 4; b++) {
            f.push('=SUMIFS(' + hCol.count + ',' + hCol.exam + ',$' + examIdLetter + row + ',' + hCol.band + ',' + marksColLetter_(nK + b) + '$1' + dimCriteria + ')');
          }
          f.push('=SUM(' + marksColLetter_(nK) + row + ':' + marksColLetter_(nK + 3) + row + ')');
          sp.formulas.push(f);
        });
      });
    }
  });

  if (!helperCols) {
    Logger.log('[FORMULA TABLES] ' + block + ': NOTHING WRITTEN - no "<Subject> - Grade" columns found. Run applyMarksSheets for this Block (MarksSheetsMigration.js) first.');
    return false;
  }

  // Resumable write phase (2026-10-02): Chamba's cluster-scope tables are ~200,000 formulas, far more than one 6-minute run.
  // Progress is kept in a Script Property; if the time budget runs out the log says so - just run the same function again.
  const props = PropertiesService.getScriptProperties();
  const propKey = 'FT_PROGRESS_' + block + '_' + scope;
  let prog = null;
  try { prog = JSON.parse(props.getProperty(propKey) || 'null'); } catch (e) { prog = null; }
  // layout 2 (2026-10-03): helper blocks have a headings row, data starts on row 3. Progress saved by the older layout is discarded so
  // a half-finished Block is rebuilt consistently (its helper and its table formulas must agree on where the data starts).
  if (!prog || prog.layout !== 2) prog = { layout: 2, helperDone: false, specs: {} };
  const save = function () { props.setProperty(propKey, JSON.stringify(prog)); };
  const overBudget = function () { return Date.now() - startedAt > FORMULA_TABLE_TIME_BUDGET_MS_; };

  let helper = ss.getSheetByName(FORMULA_TABLE_HELPER2_SHEET_);
  if (!prog.helperDone || !helper) {
    if (helper) helper.clear(); else helper = ss.insertSheet(FORMULA_TABLE_HELPER2_SHEET_);
    if (helper.getMaxColumns() < helperCols) helper.insertColumnsAfter(helper.getMaxColumns(), helperCols - helper.getMaxColumns());
    const labelRow = [], headRow = [], formulaRow = [];
    for (let k = 0; k < helperCols; k++) { labelRow.push(helperLabels[k] || ''); headRow.push(''); formulaRow.push(helperFormulas[k] || ''); }
    const HEADS = ['Cluster', 'Gender', 'Category', 'Exam ID', 'Band', 'Count'];
    for (let k = 0; k < helperCols; k++) { if (helperLabels[k]) for (let i = 0; i < HEADS.length; i++) headRow[k + i] = HEADS[i]; }
    helper.getRange(1, 1, 2, helperCols).setValues([labelRow, headRow]); // row 1 = "Class | Subject" title, row 2 = column headings
    helper.getRange(3, 1, 1, helperCols).setFormulas([formulaRow]);       // row 3 = the QUERY, results spill from here
    helper.setFrozenRows(2);
    helper.getRange(1, 1, 2, helperCols).setFontWeight('bold');
    SpreadsheetApp.flush();
    prog.helperDone = true; prog.specs = {};
    save();
  }

  for (let si = 0; si < specs.length; si++) {
    const sp = specs[si];
    const nK = sp.keyCols.length;
    const headers = sp.keyCols.concat(FORMULA_TABLE_BAND_LABELS_).concat(['Total Students', 'Exam ID']);
    let st = prog.specs[sp.sheet];
    let out = ss.getSheetByName(sp.sheet);
    if (!st || st.rows !== sp.keys.length || !out) {
      // fresh start for this table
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
    const CHUNK = 300;
    while (st.done < sp.formulas.length) {
      if (overBudget()) {
        Logger.log('[FORMULA TABLES] ' + block + ' (' + scope + '): TIME BUDGET reached in "' + sp.sheet + '" at row ' + st.done + ' of ' + sp.formulas.length + ' - run the same function again to continue.');
        return false;
      }
      const part = sp.formulas.slice(st.done, st.done + CHUNK);
      out.getRange(2 + st.done, nK + 1, part.length, 5).setFormulas(part);
      // Subject and Exam Name as lookups (FormulaRefs.js): a rename in the Subjects / Exams sheet shows up after the next reference sync
      const lo = st.done, hi = st.done + part.length;
      const iSubjK = sp.keyCols.indexOf('Subject'), iExamK = sp.keyCols.indexOf('Exam Name'), examIdL = marksColLetter_(nK + 5);
      out.getRange(2 + lo, iSubjK + 1, part.length, 1).setFormulas(sp.keys.slice(lo, hi).map(function (k, i) { return [formulaSubjectLabel_(sp.subjCodes[lo + i], k[iSubjK])]; }));
      out.getRange(2 + lo, iExamK + 1, part.length, 1).setFormulas(sp.keys.slice(lo, hi).map(function (k, i) { return [formulaExamLabel_('$' + examIdL + (2 + lo + i), k[iExamK])]; }));
      SpreadsheetApp.flush();
      st.done += part.length; save();
    }
    Logger.log('[FORMULA TABLES] ' + block + ': "' + sp.sheet + '" complete - ' + sp.keys.length + ' row(s), ' + (sp.formulas.length * 5) + ' formula(s).');
  }
  props.deleteProperty(propKey);
  Logger.log('[FORMULA TABLES] ' + block + ' (' + scope + ' scope): ALL DONE. Helper sheet "' + FORMULA_TABLE_HELPER2_SHEET_ + '" has ' + (helperCols / 7) + ' summary block(s).');
  return true; // used by FormulaRollout.js
}

/** Compares each formula table in `scope` with its script-built twin (keys = the leading label columns). */
function compareGradeBandFormulaTablesForBlock_(block, scope) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  formulaTableSpecs_(scope).forEach(function (sp) {
    const a = ss.getSheetByName(sp.scriptSheet), f = ss.getSheetByName(sp.sheet);
    const tag = '[COMPARE ' + sp.sheet + '] ' + block + ': ';
    if (!a) { Logger.log(tag + 'no script-built "' + sp.scriptSheet + '" sheet to compare with.'); return; }
    if (!f) { Logger.log(tag + 'build it first.'); return; }
    const nK = sp.keyCols.length;
    const read = function (sh) {
      const v = sh.getDataRange().getValues(), m = {};
      v.slice(1).forEach(function (r) { if (r[0] !== '') m[r.slice(0, nK).join('|')] = r.slice(nK, nK + 5).map(Number); });
      return m;
    };
    const A = read(a), F = read(f);
    let same = 0, explained = 0, unexplained = 0, onlyS = 0, onlyF = 0, tS = 0, tF = 0;
    const sU = [], sOS = [], sOF = [];
    Object.keys(A).forEach(function (k) {
      tS += A[k][4];
      if (!F[k]) { onlyS++; if (sOS.length < 5) sOS.push('only in SCRIPT: ' + k + '  ' + A[k].join('/')); return; }
      tF += F[k][4];
      const x = A[k], y = F[k];
      if (x.join(',') === y.join(',')) same++;
      else if (x[1] === y[1] && x[2] === y[2] && x[3] === y[3] && x[0] >= y[0]) explained++;
      else { unexplained++; if (sU.length < 6) sU.push('UNEXPLAINED: ' + k + '  script=' + x.join('/') + '  formula=' + y.join('/')); }
    });
    Object.keys(F).forEach(function (k) { if (!A[k]) { onlyF++; if (sOF.length < 5) sOF.push('only in FORMULA: ' + k + '  ' + F[k].join('/')); } });
    Logger.log(tag + same + ' identical, ' + explained + ' differ only by blank cells, ' + unexplained + ' NOT explained, ' + onlyS + ' only in script table, ' + onlyF + ' only in formula table. Total Students (matching rows): script ' + tS + ' vs formula ' + tF + '.');
    sU.concat(sOS).concat(sOF).forEach(function (s) { Logger.log(tag + '  ' + s); });
  });
}

function buildGradeBandBlockTablesFormulasPangi()     { requireEditorContext_(); buildGradeBandFormulaTablesForBlock_('PANGI', 'block'); }
function compareGradeBandBlockTablesFormulasPangi()   { requireEditorContext_(); compareGradeBandFormulaTablesForBlock_('PANGI', 'block'); }
function buildGradeBandBlockTablesFormulasChamba()    { requireEditorContext_(); buildGradeBandFormulaTablesForBlock_('CHAMBA', 'block'); }
function compareGradeBandBlockTablesFormulasChamba()  { requireEditorContext_(); compareGradeBandFormulaTablesForBlock_('CHAMBA', 'block'); }
function buildGradeBandClusterCrossFormulasPangi()    { requireEditorContext_(); buildGradeBandFormulaTablesForBlock_('PANGI', 'cluster'); }
function compareGradeBandClusterCrossFormulasPangi()  { requireEditorContext_(); compareGradeBandFormulaTablesForBlock_('PANGI', 'cluster'); }
function buildGradeBandClusterCrossFormulasChamba()   { requireEditorContext_(); buildGradeBandFormulaTablesForBlock_('CHAMBA', 'cluster'); }
function compareGradeBandClusterCrossFormulasChamba() { requireEditorContext_(); compareGradeBandFormulaTablesForBlock_('CHAMBA', 'cluster'); }
