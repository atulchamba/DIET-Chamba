/**
 * ============================================================
 * REFERENCE SHEETS + LOOKUP LABELS FOR THE FORMULA TABLES (FormulaRefs.js) - 2026-10-03
 * ============================================================
 * The Subjects and Exams sheets live in the CENTRAL spreadsheet; the formula tables live in each Block's own spreadsheet,
 * and a formula cannot read another spreadsheet without IMPORTRANGE. So every Block's spreadsheet gets a local, hidden,
 * VALUES-only copy of the two sheets, refreshed by this file's sync:
 *     SubjectsRef  <- Subjects      ExamsRef  <- Exams
 * The formula tables then show each Subject / Exam Name as a LOOKUP from those copies, keyed by Subject Code / Exam ID:
 *     =IFERROR(INDEX(SubjectsRef!<name col>, MATCH("<code>", SubjectsRef!<code col>, 0)), "(removed subject)")
 * so a rename in the Subjects / Exams sheet shows up in every formula table after the next sync, with no rebuild.
 * (Subject Code is not unique per Marks column - Class 11/12 subjects have one row per stream - so the FIRST code that
 * offers that subject name in that class is used; stream duplicates share the same name.)
 * The sync runs at the start of every formula-table build and in the nightly refresh (FormulaRefresh.js).
 * ============================================================
 */

const FORMULA_REF_SUBJECTS_SHEET_ = 'SubjectsRef';
const FORMULA_REF_EXAMS_SHEET_ = 'ExamsRef';
let formulaRefInfoMemo_ = null;

/** Normalises a Classes-cell entry / Marks sheet class to one key: 'PP1'..'PP3' or '1'..'12' (the Subjects sheet may still write pre-primary as -3/-2/-1). */
function formulaClassKey_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim().toUpperCase();
  if (/^PP\d$/.test(s)) return s;
  const neg = s.match(/^-([123])$/);
  if (neg) return 'PP' + neg[1];
  const m = s.match(/\d+/);
  return m ? String(parseInt(m[0], 10)) : s;
}

/** Reads the CENTRAL Subjects and Exams sheets once per execution: their values, the column letters the lookups need, and a (class, subject name) -> Subject Code finder. */
function getFormulaRefInfo_() {
  if (formulaRefInfoMemo_) return formulaRefInfoMemo_;
  const sub = mustGetSheet_(MARKS_CONFIG.SUBJECTS_SHEET).getDataRange().getValues(); // Markscode.js
  const exm = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET).getDataRange().getValues();
  const sh = sub[0].map(String), eh = exm[0].map(String);
  const iCode = sh.indexOf('Subject Code'), iName = sh.indexOf('Subject Name'), iClasses = sh.indexOf('Classes');
  const iExId = eh.indexOf('Exam ID'), iExName = eh.indexOf('Exam Name');
  if (iCode === -1 || iName === -1 || iClasses === -1) throw new Error('Subjects sheet needs "Subject Code", "Subject Name" and "Classes" headers.');
  if (iExId === -1 || iExName === -1) throw new Error('Exams sheet needs "Exam ID" and "Exam Name" headers.');
  const byClassName = {}, byName = {};
  sub.slice(1).forEach(function (r) {
    const code = String(r[iCode]).trim(), name = String(r[iName]).trim();
    if (!code || !name) return;
    const nl = name.toLowerCase();
    if (!byName[nl]) byName[nl] = code;
    String(r[iClasses] || '').split(';').forEach(function (c) {
      const k = formulaClassKey_(c);
      if (k && !byClassName[k + '|' + nl]) byClassName[k + '|' + nl] = code;
    });
  });
  formulaRefInfoMemo_ = {
    subjects: sub, exams: exm,
    subjCodeIdx: iCode, subjNameIdx: iName, examIdIdx: iExId, examNameIdx: iExName,
    subjCodeL: marksColLetter_(iCode), subjNameL: marksColLetter_(iName), examIdL: marksColLetter_(iExId), examNameL: marksColLetter_(iExName), // Markscode.js
    codeFor: function (classRaw, subjectName) {
      const nl = String(subjectName).trim().toLowerCase();
      return byClassName[formulaClassKey_(classRaw) + '|' + nl] || byName[nl] || '';
    }
  };
  return formulaRefInfoMemo_;
}

/**
 * Which (class, subject, exam) combinations the SCRIPT-built tables report, and for which subjects a blank mark can be counted - so the formula
 * tables follow the same rules (2026-10-03):
 *  - isOffered(c, subjectName, examId): the subject is offered in that exam for that class (the Subjects sheet's per-exam Max Marks column, narrowed
 *    by the exam's own Subjects restriction) - getSubjectsForClassExam_ + filterSubjectsForExam_ (Markscode.js), exactly what the report code uses.
 *  - blanksCountable(c, subjectName): a blank mark counts as 0 (Below Basic) like numericMarksForAverage_ (ReportsCode.js), UNLESS the subject has a
 *    Stream-specific row in that class (Class 11/12): which students it applies to depends on the STUDENT's stream, which the Marks row does not carry,
 *    so for those subjects only the explicit Absent / Pending / Leave words count (a known, small residual difference).
 *  - signature(): a string describing all of the above, part of the nightly "shape" check (FormulaRefresh.js).
 */
function getFormulaOffering_() {
  const exams = getActiveExams(); // Markscode.js
  const offered = {}, streamScoped = {}, namesByClass = {}, streamInfo = {}; // streamInfo[c|name] = { all: some row applies to every stream, set: {stream (lower case): true} } - used by blankStreams
  GRADE_BAND_TABLE_CLASS_LIST_.forEach(function (c) { // ReportsCode.js
    exams.forEach(function (ex) {
      const subs = filterSubjectsForExam_(getSubjectsForClassExam_(c, ex.examName), ex); // Markscode.js
      const set = {};
      subs.forEach(function (s) {
        const nl = s.name.toLowerCase();
        set[nl] = true;
        (namesByClass[c] = namesByClass[c] || {})[nl] = s.name;
        const st = String(s.stream || '').trim().toLowerCase();
        const sk = c + '|' + nl;
        const si = streamInfo[sk] = streamInfo[sk] || { all: false, set: {} };
        if (!st || st === 'all') si.all = true; else si.set[st] = true;
        if (st && st !== 'all') streamScoped[sk] = true;
      });
      offered[c + '|' + ex.examId] = set;
    });
  });
  return {
    isOffered: function (c, name, examId) { const set = offered[c + '|' + examId]; return !!(set && set[String(name).toLowerCase()]); },
    subjectNames: function (c) { const m = namesByClass[c] || {}; return Object.keys(m).map(function (k) { return m[k]; }).sort(); }, // every subject name any active exam offers in class c, sorted - the same list in every Block
    /** null = a blank mark counts for every student; otherwise the (lower-case) Stream names whose students take this subject - a blank mark counts only for a Marks row whose Stream is one of them (the script's subjectStreamMatches_ rule, 2026-10-04). */
    blankStreams: function (c, name) { const i = streamInfo[c + '|' + String(name).toLowerCase()]; if (!i || i.all) return null; const k = Object.keys(i.set).sort(); return k.length ? k : null; },
    blanksCountable: function (c, name) { return !streamScoped[c + '|' + String(name).toLowerCase()]; },
    signature: function () {
      return Object.keys(offered).sort().map(function (k) { return k + ':' + Object.keys(offered[k]).sort().join(','); }).join(';') + '#' + Object.keys(streamScoped).sort().join(',');
    }
  };
}

/**
 * The array expression whose value per Marks row is the band to count: the Grade, or "Below Basic (0-40%)" for an Absent / Pending / Leave mark
 * and - when countBlanks - for a blank mark; nothing for Migrated / Not Opted, a row-level Migrated row, or a row with no Exam ID.
 * g, m, ex, mig are the A1 ranges (open-ended, from row 2) of the Grade, marks, Exam ID and row-level Migrated columns (mig may be '').
 */
function formulaDerivedBandExpr_(g, m, ex, mig, countBlanks) {
  const statuses = (countBlanks ? '(' + m + '="")+' : '') + '(' + m + '="Absent")+(' + m + '="Pending")+(' + m + '="Leave")';
  const core = 'IF((' + statuses + ')>0,"' + FORMULA_TABLE_BAND_LABELS_[0] + '","")';
  const wrapped = mig ? 'IF(' + mig + '="Migrated","",' + core + ')' : core;
  return 'ARRAYFORMULA(IF(' + g + '<>"",' + g + ',IF(' + ex + '="","",' + wrapped + ')))';
}

/** Cell formula showing the Subject Name for a code (looked up in the local SubjectsRef); falls back to plain text when the code is unknown. */
function formulaSubjectLabel_(code, fallbackText) {
  if (!code) return fallbackText;
  const i = getFormulaRefInfo_();
  const q = "'" + FORMULA_REF_SUBJECTS_SHEET_ + "'!";
  return '=IFERROR(INDEX(' + q + '$' + i.subjNameL + '$2:$' + i.subjNameL + ',MATCH("' + String(code).replace(/"/g, '""') + '",' + q + '$' + i.subjCodeL + '$2:$' + i.subjCodeL + ',0)),"(removed subject)")';
}

/** Cell formula showing the Exam Name for the Exam ID in `idCellRef` (for example "$J5"), looked up in the local ExamsRef. */
function formulaExamLabel_(idCellRef, fallbackText) {
  const i = getFormulaRefInfo_();
  const q = "'" + FORMULA_REF_EXAMS_SHEET_ + "'!";
  return '=IFERROR(INDEX(' + q + '$' + i.examNameL + '$2:$' + i.examNameL + ',MATCH(' + idCellRef + ',' + q + '$' + i.examIdL + '$2:$' + i.examIdL + ',0)),"(unknown exam)")';
}

/** Copies the CENTRAL Subjects and Exams sheets (values only) into this Block's spreadsheet as hidden SubjectsRef / ExamsRef. Cheap; safe to repeat. */
function syncFormulaReferenceSheetsForBlock_(block, ssOverride) {
  const ss = ssOverride || formulaTableBlockSpreadsheet_(block); // FormulaTables.js - ssOverride: a test copy of the Block's spreadsheet (FormulaPortable.js)
  const info = getFormulaRefInfo_();
  const put = function (name, values, textCols) {
    let sh = ss.getSheetByName(name);
    if (sh) sh.clear(); else sh = ss.insertSheet(name);
    const rows = values.length;
    const cols = Math.max.apply(null, values.map(function (r) { return r.length; }));
    if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
    if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
    textCols.forEach(function (ci) { sh.getRange(1, ci + 1, rows, 1).setNumberFormat('@'); }); // IDs/codes stay text so MATCH against the table's text IDs works
    const out = values.map(function (r) {
      const o = r.map(function (v, ci) { return textCols.indexOf(ci) !== -1 ? String(v === null || v === undefined ? '' : v).trim() : v; });
      while (o.length < cols) o.push('');
      return o;
    });
    sh.getRange(1, 1, rows, cols).setValues(out);
    if (!sh.isSheetHidden()) sh.hideSheet();
  };
  put(FORMULA_REF_SUBJECTS_SHEET_, info.subjects, [info.subjCodeIdx]);
  put(FORMULA_REF_EXAMS_SHEET_, info.exams, [info.examIdIdx]);
  SpreadsheetApp.flush();
  Logger.log('[FORMULA REFS] ' + block + ': SubjectsRef (' + info.subjects.length + ' row(s)) and ExamsRef (' + info.exams.length + ' row(s)) refreshed.');
}

/** Editor helpers: refresh one Block's reference sheets by hand (the builders and the nightly refresh do it automatically). */
function syncFormulaReferenceSheetsPangi()  { requireEditorContext_(); syncFormulaReferenceSheetsForBlock_('PANGI'); }
function syncFormulaReferenceSheetsChamba() { requireEditorContext_(); syncFormulaReferenceSheetsForBlock_('CHAMBA'); }
