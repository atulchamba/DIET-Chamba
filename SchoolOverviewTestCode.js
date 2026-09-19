// ============================================================
// SchoolOverviewTestCode.js (2026-09-14, rewritten 2026-09-16) - server
// side for SchoolOverviewTest.html, a STANDALONE test copy of Reports.html/
// School Overview. Neither Reports.html nor ReportsCode.js is ever edited
// by this file - it only CALLS their existing, unchanged functions
// (requireVerifiedScope_, reportableSchoolCodes_, getDataSpreadsheetForSchool_,
// normalizeCode_, etc., all shared globals from Markscode.js/ReportsCode.js,
// INCLUDING the GRADE_BAND_TABLE_SHEET_NAMES_/SUBJECT_AVG_TABLE_SHEET_NAMES_/
// GRADE_BAND_CROSS_TABLE_DEFS_/CLASS_STRENGTH_TABLE_SHEET_NAMES_ constants
// each table-building section defines) rather than duplicating any of
// them, so there is zero risk of a duplicate-function-name collision with
// the live production files, and the sheet names here can never drift out
// of sync with what actually generates them.
//
// 2026-09-16: readConsolidatedTable_ (below) was rewritten for
// ReportsCode.js's computed-values pivot (see that file's own header
// comment on the "CONSOLIDATED TABLES" section for the full reasoning) -
// the sheets it reads are now plain, flat VALUE tables (one header row,
// then one data row per Class/Subject/Exam[/Cross label], with Class and
// Cluster as ordinary DATA COLUMNS) instead of the old self-recalculating
// array-formula column-blocks-per-Class layout. The metric-agnostic
// reading approach (one shared reader, per-metric blank/parseRow/
// accumulate) is unchanged.
//
// Its one job: read whichever GradeBandBy*/SubjectAvgBy*/
// GradeBandCategoryBy*/GradeBandGenderBy*/ClassStrengthBy* consolidated
// table (ReportsCode.js) the caller asks for - one per (metric, scope)
// pair - and hand back a lookup the client can splice into
// getSubjectAveragesAcrossExams's own (unmodified) response - see
// METRICS_/runComparison_, SchoolOverviewTest.html.
// ============================================================

/**
 * One entry per metric this test tool can compare - which sheet-name
 * family it reads (reusing ReportsCode.js's own constants directly, so
 * this can never drift out of sync with what actually builds them) and
 * which HEADER NAMES to pull the metric's own value columns from.
 * `parseRow`/`blank`/`accumulate` let readConsolidatedTable_ below stay
 * completely metric-agnostic.
 */
const CONSOLIDATED_TABLE_METRICS_ = {
  gradeband: {
    sheetNames: GRADE_BAND_TABLE_SHEET_NAMES_, // ReportsCode.js - { block, cluster, school }
    valueColumns: ['Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)', 'Total Students'],
    blank: function () { return { bandCounts: { belowBasic: 0, basic: 0, proficient: 0, advanced: 0 }, total: 0 }; },
    parseRow: function (vals) {
      return {
        bandCounts: { belowBasic: Number(vals[0]) || 0, basic: Number(vals[1]) || 0, proficient: Number(vals[2]) || 0, advanced: Number(vals[3]) || 0 },
        total: Number(vals[4]) || 0
      };
    },
    accumulate: function (acc, row) {
      acc.bandCounts.belowBasic += row.bandCounts.belowBasic;
      acc.bandCounts.basic += row.bandCounts.basic;
      acc.bandCounts.proficient += row.bandCounts.proficient;
      acc.bandCounts.advanced += row.bandCounts.advanced;
      acc.total += row.total;
    }
  },
  subjectavg: {
    sheetNames: SUBJECT_AVG_TABLE_SHEET_NAMES_, // ReportsCode.js - { block, cluster, school }
    valueColumns: ['Sum Marks', 'Count', 'Max Marks'],
    blank: function () { return { sumMarks: 0, count: 0, maxMarks: 0 }; },
    parseRow: function (vals) {
      return { sumMarks: Number(vals[0]) || 0, count: Number(vals[1]) || 0, maxMarks: Number(vals[2]) || 0 };
    },
    accumulate: function (acc, row) {
      acc.sumMarks += row.sumMarks;
      acc.count += row.count;
      if (!acc.maxMarks) acc.maxMarks = row.maxMarks; // constant across every matching row for the same Subject+Exam
    }
  },
  // Class-wise Strength (Appeared) - the one metric with NO Subject
  // dimension at all (ClassStrengthBy* rows are keyed by Class/Exam only,
  // ReportsCode.js) - hasSubjectColumn:false tells readConsolidatedTable_
  // below to skip the Subject column entirely rather than misreading Exam
  // Name into a "Subject" slot.
  classstrength: {
    sheetNames: CLASS_STRENGTH_TABLE_SHEET_NAMES_, // ReportsCode.js - { block, cluster, school }
    hasSubjectColumn: false,
    valueColumns: ['Appeared'],
    blank: function () { return { appeared: 0 }; },
    parseRow: function (vals) { return { appeared: Number(vals[0]) || 0 }; },
    accumulate: function (acc, row) { acc.appeared += row.appeared; }
  },
  // Grade Band by Social Category / by Gender - same 5 value columns as
  // plain "gradeband" above (reuses its blank/parseRow/accumulate
  // directly - the value shape is identical, only an extra Category/
  // Gender column exists in these sheets too), plus hasCrossColumn:true so
  // readConsolidatedTable_ below reads that extra column (crossColLabel
  // names which header to use) and nests the result one level deeper by
  // its label. sheetNames comes straight from GRADE_BAND_CROSS_TABLE_DEFS_
  // (ReportsCode.js) - same "can never drift out of sync with what
  // actually builds it" convention as every other metric here.
  gradebandcategory: {
    sheetNames: GRADE_BAND_CROSS_TABLE_DEFS_.category.sheetNames, // ReportsCode.js
    hasCrossColumn: true,
    crossColLabel: 'Category',
    valueColumns: ['Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)', 'Total Students'],
    blank: function () { return { bandCounts: { belowBasic: 0, basic: 0, proficient: 0, advanced: 0 }, total: 0 }; },
    parseRow: function (vals) {
      return {
        bandCounts: { belowBasic: Number(vals[0]) || 0, basic: Number(vals[1]) || 0, proficient: Number(vals[2]) || 0, advanced: Number(vals[3]) || 0 },
        total: Number(vals[4]) || 0
      };
    },
    accumulate: function (acc, row) {
      acc.bandCounts.belowBasic += row.bandCounts.belowBasic;
      acc.bandCounts.basic += row.bandCounts.basic;
      acc.bandCounts.proficient += row.bandCounts.proficient;
      acc.bandCounts.advanced += row.bandCounts.advanced;
      acc.total += row.total;
    }
  },
  gradebandgender: {
    sheetNames: GRADE_BAND_CROSS_TABLE_DEFS_.gender.sheetNames, // ReportsCode.js
    hasCrossColumn: true,
    crossColLabel: 'Gender',
    valueColumns: ['Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)', 'Total Students'],
    blank: function () { return { bandCounts: { belowBasic: 0, basic: 0, proficient: 0, advanced: 0 }, total: 0 }; },
    parseRow: function (vals) {
      return {
        bandCounts: { belowBasic: Number(vals[0]) || 0, basic: Number(vals[1]) || 0, proficient: Number(vals[2]) || 0, advanced: Number(vals[3]) || 0 },
        total: Number(vals[4]) || 0
      };
    },
    accumulate: function (acc, row) {
      acc.bandCounts.belowBasic += row.bandCounts.belowBasic;
      acc.bandCounts.basic += row.bandCounts.basic;
      acc.bandCounts.proficient += row.bandCounts.proficient;
      acc.bandCounts.advanced += row.bandCounts.advanced;
      acc.total += row.total;
    }
  }
};

/**
 * Shared reader for any consolidated VALUE table (ReportsCode.js,
 * writeConsolidatedValueSheet_) - a plain flat table: row 1 is headers,
 * every row after that is one (Class, Subject[, Cross label], Exam) data
 * point, looked up BY HEADER NAME (never by column position) so the exact
 * column order doesn't matter here.
 *
 * `hasGroupColumn` - true for Cluster mode (a leading "Cluster" column),
 * false for Block mode (no group column at all - it's already the whole
 * Block).
 * `groupValue` - the exact Cluster name to keep (ignored when
 * hasGroupColumn is false).
 *
 * Returns { examName: { subjectName: { classNum: <metric-shaped value> } } }
 * for a plain metric, or one level deeper - { examName: { subjectName: {
 * classNum: { crossLabel: <metric-shaped value> } } } } - when
 * metric.hasCrossColumn is true (gradebandcategory/gradebandgender,
 * above). Returns null if the sheet doesn't exist, or has no data rows
 * yet, so callers can treat that as "no overlay available."
 */
function readConsolidatedTable_(spreadsheet, sheetName, hasGroupColumn, groupValue, metric) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null; // just a header row (or nothing) - no data yet

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0];
  const idx = {};
  headers.forEach(function (h, i) { idx[h] = i; });

  const hasSubjectColumn = metric.hasSubjectColumn !== false; // this file, above - false only for Class Strength (no Subject dimension at all)
  const hasCrossColumn = !!metric.hasCrossColumn; // this file, above - true only for gradebandcategory/gradebandgender
  const targetGroup = hasGroupColumn && groupValue !== null && groupValue !== undefined ? String(groupValue).trim() : null;
  const valueIdx = metric.valueColumns.map(function (name) { return idx[name]; }); // this file, above

  const result = {};
  for (let r = 1; r < lastRow; r++) { // row 2 onward (0-based index 1) - row 1 is the header row
    const row = values[r];
    if (hasGroupColumn) {
      const rowGroup = String(row[idx['Cluster']] || '').trim();
      if (!rowGroup) continue; // blank row below the sheet's own actual data extent
      if (targetGroup !== null && rowGroup !== targetGroup) continue; // not the Cluster we're after
    }
    const classNum = String(row[idx['Class']] || '').trim().replace(/^Class\s+/, ''); // "Class 9" -> "9"
    const crossLabel = hasCrossColumn ? String(row[idx[metric.crossColLabel]] || '').trim() : ''; // this file, above
    // '' placeholder key when this metric has no Subject axis at all
    // (Class Strength) - keeps the return shape's nesting uniform
    // (examName -> subjectKey -> classNum) for every metric.
    const subjName = hasSubjectColumn ? String(row[idx['Subject']] || '').trim() : '';
    const examName = String(row[idx['Exam Name']] || '').trim();
    if (!classNum || (hasSubjectColumn && !subjName) || (hasCrossColumn && !crossLabel) || !examName) continue;

    const vals = valueIdx.map(function (i) { return row[i]; });
    const parsed = metric.parseRow(vals); // this file, above

    if (!result[examName]) result[examName] = {};
    if (!result[examName][subjName]) result[examName][subjName] = {};
    if (!result[examName][subjName][classNum]) result[examName][subjName][classNum] = hasCrossColumn ? {} : metric.blank(); // this file, above
    const target = hasCrossColumn
      ? (result[examName][subjName][classNum][crossLabel] || (result[examName][subjName][classNum][crossLabel] = metric.blank())) // this file, above
      : result[examName][subjName][classNum];
    metric.accumulate(target, parsed); // this file, above
  }
  return result;
}

/** Shared authorization check the endpoint below needs - `schoolCode` is always a REPRESENTATIVE School (one the caller can see) used both to resolve the right Block spreadsheet (getDataSpreadsheetForSchool_, Markscode.gs) and to prove the caller may view at least this much of whatever Cluster/Block it belongs to. */
function requireViewableSchool_(scope, schoolCode) {
  if (!reportableSchoolCodes_(scope).some(function (c) { return normalizeCode_(c) === normalizeCode_(schoolCode); })) { // Markscode.gs; ReportsCode.gs
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
}

/**
 * PUBLIC (google.script.run) endpoint - ONE generic entry point covering
 * every (metric, scope) combination this test tool offers, rather than a
 * separate named function per combination.
 *
 * `metricKey` - 'gradeband', 'subjectavg', 'gradebandcategory', 'gradebandgender', or 'classstrength' (CONSOLIDATED_TABLE_METRICS_, above).
 * `scopeMode` - 'cluster' or 'block' (School scope was dropped from the consolidated tables 2026-09-16 - see ReportsCode.js's own comment).
 * `schoolCode` - a REPRESENTATIVE School the caller can view, in the
 * target Cluster/Block - resolves the right Block spreadsheet and proves
 * authorization.
 * `groupValue` - the exact Cluster name for 'cluster' scope; ignored for
 * 'block' (no group column at all).
 */
function getConsolidatedTableOverlay(email, emailToken, whatsappToken, metricKey, scopeMode, schoolCode, groupValue) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  requireViewableSchool_(scope, schoolCode); // this file, above

  const metric = CONSOLIDATED_TABLE_METRICS_[metricKey]; // this file, above
  if (!metric) throw new Error('Unknown metric: ' + metricKey);
  const sheetName = metric.sheetNames[scopeMode];
  if (!sheetName) throw new Error('Unknown scope: ' + scopeMode);

  const spreadsheet = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  const hasGroupColumn = scopeMode === 'cluster';
  const resolvedGroupValue = scopeMode === 'cluster' ? groupValue : null;
  return readConsolidatedTable_(spreadsheet, sheetName, hasGroupColumn, resolvedGroupValue, metric); // this file, above
}
