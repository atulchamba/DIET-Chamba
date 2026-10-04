/**
 * ============================================================
 * WHY IS A BLOCK'S SPREADSHEET SLOW? (FormulaDiagnostics.js) - 2026-10-04
 * ============================================================
 * BANIKHET keeps failing with "Service timed out: Spreadsheets" - first in the script-built consolidated tables, now in the formula-table
 * rollout - although it is mid-sized (90 schools, ~20,000 Marks rows) and bigger Blocks went through. These read-only diagnostics measure each
 * Block's data spreadsheet so BANIKHET can be compared with the Blocks that work:
 *   - how many sheets, how many cells they reserve in total (Google's limit is 10 million per spreadsheet), the biggest sheets,
 *   - conditional-format rules and protected ranges per sheet (both slow every write down),
 *   - how long it takes to open the file and to create, fill (2,000 cells) and delete a scratch sheet - the kind of operation that times out.
 * The scratch sheet is named zz_diag_tmp and is deleted straight away; nothing else is changed.
 *
 *   diagnoseBanikhetSpreadsheet()      - this file; one Block in detail
 *   diagnoseChambaSpreadsheet()        - this file; a Block that works, for comparison
 *   diagnoseAllBlockSpreadsheets()     - this file; one summary line per Block (slowest first)
 * ============================================================
 */

function diagnoseBlockSpreadsheet_(block, detailed) {
  const result = { block: block, ok: false };
  const t0 = Date.now();
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  result.openMs = Date.now() - t0;
  const sheets = ss.getSheets();
  result.sheetCount = sheets.length;
  const rows = [];
  let totalCells = 0, totalCf = 0;
  sheets.forEach(function (sh) {
    const cells = sh.getMaxRows() * sh.getMaxColumns();
    totalCells += cells;
    let cf = 0; try { cf = sh.getConditionalFormatRules().length; } catch (e) {}
    totalCf += cf;
    rows.push({ name: sh.getName(), maxRows: sh.getMaxRows(), maxCols: sh.getMaxColumns(), lastRow: sh.getLastRow(), cells: cells, cf: cf, hidden: sh.isSheetHidden() });
  });
  rows.sort(function (a, b) { return b.cells - a.cells; });
  result.totalCells = totalCells; result.totalCf = totalCf; result.rows = rows;

  // protections are slow to enumerate, so only count them on the 8 biggest sheets
  let prot = 0;
  rows.slice(0, 8).forEach(function (r) { try { prot += ss.getSheetByName(r.name).getProtections(SpreadsheetApp.ProtectionType.RANGE).length; } catch (e) {} });
  result.protections = prot;

  // latency of the kind of operation that times out: create a scratch sheet, write 2,000 cells, delete it
  const t1 = Date.now();
  let tmp = null;
  try {
    tmp = ss.getSheetByName('zz_diag_tmp') || ss.insertSheet('zz_diag_tmp');
    result.insertMs = Date.now() - t1;
    const vals = [];
    for (let r = 0; r < 200; r++) { const row = []; for (let c = 0; c < 10; c++) row.push(r * 10 + c); vals.push(row); }
    const t2 = Date.now();
    tmp.getRange(1, 1, 200, 10).setValues(vals);
    SpreadsheetApp.flush();
    result.writeMs = Date.now() - t2;
    const t3 = Date.now();
    ss.deleteSheet(tmp); tmp = null;
    result.deleteMs = Date.now() - t3;
    result.ok = true;
  } catch (e) {
    result.error = String(e);
    try { if (tmp) ss.deleteSheet(tmp); } catch (e2) {}
  }
  if (detailed) {
    Logger.log('[DIAG ' + block + '] spreadsheet id ' + ss.getId() + ' - ' + result.sheetCount + ' sheet(s), ' + totalCells + ' cells reserved (limit 10,000,000), ' + totalCf + ' conditional-format rule(s), ' + prot + ' protected range(s) on the 8 biggest sheets.');
    rows.slice(0, 12).forEach(function (r) {
      Logger.log('[DIAG ' + block + ']   ' + r.name + (r.hidden ? ' (hidden)' : '') + ': ' + r.maxRows + ' rows x ' + r.maxCols + ' cols reserved (' + r.cells + ' cells), data to row ' + r.lastRow + ', ' + r.cf + ' conditional rule(s).');
    });
    Logger.log('[DIAG ' + block + '] timings: open ' + result.openMs + ' ms; create scratch sheet ' + (result.insertMs !== undefined ? result.insertMs + ' ms' : 'FAILED') + '; write 2,000 cells ' + (result.writeMs !== undefined ? result.writeMs + ' ms' : 'FAILED') + '; delete ' + (result.deleteMs !== undefined ? result.deleteMs + ' ms' : 'FAILED') + (result.error ? ' - ERROR ' + result.error : '') + '.');
  }
  return result;
}

function diagnoseBanikhetSpreadsheet() { requireEditorContext_(); diagnoseBlockSpreadsheet_('BANIKHET', true); }
function diagnoseChambaSpreadsheet()   { requireEditorContext_(); diagnoseBlockSpreadsheet_('CHAMBA', true); }

function diagnoseAllBlockSpreadsheets() {
  requireEditorContext_();
  const start = Date.now();
  const results = [];
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.js
    if (Date.now() - start > 4.2 * 60 * 1000) { Logger.log('[DIAG] time budget reached before ' + DUMMY_MARKS_BLOCKS_[i] + ' - run again to see the rest.'); break; }
    try { results.push(diagnoseBlockSpreadsheet_(DUMMY_MARKS_BLOCKS_[i], false)); }
    catch (e) { results.push({ block: DUMMY_MARKS_BLOCKS_[i], ok: false, error: String(e) }); }
  }
  results.sort(function (a, b) { return ((b.insertMs || 0) + (b.writeMs || 0) + (b.deleteMs || 0)) - ((a.insertMs || 0) + (a.writeMs || 0) + (a.deleteMs || 0)); });
  results.forEach(function (r) {
    Logger.log('[DIAG] ' + r.block + ': ' + (r.sheetCount !== undefined ? r.sheetCount + ' sheets, ' + r.totalCells + ' cells, ' + r.totalCf + ' cond. rules, ' + r.protections + ' protections; open ' + r.openMs + ' ms, create ' + r.insertMs + ' ms, write ' + r.writeMs + ' ms, delete ' + r.deleteMs + ' ms' : 'could not read') + (r.error ? ' - ERROR ' + r.error : ''));
  });
}

/**
 * Looks inside one sheet of a Block's spreadsheet: reserved size, how many cells hold data and how many hold FORMULAS, and the first few formulas
 * (with the sheets they reference). A sheet full of formulas that read the Marks sheets makes every column insert there slow (the spreadsheet
 * must re-point and recalculate them all). Read-only.
 */
function inspectSheetFormulas_(block, sheetName) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const sh = ss.getSheetByName(sheetName);
  if (!sh) { Logger.log('[INSPECT ' + block + '] no sheet named "' + sheetName + '".'); return; }
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  Logger.log('[INSPECT ' + block + '] "' + sheetName + '": ' + sh.getMaxRows() + ' x ' + sh.getMaxColumns() + ' reserved, data in ' + lastRow + ' x ' + lastCol + '.');
  if (lastRow < 1 || lastCol < 1) return;
  Logger.log('[INSPECT ' + block + '] header row: ' + JSON.stringify(sh.getRange(1, 1, 1, Math.min(lastCol, 40)).getValues()[0]));
  const rowsPerChunk = 2000;
  let formulaCells = 0, valueCells = 0;
  const refs = {}, samples = [];
  for (let r = 1; r <= lastRow; r += rowsPerChunk) {
    const n = Math.min(rowsPerChunk, lastRow - r + 1);
    const fs = sh.getRange(r, 1, n, lastCol).getFormulas();
    const vs = sh.getRange(r, 1, n, lastCol).getValues();
    for (let i = 0; i < n; i++) for (let j = 0; j < lastCol; j++) {
      if (fs[i][j]) {
        formulaCells++;
        if (samples.length < 6) samples.push('R' + (r + i) + 'C' + (j + 1) + ': ' + fs[i][j].slice(0, 160));
        (fs[i][j].match(/'?[A-Za-z_][A-Za-z0-9_ ]*'?!/g) || []).forEach(function (m) { refs[m.replace(/'/g, '').replace(/!$/, '')] = (refs[m.replace(/'/g, '').replace(/!$/, '')] || 0) + 1; });
      } else if (vs[i][j] !== '' && vs[i][j] !== null) valueCells++;
    }
  }
  Logger.log('[INSPECT ' + block + '] "' + sheetName + '": ' + formulaCells + ' formula cell(s), ' + valueCells + ' plain value cell(s).');
  const refList = Object.keys(refs).sort(function (a, b) { return refs[b] - refs[a]; }).slice(0, 10);
  if (refList.length) Logger.log('[INSPECT ' + block + '] sheets referenced by those formulas: ' + refList.map(function (k) { return k + ' (' + refs[k] + ')'; }).join(', '));
  samples.forEach(function (s) { Logger.log('[INSPECT ' + block + ']   ' + s); });
}

function diagnoseBanikhetCopyValues() { requireEditorContext_(); inspectSheetFormulas_('BANIKHET', 'CopyValues'); }

/** For every sheet of BANIKHET: how many formula cells it holds (skips the huge ones' details). Read-only; stops at ~4 minutes. */
function diagnoseBanikhetFormulaCounts() {
  requireEditorContext_();
  const ss = formulaTableBlockSpreadsheet_('BANIKHET'); // FormulaTables.js
  const start = Date.now();
  ss.getSheets().forEach(function (sh) {
    if (Date.now() - start > 4 * 60 * 1000) { Logger.log('[FORMULAS] time budget reached at "' + sh.getName() + '" - the rest were not counted.'); return; }
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 1 || lastCol < 1) { Logger.log('[FORMULAS] "' + sh.getName() + '": empty.'); return; }
    let count = 0;
    for (let r = 1; r <= lastRow; r += 3000) {
      const fs = sh.getRange(r, 1, Math.min(3000, lastRow - r + 1), lastCol).getFormulas();
      fs.forEach(function (row) { row.forEach(function (f) { if (f) count++; }); });
    }
    Logger.log('[FORMULAS] "' + sh.getName() + '": ' + count + ' formula cell(s) in ' + lastRow + ' x ' + lastCol + '.');
  });
}

/** Lists every trigger of this project (function, event type, source) - to see what is running in the background. Read-only. */
function showAllProjectTriggers() {
  requireEditorContext_();
  const ts = ScriptApp.getProjectTriggers();
  Logger.log('[TRIGGERS] ' + ts.length + ' trigger(s) in this project.');
  ts.forEach(function (t) {
    Logger.log('[TRIGGERS]   ' + t.getHandlerFunction() + ' - ' + t.getEventType() + ' - ' + t.getTriggerSource());
  });
}

/**
 * Counts formula cells per sheet in a Block's spreadsheet and flags the VOLATILE ones (INDIRECT, OFFSET, NOW, TODAY, RAND, IMPORTRANGE, ...), which
 * recalculate on every edit anywhere in the file. Read-only; stops at ~4 minutes.
 */
function diagnoseFormulaCountsForBlock_(block) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const start = Date.now();
  const volatileRe = /\b(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|IMPORTRANGE|IMPORTDATA|IMPORTXML|IMPORTHTML|GOOGLEFINANCE)\s*\(/gi;
  let totalFormulas = 0, totalVolatile = 0;
  ss.getSheets().forEach(function (sh) {
    if (Date.now() - start > 4 * 60 * 1000) { Logger.log('[FORMULAS ' + block + '] time budget reached at "' + sh.getName() + '" - the rest were not counted.'); return; }
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 1 || lastCol < 1) return;
    let count = 0, vol = 0, sample = '';
    for (let r = 1; r <= lastRow; r += 3000) {
      const fs = sh.getRange(r, 1, Math.min(3000, lastRow - r + 1), lastCol).getFormulas();
      fs.forEach(function (row) { row.forEach(function (f) {
        if (!f) return;
        count++;
        if (volatileRe.test(f)) { vol++; if (!sample) sample = f.slice(0, 140); }
        volatileRe.lastIndex = 0;
      }); });
    }
    totalFormulas += count; totalVolatile += vol;
    if (count) Logger.log('[FORMULAS ' + block + '] "' + sh.getName() + '": ' + count + ' formula cell(s)' + (vol ? ', ' + vol + ' VOLATILE/import (e.g. ' + sample + ')' : '') + ' in ' + lastRow + ' x ' + lastCol + '.');
  });
  Logger.log('[FORMULAS ' + block + '] TOTAL: ' + totalFormulas + ' formula cell(s), ' + totalVolatile + ' volatile/import.');
}
function diagnoseFormulaCountsBanikhet() { requireEditorContext_(); diagnoseFormulaCountsForBlock_('BANIKHET'); }
function diagnoseFormulaCountsChamba()   { requireEditorContext_(); diagnoseFormulaCountsForBlock_('CHAMBA'); }
function diagnoseFormulaCountsKiani()    { requireEditorContext_(); diagnoseFormulaCountsForBlock_('KIANI'); }

/**
 * Why are structural changes (insert column, write a formula) slow in this sheet? Measures, for one real sheet and for a scratch sheet of the same
 * size in the SAME spreadsheet: (1) what the real sheet contains that slows edits down - data-validation rules, distinct number formats and
 * background colours (fragmentation), banded ranges, filters; (2) how long a column insert takes at the far END of the real sheet (nothing shifts),
 * near the START (everything shifts), and in the scratch sheet. Every test column is deleted again straight away; nothing else is changed.
 */
function diagnoseStructureSpeed_(block, sheetName) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const sh = ss.getSheetByName(sheetName);
  if (!sh) { Logger.log('[STRUCTURE ' + block + '] no sheet "' + sheetName + '".'); return; }
  const tag = '[STRUCTURE ' + block + ' ' + sheetName + '] ';
  const rows = Math.max(1, sh.getLastRow()), cols = Math.max(1, sh.getLastColumn());
  const rng = sh.getRange(1, 1, rows, cols);
  let t = Date.now();
  const dv = rng.getDataValidations(); let dvCount = 0; const dvKinds = {};
  dv.forEach(function (r) { r.forEach(function (d) { if (d) { dvCount++; dvKinds[String(d.getCriteriaType()) + ':' + JSON.stringify(d.getCriteriaValues()).slice(0, 60)] = 1; } }); });
  Logger.log(tag + rows + ' x ' + cols + ': ' + dvCount + ' cell(s) with data validation (' + Object.keys(dvKinds).length + ' distinct rule(s)) [read ' + (Date.now() - t) + ' ms].');
  t = Date.now();
  const distinct = function (grid) { const s = {}; grid.forEach(function (r) { r.forEach(function (v) { s[v] = 1; }); }); return Object.keys(s).length; };
  Logger.log(tag + 'distinct number formats ' + distinct(rng.getNumberFormats()) + ', background colours ' + distinct(rng.getBackgrounds()) + ', font weights ' + distinct(rng.getFontWeights()) + ', text colours ' + distinct(rng.getFontColors()) + ' [read ' + (Date.now() - t) + ' ms].');
  let bandings = 0, hasFilter = false; try { bandings = sh.getBandings().length; hasFilter = !!sh.getFilter(); } catch (e) {}
  Logger.log(tag + 'banded ranges ' + bandings + ', filter ' + hasFilter + ', named ranges in the file ' + ss.getNamedRanges().length + '.');

  const timeOp = function (label, fn) { const t0 = Date.now(); try { fn(); Logger.log(tag + label + ': ' + (Date.now() - t0) + ' ms.'); } catch (e) { Logger.log(tag + label + ': FAILED after ' + (Date.now() - t0) + ' ms - ' + e); } };
  // real sheet: a column at the very END (nothing shifts), then one near the START (everything shifts); each deleted again at once
  timeOp('insert a blank column at the END of the real sheet', function () { sh.insertColumnsAfter(sh.getMaxColumns(), 1); });
  timeOp('delete it again', function () { sh.deleteColumn(sh.getMaxColumns()); });
  timeOp('insert a blank column near the START of the real sheet', function () { sh.insertColumnsAfter(1, 1); });
  timeOp('delete it again', function () { sh.deleteColumn(2); });
  // scratch sheet of the same shape, plain values
  const tmp = ss.getSheetByName('zz_diag_tmp2') || ss.insertSheet('zz_diag_tmp2');
  try {
    const vals = []; for (let r = 0; r < Math.min(rows, 1500); r++) { const row = []; for (let c = 0; c < cols; c++) row.push(r + c); vals.push(row); }
    if (tmp.getMaxColumns() < cols) tmp.insertColumnsAfter(tmp.getMaxColumns(), cols - tmp.getMaxColumns());
    if (tmp.getMaxRows() < vals.length) tmp.insertRowsAfter(tmp.getMaxRows(), vals.length - tmp.getMaxRows());
    tmp.getRange(1, 1, vals.length, cols).setValues(vals);
    SpreadsheetApp.flush();
    timeOp('same-size SCRATCH sheet: insert a column near the START', function () { tmp.insertColumnsAfter(1, 1); });
  } finally { ss.deleteSheet(tmp); }
}
function diagnoseStructureSpeedBanikhetPP2() { requireEditorContext_(); diagnoseStructureSpeed_('BANIKHET', 'Marks_ClassPP2'); }
function diagnoseStructureSpeedChambaPP2()   { requireEditorContext_(); diagnoseStructureSpeed_('CHAMBA', 'Marks_ClassPP2'); }

function diagnoseBanikhetGenderByClusterFormula() { requireEditorContext_(); inspectSheetFormulas_('BANIKHET', 'GradeBandGenderByCluster'); }

/**
 * Why does the formula-table builder see no Grade columns / no rows in a Block? For a few Marks sheets: the header texts (are the Grade headers
 * showing "<Subject> - Grade" or an error / blank?), the formula in the first Grade header and what its first result cell shows, how many Marks rows
 * have a Cluster, and how many have an Exam ID that is an ACTIVE exam. Read-only.
 */
function diagnoseGradeColumnsForBlock_(block, classes) {
  const ss = formulaTableBlockSpreadsheet_(block); // FormulaTables.js
  const examName = examNameById_(getActiveExams()); // ReportsCode.js / Markscode.js
  Logger.log('[GRADECOLS ' + block + '] active exam ids: ' + Object.keys(examName).join(', '));
  classes.forEach(function (c) {
    const sh = ss.getSheetByName(marksSheetName_(c)); // Markscode.js
    const tag = '[GRADECOLS ' + block + ' ' + c + '] ';
    if (!sh) { Logger.log(tag + 'no sheet.'); return; }
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    const hv = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const hf = sh.getRange(1, 1, 1, lastCol).getFormulas()[0];
    const gradeNamed = hv.filter(function (h) { return isGradeColName_(h); }).length; // Markscode.js
    const formulaCols = hf.map(function (f, i) { return f ? i : -1; }).filter(function (i) { return i >= 0; });
    Logger.log(tag + lastRow + ' x ' + lastCol + '; headers that read "<x> - Grade": ' + gradeNamed + '; header cells holding a formula: ' + formulaCols.length + '.');
    Logger.log(tag + 'headers: ' + JSON.stringify(hv.slice(0, 40)));
    if (formulaCols.length) {
      const i = formulaCols[0];
      Logger.log(tag + 'first formula header is column ' + (i + 1) + ' showing ' + JSON.stringify(hv[i]) + ': ' + hf[i].slice(0, 150));
      const below = lastRow >= 3 ? sh.getRange(2, i + 1, 3, 1).getValues().map(function (r) { return r[0]; }) : [];
      Logger.log(tag + 'cells under it (rows 2-4): ' + JSON.stringify(below));
    }
    const iCl = hv.indexOf('Cluster'), iEx = hv.indexOf('Exam ID');
    if (iCl !== -1 && iEx !== -1 && lastRow >= 2) {
      const cl = sh.getRange(2, iCl + 1, lastRow - 1, 1).getValues(), ex = sh.getRange(2, iEx + 1, lastRow - 1, 1).getValues();
      let withCluster = 0, activeExam = 0, both = 0;
      for (let r = 0; r < cl.length; r++) {
        const hasC = String(cl[r][0] || '').trim() !== '', hasE = !!examName[String(ex[r][0] || '').trim()];
        if (hasC) withCluster++; if (hasE) activeExam++; if (hasC && hasE) both++;
      }
      Logger.log(tag + (lastRow - 1) + ' row(s): ' + withCluster + ' with a Cluster, ' + activeExam + ' with an active Exam ID, ' + both + ' with both.');
    }
  });
}
function diagnoseGradeColumnsBanikhet() { requireEditorContext_(); diagnoseGradeColumnsForBlock_('BANIKHET', ['PP2', '5', '11']); }
function diagnoseGradeColumnsChamba()   { requireEditorContext_(); diagnoseGradeColumnsForBlock_('CHAMBA', ['5']); }
