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
