/**
 * ============================================================
 * PER-BLOCK IMPORT RUNNER (RunImportsPerBlock.gs)
 * ============================================================
 * Temporary helper - paste into the SAME Apps Script project as
 * SetupBlockSpreadsheets.gs (which defines importStudentsFromSourceSheet),
 * use to run the import in safe, smaller batches instead of one call
 * covering all 120,000+ students at once. Delete once the migration is
 * done - it has no role in serving the app afterward.
 *
 * USAGE - pick ONE of these two ways to run it:
 *
 * A) One Block at a time (safest, easiest to watch progress/logs for
 *    each Block individually): select a single function below from the
 *    editor's function dropdown (e.g. importBanikhet) and run it.
 *
 * B) All 15 in one script execution via runAllBlockImports() - still
 *    calls importStudentsFromSourceSheet() once PER Block (so each
 *    Block's write is still its own small operation), but chains all 15
 *    calls in a single run/single execution-time budget. If your
 *    account's execution time limit is tight, prefer running the
 *    individual functions in (A) instead, spread across multiple runs.
 */

function importBanikhet()  { requireEditorContext_(); importStudentsFromSourceSheet('BANIKHET'); }
function importBharmour()  { requireEditorContext_(); importStudentsFromSourceSheet('BHARMOUR'); }
function importChamba()    { requireEditorContext_(); importStudentsFromSourceSheet('CHAMBA'); }
function importChowari()   { requireEditorContext_(); importStudentsFromSourceSheet('CHOWARI'); }
function importGarola()    { requireEditorContext_(); importStudentsFromSourceSheet('GAROLA'); }
function importGehra()     { requireEditorContext_(); importStudentsFromSourceSheet('GEHRA'); }
function importHardaspura(){ requireEditorContext_(); importStudentsFromSourceSheet('HARDASPURA'); }
function importKalhel()    { requireEditorContext_(); importStudentsFromSourceSheet('KALHEL'); }
function importKiani()     { requireEditorContext_(); importStudentsFromSourceSheet('KIANI'); }
function importMehla()     { requireEditorContext_(); importStudentsFromSourceSheet('MEHLA'); }
function importPangi()     { requireEditorContext_(); importStudentsFromSourceSheet('PANGI'); }
function importSalooni()   { requireEditorContext_(); importStudentsFromSourceSheet('SALOONI'); }
function importSihunta()   { requireEditorContext_(); importStudentsFromSourceSheet('SIHUNTA'); }
function importSundla()    { requireEditorContext_(); importStudentsFromSourceSheet('SUNDLA'); }
function importTissa()     { requireEditorContext_(); importStudentsFromSourceSheet('TISSA'); }

/**
 * Runs all 15 Block imports back-to-back in a single execution. Logs
 * progress after each Block so if it DOES time out partway through, you
 * can see from View > Logs exactly which Blocks finished and just run
 * the remaining individual functions above for the rest - already-
 * imported Blocks are unaffected by re-running (each call only touches
 * its own Block's spreadsheet).
 */
function runAllBlockImports() {
  requireEditorContext_();
  const blocks = [
    'BANIKHET', 'BHARMOUR', 'CHAMBA', 'CHOWARI', 'GAROLA', 'GEHRA', 'HARDASPURA',
    'KALHEL', 'KIANI', 'MEHLA', 'PANGI', 'SALOONI', 'SIHUNTA', 'SUNDLA', 'TISSA'
  ];
  blocks.forEach(block => {
    Logger.log('--- Importing ' + block + ' ---');
    importStudentsFromSourceSheet(block);
  });
  Logger.log('All 15 Block imports complete.');
}