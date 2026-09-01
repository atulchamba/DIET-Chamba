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

function importBanikhet()  { importStudentsFromSourceSheet('BANIKHET'); }
function importBharmour()  { importStudentsFromSourceSheet('BHARMOUR'); }
function importChamba()    { importStudentsFromSourceSheet('CHAMBA'); }
function importChowari()   { importStudentsFromSourceSheet('CHOWARI'); }
function importGarola()    { importStudentsFromSourceSheet('GAROLA'); }
function importGehra()     { importStudentsFromSourceSheet('GEHRA'); }
function importHardaspura(){ importStudentsFromSourceSheet('HARDASPURA'); }
function importKalhel()    { importStudentsFromSourceSheet('KALHEL'); }
function importKiani()     { importStudentsFromSourceSheet('KIANI'); }
function importMehla()     { importStudentsFromSourceSheet('MEHLA'); }
function importPangi()     { importStudentsFromSourceSheet('PANGI'); }
function importSalooni()   { importStudentsFromSourceSheet('SALOONI'); }
function importSihunta()   { importStudentsFromSourceSheet('SIHUNTA'); }
function importSundla()    { importStudentsFromSourceSheet('SUNDLA'); }
function importTissa()     { importStudentsFromSourceSheet('TISSA'); }

/**
 * Runs all 15 Block imports back-to-back in a single execution. Logs
 * progress after each Block so if it DOES time out partway through, you
 * can see from View > Logs exactly which Blocks finished and just run
 * the remaining individual functions above for the rest - already-
 * imported Blocks are unaffected by re-running (each call only touches
 * its own Block's spreadsheet).
 */
function runAllBlockImports() {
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