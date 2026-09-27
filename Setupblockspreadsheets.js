/**
 * ============================================================
 * ONE-TIME SETUP UTILITY (SetupBlockSpreadsheets.gs)
 * ============================================================
 * NOT part of the ongoing Marks Collection app - paste this in as a
 * temporary file in the SAME Apps Script project as Code.gs/MarksCode.gs
 * (so it can reuse getLocationHierarchy_ to read your Block list), run
 * the functions below from the editor's function
 * dropdown when you're ready to set up a Block, then delete this file
 * once you've finished onboarding all 15 Blocks - it has no role in
 * actually serving the app afterward.
 *
 * Handles ONLY steps 1, 2, 3, and 4 of the migration plan:
 *   1. Creates a new, separate Google Sheet for the Block
 *   2. Adds a "Students" sheet/tab inside it with the correct header row
 *      (matching your existing central Students sheet's columns - edit
 *      STUDENTS_HEADER below first if your actual column set differs)
 *   3. Bulk-imports that Block's students from a district-wide source
 *      sheet (see importStudentsFromSourceSheet below), mapping its
 *      columns onto the Students shape and splitting rows by Block
 *   4. Shares it with any extra accounts listed in EDITOR_EMAILS (the
 *      account that runs this script becomes the owner automatically -
 *      EDITOR_EMAILS is only for OTHER accounts that also need access,
 *      e.g. a Block coordinator who should be able to open the sheet
 *      directly, or your web app's "Execute as" account if that's
 *      different from whoever runs this setup script)
 *
 * Deliberately does NOT do:
 *   5. Adding the row to BlockDataSheets - this is the actual "go live"
 *      switch for a Block, kept as a deliberate manual step so nothing
 *      routes to a new spreadsheet before you've verified it.
 *
 * USAGE:
 *   - One Block at a time: run createBlockDataSpreadsheet('HARDASPURA')
 *     from the editor's function dropdown (edit the function call's
 *     argument first, or run it via a quick temporary wrapper).
 *   - All Blocks at once: run createAllBlockDataSpreadsheets() - reads
 *     every distinct Block name from your central location hierarchy
 *     sheet (Schools's "Block Name" column) and creates one spreadsheet
 *     per Block, skipping any that already exist. Logs a ready-to-copy
 *     Block/Spreadsheet ID table at the end (View > Logs, or Executions)
 *     for you to reference when filling in BlockDataSheets later.
 *   - Safe to re-run: both functions skip a Block if a spreadsheet named
 *     "Marks Data - <Block>" already exists in the setup folder, so
 *     re-running after a partial failure won't create duplicates.
 */

const BLOCK_SETUP_CONFIG = {
  // Edit this if your actual Students sheet's columns differ - this
  // becomes the header row (in this exact order) in every new Block
  // spreadsheet's Students tab. The first 11 columns are what the rest
  // of the app (MarksCode.gs) actually reads by name; the remaining
  // columns are extra source data carried across for reference/records
  // only - the app never looks at them, so their exact names/order don't
  // matter to anything except this import script.
  STUDENTS_HEADER: [
    'Student ID', 'Name', 'School Code', 'Roll Number', 'Class', 'Section', 'Gender', 'Subjects', 'Status', 'Summer/Winter', 'Father Name',
    'UDISE State Code', 'Enrollment ID', 'Mother Name', 'Student DOB', 'Address', 'Management', 'District', 'BPL', 'Social Category'
  ],
  EDITOR_EMAILS: [], // e.g. ['coordinator@example.com'] - leave empty if only the script-runner needs access
  FOLDER_NAME: 'Block Marks Data' // new spreadsheets are filed here in Drive, instead of scattered loose in My Drive
};

/**
 * Creates ONE Block's data spreadsheet. Run this directly from the
 * editor's function dropdown after editing the call below, e.g.:
 *   createBlockDataSpreadsheet('HARDASPURA');
 * Returns { blockName, spreadsheetId, url, created } - created is false
 * if a spreadsheet with this name already existed and was left as-is.
 */
function createBlockDataSpreadsheet(blockName) {
  requireEditorContext_();
  if (!blockName) throw new Error('Pass a Block name, e.g. createBlockDataSpreadsheet("HARDASPURA")');

  const fileName = 'Marks Data - ' + blockName;
  const folder = getOrCreateSetupFolder_();

  // Guard against creating a duplicate if run twice for the same Block.
  const existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) {
    const file = existing.next();
    Logger.log('Already exists for "' + blockName + '": ' + file.getUrl() + ' (id: ' + file.getId() + ') - skipping.');
    return { blockName: blockName, spreadsheetId: file.getId(), url: file.getUrl(), created: false };
  }

  const ss = SpreadsheetApp.create(fileName);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  try { DriveApp.getRootFolder().removeFile(file); } catch (e) {} // SpreadsheetApp.create() drops it in My Drive root by default; file it into the setup folder instead

  const sheet = ss.getSheets()[0];
  sheet.setName('Students');
  sheet.getRange(1, 1, 1, BLOCK_SETUP_CONFIG.STUDENTS_HEADER.length).setValues([BLOCK_SETUP_CONFIG.STUDENTS_HEADER]);
  sheet.setFrozenRows(1);
  // Note: the 12 Marks_Class<N> tabs are NOT created here - the existing
  // getOrCreateMarksSheet_() in MarksCode.gs already creates each one
  // automatically the first time marks are entered for that class, once
  // this spreadsheet is actually routed to via BlockDataSheets.

  BLOCK_SETUP_CONFIG.EDITOR_EMAILS.forEach(email => {
    try { ss.addEditor(email); } catch (e) { Logger.log('Could not add editor ' + email + ': ' + e); }
  });

  Logger.log('Created for "' + blockName + '": ' + ss.getUrl() + ' (id: ' + ss.getId() + ')');
  return { blockName: blockName, spreadsheetId: ss.getId(), url: ss.getUrl(), created: true };
}

/**
 * Batch runner - creates a spreadsheet for EVERY Block found in your
 * central location hierarchy sheet (Schools, "Block Name" column),
 * skipping any that already exist (see the guard in
 * createBlockDataSpreadsheet). Logs a Block/Spreadsheet ID table at the
 * end for you to reference when filling in BlockDataSheets - that step
 * itself is still manual, deliberately.
 */
function createAllBlockDataSpreadsheets() {
  requireEditorContext_();
  // Reads the already-parsed Block -> Cluster -> School tree (Utilities.gs)
  // instead of the Schools sheet's own raw headers directly - decouples
  // this one-time provisioning script from whatever column structure
  // Schools happens to be in (a raw UDISE+ export, as of 2026-08-21).
  const blocks = Object.keys(getLocationHierarchy_()).sort();

  if (!blocks.length) {
    Logger.log('No Block names found in ' + CONFIG.SCHOOLS_SHEET_NAME + ' - nothing to create.');
    return [];
  }

  const results = blocks.map(createBlockDataSpreadsheet);

  const summaryLines = results.map(r => r.blockName + '\t' + r.spreadsheetId + '\t' + (r.created ? 'created' : 'already existed'));
  Logger.log('Block\tSpreadsheet ID\tStatus\n' + summaryLines.join('\n'));
  Logger.log('Copy the Block + Spreadsheet ID columns above into your central BlockDataSheets sheet once each Block is ready to go live (after copying its student rows across and verifying).');
  return results;
}

function getOrCreateSetupFolder_() {
  const iter = DriveApp.getFoldersByName(BLOCK_SETUP_CONFIG.FOLDER_NAME);
  return iter.hasNext() ? iter.next() : DriveApp.createFolder(BLOCK_SETUP_CONFIG.FOLDER_NAME);
}

// ============================================================
// BULK IMPORT FROM DISTRICT-WIDE SOURCE SHEET (step 3 of the migration
// plan - copying each Block's student rows across)
// ============================================================
// Source: a single spreadsheet holding EVERY student in the district in
// one flat sheet (e.g. a UDISE+ export) - SOURCE_CONFIG below. This maps
// its columns onto this project's Students sheet shape and splits rows
// out into each Block's own spreadsheet (created earlier by
// createBlockDataSpreadsheet/createAllBlockDataSpreadsheets), resolving
// each row's Block from its School Code via the SAME location hierarchy
// (getSchoolMeta_/getLocationHierarchy_) the rest of this project
// already uses - so a School Code that's wrong or missing from Schools
// gets caught and logged here too, not just silently mis-filed.

const SOURCE_CONFIG = {
  SPREADSHEET_ID: '1qAGtFmLgGGlnJgkME2jq8j6C3Kn4uSvOINMrfPra0yg',
  SHEET_NAME: 'All Data',
  // Maps SOURCE column header -> this project's Students column name.
  // Every column in the source sheet is now mapped - nothing is dropped.
  COLUMN_MAP: {
    'student_pen': 'Student ID',
    'student_name': 'Name',
    'udise_sch_code': 'School Code',
    'class_id': 'Class',
    'section_id': 'Section',
    'gender': 'Gender',
    'father_name': 'Father Name',
    'udise_state_cd': 'UDISE State Code',
    'enrollment_id': 'Enrollment ID',
    'mother_name': 'Mother Name',
    'student_dob': 'Student DOB',
    'address': 'Address',
    'MGMT': 'Management',
    'DIstrict': 'District',
    'is_bpl_yn': 'BPL',
    'social_cat_id': 'Social Category'
  },
  // Target columns with NO source column mapped to them (Roll Number,
  // Subjects, Summer/Winter) are left blank for you to fill in later,
  // EXCEPT Status, which defaults to "Active" here - without this, every
  // imported student would be invisible in the app, since
  // getActiveStudentsForSchool_ only shows students with Status="Active".
  DEFAULTS: {
    'Status': 'Active'
  }
};

/**
 * Flattens getLocationHierarchy_()'s Block -> Cluster -> [schools] tree
 * into a single { normalizedSchoolCode: blockName } map, built ONCE.
 *
 * This exists because getSchoolMeta_ (used everywhere else in the
 * project) re-walks the ENTIRE tree with a nested loop every time it's
 * called - fine for a single lookup during a live request, but
 * importStudentsFromSourceSheet calls a Block-lookup once PER STUDENT.
 * At 120,000+ students against ~1,800 schools, calling getSchoolMeta_ in
 * that loop means roughly rows x schools comparisons (200+ million) -
 * which is almost certainly what caused the "Exceeded maximum execution
 * time" error, not the sheet reads/writes themselves. Building this map
 * once up front makes each row's lookup O(1) instead.
 */
function buildSchoolToBlockMap_() {
  const tree = getLocationHierarchy_();
  const map = {};
  for (const block in tree) {
    for (const cluster in tree[block]) {
      tree[block][cluster].forEach(s => {
        map[normalizeCode_(s.code)] = block;
      });
    }
  }
  return map;
}

// Known Spreadsheet IDs, from the createAllBlockDataSpreadsheets output.
// Used as the PRIMARY lookup instead of a live Drive folder-name search -
// a folder search can occasionally fail to find a file that genuinely
// exists (e.g. DriveApp.getFoldersByName resolving to an unexpected
// duplicate folder of the same name), whereas an exact Spreadsheet ID
// never breaks. Add a new Block's ID here once its spreadsheet is
// created via createBlockDataSpreadsheet; a Block missing from this map
// falls back to the folder-name search (see findBlockSpreadsheetId_).
const BLOCK_SPREADSHEET_IDS = {
  'BANIKHET': '14WX-oXLPSPKlplMpMCwYleTe10ZEgrn_AB6RPhdNzpE',
  'BHARMOUR': '1BQVVcDI89KU_pvlOESuMeAWXczsBsbYGYFMxkjdnIIg',
  'CHAMBA': '1n2dr5HYuqx2zhBTm8gJMq8nCygU3wdu3c-9_cgrOzx8',
  'CHOWARI': '1hIabi0GYYsAUlPj9WVXrtF0moP9LZ9my5sXXHNcW1pE',
  'GAROLA': '1Cxum2iPzRHZqgzLf6PnH_QjIdx5FgwizDDbrD84si2o',
  'GEHRA': '1MXaMJZOpSbgZ_Nb5ZypwUa3rqX57_4_Se8jZj-jCbmg',
  'HARDASPURA': '1QG2-Y0FYbLOuSk1m0LG7IA2JlUFAZyRkQvtpLfWYj8M',
  'KALHEL': '1PvPnYAkjxS_vbo9Q6exSEyvvYGa7G49UuyYUn23YsHA',
  'KIANI': '1K3NxFAI8z59BaQJ1cexeXkCUQUMKCoGLxEjWGspwghE',
  'MEHLA': '1HmupmxW7BFmUxGI89H11PxAqvcnS9FJl77ORfUEhkUo',
  'PANGI': '1QXDu55sQs1ybX3MZbeMYZp4gpea1CidXZQc1Fw4gAi0',
  'SALOONI': '1RG-acCavuWPvXGzjEl1F_LnatcCoQPAdoe9nWE39zCo',
  'SIHUNTA': '1EK4RNhFuhnhdcjw9S4_77U3unhP6JlAs9OlWR3ZASjk',
  'SUNDLA': '1lTKlXJ3tJBqrEgiJgJtKt41eylg9f_-ZfA5aqxyhtFQ',
  'TISSA': '17P2naoZy3iSICxdRBPG9ZX9pVeASZBmZQ2JSjACUvQY'
};

/**
 * Resolves a Block's spreadsheet ID: checks BLOCK_SPREADSHEET_IDS first
 * (exact and never breaks), falling back to a name search in the setup
 * Drive folder only for a Block not yet listed there (e.g. one you
 * create later and forget to add above). Returns null if neither finds
 * anything.
 */
function findBlockSpreadsheetId_(block) {
  const known = BLOCK_SPREADSHEET_IDS[block.trim().toUpperCase()];
  if (known) return known;

  const fileName = 'Marks Data - ' + block;
  const folder = getOrCreateSetupFolder_();
  const fileIter = folder.getFilesByName(fileName);
  if (fileIter.hasNext()) return fileIter.next().getId();

  return null;
}

/**
 * Reads the ENTIRE source sheet once, maps its columns onto this
 * project's Students shape, resolves each row's Block from its School
 * Code, and writes each Block's rows into that Block's own spreadsheet's
 * Students tab.
 *
 * OVERWRITES that Block's existing Students rows below the header (not
 * an append) - so re-running this for a Block replaces its student list
 * with a fresh copy from the source, rather than duplicating rows. If
 * you want append-instead-of-replace behavior later, remove the
 * clearContent() call below and change the write range's starting row
 * to sheet.getLastRow() + 1.
 *
 * blockFilter (optional): pass a single Block name (e.g. "HARDASPURA")
 * to import ONLY that Block - still worth doing to keep each run's
 * write work small, even though the Block-resolution slowdown that
 * caused the timeout is now fixed. Omit it to import every Block in one
 * run - now O(rows + schools) instead of O(rows x schools), so this
 * should comfortably finish for 120,000+ students in a single run.
 *
 * REQUIRES every Block's spreadsheet to already exist (via
 * createBlockDataSpreadsheet/createAllBlockDataSpreadsheets) - a Block
 * with no spreadsheet yet is skipped and logged, not created on the fly,
 * so you always know exactly which spreadsheet each import went into.
 */
function importStudentsFromSourceSheet(blockFilter) {
  requireEditorContext_();
  const sourceSheet = SpreadsheetApp.openById(SOURCE_CONFIG.SPREADSHEET_ID).getSheetByName(SOURCE_CONFIG.SHEET_NAME);
  if (!sourceSheet) throw new Error('Sheet not found: "' + SOURCE_CONFIG.SHEET_NAME + '" in the source spreadsheet.');

  const values = sourceSheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const srcIdx = {};
  Object.keys(SOURCE_CONFIG.COLUMN_MAP).forEach(srcCol => {
    const i = headers.indexOf(srcCol);
    if (i === -1) throw new Error('Source column not found: "' + srcCol + '". Headers found: ' + headers.join(' | '));
    srcIdx[srcCol] = i;
  });

  const targetHeader = BLOCK_SETUP_CONFIG.STUDENTS_HEADER;
  // For each target column, which source column (if any) feeds it -
  // null means "no source column maps here", filled from DEFAULTS or
  // left blank instead.
  const targetColSource = targetHeader.map(col => {
    return Object.keys(SOURCE_CONFIG.COLUMN_MAP).find(k => SOURCE_CONFIG.COLUMN_MAP[k] === col) || null;
  });

  const schoolToBlock = buildSchoolToBlockMap_(); // built ONCE - see comment above

  // Group mapped rows by Block, skipping any row whose School Code
  // doesn't resolve to a known Block at all (logged, not silently
  // dropped) - e.g. a typo'd or de-listed School Code in the source data
  // that isn't present in your central location hierarchy (Schools).
  const rowsByBlock = {};
  const unresolvedSchoolCodes = new Set();
  let totalRows = 0, skippedRows = 0, filteredOutRows = 0;

  values.slice(1).forEach(r => {
    const schoolCode = String(r[srcIdx['udise_sch_code']] || '').trim();
    if (!schoolCode) { skippedRows++; return; }
    const block = schoolToBlock[normalizeCode_(schoolCode)];
    if (!block) { unresolvedSchoolCodes.add(schoolCode); skippedRows++; return; }
    if (blockFilter && block.trim().toLowerCase() !== String(blockFilter).trim().toLowerCase()) { filteredOutRows++; return; }

    const targetRow = targetColSource.map((srcCol, i) => {
      if (srcCol) return r[srcIdx[srcCol]];
      const defaultVal = SOURCE_CONFIG.DEFAULTS[targetHeader[i]];
      return defaultVal !== undefined ? defaultVal : '';
    });

    if (!rowsByBlock[block]) rowsByBlock[block] = [];
    rowsByBlock[block].push(targetRow);
    totalRows++;
  });

  if (unresolvedSchoolCodes.size) {
    Logger.log('WARNING: ' + unresolvedSchoolCodes.size + ' distinct School Code(s) in the source sheet did not resolve to any Block via ' + CONFIG.SCHOOLS_SHEET_NAME + ' (checked district-wide, not just this Block) - their students were skipped: ' +
      Array.from(unresolvedSchoolCodes).slice(0, 30).join(', ') + (unresolvedSchoolCodes.size > 30 ? ' ...(truncated, see full list by checking Schools coverage against the source sheet)' : ''));
  }

  const results = [];
  Object.keys(rowsByBlock).forEach(block => {
    const spreadsheetId = findBlockSpreadsheetId_(block);
    if (!spreadsheetId) {
      Logger.log('SKIPPED "' + block + '" (' + rowsByBlock[block].length + ' students ready to import) - no spreadsheet found for this Block (not in BLOCK_SPREADSHEET_IDS, and no file named "Marks Data - ' + block + '" found in the setup folder either). Run createBlockDataSpreadsheet("' + block + '") first, or add its ID to BLOCK_SPREADSHEET_IDS if it already exists, then re-run this import.');
      results.push({ block: block, imported: 0, error: 'spreadsheet not found' });
      return;
    }
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('Students');
    if (!sheet) throw new Error('"Students" tab not found in the spreadsheet for Block "' + block + '".');

    // Re-write the header row to match the CURRENT targetHeader every
    // time, not just when the sheet is first created - this Block's
    // spreadsheet may have been created earlier, before some columns
    // (e.g. UDISE State Code, Mother Name, etc.) were added to
    // STUDENTS_HEADER, so this keeps it in sync automatically rather
    // than requiring you to manually patch already-created spreadsheets.
    sheet.getRange(1, 1, 1, targetHeader.length).setValues([targetHeader]);
    sheet.setFrozenRows(1);

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();

    const rows = rowsByBlock[block];
    sheet.getRange(2, 1, rows.length, targetHeader.length).setValues(rows);
    Logger.log('Imported ' + rows.length + ' students into Block "' + block + '" (' + ss.getUrl() + ').');
    results.push({ block: block, imported: rows.length, url: ss.getUrl() });
  });

  Logger.log('Done. Total source rows: ' + (values.length - 1) + ', imported: ' + totalRows +
    ', skipped (blank/unresolved School Code, district-wide): ' + skippedRows +
    (blockFilter ? ', filtered out (belongs to a different Block than "' + blockFilter + '"): ' + filteredOutRows : '') + '.');
  return results;
}