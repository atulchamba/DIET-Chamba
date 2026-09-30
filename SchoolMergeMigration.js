/**
 * ============================================================
 * ONE-TIME SCHOOL MERGE MIGRATION (SchoolMergeMigration.gs) - 2026-09-30
 * ============================================================
 * ~268 Government schools were merged, one-to-one, into a nearby school and
 * no longer exist. The "MergedSchools" sheet (central spreadsheet, columns
 * "Old Code" | "New Code" - see readMergedSchoolsSheet_, Utilities.gs) lists
 * them. Same disposable-file convention as DataMigrations.gs: run by hand
 * from the editor, then forget about it. Nothing here runs unless you run it.
 *
 * ORDER (each PREVIEW is read-only - run it first, read the log, then APPLY):
 *   1. previewSchoolMergeMappings()          - checks the MergedSchools sheet itself.
 *   2. previewSchoolMerge<Block>()           - per Block: what would change.
 *      applySchoolMerge<Block>()             - per Block: Students + Marks_Class<N> +
 *                                              MarksRollup rows re-pointed to the new school.
 *   3. previewSchoolMergeResponders()        - Responders (teachers/principals) roster.
 *      applySchoolMergeResponders()
 *   3b. previewSchoolMergeSchoolsSheet()    - Schools sheet: adds the merged classes, moves each receiving
 *      applySchoolMergeSchoolsSheet()        school to the right Category and re-derives its Designations.
 *   4. activateMergedSchoolsFilter()         - ONLY after 2 and 3: hides the closed schools
 *                                              from pickers, reports, rollups, registration.
 *      (deactivateMergedSchoolsFilter() undoes just this step.)
 *   5. deleteOldDistrictRollupRows()         - ReportsTableBuilders.gs - now also drops the
 *                                              closed schools' DistrictAverageRollup rows.
 *   6. Rebuild: resetMarksRollupBackfill()+startMarksRollupBackfill(), wait, then
 *      resetDistrictRollupBackfill()+startDistrictRollupBackfill(), plus the
 *      per-Block consolidated tables (buildAllConsolidatedTables<Block>()).
 *
 * WHAT MOVES: a closed school's student keeps their Student ID and every
 * mark already entered (dummy marks included) - only the school fields on
 * their rows are rewritten (School Code, School Name, Block, Cluster, and a
 * Roll Number when it would clash with one already in the receiving school
 * for that Class + Section). A merge whose receiving school is in a
 * DIFFERENT Block is only reported, never applied - Students/Marks live in
 * one spreadsheet per Block, so those rows would have to move between
 * spreadsheets.
 * ============================================================
 */

/** Every school in the raw "Schools" sheet, closed or not (getSchoolsData_ hides closed ones once the filter is on): code -> { name, block, blockRaw, cluster, classes }. */
function readRawSchoolInfo_() {
  const sheet = getSchoolsSheet_(); // Utilities.gs
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['UDISE_Code', 'School_Name', 'Block_Name_&_Code', 'CRC_Name_&_Code']);
  const idxClasses = headers.indexOf('Classes');
  const out = {};
  values.slice(CONFIG.HEADER_ROW).forEach(function (r) {
    const code = stripUdiseLeadingZero_(r[idx['UDISE_Code']]);
    if (!code) return;
    const blockRaw = String(r[idx['Block_Name_&_Code']] || '').trim();
    out[code] = {
      name: String(r[idx['School_Name']] || '').trim(),
      blockRaw: blockRaw,
      block: blockRaw.replace(/\s*\([^()]*\)\s*$/, '').trim(), // "KIANI (020107)" -> "KIANI", same as getSchoolsData_
      cluster: String(r[idx['CRC_Name_&_Code']] || '').trim(),
      classes: idxClasses === -1 ? [] : String(r[idxClasses] || '').split(';').map(function (s) { return normalizeClassNum_(s); }).filter(Boolean) // Markscode.gs
    };
  });
  return out;
}

/** Step 1 - read-only: checks the MergedSchools sheet against the Schools sheet and reports every problem before any data is touched. */
function previewSchoolMergeMappings() {
  requireEditorContext_();
  const merged = readMergedSchoolsSheet_(); // Utilities.gs
  const raw = readRawSchoolInfo_();
  const oldCodes = Object.keys(merged.map);
  let missingOld = 0, missingNew = 0, crossBlock = 0;
  const byBlock = {};
  merged.problems.forEach(function (p) { Logger.log('PROBLEM: ' + p); });
  oldCodes.forEach(function (oldCode) {
    const newCode = merged.map[oldCode];
    const o = raw[oldCode], n = raw[newCode];
    if (!o) { missingOld++; Logger.log('PROBLEM: old code ' + oldCode + ' is not in the Schools sheet.'); return; }
    if (!n) { missingNew++; Logger.log('PROBLEM: new code ' + newCode + ' (for ' + oldCode + ' ' + o.name + ') is not in the Schools sheet.'); return; }
    if (o.block.toUpperCase() !== n.block.toUpperCase()) { crossBlock++; Logger.log('CROSS-BLOCK (report only, will not be applied): ' + oldCode + ' ' + o.name + ' [' + o.block + '] -> ' + newCode + ' ' + n.name + ' [' + n.block + ']'); return; }
    byBlock[o.block] = (byBlock[o.block] || 0) + 1;
  });
  Logger.log('MergedSchools: ' + oldCodes.length + ' usable pairs, ' + merged.problems.length + ' sheet problems, ' + missingOld + ' unknown old codes, ' + missingNew + ' unknown new codes, ' + crossBlock + ' cross-Block.');
  Logger.log('Same-Block pairs by Block (these are what applySchoolMerge<Block> will move): ' + JSON.stringify(byBlock));
}

/** The pairs (with both schools' info) that applySchoolMerge<Block> may act on for this Block; logs and skips unknown/cross-Block ones. */
function mergePairsForBlock_(block, raw) {
  const merged = readMergedSchoolsSheet_(); // Utilities.gs
  const want = String(block).trim().toUpperCase();
  const pairs = [];
  Object.keys(merged.map).forEach(function (oldCode) {
    const o = raw[oldCode];
    if (!o || o.block.toUpperCase() !== want) return;
    const newCode = merged.map[oldCode];
    const n = raw[newCode];
    if (!n) { Logger.log('Block "' + block + '": ' + oldCode + ' -> ' + newCode + ': new code not in Schools sheet - skipped.'); return; }
    if (n.block.toUpperCase() !== want) { Logger.log('Block "' + block + '": ' + oldCode + ' ' + o.name + ' -> ' + newCode + ' ' + n.name + ' is in Block ' + n.block + ' - cross-Block, skipped.'); return; }
    pairs.push({ oldCode: oldCode, newCode: newCode, oldInfo: o, newInfo: n });
  });
  return pairs;
}

/** Rewrites only the given columns of `values` (already edited in memory) back to `sheet`, one column-sized write each. */
function writeChangedColumns_(sheet, values, columnIdxs) {
  columnIdxs.forEach(function (c) {
    if (c === -1) return;
    sheet.getRange(2, c + 1, values.length, 1).setValues(values.map(function (r) { return [r[c]]; }));
  });
}

/**
 * The per-Block engine behind previewSchoolMerge<Block> (apply = false) and
 * applySchoolMerge<Block> (apply = true). Returns a small summary object.
 */
function schoolMergeForBlock_(block, apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' Block "' + block + '": ';
  const raw = readRawSchoolInfo_();
  const pairs = mergePairsForBlock_(block, raw);
  if (!pairs.length) { Logger.log(label + 'no same-Block merged schools - nothing to do.'); return { moved: 0 }; }
  const byOld = {}, receiving = {};
  pairs.forEach(function (p) { byOld[p.oldCode] = p; receiving[p.newCode] = true; });

  const id = getBlockDataMap_()[String(block).trim().toLowerCase()]; // Markscode.gs
  if (!id) { Logger.log(label + 'no row in BlockDataSheets - skipping.'); return { moved: 0 }; }
  const ss = SpreadsheetApp.openById(id);

  // ---- Students ----
  const studentsSheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET); // Markscode.gs
  if (!studentsSheet || studentsSheet.getLastRow() < 2) { Logger.log(label + 'no Students data - skipping.'); return { moved: 0 }; }
  const sValues = studentsSheet.getRange(2, 1, studentsSheet.getLastRow() - 1, studentsSheet.getLastColumn()).getValues();
  const sHeaders = studentsSheet.getRange(1, 1, 1, studentsSheet.getLastColumn()).getValues()[0];
  const sIdx = colIndexes_(sHeaders, ['Student ID', 'School Code', 'Class', 'Section']);
  const iRoll = sHeaders.indexOf('Roll Number');
  const iSName = findColumnIndexCI_(sHeaders, 'School Name');
  const iSBlock = findColumnIndexCI_(sHeaders, 'Block');
  const iSCluster = findColumnIndexCI_(sHeaders, 'Cluster');

  // Roll numbers already used in each receiving school, per Class + Section (every status - a
  // withdrawn student's number still shouldn't be handed out again).
  const used = {}; // "newCode|class|section" -> { set: {roll: true}, max: n }
  function groupOf(newCode, cls, sec) {
    const k = newCode + '|' + cls + '|' + sec;
    if (!used[k]) used[k] = { set: {}, max: 0 };
    return used[k];
  }
  function noteRoll(g, roll) {
    const t = String(roll === null || roll === undefined ? '' : roll).trim();
    if (!t) return;
    g.set[t] = true;
    const n = parseInt(t, 10);
    if (!isNaN(n) && n > g.max) g.max = n;
  }
  sValues.forEach(function (r) {
    const code = normalizeCode_(r[sIdx['School Code']]); // Markscode.gs
    if (!receiving[code] || iRoll === -1) return;
    noteRoll(groupOf(code, normalizeClassNum_(r[sIdx['Class']]), String(r[sIdx['Section']] || '').trim()), r[iRoll]);
  });

  const moved = {}; // studentId -> what to write on this student's Marks rows
  let studentsMoved = 0, rollsRenumbered = 0;
  const neededClasses = {}; // newCode -> { class: true }
  sValues.forEach(function (r) {
    const oldCode = normalizeCode_(r[sIdx['School Code']]);
    const pair = byOld[oldCode];
    if (!pair) return;
    const cls = normalizeClassNum_(r[sIdx['Class']]);
    const sec = String(r[sIdx['Section']] || '').trim();
    let roll = iRoll === -1 ? '' : r[iRoll];
    if (iRoll !== -1) {
      const g = groupOf(pair.newCode, cls, sec);
      const t = String(roll === null || roll === undefined ? '' : roll).trim();
      if (t && g.set[t]) { g.max += 1; roll = g.max; g.set[String(roll)] = true; rollsRenumbered++; }
      else noteRoll(g, roll);
    }
    r[sIdx['School Code']] = pair.newCode;
    if (iSName !== -1) r[iSName] = pair.newInfo.name;
    if (iSBlock !== -1) r[iSBlock] = pair.newInfo.block;
    if (iSCluster !== -1) r[iSCluster] = pair.newInfo.cluster;
    if (iRoll !== -1) r[iRoll] = roll;
    moved[normalizeCode_(r[sIdx['Student ID']])] = { oldCode: oldCode, pair: pair, roll: roll };
    studentsMoved++;
    if (!neededClasses[pair.newCode]) neededClasses[pair.newCode] = {};
    neededClasses[pair.newCode][cls] = true;
  });
  Logger.log(label + studentsMoved + ' student(s) from ' + pairs.length + ' closed school(s) would move; ' + rollsRenumbered + ' Roll Number(s) renumbered to avoid a clash.');

  // Receiving schools whose hand-maintained "Classes" column doesn't list a Class they are about to receive.
  Object.keys(neededClasses).forEach(function (newCode) {
    const have = raw[newCode].classes;
    if (!have.length) return; // column absent/blank - nothing to compare against
    const missing = Object.keys(neededClasses[newCode]).filter(function (c) { return have.indexOf(c) === -1; });
    if (missing.length) Logger.log(label + 'ADD to "Classes" for ' + newCode + ' ' + raw[newCode].name + ': ' + missing.join(';') + '   (Schools sheet is hand-maintained - update it yourself)');
  });

  if (apply) {
    writeChangedColumns_(studentsSheet, sValues, [sIdx['School Code'], iSName, iSBlock, iSCluster, iRoll]);
  }

  // ---- Marks_Class<N> sheets (every exam's rows for a moved student) ----
  const prefix = MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class';
  let marksRows = 0;
  ss.getSheets().forEach(function (sh) {
    if (sh.getName().indexOf(prefix) !== 0 || sh.getLastRow() < 2) return;
    const mHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const iId = mHeaders.indexOf('Student ID'), iCode = mHeaders.indexOf('School Code');
    if (iId === -1 || iCode === -1) return;
    const iMName = mHeaders.indexOf('School Name'), iMBlock = mHeaders.indexOf('Block'), iMCluster = mHeaders.indexOf('Cluster'), iMRoll = mHeaders.indexOf('Roll Number');
    const mValues = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    let n = 0;
    mValues.forEach(function (r) {
      const m = moved[normalizeCode_(r[iId])];
      if (!m || normalizeCode_(r[iCode]) !== m.oldCode) return;
      r[iCode] = m.pair.newCode;
      if (iMName !== -1) r[iMName] = m.pair.newInfo.name;
      if (iMBlock !== -1) r[iMBlock] = m.pair.newInfo.block;
      if (iMCluster !== -1) r[iMCluster] = m.pair.newInfo.cluster;
      if (iMRoll !== -1) r[iMRoll] = m.roll;
      n++;
    });
    marksRows += n;
    if (n && apply) writeChangedColumns_(sh, mValues, [iCode, iMName, iMBlock, iMCluster, iMRoll]);
    if (n) Logger.log(label + sh.getName() + ': ' + n + ' row(s) ' + (apply ? 'updated.' : 'would be updated.'));
  });

  // ---- MarksRollup rows of the closed schools (stale - the receiving schools' rows are rebuilt by the backfill) ----
  let rollupRows = 0;
  const rollupSheet = ss.getSheetByName(ROLLUP_SHEET_NAME_); // ReportsCode.gs
  if (rollupSheet && rollupSheet.getLastRow() >= 2) {
    const rHeaders = rollupSheet.getRange(1, 1, 1, rollupSheet.getLastColumn()).getValues()[0];
    const iRCode = rHeaders.indexOf('School Code');
    if (iRCode !== -1) {
      const codes = rollupSheet.getRange(2, iRCode + 1, rollupSheet.getLastRow() - 1, 1).getValues();
      const doomed = [];
      codes.forEach(function (r, i) { if (byOld[normalizeCode_(r[0])]) doomed.push(i + 2); });
      rollupRows = doomed.length;
      if (apply) for (let i = doomed.length - 1; i >= 0; i--) rollupSheet.deleteRow(doomed[i]); // bottom-up so row numbers stay valid
    }
  }
  Logger.log(label + 'MarksRollup: ' + rollupRows + ' closed-school row(s) ' + (apply ? 'deleted.' : 'would be deleted.') + ' Total Marks rows ' + (apply ? 'updated' : 'to update') + ': ' + marksRows + '.');
  if (apply) clearAllCaches_(); // Utilities.gs
  return { moved: studentsMoved, marksRows: marksRows, rollupRows: rollupRows };
}

/** Responders (teachers/principals) - one row per teacher-per-school, so a row at a closed school just changes school. */
function schoolMergeResponders_(apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' Responders: ';
  const merged = readMergedSchoolsSheet_(); // Utilities.gs
  const raw = readRawSchoolInfo_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) { Logger.log(label + 'no Responders data.'); return; }
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let iCode = findColumnIndexCI_(headers, 'UDISE_CODE');
  if (iCode === -1) iCode = findColumnIndexCI_(headers, 'School Code');
  const iEmail = findColumnIndexCI_(headers, 'Email');
  if (iCode === -1 || iEmail === -1) throw new Error('Responders needs UDISE_CODE (or School Code) and Email columns; found: ' + headers.join(' | '));
  const iBlockRaw = findColumnIndexCI_(headers, 'Block_Name_&_Code');
  const iBlockPlain = iBlockRaw === -1 ? findColumnIndexCI_(headers, 'Block') : -1;
  let iCluster = findColumnIndexCI_(headers, 'Cluster Name');
  if (iCluster === -1) iCluster = findColumnIndexCI_(headers, 'Cluster');
  let iSName = findColumnIndexCI_(headers, 'School_Name');
  if (iSName === -1) iSName = findColumnIndexCI_(headers, 'SchoolName');

  const has = {}; // "email|code" -> true, for every row as it stands now (duplicate check)
  values.forEach(function (r) { has[String(r[iEmail]).trim().toLowerCase() + '|' + normalizeCode_(r[iCode])] = true; });
  let moving = 0, duplicates = 0;
  values.forEach(function (r) {
    const newCode = merged.map[normalizeCode_(r[iCode])];
    if (!newCode) return;
    const key = String(r[iEmail]).trim().toLowerCase() + '|' + newCode;
    if (has[key]) { duplicates++; Logger.log(label + 'SKIPPED (' + r[iEmail] + ' already has a row at ' + newCode + ') - decide by hand which row to keep, old code ' + normalizeCode_(r[iCode])); return; }
    const n = raw[newCode];
    if (!n) { Logger.log(label + 'SKIPPED (new code ' + newCode + ' not in Schools sheet) for ' + r[iEmail]); return; }
    has[key] = true;
    r[iCode] = newCode;
    if (iBlockRaw !== -1) r[iBlockRaw] = n.blockRaw;
    if (iBlockPlain !== -1) r[iBlockPlain] = n.block;
    if (iCluster !== -1) r[iCluster] = n.cluster;
    if (iSName !== -1) r[iSName] = n.name;
    moving++;
  });
  Logger.log(label + moving + ' roster row(s) ' + (apply ? 'moved' : 'would move') + ' to their new school; ' + duplicates + ' skipped as duplicates.');
  if (apply && moving) {
    writeChangedColumns_(sheet, values, [iCode, iBlockRaw, iBlockPlain, iCluster, iSName]);
    clearAllCaches_(); // Utilities.gs
  }
}

function previewSchoolMergeResponders() { requireEditorContext_(); schoolMergeResponders_(false); }
function applySchoolMergeResponders() { requireEditorContext_(); schoolMergeResponders_(true); }

/**
 * The Schools sheet ("Schools Data" spreadsheet, tab "Schools" - getSchoolsSheet_, Utilities.gs) is
 * hand-maintained for Category/Classes/Designations, so a receiving school still says (e.g.)
 * "GSSS (6-12)" / "6;7;...;12" after taking in a primary school's classes. For every receiving
 * school this adds the closed schools' classes to "Classes", moves the school to the category
 * that covers its new class range (Categories tab), and re-derives "Designations" from that
 * category's Staff_Type rows (Designations tab) - the same list the registration dropdown uses.
 * A school whose Category/Classes/Designations cell is a FORMULA is skipped and logged, never
 * overwritten. The closed schools' own rows are left in place (they are the source, and the
 * filter hides them). Pre-primary is kept as the sheet writes it (-3;-2;-1).
 */
function categoryCodeForClassRange_(classes) {
  const positive = classes.filter(function (c) { return c > 0; });
  if (!positive.length) return null;
  const lo = Math.min.apply(null, positive), hi = Math.max.apply(null, positive);
  if (lo <= 5) return hi <= 5 ? '1' : hi <= 8 ? '2' : hi <= 10 ? '6' : '3'; // GPS(1-5) / GMS(1-8) / GHS(1-10) / GSSS(1-12)
  if (lo <= 8) return hi <= 8 ? '4' : hi <= 10 ? '7' : '5';                  // GMS(6-8) / GHS(6-10) / GSSS(6-12)
  return hi <= 10 ? '8' : null;                                              // GHS(9-10); anything else: leave alone
}

function schoolMergeSchoolsSheet_(apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' Schools sheet: ';
  const merged = readMergedSchoolsSheet_(); // Utilities.gs
  const sheet = getSchoolsSheet_(); // Utilities.gs
  const ss = sheet.getParent();
  const range = sheet.getDataRange();
  const values = range.getValues();
  const formulas = range.getFormulas();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['UDISE_Code', 'School_Managment_Code', 'School_Category_Code', 'School_Category_Label', 'Classes', 'Designations']);
  const first = CONFIG.HEADER_ROW; // 0-based index of the first data row

  const catLabel = {};
  const catSheet = ss.getSheetByName('Categories');
  if (catSheet) catSheet.getDataRange().getValues().slice(1).forEach(function (r) { if (String(r[0]).trim()) catLabel[String(r[0]).trim()] = String(r[1]).trim(); });
  const rowByCode = {};
  for (let i = first; i < values.length; i++) { const c = stripUdiseLeadingZero_(values[i][idx['UDISE_Code']]); if (c) rowByCode[c] = i; }
  const closedByNew = {};
  Object.keys(merged.map).forEach(function (o) { (closedByNew[merged.map[o]] = closedByNew[merged.map[o]] || []).push(o); });

  function typesOf(row) { return String(values[row][idx['Designations']] || '').split(';').map(function (t) { return t.trim(); }).filter(Boolean); }
  function classesOf(row) { return String(values[row][idx['Classes']] || '').split(';').map(function (t) { return t.trim(); }).filter(Boolean).map(Number).filter(function (n) { return !isNaN(n); }); }
  let schools = 0, changedSchools = 0, skipped = 0;
  Object.keys(closedByNew).forEach(function (newCode) {
    schools++;
    const row = rowByCode[newCode];
    if (row === undefined) { Logger.log(label + 'SKIPPED ' + newCode + ': not in the Schools sheet.'); skipped++; return; }
    const name = values[row][2];
    const have = classesOf(row);
    const union = have.slice();
    closedByNew[newCode].forEach(function (o) { if (rowByCode[o] !== undefined) classesOf(rowByCode[o]).forEach(function (c) { if (union.indexOf(c) === -1) union.push(c); }); });
    if (union.length === have.length) return; // nothing new to add
    union.sort(function (a, b) { return a - b; });
    const curCat = String(values[row][idx['School_Category_Code']]).trim();
    const newCat = categoryCodeForClassRange_(union) || curCat;
    const catChanged = newCat !== curCat;
    // Staff types: the receiving school's own plus every merged-in school's, de-duplicated and ordered by their leading code ("1-Head Teacher", "17-JBT", ...).
    const types = typesOf(row);
    closedByNew[newCode].forEach(function (o) { if (rowByCode[o] !== undefined) typesOf(rowByCode[o]).forEach(function (t) { if (types.indexOf(t) === -1) types.push(t); }); });
    types.sort(function (a, b) { return (parseInt(a, 10) || 0) - (parseInt(b, 10) || 0); });
    const typesChanged = types.length !== typesOf(row).length;
    if (catChanged && !catLabel[newCat]) { Logger.log(label + 'SKIPPED ' + newCode + ' ' + name + ': no label for category ' + newCat + ' on the Categories tab - fix by hand.'); skipped++; return; }
    const targets = ['Classes'].concat(catChanged ? ['School_Category_Code', 'School_Category_Label'] : []).concat(typesChanged ? ['Designations'] : []);
    const formulaHit = targets.filter(function (h) { return formulas[row][idx[h]]; });
    if (formulaHit.length) { Logger.log(label + 'SKIPPED ' + newCode + ' ' + name + ': ' + formulaHit.join(', ') + ' is a formula - change it by hand.'); skipped++; return; }
    Logger.log(label + newCode + ' ' + name + ': Classes ' + have.join(';') + ' -> ' + union.join(';') + (catChanged ? '; category ' + curCat + ' -> ' + newCat + ' (' + catLabel[newCat] + ')' : '; category unchanged (' + curCat + ')') + (typesChanged ? '; +' + (types.length - typesOf(row).length) + ' staff type(s)' : '; staff types unchanged'));
    changedSchools++;
    if (!apply) return;
    sheet.getRange(row + 1, idx['Classes'] + 1).setValue(union.join(';'));
    if (catChanged) {
      sheet.getRange(row + 1, idx['School_Category_Code'] + 1).setValue(Number(newCat));
      sheet.getRange(row + 1, idx['School_Category_Label'] + 1).setValue(catLabel[newCat]);
    }
    if (typesChanged) sheet.getRange(row + 1, idx['Designations'] + 1).setValue(types.join(';'));
  });
  Logger.log(label + schools + ' receiving school(s) checked, ' + changedSchools + ' ' + (apply ? 'updated' : 'would be updated') + ', ' + skipped + ' skipped.');
  if (apply && changedSchools) clearAllCaches_(); // Utilities.gs
}

function previewSchoolMergeSchoolsSheet() { requireEditorContext_(); schoolMergeSchoolsSheet_(false); }
function applySchoolMergeSchoolsSheet() { requireEditorContext_(); schoolMergeSchoolsSheet_(true); }

/** Step 4 - switches on the closed-school filter (getSchoolsData_, Utilities.gs) and flushes caches so it shows immediately. */
function activateMergedSchoolsFilter() {
  requireEditorContext_();
  const problems = readMergedSchoolsSheet_().problems; // Utilities.gs
  if (problems.length) throw new Error('MergedSchools still has ' + problems.length + ' problem(s) - run previewSchoolMergeMappings() and fix them first.');
  PropertiesService.getScriptProperties().setProperty(MERGED_SCHOOLS_ACTIVE_PROP_, '1'); // Utilities.gs
  clearAllCaches_(); // Utilities.gs
  Logger.log('Merged-schools filter is ON - closed schools are hidden everywhere.');
}

function deactivateMergedSchoolsFilter() {
  requireEditorContext_();
  PropertiesService.getScriptProperties().deleteProperty(MERGED_SCHOOLS_ACTIVE_PROP_); // Utilities.gs
  clearAllCaches_(); // Utilities.gs
  Logger.log('Merged-schools filter is OFF.');
}

// ---- one-Block-at-a-time wrappers (same convention as DataMigrations.gs / ReportsTableBuilders.gs) ----
function previewSchoolMergeBanikhet()   { requireEditorContext_(); schoolMergeForBlock_('BANIKHET', false); }
function previewSchoolMergeBharmour()   { requireEditorContext_(); schoolMergeForBlock_('BHARMOUR', false); }
function previewSchoolMergeChamba()     { requireEditorContext_(); schoolMergeForBlock_('CHAMBA', false); }
function previewSchoolMergeChowari()    { requireEditorContext_(); schoolMergeForBlock_('CHOWARI', false); }
function previewSchoolMergeGarola()     { requireEditorContext_(); schoolMergeForBlock_('GAROLA', false); }
function previewSchoolMergeGehra()      { requireEditorContext_(); schoolMergeForBlock_('GEHRA', false); }
function previewSchoolMergeHardaspura() { requireEditorContext_(); schoolMergeForBlock_('HARDASPURA', false); }
function previewSchoolMergeKalhel()     { requireEditorContext_(); schoolMergeForBlock_('KALHEL', false); }
function previewSchoolMergeKiani()      { requireEditorContext_(); schoolMergeForBlock_('KIANI', false); }
function previewSchoolMergeMehla()      { requireEditorContext_(); schoolMergeForBlock_('MEHLA', false); }
function previewSchoolMergePangi()      { requireEditorContext_(); schoolMergeForBlock_('PANGI', false); }
function previewSchoolMergeSalooni()    { requireEditorContext_(); schoolMergeForBlock_('SALOONI', false); }
function previewSchoolMergeSihunta()    { requireEditorContext_(); schoolMergeForBlock_('SIHUNTA', false); }
function previewSchoolMergeSundla()     { requireEditorContext_(); schoolMergeForBlock_('SUNDLA', false); }
function previewSchoolMergeTissa()      { requireEditorContext_(); schoolMergeForBlock_('TISSA', false); }

function applySchoolMergeBanikhet()   { requireEditorContext_(); schoolMergeForBlock_('BANIKHET', true); }
function applySchoolMergeBharmour()   { requireEditorContext_(); schoolMergeForBlock_('BHARMOUR', true); }
function applySchoolMergeChamba()     { requireEditorContext_(); schoolMergeForBlock_('CHAMBA', true); }
function applySchoolMergeChowari()    { requireEditorContext_(); schoolMergeForBlock_('CHOWARI', true); }
function applySchoolMergeGarola()     { requireEditorContext_(); schoolMergeForBlock_('GAROLA', true); }
function applySchoolMergeGehra()      { requireEditorContext_(); schoolMergeForBlock_('GEHRA', true); }
function applySchoolMergeHardaspura() { requireEditorContext_(); schoolMergeForBlock_('HARDASPURA', true); }
function applySchoolMergeKalhel()     { requireEditorContext_(); schoolMergeForBlock_('KALHEL', true); }
function applySchoolMergeKiani()      { requireEditorContext_(); schoolMergeForBlock_('KIANI', true); }
function applySchoolMergeMehla()      { requireEditorContext_(); schoolMergeForBlock_('MEHLA', true); }
function applySchoolMergePangi()      { requireEditorContext_(); schoolMergeForBlock_('PANGI', true); }
function applySchoolMergeSalooni()    { requireEditorContext_(); schoolMergeForBlock_('SALOONI', true); }
function applySchoolMergeSihunta()    { requireEditorContext_(); schoolMergeForBlock_('SIHUNTA', true); }
function applySchoolMergeSundla()     { requireEditorContext_(); schoolMergeForBlock_('SUNDLA', true); }
function applySchoolMergeTissa()      { requireEditorContext_(); schoolMergeForBlock_('TISSA', true); }
