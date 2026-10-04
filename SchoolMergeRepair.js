/**
 * ============================================================
 * REPAIR MARKS ROWS LEFT BEHIND BY AN INTERRUPTED SCHOOL MERGE (SchoolMergeRepair.js) - 2026-10-04
 * ============================================================
 * schoolMergeForBlock_ (SchoolMergeMigration.js) finds the students to move by their OLD school code in the Students sheet, writes the Students
 * sheet FIRST and the Marks_Class<N> sheets afterwards. If a run is cut off in between (Banikhet's was), the Students sheet already shows the
 * receiving school while some Marks rows still show the closed school - and a re-run of applySchoolMerge<Block> finds no student with an old code,
 * so it never repairs them. The script's report tables count a student only when both agree, so those students silently drop out of them.
 *
 * This repair takes the Students sheet as the truth and, for every Marks row whose School Code differs from its student's, copies School Code,
 * School Name, Block, Cluster and Roll Number from the Students row - but ONLY when the Marks row's code is a closed school in the MergedSchools
 * sheet AND the Students sheet holds exactly that closed school's receiving school. Any other kind of mismatch is counted and a few examples are
 * logged, never changed. Only those five columns are written (never the Grade formula columns). Safe to repeat.
 *
 *   previewRepairMarksSchoolMergeBanikhet()   - read-only
 *   applyRepairMarksSchoolMergeBanikhet()
 *   previewRepairMarksSchoolMergeAllBlocks()  - read-only scan of every Block
 *   applyRepairMarksSchoolMergeAllBlocks()    - repairs every Block that needs it (run again if it says it stopped early)
 * Afterwards the report tables must be rebuilt (the school/cluster of those rows changed): resetConsolidatedTablesBuild<Block>() and
 * buildGradeBandTables<Block>() + buildGradeBandCrossTables<Block>() (ReportsTableBuilders.js), then the Marks roll-up backfill if you use it.
 * ============================================================
 */

function repairMarksSchoolMergeForBlock_(block, apply) {
  const label = (apply ? 'APPLY' : 'PREVIEW') + ' merge repair, ' + block + ': ';
  const start = Date.now();
  const merged = readMergedSchoolsSheet_(); // Utilities.js
  const id = getBlockDataMap_()[String(block).trim().toLowerCase()]; // Markscode.js
  if (!id) { Logger.log(label + 'no row in BlockDataSheets - skipped.'); return 0; }
  const ss = SpreadsheetApp.openById(id);

  const stSheet = ss.getSheetByName(MARKS_CONFIG.STUDENTS_SHEET);
  if (!stSheet || stSheet.getLastRow() < 2) { Logger.log(label + 'no Students data - skipped.'); return 0; }
  const sv = stSheet.getDataRange().getValues(), sh = sv[0].map(String);
  const sId = sh.indexOf('Student ID'), sCode = sh.indexOf('School Code'), sRoll = sh.indexOf('Roll Number');
  const sName = findColumnIndexCI_(sh, 'School Name'), sBlock = findColumnIndexCI_(sh, 'Block'), sCluster = findColumnIndexCI_(sh, 'Cluster'); // Utilities.js
  if (sId === -1 || sCode === -1) { Logger.log(label + 'Students sheet lacks Student ID / School Code - skipped.'); return 0; }
  const stu = {};
  sv.slice(1).forEach(function (r) {
    stu[normalizeCode_(r[sId])] = {
      code: normalizeCode_(r[sCode]), roll: sRoll === -1 ? '' : r[sRoll],
      name: sName === -1 ? null : r[sName], block: sBlock === -1 ? null : r[sBlock], cluster: sCluster === -1 ? null : r[sCluster]
    };
  });

  let fixed = 0, other = 0, stopped = false;
  const examples = [];
  const prefix = MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class';
  const sheets = ss.getSheets().filter(function (x) { return x.getName().indexOf(prefix) === 0 && x.getLastRow() >= 2; });
  for (let si = 0; si < sheets.length; si++) {
    if (apply && Date.now() - start > 4 * 60 * 1000) { stopped = true; break; }
    const sheet = sheets[si];
    const lc = sheet.getLastColumn();
    const mh = sheet.getRange(1, 1, 1, lc).getValues()[0].map(String);
    const iId = mh.indexOf('Student ID'), iCode = mh.indexOf('School Code');
    if (iId === -1 || iCode === -1) continue;
    const iName = mh.indexOf('School Name'), iBlock = mh.indexOf('Block'), iCluster = mh.indexOf('Cluster'), iRoll = mh.indexOf('Roll Number');
    const mv = sheet.getRange(2, 1, sheet.getLastRow() - 1, lc).getValues();
    let n = 0;
    mv.forEach(function (r) {
      const s = stu[normalizeCode_(r[iId])];
      if (!s) return;
      const mc = normalizeCode_(r[iCode]);
      if (mc === s.code) return;
      if (merged.map[mc] !== s.code) { other++; if (examples.length < 5) examples.push(sheet.getName() + ' ' + r[iId] + ': Marks ' + mc + ' vs Students ' + s.code); return; }
      r[iCode] = s.code;
      if (iName !== -1 && s.name !== null) r[iName] = s.name;
      if (iBlock !== -1 && s.block !== null) r[iBlock] = s.block;
      if (iCluster !== -1 && s.cluster !== null) r[iCluster] = s.cluster;
      if (iRoll !== -1 && sRoll !== -1) r[iRoll] = s.roll;
      n++;
    });
    if (n) {
      fixed += n;
      if (apply) writeChangedColumns_(sheet, mv, [iCode, iName, iBlock, iCluster, iRoll]); // SchoolMergeMigration.js - only these columns
      Logger.log(label + sheet.getName() + ': ' + n + ' row(s) ' + (apply ? 'updated.' : 'would be updated.'));
    }
  }
  Logger.log(label + fixed + ' Marks row(s) ' + (apply ? 'updated' : 'to update') + '; ' + other + ' other school-code mismatch(es) left alone' + (examples.length ? ' (e.g. ' + examples.join(' | ') + ')' : '') + (stopped ? ' - STOPPED EARLY (time budget), run again.' : '.'));
  if (apply && fixed) { SpreadsheetApp.flush(); clearAllCaches_(); } // Utilities.js
  return fixed;
}

function previewRepairMarksSchoolMergeBanikhet() { requireEditorContext_(); repairMarksSchoolMergeForBlock_('BANIKHET', false); }
function applyRepairMarksSchoolMergeBanikhet()   { requireEditorContext_(); repairMarksSchoolMergeForBlock_('BANIKHET', true); }

function previewRepairMarksSchoolMergeAllBlocks() {
  requireEditorContext_();
  let total = 0;
  DUMMY_MARKS_BLOCKS_.forEach(function (b) { try { total += repairMarksSchoolMergeForBlock_(b, false); } catch (e) { Logger.log('[MERGE REPAIR] ' + b + ': ERROR ' + e); } }); // GenerateDummyMarks.js
  Logger.log('[MERGE REPAIR] scan finished: ' + total + ' Marks row(s) in all Blocks together would be repaired.');
}
function applyRepairMarksSchoolMergeAllBlocks() {
  requireEditorContext_();
  const start = Date.now();
  let total = 0, stopped = false;
  for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) {
    if (Date.now() - start > 3 * 60 * 1000) { stopped = true; break; }
    try { total += repairMarksSchoolMergeForBlock_(DUMMY_MARKS_BLOCKS_[i], true); } catch (e) { Logger.log('[MERGE REPAIR] ' + DUMMY_MARKS_BLOCKS_[i] + ': ERROR ' + e); }
  }
  Logger.log('[MERGE REPAIR] ' + total + ' Marks row(s) repaired' + (stopped ? ' - time budget reached, run again for the remaining Blocks.' : ' - ALL DONE.'));
}
