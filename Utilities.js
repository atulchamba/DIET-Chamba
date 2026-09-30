/**
 * ============================================================
 * SHARED UTILITIES (Utilities.gs)
 * ============================================================
 * Everything in this file is used by TWO OR MORE of SurveysCode.gs,
 * MarksCode.gs, and Auth.gs - it's genuinely project-wide, not owned by
 * any single app. This includes:
 *   - CONFIG - the shared configuration object (sheet names, column
 *     names, OTP/cache settings) - referenced 30+ times in MarksCode.gs
 *     and 20+ times in Auth.gs, not just by the survey engine
 *   - getLocationHierarchy_() - the Block/Cluster/School tree, used by
 *     both the Survey Engine's location picker AND Marks Collection's
 *     getSchoolMeta_/getDataSpreadsheetForSchool_
 *   - getEmailRoleMap_/getRolesForEmail_/matchesRole_/parseRoleList_ -
 *     AUTHORIZATION (what is this person allowed to do), as distinct
 *     from AUTHENTICATION (Auth.gs - how did we verify who they are).
 *     parseRoleList_ is also used for parsing that has nothing to do with
 *     roles at all (Students.Subjects electives) - it's really a general
 *     semicolon-list parser that happened to be defined here. Not to be
 *     confused with Assigned Classes/Assigned Subjects on Responders,
 *     which are parsed by parseResponderRoleList_ instead (same
 *     separator now, but a separate function - see that function's own
 *     comment for why the split exists).
 *   - The onOpen() menu, onEdit() trigger, and clearAllCaches() - these
 *     touch sheets belonging to every app (Surveys/Questions/Options,
 *     Responders, Schools, Students, Subjects), so they can't sensibly
 *     live inside any one app's file either.
 *   - Small generic helpers (mustGetSheet_, colIndexes_, parseBool_,
 *     stripTime_, formatDate_) with no app-specific logic at all.
 *   - The one-time Block spreadsheet provisioning functions (used during
 *     the district-wide sharding migration, not part of any app's normal
 *     runtime behavior).
 */

const CONFIG = {
  SURVEYS_SHEET_NAME: 'Surveys',
  QUESTIONS_SHEET_NAME: 'Questions',
  OPTIONS_SHEET_NAME: 'Options',
  SCHOOLS_SHEET_NAME: 'Schools', // raw UDISE+ export format - see getLocationHierarchy_ for the columns it reads (UDISE_Code/School_Name/Block_Name_&_Code/CRC_Name_&_Code)
  RESPONDERS_SHEET_NAME: 'Responders', // role roster - Email + Role columns
  HEADER_ROW: 1,

  COL_EMAIL: 'Email',
  COL_DESIGNATION: 'Staff_Type', // person's formal job title (Principal, Teacher, Cluster Head, ...) - this column used to be named "Designation", before that "Role". Values are unchanged (still human-readable labels like "Principal"/"JBT"), only the header text moved to match Teachers-sheet naming.
  COL_ROLE: 'Role', // NEW - an ADDITIONAL duty assigned to someone covering for another Designation-holder (e.g. a Teacher filling in for their Principal). Either Designation OR Role is sufficient for any access check below - see matchesRole_/getEmailRoleMap_.
  // Optional column. Every place that reads a Responders row's
  // Designation/Role (getEmailRoleMap_, getDesignationAndRoleForEmail_
  // here, getRoleScope_ in MarksCode.gs) skips a row entirely while this
  // cell is "Yes", so a person on such a row can verify and use OPEN
  // surveys but gets no elevated access (role-gated surveys, Marks
  // Collection, Verify) until it's cleared. Column missing entirely =
  // every row treated as already approved, exactly like every other
  // optional column in this project. The "register" self-onboarding
  // keyword (handleRegisterKeyword_, Auth.gs) no longer creates rows with
  // this set at all - a self-registered person gets no Responders row
  // whatsoever until they're already fully approved (see RegisterCode.gs's
  // header comment) - so this column now only matters for a row an admin
  // sets "Yes" on by hand.
  COL_PENDING_APPROVAL: 'Pending Approval',

  APP_TITLE: 'Data Collection Forms', // display name only (2026-08-31, was "Survey Forms") - the "Survey"/SurveyID naming in code, sheet columns, and the "Survey Creator" role is deliberately unchanged, see CLAUDE.md
  CACHE_SECONDS: 21600, // 6 hours

  UNAUTHORIZED_EMAIL_MESSAGE: 'This email ID is not authorised for this data collection, please enter the email ID of your school as shared on the UDISE+ Portal.',

  EMAIL_OTP: { LENGTH: 6, EXPIRY_SECONDS: 300, VERIFIED_TOKEN_TTL_SECONDS: 3600 },
  WHATSAPP_OTP: { SESSION_EXPIRY_MINUTES: 15 },
  PRESENCE: { HEARTBEAT_INTERVAL_SECONDS: 25, STALE_AFTER_SECONDS: 75 },

  PHOTO_UPLOAD: {
    MAX_FILE_SIZE_BYTES: 5 * 1024 * 1024 // 5 MB
  }
};

// The full district-wide Class vocabulary, unfiltered by any one School's
// actual offerings - -3/-2/-1 are the pre-primary Nursery/LKG/UKG levels
// some Primary schools run below Class 1 (see the "Categories" sheet's
// Classes column, RegisterCode.gs, for what a SPECIFIC school actually
// offers). Shared here (rather than duplicated) since it's used both to
// seed "Finish Registering"'s own Q_CLASSES options (RegisterCode.gs) and
// as the fallback Classes list for any survey with "Show Classes" on but
// no selected-School narrowing available (SurveysCode.gs - see
// buildSurveyDefinition_'s showClasses handling).
const ALL_CLASS_OPTIONS_ = ['-3', '-2', '-1'].concat(Array.from({ length: 12 }, (_, i) => String(i + 1)));

// ============================================================
// LOCATION HIERARCHY (Block -> Cluster -> School), shared across surveys
// ============================================================

// Script Property key holding the external "Schools Data" spreadsheet's
// ID once migrateSchoolsSheetPrompt_ has actually moved it - see
// getSchoolsSheet_ below. Unset = not migrated yet, same convention as
// TEACHERS_SPREADSHEET_ID_PROPERTY_ (RegisterCode.gs).
const SCHOOLS_SPREADSHEET_ID_PROPERTY_ = 'SCHOOLS_SPREADSHEET_ID';

/**
 * Single point of access for the "Schools" sheet - mirrors getTeachersSheet_
 * (RegisterCode.gs) exactly: one Script Property flip redirects every
 * reader at once, and falling back to the CENTRAL spreadsheet's own
 * "Schools" sheet whenever SCHOOLS_SPREADSHEET_ID_PROPERTY_ isn't set
 * makes deploying this helper a genuine no-op on its own, independent of
 * whether the data has actually been migrated - two separate,
 * independently-verifiable steps.
 *
 * Schools is just the Block/Cluster/School Name/School Code sheet (see
 * the NOTE at the top of Markscode.gs - Marks Collection already reuses
 * this exact sheet for its own school master data via
 * getLocationHierarchy_ below, rather than keeping a second copy), so
 * migrateSchoolsSheetPrompt_ below copies it wholesale, same as Teachers -
 * no need to rebuild a narrower derived sheet.
 */
function getSchoolsSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(SCHOOLS_SPREADSHEET_ID_PROPERTY_);
  if (!id) return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SCHOOLS_SHEET_NAME);
  return SpreadsheetApp.openById(id).getSheetByName(CONFIG.SCHOOLS_SHEET_NAME);
}

/**
 * One-time (Data Collection Engine > Move "Schools" Sheet to Separate Spreadsheet)
 * migration - moves the Schools sheet's data out of the central
 * spreadsheet into its own file ("Schools Data", filed into the
 * "All Purpose Google Form" Drive folder via getReferenceDataFolder_,
 * RegisterCode.gs - same folder the Teachers migration already uses).
 * Every reader already goes through getSchoolsSheet_ above, so flipping
 * SCHOOLS_SPREADSHEET_ID_PROPERTY_ here is the ONLY thing that redirects
 * all of them at once. Structurally identical to migrateTeachersSheetPrompt_
 * (RegisterCode.gs) - same copyTo/rename/sanity-check/leave-original-in-place
 * shape.
 *
 * Idempotent: if that Script Property is already set, this just verifies
 * the external sheet is still reachable and reports its row count rather
 * than migrating a second time. Never touches the central spreadsheet's
 * own "Schools" sheet - deliberately does NOT delete it once the copy
 * succeeds, even though at that point it's no longer read by anything.
 * Verify the new setup actually works first (open a survey that shows
 * Location, check Marks Collection's Block/Cluster/School dropdowns) and
 * delete it yourself once you're satisfied - a deletion this consequential
 * shouldn't happen automatically.
 */
function migrateSchoolsSheetPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty(SCHOOLS_SPREADSHEET_ID_PROPERTY_);

  if (existingId) {
    try {
      const existingSheet = SpreadsheetApp.openById(existingId).getSheetByName(CONFIG.SCHOOLS_SHEET_NAME);
      if (!existingSheet) throw new Error('spreadsheet opened but has no "' + CONFIG.SCHOOLS_SHEET_NAME + '" sheet');
      ui.alert('Already Migrated', 'Schools data is already at:\n' + SpreadsheetApp.openById(existingId).getUrl() + '\n\n' +
        'Currently ' + (existingSheet.getLastRow() - 1) + ' school row(s). Nothing more to do - delete the central spreadsheet\'s own "' +
        CONFIG.SCHOOLS_SHEET_NAME + '" sheet yourself once you\'ve verified everything still works, if you haven\'t already.',
        ui.ButtonSet.OK);
    } catch (e) {
      ui.alert('Problem With Existing Migration', 'SCHOOLS_SPREADSHEET_ID is set to "' + existingId + '" but that spreadsheet/sheet could not be opened: ' + e.message, ui.ButtonSet.OK);
    }
    return;
  }

  const centralSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SCHOOLS_SHEET_NAME);
  if (!centralSheet) { ui.alert('No "' + CONFIG.SCHOOLS_SHEET_NAME + '" sheet found in the central spreadsheet - nothing to migrate.'); return; }
  const originalRows = centralSheet.getLastRow();
  const originalCols = centralSheet.getLastColumn();

  let folder;
  try {
    folder = getReferenceDataFolder_(); // RegisterCode.gs
  } catch (e) {
    ui.alert('Cannot Proceed', e.message, ui.ButtonSet.OK);
    return;
  }

  const fileIter = folder.getFilesByName('Schools Data');
  let newSpreadsheet;
  if (fileIter.hasNext()) {
    newSpreadsheet = SpreadsheetApp.open(fileIter.next());
  } else {
    newSpreadsheet = SpreadsheetApp.create('Schools Data');
    const file = DriveApp.getFileById(newSpreadsheet.getId());
    folder.addFile(file);
    try { DriveApp.getRootFolder().removeFile(file); } catch (e) {} // SpreadsheetApp.create() drops it in My Drive root by default
  }

  // If a "Schools" tab is already sitting in there (e.g. a retry after an
  // earlier partial run), don't copy a second one on top of it.
  let copiedSheet = newSpreadsheet.getSheetByName(CONFIG.SCHOOLS_SHEET_NAME);
  if (!copiedSheet) {
    copiedSheet = centralSheet.copyTo(newSpreadsheet);
    copiedSheet.setName(CONFIG.SCHOOLS_SHEET_NAME); // copyTo names it "Copy of Schools" by default
    // A brand-new spreadsheet always starts with one blank default
    // "Sheet1" - only safe to remove now that "Schools" exists alongside
    // it (a spreadsheet can never have zero sheets). Harmless no-op if
    // this ran against an already-existing "Schools Data" file that
    // never had a "Sheet1" to begin with.
    const blankDefault = newSpreadsheet.getSheetByName('Sheet1');
    if (blankDefault) newSpreadsheet.deleteSheet(blankDefault);
  }

  // Sanity check BEFORE recording anything - abort rather than silently
  // trust a copy that doesn't actually match.
  if (copiedSheet.getLastRow() !== originalRows || copiedSheet.getLastColumn() !== originalCols) {
    ui.alert('Migration Aborted', 'The copy in "Schools Data" (' + copiedSheet.getLastRow() + ' rows x ' + copiedSheet.getLastColumn() + ' cols) ' +
      'doesn\'t match the original (' + originalRows + ' rows x ' + originalCols + ' cols). Nothing was recorded - the central spreadsheet\'s "' +
      CONFIG.SCHOOLS_SHEET_NAME + '" sheet is untouched. Check "Schools Data" by hand: ' + newSpreadsheet.getUrl(), ui.ButtonSet.OK);
    return;
  }

  props.setProperty(SCHOOLS_SPREADSHEET_ID_PROPERTY_, newSpreadsheet.getId());
  clearAllCaches_();

  ui.alert('Migration Complete',
    'Copied ' + (originalRows - 1) + ' school row(s) to "Schools Data":\n' + newSpreadsheet.getUrl() +
    '\n\nEvery Schools-sheet reader (including Marks Collection, which reuses this same sheet - see Markscode.gs) now reads from there instead. ' +
    'Verify it (open any data collection that shows Location, check Marks Collection\'s Block/Cluster/School dropdowns), then delete the central spreadsheet\'s own "' +
    CONFIG.SCHOOLS_SHEET_NAME + '" sheet yourself once you\'re satisfied - this tool deliberately leaves it in place.',
    ui.ButtonSet.OK);
}

/**
 * Strips a leading zero off a raw UDISE_Code the way the "Schools" sheet's
 * own UDISE_Code column carries it (a raw UDISE+ export column) - e.g.
 * "02010700101" (the true 11-digit code, state-code-prefixed) ->
 * "2010700101" (10 digits) - so it matches the convention every OTHER
 * School-Code-keyed sheet in this project already uses (Teachers'
 * UDISE_CODE, Responders' "School Code", TeacherLookup - none of which
 * carry that leading zero). Deliberately NOT folded into
 * normalizeCode_ (Markscode.gs) itself - that function's own comment
 * explicitly says it does NOT strip leading zeros, since those can be
 * semantically significant for OTHER kinds of codes it's used on; this is
 * scoped only to UDISE_Code from this one specific source column. Used by
 * getLocationHierarchy_ below.
 */
function stripUdiseLeadingZero_(v) {
  return normalizeCode_(v).replace(/^0+(?=\d)/, ''); // Markscode.gs - normalizeCode_ first, for the usual Number-vs-Text ".0" cleanup, then the leading zero(s)
}

/**
 * Single cached read of "Schools" (the raw UDISE+ export - see below) that
 * produces BOTH the Block -> Cluster -> School location tree AND a
 * per-School-Code index of Category/Classes/Designations - three columns
 * (School_Category_Label/Classes/Designations, alongside the UDISE+ export's
 * own native School_Category_Code) hand-maintained directly on Schools
 * itself, rather than a second near-duplicate "SchoolInfoByCode" sheet.
 * getSchoolCategoryCode_/
 * getClassOptionsForSchool/getDesignationOptionsForSchool (RegisterCode.gs)
 * all read infoByCode here instead of scanning StaffTypeApprover or a
 * separate table live on every request - one sheet read serves the
 * Location picker AND all three Register-specific lookups, cached together
 * so adding the latter didn't cost a second full scan. Also carries
 * isClusterHead/isBPO (from "Schools"'s own hand-maintained "Cluster Head"/
 * "BPO" Yes/blank columns, 2026-08-29) - fed to getSelectorRoleOptionsForSchool/
 * getAllSchoolRoleOptions_ (RegisterCode.gs) only, never the Designation side.
 */
// In-execution memo (2026-09-05) - see Markscode.gs's marksCacheEpoch_ for
// why this pattern is safe (fresh global scope per execution, so this can
// never leak stale data across two different requests). getSchoolsData_'s
// cached payload is large enough (~1,800 schools) to need MULTIPLE chunked
// CacheService.get() calls per invocation just to reassemble one read (see
// this function's own "CacheService caps each key at ~100KB" comment below)
// - found live via a direct timing test that getSchoolMeta_ (called in a
// loop, e.g. once per Class x Exam in getComparisonAcrossExams,
// ReportsCode.gs) was paying that multi-chunk cost AND a fresh O(every
// school in the district) tree scan on EVERY single call: 35 calls cost
// 5.2s on their own, over half of that report's whole ~9s runtime.
let schoolsDataMemo_ = null;

const MERGED_SCHOOLS_SHEET_NAME_ = 'MergedSchools';
const MERGED_SCHOOLS_ACTIVE_PROP_ = 'MERGED_SCHOOLS_FILTER_ACTIVE';
let mergedSchoolsMapMemo_ = null;

/**
 * Reads the hand-maintained "MergedSchools" sheet (Old Code | New Code) in
 * the central spreadsheet - the closed school and the school it was merged
 * into (2026-09-30, ~268 Government schools merged one-to-one). Always
 * reads the sheet, whether or not the filter below is switched on.
 * Returns { map: { oldCode: newCode }, problems: [text] } - a self-merge,
 * a chain (the new code is itself an old code), a duplicate old code
 * pointing at two different new codes and a half-blank row are reported in
 * `problems` and left out of `map`.
 */
function readMergedSchoolsSheet_() {
  const result = { map: {}, problems: [] };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MERGED_SCHOOLS_SHEET_NAME_);
  if (!sheet || sheet.getLastRow() < 2) return result;
  const values = sheet.getDataRange().getValues();
  const iOld = findColumnIndexCI_(values[0], 'Old Code'); // Markscode.gs
  const iNew = findColumnIndexCI_(values[0], 'New Code');
  if (iOld === -1 || iNew === -1) { result.problems.push('MergedSchools needs "Old Code" and "New Code" headers; found: ' + values[0].join(' | ')); return result; }
  const raw = {};
  values.slice(1).forEach(function (r, i) {
    const oldCode = stripUdiseLeadingZero_(r[iOld]);
    const newCode = stripUdiseLeadingZero_(r[iNew]);
    if (!oldCode && !newCode) return;
    if (!oldCode || !newCode) { result.problems.push('Row ' + (i + 2) + ': one of Old Code / New Code is blank.'); return; }
    if (oldCode === newCode) { result.problems.push('Row ' + (i + 2) + ': ' + oldCode + ' is merged into itself.'); return; }
    if (raw[oldCode] && raw[oldCode] !== newCode) { result.problems.push('Row ' + (i + 2) + ': ' + oldCode + ' already maps to ' + raw[oldCode] + ', not ' + newCode + '.'); return; }
    raw[oldCode] = newCode;
  });
  Object.keys(raw).forEach(function (oldCode) {
    if (raw[raw[oldCode]]) { result.problems.push(oldCode + ' -> ' + raw[oldCode] + ', but ' + raw[oldCode] + ' is itself closed (-> ' + raw[raw[oldCode]] + '). Point ' + oldCode + ' at the final school.'); return; }
    result.map[oldCode] = raw[oldCode];
  });
  return result;
}

/**
 * Closed-school filter used by getSchoolsData_ below: { oldCode: newCode },
 * or {} while the filter is switched off. Off by default and only switched
 * on by activateMergedSchoolsFilter() (SchoolMergeMigration.js) AFTER the
 * Students/Marks/Responders rows have been moved to the new codes -
 * hiding a school first would leave its teachers with no school to resolve.
 */
function getMergedSchoolsMap_() {
  if (mergedSchoolsMapMemo_) return mergedSchoolsMapMemo_;
  let map = {};
  try {
    if (PropertiesService.getScriptProperties().getProperty(MERGED_SCHOOLS_ACTIVE_PROP_) === '1') map = readMergedSchoolsSheet_().map;
  } catch (e) { Logger.log('getMergedSchoolsMap_: ' + e); }
  mergedSchoolsMapMemo_ = map;
  return map;
}

function getSchoolsData_() {
  if (schoolsDataMemo_) return schoolsDataMemo_;

  const cache = CacheService.getScriptCache();
  const cached = getChunkedCache_(cache, 'schools_data_v1'); // this file, below
  if (cached) { schoolsDataMemo_ = JSON.parse(cached); return schoolsDataMemo_; }

  // "Schools" is the raw UDISE+ export format directly (what used to be
  // pasted into a staging sheet called "Schools New" and transformed into
  // a separate clean sheet by a dedicated rebuild tool - collapsed down to
  // one sheet instead, since keeping two in sync was exactly the kind of
  // confusion this was meant to avoid). Block_Name_&_Code/CRC_Name_&_Code
  // arrive as combined strings (e.g. "KIANI (020107)") - Block is split
  // down to the plain name only, since getSchoolMeta_/canView_ compare it
  // directly against Responders' own "Block" column (plain names, no code
  // suffix); Cluster is kept as-is, since nothing does exact-match
  // comparison on Cluster anywhere in this project. UDISE_Code gets its
  // leading zero stripped (stripUdiseLeadingZero_ below) to match the
  // 10-digit convention every OTHER School-Code-keyed sheet already uses
  // (Teachers' UDISE_CODE, Responders' "School Code", TeacherLookup) -
  // confirmed with DIET Chamba 2026-08-21 rather than migrating the whole
  // project to 11-digit codes.
  const sheet = getSchoolsSheet_();
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['UDISE_Code', 'School_Name', 'Block_Name_&_Code', 'CRC_Name_&_Code']);
  // Category/Classes/Designations are NOT part of the raw UDISE+ export -
  // they're hand-maintained directly on "Schools" (formulas or typed
  // values) instead, so (unlike the columns above) they're looked up as
  // OPTIONAL: a sheet that doesn't have them yet still works fine for
  // Location, just with an empty infoByCode (every Register lookup fails
  // open, same convention as before).
  const idxCategoryCode = headers.indexOf('School_Category_Code');
  const idxCategoryLabel = headers.indexOf('School_Category_Label');
  const idxClasses = headers.indexOf('Classes');
  const idxDesignations = headers.indexOf('Designations');
  // "Cluster Head"/"BPO" (Yes/blank) - hand-maintained directly on "Schools"
  // alongside Category/Classes/Designations (2026-08-29), same optional-
  // column convention: a sheet without these columns yet just treats every
  // school as neither. These are ROLES a person AT this school may ALSO
  // hold - not a Staff_Type/Designation (no Teachers-sheet code backs
  // them) - so they feed getSelectorRoleOptionsForSchool/
  // getAllSchoolRoleOptions_ (RegisterCode.gs) only, never the Designation
  // side. Replaces the old "category-5 school -> every Principal there is
  // also a Cluster Head" assumption baked into translateStaffTypeToDesignation_
  // (retired 2026-08-29) - now it's a per-school fact hand-set here instead
  // of inferred from Category, and doesn't imply anything about who
  // specifically holds it (any responder at this school can pick it as an
  // Additional Role, not just the Principal).
  const idxClusterHead = headers.indexOf('Cluster Head');
  const idxBPO = headers.indexOf('BPO');

  const tree = {};
  const infoByCode = {};
  const invisibleSchools = [];
  const closedSchools = getMergedSchoolsMap_(); // this file, above - {} unless the merged-schools filter is switched on
  values.slice(CONFIG.HEADER_ROW).forEach(r => {
    const blockNameAndCode = String(r[idx['Block_Name_&_Code']] || '').trim();
    const block = blockNameAndCode.replace(/\s*\([^()]*\)\s*$/, '').trim(); // "KIANI (020107)" -> "KIANI"
    const cluster = String(r[idx['CRC_Name_&_Code']] || '').trim();
    const school = String(r[idx['School_Name']] || '').trim();
    const code = stripUdiseLeadingZero_(r[idx['UDISE_Code']]);
    if (code && closedSchools[code]) return; // merged into another school - gone from pickers, reports, rollups and registration

    if (block && cluster) {
      if (!tree[block]) tree[block] = {};
      if (!tree[block][cluster]) tree[block][cluster] = [];
      if (school) tree[block][cluster].push({ name: school, code: code });
    } else if (code) {
      // A blank Block or Cluster drops this school from the LocationPicker
      // cascade entirely (permanently unselectable there), but it still
      // gets an infoByCode entry below - so School-Code-keyed lookups
      // (getSchoolMeta_, canView_, Marks Collection generally) still "know"
      // this school and would happily accept a request for it, just via a
      // path other than the picker (e.g. a Responders row with this School
      // Code already on file). Logged so an admin fixing bad Sheet1 data
      // has a concrete signal pointing at exactly which row needs a
      // Block/Cluster filled in, instead of this being silently invisible.
      invisibleSchools.push(school || code);
    }

    if (code) {
      infoByCode[code] = {
        categoryCode: idxCategoryCode !== -1 ? normalizeCode_(r[idxCategoryCode]) : '', // Markscode.gs
        categoryLabel: idxCategoryLabel !== -1 ? String(r[idxCategoryLabel] || '').trim() : '',
        classes: idxClasses !== -1 ? String(r[idxClasses] || '').split(';').map(s => s.trim()).filter(Boolean) : [],
        designations: idxDesignations !== -1 ? String(r[idxDesignations] || '').split(';').map(s => s.trim()).filter(Boolean) : [],
        isClusterHead: idxClusterHead !== -1 ? parseYesNo_(r[idxClusterHead], false) : false, // Markscode.gs
        isBPO: idxBPO !== -1 ? parseYesNo_(r[idxBPO], false) : false // Markscode.gs
      };
    }
  });
  if (invisibleSchools.length) {
    Logger.log('getSchoolsData_: ' + invisibleSchools.length + ' school(s) have a blank Block or Cluster and are missing from the LocationPicker cascade (but still resolvable by School Code elsewhere): ' + invisibleSchools.join(', '));
  }

  const result = { tree: tree, infoByCode: infoByCode };
  try { putChunkedCache_(cache, 'schools_data_v1', JSON.stringify(result), CONFIG.CACHE_SECONDS); } catch (e) {}
  schoolsDataMemo_ = result;
  return result;
}

/**
 * CacheService caps each key at ~100KB - "schools_data_v1" (the full
 * Block/Cluster/School tree PLUS per-school Category/Classes/Designations
 * for all ~1,800 schools in the district) comfortably exceeds that.
 * (2026-09-01 finding: the plain cache.put() this replaced was silently
 * failing on EVERY call via its try/catch, so getSchoolsData_ - and
 * therefore getLocationHierarchy_/getSchoolInfo_, used throughout the
 * Location picker, Marks Collection, and Survey/Exam restrictions - was
 * doing a full fresh "Schools" sheet read on every single call, not once
 * per CONFIG.CACHE_SECONDS as intended. A dummy-data generator hammering
 * getSchoolMeta_/getSchoolInfo_ once per unique school in a tight loop is
 * what actually exposed this as a 6-minute timeout, but the bug was
 * silently slowing the live app too.) Splits the JSON string across as
 * many CACHE_CHUNK_SIZE_-sized keys as needed, plus one small manifest key
 * recording the chunk count, and reassembles on read - generic enough to
 * reuse for any other cache value that risks the same limit.
 */
const CACHE_CHUNK_SIZE_ = 90000; // stay safely under CacheService's ~100KB per-key cap

function putChunkedCache_(cache, keyPrefix, value, ttlSeconds) {
  const chunks = [];
  for (let i = 0; i < value.length; i += CACHE_CHUNK_SIZE_) chunks.push(value.slice(i, i + CACHE_CHUNK_SIZE_));
  const payload = {};
  payload[keyPrefix + '_n'] = String(chunks.length);
  chunks.forEach((c, i) => { payload[keyPrefix + '_c' + i] = c; });
  cache.putAll(payload, ttlSeconds);
}

function getChunkedCache_(cache, keyPrefix) {
  const nStr = cache.get(keyPrefix + '_n');
  if (!nStr) return null;
  const n = Number(nStr);
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(keyPrefix + '_c' + i);
  const parts = cache.getAll(keys);
  const chunks = [];
  for (let i = 0; i < n; i++) {
    const part = parts[keyPrefix + '_c' + i];
    if (part === undefined || part === null) return null; // a chunk expired/evicted independently of the others - treat as a full miss and rebuild, rather than reassembling a corrupt/partial value
    chunks.push(part);
  }
  return chunks.join('');
}

/** Block -> Cluster -> [{name, code}] tree - unchanged external shape/behavior for every existing caller (SurveysCode.gs, Auth.gs, Markscode.gs, Setupblockspreadsheets.gs); now backed by getSchoolsData_ above instead of its own separate sheet read. */
function getLocationHierarchy_() {
  return getSchoolsData_().tree;
}

/**
 * One School Code's Category/Classes/Designations from the same "Schools"
 * data getLocationHierarchy_ uses - null if this school code isn't present
 * at all. Used by getSchoolCategoryCode_/getClassOptionsForSchool/
 * getDesignationOptionsForSchool (RegisterCode.gs) so those three share one
 * cached lookup instead of each scanning their own separate sheet.
 */
function getSchoolInfo_(schoolCode) {
  const code = normalizeCode_(schoolCode); // Markscode.gs
  if (!code) return null;
  return getSchoolsData_().infoByCode[code] || null;
}

// ============================================================
// ROLE ROSTER (Responders: Email | Role) - used across ALL surveys
// ============================================================

/** Builds { email(lowercased): [role, role, ...] } from the Responders sheet. Cached. */
/** Builds { email(lowercased): [designation/role, ...] } from Responders - the UNION of a person's Designation (formal job title) and Role (additional assigned duty) columns, deduplicated case-insensitively. Either one is sufficient for any access check - see matchesRole_. Cached. */
function getEmailRoleMap_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'email_role_map_v1';
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  const map = {};
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL);
    const idxDesignation = findColumnIndexCI_(headers, CONFIG.COL_DESIGNATION);
    const idxRole = findColumnIndexCI_(headers, CONFIG.COL_ROLE);
    const idxPendingApproval = findColumnIndexCI_(headers, CONFIG.COL_PENDING_APPROVAL);
    if (idxEmail !== -1 && (idxDesignation !== -1 || idxRole !== -1)) {
      values.slice(CONFIG.HEADER_ROW).forEach(r => {
        const email = String(r[idxEmail] || '').trim().toLowerCase();
        if (!email) return;
        if (idxPendingApproval !== -1 && parseYesNo_(r[idxPendingApproval], false)) return; // self-registered, not yet reviewed - contributes no role
        const designationValues = idxDesignation !== -1 ? parseResponderRoleList_(r[idxDesignation]) : [];
        const roleValues = idxRole !== -1 ? parseResponderRoleList_(r[idxRole]) : [];
        const combined = [];
        designationValues.concat(roleValues).forEach(v => {
          if (!combined.some(x => x.toLowerCase() === v.toLowerCase())) combined.push(v);
        });
        if (combined.length > 0) {
          // A person can appear on multiple rows (once per school, per the
          // Marks Collection convention) - union across all their rows too,
          // not just overwrite with the last row seen.
          if (map[email]) {
            combined.forEach(v => {
              if (!map[email].some(x => x.toLowerCase() === v.toLowerCase())) map[email].push(v);
            });
          } else {
            map[email] = combined;
          }
        }
      });
    }
  }
  try { cache.put(cacheKey, JSON.stringify(map), CONFIG.CACHE_SECONDS); } catch (e) {}
  return map;
}

/**
 * Like getEmailRoleMap_/getRolesForEmail_, but keeps Designation and Role
 * as two SEPARATE lists instead of merging them - used when RECORDING who
 * responded (e.g. the Responses sheet's Designation/Role columns), where
 * the distinction matters. getRolesForEmail_'s merged list remains the
 * correct one for AUTHORIZATION checks (matchesRole_ etc.), where either
 * one qualifying is what matters, not which.
 */
function getDesignationAndRoleForEmail_(email) {
  const addr = String(email || '').trim().toLowerCase();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  const result = { designations: [], roles: [] };
  if (!sheet) return result;

  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  const idxDesignation = headers.indexOf(CONFIG.COL_DESIGNATION);
  const idxRole = headers.indexOf(CONFIG.COL_ROLE);
  const idxPendingApproval = headers.indexOf(CONFIG.COL_PENDING_APPROVAL);
  if (idxEmail === -1) return result;

  values.slice(CONFIG.HEADER_ROW).forEach(r => {
    if (String(r[idxEmail] || '').trim().toLowerCase() !== addr) return;
    if (idxPendingApproval !== -1 && parseYesNo_(r[idxPendingApproval], false)) return; // self-registered, not yet reviewed
    // A person can appear on multiple rows (once per school) - union
    // across all their rows, same convention as getEmailRoleMap_.
    if (idxDesignation !== -1) {
      parseResponderRoleList_(r[idxDesignation]).forEach(v => {
        if (!result.designations.some(x => x.toLowerCase() === v.toLowerCase())) result.designations.push(v);
      });
    }
    if (idxRole !== -1) {
      parseResponderRoleList_(r[idxRole]).forEach(v => {
        if (!result.roles.some(x => x.toLowerCase() === v.toLowerCase())) result.roles.push(v);
      });
    }
  });
  return result;
}

/** Returns the roles for an email as an array - [] if the email has no roles on file. */
function getRolesForEmail_(email) {
  return getEmailRoleMap_()[String(email || '').trim().toLowerCase()] || [];
}

/**
 * roleList (from a survey's or question's Audience column) is [] when open to
 * everyone. responderRoles is the array of roles the current person holds
 * (from Responders) - can be more than one. Matches on ANY overlap.
 */
function matchesRole_(roleList, responderRoles) {
  if (!roleList || roleList.length === 0) return true;
  if (!responderRoles || responderRoles.length === 0) return false;
  const lowerResponderRoles = responderRoles.map(r => r.toLowerCase());
  return roleList.some(r => lowerResponderRoles.includes(r.toLowerCase()));
}

/**
 * Splits a semicolon-separated multi-value cell (Surveys/Questions/Exams
 * "Designation" gate columns, Students.Subjects electives) into a trimmed,
 * non-empty array. Every multi-value column in this project now uses ";"
 * as its separator - see parseResponderRoleList_'s comment for why that's
 * a separate function rather than the same one.
 */
function parseRoleList_(v) {
  return String(v || '').split(';').map(s => s.trim()).filter(Boolean);
}

/**
 * Functionally identical to parseRoleList_ now that both separators are
 * ";" - kept as a separate name for the Responders sheet's own
 * Designation/Role/Assigned Subjects/Assigned Classes columns specifically,
 * since those get filled in via CHECKBOX questions on the self-referential
 * "Responders" survey (see Index.html's CHECKBOX handling, which joins
 * selected values with "; ") and historically used a different separator
 * than the admin-typed Designation gate columns - the two names still
 * document which KIND of column each call site is reading, even though
 * the parsing itself is now the same.
 */
function parseResponderRoleList_(v) {
  return String(v || '').split(';').map(s => s.trim()).filter(Boolean);
}

/** Minimal HTML-escaping for server-rendered plain-text messages (confirmEmailChange_'s landing page, etc. - SurveysCode.gs) - Apps Script has no built-in equivalent to Index.html's own client-side escapeHtml. */
function escapeHtmlServer_(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Data Collection Engine')
    .addItem('Show Live Responder Count for a Data Collection', 'showLiveResponderCountPrompt')
    .addSeparator()
    .addItem('Clear ALL Caches (everything, every sheet)', 'clearEverythingFromMenu_')
    .addSeparator()
    .addItem('Clear Data Collections/Questions/Options Cache', 'clearAllCachesFromMenu_')
    .addItem('Clear Marks Collection Cache', 'clearMarksCachesFromMenu_')
    .addItem('Clear BlockDataSheets Cache', 'clearBlockDataCacheFromMenu_')
    .addItem('Clear BlockMailRelays Cache', 'clearBlockRelayCacheFromMenu_')
    .addSeparator()
    .addItem('Clear "ConnectDIETChamba" Rate Limit for a Phone Number', 'clearMyDataRateLimitPrompt_')
    .addItem('Clear "register" Rate Limit for a Phone Number', 'clearRegisterRateLimitPrompt_')
    .addSeparator()
    .addItem('Show "ConnectDIETChamba" QR Code', 'showMyDataQrCode')
    .addSeparator()
    .addItem('Set Up "Finish Registering" Data Collection', 'setupRegisterSurvey_')
    .addItem('Show Pending Registrations', 'showPendingRegistrationsPrompt_')
    .addSeparator()
    .addItem('List Distinct Staff_Type Values (Teachers sheet)', 'listDistinctStaffTypesPrompt_')
    .addItem('Debug Person\'s Access', 'debugPersonAccessPrompt_')
    .addItem('Move "Teachers" Sheet to Separate Spreadsheet', 'migrateTeachersSheetPrompt_')
    .addItem('Build "TeacherLookup" Sheet (fast register lookup)', 'buildTeacherLookupSheetPrompt_')
    .addItem('Move "Schools" Sheet to Separate Spreadsheet', 'migrateSchoolsSheetPrompt_')
    .addItem('Migrate Exam Restriction Columns (Allowed/Restricted)', 'migrateExamRestrictionColumnsPrompt_')
    .addItem('Test "register" Command (dry run)', 'testRegisterLookupPrompt_')
    .addItem('Debug Last WhatsApp Message', 'debugLastRegisterAttemptPrompt_')
    .addSeparator()
    .addItem('Log In As... (Test Any Role)', 'showTestLoginDialog_')
    .addToUi();
}

/**
 * Menu helper (Data Collection Engine > Debug Person's Access) - looks up every
 * Responders row matching a typed email or name (partial match), and shows
 * exactly what's stored (Designation/Role/School Code/Block/Pending
 * Approval) plus who StaffTypeApprover says would approve them
 * (getApproverForStaffType_, RegisterCode.gs - the same lookup
 * findApproversFor_/isApproverMatch_, VerifyCode.gs, use). Use this to
 * check WHY someone isn't showing up as an expected approver, instead of
 * guessing from the sheet UI by eye.
 */
/**
 * Shared by the Sheets menu (debugPersonAccessPrompt_ below) and the
 * WhatsApp Admin Menu (handleAdminPersonAccess_, Auth.gs). Returns plain
 * text - callers decide how to show/title it.
 */
function buildPersonAccessReport_(queryRaw) {
  const query = String(queryRaw || '').trim().toLowerCase();
  if (!query) return 'No query entered.';

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return 'Responders sheet not found.';

  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  const idxName = headers.indexOf('Teaching_Staff_Name');
  const idxDesignation = headers.indexOf(CONFIG.COL_DESIGNATION);
  const idxRole = headers.indexOf(CONFIG.COL_ROLE);
  const idxSchool = findColumnIndexCI_(headers, 'UDISE_CODE');
  const idxBlock = findColumnIndexCI_(headers, 'Block_Name_&_Code');
  const idxPending = headers.indexOf(CONFIG.COL_PENDING_APPROVAL);

  const matches = values.slice(CONFIG.HEADER_ROW).filter(r => {
    const email = idxEmail !== -1 ? String(r[idxEmail] || '').toLowerCase() : '';
    const name = idxName !== -1 ? String(r[idxName] || '').toLowerCase() : '';
    const designation = idxDesignation !== -1 ? String(r[idxDesignation] || '').toLowerCase() : '';
    const role = idxRole !== -1 ? String(r[idxRole] || '').toLowerCase() : '';
    return email.includes(query) || name.includes(query) || designation.includes(query) || role.includes(query);
  });

  if (matches.length === 0) return 'No Responders row matches "' + query + '".';

  const lines = matches.map(r => {
    const designation = idxDesignation !== -1 ? String(r[idxDesignation] || '') : '';
    const role = idxRole !== -1 ? String(r[idxRole] || '') : '';
    const school = idxSchool !== -1 ? String(r[idxSchool] || '') : '';
    const block = idxBlock !== -1 ? String(r[idxBlock] || '') : '';
    const pending = idxPending !== -1 ? String(r[idxPending] || '') : '';

    // Who StaffTypeApprover says would approve THIS person, resolved from
    // their own School Code's Category - same lookup isApproverMatch_
    // (VerifyCode.gs) uses at runtime.
    const schoolCategoryCode = school ? getSchoolCategoryCode_(school) : ''; // Markscode.gs
    const values = parseResponderRoleList_(designation).concat(parseResponderRoleList_(role));
    let resolved = '';
    values.some(v => {
      let approverStaffType = '';
      if (schoolCategoryCode) {
        const staffType = normalizeToStaffType_(v, schoolCategoryCode); // RegisterCode.gs
        if (staffType) approverStaffType = getApproverForStaffType_(schoolCategoryCode, staffType); // RegisterCode.gs
      }
      // No School Code (BEEO/BPO/other admin-tier posts) or no school-based
      // match - same category-agnostic fallback resolveApproverDesignations_
      // (VerifyCode.gs) uses at runtime.
      if (!approverStaffType) approverStaffType = getApproverForStaffTypeAnyCategory_(v); // RegisterCode.gs
      if (!approverStaffType) return false;
      resolved = getStaffTypeLabel_(approverStaffType, schoolCategoryCode); // RegisterCode.gs - has a fallback for non-coded Approver values like "BEEO"/"BPO"; a bare translateStaffTypeToDesignation_ call would silently show "(not resolvable...)" for those even when the approver rule DID resolve
      return !!resolved;
    });
    const approverInfo = resolved || '(not resolvable - not in the Staff_Type vocabulary, or no StaffTypeApprover row for this Category/Staff_Type, or category-agnostic Staff Type)';

    return 'Name=' + (idxName !== -1 ? r[idxName] : '') + ' | Email=' + (idxEmail !== -1 ? r[idxEmail] : '') +
      '\nDesignation="' + designation + '" | Role="' + role + '" | School Code="' + school + '" | Block="' + block + '"' +
      (pending ? ' | Pending Approval="' + pending + '"' : '') +
      '\nApprover: ' + approverInfo;
  });

  return matches.length + ' row(s) matched:\n\n' + lines.join('\n\n---\n\n');
}

function debugPersonAccessPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Debug Person\'s Access', 'Enter their email, name, Designation, or Role (partial match is fine):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  ui.alert('Debug Person\'s Access', buildPersonAccessReport_(resp.getResponseText()), ui.ButtonSet.OK);
}

/**
 * Menu helper (Data Collection Engine > Test "register" Command) - runs the exact
 * same parsing/Teachers-sheet-lookup/Designation-translation/already-used
 * pipeline handleRegisterKeyword_ (Auth.gs) uses, against text you type in
 * here, WITHOUT sending any email or WhatsApp message and without writing
 * anything anywhere (lookupTeacherByNationalCode_/isNationalCodeAlreadyUsed_
 * are both read-only) - lets you dry-run a specific
 * "<code> <name> <email>" or plain "<email>" combination from the Sheets UI
 * instead of actually messaging the WhatsApp number and triggering a real
 * send.
 */
/**
 * Shared by the Sheets menu (testRegisterLookupPrompt_ below) and the
 * WhatsApp Admin Menu (handleAdminTestRegister_, Auth.gs). Returns plain
 * text - callers decide how to show/title it.
 */
function buildTestRegisterReport_(argTextRaw) {
  // Tolerates a leading "register " typed by habit (e.g. pasting the exact
  // WhatsApp message rather than just the part after the keyword) - stripped
  // before parsing so either form works here.
  const argText = String(argTextRaw || '').trim().replace(/^register\s+/i, '');
  const parsed = parseRegisterArgs_(argText); // Auth.gs
  if (!parsed) {
    return 'Not recognized - this doesn\'t match either accepted format:\nregister youremail@example.com\nor\nregister <code> <name> <email>';
  }

  const lines = ['Parsed as: ' + JSON.stringify(parsed)];
  if (parsed.code) {
    const lookup = lookupTeacherByNationalCode_(parsed.code, parsed.name); // RegisterCode.gs
    lines.push('Teachers-sheet lookup: ' + JSON.stringify(lookup));
    if (lookup.ok) {
      lines.push('Translated Designation: ' + translateStaffTypeToDesignation_(lookup.staffType, lookup.schoolCategoryCode)); // RegisterCode.gs
      lines.push('Already used?: ' + isNationalCodeAlreadyUsed_(parsed.code)); // RegisterCode.gs
    }
  } else {
    lines.push('(plain email format - no Teachers-sheet lookup happens)');
  }

  const report = lines.join('\n\n');
  Logger.log(report);
  return report;
}

function testRegisterLookupPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Test "register" Command (dry run)',
    'Enter the text after "register " exactly as you\'d message it - e.g.\nTP48476808 MANISH KUMAR manish@example.com\nor just\nyouremail@example.com',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  ui.alert('Test Result', buildTestRegisterReport_(resp.getResponseText()), ui.ButtonSet.OK);
}

/**
 * One-off diagnostic (Data Collection Engine > List Distinct Staff_Type Values) -
 * lists every distinct Staff_Type value on the Teachers sheet with a row
 * count for each, sorted by the numeric prefix where the value has one
 * (e.g. "6-Principal" before "20-TGT (NM)"). Needed to design the
 * Designation/Hierarchy vocabulary the "register <code> <name> <email>"
 * feature will use - there are too many distinct values across ~1,800
 * schools to enumerate by hand from a sample, and this project has no
 * direct way to read the full Teachers sheet outside the spreadsheet
 * itself. Also logged (Logger.log) in case the alert's text is too long
 * to read comfortably in the popup - View > Executions > this run > Logs.
 */
/**
 * Shared by the Sheets menu (listDistinctStaffTypesPrompt_ below) and the
 * WhatsApp Admin Menu (handleAdminStaffTypes_, Auth.gs). Returns plain text
 * (already includes the count in its own first line) - callers decide how
 * to show/title it.
 */
function buildDistinctStaffTypesReport_() {
  const sheet = getTeachersSheet_(); // RegisterCode.gs
  if (!sheet) return 'No "Teachers" sheet found.';

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idxStaffType = headers.indexOf('Staff_Type');
  if (idxStaffType === -1) return 'No "Staff_Type" column found on the Teachers sheet.';

  const values = sheet.getRange(2, idxStaffType + 1, sheet.getLastRow() - 1, 1).getValues();
  const counts = {};
  values.forEach(r => {
    const v = String(r[0] || '').trim();
    if (!v) return;
    counts[v] = (counts[v] || 0) + 1;
  });

  const sorted = Object.keys(counts).sort((a, b) => {
    const na = parseInt(a, 10), nb = parseInt(b, 10);
    if (!isNaN(na) && !isNaN(nb) && na !== nb) return na - nb;
    return a.localeCompare(b);
  });

  const lines = sorted.map(k => k + ' - ' + counts[k] + ' row(s)');
  const report = 'Distinct Staff_Type values (' + sorted.length + '):\n' + lines.join('\n');
  Logger.log(report);
  return report;
}

function listDistinctStaffTypesPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const report = buildDistinctStaffTypesReport_();
  ui.alert('Distinct Staff_Type Values', report, ui.ButtonSet.OK);
}

/**
 * Runs every cache-clearing function in the project together, so you don't
 * need to remember which sheet is covered by which specific function -
 * this is the "just make it work everywhere" option. Safe to run any time;
 * clearing a cache that didn't need clearing is harmless, just means the
 * next read for that data re-scans its sheet instead of hitting cache.
 */
function clearEverythingFromMenu_() {
  clearAllCaches_();
  clearMarksCaches_();
  try { clearBlockDataCache_(); } catch (e) {}
  try { clearBlockRelayCache_(); } catch (e) {}
  SpreadsheetApp.getActiveSpreadsheet().toast('All caches cleared across every sheet - changes will show up immediately.', 'Done', 5);
}

/**
 * Menu wrapper around clearAllCaches() - after editing Surveys, Questions,
 * or Options, click Data Collection Engine > Clear All Caches instead of waiting up
 * to 6 hours for the cache to refresh on its own, or opening the Apps
 * Script editor to run it manually. Shows a confirmation toast so a click
 * isn't just silent.
 */
function clearAllCachesFromMenu_() {
  clearAllCaches_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Data Collection/Question/Option caches cleared - changes will show up immediately.', 'Done', 5);
}

/**
 * Menu wrapper around clearMarksCaches() (defined in MarksCode.gs, same
 * project) - after editing Students, Subjects, Exams, or Responders, click
 * Data Collection Engine > Clear Marks Collection Caches for an instant refresh.
 */
function clearMarksCachesFromMenu_() {
  clearMarksCaches_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Marks Collection caches cleared - changes will show up immediately.', 'Done', 5);
}

/** Menu wrapper around clearBlockDataCache() (defined in MarksCode.gs) - after editing BlockDataSheets, click this for an instant refresh instead of waiting out the 30-minute cache. */
function clearBlockDataCacheFromMenu_() {
  clearBlockDataCache_();
  SpreadsheetApp.getActiveSpreadsheet().toast('BlockDataSheets cache cleared - changes will show up immediately.', 'Done', 5);
}

/** Menu wrapper around clearBlockRelayCache() - after editing BlockMailRelays, click this for an instant refresh instead of waiting out the 30-minute cache. */
function clearBlockRelayCacheFromMenu_() {
  clearBlockRelayCache_();
  SpreadsheetApp.getActiveSpreadsheet().toast('BlockMailRelays cache cleared - changes will show up immediately.', 'Done', 5);
}

function showLiveResponderCountPrompt() {
  requireEditorContext_();
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Live Responder Count', 'Enter the Data Collection ID to check:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const surveyId = resp.getResponseText().trim();
  const count = getActiveResponderCount(surveyId);
  ui.alert('Live Responders', count + ' responder(s) currently have "' + surveyId + '" open.', ui.ButtonSet.OK);
}

/**
 * Instantly clears the "ConnectDIETChamba" 10-minute rate-limit block for one phone
 * number - useful while testing, so you don't have to wait out the real
 * timer every time you re-message "ConnectDIETChamba" during development. This is
 * purely a testing convenience for YOUR OWN number - it doesn't touch the
 * underlying 3-strikes mechanism itself, which stays exactly as strict
 * for everyone else.
 */
function clearMyDataRateLimitPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Clear "ConnectDIETChamba" Rate Limit', 'Enter the phone number to unblock (any format - digits only matter):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const phone = normalizePhone_(resp.getResponseText()); // normalizePhone_ is in Auth.gs
  clearOtpAttempts_('mydata_keyword', phone); // clearOtpAttempts_ is in Auth.gs
  ui.alert('Done', 'Rate limit cleared for ' + phone + ' - you can message "ConnectDIETChamba" again immediately.', ui.ButtonSet.OK);
}

/**
 * Same idea as clearMyDataRateLimitPrompt_ above, just for the "register"
 * keyword's own separate rate-limit bucket (see handleRegisterKeyword_,
 * Auth.gs, which rate-limits under the 'register_keyword' purpose prefix -
 * a distinct bucket from "ConnectDIETChamba"'s, so clearing one never touches the
 * other's counter for the same phone number).
 */
function clearRegisterRateLimitPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Clear "register" Rate Limit', 'Enter the phone number to unblock (any format - digits only matter):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const phone = normalizePhone_(resp.getResponseText()); // normalizePhone_ is in Auth.gs
  clearOtpAttempts_('register_keyword', phone); // clearOtpAttempts_ is in Auth.gs
  ui.alert('Done', 'Rate limit cleared for ' + phone + ' - you can message "register youremail@example.com" again immediately.', ui.ButtonSet.OK);
}

// ============================================================
// CACHE INVALIDATION
// ============================================================

function clearAllCaches() { requireEditorContext_(); return clearAllCaches_(); } // Utilities.js - editor/menu entry point; code calls clearAllCaches_ directly
function clearAllCaches_() {
  const cache = CacheService.getScriptCache();
  cache.remove('schools_data_v1');
  cache.remove('email_role_map_v1');
  cache.remove('whatsapp_number_map_v1');
  cache.remove('staff_type_approver_rows_v1'); // getStaffTypeApproverRows_, RegisterCode.gs
  cache.remove('responders_by_school_v1'); // getRespondersBySchoolForRegistrationStatus_, ReportsCode.gs - so a just-completed registration shows up immediately on the Registration Status report

  // survey_def_ is cached per-survey, so loop over every SurveyID currently in
  // the Surveys sheet (active or not) and clear each one.
  try {
    const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
    const values = sheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idx = headers.indexOf('SurveyID');
    if (idx !== -1) {
      values.slice(CONFIG.HEADER_ROW).forEach(r => {
        const surveyId = String(r[idx] || '').trim();
        if (!surveyId) return;
        cache.remove('survey_def_' + surveyId);
        cache.remove('response_ss_id_' + surveyId); // SurveysCode.gs's getRecordedResponseSpreadsheetId_ cache
      });
    }
  } catch (e) {
    Logger.log('Could not clear per-survey caches: ' + e);
  }

  Logger.log('Caches cleared for all surveys.');
}

/**
 * A single project can only have ONE function literally named onEdit(e) -
 * Apps Script recognizes it as a "simple trigger" by name alone, and a
 * second same-named function in another .gs file (e.g. MarksCode.gs) would
 * silently win or lose depending on file load order, with no error either
 * way. So this one function handles cache invalidation for BOTH the
 * Survey Engine's sheets AND the Marks Collection module's sheets -
 * MarksCode.gs intentionally does NOT define its own onEdit; it only
 * exposes bumpMarksCacheEpoch_(), which this calls.
 */
function onEdit(e) {
  try {
    const sheetName = e.range.getSheet().getName();
    const cache = CacheService.getScriptCache();
    if (sheetName === CONFIG.RESPONDERS_SHEET_NAME) {
      cache.remove('email_role_map_v1');
      cache.remove('whatsapp_number_map_v1');
    } else if ([CONFIG.SURVEYS_SHEET_NAME, CONFIG.QUESTIONS_SHEET_NAME, CONFIG.OPTIONS_SHEET_NAME].includes(sheetName)) {
      // These are cached per-survey (survey_def_<id>), and we don't know which
      // SurveyID this particular edit affects, so there's no single targeted
      // key to remove here. Definitions simply refresh on their own within
      // CACHE_SECONDS: for an instant refresh right now instead, run
      // clearAllCaches() from the editor's function dropdown.
    } else if (sheetName === CONFIG.SCHOOLS_SHEET_NAME) {
      cache.remove('schools_data_v1');
    } else if (sheetName === STAFF_TYPE_APPROVER_SHEET_) { // RegisterCode.gs
      cache.remove('staff_type_approver_rows_v1');
    }

    // Marks Collection module (MarksCode.gs) - Students/Subjects/Responders
    // changes should refresh the marks-scoped caches (student rosters,
    // subjects-per-exam, role scope) immediately rather than waiting out
    // MARKS_CONFIG.CACHE_SECONDS (15 min). Responders is already handled
    // above for the survey engine's own cache; it also needs the marks
    // epoch bumped here since Assigned Classes/Sub_Taught/UDISE_CODE
    // live on the same sheet.
    if (typeof MARKS_CONFIG !== 'undefined') {
      const marksWatchedSheets = [MARKS_CONFIG.STUDENTS_SHEET, MARKS_CONFIG.SUBJECTS_SHEET, CONFIG.RESPONDERS_SHEET_NAME];
      if (marksWatchedSheets.indexOf(sheetName) !== -1) {
        bumpMarksCacheEpoch_();
      }
    }
  } catch (err) {}
}

// ============================================================
// SMALL HELPERS
// ============================================================

/**
 * Guard for admin/maintenance functions meant to be run only from the
 * Apps Script editor's Run dropdown, the spreadsheet menu, or the
 * TestLogin dialog. Every top-level function WITHOUT a trailing "_" can be
 * called by anyone through google.script.run from any page this public
 * (ANYONE_ANONYMOUS, executes-as-deployer) web app serves, so those
 * functions call this first. In the editor/menu/dialog the active user is
 * the person running it, same as the effective user. In an anonymous web
 * call the active user is blank. Do NOT call this from anything a web page,
 * doGet/doPost, or a time-driven trigger reaches - the active user can be
 * blank there too, and the call would fail.
 */
function requireEditorContext_() {
  const active = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const effective = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (!active || active !== effective) {
    throw new Error('This function can only be run from the Apps Script editor or the spreadsheet menu.');
  }
}

/**
 * Guard for time-driven trigger handlers, which must stay callable by name
 * (ScriptApp.newTrigger) and therefore can't end in "_". A real trigger
 * run passes an event object whose triggerUid matches one of this
 * project's own triggers; anything else (e.g. an anonymous
 * google.script.run call) must pass requireEditorContext_ instead. Code
 * that needs the handler's work from inside another trigger calls the
 * handler's "_" twin directly, not the public handler.
 */
function requireTriggerOrEditor_(e) {
  const uid = e && e.triggerUid ? String(e.triggerUid) : '';
  if (uid && ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === uid)) return;
  requireEditorContext_();
}

/**
 * Standard Apps Script HTML-include pattern - lets one HtmlService
 * template pull in another file's raw content at template-evaluation
 * time (server-side, once, when the page is first served), so
 * client-side HTML/CSS/JS can be organized into separate source files
 * (e.g. LocationPicker.html) while still producing a single flat page at
 * runtime - the browser never knows the source was split up. Used from a
 * scriptlet like <?!= include_('LocationPicker') ?>.
 */
function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Lightweight PropertiesService-based mutex - deliberately NOT
 * LockService.getScriptLock() (2026-09-10, "received this message in
 * exam data entry screen" - a live Teacher hit "Could not update the
 * roster right now - another save is in progress" while saving marks,
 * root-caused via the code, not guessed: ensureRosterRows_ (Markscode.gs)
 * takes the SAME global script lock for its own brief roster-row check,
 * with only a 10-second lock.waitLock - but this project's 3 background
 * auto-resume triggers (generateDummyMarksAllBlocksAutoResume,
 * GenerateDummyMarks.gs; backfillAllMarksRollupsAutoResume/
 * backfillAllDistrictRollupsAutoResume, ReportsCode.gs) were ALL also
 * taking that exact same global lock for their ENTIRE run - up to several
 * minutes each, every ~10 minutes - which is completely unrelated to a
 * Teacher's own save, but blocked it anyway purely because both used the
 * one project-wide lock. Those 3 callers now use this instead - a plain
 * Script Property flag scoped to their OWN key, so they never contend
 * with a live marks save (or each other's unrelated concerns) again.
 * `staleMs` self-heals a flag left behind by an execution that was killed
 * outright (timeout, quota) rather than reaching its own `finally` - past
 * that age the flag is treated as abandoned, not a real lock.
 */
function tryAcquirePropertyLock_(propKey, staleMs) {
  const props = PropertiesService.getScriptProperties();
  const existing = Number(props.getProperty(propKey) || '0');
  if (existing && Date.now() - existing < staleMs) return false;
  props.setProperty(propKey, String(Date.now()));
  return true;
}
function releasePropertyLock_(propKey) {
  PropertiesService.getScriptProperties().deleteProperty(propKey);
}

function mustGetSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

function colIndexes_(headers, names) {
  const idx = {};
  names.forEach(n => {
    const i = headers.indexOf(n);
    if (i === -1) throw new Error('Column not found: "' + n + '". Headers found: ' + headers.join(' | '));
    idx[n] = i;
  });
  return idx;
}

/**
 * Validation rules for survey questions are stored as ONE encoded string
 * in the Questions sheet's optional "Validation" column - keeps the
 * schema simple (no extra column per rule type) while still supporting
 * different rules per question Type:
 *   NUMBER: "min:X;max:Y" (range) OR "mobile" (10-digit Indian mobile
 *     format, starts 6-9) - mutually exclusive, only one ever applies
 *   DATE: "min:YYYY-MM-DD;max:YYYY-MM-DD" (either side optional)
 *   TEXT: "email" (validate as an email address)
 *   Any other type, or a blank cell: no extra validation beyond Required.
 * If your Questions sheet doesn't have a "Validation" column at all,
 * every question simply has no extra validation - same "missing optional
 * column = fully open" convention used everywhere else in this project.
 */
function encodeValidationRule_(rule) {
  if (!rule) return '';
  if (rule.mobile) return 'mobile';
  if (rule.email) return 'email';
  const parts = [];
  if (rule.min !== undefined && rule.min !== '' && rule.min !== null) parts.push('min:' + rule.min);
  if (rule.max !== undefined && rule.max !== '' && rule.max !== null) parts.push('max:' + rule.max);
  return parts.join(';');
}

/** Parses the Validation column's encoded string back into a structured rule object ({mobile:true} / {email:true} / {min,max}), or null if blank/not recognized. */
function parseValidationRule_(raw) {
  const s = String(raw || '').trim();
  if (!s) return null;
  if (s === 'mobile') return { mobile: true };
  if (s === 'email') return { email: true };
  const rule = {};
  s.split(';').forEach(part => {
    const kv = part.split(':');
    if (kv[0] === 'min' && kv[1] !== undefined) rule.min = kv[1];
    if (kv[0] === 'max' && kv[1] !== undefined) rule.max = kv[1];
  });
  return Object.keys(rule).length ? rule : null;
}

/**
 * Validates one answer against its question's parsed rule - returns null
 * if valid (or blank - a blank answer is the Required check's job, not
 * this one's), or a short error phrase (e.g. "must be at least 5") if
 * not. Called server-side in submitSurveyResponse (SurveysCode.gs) - that
 * is what actually enforces this; Index.html mirrors the same logic
 * client-side purely for instant feedback before a round trip.
 */
function validateAnswerAgainstRule_(type, rule, value) {
  const v = String(value || '').trim();
  if (!rule || !v) return null;

  if (rule.mobile) {
    return /^[6-9]\d{9}$/.test(v) ? null : 'must be a valid 10-digit mobile number';
  }
  if (rule.email) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v) ? null : 'must be a valid email address';
  }
  if (type === 'NUMBER') {
    const n = Number(v);
    if (isNaN(n)) return 'must be a number';
    if (rule.min !== undefined && n < Number(rule.min)) return 'must be at least ' + rule.min;
    if (rule.max !== undefined && n > Number(rule.max)) return 'must be at most ' + rule.max;
    return null;
  }
  if (type === 'DATE') {
    if (rule.min && v < rule.min) return 'must be on or after ' + rule.min;
    if (rule.max && v > rule.max) return 'must be on or before ' + rule.max;
    return null;
  }
  return null;
}

/**
 * Compact identity summary for the "Name, (Designation), School (Code),
 * Block, Chamba" strip shown below the org header on every app, once
 * verified. Reuses getRoleScope_ (MarksCode.gs) - the same source Marks
 * Collection's own detailed welcome screen already draws from - just
 * condensed to the FIRST/primary Designation and School rather than
 * listing every assignment someone holds. Returns null if this email has
 * no Responders row at all (an unrecognized identity, or a District-level
 * admin/verifier with no row) - the strip is simply omitted client-side
 * in that case.
 *
 * cluster/categoryCode/assignedClasses (2026-08-31) - added alongside the
 * display fields above so Index.html can proactively warn a responder
 * BEFORE they fill out a data collection form that its own Blocks/
 * Clusters/Schools/School Categories/Classes restrictions (Data Collection
 * Builder, Buildercode.gs) don't cover their primary school - a client-side
 * mirror of checkSurveyRestrictions_ (SurveysCode.gs), same "UX
 * convenience, server still re-checks for real" relationship
 * updateExamRestrictionGate_ (MarksIndex.html) has to examLocationEligible_.
 * Only ever the PRIMARY (first) school assignment, same as schoolName/
 * schoolCode/block above - a genuinely precise check needs every school a
 * multi-school responder holds, which is what the server-side check
 * actually does; this is deliberately just a heads-up, not the authority.
 */
function getResponderIdentitySummary_(email) {
  const scope = getRoleScope_(email); // MarksCode.gs
  if (!scope || !scope.name) return null;

  const designation = scope.designations[0] || scope.assignedRoles[0] || '';
  let schoolName = '', schoolCode = '', block = '', cluster = '', categoryCode = '', assignedClasses = [];
  if (scope.schoolAssignments.length > 0) {
    schoolCode = scope.schoolAssignments[0].schoolCode;
    const meta = getSchoolMeta_(schoolCode); // MarksCode.gs
    schoolName = meta.name;
    block = meta.block;
    cluster = meta.cluster;
    categoryCode = getSchoolCategoryCode_(schoolCode) || ''; // RegisterCode.gs
    assignedClasses = scope.schoolAssignments[0].assignedClasses || [];
  } else if (scope.blocks.length > 0) {
    block = scope.blocks[0];
  }

  return {
    name: scope.name, designation: designation, schoolName: schoolName, schoolCode: schoolCode, block: block,
    cluster: cluster, categoryCode: categoryCode, assignedClasses: assignedClasses
  };
}

// ============================================================
// ACTIVITY LOG (2026-09-05) - a single central record of "completed" actions
// responders take across the whole system (login, marks saved, survey
// submitted, registration/profile edit approved, response verified/
// rejected, admin cache/rate-limit clears). Deliberately does NOT cover
// pure WhatsApp menu-navigation taps (opening a menu/submenu without
// completing anything) - that would dwarf real activity in row volume
// across ~1800 schools; a fast-follow if ever wanted. Viewed via Reports.html's
// "Activity Log" tab (getActivityLog, ReportsCode.gs), gated to District
// Administrator/Survey Creator/Super User.
// ============================================================

const ACTIVITY_LOG_CONFIG = {
  SHEET_NAME: 'ActivityLog',
  HEADERS: ['Timestamp', 'Action Type', 'Email', 'Name', 'Designation', 'Phone', 'School Code', 'School Name', 'Block', 'Details']
};

/** Same insert-if-missing pattern as getOrCreateDeviceTokensSheet_ (Auth.gs)/getOrCreateMarksSheet_ (Markscode.gs) - always the CENTRAL spreadsheet, never per-Block, since the whole point is one place to browse every responder's activity. */
function getOrCreateActivityLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ACTIVITY_LOG_CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ACTIVITY_LOG_CONFIG.SHEET_NAME);
    sheet.appendRow(ACTIVITY_LOG_CONFIG.HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

const ACTIVITY_TYPES = {
  LOGIN_VERIFIED: 'LOGIN_VERIFIED',
  ADMIN_CACHE_CLEARED: 'ADMIN_CACHE_CLEARED',
  ADMIN_RATE_LIMIT_CLEARED: 'ADMIN_RATE_LIMIT_CLEARED',
  REGISTRATION_REQUESTED: 'REGISTRATION_REQUESTED',
  EMAIL_CHANGE_REQUESTED: 'EMAIL_CHANGE_REQUESTED',
  EMAIL_CHANGE_CONFIRMED: 'EMAIL_CHANGE_CONFIRMED',
  SURVEY_SUBMITTED: 'SURVEY_SUBMITTED',
  PROFILE_EDIT_SUBMITTED: 'PROFILE_EDIT_SUBMITTED',
  PROFILE_EDIT_AUTO_APPLIED: 'PROFILE_EDIT_AUTO_APPLIED',
  REGISTRATION_APPROVED: 'REGISTRATION_APPROVED',
  PROFILE_EDIT_APPROVED: 'PROFILE_EDIT_APPROVED',
  RESPONSE_VERIFIED: 'RESPONSE_VERIFIED',
  RESPONSE_REJECTED: 'RESPONSE_REJECTED',
  MARKS_SAVED: 'MARKS_SAVED'
};

/**
 * Best-effort activity logger - NEVER throws, NEVER blocks the caller's
 * real business transaction (this is telemetry, not part of any write's
 * correctness - every call site is a fire-and-forget, no return value
 * used). `details` fields already known at the call site (a `scope` from
 * requireVerifiedScope_/getRoleScope_, or a `verifier` from
 * getVerifierIdentity_) should be passed straight through to avoid a
 * redundant getResponderIdentitySummary_ lookup; only missing pieces get
 * backfilled from `email`.
 */
function logActivity_(actionType, details) {
  try {
    details = details || {};
    const email = String(details.email || '').trim().toLowerCase();
    let name = details.name || '', designation = details.designation || '',
        schoolCode = details.schoolCode || '', schoolName = details.schoolName || '',
        block = details.block || '';

    if (email && (!name || !schoolCode || !block)) {
      const summary = getResponderIdentitySummary_(email);
      if (summary) {
        name = name || summary.name;
        designation = designation || summary.designation;
        schoolCode = schoolCode || summary.schoolCode;
        schoolName = schoolName || summary.schoolName;
        block = block || summary.block;
      }
    }

    getOrCreateActivityLogSheet_().appendRow([
      new Date(), actionType, email, name, designation,
      details.phone || '', schoolCode, schoolName, block, details.details || ''
    ]);
  } catch (e) {
    try { Logger.log('logActivity_ failed for ' + actionType + ': ' + e); } catch (e2) {}
  }
}

function parseBool_(v) {
  if (typeof v === 'boolean') return v;
  return String(v || '').trim().toUpperCase() === 'TRUE';
}

function stripTime_(d) {
  const c = new Date(d);
  c.setHours(0, 0, 0, 0);
  return c;
}

function formatDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd-MMM-yyyy');
}

// ============================================================
// BLOCK DATA SPREADSHEET PROVISIONING (one-time setup helper)
// ============================================================
// Run manually from the Apps Script editor's function dropdown - NOT called
// by any web app request. Automates steps 1, 2, and 4 of migrating a Block
// onto its own spreadsheet (see conversation notes): creates a new
// standalone Google Sheet per Block, adds a "Students" tab with the right
// header row, and shares it with whichever extra accounts you list below.
// Step 3 (copying that Block's actual student ROWS across from the central
// Students sheet) and step 5 (adding the resulting Spreadsheet ID as a row
// in BlockDataSheets to actually switch that Block over) are deliberately
// left manual - this only provisions empty, ready-to-use files.
//
// USAGE:
//   createBlockDataSpreadsheets(['Hardaspura'])   -> just one Block (recommended - onboard incrementally, same as BlockMailRelays)
//   createBlockDataSpreadsheets(['Hardaspura','Bhattiyat'])  -> a few at once
//   createBlockDataSpreadsheets()                 -> ALL Blocks found in the location hierarchy (Schools) - only once you're ready to provision everything
//
// After running, check the "BlockDataSheets_Provisioned" sheet (created in
// THIS spreadsheet) for each Block's new Spreadsheet ID and URL - review it,
// copy that Block's row into BlockDataSheets (Block | Spreadsheet ID) when
// you're ready to actually cut that Block over, and separately copy its
// student rows from the central Students sheet into the new file's
// Students tab (step 3 - not automated, since you may want to
// review/clean the data during that copy rather than blindly duplicate it).

const BLOCK_PROVISIONING_CONFIG = {
  // Add any extra Google account email(s) that should also get edit access
  // to every newly created Block spreadsheet, beyond whichever account runs
  // this function (that account is the file's owner automatically - no
  // action needed for it). Leave empty ([]) if no one else needs access yet.
  SHARE_WITH_EDITORS: [],
  STUDENTS_HEADER: ['Student ID', 'Name', 'School Code', 'Roll Number', 'Class', 'Section', 'Gender', 'Subjects', 'Status', 'Summer/Winter', 'Father Name'],
  SUMMARY_SHEET_NAME: 'BlockDataSheets_Provisioned'
};

/**
 * Creates one new standalone spreadsheet per Block name given (or every
 * Block in the location hierarchy if none given), each with a "Students"
 * tab pre-headered and ready for step 3 (copying that Block's rows in).
 * Returns the same summary array that gets written to
 * BlockDataSheets_Provisioned, in case you want to inspect it directly
 * from the editor's execution log instead of the sheet.
 */
function createBlockDataSpreadsheets(blockNames) {
  requireEditorContext_();
  const blocks = (blockNames && blockNames.length) ? blockNames : getAllBlockNames_();
  if (!blocks.length) {
    Logger.log('No Blocks found - nothing to provision. Pass an explicit array, e.g. createBlockDataSpreadsheets(["Hardaspura"]).');
    return [];
  }

  const results = [];
  blocks.forEach(block => {
    try {
      const ss = SpreadsheetApp.create('Marks Data - ' + block);

      const studentsSheet = ss.getSheets()[0];
      studentsSheet.setName('Students');
      studentsSheet.getRange(1, 1, 1, BLOCK_PROVISIONING_CONFIG.STUDENTS_HEADER.length)
        .setValues([BLOCK_PROVISIONING_CONFIG.STUDENTS_HEADER]);
      studentsSheet.setFrozenRows(1);

      BLOCK_PROVISIONING_CONFIG.SHARE_WITH_EDITORS.forEach(email => {
        try { ss.addEditor(email); } catch (e) { Logger.log('Could not share "' + ss.getUrl() + '" with ' + email + ': ' + e); }
      });

      results.push({ block: block, spreadsheetId: ss.getId(), url: ss.getUrl(), status: 'created' });
      Logger.log('Created for Block "' + block + '": ' + ss.getUrl());
    } catch (e) {
      results.push({ block: block, spreadsheetId: '', url: '', status: 'FAILED: ' + e });
      Logger.log('FAILED for Block "' + block + '": ' + e);
    }
  });

  writeProvisioningSummary_(results);
  Logger.log('Done. Review the "' + BLOCK_PROVISIONING_CONFIG.SUMMARY_SHEET_NAME + '" sheet in this spreadsheet for every Block\'s new Spreadsheet ID and URL.');
  return results;
}

/** Unique Block names from the shared location hierarchy (Schools) - the same source populateBlocks() in the survey/marks UI already draws from. */
function getAllBlockNames_() {
  const tree = getLocationHierarchy_();
  return Object.keys(tree);
}

/** Appends this run's results to a running log sheet, rather than overwriting it, so re-running for additional Blocks later doesn't lose earlier provisioning records. */
function writeProvisioningSummary_(results) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(BLOCK_PROVISIONING_CONFIG.SUMMARY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(BLOCK_PROVISIONING_CONFIG.SUMMARY_SHEET_NAME);
    sheet.appendRow(['Block', 'Spreadsheet ID', 'URL', 'Status', 'Created On']);
    sheet.setFrozenRows(1);
  }
  const now = new Date();
  results.forEach(r => sheet.appendRow([r.block, r.spreadsheetId, r.url, r.status, now]));
}