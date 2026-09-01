/**
 * ============================================================
 * MARKS COLLECTION MODULE (MarksCode.gs)
 * ============================================================
 * Add this as a SECOND .gs file in the SAME Apps Script project as your
 * existing survey engine (Code.gs). It reuses that project's Email OTP,
 * WhatsApp OTP, Responders roster, and MSG91 webhook as-is - do not duplicate
 * those functions here, and do not deploy this as a separate project (only
 * one webhook can be registered against your WhatsApp Business number).
 *
 * ALSO REQUIRED:
 * 1. Add file "MarksIndex.html" (provided alongside this file) to the
 *    project via File > New > HTML file, named exactly "MarksIndex".
 * 2. Make sure you're using the current Code.gs (provided alongside this
 *    file) - its doGet(e) already branches on ?app=marks to serve this
 *    module. See the "DOGET ROUTING" comment block below for reference if
 *    you're merging this into a hand-edited copy instead.
 * 3. Add THREE new sheets to your spreadsheet: "Students", "Subjects",
 *    "Exams" - column layouts are documented above each reader function
 *    below. School data is NOT duplicated here - it reuses your existing
 *    Block/Cluster/School Name/School Code sheet (Schools) via the same
 *    getLocationHierarchy_() your survey engine already uses.
 * 4. Your EXISTING "Responders" sheet's Role column is now split into two -
 *    Designation (the person's formal job title) and Role (an ADDITIONAL
 *    duty assigned to them, e.g. a Teacher covering surveys/marks for
 *    their Principal). Either one is sufficient to pass any role check
 *    below or in Code.gs - see CONFIG.COL_DESIGNATION/COL_ROLE. Also add
 *    these columns (safe - unused columns are already ignored by Code.gs):
 *      School Code | Block | Assigned Classes | Assigned Subjects
 *    - School Code: required for School Head / Teacher roles (which
 *      school(s) they belong to). A person scoped to more than one school
 *      (a Teacher covering two schools, say) gets ONE ROW PER SCHOOL - same
 *      Email, different School Code each time - NOT a multi-value list
 *      in a single cell. This is deliberate: it lets Assigned Classes /
 *      Assigned Subjects differ per school too, since each row carries its
 *      own values (e.g. Class 9 English at School A, Class 10 Maths at
 *      School B - two rows, two completely different restrictions).
 *      Designation/Role can be repeated identically on every row for that
 *      person, or left on just one row - it's read across all their rows
 *      either way.
 *    - Block: required for Block Officer role (which block they oversee).
 *    - Assigned Classes / Assigned Subjects: optional, Teacher role only.
 *      Semicolon-separated WITHIN a row (e.g. "6; 7; 8" / "MATH; SCI") -
 *      that separation is for multiple classes/subjects at the SAME
 *      row's school (same "blank means everyone/everything" convention as
 *      the rest of this project).
 *
 * ROLE PERMISSIONS (matched against the UNION of Designation + Role in
 * Responders - either one is sufficient):
 *   District Administrator - view + enter, any school, any class
 *   Block Officer           - view only, schools within their own Block
 *   School Head              - view + enter, own School Code(s), any class
 *   Teacher                  - view + enter, own School Code(s), restricted
 *                               to Assigned Classes / Assigned Subjects if set
 *   Viewer                   - view only, own School Code(s) or Block if set,
 *                               otherwise no access
 *
 * STORAGE:
 * One sheet per Class ("Marks_Class<N>"), holding every exam's marks for
 * every school in that class - 12 sheets total (Class 1-12) rather than one
 * per Exam x Class combination. Each row is keyed by Student + Exam (a
 * student gets one row per exam they've been marked for), so switching
 * exams within a class just adds rows, not new sheets.
 *
 * STUDENT SUBJECT ENROLLMENT (electives):
 * Not every student in a class takes every subject assigned to that class -
 * some subjects are electives with individual student choices. This is
 * handled with two small additive columns rather than a new sheet:
 *   - Subjects sheet gets a "Compulsory" column (Yes/No). Yes = every
 *     active student in the listed Classes takes it automatically.
 *   - Students sheet gets a "Subjects" column - semicolon-separated Subject
 *     Codes for that student's ELECTIVES ONLY (e.g. "PHY; CHEM; MATH").
 *     Compulsory subjects don't need to be listed here.
 * A student's effective subject list = every Compulsory subject for their
 * Class, plus whatever's in their own Subjects cell. Matched case-
 * insensitively, same convention as Assigned Classes/Assigned Subjects.
 */

const MARKS_CONFIG = {
  STUDENTS_SHEET: 'Students',     // Student ID | Roll Number | Name | School Code | Class | Section | Gender | Status | Subjects (electives, semicolon-separated Subject Codes)
  SUBJECTS_SHEET: 'Subjects',     // Subject Code | Subject Name | Short Name | Classes (semicolon-separated, e.g. "6; 7; 8") | Compulsory (Yes/No) | Stream | <Exam Name 1> | <Exam Name 2> | ... - one row per subject; each exam gets its own column (headed with that exam's exact name) holding that subject's Maximum Marks for that exam, blank = not offered in that exam
  EXAMS_SHEET: 'Exams',           // Exam ID | Exam Name | Academic Session | Max Marks Default | Active | Last Date | Designation (semicolon-separated, blank = open to all who are otherwise scoped in - see examEligible_) | Title (optional, public-facing name shown to responders instead of Exam Name - same convention as Surveys.Title) | Schools/Blocks/Clusters/Classes/School Categories (each semicolon-separated, blank = no restriction on that dimension - see examLocationEligible_; hard-blocks loading the grid at all, unlike Designation - School Categories holds raw School_Category_Code values, e.g. "1", "5", "7", NOT the readable School_Category_Label text from the "Categories" sheet) | Subjects (semicolon-separated Subject Codes or Names, blank = every subject - see filterSubjectsForExam_; narrows which subject columns appear, doesn't block loading)
  MARKS_SHEET_PREFIX: 'Marks_',
  MARKS_META_COLS: ['Student ID', 'Student Name', 'School Code', 'School Name', 'Block', 'Cluster', 'Section', 'Gender', 'Status'],
  EXAM_COLS: ['Exam ID', 'Exam Name'],
  MARKS_TRAILER_COLS: ['Last Updated By', 'Last Updated On'],
  MAX_CLASS: 12,
  // Applies to every marks-related cache (student roster/class-section
  // index, subjects-per-exam, role scope). Kept shorter than the survey
  // engine's 6-hour cache (CONFIG.CACHE_SECONDS in Code.gs) since roster/
  // assignment data can change more actively during an exam window. Run
  // clearMarksCaches() from the editor for an instant refresh after editing
  // Students/Subjects/Responders rather than waiting this out.
  CACHE_SECONDS: 900,
  // Non-numeric values that are just as valid as a mark in 0..Maximum Marks.
  // Stored in the sheet with this exact casing regardless of how the
  // responder typed/pasted it (matched case-insensitively).
  STATUS_VALUES: ['Pending', 'Absent', 'Migrated', 'Leave'],
  ROLES: {
    DISTRICT_ADMIN: 'District Administrator',
    BLOCK_OFFICER: 'Block Officer',
    SCHOOL_HEAD: 'School Head',
    TEACHER: 'Teacher',
    VIEWER: 'Viewer'
  },
  // Alternate role-text spellings that should count as holding the role
  // above (case-insensitive, checked in scopeHasRole_). Your Responders Role
  // column uses "Principal" rather than "School Head" - added here rather
  // than renaming SCHOOL_HEAD outright, so either spelling keeps working.
  // Add more aliases here if other role-name variants show up.
  // Every Designation string the self-register flow's translateStaffTypeToDesignation_
  // (RegisterCode.gs) can actually produce needs an entry here, or that
  // person silently gets ZERO Marks Collection access for their own school -
  // scopeHasRole_ only does exact (case-insensitive) matches, no substring/
  // fuzzy matching. 2026-08-29: translateStaffTypeToDesignation_ stopped
  // translating/grouping (now just strips the raw Staff_Type's leading
  // "<code>-" - "17-JBT" -> "JBT", not "JBT (Junior Basic Teacher)"; every
  // TGT variant keeps its own distinct code-stripped label instead of
  // collapsing into one "Trained Graduate Teacher (TGT)"; "6-Principal"
  // strips to plain "Principal" regardless of School Category now, the old
  // category-5 "Principal (Cluster School)" special case is gone) - updated
  // below to match. Listed exhaustively rather than patched one string at a
  // time as each one surfaces (found via two separate live bugs already
  // this project: 'Principal (Cluster School)' then 'Trained Graduate
  // Teacher (TGT)').
  ROLE_ALIASES: {
    // Whole-school access, same as an actual Principal - covers every
    // "heads this school (or cluster)" post (Vice-Principal included -
    // deputy head, same scope).
    'School Head': ['Principal', 'Vice-Principal', 'Head Teacher', 'Head Master', 'Centre Head Teacher'],
    // Restricted to own School+Class+Subject, same as an actual Teacher -
    // every subject/classroom teaching post code-stripped Staff_Type can
    // produce (every "N-<name>" Teachers-sheet code except Head Teacher/
    // Vice-Principal/Head Master/Centre Head Teacher/Principal above).
    // Art & Craft/Home Science/Music get a " Teacher" suffix from
    // stripStaffTypeCode_ (RegisterCode.gs, 2026-08-29) - listed here with
    // that suffix already applied, same as PTA/SMC's own suffix wouldn't
    // change their (deliberately absent) entry below.
    'Teacher': ['TGT (ART)', 'TGT (M)', 'TGT (NM)', 'Language Teacher', 'Shastri', 'Drawing Master', 'PET', 'DPE',
      'IT Teacher', 'Art & Craft Teacher', 'Yoga Teacher', 'Home Science Teacher', 'Music Teacher', 'Urdu Teacher', 'Punjabi Teacher',
      'Special Educator', 'Other Teacher', 'Lecturer', 'Lecturer (School New)', 'JBT', 'NTT'],
    // District-wide academic/administrative posts (DISTRICT_WIDE_DESIGNATIONS_,
    // RegisterCode.gs) - not tied to any single School Code/Block, so
    // treated as view-only everywhere rather than District Administrator's
    // full view+enter - see canView_'s Viewer branch below, which grants
    // district-wide access specifically when a Viewer has neither a School
    // Code nor a Block on file (true for these posts, since they never go
    // through the Location picker at all - see isDistrictWideDesignation_).
    // BEEO/BPO (BLOCK_WIDE_DESIGNATIONS_) and Principal Cluster School
    // (CLUSTER_WIDE_DESIGNATIONS_, RegisterCode.gs) are listed here too,
    // 2026-09-01 - each gets view-only access scoped to their OWN Block/
    // Cluster instead of the whole district, per canView_'s Viewer branch.
    // BPO used to be its own 'Block Officer' role/alias (now retired - the
    // Block Officer role has no live alias left, so it never actually
    // matches anyone in practice unless a raw Designation is literally the
    // string "Block Officer") - moved here so it goes through the same
    // Block-wide-designation branch as BEEO rather than the old
    // schoolAssignments-first Block Officer logic.
    'Viewer': [
      'Deputy Director of Education (Elementary)',
      'Deputy Director of Education (Higher)',
      'Deputy Director of Education (Quality)',
      'DIET Lecturer',
      'DIET Principal',
      'BEEO',
      'BPO',
      'Principal Cluster School'
    ]
    // Deliberately NOT mapped here (get zero Marks Collection scope on
    // their own, unless the SAME person also holds one of the above): the
    // new "Cluster Head" Role (schools' own "Cluster Head" Yes column,
    // RegisterCode.gs getSchoolRoleExtras_) and the community/governance
    // codes now included in the Designation vocabulary too (PTA Teacher,
    // GVU(EGS), SMC Teacher - PTA/SMC get stripStaffTypeCode_'s " Teacher"
    // suffix same as Art & Craft/Home Science/Music, despite not being
    // actual teaching staff) - none of these were ever given a Marks
    // Collection access scope, and nothing said one was wanted; flag if
    // that's wrong.
  }
};

// NOTE: school master data is NOT a separate "Schools" sheet - it reuses the
// SAME Block/Cluster/School Name/School Code sheet (CONFIG.SCHOOLS_SHEET_NAME,
// "Schools" by default) and the SAME getLocationHierarchy_() function your
// survey engine already uses, so there's a single source of truth for the
// school list instead of two sheets that could drift out of sync.

// ============================================================
// DOGET ROUTING - already wired into Code.gs's doGet(e), no action needed
// here. Documented for reference only:
// ============================================================
//
//   function doGet(e) {
//     const app = (e && e.parameter && e.parameter.app) ? String(e.parameter.app).trim() : '';
//     if (app === 'marks') {
//       const marksTemplate = HtmlService.createTemplateFromFile('MarksIndex');
//       marksTemplate.baseUrl = ScriptApp.getService().getUrl();
//       return marksTemplate.evaluate()
//         .setTitle('Marks Collection')
//         .addMetaTag('viewport', 'width=device-width, initial-scale=1')
//         .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
//     }
//     ... existing survey-picker code unchanged below ...
//   }
//
// Share the link .../exec?app=marks for the marks-entry tool, and the
// existing .../exec (or ?survey=ID) links keep working exactly as before.

// ============================================================
// Authentication for Marks Collection is entirely in Auth.gs now (the
// shared "mydata" flow - see handleMyDataKeyword_ there) - it depends on
// getRoleScope_ and getSchoolMeta_ below, in this file, to resolve a
// matched WhatsApp number to its email/Block.
// ============================================================



/** Reads the extra scope columns from Responders for one email. */
/**
 * A person can appear as MULTIPLE rows in Responders - one per school they're
 * scoped to (e.g. a Teacher covering two schools has two rows, same Email,
 * different School Code). This reads every matching row and returns:
 *   { email, roles, blocks, schoolAssignments }
 * schoolAssignments: [{ schoolCode, assignedClasses, assignedSubjects, designation, role }, ...]
 * - one entry per row that has a School Code, each carrying THAT row's own
 * Assigned Classes/Assigned Subjects (plus that row's own Designation/Role,
 * added for getResponderHomeLocation's use - SurveysCode.gs). This is what lets a Teacher have
 * completely different class/subject restrictions at different schools
 * (e.g. Class 9 English at School A, Class 10 Maths at School B) - a single
 * comma-separated School Code column couldn't represent that, since
 * Assigned Classes/Subjects would have applied identically everywhere.
 * Role and Block are unioned across all matching rows (deduplicated,
 * case-insensitive) - most people will only ever have one Role/Block, but
 * nothing stops a row from repeating/varying it.
 */
/**
 * requireVerifiedScope_ (and therefore this) gets called on nearly every
 * action in a single grid session - getMarksGrid, saveMarksGrid,
 * listSchoolsForScope, getClassSectionsForSchool, keepMarksSessionAlive -
 * so re-scanning the whole Responders sheet on each one adds up. Same
 * "prime everyone on a cache miss" strategy as getActiveStudentsForSchool_:
 * a miss still pays for one full read, but that read populates every OTHER
 * staff member's scope too, so a busy day only pays the full-sheet cost
 * roughly once per cache window (MARKS_CONFIG.CACHE_SECONDS), not once per
 * action. Run clearMarksCaches() after editing Responders for an instant
 * refresh instead of waiting out the cache window.
 */
/**
 * Caches only the ONE email actually requested, not the whole Responders
 * roster at once - same reasoning as getActiveStudentsForSchool_: a bulk
 * priming write risks exceeding CacheService's total capacity and evicting
 * unrelated small entries (like an active WhatsApp session token), which is
 * worse than the marginal speedup of pre-populating everyone else's scope
 * on someone else's first request.
 */
function getRoleScope_(email) {
  const addr = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const cacheKey = 'marks_scope_e' + marksCacheEpoch_() + '_' + addr;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return null;
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL);
  const idxDesignation = findColumnIndexCI_(headers, CONFIG.COL_DESIGNATION); // formal job title
  const idxRole = findColumnIndexCI_(headers, CONFIG.COL_ROLE); // additional assigned duty - either is sufficient, see below
  const idxSchool = findColumnIndexCI_(headers, 'UDISE_CODE');
  const idxBlock = findColumnIndexCI_(headers, 'Block_Name_&_Code'); // whitespace/case-tolerant, matches the convention every other Responders reader uses for this column
  const idxCluster = findColumnIndexCI_(headers, 'Cluster Name'); // same column RegisterCode.gs's setIfPresent_/setCell_ calls write to - read here for CLUSTER_WIDE_DESIGNATIONS_ (RegisterCode.gs), same pattern as idxBlock above
  const idxClasses = findColumnIndexCI_(headers, 'Assigned Classes');
  const idxName = findColumnIndexCI_(headers, 'Teaching_Staff_Name');
  const idxSubjects = findColumnIndexCI_(headers, 'Sub_Taught');
  const idxPendingApproval = findColumnIndexCI_(headers, CONFIG.COL_PENDING_APPROVAL);
  if (idxEmail === -1 || (idxDesignation === -1 && idxRole === -1)) return null;

  const matchingRows = values.slice(CONFIG.HEADER_ROW).filter(r => String(r[idxEmail] || '').trim().toLowerCase() === addr);
  if (matchingRows.length === 0) return null;

  const roles = [];
  const designations = []; // Designation-only, for display (e.g. welcome screen) - permission checks still use the merged `roles` above
  const assignedRoles = []; // Role-only (delegated/additional duty), for display
  const blocks = [];
  const clusters = [];
  const schoolAssignments = [];
  let name = '';
  matchingRows.forEach(row => {
    // Self-registered, not yet reviewed (see handleRegisterKeyword_,
    // Auth.gs, and approveRegistration_, RegisterCode.gs) - contributes
    // nothing to this scope, so a pending person gets no Marks Collection
    // or Verify access, and no identity strip, until their immediate
    // senior approves them (or a human clears this column by hand).
    if (idxPendingApproval !== -1 && parseYesNo_(row[idxPendingApproval], false)) return;
    // scope.roles is the UNION of this row's Designation and Role values -
    // a covering Teacher with Designation=Teacher, Role=Principal ends up
    // with roles=['Teacher','Principal'], so scopeHasRole_(scope,
    // SCHOOL_HEAD) passes via the Principal alias exactly as it would for
    // an actual Principal, without changing what their real Designation is.
    const designationValues = idxDesignation !== -1 ? parseResponderRoleList_(row[idxDesignation]) : [];
    const roleValues = idxRole !== -1 ? parseResponderRoleList_(row[idxRole]) : [];
    designationValues.concat(roleValues).forEach(r => {
      if (!roles.some(x => x.toLowerCase() === r.toLowerCase())) roles.push(r);
    });
    designationValues.forEach(r => {
      if (!designations.some(x => x.toLowerCase() === r.toLowerCase())) designations.push(r);
    });
    roleValues.forEach(r => {
      if (!assignedRoles.some(x => x.toLowerCase() === r.toLowerCase())) assignedRoles.push(r);
    });

    const block = idxBlock !== -1 ? String(row[idxBlock] || '').trim() : '';
    if (block && !blocks.some(b => b.toLowerCase() === block.toLowerCase())) blocks.push(block);

    const cluster = idxCluster !== -1 ? String(row[idxCluster] || '').trim() : '';
    if (cluster && !clusters.some(c => c.toLowerCase() === cluster.toLowerCase())) clusters.push(cluster);

    if (!name && idxName !== -1) {
      const rowName = String(row[idxName] || '').trim();
      if (rowName) name = rowName;
    }

    const schoolCode = idxSchool !== -1 ? String(row[idxSchool] || '').trim() : '';
    if (schoolCode) {
      schoolAssignments.push({
        schoolCode: schoolCode,
        assignedClasses: idxClasses !== -1 ? parseResponderRoleList_(row[idxClasses]).map(normalizeClassNum_) : [],
        assignedSubjects: idxSubjects !== -1 ? parseResponderRoleList_(row[idxSubjects]) : [],
        // This row's OWN Designation/Role (not the scope-wide `designations`/
        // `assignedRoles` union above) - a multi-school responder has one row
        // per school, and their title can differ per school (e.g. Teacher at
        // one, covering Principal at another), so getResponderHomeLocation
        // (SurveysCode.gs) needs the per-school value to default the general-
        // purpose Designation/Role selectors correctly for whichever school
        // is actually selected. First value only, same "one dropdown" shape
        // as those selectors - a row with genuinely multiple Designation
        // values has no single right default anyway.
        designation: designationValues[0] || '',
        role: roleValues[0] || ''
      });
    }
  });

  const scope = { email: addr, name: name, roles: roles, designations: designations, assignedRoles: assignedRoles, blocks: blocks, clusters: clusters, schoolAssignments: schoolAssignments };
  try { cache.put(cacheKey, JSON.stringify(scope), MARKS_CONFIG.CACHE_SECONDS); } catch (e) {
    Logger.log('marks scope cache put failed: ' + e);
  }
  return scope;
}

/** Case-insensitive, trimmed role check - matches the convention matchesRole_ already uses elsewhere in Code.gs. Also accepts any alias listed in MARKS_CONFIG.ROLE_ALIASES for this role. */
function scopeHasRole_(scope, roleName) {
  if (!scope || !scope.roles) return false;
  const accepted = [roleName].concat(MARKS_CONFIG.ROLE_ALIASES[roleName] || []).map(r => r.trim().toLowerCase());
  return scope.roles.some(r => accepted.includes(String(r).trim().toLowerCase()));
}

/** true if schoolCode is one of the (possibly several) schools this scope belongs to. */
function scopeHasSchool_(scope, schoolCode) {
  if (!scope || !scope.schoolAssignments || scope.schoolAssignments.length === 0) return false;
  const target = normalizeCode_(schoolCode);
  return scope.schoolAssignments.some(a => normalizeCode_(a.schoolCode) === target);
}

/** Returns the { schoolCode, assignedClasses, assignedSubjects } entry for this specific school, or null if the scope has no row for it. */
function getSchoolAssignment_(scope, schoolCode) {
  if (!scope || !scope.schoolAssignments) return null;
  const target = normalizeCode_(schoolCode);
  return scope.schoolAssignments.find(a => normalizeCode_(a.schoolCode) === target) || null;
}

/**
 * Extracts/normalizes a class-number value for comparison - tolerant of an
 * admin typing "Class 6" instead of the bare "6" in a Responders "Assigned
 * Classes" cell: pulls out the first run of digits, so "6", " 6 ", "Class
 * 6", "class-6" all normalize to the same "6" instead of silently failing
 * an exact-string match (which otherwise locks a Teacher out of a class
 * indistinguishably from "not assigned" - no error anywhere surfaces the
 * mismatch). Falls back to the trimmed original string if no digits are
 * found at all, rather than returning '' for every non-numeric value (which
 * would make them all wrongly compare equal to each other).
 */
function normalizeClassNum_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  const m = s.match(/\d+/);
  return m ? String(parseInt(m[0], 10)) : s;
}

/**
 * True if classNum normalizes to a real class number within
 * MARKS_CONFIG.MAX_CLASS. Checked once, at getMarksGrid/saveMarksGrid's
 * entry points, for every role uniformly - guards against a garbage/out-of-
 * range classNum (a stray value, or a School Head request, which unlike
 * Teacher has no class-level restriction of its own to catch this in
 * canEnter_) silently creating a junk Marks_Class<N> sheet via
 * marksSheetName_.
 */
function isValidClassNum_(classNum) {
  const n = parseInt(normalizeClassNum_(classNum), 10);
  return Number.isInteger(n) && n >= 1 && n <= MARKS_CONFIG.MAX_CLASS;
}

/**
 * Checks whether a person's Assigned Subjects entry matches this subject -
 * accepts either the Subject Code or the Subject Name (case-insensitive),
 * since staff may fill in Responders with whichever is more natural to type
 * (e.g. "English" rather than a code like "ENG").
 */
function subjectMatchesAssigned_(assignedSubjects, subjectCode, subjectName) {
  if (!assignedSubjects || assignedSubjects.length === 0) return true; // no restriction on file
  const norm = s => String(s || '').trim().toLowerCase();
  const targets = [norm(subjectCode), norm(subjectName)];
  return assignedSubjects.some(a => targets.includes(norm(a)));
}

/**
 * true if this scope permits ENTERING marks (not just viewing) for the
 * given school/class/subject. For Teacher, Assigned Classes/Assigned
 * Subjects are read from THAT SPECIFIC school's own row in Responders - not
 * some scope-wide value - so the same Teacher can be restricted completely
 * differently at different schools (e.g. Class 9 English at School A,
 * Class 10 Maths at School B), since each school is its own separate row.
 */
function canEnter_(scope, schoolCode, classNum, subjectCode, subjectName) {
  if (!scope || scope.roles.length === 0) return false;
  const R = MARKS_CONFIG.ROLES;
  if (scopeHasRole_(scope, R.DISTRICT_ADMIN)) return true;
  if (scopeHasRole_(scope, R.SCHOOL_HEAD)) return scopeHasSchool_(scope, schoolCode);
  if (scopeHasRole_(scope, R.TEACHER)) {
    const assignment = getSchoolAssignment_(scope, schoolCode);
    if (!assignment) return false;
    if (assignment.assignedClasses.length && !assignment.assignedClasses.includes(normalizeClassNum_(classNum))) return false;
    if (subjectCode && !subjectMatchesAssigned_(assignment.assignedSubjects, subjectCode, subjectName)) return false;
    return true;
  }
  return false; // Block Officer, Viewer: view-only
}

/** true if this scope permits VIEWING the given school at all. */
function canView_(scope, schoolCode) {
  if (!scope || scope.roles.length === 0) return false;
  const R = MARKS_CONFIG.ROLES;
  const school = normalizeCode_(schoolCode);
  if (scopeHasRole_(scope, R.DISTRICT_ADMIN)) return true;
  if (scopeHasRole_(scope, R.SCHOOL_HEAD) || scopeHasRole_(scope, R.TEACHER)) return scopeHasSchool_(scope, schoolCode);
  if (scopeHasRole_(scope, R.BLOCK_OFFICER)) {
    if (scope.schoolAssignments.length) return scopeHasSchool_(scope, schoolCode);
    if (scope.blocks.length) return scope.blocks.some(b => getSchoolMeta_(school).block.trim().toLowerCase() === b.trim().toLowerCase());
    return false; // no School Code and no Block on file - fails closed (a Block Officer should always have a Block)
  }
  if (scopeHasRole_(scope, R.VIEWER)) {
    // District-wide posts (DISTRICT_WIDE_DESIGNATIONS_, RegisterCode.gs -
    // Deputy Director of Education/DIET Lecturer/DIET Principal) always get
    // district-wide view access, REGARDLESS of any School Code/Block that
    // happens to be on file for them (e.g. stray test data via "Log In
    // As...") - the post itself, not the presence/absence of a location
    // assignment, is what determines this.
    const isDistrictWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      DISTRICT_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isDistrictWidePost) return true;

    // Block-wide posts (BLOCK_WIDE_DESIGNATIONS_ - BEEO/BPO, RegisterCode.gs,
    // 2026-09-01) - unlike District-wide above, WHICH Block still comes from
    // their own Block field (scope.blocks), so a post with none on file
    // fails closed instead of silently falling through to the full-district
    // default below (same fail-closed reasoning the old Block Officer branch
    // used - an administrative post like this should always have a Block).
    const isBlockWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      BLOCK_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isBlockWidePost) {
      if (!scope.blocks || !scope.blocks.length) return false;
      const inBlock = scope.blocks.some(b => getSchoolMeta_(school).block.trim().toLowerCase() === b.trim().toLowerCase());
      if (!inBlock) return false;
      // BEEO specifically (not BPO) is further narrowed to Primary/Middle -
      // see BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_, RegisterCode.gs.
      const isBeeo = scope.designations.concat(scope.assignedRoles).some(v => String(v).trim().toLowerCase() === 'beeo');
      if (isBeeo) {
        const categoryCode = getSchoolCategoryCode_(school); // RegisterCode.gs
        if (categoryCode && BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_.includes(categoryCode)) return false; // RegisterCode.gs
      }
      return true;
    }

    // Cluster-wide posts (CLUSTER_WIDE_DESIGNATIONS_ - Principal Cluster
    // School, RegisterCode.gs, 2026-09-01) - same fail-closed pattern as
    // Block-wide above, one level down: WHICH Cluster comes from their own
    // "Cluster Name" field (scope.clusters), not hardcoded.
    const isClusterWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      CLUSTER_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isClusterWidePost) {
      // scope.clusters may be missing entirely on a scope object cached
      // before this field existed (marks_scope cache, up to
      // MARKS_CONFIG.CACHE_SECONDS old) - guard rather than crash; it'll
      // pick up the real value once that cache entry naturally expires (or
      // clearMarksCaches() is run).
      if (!scope.clusters || !scope.clusters.length) return false;
      return scope.clusters.some(c => getSchoolMeta_(school).cluster.trim().toLowerCase() === c.trim().toLowerCase());
    }

    if (scope.schoolAssignments.length) return scopeHasSchool_(scope, schoolCode);
    if (scope.blocks.length) return scope.blocks.some(b => getSchoolMeta_(school).block.trim().toLowerCase() === b.trim().toLowerCase());
    return true; // no School Code and no Block on file either - district-wide by default for an ordinary Viewer too
  }
  return false;
}

/** Validates the caller's dual OTP verification and returns their scope, or throws. */
function requireVerifiedScope_(email, emailToken, whatsappToken) {
  if (!isEmailVerified_(email, emailToken)) {
    throw new Error('Please verify your Email ID first.');
  }
  if (!getVerifiedWhatsAppSession_(whatsappToken)) {
    // Diagnostic detail on WHY, since this same generic message can mean
    // several different underlying causes - "never verified this session",
    // "token just wasn't passed through", or "the 15-minute session
    // actually expired and keepMarksSessionAlive isn't refreshing it in
    // time" all look identical to the person seeing the popup otherwise.
    const raw = whatsappToken ? CacheService.getScriptCache().get('session_' + whatsappToken) : null;
    let detail;
    if (!whatsappToken) {
      detail = 'no WhatsApp token was sent with this request at all';
    } else if (!raw) {
      detail = 'no session found in cache for this token (expired, or never created)';
    } else {
      const session = JSON.parse(raw);
      detail = 'session found but status is "' + session.status + '", not "verified"';
    }
    throw new Error('Please verify your WhatsApp number first. (' + detail + ')');
  }
  const scope = getRoleScope_(email);
  if (!scope || scope.roles.length === 0) {
    throw new Error('This email is not authorised for Marks Collection.');
  }
  return scope;
}

// ============================================================
// LOOKUP DATA (Schools via shared location hierarchy / Students / Subjects / Exams)
// ============================================================

/**
 * Normalizes an ID/code value for comparison across sheets that may store it
 * inconsistently as Number vs Text (common with UDISE-style codes - one
 * sheet auto-converts to a number and drops a leading zero, or a numeric
 * cell displays with a trailing ".0"). Trims whitespace and strips a
 * spurious ".0"/".00" suffix; does NOT strip genuine leading zeros, since
 * those can be semantically significant in a code.
 */
function normalizeCode_(v) {
  let s = String(v === null || v === undefined ? '' : v).trim();
  if (/^\d+\.0+$/.test(s)) s = s.split('.')[0];
  return s;
}

/** Looks up a school's name/block/cluster from the shared location hierarchy. */
function getSchoolMeta_(schoolCode) {
  const tree = getLocationHierarchy_(); // from Utilities.gs - already cached there
  const target = normalizeCode_(schoolCode);
  for (const block in tree) {
    for (const cluster in tree[block]) {
      const found = tree[block][cluster].find(s => normalizeCode_(s.code) === target);
      if (found) return { name: found.name, block: block, cluster: cluster };
    }
  }
  return { name: '', block: '', cluster: '' };
}

/**
 * Returns the Block -> Cluster -> School tree for the cascading dropdowns.
 * Deliberately unfiltered - same principle as the survey engine, which shows
 * the full location hierarchy to any verified user regardless of role, and
 * enforces access at the point of use instead (here: getMarksGrid/
 * saveMarksGrid via canView_/canEnter_, not at the picker).
 *
 * For School Head / Teacher, also returns homeSchool (their own School Code
 * plus its Name/Block/Cluster from the shared hierarchy) so the client can
 * pre-select and lock the Block/Cluster/School dropdowns to it - these
 * roles only ever have one valid school anyway, so there's no reason to
 * make them click through the full district picker to find it.
 */
/**
 * Returns the Block -> Cluster -> School tree for the cascading dropdowns.
 * For District Admin / Block Officer / Viewer, this is the full,
 * unfiltered district tree - same principle as the survey engine, which
 * shows the full location hierarchy to any verified user regardless of
 * role, and enforces access at the point of use instead (here:
 * getMarksGrid/saveMarksGrid via canView_/canEnter_, not at the picker).
 *
 * For School Head / Teacher, the tree is narrowed to ONLY their own
 * school(s) - a real district can have a Teacher scoped to more than one
 * school. Each school is its own row in Responders (same email, different
 * School Code), not a comma-separated list - so there's no longer a single
 * "home school" to auto-lock to in general. homeSchools is the array of
 * { code, name, block, cluster } entries the client uses to pre-select/
 * restrict the picker: with exactly one entry, the client can still
 * auto-select and lock the dropdowns exactly as before; with more than one,
 * it shows a picker restricted to just those schools instead of the full
 * district.
 */
function listSchoolsForScope(email, emailToken, whatsappToken) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken);
  const R = MARKS_CONFIG.ROLES;
  const isHomeSchoolRole = scopeHasRole_(scope, R.SCHOOL_HEAD) || scopeHasRole_(scope, R.TEACHER);

  let tree = getLocationHierarchy_();
  let homeSchools = [];
  if (isHomeSchoolRole) {
    homeSchools = scope.schoolAssignments
      .map(a => {
        const meta = getSchoolMeta_(a.schoolCode);
        return meta.name ? { code: a.schoolCode, name: meta.name, block: meta.block, cluster: meta.cluster } : null;
      })
      .filter(Boolean);

    // Narrow the tree to only the responder's own school(s), so the
    // Block/Cluster/School cascade never even offers a school they're not
    // scoped to, whether they have one school or several.
    const narrowed = {};
    homeSchools.forEach(hs => {
      if (!narrowed[hs.block]) narrowed[hs.block] = {};
      if (!narrowed[hs.block][hs.cluster]) narrowed[hs.block][hs.cluster] = [];
      const fullEntry = ((tree[hs.block] || {})[hs.cluster] || []).find(s => normalizeCode_(s.code) === normalizeCode_(hs.code));
      narrowed[hs.block][hs.cluster].push(fullEntry || { name: hs.name, code: hs.code });
    });
    tree = narrowed;
  }

  // Assigned Classes now lives on each school's own row, so it can genuinely
  // differ per school for a multi-school Teacher. The Class dropdown can
  // only be safely pre-narrowed here when there's exactly ONE school to draw
  // it from; with more than one, every class is offered up front, and the
  // real per-school/per-subject narrowing happens once a specific school is
  // chosen and getMarksGrid returns each subject's actual `enterable` flag.
  const assignedClasses = scope.schoolAssignments.length === 1 ? scope.schoolAssignments[0].assignedClasses : [];

  return {
    tree: tree,
    roles: scope.roles,
    designations: scope.designations || [],
    assignedRoles: scope.assignedRoles || [],
    canEnter: scopeHasRole_(scope, R.DISTRICT_ADMIN) || scopeHasRole_(scope, R.SCHOOL_HEAD) || scopeHasRole_(scope, R.TEACHER),
    assignedClasses: assignedClasses,
    homeSchools: homeSchools,
    responderName: scope.name || ''
  };
}

/**
 * LEGACY FORMAT ONLY (2026-08-30) - no longer used to read live Exams data;
 * kept solely for migrateExamRestrictionColumnsPrompt_ to convert OLD data
 * one time. Splits one semicolon-separated Exams restriction column
 * (Schools/Blocks/Clusters/Classes/Subjects - see getActiveExams) into
 * { included, excluded }. A value prefixed with "x" (e.g. "xBanikhet") was
 * an EXCLUSION - that one specific value blocked, everything else allowed -
 * rather than the default INCLUSION meaning a plain value had ("only these
 * are allowed"), both packed into a single column. Replaced by two plain
 * columns per dimension (" Allowed"/" Restricted" - see buildRestrictionPair_
 * and getActiveExams) since the "x" prefix convention was confusing for
 * whoever was actually typing values into the Exams sheet, and the two
 * meanings were never a meaningful combination in the same column anyway
 * (see examLocationEligible_/filterSubjectsForExam_ for how excluded always
 * wins, checked before included - unchanged by this migration). mapFn
 * (optional) is applied to each value after stripping "x" - used for
 * Schools, whose values need normalizeCode_ same as every other School
 * Code column.
 */
function parseExamRestrictionColumn_(rawValues, mapFn) {
  const included = [];
  const excluded = [];
  (rawValues || []).forEach(raw => {
    const trimmed = String(raw || '').trim();
    if (!trimmed) return;
    const isExclusion = /^x/i.test(trimmed);
    const value = (isExclusion ? trimmed.slice(1) : trimmed).trim();
    if (!value) return;
    (isExclusion ? excluded : included).push(mapFn ? mapFn(value) : value);
  });
  return { included: included, excluded: excluded };
}

/**
 * Current format (2026-08-30) - builds one dimension's { included, excluded }
 * restriction pair straight from its own two plain columns (no prefix
 * convention to parse) - see getActiveExams for the two column names per
 * dimension. mapFn (optional) is applied to each value - used for Schools,
 * whose values need normalizeCode_ same as every other School Code column.
 */
function buildRestrictionPair_(includedRaw, excludedRaw, mapFn) {
  const clean = list => (list || []).map(v => String(v || '').trim()).filter(Boolean).map(v => mapFn ? mapFn(v) : v);
  return { included: clean(includedRaw), excluded: clean(excludedRaw) };
}

/**
 * designationRoles: semicolon-separated Designations/Roles (matched against
 * the same Responders Designation+Role union everything else uses) allowed
 * to ENTER marks for this specific exam - blank/missing column means open
 * to everyone who's otherwise scoped in (same "blank = no restriction"
 * convention as Surveys.Designation). This is an ADDITIONAL gate on top
 * of the existing School/Class/Subject scoping in canEnter_, not a
 * replacement for it - see examEligible_. Only gates ENTRY, not viewing;
 * canView_ is unaffected.
 *
 * schools/blocks/clusters/classes/schoolCategories: each an { included,
 * excluded } pair (see parseExamRestrictionColumn_) of School Codes/Block
 * names/Cluster names/class numbers/School_Category_Codes (raw codes -
 * "1", "5", "7" - NOT the readable School_Category_Label text from the
 * "Categories" sheet, see RegisterCode.gs) - for an exam being collected only at (or excluding) a
 * handful of schools/blocks/clusters/classes/school-categories rather than
 * district-wide (e.g. a pilot, a make-up exam, or "every Block except
 * one"). Both empty on any one dimension = no restriction there, same
 * "blank = no restriction" convention used throughout this project. Unlike
 * designationRoles, none of these five are bypassed by District
 * Administrator - see examLocationEligible_ - since they're a property of
 * where the exam itself is being held, not of who's asking, and they
 * hard-block LOADING the grid at all (returned to the client also, so it
 * can proactively lock the Load button - see updateExamRestrictionGate_,
 * MarksIndex.html), not just mark entry.
 *
 * subjects: also an { included, excluded } pair, matched against either
 * Subject Code or Subject Name (case-insensitive, same dual-match
 * convention as Assigned Subjects/electives - see
 * subjectMatchesAssigned_) - narrows which subject COLUMNS appear in the
 * grid for this exam, rather than blocking loading (see
 * filterSubjectsForExam_). Both empty = every subject normally offered for
 * this Class/Exam.
 */
function getActiveExams() {
  const values = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET).getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Exam ID', 'Exam Name', 'Academic Session', 'Active']);
  const idxMaxMarksDefault = headers.indexOf('Max Marks Default');
  const idxDesignation = headers.indexOf('Designation');
  const idxLastDate = headers.indexOf('Last Date');
  const idxTitle = headers.indexOf('Title'); // public-facing name shown to responders; falls back to Exam Name if blank - same convention as Surveys.Title
  // Restriction columns - two plain columns per dimension (2026-08-30; see
  // buildRestrictionPair_/migrateExamRestrictionColumnsPrompt_), replacing
  // the old single "x"-prefix-to-exclude column of the same base name.
  const idxSchoolsAllowed = headers.indexOf('Schools Allowed');
  const idxSchoolsRestricted = headers.indexOf('Schools Restricted');
  const idxBlocksAllowed = headers.indexOf('Blocks Allowed');
  const idxBlocksRestricted = headers.indexOf('Blocks Restricted');
  const idxClustersAllowed = headers.indexOf('Clusters Allowed');
  const idxClustersRestricted = headers.indexOf('Clusters Restricted');
  const idxClassesAllowed = headers.indexOf('Classes Allowed');
  const idxClassesRestricted = headers.indexOf('Classes Restricted');
  const idxSchoolCategoriesAllowed = headers.indexOf('School Categories Allowed');
  const idxSchoolCategoriesRestricted = headers.indexOf('School Categories Restricted');
  const idxSubjectsAllowed = headers.indexOf('Subjects Allowed');
  const idxSubjectsRestricted = headers.indexOf('Subjects Restricted');
  const today = stripTime_(new Date());
  return values.slice(1)
    .filter(r => {
      if (!r[idx['Exam ID']]) return false;
      if (!parseYesNo_(r[idx['Active']], false)) return false; // accepts TRUE/Yes (case-insensitive); blank/FALSE/No = not active
      // Last Date, if present: exam disappears from the list the day
      // AFTER this date (same "closes the day after" convention as
      // Surveys.Last Date) - a blank Last Date means no expiry at all.
      if (idxLastDate !== -1 && r[idxLastDate]) {
        const lastDate = stripTime_(new Date(r[idxLastDate]));
        if (lastDate < today) return false;
      }
      return true;
    })
    .map(r => {
      const examName = String(r[idx['Exam Name']] || '').trim();
      const title = idxTitle !== -1 ? String(r[idxTitle] || '').trim() : '';
      return {
        examId: String(r[idx['Exam ID']]).trim(),
        name: title || examName, // Title shown to responders; falls back to Exam Name if blank - Exam Name stays your own short internal/admin label, used nowhere else
        session: String(r[idx['Academic Session']] || '').trim(),
        // Informational reference total only (see maxMarksDefault's use in
        // getMarksGrid) - not used for any actual per-cell mark validation,
        // that comes from each subject's own Maximum Marks in the Subjects
        // sheet. Optional column: defaults to 100 if missing entirely.
        maxMarksDefault: idxMaxMarksDefault !== -1 ? (Number(r[idxMaxMarksDefault]) || 100) : 100,
        designationRoles: idxDesignation !== -1 ? parseRoleList_(r[idxDesignation]) : [],
        schools: buildRestrictionPair_(
          idxSchoolsAllowed !== -1 ? parseRoleList_(r[idxSchoolsAllowed]) : [],
          idxSchoolsRestricted !== -1 ? parseRoleList_(r[idxSchoolsRestricted]) : [],
          normalizeCode_),
        blocks: buildRestrictionPair_(
          idxBlocksAllowed !== -1 ? parseRoleList_(r[idxBlocksAllowed]) : [],
          idxBlocksRestricted !== -1 ? parseRoleList_(r[idxBlocksRestricted]) : []),
        clusters: buildRestrictionPair_(
          idxClustersAllowed !== -1 ? parseRoleList_(r[idxClustersAllowed]) : [],
          idxClustersRestricted !== -1 ? parseRoleList_(r[idxClustersRestricted]) : []),
        classes: buildRestrictionPair_(
          idxClassesAllowed !== -1 ? parseRoleList_(r[idxClassesAllowed]) : [],
          idxClassesRestricted !== -1 ? parseRoleList_(r[idxClassesRestricted]) : []),
        schoolCategories: buildRestrictionPair_(
          idxSchoolCategoriesAllowed !== -1 ? parseRoleList_(r[idxSchoolCategoriesAllowed]) : [],
          idxSchoolCategoriesRestricted !== -1 ? parseRoleList_(r[idxSchoolCategoriesRestricted]) : [],
          normalizeCode_),
        subjects: buildRestrictionPair_(
          idxSubjectsAllowed !== -1 ? parseRoleList_(r[idxSubjectsAllowed]) : [],
          idxSubjectsRestricted !== -1 ? parseRoleList_(r[idxSubjectsRestricted]) : [])
      };
    });
}

/**
 * One-time migration (Data Collection Engine > Migrate Exam Restriction Columns) -
 * splits each of the Exams sheet's 6 old restriction columns (Schools,
 * Blocks, Clusters, Classes, School Categories, Subjects - each packing
 * BOTH "only these are allowed" and an "x"-prefixed "block just this one"
 * into a single column, see parseExamRestrictionColumn_'s comment) into two
 * new plain columns per dimension - "<Dimension> Allowed" and "<Dimension>
 * Restricted" - with no prefix convention needed in either. Run ONCE from
 * the Sheets menu after this code is deployed; getActiveExams reads the new
 * columns from that point on, so run this before relying on any Exams
 * restriction again.
 *
 * Safe to re-run: skips any dimension whose new columns already exist
 * (checked fresh each iteration, since inserting/deleting columns shifts
 * every later column's index) rather than re-splitting already-migrated
 * data, and skips a dimension with no old column at all (never had a
 * restriction configured). Each migrated dimension: reads the old column's
 * data, splits it via the existing parseExamRestrictionColumn_ logic,
 * inserts the two new columns immediately after the old one, writes the
 * split values, then deletes the old column - so the sheet ends up with a
 * clean replacement, not the old column left behind alongside the new ones.
 */
function migrateExamRestrictionColumnsPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const sheet = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET);
  const dimensions = ['Schools', 'Blocks', 'Clusters', 'Classes', 'School Categories', 'Subjects'];
  const migrated = [];
  const skipped = [];

  dimensions.forEach(dim => {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const allowedName = dim + ' Allowed';
    const restrictedName = dim + ' Restricted';
    if (headers.indexOf(allowedName) !== -1 || headers.indexOf(restrictedName) !== -1) {
      skipped.push(dim + ' (already migrated)');
      return;
    }
    const oldIdx = headers.indexOf(dim);
    if (oldIdx === -1) {
      skipped.push(dim + ' (no such column)');
      return;
    }

    const lastRow = sheet.getLastRow();
    const oldValues = lastRow > 1 ? sheet.getRange(2, oldIdx + 1, lastRow - 1, 1).getValues() : [];
    const allowedColumn = [];
    const restrictedColumn = [];
    oldValues.forEach(r => {
      const parsed = parseExamRestrictionColumn_(parseRoleList_(r[0])); // legacy "x"-prefix parser - see its own comment
      allowedColumn.push([parsed.included.join('; ')]);
      restrictedColumn.push([parsed.excluded.join('; ')]);
    });

    sheet.insertColumnsAfter(oldIdx + 1, 2);
    sheet.getRange(1, oldIdx + 2, 1, 2).setValues([[allowedName, restrictedName]]);
    if (lastRow > 1) {
      sheet.getRange(2, oldIdx + 2, lastRow - 1, 1).setValues(allowedColumn);
      sheet.getRange(2, oldIdx + 3, lastRow - 1, 1).setValues(restrictedColumn);
    }
    sheet.deleteColumn(oldIdx + 1);
    migrated.push(dim);
  });

  if (migrated.length) clearMarksCaches(); // so getActiveExams re-reads the new column layout immediately, not the cached old one
  ui.alert('Migrate Exam Restriction Columns',
    (migrated.length ? 'Migrated: ' + migrated.join(', ') + '\n' : 'Nothing to migrate.\n') +
    (skipped.length ? 'Skipped: ' + skipped.join(', ') : ''),
    ui.ButtonSet.OK);
}

/**
 * true if this scope is allowed to ENTER marks for this exam, per
 * Exams.Designation (see getActiveExams). District Administrators always
 * pass, regardless of Designation list, so a blank/misconfigured Exams
 * row can never accidentally lock out the top-tier role. Otherwise: blank
 * designationRoles = open to all (no additional restriction beyond the
 * normal School/Class/Subject scoping in canEnter_); non-blank = must
 * overlap with the responder's Designation+Role union. Only gates ENTRY,
 * not viewing/loading - see examLocationEligible_ for the separate,
 * unconditional Schools/Blocks/Clusters/Classes gate that blocks loading
 * the grid at all, for everyone including District Administrator.
 */
function examEligible_(scope, exam) {
  if (scopeHasRole_(scope, MARKS_CONFIG.ROLES.DISTRICT_ADMIN)) return true;
  if (!exam.designationRoles || exam.designationRoles.length === 0) return true;
  return matchesRole_(exam.designationRoles, scope.roles);
}

/**
 * true if this exam is even being collected at this School/Class at all,
 * per Exams.Schools/Blocks/Clusters/Classes (see getActiveExams) - NOT
 * bypassed by District Administrator or any other role, since an exam
 * scoped to a handful of schools/blocks/clusters/classes (a pilot, a
 * make-up exam) simply isn't being collected anywhere else, for anyone.
 * Blank on any one dimension = no restriction there, same "blank = no
 * restriction" convention as everything else in this project. Checked
 * BEFORE loading any student/marks data at all (getMarksGrid/
 * saveMarksGrid) - unlike examEligible_, which only ever narrows who can
 * ENTER marks within an already-loaded, already-permitted grid.
 *
 * Returns { ok, message } rather than a plain boolean so callers can
 * surface exactly which dimension blocked it - same message text
 * updateExamRestrictionGate_ (MarksIndex.html) shows proactively
 * client-side, so a bypassed/direct API call still gets an equally clear
 * explanation instead of a bare rejection.
 */
/**
 * Checks one { included, excluded } restriction (parseExamRestrictionColumn_)
 * against a single current value, case-insensitively. excluded is checked
 * FIRST and always wins - a value explicitly excluded is blocked even if
 * it would otherwise match included (not a combination worth supporting
 * cleanly, see parseExamRestrictionColumn_'s comment - this just picks a
 * deterministic winner). Returns null if allowed, or a ready-to-show
 * message if blocked - excludedLabel/includedLabel let each dimension
 * (Block/Cluster/Class) phrase its own message naturally; pass '' for
 * either to fall back to a generic phrasing (used for Schools, where
 * listing raw School Codes back at someone isn't useful).
 */
function checkExamRestriction_(restriction, value, excludedLabel, includedLabel) {
  const v = String(value || '').trim().toLowerCase();
  if (restriction.excluded.some(x => x.toLowerCase() === v)) {
    return excludedLabel || 'This exam is not being collected here.';
  }
  if (restriction.included.length > 0 && !restriction.included.some(x => x.toLowerCase() === v)) {
    return includedLabel || ('This exam is only being collected at: ' + restriction.included.join(', ') + '.');
  }
  return null;
}

/**
 * true if this exam is even being collected at this School/Class at all,
 * per Exams.Schools/Blocks/Clusters/Classes (see getActiveExams) - NOT
 * bypassed by District Administrator or any other role, since an exam
 * scoped to (or excluding) a handful of schools/blocks/clusters/classes (a
 * pilot, a make-up exam) simply isn't being collected there, for anyone.
 * Both included and excluded empty on any one dimension = no restriction
 * there, same "blank = no restriction" convention as everything else in
 * this project. Checked BEFORE loading any student/marks data at all
 * (getMarksGrid/saveMarksGrid) - unlike examEligible_, which only ever
 * narrows who can ENTER marks within an already-loaded, already-permitted
 * grid.
 *
 * Returns { ok, message } rather than a plain boolean so callers can
 * surface exactly which dimension blocked it - same message text
 * updateExamRestrictionGate_ (MarksIndex.html) shows proactively
 * client-side, so a bypassed/direct API call still gets an equally clear
 * explanation instead of a bare rejection.
 */
function examLocationEligible_(exam, schoolCode, classNum) {
  const meta = getSchoolMeta_(schoolCode); // this file - {name, block, cluster}
  const classStr = String(classNum).trim();

  let msg = checkExamRestriction_(exam.blocks, meta.block,
    'This exam is not being collected in Block: ' + meta.block + '.',
    'This exam is only being collected in Block(s): ' + exam.blocks.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  msg = checkExamRestriction_(exam.clusters, meta.cluster,
    'This exam is not being collected in Cluster: ' + meta.cluster + '.',
    'This exam is only being collected in Cluster(s): ' + exam.clusters.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  msg = checkExamRestriction_(exam.schools, normalizeCode_(schoolCode),
    'This exam is not being collected at this school.',
    'This exam is only being collected at specific schools - not this one.');
  if (msg) return { ok: false, message: msg };

  const categoryCode = getSchoolCategoryCode_(schoolCode); // RegisterCode.gs - raw code ("1"/"5"/"7"/...), or null if unknown
  msg = checkExamRestriction_(exam.schoolCategories, categoryCode,
    'This exam is not being collected at this School Category.',
    'This exam is only being collected at School Categories: ' + exam.schoolCategories.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  msg = checkExamRestriction_(exam.classes, classStr,
    'This exam is not being collected for Class ' + classStr + '.',
    'This exam is only being collected for Class(es): ' + exam.classes.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  return { ok: true, message: '' };
}

/**
 * Narrows `subjectsAll` (already resolved for this Class/Exam via
 * getSubjectsForClassExam_) per Exams.Subjects (see getActiveExams) - a
 * subject matching an EXCLUDED entry is dropped even if it would
 * otherwise be offered; if any INCLUDED entries exist, only subjects
 * matching one of them survive at all. Matched against either Subject
 * Code or Subject Name, case-insensitive, same dual-match convention
 * subjectMatchesAssigned_ already uses for Assigned Subjects/electives.
 * Both empty = every subject normally offered for this Class/Exam, i.e. a
 * pure no-op.
 */
function filterSubjectsForExam_(subjectsAll, exam) {
  const included = exam.subjects.included.map(s => s.toLowerCase());
  const excluded = exam.subjects.excluded.map(s => s.toLowerCase());
  if (included.length === 0 && excluded.length === 0) return subjectsAll;
  return subjectsAll.filter(s => {
    const code = s.code.toLowerCase();
    const name = s.name.toLowerCase();
    if (excluded.includes(code) || excluded.includes(name)) return false;
    if (included.length > 0) return included.includes(code) || included.includes(name);
    return true;
  });
}

/**
 * Returns this class's subjects for ONE specific exam.
 *
 * Subjects sheet layout: ONE ROW PER SUBJECT (not per Subject x Exam) -
 * Subject Code | Subject Name | Short Name | Classes | Compulsory | Stream
 * | <Exam Name 1> | <Exam Name 2> | ... - each exam gets its OWN column,
 * headed with that exam's exact name (matching Exams.Exam Name), holding
 * that subject's Maximum Marks for that specific exam. A blank cell under
 * an exam's column means the subject isn't offered in that exam at all
 * (excluded from the returned list) - this is what replaces needing a
 * whole new row per subject every time a new exam is added; you now just
 * add one new column and fill Maximum Marks down it for the subjects
 * that exam includes.
 *
 * Each subject also carries `compulsory` (from the Compulsory column) -
 * true means every active student in these Classes takes it; false means
 * only students who list this Subject Code in their own
 * Students.Subjects (electives) cell take it.
 */
/**
 * Only called when getSubjectsForClassExam_ returned zero subjects, to
 * explain WHY - a small, separate, UNCACHED lookup that only runs in the
 * empty-result case, so it adds no overhead to the normal/successful
 * path. Distinguishes the three different reasons "no subjects" can
 * happen, since they need three different fixes.
 */
function diagnoseEmptySubjects_(classNum, examName) {
  const values = mustGetSheet_(MARKS_CONFIG.SUBJECTS_SHEET).getDataRange().getValues();
  const headers = values[0];
  const idxClasses = headers.indexOf('Classes');
  const idxExamCol = findColumnIndexCI_(headers, examName);

  if (idxExamCol === -1) {
    return 'No column in the Subjects sheet matches the exam name "' + examName + '" - check the column header spelling matches Exams.Exam Name exactly.';
  }

  const classRows = idxClasses !== -1
    ? values.slice(1).filter(r => String(r[idxClasses] || '').split(';').map(s => s.trim()).includes(String(classNum)))
    : [];
  if (classRows.length === 0) {
    return 'No rows in the Subjects sheet have "' + classNum + '" listed in their Classes column at all.';
  }

  const blankCount = classRows.filter(r => r[idxExamCol] === '' || r[idxExamCol] === null || r[idxExamCol] === undefined).length;
  return classRows.length + ' subject row(s) found for Class ' + classNum + ', but all ' + blankCount + ' of them have a BLANK cell under the "' + examName + '" column (Maximum Marks not filled in for this exam) - fill those in to make them appear.';
}

function getSubjectsForClassExam_(classNum, examName) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'marks_subjects_e' + marksCacheEpoch_() + '_' + classNum + '_' + String(examName || '').trim().toLowerCase();
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const values = mustGetSheet_(MARKS_CONFIG.SUBJECTS_SHEET).getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Subject Code', 'Subject Name', 'Classes']);
  const idxCompulsory = headers.indexOf('Compulsory');
  // Exam column lookup is case-insensitive/trimmed, same convention used
  // everywhere else in this project (Role, Assigned Subjects, etc.) - so
  // "Test 1" in Exams.Exam Name still finds a Subjects column literally
  // typed " test 1 " or "TEST 1" without needing an exact byte match.
  const idxExamCol = findColumnIndexCI_(headers, examName);

  let subjects = [];
  if (idxExamCol !== -1) {
    subjects = values.slice(1)
      .filter(r =>
        String(r[idx['Classes']] || '').split(';').map(s => s.trim()).includes(String(classNum)) &&
        r[idxExamCol] !== '' && r[idxExamCol] !== null && r[idxExamCol] !== undefined
      )
      .map(r => ({
        code: String(r[idx['Subject Code']] || '').trim(),
        name: String(r[idx['Subject Name']] || '').trim(),
        maxMarks: Number(r[idxExamCol]) || 0,
        // Column missing entirely -> every subject defaults to compulsory
        // (true), for backward compatibility with a Subjects sheet that's
        // never used this column at all - existing subjects keep behaving
        // exactly as before, class-wide.
        // Column PRESENT but this cell left blank -> defaults to NOT
        // compulsory (false/elective). This matches how electives are
        // actually marked in practice: explicit "Yes" for compulsory
        // subjects, blank for the ones that are electives (e.g. Maths,
        // Biology) - leaving those blank is the intended way to mark them
        // as electives, not an oversight to be defaulted the other way.
        compulsory: idxCompulsory === -1 ? true : parseYesNo_(r[idxCompulsory], false)
      }))
      // A Subject Name of "All" is a total-of-all-subjects row, not a real
      // subject to collect marks for - excluded here (the single shared
      // source getMarksGrid/saveMarksGrid both resolve subjects through) so
      // it never appears as a markable column, no matter which exam/class.
      .filter(s => s.name.toLowerCase() !== 'all');
  }
  // idxExamCol === -1 means this Exam Name has no matching column in
  // Subjects at all yet - returns [] (same "nothing configured for this
  // School/Class/Exam" outcome as before), rather than throwing, so a
  // newly-added Exam row with no Subjects column yet just shows an empty
  // grid instead of an error.

  try { cache.put(cacheKey, JSON.stringify(subjects), MARKS_CONFIG.CACHE_SECONDS); } catch (e) {}
  return subjects;
}

/** Case-insensitive, trimmed header lookup - same matching convention used throughout this project (Role, Assigned Subjects, Compulsory, etc.). Returns -1 if no header matches. */
function findColumnIndexCI_(headers, name) {
  const target = String(name || '').trim().toLowerCase();
  return headers.findIndex(h => String(h || '').trim().toLowerCase() === target);
}

/**
 * true if this student takes this subject: every Compulsory subject applies
 * to everyone, electives only apply if the student's own Subjects
 * (electives) list contains this subject - matched against EITHER the
 * Subject Code or the Subject Name (case-insensitive, trimmed), since
 * staff may fill in the Students sheet with whichever is more natural to
 * type (e.g. "Maths" rather than a code like "108") - same dual-match
 * convention already used for Teacher Assigned Subjects, see
 * subjectMatchesAssigned_.
 */
function studentTakesSubject_(student, subject) {
  if (subject.compulsory) return true;
  if (!student.electives || student.electives.length === 0) return false;
  const norm = s => String(s || '').trim().toLowerCase();
  const targets = [norm(subject.code), norm(subject.name)];
  return student.electives.some(e => targets.includes(norm(e)));
}

/**
 * Reads the WHOLE Students sheet for this school's Block at most once per
 * cache window (default 15 minutes - see MARKS_CONFIG.CACHE_SECONDS), then
 * caches EVERY school found in that same read, not just the one asked for.
 * Post-migration, each Block's own Students sheet only holds that Block's
 * own students (a few thousand rows, not the full district's ~120,000),
 * so bulk-priming every school from one read is safe here - a Block
 * Officer or District Admin clicking through several schools in the same
 * Block within one cache window now gets an instant cache hit on every
 * pick after the first, instead of a fresh full-sheet read each time.
 *
 * (Earlier, single-spreadsheet version of this function deliberately did
 * NOT bulk-prime: caching every school from a single district-wide read
 * risked exceeding CacheService's total capacity and evicting unrelated
 * entries - including active WhatsApp session tokens, which is what
 * caused "Please verify your WhatsApp number first" to fire on every
 * dropdown change. That risk doesn't apply anymore now that each read is
 * scoped to one Block's much smaller Students sheet instead of the whole
 * district's.)
 *
 * If you edit a Block's Students sheet and need changes to show up
 * immediately rather than waiting out the cache window, run
 * clearMarksCaches() from the Apps Script editor's function dropdown.
 */
function getActiveStudentsForSchool_(schoolCode) {
  const cache = CacheService.getScriptCache();
  const target = normalizeCode_(schoolCode);
  const epoch = marksCacheEpoch_();
  const cacheKey = 'marks_students_e' + epoch + '_' + target;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const values = mustGetSheetIn_(getDataSpreadsheetForSchool_(schoolCode), MARKS_CONFIG.STUDENTS_SHEET).getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Student ID', 'Name', 'School Code', 'Class', 'Section', 'Gender', 'Status']);
  const idxRoll = headers.indexOf('Roll Number');
  const idxSubjects = headers.indexOf('Subjects'); // elective Subject Codes, semicolon-separated
  // Optional column - 1=SC, 2=ST, 3=OBC, 4=General (see socialCategoryLabel_,
  // ReportsCode.gs). Not every Block's Students sheet has this yet; blank/
  // missing just means the Reports dashboard's Category donut can't chart
  // that student, same "fails open, no error" convention as every other
  // optional column here (Roll Number, Subjects, ...).
  const idxCategory = headers.indexOf('Social Category');

  // Group every active student by their (normalized) School Code in one
  // pass, so every school in this Block's sheet gets built and cached
  // together, not just the one that was actually asked for.
  const bySchool = {};
  values.slice(1).forEach(r => {
    if (String(r[idx['Status']] || '').trim().toLowerCase() !== 'active') return;
    const code = normalizeCode_(r[idx['School Code']]);
    if (!code) return;
    if (!bySchool[code]) bySchool[code] = [];
    bySchool[code].push({
      studentId: normalizeCode_(r[idx['Student ID']]),
      name: String(r[idx['Name']] || '').trim(),
      classNum: normalizeCode_(r[idx['Class']]),
      section: String(r[idx['Section']] || '').trim(),
      gender: String(r[idx['Gender']] || '').trim(),
      rollNumber: idxRoll !== -1 ? String(r[idxRoll] || '').trim() : '',
      electives: idxSubjects !== -1 ? parseRoleList_(r[idxSubjects]) : [],
      socialCategory: idxCategory !== -1 ? String(r[idxCategory] || '').trim() : ''
    });
  });

  try {
    const cachePayload = {};
    Object.keys(bySchool).forEach(code => {
      cachePayload['marks_students_e' + epoch + '_' + code] = JSON.stringify(bySchool[code]);
    });
    cache.putAll(cachePayload, MARKS_CONFIG.CACHE_SECONDS);
  } catch (e) {
    Logger.log('marks students bulk cache put failed: ' + e);
  }

  return bySchool[target] || [];
}

/**
 * Which Class/Section combinations actually have active students at a
 * given school - { "9": ["A","B"], "12": ["A"], ... } - so the client can
 * only ever offer Class/Section choices that really exist there, instead
 * of a fixed 1-12 / A-E list that may not match reality at every school
 * (not every school runs every class, and section letters in use vary).
 */
function getClassSectionsForSchool_(schoolCode) {
  const students = getActiveStudentsForSchool_(schoolCode);
  const map = {};
  students.forEach(stu => {
    if (!stu.classNum || !stu.section) return;
    if (!map[stu.classNum]) map[stu.classNum] = [];
    if (map[stu.classNum].indexOf(stu.section) === -1) map[stu.classNum].push(stu.section);
  });
  Object.keys(map).forEach(c => map[c].sort());
  return map;
}

/**
 * Public endpoint the client calls once a School is selected, to populate
 * the Class then Section dropdowns from real data instead of a fixed list.
 * For Teacher, also narrows to THIS school's own Assigned Classes (from
 * scope.schoolAssignments - see getRoleScope_) - School Head/Block
 * Officer/Viewer/District Admin see every class that actually exists at
 * the school, since only Teacher carries a class-level restriction at all.
 *
 * Also returns this school's own School_Category_Code (schoolCategoryCode -
 * see getSchoolCategoryCode_, RegisterCode.gs) alongside the class map, in
 * the SAME round trip rather than a second one - MarksIndex.html's
 * updateExamRestrictionGate_ needs it to check Exams.School Categories
 * (examLocationEligible_'s own client-side mirror) the moment School
 * changes, and this is already the point where School selection resolves.
 */
function getClassSectionsForSchool(email, emailToken, whatsappToken, schoolCode) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken);
  if (!canView_(scope, schoolCode)) {
    throw new Error('Not authorised to view school "' + schoolCode + '". Your account resolved to: role(s)=[' +
      scope.roles.join(', ') + '], School Code(s)="' + scope.schoolAssignments.map(a => a.schoolCode).join(', ') + '", Block(s)="' + scope.blocks.join(', ') +
      '". If School Code/Block above look blank when they shouldn\'t, check the Responders column headers match exactly: "School Code", "Block".');
  }
  const map = getClassSectionsForSchool_(schoolCode);

  const assignment = getSchoolAssignment_(scope, schoolCode);
  const assignedClasses = assignment ? assignment.assignedClasses : [];
  if (assignedClasses.length) {
    Object.keys(map).forEach(c => {
      if (assignedClasses.indexOf(normalizeClassNum_(c)) === -1) delete map[c];
    });
  }
  return { classSections: map, schoolCategoryCode: getSchoolCategoryCode_(schoolCode) || '' }; // RegisterCode.gs
}

function getStudentsForClassSection_(schoolCode, classNum, section) {
  const targetClass = normalizeCode_(classNum);
  const targetSection = String(section || '').trim().toLowerCase();
  const roster = getActiveStudentsForSchool_(schoolCode)
    .filter(stu => stu.classNum === targetClass && stu.section.toLowerCase() === targetSection)
    .map(stu => ({ studentId: stu.studentId, name: stu.name, gender: stu.gender, rollNumber: stu.rollNumber, electives: stu.electives }));

  // Ascending by Roll Number - numeric-aware (so "2" sorts before "10"), with
  // a plain string fallback for anything non-numeric, and blanks pushed to
  // the end rather than sorting arbitrarily.
  roster.sort((a, b) => {
    if (!a.rollNumber && !b.rollNumber) return 0;
    if (!a.rollNumber) return 1;
    if (!b.rollNumber) return -1;
    const numA = Number(a.rollNumber), numB = Number(b.rollNumber);
    if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
    return a.rollNumber.localeCompare(b.rollNumber, undefined, { numeric: true });
  });

  return roster;
}

/**
 * Called periodically from the client while the grid is open, to stop the
 * 15-minute WhatsApp session / 1-hour email token from expiring mid-entry -
 * filling in a whole class's marks reasonably takes longer than a single
 * survey response does. Only refreshes tokens that are currently valid; a
 * genuinely invalid/foreign token is left to fail normally.
 */
function keepMarksSessionAlive(email, emailToken, whatsappToken) {
  const cache = CacheService.getScriptCache();
  const addr = String(email || '').trim().toLowerCase();

  const emailOk = isEmailVerified_(email, emailToken);
  if (emailOk) cache.put('email_verified_token_' + emailToken, addr, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);

  const session = getVerifiedWhatsAppSession_(whatsappToken);
  if (session) cache.put('session_' + whatsappToken, JSON.stringify(session), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);

  return { emailValid: emailOk, waValid: !!session };
}

// ============================================================
// BLOCK DATA SPREADSHEET ROUTING (Students + Marks_Class<N> sheets only -
// Responders/Subjects/Exams/Schools stay in the central spreadsheet)
// ============================================================
// Sheet "BlockDataSheets" (in the CENTRAL spreadsheet): Block | Spreadsheet ID
// Optional - if the sheet doesn't exist, or a given Block has no row in
// it, Students/Marks reads and writes simply fall back to the central
// spreadsheet exactly as they always did. This lets Blocks be migrated to
// their own spreadsheet one at a time (add a row once that Block's data
// has been copied over and verified) rather than needing all 15 done
// before any of this takes effect - same onboarding pattern as
// BlockMailRelays.

const BLOCK_DATA_CONFIG = { SHEET_NAME: 'BlockDataSheets', CACHE_SECONDS: 1800 };

function getBlockDataMap_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('block_data_map_v1');
  if (cached) return JSON.parse(cached);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BLOCK_DATA_CONFIG.SHEET_NAME);
  const map = {};
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    const idxBlock = headers.indexOf('Block');
    const idxId = headers.indexOf('Spreadsheet ID');
    if (idxBlock !== -1 && idxId !== -1) {
      values.slice(1).forEach(r => {
        const block = String(r[idxBlock] || '').trim();
        const id = String(r[idxId] || '').trim();
        if (block && id) map[block.toLowerCase()] = id;
      });
    }
  }
  try { cache.put('block_data_map_v1', JSON.stringify(map), BLOCK_DATA_CONFIG.CACHE_SECONDS); } catch (e) {}
  return map;
}

/** Run from the editor's function dropdown after adding/editing a BlockDataSheets row, for an instant refresh instead of waiting out the 30-minute cache. */
function clearBlockDataCache() {
  CacheService.getScriptCache().remove('block_data_map_v1');
  Logger.log('Block data spreadsheet map cache cleared - next Students/Marks read will re-read BlockDataSheets fresh.');
}

// Per-execution memo only (Apps Script doesn't persist top-level vars
// reliably across separate requests) - avoids re-opening the same Block
// spreadsheet multiple times within one grid load/save, which touches
// Students AND a Marks_Class sheet in the same request.
const _openBlockSpreadsheets_ = {};

/**
 * Returns the right Spreadsheet for this school - its Block's own
 * spreadsheet if one is on file in BlockDataSheets, otherwise the central
 * spreadsheet itself (same graceful-fallback pattern as sendRoutedEmail_ -
 * a Block not yet onboarded just keeps using central storage, nothing
 * breaks, you migrate Blocks one at a time).
 */
function getDataSpreadsheetForSchool_(schoolCode) {
  const block = getSchoolMeta_(schoolCode).block;
  const id = block ? getBlockDataMap_()[block.trim().toLowerCase()] : null;
  if (!id) return SpreadsheetApp.getActiveSpreadsheet(); // fallback: not yet onboarded
  if (!_openBlockSpreadsheets_[id]) {
    try {
      _openBlockSpreadsheets_[id] = SpreadsheetApp.openById(id);
    } catch (e) {
      // Stale/deleted/access-revoked Block Spreadsheet ID - fall back to
      // central storage for THIS request rather than letting an uncaught
      // exception take down every Students/Marks request for the whole
      // Block. Same graceful-fallback convention as the "not yet onboarded"
      // case just above, and as getOrCreateSurveyResponseSheet_'s identical
      // handling of a bad recorded external Spreadsheet ID.
      Logger.log('getDataSpreadsheetForSchool_: BlockDataSheets spreadsheet ID "' + id + '" for Block "' + block + '" could not be opened - falling back to central spreadsheet: ' + e);
      _openBlockSpreadsheets_[id] = SpreadsheetApp.getActiveSpreadsheet();
    }
  }
  return _openBlockSpreadsheets_[id];
}

/** Like mustGetSheet_, but looks in a SPECIFIC spreadsheet rather than always the central one - used for Students/Marks_Class<N>, which may live in a Block's own spreadsheet. */
function mustGetSheetIn_(spreadsheet, name) {
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: "' + name + '" in spreadsheet "' + spreadsheet.getName() + '" (' + spreadsheet.getUrl() + ').');
  return sheet;
}

// ============================================================
// MARKS SHEET (one per Exam x Class)
// ============================================================

function marksSheetName_(classNum) {
  return (MARKS_CONFIG.MARKS_SHEET_PREFIX + 'Class' + classNum).substring(0, 100);
}

/** Gets or creates the Marks_Class<N> sheet (one per class, holding every exam), adding any missing subject columns. Routed to the school's own Block spreadsheet (see getDataSpreadsheetForSchool_) if one is on file, otherwise the central spreadsheet. */
function getOrCreateMarksSheet_(schoolCode, classNum, subjects) {
  const ss = getDataSpreadsheetForSchool_(schoolCode);
  const name = marksSheetName_(classNum);
  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
    const header = MARKS_CONFIG.MARKS_META_COLS.concat(MARKS_CONFIG.EXAM_COLS).concat(subjects.map(s => s.name)).concat(MARKS_CONFIG.MARKS_TRAILER_COLS);
    sheet.appendRow(header);
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(2);
  } else {
    // Add any subject columns that don't exist yet (e.g. a new subject added later).
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const trailerStart = headers.length - MARKS_CONFIG.MARKS_TRAILER_COLS.length;
    subjects.forEach(s => {
      if (headers.indexOf(s.name) === -1) {
        sheet.insertColumnBefore(trailerStart + 1);
        sheet.getRange(1, trailerStart + 1).setValue(s.name);
        headers.splice(trailerStart, 0, s.name);
      }
    });
  }
  return sheet;
}

/**
 * Ensures every student in the roster has a row for THIS specific exam in
 * the class sheet (a student can have multiple rows - one per exam they've
 * been marked for); returns { "studentId|examId": rowNumber }. Row values
 * are written by header name rather than fixed positions, since column
 * order can shift slightly as subject columns get inserted over time.
 */
function ensureRosterRows_(sheet, roster, schoolMeta, schoolCode, section, examId, examName) {
  // Locked end-to-end (check-for-existing-row through append) because this
  // is called from both getMarksGrid (on load) and saveMarksGrid (on save) -
  // without the lock, two callers hitting the same brand-new School/Class/
  // Exam/Section combo at once can each see "row doesn't exist yet" and
  // both append, creating duplicate Student+Exam rows.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    throw new Error('Could not update the roster right now - another save is in progress. Please try again in a few seconds.');
  }
  try {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col = {};
    headers.forEach((h, i) => { col[h] = i; });

    const lastRow = sheet.getLastRow();
    const idToRow = {};
    if (lastRow > 1) {
      const existing = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
      existing.forEach((r, i) => {
        const sid = normalizeCode_(r[col['Student ID']]);
        const eid = String(r[col['Exam ID']] || '').trim();
        if (sid && eid) idToRow[sid + '|' + eid] = i + 2;
      });
    }

    const toAppend = [];
    const toAppendKeys = [];
    roster.forEach(stu => {
      const key = stu.studentId + '|' + examId;
      if (idToRow[key]) return;
      const row = new Array(sheet.getLastColumn()).fill('');
      row[col['Student ID']] = stu.studentId;
      row[col['Student Name']] = stu.name;
      row[col['School Code']] = schoolCode;
      row[col['School Name']] = schoolMeta.name;
      row[col['Block']] = schoolMeta.block;
      row[col['Cluster']] = schoolMeta.cluster;
      row[col['Section']] = section;
      row[col['Gender']] = stu.gender;
      row[col['Status']] = 'Active';
      row[col['Exam ID']] = examId;
      row[col['Exam Name']] = examName;
      toAppend.push(row);
      toAppendKeys.push(key);
    });

    if (toAppend.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
      const startRow = sheet.getLastRow() - toAppend.length + 1;
      toAppendKeys.forEach((key, i) => { idToRow[key] = startRow + i; });
    }
    return idToRow;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Loads the editable grid for one School/Class/Section/Exam:
 * { subjects: [{code,name,maxMarks,compulsory,enterable}],
 *   rows: [{studentId,name,marks:{code:val},enrolled:{code:bool}}], maxMarksDefault }
 * `enrolled` tells the client which subject cells apply to THIS student -
 * true for every compulsory subject, and for electives only if the
 * student's own Subjects (electives) list includes that Subject Code. Cells
 * where enrolled is false should render as blank/disabled in the grid
 * rather than an empty editable box, so a student never gets marks entered
 * for a subject they don't take.
 */
function getMarksGrid(email, emailToken, whatsappToken, schoolCode, classNum, section, examId) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken);
  if (!canView_(scope, schoolCode)) {
    throw new Error('Not authorised to view school "' + schoolCode + '". Your account resolved to: role(s)=[' +
      scope.roles.join(', ') + '], School Code(s)="' + scope.schoolAssignments.map(a => a.schoolCode).join(', ') + '", Block(s)="' + scope.blocks.join(', ') +
      '". If School Code/Block above look blank when they shouldn\'t, check the Responders column headers match exactly: "School Code", "Block".');
  }
  // Checked once here, for every role uniformly (School Head has no
  // class-level restriction in canEnter_ to catch this otherwise) - a
  // garbage/out-of-range classNum would otherwise silently create a junk
  // Marks_Class<N> sheet via marksSheetName_ instead of failing loudly.
  if (!isValidClassNum_(classNum)) throw new Error('Invalid class: "' + classNum + '" (must be 1-' + MARKS_CONFIG.MAX_CLASS + ').');

  const exam = getActiveExams().find(x => x.examId === examId);
  if (!exam) throw new Error('Exam not found or not active.');
  const locationCheck = examLocationEligible_(exam, schoolCode, classNum);
  if (!locationCheck.ok) throw new Error(locationCheck.message);

  const subjectsBeforeExamFilter = getSubjectsForClassExam_(classNum, exam.name);
  const subjectsAll = filterSubjectsForExam_(subjectsBeforeExamFilter, exam);
  // Distinguishes "nothing exists for this Class/Exam at all" (diagnoseEmptySubjects_'s
  // usual job) from "subjects exist, but Exams.Subjects filtered every one
  // of them out" - a different, exam-specific cause that diagnoseEmptySubjects_
  // wouldn't otherwise explain (it only knows about the Subjects sheet, not
  // this exam's own restriction list).
  const subjectsDiagnostic = subjectsAll.length > 0 ? null
    : subjectsBeforeExamFilter.length > 0
      ? (exam.subjects.included.length
          ? 'This exam only collects: ' + exam.subjects.included.join(', ') + ' - none of which apply to Class ' + classNum + '.'
          : 'This exam excludes: ' + exam.subjects.excluded.join(', ') + ' - which covers every subject offered for Class ' + classNum + '.')
      : diagnoseEmptySubjects_(classNum, exam.name);
  const roster = getStudentsForClassSection_(schoolCode, classNum, section);
  const schoolMeta = getSchoolMeta_(schoolCode);

  const sheet = getOrCreateMarksSheet_(schoolCode, classNum, subjectsAll);
  const idToRow = ensureRosterRows_(sheet, roster, schoolMeta, schoolCode, section, examId, exam.name);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const subjectColIdx = {};
  subjectsAll.forEach(s => { subjectColIdx[s.code] = headers.indexOf(s.name); });

  // Read the WHOLE data range in ONE call instead of one getRange().getValues()
  // PER STUDENT - looping a sheet read like that is the classic Apps Script
  // performance killer, and was almost certainly the entire cause of slow
  // loading (537 students previously meant 537 separate sheet reads here).
  const lastRow = sheet.getLastRow();
  const allDataRows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues() : [];
  const rowValuesByKey = {};
  Object.keys(idToRow).forEach(key => {
    rowValuesByKey[key] = allDataRows[idToRow[key] - 2]; // sheet row 2 = allDataRows index 0
  });

  const rows = roster.map(stu => {
    const rowVals = rowValuesByKey[stu.studentId + '|' + examId] || [];
    const marks = {};
    const enrolled = {};
    subjectsAll.forEach(s => {
      const ci = subjectColIdx[s.code];
      const isEnrolled = studentTakesSubject_(stu, s);
      enrolled[s.code] = isEnrolled;
      marks[s.code] = isEnrolled && ci !== -1 && rowVals[ci] !== '' && rowVals[ci] !== undefined ? rowVals[ci] : null;
    });
    return { studentId: stu.studentId, rollNumber: stu.rollNumber, name: stu.name, gender: stu.gender, marks: marks, enrolled: enrolled };
  });

  const examOk = examEligible_(scope, exam);
  const subjects = subjectsAll.map(s => ({
    code: s.code,
    name: s.name,
    maxMarks: s.maxMarks,
    compulsory: s.compulsory,
    // examOk gates ALL subjects uniformly for this exam - a responder
    // failing Exams.Designation sees the grid (still view-only, same as
    // any other view-only role) but can't enter marks for ANY subject in
    // this specific exam, regardless of their normal School/Class/Subject
    // scoping via canEnter_.
    enterable: examOk && canEnter_(scope, schoolCode, classNum, s.code, s.name)
  }));

  return {
    subjects: subjects,
    rows: rows,
    maxMarksDefault: exam.maxMarksDefault, // reference total only (sum of subjects' Maximum Marks) - not used for per-cell validation, see subject.maxMarks
    schoolName: schoolMeta.name,
    canEnterAny: subjects.some(s => s.enterable),
    subjectsDiagnostic: subjectsDiagnostic // null when subjects were found; a specific explanation string when subjects.length === 0 - see diagnoseEmptySubjects_
  };
}

/**
 * Saves a grid of edits.
 * edits = [{ studentId, subjectCode, marks }]  (marks: number, or '' / null to clear)
 */
function saveMarksGrid(email, emailToken, whatsappToken, schoolCode, classNum, section, examId, edits) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken);
  // Same check as getMarksGrid's entry point - see its comment.
  if (!isValidClassNum_(classNum)) return { status: 'error', message: 'Invalid class: "' + classNum + '" (must be 1-' + MARKS_CONFIG.MAX_CLASS + ').' };

  const exam = getActiveExams().find(x => x.examId === examId);
  if (!exam) return { status: 'error', message: 'Exam not found or not active.' };
  const locationCheck = examLocationEligible_(exam, schoolCode, classNum);
  if (!locationCheck.ok) return { status: 'error', message: locationCheck.message };
  if (!examEligible_(scope, exam)) {
    return { status: 'error', message: 'You are not eligible to enter marks for this exam.' };
  }

  // Filtered the same way getMarksGrid's OWN subjectsAll is (see
  // filterSubjectsForExam_) - subjectObj lookups below fail with "Unknown
  // subject" for any edit targeting a subject this exam excludes, exactly
  // as if that subject simply didn't exist for this Class/Exam at all.
  const subjectsAll = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.name), exam);
  const roster = getStudentsForClassSection_(schoolCode, classNum, section);
  const rosterById = {};
  roster.forEach(s => { rosterById[s.studentId] = s; });
  const schoolMeta = getSchoolMeta_(schoolCode);

  const sheet = getOrCreateMarksSheet_(schoolCode, classNum, subjectsAll);
  const idToRow = ensureRosterRows_(sheet, roster, schoolMeta, schoolCode, section, examId, exam.name);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const lastUpdatedByCol = headers.indexOf('Last Updated By') + 1;
  const lastUpdatedOnCol = headers.indexOf('Last Updated On') + 1;

  let applied = 0;
  const errors = [];
  const editsToApply = []; // { rowNum, colNum, value }

  (edits || []).forEach(edit => {
    const student = rosterById[edit.studentId];
    if (!student) { errors.push('Unknown student: ' + edit.studentId); return; }
    const subjectObj = subjectsAll.find(s => s.code === edit.subjectCode);
    if (!subjectObj) { errors.push('Unknown subject: ' + edit.subjectCode); return; }
    if (!canEnter_(scope, schoolCode, classNum, edit.subjectCode, subjectObj.name)) { errors.push('Not authorised for subject ' + edit.subjectCode); return; }
    if (!studentTakesSubject_(student, subjectObj)) {
      errors.push(edit.studentId + ' is not enrolled in ' + subjectObj.name + ' (not a compulsory subject and not listed in their electives).');
      return;
    }

    const raw = edit.marks;
    let value = '';
    if (raw !== '' && raw !== null && raw !== undefined) {
      const rawStr = String(raw).trim();
      const statusMatch = MARKS_CONFIG.STATUS_VALUES.find(v => v.toLowerCase() === rawStr.toLowerCase());
      if (statusMatch) {
        value = statusMatch; // store canonical casing regardless of how it was typed/pasted
      } else {
        const n = Number(raw);
        const subjectMax = subjectObj.maxMarks;
        if (isNaN(n) || n < 0 || n > subjectMax) {
          errors.push(edit.studentId + ' / ' + edit.subjectCode + ': marks must be 0-' + subjectMax + ', or one of: ' + MARKS_CONFIG.STATUS_VALUES.join(', '));
          return;
        }
        value = n;
      }
    }

    const rowNum = idToRow[edit.studentId + '|' + examId];
    const subjectName = subjectsAll.find(s => s.code === edit.subjectCode).name;
    const colNum = headers.indexOf(subjectName) + 1;
    editsToApply.push({ rowNum: rowNum, colNum: colNum, value: value });
    applied++;
  });

  // Batch every write - marks AND the Last Updated By/On columns - into ONE
  // read of the affected row span plus ONE setValues() call, instead of a
  // separate setValue() per edited cell and another pass per touched row.
  // Same fix as getMarksGrid's load-time change: Apps Script call overhead,
  // not data volume, is what makes a loop of small read/write calls slow -
  // a bulk import touching hundreds of students at once would otherwise
  // make Save just as slow as Load was.
  //
  // This read-modify-write is also locked: without it, two overlapping
  // saves (e.g. a Teacher and a Principal saving around the same time, or
  // two tabs) can each read the row span BEFORE the other's write lands,
  // so whichever setValues() runs last silently overwrites the other
  // save's cells on any row both touched.
  if (editsToApply.length) {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { status: 'error', message: 'Another save is in progress for this sheet - please try again in a few seconds.' };
    }
    try {
      const rowNums = editsToApply.map(e => e.rowNum);
      const minRow = Math.min.apply(null, rowNums);
      const maxRow = Math.max.apply(null, rowNums);
      const numCols = sheet.getLastColumn();
      const range = sheet.getRange(minRow, 1, maxRow - minRow + 1, numCols);
      const block = range.getValues();

      const now = new Date();
      const touchedRows = new Set();
      editsToApply.forEach(e => {
        block[e.rowNum - minRow][e.colNum - 1] = e.value;
        touchedRows.add(e.rowNum);
      });
      touchedRows.forEach(rowNum => {
        const idx = rowNum - minRow;
        if (lastUpdatedByCol > 0) block[idx][lastUpdatedByCol - 1] = email;
        if (lastUpdatedOnCol > 0) block[idx][lastUpdatedOnCol - 1] = now;
      });
      range.setValues(block);
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  if (errors.length && applied === 0) {
    return { status: 'error', message: errors.join('; ') };
  }
  return { status: applied > 0 ? 'success' : 'error', applied: applied, errors: errors };
}

// ============================================================
// CACHE INVALIDATION
// ============================================================

/**
 * Run this manually from the Apps Script editor's function dropdown after
 * editing Students, Subjects, or Responders, for an instant refresh instead
 * of waiting out MARKS_CONFIG.CACHE_SECONDS (default 15 minutes). Mirrors
 * the existing clearAllCaches() pattern in Code.gs, kept separate since
 * these are a different set of cache keys on a different (shorter) TTL.
 *
 * CacheService has no "clear by prefix" operation, so instead of trying to
 * enumerate and delete every school/email-specific key, this bumps a
 * version number ("epoch") that's baked into every marks cache key's
 * prefix - every getActiveStudentsForSchool_/getSubjectsForClassExam_/
 * getRoleScope_ call immediately starts reading and writing under the new
 * prefix, so the old entries become instantly unreachable (they just sit
 * inert in cache until they naturally expire on their own TTL - harmless,
 * nothing will ever read them again).
 */
function clearMarksCaches() {
  bumpMarksCacheEpoch_();
  Logger.log('Marks caches invalidated (epoch now ' + marksCacheEpoch_() + '). Every school/email will be freshly re-read on next use.');
}

/** Prefix every marks cache key with the current epoch, so clearMarksCaches() invalidates everything at once without needing to enumerate keys. */
function marksCacheEpoch_() {
  return PropertiesService.getScriptProperties().getProperty('MARKS_CACHE_EPOCH') || '0';
}

/**
 * Bumps the epoch by 1. Pulled out as its own function (rather than living
 * only inside clearMarksCaches) because it's also called automatically from
 * Code.gs's onEdit(e) - Apps Script only allows ONE function named onEdit
 * per project, so the Students/Subjects/Responders auto-invalidation trigger
 * lives in Code.gs's onEdit and calls this shared helper instead of
 * defining a second onEdit here.
 */
function bumpMarksCacheEpoch_() {
  const props = PropertiesService.getScriptProperties();
  const current = Number(props.getProperty('MARKS_CACHE_EPOCH') || '0');
  props.setProperty('MARKS_CACHE_EPOCH', String(current + 1));
}

// ============================================================
// SMALL HELPERS
// ============================================================

/**
 * Reads a "Yes"/"No" text cell (case-insensitive, trimmed) - distinct from
 * Code.gs's parseBool_, which only recognizes the literal "TRUE" (the text
 * a Sheets checkbox cell actually contains, used for Active/Required
 * columns elsewhere). Compulsory is typed as plain text ("Yes"/"No"), not
 * a checkbox, so parseBool_ would silently read every "Yes" as false -
 * this is the dedicated parser for that column. blankDefault controls what
 * an empty cell means (true here, since Compulsory blank = compulsory).
 */
function parseYesNo_(v, blankDefault) {
  const s = String(v || '').trim().toUpperCase();
  if (s === '') return blankDefault;
  return s === 'YES' || s === 'TRUE' || s === 'Y';
}