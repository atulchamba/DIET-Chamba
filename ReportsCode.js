/**
 * ============================================================
 * STUDENT PERFORMANCE REPORTS (ReportsCode.gs)
 * ============================================================
 * Reached via <yourWebAppUrl>?app=reports (Reports.html) - same "ConnectDIETChamba"-
 * via-WhatsApp verification as every other app in this project (Auth.gs).
 *
 * Auto-scopes exactly like Marks Collection's own access model (reuses
 * getRoleScope_/scopeHasRole_/getSchoolAssignment_, Markscode.gs, rather
 * than inventing a second authorization system): a Teacher only ever sees
 * the School+Class(es) on their own Responders row(s); a School Head
 * (Principal) sees every Class at their own School; a Block Officer sees
 * every School in their Block (or their own specific Schools, if
 * Responders has those on file instead of a Block); District-level roles
 * see the whole district. The client never picks a School/Class outside
 * what getReportFilters below actually offers, and getClassReport
 * re-checks the SAME access rules server-side regardless of what the
 * client sends - exactly the same "client offers only what's allowed,
 * server enforces it again anyway" pattern getClassSectionsForSchool/
 * getMarksGrid already use.
 */

/**
 * Temporary profiling instrumentation (2026-09-02) - logs elapsed
 * milliseconds for a labeled checkpoint via Logger.log, visible in Cloud
 * Logging/Stackdriver (appsscript.json's exceptionLogging) for a REAL user
 * request, not just a synthetic clasp run test. Added to find out where
 * getSchoolOverviewAcrossExams/getClassReport/getGradeDistributionAcrossExams
 * actually spend time (cache hit vs miss, which step) before making any further
 * architecture change based on a guess. Remove once the real bottleneck is
 * confirmed and addressed.
 */
function logTiming_(label, startMs) {
  Logger.log('[TIMING] ' + label + ': ' + (Date.now() - startMs) + 'ms');
}

/**
 * Stable string key for a Teacher's Assigned-Classes restriction (null for
 * everyone else) - 'ALL' for an unrestricted viewer, else a sorted comma-
 * joined class list, so two Teachers restricted to the same Classes at the
 * same School share one cache entry below rather than each getting their
 * own.
 */
function classRestrictionKey_(classRestriction) {
  return (classRestriction && classRestriction.length) ? classRestriction.slice().sort().join(',') : 'ALL';
}

/**
 * Short, fixed-length (32 hex chars) digest of a string - CacheService
 * rejects any key over ~250 characters ("Argument too large: key"), so this
 * is used wherever a cache key would otherwise need to embed an unbounded
 * list (e.g. every School Code in a Block, getSchoolComparisonReport below -
 * a Block with enough Schools blew straight past 250 characters live,
 * 2026-09-05). Two different inputs landing on the same hash would silently
 * merge their cache entries, but MD5 collisions are astronomically unlikely
 * for this project's actual input sizes (a few hundred School Codes at most).
 */
function shortHash_(str) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, str)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0'))
    .join('');
}

/**
 * Cache layer for a whole COMPUTED report/dashboard result (2026-09-02) -
 * sits on top of the sheet-level caches above (getMarksSheetRows_/
 * getActiveStudentsForSchool_), which still do the real work on a miss here
 * but themselves get bypassed entirely on a hit. Added because even an all-
 * cache-hits getSchoolDashboard call still does one chunked-cache read PER
 * CLASS at the School (8 classes -> ~1.5-2s of pure cache-reconstruction
 * overhead before any aggregation even starts, measured live) - collapsing
 * that to ONE cache read for a repeat view of the same (School, Exam) (or
 * School+Class+Section, or School+Subject) is the actual win here, not
 * avoiding Sheet reads a second time (the layer below already does that).
 *
 * Same ~100KB-per-value CacheService cap as everywhere else in this
 * project, so this MUST go through the chunked cache helpers
 * (putChunkedCache_/getChunkedCache_, Utilities.gs), not a plain
 * cache.put() - especially for a big School's "Students Needing Attention"
 * list inside a Dashboard payload.
 *
 * Invalidates via the same marksCacheEpoch_() prefix as everything else -
 * bumpMarksCacheEpoch_() now runs at the end of a successful saveMarksGrid
 * (added alongside this, 2026-09-02 - Apps Script's onEdit trigger does NOT
 * fire for the script's OWN setValues() calls, only a human editing a sheet
 * directly, so this needed to be explicit or a Teacher's own just-saved
 * marks would silently not show up here for up to MARKS_CONFIG.CACHE_SECONDS).
 */
function getCachedReportResult_(keyParts, block, computeFn) {
  const t0 = Date.now();
  const cache = CacheService.getScriptCache();
  // v4 (2026-09-07) - bump this version prefix EVERY time any report
  // endpoint's computed payload SHAPE changes (a new field added to a
  // cell, etc.), even when nothing about how Marks data itself is stored
  // changes - marksCacheEpoch_() alone only invalidates on a Marks DATA
  // change (saveMarksGrid), so an old cached response otherwise keeps
  // coming back missing whatever's new. v1->v2 added topPerformers
  // (getSchoolOverviewAcrossExams) and bandCounts/lowPerformers
  // (getSubjectAveragesAcrossExams); v2->v3 added topPerformers to
  // getSubjectAveragesAcrossExams too; v3->v4 added bandCountsByCategory/
  // bandCountsByGender to getSubjectAveragesAcrossExams's own cells - the
  // first case of this exact bug ("No students match for this subject"
  // with real ones underneath) was reported live before v1->v2 fixed it;
  // don't reintroduce it by forgetting this bump next time. v4->v5
  // (2026-09-09) - GRADE_BANDS_'s own KEY NAMES changed (Need Attention/
  // Progressing/Satisfactory/Very Good/Excellent -> Below Basic/Basic/
  // Proficient/Advanced), not just labels/cutoffs, so an old cached
  // bandCounts object would have entirely different keys than the new
  // GRADE_BAND_KEYS_ code now looks for - silently reading as all-zero
  // bands, not an error, until this bump forces a fresh compute. v5->v6
  // (2026-09-09, same day) - percentages are now rounded to a whole number
  // ("no percentage is required in decimal") instead of 2 decimal places
  // (getComparisonAcrossExams' classAvgPercentage/percentage,
  // getSchoolComparisonReport's avgPct/passRatePct/bySchoolSubject) - an
  // old cached entry would keep showing e.g. "46.33%" instead of "46%"
  // until this bump forces those two endpoints to recompute. v6->v7 (same
  // day) - getSubjectAveragesAcrossExams's own payload gained a new
  // schoolCategoryCode field (default Class-selection per School type) -
  // an old cached entry would just be missing it entirely otherwise.
  // v7->v8 (2026-09-12) - fixed a real correctness bug, not just a shape
  // change: every Class 11/12 Subject Name is now Stream-duplicated (one
  // Subjects-sheet row per Stream), and several endpoints
  // (computeSubjectAverageCellsForClass_'s rollup, getComparisonAcrossExams'
  // Total/%/Rank, getSchoolComparisonAcrossBlock's per-Subject averages)
  // were iterating every duplicate unconditionally instead of resolving
  // the one matching each student's own Stream
  // (resolveApplicableSubjectsForStudent_, this file) - inflating sums/
  // counts/Max-Marks totals for every Class 11/12 Subject. getComparisonAcrossExams
  // also now actually returns excludedSubjects (computed all along, never
  // sent to the client before). An old cached entry has the old, wrongly-
  // inflated numbers - this bump forces a fresh compute everywhere.
  // v8->v9 (2026-09-12, same day) - found the ACTUAL root cause of Stream-
  // based Subject-pill filtering still showing every Subject regardless of
  // Stream even after v8: the three dedicated Stream-split functions
  // (computeStreamSplitGradeBandsForClass_, computeStreamSplitFullCellsForClass_,
  // computeStreamSplitSubjectSumsForClass_ - and resolveApplicableSubjectsForStudent_
  // itself, added in v8) all shortcut straight to a Subject Name's ONE
  // candidate row when it isn't Stream-duplicated, skipping
  // subjectStreamMatches_ entirely - wrong when that lone candidate is
  // still Stream-scoped (e.g. "Biology" has only a Science row, no Arts/
  // Commerce version at all): a blank cell for a student who never takes
  // it counts as 0 (numericMarksForAverage_'s "blank counts as 0" rule),
  // so EVERY student, regardless of their own Stream, got a "Biology"
  // cell attached under their own Stream. Fixed by always calling
  // subjectStreamMatches_, never shortcutting on candidate count - an old
  // cached entry has Subjects wrongly attached to Streams that never
  // actually offered them.
  // v9->v10 (2026-09-12, same day) - found the REAL root cause of "School
  // Overview / Subject-wise Average Marks / Compare Marks shows No marks
  // recorded yet" for any School whose Classes are all outside 11-12: the
  // Subjects sheet's Classes 1-10 rows have the literal text "All" in
  // their Stream column (not a blank cell) - subjectStreamMatches_
  // (Markscode.gs) only ever recognized a genuinely BLANK Stream as "not
  // Stream-scoped", so "All" was treated as a real Stream name requiring
  // an exact match. Since only Class 11-12 students ever get a Stream
  // assigned, every Class 1-10 student's blank Stream never matched "All"
  // - silently rejecting every Subject for every student outside Classes
  // 11-12, DISTRICT-WIDE. Fixed by treating "All" (case-insensitive) the
  // same as blank. An old cached entry is empty/wrong for every such
  // School - this bump forces a fresh compute everywhere.
  //
  // block param added 2026-09-09 ("reports are slow", root-caused live) -
  // keys on BOTH the global epoch (Students/Subjects/Responders/Exams
  // config changes, district-wide-relevant) AND this Block's OWN marks
  // epoch (blockMarksEpoch_, Markscode.gs - bumped only when THIS Block's
  // marks are saved), so a marks save in a DIFFERENT Block no longer
  // busts this cache entry at all. Every existing call site already knows
  // its own Block (or can derive it from schoolCode via getSchoolMeta_)
  // for free.
  const cacheKey = 'report_v10_e' + marksCacheEpoch_() + '_b' + blockMarksEpoch_(block) + '_' + keyParts.join('_'); // Markscode.gs
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) {
    logTiming_('getCachedReportResult_ [' + keyParts[0] + '] - cache HIT', t0);
    return JSON.parse(cached);
  }

  const result = computeFn();
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(result), MARKS_CONFIG.CACHE_SECONDS); } catch (e) { // Utilities.gs
    Logger.log('report result cache put failed: ' + e);
  }
  logTiming_('getCachedReportResult_ [' + keyParts[0] + '] - cache MISS, computed+cached', t0);
  return result;
}

/**
 * Cached read of one Marks_Class<N> sheet's full data range - shared by
 * getClassReport, getSchoolOverviewAcrossExams, getGradeDistributionAcrossExams,
 * and getSubjectAveragesAcrossExams below, which otherwise each independently
 * call sheet.getDataRange().getValues() on every single request with NO
 * caching at all. For a Marks_ClassN sheet shared across an
 * entire Block (every School in that Block, not just one), that's a real,
 * consistently-paid cost on every single Dashboard/Grade-Distribution view -
 * found live 2026-09-02 when "View School Dashboard" was reported
 * consistently slow, not just once after a cache clear.
 *
 * Returns { headers, rows } (rows = values.slice(1), still unfiltered by
 * School Code/Exam ID - callers keep doing their own per-purpose filtering)
 * or null if the sheet doesn't exist. CacheService's ~100KB-per-key cap
 * means this MUST go through the chunked cache helpers (putChunkedCache_/
 * getChunkedCache_, Utilities.gs) - a plain cache.put() silently fails
 * (swallowed by this codebase's try/catch convention) once a sheet gets big
 * enough, which is exactly the getSchoolsData_ bug found earlier this
 * session, just for a different sheet.
 *
 * headers/rows are PROJECTED down to only the columns any report endpoint
 * actually reads (2026-09-07, "shrink the cached JSON" - confirmed live by
 * grepping every col['...'] lookup across this file before removing
 * anything) - every report builds its own col map fresh from whatever
 * headers come back here, so dropping a column both from headers AND every
 * row together is invisible to any caller that never referenced it.
 * Excluded: EXCLUDED_MARKS_REPORT_COLS_ below (fixed meta columns no report
 * reads - Roll Number in particular comes from the Students roster
 * elsewhere instead), and every Subject's own "<Subject> - Max Marks"
 * column (subjectMaxMarksColName_, Markscode.gs) - every report gets
 * maxMarks from the Subjects-sheet-derived value already on hand
 * (filterSubjectsForExam_/getSubjectsForClassExam_), never from this
 * sheet's own copy of it. Marks Collection's own live grid (getMarksGrid/
 * saveMarksGrid, Markscode.gs) reads the sheet separately with its own
 * (unprojected, uncached) call and is entirely unaffected by this.
 */
const EXCLUDED_MARKS_REPORT_COLS_ = ['Roll Number', 'School Name', 'Block', 'Cluster', 'Status', 'Last Updated By', 'Last Updated On'];

// In-execution memo (2026-09-09, fixing a real live perf bug found via
// clasp logs) - keyed by the SAME cacheKey getMarksSheetRows_ already
// builds below. Every School in a Block shares one Marks_ClassN sheet, so
// looping many Schools in the same Block+Class (a report's own
// getSubjectAveragesAcrossExams/getSchoolOverviewAcrossExams DON'T do this
// per-call, but a bulk multi-School caller like a rollup backfill utility
// does) used to pay a FULL CacheService round-trip + JSON.parse for every
// single School, even though the cache key - and therefore the cached
// VALUE - is identical for all of them (it's not keyed by School at all).
// This memo makes every call after the first one for a given Block+Class,
// within the SAME execution, an in-memory object lookup instead.
let marksSheetRowsMemo_ = {};

function getMarksSheetRows_(schoolCode, classNum) {
  const t0 = Date.now();
  const cache = CacheService.getScriptCache();
  const epoch = marksCacheEpoch_(); // Markscode.gs
  const blockEpoch = blockMarksEpoch_(getSchoolMeta_(schoolCode).block); // Markscode.gs
  const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  // v2 (2026-09-07) - bumped so the smaller projected shape takes effect
  // immediately instead of only once an old full-column cache entry
  // naturally expires (harmless either way - a stale full-column entry is
  // a strict superset and still works, just without the size benefit yet).
  //
  // blockEpoch added 2026-09-09 (report performance root-cause fix) - a
  // marks save in a DIFFERENT Block no longer busts this School's own
  // sheet-rows cache; see blockMarksEpoch_, Markscode.gs.
  const cacheKey = 'marks_sheet_rows_e' + epoch + '_b' + blockEpoch + '_v2_' + ss.getId() + '_' + classNum;
  if (marksSheetRowsMemo_.hasOwnProperty(cacheKey)) {
    logTiming_('getMarksSheetRows_ class ' + classNum + ' - in-memory memo HIT', t0);
    return marksSheetRowsMemo_[cacheKey];
  }
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) {
    const result = JSON.parse(cached);
    marksSheetRowsMemo_[cacheKey] = result;
    logTiming_('getMarksSheetRows_ class ' + classNum + ' - cache HIT (' + (result ? result.rows.length : 0) + ' rows)', t0);
    return result;
  }

  const tRead0 = Date.now();
  const sheet = ss.getSheetByName(marksSheetName_(classNum)); // Markscode.gs
  let result = null;
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const rawHeaders = values[0] || [];
    const keepIdx = [];
    rawHeaders.forEach((h, i) => {
      const name = String(h || '');
      if (EXCLUDED_MARKS_REPORT_COLS_.indexOf(name) !== -1) return;
      if (/ - Max Marks$/.test(name)) return;
      keepIdx.push(i);
    });
    const headers = keepIdx.map(i => rawHeaders[i]);
    const rows = values.slice(1).map(row => keepIdx.map(i => row[i]));
    result = { headers: headers, rows: rows };
  }
  logTiming_('getMarksSheetRows_ class ' + classNum + ' - cache MISS, sheet read (' + (result ? result.rows.length : 0) + ' rows)', tRead0);

  const tPut0 = Date.now();
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(result), MARKS_CONFIG.CACHE_SECONDS); } catch (e) { // Utilities.gs
    Logger.log('marks sheet rows cache put failed: ' + e);
  }
  logTiming_('getMarksSheetRows_ class ' + classNum + ' - cache put', tPut0);
  marksSheetRowsMemo_[cacheKey] = result;
  logTiming_('getMarksSheetRows_ class ' + classNum + ' - TOTAL', t0);
  return result;
}

/**
 * PUBLIC (google.script.run) endpoint - the report page's own filter
 * panel calls this once after verification to find out which Schools (and,
 * for a Teacher, which Classes within each) this person may run a report
 * for. Mirrors canView_'s own layered fallback (Markscode.gs) exactly, PLUS
 * narrows by Assigned Classes for Teacher specifically - canView_ itself
 * has no class dimension (Marks Collection's own view-access check is
 * School-level only), but a Reports "Teacher sees their class" requirement
 * needs one, so this file adds it via reportableSchoolCodes_ below.
 */
function getReportFilters(email, emailToken, whatsappToken) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const R = MARKS_CONFIG.ROLES;

  const schoolCodes = reportableSchoolCodes_(scope); // this file, below

  // Single schoolCode -> {name,block,cluster} lookup from ONE
  // getLocationHierarchy_() read, instead of calling getSchoolMeta_ (its
  // own linear tree walk, Markscode.gs) once PER school below (2026-09-01
  // fix) - trivial for a Teacher's one or two schools, but a District
  // Administrator or district-wide Viewer (Deputy Director/DIET Lecturer/
  // DIET Principal) can have 1000+ reportable schools, and getSchoolMeta_
  // isn't memoized within a single execution - same "don't call an
  // uncached-per-call lookup in a loop" bug class GenerateDummyMarks.gs hit
  // earlier, just triggered here by a district-wide role instead of a bulk
  // data script.
  const tree = getLocationHierarchy_(); // Utilities.gs, cached
  const metaByCode = {};
  Object.keys(tree).forEach(block => {
    Object.keys(tree[block]).forEach(cluster => {
      tree[block][cluster].forEach(s => { metaByCode[normalizeCode_(s.code)] = { name: s.name, block: block, cluster: cluster }; });
    });
  });

  const schools = schoolCodes.map(code => {
    const meta = metaByCode[normalizeCode_(code)];
    const assignment = getSchoolAssignment_(scope, code); // Markscode.gs - null unless this scope has an actual Responders row for this School (Block Officer/District/Viewer scoping by Block doesn't come from a specific row)
    const restrictedClasses = scopeHasRole_(scope, R.TEACHER) && assignment && assignment.assignedClasses.length
      ? assignment.assignedClasses
      : null; // null = every class at this school is reportable
    return meta ? { schoolCode: code, schoolName: meta.name, block: meta.block, cluster: meta.cluster, classes: restrictedClasses } : null;
  }).filter(Boolean); // a School Code with a blank Block/Cluster on "Schools" has no tree entry at all (see getSchoolsData_'s "invisibleSchools" logging) - same "unselectable in the picker" convention as everywhere else, since there'd be no name/block/cluster to show or filter by anyway
  schools.sort((a, b) => a.schoolName.localeCompare(b.schoolName));

  return {
    schools: schools,
    identity: getResponderIdentitySummary_(scope.email), // Utilities.gs
    scopeLevel: computeScopeLevel_(scope) // Markscode.gs - which of the District/Block/Cluster dropdowns Reports.html actually needs to show
  };
}

/**
 * Every School Code this scope may run a report for - same layered
 * fallback canView_ (Markscode.gs) uses (District Admin -> everyone;
 * School Head/Teacher -> their own School(s); Block Officer -> their own
 * School(s) if any are on file, else every School in their Block; Viewer ->
 * district-wide posts always see everything, else their School(s)/Block,
 * else district-wide by default).
 *
 * Every role this scope holds is checked INDEPENDENTLY and the results
 * UNIONED (not an exclusive if/else-if returning on the first matching
 * role) - same reasoning/fix as canView_, Markscode.gs, 2026-09-01: a
 * Principal who is ALSO a BPO (Staff_Type=Principal, Role=BPO on
 * Responders) must get their own school PLUS every school in their Block,
 * not just whichever role happened to be checked first.
 */
function reportableSchoolCodes_(scope) {
  const R = MARKS_CONFIG.ROLES;
  if (scopeHasRole_(scope, R.DISTRICT_ADMIN)) return allSchoolCodesInDistrict_(); // this file, below

  const codes = new Set();

  if (scopeHasRole_(scope, R.SCHOOL_HEAD) || scopeHasRole_(scope, R.TEACHER)) {
    scope.schoolAssignments.forEach(a => codes.add(a.schoolCode));
  }

  if (scopeHasRole_(scope, R.BLOCK_OFFICER)) {
    if (scope.schoolAssignments.length) {
      scope.schoolAssignments.forEach(a => codes.add(a.schoolCode));
    } else if (scope.blocks.length) {
      schoolCodesInBlocks_(scope.blocks).forEach(c => codes.add(c)); // this file, below
    }
    // else: fails closed for BLOCK_OFFICER's own logic (no School Code and
    // no Block on file), same as canView_ - other roles above/below may
    // still contribute codes independently.
  }

  if (scopeHasRole_(scope, R.VIEWER)) {
    const isDistrictWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      DISTRICT_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isDistrictWidePost) return allSchoolCodesInDistrict_(); // broadest possible - short-circuits the union entirely

    // Block-wide/Cluster-wide posts (BEEO/BPO, Principal Cluster School -
    // RegisterCode.gs, 2026-09-01) - fails closed (contributes nothing, same
    // as canView_'s matching branches) rather than falling through to the
    // full-district default below when they have no Block/Cluster on file.
    const isBlockWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      BLOCK_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isBlockWidePost) {
      if (scope.blocks && scope.blocks.length) {
        let blockCodes = schoolCodesInBlocks_(scope.blocks);
        // BEEO specifically (not BPO) is further narrowed to Primary/Middle -
        // see BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_, RegisterCode.gs, and
        // canView_'s matching filter, Markscode.gs.
        const isBeeo = scope.designations.concat(scope.assignedRoles).some(v => String(v).trim().toLowerCase() === 'beeo');
        if (isBeeo) {
          blockCodes = blockCodes.filter(code => {
            const categoryCode = getSchoolCategoryCode_(code); // RegisterCode.gs
            return !categoryCode || !BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_.includes(categoryCode); // RegisterCode.gs
          });
        }
        blockCodes.forEach(c => codes.add(c));
      }
    } else {
      const isClusterWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
        CLUSTER_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
      );
      if (isClusterWidePost) {
        // scope.clusters may be missing on a cache entry from before this
        // field existed (marks_scope cache) - see canView_'s matching guard,
        // Markscode.gs.
        if (scope.clusters && scope.clusters.length) {
          schoolCodesInClusters_(scope.clusters).forEach(c => codes.add(c));
        }
      } else {
        // Generic Viewer fallback - no special-cased designation on this scope at all.
        if (scope.schoolAssignments.length) {
          scope.schoolAssignments.forEach(a => codes.add(a.schoolCode));
        } else if (scope.blocks.length) {
          schoolCodesInBlocks_(scope.blocks).forEach(c => codes.add(c));
        } else {
          return allSchoolCodesInDistrict_(); // no School/Block on file either - district-wide default, same as canView_
        }
      }
    }
  }

  return Array.from(codes);
}

/**
 * Normalizes/de-dupes a client-submitted array of School Codes, then
 * intersects it with reportableSchoolCodes_(scope) above (2026-09-13, "All"
 * consolidation) - Reports.html's own Block/Cluster/School dropdowns
 * (getSelectedScope_) decide WHICH codes to ask for, but this is what
 * actually decides which of them the caller may see, same "client offers,
 * server enforces it again anyway" pattern as every other endpoint in this
 * file. Never trust the array itself as authorization - a request for 500
 * School Codes where the caller is only authorised for 3 silently returns
 * just those 3, not an error, matching how a single unauthorised schoolCode
 * has always been handled elsewhere on this page (a thrown Error), except
 * here a PARTIAL match is expected and fine (the caller's own dropdown
 * would never have offered the disallowed ones in the first place).
 */
function resolveAndAuthorizeSchoolCodes_(scope, requestedCodes) {
  const allowed = new Set(reportableSchoolCodes_(scope).map(normalizeCode_)); // this file, above; Markscode.gs
  const seen = new Set();
  const result = [];
  (requestedCodes || []).forEach(function (raw) {
    const code = normalizeCode_(raw); // Markscode.gs
    if (!code || seen.has(code) || !allowed.has(code)) return;
    seen.add(code);
    result.push(code);
  });
  return result;
}

/** Every School Code in the district, flattened off the shared Location tree (Utilities.gs, cached). */
function allSchoolCodesInDistrict_() {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const codes = [];
  Object.keys(tree).forEach(block => {
    Object.keys(tree[block]).forEach(cluster => {
      tree[block][cluster].forEach(s => codes.push(s.code));
    });
  });
  return codes;
}

/** Every School Code belonging to any of the given Block names. Both sides go through stripLocationCodeSuffix_ (Markscode.gs) - the tree's own Block keys are already code-stripped by getSchoolsData_ (Utilities.gs), but the caller's raw Block values (scope.blocks, hand-typed on Responders) may or may not carry the same "(code)" suffix - see stripLocationCodeSuffix_'s own comment for the live example that broke this silently. */
function schoolCodesInBlocks_(blocks) {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const targets = blocks.map(b => stripLocationCodeSuffix_(b).toLowerCase()); // Markscode.gs
  const codes = [];
  Object.keys(tree).forEach(block => {
    if (targets.indexOf(stripLocationCodeSuffix_(block).toLowerCase()) === -1) return; // Markscode.gs
    Object.keys(tree[block]).forEach(cluster => {
      tree[block][cluster].forEach(s => codes.push(s.code));
    });
  });
  return codes;
}

/** Every School Code belonging to any of the given Cluster names - same shape as schoolCodesInBlocks_ above, one level down the hierarchy, same stripLocationCodeSuffix_ normalization on both sides (Markscode.gs). A Cluster name is only unique within its own Block in this tree, so this matches by Cluster name alone across every Block (Cluster names aren't expected to collide across Blocks in practice). */
function schoolCodesInClusters_(clusters) {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const targets = clusters.map(c => stripLocationCodeSuffix_(c).toLowerCase()); // Markscode.gs
  const codes = [];
  Object.keys(tree).forEach(block => {
    Object.keys(tree[block]).forEach(cluster => {
      if (targets.indexOf(stripLocationCodeSuffix_(cluster).toLowerCase()) === -1) return; // Markscode.gs
      tree[block][cluster].forEach(s => codes.push(s.code));
    });
  });
  return codes;
}

/**
 * PUBLIC (google.script.run) endpoint - the actual report. Re-validates
 * access server-side (never trusts the client's School/Class selection
 * just because getReportFilters offered it) via reportableSchoolCodes_ and,
 * for a Teacher, their own Assigned Classes - same defense-in-depth
 * convention getMarksGrid/saveMarksGrid already follow for canEnter_.
 *
 * One data pass: reads the WHOLE Marks_Class<N> sheet ONCE (not once per
 * exam/student - see saveMarksGrid's own comment on this exact principle),
 * then computes, per Exam this Class is actually eligible for
 * (examLocationEligible_): each student's total/percentage and class rank
 * (standard competition ranking - tied percentages share a rank, the next
 * rank skips accordingly), plus each subject's class average. `section` is
 * optional - blank means every Section at this School+Class combined.
 */
/**
 * PUBLIC (google.script.run) endpoint - "Comparison Across Exams". Fetches
 * EVERY Class's exam data (every active Exam, every Subject, every
 * Student's marks) in one call (2026-09-02 rewrite of the former
 * getClassReport, which took one Class+Section at a time and required a
 * fresh server round-trip whenever either was changed - same reasoning as
 * getGradeDistributionAcrossExams/getSubjectAveragesAcrossExams above). The
 * client (Reports.html) gets its own Class toggle row (single Class shown
 * at a time - Subjects/ranks/detail tables are inherently Class-specific,
 * unlike Grade Distribution/Subject-wise Average Marks' poolable band-
 * counts/percentages) and a Section toggle row that only FILTERS which
 * students appear in the already-fetched Class's tables, entirely client-
 * side, with zero further server calls.
 *
 * Rank/percentage/Class Average are computed ONCE server-side across the
 * WHOLE Class (every Section together) - toggling a subset of Sections
 * client-side only changes which rows are shown, not the rank/average
 * itself. This matches this endpoint's own former "All Sections" (blank
 * section argument) behavior, which is now the only server-side mode.
 *
 * Returns { schoolName, block, classNums, classSections: {classNum:
 * [section,...]}, demographicsByClassSection, classData: {classNum:
 * {exams: [{examId, examName, subjects, classAverages, classAvgPercentage,
 * studentCount, students}]}} }. Each student row also carries `gender`/
 * `category` labels (2026-09-03, "Trends over Exams" grouped bar) - the
 * client pools these client-side from the already-recomputed per-Exam
 * total/maxTotal (recomputeForVisibleSubjects_, Reports.html), same
 * weighted-sum-then-divide-once convention as every other average in this
 * project, never re-fetched from the server.
 */
function getComparisonAcrossExams(email, emailToken, whatsappToken, schoolCode) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  if (!reportableSchoolCodes_(scope).some(c => normalizeCode_(c) === normalizeCode_(schoolCode))) { // Markscode.gs
    throw new Error('You are not authorised to view reports for this school.');
  }

  const R = MARKS_CONFIG.ROLES;
  let classRestriction = null;
  if (scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, schoolCode); // Markscode.gs
    if (assignment && assignment.assignedClasses.length) classRestriction = assignment.assignedClasses;
  }

  // Cache layer for the WHOLE computed result - see getCachedReportResult_ above.
  const schoolBlock = getSchoolMeta_(schoolCode).block; // Markscode.gs
  return getCachedReportResult_(['comparison', normalizeCode_(schoolCode), classRestrictionKey_(classRestriction)], schoolBlock, function () {
  const schoolMeta = getSchoolMeta_(schoolCode); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode) // Markscode.gs, cached
    .filter(s => !classRestriction || classRestriction.indexOf(s.classNum) !== -1);
  const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_).sort((a, b) => classSortValue_(a) - classSortValue_(b)); // Markscode.gs
  if (classNums.length === 0) return { schoolName: schoolMeta.name, block: schoolMeta.block, classNums: [], classSections: {}, demographicsByClassSection: {}, classData: {} };

  const demographicsByClassSection = demographicsByClassSection_(roster); // this file, above
  const classSections = {};
  classNums.forEach(c => { classSections[c] = Object.keys(demographicsByClassSection[c] || {}).sort(); });

  const rollByStudentId = {};
  roster.forEach(stu => { rollByStudentId[stu.studentId] = stu.rollNumber; });
  // studentInfoById (2026-09-12) - needed by resolveApplicableSubjectsForStudent_
  // below (Stream, for a Class 11/12 Subject Name that's Stream-duplicated).
  const studentInfoById = {};
  roster.forEach(stu => { studentInfoById[stu.studentId] = stu; });

  // Ascending by Roll Number - numeric-aware, blanks pushed to the end -
  // same convention getStudentsForClassSection_ (Markscode.gs) already
  // uses, reproduced here rather than shared since that function returns a
  // different shape (no marks) and is scoped to one Section only.
  function byRollNumber_(a, b) {
    if (!a.rollNumber && !b.rollNumber) return 0;
    if (!a.rollNumber) return 1;
    if (!b.rollNumber) return -1;
    const numA = Number(a.rollNumber), numB = Number(b.rollNumber);
    if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
    return a.rollNumber.localeCompare(b.rollNumber, undefined, { numeric: true });
  }

  const targetSchool = normalizeCode_(schoolCode);
  const classData = {};

  // Class is the OUTER loop, same "read each Class's Marks sheet ONCE
  // regardless of how many Exams exist" technique as
  // getGradeDistributionAcrossExams/getSubjectAveragesAcrossExams above.
  classNums.forEach(classNum => {
    const exams = getActiveExams().filter(exam => examLocationEligible_(exam, schoolCode, classNum).ok); // Markscode.gs
    if (exams.length === 0) { classData[classNum] = { exams: [] }; return; }

    const examsById = {};
    exams.forEach(exam => { examsById[exam.examId] = exam; });

    const subjectsByExamId = {};
    exams.forEach(exam => {
      subjectsByExamId[exam.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); // Markscode.gs
    });

    const sheetData = getMarksSheetRows_(schoolCode, classNum); // this file, above - cached, shared with the other report endpoints
    const rowsByExamId = {}; // examId -> [{studentId,name,rollNumber,section,gender,marks:{code:num|''},excludedSubjects:{code:true,...}}]
    exams.forEach(exam => { rowsByExamId[exam.examId] = []; });

    if (sheetData) {
      const col = {};
      sheetData.headers.forEach((h, i) => { col[h] = i; });

      sheetData.rows.forEach(r => {
        const examId = String(r[col['Exam ID']] || '').trim();
        if (!examsById[examId]) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return;
        if (isRowMigrated_(r, col)) return; // this file, above

        const studentId = normalizeCode_(r[col['Student ID']]);
        const info = studentInfoById[studentId];

        const marks = {};
        // excludedSubjects (2026-09-05, "non numerical marks... considered
        // as 0, except value Migrated"/"Not Opted") - display's marks[]
        // stays exactly as before (blank for every non-numeric value,
        // unchanged), so this flags ONLY which Subjects said "Migrated" or
        // "Not Opted" specifically, letting the client
        // (recomputeForVisibleSubjects_, Reports.html) exclude just those
        // from Total/%/Rank while counting every OTHER blank/status Subject
        // as 0. A per-Subject "Migrated" cell should only ever occur in a
        // row where isRowMigrated_ ALSO returned true (already skipped
        // above) after the 2026-09-04/05 data cleanup, but this stays
        // defensive rather than assuming that always holds. "Not Opted" is
        // how a Teacher marks an elective a student never took - see
        // numericMarksForAverage_'s own comment for why this can't be
        // inferred automatically.
        const excludedSubjects = {};
        // applicableCodes (2026-09-12) - a Class 11/12 Subject Name can be
        // Stream-duplicated (subjectsByExamId[examId] carries every
        // candidate row); resolveApplicableSubjectsForStudent_ (above)
        // picks the ONE candidate matching this student's own Stream. Every
        // OTHER candidate sharing that Name is flagged excludedSubjects
        // below, same as Migrated/Not Opted, so Total/%/Rank and the
        // per-Subject drill-down (avgSubjectComparisonTableHtml_,
        // Reports.html) never count a Subject this student's Stream never
        // actually offered.
        const applicableCodes = {};
        resolveApplicableSubjectsForStudent_(subjectsByExamId[examId], info || {}).forEach(s => { applicableCodes[s.code] = true; });
        subjectsByExamId[examId].forEach(s => {
          const ci = col[s.name];
          const v = ci !== undefined ? r[ci] : '';
          const n = numericMarksOrNull_(v); // this file, above - a status value (Pending/Absent/...) counts as unanswered, same as blank
          marks[s.code] = (n === null) ? '' : n;
          const vLower = String(v).trim().toLowerCase();
          if (n === null && (vLower === 'migrated' || vLower === 'not opted')) excludedSubjects[s.code] = true;
          if (!applicableCodes[s.code]) excludedSubjects[s.code] = true;
        });

        rowsByExamId[examId].push({
          studentId: studentId,
          name: String(r[col['Student Name']] || '').trim(),
          rollNumber: rollByStudentId[studentId] || '',
          section: String(r[col['Section']] || '').trim(),
          gender: String(r[col['Gender']] || '').trim(),
          category: String(r[col['Social Category']] || '').trim(),
          marks: marks,
          excludedSubjects: excludedSubjects
        });
      });
    }

    const examReports = exams.map(exam => {
      const subjects = subjectsByExamId[exam.examId];
      const rows = rowsByExamId[exam.examId];

      const students = rows.map(row => {
        let total = 0, maxTotal = 0, answered = 0;
        subjects.forEach(s => {
          // 2026-09-05, "non numerical marks... considered as 0, except
          // Migrated"/"Not Opted" - a Subject flagged in excludedSubjects is
          // still fully excluded; every OTHER blank Subject counts as 0 out
          // of its own Max Marks. (These total/maxTotal/percentage/rank
          // fields are actually superseded by the client's own
          // recomputeForVisibleSubjects_ for display - kept correct here
          // anyway rather than left stale, in case anything else ever reads them.)
          // Checked BEFORE `answered` below (2026-09-12 reorder) - a Class
          // 11/12 Subject Name's Stream-duplicate candidates all read the
          // SAME underlying Marks-sheet column (see applicableCodes' own
          // comment above), so row.marks[s.code] holds the SAME non-blank
          // value for every duplicate even though only ONE candidate is
          // actually this student's own Stream; counting `answered` before
          // this check inflated it once per duplicate the same way
          // total/maxTotal used to.
          if (row.excludedSubjects && row.excludedSubjects[s.code]) return;
          // answered stays "genuinely graded only" (unaffected by the
          // average-calculation change below) - used for Appeared tracking
          // (line ~2214, Reports.html), same "0 stand-in doesn't count as
          // appeared" principle as numericMarksOrNull_ elsewhere.
          if (row.marks[s.code] !== '') answered++;
          total += (row.marks[s.code] === '') ? 0 : row.marks[s.code];
          maxTotal += s.maxMarks;
        });
        return {
          studentId: row.studentId, name: row.name, rollNumber: row.rollNumber, section: row.section,
          gender: genderLabel_(row.gender), category: socialCategoryLabel_(row.category),
          // excludedSubjects (2026-09-12 - was computed above but never
          // actually returned to the client, silently defeating the
          // "excludedSubjects flag skips this Subject for that student
          // entirely" rule everywhere the client tries to read it, e.g.
          // avgSubjectComparisonTableHtml_'s per-Subject drill-down,
          // Reports.html) - now included so that rule actually works.
          marks: row.marks, excludedSubjects: row.excludedSubjects, total: total, maxTotal: maxTotal, answered: answered,
          percentage: maxTotal > 0 ? Math.round((total / maxTotal) * 100) : null
        };
      });
      students.sort(byRollNumber_);

      // Standard competition ranking (1-2-2-4) over students who actually
      // have a percentage - a student with zero subjects marked yet gets
      // rank null, not lumped in at the bottom as if they scored 0%.
      const ranked = students.filter(s => s.percentage !== null).slice().sort((a, b) => b.percentage - a.percentage);
      let rank = 0, lastPct = null;
      ranked.forEach((s, i) => {
        if (s.percentage !== lastPct) { rank = i + 1; lastPct = s.percentage; }
        s.rank = rank;
      });
      students.forEach(s => { if (s.percentage === null) s.rank = null; });

      // 2026-09-05, "non numerical marks... considered as 0, except
      // Migrated"/"Not Opted" - a row whose excludedSubjects flags this
      // Subject is excluded from the average entirely; every other row
      // counts (blank/status cells as 0, numeric cells as themselves).
      const classAverages = {};
      subjects.forEach(s => {
        const eligible = rows.filter(r => !(r.excludedSubjects && r.excludedSubjects[s.code]));
        const values = eligible.map(r => r.marks[s.code] === '' ? 0 : r.marks[s.code]);
        classAverages[s.code] = values.length ? Math.round((values.reduce((a, b) => a + b, 0) / values.length) * 100) / 100 : null;
      });
      // % of average, not average of % (2026-09-05 fix, reported live -
      // same fix as Reports.html's own classAvgFromStudents_/"% of Average"
      // column) - sums every student's raw total/maxTotal FIRST, then takes
      // ONE percentage of that sum. This field is currently unread by the
      // client (superseded by its own recomputeForVisibleSubjects_/
      // classAvgFromStudents_, per the comment above), but kept correct
      // rather than left wrong in case anything else ever reads it.
      let classSumTotal = 0, classSumMaxTotal = 0;
      students.forEach(s => { if (s.percentage === null) return; classSumTotal += s.total; classSumMaxTotal += s.maxTotal; });
      const classAvgPercentage = classSumMaxTotal > 0 ? Math.round((classSumTotal / classSumMaxTotal) * 100) : null;

      return {
        // examName sent to the client is the RAW short form ("Test 1"), not
        // the Title (2026-09-03 - Title is deliberately long/informative for
        // marks/survey entry context, MarksIndex.html/Builder.html, and
        // would make Reports' pill buttons/headers/chart labels unusably
        // wide). Markscode.gs's getActiveExams() is untouched - only these 4
        // Reports payloads prefer the short raw name over Title.
        examId: exam.examId, examName: exam.examName,
        subjects: subjects.map(s => ({ code: s.code, name: s.name, maxMarks: s.maxMarks })),
        classAverages: classAverages, classAvgPercentage: classAvgPercentage,
        studentCount: students.length,
        students: students
      };
    });

    classData[classNum] = { exams: examReports };
  });

  return { schoolName: schoolMeta.name, block: schoolMeta.block, classNums: classNums, classSections: classSections, demographicsByClassSection: demographicsByClassSection, classData: classData };
  }); // end getCachedReportResult_
}

// ============================================================
// SCHOOL DASHBOARD (charts) - demographics, marks-range histograms,
// subject-wise averages by Grade/Category/Gender, and a per-subject
// "needs attention" list, all pooled ACROSS every Class at one School for
// one Exam. Complements getClassReport above (one Class/Section at a
// time) rather than replacing it - a Teacher restricted to specific
// Classes gets this pooled across just those Classes, everyone else across
// every Class the School actually has.
// ============================================================

/** "Poor performance" cutoff for the dashboard's low-performers list - below this fraction of a subject's own Maximum Marks. Adjust here if the district wants a different bar. */
const LOW_PERFORMANCE_FRACTION_ = 0.35;

/** "Top performance" cutoff for the dashboard's "Top Performers" list - the mirror image of LOW_PERFORMANCE_FRACTION_ above, at or above this fraction of a subject's own Maximum Marks. */
const TOP_PERFORMANCE_FRACTION_ = 0.9;

/**
 * Returns a marks cell as a genuine Number, or null if it's blank OR one of
 * MARKS_CONFIG.STATUS_VALUES (Pending/Absent/Migrated/Leave, Markscode.gs -
 * saveMarksGrid accepts and stores these exact status strings in a marks
 * cell INSTEAD of a number, matched case-insensitively). Every report
 * endpoint below MUST route a cell through this before treating it as a
 * mark - a bare Number(v) on a status string produces NaN, which then
 * silently corrupts every total/average/percentage/rank it touches instead
 * of erroring anywhere visible (found 2026-09-02 while updating
 * GenerateDummyMarks.gs to also generate these status values, exactly the
 * mix a real School's Marks sheet can already contain).
 */
function numericMarksOrNull_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const s = String(v).trim();
  if (MARKS_CONFIG.STATUS_VALUES.some(function (sv) { return sv.toLowerCase() === s.toLowerCase(); })) return null; // Markscode.gs
  const n = Number(v);
  return isNaN(n) ? null : n;
}

/**
 * Like numericMarksOrNull_ above, but for AVERAGE/PERCENTAGE calculations
 * specifically (2026-09-05, "all the non numerical marks should be
 * considered as numeric value 0, except value Migrated, in all the
 * graphs") - a genuinely blank cell, or any STATUS_VALUES word OTHER than
 * "Migrated"/"Not Opted" (Pending/Absent/Leave), counts as 0 and IS
 * INCLUDED in every sum/count/average/histogram/band/pass-fail/low-
 * performers calculation (dragging the average down), rather than being
 * skipped/excluded the way numericMarksOrNull_ treats it.
 *
 * "Migrated" and "Not Opted" both return null (fully excluded), for two
 * different reasons: "Migrated" matches isRowMigrated_'s row-level
 * exclusion, for the defensive case of a stray per-Subject "Migrated" cell
 * surviving without the row-level Migrated column also being set.
 * "Not Opted" (2026-09-05) is how a Teacher marks a Subject cell for a
 * student who never took that (elective) Subject at all - there's no
 * reliable per-student elective-enrollment data anywhere else in this
 * project to check automatically (the Students sheet's own "Subjects"
 * column isn't actually hand-maintained in practice), so this status word,
 * entered at the point of marks entry, is the only signal excluding a
 * non-opted Subject from that student's average/percentage/etc - without
 * it, "blank = 0" above would otherwise wrongly count every non-opted
 * student as having scored a zero in every elective they never took.
 *
 * Do NOT use this for "Appeared" tracking (Class-wise Strength) -
 * appearing still means numericMarksOrNull_ found a REAL entered number;
 * a 0 stand-in for an ungraded/blank/absent/on-leave cell must not count
 * as having appeared for the Exam. Every call site below therefore keeps
 * calling numericMarksOrNull_ separately alongside this function.
 */
function numericMarksForAverage_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  const s = String(v).trim().toLowerCase();
  if (s === 'migrated' || s === 'not opted') return null;
  if (MARKS_CONFIG.STATUS_VALUES.some(function (sv) { return sv.toLowerCase() === s; })) return 0; // Markscode.gs
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}

/**
 * True when a Marks_Class row's row-level "Migrated" column (2026-09-04,
 * MARKS_CONFIG.MARKS_META_COLS, Markscode.gs - distinct from the per-Subject
 * "Migrated" STATUS_VALUES cell) is set. Every report endpoint below skips a
 * row entirely when this is true, BEFORE any Subject/marks processing for
 * it - "do not count it in any calculation like average, percentage etc."
 * `col` is the header-name -> index map each endpoint already builds per
 * Marks_Class sheet read; a sheet from before this column existed simply has
 * no 'Migrated' key, so this always returns false for it (col['Migrated']
 * undefined), same graceful-fallback convention as this codebase's other
 * column-existence checks.
 */
function isRowMigrated_(r, col) {
  const ci = col['Migrated'];
  if (ci === undefined) return false;
  return String(r[ci] || '').trim().toLowerCase() === 'migrated';
}

/** Maps the Students sheet's "Social Category" code (1=SC, 2=ST, 3=OBC, 4=General - confirmed with DIET Chamba 2026-09-01) to its label. Blank/unrecognized falls back to 'Unspecified' rather than silently dropping the student from every category chart. */
function socialCategoryLabel_(raw) {
  const code = normalizeCode_(raw); // Markscode.gs
  const map = { '1': 'SC', '2': 'ST', '3': 'OBC', '4': 'General' };
  return map[code] || 'Unspecified';
}

/** Maps the Students sheet's "Gender" code (1=Male, 2=Female, 3=Transgender - confirmed with DIET Chamba 2026-09-01) to its label. Blank/unrecognized falls back to 'Unspecified', same convention as socialCategoryLabel_ above. */
function genderLabel_(raw) {
  const code = normalizeCode_(raw); // Markscode.gs
  const map = { '1': 'Male', '2': 'Female', '3': 'Transgender' };
  return map[code] || 'Unspecified';
}

/** Accumulates a {sumMarks, count} pair keyed by group label (Gender/Social Category label) - shared by getGradeDistributionAcrossExams, getSchoolOverviewAcrossExams and getSubjectAveragesAcrossExams below, all three of which need the identical "sum this record's marks into its Gender bucket and its Category bucket" step. */
function addToGroup_(groupObj, key, marks) {
  if (!groupObj[key]) groupObj[key] = { sumMarks: 0, count: 0 };
  groupObj[key].sumMarks += marks;
  groupObj[key].count++;
}

/**
 * Same as addToGroup_ above, but keyed by BOTH Social Category and Gender
 * together (2026-09-03, "show both Male and Female for all Categories" -
 * the flat byCategory/byGender marginals above can't reconstruct this cross-
 * tab client-side, e.g. General's Male average isn't derivable from
 * General's overall average plus Male's overall average). categoryOuterObj
 * is keyed by Category, each value a Gender->{sumMarks,count} bucket -
 * shared by the same three endpoints as addToGroup_.
 */
function addToJointGroup_(categoryOuterObj, category, gender, marks) {
  if (!categoryOuterObj[category]) categoryOuterObj[category] = {};
  addToGroup_(categoryOuterObj[category], gender, marks);
}

/**
 * Accumulates a grade-band HIT keyed by group label (2026-09-07, "By Social
 * Category"/"By Gender" charts on Subject-wise Average Marks - converting
 * from an average-% bar per Subject into a grade-band DISTRIBUTION per
 * Category/Gender, same 4 fixed GRADE_BANDS_ bands as cell.bandCounts
 * above). Unlike addToGroup_ (one running sumMarks/count pair per group),
 * this needs a full 4-key bandCounts object PER group value, so each
 * group's own bucket is lazily initialized to all-zero on first use rather
 * than starting from a single {sumMarks,count} shape. Used only by
 * getSubjectAveragesAcrossExams below - getGradeDistributionAcrossExams/
 * getSchoolOverviewAcrossExams have no Category/Gender-split band chart
 * requesting this cross-tab.
 */
function addBandHitToGroup_(groupObj, key, bandKey) {
  if (!groupObj[key]) {
    groupObj[key] = {};
    GRADE_BANDS_.forEach(b => { groupObj[key][b.key] = 0; }); // GRADE_BANDS_ is declared further down this file, same hoisting note as ensureCell_'s own bandCounts init
  }
  groupObj[key][bandKey]++;
}

/** "Pass" cutoff (2026-09-03, "Pass/Fail Count by Class" chart, Subject-wise Average Marks) - a student's marks in one Subject count as a Pass at >=35% of that Subject's own Maximum Marks, Fail below it. District convention, not derived from GRADE_BANDS_ (whose lowest band cutoff is also 35%, coincidentally, but that's a display-only banding, not a pass/fail definition, and must NOT be conflated with this constant). */
const PASS_THRESHOLD_PCT_ = 35;

/**
 * Roster-based demographics (Social Category/Gender counts), grouped by
 * Class then Section - shared by every report endpoint that shows the
 * Social Category/Gender/Class-wise Strength charts (2026-09-02, "include
 * on every page" request). Exam-independent, derived straight from an
 * already-fetched roster (getActiveStudentsForSchool_) - no extra Sheet
 * reads. Returns { classNum: { section: { byCategory, byGender, count } } }
 * - a blank Section value is kept as its own '' key rather than dropped, so
 * a student with no Section on file still counts somewhere.
 */
function demographicsByClassSection_(roster) {
  const result = {};
  roster.forEach(s => {
    if (!result[s.classNum]) result[s.classNum] = {};
    const sectionKey = s.section || '';
    if (!result[s.classNum][sectionKey]) result[s.classNum][sectionKey] = { byCategory: {}, byGender: {}, count: 0 };
    const bucket = result[s.classNum][sectionKey];
    const cat = socialCategoryLabel_(s.socialCategory);
    const g = genderLabel_(s.gender);
    bucket.byCategory[cat] = (bucket.byCategory[cat] || 0) + 1;
    bucket.byGender[g] = (bucket.byGender[g] || 0) + 1;
    bucket.count++;
  });
  return result;
}

/**
 * PUBLIC (google.script.run) endpoint - "School Performance Overview".
 * Fetches every active Exam and every Class's data in one call (2026-09-02
 * rewrite, same reasoning/pattern as getGradeDistributionAcrossExams/
 * getSubjectAveragesAcrossExams above - a fresh round-trip per Exam/Class
 * change was the previous design's real cost). The client (Reports.html)
 * toggles which Classes and Exams to include entirely client-side
 * afterward, with zero further server calls.
 *
 * Demographics (Social Category/Gender donuts, Class-wise Strength) are
 * roster-based - genuinely Exam-independent, so returned per-Class only
 * (demographicsByClass) and pooled by the client according to the Class
 * toggle alone. Marks Distribution histograms and Students Needing
 * Attention ARE Exam-specific, so returned per-Exam-per-Subject-per-Class
 * (band counts + individual low performers) and pooled by the client
 * across whichever Exams AND Classes are toggled on - a student below
 * cutoff in ANY selected Exam appears (deduplicated by studentId), per
 * 2026-09-02 explicit confirmation. Each Class cell also carries
 * maxMarks/overall/byCategory/byGender (2026-09-03, "Trends over Exams") -
 * same raw sumMarks/count shape as getSubjectAveragesAcrossExams, pooled by
 * the client ACROSS EVERY SUBJECT (this page has no Subject toggle of its
 * own) for a weighted average % per selected Exam / per Gender / per
 * Social Category.
 */
function getSchoolOverviewAcrossExams(email, emailToken, whatsappToken, schoolCode) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  if (!reportableSchoolCodes_(scope).some(c => normalizeCode_(c) === normalizeCode_(schoolCode))) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }

  const R = MARKS_CONFIG.ROLES;
  let classRestriction = null;
  if (scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, schoolCode); // Markscode.gs
    if (assignment && assignment.assignedClasses.length) classRestriction = assignment.assignedClasses;
  }

  // Cache layer for the WHOLE computed result - see getCachedReportResult_ above.
  const schoolBlock = getSchoolMeta_(schoolCode).block; // Markscode.gs
  return getCachedReportResult_(['overview2', normalizeCode_(schoolCode), classRestrictionKey_(classRestriction)], schoolBlock, function () {
  const schoolMeta = getSchoolMeta_(schoolCode); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode) // Markscode.gs, cached
    .filter(s => !classRestriction || classRestriction.indexOf(s.classNum) !== -1);
  const classNums = Array.from(new Set(roster.map(s => s.classNum)))
    .filter(isValidClassNum_) // Markscode.gs
    .sort((a, b) => classSortValue_(a) - classSortValue_(b)); // Markscode.gs
  if (classNums.length === 0) {
    return { schoolName: schoolMeta.name, block: schoolMeta.block, classNums: [], demographicsByClass: {}, subjects: [], exams: [] };
  }

  // ---- Demographics, per Class (roster-based, Exam-independent) - pooled
  // across every Section here since this page has no Section toggle of its
  // own (see demographicsByClassSection_ above, shared with the other
  // report endpoints that DO expose one). ----
  const bySection = demographicsByClassSection_(roster); // this file, above
  const demographicsByClass = {};
  classNums.forEach(c => {
    const byCategory = {}, byGender = {};
    Object.keys(bySection[c] || {}).forEach(sec => {
      const bucket = bySection[c][sec];
      Object.keys(bucket.byCategory).forEach(k => { byCategory[k] = (byCategory[k] || 0) + bucket.byCategory[k]; });
      Object.keys(bucket.byGender).forEach(k => { byGender[k] = (byGender[k] || 0) + bucket.byGender[k]; });
    });
    demographicsByClass[c] = { byCategory: byCategory, byGender: byGender };
  });

  const exams = getActiveExams(); // Markscode.gs
  const subjectNamesSet = {};

  // examId -> subjectName -> classNum -> { bandCounts: {bandKey:count}, lowPerformers: [{studentId,name,rollNumber,marks,maxMarks}], maxMarks, overall:{sumMarks,count}, byCategory:{cat:{sumMarks,count}}, byGender:{gender:{sumMarks,count}} }
  const dataByExamId = {};
  exams.forEach(exam => { dataByExamId[exam.examId] = {}; });

  // examId -> classNum -> [studentId,...] with a real mark in >=1 Subject
  // for that Exam (2026-09-04, "Class-wise Strength" also shows how many
  // actually appeared).
  const appearedStudentIdsByExam = {};
  exams.forEach(exam => { appearedStudentIdsByExam[exam.examId] = {}; });

  // Class is the OUTER loop, same "read/compute each Class ONCE regardless
  // of how many Exams exist" technique as
  // getGradeDistributionAcrossExams/getSubjectAveragesAcrossExams above.
  // Each Class's per-Section cells come from the SAME write-time rollup
  // getSubjectAveragesAcrossExams consumes (readMarksRollupForClass_/
  // computeSubjectAverageCellsForClass_ fallback, see the WRITE-TIME
  // ROLLUP comment block above) - this page has no Section toggle of its
  // own, so its cells are those same per-Section cells POOLED together
  // (poolSectionCellsForOverviewCell_ above) rather than recomputed from
  // raw rows a second time.
  classNums.forEach(classNum => {
    const classResult = readMarksRollupForClass_(schoolCode, classNum) || computeSubjectAverageCellsForClass_(schoolCode, classNum); // this file, above
    Object.keys(classResult.dataByExamId).forEach(examId => {
      if (!dataByExamId[examId]) return; // Exam no longer active - ignore a stale rollup entry for it
      const bySubject = classResult.dataByExamId[examId];
      Object.keys(bySubject).forEach(subjName => {
        if (!dataByExamId[examId][subjName]) dataByExamId[examId][subjName] = {};
        dataByExamId[examId][subjName][classNum] = poolSectionCellsForOverviewCell_(bySubject[subjName]); // this file, above
      });
    });
    classResult.subjectNames.forEach(n => { subjectNamesSet[n] = true; });
    Object.keys(classResult.appearedByExamSection).forEach(examId => {
      if (!appearedStudentIdsByExam[examId]) return;
      const idSet = new Set();
      Object.keys(classResult.appearedByExamSection[examId]).forEach(section => {
        classResult.appearedByExamSection[examId][section].forEach(id => idSet.add(id));
      });
      appearedStudentIdsByExam[examId][classNum] = Array.from(idSet);
    });
  });

  const results = exams
    // examName is the raw short form ("Test 1"), not Title - see the
    // matching comment on getComparisonAcrossExams above.
    .map(exam => ({ examId: exam.examId, examName: exam.examName, bySubject: dataByExamId[exam.examId] }))
    .filter(e => Object.keys(e.bySubject).length > 0);

  return {
    schoolName: schoolMeta.name,
    block: schoolMeta.block,
    classNums: classNums,
    demographicsByClass: demographicsByClass,
    subjects: Object.keys(subjectNamesSet).sort(),
    exams: results,
    appearedStudentIdsByExam: appearedStudentIdsByExam
  };
  }); // end getCachedReportResult_
}

// ============================================================
// GRADE DISTRIBUTION ACROSS EXAMS - a second dashboard view, per Subject
// instead of per Exam: fixed percentage-based performance bands (same 4
// bands regardless of exam or subject, DIET Chamba's own reporting
// convention), one row per Exam this Subject was actually offered in.
// Complements the Overview's own marks-range histograms
// (getSchoolOverviewAcrossExams below, per-Exam-per-Subject) with the
// orthogonal view - per-Subject, one row per Exam - so a trend across Test
// 1-4 (or however many exams exist) is visible for a single Subject at a
// glance.
// ============================================================

/**
 * Fixed performance bands (percentage of a subject's own Maximum Marks) -
 * low to high, same 4 for every Exam/Subject. Replaced the earlier 5-band
 * scheme (Need Attention/Progressing/Satisfactory/Very Good/Excellent,
 * 0/35/50/60/75% cutoffs) with this one (2026-09-09, requested live) - key
 * NAMES changed too, not just labels/cutoffs, so getCachedReportResult_'s
 * own cache-key version prefix (report_v4 -> report_v5) and
 * ROLLUP_SCHEMA_VERSION_ below were both bumped alongside this - without
 * that, an old cached report or MarksRollup row would still have the OLD
 * key names in its bandCounts, and client code iterating the NEW
 * GRADE_BAND_KEYS_ over it would silently read undefined -> 0 for every
 * band until that cache/rollup entry naturally got recomputed.
 */
const GRADE_BANDS_ = [
  { key: 'belowBasic', label: 'Below Basic (0-40%)', min: 0, max: 40 },
  { key: 'basic', label: 'Basic (40-60%)', min: 40, max: 60 },
  { key: 'proficient', label: 'Proficient (60-80%)', min: 60, max: 80 },
  { key: 'advanced', label: 'Advanced (80-100%)', min: 80, max: 101 } // 101, not 100, so a perfect score still lands inside this band rather than falling through every range
];

function gradeBandForPercentage_(pct) {
  for (let i = 0; i < GRADE_BANDS_.length; i++) {
    if (pct >= GRADE_BANDS_[i].min && pct < GRADE_BANDS_[i].max) return GRADE_BANDS_[i];
  }
  return GRADE_BANDS_[GRADE_BANDS_.length - 1];
}

/**
 * Ten equal-width percentage buckets (2026-09-03, "Histogram - Marks
 * Distribution" on Subject-wise Average Marks) - a DIFFERENT bucketing
 * scheme from GRADE_BANDS_ above (which is 5 uneven district-defined
 * performance bands): this is a plain 0-9/10-19/.../90-99 histogram, one
 * bucket per 10 percentage points, matching a standard distribution-chart
 * convention rather than a grading convention. Keyed 'b0'..'b90' (not the
 * label itself) so client-side pooling can sum by a stable key regardless
 * of label text.
 */
const PCT_HISTOGRAM_BUCKETS_ = [
  { key: 'b0', label: '0-9', min: 0, max: 10 },
  { key: 'b10', label: '10-19', min: 10, max: 20 },
  { key: 'b20', label: '20-29', min: 20, max: 30 },
  { key: 'b30', label: '30-39', min: 30, max: 40 },
  { key: 'b40', label: '40-49', min: 40, max: 50 },
  { key: 'b50', label: '50-59', min: 50, max: 60 },
  { key: 'b60', label: '60-69', min: 60, max: 70 },
  { key: 'b70', label: '70-79', min: 70, max: 80 },
  { key: 'b80', label: '80-89', min: 80, max: 90 },
  { key: 'b90', label: '90-99', min: 90, max: 101 } // 101, not 100, so a perfect score still lands in the top bucket rather than falling through every range
];

function pctHistogramBucketFor_(pct) {
  for (let i = 0; i < PCT_HISTOGRAM_BUCKETS_.length; i++) {
    if (pct >= PCT_HISTOGRAM_BUCKETS_[i].min && pct < PCT_HISTOGRAM_BUCKETS_[i].max) return PCT_HISTOGRAM_BUCKETS_[i];
  }
  return PCT_HISTOGRAM_BUCKETS_[PCT_HISTOGRAM_BUCKETS_.length - 1];
}


// ============================================================
// SUBJECT-WISE AVERAGE MARKS ACROSS EXAMS - pulled out of
// getSchoolDashboard (2026-09-02, explicit request) into its own multi-Exam
// view - the Overview page is scoped to ONE Exam, so there was never any
// real Exam-to-Exam comparison possible for these averages. Percentage,
// not raw marks -
// raw marks aren't comparable across Subjects with different Maximum
// Marks, so every average here is built from (marks/maxMarks*100) per
// record, never marks itself.
// ============================================================

/**
 * WRITE-TIME ROLLUP (2026-09-09) - "reports are slow" root-caused live to
 * FOUR things: (1) a single GLOBAL cache epoch busting every Block's cached
 * reports on any save anywhere (fixed above, see blockMarksEpoch_,
 * Markscode.gs), (2) every report re-scanning a WHOLE Block's Marks_ClassN
 * sheet (every School, every Exam ever entered) on every cache-miss view,
 * (3) Apps Script's own cold-start cost, (4) client-side chart rendering -
 * this section addresses #2 by pre-computing the one heaviest per-cell
 * aggregate (computeSubjectAverageCellsForClass_ below - maxMarks, overall/
 * byCategory/byGender/byCategoryGender sums, histBuckets, bandCounts,
 * bandCountsByCategory/bandCountsByGender, lowPerformers/topPerformers,
 * passCount/failCount) ONCE per School+Class at marks-SAVE time
 * (refreshMarksRollupForClass_, called from saveMarksGrid, Markscode.gs)
 * instead of re-deriving it from scratch on every report VIEW.
 *
 * Storage: one row per (School Code, Class) in a "MarksRollup" sheet living
 * in that School's own Block spreadsheet (getDataSpreadsheetForSchool_,
 * Markscode.gs - same spreadsheet the Marks_ClassN sheets themselves live
 * in), holding the JSON-serialized output of
 * computeSubjectAverageCellsForClass_ for that one School+Class. Sheet
 * storage (not CacheService) is deliberate - CacheService entries expire
 * within 6 hours max regardless of TTL setting, which would silently force
 * a full re-scan at least every 6 hours even with zero marks activity,
 * defeating the entire point of a rollup that should only ever be
 * recomputed when its own data actually changes.
 *
 * Fail-safe by construction: writeMarksRollupForClass_ never throws (a
 * write failure just means this Class's report keeps falling back to a
 * live raw-row scan, same as before this feature existed - never blocks or
 * breaks marks entry), and readMarksRollupForClass_ returns null (treated
 * as "no rollup yet, scan live") on anything from a missing sheet to a
 * schema-version mismatch (ROLLUP_SCHEMA_VERSION_ - bump this, exactly
 * like report_v4/AI_SCHOOL_REPORT_PROMPT_VERSION_ elsewhere in this file,
 * any time computeSubjectAverageCellsForClass_'s returned SHAPE changes) to
 * a corrupt/unparseable cell.
 *
 * Deliberately NOT rolled up: getComparisonAcrossExams (needs raw per-
 * student rows for its rank/detail tables, not just aggregates) and
 * getSchoolComparisonReport (already cheap - reads each Class sheet once
 * per BLOCK, not once per School, see its own comment above). Only
 * getSubjectAveragesAcrossExams and getSchoolOverviewAcrossExams consume
 * this rollup, since both are pure-aggregate views built from exactly this
 * cell shape (Overview pools the same per-Section cells across Sections -
 * see poolSectionCellsForOverviewCell_ below).
 */
const ROLLUP_SHEET_NAME_ = 'MarksRollup';
const ROLLUP_SCHEMA_VERSION_ = 2; // 1->2 (2026-09-09) - GRADE_BANDS_ key names changed (see its own comment above), so an old rollup row's bandCounts keys no longer match - bumping this makes readMarksRollupForClass_ treat every existing row as stale (falls back to a live scan, self-heals on the next real save).
// Chunked storage (2026-09-09, fixing a real "[ROLLUP] skipped ... payload
// too large" hit live at 56,807 chars for one large Class) - Google
// Sheets' real per-cell cap is 50,000 chars, and a single School+Class's
// full aggregate (lowPerformers/topPerformers lists in particular grow
// with student count, unlike the fixed-size band/bucket/category/gender
// counts) can exceed that for a big enough Class. Same technique this
// project already uses for CacheService's ~100KB-per-key cap
// (getChunkedCache_/putChunkedCache_, Utilities.gs): split the JSON across
// several cells instead of one, reassembled on read. ROLLUP_JSON_CHUNK_
// COLS_ raised 8->16 (2026-09-09, same day - two real live skips hit the
// old 360,000-char cap at 373,696 and 484,555 chars, confirmed via
// [ROLLUP] skipped log lines, not a guess) giving ~720,000 chars of
// headroom, comfortably above both observed failures - if a single
// School+Class combo ever exceeds even THAT, it still just skips its
// rollup row (falls back to a live scan for that one Class only,
// everything else unaffected), same fail-safe as before.
const ROLLUP_CHUNK_CHARS_ = 45000;
const ROLLUP_JSON_CHUNK_COLS_ = 16;
const ROLLUP_FIRST_JSON_COL_ = 6; // column F - columns 6..(6+ROLLUP_JSON_CHUNK_COLS_-1)

function getOrCreateRollupSheet_(ss) {
  let sheet = ss.getSheetByName(ROLLUP_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(ROLLUP_SHEET_NAME_);
    const headers = ['Key', 'School Code', 'Class', 'Version', 'Updated At'];
    for (let i = 1; i <= ROLLUP_JSON_CHUNK_COLS_; i++) headers.push('JSON' + i);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function rollupKey_(schoolCode, classNum) {
  return normalizeCode_(schoolCode) + '_' + classNum; // Markscode.gs
}

// Bulk row-index for MarksRollup reads (2026-09-10, "add the timing
// instrumentation first" -> real evidence showed readMarksRollupForClass_'s
// own per-Class TextFinder search costing 300-1500ms EACH, dominating a
// report's whole compute time - N searches, one per Class) - reads just
// the sheet's own Key column ONCE per Block (a single bulk range read,
// same "one read shared across every lookup" pattern getMarksSheetRows_/
// getActiveStudentsForSchool_ already use), builds a {rollupKey: rowNumber}
// map, and caches THAT (small - short key strings and row numbers only,
// not the actual JSON payloads) rather than the sheet's full content,
// which could be tens of MB across a whole Block and is unnecessary here -
// every subsequent readMarksRollupForClass_ call this same execution (or
// within the same Block epoch, via CacheService, shared across every
// user) becomes an in-memory lookup + ONE direct indexed range read,
// instead of a search. Keyed on blockMarksEpoch_ so it invalidates
// exactly when saveMarksGrid's own rollup refresh would change it.
//
// Deliberately NOT used by refreshMarksRollupForClass_'s own row lookup
// (still its own TextFinder search, unchanged) - the backfill utility
// calls that many times within ONE execution, and a cached/memoized index
// built before an earlier write in that same execution wouldn't yet know
// about a row that write just appended, risking a duplicate row instead
// of updating the existing one. Reads have no such risk (report-serving
// never also writes to the rollup mid-execution), so only reads use this.
let marksRollupRowIndexMemo_ = {};

function getMarksRollupRowIndex_(schoolCode) {
  const block = getSchoolMeta_(schoolCode).block; // Markscode.gs
  const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  const cacheKey = 'rollup_index_b' + blockMarksEpoch_(block) + '_' + ss.getId(); // Markscode.gs
  if (marksRollupRowIndexMemo_.hasOwnProperty(cacheKey)) return marksRollupRowIndexMemo_[cacheKey];

  const t0 = Date.now();
  const cache = CacheService.getScriptCache();
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) {
    const index = JSON.parse(cached);
    marksRollupRowIndexMemo_[cacheKey] = index;
    logTiming_('getMarksRollupRowIndex_ - cache HIT (' + Object.keys(index).length + ' rows)', t0);
    return index;
  }

  const sheet = ss.getSheetByName(ROLLUP_SHEET_NAME_);
  const index = {};
  if (sheet && sheet.getLastRow() >= 2) {
    const keys = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    keys.forEach((r, i) => {
      const k = String(r[0] || '').trim();
      if (k) index[k] = i + 2; // +2: row 1 is the header, keys[] is 0-indexed from row 2
    });
  }
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(index), MARKS_CONFIG.CACHE_SECONDS); } catch (e) { // Utilities.gs
    Logger.log('[ROLLUP] index cache put failed: ' + e);
  }
  marksRollupRowIndexMemo_[cacheKey] = index;
  logTiming_('getMarksRollupRowIndex_ - cache MISS, built (' + Object.keys(index).length + ' rows)', t0);
  return index;
}

/** Returns the same shape as computeSubjectAverageCellsForClass_, or null if there's no usable rollup yet (falls back to a live scan - see comment block above). */
function readMarksRollupForClass_(schoolCode, classNum) {
  const t0 = Date.now();
  try {
    const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
    const sheet = ss.getSheetByName(ROLLUP_SHEET_NAME_);
    if (!sheet) { logTiming_('readMarksRollupForClass_ class ' + classNum + ' - no rollup sheet yet', t0); return null; }
    const index = getMarksRollupRowIndex_(schoolCode); // this file, above - bulk-cached, shared across every Class/School lookup in this Block
    const row = index[rollupKey_(schoolCode, classNum)];
    if (!row) { logTiming_('readMarksRollupForClass_ class ' + classNum + ' - index MISS (no row for this School+Class)', t0); return null; }
    const chunkCols = Math.min(sheet.getLastColumn() - ROLLUP_FIRST_JSON_COL_ + 1, ROLLUP_JSON_CHUNK_COLS_);
    if (chunkCols <= 0) { logTiming_('readMarksRollupForClass_ class ' + classNum + ' - no chunk columns', t0); return null; }
    // ONE combined read for Version + every chunk column (2026-09-10) -
    // used to be a separate version-check read plus a separate chunks
    // read, on top of the TextFinder search this function no longer
    // needs at all now that the row number comes from the index above.
    const rowValues = sheet.getRange(row, 4, 1, 2 + chunkCols).getValues()[0]; // col 4 Version, col 5 Updated At (skipped), col 6.. chunks
    const version = rowValues[0];
    if (Number(version) !== ROLLUP_SCHEMA_VERSION_) { logTiming_('readMarksRollupForClass_ class ' + classNum + ' - stale schema version', t0); return null; }
    // Join every chunk column in order - a shorter-than-max-columns
    // payload (or an old single-column row from before chunking existed)
    // just has '' in the unused trailing columns, which contribute
    // nothing to the join, so this reconstructs either shape correctly.
    const json = rowValues.slice(2).join('');
    if (!json) { logTiming_('readMarksRollupForClass_ class ' + classNum + ' - empty payload', t0); return null; }
    const result = JSON.parse(json);
    logTiming_('readMarksRollupForClass_ class ' + classNum + ' - HIT via index (' + json.length + ' chars)', t0);
    return result;
  } catch (e) {
    logTiming_('readMarksRollupForClass_ class ' + classNum + ' - threw: ' + e, t0);
    Logger.log('[ROLLUP] read failed for ' + schoolCode + '/' + classNum + ': ' + e);
    return null;
  }
}

/** Recomputes and stores this ONE School+Class's rollup row. Never throws - see comment block above. Called from saveMarksGrid (Markscode.gs) right after a successful save. */
function refreshMarksRollupForClass_(schoolCode, classNum) {
  try {
    const result = computeSubjectAverageCellsForClass_(schoolCode, classNum); // this file, below
    const payload = JSON.stringify(result);
    const maxChars = ROLLUP_CHUNK_CHARS_ * ROLLUP_JSON_CHUNK_COLS_;
    if (payload.length > maxChars) {
      Logger.log('[ROLLUP] skipped ' + schoolCode + '/' + classNum + ' - payload too large even chunked (' + payload.length + ' chars, max ' + maxChars + ')');
      return;
    }
    const chunks = [];
    for (let i = 0; i < payload.length; i += ROLLUP_CHUNK_CHARS_) chunks.push(payload.substring(i, i + ROLLUP_CHUNK_CHARS_));
    while (chunks.length < ROLLUP_JSON_CHUNK_COLS_) chunks.push(''); // clear any stale trailing chunks from a previous, larger payload for this same row

    const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
    const sheet = getOrCreateRollupSheet_(ss);
    const key = rollupKey_(schoolCode, classNum);
    let row = -1;
    if (sheet.getLastRow() >= 2) {
      const finder = sheet.createTextFinder(key).matchEntireCell(true);
      finder.startFrom(sheet.getRange(1, 1));
      const found = finder.findNext();
      if (found) row = found.getRow();
    }
    const rowValues = [normalizeCode_(schoolCode), classNum, ROLLUP_SCHEMA_VERSION_, new Date()].concat(chunks); // Markscode.gs
    if (row === -1) {
      sheet.appendRow([key].concat(rowValues));
    } else {
      sheet.getRange(row, 2, 1, rowValues.length).setValues([rowValues]);
    }
  } catch (e) {
    Logger.log('[ROLLUP] refresh failed for ' + schoolCode + '/' + classNum + ': ' + e);
  }
}

/**
 * ============================================================
 * DISTRICT AVERAGE ROLLUP (2026-09-10) - backs the "School vs Block vs
 * District" benchmark chart (getSchoolBlockDistrictBenchmark below).
 *
 * Unlike MarksRollup (deliberately kept per-Block - see the comment
 * discussed live when this was built: writing it to the same
 * already-open Block spreadsheet as the raw Marks data avoids opening a
 * second spreadsheet on every marks save, and keeps 15 Blocks' writes
 * from contending on one shared sheet), this rollup genuinely has to be
 * central - Block and District rows inherently span every Block, so no
 * single Block spreadsheet could hold them. That's fine here because,
 * unlike MarksRollup, nothing writes this on every marks save - it's
 * populated ENTIRELY by a slow, periodic background job
 * (startDistrictRollupBackfill), so there's no live write-contention
 * concern the way there would be for a per-save write path.
 *
 * One row per (Level, Key, Subject): Level 'school' (Key = School Code),
 * 'block' (Key = Block name), or 'district' (Key = 'DISTRICT'). Plain
 * numeric SumMarks/SumMaxMarks columns - NOT a chunked JSON blob like
 * MarksRollup - the payload here is just two numbers per row, nowhere
 * near MarksRollup's ~45,000-char chunk-cell cap that forced its
 * JSON-chunking design. Percentage = round(SumMarks/SumMaxMarks*100),
 * same "sum raw marks/(count*maxMarks), divide once" convention as every
 * other average across these reports (never averages a per-Subject
 * average).
 *
 * A School's own SumMarks/SumMaxMarks pool EVERY active Exam for a given
 * Class (not just whichever Exams happen to be selected on the
 * Subject-wise Average Marks page right now) - this chart is meant to be
 * a stable "how does this School's overall performance in this Subject
 * compare" benchmark, not one more filtered view.
 *
 * Class dimension (2026-09-12, schema v2) - the chart used to pool every
 * Class together per Subject, which got unreadable once Class 11/12
 * introduced Stream-specific Subjects-sheet rows sharing one Subject Name
 * (e.g. "Public Administration" x3, one per Arts/Science/Commerce - see
 * subjectStreamMatches_, Markscode.gs). Every row now also carries a
 * Class, and (Classes 11-12 only, DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_
 * below) a Stream - blank Stream means "this Class isn't Stream-split"
 * (every Class 1-10 row, plus any Class 11/12 student not yet assigned a
 * Stream - see assignRandomStreamsForBlock_, DataMigrations.gs). Classes
 * 1-10 keep using the fast, already-computed MarksRollup path
 * (computeSchoolSubjectSums_ below); Classes 11-12 instead re-scan the raw
 * Marks_Class11/12 rows directly (computeStreamSplitSubjectSumsForClass_)
 * since attributing a mark to a Stream means cross-referencing the
 * STUDENT's own Stream, which MarksRollup's pre-aggregated per-column sums
 * have no way to do.
 * ============================================================
 */

const DISTRICT_ROLLUP_SHEET_NAME_ = 'DistrictAverageRollup';
const DISTRICT_ROLLUP_SCHEMA_VERSION_ = 2;
const DISTRICT_ROLLUP_HEADERS_ = ['Key', 'Level', 'Block', 'Class', 'Stream', 'Subject', 'SumMarks', 'SumMaxMarks', 'Version', 'Updated At'];
const DISTRICT_KEY_ = 'DISTRICT';
// Only these Classes get split by Stream (see the schema-v2 comment above) -
// a separate constant from DataMigrations.gs's own STREAM_TARGET_CLASSES_
// deliberately: that file is a disposable one-time migration script meant
// to be deleted once run everywhere, and this ongoing rollup code must not
// depend on it still existing.
const DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_ = ['11', '12'];

function getOrCreateDistrictRollupSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); // central spreadsheet, deliberately NOT getDataSpreadsheetForSchool_ - see comment block above
  let sheet = ss.getSheetByName(DISTRICT_ROLLUP_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(DISTRICT_ROLLUP_SHEET_NAME_);
    sheet.appendRow(DISTRICT_ROLLUP_HEADERS_);
    sheet.setFrozenRows(1);
  } else {
    // Schema v2 (2026-09-12) added Class/Stream columns - upsertDistrictRollupRow_
    // rewrites every DATA row to the new shape once the backfill re-runs
    // (see resetDistrictRollupBackfill), but the header ROW itself is only
    // ever written here, at sheet creation - fix it up in place so it
    // doesn't keep showing the old ('Subject' over what's now 'Class', etc.)
    // labels forever.
    const existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), DISTRICT_ROLLUP_HEADERS_.length)).getValues()[0];
    const matches = DISTRICT_ROLLUP_HEADERS_.every(function (h, i) { return existingHeaders[i] === h; });
    if (!matches) sheet.getRange(1, 1, 1, DISTRICT_ROLLUP_HEADERS_.length).setValues([DISTRICT_ROLLUP_HEADERS_]);
  }
  return sheet;
}

function districtRollupKey_(level, keyPart, classNum, subjectName, stream) {
  return level + '_' + keyPart + '_' + classNum + '_' + subjectName + '_' + (stream || '');
}

let districtRollupEpochMemo_ = null;
function districtRollupEpoch_() {
  if (districtRollupEpochMemo_ === null) districtRollupEpochMemo_ = PropertiesService.getScriptProperties().getProperty('DISTRICT_ROLLUP_EPOCH') || '0';
  return districtRollupEpochMemo_;
}
/** Bumped after every backfill pass (even a partial one) - see backfillAllDistrictRollupsAutoResume - so getDistrictRollupData_'s cache refreshes promptly instead of waiting out the full TTL. */
function bumpDistrictRollupEpoch_() {
  const props = PropertiesService.getScriptProperties();
  const current = Number(props.getProperty('DISTRICT_ROLLUP_EPOCH') || '0');
  const next = String(current + 1);
  props.setProperty('DISTRICT_ROLLUP_EPOCH', next);
  districtRollupEpochMemo_ = next;
}

/**
 * Whole-sheet read, cached as ONE JSON blob keyed by districtRollupEpoch_
 * (getChunkedCache_/putChunkedCache_, Utilities.gs - same chunked-cache
 * helper MarksRollup's own row-index uses, needed here too since even a
 * modest District's worth of School+Subject rows can exceed a single
 * cache value's size limit). Deliberately caches the actual
 * {sumMarks,sumMaxMarks} VALUES, not just row numbers like
 * getMarksRollupRowIndex_ - a read here never needs to go back to the
 * sheet at all on a cache hit, since (unlike MarksRollup) there's no
 * separate large payload to fetch per row.
 */
let districtRollupDataMemo_ = null;
function getDistrictRollupData_() {
  const cacheKey = 'district_rollup_data_e' + districtRollupEpoch_();
  if (districtRollupDataMemo_ && districtRollupDataMemo_.cacheKey === cacheKey) return districtRollupDataMemo_.data;
  const cache = CacheService.getScriptCache();
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) {
    const data = JSON.parse(cached);
    districtRollupDataMemo_ = { cacheKey: cacheKey, data: data };
    return data;
  }
  const sheet = getOrCreateDistrictRollupSheet_();
  const data = {};
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      const key = String(r[0] || '').trim();
      if (!key) return;
      data[key] = { sumMarks: Number(r[6]) || 0, sumMaxMarks: Number(r[7]) || 0, classNum: String(r[3] || ''), stream: String(r[4] || ''), subject: r[5] };
    });
  }
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(data), MARKS_CONFIG.CACHE_SECONDS); } catch (e) { Logger.log('[DISTRICT ROLLUP] data cache put failed: ' + e); }
  districtRollupDataMemo_ = { cacheKey: cacheKey, data: data };
  return data;
}

/**
 * Every real (Class, Stream, Subject) triple's pooled {sumMarks,
 * sumMaxMarks} across every active Exam/Section for this School - Class
 * 1-10 (or whichever Classes aren't in DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_)
 * read each Class's ALREADY-FAST MarksRollup entry (readMarksRollupForClass_,
 * now index-backed) rather than re-scanning raw Marks_Class<N> rows,
 * falling back to a live scan only when no rollup exists yet for that
 * Class (same fallback convention as getSubjectAveragesAcrossExams above) -
 * these always come back under Stream '' (not Stream-split). Classes 11-12
 * instead go through computeStreamSplitSubjectSumsForClass_ below, which
 * re-scans the raw sheet directly since a Stream breakdown needs
 * per-STUDENT attribution MarksRollup's pre-summed cells don't retain.
 *
 * Returns { classNum: { stream: { subjectName: {sumMarks, sumMaxMarks} } } } -
 * stream is always '' except under a Class 11-12 key.
 */
function computeSchoolSubjectSumsByClassAndStream_(schoolCode) {
  const roster = getActiveStudentsForSchool_(schoolCode); // Markscode.gs, cached
  const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_); // Markscode.gs
  const result = {};
  classNums.forEach(function (classNum) {
    if (DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_.indexOf(classNum) !== -1) {
      result[classNum] = computeStreamSplitSubjectSumsForClass_(schoolCode, classNum); // this file, below
      return;
    }
    const classResult = readMarksRollupForClass_(schoolCode, classNum) || computeSubjectAverageCellsForClass_(schoolCode, classNum); // this file, above
    const sums = {};
    Object.keys(classResult.dataByExamId).forEach(function (examId) {
      const bySubject = classResult.dataByExamId[examId];
      Object.keys(bySubject).forEach(function (subjName) {
        const bySection = bySubject[subjName];
        Object.keys(bySection).forEach(function (section) {
          const cell = bySection[section];
          if (!sums[subjName]) sums[subjName] = { sumMarks: 0, sumMaxMarks: 0 };
          sums[subjName].sumMarks += cell.overall.sumMarks;
          sums[subjName].sumMaxMarks += cell.overall.count * cell.maxMarks;
        });
      });
    });
    result[classNum] = { '': sums };
  });
  return result;
}

/**
 * Class 11/12 version of the pooling above - re-scans Marks_Class<N>'s raw
 * rows directly (like computeSubjectAverageCellsForClass_) instead of using
 * MarksRollup, so each mark can be attributed to the STUDENT's own Stream
 * (Students sheet - see assignRandomStreamsForBlock_, DataMigrations.gs).
 * A blank/not-yet-assigned Stream is its own bucket (''), never dropped.
 *
 * A Subject Name shared by multiple Stream-specific Subjects-sheet rows
 * (e.g. "Public Administration" x3) is matched to the ONE row whose Stream
 * fits this student (subjectStreamMatches_, Markscode.gs) - grouping
 * candidates by name FIRST and resolving once per (row, Subject Name) is
 * what keeps this from double-counting the same shared column once per
 * duplicate Subjects-sheet row.
 */
function computeStreamSplitSubjectSumsForClass_(schoolCode, classNum) {
  const targetSchool = normalizeCode_(schoolCode); // Markscode.gs
  const targetClassNorm = normalizeCode_(classNum); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode).filter(s => s.classNum === targetClassNorm); // Markscode.gs, cached
  const streamByStudentId = {};
  roster.forEach(s => { streamByStudentId[s.studentId] = String(s.stream || '').trim(); });

  const exams = getActiveExams(); // Markscode.gs
  const subjectGroupsByExamId = {}; // examId -> { subjectName: [subjectRow, ...] }
  exams.forEach(exam => {
    const subjects = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); // Markscode.gs
    const byName = {};
    subjects.forEach(s => { (byName[s.name] = byName[s.name] || []).push(s); });
    subjectGroupsByExamId[exam.examId] = byName;
  });

  const sums = {}; // stream -> subjectName -> {sumMarks, sumMaxMarks}
  function addSum_(stream, subjName, marks, maxMarks) {
    if (!sums[stream]) sums[stream] = {};
    if (!sums[stream][subjName]) sums[stream][subjName] = { sumMarks: 0, sumMaxMarks: 0 };
    sums[stream][subjName].sumMarks += marks;
    sums[stream][subjName].sumMaxMarks += maxMarks;
  }

  const sheetData = getMarksSheetRows_(schoolCode, classNum); // this file, above - cached
  if (sheetData) {
    const col = {};
    sheetData.headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] !== undefined) {
      sheetData.rows.forEach(r => {
        const examId = String(r[col['Exam ID']] || '').trim();
        const byName = subjectGroupsByExamId[examId];
        if (!byName) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return; // Markscode.gs
        if (isRowMigrated_(r, col)) return; // this file, above

        const studentId = normalizeCode_(r[col['Student ID']]); // Markscode.gs
        const stream = streamByStudentId[studentId] || '';

        Object.keys(byName).forEach(subjName => {
          const ci = col[subjName];
          if (ci === undefined) return;
          const candidates = byName[subjName];
          // 2026-09-12 fix - NEVER shortcut to candidates[0] just because
          // there's only one row for this Subject Name in this Class: a
          // lone candidate can still be Stream-scoped (e.g. "Biology" with
          // only a Science row, no Arts/Commerce version at all) -
          // subjectStreamMatches_ itself already returns true for a
          // genuinely blank-Stream row, so calling it unconditionally is
          // never wrong and is what a single Stream-scoped candidate
          // actually needs. The old shortcut let a blank Biology cell (a
          // student who never takes Biology, marked 0 by
          // numericMarksForAverage_'s "blank counts as 0" rule) attach a
          // Biology cell to EVERY Stream at this Class, including ones
          // Biology was never offered to - which is what broke Stream-
          // based Subject-pill filtering (Reports.html).
          const match = candidates.find(c => subjectStreamMatches_({ stream: stream }, c)); // Markscode.gs
          if (!match) return; // this student isn't enrolled in any of this Subject Name's Stream-scoped rows
          const marks = numericMarksForAverage_(r[ci]); // this file, above
          if (marks === null) return; // Migrated/Not Opted
          addSum_(stream, subjName, marks, match.maxMarks);
        });
      });
    }
  }
  return sums;
}

/**
 * ============================================================
 * GRADE BANDS STREAM SPLIT (2026-09-12) - backs the "Grade Bands by Class
 * and Subject" chart's own Class 11-12 Stream breakdown (Reports.html,
 * getGradeBandsStreamSplitForClasses below). Same reasoning and same
 * per-student re-scan technique as computeStreamSplitSubjectSumsForClass_
 * above (a Stream breakdown needs per-STUDENT attribution neither
 * MarksRollup nor the avgData.exams payload retains) - kept as its OWN
 * lazy, live-fetched endpoint rather than folding into
 * getSubjectAveragesAcrossExams's shared payload, since that payload feeds
 * a dozen other cards (Class-wise/Exam-wise/Gender-Category/Students
 * Needing Attention/Top Performers/Compare Marks) that were never asked
 * for a Stream split and would all pay the cost of one on every load.
 * Only Classes 11-12 (GRADE_BANDS_STREAM_SPLIT_CLASSES_) are re-scanned;
 * a Block's Class 11/12 roster is small, so this stays cheap even as a
 * live per-request call, unlike a district-wide scan.
 * ============================================================
 */
const GRADE_BANDS_STREAM_SPLIT_CLASSES_ = ['11', '12']; // own copy - see DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_'s comment for why this isn't shared with DataMigrations.gs's disposable STREAM_TARGET_CLASSES_

/**
 * Class 11/12 version of computeSubjectAverageCellsForClass_'s bandCounts,
 * split by Stream instead of by Section. Returns { examId: { subjectName:
 * { stream: bandCounts } } } - stream is '' for a student with no Stream
 * assigned yet (see assignRandomStreamsForBlock_, DataMigrations.gs).
 */
function computeStreamSplitGradeBandsForClass_(schoolCode, classNum) {
  const targetSchool = normalizeCode_(schoolCode); // Markscode.gs
  const targetClassNorm = normalizeCode_(classNum); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode).filter(s => s.classNum === targetClassNorm); // Markscode.gs, cached
  const streamByStudentId = {};
  roster.forEach(s => { streamByStudentId[s.studentId] = String(s.stream || '').trim(); });

  const exams = getActiveExams(); // Markscode.gs
  const subjectGroupsByExamId = {}; // examId -> { subjectName: [subjectRow, ...] }
  const result = {};
  exams.forEach(exam => {
    const subjects = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); // Markscode.gs
    const byName = {};
    subjects.forEach(s => { (byName[s.name] = byName[s.name] || []).push(s); });
    subjectGroupsByExamId[exam.examId] = byName;
    result[exam.examId] = {};
  });

  function bandCountsFor_(examId, subjName, stream) {
    if (!result[examId][subjName]) result[examId][subjName] = {};
    if (!result[examId][subjName][stream]) {
      const bandCounts = {};
      GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; }); // this file, above
      result[examId][subjName][stream] = bandCounts;
    }
    return result[examId][subjName][stream];
  }

  const sheetData = getMarksSheetRows_(schoolCode, classNum); // this file, above - cached
  if (sheetData) {
    const col = {};
    sheetData.headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] !== undefined) {
      sheetData.rows.forEach(r => {
        const examId = String(r[col['Exam ID']] || '').trim();
        const byName = subjectGroupsByExamId[examId];
        if (!byName) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return; // Markscode.gs
        if (isRowMigrated_(r, col)) return; // this file, above

        const studentId = normalizeCode_(r[col['Student ID']]); // Markscode.gs
        const stream = streamByStudentId[studentId] || '';

        Object.keys(byName).forEach(subjName => {
          const ci = col[subjName];
          if (ci === undefined) return;
          const candidates = byName[subjName];
          // 2026-09-12 fix - NEVER shortcut to candidates[0] just because
          // there's only one row for this Subject Name in this Class: a
          // lone candidate can still be Stream-scoped (e.g. "Biology" with
          // only a Science row, no Arts/Commerce version at all) -
          // subjectStreamMatches_ itself already returns true for a
          // genuinely blank-Stream row, so calling it unconditionally is
          // never wrong and is what a single Stream-scoped candidate
          // actually needs. The old shortcut let a blank Biology cell (a
          // student who never takes Biology, marked 0 by
          // numericMarksForAverage_'s "blank counts as 0" rule) attach a
          // Biology cell to EVERY Stream at this Class, including ones
          // Biology was never offered to - which is what broke Stream-
          // based Subject-pill filtering (Reports.html).
          const match = candidates.find(c => subjectStreamMatches_({ stream: stream }, c)); // Markscode.gs
          if (!match) return;
          const marks = numericMarksForAverage_(r[ci]); // this file, above
          if (marks === null) return; // Migrated/Not Opted
          const pct = (marks / match.maxMarks) * 100;
          const bandKey = gradeBandForPercentage_(pct).key; // this file, above
          bandCountsFor_(examId, subjName, stream)[bandKey]++;
        });
      });
    }
  }
  return result;
}

/**
 * PUBLIC (google.script.run) endpoint - lazy-fetched by Reports.html only
 * when the "Grade Bands by Class and Subject" card renders (both School
 * Overview and Subject-wise Average Marks' Class-Wise sub-tab share this
 * one call - see ensureGradeBandsStreamSplitLoaded_, Reports.html).
 * Returns { classNum: { examId: { subjectName: { stream: bandCounts } } } }
 * for whichever of Classes 11-12 this School actually has active students
 * in - omitted entirely for a School with neither.
 */
/**
 * Extended 2026-09-13 for "All" consolidation - schoolCode became
 * schoolCodes (array). A pooled request calls the existing single-School
 * computeStreamSplitGradeBandsForClass_ once PER target School and sums
 * their bandCounts (mergeCountMap_, above) rather than a combined multi-
 * School raw scan - simpler than computeSubjectAverageCellsForSchools_'s
 * own Block-grouped-scan technique, and no slower for it in practice: every
 * School in the same Block shares one physical Marks_Class<N> sheet, and
 * getMarksSheetRows_'s own in-execution memo (marksSheetRowsMemo_, this
 * file, above) already collapses repeat reads of that same sheet within
 * one Block to a single real read regardless of how many target Schools
 * ask for it - this only pays extra for Schools in DIFFERENT Blocks
 * (District-wide "All"), where a separate read is unavoidable either way.
 * Classes 11-12 rosters (the only Classes this ever runs for) are small
 * enough that this stays cheap.
 */
function getGradeBandsStreamSplitForClasses(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const pooled = targetCodes.length > 1;
  const distinctBlocks = Array.from(new Set(targetCodes.map(c => getSchoolMeta_(c).block).filter(Boolean))).sort(); // Markscode.gs
  // shortHash_ (2026-09-13 fix, "Argument too large: key" reported live) -
  // CacheService keys are capped around 250 characters; a District-wide
  // "All" can span 100+ School Codes, whose raw comma-joined list alone
  // blows past that on its own. Every pooled cache key on this page now
  // hashes its variable-length identifying parts (School Codes + each
  // distinct Block's own marks epoch, so a save in ANY involved Block still
  // busts this) down to one fixed-length digest instead of embedding them
  // raw - same fix applied to every other *Pooled cache key in this file.
  const cacheKeyParts = pooled
    ? ['gradeBandsStreamSplitPooled', shortHash_(targetCodes.slice().sort().join(',') + '|' + distinctBlocks.map(b => b + ':' + blockMarksEpoch_(b)).join(','))] // this file, above; Markscode.gs
    : ['gradeBandsStreamSplit', targetCodes[0]];
  return getCachedReportResult_(cacheKeyParts, pooled ? '' : distinctBlocks[0], function () {
    const classNumsSet = {};
    targetCodes.forEach(code => {
      getActiveStudentsForSchool_(code) // Markscode.gs, cached
        .map(s => s.classNum)
        .filter(c => GRADE_BANDS_STREAM_SPLIT_CLASSES_.indexOf(c) !== -1)
        .forEach(c => { classNumsSet[c] = true; });
    });
    const result = {};
    Object.keys(classNumsSet).forEach(classNum => {
      if (!pooled) { result[classNum] = computeStreamSplitGradeBandsForClass_(targetCodes[0], classNum); return; }
      const merged = {}; // examId -> subjectName -> stream -> bandCounts
      targetCodes.forEach(code => {
        const perSchool = computeStreamSplitGradeBandsForClass_(code, classNum); // this file, above
        Object.keys(perSchool).forEach(examId => {
          if (!merged[examId]) merged[examId] = {};
          Object.keys(perSchool[examId]).forEach(subjName => {
            if (!merged[examId][subjName]) merged[examId][subjName] = {};
            Object.keys(perSchool[examId][subjName]).forEach(stream => {
              if (!merged[examId][subjName][stream]) merged[examId][subjName][stream] = {};
              mergeCountMap_(merged[examId][subjName][stream], perSchool[examId][subjName][stream]); // this file, above
            });
          });
        });
      });
      result[classNum] = merged;
    });
    return result;
  });
}

/**
 * ============================================================
 * STREAM-SPLIT FULL CELLS (2026-09-12) - a broader version of
 * computeStreamSplitGradeBandsForClass_ above: same per-student Stream
 * re-scan and same Subject-Name-duplicate resolution (subjectStreamMatches_,
 * Markscode.gs), but builds the SAME rich cell shape
 * computeSubjectAverageCellsForClass_ builds per Section (maxMarks,
 * overall sums, byCategory/byGender/byCategoryGender, histBuckets,
 * bandCounts/bandCountsByCategory/bandCountsByGender, low/top performers,
 * pass/fail) - just grouped by STREAM instead of Section. Returning the
 * full cell (not just bandCounts, like the narrower Grade-Bands-only
 * version above) lets every existing client-side pooling function
 * (byExamAvgData_, poolAvgGradeBands_, poolAvgGradeBandsByGroup_,
 * poolHistogramForSubjectByExam_, etc. - Reports.html) consume this data
 * as a drop-in additional "pseudo-Section" grouping, with no changes of
 * their own needed - see expandByStream_'s comment, Reports.html.
 * ============================================================
 */

/** Same per-student Stream re-scan as computeStreamSplitGradeBandsForClass_, but builds the FULL cell shape (see this section's header comment) instead of just bandCounts. Returns { examId: { subjectName: { stream: cell } } }. */
function computeStreamSplitFullCellsForClass_(schoolCode, classNum) {
  const targetSchool = normalizeCode_(schoolCode); // Markscode.gs
  const targetClassNorm = normalizeCode_(classNum); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode).filter(s => s.classNum === targetClassNorm); // Markscode.gs, cached
  const studentInfoById = {};
  roster.forEach(s => { studentInfoById[s.studentId] = s; });
  const streamByStudentId = {};
  roster.forEach(s => { streamByStudentId[s.studentId] = String(s.stream || '').trim(); });

  const exams = getActiveExams(); // Markscode.gs
  const subjectGroupsByExamId = {}; // examId -> { subjectName: [subjectRow, ...] }
  const dataByExamId = {};
  exams.forEach(exam => {
    const subjects = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); // Markscode.gs
    const byName = {};
    subjects.forEach(s => { (byName[s.name] = byName[s.name] || []).push(s); });
    subjectGroupsByExamId[exam.examId] = byName;
    dataByExamId[exam.examId] = {};
  });

  function ensureCell_(examId, subjName, stream, maxMarks) {
    const bySubject = dataByExamId[examId];
    if (!bySubject[subjName]) bySubject[subjName] = {};
    if (!bySubject[subjName][stream]) {
      const histBuckets = {};
      PCT_HISTOGRAM_BUCKETS_.forEach(b => { histBuckets[b.key] = 0; }); // this file, above
      const bandCounts = {};
      GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; }); // this file, above
      bySubject[subjName][stream] = { maxMarks: maxMarks, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: histBuckets, bandCounts: bandCounts, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformers: [], topPerformers: [], passCount: 0, failCount: 0 };
    }
    return bySubject[subjName][stream];
  }

  const sheetData = getMarksSheetRows_(schoolCode, classNum); // this file, above - cached
  if (sheetData) {
    const col = {};
    sheetData.headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] !== undefined) {
      sheetData.rows.forEach(r => {
        const examId = String(r[col['Exam ID']] || '').trim();
        const byName = subjectGroupsByExamId[examId];
        if (!byName) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return; // Markscode.gs
        if (isRowMigrated_(r, col)) return; // this file, above

        const studentId = normalizeCode_(r[col['Student ID']]); // Markscode.gs
        const info = studentInfoById[studentId];
        const name = String((info && info.name) || r[col['Student Name']] || '').trim();
        const category = socialCategoryLabel_(info ? info.socialCategory : ''); // this file, above
        const gender = genderLabel_(info ? info.gender : r[col['Gender']]); // this file, above
        const stream = streamByStudentId[studentId] || '';

        Object.keys(byName).forEach(subjName => {
          const ci = col[subjName];
          if (ci === undefined) return;
          const candidates = byName[subjName];
          // 2026-09-12 fix - NEVER shortcut to candidates[0] just because
          // there's only one row for this Subject Name in this Class: a
          // lone candidate can still be Stream-scoped (e.g. "Biology" with
          // only a Science row, no Arts/Commerce version at all) -
          // subjectStreamMatches_ itself already returns true for a
          // genuinely blank-Stream row, so calling it unconditionally is
          // never wrong and is what a single Stream-scoped candidate
          // actually needs. The old shortcut let a blank Biology cell (a
          // student who never takes Biology, marked 0 by
          // numericMarksForAverage_'s "blank counts as 0" rule) attach a
          // Biology cell to EVERY Stream at this Class, including ones
          // Biology was never offered to - which is what broke Stream-
          // based Subject-pill filtering (Reports.html).
          const match = candidates.find(c => subjectStreamMatches_({ stream: stream }, c)); // Markscode.gs
          if (!match) return;
          const raw = r[ci];
          const marks = numericMarksForAverage_(raw); // this file, above
          if (marks === null) return; // Migrated/Not Opted
          const cell = ensureCell_(examId, subjName, stream, match.maxMarks);
          cell.overall.sumMarks += marks; cell.overall.count++;
          addToGroup_(cell.byCategory, category, marks); // this file, above
          addToGroup_(cell.byGender, gender, marks); // this file, above
          addToJointGroup_(cell.byCategoryGender, category, gender, marks); // this file, above
          const pct = (marks / match.maxMarks) * 100;
          const bandKey = gradeBandForPercentage_(pct).key; // this file, above
          cell.histBuckets[pctHistogramBucketFor_(pct).key]++; // this file, above
          cell.bandCounts[bandKey]++;
          addBandHitToGroup_(cell.bandCountsByCategory, category, bandKey); // this file, above
          addBandHitToGroup_(cell.bandCountsByGender, gender, bandKey); // this file, above
          if (pct >= PASS_THRESHOLD_PCT_) cell.passCount++; else cell.failCount++; // this file, above
          if (marks < match.maxMarks * LOW_PERFORMANCE_FRACTION_) { // this file, above
            cell.lowPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: match.maxMarks });
          }
          if (marks >= match.maxMarks * TOP_PERFORMANCE_FRACTION_) { // this file, above
            cell.topPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: match.maxMarks });
          }
        });
      });
    }
  }
  return dataByExamId;
}

/**
 * PUBLIC (google.script.run) endpoint - lazy-fetched by Reports.html for
 * every School Overview / Subject-wise Average Marks chart that pools
 * Classes together and needs a Stream breakdown for Classes 11-12 (see
 * ensureStreamSplitCellsLoaded_/expandByStream_, Reports.html). Returns
 * { classNum: { examId: { subjectName: { stream: cell } } } } for
 * whichever of Classes 11-12 this School actually has active students in.
 */
/**
 * Extended 2026-09-13 for "All" consolidation - same reasoning/technique as
 * getGradeBandsStreamSplitForClasses just above (call the existing single-
 * School compute function once per target School, merge the results -
 * mergeFullCellInto_/blankFullCell_, above - rather than a combined
 * multi-School raw scan; getMarksSheetRows_'s own in-execution memo already
 * makes repeat reads within one Block cheap).
 */
function getStreamSplitCellsForClasses(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const pooled = targetCodes.length > 1;
  const distinctBlocks = Array.from(new Set(targetCodes.map(c => getSchoolMeta_(c).block).filter(Boolean))).sort(); // Markscode.gs
  // shortHash_ (2026-09-13 fix, "Argument too large: key" reported live) -
  // see getGradeBandsStreamSplitForClasses's own matching comment above.
  const cacheKeyParts = pooled
    ? ['streamSplitCellsPooled', shortHash_(targetCodes.slice().sort().join(',') + '|' + distinctBlocks.map(b => b + ':' + blockMarksEpoch_(b)).join(','))] // this file, above; Markscode.gs
    : ['streamSplitCells', targetCodes[0]];
  return getCachedReportResult_(cacheKeyParts, pooled ? '' : distinctBlocks[0], function () {
    const classNumsSet = {};
    targetCodes.forEach(code => {
      getActiveStudentsForSchool_(code) // Markscode.gs, cached
        .map(s => s.classNum)
        .filter(c => GRADE_BANDS_STREAM_SPLIT_CLASSES_.indexOf(c) !== -1)
        .forEach(c => { classNumsSet[c] = true; });
    });
    const result = {};
    Object.keys(classNumsSet).forEach(classNum => {
      if (!pooled) { result[classNum] = computeStreamSplitFullCellsForClass_(targetCodes[0], classNum); return; }
      const merged = {}; // examId -> subjectName -> stream -> cell
      targetCodes.forEach(code => {
        const perSchool = computeStreamSplitFullCellsForClass_(code, classNum); // this file, above
        Object.keys(perSchool).forEach(examId => {
          if (!merged[examId]) merged[examId] = {};
          Object.keys(perSchool[examId]).forEach(subjName => {
            if (!merged[examId][subjName]) merged[examId][subjName] = {};
            Object.keys(perSchool[examId][subjName]).forEach(stream => {
              if (!merged[examId][subjName][stream]) merged[examId][subjName][stream] = blankFullCell_(); // this file, above
              mergeFullCellInto_(merged[examId][subjName][stream], perSchool[examId][subjName][stream]); // this file, above
            });
          });
        });
      });
      result[classNum] = merged;
    });
    return result;
  });
}

/** Writes/updates ONE row, keeping execIndex (key -> row number) in sync so a later upsert in the SAME execution finds it without re-scanning the sheet - same "don't use a cross-execution cached index for writes" correctness rule refreshMarksRollupForClass_ follows, for the same reason: a stale cached index built before an earlier write in this same run wouldn't yet reflect a row that write just appended, risking a duplicate row instead of an update. execIndex itself is built fresh once per execution (buildDistrictRollupExecIndex_), never cached across executions. */
function upsertDistrictRollupRow_(execIndex, sheet, level, keyPart, block, classNum, stream, subjectName, sumMarks, sumMaxMarks) {
  const key = districtRollupKey_(level, keyPart, classNum, subjectName, stream);
  const rowValues = [key, level, block || '', classNum, stream || '', subjectName, sumMarks, sumMaxMarks, DISTRICT_ROLLUP_SCHEMA_VERSION_, new Date()];
  const existingRow = execIndex[key];
  if (existingRow) {
    sheet.getRange(existingRow, 1, 1, DISTRICT_ROLLUP_HEADERS_.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
    execIndex[key] = sheet.getLastRow();
  }
}

function buildDistrictRollupExecIndex_(sheet) {
  const index = {};
  if (sheet.getLastRow() >= 2) {
    const keys = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    keys.forEach(function (r, i) { const k = String(r[0] || '').trim(); if (k) index[k] = i + 2; });
  }
  return index;
}

/** Sums every already-written 'school' row belonging to this Block into that Block's own 'block' rows - recomputed from the sheet's current contents rather than accumulated across resumptions, so it's correct regardless of how many time-budget interruptions this Block's backfill took. */
function finalizeDistrictRollupBlockTotals_(block, sheet, execIndex, schoolCodes) {
  const lastRow = sheet.getLastRow();
  const blockSums = {}; // "classNum|stream|subj" -> {classNum, stream, subj, sumMarks, sumMaxMarks}
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      const level = r[1], rowBlock = String(r[2] || ''), classNum = String(r[3] || ''), stream = String(r[4] || ''), subj = r[5], sumMarks = Number(r[6]) || 0, sumMaxMarks = Number(r[7]) || 0;
      if (level !== 'school') return;
      if (rowBlock.trim().toUpperCase() !== String(block).trim().toUpperCase()) return;
      const k = classNum + '|' + stream + '|' + subj;
      if (!blockSums[k]) blockSums[k] = { classNum: classNum, stream: stream, subj: subj, sumMarks: 0, sumMaxMarks: 0 };
      blockSums[k].sumMarks += sumMarks;
      blockSums[k].sumMaxMarks += sumMaxMarks;
    });
  }
  Object.keys(blockSums).forEach(function (k) {
    const e = blockSums[k];
    upsertDistrictRollupRow_(execIndex, sheet, 'block', block, block, e.classNum, e.stream, e.subj, e.sumMarks, e.sumMaxMarks);
  });
}

/** Sums every 'block' row into the District-wide 'district' rows - only called once every Block is confirmed done (backfillAllDistrictRollupsAutoResume below). */
function finalizeDistrictRollupTotals_(sheet, execIndex) {
  const lastRow = sheet.getLastRow();
  const districtSums = {}; // "classNum|stream|subj" -> {classNum, stream, subj, sumMarks, sumMaxMarks}
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      const level = r[1], classNum = String(r[3] || ''), stream = String(r[4] || ''), subj = r[5], sumMarks = Number(r[6]) || 0, sumMaxMarks = Number(r[7]) || 0;
      if (level !== 'block') return;
      const k = classNum + '|' + stream + '|' + subj;
      if (!districtSums[k]) districtSums[k] = { classNum: classNum, stream: stream, subj: subj, sumMarks: 0, sumMaxMarks: 0 };
      districtSums[k].sumMarks += sumMarks;
      districtSums[k].sumMaxMarks += sumMaxMarks;
    });
  }
  Object.keys(districtSums).forEach(function (k) {
    const e = districtSums[k];
    upsertDistrictRollupRow_(execIndex, sheet, 'district', DISTRICT_KEY_, '', e.classNum, e.stream, e.subj, e.sumMarks, e.sumMaxMarks);
  });
}

const DISTRICT_ROLLUP_BACKFILL_DONE_PROP_PREFIX_ = 'DISTRICT_ROLLUP_BACKFILL_DONE_';
const DISTRICT_ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ = 'DISTRICT_ROLLUP_BACKFILL_PROGRESS_';
const DISTRICT_ROLLUP_BACKFILL_TRIGGER_FN_ = 'backfillAllDistrictRollupsAutoResume';
const DISTRICT_ROLLUP_BACKFILL_INTERVAL_MINUTES_ = 10;
const DISTRICT_ROLLUP_BACKFILL_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // same voluntary-stop-before-the-~6-minute-hard-kill convention as ROLLUP_BACKFILL_TIME_BUDGET_MS_ above

function districtRollupBackfillDoneKey_(block) { return DISTRICT_ROLLUP_BACKFILL_DONE_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function isDistrictRollupBackfillDoneForBlock_(block) { return PropertiesService.getScriptProperties().getProperty(districtRollupBackfillDoneKey_(block)) === '1'; }
function markDistrictRollupBackfillDoneForBlock_(block) { PropertiesService.getScriptProperties().setProperty(districtRollupBackfillDoneKey_(block), '1'); }
function clearDistrictRollupBackfillDoneForBlock_(block) { PropertiesService.getScriptProperties().deleteProperty(districtRollupBackfillDoneKey_(block)); }

function districtRollupBackfillProgressKey_(block) { return DISTRICT_ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function getDistrictRollupBackfillProgress_(block) { return Number(PropertiesService.getScriptProperties().getProperty(districtRollupBackfillProgressKey_(block)) || '0'); }
function setDistrictRollupBackfillProgress_(block, index) { PropertiesService.getScriptProperties().setProperty(districtRollupBackfillProgressKey_(block), String(index)); }
function clearDistrictRollupBackfillProgress_(block) { PropertiesService.getScriptProperties().deleteProperty(districtRollupBackfillProgressKey_(block)); }

function ensureDistrictRollupBackfillTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === DISTRICT_ROLLUP_BACKFILL_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(DISTRICT_ROLLUP_BACKFILL_TRIGGER_FN_).timeBased().everyMinutes(DISTRICT_ROLLUP_BACKFILL_INTERVAL_MINUTES_).create();
}
function removeDistrictRollupBackfillTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === DISTRICT_ROLLUP_BACKFILL_TRIGGER_FN_) ScriptApp.deleteTrigger(t); });
}


/**
 * MANUAL, ONE-BLOCK-AT-A-TIME alternative to the trigger above - same
 * convention as backfillRollupBanikhet()...backfillRollupTissa() above.
 * Select one from the editor's function dropdown, click Run, watch it
 * finish, then run the next one. Do NOT run these while
 * startDistrictRollupBackfill's trigger is also active (stopDistrictRollupBackfill
 * first) - both paths call the same idempotent backfillDistrictRollupForBlock_,
 * just avoid two things working on the district at once.
 */
function backfillDistrictRollupOneBlock_(block) {
  const sheet = getOrCreateDistrictRollupSheet_();
  const execIndex = buildDistrictRollupExecIndex_(sheet);
  const result = backfillDistrictRollupForBlock_(block, Date.now(), sheet, execIndex);
  bumpDistrictRollupEpoch_();
  return result;
}

/** Backfills one Block's worth of School-level rows, then that Block's own totals - resuming from getDistrictRollupBackfillProgress_(block) rather than always starting over, and voluntarily stopping once startTime is more than DISTRICT_ROLLUP_BACKFILL_TIME_BUDGET_MS_ ago. Returns { finishedBlock } - false means the time budget was hit mid-Block. */
function backfillDistrictRollupForBlock_(block, startTime, sheet, execIndex) {
  const schoolCodes = schoolCodesInBlocks_([block]); // this file, above
  if (!schoolCodes.length) {
    Logger.log('District rollup backfill: Block "' + block + '" has no Schools - marking done.');
    markDistrictRollupBackfillDoneForBlock_(block);
    return { finishedBlock: true };
  }
  const startIndex = getDistrictRollupBackfillProgress_(block);
  for (let i = startIndex; i < schoolCodes.length; i++) {
    if (Date.now() - startTime > DISTRICT_ROLLUP_BACKFILL_TIME_BUDGET_MS_) {
      setDistrictRollupBackfillProgress_(block, i);
      Logger.log('District rollup backfill: Block "' + block + '" - time budget reached at School ' + (i + 1) + '/' + schoolCodes.length + ' - will resume from here next firing.');
      return { finishedBlock: false };
    }
    const schoolCode = schoolCodes[i];
    const sums = computeSchoolSubjectSumsByClassAndStream_(schoolCode); // this file, above
    const normCode = normalizeCode_(schoolCode); // Markscode.gs
    Object.keys(sums).forEach(function (classNum) {
      const byStream = sums[classNum];
      Object.keys(byStream).forEach(function (stream) {
        const bySubj = byStream[stream];
        Object.keys(bySubj).forEach(function (subj) {
          upsertDistrictRollupRow_(execIndex, sheet, 'school', normCode, block, classNum, stream, subj, bySubj[subj].sumMarks, bySubj[subj].sumMaxMarks);
        });
      });
    });
  }
  finalizeDistrictRollupBlockTotals_(block, sheet, execIndex, schoolCodes);
  markDistrictRollupBackfillDoneForBlock_(block);
  clearDistrictRollupBackfillProgress_(block);
  Logger.log('District rollup backfill: Block "' + block + '" fully done (' + schoolCodes.length + ' School(s)).');
  return { finishedBlock: true };
}

/** The trigger's own entry point - also safe to run manually. Does as much work as fits in one execution's time budget across all 15 Blocks, then reschedules itself if anything is left, or finalizes District totals and removes itself once every Block is confirmed done. */
// Uses tryAcquirePropertyLock_ (Utilities.gs), NOT LockService.getScriptLock()
// (2026-09-10, "received this message in exam data entry screen" - a live
// Teacher's marks save failed with "Could not update the roster right now
// - another save is in progress", root-caused to this function (and its
// MarksRollup/dummy-generator siblings) holding the same GLOBAL script
// lock for their entire ~4.5-minute run, every 10 minutes - completely
// unrelated to a Teacher's own save, but blocking it anyway purely by
// sharing one project-wide lock. See tryAcquirePropertyLock_'s own
// comment for the full reasoning.
function backfillAllDistrictRollupsAutoResume() {
  ensureDistrictRollupBackfillTrigger_();
  const lockKey = 'DISTRICT_ROLLUP_BACKFILL_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, DISTRICT_ROLLUP_BACKFILL_TIME_BUDGET_MS_ + 60000)) { // Utilities.gs - stale threshold comfortably above this function's own time budget, well under its 10-minute trigger interval
    Logger.log('District rollup backfill: another run is already in progress - skipping this firing.');
    return;
  }
  const startTime = Date.now();
  try {
    const sheet = getOrCreateDistrictRollupSheet_();
    const execIndex = buildDistrictRollupExecIndex_(sheet);
    for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.gs - single source of truth for the 15 Block names
      const block = DUMMY_MARKS_BLOCKS_[i];
      if (isDistrictRollupBackfillDoneForBlock_(block)) continue;
      if (Date.now() - startTime > DISTRICT_ROLLUP_BACKFILL_TIME_BUDGET_MS_) {
        Logger.log('District rollup backfill: time budget reached before starting Block "' + block + '" - will resume next firing.');
        break;
      }
      const result = backfillDistrictRollupForBlock_(block, startTime, sheet, execIndex);
      if (!result.finishedBlock) break; // this Block itself hit the time budget - no point trying the next one this pass
    }
    if (DUMMY_MARKS_BLOCKS_.every(isDistrictRollupBackfillDoneForBlock_)) {
      finalizeDistrictRollupTotals_(sheet, execIndex);
      removeDistrictRollupBackfillTrigger_();
      bumpDistrictRollupEpoch_();
      Logger.log('District rollup backfill: every Block done - COMPLETE (District totals computed). Trigger removed.');
    } else {
      bumpDistrictRollupEpoch_();
      Logger.log('District rollup backfill: more work remains - will fire again in ' + DISTRICT_ROLLUP_BACKFILL_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}

// ============================================================
// DISTRICT RICH ROLLUP (2026-09-13) - a SECOND, independent background
// rollup alongside DistrictAverageRollup above, needed because that one
// pools every Exam together into a single number (fine for its one
// consumer, the School vs Block vs District benchmark chart) while
// getSubjectAveragesAcrossExams's whole point is a trend ACROSS Exams -
// this rollup keeps the Exam dimension. Root-caused live: a District-level
// viewer's default "All Schools" selection made computeSubjectAverageCellsForSchools_
// (above) live-scan all 15 Blocks' spreadsheets in one request - hung
// indefinitely at "Please wait...".
//
// Deliberately never persists a 'school'-level row (unlike
// DistrictAverageRollup) - adding the Exam dimension at School granularity
// would produce 500,000+ rows (~1,800 Schools x ~8 Classes x 5 Exams x ~8
// Subjects), a real risk to Google Sheets' practical size/performance
// limits. Instead, each School's rich cell is computed, merged directly
// into its own Block's accumulator in-memory, and discarded - the sheet
// only ever holds Block-level rows (~9,000) and District-level rows
// (~600). See backfillRichRollupForBlock_ below for exactly how a Block's
// row gets built up across possibly-many resumed executions without
// needing a Sheets read/write per School.
//
// lowPerformers/topPerformers are stored here as COUNTS only
// (lowPerformerCount/topPerformerCount - stripNameListsToCounts_ above),
// never name lists - this rollup is only ever consulted for a pooled (>1
// School, specifically >1 BLOCK - see getSubjectAveragesAcrossExams below)
// request, and a single collapsed District-wide count can't support a
// per-Block breakdown anyway (Students Needing Attention/Top Performers
// gracefully says so for this one specific case rather than showing a
// misleading empty/zero table - see getSubjectAveragesAcrossExams's
// pooledViaRollup flag). Averages/histograms/grade bands/Category-Gender
// splits only ever needed counts in the first place, so they're
// unaffected.
// ============================================================

const DISTRICT_RICH_ROLLUP_SHEET_NAME_ = 'DistrictRichRollup';
const DISTRICT_RICH_ROLLUP_SCHEMA_VERSION_ = 1;
const DISTRICT_RICH_ROLLUP_HEADERS_ = ['Key', 'Level', 'Block', 'Class', 'Exam ID', 'Stream', 'Subject', 'CellJSON', 'Version', 'Updated At'];

function getOrCreateRichRollupSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); // central spreadsheet, same as DistrictAverageRollup above - not per-Block
  let sheet = ss.getSheetByName(DISTRICT_RICH_ROLLUP_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(DISTRICT_RICH_ROLLUP_SHEET_NAME_);
    sheet.appendRow(DISTRICT_RICH_ROLLUP_HEADERS_);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function richRollupKey_(level, keyPart, classNum, examId, subjectName, stream) {
  return level + '_' + keyPart + '_' + classNum + '_' + examId + '_' + subjectName + '_' + (stream || '');
}

function buildRichRollupExecIndex_(sheet) {
  const index = {};
  if (sheet.getLastRow() >= 2) {
    const keys = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    keys.forEach(function (r, i) { const k = String(r[0] || '').trim(); if (k) index[k] = i + 2; });
  }
  return index;
}

/** Writes/updates ONE row - `cell` must already be in stripNameListsToCounts_'s counted shape (every caller below ensures this; never pass a raw cell with lowPerformers/topPerformers arrays here). Same upsert-by-key pattern as upsertDistrictRollupRow_ above. */
function upsertRichRollupRow_(execIndex, sheet, level, keyPart, block, classNum, examId, stream, subjectName, cell) {
  const key = richRollupKey_(level, keyPart, classNum, examId, subjectName, stream);
  const rowValues = [key, level, block || '', classNum, examId, stream || '', subjectName, JSON.stringify(cell), DISTRICT_RICH_ROLLUP_SCHEMA_VERSION_, new Date()];
  const existingRow = execIndex[key];
  if (existingRow) {
    sheet.getRange(existingRow, 1, 1, DISTRICT_RICH_ROLLUP_HEADERS_.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
    execIndex[key] = sheet.getLastRow();
  }
}

/**
 * Per-School input builder for the rich rollup - same per-Class branching
 * as computeSchoolSubjectSumsByClassAndStream_ above, but PRESERVES the
 * rich cell (and the Exam dimension) instead of collapsing to
 * {sumMarks,sumMaxMarks}. For a Class outside DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_,
 * pools this School's Sections together per (Exam, Subject) via
 * blankFullCell_()/mergeFullCellInto_() (above) from
 * readMarksRollupForClass_/computeSubjectAverageCellsForClass_'s own
 * dataByExamId (already per-Exam - only the Section dimension needs
 * pooling away here). For Classes 11-12, computeStreamSplitFullCellsForClass_
 * (above) already returns the exact {examId:{subjectName:{stream:cell}}}
 * shape needed, no further pooling required. Returns raw cells (real
 * lowPerformers/topPerformers arrays) - the caller (backfillRichRollupForBlock_
 * below) strips them to counts before merging into a persisted accumulator.
 * Returns { classNum: { examId: { subjName: { stream: cell } } } }.
 */
function computeSchoolRichCellsByClassExamStream_(schoolCode) {
  const roster = getActiveStudentsForSchool_(schoolCode); // Markscode.gs, cached
  const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_); // Markscode.gs
  const result = {};
  classNums.forEach(function (classNum) {
    if (DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_.indexOf(classNum) !== -1) {
      result[classNum] = computeStreamSplitFullCellsForClass_(schoolCode, classNum); // this file, above
      return;
    }
    const classResult = readMarksRollupForClass_(schoolCode, classNum) || computeSubjectAverageCellsForClass_(schoolCode, classNum); // this file, above
    const byExam = {};
    Object.keys(classResult.dataByExamId).forEach(function (examId) {
      const bySubject = classResult.dataByExamId[examId];
      byExam[examId] = {};
      Object.keys(bySubject).forEach(function (subjName) {
        const bySection = bySubject[subjName];
        const pooled = blankFullCell_(); // this file, above
        Object.keys(bySection).forEach(function (section) { mergeFullCellInto_(pooled, bySection[section]); }); // this file, above
        byExam[examId][subjName] = { '': pooled };
      });
    });
    result[classNum] = byExam;
  });
  return result;
}

const RICH_ROLLUP_BACKFILL_DONE_PROP_PREFIX_ = 'RICH_ROLLUP_BACKFILL_DONE_';
const RICH_ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ = 'RICH_ROLLUP_BACKFILL_PROGRESS_';
const RICH_ROLLUP_BACKFILL_TRIGGER_FN_ = 'backfillAllRichRollupsAutoResume';
const RICH_ROLLUP_BACKFILL_INTERVAL_MINUTES_ = 10;
const RICH_ROLLUP_BACKFILL_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // same voluntary-stop-before-the-~6-minute-hard-kill convention as every other backfill above

function richRollupBackfillDoneKey_(block) { return RICH_ROLLUP_BACKFILL_DONE_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function isRichRollupBackfillDoneForBlock_(block) { return PropertiesService.getScriptProperties().getProperty(richRollupBackfillDoneKey_(block)) === '1'; }
function markRichRollupBackfillDoneForBlock_(block) { PropertiesService.getScriptProperties().setProperty(richRollupBackfillDoneKey_(block), '1'); }
function clearRichRollupBackfillDoneForBlock_(block) { PropertiesService.getScriptProperties().deleteProperty(richRollupBackfillDoneKey_(block)); }

function richRollupBackfillProgressKey_(block) { return RICH_ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function getRichRollupBackfillProgress_(block) { return Number(PropertiesService.getScriptProperties().getProperty(richRollupBackfillProgressKey_(block)) || '0'); }
function setRichRollupBackfillProgress_(block, index) { PropertiesService.getScriptProperties().setProperty(richRollupBackfillProgressKey_(block), String(index)); }
function clearRichRollupBackfillProgress_(block) { PropertiesService.getScriptProperties().deleteProperty(richRollupBackfillProgressKey_(block)); }

function ensureRichRollupBackfillTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === RICH_ROLLUP_BACKFILL_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(RICH_ROLLUP_BACKFILL_TRIGGER_FN_).timeBased().everyMinutes(RICH_ROLLUP_BACKFILL_INTERVAL_MINUTES_).create();
}
function removeRichRollupBackfillTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === RICH_ROLLUP_BACKFILL_TRIGGER_FN_) ScriptApp.deleteTrigger(t); });
}


/** MANUAL, ONE-BLOCK-AT-A-TIME alternative - same convention as backfillDistrictRollupOneBlock_ above. */
function backfillRichRollupOneBlock_(block) {
  const sheet = getOrCreateRichRollupSheet_();
  const execIndex = buildRichRollupExecIndex_(sheet);
  const result = backfillRichRollupForBlock_(block, Date.now(), sheet, execIndex);
  Logger.log('[RICH ROLLUP] Block "' + block + '" - ' + (result.finishedBlock ? 'fully done' : 'time budget reached, will need another run'));
}

/**
 * Per-Block worker. Reads every EXISTING Block-level row for this Block
 * once into an in-memory accumulator (already in counted shape - a
 * Block-level row is NEVER written any other way, see below), merges as
 * many not-yet-processed Schools' rich cells into it as fit in the time
 * budget (each School's own cell is stripped to counts via
 * stripNameListsToCounts_ THEN merged with mergeCountedCellInto_ - never
 * mergeFullCellInto_, which expects raw arrays the accumulator no longer
 * has), then writes the whole accumulator back once. A School is merged in
 * exactly once, when its own progress-index turn comes up - never
 * revisited across resumed executions, so no double-counting risk, same
 * resumability guarantee as every other backfill above.
 */
function backfillRichRollupForBlock_(block, startTime, sheet, execIndex) {
  const schoolCodes = schoolCodesInBlocks_([block]); // this file, above
  if (!schoolCodes.length) {
    Logger.log('[RICH ROLLUP] Block "' + block + '" has no Schools - marking done.');
    markRichRollupBackfillDoneForBlock_(block);
    return { finishedBlock: true };
  }

  // accumulator: richRollupKey_(...) -> {classNum, examId, subjName, stream, cell}
  // - cell carries its own identifying parts alongside it rather than
  // re-parsing them back out of the key string, same reasoning
  // districtRollupKey_'s own callers already document (Subject Names can
  // contain underscores, e.g. "Art / Drawing").
  const accumulator = {};
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_RICH_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      const level = r[1], rowBlock = String(r[2] || '');
      if (level !== 'block' || rowBlock.trim().toUpperCase() !== String(block).trim().toUpperCase()) return;
      const key = String(r[0] || '').trim();
      if (!key) return;
      try {
        accumulator[key] = { classNum: String(r[3] || ''), examId: String(r[4] || ''), stream: String(r[5] || ''), subjName: r[6], cell: JSON.parse(r[7]) };
      } catch (e) { /* corrupt/blank cell - dropped, re-seeded fresh below if any School still contributes to it */ }
    });
  }
  function accumulatorEntryFor_(classNum, examId, subjName, stream) {
    const key = richRollupKey_('block', block, classNum, examId, subjName, stream); // this file, above
    if (!accumulator[key]) accumulator[key] = { classNum: classNum, examId: examId, subjName: subjName, stream: stream, cell: blankCountedCell_() }; // this file, above
    return accumulator[key];
  }

  const startIndex = getRichRollupBackfillProgress_(block);
  let i = startIndex;
  for (; i < schoolCodes.length; i++) {
    if (Date.now() - startTime > RICH_ROLLUP_BACKFILL_TIME_BUDGET_MS_) break;
    const schoolCells = computeSchoolRichCellsByClassExamStream_(schoolCodes[i]); // this file, above - raw cells, real lowPerformers/topPerformers arrays
    Object.keys(schoolCells).forEach(function (classNum) {
      Object.keys(schoolCells[classNum]).forEach(function (examId) {
        Object.keys(schoolCells[classNum][examId]).forEach(function (subjName) {
          Object.keys(schoolCells[classNum][examId][subjName]).forEach(function (stream) {
            const entry = accumulatorEntryFor_(classNum, examId, subjName, stream);
            mergeCountedCellInto_(entry.cell, stripNameListsToCounts_(schoolCells[classNum][examId][subjName][stream])); // this file, above
          });
        });
      });
    });
  }

  // Written back once per execution regardless of whether this Block
  // finished - a partial Block's row already reflects every School merged
  // in so far, exactly what the next resumed execution's own re-read above
  // needs to build on correctly.
  Object.keys(accumulator).forEach(function (key) {
    const e = accumulator[key];
    upsertRichRollupRow_(execIndex, sheet, 'block', block, block, e.classNum, e.examId, e.stream, e.subjName, e.cell); // this file, above
  });

  if (i >= schoolCodes.length) {
    markRichRollupBackfillDoneForBlock_(block);
    clearRichRollupBackfillProgress_(block);
    Logger.log('[RICH ROLLUP] Block "' + block + '" fully done (' + schoolCodes.length + ' School(s)).');
    return { finishedBlock: true };
  }
  setRichRollupBackfillProgress_(block, i);
  Logger.log('[RICH ROLLUP] Block "' + block + '" - time budget reached at School ' + (i + 1) + '/' + schoolCodes.length + ' - will resume from here next firing.');
  return { finishedBlock: false };
}

/** Once every Block is confirmed done, merges every Block-level row into District-level rows - mirrors finalizeDistrictRollupTotals_ above, merging rich (counted-shape) cells via mergeCountedCellInto_ instead of summing two numbers. Only called from backfillAllRichRollupsAutoResume below, gated the same way. */
function finalizeRichRollupTotals_(sheet, execIndex) {
  const lastRow = sheet.getLastRow();
  const districtEntries = {}; // "classNum|examId|subj|stream" -> {classNum, examId, subjName, stream, cell}
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_RICH_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      if (r[1] !== 'block') return;
      const classNum = String(r[3] || ''), examId = String(r[4] || ''), stream = String(r[5] || ''), subjName = r[6];
      let cell;
      try { cell = JSON.parse(r[7]); } catch (e) { return; }
      const k = classNum + '|' + examId + '|' + subjName + '|' + stream;
      if (!districtEntries[k]) districtEntries[k] = { classNum: classNum, examId: examId, subjName: subjName, stream: stream, cell: blankCountedCell_() }; // this file, above
      mergeCountedCellInto_(districtEntries[k].cell, cell); // this file, above
    });
  }
  Object.keys(districtEntries).forEach(function (k) {
    const e = districtEntries[k];
    upsertRichRollupRow_(execIndex, sheet, 'district', DISTRICT_KEY_, '', e.classNum, e.examId, e.stream, e.subjName, e.cell); // this file, above
  });
}

/** The trigger's own entry point - same structure/reasoning as backfillAllDistrictRollupsAutoResume above (own lock key, so the two rollups never block each other, only themselves). */
function backfillAllRichRollupsAutoResume() {
  ensureRichRollupBackfillTrigger_();
  const lockKey = 'RICH_ROLLUP_BACKFILL_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, RICH_ROLLUP_BACKFILL_TIME_BUDGET_MS_ + 60000)) { // Utilities.gs
    Logger.log('[RICH ROLLUP] another run is already in progress - skipping this firing.');
    return;
  }
  const startTime = Date.now();
  try {
    const sheet = getOrCreateRichRollupSheet_();
    const execIndex = buildRichRollupExecIndex_(sheet);
    for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.gs
      const block = DUMMY_MARKS_BLOCKS_[i];
      if (isRichRollupBackfillDoneForBlock_(block)) continue;
      if (Date.now() - startTime > RICH_ROLLUP_BACKFILL_TIME_BUDGET_MS_) {
        Logger.log('[RICH ROLLUP] time budget reached before starting Block "' + block + '" - will resume next firing.');
        break;
      }
      const result = backfillRichRollupForBlock_(block, startTime, sheet, execIndex); // this file, above
      if (!result.finishedBlock) break;
    }
    if (DUMMY_MARKS_BLOCKS_.every(isRichRollupBackfillDoneForBlock_)) {
      finalizeRichRollupTotals_(sheet, execIndex); // this file, above
      removeRichRollupBackfillTrigger_();
      bumpRichRollupEpoch_(); // this file, below
      Logger.log('[RICH ROLLUP] every Block done - COMPLETE (District totals computed). Trigger removed.');
    } else {
      bumpRichRollupEpoch_(); // this file, below
      Logger.log('[RICH ROLLUP] more work remains - will fire again in ' + RICH_ROLLUP_BACKFILL_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}

let richRollupEpochMemo_ = null;
function richRollupEpoch_() {
  if (richRollupEpochMemo_ === null) richRollupEpochMemo_ = PropertiesService.getScriptProperties().getProperty('RICH_ROLLUP_EPOCH') || '0';
  return richRollupEpochMemo_;
}
/** Bumped after every backfill pass (even a partial one) - see backfillAllRichRollupsAutoResume above - so getRichRollupData_'s cache refreshes promptly instead of waiting out the full TTL. */
function bumpRichRollupEpoch_() {
  const props = PropertiesService.getScriptProperties();
  const current = Number(props.getProperty('RICH_ROLLUP_EPOCH') || '0');
  const next = String(current + 1);
  props.setProperty('RICH_ROLLUP_EPOCH', next);
  richRollupEpochMemo_ = next;
}

/** Whole-sheet read, cached as ONE JSON blob keyed by richRollupEpoch_ - mirrors getDistrictRollupData_ above, cheap here since the sheet only ever holds Block+District rows (~9,600 total), never School-level. */
let richRollupDataMemo_ = null;
function getRichRollupData_() {
  const cacheKey = 'rich_rollup_data_e' + richRollupEpoch_();
  if (richRollupDataMemo_ && richRollupDataMemo_.cacheKey === cacheKey) return richRollupDataMemo_.data;
  const cache = CacheService.getScriptCache();
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) {
    const data = JSON.parse(cached);
    richRollupDataMemo_ = { cacheKey: cacheKey, data: data };
    return data;
  }
  const sheet = getOrCreateRichRollupSheet_();
  const data = {};
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, DISTRICT_RICH_ROLLUP_HEADERS_.length).getValues();
    values.forEach(function (r) {
      const key = String(r[0] || '').trim();
      if (!key) return;
      let cell;
      try { cell = JSON.parse(r[7]); } catch (e) { return; }
      data[key] = { level: r[1], classNum: String(r[3] || ''), examId: String(r[4] || ''), stream: String(r[5] || ''), subject: r[6], cell: cell };
    });
  }
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(data), MARKS_CONFIG.CACHE_SECONDS); } catch (e) { Logger.log('[RICH ROLLUP] data cache put failed: ' + e); }
  richRollupDataMemo_ = { cacheKey: cacheKey, data: data };
  return data;
}

/**
 * Reconstructs computeSubjectAverageCellsForClass_'s own return shape from
 * the District-level rich rollup for ONE Class, for getSubjectAveragesAcrossExams's
 * district-wide (pooled scope spanning more than one Block) path below -
 * never a live scan. `subjectNames` is every Subject this Class has ANY
 * District-level row for, across every Exam. appearedByExamSection comes
 * back empty - Section-level attendance isn't preserved once pooled to
 * District level (only "Class-wise Strength" reads it - an accepted gap
 * for this one path, same spirit as the low/top-performer-count
 * simplification above). Stream doubles as the "Section" key purely for
 * shape compatibility - the client already treats a Stream as a
 * pseudo-Section elsewhere for Classes 11-12 (expandByStream_, Reports.html)
 * - reusing that exact convention here rather than inventing a new one.
 */
function getRichRollupCellsForClass_(classNum) {
  const data = getRichRollupData_(); // this file, above
  const dataByExamId = {};
  const subjectNamesSet = {};
  Object.keys(data).forEach(function (key) {
    const entry = data[key];
    if (entry.level !== 'district' || entry.classNum !== classNum) return;
    if (!dataByExamId[entry.examId]) dataByExamId[entry.examId] = {};
    if (!dataByExamId[entry.examId][entry.subject]) dataByExamId[entry.examId][entry.subject] = {};
    dataByExamId[entry.examId][entry.subject][entry.stream || ''] = entry.cell;
    subjectNamesSet[entry.subject] = true;
  });
  return { dataByExamId: dataByExamId, appearedByExamSection: {}, subjectNames: Object.keys(subjectNamesSet).sort() };
}

// ============================================================
// CONSOLIDATED TABLES (COMPUTED VALUES, NOT LIVE FORMULAS) - Block/Cluster-
// wise, for all 4 metric families: Grade Band Distribution, Subject
// Average, Grade Band by Social Category/Gender, Class-wise Strength
// (Appeared).
// ============================================================
// 2026-09-16 REWRITE - replaces the original design (one self-recalculating
// Google Sheets LET/REDUCE/BYROW array formula per Class column-block,
// written by Apps Script but EVALUATED by Sheets' own array-formula
// engine). That engine turned out to be the actual source of nearly every
// failure this project hit rolling these tables out across 15 Blocks:
// silently collapsing computed arrays down to their first row (missing
// Category/Gender data), reserving far more grid space than the real
// output needed (the 10-million-cell-per-workbook cap), and repeatedly
// hitting "Service timed out: Spreadsheets" under heavy recalculation
// load - three DIFFERENT failure classes from the SAME root cause: using
// Sheets' live recalculation engine for district-scale aggregation it was
// never well-suited for, when these tables are documented as rebuild-on-
// demand SNAPSHOTS in the first place, never meant to be "live".
//
// This version computes every number directly in Apps Script - reusing
// computeSubjectAverageCellsForSchools_ (below), the SAME already-proven
// function that powers getSubjectAveragesAcrossExams's own live/rollup
// path (the "OLD" side of every SchoolOverviewTest comparison this
// project has run) - and writes the finished numbers as plain VALUES via
// one bulk setValues() call per sheet. No formula, no spill range, no
// recalculation engine involved: just a read, an in-memory JS loop, and a
// write. computeSubjectAverageCellsForSchoolsMemo_ (below) additionally
// memoizes that computation per (Class, exact set of School Codes) for
// the DURATION of one execution, so when buildAllConsolidatedTablesForBlock_
// calls all 4 families back to back, a given (Class, Cluster) combination
// is only actually computed ONCE, not once per family - the raw
// Marks_Class<N> row-processing loop is real CPU work, not just an API
// call, so this matters even though getMarksSheetRows_ (Markscode.gs)
// already caches the underlying SHEET READ.
//
// School scope was ALSO dropped (2026-09-16, a related fix made the same
// day) - by far the largest/most expensive of the three original scopes
// (a Block's School count always dwarfs its Cluster count), and
// unnecessary: single-School (and pooled multi-School) views are already
// served fine by the EXISTING live-scan/MarksRollup-cache path
// (getSubjectAveragesAcrossExams, above) - nothing is lost by not also
// keeping a precomputed copy of it here. Every builder below deletes its
// stale *BySchool sheet, if one is still left over from before this
// change, rather than leaving it around un-maintained.
// ============================================================

const GRADE_BAND_TABLE_CLASS_LIST_ = ['PP3', 'PP2', 'PP1', '1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12'];
const GRADE_BAND_TABLE_SHEET_NAMES_ = { block: 'GradeBandByBlock', cluster: 'GradeBandByCluster', school: 'GradeBandBySchool' };
const SUBJECT_AVG_TABLE_SHEET_NAMES_ = { block: 'SubjectAvgByBlock', cluster: 'SubjectAvgByCluster', school: 'SubjectAvgBySchool' };
const CLASS_STRENGTH_TABLE_SHEET_NAMES_ = { block: 'ClassStrengthByBlock', cluster: 'ClassStrengthByCluster', school: 'ClassStrengthBySchool' };
const GRADE_BAND_CATEGORY_GROUPS_ = [
  { label: 'SC', code: '1' }, { label: 'ST', code: '2' }, { label: 'OBC', code: '3' }, { label: 'General', code: '4' }, { label: 'Unspecified', code: null }
];
const GRADE_BAND_GENDER_GROUPS_ = [
  { label: 'Male', code: '1' }, { label: 'Female', code: '2' }, { label: 'Transgender', code: '3' }, { label: 'Unspecified', code: null }
];
const GRADE_BAND_CROSS_TABLE_DEFS_ = {
  category: { headerName: 'Social Category', crossColLabel: 'Category', groups: GRADE_BAND_CATEGORY_GROUPS_, sheetNames: { block: 'GradeBandCategoryByBlock', cluster: 'GradeBandCategoryByCluster', school: 'GradeBandCategoryBySchool' } },
  gender: { headerName: 'Gender', crossColLabel: 'Gender', groups: GRADE_BAND_GENDER_GROUPS_, sheetNames: { block: 'GradeBandGenderByBlock', cluster: 'GradeBandGenderByCluster', school: 'GradeBandGenderBySchool' } }
};

function gradeBandTableClassLabel_(classNum) { return 'Class ' + classNum; }

/**
 * Execution-scoped (plain global, resets naturally between separate Apps
 * Script executions - never persisted) time budget for the CURRENT
 * buildAllConsolidatedTablesAutoResume run, checked before starting EACH
 * SHEET (not just between Blocks) - 2026-09-16, confirmed LIVE necessary:
 * a single retry-heavy sheet plus starting the next one can burn through
 * the ENTIRE remaining budget with no checkpoint in between to catch it,
 * producing a genuine "Exceeded maximum execution time" hard kill (which
 * skips releasePropertyLock_'s finally) instead of a clean voluntary stop
 * - the "check before the next BLOCK" logic alone never got a chance to
 * run because the overrun happened mid-Block. Stays null for a manual
 * per-Block call (buildAllConsolidatedTablesChamba() etc., run directly,
 * not through the auto-resume loop) - checkConsolidatedBuildBudget_ below
 * is then a no-op, so manual runs behave exactly as before.
 */
let consolidatedBuildDeadlineMs_ = null;
const CONSOLIDATED_BUILD_BUDGET_EXCEEDED_MSG_ = 'CONSOLIDATED_BUILD_BUDGET_EXCEEDED';

/** Throws CONSOLIDATED_BUILD_BUDGET_EXCEEDED_MSG_ if the current auto-resume run's deadline (set by buildAllConsolidatedTablesAutoResume, below) has passed - a no-op when called from a manual per-Block run (consolidatedBuildDeadlineMs_ still null). Call this BEFORE starting a new sheet's work, never mid-sheet. */
function checkConsolidatedBuildBudget_() {
  if (consolidatedBuildDeadlineMs_ !== null && Date.now() > consolidatedBuildDeadlineMs_) {
    throw new Error(CONSOLIDATED_BUILD_BUDGET_EXCEEDED_MSG_);
  }
}

/**
 * Retries `fn` a couple of times, with a short growing pause between
 * attempts, if it throws a TRANSIENT Sheets-service error - "Service
 * timed out: Spreadsheets" and "Service Spreadsheets failed while
 * accessing document with id ..." both confirmed LIVE this session, on
 * otherwise-correct code, seemingly from heavy structural churn (many
 * delete/insert sheet operations back to back) rather than any bug of
 * ours. Re-throws immediately, no retry, for anything that ISN'T one of
 * these known-transient messages, since those are real bugs retrying
 * won't fix - and re-throws once attempts are exhausted, so the caller's
 * own per-sheet/per-Block resumability (isConsolidatedSheetDone_ etc.,
 * above) still takes over rather than this masking a genuinely stuck
 * Block. Capped at 2 attempts regardless of what's passed in - confirmed
 * LIVE that 3 attempts x up to ~90s each plus backoff can burn 3-4
 * minutes on ONE stuck sheet, enough on its own to leave too little of
 * buildAllConsolidatedTablesAutoResume's remaining 6-minute execution
 * window for the NEXT Block, causing a genuine "Exceeded maximum
 * execution time" hard kill (which skips the outer function's own
 * lock-release finally) instead of a clean voluntary stop.
 */
function withTransientSheetsRetry_(fn, maxAttempts) {
  const cappedAttempts = Math.min(maxAttempts, 2);
  const TRANSIENT_PATTERNS_ = [/service timed out/i, /service spreadsheets failed/i, /service invoked too many times/i];
  for (let attempt = 1; attempt <= cappedAttempts; attempt++) {
    try {
      return fn();
    } catch (e) {
      const isTransient = TRANSIENT_PATTERNS_.some(function (re) { return re.test(e.message || ''); }); // this file, above
      if (!isTransient || attempt === cappedAttempts) throw e;
      Logger.log('Transient Sheets error (' + e.message + ') - retrying (attempt ' + (attempt + 1) + '/' + cappedAttempts + ')...');
      Utilities.sleep(2000 * attempt); // simple linear backoff
    }
  }
}

/** examId -> examName, from getActiveExams() (Markscode.gs) - every consolidated-table row needs the human-readable Exam Name, not just its ID. */
function examNameById_(exams) {
  const map = {};
  exams.forEach(function (e) { map[e.examId] = e.examName; });
  return map;
}

/** Groups a Block's School Codes by Cluster name (getSchoolMeta_, Markscode.gs - already memoized) - a blank/unknown Cluster is skipped rather than creating a meaningless catch-all group. */
function groupSchoolCodesByCluster_(codes) {
  const byCluster = {};
  codes.forEach(function (code) {
    const cluster = getSchoolMeta_(code).cluster; // Markscode.gs
    if (!cluster) return;
    if (!byCluster[cluster]) byCluster[cluster] = [];
    byCluster[cluster].push(code);
  });
  return byCluster;
}

// Execution-scoped memo (plain global, never persisted) - see this
// section's own header comment above for why: avoids recomputing the SAME
// (Class, School-Code-set) combination once per table family when
// buildAllConsolidatedTablesForBlock_ calls all 4 back to back.
const consolidatedComputeMemo_ = {};
function computeSubjectAverageCellsForSchoolsMemo_(schoolCodes, classNum) {
  const key = classNum + '|' + schoolCodes.slice().sort().join(',');
  if (consolidatedComputeMemo_.hasOwnProperty(key)) return consolidatedComputeMemo_[key];
  const result = computeSubjectAverageCellsForSchools_(schoolCodes, classNum); // this file, above
  consolidatedComputeMemo_[key] = result;
  return result;
}

/**
 * Pools a computeSubjectAverageCellsForSchools_-shaped {section: cell} map
 * across every Section into ONE cell, reusing blankFullCell_/mergeFullCellInto_
 * (below) exactly as poolSectionCellsForOverviewCell_ already does for the
 * live/rollup path - the SAME pooling this project has already validated,
 * not new logic. Returns null (not a zeroed cell) when there's nothing to
 * pool, so callers can tell "no data for this combo" apart from
 * "genuinely zero".
 */
function poolCellAcrossSections_(bySection) {
  const sections = bySection ? Object.keys(bySection) : [];
  if (!sections.length) return null;
  const pooled = blankFullCell_(); // this file, below
  sections.forEach(function (section) { mergeFullCellInto_(pooled, bySection[section]); }); // this file, below
  return pooled;
}

/** Unions distinct Student IDs across every Section for one Exam - the same de-dup appearedCountsByClass_ (Reports.html) does client-side, needed here to turn computeSubjectAverageCellsForSchools_'s per-Section appearedByExamSection into one "Appeared" count. */
function unionAppearedCount_(bySection) {
  const idSet = new Set();
  Object.keys(bySection || {}).forEach(function (section) { (bySection[section] || []).forEach(function (id) { idSet.add(id); }); });
  return idSet.size;
}

/** Appends one row per (Subject, Exam) to `rows` for the plain Grade Band table, from a computeSubjectAverageCellsForSchools_ result already pooled across Sections. groupNameOrNull is the Cluster name (grouped sheet) or null (Block-wide, no group column). */
function appendGradeBandRows_(rows, result, examNameById, classLabel, groupNameOrNull) {
  if (!result) return;
  Object.keys(result.dataByExamId).forEach(function (examId) {
    const bySubject = result.dataByExamId[examId];
    const examName = examNameById[examId] || examId;
    Object.keys(bySubject).forEach(function (subjName) {
      const pooled = poolCellAcrossSections_(bySubject[subjName]); // this file, above
      if (!pooled) return;
      const prefix = groupNameOrNull !== null ? [groupNameOrNull, classLabel] : [classLabel];
      rows.push(prefix.concat([subjName, examName, pooled.bandCounts.belowBasic, pooled.bandCounts.basic, pooled.bandCounts.proficient, pooled.bandCounts.advanced, pooled.overall.count]));
    });
  });
}

/** Same shape as appendGradeBandRows_ above, for Subject Average (Sum Marks/Count/Max Marks instead of band counts). */
function appendSubjectAvgRows_(rows, result, examNameById, classLabel, groupNameOrNull) {
  if (!result) return;
  Object.keys(result.dataByExamId).forEach(function (examId) {
    const bySubject = result.dataByExamId[examId];
    const examName = examNameById[examId] || examId;
    Object.keys(bySubject).forEach(function (subjName) {
      const pooled = poolCellAcrossSections_(bySubject[subjName]); // this file, above
      if (!pooled) return;
      const prefix = groupNameOrNull !== null ? [groupNameOrNull, classLabel] : [classLabel];
      rows.push(prefix.concat([subjName, examName, pooled.overall.sumMarks, pooled.overall.count, pooled.maxMarks]));
    });
  });
}

/** Same shape again, for Grade Band by Category/Gender - one row per (Subject, Exam, group label) found in the pooled cell's own bandCountsByCategory/bandCountsByGender (crossFieldName) - already computed as part of the SAME pooled cell, no separate pass needed. */
function appendGradeBandCrossRows_(rows, result, examNameById, classLabel, groupNameOrNull, crossFieldName) {
  if (!result) return;
  Object.keys(result.dataByExamId).forEach(function (examId) {
    const bySubject = result.dataByExamId[examId];
    const examName = examNameById[examId] || examId;
    Object.keys(bySubject).forEach(function (subjName) {
      const pooled = poolCellAcrossSections_(bySubject[subjName]); // this file, above
      if (!pooled) return;
      const byCross = pooled[crossFieldName] || {};
      Object.keys(byCross).forEach(function (label) {
        const bands = byCross[label];
        const total = (bands.belowBasic || 0) + (bands.basic || 0) + (bands.proficient || 0) + (bands.advanced || 0);
        const prefix = groupNameOrNull !== null ? [groupNameOrNull, classLabel] : [classLabel];
        rows.push(prefix.concat([label, subjName, examName, bands.belowBasic || 0, bands.basic || 0, bands.proficient || 0, bands.advanced || 0, total]));
      });
    });
  });
}

/** No Subject dimension at all (Class Strength is keyed by Exam only) - one row per Exam, from the SAME result's appearedByExamSection (unionAppearedCount_, above). Skips an Exam with zero Appeared for this scope entirely, rather than writing a meaningless zero row. */
function appendClassStrengthRows_(rows, result, examNameById, classLabel, groupNameOrNull) {
  if (!result) return;
  Object.keys(result.appearedByExamSection).forEach(function (examId) {
    const appeared = unionAppearedCount_(result.appearedByExamSection[examId]); // this file, above
    if (!appeared) return;
    const examName = examNameById[examId] || examId;
    const prefix = groupNameOrNull !== null ? [groupNameOrNull, classLabel] : [classLabel];
    rows.push(prefix.concat([examName, appeared]));
  });
}

/**
 * Deletes and recreates `sheetName`, writes `headers` + `rows` as plain
 * VALUES in one bulk setValues() call, and freezes the header row. No
 * formula, no spill range to manage - the sheet's grid is exactly as big
 * as the real data, nothing more. Wrapped in withTransientSheetsRetry_
 * (above) since a delete+insert+write sequence can still occasionally hit
 * a transient Sheets-service error, same as any other Spreadsheet API call.
 */
function writeConsolidatedValueSheet_(spreadsheet, sheetName, headers, rows) {
  withTransientSheetsRetry_(function () { // this file, above
    const existing = spreadsheet.getSheetByName(sheetName);
    if (existing) spreadsheet.deleteSheet(existing);
    const sheet = spreadsheet.insertSheet(sheetName);
    const allRows = [headers].concat(rows);
    sheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);
    sheet.setFrozenRows(1);
  }, 2);
}

/** Deletes a stale *BySchool sheet left over from before School scope was dropped (2026-09-16) - a no-op once it's already gone. */
function deleteStaleSchoolSheet_(spreadsheet, schoolSheetName) {
  if (!schoolSheetName) return;
  const existing = spreadsheet.getSheetByName(schoolSheetName);
  if (existing) spreadsheet.deleteSheet(existing);
}

/**
 * Shared "which Classes have Marks data, and what School Codes/Clusters
 * make up this Block" prep every one of the 4 builders below needs -
 * pulled out once so it's computed (and its own small Apps Script calls
 * paid for) exactly once per Block, not once per family. Returns null if
 * there's nothing to build (no Schools, or no Class has any Marks yet).
 */
function consolidatedTablesBlockContext_(block) {
  const codes = schoolCodesInBlocks_([block]); // this file, above
  if (!codes.length) return null;
  const spreadsheet = getDataSpreadsheetForSchool_(codes[0]); // Markscode.gs
  const classesWithData = GRADE_BAND_TABLE_CLASS_LIST_.filter(function (c) { // this file, above
    const sheet = spreadsheet.getSheetByName(marksSheetName_(c)); // Markscode.gs
    return sheet && sheet.getLastRow() >= 2;
  });
  if (!classesWithData.length) return null;
  return { codes: codes, spreadsheet: spreadsheet, classesWithData: classesWithData, codesByCluster: groupSchoolCodesByCluster_(codes), examNameById: examNameById_(getActiveExams()) }; // this file, above; Markscode.gs
}

// Per-sheet resumability (recovered here 2026-09-16 after the
// computed-values rewrite - these track "done" per INDIVIDUAL sheet, not
// just per Block, so re-running one Block after a partial failure skips
// whatever already succeeded rather than redoing it) - see
// buildAllConsolidatedTablesAutoResume/startConsolidatedTablesBuild/
// resetConsolidatedTablesBuild, below, for the trigger-driven rollout that
// relies on these.
/**
 * 2026-09-17: stores/compares blockMarksEpoch_ (Markscode.gs) instead of a
 * plain '1' - "done" now means "built at the Block's CURRENT marks epoch",
 * not just "built at some point". This is what makes a sheet automatically
 * stale the moment saveMarksGrid's OWN bumpBlockMarksEpoch_ call changes
 * that epoch, with NO extra PropertiesService write needed on the save
 * path - see the section header comment, below, for why that matters (a
 * naive explicit "clear these 16 flags on every save" approach was tried
 * and rejected here: 16 PropertiesService calls x this project's own
 * measured ~100-400ms/call - see blockMarksEpoch_'s comment, Markscode.gs -
 * would have added 1.6-6.4 SECONDS to every single marks save).
 */
function consolidatedSheetDoneKey_(block, sheetName) { return 'CONSOLIDATED_SHEET_DONE_' + String(block || '').trim().toUpperCase() + '_' + sheetName; }
function isConsolidatedSheetDone_(block, sheetName) {
  const stored = PropertiesService.getScriptProperties().getProperty(consolidatedSheetDoneKey_(block, sheetName));
  return !!stored && stored === blockMarksEpoch_(block); // Markscode.gs
}
function markConsolidatedSheetDone_(block, sheetName) { PropertiesService.getScriptProperties().setProperty(consolidatedSheetDoneKey_(block, sheetName), blockMarksEpoch_(block)); } // Markscode.gs
function clearConsolidatedSheetDone_(block, sheetName) { PropertiesService.getScriptProperties().deleteProperty(consolidatedSheetDoneKey_(block, sheetName)); }

/** Every consolidated-table sheet name for ONE Block, across all 4 families - used by resetConsolidatedTablesBuild(For)Block to clear every per-sheet flag alongside the whole-Block one. */
function allConsolidatedSheetNames_() {
  const names = []
    .concat(Object.values(GRADE_BAND_TABLE_SHEET_NAMES_)) // this file, above
    .concat(Object.values(SUBJECT_AVG_TABLE_SHEET_NAMES_)) // this file, above
    .concat(Object.values(CLASS_STRENGTH_TABLE_SHEET_NAMES_)); // this file, above
  Object.values(GRADE_BAND_CROSS_TABLE_DEFS_).forEach(function (crossDef) { names.push.apply(names, Object.values(crossDef.sheetNames)); }); // this file, above
  return names;
}

/** Clears every per-sheet AND the whole-Block done flag for ONE Block - run this before re-running that Block's build if you want it to start completely from scratch again, rather than resuming. Safe/idempotent to run on a Block that was never built at all. */
function resetConsolidatedTablesBuildForBlock_(block) {
  allConsolidatedSheetNames_().forEach(function (sheetName) { clearConsolidatedSheetDone_(block, sheetName); }); // this file, above
  clearConsolidatedTablesBuildDoneForBlock_(block); // this file, below
  Logger.log('Consolidated tables build: Block "' + block + '" flags cleared - next run starts that Block completely from scratch.');
}

// 2026-09-17, revised: no separate "mark dirty" call/function needed on the
// marks-save path at all (an earlier version of this added one here, calling
// resetConsolidatedTablesBuildForBlock_ - 16 PropertiesService round trips,
// ~1.6-6.4 SECONDS added to every marks save at this project's own measured
// ~100-400ms/call - rejected once actually costed out). isConsolidatedSheetDone_/
// isConsolidatedTablesBuildDoneForBlock_ (above) now compare against
// blockMarksEpoch_ (Markscode.gs) instead of a plain '1' flag, and
// saveMarksGrid was ALREADY bumping that epoch on every save for its own
// unrelated cache-invalidation reasons - so a Block goes stale here for
// FREE the instant marks change, with nothing new to call from the save
// path. The only remaining requirement is that buildAllConsolidatedTablesAutoResume's
// trigger (below) is installed at least once - startConsolidatedTablesBuild(),
// run manually from the editor, same as any other first-time setup step.

/**
 * Runs `appendRowsFn` for both Block scope (ungrouped) and Cluster scope
 * (one Cluster per group) across every Class with data, writing each
 * scope's result to its own sheet - the shared "loop Classes x [Block,
 * every Cluster], compute, write, mark done" skeleton every one of the 4
 * families below uses, just with a different per-(Subject,Exam) row
 * builder (appendGradeBandRows_/appendSubjectAvgRows_/etc., above) and
 * header set.
 */
function buildConsolidatedTableFamily_(ctx, block, familyTag, sheetNames, headerCols, groupedHeaderCols, appendRowsFn) {
  ['block', 'cluster'].forEach(function (mode) {
    const sheetName = sheetNames[mode];
    if (isConsolidatedSheetDone_(block, sheetName)) { Logger.log('[' + familyTag + '] Block "' + block + '" - "' + sheetName + '" already done - skipping (resuming a partial run).'); return; } // this file, above
    checkConsolidatedBuildBudget_(); // this file, above

    const grouped = mode === 'cluster';
    const groups = grouped ? ctx.codesByCluster : { '': ctx.codes };
    const groupNames = Object.keys(groups).sort();
    const rows = [];
    ctx.classesWithData.forEach(function (c) {
      const classLabel = gradeBandTableClassLabel_(c); // this file, above
      groupNames.forEach(function (groupName) {
        const result = computeSubjectAverageCellsForSchoolsMemo_(groups[groupName], c); // this file, above
        appendRowsFn(rows, result, ctx.examNameById, classLabel, grouped ? groupName : null);
      });
    });

    const headers = grouped ? groupedHeaderCols : headerCols;
    writeConsolidatedValueSheet_(ctx.spreadsheet, sheetName, headers, rows); // this file, above
    markConsolidatedSheetDone_(block, sheetName); // this file, above
    Logger.log('[' + familyTag + '] Block "' + block + '" - "' + sheetName + '" rebuilt (' + rows.length + ' row(s), ' + ctx.classesWithData.length + ' Class(es)' + (grouped ? ', ' + groupNames.length + ' Cluster(s)' : '') + ').');
  });
}

/** Run this ONCE per Block from the editor to (re)build the GradeBandByBlock/ByCluster sheets - safe/idempotent to re-run any time (each sheet is fully deleted and rewritten from scratch every run). Re-running is only ever needed when a Class GAINS OR LOSES its Marks_Class<N> sheet entirely - a new Subject/Exam within an already-included Class is picked up automatically the next time this runs, since computeSubjectAverageCellsForSchools_ (this file, above) discovers both live from the raw Marks data, same as the live/rollup report path. */
function buildGradeBandConsolidatedTablesForBlock_(block) {
  const ctx = consolidatedTablesBlockContext_(block); // this file, above
  if (!ctx) { Logger.log('[GRADE BAND TABLES] Block "' + block + '" - no Schools or no Marks data - nothing to do.'); return; }
  deleteStaleSchoolSheet_(ctx.spreadsheet, GRADE_BAND_TABLE_SHEET_NAMES_.school); // this file, above

  const headerCols = ['Class', 'Subject', 'Exam Name', 'Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)', 'Total Students'];
  buildConsolidatedTableFamily_(ctx, block, 'GRADE BAND TABLES', GRADE_BAND_TABLE_SHEET_NAMES_, headerCols, ['Cluster'].concat(headerCols), appendGradeBandRows_); // this file, above
}

/** Run this ONCE per Block from the editor to (re)build the SubjectAvgByBlock/ByCluster sheets - see buildGradeBandConsolidatedTablesForBlock_'s own comment, above, for the rebuild-cadence convention. */
function buildSubjectAvgConsolidatedTablesForBlock_(block) {
  const ctx = consolidatedTablesBlockContext_(block); // this file, above
  if (!ctx) { Logger.log('[SUBJECT AVG TABLES] Block "' + block + '" - no Schools or no Marks data - nothing to do.'); return; }
  deleteStaleSchoolSheet_(ctx.spreadsheet, SUBJECT_AVG_TABLE_SHEET_NAMES_.school); // this file, above

  const headerCols = ['Class', 'Subject', 'Exam Name', 'Sum Marks', 'Count', 'Max Marks'];
  buildConsolidatedTableFamily_(ctx, block, 'SUBJECT AVG TABLES', SUBJECT_AVG_TABLE_SHEET_NAMES_, headerCols, ['Cluster'].concat(headerCols), appendSubjectAvgRows_); // this file, above
}

/** Run this ONCE per Block from the editor to (re)build all FOUR GradeBandCategoryBy* / GradeBandGenderBy* sheets - see buildGradeBandConsolidatedTablesForBlock_'s own comment, above, for the rebuild-cadence convention. */
function buildGradeBandCrossConsolidatedTablesForBlock_(block) {
  const ctx = consolidatedTablesBlockContext_(block); // this file, above
  if (!ctx) { Logger.log('[GRADE BAND CROSS TABLES] Block "' + block + '" - no Schools or no Marks data - nothing to do.'); return; }

  Object.keys(GRADE_BAND_CROSS_TABLE_DEFS_).forEach(function (crossKey) { // this file, above
    const crossDef = GRADE_BAND_CROSS_TABLE_DEFS_[crossKey];
    deleteStaleSchoolSheet_(ctx.spreadsheet, crossDef.sheetNames.school); // this file, above
    const crossFieldName = crossKey === 'category' ? 'bandCountsByCategory' : 'bandCountsByGender'; // matches blankFullCell_/mergeFullCellInto_'s own field names, below
    const headerCols = ['Class', crossDef.crossColLabel, 'Subject', 'Exam Name', 'Below Basic (0-40%)', 'Basic (40-60%)', 'Proficient (60-80%)', 'Advanced (80-100%)', 'Total Students'];
    buildConsolidatedTableFamily_(ctx, block, 'GRADE BAND CROSS TABLES', crossDef.sheetNames, headerCols, ['Cluster'].concat(headerCols), function (rows, result, examNameById, classLabel, groupNameOrNull) {
      appendGradeBandCrossRows_(rows, result, examNameById, classLabel, groupNameOrNull, crossFieldName); // this file, above
    });
  });
}

/** Run this ONCE per Block from the editor to (re)build the ClassStrengthByBlock/ByCluster sheets - see buildGradeBandConsolidatedTablesForBlock_'s own comment, above, for the rebuild-cadence convention. */
function buildClassStrengthConsolidatedTablesForBlock_(block) {
  const ctx = consolidatedTablesBlockContext_(block); // this file, above
  if (!ctx) { Logger.log('[CLASS STRENGTH TABLES] Block "' + block + '" - no Schools or no Marks data - nothing to do.'); return; }
  deleteStaleSchoolSheet_(ctx.spreadsheet, CLASS_STRENGTH_TABLE_SHEET_NAMES_.school); // this file, above

  const headerCols = ['Class', 'Exam Name', 'Appeared'];
  buildConsolidatedTableFamily_(ctx, block, 'CLASS STRENGTH TABLES', CLASS_STRENGTH_TABLE_SHEET_NAMES_, headerCols, ['Cluster'].concat(headerCols), appendClassStrengthRows_); // this file, above
}



/**
 * 2026-09-15 correction: a single function looping over all 15 Blocks x 4
 * table families (buildAllConsolidatedTablesAllBlocks, briefly here) timed
 * out live, repeatedly - each SpreadsheetApp call (opening a Block's own
 * spreadsheet via getDataSpreadsheetForSchool_, sheet.clear(), setFormula
 * per Class column-block) has real per-call latency, and multiplied across
 * 15 Blocks x 4 families x several sheets x ~14 Classes each, that adds up
 * to far more than "just writing formula text" - the wrong assumption
 * behind that first version. Removed in favor of buildAllConsolidatedTablesForBlock_
 * below (ONE Block, all 4 families - already proven fast, since every
 * per-Block/per-family wrapper above already ran fine individually) plus
 * one zero-argument wrapper per Block, so a full rollout is 15 short runs
 * (one per Block) instead of one run guaranteed to exceed Apps Script's
 * execution time limit, or the original 60 (15 Blocks x 4 families).
 */
function buildAllConsolidatedTablesForBlock_(block) {
  buildGradeBandConsolidatedTablesForBlock_(block); // this file, above
  buildSubjectAvgConsolidatedTablesForBlock_(block); // this file, above
  buildGradeBandCrossConsolidatedTablesForBlock_(block); // this file, above
  buildClassStrengthConsolidatedTablesForBlock_(block); // this file, above
  Logger.log('[ALL CONSOLIDATED TABLES] Block "' + block + '" - all 4 table families done.');
}

/**
 * ============================================================
 * CONSOLIDATED TABLES - SELF-HEALING, AUTO-RESUMING BUILD (2026-09-15,
 * made ONGOING/dynamic 2026-09-17)
 * ============================================================
 * Originally "click all 15 buildAllConsolidatedTables<Block>() wrappers by
 * hand" replaced with ONE click (startConsolidatedTablesBuild()) that then
 * finished itself automatically - same time-driven-trigger, per-Block
 * "done" flag, voluntary-time-budget-before-Apps-Script's-own-~6-minute-
 * hard-kill pattern already proven by backfillAllDistrictRollupsAutoResume/
 * backfillAllRichRollupsAutoResume/backfillAllMarksRollupsAutoResume above
 * - see backfillAllMarksRollupsAutoResume's own header comment for the
 * full "why a trigger, why a lock, why voluntary vs. the platform's hard
 * kill" reasoning, all of which applies identically here.
 *
 * 2026-09-17: promoted from a one-time rollout to an ALWAYS-RUNNING
 * self-heal loop - isConsolidatedSheetDone_/isConsolidatedTablesBuildDoneForBlock_
 * (above) now compare their stored "last built at" value against
 * blockMarksEpoch_ (Markscode.gs) instead of a plain '1' flag, so a Block
 * that saveMarksGrid's PRE-EXISTING bumpBlockMarksEpoch_ call touches goes
 * stale automatically, with no new call needed on the save path itself
 * (an earlier version of this added one - costed out at 1.6-6.4 SECONDS
 * added per marks save once actually measured against this project's own
 * ~100-400ms/PropertiesService-call figure - and was removed); buildAllConsolidatedTablesAutoResume
 * (below) no longer removes its own trigger once every Block is done, so
 * it just idles at CONSOLIDATED_TABLES_BUILD_INTERVAL_MINUTES_ and picks
 * newly-dirtied Blocks back up on its own. Root cause this fixes: these
 * tables used to only ever update when a human remembered to re-run a
 * only ever update when a human remembered to re-run a builder function by
 * hand, which is exactly how a live CHOWARI comparison came back 428/428
 * mismatched (SchoolOverviewTest, 2026-09-17) against marks entered after
 * the last manual rebuild. Manual startConsolidatedTablesBuild()/
 * stopConsolidatedTablesBuild()/resetConsolidatedTablesBuild() (below)
 * still exist for first-time setup and as an override, but nothing needs
 * to call them for day-to-day freshness any more.
 *
 * Resumability granularity is per-BLOCK, not per-School/per-Class (unlike
 * the rollup backfills above, which loop over Schools WITHIN a Block) -
 * every per-Block/per-family wrapper has already run fine on its own even
 * for CHAMBA (the Block that originally timed out here before the
 * computed-values rewrite, above, made a firing take seconds rather than
 * minutes) - so treating one whole Block as the atomic unit of work, same
 * as the OUTER loop of every rollup backfill above, is enough; no inner
 * per-School progress index is needed.
 */
const CONSOLIDATED_TABLES_BUILD_DONE_PROP_PREFIX_ = 'CONSOLIDATED_TABLES_BUILD_DONE_';
const CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_ = 'buildAllConsolidatedTablesAutoResume';
const CONSOLIDATED_TABLES_BUILD_INTERVAL_MINUTES_ = 10; // ScriptApp.timeBased().everyMinutes() only accepts 1/5/10/15/30. Was briefly 5 during the old formula-based approach, when firings could take several minutes each; back to 10 now that the computed-values rewrite (2026-09-16) makes a firing take seconds, not minutes - little benefit to checking more often. tryAcquirePropertyLock_ still makes an overlapping firing a harmless no-op either way (see buildAllConsolidatedTablesAutoResume, below).
const CONSOLIDATED_TABLES_BUILD_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // same voluntary-stop-before-the-~6-minute-hard-kill convention as every rollup backfill above

// Same epoch-based "done" semantics as isConsolidatedSheetDone_/
// markConsolidatedSheetDone_ above, and for the same reason: comparing
// against blockMarksEpoch_ (Markscode.gs) - which saveMarksGrid was ALREADY
// bumping on every save, long before this - makes a Block automatically
// stale after a save with zero extra PropertiesService calls on that save
// path.
function consolidatedTablesBuildDoneKey_(block) { return CONSOLIDATED_TABLES_BUILD_DONE_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function isConsolidatedTablesBuildDoneForBlock_(block) {
  const stored = PropertiesService.getScriptProperties().getProperty(consolidatedTablesBuildDoneKey_(block));
  return !!stored && stored === blockMarksEpoch_(block); // Markscode.gs
}
function markConsolidatedTablesBuildDoneForBlock_(block) { PropertiesService.getScriptProperties().setProperty(consolidatedTablesBuildDoneKey_(block), blockMarksEpoch_(block)); } // Markscode.gs
function clearConsolidatedTablesBuildDoneForBlock_(block) { PropertiesService.getScriptProperties().deleteProperty(consolidatedTablesBuildDoneKey_(block)); }

function ensureConsolidatedTablesBuildTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_).timeBased().everyMinutes(CONSOLIDATED_TABLES_BUILD_INTERVAL_MINUTES_).create();
}
function removeConsolidatedTablesBuildTrigger_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === CONSOLIDATED_TABLES_BUILD_TRIGGER_FN_) ScriptApp.deleteTrigger(t);
  });
}

/**
 * Run this ONCE from the editor for first-time setup: builds all 4
 * consolidated table families for every Block, fully automatically (via a
 * time-driven trigger) - no need to click through 15 Blocks by hand. Not
 * needed for day-to-day freshness any more (2026-09-17) - saveMarksGrid
 * (Markscode.gs) now dirties a Block's tables itself on every marks save,
 * and the same trigger this installs keeps idling forever, picking those
 * back up on its own (see the section header comment, above). Already-done
 * Blocks are skipped on a re-run - use resetConsolidatedTablesBuild() first
 * if you want a full rebuild (e.g. after a Class gains/loses its Marks
 * sheet entirely - see buildGradeBandConsolidatedTablesForBlock_'s own
 * comment for why that's the only time a FULL rebuild, as opposed to the
 * automatic per-Block one, is ever needed).
 */
function startConsolidatedTablesBuild() {
  ensureConsolidatedTablesBuildTrigger_();
  buildAllConsolidatedTablesAutoResume();
}

/** Manual override: removes the trigger, stopping BOTH an in-progress initial rollout AND the ongoing self-heal loop that otherwise auto-rebuilds a Block after every marks save (markConsolidatedTablesDirtyForBlock_, above) - run this from the editor if you need to pause it for some reason. Already-built Blocks are unaffected. markConsolidatedTablesDirtyForBlock_ re-installs the trigger the very next time ANY Block's marks are saved, same as startConsolidatedTablesBuild() does manually - this is a pause, not a permanent opt-out. */
function stopConsolidatedTablesBuild() {
  removeConsolidatedTablesBuildTrigger_();
  Logger.log('Consolidated tables build trigger removed.');
}

/** Clears every Block's "done" flag so the NEXT startConsolidatedTablesBuild() run rebuilds every table from scratch - run this before re-running after a Class gains/loses its Marks sheet entirely. Each sheet is still fully cleared and rewritten in place as its Block is redone (same as every buildXConsolidatedTablesForBlock_ above), so this never leaves stale/duplicate columns behind. */
function resetConsolidatedTablesBuild() {
  DUMMY_MARKS_BLOCKS_.forEach(function (block) { resetConsolidatedTablesBuildForBlock_(block); }); // GenerateDummyMarks.gs; this file, above - clears both the per-sheet AND whole-Block flags
  Logger.log('Consolidated tables build flags cleared for all Blocks - run startConsolidatedTablesBuild() to rebuild.');
}

/**
 * The trigger's own entry point - also safe to run manually. Does as much
 * work as fits in one execution's time budget across all 15 Blocks, then
 * reschedules itself if anything is left, or removes itself once every
 * Block is confirmed done. Uses tryAcquirePropertyLock_ (Utilities.gs),
 * not LockService.getScriptLock() - see backfillAllMarksRollupsAutoResume's
 * own comment above for why (a live "received this message in exam data
 * entry screen" incident traced to LockService blocking unrelated
 * concurrent requests on the SAME script project).
 */
function buildAllConsolidatedTablesAutoResume() {
  ensureConsolidatedTablesBuildTrigger_();
  const lockKey = 'CONSOLIDATED_TABLES_BUILD_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, CONSOLIDATED_TABLES_BUILD_TIME_BUDGET_MS_ + 60000)) { // Utilities.gs - stale threshold comfortably above this function's own time budget, well under its 10-minute trigger interval
    Logger.log('Consolidated tables build: another run is already in progress - skipping this firing.');
    return;
  }
  const startTime = Date.now();
  consolidatedBuildDeadlineMs_ = startTime + CONSOLIDATED_TABLES_BUILD_TIME_BUDGET_MS_; // this file, above - read by checkConsolidatedBuildBudget_ before EVERY sheet, not just between Blocks
  try {
    let budgetExceededMidBlock = false;
    for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.gs - single source of truth for the 15 Block names
      const block = DUMMY_MARKS_BLOCKS_[i];
      if (isConsolidatedTablesBuildDoneForBlock_(block)) continue;
      if (Date.now() - startTime > CONSOLIDATED_TABLES_BUILD_TIME_BUDGET_MS_) {
        Logger.log('Consolidated tables build: time budget reached before starting Block "' + block + '" - will resume next firing.');
        break;
      }
      // 2026-09-15 fix - live on CHOWARI: an UNCAUGHT exception here (e.g.
      // "Service Spreadsheets failed while accessing document..." - a
      // transient Google-side hiccup, not a voluntary time-budget stop)
      // used to abort this whole function immediately, which meant every
      // Block AFTER the failing one (alphabetically) never even got
      // attempted THIS firing OR any later one, forever, even though they
      // have nothing to do with that failure. Catching per-Block instead:
      // log it, leave this Block NOT marked done (so it's retried next
      // firing - self-heals if the failure was transient), and keep going
      // so every OTHER Block still makes progress this same firing.
      //
      // 2026-09-16 addition: a budget-exceeded signal (checkConsolidatedBuildBudget_,
      // above) is NOT treated like a transient per-Block failure - it means
      // there's NO time left at all this firing, so trying yet another
      // Block would just repeat the exact "Exceeded maximum execution
      // time" hard kill (which skips this function's own lock-release
      // finally below) this whole mechanism exists to avoid. STOP the
      // loop entirely instead of continuing to the next Block.
      try {
        buildAllConsolidatedTablesForBlock_(block); // this file, above
        markConsolidatedTablesBuildDoneForBlock_(block);
      } catch (e) {
        if (e.message === CONSOLIDATED_BUILD_BUDGET_EXCEEDED_MSG_) { // this file, above
          Logger.log('Consolidated tables build: time budget reached mid-Block "' + block + '" - stopping this firing, will resume next firing.');
          budgetExceededMidBlock = true;
          break;
        }
        Logger.log('Consolidated tables build: Block "' + block + '" FAILED this firing (' + e.message + ') - left un-done, will retry next firing. Continuing with the next Block.');
      }
    }
    if (!budgetExceededMidBlock && DUMMY_MARKS_BLOCKS_.every(isConsolidatedTablesBuildDoneForBlock_)) {
      // 2026-09-17: the trigger used to be removed here once every Block
      // was done - fine for the original "one-time rollout" use case, but
      // markConsolidatedTablesDirtyForBlock_ (above) now un-marks a Block
      // "done" any time its marks change, specifically so this keeps firing
      // and picking that back up automatically. Removing the trigger here
      // would silently turn the tables back into a "goes stale until
      // someone remembers to click a builder function" snapshot - exactly
      // what this was built to stop. stopConsolidatedTablesBuild() (below)
      // remains the manual override if this ever needs to be paused.
      Logger.log('Consolidated tables build: every Block up to date - idling until a marks save marks one dirty again.');
    } else {
      Logger.log('Consolidated tables build: more work remains - will fire again in ' + CONSOLIDATED_TABLES_BUILD_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    consolidatedBuildDeadlineMs_ = null; // this file, above - a manual per-Block call right after this must NOT inherit a stale deadline
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}


/**
 * PUBLIC (google.script.run) endpoint - "School vs Block vs District"
 * benchmark chart (Reports.html). Every value comes from the pre-computed
 * DistrictAverageRollup sheet above - never a live scan (a true
 * district-wide live scan across ~1,800 Schools would revive the exact
 * slowness this whole session has been fixing). Visible to every role
 * that can view this School at all, including Teacher/Principal
 * (deliberately NOT restricted like getSchoolComparisonReport - this only
 * ever surfaces an aggregate percentage per level, never another
 * individual School's identity or ranking).
 *
 * Returns { classes: [{ classNum, subjects: [subjectName,...], bySubject:
 * {subjectName: {stream: {schoolPct, blockPct, districtPct}}} }, ...]
 * (sorted by classSortValue_, PP3/PP2/PP1 first, then 1-12), schoolName,
 * blockName }. `stream` is '' for every Class outside
 * DISTRICT_ROLLUP_STREAM_SPLIT_CLASSES_ (Reports.html renders those as one
 * plain chart); for Classes 11-12 it's whichever actual Stream values this
 * School has data for (Arts/Science/Commerce, plus '' for any student not
 * yet assigned one) - Reports.html renders one chart per Stream found.
 * Any of the three percentages is null if that level's backfill hasn't
 * reached it yet.
 */
/**
 * Extended 2026-09-13 for "All" consolidation - schoolCode became
 * schoolCodes (array). Sums the same pre-computed 'school'-level
 * DistrictAverageRollup rows across EVERY target School directly (no live
 * marks scan needed for this specific chart - the rollup already carries
 * exactly the sumMarks/sumMaxMarks this needs, per School), which is
 * naturally identical to the original single-School lookup when only one
 * School is targeted - same code path either way, no separate branch. The
 * middle ("Block") series only makes sense when every target School shares
 * ONE Block (Cluster-level or Block-level pooling always does; a District-
 * wide "All" spanning multiple Blocks does not, so it's simply omitted -
 * schoolBlockDistrictLegendHtml_/drawOneSchoolBlockDistrictChart_,
 * Reports.html, already treat an all-null series as invisible/absent).
 */
function getSchoolBlockDistrictBenchmark(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const pooled = targetCodes.length > 1;
  const metas = targetCodes.map(code => getSchoolMeta_(code)); // Markscode.gs
  const distinctBlocks = Array.from(new Set(metas.map(m => m.block).filter(Boolean))).sort();
  const singleBlock = distinctBlocks.length === 1 ? distinctBlocks[0] : null;

  // shortHash_ (2026-09-13 fix, "Argument too large: key" reported live) -
  // see getGradeBandsStreamSplitForClasses's own matching comment above.
  // No Block-epoch tag needed here specifically - this endpoint's real data
  // (getDistrictRollupData_) already keys its OWN cache on districtRollupEpoch_
  // internally, independent of this outer report-result cache.
  const cacheKeyParts = pooled ? ['districtBenchmarkPooled', shortHash_(targetCodes.slice().sort().join(','))] : ['districtBenchmark', targetCodes[0]]; // this file, above
  return getCachedReportResult_(cacheKeyParts, singleBlock || '', function () {
    const data = getDistrictRollupData_(); // this file, above

    // Union every target School's own 'school'-level rows to find which
    // (Class, Subject, Stream) combos exist anywhere in the pooled scope,
    // summing sumMarks/sumMaxMarks directly for the pooled percentage - the
    // key ITSELF already encodes Class/Subject/Stream, but each entry also
    // carries them directly (see getDistrictRollupData_) so there's no need
    // to re-parse the key string (Subject Names can contain underscores,
    // e.g. "Art / Drawing", which would make splitting the raw key
    // ambiguous).
    const byClass = {};
    const pooledSums = {}; // "classNum|subj|stream" -> {sumMarks, sumMaxMarks}
    targetCodes.forEach(function (code) {
      const prefix = 'school_' + code + '_';
      Object.keys(data).forEach(function (k) {
        if (k.indexOf(prefix) !== 0) return;
        const entry = data[k];
        if (!byClass[entry.classNum]) byClass[entry.classNum] = {};
        if (!byClass[entry.classNum][entry.subject]) byClass[entry.classNum][entry.subject] = {};
        byClass[entry.classNum][entry.subject][entry.stream] = true; // just records that this (Subject, Stream) combo exists
        const sk = entry.classNum + '|' + entry.subject + '|' + entry.stream;
        if (!pooledSums[sk]) pooledSums[sk] = { sumMarks: 0, sumMaxMarks: 0 };
        pooledSums[sk].sumMarks += entry.sumMarks;
        pooledSums[sk].sumMaxMarks += entry.sumMaxMarks;
      });
    });

    function pctFor(level, keyPart, classNum, subj, stream) {
      const cell = data[districtRollupKey_(level, keyPart, classNum, subj, stream)]; // this file, above
      if (!cell || cell.sumMaxMarks <= 0) return null;
      return Math.round((cell.sumMarks / cell.sumMaxMarks) * 100);
    }
    function pooledPctFor(classNum, subj, stream) {
      const sums = pooledSums[classNum + '|' + subj + '|' + stream];
      if (!sums || sums.sumMaxMarks <= 0) return null;
      return Math.round((sums.sumMarks / sums.sumMaxMarks) * 100);
    }

    const classNums = Object.keys(byClass).sort(function (a, b) { return classSortValue_(a) - classSortValue_(b); }); // Markscode.gs
    const classes = classNums.map(function (classNum) {
      const subjects = Object.keys(byClass[classNum]).sort();
      const bySubject = {};
      subjects.forEach(function (subj) {
        const streams = Object.keys(byClass[classNum][subj]).sort();
        const byStream = {};
        streams.forEach(function (stream) {
          byStream[stream] = {
            schoolPct: pooledPctFor(classNum, subj, stream),
            blockPct: singleBlock ? pctFor('block', singleBlock, classNum, subj, stream) : null,
            districtPct: pctFor('district', DISTRICT_KEY_, classNum, subj, stream)
          };
        });
        bySubject[subj] = byStream;
      });
      return { classNum: classNum, subjects: subjects, bySubject: bySubject };
    });

    return { classes: classes, schoolName: pooled ? null : metas[0].name, blockName: singleBlock || null };
  });
}

/**
 * ONE-TIME, run from the editor (2026-09-10) - re-attempts the 2 specific
 * School+Class combos that hit "[ROLLUP] skipped ... payload too large
 * even chunked" in the logs BEFORE ROLLUP_JSON_CHUNK_COLS_ was raised
 * 8->16 above. The backfill already marked these Schools "done" (it
 * doesn't distinguish a skip from a success), so it won't retry them on
 * its own - this does it directly, once, now that the higher cap should
 * cover both (373,696 and 484,555 chars against the old 360,000 cap, now
 * a 720,000 cap). Logs each School's real name (getSchoolMeta_, Markscode.gs)
 * so it's obvious which Schools these actually are, not just raw codes.
 * Safe to delete once run - it's not needed again after this.
 */
function forceRefreshSkippedRollups() {
  [
    { schoolCode: '2010802403', classNum: '11' },
    { schoolCode: '2010802602', classNum: '12' }
  ].forEach(function (t) {
    const meta = getSchoolMeta_(t.schoolCode); // Markscode.gs
    Logger.log('Refreshing ' + t.schoolCode + ' (' + meta.name + ', Block ' + meta.block + ') Class ' + t.classNum + '...');
    refreshMarksRollupForClass_(t.schoolCode, t.classNum); // this file, above - never throws
    Logger.log('Done - check MarksRollup sheet in that Block\'s spreadsheet, or just re-view this School\'s report, to confirm.');
  });
}

/**
 * ============================================================
 * ONE-TIME BULK ROLLUP BACKFILL (2026-09-09, "I want all 15 Blocks to have
 * rollup data for testing") - populates MarksRollup for every real
 * (School, Class) combination across the whole district, calling the SAME
 * refreshMarksRollupForClass_ the live saveMarksGrid path already uses -
 * no bespoke computation logic. Safe to run against a partially-populated
 * district - a School+Class that already has a rollup just gets
 * overwritten with the same/fresher data.
 *
 * Applies today's lessons directly, learned the hard way on
 * GenerateDummyMarks.js's own auto-resume trigger:
 * - marksSheetRowsMemo_/activeStudentsMemo_ (above/Markscode.gs) already
 *   fix the REAL root cause of that earlier slowness (a full CacheService
 *   round-trip + JSON.parse per School even for an identical, already-
 *   fetched Block+Class), so looping every School in a Block here is now
 *   genuinely cheap on the READ side.
 * - The trigger is scheduled BEFORE any work, every firing, so a timeout
 *   can never strand the mechanism with nothing scheduled (the bug that
 *   broke the dummy generator's very first run).
 * - LockService guard kept - "the lock is automatically released when the
 *   script terminates" per Apps Script's own docs, so it can't get
 *   permanently stuck the way it was briefly (wrongly) assumed to.
 * - Resumability is PER-SCHOOL, not just per-Block, and driven by a
 *   voluntary time budget (ROLLUP_BACKFILL_TIME_BUDGET_MS_) checked
 *   INSIDE the loop, not by waiting for the platform's own hard kill -
 *   this is the one thing the dummy generator did NOT do, and it's what
 *   actually prevents ever getting stuck retrying the same large Block
 *   forever: even a Block too big to finish in one execution always
 *   saves exactly how far it got and resumes from there, rather than
 *   restarting that Block from School #1 every single firing.
 * ============================================================
 */
const ROLLUP_BACKFILL_DONE_PROP_PREFIX_ = 'ROLLUP_BACKFILL_DONE_';
const ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ = 'ROLLUP_BACKFILL_PROGRESS_';
const ROLLUP_BACKFILL_TRIGGER_FN_ = 'backfillAllMarksRollupsAutoResume';
const ROLLUP_BACKFILL_INTERVAL_MINUTES_ = 10;
const ROLLUP_BACKFILL_TIME_BUDGET_MS_ = 4.5 * 60 * 1000; // voluntarily stop well before Apps Script's own ~6-minute hard kill, so progress always saves cleanly

function rollupBackfillDoneKey_(block) { return ROLLUP_BACKFILL_DONE_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function isRollupBackfillDoneForBlock_(block) { return PropertiesService.getScriptProperties().getProperty(rollupBackfillDoneKey_(block)) === '1'; }
function markRollupBackfillDoneForBlock_(block) { PropertiesService.getScriptProperties().setProperty(rollupBackfillDoneKey_(block), '1'); }

function rollupBackfillProgressKey_(block) { return ROLLUP_BACKFILL_PROGRESS_PROP_PREFIX_ + String(block || '').trim().toUpperCase(); }
function getRollupBackfillProgress_(block) { return Number(PropertiesService.getScriptProperties().getProperty(rollupBackfillProgressKey_(block)) || '0'); }
function setRollupBackfillProgress_(block, index) { PropertiesService.getScriptProperties().setProperty(rollupBackfillProgressKey_(block), String(index)); }
function clearRollupBackfillProgress_(block) { PropertiesService.getScriptProperties().deleteProperty(rollupBackfillProgressKey_(block)); }

function ensureRollupBackfillTrigger_() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === ROLLUP_BACKFILL_TRIGGER_FN_);
  if (already) return;
  ScriptApp.newTrigger(ROLLUP_BACKFILL_TRIGGER_FN_).timeBased().everyMinutes(ROLLUP_BACKFILL_INTERVAL_MINUTES_).create();
}
function removeRollupBackfillTrigger_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === ROLLUP_BACKFILL_TRIGGER_FN_) ScriptApp.deleteTrigger(t);
  });
}


/**
 * Backfills one Block's worth of rollups - every real (School, Class)
 * combo actually present in that Block's active roster, resuming from
 * getRollupBackfillProgress_(block) (a School-index into this Block's own
 * school list) rather than always starting over, and voluntarily stopping
 * once startTime is more than ROLLUP_BACKFILL_TIME_BUDGET_MS_ ago. Returns
 * { processed, finishedBlock } - finishedBlock false means the time
 * budget was hit mid-Block; the caller should stop trying further Blocks
 * this same pass too, since there's clearly no time budget left.
 */
function backfillMarksRollupForBlock_(block, startTime) {
  const schoolCodes = schoolCodesInBlocks_([block]); // this file, above
  if (!schoolCodes.length) {
    Logger.log('Rollup backfill: Block "' + block + '" has no Schools - marking done.');
    markRollupBackfillDoneForBlock_(block);
    return { processed: 0, finishedBlock: true };
  }
  const startIndex = getRollupBackfillProgress_(block);
  let processed = 0;
  for (let i = startIndex; i < schoolCodes.length; i++) {
    if (Date.now() - startTime > ROLLUP_BACKFILL_TIME_BUDGET_MS_) {
      setRollupBackfillProgress_(block, i);
      Logger.log('Rollup backfill: Block "' + block + '" - time budget reached at School ' + (i + 1) + '/' + schoolCodes.length + ' - will resume from here next firing.');
      return { processed: processed, finishedBlock: false };
    }
    const schoolCode = schoolCodes[i];
    const roster = getActiveStudentsForSchool_(schoolCode); // Markscode.gs - cached/memoized, cheap after the first School in this Block
    const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_); // Markscode.gs
    classNums.forEach(classNum => { refreshMarksRollupForClass_(schoolCode, classNum); processed++; }); // this file, above - never throws
  }
  markRollupBackfillDoneForBlock_(block);
  clearRollupBackfillProgress_(block);
  Logger.log('Rollup backfill: Block "' + block + '" fully done - ' + processed + ' School(s) x Class(es) refreshed this call (' + schoolCodes.length + ' School(s) total).');
  return { processed: processed, finishedBlock: true };
}

/**
 * The trigger's own entry point - also safe to run manually. Does as much
 * work as fits in one execution's time budget across all 15 Blocks, then
 * reschedules itself if anything is left, or removes itself once every
 * Block is confirmed done.
 */
// Uses tryAcquirePropertyLock_ (Utilities.gs), NOT LockService.getScriptLock()
// (2026-09-10, "received this message in exam data entry screen" - see the
// matching comment on backfillAllDistrictRollupsAutoResume above for the
// full root-cause reasoning - this was the same bug).
function backfillAllMarksRollupsAutoResume() {
  ensureRollupBackfillTrigger_();
  const lockKey = 'MARKS_ROLLUP_BACKFILL_LOCK'; // Utilities.gs tryAcquirePropertyLock_/releasePropertyLock_
  if (!tryAcquirePropertyLock_(lockKey, ROLLUP_BACKFILL_TIME_BUDGET_MS_ + 60000)) { // Utilities.gs - stale threshold comfortably above this function's own time budget, well under its 10-minute trigger interval
    Logger.log('Rollup backfill: another run is already in progress - skipping this firing.');
    return;
  }
  const startTime = Date.now();
  try {
    for (let i = 0; i < DUMMY_MARKS_BLOCKS_.length; i++) { // GenerateDummyMarks.gs - single source of truth for the 15 Block names
      const block = DUMMY_MARKS_BLOCKS_[i];
      if (isRollupBackfillDoneForBlock_(block)) continue;
      if (Date.now() - startTime > ROLLUP_BACKFILL_TIME_BUDGET_MS_) {
        Logger.log('Rollup backfill: time budget reached before starting Block "' + block + '" - will resume next firing.');
        break;
      }
      const result = backfillMarksRollupForBlock_(block, startTime);
      if (!result.finishedBlock) break; // this Block itself hit the time budget - no point trying the next one this pass
    }
    if (DUMMY_MARKS_BLOCKS_.every(isRollupBackfillDoneForBlock_)) {
      removeRollupBackfillTrigger_();
      Logger.log('Rollup backfill: every Block done - COMPLETE. Trigger removed.');
    } else {
      Logger.log('Rollup backfill: more work remains - will fire again in ' + ROLLUP_BACKFILL_INTERVAL_MINUTES_ + ' minute(s).');
    }
  } finally {
    releasePropertyLock_(lockKey); // Utilities.gs
  }
}

function mergeSumCountGroup_(target, source) {
  Object.keys(source).forEach(k => {
    if (!target[k]) target[k] = { sumMarks: 0, count: 0 };
    target[k].sumMarks += source[k].sumMarks;
    target[k].count += source[k].count;
  });
}

function mergeJointSumCountGroup_(target, source) {
  Object.keys(source).forEach(k1 => {
    if (!target[k1]) target[k1] = {};
    Object.keys(source[k1]).forEach(k2 => {
      if (!target[k1][k2]) target[k1][k2] = { sumMarks: 0, count: 0 };
      target[k1][k2].sumMarks += source[k1][k2].sumMarks;
      target[k1][k2].count += source[k1][k2].count;
    });
  });
}

function mergeCountMap_(target, source) {
  Object.keys(source).forEach(k => { target[k] = (target[k] || 0) + source[k]; });
}

/**
 * Like mergeCountMap_ above, but for a TWO-LEVEL count map (e.g.
 * bandCountsByCategory: {category: {band: count}}) - merges each inner
 * flat map with mergeCountMap_ instead of adding the inner object itself
 * as if it were a number. Fix: mergeFullCellInto_/mergeCountedCellInto_
 * below were both calling plain mergeCountMap_ directly on
 * bandCountsByCategory/bandCountsByGender, which silently corrupted those
 * two fields (`(target[k]||0) + {nested object}` coerces the object to a
 * string via JS's `+`) whenever a merge actually combined two non-empty
 * groups - i.e. any pooled request spanning more than one Section/School/
 * Block.
 */
function mergeNestedCountMap_(target, source) {
  Object.keys(source).forEach(k1 => {
    if (!target[k1]) target[k1] = {};
    mergeCountMap_(target[k1], source[k1]);
  });
}

/** Pools a computeSubjectAverageCellsForClass_-shaped {section: cell} map across every Section into ONE cell matching getSchoolOverviewAcrossExams's own (Section-less) cell shape - see the comment block above. */
function poolSectionCellsForOverviewCell_(sectionCells) {
  const bandCounts = {};
  GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; });
  const histBuckets = {};
  PCT_HISTOGRAM_BUCKETS_.forEach(b => { histBuckets[b.key] = 0; });
  const pooled = { bandCounts: bandCounts, lowPerformers: [], topPerformers: [], maxMarks: 0, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: histBuckets, passCount: 0, failCount: 0 };
  Object.keys(sectionCells).forEach(section => {
    const c = sectionCells[section];
    pooled.maxMarks = c.maxMarks; // same Subject -> same Maximum Marks regardless of Section
    pooled.overall.sumMarks += c.overall.sumMarks; pooled.overall.count += c.overall.count;
    mergeSumCountGroup_(pooled.byCategory, c.byCategory);
    mergeSumCountGroup_(pooled.byGender, c.byGender);
    mergeJointSumCountGroup_(pooled.byCategoryGender, c.byCategoryGender);
    mergeCountMap_(pooled.bandCounts, c.bandCounts);
    mergeCountMap_(pooled.histBuckets, c.histBuckets);
    pooled.passCount += c.passCount; pooled.failCount += c.failCount;
    pooled.lowPerformers = pooled.lowPerformers.concat(c.lowPerformers);
    pooled.topPerformers = pooled.topPerformers.concat(c.topPerformers);
  });
  return pooled;
}

/**
 * Merges ONE computeStreamSplitFullCellsForClass_-shaped cell's sums
 * directly into target (already a same-shaped cell) using the three merge
 * helpers just above (2026-09-13, getStreamSplitCellsForClasses pooling
 * multiple Schools for an "All" selection) - same fields as
 * poolSectionCellsForOverviewCell_ above plus bandCountsByCategory/
 * bandCountsByGender, which that older function predates. maxMarks is
 * assumed identical across every School for the same (Subject, Exam,
 * Stream) - taken from whichever cell is merged in first.
 */
function mergeFullCellInto_(target, source) {
  if (!target.maxMarks) target.maxMarks = source.maxMarks;
  target.overall.sumMarks += source.overall.sumMarks;
  target.overall.count += source.overall.count;
  mergeSumCountGroup_(target.byCategory, source.byCategory);
  mergeSumCountGroup_(target.byGender, source.byGender);
  mergeJointSumCountGroup_(target.byCategoryGender, source.byCategoryGender);
  mergeCountMap_(target.histBuckets, source.histBuckets);
  mergeCountMap_(target.bandCounts, source.bandCounts);
  mergeNestedCountMap_(target.bandCountsByCategory, source.bandCountsByCategory);
  mergeNestedCountMap_(target.bandCountsByGender, source.bandCountsByGender);
  target.lowPerformers = target.lowPerformers.concat(source.lowPerformers);
  target.topPerformers = target.topPerformers.concat(source.topPerformers);
  target.passCount += source.passCount;
  target.failCount += source.failCount;
}

/** Blank cell of the same shape mergeFullCellInto_ merges into - see that function/computeStreamSplitFullCellsForClass_'s own cell shape. */
function blankFullCell_() {
  return { maxMarks: 0, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: {}, bandCounts: {}, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformers: [], topPerformers: [], passCount: 0, failCount: 0 };
}

/**
 * Shallow copy of a mergeFullCellInto_-shaped cell (real lowPerformers/
 * topPerformers arrays) with those two fields replaced by their own COUNT
 * (2026-09-13, DistrictRichRollup) - a Block/District-level rollup row
 * never retains individual students, only how many crossed the threshold,
 * since it's only ever consulted for an already-pooled (>1 School)
 * request that already shows performerCountsTableHtml_'s counts-only table
 * rather than named students (Reports.html). Applied once, right when a
 * School's own freshly-computed cell is about to be merged into a
 * Block-level accumulator - everything downstream of that point (the
 * accumulator itself, the sheet, District-level totals) stays in this
 * SAME counted shape, merged with mergeCountedCellInto_ below, never
 * mergeFullCellInto_ above (which would crash on a missing .lowPerformers
 * array to .concat).
 */
function stripNameListsToCounts_(cell) {
  const copy = {};
  Object.keys(cell).forEach(function (k) { copy[k] = cell[k]; });
  copy.lowPerformerCount = (cell.lowPerformers || []).length;
  copy.topPerformerCount = (cell.topPerformers || []).length;
  delete copy.lowPerformers;
  delete copy.topPerformers;
  return copy;
}

/** Merges a stripNameListsToCounts_-shaped cell (lowPerformerCount/topPerformerCount, not arrays) into target of the SAME shape - adds counts instead of concatenating arrays. Companion to mergeFullCellInto_ above, which is for raw (not yet stripped) cells only - never mix the two: a rollup row is always in this counted shape from the moment it's first written. */
function mergeCountedCellInto_(target, source) {
  if (!target.maxMarks) target.maxMarks = source.maxMarks;
  target.overall.sumMarks += source.overall.sumMarks;
  target.overall.count += source.overall.count;
  mergeSumCountGroup_(target.byCategory, source.byCategory);
  mergeSumCountGroup_(target.byGender, source.byGender);
  mergeJointSumCountGroup_(target.byCategoryGender, source.byCategoryGender);
  mergeCountMap_(target.histBuckets, source.histBuckets);
  mergeCountMap_(target.bandCounts, source.bandCounts);
  mergeNestedCountMap_(target.bandCountsByCategory, source.bandCountsByCategory);
  mergeNestedCountMap_(target.bandCountsByGender, source.bandCountsByGender);
  target.lowPerformerCount = (target.lowPerformerCount || 0) + (source.lowPerformerCount || 0);
  target.topPerformerCount = (target.topPerformerCount || 0) + (source.topPerformerCount || 0);
  target.passCount += source.passCount;
  target.failCount += source.failCount;
}

/** Blank cell of the same shape mergeCountedCellInto_ merges into - see that function's own comment. */
function blankCountedCell_() {
  return { maxMarks: 0, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: {}, bandCounts: {}, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformerCount: 0, topPerformerCount: 0, passCount: 0, failCount: 0 };
}

/**
 * Resolves the ONE Subjects-sheet row that actually applies to `student`
 * out of `subjectsFlat` (raw output of getSubjectsForClassExam_/
 * filterSubjectsForExam_, Markscode.gs - which can carry the SAME Subject
 * Name more than once, once per Stream, see subjectStreamMatches_'s own
 * comment, Markscode.gs). Every consumer that reads a Marks sheet ONE
 * student-row at a time MUST go through this instead of iterating the flat
 * list directly, or a student gets counted once per Stream-duplicate of
 * every Subject Name they take (2026-09-12 - found live: EVERY Class 11/12
 * Subject is now Stream-duplicated, 2 or 3 rows apiece, so several
 * functions written before Stream-duplication became the norm for every
 * Subject were silently double/triple-counting sums, counts, and Max Marks
 * totals for every Class 11/12 Subject - the core rollup this file builds/
 * persists for School Overview and Subject-wise Average Marks
 * (computeSubjectAverageCellsForClass_ below), Compare Marks' per-student
 * Total/%/Rank (getComparisonAcrossExams above), and School Comparison's
 * per-Subject averages (getSchoolComparisonAcrossBlock below) - only the
 * dedicated Stream-split functions built alongside the Stream-split charts
 * this session (computeStreamSplitGradeBandsForClass_,
 * computeStreamSplitFullCellsForClass_, and their sibling above) already
 * did this correctly).
 *
 * Groups by Name once (cheap - same flat list every call for a given
 * Class+Exam), then for each Name picks the Stream-matching row
 * (subjectStreamMatches_, Markscode.gs) - called for EVERY Name regardless
 * of how many candidates it has (2026-09-12 fix - never shortcut to the
 * lone candidate just because there's only one: it can still be Stream-
 * scoped, e.g. "Biology" with only a Science row and no Arts/Commerce
 * version at all; subjectStreamMatches_ itself already returns true for a
 * genuinely blank-Stream row, so calling it unconditionally is never wrong
 * and is exactly what a single Stream-scoped candidate needs - skipping it
 * let a blank cell for a Subject this student never takes attach a
 * Max-Marks-bearing cell to them anyway, via numericMarksForAverage_'s
 * "blank counts as 0" rule). A Name with candidates but NONE matching this
 * student's Stream is dropped silently (same "not applicable to this
 * student" outcome as computeStreamSplitFullCellsForClass_'s own
 * `if (!match) return;`) - `student` can be a real roster row or just
 * `{ stream: '...' }`, since subjectStreamMatches_ only ever reads
 * `.stream` off it.
 */
function resolveApplicableSubjectsForStudent_(subjectsFlat, student) {
  const byName = {};
  subjectsFlat.forEach(s => { (byName[s.name] = byName[s.name] || []).push(s); });
  const result = [];
  Object.keys(byName).forEach(name => {
    const candidates = byName[name];
    const match = candidates.find(c => subjectStreamMatches_(student, c)); // Markscode.gs
    if (match) result.push(match);
  });
  return result;
}

/**
 * Computes ONE School+Class's per-Exam/per-Subject/per-Section aggregate
 * cells - the exact same shape getSubjectAveragesAcrossExams used to build
 * inline before this rollup existed (maxMarks, overall/byCategory/
 * byGender/byCategoryGender sums, histBuckets, bandCounts,
 * bandCountsByCategory/bandCountsByGender, lowPerformers/topPerformers,
 * passCount/failCount). Extracted into its own function so this ONE
 * aggregation pass can be reused from both a live raw-row-scan fallback
 * AND the write-time rollup builder (refreshMarksRollupForClass_ above)
 * without maintaining two copies of this logic.
 *
 * Returns { dataByExamId: {examId: {subjName: {section: cell}}},
 * appearedByExamSection: {examId: {section: [studentId,...]}},
 * subjectNames: [name,...] (sorted) }.
 */
function computeSubjectAverageCellsForClass_(schoolCode, classNum) {
  const tFn0 = Date.now(); // logTiming_ (2026-09-10) - measuring the per-row JS processing loop below separately from the getMarksSheetRows_/getActiveStudentsForSchool_ fetch costs already logged inside those, to find out how much of a live-scan's real cost is pure computation vs data-fetching
  // normalizeCode_ (Markscode.gs) - callers passing a raw classNum straight
  // from the client (refreshMarksRollupForClass_ via saveMarksGrid) send
  // whatever type the client used; roster.classNum is always this same
  // normalized-string form (getActiveStudentsForSchool_, Markscode.gs) -
  // same normalization getStudentsForClassSection_ (Markscode.gs) already
  // applies before this exact comparison. A caller already passing an
  // already-normalized classNum (getSubjectAveragesAcrossExams/
  // getSchoolOverviewAcrossExams's own classNums list) is unaffected -
  // normalizeCode_ is idempotent on an already-clean value.
  const targetClassNorm = normalizeCode_(classNum); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode).filter(s => s.classNum === targetClassNorm); // Markscode.gs, cached
  const studentInfoById = {};
  roster.forEach(s => { studentInfoById[s.studentId] = s; });

  const targetSchool = normalizeCode_(schoolCode); // Markscode.gs
  const exams = getActiveExams(); // Markscode.gs
  const subjectNamesSet = {};
  const dataByExamId = {};
  exams.forEach(exam => { dataByExamId[exam.examId] = {}; });
  const appearedByExamSection = {};
  exams.forEach(exam => { appearedByExamSection[exam.examId] = {}; });

  function ensureCell_(examId, subjName, section, maxMarks) {
    const bySubject = dataByExamId[examId];
    if (!bySubject[subjName]) bySubject[subjName] = {};
    if (!bySubject[subjName][section]) {
      const histBuckets = {};
      PCT_HISTOGRAM_BUCKETS_.forEach(b => { histBuckets[b.key] = 0; });
      const bandCounts = {};
      GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; });
      bySubject[subjName][section] = { maxMarks: maxMarks, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: histBuckets, bandCounts: bandCounts, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformers: [], topPerformers: [], passCount: 0, failCount: 0 };
    }
    subjectNamesSet[subjName] = true;
    return bySubject[subjName][section];
  }

  const subjectsByExamId = {};
  exams.forEach(exam => { subjectsByExamId[exam.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); }); // Markscode.gs

  const sheetData = getMarksSheetRows_(schoolCode, classNum); // this file, above - cached
  if (sheetData) {
    const tLoop0 = Date.now();
    const col = {};
    sheetData.headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] !== undefined) {
      sheetData.rows.forEach(r => {
        const examId = String(r[col['Exam ID']] || '').trim();
        const subjects = subjectsByExamId[examId];
        if (!subjects || subjects.length === 0) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return;
        if (isRowMigrated_(r, col)) return; // this file, above
        const section = String(r[col['Section']] || '').trim();

        const studentId = normalizeCode_(r[col['Student ID']]);
        const info = studentInfoById[studentId];
        const name = String((info && info.name) || r[col['Student Name']] || '').trim();
        const category = socialCategoryLabel_(info ? info.socialCategory : ''); // this file, above
        const gender = genderLabel_(info ? info.gender : r[col['Gender']]); // this file, above

        // resolveApplicableSubjectsForStudent_ (above) - `subjects` can carry
        // the SAME Subject Name once per Stream; without this, a Class
        // 11/12 student's mark gets added once per Stream-duplicate of
        // every Subject they take instead of once.
        resolveApplicableSubjectsForStudent_(subjects, info || {}).forEach(s => {
          const ci = col[s.name];
          if (ci === undefined) return;
          const raw = r[ci];
          const trueNumeric = numericMarksOrNull_(raw); // this file, above
          const marks = numericMarksForAverage_(raw); // this file, above
          if (marks === null) return; // Migrated
          const cell = ensureCell_(examId, s.name, section, s.maxMarks);
          cell.overall.sumMarks += marks; cell.overall.count++;
          addToGroup_(cell.byCategory, category, marks);
          addToGroup_(cell.byGender, gender, marks);
          addToJointGroup_(cell.byCategoryGender, category, gender, marks);
          const pct = (marks / s.maxMarks) * 100;
          const bandKey = gradeBandForPercentage_(pct).key;
          cell.histBuckets[pctHistogramBucketFor_(pct).key]++;
          cell.bandCounts[bandKey]++;
          addBandHitToGroup_(cell.bandCountsByCategory, category, bandKey);
          addBandHitToGroup_(cell.bandCountsByGender, gender, bandKey);
          if (pct >= PASS_THRESHOLD_PCT_) cell.passCount++; else cell.failCount++;
          if (marks < s.maxMarks * LOW_PERFORMANCE_FRACTION_) {
            cell.lowPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: s.maxMarks });
          }
          if (marks >= s.maxMarks * TOP_PERFORMANCE_FRACTION_) {
            cell.topPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: s.maxMarks });
          }
          if (trueNumeric !== null) {
            const bySec = appearedByExamSection[examId];
            if (!bySec[section]) bySec[section] = new Set();
            bySec[section].add(studentId);
          }
        });
      });
    }
    logTiming_('computeSubjectAverageCellsForClass_ class ' + classNum + ' - row processing loop (' + sheetData.rows.length + ' rows)', tLoop0);
  }

  const appearedByExamSectionArr = {};
  Object.keys(appearedByExamSection).forEach(examId => {
    appearedByExamSectionArr[examId] = {};
    Object.keys(appearedByExamSection[examId]).forEach(section => {
      appearedByExamSectionArr[examId][section] = Array.from(appearedByExamSection[examId][section]);
    });
  });

  logTiming_('computeSubjectAverageCellsForClass_ class ' + classNum + ' - TOTAL', tFn0);
  return { dataByExamId: dataByExamId, appearedByExamSection: appearedByExamSectionArr, subjectNames: Object.keys(subjectNamesSet).sort() };
}

/**
 * Multi-School pooling counterpart to computeSubjectAverageCellsForClass_
 * above (left untouched - still used by refreshMarksRollupForClass_'s
 * single-School rollup writer) - identical per-cell shape, but accumulates
 * every matching row from every School in schoolCodes into ONE pooled cell
 * per Subject+Section (no School dimension), for a Cluster/Block/District
 * "All" selection (2026-09-13, Reports.html's getSelectedScope_).
 *
 * Every School within the SAME Block shares one physical spreadsheet
 * (getDataSpreadsheetForSchool_, Markscode.gs) - getSchoolComparisonReport's
 * own technique, reused here - so this groups schoolCodes by Block and does
 * ONE getMarksSheetRows_ scan per distinct Block (bounding spreadsheet
 * opens to the number of Blocks actually in scope, at most 15, never the
 * number of Schools, which can be 1000+), accumulating directly into a
 * single shared set of cells across every Block's rows rather than
 * computing separate per-Block partials and merging them afterward.
 *
 * lowPerformers/topPerformers entries carry schoolCode/schoolName (not
 * present on the single-School version's entries) so a pooled view can
 * still say WHICH School a flagged student is at, or be grouped into a
 * counts-only table (Reports.html, performerCountsTableHtml_) when showing
 * individual names would span more than one School.
 */
function computeSubjectAverageCellsForSchools_(schoolCodes, classNum) {
  const tFn0 = Date.now();
  const targetClassNorm = normalizeCode_(classNum); // Markscode.gs
  const targetCodes = Array.from(new Set(schoolCodes.map(normalizeCode_))); // Markscode.gs

  const metaByCode = {};
  const codesByBlock = {};
  targetCodes.forEach(code => {
    const meta = getSchoolMeta_(code); // Markscode.gs
    metaByCode[code] = meta;
    const block = meta.block || '';
    if (!codesByBlock[block]) codesByBlock[block] = [];
    codesByBlock[block].push(code);
  });

  const studentInfoById = {};
  targetCodes.forEach(code => {
    getActiveStudentsForSchool_(code) // Markscode.gs, cached
      .filter(s => s.classNum === targetClassNorm)
      .forEach(s => { studentInfoById[s.studentId] = s; });
  });

  const exams = getActiveExams(); // Markscode.gs
  const subjectNamesSet = {};
  const dataByExamId = {};
  exams.forEach(exam => { dataByExamId[exam.examId] = {}; });
  const appearedByExamSection = {};
  exams.forEach(exam => { appearedByExamSection[exam.examId] = {}; });

  function ensureCell_(examId, subjName, section, maxMarks) {
    const bySubject = dataByExamId[examId];
    if (!bySubject[subjName]) bySubject[subjName] = {};
    if (!bySubject[subjName][section]) {
      const histBuckets = {};
      PCT_HISTOGRAM_BUCKETS_.forEach(b => { histBuckets[b.key] = 0; });
      const bandCounts = {};
      GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; });
      bySubject[subjName][section] = { maxMarks: maxMarks, overall: { sumMarks: 0, count: 0 }, byCategory: {}, byGender: {}, byCategoryGender: {}, histBuckets: histBuckets, bandCounts: bandCounts, bandCountsByCategory: {}, bandCountsByGender: {}, lowPerformers: [], topPerformers: [], passCount: 0, failCount: 0 };
    }
    subjectNamesSet[subjName] = true;
    return bySubject[subjName][section];
  }

  const subjectsByExamId = {};
  exams.forEach(exam => { subjectsByExamId[exam.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); }); // Markscode.gs

  Object.keys(codesByBlock).forEach(block => {
    const blockCodesSet = new Set(codesByBlock[block]);
    // Any School in this Block resolves to the same Block spreadsheet -
    // one scan covers every target School in it (getSchoolComparisonReport,
    // above, same reasoning).
    const sheetData = getMarksSheetRows_(codesByBlock[block][0], classNum); // this file, above - cached
    if (!sheetData) return;
    const tLoop0 = Date.now();
    const col = {};
    sheetData.headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] === undefined) return;
    sheetData.rows.forEach(r => {
      const examId = String(r[col['Exam ID']] || '').trim();
      const subjects = subjectsByExamId[examId];
      if (!subjects || subjects.length === 0) return;
      const rowSchool = normalizeCode_(r[col['School Code']]); // Markscode.gs
      if (!blockCodesSet.has(rowSchool)) return;
      if (isRowMigrated_(r, col)) return; // this file, above
      const section = String(r[col['Section']] || '').trim();

      const studentId = normalizeCode_(r[col['Student ID']]); // Markscode.gs
      const info = studentInfoById[studentId];
      const name = String((info && info.name) || r[col['Student Name']] || '').trim();
      const category = socialCategoryLabel_(info ? info.socialCategory : ''); // this file, above
      const gender = genderLabel_(info ? info.gender : r[col['Gender']]); // this file, above
      const schoolMeta = metaByCode[rowSchool];
      const schoolName = (schoolMeta && schoolMeta.name) || rowSchool;

      resolveApplicableSubjectsForStudent_(subjects, info || {}).forEach(s => { // this file, above
        const ci = col[s.name];
        if (ci === undefined) return;
        const raw = r[ci];
        const trueNumeric = numericMarksOrNull_(raw); // this file, above
        const marks = numericMarksForAverage_(raw); // this file, above
        if (marks === null) return; // Migrated
        const cell = ensureCell_(examId, s.name, section, s.maxMarks);
        cell.overall.sumMarks += marks; cell.overall.count++;
        addToGroup_(cell.byCategory, category, marks);
        addToGroup_(cell.byGender, gender, marks);
        addToJointGroup_(cell.byCategoryGender, category, gender, marks);
        const pct = (marks / s.maxMarks) * 100;
        const bandKey = gradeBandForPercentage_(pct).key;
        cell.histBuckets[pctHistogramBucketFor_(pct).key]++;
        cell.bandCounts[bandKey]++;
        addBandHitToGroup_(cell.bandCountsByCategory, category, bandKey);
        addBandHitToGroup_(cell.bandCountsByGender, gender, bandKey);
        if (pct >= PASS_THRESHOLD_PCT_) cell.passCount++; else cell.failCount++;
        if (marks < s.maxMarks * LOW_PERFORMANCE_FRACTION_) {
          cell.lowPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: s.maxMarks, schoolCode: rowSchool, schoolName: schoolName });
        }
        if (marks >= s.maxMarks * TOP_PERFORMANCE_FRACTION_) {
          cell.topPerformers.push({ studentId: studentId, name: name, rollNumber: (info && info.rollNumber) || '', marks: marks, maxMarks: s.maxMarks, schoolCode: rowSchool, schoolName: schoolName });
        }
        if (trueNumeric !== null) {
          const bySec = appearedByExamSection[examId];
          if (!bySec[section]) bySec[section] = new Set();
          bySec[section].add(studentId);
        }
      });
    });
    logTiming_('computeSubjectAverageCellsForSchools_ class ' + classNum + ' block ' + block + ' - row processing loop (' + sheetData.rows.length + ' rows)', tLoop0);
  });

  const appearedByExamSectionArr = {};
  Object.keys(appearedByExamSection).forEach(examId => {
    appearedByExamSectionArr[examId] = {};
    Object.keys(appearedByExamSection[examId]).forEach(section => {
      appearedByExamSectionArr[examId][section] = Array.from(appearedByExamSection[examId][section]);
    });
  });

  logTiming_('computeSubjectAverageCellsForSchools_ class ' + classNum + ' (' + targetCodes.length + ' schools, ' + Object.keys(codesByBlock).length + ' blocks) - TOTAL', tFn0);
  return { dataByExamId: dataByExamId, appearedByExamSection: appearedByExamSectionArr, subjectNames: Object.keys(subjectNamesSet).sort() };
}

/**
 * PUBLIC (google.script.run) endpoint. Fetches EVERY Class and Section's
 * data in one call (2026-09-02 rewrite - previously took a single optional
 * `classNum`; now the client (Reports.html) gets its own Class AND Section
 * toggle rows, pooling any number of them together entirely client-side).
 * Also returns demographicsByClassSection (Social Category/Gender/Class-
 * wise Strength, shown on every report page - 2026-09-02).
 *
 * Returns per-Exam, per-Subject, per-Class, per-Section RAW sums+counts
 * (not pre-averaged, and not pre-converted to percentage) - {maxMarks,
 * overall:{sumMarks,count}, byCategory:{cat:{sumMarks,count}},
 * byGender:{...}, byCategoryGender:{cat:{gender:{sumMarks,count}}}} -
 * rather than a single averaged number, so the client
 * can POOL correctly across whichever Exams/Classes/Sections are toggled
 * on: a plain average of per-Subject averages would be wrong once groups
 * have different numbers of marked students, so the client sums the raw
 * sumMarks/sumMaxMarks itself and divides once at the end (see
 * ownAveragesFromPooled_/poolAvgGroup_/byExamAvgData_, Reports.html,
 * 2026-09-02). The stacked "Subject-wise Average Marks" chart's segments
 * are each Subject's own true average this way - the stacked TOTAL can
 * legitimately exceed 100% with more than one Subject selected, which the
 * chart's Y axis auto-scales to fit rather than clipping. maxMarks is the
 * same for every record in a cell (one Subject, one Exam, one Class) so
 * it's stored once per cell rather than per group. histBuckets (2026-09-03,
 * "Histogram - Marks Distribution") is a count of answered records per
 * PCT_HISTOGRAM_BUCKETS_ bucket (0-9/10-19/.../90-99, TEN equal-width
 * percentage buckets - a different, plainer bucketing than GRADE_BANDS_'
 * 5 uneven performance bands used elsewhere), for the same one Subject/
 * Exam/Class/Section cell. passCount/failCount (2026-09-03, "Pass/Fail
 * Count by Class") are the same cell's answered records split at
 * PASS_THRESHOLD_PCT_ (35%) of that Subject's own Maximum Marks.
 * byCategoryGender (2026-09-03, "show both Male and Female for all
 * Categories" on the Trends over Exams gender-by-category chart) is the
 * genuine cross-tab - a Category's Male average can't be reconstructed from
 * byCategory + byGender alone, so this is stored separately, same
 * sumMarks/count shape one level deeper (Category -> Gender -> sums).
 */
function getSubjectAveragesAcrossExams(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const pooled = targetCodes.length > 1;

  const R = MARKS_CONFIG.ROLES;
  let classRestriction = null;
  if (!pooled && scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, targetCodes[0]); // Markscode.gs
    if (assignment && assignment.assignedClasses.length) classRestriction = assignment.assignedClasses;
  }

  // A pooled (multi-School "All") request has no single Block to key the
  // built-in blockMarksEpoch_ cache-busting on (getCachedReportResult_,
  // above) - its own per-Block epochs are folded directly into the cache
  // key instead (2026-09-13), and '' is passed for the block param (which
  // resolves to a constant, always-'0' epoch - harmless, since the real
  // invalidation signal is already in keyParts here). shortHash_ (2026-09-13
  // fix, "Argument too large: key" reported live) - CacheService keys are
  // capped around 250 characters; a District-wide "All" can span 100+
  // School Codes, whose raw comma-joined list alone blows past that on its
  // own - hashed down to one fixed-length digest instead, same fix applied
  // to every other *Pooled cache key in this file.
  const distinctBlocks = Array.from(new Set(targetCodes.map(c => getSchoolMeta_(c).block).filter(Boolean))).sort(); // Markscode.gs
  // viaRichRollup (2026-09-13) - a pooled selection spanning MORE THAN ONE
  // Block only ever happens for a genuinely district-wide scope
  // (reportableSchoolCodes_, above, only ever returns every School in the
  // district for DISTRICT_ADMIN/a district-wide-designation Viewer - a
  // Block/Cluster-level scope can never span more than one Block to begin
  // with) - exactly the case that hung indefinitely live-scanning all 15
  // Blocks' spreadsheets in one request. This reads the pre-computed
  // DistrictRichRollup (getRichRollupCellsForClass_, above) instead,
  // NEVER falling back to a live scan even if the rollup is empty/mid-
  // backfill - staying fast and predictable is worth more here than
  // completeness before the first backfill finishes (same trade-off
  // getSchoolBlockDistrictBenchmark's "isn't available yet" already makes
  // for the same rollup family).
  const viaRichRollup = pooled && distinctBlocks.length > 1;
  const cacheKeyParts = viaRichRollup
    ? ['avgxRollup', shortHash_(targetCodes.slice().sort().join(',')), richRollupEpoch_()] // this file, above
    : pooled
      ? ['avgxPooled', shortHash_(targetCodes.slice().sort().join(',') + '|' + distinctBlocks.map(b => b + ':' + blockMarksEpoch_(b)).join(','))] // this file, above; Markscode.gs
      : ['avgx', targetCodes[0], classRestrictionKey_(classRestriction)];
  const cacheBlockParam = pooled ? '' : distinctBlocks[0];

  return getCachedReportResult_(cacheKeyParts, cacheBlockParam, function () {
  const roster = pooled
    ? targetCodes.reduce((acc, code) => acc.concat(getActiveStudentsForSchool_(code)), []) // Markscode.gs, cached
    : getActiveStudentsForSchool_(targetCodes[0]).filter(s => !classRestriction || classRestriction.indexOf(s.classNum) !== -1); // Markscode.gs, cached
  const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_).sort((a, b) => classSortValue_(a) - classSortValue_(b)); // Markscode.gs
  if (classNums.length === 0) return { classNums: [], classSections: {}, subjects: [], demographicsByClassSection: {}, exams: [], schoolCategoryCode: pooled ? null : getSchoolCategoryCode_(targetCodes[0]), pooledViaRollup: viaRichRollup }; // RegisterCode.gs

  const demographicsByClassSection = demographicsByClassSection_(roster); // this file, above
  const classSections = {};
  classNums.forEach(c => { classSections[c] = Object.keys(demographicsByClassSection[c] || {}).sort(); });

  const exams = getActiveExams(); // Markscode.gs
  const subjectNamesSet = {};

  // examId -> subjectName -> classNum -> section -> { maxMarks, overall:{sumMarks,count}, byCategory:{cat:{sumMarks,count}}, byGender:{gender:{sumMarks,count}} }
  const dataByExamId = {};
  exams.forEach(exam => { dataByExamId[exam.examId] = {}; });

  // examId -> classNum -> section -> [studentId,...] with a real mark in
  // >=1 Subject for that Exam (2026-09-04, "Class-wise Strength" also shows
  // how many actually appeared).
  const appearedStudentIdsByExam = {};
  exams.forEach(exam => { appearedStudentIdsByExam[exam.examId] = {}; });

  // Class is the OUTER loop, same "read/compute each Class ONCE regardless
  // of how many Exams exist" technique as getGradeDistributionAcrossExams
  // above. Each Class's aggregate cells come from its write-time rollup
  // (MarksRollup sheet, refreshed by saveMarksGrid on every save - see the
  // WRITE-TIME ROLLUP comment block above getSubjectAveragesAcrossExams's
  // sibling functions) when one exists, falling back to a live raw-row
  // scan (computeSubjectAverageCellsForClass_ - the SAME function
  // refreshMarksRollupForClass_ itself uses to build the rollup) only when
  // it doesn't - e.g. the very first view after this feature shipped, or
  // if a rollup write ever failed/was skipped (payload too large). A
  // pooled (multi-School) request spanning exactly one Block goes through
  // the live-scan computeSubjectAverageCellsForSchools_ (this file, above)
  // instead - MarksRollup is a per-single-School cache, not itself pooled,
  // but every School in ONE Block still shares one spreadsheet, so this
  // stays fast. Spanning MORE than one Block (viaRichRollup, above) instead
  // reads the pre-computed DistrictRichRollup (getRichRollupCellsForClass_,
  // above) - a true district-wide live scan across ~1,800 Schools is
  // exactly the slowness this rollup exists to avoid.
  classNums.forEach(classNum => {
    const classResult = viaRichRollup
      ? getRichRollupCellsForClass_(classNum) // this file, above
      : pooled
        ? computeSubjectAverageCellsForSchools_(targetCodes, classNum) // this file, above
        : (readMarksRollupForClass_(targetCodes[0], classNum) || computeSubjectAverageCellsForClass_(targetCodes[0], classNum)); // this file, above

    // A rollup-sourced classResult (RichRollup) collapses the Section
    // dimension entirely - one pooled cell per Subject+Exam, keyed ''
    // (getRichRollupCellsForClass_, above) - but every client-side
    // consumer (poolAvgClassAvg_/poolAvgGradeBandsByGroup_/
    // poolAvgLowPerformers_/etc., Reports.html) looks a cell up by a REAL
    // Section letter from classSections[c] (demographicsByClassSection_
    // below, roster-based, always real letters regardless of which
    // marks-data path was used for a given Class). Rekey '' to this
    // Class's own first real Section - the client's own filter defaults to
    // every available Section selected, so the pooled total lands
    // somewhere it'll actually be found, rather than silently rendering as
    // "no data".
    if (viaRichRollup) {
      const sections = classSections[classNum];
      const realKey = (sections && sections.length) ? sections[0] : '';
      if (realKey !== '') {
        Object.keys(classResult.dataByExamId).forEach(examId => {
          const bySubject = classResult.dataByExamId[examId];
          Object.keys(bySubject).forEach(subjName => {
            bySubject[subjName][realKey] = bySubject[subjName][''];
            delete bySubject[subjName][''];
          });
        });
      }
    }

    Object.keys(classResult.dataByExamId).forEach(examId => {
      if (!dataByExamId[examId]) return; // Exam no longer active - ignore a stale rollup entry for it
      const bySubject = classResult.dataByExamId[examId];
      Object.keys(bySubject).forEach(subjName => {
        if (!dataByExamId[examId][subjName]) dataByExamId[examId][subjName] = {};
        dataByExamId[examId][subjName][classNum] = bySubject[subjName]; // {section: cell}
      });
    });
    classResult.subjectNames.forEach(n => { subjectNamesSet[n] = true; });
    Object.keys(classResult.appearedByExamSection).forEach(examId => {
      if (!appearedStudentIdsByExam[examId]) return;
      appearedStudentIdsByExam[examId][classNum] = classResult.appearedByExamSection[examId];
    });
  });

  const results = exams
    // examName is the raw short form ("Test 1"), not Title - see the
    // matching comment on getComparisonAcrossExams above.
    .map(exam => ({ examId: exam.examId, examName: exam.examName, bySubject: dataByExamId[exam.examId] }))
    .filter(e => Object.keys(e.bySubject).length > 0);

  // schoolCategoryCode (2026-09-09, "by default select classes... for
  // School_Category_Code=..." - lets the client pick the right default
  // Class range per School type) - static reference data off the Schools
  // sheet (getSchoolCategoryCode_, RegisterCode.gs), not Marks data, so it
  // deliberately isn't part of this cache entry's own key - if a School's
  // Category ever changed, the worst case is this value staying stale
  // until the next Marks-driven cache bust, same as any other rarely-
  // changing reference field returned alongside the real report data.
  return { classNums: classNums, classSections: classSections, subjects: Object.keys(subjectNamesSet).sort(), demographicsByClassSection: demographicsByClassSection, exams: results, appearedStudentIdsByExam: appearedStudentIdsByExam, schoolCategoryCode: pooled ? null : getSchoolCategoryCode_(targetCodes[0]), pooledViaRollup: viaRichRollup }; // RegisterCode.gs
  }); // end getCachedReportResult_
}

/**
 * ============================================================
 * SCHOOL COMPARISON (2026-09-05) - a 5th dashboard view, one row per
 * SCHOOL instead of one row per Class/Subject/Exam. The four reports above
 * are all single-School (a Block Officer/District-wide Viewer/District
 * Administrator picks one School from the dropdown at a time, same as a
 * Teacher/Principal) - this is the one place they can rank every School
 * they oversee against each other, which a single-School Teacher/Principal
 * has no use for (Reports.html only shows this report's nav button once
 * STATE.schools spans more than one School).
 * ============================================================
 */

/**
 * PUBLIC (google.script.run) endpoint - "School Comparison". Ranks every
 * School in `block` that this scope may actually view (reportableSchoolCodes_
 * intersected with schoolCodesInBlocks_([block]) below - never a School
 * outside what this scope is already authorised for, same defense-in-depth
 * convention as every other report endpoint here) by weighted average
 * percentage across every active Exam/Subject/Class - same "sum raw
 * marks/(count*maxMarks), divide once" convention as every other average on
 * these report pages (never averages a per-Subject average - see
 * getSubjectAveragesAcrossExams's own comment above for why).
 *
 * Classes are read from each target School's own active roster
 * (getActiveStudentsForSchool_, Markscode.gs - cached, and bulk-primed for
 * the WHOLE Block from one Students-sheet read the first time any School in
 * it is asked for, so looping every target School here costs one real sheet
 * read total, not one per School). Each Class's Marks_Class<N> sheet is then
 * read ONCE for the whole Block (getMarksSheetRows_ above - every School in
 * a Block shares the same spreadsheet, see getDataSpreadsheetForSchool_,
 * Markscode.gs) and its rows distributed to whichever target School each
 * row's own School Code belongs to, rather than re-reading it once per
 * School - stays cheap even for a Block with dozens of Schools.
 *
 * Returns { block, schools: [{schoolCode, schoolName, cluster, studentCount,
 * avgPct, passRatePct, rank}, ...] sorted by avgPct descending (standard
 * competition ranking - tied percentages share a rank, the next rank skips
 * accordingly, same convention as every other rank on these report pages;
 * a School with no marks data at all sorts last with rank:null), subjects:
 * [subjectName,...], bySchoolSubject: {schoolCode: {subjectName:
 * avgPct|null}} }.
 */
/**
 * Extended 2026-09-13 for "All" consolidation - `block` became `schoolCodes`
 * (array), same uniform contract as every other endpoint above. Needs at
 * least 2 target Schools to compare (a single-School "comparison" isn't
 * meaningful - Reports.html only shows this report's nav button once
 * STATE.schools spans more than one School anyway). May now span more than
 * one Block (a District-wide "All", or Cluster-level narrowing within a
 * Block-wide "All") - codesByBlock below groups targetCodes by Block so
 * each Block's Marks_Class<N> sheet is still read exactly ONCE regardless
 * of how many target Schools are in it, same technique as
 * computeSubjectAverageCellsForSchools_ above, just keeping School as its
 * own row (bySchool) instead of pooling into one combined cell.
 */
function getSchoolComparisonReport(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (targetCodes.length < 2) {
    throw new Error('You are not authorised to compare schools in this scope, or there are fewer than two schools to compare.');
  }

  const distinctBlocks = Array.from(new Set(targetCodes.map(c => getSchoolMeta_(c).block).filter(Boolean))).sort(); // Markscode.gs
  // shortHash_ over the WHOLE variable-length identifying string, not just
  // the School Codes (2026-09-13 fix, "Argument too large: key" reported
  // live) - a District-wide "All" can span up to 15 Blocks, whose own
  // raw comma-joined epoch tag could still overflow CacheService's ~250
  // character key cap even with the School Codes already hashed.
  const cacheKeyParts = distinctBlocks.length === 1
    ? ['schoolCompare', distinctBlocks[0], shortHash_(targetCodes.slice().sort().join(','))]
    : ['schoolComparePooled', shortHash_(targetCodes.slice().sort().join(',') + '|' + distinctBlocks.map(b => b + ':' + blockMarksEpoch_(b)).join(','))]; // this file, above; Markscode.gs
  return getCachedReportResult_(cacheKeyParts, distinctBlocks.length === 1 ? distinctBlocks[0] : '', function () {
    const tree = getLocationHierarchy_(); // Utilities.gs, cached
    const metaByCode = {};
    Object.keys(tree).forEach(b => {
      Object.keys(tree[b]).forEach(cl => {
        tree[b][cl].forEach(s => { metaByCode[normalizeCode_(s.code)] = { name: s.name, cluster: cl, block: b }; });
      });
    });

    // Per-School accumulators - overall + per-Subject, same raw
    // sumMarks/(count*maxMarks) convention as every other average here.
    const bySchool = {};
    targetCodes.forEach(code => {
      bySchool[code] = { overall: { sumMarks: 0, sumMaxMarks: 0 }, passCount: 0, failCount: 0, bySubject: {}, studentIds: new Set() };
    });
    const subjectNamesSet = {};

    // Union of Classes actually taught at ANY target School (roster-based,
    // same convention as every other report endpoint above) -
    // getActiveStudentsForSchool_ bulk-primes the WHOLE Block from one
    // Students-sheet read the first time any School in it is asked for, so
    // this loop only pays for that once, not once per School (Markscode.gs,
    // see its own comment).
    const classNumsSet = {};
    // studentInfoById (2026-09-12) - needed by resolveApplicableSubjectsForStudent_
    // below (Stream, for a Class 11/12 Subject Name that's Stream-duplicated).
    // Student IDs are unique district-wide, so merging every target
    // School's roster into one map here is safe.
    const studentInfoById = {};
    targetCodes.forEach(code => {
      getActiveStudentsForSchool_(code).forEach(s => { // Markscode.gs
        if (isValidClassNum_(s.classNum)) classNumsSet[s.classNum] = true;
        studentInfoById[s.studentId] = s;
      });
    });
    const classNums = Object.keys(classNumsSet).sort((a, b) => classSortValue_(a) - classSortValue_(b)); // Markscode.gs
    const exams = getActiveExams(); // Markscode.gs

    // Group target codes by Block (2026-09-13, "All" consolidation can now
    // span more than one Block, not just always exactly one).
    const codesByBlock = {};
    targetCodes.forEach(code => {
      const b = (metaByCode[code] && metaByCode[code].block) || '';
      if (!codesByBlock[b]) codesByBlock[b] = [];
      codesByBlock[b].push(code);
    });

    // Class is the OUTER loop (same "read each Class's Marks sheet ONCE"
    // technique as every other report endpoint above) - ONE sheet read per
    // Class PER BLOCK (every target School in a Block shares the same
    // spreadsheet - getDataSpreadsheetForSchool_, Markscode.gs), rows then
    // distributed to whichever target School each row's own School Code
    // belongs to.
    classNums.forEach(classNum => {
      const subjectsByExamId = {};
      exams.forEach(exam => { subjectsByExamId[exam.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.examName), exam); }); // Markscode.gs

      Object.keys(codesByBlock).forEach(b => {
        const sheetData = getMarksSheetRows_(codesByBlock[b][0], classNum); // this file, above - cached; any target School in this Block resolves to the same spreadsheet
        if (!sheetData) return;
        const col = {};
        sheetData.headers.forEach((h, i) => { col[h] = i; });
        if (col['Exam ID'] === undefined || col['School Code'] === undefined) return;

        sheetData.rows.forEach(r => {
          const code = normalizeCode_(r[col['School Code']]);
          const acc = bySchool[code];
          if (!acc) return; // a School elsewhere in this Block that isn't one of our target Schools

          const examId = String(r[col['Exam ID']] || '').trim();
          const subjects = subjectsByExamId[examId];
          if (!subjects || subjects.length === 0) return;
          if (isRowMigrated_(r, col)) return; // this file, above

          const studentId = normalizeCode_(r[col['Student ID']]);
          const info = studentInfoById[studentId];
          let appeared = false;

          // resolveApplicableSubjectsForStudent_ (ReportsCode.gs, above) -
          // `subjects` can carry the SAME Subject Name once per Stream;
          // without this, a Class 11/12 student's mark (and Max Marks) gets
          // added once per Stream-duplicate of every Subject they take.
          resolveApplicableSubjectsForStudent_(subjects, info || {}).forEach(s => {
            const ci = col[s.name];
            if (ci === undefined) return;
            const raw = r[ci];
            const trueNumeric = numericMarksOrNull_(raw); // this file, above - genuine "appeared" signal only
            const marks = numericMarksForAverage_(raw); // this file, above - non-numeric counts as 0, except Migrated
            if (marks === null) return; // Migrated
            if (trueNumeric !== null) appeared = true;

            acc.overall.sumMarks += marks; acc.overall.sumMaxMarks += s.maxMarks;
            if (!acc.bySubject[s.name]) acc.bySubject[s.name] = { sumMarks: 0, sumMaxMarks: 0 };
            acc.bySubject[s.name].sumMarks += marks; acc.bySubject[s.name].sumMaxMarks += s.maxMarks;
            subjectNamesSet[s.name] = true;

            const pct = (marks / s.maxMarks) * 100;
            if (pct >= PASS_THRESHOLD_PCT_) acc.passCount++; else acc.failCount++;
          });

          if (appeared) acc.studentIds.add(studentId);
        });
      });
    });

    const schools = targetCodes.map(code => {
      const acc = bySchool[code];
      const meta = metaByCode[code];
      const totalGraded = acc.passCount + acc.failCount;
      return {
        schoolCode: code,
        schoolName: meta ? meta.name : code,
        cluster: meta ? meta.cluster : '',
        studentCount: acc.studentIds.size,
        avgPct: acc.overall.sumMaxMarks > 0 ? Math.round((acc.overall.sumMarks / acc.overall.sumMaxMarks) * 100) : null,
        passRatePct: totalGraded > 0 ? Math.round((acc.passCount / totalGraded) * 100) : null,
        rank: null // assigned below, after sorting
      };
    });

    // Standard competition ranking (1-2-2-4), same convention as every other
    // rank on these report pages - Schools with no data at all (avgPct ===
    // null) sort last, after every ranked School, and are left unranked.
    schools.sort((a, b) => {
      if (a.avgPct === null && b.avgPct === null) return a.schoolName.localeCompare(b.schoolName);
      if (a.avgPct === null) return 1;
      if (b.avgPct === null) return -1;
      return b.avgPct - a.avgPct;
    });
    let rank = 0, lastPct = null;
    schools.forEach((s, i) => {
      if (s.avgPct === null) { s.rank = null; return; }
      if (s.avgPct !== lastPct) { rank = i + 1; lastPct = s.avgPct; }
      s.rank = rank;
    });

    const bySchoolSubject = {};
    targetCodes.forEach(code => {
      const acc = bySchool[code];
      bySchoolSubject[code] = {};
      Object.keys(subjectNamesSet).forEach(name => {
        const cell = acc.bySubject[name];
        bySchoolSubject[code][name] = (cell && cell.sumMaxMarks > 0) ? Math.round((cell.sumMarks / cell.sumMaxMarks) * 100) : null;
      });
    });

    return { block: distinctBlocks.length === 1 ? distinctBlocks[0] : null, schools: schools, subjects: Object.keys(subjectNamesSet).sort(), bySchoolSubject: bySchoolSubject };
  }); // end getCachedReportResult_
}

/**
 * ============================================================
 * REGISTRATION STATUS (2026-09-07) - cross-references the district's own
 * Teachers roster (an external UDISE+-format spreadsheet, maintained
 * outside this project entirely) against this project's own Responders
 * sheet, so a School Head or a Block/District-wide Viewer can see which of
 * their staff have completed WhatsApp verification and which are still
 * pending. Matched by Name + School Code (confirmed live, 2026-09-07) - the
 * Teachers roster carries no email at all, and its own Mobile_No column
 * can't be relied on to match a Responder's WhatsAppNumber. Reuses the SAME
 * Block-scoped access pattern as getSchoolComparisonReport just above - a
 * School Head's own reportable-schools list only ever has their own
 * School(s) in it, so they naturally see only their own staff without any
 * extra scoping logic here.
 * ============================================================
 */

// Spreadsheet ID for the district's own Teachers roster (external to this
// project). Its single tab stacks THREE tables (a blank row between each):
// the per-teacher roster read by getTeachersRosterRows_ below, a "bulk
// registration message" DRAFT table (confirmed 2026-09-07: not a live
// mechanism, ignore it), and a Staff_Type reference/lookup table.
// getTeachersRosterRows_ stops at the first fully-blank row after the
// header, so it only ever reads the roster table regardless of what's
// stacked below it.
const TEACHERS_ROSTER_SPREADSHEET_ID_ = '15Ab4JRKoNTYKzc-UesvHkvGMqIpvxwXpicdQS7lbfes';

/**
 * Reads and caches the Teachers roster's own per-teacher table (School
 * Code + Name + Staff_Type). Validates the expected UDISE_CODE/
 * Teaching_Staff_Name headers are present before trusting the sheet, so a
 * future restructuring fails loudly instead of silently reading the wrong
 * table. Cached for an hour - this external roster changes far less often
 * than Responders does.
 */
function getTeachersRosterRows_() {
  const cache = CacheService.getScriptCache();
  // v3 (2026-09-07) - bumped because this row's own SHAPE changed again
  // (Mobile_No/National_Code added below), same "bump on any cached shape
  // change" convention as getCachedReportResult_'s own report_vN prefix.
  const cacheKey = 'teachers_roster_v3';
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.openById(TEACHERS_ROSTER_SPREADSHEET_ID_).getSheets()[0];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  const col = {};
  headers.forEach((h, i) => { col[h] = i; });
  if (col['UDISE_CODE'] === undefined || col['Teaching_Staff_Name'] === undefined) {
    throw new Error('Teachers roster sheet: expected UDISE_CODE/Teaching_Staff_Name headers not found - the sheet structure may have changed.');
  }

  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const udise = String(row[col['UDISE_CODE']] || '').trim();
    const name = String(row[col['Teaching_Staff_Name']] || '').trim();
    if (!udise && !name) break; // first fully-blank row = end of the roster table
    if (!udise || !name) continue; // stray partial row
    rows.push({
      schoolCode: normalizeCode_(udise), // Markscode.gs
      name: name,
      // Strips the leading "17-"/"9-" UDISE+ code prefix (2026-09-07,
      // "Hide codes from the Staff Type column" - reported live) - the
      // Teachers roster stores Staff_Type as "<code>-<label>" (e.g.
      // "17-JBT"), but only the human-readable label belongs on this page.
      staffType: col['Staff_Type'] !== undefined ? String(row[col['Staff_Type']] || '').trim().replace(/^\d+-/, '') : '',
      mobileNo: col['Mobile_No'] !== undefined ? String(row[col['Mobile_No']] || '').trim() : '',
      nationalCode: col['National_Code'] !== undefined ? String(row[col['National_Code']] || '').trim() : ''
    });
  }
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(rows), 3600); } catch (e) { Logger.log('Teachers roster cache put failed: ' + e); } // Utilities.gs
  return rows;
}

// Collapses a Name to just its letters, uppercased (2026-09-07) - looser
// than a trimmed string compare, so e.g. "MEHAR SINGH" (Teachers roster,
// all-caps) still matches "Mehar  Singh" (a Responder's own typed name,
// different spacing/case) or "Mehar-Singh". Shared match key for both
// sides of the Teachers-roster-vs-Responders comparison below.
function normalizeNameForMatch_(name) {
  return String(name || '').toUpperCase().replace(/[^A-Z]/g, '');
}

/**
 * Builds schoolCode -> [{name, email, designation}] from the Responders
 * sheet - who's ACTUALLY registered, per School. Cached like
 * getEmailRoleMap_ (Utilities.gs); cleared by clearAllCaches() (Utilities.gs)
 * whenever a registration/approval writes a new Responders row, so a
 * just-completed registration shows up here immediately rather than
 * waiting out a TTL.
 */
function getRespondersBySchoolForRegistrationStatus_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'responders_by_school_v1';
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME); // Utilities.gs
  const bySchool = {};
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL); // Markscode.gs
    const idxName = findColumnIndexCI_(headers, 'Name');
    const idxSchoolCode = findColumnIndexCI_(headers, 'School Code');
    const idxDesignation = findColumnIndexCI_(headers, CONFIG.COL_DESIGNATION);
    if (idxSchoolCode !== -1 && idxName !== -1) {
      values.slice(CONFIG.HEADER_ROW).forEach(r => {
        const code = normalizeCode_(r[idxSchoolCode]); // Markscode.gs
        const name = String(r[idxName] || '').trim();
        if (!code || !name) return;
        if (!bySchool[code]) bySchool[code] = [];
        bySchool[code].push({
          name: name,
          email: idxEmail !== -1 ? String(r[idxEmail] || '').trim() : '',
          designation: idxDesignation !== -1 ? String(r[idxDesignation] || '').trim() : ''
        });
      });
    }
  }
  try { putChunkedCache_(cache, cacheKey, JSON.stringify(bySchool), CONFIG.CACHE_SECONDS); } catch (e) { Logger.log('Responders-by-school cache put failed: ' + e); } // Utilities.gs
  return bySchool;
}

/**
 * PUBLIC (google.script.run) endpoint - "Registration Status". Deliberately
 * NOT routed through getCachedReportResult_ above - that layer keys off the
 * MARKS-write epoch only, which would never invalidate when someone simply
 * registers (no marks involved at all); the two sub-fetches this calls
 * (getTeachersRosterRows_/getRespondersBySchoolForRegistrationStatus_) have
 * their own, independently-appropriate cache lifetimes instead.
 *
 * Returns { block, schools: [{schoolCode, schoolName, cluster, staff:
 * [{name, staffType, mobileNo, nationalCode, registered, email, designation}]}] }
 * - staff is exactly the Teachers-roster rows for that School (never a Responders row with no
 * roster match - see this doc-comment's own header for why matching is
 * Name+School-Code only, not the reverse).
 */
/** Extended 2026-09-13 for "All" consolidation - `block` became `schoolCodes` (array), same uniform contract as every other endpoint above; may now span more than one Block. This function never reads a per-Block Marks spreadsheet at all (Teachers roster + central Responders sheet only), so there's no per-Block-grouping cost concern here - unlike getSchoolComparisonReport above. */
function getRegistrationStatusReport(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view registration status for this scope.');
  }

  const tree = getLocationHierarchy_(); // Utilities.gs, cached
  const metaByCode = {};
  Object.keys(tree).forEach(b => {
    Object.keys(tree[b]).forEach(cl => {
      tree[b][cl].forEach(s => { metaByCode[normalizeCode_(s.code)] = { name: s.name, cluster: cl, block: b }; });
    });
  });

  const rosterRows = getTeachersRosterRows_();
  const respondersBySchool = getRespondersBySchoolForRegistrationStatus_();

  const targetSet = new Set(targetCodes);
  const rosterBySchool = {};
  targetCodes.forEach(code => { rosterBySchool[code] = []; });
  rosterRows.forEach(row => {
    if (!targetSet.has(row.schoolCode)) return;
    rosterBySchool[row.schoolCode].push(row);
  });

  const schools = targetCodes.map(code => {
    const meta = metaByCode[code];
    const responders = (respondersBySchool[code] || []).map(r => ({ r: r, key: normalizeNameForMatch_(r.name) }));
    const staff = (rosterBySchool[code] || []).map(t => {
      const key = normalizeNameForMatch_(t.name);
      const match = responders.find(x => x.key === key);
      return { name: t.name, staffType: t.staffType, mobileNo: t.mobileNo, nationalCode: t.nationalCode, registered: !!match, email: match ? match.r.email : '', designation: match ? match.r.designation : '' };
    });
    return { schoolCode: code, schoolName: meta ? meta.name : code, cluster: meta ? meta.cluster : '', staff: staff };
  });

  const distinctBlocks = Array.from(new Set(targetCodes.map(c => (metaByCode[c] && metaByCode[c].block) || '').filter(Boolean))).sort();
  return { block: distinctBlocks.length === 1 ? distinctBlocks[0] : null, schools: schools };
}

/**
 * ============================================================
 * ACTIVITY LOG (2026-09-05) - Reports.html's "Activity Log" tab.
 * ============================================================
 * Global, cross-school view (unlike every other report in this file, which
 * scopes to the responder's own reportable schools) - gated to District
 * Administrator OR Survey Creator/Super User (a SEPARATE role vocabulary
 * from MARKS_CONFIG.ROLES, both read off the same Responders Designation/
 * Role columns - see matchesRole_/getRolesForEmail_, Utilities.gs, the same
 * pattern Auth.gs's Admin Menu gate and Buildercode.gs's Builder gate use).
 *
 * Deliberately NOT routed through getCachedReportResult_ above - that layer
 * is for expensive, rarely-changing aggregations keyed off the marks-write
 * epoch; this log must show a just-logged action immediately, and reading
 * the ActivityLog sheet directly (with server-side filtering + a 500-row
 * cap) is fast enough at current row volume. Revisit (e.g. an archive-
 * older-rows trigger) if row count ever reaches the tens of thousands.
 */
function getActivityLog(email, emailToken, whatsappToken, filters) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const allowed = scopeHasRole_(scope, MARKS_CONFIG.ROLES.DISTRICT_ADMIN) || // Markscode.gs
    matchesRole_(['Survey Creator', 'Super User'], getRolesForEmail_(email)); // Utilities.gs
  if (!allowed) {
    throw new Error('The Activity Log is only available to District Administrators, Survey Creators, and Super Users.');
  }

  filters = filters || {};
  const sheet = getOrCreateActivityLogSheet_(); // Utilities.gs
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { rows: [], capped: false };

  const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const headers = ACTIVITY_LOG_CONFIG.HEADERS; // Utilities.gs
  const col = {};
  headers.forEach((h, i) => { col[h] = i; });

  const fromDate = filters.fromDate ? new Date(filters.fromDate + 'T00:00:00') : null;
  const toDate = filters.toDate ? new Date(filters.toDate + 'T23:59:59') : null;
  const actionTypes = (filters.actionTypes && filters.actionTypes.length) ? filters.actionTypes : null;
  const schoolCode = filters.schoolCode ? normalizeCode_(filters.schoolCode) : null; // Markscode.gs
  const block = filters.block ? String(filters.block).trim().toLowerCase() : null;

  const matched = [];
  for (let i = values.length - 1; i >= 0 && matched.length < 500; i--) { // newest-first, so the cap keeps the MOST RECENT matches
    const r = values[i];
    const ts = r[col['Timestamp']];
    if (fromDate && ts < fromDate) continue;
    if (toDate && ts > toDate) continue;
    if (actionTypes && actionTypes.indexOf(r[col['Action Type']]) === -1) continue;
    if (schoolCode && normalizeCode_(r[col['School Code']]) !== schoolCode) continue;
    if (block && String(r[col['Block']] || '').trim().toLowerCase() !== block) continue;
    matched.push(headers.reduce((o, h, idx) => { o[h] = r[idx] instanceof Date ? r[idx].toISOString() : r[idx]; return o; }, {}));
  }

  return { rows: matched, capped: matched.length >= 500 };
}

/**
 * ============================================================
 * AI SCHOOL REPORT (2026-09-08, switched to Gemini 2026-09-09 - "is this
 * possible with free version of any AI" reported live, Anthropic/OpenAI
 * have no ongoing free API tier but Google's Generative Language API does)
 * - "AI Summary" button, Reports.html.
 * ============================================================
 * Sends a COMPACT, AGGREGATE-ONLY digest of one School's own already-
 * computed report data (getSubjectAveragesAcrossExams's own cached
 * result - no separate sheet read) to Google's Gemini API, and returns
 * whatever narrative summary/analysis it writes back. Deliberately never
 * includes any student name, Student ID, or Roll Number in the digest -
 * lowPerformers/topPerformers (which DO carry those) are read only for
 * their .length, everything else sent is a rounded percentage or a count.
 * This is the one place in the whole project that sends District data to a
 * third-party service outside this project's own Google Workspace, so this
 * exclusion is deliberate and must be preserved in any future edit here -
 * never add a per-student field to buildSchoolAIDigest_'s output.
 *
 * Requires a Script Property named GEMINI_API_KEY (Project Settings >
 * Script Properties in the Apps Script editor) - a free key from
 * aistudio.google.com, never hardcoded, never committed to the repo.
 * Absence throws a clear setup error rather than a confusing UrlFetchApp
 * failure. GEMINI_MODEL_ below is a Flash-tier model specifically because
 * that's what Google's free tier covers - do not swap to a Pro-tier model
 * without checking that model still has a free quota, or every generation
 * starts silently billing whatever Google Cloud project the key belongs to.
 */
const GEMINI_API_KEY_PROPERTY_ = 'GEMINI_API_KEY';
// v3 (2026-09-09) - gemini-2.0-flash was retired first ("(Shut down)"),
// then gemini-2.5-flash-lite ALSO 404'd with Google's own error body
// stating verbatim "This model models/gemini-2.5-flash-lite is no longer
// available to new users. Please update your code to use
// models/gemini-3.5-flash-lite" (reported live - the exact fix came
// straight from Google's error message, not a guess). gemini-3.5-flash-lite
// is their current fastest/most cost-effective Flash-Lite tier model, per
// ai.google.dev/gemini-api/docs/models. Google retires these on a genuinely
// short cycle - if this 404s again, the error body itself (now surfaced to
// the caller, see generateAISchoolReport below) should say what to use.
const GEMINI_MODEL_ = 'gemini-3.5-flash-lite';
const AI_SCHOOL_REPORT_CACHE_SECONDS_ = 21600; // 6 hours - same order of magnitude as MARKS_CONFIG.CACHE_SECONDS; even on a free tier this has a per-minute/per-day rate limit, so it's cached more eagerly than a plain aggregation would be, not just for speed
// Bump whenever the PROMPT TEXT changes (2026-09-09, "too many difficult
// words" fix - reported live) - the cache key below doesn't hash the
// prompt itself, so without this a wording change alone would keep
// serving the OLD (jargon-heavy) cached report for up to 6 more hours,
// looking like the fix did nothing. Same "bump on any cached-content
// shape/meaning change" convention as report_vN in getCachedReportResult_.
const AI_SCHOOL_REPORT_PROMPT_VERSION_ = 4; // 2->3 (2026-09-09) - GRADE_BANDS_ key/label names changed (see its own comment, above); 3->4 (same day) - digest percentages (overallAvgPct/passRatePct/bySubjectDigest) are now rounded to whole numbers, not 2 decimals - forces any already-cached AI text to regenerate instead of lingering for up to 6 more hours with decimal percentages.

/**
 * Extracts the model's final answer text from a completed Interactions API
 * response (2026-09-09) - mirrors the official SDKs' own "output_text"
 * convenience property exactly, per its documented behavior (ai.google.dev/
 * gemini-api/docs/text-generation): "returns the last text blocks in the
 * model's response... automatically joins them... does NOT include earlier
 * text blocks separated by non-text content (such as thoughts, images,
 * audio, or tool calls)". Implemented by walking interaction.steps from
 * the END backward, collecting each step's own {type:'text'} content
 * pieces, and stopping the instant a step has no text-type content at all
 * (a ThoughtStep/tool-call step/etc.) - this naturally skips over "thinking"
 * output (Gemini has this on by default per that same doc) without needing
 * to know the exact step-type discriminator string Google uses internally,
 * since a thought/tool-call step's own content items are documented as
 * NOT being type 'text' in the first place.
 */
function extractInteractionOutputText_(interaction) {
  const steps = interaction.steps || [];
  const collected = [];
  for (let i = steps.length - 1; i >= 0; i--) {
    const content = steps[i] && steps[i].content;
    if (!Array.isArray(content)) break;
    const textPieces = content.filter(c => c && c.type === 'text' && typeof c.text === 'string').map(c => c.text);
    if (textPieces.length === 0) break;
    collected.unshift(textPieces.join(''));
  }
  return collected.join('\n').trim();
}

/**
 * Pools getSubjectAveragesAcrossExams's own per-Exam-per-Subject-per-
 * Class-per-Section cells (ReportsCode.gs, above) into one compact,
 * student-anonymous digest object for the whole School - every Exam's own
 * overall weighted average %, per-Subject weighted average % (never an
 * average of averages - same sumMarks/sumMaxMarks-first convention as
 * every other report on this page), pass/fail rate, grade-band
 * distribution counts, and Social Category/Gender participation counts.
 * classNums/subjects/exams already came back sorted from that endpoint's
 * own caller-facing shape.
 */
function buildSchoolAIDigest_(schoolCodes, avgData) {
  const examDigests = avgData.exams.map(exam => {
    let sumMarks = 0, sumMaxMarks = 0, passCount = 0, failCount = 0;
    const bandCounts = {};
    GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; });
    const bySubjectDigest = {};
    Object.keys(exam.bySubject).forEach(subjName => {
      const byClass = exam.bySubject[subjName];
      let subjSumMarks = 0, subjSumMaxMarks = 0;
      Object.keys(byClass).forEach(classNum => {
        Object.keys(byClass[classNum]).forEach(section => {
          const cell = byClass[classNum][section];
          subjSumMarks += cell.overall.sumMarks; subjSumMaxMarks += cell.overall.count * cell.maxMarks;
          sumMarks += cell.overall.sumMarks; sumMaxMarks += cell.overall.count * cell.maxMarks;
          passCount += cell.passCount; failCount += cell.failCount;
          GRADE_BANDS_.forEach(b => { bandCounts[b.key] += (cell.bandCounts[b.key] || 0); });
        });
      });
      if (subjSumMaxMarks > 0) bySubjectDigest[subjName] = Math.round((subjSumMarks / subjSumMaxMarks) * 100);
    });
    const totalGraded = passCount + failCount;
    return {
      examName: exam.examName,
      overallAvgPct: sumMaxMarks > 0 ? Math.round((sumMarks / sumMaxMarks) * 100) : null,
      passRatePct: totalGraded > 0 ? Math.round((passCount / totalGraded) * 100) : null,
      subjectAvgPct: bySubjectDigest,
      gradeBandCounts: bandCounts
    };
  });

  const categoryCounts = {}, genderCounts = {};
  let totalStudents = 0;
  Object.keys(avgData.demographicsByClassSection || {}).forEach(classNum => {
    Object.keys(avgData.demographicsByClassSection[classNum]).forEach(section => {
      const bucket = avgData.demographicsByClassSection[classNum][section];
      totalStudents += bucket.count;
      Object.keys(bucket.byCategory).forEach(cat => { categoryCounts[cat] = (categoryCounts[cat] || 0) + bucket.byCategory[cat]; });
      Object.keys(bucket.byGender).forEach(g => { genderCounts[g] = (genderCounts[g] || 0) + bucket.byGender[g]; });
    });
  });

  // Extended 2026-09-13 for "All" consolidation - schoolCode became
  // schoolCodes (array); examDigests/demographics above are already
  // correctly pooled since they came from avgData (getSubjectAveragesAcrossExams,
  // this file, above, itself now pools when passed more than one School) -
  // only the identity fields below need adjusting for a multi-School digest.
  const pooled = schoolCodes.length > 1;
  const metas = schoolCodes.map(code => getSchoolMeta_(code)); // Markscode.gs
  const distinctBlocks = Array.from(new Set(metas.map(m => m.block).filter(Boolean)));
  const distinctClusters = Array.from(new Set(metas.map(m => m.cluster).filter(Boolean)));
  return {
    schoolName: pooled ? null : metas[0].name,
    block: distinctBlocks.length === 1 ? distinctBlocks[0] : null,
    cluster: distinctClusters.length === 1 ? distinctClusters[0] : null,
    schoolCount: schoolCodes.length,
    // avgData.classNums already passed through isValidClassNum_ inside
    // getSubjectAveragesAcrossExams (only integers 1..MAX_CLASS survive
    // that filter) - PP3/PP2/PP1 never appear in this particular list, so
    // no display-label conversion is needed here. classDisplayLabel_ (the
    // PP3/PP2/PP1 rename) only exists client-side, Reports.html's own copy,
    // a separate browser-JS context - calling it from here threw
    // "ReferenceError: classDisplayLabel_ is not defined", reported live.
    classes: avgData.classNums.slice(),
    totalStudents: totalStudents,
    categoryCounts: categoryCounts, genderCounts: genderCounts,
    exams: examDigests
  };
}

/**
 * PUBLIC (google.script.run) endpoint - "AI Summary" button. Builds the
 * digest above, sends it to Gemini asking for a plain-language analysis
 * (strengths, concerns, trend across Exams, actionable suggestions), and
 * returns { text, cached, digest }. digest (2026-09-09, "also add the
 * graphs in the AI Summary" - reported live) is returned ALONGSIDE text so
 * the client can draw its own charts from the exact same numbers the AI
 * wrote about, with zero extra server round-trip - it's the same compact,
 * aggregate-only, student-anonymous object described on buildSchoolAIDigest_
 * above, safe to hand to the client as-is. Recomputed fresh from avgData on
 * EVERY call (cheap - no AI cost, avgData is itself already cached) even
 * when the AI TEXT itself is served from cache, so the charts never go
 * stale relative to the text they sit next to. text is cached (keyed on
 * the SAME epoch+School+classRestriction as getSubjectAveragesAcrossExams,
 * plus the model name and prompt version, so a model swap, a prompt
 * wording change, or a marks update all correctly bust it) for
 * AI_SCHOOL_REPORT_CACHE_SECONDS_ - repeat clicks and repeat page loads
 * within that window cost nothing further.
 */
/** Extended 2026-09-13 for "All" consolidation - schoolCode became schoolCodes (array). getSubjectAveragesAcrossExams/buildSchoolAIDigest_ (this file, above) already do the actual pooling; this just adjusts the prompt wording and cache key for a multi-School digest. */
function generateAISchoolReport(email, emailToken, whatsappToken, schoolCodes) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  const targetCodes = resolveAndAuthorizeSchoolCodes_(scope, [].concat(schoolCodes)); // this file, above
  if (!targetCodes.length) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const pooled = targetCodes.length > 1;

  const apiKey = PropertiesService.getScriptProperties().getProperty(GEMINI_API_KEY_PROPERTY_);
  if (!apiKey) {
    throw new Error('AI Summary is not configured yet - a district admin needs to add a GEMINI_API_KEY Script Property in the Apps Script editor (Project Settings > Script Properties). Get a free key at aistudio.google.com.');
  }

  const avgData = getSubjectAveragesAcrossExams(email, emailToken, whatsappToken, targetCodes); // this file, above - same call/cache Subject-wise Average Marks itself uses
  if (!avgData.exams.length) {
    return { text: 'No marks recorded yet for this scope - nothing to summarize.', cached: false, digest: null };
  }

  const digest = buildSchoolAIDigest_(targetCodes, avgData); // this file, above

  const cache = CacheService.getScriptCache();
  const R = MARKS_CONFIG.ROLES;
  let classRestriction = null;
  if (!pooled && scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, targetCodes[0]); // Markscode.gs
    if (assignment && assignment.assignedClasses.length) classRestriction = assignment.assignedClasses;
  }
  const distinctBlocks = Array.from(new Set(targetCodes.map(c => getSchoolMeta_(c).block).filter(Boolean))).sort(); // Markscode.gs
  // shortHash_ over the WHOLE variable-length identifying string (2026-09-13
  // fix, "Argument too large: key" reported live) - a District-wide "All"
  // can span up to 15 Blocks, whose own raw comma-joined epoch tag could
  // still overflow getChunkedCache_'s underlying CacheService key (~250
  // char cap) even with the School Codes already hashed separately.
  const scopeKeyPart = pooled
    ? 'pooled_' + shortHash_(targetCodes.slice().sort().join(',') + '|' + distinctBlocks.map(b => b + ':' + blockMarksEpoch_(b)).join(',')) // this file, above; Markscode.gs
    : targetCodes[0] + '_b' + blockMarksEpoch_(distinctBlocks[0]); // Markscode.gs
  const cacheKey = 'ai_school_report_' + GEMINI_MODEL_ + '_p' + AI_SCHOOL_REPORT_PROMPT_VERSION_ + '_e' + marksCacheEpoch_() + '_' + scopeKeyPart + '_' + classRestrictionKey_(classRestriction); // Markscode.gs
  const cached = getChunkedCache_(cache, cacheKey); // Utilities.gs
  if (cached) return { text: cached, cached: true, digest: digest };

  const prompt = 'Here is aggregate exam performance data for ' + (pooled ? ('a group of ' + targetCodes.length + ' schools') : 'one school') + ' in Chamba district, Himachal Pradesh (JSON, no student names or IDs):\n\n' +
    JSON.stringify(digest, null, 2) +
    '\n\nWrite a short (250-350 word) report for the ' + (pooled ? 'Officer overseeing these schools' : 'school\'s Principal/Head Teacher') + '. Cover: overall performance level, ' +
    'the trend across Exams (improving/declining/flat, and in which Subjects), any Subject or grade band that stands out as a concern, ' +
    'and 2-3 concrete, actionable suggestions. Do not restate the raw numbers table-style - write connected prose. Do not invent facts not present in the data.\n\n' +
    // Language-simplicity instruction (2026-09-09, "too many difficult
    // words and terms are used in the summary" - reported live) - spelled
    // out as its own explicit rule with a concrete example, not folded
    // into the sentence above, since a model asked for a "report" tends to
    // default toward a formal/bureaucratic register unless told otherwise.
    'Use SIMPLE, EVERYDAY English throughout - short sentences, common words, no jargon or technical/statistical terms ' +
    '(for example, write "average marks went up" rather than "there was an upward trend in mean performance"). ' +
    'Write as if explaining this out loud to the Principal in conversation, not as a formal bureaucratic report.';

  // v2 (2026-09-09) - the old /v1beta/models/{model}:generateContent
  // endpoint (with ?key=... in the URL) 404'd, reported live. Google has
  // since replaced it with the "Interactions API" - ONE fixed endpoint (no
  // model name in the URL - model is a body field instead), auth via an
  // x-goog-api-key HEADER (not a query param), request body {model, input}
  // rather than {contents:[{parts:[...]}]}. Confirmed directly against
  // Google's own current REST reference (ai.google.dev/api/interactions-api)
  // before rewriting this, rather than guessing again.
  const url = 'https://generativelanguage.googleapis.com/v1beta/interactions';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify({ model: GEMINI_MODEL_, input: prompt }),
    muteHttpExceptions: true
  });

  const status = res.getResponseCode();
  const body = res.getContentText();
  if (status !== 200) {
    Logger.log('generateAISchoolReport: Gemini API returned ' + status + ': ' + body);
    // 429 specifically means the free tier's rate limit was hit - worth a
    // distinct message rather than the generic one, since "try again in a
    // moment" undersells it (the free tier's daily cap, if hit, needs
    // actual waiting, not just a retry).
    if (status === 429) throw new Error('AI Summary hit the free API tier\'s rate limit. Please try again in a few minutes.');
    // Includes Google's own error body (truncated) rather than just the
    // status code (2026-09-09, "still 404" reported live after already
    // fixing one wrong-endpoint bug this same debugging session - guessing
    // a SECOND time without seeing Google's own error text risked another
    // wrong fix; Stackdriver logs aren't viewable from here, so surfacing
    // it in the thrown error itself is the only way to actually see it).
    throw new Error('AI Summary request failed (status ' + status + '): ' + body.slice(0, 300));
  }

  const parsed = JSON.parse(body);
  if (parsed.status && parsed.status !== 'completed') {
    Logger.log('generateAISchoolReport: interaction did not complete, status=' + parsed.status + ': ' + body);
    throw new Error('AI Summary did not complete (status: ' + parsed.status + '). Please try again.');
  }
  const text = extractInteractionOutputText_(parsed);
  if (!text) throw new Error('AI Summary returned an empty response. Please try again.');

  try { putChunkedCache_(cache, cacheKey, text, AI_SCHOOL_REPORT_CACHE_SECONDS_); } catch (e) { Logger.log('AI school report cache put failed: ' + e); } // Utilities.gs
  return { text: text, cached: false, digest: digest };
}
