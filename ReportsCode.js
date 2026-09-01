/**
 * ============================================================
 * STUDENT PERFORMANCE REPORTS (ReportsCode.gs)
 * ============================================================
 * Reached via <yourWebAppUrl>?app=reports (Reports.html) - same "mydata"-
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

  return { schools: schools, identity: getResponderIdentitySummary_(scope.email) }; // Utilities.gs
}

/**
 * Every School Code this scope may run a report for - same layered
 * fallback canView_ (Markscode.gs) uses (District Admin -> everyone;
 * School Head/Teacher -> their own School(s); Block Officer -> their own
 * School(s) if any are on file, else every School in their Block; Viewer ->
 * district-wide posts always see everything, else their School(s)/Block,
 * else district-wide by default) - just returning the actual SET of School
 * Codes that logic implies, instead of a per-School yes/no check.
 */
function reportableSchoolCodes_(scope) {
  const R = MARKS_CONFIG.ROLES;
  if (scopeHasRole_(scope, R.DISTRICT_ADMIN)) return allSchoolCodesInDistrict_(); // this file, below

  if (scopeHasRole_(scope, R.SCHOOL_HEAD) || scopeHasRole_(scope, R.TEACHER)) {
    return scope.schoolAssignments.map(a => a.schoolCode);
  }

  if (scopeHasRole_(scope, R.BLOCK_OFFICER)) {
    if (scope.schoolAssignments.length) return scope.schoolAssignments.map(a => a.schoolCode);
    if (scope.blocks.length) return schoolCodesInBlocks_(scope.blocks); // this file, below
    return []; // no School Code and no Block on file - fails closed, same as canView_'s Block Officer branch
  }

  if (scopeHasRole_(scope, R.VIEWER)) {
    const isDistrictWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      DISTRICT_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isDistrictWidePost) return allSchoolCodesInDistrict_();

    // Block-wide/Cluster-wide posts (BEEO/BPO, Principal Cluster School -
    // RegisterCode.gs, 2026-09-01) - fails closed (empty list, same as
    // canView_'s matching branches) rather than falling through to the
    // full-district default below when they have no Block/Cluster on file.
    const isBlockWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      BLOCK_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    if (isBlockWidePost) {
      if (!scope.blocks || !scope.blocks.length) return [];
      const codes = schoolCodesInBlocks_(scope.blocks);
      // BEEO specifically (not BPO) is further narrowed to Primary/Middle -
      // see BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_, RegisterCode.gs, and
      // canView_'s matching filter, Markscode.gs.
      const isBeeo = scope.designations.concat(scope.assignedRoles).some(v => String(v).trim().toLowerCase() === 'beeo');
      if (!isBeeo) return codes;
      return codes.filter(code => {
        const categoryCode = getSchoolCategoryCode_(code); // RegisterCode.gs
        return !categoryCode || !BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_.includes(categoryCode); // RegisterCode.gs
      });
    }

    const isClusterWidePost = scope.designations.concat(scope.assignedRoles).some(v =>
      CLUSTER_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === String(v).trim().toLowerCase()) // RegisterCode.gs
    );
    // scope.clusters may be missing on a cache entry from before this field
    // existed (marks_scope cache) - see canView_'s matching guard, Markscode.gs.
    if (isClusterWidePost) return (scope.clusters && scope.clusters.length) ? schoolCodesInClusters_(scope.clusters) : [];

    if (scope.schoolAssignments.length) return scope.schoolAssignments.map(a => a.schoolCode);
    if (scope.blocks.length) return schoolCodesInBlocks_(scope.blocks);
    return allSchoolCodesInDistrict_(); // no School/Block on file either - district-wide default, same as canView_
  }

  return [];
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

/** Every School Code belonging to any of the given Block names. */
function schoolCodesInBlocks_(blocks) {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const targets = blocks.map(b => b.trim().toLowerCase());
  const codes = [];
  Object.keys(tree).forEach(block => {
    if (targets.indexOf(block.trim().toLowerCase()) === -1) return;
    Object.keys(tree[block]).forEach(cluster => {
      tree[block][cluster].forEach(s => codes.push(s.code));
    });
  });
  return codes;
}

/** Every School Code belonging to any of the given Cluster names - same shape as schoolCodesInBlocks_ above, one level down the hierarchy. A Cluster name is only unique within its own Block in this tree, so this matches by Cluster name alone across every Block (Cluster names aren't expected to collide across Blocks in practice). */
function schoolCodesInClusters_(clusters) {
  const tree = getLocationHierarchy_(); // Utilities.gs
  const targets = clusters.map(c => c.trim().toLowerCase());
  const codes = [];
  Object.keys(tree).forEach(block => {
    Object.keys(tree[block]).forEach(cluster => {
      if (targets.indexOf(cluster.trim().toLowerCase()) === -1) return;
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
function getClassReport(email, emailToken, whatsappToken, schoolCode, classNum, section) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  if (!reportableSchoolCodes_(scope).some(c => normalizeCode_(c) === normalizeCode_(schoolCode))) { // Markscode.gs
    throw new Error('You are not authorised to view reports for this school.');
  }
  if (!isValidClassNum_(classNum)) throw new Error('Invalid class: "' + classNum + '".'); // Markscode.gs

  const R = MARKS_CONFIG.ROLES;
  if (scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, schoolCode); // Markscode.gs
    if (assignment && assignment.assignedClasses.length && assignment.assignedClasses.indexOf(normalizeClassNum_(classNum)) === -1) {
      throw new Error('You are not authorised to view reports for this class.');
    }
  }

  const schoolMeta = getSchoolMeta_(schoolCode); // Markscode.gs
  const exams = getActiveExams().filter(exam => examLocationEligible_(exam, schoolCode, classNum).ok); // Markscode.gs
  if (exams.length === 0) return { schoolName: schoolMeta.name, classNum: classNum, section: section || '', exams: [] };

  const examsById = {};
  exams.forEach(exam => { examsById[exam.examId] = exam; });

  const subjectsByExamId = {};
  exams.forEach(exam => {
    subjectsByExamId[exam.examId] = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.name), exam); // Markscode.gs
  });

  // Roll Number for sort/display only - lives on Students, not on the Marks
  // sheet itself (see MARKS_CONFIG.MARKS_META_COLS, Markscode.gs).
  const rollByStudentId = {};
  getActiveStudentsForSchool_(schoolCode).forEach(stu => { rollByStudentId[stu.studentId] = stu.rollNumber; }); // Markscode.gs, cached

  const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  const sheet = ss.getSheetByName(marksSheetName_(classNum)); // Markscode.gs
  const rowsByExamId = {}; // examId -> [{studentId,name,rollNumber,section,gender,marks:{code:num|''}}]
  exams.forEach(exam => { rowsByExamId[exam.examId] = []; });

  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[0] || [];
    const col = {};
    headers.forEach((h, i) => { col[h] = i; });
    const targetSchool = normalizeCode_(schoolCode);
    const targetSection = section ? String(section).trim().toLowerCase() : '';

    values.slice(1).forEach(r => {
      const examId = String(r[col['Exam ID']] || '').trim();
      if (!examsById[examId]) return;
      if (normalizeCode_(r[col['School Code']]) !== targetSchool) return;
      const rowSection = String(r[col['Section']] || '').trim();
      if (targetSection && rowSection.toLowerCase() !== targetSection) return;

      const marks = {};
      subjectsByExamId[examId].forEach(s => {
        const ci = col[s.name];
        const v = ci !== undefined ? r[ci] : '';
        marks[s.code] = (v === '' || v === null || v === undefined) ? '' : Number(v);
      });

      const studentId = normalizeCode_(r[col['Student ID']]);
      rowsByExamId[examId].push({
        studentId: studentId,
        name: String(r[col['Student Name']] || '').trim(),
        rollNumber: rollByStudentId[studentId] || '',
        section: rowSection,
        gender: String(r[col['Gender']] || '').trim(),
        marks: marks
      });
    });
  }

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

  const examReports = exams.map(exam => {
    const subjects = subjectsByExamId[exam.examId];
    const rows = rowsByExamId[exam.examId];

    const students = rows.map(row => {
      let total = 0, maxTotal = 0, answered = 0;
      subjects.forEach(s => {
        if (row.marks[s.code] === '') return;
        total += row.marks[s.code];
        maxTotal += s.maxMarks;
        answered++;
      });
      return {
        studentId: row.studentId, name: row.name, rollNumber: row.rollNumber, section: row.section, gender: genderLabel_(row.gender),
        marks: row.marks, total: total, maxTotal: maxTotal, answered: answered,
        percentage: maxTotal > 0 ? Math.round((total / maxTotal) * 10000) / 100 : null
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

    const classAverages = {};
    subjects.forEach(s => {
      const marked = rows.map(r => r.marks[s.code]).filter(v => v !== '');
      classAverages[s.code] = marked.length ? Math.round((marked.reduce((a, b) => a + b, 0) / marked.length) * 100) / 100 : null;
    });
    const classPercentages = students.map(s => s.percentage).filter(p => p !== null);
    const classAvgPercentage = classPercentages.length ? Math.round((classPercentages.reduce((a, b) => a + b, 0) / classPercentages.length) * 100) / 100 : null;

    return {
      examId: exam.examId, examName: exam.name,
      subjects: subjects.map(s => ({ code: s.code, name: s.name, maxMarks: s.maxMarks })),
      classAverages: classAverages, classAvgPercentage: classAvgPercentage,
      studentCount: students.length,
      students: students
    };
  });

  return { schoolName: schoolMeta.name, classNum: classNum, section: section || '', exams: examReports };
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
const LOW_PERFORMANCE_FRACTION_ = 0.4;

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

/**
 * PUBLIC (google.script.run) endpoint - the dashboard behind Reports.html's
 * "View Dashboard" button. Re-validates access the same way getClassReport
 * does (reportableSchoolCodes_, and a Teacher's own Assigned Classes), then
 * pools every Class at this School (or just the Teacher's own Classes) into
 * one set of charts for the given Exam.
 *
 * One Marks_Class<N> sheet read PER CLASS (not per subject/student within
 * it - same batching principle as getClassReport/saveMarksGrid), building a
 * single flat `marksRecords` array of one entry per (student, subject) with
 * a non-blank mark, which every aggregation below (histograms, averages,
 * low-performers) derives from rather than re-scanning the sheets again per
 * chart.
 */
function getSchoolDashboard(email, emailToken, whatsappToken, schoolCode, examId) {
  const scope = requireVerifiedScope_(email, emailToken, whatsappToken); // Markscode.gs
  if (!reportableSchoolCodes_(scope).some(c => normalizeCode_(c) === normalizeCode_(schoolCode))) {
    throw new Error('You are not authorised to view the dashboard for this school.');
  }
  const exam = getActiveExams().find(e => e.examId === examId); // Markscode.gs
  if (!exam) throw new Error('Exam not found or not active.');

  const R = MARKS_CONFIG.ROLES;
  let classRestriction = null;
  if (scopeHasRole_(scope, R.TEACHER) && !scopeHasRole_(scope, R.SCHOOL_HEAD) && !scopeHasRole_(scope, R.DISTRICT_ADMIN)) {
    const assignment = getSchoolAssignment_(scope, schoolCode); // Markscode.gs
    if (assignment && assignment.assignedClasses.length) classRestriction = assignment.assignedClasses;
  }

  const schoolMeta = getSchoolMeta_(schoolCode); // Markscode.gs
  const roster = getActiveStudentsForSchool_(schoolCode) // Markscode.gs, cached
    .filter(s => !classRestriction || classRestriction.indexOf(s.classNum) !== -1);
  const classNums = Array.from(new Set(roster.map(s => s.classNum)))
    .filter(isValidClassNum_) // Markscode.gs
    .sort((a, b) => Number(a) - Number(b));

  // ---- Demographics + Class-wise strength (roster-based - every active
  // student in scope, independent of who's actually been marked yet) ----
  const byCategory = {};
  const byGender = {};
  const classStrengthMap = {};
  roster.forEach(s => {
    const cat = socialCategoryLabel_(s.socialCategory);
    byCategory[cat] = (byCategory[cat] || 0) + 1;
    const g = genderLabel_(s.gender);
    byGender[g] = (byGender[g] || 0) + 1;
    classStrengthMap[s.classNum] = (classStrengthMap[s.classNum] || 0) + 1;
  });

  // ---- Flat marks records: one per (student, subject) with a non-blank
  // mark for this Exam, pooled across every included Class ----
  const studentInfoById = {};
  roster.forEach(s => { studentInfoById[s.studentId] = s; });

  const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  const targetSchool = normalizeCode_(schoolCode);
  const marksRecords = [];
  const subjectMaxMarks = {}; // subject Name -> Maximum Marks (same value across every Class that shares this Subjects-sheet row)

  classNums.forEach(classNum => {
    const subjects = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.name), exam); // Markscode.gs
    if (subjects.length === 0) return;
    subjects.forEach(s => { subjectMaxMarks[s.name] = s.maxMarks; });

    const sheet = ss.getSheetByName(marksSheetName_(classNum)); // Markscode.gs
    if (!sheet) return;
    const values = sheet.getDataRange().getValues();
    const headers = values[0] || [];
    const col = {};
    headers.forEach((h, i) => { col[h] = i; });
    if (col['Exam ID'] === undefined) return;

    values.slice(1).forEach(r => {
      if (String(r[col['Exam ID']] || '').trim() !== examId) return;
      if (normalizeCode_(r[col['School Code']]) !== targetSchool) return;
      const studentId = normalizeCode_(r[col['Student ID']]);
      const info = studentInfoById[studentId];
      subjects.forEach(s => {
        const ci = col[s.name];
        if (ci === undefined) return;
        const v = r[ci];
        if (v === '' || v === null || v === undefined) return;
        marksRecords.push({
          classNum: classNum,
          name: String((info && info.name) || r[col['Student Name']] || '').trim(),
          category: socialCategoryLabel_(info ? info.socialCategory : ''),
          gender: genderLabel_(info ? info.gender : r[col['Gender']]),
          subject: s.name,
          marks: Number(v),
          maxMarks: s.maxMarks
        });
      });
    });
  });

  const subjectNames = Object.keys(subjectMaxMarks).sort();

  // ---- Per-subject marks histogram: same 5 fixed percentage bands as
  // Grade Distribution Across Exams (GRADE_BANDS_/gradeBandForPercentage_,
  // below in this file) - not equal marks-width buckets - so a bar's
  // color AND position mean the same thing in both charts, not just look
  // similarly colored (2026-09-01, per explicit request). GRADE_BANDS_ is
  // declared further down this file, but Apps Script evaluates every
  // top-level const in the whole project before any function actually
  // runs, so it's already available here by call time - same convention
  // already used throughout this codebase (many helpers are referenced
  // before their own declaration further down the file).
  const histograms = {};
  subjectNames.forEach(name => {
    const max = subjectMaxMarks[name];
    const countByKey = {};
    GRADE_BANDS_.forEach(b => { countByKey[b.key] = 0; });
    marksRecords.filter(r => r.subject === name).forEach(r => {
      const pct = (r.marks / max) * 100;
      countByKey[gradeBandForPercentage_(pct).key]++;
    });
    histograms[name] = GRADE_BANDS_.map(b => ({ label: b.label, count: countByKey[b.key] }));
  });

  // ---- Subject-wise average marks, by Grade / Category / Gender ----
  function avg_(records) {
    if (!records.length) return null;
    return Math.round((records.reduce((a, r) => a + r.marks, 0) / records.length) * 100) / 100;
  }
  function subjectAverages_(records) {
    const bySubject = {};
    subjectNames.forEach(name => { bySubject[name] = avg_(records.filter(r => r.subject === name)); });
    bySubject.Total = avg_(records);
    return bySubject;
  }

  const averagesByGrade = {};
  classNums.forEach(c => { averagesByGrade[c] = subjectAverages_(marksRecords.filter(r => r.classNum === c)); });

  const categories = Array.from(new Set(marksRecords.map(r => r.category))).sort();
  const averagesByCategory = {};
  categories.forEach(cat => { averagesByCategory[cat] = subjectAverages_(marksRecords.filter(r => r.category === cat)); });

  const genders = Array.from(new Set(marksRecords.map(r => r.gender))).sort();
  const averagesByGender = {};
  genders.forEach(g => { averagesByGender[g] = subjectAverages_(marksRecords.filter(r => r.gender === g)); });
  averagesByGender.All = subjectAverages_(marksRecords);

  // ---- Low performers per subject (below LOW_PERFORMANCE_FRACTION_ of that subject's Maximum Marks) ----
  const lowPerformers = {};
  subjectNames.forEach(name => {
    const list = marksRecords
      .filter(r => r.subject === name && r.marks < r.maxMarks * LOW_PERFORMANCE_FRACTION_)
      .map(r => ({ classNum: r.classNum, name: r.name, marks: r.marks, maxMarks: r.maxMarks }));
    list.sort((a, b) => (Number(a.classNum) - Number(b.classNum)) || a.name.localeCompare(b.name));
    lowPerformers[name] = list;
  });

  return {
    schoolName: schoolMeta.name,
    examName: exam.name,
    demographics: { byCategory: byCategory, byGender: byGender },
    classStrength: classNums.map(c => ({ classNum: c, count: classStrengthMap[c] || 0 })),
    subjects: subjectNames.map(name => ({ name: name, maxMarks: subjectMaxMarks[name] })),
    histograms: histograms,
    averagesByGrade: averagesByGrade,
    averagesByCategory: averagesByCategory,
    averagesByGender: averagesByGender,
    lowPerformers: lowPerformers
  };
}

// ============================================================
// GRADE DISTRIBUTION ACROSS EXAMS - a second dashboard view, per Subject
// instead of per Exam: fixed percentage-based performance bands (same 5
// bands regardless of exam or subject, DIET Chamba's own reporting
// convention), one row per Exam this Subject was actually offered in.
// Complements getSchoolDashboard's marks-range histograms (which are per-
// Exam, one row per Subject) with the orthogonal view - per-Subject, one
// row per Exam - so a trend across Test 1-4 (or however many exams exist)
// is visible for a single Subject at a glance.
// ============================================================

/** Fixed performance bands (percentage of a subject's own Maximum Marks) - low to high, same 5 for every Exam/Subject. */
const GRADE_BANDS_ = [
  { key: 'needAttention', label: 'Need Attention (0-35%)', min: 0, max: 35 },
  { key: 'progressing', label: 'Progressing (35-50%)', min: 35, max: 50 },
  { key: 'satisfactory', label: 'Satisfactory (50-60%)', min: 50, max: 60 },
  { key: 'veryGood', label: 'Very Good (60-75%)', min: 60, max: 75 },
  { key: 'excellent', label: 'Excellent (75-100%)', min: 75, max: 101 } // 101, not 100, so a perfect score still lands inside this band rather than falling through every range
];

function gradeBandForPercentage_(pct) {
  for (let i = 0; i < GRADE_BANDS_.length; i++) {
    if (pct >= GRADE_BANDS_[i].min && pct < GRADE_BANDS_[i].max) return GRADE_BANDS_[i];
  }
  return GRADE_BANDS_[GRADE_BANDS_.length - 1];
}

/**
 * PUBLIC (google.script.run) endpoint - the Dashboard's "Grade Distribution
 * Across Exams" section, one Subject at a time (picked via the same pill
 * pattern the Dashboard's own subject list already uses). Access-checked
 * and Class-scoped exactly like getSchoolDashboard above (same
 * reportableSchoolCodes_/Teacher-Assigned-Classes rules) - this just spans
 * every active Exam that actually offers this Subject somewhere in scope,
 * instead of the one Exam getSchoolDashboard is called with.
 */
function getSubjectGradeDistribution(email, emailToken, whatsappToken, schoolCode, subjectName) {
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

  const roster = getActiveStudentsForSchool_(schoolCode) // Markscode.gs, cached
    .filter(s => !classRestriction || classRestriction.indexOf(s.classNum) !== -1);
  const classNums = Array.from(new Set(roster.map(s => s.classNum))).filter(isValidClassNum_); // Markscode.gs
  if (classNums.length === 0) return { subjectName: subjectName, exams: [] };

  const ss = getDataSpreadsheetForSchool_(schoolCode); // Markscode.gs
  const targetSchool = normalizeCode_(schoolCode);
  const exams = getActiveExams(); // Markscode.gs

  const results = [];
  exams.forEach(exam => {
    let subjectOfferedSomewhere = false;
    const bandCounts = {};
    GRADE_BANDS_.forEach(b => { bandCounts[b.key] = 0; });

    classNums.forEach(classNum => {
      const subjects = filterSubjectsForExam_(getSubjectsForClassExam_(classNum, exam.name), exam); // Markscode.gs
      const subj = subjects.find(s => s.name === subjectName);
      if (!subj) return;
      subjectOfferedSomewhere = true;

      const sheet = ss.getSheetByName(marksSheetName_(classNum)); // Markscode.gs
      if (!sheet) return;
      const values = sheet.getDataRange().getValues();
      const headers = values[0] || [];
      const col = {};
      headers.forEach((h, i) => { col[h] = i; });
      if (col['Exam ID'] === undefined || col[subj.name] === undefined) return;

      values.slice(1).forEach(r => {
        if (String(r[col['Exam ID']] || '').trim() !== exam.examId) return;
        if (normalizeCode_(r[col['School Code']]) !== targetSchool) return;
        const v = r[col[subj.name]];
        if (v === '' || v === null || v === undefined) return;
        const pct = (Number(v) / subj.maxMarks) * 100;
        bandCounts[gradeBandForPercentage_(pct).key]++;
      });
    });

    if (!subjectOfferedSomewhere) return; // this Exam doesn't offer this Subject anywhere in scope - no row for it
    results.push({
      examId: exam.examId,
      examName: exam.name,
      bands: GRADE_BANDS_.map(b => ({ key: b.key, label: b.label, count: bandCounts[b.key] })),
      total: GRADE_BANDS_.reduce((sum, b) => sum + bandCounts[b.key], 0)
    });
  });

  return { subjectName: subjectName, exams: results };
}
