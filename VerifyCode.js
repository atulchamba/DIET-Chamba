/**
 * ============================================================
 * RESPONSE VERIFICATION (VerifyCode.gs)
 * ============================================================
 * For any survey with "Require Verification" turned on (see Builder.html/
 * BuilderCode.gs), every response starts as Pending and must be reviewed
 * and approved before it counts as final. There's no separate "Verifier"
 * role to assign; ELIGIBILITY is computed dynamically per response, from
 * whoever's logged in right now.
 *
 * WHO CAN VERIFY A GIVEN RESPONSE: routing is entirely data-driven off the
 * real Teachers roster now (the old "Hierarchy" sheet rank/seniority system
 * has been retired). The responder's own Designation/Role is normalized to
 * a Staff_Type (normalizeToStaffType_, RegisterCode.gs - handles both a
 * still-pending self-claim, which is already a raw Staff_Type, and an
 * existing approved person's human-readable Designation), then looked up in
 * "StaffTypeApprover" (School_Category_Code | Staff Type | Approver -
 * getApproverForStaffType_, RegisterCode.gs) against the RESPONDER'S OWN
 * school's Category, giving the human-readable Designation of whoever
 * should approve them. A candidate qualifies if their own Designation/Role
 * matches that, AND their location coverage includes the responder's
 * recorded Block/School - same "School Code assignment(s) present ->
 * restrict to those schools; else Block(s) present -> restrict to those
 * blocks; else district-wide" convention Marks Collection's canView_
 * already uses (Markscode.gs, getRoleScope_/getSchoolAssignment_). See
 * isApproverMatch_ below for the single shared implementation of this
 * whole rule - findApproversFor_ and the verifier-eligibility checks below
 * it are just two different callers of the same check (search for
 * candidates vs. check one specific candidate).
 *
 * If the responder's Designation/Role doesn't resolve to any Staff_Type at
 * all (an administrative-tier post - District Administrator, Block
 * Officer, Survey Creator, Super User - none of which come through
 * self-registration or have a Teachers-sheet equivalent), or nobody
 * qualifying exists within coverage (a vacant post, or nobody entered in
 * Responders yet), that response has no eligible verifier at all and stays
 * pending - the same "unfilled post, tolerated" outcome this project
 * already accepts elsewhere.
 *
 * VERIFYING: the approver can directly edit the responder's answers (not
 * just approve/reject) before marking it Verified - see saveVerification.
 * For "Finish Registering" specifically, the edited Designation is
 * restricted to a Staff_Type recognized under the APPROVER'S OWN
 * School_Category_Code (getStaffTypesForCategory_, RegisterCode.gs) - this
 * is what replaces the old Hierarchy seniority guard. The response row's
 * Verification Status/Verified By/Verified At columns (added only for a
 * Require-Verification survey - see getOrCreateResponseTabInSpreadsheet_,
 * SurveysCode.gs) track the outcome.
 */

function requireVerifierAccess_(email, emailToken, whatsappSessionToken) {
  if (!isEmailVerified_(email, emailToken)) {
    throw new Error('Please verify your Email ID first.');
  }
  if (!getVerifiedWhatsAppSession_(whatsappSessionToken, email)) {
    throw new Error('Please verify your WhatsApp number first.');
  }
}

/**
 * The human-readable Designation(s) that should approve a response
 * recorded with this Designation/Role/SchoolCode - the expensive half of
 * the approver-matching rule (getSchoolCategoryCode_/normalizeToStaffType_/
 * getApproverForStaffType_ each do a real sheet read). Deliberately split
 * out from candidateMatchesApprover_ below so callers that check MANY
 * candidates against the SAME responder (findApproversFor_, scanning every
 * person in Responders) compute this ONCE and reuse it, instead of
 * redoing 3 full-sheet reads per candidate - initially this was inlined
 * directly in isApproverMatch_ and called once per Responders row, which
 * made a single survey submission's approver lookup take one to several
 * seconds PER PERSON on the district roster.
 *
 * Returns [] if the responder has no recorded School Code (can't resolve a
 * School_Category_Code, so there's no StaffTypeApprover lookup to even
 * attempt), or if none of the responder's Designation/Role values resolve
 * to a Staff_Type at all - the accepted administrative-tier gap described
 * in this file's header comment.
 *
 * Uses getStaffTypeLabel_ (RegisterCode.gs), not a bare
 * translateStaffTypeToDesignation_ call, to turn the Approver's raw
 * Staff_Type into a display label - an Approver value that isn't a
 * Teachers-sheet-coded post at all (an administrative title like "BEEO" or
 * "BPO" - a Role, not a Designation, per DIET Chamba's own org chart) has
 * no dictionary translation and would otherwise silently resolve to '',
 * which this function's `if (label && ...)` check would then just as
 * silently drop - the exact bug that made a Head Teacher's "approve via
 * BEEO" row do nothing at all. getStaffTypeLabel_'s fallback (use the raw
 * value itself when there's no translation) fixes that.
 */
function resolveApproverDesignations_(responderDesignations, responderRoles, responderSchoolCode) {
  const schoolCategoryCode = responderSchoolCode ? getSchoolCategoryCode_(responderSchoolCode) : ''; // Markscode.gs

  const responderValues = [].concat(responderDesignations || [], responderRoles || []);
  const approverDesignations = [];
  responderValues.forEach(v => {
    let approverStaffType = '';
    if (schoolCategoryCode) {
      const staffType = normalizeToStaffType_(v, schoolCategoryCode); // RegisterCode.gs
      if (staffType) approverStaffType = getApproverForStaffType_(schoolCategoryCode, staffType); // RegisterCode.gs
    }
    // No school-based match (most commonly: an administrative-tier post
    // like BEEO/BPO with no School Code at all, so no School_Category_Code
    // to key off) - fall back to matching StaffTypeApprover's Staff Type
    // column directly against v, ignoring category. Safe for real teachers
    // too: their v is a translated human label ("Trained Graduate Teacher
    // (TGT)"), which never equals a StaffTypeApprover row's raw coded
    // Staff Type ("19-TGT (M)"), so this can only ever match posts that are
    // literally typed into StaffTypeApprover as their own Staff Type.
    if (!approverStaffType) approverStaffType = getApproverForStaffTypeAnyCategory_(v); // RegisterCode.gs
    if (!approverStaffType) return;
    const label = getStaffTypeLabel_(approverStaffType, schoolCategoryCode); // RegisterCode.gs
    if (label && !approverDesignations.includes(label)) approverDesignations.push(label);
  });
  return approverDesignations;
}

/**
 * Cheap half of the approver-matching rule - no sheet reads, safe to call
 * once per candidate in a loop. True if `candidate` (their own Designation/
 * Role/Block/SchoolCodes, from a Responders row) holds one of the
 * precomputed `approverDesignations` (resolveApproverDesignations_ above),
 * AND their location coverage includes the responder's recorded Block/
 * School.
 */
function candidateMatchesApprover_(candidateDesignations, candidateRoles, candidateBlocks, candidateSchoolCodes,
                                    approverDesignations, responderBlock, responderSchoolCode) {
  const candidateValues = [].concat(candidateDesignations || [], candidateRoles || []).map(v => String(v || '').trim().toLowerCase());
  const isDesignatedApprover = approverDesignations.some(d => candidateValues.includes(d.trim().toLowerCase()));
  if (!isDesignatedApprover) return false;

  if (candidateSchoolCodes && candidateSchoolCodes.length > 0) {
    return candidateSchoolCodes.includes(normalizeCode_(responderSchoolCode)); // Markscode.gs
  }
  if (candidateBlocks && candidateBlocks.length > 0) {
    return candidateBlocks.some(b => String(b).trim().toLowerCase() === String(responderBlock || '').trim().toLowerCase());
  }
  return true; // no School Code and no Block on file for this candidate at all - district-wide
}

/**
 * Every person in Responders, grouped by email (union across every row a
 * person has, same convention getRoleScope_/getEmailRoleMap_ already use) -
 * shaped for candidateMatchesApprover_'s candidate-side parameters. Built
 * ONCE per top-level call (findApproversFor_, getPendingVerificationsForVerifier)
 * and reused for every candidate/response checked within that call, rather
 * than re-reading the sheet per check - see resolveApproverDesignations_'s
 * comment for why a per-item full-sheet read was a real, live performance
 * bug here before.
 */
function buildResponderRosterByEmail_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return {};

  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  const idxName = headers.indexOf('Teaching_Staff_Name');
  const idxDesignation = headers.indexOf(CONFIG.COL_DESIGNATION);
  const idxRole = headers.indexOf(CONFIG.COL_ROLE);
  const idxSchool = findColumnIndexCI_(headers, 'UDISE_CODE');
  const idxBlock = findColumnIndexCI_(headers, 'Block_Name_&_Code'); // whitespace-tolerant, matches getRoleScope_'s own convention
  const idxPendingApproval = headers.indexOf(CONFIG.COL_PENDING_APPROVAL);
  if (idxEmail === -1) return {};

  const byEmail = {};
  values.slice(CONFIG.HEADER_ROW).forEach(r => {
    const rEmail = String(r[idxEmail] || '').trim().toLowerCase();
    if (!rEmail) return;
    // Excludes mintTestLogin's throwaway rows (Auth.gs - always
    // "test.login+...@test.invalid", a domain reserved by RFC 2606 for
    // exactly this, so this can never collide with a real responder's
    // address) from ever being discovered as a candidate approver here.
    // Doesn't affect a tester's own ability to log in and act on THEIR OWN
    // eligible pending items - the acting verifier's identity comes from
    // getRoleScope_ (getVerifierIdentity_), not this roster; this only
    // keeps a forgotten test row from silently counting as a genuine
    // "someone holds this post" signal for escalation, or being listed to
    // a real responder as who's reviewing their submission.
    if (rEmail.endsWith('@test.invalid')) return;
    if (idxPendingApproval !== -1 && parseYesNo_(r[idxPendingApproval], false)) return; // self-registered, not yet reviewed - can't approve anyone yet either
    if (!byEmail[rEmail]) byEmail[rEmail] = { email: rEmail, name: '', designations: [], roles: [], blocks: [], schoolCodes: [] };
    const entry = byEmail[rEmail];
    if (!entry.name && idxName !== -1 && r[idxName]) entry.name = String(r[idxName]).trim();
    if (idxDesignation !== -1) parseResponderRoleList_(r[idxDesignation]).forEach(v => { if (!entry.designations.includes(v)) entry.designations.push(v); });
    if (idxRole !== -1) parseResponderRoleList_(r[idxRole]).forEach(v => { if (!entry.roles.includes(v)) entry.roles.push(v); });
    const rowBlock = idxBlock !== -1 ? String(r[idxBlock] || '').trim().toLowerCase() : '';
    if (rowBlock && !entry.blocks.includes(rowBlock)) entry.blocks.push(rowBlock);
    const rowSchool = idxSchool !== -1 ? normalizeCode_(r[idxSchool]) : '';
    if (rowSchool && !entry.schoolCodes.includes(rowSchool)) entry.schoolCodes.push(rowSchool);
  });
  return byEmail;
}

// Guards resolveEffectiveApproverDesignations_'s escalation loop below
// against looping forever on a self-referencing StaffTypeApprover row.
const MAX_APPROVER_ESCALATION_HOPS_ = 5;

/**
 * resolveApproverDesignations_, but escalates past a resolved title when
 * NOBODY other than the responder themselves currently holds it within the
 * responder's location coverage - e.g. a Principal who also holds the
 * block's BPO role, where BPO is the routing table's designated approver
 * for Principal-tier submissions at their OWN school: without this, that
 * Principal would be their own (and only) qualifying approver. Escalates
 * by treating the unusable title as the new thing to resolve an approver
 * FOR (same StaffTypeApprover lookup, one more hop), repeating until some
 * non-self candidate qualifies or MAX_APPROVER_ESCALATION_HOPS_ is hit.
 *
 * `byEmail` is a roster map from buildResponderRosterByEmail_ - callers
 * that check many things against the same responder (findApproversFor_,
 * or getPendingVerificationsForVerifier looping over many pending
 * responses) should build it once and reuse it here rather than re-reading
 * Responders per call.
 */
function resolveEffectiveApproverDesignations_(byEmail, responderDesignations, responderRoles, responderSchoolCode, responderEmail, responderBlock) {
  const selfEmail = String(responderEmail || '').trim().toLowerCase();
  let currentDesignations = responderDesignations;
  let currentRoles = responderRoles;
  for (let hop = 0; hop < MAX_APPROVER_ESCALATION_HOPS_; hop++) {
    const approverDesignations = resolveApproverDesignations_(currentDesignations, currentRoles, responderSchoolCode);
    if (approverDesignations.length === 0) return [];
    const hasNonSelfMatch = Object.keys(byEmail).some(key => {
      if (key === selfEmail) return false;
      const entry = byEmail[key];
      return candidateMatchesApprover_(entry.designations, entry.roles, entry.blocks, entry.schoolCodes, approverDesignations, responderBlock, responderSchoolCode);
    });
    if (hasNonSelfMatch) return approverDesignations;
    currentDesignations = approverDesignations;
    currentRoles = [];
  }
  // Hit the hop cap without ever finding a non-self candidate - either a
  // genuine StaffTypeApprover cycle (row A's approver is B, B's is A, ...)
  // or just a deep chain that legitimately never resolves. Logged so this
  // is distinguishable, in the Executions log, from "nothing configured at
  // all" (the ordinary approverDesignations.length === 0 case above) -
  // otherwise a real routing misconfiguration looks identical to a normal,
  // tolerated "unfilled post" outcome and nobody would ever notice it needs
  // a StaffTypeApprover fix.
  Logger.log('resolveEffectiveApproverDesignations_: hit MAX_APPROVER_ESCALATION_HOPS_ (' + MAX_APPROVER_ESCALATION_HOPS_ +
    ') without finding a non-self approver for responder "' + responderEmail + '" (School Code "' + responderSchoolCode +
    '") - check StaffTypeApprover for a self-referencing or cyclic Approver chain starting from Designation/Role: ' +
    JSON.stringify(responderDesignations) + ' / ' + JSON.stringify(responderRoles));
  return [];
}

/**
 * True if `candidate` (their own Designation/Role/Block/SchoolCodes/Email,
 * from a Responders row) is the correct approver for a response recorded
 * with `responderDesignations`/`responderRoles`/`responderBlock`/
 * `responderSchoolCode`/`responderEmail`. This is the single shared rule
 * described in this file's header comment. Never matches a candidate
 * against their own submission (see resolveEffectiveApproverDesignations_'s
 * comment for why that's a real, not just theoretical, case) - `byEmail`
 * (buildResponderRosterByEmail_) is needed to determine whether escalating
 * past a self-match is warranted.
 */
function isApproverMatch_(candidateDesignations, candidateRoles, candidateBlocks, candidateSchoolCodes, candidateEmail,
                           responderDesignations, responderRoles, responderBlock, responderSchoolCode, responderEmail, byEmail) {
  if (String(candidateEmail || '').trim().toLowerCase() === String(responderEmail || '').trim().toLowerCase()) return false;
  const approverDesignations = resolveEffectiveApproverDesignations_(byEmail, responderDesignations, responderRoles, responderSchoolCode, responderEmail, responderBlock);
  if (approverDesignations.length === 0) return false;
  return candidateMatchesApprover_(candidateDesignations, candidateRoles, candidateBlocks, candidateSchoolCodes, approverDesignations, responderBlock, responderSchoolCode);
}

/**
 * Finds who would see a response with this claimed Designation/Role/Email
 * and Block/School in their own Pending Verifications list -
 * isApproverMatch_ above, run in REVERSE: instead of "can THIS candidate
 * approve responses", "who can approve THIS response". Used right after a
 * Require-Verification survey is submitted, to tell the responder who's
 * actually going to review it (see submitSurveyResponse, SurveysCode.gs),
 * not just eligibility checks. `email` is the RESPONDER's own email - used
 * only to exclude them from their own list of approvers (and to decide
 * whether resolveEffectiveApproverDesignations_ needs to escalate).
 */
function findApproversFor_(designations, roles, block, schoolCode, email) {
  const byEmail = buildResponderRosterByEmail_();
  const approverDesignations = resolveEffectiveApproverDesignations_(byEmail, designations, roles, schoolCode, email, block);
  if (approverDesignations.length === 0) return [];

  const selfEmail = String(email || '').trim().toLowerCase();
  const approvers = [];
  Object.keys(byEmail).forEach(key => {
    if (key === selfEmail) return;
    const entry = byEmail[key];
    if (!candidateMatchesApprover_(entry.designations, entry.roles, entry.blocks, entry.schoolCodes, approverDesignations, block, schoolCode)) return;
    approvers.push({ email: entry.email, name: entry.name, designation: entry.designations[0] || entry.roles[0] || '' });
  });

  return approvers;
}

/**
 * Optional safety net (reuses the same SELF_REGISTER_NOTIFY_EMAIL Script
 * Property notifyAdminOfPendingRegistration_ uses, RegisterCode.gs) - fires
 * whenever a Require-Verification response resolves to ZERO eligible
 * approvers (findApproversFor_ returned []), for ANY survey, not just
 * "Finish Registering". Without this, a response with no eligible approver
 * - most commonly a Responders row with a blank/wrong School Code (this
 * project has documented history of exactly that data gap), or a
 * StaffTypeApprover escalation hop-cap/cycle exhaustion (see
 * resolveEffectiveApproverDesignations_'s log line for that case) - sits
 * Pending forever with nobody ever notified, since Verify's own pending-list
 * logic has no eligible verifier to surface it to in the first place. Silent
 * no-op if the property isn't set, same convention as every other optional
 * admin-notify feature here.
 */
function notifyAdminOfUnroutableResponse_(surveyId, email, designationOrRole, schoolCode) {
  const notifyEmail = PropertiesService.getScriptProperties().getProperty('SELF_REGISTER_NOTIFY_EMAIL');
  if (!notifyEmail) return;
  try {
    MailApp.sendEmail({
      to: notifyEmail,
      subject: 'Unroutable response - no eligible approver (' + CONFIG.APP_TITLE + ')',
      body: 'A response to data collection "' + surveyId + '" has no eligible approver and will sit Pending indefinitely unless someone reviews it by hand:\n\n' +
        'Email: ' + email + '\nDesignation/Role: ' + (designationOrRole || '(none)') + '\nSchool Code: ' + (schoolCode || '(none given)') + '\n\n' +
        'This usually means either a blank/wrong School Code on this responder, or nobody in Responders currently holds ' +
        'the Designation StaffTypeApprover routes this to within their location coverage - check the Executions log for a ' +
        'more specific reason if resolveEffectiveApproverDesignations_ logged one. Open the response directly in its ' +
        'response spreadsheet to review/approve it manually in the meantime.'
    });
  } catch (e) {
    Logger.log('notifyAdminOfUnroutableResponse_ failed: ' + e);
  }
}

/**
 * The logged-in verifier's own Designation/Role/Block/SchoolCode data,
 * shaped for isApproverMatch_'s candidate-side parameters (reuses
 * getRoleScope_, MarksCode.gs - the same source Marks Collection's own
 * scoping already draws from). Returns null if they have no Responders row
 * at all (nothing they hold matches anything - such a person can't
 * approve anyone).
 */
function getVerifierIdentity_(email) {
  const scope = getRoleScope_(email); // MarksCode.gs
  if (!scope || scope.roles.length === 0) return null;
  return {
    email: scope.email,
    name: scope.name,
    designations: scope.designations,
    roles: scope.assignedRoles,
    blocks: scope.blocks.map(b => b.toLowerCase()),
    schoolCodes: scope.schoolAssignments.map(s => normalizeCode_(s.schoolCode)) // Markscode.gs
  };
}

/**
 * Lists every pending response, across every Require-Verification
 * survey, that this verifier is eligible to review (isApproverMatch_
 * above) - senior to the responder's recorded post, and within the
 * verifier's location coverage. Each entry identifies the response by
 * (surveyId, rowNumber) - safe to use as a stable identifier here since
 * responses are only ever appended (never inserted/reordered), so a row's
 * number never shifts once assigned. Returns a summary per response (not
 * the full answers - see getResponseForVerification for that, loaded on
 * demand when the verifier actually opens one).
 */
function getPendingVerificationsForVerifier(email, emailToken, whatsappSessionToken) {
  requireVerifierAccess_(email, emailToken, whatsappSessionToken);

  const verifier = getVerifierIdentity_(email);
  if (!verifier) return [];

  // Built once, reused for every pending response checked below -
  // resolveEffectiveApproverDesignations_'s escalation check needs the
  // whole roster, not just this one verifier.
  const byEmail = buildResponderRosterByEmail_();

  const surveysSheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const surveyValues = surveysSheet.getDataRange().getValues();
  const surveyHeaders = surveyValues[CONFIG.HEADER_ROW - 1];
  const idxSurveyId = surveyHeaders.indexOf('SurveyID');
  const idxSurveyName = surveyHeaders.indexOf('Survey Name');
  const idxTitle = surveyHeaders.indexOf('Title');
  const idxRequireVerification = surveyHeaders.indexOf('Require Verification');
  if (idxSurveyId === -1 || idxRequireVerification === -1) return []; // no Require Verification column at all - nothing to check

  const surveyIds = surveyValues.slice(CONFIG.HEADER_ROW)
    .filter(r => r[idxSurveyId] && parseYesNo_(r[idxRequireVerification], false))
    .map(r => ({
      surveyId: String(r[idxSurveyId]).trim(),
      name: (idxTitle !== -1 && r[idxTitle]) ? String(r[idxTitle]).trim() : String(r[idxSurveyName] || '').trim()
    }));

  const results = [];
  surveyIds.forEach(s => {
    const sheet = getOrCreateSurveyResponseSheet_(s.surveyId, null);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const idxTimestamp = headers.indexOf('Timestamp');
    const idxEmail = headers.indexOf("Responder's Email");
    const idxDesignation = headers.indexOf("Responder's Designation");
    const idxRole = headers.indexOf("Responder's Role");
    const idxBlock = headers.indexOf("Responder's Block");
    const idxSchoolCode = headers.indexOf("Responder's School Code");
    const idxStatus = headers.indexOf('Verification Status');
    if (idxStatus === -1) return; // sheet predates this survey's Require Verification being turned on

    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    data.forEach((r, i) => {
      const status = String(r[idxStatus] || '').trim();
      if (status) return; // already verified (or any other non-blank status) - not pending

      const designations = String(r[idxDesignation] || '').split(';').map(s => s.trim()).filter(Boolean);
      const roles = String(r[idxRole] || '').split(';').map(s => s.trim()).filter(Boolean);
      const responderEmail = idxEmail !== -1 ? String(r[idxEmail] || '') : '';
      if (!isApproverMatch_(verifier.designations, verifier.roles, verifier.blocks, verifier.schoolCodes, verifier.email,
                             designations, roles, r[idxBlock], r[idxSchoolCode], responderEmail, byEmail)) return;

      results.push({
        surveyId: s.surveyId,
        surveyName: s.name,
        rowNumber: i + 2, // 1-indexed sheet row (data starts at row 2)
        responderEmail: responderEmail,
        responderDesignation: designations.join(', '),
        responderRole: roles.join(', '),
        submittedAt: idxTimestamp !== -1 && r[idxTimestamp] ? Utilities.formatDate(new Date(r[idxTimestamp]), Session.getScriptTimeZone(), 'dd-MMM-yyyy HH:mm') : ''
      });
    });
  });

  return results;
}

/** Full detail for one pending response - loaded on demand when the verifier opens it from the list. Re-checks eligibility server-side (defense in depth). */
function getResponseForVerification(email, emailToken, whatsappSessionToken, surveyId, rowNumber) {
  requireVerifierAccess_(email, emailToken, whatsappSessionToken);

  const verifier = getVerifierIdentity_(email);
  if (!verifier) throw new Error('You are not authorised to verify any responses.');

  const sheet = getOrCreateSurveyResponseSheet_(surveyId, null);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];

  const idxDesignation = headers.indexOf("Responder's Designation");
  const idxRole = headers.indexOf("Responder's Role");
  const idxBlock = headers.indexOf("Responder's Block");
  const idxSchoolCode = headers.indexOf("Responder's School Code");
  const idxEmail = headers.indexOf("Responder's Email");
  const idxStatus = headers.indexOf('Verification Status');
  if (idxStatus === -1 || String(row[idxStatus] || '').trim()) {
    throw new Error('This response is no longer pending - it may have already been verified.');
  }

  const designations = String(row[idxDesignation] || '').split(';').map(s => s.trim()).filter(Boolean);
  const roles = String(row[idxRole] || '').split(';').map(s => s.trim()).filter(Boolean);
  const responderEmail = idxEmail !== -1 ? String(row[idxEmail] || '') : '';
  const byEmail = buildResponderRosterByEmail_();
  if (!isApproverMatch_(verifier.designations, verifier.roles, verifier.blocks, verifier.schoolCodes, verifier.email,
                         designations, roles, row[idxBlock], row[idxSchoolCode], responderEmail, byEmail)) {
    throw new Error('You are not this responder\'s approver, so you cannot verify this response.');
  }

  const def = getSurveyDefinition(surveyId); // SurveysCode.gs - cached; saveSurveyFromBuilder already clears it on every edit
  const fixedColumnCount = responseFixedColumnCount_(headers); // SurveysCode.gs
  const isRegisterSurvey = surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID; // RegisterCode.gs
  // Approver may only approve "Finish Registering" INTO a Staff_Type
  // recognized under their OWN School_Category_Code (getStaffTypesForCategory_,
  // RegisterCode.gs) - replaces the retired Hierarchy seniority guard, per
  // DIET Chamba's own call. Uses the verifier's first School Code if they
  // have more than one on file.
  const verifierSchoolCode = verifier.schoolCodes.length ? verifier.schoolCodes[0] : '';
  const verifierCategory = verifierSchoolCode ? getSchoolCategoryCode_(verifierSchoolCode) : null; // Markscode.gs
  const allowedDesignations = verifierCategory
    ? getStaffTypesForCategory_(verifierCategory).map(st => translateStaffTypeToDesignation_(st, verifierCategory)).filter(Boolean) // RegisterCode.gs
    : [];
  const answers = def.questions.map((q, i) => {
    const value = row[fixedColumnCount + i] || '';
    let options = q.options;
    if (isRegisterSurvey && q.questionId === REGISTER_SURVEY_CONFIG.Q_DESIGNATION) {
      // The current self-claimed value is always kept in the list even if
      // it wouldn't otherwise pass - defensive (a StaffTypeApprover edit
      // after submission, say) rather than expected to ever actually add
      // anything, since it's already valid by construction of the routing
      // that surfaced this response to THIS approver in the first place.
      options = q.options.filter(o => allowedDesignations.some(d => d.toLowerCase() === o.toLowerCase()));
      if (value && !options.includes(value)) options = options.concat([value]);
    }
    return { questionId: q.questionId, question: q.question, type: q.type, options: options, value: value };
  });

  return {
    surveyId: surveyId,
    surveyName: def.name,
    rowNumber: rowNumber,
    responderEmail: String(row[headers.indexOf("Responder's Email")] || ''),
    responderDesignation: designations.join(', '),
    responderRole: roles.join(', '),
    answers: answers
  };
}

/** Saves the verifier's (possibly edited) answers back into the response row, and marks it Verified. Re-checks eligibility server-side one more time, right before writing - the response could theoretically have been verified by someone else in the meantime. */
/**
 * Shared setup for both saveVerification and rejectResponse - loads the
 * sheet/headers/row, confirms it's genuinely still pending, and re-checks
 * eligibility (defense in depth - the response could theoretically have
 * been actioned by someone else in the meantime). Returns { ok: true,
 * sheet, headers, row, fixedColumnCount, idxStatus, idxVerifiedBy,
 * idxVerifiedAt, idxComment } on success, or { ok: false, message } on
 * any failure - the caller returns that message directly as its error.
 */
function loadAndCheckPendingResponse_(email, surveyId, rowNumber) {
  const verifier = getVerifierIdentity_(email);
  if (!verifier) return { ok: false, message: 'You are not authorised to verify any responses.' };

  const sheet = getOrCreateSurveyResponseSheet_(surveyId, null);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];

  const idxDesignation = headers.indexOf("Responder's Designation");
  const idxRole = headers.indexOf("Responder's Role");
  const idxBlock = headers.indexOf("Responder's Block");
  const idxSchoolCode = headers.indexOf("Responder's School Code");
  const idxEmail = headers.indexOf("Responder's Email");
  const idxStatus = headers.indexOf('Verification Status');
  const idxVerifiedBy = headers.indexOf('Verified By');
  const idxVerifiedAt = headers.indexOf('Verified At');
  const idxComment = headers.indexOf('Verification Comment');
  if (idxStatus === -1) return { ok: false, message: 'This data collection is not set up for verification.' };
  if (String(row[idxStatus] || '').trim()) return { ok: false, message: 'This response has already been actioned.' };

  const designations = String(row[idxDesignation] || '').split(';').map(s => s.trim()).filter(Boolean);
  const roles = String(row[idxRole] || '').split(';').map(s => s.trim()).filter(Boolean);
  const responderEmail = idxEmail !== -1 ? String(row[idxEmail] || '') : '';
  const byEmail = buildResponderRosterByEmail_();
  if (!isApproverMatch_(verifier.designations, verifier.roles, verifier.blocks, verifier.schoolCodes, verifier.email,
                         designations, roles, row[idxBlock], row[idxSchoolCode], responderEmail, byEmail)) {
    return { ok: false, message: 'You are not this responder\'s approver, so you cannot act on this response.' };
  }

  return {
    ok: true, sheet: sheet, headers: headers, row: row, verifier: verifier,
    fixedColumnCount: responseFixedColumnCount_(headers), // SurveysCode.gs
    idxStatus: idxStatus, idxVerifiedBy: idxVerifiedBy, idxVerifiedAt: idxVerifiedAt, idxComment: idxComment
  };
}

function saveVerification(email, emailToken, whatsappSessionToken, surveyId, rowNumber, editedAnswers) {
  requireVerifierAccess_(email, emailToken, whatsappSessionToken);

  // Locked end-to-end (pending-check through every write below, including
  // the Responders-row creation for "Finish Registering" via
  // approveRegistration_) - without this, two approvers acting on the same
  // row near-simultaneously (or a double-click firing two requests) can
  // both pass loadAndCheckPendingResponse_'s "not yet actioned" check
  // before either one writes, producing a duplicate Responders row or two
  // conflicting verification writes to the same response row.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { status: 'error', message: 'Another approval action is already in progress for this response - please try again in a few seconds.' };
  }
  try {
    const check = loadAndCheckPendingResponse_(email, surveyId, rowNumber);
    if (!check.ok) return { status: 'error', message: check.message };

    // Approver may only approve "Finish Registering" INTO a Staff_Type
    // recognized under their OWN School_Category_Code - matches the option
    // list getResponseForVerification already restricts them to, but
    // re-checked here server-side since the client-sent editedAnswers can't
    // be trusted to have respected that. Replaces the retired Hierarchy
    // seniority guard, per DIET Chamba's own call ("the approver can approve
    // only the Staff Type of his School_Category_Code, will work as [the]
    // seniority check").
    if (surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID) {
      const verifierSchoolCode = check.verifier.schoolCodes.length ? check.verifier.schoolCodes[0] : '';
      const verifierCategory = verifierSchoolCode ? getSchoolCategoryCode_(verifierSchoolCode) : null; // Markscode.gs
      const allowedStaffTypes = verifierCategory ? getStaffTypesForCategory_(verifierCategory) : []; // RegisterCode.gs
      const finalDesignation = editedAnswers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION];
      const finalStaffType = finalDesignation ? normalizeToStaffType_(finalDesignation, verifierCategory) : ''; // RegisterCode.gs
      if (!finalStaffType || !allowedStaffTypes.includes(finalStaffType)) {
        return { status: 'error', message: 'You can only approve this person into a Staff Type recognised for your own School Category - "' + (finalDesignation || '(blank)') + '" is not.' };
      }
    }

    const def = getSurveyDefinition(surveyId); // SurveysCode.gs - cached; saveSurveyFromBuilder already clears it on every edit
    // Write the edited answers + Status/Verified By/Verified At in ONE
    // setValues() call instead of one setValue() per changed cell
    // (2026-09-01 perf fix) - this all runs while holding the app-wide
    // LockService lock above, so every extra round-trip here widens
    // contention for every OTHER lock-using operation in the project (marks
    // saves, other verifications, survey response-spreadsheet creation), not
    // just this request. Patches a COPY of check.row (rowToWrite), NOT
    // check.row itself - check.row is passed on, unmodified, to
    // approveRegistration_/applyProfileEditApproval_ below, which
    // deliberately read most fields (Name, Subjects, Classes, ...) from the
    // ORIGINAL self-claimed answers rather than any approver edit, with only
    // Designation/Role's FINAL values passed in separately - mutating
    // check.row in place here would silently feed edited answers into the
    // roster row for fields that are only ever meant to reach the response
    // sheet.
    const now = new Date();
    const rowToWrite = check.row.slice();
    def.questions.forEach((q, i) => {
      if (editedAnswers.hasOwnProperty(q.questionId)) {
        rowToWrite[check.fixedColumnCount + i] = editedAnswers[q.questionId];
      }
    });
    rowToWrite[check.idxStatus] = 'Verified';
    if (check.idxVerifiedBy !== -1) rowToWrite[check.idxVerifiedBy] = email;
    if (check.idxVerifiedAt !== -1) rowToWrite[check.idxVerifiedAt] = now;
    check.sheet.getRange(rowNumber, 1, 1, rowToWrite.length).setValues([rowToWrite]);

    // Ordinary verification only ever marks a response Verified - it has no
    // opinion on the roster. "Finish Registering" is the one survey where
    // being Verified actually MEANS something beyond the response itself:
    // this is the ONE moment a Responders row for this person gets created
    // at all. See approveRegistration_, RegisterCode.gs.
    if (surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID) {
      // Use the FINAL Designation/Role as the approver is leaving them (they
      // may have corrected the self-claimed answer right here before
      // approving) - not the original self-claim, which was only ever needed
      // to route this response to them in the first place. editedAnswers
      // always contains every field on screen (see Verify.html's save
      // handler), so these are populated whether or not the approver
      // actually touched them.
      //
      // "Edit My Profile" (2026-08-30) - a response row from that flow looks
      // exactly like an ordinary "Finish Registering" response (same
      // SurveyID, same columns; see handleEditProfileTap_/
      // applyProfileEditSafeFields_, Auth.gs/RegisterCode.gs), so the ONLY
      // way to tell them apart here is whether a Responders row for this
      // email already exists - which is also exactly the condition that
      // determines the right action: approveRegistration_ REFUSES to touch
      // a row that already exists (by design, so it can never accidentally
      // double-run this branch), so an edit needs its own UPDATE path
      // instead of that INSERT one.
      const registrantEmail = String((check.headers.indexOf("Responder's Email") !== -1 ? check.row[check.headers.indexOf("Responder's Email")] : '') || '').trim().toLowerCase();
      if (isEmailAlreadyRegistered_(registrantEmail)) { // RegisterCode.gs
        applyProfileEditApproval_(check.row, check.headers, email, now,
          editedAnswers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION], editedAnswers[REGISTER_SURVEY_CONFIG.Q_ROLE]); // RegisterCode.gs
      } else {
        approveRegistration_(check.row, check.headers, email, now,
          editedAnswers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION], editedAnswers[REGISTER_SURVEY_CONFIG.Q_ROLE]); // RegisterCode.gs
      }
    }

    logActivity_(ACTIVITY_TYPES.RESPONSE_VERIFIED, { // Utilities.gs - the APPROVER's identity, not the responder's
      email: check.verifier.email, name: check.verifier.name,
      designation: (check.verifier.designations || [])[0] || '',
      block: (check.verifier.blocks || [])[0] || '',
      schoolCode: (check.verifier.schoolCodes || [])[0] || '',
      details: 'Survey ' + surveyId + ', row ' + rowNumber
    });
    return { status: 'success' };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Rejects a pending response instead of approving it - for when it's
 * wrong in a way the reviewer can't reasonably fix themselves (missing
 * context only the original responder would know, a photo that needs
 * replacing, anything where guessing at a correction would be worse than
 * leaving it). Leaves the original answers completely untouched - if the
 * reviewer wants to fix it themselves instead, that's saveVerification's
 * job, not this one's. The comment is optional context for whoever looks
 * at the sheet later; nothing currently acts on it automatically (no
 * notification back to the responder - the sheet itself is the record).
 */
function rejectResponse(email, emailToken, whatsappSessionToken, surveyId, rowNumber, comment) {
  requireVerifierAccess_(email, emailToken, whatsappSessionToken);

  // Same race as saveVerification (see its comment) - lock the pending-check
  // and the write together so two near-simultaneous actions on the same row
  // can't both slip past the "not yet actioned" check.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { status: 'error', message: 'Another approval action is already in progress for this response - please try again in a few seconds.' };
  }
  try {
    const check = loadAndCheckPendingResponse_(email, surveyId, rowNumber);
    if (!check.ok) return { status: 'error', message: check.message };

    check.sheet.getRange(rowNumber, check.idxStatus + 1).setValue('Rejected');
    if (check.idxVerifiedBy !== -1) check.sheet.getRange(rowNumber, check.idxVerifiedBy + 1).setValue(email);
    if (check.idxVerifiedAt !== -1) check.sheet.getRange(rowNumber, check.idxVerifiedAt + 1).setValue(new Date());
    if (check.idxComment !== -1) check.sheet.getRange(rowNumber, check.idxComment + 1).setValue(comment || '');

    logActivity_(ACTIVITY_TYPES.RESPONSE_REJECTED, { // Utilities.gs - the APPROVER's identity, not the responder's
      email: check.verifier.email, name: check.verifier.name,
      designation: (check.verifier.designations || [])[0] || '',
      details: 'Survey ' + surveyId + ', row ' + rowNumber + (comment ? ' - ' + comment : '')
    });
    return { status: 'success' };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}