/**
 * ============================================================
 * SELF-REGISTRATION ONBOARDING (RegisterCode.gs)
 * ============================================================
 * For a teacher/school staff member whose data ISN'T available with us yet
 * (see CLAUDE.md's "Open Items"). Entry point is the "register <email>"
 * WhatsApp keyword (handleRegisterKeyword_, Auth.gs) - it emails an
 * instant-verify link straight at "Finish Registering" - an ORDINARY
 * Survey Engine survey (SurveyID REGISTER_SURVEY_CONFIG.SURVEY_ID), not a
 * bespoke page. It's listed in Surveys, its questions live in Questions,
 * and it's fully editable via Builder like any other survey - see
 * setupRegisterSurvey_ below for the one-time (idempotent) setup that
 * creates it.
 *
 * NOTHING is written to the Responders roster until an immediate senior
 * actually approves this person - not at "register email" time, not at
 * "Finish Registering" submission time. From the moment someone messages
 * "register email" until their senior clicks Approve, every trace of them
 * (email, WhatsApp number, self-claimed Designation/Role, School, Name,
 * Subjects, Classes) lives ONLY in this survey's own response row
 * (Responses_Register - see getOrCreateSurveyResponseSheet_, SurveysCode.gs).
 * That's deliberate: an unapproved claim about who someone is has no
 * business sitting in the same roster that drives real system access, even
 * as a blank/Pending row. A Responders row for them is created exactly
 * once, by approveRegistration_ below.
 *
 * Two small pieces of glue are what make an ordinary survey work for this
 * unusual purpose - everything else (rendering, OTP verification, the
 * Location picker, answer validation, the response sheet, Verify's
 * pending-list UI) is the SAME generic machinery every other survey uses,
 * completely untouched:
 *
 *   1. submitSurveyResponse (SurveysCode.gs) special-cases this SurveyID to
 *      populate the response row's "Responder's Designation"/"Responder's
 *      Role" columns from THIS SUBMISSION'S OWN ANSWERS instead of a
 *      roster lookup (there's no roster row for this person at all yet) -
 *      see there for why. Nothing else about submission is special-cased;
 *      it does NOT touch Responders.
 *   2. saveVerification (VerifyCode.gs) special-cases this SurveyID to call
 *      approveRegistration_ below right after marking the response
 *      Verified - this is the ONLY place that creates the Responders row,
 *      built entirely from this response (Designation specifically from
 *      whatever the approver is leaving in "Your Designation" at that
 *      moment, which saveVerification has already confirmed is a Staff_Type
 *      recognized under the approver's own School_Category_Code - see
 *      VerifyCode.gs's saveVerification) - and emails them that they're
 *      approved, routed through their own
 *      Block's mail relay same as any other OTP/notification email.
 *
 * Who reviews it: because the response row's Designation/Role/Block/School
 * Code start out populated from what THIS person just claimed about
 * themselves, VerifyCode.gs's existing immediate-senior logic
 * (Hierarchy-rank based) works completely unmodified to find a reviewer -
 * whoever is the immediate senior for that claimed Designation, within
 * that Block/School's coverage, sees it in their own Pending Verifications
 * list, exactly like any other response. That self-claim is only ever
 * used for THIS routing step, though - the roster's actual Designation,
 * which is what the rest of the system (Marks scoping, future verifier
 * eligibility, etc.) relies on, is set from the approver's final answer
 * once they approve (and is never allowed to be more senior than the
 * approver themselves), not the self-claim. If no senior can be determined
 * for the self-claim (an unfilled post, or a misconfigured Hierarchy),
 * nobody's Verify list will ever surface it - see
 * notifyAdminOfPendingRegistration_'s comment for the optional safety net
 * for that case.
 */

const REGISTER_SURVEY_CONFIG = {
  SURVEY_ID: 'Register',
  // Fixed QuestionIDs setupRegisterSurvey_ creates this survey with -
  // submitSurveyResponse/approveRegistration_ look answers up by these
  // specific IDs. Renaming/deleting one of these particular questions in
  // Builder doesn't break the survey itself, just this one piece of glue
  // for that field - see setupRegisterSurvey_'s comment.
  //
  // NOTE: the Teachers-sheet National_Code is deliberately NOT a QuestionID
  // here, even though it conceptually belongs alongside these - adding a
  // new entry to `defs` below shifts every LATER question's column
  // position in submitSurveyResponse's positional row.push() for a survey
  // that already has a response sheet (its header row is fixed at
  // first-response time and never grows to match). It's carried instead as
  // its own fixed "Responder's Staff Code" column, written by header-name
  // lookup exactly like Designation/Role already are - see
  // RESPONDER_STAFF_CODE_COLUMN_ below and submitSurveyResponse's
  // isRegisterSurvey branch (SurveysCode.gs).
  Q_NAME: 'Q_NAME',
  Q_DESIGNATION: 'Q_DESIGNATION',
  Q_ROLE: 'Q_ROLE',
  Q_SUBJECTS: 'Q_SUBJECTS',
  Q_CLASSES: 'Q_CLASSES'
};

const REGISTER_CHOICE_TYPES = ['DROPDOWN', 'RADIO', 'CHECKBOX'];

/**
 * One-time setup for the "Finish Registering" survey - idempotent (safe to
 * re-run any time, e.g. from the "Data Collection Engine > Set Up 'Finish
 * Registering' Survey" menu item) - re-running it is also how you pick up
 * a change to Hierarchy or the Subjects sheet, or repair a hand-editing
 * slip. Designation is deliberately left blank on the Surveys row itself -
 * this survey must stay open to everyone, since a brand-new self-
 * registered person has no role on file yet to gate on.
 *
 * Question TEXT is never touched once a question exists - reword freely
 * via Builder. But Type/Required/Options on these five specific
 * QuestionIDs ARE re-enforced to match `defs` below every time this runs,
 * even for a row that already existed - they're infrastructure this
 * feature depends on (submitSurveyResponse/approveRegistration_ look
 * answers up by these exact IDs), and Designation/Role/Subjects/
 * Classes specifically need to actually BE choice-type questions wired to
 * the right synced Options group for the whole point of this (an
 * unmistakable match against Hierarchy/Subjects, so nobody's registration
 * silently mismatches) to hold. This is also what fixes a hand-editing
 * slip like an Options cell accidentally left pointing at the WRONG
 * question's group (e.g. copy-pasting a row and forgetting to update it).
 */
function setupRegisterSurvey_() {
  const ui = SpreadsheetApp.getUi();
  const surveysSheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const sValues = surveysSheet.getDataRange().getValues();
  const sHeaders = sValues[CONFIG.HEADER_ROW - 1];
  const idxSurveyId = sHeaders.indexOf('SurveyID');
  const surveyExists = sValues.slice(CONFIG.HEADER_ROW).some(r => String(r[idxSurveyId]).trim() === REGISTER_SURVEY_CONFIG.SURVEY_ID);

  if (!surveyExists) {
    const idx = colIndexes_(sHeaders, ['SurveyID', 'Survey Name', 'Active', 'Last Date']);
    const idxTitle = sHeaders.indexOf('Title');
    const idxInstructions = sHeaders.indexOf('Instructions');
    const idxLocationHeading = sHeaders.indexOf('Block\\Cluster\\School'); // was "Show Location" (Yes/No), then "Location Heading" - now the heading text itself, 2026-08-29
    const idxRequireVerification = sHeaders.indexOf('Require Verification');
    const row = new Array(sHeaders.length).fill('');
    row[idx['SurveyID']] = REGISTER_SURVEY_CONFIG.SURVEY_ID;
    row[idx['Survey Name']] = 'Finish Registering';
    row[idx['Active']] = 'TRUE';
    if (idxTitle !== -1) row[idxTitle] = 'Finish Registering';
    if (idxInstructions !== -1) row[idxInstructions] = 'A few details to finish setting up your account. Your concerned senior will review and approve it.';
    if (idxLocationHeading !== -1) row[idxLocationHeading] = 'Block\\Cluster\\School';
    if (idxRequireVerification !== -1) row[idxRequireVerification] = 'Yes';
    surveysSheet.appendRow(row);
  }

  const qSheet = mustGetSheet_(CONFIG.QUESTIONS_SHEET_NAME);
  const qValues = qSheet.getDataRange().getValues();
  const qHeaders = qValues[CONFIG.HEADER_ROW - 1];
  const qIdx = colIndexes_(qHeaders, ['SurveyID', 'Order', 'QuestionID', 'Question', 'Type', 'Required', 'Options']);
  const existingQids = new Set(
    qValues.slice(CONFIG.HEADER_ROW)
      .filter(r => String(r[qIdx['SurveyID']]).trim() === REGISTER_SURVEY_CONFIG.SURVEY_ID)
      .map(r => String(r[qIdx['QuestionID']]).trim())
  );

  const defs = [
    { id: REGISTER_SURVEY_CONFIG.Q_NAME, order: 1, text: 'Your Name', type: 'TEXT', required: true },
    { id: REGISTER_SURVEY_CONFIG.Q_DESIGNATION, order: 2, text: 'Your Designation', type: 'DROPDOWN', required: true },
    { id: REGISTER_SURVEY_CONFIG.Q_ROLE, order: 3, text: 'Additional Role, if any', type: 'CHECKBOX', required: false },
    { id: REGISTER_SURVEY_CONFIG.Q_SUBJECTS, order: 4, text: 'Subjects You Teach', type: 'CHECKBOX', required: false },
    { id: REGISTER_SURVEY_CONFIG.Q_CLASSES, order: 5, text: 'Classes You Teach', type: 'CHECKBOX', required: false }
  ];

  defs.forEach(d => {
    if (existingQids.has(d.id)) return;
    const row = new Array(qHeaders.length).fill('');
    row[qIdx['SurveyID']] = REGISTER_SURVEY_CONFIG.SURVEY_ID;
    row[qIdx['Order']] = d.order;
    row[qIdx['QuestionID']] = d.id;
    row[qIdx['Question']] = d.text;
    row[qIdx['Type']] = d.type;
    row[qIdx['Required']] = d.required ? 'TRUE' : 'FALSE';
    if (REGISTER_CHOICE_TYPES.includes(d.type)) row[qIdx['Options']] = d.id; // groupKey convention - see Buildercode.js's queueOptionsForQuestion_
    qSheet.appendRow(row);
  });

  // Re-enforce Type/Required/Options for all five - see this function's
  // header comment for why. Only these three columns are touched; Question
  // text is left exactly as whoever last edited it wrote it.
  const freshQValues = qSheet.getDataRange().getValues();
  defs.forEach(d => {
    const rowIdx = freshQValues.findIndex((r, i) =>
      i >= CONFIG.HEADER_ROW &&
      String(r[qIdx['SurveyID']]).trim() === REGISTER_SURVEY_CONFIG.SURVEY_ID &&
      String(r[qIdx['QuestionID']]).trim() === d.id
    );
    if (rowIdx === -1) return; // just-created above
    const rowNum = rowIdx + 1;
    const row = freshQValues[rowIdx];
    const wantOptions = REGISTER_CHOICE_TYPES.includes(d.type) ? d.id : '';
    if (String(row[qIdx['Type']] || '').trim().toUpperCase() !== d.type) {
      qSheet.getRange(rowNum, qIdx['Type'] + 1).setValue(d.type);
    }
    if (parseBool_(row[qIdx['Required']]) !== d.required) { // Utilities.gs - Required is a TRUE/FALSE checkbox cell, not Yes/No text
      qSheet.getRange(rowNum, qIdx['Required'] + 1).setValue(d.required ? 'TRUE' : 'FALSE');
    }
    if (String(row[qIdx['Options']] || '').trim() !== wantOptions) {
      qSheet.getRange(rowNum, qIdx['Options'] + 1).setValue(wantOptions);
    }
  });

  syncRegisterCheckboxOptions_();
  clearAllCaches_(); // Utilities.gs

  ui.alert('Done', '"Finish Registering" data collection is set up (or already was), and its Designation/Role/Subjects/Classes choices are synced from StaffTypeApprover and Subjects - check the Surveys/Questions sheets, or open it in Builder to review/edit it like any other data collection.', ui.ButtonSet.OK);
}

/** Distinct Subject Name values from the Subjects sheet, alphabetically - Marks Collection's own canonical subject list (see MARKS_CONFIG.SUBJECTS_SHEET, Markscode.gs), reused here rather than a second list to keep in sync. subjectMatchesAssigned_ (Markscode.gs) already accepts either Subject Code or Subject Name, so using the more readable Name for this checkbox is safe. */
function getSubjectNameOptions_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MARKS_CONFIG.SUBJECTS_SHEET); // Markscode.gs
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || [];
  const idxName = headers.indexOf('Subject Name');
  if (idxName === -1) return [];

  const seen = new Set();
  return values.slice(1)
    .map(r => String(r[idxName] || '').trim())
    .filter(v => {
      if (!v) return false;
      const key = v.toLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .sort((a, b) => a.localeCompare(b));
}

/**
 * PUBLIC (google.script.run) endpoint - Index.html calls this every time
 * "Finish Registering"'s "Classes You Teach" checkboxes change, to narrow
 * "Subjects You Teach" to only what's actually taught at ANY of the
 * currently-checked classes. Reuses the Subjects sheet's own Classes
 * column (MARKS_CONFIG.SUBJECTS_SHEET, Markscode.gs - same
 * semicolon-separated convention Marks Collection/Exams already match
 * against, see getSubjectsForClassExam_) rather than a second list to keep
 * in sync - deliberately simpler than that function, though: no exam
 * column or Compulsory logic here, just "does this subject's Classes list
 * include any of the given classes at all". Returns { subjects: [] }
 * (client interprets this as "don't filter, show every subject") if no
 * classes are given yet, or the sheet/its Classes column is missing -
 * fails OPEN, same convention as getDesignationOptionsForSchool/
 * getClassOptionsForSchool above.
 */
function getSubjectOptionsForClasses(classes) {
  const wanted = new Set((classes || []).map(c => String(c).trim()).filter(Boolean));
  if (wanted.size === 0) return { subjects: [] };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MARKS_CONFIG.SUBJECTS_SHEET); // Markscode.gs
  if (!sheet) return { subjects: [] };
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || [];
  const idxName = headers.indexOf('Subject Name');
  const idxClasses = headers.indexOf('Classes');
  if (idxName === -1 || idxClasses === -1) return { subjects: [] };

  const seen = new Set();
  const subjects = [];
  values.slice(1).forEach(r => {
    const name = String(r[idxName] || '').trim();
    if (!name) return;
    const rowClasses = String(r[idxClasses] || '').split(';').map(s => s.trim()).filter(Boolean);
    if (!rowClasses.some(c => wanted.has(c))) return;
    const key = name.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    subjects.push(name);
  });
  return { subjects: subjects.sort((a, b) => a.localeCompare(b)) };
}

/**
 * Rewrites the Options sheet groups for all four choice-type "Finish
 * Registering" questions (Designation, Role, Subjects, Classes) in one
 * read + one batched write - called from setupRegisterSurvey_ every time
 * it runs, so re-running that menu item is how you pick up a change to
 * Hierarchy or Subjects. Each is sourced from an existing canonical list
 * elsewhere in the project rather than free text, so a self-reported
 * answer can never mismatch what the rest of the system expects:
 *   - Designation/Role: Hierarchy's own Designation/Role columns.
 *   - Subjects: the Subjects sheet's distinct Subject Name values.
 *   - Classes: a fixed 1-12, matching the plain numeric-string convention
 *     Marks Collection's own Assigned Classes checks already use (see
 *     canEnter_, Markscode.gs) - not "Class 1" or Roman numerals.
 * Same "one read + one batched rewrite" principle saveSurveyFromBuilder's
 * own Options handling already uses (Buildercode.js), just covering all
 * four groups together instead of one sheet round-trip each.
 */
function syncRegisterCheckboxOptions_() {
  const groups = {};
  const staffTypeDesignations = getStaffTypeDesignationOptions_(); // both Designation and Role now draw from the same Staff_Type vocabulary
  groups[REGISTER_SURVEY_CONFIG.Q_DESIGNATION] = staffTypeDesignations;
  groups[REGISTER_SURVEY_CONFIG.Q_ROLE] = staffTypeDesignations;
  groups[REGISTER_SURVEY_CONFIG.Q_SUBJECTS] = getSubjectNameOptions_();
  // ALL_CLASS_OPTIONS_ (Utilities.gs) - see "Schools"'s own hand-maintained
  // Classes column (getClassOptionsForSchool below) for what a specific
  // school actually offers once selected.
  groups[REGISTER_SURVEY_CONFIG.Q_CLASSES] = ALL_CLASS_OPTIONS_;

  const optionsSheet = mustGetSheet_(CONFIG.OPTIONS_SHEET_NAME);
  const values = optionsSheet.getDataRange().getValues();
  const headers = values[0] || [];
  const idxGroup = headers.indexOf('Group');
  const idxOption = headers.indexOf('Option');
  if (idxGroup === -1 || idxOption === -1) return; // Options sheet missing its expected columns - nothing safe to do here

  const optWidth = headers.length;
  const groupKeys = new Set(Object.keys(groups));
  const keptRows = values.slice(1).filter(r => !groupKeys.has(String(r[idxGroup] || '').trim()));
  const newRows = [];
  Object.keys(groups).forEach(g => {
    groups[g].forEach(opt => {
      const row = new Array(optWidth).fill('');
      row[idxGroup] = g;
      row[idxOption] = opt;
      newRows.push(row);
    });
  });
  const finalRows = keptRows.concat(newRows);

  const lastRow = optionsSheet.getLastRow();
  if (lastRow > 1) optionsSheet.getRange(2, 1, lastRow - 1, optWidth).clearContent();
  if (finalRows.length > 0) optionsSheet.getRange(2, 1, finalRows.length, optWidth).setValues(finalRows);
}

/**
 * True if there's already a "Finish Registering" response (Responses_Register
 * sheet) for this email or WhatsApp number that hasn't been actioned yet
 * (Verification Status still blank) - used by handleRegisterKeyword_
 * (Auth.gs) to stop someone from starting a second registration while their
 * first is still awaiting their senior's approval. Needed because nothing
 * about a self-registration is written to Responders any more until
 * approval (see this file's header comment), so there's no bare roster row
 * left to catch this the way there used to be - this response row is now
 * the only place that state exists.
 */
function hasPendingRegistration_(email, phone) {
  const sheet = getOrCreateSurveyResponseSheet_(REGISTER_SURVEY_CONFIG.SURVEY_ID, null); // SurveysCode.gs
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idxEmail = headers.indexOf("Responder's Email");
  const idxWhatsApp = headers.indexOf("Responder's WhatsApp");
  const idxStatus = headers.indexOf('Verification Status');
  if (idxStatus === -1) return false;

  const normEmail = String(email || '').trim().toLowerCase();
  const normPhone = normalizePhone_(phone); // Auth.gs

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  return data.some(r => {
    if (String(r[idxStatus] || '').trim()) return false; // already actioned (Verified/Rejected)
    const rowEmail = idxEmail !== -1 ? String(r[idxEmail] || '').trim().toLowerCase() : '';
    const rowPhone = idxWhatsApp !== -1 ? normalizePhone_(r[idxWhatsApp]) : '';
    return (normEmail && rowEmail === normEmail) || (normPhone && rowPhone === normPhone);
  });
}

// ============================================================
// TEACHERS SHEET INTEGRATION - "register <code> <name> <email>"
// ============================================================
// Lets someone self-register against DIET Chamba's own "Teachers" sheet
// (UDISE_CODE | ... | Teaching_Staff_Name | ... | Staff_Type | ... |
// National_Code | ...) instead of a blind self-claim - handleRegisterKeyword_
// (Auth.gs) looks up the National_Code, checks the typed Name matches, and
// builds a `prefill` object carried through the SAME continueToken cache
// payload already used for the plain "register email" path (see
// verifyContinueToken, Auth.gs) so it survives the click-through with no new
// storage mechanism. The legacy "register email" (no code) format is
// completely unaffected - this is purely additive.

// Script Property key holding the external "Teachers Data" spreadsheet's ID
// once migrateTeachersSheetPrompt_ has actually moved it there - see
// getTeachersSheet_ below. Unset = not migrated yet.
const TEACHERS_SPREADSHEET_ID_PROPERTY_ = 'TEACHERS_SPREADSHEET_ID';

/**
 * Single point of access for the Teachers sheet - every other function in
 * this project that needs it calls this instead of looking it up directly,
 * so migrateTeachersSheetPrompt_ (below) only has to flip one Script
 * Property to redirect every one of them at once.
 *
 * Falls back to the CENTRAL spreadsheet's own "Teachers" tab whenever
 * TEACHERS_SPREADSHEET_ID_PROPERTY_ isn't set - i.e. today's exact
 * behavior, unchanged. This is deliberate: it's what makes deploying this
 * helper (and switching every call site to use it) a genuine no-op on its
 * own, completely independent of whether the data has actually been
 * migrated yet - two separate, independently-verifiable steps rather than
 * one risky all-at-once change. See this file's header comment area / the
 * migration tool's own comment for the full story.
 */
function getTeachersSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(TEACHERS_SPREADSHEET_ID_PROPERTY_);
  if (!id) return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Teachers');
  return SpreadsheetApp.openById(id).getSheetByName('Teachers');
}

// The 6 Teachers columns lookupTeacherByNationalCode_ actually needs, out
// of its ~26 total - see buildTeacherLookupSheetPrompt_ below.
const TEACHER_LOOKUP_COLUMNS_ = ['National_Code', 'UDISE_CODE', 'Teaching_Staff_Name', 'Staff_Type', 'Mobile_No', 'School_Category_Code'];

/**
 * Returns the "TeacherLookup" sheet (built by buildTeacherLookupSheetPrompt_
 * below) if it's been built, or null if not - callers fall back to scanning
 * the full "Teachers" sheet via getTeachersSheet_ in that case, so this is
 * a pure speed optimization, never a hard requirement. Lives in whichever
 * spreadsheet getTeachersSheet_ currently resolves Teachers to (central,
 * or "Teachers Data" once migrated) - deliberately not tied to its own
 * separate Script Property, so it always sits alongside its source data
 * without needing a second migration step.
 */
function getTeacherLookupSheet_() {
  const teachersSheet = getTeachersSheet_();
  if (!teachersSheet) return null;
  return teachersSheet.getParent().getSheetByName('TeacherLookup');
}

/**
 * One-time/repeatable (Data Collection Engine > Build "TeacherLookup" Sheet (fast
 * register lookup)) tool - derives a slim 6-column "TeacherLookup" sheet
 * (~7,700 rows, same as Teachers, but only TEACHER_LOOKUP_COLUMNS_ instead
 * of all ~26) from the full Teachers sheet, alongside it in whichever
 * spreadsheet that currently is. lookupTeacherByNationalCode_ below reads
 * this instead when it exists, cutting what every single "register <code>
 * <name> <email>" WhatsApp attempt has to read by roughly 4x.
 *
 * Unlike the Teachers/Schools spreadsheet migrations, this ISN'T
 * Script-Property-gated - lookupTeacherByNationalCode_ just checks whether
 * the sheet exists and falls back to the full scan if not, so re-running
 * this any time Teachers data changes (new hires, corrected National
 * Codes, etc.) is exactly how you're meant to keep it in sync - there's no
 * automatic refresh, same as Schools's own hand-maintained Category/
 * Classes/Designations columns/StaffTypeApprover.
 */
function buildTeacherLookupSheetPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const teachersSheet = getTeachersSheet_();
  if (!teachersSheet) { ui.alert('No "Teachers" sheet found - nothing to build from.'); return; }

  const values = teachersSheet.getDataRange().getValues();
  const headers = values[0];
  let idx;
  try {
    idx = colIndexes_(headers, TEACHER_LOOKUP_COLUMNS_); // Utilities.gs - throws if any column is missing
  } catch (e) {
    ui.alert('Cannot Proceed', 'Teachers sheet is missing an expected column: ' + e.message, ui.ButtonSet.OK);
    return;
  }

  const rows = values.slice(1)
    .filter(r => r[idx['National_Code']])
    .map(r => TEACHER_LOOKUP_COLUMNS_.map(c => r[idx[c]]));

  const parent = teachersSheet.getParent();
  let sheet = parent.getSheetByName('TeacherLookup');
  if (!sheet) {
    sheet = parent.insertSheet('TeacherLookup');
  } else {
    sheet.clearContents();
  }
  sheet.getRange(1, 1, 1, TEACHER_LOOKUP_COLUMNS_.length).setValues([TEACHER_LOOKUP_COLUMNS_]);
  if (rows.length > 0) sheet.getRange(2, 1, rows.length, TEACHER_LOOKUP_COLUMNS_.length).setValues(rows);
  sheet.setFrozenRows(1);

  ui.alert('Build Complete',
    'Wrote ' + rows.length + ' teacher row(s) (National_Code/UDISE_CODE/Teaching_Staff_Name/Staff_Type/Mobile_No/School_Category_Code only) to "TeacherLookup" in:\n' +
    parent.getUrl() + '\n\nThe "register <code> <name> <email>" WhatsApp command now reads this instead of the full Teachers sheet. ' +
    'Re-run this any time Teachers data changes (new hires, corrected codes, etc.) - it does not auto-refresh.',
    ui.ButtonSet.OK);
}

/**
 * Navigates to the "All Purpose Google Form" Drive folder (assumed to
 * already exist, same convention as getResponseStorageFolder_,
 * SurveysCode.gs, which shares this exact folder as the first segment of
 * its own DRIVE_FOLDER_PATH) - throws a clear error rather than silently
 * creating a duplicate folder elsewhere if it's missing.
 */
function getReferenceDataFolder_() {
  const name = 'All Purpose Google Form';
  const iter = DriveApp.getRootFolder().getFoldersByName(name);
  if (!iter.hasNext()) {
    throw new Error('Expected Drive folder "' + name + '" not found in My Drive - check it exists with this exact name before running this again.');
  }
  return iter.next();
}

/**
 * One-time (Data Collection Engine > Move "Teachers" Sheet to Separate Spreadsheet)
 * migration - moves the ~7,700-row Teachers sheet's data out of the
 * central spreadsheet into its own file ("Teachers Data", filed into the
 * "All Purpose Google Form" Drive folder - see getReferenceDataFolder_
 * above), so the central spreadsheet stops carrying its ~200,000 cells.
 * Every reader of Teachers data already goes through getTeachersSheet_
 * above, so flipping TEACHERS_SPREADSHEET_ID_PROPERTY_ here is the ONLY
 * thing that redirects all of them at once.
 *
 * Idempotent: if that Script Property is already set, this just verifies
 * the external sheet is still reachable and reports its row count rather
 * than migrating a second time. Never touches the central spreadsheet's
 * own "Teachers" tab - deliberately does NOT delete it once the copy
 * succeeds, even though at that point it's no longer read by anything.
 * Verify the new setup actually works first (re-run the dry-run register
 * test, the other Teachers-sheet admin tools) and delete it yourself once
 * you're satisfied - a deletion this consequential shouldn't happen
 * automatically.
 */
function migrateTeachersSheetPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty(TEACHERS_SPREADSHEET_ID_PROPERTY_);

  if (existingId) {
    try {
      const existingSheet = SpreadsheetApp.openById(existingId).getSheetByName('Teachers');
      if (!existingSheet) throw new Error('spreadsheet opened but has no "Teachers" sheet');
      ui.alert('Already Migrated', 'Teachers data is already at:\nhttps://docs.google.com/spreadsheets/d/' + existingId + '/edit\n\n' +
        'Currently ' + (existingSheet.getLastRow() - 1) + ' data row(s). Nothing more to do - delete the central spreadsheet\'s own "Teachers" tab yourself once you\'ve verified everything still works, if you haven\'t already.',
        ui.ButtonSet.OK);
    } catch (e) {
      ui.alert('Problem With Existing Migration', 'TEACHERS_SPREADSHEET_ID is set to "' + existingId + '" but that spreadsheet/sheet could not be opened: ' + e.message, ui.ButtonSet.OK);
    }
    return;
  }

  const centralSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Teachers');
  if (!centralSheet) { ui.alert('No "Teachers" sheet found in the central spreadsheet - nothing to migrate.'); return; }
  const originalRows = centralSheet.getLastRow();
  const originalCols = centralSheet.getLastColumn();

  let folder;
  try {
    folder = getReferenceDataFolder_();
  } catch (e) {
    ui.alert('Cannot Proceed', e.message, ui.ButtonSet.OK);
    return;
  }

  // Find-or-create "Teachers Data", same recipe createExternalResponseSpreadsheet_
  // (SurveysCode.gs) already uses for response spreadsheets.
  const fileIter = folder.getFilesByName('Teachers Data');
  let newSpreadsheet;
  if (fileIter.hasNext()) {
    newSpreadsheet = SpreadsheetApp.open(fileIter.next());
  } else {
    newSpreadsheet = SpreadsheetApp.create('Teachers Data');
    const file = DriveApp.getFileById(newSpreadsheet.getId());
    folder.addFile(file);
    try { DriveApp.getRootFolder().removeFile(file); } catch (e) {} // SpreadsheetApp.create() drops it in My Drive root by default
  }

  // If a "Teachers" tab is already sitting in there (e.g. a retry after an
  // earlier partial run), don't copy a second one on top of it.
  let copiedSheet = newSpreadsheet.getSheetByName('Teachers');
  if (!copiedSheet) {
    copiedSheet = centralSheet.copyTo(newSpreadsheet);
    copiedSheet.setName('Teachers'); // copyTo names it "Copy of Teachers" by default
    // A brand-new spreadsheet always starts with one blank default
    // "Sheet1" - only safe to remove now that "Teachers" exists alongside
    // it (a spreadsheet can never have zero sheets). Harmless no-op if
    // this ran against an already-existing "Teachers Data" file that
    // never had a "Sheet1" to begin with.
    const blankDefault = newSpreadsheet.getSheetByName('Sheet1');
    if (blankDefault) newSpreadsheet.deleteSheet(blankDefault);
  }

  // Sanity check BEFORE recording anything - abort rather than silently
  // trust a copy that doesn't actually match.
  if (copiedSheet.getLastRow() !== originalRows || copiedSheet.getLastColumn() !== originalCols) {
    ui.alert('Migration Aborted', 'The copy in "Teachers Data" (' + copiedSheet.getLastRow() + ' rows x ' + copiedSheet.getLastColumn() + ' cols) ' +
      'doesn\'t match the original (' + originalRows + ' rows x ' + originalCols + ' cols). Nothing was recorded - the central spreadsheet\'s "Teachers" tab is untouched. ' +
      'Check "Teachers Data" by hand: ' + newSpreadsheet.getUrl(), ui.ButtonSet.OK);
    return;
  }

  props.setProperty(TEACHERS_SPREADSHEET_ID_PROPERTY_, newSpreadsheet.getId());
  clearAllCaches_(); // Utilities.gs

  ui.alert('Migration Complete',
    'Copied ' + (originalRows - 1) + ' data row(s) to "Teachers Data":\n' + newSpreadsheet.getUrl() +
    '\n\nEvery Teachers-sheet reader now reads from there instead. Verify it (re-run "Test \'register\' Command", "List Distinct Staff_Type Values", etc.), ' +
    'then delete the central spreadsheet\'s own "Teachers" tab yourself once you\'re satisfied - this tool deliberately leaves it in place.',
    ui.ButtonSet.OK);
}

/**
 * Staff_Type (Teachers sheet) raw codes this project recognizes.
 * 2026-08-29: no longer used to TRANSLATE a Staff_Type into a display label
 * (translateStaffTypeToDesignation_ below now just strips the code prefix,
 * same for every Staff_Type, no grouping/mapping) - these values are dead
 * for that purpose now. Still used as a plain set of recognized keys by
 * normalizeToStaffType_ below (STAFF_TYPE_DESIGNATION_MAP_.hasOwnProperty(v)) -
 * kept for that, not deleted.
 */
const STAFF_TYPE_DESIGNATION_MAP_ = {
  // '6-Principal' at a category-5 school is special-cased to 'Principal
  // (Cluster School)' in translateStaffTypeToDesignation_ below instead of
  // this entry - this is the fallback for every OTHER category. Was
  // missing entirely until found via a live Marks Collection test (a
  // Principal at a non-category-5 school got a blank Designation from the
  // register-code flow with no entry to fall back to).
  '6-Principal': 'Principal (School Cadre)',
  '1-Head Teacher': 'Head Teacher (HT)',
  '7-Vice-Principal': 'Vice-Principal',
  '9-Centre Head Teacher': 'Centre Head Teacher (CHT)',
  '10-Head Master': 'Headmaster',
  '8-Lecturer': 'Lecturers (School Cadre)',
  '25-Lecturer (School New)': 'Lecturers (School Cadre)',
  '16-TGT (ART)': 'Trained Graduate Teacher (TGT)',
  '19-TGT (M)': 'Trained Graduate Teacher (TGT)',
  '20-TGT (NM)': 'Trained Graduate Teacher (TGT)',
  '21-Language Teacher': 'Trained Graduate Teacher (TGT)',
  '22-Shastri': 'Trained Graduate Teacher (TGT)',
  '23-Drawing Master': 'Trained Graduate Teacher (TGT)',
  '24-PET': 'Trained Graduate Teacher (TGT)',
  '26-DPE': 'Trained Graduate Teacher (TGT)',
  '27-IT Teacher': 'Trained Graduate Teacher (TGT)',
  '28-Art & Craft': 'Trained Graduate Teacher (TGT)',
  '29-Yoga Teacher': 'Trained Graduate Teacher (TGT)',
  '30-Home Science': 'Trained Graduate Teacher (TGT)',
  '31-Music': 'Trained Graduate Teacher (TGT)',
  '32-Urdu Teacher': 'Trained Graduate Teacher (TGT)',
  '33-Punjabi Teacher': 'Trained Graduate Teacher (TGT)',
  '34-Special Educator': 'Trained Graduate Teacher (TGT)',
  '35-Other Teacher': 'Trained Graduate Teacher (TGT)',
  '17-JBT': 'JBT (Junior Basic Teacher)',
  '36-NTT': 'JBT (Junior Basic Teacher)'
};

// Community/governance codes on the Teachers sheet - NOT employed teaching
// staff. A National_Code belonging to one of these is rejected outright by
// lookupTeacherByNationalCode_ rather than treated as a Teacher-tier post.
const EXCLUDED_STAFF_TYPES_ = new Set(['12-PTA', '13-GVU(EGS)', '15-SMC']);

// Designations whose post covers the WHOLE district - not tied to any
// single Block/Cluster/School. A "Finish Registering" self-registrant
// claiming one of these (as Designation OR Additional Role) isn't required
// to pick a Location at all - see isDistrictWideDesignation_ below and its
// use in submitSurveyResponse's Location-required check (SurveysCode.gs).
const DISTRICT_WIDE_DESIGNATIONS_ = [
  'Deputy Director of Education (Elementary)',
  'Deputy Director of Education (Higher)',
  'Deputy Director of Education (Quality)',
  'DIET Lecturer',
  'DIET Principal'
];

// Designations whose post covers every School within ONE Block, rather than
// the whole district - BEEO/BPO, administrative-tier posts with no single
// School Code of their own (see saveVerification's/getApproverForStaffType_'s
// comments elsewhere for the same BEEO/BPO no-School-Code pattern in the
// approval-routing system - this is the separate Marks Collection/Reports
// access grant, not that). WHICH Block is read from their own Block field on
// Responders at check time (scope.blocks - canView_'s Viewer branch,
// Markscode.gs / reportableSchoolCodes_, ReportsCode.gs), not hardcoded here.
const BLOCK_WIDE_DESIGNATIONS_ = ['BEEO', 'BPO'];

// BEEO's Block-wide view is narrower than BPO's: every school in their Block
// EXCEPT these School_Category_Codes (5 = GSSSS, 7 = GHS - confirmed with
// DIET Chamba 2026-09-01) - i.e. Primary/Middle only, not High/Senior
// Secondary. BPO has no such restriction. Checked specifically against the
// literal "BEEO" designation (not just "holds a Block-wide post" generally)
// - see canView_'s Viewer branch, Markscode.gs, and reportableSchoolCodes_,
// ReportsCode.gs.
const BEEO_EXCLUDED_SCHOOL_CATEGORY_CODES_ = ['5', '7'];

// Designations whose post covers every School within ONE Cluster - read from
// their own "Cluster Name" field on Responders (scope.clusters), same
// convention as BLOCK_WIDE_DESIGNATIONS_ above just one level down the
// hierarchy. Exact string per 2026-09-01 confirmation - NOT the older,
// retired "Principal (Cluster School)" self-registration special case (see
// translateStaffTypeToDesignation_'s 2026-08-29 comment) - this is checked
// against whatever literally sits in a Responders row's Designation/Role
// column, regardless of how it got there (self-registration or a manual
// sheet edit).
const CLUSTER_WIDE_DESIGNATIONS_ = ['Principal Cluster School'];

/**
 * True if the "Finish Registering" self-claimed Designation or any
 * Additional Role matches DISTRICT_WIDE_DESIGNATIONS_ (case-insensitive) -
 * such a registrant serves the whole district, so the Location picker's
 * Block/Cluster/School requirement doesn't apply to them.
 */
function isDistrictWideDesignation_(designationAnswer, roleAnswer) {
  const values = parseResponderRoleList_(designationAnswer).concat(parseResponderRoleList_(roleAnswer)); // Markscode.gs
  return values.some(v => DISTRICT_WIDE_DESIGNATIONS_.some(d => d.toLowerCase() === v.trim().toLowerCase()));
}

/**
 * 2026-08-29: no longer translates/groups at all - every Staff_Type shows
 * as its own literal, code-prefix-stripped value ("17-JBT" -> "JBT",
 * "1-Head Teacher" -> "Head Teacher", every TGT variant keeps its own
 * distinct label instead of collapsing into one "Trained Graduate Teacher
 * (TGT)"), and nothing is excluded (community/governance codes like
 * "12-PTA"/"13-GVU(EGS)"/"15-SMC" show up too, EXCLUDED_STAFF_TYPES_
 * notwithstanding - that set still gates lookupTeacherByNationalCode_
 * elsewhere, just not this). The old STAFF_TYPE_DESIGNATION_MAP_ lookup
 * and the category-5 "6-Principal" -> "Principal (Cluster School)" special
 * case are gone - schoolCategoryCode is accepted but unused now, kept only
 * so every existing call site (many, across files) doesn't need updating.
 * getStaffTypeLabel_ below (and everything that reads through it -
 * getStaffTypeDesignationOptions_, normalizeToStaffType_,
 * approver-designation resolution in VerifyCode.gs/Utilities.gs) inherits
 * this same stripped-only behavior automatically, keeping the whole
 * project's Designation vocabulary in one place.
 */
function translateStaffTypeToDesignation_(staffType, schoolCategoryCode) {
  return stripStaffTypeCode_(staffType); // this file, below
}

// ============================================================
// DESIGNATION FILTERING BY SCHOOL TYPE
// ============================================================
// Restricts "Finish Registering"'s Designation dropdown to only the
// Staff_Types that actually turn up at a school of the SELECTED school's
// exact Category - e.g. a Primary school shouldn't offer "Principal
// (School Cadre)" as a choice at all. Driven directly by StaffTypeApprover
// (School_Category_Code | Staff Type | Approver) - the same hand-maintained
// sheet that answers "who approves whom", since it already lists every
// Staff_Type that's a real, configured post per category. There used to be
// a separate GENERATED reference sheet ("StaffTypesBySchoolType",
// re-derived from live Teachers data) driving this instead, but
// StaffTypeApprover's row set was already a superset of it by the time it
// became the hand-edited source of truth - per DIET Chamba's own call
// 2026-08-24, keeping two structurally identical sheets in sync wasn't
// worth it. Trade-off worth remembering: this is now fully hand-maintained,
// so a brand-new Staff_Type appearing in the Teachers roster later won't
// show up as a registration option (or be recognized by
// normalizeToStaffType_'s reverse lookup below) until someone adds a row
// for it here - arguably the safer failure mode anyway, since an
// unconfigured post would have no approver either way.

const STAFF_TYPE_APPROVER_SHEET_ = 'StaffTypeApprover';

/**
 * Single cached read of the StaffTypeApprover sheet - getApproverForStaffType_,
 * getApproverForStaffTypeAnyCategory_, getStaffTypesForCategory_, and
 * getStaffTypeDesignationOptions_ all filter this ONE read instead of each
 * doing its own sheet.getDataRange().getValues() (2026-09-01 perf fix, same
 * pattern as listActiveSurveys/handleSurveyMenuTap_ - Auth.gs/SurveysCode.gs).
 * This sheet is static within a request, but was being re-read from scratch
 * on every one of normalizeToStaffType_'s up-to-5 escalation hops x up-to-3
 * Designation/Role values, PER pending response row on the Verify Responses
 * list load (VerifyCode.gs) - 30-45+ fresh reads of the same sheet for one
 * page load. Cached under CONFIG.CACHE_SECONDS (Utilities.gs, 6h) like every
 * comparable lookup elsewhere in this project; onEdit (Utilities.gs) busts
 * it immediately on any StaffTypeApprover edit, and clearAllCaches() covers
 * it too. checkStaffTypeApproverLabelCollisions() (below) deliberately does
 * its OWN direct read instead - a manual post-edit diagnostic should see the
 * sheet as it is right now, not a stale cached copy.
 */
function getStaffTypeApproverRows_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'staff_type_approver_rows_v1';
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STAFF_TYPE_APPROVER_SHEET_);
  let rows = [];
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[0] || [];
    const idxCat = findColumnIndexCI_(headers, 'School_Category_Code');
    const idxStaffType = findColumnIndexCI_(headers, 'Staff_Type'); // 2026-08-29: StaffTypeApprover's own header was renamed from "Staff Type" to "Staff_Type"
    const idxApprover = findColumnIndexCI_(headers, 'Approver');
    if (idxCat !== -1 && idxStaffType !== -1) {
      rows = values.slice(1).map(r => ({
        category: String(r[idxCat] || '').trim(),
        staffType: String(r[idxStaffType] || '').trim(),
        approver: idxApprover !== -1 ? String(r[idxApprover] || '').trim() : ''
      }));
    }
  }
  try { cache.put(cacheKey, JSON.stringify(rows), CONFIG.CACHE_SECONDS); } catch (e) {}
  return rows;
}

/**
 * Looks up who approves a given (School_Category_Code, Staff_Type) pair,
 * from the hand-maintained "StaffTypeApprover" sheet (School_Category_Code |
 * Staff Type | Approver) - the final human-editable authority now that the
 * "Hierarchy" sheet's rank/seniority routing has been retired entirely.
 * Returns the raw Approver Staff_Type string (e.g. "1-Head Teacher"), or
 * '' if no row matches (nothing configured for this combination yet).
 */
function getApproverForStaffType_(schoolCategoryCode, staffType) {
  const targetCat = normalizeCode_(schoolCategoryCode); // Markscode.gs
  const targetStaffType = String(staffType || '').trim().toLowerCase();
  const row = getStaffTypeApproverRows_().find(r =>
    normalizeCode_(r.category) === targetCat &&
    r.staffType.toLowerCase() === targetStaffType
  );
  return row ? row.approver : '';
}

/**
 * Like getApproverForStaffType_, but ignores School_Category_Code entirely -
 * matches a StaffTypeApprover row purely by its Staff Type value. For
 * administrative-tier posts (BEEO, BPO, ...) that aren't tied to any one
 * school, so there's no School_Category_Code to key a lookup off when THEY
 * are the one submitting something (see resolveApproverDesignations_,
 * VerifyCode.gs, which tries the normal school-based lookup first and only
 * falls back to this when that finds nothing). Returns the raw Approver
 * Staff_Type from the first matching row, or '' if none.
 */
function getApproverForStaffTypeAnyCategory_(staffType) {
  const target = String(staffType || '').trim().toLowerCase();
  if (!target) return '';
  const row = getStaffTypeApproverRows_().find(r => r.staffType.toLowerCase() === target);
  return row ? row.approver : '';
}

/** Distinct Staff_Type values recorded for a School_Category_Code in StaffTypeApprover - used to validate an approver's edit-on-approve choice (see saveVerification, VerifyCode.gs) and by normalizeToStaffType_'s reverse lookup below. */
function getStaffTypesForCategory_(schoolCategoryCode) {
  const target = normalizeCode_(schoolCategoryCode); // Markscode.gs
  const seen = new Set();
  const result = [];
  getStaffTypeApproverRows_().forEach(r => {
    if (normalizeCode_(r.category) !== target) return;
    if (!r.staffType || seen.has(r.staffType)) return;
    seen.add(r.staffType);
    result.push(r.staffType);
  });
  return result;
}

/**
 * The display label for one Staff_Type - just translateStaffTypeToDesignation_
 * above (2026-08-29: code-prefix-stripped only now, so this always
 * succeeds for any non-blank input) - the `|| ...strip` fallback is dead
 * code at this point (kept rather than restructured, since it's harmless
 * and this function is referenced by name in several other files' comments).
 * Single shared source for this convention - used both to BUILD the
 * Designation/Role vocabulary (getStaffTypeDesignationOptions_) and to
 * REVERSE it back to a Staff_Type (normalizeToStaffType_) - keeping both
 * directions in sync automatically.
 */
function getStaffTypeLabel_(staffType, schoolCategoryCode) {
  return translateStaffTypeToDesignation_(staffType, schoolCategoryCode) || String(staffType || '').replace(/^\d+-/, '');
}

/**
 * Normalizes a Designation/Role value that might be a raw Staff_Type code
 * (e.g. "19-TGT (M)" - a still-pending "Finish Registering" self-claim,
 * whose Designation/Role dropdowns are now Staff_Type-sourced, see
 * getStaffTypeDesignationOptions_ below) or an already-translated/labeled
 * value (e.g. "Trained Graduate Teacher (TGT)", or a prefix-stripped
 * non-coded one like "GVU(EGS)" - an existing approved Responders row,
 * unchanged format) down to a Staff_Type code, so callers can use it as a
 * StaffTypeApprover lookup key either way.
 *
 * A raw Staff_Type is recognized directly (it's a key of
 * STAFF_TYPE_DESIGNATION_MAP_, or the special-cased "6-Principal") and
 * returned as-is. Otherwise, reverse-searches getStaffTypeLabel_'s output -
 * using this SAME schoolCategoryCode, since that's category-dependent - for
 * a match against every Staff_Type actually recorded for this category
 * (getStaffTypesForCategory_ below - NOT just STAFF_TYPE_DESIGNATION_MAP_'s
 * keys, so non-coded ones like "13-GVU(EGS)" are reachable too, not only
 * Teachers-sheet-coded posts). Returns '' if nothing matches at all (the
 * value isn't in the Staff_Type vocabulary for this category - e.g. an
 * administrative-tier Designation like "Super User", which is never
 * recorded against a real School_Category_Code).
 *
 * Two Staff_Types could still share a label if their code-stripped suffix
 * happens to be identical text (rare, but possible) - picks whichever
 * matching Staff_Type getStaffTypesForCategory_ returns first in that case.
 * Harmless as long as StaffTypeApprover gives every raw code sharing a
 * label the same Approver; if a future edit ever needs two same-label
 * codes to route differently, this function can't disambiguate between
 * them and would need a different key than the label.
 */
function normalizeToStaffType_(value, schoolCategoryCode) {
  const v = String(value || '').trim();
  if (!v) return '';
  if (v === '6-Principal' || STAFF_TYPE_DESIGNATION_MAP_.hasOwnProperty(v)) return v;

  const target = v.toLowerCase();
  const candidates = getStaffTypesForCategory_(schoolCategoryCode); // this file, below
  return candidates.find(st => getStaffTypeLabel_(st, schoolCategoryCode).toLowerCase() === target) || '';
}

/**
 * Diagnostic only - run manually from the editor's function dropdown (no
 * trailing underscore, so it's pickable there) after editing
 * StaffTypeApprover. Checks the one invariant normalizeToStaffType_'s
 * label-collision handling silently depends on (see its own comment): if
 * two different Staff_Types under the SAME School_Category_Code translate
 * to the same display label (getStaffTypeLabel_), they must currently share
 * the same Approver - otherwise normalizeToStaffType_ picks whichever one
 * getStaffTypesForCategory_ happens to return first, silently misrouting
 * anyone whose self-claim resolves to the "wrong" one of the two. This does
 * nothing on its own (no automatic fix - the whole point is a sheet edit is
 * needed); it only reports every violation found, so a routing table change
 * that breaks the invariant gets caught here instead of manifesting later
 * as an unexplained wrong-approver report.
 */
function checkStaffTypeApproverLabelCollisions() {
  requireEditorContext_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STAFF_TYPE_APPROVER_SHEET_);
  if (!sheet) { Logger.log('checkStaffTypeApproverLabelCollisions: "' + STAFF_TYPE_APPROVER_SHEET_ + '" sheet not found.'); return; }

  const values = sheet.getDataRange().getValues();
  const headers = values[0] || [];
  const idxCat = headers.indexOf('School_Category_Code');
  const idxStaffType = findColumnIndexCI_(headers, 'Staff_Type'); // Markscode.gs
  const idxApprover = findColumnIndexCI_(headers, 'Approver');
  if (idxCat === -1 || idxStaffType === -1 || idxApprover === -1) {
    Logger.log('checkStaffTypeApproverLabelCollisions: missing one of School_Category_Code/Staff Type/Approver columns.');
    return;
  }

  // { categoryCode: { label: { staffType: approver } } }
  const byCategory = {};
  values.slice(1).forEach(r => {
    const cat = normalizeCode_(r[idxCat]); // Markscode.gs
    const st = String(r[idxStaffType] || '').trim();
    const approver = String(r[idxApprover] || '').trim();
    if (!cat || !st) return;
    const label = getStaffTypeLabel_(st, cat);
    if (!byCategory[cat]) byCategory[cat] = {};
    if (!byCategory[cat][label]) byCategory[cat][label] = {};
    byCategory[cat][label][st] = approver;
  });

  const problems = [];
  Object.keys(byCategory).forEach(cat => {
    Object.keys(byCategory[cat]).forEach(label => {
      const staffTypesToApprover = byCategory[cat][label];
      const staffTypes = Object.keys(staffTypesToApprover);
      if (staffTypes.length < 2) return;
      const approvers = new Set(staffTypes.map(st => staffTypesToApprover[st]));
      if (approvers.size > 1) {
        problems.push('Category "' + cat + '", label "' + label + '": Staff_Types ' + JSON.stringify(staffTypes) +
          ' share this label but have DIFFERENT Approvers (' + JSON.stringify(Array.from(approvers)) +
          ') - normalizeToStaffType_ can only pick ONE of these for a self-claim of "' + label + '", silently misrouting whichever one it doesn\'t pick.');
      }
    });
  });

  if (problems.length === 0) {
    Logger.log('checkStaffTypeApproverLabelCollisions: no problems found - every label shared by more than one Staff_Type within the same category currently routes to the same Approver.');
  } else {
    Logger.log('checkStaffTypeApproverLabelCollisions: found ' + problems.length + ' problem(s):\n' + problems.join('\n'));
  }
}

/**
 * Distinct Designation strings, derived from every distinct
 * (School_Category_Code, Staff_Type) row in "StaffTypeApprover" - each one
 * just code-prefix-stripped (getStaffTypeLabel_ -> translateStaffTypeToDesignation_
 * -> stripStaffTypeCode_, 2026-08-29: no more translation/grouping, and
 * community/governance codes like "12-PTA"/"13-GVU(EGS)"/"15-SMC" are no
 * longer excluded here either - EXCLUDED_STAFF_TYPES_ still gates
 * lookupTeacherByNationalCode_ elsewhere, just not this vocabulary).
 * Replaces the retired getHierarchyFieldOptions_ as the source of "Finish
 * Registering"'s Designation AND Role choices (both now draw from this
 * same Staff_Type vocabulary, per DIET Chamba's own call) and Builder's own
 * "Who can access this survey" audience picker (Buildercode.gs).
 */
function getStaffTypeDesignationOptions_() {
  const seen = new Set();
  const options = [];
  getStaffTypeApproverRows_().forEach(r => {
    if (!r.category || !r.staffType) return;
    const label = getStaffTypeLabel_(r.staffType, r.category); // this file, above
    const key = label.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    options.push(label);
  });
  return options.sort((a, b) => a.localeCompare(b));
}

/**
 * This School Code's raw School_Category_Code, straight off "Schools" (via
 * getSchoolInfo_, Utilities.gs - same cached read the Location picker
 * uses) - null if the school isn't found there at all. Used well beyond
 * just Register (Markscode.gs, Utilities.gs, VerifyCode.gs), so its
 * signature/behavior here stays exactly as before even though the
 * underlying source moved from a separate "SchoolInfoByCode" sheet to
 * "Schools" itself.
 */
function getSchoolCategoryCode_(schoolCode) {
  const info = getSchoolInfo_(schoolCode); // Utilities.gs
  return info && info.categoryCode ? info.categoryCode : null;
}

/**
 * PUBLIC (google.script.run) endpoint - Index.html calls this every time
 * the Location picker's School selection changes on "Finish Registering",
 * to restrict the Designation dropdown to only what's plausible there.
 * Reads this school's own Designations list straight off "Schools" (via
 * getSchoolInfo_, Utilities.gs - hand-maintained directly on "Schools",
 * see getSchoolsData_) instead of scanning StaffTypeApprover live on every
 * request - raw Staff_Type codes, code-prefix-stripped only
 * (stripStaffTypeCode_ below - "17-JBT" -> "JBT"), same convention as
 * getSelectorDesignationOptionsForSchool/getAllSchoolDesignationOptions_
 * below. No longer translated/grouped (translateStaffTypeToDesignation_)
 * or filtered (EXCLUDED_STAFF_TYPES_) as of 2026-08-29 - deliberately
 * dropped, not just left over. Returns { designations: [] } (client
 * interprets this as "don't filter, show every Designation as usual") if
 * the school isn't found, or that column is blank - fails OPEN rather
 * than blocking registration over incomplete reference data (same
 * "blank/missing = no restriction" convention used throughout this
 * project).
 */
function getDesignationOptionsForSchool(schoolCode) {
  const info = getSchoolInfo_(schoolCode); // Utilities.gs
  if (!info || !info.designations.length) return { designations: [] };

  const designations = [];
  info.designations.forEach(staffType => {
    const designation = stripStaffTypeCode_(staffType); // this file, below - was translateStaffTypeToDesignation_ + EXCLUDED_STAFF_TYPES_ filtering (2026-08-29: no longer wanted here either)
    if (designation && !designations.includes(designation)) designations.push(designation);
  });

  return { designations: designations };
}

// A handful of stripped Staff_Type labels read ambiguously on their own
// (a bare "Music" or "PTA" doesn't obviously mean a teaching/community post
// at a school) - " Teacher" appended for exactly these five, nothing else
// (2026-08-29, explicit list, not a pattern-based rule). Note PTA/SMC get
// it too despite being community/governance posts, not actual teaching
// staff - that's the ask, not an oversight.
const STAFF_TYPE_SUFFIX_TEACHER_ = new Set(['Art & Craft', 'Home Science', 'Music', 'PTA', 'SMC']);

/**
 * "17-JBT" -> "JBT", "16-TGT (ART)" -> "TGT (ART)" - the leading numeric
 * Staff_Type code and its dash stripped, nothing else, EXCEPT the five
 * entries in STAFF_TYPE_SUFFIX_TEACHER_ above, which also get " Teacher"
 * appended ("31-Music" -> "Music Teacher", "12-PTA" -> "PTA Teacher").
 * Sole implementation behind translateStaffTypeToDesignation_ above (which
 * every Designation/Role vocabulary path in the project reads through -
 * this is no longer selector-only) - deliberately no grouping multiple
 * codes under one label, no category-5 Principal special case, no
 * EXCLUDED_STAFF_TYPES_ filtering.
 */
function stripStaffTypeCode_(staffType) {
  const stripped = String(staffType || '').trim().replace(/^\d+-/, '');
  return STAFF_TYPE_SUFFIX_TEACHER_.has(stripped) ? stripped + ' Teacher' : stripped;
}

/**
 * PUBLIC (google.script.run) endpoint - per-school Designation list for the
 * general-purpose "Show Designation" selector
 * (refreshSelectedDesignationRoleForSchool_, Index.html) - NOT "Finish
 * Registering"'s own Q_DESIGNATION narrowing (that still calls
 * getDesignationOptionsForSchool above, unchanged: translated, grouped,
 * and excludes community/governance codes, since a self-registrant is
 * claiming their own employed teaching post there). This one shows every
 * raw code on the school's own Designations list as its own option
 * (stripStaffTypeCode_ above) - no grouping, no filtering, no category-5
 * Principal special case. "Super User" is deliberately NOT added here
 * (2026-08-29 - it's a Role, not a Designation, per DIET Chamba's own
 * clarification; see ADMIN_ROLE_OPTIONS_/getSelectorRoleOptionsForSchool
 * below instead).
 */
function getSelectorDesignationOptionsForSchool(schoolCode) {
  const info = getSchoolInfo_(schoolCode); // Utilities.gs
  const designations = [];
  (info ? info.designations : []).forEach(staffType => {
    const label = stripStaffTypeCode_(staffType);
    if (label && !designations.includes(label)) designations.push(label);
  });
  return { designations: designations };
}

/**
 * "Cluster Head"/"BPO" as ROLE options for this school - not Staff_Type-
 * backed like everything else in this file, just a straight read of
 * "Schools"'s own hand-maintained "Cluster Head"/"BPO" Yes/blank columns
 * (getSchoolsData_, Utilities.gs). Deliberately not a Designation: these
 * are roles ANY responder at a flagged school may additionally hold, not a
 * post someone is appointed to (2026-08-29 - replaces the old "category-5
 * school -> every Principal there is also a Cluster Head" assumption that
 * used to live in translateStaffTypeToDesignation_, since that conflated a
 * ROLE with the Principal POST specifically and only that one Category).
 */
function getSchoolRoleExtras_(info) {
  const extras = [];
  if (info && info.isClusterHead) extras.push('Cluster Head');
  if (info && info.isBPO) extras.push('BPO');
  return extras;
}

/**
 * PUBLIC (google.script.run) endpoint - per-school ROLE list for the
 * general-purpose "Show Roles" selector (refreshSelectedDesignationRoleForSchool_,
 * Index.html) - same code-stripped Staff_Type vocabulary as
 * getSelectorDesignationOptionsForSchool above (a Role can be anything a
 * Designation can be - Marks Collection's own Responders sheet already
 * treats Designation/Role as the same vocabulary, just two separate
 * columns), PLUS getSchoolRoleExtras_ above (Cluster Head/BPO) PLUS
 * ADMIN_ROLE_OPTIONS_ below (Super User) - neither of which is ever added
 * to getSelectorDesignationOptionsForSchool's list, since neither is a
 * Designation.
 *
 * Needed because Location resolves (and narrows this dropdown) almost
 * immediately on page load - even for the "unfiltered, before a School is
 * picked" case, the auto-cascade dispatches its first School selection
 * synchronously (see populateSchools, LocationPicker.html) - so a plain
 * ADMIN_ROLE_OPTIONS_ addition to the UNFILTERED list alone
 * (getAllSchoolRoleOptions_) never actually stays visible: this narrowed
 * list immediately overwrites it. Always returns non-empty
 * (ADMIN_ROLE_OPTIONS_ has at least one entry), so the narrowing always
 * proceeds rather than failing open and leaving a stale list.
 */
function getSelectorRoleOptionsForSchool(schoolCode) {
  const info = getSchoolInfo_(schoolCode); // Utilities.gs
  const roles = [];
  (info ? info.designations : []).forEach(staffType => {
    const label = stripStaffTypeCode_(staffType);
    if (label && !roles.includes(label)) roles.push(label);
  });
  getSchoolRoleExtras_(info).forEach(label => { if (!roles.includes(label)) roles.push(label); });
  ADMIN_ROLE_OPTIONS_.forEach(label => { if (!roles.includes(label)) roles.push(label); });
  return { roles: roles };
}

// Administrative-tier ROLES with no Staff_Type/School equivalent at all
// (same "unfilled post, tolerated" category as DISTRICT_WIDE_DESIGNATIONS_
// above, e.g. Deputy Director of Education - but that list serves a
// different purpose: bypassing "Finish Registering"'s Location requirement).
// "Super User" is a Role, not a Designation (2026-08-29, per DIET Chamba's
// own clarification - same reasoning as Cluster Head/BPO above) - added
// only to the Role-only lists below (getSelectorRoleOptionsForSchool
// above, getAllSchoolRoleOptions_ below), never to
// getSelectorDesignationOptionsForSchool/getAllSchoolDesignationOptions_.
// "Schools" has no row to derive it from - getAllSchoolRoleOptions_ below
// would never surface it otherwise - so it's added to that output
// explicitly instead, purely so a Super User filling in ANY survey with
// "Show Roles" on has themselves as an option at all. Not tied to any
// school, so deliberately NOT added to the per-school narrowed
// Designation list either.
const ADMIN_ROLE_OPTIONS_ = ['Super User'];

/**
 * Union of every School's own raw Designations, code-stripped
 * (stripStaffTypeCode_ above) - NOT translated/grouped, and NOT filtered
 * through EXCLUDED_STAFF_TYPES_ (2026-08-29 - PTA/GVU(EGS)/SMC now show up
 * here same as any other code). No admin-tier additions here (Super User
 * is a Role, not a Designation - see ADMIN_ROLE_OPTIONS_/
 * getAllSchoolRoleOptions_ below instead). Run across EVERY school on
 * "Schools" and merged - the district-wide fallback for the general-
 * purpose "Show Designation" survey toggle (buildSurveyDefinition_,
 * SurveysCode.gs), shown before a specific School has narrowed it further
 * (getSelectorDesignationOptionsForSchool above, same code-stripped
 * convention).
 *
 * Deliberately reads from "Schools"'s own hand-maintained Designations
 * column (getSchoolsData_ - Utilities.gs) instead of re-scanning
 * StaffTypeApprover directly
 * (getStaffTypeDesignationOptions_ above - still used elsewhere: Builder's
 * own "Who can access this survey" picker, and "Finish Registering"'s own
 * Q_DESIGNATION/Q_ROLE questions, neither of which this replaces - both
 * keep the translated/filtered/grouped form via getDesignationOptionsForSchool
 * above, unchanged).
 */
function getAllSchoolDesignationOptions_() {
  const data = getSchoolsData_(); // Utilities.gs - cached
  const seen = new Set();
  const options = [];
  Object.keys(data.infoByCode || {}).forEach(code => {
    const info = data.infoByCode[code];
    if (!info || !info.designations || !info.designations.length) return;
    info.designations.forEach(staffType => {
      const label = stripStaffTypeCode_(staffType);
      if (label && !seen.has(label)) { seen.add(label); options.push(label); }
    });
  });
  return options.sort((a, b) => a.localeCompare(b));
}

/**
 * Union of every School's own raw Designations (code-stripped, same as
 * getAllSchoolDesignationOptions_ above) PLUS getSchoolRoleExtras_ (Cluster
 * Head/BPO) from ANY school that has either flag set, PLUS
 * ADMIN_ROLE_OPTIONS_ (Super User) - the district-wide ROLE fallback for
 * the general-purpose "Show Roles" survey toggle, shown before a specific
 * School has narrowed it further (getSelectorRoleOptionsForSchool above).
 * Deliberately a separate function/list from getAllSchoolDesignationOptions_
 * rather than just adding these there too - Cluster Head/BPO/Super User
 * are roles, not Designations, per DIET Chamba's own clarification
 * (2026-08-29).
 */
function getAllSchoolRoleOptions_() {
  const data = getSchoolsData_(); // Utilities.gs - cached
  const seen = new Set();
  const options = [];
  Object.keys(data.infoByCode || {}).forEach(code => {
    const info = data.infoByCode[code];
    if (!info) return;
    (info.designations || []).forEach(staffType => {
      const label = stripStaffTypeCode_(staffType);
      if (label && !seen.has(label)) { seen.add(label); options.push(label); }
    });
    getSchoolRoleExtras_(info).forEach(label => { if (!seen.has(label)) { seen.add(label); options.push(label); } });
  });
  ADMIN_ROLE_OPTIONS_.forEach(label => { if (!seen.has(label)) { seen.add(label); options.push(label); } });
  return options.sort((a, b) => a.localeCompare(b));
}

/**
 * PUBLIC (google.script.run) endpoint - Index.html calls this every time
 * the Location picker's School selection changes on "Finish Registering",
 * to restrict the "Classes You Teach" checkboxes to only the classes that
 * actually exist at the selected school (e.g. a Primary school shouldn't
 * offer Class 9). Reads this school's own Classes list straight off
 * "Schools" (via getSchoolInfo_, Utilities.gs - hand-maintained directly
 * on "Schools", see getSchoolsData_) instead of a live Category lookup.
 * Returns { classes: [] } (client interprets this as "don't filter, show
 * every class 1-12 as usual") if the school isn't found, or that column is
 * blank - fails OPEN, same convention as getDesignationOptionsForSchool.
 */
function getClassOptionsForSchool(schoolCode) {
  const info = getSchoolInfo_(schoolCode); // Utilities.gs
  return { classes: info ? info.classes : [] };
}

/**
 * Finds a Teachers-sheet row by National_Code (trim/uppercase compare,
 * tolerant of how it's typed over WhatsApp) and confirms the typed Name
 * matches (trim + collapse whitespace + uppercase - exact after
 * normalizing, not fuzzy, per DIET Chamba's own call). Returns
 * { ok:true, name, udiseCode, staffType, mobile, schoolCategoryCode } on a
 * clean match, or { ok:false, message } with a WhatsApp-ready explanation
 * otherwise (code not found at all, code belongs to a non-teaching post -
 * see EXCLUDED_STAFF_TYPES_ - or the name doesn't match what's on file for
 * that code). Deliberately NOT cached the way getRoleScope_ (Markscode.gs)
 * and every other reference-sheet reader in this project are - at ~7,700+
 * rows across the whole district, the Teachers sheet's data is well past
 * CacheService's 100KB-per-key limit, so a cache.put() here would just
 * silently fail every time (caught, but never actually caching anything).
 * Reads the sheet fresh on every call instead - getDataRange().getValues()
 * on a sheet this size is still well within Apps Script's execution limits,
 * just not free; this only runs once per "register <code> ..." message, not
 * on any hot path.
 */
function lookupTeacherByNationalCode_(nationalCode, name) {
  const normCode = String(nationalCode || '').trim().toUpperCase();
  const normName = String(name || '').trim().replace(/\s+/g, ' ').toUpperCase();

  // Prefer the slim TeacherLookup sheet (buildTeacherLookupSheetPrompt_
  // above) when it's been built - same data, ~4x fewer cells to read on
  // every single register attempt. Falls back to the full Teachers sheet
  // if it hasn't been built yet, so this is a pure speed optimization,
  // never a hard dependency.
  const sheet = getTeacherLookupSheet_() || getTeachersSheet_();
  if (!sheet) return { ok: false, message: 'Registration by teacher code is not set up yet - message "register youremail@example.com" instead.' };

  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['UDISE_CODE', 'Teaching_Staff_Name', 'Staff_Type', 'Mobile_No', 'National_Code', 'School_Category_Code']);
  const teacherRows = values.slice(1)
    .filter(r => r[idx['National_Code']])
    .map(r => ({
      nationalCode: String(r[idx['National_Code']] || '').trim().toUpperCase(),
      name: String(r[idx['Teaching_Staff_Name']] || '').trim(),
      udiseCode: normalizeCode_(r[idx['UDISE_CODE']]), // Markscode.gs - tolerates UDISE_CODE being stored as Number vs Text differently than Sheet1's own School Code column
      staffType: String(r[idx['Staff_Type']] || '').trim(),
      mobile: String(r[idx['Mobile_No']] || '').trim(),
      schoolCategoryCode: String(r[idx['School_Category_Code']] || '').trim()
    }));

  const match = teacherRows.find(r => r.nationalCode === normCode);
  if (!match) {
    return { ok: false, message: 'That teacher code wasn\'t found in our records. Double-check it, or message "register youremail@example.com" instead.' };
  }
  if (EXCLUDED_STAFF_TYPES_.has(match.staffType)) {
    return { ok: false, message: 'That code belongs to a non-teaching post (' + match.staffType + '), not a recognized teaching post for self-registration. Contact Atul Mahajan, DIET Chamba @ 78762 48058.' };
  }
  const matchName = match.name.replace(/\s+/g, ' ').toUpperCase();
  if (matchName !== normName) {
    return { ok: false, message: 'That teacher code and name don\'t match our records. Double-check the spelling, or message "register youremail@example.com" instead.' };
  }

  return { ok: true, name: match.name, udiseCode: match.udiseCode, staffType: match.staffType, mobile: match.mobile, schoolCategoryCode: match.schoolCategoryCode };
}

// Header text for the one new fixed metadata column this feature adds to
// the Responses_Register sheet - deliberately NOT a survey QuestionID (see
// REGISTER_SURVEY_CONFIG's comment for why: a new question shifts every
// LATER question's column position for a survey whose response sheet
// already exists, which would silently corrupt alignment with the
// Verification Status/Verified By/Verified At columns that already sit at
// fixed positions there). Written/read entirely by this exact header
// string instead, same convention "Responder's Designation"/"Responder's
// Role" already use.
const RESPONDER_STAFF_CODE_COLUMN_ = "Responder's Staff Code";

/**
 * Appends RESPONDER_STAFF_CODE_COLUMN_ as a brand new LAST column on the
 * given response sheet if it doesn't already have one - safe to call on
 * every submission (idempotent, and appending past the last column can
 * never shift or overwrite anything that already exists). Returns its
 * 0-based column index either way. This is what lets the Teachers-sheet
 * integration ship without any manual "add this column yourself" step.
 */
function ensureResponderStaffCodeColumn_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const existing = headers.indexOf(RESPONDER_STAFF_CODE_COLUMN_);
  if (existing !== -1) return existing;

  const newCol = sheet.getLastColumn() + 1;
  sheet.getRange(1, newCol).setValue(RESPONDER_STAFF_CODE_COLUMN_);
  return newCol - 1;
}

/**
 * True if this email already has a row in the Responders roster - each
 * email is restricted to at most one row/school (2026-08-29), so a second
 * "Finish Registering" submission for an already-registered email is
 * rejected here (submitSurveyResponse, SurveysCode.gs) instead of silently
 * no-op'ing later at approval time (see approveRegistration_'s own
 * belt-and-suspenders duplicate check, which stays in place as a backstop
 * for rows added/edited by hand).
 */
function isEmailAlreadyRegistered_(email) {
  const addr = String(email || '').trim().toLowerCase();
  if (!addr) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return false;
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  if (idxEmail === -1) return false;
  return values.slice(CONFIG.HEADER_ROW).some(r => String(r[idxEmail] || '').trim().toLowerCase() === addr);
}

/**
 * True if this National_Code has already been used for a registration -
 * either a still-pending "Finish Registering" response (Responses_Register,
 * via RESPONDER_STAFF_CODE_COLUMN_) or an already-approved Responders row
 * (only checkable if you've added an optional "National Code" column to
 * Responders yourself - see approveRegistration_'s comment; silently
 * skipped if that column doesn't exist, same "optional column" convention
 * as every other add-on feature in this project).
 */
function isNationalCodeAlreadyUsed_(nationalCode) {
  const normCode = String(nationalCode || '').trim().toUpperCase();
  if (!normCode) return false;

  const respondersSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (respondersSheet) {
    const values = respondersSheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idxCode = headers.indexOf('National_Code');
    if (idxCode !== -1) {
      const used = values.slice(CONFIG.HEADER_ROW).some(r => String(r[idxCode] || '').trim().toUpperCase() === normCode);
      if (used) return true;
    }
  }

  const sheet = getOrCreateSurveyResponseSheet_(REGISTER_SURVEY_CONFIG.SURVEY_ID, null); // SurveysCode.gs
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idxStatus = headers.indexOf('Verification Status');
  const idxCode = headers.indexOf(RESPONDER_STAFF_CODE_COLUMN_);
  if (idxCode === -1) return false; // nobody's registered with a code yet - column doesn't exist

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  return data.some(r => {
    if (idxStatus !== -1 && String(r[idxStatus] || '').trim()) return false; // already actioned - not "pending" any more
    return String(r[idxCode] || '').trim().toUpperCase() === normCode;
  });
}

/**
 * Called from saveVerification (VerifyCode.gs) right after a "Finish
 * Registering" response is marked Verified - this is the ONLY point in the
 * whole self-registration flow that ever writes to the Responders roster.
 * Nothing before this (not "register email", not the survey submission
 * itself) creates or touches a Responders row at all - everything about
 * this person lives solely in their Responses_Register response row until
 * their immediate senior approves it right here. That's deliberate: an
 * unapproved claim about who someone is shouldn't be sitting in the same
 * roster that drives real system access, even in a blank/Pending form.
 *
 * Builds a brand-new Responders row entirely from the RESPONSE row/headers
 * passed in (email/mobile/whatsapp/block/cluster/school + each question's
 * own answer, looked up by position via getSurveyDefinition - the same
 * "column position by question order" convention getResponseForVerification/
 * saveVerification already use, robust to a question's TEXT being reworded
 * later since it doesn't key off the header string). Designation/Role use
 * finalDesignation/finalRole - what the approver is leaving in the "Your
 * Designation"/"Additional Role, if any" answers at the moment they click
 * Approve, which may differ from what the responder originally typed (see
 * saveVerification's call site) - finalDesignation is additionally
 * guaranteed by saveVerification to be a Staff_Type recognized under the
 * approver's own School_Category_Code before this function is ever reached
 * (see VerifyCode.gs's saveVerification).
 *
 * A no-op if a Responders row for this email already exists - shouldn't
 * normally happen (nothing creates one before this), but guards against a
 * stale response being approved twice (e.g. two people racing to approve
 * the same pending item) from creating a duplicate roster row.
 */
function approveRegistration_(row, headers, verifierEmail, verifiedAt, finalDesignation, finalRole) {
  const respVal_ = name => {
    const idx = headers.indexOf(name);
    return idx !== -1 ? row[idx] : '';
  };

  const email = String(respVal_("Responder's Email") || '').trim().toLowerCase();
  if (!email) return;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return;

  const values = sheet.getDataRange().getValues();
  const rHeaders = values[CONFIG.HEADER_ROW - 1];
  const idxRosterEmail = rHeaders.indexOf(CONFIG.COL_EMAIL);
  if (idxRosterEmail === -1) return;

  const alreadyExists = values.slice(CONFIG.HEADER_ROW).some(r => String(r[idxRosterEmail] || '').trim().toLowerCase() === email);
  if (alreadyExists) return;

  const def = getSurveyDefinition(REGISTER_SURVEY_CONFIG.SURVEY_ID); // SurveysCode.gs - cached
  const fixedColumnCount = responseFixedColumnCount_(headers); // SurveysCode.gs
  const answerFor_ = questionId => {
    const qIdx = def.questions.findIndex(q => q.questionId === questionId);
    return qIdx === -1 ? '' : (row[fixedColumnCount + qIdx] || '');
  };

  const newRow = new Array(rHeaders.length).fill('');
  function setIfPresent_(colName, value) {
    const idx = rHeaders.indexOf(colName);
    if (idx !== -1 && value) newRow[idx] = value;
  }
  const idxBlockCI = findColumnIndexCI_(rHeaders, 'Block_Name_&_Code'); // whitespace-tolerant, matches getRoleScope_'s own convention for this column
  const whatsapp = respVal_("Responder's WhatsApp");
  const block = String(respVal_("Responder's Block") || '').trim();

  newRow[idxRosterEmail] = email;
  setIfPresent_('Teaching_Staff_Name', answerFor_(REGISTER_SURVEY_CONFIG.Q_NAME));
  setIfPresent_(CONFIG.COL_DESIGNATION, finalDesignation);
  setIfPresent_(CONFIG.COL_ROLE, finalRole);
  setIfPresent_('UDISE_CODE', respVal_("Responder's School Code"));
  setIfPresent_('Cluster Name', respVal_("Responder's Cluster"));
  setIfPresent_('School_Name', respVal_("Responder's School Name"));
  setIfPresent_('WhatsAppNumber', whatsapp);
  setIfPresent_('Mobile Number', whatsapp); // this project only ever collects one phone number - the one verified over WhatsApp
  setIfPresent_('Sub_Taught', answerFor_(REGISTER_SURVEY_CONFIG.Q_SUBJECTS));
  setIfPresent_('Assigned Classes', answerFor_(REGISTER_SURVEY_CONFIG.Q_CLASSES));
  // Optional column - add "National_Code" to Responders yourself to enable
  // permanent single-use enforcement (isNationalCodeAlreadyUsed_ above) for
  // a code that's already been used in a PAST, already-approved
  // registration, not just a currently-pending one. Silently skipped if the
  // column doesn't exist, same convention as every other optional column
  // here (Sub_Taught, Assigned Classes, Pending Approval, ...).
  setIfPresent_('National_Code', respVal_(RESPONDER_STAFF_CODE_COLUMN_));
  if (idxBlockCI !== -1 && block) newRow[idxBlockCI] = block;
  setIfPresent_('Verification Status', 'Verified');
  setIfPresent_('Verified By', verifierEmail);
  setIfPresent_('Verified At', verifiedAt || new Date());

  sheet.appendRow(newRow);
  clearAllCaches_(); // Utilities.gs - Survey Engine caches (email_role_map_v1, etc.)
  clearMarksCaches_(); // Markscode.gs - bumps the epoch getRoleScope_ is keyed on. Needed
  // specifically because this person's email almost certainly already has a
  // CACHED "no role" getRoleScope_ result sitting there from before approval -
  // just reaching "Finish Registering" requires verifying email+WhatsApp,
  // which calls getResponderIdentitySummary_ -> getRoleScope_ for this same
  // email while they still had no Responders row at all. Without this, the
  // identity strip (and Marks Collection access) can silently stay blank for
  // up to MARKS_CONFIG.CACHE_SECONDS after approval, even though the roster
  // row is already correct - clearAllCaches() alone does not cover this,
  // since Marks Collection caches are a separate namespace (see
  // clearMarksCaches's own comment for why).

  sendRoutedEmail_(block, email, 'Your ' + CONFIG.APP_TITLE + ' account is approved', // Auth.gs
    'Good news! Your registration has been reviewed and approved. You now have full access - message "ConnectDIETChamba" to our WhatsApp number to get started.'
  );

  logActivity_(ACTIVITY_TYPES.REGISTRATION_APPROVED, { email: email, phone: whatsapp, designation: finalDesignation, block: block, details: 'Approved by ' + verifierEmail }); // Utilities.gs
}

/**
 * "Edit My Profile" (2026-08-30) - builds the prefill for a RETURNING
 * responder re-visiting "Finish Registering" to correct their own already-
 * approved details, sourced from their OWN current Responders row (instead
 * of a Teachers-sheet lookup, which is what a brand-new "register <code>
 * <name> <email>" match uses - see handleRegisterKeyword_/
 * applyRegisterPrefill_ in Index.html). Same `prefill` shape that path
 * produces, PLUS role/subjects/classes, which a first-time Teachers-code
 * match never had to offer since the Teachers sheet doesn't carry them.
 *
 * Deliberately single-row-only: a multi-school teacher has one Responders
 * row PER SCHOOL, each with potentially different Subjects/Classes (see
 * CLAUDE.md's "Multi-school teachers" note) - there's no way for a single
 * "Edit My Profile" tap to know which of their schools it's meant to edit,
 * so this returns { ok:false, reason:'multiple' } rather than guessing.
 * handleEditProfileTap_ (Auth.gs) bounces that to a "contact the admin"
 * message, the same fallback already used for an ambiguous WhatsApp number.
 */
function buildProfileEditPrefill_(email) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return { ok: false, reason: 'none' };
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL); // findColumnIndexCI_ is in MarksCode.gs
  if (idxEmail === -1) return { ok: false, reason: 'none' };

  const normEmail = String(email || '').trim().toLowerCase();
  const matches = values.slice(CONFIG.HEADER_ROW).filter(r => String(r[idxEmail] || '').trim().toLowerCase() === normEmail);
  if (matches.length === 0) return { ok: false, reason: 'none' };
  if (matches.length > 1) return { ok: false, reason: 'multiple' };

  const row = matches[0];
  const val_ = name => {
    const idx = findColumnIndexCI_(headers, name);
    return idx !== -1 ? String(row[idx] || '') : '';
  };
  return {
    ok: true,
    prefill: {
      name: val_('Teaching_Staff_Name'),
      designation: val_(CONFIG.COL_DESIGNATION),
      role: val_(CONFIG.COL_ROLE),
      schoolCode: val_('UDISE_CODE'),
      subjects: val_('Sub_Taught'),
      classes: val_('Assigned Classes')
    }
  };
}

/**
 * "Edit My Profile"'s immediate-effect tier (2026-08-30) - Name/Subjects/
 * Classes carry no access-control weight, so they're written to the
 * existing Responders row the moment the edit is SUBMITTED, without
 * waiting for a senior's approval - see submitSurveyResponse's
 * isProfileEditSubmission branch (SurveysCode.gs) for the call site.
 * School Code/Designation/Role are the OTHER half of the split-approval
 * design - those still wait for applyProfileEditApproval_ below, via the
 * normal Verify queue, since they drive who can see/enter what.
 *
 * No-ops (rather than guessing) unless `email` matches EXACTLY ONE
 * Responders row - mirrors buildProfileEditPrefill_'s own single-row-only
 * restriction; by the time a submission reaches here it should already be
 * exactly one (handleEditProfileTap_ only ever sent the link when it was),
 * but re-checked defensively in case a second row appeared in between.
 */
function applyProfileEditSafeFields_(email, fields) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return;
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL); // findColumnIndexCI_ is in MarksCode.gs
  if (idxEmail === -1) return;

  const normEmail = String(email || '').trim().toLowerCase();
  const matchingRows = [];
  values.slice(CONFIG.HEADER_ROW).forEach((r, i) => {
    if (String(r[idxEmail] || '').trim().toLowerCase() === normEmail) matchingRows.push(CONFIG.HEADER_ROW + i + 1); // 1-based sheet row
  });
  if (matchingRows.length !== 1) return;

  const sheetRow = matchingRows[0];
  function setCell_(colName, value) {
    const idx = headers.indexOf(colName);
    if (idx !== -1 && value) sheet.getRange(sheetRow, idx + 1).setValue(value);
  }
  setCell_('Teaching_Staff_Name', fields.name);
  setCell_('Sub_Taught', fields.subjects);
  setCell_('Assigned Classes', fields.classes);

  clearAllCaches_(); // Utilities.gs
  clearMarksCaches_(); // Markscode.gs
  logActivity_(ACTIVITY_TYPES.PROFILE_EDIT_AUTO_APPLIED, { email: normEmail, details: 'Name/Subjects/Classes updated' }); // Utilities.gs
}

/**
 * "Edit My Profile"'s approval-gated tier (2026-08-30) - called from
 * saveVerification (VerifyCode.gs) in place of approveRegistration_ when
 * this "Finish Registering" submission's email already has a Responders
 * row (i.e. this is an edit of an existing responder, not a first-time
 * registration - approveRegistration_ itself refuses to touch a row that
 * already exists, by design, so it can never accidentally run this path).
 * UPDATES the single existing row in place instead of appending a new one -
 * see buildProfileEditPrefill_'s comment for why this is single-row-only
 * and what happens for a multi-school teacher (that case never reaches
 * here at all: handleEditProfileTap_ never sends the edit link in the
 * first place, so no submission - and thus no approval - to act on).
 *
 * Name/Subjects/Classes were already applied immediately at submission
 * time (applyProfileEditSafeFields_ above) - reapplied here too (harmless,
 * idempotent) in case the approver hand-edited one of them on the Verify
 * screen before approving. Designation/Role/School Code/Cluster/School
 * Name are the fields this approval step actually exists to gate.
 */
function applyProfileEditApproval_(row, headers, verifierEmail, verifiedAt, finalDesignation, finalRole) {
  const respVal_ = name => {
    const idx = headers.indexOf(name);
    return idx !== -1 ? row[idx] : '';
  };

  const email = String(respVal_("Responder's Email") || '').trim().toLowerCase();
  if (!email) return;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return;

  const values = sheet.getDataRange().getValues();
  const rHeaders = values[CONFIG.HEADER_ROW - 1];
  const idxRosterEmail = rHeaders.indexOf(CONFIG.COL_EMAIL);
  if (idxRosterEmail === -1) return;

  const matchingRows = [];
  values.slice(CONFIG.HEADER_ROW).forEach((r, i) => {
    if (String(r[idxRosterEmail] || '').trim().toLowerCase() === email) matchingRows.push(CONFIG.HEADER_ROW + i + 1);
  });
  if (matchingRows.length !== 1) return; // 0 shouldn't happen (this function only ever runs when a row was confirmed to exist); >1 is now-ambiguous - leave for manual handling rather than guess which row

  const sheetRow = matchingRows[0];
  const def = getSurveyDefinition(REGISTER_SURVEY_CONFIG.SURVEY_ID); // SurveysCode.gs - cached
  const fixedColumnCount = responseFixedColumnCount_(headers); // SurveysCode.gs
  const answerFor_ = questionId => {
    const qIdx = def.questions.findIndex(q => q.questionId === questionId);
    return qIdx === -1 ? '' : (row[fixedColumnCount + qIdx] || '');
  };

  function setCell_(colName, value) {
    const idx = rHeaders.indexOf(colName);
    if (idx !== -1 && value) sheet.getRange(sheetRow, idx + 1).setValue(value);
  }
  const idxBlockCI = findColumnIndexCI_(rHeaders, 'Block_Name_&_Code');
  const block = String(respVal_("Responder's Block") || '').trim();

  setCell_('Teaching_Staff_Name', answerFor_(REGISTER_SURVEY_CONFIG.Q_NAME));
  setCell_('Sub_Taught', answerFor_(REGISTER_SURVEY_CONFIG.Q_SUBJECTS));
  setCell_('Assigned Classes', answerFor_(REGISTER_SURVEY_CONFIG.Q_CLASSES));

  setCell_(CONFIG.COL_DESIGNATION, finalDesignation);
  setCell_(CONFIG.COL_ROLE, finalRole);
  setCell_('UDISE_CODE', respVal_("Responder's School Code"));
  setCell_('Cluster Name', respVal_("Responder's Cluster"));
  setCell_('School_Name', respVal_("Responder's School Name"));
  if (idxBlockCI !== -1 && block) sheet.getRange(sheetRow, idxBlockCI + 1).setValue(block);
  setCell_('Verified By', verifierEmail);
  setCell_('Verified At', verifiedAt || new Date());

  clearAllCaches_(); // Utilities.gs - Survey Engine caches (email_role_map_v1, etc.)
  clearMarksCaches_(); // Markscode.gs - see approveRegistration_'s own comment for why this is needed separately

  sendRoutedEmail_(block, email, 'Your ' + CONFIG.APP_TITLE + ' profile update is approved', // Auth.gs
    'Good news! The profile changes you submitted have been reviewed and approved.'
  );

  logActivity_(ACTIVITY_TYPES.PROFILE_EDIT_APPROVED, { email: email, designation: finalDesignation, block: block, details: 'Approved by ' + verifierEmail }); // Utilities.gs
}

/**
 * Optional safety net - only sends if a "SELF_REGISTER_NOTIFY_EMAIL"
 * Script Property is set (Project Settings > Script Properties, same place
 * MSG91_AUTHKEY lives). Silently does nothing if it isn't configured, same
 * "optional, safe no-op" convention as every other add-on feature in this
 * project. Approval itself no longer routes through a single fixed admin -
 * it's the responder's own immediate senior, discovered dynamically via
 * Verify's existing pending-list logic - so this is just an FYI copy, and
 * genuinely useful as a fallback for the one case that logic can't cover
 * on its own: if no immediate senior can be determined for what this
 * person claimed (an unfilled post, or a misconfigured Hierarchy), nobody's
 * Verify list will ever surface it, and this notification is the only
 * signal anyone gets that it needs manual attention.
 */
function notifyAdminOfPendingRegistration_(email, name, designation, schoolCode) {
  const notifyEmail = PropertiesService.getScriptProperties().getProperty('SELF_REGISTER_NOTIFY_EMAIL');
  if (!notifyEmail) return;
  try {
    MailApp.sendEmail({
      to: notifyEmail,
      subject: 'New self-registration - ' + CONFIG.APP_TITLE,
      body: 'A new self-registration was just submitted:\n\n' +
        'Email: ' + email + '\nName: ' + name + '\nDesignation: ' + designation + '\nSchool Code: ' + (schoolCode || '(none given)') + '\n\n' +
        'This is an FYI copy - it\'ll be reviewed by their immediate senior via the Verify app automatically. ' +
        'If nobody ever reviews it (e.g. no immediate senior exists yet for this Designation/School), open the "' +
        REGISTER_SURVEY_CONFIG.SURVEY_ID + '" response in the Responses_Register spreadsheet and add this person to Responders by hand - ' +
        'nothing is added there automatically until an approval goes through Verify.'
    });
  } catch (e) {
    Logger.log('notifyAdminOfPendingRegistration_ failed: ' + e);
  }
}
