/**
 * ============================================================
 * SURVEY BUILDER (Builder.gs)
 * ============================================================
 * Lets an admin create AND edit surveys through a form-based UI instead
 * of hand-editing the Surveys/Questions/Options sheets directly - this
 * closes off the whole class of bugs that come from typos, misaligned
 * columns, or inconsistent formatting when editing raw spreadsheet cells
 * (several of which we've hit and fixed elsewhere in this project - a
 * stray trailing space in a header name once broke WhatsApp matching for
 * the entire district).
 *
 * ACCESS: gated to BUILDER_CONFIG.ALLOWED_ROLES only, checked against the
 * UNION of a person's Designation and Role columns (via getRolesForEmail_,
 * Utilities.gs) - same convention used everywhere else in this project,
 * so "Survey Creator" or "Super User" grants access whether it's
 * set as their formal Designation or an additional assigned Role. Checked
 * server-side in every function here (requireBuilderAccess_) - this is
 * what actually matters; Builder.html's own UI check is just for a
 * faster, friendlier denial without a round trip.
 *
 * RESPONSE-SAFETY LOCK: once a survey has ANY responses on file, its
 * EXISTING questions' Question text/Type/Order become read-only, and
 * removing them is blocked entirely - changing those after responses
 * exist would misalign the Responses sheet's already-built header row
 * against data already collected. Everything else (survey-level fields,
 * Required, Designation, an existing question's Options, and adding
 * brand-new questions) stays freely editable regardless, since none of
 * that risks corrupting existing response rows.
 */

const BUILDER_CONFIG = {
  ALLOWED_ROLES: ['Survey Creator', 'Super User'],
  QUESTION_TYPES: ['TEXT', 'TEXTAREA', 'NUMBER', 'DATE', 'DROPDOWN', 'RADIO', 'CHECKBOX', 'PICTURE']
};

/**
 * ONE-TIME fix (2026-09-08, "The data you entered in cell E58 violates the
 * data validation rules... Please enter one of the following values: TEXT,
 * TEXTAREA, NUMBER, DATE, DROPDOWN, RADIO, CHECKBOX, Picture" - reported
 * live while creating a PICTURE-type question). Every piece of CODE in
 * this project (Builder.html's BUILDER_QUESTION_TYPES, this file's own
 * QUESTION_TYPES above, Index.html, SurveysCode.gs) consistently reads/
 * writes the all-caps "PICTURE" - only the Questions sheet's own Data
 * Validation rule on its Type column had drifted to accept title-case
 * "Picture" instead, rejecting the very value every save path actually
 * sends. Run this once (select from the editor's function dropdown) to
 * rebuild that rule with BUILDER_CONFIG.QUESTION_TYPES verbatim, inheriting
 * whatever reject-vs-warn setting the existing rule already had. Applies
 * to the WHOLE Type column below the header (not just row 58), so this
 * also catches any other row that may have drifted the same way. Delete
 * this function once run - it has no role in serving the app afterward,
 * same convention as GenerateDummyMarks.gs. No trailing underscore
 * (unlike this project's usual "private helper" naming convention) -
 * deliberately, so it actually appears in the editor's Run function
 * dropdown and can be selected/run directly.
 */
function fixQuestionsTypeColumnValidation() {
  requireEditorContext_();
  const sheet = mustGetSheet_(CONFIG.QUESTIONS_SHEET_NAME); // Utilities.gs
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const typeCol = headers.indexOf('Type') + 1;
  if (typeCol === 0) throw new Error('Questions sheet has no "Type" column - check headers.');

  // Generous row count (existing rows plus headroom for future ones), not
  // just sheet.getLastRow() - a validation rule that stops partway down the
  // column would just reproduce this exact bug for the next new row added
  // past wherever it ends.
  const numRows = Math.max(sheet.getLastRow() - 1, 1000);
  const existing = sheet.getRange(2, typeCol).getDataValidation();
  const allowInvalid = existing ? existing.getAllowInvalid() : false;

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(BUILDER_CONFIG.QUESTION_TYPES, true)
    .setAllowInvalid(allowInvalid)
    .build();

  sheet.getRange(2, typeCol, numRows, 1).setDataValidation(rule);
  Logger.log('Questions sheet Type column (col ' + typeCol + ', rows 2-' + (numRows + 1) + ') data validation rebuilt with: ' + BUILDER_CONFIG.QUESTION_TYPES.join(', '));
}

/** Verifies + checks Designation access - throws if either fails. Mirrors requireVerifiedScope_'s pattern (MarksCode.gs). */
function requireBuilderAccess_(email, emailToken, whatsappSessionToken) {
  if (!isEmailVerified_(email, emailToken)) {
    throw new Error('Please verify your Email ID first.');
  }
  if (!getVerifiedWhatsAppSession_(whatsappSessionToken, email)) {
    throw new Error('Please verify your WhatsApp number first.');
  }
  const roles = getRolesForEmail_(email);
  const lowerRoles = roles.map(r => r.toLowerCase());
  const allowed = BUILDER_CONFIG.ALLOWED_ROLES.some(d => lowerRoles.includes(d.toLowerCase()));
  if (!allowed) {
    throw new Error('The Exam/Form Creator is only available to: ' + BUILDER_CONFIG.ALLOWED_ROLES.join(', ') + '.');
  }
  return roles;
}

/**
 * Looks up who created a survey (Surveys."Created By", written once at
 * creation time by saveSurveyFromBuilder) - blank/'' if the column
 * doesn't exist, the survey predates this feature, or it was made outside
 * the Builder entirely (a manually-edited sheet row).
 */
function getCreatedByForSurvey_(surveyId) {
  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxSurveyId = headers.indexOf('SurveyID');
  const idxCreatedBy = headers.indexOf('Created By');
  if (idxSurveyId === -1 || idxCreatedBy === -1) return '';
  const row = values.slice(CONFIG.HEADER_ROW).find(r => String(r[idxSurveyId]).trim() === surveyId);
  return row ? String(row[idxCreatedBy] || '').trim() : '';
}

/**
 * Who can edit an EXISTING survey: a Super User, always - or whoever's
 * recorded as its creator, if anyone is. A survey with no recorded
 * creator (predates "Created By", or was made outside the Builder) stays
 * editable by any Survey Creator, same as before this restriction existed
 * - there's no ownership info to enforce for those. Creating a brand-new
 * survey is unaffected by any of this; it's only existing-survey editing
 * that's restricted.
 */
function canEditSurvey_(email, isSuperUser, createdBy) {
  if (isSuperUser) return true;
  if (!createdBy) return true;
  return String(email || '').trim().toLowerCase() === createdBy.toLowerCase();
}

/**
 * True if this survey has at least one response on file - checks its
 * recorded external spreadsheet first (getRecordedResponseSpreadsheetId_,
 * SurveysCode.gs), falling back to a legacy tab in the central
 * spreadsheet, same resolution order as getOrCreateSurveyResponseSheet_.
 */
function checkSurveyHasResponses_(surveyId) {
  const sheetName = ('Responses_' + surveyId).substring(0, 100);
  const externalId = getRecordedResponseSpreadsheetId_(surveyId);
  let sheet = null;
  if (externalId) {
    try { sheet = SpreadsheetApp.openById(externalId).getSheetByName(sheetName); } catch (e) {}
  }
  if (!sheet) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  }
  if (!sheet) return false;
  return sheet.getLastRow() > 1; // more than just the header row
}

/** Lists every survey (active or not) for the builder's home screen. */
function getAllSurveysForBuilder(email, emailToken, whatsappSessionToken) {
  const roles = requireBuilderAccess_(email, emailToken, whatsappSessionToken);
  const isSuperUser = roles.map(r => r.toLowerCase()).includes('super user');

  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Survey Name', 'Active']);
  const idxTitle = headers.indexOf('Title');
  const idxCreatedBy = headers.indexOf('Created By');

  return values.slice(CONFIG.HEADER_ROW)
    .filter(r => r[idx['SurveyID']])
    .map(r => {
      const surveyId = String(r[idx['SurveyID']]).trim();
      const surveyName = String(r[idx['Survey Name']] || '').trim();
      const title = idxTitle !== -1 ? String(r[idxTitle] || '').trim() : '';
      const createdBy = idxCreatedBy !== -1 ? String(r[idxCreatedBy] || '').trim() : '';
      return {
        surveyId: surveyId,
        name: title || surveyName,
        active: parseYesNo_(r[idx['Active']], false),
        hasResponses: checkSurveyHasResponses_(surveyId),
        createdBy: createdBy,
        canEdit: canEditSurvey_(email, isSuperUser, createdBy)
      };
    });
}

/** Returns the full survey + questions for editing, or a blank template if surveyId is empty (new survey). */
function getSurveyForEdit(email, emailToken, whatsappSessionToken, surveyId) {
  const roles = requireBuilderAccess_(email, emailToken, whatsappSessionToken);

  if (!surveyId) {
    return Object.assign(
      {
        surveyId: '', surveyName: '', title: '', instructions: '', designation: '', startDate: '', lastDate: '', active: false, locationHeading: '',
        designationLabel: '', rolesLabel: '', classesLabel: '', requireVerification: false,
        schoolsAllowed: [], schoolsRestricted: [], blocksAllowed: [], blocksRestricted: [],
        clustersAllowed: [], clustersRestricted: [], classesAllowed: [], classesRestricted: [],
        schoolCategoriesAllowed: [], schoolCategoriesRestricted: [],
        hasResponses: false, questions: [], designationOptions: getStaffTypeDesignationOptions_() // RegisterCode.gs
      },
      buildExamPickerOptions_() // Buildercode.gs - Schools/Blocks/Clusters/Classes/School Categories option lists + narrowing metadata; same picker data the Exam Builder uses, "subjects" here is simply unused
    );
  }

  const isSuperUser = roles.map(r => r.toLowerCase()).includes('super user');
  const createdBy = getCreatedByForSurvey_(surveyId);
  if (!canEditSurvey_(email, isSuperUser, createdBy)) {
    throw new Error('Only the Survey Creator who created this data collection, or a Super User, can edit it.');
  }

  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Survey Name', 'Active', 'Last Date']);
  const idxInstructions = headers.indexOf('Instructions');
  const idxDesignation = headers.indexOf('Authorised Responders'); // was "Designation" (itself renamed from "Audience" earlier) - 2026-08-29
  const idxTitle = headers.indexOf('Title');
  // 2026-08-29: these four used to be Yes/No toggles ("Show Location"/
  // "Show Designation"/"Show Roles"/"Show Classes") - renamed, and the
  // CELL VALUE is now the label/heading text shown to responders instead
  // of a plain Yes/No (blank = off, see buildSurveyDefinition_,
  // SurveysCode.gs).
  const idxLocationHeading = headers.indexOf('Block\\Cluster\\School'); // was "Location Heading" (itself renamed from "Show Location") - 2026-08-29
  const idxDesignationLabel = headers.indexOf('Designation');
  const idxRolesLabel = headers.indexOf('Assigned Roles');
  const idxClassesLabel = headers.indexOf('Assigned Classes');
  const idxRequireVerification = headers.indexOf('Require Verification');
  const idxStartDate = headers.indexOf('Start Date'); // optional - add this column to Surveys yourself if you want a Start Date collected alongside Last Date

  const row = values.slice(CONFIG.HEADER_ROW).find(r => String(r[idx['SurveyID']]).trim() === surveyId);
  if (!row) throw new Error('Data collection "' + surveyId + '" not found.');

  const lastDateRaw = row[idx['Last Date']];
  const lastDate = lastDateRaw ? new Date(lastDateRaw) : null;
  const startDateRaw = idxStartDate !== -1 ? row[idxStartDate] : null;
  const startDate = startDateRaw ? new Date(startDateRaw) : null;

  const qSheet = mustGetSheet_(CONFIG.QUESTIONS_SHEET_NAME);
  const qValues = qSheet.getDataRange().getValues();
  const qHeaders = qValues[CONFIG.HEADER_ROW - 1];
  const qIdx = colIndexes_(qHeaders, ['SurveyID', 'Order', 'QuestionID', 'Question', 'Type', 'Required', 'Options']);
  const qIdxDesignation = qHeaders.indexOf('Designation');
  const qIdxValidation = qHeaders.indexOf('Validation'); // optional - add this column to Questions if you want validation rules to persist

  const optionsMap = readOptionsMap_(); // SurveysCode.gs

  const questions = qValues.slice(CONFIG.HEADER_ROW)
    .filter(r => String(r[qIdx['SurveyID']]).trim() === surveyId && r[qIdx['QuestionID']])
    .map(r => {
      const groupKey = String(r[qIdx['Options']] || '').trim();
      const rule = qIdxValidation !== -1 ? parseValidationRule_(r[qIdxValidation]) : null; // Utilities.gs
      return {
        questionId: String(r[qIdx['QuestionID']]).trim(),
        order: Number(r[qIdx['Order']]) || 0,
        question: String(r[qIdx['Question']] || '').trim(),
        type: String(r[qIdx['Type']] || 'TEXT').trim().toUpperCase(),
        required: parseBool_(r[qIdx['Required']]),
        options: (optionsMap[groupKey] || []).join('\n'),
        designation: qIdxDesignation !== -1 ? String(r[qIdxDesignation] || '').trim() : '',
        validationMobile: !!(rule && rule.mobile),
        validationEmail: !!(rule && rule.email),
        validationMin: rule && rule.min !== undefined ? rule.min : '',
        validationMax: rule && rule.max !== undefined ? rule.max : ''
      };
    })
    .sort((a, b) => a.order - b.order);

  const schools = readExamDimensionForEdit_(headers, row, 'Schools');
  const blocks = readExamDimensionForEdit_(headers, row, 'Blocks');
  const clusters = readExamDimensionForEdit_(headers, row, 'Clusters');
  const classesRestriction = readExamDimensionForEdit_(headers, row, 'Classes');
  const schoolCategories = readExamDimensionForEdit_(headers, row, 'School Categories');

  return Object.assign({
    surveyId: surveyId,
    surveyName: String(row[idx['Survey Name']] || '').trim(),
    title: idxTitle !== -1 ? String(row[idxTitle] || '').trim() : '',
    instructions: idxInstructions !== -1 ? String(row[idxInstructions] || '').trim() : '',
    designation: idxDesignation !== -1 ? String(row[idxDesignation] || '').trim() : '',
    startDate: startDate ? Utilities.formatDate(startDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    lastDate: lastDate ? Utilities.formatDate(lastDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    active: parseYesNo_(row[idx['Active']], false),
    locationHeading: idxLocationHeading !== -1 ? String(row[idxLocationHeading] || '').trim() : '',
    designationLabel: idxDesignationLabel !== -1 ? String(row[idxDesignationLabel] || '').trim() : '',
    rolesLabel: idxRolesLabel !== -1 ? String(row[idxRolesLabel] || '').trim() : '',
    classesLabel: idxClassesLabel !== -1 ? String(row[idxClassesLabel] || '').trim() : '',
    requireVerification: idxRequireVerification !== -1 ? parseYesNo_(row[idxRequireVerification], false) : false,
    hasResponses: checkSurveyHasResponses_(surveyId),
    questions: questions,
    schoolsAllowed: schools.allowed, schoolsRestricted: schools.restricted,
    blocksAllowed: blocks.allowed, blocksRestricted: blocks.restricted,
    clustersAllowed: clusters.allowed, clustersRestricted: clusters.restricted,
    classesAllowed: classesRestriction.allowed, classesRestricted: classesRestriction.restricted,
    schoolCategoriesAllowed: schoolCategories.allowed, schoolCategoriesRestricted: schoolCategories.restricted,
    // Checkbox choices for the survey-level "Who can access this survey"
    // field (Builder.html) - same Staff_Type-derived vocabulary the
    // "Finish Registering" Designation/Role dropdowns use, so anything
    // pickable here is guaranteed to match what a real Responders row can
    // actually hold - see getStaffTypeDesignationOptions_ (RegisterCode.gs).
    designationOptions: getStaffTypeDesignationOptions_()
  }, buildExamPickerOptions_()); // Buildercode.gs - same Schools/Blocks/Clusters/Classes/School Categories picker data + narrowing metadata the Exam Builder uses ("subjects" unused here)
}

/**
 * Creates or updates a survey. payload:
 * {
 *   surveyId, surveyName, title, instructions, designation, startDate, lastDate, active,
 *   questions: [{ questionId, question, type, required, options, designation }, ...] // in the desired Order
 * }
 * A blank questionId means "brand new question" - one gets auto-assigned
 * (Q1, Q2, ... skipping any already in use). Existing QuestionIDs are
 * never changed once assigned, since that's what ties a Responses sheet
 * column and any already-collected answers together.
 */
function saveSurveyFromBuilder(email, emailToken, whatsappSessionToken, payload) {
  const roles = requireBuilderAccess_(email, emailToken, whatsappSessionToken);
  const isSuperUser = roles.map(r => r.toLowerCase()).includes('super user');

  const surveyId = String(payload.surveyId || '').trim();
  if (!surveyId) return { status: 'error', message: 'Data Collection ID is required.' };
  if (!/^[A-Za-z0-9_-]+$/.test(surveyId)) return { status: 'error', message: 'Data Collection ID can only contain letters, numbers, hyphens, and underscores - no spaces.' };
  const surveyName = String(payload.surveyName || '').trim();
  if (!surveyName) return { status: 'error', message: 'Data Collection Name is required.' };
  if (!payload.questions || payload.questions.length === 0) return { status: 'error', message: 'Add at least one question.' };

  const existingCreatedBy = getCreatedByForSurvey_(surveyId);
  if (existingCreatedBy && !canEditSurvey_(email, isSuperUser, existingCreatedBy)) {
    return { status: 'error', message: 'Only the Survey Creator who created this data collection, or a Super User, can edit it.' };
  }

  // Only a Super User can activate a survey - someone with the Survey Creator role can
  // create and fully edit one, but it stays Inactive (pending approval)
  // regardless of what's sent here, until a Super User reviews and
  // switches it on themselves. This is enforced HERE, server-side - the
  // client-side checkbox being disabled for a non-Super-User is only a
  // UI convenience, not what actually stops this.
  const requestedActive = !!payload.active;
  const effectiveActive = isSuperUser ? requestedActive : false;
  const downgraded = requestedActive && !effectiveActive;

  const hasResponses = checkSurveyHasResponses_(surveyId);

  // ---- Survey-level row (Surveys sheet) ----
  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Survey Name', 'Active', 'Last Date']);
  const idxInstructions = headers.indexOf('Instructions');
  const idxDesignation = headers.indexOf('Authorised Responders'); // was "Designation" (itself renamed from "Audience" earlier) - 2026-08-29
  const idxTitle = headers.indexOf('Title');
  // 2026-08-29: renamed from Yes/No toggles ("Show Location"/"Show
  // Designation"/"Show Roles"/"Show Classes") - the cell value is now the
  // label/heading text itself (blank = off), resolved client-side
  // (resolveToggleLabel_, Builder.html) so payload.locationHeading etc.
  // arrive here already blank-or-a-real-label, nothing left to resolve.
  const idxLocationHeading = headers.indexOf('Block\\Cluster\\School'); // was "Location Heading" (itself renamed from "Show Location") - 2026-08-29 - optional, add this column to Surveys yourself if you want this checkbox to persist
  const idxDesignationLabel = headers.indexOf('Designation'); // optional - same convention as Block\Cluster\School
  const idxRolesLabel = headers.indexOf('Assigned Roles'); // optional - same convention as Block\Cluster\School
  const idxClassesLabel = headers.indexOf('Assigned Classes'); // optional - same convention as Block\Cluster\School
  const idxRequireVerification = headers.indexOf('Require Verification'); // optional - add this column to Surveys yourself if you want this checkbox to persist
  const idxCreatedBy = headers.indexOf('Created By'); // optional - add this column to Surveys yourself if you want the response spreadsheet auto-shared with its creator (see createExternalResponseSpreadsheet_, SurveysCode.gs)
  const idxStartDate = headers.indexOf('Start Date'); // optional - add this column to Surveys yourself if you want a Start Date collected alongside Last Date
  // Creator's Name/Designation (2026-09-04) - optional columns, auto-filled
  // (not collected from the Builder form) from the creator's OWN Responders
  // row via getResponderIdentitySummary_ (Utilities.gs, the same identity
  // lookup Reports' getReportFilters uses) - same "set only on creation,
  // never overwritten on later edits" convention as Created By above, since
  // all three describe whoever ORIGINALLY made this survey, not the most
  // recent editor.
  const idxCreatorsName = headers.indexOf("Creator's Name");
  const idxCreatorsDesignation = headers.indexOf("Creator's Designation");

  const existingRowOffset = values.slice(CONFIG.HEADER_ROW).findIndex(r => String(r[idx['SurveyID']]).trim() === surveyId);
  const isNewSurvey = existingRowOffset === -1;

  if (!isNewSurvey && hasResponses) {
    // SurveyID itself can never change once responses exist - that's the
    // key tying everything together. This is enforced implicitly here
    // (we always match/write by the SAME surveyId), just noting it since
    // it's the most fundamental part of the response-safety lock.
  }

  const surveyRow = new Array(headers.length).fill('');
  if (!isNewSurvey) values[CONFIG.HEADER_ROW + existingRowOffset].forEach((v, i) => { surveyRow[i] = v; });
  surveyRow[idx['SurveyID']] = surveyId;
  surveyRow[idx['Survey Name']] = surveyName;
  surveyRow[idx['Active']] = effectiveActive ? 'TRUE' : 'FALSE';
  surveyRow[idx['Last Date']] = payload.lastDate ? new Date(payload.lastDate) : '';
  if (idxStartDate !== -1) surveyRow[idxStartDate] = payload.startDate ? new Date(payload.startDate) : '';
  if (idxInstructions !== -1) surveyRow[idxInstructions] = payload.instructions || '';
  if (idxDesignation !== -1) surveyRow[idxDesignation] = payload.designation || '';
  if (idxTitle !== -1) surveyRow[idxTitle] = payload.title || '';
  if (idxLocationHeading !== -1) surveyRow[idxLocationHeading] = payload.locationHeading || '';
  if (idxDesignationLabel !== -1) surveyRow[idxDesignationLabel] = payload.designationLabel || '';
  if (idxRolesLabel !== -1) surveyRow[idxRolesLabel] = payload.rolesLabel || '';
  if (idxClassesLabel !== -1) surveyRow[idxClassesLabel] = payload.classesLabel || '';
  if (idxRequireVerification !== -1) surveyRow[idxRequireVerification] = payload.requireVerification ? 'Yes' : 'No';
  // Only set on creation, never overwritten on later edits - if a
  // different Survey Creator or a Super User edits this survey later, the
  // response spreadsheet still gets shared with whoever ORIGINALLY built
  // it, not the most recent editor.
  if (idxCreatedBy !== -1 && isNewSurvey) surveyRow[idxCreatedBy] = email;
  if ((idxCreatorsName !== -1 || idxCreatorsDesignation !== -1) && isNewSurvey) {
    const creatorIdentity = getResponderIdentitySummary_(email); // Utilities.gs - null if this email has no Responders row at all
    if (creatorIdentity) {
      if (idxCreatorsName !== -1) surveyRow[idxCreatorsName] = creatorIdentity.name || '';
      if (idxCreatorsDesignation !== -1) surveyRow[idxCreatorsDesignation] = creatorIdentity.designation || '';
    }
  }

  // Where this data collection is being collected - same 5 Allowed/
  // Restricted dimension pairs (minus Subjects, which is Marks/Exam-
  // specific) as the Exam Builder, optional columns, add them to Surveys
  // yourself to enable each one. Enforced in submitSurveyResponse
  // (SurveysCode.gs) via checkSurveyRestrictions_, mirroring
  // examLocationEligible_ (Markscode.gs).
  writeDimensionColumns_(headers, surveyRow, 'Schools', payload.schoolsAllowed, payload.schoolsRestricted);
  writeDimensionColumns_(headers, surveyRow, 'Blocks', payload.blocksAllowed, payload.blocksRestricted);
  writeDimensionColumns_(headers, surveyRow, 'Clusters', payload.clustersAllowed, payload.clustersRestricted);
  writeDimensionColumns_(headers, surveyRow, 'Classes', payload.classesAllowed, payload.classesRestricted);
  writeDimensionColumns_(headers, surveyRow, 'School Categories', payload.schoolCategoriesAllowed, payload.schoolCategoriesRestricted);

  if (isNewSurvey) {
    sheet.appendRow(surveyRow);
  } else {
    sheet.getRange(CONFIG.HEADER_ROW + 1 + existingRowOffset, 1, 1, surveyRow.length).setValues([surveyRow]);
  }

  // ---- Questions + Options ----
  const qSheet = mustGetSheet_(CONFIG.QUESTIONS_SHEET_NAME);
  const qValues = qSheet.getDataRange().getValues();
  const qHeaders = qValues[CONFIG.HEADER_ROW - 1];
  const qIdx = colIndexes_(qHeaders, ['SurveyID', 'Order', 'QuestionID', 'Question', 'Type', 'Required', 'Options']);
  const qIdxDesignation = qHeaders.indexOf('Designation');
  const qIdxValidation = qHeaders.indexOf('Validation'); // optional - add this column to Questions yourself if you want validation rules to persist; silently skipped otherwise

  /** Builds a validation rule object from the payload's structured per-question fields, ready for encodeValidationRule_ (Utilities.gs). */
  function buildValidationRule_(q) {
    if (q.validationMobile) return { mobile: true };
    if (q.validationEmail) return { email: true };
    if (q.validationMin !== '' || q.validationMax !== '') return { min: q.validationMin, max: q.validationMax };
    return null;
  }

  const existingQuestionRows = {}; // QuestionID -> 1-indexed sheet row number
  qValues.forEach((r, i) => {
    if (i < CONFIG.HEADER_ROW) return;
    if (String(r[qIdx['SurveyID']]).trim() === surveyId && r[qIdx['QuestionID']]) {
      existingQuestionRows[String(r[qIdx['QuestionID']]).trim()] = i + 1;
    }
  });

  // Read once, rewrite once at the end (see the batched pass right after this
  // forEach) - the old code called writeOptionsForQuestion_ per choice-type
  // question, and THAT did its own full Options-sheet read plus one
  // deleteRow/appendRow per existing/new option - for a survey with several
  // choice questions this was a full sheet scan repeated per question, on
  // top of one Sheets API call per option. That's most of why saving a
  // survey with any dropdown/radio/checkbox questions was slow.
  const optionsSheet = mustGetSheet_(CONFIG.OPTIONS_SHEET_NAME);
  const optionsValues = optionsSheet.getDataRange().getValues();
  const optionsHeaders = optionsValues[0] || [];
  const idxOptGroup = optionsHeaders.indexOf('Group');
  const idxOptOption = optionsHeaders.indexOf('Option');
  const desiredOptionsByQuestionId = {}; // QuestionID -> [option, option, ...] - only set for choice-type questions touched this save
  const newQuestionRows = []; // batched appendRow replacement for brand-new questions - see the single setValues after this forEach
  const submittedIds = new Set();
  const usedIds = new Set(Object.keys(existingQuestionRows));
  let nextAutoIdNum = 1;
  function nextQuestionId_() {
    let id;
    do { id = 'Q' + nextAutoIdNum++; } while (usedIds.has(id));
    usedIds.add(id);
    return id;
  }

  payload.questions.forEach((q, i) => {
    let questionId = String(q.questionId || '').trim();
    const isExisting = questionId && existingQuestionRows.hasOwnProperty(questionId);

    if (isExisting && hasResponses) {
      // LOCKED: this survey already has responses - Question text/Type
      // stay exactly as they were; only update the fields that don't
      // affect the Responses sheet's already-built header row. Patches a
      // COPY of the row's CURRENT sheet values (qValues[rowNum-1], already
      // read above) and writes it back in ONE setValues() call instead of
      // one setValue() per changed field (2026-09-01 perf fix) - same
      // pattern the non-locked branch below already uses; this branch just
      // never got it since it only touches 3 of the row's fields rather
      // than rebuilding the whole row.
      const rowNum = existingQuestionRows[questionId];
      const lockedRow = qValues[rowNum - 1].slice();
      if (qIdxDesignation !== -1) lockedRow[qIdxDesignation] = q.designation || '';
      if (qIdxValidation !== -1) lockedRow[qIdxValidation] = encodeValidationRule_(buildValidationRule_(q));
      lockedRow[qIdx['Required']] = q.required ? 'TRUE' : 'FALSE';
      qSheet.getRange(rowNum, 1, 1, lockedRow.length).setValues([lockedRow]);
      queueOptionsForQuestion_(desiredOptionsByQuestionId, questionId, q.options, q.type);
      submittedIds.add(questionId);
      return;
    }

    if (!questionId) questionId = nextQuestionId_();
    submittedIds.add(questionId);

    const type = String(q.type || 'TEXT').toUpperCase();
    const groupKey = ['DROPDOWN', 'RADIO', 'CHECKBOX'].includes(type) ? questionId : '';
    if (groupKey) queueOptionsForQuestion_(desiredOptionsByQuestionId, questionId, q.options, type);

    const rowArray = new Array(qHeaders.length).fill('');
    rowArray[qIdx['SurveyID']] = surveyId;
    rowArray[qIdx['Order']] = i + 1;
    rowArray[qIdx['QuestionID']] = questionId;
    rowArray[qIdx['Question']] = q.question || '';
    rowArray[qIdx['Type']] = type;
    rowArray[qIdx['Required']] = q.required ? 'TRUE' : 'FALSE';
    rowArray[qIdx['Options']] = groupKey;
    if (qIdxDesignation !== -1) rowArray[qIdxDesignation] = q.designation || '';
    if (qIdxValidation !== -1) rowArray[qIdxValidation] = encodeValidationRule_(buildValidationRule_(q));

    if (isExisting) {
      qSheet.getRange(existingQuestionRows[questionId], 1, 1, rowArray.length).setValues([rowArray]);
    } else {
      // Batched below in one setValues call instead of one appendRow per
      // new question - safe because all of these are going to the end of
      // the sheet regardless of order relative to each other.
      newQuestionRows.push(rowArray);
    }
  });

  if (newQuestionRows.length > 0) {
    qSheet.getRange(qSheet.getLastRow() + 1, 1, newQuestionRows.length, qHeaders.length).setValues(newQuestionRows);
  }

  // One read + one rewrite for every choice question touched this save,
  // instead of one read + N row deletes/appends PER choice question (see
  // desiredOptionsByQuestionId's setup above). Rows belonging to questions
  // NOT touched this save (other surveys' questions, or this survey's own
  // non-choice questions) are carried over untouched.
  if (idxOptGroup !== -1 && idxOptOption !== -1 && Object.keys(desiredOptionsByQuestionId).length > 0) {
    const optWidth = optionsHeaders.length;
    const keptRows = optionsValues.slice(1).filter(r => !desiredOptionsByQuestionId.hasOwnProperty(String(r[idxOptGroup] || '').trim()));
    const newOptionRows = [];
    Object.keys(desiredOptionsByQuestionId).forEach(qid => {
      desiredOptionsByQuestionId[qid].forEach(opt => {
        const row = new Array(optWidth).fill('');
        row[idxOptGroup] = qid;
        row[idxOptOption] = opt;
        newOptionRows.push(row);
      });
    });
    const finalOptionRows = keptRows.concat(newOptionRows);

    const lastRow = optionsSheet.getLastRow();
    if (lastRow > 1) optionsSheet.getRange(2, 1, lastRow - 1, optWidth).clearContent();
    if (finalOptionRows.length > 0) {
      optionsSheet.getRange(2, 1, finalOptionRows.length, optWidth).setValues(finalOptionRows);
    }
  }

  // Remove question rows that were deleted in the builder - only when
  // this survey has NO responses yet (removing a question after
  // responses exist would misalign the Responses sheet's header row).
  // existingQuestionRows' row numbers were captured from qValues before any
  // of the edits above - still valid here without re-reading, since nothing
  // above changes any EXISTING row's number (edits are in-place via
  // setValues; new questions are appended past the end). Deleting from the
  // highest row number down means each delete can never shift the row
  // number of another deletion still pending earlier in this same list.
  if (!hasResponses) {
    Object.keys(existingQuestionRows)
      .filter(qid => !submittedIds.has(qid))
      .map(qid => existingQuestionRows[qid])
      .sort((a, b) => b - a)
      .forEach(rowNum => qSheet.deleteRow(rowNum));
  }

  clearAllCaches_(); // Utilities.gs - so the new/edited survey shows up immediately, not after up to 6 hours
  return { status: 'success', surveyId: surveyId, downgraded: downgraded };
}

/**
 * Records this question's desired final Options list (under a group named
 * after its own QuestionID) into the shared accumulator - the actual sheet
 * rewrite happens ONCE, after every question in the survey has been
 * processed (see the batched pass in saveSurveyFromBuilder). Each choice-
 * question gets its OWN dedicated group (never shared with another
 * question), so editing one question's options can never accidentally
 * affect a different question that happened to reuse the same group name.
 * No-op if the type isn't a choice type at all.
 */
function queueOptionsForQuestion_(desiredOptionsByQuestionId, questionId, optionsText, type) {
  if (!['DROPDOWN', 'RADIO', 'CHECKBOX'].includes(String(type || '').toUpperCase())) return;
  desiredOptionsByQuestionId[questionId] = String(optionsText || '').split('\n').map(s => s.trim()).filter(Boolean);
}

/**
 * ============================================================
 * EXAM BUILDER (2026-08-30) - same idea as the Survey Builder above, for
 * the Exams sheet (Markscode.gs). Same access gate (requireBuilderAccess_),
 * same "list / edit-or-create" shape, added as a second tab in Builder.html
 * rather than a separate app. Unlike Surveys, Exams have no per-row
 * ownership (no "Created By" column) and no response-safety lock (an
 * exam's restriction/eligibility columns are pure filters, not a schema
 * that already-collected marks depend on) - so any Survey Creator/Super
 * User can freely create or edit any exam.
 *
 * The 6 restriction dimensions (Schools/Blocks/Clusters/Classes/School
 * Categories/Subjects) each live as an "<Dimension> Allowed"/"<Dimension>
 * Restricted" column pair (buildRestrictionPair_, Markscode.gs) - real
 * multi-select pickers here, sourced from live data (buildExamPickerOptions_
 * below) instead of hand-typed semicolon lists, so nothing pickable here
 * can typo-mismatch what's actually in the Schools/Subjects sheets.
 */

/**
 * Live option lists for every Exam restriction picker - Schools/Blocks/
 * Clusters straight from the same location hierarchy the LocationPicker
 * itself uses (getLocationHierarchy_/getSchoolsData_, Utilities.gs), School
 * Categories from Schools' own hand-maintained Category columns (shown by
 * LABEL, stored by CODE - same convention examLocationEligible_ already
 * expects, see buildRestrictionPair_'s normalizeCode_ mapping), Classes
 * from the same district-wide list every other Classes picker in this
 * project uses (ALL_CLASS_OPTIONS_, Utilities.gs), and Subjects straight
 * off the Subjects sheet. Not cached - only called while the Exam Builder
 * editor is actually open, not on every page load.
 */
function buildExamPickerOptions_() {
  const tree = getLocationHierarchy_(); // Utilities.gs - Block -> Cluster -> [{name, code}]
  const blocks = Object.keys(tree).sort();
  // Each Cluster's own parent Block(s) - almost always exactly one, but
  // built as a set rather than assumed unique in case the same Cluster
  // name happens to appear under more than one Block - lets the client
  // filter the Clusters picker down to whatever's implied by the currently
  // checked Blocks (updateClustersRelevance_, Builder.html).
  const blocksByCluster = {};
  // Each school's own Block/Cluster (2026-08-31) - lets the client filter
  // the Schools picker down to whatever's implied by the currently checked
  // Blocks/Clusters/School Categories (updateSchoolsRelevance_, Builder.html),
  // same "narrow one picker by another's selections" idea as Subjects/Classes.
  const schoolsByCode = {};
  blocks.forEach(block => {
    Object.keys(tree[block]).forEach(cluster => {
      if (!blocksByCluster[cluster]) blocksByCluster[cluster] = new Set();
      blocksByCluster[cluster].add(block);
      tree[block][cluster].forEach(s => { if (s.code) schoolsByCode[s.code] = { name: s.name, block: block, cluster: cluster }; });
    });
  });
  const clusters = Object.keys(blocksByCluster).sort()
    .map(name => ({ name: name, blocks: Array.from(blocksByCluster[name]) }));

  const infoByCode = getSchoolsData_().infoByCode; // Utilities.gs
  const categoryLabelByCode = {};
  // Every Category code's own union of Classes across all schools that
  // hold it (Schools' own hand-maintained per-school Classes column,
  // getSchoolInfo_/getClassOptionsForSchool's same source) - lets the
  // client narrow the Subjects picker to plausible classes the moment a
  // School Category is picked, before any Class is explicitly checked at
  // all (see updateSubjectRelevance_, Builder.html).
  const classesByCategoryCode = {};
  Object.keys(infoByCode).forEach(code => {
    const info = infoByCode[code];
    if (info.categoryCode && !categoryLabelByCode[info.categoryCode]) {
      categoryLabelByCode[info.categoryCode] = info.categoryLabel || info.categoryCode;
    }
    if (info.categoryCode) {
      if (!classesByCategoryCode[info.categoryCode]) classesByCategoryCode[info.categoryCode] = new Set();
      (info.classes || []).forEach(c => classesByCategoryCode[info.categoryCode].add(c));
    }
  });
  // Alphabetical by LABEL, not by the raw code (2026-08-31) - the code is
  // only ever what's actually stored/matched (buildRestrictionPair_,
  // Markscode.gs); everywhere a human reads this list, the label is what
  // they see, so that's what should determine display order.
  const schoolCategories = Object.keys(categoryLabelByCode)
    .map(code => ({ code: code, label: categoryLabelByCode[code] }))
    .sort((a, b) => a.label.localeCompare(b.label));
  const classesByCategoryCodeObj = {};
  Object.keys(classesByCategoryCode).forEach(code => { classesByCategoryCodeObj[code] = Array.from(classesByCategoryCode[code]); });

  const schools = Object.keys(schoolsByCode).sort()
    .map(code => ({
      code: code,
      name: schoolsByCode[code].name,
      block: schoolsByCode[code].block,
      cluster: schoolsByCode[code].cluster,
      // categoryCode also doubles as the key into classesByCategoryCode
      // above when a specific school (not just a whole Category) is picked
      // as Allowed - see refreshSubjectsVisibility_, Builder.html, for why
      // that goes via Category rather than this school's own individual
      // Classes field.
      categoryCode: (infoByCode[code] && infoByCode[code].categoryCode) || ''
    }));

  const subjectsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MARKS_CONFIG.SUBJECTS_SHEET); // Markscode.gs
  let subjects = [];
  if (subjectsSheet) {
    const values = subjectsSheet.getDataRange().getValues();
    const headers = values[0] || [];
    const idxCode = headers.indexOf('Subject Code');
    const idxName = headers.indexOf('Subject Name');
    const idxClasses = headers.indexOf('Classes');
    if (idxCode !== -1 && idxName !== -1) {
      subjects = values.slice(1)
        .filter(r => r[idxCode] && String(r[idxName] || '').trim().toLowerCase() !== 'all') // a Subject literally named "All" isn't a real, selectable subject - excluded entirely, not just from one Class group
        .map(r => ({
          code: String(r[idxCode]).trim(),
          name: String(r[idxName] || '').trim(),
          // Which Classes this subject applies to (blank = every class) -
          // lets the client filter this picker down to plausible subjects
          // once Classes/School Categories are picked elsewhere on this
          // same exam, instead of showing all ~150+ subjects at once.
          classes: idxClasses !== -1 ? String(r[idxClasses] || '').split(';').map(s => s.trim()).filter(Boolean) : []
        }));
    }
  }

  return {
    blocks: blocks,
    clusters: clusters,
    schools: schools,
    classes: ALL_CLASS_OPTIONS_, // Utilities.gs
    schoolCategories: schoolCategories,
    classesByCategoryCode: classesByCategoryCodeObj,
    // Code -> readable label (e.g. "1" -> "Primary") - lets the client show
    // Category names instead of raw codes in the Schools "Narrowed to"
    // hint (a checked Category's stored VALUE is still its code, matching
    // buildRestrictionPair_; this is purely for display).
    categoryLabelByCode: categoryLabelByCode,
    subjects: subjects
  };
}

/** Lists every exam (active or not) for the Exam Builder's home screen. */
function getAllExamsForBuilder(email, emailToken, whatsappSessionToken) {
  requireBuilderAccess_(email, emailToken, whatsappSessionToken);

  const sheet = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET); // Markscode.gs
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Exam ID', 'Exam Name', 'Active']);
  const idxTitle = headers.indexOf('Title');

  return values.slice(1)
    .filter(r => r[idx['Exam ID']])
    .map(r => {
      const title = idxTitle !== -1 ? String(r[idxTitle] || '').trim() : '';
      return {
        examId: String(r[idx['Exam ID']]).trim(),
        name: title || String(r[idx['Exam Name']] || '').trim(),
        active: parseYesNo_(r[idx['Active']], false)
      };
    });
}

/** One dimension's { allowed, restricted } straight off the sheet row - see buildRestrictionPair_'s twin comment in Markscode.gs. Generic - used for both the Exam and the Data Collection (Survey) Builder. */
function readExamDimensionForEdit_(headers, row, dimName) {
  const idxAllowed = headers.indexOf(dimName + ' Allowed');
  const idxRestricted = headers.indexOf(dimName + ' Restricted');
  return {
    allowed: idxAllowed !== -1 ? parseRoleList_(row[idxAllowed]) : [],
    restricted: idxRestricted !== -1 ? parseRoleList_(row[idxRestricted]) : []
  };
}

/** Writes one dimension's Allowed/Restricted pair into `row` (in place) at whatever columns `headers` has for "<dimName> Allowed"/"<dimName> Restricted" - a no-op per column if that sheet doesn't have it yet, same optional-column convention as every other Builder field. Generic - shared by saveExamFromBuilder and saveSurveyFromBuilder. */
function writeDimensionColumns_(headers, row, dimName, allowedArr, restrictedArr) {
  const idxAllowed = headers.indexOf(dimName + ' Allowed');
  const idxRestricted = headers.indexOf(dimName + ' Restricted');
  if (idxAllowed !== -1) row[idxAllowed] = (allowedArr || []).join('; ');
  if (idxRestricted !== -1) row[idxRestricted] = (restrictedArr || []).join('; ');
}

/** Returns the full exam for editing, or a blank template + picker option lists if examId is empty (new exam). */
function getExamForEdit(email, emailToken, whatsappSessionToken, examId) {
  requireBuilderAccess_(email, emailToken, whatsappSessionToken);

  const base = Object.assign(
    {
      examId: '', examName: '', title: '', session: '', active: false, startDate: '', lastDate: '', designation: '',
      schoolsAllowed: [], schoolsRestricted: [], blocksAllowed: [], blocksRestricted: [],
      clustersAllowed: [], clustersRestricted: [], classesAllowed: [], classesRestricted: [],
      schoolCategoriesAllowed: [], schoolCategoriesRestricted: [], subjectsAllowed: [], subjectsRestricted: []
    },
    buildExamPickerOptions_(),
    { designationOptions: getStaffTypeDesignationOptions_() } // RegisterCode.gs - same vocabulary Survey Builder's own Designation picker uses
  );
  if (!examId) return base;

  const sheet = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Exam ID', 'Exam Name', 'Academic Session', 'Active']);
  const idxDesignation = headers.indexOf('Designation');
  const idxStartDate = headers.indexOf('Start Date');
  const idxLastDate = headers.indexOf('Last Date');
  const idxTitle = headers.indexOf('Title');

  const row = values.slice(1).find(r => String(r[idx['Exam ID']]).trim() === examId);
  if (!row) throw new Error('Exam "' + examId + '" not found.');

  const startDateRaw = idxStartDate !== -1 ? row[idxStartDate] : null;
  const startDate = startDateRaw ? new Date(startDateRaw) : null;
  const lastDateRaw = idxLastDate !== -1 ? row[idxLastDate] : null;
  const lastDate = lastDateRaw ? new Date(lastDateRaw) : null;

  const schools = readExamDimensionForEdit_(headers, row, 'Schools');
  const blocks = readExamDimensionForEdit_(headers, row, 'Blocks');
  const clusters = readExamDimensionForEdit_(headers, row, 'Clusters');
  const classes = readExamDimensionForEdit_(headers, row, 'Classes');
  const schoolCategories = readExamDimensionForEdit_(headers, row, 'School Categories');
  const subjects = readExamDimensionForEdit_(headers, row, 'Subjects');

  return Object.assign({}, base, {
    examId: examId,
    examName: String(row[idx['Exam Name']] || '').trim(),
    title: idxTitle !== -1 ? String(row[idxTitle] || '').trim() : '',
    session: String(row[idx['Academic Session']] || '').trim(),
    active: parseYesNo_(row[idx['Active']], false),
    startDate: startDate ? Utilities.formatDate(startDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    lastDate: lastDate ? Utilities.formatDate(lastDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    designation: idxDesignation !== -1 ? String(row[idxDesignation] || '').trim() : '',
    schoolsAllowed: schools.allowed, schoolsRestricted: schools.restricted,
    blocksAllowed: blocks.allowed, blocksRestricted: blocks.restricted,
    clustersAllowed: clusters.allowed, clustersRestricted: clusters.restricted,
    classesAllowed: classes.allowed, classesRestricted: classes.restricted,
    schoolCategoriesAllowed: schoolCategories.allowed, schoolCategoriesRestricted: schoolCategories.restricted,
    subjectsAllowed: subjects.allowed, subjectsRestricted: subjects.restricted
  });
}

/**
 * Creates or updates an exam. payload mirrors getExamForEdit's own shape
 * (examId, examName, title, session, active, lastDate, designation, plus
 * an *Allowed/*Restricted array pair per dimension). Exam ID can't be
 * changed once created (Builder.html disables the field when editing) -
 * Marks_Class1..12 rows are keyed by Exam ID, same immutability reasoning
 * as Survey ID once responses exist.
 *
 * Deliberately does NOT touch "Max Marks Default" (2026-08-31) - it's
 * informational only, never used for actual per-cell mark validation
 * (that comes from each subject's own Maximum Marks in the Subjects
 * sheet, see getActiveExams' own comment in Markscode.gs) and isn't shown
 * anywhere in Marks Collection either, so the Exam Builder no longer
 * collects it - whatever's already in that column (existing exams) or
 * blank (new ones) is left as-is; getActiveExams already treats a blank
 * cell there as 100 regardless.
 */
function saveExamFromBuilder(email, emailToken, whatsappSessionToken, payload) {
  requireBuilderAccess_(email, emailToken, whatsappSessionToken);

  const examId = String(payload.examId || '').trim();
  if (!examId) return { status: 'error', message: 'Exam ID is required.' };
  const examName = String(payload.examName || '').trim();
  if (!examName) return { status: 'error', message: 'Exam Name is required.' };

  const sheet = mustGetSheet_(MARKS_CONFIG.EXAMS_SHEET);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idx = colIndexes_(headers, ['Exam ID', 'Exam Name', 'Academic Session', 'Active']);
  const idxDesignation = headers.indexOf('Designation');
  const idxStartDate = headers.indexOf('Start Date');
  const idxLastDate = headers.indexOf('Last Date');
  const idxTitle = headers.indexOf('Title');
  // Created By/Creator's Name/Creator's Designation (2026-09-04) - optional
  // columns, all three auto-filled (nothing collected from the Builder
  // form for these), same "set only on creation, never overwritten on
  // later edits" convention as Survey Builder's own Created By/Creator's
  // Name/Creator's Designation (saveSurveyFromBuilder above) - all three
  // describe whoever ORIGINALLY created this Exam, not the most recent
  // editor. Creator's Name/Designation come from getResponderIdentitySummary_
  // (Utilities.gs), the same identity lookup used there and by Reports'
  // getReportFilters.
  const idxCreatedBy = headers.indexOf('Created By');
  const idxCreatorsName = headers.indexOf("Creator's Name");
  const idxCreatorsDesignation = headers.indexOf("Creator's Designation");

  const existingRowOffset = values.slice(1).findIndex(r => String(r[idx['Exam ID']]).trim() === examId);
  const isNewExam = existingRowOffset === -1;

  const row = new Array(headers.length).fill('');
  if (!isNewExam) values[1 + existingRowOffset].forEach((v, i) => { row[i] = v; });
  row[idx['Exam ID']] = examId;
  row[idx['Exam Name']] = examName;
  row[idx['Academic Session']] = payload.session || '';
  row[idx['Active']] = payload.active ? 'TRUE' : 'FALSE';
  if (idxDesignation !== -1) row[idxDesignation] = payload.designation || '';
  if (idxStartDate !== -1) row[idxStartDate] = payload.startDate ? new Date(payload.startDate) : '';
  if (idxLastDate !== -1) row[idxLastDate] = payload.lastDate ? new Date(payload.lastDate) : '';
  if (idxTitle !== -1) row[idxTitle] = payload.title || '';
  if (isNewExam) {
    if (idxCreatedBy !== -1) row[idxCreatedBy] = email;
    if (idxCreatorsName !== -1 || idxCreatorsDesignation !== -1) {
      const creatorIdentity = getResponderIdentitySummary_(email); // Utilities.gs - null if this email has no Responders row at all
      if (creatorIdentity) {
        if (idxCreatorsName !== -1) row[idxCreatorsName] = creatorIdentity.name || '';
        if (idxCreatorsDesignation !== -1) row[idxCreatorsDesignation] = creatorIdentity.designation || '';
      }
    }
  }

  writeDimensionColumns_(headers, row, 'Schools', payload.schoolsAllowed, payload.schoolsRestricted);
  writeDimensionColumns_(headers, row, 'Blocks', payload.blocksAllowed, payload.blocksRestricted);
  writeDimensionColumns_(headers, row, 'Clusters', payload.clustersAllowed, payload.clustersRestricted);
  writeDimensionColumns_(headers, row, 'Classes', payload.classesAllowed, payload.classesRestricted);
  writeDimensionColumns_(headers, row, 'School Categories', payload.schoolCategoriesAllowed, payload.schoolCategoriesRestricted);
  writeDimensionColumns_(headers, row, 'Subjects', payload.subjectsAllowed, payload.subjectsRestricted);

  if (isNewExam) {
    sheet.appendRow(row);
  } else {
    sheet.getRange(2 + existingRowOffset, 1, 1, row.length).setValues([row]);
  }

  clearMarksCaches_(); // Markscode.gs - so the new/edited exam shows up immediately, not after the 15-minute cache
  return { status: 'success', examId: examId };
}