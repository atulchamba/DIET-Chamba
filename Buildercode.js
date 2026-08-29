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

/** Verifies + checks Designation access - throws if either fails. Mirrors requireVerifiedScope_'s pattern (MarksCode.gs). */
function requireBuilderAccess_(email, emailToken, whatsappSessionToken) {
  if (!isEmailVerified_(email, emailToken)) {
    throw new Error('Please verify your Email ID first.');
  }
  if (!getVerifiedWhatsAppSession_(whatsappSessionToken)) {
    throw new Error('Please verify your WhatsApp number first.');
  }
  const roles = getRolesForEmail_(email);
  const lowerRoles = roles.map(r => r.toLowerCase());
  const allowed = BUILDER_CONFIG.ALLOWED_ROLES.some(d => lowerRoles.includes(d.toLowerCase()));
  if (!allowed) {
    throw new Error('The Survey Builder is only available to: ' + BUILDER_CONFIG.ALLOWED_ROLES.join(', ') + '.');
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
    return {
      surveyId: '', surveyName: '', title: '', instructions: '', designation: '', lastDate: '', active: false, locationHeading: '',
      designationLabel: '', rolesLabel: '', classesLabel: '', requireVerification: false,
      hasResponses: false, questions: [], designationOptions: getStaffTypeDesignationOptions_() // RegisterCode.gs
    };
  }

  const isSuperUser = roles.map(r => r.toLowerCase()).includes('super user');
  const createdBy = getCreatedByForSurvey_(surveyId);
  if (!canEditSurvey_(email, isSuperUser, createdBy)) {
    throw new Error('Only the Survey Creator who created this survey, or a Super User, can edit it.');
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

  const row = values.slice(CONFIG.HEADER_ROW).find(r => String(r[idx['SurveyID']]).trim() === surveyId);
  if (!row) throw new Error('Survey "' + surveyId + '" not found.');

  const lastDateRaw = row[idx['Last Date']];
  const lastDate = lastDateRaw ? new Date(lastDateRaw) : null;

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

  return {
    surveyId: surveyId,
    surveyName: String(row[idx['Survey Name']] || '').trim(),
    title: idxTitle !== -1 ? String(row[idxTitle] || '').trim() : '',
    instructions: idxInstructions !== -1 ? String(row[idxInstructions] || '').trim() : '',
    designation: idxDesignation !== -1 ? String(row[idxDesignation] || '').trim() : '',
    lastDate: lastDate ? Utilities.formatDate(lastDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    active: parseYesNo_(row[idx['Active']], false),
    locationHeading: idxLocationHeading !== -1 ? String(row[idxLocationHeading] || '').trim() : '',
    designationLabel: idxDesignationLabel !== -1 ? String(row[idxDesignationLabel] || '').trim() : '',
    rolesLabel: idxRolesLabel !== -1 ? String(row[idxRolesLabel] || '').trim() : '',
    classesLabel: idxClassesLabel !== -1 ? String(row[idxClassesLabel] || '').trim() : '',
    requireVerification: idxRequireVerification !== -1 ? parseYesNo_(row[idxRequireVerification], false) : false,
    hasResponses: checkSurveyHasResponses_(surveyId),
    questions: questions,
    // Checkbox choices for the survey-level "Who can access this survey"
    // field (Builder.html) - same Staff_Type-derived vocabulary the
    // "Finish Registering" Designation/Role dropdowns use, so anything
    // pickable here is guaranteed to match what a real Responders row can
    // actually hold - see getStaffTypeDesignationOptions_ (RegisterCode.gs).
    designationOptions: getStaffTypeDesignationOptions_()
  };
}

/**
 * Creates or updates a survey. payload:
 * {
 *   surveyId, surveyName, title, instructions, designation, lastDate, active,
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
  if (!surveyId) return { status: 'error', message: 'Survey ID is required.' };
  if (!/^[A-Za-z0-9_-]+$/.test(surveyId)) return { status: 'error', message: 'Survey ID can only contain letters, numbers, hyphens, and underscores - no spaces.' };
  const surveyName = String(payload.surveyName || '').trim();
  if (!surveyName) return { status: 'error', message: 'Survey Name is required.' };
  if (!payload.questions || payload.questions.length === 0) return { status: 'error', message: 'Add at least one question.' };

  const existingCreatedBy = getCreatedByForSurvey_(surveyId);
  if (existingCreatedBy && !canEditSurvey_(email, isSuperUser, existingCreatedBy)) {
    return { status: 'error', message: 'Only the Survey Creator who created this survey, or a Super User, can edit it.' };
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
      // affect the Responses sheet's already-built header row.
      const rowNum = existingQuestionRows[questionId];
      if (qIdxDesignation !== -1) qSheet.getRange(rowNum, qIdxDesignation + 1).setValue(q.designation || '');
      if (qIdxValidation !== -1) qSheet.getRange(rowNum, qIdxValidation + 1).setValue(encodeValidationRule_(buildValidationRule_(q)));
      qSheet.getRange(rowNum, qIdx['Required'] + 1).setValue(q.required ? 'TRUE' : 'FALSE');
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

  clearAllCaches(); // Utilities.gs - so the new/edited survey shows up immediately, not after up to 6 hours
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