/**
 * ============================================================
 * GENERIC SURVEY ENGINE (Code.gs)
 * ============================================================
 * Define surveys entirely in three sheets - no code changes needed to
 * launch a new survey. Email + WhatsApp verification are built into
 * every survey automatically. Access control is role-based: a person's
 * Role is set once in Responders, and each survey (and optionally each
 * question) declares which roles it's open to.
 *
 * SHEET 1: "Surveys"
 *   SurveyID | Survey Name | Active | Last Date | Instructions | Designation | Title | Spreadsheet ID | Spreadsheet Link
 *   - Active: TRUE/FALSE
 *   - Last Date: a real date (form closes the day after this date)
 *   - Instructions: optional free text shown on the intro screen (optional column)
 *   - Designation: optional column (was named "Audience") - semicolon-
 *     separated list of Designations/Roles allowed to respond (e.g.
 *     "Principal; HM").
 *     Blank/missing means the survey is open to anyone who verifies their
 *     email + WhatsApp, regardless of whether they have anything on file
 *     in Responders at all. Matched against the UNION of a responder's
 *     Responders.Designation (their formal job title) and Responders.Role
 *     (an additional duty assigned to them, e.g. covering surveys for
 *     their Principal) - either one is enough to pass this check.
 *   - Title: optional column - the public-facing heading shown at the top
 *     of the form and in the survey picker list. If blank, falls back to
 *     Survey Name. Keep Survey Name as your own short internal/admin label
 *     (used nowhere else in the app) and use Title for what responders
 *     actually see.
 *   - Spreadsheet ID / Spreadsheet Link: optional columns, both filled in
 *     AUTOMATICALLY the first time this survey receives a response (see
 *     RESPONSE_STORAGE_CONFIG / getOrCreateSurveyResponseSheet_) - don't
 *     fill these in yourself, and don't rely on them being present until
 *     that survey has at least one response. Points at that survey's own
 *     dedicated spreadsheet (filed into RESPONSE_STORAGE_CONFIG's Drive
 *     folder) rather than a tab inside this central spreadsheet - keeps
 *     this spreadsheet from accumulating unbounded rows as responses pile
 *     up over time. A survey that already had responses inside this
 *     central spreadsheet before this feature existed keeps using that
 *     tab instead - only a genuinely new survey gets its own spreadsheet.
 *
 * SHEET 2: "Questions"
 *   SurveyID | Order | QuestionID | Question | Type | Required | Options | Designation
 *   - Order: number, controls display order
 *   - QuestionID: short unique code within that survey (e.g. Q1, Q2) - also
 *     becomes the column header in that survey's Responses sheet
 *   - Type: TEXT | TEXTAREA | NUMBER | DATE | DROPDOWN | RADIO | CHECKBOX | PICTURE
 *     PICTURE lets the responder upload a photo (from camera or gallery on
 *     mobile). The uploaded image is saved to a Google Drive folder (owned
 *     by whoever the script runs as - see setup note below), and the
 *     response sheet stores a link to it, not the image itself.
 *   - Required: TRUE/FALSE
 *   - Options: for DROPDOWN/RADIO/CHECKBOX only - a group key looked up in
 *     the Options sheet (e.g. "YESNO", "GENDER"). Ignored for other types.
 *   - Designation: optional column (was named "Audience") - semicolon-
 *     separated list of Designations/Roles who should see/answer this
 *     specific question. Blank means every responder sees it (including one with
 *     nothing on file in Responders, on an open survey). Only matters within
 *     a survey the responder can already access; it narrows which
 *     questions they see, it does not grant extra access. Matched against
 *     the same Designation+Role union described above.
 *
 * SHEET 3: "Options"
 *   Group | Option
 *   e.g. YESNO | Yes
 *        YESNO | No
 *        GENDER | Male
 *        GENDER | Female
 *        GENDER | Other
 *   Recommended: also add a DESIGNATION group (Principal, HM, In-charge,
 *   BPO, Teacher, ...) as your canonical designation list, so
 *   Responders.Designation/Role and every Designation column draw from the
 *   same vocabulary. Not read by code - purely so you always copy-paste
 *   the same spelling.
 *
 * SHEET 4 (required - every survey uses Block/Cluster/School selection):
 *   Same Block / Cluster / School Name / School Code sheet used elsewhere.
 *
 * SHEET 5: "Responders" (your role roster - one row per person, used across
 * ALL surveys, not per-survey)
 *   Email | Designation | Role
 *   e.g. principal.chamba@example.com | Principal            |
 *        bpo.chamba@example.com       | BPO                  |
 *        multi.role@example.com       | Principal; HM        |
 *        covering.teacher@example.com | Teacher              | Principal
 *   - Designation: the person's formal job title(s) - semicolon-separated
 *     if they hold more than one (e.g. "Principal; HM").
 *   - Role: an ADDITIONAL duty assigned to them, on top of their
 *     Designation - e.g. a Teacher who's been asked to fill in surveys
 *     and enter marks on behalf of their Principal gets
 *     Designation=Teacher, Role=Principal. Also semicolon-separated if more
 *     than one. Either their Designation OR their Role is sufficient to
 *     pass any Designation-column check (Surveys, Questions, Exams) or
 *     Marks Collection role-tier check - a covering Teacher above is
 *     treated as a School Head for BOTH surveys and marks entry, without
 *     changing their actual Designation on file.
 *   A person's Designation+Role union is looked up by email whenever they
 *   verify, and checked for any overlap with each survey's (and each
 *   question's, and each exam's) Designation list.
 *   Extra columns you keep here for your own reference (School, UDISE
 *   Code, etc.) are ignored by the code - only "Email" and "Role" are read.
 *
 * USAGE:
 * - Web app URL with no parameters (.../exec) shows a list of active surveys.
 * - Web app URL with ?survey=SURVEYID (.../exec?survey=DD20261) opens that
 *   survey directly - this is the link you'd actually share with responders.
 *
 * SETUP:
 * 1. Extensions -> Apps Script. Paste this into Code.gs.
 * 2. File > New > HTML file named exactly "Index", paste in Index.html.
 * 3. Update CONFIG below to match your sheet/column names if different.
 * 4. Project Settings > Script Properties, add:
 *      MSG91_AUTHKEY            = your MSG91 auth key
 *      MSG91_INTEGRATED_NUMBER  = your WhatsApp Business number (country code, no +)
 * 5. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 6. Set this deployment's /exec URL as the "Inbound Messages" webhook in
 *    MSG91 dashboard > WhatsApp > Manage Number > Webhook settings.
 * 7. Add rows to Surveys/Questions/Options, share the ?survey=ID link.
 * 8. If any survey uses a PICTURE question, run uploadQuestionImage manually
 *    once from the editor's function dropdown (it will fail since it needs
 *    arguments, but that's fine) - this triggers the one-time consent screen
 *    for Drive access. Click Review permissions > Allow. Without this,
 *    picture uploads will silently fail until Drive access is authorized.
 * 9. OPTIONAL - Block-level email quota relief: add a sheet named
 *    "BlockMailRelays" with columns Block | Relay URL | Shared Secret. Each
 *    row routes that Block's OTP emails through a separate, tiny Apps
 *    Script project deployed under that Block's OWN Google account (see
 *    MailRelay.gs) instead of this central account - so each Block gets
 *    its own 100/day Gmail quota instead of all traffic sharing one. Only
 *    applies to responders resolvable via Responders (authorization-required
 *    surveys, and all of Marks Collection) - genuinely open surveys keep
 *    sending from this central account, since there's no roster to
 *    resolve a Block from before verification. No row for a Block, or a
 *    relay that's down, simply falls back to central sending - nothing
 *    breaks, you just don't get the quota benefit for that Block yet.
 *    Onboard Blocks one at a time by adding rows as each relay goes live.
 *
 * LIMITATIONS (by design, to stay generic):
 * - No repeating groups (e.g. "same set of questions for 5 schools") - each
 *   survey is a flat list of questions, one answer per question.
 * - Every survey shows every school in the chosen cluster - no "exclude the
 *   cluster's own head school" logic like the bespoke form had.
 * - A survey's Responses sheet header is fixed the first time it's created;
 *   if you edit that survey's questions afterward, rename/archive its old
 *   Responses sheet so a fresh one gets created with the updated columns.
 * - Uploaded pictures are saved, together with the survey's
 *   Responses_<SurveyID> spreadsheet, in a "<SurveyID>" folder inside
 *   RESPONSE_STORAGE_CONFIG's Drive folder, owned by whoever the script
 *   runs as ("Execute as: Me"), so only that account can see them by
 *   default. Share that folder in Drive manually if others need to view the
 *   images via the links stored in the Responses sheet.
 * - Role access is all-or-nothing per role: there's no per-person exception
 *   list (e.g. "every Principal except this one"). If you need that later,
 *   it would be a small additive extension - not built now to stay simple.
 */

// CONFIG (sheet/column names, OTP/cache settings) moved to Utilities.gs -
// it's shared by every app in this project, not survey-specific.

/** Serves either the survey picker (no ?survey=) or a specific survey form. */
function doGet(e) {
  const app = (e && e.parameter && e.parameter.app) ? String(e.parameter.app).trim() : '';

  if (app === 'builder') {
    const builderTemplate = HtmlService.createTemplateFromFile('Builder');
    builderTemplate.baseUrl = ScriptApp.getService().getUrl();
    builderTemplate.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    // Optional - carried through from the picker's own embedded Survey
    // Builder list (Index.html), so clicking a survey there goes straight
    // to its editor instead of landing on Builder's own home/list screen
    // first. Blank means "new survey" if surveyId itself is also blank -
    // see Builder.html.
    builderTemplate.surveyId = (e && e.parameter && e.parameter.survey) ? String(e.parameter.survey).trim() : '';
    return builderTemplate.evaluate()
      .setTitle('Exam/Form Creator')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (app === 'changeemail') {
    const token = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    const result = confirmEmailChange_(token); // Auth.gs
    // Same org header every survey/exam page shows (Index.html/MarksIndex.html/
    // Builder.html/Verify.html's .org-header/.org-name/.org-location), reproduced
    // inline here since this standalone confirmation page doesn't share their
    // <style> block - was previously just CONFIG.APP_TITLE ("Survey Forms").
    return HtmlService.createHtmlOutput(
      '<html><body style="font-family:sans-serif;max-width:480px;margin:60px auto;text-align:center;padding:0 20px;">' +
      '<div style="max-width:420px;margin:0 auto 18px;padding:4px 0 16px;border-bottom:3px solid #15803d;">' +
      '<div style="font-size:23px;font-weight:800;color:#14532d;letter-spacing:0.3px;line-height:1.35;">District Institute of Education and Training</div>' +
      '<div style="font-size:13px;font-weight:700;color:#4b5563;text-transform:uppercase;letter-spacing:2px;margin-top:6px;">Chamba &middot; Himachal Pradesh</div>' +
      '</div>' +
      '<p>' + escapeHtmlServer_(result.message) + '</p>' +
      '</body></html>'
    ).setTitle(CONFIG.APP_TITLE);
  }

  if (app === 'verify') {
    const verifyTemplate = HtmlService.createTemplateFromFile('Verify');
    verifyTemplate.baseUrl = ScriptApp.getService().getUrl();
    verifyTemplate.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    return verifyTemplate.evaluate()
      .setTitle('Verify Responses')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (app === 'reports') {
    const reportsTemplate = HtmlService.createTemplateFromFile('Reports');
    reportsTemplate.baseUrl = ScriptApp.getService().getUrl();
    reportsTemplate.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    return reportsTemplate.evaluate()
      .setTitle('Student Performance Reports')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 2026-09-14 - standalone test copy of the 'reports' branch above,
  // pointed at SchoolOverviewTest.html instead of Reports.html - see that
  // file's own header comment for why this exists (validating the new
  // GradeBandBySchool table with zero risk to the live Reports.html).
  if (app === 'schooloverviewtest') {
    const testTemplate = HtmlService.createTemplateFromFile('SchoolOverviewTest');
    testTemplate.baseUrl = ScriptApp.getService().getUrl();
    testTemplate.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    return testTemplate.evaluate()
      .setTitle('School Overview (Test)')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (app === 'marks') {
    const marksTemplate = HtmlService.createTemplateFromFile('MarksIndex');
    marksTemplate.baseUrl = ScriptApp.getService().getUrl();
    // Optional - carried through from the Index.html picker's Exam links
    // (?app=marks&exam=<examId>) so the responder doesn't have to pick the
    // same exam again after logging in; MarksIndex.html auto-selects it
    // once the exam list loads post-verification, see PRESELECTED_EXAM_ID.
    marksTemplate.examId = (e && e.parameter && e.parameter.exam) ? String(e.parameter.exam).trim() : '';
    // Optional - present when this page load came from tapping the link
    // in a WhatsApp instant-verify email (see doPost/verifyContinueToken
    // in Auth.gs). MarksIndex.html checks for this on load, same as
    // Index.html does.
    marksTemplate.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
    return marksTemplate.evaluate()
      .setTitle('Marks Collection')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const surveyId = (e && e.parameter && e.parameter.survey) ? String(e.parameter.survey).trim() : '';
  const template = HtmlService.createTemplateFromFile('Index');
  template.surveyId = surveyId;
  // Optional - present when this page load came from tapping the link in
  // a WhatsApp instant-verify email (see doPost/verifyContinueToken in
  // Auth.gs). Index.html checks for this on load and, if present, calls
  // verifyContinueToken() to skip straight past both OTP steps.
  template.continueToken = (e && e.parameter && e.parameter.continue) ? String(e.parameter.continue).trim() : '';
  // Relative hrefs resolve incorrectly inside Apps Script's rendering iframe,
  // so survey picker links are built client-side from this real /exec URL instead.
  template.baseUrl = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle(CONFIG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================
// SURVEY DEFINITIONS
// ============================================================

/**
 * Returns [{ surveyId, name, surveyName, title, lastDate }] for every Active
 * survey not yet past its Last Date - `name` is the merged Title-preferring
 * display value (unchanged, existing callers like TestLogin.html keep using
 * it); `surveyName`/`title` (2026-09-05) are the two RAW underlying values
 * kept separate too, for handleSurveyMenuTap_'s WhatsApp list rows (Auth.gs)
 * to show Survey Name as the row title and Title as its description. EXCEPT
 * "Finish Registering" (REGISTER_SURVEY_CONFIG,
 * RegisterCode.gs), which is deliberately excluded from this list even
 * though it's Active and open to everyone (it has to be, for a brand-new
 * self-registered person with no role yet to reach it at all). It's meant
 * to be reached ONLY via the specific link "register <email>" emails out
 * (?survey=Register&continue=<token>), never by browsing the picker -
 * showing up here would let an already-registered person stumble into it,
 * or a new person open it without the verified continue-token that link
 * carries, hitting the normal "message ConnectDIETChamba" prompt instead and getting
 * a confusing "verify your Email ID" error on submit.
 */
function listActiveSurveys() {
  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Survey Name', 'Active', 'Last Date']);
  const idxTitle = headers.indexOf('Title');
  const idxAudience = headers.indexOf('Authorised Responders'); // read here too (2026-08-31) so handleSurveyMenuTap_ (Auth.gs) can filter its "Submit Data" WhatsApp list off this single sheet read, instead of calling getSurveyDefinition/buildSurveyDefinition_ (a full separate Surveys-sheet read) once PER active survey just to get this one field

  const today = stripTime_(new Date());
  return values.slice(CONFIG.HEADER_ROW)
    .filter(r => r[idx['SurveyID']] && String(r[idx['SurveyID']]).trim() !== REGISTER_SURVEY_CONFIG.SURVEY_ID)
    .map(r => {
      const surveyName = String(r[idx['Survey Name']] || '').trim();
      const title = idxTitle !== -1 ? String(r[idxTitle] || '').trim() : '';
      return {
        surveyId: String(r[idx['SurveyID']]).trim(),
        name: title || surveyName, // Title shown to responders; falls back to Survey Name if blank
        surveyName: surveyName, // raw Survey Name, kept separate (2026-09-05, handleSurveyMenuTap_'s WhatsApp list row title) alongside the merged `name` above
        title: title,
        active: parseYesNo_(r[idx['Active']], false), // accepts TRUE/Yes (case-insensitive); blank/FALSE/No = not active
        lastDate: r[idx['Last Date']] ? new Date(r[idx['Last Date']]) : null,
        audienceRoles: idxAudience !== -1 ? parseRoleList_(r[idxAudience]) : []
      };
    })
    .filter(s => s.active && (!s.lastDate || stripTime_(s.lastDate) >= today))
    .map(s => ({ surveyId: s.surveyId, name: s.name, surveyName: s.surveyName, title: s.title, lastDate: s.lastDate ? formatDate_(s.lastDate) : '', audienceRoles: s.audienceRoles }));
}

/**
 * Returns the full definition needed to render a survey:
 * { found, active, name, instructions, lastDateText, closed, questions,
 *   locationHierarchy, audienceRoles }
 * questions: [{ questionId, order, question, type, required, options: [...], audience: [...] }]
 * Every survey always includes Block/Cluster/School selection.
 * audienceRoles / question.audience: [] means open to everyone.
 */
function getSurveyDefinition(surveyId) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'survey_def_' + surveyId;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = buildSurveyDefinition_(surveyId);
  try { cache.put(cacheKey, JSON.stringify(result), CONFIG.CACHE_SECONDS); } catch (e) {}
  return result;
}

function buildSurveyDefinition_(surveyId) {
  const surveySheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = surveySheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Survey Name', 'Active', 'Last Date']);
  const idxInstructions = headers.indexOf('Instructions');
  const idxAudience = headers.indexOf('Authorised Responders'); // was "Designation" (itself renamed from "Audience" earlier) - 2026-08-29
  const idxTitle = headers.indexOf('Title');
  // 2026-08-29: these four were Yes/No toggles ("Show Location"/"Show
  // Designation"/"Show Roles"/"Show Classes") - renamed, and the cell
  // value is now the label/heading text itself (blank/missing = off, any
  // other text = on AND is what's shown to responders during survey data
  // entry - e.g. "Location Heading" replaces the hardcoded "Location" <h2>,
  // "Designation" replaces the hardcoded "Designation *" field label).
  // Optional columns - add them to Surveys yourself to enable each one.
  // Rendered in Index.html just after the Location block (if shown), each
  // collecting its OWN dedicated response column (Selected Designation/
  // Role/Classes - see getOrCreateResponseTabInSpreadsheet_) - deliberately
  // separate from the "Responder's Designation"/"Responder's Role" columns
  // every response already has, which reflect the RESPONDER'S OWN real
  // identity and are never user-editable; these three are an ordinary
  // answer the responder picks, same as any other survey question, just
  // rendered outside the normal Questions loop the way Location already is.
  const idxLocationHeading = headers.indexOf('Block\\Cluster\\School'); // was "Location Heading" (itself renamed from "Show Location") - 2026-08-29
  const idxDesignationLabel = headers.indexOf('Designation');
  const idxRolesLabel = headers.indexOf('Assigned Roles');
  const idxClassesLabel = headers.indexOf('Assigned Classes');
  const idxRequireVerification = headers.indexOf('Require Verification'); // optional column - Yes/No, blank/missing = No. Set via the Survey Builder's "Require senior verification" checkbox.
  // Where this data collection is being COLLECTED - Blocks/Clusters/
  // Schools/School Categories/Classes, each an optional Allowed/Restricted
  // column pair (Data Collection Builder, Buildercode.gs) - same shape and
  // parsing as Exams' own 5 location dimensions (getActiveExams,
  // Markscode.gs; buildRestrictionPair_ is generic, shared here as-is).
  // Enforced in submitSurveyResponse via checkSurveyRestrictions_ below,
  // mirroring examLocationEligible_.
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

  const row = values.slice(CONFIG.HEADER_ROW).find(r => String(r[idx['SurveyID']]).trim() === surveyId);
  if (!row) return { found: false };

  const surveyName = String(row[idx['Survey Name']] || '').trim();
  const title = idxTitle !== -1 ? String(row[idxTitle] || '').trim() : '';
  const active = parseYesNo_(row[idx['Active']], false);
  const lastDate = row[idx['Last Date']] ? new Date(row[idx['Last Date']]) : null;
  const closed = !active || (lastDate && stripTime_(lastDate) < stripTime_(new Date()));
  const instructions = idxInstructions !== -1 ? String(row[idxInstructions] || '').trim() : '';
  const audienceRoles = idxAudience !== -1 ? parseRoleList_(row[idxAudience]) : [];
  const locationHeading = idxLocationHeading !== -1 ? String(row[idxLocationHeading] || '').trim() : '';
  const designationLabel = idxDesignationLabel !== -1 ? String(row[idxDesignationLabel] || '').trim() : '';
  const rolesLabel = idxRolesLabel !== -1 ? String(row[idxRolesLabel] || '').trim() : '';
  const classesLabel = idxClassesLabel !== -1 ? String(row[idxClassesLabel] || '').trim() : '';
  const showLocation = !!locationHeading;
  const showDesignation = !!designationLabel;
  const showRoles = !!rolesLabel;
  const showClasses = !!classesLabel;
  const requireVerification = idxRequireVerification !== -1 ? parseYesNo_(row[idxRequireVerification], false) : false;

  const schoolCategoriesRestriction = buildRestrictionPair_(
    idxSchoolCategoriesAllowed !== -1 ? parseRoleList_(row[idxSchoolCategoriesAllowed]) : [],
    idxSchoolCategoriesRestricted !== -1 ? parseRoleList_(row[idxSchoolCategoriesRestricted]) : [],
    normalizeCode_);
  // School Code -> School_Category_Code, for whichever school the
  // responder ends up picking in Location (readLocation's schoolCode -
  // LocationPicker.html) - lets updateSurveyRestrictionGate_ (Index.html)
  // check the restriction above reactively against ANY school in the
  // district, not just the responder's own (identity.categoryCode already
  // covers that, for the earlier identity-only denyIfOutOfScope_ check).
  // Only built when this survey actually HAS a School Categories
  // restriction (2026-08-31 perf fix) - getSchoolsData_() itself is
  // cached, but iterating every school into a fresh map on every single
  // buildSurveyDefinition_ call added real latency to handleSurveyMenuTap_
  // (Auth.gs), which calls this once PER active survey to build the
  // "Submit Data" WhatsApp list - paid on every one of them regardless of
  // whether that survey even used this dimension.
  const schoolCategoryByCode = (schoolCategoriesRestriction.included.length || schoolCategoriesRestriction.excluded.length)
    ? (function () {
        const infoByCode = getSchoolsData_().infoByCode; // Utilities.gs
        const map = {};
        Object.keys(infoByCode).forEach(code => { map[code] = infoByCode[code].categoryCode || ''; });
        return map;
      })()
    : {};

  return {
    found: true,
    active: active,
    closed: closed,
    name: title || surveyName, // Title shown at the top of the form; falls back to Survey Name if blank
    instructions: instructions,
    lastDateText: lastDate ? formatDate_(lastDate) : '',
    audienceRoles: audienceRoles,
    showLocation: showLocation,
    showDesignation: showDesignation,
    showRoles: showRoles,
    showClasses: showClasses,
    // The actual label/heading text (blank when the corresponding showX is
    // false) - Index.html/LocationPicker.html use these in place of the
    // old hardcoded "Location"/"Designation *"/"Role *"/"Classes *" text.
    locationHeading: locationHeading,
    designationLabel: designationLabel,
    rolesLabel: rolesLabel,
    classesLabel: classesLabel,
    // District-wide fallback option lists for the three toggles above -
    // used as-is when Show Location is off (no School to narrow by yet);
    // narrowed client-side per the currently-selected School via the
    // existing public getSelectorDesignationOptionsForSchool/
    // getSelectorRoleOptionsForSchool/getClassOptionsForSchool endpoints
    // (RegisterCode.gs) whenever Show Location is ALSO on, same
    // re-narrow-on-change wiring "Finish Registering" already has, just
    // generalized to any survey instead of being Register-specific.
    // Designation and Role are separate lists (2026-08-29) - Role also
    // includes "Cluster Head"/"BPO" when a school has those flags set,
    // Designation never does (those are roles, not posts, per DIET
    // Chamba's own clarification).
    designationOptions: showDesignation ? getAllSchoolDesignationOptions_() : [], // RegisterCode.gs - Schools-sheet-derived, consistent with the per-school narrowed list
    roleOptions: showRoles ? getAllSchoolRoleOptions_() : [], // RegisterCode.gs
    classOptions: showClasses ? ALL_CLASS_OPTIONS_ : [], // Utilities.gs
    requireVerification: requireVerification,
    locationHierarchy: getLocationHierarchy_(),
    questions: readQuestions_(surveyId),
    // Where this data collection is being collected - see the comment
    // above idxSchoolsAllowed. buildRestrictionPair_/normalizeCode_ are
    // defined in Markscode.gs but generic (used as-is for Exams too) -
    // Apps Script shares one global namespace across every .gs file, so
    // no import needed. Enforced by checkSurveyRestrictions_ below.
    schools: buildRestrictionPair_(
      idxSchoolsAllowed !== -1 ? parseRoleList_(row[idxSchoolsAllowed]) : [],
      idxSchoolsRestricted !== -1 ? parseRoleList_(row[idxSchoolsRestricted]) : [],
      normalizeCode_),
    blocks: buildRestrictionPair_(
      idxBlocksAllowed !== -1 ? parseRoleList_(row[idxBlocksAllowed]) : [],
      idxBlocksRestricted !== -1 ? parseRoleList_(row[idxBlocksRestricted]) : []),
    clusters: buildRestrictionPair_(
      idxClustersAllowed !== -1 ? parseRoleList_(row[idxClustersAllowed]) : [],
      idxClustersRestricted !== -1 ? parseRoleList_(row[idxClustersRestricted]) : []),
    classes: buildRestrictionPair_(
      idxClassesAllowed !== -1 ? parseRoleList_(row[idxClassesAllowed]) : [],
      idxClassesRestricted !== -1 ? parseRoleList_(row[idxClassesRestricted]) : []),
    schoolCategories: schoolCategoriesRestriction,
    schoolCategoryByCode: schoolCategoryByCode
  };
}

/**
 * true if this data collection is even being collected at this
 * responder's location/classes at all, per def.schools/blocks/clusters/
 * schoolCategories/classes (buildSurveyDefinition_ above) - mirrors
 * examLocationEligible_ (Markscode.gs) exactly, just resolving WHICH
 * school/class to check differently: Marks Collection always has a
 * currently-SELECTED school (a dropdown, checked at grid-load time), but a
 * data collection form has no such step, so this resolves it from
 * whichever of these is available:
 *   1. The self-reported Location this submission actually carries (`loc` -
 *      only present when this survey's own "Show Location" is on and the
 *      responder picked one) - the same value the response row itself
 *      gets stored against, so checking against anything else would be
 *      incoherent.
 *   2. Otherwise, the responder's own registered school(s) on file
 *      (scope.schoolAssignments, getRoleScope_/Markscode.gs) - passes if
 *      ANY one of them qualifies (a multi-school Teacher only needs one
 *      eligible school to legitimately submit).
 * A responder with neither (no self-reported Location AND no registered
 * School Code at all - a genuine district-wide post: Super User, BEEO,
 * BPO, DIET staff, etc.) has nothing to check location against, so these
 * restrictions can't apply to them - same "district-wide by default"
 * carve-out canView_ (Markscode.gs) already uses for an ordinary Viewer
 * with no School Code/Block on file.
 *
 * Classes is checked as an OVERLAP, not a single-value match (a response
 * can legitimately span several classes) - against `selectedClasses` (this
 * survey's own "Show Classes" answer) if given, else whichever school's
 * Assigned Classes is being checked. No classes to check on either side
 * means nothing to check the restriction against - open, same "no data on
 * file = no restriction" convention subjectMatchesAssigned_ already uses.
 */
function checkSurveyRestrictions_(def, scope, loc, selectedClasses) {
  const dims = ['schools', 'blocks', 'clusters', 'schoolCategories', 'classes'];
  const noRestrictions = dims.every(d => def[d].included.length === 0 && def[d].excluded.length === 0);
  if (noRestrictions) return { ok: true, message: '' };

  let candidates;
  if (loc && loc.school) {
    candidates = [{ schoolCode: loc.school, assignedClasses: null }];
  } else if (scope && scope.schoolAssignments && scope.schoolAssignments.length) {
    candidates = scope.schoolAssignments;
  } else {
    return { ok: true, message: '' }; // no location info at all - district-wide, nothing to restrict against
  }

  let lastMessage = '';
  const anyPasses = candidates.some(c => {
    const result = checkSurveyLocationOne_(def, c.schoolCode, (selectedClasses && selectedClasses.length) ? selectedClasses : c.assignedClasses);
    if (!result.ok) lastMessage = result.message;
    return result.ok;
  });
  return anyPasses ? { ok: true, message: '' } : { ok: false, message: lastMessage };
}

/** One candidate school's full check against all 5 dimensions - see checkSurveyRestrictions_ above. checkExamRestriction_/getSchoolMeta_ (Markscode.gs) and getSchoolCategoryCode_ (RegisterCode.gs) are generic, reused as-is. */
function checkSurveyLocationOne_(def, schoolCode, classesToCheck) {
  const meta = getSchoolMeta_(schoolCode); // Markscode.gs

  let msg = checkExamRestriction_(def.blocks, meta.block,
    'This data collection is not being collected in Block: ' + meta.block + '.',
    'This data collection is only being collected in Block(s): ' + def.blocks.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  msg = checkExamRestriction_(def.clusters, meta.cluster,
    'This data collection is not being collected in Cluster: ' + meta.cluster + '.',
    'This data collection is only being collected in Cluster(s): ' + def.clusters.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  msg = checkExamRestriction_(def.schools, normalizeCode_(schoolCode),
    'This data collection is not being collected at this school.',
    'This data collection is only being collected at specific schools - not this one.');
  if (msg) return { ok: false, message: msg };

  const categoryCode = getSchoolCategoryCode_(schoolCode); // RegisterCode.gs
  msg = checkExamRestriction_(def.schoolCategories, categoryCode,
    'This data collection is not being collected at this School Category.',
    'This data collection is only being collected at School Categories: ' + def.schoolCategories.included.join(', ') + '.');
  if (msg) return { ok: false, message: msg };

  if (def.classes.included.length || def.classes.excluded.length) {
    const list = (classesToCheck || []).map(c => String(c).trim()).filter(Boolean);
    if (list.length) {
      const anyClassOk = list.some(c => !checkExamRestriction_(def.classes, c, 'x', 'x')); // non-null labels - only the null/non-null distinction matters here
      if (!anyClassOk) {
        return { ok: false, message: 'This data collection is only being collected for Class(es): ' + def.classes.included.join(', ') + '.' };
      }
    }
  }

  return { ok: true, message: '' };
}

function readQuestions_(surveyId) {
  const sheet = mustGetSheet_(CONFIG.QUESTIONS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['SurveyID', 'Order', 'QuestionID', 'Question', 'Type', 'Required', 'Options']);
  const idxAudience = headers.indexOf('Designation'); // was "Audience"
  const idxValidation = headers.indexOf('Validation'); // optional - blank/missing column = no extra validation on any question

  const optionsMap = readOptionsMap_();

  return values.slice(CONFIG.HEADER_ROW)
    .filter(r => String(r[idx['SurveyID']]).trim() === surveyId && r[idx['QuestionID']])
    .map(r => {
      const type = String(r[idx['Type']] || 'TEXT').trim().toUpperCase();
      const groupKey = String(r[idx['Options']] || '').trim();
      return {
        questionId: String(r[idx['QuestionID']]).trim(),
        order: Number(r[idx['Order']]) || 0,
        question: String(r[idx['Question']] || '').trim(),
        type: type,
        required: parseBool_(r[idx['Required']]),
        options: ['DROPDOWN', 'RADIO', 'CHECKBOX'].includes(type) ? (optionsMap[groupKey] || []) : [],
        audience: idxAudience !== -1 ? parseRoleList_(r[idxAudience]) : [],
        validation: idxValidation !== -1 ? parseValidationRule_(r[idxValidation]) : null
      };
    })
    .sort((a, b) => a.order - b.order);
}

function readOptionsMap_() {
  const sheet = mustGetSheet_(CONFIG.OPTIONS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idx = colIndexes_(headers, ['Group', 'Option']);

  const map = {};
  values.slice(CONFIG.HEADER_ROW).forEach(r => {
    const group = String(r[idx['Group']] || '').trim();
    const option = String(r[idx['Option']] || '').trim();
    if (!group || !option) return;
    if (!map[group]) map[group] = [];
    map[group].push(option);
  });
  return map;
}

// getLocationHierarchy_() (Block/Cluster/School tree) moved to
// Utilities.gs - shared with Marks Collection, not survey-specific.

/**
 * Once a responder's Email is verified, resolves their home School(s)
 * directly from the SAME Responders row(s) Marks Collection already uses
 * (getRoleScope_/getSchoolMeta_, both in MarksCode.gs - reused here
 * as-is, not duplicated), instead of making them manually pick their
 * Block/Cluster/School from the full district tree every time they fill
 * in a survey. Three outcomes:
 *   - Exactly one School Code on file -> 'auto': that location is used
 *     silently, nothing shown to pick.
 *   - More than one (a multi-school Teacher/Principal) -> 'pick': a
 *     single dropdown narrowed to ONLY their own schools, not the whole
 *     district.
 *   - None on file (or no Responders row for this email at all) ->
 *     'manual': falls back to the full district-wide Block/Cluster/
 *     School cascade, since there's no identity to auto-derive from.
 *
 * Each returned school option also carries this responder's OWN
 * designation/role/classes at that school (straight off their
 * schoolAssignments row) - LocationPicker.html forwards these to
 * Index.html so the general-purpose "Show Designation"/"Show Roles"/
 * "Show Classes" selectors (renderSelectorsBlock_) can default to the
 * responder's real identity for whichever school ends up selected,
 * instead of a second, separate identity-only display next to them -
 * one dropdown per field, still fully editable, not a locked value.
 *
 * 'manual' mode (no School Code on file at all - e.g. a district-wide
 * Super User/Deputy Director) has no per-school row to hang a
 * designation/role off, so it instead carries a school-independent
 * `identity` built from scope.designations/assignedRoles directly (the
 * SAME union getRoleScope_ already computes for permission checks - just
 * its first value each, matching the "one dropdown" shape everywhere
 * else). Index.html applies this once, directly, since there's no School
 * selection event to hang the usual per-school narrowing off for these
 * roles - see applyScopeIdentityDefault_.
 */
function getResponderHomeLocation(email, emailToken) {
  if (!isEmailVerified_(email, emailToken)) {
    throw new Error('Please verify your Email ID first.');
  }
  const scope = getRoleScope_(email); // from MarksCode.gs - same Responders row lookup Marks Collection already relies on
  const assignments = scope ? scope.schoolAssignments : [];
  if (assignments.length === 0) {
    const identity = scope ? { designation: (scope.designations || [])[0] || '', role: (scope.assignedRoles || [])[0] || '' } : {};
    return { mode: 'manual', identity: identity };
  }

  const options = assignments
    .map(a => {
      const meta = getSchoolMeta_(a.schoolCode); // from MarksCode.gs - shared Block/Cluster/School Name lookup
      return meta.name ? {
        code: a.schoolCode, name: meta.name, block: meta.block, cluster: meta.cluster,
        designation: a.designation, role: a.role, classes: a.assignedClasses
      } : null;
    })
    .filter(Boolean);

  if (options.length === 0) return { mode: 'manual' };
  if (options.length === 1) return { mode: 'auto', location: options[0] };
  return { mode: 'pick', options: options };
}

// ============================================================
// PICTURE QUESTION UPLOADS (Google Drive)
// ============================================================

/**
 * Called from the client for each PICTURE-type answer. Saves the image into
 * this survey's own Drive folder (getSurveyDataFolder_ - the same folder its
 * Responses_<SurveyID> spreadsheet lives in), named by buildPhotoFileName_,
 * and returns its URL, which is what actually gets stored in the response
 * row (not the image data itself). `location` is the School picked on the
 * form ({ schoolCode, schoolName }) and `questionId` the PICTURE question
 * being answered - both used only for the file name.
 */
function uploadQuestionImage(base64Data, mimeType, filename, surveyId, email, emailToken, whatsappSessionToken, location, questionId) {
  try {
    // Same verification submitSurveyResponse requires - without it anyone
    // could write files into the deploying account's Drive.
    if (!isEmailVerified_(email, emailToken) || !getVerifiedWhatsAppSession_(whatsappSessionToken, email)) {
      return { status: 'error', message: 'Please verify your Email ID and WhatsApp number before uploading.' };
    }
    if (!base64Data) return { status: 'error', message: 'No image data received.' };
    // surveyId becomes a Drive folder name below - only ever a real survey's.
    const def = surveyId ? getSurveyDefinition(surveyId) : null;
    if (!def || !def.found) return { status: 'error', message: 'Data collection not found.' };
    // "Q<n>" = the question's position in the survey (questions are sorted
    // by Order), not its QuestionID - auto-assigned IDs stop matching the
    // on-form order once questions are reordered or deleted.
    const qIndex = def.questions.findIndex(q => q.questionId === String(questionId || '').trim());
    const questionLabel = qIndex === -1 ? '' : 'Q' + (qIndex + 1);

    const sizeBytes = Math.ceil(base64Data.length * 3 / 4); // rough base64 -> bytes estimate
    if (sizeBytes > CONFIG.PHOTO_UPLOAD.MAX_FILE_SIZE_BYTES) {
      return { status: 'error', message: 'Image is too large (max ' + Math.round(CONFIG.PHOTO_UPLOAD.MAX_FILE_SIZE_BYTES / (1024 * 1024)) + ' MB).' };
    }

    const folder = getSurveyDataFolder_(surveyId);
    const decoded = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(decoded, mimeType || 'image/jpeg', buildPhotoFileName_(email, location, filename, mimeType, questionLabel));
    const file = folder.createFile(blob);

    return { status: 'success', url: file.getUrl() };
  } catch (e) {
    Logger.log('uploadQuestionImage error: ' + e.message);
    return { status: 'error', message: 'Could not upload image: ' + e.message };
  }
}

/**
 * "<Timestamp>-<School Code>-<School Name>-<Responder Name>-<Q#>.<ext>", e.g.
 * "20260927_104512-2011302101-GCPS SEI KOTHI-Sanjeev Gupta-Q3.jpg". The
 * School is the one picked on the form; if the survey has no location
 * picker (or none was picked), the responder's own School from Responders
 * (getResponderIdentitySummary_, Utilities.js). Q# keeps two photos from
 * the same submission (same timestamp) apart. Missing pieces are left out
 * rather than leaving empty "--" gaps.
 */
function buildPhotoFileName_(email, location, originalName, mimeType, questionLabel) {
  const clean = s => String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  const identity = getResponderIdentitySummary_(email); // null if no Responders row
  const loc = location || {};
  const picked = clean(loc.schoolCode);
  const schoolCode = picked || clean(identity && identity.schoolCode);
  const schoolName = picked ? clean(loc.schoolName) : clean(identity && identity.schoolName);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyyMMdd_HHmmss');
  const extMatch = String(originalName || '').match(/\.([A-Za-z0-9]{1,5})$/);
  const mimeExt = String(mimeType || '').split('/')[1];
  const ext = (extMatch ? extMatch[1] : (mimeExt && /^[a-z0-9]{1,5}$/i.test(mimeExt) ? mimeExt : 'jpg')).toLowerCase();
  return [stamp, schoolCode, schoolName, clean(identity && identity.name), clean(questionLabel)].filter(Boolean).join('-') + '.' + ext;
}

/**
 * This survey's own folder, "<SurveyID>", inside RESPONSE_STORAGE_CONFIG's
 * Drive folder - holds both its Responses_<SurveyID> spreadsheet
 * (createExternalResponseSpreadsheet_) and every uploaded photo
 * (uploadQuestionImage). Created on first use. Find-or-create runs under the
 * script lock so two simultaneous first uploads can't make two same-named
 * folders - but only takes the lock when the caller doesn't already hold it
 * (the response-spreadsheet path does), since releasing it here would end
 * the caller's lock early.
 */
function getSurveyDataFolder_(surveyId) {
  const parent = getResponseStorageFolder_();
  const lock = LockService.getScriptLock();
  const takeLock = !lock.hasLock();
  if (takeLock) lock.waitLock(15000);
  try {
    const iter = parent.getFoldersByName(surveyId);
    return iter.hasNext() ? iter.next() : parent.createFolder(surveyId);
  } finally {
    if (takeLock) lock.releaseLock();
  }
}

// ============================================================
// AUTHENTICATION (Email OTP, WhatsApp OTP, remember-device, rate
// limiting, mail relay routing) - moved to Auth.gs so it can be swapped
// out later without touching survey/response logic in this file. See
// Auth.gs's header comment for the full list of what moved and why.
// ============================================================

// getEmailRoleMap_/getRolesForEmail_/matchesRole_/parseRoleList_ (role
// ROSTER + AUTHORIZATION) moved to Utilities.gs - shared with Marks
// Collection, not survey-specific.

// ============================================================
// SUBMISSION
// ============================================================

/**
 * payload = {
 *   surveyId,
 *   responder: { email, emailVerifyToken, mobile, whatsappSessionToken, actingAsRole },
 *   location: { block, cluster, school, schoolCode } (only if the survey uses a location question),
 *   answers: { questionId: value, ... }  // CHECKBOX values are semicolon-joined strings
 * }
 *
 * actingAsRole (optional): which SINGLE Designation/Role (from
 * verification's returned `roles` array) this submission is being made
 * as. Required from the client whenever a responder holds more than one
 * role AND the survey has role-specific content (differing
 * Surveys.Designation/Questions.Designation per role) - otherwise there's
 * no single answer for "which questions should they see", since their
 * roles could gate different question sets. Letting them submit once per
 * role (rather than one merged submission answering everything at once)
 * is what makes hasAlreadyResponded_'s per-role duplicate check
 * meaningful - see there for how a second role's submission is NOT
 * treated as a duplicate of the first. Omit when the responder only has
 * one role on file, or the survey has no role-specific Designation
 * columns to disambiguate between.
 */
function submitSurveyResponse(payload) {
  if (!payload || !payload.surveyId || !payload.responder) {
    return { status: 'error', message: 'Missing data collection or responder details.' };
  }

  // Cached (getSurveyDefinition, not the raw buildSurveyDefinition_) - this
  // was reading Surveys/Questions/Options fresh on every single submission
  // before, which is most of why submitting felt slow. Safe to cache here:
  // saveSurveyFromBuilder already calls clearAllCaches() on every edit, so
  // this can never serve a definition older than the survey's last edit.
  const def = getSurveyDefinition(payload.surveyId);
  if (!def.found) return { status: 'error', message: 'Data collection not found.' };
  if (def.closed) return { status: 'error', message: 'This data collection is no longer accepting responses.' };

  if (!isEmailVerified_(payload.responder.email, payload.responder.emailVerifyToken)) {
    return { status: 'error', message: 'Please verify your Email ID before submitting.' };
  }
  const whatsappSession = getVerifiedWhatsAppSession_(payload.responder.whatsappSessionToken, payload.responder.email);
  if (!whatsappSession) {
    return { status: 'error', message: 'Please verify your WhatsApp number before submitting.' };
  }

  const email = payload.responder.email;
  const whatsapp = '+' + whatsappSession.phone;
  const allRoles = getRolesForEmail_(email);

  // "Edit My Profile" (2026-08-30) - a returning responder re-submitting
  // "Finish Registering" to correct their own already-approved details
  // (handleEditProfileTap_, Auth.gs), not a first-time registration. Trust
  // anchor is the SAME wa_continue_ cache entry doPost already set
  // server-side when it minted this link - payload.continueToken is only
  // ever a hint for which cache entry to re-check, never trusted on its
  // own for anything that actually WRITES data: even if a client claimed
  // isEdit when it shouldn't (or omitted it when it should), the
  // "already registered"/"already responded" checks below still only ever
  // get skipped for a genuinely-edited email that genuinely has an
  // existing row - a bad hint just falls back to the exact same behavior
  // as an ordinary submission.
  let isProfileEditSubmission = false;
  if (payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID && payload.continueToken) { // RegisterCode.gs
    const continueRaw = CacheService.getScriptCache().get('wa_continue_' + payload.continueToken);
    const continueData = continueRaw ? JSON.parse(continueRaw) : null;
    isProfileEditSubmission = !!(continueData && continueData.isEdit && String(continueData.email || '').trim().toLowerCase() === email);
  }

  // actingAsRole: which SINGLE Designation/Role this submission is being
  // made as, when the responder holds more than one (e.g. a Teacher
  // covering surveys for their Principal). The client is expected to ask
  // the responder to pick one whenever allRoles.length > 1 - see the
  // "ACTING-AS ROLE" note on buildSurveyDefinition_/getSurveyDefinition
  // for what the client needs to do this. Falls back to the full role
  // union when omitted (single-role responder, or a survey with no
  // role-specific content - nothing to choose between).
  const requestedActingAs = payload.responder.actingAsRole ? String(payload.responder.actingAsRole).trim() : null;
  if (requestedActingAs && !allRoles.some(r => r.toLowerCase() === requestedActingAs.toLowerCase())) {
    return { status: 'error', message: 'Invalid role selection - "' + requestedActingAs + '" is not one of your roles on file.' };
  }
  const responderRoles = requestedActingAs ? [requestedActingAs] : allRoles;

  if (def.audienceRoles.length > 0 && !matchesRole_(def.audienceRoles, responderRoles)) {
    return {
      status: 'error',
      message: 'This data collection is open only to: ' + def.audienceRoles.join(', ') + '.' +
        (requestedActingAs ? ' (checked against your selected role "' + requestedActingAs + '")' : '') +
        ' If you believe you should have access, please contact Atul Mahajan, DIET Chamba @ 78762 48058.'
    };
  }

  // Required-question validation (defense in depth - client already checks this).
  // Only enforced for questions that apply to this responder's role(s).
  const answers = payload.answers || {};
  for (const q of def.questions) {
    if (!matchesRole_(q.audience, responderRoles)) continue;
    if (q.required && !String(answers[q.questionId] || '').trim()) {
      return { status: 'error', message: 'Please answer: ' + q.question };
    }
  }

  // Answer-format validation (defense in depth - client already checks this
  // too, see validateAnswerFormats_ in Index.html) - min/max, mobile
  // number, or email format per question, if that question has a
  // Validation rule on file (see parseValidationRule_, Utilities.gs).
  for (const q of def.questions) {
    if (!matchesRole_(q.audience, responderRoles)) continue;
    const problem = validateAnswerAgainstRule_(q.type, q.validation, answers[q.questionId]);
    if (problem) {
      return { status: 'error', message: q.question + ' ' + problem + '.' };
    }
  }

  const loc = payload.location || {};
  // A "Finish Registering" self-claim into a district-wide post (Deputy
  // Director of Education, DIET Lecturer/Principal, etc. -
  // DISTRICT_WIDE_DESIGNATIONS_, RegisterCode.gs) isn't tied to any single
  // Block/Cluster/School, so the usual Location requirement doesn't apply.
  const isDistrictWideRegistrant = payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID && // RegisterCode.gs
    isDistrictWideDesignation_(answers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION], answers[REGISTER_SURVEY_CONFIG.Q_ROLE]); // RegisterCode.gs
  // def.showLocation gates this the same way the client already does
  // (Index.html's own submit handler) - a survey with Show Location = No
  // never asks for a location in the first place, so nothing to require
  // here.
  if (def.showLocation && !isDistrictWideRegistrant && (!loc.block || !loc.cluster || !loc.school)) {
    return { status: 'error', message: 'Please select Block, Cluster, and School.' };
  }

  // Required-if-shown, same convention as Location above - def.show* gates
  // this the same way Index.html's own submit handler already does, so a
  // survey with the toggle off never asks for (or requires) these at all.
  // Separate top-level payload fields (payload.selectedDesignation/
  // selectedRole/selectedClasses), not part of `answers` - these aren't
  // ordinary survey Questions, same as payload.location isn't.
  const selectedDesignation = payload.selectedDesignation ? String(payload.selectedDesignation).trim() : '';
  const selectedRole = payload.selectedRole ? String(payload.selectedRole).trim() : '';
  const selectedClasses = Array.isArray(payload.selectedClasses) ? payload.selectedClasses.map(c => String(c).trim()).filter(Boolean) : [];
  if (def.showDesignation && !selectedDesignation) {
    return { status: 'error', message: 'Please select a Designation.' };
  }
  if (def.showRoles && !selectedRole) {
    return { status: 'error', message: 'Please select a Role.' };
  }
  if (def.showClasses && selectedClasses.length === 0) {
    return { status: 'error', message: 'Please select at least one Class.' };
  }

  // Where this data collection is being COLLECTED (Blocks/Clusters/
  // Schools/School Categories/Classes) - hard-blocks submitting a response
  // if the responder's own location/classes aren't within scope, same
  // "not being collected here at all, for anyone" gate examLocationEligible_
  // (Markscode.gs) applies to Marks Collection. Skipped for the "Finish
  // Registering" survey - a self-registering person has no Responders row
  // yet (getRoleScope_ returns null), and this survey is the district-wide
  // onboarding entry point, not somewhere a location restriction makes sense.
  if (payload.surveyId !== REGISTER_SURVEY_CONFIG.SURVEY_ID) {
    const scope = getRoleScope_(email); // Markscode.gs
    const locationCheck = checkSurveyRestrictions_(def, scope, loc, selectedClasses);
    if (!locationCheck.ok) {
      return { status: 'error', message: locationCheck.message };
    }
  }

  // Resolved ONCE and reused below - getOrCreateSurveyResponseSheet_ opens
  // this survey's external response spreadsheet by ID (SpreadsheetApp.openById,
  // one of the slowest calls available here), and calling it twice per
  // submission - once for the duplicate check, once to actually write - was
  // the other big chunk of "saving a response feels slow". Now it's opened once.
  const sheet = getOrCreateSurveyResponseSheet_(payload.surveyId, def);

  // Locked end-to-end (duplicate check through the append and the
  // immediately-following staffCode write, which trusts getLastRow() to
  // still mean "the row I just appended") - without this, two near-
  // simultaneous submissions from the same responder (a double-click not
  // fully caught by the client's button-disable, or a client retry after a
  // perceived timeout) can both pass sheetHasResponseFrom_'s check before
  // either has appended anything, producing two response rows for the same
  // person instead of the one this check exists to guarantee.
  const submitLock = LockService.getScriptLock();
  try {
    submitLock.waitLock(10000);
  } catch (e) {
    return { status: 'error', message: 'Another submission is being processed right now - please try again in a few seconds.' };
  }
  try {
    // Skipped for an "Edit My Profile" submission (isProfileEditSubmission)
    // - a genuine prior response to THIS survey (their original
    // registration) is exactly what's expected and fine to have on file
    // for a returning responder correcting their details, not a duplicate
    // to reject.
    if (!isProfileEditSubmission && sheetHasResponseFrom_(sheet, email, whatsapp, requestedActingAs)) {
      return { status: 'error', message: requestedActingAs
        ? 'A response has already been submitted as "' + requestedActingAs + '" using this Email ID or WhatsApp Number.'
        : 'A response to this data collection has already been submitted using this Email ID or WhatsApp Number.' };
    }

    // Re-checked here, inside the same lock, in addition to
    // handleRegisterKeyword_'s own check at "register <code> ..." message
    // time (Auth.gs) - that earlier check can't catch two people racing to
    // submit against the SAME teacher code, since each gets their own
    // continue-link email and actually writes their response (and this
    // code) only later, here, at whatever pace each of them fills out the
    // form. sheetHasResponseFrom_ above doesn't cover this either - it
    // dedupes by email/WhatsApp, not by staff code, so two different
    // people (or the same person under two different emails) using the
    // same code would otherwise both sail through it.
    if (payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID && payload.staffCode && isNationalCodeAlreadyUsed_(payload.staffCode)) { // RegisterCode.gs
      return { status: 'error', message: 'That teacher code has already been used for a registration. If that wasn\'t you, contact Atul Mahajan, DIET Chamba @ 78762 48058.' };
    }

    // Each email is restricted to at most one Responders row/school
    // (2026-08-29) - checked here, at submission time, so a person
    // re-registering (deliberately or by mistake) gets an immediate,
    // clear rejection instead of submitting, waiting for a senior's
    // approval, and having it silently vanish at approveRegistration_'s
    // own duplicate check (RegisterCode.gs).
    if (payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID && !isProfileEditSubmission && isEmailAlreadyRegistered_(email)) { // RegisterCode.gs
      return { status: 'error', message: 'This email is already registered as a Responder. If you need to be added at a different school, contact Atul Mahajan, DIET Chamba @ 78762 48058.' };
    }

    const mobile = payload.responder.mobile || '';

    // The Designation/Role portion is matched to whichever layout THIS
    // SPECIFIC sheet actually has - a response sheet created before
    // Designation and Role were split into two columns still only has the
    // single legacy "Responder Role" column, and must keep receiving data
    // there; writing two values into what's really one column (or vice
    // versa) would silently shift every column after it for every row,
    // old and new alike. Checks for EITHER the current "Responder's
    // Designation"/"Responder's Role" headers OR the older, unprefixed
    // "Designation"/"Role" headers (from before this column-label rename) -
    // a sheet created under either naming still gets recognized correctly.
    // A brand-new response sheet always gets the current prefixed layout
    // (see getOrCreateResponseTabInSpreadsheet_).
    const sheetHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = [new Date(), email, mobile, whatsapp];
    const hasTwoColumnLayout =
      (sheetHeaders.includes("Responder's Designation") && sheetHeaders.includes("Responder's Role")) ||
      (sheetHeaders.includes('Designation') && sheetHeaders.includes('Role'));
    // The "Finish Registering" survey (RegisterCode.gs) is answered by
    // someone with NO Designation/Role on file yet - getDesignationAndRoleForEmail_
    // would just return blank for them (that's the whole point of "Pending
    // Approval" - see CONFIG.COL_PENDING_APPROVAL, Utilities.gs). For THIS
    // one survey, the responder's claimed Designation/Role are answers to its
    // own questions, not roster metadata - using those instead is what lets
    // VerifyCode.gs's existing "immediate senior" logic (which reads these
    // exact columns) work unmodified for a person who isn't in the roster
    // with a real role yet.
    const isRegisterSurvey = payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID; // RegisterCode.gs
    // Captured as arrays alongside the row's own string cells, so
    // findApproversFor_ (VerifyCode.gs) below can reuse the EXACT same
    // Designation/Role this response is actually being routed by, rather
    // than recomputing it a second time (and risking the two falling out of
    // sync with each other).
    var finalDesignations = [];
    var finalRoles = [];
    if (hasTwoColumnLayout) {
      if (isRegisterSurvey) {
        finalDesignations = parseResponderRoleList_(answers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION] || ''); // Utilities.gs
        finalRoles = parseResponderRoleList_(answers[REGISTER_SURVEY_CONFIG.Q_ROLE] || '');
        row.push(finalDesignations.join('; '), finalRoles.join('; '));
      } else {
        const dr = getDesignationAndRoleForEmail_(email); // Utilities.gs
        finalDesignations = dr.designations;
        finalRoles = dr.roles;
        row.push(finalDesignations.join('; '), finalRoles.join('; '));
      }
    } else if (isRegisterSurvey) {
      finalDesignations = parseResponderRoleList_(answers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION] || '');
      row.push(finalDesignations.join('; ')); // legacy single-column sheets
    } else {
      finalRoles = responderRoles;
      row.push(responderRoles.join('; ')); // legacy single-column sheets
    }
    row.push(loc.block || '', loc.cluster || '', loc.school || '', loc.schoolCode || '');
    // Right after Location, matching getOrCreateResponseTabInSpreadsheet_'s
    // header order exactly - each only pushed when the sheet actually has
    // that column (i.e. the corresponding Show* toggle was on when this
    // sheet was first created), so a toggle flipped on AFTER a sheet
    // already exists doesn't silently misalign every later column.
    if (def.showDesignation) row.push(selectedDesignation);
    if (def.showRoles) row.push(selectedRole);
    if (def.showClasses) row.push(selectedClasses.join('; '));
    def.questions.forEach(q => row.push(matchesRole_(q.audience, responderRoles) ? (answers[q.questionId] || '') : ''));
    // Blank on submission - starts "Pending" until a senior verifier reviews
    // it (see VerifyCode.gs). Matches the header's conditional trailing
    // columns added in getOrCreateResponseTabInSpreadsheet_.
    if (def.requireVerification) row.push('', '', '', '');

    sheet.appendRow(row);

    // Deliberately does NOT touch Responders here, even for "Finish
    // Registering" - everything about this person (Name, Designation, Role,
    // School, Subjects, Classes, just written above) lives ONLY in this
    // response row until their immediate senior actually approves it. A
    // Responders row is only ever created at that point, by
    // approveRegistration_ (RegisterCode.gs, called from saveVerification in
    // VerifyCode.gs) - not before, and not here. The optional admin FYI
    // email is still sent from right here, though - it doesn't touch the
    // roster, just a notification copy (see its own comment, RegisterCode.gs).
    if (isRegisterSurvey) {
      // "Edit My Profile"'s immediate-effect tier (2026-08-30) -
      // Name/Subjects/Classes carry no access-control weight, so they're
      // patched onto the existing Responders row right now rather than
      // waiting for a senior's approval. School Code/Designation/Role are
      // the OTHER half of the split-approval design - those still wait,
      // via applyProfileEditApproval_ (RegisterCode.gs, called from
      // saveVerification/VerifyCode.gs) once a senior actually approves
      // this same response row.
      if (isProfileEditSubmission) {
        applyProfileEditSafeFields_(email, { // RegisterCode.gs
          name: answers[REGISTER_SURVEY_CONFIG.Q_NAME] || '',
          subjects: answers[REGISTER_SURVEY_CONFIG.Q_SUBJECTS] || '',
          classes: answers[REGISTER_SURVEY_CONFIG.Q_CLASSES] || ''
        });
      } else {
        notifyAdminOfPendingRegistration_(email, answers[REGISTER_SURVEY_CONFIG.Q_NAME] || '', answers[REGISTER_SURVEY_CONFIG.Q_DESIGNATION] || '', loc.schoolCode || ''); // RegisterCode.gs
      }

      // Carries the National_Code from a "register <code> <name> <email>"
      // match (see handleRegisterKeyword_/lookupTeacherByNationalCode_,
      // Auth.gs/RegisterCode.gs) through to this response row - written into
      // its OWN fixed column (RESPONDER_STAFF_CODE_COLUMN_, RegisterCode.gs)
      // by header-name lookup, deliberately NOT as a survey question, since
      // this survey's response sheet already exists and a new QUESTION would
      // shift every later column's position - see REGISTER_SURVEY_CONFIG's
      // comment. Blank/no-op for the plain "register email" path (no code).
      if (payload.staffCode) {
        const staffCodeCol = ensureResponderStaffCodeColumn_(sheet); // RegisterCode.gs
        sheet.getRange(sheet.getLastRow(), staffCodeCol + 1).setValue(payload.staffCode);
      }
    }
  } finally {
    try { submitLock.releaseLock(); } catch (e) {}
  }

  CacheService.getScriptCache().remove('session_' + payload.responder.whatsappSessionToken);

  // Tells the responder who's actually going to review this, right on the
  // success screen - the exact same "immediate senior, within location
  // coverage" rule Verify's own pending-list logic uses, just run in
  // reverse (findApproversFor_, VerifyCode.gs). Only meaningful for a
  // Require-Verification survey; [] (nobody currently qualifies - an
  // unfilled post, or a misconfigured Hierarchy) is a normal, tolerated
  // outcome, same as it already is for Verify's own routing - but silent
  // toleration on its own leaves nobody ever notified that THIS specific
  // response needs manual attention, so notifyAdminOfUnroutableResponse_
  // sends an optional FYI when that happens (see its own comment).
  const approvers = def.requireVerification
    ? findApproversFor_(finalDesignations, finalRoles, loc.block, loc.schoolCode, email) // VerifyCode.gs
    : [];
  if (def.requireVerification && approvers.length === 0) {
    notifyAdminOfUnroutableResponse_(payload.surveyId, email, finalDesignations.concat(finalRoles).join('; '), loc.schoolCode || ''); // VerifyCode.gs
  }

  if (payload.surveyId === REGISTER_SURVEY_CONFIG.SURVEY_ID) { // RegisterCode.gs - isRegisterSurvey (above) is scoped to the try block around the appendRow, not in scope here
    logActivity_(isProfileEditSubmission ? ACTIVITY_TYPES.PROFILE_EDIT_SUBMITTED : ACTIVITY_TYPES.REGISTRATION_REQUESTED, { // Utilities.gs
      email: email, phone: whatsapp, schoolCode: loc.schoolCode, block: loc.block,
      name: answers[REGISTER_SURVEY_CONFIG.Q_NAME] || '', details: 'Survey: ' + payload.surveyId
    });
  } else {
    logActivity_(ACTIVITY_TYPES.SURVEY_SUBMITTED, { email: email, phone: whatsapp, schoolCode: loc.schoolCode, block: loc.block, details: 'Survey: ' + payload.surveyId }); // Utilities.gs
  }

  return { status: 'success', approvers: approvers };
}

/**
 * actingAsRole (optional): when a responder holds more than one
 * Designation/Role and is submitting AS ONE SPECIFIC one of them (see
 * submitSurveyResponse), only a prior submission under that SAME
 * actingAsRole counts as a duplicate - a different role is a legitimate
 * second submission from the same person, not a resubmission. Omitted
 * (single-role responder, or a survey with no role-specific content) ->
 * same behavior as before, any prior row from this email/WhatsApp blocks
 * a second submission outright.
 */
/**
 * Checked right after verification succeeds (before the responder fills
 * out anything), so a repeat responder is stopped immediately rather than
 * discovering this only at submission time after filling out the whole
 * form (Location, every question). Mirrors the SAME duplicate check
 * submitSurveyResponse enforces at actual submission (hasAlreadyResponded_)
 * - this is purely a UX improvement, not a new/different rule; the server
 * still re-checks at real submission regardless, so tampering with the
 * client-side JS to skip this couldn't actually let anyone submit twice.
 */
function checkAlreadyResponded(surveyId, email, emailToken, whatsappSessionToken) {
  if (!isEmailVerified_(email, emailToken)) return { alreadyResponded: false }; // not actually verified - let the normal flow handle it
  const whatsappSession = getVerifiedWhatsAppSession_(whatsappSessionToken, email);
  const whatsapp = whatsappSession ? '+' + whatsappSession.phone : '';
  return { alreadyResponded: hasAlreadyResponded_(surveyId, email, whatsapp, null) };
}

function hasAlreadyResponded_(surveyId, email, whatsapp, actingAsRole) {
  const sheet = getOrCreateSurveyResponseSheet_(surveyId, null);
  return sheetHasResponseFrom_(sheet, email, whatsapp, actingAsRole);
}

/** Same check as hasAlreadyResponded_, but against an already-resolved sheet - lets submitSurveyResponse reuse the sheet it already opened for writing instead of re-opening the (possibly external) response spreadsheet a second time just for this check. */
function sheetHasResponseFrom_(sheet, email, whatsapp, actingAsRole) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  // Checks EITHER the current "Responder's <X>" header or the older,
  // unprefixed "<X>" header (from before the column-label rename) - a
  // sheet created under either naming still gets recognized correctly.
  const findCol_ = name => {
    const withPrefix = headers.indexOf("Responder's " + name);
    return withPrefix !== -1 ? withPrefix : headers.indexOf(name);
  };
  const idxEmail = findCol_('Email');
  const idxWhatsapp = findCol_('WhatsApp');
  const idxDesignation = findCol_('Designation');
  const idxRoleCol = findCol_('Role');
  const idxLegacyRole = headers.indexOf('Responder Role'); // sheets created before Designation/Role were split into two columns at all
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

  const normEmail = String(email || '').trim().toLowerCase();
  const normWhatsapp = String(whatsapp || '').trim();
  const normActingAs = actingAsRole ? String(actingAsRole).trim().toLowerCase() : null;

  return data.some(r => {
    const rowEmail = idxEmail !== -1 ? String(r[idxEmail] || '').trim().toLowerCase() : '';
    const rowWhatsapp = idxWhatsapp !== -1 ? String(r[idxWhatsapp] || '').trim() : '';
    const isSamePerson = (normEmail && rowEmail === normEmail) || (normWhatsapp && rowWhatsapp === normWhatsapp);
    if (!isSamePerson) return false;
    if (!normActingAs) return true; // no specific role given - block any prior submission, same as before
    if (idxDesignation !== -1 || idxRoleCol !== -1) {
      const rowDesignation = idxDesignation !== -1 ? String(r[idxDesignation] || '').trim().toLowerCase() : '';
      const rowRoleValue = idxRoleCol !== -1 ? String(r[idxRoleCol] || '').trim().toLowerCase() : '';
      return rowDesignation === normActingAs || rowRoleValue === normActingAs;
    }
    const rowRole = idxLegacyRole !== -1 ? String(r[idxLegacyRole] || '').trim().toLowerCase() : '';
    return rowRole === normActingAs;
  });
}

/** Sheet name is sanitized/truncated to fit Sheets' tab-name rules. */
// ============================================================
// PER-SURVEY RESPONSE SPREADSHEETS
// ============================================================
// Each survey's responses live in their OWN spreadsheet (not a tab inside
// this central one), filed into a fixed Drive folder - this keeps the
// central spreadsheet from accumulating unbounded rows as responses pile
// up over time, same motivation as the Block-sharded Marks Collection
// data. Created lazily: the first time a survey actually receives a
// response, its spreadsheet is created, and its ID/Link are written back
// onto that survey's own row in the Surveys sheet (columns "Spreadsheet
// ID" and "Spreadsheet Link" - add these columns yourself if they don't
// exist yet; this code treats them as optional and simply skips writing
// if either is missing).
//
// LEGACY SURVEYS: any survey that already has an existing "Responses_<id>"
// tab inside THIS central spreadsheet (from before this feature existed)
// keeps using that tab, unchanged - only a survey with NO prior responses
// anywhere gets a new external spreadsheet. Existing data is never moved.

const RESPONSE_STORAGE_CONFIG = {
  // Exact Drive folder path, assumed to already exist (per your
  // confirmation) - getResponseStorageFolder_ throws a clear error rather
  // than silently creating a duplicate folder somewhere else if a segment
  // is missing.
  DRIVE_FOLDER_PATH: ['All Purpose Google Form', 'Survey Data of All Purpose Google Form'],
  COL_SPREADSHEET_ID: 'Spreadsheet ID',
  COL_SPREADSHEET_LINK: 'Spreadsheet Link'
};

/** Navigates DRIVE_FOLDER_PATH from Drive root, returning the final folder. */
function getResponseStorageFolder_() {
  let folder = DriveApp.getRootFolder();
  RESPONSE_STORAGE_CONFIG.DRIVE_FOLDER_PATH.forEach(name => {
    const iter = folder.getFoldersByName(name);
    if (!iter.hasNext()) {
      throw new Error('Expected Drive folder "' + name + '" not found under "' + folder.getName() + '" - check RESPONSE_STORAGE_CONFIG.DRIVE_FOLDER_PATH matches your actual folder structure exactly.');
    }
    folder = iter.next();
  });
  return folder;
}

/**
 * Looks up this survey's already-recorded external response Spreadsheet ID
 * from the Surveys sheet, or '' if none recorded yet (or the columns don't
 * exist). Cached (once set, this ID never changes - see
 * recordResponseSpreadsheetLink_) - this is called from every single
 * response-touching request (submit, the verifier's pending list, opening
 * one response, verify, reject), and every one of them was previously doing
 * its own full Surveys-sheet scan just to re-derive the same unchanging ID.
 * A "not recorded yet" result is deliberately NOT cached, so a survey's
 * first-ever response still creates its external spreadsheet correctly
 * instead of getting stuck on a cached ''.
 */
function getRecordedResponseSpreadsheetId_(surveyId) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'response_ss_id_' + surveyId;
  const cached = cache.get(cacheKey);
  if (cached) return cached;

  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxSurveyId = headers.indexOf('SurveyID');
  const idxSpreadsheetId = headers.indexOf(RESPONSE_STORAGE_CONFIG.COL_SPREADSHEET_ID);
  if (idxSurveyId === -1 || idxSpreadsheetId === -1) return '';
  const row = values.slice(1).find(r => String(r[idxSurveyId]).trim() === surveyId);
  const id = row ? String(row[idxSpreadsheetId] || '').trim() : '';
  if (id) { try { cache.put(cacheKey, id, CONFIG.CACHE_SECONDS); } catch (e) {} }
  return id;
}

/** Writes a newly-created response spreadsheet's ID and Link back onto this survey's row in the Surveys sheet - silently does nothing for a column that doesn't exist (add them yourself if you want this feature). */
function recordResponseSpreadsheetLink_(surveyId, ss) {
  const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxSurveyId = headers.indexOf('SurveyID');
  const idxSpreadsheetId = headers.indexOf(RESPONSE_STORAGE_CONFIG.COL_SPREADSHEET_ID);
  const idxSpreadsheetLink = headers.indexOf(RESPONSE_STORAGE_CONFIG.COL_SPREADSHEET_LINK);
  if (idxSurveyId === -1) return;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idxSurveyId]).trim() === surveyId) {
      if (idxSpreadsheetId !== -1) sheet.getRange(i + 1, idxSpreadsheetId + 1).setValue(ss.getId());
      if (idxSpreadsheetLink !== -1) sheet.getRange(i + 1, idxSpreadsheetLink + 1).setValue(ss.getUrl());
      // Populate getRecordedResponseSpreadsheetId_'s cache immediately -
      // otherwise the very next read (often in the same request, via
      // getOrCreateResponseTabInSpreadsheet_) would just re-scan the sheet
      // for the value we already have right here.
      try { CacheService.getScriptCache().put('response_ss_id_' + surveyId, ss.getId(), CONFIG.CACHE_SECONDS); } catch (e) {}
      break;
    }
  }
}

/** Creates a brand-new spreadsheet for this survey's responses, named "Responses_<SurveyID>" and filed into the survey's own folder alongside its photos (getSurveyDataFolder_). Shared read-only with the survey's creator, if recorded (see shareResponseSpreadsheetWithCreator_). */
function createExternalResponseSpreadsheet_(surveyId) {
  const fileName = ('Responses_' + surveyId).substring(0, 100);
  // Folder first - if the Drive folder path is wrong this throws before a
  // spreadsheet exists, instead of leaving a stray one in My Drive's root.
  const folder = getSurveyDataFolder_(surveyId);
  const ss = SpreadsheetApp.create(fileName);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  try { DriveApp.getRootFolder().removeFile(file); } catch (e) {} // SpreadsheetApp.create() drops it in My Drive root by default; file it into the configured folder instead
  shareResponseSpreadsheetWithCreator_(surveyId, file);
  return ss;
}

/**
 * Shares a survey's response spreadsheet read-only with whoever built it
 * (Surveys."Created By", written once at creation time by
 * saveSurveyFromBuilder in BuilderCode.gs) - a no-op if that column
 * doesn't exist, is blank for this survey (a legacy/manually-created
 * survey, or one that predates this feature), or the share call itself
 * fails for any reason (e.g. the address isn't a real Google account) -
 * none of that should ever block the response spreadsheet from being
 * created, since that's the far more important thing to succeed here.
 */
function shareResponseSpreadsheetWithCreator_(surveyId, file) {
  try {
    const sheet = mustGetSheet_(CONFIG.SURVEYS_SHEET_NAME);
    const values = sheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idxSurveyId = headers.indexOf('SurveyID');
    const idxCreatedBy = headers.indexOf('Created By');
    if (idxSurveyId === -1 || idxCreatedBy === -1) return;

    const row = values.slice(CONFIG.HEADER_ROW).find(r => String(r[idxSurveyId]).trim() === surveyId);
    const createdBy = row ? String(row[idxCreatedBy] || '').trim() : '';
    if (!createdBy) return;

    file.addViewer(createdBy);
  } catch (e) {
    Logger.log('shareResponseSpreadsheetWithCreator_ error for ' + surveyId + ': ' + e.message);
  }
}

/**
 * How many of a response sheet's LEADING columns are fixed metadata (not
 * one of the survey's own dynamic Questions) - everything from "Timestamp"
 * through "Responder's School Code" is always fixed, PLUS "Selected
 * Designation"/"Selected Role"/"Selected Classes" immediately after it,
 * whichever of those three actually exist on THIS SPECIFIC sheet (see
 * getOrCreateResponseTabInSpreadsheet_'s header-building order below - they
 * only exist when the survey had the corresponding Show* toggle on at the
 * time this sheet was first created).
 *
 * Every caller that maps a Questions-array index to an actual sheet column
 * (answerFor_-style helpers in RegisterCode.gs/VerifyCode.gs/Auth.gs) MUST
 * use this instead of hardcoding "Responder's School Code index + 1" -
 * otherwise a survey with any of the three Selected columns silently reads/
 * writes every question answer into the wrong column, off by however many
 * of the three are present.
 */
function responseFixedColumnCount_(headers) {
  let count = headers.indexOf("Responder's School Code") + 1;
  if (headers[count] === 'Selected Designation') count++;
  if (headers[count] === 'Selected Role') count++;
  if (headers[count] === 'Selected Classes') count++;
  return count;
}

/** Gets or creates the actual response TAB within a given spreadsheet (an external one, or - for legacy surveys - the central one) - same header-building logic as before. */
function getOrCreateResponseTabInSpreadsheet_(ss, surveyId, def) {
  const sheetName = ('Responses_' + surveyId).substring(0, 100);
  let sheet = ss.getSheetByName(sheetName);
  if (sheet) return sheet;

  sheet = ss.insertSheet(sheetName);
  const finalDef = def || buildSurveyDefinition_(surveyId);
  const header = ['Timestamp', "Responder's Email", "Responder's Mobile Number", "Responder's WhatsApp", "Responder's Designation", "Responder's Role", "Responder's Block", "Responder's Cluster", "Responder's School Name", "Responder's School Code"];
  // Right after the Location group above, before the survey's own dynamic
  // Questions - matches where Index.html renders these three, and only
  // added when the corresponding Show* toggle is on (same conditional-
  // column convention as Verification Status below). "Selected" in the
  // name deliberately distinguishes these from the fixed "Responder's
  // Designation"/"Responder's Role" columns above, which reflect the
  // RESPONDER'S OWN real identity, not an answer they picked.
  if (finalDef.showDesignation) header.push('Selected Designation');
  if (finalDef.showRoles) header.push('Selected Role');
  if (finalDef.showClasses) header.push('Selected Classes');
  finalDef.questions.forEach(q => header.push(q.question || q.questionId));
  // Appended at the END, after every question - so turning this on never
  // shifts any question's column position. Blank on every new row until a
  // senior verifier (see VerifyCode.gs) reviews it - see submitSurveyResponse.
  if (finalDef.requireVerification) header.push('Verification Status', 'Verified By', 'Verified At', 'Verification Comment');

  sheet.appendRow(header);
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Sheet name is sanitized/truncated to fit Sheets' tab-name rules.
 * Resolution order:
 *   1. Survey already has a recorded external Spreadsheet ID (fast path,
 *      no Drive scan needed) - open it and use/create its Responses tab.
 *   2. No recorded external spreadsheet, but a "Responses_<id>" tab
 *      already exists in THIS central spreadsheet - legacy survey, keep
 *      using it unchanged, don't create anything new.
 *   3. Neither exists - genuinely new survey, first response ever. Create
 *      a fresh external spreadsheet, record its ID/Link on the Surveys
 *      sheet, and use its Responses tab going forward.
 */
function getOrCreateSurveyResponseSheet_(surveyId, def) {
  const externalId = getRecordedResponseSpreadsheetId_(surveyId);
  if (externalId) {
    try {
      return getOrCreateResponseTabInSpreadsheet_(SpreadsheetApp.openById(externalId), surveyId, def);
    } catch (e) {
      Logger.log('Recorded response spreadsheet for "' + surveyId + '" (' + externalId + ') could not be opened - falling back to central spreadsheet handling: ' + e);
      // falls through to the legacy/central-spreadsheet path below
    }
  }

  const centralSs = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = ('Responses_' + surveyId).substring(0, 100);
  const existingCentralSheet = centralSs.getSheetByName(sheetName);
  if (existingCentralSheet) {
    return existingCentralSheet; // legacy survey - already has responses here from before this feature existed
  }

  // Neither a recorded external spreadsheet nor a legacy central sheet
  // exists YET, as far as the two checks above could tell - but this is
  // exactly the situation where a genuinely concurrent first response to
  // this same brand-new survey could be running this same fallback right
  // now. Lock, then re-check getRecordedResponseSpreadsheetId_ once more
  // before actually creating anything: if the other request already
  // finished (it populates the cache in recordResponseSpreadsheetLink_
  // before releasing), we use what it created instead of also creating our
  // own - otherwise two simultaneous first responses would each create
  // their own spreadsheet, and whichever recordResponseSpreadsheetLink_
  // call runs second would silently orphan the other's response in a
  // spreadsheet nothing will ever look at again.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    throw new Error('Could not set up this survey\'s response storage right now - please try submitting again in a few seconds.');
  }
  try {
    const recheckedId = getRecordedResponseSpreadsheetId_(surveyId);
    if (recheckedId) {
      try {
        return getOrCreateResponseTabInSpreadsheet_(SpreadsheetApp.openById(recheckedId), surveyId, def);
      } catch (e) {
        Logger.log('Recorded response spreadsheet for "' + surveyId + '" (' + recheckedId + ') could not be opened - falling back to creating a new one: ' + e);
      }
    }

    const newSs = createExternalResponseSpreadsheet_(surveyId);
    recordResponseSpreadsheetLink_(surveyId, newSs);
    return getOrCreateResponseTabInSpreadsheet_(newSs, surveyId, def);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ============================================================
// LIVE RESPONDER PRESENCE (per survey)
// ============================================================

function heartbeat(surveyId, sessionId) {
  if (!sessionId) return;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(3000);
    const cache = CacheService.getScriptCache();
    const key = 'presence_' + (surveyId || 'global');
    const raw = cache.get(key);
    const directory = raw ? JSON.parse(raw) : {};
    const now = Date.now();
    const cutoff = now - CONFIG.PRESENCE.STALE_AFTER_SECONDS * 1000;
    directory[sessionId] = now;
    Object.keys(directory).forEach(id => { if (directory[id] < cutoff) delete directory[id]; });
    cache.put(key, JSON.stringify(directory), 21600);
  } catch (e) {
    Logger.log('heartbeat error: ' + e);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function getActiveResponderCount(surveyId) {
  const cache = CacheService.getScriptCache();
  const raw = cache.get('presence_' + (surveyId || 'global'));
  if (!raw) return 0;
  const directory = JSON.parse(raw);
  const cutoff = Date.now() - CONFIG.PRESENCE.STALE_AFTER_SECONDS * 1000;
  return Object.values(directory).filter(t => t >= cutoff).length;
}

// The custom menu (onOpen), the onEdit trigger, clearAllCaches(), small
// shared helpers (mustGetSheet_, colIndexes_, parseBool_, stripTime_,
// formatDate_), and the one-time Block spreadsheet provisioning functions
// all moved to Utilities.gs - none of them are survey-specific.