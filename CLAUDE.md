# DIET Chamba School Administration System

## Project Overview
Dual-platform school administration system for DIET Chamba (District Institute of
Education and Training, Chamba, Himachal Pradesh), serving ~1,800 schools across 15
blocks. Digitizes data collection, survey management, and marks entry for the district.

- **Spreadsheet (live data source):** `1sLhFCwyaLzSpcAOCG0qErNlKBJSCTBXzzfEffGyGJM4`
- **Apps Script project (standalone):** `1B-zlxJViSHY16VEtOL9ovlDhSnl96yBNpTBgpCbYJCbWT22Mbk3p5_OP`
- **District hierarchy:** Block → Cluster → School → Teacher
- All survey/form work requires the cascading location selector plus mandatory
  email + WhatsApp verification (via MSG91).

## Subsystems

1. **Generic Survey Engine** — `SurveysCode.js` + `Index.html`
   - Verified 2026-08-18 against code and the live sheet: the old "EmailIDs SurveyID"
     bug described here is obsolete. The roster sheet is actually named `Responders`
     (`CONFIG.RESPONDERS_SHEET_NAME` in Utilities.js) — `EmailIDs` isn't a sheet name
     used anywhere in code or the live spreadsheet — and it has no `SurveyID` column
     at all, merged/blank or otherwise. Per-survey access is instead controlled by a
     `Designation` column on the `Surveys` sheet itself (renamed from `Audience`),
     matched against each responder's combined Designation+Role list via
     `matchesRole_()`; a blank `Designation` means the survey is open to everyone, not
     "requires authorization" as previously noted. The "Test1" survey no longer exists
     in the live sheet (current rows: "Responders", "aaaa"). See Open Items for the one
     thing still worth checking on this sheet.

2. **Marks Collection System** — `Markscode.js` + `MarksIndex.html`
   - Entry scoping is implemented in `canEnter_` (Markscode.js), checked in
     `saveMarksGrid` once per class (covers Roll Number edits) and again per
     edited subject:
     - **Teacher:** only their own School; within it, only their `Assigned
       Classes`/`Assigned Subjects` (from their `Responders` row) when listed
     - **Principal (School Head):** all Classes/Subjects in their own School
     - **District Admin:** any School
     - **Block Officer / Viewer:** view only (`canView_`), no entry
   - Marks sheets are class-wise: `Marks_Class1` through `Marks_Class12` (not
     exam-wise).

3. **Survey Builder** — `Buildercode.js` + `Builder.html`
   - For Survey Creator / Super User roles to create/manage surveys.
   - Per-survey toggles: Active, Show Location, Require Verification, Created By.
   - Question-level validation: number range, mobile format, date range, email format.

4. **Response Verification System** — `VerifyCode.js` + `Verify.html`
   - **2026-08-21: the old "Hierarchy" sheet (rank/seniority routing) has been
     retired entirely.** Approval routing is driven by the hand-maintained
     `StaffTypeApprover` sheet (`School_Category_Code | Staff Type |
     Approver`) — the sole source of truth for "who approves whom" (see
     below). A responder's Designation/Role is normalized to a Staff_Type
     (`normalizeToStaffType_`, RegisterCode.js — handles both a raw
     self-claim and an already-approved human-readable Designation), looked
     up in `StaffTypeApprover` against the responder's own school's Category
     (`getApproverForStaffType_`, RegisterCode.js) to give the Designation of
     whoever should approve them. If that lookup finds nothing (no School
     Code at all, or no category-based match), it falls back to a
     category-agnostic search — matches a `StaffTypeApprover` row by Staff
     Type alone, ignoring Category — which is how administrative/Block-tier
     posts with no single school (BEEO, BPO) get their OWN submissions
     routed (2026-08-23). Location coverage reuses Marks Collection's own
     "School Code assignment present → that school; else Block present →
     that block; else district-wide" convention (`canView_`-style, see
     `isApproverMatch_`, VerifyCode.js — the single shared implementation
     used by both `findApproversFor_` and every eligibility check).
   - **Self-approval escalation (2026-08-23):** a candidate is never matched
     against their own submission, even if their own Designation/Role
     happens to equal the resolved Approver title (e.g. a Principal who also
     holds the block's BPO role, where BPO is `StaffTypeApprover`'s
     designated approver for Principal-tier submissions at their own
     school). When excluding self leaves no other qualifying candidate, it
     escalates one hop — resolves who approves THAT title instead — up to
     `MAX_APPROVER_ESCALATION_HOPS_` (5) times, guarding against a
     self-referencing `StaffTypeApprover` row looping forever. See
     `resolveEffectiveApproverDesignations_`/`buildResponderRosterByEmail_`,
     VerifyCode.js.
   - `StaffTypeApprover` is the final hand-editable source of truth for both
     routing and (`getStaffTypesForCategory_`) the registration Designation
     dropdown/reverse Staff_Type lookup — fully hand-maintained as of
     2026-08-24 (a separate auto-derived reference sheet,
     `StaffTypesBySchoolType`, was retired: its row set had become a static,
     hand-edited subset of `StaffTypeApprover` anyway, so keeping both in
     sync stopped being worth it). Trade-off: a brand-new Staff_Type
     appearing later in the Teachers roster won't be recognized until a row
     is added for it here — arguably fine, since an unconfigured post has no
     approver either way.
   - Administrative-tier Designations with genuinely no Staff_Type/School
     equivalent and no `StaffTypeApprover` row of their own (e.g. Deputy
     Director of Education, Survey Creator, Super User) have no eligible
     verifier via this mechanism — same "unfilled post, tolerated" outcome
     as everywhere else in this project. By design (2026-08-23), Deputy
     Directors are approvers only, never submitters, so this is expected for
     them.
   - The old "approver can edit the registrant into a more senior Designation"
     guard (`isJuniorToVerifier_`, now removed) is replaced by: an approver
     may only set a "Finish Registering" registrant's Designation to a
     Staff_Type recognized under the **approver's own** School_Category_Code
     (`getStaffTypesForCategory_`, RegisterCode.js) — enforced server-side in
     `saveVerification`.
   - Rejected responses preserve original answers untouched.
   - A "Verification Comment" column captures rejection notes.

5. **Block spreadsheet setup / import utilities** — `Setupblockspreadsheets.js` +
   `RunImportsPerBlock.js`
   - Utility scripts for onboarding/importing per-Block data. (Not yet documented in
     detail — confirm exact purpose/usage next session.)

6. **Teacher Code + SMS login (pilot, 2026-12-13)** — `SmsLogin.js` + the SMS pane in
   `PasswordLogin.html`
   - MSG91 is no longer paid for, so the WhatsApp keyword flow is dead; email + password
     (`PasswordAuth.js`) and this are the ways in.
   - Teacher enters Teacher Code (`National_Code`) → page shows "send `DIET <6 digits>` to
     `SMS_LOGIN_.RECEIVER_NUMBER`". A spare Android phone with that SIM runs the open-source
     "Incoming SMS to URL forwarder" app, POSTing `{from, text}` to the live `/exec` URL with
     `?channel=sms&secret=<SMS_WEBHOOK_SECRET>` (`doPost` hands it to `handleSmsWebhook_`).
   - Accepted only if the sender is exactly the full `Mobile_No` in `TeacherLookup` ("Teachers
     Data" spreadsheet `15Ab4JRKoNTYKzc-UesvHkvGMqIpvxwXpicdQS7lbfes`). That sheet's numbers
     came masked (`85XXXXXX93`) from UDISE+; masked rows can't use SMS login.
   - Identity is still the email: the row's `emailid` must be on `Responders` with a role.
     Session tokens come from `mintPasswordSession_`, so no app's access checks changed.
   - Setup/diagnostics: run `showSmsLoginSetup()` from the editor (webhook URL, last SMS seen).

## File Structure
- Note: filenames use inconsistent casing (`Markscode.js`, `Buildercode.js` vs
  `SurveysCode.js`, `VerifyCode.js`) — this is the real casing in the project,
  not a typo to "fix" without checking references first.

## Sheet Headers (EXACT — spacing matters, trailing/leading spaces have caused bugs)
_Verified against the live spreadsheet 2026-08-18 — several rows below had drifted
from what's actually in the sheet; corrected in place._

- **Surveys:** SurveyID, Survey Name, Created By, Active, Last Date, Instructions, Location Type, Show Location, Designation, Require Verification, Title, Spreadsheet ID, Spreadsheet Link
- **Questions:** SurveyID, Order, QuestionID, Question, Type, Required, Options, Validation, Designation
- **Options:** Group, Option
- **Responders** (the roster sheet — `CONFIG.RESPONDERS_SHEET_NAME`. Not named
  `EmailIDs`; that name doesn't exist anywhere in the live spreadsheet or code, and
  this sheet has no `SurveyID` column): Email, Designation, Role, Type, School Code,
  Block, Cluster Name, SchoolName, Cluster/Member, Name, WhatsAppNumber, Assigned
  Subjects, Assigned Classes
  - Live-data note: a duplicate header row (with the exact historical leading-space-
    on-`Block` / trailing-space-on-`WhatsAppNumber` bug) is spliced into the middle of
    this sheet's data rows. Unclear from a text export whether that's a stray pasted
    row or a second sheet with identical columns — check directly in the Sheets UI
    before relying on row position/count in this sheet.
- **Students:** Student ID, Name, School Code, Roll Number, Class, Section, Gender, Subjects, Status, Summer/Winter, Father Name
- **Subjects:** Subject Code, Subject Name, Short Name, Classes, Compulsory, Stream, Test 1, Test 2, Test 3, Test 4
- **Exams:** Exam ID, Exam Name, Academic Session, Start Date, Last Date, Active, Designation, Title
- **BlockMailRelays:** Block, Relay URL, Shared Secret
- **Sheet1:** Block/Cluster/School location hierarchy
- **Levels** (hierarchy sheet behind Response Verification's immediate-senior
  escalation — not previously documented here): Level, Level Description, Seniority,
  Designation, Role, Duties
- Two more live sheets not yet documented/understood — confirm exact names/purpose
  next session: a `Token | Email | Phone | Issued At | Expires At` OTP-token sheet,
  and a `Block | Spreadsheet ID` per-Block registry (likely feeds
  `RunImportsPerBlock.js`/`Setupblockspreadsheets.js`).

## Key Learnings & Principles

- **Every function without a trailing `_` is public.** The web app is
  `ANYONE_ANONYMOUS` and executes as the deployer, so anyone can call any such
  function through `google.script.run` (found 2026-09-27: `mintTestLogin`
  handed out Super User logins). Rules:
  - Client endpoints check the caller's email + WhatsApp tokens
    (`requireVerifiedScope_`, `requireBuilderAccess_`, `requireVerifierAccess_`).
    A WhatsApp session only counts for the email it was issued to.
  - Editor/menu-only functions call `requireEditorContext_()` (Utilities.js)
    first.
  - Time-driven trigger handlers take `(e)` and call
    `requireTriggerOrEditor_(e)`. Code that needs their work calls the `_`
    twin directly (e.g. `backfillAllMarksRollupsAutoResume_`), never the
    public name, or it throws inside another trigger.
  - Cache clears follow the same split: code calls `clearAllCaches_()`,
    `clearMarksCaches_()`, etc.
- **Header precision is critical.** A trailing space on `"WhatsAppNumber "` and a
  leading space on `" Block"` in the Responders sheet once broke all WhatsApp
  verification. Treat headers as exact strings — never assume trimming.
- **Role name synchronization.** When a role is renamed (e.g. "district administrator"
  → "Survey Creator"), every `.gs` and `.html` file that checks the role string must
  be updated together, or access silently fails.
- **sessionStorage, not localStorage.** Device-remembering deliberately uses
  `sessionStorage` (tab-lifetime), per explicit decision — do not "fix" this to
  localStorage.
- **Verification is immediate-senior-only,** escalating one Level at a time — not
  any senior in the hierarchy.
- **WhatsApp button UX:** pre-load the MSG91 session URL as an anchor `href` on page
  load (not generated on click) to avoid popup-blocker issues.
- **Survey picker blank screen** is caused by relative URLs inside Apps Script's
  sandboxed `googleusercontent.com` iframe. Fix: inject the real deployment URL
  server-side via `ScriptApp.getService().getUrl()`, build absolute links client-side.
- **Mail relay access:** relay deployments must be set to "Anyone" (not "Anyone with
  Google account"), or server-to-server `UrlFetchApp` calls hit an HTML login page
  instead of reaching `doPost`.
- **HtmlService template scanner:** known recurring issue in this project — structure
  templates carefully to avoid scanner conflicts.
- **Multi-school teachers:** `Responders` uses one row per teacher-per-school (not
  comma-separated School Codes), so `Assigned Classes`/`Assigned Subjects` can differ
  per school.

## Open Items / On the Horizon
- Confirm whether the duplicate/corrupted header row found mid-`Responders` sheet
  (see Sheet Headers, verified 2026-08-18) is a stray pasted row or a genuine second
  sheet, and clean it up if it's live data pollution.
- Resolve MSG91 webhook conflict: the standalone WhatsApp verification script and the
  Survey Engine share one WhatsApp Business number, but only one webhook URL is
  supported. Pending decision: consolidate into one project, or get a second business
  number.
- Verify the block mail relay fix (was returning HTML login page instead of JSON due
  to "Who has access" misconfiguration) is actually resolved in production.

## Working Style
- Iterative real-world testing: deploy, test live, report exact error messages or
  screenshots, then diagnose and fix incrementally.
- Favor pragmatic simplicity over over-engineering.
- New blocks onboard to the mail relay via a `BlockMailRelays` sheet row — no
  redeployment needed.
- UI convention: a compact identity strip ("Name, (Designation), School, Block,
  Chamba") appears below the org header on all four apps once a user is verified.
- Builder link is role-gated (Survey Creator/Super User only); Verify Responses link
  is visible to anyone since eligibility is determined dynamically at runtime.

## Deploying
Worked on from two computers, synced through GitHub (`atulchamba/DIET-Chamba`,
private; the older `atulchamba/AllPurposeForm` repo is retired — don't push to it).
`creds.json` is git-ignored and never leaves the machine.
- **Live web app deployment ID:**
  `AKfycbwxrR99x9VdefgExBQ46M2QDOUu3sg1sqtgiR8n7Wft4Msytxd1EF2IFdcOKnYQIxHS5w`
  (same as `PRODUCTION_WEBAPP_URL_`, Auth.js). The other deployment, `@HEAD`, is the
  test one and always runs the latest pushed code.
- **GitHub is the source of truth.** Every push to `main` runs
  `.github/workflows/deploy-head.yml`, which does `clasp push --force` — so `@HEAD`
  updates within a minute or two. It never touches the live deployment. Because it
  overwrites whatever is in Apps Script, **don't edit code in the online Apps Script
  editor** — those edits are lost on the next push. The workflow needs the
  `CLASPRC_JSON` repository secret (full contents of `~/.clasprc.json`).
- **Order:**
  1. `git pull`.
  2. Commit and `git push` to `main`. Wait for the "Push to Apps Script (@HEAD)" run
     on the repo's Actions tab to go green, then test on `@HEAD`.
  3. `clasp create-version "<what changed>"` — note the version number it prints.
     (This snapshots the code now in Apps Script, i.e. what the workflow pushed.)
  4. `clasp update-deployment <live ID above> -V <that number> -d "<what changed>"`.
  5. `clasp list-deployments` to confirm.
- A manual `clasp push` still works (`--force` only when `appsscript.json` changed on
  purpose; without it clasp prints "Skipping push." and uploads nothing), but only
  from a copy that is up to date with `main` — otherwise it overwrites newer code,
  and the next workflow run overwrites it back.
- Always write a real description for steps 3–4, never a placeholder. Apps Script
  can't rename a version afterwards.
- Never `clasp create-deployment` for a release — it makes a second web app with a
  new URL that no link or WhatsApp message points to.

## Tools & Resources
- Google Apps Script (standalone project) — primary dev environment
- Google Sheets — backend data store
- MSG91 WhatsApp API — user-initiated session flow for verification
- Google Drive — PICTURE-type uploads and each survey's `Responses_<SurveyID>`
  spreadsheet both go in `All Purpose Google Form/Survey Data of All Purpose Google
  Form/<SurveyID>/` (`getSurveyDataFolder_`, SurveysCode.js). Photo filename:
  `yyyyMMdd_HHmmss-SchoolCode-SchoolName-ResponderName-Q#.ext`, where Q# is the
  question's position in the survey, not its QuestionID (`buildPhotoFileName_`).
  Photos uploaded before 2026-09-27 stay in the old `My Drive/Survey Photos/<SurveyID>/`.
- MailApp / Block mail relay architecture — distributes Gmail OTP quota across
  Block-owned Google accounts (central app + per-Block relay projects via
  `UrlFetchApp`, falling back to central sending on relay failure)
