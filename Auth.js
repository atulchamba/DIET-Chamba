/**
 * ============================================================
 * AUTHENTICATION (Auth.gs) Atul
 * ============================================================
 * Every function/config in this file exists to answer ONE question: "is
 * this person who they claim to be?" - the "ConnectDIETChamba" WhatsApp keyword (via
 * the MSG91 webhook), the resulting instant-verify email link, "remember
 * this device" (session-scoped, forgotten when the tab closes), rate
 * limiting on all of the above, and the Block mail relay routing used to
 * deliver that email. Shared by every app in this project (Survey Engine,
 * Marks Collection, and any future app) - they all authenticate the same
 * way, and no web app link is ever shared with anyone; "ConnectDIETChamba" is the
 * only entry point.
 *
 * DELIBERATELY KEPT SEPARATE FROM THIS FILE (stays in Utilities.gs
 * instead, even though it's tightly related): role/AUTHORIZATION lookups -
 * getEmailRoleMap_, getRolesForEmail_, matchesRole_, parseRoleList_. Once
 * someone is authenticated, figuring out what they're ALLOWED to do is a
 * separate concern from HOW they proved their identity.
 *
 * WHAT THIS FILE CALLS THAT LIVES ELSEWHERE (Apps Script shares one
 * global namespace across every .gs file in a project, so none of this
 * needs an explicit import):
 *   - CONFIG (Utilities.gs) - RESPONDERS_SHEET_NAME, COL_EMAIL, HEADER_ROW,
 *     WHATSAPP_OTP, APP_TITLE
 *   - getRoleScope_(), getSchoolMeta_() (MarksCode.gs) - resolves a
 *     matched phone number to its email/Block, for both routing the
 *     instant-verify email and (for a Responders row with a School Code)
 *     picking which Block's mail relay to send it through
 *   - getRolesForEmail_() (Utilities.gs) - populates the roles returned
 *     once a continue-token or device-token is verified
 *   - mustGetSheet_() (Utilities.gs) - small shared utility
 *
 * WHAT CALLS INTO THIS FILE FROM ELSEWHERE - the actual public surface:
 *   - Index.html and MarksIndex.html both call (via google.script.run):
 *     getBusinessNumber (for the "Open WhatsApp" convenience link),
 *     verifyContinueToken (consumes the emailed link), issueDeviceToken,
 *     verifyDeviceToken, forgetDeviceToken
 *   - SurveysCode.gs's submitSurveyResponse() and MarksCode.gs's
 *     requireVerifiedScope_() both call: isEmailVerified_,
 *     getVerifiedWhatsAppSession_
 *   - MSG91's webhook calls doPost(e) directly (registered as this
 *     deployment's "Inbound Messages" URL)
 */

// ============================================================
// BLOCK MAIL RELAY ROUTING
// ============================================================
// Sheet "BlockMailRelays": Block | Relay URL | Shared Secret
// Optional - if the sheet doesn't exist, or a given Block has no row in
// it, email sending simply falls back to the central account exactly as
// it always has. This lets Blocks be onboarded one at a time (add a row
// once that Block's relay project is deployed) rather than needing all
// 15 working before any of this takes effect. See MailRelay.gs for the
// per-Block relay project this routes to.

const MAIL_RELAY_CONFIG = {
  SHEET_NAME: 'BlockMailRelays',
  CACHE_SECONDS: 1800
};

function getBlockRelayMap_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'block_relay_map_v1';
  const cached = cache.get(cacheKey);
  if (cached) {
    Logger.log('getBlockRelayMap_: serving from cache: ' + cached);
    return JSON.parse(cached);
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MAIL_RELAY_CONFIG.SHEET_NAME);
  Logger.log('getBlockRelayMap_: sheet "' + MAIL_RELAY_CONFIG.SHEET_NAME + '" found=' + !!sheet);
  const map = {};
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    Logger.log('getBlockRelayMap_: headers=' + JSON.stringify(headers));
    const idxBlock = headers.indexOf('Block');
    const idxUrl = headers.indexOf('Relay URL');
    const idxSecret = headers.indexOf('Shared Secret');
    Logger.log('getBlockRelayMap_: idxBlock=' + idxBlock + ', idxUrl=' + idxUrl + ', idxSecret=' + idxSecret);
    if (idxBlock !== -1 && idxUrl !== -1 && idxSecret !== -1) {
      values.slice(1).forEach(r => {
        const block = String(r[idxBlock] || '').trim();
        const url = String(r[idxUrl] || '').trim();
        const secret = String(r[idxSecret] || '').trim();
        if (block && url && secret) map[block.toLowerCase()] = { url: url, secret: secret };
      });
    }
  }
  Logger.log('getBlockRelayMap_: built map keys=' + JSON.stringify(Object.keys(map)));
  try { cache.put(cacheKey, JSON.stringify(map), MAIL_RELAY_CONFIG.CACHE_SECONDS); } catch (e) {}
  return map;
}

/** Run from the editor's function dropdown after adding/editing a BlockMailRelays row, for an instant refresh instead of waiting out the 30-minute cache. */
function clearBlockRelayCache() { requireEditorContext_(); return clearBlockRelayCache_(); } // Utilities.js - editor/menu entry point; code calls clearBlockRelayCache_ directly
function clearBlockRelayCache_() {
  CacheService.getScriptCache().remove('block_relay_map_v1');
  Logger.log('Block relay map cache cleared - next email send will re-read BlockMailRelays fresh.');
}

/**
 * Sends a short OTP-style email, routed through the given Block's own
 * relay (see MailRelay.gs) if one is configured in BlockMailRelays,
 * otherwise falling back to sending from the central account exactly as
 * before. A relay that's unreachable or errors out also falls back to
 * central sending rather than failing the request outright - a
 * mid-onboarding or temporarily broken relay should never be the reason
 * someone can't get their OTP. Returns true/false; never throws.
 */
function sendRoutedEmail_(block, to, subject, body) {
  const relay = block ? getBlockRelayMap_()[String(block).trim().toLowerCase()] : null;
  Logger.log('sendRoutedEmail_ for ' + to + ': block=' + JSON.stringify(block) + ', relay found=' + !!relay);
  if (relay) {
    try {
      const res = UrlFetchApp.fetch(relay.url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({ secret: relay.secret, to: to, subject: subject, body: body }),
        muteHttpExceptions: true
      });
      const parsed = JSON.parse(res.getContentText());
      if (parsed.status === 'success') {
        Logger.log('Sent via Block relay for "' + block + '".');
        return true;
      }
      Logger.log('Block relay for "' + block + '" returned an error, falling back to central account: ' + res.getContentText());
    } catch (e) {
      Logger.log('Block relay for "' + block + '" failed, falling back to central account: ' + e);
    }
  }
  try {
    MailApp.sendEmail({ to: to, subject: subject, body: body });
    Logger.log('Sent via central account for ' + to + '.');
    return true;
  } catch (e) {
    Logger.log('Central email send failed for ' + to + ': ' + e);
    return false;
  }
}

/**
 * Normalizes a WhatsApp/phone number for matching regardless of format
 * differences (with/without country code, +, spaces, dashes) - strips
 * everything except digits, then keeps just the last 10, since an Indian
 * mobile number is always 10 digits once any 91/+91 country-code prefix
 * is stripped off. Same normalize-to-comparable-form principle as
 * normalizeCode_ in MarksCode.gs, just for phone numbers instead of
 * School Codes.
 */
function normalizePhone_(phone) {
  const digits = String(phone || '').replace(/\D/g, '');
  return digits.slice(-10);
}

/**
 * Reverse lookup: normalized phone number -> { email, schoolCode } - built
 * once per cache window from Responders' WhatsAppNumber column, same
 * "prime once from a single sheet read, reuse for everyone" pattern as
 * getEmailRoleMap_. Powers the instant-verify path in doPost: a WhatsApp
 * message can only genuinely originate from the number that sent it, so a
 * match here is trusted as proof of that phone number, without making the
 * responder wait for and type back a separate OTP code.
 *
 * Column name is exactly "WhatsAppNumber" (no space) - adjust the
 * headers.indexOf() call below if your actual Responders header differs.
 */
function getWhatsAppNumberMap_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'whatsapp_number_map_v1';
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  const map = {};
  const ambiguousPhones = [];
  if (sheet) {
    const values = sheet.getDataRange().getValues();
    const headers = values[CONFIG.HEADER_ROW - 1];
    const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL); // findColumnIndexCI_ is in MarksCode.gs
    const idxWhatsApp = findColumnIndexCI_(headers, 'WhatsAppNumber');
    const idxSchool = findColumnIndexCI_(headers, 'UDISE_CODE');
    if (idxEmail !== -1 && idxWhatsApp !== -1) {
      values.slice(CONFIG.HEADER_ROW).forEach(r => {
        const phone = normalizePhone_(r[idxWhatsApp]);
        const email = String(r[idxEmail] || '').trim().toLowerCase();
        if (!phone || !email) return;
        if (!map[phone]) {
          map[phone] = { email: email, schoolCode: idxSchool !== -1 ? String(r[idxSchool] || '').trim() : '' };
        } else if (map[phone].email !== email) {
          // Same WhatsApp number recorded against two DIFFERENT emails -
          // genuinely ambiguous, not the normal "one row per teacher-per-
          // school" multi-school case (same phone AND same email on more
          // than one row, which is expected and fine). This project has
          // documented history of duplicate/pasted rows in Responders
          // producing exactly this. Silently picking whichever row came
          // first would authenticate "ConnectDIETChamba" as the WRONG person - a real
          // identity mix-up, not just a cosmetic data-quality issue - so
          // fail closed instead: mark it ambiguous below rather than guess.
          ambiguousPhones.push(phone);
        }
      });
    }
  }
  ambiguousPhones.forEach(phone => {
    Logger.log('getWhatsAppNumberMap_: WhatsApp number ending ' + phone + ' is recorded against more than one different email in Responders - refusing to auto-match it via "ConnectDIETChamba" until the duplicate row(s) are fixed.');
    map[phone] = { ambiguous: true };
  });
  try { cache.put(cacheKey, JSON.stringify(map), CONFIG.CACHE_SECONDS); } catch (e) {}
  return map;
}

/**
 * Consumes the one-time link sent by doPost's instant-verify path (see
 * "wa_continue_" cache entries there) - clicking that link is what
 * actually completes verification for BOTH channels: WhatsApp was already
 * trusted from the phone-number match, and successfully receiving +
 * clicking a link only ever delivered to the registered inbox is what
 * confirms Email possession too. Mints the exact same fresh Email +
 * WhatsApp verification tokens a live OTP flow would have produced, so
 * everything downstream (submitting a survey) works identically either
 * way. Reusable within its validity window (see CONTINUE_LINK_VALID_HOURS) -
 * clicking the same email link more than once just verifies again each
 * time, rather than only working once.
 */
const CONTINUE_LINK_VALID_HOURS = 2;

/**
 * Emails whose own "continue" links (instant-verify menu tap, Edit
 * Profile, Finish Registering, Change Email) never expire, no matter how
 * long ago they were sent (2026-09-08, requested live) - CacheService
 * (what CONTINUE_LINK_VALID_HOURS above relies on) has a hard 6-hour-per-
 * entry ceiling regardless of what duration you ask for, so genuinely
 * non-expiring needs a SEPARATE, persistent store instead:
 * storeContinueTokenPermanently_/verifyContinueToken below also write/read
 * PropertiesService (no TTL at all) for exactly this email, alongside the
 * normal CacheService entry every link still gets. This is a standing
 * bypass credential for whoever holds a link to this address - add more
 * emails sparingly, and remove one here immediately if it's no longer
 * needed. Same "deliberately NOT sheet-driven, short/rarely-changed list"
 * convention as MYDATA_RATE_LIMIT_EXEMPT_PHONES_ above.
 */
const NEVER_EXPIRE_CONTINUE_LINK_EMAILS_ = ['atulchamba@gmail.com'];

function isNeverExpireContinueLinkEmail_(email) {
  return NEVER_EXPIRE_CONTINUE_LINK_EMAILS_.indexOf(String(email || '').trim().toLowerCase()) !== -1;
}

/**
 * Permanent (no-TTL) companion store for a continue-token whose recipient
 * is in NEVER_EXPIRE_CONTINUE_LINK_EMAILS_ above - a no-op for every other
 * email. verifyContinueToken falls back to this once the normal
 * CacheService entry (capped at 6 hours no matter what
 * CONTINUE_LINK_VALID_HOURS says) has expired.
 */
function storeContinueTokenPermanently_(continueToken, dataObj) {
  if (!isNeverExpireContinueLinkEmail_(dataObj.email)) return;
  try {
    PropertiesService.getScriptProperties().setProperty('wa_continue_permanent_' + continueToken, JSON.stringify(dataObj));
  } catch (e) {
    Logger.log('storeContinueTokenPermanently_ failed for ' + dataObj.email + ': ' + e);
  }
}

function verifyContinueToken(continueToken) {
  if (!continueToken) return { valid: false };
  const cache = CacheService.getScriptCache();
  const key = 'wa_continue_' + continueToken;
  let raw = cache.get(key);
  if (!raw) {
    // Falls back to the permanent store (2026-09-08) - only ever populated
    // for NEVER_EXPIRE_CONTINUE_LINK_EMAILS_ above (storeContinueTokenPermanently_),
    // so this costs one wasted PropertiesService read for every OTHER
    // expired/invalid token, never a wasted write.
    raw = PropertiesService.getScriptProperties().getProperty('wa_continue_permanent_' + continueToken);
  }
  if (!raw) return { valid: false };

  const data = JSON.parse(raw);
  const email = String(data.email || '').trim().toLowerCase();
  if (!email) return { valid: false };

  const emailToken = Utilities.getUuid();
  cache.put('email_verified_token_' + emailToken, email, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);

  const waToken = Utilities.getUuid();
  cache.put('session_' + waToken, JSON.stringify({ status: 'verified', phone: normalizePhone_(data.phone), email: email }), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);

  // prefill is present on a "register <code> <name> <email>" link
  // (handleRegisterKeyword_) or an "Edit My Profile" link
  // (handleEditProfileTap_) - undefined for every other continue-link this
  // same function handles ("ConnectDIETChamba" menu taps, plain "register email"),
  // which resolves to null here exactly as if it had never been included.
  // isEdit is only ever true for the "Edit My Profile" case - see
  // Index.html's tryContinueTokenLogin_, which uses it to skip the "already
  // responded" duplicate check (expected/required for a second visit to
  // "Finish Registering") and to flag the eventual submission as an edit.
  logActivity_(ACTIVITY_TYPES.LOGIN_VERIFIED, { email: email, phone: normalizePhone_(data.phone) }); // Utilities.gs
  return { valid: true, email: email, emailToken: emailToken, waToken: waToken, roles: getRolesForEmail_(email), identity: getResponderIdentitySummary_(email), prefill: data.prefill || null, isEdit: !!data.isEdit };
}

/** Resets the rate-limit counter for this identifier once verification actually succeeds - a string of legitimate, successful logins should never trip the "too many attempts" block, only a string of attempts that never complete should. See checkAndRecordOtpAttempt_. */
function clearOtpAttempts_(purposePrefix, identifier) {
  const cache = CacheService.getScriptCache();
  const key = String(identifier || '').trim().toLowerCase();
  try {
    cache.remove(purposePrefix + '_attempts_' + key);
    cache.remove(purposePrefix + '_blocked_' + key);
  } catch (e) {}
}

/**
 * Keyed by the TOKEN itself (not by email) so that a second, unrelated
 * verification for the same address - a re-opened link, a second browser
 * tab, or a corporate email security scanner auto-visiting a mailed
 * continue-link - can never invalidate a still-live token from an earlier
 * verification. Mirrors getVerifiedWhatsAppSession_'s own per-token cache
 * key, which never had this problem. Previously keyed by email (one "current"
 * token per address, each new verification silently evicting the last),
 * which is what produced "Please verify your Email ID first" mid-session
 * even though the responder's own token had never expired - see
 * MarksIndex.html's tryContinueTokenLogin_ comment for the sibling bug this
 * looks like but isn't (that one was two logins racing in the SAME tab;
 * this is any two verifications for the same email, from anywhere).
 */
function isEmailVerified_(email, token) {
  if (!email || !token) return false;
  const cached = CacheService.getScriptCache().get('email_verified_token_' + token);
  return cached === String(email).trim().toLowerCase();
}

// ============================================================
// "REMEMBER THIS DEVICE" (opt-in, 12-hour skip-OTP) - shared across every
// app in this project (Survey Engine, Marks Collection, and any future
// app), since they all verify identity the same way (Email + WhatsApp
// OTP) against the same Responders roster. Sheet "DeviceTokens" (central
// spreadsheet): Token | Email | Phone | Issued At | Expires At.
// ============================================================

const DEVICE_TOKEN_CONFIG = {
  SHEET_NAME: 'DeviceTokens',
  VALID_HOURS: 12
};

function getOrCreateDeviceTokensSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DEVICE_TOKEN_CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DEVICE_TOKEN_CONFIG.SHEET_NAME);
    sheet.appendRow(['Token', 'Email', 'Phone', 'Issued At', 'Expires At']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Issues a "remember this device" token - ONLY succeeds if the caller can
 * prove they've already completed verification in the current session
 * (the same tokens verifyContinueToken or verifyDeviceToken already
 * issued) - this is what stops anyone from minting a token for an
 * email/number they don't actually control. Called automatically by both
 * apps the moment verification succeeds, not opt-in.
 */
function issueDeviceToken(email, emailVerifyToken, whatsappSessionToken) {
  const addr = String(email || '').trim().toLowerCase();
  if (!isEmailVerified_(addr, emailVerifyToken)) {
    return { status: 'error', message: 'Email not verified.' };
  }
  const waSession = getVerifiedWhatsAppSession_(whatsappSessionToken, addr);
  if (!waSession) {
    return { status: 'error', message: 'WhatsApp not verified.' };
  }

  ensureDeviceTokenCleanupTriggerInstalled_();

  const token = Utilities.getUuid();
  const sheet = getOrCreateDeviceTokensSheet_();
  const now = new Date();
  const expires = new Date(now.getTime() + DEVICE_TOKEN_CONFIG.VALID_HOURS * 60 * 60 * 1000);
  sheet.appendRow([token, addr, '+' + waSession.phone, now, expires]);
  return { status: 'success', token: token, expiresAt: expires.toISOString() };
}

/**
 * Validates a "remembered device" token from a returning browser. On
 * success, mints fresh short-lived Email+WhatsApp verification tokens
 * exactly as if the responder had just completed both OTP steps live -
 * everything downstream (submitting surveys, entering marks, any future
 * app) works identically either way, since it's the same cache entries
 * isEmailVerified_/getVerifiedWhatsAppSession_ already check.
 *
 * Returns { valid: false } for a missing, unrecognized, or expired token -
 * callers should silently fall back to the normal OTP flow in that case,
 * not show an error; a "remember device" token failing quietly is exactly
 * as if the responder had simply never opted in.
 */
function verifyDeviceToken(token) {
  if (!token) return { valid: false };
  const sheet = getOrCreateDeviceTokensSheet_();
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxToken = headers.indexOf('Token');
  const idxEmail = headers.indexOf('Email');
  const idxPhone = headers.indexOf('Phone');
  const idxExpires = headers.indexOf('Expires At');
  if (idxToken === -1 || idxEmail === -1 || idxExpires === -1) return { valid: false };

  const row = values.slice(1).find(r => String(r[idxToken]).trim() === String(token).trim());
  if (!row) return { valid: false };

  const expires = new Date(row[idxExpires]);
  if (!(expires instanceof Date) || isNaN(expires.getTime()) || expires < new Date()) return { valid: false };

  const email = String(row[idxEmail]).trim().toLowerCase();
  const phone = idxPhone !== -1 ? String(row[idxPhone] || '').trim().replace(/^\+/, '') : '';

  const emailToken = Utilities.getUuid();
  CacheService.getScriptCache().put('email_verified_token_' + emailToken, email, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);

  const waToken = Utilities.getUuid();
  CacheService.getScriptCache().put('session_' + waToken, JSON.stringify({ status: 'verified', phone: phone, email: email }), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);

  return { valid: true, email: email, emailToken: emailToken, waToken: waToken, roles: getRolesForEmail_(email), identity: getResponderIdentitySummary_(email) };
}

/** Deletes this one device's token from the sheet - call when the responder explicitly clicks "Forget this device". The client should clear its own localStorage regardless of whether this succeeds. */
function forgetDeviceToken(token) {
  if (!token) return;
  try {
    const sheet = getOrCreateDeviceTokensSheet_();
    const values = sheet.getDataRange().getValues();
    const idxToken = values[0].indexOf('Token');
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][idxToken]).trim() === String(token).trim()) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
  } catch (e) {}
}

/**
 * Optional maintenance - deletes expired rows from DeviceTokens so it
 * doesn't grow indefinitely. NOT required for correctness (verifyDeviceToken
 * already rejects expired tokens regardless of whether the row still
 * exists) - safe to run manually now and then from the editor's function
 * dropdown, or wire to a daily time-driven trigger if you'd rather it run
 * automatically.
 */
function cleanupExpiredDeviceTokens(e) { requireTriggerOrEditor_(e); return cleanupExpiredDeviceTokens_(); } // Utilities.js - trigger handler; code calls cleanupExpiredDeviceTokens_ directly
function cleanupExpiredDeviceTokens_() {
  const sheet = getOrCreateDeviceTokensSheet_();
  const values = sheet.getDataRange().getValues();
  const idxExpires = values[0].indexOf('Expires At');
  if (idxExpires === -1) return;
  const now = new Date();
  let deleted = 0;
  for (let i = values.length - 1; i >= 1; i--) {
    const expires = new Date(values[i][idxExpires]);
    if (!(expires instanceof Date) || isNaN(expires.getTime()) || expires < now) {
      sheet.deleteRow(i + 1);
      deleted++;
    }
  }
  Logger.log('cleanupExpiredDeviceTokens: removed ' + deleted + ' expired row(s).');
}

/**
 * Wires cleanupExpiredDeviceTokens to run automatically once a day -
 * without this, DeviceTokens only ever grows (every "remember this device"
 * opt-in across every app adds a row, nothing ever removes one), and
 * verifyDeviceToken does a full uncached scan of this sheet on EVERY page
 * load for any returning device - the more rows pile up, the slower every
 * app's page load gets for everyone, not just heavy users. Safe to run more
 * than once - checks for an existing trigger first rather than stacking
 * duplicates. Run this ONCE from the Apps Script editor's function dropdown
 * (or `clasp run installDeviceTokenCleanupTrigger`); clasp push alone only
 * uploads code, it doesn't execute anything. No trailing underscore, unlike
 * most helpers in this file - a trailing "_" hides a function from the
 * editor's function dropdown entirely, and this one needs to be pickable
 * there to be run manually.
 */
function installDeviceTokenCleanupTrigger() {
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'cleanupExpiredDeviceTokens');
  if (already) {
    Logger.log('installDeviceTokenCleanupTrigger: trigger already exists, nothing to do.');
    return;
  }
  ScriptApp.newTrigger('cleanupExpiredDeviceTokens').timeBased().everyDays(1).atHour(3).create();
  Logger.log('installDeviceTokenCleanupTrigger: daily trigger installed (runs around 3am).');
}

/**
 * Self-healing fallback for installDeviceTokenCleanupTrigger, called from
 * issueDeviceToken below - so DeviceTokens still gets a working cleanup
 * trigger even if nobody ever ran the manual step above. Only actually
 * calls ScriptApp.getProjectTriggers()/installDeviceTokenCleanupTrigger()
 * ONCE (a real API call, not free) by remembering success in a Script
 * Property; every later issueDeviceToken call just checks that cheap flag
 * and returns immediately. Failures (e.g. this execution context somehow
 * lacks the trigger-creation scope) are logged and swallowed - this must
 * never block the actual device-token issuance it's piggybacking on.
 */
function ensureDeviceTokenCleanupTriggerInstalled_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('DEVICE_TOKEN_CLEANUP_TRIGGER_INSTALLED') === '1') return;
  try {
    installDeviceTokenCleanupTrigger();
    props.setProperty('DEVICE_TOKEN_CLEANUP_TRIGGER_INSTALLED', '1');
  } catch (e) {
    Logger.log('ensureDeviceTokenCleanupTriggerInstalled_ failed (will retry on a later call): ' + e);
  }
}

const OTP_RATE_LIMIT = {
  MAX_ATTEMPTS: 3,       // the 3rd attempt is blocked, not the 4th - "clicking three times" is what triggers the block
  BLOCK_SECONDS: 600,    // 10 minutes
  WINDOW_SECONDS: 600    // attempts reset if no further attempt happens within 10 minutes of the last one
};

/**
 * Phone numbers (normalizePhone_'d form - last 10 digits, no country code)
 * that never trip the "ConnectDIETChamba" 3-strikes/10-minute rate limit - for known
 * admin/developer numbers doing repeated live testing, where hitting the
 * same anti-spam limit real responders are meant to hit is just friction,
 * not a safeguard. Add more numbers by appending to this array; no other
 * code changes needed. Deliberately NOT sheet-driven (unlike BlockMailRelays)
 * since this is expected to stay a short, rarely-changed list.
 */
const MYDATA_RATE_LIMIT_EXEMPT_PHONES_ = ['9418495765', '9418472458'];

// Short org-identity header (2026-09-05) for interactive WhatsApp list
// messages (sendListMessage_'s headerText) - the same "District Institute
// of Education and Training / Chamba, Himachal Pradesh" brand every web
// app's own org-header shows (Index.html etc.), shortened to fit a WhatsApp
// list header's own character limit rather than the full name.
const DIET_HEADER_TEXT_ = 'DIET Chamba';

/**
 * Shared rate limiter for both Email OTP sends (keyed by email address) and
 * WhatsApp OTP sends (keyed by session token, from doPost - see there).
 * Enforced server-side via CacheService, NOT just client-side counters, so
 * reloading the page or opening a new tab can't reset the limit - the
 * block genuinely lives for 10 minutes regardless of what the browser does.
 *
 * On the attempt that reaches OTP_RATE_LIMIT.MAX_ATTEMPTS (the 3rd), this
 * sets the block flag and returns blocked:true INSTEAD of letting that
 * attempt's OTP go out - so a responder gets exactly 2 real sends before
 * being blocked, not 3.
 *
 * Returns { blocked: false } to proceed normally, or
 * { blocked: true, status: 'blocked', message: '...' } to stop immediately -
 * callers should return the object as-is when blocked is true.
 */
function checkAndRecordOtpAttempt_(purposePrefix, identifier) {
  const cache = CacheService.getScriptCache();
  const key = String(identifier || '').trim().toLowerCase();
  const blockedKey = purposePrefix + '_blocked_' + key;
  const attemptsKey = purposePrefix + '_attempts_' + key;
  const blockedMessage = 'Too many attempts. Please retry after 10 minutes.';

  // The cached value under blockedKey is the actual unblock TIMESTAMP (ms
  // since epoch), not just a flag - this is what lets remainingSeconds
  // reflect real elapsed time instead of always restarting at the full
  // 10 minutes on every check (e.g. the responder reopening the page and
  // re-entering the same email/re-triggering the same WhatsApp session).
  const existingBlock = cache.get(blockedKey);
  if (existingBlock) {
    const unblockAt = Number(existingBlock) || 0;
    const remainingSeconds = Math.max(1, Math.ceil((unblockAt - Date.now()) / 1000));
    return { blocked: true, status: 'blocked', message: blockedMessage, remainingSeconds: remainingSeconds };
  }

  const attempts = Number(cache.get(attemptsKey) || '0') + 1;
  if (attempts >= OTP_RATE_LIMIT.MAX_ATTEMPTS) {
    const unblockAt = Date.now() + OTP_RATE_LIMIT.BLOCK_SECONDS * 1000;
    try {
      cache.put(blockedKey, String(unblockAt), OTP_RATE_LIMIT.BLOCK_SECONDS);
      cache.remove(attemptsKey);
    } catch (e) {}
    return { blocked: true, status: 'blocked', message: blockedMessage, remainingSeconds: OTP_RATE_LIMIT.BLOCK_SECONDS };
  }

  try { cache.put(attemptsKey, String(attempts), OTP_RATE_LIMIT.WINDOW_SECONDS); } catch (e) {}
  return { blocked: false };
}

/**
 * Un-does checkAndRecordOtpAttempt_'s attempt-increment for ONE call, when
 * the thing that attempt was gating - actually sending the email via
 * sendRoutedEmail_ - turned out to fail for infrastructure reasons (Block
 * relay AND central MailApp both down) rather than user error. Without
 * this, a blameless user can burn through their whole attempt budget and
 * land in the 10-minute block purely because of a transient sending outage,
 * with no real attempt of theirs having actually delivered anything. Only
 * ever relevant for a non-blocked attempt (checkAndRecordOtpAttempt_ never
 * calls sendRoutedEmail_ in the first place for the attempt that trips the
 * block itself, so there's nothing to refund in that case). Safe no-op if
 * the attempts key already expired or was never set.
 */
function refundOtpAttempt_(purposePrefix, identifier) {
  const cache = CacheService.getScriptCache();
  const key = String(identifier || '').trim().toLowerCase();
  const attemptsKey = purposePrefix + '_attempts_' + key;
  try {
    const current = Number(cache.get(attemptsKey) || '0');
    if (current <= 1) {
      cache.remove(attemptsKey);
    } else {
      cache.put(attemptsKey, String(current - 1), OTP_RATE_LIMIT.WINDOW_SECONDS);
    }
  } catch (e) {}
}

// ============================================================
// WHATSAPP VERIFICATION (MSG91 user-initiated session - see setup notes above)
// ============================================================

function getWhatsAppProps_() {
  const p = PropertiesService.getScriptProperties();
  return { authkey: p.getProperty('MSG91_AUTHKEY'), integratedNumber: p.getProperty('MSG91_INTEGRATED_NUMBER') };
}

function getBusinessNumber() {
  return getWhatsAppProps_().integratedNumber || '';
}

/**
 * Returns the verified WhatsApp session for this token, or null. Every
 * session carries the email it was issued for (verifyContinueToken/
 * verifyDeviceToken), and a session only counts for THAT email - otherwise
 * any live session would pass alongside anyone else's email token. A
 * session issued before this binding existed has no email yet; it's bound
 * to the first verified email that uses it, then treated like any other.
 * Callers must check isEmailVerified_ for the same email first.
 */
function getVerifiedWhatsAppSession_(token, email) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const raw = cache.get('session_' + token);
  if (!raw) return null;
  const session = JSON.parse(raw);
  if (session.status !== 'verified') return null;
  const addr = String(email || '').trim().toLowerCase();
  if (!addr) return null;
  if (session.email && session.email !== addr) return null;
  if (!session.email) {
    session.email = addr;
    cache.put('session_' + token, JSON.stringify(session), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);
  }
  return session;
}

/**
 * The Survey app's ENTIRE entry point - no web app link is ever shared
 * with responders. Everything begins with them spontaneously messaging
 * "ConnectDIETChamba" from their own WhatsApp number, with no prior browser session
 * to correlate to at all (unlike the "start <token>" flow, which assumes
 * a page was already open and waiting).
 *
 * Rate-limited by PHONE NUMBER (not a session token, since none exists
 * yet at this point) - same checkAndRecordOtpAttempt_ 3-strikes/10-minute
 * mechanism used everywhere else, just keyed differently here.
 *
 * On a match: sends a one-time link to that person's REGISTERED email
 * (routed through their own Block's mail relay, same as any other OTP
 * email - see sendRoutedEmail_) pointing at the base picker URL (no
 * specific survey - "ConnectDIETChamba" doesn't say which one, so they land on the
 * picker already verified and choose from there). Clicking that link is
 * what actually completes verification for BOTH channels - see
 * verifyContinueToken in this file, and tryContinueTokenLogin_ in
 * Index.html, which also immediately issues a "remembered device" token
 * (kept alive for as long as that browser tab stays open) so picking a
 * SPECIFIC survey afterward (a full page navigation) doesn't require
 * messaging "ConnectDIETChamba" all over again.
 *
 * On no match: there is no fallback here (unlike the old button-driven
 * flow, there's no waiting browser session to fall back into an OTP
 * screen for) - just a "Register" menu (see sendListMessage_ below).
 *
 * 2026-08-30: no longer mints/sends the continue-link itself. Instead sends
 * an interactive WhatsApp LIST message (the "ConnectDIETChamba" QR code's whole point -
 * see showMyDataQrCode) offering Fill a Survey/Enter Marks/Edit My
 * Profile/Change My Email (or just Register, for an unmatched number) -
 * doPost routes the tap on whichever row they pick to
 * handleMenuAppLink_/handleEditProfileTap_/promptForChangeEmailInput_ below,
 * each of which mints and emails its OWN continue-link pointed at the right
 * destination, same two-factor completion as before, just deferred until
 * the responder has actually chosen where they're going.
 */
function handleMyDataKeyword_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  if (!MYDATA_RATE_LIMIT_EXEMPT_PHONES_.includes(normalizedPhone)) {
    const rateLimit = checkAndRecordOtpAttempt_('mydata_keyword', normalizedPhone);
    if (rateLimit.blocked) {
      sendSessionMessage_(phone, rateLimit.message);
      return jsonOut_({ ok: true, note: 'rate limited' });
    }
  }

  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (matched && matched.ambiguous) {
    sendSessionMessage_(phone,
      'This WhatsApp number is linked to more than one account in our records, so we can\'t safely tell which one is yours. ' +
      'Please contact Atul Mahajan, DIET Chamba @ 78762 48058 to get this fixed.');
    return jsonOut_({ ok: true, note: 'connectdietchamba: ambiguous number' });
  }

  if (!matched) {
    sendListMessage_(phone,
      'This WhatsApp number isn\'t registered with ' + CONFIG.APP_TITLE + ' yet. Tap below to get started.',
      DIET_HEADER_TEXT_,
      [{ id: 'register', title: 'Register', description: 'Create your account to get started' }],
      DIET_HEADER_TEXT_
    );
    return jsonOut_({ ok: true, note: 'connectdietchamba: unrecognized number, sent register menu' });
  }

  // Grouped into labeled sections (2026-09-05, "organize this menu and
  // make it more attractive") rather than one flat list - Submit/View/My
  // Account/Admin/Close, each with a one-line description per row so a
  // responder knows what a row does before tapping it.
  const sections = [
    {
      title: 'Submit',
      rows: [
        { id: 'survey', title: 'Submit Data', description: 'Fill a data collection form' },
        { id: 'marks', title: 'Submit Exam Marks', description: 'Enter student marks for an exam' }
      ]
    },
    {
      title: 'View',
      rows: [
        { id: 'reports', title: 'Performance Reports', description: 'Student marks by class, compared across exams' }
      ]
    },
    {
      title: 'My Account',
      rows: [
        { id: 'editprofile', title: 'Edit My Profile', description: 'Update your Designation, School, or other details' },
        { id: 'changeemail', title: 'Change My Email', description: 'Update the email linked to your account' },
        // Same 'register' id/handler the "unrecognized number" menu above
        // offers (promptForRegisterInput_) - reused as-is rather than a
        // separate flow. For THIS phone's own number it will just hit
        // handleRegisterKeyword_'s existing "already registered" guard and
        // reply accordingly - the useful case is a responder who wants to
        // register someone ELSE (e.g. a colleague without their own WhatsApp
        // access yet), typing that person's details when prompted.
        { id: 'register', title: 'Register Me', description: 'Register yourself or a colleague' }
      ]
    }
  ];
  // Survey Creator/Super User only - same role gate as the web Picker's own
  // Builder section (Index.html's tryContinueTokenLoginOnPicker_).
  // "Form Builder" (2026-08-30) links straight to the Builder app
  // (handleMenuAppLink_ with {app:'builder'} below) - Builder itself is
  // still the same multi-field create/edit UI, just reached in one tap now
  // instead of only via the base picker page's own Builder section.
  // "Survey Engine Menu" opens the WhatsApp Admin Menu (handleAdminMenuTap_
  // below), a chat equivalent of the Sheets "Survey Engine" custom menu
  // (onOpen, Utilities.gs) - cache clears, rate-limit resets, and read-only
  // reports - so routine admin tasks don't require opening the spreadsheet
  // at all. Verify Responses is NOT reachable from either of these - still
  // only via the base picker page, same as before.
  if (matchesRole_(['Survey Creator', 'Super User'], getRolesForEmail_(matched.email))) {
    sections.push({
      title: 'Admin',
      rows: [
        { id: 'formbuilder', title: 'Exam/Form Creator', description: 'Create or edit Exams and Data Collection forms' },
        { id: 'home', title: 'Data Collection Engine', description: 'Admin tools: caches, rate limits, reports' }
      ]
    });
  }
  // No-op exit row - WhatsApp lists have no native "cancel", so this just
  // closes out politely (doPost's 'quit' case below) rather than leaving
  // the responder wondering if not tapping anything was enough. Its own
  // trailing section so it reads as a clear "done" option rather than
  // being buried inside My Account.
  sections.push({ title: 'Close', rows: [{ id: 'quit', title: 'Quit', description: 'Close this menu' }] });

  sendListMessage_(phone, 'Welcome back! What would you like to do?', 'Main Menu', sections, DIET_HEADER_TEXT_);
  return jsonOut_({ ok: true, note: 'connectdietchamba: sent menu' });
}

/**
 * Shared tail for the WhatsApp menu's "Fill a Survey"/"Enter Marks" taps
 * (sendListMessage_'s rows, routed by doPost) - mints and emails the same
 * kind of instant-verify continue-link handleMyDataKeyword_ used to send
 * unconditionally before the menu existed, just deferred until the
 * responder actually picks a destination. `appParam` is '' for the base
 * survey picker ("Fill a Survey") or 'marks' for the Marks Collection app
 * ("Enter Marks") - see doGet's `app` routing, SurveysCode.gs.
 *
 * Re-derives `matched` from getWhatsAppNumberMap_ rather than trusting
 * anything carried over from the earlier "ConnectDIETChamba" message, since the tap
 * arrives as its own separate webhook call with no memory of that one -
 * cheap either way, that map is cached.
 */
/**
 * `queryParams` is a plain {key: value} object safely encoded onto the
 * continue-link's query string, ahead of `continue=<token>` - e.g. {} for
 * the base survey picker, {app:'marks'} for the Marks Collection landing
 * page, {survey:'<id>'} to land straight on one specific survey, or
 * {app:'marks', exam:'<id>'} to land on Marks Collection with that exam
 * pre-selected (see doGet's `app`/`survey`/`exam` routing, SurveysCode.gs -
 * the exam preselect is the SAME `?app=marks&exam=<id>` pattern the web
 * Picker's own per-exam links already used before this WhatsApp menu
 * existed, not a new mechanism).
 */
/**
 * Human-readable description of where a handleMenuAppLink_ email's link
 * actually leads (2026-08-31) - every destination it serves (the base
 * picker, one specific survey, base Marks Collection, one specific exam,
 * the Survey Builder) previously shared one generic "tap this link to
 * continue" email with no indication of what was on the other end. Falls
 * back to a generic label if the survey/exam named in queryParams can't be
 * found (e.g. deactivated between the tap and the email being composed) -
 * the link itself still works or fails on its own merits either way, this
 * is purely about what the email SAYS.
 */
function describeMenuAppLink_(queryParams) {
  const q = queryParams || {};
  if (q.survey) {
    const def = getSurveyDefinition(q.survey); // SurveysCode.gs - cached
    return (def && def.found && def.name) ? 'the "' + def.name + '" data collection' : 'a data collection';
  }
  if (q.exam) {
    const exam = getActiveExams().find(function (e) { return e.examId === q.exam; }); // Markscode.gs
    return exam ? 'entering marks for "' + exam.name + '"' : 'Marks Collection';
  }
  if (q.app === 'marks') return 'Marks Collection (Enter Marks)';
  if (q.app === 'reports') return 'Student Performance Reports';
  if (q.app === 'builder') return 'the Exam/Form Creator';
  return 'the data collection picker (Submit a Form)';
}

function handleMenuAppLink_(phone, queryParams) {
  // No rate-limit check here (2026-08-30 fix) - this is always a downstream
  // hop from a menu handleMyDataKeyword_ already sent, which is itself
  // rate-limited under the SAME 'mydata_keyword' key. Checking again here
  // (and in every other downstream tap handler below) meant a single
  // legitimate 3-hop journey - ConnectDIETChamba -> "Fill a Survey" -> one specific
  // survey - burned all 3 attempts and got the responder blocked on the
  // final tap, the one that actually sends the useful link, every time.
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'menu tap: no longer matched' });
  }

  const block = matched.schoolCode ? getSchoolMeta_(matched.schoolCode).block : ''; // getSchoolMeta_ is in MarksCode.gs
  const continueToken = Utilities.getUuid();
  const continueData = { email: matched.email, phone: phone };
  CacheService.getScriptCache().put('wa_continue_' + continueToken, JSON.stringify(continueData), CONTINUE_LINK_VALID_HOURS * 60 * 60);
  storeContinueTokenPermanently_(continueToken, continueData);

  const query = Object.keys(queryParams || {}).map(k => encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]) + '&').join('');
  const link = ScriptApp.getService().getUrl() + '?' + query + 'continue=' + encodeURIComponent(continueToken);
  const destination = describeMenuAppLink_(queryParams);
  const emailSent = sendRoutedEmail_(block, matched.email,
    'Continue to ' + destination + ' - ' + CONFIG.APP_TITLE,
    'Your WhatsApp number is recognized. This link takes you to ' + destination + ':\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours, and you can use it more than once during that time.\n\n' +
    'If you did not request this, you can ignore this email.'
  );
  if (!emailSent) refundOtpAttempt_('mydata_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment

  sendSessionMessage_(phone, emailSent
    ? 'Thanks! We recognized your WhatsApp number. Check your registered email (' + matched.email + ') for a link to continue.'
    : 'We recognized your WhatsApp number, but could not send the confirmation email right now. Please try again in a moment.');

  return jsonOut_({ ok: true, note: emailSent ? 'menu tap: instant-verify email sent' : 'menu tap: email send failed' });
}

/**
 * WhatsApp list row title/description limits (WhatsApp Cloud API: 24 chars
 * for a row title, 72 for its description, 10 rows total per list) - keeps
 * a long Survey/Exam Title from getting silently rejected by MSG91. Not
 * used at all for names already inside these limits (the overwhelmingly
 * common case).
 */
const WHATSAPP_LIST_MAX_ROWS_ = 10;
function truncateForWhatsApp_(text, maxLen) {
  const s = String(text || '');
  return s.length > maxLen ? s.slice(0, maxLen - 1) + '…' : s;
}

/**
 * "Fill a Survey" tap (sendListMessage_'s top-level menu, handleMyDataKeyword_) -
 * 2026-08-30: instead of a single link to the survey picker page, sends a
 * SECOND interactive list naming each individual eligible-and-open survey
 * by name, collected live from the Surveys sheet (listActiveSurveys,
 * SurveysCode.gs - the exact same Active+Last Date filter, and Register-
 * survey exclusion, the web Picker itself already uses) and narrowed to
 * this responder's own Designation/Role via each survey's own
 * audienceRoles (listActiveSurveys itself, 2026-08-31 - see its own
 * comment for why not getSurveyDefinition) - a survey nobody at this
 * responder's Designation could open anyway isn't worth a scarce WhatsApp
 * list row. Tapping a specific survey there routes to handleSurveyLinkTap_
 * below, which mints the SAME kind of continue-link as before, just
 * pointed straight at that one survey instead of the picker.
 *
 * Falls back to the old single-link behavior (handleMenuAppLink_ with no
 * survey preselected) when there are more eligible surveys than a WhatsApp
 * list can hold (WHATSAPP_LIST_MAX_ROWS_) or none at all match this
 * responder - the picker page itself has no such row-count limit, so it's
 * still a perfectly good fallback either way.
 */
function handleSurveyMenuTap_(phone) {
  // No rate-limit check here - see handleMenuAppLink_'s comment; this is a
  // downstream hop from the ConnectDIETChamba menu, already rate-limited there.
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'survey menu tap: no longer matched' });
  }

  const responderRoles = getRolesForEmail_(matched.email); // Utilities.gs
  const eligible = listActiveSurveys() // SurveysCode.gs - already excludes "Finish Registering", filters Active + Last Date, AND now (2026-08-31) carries audienceRoles off the same single sheet read - avoids calling getSurveyDefinition (a full separate Surveys-sheet read) once PER active survey just to filter this list
    .filter(s => !s.audienceRoles || s.audienceRoles.length === 0 || matchesRole_(s.audienceRoles, responderRoles)); // Utilities.gs

  if (eligible.length === 0) {
    sendSessionMessage_(phone, 'No data collections are currently open for you. Message "ConnectDIETChamba" again any time to check.');
    return jsonOut_({ ok: true, note: 'survey menu tap: none eligible' });
  }
  if (eligible.length > WHATSAPP_LIST_MAX_ROWS_) {
    return handleMenuAppLink_(phone, {}); // too many to list individually - fall back to the picker page link
  }

  // Row `id` carries only a short index ("sv:0", "sv:1", ...), NOT the real
  // SurveyID (2026-08-30 fix) - live-tested proof (a real MSG91 payload for
  // an exam tap) showed WhatsApp/MSG91 truncates the interactive row `id`
  // field far more aggressively than title/description (an 8-character
  // examId already came back cut short), so embedding anything but a tiny
  // fixed-width value there isn't safe. The actual SurveyID list is cached
  // here, keyed by phone, for handleSurveyLinkTap_ to resolve the tapped
  // index back to a real SurveyID - same TTL/key pattern as wa_awaiting_.
  CacheService.getScriptCache().put('wa_survey_menu_' + normalizedPhone, JSON.stringify(eligible.map(s => s.surveyId)), 10 * 60);
  // Row title = Survey Name, row description = Title (2026-09-05) - the two
  // raw fields kept separate on `s` (listActiveSurveys, SurveysCode.gs)
  // specifically for this, rather than the merged Title-preferring `s.name`
  // both used to show identically on both lines. Falls back to Survey Name
  // again if Title is blank, so the description line is never empty.
  sendListMessage_(phone, 'Which data collection would you like to fill?', 'Data Collection Menu', eligible.map((s, i) => ({
    id: 'sv:' + i,
    title: truncateForWhatsApp_(s.surveyName || s.name, 24),
    description: truncateForWhatsApp_(s.title || s.surveyName, 72)
  })), DIET_HEADER_TEXT_);
  return jsonOut_({ ok: true, note: 'survey menu tap: sent survey list' });
}

/**
 * Tap on one specific survey row from handleSurveyMenuTap_'s list -
 * `indexStr` is the short index from that list's row id, resolved back to a
 * real SurveyID via the cache entry that list stored (see its own comment).
 * A miss (cache expired, or a stale tap on a menu sent more than 10 minutes
 * ago) bounces back to "message ConnectDIETChamba again" rather than guessing.
 */
function handleSurveyLinkTap_(phone, indexStr) {
  const normalizedPhone = normalizePhone_(phone);
  const raw = CacheService.getScriptCache().get('wa_survey_menu_' + normalizedPhone);
  const surveyId = raw ? JSON.parse(raw)[Number(indexStr)] : null;
  if (!surveyId) {
    sendSessionMessage_(phone, 'That menu has expired. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'survey link tap: menu cache expired/missing' });
  }
  return handleMenuAppLink_(phone, { survey: surveyId });
}

/**
 * "Enter Marks" tap - same idea as handleSurveyMenuTap_ above, but for
 * Exams (getActiveExams, Markscode.gs - already filters Active + Last
 * Date). Narrowed to this responder's own Designation/Role via
 * examEligible_ (Markscode.gs) - the SAME Designation gate getMarksGrid/
 * saveMarksGrid enforce authoritatively once landed, so nothing here is a
 * new access rule, just an earlier, friendlier filter. Deliberately does
 * NOT also apply examLocationEligible_'s School/Block/Cluster/Class gate -
 * that needs a specific Class actually selected first (which happens
 * inside Marks Collection itself, after landing, same as it always has),
 * not something resolvable from a phone number alone; a wrongly-listed
 * exam still gets correctly refused once they actually pick a Class there.
 *
 * Tapping a specific exam routes to handleExamLinkTap_ below, which reuses
 * the SAME `?app=marks&exam=<id>` pre-select the web Picker's own per-exam
 * links already relied on (see doGet, SurveysCode.gs) - MarksIndex.html
 * auto-selects it once the exam list loads post-verification, no new
 * client-side wiring needed.
 */
function handleExamMenuTap_(phone) {
  // No rate-limit check here - see handleMenuAppLink_'s comment; this is a
  // downstream hop from the ConnectDIETChamba menu, already rate-limited there.
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'exam menu tap: no longer matched' });
  }

  const scope = getRoleScope_(matched.email); // Markscode.gs
  const eligible = getActiveExams().filter(exam => examEligible_(scope, exam)); // Markscode.gs

  if (eligible.length === 0) {
    sendSessionMessage_(phone, 'No exams are currently open for you to enter marks for. Message "ConnectDIETChamba" again any time to check.');
    return jsonOut_({ ok: true, note: 'exam menu tap: none eligible' });
  }
  if (eligible.length > WHATSAPP_LIST_MAX_ROWS_) {
    return handleMenuAppLink_(phone, { app: 'marks' }); // too many to list individually - fall back to the plain Marks Collection landing link
  }

  // Row `id` carries only a short index ("ex:0", "ex:1", ...), NOT the real
  // Exam ID - see handleSurveyMenuTap_'s comment for why (live-confirmed:
  // WhatsApp/MSG91 truncates the row `id` field down to a handful of
  // characters, well short of a real Exam ID like "4nd Term Test 4 2026-27").
  CacheService.getScriptCache().put('wa_exam_menu_' + normalizedPhone, JSON.stringify(eligible.map(exam => exam.examId)), 10 * 60);
  // Row title = Exam Name, row description = Title (2026-09-05) - the two
  // raw fields kept separate on `exam` (getActiveExams, Markscode.gs)
  // specifically for this, rather than the merged Title-preferring
  // `exam.name` both used to show identically on both lines. Falls back to
  // Exam Name again if Title is blank, so the description line is never empty.
  sendListMessage_(phone, 'Which exam would you like to enter marks for?', 'Exam Menu', eligible.map((exam, i) => ({
    id: 'ex:' + i,
    title: truncateForWhatsApp_(exam.examName, 24),
    description: truncateForWhatsApp_(exam.title || exam.examName, 72)
  })), DIET_HEADER_TEXT_);
  return jsonOut_({ ok: true, note: 'exam menu tap: sent exam list' });
}

/**
 * Tap on one specific exam row from handleExamMenuTap_'s list - `indexStr`
 * is the short index from that list's row id, resolved back to a real Exam
 * ID via the cache entry that list stored (see handleSurveyLinkTap_'s
 * twin comment).
 */
function handleExamLinkTap_(phone, indexStr) {
  const normalizedPhone = normalizePhone_(phone);
  const raw = CacheService.getScriptCache().get('wa_exam_menu_' + normalizedPhone);
  const examId = raw ? JSON.parse(raw)[Number(indexStr)] : null;
  if (!examId) {
    sendSessionMessage_(phone, 'That menu has expired. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'exam link tap: menu cache expired/missing' });
  }
  return handleMenuAppLink_(phone, { app: 'marks', exam: examId });
}

/**
 * "Edit My Profile" tap (sendListMessage_'s menu, handleMyDataKeyword_) -
 * the ONLY entry point into "Finish Registering" for someone who ALREADY
 * has a Responders row; everyone else reaches it via handleRegisterKeyword_
 * instead. Sends the same kind of instant-verify continue-link as
 * handleMenuAppLink_, but pointed at "Finish Registering", pre-filled from
 * this person's OWN current Responders row (buildProfileEditPrefill_,
 * RegisterCode.gs) instead of a blank form.
 *
 * `isEdit: true` rides along in the SAME wa_continue_ cache entry as
 * `prefill` (see verifyContinueToken) - submitSurveyResponse (SurveysCode.gs)
 * later re-checks that flag independently, server-side, against its own
 * cache read (never trusting a client-sent flag) to let a re-submission
 * from an already-registered email through the survey's normal "one row
 * per email" guard at all, and to apply the Name/Subjects/Classes half of
 * the split-approval design immediately rather than waiting on a senior -
 * see submitSurveyResponse's isProfileEditSubmission branch, and
 * applyProfileEditApproval_ (RegisterCode.gs) for the Designation/Role/
 * School half, which still waits for approval.
 *
 * Deliberately single-row-only (2026-08-30) - see buildProfileEditPrefill_'s
 * own comment for why a multi-school teacher bounces to "contact the
 * admin" instead of guessing which school's row to edit.
 */
function handleEditProfileTap_(phone) {
  // No rate-limit check here - see handleMenuAppLink_'s comment; this is a
  // downstream hop from the ConnectDIETChamba menu, already rate-limited there.
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'editprofile tap: no longer matched' });
  }

  const built = buildProfileEditPrefill_(matched.email); // RegisterCode.gs
  if (!built.ok && built.reason === 'multiple') {
    sendSessionMessage_(phone,
      'You have profile rows at more than one school, so this can\'t be edited automatically yet. ' +
      'Please contact Atul Mahajan, DIET Chamba @ 78762 48058 to update your details.');
    return jsonOut_({ ok: true, note: 'editprofile tap: multiple rows' });
  }
  if (!built.ok) {
    sendSessionMessage_(phone, 'Sorry, we could not find your profile just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'editprofile tap: no row found' });
  }

  const block = built.prefill.schoolCode ? getSchoolMeta_(built.prefill.schoolCode).block : ''; // getSchoolMeta_ is in MarksCode.gs
  const continueToken = Utilities.getUuid();
  const continueData = { email: matched.email, phone: phone, prefill: built.prefill, isEdit: true };
  CacheService.getScriptCache().put('wa_continue_' + continueToken, JSON.stringify(continueData), CONTINUE_LINK_VALID_HOURS * 60 * 60);
  storeContinueTokenPermanently_(continueToken, continueData);

  const link = ScriptApp.getService().getUrl() + '?survey=' + encodeURIComponent(REGISTER_SURVEY_CONFIG.SURVEY_ID) + '&continue=' + encodeURIComponent(continueToken);
  const emailSent = sendRoutedEmail_(block, matched.email,
    'Update your ' + CONFIG.APP_TITLE + ' profile',
    'Tap this link to review and update your details:\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours, and you can use it more than once during that time.\n\n' +
    'If you did not request this, you can ignore this email.'
  );
  if (!emailSent) refundOtpAttempt_('mydata_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment

  sendSessionMessage_(phone, emailSent
    ? 'Thanks! Check your registered email (' + matched.email + ') for a link to update your profile.'
    : 'We recognized your WhatsApp number, but could not send the confirmation email right now. Please try again in a moment.');

  return jsonOut_({ ok: true, note: emailSent ? 'editprofile tap: instant-verify email sent' : 'editprofile tap: email send failed' });
}

// ============================================================
// WHATSAPP ADMIN MENU (2026-08-30) - a chat equivalent of the Sheets
// "Survey Engine" custom menu (onOpen, Utilities.gs), for Survey Creator/
// Super User only, so routine admin tasks (clearing a cache, resetting a
// rate limit, checking who's pending) don't require opening the spreadsheet
// on a PC at all. Deliberately leaves out the Sheets menu's one-time/
// destructive tools (the Teachers/Schools sheet migrations, building
// TeacherLookup, setting up the Finish Registering survey) and "Log In
// As..." (a multi-field impersonation dialog) - those stay Sheets-only,
// either because they're rare one-off housekeeping, not something anyone
// needs "each time", or because a stray tap firing one by accident would be
// far more consequential than a stray tap on a cache-clear.
// ============================================================

/**
 * The Survey Creator/Super User gate for the WhatsApp Admin Menu, as a
 * yes/no - doPost runs it before EVERY "admin_" row tap and every reply to
 * an admin prompt, since each is its own webhook call and the individual
 * handlers (handleAdminClearCache_, handleAdminTextInput_, ...) don't
 * re-check it themselves.
 */
function isAdminPhone_(phone) {
  const matched = getWhatsAppNumberMap_()[normalizePhone_(phone)];
  return !!(matched && !matched.ambiguous && matchesRole_(['Survey Creator', 'Super User'], getRolesForEmail_(matched.email)));
}

/**
 * "Survey Engine Menu" tap (handleMyDataKeyword_'s menu) - sends the
 * top-level Admin Menu list. Re-checks the Survey Creator/Super User gate
 * here too (not just at the point the row was offered) since a list tap is
 * its own independent webhook call with no memory of the menu that sent
 * it - the same defensive re-derivation handleMenuAppLink_ and friends
 * already use for `matched`.
 */
function handleAdminMenuTap_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous || !matchesRole_(['Survey Creator', 'Super User'], getRolesForEmail_(matched.email))) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'admin menu tap: not authorized' });
  }

  // Grouped into labeled sections (2026-09-05, "organize the second level
  // menus") - Caches/Rate Limits/Reports & Debug/More, each row with a
  // one-line description. Exactly 10 rows total (WhatsApp's own cap) -
  // grouping into sections doesn't add rows, so this stays at the limit,
  // not over it. "Reset ConnectDIETChamba Limit" and "ConnectDIETChamba QR
  // Link" (below, in handleAdminMoreTap_) are shortened here from their
  // literal post-rename titles, which had drifted to 29/25 characters -
  // over WhatsApp's 24-character row title cap (see sendListMessage_'s own
  // doc comment) - functionality is unaffected either way since the `id`,
  // not the title, is what doPost actually routes on.
  sendListMessage_(phone, 'Routine admin tools - clear a cache, reset a rate limit, or check pending registrations, without opening the spreadsheet.', 'Admin Menu', [
    {
      title: 'Caches',
      rows: [
        { id: 'admin_clearall', title: 'Clear ALL Caches', description: 'Refresh every cache at once' },
        { id: 'admin_clearsurveys', title: 'Clear Collections Cache', description: 'Refresh Data Collections/Questions/Options' },
        { id: 'admin_clearmarks', title: 'Clear Marks Cache', description: 'Refresh Marks Collection data' },
        { id: 'admin_clearblockdata', title: 'Clear BlockData Cache', description: 'Refresh the per-Block spreadsheet map' },
        { id: 'admin_clearrelay', title: 'Clear Relay Cache', description: 'Refresh the per-Block mail relay map' }
      ]
    },
    {
      title: 'Rate Limits',
      rows: [
        { id: 'admin_rlmydata', title: 'Reset Menu Limit', description: 'Unblock a phone number’s menu access' },
        { id: 'admin_rlregister', title: 'Reset register Limit', description: 'Unblock a phone number’s registration' }
      ]
    },
    {
      title: 'Reports & Debug',
      rows: [
        { id: 'admin_pending', title: 'Pending Registrations', description: 'See who’s awaiting approval' },
        { id: 'admin_debuglast', title: 'Debug Last WhatsApp Msg', description: 'View the most recent inbound message' }
      ]
    },
    {
      title: 'More',
      rows: [
        { id: 'admin_more', title: 'More Tools', description: 'More reports and debug tools' }
      ]
    }
  ], DIET_HEADER_TEXT_);
  return jsonOut_({ ok: true, note: 'admin menu tap: sent admin menu' });
}

/** "More Tools" row from handleAdminMenuTap_'s list - the remaining, less-frequently-needed reports. */
function handleAdminMoreTap_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (!matched || matched.ambiguous || !matchesRole_(['Survey Creator', 'Super User'], getRolesForEmail_(matched.email))) {
    sendSessionMessage_(phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
    return jsonOut_({ ok: true, note: 'admin more tap: not authorized' });
  }

  sendListMessage_(phone, 'A few more reports and debug tools, used less often than the main Admin Menu.', DIET_HEADER_TEXT_, [
    {
      title: 'Reports',
      rows: [
        { id: 'admin_livecount', title: 'Live Responder Count', description: 'Count of currently active Responders' },
        { id: 'admin_stafftypes', title: 'Distinct Staff Types', description: 'List every Staff Type on file' }
      ]
    },
    {
      title: 'Debug & Test',
      rows: [
        { id: 'admin_personaccess', title: "Debug Person's Access", description: 'Check what a specific person can access' },
        { id: 'admin_testregister', title: 'Test register (dry run)', description: 'Preview a registration without saving it' }
      ]
    },
    {
      title: 'Sharing',
      rows: [
        { id: 'admin_qrlink', title: 'Menu QR Link', description: 'Share the WhatsApp start QR code' }
      ]
    }
  ], DIET_HEADER_TEXT_);
  return jsonOut_({ ok: true, note: 'admin more tap: sent more-tools menu' });
}

/**
 * One-tap cache clears (Clear ALL/Surveys/Marks/BlockData/Relay Caches) -
 * `which` selects the underlying function, same ones the Sheets menu's own
 * wrappers call (clearAllCachesFromMenu_ etc., Utilities.gs), just replying
 * over WhatsApp instead of a toast. No confirmation step - clearing a cache
 * is always safe/reversible (it just repopulates on next read), unlike the
 * destructive tools this Admin Menu deliberately excludes.
 */
function handleAdminClearCache_(phone, which) {
  const actions = {
    all: { run: () => { clearAllCaches_(); clearMarksCaches_(); try { clearBlockDataCache_(); } catch (e) {} try { clearBlockRelayCache_(); } catch (e) {} }, label: 'All caches' },
    surveys: { run: clearAllCaches_, label: 'Data Collections/Questions/Options cache' },
    marks: { run: clearMarksCaches_, label: 'Marks Collection cache' },
    blockdata: { run: clearBlockDataCache_, label: 'BlockDataSheets cache' },
    relay: { run: clearBlockRelayCache_, label: 'BlockMailRelays cache' }
  };
  const action = actions[which];
  action.run();
  logActivity_(ACTIVITY_TYPES.ADMIN_CACHE_CLEARED, { phone: phone, details: 'Cleared: ' + action.label }); // Utilities.gs
  sendSessionMessage_(phone, action.label + ' cleared - changes will show up immediately.');
  return jsonOut_({ ok: true, note: 'admin clear cache: ' + which });
}

/**
 * Shared tail for every Admin Menu row that needs a typed argument
 * (rate-limit phone numbers, a SurveyID, a search query, a register dry-run
 * string) - same "tap, then reply" pattern promptForRegisterInput_ already
 * established, just parameterized by `awaitingId` so ALL of these can share
 * one prompt function and one doPost dispatch line (handleAdminTextInput_
 * below) instead of five near-identical pairs.
 */
function promptForAdminTextInput_(phone, awaitingId, promptText) {
  const normalizedPhone = normalizePhone_(phone);
  CacheService.getScriptCache().put('wa_awaiting_' + normalizedPhone, awaitingId, 10 * 60);
  sendSessionMessage_(phone, promptText);
  return jsonOut_({ ok: true, note: 'admin text prompt: awaiting ' + awaitingId });
}

/** Dispatches the free-text reply to whichever Admin Menu prompt asked for it (doPost's awaiting-state check). */
function handleAdminTextInput_(phone, awaitingId, text) {
  switch (awaitingId) {
    case 'admin_rlmydata': {
      clearOtpAttempts_('mydata_keyword', normalizePhone_(text));
      logActivity_(ACTIVITY_TYPES.ADMIN_RATE_LIMIT_CLEARED, { phone: phone, details: 'Cleared "ConnectDIETChamba" rate limit for ' + normalizePhone_(text) }); // Utilities.gs
      sendSessionMessage_(phone, '"ConnectDIETChamba" rate limit cleared for ' + normalizePhone_(text) + '.');
      return jsonOut_({ ok: true, note: 'admin: cleared connectdietchamba rate limit' });
    }
    case 'admin_rlregister': {
      clearOtpAttempts_('register_keyword', normalizePhone_(text));
      logActivity_(ACTIVITY_TYPES.ADMIN_RATE_LIMIT_CLEARED, { phone: phone, details: 'Cleared "register" rate limit for ' + normalizePhone_(text) }); // Utilities.gs
      sendSessionMessage_(phone, '"register" rate limit cleared for ' + normalizePhone_(text) + '.');
      return jsonOut_({ ok: true, note: 'admin: cleared register rate limit' });
    }
    case 'admin_livecount': {
      const count = getActiveResponderCount(text); // SurveysCode.gs
      sendSessionMessage_(phone, count + ' responder(s) currently have "' + text + '" open.');
      return jsonOut_({ ok: true, note: 'admin: live responder count' });
    }
    case 'admin_personaccess': {
      sendSessionMessage_(phone, truncateForWhatsApp_(buildPersonAccessReport_(text), 4000)); // Utilities.gs
      return jsonOut_({ ok: true, note: 'admin: person access report' });
    }
    case 'admin_testregister': {
      sendSessionMessage_(phone, truncateForWhatsApp_(buildTestRegisterReport_(text), 4000)); // Utilities.gs
      return jsonOut_({ ok: true, note: 'admin: test register report' });
    }
    default:
      return jsonOut_({ ok: true, note: 'admin text input: unrecognized awaiting id ' + awaitingId });
  }
}

/** "Pending Registrations" row - read-only, no input needed. */
function handleAdminPendingRegistrations_(phone) {
  sendSessionMessage_(phone, truncateForWhatsApp_(buildPendingRegistrationsReport_(), 4000));
  return jsonOut_({ ok: true, note: 'admin: pending registrations' });
}

/** "Debug Last WhatsApp Msg" row - read-only, no input needed. */
function handleAdminDebugLast_(phone) {
  const report = buildLastWebhookDebugReport_();
  sendSessionMessage_(phone, report ? truncateForWhatsApp_(report, 4000) : 'No webhook payload captured yet - message the WhatsApp number first, then try again.');
  return jsonOut_({ ok: true, note: 'admin: debug last webhook' });
}

/** "Distinct Staff Types" row - read-only, no input needed. */
function handleAdminStaffTypes_(phone) {
  sendSessionMessage_(phone, truncateForWhatsApp_(buildDistinctStaffTypesReport_(), 4000)); // Utilities.gs
  return jsonOut_({ ok: true, note: 'admin: distinct staff types' });
}

/**
 * "ConnectDIETChamba QR Link" row - the Sheets menu's own tool (showMyDataQrCode)
 * renders an actual QR image in a modal dialog, meant for printing/sharing
 * with OTHERS to scan; over WhatsApp to yourself, the underlying wa.me link
 * itself is more useful than a picture of it, so this sends that link as
 * tappable text instead of trying to send an image.
 */
function handleAdminQrLink_(phone) {
  const { integratedNumber } = getWhatsAppProps_();
  if (!integratedNumber) {
    sendSessionMessage_(phone, 'Server not configured: missing WhatsApp business number.');
    return jsonOut_({ ok: true, note: 'admin: qr link - no business number configured' });
  }
  const digits = String(integratedNumber).replace(/\D/g, '');
  const waLink = 'https://wa.me/' + digits + '?text=' + encodeURIComponent('ConnectDIETChamba');
  sendSessionMessage_(phone, 'Share this link (or the "ConnectDIETChamba" QR code from the Sheets menu) to let someone start:\n\n' + waLink);
  return jsonOut_({ ok: true, note: 'admin: sent qr link' });
}

/**
 * "Register"/"Change My Email" taps (sendListMessage_'s menus) - a list tap
 * can't carry free text, so these send a follow-up plain-text prompt and
 * remember (via a short-lived wa_awaiting_ cache entry, keyed by phone,
 * 10-minute TTL) that the NEXT plain-text message from this phone should be
 * handed straight to handleRegisterKeyword_/handleChangeEmailKeyword_ as
 * its argument, rather than checked against the normal keyword regexes -
 * see doPost's awaiting-state check, which consumes this.
 */
function promptForRegisterInput_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  CacheService.getScriptCache().put('wa_awaiting_' + normalizedPhone, 'register', 10 * 60);
  sendSessionMessage_(phone,
    'Please reply with your email address to register, for example:\nyouremail@example.com\n\n' +
    'Or if you have a teacher code:\n<your code> <your full name> <your email>'
  );
  return jsonOut_({ ok: true, note: 'register tap: awaiting email' });
}

function promptForChangeEmailInput_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  CacheService.getScriptCache().put('wa_awaiting_' + normalizedPhone, 'changeemail', 10 * 60);
  sendSessionMessage_(phone, 'Please reply with your new email address, for example:\nyournewemail@example.com');
  return jsonOut_({ ok: true, note: 'changeemail tap: awaiting new email' });
}

/**
 * "register <email>" OR "register <National_Code> <Name> <email>" -
 * onboarding path for someone whose data ISN'T available with us yet (see
 * handleMyDataKeyword_'s "no match" case above, which has no fallback of
 * its own). "ConnectDIETChamba" only works by looking up an EXISTING Responders row's
 * email from a recognized phone number - there's nothing to look up for a
 * brand-new person, so this takes their details straight from the message
 * text instead.
 *
 * The 3-part form looks the National_Code up against the district's
 * "Teachers" sheet (see lookupTeacherByNationalCode_, RegisterCode.gs) and,
 * on a genuine match (code found, a recognized teaching post, typed Name
 * matches what's on file), carries the matched Name/School/Designation
 * through as a `prefill` for "Finish Registering" to pre-populate - see
 * this function's cache-payload comment below, and Index.html's handling
 * of `res.prefill`. The plain email-only form is untouched and still works
 * for anyone not in the Teachers sheet (non-teaching staff, or simply not
 * wanting to bother with the code) - parseRegisterArgs_ below is what
 * decides which of the two the message actually is.
 *
 * Does NOT create a Responders row either way - unlike an earlier version
 * of this flow, nothing about this person is written to the roster at this
 * point at all (see RegisterCode.gs's header comment for why). It just
 * sends the SAME kind of instant-verify link "ConnectDIETChamba" sends, pointed at
 * the "Finish Registering" survey (REGISTER_SURVEY_CONFIG, RegisterCode.gs)
 * instead of the survey picker - an ORDINARY Survey Engine survey, not a
 * bespoke page - so they can fill in (or confirm/correct) their actual
 * details once verified through the SAME email+WhatsApp OTP flow every
 * other app in this project already uses - nothing about that verification
 * mechanism changes. Everything they submit lives only in that survey's own
 * response row until their immediate senior approves it (approveRegistration_,
 * RegisterCode.gs) - see hasPendingRegistration_ (RegisterCode.gs) for how a
 * repeat "register" attempt is still caught without a roster row to check.
 *
 * Deliberately kept separate from "ConnectDIETChamba" rather than folding into it: an
 * already-registered person messaging "register" by mistake gets told to
 * use "ConnectDIETChamba" instead (and vice versa) - the two keywords stay simple,
 * single-purpose entry points rather than one keyword trying to guess intent.
 */
function handleRegisterKeyword_(phone, argText) {
  const normalizedPhone = normalizePhone_(phone);
  const rateLimit = checkAndRecordOtpAttempt_('register_keyword', normalizedPhone);
  if (rateLimit.blocked) {
    sendSessionMessage_(phone, rateLimit.message);
    return jsonOut_({ ok: true, note: 'rate limited' });
  }

  const parsed = parseRegisterArgs_(argText);
  if (!parsed) {
    sendSessionMessage_(phone, 'Please message either:\nregister youremail@example.com\nor\nregister <your teacher code> <your full name> youremail@example.com');
    return jsonOut_({ ok: true, note: 'register: unrecognized format' });
  }
  const email = parsed.email;

  // Already an approved Responders row for this phone - don't let them
  // start a second registration; "ConnectDIETChamba" already works for them.
  if (getWhatsAppNumberMap_()[normalizedPhone]) {
    sendSessionMessage_(phone, 'This WhatsApp number is already registered for ' + CONFIG.APP_TITLE + '. Please message "ConnectDIETChamba" instead.');
    return jsonOut_({ ok: true, note: 'register: phone already registered' });
  }
  // This exact email already belongs to an approved person (presumably
  // under a different phone number) - registering again would just create
  // a confusing duplicate row.
  if (getRolesForEmail_(email).length > 0) {
    sendSessionMessage_(phone, 'This email is already registered under a different WhatsApp number. Please message "ConnectDIETChamba" from your registered number, or contact Atul Mahajan, DIET Chamba @ 78762 48058 to update it.');
    return jsonOut_({ ok: true, note: 'register: email already registered elsewhere' });
  }
  // A "Finish Registering" response for this phone or email is already
  // sitting in Responses_Register awaiting their senior's approval - see
  // hasPendingRegistration_ (RegisterCode.gs). Nothing is written to
  // Responders until that approval happens (see RegisterCode.gs's header
  // comment), so this is the only way left to catch "already registered,
  // still pending" - there's no bare roster row to find it through any more.
  if (hasPendingRegistration_(email, phone)) { // RegisterCode.gs
    sendSessionMessage_(phone, 'You\'ve already registered with ' + email + ' and it\'s awaiting approval from your senior. No further action is needed right now.');
    return jsonOut_({ ok: true, note: 'register: already pending approval' });
  }

  let prefill = null;
  if (parsed.code) {
    const lookup = lookupTeacherByNationalCode_(parsed.code, parsed.name); // RegisterCode.gs
    if (!lookup.ok) {
      sendSessionMessage_(phone, lookup.message);
      return jsonOut_({ ok: true, note: 'register: teacher code lookup failed' });
    }
    if (isNationalCodeAlreadyUsed_(parsed.code)) { // RegisterCode.gs
      sendSessionMessage_(phone, 'That teacher code has already been used for a registration. If that wasn\'t you, contact Atul Mahajan, DIET Chamba @ 78762 48058.');
      return jsonOut_({ ok: true, note: 'register: teacher code already used' });
    }
    prefill = {
      nationalCode: parsed.code,
      name: lookup.name,
      schoolCode: lookup.udiseCode,
      designation: translateStaffTypeToDesignation_(lookup.staffType, lookup.schoolCategoryCode) // RegisterCode.gs
    };
  }

  // NOTHING is written to Responders here - this person doesn't get a
  // roster row at all until their immediate senior approves their "Finish
  // Registering" submission (see RegisterCode.gs's header comment and
  // approveRegistration_). This keyword only ever mints a one-time link -
  // `prefill` (null for the plain email-only form) rides along in the SAME
  // cache entry so it survives the click-through with no new storage
  // mechanism - see verifyContinueToken, which reads it back out.
  const continueToken = Utilities.getUuid();
  const continueData = { email: email, phone: phone, prefill: prefill };
  CacheService.getScriptCache().put('wa_continue_' + continueToken, JSON.stringify(continueData), CONTINUE_LINK_VALID_HOURS * 60 * 60);
  storeContinueTokenPermanently_(continueToken, continueData);

  // Points straight at the "Finish Registering" survey's normal single-
  // survey URL (same ?survey=<id>&continue=<token> pattern every other
  // survey's instant-verify link uses) - it behaves exactly like any other
  // Survey Engine survey from here on, listed in Surveys, editable via
  // Builder, reviewed via Verify. See REGISTER_SURVEY_CONFIG/
  // setupRegisterSurvey_ in RegisterCode.gs.
  //
  // No Block known yet for this brand-new row, so sendRoutedEmail_ falls
  // back to central sending - exactly the documented, expected behavior for
  // a responder with no School Code on file.
  const link = ScriptApp.getService().getUrl() + '?survey=' + encodeURIComponent(REGISTER_SURVEY_CONFIG.SURVEY_ID) + '&continue=' + encodeURIComponent(continueToken);
  const emailSent = sendRoutedEmail_('', email,
    'Continue registering for ' + CONFIG.APP_TITLE,
    'Thanks for registering! Tap this link to verify and finish your details:\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours, and you can use it more than once during that time.\n\n' +
    'If you did not request this, you can ignore this email.'
  );
  if (!emailSent) refundOtpAttempt_('register_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment
  if (emailSent) logActivity_(ACTIVITY_TYPES.REGISTRATION_REQUESTED, { email: email, phone: phone }); // Utilities.gs

  sendSessionMessage_(phone, emailSent
    ? 'Thanks! Check ' + email + ' for a link to verify and finish your registration. Your concerned senior will review it before your account is fully activated.'
    : 'We started your registration, but could not send the confirmation email right now. Please try again in a moment.');

  return jsonOut_({ ok: true, note: emailSent ? 'register: instant-verify email sent' : 'register: email send failed' });
}

/**
 * "changeemail <newemail>" - lets an already-registered responder change
 * the email on their Responders row(s) themselves, instead of an admin
 * editing the sheet by hand. Uses the same two-factor trust the rest of
 * this project already relies on: the request must come from a WhatsApp
 * number that's ALREADY on file (proving "you are this person" - same
 * check "ConnectDIETChamba" uses), and the change only actually takes effect once
 * they click a confirmation link sent to the NEW address (proving they
 * control it) - see confirmEmailChange_ below, which does the actual
 * Responders update. Deliberately its own keyword rather than a "ConnectDIETChamba"
 * sub-option, same reasoning as handleRegisterKeyword_'s own comment on
 * staying separate.
 */
function handleChangeEmailKeyword_(phone, argText) {
  const normalizedPhone = normalizePhone_(phone);
  const rateLimit = checkAndRecordOtpAttempt_('changeemail_keyword', normalizedPhone);
  if (rateLimit.blocked) {
    sendSessionMessage_(phone, rateLimit.message);
    return jsonOut_({ ok: true, note: 'rate limited' });
  }

  const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const newEmail = String(argText || '').trim().toLowerCase();
  if (!EMAIL_RE.test(newEmail)) {
    sendSessionMessage_(phone, 'Please message: changeemail youremail@example.com');
    return jsonOut_({ ok: true, note: 'changeemail: invalid email format' });
  }

  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (matched && matched.ambiguous) {
    sendSessionMessage_(phone,
      'This WhatsApp number is linked to more than one account in our records, so we can\'t safely tell which one is yours. ' +
      'Please contact Atul Mahajan, DIET Chamba @ 78762 48058 to get this fixed.');
    return jsonOut_({ ok: true, note: 'changeemail: ambiguous number' });
  }
  if (!matched) {
    sendSessionMessage_(phone,
      'This WhatsApp number is not registered for ' + CONFIG.APP_TITLE + '. ' +
      'To register yourself, message: register youremail@example.com');
    return jsonOut_({ ok: true, note: 'changeemail: unrecognized number' });
  }
  if (newEmail === matched.email) {
    sendSessionMessage_(phone, 'That\'s already your registered email - nothing to change.');
    return jsonOut_({ ok: true, note: 'changeemail: same as current email' });
  }
  if (isEmailAlreadyRegistered_(newEmail)) { // RegisterCode.gs
    sendSessionMessage_(phone, 'That email is already registered to a different account. Please contact Atul Mahajan, DIET Chamba @ 78762 48058 if you believe this is a mistake.');
    return jsonOut_({ ok: true, note: 'changeemail: new email already registered' });
  }

  const token = Utilities.getUuid();
  const changeData = { oldEmail: matched.email, newEmail: newEmail, phone: phone };
  CacheService.getScriptCache().put('email_change_' + token, JSON.stringify(changeData), CONTINUE_LINK_VALID_HOURS * 60 * 60);
  // Own tiny variant of storeContinueTokenPermanently_ above - different
  // key prefix (email_change_, not wa_continue_) and the exemption check
  // is against newEmail (who this link is actually sent to), not a field
  // named "email".
  if (isNeverExpireContinueLinkEmail_(newEmail)) {
    try {
      PropertiesService.getScriptProperties().setProperty('email_change_permanent_' + token, JSON.stringify(changeData));
    } catch (e) {
      Logger.log('email_change_ permanent store failed for ' + newEmail + ': ' + e);
    }
  }

  const block = matched.schoolCode ? getSchoolMeta_(matched.schoolCode).block : ''; // MarksCode.gs
  const link = ScriptApp.getService().getUrl() + '?app=changeemail&continue=' + encodeURIComponent(token);
  const emailSent = sendRoutedEmail_(block, newEmail,
    'Confirm your new email for ' + CONFIG.APP_TITLE,
    'Tap this link to confirm this is your new email and finish updating your registration:\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours. Your registered email stays unchanged until you tap it.\n\n' +
    'If you did not request this, you can ignore this email - your account is not affected.'
  );
  if (!emailSent) refundOtpAttempt_('changeemail_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment
  if (emailSent) logActivity_(ACTIVITY_TYPES.EMAIL_CHANGE_REQUESTED, { email: matched.email, phone: phone, block: block, details: 'Requested change to ' + newEmail }); // Utilities.gs

  sendSessionMessage_(phone, emailSent
    ? 'Thanks! We\'ve sent a confirmation link to ' + newEmail + '. Tap it to finish updating your email.'
    : 'We recognized your WhatsApp number, but could not send the confirmation email right now. Please try again in a moment.');

  return jsonOut_({ ok: true, note: emailSent ? 'changeemail: confirmation email sent' : 'changeemail: email send failed' });
}

/**
 * Consumes the one-time link handleChangeEmailKeyword_ sends to the NEW
 * email address - clicking it is the second factor that actually proves
 * ownership of that inbox (the first factor, the WhatsApp number already
 * being on file, was already checked before this link was ever sent).
 * Updates every Responders row matching oldEmail (normally just one, per
 * the one-row-per-email rule - see isEmailAlreadyRegistered_,
 * RegisterCode.gs - but a legacy multi-row responder gets all of theirs
 * updated together rather than left inconsistent). Single-use: the cache
 * entry is removed as soon as the swap happens (or is found to have
 * already happened), so a stale/reused link reports back cleanly instead
 * of trying to redo an already-done change. Called from doGet's
 * ?app=changeemail route (SurveysCode.gs), which renders whatever message
 * this returns on a small plain landing page.
 */
function confirmEmailChange_(token) {
  if (!token) return { ok: false, message: 'This link is missing its confirmation code.' };
  const cache = CacheService.getScriptCache();
  const key = 'email_change_' + token;
  const propsKey = 'email_change_permanent_' + token;
  let raw = cache.get(key);
  if (!raw) raw = PropertiesService.getScriptProperties().getProperty(propsKey); // NEVER_EXPIRE_CONTINUE_LINK_EMAILS_ fallback, see storeContinueTokenPermanently_'s own comment above
  if (!raw) {
    return { ok: false, message: 'This link has expired or was already used. If you still need to change your email, message "changeemail youremail@example.com" from your registered WhatsApp number again.' };
  }

  const data = JSON.parse(raw);
  const oldEmail = String(data.oldEmail || '').trim().toLowerCase();
  const newEmail = String(data.newEmail || '').trim().toLowerCase();
  if (!oldEmail || !newEmail) return { ok: false, message: 'This link is malformed.' };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return { ok: false, message: 'Responders sheet not found.' };

  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  if (idxEmail === -1) return { ok: false, message: 'Responders sheet is missing an Email column.' };

  const matchingRowNums = [];
  values.slice(CONFIG.HEADER_ROW).forEach((r, i) => {
    if (String(r[idxEmail] || '').trim().toLowerCase() === oldEmail) matchingRowNums.push(CONFIG.HEADER_ROW + i + 1);
  });

  if (matchingRowNums.length === 0) {
    // Nothing left under oldEmail - most likely a repeat click on a link
    // whose swap already succeeded. Treat that as an idempotent success
    // rather than an error; only report failure if newEmail isn't on file
    // either (genuinely nothing to confirm any more).
    const alreadyDone = values.slice(CONFIG.HEADER_ROW).some(r => String(r[idxEmail] || '').trim().toLowerCase() === newEmail);
    cache.remove(key);
    PropertiesService.getScriptProperties().deleteProperty(propsKey);
    return alreadyDone
      ? { ok: true, message: 'Your email has already been updated to ' + newEmail + '.' }
      : { ok: false, message: 'We could not find your original registration any more. Please contact Atul Mahajan, DIET Chamba @ 78762 48058.' };
  }

  // Re-checked here (not just at request time) in case newEmail got taken
  // by someone else in the time since the confirmation link was sent.
  if (isEmailAlreadyRegistered_(newEmail)) { // RegisterCode.gs
    return { ok: false, message: 'That email is already registered to a different account. Please contact Atul Mahajan, DIET Chamba @ 78762 48058 to resolve this.' };
  }

  matchingRowNums.forEach(rowNum => sheet.getRange(rowNum, idxEmail + 1).setValue(newEmail));
  cache.remove(key);
  PropertiesService.getScriptProperties().deleteProperty(propsKey);
  clearAllCaches_(); // Utilities.gs
  clearMarksCaches_(); // Markscode.gs - same reasoning as mintTestLogin's own post-write cache clear
  logActivity_(ACTIVITY_TYPES.EMAIL_CHANGE_CONFIRMED, { email: newEmail, details: 'Changed from ' + oldEmail + ' to ' + newEmail }); // Utilities.gs

  return { ok: true, message: 'Your email has been updated to ' + newEmail + '. You can message "ConnectDIETChamba" from WhatsApp any time using your new email on file.' };
}

/**
 * Splits the text after "register " into either the plain email-only form
 * or the code+name+email form - returns { email } or { code, name, email },
 * or null if it matches neither shape.
 *   - Exactly one token, and it looks like an email -> plain form.
 *   - 3+ tokens, the FIRST looks like a teacher code (two letters then 6-10
 *     digits - matches every National_Code sample seen so far, e.g.
 *     "TP48476808") and the LAST looks like an email -> code+name+email
 *     form, with everything in between joined back into the Name.
 *   - Anything else (wrong token count, first/last token doesn't look
 *     right) -> null, caller sends a "here are the two accepted formats"
 *     reply rather than guessing.
 */
function parseRegisterArgs_(argText) {
  const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const CODE_RE = /^[A-Za-z]{2}\d{6,10}$/;

  const tokens = String(argText || '').trim().split(/\s+/).filter(Boolean);
  if (tokens.length === 1 && EMAIL_RE.test(tokens[0])) {
    return { email: tokens[0].toLowerCase() };
  }
  if (tokens.length >= 3 && CODE_RE.test(tokens[0]) && EMAIL_RE.test(tokens[tokens.length - 1])) {
    return {
      code: tokens[0].toUpperCase(),
      name: tokens.slice(1, -1).join(' '),
      email: tokens[tokens.length - 1].toLowerCase()
    };
  }
  return null;
}

/**
 * Menu helper (Data Collection Engine > Show Pending Registrations) - lists every
 * still-pending "Finish Registering" response (Responses_Register - see
 * RegisterCode.gs) so an admin doesn't have to open that spreadsheet
 * directly to see who's waiting. Unlike an earlier version of this flow,
 * there is no Responders row to hand-approve/reject here any more -
 * nothing is written to Responders until an immediate senior actually
 * approves the person via the Verify web app (see approveRegistration_,
 * RegisterCode.gs); this is a read-only status list, not an action point.
 */
/**
 * Shared by the Sheets menu (showPendingRegistrationsPrompt_ below) and the
 * WhatsApp Admin Menu (handleAdminPendingRegistrations_) - kept as a single
 * builder so the two surfaces can never show different answers to "who's
 * waiting". Returns plain text, not an alert - callers decide how to show it.
 */
function buildPendingRegistrationsReport_() {
  let sheet;
  try {
    sheet = getOrCreateSurveyResponseSheet_(REGISTER_SURVEY_CONFIG.SURVEY_ID, null); // SurveysCode.gs
  } catch (e) {
    // Most likely cause: REGISTER_SURVEY_CONFIG.SURVEY_ID has no row on the
    // Surveys sheet yet (buildSurveyDefinition_ returns {found:false}, which
    // has no .questions - crashes deep inside getOrCreateResponseTabInSpreadsheet_
    // while building headers for a brand-new response sheet) - i.e. the
    // one-time "Set Up \"Finish Registering\" Survey" Sheets-menu tool
    // hasn't been run in this spreadsheet yet. Surfaced as a clear message
    // rather than a bare crash, since this Admin Menu report has no UI
    // dialog to show a raw stack trace in either way.
    return 'Could not open the "Finish Registering" data collection\'s responses (' + e.message + '). If this is a fresh spreadsheet, run Data Collection Engine > Set Up "Finish Registering" Data Collection from the Sheets menu first.';
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 'None right now.';

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idxEmail = headers.indexOf("Responder's Email");
  const idxStatus = headers.indexOf('Verification Status');
  const idxTimestamp = headers.indexOf('Timestamp');
  const def = getSurveyDefinition(REGISTER_SURVEY_CONFIG.SURVEY_ID); // SurveysCode.gs - cached
  if (!def.questions) return 'The "Finish Registering" data collection has no questions configured yet.';
  const fixedColumnCount = responseFixedColumnCount_(headers); // SurveysCode.gs
  const qNameIdx = def.questions.findIndex(q => q.questionId === REGISTER_SURVEY_CONFIG.Q_NAME);
  const qDesignationIdx = def.questions.findIndex(q => q.questionId === REGISTER_SURVEY_CONFIG.Q_DESIGNATION);

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const pending = [];
  data.forEach(r => {
    if (idxStatus !== -1 && String(r[idxStatus] || '').trim()) return; // already actioned
    const email = idxEmail !== -1 ? String(r[idxEmail] || '') : '(no email)';
    const name = qNameIdx !== -1 ? String(r[fixedColumnCount + qNameIdx] || '') : '';
    const designation = qDesignationIdx !== -1 ? String(r[fixedColumnCount + qDesignationIdx] || '') : '';
    const submitted = idxTimestamp !== -1 && r[idxTimestamp] ? Utilities.formatDate(new Date(r[idxTimestamp]), Session.getScriptTimeZone(), 'dd-MMM-yyyy HH:mm') : '';
    pending.push(email + (name ? ' - ' + name : '') + (designation ? ' (' + designation + ')' : '') + (submitted ? ' - submitted ' + submitted : ''));
  });

  return pending.length
    ? pending.join('\n') + '\n\nThese are reviewed by each person\'s immediate senior via the Verify web app - see notifyAdminOfPendingRegistration_\'s comment (RegisterCode.gs) for what to do if nobody\'s Verify list ever surfaces one.'
    : 'None right now.';
}

function showPendingRegistrationsPrompt_() {
  SpreadsheetApp.getUi().alert('Pending Registrations', buildPendingRegistrationsReport_(), SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Shared secret gating for the inbound webhook (see doPost below). Without
 * this, anyone who discovers the deployment's /exec URL can POST an
 * arbitrary { from, text } payload and be treated as a real WhatsApp
 * message from any phone number - e.g. spamming handleMyDataKeyword_ with
 * a victim's number to burn their OTP rate limit (checkAndRecordOtpAttempt_)
 * or trigger repeated verification emails.
 *
 * One-time setup required for this to take effect:
 *   1. In the Apps Script editor: Project Settings > Script Properties >
 *      add a property WEBHOOK_SHARED_SECRET with a long random value.
 *   2. In MSG91's "Inbound Messages" webhook configuration, set the
 *      deployment's exec URL WITH that same value appended as a query
 *      param, e.g. https://script.google.com/macros/s/XXX/exec?secret=<value>
 *      (Apps Script exposes query-string params via e.parameter even on a
 *      POST - MSG91 does not support custom headers here, so a query
 *      param is the only place to carry this.)
 * Until step 1 is done, WEBHOOK_SHARED_SECRET is unset and doPost REJECTS
 * every request (fail-closed) rather than silently accepting unauthenticated
 * ones - so the webhook will appear "broken" until both steps above are
 * completed together.
 */
function isWebhookSecretValid_(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('WEBHOOK_SHARED_SECRET');
  const provided = e && e.parameter && e.parameter.secret;
  return !!expected && provided === expected;
}

/**
 * Editor-only helper (select it in the function dropdown, click Run): prints
 * the exact Inbound webhook URL to paste into MSG91, secret included. If
 * WEBHOOK_SHARED_SECRET doesn't exist yet it creates one first. Needed
 * because this project has 50+ Script Properties, so Project Settings only
 * shows a read-only first 50 and the secret may not be visible there.
 * Points at the LIVE deployment (PRODUCTION_WEBAPP_URL_), never @HEAD, so the
 * webhook keeps working whatever is pushed for testing.
 */
function showWebhookUrl() {
  requireEditorContext_();
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('WEBHOOK_SHARED_SECRET');
  const created = !secret;
  if (created) {
    secret = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('WEBHOOK_SHARED_SECRET', secret);
  }
  Logger.log((created
    ? 'WEBHOOK_SHARED_SECRET did not exist - created a new one.'
    : 'WEBHOOK_SHARED_SECRET already exists - unchanged.'));
  Logger.log('Paste this into MSG91 > WhatsApp > Inbound webhook URL:');
  Logger.log(PRODUCTION_WEBAPP_URL_ + '?secret=' + secret);
}

function doPost(e) {
  try {
    // Incoming SMS from the Android forwarder phone (Teacher Code + SMS login,
    // SmsLogin.js) - its own secret, checked there, so it never reaches the
    // WhatsApp handling below.
    if (e && e.parameter && e.parameter.channel === 'sms') return handleSmsWebhook_(e);

    if (!isWebhookSecretValid_(e)) {
      Logger.log('doPost rejected: missing/incorrect webhook secret.');
      return jsonOut_({ ok: false, error: 'unauthorized' });
    }

    const raw = e.postData.contents;
    Logger.log('Inbound webhook payload: ' + raw);
    PropertiesService.getScriptProperties().setProperty('LAST_WEBHOOK_PAYLOAD', raw);

    const payload = JSON.parse(raw);

    // A tap on one of sendListMessage_'s menu rows (the "ConnectDIETChamba" QR code/
    // keyword flow, 2026-08-30) arrives shaped differently from an ordinary
    // text message - tried FIRST, separately, since extractInboundMessage_
    // below wouldn't recognize it at all.
    const interactive = extractInboundInteractive_(payload);
    if (interactive) {
      const id = interactive.listReplyId;
      // "sv:<surveyId>"/"ex:<examId>" - a tap on one specific row from
      // handleSurveyMenuTap_/handleExamMenuTap_'s own list (2026-08-30),
      // not the top-level menu itself - checked before the fixed-id switch
      // below since these carry a dynamic suffix.
      if (id.indexOf('sv:') === 0) return handleSurveyLinkTap_(interactive.phone, id.slice(3));
      if (id.indexOf('ex:') === 0) return handleExamLinkTap_(interactive.phone, id.slice(3));
      if (id.indexOf('admin_') === 0 && !isAdminPhone_(interactive.phone)) {
        sendSessionMessage_(interactive.phone, 'Sorry, we could not confirm your account just now. Please message "ConnectDIETChamba" again.');
        return jsonOut_({ ok: true, note: 'admin row tap: not authorized' });
      }
      switch (id) {
        case 'register': return promptForRegisterInput_(interactive.phone);
        case 'changeemail': return promptForChangeEmailInput_(interactive.phone);
        case 'survey': return handleSurveyMenuTap_(interactive.phone);
        case 'marks': return handleExamMenuTap_(interactive.phone);
        case 'reports': return handleMenuAppLink_(interactive.phone, { app: 'reports' });
        case 'editprofile': return handleEditProfileTap_(interactive.phone);
        // "Quit" row (handleMyDataKeyword_'s menu) - no-op exit, just a
        // polite close-out since WhatsApp lists have no native "cancel".
        case 'quit':
          sendSessionMessage_(interactive.phone, 'Okay! Message "ConnectDIETChamba" anytime you need this menu again.');
          return jsonOut_({ ok: true, note: 'quit tap: closed out' });
        // "Form Builder"/"Survey Engine Menu" rows (Survey Creator/Super
        // User only, see handleMyDataKeyword_).
        case 'formbuilder': return handleMenuAppLink_(interactive.phone, { app: 'builder' });
        case 'home': return handleAdminMenuTap_(interactive.phone);
        // Admin Menu rows (handleAdminMenuTap_) and its "More Tools" second
        // level (handleAdminMoreTap_) - see AdminAdminMenuTap_'s own comment
        // for why these are re-verified here rather than trusted from the
        // tap alone.
        case 'admin_clearall': return handleAdminClearCache_(interactive.phone, 'all');
        case 'admin_clearsurveys': return handleAdminClearCache_(interactive.phone, 'surveys');
        case 'admin_clearmarks': return handleAdminClearCache_(interactive.phone, 'marks');
        case 'admin_clearblockdata': return handleAdminClearCache_(interactive.phone, 'blockdata');
        case 'admin_clearrelay': return handleAdminClearCache_(interactive.phone, 'relay');
        case 'admin_rlmydata': return promptForAdminTextInput_(interactive.phone, 'admin_rlmydata', 'Reply with the phone number to unblock (any format - digits only matter):');
        case 'admin_rlregister': return promptForAdminTextInput_(interactive.phone, 'admin_rlregister', 'Reply with the phone number to unblock (any format - digits only matter):');
        case 'admin_pending': return handleAdminPendingRegistrations_(interactive.phone);
        case 'admin_debuglast': return handleAdminDebugLast_(interactive.phone);
        case 'admin_more': return handleAdminMoreTap_(interactive.phone);
        case 'admin_livecount': return promptForAdminTextInput_(interactive.phone, 'admin_livecount', 'Reply with the Data Collection ID to check:');
        case 'admin_stafftypes': return handleAdminStaffTypes_(interactive.phone);
        case 'admin_personaccess': return promptForAdminTextInput_(interactive.phone, 'admin_personaccess', 'Reply with their email, name, Designation, or Role (partial match is fine):');
        case 'admin_testregister': return promptForAdminTextInput_(interactive.phone, 'admin_testregister', 'Reply with the text after "register " exactly as you\'d message it - e.g.\nTP48476808 MANISH KUMAR manish@example.com\nor just\nyouremail@example.com');
        case 'admin_qrlink': return handleAdminQrLink_(interactive.phone);
        default: return jsonOut_({ ok: true, note: 'unrecognized list reply id: ' + id });
      }
    }

    const parsed = extractInboundMessage_(payload);
    if (!parsed) return jsonOut_({ ok: true, note: 'no message found in payload' });

    // If this phone was just asked a follow-up question (Register/Change My
    // Email tapped from a menu, which can't carry free text of its own -
    // see promptForRegisterInput_/promptForChangeEmailInput_), treat
    // WHATEVER they type next as the answer rather than checking it against
    // the ordinary keyword regexes below. Consumed (removed) either way, so
    // a stray unrelated message after the 10-minute window closes falls
    // through to normal keyword matching instead of being misread as a very
    // late answer.
    const normalizedPhoneForAwaiting = normalizePhone_(parsed.phone);
    const awaitingCache = CacheService.getScriptCache();
    const awaitingKey = 'wa_awaiting_' + normalizedPhoneForAwaiting;
    const awaiting = awaitingCache.get(awaitingKey);
    if (awaiting) {
      awaitingCache.remove(awaitingKey);
      if (awaiting === 'register') return handleRegisterKeyword_(parsed.phone, parsed.text.trim());
      if (awaiting === 'changeemail') return handleChangeEmailKeyword_(parsed.phone, parsed.text.trim());
      // Admin Menu prompts (promptForAdminTextInput_) - each `awaiting`
      // value is one of the ids set there, routed to its own handler here.
      if (awaiting.indexOf('admin_') === 0) {
        if (!isAdminPhone_(parsed.phone)) return jsonOut_({ ok: true, note: 'admin text input: not authorized' });
        return handleAdminTextInput_(parsed.phone, awaiting, parsed.text.trim());
      }
    }

    // "ConnectDIETChamba" is the ONLY entry point for both apps - no web app
    // link is ever shared with responders at all; everything begins with
    // them spontaneously messaging this exact keyword. Matched loosely -
    // case-insensitive AND with all whitespace stripped first, so
    // "ConnectDIETChamba", "connect diet chamba", "CONNECT  DIET  CHAMBA"
    // all count.
    const normalizedText = parsed.text.replace(/\s+/g, '').toLowerCase();
    if (normalizedText === 'connectdietchamba') {
      return handleMyDataKeyword_(parsed.phone);
    }

    // Matched against the RAW text (not normalizedText above, which strips
    // all whitespace) since the email argument needs that whitespace intact
    // to split from the keyword. See handleRegisterKeyword_.
    const registerMatch = /^register\s+(.+)$/i.exec(parsed.text.trim());
    if (registerMatch) {
      return handleRegisterKeyword_(parsed.phone, registerMatch[1].trim());
    }

    // "changeemail <newemail>" - see handleChangeEmailKeyword_.
    const changeEmailMatch = /^changeemail\s+(.+)$/i.exec(parsed.text.trim());
    if (changeEmailMatch) {
      return handleChangeEmailKeyword_(parsed.phone, changeEmailMatch[1].trim());
    }

    return jsonOut_({ ok: true, note: 'message did not match any recognized keyword' });
  } catch (err) {
    Logger.log('doPost error: ' + err.message);
    return jsonOut_({ ok: false, error: err.message });
  }
}

/**
 * Run this directly (select it in the function dropdown, click Run) to
 * see the whole "ConnectDIETChamba" phone-number reverse-lookup map at once - no
 * need to trigger a real WhatsApp message or dig through the Executions
 * list. Output appears in the same Execution log panel that opens
 * automatically after running, same as viewLastWebhookPayload.
 */
function viewLastWebhookPayload() {
  requireEditorContext_();
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_WEBHOOK_PAYLOAD');
  Logger.log(raw || 'No webhook payload captured yet.');
  return raw;
}

/**
 * Menu helper (Data Collection Engine > Debug Last WhatsApp Message) - replays the
 * MOST RECENT real inbound webhook payload (whatever it was - "ConnectDIETChamba",
 * "register ...", anything) through the exact same extraction/parsing
 * doPost itself uses (extractInboundMessage_, then the same "register "
 * regex, then parseRegisterArgs_), and shows every intermediate step. Pure
 * read-only replay - does NOT call handleRegisterKeyword_/
 * handleMyDataKeyword_ itself, so re-running this never sends a duplicate
 * email/WhatsApp reply or double-counts a rate limit. Use this to see
 * EXACTLY what a real WhatsApp message looked like by the time it reached
 * the server, instead of guessing from a dry-run test with hand-typed text.
 */
/**
 * Shared by the Sheets menu (debugLastRegisterAttemptPrompt_ below) and the
 * WhatsApp Admin Menu (handleAdminDebugLast_). Returns plain text (or null
 * if no payload has been captured yet) - callers decide how to show it.
 */
function buildLastWebhookDebugReport_() {
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_WEBHOOK_PAYLOAD');
  if (!raw) return null;

  const lines = ['Raw payload:\n' + raw];
  try {
    const payload = JSON.parse(raw);
    const parsed = extractInboundMessage_(payload);
    lines.push('Extracted text/phone: ' + JSON.stringify(parsed));
    if (parsed) {
      const registerMatch = /^register\s+(.+)$/i.exec(parsed.text.trim());
      lines.push('Matches "register " keyword?: ' + (registerMatch ? ('yes - argument = ' + JSON.stringify(registerMatch[1])) : 'no'));
      if (registerMatch) {
        const args = parseRegisterArgs_(registerMatch[1].trim()); // this file
        lines.push('parseRegisterArgs_ result: ' + JSON.stringify(args));
      }
    }
  } catch (e) {
    lines.push('Error while parsing: ' + e.message);
  }
  return lines.join('\n\n');
}

function debugLastRegisterAttemptPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const report = buildLastWebhookDebugReport_();
  if (!report) { ui.alert('No webhook payload captured yet - message the WhatsApp number first, then run this again.'); return; }
  Logger.log(report);
  ui.alert('Debug Last WhatsApp Message', report, ui.ButtonSet.OK);
}

// ScriptApp.getService().getUrl() reliably returns the CURRENT deployment's
// own URL only when called from WITHIN a live web request (doGet/doPost) -
// that's how handleRegisterKeyword_/handleMyDataKeyword_/doGet already use
// it safely elsewhere in this file. Called from a MENU-triggered execution
// instead (like mintTestLogin below), it does NOT reliably resolve to the
// same production /exec URL - confirmed by testing, it produced a broken
// "file not found" link instead. Hardcoded here instead, pointing at the
// same pinned production deployment this project has been redeployed to
// all session (see clasp deploy -i <this ID> in the deploy history) -
// update this constant if that deployment is ever replaced with a
// different one (Extensions > Apps Script > Deploy > Manage deployments).
const PRODUCTION_WEBAPP_URL_ = 'https://script.google.com/macros/s/AKfycbwxrR99x9VdefgExBQ46M2QDOUu3sg1sqtgiR8n7Wft4Msytxd1EF2IFdcOKnYQIxHS5w/exec';

/**
 * Menu helper (Data Collection Engine > Log In As... (Test Any Role)) - opens a
 * small dialog (TestLogin.html) with cascading Block/Cluster/School
 * dropdowns (same tree as the real Location picker) plus Designation/Role/
 * Classes selectors, so a role/location/classes combination can be picked
 * instead of typed. Clicking Log In in that dialog calls mintTestLogin
 * below.
 * 2026-08-29 redesign: Designation/Role/Classes now come from the exact
 * SAME functions the real general-purpose survey selectors use
 * (getDesignationRoleOptionsForDialog below now wraps
 * getAllSchoolDesignationOptions_/RegisterCode.gs instead of
 * StaffTypeApprover-direct getStaffTypeDesignationOptions_, and the dialog
 * narrows via getSelectorDesignationOptionsForSchool/getClassOptionsForSchool
 * once a School is picked, same as Index.html's selDesignation/selRole/
 * selClassesGroup) - so a minted test identity is only ever one an actual
 * responder could really end up with, and this dialog can't silently drift
 * out of sync with the real dropdowns again.
 */
function showTestLoginDialog_() {
  const html = HtmlService.createTemplateFromFile('TestLogin').evaluate()
    .setWidth(480).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, 'Log In As...');
}

/**
 * PUBLIC (google.script.run) - feeds TestLogin.html's Designation/Role
 * dropdowns BEFORE a School is picked. Sourced from
 * getAllSchoolDesignationOptions_/getAllSchoolRoleOptions_ (RegisterCode.gs) -
 * the SAME district-wide fallback lists the real general-purpose "Show
 * Designation"/"Show Roles" survey selectors use (buildSurveyDefinition_,
 * SurveysCode.gs), so this dialog offers exactly what a real responder
 * could actually end up with - "Super User"/"Cluster Head"/"BPO" all Role
 * only (2026-08-29 - roles, not posts, so none of the three ever appear as
 * a Designation option). Once a School is picked, TestLogin.html instead
 * calls getSelectorDesignationOptionsForSchool/getSelectorRoleOptionsForSchool
 * (RegisterCode.gs) directly to narrow each independently - same functions
 * the real selectors' School-change narrowing uses.
 */
function getDesignationRoleOptionsForDialog() {
  requireEditorContext_();
  // 2026-10-05: roles that belong to no School (so the per-school lists never contain them) but must be testable here - the real responder-facing selectors are NOT changed.
  const extraRoles = testLoginExtraRoles_();
  const roles = getAllSchoolRoleOptions_(); // RegisterCode.gs
  extraRoles.forEach(r => { if (roles.indexOf(r) === -1) roles.push(r); });
  roles.sort((a, b) => a.localeCompare(b));
  return {
    designations: getAllSchoolDesignationOptions_(), // RegisterCode.gs
    roles: roles,
    extraRoles: extraRoles // TestLogin.html keeps these in the Role list after a School narrows it
  };
}

/** Roles the Log In As dialog offers on top of the school-derived ones (District Administrator has no school row to derive it from). A function, not a constant, so it does not depend on file load order (MARKS_CONFIG is in Markscode.js). */
function testLoginExtraRoles_() {
  return [MARKS_CONFIG.ROLES.DISTRICT_ADMIN]; // Markscode.js - 'District Administrator'
}

/** PUBLIC (google.script.run) - feeds TestLogin.html's cascading Block/Cluster/School dropdowns, same tree the real Location picker uses. */
function getLocationHierarchyForDialog() {
  requireEditorContext_();
  return getLocationHierarchy_(); // Utilities.gs
}

/** PUBLIC (google.script.run) - feeds TestLogin.html's Classes checkboxes BEFORE a School is picked, same ALL_CLASS_OPTIONS_ (Utilities.gs) the real Show Classes selector starts from. Once a School is picked, TestLogin.html instead calls getClassOptionsForSchool (RegisterCode.gs) directly to narrow, same as the real selector. */
function getAllClassOptionsForDialog() {
  requireEditorContext_();
  return { classes: ALL_CLASS_OPTIONS_ }; // Utilities.gs
}

/**
 * PUBLIC (google.script.run) - called by TestLogin.html's "Log In" button.
 * Lets you instantly authenticate as ANY Designation/Role/School/Classes
 * combination for testing (Super User, Survey Creator, Cluster Head,
 * Principal, Head Master, Head Teacher, CHT, HT, Teacher, ...) without
 * touching WhatsApp or email at all. Reuses the EXACT SAME one-time
 * continueToken mechanism a real "register"/"ConnectDIETChamba" email link already
 * relies on (see handleRegisterKeyword_/verifyContinueToken above) - same
 * ~2-hour expiry, same trust model, same verification state a live OTP
 * flow would produce - just generated directly here instead of being sent
 * anywhere, and only reachable by someone with edit access to this Apps
 * Script project (showTestLoginDialog_ is menu-only - the same trust
 * boundary as every other admin tool built this session). This is NOT a
 * new authentication bypass - it's a shortcut for delivering the same kind
 * of link, not a weaker one.
 *
 * Appends a NEW Responders row with its own unique throwaway email
 * (mintTestLoginEmail_ below) every single call, rather than upserting one
 * shared fixed row. That used to be TEST_LOGIN_EMAIL_ reused every time,
 * but email-verification tokens are cached keyed ONLY by email
 * (isEmailVerified_ above) - a single shared identity meant opening a
 * second test tab (or re-running "Log In As" while an earlier tab was
 * still open) silently invalidated whichever tab verified first, since
 * the cache entry can only hold one token per email at a time. A real
 * responder never hits this (unique email per person); the test tool did,
 * because it deliberately reused one. Each mint now gets its own
 * collision-free identity instead - multiple "TEST LOGIN" rows can
 * accumulate in Responders as a result, same as before still labeled for
 * manual cleanup once you're done testing.
 * Returns { link } on success; throws (caught by the dialog's
 * withFailureHandler) if Responders is missing required columns.
 */
function mintTestLoginEmail_() {
  return 'test.login+' + Utilities.getUuid().split('-')[0] + '@test.invalid';
}

function mintTestLogin(designation, role, classes, schoolCode, app, surveyId) {
  requireEditorContext_();
  designation = String(designation || '').trim();
  role = String(role || '').trim();
  classes = Array.isArray(classes) ? classes.map(c => String(c).trim()).filter(Boolean) : []; // written to Assigned Classes below - lets a minted test identity exercise the new per-school Classes identity-default too (a005d7f)
  schoolCode = String(schoolCode || '').trim();
  app = String(app || '').trim(); // '', 'marks', 'verify', 'builder', or 'reports' - which app the minted link should land in, see doGet's app= routing (SurveysCode.gs)
  surveyId = String(surveyId || '').trim(); // only meaningful when app is '' (the plain picker path) - deep-links straight into this survey instead of landing on the picker, same &survey= param a real "register"/direct survey link uses
  if (!designation && !role) throw new Error('Pick at least a Designation or a Role.');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) throw new Error('Responders sheet not found.');

  const headers = sheet.getDataRange().getValues()[CONFIG.HEADER_ROW - 1];
  const idxEmail = headers.indexOf(CONFIG.COL_EMAIL);
  const idxName = headers.indexOf('Teaching_Staff_Name');
  const idxDesignation = headers.indexOf(CONFIG.COL_DESIGNATION);
  const idxRole = headers.indexOf(CONFIG.COL_ROLE);
  const idxSchoolCode = headers.indexOf('UDISE_CODE');
  const idxClasses = headers.indexOf('Assigned Classes');
  const idxBlock = findColumnIndexCI_(headers, 'Block_Name_&_Code'); // whitespace-tolerant, matches getRoleScope_'s own convention
  if (idxEmail === -1 || (idxDesignation === -1 && idxRole === -1)) {
    throw new Error('Responders sheet is missing Email/Designation/Role columns.');
  }

  const block = schoolCode ? getSchoolMeta_(schoolCode).block : ''; // Markscode.gs
  const testEmail = mintTestLoginEmail_();

  const newRow = new Array(headers.length).fill('');
  newRow[idxEmail] = testEmail;
  sheet.appendRow(newRow);
  const rowNum = sheet.getLastRow();

  function setCell_(idx, value) {
    if (idx !== -1) sheet.getRange(rowNum, idx + 1).setValue(value);
  }
  setCell_(idxName, 'TEST LOGIN - delete this row when done testing');
  setCell_(idxDesignation, designation);
  setCell_(idxRole, role);
  setCell_(idxSchoolCode, schoolCode);
  setCell_(idxClasses, classes.join(';')); // same semicolon convention parseResponderRoleList_ (Utilities.gs) expects
  if (idxBlock !== -1) sheet.getRange(rowNum, idxBlock + 1).setValue(block);

  clearAllCaches_(); // Utilities.gs
  clearMarksCaches_(); // Markscode.gs - see approveRegistration_'s comment (RegisterCode.gs) for why both are needed, not just one

  const continueToken = Utilities.getUuid();
  CacheService.getScriptCache().put(
    'wa_continue_' + continueToken,
    JSON.stringify({ email: testEmail, phone: '9999999999' }),
    2 * 60 * 60
  );
  const appParam = app ? 'app=' + encodeURIComponent(app) + '&' : '';
  const surveyParam = (!app && surveyId) ? 'survey=' + encodeURIComponent(surveyId) + '&' : '';
  return { link: PRODUCTION_WEBAPP_URL_ + '?' + appParam + surveyParam + 'continue=' + encodeURIComponent(continueToken) };
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Tuned to your MSG91 account - do not change unless verification breaks. */
function extractInboundMessage_(payload) {
  const candidates = [
    payload,
    payload.data,
    payload.entry && payload.entry[0] && payload.entry[0].changes && payload.entry[0].changes[0] && payload.entry[0].changes[0].value
  ].filter(Boolean);
  for (const c of candidates) {
    const phone = c.from || c.sender || (c.messages && c.messages[0] && c.messages[0].from);
    const text = c.text || (c.messages && c.messages[0] && c.messages[0].text && c.messages[0].text.body) || c.body;
    if (phone && text) return { phone: String(phone).replace(/\D/g, ''), text: String(text) };
  }
  return null;
}

/**
 * Parses an inbound "list reply" tap (a responder selecting a row from a
 * sendListMessage_ menu) out of the webhook payload - separate from
 * extractInboundMessage_ (plain text) since a tap arrives shaped
 * differently (interactive.list_reply, not a text body). Tried FIRST in
 * doPost, same defensive "try several candidate shapes" approach as
 * extractInboundMessage_, and equally UNTESTED against a real payload as of
 * 2026-08-30 - see sendListMessage_'s comment; use "Debug Last WhatsApp
 * Message"/LAST_WEBHOOK_PAYLOAD to see the actual shape MSG91 sends for a
 * list-reply tap and adjust the candidate paths below if this doesn't match.
 */
function extractInboundInteractive_(payload) {
  const candidates = [
    payload,
    payload.data,
    payload.entry && payload.entry[0] && payload.entry[0].changes && payload.entry[0].changes[0] && payload.entry[0].changes[0].value
  ].filter(Boolean);
  for (const c of candidates) {
    const msg = (c.messages && c.messages[0]) || c;
    const phone = msg.from || c.from || c.sender;
    const listReply = msg.interactive && msg.interactive.list_reply;
    if (phone && listReply && listReply.id) {
      return { phone: String(phone).replace(/\D/g, ''), listReplyId: listReply.id, listReplyTitle: listReply.title || '' };
    }
  }
  return null;
}

/** Tuned to your MSG91 account - do not change unless verification breaks. */
function sendSessionMessage_(phone, text) {
  const { authkey, integratedNumber } = getWhatsAppProps_();
  if (!authkey || !integratedNumber) return false;
  const payload = {
    integrated_number: integratedNumber,
    content_type: 'text',
    recipient_number: phone,
    text: text,
    payload: { to: phone, type: 'text', text: { body: text } }
  };
  /** @type {GoogleAppsScript.URL_Fetch.URLFetchRequestOptions} */
  const options = {
    method: 'post', contentType: 'application/json',
    headers: { authkey: authkey }, payload: JSON.stringify(payload), muteHttpExceptions: true
  };
  try {
    const res = UrlFetchApp.fetch('https://api.msg91.com/api/v5/whatsapp/whatsapp-outbound-message/', options);
    const status = res.getResponseCode();
    Logger.log('Send session message response (' + status + '): ' + res.getContentText());
    return status >= 200 && status < 300;
  } catch (e) {
    Logger.log('Send session message error: ' + e.message);
    return false;
  }
}

/**
 * Sends an interactive WhatsApp "list" message - a single reply that
 * expands into a tappable menu, rather than requiring the responder to type
 * a free-text keyword. Mirrors sendSessionMessage_'s payload shape
 * (content_type + a `payload` object matching WhatsApp Cloud API's own
 * message format, which MSG91 wraps - see extractInboundMessage_'s comment
 * on the same convention) - UNTESTED against a real MSG91 send as of
 * 2026-08-30. Per this project's own working style ("deploy, test live,
 * report exact error messages, then diagnose and fix incrementally"): send
 * one for real via "Debug Last WhatsApp Message" or a live "ConnectDIETChamba"
 * message, and adjust content_type/the interactive payload shape here
 * against whatever MSG91 actually rejects, the same way sendSessionMessage_
 * and extractInboundMessage_ were both originally tuned.
 *
 * `rowsOrSections` is either a flat array of { id, title, description? }
 * (the original shape - wrapped into a single 'Options' section, same as
 * always) OR an array of { title, rows: [...] } section objects directly
 * (2026-09-05, "organize this menu" - lets a caller group related rows
 * under their own labeled headings instead of one flat list) - detected by
 * whether the first entry already has its own `.rows`. `id` on each row is
 * whatever comes back in the inbound webhook payload's
 * interactive.list_reply.id when tapped (see extractInboundInteractive_
 * below), and is what doPost actually routes on.
 * `headerText` (2026-09-05) is the short title shown above the list body -
 * defaults to `buttonText` (the original behavior every other caller still
 * gets) if omitted, so this is purely additive.
 * WhatsApp caps a list at 10 rows TOTAL across every section, a row/section
 * title at 24 characters, and a row description around 72 characters - keep
 * all of that in mind if this menu grows.
 */
function sendListMessage_(phone, bodyText, buttonText, rowsOrSections, headerText) {
  const { authkey, integratedNumber } = getWhatsAppProps_();
  if (!authkey || !integratedNumber) return false;
  const rowPayload_ = r => r.description ? { id: r.id, title: r.title, description: r.description } : { id: r.id, title: r.title };
  const sections = (rowsOrSections.length && rowsOrSections[0].rows)
    ? rowsOrSections.map(sec => ({ title: sec.title, rows: sec.rows.map(rowPayload_) }))
    : [{ title: 'Options', rows: rowsOrSections.map(rowPayload_) }];
  // Confirmed against MSG91's own "Interactive Wa With List" API reference
  // (docs.msg91.com/whatsapp/interactive-whatsapp-list, 2026-08-30, after
  // the first guess - nested under a `payload` key like sendSessionMessage_
  // - came back 400 "interactive message details not found"): `interactive`
  // is a TOP-LEVEL field alongside recipient_number/integrated_number/
  // content_type, NOT nested inside a `payload`/`to`/`type` wrapper the way
  // the plain-text send is. Live-verified via the docs page's own "TRY"
  // button, which hit this exact shape and got back 401 (bad authkey, as
  // expected for a doc-page test) rather than a structural 400 - confirming
  // the shape itself is correct.
  const payload = {
    recipient_number: phone,
    integrated_number: integratedNumber,
    content_type: 'interactive',
    interactive: {
      type: 'list',
      header: { type: 'text', text: headerText || buttonText },
      body: { text: bodyText },
      action: {
        button: buttonText,
        sections: sections
      }
    }
  };
  /** @type {GoogleAppsScript.URL_Fetch.URLFetchRequestOptions} */
  const options = {
    method: 'post', contentType: 'application/json',
    headers: { authkey: authkey }, payload: JSON.stringify(payload), muteHttpExceptions: true
  };
  try {
    const res = UrlFetchApp.fetch('https://api.msg91.com/api/v5/whatsapp/whatsapp-outbound-message/', options);
    const status = res.getResponseCode();
    Logger.log('Send list message response (' + status + '): ' + res.getContentText());
    return status >= 200 && status < 300;
  } catch (e) {
    Logger.log('Send list message error: ' + e.message);
    return false;
  }
}

/**
 * Menu helper (Data Collection Engine > Show "ConnectDIETChamba" QR Code) - shows a QR code
 * encoding a wa.me deep link that pre-fills "ConnectDIETChamba" as the message text,
 * so scanning it and tapping Send is the entire "how do I start" journey
 * (see handleMyDataKeyword_ for what happens next). The QR image itself is
 * rendered by a free third-party API (api.qrserver.com) purely from the
 * link text - nothing about the link or the responder ever goes through
 * qrserver.com, since it never sees the visitor's phone, only whoever's
 * Sheets browser loads this dialog to fetch/print the image.
 */
function showMyDataQrCode() {
  requireEditorContext_();
  const ui = SpreadsheetApp.getUi();
  const { integratedNumber } = getWhatsAppProps_();
  if (!integratedNumber) {
    ui.alert('Set the MSG91_INTEGRATED_NUMBER Script Property first (Project Settings > Script Properties).');
    return;
  }
  const digits = String(integratedNumber).replace(/\D/g, '');
  const waLink = 'https://wa.me/' + digits + '?text=' + encodeURIComponent('ConnectDIETChamba');
  const qrImgUrl = 'https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=' + encodeURIComponent(waLink);
  const html = HtmlService.createHtmlOutput(
    '<div style="text-align:center;font-family:Arial,sans-serif;padding:8px;">' +
    '<img src="' + escapeHtmlServer_(qrImgUrl) + '" width="300" height="300" alt="QR code"><br><br>' +
    '<p>Scan to open WhatsApp with "ConnectDIETChamba" pre-filled, or share this link:</p>' +
    '<input style="width:90%;padding:6px;" readonly value="' + escapeHtmlServer_(waLink) + '" onclick="this.select()">' +
    '</div>'
  ).setWidth(380).setHeight(430);
  ui.showModalDialog(html, 'ConnectDIETChamba QR Code');
}