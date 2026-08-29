/**
 * ============================================================
 * AUTHENTICATION (Auth.gs) Atul
 * ============================================================
 * Every function/config in this file exists to answer ONE question: "is
 * this person who they claim to be?" - the "mydata" WhatsApp keyword (via
 * the MSG91 webhook), the resulting instant-verify email link, "remember
 * this device" (session-scoped, forgotten when the tab closes), rate
 * limiting on all of the above, and the Block mail relay routing used to
 * deliver that email. Shared by every app in this project (Survey Engine,
 * Marks Collection, and any future app) - they all authenticate the same
 * way, and no web app link is ever shared with anyone; "mydata" is the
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
function clearBlockRelayCache() {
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
          // first would authenticate "mydata" as the WRONG person - a real
          // identity mix-up, not just a cosmetic data-quality issue - so
          // fail closed instead: mark it ambiguous below rather than guess.
          ambiguousPhones.push(phone);
        }
      });
    }
  }
  ambiguousPhones.forEach(phone => {
    Logger.log('getWhatsAppNumberMap_: WhatsApp number ending ' + phone + ' is recorded against more than one different email in Responders - refusing to auto-match it via "mydata" until the duplicate row(s) are fixed.');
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

function verifyContinueToken(continueToken) {
  if (!continueToken) return { valid: false };
  const cache = CacheService.getScriptCache();
  const key = 'wa_continue_' + continueToken;
  const raw = cache.get(key);
  if (!raw) return { valid: false };

  const data = JSON.parse(raw);
  const email = String(data.email || '').trim().toLowerCase();
  if (!email) return { valid: false };

  const emailToken = Utilities.getUuid();
  cache.put('email_verified_' + email, emailToken, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);

  const waToken = Utilities.getUuid().split('-')[0].toUpperCase();
  cache.put('session_' + waToken, JSON.stringify({ status: 'verified', phone: normalizePhone_(data.phone) }), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);

  // prefill is only ever present on a "register <code> <name> <email>" link
  // (see handleRegisterKeyword_) - undefined for every other continue-link
  // this same function handles ("mydata", plain "register email"), which
  // resolves to null here exactly as if it had never been included.
  return { valid: true, email: email, emailToken: emailToken, waToken: waToken, roles: getRolesForEmail_(email), identity: getResponderIdentitySummary_(email), prefill: data.prefill || null };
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

function isEmailVerified_(email, token) {
  if (!email || !token) return false;
  const cached = CacheService.getScriptCache().get('email_verified_' + String(email).trim().toLowerCase());
  return cached === token;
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
  const waSession = getVerifiedWhatsAppSession_(whatsappSessionToken);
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
  if (!(expires instanceof Date) || isNaN(expires) || expires < new Date()) return { valid: false };

  const email = String(row[idxEmail]).trim().toLowerCase();
  const phone = idxPhone !== -1 ? String(row[idxPhone] || '').trim().replace(/^\+/, '') : '';

  const emailToken = Utilities.getUuid();
  CacheService.getScriptCache().put('email_verified_' + email, emailToken, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);

  const waToken = Utilities.getUuid().split('-')[0].toUpperCase();
  CacheService.getScriptCache().put('session_' + waToken, JSON.stringify({ status: 'verified', phone: phone }), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);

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
function cleanupExpiredDeviceTokens() {
  const sheet = getOrCreateDeviceTokensSheet_();
  const values = sheet.getDataRange().getValues();
  const idxExpires = values[0].indexOf('Expires At');
  if (idxExpires === -1) return;
  const now = new Date();
  let deleted = 0;
  for (let i = values.length - 1; i >= 1; i--) {
    const expires = new Date(values[i][idxExpires]);
    if (!(expires instanceof Date) || isNaN(expires) || expires < now) {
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

function getVerifiedWhatsAppSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('session_' + token);
  if (!raw) return null;
  const session = JSON.parse(raw);
  return session.status === 'verified' ? session : null;
}

/**
 * The Survey app's ENTIRE entry point - no web app link is ever shared
 * with responders. Everything begins with them spontaneously messaging
 * "mydata" from their own WhatsApp number, with no prior browser session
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
 * specific survey - "mydata" doesn't say which one, so they land on the
 * picker already verified and choose from there). Clicking that link is
 * what actually completes verification for BOTH channels - see
 * verifyContinueToken in this file, and tryContinueTokenLogin_ in
 * Index.html, which also immediately issues a "remembered device" token
 * (kept alive for as long as that browser tab stays open) so picking a
 * SPECIFIC survey afterward (a full page navigation) doesn't require
 * messaging "mydata" all over again.
 *
 * On no match: there is no fallback here (unlike the old button-driven
 * flow, there's no waiting browser session to fall back into an OTP
 * screen for) - just a clear WhatsApp reply explaining they're not
 * registered.
 */
function handleMyDataKeyword_(phone) {
  const normalizedPhone = normalizePhone_(phone);
  const rateLimit = checkAndRecordOtpAttempt_('mydata_keyword', normalizedPhone);
  if (rateLimit.blocked) {
    sendSessionMessage_(phone, rateLimit.message);
    return jsonOut_({ ok: true, note: 'rate limited' });
  }

  const map = getWhatsAppNumberMap_();
  const matched = map[normalizedPhone];
  if (matched && matched.ambiguous) {
    sendSessionMessage_(phone,
      'This WhatsApp number is linked to more than one account in our records, so we can\'t safely tell which one is yours. ' +
      'Please contact Atul Mahajan, DIET Chamba @ 78762 48058 to get this fixed.');
    return jsonOut_({ ok: true, note: 'mydata: ambiguous number' });
  }
  if (!matched) {
    sendSessionMessage_(phone,
      'This WhatsApp number is not registered for ' + CONFIG.APP_TITLE + '. ' +
      'To register yourself, message: register youremail@example.com');
    return jsonOut_({ ok: true, note: 'mydata: unrecognized number' });
  }

  const block = matched.schoolCode ? getSchoolMeta_(matched.schoolCode).block : ''; // getSchoolMeta_ is in MarksCode.gs
  const continueToken = Utilities.getUuid();
  CacheService.getScriptCache().put(
    'wa_continue_' + continueToken,
    JSON.stringify({ email: matched.email, phone: phone }),
    CONTINUE_LINK_VALID_HOURS * 60 * 60
  );

  const link = ScriptApp.getService().getUrl() + '?continue=' + encodeURIComponent(continueToken);
  const emailSent = sendRoutedEmail_(block, matched.email,
    'Continue to ' + CONFIG.APP_TITLE,
    'Your WhatsApp number is recognized. Tap this link to continue:\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours, and you can use it more than once during that time.\n\n' +
    'If you did not request this, you can ignore this email.'
  );
  if (!emailSent) refundOtpAttempt_('mydata_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment

  sendSessionMessage_(phone, emailSent
    ? 'Thanks! We recognized your WhatsApp number. Check your registered email (' + matched.email + ') for a link to continue.'
    : 'We recognized your WhatsApp number, but could not send the confirmation email right now. Please try again in a moment.');

  return jsonOut_({ ok: true, note: emailSent ? 'mydata: instant-verify email sent' : 'mydata: email send failed' });
}

/**
 * "register <email>" OR "register <National_Code> <Name> <email>" -
 * onboarding path for someone whose data ISN'T available with us yet (see
 * handleMyDataKeyword_'s "no match" case above, which has no fallback of
 * its own). "mydata" only works by looking up an EXISTING Responders row's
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
 * sends the SAME kind of instant-verify link "mydata" sends, pointed at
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
 * Deliberately kept separate from "mydata" rather than folding into it: an
 * already-registered person messaging "register" by mistake gets told to
 * use "mydata" instead (and vice versa) - the two keywords stay simple,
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
  // start a second registration; "mydata" already works for them.
  if (getWhatsAppNumberMap_()[normalizedPhone]) {
    sendSessionMessage_(phone, 'This WhatsApp number is already registered for ' + CONFIG.APP_TITLE + '. Please message "mydata" instead.');
    return jsonOut_({ ok: true, note: 'register: phone already registered' });
  }
  // This exact email already belongs to an approved person (presumably
  // under a different phone number) - registering again would just create
  // a confusing duplicate row.
  if (getRolesForEmail_(email).length > 0) {
    sendSessionMessage_(phone, 'This email is already registered under a different WhatsApp number. Please message "mydata" from your registered number, or contact Atul Mahajan, DIET Chamba @ 78762 48058 to update it.');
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
  CacheService.getScriptCache().put(
    'wa_continue_' + continueToken,
    JSON.stringify({ email: email, phone: phone, prefill: prefill }),
    CONTINUE_LINK_VALID_HOURS * 60 * 60
  );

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
 * check "mydata" uses), and the change only actually takes effect once
 * they click a confirmation link sent to the NEW address (proving they
 * control it) - see confirmEmailChange_ below, which does the actual
 * Responders update. Deliberately its own keyword rather than a "mydata"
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
  CacheService.getScriptCache().put(
    'email_change_' + token,
    JSON.stringify({ oldEmail: matched.email, newEmail: newEmail, phone: phone }),
    CONTINUE_LINK_VALID_HOURS * 60 * 60
  );

  const block = matched.schoolCode ? getSchoolMeta_(matched.schoolCode).block : ''; // MarksCode.gs
  const link = ScriptApp.getService().getUrl() + '?app=changeemail&continue=' + encodeURIComponent(token);
  const emailSent = sendRoutedEmail_(block, newEmail,
    'Confirm your new email for ' + CONFIG.APP_TITLE,
    'Tap this link to confirm this is your new email and finish updating your registration:\n\n' + link +
    '\n\nThis link stays active for ' + CONTINUE_LINK_VALID_HOURS + ' hours. Your registered email stays unchanged until you tap it.\n\n' +
    'If you did not request this, you can ignore this email - your account is not affected.'
  );
  if (!emailSent) refundOtpAttempt_('changeemail_keyword', normalizedPhone); // infra failure, not user error - see refundOtpAttempt_'s comment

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
  const raw = cache.get(key);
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
  clearAllCaches(); // Utilities.gs
  clearMarksCaches(); // Markscode.gs - same reasoning as mintTestLogin's own post-write cache clear

  return { ok: true, message: 'Your email has been updated to ' + newEmail + '. You can message "mydata" from WhatsApp any time using your new email on file.' };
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
 * Menu helper (Survey Engine > Show Pending Registrations) - lists every
 * still-pending "Finish Registering" response (Responses_Register - see
 * RegisterCode.gs) so an admin doesn't have to open that spreadsheet
 * directly to see who's waiting. Unlike an earlier version of this flow,
 * there is no Responders row to hand-approve/reject here any more -
 * nothing is written to Responders until an immediate senior actually
 * approves the person via the Verify web app (see approveRegistration_,
 * RegisterCode.gs); this is a read-only status list, not an action point.
 */
function showPendingRegistrationsPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getOrCreateSurveyResponseSheet_(REGISTER_SURVEY_CONFIG.SURVEY_ID, null); // SurveysCode.gs
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('Pending Registrations', 'None right now.', ui.ButtonSet.OK); return; }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idxEmail = headers.indexOf("Responder's Email");
  const idxStatus = headers.indexOf('Verification Status');
  const idxTimestamp = headers.indexOf('Timestamp');
  const def = getSurveyDefinition(REGISTER_SURVEY_CONFIG.SURVEY_ID); // SurveysCode.gs - cached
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

  ui.alert('Pending Registrations',
    pending.length
      ? pending.join('\n') + '\n\nThese are reviewed by each person\'s immediate senior via the Verify web app - see notifyAdminOfPendingRegistration_\'s comment (RegisterCode.gs) for what to do if nobody\'s Verify list ever surfaces one.'
      : 'None right now.',
    ui.ButtonSet.OK);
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

function doPost(e) {
  try {
    if (!isWebhookSecretValid_(e)) {
      Logger.log('doPost rejected: missing/incorrect webhook secret.');
      return jsonOut_({ ok: false, error: 'unauthorized' });
    }

    const raw = e.postData.contents;
    Logger.log('Inbound webhook payload: ' + raw);
    PropertiesService.getScriptProperties().setProperty('LAST_WEBHOOK_PAYLOAD', raw);

    const payload = JSON.parse(raw);
    const parsed = extractInboundMessage_(payload);
    if (!parsed) return jsonOut_({ ok: true, note: 'no message found in payload' });

    // "mydata" is the ONLY entry point for both apps now - no web app link
    // is ever shared with responders at all; everything begins with them
    // spontaneously messaging this keyword. Matched loosely - case-
    // insensitive AND with all whitespace stripped first, so "MyData",
    // "my data", "My  Data" all count.
    const normalizedText = parsed.text.replace(/\s+/g, '').toLowerCase();
    if (normalizedText === 'mydata') {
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
 * see the whole "mydata" phone-number reverse-lookup map at once - no
 * need to trigger a real WhatsApp message or dig through the Executions
 * list. Output appears in the same Execution log panel that opens
 * automatically after running, same as viewLastWebhookPayload.
 */
function viewLastWebhookPayload() {
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_WEBHOOK_PAYLOAD');
  Logger.log(raw || 'No webhook payload captured yet.');
  return raw;
}

/**
 * Menu helper (Survey Engine > Debug Last WhatsApp Message) - replays the
 * MOST RECENT real inbound webhook payload (whatever it was - "mydata",
 * "register ...", anything) through the exact same extraction/parsing
 * doPost itself uses (extractInboundMessage_, then the same "register "
 * regex, then parseRegisterArgs_), and shows every intermediate step. Pure
 * read-only replay - does NOT call handleRegisterKeyword_/
 * handleMyDataKeyword_ itself, so re-running this never sends a duplicate
 * email/WhatsApp reply or double-counts a rate limit. Use this to see
 * EXACTLY what a real WhatsApp message looked like by the time it reached
 * the server, instead of guessing from a dry-run test with hand-typed text.
 */
function debugLastRegisterAttemptPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_WEBHOOK_PAYLOAD');
  if (!raw) { ui.alert('No webhook payload captured yet - message the WhatsApp number first, then run this again.'); return; }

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

  Logger.log(lines.join('\n\n'));
  ui.alert('Debug Last WhatsApp Message', lines.join('\n\n'), ui.ButtonSet.OK);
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
 * Menu helper (Survey Engine > Log In As... (Test Any Role)) - opens a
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
  return {
    designations: getAllSchoolDesignationOptions_(), // RegisterCode.gs
    roles: getAllSchoolRoleOptions_() // RegisterCode.gs
  };
}

/** PUBLIC (google.script.run) - feeds TestLogin.html's cascading Block/Cluster/School dropdowns, same tree the real Location picker uses. */
function getLocationHierarchyForDialog() {
  return getLocationHierarchy_(); // Utilities.gs
}

/** PUBLIC (google.script.run) - feeds TestLogin.html's Classes checkboxes BEFORE a School is picked, same ALL_CLASS_OPTIONS_ (Utilities.gs) the real Show Classes selector starts from. Once a School is picked, TestLogin.html instead calls getClassOptionsForSchool (RegisterCode.gs) directly to narrow, same as the real selector. */
function getAllClassOptionsForDialog() {
  return { classes: ALL_CLASS_OPTIONS_ }; // Utilities.gs
}

/**
 * PUBLIC (google.script.run) - called by TestLogin.html's "Log In" button.
 * Lets you instantly authenticate as ANY Designation/Role/School/Classes
 * combination for testing (Super User, Survey Creator, Cluster Head,
 * Principal, Head Master, Head Teacher, CHT, HT, Teacher, ...) without
 * touching WhatsApp or email at all. Reuses the EXACT SAME one-time
 * continueToken mechanism a real "register"/"mydata" email link already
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
  designation = String(designation || '').trim();
  role = String(role || '').trim();
  classes = Array.isArray(classes) ? classes.map(c => String(c).trim()).filter(Boolean) : []; // written to Assigned Classes below - lets a minted test identity exercise the new per-school Classes identity-default too (a005d7f)
  schoolCode = String(schoolCode || '').trim();
  app = String(app || '').trim(); // '', 'marks', 'verify', or 'builder' - which app the minted link should land in, see doGet's app= routing (SurveysCode.gs)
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

  clearAllCaches(); // Utilities.gs
  clearMarksCaches(); // Markscode.gs - see approveRegistration_'s comment (RegisterCode.gs) for why both are needed, not just one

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