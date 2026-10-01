/**
 * ============================================================
 * EMAIL + PASSWORD LOGIN (PasswordAuth.js) - 2026-10-01
 * ============================================================
 * An ADDITIONAL way in, alongside the "ConnectDIETChamba" WhatsApp flow (Auth.js), because
 * WhatsApp is starting to charge for the messages that flow sends.
 *
 * The email address is the username. Only an email already approved on the Responders sheet
 * (getRolesForEmail_, Utilities.js - a self-registered person still pending approval has no
 * roles, so cannot get in) can set a password. There are NO new access rules: a successful
 * login mints exactly the two cached tokens every other endpoint already checks
 * (email_verified_token_<t> and session_<t>, same as verifyDeviceToken in Auth.js), so
 * requireVerifiedScope_/requireBuilderAccess_/requireVerifierAccess_ keep working unchanged.
 *
 * First-time setup and "forgot password" are the SAME flow: a 6-digit code is emailed (through the
 * person's Block mail relay, sendRoutedEmail_, Auth.js - no WhatsApp/SMS cost) and, with that
 * code, a new password is chosen. Entering the code proves control of the mailbox, and the
 * user is logged straight in.
 *
 * Storage: central spreadsheet, sheet "Credentials": Email | Salt | Hash | Algo | Set At | Last Login.
 * Only a salted, peppered, iterated hash is stored - never the password. The pepper lives in
 * Script Properties (PASSWORD_PEPPER), not in the sheet, so a copy of the sheet alone can't be
 * cracked offline. Apps Script has no bcrypt/scrypt, so this is PBKDF2-HMAC-SHA256 with a
 * modest iteration count (the platform is slow) - the lockout below is the main brute-force defence.
 *
 * Every function WITHOUT a trailing "_" here is callable by anyone on the internet through
 * google.script.run (see CLAUDE.md, Key Learnings) - so each one does its own checks, and none
 * reveals whether an email is registered.
 * ============================================================
 */

const PASSWORD_AUTH_ = {
  SHEET: 'Credentials',
  ALGO: 'PBKDF2-HMAC-SHA256/2000',
  ITERATIONS: 2000,
  MIN_LENGTH: 8,
  MAX_LENGTH: 128,
  RESET_CODE_TTL_SECONDS: 600,
  RESET_MAX_CODE_TRIES: 5,
  LOGIN_MAX_FAILS: 5,
  LOGIN_LOCK_SECONDS: 900
};

// ---------- hashing ----------

function getPasswordPepper_() {
  const props = PropertiesService.getScriptProperties();
  let pepper = props.getProperty('PASSWORD_PEPPER');
  if (!pepper) {
    pepper = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PASSWORD_PEPPER', pepper);
  }
  return pepper;
}

/** PBKDF2-HMAC-SHA256 (one 32-byte block), base64. salt is a per-user random string. */
function hashPassword_(password, salt) {
  const pwBytes = Utilities.newBlob(String(password)).getBytes();
  const saltBytes = Utilities.newBlob(salt + getPasswordPepper_()).getBytes();
  let u = Utilities.computeHmacSha256Signature(saltBytes.concat([0, 0, 0, 1]), pwBytes);
  const out = u.slice();
  for (let i = 1; i < PASSWORD_AUTH_.ITERATIONS; i++) {
    u = Utilities.computeHmacSha256Signature(u, pwBytes);
    for (let j = 0; j < out.length; j++) out[j] = out[j] ^ u[j];
  }
  return Utilities.base64Encode(out);
}

function constantTimeEquals_(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

/** Returns an error message, or '' if the password is acceptable. */
function passwordPolicyError_(password, email) {
  const p = String(password || '');
  if (p.length < PASSWORD_AUTH_.MIN_LENGTH) return 'Password must be at least ' + PASSWORD_AUTH_.MIN_LENGTH + ' characters.';
  if (p.length > PASSWORD_AUTH_.MAX_LENGTH) return 'Password is too long.';
  if (!/[A-Za-z]/.test(p) || !/[0-9]/.test(p)) return 'Password must contain at least one letter and one digit.';
  const local = String(email || '').split('@')[0].toLowerCase();
  if (local && p.toLowerCase() === local) return 'Password must not be the same as your email name.';
  return '';
}

// ---------- Credentials sheet ----------

function getOrCreateCredentialsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(PASSWORD_AUTH_.SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(PASSWORD_AUTH_.SHEET);
    sheet.appendRow(['Email', 'Salt', 'Hash', 'Algo', 'Set At', 'Last Login']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** { row (1-based), salt, hash } for this email, or null. */
function findCredential_(email) {
  const sheet = getOrCreateCredentialsSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const emails = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < emails.length; i++) {
    if (String(emails[i][0]).trim().toLowerCase() === email) {
      const r = sheet.getRange(i + 2, 1, 1, 6).getValues()[0];
      return { row: i + 2, salt: String(r[1]), hash: String(r[2]) };
    }
  }
  return null;
}

function saveCredential_(email, password) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { throw new Error('Could not save right now - please try again in a few seconds.'); }
  try {
    const salt = Utilities.getUuid();
    const hash = hashPassword_(password, salt);
    const sheet = getOrCreateCredentialsSheet_();
    const existing = findCredential_(email);
    const row = [email, salt, hash, PASSWORD_AUTH_.ALGO, new Date(), existing ? sheet.getRange(existing.row, 6).getValue() : ''];
    if (existing) sheet.getRange(existing.row, 1, 1, 6).setValues([row]);
    else sheet.appendRow(row);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** A changed/reset password ends every remembered-device session for that email (DeviceTokens, Auth.js). */
function deleteDeviceTokensForEmail_(email) {
  try {
    const sheet = getOrCreateDeviceTokensSheet_(); // Auth.js
    const values = sheet.getDataRange().getValues();
    const idxEmail = values[0].indexOf('Email');
    if (idxEmail === -1) return;
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][idxEmail]).trim().toLowerCase() === email) sheet.deleteRow(i + 1);
    }
  } catch (e) { Logger.log('deleteDeviceTokensForEmail_ failed: ' + e); }
}

// ---------- responder lookup + session minting ----------

/** { phone, schoolCode, block } from the person's first Responders row (phone/school/block may be ''). */
function lookupResponderContact_(email) {
  const result = { phone: '', schoolCode: '', block: '' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONDERS_SHEET_NAME);
  if (!sheet) return result;
  const values = sheet.getDataRange().getValues();
  const headers = values[CONFIG.HEADER_ROW - 1];
  const idxEmail = findColumnIndexCI_(headers, CONFIG.COL_EMAIL); // Markscode.js
  const idxPhone = findColumnIndexCI_(headers, 'WhatsAppNumber');
  const idxSchool = findColumnIndexCI_(headers, 'School Code');
  const idxBlock = findColumnIndexCI_(headers, 'Block');
  if (idxEmail === -1) return result;
  values.slice(CONFIG.HEADER_ROW).some(function (r) {
    if (String(r[idxEmail] || '').trim().toLowerCase() !== email) return false;
    if (!result.phone && idxPhone !== -1) result.phone = normalizePhone_(r[idxPhone]); // Auth.js
    if (!result.schoolCode && idxSchool !== -1) result.schoolCode = String(r[idxSchool] || '').trim();
    if (!result.block && idxBlock !== -1) result.block = String(r[idxBlock] || '').trim();
    return result.phone && result.schoolCode && result.block;
  });
  if (!result.block && result.schoolCode) {
    try { result.block = getSchoolMeta_(result.schoolCode).block; } catch (e) {}
  }
  return result;
}

/** Same shape verifyDeviceToken (Auth.js) returns, so each page's existing success handling works as-is. */
function mintPasswordSession_(email) {
  const contact = lookupResponderContact_(email);
  const cache = CacheService.getScriptCache();
  const emailToken = Utilities.getUuid();
  cache.put('email_verified_token_' + emailToken, email, CONFIG.EMAIL_OTP.VERIFIED_TOKEN_TTL_SECONDS);
  const waToken = Utilities.getUuid();
  cache.put('session_' + waToken, JSON.stringify({ status: 'verified', phone: contact.phone, email: email, via: 'password' }), CONFIG.WHATSAPP_OTP.SESSION_EXPIRY_MINUTES * 60);
  logActivity_(ACTIVITY_TYPES.LOGIN_VERIFIED, { email: email, phone: contact.phone }); // Utilities.js
  return { valid: true, email: email, emailToken: emailToken, waToken: waToken, roles: getRolesForEmail_(email), identity: getResponderIdentitySummary_(email) };
}

function cleanEmail_(email) {
  const e = String(email || '').trim().toLowerCase();
  return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e) && e.length <= 254 ? e : '';
}

// ---------- login ----------

function loginFailKey_(email) { return 'pwfail_' + email; }
function loginLockKey_(email) { return 'pwlock_' + email; }

/** PUBLIC. Email + password -> the same object verifyDeviceToken returns ({valid:true, emailToken, waToken, ...}) or {valid:false, message}. */
function passwordLogin(email, password) {
  const addr = cleanEmail_(email);
  const generic = { valid: false, message: 'Incorrect email or password.' };
  if (!addr || !password || String(password).length > PASSWORD_AUTH_.MAX_LENGTH) return generic;
  const cache = CacheService.getScriptCache();

  const lockedUntil = Number(cache.get(loginLockKey_(addr)) || '0');
  if (lockedUntil > Date.now()) {
    return { valid: false, locked: true, message: 'Too many incorrect attempts. Please try again in ' + Math.ceil((lockedUntil - Date.now()) / 60000) + ' minute(s), or use "Forgot / set password".' };
  }

  // Always do one hash, found or not, so a response doesn't give away whether the email has a password.
  const cred = findCredential_(addr);
  const computed = hashPassword_(password, cred ? cred.salt : 'no-such-user-salt');
  const ok = !!cred && constantTimeEquals_(computed, cred.hash) && getRolesForEmail_(addr).length > 0;

  if (!ok) {
    const fails = Number(cache.get(loginFailKey_(addr)) || '0') + 1;
    if (fails >= PASSWORD_AUTH_.LOGIN_MAX_FAILS) {
      cache.put(loginLockKey_(addr), String(Date.now() + PASSWORD_AUTH_.LOGIN_LOCK_SECONDS * 1000), PASSWORD_AUTH_.LOGIN_LOCK_SECONDS);
      cache.remove(loginFailKey_(addr));
    } else {
      cache.put(loginFailKey_(addr), String(fails), PASSWORD_AUTH_.LOGIN_LOCK_SECONDS);
    }
    return generic;
  }

  cache.remove(loginFailKey_(addr));
  try { getOrCreateCredentialsSheet_().getRange(cred.row, 6).setValue(new Date()); } catch (e) {}
  return mintPasswordSession_(addr);
}

// ---------- first-time setup / forgot password (emailed code) ----------

function resetCodeKey_(email) { return 'pwreset_code_' + email; }
function resetTriesKey_(email) { return 'pwreset_tries_' + email; }
function hashResetCode_(email, code) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, email + '|' + code + '|' + getPasswordPepper_()));
}

/**
 * PUBLIC. Emails a 6-digit code to a registered address. Always answers the same way for a registered and an
 * unregistered address (so it can't be used to find out who is registered); only a send FAILURE is reported.
 * Rate-limited per address (checkAndRecordOtpAttempt_, Auth.js): 2 sends, then a 10-minute block.
 */
function passwordRequestReset(email) {
  const addr = cleanEmail_(email);
  const done = { status: 'sent', message: 'If this email is registered with DIET Chamba, a 6-digit code has been sent to it. It is valid for 10 minutes.' };
  if (!addr) return { status: 'error', message: 'Please enter a valid email address.' };
  const rl = checkAndRecordOtpAttempt_('pwreset', addr); // Auth.js
  if (rl.blocked) return { status: 'blocked', message: rl.message, remainingSeconds: rl.remainingSeconds };
  if (getRolesForEmail_(addr).length === 0) return done; // not (yet) an approved responder - say nothing

  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  const code = ('000000' + (Math.abs((bytes[0] << 24) | (bytes[1] << 16) | (bytes[2] << 8) | bytes[3]) % 1000000)).slice(-6);
  const cache = CacheService.getScriptCache();
  cache.put(resetCodeKey_(addr), hashResetCode_(addr, code), PASSWORD_AUTH_.RESET_CODE_TTL_SECONDS);
  cache.remove(resetTriesKey_(addr));

  const sent = sendRoutedEmail_(lookupResponderContact_(addr).block, addr, // Auth.js
    'Your ' + CONFIG.APP_TITLE + ' password code',
    'Your code to set or reset your password is:\n\n    ' + code + '\n\nIt is valid for 10 minutes. ' +
    'If you did not ask for this, you can ignore this email - your password has not been changed.');
  if (!sent) {
    refundOtpAttempt_('pwreset', addr); // Auth.js - infrastructure failure, not the user's doing
    cache.remove(resetCodeKey_(addr));
    return { status: 'error', message: 'We could not send the email just now. Please try again in a few minutes.' };
  }
  return done;
}

/** PUBLIC. Code from the email + a new password -> saves it and logs the person in (returns passwordLogin's success object) or {valid:false, message}. */
function passwordResetConfirm(email, code, newPassword) {
  const addr = cleanEmail_(email);
  const bad = { valid: false, message: 'That code is incorrect or has expired. Please request a new one.' };
  if (!addr || !code) return bad;
  const cache = CacheService.getScriptCache();
  const stored = cache.get(resetCodeKey_(addr));
  if (!stored) return bad;

  const tries = Number(cache.get(resetTriesKey_(addr)) || '0') + 1;
  if (tries > PASSWORD_AUTH_.RESET_MAX_CODE_TRIES) {
    cache.remove(resetCodeKey_(addr));
    return bad;
  }
  cache.put(resetTriesKey_(addr), String(tries), PASSWORD_AUTH_.RESET_CODE_TTL_SECONDS);
  if (!constantTimeEquals_(hashResetCode_(addr, String(code).trim()), stored)) return bad;

  const problem = passwordPolicyError_(newPassword, addr);
  if (problem) return { valid: false, message: problem, codeStillValid: true };
  if (getRolesForEmail_(addr).length === 0) return bad;

  saveCredential_(addr, newPassword);
  cache.remove(resetCodeKey_(addr));
  cache.remove(resetTriesKey_(addr));
  cache.remove(loginFailKey_(addr));
  cache.remove(loginLockKey_(addr));
  clearOtpAttempts_('pwreset', addr); // Auth.js
  deleteDeviceTokensForEmail_(addr);
  return mintPasswordSession_(addr);
}

// ---------- change password (already logged in) ----------

/** PUBLIC. Needs a live verified session for this email PLUS the current password (if one is set). */
function passwordChange(email, emailToken, waToken, currentPassword, newPassword) {
  const addr = cleanEmail_(email);
  if (!addr || !isEmailVerified_(addr, emailToken) || !getVerifiedWhatsAppSession_(waToken, addr)) { // Auth.js
    return { status: 'error', message: 'Please log in again first.' };
  }
  const cache = CacheService.getScriptCache();
  const lockedUntil = Number(cache.get(loginLockKey_(addr)) || '0');
  if (lockedUntil > Date.now()) return { status: 'error', message: 'Too many incorrect attempts. Please try again later.' };

  const cred = findCredential_(addr);
  if (cred) {
    const ok = constantTimeEquals_(hashPassword_(currentPassword || '', cred.salt), cred.hash);
    if (!ok) {
      const fails = Number(cache.get(loginFailKey_(addr)) || '0') + 1;
      if (fails >= PASSWORD_AUTH_.LOGIN_MAX_FAILS) cache.put(loginLockKey_(addr), String(Date.now() + PASSWORD_AUTH_.LOGIN_LOCK_SECONDS * 1000), PASSWORD_AUTH_.LOGIN_LOCK_SECONDS);
      else cache.put(loginFailKey_(addr), String(fails), PASSWORD_AUTH_.LOGIN_LOCK_SECONDS);
      return { status: 'error', message: 'Your current password is incorrect.' };
    }
  }
  const problem = passwordPolicyError_(newPassword, addr);
  if (problem) return { status: 'error', message: problem };
  saveCredential_(addr, newPassword);
  cache.remove(loginFailKey_(addr));
  deleteDeviceTokensForEmail_(addr);
  return { status: 'success', message: 'Password changed.' };
}

// ---------- admin ----------

/** Run from the editor: removes someone's password (they can set a new one via "Forgot / set password"). */
function adminClearPassword() {
  requireEditorContext_(); // Utilities.js
  const email = cleanEmail_(Browser.inputBox('Clear the password of which email?'));
  if (!email) { Logger.log('No valid email entered.'); return; }
  const cred = findCredential_(email);
  if (cred) getOrCreateCredentialsSheet_().deleteRow(cred.row);
  deleteDeviceTokensForEmail_(email);
  Logger.log(cred ? 'Password cleared for ' + email + '.' : 'No password was set for ' + email + '.');
}
