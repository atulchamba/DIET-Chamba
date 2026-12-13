/**
 * ============================================================
 * TEACHER CODE + SMS LOGIN (SmsLogin.js) - PILOT, 2026-12-13
 * ============================================================
 * A third way in, alongside email + password (PasswordAuth.js) and the
 * WhatsApp keyword (Auth.js, no longer usable without a paid MSG91 plan).
 * Costs nothing to run: no message is ever SENT by us.
 *
 *   1. The teacher enters their Teacher Code (National_Code) on any page's
 *      login box (PasswordLogin.html).
 *   2. smsLoginStart looks the code up in TeacherLookup (separate "Teachers
 *      Data" spreadsheet) and shows a one-time code: "send DIET 482913 to
 *      <our number>".
 *   3. The teacher sends that SMS from their own mobile. A spare Android phone
 *      (SIM number = SMS_LOGIN_.RECEIVER_NUMBER) runs the open-source
 *      "Incoming SMS to URL forwarder" app, which POSTs {from, text} to
 *      doPost (Auth.js) at <live /exec URL>?channel=sms&secret=<SMS_WEBHOOK_SECRET>.
 *   4. handleSmsWebhook_ accepts it only if the code is live AND the sender is
 *      exactly the mobile number TeacherLookup holds for that teacher.
 *   5. The page polls smsLoginPoll; once verified it gets the same session
 *      tokens password login mints (mintPasswordSession_), so every app's
 *      existing access checks work unchanged. Identity stays the EMAIL: the
 *      teacher's `emailid` in TeacherLookup must also be on Responders with a
 *      role, or login is refused.
 *
 * Setup: run showSmsLoginSetup() from the editor; it creates the webhook
 * secret and prints the URL for the forwarder app.
 *
 * Every function WITHOUT a trailing "_" is callable by anyone through
 * google.script.run (CLAUDE.md, Key Learnings), so each checks its own input.
 * ============================================================
 */

const SMS_LOGIN_ = {
  LOOKUP_SPREADSHEET_ID: '15Ab4JRKoNTYKzc-UesvHkvGMqIpvxwXpicdQS7lbfes', // "Teachers Data"
  LOOKUP_SHEET: 'TeacherLookup',
  COL_CODE: 'National_Code',
  COL_MOBILE: 'Mobile_No',   // must hold the FULL 10-digit number; masked ("85XXXXXX93") rows can't use SMS login
  COL_EMAIL: 'emailid',
  RECEIVER_NUMBER: '7876248058', // the spare Android phone's SIM number, 10 digits - SMS login is off while blank
  KEYWORD: 'DIET',
  CODE_TTL_SECONDS: 300,
  LOOKUP_CACHE_SECONDS: 600 // a TeacherLookup edit reaches logins within 10 minutes
};

// ---------- TeacherLookup ----------

/**
 * Teacher Code -> { mobile, email } or null. Reads the sheet on a miss and caches just that one
 * teacher's row for LOOKUP_CACHE_SECONDS (the whole 6,000-row sheet is too big for one cache entry).
 */
function findTeacherForSms_(teacherCode) {
  const code = String(teacherCode || '').trim().toUpperCase();
  const cache = CacheService.getScriptCache();
  const key = 'smslogin_t_' + code;
  const cached = cache.get(key);
  if (cached) return cached === 'none' ? null : JSON.parse(cached);

  const sheet = SpreadsheetApp.openById(SMS_LOGIN_.LOOKUP_SPREADSHEET_ID).getSheetByName(SMS_LOGIN_.LOOKUP_SHEET);
  if (!sheet) throw new Error('Sheet "' + SMS_LOGIN_.LOOKUP_SHEET + '" not found.');
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const iCode = headers.indexOf(SMS_LOGIN_.COL_CODE);
  const iMobile = headers.indexOf(SMS_LOGIN_.COL_MOBILE);
  const iEmail = headers.indexOf(SMS_LOGIN_.COL_EMAIL);
  if (iCode === -1 || iMobile === -1 || iEmail === -1) {
    throw new Error('TeacherLookup is missing one of: ' + [SMS_LOGIN_.COL_CODE, SMS_LOGIN_.COL_MOBILE, SMS_LOGIN_.COL_EMAIL].join(', '));
  }
  let found = null;
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (String(r[iCode] || '').trim().toUpperCase() !== code) continue;
    const rawMobile = String(r[iMobile] || '').trim();
    // Only a real number counts - a masked "85XXXXXX93" must never match anything.
    const digits = /x/i.test(rawMobile) ? '' : normalizePhone_(rawMobile); // Auth.js
    found = { mobile: digits.length === 10 ? digits : '', email: cleanEmail_(r[iEmail]) }; // cleanEmail_: PasswordAuth.js
    break;
  }
  cache.put(key, found ? JSON.stringify(found) : 'none', SMS_LOGIN_.LOOKUP_CACHE_SECONDS);
  return found;
}

// ---------- public: start + poll ----------

/**
 * PUBLIC. Teacher Code -> { ok:true, nonce, code, keyword, receiver, last4, expiresInSeconds } or { ok:false, message }.
 * Rate-limited per Teacher Code (checkAndRecordOtpAttempt_, Auth.js).
 */
function smsLoginStart(teacherCode) {
  const code = String(teacherCode || '').trim().toUpperCase();
  if (!/^[A-Z0-9]{4,20}$/.test(code)) return { ok: false, message: 'Enter your Teacher Code, e.g. TP12345678.' };
  const receiver = normalizePhone_(SMS_LOGIN_.RECEIVER_NUMBER);
  if (receiver.length !== 10) return { ok: false, message: 'SMS login is not switched on yet. Please use email and password.' };

  const rate = checkAndRecordOtpAttempt_('smslogin', code);
  if (rate.blocked) return { ok: false, message: rate.message };

  const t = findTeacherForSms_(code);
  if (!t) return { ok: false, message: 'This Teacher Code was not found. Please check it.' };
  if (!t.mobile) return { ok: false, message: 'Your mobile number is not on record yet. Please ask DIET Chamba to add it, or use email and password.' };
  if (!t.email || getRolesForEmail_(t.email).length === 0) { // Utilities.js
    return { ok: false, message: 'You are not registered on the portal yet. Please ask DIET Chamba to register you.' };
  }

  const cache = CacheService.getScriptCache();
  let otp = '';
  for (let i = 0; i < 5 && !otp; i++) {
    const candidate = String(Math.floor(100000 + Math.random() * 900000));
    if (!cache.get('smslogin_otp_' + candidate)) otp = candidate;
  }
  if (!otp) return { ok: false, message: 'Busy right now. Please try again in a minute.' };

  const nonce = Utilities.getUuid();
  cache.put('smslogin_otp_' + otp, JSON.stringify({ nonce: nonce, mobile: t.mobile, email: t.email, teacherCode: code }), SMS_LOGIN_.CODE_TTL_SECONDS);
  cache.put('smslogin_nonce_' + nonce, JSON.stringify({ status: 'pending' }), SMS_LOGIN_.CODE_TTL_SECONDS + 60);
  return {
    ok: true,
    nonce: nonce,
    code: otp,
    keyword: SMS_LOGIN_.KEYWORD,
    receiver: receiver,
    last4: t.mobile.slice(-4),
    expiresInSeconds: SMS_LOGIN_.CODE_TTL_SECONDS
  };
}

/**
 * PUBLIC. Called by the page every few seconds with the nonce smsLoginStart gave it.
 * -> { status:'pending' } | { status:'expired' } | { status:'verified', ...mintPasswordSession_ result }.
 * The nonce is a random UUID only the starting page knows, and is consumed on success.
 */
function smsLoginPoll(nonce) {
  const n = String(nonce || '');
  if (!/^[0-9a-f-]{36}$/i.test(n)) return { status: 'expired' };
  const cache = CacheService.getScriptCache();
  const raw = cache.get('smslogin_nonce_' + n);
  if (!raw) return { status: 'expired' };
  const rec = JSON.parse(raw);
  if (rec.status !== 'verified') return { status: 'pending' };
  cache.remove('smslogin_nonce_' + n);
  if (getRolesForEmail_(rec.email).length === 0) return { status: 'expired' };
  const session = mintPasswordSession_(rec.email); // PasswordAuth.js
  session.status = 'verified';
  return session;
}

// ---------- inbound SMS (called from doPost, Auth.js) ----------

function isSmsWebhookSecretValid_(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('SMS_WEBHOOK_SECRET');
  const provided = e && e.parameter && e.parameter.secret;
  return !!expected && provided === expected;
}

/** doPost(e) hands over every request carrying ?channel=sms. Fail-closed without the secret. */
function handleSmsWebhook_(e) {
  if (!isSmsWebhookSecretValid_(e)) {
    Logger.log('SMS webhook rejected: missing/incorrect secret.');
    return jsonOut_({ ok: false, error: 'unauthorized' }); // Auth.js
  }
  const raw = (e.postData && e.postData.contents) || '';
  const props = PropertiesService.getScriptProperties();
  props.setProperty('LAST_SMS_PAYLOAD', raw.slice(0, 2000));
  props.setProperty('LAST_SMS_AT', new Date().toISOString());

  let payload;
  try { payload = JSON.parse(raw); } catch (err) { return jsonOut_({ ok: true, note: 'not JSON' }); }
  const parsed = extractInboundMessage_(payload); // Auth.js - reads {from, text}, the forwarder's shape
  if (!parsed) return jsonOut_({ ok: true, note: 'no from/text' });

  const re = new RegExp('\\b' + SMS_LOGIN_.KEYWORD + '\\W*(\\d{6})\\b', 'i');
  const m = re.exec(parsed.text);
  if (!m) return jsonOut_({ ok: true, note: 'no login code in text' });

  const cache = CacheService.getScriptCache();
  const otpKey = 'smslogin_otp_' + m[1];
  const recRaw = cache.get(otpKey);
  if (!recRaw) return jsonOut_({ ok: true, note: 'code unknown or expired' });
  const rec = JSON.parse(recRaw);

  // The whole point: the code only counts when it comes FROM that teacher's own mobile.
  // A mismatch doesn't burn the code, so a mistaken sender can't lock the real teacher out.
  if (normalizePhone_(parsed.phone) !== rec.mobile) {
    Logger.log('SMS login: code ' + m[1] + ' sent from a number that is not ' + rec.teacherCode + "'s.");
    return jsonOut_({ ok: true, note: 'sender does not match' });
  }

  cache.remove(otpKey);
  cache.put('smslogin_nonce_' + rec.nonce, JSON.stringify({ status: 'verified', email: rec.email }), SMS_LOGIN_.CODE_TTL_SECONDS);
  Logger.log('SMS login verified for ' + rec.teacherCode);
  return jsonOut_({ ok: true, note: 'verified' });
}

// ---------- editor-only helpers ----------

/**
 * Run from the editor (function dropdown > Run). Creates SMS_WEBHOOK_SECRET if missing and prints the
 * URL to paste into the forwarder app, plus the last SMS that arrived (if any). Uses the LIVE deployment
 * URL, never @HEAD, because the phone can't sign in to Google.
 */
function showSmsLoginSetup() {
  requireEditorContext_(); // Utilities.js
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SMS_WEBHOOK_SECRET');
  if (!secret) {
    secret = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('SMS_WEBHOOK_SECRET', secret);
    Logger.log('Created a new SMS_WEBHOOK_SECRET.');
  }
  Logger.log('Receiver number in code (SMS_LOGIN_.RECEIVER_NUMBER): ' + (SMS_LOGIN_.RECEIVER_NUMBER || '(blank - SMS login is OFF)'));
  Logger.log('Webhook URL for the forwarder app:');
  Logger.log(PRODUCTION_WEBAPP_URL_ + '?channel=sms&secret=' + secret); // Auth.js
  Logger.log('Last SMS received at: ' + (props.getProperty('LAST_SMS_AT') || 'never'));
  Logger.log('Last SMS payload: ' + (props.getProperty('LAST_SMS_PAYLOAD') || '(none)'));
}
