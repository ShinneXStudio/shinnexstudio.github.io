/**
 * BlitZ beta registration and beta keys (Google Apps Script, bound to the "BlitZ beta testers" Google Sheet).
 * Fully automatic, no approval step:
 *   1. The beta page posts a registration. It is saved to the "Testers" tab and the tester gets the download
 *      links by email straight away, plus a beta key if they gave a device code.
 *   2. Testers who install first copy the device code from BlitZ's locked screen and use "Get your beta key" on
 *      the beta page. The key is emailed to their registered address, never shown on the page.
 *   3. One key per device (the same code always gets the same key again), at most MAX_DEVICES per tester and
 *      KEY_LIMIT per platform (Android and Windows counted separately). When a platform is full, testers asking
 *      for it get a "beta is full, please wait for the official release" email, and you get a notice.
 *   4. Everyone who didn't get a key because the beta was full stays on the waitlist. When BlitZ is released,
 *      open the Sheet and use the menu BlitZ beta > Send release notice to waitlist (each person is emailed once).
 * Setup: run setup() once from the editor (Run > Allow), then Deploy > New deployment > Web app, Execute as Me, Anyone.
 */

// ---- Edit these ----
const WINDOWS_URL = 'https://github.com/emiyashirou19871016/Blitz/raw/main/downloads/BlitZ-Setup-3.4.0-beta.exe';
const ANDROID_APK_URL = 'https://github.com/emiyashirou19871016/Blitz/raw/main/downloads/BlitZ-3.4.0-beta.apk'; // for phones not using the Play test (needs a beta key)
const PLAY_URL = '';            // https://play.google.com/apps/testing/com.shinnexstudio.blitz once the closed test is live
const GROUP_URL = '';           // Google Group the Play closed test uses, if any (testers join it before opening PLAY_URL)
const FROM_NAME = 'ShinneXStudio';
const NOTIFY_OWNER = true;      // email OWNER_EMAIL on every registration (all details) and when a platform fills up
const OWNER_EMAIL = 'shinnexstudio@gmail.com';
const BETA_PAGE = 'https://emiyashirou19871016.github.io/Blitz/beta.html';
const KEY_LIMIT = 100;          // beta keys per platform: 100 for Android and 100 for Windows
const MAX_DEVICES = 3;          // beta keys per tester
const RELEASE_ANDROID_URL = 'https://play.google.com/store/apps/details?id=com.shinnexstudio.blitz'; // used by the release notice
const RELEASE_WINDOWS_URL = 'https://emiyashirou19871016.github.io/Blitz/#download';
// --------------------

const SHEET = 'Testers', KEYS = 'Keys';
const HEAD = ['Registered at', 'Name', 'Google account email', 'Phone model', 'Testing on', 'Country', 'Team', '18 or older', 'Agreed to terms', 'Privacy consent', 'Updates after beta', 'Status', 'Links sent', 'Release notice sent'];
const KEYS_HEAD = ['Issued at', 'Email', 'Name', 'Device code', 'Platform', 'Beta key', 'Valid until', 'Times sent'];
const COL_STATUS = 12, COL_SENT = 13, COL_RELEASE = 14;

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const email = clean(d.email, 200).toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return out({ ok: false, error: 'bad email' });
    if (d.action === 'key') return out(requestKey(email, d.deviceCode, platformOf(d.platform)));
    if (!clean(d.name) || d.adult !== 'yes' || d.terms !== 'yes' || d.privacy !== 'yes') return out({ ok: false, error: 'missing fields' });
    return out(register(d, email));
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function clean(v, n) { return String(v || '').replace(/[\r\n<>]/g, ' ').trim().slice(0, n || 120); }

function platformOf(v) { const t = String(v || '').toLowerCase(); return t.indexOf('win') >= 0 ? 'Windows' : t.indexOf('android') >= 0 ? 'Android' : ''; }
function wanted(d) { const t = String(d.devices || '').toLowerCase(), o = []; if (t.indexOf('android') >= 0) o.push('Android'); if (t.indexOf('win') >= 0) o.push('Windows'); return o.length ? o : ['Android', 'Windows']; }

function register(d, email) {
  const sh = sheet(SHEET, HEAD), name = clean(d.name);
  const known = findTester(email);
  const open = wanted(d).filter(p => keysIssued(p) < KEY_LIMIT);
  const full = open.length === 0;
  const status = full ? 'Waitlist (beta full)' : 'Active';
  const row = [name, email, clean(d.phone), clean(d.devices), clean(d.country), clean(d.team), 'yes', 'yes', 'yes', d.updates === 'yes' ? 'yes' : 'no', status];
  if (known) sh.getRange(known.row, 2, 1, row.length).setValues([row]);
  else sh.appendRow([new Date()].concat(row, ['']));
  const r = known ? known.row : sh.getLastRow();
  if (full) {
    sendFullEmail(name, email);
    notifyOwner('BlitZ beta is full: ' + name + ' is on the waitlist', name + ' registered for ' + wanted(d).join(' and ') + ', but those beta keys are all given out (' + KEY_LIMIT + ' each). They got the "beta is full, please wait for the official release" email and are on the waitlist.\n\n' + details(d, email) + '\n\n' + counts());
    return { ok: true, state: 'full' };
  }
  const issued = [];
  const code = normCode(d.deviceCode), plat = platformOf(d.platform) || (open.length === 1 ? open[0] : '');
  let keyFull = false;
  if (code && plat) { const k = issueKey(email, name, code, plat); if (k.key) issued.push(k); else if (k.state === 'full') keyFull = true; }
  sendTesterEmail(name, email, issued, open);
  sh.getRange(r, COL_SENT).setValue(new Date());
  notifyOwner('New BlitZ beta tester: ' + name, details(d, email) +
    '\n\nDownload links sent automatically.' + (issued.length ? ' ' + plat + ' beta key sent for ' + code + '.' : '') + (keyFull ? ' No key: ' + plat + ' is full.' : '') + '\n' + counts() + '\n' + SpreadsheetApp.getActiveSpreadsheet().getUrl());
  return { ok: true, state: 'sent', key: issued.length > 0 };
}

/** Beta page "Get your beta key". The key is emailed to the registered address only. */
function requestKey(email, deviceCode, platform) {
  const code = normCode(deviceCode);
  if (!code || !platform) return { ok: false, error: 'bad code' };
  const t = findTester(email);
  if (!t) return { ok: true, state: 'unknown' };
  const k = issueKey(email, t.values[1], code, platform);
  if (k.state === 'full') {
    sendFullEmail(t.values[1], email);
    if (!keyCount(email)) sheet(SHEET, HEAD).getRange(t.row, COL_STATUS).setValue('Waitlist (beta full)');
    notifyOwner('BlitZ ' + platform + ' beta is full: no key for ' + t.values[1], t.values[1] + ' (' + email + ') asked for a ' + platform + ' beta key for ' + code + ', but all ' + KEY_LIMIT + ' are given out. They got the "beta is full, please wait for the official release" email.\n' + counts());
    return { ok: true, state: 'full' };
  }
  if (k.state === 'limit') return { ok: true, state: 'limit' };
  sendKeyEmail(t.values[1], email, [k]);
  return { ok: true, state: 'sent' };
}

/** Same device code -> same key (re-sent, not counted again). New code -> new key, if under both limits. */
function issueKey(email, name, code, platform) {
  const ks = sheet(KEYS, KEYS_HEAD), rows = ks.getDataRange().getValues();
  let mine = 0, onPlat = 0;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][4] === platform) onPlat++;
    if (rows[i][3] === code) {
      ks.getRange(i + 1, 8).setValue((Number(rows[i][7]) || 1) + 1);
      return { state: 'again', code: code, key: rows[i][5], until: BETA_KEY_LAST_DAY };
    }
    if (String(rows[i][1]).toLowerCase() === email) mine++;
  }
  if (onPlat >= KEY_LIMIT) return { state: 'full' };
  if (mine >= MAX_DEVICES) return { state: 'limit' };
  const key = makeBetaKey(code);
  ks.appendRow([new Date(), email, name, code, platform || '', key, BETA_KEY_LAST_DAY, 1]);
  if (onPlat + 1 === KEY_LIMIT) notifyOwner('BlitZ ' + platform + ' beta is now full (' + KEY_LIMIT + ' keys)', 'The last of the ' + KEY_LIMIT + ' ' + platform + ' beta keys just went to ' + name + ' (' + email + '). From now on, ' + platform + ' testers get the "beta is full, please wait for the official release" email. To allow more, raise KEY_LIMIT in the script.\n' + counts());
  return { state: 'new', code: code, key: key, until: BETA_KEY_LAST_DAY };
}

function keysIssued(platform) { return sheet(KEYS, KEYS_HEAD).getDataRange().getValues().slice(1).filter(r => r[4] === platform).length; }
function counts() { return 'Beta keys given out: Android ' + keysIssued('Android') + ' of ' + KEY_LIMIT + ', Windows ' + keysIssued('Windows') + ' of ' + KEY_LIMIT; }

function findTester(email) {
  const rows = sheet(SHEET, HEAD).getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) if (String(rows[i][2]).toLowerCase() === email) return { row: i + 1, values: rows[i] };
  return null;
}

function notifyOwner(subject, body) { if (NOTIFY_OWNER) MailApp.sendEmail(OWNER_EMAIL || Session.getEffectiveUser().getEmail(), subject, body); }

function details(d, email) {
  return 'Name: ' + clean(d.name) + '\nEmail: ' + email + '\nPhone model: ' + clean(d.phone) + '\nTesting on: ' + clean(d.devices) + '\nCountry: ' + clean(d.country) +
    '\nShip, company or team: ' + (clean(d.team) || '-') + '\nDevice code: ' + (normCode(d.deviceCode) ? normCode(d.deviceCode) + ' (' + (platformOf(d.platform) || '?') + ')' : '-') +
    '\n18 or older: yes\nAgreed to beta terms: yes\nPrivacy consent: yes\nUpdates after beta: ' + (d.updates === 'yes' ? 'yes' : 'no') + '\nRegistered: ' + new Date().toString();
}

function doGet() { return out({ ok: true, service: 'BlitZ beta registration', androidFull: keysIssued('Android') >= KEY_LIMIT, windowsFull: keysIssued('Windows') >= KEY_LIMIT }); }

function sheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0b7d83').setFontColor('#ffffff');
  }
  return sh;
}

const wrap = inner => '<div style="font-family:Arial,sans-serif;max-width:560px;color:#0d2b2e">' +
  '<div style="background:#0b7d83;color:#fff;padding:20px 24px;border-radius:6px 6px 0 0"><span style="font-size:26px;font-weight:800;font-style:italic">BlitZ beta</span></div>' +
  '<div style="border:2px solid #0b7d83;border-top:0;padding:20px 24px;border-radius:0 0 6px 6px">' + inner + '<p>Thanks for helping,<br>' + FROM_NAME + '</p></div></div>';
const btn = (url, label) => '<a href="' + url + '" style="display:inline-block;background:#ffcc1f;color:#0d2b2e;font-weight:700;text-decoration:none;padding:12px 20px;border-radius:6px;margin:6px 0">' + label + '</a>';

function keysHtml(keys) {
  return keys.map(k => '<p style="font-family:Consolas,monospace;font-size:13px;background:#eef8f8;padding:10px 12px;border-radius:6px;word-break:break-all">Device ' + k.code + '<br><b>' + k.key + '</b></p>').join('') +
    '<p>In BlitZ, paste the key on the locked screen. It works only on that device, until ' + BETA_KEY_LAST_DAY + '.</p>';
}

function sendTesterEmail(name, email, keys, open) {
  open = open || ['Android', 'Windows'];
  const play = PLAY_URL
    ? '<p><b>Android (Google Play)</b><br>' + (GROUP_URL ? 'First join the tester group with this Google account (' + email + '): ' + btn(GROUP_URL, 'Join the tester group') + '<br>Then open' : 'Open') + ' the link below on your phone, signed in with this Google account, tap <b>Become a tester</b>, then install BlitZ from Google Play.</p>' + btn(PLAY_URL, 'Join the Android beta on Google Play')
    : '<p><b>Android (Google Play)</b><br>The Google Play test opens soon. We\'ll email you the link as soon as it\'s live.</p>';
  const html = wrap(
    '<p>Hi ' + name + ',</p><p>Welcome to the BlitZ beta. Here are your download links.</p>' +
    (open.indexOf('Windows') >= 0 ? '<p><b>Windows</b><br>Download BlitZ-Setup-3.4.0-beta.exe and run it. If Windows shows "Windows protected your PC", click More info, then Run anyway. It installs for you only, with Start menu and desktop shortcuts. Allow BlitZ through the firewall when asked.</p>' +
    btn(WINDOWS_URL, 'Download the Windows installer') : '<p><b>Windows</b><br>The Windows beta is full. Please wait for the official release.</p>') +
    (open.indexOf('Android') >= 0 ? play + '<p><b>Android without Google Play</b><br>You can also install the beta .apk directly. A phone that doesn\'t install BlitZ from Google Play needs a beta key.</p>' + btn(ANDROID_APK_URL, 'Download the Android .apk') : '<p><b>Android</b><br>The Android beta is full. Please wait for the official release.</p>') +
    (keys && keys.length ? '<p><b>Your beta key</b></p>' + keysHtml(keys)
      : '<p><b>Beta key</b><br>Phones that install BlitZ from Google Play don\'t need a key. If BlitZ shows a locked screen (on Windows, or on a phone not installed by Play), copy the device code it shows and get your key here, with this email address:</p>' + btn(BETA_PAGE + '#key', 'Get your beta key')) +
    '<p style="background:#fff7d6;border-left:4px solid #ffcc1f;padding:10px 12px">These links and keys are for you only. A key works on one device, and copies shared with anyone else stay locked.</p>' +
    '<p>Found a bug? Reply to this email and tell us the devices, the connection (hotspot, Wi-Fi or Bluetooth), what you sent and what happened.</p>');
  MailApp.sendEmail({ to: email, subject: 'Your BlitZ beta download links', htmlBody: html, name: FROM_NAME });
}

function sendKeyEmail(name, email, keys) {
  MailApp.sendEmail({ to: email, subject: 'Your BlitZ beta key', name: FROM_NAME,
    htmlBody: wrap('<p>Hi ' + name + ',</p><p>Here is your beta key.</p>' + keysHtml(keys)) });
}

function sendFullEmail(name, email) {
  MailApp.sendEmail({ to: email, subject: 'BlitZ beta is full', name: FROM_NAME,
    htmlBody: wrap('<p>Hi ' + name + ',</p><p>Thank you for signing up for the BlitZ beta. The beta is full, so we can\'t send you a beta key. Please wait for the official release. We\'ll let you know when BlitZ is out.</p>') });
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** "XXXXX-XXXXX" if the text is a valid device code, else ''. */
function normCode(v) {
  const c = String(v || '').toUpperCase().replace(/[^A-Z0-9]/g, '').replace(/0/g, 'O').replace(/1/g, 'I').replace(/8/g, 'B');
  return c.length === 10 && /^[A-Z2-7]+$/.test(c) ? c.slice(0, 5) + '-' + c.slice(5) : '';
}

/** Run once from the editor: makes both tabs and the beta signing key, and logs the beta public key. */
function setup() {
  sheet(SHEET, HEAD); sheet(KEYS, KEYS_HEAD);
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));   // no triggers needed any more
  Logger.log(counts());
  return betaPublicKey();
}

/** Run from the editor to see the emails (sends them to you). */
function testEmail() { const me = Session.getEffectiveUser().getEmail(); sendTesterEmail('Test', me, [{ code: 'AAAAA-AAAAA', key: makeBetaKey('AAAAA-AAAAA') }]); sendFullEmail('Test', me); }

/**
 * BlitZ beta keys: signs a "Beta access" licence key for a tester's device code.
 * Same key format as the apps' License class: base32 of 10 data bytes + a 64-byte ECDSA P-256 signature (r||s).
 *   data[0]=1 (format), data[1]=2 (Beta access), data[2..7]=device code bytes, data[8..9]=last valid day from 2026-01-01.
 * The signing key is a beta-only key pair made here on first use. Its private part stays in this script's
 * Script Properties (never in the Sheet, the repo or an email). The apps accept it for Beta keys only, never Pro.
 */
const BETA_KEY_LAST_DAY = '2027-02-28';   // last day a beta key works (about 2 months of beta)
const B32 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';

const _0n = BigInt(0), _1n = BigInt(1), _2n = BigInt(2), _3n = BigInt(3), _8n = BigInt(8), _255n = BigInt(255);   // Apps Script's editor rejects BigInt literals like 0n
// ---- P-256 curve ----
const P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
const N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
const A = P - _3n;
const G = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
           BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];
const mod = (a, m) => { const r = a % m; return r < _0n ? r + m : r; };
function inv(a, m) { let [x0, x1, b, c] = [_0n, _1n, m, mod(a, m)]; while (c) { const q = b / c; [b, c] = [c, b - q * c]; [x0, x1] = [x1, x0 - q * x1]; } return mod(x0, m); }
function padd(p, q) {
  if (!p) return q; if (!q) return p;
  if (p[0] === q[0] && mod(p[1] + q[1], P) === _0n) return null;
  const l = p[0] === q[0] && p[1] === q[1]
    ? mod((_3n * p[0] * p[0] + A) * inv(_2n * p[1], P), P)
    : mod((q[1] - p[1]) * inv(q[0] - p[0], P), P);
  const x = mod(l * l - p[0] - q[0], P);
  return [x, mod(l * (p[0] - x) - p[1], P)];
}
function pmul(k, p) { let r = null, a = p; while (k > _0n) { if (k & _1n) r = padd(r, a); a = padd(a, a); k >>= _1n; } return r; }

// ---- bytes ----
const ub = a => a.map(x => x & 255);                       // Apps Script bytes are signed
const sb = a => a.map(x => (x > 127 ? x - 256 : x));
const toBig = b => b.reduce((n, x) => (n << _8n) | BigInt(x & 255), _0n);
function toBytes(n, len) { const o = []; for (let i = 0; i < len; i++) { o.unshift(Number(n & _255n)); n >>= _8n; } return o; }
const sha256 = b => ub(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sb(b)));
const hmac = (key, msg) => ub(Utilities.computeHmacSha256Signature(sb(msg), sb(key)));

/** ECDSA P-256 / SHA-256 with RFC 6979 nonces (no randomness needed to sign). Returns r||s (64 bytes). */
function ecdsaSign(d, msg) {
  const h1 = sha256(msg), z = mod(toBig(h1), N);
  const x = toBytes(d, 32), hb = toBytes(z, 32);
  let V = new Array(32).fill(1), K = new Array(32).fill(0);
  K = hmac(K, V.concat([0], x, hb)); V = hmac(K, V);
  K = hmac(K, V.concat([1], x, hb)); V = hmac(K, V);
  for (;;) {
    V = hmac(K, V);
    const k = toBig(V);
    if (k > _0n && k < N) {
      const r = mod(pmul(k, G)[0], N);
      const s = mod(inv(k, N) * (z + r * d), N);
      if (r && s) return toBytes(r, 32).concat(toBytes(s > N / _2n ? N - s : s, 32));
    }
    K = hmac(K, V.concat([0])); V = hmac(K, V);
  }
}

function b32(bytes) { let s = '', buf = 0, bits = 0; for (const x of bytes) { buf = (buf << 8) | x; bits += 8; while (bits >= 5) { s += B32[(buf >> (bits - 5)) & 31]; bits -= 5; } buf &= 255; } if (bits > 0) s += B32[(buf << (5 - bits)) & 31]; return s; }
function unb32(str) { const o = []; let buf = 0, bits = 0; for (let ch of String(str).toUpperCase()) { if (ch === '0') ch = 'O'; else if (ch === '1') ch = 'I'; else if (ch === '8') ch = 'B'; const v = B32.indexOf(ch); if (v < 0) continue; buf = ((buf << 5) | v) & 0xffff; bits += 5; if (bits >= 8) { o.push((buf >> (bits - 8)) & 255); bits -= 8; } } return o; }

/** The beta signing key (private scalar), made once and kept in Script Properties. */
function betaPrivate() {
  const props = PropertiesService.getScriptProperties();
  let hex = props.getProperty('BETA_SIGNING_KEY');
  if (!hex) {
    let seed = [];
    for (let i = 0; i < 8; i++) seed = seed.concat(Utilities.newBlob(Utilities.getUuid() + Date.now() + Math.random()).getBytes());
    const d = mod(toBig(sha256(ub(seed))), N - _1n) + _1n;
    hex = d.toString(16);
    props.setProperty('BETA_SIGNING_KEY', hex);
  }
  return BigInt('0x' + hex);
}

/** The beta public key as base64 X.509 (SPKI), the same form as License.PUBLIC_KEY. Run once and send it to the app builds. */
function betaPublicKey() {
  const q = pmul(betaPrivate(), G);
  const head = [0x30,0x59,0x30,0x13,0x06,0x07,0x2a,0x86,0x48,0xce,0x3d,0x02,0x01,0x06,0x08,0x2a,0x86,0x48,0xce,0x3d,0x03,0x01,0x07,0x03,0x42,0x00,0x04];
  const pk = Utilities.base64Encode(sb(head.concat(toBytes(q[0], 32), toBytes(q[1], 32))));
  Logger.log('Beta public key: ' + pk);
  return pk;
}

/** A Beta access key for one device code (e.g. "K7P2Q-X9M4T"), or '' if the code isn't valid. */
function makeBetaKey(deviceCode) {
  const code = String(deviceCode || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (code.length !== 10) return '';
  const dev = unb32(code);
  if (dev.length !== 6) return '';
  const day = Math.round((Date.parse(BETA_KEY_LAST_DAY + 'T00:00:00Z') - Date.UTC(2026, 0, 1)) / 86400000);
  const data = [1, 2].concat(dev, [(day >> 8) & 255, day & 255]);
  const key = b32(data.concat(ecdsaSign(betaPrivate(), data)));
  return key.match(/.{1,5}/g).join('-');
}

function keyCount(email) { return sheet(KEYS, KEYS_HEAD).getDataRange().getValues().slice(1).filter(r => String(r[1]).toLowerCase() === email).length; }

/** Adds the "BlitZ beta" menu to the Sheet. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('BlitZ beta')
    .addItem('Send release notice to waitlist', 'sendReleaseNotice')
    .addItem('Show key counts', 'showCounts')
    .addToUi();
}

function showCounts() { SpreadsheetApp.getUi().alert(counts()); }

/** Emails everyone on the waitlist (no beta key because the beta was full) that BlitZ is out. Each person once. */
function sendReleaseNotice() {
  const ui = SpreadsheetApp.getUi(), sh = sheet(SHEET, HEAD), rows = sh.getDataRange().getValues();
  const todo = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][COL_STATUS - 1]).indexOf('Waitlist') !== 0 || rows[i][COL_RELEASE - 1]) continue;
    todo.push(i);
  }
  if (!todo.length) { ui.alert('Nobody on the waitlist is waiting for a release notice.'); return; }
  if (ui.alert('Send the "BlitZ is out" email to ' + todo.length + ' people on the waitlist?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  let sent = 0;
  for (const i of todo) {
    try {
      MailApp.sendEmail({ to: rows[i][2], subject: 'BlitZ is out', name: FROM_NAME,
        htmlBody: wrap('<p>Hi ' + rows[i][1] + ',</p><p>You signed up for the BlitZ beta when it was full. Thanks for waiting: BlitZ is now officially released.</p>' +
          btn(RELEASE_ANDROID_URL, 'Get BlitZ on Google Play') + '<br>' + btn(RELEASE_WINDOWS_URL, 'Get BlitZ for Windows')) });
      sh.getRange(i + 1, COL_RELEASE).setValue(new Date()); sent++;
    } catch (err) { sh.getRange(i + 1, COL_RELEASE).setValue('FAILED: ' + err.message); }
  }
  ui.alert('Release notice sent to ' + sent + ' of ' + todo.length + '.');
}
