/**
 * GANESHA PATROL V5 — Google Apps Script backend
 * Spreadsheet: 1rs1hjipiqM-XznkJU5wZa4BqD54LnuFoJvv2WiGwGEw
 *
 * Deploy as Web App: Execute as Me; access Anyone.
 * Do not put passwords or OTPs in spreadsheet in plain text.
 */
const SPREADSHEET_ID = '1rs1hjipiqM-XznkJU5wZa4BqD54LnuFoJvv2WiGwGEw';
const OTP_TTL_MINUTES = 10;

function doGet(e) {
  return json_({ ok: true, service: 'GANESHA PATROL API', version: 1 });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    let result;
    if (action === 'register') result = register_(body);
    else if (action === 'verify_registration') result = verifyRegistration_(body);
    else if (action === 'login') result = login_(body);
    else if (action === 'request_password_reset') result = requestPasswordReset_(body);
    else if (action === 'reset_password') result = resetPassword_(body);
    else if (action === 'save_record') result = saveRecord_(body);
    else if (action === 'sync_records') result = syncRecords_(body);
    else throw new Error('Aksi tidak dikenal.');
    return json_(result);
  } catch (err) {
    return json_({ ok: false, message: err.message || 'Terjadi kesalahan.' });
  }
}

function register_(p) {
  const name = clean_(p.name, 120);
  const email = email_(p.email);
  const password = String(p.password || '');
  if (!name) throw new Error('Nama wajib diisi.');
  validatePassword_(password);
  const sh = users_();
  if (findUser_(sh, email)) throw new Error('Gmail sudah terdaftar.');
  const salt = Utilities.getUuid();
  const otp = otp_();
  const now = Date.now();
  sh.appendRow([email, name, hash_(password, salt), salt, false, hash_(otp, email), now + OTP_TTL_MINUTES * 60000, 0, now]);
  MailApp.sendEmail(email, 'Kode verifikasi GANESHA PATROL', 'Halo ' + name + ',\n\nKode verifikasi pendaftaran Anda: ' + otp + '\nKode berlaku 10 menit. Jangan bagikan kode ini kepada siapa pun.');
  return { ok: true, message: 'Kode verifikasi telah dikirim ke Gmail.' };
}

function verifyRegistration_(p) {
  const email = email_(p.email), otp = String(p.otp || '').trim(), sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Akun tidak ditemukan.');
  const data = sh.getRange(row, 1, 1, 9).getValues()[0];
  if (data[4] === true) return { ok: true, message: 'Akun sudah terverifikasi.' };
  if (Date.now() > Number(data[6])) throw new Error('Kode kedaluwarsa. Minta kode baru.');
  if (hash_(otp, email) !== String(data[5])) throw new Error('Kode verifikasi salah.');
  sh.getRange(row, 5).setValue(true); sh.getRange(row, 6, 1, 3).clearContent();
  return { ok: true, message: 'Gmail berhasil diverifikasi.' };
}

function login_(p) {
  const email = email_(p.email), password = String(p.password || ''), sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Gmail atau kata sandi salah.');
  const d = sh.getRange(row, 1, 1, 9).getValues()[0];
  if (d[4] !== true) throw new Error('Verifikasi Gmail terlebih dahulu.');
  if (hash_(password, String(d[3])) !== String(d[2])) throw new Error('Gmail atau kata sandi salah.');
  return { ok: true, message: 'Login berhasil.', user: { email: d[0], name: d[1] } };
}

function requestPasswordReset_(p) {
  const email = email_(p.email), sh = users_(), row = findUser_(sh, email);
  // Generic response avoids revealing whether an email is registered.
  if (!row) return { ok: true, message: 'Jika Gmail terdaftar, kode pemulihan akan dikirim.' };
  const otp = otp_(), expires = Date.now() + OTP_TTL_MINUTES * 60000;
  sh.getRange(row, 6, 1, 3).setValues([[hash_(otp, email), expires, 0]]);
  const name = sh.getRange(row, 2).getValue();
  MailApp.sendEmail(email, 'Pemulihan kata sandi GANESHA PATROL', 'Halo ' + name + ',\n\nKode pemulihan kata sandi Anda: ' + otp + '\nKode berlaku 10 menit. Jika bukan Anda, abaikan email ini.');
  return { ok: true, message: 'Jika Gmail terdaftar, kode pemulihan akan dikirim.' };
}

function resetPassword_(p) {
  const email = email_(p.email), otp = String(p.otp || '').trim(), password = String(p.password || '');
  validatePassword_(password);
  const sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Kode tidak valid atau kedaluwarsa.');
  const d = sh.getRange(row, 1, 1, 9).getValues()[0];
  if (!d[5] || Date.now() > Number(d[6]) || hash_(otp, email) !== String(d[5])) throw new Error('Kode tidak valid atau kedaluwarsa.');
  const salt = Utilities.getUuid();
  sh.getRange(row, 3, 1, 2).setValues([[hash_(password, salt), salt]]);
  sh.getRange(row, 6, 1, 3).clearContent();
  return { ok: true, message: 'Kata sandi berhasil diperbarui.' };
}

function saveRecord_(p) {
  const token = String(p.email || '');
  const user = findUser_(users_(), email_(token));
  if (!user) throw new Error('Akun tidak ditemukan.');
  const sh = sheet_('Laporan', ['Waktu', 'Email', 'Jenis', 'Data JSON']);
  sh.appendRow([new Date(), token, clean_(p.type, 40), JSON.stringify(p.record || {})]);
  return { ok: true, message: 'Laporan tersimpan.' };
}

function syncRecords_(p) {
  if (!Array.isArray(p.records)) throw new Error('Daftar laporan tidak valid.');
  const email = email_(p.email);
  if (!findUser_(users_(), email)) throw new Error('Akun tidak ditemukan.');
  const sh = sheet_('Laporan', ['Waktu', 'Email', 'Jenis', 'Data JSON']);
  const rows = p.records.map(r => [new Date(), email, clean_(r.type, 40), JSON.stringify(r)]);
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  return { ok: true, count: rows.length };
}

function users_() {
  return sheet_('Users', ['Gmail', 'Nama', 'PasswordHash', 'Salt', 'Terverifikasi', 'OtpHash', 'OtpExpires', 'OtpAttempts', 'Dibuat']);
}
function sheet_(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  return sh;
}
function findUser_(sh, email) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const found = sh.getRange(2, 1, last - 1, 1).createTextFinder(email).matchEntireCell(true).findNext();
  return found ? found.getRow() : 0;
}
function email_(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!/^[a-z0-9._%+-]+@gmail\.com$/.test(s)) throw new Error('Gunakan alamat Gmail yang valid.');
  return s;
}
function validatePassword_(p) {
  if (p.length < 8) throw new Error('Kata sandi minimal 8 karakter.');
}
function hash_(value, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(value), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function otp_() { return String(Math.floor(100000 + Math.random() * 900000)); }
function clean_(v, max) { return String(v || '').trim().slice(0, max); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
