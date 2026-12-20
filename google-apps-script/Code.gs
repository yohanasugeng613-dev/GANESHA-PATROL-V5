/**
 * GANESHA PATROL V5 — Apps Script backend
 * Spreadsheet: 1rs1hjipiqM-XznkJU5wZa4BqD54LnuFoJvv2WiGwGEw
 *
 * Deploy as Web App only after pasting this complete file:
 * Execute as: Me | Who has access: Anyone
 *
 * Security notes:
 * - Passwords are salted and iteratively SHA-256 hashed (never stored in plain text).
 * - OTP expires after 10 minutes and is limited to 5 attempts.
 * - Successful login returns a bearer token; report endpoints require that token.
 * - Apps Script/MailApp quotas apply. Keep the spreadsheet private.
 */
const SPREADSHEET_ID = '1rs1hjipiqM-XznkJU5wZa4BqD54LnuFoJvv2WiGwGEw';
const OTP_TTL_MINUTES = 10;
const SESSION_TTL_DAYS = 7;
const MAX_OTP_ATTEMPTS = 5;
const PASSWORD_HASH_ROUNDS = 1200;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('GANESHA PATROL V5')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Public bridge for the web interface. Business functions remain private.
function api(body) {
  try {
    body = body || {};
    const action = String(body.action || '');
    let result;
    if (action === 'register') result = register_(body);
    else if (action === 'verify_registration') result = verifyRegistration_(body);
    else if (action === 'login') result = login_(body);
    else if (action === 'request_password_reset') result = requestPasswordReset_(body);
    else if (action === 'reset_password') result = resetPassword_(body);
    else if (action === 'save_record') result = saveRecord_(body);
    else if (action === 'sync_records') result = syncRecords_(body);
    else if (action === 'logout') result = logout_(body);
    else if (action === 'admin_overview') result = adminOverview_(body);
    else if (action === 'admin_users') result = adminUsers_(body);
    else throw new Error('Aksi tidak dikenal.');
    return result;
  } catch (err) {
    return { ok: false, message: err && err.message ? err.message : 'Terjadi kesalahan.' };
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    return json_(api(body));
  } catch (err) {
    return json_({ ok: false, message: err && err.message ? err.message : 'Terjadi kesalahan.' });
  }
}

function register_(p) {
  const name = clean_(p.name, 120);
  const email = email_(p.email);
  const password = String(p.password || '');
  if (!name) throw new Error('Nama wajib diisi.');
  validatePassword_(password);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = users_();
    const existing = findUser_(sh, email);
    if (existing) throw new Error('Gmail sudah terdaftar. Jika belum diverifikasi, hubungi admin untuk bantuan.');
    const salt = Utilities.getUuid();
    const otp = otp_();
    const now = Date.now();
    sh.appendRow([email, name, passwordHash_(password, salt), salt, false, otpHash_(otp, email), now + OTP_TTL_MINUTES * 60000, 0, now, '', '']);
    MailApp.sendEmail(email, 'Kode verifikasi GANESHA PATROL', 'Halo ' + name + ',\n\nKode verifikasi pendaftaran Anda: ' + otp + '\nKode berlaku 10 menit. Jangan bagikan kode ini kepada siapa pun.');
    return { ok: true, message: 'Kode verifikasi telah dikirim ke Gmail.' };
  } finally {
    lock.releaseLock();
  }
}

function verifyRegistration_(p) {
  const email = email_(p.email), otp = String(p.otp || '').trim(), sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Akun tidak ditemukan.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const d = sh.getRange(row, 1, 1, 11).getValues()[0];
    if (d[4] === true) return { ok: true, message: 'Akun sudah terverifikasi.' };
    checkOtp_(sh, row, d, otp, email);
    sh.getRange(row, 5).setValue(true);
    sh.getRange(row, 6, 1, 3).clearContent();
    return { ok: true, message: 'Gmail berhasil diverifikasi. Silakan login.' };
  } finally { lock.releaseLock(); }
}

function login_(p) {
  const email = email_(p.email), password = String(p.password || ''), sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Gmail atau kata sandi salah.');
  const d = sh.getRange(row, 1, 1, 11).getValues()[0];
  if (d[4] !== true) throw new Error('Verifikasi Gmail terlebih dahulu.');
  if (passwordHash_(password, String(d[3])) !== String(d[2])) throw new Error('Gmail atau kata sandi salah.');
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const expires = Date.now() + SESSION_TTL_DAYS * 86400000;
  sh.getRange(row, 10, 1, 2).setValues([[sha256_(token), expires]]);
  return { ok: true, message: 'Login berhasil.', token: token, expiresAt: expires, user: { email: d[0], name: d[1] } };
}

function requestPasswordReset_(p) {
  const email = email_(p.email), sh = users_(), row = findUser_(sh, email);
  // Same response for registered and unregistered addresses.
  if (!row) return { ok: true, message: 'Jika Gmail terdaftar, kode pemulihan akan dikirim.' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const otp = otp_(), expires = Date.now() + OTP_TTL_MINUTES * 60000;
    sh.getRange(row, 6, 1, 3).setValues([[otpHash_(otp, email), expires, 0]]);
    const name = sh.getRange(row, 2).getValue();
    MailApp.sendEmail(email, 'Pemulihan kata sandi GANESHA PATROL', 'Halo ' + name + ',\n\nKode pemulihan kata sandi Anda: ' + otp + '\nKode berlaku 10 menit. Jika bukan Anda, abaikan email ini.');
    return { ok: true, message: 'Jika Gmail terdaftar, kode pemulihan akan dikirim.' };
  } finally { lock.releaseLock(); }
}

function resetPassword_(p) {
  const email = email_(p.email), otp = String(p.otp || '').trim(), password = String(p.password || '');
  validatePassword_(password);
  const sh = users_(), row = findUser_(sh, email);
  if (!row) throw new Error('Kode tidak valid atau kedaluwarsa.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const d = sh.getRange(row, 1, 1, 11).getValues()[0];
    checkOtp_(sh, row, d, otp, email);
    const salt = Utilities.getUuid();
    sh.getRange(row, 3, 1, 2).setValues([[passwordHash_(password, salt), salt]]);
    sh.getRange(row, 6, 1, 3).clearContent();
    sh.getRange(row, 10, 1, 2).clearContent(); // revoke previous login session
    return { ok: true, message: 'Kata sandi berhasil diperbarui. Silakan login kembali.' };
  } finally { lock.releaseLock(); }
}

function saveRecord_(p) {
  const user = authenticatedUser_(p);
  const result = appendPatrolRecord_(user, p.type, p.record || {});
  return { ok: true, message: 'Data tersimpan pada sheet ' + result.sheet + '.' };
}

function syncRecords_(p) {
  if (!Array.isArray(p.records)) throw new Error('Daftar laporan tidak valid.');
  if (p.records.length > 200) throw new Error('Maksimal 200 laporan per sinkronisasi.');
  const user = authenticatedUser_(p);
  let count = 0;
  p.records.forEach(r => { appendPatrolRecord_(user, r.type, r.record || r.data || r); count++; });
  return { ok: true, count: count };
}

// Pemetaan jenis laporan ke enam tab yang sudah dimiliki pengguna.
function targetSheetName_(type) {
  const t = String(type || '').toLowerCase().replace(/[^a-z]/g, '');
  const map = {
    absensi:'absensi', attendance:'absensi', presensi:'absensi',
    tamu:'tamu', visitor:'tamu', visitors:'tamu', bukutamu:'tamu',
    barang:'barang', goods:'barang', inventory:'barang', keluarbarang:'barang', masukbarang:'barang',
    apar:'apar', fireextinguisher:'apar', inspeksiapar:'apar',
    patroli:'patroli', patrol:'patroli', checkpoint:'patroli',
    insiden:'insiden', incident:'insiden', incidents:'insiden', kejadian:'insiden'
  };
  if (map[t]) return map[t];
  throw new Error('Jenis data tidak dikenali: ' + clean_(type, 40) + '.');
}

function appendPatrolRecord_(user, type, record) {
  const name = targetSheetName_(type);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet ' + name + ' tidak ditemukan. Tidak ada sheet yang dihapus atau dibuat otomatis.');
  let lastCol = sh.getLastColumn();
  if (lastCol < 1) throw new Error('Sheet ' + name + ' belum memiliki judul kolom pada baris pertama.');
  let headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  // Tambahkan satu kolom cadangan bila belum ada, tanpa mengubah judul/data lama.
  let jsonIndex = headers.findIndex(h => normalizeHeader_(h) === 'datajson' || normalizeHeader_(h) === 'json');
  if (jsonIndex < 0) {
    jsonIndex = headers.length;
    sh.getRange(1, jsonIndex + 1).setValue('Data JSON');
    headers.push('Data JSON');
    lastCol++;
  }
  const row = new Array(lastCol).fill('');
  const values = record && typeof record === 'object' ? record : { nilai: record };
  const flat = {};
  Object.keys(values).forEach(k => { flat[normalizeHeader_(k)] = values[k]; });
  const now = new Date();
  headers.forEach((header, i) => {
    const h = normalizeHeader_(header);
    if (i === jsonIndex) { row[i] = JSON.stringify(values); return; }
    if (['waktu','tanggalwaktu','timestamp','createdat','tanggal'].includes(h)) {
      row[i] = firstDefined_(flat, ['waktu','tanggalwaktu','timestamp','createdat','tanggal']) || now;
    } else if (['email','gmail','akun'].includes(h)) row[i] = user.email;
    else if (['petugasemail','useremail'].includes(h)) row[i] = user.email;
    else if (['namaakun','namapengguna','usernama'].includes(h)) row[i] = user.name;
    else if (Object.prototype.hasOwnProperty.call(flat, h)) row[i] = cellValue_(flat[h]);
  });
  sh.appendRow(row);
  return { sheet: name };
}
function normalizeHeader_(v) { return String(v || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function firstDefined_(obj, keys) {
  for (let i = 0; i < keys.length; i++) if (Object.prototype.hasOwnProperty.call(obj, keys[i]) && obj[keys[i]] !== '') return obj[keys[i]];
  return null;
}
function cellValue_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') return JSON.stringify(v);
  return v;
}

function logout_(p) {
  const user = authenticatedUser_(p), sh = users_(), row = findUser_(sh, user.email);
  sh.getRange(row, 10, 1, 2).clearContent();
  return { ok: true, message: 'Logout berhasil.' };
}


const SUPER_ADMIN_EMAIL = 'malikachmad1011@gmail.com';

function requireSuperAdmin_(p) {
  const user = authenticatedUser_(p);
  if (user.email.toLowerCase() !== SUPER_ADMIN_EMAIL) throw new Error('Akses khusus Super Admin.');
  return user;
}
function adminOverview_(p) {
  requireSuperAdmin_(p);
  const u = users_();
  const n = Math.max(0, u.getLastRow() - 1);
  const rows = n ? u.getRange(2, 1, n, 11).getValues() : [];
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tabs = ['absensi','tamu','barang','apar','patroli','insiden'];
  const counts = {};
  let totalReports = 0;
  tabs.forEach(name => {
    const sh = ss.getSheetByName(name);
    counts[name] = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
    totalReports += counts[name];
  });
  return {ok:true, stats:{
    totalUsers:rows.length,
    verifiedUsers:rows.filter(r=>r[4]===true).length,
    pendingUsers:rows.filter(r=>r[4]!==true).length,
    totalReports:totalReports,
    bySheet:counts
  }};
}
function adminUsers_(p) {
  requireSuperAdmin_(p);
  const sh=users_(), n=Math.max(0,sh.getLastRow()-1);
  const rows=n?sh.getRange(2,1,n,11).getValues():[];
  return {ok:true,users:rows.map(r=>({email:String(r[0]),name:String(r[1]),verified:r[4]===true,createdAt:r[8] instanceof Date?r[8].toISOString():String(r[8]||'')}))};
}

function authenticatedUser_(p) {
  const token = String(p.token || '');
  if (token.length < 40) throw new Error('Sesi tidak valid. Silakan login kembali.');
  const sh = users_(), last = sh.getLastRow();
  if (last < 2) throw new Error('Akun tidak ditemukan.');
  const values = sh.getRange(2, 1, last - 1, 11).getValues();
  const tokenHash = sha256_(token), now = Date.now();
  for (let i = 0; i < values.length; i++) {
    const d = values[i];
    if (d[4] === true && String(d[9]) === tokenHash && Number(d[10]) > now) {
      return { email: String(d[0]), name: String(d[1]) };
    }
  }
  throw new Error('Sesi berakhir atau tidak valid. Silakan login kembali.');
}

function checkOtp_(sh, row, d, otp, email) {
  if (!d[5] || Date.now() > Number(d[6])) throw new Error('Kode kedaluwarsa. Minta kode baru.');
  const attempts = Number(d[7] || 0);
  if (attempts >= MAX_OTP_ATTEMPTS) throw new Error('Terlalu banyak percobaan. Minta kode baru.');
  if (otpHash_(otp, email) !== String(d[5])) {
    sh.getRange(row, 8).setValue(attempts + 1);
    throw new Error('Kode salah. Sisa percobaan: ' + (MAX_OTP_ATTEMPTS - attempts - 1) + '.');
  }
}

function users_() {
  return sheet_('Users', ['Gmail', 'Nama', 'PasswordHash', 'Salt', 'Terverifikasi', 'OtpHash', 'OtpExpires', 'OtpAttempts', 'Dibuat', 'SessionHash', 'SessionExpires']);
}
function sheet_(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  if (name === 'Users' && sh.getLastColumn() < headers.length) {
    sh.getRange(1, sh.getLastColumn() + 1, 1, headers.length - sh.getLastColumn()).setValues([headers.slice(sh.getLastColumn())]);
  }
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
  if (p.length < 8 || p.length > 128) throw new Error('Kata sandi harus 8–128 karakter.');
}
function passwordHash_(password, salt) {
  let value = salt + ':' + password;
  for (let i = 0; i < PASSWORD_HASH_ROUNDS; i++) value = sha256_(value);
  return value;
}
function otpHash_(otp, email) { return sha256_(email + ':' + otp); }
function sha256_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function otp_() { return String(Math.floor(100000 + Math.random() * 900000)); }
function clean_(v, max) { return String(v || '').trim().slice(0, max); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }


// Jalankan fungsi ini sekali dari editor Apps Script untuk meminta izin Google.
function authorizeServices() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  ss.getSheets();
  MailApp.getRemainingDailyQuota();
  return 'Izin Spreadsheet dan Gmail sudah diberikan.';
}
