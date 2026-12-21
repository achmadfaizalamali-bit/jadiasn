/**
 * =============================================================================
 *  BACKEND "JADI ASN" - Bimbel SKD CPNS
 *  Google Apps Script (Code.gs) + Google Sheets sebagai database
 * =============================================================================
 *
 *  CARA PASANG (sekali saja):
 *  1. Buka Google Sheets baru -> menu Ekstensi -> Apps Script.
 *  2. Hapus isi Code.gs bawaan, tempel seluruh kode ini, lalu Simpan.
 *  3. Jalankan fungsi `setup` SEKALI untuk membuat semua sheet
 *     (izinkan akses yang diminta).
 *  4. Deploy -> Deployment baru -> jenis "Aplikasi web":
 *        Jalankan sebagai : Saya
 *        Yang memiliki akses : Siapa saja
 *     Salin URL Web App (berakhiran /exec).
 *  5. Di file HTML, isi:  const GOOGLE_SHEET_WEBAPP_URL = 'URL_WEB_APP_ANDA';
 *  6. Setiap mengubah kode ini: Deploy -> Kelola deployment -> Edit -> Versi baru.
 *
 *  Akun admin sudah bawaan (username: icalbwi). Password disimpan sebagai hash
 *  SHA-256 (ADMIN_PASS_HASH), bukan teks asli. Untuk mengganti password, jalankan
 *  fungsi `ubahPasswordAdmin` setelah mengisi password baru di dalamnya.
 *
 *  LOGIN ADMIN di aplikasi: ketik ADMIN_USER (tanpa tanda @) + password admin.
 *
 *  Catatan keamanan:
 *  - Password user dikirim browser sebagai hash SHA-256, lalu disimpan lagi dengan salt.
 *  - Password admin disimpan di Script Properties, bukan di sheet.
 *  - Percobaan login gagal dibatasi (8x per 10 menit).
 *  - Foto bukti transfer disimpan di Google Drive Anda (folder "JadiASN_BuktiTransfer")
 *    dengan akses "siapa saja yang punya link". ID file acak, jadi tidak bisa ditebak.
 * =============================================================================
 */

// ---------------------------- KONFIGURASI -----------------------------------
const ADMIN_USER = 'icalbwi';          // username admin (tanpa @)
// Hash SHA-256 dari password admin (password asli tidak disimpan di kode).
const ADMIN_PASS_HASH = '3e41c27d3cac3402451ecca82971711248c33565079bc5a8fa34b22ea0080409';
const SPREADSHEET_ID = '';             // kosongkan jika script dibuat dari dalam Google Sheets
const TIMEZONE = 'Asia/Jakarta';
const DRIVE_FOLDER_NAME = 'JadiASN_BuktiTransfer';

const MAX_FAILS = 8;                   // batas gagal login
const MAX_SESSION_FAILS = 60;          // batas gagal verifikasi sesi (polling chat) per 10 menit
const FAIL_WINDOW_SEC = 600;           // dalam 10 menit
const MAX_CHAT_TEXT = 500;
const MAX_IMG_BASE64 = 1500000;        // ~1,1 MB gambar
const MAX_RANKING_ROWS = 3000;         // jumlah data ranking terbaru yang dikirim ke publik
const PASSING = { TWK: 65, TIU: 80, TKP: 166 };
const VALID_PAKET = ['1', '2', '3', 'SKD'];

const DEFAULT_CONFIG = {
  price: 300000,
  durationDays: 90,
  bank: 'Pembayaran via transfer BNI 1283479659 a.n. ACHMAD FAIZAL AMALI. Kirim bukti transfer lewat Chat Admin.',
  terms: 'Akses Tryout & Ujian SKD aktif 3 bulan sejak dikonfirmasi admin. Setelah itu harus bayar lagi untuk membuka kembali.'
};

// Struktur sheet
const SHEETS = {
  Users:     ['uid', 'name', 'email', 'phone', 'salt', 'passHash', 'secQ', 'secAHash', 'referral', 'referralOwner', 'activeUntil', 'createdAt'],
  Referrals: ['code', 'owner', 'createdAt'],
  Chats:     ['email', 'from', 'text', 'img', 'time', 'ts'],
  Rankings:  ['id', 'paket', 'uid', 'name', 'email', 'twk', 'tiu', 'tkp', 'total', 'passed', 'date', 'ts'],
  Config:    ['key', 'value'],
  Reads:     ['key', 'value']   // status baca & tutup chat admin: "read:<email>" / "closed:<email>" = jumlah pesan
};
const NUMERIC_COLS = { Users: ['activeUntil', 'createdAt'], Referrals: ['createdAt'], Chats: ['ts'], Rankings: ['twk', 'tiu', 'tkp', 'total', 'ts'], Reads: ['value'] };

// ----------------------------- SETUP ----------------------------------------

/** Jalankan SEKALI: membuat semua sheet + isi konfigurasi awal. */
function setup() {
  Object.keys(SHEETS).forEach(getSheet_);
  const cfg = getSheet_('Config');
  if (cfg.getLastRow() < 2) {
    Object.keys(DEFAULT_CONFIG).forEach(k => cfg.appendRow([k, String(DEFAULT_CONFIG[k])]));
  }
  const first = ss_().getSheetByName('Sheet1') || ss_().getSheetByName('Sheet 1') || ss_().getSheetByName('Lembar1');
  if (first && ss_().getSheets().length > 1 && first.getLastRow() === 0) ss_().deleteSheet(first);
  getFolder_();
  Logger.log('Setup selesai. Sheet: ' + Object.keys(SHEETS).join(', '));
}

/**
 * OPSIONAL: ganti password admin tanpa mengubah kode.
 * Isi PASSWORD_BARU, jalankan fungsi ini sekali, lalu KOSONGKAN lagi PASSWORD_BARU.
 * Password disimpan sebagai hash di Script Properties dan menggantikan ADMIN_PASS_HASH.
 */
function ubahPasswordAdmin() {
  const PASSWORD_BARU = '';
  if (PASSWORD_BARU.length < 8) throw new Error('Isi PASSWORD_BARU (minimal 8 karakter) dulu.');
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASS_HASH', sha256Hex_(PASSWORD_BARU));
  Logger.log('Password admin diganti. Kosongkan lagi PASSWORD_BARU di kode.');
}

// ----------------------------- ENTRY POINT ----------------------------------

function doGet(e) {
  try {
    const action = String((e.parameter && e.parameter.action) || '');
    const p = e.parameter && e.parameter.p ? JSON.parse(e.parameter.p) : {};
    return json_(route_(action, p, false));
  } catch (err) {
    return json_({ ok: false, error: 'Server error: ' + err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    // Aksi baca/login dikirim lewat body (params) agar data login tidak muncul di URL
    const res = body.params ? route_(String(body.action || ''), body.params) : routePost_(String(body.action || ''), body.auth || {}, body.payload || {});
    return json_(res);
  } catch (err) {
    return json_({ ok: false, error: 'Server error: ' + err.message });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ----------------------------- ROUTER GET -----------------------------------

function route_(action, p) {
  switch (action) {
    case 'PUBLIC':     return actPublic_();
    case 'LOGIN':      return actLogin_(p);
    case 'REGISTER':   return withLock_(() => actRegister_(p));
    case 'SEC_Q':      return actSecQ_(p);
    case 'RESET':      return withLock_(() => actReset_(p));
    case 'CHAT_GET':   return actChatGet_(p);
    case 'ADMIN_DATA': return actAdminData_(p);
    default:           return { ok: false, error: 'Aksi tidak dikenal.' };
  }
}

// ----------------------------- ROUTER POST ----------------------------------

function routePost_(action, auth, payload) {
  switch (action) {
    case 'SUBMIT_SCORE':  return withLock_(() => actSubmitScore_(auth, payload));
    case 'CHAT':          return withLock_(() => actChat_(auth, payload));
    case 'APPROVE_USER':  return withLock_(() => actApprove_(auth, payload));
    case 'ADD_REFERRAL':  return withLock_(() => actAddReferral_(auth, payload));
    case 'DEL_REFERRAL':  return withLock_(() => actDelReferral_(auth, payload));
    case 'SET_CONFIG':    return withLock_(() => actSetConfig_(auth, payload));
    case 'SET_STATE':     return withLock_(() => actSetState_(auth, payload));
    case 'SET_READ':      return withLock_(() => actSetRead_(auth, payload));
    default:              return { ok: false, error: 'Aksi tidak dikenal.' };
  }
}

// ----------------------------- AKSI PUBLIK ----------------------------------

function actPublic_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('PUBLIC');
  if (hit) return JSON.parse(hit);

  let rows = readRows_('Rankings');
  if (rows.length > MAX_RANKING_ROWS) rows = rows.slice(rows.length - MAX_RANKING_ROWS);
  const rankings = rows.map(r => ({
    id: r.id, paket: normPaket_(r.paket), uid: r.uid, name: r.name,
    scores: { TWK: num_(r.twk), TIU: num_(r.tiu), TKP: num_(r.tkp), total: num_(r.total) },
    passed: r.passed === true || String(r.passed).toLowerCase() === 'true',
    date: r.date
  }));
  const res = { ok: true, config: getConfig_(), rankings: rankings };
  try { cache.put('PUBLIC', JSON.stringify(res), 20); } catch (_) { /* data terlalu besar untuk cache: abaikan */ }
  return res;
}

function actLogin_(p) {
  const email = String(p.email || '').trim().toLowerCase();
  const hash = String(p.hash || '');
  if (!email || !hash) return { ok: false, error: 'Email dan password wajib diisi.' };
  if (isLocked_('login:' + email)) return { ok: false, error: 'Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.' };

  const u = findUser_(email);
  if (!u || !verify_(u.salt, hash, u.passHash)) {
    addFail_('login:' + email);
    return { ok: false, error: 'Email atau password salah!' };
  }
  clearFail_('login:' + email);
  return { ok: true, user: publicUser_(u), chat: getChat_(email), read: getState_('uread:' + email) };
}

function actRegister_(p) {
  const name = clean_(p.name, 60);
  const email = String(p.email || '').trim().toLowerCase();
  const phone = clean_(p.phone, 20);
  const passHash = String(p.passHash || '');
  const secQ = clean_(p.secQ, 120);
  const secAHash = String(p.secAHash || '');
  const referral = String(p.referral || '').trim().toUpperCase();

  if (!name || !phone || !secQ) return { ok: false, error: 'Data pendaftaran belum lengkap.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 80) return { ok: false, error: 'Format email tidak valid.' };
  if (!/^[0-9a-f]{64}$/.test(passHash) || !/^[0-9a-f]{64}$/.test(secAHash)) return { ok: false, error: 'Data keamanan tidak valid.' };
  if (findUser_(email)) return { ok: false, error: 'Email sudah terdaftar. Silakan login.' };

  let refOwner = '-';
  let refCode = '';
  if (referral) {
    const ref = readRows_('Referrals').filter(r => String(r.code).toUpperCase() === referral)[0];
    if (!ref) return { ok: false, error: 'Kode referral tidak ditemukan.' };
    refCode = String(ref.code).toUpperCase();
    refOwner = String(ref.owner || '-');
  }

  const salt = Utilities.getUuid();
  const user = {
    uid: 'U' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase(),
    name: name, email: email, phone: phone,
    salt: salt, passHash: hash_(salt, passHash),
    secQ: secQ, secAHash: hash_(salt, secAHash),
    referral: refCode, referralOwner: refOwner,
    activeUntil: 0, createdAt: Date.now()
  };
  appendRow_('Users', user);
  return { ok: true, user: publicUser_(user) };
}

function actSecQ_(p) {
  const email = String(p.email || '').trim().toLowerCase();
  const u = findUser_(email);
  if (!u) return { ok: false, error: 'Email tidak ditemukan.' };
  return { ok: true, secQ: u.secQ };
}

function actReset_(p) {
  const email = String(p.email || '').trim().toLowerCase();
  const ansHash = String(p.ansHash || '');
  const newHash = String(p.newHash || '');
  if (!/^[0-9a-f]{64}$/.test(newHash) || !/^[0-9a-f]{64}$/.test(ansHash)) return { ok: false, error: 'Data tidak valid.' };
  if (isLocked_('reset:' + email)) return { ok: false, error: 'Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.' };

  const found = findUserRow_(email);
  if (!found || !verify_(found.user.salt, ansHash, found.user.secAHash)) {
    addFail_('reset:' + email);
    return { ok: false, error: 'Jawaban keamanan salah!' };
  }
  clearFail_('reset:' + email);
  updateCells_('Users', found.row, { passHash: hash_(found.user.salt, newHash) });
  return { ok: true };
}

function actChatGet_(p) {
  const u = authUser_({ email: p.email, hash: p.hash });
  if (!u) return { ok: false, error: 'Sesi tidak valid. Silakan login ulang.' };
  return { ok: true, user: publicUser_(u), chat: getChat_(u.email), read: getState_('uread:' + u.email) };
}

// ----------------------------- AKSI ADMIN (GET) -----------------------------

function actAdminData_(p) {
  const chk = checkAdmin_(p.auth);
  if (!chk.ok) return chk;

  const users = readRows_('Users').map(publicUser_);
  const referrals = readRows_('Referrals').map(r => ({ code: String(r.code), owner: String(r.owner) }));
  const chats = {};
  readRows_('Chats').forEach(c => {
    const k = String(c.email);
    (chats[k] = chats[k] || []).push(chatMsg_(c));
  });
  const state = {};
  readRows_('Reads').forEach(r => { state[String(r.key)] = num_(r.value); });
  return { ok: true, users: users, referrals: referrals, chats: chats, config: getConfig_(), state: state };
}

// ----------------------------- AKSI POST ------------------------------------

function actSubmitScore_(auth, d) {
  const u = authUser_(auth);
  if (!u) return { ok: false };
  // Beri toleransi 3 jam setelah masa aktif habis (tryout berdurasi 100 menit)
  if (num_(u.activeUntil) + 3 * 3600 * 1000 < Date.now()) return { ok: false };

  const paket = normPaket_(d.paket);
  if (VALID_PAKET.indexOf(String(paket)) < 0) return { ok: false };
  const id = clean_(d.id, 60);
  if (!id) return { ok: false };
  if (readRows_('Rankings').some(r => String(r.id) === id)) return { ok: true }; // sudah tersimpan

  const sc = d.scores || {};
  const twk = clamp_(sc.TWK, 0, 150), tiu = clamp_(sc.TIU, 0, 175), tkp = clamp_(sc.TKP, 0, 225);
  const total = twk + tiu + tkp;
  const passed = twk >= PASSING.TWK && tiu >= PASSING.TIU && tkp >= PASSING.TKP;

  appendRow_('Rankings', {
    id: id, paket: String(paket), uid: u.uid, name: u.name, email: u.email,
    twk: twk, tiu: tiu, tkp: tkp, total: total, passed: passed ? 'TRUE' : 'FALSE',
    date: clean_(d.date, 40), ts: Date.now()
  });
  CacheService.getScriptCache().remove('PUBLIC');
  return { ok: true };
}

function actChat_(auth, d) {
  const isAdmin = auth && auth.u !== undefined;
  let email;
  if (isAdmin) {
    if (!checkAdmin_(auth).ok) return { ok: false };
    email = String(d.email || '').trim().toLowerCase();
    if (!findUser_(email)) return { ok: false };
  } else {
    const u = authUser_(auth);
    if (!u) return { ok: false };
    email = u.email;
  }

  const text = clean_(d.text, MAX_CHAT_TEXT);
  let img = '';
  if (!isAdmin && d.img) img = saveImage_(String(d.img), email);
  if (!text && !img) return { ok: false };

  appendRow_('Chats', {
    email: email, from: isAdmin ? 'admin' : 'user', text: text, img: img,
    time: Utilities.formatDate(new Date(), TIMEZONE, 'HH.mm'), ts: Date.now()
  });
  return { ok: true };
}

function actApprove_(auth, d) {
  if (!checkAdmin_(auth).ok) return { ok: false };
  const email = String(d.email || '').trim().toLowerCase();
  const found = findUserRow_(email);
  if (!found) return { ok: false };
  const until = Math.max(0, num_(d.activeUntil));
  updateCells_('Users', found.row, { activeUntil: until });
  return { ok: true };
}

function actAddReferral_(auth, d) {
  if (!checkAdmin_(auth).ok) return { ok: false };
  const code = String(d.code || '').trim().toUpperCase();
  const owner = clean_(d.owner, 40);
  if (!/^[A-Z0-9]{2,16}$/.test(code) || !owner) return { ok: false };
  if (readRows_('Referrals').some(r => String(r.code).toUpperCase() === code)) return { ok: false };
  appendRow_('Referrals', { code: code, owner: owner, createdAt: Date.now() });
  return { ok: true };
}

function actDelReferral_(auth, d) {
  if (!checkAdmin_(auth).ok) return { ok: false };
  const code = String(d.code || '').trim().toUpperCase();
  const sh = getSheet_('Referrals');
  const vals = sh.getDataRange().getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][0]).toUpperCase() === code) sh.deleteRow(i + 1);
  }
  return { ok: true };
}

/** Simpan status baca / tutup chat admin agar tetap ada setelah logout atau ganti perangkat. */
function actSetState_(auth, d) {
  if (!checkAdmin_(auth).ok) return { ok: false };
  const key = String(d.key || '').trim().toLowerCase().slice(0, 120);
  if (!/^(read|closed):/.test(key)) return { ok: false };
  // status baca hanya boleh naik; status tutup boleh diubah ke 0 (buka lagi)
  writeState_(key, d.value, key.indexOf('read:') === 0);
  return { ok: true };
}

/** User menandai chat dari admin sudah dibaca (disimpan per email, hanya boleh naik). */
function actSetRead_(auth, d) {
  const u = authUser_(auth);
  if (!u) return { ok: false };
  writeState_('uread:' + u.email, d.value, true);
  return { ok: true };
}

function getState_(key) {
  const rows = readRows_('Reads');
  for (let i = 0; i < rows.length; i++) if (String(rows[i].key) === key) return num_(rows[i].value);
  return 0;
}

function writeState_(key, value, onlyIncrease) {
  value = Math.max(0, Math.round(num_(value)));
  const sh = getSheet_('Reads');
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === key) {
      if (onlyIncrease && value <= num_(vals[i][1])) return;
      sh.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  appendRow_('Reads', { key: key, value: value });
}

function actSetConfig_(auth, d) {
  if (!checkAdmin_(auth).ok) return { ok: false };
  const cfg = {
    price: Math.max(0, Math.round(num_(d.price))),
    durationDays: Math.max(1, Math.round(num_(d.durationDays)) || 90),
    bank: clean_(d.bank, 400),
    terms: clean_(d.terms, 800)
  };
  const sh = getSheet_('Config');
  const vals = sh.getDataRange().getValues();
  Object.keys(cfg).forEach(k => {
    let row = -1;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === k) { row = i + 1; break; }
    if (row > 0) sh.getRange(row, 2).setValue(String(cfg[k]));
    else sh.appendRow([k, String(cfg[k])]);
  });
  CacheService.getScriptCache().remove('PUBLIC');
  return { ok: true };
}

// ----------------------------- OTENTIKASI -----------------------------------

function checkAdmin_(auth) {
  auth = auth || {};
  if (isLocked_('admin')) return { ok: false, error: 'Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.' };
  const storedHash = PropertiesService.getScriptProperties().getProperty('ADMIN_PASS_HASH') || ADMIN_PASS_HASH;
  const okUser = safeEq_(String(auth.u || '').trim().toLowerCase(), ADMIN_USER.toLowerCase());
  const okPass = safeEq_(sha256Hex_(String(auth.p || '')), storedHash);
  if (okUser && okPass) { clearFail_('admin'); return { ok: true }; }
  addFail_('admin');
  return { ok: false, error: 'Username atau password admin salah!' };
}

function authUser_(auth) {
  if (!auth) return null;
  const email = String(auth.email || '').trim().toLowerCase();
  const hash = String(auth.hash || '');
  if (!email || !hash) return null;
  // Batas sesi lebih longgar dari login, agar perangkat lama yang masih polling tidak mengunci login
  if (isLocked_('sess:' + email, MAX_SESSION_FAILS)) return null;
  const u = findUser_(email);
  if (!u || !verify_(u.salt, hash, u.passHash)) { addFail_('sess:' + email); return null; }
  return u;
}

// ----------------------------- BANTUAN: DATA --------------------------------

function ss_() {
  const id = SPREADSHEET_ID || PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error('Spreadsheet tidak ditemukan. Buat script dari dalam Google Sheets atau isi SPREADSHEET_ID.');
  return active;
}

function getSheet_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const head = SHEETS[name];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readRows_(name) {
  const sh = getSheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const head = SHEETS[name];
  return sh.getRange(2, 1, last - 1, head.length).getValues().map(row => {
    const o = {};
    head.forEach((h, i) => { o[h] = row[i]; });
    return o;
  });
}

function appendRow_(name, obj) {
  const sh = getSheet_(name), head = SHEETS[name];
  const numeric = NUMERIC_COLS[name] || [];
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, head.length);
  // Kolom teks diset "plain text" agar nomor HP (0812...), tanggal, dan email tidak diubah otomatis oleh Sheets
  range.setNumberFormats([head.map(h => (numeric.indexOf(h) < 0 ? '@' : '0'))]);
  range.setValues([head.map(h => (obj[h] === undefined ? '' : obj[h]))]);
}

function updateCells_(name, rowIndex, fields) {
  const sh = getSheet_(name);
  const head = SHEETS[name];
  Object.keys(fields).forEach(k => {
    const col = head.indexOf(k);
    if (col >= 0) sh.getRange(rowIndex, col + 1).setValue(fields[k]);
  });
}

function findUser_(email) {
  const f = findUserRow_(email);
  return f ? f.user : null;
}

function findUserRow_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return null;
  const sh = getSheet_('Users');
  const last = sh.getLastRow();
  if (last < 2) return null;
  const head = SHEETS.Users;
  const emailCol = head.indexOf('email');
  const vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][emailCol]).trim().toLowerCase() === email) {
      const o = {};
      head.forEach((h, k) => { o[h] = vals[i][k]; });
      return { user: o, row: i + 2 };
    }
  }
  return null;
}

function publicUser_(u) {
  return {
    uid: String(u.uid), name: String(u.name), email: String(u.email), phone: String(u.phone),
    referral: String(u.referral || ''), referralOwner: String(u.referralOwner || '-'),
    activeUntil: num_(u.activeUntil), createdAt: num_(u.createdAt)
  };
}

function chatMsg_(c) {
  const m = { from: String(c.from), text: String(c.text), time: String(c.time), ts: num_(c.ts) };
  if (c.img) m.img = String(c.img);
  return m;
}

function getChat_(email) {
  email = String(email).toLowerCase();
  return readRows_('Chats').filter(c => String(c.email).toLowerCase() === email).map(chatMsg_);
}

function getConfig_() {
  const cfg = { price: DEFAULT_CONFIG.price, durationDays: DEFAULT_CONFIG.durationDays, bank: DEFAULT_CONFIG.bank, terms: DEFAULT_CONFIG.terms };
  readRows_('Config').forEach(r => {
    const k = String(r.key);
    if (k === 'price' || k === 'durationDays') cfg[k] = num_(r.value);
    else if (k === 'bank' || k === 'terms') cfg[k] = String(r.value);
  });
  return cfg;
}

// ----------------------------- BANTUAN: GAMBAR ------------------------------

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (_) { /* folder terhapus, buat ulang */ } }
  const folder = DriveApp.createFolder(DRIVE_FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function saveImage_(dataUrl, email) {
  const m = /^data:image\/(jpeg|jpg|png|webp);base64,([A-Za-z0-9+\/=]+)$/.exec(dataUrl);
  if (!m || m[2].length > MAX_IMG_BASE64) return '';
  const mime = 'image/' + (m[1] === 'jpg' ? 'jpeg' : m[1]);
  const ext = m[1] === 'jpg' ? 'jpeg' : m[1];
  const bytes = Utilities.base64Decode(m[2]);
  const blob = Utilities.newBlob(bytes, mime, email.replace(/[^a-z0-9@._-]/g, '_') + '_' + Date.now() + '.' + ext);
  const file = getFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
}

// ----------------------------- BANTUAN: KEAMANAN ----------------------------

function sha256Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2)).join('');
}

function hash_(salt, clientHash) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(clientHash), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2)).join('');
}

function verify_(salt, clientHash, stored) {
  return safeEq_(hash_(salt, clientHash), String(stored));
}

function safeEq_(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  const n = Math.max(a.length, b.length);
  for (let i = 0; i < n; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function failKey_(k) { return 'fail:' + hash_('k', k).slice(0, 40); }
function isLocked_(k, max) {
  const v = CacheService.getScriptCache().get(failKey_(k));
  return !!v && Number(v) >= (max || MAX_FAILS);
}
function addFail_(k) {
  const c = CacheService.getScriptCache(), key = failKey_(k);
  const n = Number(c.get(key) || 0) + 1;
  c.put(key, String(n), FAIL_WINDOW_SEC);
}
function clearFail_(k) { CacheService.getScriptCache().remove(failKey_(k)); }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ----------------------------- BANTUAN: UMUM --------------------------------

function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function clamp_(v, min, max) { return Math.min(max, Math.max(min, Math.round(num_(v)))); }
function clean_(v, max) { return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max); }
function normPaket_(v) { const s = String(v); return s === 'SKD' ? 'SKD' : (/^\d+$/.test(s) ? Number(s) : s); }
