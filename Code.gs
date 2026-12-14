/**
 * =====================================================================
 *  CBT INFORMATIKA SMA NUGRAHA - BACKEND (Google Apps Script Web App)
 *  Versi performa tinggi (untuk 500+ peserta bersamaan)
 * =====================================================================
 *  Deploy: Deploy > New deployment > Web app
 *          Execute as: Me | Who has access: Anyone
 *  Setelah menempel kode ini: jalankan fungsi setup() SEKALI
 *  (membuat sheet pendukung + memasang pemicu otomatis), lalu
 *  Deploy > Manage deployments > pensil > New version > Deploy.
 *
 *  Cara kerja agar cepat:
 *   - Data siswa/guru/ujian dibaca dari CacheService (bukan dari Sheet) pada tiap permintaan.
 *   - Status sesi ujian (pelanggaran, kunci, waktu) disimpan di cache dan
 *     disalin ke Sheet "Sesi Ujian" tiap 1 menit oleh pemicu flushSessions.
 *   - Sinyal "heartbeat" siswa hanya menyentuh cache (tanpa kunci global).
 *   - Token login bertanda tangan (HMAC), tidak disimpan di server.
 * =====================================================================
 */

var SS_ID = '1Xh-Bqr-lOCrUCopS-VB0e5xCTvWIF-17lXDd-CFsU6c';

var SHEET_NAMES = {
  SISWA: ['Siswa'],
  GURU: ['Guru / Admin', 'Guru/Admin', 'Guru', 'Admin'],
  EXAM: ['Pengaturan Ujian'],
  SESI: ['Sesi Ujian'],
  LOG: ['Log Pelanggaran']
};
var EXAM_HEAD = ['ID Ujian', 'Nama Sekolah', 'Nama Ujian', 'Link Google Form', 'Batas Pelanggaran', 'Durasi (Menit)', 'Status (Aktif/Nonaktif)', 'Kelas', 'Guru Pengampu', 'Nama Guru'];
var SESI_HEAD = ['Sesi ID', 'Nama Sekolah', 'Nomor Peserta', 'Nama Siswa', 'Kelas', 'ID Ujian', 'Nama Ujian', 'Mulai (ms)', 'Berakhir (ms)', 'Pelanggaran', 'Status', 'Terakhir Aktif (ms)', 'Waktu Selesai', 'Catatan', 'Jumlah Kunci', 'Buka Otomatis (ms)'];
var LOG_HEAD = ['Waktu', 'Sesi ID', 'Nama Sekolah', 'Nomor Peserta', 'Nama Siswa', 'ID Ujian', 'Jenis', 'Detail', 'Pelanggaran Ke'];

var ST = { RUN: 'Sedang Mengerjakan', LOCK: 'Terkunci', DONE: 'Selesai' };
var TOKEN_TTL = 6 * 60 * 60;        // detik
var SES_TTL = 6 * 60 * 60;          // detik (maks CacheService)
var ONLINE_WINDOW_MS = 100 * 1000;  // online jika heartbeat < 100 detik
var MAX_LOGIN_FAIL = 5;
var GRACE_MS = 120 * 1000;          // masa tenggang setelah waktu habis (harus > CONFIG.SUBMIT_GRACE_SEC di index.html)
/* ---- BUKA KUNCI OTOMATIS ----------------------------------------------------
 * Siswa yang melebihi batas pelanggaran akan terkunci. Kunci dibuka otomatis setelah:
 *   kunci ke-1 = 5 menit, ke-2 = 10 menit, ke-3 = 20 menit, ke-4 = 30 menit.
 * Kunci ke-5 dan seterusnya (di luar daftar) menunggu proktor, kecuali AUTO_UNLOCK_REPEAT_LAST = true.
 * Kosongkan daftar ([]) untuk mematikan fitur ini (semua kunci menunggu proktor).
 * Saat dibuka otomatis, jumlah pelanggaran kembali ke 0 (hitungan kunci tetap bertambah).
 * AUTO_UNLOCK_EXTEND_TIME = true  -> waktu ujian ditambah sebesar lama terkunci (default false: waktu tetap berjalan). */
var AUTO_UNLOCK_MIN = [5, 10, 20, 30];
var AUTO_UNLOCK_REPEAT_LAST = false;
var AUTO_UNLOCK_EXTEND_TIME = false;
var TTL_STUDENTS = 600, TTL_GURU = 600, TTL_EXAM = 15, TTL_SCHOOLS = 300, TTL_MON = 6;

/* ----------------------------- Router ------------------------------ */

var ACTIONS = {
  getSchools: getSchools_, loginSiswa: loginSiswa_, loginAdmin: loginAdmin_, getExams: getExams_,
  startExam: startExam_, heartbeat: heartbeat_, logViolation: logViolation_, finishExam: finishExam_,
  saveExam: saveExam_, deleteExam: deleteExam_, getMonitor: getMonitor_, resetSession: resetSession_,
  getLogs: getLogs_, deleteSession: deleteSession_, deleteLogs: deleteLogs_
};
// Hanya operasi admin yang jarang yang memakai kunci global. Jalur siswa TANPA kunci.
var LOCKED_ACTIONS = ['saveExam', 'deleteExam', 'deleteSession', 'deleteLogs'];

function doGet(e) {
  if (e && e.parameter && e.parameter.debug === '1') {
    var info = {};
    try {
      ss_().getSheets().forEach(function (sh) {
        var cols = Math.max(1, sh.getLastColumn());
        info[sh.getName()] = { baris_data: Math.max(0, sh.getLastRow() - 1), header: sh.getLastRow() > 0 ? sh.getRange(1, 1, 1, cols).getValues()[0] : [] };
      });
    } catch (err) { info = { error: String(err && err.message ? err.message : err) }; }
    return json_({ ok: true, debug: info });
  }
  return json_({ ok: true, service: 'CBT Informatika SMA Nugraha API', time: Date.now() });
}

function doPost(e) {
  var lock = null, got = false;
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = ACTIONS[req.action];
    if (!fn) return json_({ ok: false, error: 'Aksi tidak dikenal.' });
    if (LOCKED_ACTIONS.indexOf(req.action) > -1) {
      lock = LockService.getScriptLock();
      lock.waitLock(15000);
      got = true;
    }
    var res = fn(req) || {};
    res.ok = true;
    return json_(res);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (got) { try { lock.releaseLock(); } catch (x) {} }
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ----------------------------- Helpers ----------------------------- */

var SS_MEMO_ = null;
function ss_() { if (!SS_MEMO_) SS_MEMO_ = SpreadsheetApp.openById(SS_ID); return SS_MEMO_; }

function sheet_(names, create, head) {
  var ss = ss_();
  var list = [].concat(names);
  for (var i = 0; i < list.length; i++) {
    var s = ss.getSheetByName(list[i]);
    if (s) return s;
  }
  var all = ss.getSheets();
  for (var i = 0; i < list.length; i++) {
    var hit = all.filter(function (x) { return x.getName().trim().toLowerCase() === list[i].toLowerCase(); })[0];
    if (hit) return hit;
  }
  if (create) {
    var s = ss.insertSheet(list[0]);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
    return s;
  }
  throw new Error('Sheet "' + list[0] + '" tidak ditemukan di spreadsheet.');
}

function norm_(s) { return String(s).trim().toLowerCase().replace(/\s+/g, ' '); }
function s_(v) { return String(v == null ? '' : v).trim(); }

var KNOWN_ = { 'nama sekolah': 1, 'nama siswa': 1, 'nomor peserta': 1, 'kelas': 1, 'password': 1, 'nama guru': 1, 'username / nip': 1,
  'id ujian': 1, 'nama ujian': 1, 'link google form': 1, 'batas pelanggaran': 1, 'durasi (menit)': 1, 'status (aktif/nonaktif)': 1 };

/** Samakan variasi nama header ke nama baku. */
function canon_(h) {
  var x = norm_(h);
  if (!x) return '';
  if (x.indexOf('sekolah') > -1) return 'nama sekolah';
  if (x.indexOf('nama guru') > -1) return 'nama guru';
  if (x.indexOf('nama siswa') > -1) return 'nama siswa';
  if (x.indexOf('nomor') > -1 || x.indexOf('peserta') > -1) return 'nomor peserta';
  if (x.indexOf('username') > -1 || x.indexOf('nip') > -1) return 'username / nip';
  if (x.indexOf('kelas') > -1) return 'kelas';
  if (x.indexOf('password') > -1 || x.indexOf('sandi') > -1) return 'password';
  if (x.indexOf('id ujian') > -1) return 'id ujian';
  if (x.indexOf('nama ujian') > -1) return 'nama ujian';
  if (x.indexOf('link') > -1 || x.indexOf('form') > -1) return 'link google form';
  if (x.indexOf('batas') > -1) return 'batas pelanggaran';
  if (x.indexOf('durasi') > -1) return 'durasi (menit)';
  if (x.indexOf('status') > -1) return 'status (aktif/nonaktif)';
  return x;
}

/** Baca sheet menjadi array objek; baris header dicari otomatis di 6 baris pertama. */
function table_(sh) {
  var v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  var hi = 0, best = -1, r, c;
  for (r = 0; r < Math.min(v.length, 6); r++) {
    var sc = 0;
    for (c = 0; c < v[r].length; c++) { if (KNOWN_[canon_(v[r][c])]) sc++; }
    if (sc > best) { best = sc; hi = r; }
  }
  var h = v[hi].map(canon_);
  var out = [];
  for (var i = hi + 1; i < v.length; i++) {
    var o = { _row: i + 1 }, filled = false;
    for (var j = 0; j < h.length; j++) {
      if (!h[j]) continue;
      if (o[h[j]] === undefined) o[h[j]] = v[i][j];
      if (s_(v[i][j]) !== '') filled = true;
    }
    if (filled) out.push(o);
  }
  return out;
}

function isWildcard_(school) {
  var a = s_(school).toLowerCase();
  return a === 'semua' || a === '*' || a === 'all';
}
function canSchool_(admin, school) {
  return isWildcard_(admin.school) || s_(admin.school).toLowerCase() === s_(school).toLowerCase();
}

function throttle_(key) {
  var c = CacheService.getScriptCache();
  var n = Number(c.get(key) || 0);
  if (n >= MAX_LOGIN_FAIL) throw new Error('Terlalu banyak percobaan gagal. Coba lagi dalam 5 menit.');
  return {
    fail: function () { c.put(key, String(n + 1), 300); },
    ok: function () { c.remove(key); }
  };
}

/** Ambil src jika admin menempelkan kode <iframe>, pastikan ?embedded=true. */
function toEmbed_(raw) {
  var url = s_(raw);
  var m = url.match(/src=["']([^"']+)["']/i);
  if (m) url = m[1].replace(/&amp;/g, '&');
  if (!/^https:\/\/docs\.google\.com\/forms\//i.test(url)) {
    throw new Error('Link harus berupa Google Form (https://docs.google.com/forms/...). Link pendek forms.gle tidak bisa di-embed.');
  }
  if (url.indexOf('embedded=true') === -1) url += (url.indexOf('?') > -1 ? '&' : '?') + 'embedded=true';
  return url;
}


/* ------------------------- Cache util ------------------------- */

function cache_() { return CacheService.getScriptCache(); }

function getAllCache_(keys) {
  var c = cache_(), out = {};
  for (var i = 0; i < keys.length; i += 100) {
    var part = c.getAll(keys.slice(i, i + 100));
    for (var k in part) out[k] = part[k];
  }
  return out;
}
/** Nilai besar dipecah (batas CacheService 100KB per item). */
function putBig_(key, str, ttl) {
  var c = cache_(), o = {}, n = 0;
  for (var i = 0; i < str.length; i += 30000) { o[key + ':' + n] = str.substr(i, 30000); n++; }
  o[key + ':n'] = String(n);
  c.putAll(o, ttl);
}
function getBig_(key) {
  var c = cache_(), n = c.get(key + ':n');
  if (!n) return null;
  n = Number(n);
  var ks = [], i;
  for (i = 0; i < n; i++) ks.push(key + ':' + i);
  var m = c.getAll(ks), s = '';
  for (i = 0; i < n; i++) { var p = m[key + ':' + i]; if (p == null) return null; s += p; }
  return s;
}
function delBig_(key) {
  var c = cache_(), n = c.get(key + ':n'), ks = [key + ':n'];
  if (n) for (var i = 0; i < Number(n); i++) ks.push(key + ':' + i);
  c.removeAll(ks);
}

/** Baca tabel dari cache; jika kosong, bangun ulang dari Sheet (hanya satu eksekusi yang membangun). */
function tableCached_(tag, names, ttl, force) {
  var key = 'tbl_' + tag, s;
  if (!force) { s = getBig_(key); if (s) return JSON.parse(s); }
  var lock = LockService.getScriptLock(), got = false;
  try {
    got = lock.tryLock(8000);
    if (!force) { s = getBig_(key); if (s) return JSON.parse(s); }
    var rows = table_(sheet_(names));
    putBig_(key, JSON.stringify(rows), ttl);
    return rows;
  } finally { if (got) { try { lock.releaseLock(); } catch (x) {} } }
}
function studentsRows_() { return tableCached_('siswa', SHEET_NAMES.SISWA, TTL_STUDENTS); }
function guruRows_() { return tableCached_('guru', SHEET_NAMES.GURU, TTL_GURU); }
function examRows_() { return tableCached_('exam', SHEET_NAMES.EXAM, TTL_EXAM); }

/* ------------------- Token bertanda tangan (stateless) ------------------- */

function secret_() {
  var c = cache_().get('sec');
  if (c) return c;
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', s); }
  cache_().put('sec', s, SES_TTL);
  return s;
}
function sign_(data) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(data, secret_())); }
function issueToken_(user) {
  var u = JSON.parse(JSON.stringify(user));
  u.exp = Date.now() + TOKEN_TTL * 1000;
  var body = Utilities.base64EncodeWebSafe(Utilities.newBlob(JSON.stringify(u)).getBytes());
  return body + '.' + sign_(body);
}
function auth_(req, role) {
  var t = s_(req.token);
  if (!t) throw new Error('Token tidak ada. Silakan login.');
  var i = t.indexOf('.');
  var bad = 'Sesi login berakhir. Silakan login ulang.';
  if (i < 1) throw new Error(bad);
  var body = t.substring(0, i);
  if (t.substring(i + 1) !== sign_(body)) throw new Error(bad);
  var u = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString());
  if (!u.exp || u.exp < Date.now()) throw new Error(bad);
  if (role && u.role !== role) throw new Error('Akses ditolak.');
  return u;
}

/* ----------------------------- Ujian ----------------------------- */

function examOut_(r, withLink) {
  var o = {
    id: s_(r['id ujian']),
    school: s_(r['nama sekolah']),
    name: s_(r['nama ujian']),
    max: Number(r['batas pelanggaran']) || 3,
    duration: Number(r['durasi (menit)']) || 60,
    status: /^aktif$/i.test(s_(r['status (aktif/nonaktif)'])) ? 'Aktif' : 'Nonaktif',
    kelas: s_(r['kelas']),
    guru: s_(r['guru pengampu']),
    guruNama: s_(r['nama guru'])
  };
  if (withLink) o.link = s_(r['link google form']);
  return o;
}
function findExam_(id) {
  var r = examRows_().filter(function (x) { return s_(x['id ujian']) === s_(id); })[0];
  if (!r) throw new Error('Ujian tidak ditemukan.');
  return r;
}
function freshExamRows_() { return table_(examSheet_()); }

/** Sheet "Pengaturan Ujian": otomatis menambah kolom Kelas, Guru (Username/NIP), Nama Guru bila belum ada. */
function examSheet_() {
  var sh = sheet_(SHEET_NAMES.EXAM);
  if (!cache_().get('exam_cols10')) {
    try {
      var last = Math.max(sh.getLastColumn(), 7);
      var h = sh.getRange(1, 1, 1, last).getValues()[0], low = h.map(function (x) { return canon_(x); }), col = last;
      for (var i = 7; i < EXAM_HEAD.length; i++) {
        if (low.indexOf(EXAM_HEAD[i].toLowerCase()) < 0) {
          col++;
          if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
          sh.getRange(1, col).setValue(EXAM_HEAD[i]).setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
        }
      }
      cache_().put('exam_cols10', '1', 21600);
    } catch (e) {}
  }
  return sh;
}
/** Tulis satu baris ujian berdasarkan NAMA KOLOM (urutan kolom bebas). obj: {'id ujian': ..., 'kelas': ...} */
function writeExamRow_(sh, rowNum, obj) {
  var width = sh.getLastColumn(), head = sh.getRange(1, 1, 1, width).getValues()[0], map = {}, i;
  for (i = 0; i < head.length; i++) { var k = canon_(head[i]); if (k && !map[k]) map[k] = i + 1; }
  var row = rowNum ? sh.getRange(rowNum, 1, 1, width).getValues()[0] : [];
  for (i = row.length; i < width; i++) row.push('');
  Object.keys(obj).forEach(function (k) { if (map[k]) row[map[k] - 1] = obj[k]; });
  if (rowNum) sh.getRange(rowNum, 1, 1, width).setValues([row]); else sh.appendRow(row);
}

/* ---- kelas & guru pemilik ujian ---- */
function normKelas_(x) { return s_(x).toLowerCase().replace(/[^a-z0-9]+/g, ''); }
function kelasTokens_(x) { return s_(x).toLowerCase().split(/[^a-z0-9]+/).filter(function (t) { return t; }); }
/** Kolom Kelas kosong / "Semua" / "*" = semua kelas. Beberapa kelas dipisah koma / titik koma / baris baru.
 *  Akhiran * = semua kelas yang diawali kata tersebut: "XII*" = XII IPA 1, XII IPS 2, ... (tetapi BUKAN XI); "XI IPA*" = XI IPA 1, XI IPA 2, ... */
function kelasOk_(spec, kelas) {
  var items = s_(spec).split(/[,;\n|]+/).map(s_).filter(function (x) { return x; });
  if (!items.length) return true;
  var kt = kelasTokens_(kelas), kn = normKelas_(kelas);
  for (var i = 0; i < items.length; i++) {
    var p = items[i].toLowerCase();
    if (p === '*' || p === 'semua' || p === 'all' || p === 'semua kelas') return true;
    var star = p.charAt(p.length - 1) === '*', pt = kelasTokens_(star ? p.slice(0, -1) : p);
    if (!pt.length) continue;
    if (star) {
      if (kt.length >= pt.length) { var same = true; for (var j = 0; j < pt.length; j++) { if (kt[j] !== pt[j]) { same = false; break; } } if (same) return true; }
    } else if (normKelas_(p) === kn) return true;
  }
  return false;
}
function ownerOf_(r) { return s_(r['guru pengampu']); }
/** Boleh mengelola ujian ini? Super-admin / akses-semua, pemilik, atau ujian tanpa pemilik (lama). */
function canManageExam_(u, r) {
  if (!canSchool_(u, r['nama sekolah'])) return false;
  var ow = ownerOf_(r);
  return !!(u.wildcard || u.all || !ow || ow === u.username);
}
function gurusFor_(u) {
  if (!(u.wildcard || u.all)) return [];
  return guruRows_().filter(function (g) { return canSchool_(u, g['nama sekolah']); })
    .map(function (g) { return { username: s_(g['username / nip']), nama: s_(g['nama guru']), school: s_(g['nama sekolah']) }; });
}
function guruName_(username) {
  var g = guruRows_().filter(function (x) { return s_(x['username / nip']) === s_(username); })[0];
  return g ? s_(g['nama guru']) : '';
}
/** Filter guru untuk monitor & log: ''/all = semua; me = milik saya (+ ujian tanpa guru); selain itu = username guru. */
function guruFilter_(u, guru) {
  guru = s_(guru);
  if (!guru || guru === 'all') return function () { return true; };
  var owner = {};
  examRows_().forEach(function (r) { owner[s_(r['id ujian'])] = ownerOf_(r); });
  return function (examId) {
    var o = owner[s_(examId)];
    if (o === undefined) return guru === 'me';
    if (guru === 'me') return !o || o === u.username;
    return o === guru;
  };
}

/* ----------------------------- Sesi ----------------------------- */

function sesiSheet_() {
  var sh = sheet_(SHEET_NAMES.SESI, true, SESI_HEAD);
  if (!cache_().get('sesi_cols16')) {                     // sheet lama (14 kolom) otomatis ditambah 2 kolom baru
    try {
      var need = SESI_HEAD.length;
      if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
      var h = sh.getRange(1, 1, 1, need).getValues()[0], fix = false;
      for (var i = 14; i < need; i++) { if (!s_(h[i])) { h[i] = SESI_HEAD[i]; fix = true; } }
      if (fix) sh.getRange(1, 15, 1, need - 14).setValues([h.slice(14)]).setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
      cache_().put('sesi_cols16', '1', 21600);
    } catch (e) {}
  }
  return sh;
}
function logSheet_() { return sheet_(SHEET_NAMES.LOG, true, LOG_HEAD); }

function sid_(school, nomor, examId) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s_(school).toLowerCase() + '|' + s_(nomor) + '|' + s_(examId));
  return d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('').substring(0, 12);
}
function nowStr_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'); }
function getSes_(id) { var raw = cache_().get('ses:' + id); return raw ? JSON.parse(raw) : null; }
function putSes_(s) { cache_().put('ses:' + s.id, JSON.stringify(s), SES_TTL); }

function sesFromRow_(v) {
  return {
    id: s_(v[0]), school: s_(v[1]), nomor: s_(v[2]), nama: s_(v[3]), kelas: s_(v[4]), examId: s_(v[5]), examName: s_(v[6]),
    start: Number(v[7]) || 0, end: Number(v[8]) || 0, violations: Number(v[9]) || 0, status: s_(v[10]),
    last: Number(v[11]) || 0, finishedAt: s_(v[12]), note: s_(v[13]),
    locks: Number(v[14]) || 0, unlockAt: Number(v[15]) || 0
  };
}
/** Cache dulu; jika tidak ada (mis. cache terhapus) ambil dari Sheet. */
function loadSes_(id) {
  var s = getSes_(id);
  if (s) return s;
  if (!id) return null;
  var sh = sesiSheet_();
  var f = sh.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  if (!f) return null;
  s = sesFromRow_(sh.getRange(f.getRow(), 1, 1, SESI_HEAD.length).getValues()[0]);
  putSes_(s);
  return s;
}
function ownSes_(req, u) {
  var s = loadSes_(s_(req.sessionId));
  if (!s || s.nomor !== u.nomor || s.school !== u.school) throw new Error('Sesi tidak valid.');
  return s;
}
function expire_(s) {
  if (s.status === ST.RUN && Date.now() > s.end + GRACE_MS) {
    s.status = ST.DONE; s.finishedAt = nowStr_(); s.note = 'Waktu habis';
    putSes_(s);
  } else if (s.status === ST.LOCK) {
    autoUnlock_(s);
  }
  return s;
}

/** Lama kunci (menit) untuk kunci ke-n; 0 = tidak dibuka otomatis (menunggu proktor). */
function lockMinutes_(n) {
  if (!AUTO_UNLOCK_MIN.length) return 0;
  var m = AUTO_UNLOCK_MIN[n - 1];
  if (m == null && AUTO_UNLOCK_REPEAT_LAST) m = AUTO_UNLOCK_MIN[AUTO_UNLOCK_MIN.length - 1];
  return Number(m) > 0 ? Number(m) : 0;
}
/** Buka kunci otomatis bila masa tunggu sudah lewat. Mengembalikan true jika status berubah. */
function autoUnlock_(s) {
  if (!s || s.status !== ST.LOCK || !(s.unlockAt > 0)) return false;
  var now = Date.now();
  if (now < s.unlockAt) return false;
  var mins = lockMinutes_(s.locks || 1);
  if (now > s.end + GRACE_MS) {                       // waktu ujian sudah habis selama terkunci -> tidak ada yang dibuka
    s.status = ST.DONE; s.finishedAt = nowStr_(); s.unlockAt = 0; s.note = 'Waktu habis (saat terkunci)';
    putSes_(s);
    return true;
  }
  if (AUTO_UNLOCK_EXTEND_TIME) s.end += mins * 60000;
  s.status = ST.RUN; s.violations = 0; s.last = now; s.unlockAt = 0; s.finishedAt = '';
  s.note = 'Dibuka otomatis setelah ' + mins + ' menit (kunci ke-' + (s.locks || 1) + ')';
  putSes_(s);
  try { appendRetry_(logSheet_(), [new Date(), s.id, s.school, "'" + s.nomor, s.nama, s.examId, 'buka-otomatis', s.note, 0]); } catch (e) {}
  return true;
}
function stateOf_(s, max) {
  return { id: s.id, status: s.status, violations: s.violations, max: max || s.max || 3, endsAt: s.end, serverNow: Date.now(), note: s.note, locks: s.locks || 0, unlockAt: s.unlockAt || 0 };
}
function appendRetry_(sh, row) {
  for (var i = 0; i < 3; i++) {
    try { sh.appendRow(row); return; }
    catch (e) { if (i === 2) throw e; Utilities.sleep(250 * (i + 1)); }
  }
}

/** Semua sesi (Sheet digabung status terbaru dari cache). */
function allSesMerged_() {
  var sh = sesiSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, SESI_HEAD.length).getValues();
  var ids = [], i;
  for (i = 0; i < rows.length; i++) { var id = s_(rows[i][0]); if (id) ids.push('ses:' + id); }
  var m = getAllCache_(ids), seen = {}, out = [];
  for (i = 0; i < rows.length; i++) {
    var sid = s_(rows[i][0]);
    if (!sid || seen[sid]) continue;
    seen[sid] = 1;
    out.push(m['ses:' + sid] ? JSON.parse(m['ses:' + sid]) : sesFromRow_(rows[i]));
  }
  return out;
}

/** Salin status dari cache ke Sheet secara massal (dipanggil pemicu tiap 1 menit). */
function flushSessions_() {
  var lock = LockService.getScriptLock(), got = false;
  try {
    got = lock.tryLock(8000);
    if (!got) return;
    var sh = sesiSheet_(), last = sh.getLastRow();
    if (last < 2) return;
    var vals = sh.getRange(2, 1, last - 1, SESI_HEAD.length).getValues();
    var keys = vals.map(function (v) { return 'ses:' + s_(v[0]); });
    var m = getAllCache_(keys);
    var out = [], changed = false;
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i], raw = m[keys[i]];
      var cur = [v[8], v[9], v[10], v[11], v[12], v[13], v[14], v[15]];
      if (raw) {
        var s = JSON.parse(raw);
        if (s.status === ST.LOCK) autoUnlock_(s);        // pemicu tiap menit ikut membuka kunci yang masa tunggunya habis
        var nw = [s.end, s.violations, s.status, s.last || 0, s.finishedAt ? "'" + s.finishedAt : '', s.note || '', s.locks || 0, s.unlockAt || 0];
        if (Number(cur[0]) !== Number(s.end) || Number(cur[1]) !== Number(s.violations) || s_(cur[2]) !== s_(s.status) ||
            Math.abs((Number(cur[3]) || 0) - (Number(s.last) || 0)) >= 30000 || s_(cur[4]) !== s_(s.finishedAt) || s_(cur[5]) !== s_(s.note) ||
            Number(cur[6] || 0) !== Number(s.locks || 0) || Number(cur[7] || 0) !== Number(s.unlockAt || 0)) {
          changed = true; out.push(nw); continue;
        }
      }
      out.push(cur);
    }
    if (changed) sh.getRange(2, 9, out.length, 8).setValues(out);
  } finally { if (got) { try { lock.releaseLock(); } catch (x) {} } }
}
function flushSessions() { flushSessions_(); }

function warmCache() {
  tableCached_('siswa', SHEET_NAMES.SISWA, TTL_STUDENTS, true);
  tableCached_('guru', SHEET_NAMES.GURU, TTL_GURU, true);
  tableCached_('exam', SHEET_NAMES.EXAM, TTL_EXAM, true);
  cache_().remove('schools');
  getSchools_();
}

/* ----------------------------- Actions ----------------------------- */

function getSchools_() {
  var c = cache_().get('schools');
  if (c) return { schools: JSON.parse(c) };
  var set = {};
  function add(rows) {
    rows.forEach(function (r) { var n = s_(r['nama sekolah']); if (n && !isWildcard_(n)) set[n] = 1; });
  }
  try { add(studentsRows_()); } catch (e) {}
  if (!Object.keys(set).length) {
    try { add(examRows_()); } catch (e1) {}
    try { add(guruRows_()); } catch (e2) {}
  }
  var list = Object.keys(set).sort();
  if (list.length) cache_().put('schools', JSON.stringify(list), TTL_SCHOOLS);
  return { schools: list };
}

function loginSiswa_(req) {
  var school = s_(req.school), nomor = s_(req.nomor), pass = s_(req.password);
  if (!school || !nomor || !pass) throw new Error('Lengkapi sekolah, nomor peserta, dan password.');
  var th = throttle_('fail_s_' + school + '_' + nomor);
  var r = studentsRows_().filter(function (x) {
    return s_(x['nama sekolah']).toLowerCase() === school.toLowerCase() && s_(x['nomor peserta']) === nomor;
  })[0];
  if (!r || s_(r['password']) !== pass) { th.fail(); throw new Error('Nomor peserta atau password salah.'); }
  th.ok();
  var user = { role: 'siswa', school: s_(r['nama sekolah']), nomor: nomor, nama: s_(r['nama siswa']), kelas: s_(r['kelas']) };
  return { token: issueToken_(user), user: user, exams: listExamsForStudent_(user) };
}

function loginAdmin_(req) {
  var username = s_(req.username), pass = s_(req.password);
  if (!username || !pass) throw new Error('Lengkapi username dan password.');
  var th = throttle_('fail_a_' + username);
  var r = guruRows_().filter(function (x) { return s_(x['username / nip']) === username; })[0];
  if (!r || s_(r['password']) !== pass) { th.fail(); throw new Error('Username/NIP atau password salah.'); }
  th.ok();
  var user = { role: 'admin', school: s_(r['nama sekolah']), nama: s_(r['nama guru']), username: username };
  user.wildcard = isWildcard_(user.school);
  user.all = /^(ya|y|semua|true|1)$/i.test(s_(r['akses semua ujian']));   // kolom opsional di sheet Guru: guru ini boleh mengelola SEMUA ujian di sekolahnya
  return { token: issueToken_(user), user: user, exams: listExamsForAdmin_(user), schools: getSchools_().schools, gurus: gurusFor_(user) };
}

function listExamsForStudent_(user) {
  var rows = examRows_().filter(function (r) {
    return s_(r['nama sekolah']).toLowerCase() === user.school.toLowerCase() && /^aktif$/i.test(s_(r['status (aktif/nonaktif)'])) && kelasOk_(r['kelas'], user.kelas);
  });
  var keys = rows.map(function (r) { return 'ses:' + sid_(user.school, user.nomor, s_(r['id ujian'])); });
  var m = getAllCache_(keys), now = Date.now();
  return rows.map(function (r, i) {
    var e = examOut_(r, false), raw = m[keys[i]], st = null;
    if (raw) { var s = JSON.parse(raw); st = s.status; if (st === ST.RUN && now > s.end + GRACE_MS) st = ST.DONE; }
    e.myStatus = st;
    return e;
  });
}
function listExamsForAdmin_(user) {
  return freshExamRows_()
    .filter(function (r) { return canSchool_(user, r['nama sekolah']); })
    .map(function (r) { var o = examOut_(r, true); o.mine = !!o.guru && o.guru === user.username; o.canEdit = canManageExam_(user, r); return o; });
}

function getExams_(req) {
  var u = auth_(req);
  if (u.role === 'admin') return { exams: listExamsForAdmin_(u), gurus: gurusFor_(u) };
  return { exams: listExamsForStudent_(u) };
}

function startExam_(req) {
  var u = auth_(req, 'siswa');
  var ex = examOut_(findExam_(req.examId), true);
  if (ex.school.toLowerCase() !== u.school.toLowerCase()) throw new Error('Ujian ini bukan untuk sekolah Anda.');
  if (ex.status !== 'Aktif') throw new Error('Ujian sedang tidak aktif.');

  var id = sid_(u.school, u.nomor, ex.id), now = Date.now();
  var s = loadSes_(id);
  if (!s && !kelasOk_(ex.kelas, u.kelas)) throw new Error('Ujian ini untuk kelas ' + ex.kelas + '. Kelas Anda: ' + (u.kelas || '-') + '.');
  if (!s) {
    s = { id: id, school: u.school, nomor: u.nomor, nama: u.nama, kelas: u.kelas, examId: ex.id, examName: ex.name,
      start: now, end: now + ex.duration * 60000, violations: 0, status: ST.RUN, last: now, finishedAt: '', note: 'Mulai', max: ex.max, locks: 0, unlockAt: 0 };
    appendRetry_(sesiSheet_(), [id, u.school, "'" + u.nomor, u.nama, u.kelas, ex.id, ex.name, now, s.end, 0, ST.RUN, now, '', 'Mulai', 0, 0]);
  } else {
    expire_(s);
  }
  if (s.status === ST.DONE) throw new Error('Anda sudah menyelesaikan ujian ini.');
  s.last = now; s.max = ex.max;
  putSes_(s);

  var out = { session: stateOf_(s, ex.max), exam: { id: ex.id, name: ex.name, school: ex.school, duration: ex.duration, max: ex.max } };
  if (s.status === ST.RUN) out.exam.link = toEmbed_(ex.link);
  return out;
}

function heartbeat_(req) {
  var u = auth_(req, 'siswa');
  var s = ownSes_(req, u);
  expire_(s);
  var now = Date.now();
  if (now - (s.last || 0) > 20000) { s.last = now; putSes_(s); }
  var out = { session: stateOf_(s) };
  if (s.status === ST.RUN && req.wantLink) out.link = toEmbed_(examOut_(findExam_(s.examId), true).link);
  return out;
}

function logViolation_(req) {
  var u = auth_(req, 'siswa');
  var s = ownSes_(req, u);
  expire_(s);
  var max = s.max || 3;
  try { max = examOut_(findExam_(s.examId), false).max; } catch (e) {}
  if (s.status === ST.RUN) {
    var n = s.violations + 1;
    s.violations = n; s.max = max; s.last = Date.now();
    if (n >= max) {
      s.status = ST.LOCK; s.locks = (s.locks || 0) + 1;
      var mins = lockMinutes_(s.locks);
      s.unlockAt = mins ? Date.now() + mins * 60000 : 0;
      s.note = 'Terkunci otomatis (kunci ke-' + s.locks + '): melebihi batas pelanggaran' + (mins ? '. Dibuka otomatis dalam ' + mins + ' menit' : '. Menunggu proktor');
    }
    putSes_(s);
    try { appendRetry_(logSheet_(), [new Date(), s.id, s.school, "'" + s.nomor, s.nama, s.examId, s_(req.type), s_(req.detail).substring(0, 200), n]); } catch (e2) {}
  }
  return { session: stateOf_(s, max) };
}

function finishExam_(req) {
  var u = auth_(req, 'siswa');
  var s = ownSes_(req, u);
  if (s.status !== ST.DONE) {
    s.status = ST.DONE; s.finishedAt = nowStr_(); s.last = Date.now(); s.unlockAt = 0;
    s.note = s_(req.reason) === 'timeout' ? 'Waktu habis' : 'Selesai oleh siswa';
    putSes_(s);
  }
  return { session: stateOf_(s) };
}

function saveExam_(req) {
  var u = auth_(req, 'admin');
  var e = req.exam || {};
  var school = s_(e.school), name = s_(e.name);
  var max = parseInt(e.max, 10), dur = parseInt(e.duration, 10);
  var status = /^aktif$/i.test(s_(e.status)) ? 'Aktif' : 'Nonaktif';
  if (!school || !name) throw new Error('Nama sekolah dan nama ujian wajib diisi.');
  if (!canSchool_(u, school)) throw new Error('Anda tidak berhak mengelola sekolah "' + school + '".');
  if (!(max >= 1 && max <= 50)) throw new Error('Batas pelanggaran harus 1-50.');
  if (!(dur >= 1 && dur <= 600)) throw new Error('Durasi harus 1-600 menit.');
  var link = toEmbed_(e.link);
  var kelas = s_(e.kelas).replace(/\s*[;\n|]\s*/g, ', ');
  var all = !!(u.wildcard || u.all);

  var sh = examSheet_();
  var id = s_(e.id), owner = s_(e.guru), rowNum = 0;
  if (id) {
    var f = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
    if (!f) throw new Error('Ujian tidak ditemukan.');
    var old = freshExamRows_().filter(function (x) { return s_(x['id ujian']) === id; })[0];
    if (!old || !canSchool_(u, old['nama sekolah'])) throw new Error('Akses ditolak.');
    if (!canManageExam_(u, old)) throw new Error('Ujian ini milik guru lain (' + (s_(old['nama guru']) || ownerOf_(old)) + '). Anda tidak dapat mengubahnya.');
    rowNum = f.getRow();
    owner = all ? (owner || ownerOf_(old)) : (ownerOf_(old) || u.username);   // guru biasa: tidak bisa memindahkan kepemilikan; ujian lama tanpa guru otomatis diklaim
  } else {
    var used = {}; freshExamRows_().forEach(function (x) { used[s_(x['id ujian'])] = 1; });
    do { id = 'UJ-' + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 1296).toString(36).toUpperCase(); } while (used[id]);   // ID unik (akhiran acak)
    owner = (all && owner) ? owner : u.username;
  }
  var ownerNama = owner === u.username ? s_(u.nama) : guruName_(owner);
  if (all && owner && owner !== u.username && !ownerNama) throw new Error('Guru "' + owner + '" tidak ditemukan di sheet Guru / Admin.');
  writeExamRow_(sh, rowNum, { 'id ujian': id, 'nama sekolah': school, 'nama ujian': name, 'link google form': link, 'batas pelanggaran': max, 'durasi (menit)': dur,
    'status (aktif/nonaktif)': status, 'kelas': kelas, 'guru pengampu': owner, 'nama guru': ownerNama });
  delBig_('tbl_exam');
  return { id: id, exams: listExamsForAdmin_(u), gurus: gurusFor_(u) };
}

function deleteExam_(req) {
  var u = auth_(req, 'admin');
  var r = freshExamRows_().filter(function (x) { return s_(x['id ujian']) === s_(req.id); })[0];
  if (!r) throw new Error('Ujian tidak ditemukan.');
  if (!canSchool_(u, r['nama sekolah'])) throw new Error('Akses ditolak.');
  if (!canManageExam_(u, r)) throw new Error('Ujian ini milik guru lain (' + (s_(r['nama guru']) || ownerOf_(r)) + '). Anda tidak dapat menghapusnya.');
  examSheet_().deleteRow(r._row);
  delBig_('tbl_exam');
  return { exams: listExamsForAdmin_(u) };
}

function monKey_(u, examId, guru) { return 'mon_' + (isWildcard_(u.school) ? '*' : s_(u.school)) + '_' + (examId || 'all') + (guru ? '_g:' + (guru === 'me' ? s_(u.username) + '+' : guru) : ''); }
function clearMon_(u, examId, guru) {
  var gs = ['', 'me'];
  if (guru && guru !== 'all' && gs.indexOf(guru) < 0) gs.push(guru);
  gs.forEach(function (g) {
    delBig_(monKey_(u, '', g)); delBig_(monKey_(u, examId || '', g));
    delBig_(monKey_({ school: '*' }, '', g)); delBig_(monKey_({ school: '*' }, examId || '', g));
  });
}

function getMonitor_(req) {
  var u = auth_(req, 'admin');
  var guruF = s_(req.guru) === 'all' ? '' : s_(req.guru), keepG = guruFilter_(u, guruF);
  var key = monKey_(u, s_(req.examId), guruF);
  var cached = getBig_(key);
  if (cached) return JSON.parse(cached);
  var now = Date.now();
  var list = allSesMerged_().filter(function (s) {
    return canSchool_(u, s.school) && (!req.examId || s.examId === req.examId) && keepG(s.examId);
  }).map(function (s) {
    if (s.status === ST.LOCK) autoUnlock_(s);
    var st = s.status, note = s.note;
    if (st === ST.RUN && now > s.end + GRACE_MS) { st = ST.DONE; note = 'Waktu habis'; }
    return {
      id: s.id, school: s.school, nomor: s.nomor, nama: s.nama, kelas: s.kelas, examId: s.examId, examName: s.examName,
      violations: s.violations, status: st, last: s.last, end: s.end, note: note,
      online: st === ST.RUN && now - (s.last || 0) < ONLINE_WINDOW_MS,
      locks: s.locks || 0, unlockAt: s.unlockAt || 0
    };
  });
  list.sort(function (a, b) { return b.last - a.last; });
  var out = { serverNow: now, total: list.length, sessions: list.slice(0, 800) };
  putBig_(key, JSON.stringify(out), TTL_MON);
  return out;
}

function resetSession_(req) {
  var u = auth_(req, 'admin');
  var who = u.nama + ' (' + u.username + ')';
  var now = Date.now();
  var extra = Math.max(0, Math.min(240, parseInt(req.extraMinutes, 10) || 0));
  var reset = req.resetViolations !== false;
  var maxCache = {};

  function maxOf(s) {
    if (maxCache[s.examId] == null) {
      try { maxCache[s.examId] = examOut_(findExam_(s.examId), false).max; } catch (e) { maxCache[s.examId] = s.max || 3; }
    }
    return maxCache[s.examId];
  }
  var ownCache = {};
  function examManageable_(examId) {                   // ujian milik guru lain tidak ikut dibuka / diubah
    if (ownCache[examId] == null) {
      var r = examRows_().filter(function (x) { return s_(x['id ujian']) === s_(examId); })[0];
      ownCache[examId] = r ? canManageExam_(u, r) : true;
    }
    return ownCache[examId];
  }
  function unlockOne(s) {
    var newEnd = Math.max(s.end, now) + extra * 60000;
    if (newEnd - now < 30000) throw new Error('Waktu ujian ' + s.nama + ' sudah habis. Isi "Tambah waktu" minimal 1 menit.');
    s.status = ST.RUN; s.violations = reset ? 0 : Math.max(0, maxOf(s) - 1);
    s.last = now; s.end = newEnd; s.finishedAt = ''; s.unlockAt = 0; s.note = 'Dibuka proktor: ' + who;
    putSes_(s);
  }

  if (req.op === 'unlockAll') {
    var ok = 0, skipped = 0;
    allSesMerged_().forEach(function (x) {
      if (x.status !== ST.LOCK || !canSchool_(u, x.school)) return;
      if (req.examId && x.examId !== req.examId) return;
      if (!examManageable_(x.examId)) { skipped++; return; }
      try { unlockOne(x); ok++; } catch (e) { skipped++; }
    });
    flushSessions_(); clearMon_(u, s_(req.examId));
    return { unlocked: ok, skipped: skipped };
  }

  var s = loadSes_(s_(req.sessionId));
  if (!s) throw new Error('Sesi tidak ditemukan.');
  if (!canSchool_(u, s.school)) throw new Error('Akses ditolak.');
  if (!examManageable_(s.examId)) throw new Error('Siswa ini mengerjakan ujian milik guru lain. Anda tidak dapat mengubah statusnya.');
  if (req.op === 'unlock') {
    unlockOne(s);
  } else if (req.op === 'finish') {
    s.status = ST.DONE; s.finishedAt = nowStr_(); s.unlockAt = 0; s.note = 'Diselesaikan proktor: ' + who; putSes_(s);
  } else if (req.op === 'lock') {
    s.status = ST.LOCK; s.unlockAt = 0; s.note = 'Dikunci proktor: ' + who; putSes_(s);
  } else {
    throw new Error('Operasi tidak dikenal.');
  }
  flushSessions_(); clearMon_(u, s.examId);
  return { ok: true };
}

function getLogs_(req) {
  var u = auth_(req, 'admin');
  var lg = logSheet_();
  var last = lg.getLastRow();
  if (last < 2) return { logs: [] };
  var start = Math.max(2, last - 299);
  var vals = lg.getRange(start, 1, last - start + 1, LOG_HEAD.length).getValues();
  var keepG = guruFilter_(u, s_(req.guru));
  var logs = vals.filter(function (v) { return canSchool_(u, v[2]) && keepG(v[5]) && (!req.sessionId || s_(v[1]) === s_(req.sessionId)); })
    .map(function (v) {
      return { time: v[0] instanceof Date ? v[0].getTime() : 0, sessionId: s_(v[1]), school: s_(v[2]), nomor: s_(v[3]), nama: s_(v[4]), examId: s_(v[5]), type: s_(v[6]), detail: s_(v[7]), n: v[8] };
    }).reverse();
  return { logs: logs };
}

function deleteSession_(req) {
  var u = auth_(req, 'admin');
  var sh = sesiSheet_();
  var last = sh.getLastRow();
  if (last < 2) return { deleted: 0, skipped: 0 };

  var ownCache = {};
  function examManageable_(examId) {
    if (ownCache[examId] == null) {
      var r = examRows_().filter(function (x) { return s_(x['id ujian']) === s_(examId); })[0];
      ownCache[examId] = r ? canManageExam_(u, r) : true;
    }
    return ownCache[examId];
  }

  var vals = sh.getRange(2, 1, last - 1, SESI_HEAD.length).getValues();
  var keep = [], delIds = [], skipped = 0;

  if (req.op === 'deleteAll') {
    var keepG = guruFilter_(u, s_(req.guru));
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i], sid = s_(v[0]), sch = s_(v[1]), exId = s_(v[5]);
      var match = sid && canSchool_(u, sch) && (!req.examId || exId === req.examId) && keepG(exId);
      if (match) {
        if (examManageable_(exId)) delIds.push(sid);
        else { skipped++; keep.push(v); }
      } else if (sid) {
        keep.push(v);
      }
    }
  } else {
    var target = s_(req.sessionId);
    if (!target) throw new Error('ID sesi tidak valid.');
    var found = false;
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i], sid = s_(v[0]), sch = s_(v[1]), exId = s_(v[5]);
      if (sid === target) {
        found = true;
        if (!canSchool_(u, sch)) throw new Error('Akses ditolak.');
        if (!examManageable_(exId)) throw new Error('Sesi ini milik ujian guru lain. Anda tidak dapat menghapusnya.');
        delIds.push(sid);
      } else if (sid) {
        keep.push(v);
      }
    }
    if (!found) throw new Error('Sesi tidak ditemukan.');
  }

  if (delIds.length) {
    sh.getRange(2, 1, last - 1, SESI_HEAD.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, SESI_HEAD.length).setValues(keep);
    var excess = (last - 1) - keep.length;
    if (excess > 0) {
      try { sh.deleteRows(keep.length + 2, excess); } catch (e) {}
    }
    var cKeys = delIds.map(function (id) { return 'ses:' + id; });
    for (var k = 0; k < cKeys.length; k += 100) cache_().removeAll(cKeys.slice(k, k + 100));
    clearMon_(u, s_(req.examId), s_(req.guru));
  }
  return { deleted: delIds.length, skipped: skipped };
}

function deleteLogs_(req) {
  var u = auth_(req, 'admin');
  var sh = logSheet_();
  var last = sh.getLastRow();
  if (last < 2) return { deleted: 0, skipped: 0 };

  var ownCache = {};
  function examManageable_(examId) {
    if (ownCache[examId] == null) {
      var r = examRows_().filter(function (x) { return s_(x['id ujian']) === s_(examId); })[0];
      ownCache[examId] = r ? canManageExam_(u, r) : true;
    }
    return ownCache[examId];
  }

  var vals = sh.getRange(2, 1, last - 1, LOG_HEAD.length).getValues();
  var keep = [], deleted = 0, skipped = 0;

  if (req.op === 'deleteAll') {
    var keepG = guruFilter_(u, s_(req.guru));
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i], sid = s_(v[1]), sch = s_(v[2]), exId = s_(v[5]);
      var match = sid && canSchool_(u, sch) && keepG(exId) && (!req.sessionId || sid === s_(req.sessionId));
      if (match) {
        if (examManageable_(exId)) deleted++;
        else { skipped++; keep.push(v); }
      } else if (sid) {
        keep.push(v);
      }
    }
  } else {
    var tSid = s_(req.sessionId), tTime = Number(req.time) || 0, tN = String(req.n != null ? req.n : '');
    var removedOne = false;
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i], tm = v[0] instanceof Date ? v[0].getTime() : 0;
      if (!removedOne && s_(v[1]) === tSid && tm === tTime && String(v[8]) === tN) {
        if (!canSchool_(u, v[2])) throw new Error('Akses ditolak.');
        if (!examManageable_(v[5])) throw new Error('Log ini milik ujian guru lain. Anda tidak dapat menghapusnya.');
        removedOne = true;
        deleted++;
      } else if (s_(v[1])) {
        keep.push(v);
      }
    }
    if (!removedOne) throw new Error('Data log tidak ditemukan.');
  }

  if (deleted > 0) {
    sh.getRange(2, 1, last - 1, LOG_HEAD.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, LOG_HEAD.length).setValues(keep);
    var excess = (last - 1) - keep.length;
    if (excess > 0) {
      try { sh.deleteRows(keep.length + 2, excess); } catch (e) {}
    }
  }
  return { deleted: deleted, skipped: skipped };
}

/* ------------------- Jalankan SEKALI untuk inisialisasi ------------------- */

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var f = t.getHandlerFunction();
    if (f === 'flushSessions' || f === 'warmCache') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('flushSessions').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('warmCache').timeBased().everyMinutes(5).create();
}

function setup() {
  sesiSheet_();
  logSheet_();
  try { sheet_(SHEET_NAMES.EXAM); } catch (e) { sheet_(SHEET_NAMES.EXAM, true, EXAM_HEAD); }
  examSheet_();
  secret_();
  installTriggers();
  warmCache();
  Logger.log('Setup selesai. Pemicu flushSessions (1 menit) dan warmCache (5 menit) terpasang.');
}