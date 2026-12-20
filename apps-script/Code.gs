/**
 * ============================================================================
 * EngHub Penang — Code.gs (V1.5 Pulau Pinang)
 * Bahagian Perkhidmatan Kejuruteraan Pulau Pinang, JKN Pulau Pinang
 * ============================================================================
 */

const APP_NAME = 'EngHub Penang';
const SHEET_ID = '1huvJznuTUMhZwiOWOUyKE9krU0mZnuTw07JQcVPxB9g';

const SHEETS = {
  PEGAWAI: 'Pegawai', TUGASAN: 'Tugasan', MESYUARAT: 'Mesyuarat',
  PLANNER: 'Planner', DASHBOARD: 'Dashboard', NOTA: 'Nota',
  CUTI: 'Cuti', NOTIF: 'Notifikasi', ATASAN: 'Pengurusan', PEMANGKU: 'Pemangku'
};

const STATUS_PERGERAKAN = [
  'Belum Dikemaskini', 'Di Pejabat', 'WFH', 'Lawatan Tapak', 'Mesyuarat Luar',
  'Kursus', 'Cuti', 'Cuti Sakit', 'Off (AM)', 'Off (PM)', 'Lain-lain'
];

// Struktur BPKj JKNPP (berkuat kuasa 1 Disember 2026). Susunan di sini = susunan paparan.
const CAWANGAN = [
  { kod: 'PENT', nama: 'Pentadbiran', re: /pentadbiran|^admin/i },
  { kod: 'CKU', nama: 'Cawangan Dasar dan Perancangan Kej. Kesihatan Umum (CKU)', re: /\bcku\b|dasar\s*dan\s*peranc|kesihatan\s*umum/i },
  { kod: 'CKF', nama: 'Cawangan Kawal Selia Fasiliti (CKF)', re: /\bckf\b|\bcfk\b|kawal\s*selia|fasiliti/i },
  { kod: 'CIP', nama: 'Cawangan Implementasi Projek (CIP)', re: /\bcip\b|implementasi/i },
  { kod: 'UPP', nama: 'Unit Penyelarasan Pembangunan (UPP)', re: /\bupp\b|penyelarasan\s*pembangunan/i }
];

const ATASAN_JAWATAN = ['Pengarah Kesihatan Negeri Pulau Pinang'];
const ATASAN_SEBAB = ['Cuti', 'Kursus', 'Mesyuarat Luar', 'Luar Negara', 'Lain-lain'];
const ATASAN_ALIAS = { 'pkn': ATASAN_JAWATAN[0], 'pkn pp': ATASAN_JAWATAN[0], 'pkn pulau pinang': ATASAN_JAWATAN[0] };

// Cuti Umum Pulau Pinang (Disember 2026 – Disember 2027)
const CUTI_PP = {
  '2026-12-25': 'Hari Krismas',
  '2027-01-01': 'Tahun Baru',
  '2027-01-22': 'Thaipusam',
  '2027-02-06': 'Tahun Baru Cina',
  '2027-02-07': 'Tahun Baru Cina (Hari Kedua)',
  '2027-02-08': 'Cuti Ganti Tahun Baru Cina',
  '2027-02-24': 'Nuzul Al-Quran',
  '2027-03-10': 'Hari Raya Aidilfitri',
  '2027-03-11': 'Hari Raya Aidilfitri (Hari Kedua)',
  '2027-05-01': 'Hari Pekerja',
  '2027-05-17': 'Hari Raya Aidiladha',
  '2027-05-20': 'Hari Wesak',
  '2027-06-06': 'Awal Muharram',
  '2027-06-07': 'Hari Keputeraan YDP Agong',
  '2027-06-08': 'Cuti Ganti Awal Muharram',
  '2027-07-07': 'Hari Warisan George Town',
  '2027-07-10': 'Hari Jadi TYT Pulau Pinang',
  '2027-08-15': 'Maulidur Rasul',
  '2027-08-16': 'Cuti Ganti Maulidur Rasul',
  '2027-08-31': 'Hari Kebangsaan',
  '2027-09-16': 'Hari Malaysia',
  '2027-10-29': 'Deepavali',
  '2027-12-25': 'Hari Krismas'
};

/* ------------------------------------------------------------------ */
/* WEB APP & AUTO-SETUP                                                */
/* ------------------------------------------------------------------ */
const LAUNCHER_URL = 'https://faizsyazwan05.github.io/EngHub-Penang/';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_NAME + ' · JKN Pulau Pinang')
    .setFaviconUrl(LAUNCHER_URL + 'favicon-32.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function setupBPKJPP() {
  const ss = _ss_();
  const make = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    } else {
      _ensureHeaders_(sh, headers);
    }
    return sh;
  };

  const shPeg = make(SHEETS.PEGAWAI, ['ID', 'Nama', 'Jawatan', 'Cawangan', 'Pengkhususan', 'Gred', 'Tel', 'Email', 'Kata Laluan', 'Peranan', 'Status Pergerakan', 'Catatan Pergerakan', 'Tarikh Status']);
  const t = _table_(shPeg);
  t.rows.forEach((r, idx) => {
    const nama = String(r.nama || '').trim();
    if (!nama || nama.toLowerCase() === '(kosong)') return;
    const upd = {};
    if (!r.id) upd.id = 'PGW' + String(idx + 1).padStart(3, '0');
    if (!r.statuspergerakan) upd.statuspergerakan = 'Belum Dikemaskini';
    if (Object.keys(upd).length) _writeFields_(shPeg, r._row, upd);
  });

  make(SHEETS.TUGASAN, ['id', 'namaTask', 'assignee', 'cawangan', 'tarikhMula', 'deadline', 'status', 'keutamaan', 'dicadangOleh', 'sumber', 'dicipta']);
  make(SHEETS.MESYUARAT, ['id', 'jenis', 'aktiviti', 'tarikh', 'tarikhTamat', 'masa', 'pegawaiTerlibat', 'lokasi', 'cawangan', 'pencipta', 'rsvp', 'minitCurai']);
  make(SHEETS.PLANNER, ['id', 'namaPegawai', 'tarikhMula', 'tarikhTamat', 'masa', 'catatan', 'lokasi', 'dicipta']);
  make(SHEETS.DASHBOARD, ['Cawangan', 'Nama Sub Dashboard', 'Link']);
  make(SHEETS.NOTA, ['nama', 'teks', 'dikemaskini']);
  make(SHEETS.NOTIF, NOTIF_HEADERS);
  make(SHEETS.ATASAN, ATASAN_HEADERS);
  make(SHEETS.PEMANGKU, ['jawatan', 'nama']);
  make(SHEETS.CUTI, ['tarikh', 'keterangan']);

  isiCutiPenang();
  console.log('Setup EngHub Penang selesai.');
}

function isiCutiPenang() {
  const ss = _ss_();
  let sh = ss.getSheetByName(SHEETS.CUTI);
  if (!sh) {
    sh = ss.insertSheet(SHEETS.CUTI);
    sh.getRange(1, 1, 1, 2).setValues([['tarikh', 'keterangan']]);
    sh.setFrozenRows(1);
  }
  const sediaAda = new Set(_table_(sh).rows.map(r => _nd_(r.tarikh)).filter(Boolean));
  const baharu = Object.keys(CUTI_PP)
    .filter(d => !sediaAda.has(d))
    .map(d => [d, CUTI_PP[d]]);
  if (baharu.length) {
    sh.getRange(sh.getLastRow() + 1, 1, baharu.length, 2).setValues(baharu);
  }
  console.log('Cuti ditambah: ' + baharu.length);
}

/* ------------------------------------------------------------------ */
/* HELPER UMUM & SHEET                                                 */
/* ------------------------------------------------------------------ */
function _norm_(s) { return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ''); }
function _normCaw_(c) {
  const s = String(c || '').trim();
  if (!s || /^semua/i.test(s)) return s;
  const k = CAWANGAN.find(x => x.re.test(s));
  return k ? k.nama : s;
}
function _cawIdx_(c) { const i = CAWANGAN.findIndex(x => x.nama === c); return i < 0 ? 99 : i; }
// Hierarki gred: skim profesional (J/JUSA) dahulu, kemudian gred tertinggi.
function _gredRank_(g) {
  const m = String(g || '').toUpperCase().replace(/\s+/g, '').match(/^([A-Z]+)(\d+)/);
  if (!m) return 0;
  const sk = m[1], n = Number(m[2]);
  return (sk === 'J' || sk === 'JUSA' ? 1000 : 0) + n * 10 + (sk === 'U' ? 1 : 0);
}
function _perananRank_(p) {
  const r = String(p.peranan || '') + ' ' + String(p.jawatan || '');
  if (/ketua jurutera/i.test(r)) return 2;
  if (/ketua cawangan|ketua unit/i.test(r)) return 1;
  return 0;
}
function _susunPegawai_(a, b) {
  return _cawIdx_(a.cawangan) - _cawIdx_(b.cawangan) ||
    _perananRank_(b) - _perananRank_(a) ||
    _gredRank_(b.gred) - _gredRank_(a.gred) ||
    a.nama.localeCompare(b.nama);
}
function _isAdmin_(role) {
  const r = String(role || '').toLowerCase();
  return r.indexOf('admin') > -1 || r.indexOf('ketua jurutera') > -1;
}
function _newId_(prefix) {
  return prefix + Utilities.formatDate(new Date(), 'GMT+8', 'yyMMddHHmmss') + Math.floor(100 + Math.random() * 900);
}
function _json_(s, def) {
  try { const v = JSON.parse(s); return (v === null || v === undefined) ? def : v; } catch (e) { return def; }
}
function _nd_(s) {
  s = String(s || '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s;
}
function _fmtDate_(s) {
  const m = String(_nd_(s) || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[3] + '/' + m[2] + '/' + m[1] : String(s || '');
}
function _dateOrderError_(mula, tamat) {
  mula = _nd_(mula); tamat = _nd_(tamat);
  return (mula && tamat && tamat < mula) ? 'Tarikh tamat tidak boleh sebelum tarikh mula.' : '';
}
function _withLock_(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { return { success: false, message: 'Sistem sibuk. Sila cuba sekali lagi.' }; }
  try { return fn(); }
  catch (err) { return { success: false, message: 'Ralat: ' + err.message }; }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

function _ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function _sheet_(name) { try { return _ss_().getSheetByName(name); } catch (e) { return null; } }
function _headers_(sh) {
  const lc = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, lc).getDisplayValues()[0].map(h => String(h).trim());
}
function _ensureHeaders_(sh, wanted) {
  const hdr = _headers_(sh), have = hdr.map(_norm_);
  let changed = false;
  wanted.forEach(w => {
    if (have.indexOf(_norm_(w)) > -1) return;
    let i = hdr.findIndex(h => h === '');
    if (i === -1) { hdr.push(''); have.push(''); i = hdr.length - 1; }
    hdr[i] = w; have[i] = _norm_(w); changed = true;
  });
  if (changed) sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
}
function _table_(sh) {
  if (!sh) return { keys: [], rows: [] };
  const lr = sh.getLastRow(), lc = Math.max(sh.getLastColumn(), 1);
  if (lr < 1) return { keys: [], rows: [] };
  const vals = sh.getRange(1, 1, lr, lc).getDisplayValues();
  const keys = vals[0].map(_norm_), rows = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (r.join('').trim() === '') continue;
    const o = { _row: i + 1 };
    keys.forEach((k, j) => { if (k) o[k] = r[j]; });
    rows.push(o);
  }
  return { keys: keys, rows: rows };
}
function _rowObj_(sh, row) {
  const keys = _headers_(sh).map(_norm_);
  const v = sh.getRange(row, 1, 1, keys.length).getDisplayValues()[0];
  const o = { _row: row };
  keys.forEach((k, i) => { if (k) o[k] = v[i]; });
  return o;
}
function _idCol_(sh) { const i = _headers_(sh).map(_norm_).indexOf('id'); return i < 0 ? 1 : i + 1; }
function _findRow_(sh, id) {
  const lr = sh.getLastRow();
  if (lr < 2) return -1;
  const v = sh.getRange(1, _idCol_(sh), lr, 1).getValues();
  for (let i = 1; i < v.length; i++) { if (String(v[i][0]) === String(id)) return i + 1; }
  return -1;
}
function _writeFields_(sh, row, obj) {
  const keys = _headers_(sh).map(_norm_);
  const rng = sh.getRange(row, 1, 1, keys.length);
  const cur = rng.getValues()[0];
  keys.forEach((k, i) => { if (k && Object.prototype.hasOwnProperty.call(obj, k)) cur[i] = obj[k]; });
  rng.setValues([cur]);
}
function _appendObj_(sh, obj) {
  const keys = _headers_(sh).map(_norm_);
  sh.appendRow(keys.map(k => (k && obj[k] !== undefined && obj[k] !== null) ? obj[k] : ''));
}
function _cutiMap_() {
  const o = Object.assign({}, CUTI_PP);
  _table_(_sheet_(SHEETS.CUTI)).rows.forEach(r => {
    const d = _nd_(r.tarikh);
    if (d) o[d] = r.keterangan || r.nama || 'Cuti Umum';
  });
  return o;
}

/* ------------------------------------------------------------------ */
/* PEMETAAN REKOD                                                      */
/* ------------------------------------------------------------------ */
function _validNama_(s) {
  const n = String(s || '').trim();
  return n && n.toLowerCase() !== '(kosong)' && n.toLowerCase() !== 'kosong' ? n : '';
}
function _mapPegawai_(p) {
  return {
    id: p.id || '', nama: _validNama_(p.nama || p.name), jawatan: String(p.jawatan || '').trim(),
    gred: String(p.gred || '').trim(), cawangan: _normCaw_(p.cawangan || p.unit || 'Lain-lain'),
    tel: String(p.tel || '').trim(), pengkhususan: String(p.pengkhususan || '').trim(),
    statusPergerakan: p.statuspergerakan || p.status || 'Belum Dikemaskini',
    catatanPergerakan: p.catatanpergerakan || p.catatan || '',
    tarikhStatus: _nd_(p.tarikhstatus || ''),
    email: String(p.email || p.emel || '').trim(),
    peranan: String(p.peranan || p.jawatan || 'Pegawai').trim()
  };
}
function _mapTask_(t) {
  return {
    id: t.id || '', namaTask: t.namatask || t.namatugasan || t.tugasan || '',
    assignee: t.assignee || t.pegawai || '', cawangan: _normCaw_(t.cawangan || t.unit || ''),
    tarikhMula: _nd_(t.tarikhmula), deadline: _nd_(t.deadline || t.tarikhakhir),
    status: t.status || 'To-Do', keutamaan: t.keutamaan || 'Sederhana',
    dicadangOleh: t.dicadangoleh || t.pencipta || '', sumber: t.sumber || 'Tugasan Sendiri',
    dicipta: t.dicipta || ''
  };
}
function _mapMeeting_(m) {
  const tarikh = _nd_(m.tarikh || m.tarikhmula);
  return {
    id: m.id || '', jenis: String(m.jenis || 'Mesyuarat').trim() || 'Mesyuarat',
    aktiviti: m.aktiviti || m.program || '', tarikh: tarikh,
    tarikhTamat: _nd_(m.tarikhtamat) || tarikh, masa: m.masa || '',
    pegawaiTerlibat: m.pegawaiterlibat || m.pegawai || '', lokasi: m.lokasi || '',
    pencipta: m.pencipta || '', cawangan: _normCaw_(m.cawangan || m.unit || 'Semua Cawangan'),
    rsvp: (function () { const o = _json_(m.rsvp, {}); return (o && typeof o === 'object' && !Array.isArray(o)) ? o : {}; })(),
    minit: (function () { const a = _json_(m.minitcurai, []); return Array.isArray(a) ? a : []; })()
  };
}
function _mapPlanner_(p) {
  const mula = _nd_(p.tarikhmula);
  return {
    id: p.id || '', namaPegawai: String(p.namapegawai || '').trim(), tarikhMula: mula,
    tarikhTamat: _nd_(p.tarikhtamat) || mula, masa: p.masa || '', catatan: p.catatan || '',
    lokasi: p.lokasi || '', dicipta: p.dicipta || ''
  };
}

/* ------------------------------------------------------------------ */
/* DATA UTAMA                                                          */
/* ------------------------------------------------------------------ */
function getDashboardData(userNama) {
  const pegawai = _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).filter(p => p.nama).sort(_susunPegawai_);
  const tugasan = _table_(_sheet_(SHEETS.TUGASAN)).rows.map(_mapTask_).filter(t => t.id || t.namaTask);
  const mesyuarat = _table_(_sheet_(SHEETS.MESYUARAT)).rows.map(_mapMeeting_).filter(m => m.aktiviti);
  const planner = _table_(_sheet_(SHEETS.PLANNER)).rows.map(_mapPlanner_).filter(p => p.namaPegawai);
  const cuti = _cutiMap_();
  _statusHariIni_(pegawai, planner, mesyuarat, cuti);

  const cawSet = new Set(CAWANGAN.map(c => c.nama).filter(c => pegawai.some(p => p.cawangan === c)));
  pegawai.forEach(p => { if (p.cawangan) cawSet.add(p.cawangan); });
  const subDash = {};
  _table_(_sheet_(SHEETS.DASHBOARD)).rows.forEach(d => {
    const caw = _normCaw_(d.cawangan || d.unit || 'Umum');
    const nama = d.namasubdashboard || d.nama || '';
    let link = String(d.link || d.pautan || '').trim();
    if (!link) return;
    cawSet.add(caw);
    if (!subDash[caw]) subDash[caw] = { label: caw, dashboards: [] };
    link = link.replace(/([?&])authuser=\d+&?/, '$1').replace(/[?&]$/, '');
    if (!subDash[caw].dashboards.some(x => x.url === link)) subDash[caw].dashboards.push({ label: nama || link, url: link });
  });

  return {
    pegawai: pegawai, tugasan: tugasan, mesyuarat: mesyuarat, planner: planner,
    cawanganList: Array.from(cawSet).sort((a, b) => _cawIdx_(a) - _cawIdx_(b)), subDashboard: subDash, cuti: cuti,
    cawanganInfo: CAWANGAN.map(c => ({ kod: c.kod, nama: c.nama })),
    nota: _getNota_(userNama), notif: _getNotif_(userNama),
    pengurusan: _getAtasan_(), pemangku: _getPemangku_(),
    generatedAt: new Date().toISOString()
  };
}

/* ------------------------------------------------------------------ */
/* NOTA PERIBADI                                                       */
/* ------------------------------------------------------------------ */
function _getNota_(nama) {
  const sh = _sheet_(SHEETS.NOTA);
  if (!sh || !nama) return '';
  const r = _table_(sh).rows.find(x => (x.nama || '').trim() === nama);
  return r ? (r.teks || '') : '';
}
function saveNota(nama, teks) {
  return _withLock_(() => {
    if (!nama) return { success: false, message: 'Pengguna tidak sah.' };
    teks = String(teks || '').slice(0, 20000);
    const ss = _ss_();
    let sh = ss.getSheetByName(SHEETS.NOTA);
    if (!sh) { sh = ss.insertSheet(SHEETS.NOTA); sh.getRange(1, 1, 1, 3).setValues([['nama', 'teks', 'dikemaskini']]); sh.setFrozenRows(1); }
    const row = _table_(sh).rows.find(r => (r.nama || '').trim() === nama);
    const now = new Date().toISOString();
    if (row) _writeFields_(sh, row._row, { teks: teks, dikemaskini: now });
    else _appendObj_(sh, { nama: nama, teks: teks, dikemaskini: now });
    return { success: true };
  });
}

/* ------------------------------------------------------------------ */
/* NOTIFIKASI                                                          */
/* ------------------------------------------------------------------ */
const NOTIF_HEADERS = ['id', 'penerima', 'jenis', 'tajuk', 'mesej', 'tab', 'rujukan', 'dicipta', 'dibaca'];
function _notifSheet_() {
  const ss = _ss_();
  let sh = ss.getSheetByName(SHEETS.NOTIF);
  if (!sh) { sh = ss.insertSheet(SHEETS.NOTIF); sh.getRange(1, 1, 1, NOTIF_HEADERS.length).setValues([NOTIF_HEADERS]); sh.setFrozenRows(1); }
  return sh;
}
function _notify_(list, jenis, tajuk, mesej, tab, rujukan, exclude) {
  try {
    const names = Array.from(new Set((list || []).map(s => String(s || '').trim()).filter(n => n && n !== String(exclude || '').trim())));
    if (!names.length) return;
    const sh = _notifSheet_(), now = new Date().toISOString();
    const rows = names.map(n => ['NTF' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), n, jenis, tajuk, String(mesej || '').slice(0, 300), tab || '', rujukan || '', now, '']);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, NOTIF_HEADERS.length).setValues(rows);
  } catch (e) { console.error('Notifikasi gagal: ' + e.message); }
}
function _invitedNames_(pt) {
  pt = String(pt || '');
  if (pt === 'Semua Pegawai') return _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).map(p => p.nama).filter(Boolean);
  return pt.split(',').map(s => s.trim()).filter(Boolean);
}
function _getNotif_(nama) {
  const sh = _sheet_(SHEETS.NOTIF);
  if (!sh || !nama) return [];
  const lr = sh.getLastRow(); if (lr < 2) return [];
  const start = Math.max(2, lr - 399);
  const vals = sh.getRange(start, 1, lr - start + 1, NOTIF_HEADERS.length).getDisplayValues();
  const out = [];
  for (let i = vals.length - 1; i >= 0 && out.length < 60; i--) {
    const r = vals[i];
    if (r[1] !== nama) continue;
    out.push({ id: r[0], jenis: r[2], tajuk: r[3], mesej: r[4], tab: r[5], rujukan: r[6], dicipta: r[7], dibaca: r[8] === 'Y' });
  }
  return out;
}
function getNotifications(nama) { return { notif: _getNotif_(nama) }; }
function markNotifRead(nama, ids) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.NOTIF); if (!sh) return { success: true };
    const lr = sh.getLastRow(); if (lr < 2) return { success: true };
    const start = Math.max(2, lr - 399), n = lr - start + 1;
    const v = sh.getRange(start, 1, n, NOTIF_HEADERS.length).getValues();
    const set = ids === 'all' ? null : new Set(ids || []);
    let changed = false;
    const col = v.map(r => { if (r[1] === nama && r[8] !== 'Y' && (set === null || set.has(r[0]))) { changed = true; return ['Y']; } return [r[8]]; });
    if (changed) sh.getRange(start, 9, n, 1).setValues(col);
    return { success: true };
  });
}
function bersihNotifikasi() {
  const sh = _sheet_(SHEETS.NOTIF); if (!sh) return;
  const lr = sh.getLastRow(); if (lr < 2) return;
  const cutoff = Date.now() - 45 * 864e5, col = sh.getRange(2, 8, lr - 1, 1).getValues();
  let n = 0; while (n < col.length && new Date(col[n][0]).getTime() < cutoff) n++;
  if (n > 0) sh.deleteRows(2, n);
}

/* ------------------------------------------------------------------ */
/* PENGURUSAN ATASAN (PKN Pulau Pinang)                                */
/* ------------------------------------------------------------------ */
const ATASAN_HEADERS = ['id', 'jawatan', 'sebab', 'tarikhMula', 'tarikhTamat', 'pemangku', 'catatan', 'dicipta', 'diciptaOleh'];
function _atasanSheet_() {
  const ss = _ss_();
  let sh = ss.getSheetByName(SHEETS.ATASAN);
  if (!sh) { sh = ss.insertSheet(SHEETS.ATASAN); sh.getRange(1, 1, 1, ATASAN_HEADERS.length).setValues([ATASAN_HEADERS]); sh.setFrozenRows(1); }
  return sh;
}
function _getPemangku_() {
  const out = {}; ATASAN_JAWATAN.forEach(j => { out[j] = []; });
  const sh = _sheet_(SHEETS.PEMANGKU); if (!sh) return out;
  _table_(sh).rows.forEach(r => {
    const key = String(r.jawatan || '').trim().toLowerCase();
    const full = ATASAN_JAWATAN.find(j => j.toLowerCase() === key) || ATASAN_ALIAS[key];
    const nama = String(r.nama || '').trim();
    if (full && nama && out[full].indexOf(nama) < 0) out[full].push(nama);
  });
  return out;
}
function _mapAtasan_(a) {
  const mula = _nd_(a.tarikhmula);
  return { id: a.id || '', jawatan: a.jawatan || '', sebab: a.sebab || 'Lain-lain', tarikhMula: mula, tarikhTamat: _nd_(a.tarikhtamat) || mula, pemangku: a.pemangku || '', catatan: a.catatan || '', diciptaOleh: a.diciptaoleh || '' };
}
function _getAtasan_() {
  const sh = _sheet_(SHEETS.ATASAN); if (!sh) return [];
  const td = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd');
  return _table_(sh).rows.map(_mapAtasan_).filter(e => e.id && e.tarikhTamat >= td).sort((a, b) => a.tarikhMula.localeCompare(b.tarikhMula));
}
function _atasanSemak_(d) {
  if (!_isAdmin_(d.editorRole)) return 'Hanya admin / Ketua Jurutera boleh mengurus maklumat pengurusan atasan.';
  if (ATASAN_JAWATAN.indexOf(d.jawatan) < 0) return 'Jawatan tidak sah.';
  if (ATASAN_SEBAB.indexOf(d.sebab) < 0) return 'Sebab tidak sah.';
  if (!d.tarikhMula) return 'Tarikh mula diperlukan.';
  return _dateOrderError_(d.tarikhMula, d.tarikhTamat || d.tarikhMula) || '';
}
function _atasanRingkas_(r) {
  const tamat = r.tarikhTamat || r.tarikhMula;
  const tarikhTxt = tamat === r.tarikhMula ? _fmtDate_(r.tarikhMula) : _fmtDate_(r.tarikhMula) + ' hingga ' + _fmtDate_(tamat);
  return r.jawatan + ' · ' + r.sebab + ' · ' + tarikhTxt + (r.pemangku ? ' · Pemangku: ' + r.pemangku : '');
}
function _semuaPegawaiNama_() { return _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).map(p => p.nama).filter(Boolean); }
function _atasanEmail_(r, tindakan) {
  try {
    const emails = Array.from(new Set(_table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).map(p => p.email).filter(e => e && e.indexOf('@') > -1)));
    if (!emails.length) return;
    const tamat = r.tarikhTamat || r.tarikhMula;
    const tarikhTxt = tamat === r.tarikhMula ? _fmtDate_(r.tarikhMula) : _fmtDate_(r.tarikhMula) + ' hingga ' + _fmtDate_(tamat);
    const msg = 'Salam Sejahtera,\n\nMakluman ' + tindakan + ' pengurusan atasan:\n\nJawatan: ' + r.jawatan + '\nSebab: ' + r.sebab +
      '\nTarikh: ' + tarikhTxt + '\nPegawai Pemangku: ' + (r.pemangku || '-') +
      (r.catatan ? '\nCatatan: ' + r.catatan : '') + '\n\nMakluman ini dimasukkan melalui ' + APP_NAME + '.\n\nTerima kasih.';
    MailApp.sendEmail({ bcc: emails.join(','), subject: 'Makluman: ' + r.jawatan + ' – ' + r.sebab + ' (' + _fmtDate_(r.tarikhMula) + ')', body: msg, name: APP_NAME });
  } catch (e) { console.error('Emel pengurusan atasan gagal: ' + e.message); }
}
function addPengurusan(d) {
  return _withLock_(() => {
    const err = _atasanSemak_(d); if (err) return { success: false, message: err };
    const sh = _atasanSheet_();
    _appendObj_(sh, { id: _newId_('ATS'), jawatan: d.jawatan, sebab: d.sebab, tarikhmula: d.tarikhMula, tarikhtamat: d.tarikhTamat || d.tarikhMula, pemangku: String(d.pemangku || '').trim().slice(0, 120), catatan: String(d.catatan || '').trim().slice(0, 200), dicipta: new Date().toISOString(), diciptaoleh: d.editor || '' });
    const out = _mapAtasan_(_rowObj_(sh, sh.getLastRow()));
    _notify_(_semuaPegawaiNama_(), 'atasan', 'Pengurusan atasan: ' + out.sebab, _atasanRingkas_(out), 'tab1', out.id, d.editor);
    if (d.sendEmail) _atasanEmail_(out, 'baharu');
    return { success: true, atasan: out, message: d.sendEmail ? 'Disimpan & e-mel dihantar.' : 'Disimpan.' };
  });
}
function editPengurusan(d) {
  return _withLock_(() => {
    const err = _atasanSemak_(d); if (err) return { success: false, message: err };
    const sh = _atasanSheet_(), row = _findRow_(sh, d.id);
    if (row < 0) return { success: false, message: 'Rekod tidak dijumpai.' };
    _writeFields_(sh, row, { jawatan: d.jawatan, sebab: d.sebab, tarikhmula: d.tarikhMula, tarikhtamat: d.tarikhTamat || d.tarikhMula, pemangku: String(d.pemangku || '').trim().slice(0, 120), catatan: String(d.catatan || '').trim().slice(0, 200) });
    const out = _mapAtasan_(_rowObj_(sh, row));
    _notify_(_semuaPegawaiNama_(), 'atasan', 'Pengurusan atasan dikemas kini', _atasanRingkas_(out), 'tab1', out.id, d.editor);
    if (d.sendEmail) _atasanEmail_(out, 'kemas kini');
    return { success: true, atasan: out, message: d.sendEmail ? 'Dikemas kini & e-mel dihantar.' : 'Dikemas kini.' };
  });
}
function deletePengurusan(id, user, role) {
  return _withLock_(() => {
    if (!_isAdmin_(role)) return { success: false, message: 'Hanya admin boleh memadam.' };
    const sh = _atasanSheet_(), row = _findRow_(sh, id);
    if (row < 0) return { success: false, message: 'Rekod tidak dijumpai.' };
    const cur = _mapAtasan_(_rowObj_(sh, row));
    sh.deleteRow(row);
    _notify_(_semuaPegawaiNama_(), 'atasan', 'Pengurusan atasan dibatalkan', 'Dibatalkan: ' + _atasanRingkas_(cur), 'tab1', '', user);
    return { success: true };
  });
}

/* ------------------------------------------------------------------ */
/* TUGASAN                                                             */
/* ------------------------------------------------------------------ */
function addNewTask(d) {
  return _withLock_(() => {
    if (!d.namaTask || !d.assignee || !d.deadline) return { success: false, message: 'Lengkapkan nama tugasan dan tarikh akhir.' };
    if (_dateOrderError_(d.tarikhMula, d.deadline)) return { success: false, message: 'Deadline tidak boleh sebelum tarikh mula.' };
    const sh = _sheet_(SHEETS.TUGASAN); if (!sh) throw new Error('Sheet Tugasan tidak dijumpai. Jalankan setupBPKJPP().');
    const rec = { id: _newId_('TSK'), namatask: d.namaTask, assignee: d.assignee, cawangan: _normCaw_(d.cawangan || ''), tarikhmula: d.tarikhMula || '', deadline: d.deadline, status: 'To-Do', keutamaan: d.keutamaan || 'Sederhana', dicipta: new Date().toISOString(), dicadangoleh: d.dicadangOleh || '', sumber: d.sumber || 'Tugasan Sendiri' };
    _appendObj_(sh, rec);
    const row = sh.getLastRow();
    _notify_([rec.assignee], 'tugas_baru', 'Tugasan baharu', (rec.dicadangoleh || 'Seseorang') + ' menugaskan: ' + rec.namatask + ' (deadline ' + _fmtDate_(rec.deadline) + ')', 'tab2', rec.id, rec.dicadangoleh);
    if (d.sendEmail && String(rec.assignee).trim() !== String(rec.dicadangoleh).trim()) {
      try {
        const peg = _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).find(p => p.nama === rec.assignee);
        if (peg && peg.email && peg.email.indexOf('@') > -1) {
          MailApp.sendEmail(peg.email, 'Tugasan Baharu ' + APP_NAME + ': ' + rec.namatask,
            'Salam Sejahtera,\n\nAnda menerima tugasan baharu daripada ' + rec.dicadangoleh + ':\n\nTugasan: ' + rec.namatask + '\nSumber: ' + rec.sumber + '\nDeadline: ' + _fmtDate_(rec.deadline) + '\nKeutamaan: ' + rec.keutamaan + '\n\nSila log masuk ke ' + APP_NAME + '.\n\nTerima kasih.');
        }
      } catch (e) { console.error('Emel tugasan gagal: ' + e.message); }
    }
    return { success: true, task: _mapTask_(_rowObj_(sh, row)) };
  });
}
function _canManageTask_(cur, user, role) {
  return _isAdmin_(role) || (cur.dicadangoleh || '') === user || ((cur.assignee || '') === user && (cur.sumber || '') === 'Tugasan Sendiri');
}
function editTask(d) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.TUGASAN); if (!sh) throw new Error('Sheet Tugasan tidak dijumpai.');
    const row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Tugasan tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if (!_canManageTask_(cur, d.editor, d.editorRole)) return { success: false, message: 'Anda tidak dibenarkan mengedit tugasan ini.' };
    if (!d.namaTask || !d.deadline) return { success: false, message: 'Lengkapkan nama tugasan dan tarikh akhir.' };
    if (_dateOrderError_(d.tarikhMula, d.deadline)) return { success: false, message: 'Deadline tidak boleh sebelum tarikh mula.' };
    _writeFields_(sh, row, { namatask: d.namaTask, tarikhmula: d.tarikhMula || '', deadline: d.deadline, keutamaan: d.keutamaan || 'Sederhana', sumber: d.sumber || cur.sumber });
    _notify_([cur.assignee], 'tugas_edit', 'Tugasan dikemas kini', d.editor + ' mengemas kini: ' + d.namaTask + ' (deadline ' + _fmtDate_(d.deadline) + ')', 'tab2', d.id, d.editor);
    return { success: true, task: _mapTask_(_rowObj_(sh, row)) };
  });
}
function deleteTask(id, user, role) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.TUGASAN), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Tugasan tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if (!_canManageTask_(cur, user, role)) return { success: false, message: 'Anda tidak dibenarkan memadam tugasan ini.' };
    _notify_([cur.assignee], 'tugas_padam', 'Tugasan dipadam', user + ' memadam tugasan: ' + (cur.namatask || ''), 'tab2', '', user);
    sh.deleteRow(row);
    return { success: true };
  });
}
function updateTaskStatus(id, status, user, role) {
  return _withLock_(() => {
    if (['To-Do', 'In-Progress', 'Completed'].indexOf(status) < 0) return { success: false, message: 'Status tidak sah.' };
    const sh = _sheet_(SHEETS.TUGASAN), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Tugasan tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if (!(_isAdmin_(role) || cur.assignee === user || cur.dicadangoleh === user)) return { success: false, message: 'Tidak dibenarkan menukar status.' };
    _writeFields_(sh, row, { status: status });
    if (status !== cur.status && status !== 'To-Do') {
      _notify_([cur.dicadangoleh, cur.assignee], 'tugas_status', status === 'Completed' ? 'Tugasan siap' : 'Tugasan sedang dijalankan', user + ' menukar status "' + (cur.namatask || '') + '" kepada ' + status, 'tab2', id, user);
    }
    return { success: true };
  });
}

/* ------------------------------------------------------------------ */
/* PROGRAM (Mesyuarat, Kursus, Lawatan, Bengkel, Audit, Lain-lain)     */
/* ------------------------------------------------------------------ */
function sendMeetingEmails(jenis, aktiviti, tarikh, tarikhTamat, masa, lokasi, pegawaiTerlibat, pencipta) {
  try {
    const pList = _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_);
    let emails = pegawaiTerlibat === 'Semua Pegawai' ? pList.map(p => p.email) : pList.filter(p => String(pegawaiTerlibat || '').split(',').map(s => s.trim()).indexOf(p.nama) > -1).map(p => p.email);
    emails = Array.from(new Set(emails.filter(e => e && e.indexOf('@') > -1)));
    if (!emails.length) return;
    const jn = jenis || 'Program';
    const tTxt = (tarikhTamat && tarikhTamat !== tarikh) ? _fmtDate_(tarikh) + ' hingga ' + _fmtDate_(tarikhTamat) : _fmtDate_(tarikh);
    MailApp.sendEmail({
      bcc: emails.join(','),
      subject: 'Jemputan ' + jn + ' ' + APP_NAME + ': ' + aktiviti,
      body: 'Salam Sejahtera,\n\nAnda dijemput ke program berikut:\n\nJenis: ' + jn + '\nAktiviti: ' + aktiviti + '\nTarikh: ' + tTxt + '\nMasa: ' + (masa || '-') + '\nLokasi: ' + (lokasi || '-') + '\nOleh: ' + pencipta + '\n\nSila log masuk ke ' + APP_NAME + ' untuk membuat RSVP.\n\nTerima kasih.',
      name: APP_NAME
    });
  } catch (e) { console.error('Emel program gagal: ' + e.message); }
}
function addNewMeeting(d) {
  return _withLock_(() => {
    if (!d.aktiviti || !d.tarikh) return { success: false, message: 'Lengkapkan nama program dan tarikh mula.' };
    const err = _dateOrderError_(d.tarikh, d.tarikhTamat); if (err) return { success: false, message: err };
    const sh = _sheet_(SHEETS.MESYUARAT); if (!sh) throw new Error('Sheet Mesyuarat tidak dijumpai.');
    _ensureHeaders_(sh, ['jenis']);
    const jenis = d.jenis || 'Mesyuarat';
    _appendObj_(sh, { id: _newId_('MTG'), jenis: jenis, aktiviti: d.aktiviti, tarikh: d.tarikh, tarikhtamat: d.tarikhTamat || d.tarikh, masa: d.masa || '', pegawaiterlibat: d.pegawaiTerlibat || '', lokasi: d.lokasi || '', cawangan: _normCaw_(d.cawangan || 'Semua Cawangan'), pencipta: d.pencipta || '', rsvp: '{}', minitcurai: '[]' });
    const row = sh.getLastRow();
    _notify_(_invitedNames_(d.pegawaiTerlibat), 'mtg_baru', jenis + ' baharu', d.aktiviti + ' · ' + _fmtDate_(d.tarikh) + (d.masa ? ' · ' + d.masa : ''), 'tab4', '', d.pencipta);
    if (d.sendEmail !== false) sendMeetingEmails(jenis, d.aktiviti, d.tarikh, d.tarikhTamat || d.tarikh, d.masa, d.lokasi, d.pegawaiTerlibat, d.pencipta);
    return { success: true, meeting: _mapMeeting_(_rowObj_(sh, row)), message: d.sendEmail !== false ? 'Program ditambah & e-mel dihantar.' : 'Program ditambah.' };
  });
}
function editMeeting(d) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.MESYUARAT), row = sh ? _findRow_(sh, d.id) : -1;
    if (row < 0) return { success: false, message: 'Program tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if ((cur.pencipta || '') !== d.editor && !_isAdmin_(d.editorRole)) return { success: false, message: 'Hanya pencipta/admin boleh edit.' };
    if (!d.aktiviti || !d.tarikh) return { success: false, message: 'Lengkapkan nama program dan tarikh mula.' };
    const err = _dateOrderError_(d.tarikh, d.tarikhTamat); if (err) return { success: false, message: err };
    _ensureHeaders_(sh, ['jenis']);
    const jenis = d.jenis || cur.jenis || 'Mesyuarat';
    _writeFields_(sh, row, { jenis: jenis, aktiviti: d.aktiviti, tarikh: d.tarikh, tarikhtamat: d.tarikhTamat || d.tarikh, masa: d.masa || '', pegawaiterlibat: d.pegawaiTerlibat || '', lokasi: d.lokasi || '', cawangan: _normCaw_(d.cawangan || 'Semua Cawangan') });
    _notify_(_invitedNames_(d.pegawaiTerlibat), 'mtg_edit', jenis + ' dikemas kini', d.aktiviti + ' · ' + _fmtDate_(d.tarikh), 'tab4', d.id, d.editor);
    return { success: true, meeting: _mapMeeting_(_rowObj_(sh, row)), message: 'Program dikemaskini.' };
  });
}
function deleteMeeting(id, user, role) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.MESYUARAT), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Program tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if ((cur.pencipta || '') !== user && !_isAdmin_(role)) return { success: false, message: 'Hanya pencipta/admin boleh memadam.' };
    _notify_(_invitedNames_(cur.pegawaiterlibat), 'mtg_batal', 'Program dibatalkan', (cur.aktiviti || '') + ' telah dipadam oleh ' + user, 'tab4', '', user);
    sh.deleteRow(row);
    return { success: true };
  });
}
function updateRSVP(id, nama, status) {
  return _withLock_(() => {
    if (['Hadir', 'Tidak Hadir'].indexOf(status) < 0) return { success: false, message: 'Status tidak sah.' };
    const sh = _sheet_(SHEETS.MESYUARAT), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Program tidak dijumpai.' };
    const cur = _rowObj_(sh, row), o = _json_(cur.rsvp, {});
    o[nama] = status;
    _writeFields_(sh, row, { rsvp: JSON.stringify(o) });
    if (cur.pencipta) _notify_([cur.pencipta], 'rsvp', 'RSVP: ' + status, nama + ' (' + status + '): ' + (cur.aktiviti || ''), 'tab4', id, nama);
    return { success: true };
  });
}
function saveMinitCurai(id, nama, text) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.MESYUARAT), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Program tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    let arr = _json_(cur.minitcurai, []); if (!Array.isArray(arr)) arr = [];
    arr = arr.filter(m => m.nama !== nama);
    arr.push({ nama: nama, teks: String(text || '').slice(0, 8000), tarikh: new Date().toISOString() });
    _writeFields_(sh, row, { minitcurai: JSON.stringify(arr) });
    if (cur.pencipta) _notify_([cur.pencipta], 'minit', 'Minit curai diterima', nama + ' menghantar minit: ' + (cur.aktiviti || ''), 'tab4', id, nama);
    return { success: true };
  });
}

/* ------------------------------------------------------------------ */
/* PLANNER & PERGERAKAN HARIAN                                         */
/* ------------------------------------------------------------------ */
function addNewPlanner(p) {
  return _withLock_(() => {
    if (!p.namaPegawai || !p.tarikhMula) return { success: false, message: 'Pegawai dan tarikh mula diperlukan.' };
    if (!_isAdmin_(p.editorRole) && p.editor !== p.namaPegawai) return { success: false, message: 'Planner hanya boleh ditambah untuk diri sendiri.' };
    const tamat = p.tarikhTamat || p.tarikhMula, err = _dateOrderError_(p.tarikhMula, tamat);
    if (err) return { success: false, message: err };
    const sh = _sheet_(SHEETS.PLANNER); if (!sh) throw new Error('Sheet Planner tidak dijumpai.');
    _appendObj_(sh, { id: _newId_('PLN'), namapegawai: p.namaPegawai, tarikhmula: p.tarikhMula, tarikhtamat: tamat, masa: p.masa || '', catatan: p.catatan || '', lokasi: p.lokasi || '', dicipta: new Date().toISOString() });
    if (p.namaPegawai !== p.editor) _notify_([p.namaPegawai], 'planner', 'Planner ditambah untuk anda', p.editor + ' menambah: ' + (p.catatan || '') + ' (' + _fmtDate_(p.tarikhMula) + ')', 'tab3', '', p.editor);
    return { success: true, planner: _mapPlanner_(_rowObj_(sh, sh.getLastRow())) };
  });
}
function editPlanner(p) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.PLANNER), row = sh ? _findRow_(sh, p.id) : -1;
    if (row < 0) return { success: false, message: 'Data tidak dijumpai.' };
    const cur = _rowObj_(sh, row);
    if (!_isAdmin_(p.editorRole) && (cur.namapegawai || '').trim() !== p.editor) return { success: false, message: 'Hanya pemilik boleh mengedit.' };
    const tamat = p.tarikhTamat || p.tarikhMula, err = _dateOrderError_(p.tarikhMula, tamat);
    if (err) return { success: false, message: err };
    _writeFields_(sh, row, { namapegawai: _isAdmin_(p.editorRole) ? p.namaPegawai : cur.namapegawai, tarikhmula: p.tarikhMula, tarikhtamat: tamat, masa: p.masa || '', catatan: p.catatan || '', lokasi: p.lokasi || '' });
    return { success: true, planner: _mapPlanner_(_rowObj_(sh, row)) };
  });
}
function deletePlannerItem(id, user, role) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.PLANNER), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Data tidak dijumpai.' };
    if (!_isAdmin_(role) && (_rowObj_(sh, row).namapegawai || '').trim() !== user) return { success: false, message: 'Hanya pemilik boleh memadam.' };
    sh.deleteRow(row);
    return { success: true };
  });
}

function updateMovement(m) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.PEGAWAI); if (!sh) throw new Error('Sheet Pegawai tidak dijumpai.');
    const auto = m.status === 'AUTO';
    if (!auto && STATUS_PERGERAKAN.indexOf(m.status) < 0) return { success: false, message: 'Status tidak sah.' };
    if (!_isAdmin_(m.editorRole) && m.editor !== m.namaPegawai) return { success: false, message: 'Hanya boleh kemaskini status sendiri.' };
    _ensureHeaders_(sh, ['Status Pergerakan', 'Catatan Pergerakan', 'Tarikh Status']);
    const t = _table_(sh), raw = t.rows.find(r => _validNama_(r.nama || r.name) === String(m.namaPegawai).trim());
    if (!raw) throw new Error('Nama pegawai tidak dijumpai.');
    if (auto) {
      // Kembali kepada status automatik daripada planner.
      _writeFields_(sh, raw._row, { statuspergerakan: 'Belum Dikemaskini', catatanpergerakan: '', tarikhstatus: '' });
      const p = _mapPegawai_(_rowObj_(sh, raw._row));
      _statusHariIni_([p], _table_(_sheet_(SHEETS.PLANNER)).rows.map(_mapPlanner_), _table_(_sheet_(SHEETS.MESYUARAT)).rows.map(_mapMeeting_), _cutiMap_());
      return { success: true, status: p.statusPergerakan, catatan: p.catatanPergerakan, sumber: p.statusSumber };
    }
    _writeFields_(sh, raw._row, { statuspergerakan: m.status, catatanpergerakan: m.catatan || '', tarikhstatus: "'" + _hariIni_() });

    const isCutiOff = ['Cuti', 'Cuti Sakit', 'Off (AM)', 'Off (PM)'].indexOf(m.status) > -1;
    if (isCutiOff || m.sendToPegawai) {
      const pList = t.rows.map(_mapPegawai_).filter(p => p.nama);
      const cur = pList.find(p => p.nama === m.namaPegawai), caw = cur ? cur.cawangan : '';
      let leads = [], emails = [];

      if (isCutiOff) {
        const isRizal = String(m.namaPegawai || '').toLowerCase().indexOf('mohammad rizal') > -1;
        pList.forEach(p => {
          const nm = p.nama.toLowerCase();
          if (isRizal) {
            if (nm.indexOf('siti sarah') > -1) {
              leads.push(p.nama);
              if (p.email) emails.push(p.email);
            }
          } else {
            if (nm.indexOf('mohammad rizal') > -1 || nm.indexOf('siti sarah') > -1) {
              leads.push(p.nama);
              if (p.email) emails.push(p.email);
            }
          }
        });
        _notify_(leads, 'cuti', m.status + ': ' + m.namaPegawai, m.namaPegawai + ' (' + caw + ') – ' + m.status + (m.catatan ? ' · ' + m.catatan : ''), 'tab3', '', m.editor);
      }

      if (m.sendToPegawai && cur && cur.email) emails.push(cur.email);
      emails = Array.from(new Set(emails.filter(e => e && e.indexOf('@') > -1)));
      if (emails.length) {
        try {
          MailApp.sendEmail({
            bcc: emails.join(','),
            subject: 'Makluman Pergerakan ' + APP_NAME + ': ' + m.namaPegawai + ' - ' + m.status,
            body: 'Salam Sejahtera,\n\nMakluman status pergerakan pegawai:\n\nNama: ' + m.namaPegawai + '\nCawangan: ' + caw + '\nStatus: ' + m.status + '\nCatatan: ' + (m.catatan || '-') + '\n\nDirekodkan melalui ' + APP_NAME + '.',
            name: APP_NAME
          });
        } catch (e) { console.error('Emel pergerakan gagal: ' + e.message); }
      }
    }
    return { success: true, status: m.status, catatan: m.catatan || '', sumber: 'manual' };
  });
}

function resetPergerakanHarian() {
  const sh = _sheet_(SHEETS.PEGAWAI); if (!sh) return;
  const lr = sh.getLastRow(); if (lr < 2) return;
  const hdr = _headers_(sh).map(_norm_);
  const cS = hdr.indexOf('statuspergerakan') + 1, cC = hdr.indexOf('catatanpergerakan') + 1, cT = hdr.indexOf('tarikhstatus') + 1;
  if (cS > 0) sh.getRange(2, cS, lr - 1, 1).setValues(Array.from({ length: lr - 1 }, () => ['Belum Dikemaskini']));
  if (cC > 0) sh.getRange(2, cC, lr - 1, 1).setValues(Array.from({ length: lr - 1 }, () => ['']));
  if (cT > 0) sh.getRange(2, cT, lr - 1, 1).setValues(Array.from({ length: lr - 1 }, () => ['']));
}

/* ------------------------------------------------------------------ */
/* STATUS HARI INI AUTOMATIK (daripada Planner & Program)              */
/* ------------------------------------------------------------------ */
// Status manual (dikemaskini hari ini) sentiasa diutamakan. Jika tiada, status
// diringkaskan daripada catatan planner / program hari ini mengikut waktu (pagi / petang).
function _hariIni_() { return Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd'); }
function _jamKini_() { return Number(Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'H')); }

const STATUS_KEUTAMAAN = ['Cuti Sakit', 'Cuti', 'Kursus', 'Mesyuarat Luar', 'Lawatan Tapak', 'WFH', 'Off (AM)', 'Off (PM)', 'Lain-lain', 'Di Pejabat'];
const RE_DALAMAN = /\bvc\b|online|dalam talian|webex|teams|zoom|google meet|dalaman|\bbm\s*\d|bilik mesy\w* (jkn|bpkj)|\bjkn(pp)?\b|\bbpkj\b|pejabat|office|ofis/i;

// Tentukan waktu sesuatu segmen: 'AM', 'PM' atau '' (sepanjang hari / tidak dinyatakan).
function _waktuSegmen_(t) {
  t = String(t || '').trim().toLowerCase();
  if (/^(am|pg|pagi)\b/.test(t)) return 'AM';
  if (/^(pm|ptg|petang|tghr|tengah hari)\b/.test(t)) return 'PM';
  const m = t.match(/^(\d{1,2})(?:[:.](\d{2}))?\s*(am|pm|pg|ptg|pagi|petang|tgh|tengah hari)?/);
  if (m && (m[2] || m[3])) {
    let h = Number(m[1]);
    const ap = m[3] || '';
    if (/pm|ptg|petang/.test(ap) && h < 12) h += 12;
    if (/tgh|tengah/.test(ap) && h < 12) h += 12;
    // Masa mula petang = aktiviti petang. Masa mula pagi dianggap sepanjang hari
    // (kecuali ada segmen "pm:" berasingan).
    if (h >= 12 && h < 24) return 'PM';
  }
  return '';
}
// Pecahkan catatan planner kepada segmen (baris, "am:"/"pm:", garis putus).
function _segmen_(teks) {
  return String(teks || '')
    .replace(/[-–_.]{4,}/g, '\n')
    .replace(/\s(?=(am|pm|pg|ptg)\s*:)/gi, '\n')
    .split(/\n|\/(?=\s*(?:am|pm|pg|ptg)\b)/i)
    .map(x => x.trim()).filter(Boolean)
    .reduce((out, x) => {
      // Baris yang hanya mengandungi masa (cth. "2:45 pm") digabung dengan baris seterusnya.
      const prev = out[out.length - 1];
      if (prev && /^[\d:.\s]*(am|pm|pg|ptg|pagi|petang)?\s*:?$/i.test(prev)) out[out.length - 1] = prev + ' ' + x;
      else out.push(x);
      return out;
    }, []);
}
// Klasifikasi satu segmen teks kepada status + catatan ringkas.
function _klasifikasi_(teks, lokasi, waktu) {
  const t = String(teks || '') + ' ' + String(lokasi || '');
  const st = (status, ringkas) => ({ status: status, ringkas: ringkas });
  if (/\bmc\b|cuti\s*sakit|\bhospitali[sz]/i.test(t)) return st('Cuti Sakit', 'Cuti sakit');
  if (/\bcuti\b|\bcr\b|\bel\b|annual leave|\bleave\b/i.test(t)) return st('Cuti', 'Bercuti');
  if (/time\s*off|\boff\b|timeoff/i.test(t)) return st(waktu === 'PM' ? 'Off (PM)' : 'Off (AM)', 'Time off');
  if (/\bhbh\b|hari bekerja hibrid/i.test(t)) return st('WFH', 'Hari Bekerja Hibrid (HBH)');
  if (/\bbdr\b|\bwfh\b|bekerja dari rumah/i.test(t)) return st('WFH', 'Bekerja dari rumah');
  if (/kursus|bengkel|latihan|seminar|konvensyen|persidangan|peperiksaan|sesi amali|workshop|training|\bttt\b|kolokium/i.test(t)) return st('Kursus', RE_DALAMAN.test(t) ? 'Kursus / bengkel (dalaman)' : 'Kursus / bengkel di luar');
  if (/bergerak ke|outstation|lawatan|site visit|\btapak\b|t\s*&\s*c|verifikasi|pemeriksaan|\baudit\b|penilaian|inspection|semakan\s+(pembaikan|defect|letrik|elektrik)|semak letrik|defect|serah tugas|lapor diri/i.test(t)) return st('Lawatan Tapak', 'Lawatan / tugasan luar');
  if (/mesy|meeting|perbincangan|discussion|taklimat|briefing|\bbrief\b|libat urus|perasmian|\bvc\b|webinar|\bslu\b|majlis/i.test(t)) {
    return RE_DALAMAN.test(t) ? st('Di Pejabat', /\bvc\b|online|dalam talian|webex|teams|zoom|meet/i.test(t) ? 'Mesyuarat dalam talian' : 'Mesyuarat dalaman') : st('Mesyuarat Luar', 'Mesyuarat di luar kawasan');
  }
  if (/^\s*(office|pejabat|ofis|di pejabat)\s*$/i.test(String(teks || '')) || /\b(office|pejabat|ofis)\b/i.test(t)) return st('Di Pejabat', '');
  const ringkas = String(teks || '').replace(/^\s*(am|pm|pg|ptg|pagi|petang)\s*:\s*/i, '').replace(/^\s*\d{1,2}([:.]\d{2})?\s*(am|pm|pg|ptg)?\s*:?\s*/i, '').replace(/\s+/g, ' ').trim();
  return st('Lain-lain', ringkas.length > 60 ? ringkas.slice(0, 57) + '...' : ringkas);
}
// Pilih satu keputusan daripada beberapa calon (ikut waktu sekarang & keutamaan status).
function _pilihStatus_(calon, waktuKini) {
  if (!calon.length) return null;
  const ikutWaktu = calon.filter(c => c.waktu === waktuKini);
  const umum = calon.filter(c => !c.waktu);
  let pool = ikutWaktu.length ? ikutWaktu : umum;
  if (!pool.length) {
    // Semua aktiviti pada waktu lain: pegawai di pejabat sekarang, beri makluman aktiviti kemudian.
    const lain = calon.slice().sort((a, b) => STATUS_KEUTAMAAN.indexOf(a.status) - STATUS_KEUTAMAAN.indexOf(b.status))[0];
    return { status: 'Di Pejabat', catatan: (waktuKini === 'AM' ? 'Petang: ' : 'Pagi: ') + (lain.ringkas || lain.status) };
  }
  pool = pool.slice().sort((a, b) => STATUS_KEUTAMAAN.indexOf(a.status) - STATUS_KEUTAMAAN.indexOf(b.status));
  const c = pool[0];
  const bahagian = [c.ringkas];
  if (c.masa && !/satu hari/i.test(c.masa)) bahagian.push(c.masa);
  const lainWaktu = calon.filter(x => x.waktu && x.waktu !== waktuKini && x.status !== c.status)[0];
  if (lainWaktu && waktuKini === 'AM') bahagian.push('Petang: ' + (lainWaktu.ringkas || lainWaktu.status));
  return { status: c.status, catatan: bahagian.filter(Boolean).join(' · ') };
}
// Kira status hari ini bagi setiap pegawai. Mengubah objek pegawai secara langsung.
function _statusHariIni_(pegawai, planner, mesyuarat, cuti) {
  const td = _hariIni_(), jam = _jamKini_(), waktuKini = jam < 13 ? 'AM' : 'PM';
  const dow = Number(Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'u')); // 1 = Isnin ... 7 = Ahad
  pegawai.forEach(p => {
    const manual = p.statusPergerakan && p.statusPergerakan !== 'Belum Dikemaskini' && p.tarikhStatus === td;
    if (manual) { p.statusSumber = 'manual'; return; }

    const calon = [];
    planner.filter(x => x.namaPegawai === p.nama && x.tarikhMula <= td && x.tarikhTamat >= td).forEach(x => {
      const segs = _segmen_(x.catatan);
      const masaWaktu = x.masa && !/satu hari/i.test(x.masa) ? _waktuSegmen_(x.masa) : '';
      (segs.length ? segs : ['']).forEach(sg => {
        const w = _waktuSegmen_(sg) || masaWaktu;
        const k = _klasifikasi_(sg, x.lokasi, w);
        calon.push({ status: k.status, ringkas: k.ringkas, waktu: w, masa: segs.length > 1 ? '' : x.masa, sumber: 'planner' });
      });
    });
    mesyuarat.filter(m => m.tarikh <= td && (m.tarikhTamat || m.tarikh) >= td &&
      (m.pegawaiTerlibat === 'Semua Pegawai' || String(m.pegawaiTerlibat).split(',').map(s => s.trim()).indexOf(p.nama) > -1) &&
      (m.rsvp || {})[p.nama] !== 'Tidak Hadir').forEach(m => {
      const j = String(m.jenis || 'Mesyuarat');
      const w = _waktuSegmen_(m.masa);
      let k;
      if (/kursus|bengkel/i.test(j)) k = { status: 'Kursus', ringkas: RE_DALAMAN.test(m.lokasi) ? 'Kursus / bengkel (dalaman)' : 'Kursus / bengkel di luar' };
      else if (/lawatan|audit/i.test(j)) k = { status: 'Lawatan Tapak', ringkas: 'Lawatan / tugasan luar' };
      else if (/mesyuarat/i.test(j)) k = RE_DALAMAN.test(m.lokasi + ' ' + m.aktiviti) ? { status: 'Di Pejabat', ringkas: 'Mesyuarat dalaman' } : { status: 'Mesyuarat Luar', ringkas: 'Mesyuarat di luar kawasan' };
      else k = _klasifikasi_(m.aktiviti, m.lokasi, w);
      calon.push({ status: k.status, ringkas: k.ringkas, waktu: w, masa: m.masa, sumber: 'program' });
    });

    const pilih = _pilihStatus_(calon, waktuKini);
    if (pilih) {
      p.statusPergerakan = pilih.status; p.catatanPergerakan = pilih.catatan; p.statusSumber = 'planner';
    } else if (cuti[td]) {
      p.statusPergerakan = 'Cuti Umum'; p.catatanPergerakan = cuti[td]; p.statusSumber = 'auto';
    } else if (dow >= 6) {
      p.statusPergerakan = 'Hujung Minggu'; p.catatanPergerakan = ''; p.statusSumber = 'auto';
    } else {
      p.statusPergerakan = 'Di Pejabat'; p.catatanPergerakan = 'Tiada catatan planner'; p.statusSumber = 'auto';
    }
  });
  return pegawai;
}

/* ------------------------------------------------------------------ */
/* E-MEL RINGKASAN PAGI & TRIGGER                                      */
/* ------------------------------------------------------------------ */
const TZ_MY = 'Asia/Kuala_Lumpur';
const HARI_MS = ['Ahad', 'Isnin', 'Selasa', 'Rabu', 'Khamis', 'Jumaat', 'Sabtu'];
const BULAN_MS = ['Januari', 'Februari', 'Mac', 'April', 'Mei', 'Jun', 'Julai', 'Ogos', 'September', 'Oktober', 'November', 'Disember'];

function kirimRingkasanPagi(onlyEmail) {
  const test = typeof onlyEmail === 'string' && onlyEmail.indexOf('@') > -1;
  if (!test && PropertiesService.getScriptProperties().getProperty('RINGKASAN_PAGI') === 'off') return 0;
  const now = new Date(), td = Utilities.formatDate(now, TZ_MY, 'yyyy-MM-dd');
  if (!test && (Number(Utilities.formatDate(now, TZ_MY, 'u')) >= 6 || _cutiMap_()[td])) return 0;

  const tugasan = _table_(_sheet_(SHEETS.TUGASAN)).rows.map(_mapTask_);
  const mesyuarat = _table_(_sheet_(SHEETS.MESYUARAT)).rows.map(_mapMeeting_);
  const planner = _table_(_sheet_(SHEETS.PLANNER)).rows.map(_mapPlanner_);
  const atasan = _getAtasan_();
  let url = ''; try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  const tajukHari = HARI_MS[Number(Utilities.formatDate(now, TZ_MY, 'u')) % 7] + ', ' + Utilities.formatDate(now, TZ_MY, 'dd/MM/yyyy');
  let sent = 0;

  _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).filter(p => p.nama && p.email && p.email.indexOf('@') > -1).forEach(p => {
    if (test && p.email.toLowerCase() !== onlyEmail.toLowerCase()) return;
    const secs = [];
    const add = (t, l) => { if (l.length) secs.push({ t: t, l: l }); };
    add('Pengurusan Atasan Hari Ini', atasan.filter(e => e.tarikhMula <= td && e.tarikhTamat >= td).map(e => e.jawatan + ' · ' + e.sebab + (e.pemangku ? ' (Pemangku: ' + e.pemangku + ')' : '')));
    add('Tugasan Lewat / Hari Ini', tugasan.filter(t => t.assignee === p.nama && t.status !== 'Completed' && t.deadline && t.deadline <= td).map(t => t.namaTask + ' (' + _fmtDate_(t.deadline) + ')'));
    add('Program Hari Ini', mesyuarat.filter(m => m.tarikh <= td && m.tarikhTamat >= td && (m.pegawaiTerlibat === 'Semua Pegawai' || m.pegawaiTerlibat.indexOf(p.nama) > -1) && m.rsvp[p.nama] !== 'Tidak Hadir').map(m => '[' + (m.jenis || 'Mesyuarat') + '] ' + m.aktiviti + (m.masa ? ' · ' + m.masa : '')));
    add('Planner Hari Ini', planner.filter(x => x.namaPegawai === p.nama && x.tarikhMula <= td && x.tarikhTamat >= td).map(x => x.catatan + (x.masa ? ' · ' + x.masa : '')));
    if (!secs.length) return;
    const body = 'Salam ' + p.nama + ',\n\nRingkasan ' + APP_NAME + ' (' + tajukHari + '):\n\n' + secs.map(s => s.t.toUpperCase() + '\n' + s.l.map(x => ' - ' + x).join('\n')).join('\n\n') + (url ? '\n\nBuka Portal: ' + url : '');
    try { MailApp.sendEmail({ to: p.email, subject: APP_NAME + ': Ringkasan ' + tajukHari, body: body, name: APP_NAME }); sent++; } catch (e) {}
  });
  return sent;
}

function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['resetPergerakanHarian', 'bersihNotifikasi', 'kirimRingkasanPagi'].indexOf(t.getHandlerFunction()) > -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('resetPergerakanHarian').timeBased().everyDays(1).atHour(3).create();
  ScriptApp.newTrigger('bersihNotifikasi').timeBased().everyDays(1).atHour(4).create();
  ScriptApp.newTrigger('kirimRingkasanPagi').timeBased().everyDays(1).atHour(8).create();
}

/* ------------------------------------------------------------------ */
/* LOG MASUK (seperti SEMAK): akaun Google MOH, atau e-mel + kata laluan */
/* ------------------------------------------------------------------ */
// Kata laluan disimpan sebagai hash bergaram dalam lajur "Kata Laluan":  h1$<garam>$<hash>
// Kata laluan lalai lama (123456) masih diterima buat sementara, tetapi pengguna diminta
// menukarnya sebaik log masuk. Pentadbir juga boleh jana kata laluan sementara.
const PW_LALAI_LAMA = '123456';
const PW_ROUNDS = 400, CUBAAN_MAKS = 5, KUNCI_MINIT = 15, SESI_HARI = 30;

function _hashPw_(pass, salt) {
  let v = salt + '|' + pass;
  for (let i = 0; i < PW_ROUNDS; i++) {
    v = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, v + salt, Utilities.Charset.UTF_8));
  }
  return v;
}
function _simpanPw_(pass) { const salt = Utilities.getUuid(); return 'h1$' + salt + '$' + _hashPw_(String(pass), salt); }
function _semakPw_(stored, pass) {
  stored = String(stored || ''); pass = String(pass || '');
  if (!stored || !pass) return false;
  if (stored.indexOf('h1$') === 0) { const b = stored.split('$'); return _hashPw_(pass, b[1]) === b[2]; }
  return stored === pass; // kata laluan lama dalam teks biasa
}
function _tempPw_() {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghjkmnpqrstuvwxyz23456789';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
  let out = ''; for (let i = 0; i < 10; i++) out += chars.charAt((bytes[i] + 128) % chars.length);
  return out;
}
function _cariPegawaiEmel_(emel) {
  emel = String(emel || '').toLowerCase().trim(); if (!emel) return null;
  const sh = _sheet_(SHEETS.PEGAWAI); if (!sh) return null;
  return _table_(sh).rows.find(p => String(p.email || p.emel || '').toLowerCase().trim() === emel) || null;
}
function _userObj_(f, emel) {
  return {
    id: f.id || emel, nama: _validNama_(f.nama || f.name), email: emel,
    peranan: f.peranan || f.jawatan || 'Pegawai',
    jawatan: f.jawatan || '', cawangan: _normCaw_(f.cawangan || f.unit || ''),
    adaKataLaluan: !!String(f.katalaluan || ''),
    mestiTukar: String(f.katalaluan || '') === PW_LALAI_LAMA
  };
}
const _isAdminPeranan_ = r => /admin|ketua jurutera/i.test(String(r || ''));

// Sesi ringkas: token rawak disimpan dalam Script Properties (luput selepas SESI_HARI).
function _keluarkanToken_(emel) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const props = PropertiesService.getScriptProperties(), now = Date.now();
  const all = props.getProperties();
  Object.keys(all).forEach(k => { if (k.indexOf('s_') === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); } } });
  props.setProperty('s_' + token, JSON.stringify({ emel: emel, exp: now + SESI_HARI * 86400000 }));
  return token;
}
function _sesi_(token) {
  if (!token) return null;
  const props = PropertiesService.getScriptProperties(), raw = props.getProperty('s_' + token);
  if (!raw) return null;
  const s = JSON.parse(raw);
  if (s.exp < Date.now()) { props.deleteProperty('s_' + token); return null; }
  const f = _cariPegawaiEmel_(s.emel);
  return f && _validNama_(f.nama || f.name) ? { f: f, emel: s.emel } : null;
}

// Log masuk dengan akaun Google MOH (Session.getActiveUser).
function loginGoogle() {
  let emel = '';
  try { emel = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (e) {}
  if (!emel) return { success: false, kod: 'TIADA_AKAUN', message: 'Akaun Google MOH anda tidak dapat dikenal pasti. Log masuk dengan e-mel dan kata laluan, atau buka EngHub dalam pelayar yang log masuk dengan akaun @moh.gov.my.' };
  const f = _cariPegawaiEmel_(emel);
  if (!f || !_validNama_(f.nama || f.name)) return { success: false, kod: 'TIDAK_BERDAFTAR', message: 'Akaun ' + emel + ' belum didaftarkan dalam EngHub Penang. Hubungi pentadbir sistem.' };
  return { success: true, token: _keluarkanToken_(emel), user: _userObj_(f, emel) };
}

// Log masuk dengan e-mel + kata laluan.
function loginUser(userId, password) {
  const emel = String(userId || '').toLowerCase().trim();
  const cache = CacheService.getScriptCache(), kunci = 'gagal_' + emel, gagal = +(cache.get(kunci) || 0);
  if (gagal >= CUBAAN_MAKS) return { success: false, message: 'Terlalu banyak cubaan gagal. Cuba lagi selepas ' + KUNCI_MINIT + ' minit, atau log masuk dengan akaun Google MOH.' };
  const f = _cariPegawaiEmel_(emel);
  if (!f || !_validNama_(f.nama || f.name) || !_semakPw_(f.katalaluan, password)) {
    Utilities.sleep(500); cache.put(kunci, String(gagal + 1), KUNCI_MINIT * 60);
    return { success: false, message: 'E-mel atau kata laluan tidak sah. Jika anda belum ada kata laluan, guna akaun Google MOH atau minta pentadbir jana kata laluan sementara.' };
  }
  cache.remove(kunci);
  if (!/^h1\$/.test(String(f.katalaluan)) && String(f.katalaluan) !== PW_LALAI_LAMA) _writeFields_(_sheet_(SHEETS.PEGAWAI), f._row, { katalaluan: _simpanPw_(password) });
  return { success: true, token: _keluarkanToken_(emel), user: _userObj_(f, emel) };
}

// Sambung sesi tersimpan (token dalam pelayar).
function sambungSesi(token) {
  const s = _sesi_(token);
  return s ? { success: true, user: _userObj_(s.f, s.emel) } : { success: false, message: 'Sesi tamat.' };
}
function logoutSesi(token) { if (token) PropertiesService.getScriptProperties().deleteProperty('s_' + token); return { success: true }; }

// Tukar / tetapkan kata laluan sendiri.
function changePassword(token, oldPw, newPw) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!newPw || String(newPw).length < 8) return { success: false, message: 'Kata laluan baharu mesti sekurang-kurangnya 8 aksara.' };
    if (String(newPw) === PW_LALAI_LAMA || String(newPw) === String(oldPw)) return { success: false, message: 'Sila pilih kata laluan baharu yang berbeza.' };
    const ada = _userObj_(s.f, s.emel).adaKataLaluan;
    if (ada && !_semakPw_(s.f.katalaluan, oldPw)) return { success: false, message: 'Kata laluan semasa tidak tepat.' };
    _writeFields_(_sheet_(SHEETS.PEGAWAI), s.f._row, { katalaluan: _simpanPw_(newPw) });
    return { success: true, message: 'Kata laluan berjaya disimpan.' };
  });
}

// Pentadbir: jana kata laluan sementara untuk seorang pegawai (dipaparkan sekali sahaja).
function janaKataLaluan(token, namaPegawai) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_isAdminPeranan_(s.f.peranan)) return { success: false, message: 'Hanya pentadbir boleh menjana kata laluan.' };
    const sh = _sheet_(SHEETS.PEGAWAI);
    const f = _table_(sh).rows.find(p => _validNama_(p.nama || p.name) === namaPegawai);
    if (!f) return { success: false, message: 'Pegawai tidak dijumpai.' };
    const emel = String(f.email || f.emel || '').trim();
    if (!emel) return { success: false, message: 'Pegawai ini belum ada e-mel dalam Sheet Pegawai. Masukkan e-mel dahulu.' };
    const temp = _tempPw_();
    _writeFields_(sh, f._row, { katalaluan: _simpanPw_(temp) });
    return { success: true, emel: emel, kataLaluan: temp, message: 'Kata laluan sementara dijana.' };
  });
}
