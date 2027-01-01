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

function doGet(e) {
  // Pautan e-mel pengesahan memo keluar pejabat: ?sah=<ID memo>
  if (e && e.parameter && e.parameter.sah) return _halamanSah_(String(e.parameter.sah));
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
  make(SHEETS.MESYUARAT, ['id', 'jenis', 'aktiviti', 'tarikh', 'tarikhTamat', 'masa', 'pegawaiTerlibat', 'lokasi', 'cawangan', 'pencipta', 'rsvp', 'minitCurai', 'surat']);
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
// Dalam gred yang sama: pegawai tetap dahulu, kemudian kontrak/MySTEP/Protégé.
const _kontrakRank_ = p => /mystep|prot[eé]g[eé]|contract|kontrak/i.test(String(p.jawatan || '')) ? 1 : 0;
// Susunan kekananan (pilihan, ditetapkan admin): nombor kecil di atas dalam gred yang sama.
const _kanan_ = p => { const n = parseInt(p.kekananan, 10); return isNaN(n) ? 999 : n; };
function _susunPegawai_(a, b) {
  return _cawIdx_(a.cawangan) - _cawIdx_(b.cawangan) ||
    _perananRank_(b) - _perananRank_(a) ||
    _gredRank_(b.gred) - _gredRank_(a.gred) ||
    _kontrakRank_(a) - _kontrakRank_(b) ||
    _kanan_(a) - _kanan_(b) ||
    a.nama.localeCompare(b.nama);
}
function _isAdmin_(role) {
  const r = String(role || '').toLowerCase();
  return r.indexOf('admin') > -1; // Hanya peranan Admin (Faiz); Ketua Jurutera bukan pentadbir sistem
}
/* Akses tambahan: diberi oleh admin kepada pegawai tertentu, berasingan daripada peranan/jawatan.
   Disimpan dalam lajur 'Akses' helaian Pegawai (kunci dipisah koma). Admin sentiasa ada semua akses. */
const AKSES_LIST = [
  { k: 'pautan', label: 'Urus semua pautan dashboard', d: 'Tambah, ubah dan padam pautan untuk semua cawangan dan Umum (pegawai biasa hanya cawangan sendiri).' },
  { k: 'kewangan', label: 'Urus folder Kewangan', d: 'Tambah dan ubah pautan folder dalam tab Kewangan.' },
  { k: 'borang', label: 'Urus folder Borang & Templat', d: 'Tambah dan ubah pautan folder dalam tab Borang & Templat.' },
  { k: 'suratMasuk', label: 'Daftar & agih Surat Masuk', d: 'Daftar, agih dan padam surat masuk; lihat semua surat masuk dan keluar.' },
  { k: 'gantiKJ', label: 'Tetapkan pengganti KJ', d: 'Tetapkan, ubah dan batalkan penggantian tugas Ketua Jurutera.' },
  { k: 'tetapanSurat', label: 'Tetapan surat', d: 'Ubah kepala surat dan logo, dan muat naik tandatangan/cop bagi pihak pegawai lain.' },
  { k: 'direktori', label: 'Urus gambar direktori', d: 'Muat naik dan buang gambar pegawai lain dalam Direktori.' }
];
const AKSES_KUNCI = AKSES_LIST.map(a => a.k);
function _aksesPegawai_(f) {
  if (!f) return [];
  if (_isAdmin_(f.peranan)) return AKSES_KUNCI.slice();
  return String(f.akses || '').split(/[,;]/).map(x => x.trim()).filter(x => AKSES_KUNCI.indexOf(x) > -1);
}
const _ada_ = (f, k) => _aksesPegawai_(f).indexOf(k) > -1;
// Sekali sahaja: wujudkan lajur Akses dan kekalkan hak sedia ada (unit Pentadbiran & Ketua Jurutera).
function _aksesMigrasi_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('aksesV1')) return;
  const sh = _sheet_(SHEETS.PEGAWAI); if (!sh) return;
  _ensureHeaders_(sh, ['Akses']);
  const t = _table_(sh), col = t.keys.indexOf('akses') + 1;
  if (col > 0) t.rows.forEach(p => {
    if (String(p.akses || '').trim()) return;
    const k = [];
    if (/pentadbiran/i.test(_normCaw_(p.cawangan || p.unit || ''))) k.push('pautan', 'kewangan', 'borang', 'suratMasuk', 'gantiKJ');
    else if (/ketua jurutera/i.test(String(p.peranan || ''))) k.push('gantiKJ');
    if (k.length) sh.getRange(p._row, col).setValue(k.join(','));
  });
  props.setProperty('aksesV1', '1');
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
    kekananan: String(p.kekananan || '').trim(),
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
    minit: (function () { const a = _json_(m.minitcurai, []); return Array.isArray(a) ? a : []; })(),
    surat: _suratProgram_(m)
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
  let pautan = [];
  try { pautan = _senaraiPautan_(); } catch (e) { console.error('Pautan: ' + e.message); }

  return {
    pegawai: pegawai, tugasan: tugasan, mesyuarat: mesyuarat, planner: planner,
    cawanganList: Array.from(cawSet).sort((a, b) => _cawIdx_(a) - _cawIdx_(b)), pautan: pautan, jenisPautan: _pilihan_().jenisPautan, pilihan: _pilihan_(), jenisFolder: JENIS_FOLDER, cawUmum: CAW_UMUM, cuti: cuti,
    cawanganInfo: CAWANGAN.map(c => ({ kod: c.kod, nama: c.nama })),
    nota: _getNota_(userNama), notif: _getNotif_(userNama),
    pengurusan: _getAtasan_(), pemangku: _getPemangku_(), gantiKJ: (function () { try { return _senaraiGantiKJ_(); } catch (e) { return []; } })(),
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
    if (r[1] !== nama || r[8] === 'X') continue; // X = dibuang oleh pengguna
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
    const col = v.map(r => { if (r[1] === nama && !r[8] && (set === null || set.has(r[0]))) { changed = true; return ['Y']; } return [r[8]]; });
    if (changed) sh.getRange(start, 9, n, 1).setValues(col);
    return { success: true };
  });
}
// Buang (pangkah) notifikasi daripada senarai pengguna: ids = senarai id atau 'all'.
function buangNotif(nama, ids) {
  return _withLock_(() => {
    const sh = _sheet_(SHEETS.NOTIF); if (!sh) return { success: true };
    const lr = sh.getLastRow(); if (lr < 2) return { success: true };
    const start = Math.max(2, lr - 399), n = lr - start + 1;
    const v = sh.getRange(start, 1, n, NOTIF_HEADERS.length).getValues();
    const set = ids === 'all' ? null : new Set(ids || []);
    let changed = false;
    const col = v.map(r => { if (r[1] === nama && r[8] !== 'X' && (set === null || set.has(r[0]))) { changed = true; return ['X']; } return [r[8]]; });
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
  if (!d.sebab || (!_pilihanSah_('sebabKetiadaan', d.sebab) && !d.id)) return 'Sebab tidak sah.';
  if (!d.tarikhMula) return 'Tarikh mula diperlukan.';
  return _dateOrderError_(d.tarikhMula, d.tarikhTamat || d.tarikhMula) || '';
}
function _atasanRingkas_(r) {
  const tamat = r.tarikhTamat || r.tarikhMula;
  const tarikhTxt = tamat === r.tarikhMula ? _fmtDate_(r.tarikhMula) : _fmtDate_(r.tarikhMula) + ' hingga ' + _fmtDate_(tamat);
  return r.jawatan + ' · ' + r.sebab + ' · ' + tarikhTxt + (r.pemangku ? ' · Pemangku: ' + r.pemangku : '');
}
function _semuaPegawaiNama_() { return _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).map(p => p.nama).filter(Boolean); }
function _atasanEmail_(r, tindakan, dari) {
  try {
    const emails = Array.from(new Set(_table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_).map(p => p.email).filter(e => e && e.indexOf('@') > -1)));
    if (!emails.length) return;
    const tamat = r.tarikhTamat || r.tarikhMula;
    const tarikhTxt = tamat === r.tarikhMula ? _fmtDate_(r.tarikhMula) : _fmtDate_(r.tarikhMula) + ' hingga ' + _fmtDate_(tamat);
    const msg = 'Salam Sejahtera,\n\nMakluman ' + tindakan + ' pengurusan atasan:\n\nJawatan: ' + r.jawatan + '\nSebab: ' + r.sebab +
      '\nTarikh: ' + tarikhTxt + '\nPegawai Pemangku: ' + (r.pemangku || '-') +
      (r.catatan ? '\nCatatan: ' + r.catatan : '') + '\n\nMakluman ini dimasukkan melalui ' + APP_NAME + '.\n\nTerima kasih.';
    _mel_({ bcc: emails.join(','), subject: 'Makluman: ' + r.jawatan + ' – ' + r.sebab + ' (' + _fmtDate_(r.tarikhMula) + ')', body: msg }, dari);
  } catch (e) { console.error('Emel pengurusan atasan gagal: ' + e.message); }
}
function addPengurusan(d) {
  return _withLock_(() => {
    const err = _atasanSemak_(d); if (err) return { success: false, message: err };
    const sh = _atasanSheet_();
    _appendObj_(sh, { id: _newId_('ATS'), jawatan: d.jawatan, sebab: d.sebab, tarikhmula: d.tarikhMula, tarikhtamat: d.tarikhTamat || d.tarikhMula, pemangku: String(d.pemangku || '').trim().slice(0, 120), catatan: String(d.catatan || '').trim().slice(0, 200), dicipta: new Date().toISOString(), diciptaoleh: d.editor || '' });
    const out = _mapAtasan_(_rowObj_(sh, sh.getLastRow()));
    _notify_(_semuaPegawaiNama_(), 'atasan', 'Pengurusan atasan: ' + out.sebab, _atasanRingkas_(out), 'tab1', out.id, d.editor);
    if (d.sendEmail) _atasanEmail_(out, 'baharu', d.editor);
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
    if (d.sendEmail) _atasanEmail_(out, 'kemas kini', d.editor);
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
          _mel_({ to: peg.email, subject: 'Tugasan Baharu ' + APP_NAME + ': ' + rec.namatask,
            body: 'Salam Sejahtera,\n\nAnda menerima tugasan baharu daripada ' + rec.dicadangoleh + ':\n\nTugasan: ' + rec.namatask + '\nSumber: ' + rec.sumber + '\nDeadline: ' + _fmtDate_(rec.deadline) + '\nKeutamaan: ' + rec.keutamaan + '\n\nSila log masuk ke ' + APP_NAME + '.\n\nTerima kasih.' }, rec.dicadangoleh);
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
// E-mel program kepada senarai pegawai. ubah: null = jemputan, atau senarai perubahan [{label, lama, baru}] untuk makluman kemas kini.
// Pulangkan bilangan penerima (0 jika tiada alamat e-mel atau gagal).
function _emelProgram_(m, namaList, oleh, ubah, adaSurat) {
  try {
    const pList = _table_(_sheet_(SHEETS.PEGAWAI)).rows.map(_mapPegawai_);
    const emails = Array.from(new Set(pList.filter(p => namaList.indexOf(p.nama) > -1).map(p => p.email).filter(e => e && e.indexOf('@') > -1)));
    if (!emails.length) return 0;
    const jn = m.jenis || 'Program', kemas = !!(ubah && ubah.length);
    // Tarikh, masa atau tempat berubah: e-mel bertajuk "RALAT: Perubahan tarikh/masa/tempat" (hanya yang berubah disebut).
    const utama = kemas ? ubah.filter(u => ['Tarikh', 'Masa', 'Tempat'].indexOf(u.label) > -1).map(u => u.label.toLowerCase()) : [];
    const ralat = utama.length ? 'RALAT: Perubahan ' + utama.join('/') : '';
    _mel_({
      bcc: emails.join(','),
      subject: ralat ? ralat + ' - ' + m.aktiviti : (kemas ? 'Kemas kini ' : 'Jemputan ') + jn + ' ' + APP_NAME + ': ' + m.aktiviti,
      body: 'Salam Sejahtera,\n\n' + (ralat ? ralat + '\n\n' : '') + (kemas ? 'Maklumat program berikut telah dikemas kini:\n\n' + ubah.map(u => '- ' + u.label + ': ' + (u.lama || '-') + ' ditukar kepada ' + (u.baru || '-')).join('\n') + '\n\nMaklumat terkini program:' : 'Anda dijemput ke program berikut:') +
        '\n\nJenis: ' + jn + '\nAktiviti: ' + m.aktiviti + '\nTarikh: ' + _julatTarikh_(m) + '\nMasa: ' + (m.masa || '-') + '\nTempat: ' + (m.lokasi || '-') + '\nOleh: ' + oleh +
        '\n\nSila log masuk ke ' + APP_NAME + ' untuk ' + (kemas ? 'menyemak semula RSVP anda' : 'membuat RSVP') + (adaSurat ? ' dan memuat turun surat berkaitan' : '') + '.\n\nTerima kasih.'
    }, oleh);
    return emails.length;
  } catch (e) { console.error('Emel program gagal: ' + e.message); return 0; }
}
function _julatTarikh_(m) { return _fmtDate_(m.tarikh) + (m.tarikhTamat && m.tarikhTamat !== m.tarikh ? ' hingga ' + _fmtDate_(m.tarikhTamat) : ''); }
function _bezaProgram_(a, b) {
  return [['Jenis', a.jenis, b.jenis], ['Aktiviti', a.aktiviti, b.aktiviti], ['Tarikh', _julatTarikh_(a), _julatTarikh_(b)], ['Masa', a.masa, b.masa], ['Tempat', a.lokasi, b.lokasi]]
    .filter(x => String(x[1] || '').trim() !== String(x[2] || '').trim()).map(x => ({ label: x[0], lama: x[1], baru: x[2] }));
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
    const m = _mapMeeting_(_rowObj_(sh, row)), jemput = _invitedNames_(m.pegawaiTerlibat);
    const n = d.sendEmail !== false && jemput.length ? _emelProgram_(m, jemput, d.pencipta, null, !!d.adaSurat) : -1;
    return { success: true, meeting: m, message: 'Program ditambah' + (n > 0 ? ' & e-mel dihantar kepada ' + n + ' pegawai.' : n === 0 ? ', tetapi e-mel tidak dapat dihantar.' : '.') };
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
    const m = _mapMeeting_(_rowObj_(sh, row)), asal = _mapMeeting_(cur);
    const dulu = _invitedNames_(asal.pegawaiTerlibat), kini = _invitedNames_(m.pegawaiTerlibat);
    const baharu = kini.filter(n => dulu.indexOf(n) < 0), lama = kini.filter(n => dulu.indexOf(n) > -1);
    _notify_(baharu, 'mtg_baru', jenis + ' baharu', d.aktiviti + ' · ' + _fmtDate_(d.tarikh) + (d.masa ? ' · ' + d.masa : ''), 'tab4', d.id, d.editor);
    _notify_(lama, 'mtg_edit', jenis + ' dikemas kini', d.aktiviti + ' · ' + _fmtDate_(d.tarikh), 'tab4', d.id, d.editor);
    // emelKepada: 'baru' = jemputan kepada pegawai yang baru ditambah; 'semua' = juga makluman perubahan kepada pegawai sedia ada.
    let sasar = 0, n = 0;
    if (d.sendEmail === true && d.emelKepada) {
      const surat = !!d.adaSurat || m.surat.length > 0, sedia = d.emelKepada === 'semua' ? lama : [];
      sasar = baharu.length + sedia.length;
      if (baharu.length) n += _emelProgram_(m, baharu, d.editor, null, surat);
      if (sedia.length) n += _emelProgram_(m, sedia, d.editor, _bezaProgram_(asal, m), surat);
    }
    return { success: true, meeting: m, message: 'Program dikemaskini' + (!sasar ? '.' : n ? ' & e-mel dihantar kepada ' + n + ' pegawai.' : ', tetapi e-mel tidak dapat dihantar.') };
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
    _suratProgram_(cur).forEach(f => _buangFail_(f.id));
    return { success: true };
  });
}
// Surat berkaitan program (surat jemputan, atur cara dll.): fail dalam folder Drive "Surat Program", senarai [{id, nama}] dalam lajur 'surat'.
const HAD_SURAT_PROGRAM = 5;
function _suratProgram_(r) { const a = _json_(r.surat, []); return Array.isArray(a) ? a.filter(f => f && f.id).map(f => ({ id: String(f.id), nama: String(f.nama || 'Surat') })) : []; }
function _buangFail_(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { console.error('Fail tidak dapat dibuang: ' + e.message); } }
// Semak program dan kebenaran. urus = tambah/buang surat (pencipta atau admin); selain itu = muat turun (pegawai terlibat, KC dan KJ juga).
function _aksesSuratProgram_(token, id, urus) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  const sh = _sheet_(SHEETS.MESYUARAT), row = sh ? _findRow_(sh, id) : -1;
  if (row < 0) return { success: false, message: 'Program tidak dijumpai.' };
  const r = _rowObj_(sh, row), me = _validNama_(s.f.nama || s.f.name);
  const boleh = _isAdmin_(s.f.peranan) || r.pencipta === me || (!urus && (_invitedNames_(_mapMeeting_(r).pegawaiTerlibat).indexOf(me) > -1 || _penyemakList_().some(p => p.nama === me)));
  if (!boleh) return { success: false, message: urus ? 'Hanya pencipta/admin boleh mengurus surat program ini.' : 'Surat ini hanya untuk pegawai yang terlibat dalam program.' };
  return { success: true, sh: sh, row: row, r: r, surat: _suratProgram_(r) };
}
function tambahSuratProgram(token, id, fail) {
  const a = _aksesSuratProgram_(token, id, true); if (!a.success) return a;
  const nama = String((fail && fail.nama) || '').trim().slice(-150);
  if (!fail || !fail.data) return { success: false, message: 'Fail kosong.' };
  if (!/\.(pdf|docx?|xlsx?|pptx?|jpe?g|png|gif|webp|heic|heif)$/i.test(nama)) return { success: false, message: 'Jenis fail tidak disokong. Gunakan PDF, gambar, Word, Excel atau PowerPoint.' };
  let failId = '';
  // Muat naik ke Drive dibuat di luar kunci supaya pengguna lain tidak menunggu.
  try { failId = _simpanFail_(fail, 'Surat Program', _nd_(a.r.tarikh) + ' - ' + nama); } catch (e) { return { success: false, message: 'Ralat: ' + e.message }; }
  const res = _withLock_(() => {
    const b = _aksesSuratProgram_(token, id, true); if (!b.success) return b;
    if (b.surat.length >= HAD_SURAT_PROGRAM) return { success: false, message: 'Maksimum ' + HAD_SURAT_PROGRAM + ' surat bagi setiap program.' };
    _ensureHeaders_(b.sh, ['surat']);
    _writeFields_(b.sh, b.row, { surat: JSON.stringify(b.surat.concat([{ id: failId, nama: nama }])) });
    return { success: true, meeting: _mapMeeting_(_rowObj_(b.sh, b.row)) };
  });
  if (!res.success) _buangFail_(failId);
  return res;
}
function buangSuratProgram(token, id, failId) {
  return _withLock_(() => {
    const a = _aksesSuratProgram_(token, id, true); if (!a.success) return a;
    if (a.surat.some(f => f.id === failId)) {
      _writeFields_(a.sh, a.row, { surat: JSON.stringify(a.surat.filter(f => f.id !== failId)) });
      _buangFail_(failId);
    }
    return { success: true, meeting: _mapMeeting_(_rowObj_(a.sh, a.row)) };
  });
}
// Dihantar melalui EngHub supaya pegawai tidak memerlukan akses ke folder Drive.
function muatSuratProgram(token, id, failId) {
  const a = _aksesSuratProgram_(token, id, false); if (!a.success) return a;
  const f = a.surat.find(x => x.id === failId); if (!f) return { success: false, message: 'Surat tidak dijumpai.' };
  let b; try { b = DriveApp.getFileById(f.id).getBlob(); } catch (e) { return { success: false, message: 'Fail surat tidak dapat dibuka. Mungkin telah dipadam dari Drive.' }; }
  return { success: true, nama: f.nama, mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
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
          _mel_({
            bcc: emails.join(','),
            subject: 'Makluman Pergerakan ' + APP_NAME + ': ' + m.namaPegawai + ' - ' + m.status,
            body: 'Salam Sejahtera,\n\nMakluman status pergerakan pegawai:\n\nNama: ' + m.namaPegawai + '\nCawangan: ' + caw + '\nStatus: ' + m.status + '\nCatatan: ' + (m.catatan || '-') + '\n\nDirekodkan melalui ' + APP_NAME + '.'
          }, m.editor);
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
  const url = _appUrl_();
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
    try { _mel_({ to: p.email, subject: APP_NAME + ': Ringkasan ' + tajukHari, body: body }, ''); sent++; } catch (e) {}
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
    akses: _aksesPegawai_(f),
    adaKataLaluan: !!String(f.katalaluan || ''),
    mestiTukar: String(f.katalaluan || '') === PW_LALAI_LAMA
  };
}
const _isAdminPeranan_ = r => /admin/i.test(String(r || ''));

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
  _aksesMigrasi_();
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

/* ================================================================== */
/* PENGGANTIAN TUGAS KETUA JURUTERA                                    */
/* ================================================================== */
const SH_GANTI_KJ = 'Ganti KJ';
const GANTI_HEADERS = ['ID', 'Pengganti', 'Tarikh Mula', 'Tarikh Tamat', 'Sebab', 'Catatan', 'Dicipta Oleh', 'Dicipta'];
const _isKJ_ = f => /ketua jurutera/i.test(String(f.peranan || ''));
const _bolehGantiKJ_ = f => _ada_(f, 'gantiKJ');
function _senaraiGantiKJ_() {
  const sh = _sheet_(SH_GANTI_KJ); if (!sh) return [];
  const td = Utilities.formatDate(new Date(), TZ_MY, 'yyyy-MM-dd');
  return _table_(sh).rows.map(r => {
    const mula = _nd_(r.tarikhmula);
    return { id: r.id || '', pengganti: _validNama_(r.pengganti), tarikhMula: mula, tarikhTamat: _nd_(r.tarikhtamat) || mula, sebab: r.sebab || 'Cuti', catatan: r.catatan || '', oleh: r.diciptaoleh || '' };
  }).filter(g => g.id && g.pengganti && g.tarikhTamat >= td).sort((a, b) => a.tarikhMula.localeCompare(b.tarikhMula));
}
function _namaKJ_() { const p = _pegawaiSemua_().find(x => _isKJ_(x)); return p ? _validNama_(p.nama) : ''; }
function saveGantiKJ(token, d) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_bolehGantiKJ_(s.f)) return { success: false, message: 'Hanya admin, unit Pentadbiran atau Ketua Jurutera boleh menetapkan pengganti KJ.' };
    d = d || {};
    const nama = String(d.pengganti || '').trim();
    if (!_pegawaiSemua_().some(p => _validNama_(p.nama) === nama)) return { success: false, message: 'Pilih pegawai pengganti.' };
    const mula = _nd_(d.tarikhMula), tamat = _nd_(d.tarikhTamat) || mula;
    if (!mula) return { success: false, message: 'Isi tarikh mula.' };
    const e = _dateOrderError_(mula, tamat); if (e) return { success: false, message: e };
    const lain = _senaraiGantiKJ_().find(g => g.id !== d.id && g.tarikhMula <= tamat && g.tarikhTamat >= mula);
    if (lain) return { success: false, message: 'Tarikh bertindih dengan penggantian sedia ada (' + lain.pengganti + ', ' + _fmtDate_(lain.tarikhMula) + ' hingga ' + _fmtDate_(lain.tarikhTamat) + ').' };
    const sh = _sheetBuat_(SH_GANTI_KJ, GANTI_HEADERS), me = _validNama_(s.f.nama);
    const rec = { pengganti: nama, tarikhmula: _teks_(mula), tarikhtamat: _teks_(tamat), sebab: String(d.sebab || 'Cuti').slice(0, 60), catatan: String(d.catatan || '').trim().slice(0, 200) };
    let id = d.id, lamaNama = '';
    if (id) {
      const row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Rekod tidak dijumpai.' };
      lamaNama = _validNama_(_rowObj_(sh, row).pengganti);
      _writeFields_(sh, row, rec);
    } else { id = _newId_('GKJ'); Object.assign(rec, { id: id, diciptaoleh: me, dicipta: new Date().toISOString() }); _appendObj_(sh, rec); }
    const tarikhTxt = mula === tamat ? _fmtDate_(mula) : _fmtDate_(mula) + ' hingga ' + _fmtDate_(tamat);
    const kj = _namaKJ_();
    const tajuk = 'Penggantian tugas Ketua Jurutera';
    const mesej = nama + ' akan menggantikan tugas Ketua Jurutera pada ' + tarikhTxt + ' (' + rec.sebab + ').';
    _notify_([nama].concat(kj ? [kj] : []), 'gantikj', tajuk, mesej, 'tab1', id, me);
    if (d.emel !== false) {
      _hantarEmel_([nama], 'Anda dilantik menggantikan tugas Ketua Jurutera (' + tarikhTxt + ')',
        'Anda telah ditetapkan untuk menggantikan tugas Ketua Jurutera Negeri' + (kj ? ' (' + kj + ')' : '') + '.\n\nTarikh: ' + tarikhTxt + '\nSebab: ' + rec.sebab + (rec.catatan ? '\nCatatan: ' + rec.catatan : '') + '\nDitetapkan oleh: ' + me + '\n\nSepanjang tempoh ini anda akan tersenarai sebagai penyemak surat keluar (Pemangku Ketua Jurutera). Pastikan tandatangan anda telah dimuat naik dalam EngHub (Surat > Tandatangan & Cop).', _validNama_(s.f.nama));
      if (lamaNama && lamaNama !== nama) _hantarEmel_([lamaNama], 'Pembatalan penggantian tugas Ketua Jurutera', 'Penggantian tugas Ketua Jurutera pada ' + tarikhTxt + ' kini diserahkan kepada ' + nama + '. Anda tidak lagi perlu menggantikan tugas pada tarikh tersebut.', _validNama_(s.f.nama));
    }
    return { success: true, gantiKJ: _senaraiGantiKJ_() };
  });
}
function deleteGantiKJ(token, id) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_bolehGantiKJ_(s.f)) return { success: false, message: 'Tiada kebenaran.' };
    const sh = _sheet_(SH_GANTI_KJ), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Rekod tidak dijumpai.' };
    const r = _rowObj_(sh, row), nama = _validNama_(r.pengganti), mula = _nd_(r.tarikhmula), tamat = _nd_(r.tarikhtamat) || mula;
    sh.deleteRow(row);
    const tarikhTxt = mula === tamat ? _fmtDate_(mula) : _fmtDate_(mula) + ' hingga ' + _fmtDate_(tamat);
    _notify_([nama], 'gantikj', 'Penggantian tugas KJ dibatalkan', 'Penggantian tugas Ketua Jurutera pada ' + tarikhTxt + ' telah dibatalkan.', 'tab1', id, _validNama_(s.f.nama));
    _hantarEmel_([nama], 'Pembatalan penggantian tugas Ketua Jurutera', 'Penggantian tugas Ketua Jurutera pada ' + tarikhTxt + ' telah dibatalkan.', _validNama_(s.f.nama));
    return { success: true, gantiKJ: _senaraiGantiKJ_() };
  });
}

/* ================================================================== */
/* PENTADBIR: URUS PEGAWAI                                             */
/* ================================================================== */
const PERANAN_LIST = ['Pegawai', 'Jurutera', 'Penolong Jurutera', 'Ketua Unit', 'Ketua Cawangan', 'Ketua Cawangan (Menanggung Tugas)', 'Ketua Jurutera', 'Admin'];
function _adminSesi_(token) {
  const s = _sesi_(token);
  if (!s) return { err: { success: false, message: 'Sesi tamat. Sila log masuk semula.' } };
  if (!_isAdminPeranan_(s.f.peranan)) return { err: { success: false, message: 'Hanya pentadbir boleh membuka tab ini.' } };
  return { s: s };
}
function _senaraiAdminPegawai_() {
  const sh = _sheet_(SHEETS.PEGAWAI), idCol = _idCol_(sh);
  return _table_(sh).rows.filter(p => _validNama_(p.nama || p.name)).map(p => {
    if (!p.id) { p.id = _newId_('P') + p._row; sh.getRange(p._row, idCol).setValue(p.id); }
    const m = _mapPegawai_(p), pw = String(p.katalaluan || '');
    m.statusPw = !pw ? 'Tiada' : pw === PW_LALAI_LAMA ? 'Lalai' : /^h1\$/.test(pw) ? 'Selamat' : 'Lama';
    m.akses = _aksesPegawai_(p);
    return m;
  }).sort(_susunPegawai_);
}
function getAdmin(token) {
  const a = _adminSesi_(token); if (a.err) return a.err;
  return { success: true, pegawai: _senaraiAdminPegawai_(), cawangan: CAWANGAN.map(c => c.nama), peranan: PERANAN_LIST, aksesList: AKSES_LIST, saya: a.s.f.nama };
}
function savePegawai(token, d) {
  return _withLock_(() => {
    const a = _adminSesi_(token); if (a.err) return a.err;
    d = d || {};
    const nama = String(d.nama || '').trim().replace(/\s+/g, ' '), emel = String(d.email || '').trim().toLowerCase();
    if (!nama) return { success: false, message: 'Isi nama pegawai.' };
    if (emel && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(emel)) return { success: false, message: 'Format e-mel tidak sah.' };
    const caw = _normCaw_(d.cawangan); if (!caw) return { success: false, message: 'Pilih cawangan.' };
    const sh = _sheet_(SHEETS.PEGAWAI);
    _ensureHeaders_(sh, ['ID', 'Nama', 'Jawatan', 'Cawangan', 'Pengkhususan', 'Gred', 'Tel', 'Email', 'Kata Laluan', 'Peranan', 'Akses', 'Kekananan']);
    const rows = _table_(sh).rows;
    const lain = rows.filter(p => String(p.id) !== String(d.id || ''));
    if (lain.some(p => _validNama_(p.nama || p.name).toLowerCase() === nama.toLowerCase())) return { success: false, message: 'Nama ini sudah ada dalam senarai pegawai.' };
    if (emel && lain.some(p => String(p.email || p.emel || '').trim().toLowerCase() === emel)) return { success: false, message: 'E-mel ini sudah digunakan oleh pegawai lain.' };
    const rec = { nama: nama, jawatan: String(d.jawatan || '').trim(), gred: String(d.gred || '').trim().toUpperCase(), cawangan: caw,
      pengkhususan: String(d.pengkhususan || '').trim(), tel: _teks_(String(d.tel || '').trim()), email: emel, peranan: String(d.peranan || 'Pegawai').trim(),
      kekananan: /^\d{1,3}$/.test(String(d.kekananan || '').trim()) ? String(d.kekananan).trim() : '',
      akses: (Array.isArray(d.akses) ? d.akses : []).filter(k => AKSES_KUNCI.indexOf(k) > -1).join(',') };
    if (d.id) {
      const row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Pegawai tidak dijumpai.' };
      const lama = _rowObj_(sh, row);
      if (lama.nama === a.s.f.nama && !_isAdminPeranan_(rec.peranan)) return { success: false, message: 'Anda tidak boleh membuang peranan pentadbir anda sendiri.' };
      _writeFields_(sh, row, rec);
    } else {
      rec.id = _newId_('P'); rec.statuspergerakan = 'Belum Dikemaskini';
      _appendObj_(sh, rec);
    }
    return { success: true, pegawai: _senaraiAdminPegawai_() };
  });
}
function deletePegawai(token, id) {
  return _withLock_(() => {
    const a = _adminSesi_(token); if (a.err) return a.err;
    const sh = _sheet_(SHEETS.PEGAWAI), row = _findRow_(sh, id);
    if (row < 0) return { success: false, message: 'Pegawai tidak dijumpai.' };
    if (_rowObj_(sh, row).nama === a.s.f.nama) return { success: false, message: 'Anda tidak boleh memadam akaun anda sendiri.' };
    sh.deleteRow(row);
    return { success: true, pegawai: _senaraiAdminPegawai_() };
  });
}

/* ================================================================== */
/* PAUTAN IKUT CAWANGAN & JENIS                                        */
/* ================================================================== */
const JENIS_PAUTAN = ['Dashboard Cawangan', 'Dashboard Kementerian', 'Pelaporan', 'Lain-lain'];
const JENIS_FOLDER = ['Folder Kewangan', 'Folder Borang & Templat'];

/* ------------------------------------------------------------------ */
/* SENARAI PILIHAN: diurus admin dalam tab Pentadbir (helaian 'Senarai Pilihan') */
/* ------------------------------------------------------------------ */
const SHEET_PILIHAN = 'Senarai Pilihan';
const PILIHAN_LALAI = [
  { k: 'jenisPautan', nama: 'Jenis Pautan', guna: 'Tab Pautan', p: JENIS_PAUTAN },
  { k: 'jenisProgram', nama: 'Jenis Program', guna: 'Tab Program', p: ['Mesyuarat', 'Kursus', 'Lawatan', 'Bengkel', 'Audit', 'Lain-lain'] },
  { k: 'sumberTugasan', nama: 'Sumber Tugasan', guna: 'Borang Tugasan', p: ['Tugasan Sendiri', 'Dari Ketua Jurutera', 'Dari Ketua Cawangan', 'Dari Pegawai Lain'] },
  { k: 'keutamaan', nama: 'Keutamaan Tugasan', guna: 'Borang Tugasan', p: ['Tinggi', 'Sederhana', 'Rendah'] },
  { k: 'sebabKetiadaan', nama: 'Sebab Ketiadaan (PKN / KJ)', guna: 'Kad PKN & Ganti KJ di Utama', p: ATASAN_SEBAB },
  { k: 'panggilan', nama: 'Panggilan Surat', guna: 'Surat Keluar', p: ['Tuan/Puan,', 'Tuan,', 'Puan,', "YBhg. Dato',", 'YBhg. Datuk,', 'YBrs. Dr.,'] }
];
let _PIL_ = null;
function _pilihan_() {
  if (_PIL_) return _PIL_;
  const out = {};
  PILIHAN_LALAI.forEach(d => { out[d.k] = d.p.slice(); });
  const sh = _sheet_(SHEET_PILIHAN);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
    const k = String(r[0]).trim(); if (!out[k]) return;
    const l = String(r[2]).split('\n').map(x => x.trim()).filter(Boolean);
    if (l.length) out[k] = l;
  });
  return (_PIL_ = out);
}
function _pilihanSah_(k, v) { return _pilihan_()[k].indexOf(String(v || '')) > -1; }
function getPilihanAdmin(token) {
  const a = _adminSesi_(token); if (a.err) return a.err;
  const P = _pilihan_();
  return { success: true, senarai: PILIHAN_LALAI.map(d => ({ k: d.k, nama: d.nama, guna: d.guna, p: P[d.k], lalai: d.p })) };
}
function simpanPilihan(token, k, senarai) {
  return _withLock_(() => {
    const a = _adminSesi_(token); if (a.err) return a.err;
    const def = PILIHAN_LALAI.filter(d => d.k === k)[0];
    if (!def) return { success: false, message: 'Senarai tidak dikenali.' };
    const seen = {}, l = [];
    (senarai || []).forEach(x => {
      const v = String(x || '').replace(/\s+/g, ' ').trim().slice(0, 60);
      if (v && !seen[v.toLowerCase()]) { seen[v.toLowerCase()] = 1; l.push(v); }
    });
    if (!l.length) return { success: false, message: 'Senarai mesti ada sekurang-kurangnya satu pilihan.' };
    if (l.length > 50) return { success: false, message: 'Maksimum 50 pilihan.' };
    if (k === 'jenisPautan' && l.some(v => JENIS_FOLDER.indexOf(v) > -1)) return { success: false, message: 'Nama itu digunakan oleh tab Kewangan / Borang.' };
    const ss = _ss_();
    let sh = ss.getSheetByName(SHEET_PILIHAN);
    if (!sh) {
      sh = ss.insertSheet(SHEET_PILIHAN);
      sh.getRange(1, 1, 1, 3).setValues([['Kunci', 'Senarai', 'Pilihan (satu baris satu pilihan)']]).setFontWeight('bold'); sh.setFrozenRows(1);
    }
    const P = _pilihan_(), n = Math.max(sh.getLastRow() - 1, 0);
    const kunci = n ? sh.getRange(2, 1, n, 1).getDisplayValues().map(r => String(r[0]).trim()) : [];
    PILIHAN_LALAI.forEach(d => {
      const nilai = d.k === k ? l : P[d.k], i = kunci.indexOf(d.k);
      if (i > -1) { if (d.k === k) sh.getRange(i + 2, 3).setValue(nilai.join('\n')); }
      else { sh.appendRow([d.k, d.nama, nilai.join('\n')]); kunci.push(d.k); }
    });
    _PIL_ = null;
    return { success: true, p: _pilihan_()[k] };
  });
}
const CAW_UMUM = 'Umum (Semua Cawangan)';
const PAUTAN_HEADERS = ['ID', 'Cawangan', 'Jenis', 'Jenis Lain', 'Nama Sub Dashboard', 'Link', 'Catatan', 'Dicipta Oleh', 'Dicipta'];

function _sheetBuat_(name, headers) {
  const ss = _ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold'); sh.setFrozenRows(1); }
  else _ensureHeaders_(sh, headers);
  return sh;
}
const _teks_ = v => { v = v == null ? '' : String(v); return /^[=+\-@]|^\d{4}-\d{2}-\d{2}|^\d+([.\/]\d+)*$/.test(v) ? "'" + v : v; };
const _cawPengguna_ = f => _normCaw_(f.cawangan || f.unit || '');
const _isPentadbiran_ = f => _ada_(f, 'suratMasuk');

function _senaraiPautan_() {
  const sh = _sheet_(SHEETS.DASHBOARD); if (!sh) return [];
  _ensureHeaders_(sh, PAUTAN_HEADERS);
  const rows = _table_(sh).rows, idCol = _idCol_(sh);
  return rows.map(d => {
    let link = String(d.link || d.pautan || '').trim();
    if (!link) return null;
    if (!/^https?:\/\//i.test(link)) link = 'https://' + link;
    link = link.replace(/([?&])authuser=\d+&?/, '$1').replace(/[?&]$/, '');
    if (!d.id) { d.id = _newId_('PTN') + d._row; sh.getRange(d._row, idCol).setValue(d.id); }
    const caw = /^umum|^semua/i.test(String(d.cawangan || '')) || !String(d.cawangan || '').trim() ? CAW_UMUM : _normCaw_(d.cawangan);
    let jenis = String(d.jenis || '').trim();
    if (!jenis) jenis = _pilihan_().jenisPautan[0];
    return { id: d.id, cawangan: caw, jenis: jenis, jenisLain: String(d.jenislain || '').trim(), nama: d.namasubdashboard || d.nama || link, url: link, catatan: d.catatan || '', oleh: d.diciptaoleh || '' };
  }).filter(Boolean);
}
function _bolehUrusPautan_(f, caw, jenis) {
  if (jenis === 'Folder Kewangan') return _ada_(f, 'kewangan');
  if (jenis === 'Folder Borang & Templat') return _ada_(f, 'borang');
  return _ada_(f, 'pautan') || (!!caw && caw !== CAW_UMUM && caw === _cawPengguna_(f));
}

function savePautan(token, d) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    d = d || {};
    const caw = d.cawangan === CAW_UMUM ? CAW_UMUM : _normCaw_(d.cawangan);
    if (!caw) return { success: false, message: 'Pilih cawangan.' };
    const jenis = String(d.jenis || '').trim();
    if (!_pilihanSah_('jenisPautan', jenis) && JENIS_FOLDER.indexOf(jenis) < 0) {
      const lamaJ = d.id ? _sheet_(SHEETS.DASHBOARD) : null, rj = lamaJ ? _findRow_(lamaJ, d.id) : -1;
      if (rj < 0 || String(_rowObj_(lamaJ, rj).jenis || '').trim() !== jenis) return { success: false, message: 'Jenis pautan tidak sah.' };
    }
    if (!_bolehUrusPautan_(s.f, caw, jenis)) return { success: false, message: JENIS_FOLDER.indexOf(jenis) > -1 ? 'Anda tiada akses untuk mengurus ' + jenis + '.' : 'Anda hanya boleh menambah pautan untuk cawangan anda sendiri.' };
    const jenisLain = jenis === 'Lain-lain' ? String(d.jenisLain || '').trim() : '';
    if (jenis === 'Lain-lain' && !jenisLain) return { success: false, message: 'Nyatakan jenis pautan.' };
    let url = String(d.url || '').trim();
    if (!url || !d.nama) return { success: false, message: 'Isi nama dan pautan.' };
    if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
    const sh = _sheetBuat_(SHEETS.DASHBOARD, PAUTAN_HEADERS);
    const rec = { cawangan: caw, jenis: jenis, jenislain: jenisLain, namasubdashboard: String(d.nama).trim(), link: url, catatan: String(d.catatan || '').trim() };
    if (d.id) {
      const row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Pautan tidak dijumpai.' };
      const lama = _rowObj_(sh, row);
      if (!_bolehUrusPautan_(s.f, lama.cawangan === CAW_UMUM ? CAW_UMUM : _normCaw_(lama.cawangan), lama.jenis) && lama.diciptaoleh !== s.f.nama) return { success: false, message: 'Tiada kebenaran mengubah pautan ini.' };
      _writeFields_(sh, row, rec);
    } else {
      rec.id = _newId_('PTN'); rec.diciptaoleh = _validNama_(s.f.nama); rec.dicipta = new Date().toISOString();
      _appendObj_(sh, rec);
    }
    return { success: true, pautan: _senaraiPautan_() };
  });
}
function deletePautan(token, id) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    const sh = _sheet_(SHEETS.DASHBOARD), row = sh ? _findRow_(sh, id) : -1;
    if (row < 0) return { success: false, message: 'Pautan tidak dijumpai.' };
    const lama = _rowObj_(sh, row);
    if (!_bolehUrusPautan_(s.f, lama.cawangan === CAW_UMUM ? CAW_UMUM : _normCaw_(lama.cawangan), lama.jenis) && lama.diciptaoleh !== s.f.nama) return { success: false, message: 'Tiada kebenaran memadam pautan ini.' };
    sh.deleteRow(row);
    return { success: true, pautan: _senaraiPautan_() };
  });
}

/* ================================================================== */
/* SURAT MASUK & SURAT KELUAR (dengan semakan, tandatangan dan cop)    */
/* ================================================================== */
const SH_MASUK = 'Surat Masuk', SH_KELUAR = 'Surat Keluar', SH_TETAPAN = 'Tetapan Surat';
const MASUK_HEADERS = ['ID', 'No Rujukan', 'Tarikh Surat', 'Tarikh Terima', 'Daripada', 'Perkara', 'Fail ID', 'Arahan KJ', 'Cawangan Tindakan', 'Pegawai Tindakan', 'Tarikh Akhir', 'Status', 'Maklum Balas', 'Didaftar Oleh', 'Dicipta', 'Dikemas Kini', 'Arahan Oleh'];
const KELUAR_HEADERS = ['ID', 'No Rujukan', 'Tarikh', 'Penerima', 'Alamat', 'UP', 'Salam', 'Perkara', 'Isi', 'SK', 'Cawangan', 'Penyedia', 'Penyemak', 'Status', 'Doc ID', 'PDF ID', 'Lampiran ID', 'Ulasan', 'Emel', 'Guna Cop', 'Dihantar', 'Disemak', 'Dicipta', 'Dikemas Kini', 'Jenis', 'Program ID'];
// Kepala surat ikut format rasmi JKN Pulau Pinang: lajur kiri (alamat) dan lajur kanan (hubungan), dipisahkan baris "||".
const KEPALA_SURAT_LALAI = 'JABATAN KESIHATAN NEGERI\nPULAU PINANG\nJalan Residensi\n10450 Georgetown\nPulau Pinang\nMALAYSIA\n||\nTel.  : 604 – 262 5533\nFaks : 604 – 228 0325 (PENGURUSAN)\n604 – 228 0712 (PERUBATAN)\n604 – 262 1372 (KESIHATAN AWAM)\n604 – 261 2389 (KES. & KUALITI MAKANAN)\n604 – 229 2386 (PERGIGIAN)\n604 – 228 0314 (FARMASI)\nLaman Web : http://jknpenang.moh.gov.my\nE-mel : jknpenang@moh.gov.my';
const KEPALA_LAMA_ = 'KEMENTERIAN KESIHATAN MALAYSIA\nJABATAN KESIHATAN NEGERI PULAU PINANG\nBAHAGIAN PERKHIDMATAN KEJURUTERAAN\nJalan Residensi, 10450 Georgetown, Pulau Pinang\nTel: 604-217 5100   Laman sesawang: jknpenang.moh.gov.my';
function _kepalaSurat_(tet) { const k = String(tet.kepala || ''); return !k.trim() || k === KEPALA_LAMA_ ? KEPALA_SURAT_LALAI : k; }
function _kepalaKolum_(teks) { const i = teks.split('\n').findIndex(l => l.trim() === '||'), a = teks.split('\n'); return i < 0 ? [a, []] : [a.slice(0, i), a.slice(i + 1)]; }
const BULAN_HIJRI = ['Muharam', 'Safar', 'Rabiulawal', 'Rabiulakhir', 'Jamadilawal', 'Jamadilakhir', 'Rejab', 'Syaaban', 'Ramadan', 'Syawal', 'Zulkaedah', 'Zulhijah'];
// Bulan dan tahun Hijrah untuk surat rasmi, cth. "Rejab 1448H". Intl umm al-qura; jika tiada, kalendar Hijrah jadual.
function _hijriTab_(y, m, d) {
  const a = Math.floor((14 - m) / 12), yy = y + 4800 - a, mm = m + 12 * a - 3;
  const jd = d + Math.floor((153 * mm + 2) / 5) + 365 * yy + Math.floor(yy / 4) - Math.floor(yy / 100) + Math.floor(yy / 400) - 32045;
  let l = jd - 1948440 + 10632; const n = Math.floor((l - 1) / 10631); l = l - 10631 * n + 354;
  const j = Math.floor((10985 - l) / 5316) * Math.floor(50 * l / 17719) + Math.floor(l / 5670) * Math.floor(43 * l / 15238);
  l = l - Math.floor((30 - j) / 15) * Math.floor(17719 * j / 50) - Math.floor(j / 16) * Math.floor(15238 * j / 43) + 29;
  return [30 * n + j - 30, Math.floor(24 * l / 709)];
}
function _hijriBT_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/), t = m ? [+m[1], +m[2], +m[3]] : (() => { const x = new Date(); return [x.getFullYear(), x.getMonth() + 1, x.getDate()]; })();
  let th = 0, bl = 0;
  try {
    const pr = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura', { month: 'numeric', year: 'numeric', timeZone: 'UTC' }).formatToParts(new Date(Date.UTC(t[0], t[1] - 1, t[2], 4)));
    bl = +(pr.find(x => x.type === 'month') || {}).value; th = parseInt((pr.find(x => x.type === 'year') || {}).value, 10);
  } catch (e) {}
  if (!(th > 1300 && th < 1600 && bl >= 1 && bl <= 12)) [th, bl] = _hijriTab_(t[0], t[1], t[2]);
  return BULAN_HIJRI[bl - 1] + ' ' + th + 'H';
}

// Tetapan surat (termasuk gambar pegawai) dibaca sekali dan disimpan dalam CacheService (dipecah kepada cebisan 90 KB).
let _TET_ = null;
function _tetapanSurat_() {
  if (_TET_) return _TET_;
  const c = CacheService.getScriptCache();
  try {
    const n = parseInt(c.get('tet_n') || '', 10);
    if (n > 0) { const keys = []; for (let i = 0; i < n; i++) keys.push('tet_' + i); const all = c.getAll(keys); if (keys.every(k => all[k] != null)) { _TET_ = JSON.parse(keys.map(k => all[k]).join('')); return _TET_; } }
  } catch (e) {}
  const sh = _sheetBuat_(SH_TETAPAN, ['Kunci', 'Nilai']), o = {};
  _table_(sh).rows.forEach(r => { if (r.kunci) o[r.kunci] = r.nilai; });
  _TET_ = o;
  try {
    const j = JSON.stringify(o), put = {}, SZ = 90000; let i = 0;
    for (let x = 0; x < j.length; x += SZ) put['tet_' + (i++)] = j.slice(x, x + SZ);
    put.tet_n = String(i); c.putAll(put, 21600);
  } catch (e) {}
  return o;
}
function _tetapanBuang_() { _TET_ = null; try { CacheService.getScriptCache().remove('tet_n'); } catch (e) {} }
function _setTetapanSurat_(k, v) {
  _tetapanBuang_();
  const sh = _sheetBuat_(SH_TETAPAN, ['Kunci', 'Nilai']), n = sh.getLastRow();
  if (n >= 2) {
    const keys = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (String(keys[i][0]) === k) { sh.getRange(i + 2, 2).setValue(_teks_(v)); return; }
  }
  sh.appendRow([k, _teks_(v)]);
}
function _folderSurat_(sub) {
  const props = PropertiesService.getScriptProperties();
  let akar = null; const id = props.getProperty('FOLDER_SURAT');
  if (id) { try { akar = DriveApp.getFolderById(id); } catch (e) { akar = null; } }
  if (!akar) { akar = DriveApp.createFolder('EngHub Penang - Surat'); props.setProperty('FOLDER_SURAT', akar.getId()); }
  if (!sub) return akar;
  const it = akar.getFoldersByName(sub);
  return it.hasNext() ? it.next() : akar.createFolder(sub);
}
function _simpanFail_(fail, sub, nama) {
  if (!fail || !fail.data) return '';
  const bytes = Utilities.base64Decode(String(fail.data));
  if (!bytes.length || bytes.length > 15 * 1024 * 1024) throw new Error('Fail mesti kurang daripada 15 MB.');
  return _folderSurat_(sub).createFile(Utilities.newBlob(bytes, fail.mime || 'application/octet-stream', nama || fail.nama || 'fail')).getId();
}
const _urlFail_ = id => id ? 'https://drive.google.com/file/d/' + id + '/view' : '';
const _urlDoc_ = id => id ? 'https://docs.google.com/document/d/' + id + '/edit' : '';

function _pegawaiSemua_() { return _table_(_sheet_(SHEETS.PEGAWAI)).rows.filter(p => _validNama_(p.nama || p.name)); }
// Ketua cawangan (peranan "Ketua Cawangan") dan Ketua Jurutera, untuk pilihan penyemak / penerima tugasan.
function _penggantiKJHariIni_() {
  const td = Utilities.formatDate(new Date(), TZ_MY, 'yyyy-MM-dd');
  try { const g = _senaraiGantiKJ_().find(x => x.tarikhMula <= td && x.tarikhTamat >= td); return g ? g.pengganti : ''; } catch (e) { return ''; }
}
function _penyemakList_() {
  const tet = _tetapanSurat_(), ganti = _penggantiKJHariIni_();
  return _pegawaiSemua_().filter(p => /ketua (cawangan|jurutera|unit)/i.test(String(p.peranan || '')) || (ganti && _validNama_(p.nama) === ganti)).map(p => {
    const em = String(p.email || '').toLowerCase().trim(), pemangku = !!ganti && _validNama_(p.nama) === ganti;
    return { nama: _validNama_(p.nama), jawatan: p.jawatan || '', peranan: pemangku ? 'Pemangku Ketua Jurutera' : (p.peranan || ''), cawangan: _normCaw_(p.cawangan), email: em, tel: String(p.tel || '').trim(),
      pemangkuKJ: pemangku, adaTtd: !!tet['ttdId:' + em], adaCop: !!tet['copId:' + em] };
  }).sort((a, b) => /jurutera/i.test(b.peranan) - /jurutera/i.test(a.peranan) || _cawIdx_(a.cawangan) - _cawIdx_(b.cawangan));
}
function _ketuaCawangan_(caw) { return _pegawaiSemua_().filter(p => /ketua (cawangan|unit)/i.test(String(p.peranan || '')) && _normCaw_(p.cawangan) === caw).map(p => _validNama_(p.nama)); }
function _emelNama_(nama) { const p = _pegawaiSemua_().find(x => _validNama_(x.nama) === nama); return p ? String(p.email || '').trim() : ''; }
// Semua e-mel EngHub dihantar sebagai no-reply: alamat noreply domain MOH, nama penghantar "EngHub Penang (No-Reply)", tanpa replyTo.
// Nama pegawai yang membuat tindakan dinyatakan di hujung e-mel. Jika no-reply gagal, ralat dilontar; alamat pemilik skrip tidak digunakan.
function _mel_(o, dari) {
  const nm = _validNama_(dari || ''), nota = 'E-mel ini dijana secara automatik oleh ' + APP_NAME + '. Sila jangan balas e-mel ini.' + (nm ? ' Untuk pertanyaan, hubungi ' + nm + '.' : '');
  const e = Object.assign({}, o, { name: APP_NAME + ' (No-Reply)', noReply: true, body: String(o.body || '') + '\n\n--\n' + nota });
  if (o.htmlBody) e.htmlBody = o.htmlBody + '<p style="font-family:Arial,sans-serif;color:#6b7280;font-size:12px;border-top:1px solid #e5e7eb;padding-top:10px;max-width:560px">' + _escH_(nota) + '</p>';
  delete e.replyTo;
  MailApp.sendEmail(e);
}
// Pautan web app dalam domain MOH (/a/macros/moh.gov.my/...) supaya Google terus guna akaun MOH,
// walaupun peranti log masuk beberapa akaun Google (elak ralat "unable to open the file").
function _appUrl_() {
  let url = ''; try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  return url.replace('https://script.google.com/macros/s/', 'https://script.google.com/a/macros/moh.gov.my/s/');
}
function _hantarEmel_(namaList, subjek, badan, dari, tambahan) {
  const url = _appUrl_(); let n = 0;
  namaList.forEach(n => {
    const em = _emelNama_(n); if (!em || em.indexOf('@') < 0) return;
    try { _mel_(Object.assign({ to: em, subject: APP_NAME + ': ' + subjek, body: 'Salam ' + n + ',\n\n' + badan + (url ? '\n\nBuka EngHub: ' + url : '') }, tambahan || {}), dari); n++; } catch (e) { console.error('E-mel gagal: ' + e.message); }
  });
  return n; // bilangan e-mel yang berjaya dihantar
}

function _mapMasuk_(r) {
  return { id: r.id, noRujukan: r.norujukan || '', tarikhSurat: _nd_(r.tarikhsurat), tarikhTerima: _nd_(r.tarikhterima), daripada: r.daripada || '', perkara: r.perkara || '',
    failUrl: _urlFail_(r.failid), arahanKJ: r.arahankj || '', arahanOleh: r.arahanoleh || 'Ketua Jurutera', cawangan: String(r.cawangantindakan || '').split(',').map(s => s.trim()).filter(Boolean),
    pegawai: String(r.pegawaitindakan || '').split(',').map(s => s.trim()).filter(Boolean), tarikhAkhir: _nd_(r.tarikhakhir), status: r.status || 'Baharu',
    maklumBalas: r.maklumbalas || '', didaftarOleh: r.didaftaroleh || '', dicipta: r.dicipta || '', dikemaskini: r.dikemaskini || '' };
}
function _mapKeluar_(r) {
  return { id: r.id, noRujukan: r.norujukan || '', tarikh: _nd_(r.tarikh), penerima: r.penerima || '', alamat: r.alamat || '', up: r.up || '', salam: r.salam || 'Tuan/Puan,',
    perkara: r.perkara || '', isi: r.isi || '', sk: r.sk || '', cawangan: r.cawangan || '', penyedia: r.penyedia || '', penyemak: r.penyemak || '', status: r.status || 'Draf',
    docUrl: _urlDoc_(r.docid), pdfUrl: _urlFail_(r.pdfid), lampiranUrl: _urlFail_(r.lampiranid), ulasan: r.ulasan || '', emel: r.emel === 'Ya', gunaCop: r.gunacop !== 'Tidak',
    dihantar: r.dihantar || '', disemak: r.disemak || '', dicipta: r.dicipta || '', jenis: r.jenis === 'Memo' ? 'Memo' : 'Surat', programId: r.programid || '', dikemaskini: r.dikemaskini || '' };
}

function getSurat(token) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  const me = _validNama_(s.f.nama), caw = _cawPengguna_(s.f), admin = _isAdmin_(s.f.peranan), tadbir = _isPentadbiran_(s.f);
  const masuk = _table_(_sheetBuat_(SH_MASUK, MASUK_HEADERS)).rows.map(_mapMasuk_)
    .filter(m => tadbir || m.cawangan.indexOf(caw) > -1 || m.pegawai.indexOf(me) > -1).reverse();
  const keluar = _table_(_sheetBuat_(SH_KELUAR, KELUAR_HEADERS)).rows.map(_mapKeluar_)
    .filter(k => admin || tadbir || k.penyedia === me || k.penyemak === me || (k.cawangan === caw && /ketua/i.test(s.f.peranan)) || (k.programId && k.status === 'Diluluskan' && k.penerima.split('\n').indexOf(me) > -1)).reverse();
  const tet = _tetapanSurat_(), em = s.emel;
  return { success: true, masuk: masuk, keluar: keluar, penyemak: _penyemakList_(), bolehDaftar: tadbir, admin: admin, bolehTetapan: _ada_(s.f, 'tetapanSurat'),
    tetapan: { kepala: _kepalaSurat_(tet), adaLogo: !!tet.logoId, lakaranLogo: tet.logoLak || '' },
    saya: { lakaranTtd: tet['ttdLak:' + em] || '', lakaranCop: tet['copLak:' + em] || '' } };
}

// ---------- Surat Masuk (diurus oleh Pentadbiran) ----------
function saveSuratMasuk(token, d, fail) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_isPentadbiran_(s.f)) return { success: false, message: 'Hanya Pentadbiran boleh mendaftar dan mengagih surat masuk.' };
    d = d || {};
    if (!d.perkara || !d.daripada) return { success: false, message: 'Isi perkara dan pengirim.' };
    const sh = _sheetBuat_(SH_MASUK, MASUK_HEADERS), now = new Date().toISOString();
    const caw = (d.cawangan || []).map(_normCaw_).filter(Boolean), peg = (d.pegawai || []).filter(Boolean);
    const rec = { norujukan: _teks_(d.noRujukan || ''), tarikhsurat: _teks_(d.tarikhSurat || ''), tarikhterima: _teks_(d.tarikhTerima || ''), daripada: d.daripada, perkara: d.perkara,
      arahankj: d.arahanKJ || '', arahanoleh: String(d.arahanOleh || 'Ketua Jurutera').trim().slice(0, 120), cawangantindakan: caw.join(', '), pegawaitindakan: peg.join(', '), tarikhakhir: _teks_(d.tarikhAkhir || ''), dikemaskini: now };
    let row = -1, lama = null;
    if (d.id) { row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' }; lama = _mapMasuk_(_rowObj_(sh, row)); }
    if (fail && fail.data) rec.failid = _simpanFail_(fail, 'Surat Masuk', (d.noRujukan ? d.noRujukan + ' - ' : '') + (fail.nama || 'surat'));
    const id = d.id || _newId_('SM');
    if (!lama) { rec.status = caw.length || peg.length ? 'Diagihkan' : 'Baharu'; }
    else if (lama.status === 'Baharu' && (caw.length || peg.length)) rec.status = 'Diagihkan';
    if (row > 0) _writeFields_(sh, row, rec);
    else { rec.id = id; rec.didaftaroleh = _validNama_(s.f.nama); rec.dicipta = now; _appendObj_(sh, rec); }
    // Penerima baharu (ketua cawangan & pegawai yang baru diagihkan) dapat makluman surat; penerima sedia ada hanya dapat RALAT bila arahan atau tarikh akhir berubah.
    const me = _validNama_(s.f.nama), penerimaDari = (c, p) => Array.from(new Set([].concat(...c.map(_ketuaCawangan_), p)));
    const dulu = lama ? penerimaDari(lama.cawangan, lama.pegawai) : [], semua = penerimaDari(caw, peg);
    const baharu = semua.filter(n => dulu.indexOf(n) < 0), sedia = semua.filter(n => dulu.indexOf(n) > -1);
    const akhir = _nd_(d.tarikhAkhir), arahan = String(d.arahanKJ || '').trim(), tkh = t => t ? _fmtDate_(t) : '-';
    const ubah = !lama ? [] : [['tarikh akhir', tkh(lama.tarikhAkhir), tkh(akhir)], ['arahan', lama.arahanKJ.trim() || '-', arahan || '-']].filter(x => x[1] !== x[2]);
    const tajuk = 'Surat masuk untuk tindakan', ralat = ubah.length ? 'RALAT: Perubahan ' + ubah.map(x => x[0]).join('/') : '';
    const mesej = d.perkara + (arahan ? ' | Arahan ' + (d.arahanOleh || 'KJ') + ': ' + arahan : '') + (akhir ? ' | Tarikh akhir: ' + _fmtDate_(akhir) : '');
    const butir = 'Perkara: ' + d.perkara + '\nDaripada: ' + d.daripada + (d.noRujukan ? '\nNo. Rujukan: ' + d.noRujukan : '') + (arahan ? '\nArahan daripada ' + (d.arahanOleh || 'Ketua Jurutera') + ': ' + arahan : '') + (akhir ? '\nTarikh akhir: ' + _fmtDate_(akhir) : '');
    const jemput = l => _hantarEmel_(l, tajuk + ': ' + d.perkara, 'Surat masuk berikut telah diagihkan kepada anda/cawangan anda untuk tindakan.\n\n' + butir, me);
    let sasar = 0, n = 0;
    if (baharu.length) { _notify_(baharu, 'surat', tajuk, mesej, 'tab6', id, me); if (d.emel) { sasar += baharu.length; n += jemput(baharu); } }
    if (sedia.length && ralat) _notify_(sedia, 'surat', ralat, mesej, 'tab6', id, me);
    if (sedia.length && d.emel && d.emelKepada === 'semua') {
      sasar += sedia.length;
      n += !ralat ? jemput(sedia) : _hantarEmel_(sedia, ralat, ralat + '\n\n' + ubah.map(x => '- ' + x[0].charAt(0).toUpperCase() + x[0].slice(1) + ': ' + x[1] + ' ditukar kepada ' + x[2]).join('\n') + '\n\nMaklumat terkini surat:\n\n' + butir, me, { subject: ralat + ' - ' + d.perkara });
    }
    return { success: true, id: id, message: 'Surat masuk disimpan' + (!sasar ? '.' : n ? ' & e-mel dihantar kepada ' + n + ' pegawai.' : ', tetapi e-mel tidak dapat dihantar.') };
  });
}
function kemaskiniSuratMasuk(token, id, status, maklumBalas) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    const sh = _sheetBuat_(SH_MASUK, MASUK_HEADERS), row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
    const m = _mapMasuk_(_rowObj_(sh, row)), me = _validNama_(s.f.nama);
    if (!_isPentadbiran_(s.f) && m.cawangan.indexOf(_cawPengguna_(s.f)) < 0 && m.pegawai.indexOf(me) < 0) return { success: false, message: 'Surat ini bukan untuk tindakan anda.' };
    if (['Diagihkan', 'Dalam Tindakan', 'Selesai'].indexOf(status) < 0) return { success: false, message: 'Status tidak sah.' };
    _writeFields_(sh, row, { status: status, maklumbalas: String(maklumBalas || ''), dikemaskini: new Date().toISOString() });
    if (status === 'Selesai' && m.didaftarOleh && m.didaftarOleh !== me) _notify_([m.didaftarOleh], 'surat', 'Surat masuk selesai', m.perkara + ' (oleh ' + me + ')', 'tab6', id);
    return { success: true };
  });
}
function deleteSuratMasuk(token, id) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_isPentadbiran_(s.f)) return { success: false, message: 'Hanya Pentadbiran boleh memadam surat masuk.' };
    const sh = _sheetBuat_(SH_MASUK, MASUK_HEADERS), row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
    sh.deleteRow(row); return { success: true };
  });
}

// ---------- Surat Keluar ----------
function _p_(body, text, o) {
  o = o || {};
  const p = body.appendParagraph(String(text == null ? '' : text));
  p.setFontFamily('Arial').setFontSize(o.sz || 11).setBold(!!o.b).setSpacingAfter(o.after == null ? 6 : o.after).setSpacingBefore(0).setLineSpacing(1.1).setForegroundColor('#000000');
  if (o.al) p.setAlignment(o.al);
  if (o.ind) p.setIndentStart(o.ind).setIndentFirstLine(o.ind1 == null ? o.ind : o.ind1);
  return p;
}
function _imejMuat_(par, fileId, maxW, maxH) {
  try { const im = par.appendInlineImage(DriveApp.getFileById(fileId).getBlob()); const k = Math.min(maxW / im.getWidth(), maxH / im.getHeight(), 1); im.setWidth(Math.round(im.getWidth() * k)).setHeight(Math.round(im.getHeight() * k)); return true; } catch (e) { return false; }
}
function _hijri_() { try { return new Intl.DateTimeFormat('ms-MY-u-ca-islamic-umalqura', { day: 'numeric', month: 'long', year: 'numeric' }).format(new Date()).replace(/\s*(H|AH|SH)\.?$/i, '') + 'H'; } catch (e) { return ''; } }
const _tarikhPenuh_ = s => { const m = String(_nd_(s) || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Number(m[3]) + ' ' + BULAN_MS[Number(m[2]) - 1] + ' ' + m[1] : String(s || ''); };

// Bina (atau bina semula) Google Doc surat dalam format rasmi. tandatangan = {nama, jawatan, email, cop} jika diluluskan.
function _binaDoc_(k, docId, lulus) {
  if (k.jenis === 'Memo') return _binaMemo_(k, docId, lulus);
  const tet = _tetapanSurat_(), AL = DocumentApp.HorizontalAlignment, SZ = 12;
  const nama = 'Surat Keluar - ' + (k.noRujukan ? k.noRujukan + ' - ' : '') + k.perkara;
  let doc = null;
  if (docId) { try { doc = DocumentApp.openById(docId); doc.getBody().clear(); doc.setName(nama); } catch (e) { doc = null; } }
  if (!doc) { doc = DocumentApp.create(nama); try { DriveApp.getFileById(doc.getId()).moveTo(_folderSurat_('Surat Keluar')); } catch (e) {} }
  const b = doc.getBody();
  b.setMarginTop(54).setMarginBottom(40).setMarginLeft(72).setMarginRight(72);
  const st = {}; st[DocumentApp.Attribute.FONT_FAMILY] = 'Arial'; st[DocumentApp.Attribute.FONT_SIZE] = SZ; b.setAttributes(st);
  const P = (t, o) => _p_(b, t, Object.assign({ sz: SZ, after: 0 }, o || {}));
  const tanpaSempadan = t => { t.setBorderWidth(0); return t; };
  const isiSel = (sel, baris, o) => {
    sel.setPaddingTop(0).setPaddingBottom(0).setPaddingLeft(2).setPaddingRight(2);
    baris.forEach((l, i) => { const pr = i === 0 ? sel.getChild(0).asParagraph() : sel.appendParagraph(' '); pr.setText(String(l || ' ')); pr.setFontFamily('Arial').setFontSize(o.sz(i)).setBold(o.b(i)).setSpacingAfter(0).setSpacingBefore(0).setLineSpacing(1).setForegroundColor('#000000'); });
  };

  // 1. Kepala surat: logo | alamat JKN | hubungan
  const [kiri, kanan] = _kepalaKolum_(_kepalaSurat_(tet));
  const tk = tanpaSempadan(b.insertTable(0, [['', '', '']]));
  const r0 = tk.getRow(0);
  r0.getCell(0).setWidth(100); r0.getCell(1).setWidth(150); r0.getCell(2).setWidth(200);
  r0.getCell(0).setPaddingLeft(0).setPaddingRight(4);
  if (tet.logoId) _imejMuat_(r0.getCell(0).getChild(0).asParagraph(), tet.logoId, 92, 74);
  isiSel(r0.getCell(1), kiri, { sz: i => i < 2 ? 9 : 8, b: i => i < 2 });
  isiSel(r0.getCell(2), kanan, { sz: () => 6.5, b: () => false });
  const garis = b.getChild(1).asParagraph(); garis.setSpacingAfter(6); garis.appendHorizontalRule();

  // 2. Ruj. Kami / Tarikh / Hijrah (blok kanan)
  const tr = tanpaSempadan(b.appendTable([['', 'Ruj Kami', ': ' + (k.noRujukan || '')], ['', 'Tarikh', ': ' + _tarikhPenuh_(k.tarikh)], ['', '', '  ' + _hijriBT_(k.tarikh)]]));
  for (let i = 0; i < 3; i++) { const rw = tr.getRow(i); rw.getCell(0).setWidth(215); rw.getCell(1).setWidth(62); for (let j = 0; j < 3; j++) isiSel(rw.getCell(j), [rw.getCell(j).getText()], { sz: () => 11, b: () => false }); }
  P(''); P('');

  // 3. Penerima
  const edaran = /senarai\s+edaran/i.test(String(k.penerima || ''));
  String(k.penerima || '').split('\n').forEach(l => { if (l.trim()) P(l, { b: true }); });
  if (!edaran) String(k.alamat || '').split('\n').forEach(l => { if (l.trim()) P(l); });
  P('');
  if (k.up) { P('(u.p.: ' + k.up + ')'); P(''); }
  P(k.salam || 'Tuan/Puan,'); P('');

  // 4. Perkara: baris pertama huruf besar; baris seterusnya (cth. No. Kontrak) tebal seperti ditaip
  const pk = String(k.perkara || '').split(/\n|\s\|\s/).map(x => x.trim()).filter(Boolean);
  pk.forEach((l, i) => { P(i === 0 ? l.toUpperCase() : l, { b: true, al: AL.JUSTIFY }); P(''); });

  // 5. Isi: perenggan pertama tanpa nombor, seterusnya 2., 3., ...; perenggan penutup "Kerjasama..." tanpa nombor
  _perenggan_(k.isi).forEach(x => { if (x.blok) P(x.t, { ind: 54 }); else P(x.n ? x.n + '.\t' + x.t : x.t, { al: AL.JUSTIFY }); P(''); });
  P('Sekian, terima kasih.'); P('');
  P('“MALAYSIA MADANI”', { b: true });
  P('“BERKHIDMAT UNTUK NEGARA”', { b: true }); P('');
  P('Saya yang menjalankan amanah,');
  const sp = P('');
  let ada = false;
  if (lulus) {
    const em = String(lulus.email || '').toLowerCase();
    if (tet['ttdId:' + em]) ada = _imejMuat_(sp, tet['ttdId:' + em], 150, 70) || ada;
    if (lulus.cop && tet['copId:' + em]) { sp.appendText('     '); ada = _imejMuat_(sp, tet['copId:' + em], 160, 80) || ada; }
  }
  if (!ada) { P(''); P(''); }
  P('(' + String(k.penyemak || 'NAMA PENANDATANGAN').toUpperCase() + ')', { b: true });
  const pen = _pegawaiSemua_().find(x => _validNama_(x.nama) === k.penyemak);
  _blokJawatan_(pen, k.penyemak, !!lulus).forEach(l => P(l));
  if (String(k.sk || '').trim()) {
    P(''); P(''); P('s.k.:'); P('');
    String(k.sk).split('\n').forEach(l => P(l.trim()));
  }

  // 6. Senarai edaran (muka surat baharu) jika penerima "SEPERTI SENARAI EDARAN"
  if (edaran && String(k.alamat || '').trim()) {
    b.appendPageBreak();
    P('SENARAI EDARAN', { b: true });
    String(k.alamat).split('\n').forEach(l => P(l.trim()));
  }

  // 7. Kaki surat rasmi
  try {
    const f = doc.getFooter() || doc.addFooter(); f.clear();
    const f0 = f.getChild(0).asParagraph(); f0.appendHorizontalRule();
    const f1 = f.appendParagraph('Kami Sedia Membantu'); f1.setAlignment(AL.CENTER).setFontFamily('Arial').setFontSize(13).setBold(true).setForegroundColor('#1F3864').setSpacingAfter(0);
    const f2 = f.appendParagraph('Penyayang . Profesionalisme . Kerja Berpasukan'); f2.setAlignment(AL.CENTER).setFontFamily('Arial').setFontSize(7.5).setBold(true).setForegroundColor('#2E75B6').setSpacingAfter(0);
  } catch (e) {}
  doc.saveAndClose();
  return doc.getId();
}
// Memo dalaman BPKj ikut contoh rasmi: logo di tengah, tajuk, "M E M O", jadual Kepada/Daripada/Tarikh/Salinan/Ruj/Perkara.
function _binaMemo_(k, docId, lulus) {
  const tet = _tetapanSurat_(), AL = DocumentApp.HorizontalAlignment, SZ = 12;
  const nama = 'Memo - ' + (k.noRujukan ? k.noRujukan + ' - ' : '') + k.perkara;
  let doc = null;
  if (docId) { try { doc = DocumentApp.openById(docId); doc.getBody().clear(); doc.setName(nama); } catch (e) { doc = null; } }
  if (!doc) { doc = DocumentApp.create(nama); try { DriveApp.getFileById(doc.getId()).moveTo(_folderSurat_('Surat Keluar')); } catch (e) {} }
  try { const f = doc.getFooter(); if (f) f.clear(); } catch (e) {}
  const b = doc.getBody();
  b.setMarginTop(30).setMarginBottom(40).setMarginLeft(72).setMarginRight(72);
  const st = {}; st[DocumentApp.Attribute.FONT_FAMILY] = 'Arial'; st[DocumentApp.Attribute.FONT_SIZE] = SZ; b.setAttributes(st);
  const P = (t, o) => _p_(b, t, Object.assign({ sz: SZ, after: 0 }, o || {}));
  const p0 = b.getChild(0).asParagraph(); p0.setAlignment(AL.CENTER).setSpacingAfter(0);
  if (tet.logoId) _imejMuat_(p0, tet.logoId, 90, 72);
  P('KEMENTERIAN KESIHATAN MALAYSIA', { sz: 5.5, b: true, al: AL.CENTER });
  P('JABATAN KESIHATAN NEGERI PULAU PINANG', { sz: 5.5, b: true, al: AL.CENTER }); P('');
  const kp = !!k.programId; // memo keluar pejabat (dari tab Program) ikut contoh formatnya sendiri
  const tajuk = ['JABATAN KESIHATAN NEGERI PULAU PINANG', 'BAHAGIAN PERKHIDMATAN KEJURUTERAAN']; if (kp) tajuk.reverse();
  tajuk.forEach(l => P(l, { b: true, al: AL.CENTER })); P('', { sz: 6 });
  P('M E M O', { sz: 20, b: true, al: AL.CENTER }); P('', { sz: 6 });

  const kpd = String(k.penerima || '').split('\n').map(x => x.trim()).filter(Boolean);
  const kepada = kp ? kpd.join('\n') || ' ' : kpd.length > 1 ? kpd.map((x, i) => /^\d+\)/.test(x) ? x : (i + 1) + ') ' + x).join('\n') : (kpd[0] || ' ');
  const sk = String(k.sk || '').split('\n').map(x => x.trim()).filter(Boolean).join('\n') || ' ';
  // Dua jadual bertindan (Docs tidak menyokong gabung sel): 4 lajur untuk Kepada/Daripada, 2 lajur untuk Ruj/Perkara.
  const gaya = (t, lebar, tebal) => {
    t.setBorderWidth(0.75).setBorderColor('#000000');
    for (let r = 0; r < t.getNumRows(); r++) {
      const rw = t.getRow(r);
      for (let c = 0; c < rw.getNumCells(); c++) {
        const cl = rw.getCell(c); cl.setWidth(lebar[c]).setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(4).setPaddingRight(4).setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
        for (let n = 0; n < cl.getNumChildren(); n++) {
          const pr = cl.getChild(n).asParagraph();
          pr.setFontFamily('Arial').setFontSize(10.5).setBold(!!tebal(r, c)).setSpacingAfter(0).setLineSpacing(1).setForegroundColor('#000000');
          if (tebal(r, c) && c === 1) pr.setAlignment(AL.JUSTIFY);
        }
      }
    }
  };
  const pen = _pegawaiSemua_().find(x => _validNama_(x.nama) === k.penyemak);
  gaya(b.appendTable([['Kepada', kepada, 'Tarikh', _tarikhPenuh_(k.tarikh) || ' '], ['Daripada', (kp ? _jawatanMemo_(pen, k.penyemak) : k.penyemak) || ' ', 'Salinan Kepada', sk]]), [70, 190, 70, 120], () => false);
  const t2 = b.appendTable([['Ruj. Kami', k.noRujukan || ' '], ['Perkara', String(k.perkara || ' ').split(/\s\|\s/).join('\n').toUpperCase()]]);
  gaya(t2, [70, 380], r => r === 1);
  try { const antara = t2.getPreviousSibling(); if (antara && antara.getType() === DocumentApp.ElementType.PARAGRAPH && !antara.asParagraph().getText()) antara.asParagraph().setFontSize(1).setSpacingAfter(0).setSpacingBefore(0).setLineSpacing(0.5); } catch (e) {}
  P('');
  P(k.salam || 'Tuan/Puan,'); P('');
  _perenggan_(k.isi, true).forEach(x => { if (x.blok) { const pr = P(x.t, { ind: 54 }); if (kp) _tebalLabel_(pr); } else P(x.n ? x.n + '.\t' + x.t : x.t, { al: AL.JUSTIFY }); P(''); });
  P(kp ? 'Sekian, terima kasih.' : 'Sekian.'); P('');
  if (kp) P('“MALAYSIA MADANI”', { b: true });
  P('“BERKHIDMAT UNTUK NEGARA”', { b: true }); P('');
  P('Saya yang menjalankan amanah,');
  const sp = P('');
  let ada = false;
  if (lulus) {
    const em = String(lulus.email || '').toLowerCase();
    if (tet['ttdId:' + em]) ada = _imejMuat_(sp, tet['ttdId:' + em], 150, 70) || ada;
    if (lulus.cop && tet['copId:' + em]) { sp.appendText('     '); ada = _imejMuat_(sp, tet['copId:' + em], 160, 80) || ada; }
  }
  if (!ada) { P(''); P(''); }
  P('(' + String(k.penyemak || 'NAMA PENANDATANGAN').toUpperCase() + ')', { b: true });
  if (pen && String(pen.tel || '').trim()) P((kp ? '☎ : ' : '☎ ') + String(pen.tel).trim(), { sz: kp ? SZ : 9 });
  if (pen && String(pen.email || '').trim()) P((kp ? '✉ : ' : '✉ ') + String(pen.email).trim(), { sz: kp ? SZ : 9 });
  doc.saveAndClose();
  return doc.getId();
}
// "Daripada" dalam memo keluar pejabat ialah jawatan penandatangan, bukan nama.
function _jawatanMemo_(pen, nama) {
  if (!pen) return '';
  if (/ketua jurutera/i.test(pen.peranan || '')) return 'Ketua Jurutera Negeri';
  if (_penggantiKJHariIni_() === nama) return 'Pemangku Ketua Jurutera Negeri';
  return String(pen.jawatan || '').trim() || 'Ketua Cawangan';
}
function _tebalLabel_(par) {
  const t = par.editAsText(), re = /(^|[\r\n])([^\t\r\n:]+)\t:/g, s = par.getText(); let x;
  while ((x = re.exec(s))) { const a = x.index + x[1].length; t.setBold(a, a + x[2].length - 1, true); }
}
// Pecahan perenggan rasmi: [{n: nombor atau 0, t: teks}]
// Baris blok berinden: "Label   : nilai" jadi "Label<tab>: nilai"; baris sambungan tanpa ":" dijajarkan selepas ": ".
function _blokBaris_(x) { return x.split('\n').map((l, i) => { const t = l.trim(); return /[ \t]{2,}:|^\S+\s*:/.test(t) || i === 0 ? t.replace(/[ \t]{2,}:[ \t]*/, '\t: ') : '\t\t  ' + t; }).join('\n'); }
function _perenggan_(isi, memo) {
  // Blok yang dimulakan dengan ruang/tab (cth. Tarikh/Masa/Tempat) dikekalkan sebagai blok berinden tanpa nombor.
  const per = String(isi || '').replace(/\r/g, '').split(/\n[ \t]*\n/).filter(x => x.trim()).map(x => /^[ \t]/.test(x)
    ? { blok: true, t: _blokBaris_(x) }
    : { blok: false, t: x.trim().replace(/^\d{1,2}\.\s+/, '') });
  if (per.length && /^sekian[\s,.]*(terima kasih)?[.\s]*$/i.test(per[per.length - 1].t)) per.pop();
  if (!per.length || per[0].blok || !/^dengan (segala )?hormat/i.test(per[0].t)) per.unshift({ blok: false, t: memo ? 'Dengan segala hormatnya, merujuk kepada perkara tersebut di atas.' : 'Dengan segala hormatnya saya merujuk perkara di atas.' });
  const akhir = per[per.length - 1], tutup = per.length > 2 && !akhir.blok && /^(kerjasama|segala kerjasama|perhatian|sebarang pertanyaan|jasa baik)/i.test(akhir.t);
  let n = 1;
  return per.map((x, i) => ({ n: i === 0 || x.blok || (tutup && i === per.length - 1) ? 0 : ++n, t: x.t, blok: x.blok }));
}
function _blokJawatan_(pen, nama, lulus) {
  if (!pen) return [];
  const BP = 'Bahagian Perkhidmatan Kejuruteraan', JKN = 'Jabatan Kesihatan Negeri Pulau Pinang';
  if (lulus && !/ketua jurutera/i.test(pen.peranan || '') && _penggantiKJHariIni_() === nama) return ['Pemangku Ketua Jurutera Negeri', BP, 'b.p. Pengarah Kesihatan Negeri', JKN];
  if (/ketua jurutera/i.test(pen.peranan || '')) return ['Ketua Jurutera Negeri', BP, 'b.p. Pengarah Kesihatan Negeri', JKN];
  if (/menanggung/i.test(pen.peranan || '')) return [pen.jawatan || '', 'Menanggung Tugas Ketua Cawangan', _normCaw_(pen.cawangan), BP, JKN].filter(Boolean);
  return [pen.jawatan || 'Ketua Cawangan', _normCaw_(pen.cawangan), BP, JKN].filter(Boolean);
}

function saveSuratKeluar(token, d, lampiran) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    d = d || {};
    if (!d.perkara || !d.penerima) return { success: false, message: 'Isi penerima dan perkara.' };
    const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), now = new Date().toISOString(), me = _validNama_(s.f.nama);
    let row = -1, lama = null;
    if (d.id) {
      row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
      lama = _rowObj_(sh, row);
      if (lama.penyedia !== me && !_isAdmin_(s.f.peranan)) return { success: false, message: 'Hanya penyedia surat boleh mengubahnya.' };
      if (lama.status === 'Diluluskan') return { success: false, message: 'Surat yang sudah diluluskan tidak boleh diubah.' };
      if (lama.programid) return { success: false, message: 'Memo keluar pejabat hanya boleh diubah dari tab Program.' };
    }
    const rec = { norujukan: _teks_(d.noRujukan || ''), tarikh: _teks_(d.tarikh || Utilities.formatDate(new Date(), TZ_MY, 'yyyy-MM-dd')), penerima: d.penerima, alamat: d.alamat || '', up: d.up || '',
      salam: d.salam || 'Tuan/Puan,', perkara: d.perkara, isi: d.isi || '', sk: d.sk || '', jenis: d.jenis === 'Memo' ? 'Memo' : 'Surat', penyemak: d.penyemak || '', gunacop: d.gunaCop === false ? 'Tidak' : 'Ya', dikemaskini: now };
    if (lampiran && lampiran.data) rec.lampiranid = _simpanFail_(lampiran, 'Surat Keluar', 'Lampiran - ' + (lampiran.nama || d.perkara));
    const k = _mapKeluar_(Object.assign({}, lama || {}, rec));
    rec.docid = _binaDoc_(k, lama ? lama.docid : '', null);
    let id = d.id;
    if (row > 0) { if (lama.status === 'Dikembalikan') rec.status = 'Draf'; _writeFields_(sh, row, rec); }
    else { id = _newId_('SK'); Object.assign(rec, { id: id, cawangan: _cawPengguna_(s.f), penyedia: me, status: 'Draf', dicipta: now }); _appendObj_(sh, rec); }
    return { success: true, id: id, docUrl: _urlDoc_(rec.docid) };
  });
}
function hantarSemakan(token, id, penyemak, emel) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
    const r = _rowObj_(sh, row), me = _validNama_(s.f.nama);
    if (r.penyedia !== me && !_isAdmin_(s.f.peranan)) return { success: false, message: 'Hanya penyedia surat boleh menghantar untuk semakan.' };
    if (r.status === 'Diluluskan') return { success: false, message: 'Surat ini sudah diluluskan.' };
    if (r.programid) return { success: false, message: 'Memo keluar pejabat hanya boleh dihantar dari tab Program.' };
    if (!_penyemakList_().some(p => p.nama === penyemak)) return { success: false, message: 'Pilih penyemak (Ketua Cawangan atau Ketua Jurutera).' };
    _writeFields_(sh, row, { penyemak: penyemak, status: 'Menunggu Semakan', emel: emel ? 'Ya' : 'Tidak', dihantar: new Date().toISOString(), ulasan: '' });
    const k = _mapKeluar_(Object.assign(r, { penyemak: penyemak }));
    _binaDoc_(k, r.docid, null);
    _notify_([penyemak], 'surat', 'Surat keluar menunggu semakan anda', k.perkara + ' (oleh ' + r.penyedia + ')', 'tab6', id);
    if (emel) _hantarEmel_([penyemak], 'Surat keluar menunggu semakan: ' + k.perkara, r.penyedia + ' menghantar surat keluar untuk semakan dan tandatangan anda.\n\nPerkara: ' + k.perkara + '\nPenerima: ' + k.penerima + '\nDraf: ' + _urlDoc_(r.docid), me);
    return { success: true };
  });
}
function semakSurat(token, id, keputusan, ulasan, gunaCop) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    return _putusSemak_(id, { nama: _validNama_(s.f.nama), emel: s.emel }, keputusan, ulasan, gunaCop);
  });
}
// Teras kelulusan: digunakan oleh semakan dalam EngHub dan halaman pengesahan dari e-mel. siapa = {nama, emel} pegawai yang sudah dikenal pasti.
function _putusSemak_(id, siapa, keputusan, ulasan, gunaCop, versi) {
  const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
  const r = _rowObj_(sh, row), me = siapa.nama, k = _mapKeluar_(r), now = new Date().toISOString();
  if (r.penyemak !== me) return { success: false, message: 'Hanya penyemak yang dipilih boleh menyemak surat ini.' };
  if (r.status !== 'Menunggu Semakan') return { success: false, message: 'Surat ini tidak menunggu semakan.' };
  if (versi != null && versi !== k.dikemaskini) return { success: false, message: 'Memo ini telah diubah selepas anda membukanya. Muat semula halaman untuk melihat versi terkini.' };
  const memoKP = !!k.programId, jn = memoKP ? 'Memo keluar pejabat' : 'Surat keluar', emel = k.emel || memoKP;
  if (keputusan === 'Lulus') {
    if (memoKP) gunaCop = false;
    if (!_tetapanSurat_()['ttdId:' + siapa.emel]) return { success: false, message: 'Muat naik tandatangan anda dahulu (menu Tandatangan & Cop).' };
    const docId = _binaDoc_(k, r.docid, { email: siapa.emel, cop: gunaCop !== false });
    const pdf = DriveApp.getFileById(docId).getAs('application/pdf').setName(memoKP ? _namaPdfMemo_(k) : 'Surat Keluar - ' + (k.noRujukan || id) + '.pdf');
    const pdfId = _folderSurat_('Surat Keluar').createFile(pdf).getId();
    _writeFields_(sh, row, { status: 'Diluluskan', docid: docId, pdfid: pdfId, ulasan: String(ulasan || ''), disemak: now, gunacop: gunaCop === false ? 'Tidak' : 'Ya' });
    _notify_([r.penyedia], 'surat', jn + (memoKP ? ' disahkan' : ' diluluskan'), k.perkara + ' (oleh ' + me + ')', 'tab6', id);
    if (emel) _hantarEmel_([r.penyedia], jn + (memoKP ? ' disahkan: ' : ' diluluskan: ') + k.perkara, jn + ' anda telah ' + (memoKP ? 'disahkan' : 'diluluskan') + ' dan ditandatangani oleh ' + me + '.\n\nPerkara: ' + k.perkara + '\nPDF: ' + (memoKP ? 'dilampirkan bersama e-mel ini' : _urlFail_(pdfId)) + (ulasan ? '\nUlasan: ' + ulasan : ''), me, memoKP ? { attachments: [pdf] } : null);
    return { success: true, pdfUrl: _urlFail_(pdfId) };
  }
  if (!String(ulasan || '').trim()) return { success: false, message: 'Nyatakan ulasan untuk pembetulan.' };
  _writeFields_(sh, row, { status: 'Dikembalikan', ulasan: String(ulasan), disemak: now });
  _notify_([r.penyedia], 'surat', jn + ' dikembalikan untuk pembetulan', k.perkara + ': ' + ulasan, 'tab6', id);
  if (emel) _hantarEmel_([r.penyedia], jn + ' perlu pembetulan: ' + k.perkara, me + ' mengembalikan ' + jn.toLowerCase() + ' anda untuk pembetulan.\n\nPerkara: ' + k.perkara + '\nUlasan: ' + ulasan + (memoKP ? '\n\nBuka tab Program atau Surat dalam EngHub untuk membetulkan dan menghantar semula.' : '\nDraf: ' + _urlDoc_(r.docid)), me);
  return { success: true };
}
function deleteSuratKeluar(token, id) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id); if (row < 0) return { success: false, message: 'Surat tidak dijumpai.' };
    const r = _rowObj_(sh, row);
    if (r.penyedia !== _validNama_(s.f.nama) && !_isAdmin_(s.f.peranan)) return { success: false, message: 'Tiada kebenaran.' };
    if (r.status === 'Diluluskan' && !_isAdmin_(s.f.peranan)) return { success: false, message: 'Surat yang sudah diluluskan hanya boleh dipadam oleh pentadbir.' };
    if (r.docid) { try { DriveApp.getFileById(r.docid).setTrashed(true); } catch (e) {} }
    sh.deleteRow(row); return { success: true };
  });
}

// ---------- Memo keluar pejabat (dari tab Program) ----------
// Disimpan sebagai Memo dalam Surat Keluar dengan Program ID, jadi senarai, semakan dan notifikasi sedia ada terus digunakan.
const _namaPdfMemo_ = k => 'Memo Keluar Pejabat - ' + k.perkara.replace(/[\\\/:*?"<>|\n]+/g, ' ').slice(0, 90).trim() + '.pdf';
function hantarMemoProgram(token, d) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    d = d || {};
    const me = _validNama_(s.f.nama), admin = _isAdmin_(s.f.peranan), now = new Date().toISOString();
    const shM = _sheet_(SHEETS.MESYUARAT), rm = shM ? _findRow_(shM, d.programId) : -1;
    if (rm < 0) return { success: false, message: 'Program tidak dijumpai.' };
    const m = _mapMeeting_(_rowObj_(shM, rm));
    if (!admin && m.pencipta !== me && _invitedNames_(m.pegawaiTerlibat).indexOf(me) < 0) return { success: false, message: 'Hanya pegawai yang terlibat dalam program ini boleh menjana memo.' };
    const sah = _pegawaiSemua_().map(p => _validNama_(p.nama)), hadir = Array.from(new Set(d.pegawai || [])).filter(n => sah.indexOf(n) > -1);
    if (!hadir.length) return { success: false, message: 'Tandakan sekurang-kurangnya seorang pegawai yang hadir.' };
    if (!String(d.perkara || '').trim() || !String(d.isi || '').trim()) return { success: false, message: 'Isi perkara dan kandungan memo.' };
    const pen = _penyemakList_().find(p => p.nama === d.penyemak);
    if (!pen) return { success: false, message: 'Pilih Ketua Cawangan atau Ketua Jurutera untuk mengesahkan memo.' };
    if (!/jurutera/i.test(pen.peranan) && (pen.nama === me || hadir.indexOf(pen.nama) > -1)) return { success: false, message: 'Ketua Cawangan yang turut keluar pejabat tidak boleh mengesahkan memo sendiri. Pilih Ketua Jurutera.' };
    const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS); let row = -1, lama = null;
    if (d.id) {
      row = _findRow_(sh, d.id); if (row < 0) return { success: false, message: 'Memo tidak dijumpai.' };
      lama = _rowObj_(sh, row);
      if (lama.programid !== d.programId) return { success: false, message: 'Memo ini bukan untuk program tersebut.' };
      if (lama.penyedia !== me && !admin) return { success: false, message: 'Hanya pemohon boleh mengubah memo ini.' };
      if (lama.status === 'Diluluskan') return { success: false, message: 'Memo yang sudah disahkan tidak boleh diubah.' };
    }
    const rec = { norujukan: _teks_(d.noRujukan || ''), tarikh: _teks_(_nd_(d.tarikh) || _hariIni_()), penerima: hadir.join('\n'), alamat: '', up: '', salam: 'Tuan/Puan,', perkara: _teks_(String(d.perkara).trim()), isi: String(d.isi),
      sk: _teks_(d.sk || ''), jenis: 'Memo', programid: d.programId, penyemak: pen.nama, gunacop: 'Tidak', emel: 'Ya', status: 'Menunggu Semakan', ulasan: '', dihantar: now, dikemaskini: now };
    const id = lama ? d.id : _newId_('SK'), pemohon = lama ? lama.penyedia : me;
    if (!lama) Object.assign(rec, { id: id, cawangan: _cawPengguna_(s.f), penyedia: me, dicipta: now });
    const k = _mapKeluar_(Object.assign({}, lama || {}, rec, { norujukan: d.noRujukan || '', tarikh: _nd_(d.tarikh) || _hariIni_(), perkara: String(d.perkara).trim(), sk: d.sk || '' }));
    rec.docid = _binaDoc_(k, lama ? lama.docid : '', null);
    if (lama) _writeFields_(sh, row, rec); else _appendObj_(sh, rec);
    _notify_([pen.nama], 'surat', 'Memo keluar pejabat menunggu pengesahan anda', k.perkara + ' (oleh ' + pemohon + ')', 'tab6', id);
    const dihantar = _emelSahMemo_(k, id, pen, m, pemohon);
    return { success: true, id: id, message: dihantar ? 'Memo dihantar kepada ' + pen.nama + ' melalui e-mel untuk pengesahan.' : 'Memo disimpan dan ' + pen.nama + ' dimaklumkan dalam EngHub, tetapi e-mel tidak dapat dihantar.' };
  });
}
const _escH_ = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
// E-mel kepada KC/KJ dengan butang ke halaman pengesahan. Tiada kelulusan berlaku hanya dengan membuka pautan.
function _emelSahMemo_(k, id, pen, m, pemohon) {
  const url = _appUrl_() + '?sah=' + encodeURIComponent(id);
  const tkh = _fmtDate_(m.tarikh) + (m.tarikhTamat && m.tarikhTamat !== m.tarikh ? ' hingga ' + _fmtDate_(m.tarikhTamat) : '');
  const info = [['Pemohon', pemohon], ['Perkara', k.perkara], ['Tarikh', tkh], ['Masa', m.masa || '-'], ['Tempat', m.lokasi || '-'], ['Pegawai hadir', k.penerima.split('\n').join(', ')]];
  try {
    if (!pen.email || pen.email.indexOf('@') < 0) return false;
    _mel_({ to: pen.email, subject: APP_NAME + ': Pengesahan memo keluar pejabat - ' + k.perkara.replace(/\s+/g, ' ').slice(0, 120),
      body: 'Salam ' + pen.nama + ',\n\n' + pemohon + ' memohon pengesahan memo keluar pejabat.\n\n' + info.map(x => x[0] + ': ' + x[1]).join('\n') + '\n\nSemak dan sahkan memo: ' + url,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1f2937;max-width:560px"><p>Salam ' + _escH_(pen.nama) + ',</p><p><b>' + _escH_(pemohon) + '</b> memohon pengesahan memo keluar pejabat.</p><table cellpadding="6" style="border-collapse:collapse;font-size:14px">' +
        info.map(x => '<tr><td style="color:#6b7280;vertical-align:top;white-space:nowrap">' + x[0] + '</td><td>' + _escH_(x[1]) + '</td></tr>').join('') +
        '</table><p style="margin:22px 0"><a href="' + _escH_(url) + '" style="background:#0f766e;color:#fff;text-decoration:none;font-weight:bold;padding:12px 22px;border-radius:8px;display:inline-block">Semak &amp; Sahkan Memo</a></p><p style="color:#6b7280;font-size:12px">Buka dengan akaun Google MOH anda (' + _escH_(pen.email) + '). Tandatangan digital anda dimasukkan ke dalam memo hanya selepas anda menandakan pengesahan.</p></div>' }, pemohon);
    return true;
  } catch (e) { console.error('E-mel memo gagal: ' + e.message); return false; }
}
// Pegawai dikenal pasti melalui akaun Google MOH yang sedang log masuk, bukan melalui pautan.
function _siapaGoogle_() {
  let em = ''; try { em = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (e) {}
  const f = em ? _cariPegawaiEmel_(em) : null;
  return { emel: em, nama: f ? _validNama_(f.nama || f.name) : '' };
}
function sahkanMemo(id, versi, keputusan, ulasan) {
  return _withLock_(() => {
    const u = _siapaGoogle_(); if (!u.nama) return { success: false, message: 'Akaun Google MOH anda tidak dapat dikenal pasti.' };
    const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id);
    if (row < 0 || !_rowObj_(sh, row).programid) return { success: false, message: 'Memo tidak dijumpai.' };
    return _putusSemak_(id, u, keputusan === 'Lulus' ? 'Lulus' : 'Kembalikan', ulasan, false, String(versi || ''));
  });
}
function _halamanSah_(id) {
  const u = _siapaGoogle_(), sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id), r = row > 0 ? _rowObj_(sh, row) : null;
  const papar = isi => HtmlService.createHtmlOutput(_kulitSah_(isi)).setTitle('Pengesahan Memo · ' + APP_NAME).setFaviconUrl(LAUNCHER_URL + 'favicon-32.png').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  const mesej = (t, b) => papar('<div class="kad tgh"><h2>' + t + '</h2><p>' + b + '</p><a class="btn" target="_top" href="' + _escH_(_appUrl_()) + '">Buka EngHub</a></div>');
  if (!u.nama || !r || !r.programid || r.penyemak !== u.nama) return mesej('Memo tidak dapat dipaparkan', (u.emel ? 'Anda log masuk sebagai <b>' + _escH_(u.emel) + '</b>. ' : 'Akaun Google anda tidak dapat dikenal pasti. ') + 'Memo ini hanya boleh dibuka oleh KC atau KJ yang dipilih untuk mengesahkannya. Anda juga boleh log masuk ke EngHub dan mengesahkannya di menu Surat &gt; Surat Keluar.');
  const k = _mapKeluar_(r);
  if (k.status === 'Diluluskan') return mesej('Memo sudah disahkan', 'Memo <b>' + _escH_(k.perkara) + '</b> telah disahkan dan ditandatangani.');
  if (k.status !== 'Menunggu Semakan') return mesej('Memo tidak menunggu pengesahan', 'Memo ini telah dikembalikan kepada pemohon untuk pembetulan.');
  const tet = _tetapanSurat_(), lak = tet['ttdLak:' + u.emel] || '', ada = !!tet['ttdId:' + u.emel];
  const pen = _pegawaiSemua_().find(x => _validNama_(x.nama) === k.penyemak) || {}, br = t => _escH_(t).replace(/\n/g, '<br>');
  const isi = _perenggan_(k.isi, true).map(x => x.blok ? '<table class="bk">' + x.t.split('\n').map(l => { const a = l.trim().split(/\t?: /); return '<tr><td><b>' + _escH_(a.length > 1 ? a[0].trim() : '') + '</b></td><td>' + (a.length > 1 ? ':' : '') + '</td><td>' + _escH_(a.length > 1 ? a.slice(1).join(': ') : a[0]) + '</td></tr>'; }).join('') + '</table>' : '<p>' + (x.n ? x.n + '.&emsp;&emsp;' : '') + br(x.t) + '</p>').join('');
  return papar('<div class="kad"><h2>Pengesahan memo keluar pejabat</h2><p class="kecil">Dimohon oleh <b>' + _escH_(k.penyedia) + '</b></p></div>' +
    '<div class="kertas">' + (tet.logoLak ? '<img class="logo" src="' + _escH_(tet.logoLak) + '" alt="">' : '') + '<div class="kp">BAHAGIAN PERKHIDMATAN KEJURUTERAAN<br>JABATAN KESIHATAN NEGERI PULAU PINANG</div><h1>M E M O</h1>' +
    '<table class="tb"><tr><td>Kepada</td><td>' + br(k.penerima) + '</td></tr><tr><td>Tarikh</td><td>' + _tarikhPenuh_(k.tarikh) + '</td></tr><tr><td>Daripada</td><td>' + _escH_(_jawatanMemo_(pen, k.penyemak)) + '</td></tr><tr><td>Salinan Kepada</td><td>' + br(k.sk) + '</td></tr><tr><td>Ruj. Kami</td><td>' + _escH_(k.noRujukan) + '</td></tr><tr><td><b>Perkara</b></td><td><b>' + _escH_(k.perkara.toUpperCase()) + '</b></td></tr></table>' +
    '<p>' + _escH_(k.salam) + '</p>' + isi + '<p>Sekian, terima kasih.</p><p><b>“MALAYSIA MADANI”<br>“BERKHIDMAT UNTUK NEGARA”</b></p><p>Saya yang menjalankan amanah,</p><div class="ttd"><img id="ttd" hidden src="' + _escH_(lak) + '" alt="Tandatangan"><span id="belum">Tandatangan dipaparkan di sini selepas anda menandakan pengesahan</span></div><b>(' + _escH_(k.penyemak.toUpperCase()) + ')</b></div>' +
    '<div class="kad" id="tindakan">' + (ada ? '<label class="tik"><input type="checkbox" id="tik"><span>Saya mengesahkan memo ini dan membenarkan tandatangan digital saya dimasukkan.</span></label><button class="btn" id="lulus" disabled>Sahkan &amp; Tandatangan</button>'
      : '<p class="ralat">Tandatangan digital anda belum disimpan. Buka EngHub &gt; Surat &gt; Tandatangan &amp; Cop dahulu, kemudian muat semula halaman ini.</p><a class="btn" target="_blank" href="' + _escH_(_appUrl_()) + '">Buka EngHub</a>') +
    '<details><summary>Kembalikan untuk pembetulan</summary><textarea id="ulasan" rows="3" placeholder="Nyatakan apa yang perlu dibetulkan"></textarea><button class="btn btn2" id="balik">Kembalikan kepada pemohon</button></details><p class="ralat" id="ralat" role="alert"></p></div>' +
    '<script>(function(){var D=' + JSON.stringify({ id: k.id, v: k.dikemaskini, p: k.penyedia }).replace(/</g, '\\u003c') + ',g=function(i){return document.getElementById(i)},t=g("tik"),l=g("lulus");' +
    'if(t)t.onchange=function(){l.disabled=!t.checked;g("ttd").hidden=!t.checked;g("belum").hidden=t.checked};' +
    'function hantar(b,kep,u){var lama=b.textContent;b.disabled=true;b.textContent="Memproses...";g("ralat").textContent="";var gagal=function(m){b.disabled=false;b.textContent=lama;g("ralat").textContent=m};' +
    'google.script.run.withFailureHandler(function(e){gagal("Ralat: "+(e.message||e))}).withSuccessHandler(function(r){if(!r||!r.success)return gagal((r&&r.message)||"Gagal.");' +
    'var x=g("tindakan");x.textContent="";var h=document.createElement("h2");h.textContent=kep==="Lulus"?"Memo telah disahkan":"Memo telah dikembalikan";var p=document.createElement("p");p.textContent="Makluman telah dihantar kepada "+D.p+" melalui e-mel dan notifikasi EngHub.";x.appendChild(h);x.appendChild(p);if(r.pdfUrl){var a=document.createElement("a");a.className="btn";a.target="_blank";a.href=r.pdfUrl;a.textContent="Lihat PDF";x.appendChild(a)}}).sahkanMemo(D.id,D.v,kep,u)}' +
    'if(l)l.onclick=function(){if(t.checked)hantar(l,"Lulus","")};g("balik").onclick=function(){var u=g("ulasan").value.trim();if(!u){g("ralat").textContent="Nyatakan ulasan pembetulan.";return}hantar(g("balik"),"Kembalikan",u)}})()</script>');
}
function _kulitSah_(isi) {
  return '<!DOCTYPE html><html lang="ms"><head><meta charset="utf-8"><base target="_top"><style>*{box-sizing:border-box}[hidden]{display:none!important}body{margin:0;background:#eef1f5;color:#111827;font:15px/1.5 Arial,sans-serif;padding:16px}.kad,.kertas{max-width:720px;margin:0 auto 14px;background:#fff;border-radius:12px;padding:18px}.kertas{padding:28px;font-size:14px;overflow-wrap:anywhere}h2{font-size:18px;margin:0 0 6px}p{margin:0 0 14px}.kad p{margin-bottom:10px}.kecil{color:#4b5563;font-size:13px}.tgh{text-align:center;margin-top:12vh}.logo{display:block;margin:0 auto 10px;max-height:72px}.kp{text-align:center;font-weight:700}h1{text-align:center;font-size:26px;margin:8px 0 14px}.tb{width:100%;border-collapse:collapse;margin-bottom:16px}.tb td{border:1px solid #111;padding:5px 7px;vertical-align:top}.tb td:first-child{width:92px}.bk{margin:0 0 14px 24px}.bk td{padding:2px 8px 2px 0;vertical-align:top}.ttd{min-height:84px;display:flex;align-items:center}.ttd img{max-height:76px;max-width:190px}.ttd span{border:1.5px dashed #9ca3af;color:#6b7280;font-size:12px;padding:12px;border-radius:6px}.tik{display:flex;gap:12px;align-items:flex-start;font-weight:700;margin-bottom:14px;cursor:pointer}.tik input{width:24px;height:24px;flex:none;accent-color:#0f766e}.btn{display:inline-block;background:#0f766e;color:#fff;border:0;border-radius:8px;padding:12px 20px;font:700 15px Arial,sans-serif;text-decoration:none;cursor:pointer}.btn:disabled{background:#cbd5e1;color:#475569;cursor:default}.btn2{background:#b91c1c}details{margin-top:18px}summary{cursor:pointer;color:#4b5563;padding:6px 0}textarea{width:100%;font:inherit;padding:10px;border:1px solid #9ca3af;border-radius:8px;margin:8px 0}.ralat{color:#b91c1c;font-weight:700}@media(max-width:560px){body{padding:8px}.kertas{padding:18px 14px}}</style></head><body>' + isi + '</body></html>';
}
// PDF memo yang sudah disahkan untuk pemohon, penandatangan dan pegawai dalam memo (tanpa perlu akses folder Drive).
function muatPdfMemo(token, id) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  const sh = _sheetBuat_(SH_KELUAR, KELUAR_HEADERS), row = _findRow_(sh, id), r = row > 0 ? _rowObj_(sh, row) : null, me = _validNama_(s.f.nama);
  if (!r || !r.programid || !r.pdfid) return { success: false, message: 'PDF memo tidak dijumpai.' };
  if (!_isAdmin_(s.f.peranan) && [r.penyedia, r.penyemak].concat(String(r.penerima).split('\n')).indexOf(me) < 0) return { success: false, message: 'Tiada kebenaran.' };
  return { success: true, nama: _namaPdfMemo_(_mapKeluar_(r)), data: Utilities.base64Encode(DriveApp.getFileById(r.pdfid).getBlob().getBytes()) };
}

// ---------- Tandatangan, cop & kepala surat ----------
// jenis: ttd | cop. untukNama: pentadbir boleh muat naik bagi pihak orang lain (cth. Ketua Jurutera).
function uploadTtdCop(token, jenis, d, untukNama) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (['ttd', 'cop'].indexOf(jenis) < 0) return { success: false, message: 'Jenis tidak sah.' };
    let em = s.emel;
    if (untukNama && untukNama !== _validNama_(s.f.nama)) {
      if (!_ada_(s.f, 'tetapanSurat')) return { success: false, message: 'Anda tiada akses untuk memuat naik bagi pihak pegawai lain.' };
      em = _emelNama_(untukNama).toLowerCase(); if (!em) return { success: false, message: 'Pegawai itu tiada e-mel.' };
    }
    const tet = _tetapanSurat_(), kId = jenis + 'Id:' + em, kLak = jenis + 'Lak:' + em, lama = tet[kId];
    if (!d) { _setTetapanSurat_(kId, ''); _setTetapanSurat_(kLak, ''); if (lama) { try { DriveApp.getFileById(lama).setTrashed(true); } catch (e) {} } return { success: true }; }
    const lak = String(d.lakaran || '');
    if (!/^data:image\/(png|jpeg);base64,/.test(lak) || lak.length > 45000) return { success: false, message: 'Gambar tidak sah.' };
    const id = _simpanFail_({ data: d.data, mime: d.mime || 'image/png' }, 'Tandatangan & Cop', jenis + '-' + em + (/png/.test(d.mime) ? '.png' : '.jpg'));
    _setTetapanSurat_(kId, id); _setTetapanSurat_(kLak, lak);
    if (lama) { try { DriveApp.getFileById(lama).setTrashed(true); } catch (e) {} }
    return { success: true };
  });
}
function saveKepalaSurat(token, kepala, logo) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    if (!_ada_(s.f, 'tetapanSurat')) return { success: false, message: 'Anda tiada akses untuk menukar kepala surat.' };
    if (kepala != null) _setTetapanSurat_('kepala', String(kepala));
    if (logo && logo.data) {
      const lama = _tetapanSurat_().logoId;
      _setTetapanSurat_('logoId', _simpanFail_({ data: logo.data, mime: logo.mime }, 'Tandatangan & Cop', 'logo' + (/png/.test(logo.mime) ? '.png' : '.jpg')));
      _setTetapanSurat_('logoLak', String(logo.lakaran || ''));
      if (lama) { try { DriveApp.getFileById(lama).setTrashed(true); } catch (e) {} }
    }
    return { success: true };
  });
}
function lakaranTtdCop(token, untukNama) {
  const s = _sesi_(token); if (!s || !_ada_(s.f, 'tetapanSurat')) return { success: false, message: 'Tiada kebenaran.' };
  const em = _emelNama_(untukNama).toLowerCase(), tet = _tetapanSurat_();
  return { success: true, ttd: tet['ttdLak:' + em] || '', cop: tet['copLak:' + em] || '' };
}

// Dijalankan sekali dari editor: kebenaran Drive/Docs/e-mel + tetapkan peranan Ketua Cawangan.
function sediakanSurat() {
  _sheetBuat_(SH_MASUK, MASUK_HEADERS); _sheetBuat_(SH_KELUAR, KELUAR_HEADERS); _sheetBuat_(SH_TETAPAN, ['Kunci', 'Nilai']);
  _sheetBuat_(SHEETS.DASHBOARD, PAUTAN_HEADERS); _senaraiPautan_();
  _folderSurat_('Surat Masuk'); _folderSurat_('Surat Keluar');
  Logger.log('Folder surat: ' + _folderSurat_().getUrl());
}

// ---------- Foto pegawai (Direktori) ----------
// Disimpan sebagai lakaran JPEG kecil (≤ 45 KB) dalam helaian Tetapan Surat, kunci 'foto:<nama>'.
function getFotoPegawai(token) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  const tet = _tetapanSurat_(), foto = {};
  Object.keys(tet).forEach(k => { if (k.indexOf('foto:') === 0 && tet[k]) foto[k.slice(5)] = String(tet[k]); });
  return { success: true, foto: foto };
}
// Import gambar pegawai dari folder Google Drive: senarai fail gambar (rekursif) dan ambil kandungan satu fail.
function senaraiGambarDrive(token, pautan) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  if (!_ada_(s.f, 'direktori')) return { success: false, message: 'Anda tiada akses untuk mengurus gambar direktori.' };
  const m = String(pautan || '').match(/folders\/([A-Za-z0-9_-]{10,})/) || String(pautan || '').match(/[?&]id=([A-Za-z0-9_-]{10,})/) || String(pautan || '').match(/^([A-Za-z0-9_-]{20,})$/);
  if (!m) return { success: false, message: 'Pautan folder Google Drive tidak sah.' };
  let akar; try { akar = DriveApp.getFolderById(m[1]); akar.getName(); } catch (e) { return { success: false, message: 'Folder tidak dapat dibuka. Pastikan akaun anda boleh melihat folder ini.' }; }
  const out = [];
  const jalan = (fd, laluan, dalam) => {
    const fs = fd.getFiles();
    while (fs.hasNext() && out.length < 300) {
      const f = fs.next(), mt = f.getMimeType();
      if (/^image\//.test(mt)) out.push({ id: f.getId(), nama: f.getName(), folder: laluan.join(' / '), saiz: f.getSize() });
    }
    if (dalam >= 4) return;
    const sub = fd.getFolders();
    while (sub.hasNext() && out.length < 300) { const x = sub.next(); jalan(x, laluan.concat([x.getName()]), dalam + 1); }
  };
  jalan(akar, [], 0);
  const tet = _tetapanSurat_();
  return { success: true, folder: akar.getName(), fail: out, ada: _pegawaiSemua_().map(p => _validNama_(p.nama)).filter(n => tet['foto:' + n]) };
}
function ambilGambarDrive(token, fileId) {
  const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
  if (!_ada_(s.f, 'direktori')) return { success: false, message: 'Tiada akses.' };
  let f; try { f = DriveApp.getFileById(String(fileId || '')); } catch (e) { return { success: false, message: 'Fail tidak dijumpai.' }; }
  if (!/^image\//.test(f.getMimeType())) return { success: false, message: 'Bukan fail gambar.' };
  let b = null;
  try { b = f.getThumbnail(); } catch (e) {}
  if (!b || b.getBytes().length < 2000) {
    if (f.getSize() > 12 * 1024 * 1024) return { success: false, message: 'Gambar terlalu besar (melebihi 12 MB).' };
    b = f.getBlob();
  }
  return { success: true, data: 'data:' + (b.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(b.getBytes()) };
}
function uploadFotoPegawai(token, nama, lakaran) {
  return _withLock_(() => {
    const s = _sesi_(token); if (!s) return { success: false, message: 'Sesi tamat. Sila log masuk semula.' };
    nama = _validNama_(nama);
    if (!nama) return { success: false, message: 'Pegawai tidak sah.' };
    if (nama !== _validNama_(s.f.nama) && !_ada_(s.f, 'direktori')) return { success: false, message: 'Anda tiada akses untuk menukar gambar pegawai lain.' };
    if (!_table_(_sheet_(SHEETS.PEGAWAI)).rows.some(r => _validNama_(r.nama || r.name) === nama)) return { success: false, message: 'Pegawai tidak dijumpai.' };
    lakaran = String(lakaran || '');
    if (lakaran && (!/^data:image\/jpeg;base64,[A-Za-z0-9+/=]+$/.test(lakaran) || lakaran.length > 45000)) return { success: false, message: 'Gambar tidak sah atau terlalu besar.' };
    _setTetapanSurat_('foto:' + nama, lakaran);
    return { success: true };
  });
}
