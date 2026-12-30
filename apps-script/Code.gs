/**
 * TOKO KIKI — Stok & Kasir
 * Google Apps Script + Google Sheets (gratis)
 *
 * Versi proyek terpisah (standalone), terhubung ke Sheet lewat SHEET_ID.
 *
 * Tampilan aplikasi ada di GitHub Pages; file ini jadi API (doPost).
 *
 * Tambah pengguna: di tab Pengguna isi nama dan PIN (4–8 angka, tiap orang
 *   beda). Saat orang itu login pertama kali, PIN otomatis diacak (di-hash)
 *   dan tidak terbaca lagi.
 * Ganti PIN: tulis PIN baru di kolom pin, kosongkan kolom salt.
 * Peran: kolom peran kosong / "pemilik" = akses penuh. "admin" = hanya catat
 *   pesanan & cetak nota (modal, laba, stok, importir tidak dikirim).
 * Nonaktifkan: tulis FALSE di kolom aktif.
 * Keluarkan semua HP: jalankan fungsi `logoutSemua` dari editor.
 */

const SHEET_ID = '1yoLIe6b3HTeYcASB1cSgaRWyeYNaKQda_4vPR2yQL0s';
const TZ = 'Asia/Jakarta';
const SESSION_DAYS = 60;

const SHEET_NAMES = {
  barang: 'Barang',
  nota: 'Nota',
  riwayat: 'Riwayat Stok',
  pengaturan: 'Pengaturan',
  pengguna: 'Pengguna'
};

const COLS = {
  barang: ['id', 'sku', 'nama', 'kategori', 'importir', 'isi_lusin', 'modal', 'jual', 'stok', 'batas', 'catatan', 'foto_id', 'aktif', 'dibuat', 'diubah', 'grosir', 'min_grosir', 'satuan', 'modal_grosir', 'isi_box', 'modal_box', 'jual_box', 'isi_pack', 'modal_pack', 'jual_pack'],
  nota: ['no', 'waktu', 'sumber', 'pembeli', 'catatan', 'total_lusin', 'omzet', 'modal', 'laba', 'rincian', 'items_json', 'kasir'],
  riwayat: ['waktu', 'jenis', 'sku', 'nama', 'jumlah', 'stok_setelah', 'keterangan', 'oleh', 'satuan'],
  pengaturan: ['kunci', 'nilai'],
  pengguna: ['nama', 'pin', 'salt', 'aktif', 'peran']
};

const DEFAULT_SETTINGS = {
  nama_toko: 'Toko KIKI ACCESSORIES',
  alamat: '',
  wa: '',
  rekening: '',
  perhatian: 'Barang-barang yang sudah dibeli tidak dapat dikembalikan / ditukar',
  nota_berikutnya: 1,
  kategori: '[]',
  importir: '[]'
};

/* ============================ WEB APP ============================ */

function doGet() {
  return json_({ ok: true, data: 'Toko KIKI API aktif' });
}

/** Dipanggil dari aplikasi di GitHub Pages: body JSON {token, action, payload}. */
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: 'Permintaan tidak valid.' }); }
  return json_(api(body.token, body.action, body.payload));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Satu pintu untuk semua panggilan dari aplikasi. */
function api(token, action, payload) {
  try {
    if (action === 'login') return { ok: true, data: login_(payload || {}) };
    const user = auth_(token);
    if (action === 'logout') { logout_(token); return { ok: true, data: true }; }
    const fn = ACTIONS[action];
    if (!fn) throw new Error('Aksi tidak dikenal: ' + action);
    if (!isAdmin_(user)) return { ok: true, data: fn(payload || {}, user) };
    if (ADMIN_ACTIONS.indexOf(action) < 0) throw new Error('Akun admin tidak punya akses ke menu ini.');
    return { ok: true, data: forAdmin_(fn(payload || {}, user)) };
  } catch (e) {
    const msg = String((e && e.message) || e);
    return { ok: false, error: msg, session: msg === 'SESSION' };
  }
}

const ACTIONS = {
  bootstrap: bootstrap_,
  products: function () { return listProducts_(); },
  saveProduct: saveProduct_,
  deleteProduct: deleteProduct_,
  addStock: addStock_,
  createNota: createNota_,
  listNota: listNota_,
  notaPdf: notaPdf_,
  history: history_,
  saveSettings: saveSettings_,
  saveLists: saveLists_
};

/* ---- Peran admin ---- */

const ADMIN_ACTIONS = ['bootstrap', 'products', 'createNota', 'listNota', 'notaPdf'];
const ADMIN_HIDDEN = ['modal', 'modalGrosir', 'modalBox', 'modalPack', 'laba', 'stok', 'batas', 'importir'];

/** Kosong / "pemilik" = akses penuh; isi lain (termasuk salah ketik) = admin terbatas. */
function peran_(v) { const s = str_(v).toLowerCase(); return s === '' || s === 'pemilik' ? 'pemilik' : 'admin'; }
function isAdmin_(user) { return peran_(user && user.peran) === 'admin'; }

/** Buang semua kolom rahasia, sedalam apa pun, sebelum dikirim ke HP admin. */
function forAdmin_(v) {
  if (Array.isArray(v)) return v.map(forAdmin_);
  if (!v || typeof v !== 'object') return v;
  const o = {}, barang = 'jual' in v; // catatan barang bisa berisi info modal; catatan nota tetap dikirim
  Object.keys(v).forEach(function (k) { if (ADMIN_HIDDEN.indexOf(k) < 0 && !(barang && k === 'catatan')) o[k] = forAdmin_(v[k]); });
  return o;
}

/* ============================ MENU & SETUP ============================ */

function setup() {
  const book = ss_();
  Object.keys(SHEET_NAMES).forEach(function (key) {
    let s = book.getSheetByName(SHEET_NAMES[key]);
    if (!s) s = book.insertSheet(SHEET_NAMES[key]);
    const cols = COLS[key];
    s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#F7E6EE');
    s.setFrozenRows(1);
  });
  // SKU, nomor nota, & teks lain disimpan sebagai teks agar nol di depan tidak hilang
  sh_('barang').getRange('B:B').setNumberFormat('@');
  sh_('nota').getRange('A:A').setNumberFormat('@');
  sh_('pengguna').getRange('A:C').setNumberFormat('@');

  const current = settingsRaw_();
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (!(k in current)) setSetting_(k, DEFAULT_SETTINGS[k]);
  });
  folder_('foto');
  folder_('pdf');

  const def = book.getSheetByName('Sheet1') || book.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(def);
  Logger.log('Sheet siap. Tambah pengguna (nama + PIN) di tab Pengguna.');
}

function logoutSemua() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).forEach(function (k) { if (k.indexOf('sess_') === 0) props.deleteProperty(k); });
  Logger.log('Semua HP sudah dikeluarkan.');
}

/* ============================ AUTH ============================ */

function hash_(pass, salt) {
  let h = salt + '|' + pass;
  for (let i = 0; i < 200; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function login_(p) {
  const pin = String(p.pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN harus 4–8 angka.');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fail_pin') || 0);
  if (fails >= 10) throw new Error('Terlalu banyak PIN salah. Coba lagi 15 menit lagi.');
  const users = rows_('pengguna').filter(function (r) { return str_(r.nama) && str_(r.pin) && !isFalse_(r.aktif); });
  let u = null;
  for (let i = 0; i < users.length && !u; i++) {
    const r = users[i];
    const salt = str_(r.salt);
    if (salt ? hash_(pin, salt) === str_(r.pin) : str_(r.pin) === pin) u = r;
  }
  if (!u) {
    cache.put('fail_pin', String(fails + 1), 900);
    throw new Error('PIN salah.');
  }
  if (!str_(u.salt)) {
    const salt = Utilities.getUuid();
    u.pin = hash_(pin, salt); u.salt = salt;
    writeRow_('pengguna', u._row, u);
  }
  const nama = str_(u.nama);
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const peran = peran_(u.peran);
  const sess = { email: nama, nama: nama, peran: peran, row: u._row, exp: Date.now() + SESSION_DAYS * 864e5 };
  const props = PropertiesService.getScriptProperties();
  props.setProperty('sess_' + token, JSON.stringify(sess));
  cleanSessions_(props);
  return { token: token, user: { nama: nama, peran: peran } };
}

function auth_(token) {
  if (!token) throw new Error('SESSION');
  const raw = PropertiesService.getScriptProperties().getProperty('sess_' + token);
  if (!raw) throw new Error('SESSION');
  const s = JSON.parse(raw);
  if (s.exp < Date.now()) throw new Error('SESSION');
  return s;
}

function logout_(token) {
  PropertiesService.getScriptProperties().deleteProperty('sess_' + token);
}

function cleanSessions_(props) {
  const all = props.getProperties();
  const now = Date.now();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('sess_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

/* ============================ DATA HELPERS ============================ */

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function sh_(key) {
  const s = ss_().getSheetByName(SHEET_NAMES[key]);
  if (!s) throw new Error('Sheet "' + SHEET_NAMES[key] + '" belum ada. Jalankan fungsi setup dari editor Apps Script.');
  return s;
}

function rows_(key) {
  const s = sh_(key);
  const n = s.getLastRow();
  if (n < 2) return [];
  const cols = COLS[key];
  return s.getRange(2, 1, n - 1, cols.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = r[j]; });
    return o;
  });
}

function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v; // cegah dibaca sebagai rumus
  return v;
}

function toRow_(key, obj) { return COLS[key].map(function (c) { return cell_(obj[c]); }); }

function append_(key, obj) { sh_(key).appendRow(toRow_(key, obj)); }

function appendMany_(key, list) {
  if (!list.length) return;
  const s = sh_(key);
  s.getRange(s.getLastRow() + 1, 1, list.length, COLS[key].length).setValues(list.map(function (o) { return toRow_(key, o); }));
}

function writeRow_(key, row, obj) {
  sh_(key).getRange(row, 1, 1, COLS[key].length).setValues([toRow_(key, obj)]);
}

function isFalse_(v) { return v === false || String(v).toUpperCase() === 'FALSE'; }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function round2_(n) { return Math.round(n * 100) / 100; }
function ms_(d) { return d instanceof Date ? d.getTime() : (d ? new Date(d).getTime() : 0); }
function str_(v) { return v === undefined || v === null ? '' : String(v).trim(); }
function list_(v) {
  if (Array.isArray(v)) return v.map(str_).filter(String);
  return str_(v).split(',').map(function (x) { return x.trim(); }).filter(String);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Sedang sibuk, coba lagi sebentar.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function folder_(kind) {
  const props = PropertiesService.getScriptProperties();
  const key = 'folder_' + kind;
  const id = props.getProperty(key);
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {}
  }
  const name = kind === 'foto' ? 'Toko KIKI - Foto Barang' : 'Toko KIKI - Nota PDF';
  const f = DriveApp.createFolder(name);
  props.setProperty(key, f.getId());
  return f;
}

/* ============================ PENGATURAN ============================ */

function settingsRaw_() {
  const o = {};
  rows_('pengaturan').forEach(function (r) { o[str_(r.kunci)] = { value: r.nilai, row: r._row }; });
  return o;
}

function setSetting_(k, v) {
  const raw = settingsRaw_();
  if (raw[k]) sh_('pengaturan').getRange(raw[k].row, 2).setValue(cell_(v));
  else append_('pengaturan', { kunci: k, nilai: v });
}

function settings_() {
  const raw = settingsRaw_();
  const g = function (k) { return raw[k] ? raw[k].value : DEFAULT_SETTINGS[k]; };
  const parse = function (k) { try { const a = JSON.parse(g(k) || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } };
  return {
    nama_toko: str_(g('nama_toko')),
    alamat: str_(g('alamat')),
    wa: str_(g('wa')),
    rekening: str_(g('rekening')),
    perhatian: str_(g('perhatian')),
    nota_berikutnya: Math.max(1, Math.floor(num_(g('nota_berikutnya')) || 1)),
    kategori: parse('kategori'),
    importir: parse('importir')
  };
}

function saveSettings_(p) {
  return withLock_(function () {
    ['nama_toko', 'alamat', 'wa', 'rekening', 'perhatian'].forEach(function (k) {
      if (k in p) setSetting_(k, str_(p[k]));
    });
    if ('nota_berikutnya' in p) {
      const n = Math.floor(num_(p.nota_berikutnya));
      if (n < 1) throw new Error('Nomor nota minimal 1.');
      setSetting_('nota_berikutnya', n);
    }
    return settings_();
  });
}

function saveLists_(p) {
  return withLock_(function () {
    if (p.kategori) setSetting_('kategori', JSON.stringify(uniq_(p.kategori)));
    if (p.importir) setSetting_('importir', JSON.stringify(uniq_(p.importir)));
    return settings_();
  });
}

function uniq_(a) {
  const seen = {};
  return list_(a).filter(function (x) { const k = x.toLowerCase(); if (seen[k]) return false; seen[k] = 1; return true; });
}

/* ============================ BARANG ============================ */

/** Satuan jual: lusin / pack / box. Data lama (kosong) = lusin. */
function satuan_(v) { const s = str_(v).toLowerCase(); return s === 'pack' || s === 'box' ? s : 'lusin'; }
/** Satuan di baris nota: bisa juga "grosir" (1 grosir = 12 satuan barang). */
function satuanNota_(v) { return str_(v).toLowerCase() === 'grosir' ? 'grosir' : satuan_(v); }
function satuanPendek_(v) { const s = satuanNota_(v); return s === 'lusin' ? 'lsn' : s; }

/** Total per satuan, mis. "12 lsn + 3 box". */
function totalSatuan_(items) {
  return ['grosir', 'lusin', 'pack', 'box'].map(function (u) {
    const n = round2_(items.reduce(function (a, l) { return a + (satuanNota_(l.satuan) === u ? num_(l.qty) : 0); }, 0));
    return n ? n + ' ' + satuanPendek_(u) : '';
  }).filter(String).join(' + ');
}

function product_(r) {
  return {
    id: str_(r.id), sku: str_(r.sku), nama: str_(r.nama), kategori: str_(r.kategori),
    importir: list_(r.importir), satuan: satuan_(r.satuan), isi: num_(r.isi_lusin) || 12,
    modal: num_(r.modal), jual: num_(r.jual), grosir: num_(r.grosir), minGrosir: num_(r.min_grosir), modalGrosir: num_(r.modal_grosir), isiBox: num_(r.isi_box), modalBox: num_(r.modal_box), jualBox: num_(r.jual_box),
    isiPack: num_(r.isi_pack), modalPack: num_(r.modal_pack), jualPack: num_(r.jual_pack),
    stok: round2_(num_(r.stok)), batas: num_(r.batas),
    catatan: str_(r.catatan), foto: str_(r.foto_id), dibuat: ms_(r.dibuat)
  };
}

function activeRows_() { return rows_('barang').filter(function (r) { return r.id !== '' && !isFalse_(r.aktif); }); }

function listProducts_() { return activeRows_().map(product_); }

function bootstrap_(p, user) {
  return { settings: settings_(), products: listProducts_(), user: { nama: user.nama, peran: peran_(user.peran) } };
}

function saveProduct_(p, user) {
  return withLock_(function () {
    const nama = str_(p.nama), sku = str_(p.sku).toUpperCase();
    if (!nama) throw new Error('Nama barang wajib diisi.');
    if (!sku) throw new Error('SKU wajib diisi.');
    const all = activeRows_();
    const dup = all.filter(function (r) { return str_(r.sku).toUpperCase() === sku && str_(r.id) !== str_(p.id); })[0];
    if (dup) throw new Error('SKU ' + sku + ' sudah dipakai "' + dup.nama + '".');
    const now = new Date();
    let row = p.id ? all.filter(function (r) { return str_(r.id) === str_(p.id); })[0] : null;
    if (p.id && !row) throw new Error('Barang tidak ditemukan. Muat ulang data.');

    let fotoId = row ? str_(row.foto_id) : '';
    if (p.hapusFoto) fotoId = '';
    if (p.fotoData) fotoId = savePhoto_(p.fotoData, sku);

    // Aplikasi versi lama tidak mengirim satuan: pertahankan yang tersimpan.
    const satuan = satuan_(p.satuan === undefined && row ? row.satuan : p.satuan);
    const base = {
      sku: sku, nama: nama, kategori: str_(p.kategori), importir: list_(p.importir).join(', '),
      satuan: satuan, isi_lusin: num_(p.isi) || 12, modal: num_(p.modal), jual: num_(p.jual), batas: num_(p.batas),
      grosir: num_(p.grosir), min_grosir: num_(p.minGrosir === undefined && row ? row.min_grosir : p.minGrosir), // tidak dipakai lagi
      modal_grosir: num_(p.modalGrosir === undefined && row ? row.modal_grosir : p.modalGrosir),
      isi_box: num_(p.isiBox === undefined && row ? row.isi_box : p.isiBox),
      modal_box: num_(p.modalBox === undefined && row ? row.modal_box : p.modalBox),
      jual_box: num_(p.jualBox === undefined && row ? row.jual_box : p.jualBox),
      isi_pack: num_(p.isiPack === undefined && row ? row.isi_pack : p.isiPack),
      modal_pack: num_(p.modalPack === undefined && row ? row.modal_pack : p.modalPack),
      jual_pack: num_(p.jualPack === undefined && row ? row.jual_pack : p.jualPack),
      catatan: str_(p.catatan), foto_id: fotoId, aktif: true, diubah: now
    };
    if (row) {
      const merged = Object.assign({}, row, base);
      writeRow_('barang', row._row, merged);
      return product_(merged);
    }
    const stokAwal = round2_(num_(p.stokAwal));
    if (stokAwal < 0) throw new Error('Stok awal tidak boleh minus.');
    const obj = Object.assign({ id: Utilities.getUuid().slice(0, 8), stok: stokAwal, dibuat: now }, base);
    append_('barang', obj);
    if (stokAwal > 0) {
      append_('riwayat', { waktu: now, jenis: 'Awal', sku: sku, nama: nama, jumlah: stokAwal, stok_setelah: stokAwal, keterangan: 'Stok awal', oleh: user.nama, satuan: satuan });
    }
    return product_(obj);
  });
}

function savePhoto_(dataUrl, name) {
  const m = /^data:(image\/(?:jpeg|png|webp));base64,(.+)$/.exec(String(dataUrl));
  if (!m) throw new Error('Format foto tidak dikenali.');
  const ext = m[1] === 'image/png' ? '.png' : (m[1] === 'image/webp' ? '.webp' : '.jpg');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '-' + Date.now() + ext);
  const f = folder_('foto').createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getId();
}

function deleteProduct_(p) {
  return withLock_(function () {
    const row = activeRows_().filter(function (r) { return str_(r.id) === str_(p.id); })[0];
    if (!row) throw new Error('Barang tidak ditemukan.');
    sh_('barang').getRange(row._row, COLS.barang.indexOf('aktif') + 1).setValue(false);
    return true;
  });
}

function addStock_(p, user) {
  return withLock_(function () {
    const row = activeRows_().filter(function (r) { return str_(r.id) === str_(p.id); })[0];
    if (!row) throw new Error('Barang tidak ditemukan. Muat ulang data.');
    const jumlah = round2_(num_(p.jumlah));
    const lama = round2_(num_(row.stok));
    let baru, jenis, ket;
    if (p.mode === 'koreksi') {
      if (jumlah < 0) throw new Error('Stok tidak boleh minus.');
      baru = jumlah; jenis = 'Koreksi';
      ket = 'Koreksi ' + lama + ' → ' + baru + (str_(p.keterangan) ? ' · ' + str_(p.keterangan) : '');
    } else {
      if (jumlah <= 0) throw new Error('Jumlah masuk harus lebih dari 0.');
      baru = round2_(lama + jumlah); jenis = 'Masuk';
      ket = [str_(p.importir) ? 'dari ' + str_(p.importir) : '', str_(p.keterangan)].filter(String).join(' · ');
    }
    const now = new Date();
    const s = sh_('barang');
    s.getRange(row._row, COLS.barang.indexOf('stok') + 1).setValue(baru);
    s.getRange(row._row, COLS.barang.indexOf('diubah') + 1).setValue(now);
    append_('riwayat', { waktu: now, jenis: jenis, sku: row.sku, nama: row.nama, jumlah: round2_(baru - lama), stok_setelah: baru, keterangan: ket, oleh: user.nama, satuan: satuan_(row.satuan) });
    row.stok = baru;
    return product_(row);
  });
}

/* ============================ NOTA / KASIR ============================ */

/** Harga & modal grosir disimpan per 1 grosir = 12 lusin (atau 12 pack / 12 box). */
const GROSIR = 12;

/** 1 grosir / pack / box = sekian satuan barang. per: '' (satuan biasa), 'grosir', 'pack', 'box'. */
function faktor_(r, per) { return per === 'grosir' ? GROSIR : per ? num_(r['isi_' + per]) / (num_(r.isi_lusin) || 12) : 1; }

/** Harga 1 satuan / grosir / pack / box. Yang kosong dihitung dari harga lainnya. */
function hargaFor_(r, per) {
  const g = num_(r.grosir), j = num_(r.jual), satu = j > 0 ? j : g / GROSIR;
  if (per === 'grosir') return g;
  if (per) return num_(r['jual_' + per]) > 0 ? num_(r['jual_' + per]) : satu * faktor_(r, per);
  return satu;
}

/** Modal 1 satuan / grosir / pack / box, dengan aturan yang sama. */
function modalFor_(r, per) {
  const mg = num_(r.modal_grosir), m = num_(r.modal), satu = m > 0 ? m : mg / GROSIR;
  if (per === 'grosir') return mg > 0 ? mg : m * GROSIR;
  if (per) return num_(r['modal_' + per]) > 0 ? num_(r['modal_' + per]) : satu * faktor_(r, per);
  return satu;
}

/** Waktu nota: sekarang, atau tanggal bon lama yang dipilih (tidak boleh di masa depan). */
function waktuNota_(t) {
  const now = new Date();
  const n = Number(t);
  if (!t || !isFinite(n)) return now;
  if (n > now.getTime() + 36e5) throw new Error('Tanggal nota tidak boleh di masa depan.');
  return new Date(n);
}

function padNo_(n) { return ('0000' + n).slice(-Math.max(4, String(n).length)); }

function createNota_(p, user) {
  return withLock_(function () {
    const items = (p.items || []).filter(function (it) { return num_(it.qty) > 0; });
    if (!items.length) throw new Error('Keranjang masih kosong.');
    const rows = activeRows_();
    const byId = {};
    rows.forEach(function (r) { byId[str_(r.id)] = r; });

    const pakai = {}; // stok terpakai per barang (satu barang bisa ada di dua baris: per lusin, grosir, pack, box)
    const lines = items.map(function (it) {
      const r = byId[str_(it.id)];
      if (!r) throw new Error('Ada barang yang sudah dihapus. Muat ulang data.');
      if (it.satuan && satuan_(it.satuan) !== satuan_(r.satuan)) throw new Error('Satuan ' + r.nama + ' sudah diganti. Muat ulang data, lalu cek jumlahnya.');
      const qty = round2_(num_(it.qty));
      const per = ['grosir', 'pack', 'box'].indexOf(it.per) >= 0 ? it.per : '';
      if ((per === 'pack' || per === 'box') && (!(num_(r['isi_' + per]) > 0) || satuan_(r.satuan) === per)) throw new Error('Isi per ' + per + ' ' + r.nama + ' belum diisi. Muat ulang data.');
      if (per === 'grosir' && !(num_(r.grosir) > 0)) throw new Error('Harga grosir ' + r.nama + ' belum diisi. Muat ulang data.');
      const keluar = round2_(qty * faktor_(r, per)), pid = str_(r.id);
      pakai[pid] = round2_((pakai[pid] || 0) + keluar);
      if (pakai[pid] > num_(r.stok) + 1e-9) throw new Error(isAdmin_(user) ? 'Stok ' + r.nama + ' tidak cukup. Hubungi pemilik.' : 'Stok ' + r.nama + ' tinggal ' + round2_(num_(r.stok)) + ' ' + satuanPendek_(r.satuan) + '.');
      const harga = hargaFor_(r, per), modal = modalFor_(r, per);
      return { id: str_(r.id), sku: str_(r.sku), nama: str_(r.nama), satuan: per || satuan_(r.satuan), dasar: satuan_(r.satuan), keluar: keluar, qty: qty, harga: round2_(harga), grosir: per === 'grosir', modal: round2_(modal), modalTotal: qty * modal, subtotal: Math.round(qty * harga), _r: r };
    });

    const st = settings_();
    const no = padNo_(st.nota_berikutnya);
    const now = waktuNota_(p.waktu);
    const omzet = lines.reduce(function (a, l) { return a + l.subtotal; }, 0);
    const modal = lines.reduce(function (a, l) { return a + l.modalTotal; }, 0);
    const totalLusin = round2_(lines.reduce(function (a, l) { return a + (l.dasar === 'lusin' ? l.keluar : 0); }, 0)); // hanya barang bersatuan lusin
    const sumber = p.sumber === 'wa' ? 'WA' : 'Toko';

    const s = sh_('barang');
    const stokCol = COLS.barang.indexOf('stok') + 1;
    const riwayat = [];
    const updated = [];
    lines.forEach(function (l) {
      const baru = round2_(num_(l._r.stok) - l.keluar);
      s.getRange(l._r._row, stokCol).setValue(baru);
      l._r.stok = baru;
      updated.push(product_(l._r));
      riwayat.push({ waktu: now, jenis: 'Keluar', sku: l.sku, nama: l.nama, jumlah: -l.keluar, stok_setelah: baru, keterangan: 'Nota #' + no + (str_(p.pembeli) ? ' · ' + str_(p.pembeli) : ''), oleh: user.nama, satuan: l.dasar });
    });

    const cleanLines = lines.map(function (l) { return { id: l.id, sku: l.sku, nama: l.nama, satuan: l.satuan, qty: l.qty, harga: l.harga, grosir: l.grosir, modal: l.modal, subtotal: l.subtotal }; });
    const nota = {
      no: no, waktu: now, sumber: sumber, pembeli: str_(p.pembeli), catatan: str_(p.catatan),
      total_lusin: totalLusin, omzet: round2_(omzet), modal: round2_(modal), laba: round2_(omzet - modal),
      rincian: cleanLines.map(function (l) { return l.nama + ' ' + l.qty + ' ' + satuanPendek_(l.satuan); }).join('; '),
      items_json: JSON.stringify(cleanLines), kasir: user.nama
    };
    append_('nota', nota);
    appendMany_('riwayat', riwayat);
    setSetting_('nota_berikutnya', st.nota_berikutnya + 1);

    return { nota: notaOut_(nota), products: updated };
  });
}

function notaOut_(r) {
  let items = [];
  try { items = JSON.parse(r.items_json || '[]'); } catch (e) {}
  return {
    no: str_(r.no), waktu: ms_(r.waktu), sumber: str_(r.sumber) || 'Toko', pembeli: str_(r.pembeli), catatan: str_(r.catatan),
    totalLusin: num_(r.total_lusin), omzet: num_(r.omzet), modal: num_(r.modal), laba: num_(r.laba), kasir: str_(r.kasir), items: items
  };
}

function listNota_(p) {
  const from = num_(p.from) || 0, to = num_(p.to) || 8.64e15;
  return rows_('nota')
    .filter(function (r) { const t = ms_(r.waktu); return r.no !== '' && t >= from && t < to; })
    .map(notaOut_)
    .sort(function (a, b) { return b.waktu - a.waktu; })
    .slice(0, 1000);
}

function notaPdf_(p) {
  const r = rows_('nota').filter(function (x) { return str_(x.no) === str_(p.no); })[0];
  if (!r) throw new Error('Nota tidak ditemukan.');
  const n = notaOut_(r);
  const st = settings_();
  const html = notaHtml_(n, st);
  const name = 'Nota-' + n.no + '.pdf';
  const folder = folder_('pdf');
  const old = folder.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  const blob = Utilities.newBlob(html, 'text/html', 'nota.html').getAs('application/pdf').setName(name);
  const f = folder.createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: 'https://drive.google.com/file/d/' + f.getId() + '/view', name: name };
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}

function rp_(n) {
  const v = Math.round(num_(n));
  return (v < 0 ? '-' : '') + String(Math.abs(v)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function notaHtml_(n, st) {
  const tgl = Utilities.formatDate(new Date(n.waktu), TZ, 'dd/MM/yyyy HH:mm');
  const rows = n.items.map(function (l, i) {
    return '<tr><td>' + (i + 1) + '</td><td>' + esc_(l.nama) + '<div class="m">' + esc_(l.sku) + '</div></td><td class="r">' + l.qty + ' ' + satuanPendek_(l.satuan) + '</td><td class="r">' + rp_(l.harga) + '</td><td class="r">' + rp_(l.subtotal) + '</td></tr>';
  }).join('');
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:11pt;color:#1F1A1C;margin:28px}' +
    'h1{font-size:18pt;margin:0;color:#9E1F5C}.m{color:#6B6168;font-size:9pt}' +
    'table{width:100%;border-collapse:collapse;margin-top:14px}th,td{padding:6px 4px;border-bottom:1px solid #E5DCE1;text-align:left;vertical-align:top}' +
    'th{font-size:9pt;color:#6B6168}.r{text-align:right}.tot td{font-weight:bold;font-size:12pt;border-bottom:0}' +
    '.box{margin-top:16px;padding:10px;background:#F7F2F4}' +
    '</style></head><body>' +
    '<h1>' + esc_(st.nama_toko) + '</h1>' +
    '<div class="m">' + esc_(st.alamat) + (st.wa ? '<br>WA ' + esc_(st.wa) : '') + '</div>' +
    '<table style="margin-top:16px"><tr><td><b>Nota #' + esc_(n.no) + '</b><div class="m">' + tgl + ' · ' + esc_(n.sumber) + '</div></td>' +
    '<td class="r">Kepada:<br><b>' + esc_(n.pembeli || '-') + '</b></td></tr></table>' +
    '<table><tr><th>No</th><th>Barang</th><th class="r">Jumlah</th><th class="r">Harga satuan</th><th class="r">Subtotal</th></tr>' + rows +
    '<tr class="tot"><td colspan="2">Total</td><td class="r">' + (n.items.length ? totalSatuan_(n.items) : n.totalLusin + ' lsn') + '</td><td></td><td class="r">Rp ' + rp_(n.omzet) + '</td></tr></table>' +
    (n.catatan ? '<div class="m" style="margin-top:8px">Catatan: ' + esc_(n.catatan) + '</div>' : '') +
    '<div class="box">' + (st.rekening ? 'Rekening: <b>' + esc_(st.rekening) + '</b><br>' : '') +
    (st.perhatian ? '<span class="m">Perhatian: ' + esc_(st.perhatian) + '</span>' : '') + '</div>' +
    '</body></html>';
}

/* ============================ RIWAYAT ============================ */

function history_(p) {
  const from = num_(p.from) || 0, to = num_(p.to) || 8.64e15;
  const jenis = str_(p.jenis);
  return rows_('riwayat')
    .filter(function (r) {
      const t = ms_(r.waktu);
      if (!r.waktu || t < from || t >= to) return false;
      if (jenis === 'masuk') return num_(r.jumlah) > 0;
      if (jenis === 'keluar') return num_(r.jumlah) < 0;
      return true;
    })
    .map(function (r) {
      return { waktu: ms_(r.waktu), jenis: str_(r.jenis), sku: str_(r.sku), nama: str_(r.nama), jumlah: num_(r.jumlah), stok: num_(r.stok_setelah), ket: str_(r.keterangan), oleh: str_(r.oleh), satuan: satuan_(r.satuan) };
    })
    .sort(function (a, b) { return b.waktu - a.waktu; })
    .slice(0, 1000);
}
