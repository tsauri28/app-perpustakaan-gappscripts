/**
 * PUSTAKA MINI — Sistem Perpustakaan Mini
 * Google Apps Script + Google Sheets (database)
 *
 * Tabel utama : buku, anggota, peminjaman, detail_peminjaman
 * Tabel bantu : pengguna (akun staf), pengaturan, log
 *
 * Pemasangan (spreadsheet, akun admin, pengaturan awal) dilakukan
 * lewat wizard di dalam aplikasi — tidak perlu menyentuh spreadsheet manual.
 */

var VERSI = '1.0.0';
var TTL_SESI = 21600; // 6 jam
var TZ = Session.getScriptTimeZone();

// '*' di belakang nama kolom = kolom teks (ID, tanggal, nomor) agar tidak diubah Sheets
var SKEMA = {
  buku: ['id_buku*', 'isbn*', 'judul', 'penulis', 'penerbit', 'tahun', 'kategori', 'rak', 'stok_total', 'stok_tersedia', 'sampul_url', 'dibuat_pada*'],
  anggota: ['id_anggota*', 'nama', 'email', 'telepon*', 'alamat', 'status', 'tgl_daftar*'],
  peminjaman: ['id_peminjaman*', 'id_anggota*', 'tgl_pinjam*', 'tgl_jatuh_tempo*', 'tgl_selesai*', 'status', 'total_denda', 'perpanjang', 'petugas', 'catatan'],
  detail_peminjaman: ['id_detail*', 'id_peminjaman*', 'id_buku*', 'tgl_kembali*', 'hari_terlambat', 'denda', 'status'],
  pengguna: ['username*', 'nama', 'role', 'salt*', 'hash*', 'aktif', 'dibuat_pada*', 'login_terakhir*'],
  pengaturan: ['kunci*', 'nilai*', 'keterangan'],
  log: ['waktu*', 'pengguna', 'aksi', 'detail']
};
var URUTAN_SHEET = ['buku', 'anggota', 'peminjaman', 'detail_peminjaman', 'pengguna', 'pengaturan', 'log'];

var DEF = [
  ['nama_perpustakaan', 'Pustaka', 'Nama yang tampil di aplikasi'],
  ['denda_per_hari', '1000', 'Denda per buku per hari keterlambatan (Rp)'],
  ['denda_maksimal', '0', 'Batas denda per buku (Rp). 0 = tanpa batas'],
  ['lama_pinjam_hari', '7', 'Lama peminjaman standar (hari)'],
  ['maks_buku_per_anggota', '3', 'Maksimal buku yang dipinjam bersamaan per anggota'],
  ['maks_perpanjang', '1', 'Berapa kali satu peminjaman boleh diperpanjang'],
  ['blokir_jika_terlambat', 'ya', 'Blokir peminjaman baru jika anggota punya buku terlambat (ya/tidak)']
];

var _ss = null;
var _cfg = null;

/* ============================================================
 *  Titik masuk web app
 * ============================================================ */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Pustaka — Perpustakaan Mini')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include_(f) {
  return HtmlService.createHtmlOutputFromFile(f).getContent();
}

/** Status aplikasi untuk layar awal (wizard atau login). */
function boot() {
  var r = { terpasang: terpasang_(), versi: VERSI, nama: 'Pustaka' };
  if (r.terpasang) {
    try { r.nama = cfgRaw_().nama_perpustakaan; } catch (e) {}
  }
  return r;
}

/* ============================================================
 *  Utilitas umum
 * ============================================================ */
function props_() { return PropertiesService.getScriptProperties(); }
function terpasang_() { return props_().getProperty('TERPASANG') === '1' && !!props_().getProperty('SS_ID'); }

function ss_() {
  if (_ss) return _ss;
  var id = props_().getProperty('SS_ID');
  if (!id) throw new Error('Aplikasi belum dipasang.');
  _ss = SpreadsheetApp.openById(id);
  return _ss;
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function tms_(iso) {
  var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) throw new Error('Format tanggal tidak valid: ' + iso);
  return Date.UTC(+m[1], +m[2] - 1, +m[3]);
}
/** Selisih hari dari a ke b (b - a). */
function selisih_(a, b) { return Math.round((tms_(b) - tms_(a)) / 86400000); }
function tambahHari_(iso, n) {
  var d = new Date(tms_(iso) + n * 86400000);
  return d.toISOString().slice(0, 10);
}

function uniq_(arr) {
  var seen = {}, out = [];
  arr.forEach(function (x) { if (!seen[x]) { seen[x] = 1; out.push(x); } });
  return out;
}
function idx_(arr, key) {
  var o = {};
  arr.forEach(function (r) { o[r[key]] = r; });
  return o;
}
function sum_(arr, fn) { return arr.reduce(function (a, x) { return a + (Number(fn(x)) || 0); }, 0); }

/* ============================================================
 *  Lapisan database (Google Sheets)
 * ============================================================ */
function cols_(t) { return SKEMA[t].map(function (c) { return c.replace('*', ''); }); }

function sh_(t) {
  var s = ss_().getSheetByName(t);
  if (!s) throw new Error('Sheet "' + t + '" tidak ditemukan di spreadsheet.');
  return s;
}

function norm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v;
}

function all_(t) {
  var s = sh_(t), n = s.getLastRow(), c = cols_(t);
  if (n < 2) return [];
  var v = s.getRange(2, 1, n - 1, c.length).getValues();
  return v.map(function (r) {
    var o = {};
    c.forEach(function (k, i) { o[k] = norm_(r[i]); });
    return o;
  });
}

function insertMany_(t, rows) {
  if (!rows.length) return;
  var s = sh_(t), c = cols_(t), start = s.getLastRow() + 1, akhir = start + rows.length - 1;
  if (akhir > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), akhir - s.getMaxRows() + 50);
  s.getRange(start, 1, rows.length, c.length).setValues(rows.map(function (o) {
    return c.map(function (k) { return (o[k] === undefined || o[k] === null) ? '' : o[k]; });
  }));
}
function insert_(t, obj) { insertMany_(t, [obj]); return obj; }

function update_(t, idcol, id, patch) {
  var s = sh_(t), n = s.getLastRow();
  if (n < 2) throw new Error('Data tidak ditemukan: ' + id);
  var c = cols_(t), ci = c.indexOf(idcol);
  var ids = s.getRange(2, ci + 1, n - 1, 1).getValues(), row = -1;
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) { row = i + 2; break; }
  }
  if (row < 0) throw new Error('Data tidak ditemukan: ' + id);
  var rg = s.getRange(row, 1, 1, c.length), v = rg.getValues()[0];
  Object.keys(patch).forEach(function (k) {
    var j = c.indexOf(k);
    if (j >= 0) v[j] = patch[k];
  });
  rg.setValues([v]);
  return row;
}

function remove_(t, idcol, id) {
  var s = sh_(t), n = s.getLastRow();
  if (n < 2) return false;
  var ci = cols_(t).indexOf(idcol);
  var ids = s.getRange(2, ci + 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) { s.deleteRow(i + 2); return true; }
  }
  return false;
}

function nextId_(t, idcol, prefix, pad) {
  var max = 0;
  all_(t).forEach(function (r) {
    var m = String(r[idcol]).match(/(\d+)$/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return { n: max, make: function (k) { var s = String(max + k); while (s.length < pad) s = '0' + s; return prefix + s; } };
}

function log_(user, aksi, detail) {
  try { insert_('log', { waktu: sekarang_(), pengguna: user, aksi: aksi, detail: detail || '' }); } catch (e) {}
}

/* ============================================================
 *  Pengaturan
 * ============================================================ */
function cfgRaw_() {
  if (_cfg) return _cfg;
  var o = {};
  all_('pengaturan').forEach(function (r) { o[r.kunci] = r.nilai; });
  DEF.forEach(function (d) { if (o[d[0]] === undefined || o[d[0]] === '') o[d[0]] = d[1]; });
  _cfg = o;
  return o;
}

function cfg_() {
  var r = cfgRaw_();
  return {
    nama_perpustakaan: String(r.nama_perpustakaan),
    denda_per_hari: Number(r.denda_per_hari) || 0,
    denda_maksimal: Number(r.denda_maksimal) || 0,
    lama_pinjam_hari: Number(r.lama_pinjam_hari) || 7,
    maks_buku_per_anggota: Number(r.maks_buku_per_anggota) || 3,
    maks_perpanjang: Number(r.maks_perpanjang) || 0,
    blokir_jika_terlambat: String(r.blokir_jika_terlambat) === 'ya'
  };
}

function validasiPengaturan_(p) {
  var out = {};
  var nama = String(p.nama_perpustakaan || '').trim();
  if (!nama) throw new Error('Nama perpustakaan wajib diisi.');
  out.nama_perpustakaan = nama.slice(0, 60);
  function angka(k, label, min, max) {
    var v = Number(p[k]);
    if (!isFinite(v) || v < min || v > max) throw new Error(label + ' harus berupa angka antara ' + min + ' dan ' + max + '.');
    out[k] = String(Math.round(v));
  }
  angka('denda_per_hari', 'Denda per hari', 0, 10000000);
  angka('denda_maksimal', 'Denda maksimal', 0, 100000000);
  angka('lama_pinjam_hari', 'Lama pinjam', 1, 365);
  angka('maks_buku_per_anggota', 'Maksimal buku per anggota', 1, 50);
  angka('maks_perpanjang', 'Maksimal perpanjangan', 0, 10);
  out.blokir_jika_terlambat = (p.blokir_jika_terlambat === true || p.blokir_jika_terlambat === 'ya') ? 'ya' : 'tidak';
  return out;
}

/* ============================================================
 *  Keamanan: hash kata sandi & sesi
 * ============================================================ */
function toHex_(b) {
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}
function hash_(pw, salt) {
  var h = salt + ':' + pw;
  for (var i = 0; i < 200; i++) {
    h = toHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}
function buatUser_(username, nama, role, pw) {
  var salt = Utilities.getUuid().replace(/-/g, '');
  return {
    username: username, nama: nama, role: role, salt: salt, hash: hash_(pw, salt),
    aktif: 'ya', dibuat_pada: sekarang_(), login_terakhir: ''
  };
}
function validUsername_(u) { return /^[a-z0-9._-]{3,30}$/.test(u); }

function buatSesi_(u) {
  var tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('s_' + tok, JSON.stringify({ u: u.username, r: u.role, n: u.nama }), TTL_SESI);
  return tok;
}
function sesi_(tok) {
  if (!tok) throw new Error('SESI_HABIS');
  var v = CacheService.getScriptCache().get('s_' + tok);
  if (!v) throw new Error('SESI_HABIS');
  return JSON.parse(v);
}

/* ============================================================
 *  INSTALLER (dipanggil dari wizard)
 * ============================================================ */
function setupRun(p) {
  try {
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try { return { ok: true, data: pasang_(p || {}) }; }
    finally { lock.releaseLock(); }
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function pasang_(p) {
  if (terpasang_()) throw new Error('Aplikasi sudah terpasang. Pemasangan dikunci demi keamanan.');

  // Perlindungan tambahan: bila identitas pengunjung terbaca, harus pemilik skrip
  var aktif = '', pemilik = '';
  try { aktif = Session.getActiveUser().getEmail(); pemilik = Session.getEffectiveUser().getEmail(); } catch (e) {}
  if (aktif && pemilik && aktif !== pemilik) {
    throw new Error('Pemasangan hanya boleh dilakukan oleh pemilik skrip (' + pemilik + ').');
  }

  var setelan = validasiPengaturan_(p.pengaturan || { nama_perpustakaan: p.nama });
  var adm = p.admin || {};
  var uname = String(adm.username || '').trim().toLowerCase();
  if (!validUsername_(uname)) throw new Error('Username admin 3–30 karakter: huruf, angka, titik, strip, atau garis bawah.');
  if (!String(adm.nama || '').trim()) throw new Error('Nama admin wajib diisi.');
  if (String(adm.password || '').length < 8) throw new Error('Kata sandi admin minimal 8 karakter.');

  var langkah = [], baru = p.mode !== 'ada', ss, sheetAwal = null;

  if (!baru) {
    try { ss = SpreadsheetApp.openByUrl(String(p.url || '').trim()); }
    catch (e) { throw new Error('Spreadsheet tidak bisa dibuka. Periksa tautan dan pastikan akun Anda punya akses edit.'); }
    URUTAN_SHEET.forEach(function (t) {
      var s = ss.getSheetByName(t);
      if (s && s.getLastRow() > 0 && String(s.getRange(1, 1).getValue()) !== '') {
        throw new Error('Spreadsheet itu sudah punya sheet "' + t + '" yang berisi data. Pakai spreadsheet kosong atau pilih "Buat spreadsheet baru".');
      }
    });
    langkah.push('Terhubung ke spreadsheet yang sudah ada');
  } else {
    ss = SpreadsheetApp.create(setelan.nama_perpustakaan + ' — Database Perpustakaan');
    sheetAwal = ss.getSheets()[0];
    langkah.push('Spreadsheet baru dibuat di Google Drive Anda');
  }

  try {
    URUTAN_SHEET.forEach(function (t) {
      var s = ss.getSheetByName(t) || ss.insertSheet(t);
      var c = SKEMA[t], names = cols_(t);
      s.getRange(1, 1, 1, names.length).setValues([names])
        .setFontWeight('bold').setBackground('#b08968').setFontColor('#ffffff');
      s.setFrozenRows(1);
      c.forEach(function (col, i) {
        if (col.indexOf('*') > -1) s.getRange(1, i + 1, s.getMaxRows(), 1).setNumberFormat('@');
        s.setColumnWidth(i + 1, 130);
      });
    });
    if (sheetAwal) ss.deleteSheet(sheetAwal);
    langkah.push('7 tabel dibuat: ' + URUTAN_SHEET.join(', '));

    props_().setProperty('SS_ID', ss.getId());
    _ss = ss; _cfg = null;

    insertMany_('pengaturan', DEF.map(function (d) {
      return { kunci: d[0], nilai: setelan[d[0]] !== undefined ? setelan[d[0]] : d[1], keterangan: d[2] };
    }));
    langkah.push('Pengaturan awal disimpan');

    insert_('pengguna', buatUser_(uname, String(adm.nama).trim(), 'admin', String(adm.password)));
    langkah.push('Akun admin "' + uname + '" dibuat');

    if (p.contoh) { isiContoh_(); langkah.push('Data contoh (buku, anggota, transaksi) ditambahkan'); }

    props_().setProperty('TERPASANG', '1');
    log_(uname, 'pasang', 'Instalasi v' + VERSI);
  } catch (e) {
    props_().deleteProperty('SS_ID');
    throw new Error(String(e.message || e) + (baru ? ' (Spreadsheet yang sempat dibuat: ' + ss.getUrl() + ' — boleh dihapus.)' : ''));
  }

  return { langkah: langkah, url: ss.getUrl(), username: uname };
}

function isiContoh_() {
  var today = hariIni_(), idb = nextId_('buku', 'id_buku', 'B', 4);
  var data = [
    ['Laskar Pelangi', 'Andrea Hirata', 2005, 'Fiksi', 'A1', 3],
    ['Bumi Manusia', 'Pramoedya Ananta Toer', 1980, 'Fiksi Sejarah', 'A2', 2],
    ['Negeri 5 Menara', 'Ahmad Fuadi', 2009, 'Fiksi', 'A3', 3],
    ['Cantik Itu Luka', 'Eka Kurniawan', 2002, 'Fiksi', 'A4', 2],
    ['Bumi', 'Tere Liye', 2014, 'Fiksi', 'A5', 2],
    ['Filosofi Teras', 'Henry Manampiring', 2018, 'Pengembangan Diri', 'B1', 3],
    ['Atomic Habits', 'James Clear', 2018, 'Pengembangan Diri', 'B2', 2],
    ['Sapiens', 'Yuval Noah Harari', 2011, 'Sejarah', 'C1', 2],
    ['Sang Alkemis', 'Paulo Coelho', 1988, 'Filsafat', 'C2', 2],
    ['Clean Code', 'Robert C. Martin', 2008, 'Teknologi', 'D1', 2]
  ];
  insertMany_('buku', data.map(function (d, i) {
    return { id_buku: idb.make(i + 1), isbn: '', judul: d[0], penulis: d[1], penerbit: '', tahun: d[2], kategori: d[3], rak: d[4], stok_total: d[5], stok_tersedia: d[5], sampul_url: '', dibuat_pada: today };
  }));
  var ida = nextId_('anggota', 'id_anggota', 'A', 4);
  var nama = ['Siti Aminah', 'Budi Santoso', 'Rina Wulandari', 'Dimas Pratama'];
  insertMany_('anggota', nama.map(function (n, i) {
    return { id_anggota: ida.make(i + 1), nama: n, email: n.split(' ')[0].toLowerCase() + '@contoh.id', telepon: '0812000000' + (i + 1), alamat: '', status: 'aktif', tgl_daftar: today };
  }));
  var c = cfg_();
  buatPinjam_(c, { id_anggota: 'A0002', ids: ['B0001'], durasi: 7, catatan: 'Contoh transaksi terlambat', tgl: tambahHari_(today, -10) }, 'sistem');
  buatPinjam_(c, { id_anggota: 'A0001', ids: ['B0007', 'B0006'], durasi: 7, catatan: 'Contoh transaksi berjalan', tgl: today }, 'sistem');
}

/* ============================================================
 *  API tunggal (dipanggil google.script.run dari UI)
 * ============================================================ */
function api(aksi, token, p) {
  p = p || {};
  try {
    if (aksi === 'login') return { ok: true, data: aksiLogin_(p) };
    var s = sesi_(token);
    if (aksi === 'logout') { CacheService.getScriptCache().remove('s_' + token); return { ok: true, data: true }; }
    var h = HANDLER[aksi];
    if (!h) throw new Error('Aksi tidak dikenal: ' + aksi);
    if (h.admin && s.r !== 'admin') throw new Error('Hanya admin yang boleh melakukan ini.');
    var data;
    if (h.tulis) {
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { data = h.fn(p, s); } finally { lock.releaseLock(); }
    } else {
      data = h.fn(p, s);
    }
    return { ok: true, data: data };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

var HANDLER = {
  me:               { fn: aksiMe_ },
  dashboard:        { fn: aksiDashboard_ },
  buku_list:        { fn: aksiBukuList_ },
  buku_simpan:      { fn: aksiBukuSimpan_, tulis: 1 },
  buku_hapus:       { fn: aksiBukuHapus_, tulis: 1 },
  anggota_list:     { fn: aksiAnggotaList_ },
  anggota_simpan:   { fn: aksiAnggotaSimpan_, tulis: 1 },
  anggota_hapus:    { fn: aksiAnggotaHapus_, tulis: 1 },
  pinjam_list:      { fn: aksiPinjamList_ },
  pinjam_baru:      { fn: aksiPinjamBaru_, tulis: 1 },
  pinjam_kembali:   { fn: aksiKembali_, tulis: 1 },
  pinjam_perpanjang:{ fn: aksiPerpanjang_, tulis: 1 },
  pengguna_list:    { fn: aksiPenggunaList_, admin: 1 },
  pengguna_simpan:  { fn: aksiPenggunaSimpan_, admin: 1, tulis: 1 },
  pengguna_hapus:   { fn: aksiPenggunaHapus_, admin: 1, tulis: 1 },
  sandi_ganti:      { fn: aksiSandiGanti_, tulis: 1 },
  pengaturan_get:   { fn: aksiPengaturanGet_, admin: 1 },
  pengaturan_simpan:{ fn: aksiPengaturanSimpan_, admin: 1, tulis: 1 }
};

/* ---------- Auth ---------- */
function aksiLogin_(p) {
  var uname = String(p.username || '').trim().toLowerCase(), pw = String(p.password || '');
  var cache = CacheService.getScriptCache(), kk = 'gagal_' + uname;
  var g = Number(cache.get(kk) || 0);
  if (g >= 5) throw new Error('Terlalu banyak percobaan gagal. Coba lagi dalam 5 menit.');
  var u = all_('pengguna').filter(function (x) { return x.username === uname; })[0];
  if (!u || String(u.aktif) !== 'ya' || hash_(pw, String(u.salt)) !== String(u.hash)) {
    cache.put(kk, String(g + 1), 300);
    throw new Error('Username atau kata sandi salah.');
  }
  cache.remove(kk);
  try { update_('pengguna', 'username', u.username, { login_terakhir: sekarang_() }); } catch (e) {}
  return { token: buatSesi_(u), user: { username: u.username, nama: u.nama, role: u.role }, cfg: cfg_() };
}

function aksiMe_(p, s) {
  return { user: { username: s.u, nama: s.n, role: s.r }, cfg: cfg_() };
}

function aksiSandiGanti_(p, s) {
  var u = all_('pengguna').filter(function (x) { return x.username === s.u; })[0];
  if (!u) throw new Error('Pengguna tidak ditemukan.');
  if (hash_(String(p.lama || ''), String(u.salt)) !== String(u.hash)) throw new Error('Kata sandi lama salah.');
  if (String(p.baru || '').length < 8) throw new Error('Kata sandi baru minimal 8 karakter.');
  var salt = Utilities.getUuid().replace(/-/g, '');
  update_('pengguna', 'username', u.username, { salt: salt, hash: hash_(String(p.baru), salt) });
  log_(s.u, 'ganti_sandi', '');
  return true;
}

/* ---------- Perhitungan denda ---------- */
function hitungDenda_(jatuhTempo, sampai, cfg) {
  var telat = Math.max(0, selisih_(jatuhTempo, sampai));
  var d = telat * cfg.denda_per_hari;
  if (cfg.denda_maksimal > 0) d = Math.min(d, cfg.denda_maksimal);
  return { hari: telat, denda: d };
}

/** Gabungkan peminjaman + anggota + detail + buku, denda berjalan dihitung hingga hari ini. */
function gabungPinjam_() {
  var cfg = cfg_(), today = hariIni_();
  var P = all_('peminjaman'), D = all_('detail_peminjaman');
  var A = idx_(all_('anggota'), 'id_anggota'), B = idx_(all_('buku'), 'id_buku');
  var byP = {};
  D.forEach(function (d) { (byP[d.id_peminjaman] = byP[d.id_peminjaman] || []).push(d); });
  return P.map(function (p) {
    var items = (byP[p.id_peminjaman] || []).map(function (d) {
      var b = B[d.id_buku] || {};
      var o = {
        id_detail: d.id_detail, id_buku: d.id_buku, judul: b.judul || '(buku dihapus)', penulis: b.penulis || '',
        status: d.status, tgl_kembali: d.tgl_kembali, hari_terlambat: Number(d.hari_terlambat) || 0, denda: Number(d.denda) || 0
      };
      if (d.status === 'Dipinjam') {
        var h = hitungDenda_(p.tgl_jatuh_tempo, today, cfg);
        o.hari_terlambat = h.hari; o.denda = h.denda; o.berjalan = true;
      }
      return o;
    });
    var aktif = items.filter(function (i) { return i.status === 'Dipinjam'; });
    var telat = aktif.length > 0 && today > p.tgl_jatuh_tempo;
    return {
      id_peminjaman: p.id_peminjaman, id_anggota: p.id_anggota,
      nama_anggota: (A[p.id_anggota] || {}).nama || '(anggota dihapus)',
      tgl_pinjam: p.tgl_pinjam, tgl_jatuh_tempo: p.tgl_jatuh_tempo, tgl_selesai: p.tgl_selesai,
      status: p.status, status_tampil: p.status === 'Selesai' ? 'Selesai' : (telat ? 'Terlambat' : 'Dipinjam'),
      perpanjang: Number(p.perpanjang) || 0, petugas: p.petugas, catatan: p.catatan,
      items: items, denda_total: sum_(items, function (i) { return i.denda; }),
      denda_berjalan: sum_(aktif, function (i) { return i.denda; }), jumlah_aktif: aktif.length,
      bisa_perpanjang: p.status === 'Dipinjam' && !telat && (Number(p.perpanjang) || 0) < cfg.maks_perpanjang
    };
  });
}

/* ---------- Dashboard ---------- */
function aksiDashboard_(p, s) {
  var buku = all_('buku'), ang = all_('anggota'), D = all_('detail_peminjaman');
  var L = gabungPinjam_(), today = hariIni_(), bulan = today.slice(0, 7);
  var hitung = {};
  D.forEach(function (d) { hitung[d.id_buku] = (hitung[d.id_buku] || 0) + 1; });
  function ringkas(b) {
    return { id_buku: b.id_buku, judul: b.judul, penulis: b.penulis, kategori: b.kategori, sampul_url: b.sampul_url,
      stok_tersedia: Number(b.stok_tersedia) || 0, stok_total: Number(b.stok_total) || 0, dipinjam_kali: hitung[b.id_buku] || 0 };
  }
  var pop = buku.filter(function (b) { return hitung[b.id_buku]; }).sort(function (a, b) { return hitung[b.id_buku] - hitung[a.id_buku]; }).slice(0, 10).map(ringkas);
  if (pop.length < 6) {
    var sudah = {}; pop.forEach(function (b) { sudah[b.id_buku] = 1; });
    buku.slice().reverse().forEach(function (b) { if (pop.length < 8 && !sudah[b.id_buku]) pop.push(ringkas(b)); });
  }
  var terlambat = L.filter(function (l) { return l.status_tampil === 'Terlambat'; })
    .sort(function (a, b) { return a.tgl_jatuh_tempo < b.tgl_jatuh_tempo ? -1 : 1; }).slice(0, 6)
    .map(function (l) {
      return { id_peminjaman: l.id_peminjaman, nama_anggota: l.nama_anggota, tgl_jatuh_tempo: l.tgl_jatuh_tempo,
        hari: selisih_(l.tgl_jatuh_tempo, today), denda: l.denda_berjalan,
        judul: l.items.filter(function (i) { return i.status === 'Dipinjam'; }).map(function (i) { return i.judul; }) };
    });
  var terbaru = L.slice().sort(function (a, b) { return a.id_peminjaman < b.id_peminjaman ? 1 : -1; }).slice(0, 6)
    .map(function (l) { return { id_peminjaman: l.id_peminjaman, nama_anggota: l.nama_anggota, tgl_pinjam: l.tgl_pinjam, status_tampil: l.status_tampil, jumlah: l.items.length }; });
  return {
    stats: {
      judul: buku.length,
      eksemplar: sum_(buku, function (b) { return b.stok_total; }),
      tersedia: sum_(buku, function (b) { return b.stok_tersedia; }),
      anggota: ang.filter(function (a) { return a.status === 'aktif'; }).length,
      dipinjam: D.filter(function (d) { return d.status === 'Dipinjam'; }).length,
      terlambat: L.filter(function (l) { return l.status_tampil === 'Terlambat'; }).length,
      denda_berjalan: sum_(L, function (l) { return l.denda_berjalan; }),
      denda_bulan: sum_(D.filter(function (d) { return d.status === 'Dikembalikan' && String(d.tgl_kembali).slice(0, 7) === bulan; }), function (d) { return d.denda; })
    },
    populer: pop, terlambat: terlambat, terbaru: terbaru
  };
}

/* ---------- Buku ---------- */
function aksiBukuList_(p, s) {
  var hitung = {};
  all_('detail_peminjaman').forEach(function (d) { hitung[d.id_buku] = (hitung[d.id_buku] || 0) + 1; });
  return all_('buku').map(function (b) {
    b.stok_total = Number(b.stok_total) || 0; b.stok_tersedia = Number(b.stok_tersedia) || 0;
    b.dipinjam_kali = hitung[b.id_buku] || 0;
    return b;
  });
}

function aksiBukuSimpan_(p, s) {
  var judul = String(p.judul || '').trim();
  if (!judul) throw new Error('Judul buku wajib diisi.');
  var total = parseInt(p.stok_total, 10);
  if (!isFinite(total) || total < 0 || total > 9999) throw new Error('Stok total harus angka 0–9999.');
  var tahun = String(p.tahun || '').trim();
  if (tahun && !/^\d{4}$/.test(tahun)) throw new Error('Tahun terbit harus 4 digit.');
  var isbn = String(p.isbn || '').replace(/[\s-]/g, '');
  var B = all_('buku');
  if (isbn) {
    var dup = B.filter(function (b) { return String(b.isbn) === isbn && b.id_buku !== p.id_buku; })[0];
    if (dup) throw new Error('ISBN ' + isbn + ' sudah dipakai oleh "' + dup.judul + '".');
  }
  var data = {
    isbn: isbn, judul: judul, penulis: String(p.penulis || '').trim(), penerbit: String(p.penerbit || '').trim(),
    tahun: tahun ? Number(tahun) : '', kategori: String(p.kategori || '').trim(), rak: String(p.rak || '').trim(),
    sampul_url: String(p.sampul_url || '').trim(), stok_total: total
  };
  if (p.id_buku) {
    var lama = B.filter(function (b) { return b.id_buku === p.id_buku; })[0];
    if (!lama) throw new Error('Buku tidak ditemukan.');
    var tersedia = (Number(lama.stok_tersedia) || 0) + (total - (Number(lama.stok_total) || 0));
    if (tersedia < 0) throw new Error('Stok total tidak boleh lebih kecil dari jumlah buku yang sedang dipinjam (' + ((Number(lama.stok_total) || 0) - (Number(lama.stok_tersedia) || 0)) + ').');
    data.stok_tersedia = tersedia;
    update_('buku', 'id_buku', p.id_buku, data);
    log_(s.u, 'buku_ubah', p.id_buku + ' ' + judul);
    return { id_buku: p.id_buku };
  }
  data.id_buku = nextId_('buku', 'id_buku', 'B', 4).make(1);
  data.stok_tersedia = total;
  data.dibuat_pada = hariIni_();
  insert_('buku', data);
  log_(s.u, 'buku_tambah', data.id_buku + ' ' + judul);
  return { id_buku: data.id_buku };
}

function aksiBukuHapus_(p, s) {
  var aktif = all_('detail_peminjaman').filter(function (d) { return d.id_buku === p.id_buku && d.status === 'Dipinjam'; });
  if (aktif.length) throw new Error('Buku masih dipinjam (' + aktif.length + ' eksemplar). Tunggu sampai dikembalikan.');
  if (!remove_('buku', 'id_buku', p.id_buku)) throw new Error('Buku tidak ditemukan.');
  log_(s.u, 'buku_hapus', p.id_buku);
  return true;
}

/* ---------- Anggota ---------- */
function aksiAnggotaList_(p, s) {
  var P = idx_(all_('peminjaman'), 'id_peminjaman'), today = hariIni_(), cnt = {}, tel = {};
  all_('detail_peminjaman').forEach(function (d) {
    if (d.status !== 'Dipinjam') return;
    var pj = P[d.id_peminjaman]; if (!pj) return;
    cnt[pj.id_anggota] = (cnt[pj.id_anggota] || 0) + 1;
    if (today > pj.tgl_jatuh_tempo) tel[pj.id_anggota] = true;
  });
  return all_('anggota').map(function (a) {
    a.sedang_pinjam = cnt[a.id_anggota] || 0; a.terlambat = !!tel[a.id_anggota];
    return a;
  });
}

function aksiAnggotaSimpan_(p, s) {
  var nama = String(p.nama || '').trim();
  if (!nama) throw new Error('Nama anggota wajib diisi.');
  var email = String(p.email || '').trim();
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Format email tidak valid.');
  var data = {
    nama: nama, email: email, telepon: String(p.telepon || '').trim(), alamat: String(p.alamat || '').trim(),
    status: p.status === 'nonaktif' ? 'nonaktif' : 'aktif'
  };
  if (p.id_anggota) {
    update_('anggota', 'id_anggota', p.id_anggota, data);
    log_(s.u, 'anggota_ubah', p.id_anggota + ' ' + nama);
    return { id_anggota: p.id_anggota };
  }
  data.id_anggota = nextId_('anggota', 'id_anggota', 'A', 4).make(1);
  data.tgl_daftar = hariIni_();
  insert_('anggota', data);
  log_(s.u, 'anggota_tambah', data.id_anggota + ' ' + nama);
  return { id_anggota: data.id_anggota };
}

function aksiAnggotaHapus_(p, s) {
  var punya = all_('peminjaman').filter(function (x) { return x.id_anggota === p.id_anggota; });
  if (punya.length) throw new Error('Anggota punya riwayat peminjaman. Ubah statusnya menjadi "nonaktif" saja agar riwayat tetap utuh.');
  if (!remove_('anggota', 'id_anggota', p.id_anggota)) throw new Error('Anggota tidak ditemukan.');
  log_(s.u, 'anggota_hapus', p.id_anggota);
  return true;
}

/* ---------- Peminjaman ---------- */
function aksiPinjamList_(p, s) {
  return gabungPinjam_().sort(function (a, b) { return a.id_peminjaman < b.id_peminjaman ? 1 : -1; }).slice(0, 500);
}

function aksiPinjamBaru_(p, s) {
  var r = buatPinjam_(cfg_(), {
    id_anggota: p.id_anggota, ids: p.id_buku, durasi: p.durasi, catatan: p.catatan, tgl: hariIni_()
  }, s.u);
  log_(s.u, 'pinjam', r.id_peminjaman + ' anggota ' + p.id_anggota);
  return r;
}

function buatPinjam_(cfg, o, petugas) {
  var ids = uniq_((o.ids || []).map(String));
  if (!ids.length) throw new Error('Pilih minimal satu buku.');
  var a = all_('anggota').filter(function (x) { return String(x.id_anggota) === String(o.id_anggota); })[0];
  if (!a) throw new Error('Anggota tidak ditemukan.');
  if (a.status !== 'aktif') throw new Error('Anggota berstatus nonaktif dan tidak bisa meminjam.');

  var P = all_('peminjaman'), D = all_('detail_peminjaman'), asli = hariIni_();
  var pAktif = {};
  P.forEach(function (x) { if (x.status === 'Dipinjam' && String(x.id_anggota) === String(a.id_anggota)) pAktif[x.id_peminjaman] = x; });
  var aktif = D.filter(function (d) { return d.status === 'Dipinjam' && pAktif[d.id_peminjaman]; });

  if (aktif.length + ids.length > cfg.maks_buku_per_anggota) {
    throw new Error('Batas pinjam ' + cfg.maks_buku_per_anggota + ' buku. ' + a.nama + ' sedang meminjam ' + aktif.length + ' buku.');
  }
  if (cfg.blokir_jika_terlambat) {
    var telat = aktif.filter(function (d) { return asli > pAktif[d.id_peminjaman].tgl_jatuh_tempo; });
    if (telat.length) throw new Error(a.nama + ' masih punya buku yang terlambat. Selesaikan pengembalian dan denda terlebih dahulu.');
  }

  var B = idx_(all_('buku'), 'id_buku');
  ids.forEach(function (id) {
    var b = B[id];
    if (!b) throw new Error('Buku ' + id + ' tidak ditemukan.');
    if ((Number(b.stok_tersedia) || 0) < 1) throw new Error('Stok "' + b.judul + '" sedang habis.');
  });

  var durasi = Math.max(1, Math.min(365, parseInt(o.durasi, 10) || cfg.lama_pinjam_hari));
  var tgl = o.tgl || asli, tempo = tambahHari_(tgl, durasi);
  var idp = nextId_('peminjaman', 'id_peminjaman', 'P', 5).make(1);
  var gen = nextId_('detail_peminjaman', 'id_detail', 'D', 5);

  insert_('peminjaman', {
    id_peminjaman: idp, id_anggota: a.id_anggota, tgl_pinjam: tgl, tgl_jatuh_tempo: tempo, tgl_selesai: '',
    status: 'Dipinjam', total_denda: 0, perpanjang: 0, petugas: petugas, catatan: String(o.catatan || '').trim()
  });
  insertMany_('detail_peminjaman', ids.map(function (id, i) {
    return { id_detail: gen.make(i + 1), id_peminjaman: idp, id_buku: id, tgl_kembali: '', hari_terlambat: 0, denda: 0, status: 'Dipinjam' };
  }));
  ids.forEach(function (id) {
    update_('buku', 'id_buku', id, { stok_tersedia: (Number(B[id].stok_tersedia) || 0) - 1 });
  });
  return { id_peminjaman: idp, tgl_jatuh_tempo: tempo, jumlah: ids.length };
}

function aksiKembali_(p, s) {
  var cfg = cfg_(), today = hariIni_();
  var ids = uniq_((p.ids || []).map(String));
  if (!ids.length) throw new Error('Pilih buku yang dikembalikan.');
  var D = all_('detail_peminjaman'), P = idx_(all_('peminjaman'), 'id_peminjaman'), B = idx_(all_('buku'), 'id_buku');
  var total = 0, n = 0, tersentuh = {};
  ids.forEach(function (id) {
    var d = D.filter(function (x) { return x.id_detail === id; })[0];
    if (!d || d.status !== 'Dipinjam') return;
    var pj = P[d.id_peminjaman];
    var h = hitungDenda_(pj.tgl_jatuh_tempo, today, cfg);
    update_('detail_peminjaman', 'id_detail', id, { tgl_kembali: today, hari_terlambat: h.hari, denda: h.denda, status: 'Dikembalikan' });
    var b = B[d.id_buku];
    if (b) {
      b.stok_tersedia = Math.min(Number(b.stok_total) || 0, (Number(b.stok_tersedia) || 0) + 1);
      update_('buku', 'id_buku', b.id_buku, { stok_tersedia: b.stok_tersedia });
    }
    total += h.denda; n++; tersentuh[d.id_peminjaman] = 1;
  });
  if (!n) throw new Error('Tidak ada buku yang bisa dikembalikan (mungkin sudah dikembalikan).');
  var D2 = all_('detail_peminjaman');
  Object.keys(tersentuh).forEach(function (idp) {
    var items = D2.filter(function (x) { return x.id_peminjaman === idp; });
    var selesai = items.every(function (x) { return x.status === 'Dikembalikan'; });
    var patch = { total_denda: sum_(items.filter(function (x) { return x.status === 'Dikembalikan'; }), function (x) { return x.denda; }) };
    if (selesai) { patch.status = 'Selesai'; patch.tgl_selesai = today; }
    update_('peminjaman', 'id_peminjaman', idp, patch);
  });
  log_(s.u, 'kembali', n + ' buku, denda ' + total);
  return { jumlah: n, total_denda: total };
}

function aksiPerpanjang_(p, s) {
  var cfg = cfg_(), today = hariIni_();
  var pj = all_('peminjaman').filter(function (x) { return x.id_peminjaman === p.id_peminjaman; })[0];
  if (!pj) throw new Error('Peminjaman tidak ditemukan.');
  if (pj.status !== 'Dipinjam') throw new Error('Peminjaman ini sudah selesai.');
  if (today > pj.tgl_jatuh_tempo) throw new Error('Peminjaman sudah terlambat, tidak bisa diperpanjang. Kembalikan bukunya terlebih dahulu.');
  var k = Number(pj.perpanjang) || 0;
  if (k >= cfg.maks_perpanjang) throw new Error('Batas perpanjangan (' + cfg.maks_perpanjang + 'x) sudah tercapai.');
  var baru = tambahHari_(pj.tgl_jatuh_tempo, cfg.lama_pinjam_hari);
  update_('peminjaman', 'id_peminjaman', pj.id_peminjaman, { tgl_jatuh_tempo: baru, perpanjang: k + 1 });
  log_(s.u, 'perpanjang', pj.id_peminjaman + ' → ' + baru);
  return { tgl_jatuh_tempo: baru };
}

/* ---------- Pengguna (admin) ---------- */
function aksiPenggunaList_(p, s) {
  return all_('pengguna').map(function (u) {
    return { username: u.username, nama: u.nama, role: u.role, aktif: u.aktif, dibuat_pada: u.dibuat_pada, login_terakhir: u.login_terakhir };
  });
}

function aksiPenggunaSimpan_(p, s) {
  var uname = String(p.username || '').trim().toLowerCase();
  if (!validUsername_(uname)) throw new Error('Username 3–30 karakter: huruf, angka, titik, strip, atau garis bawah.');
  var nama = String(p.nama || '').trim();
  if (!nama) throw new Error('Nama wajib diisi.');
  var role = p.role === 'admin' ? 'admin' : 'petugas';
  var aktif = p.aktif === 'tidak' ? 'tidak' : 'ya';
  var ex = all_('pengguna').filter(function (x) { return x.username === uname; })[0];

  if (p.baru) {
    if (ex) throw new Error('Username "' + uname + '" sudah dipakai.');
    if (String(p.password || '').length < 8) throw new Error('Kata sandi minimal 8 karakter.');
    var u = buatUser_(uname, nama, role, String(p.password));
    u.aktif = aktif;
    insert_('pengguna', u);
    log_(s.u, 'pengguna_tambah', uname);
    return true;
  }
  if (!ex) throw new Error('Pengguna tidak ditemukan.');
  if (uname === s.u && (role !== 'admin' || aktif === 'tidak')) throw new Error('Anda tidak bisa menurunkan peran atau menonaktifkan akun sendiri.');
  var patch = { nama: nama, role: role, aktif: aktif };
  if (p.password) {
    if (String(p.password).length < 8) throw new Error('Kata sandi minimal 8 karakter.');
    patch.salt = Utilities.getUuid().replace(/-/g, '');
    patch.hash = hash_(String(p.password), patch.salt);
  }
  update_('pengguna', 'username', uname, patch);
  log_(s.u, 'pengguna_ubah', uname);
  return true;
}

function aksiPenggunaHapus_(p, s) {
  var uname = String(p.username || '').toLowerCase();
  if (uname === s.u) throw new Error('Anda tidak bisa menghapus akun sendiri.');
  if (!remove_('pengguna', 'username', uname)) throw new Error('Pengguna tidak ditemukan.');
  log_(s.u, 'pengguna_hapus', uname);
  return true;
}

/* ---------- Pengaturan (admin) ---------- */
function aksiPengaturanGet_(p, s) {
  var c = cfg_();
  c.blokir_jika_terlambat = c.blokir_jika_terlambat ? 'ya' : 'tidak';
  return { cfg: c, url_spreadsheet: ss_().getUrl(), versi: VERSI };
}

function aksiPengaturanSimpan_(p, s) {
  var v = validasiPengaturan_(p);
  Object.keys(v).forEach(function (k) {
    try { update_('pengaturan', 'kunci', k, { nilai: v[k] }); }
    catch (e) {
      var d = DEF.filter(function (x) { return x[0] === k; })[0];
      insert_('pengaturan', { kunci: k, nilai: v[k], keterangan: d ? d[2] : '' });
    }
  });
  _cfg = null;
  log_(s.u, 'pengaturan', '');
  return cfg_();
}
