/**
 * KAS RUKUN KEMATIAN - Backend Google Apps Script
 * Membuat sheet otomatis + menjadi API JSON untuk UI yang di-host di GitHub Pages.
 *
 * LANGKAH PASANG (sekali saja)
 * 1. Buka script.google.com > Proyek baru > tempel seluruh kode ini ke Code.gs.
 * 2. Pilih fungsi setup() lalu Jalankan. Setujui izin. Spreadsheet "Kas Rukun Kematian (Data)"
 *    dibuat otomatis, lengkap dengan sheet, judul kolom, dan email Anda sebagai Bendahara.
 *    (Alternatif: buat Google Sheet kosong > Ekstensi > Apps Script > tempel kode ini > setup().)
 * 3. Google Cloud Console > APIs & Services > Credentials > Create OAuth client ID > Web application.
 *    Authorized JavaScript origins: alamat GitHub Pages Anda, mis. https://namaanda.github.io
 *    Salin Client ID.
 * 4. Di Apps Script: Project Settings > Script properties > tambah
 *      CLIENT_ID    = (Client ID dari langkah 3)
 *      PUBLIC_READ  = true   (true = tamu boleh melihat data; false = hanya email terdaftar)
 * 5. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *    Salin URL yang berakhiran /exec, itu adalah API_URL untuk UI.
 *    Setiap mengubah kode: Deploy > Manage deployments > Edit > New version.
 *
 * KEAMANAN: akses "Anyone" hanya membuka pintu. Setiap aksi tulis wajib membawa ID token Google
 * yang diverifikasi di server, dan emailnya harus ada di sheet Pengguna (aktif).
 */

const NAMA_BUKU = 'Kas Rukun Kematian';
const SHEETS = {
  Transaksi:   ['id', 'tahun', 'seq', 'no_buku', 'tanggal', 'uraian', 'keterangan', 'jenis', 'masuk', 'keluar', 'dibuat_oleh', 'diubah'],
  Konfigurasi: ['tahun', 'saldo_awal', 'ketua', 'bendahara', 'tempat', 'tgl_laporan'],
  Honor:       ['id', 'tahun', 'urutan', 'nama', 'jumlah'],
  Pengguna:    ['email', 'nama', 'peran', 'aktif'],
  Log:         ['waktu', 'email', 'aksi', 'detail']
};
const TEXT_COLS = { Transaksi: ['tanggal', 'uraian', 'keterangan', 'jenis', 'dibuat_oleh', 'diubah'], Konfigurasi: ['ketua', 'bendahara', 'tempat', 'tgl_laporan'], Honor: ['nama'], Pengguna: ['email', 'nama', 'peran'], Log: ['aksi', 'detail'] };
const MONEY_COLS = { Transaksi: ['masuk', 'keluar'], Konfigurasi: ['saldo_awal'], Honor: ['jumlah'] };
const PERAN = ['Bendahara', 'Ketua', 'Pengurus'];
const JENIS = ['k', 'in', 'out']; // k = warga meninggal, in = uang masuk lain, out = uang keluar lain

/* ================= PEMASANGAN ================= */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SPREADSHEET_ID');
  if (id) ss = SpreadsheetApp.openById(id);
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create(NAMA_BUKU + ' (Data)');

  ss.setSpreadsheetLocale('en_US');

  props.setProperty('SPREADSHEET_ID', ss.getId());
  if (!props.getProperty('PUBLIC_READ')) props.setProperty('PUBLIC_READ', 'true');

  Object.keys(SHEETS).forEach(function (name) {
    const heads = SHEETS[name];
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, heads.length).setValues([heads])
      .setFontWeight('bold').setBackground('#234e7a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    const rows = Math.max(sh.getMaxRows() - 1, 1);
    (TEXT_COLS[name] || []).forEach(function (c) { sh.getRange(2, heads.indexOf(c) + 1, rows, 1).setNumberFormat('@'); });
    (MONEY_COLS[name] || []).forEach(function (c) { sh.getRange(2, heads.indexOf(c) + 1, rows, 1).setNumberFormat('#,##0'); });
    sh.autoResizeColumns(1, heads.length);
  });

  const email = (Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '').toLowerCase();
  if (email && !rows_('Pengguna').length) put_('Pengguna', { email: email, nama: 'Bendahara', peran: 'Bendahara', aktif: true });
  if (!rows_('Konfigurasi').length) put_('Konfigurasi', { tahun: new Date().getFullYear(), saldo_awal: 0, ketua: '', bendahara: '', tempat: 'Pelem', tgl_laporan: '' });

  rebuildRingkasan_();
  const old = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1') || ss.getSheetByName('Lembar1');
  if (old && old.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(old);
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Berikutnya: isi CLIENT_ID di Script properties, lalu Deploy sebagai Web app.');
}

/** Sheet Ringkasan berisi rumus, bisa dibaca langsung tanpa UI. */
function rebuildRingkasan_() {
  const ss = ss_();
  const sh = ss.getSheetByName('Ringkasan') || ss.insertSheet('Ringkasan', 0);
  sh.clear();
  const heads = ['Tahun', 'Saldo awal', 'Dana masuk', 'Dana keluar', 'Saldo buku kas', 'Honor petugas', 'Sisa dibawa ke tahun berikut', 'Warga meninggal'];
  sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight('bold').setBackground('#234e7a').setFontColor('#ffffff');
  const years = rows_('Konfigurasi').map(function (c) { return +c.tahun; }).sort(function (a, b) { return a - b; });
  const f = years.map(function (y, i) {
    const r = i + 2, find = 'INDEX(Konfigurasi!$B:$B,MATCH(A' + r + ',Konfigurasi!$A:$A,0))';
    const awal = i === 0 ? '=N(' + find + ')' : '=IF(ISNUMBER(' + find + '),' + find + ',G' + (r - 1) + ')';
    return [y, awal,
      '=SUMIFS(Transaksi!$I:$I,Transaksi!$B:$B,A' + r + ')',
      '=SUMIFS(Transaksi!$J:$J,Transaksi!$B:$B,A' + r + ')',
      '=B' + r + '+C' + r + '-D' + r,
      '=SUMIFS(Honor!$E:$E,Honor!$B:$B,A' + r + ')',
      '=E' + r + '-F' + r,
      '=COUNTIFS(Transaksi!$B:$B,A' + r + ',Transaksi!$H:$H,"k")'];
  });
  if (f.length) {
    sh.getRange(2, 1, f.length, heads.length).setFormulas(f);
    sh.getRange(2, 2, f.length, 6).setNumberFormat('#,##0');
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, heads.length);
}

/* ================= TITIK MASUK API ================= */

function doGet(e) {
  const a = (e && e.parameter && e.parameter.action) || 'ping';
  try {
    if (a === 'ping') return json_({ ok: true, app: NAMA_BUKU });
    if (a === 'all') {
      if (!publicRead_()) return json_({ ok: false, error: 'login' });
      return json_({ ok: true, data: readAll_(), user: null });
    }
    return json_({ ok: false, error: 'Aksi tidak dikenal.' });
  } catch (err) { return json_({ ok: false, error: msg_(err) }); }
}

/** UI mengirim POST bertipe text/plain agar tidak memicu preflight CORS. Isi: {action, token, payload}. */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (_) { return json_({ ok: false, error: 'Format permintaan salah.' }); }
  const act = String(req.action || ''), p = req.payload || {};
  try {
    const u = auth_(req.token);
    if (act === 'me') return json_({ ok: true, user: u ? pub_(u) : null });
    if (act === 'all') {
      if (!u && !publicRead_()) return json_({ ok: false, error: 'login' });
      return json_({ ok: true, data: readAll_(), user: u ? pub_(u) : null });
    }
    if (!u) return json_({ ok: false, error: 'Masuk dengan email terdaftar untuk melakukan aksi ini.' });
    if (!H[act]) return json_({ ok: false, error: 'Aksi tidak dikenal.' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const extra = H[act](p, u) || {};
      log_(u.email, act, JSON.stringify(p).slice(0, 400));
      return json_(Object.assign({ ok: true, data: readAll_() }, extra));
    } finally { lock.releaseLock(); }
  } catch (err) { return json_({ ok: false, error: msg_(err) }); }
}

/* ================= AKSI (hanya untuk pengguna terdaftar) ================= */

const H = {
  'tx.add': function (p, u) {
    const th = open_(year_(p.tahun));
    const list = [norm_(p, th)];
    (p.extras || []).forEach(function (x) {
      if (x.j !== 'in' && x.j !== 'out') throw new Error('Jenis baris tambahan salah.');
      list.push(norm_({ jenis: x.j, tgl: p.tgl, uraian: x.nama, masuk: x.j === 'in' ? x.jumlah : 0, keluar: x.j === 'out' ? x.jumlah : 0 }, th));
    });
    let seq = rows_('Transaksi').reduce(function (m, r) { return Math.max(m, +r.seq || 0); }, 0);
    list.forEach(function (t) {
      t.id = Utilities.getUuid(); t.tahun = th; t.seq = ++seq; t.dibuat_oleh = u.email; t.diubah = now_();
      put_('Transaksi', t);
    });
  },
  'tx.update': function (p, u) {
    const r = rows_('Transaksi').filter(function (x) { return x.id === p.id; })[0];
    if (!r) throw new Error('Catatan tidak ditemukan.');
    const t = norm_(Object.assign({}, p, { jenis: r.jenis }), +r.tahun);
    t.diubah = now_(); t.dibuat_oleh = r.dibuat_oleh || u.email;
    set_('Transaksi', r._row, t);
  },
  'tx.delete': function (p) {
    const r = rows_('Transaksi').filter(function (x) { return x.id === p.id; })[0];
    if (!r) throw new Error('Catatan tidak ditemukan.');
    sheet_('Transaksi').deleteRow(r._row);
  },
  'config.save': function (p) {
    const th = year_(p.tahun), c = rows_('Konfigurasi').filter(function (x) { return +x.tahun === th; })[0];
    if (!c) throw new Error('Tahun belum dibuka.');
    const awal = (p.saldo_awal === null || p.saldo_awal === '' || p.saldo_awal === undefined) ? '' : num_(p.saldo_awal);
    set_('Konfigurasi', c._row, { saldo_awal: awal, ketua: str_(p.ketua, 80), bendahara: str_(p.bendahara, 80), tempat: str_(p.tempat, 80), tgl_laporan: date_(p.tglLap, true) });
    rows_('Honor').filter(function (h) { return +h.tahun === th; }).reverse().forEach(function (h) { sheet_('Honor').deleteRow(h._row); });
    (p.honor || []).slice(0, 30).forEach(function (h, i) {
      const nama = str_(h.nama, 80), jml = num_(h.jumlah);
      if (nama || jml) put_('Honor', { id: Utilities.getUuid(), tahun: th, urutan: i + 1, nama: nama, jumlah: jml });
    });
  },
  'year.open': function (p) {
    const ys = rows_('Konfigurasi').map(function (c) { return +c.tahun; }), last = Math.max.apply(null, ys), th = year_(p.tahun);
    if (th !== last + 1) throw new Error('Hanya bisa membuka tahun ' + (last + 1) + '.');
    const prev = rows_('Konfigurasi').filter(function (c) { return +c.tahun === last; })[0];
    put_('Konfigurasi', { tahun: th, saldo_awal: '', ketua: prev.ketua, bendahara: prev.bendahara, tempat: prev.tempat, tgl_laporan: '' });
    rebuildRingkasan_();
  },
  'user.list': function (p, u) { need_(u); return { users: rows_('Pengguna').map(pub_) }; },
  'user.add': function (p, u) {
    need_(u);
    const email = String(p.email || '').trim().toLowerCase(), nama = str_(p.nama, 80);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !nama) throw new Error('Isi nama dan email yang benar.');
    if (rows_('Pengguna').some(function (x) { return String(x.email).toLowerCase() === email; })) throw new Error('Email sudah terdaftar.');
    put_('Pengguna', { email: email, nama: nama, peran: PERAN.indexOf(p.peran) >= 0 ? p.peran : 'Pengurus', aktif: true });
    return { users: rows_('Pengguna').map(pub_) };
  },
  'user.remove': function (p, u) {
    need_(u);
    const email = String(p.email || '').toLowerCase();
    if (email === u.email) throw new Error('Tidak bisa menghapus akun sendiri.');
    const r = rows_('Pengguna').filter(function (x) { return String(x.email).toLowerCase() === email; })[0];
    if (!r) throw new Error('Email tidak ditemukan.');
    sheet_('Pengguna').deleteRow(r._row);
    return { users: rows_('Pengguna').map(pub_) };
  }
};

/* ================= AUTENTIKASI ================= */

function auth_(token) {
  if (!token) return null;
  const clientId = prop_('CLIENT_ID');
  if (!clientId) throw new Error('CLIENT_ID belum diisi di Script properties.');
  const cache = CacheService.getScriptCache();
  const key = 'tok_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  let email = cache.get(key);
  if (!email) {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const t = JSON.parse(res.getContentText());
    const left = +t.exp - Math.floor(Date.now() / 1000);
    if (t.aud !== clientId || String(t.email_verified) !== 'true' || left <= 0) return null;
    email = String(t.email).toLowerCase();
    cache.put(key, email, Math.min(300, left));
  }
  const u = rows_('Pengguna').filter(function (x) { return String(x.email).toLowerCase() === email && ['TRUE', 'YA', '1'].indexOf(String(x.aktif).toUpperCase()) >= 0; })[0];
  return u ? Object.assign({}, u, { email: email }) : null;
}
function need_(u) { if (u.peran !== 'Bendahara') throw new Error('Hanya Bendahara yang boleh mengelola email terdaftar.'); }
function pub_(u) { return { email: String(u.email).toLowerCase(), nama: u.nama, peran: u.peran }; }

/* ================= DATA ================= */

function readAll_() {
  const hon = rows_('Honor');
  const years = rows_('Konfigurasi').map(function (c) {
    return {
      tahun: +c.tahun, saldo_awal: c.saldo_awal === '' ? null : +c.saldo_awal,
      ketua: String(c.ketua || ''), bendahara: String(c.bendahara || ''), tempat: String(c.tempat || ''), tglLap: d_(c.tgl_laporan),
      honor: hon.filter(function (h) { return +h.tahun === +c.tahun; }).sort(function (a, b) { return a.urutan - b.urutan; })
        .map(function (h) { return { nama: String(h.nama || ''), jumlah: +h.jumlah || 0 }; })
    };
  }).sort(function (a, b) { return a.tahun - b.tahun; });
  const tx = rows_('Transaksi').map(function (r) {
    return { id: r.id, tahun: +r.tahun, seq: +r.seq || 0, no: r.no_buku === '' ? null : +r.no_buku, tgl: d_(r.tanggal),
      uraian: String(r.uraian || ''), ket: String(r.keterangan || ''), jenis: r.jenis, masuk: +r.masuk || 0, keluar: +r.keluar || 0 };
  });
  return { years: years, tx: tx };
}

function norm_(o, th) {
  const jenis = o.jenis;
  if (JENIS.indexOf(jenis) < 0) throw new Error('Jenis catatan salah.');
  const tgl = date_(o.tgl, false);
  if (+tgl.slice(0, 4) !== th) throw new Error('Tanggal harus di tahun ' + th + '.');
  const uraian = str_(o.uraian, 120);
  if (!uraian) throw new Error(jenis === 'k' ? 'Isi nama almarhum.' : 'Isi keperluannya.');
  const masuk = jenis === 'out' ? 0 : num_(o.masuk), keluar = jenis === 'in' ? 0 : num_(o.keluar);
  if (jenis !== 'out' && masuk <= 0) throw new Error('Isi jumlah uang masuk.');
  if (jenis === 'out' && keluar <= 0) throw new Error('Isi jumlah uang keluar.');
  const no = jenis === 'k' && o.no !== '' && o.no != null ? Math.round(+o.no) || '' : '';
  return { no_buku: no, tanggal: tgl, uraian: uraian, keterangan: str_(o.ket, 160), jenis: jenis, masuk: masuk, keluar: keluar };
}
function year_(v) {
  const y = Math.round(+v);
  if (!(y >= 2000 && y <= 2100)) throw new Error('Tahun tidak valid.');
  return y;
}
function open_(y) { if (!rows_('Konfigurasi').some(function (c) { return +c.tahun === y; })) throw new Error('Buku tahun ' + y + ' belum dibuka.'); return y; }
function num_(v) { const n = Math.round(+v); if (!isFinite(n) || n < 0 || n > 1e12) throw new Error('Nominal tidak valid.'); return n; }
function str_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 200); }
function date_(v, optional) {
  const s = String(v || '').trim();
  if (!s && optional) return '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || isNaN(new Date(s + 'T00:00:00Z'))) throw new Error('Tanggal tidak valid.');
  return s;
}
function d_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v || ''); }
function now_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss"); }

/* ================= UTILITAS SHEET ================= */

let _ss;
function ss_() {
  if (_ss) return _ss;
  const id = prop_('SPREADSHEET_ID');
  _ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!_ss) throw new Error('Jalankan setup() dulu.');
  return _ss;
}
function sheet_(n) { const s = ss_().getSheetByName(n); if (!s) throw new Error('Sheet ' + n + ' belum ada. Jalankan setup().'); return s; }
function rows_(name) {
  const v = sheet_(name).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { const o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; })
    .filter(function (o) { return o[h[0]] !== '' && o[h[0]] !== null; });
}
function put_(name, obj) {
  const sh = sheet_(name), h = SHEETS[name];
  sh.getRange(sh.getLastRow() + 1, 1, 1, h.length).setValues([h.map(function (k) { return obj[k] === undefined || obj[k] === null ? '' : obj[k]; })]);
}
function set_(name, row, obj) {
  const sh = sheet_(name), h = SHEETS[name];
  Object.keys(obj).forEach(function (k) { const c = h.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(obj[k]); });
}
function log_(email, aksi, detail) { try { put_('Log', { waktu: now_(), email: email, aksi: aksi, detail: detail }); } catch (_) {} }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function publicRead_() { return prop_('PUBLIC_READ') !== 'false'; }
function msg_(e) { return String((e && e.message) || e); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
