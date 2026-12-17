/**
 * KAS RUKUN KEMATIAN - Backend Google Apps Script
 * Membuat sheet otomatis + menjadi API JSON untuk UI yang di-host di GitHub Pages.
 *
 * LANGKAH PASANG / PERBARUI
 * 1. Buka script.google.com > proyek Anda > ganti seluruh isi Code.gs dengan kode ini.
 * 2. Jika belum pernah setup: pilih fungsi setup() lalu Jalankan.
 * 3. Untuk memasukkan data buku tahun 2025 dari laporan PDF: pilih fungsi seed2025() lalu Jalankan (cukup sekali).
 * 4. Pastikan Script properties memiliki PUBLIC_READ = true.
 * 5. Deploy > Manage deployments > Edit (ikon pensil) > Version: New version > Deploy.
 *    (Jika deploy baru: Execute as: Me, Who has access: Anyone / Siapa saja.)
 */

const NAMA_BUKU = 'Kas Rukun Kematian';
const SHEETS = {
  Transaksi:   ['id', 'tahun', 'seq', 'no_buku', 'tanggal', 'uraian', 'keterangan', 'jenis', 'masuk', 'keluar', 'dibuat_oleh', 'diubah'],
  Konfigurasi: ['tahun', 'saldo_awal', 'ketua', 'bendahara', 'tempat', 'tgl_laporan'],
  Honor:       ['id', 'tahun', 'urutan', 'nama', 'jumlah'],
  Pengguna:    ['email', 'nama', 'peran', 'aktif', 'kelola_akses'],
  Aplikasi:    ['kunci', 'nilai'],
  Log:         ['waktu', 'email', 'aksi', 'detail']
};
const TEXT_COLS = {
  Transaksi: ['tanggal', 'uraian', 'keterangan', 'jenis', 'dibuat_oleh', 'diubah'],
  Konfigurasi: ['ketua', 'bendahara', 'tempat', 'tgl_laporan'],
  Honor: ['nama'],
  Pengguna: ['email', 'nama', 'peran'],
  Aplikasi: ['kunci', 'nilai'],
  Log: ['aksi', 'detail']
};
const MONEY_COLS = { Transaksi: ['masuk', 'keluar'], Konfigurasi: ['saldo_awal'], Honor: ['jumlah'] };
const PERAN = ['Bendahara', 'Ketua', 'Pengurus', 'Pengelola Sistem'];
const JENIS = ['k', 'in', 'out']; // k = warga meninggal, in = uang masuk lain, out = uang keluar lain
const DEFAULT_APP = {
  namaAplikasi: 'Kas Rukun Kematian',
  subjudul: 'Dsn. Singgahan, Ds. Pelem',
  kop1: 'LAPORAN KEUANGAN',
  kop2: 'RUKUN KEMATIAN DSN. SINGGAHAN, DS. PELEM',
  kop3: ''
};

/* ================= PEMASANGAN & SEED 2025 ================= */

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
  if (email && !rows_('Pengguna').length) {
    put_('Pengguna', { email: email, nama: 'Pengelola Sistem', peran: 'Pengelola Sistem', aktif: true, kelola_akses: true });
  }
  if (!rows_('Konfigurasi').length) put_('Konfigurasi', { tahun: new Date().getFullYear(), saldo_awal: 0, ketua: '', bendahara: '', tempat: 'Pelem', tgl_laporan: '' });
  if (!rows_('Aplikasi').length) {
    Object.keys(DEFAULT_APP).forEach(function (k) { put_('Aplikasi', { kunci: k, nilai: DEFAULT_APP[k] }); });
  }

  rebuildRingkasan_();
  const old = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1') || ss.getSheetByName('Lembar1');
  if (old && old.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(old);
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Berikutnya: Deploy sebagai Web app (Execute as: Me, Who has access: Anyone / Siapa saja).');
}

/** Jalankan fungsi ini SEKALI di editor Apps Script untuk mengisi Buku Tahun 2025 sesuai laporan PDF. */
function seed2025() {
  ss_();
  const existingTx2025 = rows_('Transaksi').filter(function (t) { return +t.tahun === 2025; });
  if (existingTx2025.length > 0) {
    Logger.log('Transaksi tahun 2025 sudah ada (' + existingTx2025.length + ' baris). Tidak ada duplikasi.');
    return;
  }

  const cfg2025 = rows_('Konfigurasi').filter(function (c) { return +c.tahun === 2025; })[0];
  const dataCfg = { tahun: 2025, saldo_awal: 895000, ketua: 'ASNAPUN', bendahara: 'MAHMUDI', tempat: 'Pelem', tgl_laporan: '2026-01-01' };
  if (cfg2025) set_('Konfigurasi', cfg2025._row, dataCfg);
  else put_('Konfigurasi', dataCfg);

  const items2025 = [
    { no: '', tgl: '2025-01-01', uraian: 'Dari My Republic', ket: '',               jenis: 'in',  masuk: 700000,  keluar: 0 },
    { no: 3,  tgl: '2025-01-05', uraian: 'Wiyono',           ket: '',               jenis: 'k',   masuk: 771000,  keluar: 600000 },
    { no: 4,  tgl: '2025-03-03', uraian: 'Maslikah',         ket: '',               jenis: 'k',   masuk: 502000,  keluar: 600000 },
    { no: 5,  tgl: '2025-04-16', uraian: 'Supardi',          ket: '',               jenis: 'k',   masuk: 1270000, keluar: 600000 },
    { no: 6,  tgl: '2025-06-03', uraian: 'Ismi',             ket: '',               jenis: 'k',   masuk: 787000,  keluar: 600000 },
    { no: 7,  tgl: '2025-06-05', uraian: 'Supri',            ket: '',               jenis: 'k',   masuk: 368000,  keluar: 0 },
    { no: '', tgl: '2025-06-05', uraian: 'Sumbangan Makam',  ket: '',               jenis: 'in',  masuk: 1000000, keluar: 0 },
    { no: 8,  tgl: '2025-07-16', uraian: 'Gatot N',          ket: '',               jenis: 'k',   masuk: 757000,  keluar: 600000 },
    { no: '', tgl: '2025-07-19', uraian: 'Beli Papan',       ket: '',               jenis: 'out', masuk: 0,       keluar: 320000 },
    { no: 9,  tgl: '2025-07-24', uraian: 'Kozin',            ket: '',               jenis: 'k',   masuk: 1387000, keluar: 600000 },
    { no: 10, tgl: '2025-08-26', uraian: 'Rukadi',           ket: '',               jenis: 'k',   masuk: 865000,  keluar: 600000 },
    { no: '', tgl: '2025-09-26', uraian: 'Janiyah',          ket: 'H. Soebiyanto',  jenis: 'in',  masuk: 1000000, keluar: 0 },
    { no: 11, tgl: '2025-10-10', uraian: 'Misdi',            ket: '',               jenis: 'k',   masuk: 1048000, keluar: 600000 },
    { no: '', tgl: '2025-10-10', uraian: 'Sumbangan Makam',  ket: 'Kel. Lia Saiful',jenis: 'in',  masuk: 500000,  keluar: 0 },
    { no: '', tgl: '2025-10-10', uraian: 'Sumbangan Tower',  ket: '',               jenis: 'in',  masuk: 1000000, keluar: 0 },
    { no: 12, tgl: '2025-11-01', uraian: 'Parman',           ket: 'Nov 2025',       jenis: 'k',   masuk: 720000,  keluar: 600000 },
    { no: 13, tgl: '2025-11-25', uraian: 'Suryatin',         ket: '',               jenis: 'k',   masuk: 1165000, keluar: 600000 },
    { no: '', tgl: '2025-11-25', uraian: 'Beli Papan',       ket: '',               jenis: 'out', masuk: 0,       keluar: 350000 },
    { no: 14, tgl: '2025-12-06', uraian: 'Ariani',           ket: '',               jenis: 'k',   masuk: 1262000, keluar: 600000 },
    { no: 15, tgl: '2025-12-12', uraian: 'Sumarlin',         ket: '',               jenis: 'k',   masuk: 996000,  keluar: 600000 }
  ];

  let seq = rows_('Transaksi').reduce(function (m, r) { return Math.max(m, +r.seq || 0); }, 0);
  const ts = now_();
  items2025.forEach(function (it) {
    put_('Transaksi', {
      id: Utilities.getUuid(), tahun: 2025, seq: ++seq,
      no_buku: it.no, tanggal: it.tgl, uraian: it.uraian, keterangan: it.ket,
      jenis: it.jenis, masuk: it.masuk, keluar: it.keluar,
      dibuat_oleh: 'seed2025', diubah: ts
    });
  });

  rows_('Honor').filter(function (h) { return +h.tahun === 2025; }).reverse().forEach(function (h) { sheet_('Honor').deleteRow(h._row); });
  [
    { nama: 'Sutrisno', jumlah: 1500000 },
    { nama: 'Juni',     jumlah: 500000 },
    { nama: 'Juni',     jumlah: 500000 },
    { nama: 'Kolik',    jumlah: 650000 }
  ].forEach(function (h, i) {
    put_('Honor', { id: Utilities.getUuid(), tahun: 2025, urutan: i + 1, nama: h.nama, jumlah: h.jumlah });
  });

  // Jika buku 2026 masih kosong dengan saldo_awal 0, kosongkan agar otomatis meneruskan sisa 2025 (Rp 5.973.000)
  const cfg2026 = rows_('Konfigurasi').filter(function (c) { return +c.tahun === 2026; })[0];
  const tx2026 = rows_('Transaksi').filter(function (t) { return +t.tahun === 2026; });
  if (cfg2026 && !tx2026.length && +cfg2026.saldo_awal === 0) {
    set_('Konfigurasi', cfg2026._row, { saldo_awal: '' });
  }

  rebuildRingkasan_();
  Logger.log('Data tahun buku 2025 berhasil diisi (Saldo akhir dibawa ke 2026: Rp 5.973.000).');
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
    if (a === 'user.list') {
      if (!publicRead_()) return json_({ ok: false, error: 'login' });
      return json_({ ok: true, users: readUsers_() });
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
    if (act === 'auth.login') {
      const loginEmail = String(p.email || req.token || '').trim().toLowerCase();
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(loginEmail)) {
        return json_({ ok: false, error: 'Masukkan format email yang valid.' });
      }
      const matched = auth_(loginEmail);
      if (!matched) {
        return json_({ ok: false, error: 'Email "' + loginEmail + '" belum terdaftar atau nonaktif.' });
      }
      return json_({ ok: true, user: pub_(matched), data: readAll_() });
    }
    const u = auth_(req.token || req.email);
    if (act === 'me') return json_({ ok: true, user: u ? pub_(u) : null });
    if (act === 'user.list') {
      if (!u && !publicRead_()) return json_({ ok: false, error: 'login' });
      return json_({ ok: true, users: readUsers_() });
    }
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
    rebuildRingkasan_();
  },
  'year.open': function (p) {
    const ys = rows_('Konfigurasi').map(function (c) { return +c.tahun; });
    const th = year_(p.tahun);
    if (ys.indexOf(th) >= 0) throw new Error('Buku tahun ' + th + ' sudah ada.');
    const prev = rows_('Konfigurasi').filter(function (c) { return +c.tahun < th; })
      .sort(function (a, b) { return +b.tahun - +a.tahun; })[0] || {};
    put_('Konfigurasi', { tahun: th, saldo_awal: '', ketua: prev.ketua || '', bendahara: prev.bendahara || '', tempat: prev.tempat || 'Pelem', tgl_laporan: '' });
    rebuildRingkasan_();
  },
  'year.update': function (p) {
    const th = year_(p.tahun), thBaru = year_(p.tahunBaru || p.tahun);
    const c = rows_('Konfigurasi').filter(function (x) { return +x.tahun === th; })[0];
    if (!c) throw new Error('Tahun belum dibuka.');
    if (thBaru !== th && rows_('Konfigurasi').some(function (x) { return +x.tahun === thBaru; })) {
      throw new Error('Buku tahun ' + thBaru + ' sudah ada.');
    }
    const awal = (p.saldo_awal === null || p.saldo_awal === '' || p.saldo_awal === undefined) ? '' : num_(p.saldo_awal);
    set_('Konfigurasi', c._row, { tahun: thBaru, saldo_awal: awal, ketua: str_(p.ketua, 80), bendahara: str_(p.bendahara, 80), tempat: str_(p.tempat, 80), tgl_laporan: date_(p.tglLap, true) });
    if (thBaru !== th) {
      rows_('Honor').filter(function (h) { return +h.tahun === th; }).forEach(function (h) { set_('Honor', h._row, { tahun: thBaru }); });
      rows_('Transaksi').filter(function (t) { return +t.tahun === th; }).forEach(function (t) {
        const tgl = d_(t.tanggal);
        set_('Transaksi', t._row, { tahun: thBaru, tanggal: /^\d{4}-/.test(tgl) ? (thBaru + tgl.slice(4)) : tgl });
      });
    }
    rebuildRingkasan_();
  },
  'year.delete': function (p) {
    const th = year_(p.tahun);
    const c = rows_('Konfigurasi').filter(function (x) { return +x.tahun === th; })[0];
    if (!c) throw new Error('Tahun tidak ditemukan.');
    rows_('Transaksi').filter(function (t) { return +t.tahun === th; }).reverse().forEach(function (t) { sheet_('Transaksi').deleteRow(t._row); });
    rows_('Honor').filter(function (h) { return +h.tahun === th; }).reverse().forEach(function (h) { sheet_('Honor').deleteRow(h._row); });
    sheet_('Konfigurasi').deleteRow(c._row);
    rebuildRingkasan_();
  },
  'user.list': function () { return { users: readUsers_() }; },
  'user.add': function (p, u) {
    need_(u);
    const email = String(p.email || '').trim().toLowerCase(), nama = str_(p.nama, 80);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !nama) throw new Error('Isi nama dan email yang benar.');
    if (rows_('Pengguna').some(function (x) { return String(x.email).toLowerCase() === email; })) throw new Error('Email sudah terdaftar.');
    const targetPeran = PERAN.indexOf(p.peran) >= 0 ? p.peran : 'Pengurus';
    if (targetPeran === 'Pengelola Sistem' && !isSystemManager_(u)) {
      throw new Error('Hanya Pengelola Sistem yang boleh menetapkan peran Pengelola Sistem.');
    }
    const beriAkses = targetPeran === 'Pengelola Sistem' ? true : (isSystemManager_(u) ? Boolean(p.kelola_akses) : false);
    put_('Pengguna', { email: email, nama: nama, peran: targetPeran, aktif: true, kelola_akses: beriAkses });
    return { users: readUsers_() };
  },
  'user.delegate': function (p, u) {
    if (!isSystemManager_(u)) throw new Error('Hanya Pengelola Sistem yang boleh mendelegasikan akses.');
    const email = String(p.email || '').trim().toLowerCase();
    const r = rows_('Pengguna').filter(function (x) { return String(x.email).toLowerCase() === email; })[0];
    if (!r) throw new Error('Pengguna tidak ditemukan.');
    if (isSystemManager_(r)) throw new Error('Pengelola Sistem sudah memiliki akses penuh.');
    ensureSheetCols_('Pengguna');
    set_('Pengguna', r._row, { kelola_akses: Boolean(p.kelola_akses) });
    return { users: readUsers_() };
  },
  'user.remove': function (p, u) {
    need_(u);
    const email = String(p.email || '').toLowerCase();
    if (email === u.email) throw new Error('Tidak bisa menghapus akun sendiri.');
    const r = rows_('Pengguna').filter(function (x) { return String(x.email).toLowerCase() === email; })[0];
    if (!r) throw new Error('Email tidak ditemukan.');
    if (isSystemManager_(r) && !isSystemManager_(u)) {
      throw new Error('Tidak dapat menghapus Pengelola Sistem.');
    }
    sheet_('Pengguna').deleteRow(r._row);
    return { users: readUsers_() };
  },
  'app.save': function (p, u) {
    need_(u);
    const appData = {
      namaAplikasi: str_(p.namaAplikasi, 80) || DEFAULT_APP.namaAplikasi,
      subjudul: str_(p.subjudul, 100),
      kop1: str_(p.kop1, 100) || DEFAULT_APP.kop1,
      kop2: str_(p.kop2, 120),
      kop3: str_(p.kop3, 120)
    };
    const sh = ensureAppSheet_();
    const existing = rows_('Aplikasi');
    Object.keys(appData).forEach(function (k) {
      const hit = existing.filter(function (x) { return String(x.kunci) === k; })[0];
      if (hit) set_('Aplikasi', hit._row, { nilai: appData[k] });
      else put_('Aplikasi', { kunci: k, nilai: appData[k] });
    });
    return { app: readApp_() };
  }
};

/* ================= AUTENTIKASI & HAK AKSES ================= */

function isTruthy_(v) {
  return v === true || ['TRUE', 'YA', '1'].indexOf(String(v).trim().toUpperCase()) >= 0;
}

function isSystemManager_(u) {
  return Boolean(u && String(u.peran || '').trim().toLowerCase() === 'pengelola sistem');
}

function canManageAccess_(u) {
  return Boolean(u && (isSystemManager_(u) || isTruthy_(u.kelola_akses)));
}

function auth_(emailOrToken) {
  const email = String(emailOrToken || '').trim().toLowerCase();
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return null;
  const u = rows_('Pengguna').filter(function (x) {
    return String(x.email).trim().toLowerCase() === email && isTruthy_(x.aktif);
  })[0];
  return u ? Object.assign({}, u, { email: email }) : null;
}

function need_(u) {
  if (!canManageAccess_(u)) {
    throw new Error('Hanya Pengelola Sistem atau pengguna yang diberi delegasi akses yang boleh melakukan aksi ini.');
  }
}

function pub_(u) {
  return {
    email: String(u.email).trim().toLowerCase(),
    nama: String(u.nama || ''),
    peran: String(u.peran || 'Pengurus'),
    kelola_akses: isSystemManager_(u) || isTruthy_(u.kelola_akses)
  };
}

function readUsers_() {
  return rows_('Pengguna')
    .filter(function (u) { return isTruthy_(u.aktif); })
    .map(pub_);
}

function readApp_() {
  const out = Object.assign({}, DEFAULT_APP);
  const sh = ss_().getSheetByName('Aplikasi');
  if (!sh) return out;
  rows_('Aplikasi').forEach(function (r) {
    const k = String(r.kunci || '').trim();
    if (k && Object.prototype.hasOwnProperty.call(out, k)) {
      out[k] = String(r.nilai == null ? '' : r.nilai);
    }
  });
  return out;
}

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
  return { years: years, tx: tx, users: readUsers_(), app: readApp_() };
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
function ensureAppSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Aplikasi');
  if (!sh) {
    sh = ss.insertSheet('Aplikasi');
    const heads = SHEETS.Aplikasi;
    sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight('bold').setBackground('#234e7a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    const rows = Math.max(sh.getMaxRows() - 1, 1);
    (TEXT_COLS.Aplikasi || []).forEach(function (c) { sh.getRange(2, heads.indexOf(c) + 1, rows, 1).setNumberFormat('@'); });
  }
  return sh;
}
function ensureSheetCols_(name) {
  const sh = sheet_(name), expected = SHEETS[name];
  if (!expected) return sh;
  const lastCol = Math.max(1, sh.getLastColumn());
  const cur = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (x) { return String(x || '').trim(); });
  expected.forEach(function (col) {
    if (cur.indexOf(col) < 0) {
      const nextCol = sh.getLastColumn() + 1;
      sh.getRange(1, nextCol).setValue(col).setFontWeight('bold').setBackground('#234e7a').setFontColor('#ffffff');
      cur.push(col);
    }
  });
  return sh;
}
function rows_(name) {
  const sh = sheet_(name), v = sh.getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { const o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; })
    .filter(function (o) { return o[h[0]] !== '' && o[h[0]] !== null; });
}
function put_(name, obj) {
  const sh = ensureSheetCols_(name);
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.getRange(sh.getLastRow() + 1, 1, 1, h.length).setValues([h.map(function (k) { return obj[k] === undefined || obj[k] === null ? '' : obj[k]; })]);
}
function set_(name, row, obj) {
  const sh = ensureSheetCols_(name);
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(obj).forEach(function (k) { const c = h.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(obj[k]); });
}
function log_(email, aksi, detail) { try { put_('Log', { waktu: now_(), email: email, aksi: aksi, detail: detail }); } catch (_) {} }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function publicRead_() { return prop_('PUBLIC_READ') !== 'false'; }
function msg_(e) { return String((e && e.message) || e); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
