# Prompt untuk Google AI (web app generator)

Salin semua isi di bawah garis ini ke generator. Ganti dua nilai di bagian KONFIGURASI sebelum dipakai.

---

Buatkan aplikasi web **"Kas Rukun Kematian"** (pembukuan kas rukun kematian Dsn. Singgahan, Ds. Pelem) sebagai **satu file `index.html`** (HTML + CSS + JavaScript murni, tanpa build step) yang siap di-host di **GitHub Pages**. Data disimpan di Google Sheets lewat API Google Apps Script. Bahasa antarmuka: Indonesia.

## 1. Gaya dan tampilan
- Bersih, minimalis, modern, fungsional. Banyak ruang kosong, satu warna aksen biru tua, hijau untuk uang masuk, terakota untuk uang keluar. Tanpa gradien berlebihan, tanpa dekorasi yang tidak perlu.
- **Mobile first, satu kolom maksimal 480px**, di tengah layar pada desktop. Navigasi **di bawah** dengan 4 menu: Beranda, Buku Kas, Rekap, Akun. Tombol melayang "Catat" di kanan bawah (hanya untuk yang sudah masuk).
- Font UI Inter, font angka dan **seluruh kertas laporan Source Serif 4** (Google Fonts, sediakan cadangan Georgia). Angka rupiah memakai tabular-nums dan format `Rp 1.234.567`.
- Pakai CSS variables untuk warna, dukung mode terang dan gelap otomatis (`prefers-color-scheme`). Area sentuh minimal 44px, kontras cukup, label form jelas, `aria-label` untuk ikon.
- Grafik digambar dengan **SVG buatan sendiri** (tanpa library berat). Safe-area iOS dihormati.

## 2. Konfigurasi di bagian atas script
```js
const API_URL = "";      // URL web app Apps Script berakhiran /exec. Jika kosong, jalankan MODE DEMO (data contoh di localStorage)
const CLIENT_ID = "";    // Google OAuth Client ID untuk Google Sign-In
const SANTUNAN = 600000; // santunan default per warga meninggal
```

## 3. Aturan hitung (wajib persis)
- Jenis catatan: `k` warga meninggal (masuk = iuran terkumpul, keluar = santunan, punya No Buku), `in` uang masuk lain (sumbangan, isi kas), `out` uang keluar lain (belanja papan dll).
- Urutan catatan: tanggal, lalu `seq`. Catatan di tanggal yang sama dikelompokkan di bawah satu header tanggal.
- Saldo berjalan = saldo awal + masuk − keluar, per catatan.
- **Saldo awal tahun** = `saldo_awal` pada konfigurasi tahun itu jika terisi, jika tidak = "Sisa dibawa" tahun sebelumnya.
- **Saldo buku kas** = saldo awal + total masuk − total keluar. Ini murni arus kas, tanpa honor.
- **Sisa dibawa ke tahun berikut** = saldo buku kas − total honor petugas.
- Ringkasan: dana masuk (tanpa saldo awal), dana keluar, jumlah warga meninggal, iuran total, santunan total, belanja (jenis `out`), sumbangan dan isi kas (jenis `in`).

## 4. Fitur yang HARUS ada (batas minimum, boleh dikembangkan, tidak boleh dikurangi)

**Beranda**
- Pilihan tahun (chip). Kartu hero besar: "Saldo buku kas {tahun}" dengan keterangan "Murni dari arus kas" dan tanggal catatan terakhir.
- Kartu "Menuju buku {tahun+1}": saldo buku kas, daftar honor tiap petugas bertanda minus, total honor, garis, lalu **"Sisa dibawa ke {tahun+1}"**. Jika honor kosong tampilkan "Honor petugas belum diisi" dengan tautan Isi (hanya untuk yang sudah masuk).
- Statistik: saldo awal, jumlah warga meninggal.
- Grafik: (a) garis saldo di setiap catatan; (b) batang uang masuk per bulan + bilah komposisi (iuran warga vs sumbangan dan isi kas); (c) batang uang keluar per bulan + komposisi (santunan vs belanja); (d) batang iuran tiap warga meninggal berlabel No Buku dengan garis putus-putus santunan 600rb, hijau jika iuran menutup santunan, merah jika kurang.
- 5 catatan terakhir dan tautan ke buku tahun itu.

**Buku Kas**
- Daftar kartu tahun (terbaru di atas). **Seluruh kartu adalah satu tautan**: mengetuk sampul, judul, atau deskripsi langsung membuka catatan tahun itu. Tidak ada tombol "Buka". Kartu menampilkan sampul warna berbeda per tahun, jumlah catatan, jumlah warga meninggal, saldo kas, dan sisa dibawa (atau peringatan "Honor petugas belum diisi").
- Kartu "Buka buku tahun berikutnya" (hanya yang sudah masuk, konfirmasi dua ketukan). Saldo awal otomatis dari sisa tahun sebelumnya.

**Halaman tahun** (`#buku-2026`), dengan dua segmen Catatan dan Laporan & Cetak
- Ringkasan: saldo, masuk, keluar, jumlah warga meninggal.
- Catatan: baris kartu dengan uraian, label "kematian · No xx", keterangan, kolom Masuk, Keluar, Sisa. Baris Sisa tahun sebelumnya di atas, JUMLAH di bawah. Tombol Unduh CSV (pemisah `;`, BOM UTF-8).
- Untuk yang sudah masuk: **ubah dan hapus hanya lewat ikon pensil** di tiap baris. Pensil membuka lembar bawah berisi "Ubah catatan" dan "Hapus catatan"; hapus meminta konfirmasi "Ya, hapus / Batal". Tidak ada tombol Ubah dan Hapus yang tampil langsung di baris.
- Laporan: bagian "Data laporan" (nama Ketua, Bendahara, tempat, tanggal laporan, saldo awal manual opsional, daftar honor petugas dengan tambah dan hapus) hanya untuk yang sudah masuk. Pratinjau **kertas laporan putih berfont serif, modern, simpel, minimalis**: judul tiga baris (LAPORAN KEUANGAN / RUKUN KEMATIAN DSN. SINGGAHAN, DS. PELEM / PERIODE 1 JANUARI - 31 DESEMBER {tahun}), tabel (No Buku, Tanggal, Nama Almarhum, Dana Masuk, Dana Keluar, Sisa) dengan garis horizontal tipis tanpa garis vertikal dan tanpa warna latar, baris JUMLAH, tabel kedua Honor Petugas (No, Honor Petugas, Dana Keluar, Sisa) dengan baris "JUMLAH SELURUHNYA 31 DESEMBER {tahun}", tempat dan tanggal, tanda tangan Ketua dan Bendahara. Tombol Unduh PDF (jsPDF + jspdf-autotable dari cdnjs, font `times`, garis abu tipis, ukuran A4) dan Unduh CSV.

**Lembar "Catat baru"** (tombol melayang, lembar dari bawah)
- Pilihan tahun buku (tandai tahun berjalan, beri peringatan bila bukan tahun berjalan), segmen jenis: Warga meninggal / Uang masuk / Uang keluar.
- Warga meninggal: tanggal, nama almarhum, iuran terkumpul, santunan (default 600.000), No Buku otomatis (berikutnya). Boleh menambah baris tambahan (belanja papan, belanja lain, sumbangan) yang memakai tanggal yang sama.
- Uang masuk dan keluar: tanggal, uraian (dengan chip saran: Sumbangan Makam, Isi Kas, Belanja Papan, Belanja Triplek, Belanja Payung), keterangan opsional, jumlah.
- Input nominal otomatis berformat titik ribuan. Pratinjau langsung "Saldo sekarang → setelah disimpan". Validasi pesan jelas dalam bahasa Indonesia. Mode ubah memakai lembar yang sama.

**Rekap**: grafik batang berkelompok dana masuk vs keluar antar tahun, tabel (tahun, saldo awal, masuk, keluar, honor, saldo akhir, warga meninggal, rata-rata iuran) yang bisa digeser horizontal, kartu per tahun dengan tombol Laporan dan PDF.

**Akun dan login**
- Masuk dengan **Google Sign-In (Google Identity Services)**. ID token dikirim ke API pada setiap aksi. Hanya email yang terdaftar di sheet Pengguna yang bisa menambah, mengubah, menghapus, mengisi honor, membuka tahun baru. Tamu atau email tak terdaftar hanya melihat data, dan semua kontrol aksi disembunyikan (tombol Catat, pensil, data laporan, buka tahun).
- Halaman Akun: profil (nama, email, peran), tombol Keluar, daftar email terdaftar. Peran **Bendahara** bisa menambah (nama, email, peran) dan menghapus email; peran lain hanya melihat daftar.
- Token disimpan hanya di memori atau sessionStorage, bukan data rahasia lain. Tidak ada kunci rahasia di kode.

## 5. Kontrak API (Google Apps Script web app)
- Baca publik: `GET API_URL?action=all` → `{ok, data:{years, tx}, user}`.
- Semua aksi lain: `POST API_URL` dengan `fetch(API_URL,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify({action, token, payload})})`. **Jangan** pakai header lain agar tidak memicu preflight CORS. Respons selalu `{ok:true,...}` atau `{ok:false,error:"pesan"}`. Setiap aksi tulis mengembalikan `data` terbaru, jadi UI cukup mengganti state lokal dengan `data` itu.
- `data.years[]`: `{tahun, saldo_awal|null, ketua, bendahara, tempat, tglLap, honor:[{nama,jumlah}]}`.
- `data.tx[]`: `{id, tahun, seq, no|null, tgl:"YYYY-MM-DD", uraian, ket, jenis:"k|in|out", masuk, keluar}`.
- Aksi POST: `all`, `me` (cek sesi, `user` null jika tidak terdaftar), `tx.add` `{tahun, jenis, tgl, uraian, ket, masuk, keluar, no, extras:[{j:"in|out", nama, jumlah}]}`, `tx.update` `{id, tgl, uraian, ket, masuk, keluar, no}`, `tx.delete` `{id}`, `config.save` `{tahun, saldo_awal|null, ketua, bendahara, tempat, tglLap, honor:[{nama,jumlah}]}`, `year.open` `{tahun}`, `user.list`, `user.add` `{email, nama, peran}`, `user.remove` `{email}`.
- UI wajib: indikator memuat (skeleton), pesan galat ramah dan tombol Coba lagi, tombol dinonaktifkan saat menyimpan (cegah klik ganda), cache terakhir di localStorage agar halaman tetap terbuka saat sinyal buruk (tampilkan lencana "Data tersimpan, mungkin belum terbaru").
- **MODE DEMO** bila `API_URL` kosong: seluruh API di atas ditiru di localStorage, login diganti dua email contoh, dengan data contoh 2025 dan 2026 (pilih angka wajar, saldo 2026 sekitar 9,8 juta, honor 2026 total 3 juta) agar UI bisa diuji sebelum terhubung.

## 6. Keamanan dan kualitas kode
- Escape semua teks dari API sebelum masuk ke HTML (uraian, nama, keterangan). Jangan pernah `innerHTML` dengan data mentah.
- Routing dengan hash (`#beranda`, `#buku`, `#buku-2026`, `#buku-2026-laporan`, `#rekap`, `#akun`) agar jalan di GitHub Pages. Tombol Back berfungsi.
- Kode rapi dan berkomentar singkat dalam bahasa Indonesia, dipisah per bagian: konfigurasi, API, state, hitungan, tampilan, router. Tanpa dependensi selain Google Fonts, Google Identity Services, jsPDF dan autotable (cdnjs).

## 7. Pengembangan yang BOLEH (opsional, jangan mengubah atau menghapus fitur di atas)
- Pencarian dan filter catatan (jenis, bulan), tampilan kosong yang ramah.
- PWA: `manifest.webmanifest` + service worker agar bisa dipasang di layar utama HP dan baca-saja saat luring.
- Berbagi laporan lewat Web Share API, cetak lewat `window.print()` dengan CSS cetak untuk kertas laporan.
- Firebase tidak diperlukan karena Google Sheets sudah menjadi basis data dan Apps Script memverifikasi login. Jika tetap dipakai, hanya untuk **Firebase Hosting** sebagai alternatif GitHub Pages.

Keluaran: satu file `index.html` lengkap, siap diunggah ke repositori GitHub dan diaktifkan lewat Settings → Pages.
