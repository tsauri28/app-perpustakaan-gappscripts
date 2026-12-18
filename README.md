# Pustaka Mini — Sistem Perpustakaan Mini (Google Apps Script + Google Sheets)

Database: Google Sheets. Tabel utama: `buku`, `anggota`, `peminjaman`, `detail_peminjaman`
(plus `pengguna`, `pengaturan`, `log`). Semua dibuat otomatis oleh wizard di dalam aplikasi.

## Cara pasang (sekali saja, ±3 menit)
1. Buka https://script.google.com → **Proyek baru**.
2. Buat 4 file dan tempel isinya: `Code.gs`, `Index.html`, `Style.html`, `Script.html`
   (File > + > HTML untuk file HTML; namanya tanpa ekstensi: Index, Style, Script).
3. Pengaturan Proyek → centang **"Tampilkan file manifes appsscript.json di editor"**, lalu ganti isinya dengan `appsscript.json`.
4. **Deploy → Deployment baru → Aplikasi web**
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja** (login Google) / atau sesuai kebutuhan
5. Buka URL aplikasi web, izinkan akses Spreadsheet, lalu ikuti **wizard pemasangan**:
   nama perpustakaan → spreadsheet (baru/ada) → akun admin → aturan denda → pasang.
6. Setelah selesai, halaman wizard terkunci otomatis. Masuk dengan akun admin tadi.

> Segera selesaikan wizard setelah deploy, supaya orang lain tidak mendahului Anda.

## Fitur
- Koleksi buku (stok total/tersedia otomatis), anggota, peminjaman multi-buku
- Pengembalian per buku, **denda otomatis** = hari terlambat × tarif (opsional batas per buku)
- Perpanjangan (dibatasi), blokir pinjam bila ada buku terlambat, batas buku per anggota
- Akun admin & petugas, ganti sandi, log aktivitas
- Update kode: Deploy → Kelola deployment → Edit → Versi baru (URL tetap, data aman)
