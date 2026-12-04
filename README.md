# KSL – Simpan Pinjam

Aplikasi web **Koperasi Simpan Pinjam (Tipe A)** dari **Kucing Storia Labs** yang dibangun menggunakan **Google Apps Script** dengan **Google Sheets** sebagai database dan antarmuka web modern (*single-page app*).

### Fitur Utama
- **Auto-Setup Database**: Otomatis membuat sheet (`ANGGOTA`, `PINJAMAN`, `ANGSURAN`, `SIMPANAN`, `USERS`, `LOG`) saat pertama kali dijalankan.
- **Dashboard & Aktivitas**: Ringkasan kondisi koperasi dan riwayat transaksi keuangan.
- **Manajemen Anggota**: Tambah, ubah, dan hapus data anggota koperasi.
- **Pinjaman & Jadwal Angsuran**: Pengelolaan plafon, tenor, bunga, perhitungan sisa pokok, serta pembaruan status pinjaman otomatis.
- **Angsuran & Simpanan**: Pencatatan pembayaran angsuran (pokok, bunga, denda) serta simpanan wajib dan sukarela.
- **Deteksi Tunggakan Otomatis**: Monitoring dan flag tunggakan menggunakan *cache* dan *daily trigger* terjadwal.
- **Laporan & Backup**: Laporan ringkas serta fitur *Backup & Restore* data untuk mode offline.

### Tech Stack
- **Backend & Database**: Google Apps Script (`Code.gs`) & Google Sheets
- **Frontend**: HTML5, CSS3, Vanilla JavaScript (`index.html`)
