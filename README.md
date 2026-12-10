# Siskeudes AutoBot Pro (Windows Desktop)

Aplikasi desktop portabel **100% Gratis & Lokal** (`.exe` tunggal tanpa install Python) untuk membantu operator desa mempercepat pekerjaan di **Siskeudes 2026 v2.0.9**:

1. **Auto-Input Bukti Pengeluaran (Kwitansi) dari Excel**
   - Membaca daftar `Uraian`, `Nama_Penerima`, `Nilai`, dan `Tanggal` dari template Excel.
   - Mengisi tanggal otomatis lewat kalender bawaan Siskeudes (`TFormKalender`), mencari nama di daftar penerima (`...`), menangani nama mirip secara akurat (multi-match cycling + read-back verification), dan aman menolak simpan bila penerima belum terdaftar.
   - Dilengkapi **Mode Simulasi (Tes 1 Baris Tanpa Simpan)** serta **Resume Anti-Dobel** (baris berstatus `SUKSES` otomatis dilewati saat dijalankan ulang).
2. **Auto-Cetak Kuitansi Beruntun ke Printer**
   - Mencetak kuitansi SPP satu per satu secara otomatis hingga baris terakhir (mendukung **SPP Biasa** maupun **SPP Daftar Nominatif / SILTAP**).
   - Dilengkapi **Mode Simulasi** (klik Cancel, hemat kertas), pengaturan jeda printer, **Auto-Pause tiap N lembar** untuk isi ulang kertas, dan **Anti Cetak Dobel harian**.
3. **Auto-Update Otomatis via GitHub Releases**
   - Memeriksa versi terbaru secara otomatis di latar belakang, menampilkan catatan perubahan (*changelog*), mengunduh `.exe` dengan progress bar + validasi PE Windows, lalu memperbarui & me-restart aplikasi secara otomatis.

---

## Unduh Aplikasi Siap Pakai (Windows 10/11 64-bit)

Buka halaman **[Releases Terbaru](https://github.com/deathhc/siskeudes-autobot-pro/releases/latest)** lalu unduh:
- `Siskeudes_AutoBot_Pro_v2.1.0_SiapUpload.zip` (paket lengkap: `.exe`, template Excel bersih, panduan HTML/PDF/TXT, & video tutorial HD), **atau**
- `Siskeudes_AutoBot_Pro.exe` (langsung jalankan).

---

## Auto-Update via GitHub Releases

Aplikasi terhubung otomatis ke endpoint GitHub Releases:
- Utama: `https://api.github.com/repos/deathhc/siskeudes-autobot-pro/releases/latest`
- Cadangan (anti rate-limit): `https://raw.githubusercontent.com/deathhc/siskeudes-autobot-pro/main/update.json`

### Cara Rilis Versi Baru (Untuk Developer / Pemilik)
1. Naikkan `APP_VERSION_NUM` di `app_updater.py` (contoh: `"2.2.0"`).
2. Perbarui `version`, `downloadUrl`, `releaseUrl`, dan `changelog` di `update.json`.
3. Build ulang `.exe`:
   ```powershell
   .\.venv\Scripts\python.exe build_exe.py
   ```
4. Commit & push perubahan ke branch `main`.
5. Buka repo `deathhc/siskeudes-autobot-pro` -> **Releases** -> **Draft a new release**:
   - Isi Tag versi (contoh `v2.2.0`), tulis changelog, lalu unggah `Siskeudes_AutoBot_Pro.exe` (wajib persis nama ini agar auto-updater langsung mengunduhnya) beserta file `.zip` paket lengkap, lalu klik **Publish release**.
6. Pengguna yang membuka **Siskeudes AutoBot Pro** akan otomatis mendapat tombol **`⬆ v2.2.0`** dan bisa langsung klik **Unduh & Pasang Otomatis** dari dalam aplikasi!

---

## Keamanan & Privasi Data Desa
- **100% Gratis & Tanpa Kunci Aktivasi.**
- Berjalan sepenuhnya secara **lokal** di PC operator desa — tidak pernah mengirim data APBDes, nama penerima, maupun nomor rekening ke server luar mana pun. Koneksi internet hanya dipakai untuk memeriksa/mengunduh pembaruan dari GitHub Releases.
- Tekan tombol **`ESC`** kapan saja untuk **STOP DARURAT** seketika.
