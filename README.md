# Absensi QR Ujian

Sistem absensi pengawas ujian berbasis QR code, Google Sheets, dan Google Apps Script. Dibuat untuk ASAS Ganjil 2026/2027 di MTs Attaqwa Putra: 25 ruang, 13 sesi, 317 jadwal pengawas.

Pengawas cukup scan QR guru, lalu QR ruang. Kehadiran langsung tercatat, panitia memantau dari HP, dan laporan Excel bisa diunduh untuk bendahara.

**[Coba demonya langsung di browser](https://shibghotallahmujaddidi-creator.github.io/Absensi-QR-Ujian/)** (data contoh, tanpa memasang apa pun)

Buka satu halaman saja: [Monitor](https://shibghotallahmujaddidi-creator.github.io/Absensi-QR-Ujian/monitor.html) | [Scanner](https://shibghotallahmujaddidi-creator.github.io/Absensi-QR-Ujian/scanner.html) | [Layar TV](https://shibghotallahmujaddidi-creator.github.io/Absensi-QR-Ujian/tv.html)

[![Video pratinjau](media/sampul-video.jpg)](media/video-pratinjau.mp4)

Video 30 detik: [mendatar](media/video-pratinjau.mp4) | [potret](media/video-pratinjau-potret.mp4)

| Scanner | Monitor | Rekap panitia |
|---|---|---|
| ![Scanner](media/scanner.png) | ![Monitor](media/monitor.png) | ![Rekap panitia](media/panitia.png) |

![Layar TV lorong](media/tv.png)

## Masalah yang diselesaikan

1. Absen pengawas memakai tanda tangan di atas kertas.
2. Setelah memakai QR pun, rekapnya tetap manual: unduh data, lalu susun di Excel.
3. Petugas harus berkeliling gedung sampai lantai 3.

## Proses R&D

| Temuan saat uji coba | Perbaikan |
|---|---|
| Deteksi scan kurang cepat | Hasil dihitung di kode (tidak menunggu rumus sheet) dan jadwal disimpan di cache. Target: maksimal 3 detik |
| Logo tidak muncul di HP | Logo ditanam langsung di dalam halaman |
| Panitia ikut menggantikan pengawas | Panitia punya 2 QR: sebagai panitia dan sebagai pengawas |
| Honor mengikuti jumlah siswa per kelas | Laporan Excel dipisah per ujian, lengkap dengan kelas dan jumlah siswa |

## Fitur

- **Scanner:** scan QR guru + QR ruang lewat kamera HP, atau ketik kode (`G24`, lalu `R05`). Scan ganda dan scan di luar jadwal dikenali otomatis.
- **Monitor:** sesi berjalan, rekap per sesi dan per pengawas, jadwal ujian, absensi panitia, rekap Syafahi, dan jadwal penguji Program Unggulan.
- **Layar TV:** slideshow jadwal, hitung mundur, dan pengumuman untuk siswa.
- **Laporan Excel:** satu sheet per jenis ujian, siap dipakai bendahara.

## Isi repo

| Folder | Isi |
|---|---|
| `apps-script/` | Kode aplikasi, tema EdTech |
| `apps-script-tema-hijau/` | Kode yang sama dengan tema awal hijau-emas |
| `template-sheet/` | Template Google Sheets (nama sudah disamarkan) |
| `docs/` | Kode [demo](https://shibghotallahmujaddidi-creator.github.io/Absensi-QR-Ujian/) yang tampil lewat GitHub Pages, memakai data contoh |
| `media/` | Video dan tangkapan layar |

## Cara memasang

1. Unggah `template-sheet/Absensi_Pengawas_ASAS.xlsx` ke Google Drive, lalu simpan sebagai Google Sheets. Sheet dari file `Tambahan_*.xlsx` disalin ke spreadsheet yang sama sesuai kebutuhan.
2. Isi nama di `MASTER_GURU`, jadwal di `JADWAL`, serta jam ujian di `PENGATURAN`. Tulis jam dengan titik dua, misalnya `07:30`.
3. Buka **Ekstensi > Apps Script**, lalu salin isi folder `apps-script/`.
4. Pilih **Terapkan > Deployment baru > Aplikasi web**: jalankan sebagai Anda, akses untuk siapa saja.
5. Tempel tautan `/exec` ke `PENGATURAN!B7`, lalu buat QR dari menu **Absensi QR**.

| Halaman | Alamat |
|---|---|
| Scanner | `/exec` |
| Monitor | `/exec?page=monitor` |
| Layar TV | `/exec?page=tv` |

Siapa pun yang memegang tautan `/exec` bisa membuka halaman scanner dan monitor, termasuk nama yang tampil di dalamnya. Bagikan hanya kepada yang berkepentingan.

## Teknologi

Google Apps Script, Google Sheets, HTML/CSS/JavaScript, html5-qrcode, SheetJS.

## Catatan data

Semua nama di repo ini disamarkan ("Pengawas 01", "Panitia 01"). Angka kehadiran di demo dan video adalah data simulasi, dan QR di video tidak aktif.

Dibuat oleh Shibghotallah Mujaddidi.
