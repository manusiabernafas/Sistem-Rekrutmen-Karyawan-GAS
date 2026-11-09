# Rekrutmen Karyawan (Google Apps Script)

Halaman karier, lamaran online, skor kandidat otomatis, papan kanban HR, jadwal interview, dan laporan rekrutmen. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (lowongan, lamaran, skor, tahapan, jadwal, laporan)
- `Index.html`: halaman karier publik (lowongan, form lamaran, cek status)
- `Admin.html`: panel HR (`?page=admin`)
- `Css.html`: gaya, ikon, dan fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat 6 lowongan dan 51 pelamar contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama perusahaan, tagline, kota, `wa_hr`, `email_hr`, `password_admin` (wajib diganti).
- **Lowongan**: satu baris per posisi. Kolom penting:
  - `Pendidikan Min`: `SMA/SMK`, `D3`, `S1/D4`, `S2`, atau `S3`.
  - `Kualifikasi`: poin dipisah titik koma.
  - `Pertanyaan`: `Pertanyaan?|YA;Pertanyaan lain?|` — jawaban wajib setelah `|` (YA/TIDAK), kosong berarti bebas. Pelamar yang menjawab berbeda dari jawaban wajib mendapat skor 0.
  - `Status`: `Buka` / `Tutup`. Lowongan juga otomatis tertutup setelah `Deadline` dan saat kuota diterima terpenuhi.
- **Pelamar**: terisi otomatis dari form. Jangan ubah kolom Riwayat dan Jawaban secara manual.

## Skor otomatis
- 0 jika ada pertanyaan wajib yang tidak sesuai.
- 40 poin dasar, +20 jika pendidikan memenuhi (+5 per jenjang di atas minimal, maks +10), +20 jika pengalaman memenuhi (+2 per tahun lebih, maks +10).

## Catatan keamanan
- Lamaran, pindah tahap, dan jadwal ditulis di dalam LockService.
- Link CV dan portofolio wajib `https://` sehingga tautan berbahaya (`javascript:`) ditolak.
- Halaman cek status hanya menampilkan tahap dan jadwal; skor, rating, catatan, dan CV tidak dikirim.
- Percobaan cek status dan login dibatasi lewat CacheService.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
