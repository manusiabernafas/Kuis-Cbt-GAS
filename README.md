# Ujian Online CBT (Google Apps Script)

Aplikasi ujian/ulangan online bergaya kuis untuk sekolah, bimbel, dan pelatihan. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (penilaian, sesi, token, rekap guru)
- `Index.html`: halaman siswa (lobi, ujian, hasil)
- `Guru.html`: dashboard guru (`?page=guru`)
- `Css.html`: gaya dan fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Guru`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat contoh 10 soal dan 28 nilai.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama ujian, mapel, guru, durasi, token, buka/tutup, acak soal/opsi, tampilkan nilai/pembahasan, KKM, batas pindah tab, `password_guru` (wajib diganti).
- **Soal**: No, Pertanyaan, A, B, C, D, Kunci (A-D), Gambar (URL, opsional), Bobot (kosong = 1).
- **Peserta** (opsional): NIS, Nama, Kelas. Bila diisi, hanya NIS terdaftar yang bisa ikut.
- **Hasil**: terisi otomatis.

## Catatan keamanan
- Kunci jawaban tidak pernah dikirim ke browser; nilai dihitung di server.
- Satu NIS hanya bisa mengumpulkan sekali (guru bisa memberi izin ulang).
- Mengganti token ujian atau password guru membatalkan sesi lama.
