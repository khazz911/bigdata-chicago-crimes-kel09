# Panduan Eksekusi & Pengumpulan UAS — Kelompok 9 (Kelas U1)

## Isi Folder `UAS BIG DATA`
1. `BD2026_U1_Kel09_UAS_Kode.ipynb` — Notebook lengkap Tahap 1–8 siap dijalankan di Google Colab (PySpark 4).
2. `build_uas_deliverables.py` — Skrip otomatis pengisi hasil asli Colab (`uas_outputs.zip`) ke laporan Word & slide PowerPoint.
3. `BD2026_U1_Kel09_UAS_Laporan.docx` — Draft laporan akhir UAS (A4, Times New Roman 12 pt, spasi 1,5, margin 3/2,5 cm).
4. `BD2026_U1_Kel09_UAS_Slide.pptx` — Draft 15 slide presentasi UAS (sesuai rentang wajib 12–18 slide).

## Langkah Kerja Grup (Tanpa Mengarang Angka)
1. **Selesaikan Presentasi UTS & Catat Revisi Dosen**
   - Kumpulkan `BD2026_U1_Kel09_UTS_Laporan.pdf` dan `BD2026_U1_Kel09_UTS_Slide.pptx`.
   - Catat masukan dosen saat presentasi UTS untuk dimasukkan ke revisi Bab I–II UAS.
2. **Jalankan Notebook UAS di Google Colab**
   - Upload `BD2026_U1_Kel09_UAS_Kode.ipynb` ke Google Colab.
   - *(Opsional disarankan)* Ubah `USE_GDRIVE = True` pada sel Setup agar data lake Bronze/Silver/Gold tersimpan ke Google Drive.
   - Klik **Runtime → Run all** dan tunggu seluruh eksperimen (4 model + 3× benchmark) selesai tanpa error.
   - Simpan file `.ipynb` **dengan seluruh output cell tetap tersimpan** (untuk pengumpulan kode) dan unduh `uas_outputs.zip` yang otomatis dibuat di sel terakhir.
3. **Generate Laporan & Slide Final Otomatis**
   - Taruh `uas_outputs.zip` ke dalam folder `Big Data/UAS BIG DATA/`.
   - Jalankan di terminal:
     ```powershell
     python build_uas_deliverables.py
     ```
   - Skrip akan otomatis mengisi seluruh tabel metrik, waktu rata-rata ± standar deviasi, speedup, dan 7 grafik baru ke `BD2026_U1_Kel09_UAS_Laporan.docx` dan `BD2026_U1_Kel09_UAS_Slide.pptx`.
4. **Finalisasi Sebelum Dikumpulkan**
   - Isi tautan repositori GitHub di **Lampiran B** dan sesuaikan narasi **Subbab 4.4 (Pembahasan Kritis)** serta revisi masukan UTS di **Bab I–II**.
   - Simpan `BD2026_U1_Kel09_UAS_Laporan.docx` menjadi `BD2026_U1_Kel09_UAS_Laporan.pdf`.
   - Kumpulkan bertiga sesuai pola penamaan resmi:
     - `BD2026_U1_Kel09_UAS_Laporan.pdf`
     - `BD2026_U1_Kel09_UAS_Slide.pptx` (atau `.pdf`)
     - `BD2026_U1_Kel09_UAS_Kode.ipynb` (atau `.zip` bila lebih dari satu file)
