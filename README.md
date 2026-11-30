# strukturabjad
Automasi perhitungan struktur abjad

## Overview

Repositori **strukturabjad** berisi skrip Python untuk mengotomatisasi pengolahan data, ekstraksi, rekonsiliasi, dan perhitungan struktur abjad beserta keluaran berkas Excel (`.xlsx`).

### Daftar Modul & Skrip di `main`

- **`userinput.py`**: Menangani masukan/parameter dari pengguna untuk menjalankan alur pemrosesan.
- **`dataextraction.py`**: Mengekstraksi dan menyiapkan data sumber sebelum diproses lebih lanjut.
- **`backend1.py`**: Modul pemrosesan inti tahap pertama untuk perhitungan struktur abjad.
- **`backend2.py`**: Modul pemrosesan inti lanjutan/tahap kedua beserta dukungan data mentah dan hasil olahan.
- **`outputproc.py`**: Mengolah hasil perhitungan dan mengatur jalur/format ekspor keluaran (termasuk berkas Excel).
- **`rekon_excel.py`**: Melakukan ekspansi sesuai bobot huruf dalam sebuah ayat, output file bernama `_expanded`
- **`rawdata_ah_alljuz.py`**: Skrip penyiapan/pengolahan data mentah *all juz* (dengan kolom keluaran seperti `ah_juz_id`).
- **`rawdata_ah_hrfain_alljuz.py`**: Skrip penyiapan/pengolahan data mentah *all juz* untuk varian/fokus *hrfain*.

### Berkas Pendukung, Data & Konfigurasi

- **Berkas Data (`.xlsx` & `datasource/`)**: Menyimpan data mentah dan hasil tabel olahan seperti `rawahaq.xlsx`, `rawdatatabel_ah_alljuz.xlsx`, `rawdatatabel_ah_hrfain_alljuz.xlsx`, serta berkas di folder `datasource/`.
- **Dokumentasi & Catatan**: `README.md` dan `TheMap.md` (peta alur/arsitektur proyek).
- **Folder & Konfigurasi Kerja**: `backupprogress/` (arsip progres/tabel), `pyrefly.toml` (konfigurasi *type checker*/proyek), `strukturabjad.code-workspace` (konfigurasi *workspace* editor), dan `.gitignore`.
