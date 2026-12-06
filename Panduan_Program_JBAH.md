# Panduan Penggunaan Program Python Pengolah Data JBAH (Jabal Nur & Asmaul Husna)

Panduan ini menjelaskan cara memakai kumpulan program Python untuk mengolah data struktur Al-Qur'an per Juz menjadi tabel Jabal Nur (JB) dan tabel Asmaul Husna (AH). Hasilnya bisa berupa file Excel atau HTML.

## 1. Gambaran Umum

| File | Peran | Dijalankan langsung? |
|---|---|---|
| `userinput.py` | Program utama interaktif. Menanyakan pilihan Anda lalu menghasilkan file output. | **Ya** |
| `backend1.py` | Mesin pengolah (`PengolahDataJBAH`): filter Juz, penentuan metode, Proses 1–3, pembuatan tabel Init dan Final. | Opsional (demo Juz 1) |
| `outputproc.py` | Modul ekspor dan pemformatan ke Excel atau HTML. | Tidak (dipanggil `backend1`) |
| `rawdata_ah_alljuz.py` | Membuat data mentah Proses 3 untuk semua 30 Juz dalam satu file Excel. | **Ya** |
| `query_ah_v2.py` | Modul query untuk mengambil ayat dari Master Tabel AH (CSV). | Tidak (di-*import*) |
| `rekon_excel.py` | Memperluas baris Excel berdasarkan kolom `Bobot`. | **Ya** |

Alur kerja utamanya:

```
datasource/*.xlsx  →  userinput.py  →  backend1.py  →  outputproc.py  →  file Excel / HTML
```

## 2. Persiapan

**Kebutuhan:** Python 3.8 atau lebih baru.

```bash
pip install pandas openpyxl
```

**Struktur folder yang disarankan** (semua file `.py` dalam satu folder):

```
proyek/
├── userinput.py
├── backend1.py
├── outputproc.py
├── rawdata_ah_alljuz.py
├── query_ah_v2.py
├── rekon_excel.py
├── dataextraction.py        ← lihat catatan di bawah
└── datasource/
    └── Struktur Quran18.xlsx
```

**Format data sumber.** File Excel di folder `datasource` minimal harus punya kolom:

- `aq_juz_id`: nomor Juz (1–30)
- `aq_surat_id`: nomor surat
- `surat_ayat_no`: nomor ayat dalam surat

Program menggabungkan nomor surat dan ayat menjadi format `surat.ayat` (misalnya `2.255`).

> **Penting:** `userinput.py` meng-*import* modul `dataextraction` (fungsi `save_filtered_data_to_excel`). File ini **tidak termasuk** dalam file yang dikirim. Tanpa file itu, `userinput.py` akan gagal dengan `ModuleNotFoundError`. Pastikan `dataextraction.py` ada di folder yang sama.

## 3. Memahami Istilah Penting

**Tiga metode poros (T111, T222, T333).** Metode ini menentukan ayat mana yang menjadi pusat (Blok F). Urutan ayat digeser secara sirkular agar ayat poros jatuh di tengah.

- **T111:** poros di tengah Juz
- **T222:** poros di ayat pertama
- **T333:** poros di ayat terakhir

**Tahapan pemrosesan:**

1. **Proses 1:** ayat dibagi menjadi blok-blok berlabel (F di tengah, lalu A/a, B/b, C1/c1, C2/c2, D1–D3/d1–d3, E/e, G/g yang mekar ke kiri dan kanan).
2. **Proses 2:** 15 blok disusun ulang dalam urutan simetris.
3. **Proses 3:** blok diratakan menjadi satu daftar ayat dengan nomor urut mutlak (`p3_id`).
4. **Init:** dashboard Jabal Nur (ayat awal, akhir, tengah, Blok F, A, a, E, G, dan lainnya).
5. **Final:** tabel Asmaul Husna berisi 33 huruf (Latin dan Arab) dengan empat kolom ayat.

**Jenis output:**

- **Pengguna:** hanya sheet *Init* dan *Final*.
- **Praktisi:** semua sheet (*Init*, *Proses 1*, *Proses 2*, *Proses 3*, *Final*).

## 4. Cara Menjalankan Program Utama (`userinput.py`)

```bash
python userinput.py
```

Program akan menanyakan hal-hal berikut secara berurutan:

**Langkah 1: Pilih file sumber.** Daftar file `.xlsx`/`.xls` di folder `datasource` akan ditampilkan. Ketik **nomornya** (bukan nama file). Tekan Enter untuk memakai default (`rawahaq` jika ada, kalau tidak file pertama).

**Langkah 2: Tentukan Juz.** Tiga format diterima:

- `1` → Juz 1 saja
- `1-5` → Juz 1 sampai 5
- `1,3,5` → Juz 1, 3, dan 5

**Langkah 3: Folder output.** Isi nama folder (default `dataoutput`). Folder dibuat otomatis jika belum ada, dan karakter ilegal Windows dibersihkan.

**Langkah 4: Template nama file.** Default-nya `Output_JBAH_Juz{juz}_{metode}.xlsx`. Placeholder `{juz}` diganti nomor Juz dan `{metode}` diganti T111/T222/T333. Kalau Anda lupa memasukkan placeholder, program menambahkannya otomatis agar file tidak saling menimpa.

**Langkah 5: Jenis output.** Pilih `a` untuk Pengguna atau `b` untuk Praktisi.

**Langkah 6: Format output.** Pilih `a` untuk Excel atau `b` untuk HTML.

**Langkah 7 (khusus Excel): Mode file.**

- `a`: **satu file besar** untuk semua Juz dan metode. Nama sheet berpola `Juz{n}_{metode}_Init` dan seterusnya, dan hasilnya otomatis diformat. Nama file memakai `ALL` sebagai pengganti placeholder.
- `b`: **satu file per Juz**, berisi ketiga metode. Nama sheet berpola `{juz}_Init_{metode}`.

**Langkah 8: Label konsep dan tanda tangan.** Label konsep tampil sebagai judul tabel Final (default: *Konsep Ayat Murni (metode jumlah ayat dalam juz)*). Teks tanda tangan dicetak di footer (default: *Ainurrahman Cluster MDC*).

### Contoh sesi

```
Masukkan nomor pilihan Anda (default: 1): 1
Masukkan nomor Juz (contoh: 1 atau 1-5 atau 1,3,5): 1-3
Masukkan nama folder output (default: dataoutput): hasil_juz1_3
Masukkan template nama file (default: Output_JBAH_Juz{juz}_{metode}.xlsx): [Enter]
Pilih jenis output (a/b): a
Pilih format output (a/b): a
Pilih mode output Excel (a/b): b
```

Hasilnya, di folder `hasil_juz1_3/` akan ada tiga file, satu per Juz, masing-masing berisi sheet untuk T111, T222, dan T333.

> Setiap Juz yang diproses juga disimpan datanya ke folder `rawprocess` melalui `save_filtered_data_to_excel`.

## 5. Menjalankan `backend1.py` Langsung (Mode Demo)

```bash
python backend1.py
```

Mode ini lebih sederhana dan tidak menanyakan pilihan lengkap. Ia hanya meminta label konsep dan tanda tangan, lalu memproses **Juz 1** untuk ketiga metode. Output berupa file Excel jenis *pengguna* di folder `dataoutput`, dengan nama `Output_JBAH_Juz1_T111.xlsx`, `..._T222.xlsx`, dan `..._T333.xlsx`. Untuk mengubah Juz, jenis, atau format, edit variabel `NILAI_FILTER`, `JENIS_OUTPUT`, dan `FORMAT_OUTPUT` di bagian `__main__`.

### Memakai sebagai pustaka (Python)

```python
from backend1 import PengolahDataJBAH

app = PengolahDataJBAH("datasource/Struktur Quran18.xlsx")
app.filter_data("aq_juz_id", 30)
app.set_metode("T111")
app.proses_1_dan_2()
app.proses_3()
app.generate_tabel_jb_init()
app.generate_tabel_ah_final()
app.export_excel("hasil_juz30.xlsx", jenis="praktisi", format="excel")
```

Urutan pemanggilan harus persis seperti di atas, karena setiap tahap bergantung pada hasil tahap sebelumnya.

## 6. Membuat Data Mentah Semua Juz (`rawdata_ah_alljuz.py`)

```bash
python rawdata_ah_alljuz.py
```

Program ini memproses Juz 1–30 dengan metode **T111** dan mengambil hasil Proses 3 tiap Juz. Hasilnya digabung dalam satu file, `rawdatatabel_ah_alljuz.xlsx` (sheet `Raw_Data_Proses_3_All_Juz`), dengan kolom `ah_juz_id`, `p3_id`, `Label`, dan `Ayat`. Juz yang datanya tidak ditemukan dilewati dengan peringatan. Tidak ada input interaktif, dan path sumber ada di dalam kode.

## 7. Mengambil Ayat dari Master Tabel AH (`query_ah_v2.py`)

Modul ini dipakai dari program lain. Ia membaca file CSV bernama `master_tabel_ah_*.csv` yang wajib punya kolom `juz`, `metode`, `huruf_arab`, `ayat_1`, `ayat_2`, `ayat_3`, dan `ayat_4`. Semua kolom dibaca sebagai teks agar ayat seperti `2.50` tidak berubah menjadi `2.5`.

```python
from query_ah_v2 import list_available_master, load_master_ah, ambil_ayat_dari_ah
import os

folder = os.path.dirname(os.path.abspath(__file__))
print(list_available_master(folder))        # daftar master CSV yang tersedia

df = load_master_ah(os.path.join(folder, "master_tabel_ah_xxx.csv"))

hasil = ambil_ayat_dari_ah(
    juz=1,
    metode="T111",
    huruf_arab="ب",
    daftar_kolom_ayat=["ayat_1", "ayat_3"],   # maksimal 4 kolom
    df_master=df,
)
print(hasil)   # contoh: ['2.50', '2.120']
```

Aturan validasi:

- `juz` harus bilangan bulat 1–30.
- `metode` harus T111, T222, atau T333 (huruf besar atau kecil tidak masalah).
- `daftar_kolom_ayat` harus berupa list berisi 1–4 nama kolom yang valid.

Jika ada kesalahan, fungsi mencetak pesan `[ERROR]` dan mengembalikan list kosong `[]`.

> File master CSV tidak ada di antara file yang dikirim, dan tidak terlihat program yang membuatnya. Kemungkinan CSV itu disusun dari hasil `rawdata_ah_alljuz.py` atau tabel Final, tetapi itu hanya dugaan. Pastikan Anda sudah punya file CSV-nya sebelum memakai modul ini.

## 8. Memperluas Baris Berdasarkan Bobot (`rekon_excel.py`)

```bash
python rekon_excel.py
```

Program menanyakan nama file sumber (default `rawahaq.xlsx`) dan file output (default `rawahaq_expanded.xlsx`). Kedua file berada di folder yang sama dengan skrip. File sumber harus punya kolom **`Bobot`** berisi bilangan bulat. Setiap baris diulang sebanyak nilai `Bobot` dan diberi nomor urut baru di kolom `ay_huruf_wau_id`. Misalnya, baris dengan `Bobot = 3` menjadi tiga baris dengan ID berurutan.

## 9. Membaca Hasil Output

**Sheet Init** berisi ringkasan Jabal Nur: ayat awal, akhir, dan tengah sesuai metode, total ayat, serta isi Blok F, A, a, E, G, e, g, ayat Dhzo, AT-H, AT-Juz, dan AT-AH.

**Sheet Final** adalah tabel Asmaul Husna:

- Baris 1–2: label konsep, metode, dan Juz.
- Baris 4: kelompok kolom *Latin & Hari*, *Ayat Khusus & Titik Kesadaran*, dan *Arab & Dasar*.
- Baris 5: header kolom (`Latin`, `No AH`, `Ayat #3`, `No AH`, `Ayat #4`, `No AH`, `Ayat #2`, `No AH`, `Ayat #1`, `Arab`).
- Baris berikutnya: 33 huruf dari A–Z dan 1–7, dengan padanan hurufnya dalam Arab.
- Bagian bawah: tanda tangan dan waktu pencetakan.

**Output HTML** memuat isi yang sama dalam satu halaman, dengan tabel Final dibangun manual agar tampilannya mirip Excel.

## 10. Pemecahan Masalah

| Gejala | Penyebab dan solusi |
|---|---|
| `ModuleNotFoundError: dataextraction` | Letakkan `dataextraction.py` di folder yang sama dengan `userinput.py`. |
| `Tidak ada file Excel ... di folder datasource` | Buat folder `datasource` dan letakkan file `.xlsx` di dalamnya. |
| `Kolom 'aq_juz_id' tidak ditemukan` | Periksa nama kolom di file sumber. Pesan error menampilkan kolom yang tersedia. |
| `Tidak ada data untuk aq_juz_id = N` | Nilai Juz tidak ada di data. Juz tersebut dilewati. |
| Data per Juz tampak kurang atau error saat Proses 1 | Template blok membutuhkan jumlah ayat yang cukup per Juz. Pastikan data sumber lengkap. |
| File Excel tidak terformat | Pastikan file output tidak sedang dibuka di Excel saat program berjalan. |
| `ModuleNotFoundError: pandas/openpyxl` | Jalankan `pip install pandas openpyxl`. |
| Ayat tampil `2.5` bukan `2.50` | Muat master CSV lewat `load_master_ah()`, yang memaksa semua kolom menjadi teks. |

## 11. Tips

- Untuk pemakaian sehari-hari, jalankan `userinput.py`. Cukup tekan Enter untuk memakai nilai default.
- Pilih jenis **Pengguna** untuk hasil ringkas, dan **Praktisi** jika ingin menelusuri tahap Proses 1–3.
- Untuk banyak Juz sekaligus, mode **satu file besar** praktis, tetapi jumlah sheet bisa banyak. Mode **per Juz** lebih rapi.
- Tutup semua file Excel output sebelum menjalankan ulang agar tidak terjadi error saat menimpa file.
