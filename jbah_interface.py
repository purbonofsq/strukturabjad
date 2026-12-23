# jbah_interface.py
# =============================================================================
# Interface (Tkinter) penghubung program-program JBAH.
#
# STATUS PENGEMBANGAN
#   A. Pilihan program ................ SELESAI (daftar PROGRAM_REGISTRY di bawah)
#   0. Generator Tabel JBAH ........... SELESAI (setara userinput.py, via jbah_pipeline)
#   B. Tabel P3 (rawdata_ah_alljuz) ... SELESAI
#   C. Rekon Excel (rekon_excel) ...... SELESAI
#   D. Query Ayat AH (query_ah_v2) .... BELUM  -> lihat "CATATAN D" di bagian bawah
#   E. Data Extraction ................ BELUM  -> lihat "CATATAN E" di bagian bawah
#
# PRINSIP
#   - File asli (backend1, outputproc, userinput, rawdata_ah_alljuz, query_ah_v2,
#     rekon_excel) TIDAK diubah. Perhitungan pembentukan tabel tidak disentuh.
#   - Semua pesan print() dari program asli ditangkap dan tampil di kotak Log.
#   - Proses berjalan di thread terpisah agar jendela tidak membeku.
#
# KEBUTUHAN: Python 3.8+, pandas, openpyxl (tkinter bawaan Python).
# Letakkan file ini sejajar dengan backend1.py, outputproc.py, jbah_pipeline.py,
# rekon_excel.py, dst.
# =============================================================================

import contextlib
import os
import queue
import re
import sys
import threading
import traceback
import tkinter as tk
from tkinter import ttk, messagebox

import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:          # agar impor tetap benar saat dijalankan dari debugger/IDE
    sys.path.insert(0, BASE_DIR)

# Berkas yang harus berada di folder yang sama dengan jbah_interface.py
BERKAS_WAJIB = ("jbah_pipeline.py", "outputproc.py", "backend1.py", "rekon_excel.py")

# Teks yang HARUS ada di dalam tiap berkas (untuk mendeteksi berkas tertukar / versi lama)
# (Ditulis terpecah agar teks tanda tidak ikut cocok dengan berkas ini sendiri.)
TANDA_ISI = {
    "jbah_pipeline.py": "def " "jalankan_proses",
    "outputproc.py": "def " "tulis_excel_berformat",
    "backend1.py": "def " "_ambil_blok",
    "rekon_excel.py": "def " "expand_data",
}


def periksa_isi_berkas():
    """Kembalikan daftar berkas yang ada tetapi isinya tidak sesuai (tertukar/versi lama)."""
    salah = []
    for nama, tanda in TANDA_ISI.items():
        path = os.path.join(BASE_DIR, nama)
        if not os.path.exists(path):
            continue
        try:
            with open(path, encoding="utf-8", errors="ignore") as f:
                isi = f.read()
        except OSError:
            continue
        if tanda not in isi:
            salah.append(nama)
    return salah


def _laporkan_impor_gagal(err):
    """Tampilkan dialog jelas (bukan hanya traceback di terminal) lalu keluar."""
    hilang = [f for f in BERKAS_WAJIB if not os.path.exists(os.path.join(BASE_DIR, f))]
    salah = periksa_isi_berkas()
    pesan = (f"Gagal memuat berkas pendukung:\n{type(err).__name__}: {err}\n\n"
             f"Folder program:\n{BASE_DIR}\n\n"
             + (f"Berkas yang TIDAK ditemukan:\n  - " + "\n  - ".join(hilang) + "\n\n" if hilang else "")
             + (f"Berkas yang ISINYA TIDAK SESUAI (tertukar / versi lama):\n  - "
                + "\n  - ".join(salah) + "\n"
                  "Buka berkas tersebut dan pastikan isinya adalah berkas yang benar "
                  "(bukan salinan dari berkas lain).\n\n" if salah else "")
             + "Jika berkas ada tetapi pesan di atas menyebut 'cannot import name', berarti "
               "versinya lama: ganti dengan versi terbaru dari ke-4 berkas "
               "(jbah_interface, jbah_pipeline, outputproc, userinput).")
    print(pesan, file=sys.stderr)
    try:
        r = tk.Tk(); r.withdraw()
        messagebox.showerror("Interface JBAH - berkas tidak lengkap", pesan)
        r.destroy()
    except Exception:
        pass
    raise SystemExit(1)


try:
    from jbah_pipeline import (
        DEFAULT_CONCEPT, DEFAULT_SIGNATURE, DEFAULT_TEMPLATE,
        ParamJBAH, isi_template, jalankan_proses, normalisasi_template,
        TidakAdaYangDiproses, hitung_ayat_per_juz, hitung_ayat_per_juz_df,
        jumlah_ayat_minimum, jumlah_ayat_penuh, pesan_tidak_ada, status_juz, teks_ringkasan_juz,
        parse_juz_input, periksa_sumber, sanitize_filename,
    )
except ImportError as _err:
    _laporkan_impor_gagal(_err)

# -----------------------------------------------------------------------------
# KONFIGURASI
# -----------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATASOURCE_DIR = os.path.join(BASE_DIR, "datasource")

DAFTAR_METODE = ("T111", "T222", "T333")
KOLOM_FILTER = "aq_juz_id"
KOLOM_WAJIB_SUMBER_JUZ = {"aq_juz_id", "aq_surat_id", "surat_ayat_no"}
SHEET_TABEL_P3 = "Raw_Data_Proses_3_All_Juz"   # sama dengan rawdata_ah_alljuz.py
DEFAULT_FOLDER_OUTPUT = "dataoutput"

# Juz dengan ayat < 99 (ganjil) / 100 (genap) dilewati (lihat jbah_pipeline.jumlah_ayat_minimum).
# Antara 99/100 dan 111/112 diproses; blok E, e, G, g berisi 'NA' pada posisi yang tidak tersedia.
CEK_MIN_AYAT = True


# =============================================================================
# BAGIAN 1 - LOGIKA INTI (tanpa GUI, bisa diuji terpisah)
# =============================================================================
def daftar_datasource():
    """Daftar nama file .xlsx/.xls di folder 'datasource' (terurut)."""
    if not os.path.isdir(DATASOURCE_DIR):
        return []
    return sorted(
        f for f in os.listdir(DATASOURCE_DIR)
        if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$")
    )


def susun_nama_file(template, metode):
    """Ubah template nama file jadi nama final.

    - {metode} (huruf besar/kecil bebas) diganti T111/T222/T333.
    - Karakter ilegal dibersihkan, ekstensi .xlsx dipastikan ada.
    """
    template = (template or "").strip()
    if not template:
        raise ValueError("Nama file output tidak boleh kosong.")
    ph = "__METODE__"
    t = re.sub(r"\{\s*metode\s*\}", ph, template, flags=re.IGNORECASE)
    t = sanitize_filename(t).replace(ph, metode)
    if not t or t.lower() == ".xlsx":
        raise ValueError("Nama file output tidak valid.")
    if not t.lower().endswith(".xlsx"):
        t += ".xlsx"
    return t


def susun_path_output(nama_folder, template_file, metode):
    """Gabungkan folder (relatif terhadap folder skrip) dan nama file final."""
    folder = sanitize_filename(nama_folder or "") or DEFAULT_FOLDER_OUTPUT
    if folder in (".", ".."):
        raise ValueError("Nama folder output tidak valid.")
    return os.path.join(BASE_DIR, folder, susun_nama_file(template_file, metode))


def jalankan_tabel_p3(file_sumber, metode, file_output):
    """Menghasilkan Tabel P3 (Proses 3) untuk Juz 1-30 dengan metode terpilih.

    Langkah SAMA PERSIS dengan rawdata_ah_alljuz.generate_raw_data_all_juz():
        filter_data -> set_metode -> proses_1_dan_2 -> proses_3 -> ambil df_p3
        -> tambah kolom ah_juz_id -> gabung -> kolom [ah_juz_id, p3_id, Label, Ayat]
    Bedanya hanya: metode, file sumber, dan file output kini berupa parameter
    (di skrip asli ketiganya ditulis tetap di dalam kode).
    """
    from backend1 import PengolahDataJBAH   # lazy import: GUI tetap bisa terbuka

    print(f"--- TABEL P3 | metode {metode} | sumber: {os.path.basename(file_sumber)} ---")
    app = PengolahDataJBAH(file_sumber)
    if app.raw_data is None:
        raise RuntimeError("Gagal memuat file sumber (lihat pesan di atas).")

    kurang = KOLOM_WAJIB_SUMBER_JUZ - set(app.raw_data.columns)
    if kurang:
        raise RuntimeError(
            f"File sumber tidak punya kolom wajib: {sorted(kurang)}. "
            f"Kolom yang ada: {list(app.raw_data.columns)}"
        )

    periksa_sumber(app.raw_data)
    hitung = hitung_ayat_per_juz_df(app.raw_data)
    if CEK_MIN_AYAT and not any(status_juz(hitung.get(j, 0)) != "dilewati" for j in range(1, 31)):
        raise TidakAdaYangDiproses(pesan_tidak_ada(range(1, 31), hitung))
    hasil, dilewati = [], []
    for juz in range(1, 31):
        print(f"\n[INFO] Memproses Juz {juz}...")
        if app.filter_data(KOLOM_FILTER, juz) is None:
            print(f"[WARN] Juz {juz} dilewati (tidak ada data / error).")
            dilewati.append(juz)
            continue

        if CEK_MIN_AYAT:
            n = app.total_ayat
            minimal = jumlah_ayat_minimum(n)
            if n < minimal:
                print(f"[WARN] Juz {juz} dilewati: {n} ayat < minimum {minimal} "
                      f"(syarat tabel Proses_3).")
                dilewati.append(juz)
                continue
            if n < jumlah_ayat_penuh(n):
                print(f"[INFO] Juz {juz}: {n} ayat < {jumlah_ayat_penuh(n)}; blok E/e/G/g "
                      f"memuat 'NA' (tidak memengaruhi tabel P3).")

        app.set_metode(metode)
        app.proses_1_dan_2()
        app.proses_3()

        df = app.df_p3.copy()
        df["ah_juz_id"] = juz
        hasil.append(df)
        print(f"[OK] Juz {juz} selesai.")

    if not hasil:
        raise TidakAdaYangDiproses("Tidak ada Juz yang berhasil diproses. File tidak dibuat.")

    final_df = pd.concat(hasil, ignore_index=True)
    final_df = final_df[["ah_juz_id", "p3_id", "Label", "Ayat"]]

    os.makedirs(os.path.dirname(file_output), exist_ok=True)
    with pd.ExcelWriter(file_output, engine="openpyxl") as writer:
        final_df.to_excel(writer, sheet_name=SHEET_TABEL_P3, index=False)

    print(f"\n[SUCCESS] {len(hasil)} Juz diproses"
          + (f", dilewati: {dilewati}" if dilewati else "")
          + f"\n[SAVED] {file_output}")
    return file_output


def jalankan_rekon(file_sumber, file_output):
    """Memanggil rekon_excel.expand_data() apa adanya.

    expand_data menggabungkan path dengan os.path.join(script_dir, nama);
    karena kita memberi path ABSOLUT, hasil join = path absolut itu sendiri,
    jadi file asli tidak perlu diubah.
    """
    from rekon_excel import expand_data

    kolom = pd.read_excel(file_sumber, nrows=0).columns
    if "Bobot" not in kolom:
        raise RuntimeError(
            f"File sumber tidak punya kolom 'Bobot'. Kolom yang ada: {list(kolom)}"
        )
    os.makedirs(os.path.dirname(file_output), exist_ok=True)
    expand_data(file_sumber, file_output)
    return file_output


# =============================================================================
# BAGIAN 2 - PENANGKAP LOG
# =============================================================================
class QueueWriter:
    """Pengganti sys.stdout: kirim teks print() ke antrean untuk kotak Log."""

    def __init__(self, q):
        self.q = q

    def write(self, teks):
        if teks:
            self.q.put(("log", teks))

    def flush(self):
        pass


# =============================================================================
# BAGIAN 3 - PANEL PER PROGRAM
# Tiap program = satu kelas turunan PanelProgram. Untuk menambah program baru
# (poin D, E): buat kelas baru lalu daftarkan di PROGRAM_REGISTRY.
# =============================================================================
class PanelProgram(ttk.Frame):
    judul = ""
    deskripsi = ""
    tersedia = True
    punya_metode = True
    catatan_metode = ""
    default_sumber = ""          # nama file (tanpa ekstensi) yang dipilih awal
    default_template = "output_{metode}.xlsx"
    tampilkan_info_juz = False   # True: tampilkan ringkasan jumlah ayat per Juz pada sumber terpilih
    _cache_juz = {}              # (path, waktu_ubah) -> {juz: jumlah_ayat}

    def __init__(self, master):
        super().__init__(master, padding=10)
        self.var_metode = tk.StringVar(value="T111")
        self.var_sumber = tk.StringVar()
        self.var_file = tk.StringVar(value=self.default_template)
        self.var_folder = tk.StringVar(value=DEFAULT_FOLDER_OUTPUT)
        self.var_preview = tk.StringVar()
        self.var_info_juz = tk.StringVar()
        self.bangun()
        self.var_sumber.trace_add("write", lambda *_: self.perbarui_info_juz())
        self.perbarui_info_juz()

    # ---- pembangun form (bisa ditimpa oleh panel placeholder) ----
    def bangun(self):
        self.columnconfigure(1, weight=1)
        r = 0
        ttk.Label(self, text=self.deskripsi, wraplength=620, justify="left").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(0, 10))
        r += 1

        # 1. Metode
        ttk.Label(self, text="Metode:").grid(row=r, column=0, sticky="w", pady=3)
        fr = ttk.Frame(self)
        fr.grid(row=r, column=1, columnspan=2, sticky="w")
        for m in DAFTAR_METODE:
            ttk.Radiobutton(fr, text=m, value=m, variable=self.var_metode).pack(
                side="left", padx=(0, 12))
        r += 1
        if self.catatan_metode:
            ttk.Label(self, text=self.catatan_metode, foreground="#777777",
                      wraplength=620, justify="left").grid(
                row=r, column=1, columnspan=2, sticky="w")
            r += 1

        # 2. Sumber dari folder datasource
        ttk.Label(self, text="Sumber (folder datasource):").grid(
            row=r, column=0, sticky="w", pady=3)
        self.cmb = ttk.Combobox(self, textvariable=self.var_sumber, state="readonly")
        self.cmb.grid(row=r, column=1, sticky="ew", padx=(0, 6))
        ttk.Button(self, text="Refresh", command=self.muat_sumber).grid(row=r, column=2)
        r += 1
        if self.tampilkan_info_juz:
            ttk.Label(self, textvariable=self.var_info_juz, wraplength=620, justify="left",
                      foreground="#1F497D").grid(row=r, column=0, columnspan=3, sticky="w", pady=(0, 4))
            r += 1

        # 3. Nama file output
        ttk.Label(self, text="Nama file output:").grid(row=r, column=0, sticky="w", pady=3)
        ttk.Entry(self, textvariable=self.var_file).grid(
            row=r, column=1, columnspan=2, sticky="ew")
        r += 1
        ttk.Label(self, text="Gunakan {metode} sebagai pengganti T111/T222/T333. "
                             "Ekstensi .xlsx ditambah otomatis.",
                  foreground="#777777").grid(row=r, column=1, columnspan=2, sticky="w")
        r += 1

        # 4. Folder output
        ttk.Label(self, text="Nama folder output:").grid(row=r, column=0, sticky="w", pady=3)
        ttk.Entry(self, textvariable=self.var_folder).grid(
            row=r, column=1, columnspan=2, sticky="ew")
        r += 1

        # Pratinjau
        ttk.Label(self, text="Hasil akan disimpan di:").grid(
            row=r, column=0, sticky="nw", pady=(10, 0))
        ttk.Label(self, textvariable=self.var_preview, wraplength=500,
                  foreground="#1F497D", justify="left").grid(
            row=r, column=1, columnspan=2, sticky="w", pady=(10, 0))

        for v in (self.var_metode, self.var_file, self.var_folder):
            v.trace_add("write", lambda *_: self.perbarui_preview())
        self.muat_sumber()
        self.perbarui_preview()

    def perbarui_info_juz(self):
        """Tampilkan Juz mana yang memenuhi syarat jumlah ayat pada sumber terpilih."""
        if not self.tampilkan_info_juz:
            return
        nama = self.var_sumber.get()
        if not nama:
            self.var_info_juz.set("")
            return
        path = os.path.join(DATASOURCE_DIR, nama)
        try:
            kunci = (path, os.path.getmtime(path))
            if kunci not in PanelProgram._cache_juz:
                PanelProgram._cache_juz[kunci] = hitung_ayat_per_juz(path)
            self.var_info_juz.set("Status Juz pada sumber ini  ->  " + teks_ringkasan_juz(PanelProgram._cache_juz[kunci]))
        except Exception as e:  # noqa: BLE001 - hanya informasi tambahan
            self.var_info_juz.set(f"(jumlah ayat per Juz tidak dapat dibaca: {e})")

    def muat_sumber(self):
        files = daftar_datasource()
        self.cmb["values"] = files
        pilihan = None
        def norm(teks):             # toleran terhadap '_' vs spasi dan huruf besar/kecil
            return teks.lower().replace("_", " ").strip()
        for f in files:
            if norm(os.path.splitext(f)[0]) == norm(self.default_sumber):
                pilihan = f
                break
        if self.var_sumber.get() in files:
            pilihan = self.var_sumber.get()
        self.var_sumber.set(pilihan or (files[0] if files else ""))

    def perbarui_preview(self):
        try:
            self.var_preview.set(susun_path_output(
                self.var_folder.get(), self.var_file.get(), self.var_metode.get()))
        except ValueError as e:
            self.var_preview.set(f"({e})")

    # ---- dipanggil App ----
    def kumpulkan_parameter(self):
        """Validasi input. Raise ValueError (pesan ramah) bila ada yang salah."""
        if not self.var_sumber.get():
            raise ValueError(
                f"Belum ada file sumber. Letakkan file .xlsx di:\n{DATASOURCE_DIR}\n"
                f"lalu klik Refresh.")
        sumber = os.path.join(DATASOURCE_DIR, self.var_sumber.get())
        if not os.path.exists(sumber):
            raise ValueError(f"File sumber tidak ditemukan:\n{sumber}")
        metode = self.var_metode.get()
        return {
            "sumber": sumber,
            "metode": metode,
            "file_output": susun_path_output(
                self.var_folder.get(), self.var_file.get(), metode),
        }

    def jalankan(self, params):
        raise NotImplementedError


class PanelGenerator(PanelProgram):
    judul = "Generator Tabel JBAH (userinput)"
    deskripsi = ("Membuat tabel Jabal Nur (Init) dan Asmaul Husna (Final) untuk satu atau "
                 "beberapa Juz, semua metode T111/T222/T333 sekaligus. Setara dengan "
                 "menjalankan userinput.py, memakai lapisan proses yang sama.")
    punya_metode = False
    default_sumber = "rawahaq"
    tampilkan_info_juz = True

    def bangun(self):
        self.var_juz = tk.StringVar(value="1")
        self.var_template = tk.StringVar(value=DEFAULT_TEMPLATE)
        self.var_jenis = tk.StringVar(value="pengguna")
        self.var_format = tk.StringVar(value="excel")
        self.var_mode = tk.StringVar(value="single_file")
        self.var_konsep = tk.StringVar(value=DEFAULT_CONCEPT)
        self.var_ttd = tk.StringVar(value=DEFAULT_SIGNATURE)
        self.columnconfigure(1, weight=1)

        ttk.Label(self, text=self.deskripsi, wraplength=620, justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

        def baris_entry(r, teks, var, petunjuk=None):
            ttk.Label(self, text=teks).grid(row=r, column=0, sticky="w", pady=2)
            ttk.Entry(self, textvariable=var).grid(row=r, column=1, columnspan=2, sticky="ew")
            if petunjuk:
                ttk.Label(self, text=petunjuk, foreground="#777777").grid(
                    row=r + 1, column=1, columnspan=2, sticky="w")
                return r + 2
            return r + 1

        def baris_radio(r, teks, var, opsi):
            ttk.Label(self, text=teks).grid(row=r, column=0, sticky="w", pady=2)
            fr = ttk.Frame(self)
            fr.grid(row=r, column=1, columnspan=2, sticky="w")
            tombol = []
            for label, nilai in opsi:
                rb = ttk.Radiobutton(fr, text=label, value=nilai, variable=var)
                rb.pack(side="left", padx=(0, 12))
                tombol.append(rb)
            return r + 1, tombol

        r = 1
        ttk.Label(self, text="Sumber (folder datasource):").grid(row=r, column=0, sticky="w", pady=2)
        self.cmb = ttk.Combobox(self, textvariable=self.var_sumber, state="readonly")
        self.cmb.grid(row=r, column=1, sticky="ew", padx=(0, 6))
        ttk.Button(self, text="Refresh", command=self.muat_sumber).grid(row=r, column=2)
        r += 1
        ttk.Label(self, textvariable=self.var_info_juz, wraplength=620, justify="left",
                  foreground="#1F497D").grid(row=r, column=0, columnspan=3, sticky="w", pady=(0, 4))
        r += 1
        r = baris_entry(r, "Nomor Juz:", self.var_juz, "Contoh: 1  atau  1-5  atau  1,3,5  (1-30)")
        r = baris_entry(r, "Nama folder output:", self.var_folder)
        r = baris_entry(r, "Template nama file:", self.var_template,
                        "Placeholder: {juz} dan {metode}. Boleh {juz:02d}. Ekstensi mengikuti format.")
        r, _ = baris_radio(r, "Jenis output:", self.var_jenis,
                           [("Pengguna (Init & Final)", "pengguna"), ("Praktisi (semua tab)", "praktisi")])
        r, _ = baris_radio(r, "Format:", self.var_format, [("Excel", "excel"), ("HTML", "html")])
        r, self.rb_mode = baris_radio(r, "Mode Excel:", self.var_mode,
                                      [("Satu file besar", "single_file"), ("Satu file per Juz", "per_juz")])
        r = baris_entry(r, "Label konsep:", self.var_konsep)
        r = baris_entry(r, "Tanda tangan:", self.var_ttd)

        ttk.Label(self, text="Contoh nama hasil:").grid(row=r, column=0, sticky="nw", pady=(8, 0))
        ttk.Label(self, textvariable=self.var_preview, wraplength=500, foreground="#1F497D",
                  justify="left").grid(row=r, column=1, columnspan=2, sticky="w", pady=(8, 0))

        for v in (self.var_template, self.var_folder, self.var_format, self.var_mode):
            v.trace_add("write", lambda *_: self.perbarui_preview())
        self.var_format.trace_add("write", lambda *_: self._atur_mode())
        self.muat_sumber()
        self._atur_mode()
        self.perbarui_preview()

    def _atur_mode(self):
        status = "normal" if self.var_format.get() == "excel" else "disabled"
        for rb in self.rb_mode:
            rb.configure(state=status)

    def _ext(self):
        return ".html" if self.var_format.get() == "html" else ".xlsx"

    def perbarui_preview(self):
        try:
            tpl, _ = normalisasi_template(self.var_template.get(), self._ext())
            if self._ext() == ".html":
                nama = isi_template(tpl, "NN", "Txxx")
            elif self.var_mode.get() == "single_file":
                nama = isi_template(tpl, "ALL", "ALL")
            else:
                nama = isi_template(tpl, "NN", "ALL")
            folder = sanitize_filename(self.var_folder.get()) or DEFAULT_FOLDER_OUTPUT
            self.var_preview.set(os.path.join(BASE_DIR, folder, nama))
        except ValueError as e:
            self.var_preview.set(f"({e})")

    def kumpulkan_parameter(self):
        if not self.var_sumber.get():
            raise ValueError(
                f"Belum ada file sumber. Letakkan file .xlsx di:\n{DATASOURCE_DIR}\n"
                f"lalu klik Refresh.")
        sumber = os.path.join(DATASOURCE_DIR, self.var_sumber.get())
        if not os.path.exists(sumber):
            raise ValueError(f"File sumber tidak ditemukan:\n{sumber}")
        juz = parse_juz_input(self.var_juz.get())
        folder = sanitize_filename(self.var_folder.get()) or DEFAULT_FOLDER_OUTPUT
        if folder in (".", ".."):
            raise ValueError("Nama folder output tidak valid.")
        normalisasi_template(self.var_template.get(), self._ext())   # validasi dini
        return {"param": ParamJBAH(
            file_sumber=sumber,
            daftar_juz=juz,
            folder_output=os.path.join(BASE_DIR, folder),
            template_file=self.var_template.get(),
            jenis=self.var_jenis.get(),
            format_output=self.var_format.get(),
            mode_excel=self.var_mode.get(),
            concept_label=self.var_konsep.get().strip() or DEFAULT_CONCEPT,
            signature_text=self.var_ttd.get().strip() or DEFAULT_SIGNATURE,
        )}

    def jalankan(self, p):
        files = jalankan_proses(p["param"])
        if not files:
            raise TidakAdaYangDiproses("Tidak ada file yang dihasilkan (lihat Log).")
        return f"{len(files)} file dibuat di:\n{p['param'].folder_output}"


class PanelTabelP3(PanelProgram):
    judul = "Tabel P3 (rawdata_ah_alljuz)"
    deskripsi = ("Membuat tabel Proses 3 untuk seluruh Juz 1-30 dengan satu metode, "
                 "lalu menggabungkannya dalam satu file Excel.")
    default_sumber = "Struktur Quran18"
    default_template = "tabel_P3_{metode}.xlsx"
    tampilkan_info_juz = True

    def jalankan(self, p):
        return jalankan_tabel_p3(p["sumber"], p["metode"], p["file_output"])


class PanelRekon(PanelProgram):
    judul = "Rekon Excel (rekon_excel)"
    deskripsi = ("Memperluas baris file sumber sesuai nilai kolom 'Bobot' dan "
                 "menambahkan kolom ID urut 'ay_huruf_wau_id'.")
    catatan_metode = ("Catatan: proses ekspansi di rekon_excel tidak memakai metode. "
                      "Pilihan metode di sini hanya mengisi {metode} pada nama file.")
    default_sumber = "rawahaq"
    default_template = "rekon_{metode}.xlsx"

    def jalankan(self, p):
        return jalankan_rekon(p["sumber"], p["file_output"])


class PanelPlaceholder(PanelProgram):
    """Panel sementara untuk program yang belum dibuat (poin D & E)."""
    tersedia = False
    catatan = ""

    def bangun(self):
        ttk.Label(self, text=self.judul + " - BELUM TERSEDIA",
                  font=("Arial", 11, "bold")).pack(anchor="w")
        ttk.Label(self, text=self.catatan, wraplength=620, justify="left",
                  foreground="#555555").pack(anchor="w", pady=10)

    def kumpulkan_parameter(self):
        raise ValueError("Program ini belum tersedia di interface.")


# -----------------------------------------------------------------------------
# CATATAN D - Query Ayat AH (query_ah_v2.py)  [BELUM DIBUAT]
# -----------------------------------------------------------------------------
# Fungsi yang akan dihubungkan:
#     list_available_master(folder)      -> [(nama_tanpa_ext, nama_file), ...]
#     load_master_ah(path_csv)           -> DataFrame (semua kolom str) / None
#     ambil_ayat_dari_ah(juz, metode, huruf_arab, daftar_kolom_ayat, df_master)
#
# Rencana input:
#   1. Master CSV  : dropdown dari list_available_master(). Perhatian: fungsi itu
#      memindai folder yang DIBERIKAN dan hanya menerima nama berawalan
#      'master_tabel_ah_' berekstensi .csv. Usulan: pindai folder 'datasource'
#      (atau folder khusus 'master') dan sediakan tombol Refresh.
#   2. Juz         : Spinbox 1-30 (kirim sebagai int(), bukan numpy int).
#   3. Metode      : radio T111/T222/T333.
#   4. Huruf Arab  : DROPDOWN dari 33 huruf (jangan diketik manual, karena 'ھ'
#      U+06BE berbeda dengan 'ه' U+0647 dan akan gagal cocok). Daftar huruf ada
#      sebagai variabel LOKAL di backend1.generate_tabel_ah_final, sehingga tidak
#      bisa di-import -> salin ke interface dan beri komentar "harus sama dengan
#      backend1".
#   5. Kolom ayat  : 4 checkbox (ayat_1..ayat_4) + urutan; maks 4 (aturan modul).
# Rencana output:
#   - Tampilkan hasil di tabel/Log + tombol "Salin" + opsi simpan ke CSV/Excel.
#   - Pesan [ERROR] dari modul sudah ditangkap QueueWriter; modul mengembalikan
#     [] bila gagal -> tampilkan "Data tidak ditemukan".
# Fitur pendamping yang SANGAT disarankan: "Buat Master CSV".
#   Saat ini tidak ada program yang menghasilkan master_tabel_ah_*.csv. Dibuat dari
#   backend1.df_final (tabel Final) per Juz x metode, kolom:
#       juz, metode, huruf_arab, ayat_1, ayat_2, ayat_3, ayat_4
#   Pemetaan dari baris df_final: [latin, idx_3, Ayat#3, idx_4, Ayat#4, idx_2,
#   Ayat#2, idx_1, Ayat#1, arab]  ->  ayat_1 = Ayat #1, ayat_2 = Ayat #2,
#   ayat_3 = Ayat #3, ayat_4 = Ayat #4; huruf_arab = kolom terakhir.
#   Baris data Final dimulai setelah 4 baris header (baris_final[4:]).
#   Tulis CSV dengan encoding utf-8 (pandas sudah aman terhadap BOM saat baca).
class PanelQueryAH(PanelPlaceholder):
    judul = "Query Ayat AH (query_ah_v2)"
    catatan = ("Direncanakan: pilih master CSV, Juz, metode, huruf Arab (dropdown) "
               "dan kolom ayat (ayat_1..ayat_4), plus pembuat Master CSV dari "
               "tabel Final. Lihat 'CATATAN D' di dalam kode.")


# -----------------------------------------------------------------------------
# CATATAN E - Data Extraction (dataextraction.py)  [BELUM DIBUAT]
# -----------------------------------------------------------------------------
# File dataextraction.py BELUM ada di upload, jadi isinya tidak diketahui.
# Yang diketahui dari userinput.py:
#     from dataextraction import save_filtered_data_to_excel
#     save_filtered_data_to_excel(staging_data, NILAI_FILTER)
#   - staging_data = DataFrame hasil PengolahDataJBAH.filter_data() (sudah ada
#     kolom 'surat_ayat'); NILAI_FILTER = nomor Juz.
#   - Berdasarkan komentar di userinput.py, hasilnya disimpan ke folder 'rawprocess'.
# Langkah sebelum membuat panel E:
#   1. Minta pengguna mengunggah dataextraction.py (atau jelaskan fungsinya).
#   2. Pastikan modul itu ada di folder yang sama; userinput.py tidak bisa
#      di-import tanpanya.
# Rencana input (usulan): pilih sumber dari 'datasource', rentang Juz (1, 1-5,
#   1,3,5 - parser ada di userinput.parse_juz_input; tambahkan batas 1-30),
#   nama folder output, lalu panggil filter_data + save_filtered_data_to_excel
#   untuk tiap Juz. Jika signature fungsinya ternyata menerima path output,
#   hubungkan ke input "folder output".
class PanelDataExtraction(PanelPlaceholder):
    judul = "Data Extraction (dataextraction)"
    catatan = ("Direncanakan: ekstraksi data terfilter per Juz ke folder rawprocess. "
               "Menunggu file dataextraction.py. Lihat 'CATATAN E' di dalam kode.")


# -----------------------------------------------------------------------------
# A. DAFTAR PROGRAM YANG DAPAT DIPILIH
# Tambahkan kelas panel baru di sini untuk menambah pilihan program.
# -----------------------------------------------------------------------------
PROGRAM_REGISTRY = [
    PanelGenerator,
    PanelTabelP3,
    PanelRekon,
    PanelQueryAH,
    PanelDataExtraction,
]


# =============================================================================
# BAGIAN 4 - JENDELA UTAMA
# =============================================================================
class JBAHInterface(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Interface Program JBAH")
        self.geometry("820x800")
        self.minsize(720, 640)

        self.q = queue.Queue()
        self.sedang_jalan = False

        # A. pilihan program
        atas = ttk.LabelFrame(self, text="A. Pilih program yang dijalankan", padding=8)
        atas.pack(fill="x", padx=10, pady=(10, 4))
        self.var_program = tk.StringVar()
        labels = [
            cls.judul + ("" if cls.tersedia else "  (belum tersedia)")
            for cls in PROGRAM_REGISTRY
        ]
        self.cmb_program = ttk.Combobox(
            atas, textvariable=self.var_program, values=labels, state="readonly")
        self.cmb_program.pack(fill="x")
        self.cmb_program.bind("<<ComboboxSelected>>", lambda e: self.tampilkan_panel())

        # panel parameter
        self.area_panel = ttk.LabelFrame(self, text="Parameter", padding=4)
        self.area_panel.pack(fill="x", padx=10, pady=4)
        self.panels = [cls(self.area_panel) for cls in PROGRAM_REGISTRY]

        # tombol
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10, pady=4)
        self.btn_jalan = ttk.Button(bar, text="Jalankan", command=self.jalankan)
        self.btn_jalan.pack(side="left")
        ttk.Button(bar, text="Bersihkan Log", command=self.bersihkan_log).pack(
            side="left", padx=6)
        self.var_status = tk.StringVar(value="Siap.")
        ttk.Label(bar, textvariable=self.var_status).pack(side="right")

        # log
        kotak = ttk.LabelFrame(self, text="Log", padding=4)
        kotak.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        self.txt = tk.Text(kotak, height=12, wrap="word", state="disabled",
                           font=("Consolas", 9))
        sb = ttk.Scrollbar(kotak, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.txt.tag_configure("error", foreground="#B00020")
        self.txt.tag_configure("warn", foreground="#B26A00")
        self.txt.tag_configure("ok", foreground="#1B7F3B")

        self.cmb_program.current(0)
        self.tampilkan_panel()
        self.tulis_log(self._laporan_awal())
        self.after(100, self.poll_antrean)
        self.after(200, self._ke_depan)

    def _ke_depan(self):
        """Pastikan jendela tidak tersembunyi di belakang VS Code / jendela lain."""
        try:
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
            self.after(500, lambda: self.attributes("-topmost", False))
            self.focus_force()
        except tk.TclError:
            pass

    def _laporan_awal(self):
        hilang = [f for f in BERKAS_WAJIB if not os.path.exists(os.path.join(BASE_DIR, f))]
        n_src = len(daftar_datasource())
        baris = [f"[INFO] Interface siap. Python {sys.version.split()[0]}",
                 f"[INFO] Folder program: {BASE_DIR}",
                 f"[INFO] File sumber di 'datasource': {n_src}"]
        if hilang:
            baris.append(f"[WARN] Berkas belum ada: {', '.join(hilang)}")
        salah = periksa_isi_berkas()
        if salah:
            baris.append(f"[WARN] Isi berkas tidak sesuai versi terbaru: {', '.join(salah)}")
        if n_src == 0:
            baris.append(f"[WARN] Folder datasource kosong/tidak ada: {DATASOURCE_DIR}")
        return "\n".join(baris) + "\n"

    # ---- tampilan ----
    def panel_aktif(self):
        return self.panels[self.cmb_program.current()]

    def tampilkan_panel(self):
        for p in self.panels:
            p.pack_forget()
        p = self.panel_aktif()
        p.pack(fill="x")
        self.btn_jalan.configure(
            state="normal" if (p.tersedia and not self.sedang_jalan) else "disabled")

    def tulis_log(self, teks):
        self.txt.configure(state="normal")
        for baris in teks.splitlines(True):
            tag = ()
            if "[ERROR]" in baris or "[FATAL]" in baris:
                tag = ("error",)
            elif "[WARN" in baris:
                tag = ("warn",)
            elif "[OK]" in baris or "[SUCCESS]" in baris or "[SAVED]" in baris:
                tag = ("ok",)
            self.txt.insert("end", baris, tag)
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def bersihkan_log(self):
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.configure(state="disabled")

    # ---- eksekusi ----
    def jalankan(self):
        if self.sedang_jalan:
            return
        panel = self.panel_aktif()
        try:
            params = panel.kumpulkan_parameter()
        except ValueError as e:
            messagebox.showwarning("Input belum lengkap", str(e))
            return

        out = params.get("file_output")
        if out and os.path.exists(out):
            if not messagebox.askyesno(
                    "File sudah ada", f"File berikut sudah ada:\n{out}\n\nTimpa?"):
                return

        self.sedang_jalan = True
        self.btn_jalan.configure(state="disabled")
        self.var_status.set("Memproses...")
        self.tulis_log(f"\n===== {panel.judul} =====\n")
        threading.Thread(target=self._worker, args=(panel, params), daemon=True).start()

    def _worker(self, panel, params):
        try:
            with contextlib.redirect_stdout(QueueWriter(self.q)):
                hasil = panel.jalankan(params)
            self.q.put(("selesai", (True, hasil)))
        except TidakAdaYangDiproses as e:       # bukan kerusakan: tampilkan sebagai peringatan
            self.q.put(("log", f"[WARNING] {e}\n"))
            self.q.put(("kosong", str(e)))
        except Exception as e:  # noqa: BLE001 - tampilkan apa pun errornya
            self.q.put(("log", f"[ERROR] {type(e).__name__}: {e}\n"))
            self.q.put(("log", traceback.format_exc() + "\n"))
            self.q.put(("selesai", (False, str(e))))

    def poll_antrean(self):
        try:
            while True:
                jenis, isi = self.q.get_nowait()
                if jenis == "log":
                    self.tulis_log(isi)
                elif jenis == "kosong":
                    self.sedang_jalan = False
                    self.var_status.set("Tidak ada yang diproses.")
                    self.tampilkan_panel()
                    messagebox.showwarning("Tidak ada Juz yang diproses", isi)
                elif jenis == "selesai":
                    ok, info = isi
                    self.sedang_jalan = False
                    self.var_status.set("Selesai." if ok else "Gagal.")
                    self.tampilkan_panel()
                    if ok:
                        messagebox.showinfo("Selesai", f"Proses selesai.\n\n{info}")
                    else:
                        messagebox.showerror("Gagal", info)
        except queue.Empty:
            pass
        self.after(100, self.poll_antrean)


if __name__ == "__main__":
    JBAHInterface().mainloop()