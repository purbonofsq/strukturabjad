# jbah_pipeline.py
# =============================================================================
# Lapisan PROSES yang dipakai bersama oleh userinput.py (CLI) dan
# jbah_interface.py (GUI). Tidak ada input() dan tidak ada GUI di sini.
#
#   userinput.py / jbah_interface.py  ->  jbah_pipeline.py
#         (kumpulkan input)                |-> backend1.py   (perhitungan, TIDAK diubah)
#                                          '-> outputproc.py (penulisan & styling file)
#
# Urutan perhitungan per Juz & metode SAMA PERSIS dengan userinput.py lama:
#   filter_data -> set_metode -> proses_1_dan_2 -> proses_3
#   -> generate_tabel_jb_init -> generate_tabel_ah_final
# =============================================================================

import os
import re
from dataclasses import dataclass
from typing import Callable, List, Tuple

DAFTAR_METODE = ("T111", "T222", "T333")
KOLOM_FILTER = "aq_juz_id"
KOLOM_WAJIB = {"aq_juz_id", "aq_surat_id", "surat_ayat_no"}
JENIS_VALID = ("pengguna", "praktisi")
FORMAT_VALID = ("excel", "html")
MODE_EXCEL_VALID = ("single_file", "per_juz")

DEFAULT_TEMPLATE = "Output_JBAH_Juz{juz}_{metode}.xlsx"
DEFAULT_CONCEPT = "Konsep Ayat Murni (metode jumlah ayat dalam juz)"
DEFAULT_SIGNATURE = "Ainurrahman Cluster MDC"


# =============================================================================
# UTILITAS INPUT
# =============================================================================
def sanitize_filename(name):
    """Hapus karakter ilegal nama file/folder Windows dan tanda kutip."""
    name = name.strip().strip('"').strip("' ")
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    return name.strip()


def parse_juz_input(teks):
    """Parse '7', '1-5', '1,3,5' (juga campuran '1-3,7') -> list Juz.

    Validasi: 1-30; duplikat dibuang (urutan input dipertahankan).
    Raise ValueError berpesan ramah jika tidak valid.
    """
    teks = (teks or "").strip()
    contoh = "Contoh: 1 atau 1-5 atau 1,3,5"
    if not teks:
        raise ValueError(f"Nomor Juz belum diisi. {contoh}")
    hasil = []
    for bagian in teks.split(","):
        bagian = bagian.strip()
        try:
            if "-" in bagian:
                awal, akhir = (int(x) for x in bagian.split("-"))
                if awal > akhir:
                    raise ValueError(f"Rentang '{bagian}' terbalik (awal > akhir).")
                nomor = list(range(awal, akhir + 1))
            else:
                nomor = [int(bagian)]
        except ValueError as e:
            if "terbalik" in str(e):
                raise
            raise ValueError(f"Format Juz tidak valid: '{bagian}'. {contoh}")
        hasil.extend(nomor)
    di_luar = [j for j in hasil if not 1 <= j <= 30]
    if di_luar:
        raise ValueError(f"Nomor Juz harus 1-30. Tidak valid: {sorted(set(di_luar))}")
    return list(dict.fromkeys(hasil))


# ---- template nama file ------------------------------------------------------
_RE_JUZ = re.compile(r"\{\s*juz\s*(:[^}]*)?\s*\}", re.IGNORECASE)
_RE_METODE = re.compile(r"\{\s*metode\s*(:[^}]*)?\s*\}", re.IGNORECASE)
_RE_PH = re.compile(r"\{juz(?::[^}]*)?\}|\{metode\}")
_EKSTENSI_DIKENAL = (".xlsx", ".xls", ".html", ".htm")


def isi_template(template, juz, metode):
    """Isi placeholder {juz} (boleh {juz:02d}) dan {metode}.

    `juz` boleh int atau teks (mis. "ALL"); format-spec hanya berlaku untuk int.
    """
    def ganti_juz(m):
        spec = (m.group(1) or "")[1:]
        return format(juz, spec) if (isinstance(juz, int) and spec) else str(juz)

    t = _RE_JUZ.sub(ganti_juz, template)
    t = _RE_METODE.sub(lambda m: str(metode), t)
    return sanitize_filename(t)


def normalisasi_template(raw, ext_final=".xlsx"):
    """Rapikan template nama file.

    - Placeholder dinormalkan ({Juz} -> {juz}), karakter ilegal dibersihkan
      tanpa merusak placeholder (termasuk {juz:02d}).
    - Jika placeholder kurang, ditambahkan otomatis agar file tidak saling menimpa.
    - Ekstensi disesuaikan dengan format output (ext_final).
    Return: (template_final, daftar_catatan)
    """
    catatan = []
    t = (raw or "").strip() or DEFAULT_TEMPLATE
    t = _RE_JUZ.sub(lambda m: "{juz" + (m.group(1) or "") + "}", t)
    t = _RE_METODE.sub("{metode}", t)

    token = {}

    def lindungi(m):
        kunci = f"__PH{len(token)}__"
        token[kunci] = m.group(0)
        return kunci

    t = sanitize_filename(_RE_PH.sub(lindungi, t))
    for kunci, asli in token.items():
        t = t.replace(kunci, asli)

    base, ext = os.path.splitext(t)
    if ext.lower() not in _EKSTENSI_DIKENAL:
        base = t

    ada_juz = bool(_RE_JUZ.search(base))
    ada_metode = "{metode}" in base
    if not ada_juz and not ada_metode:
        base += "_Juz{juz}_{metode}"
        catatan.append("Template disesuaikan (auto-tambah placeholder {juz} dan {metode}).")
    elif ada_juz and not ada_metode:
        base += "_{metode}"
        catatan.append("Template disesuaikan (auto-tambah {metode}).")
    elif ada_metode and not ada_juz:
        base += "_Juz{juz}"
        catatan.append("Template disesuaikan (auto-tambah {juz}).")

    template = base + ext_final
    try:                                    # uji format-spec lebih awal
        isi_template(template, 1, "T111")
    except (ValueError, TypeError):
        raise ValueError(f"Format placeholder pada template tidak valid: {raw}")
    return template, catatan


def jumlah_ayat_minimum(n):
    """Minimum ayat agar tabel Proses_2, Proses_3 dan Final terbentuk penuh (hanya validasi).

    Blok A..D3 (kiri-kanan) + blok F membutuhkan 99 ayat bila jumlah ayat ganjil
    dan 100 ayat bila genap. Juz di bawah batas ini dilewati.
    """
    return 99 if n % 2 == 1 else 100


def jumlah_ayat_penuh(n):
    """Jumlah ayat agar SEMUA blok Proses_1 (termasuk E, e, G, g) terisi ayat asli.

    Total lebar sayap 55 per sisi: ganjil -> 1 + 110 = 111, genap -> 2 + 110 = 112.
    Di bawah angka ini (tetapi >= jumlah_ayat_minimum) posisi yang tidak tersedia
    pada blok E, e, G, g diisi 'NA' oleh backend1.
    """
    return 111 if n % 2 == 1 else 112


def periksa_sumber(df, log=print):
    """Beri tahu (tanpa mengubah data) hal-hal yang bergantung pada jenis sumber.

    - Baris tanpa aq_juz_id tidak masuk Juz mana pun (filter_data memakai ==).
    - Baris berulang (surat.ayat sama) WAJAR pada sumber hasil ekspansi 'Bobot';
      tetap diproses apa adanya, sehingga ayat yang sama bisa muncul lebih dari
      sekali di tabel P3 / Final.
    """
    kosong = int(df[KOLOM_FILTER].isna().sum())
    if kosong:
        log(f"[WARN] {kosong} baris tidak punya {KOLOM_FILTER}: tidak ikut diproses di Juz mana pun.")
    kunci = df["aq_surat_id"].astype(str) + "." + df["surat_ayat_no"].astype(str)
    ulang = int(kunci.duplicated().sum())
    if ulang:
        log(f"[INFO] Sumber memuat {ulang} baris berulang (surat.ayat sama), mis. hasil ekspansi Bobot. "
            f"Dianggap disengaja; diproses apa adanya.")


class TidakAdaYangDiproses(RuntimeError):
    """Tidak ada Juz yang memenuhi syarat jumlah ayat (bukan kerusakan program).

    Antarmuka menampilkannya sebagai peringatan biasa, tanpa traceback.
    """


def hitung_ayat_per_juz_df(df):
    """DataFrame sumber -> {nomor_juz: jumlah_baris}. Baris tanpa aq_juz_id diabaikan."""
    seri = df[KOLOM_FILTER].dropna().astype(int).value_counts()
    return {int(j): int(n) for j, n in seri.items()}


def hitung_ayat_per_juz(path):
    """Baca file sumber (hanya kolom aq_juz_id) -> {nomor_juz: jumlah_baris}."""
    import pandas as pd
    return hitung_ayat_per_juz_df(pd.read_excel(path, usecols=[KOLOM_FILTER]))


def status_juz(n):
    """'lengkap' (>= 111/112), 'na' (99/100 .. 110/111, blok E/e/G/g berisi NA), 'dilewati' (< 99/100)."""
    if n < jumlah_ayat_minimum(n):
        return "dilewati"
    return "lengkap" if n >= jumlah_ayat_penuh(n) else "na"


def ringkas_rentang(angka):
    """[1,2,3,5,7,8] -> '1-3, 5, 7-8'."""
    angka = sorted(set(angka))
    if not angka:
        return "-"
    bagian, awal, akhir = [], angka[0], angka[0]
    for a in angka[1:]:
        if a == akhir + 1:
            akhir = a
            continue
        bagian.append(f"{awal}-{akhir}" if akhir > awal else str(awal))
        awal = akhir = a
    bagian.append(f"{awal}-{akhir}" if akhir > awal else str(awal))
    return ", ".join(bagian)


def ringkasan_juz(hitung, daftar_juz=range(1, 31)):
    """Kelompokkan Juz menurut status. Return dict {'lengkap': [...], 'na': [...], 'dilewati': [...]}."""
    hasil = {"lengkap": [], "na": [], "dilewati": []}
    for j in daftar_juz:
        hasil[status_juz(hitung.get(j, 0))].append(j)
    return hasil


def teks_ringkasan_juz(hitung):
    """Satu paragraf pendek untuk ditampilkan di antarmuka."""
    r = ringkasan_juz(hitung)
    return (f"Lengkap: {ringkas_rentang(r['lengkap'])}  |  Memuat 'NA' di Proses_1: "
            f"{ringkas_rentang(r['na'])}  |  Dilewati (ayat < 99/100): {ringkas_rentang(r['dilewati'])}")


def pesan_tidak_ada(daftar_juz, hitung):
    """Pesan jelas saat tidak ada satu pun Juz yang diminta memenuhi syarat."""
    baris = ["Tidak ada Juz yang memenuhi syarat jumlah ayat, jadi tidak ada file yang dibuat."]
    daftar_juz = list(daftar_juz)
    for j in daftar_juz[:8]:
        n = hitung.get(j, 0)
        if n == 0:
            baris.append(f"  - Juz {j}: tidak ada data di sumber.")
        else:
            baris.append(f"  - Juz {j}: {n} ayat (minimum {jumlah_ayat_minimum(n)}).")
    if len(daftar_juz) > 8:
        baris.append(f"  - ... dan {len(daftar_juz) - 8} Juz lain (semuanya di bawah minimum).")
    r = ringkasan_juz(hitung)
    layak = sorted(r["lengkap"] + r["na"])
    baris.append(f"Juz yang memenuhi syarat pada sumber ini: {ringkas_rentang(layak)}." if layak
                 else "Tidak ada satu pun Juz pada sumber ini yang memenuhi syarat (minimum 99 ayat ganjil / 100 ayat genap).")
    return "\n".join(baris)


# =============================================================================
# PARAMETER & PROSES
# =============================================================================
@dataclass
class ParamJBAH:
    file_sumber: str
    daftar_juz: List[int]
    folder_output: str                       # path folder (dibuat jika belum ada)
    template_file: str = DEFAULT_TEMPLATE
    jenis: str = "pengguna"                  # "pengguna" | "praktisi"
    format_output: str = "excel"             # "excel" | "html"
    mode_excel: str = "single_file"          # "single_file" | "per_juz" (khusus excel)
    concept_label: str = DEFAULT_CONCEPT
    signature_text: str = DEFAULT_SIGNATURE
    daftar_metode: Tuple[str, ...] = DAFTAR_METODE
    cek_min_ayat: bool = True                # lewati Juz yang ayatnya < 99 (ganjil) / 100 (genap)
    simpan_rawprocess: bool = True           # panggil dataextraction jika ada


def _validasi(p):
    if p.jenis not in JENIS_VALID:
        raise ValueError(f"jenis harus salah satu dari {JENIS_VALID}")
    if p.format_output not in FORMAT_VALID:
        raise ValueError(f"format_output harus salah satu dari {FORMAT_VALID}")
    if p.format_output == "excel" and p.mode_excel not in MODE_EXCEL_VALID:
        raise ValueError(f"mode_excel harus salah satu dari {MODE_EXCEL_VALID}")
    if not p.daftar_juz:
        raise ValueError("daftar_juz kosong.")
    for m in p.daftar_metode:
        if m not in DAFTAR_METODE:
            raise ValueError(f"Metode tidak dikenal: {m}")
    if not os.path.isfile(p.file_sumber):
        raise ValueError(f"File sumber tidak ditemukan: {p.file_sumber}")


def _hitung_metode(app, metode):
    """Perhitungan inti - urutan sama persis dengan userinput.py lama."""
    app.set_metode(metode)
    app.proses_1_dan_2()
    app.proses_3()
    app.generate_tabel_jb_init()
    app.generate_tabel_ah_final()


def _sheet_tersedia(app, jenis):
    if jenis == "praktisi":
        urut = [("Init", app.df_init), ("Proses_1", app.df_p1), ("Proses_2", app.df_p2),
                ("Proses_3", app.df_p3), ("Final", app.df_final)]
    else:
        urut = [("Init", app.df_init), ("Final", app.df_final)]
    return [(tipe, df.copy()) for tipe, df in urut]


def jalankan_proses(p, log: Callable = print):
    """Jalankan seluruh proses sesuai ParamJBAH. Return: list path file yang dibuat."""
    _validasi(p)
    from backend1 import PengolahDataJBAH
    from outputproc import tulis_excel_berformat

    simpan_raw = None
    if p.simpan_rawprocess:
        try:
            from dataextraction import save_filtered_data_to_excel as simpan_raw
        except ImportError:
            log("[WARN] dataextraction.py tidak ditemukan: penyimpanan data terfilter "
                "ke 'rawprocess' dilewati.")

    app = PengolahDataJBAH(p.file_sumber, concept_label=p.concept_label,
                           signature_text=p.signature_text)
    if app.raw_data is None:
        raise RuntimeError("Gagal memuat file sumber (lihat pesan di atas).")
    kurang = KOLOM_WAJIB - set(app.raw_data.columns)
    if kurang:
        raise RuntimeError(f"File sumber tidak punya kolom wajib: {sorted(kurang)}. "
                           f"Kolom yang ada: {list(app.raw_data.columns)}")

    periksa_sumber(app.raw_data, log)
    hitung = hitung_ayat_per_juz_df(app.raw_data)
    if p.cek_min_ayat and not any(status_juz(hitung.get(j, 0)) != "dilewati" for j in p.daftar_juz):
        raise TidakAdaYangDiproses(pesan_tidak_ada(p.daftar_juz, hitung))   # sebelum folder dibuat
    os.makedirs(p.folder_output, exist_ok=True)
    ext_final = ".html" if p.format_output == "html" else ".xlsx"
    template, catatan = normalisasi_template(p.template_file, ext_final)
    for c in catatan:
        log(f"[INFO] {c}")
    log(f"[INFO] Folder output: {p.folder_output}")
    log(f"[INFO] Template file: {template}")

    file_dibuat = []
    sheets_gabungan = []            # untuk mode single_file
    juz_diproses, juz_dilewati = [], []

    for juz in p.daftar_juz:
        log(f"\n=== Memproses Juz {juz} ===")
        staging = app.filter_data(KOLOM_FILTER, juz)
        if staging is None:
            log(f"[WARNING] Melewatkan Juz {juz} karena tidak ada data.")
            juz_dilewati.append(juz)
            continue
        n_ayat = app.total_ayat
        if p.cek_min_ayat and n_ayat < jumlah_ayat_minimum(n_ayat):
            log(f"[WARNING] Melewatkan Juz {juz}: {n_ayat} ayat < minimum "
                f"{jumlah_ayat_minimum(n_ayat)} (syarat tabel Proses_2, Proses_3 dan Final).")
            juz_dilewati.append(juz)
            continue
        if n_ayat < jumlah_ayat_penuh(n_ayat):
            log(f"[INFO] Juz {juz}: {n_ayat} ayat < {jumlah_ayat_penuh(n_ayat)}. Blok E, e, G, g "
                f"(Proses_1 & Init) memuat 'NA' pada posisi ayat yang tidak tersedia; "
                f"Proses_2, Proses_3 dan Final tetap lengkap.")
        juz_diproses.append(juz)
        if simpan_raw is not None:
            simpan_raw(staging, juz)

        sheets_juz = []             # untuk mode per_juz
        for metode in p.daftar_metode:
            _hitung_metode(app, metode)

            if p.format_output == "html":
                path = os.path.join(p.folder_output, isi_template(template, juz, metode))
                app.export_excel(path, jenis=p.jenis, format="html")
                file_dibuat.append(path)
            elif p.mode_excel == "single_file":
                for tipe, df in _sheet_tersedia(app, p.jenis):
                    sheets_gabungan.append((f"Juz{juz}_{metode}_{tipe}", df))
            else:  # per_juz
                for tipe, df in _sheet_tersedia(app, p.jenis):
                    sheets_juz.append((f"{juz}_{tipe}_{metode}", df))

        if p.format_output == "excel" and p.mode_excel == "per_juz" and sheets_juz:
            path = os.path.join(p.folder_output, isi_template(template, juz, "ALL"))
            log(f"[INFO] Mengekspor ke file: {path}")
            tulis_excel_berformat(path, sheets_juz, p.signature_text)
            file_dibuat.append(path)

    if p.format_output == "excel" and p.mode_excel == "single_file":
        if not sheets_gabungan:
            log(f"[WARNING] Tidak ada data yang berhasil diproses dari Juz {p.daftar_juz}. "
                f"File Excel besar tidak dibuat.")
        else:
            path = os.path.join(p.folder_output, isi_template(template, "ALL", "ALL"))
            log(f"[INFO] Menulis {len(sheets_gabungan)} sheet ke file gabungan.")
            tulis_excel_berformat(path, sheets_gabungan, p.signature_text)
            file_dibuat.append(path)

    log(f"\n[RINGKAS] Diproses: {ringkas_rentang(juz_diproses)} | "
        f"Dilewati: {ringkas_rentang(juz_dilewati)} | File dibuat: {len(file_dibuat)}")
    if not file_dibuat:
        raise TidakAdaYangDiproses("Tidak ada file yang dihasilkan (lihat Log di atas).")
    log("[OK] SELURUH PROSES SELESAI")
    return file_dibuat