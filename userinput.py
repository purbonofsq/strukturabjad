# userinput.py
# =============================================================================
# Lapisan CLI: hanya MENANYAKAN pilihan lalu memanggil jbah_pipeline.
# Semua pemrosesan ada di jbah_pipeline.py; styling & penulisan file di
# outputproc.py; perhitungan di backend1.py (tidak diubah).
# =============================================================================

import os
import sys

from jbah_pipeline import (  # noqa: F401  (diekspor ulang untuk kompatibilitas)
    DEFAULT_CONCEPT, DEFAULT_SIGNATURE, DEFAULT_TEMPLATE,
    ParamJBAH, TidakAdaYangDiproses, jalankan_proses, normalisasi_template,
    parse_juz_input, sanitize_filename,
)
from outputproc import terapkan_style_final as apply_final_style      # noqa: F401
from outputproc import terapkan_style_standar as apply_standard_style  # noqa: F401


def list_available_datasource(script_dir):
    """List file Excel yang tersedia di folder datasource."""
    datasource_dir = os.path.join(script_dir, "datasource")
    available = []
    if os.path.isdir(datasource_dir):
        for f in sorted(os.listdir(datasource_dir)):
            if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$"):
                available.append((os.path.splitext(f)[0], f))
    return available


def _tanya_pilihan(pertanyaan, pilihan):
    """pilihan: dict huruf -> nilai. Enter = 'a' (default)."""
    while True:
        jawab = input(pertanyaan).strip().lower() or "a"
        if jawab in pilihan:
            return pilihan[jawab]
        print("[ERROR] Pilihan tidak valid. Harap masukkan 'a' atau 'b'.")


def main():
    print("--- MEMULAI PENGOLAH DATA JBAH (USER INPUT) ---")
    script_dir = os.path.dirname(os.path.abspath(__file__))
    datasource_dir = os.path.join(script_dir, "datasource")
    DEFAULT_SOURCE_NAME = "rawahaq"

    # 1. Sumber data
    print("\n--- PILIH FILE SUMBER DATA ---")
    available_files = list_available_datasource(script_dir)
    if not available_files:
        print(f"[ERROR] Tidak ada file Excel (.xlsx/.xls) di folder: {datasource_dir}")
        print("        Silakan letakkan file data sumber Anda di folder tersebut terlebih dahulu.")
        sys.exit(1)

    default_idx = 1
    for idx, (nama, _) in enumerate(available_files, 1):
        if nama.lower() == DEFAULT_SOURCE_NAME.lower():
            default_idx = idx
            break

    print("File Excel yang tersedia di folder 'datasource':")
    for idx, (_, full_name) in enumerate(available_files, 1):
        print(f"  {idx}. {full_name}{' [default]' if idx == default_idx else ''}")

    while True:
        pilihan = input(f"Masukkan nomor pilihan Anda (default: {default_idx}): ").strip() or str(default_idx)
        try:
            nomor = int(pilihan)
            if 1 <= nomor <= len(available_files):
                file_mentah = os.path.join(datasource_dir, available_files[nomor - 1][1])
                print(f"[INFO] Pilihan #{nomor}: {available_files[nomor - 1][1]}")
                print(f"[INFO] Menggunakan file sumber: {file_mentah}")
                break
            print(f"[ERROR] Nomor tidak valid. Masukkan angka antara 1 sampai {len(available_files)}.")
        except ValueError:
            print(f"[ERROR] Masukkan hanya ANGKA (1-{len(available_files)}). Nama file manual tidak didukung.")

    # 2. Juz
    while True:
        try:
            juz_list = parse_juz_input(input("Masukkan nomor Juz (contoh: 1 atau 1-5 atau 1,3,5): "))
            break
        except ValueError as e:
            print(f"[ERROR] {e} Mohon coba lagi!")

    # 3. Folder & template nama file
    folder = sanitize_filename(input("Masukkan nama folder output (default: dataoutput): ").strip() or "dataoutput")
    print("\nFormat penamaan file (placeholder: {juz} = nomor juz, {metode} = T111/T222/T333)")
    print("  * Tips: Anda bisa memasukkan nama file tanpa placeholder, nanti akan ditambahkan otomatis.")
    template = input(f"Masukkan template nama file (default: {DEFAULT_TEMPLATE}): ").strip() or DEFAULT_TEMPLATE

    # 4. Jenis, format, mode
    jenis = _tanya_pilihan(
        "\nPilih jenis output - a. Pengguna (Init & Final saja)   b. Praktisi (Semua Tab)\n"
        "Masukkan pilihan (a/b) (default: a): ", {"a": "pengguna", "b": "praktisi"})
    format_output = _tanya_pilihan(
        "\nPilih format output - a. Excel   b. HTML\nMasukkan pilihan (a/b) (default: a): ",
        {"a": "excel", "b": "html"})
    mode_excel = "single_file"
    if format_output == "excel":
        mode_excel = _tanya_pilihan(
            "\nPilih mode output Excel:\n"
            "  a. Satu file besar untuk semua Juz & Metode (dengan formatting otomatis per sheet)\n"
            "  b. Satu file per Juz (semua metode dalam satu file)\n"
            "Masukkan pilihan (a/b) (default: a): ", {"a": "single_file", "b": "per_juz"})

    # 5. Label & tanda tangan
    concept_label = input(f"Masukkan label konsep dasar (default: {DEFAULT_CONCEPT}): ").strip() or DEFAULT_CONCEPT
    signature_text = input(f"Masukkan tanda tangan / penandatangan (default: {DEFAULT_SIGNATURE}): ").strip() or DEFAULT_SIGNATURE

    # 6. Proses
    param = ParamJBAH(
        file_sumber=file_mentah,
        daftar_juz=juz_list,
        folder_output=os.path.join(script_dir, folder or "dataoutput"),
        template_file=template,
        jenis=jenis,
        format_output=format_output,
        mode_excel=mode_excel,
        concept_label=concept_label,
        signature_text=signature_text,
    )
    try:
        jalankan_proses(param)
    except TidakAdaYangDiproses as e:
        print(f"[WARNING] {e}")
        sys.exit(1)
    except (ValueError, RuntimeError) as e:
        print(f"[ERROR] {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()