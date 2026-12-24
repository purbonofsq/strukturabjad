# outputproc.py
# =============================================================================
# SATU-SATUNYA tempat penulisan file dan styling output (Excel & HTML).
# Tidak ada perhitungan tabel di sini; perhitungan tetap di backend1.py.
#
# Perubahan dari versi sebelumnya:
#   - Styling Excel kini hanya ada di sini (dulu duplikat di userinput.py).
#     Standarnya memakai versi userinput.py: header terbaca (hitam), footer
#     lengkap "Berdasarkan Kajian ...", ada pengaman jumlah baris.
#   - Fungsi baru: tulis_excel_berformat() untuk file gabungan / per Juz.
#   - HTML: ada <meta charset>, header tidak lagi menampilkan "None", Juz tampil
#     di subjudul, footer sama dengan Excel, sel di-escape.
# API lama tetap ada: export_and_format_output, export_and_format_html,
# write_excel_output, FormatterTabelFinal.
# =============================================================================

import html as _html
import re
import traceback
from datetime import datetime

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

JUDUL_FOOTER = "Berdasarkan Kajian Tafsir Format Struktur Quran Lukman AQ Soemabrata"


def _teks_footer(signature_text):
    """Tiga baris footer yang dipakai Excel dan HTML."""
    return (
        JUDUL_FOOTER,
        f"Dituliskan kembali: {signature_text}",
        f"Dicetak di Depok: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
    )


def adalah_sheet_final(nama_sheet):
    """True untuk 'Final', 'Juz1_T111_Final', '1_Final_T111', dst."""
    return "Final" in re.split(r"[_ ]", nama_sheet)


# =============================================================================
# STYLING EXCEL (satu versi untuk semua jalur)
# =============================================================================
def terapkan_style_standar(ws):
    """Styling dasar untuk sheet selain Final."""
    font_header = Font(name="Arial", size=10, bold=True, color="000000")
    font_body = Font(name="Arial", size=10)
    font_label = Font(name="Arial", size=10, bold=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    fill_alt = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    if ws.max_row > 0:
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                cell.border = thin_border
                cell.alignment = align_center
                if row == 1:
                    cell.font = font_header
                else:
                    cell.font = font_body
                    if col == 1:
                        cell.font = font_label
                    if row % 2 == 0:
                        cell.fill = fill_alt
    ws.freeze_panes = "A2"
    for col in range(1, ws.max_column + 1):
        column_letter = get_column_letter(col)
        max_length = 0
        for row in range(1, ws.max_row + 1):
            cell_value = ws.cell(row=row, column=col).value
            if cell_value is None:
                continue
            max_length = max(max_length, len(str(cell_value)) + 2)
        ws.column_dimensions[column_letter].width = min(max_length + 2, 40)


def terapkan_style_final(ws, signature_text):
    """Styling khusus sheet Final (Tabel Asmaul Husna) + footer."""
    font_title = Font(name="Arial", size=14, bold=True, color="000000")
    font_subtitle = Font(name="Arial", size=11, bold=True, italic=True)
    font_header = Font(name="Arial", size=11, bold=True, color="000000")
    font_body_regular = Font(name="Arial", size=10)
    font_arab = Font(name="Arial", size=12, bold=True)
    font_label = Font(name="Arial", size=10, bold=True, color="000000")
    font_label_italic = Font(name="Arial", size=10, bold=True, italic=True)
    font_label_bold = Font(name="Arial", size=10, bold=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_center_top = Alignment(horizontal="center", vertical="top", wrap_text=True)
    fill_alt_row = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
    thick_border = Border(
        left=Side(style="thick"), right=Side(style="thick"),
        top=Side(style="thick"), bottom=Side(style="thick")
    )

    if ws.max_row < 6:
        print(f"[WARNING] Sheet '{ws.title}' tidak cukup baris untuk styling Final. Membatalkan styling.")
        return

    ws.merge_cells("A1:J1")
    ws["A1"].font = font_title
    ws["A1"].alignment = align_center
    ws.merge_cells("A2:J2")
    ws["A2"].font = font_subtitle
    ws["A2"].alignment = align_center
    for rng, sel in (("A4:C4", "A4"), ("D4:G4", "D4"), ("H4:J4", "H4")):
        ws.merge_cells(rng)
        ws[sel].alignment = align_center
        ws[sel].border = thick_border
        ws[sel].font = font_label
    ws["B3"].font = font_label_italic
    ws["I3"].font = font_subtitle

    for col in range(1, 11):
        cell = ws.cell(row=5, column=col)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = thin_border

    max_r = ws.max_row
    max_c = min(10, ws.max_column)
    for row in range(6, max_r + 1):
        for col in range(1, max_c + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = align_center_top
            cell.border = thin_border
            if col == 10:
                cell.font = font_arab
            elif col == 1:
                cell.font = font_label_italic
            elif col in {2, 4, 6, 8}:
                cell.font = font_label_bold
            else:
                cell.font = font_body_regular
            if row % 2 == 0:
                cell.fill = fill_alt_row

    column_widths = {"A": 5, "B": 7, "C": 10, "D": 4, "E": 10, "F": 4, "G": 10, "H": 7, "I": 15, "J": 5}
    for col_letter, width in column_widths.items():
        if col_letter in ws.column_dimensions:
            ws.column_dimensions[col_letter].width = width

    judul, stempel, waktu = _teks_footer(signature_text)
    baris = ws.max_row + 2
    ws.merge_cells(start_row=baris, start_column=1, end_row=baris, end_column=10)
    ws.cell(baris, 1, value=judul)
    ws.cell(baris, 1).font = Font(name="Arial", size=12, bold=True, color="1F497D")
    ws.cell(baris, 1).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=baris + 1, start_column=1, end_row=baris + 1, end_column=10)
    ws.cell(baris + 1, 1, value=stempel)
    ws.cell(baris + 1, 1).font = font_label_bold
    ws.cell(baris + 1, 1).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=baris + 2, start_column=1, end_row=baris + 2, end_column=10)
    ws.cell(baris + 2, 1, value=waktu)
    ws.cell(baris + 2, 1).font = Font(name="Arial", size=9, italic=True)
    ws.cell(baris + 2, 1).alignment = Alignment(horizontal="center", vertical="center")


def terapkan_style_workbook(path_file, signature_text):
    """Buka file, beri style tiap sheet (Final vs standar), simpan kembali."""
    wb = openpyxl.load_workbook(path_file)
    for nama in wb.sheetnames:
        ws = wb[nama]
        if adalah_sheet_final(nama):
            terapkan_style_final(ws, signature_text)
        else:
            terapkan_style_standar(ws)
    wb.save(path_file)


def tulis_excel_berformat(path_file, daftar_sheet, signature_text):
    """Tulis banyak sheet ke satu file Excel lalu beri format otomatis.

    daftar_sheet : list of (nama_sheet, DataFrame)
    Dipakai oleh mode 'satu file besar' dan 'satu file per Juz'.
    """
    with pd.ExcelWriter(path_file, engine="openpyxl") as writer:
        for nama, df in daftar_sheet:
            df.to_excel(writer, sheet_name=nama, index=False)
    print(f"[SAVED] File Excel disimpan sebagai: {path_file}")
    print("[INFO] Menerapkan formatting otomatis ke setiap sheet...")
    try:
        terapkan_style_workbook(path_file, signature_text)
        print(f"[OK] Formatting otomatis berhasil diterapkan ke file: {path_file}")
    except Exception as e:
        print(f"[ERROR] Gagal menerapkan formatting ke file {path_file}: {e}")
        traceback.print_exc()
    return path_file


# =============================================================================
# EKSPOR HTML
# =============================================================================
_CSS_HTML = """
body { font-family: Arial, sans-serif; margin: 20px; }
h1, h2 { color: #1F497D; }
table { border-collapse: collapse; width: 100%; margin-bottom: 20px; table-layout: fixed; }
th, td { border: 1px solid black; padding: 8px; text-align: center; vertical-align: middle; overflow: hidden; text-overflow: ellipsis; }
th { background-color: #1F497D; color: white; font-weight: bold; }
tr:nth-child(even) { background-color: #D9D9D9; }
.final-title { font-size: 14pt; font-weight: bold; text-align: center; background-color: #E9F2FF; }
.final-concept { font-size: 12pt; font-weight: bold; text-align: center; background-color: #E9F2FF; }
.final-subtitle { font-size: 11pt; font-weight: bold; font-style: italic; text-align: center; background-color: #E9F2FF; }
.final-sub-header { font-weight: bold; text-align: center; border: 3px solid black; }
.final-arab-col { font-weight: bold; font-size: 12pt; }
.final-label-col { font-weight: bold; }
.signature-title { text-align: center; background-color: #E9F2FF; font-weight: bold; font-size: 12pt; color: #1F497D; border: 1px solid black; padding: 6px; }
.signature-stamp, .signature-time { text-align: center; border: 1px solid black; padding: 6px; }
""".strip()

_LEBAR_KOLOM_FINAL = [6, 9, 13, 6, 13, 6, 13, 9, 19, 6]   # persen, total 100


def _e(x):
    return _html.escape(str(x))


def _html_tabel_final(df, sig_text):
    """Tabel Final sebagai HTML (struktur sama dengan sheet Final di Excel).

    Susunan baris df_final: 0 = label konsep, 1 = metode/Juz, 2 = kelompok kolom,
    3 = judul kolom, 4.. = data 33 huruf.
    """
    p = ['<table class="final-table"><colgroup>']
    p += [f'<col style="width:{w}%">' for w in _LEBAR_KOLOM_FINAL]
    p.append("</colgroup>")
    p.append(f'<tr><td colspan="10" class="final-title">{_e(df.columns[0])}</td></tr>')
    p.append(f'<tr><td colspan="10" class="final-concept">{_e(df.iloc[0, 0])}</td></tr>')
    p.append(f'<tr><td colspan="5" class="final-subtitle">{_e(df.iloc[1, 1])}</td>'
             f'<td colspan="5" class="final-subtitle">{_e(df.iloc[1, 8])}</td></tr>')
    p.append(f'<tr><td colspan="3" class="final-sub-header">{_e(df.iloc[2, 0])}</td>'
             f'<td colspan="4" class="final-sub-header">{_e(df.iloc[2, 3])}</td>'
             f'<td colspan="3" class="final-sub-header">{_e(df.iloc[2, 7])}</td></tr>')
    p.append("<tr>" + "".join(f"<th>{_e(v)}</th>" for v in df.iloc[3]) + "</tr>")
    for _, row in df.iloc[4:].iterrows():
        p.append("<tr>")
        for i, cell in enumerate(row):
            kelas = ""
            if i in (0, 1, 3, 5, 7):
                kelas = "final-label-col"
            elif i == 9:
                kelas = "final-arab-col"
            p.append(f'<td class="{kelas}">{_e(cell)}</td>')
        p.append("</tr>")
    p.append("</table>")
    judul, stempel, waktu = _teks_footer(sig_text)
    p.append(f'<div class="signature-title">{_e(judul)}</div>')
    p.append(f'<div class="signature-stamp">{_e(stempel)}</div>')
    p.append(f'<div class="signature-time">{_e(waktu)}</div>')
    return "".join(p)


def export_and_format_html(processor, output_name, jenis="pengguna", signature_text=None):
    """Ekspor hasil ke file HTML."""
    print(f"[INFO] Mengekspor ke HTML: {output_name} (jenis: {jenis})")

    if jenis not in ("pengguna", "praktisi"):
        print(f"[WARNING] Jenis output '{jenis}' tidak dikenal untuk HTML. Gunakan 'pengguna' atau 'praktisi'.")
        return

    def bersih(nama):
        df = getattr(processor, nama, None)
        return df.fillna("") if df is not None else None

    if jenis == "pengguna":
        sheets = [("Init", bersih("df_init")), ("Final", bersih("df_final"))]
    else:
        sheets = [("Init", bersih("df_init")), ("Proses 1", bersih("df_p1")),
                  ("Proses 2", bersih("df_p2")), ("Proses 3", bersih("df_p3")),
                  ("Final", bersih("df_final"))]

    sig_text = signature_text or processor.signature_text
    html_parts = [
        '<!DOCTYPE html><html lang="id"><head><meta charset="utf-8">',
        f"<title>Output JBAH - {_e(processor.metode_aktif)}</title>",
        f"<style>{_CSS_HTML}</style></head><body>",
    ]
    for nama, df in sheets:
        if df is None or df.empty:
            continue
        html_parts.append(f"<h2>Sheet: {_e(nama)} ({_e(processor.metode_aktif)})</h2>")
        if nama == "Final":
            html_parts.append(_html_tabel_final(df, sig_text))
        else:
            html_parts.append(df.to_html(index=False, classes="standard-table"))
    html_parts.append("</body></html>")

    try:
        with open(output_name, "w", encoding="utf-8") as f:
            f.write("".join(html_parts))
        print(f"[SAVED] File HTML {processor.metode_aktif} disimpan sebagai: {output_name}")
    except Exception as e:
        print(f"[ERROR] Gagal menyimpan file HTML '{output_name}': {e}")
        traceback.print_exc()


# =============================================================================
# EKSPOR EXCEL (satu file per pemanggilan; dipakai backend1.export_excel)
# =============================================================================
def write_excel_output(processor, output_name, jenis="pengguna"):
    """Ekspor DataFrame hasil pemrosesan ke file Excel (tanpa styling)."""
    if jenis not in ("pengguna", "praktisi"):
        print(f"[WARNING] Jenis output '{jenis}' tidak dikenal, menggunakan default 'pengguna'.")
        jenis = "pengguna"
    if jenis == "praktisi":
        urutan = [("Init", "df_init"), ("Proses 1", "df_p1"), ("Proses 2", "df_p2"),
                  ("Proses 3", "df_p3"), ("Final", "df_final")]
    else:
        urutan = [("Init", "df_init"), ("Final", "df_final")]
    with pd.ExcelWriter(output_name, engine="openpyxl") as writer:
        for nama, atribut in urutan:
            df = getattr(processor, atribut, None)
            if df is not None:
                df.to_excel(writer, sheet_name=nama, index=False)
    print(f"[SAVED] File Excel {processor.metode_aktif} disimpan sebagai: {output_name}")
    return output_name


def export_and_format_output(processor, output_name, jenis="pengguna", format="excel",
                             sheet_name="Final", signature_text=None):
    """Ekspor hasil pemrosesan lalu terapkan format Excel atau buat HTML."""
    if format.lower() == "excel":
        write_excel_output(processor, output_name, jenis=jenis)
        FormatterTabelFinal(
            output_name, sheet_name=sheet_name,
            signature_text=signature_text or processor.signature_text
        ).apply_formatting()
    elif format.lower() == "html":
        export_and_format_html(processor, output_name, jenis=jenis,
                               signature_text=signature_text or processor.signature_text)
    else:
        print(f"[ERROR] Format '{format}' tidak didukung. Gunakan 'excel' atau 'html'.")
        return
    return output_name


class FormatterTabelFinal:
    """Pemformat file Excel berisi sheet Init/Proses/Final (memakai styling bersama)."""

    def __init__(self, file_path, sheet_name="Final", signature_text="Ainurrahman Cluster MDC"):
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.signature_text = signature_text

    def _get_target_sheets(self, wb):
        semua = ["Init", "Proses 1", "Proses 2", "Proses 3", "Final"]
        if self.sheet_name == "Final":
            return [n for n in semua if n in wb.sheetnames]
        if self.sheet_name == "All":
            return [n for n in wb.sheetnames if n in semua]
        if self.sheet_name in wb.sheetnames:
            return [self.sheet_name]
        print(f"[WARNING] Sheet '{self.sheet_name}' tidak ditemukan di workbook.")
        return []

    def _apply_standard_style(self, ws):
        terapkan_style_standar(ws)

    def _apply_final_style(self, ws):
        terapkan_style_final(ws, self.signature_text)

    def apply_formatting(self):
        try:
            wb = openpyxl.load_workbook(self.file_path)
            target = self._get_target_sheets(wb)
            if not target:
                print(f"[WARNING] Tidak ada sheet target yang ditemukan untuk formatting: {self.sheet_name}")
                return
            for nama in target:
                ws = wb[nama]
                if adalah_sheet_final(nama):
                    self._apply_final_style(ws)
                else:
                    self._apply_standard_style(ws)
            wb.save(self.file_path)
            print(f"[OK] Format dan Style berhasil diaplikasikan pada sheet(s): {', '.join(target)}")
        except Exception as e:
            print(f"[ERROR] Gagal melakukan styling: {e}")
