"""
Excel Template Generator & Safe Reader/Writer for Siskeudes Bukti Pengeluaran Bot.
"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHEET_INPUT = "Data_Input"
SHEET_GUIDE = "Panduan"

# Canonical column headers (order matters for template creation; reader matches flexibly by header name)
HEADERS = [
    "No",
    "Uraian",
    "Nama_Penerima",
    "Nilai",
    "Tanggal",
    "No_Rekening_Opsional",
    "STATUS",
    "NO_BUKTI_SISKEUDES",
    "NAMA_TERPILIH",
    "REK_TERPILIH",
    "CATATAN",
]

HEADER_ALIASES = {
    "no": "No",
    "uraian": "Uraian",
    "keterangan": "Uraian",
    "nama_penerima": "Nama_Penerima",
    "nama penerima": "Nama_Penerima",
    "penerima": "Nama_Penerima",
    "nama": "Nama_Penerima",
    "nilai": "Nilai",
    "nominal": "Nilai",
    "jumlah": "Nilai",
    "tanggal": "Tanggal",
    "tgl": "Tanggal",
    "tgl_bukti": "Tanggal",
    "tgl bukti": "Tanggal",
    "no_rekening_opsional": "No_Rekening_Opsional",
    "no_rekening": "No_Rekening_Opsional",
    "no rekening": "No_Rekening_Opsional",
    "rekening": "No_Rekening_Opsional",
    "rek_bank": "No_Rekening_Opsional",
    "status": "STATUS",
    "no_bukti_siskeudes": "NO_BUKTI_SISKEUDES",
    "no_bukti": "NO_BUKTI_SISKEUDES",
    "nama_terpilih": "NAMA_TERPILIH",
    "rek_terpilih": "REK_TERPILIH",
    "catatan": "CATATAN",
}


@dataclass
class InputRow:
    excel_row: int
    no: str
    uraian: str
    nama_penerima: str
    nilai: float
    tanggal: str  # formatted DD/MM/YYYY or empty string (means use GUI default)
    no_rekening_opsional: str
    status: str
    no_bukti_siskeudes: str
    nama_terpilih: str
    rek_terpilih: str
    catatan: str

    @property
    def is_done(self) -> bool:
        return self.status.strip().upper() == "SUKSES"


def parse_indonesian_number(raw: Any) -> float | None:
    """Parse numeric values from Excel cells or Indonesian formatted strings like '200.000,00' or '200,000'."""
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip()
    if not s:
        return None
    # Strip currency symbols & spaces
    s = re.sub(r"(?i)rp\.?", "", s).replace(" ", "").strip()
    if not s:
        return None

    # Handle Indonesian format: 1.250.000,50 vs US format: 1,250,000.50
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # Indonesian: '.' thousands, ',' decimal
            s = s.replace(".", "").replace(",", ".")
        else:
            # US: ',' thousands, '.' decimal
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            s = parts[0] + "." + parts[1]
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        # If multiple dots or exactly 3 digits after single dot -> thousands separator (e.g. 200.000)
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3):
            s = s.replace(".", "")

    try:
        return float(s)
    except ValueError:
        return None


def format_nilai_for_siskeudes_typing(value: float) -> str:
    """Format float for typing into Delphi TDBEdit currency box (Indonesian locale: comma decimal, no thousands sep)."""
    rounded = round(value, 2)
    if abs(rounded - round(rounded)) < 1e-9:
        return str(int(round(rounded)))
    return f"{rounded:.2f}".replace(".", ",")


def parse_date_to_ddmmyyyy(raw: Any) -> str:
    """Convert Excel date/datetime or string into DD/MM/YYYY; returns '' if blank."""
    if raw is None:
        return ""
    if isinstance(raw, (dt.datetime, dt.date)):
        return raw.strftime("%d/%m/%Y")
    s = str(raw).strip()
    if not s:
        return ""

    # Try common formats
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y"):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return s


def create_template(output_path: Path | str, default_date: str | None = None) -> Path:
    """Create a ready-to-use Excel template for Bukti Pengeluaran Siskeudes."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_INPUT

    # Styling palette
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_required = PatternFill("solid", fgColor="1E40AF")  # Deep blue for required input columns
    fill_optional = PatternFill("solid", fgColor="0F766E")  # Teal for optional input columns
    fill_output = PatternFill("solid", fgColor="475569")    # Slate for auto-filled output columns
    fill_example = PatternFill("solid", fgColor="FEF9C3")   # Soft yellow for sample rows

    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=11, color="0F172A")
    font_hint = Font(name="Calibri", size=10, italic=True, color="64748B")

    # Write headers
    required_cols = {"No", "Uraian", "Nama_Penerima", "Nilai"}
    optional_cols = {"Tanggal", "No_Rekening_Opsional"}

    ws.row_dimensions[1].height = 28
    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        if header in required_cols:
            cell.fill = fill_required
        elif header in optional_cols:
            cell.fill = fill_optional
        else:
            cell.fill = fill_output

    # Sample rows (clearly marked so user replaces them)
    today_str = default_date or dt.date.today().strftime("%d/%m/%Y")
    sample_rows = [
        [1, "Honorarium Kader Kesehatan 1 Bulan Nov s.d Des", "Budi Santoso", 200000, "", "", "", "", "", "", "CONTOH - ganti/hapus baris ini"],
        [2, "Honorarium Kader Kesehatan 2 Bulan Nov s.d Des", "Siti Aminah", 200000, today_str, "", "", "", "", "", "CONTOH - Tanggal boleh dikosongkan"],
    ]

    for r_offset, row_vals in enumerate(sample_rows, start=2):
        ws.row_dimensions[r_offset].height = 22
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_offset, column=c_idx, value=val)
            cell.font = font_body if c_idx < 11 else font_hint
            cell.fill = fill_example
            cell.border = border
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 4:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (5, 6, 7):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Pre-format empty rows 4..100 for easy pasting
    for r in range(4, 101):
        ws.cell(row=r, column=4).number_format = "#,##0"
        ws.cell(row=r, column=5).number_format = "@"
        ws.cell(row=r, column=6).number_format = "@"

    # Column widths
    widths = {
        1: 6,
        2: 46,
        3: 28,
        4: 16,
        5: 14,
        6: 22,
        7: 26,
        8: 26,
        9: 26,
        10: 18,
        11: 38,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"

    # Sheet 2: Panduan
    ws_guide = wb.create_sheet(title=SHEET_GUIDE)
    guide_lines = [
        ("PANDUAN PENGGUNAAN BOT AUTO-INPUT BUKTI PENGELUARAN SISKEUDES 2026", True),
        ("", False),
        ("1. KOLOM WAJIB DIISI (HEADER BIRU):", True),
        ("   - Uraian        : Keterangan kwitansi (contoh: Honorarium Kader Kesehatan 1 Bulan Nov s.d Des)", False),
        ("   - Nama_Penerima : Nama persis seperti di daftar penerima Siskeudes (tombol titik tiga '...').", False),
        ("   - Nilai         : Nominal angka biasa tanpa 'Rp' (contoh: 200000). Boleh format ribuan Excel.", False),
        ("", False),
        ("2. KOLOM OPSIONAL (HEADER HIJAU TOSCA):", True),
        ("   - Tanggal              : Boleh DIKOSONGKAN! Jika kosong, bot otomatis pakai Tanggal Default yang diatur di layar Bot (misal 03/12/2026).", False),
        ("   - No_Rekening_Opsional : Boleh dikosongkan. Isi hanya jika ada 2 penerima bernama sama persis agar bot memilih rekening yang tepat.", False),
        ("", False),
        ("3. KOLOM HASIL OTOMATIS (HEADER ABU-ABU - JANGAN DIISI MANUAL):", True),
        ("   - STATUS               : Diisi otomatis oleh bot -> 'SUKSES' atau 'PENERIMA BELUM TERDAFTAR'.", False),
        ("   - NO_BUKTI_SISKEUDES   : Nomor kwitansi otomatis yang dihasilkan Siskeudes.", False),
        ("   - NAMA_TERPILIH        : Nama penerima yang benar-benar terpilih di Siskeudes (verifikasi).", False),
        ("   - REK_TERPILIH         : Nomor rekening yang terisi di Siskeudes.", False),
        ("   - CATATAN              : Waktu input atau alasan jika baris gagal/dilewati.", False),
        ("", False),
        ("4. FITUR LANJUT OTOMATIS (ANTI DOUBLE INPUT):", True),
        ("   - Baris yang kolom STATUS-nya sudah 'SUKSES' akan OTOMATIS DILEWATI jika bot dijalankan ulang.", False),
        ("   - Jadi jika koneksi VPN putus di tengah jalan, cukup klik MULAI lagi — bot lanjut dari baris yang belum SUKSES!", False),
        ("", False),
        ("5. CARA AMAN SEBELUM GAS BANYAK:", True),
        ("   - Hapus 2 baris contoh kuning di sheet Data_Input, lalu paste data asli Anda.", False),
        ("   - TUTUP file Excel ini sebelum klik MULAI di aplikasi Bot (supaya bot bisa menulis STATUS ke file Excel).", False),
        ("   - Buka Siskeudes -> masuk ke menu SPP Pelaksana Kegiatan -> tab Bukti Pengeluaran (pastikan tombol Tambah aktif).", False),
        ("   - Jalankan dulu dengan centang 'Mode Simulasi (1 Baris Tanpa Simpan)' untuk cek hasil pengisian.", False),
        ("   - Tekan tombol ESC kapan saja di keyboard untuk STOP DARURAT!", False),
    ]
    ws_guide.column_dimensions["A"].width = 115
    for idx, (text, is_bold) in enumerate(guide_lines, start=1):
        c = ws_guide.cell(row=idx, column=1, value=text)
        c.font = Font(name="Calibri", size=12 if idx == 1 else 11, bold=is_bold, color="1E3A8A" if idx == 1 else "0F172A")

    wb.save(out)
    return out


def _detect_columns(ws) -> dict[str, int]:
    """Map canonical header names to 1-based column indices."""
    col_map: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        raw = ws.cell(row=1, column=col_idx).value
        if raw is None:
            continue
        key = str(raw).strip().lower()
        canonical = HEADER_ALIASES.get(key)
        if canonical and canonical not in col_map:
            col_map[canonical] = col_idx
    return col_map


def ensure_output_columns(ws, col_map: dict[str, int]) -> dict[str, int]:
    """Ensure STATUS / NO_BUKTI_SISKEUDES / NAMA_TERPILIH / REK_TERPILIH / CATATAN columns exist."""
    next_col = ws.max_column + 1
    for col_name in ("STATUS", "NO_BUKTI_SISKEUDES", "NAMA_TERPILIH", "REK_TERPILIH", "CATATAN"):
        if col_name not in col_map:
            ws.cell(row=1, column=next_col, value=col_name)
            col_map[col_name] = next_col
            next_col += 1
    return col_map


def load_input_rows(excel_path: Path | str) -> tuple[list[InputRow], list[str]]:
    """
    Load input rows from Excel.
    Returns (rows, warnings).
    """
    path = Path(excel_path)
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SHEET_INPUT] if SHEET_INPUT in wb.sheetnames else wb.active
    col_map = _detect_columns(ws)

    warnings: list[str] = []
    missing_req = [c for c in ("Uraian", "Nama_Penerima", "Nilai") if c not in col_map]
    if missing_req:
        wb.close()
        raise ValueError(
            f"Kolom wajib tidak ditemukan di baris 1 sheet '{ws.title}': {', '.join(missing_req)}. "
            "Gunakan file dari tombol 'Buat Template Excel'."
        )

    def get_val(row_idx: int, name: str) -> Any:
        c = col_map.get(name)
        return ws.cell(row=row_idx, column=c).value if c else None

    rows: list[InputRow] = []
    for r in range(2, ws.max_row + 1):
        uraian_raw = get_val(r, "Uraian")
        nama_raw = get_val(r, "Nama_Penerima")
        nilai_raw = get_val(r, "Nilai")

        # Skip completely empty rows
        if all(x is None or str(x).strip() == "" for x in (uraian_raw, nama_raw, nilai_raw)):
            continue

        uraian = str(uraian_raw or "").strip()
        nama = str(nama_raw or "").strip()
        nilai = parse_indonesian_number(nilai_raw)

        if not uraian or not nama or nilai is None or nilai <= 0:
            warnings.append(
                f"Baris {r} dilewati karena data wajib belum lengkap/valid "
                f"(Uraian='{uraian[:25]}', Nama='{nama}', Nilai='{nilai_raw}')."
            )
            continue

        no_val = str(get_val(r, "No") or (len(rows) + 1)).strip()
        tgl_val = parse_date_to_ddmmyyyy(get_val(r, "Tanggal"))
        rek_opt = str(get_val(r, "No_Rekening_Opsional") or "").strip()
        # Handle float-formatted account numbers from Excel (e.g. 602186024.0 -> 602186024)
        if rek_opt.endswith(".0") and rek_opt[:-2].isdigit():
            rek_opt = rek_opt[:-2]

        rows.append(
            InputRow(
                excel_row=r,
                no=no_val,
                uraian=uraian,
                nama_penerima=nama,
                nilai=nilai,
                tanggal=tgl_val,
                no_rekening_opsional=rek_opt,
                status=str(get_val(r, "STATUS") or "").strip(),
                no_bukti_siskeudes=str(get_val(r, "NO_BUKTI_SISKEUDES") or "").strip(),
                nama_terpilih=str(get_val(r, "NAMA_TERPILIH") or "").strip(),
                rek_terpilih=str(get_val(r, "REK_TERPILIH") or "").strip(),
                catatan=str(get_val(r, "CATATAN") or "").strip(),
            )
        )

    wb.close()
    return rows, warnings


def check_excel_writable(excel_path: Path | str) -> tuple[bool, str]:
    """Check if the Excel file is not locked by Microsoft Excel."""
    path = Path(excel_path)
    try:
        with path.open("r+b"):
            return True, "OK"
    except PermissionError:
        return (
            False,
            f"File '{path.name}' sedang terbuka di Microsoft Excel! Tutup dulu file Excel-nya supaya bot bisa mencatat hasil tiap baris.",
        )
    except Exception as exc:
        return False, str(exc)


def update_row_result(
    excel_path: Path | str,
    excel_row: int,
    status: str,
    no_bukti: str = "",
    nama_terpilih: str = "",
    rek_terpilih: str = "",
    catatan: str = "",
) -> None:
    """Persist row execution status back into the Excel workbook."""
    path = Path(excel_path)
    wb = openpyxl.load_workbook(path)
    ws = wb[SHEET_INPUT] if SHEET_INPUT in wb.sheetnames else wb.active
    col_map = ensure_output_columns(ws, _detect_columns(ws))

    ws.cell(row=excel_row, column=col_map["STATUS"], value=status)
    if no_bukti:
        ws.cell(row=excel_row, column=col_map["NO_BUKTI_SISKEUDES"], value=no_bukti)
    if nama_terpilih:
        ws.cell(row=excel_row, column=col_map["NAMA_TERPILIH"], value=nama_terpilih)
    if rek_terpilih:
        ws.cell(row=excel_row, column=col_map["REK_TERPILIH"], value=rek_terpilih)
    ws.cell(row=excel_row, column=col_map["CATATAN"], value=catatan)

    # Color-code STATUS cell for fast visual scanning
    status_cell = ws.cell(row=excel_row, column=col_map["STATUS"])
    upper = status.strip().upper()
    if upper == "SUKSES":
        status_cell.fill = PatternFill("solid", fgColor="DCFCE7")
        status_cell.font = Font(name="Calibri", size=11, bold=True, color="166534")
    elif "BELUM TERDAFTAR" in upper or "TIDAK DITEMUKAN" in upper:
        status_cell.fill = PatternFill("solid", fgColor="FEF3C7")
        status_cell.font = Font(name="Calibri", size=11, bold=True, color="92400E")
    elif upper == "SIMULASI":
        status_cell.fill = PatternFill("solid", fgColor="DBEAFE")
        status_cell.font = Font(name="Calibri", size=11, bold=True, color="1E40AF")
    else:
        status_cell.fill = PatternFill("solid", fgColor="FEE2E2")
        status_cell.font = Font(name="Calibri", size=11, bold=True, color="991B1B")

    wb.save(path)
    wb.close()


if __name__ == "__main__":
    default_out = Path(__file__).parent / "Template_Bukti_Pengeluaran_Siskeudes.xlsx"
    created = create_template(default_out)
    print(f"Template dibuat: {created}")
