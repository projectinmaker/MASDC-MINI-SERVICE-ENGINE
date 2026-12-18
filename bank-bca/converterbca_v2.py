import os
import re
import pandas as pd
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

from pdf_utils import repair_pdf
from parse_bcav2 import parse_bca_pdf


# =========================
# KONSTANTA WARNA
# =========================

COLOR_RED       = "FFFF0000"   # font merah  → KR (uang masuk) di jurnal
COLOR_HEADER_BG = "FF1F4E79"   # biru tua    → header kolom
COLOR_HEADER_FG = "FFFFFFFF"   # putih       → teks header
COLOR_TOTAL_BG  = "FFD9E1F2"   # biru muda   → baris total
COLOR_ALT_BG    = "FFF5F8FF"   # biru sangat muda → zebra strip

NUM_FMT = '#,##0'              # format angka standar


# =========================
# HELPER STYLES
# =========================

def _hdr_font(bold=True, color=COLOR_HEADER_FG, size=10):
    return Font(name="Trebuchet MS", bold=bold, color=color, size=size)


def _body_font(bold=False, color="FF000000", size=10):
    return Font(name="Trebuchet MS", bold=bold, color=color, size=size)


def _red_font(bold=False, size=10):
    return Font(name="Trebuchet MS", bold=bold, color=COLOR_RED, size=size)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def _thin_border():
    side = Side(style="thin", color="FFD0D0D0")
    return Border(left=side, right=side, top=side, bottom=side)


def _center():
    return Alignment(horizontal="center", vertical="center", wrap_text=False)


def _left(wrap=False):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)


# =========================
# DETEKSI BULAN DARI DATA
# =========================

def _month_name(df: pd.DataFrame) -> str:
    """Ambil nama bulan (Indonesia) dari kolom tanggal pertama yang valid."""
    MONTH_ID = {
        1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
        5: "Mei", 6: "Jun", 7: "Jul", 8: "Agu",
        9: "Sep", 10: "Okt", 11: "Nov", 12: "Des",
    }
    try:
        first_date = df["tanggal"].dropna().iloc[0]
        if isinstance(first_date, str):
            first_date = datetime.strptime(first_date, "%Y-%m-%d").date()
        return MONTH_ID.get(first_date.month, "Jan")
    except Exception:
        return "Jan"


# =========================
# BUILD SHEET BUKU BANK
# =========================

def _build_buku_bank(ws, df: pd.DataFrame, meta: dict):
    """
    Format output sheet Buku Bank sesuai contoh Excel:
    Baris 1-4 : header perusahaan
    Baris 6   : header kolom
    Baris 7   : baris total (sum formula)
    Baris 8+  : data transaksi
    """

    # ── Header perusahaan ──────────────────────────────────────────
    ws["A1"] = meta.get("company", "PT ASAHI SUKSES INDUSTRI")
    ws["A2"] = meta.get("bank", "Bank BCA")
    ws["A3"] = f"No, Rek {meta.get('account_no', '')}"
    ws["A4"] = f"Tahun {meta.get('year', '')}"

    for r in range(1, 5):
        ws[f"A{r}"].font = Font(name="Arial", bold=(r == 1), size=10)

    # ── Header kolom (baris 6) ─────────────────────────────────────
    headers = ["TANGGAL", "KETERANGAN", "DEBIT", "KREDIT", "SALDO"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=6, column=col, value=h)
        cell.font    = _hdr_font()
        cell.fill    = _fill(COLOR_HEADER_BG)
        cell.alignment = _center()
        cell.border  = _thin_border()

    # ── Pisahkan SALDO AWAL vs transaksi ──────────────────────────
    is_saldo_awal = df["keterangan"].str.strip().str.lower().str.startswith("saldo awal")
    df_saldo = df[is_saldo_awal].copy()
    df_trx   = df[~is_saldo_awal].copy()

    saldo_awal_val = float(df_saldo["saldo"].iloc[0]) if len(df_saldo) > 0 else 0.0

    # ── Baris total (baris 7) ─────────────────────────────────────
    # Debit total = sum KR, Kredit total = sum DB, Saldo = saldo awal
    total_debit  = float(df_trx[df_trx["kode"] == "K"]["mutasi"].sum())
    total_kredit = float(df_trx[df_trx["kode"] == "D"]["mutasi"].sum())

    ws["C7"] = total_debit
    ws["D7"] = total_kredit
    ws["E7"] = saldo_awal_val

    for col in [3, 4, 5]:
        cell = ws.cell(row=7, column=col)
        cell.font      = Font(name="Arial", bold=True, size=10)
        cell.fill      = _fill(COLOR_TOTAL_BG)
        cell.alignment = _center()
        cell.number_format = NUM_FMT
        cell.border    = _thin_border()

    # ── Data transaksi (mulai baris 8) ───────────────────────────
    start_row = 8

    for i, (_, row) in enumerate(df_trx.iterrows()):
        r = start_row + i
        is_alt = (i % 2 == 1)
        bg = COLOR_ALT_BG if is_alt else "FFFFFFFF"

        # Tanggal
        tgl = row["tanggal"]
        if isinstance(tgl, str):
            tgl = datetime.strptime(tgl, "%Y-%m-%d").date()
        c_tgl = ws.cell(row=r, column=1, value=tgl)
        c_tgl.number_format = "DD/MM/YY"
        c_tgl.font      = _body_font()
        c_tgl.fill      = _fill(bg)
        c_tgl.alignment = _center()
        c_tgl.border    = _thin_border()

        # Keterangan
        c_ket = ws.cell(row=r, column=2, value=str(row["keterangan"]).strip())
        c_ket.font      = _body_font()
        c_ket.fill      = _fill(bg)
        c_ket.alignment = _left(wrap=True)
        c_ket.border    = _thin_border()

        # Debit / Kredit
        mutasi = float(row["mutasi"]) if pd.notna(row["mutasi"]) else 0.0
        if row["kode"] == "K":          # uang masuk → kolom DEBIT (C)
            ws.cell(row=r, column=3, value=mutasi)
            ws.cell(row=r, column=4, value=None)
        else:                           # uang keluar → kolom KREDIT (D)
            ws.cell(row=r, column=3, value=None)
            ws.cell(row=r, column=4, value=mutasi)

        for col in [3, 4]:
            cell = ws.cell(row=r, column=col)
            cell.font           = _body_font()
            cell.fill           = _fill(bg)
            cell.alignment      = _center()
            cell.number_format  = NUM_FMT
            cell.border         = _thin_border()

        # Saldo
        saldo_val = float(row["saldo"]) if pd.notna(row["saldo"]) else None
        c_sal = ws.cell(row=r, column=5, value=saldo_val)
        c_sal.font          = _body_font()
        c_sal.fill          = _fill(bg)
        c_sal.alignment     = _center()
        c_sal.number_format = NUM_FMT
        c_sal.border        = _thin_border()

    # ── Lebar kolom ───────────────────────────────────────────────
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions["B"].width = 65
    ws.column_dimensions["C"].width = 17
    ws.column_dimensions["D"].width = 17
    ws.column_dimensions["E"].width = 17

    ws.row_dimensions[7].height = 18


# =========================
# BUILD SHEET JURNAL
# =========================

def _build_jurnal(ws, df: pd.DataFrame, meta: dict):
    """
    Format Jurnal double-entry:
    Setiap transaksi → 2 baris (debit + kredit).
    Transaksi KR (uang masuk) → font merah pada kedua baris.
    Kolom E = nomor urut jurnal.
    """

    # ── Header perusahaan ──────────────────────────────────────────
    ws["A1"] = meta.get("company", "PT ASAHI SUKSES INDUSTRI")
    ws["A2"] = meta.get("bank", "Bank BCA")
    ws["A3"] = f"No, Rek {meta.get('account_no', '')}"
    ws["A4"] = f"Tahun {meta.get('year', '')}"

    for r in range(1, 5):
        ws[f"A{r}"].font = Font(name="Arial", bold=(r == 1), size=10)

    # ── Header kolom (baris 6) ─────────────────────────────────────
    headers = ["TANGGAL", "KETERANGAN", "DEBIT", "KREDIT", "NO"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=6, column=col, value=h)
        cell.font      = _hdr_font()
        cell.fill      = _fill(COLOR_HEADER_BG)
        cell.alignment = _center()
        cell.border    = _thin_border()

    # ── Baris total (baris 7) ─────────────────────────────────────
    df_trx = df[~df["keterangan"].str.strip().str.lower().str.startswith("saldo awal")].copy()
    total_all = float(df_trx["mutasi"].sum())

    ws["C7"] = total_all * 2   # total debit = total kredit (double-entry)
    ws["D7"] = total_all * 2

    for col in [3, 4]:
        cell = ws.cell(row=7, column=col)
        cell.font           = Font(name="Arial", bold=True, size=10)
        cell.fill           = _fill(COLOR_TOTAL_BG)
        cell.alignment      = _center()
        cell.number_format  = NUM_FMT
        cell.border         = _thin_border()

    # ── Data double-entry (mulai baris 8) ─────────────────────────
    current_row = 8
    jurnal_no   = 1

    for _, row in df_trx.iterrows():
        tgl = row["tanggal"]
        if isinstance(tgl, str):
            tgl = datetime.strptime(tgl, "%Y-%m-%d").date()

        ket    = str(row["keterangan"]).strip()
        mutasi = float(row["mutasi"]) if pd.notna(row["mutasi"]) else 0.0
        is_kr  = (row["kode"] == "K")   # True = uang masuk → warna merah
        font   = _red_font() if is_kr else _body_font()

        for pass_num in range(2):       # pass 0 = debit, pass 1 = kredit
            r = current_row

            # Tanggal
            c_tgl = ws.cell(row=r, column=1, value=tgl)
            c_tgl.number_format = "DD/MM/YY"
            c_tgl.font          = font
            c_tgl.alignment     = _center()
            c_tgl.border        = _thin_border()

            # Keterangan
            c_ket = ws.cell(row=r, column=2, value=ket)
            c_ket.font          = font
            c_ket.alignment     = _left(wrap=True)
            c_ket.border        = _thin_border()

            # Debit / Kredit (double-entry)
            if pass_num == 0:
                ws.cell(row=r, column=3, value=mutasi)
                ws.cell(row=r, column=4, value=None)
            else:
                ws.cell(row=r, column=3, value=None)
                ws.cell(row=r, column=4, value=mutasi)

            for col in [3, 4]:
                cell = ws.cell(row=r, column=col)
                cell.font           = font
                cell.alignment      = _center()
                cell.number_format  = NUM_FMT
                cell.border         = _thin_border()

            # Nomor jurnal (kolom E)
            c_no = ws.cell(row=r, column=5, value=jurnal_no)
            c_no.font      = font
            c_no.alignment = _center()
            c_no.border    = _thin_border()

            current_row += 1

        jurnal_no += 1

    # ── Lebar kolom ───────────────────────────────────────────────
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions["B"].width = 65
    ws.column_dimensions["C"].width = 17
    ws.column_dimensions["D"].width = 17
    ws.column_dimensions["E"].width = 7

    ws.row_dimensions[7].height = 18


# =========================
# MAIN CONVERTER
# =========================

def convert_folder(input_dir: str, output_path: str, mode: str = "buku"):
    """
    Konversi semua PDF rekening koran BCA di input_dir ke Excel.

    Parameters
    ----------
    input_dir   : folder berisi file PDF
    output_path : path file Excel output
    mode        : "buku"   → sheet Buku Bank saja
                  "jurnal" → sheet Buku Bank + sheet Jurnal
    """

    dfs          = []
    repaired_files = []

    for f in sorted(os.listdir(input_dir)):
        if not f.lower().endswith(".pdf"):
            continue

        pdf_path = os.path.join(input_dir, f)
        repaired = repair_pdf(pdf_path)
        repaired_files.append(repaired)

        df = parse_bca_pdf(repaired)
        dfs.append(df)

    if not dfs:
        raise ValueError("Tidak ada PDF valid yang dapat diproses.")

    df_all = pd.concat(dfs, ignore_index=True)
    df_all = df_all.sort_values(by=["no_rekening", "tanggal", "sequence"]).reset_index(drop=True)

    # Ambil metadata dari data
    try:
        first_date = df_all["tanggal"].dropna().iloc[0]
        if isinstance(first_date, str):
            first_date = datetime.strptime(first_date, "%Y-%m-%d").date()
        year = str(first_date.year)
    except Exception:
        year = str(datetime.now().year)

    account_no = str(df_all["no_rekening"].iloc[0]) if "no_rekening" in df_all.columns else ""

    # Ambil nama perusahaan dari data PDF, fallback ke default
    company_name = ""
    if "company_name" in df_all.columns:
        names = df_all["company_name"].dropna()
        names = names[names.str.strip() != ""]
        if len(names) > 0:
            company_name = names.iloc[0].strip()
    if not company_name:
        company_name = "Nama Perusahaan"   # ← fallback kalau tidak terbaca

    meta = {
        "company"    : company_name,   # ← sekarang dinamis
        "bank"       : "Bank BCA",
        "account_no" : account_no,
        "year"       : year,
    }

    month_tag = _month_name(df_all)

    # ── Build workbook ────────────────────────────────────────────
    wb = Workbook()
    wb.properties.creator = "MAS-DIGITAL"      # ← ganti author jadi nama perusahaan
    #wb.properties.lastModifiedBy = company_name

    # Sheet 1 : Buku Bank
    ws_buku = wb.active
    ws_buku.title = f"Rekening Koran-{month_tag.upper()}"
    _build_buku_bank(ws_buku, df_all, meta)

    # Sheet 2 : Jurnal (opsional)
    if mode == "jurnal":
        ws_jurnal = wb.create_sheet(title=f"JURNAL-{month_tag.upper()}")
        _build_jurnal(ws_jurnal, df_all, meta)

    wb.save(output_path)

    #untuk urutan sheets agar menjadi berurutan sesuai nama bulan
    # ── Build workbook ────────────────────────────────────────────
    #wb = Workbook()
    #wb.properties.creator = "MAS-DIGITAL"      # ← ganti author jadi nama perusahaan
    #wb.properties.lastModifiedBy = company_name
    #wb.remove(wb.active)  # hapus sheet default kosong

    #for (year_num, month_num), df_group in sorted(
    #    df_all.groupby([df_all["tanggal"].apply(lambda x: x.year),
    #                    df_all["tanggal"].apply(lambda x: x.month)])
    #):
    #    month_tag = _month_name(df_group)
    #    ws_buku = wb.create_sheet(title=f"Rekening Koran-{month_tag.upper()}")
    #    _build_buku_bank(ws_buku, df_group, meta)

    #    if mode == "jurnal":
    #        ws_jurnal = wb.create_sheet(title=f"JURNAL-{month_tag.upper()}")
    #        _build_jurnal(ws_jurnal, df_group, meta)

    #wb.save(output_path)

    # ── Clean up repaired files ───────────────────────────────────
    for f in repaired_files:
        if os.path.exists(f) and "repaired_" in os.path.basename(f):
            try:
                os.remove(f)
            except OSError:
                pass

    return output_path