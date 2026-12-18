# Project: Ubah Faktur Pajak PDF ke Excel / Jurnal Akuntansi
# File: konvpath2.py

import os
import re
import glob
import warnings
from datetime import datetime

import pdfplumber
import pandas as pd

warnings.filterwarnings("ignore")


# ==============================
# Utility Functions
# ==============================


def detect_price_format(text):
    pattern1 = r"Rp\s+\d{1,3}(?:\.\d{3})*\s+x\s+\d+"
    pattern2 = r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{3}\s+x\s+\d+"
    pattern3 = r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{2}\s+x\s+\d+,\d{2}"
    pattern4 = r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{2}"
    return any(re.search(p, text) for p in [pattern1, pattern2, pattern3, pattern4])


def detect_sequence_and_price_format(text):
    return bool(re.search(r"\d{1,3}(?:\.\d{3})*,\d{2}", text))


def extract_integer_sequence(text):
    match = re.match(r"^\d+\s+(\d{6}).*", text)
    return match.group(1) if match else None


def check_last_two_digits(input_string):
    if len(input_string) < 2:
        return False
    return input_string[-2:].isdigit()


def convert_indonesian_date(date_string):
    month_map = {
        "Januari": 1,
        "Februari": 2,
        "Maret": 3,
        "April": 4,
        "Mei": 5,
        "Juni": 6,
        "Juli": 7,
        "Agustus": 8,
        "September": 9,
        "Oktober": 10,
        "November": 11,
        "Desember": 12,
    }
    day, month_name, year = date_string.split()
    return datetime(int(year), month_map[month_name], int(day))


def date_to_excel_serial(dt):
    """Konversi datetime ke serial number Excel (basis 1900)."""
    if dt is None or dt == "":
        return ""
    from datetime import date, datetime
    epoch = date(1900, 1, 1)
    if isinstance(dt, datetime):
        dt = dt.date()
    delta = dt - epoch
    return delta.days + 2  # +2 karena Excel menganggap 1900 adalah leap year


# ==============================
# Journal Builder
# ==============================


def build_journal_rows(df_faktur):
    """
    Konversi DataFrame data faktur ke baris jurnal akuntansi.

    Struktur per faktur:
    - 1 baris DEBIT  : total harga jual (DPP + PPN) → kolom Db
    - N baris CREDIT : satu per item barang/jasa    → kolom Cr
    - 1 baris CREDIT : nilai PPN                    → kolom Cr
    """
    rows = []

    # Kelompokkan per nomor faktur
    for nomor_fp, group in df_faktur.groupby("kode_nomor_seri_fp", sort=False):
        first = group.iloc[0]

        tanggal_serial = date_to_excel_serial(first["tanggal_faktur"])
        nama_pembeli = first["nama_pembeli"] or ""
        jumlah_ppn = first["jumlah_ppn"] or 0
        # jumlah_harga_jual = first["jumlah_harga_jual"] or 0
        # jumlahkan total db dan cr
        jumlah_harga_jual = group["harga_jual"].sum() + (first["jumlah_ppn"] or 0)
        referensi = first["referensi_fp"] or nomor_fp

        no_invoice = f"FAKTUR : {referensi}"

        # ── Baris 1: DEBIT total ──────────────────────────────────────────
        rows.append(
            {
                "Posting": "Penjualan",
                "Tanggal": tanggal_serial,
                "No. Invoice": no_invoice,
                "Kode Akun": "",
                "D/C": "D",
                "Db": jumlah_harga_jual,
                "Cr": "",
                "": "",
                "Jurnal": "Piutang Usaha",
                "Customer / Supplier": nama_pembeli,
                " ": "",
                "Keterangan": "",
                "Uraian": "",
                "Harga": "",
                "Qty": "",
                "Masa Pajak": "",
                "No. Faktur Pajak": nomor_fp,
                "Bulan Ke": "",
                "tgl bupot": "",
                "no bupot": "",
                "NO AWB": "",
            }
        )

        # ── Baris per item: CREDIT ────────────────────────────────────────
        for _, item in group.iterrows():
            harga_per_unit = (
                item["harga_jual"] / item["jumlah"] if item["jumlah"] else item["harga_jual"]
            )
            qty = item["jumlah"]

            rows.append(
                {
                    "Posting": "Penjualan",
                    "Tanggal": tanggal_serial,
                    "No. Invoice": no_invoice,
                    "Kode Akun": "",
                    "D/C": "C",
                    "Db": "",
                    "Cr": item["harga_jual"],
                    "": "",
                    "Jurnal": "Penjualan",
                    "Customer / Supplier": nama_pembeli,
                    " ": "",
                    "Keterangan": "",
                    "Uraian": item["nama"],
                    "Harga": round(harga_per_unit),
                    "Qty": int(item["jumlah"]) if item["jumlah"] else "",
                    "Potongan Harga": item["potongan_harga"] if item["potongan_harga"] else "",
                    "Masa Pajak": "",
                    "No. Faktur Pajak": nomor_fp,
                    "Bulan Ke": "",
                    "tgl bupot": "",
                    "no bupot": "",
                    "NO AWB": "",
                }
            )

        # ── Baris PPN: CREDIT ─────────────────────────────────────────────
        if jumlah_ppn and jumlah_ppn > 0:
            rows.append(
                {
                    "Posting": "Penjualan",
                    "Tanggal": tanggal_serial,
                    "No. Invoice": no_invoice,
                    "Kode Akun": "",
                    "D/C": "C",
                    "Db": "",
                    "Cr": jumlah_ppn,
                    "": "",
                    "Jurnal": "PPN Penjualan",
                    "Customer / Supplier": nama_pembeli,
                    " ": "",
                    "Keterangan": "",
                    "Uraian": "",
                    "Harga": "",
                    "Qty": "",
                    "Masa Pajak": "",
                    "No. Faktur Pajak": nomor_fp,
                    "Bulan Ke": "",
                    "tgl bupot": "",
                    "no bupot": "",
                    "NO AWB": "",
                }
            )

    return pd.DataFrame(rows)

# Jurnal faktur keluaran
def write_journal_excel(df_journal, output_file, nama_pengusaha=""):
    """Tulis jurnal ke Excel dengan format header sesuai template."""
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    wb.properties.creator = "MAS-Digital"
    #wb.properties.lastModifiedBy = "MAS Digital Converter"
    ws = wb.active
    ws.title = "FAKTUR PENJUALAN"

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_font = Font(name="Arial", bold=True, size=10)
    normal_font = Font(name="Arial", size=10)

    # Baris 1-2: Nama perusahaan & judul
    ws.append([nama_pengusaha or ""])
    ws.append(["Jurnal Penjualan"])

    tahun = ""
    for val in df_journal["Tanggal"]:
        if isinstance(val, (int, float)) and val > 0:
            tahun = str(datetime(1900, 1, 1).year + int(val) // 365)
            break

    # Baris 3: Tahun + label kolom agregat
    total_db = (
        df_journal[df_journal["D/C"] == "D"]["Db"].apply(lambda x: float(x) if x != "" else 0).sum()
    )
    total_cr = (
        df_journal[df_journal["D/C"] == "C"]["Cr"].apply(lambda x: float(x) if x != "" else 0).sum()
    )

    # ini untuk penamaan nama kolom diatas header tinggal sesuaikan saja headernya lalu beri teks/komentarnya
    ws.append(
        [
            f"Tahun {tahun}",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
        ]
    )

    # baris row setelah tahun
    #ws.append([])

    # Baris total jadi masuk sebelum header
    ws.append(["", "", "", "", "", total_db, total_cr])

    # Baris 5: Header kolom
    col_headers = [
        "Posting",
        "Tanggal",
        "No. Invoice",
        "Kode Akun",
        "D/C",
        "Db",
        "Cr",
        "Jurnal",
        "Customer / Supplier",
        "Uraian",
        "Harga",
        "Qty",
        "Potongan Harga",
        "No. Faktur Pajak",
    ]
    ws.append(col_headers)

    # Baris 6: Baris total
    #ws.append(["", "", "", "", "", total_db, total_cr])

    # Format header kolom (baris 5)
    for col in range(1, len(col_headers) + 1):
        cell = ws.cell(row=5, column=col)
        cell.font = header_font
        cell.fill = PatternFill("solid", start_color="D9D9D9")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # Format baris total (baris 6)
    for col in [6, 7]:
        cell = ws.cell(row=4, column=col) # ganti row=6 jadi row=4
        cell.font = header_font
        cell.number_format = "#,##0"

    # Tulis data jurnal mulai baris 7
    col_keys = [
        "Posting",
        "Tanggal",
        "No. Invoice",
        "Kode Akun",
        "D/C",
        "Db",
        "Cr",
        "Jurnal",
        "Customer / Supplier",
        "Uraian",
        "Harga",
        "Qty",
        "Potongan Harga",
        "No. Faktur Pajak",
    ]

    for _, row in df_journal.iterrows():
        excel_row = []
        for key in col_keys:
            val = row.get(key, "")
            excel_row.append(val if val != "" else "")
        ws.append(excel_row)

        # Format kolom Tanggal sebagai tanggal
        row_num = ws.max_row
        date_cell = ws.cell(row=row_num, column=2)
        if isinstance(date_cell.value, (int, float)) and date_cell.value:
            date_cell.number_format = "DD/MM/YYYY"

        # Format angka Db/Cr/Harga
        for col_idx in [6, 7, 11, 13]:
            cell = ws.cell(row=row_num, column=col_idx)
            if cell.value not in ("", None):
                try:
                    cell.value = float(cell.value)
                    cell.number_format = "#,##0"
                except (ValueError, TypeError):
                    pass

        # Format font semua sel di baris ini
        for col_idx in range(1, len(col_keys) + 1):
            ws.cell(row=row_num, column=col_idx).font = normal_font

    # Lebar kolom
    col_widths = [12, 12, 30, 10, 5, 15, 15, 10, 25, 40, 15, 6, 15, 22]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

    wb.save(output_file)

# Jurnal Faktur Masukan
def build_journal_rows_masukan(df_faktur):
    rows = []

    for nomor_fp, group in df_faktur.groupby("kode_nomor_seri_fp", sort=False):
        first = group.iloc[0]

        tanggal_serial    = date_to_excel_serial(first["tanggal_faktur"])
        nama_supplier     = first["nama_pengusaha"] or ""
        jumlah_ppn        = first["jumlah_ppn"] or 0
        referensi         = first["referensi_fp"] or nomor_fp
        no_invoice        = referensi
        total_credit      = group["harga_jual"].sum() + jumlah_ppn

        # Baris DEBIT per item
        for _, item in group.iterrows():
            harga_per_unit = item["harga_jual"] / item["jumlah"] if item["jumlah"] else item["harga_jual"]
            rows.append({
                "Pos": "Pembelian", "Tanggal": tanggal_serial,
                "No. Invoice": no_invoice, "No. PO": "", "No. Bukti": "",
                "Kode Akun": "", "D/C": "D",
                "Db": item["harga_jual"], "Cr": "",
                "Jurnal": "Pembelian", "Nama Supplier/Customer": nama_supplier,
                "Keterangan": item["nama"],
                "Harga Satuan": round(harga_per_unit),
                "Qty": int(item["jumlah"]) if item["jumlah"] else "",
                "Potongan Harga": item["potongan_harga"] if item["potongan_harga"] else "",
                "Satuan": "",
                "No. Faktur Pajak": nomor_fp,
            })

        # Baris DEBIT PPN
        if jumlah_ppn and jumlah_ppn > 0:
            rows.append({
                "Pos": "Pembelian", "Tanggal": tanggal_serial,
                "No. Invoice": no_invoice, "No. PO": "", "No. Bukti": "",
                "Kode Akun": "", "D/C": "D",
                "Db": jumlah_ppn, "Cr": "",
                "Jurnal": "PPN Pembelian", "Nama Supplier/Customer": nama_supplier,
                "Keterangan": "", "Harga Satuan": "", "Qty": "",
                "Potongan Harga": "", "Satuan": "",
                "No. Faktur Pajak": nomor_fp,
            })

        # Baris CREDIT total
        rows.append({
            "Pos": "Pembelian", "Tanggal": tanggal_serial,
            "No. Invoice": no_invoice, "No. PO": "", "No. Bukti": "",
            "Kode Akun": "", "D/C": "C",
            "Db": "", "Cr": total_credit,
            "Jurnal": "Utang Usaha", "Nama Supplier/Customer": nama_supplier,
            "Keterangan": "", "Harga Satuan": "", "Qty": "",
            "Potongan Harga": "", "Satuan": "",
            "No. Faktur Pajak": nomor_fp,
        })

    return pd.DataFrame(rows)


def write_journal_excel_masukan(df_journal, output_file, nama_pembeli=""):
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb  = Workbook()
    ws  = wb.active
    ws.title = "FAKTUR PEMBELIAN"

    thin   = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(name="Arial", bold=True, size=10)
    normal_font = Font(name="Arial", size=10)

    # Baris 1-2: nama perusahaan & judul
    ws.append([nama_pembeli or ""])
    ws.append(["Jurnal Pembelian"])

    # Tahun
    tahun = ""
    for val in df_journal["Tanggal"]:
        if isinstance(val, (int, float)) and val > 0:
            tahun = str(datetime(1900, 1, 1).year + int(val) // 365)
            break

    # Total
    total_db = df_journal[df_journal["D/C"] == "D"]["Db"].apply(
    lambda x: float(x) if x not in ("", None) else 0).sum()
    total_cr = df_journal[df_journal["D/C"] == "C"]["Cr"].apply(
    lambda x: float(x) if x not in ("", None) else 0).sum()

    # Baris 3: label SPT — "DATA TIDAK ADA DI SPT" di atas kolom K (Nama Supplier), "baru ditambahkan" di atas Q
    ws.append([f"Tahun {tahun}", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""])
    # Baris 4: "DATA SESUAI DI SPT" di atas kolom Q
    #ws.append(["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""])

    # Baris/rows 4: total
    ws.append(["", "", "", "", "", "", "", total_db, total_cr])

    # Baris 5: header kolom
    col_headers = [
        "Pos", "Tanggal", "No. Invoice", "No. PO", "No. Bukti", "Kode Akun", "D/C",
        "Db", "Cr", "Jurnal", "Nama Supplier/Customer",
        "Keterangan", "Harga Satuan", "Qty", "Potongan Harga", "Satuan", "No. Faktur Pajak"
    ]
    ws.append(col_headers)

    # Baris 6: total
    #ws.append(["", "", "", "", "", "", "", total_db, total_cr])

    # Format header baris 5
    for col in range(1, len(col_headers) + 1):
        cell = ws.cell(row=5, column=col)
        cell.font = header_font
        cell.fill = PatternFill("solid", start_color="D9D9D9")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    # Format total baris 6
    for col in [8, 9]:
        cell = ws.cell(row=4, column=col) # ganti row=6 jadi row=4
        cell.font = header_font
        cell.number_format = '#,##0'

    col_keys = [
        "Pos", "Tanggal", "No. Invoice", "No. PO", "No. Bukti", "Kode Akun", "D/C",
        "Db", "Cr", "Jurnal", "Nama Supplier/Customer",
        "Keterangan", "Harga Satuan", "Qty", "Potongan Harga", "Satuan", "No. Faktur Pajak"
    ]

    for _, row in df_journal.iterrows():
        ws.append([row.get(k, "") for k in col_keys])
        r = ws.max_row

        # Format tanggal
        date_cell = ws.cell(row=r, column=2)
        if isinstance(date_cell.value, (int, float)) and date_cell.value:
            date_cell.number_format = "DD/MM/YYYY"

        # Format angka: Debet, Credit, Harga Satuan, Potongan Harga
        for c in [8, 9, 13, 15]:
            cell = ws.cell(row=r, column=c)
            if cell.value not in ("", None):
                try:
                    cell.value = float(cell.value)
                    cell.number_format = '#,##0'
                except (ValueError, TypeError):
                    pass

        for c in range(1, len(col_keys) + 1):
            ws.cell(row=r, column=c).font = normal_font

    # Lebar kolom
    col_widths = [12, 12, 30, 12, 12, 10, 5, 15, 15, 10, 30, 40, 15, 6, 15, 10, 22]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(output_file)


# ==============================
# Core Processing Logic (unchanged)
# ==============================


def convert_folder(input_folder, output_file, mode="faktur"):
    """
    Konversi semua PDF di input_folder ke Excel.

    mode:
        "faktur"  → output data faktur pajak mentah (behaviour lama)
        "jurnal"  → output jurnal akuntansi (Debit/Credit per faktur)
    """
    pdf_list = glob.glob(os.path.join(input_folder, "*.pdf"))

    if not pdf_list:
        raise Exception("Tidak ada file PDF di folder input")

    ls_df = []

    for pdf_file in pdf_list:
        try:
            ls = []

            with pdfplumber.open(pdf_file) as pdf:
                awal_data = False
                awal_pengusaha = False
                awal_pembeli = False
                awal_pengusaha_alamat = False
                awal_pembeli_alamat = False
                awal_kota = False

                pengusaha_nama = None
                pengusaha_alamat = None
                pengusaha_npwp = None
                pembeli_nama = None
                pembeli_alamat = None
                pembeli_npwp = None
                jumlah_harga_jual = None
                jumlah_potongan_harga = None
                jumlah_uang_muka = None
                jumlah_dpp = None
                jumlah_ppn = None
                jumlah_ppnbm = None

                awal_barjas = False
                kode_barjas = ""
                barjas_nama = ""
                potongan_harga = ""
                ppnbm = ""
                nomor_faktur = ""
                nomor_referensi = ""
                ls_kota = ""
                kota_tanggal = ""
                tanggal_faktur = ""

                is_coretax = False
                first_line = False

                first_page = pdf.pages[0]
                fp_lines = first_page.extract_text().split("\n")
                for line in fp_lines:
                    if first_line:
                        if "nama" in line.lower() and ":" in line:
                            is_coretax = True
                            first_line = False
                            break
                        if "kode" in line.lower() and "nomor" in line.lower():
                            first_line = False
                            break
                    if "faktur pajak" in line.lower().strip():
                        first_line = True

                # Get PPN, PPnBM, Harga Jual, DPP
                for page in pdf.pages:
                    text = page.extract_text()
                    lines = text.split("\n")
                    for line in lines:
                        if is_coretax:
                            if (
                                "harga jual" in line.lower()
                                and "/" in line
                                and "penggantian" in line.lower()
                                and "uang" in line.lower()
                            ):
                                jumlah_harga_jual = float(
                                    line.strip()
                                    .split()[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )
                        else:
                            if (
                                "harga jual" in line.lower()
                                and "/" in line
                                and "penggantian" in line.lower()
                                and "uang" not in line.lower()
                            ):
                                jumlah_harga_jual = float(
                                    line.strip()
                                    .split()[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )

                        if "dikurangi potongan harga" in line.lower():
                            jumlah_potongan_harga = float(
                                line.strip()
                                .split()[-1]
                                .replace("Rp ", "")
                                .replace(".", "")
                                .replace(",", ".")
                                .strip()
                            )

                        if "dikurangi uang muka" in line.lower():
                            if line.strip()[-2:].isdigit():
                                jumlah_uang_muka = float(
                                    line.strip()
                                    .split()[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )
                            else:
                                jumlah_uang_muka = float(0)

                        if "dasar pengenaan pajak" in line.lower():
                            jumlah_dpp = float(
                                line.strip()
                                .split()[-1]
                                .replace("Rp ", "")
                                .replace(".", "")
                                .replace(",", ".")
                                .strip()
                            )

                        if "total ppnbm" in line.lower() or "jumlah ppnbm" in line.lower():
                            jumlah_ppnbm = float(
                                line.strip()
                                .split()[-1]
                                .replace("Rp ", "")
                                .replace(".", "")
                                .replace(",", ".")
                                .strip()
                            )
                        elif "total ppn" in line.lower() or "jumlah ppn" in line.lower():
                            jumlah_ppn = float(
                                line.strip()
                                .split()[-1]
                                .replace("Rp ", "")
                                .replace(".", "")
                                .replace(",", ".")
                                .strip()
                            )

                # Main parsing loop
                for page in pdf.pages:
                    text = page.extract_text()
                    lines = text.split("\n")
                    for line in lines:
                        if (
                            "kode" in line.lower()
                            and "nomor" in line.lower()
                            and "seri" in line.lower()
                        ):
                            nomor_faktur = line.split(":")[-1].strip()

                        if "referensi:" in line.lower() and "(" in line and ")" in line:
                            nomor_referensi = line.split(":", 1)[1].replace(")", "").strip()

                        if awal_pengusaha:
                            if "nama" in line.lower() and ":" in line:
                                pengusaha_nama = line.split(":")[-1].strip()
                            if (
                                awal_pengusaha_alamat
                                and "npwp" not in line.lower()
                                and ":" not in line
                            ):
                                pengusaha_alamat = pengusaha_alamat + " " + line.strip()
                            if "alamat" in line.lower() and ":" in line:
                                pengusaha_alamat = line.strip().replace("Alamat :", "").strip()
                                awal_pengusaha_alamat = True
                            if "npwp" in line.lower() and ":" in line:
                                pengusaha_npwp = line.split(":")[-1].strip()
                                awal_pengusaha = False
                                awal_pengusaha_alamat = False

                        if "pengusaha" in line.lower():
                            awal_pengusaha = True

                        if awal_pembeli:
                            if "nama" in line.lower() and ":" in line:
                                pembeli_nama = line.split(":")[-1].strip()
                            if (
                                awal_pembeli_alamat
                                and "npwp" not in line.lower()
                                and ":" not in line
                            ):
                                pembeli_alamat = pembeli_alamat + " " + line.strip()
                            if "alamat" in line.lower() and ":" in line:
                                pembeli_alamat = line.strip().replace("Alamat :", "").strip()
                                awal_pembeli_alamat = True
                            if "npwp" in line.lower() and ":" in line:
                                pembeli_npwp = line.split(":")[-1].strip()
                                awal_pembeli = False
                                awal_pembeli_alamat = False

                        if "pembeli barang kena" in line.lower():
                            awal_pengusaha = False
                            awal_pembeli = True

                        if "faktur pajak" in line.lower():
                            awal_data = False

                        if (
                            "harga jual" in line.lower()
                            and "/" in line
                            and "penggantian" in line.lower()
                        ):
                            awal_data = False

                        if "ditandatangani secara elektronik" in line.lower():
                            awal_kota = False
                            ls_kota = kota_tanggal.strip().split(",")
                            tanggal_faktur = convert_indonesian_date(
                                " ".join(ls_kota[-1].split()[:3]).strip()
                            ).date() #menghilangkan jam setelah tanggal

                        if awal_kota:
                            kota_tanggal = kota_tanggal.strip() + " " + line.strip()

                        if (
                            ("tanda" in line.lower())
                            and ("tangan" in line.lower())
                            and ("basah" in line.lower())
                        ):
                            awal_kota = True

                        # Data barang/jasa
                        if awal_data:
                            if detect_price_format(line.strip()) and ("x" in line.lower().strip()):
                                harga_jumlah = line.strip().split("x")
                                harga = float(
                                    harga_jumlah[0]
                                    .strip()
                                    .split()[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )
                                jumlah = float(
                                    harga_jumlah[-1]
                                    .strip()
                                    .split()[0]
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )

                                if not is_coretax:
                                    barjas_nama = (
                                        barjas_nama.strip()[4:]
                                        if barjas_nama.strip().startswith("(Rp)")
                                        else barjas_nama
                                    )
                                    ls.append(
                                        {
                                            "kode": kode_barjas.strip(),
                                            "nama": barjas_nama.strip(),
                                            "harga": harga,
                                            "jumlah": jumlah,
                                            "harga_jual": harga * jumlah,
                                            "potongan_harga": 0,
                                            "ppnbm": 0,
                                            "nama_pengusaha": pengusaha_nama,
                                            "alamat_pengusaha": pengusaha_alamat,
                                            "npwp_pengusaha": pengusaha_npwp,
                                            "nama_pembeli": pembeli_nama,
                                            "alamat_pembeli": pembeli_alamat,
                                            "npwp_pembeli": pembeli_npwp,
                                            "kode_nomor_seri_fp": nomor_faktur,
                                            "referensi_fp": nomor_referensi,
                                            "jumlah_harga_jual": jumlah_harga_jual,
                                            "jumlah_potongan_harga": jumlah_potongan_harga,
                                            "jumlah_uang_muka": jumlah_uang_muka,
                                            "dasar_pengenaan_pajak": jumlah_dpp,
                                            "jumlah_ppn": jumlah_ppn,
                                            "jumlah_ppnbm": jumlah_ppnbm,
                                        }
                                    )
                                    kode_barjas = ""
                                    barjas_nama = ""
                                    potongan_harga = ""
                                    ppnbm = ""

                            elif (
                                "potongan" in line.lower()
                                and "harga" in line.lower()
                                and "=" in line
                            ):
                                potongan_harga = (
                                    line.split("=")[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )

                            elif "ppnbm" in line.lower() and "=" in line:
                                ppnbm = (
                                    line.split("=")[-1]
                                    .replace("Rp ", "")
                                    .replace(".", "")
                                    .replace(",", ".")
                                    .strip()
                                )
                                potongan_harga = float(potongan_harga)
                                ppnbm = float(ppnbm)

                                ls.append(
                                    {
                                        "kode": kode_barjas.strip(),
                                        "nama": barjas_nama.replace(" 000000", "").strip(),
                                        "harga": harga,
                                        "jumlah": jumlah,
                                        "harga_jual": harga * jumlah,
                                        "potongan_harga": potongan_harga,
                                        "ppnbm": ppnbm,
                                        "nama_pengusaha": pengusaha_nama,
                                        "alamat_pengusaha": pengusaha_alamat,
                                        "npwp_pengusaha": pengusaha_npwp,
                                        "nama_pembeli": pembeli_nama,
                                        "alamat_pembeli": pembeli_alamat,
                                        "npwp_pembeli": pembeli_npwp,
                                        "kode_nomor_seri_fp": nomor_faktur,
                                        "referensi_fp": nomor_referensi,
                                        "jumlah_harga_jual": jumlah_harga_jual,
                                        "jumlah_potongan_harga": jumlah_potongan_harga,
                                        "jumlah_uang_muka": jumlah_uang_muka,
                                        "dasar_pengenaan_pajak": jumlah_dpp,
                                        "jumlah_ppn": jumlah_ppn,
                                        "jumlah_ppnbm": jumlah_ppnbm,
                                    }
                                )
                                kode_barjas = ""
                                barjas_nama = ""
                                potongan_harga = ""
                                ppnbm = ""

                            elif detect_sequence_and_price_format(line.strip()):
                                desired_text = line.strip().split()
                                if len(desired_text) >= 3:
                                    get_kode = extract_integer_sequence(
                                        " ".join(desired_text).strip()
                                    )
                                    if get_kode is None:
                                        barjas_nama = (
                                            barjas_nama + " " + " ".join(desired_text[1:-1]).strip()
                                        )
                                    else:
                                        kode_barjas = get_kode
                            else:
                                barjas_nama = barjas_nama + " " + line.strip()

                        if "muka/termin" in line.lower():
                            awal_data = True
                            awal_barjas = True
                        elif "jasa" in line.lower() and "(rp)" in line.lower():
                            awal_data = True
                            awal_barjas = True

                df = pd.DataFrame(ls)

            df["referensi_fp"] = nomor_referensi
            df["tanggal_faktur"] = tanggal_faktur
            ls_df.append(df)

        except Exception as e:
            print(f"Error processing {pdf_file}: {e}")

    if not ls_df:
        raise Exception("PDF ditemukan tapi tidak ada data valid")

    df_all = pd.concat(ls_df, ignore_index=True)
    df_all = df_all.sort_values(by=["nama_pengusaha", "nama_pembeli"])

    # ── Mode: Data Faktur (behaviour lama) ────────────────────────────────
    if mode == "faktur":
        df_clean = df_all[
            [
                "tanggal_faktur",
                "nama_pengusaha",
                "npwp_pengusaha",
                "alamat_pengusaha",
                "nama_pembeli",
                "npwp_pembeli",
                "alamat_pembeli",
                "kode_nomor_seri_fp",
                "referensi_fp",
                "kode",
                "nama",
                "jumlah",
                "potongan_harga",
                "harga_jual",
                "jumlah_uang_muka",
                "dasar_pengenaan_pajak",
                "jumlah_ppn",
                "jumlah_ppnbm",
            ]
        ].copy()

        df_clean["keterangan_kesalahan"] = ""
        df_clean.loc[
            df_clean.duplicated(
                subset=["kode_nomor_seri_fp", "nama", "jumlah", "harga_jual"], keep=False
            ),
            "keterangan_kesalahan",
        ] = "double upload file yang sama"

        df_clean.to_excel(output_file, index=False)

    # ── Mode: Jurnal Faktur Keluaran ────────────────────────────────────────────
    elif mode == "jurnal_keluaran":
        nama_pengusaha = df_all["nama_pengusaha"].iloc[0] if not df_all.empty else ""
        df_journal = build_journal_rows(df_all)
        write_journal_excel(df_journal, output_file, nama_pengusaha=nama_pengusaha)

    # ── Mode: Jurnal Faktur Masukan ────────────────────────────────────────────
    elif mode == "jurnal_masukan":
        nama_pembeli = df_all["nama_pembeli"].iloc[0] if not df_all.empty else ""
        df_journal = build_journal_rows_masukan(df_all)
        write_journal_excel_masukan(df_journal, output_file, nama_pembeli=nama_pembeli)

    else:
        raise ValueError(f"Mode tidak dikenal: {mode}. Gunakan 'faktur', 'jurnal_keluaran', atau 'jurnal_masukan'.")


if __name__ == "__main__":
    convert_folder("pdf", "hasil_faktur.xlsx", mode="faktur")
