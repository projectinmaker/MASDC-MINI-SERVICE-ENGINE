# Project: Ubah Faktur Pajak PDF ke Excel
# File: converter.py
# Cleaned & production-ready version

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


def detect_price_format(text: str) -> bool:
    patterns = [
        r"Rp\s+\d{1,3}(?:\.\d{3})*\s+x\s+\d+",
        r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{3}\s+x\s+\d+",
        r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{2}\s+x\s+\d+,\d{2}",
        r"Rp\s+\d{1,3}(?:\.\d{3})*,\d{2}",
    ]
    return any(re.search(p, text) for p in patterns)


def detect_sequence_and_price_format(text: str) -> bool:
    return bool(re.search(r"\d{1,3}(?:\.\d{3})*,\d{2}", text))


def extract_integer_sequence(text: str):
    match = re.match(r"^\d+\s+(\d{6}).*", text)
    return match.group(1) if match else None


def convert_indonesian_date(date_string: str) -> datetime:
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


# ==============================
# Core Processing Logic
# ==============================


def process_pdf(pdf_file: str) -> pd.DataFrame:
    rows = []

    with pdfplumber.open(pdf_file) as pdf:
        pengusaha_nama = pengusaha_alamat = pengusaha_npwp = None
        pembeli_nama = pembeli_alamat = pembeli_npwp = None
        nomor_faktur = nomor_referensi = None
        tanggal_faktur = None
        jumlah_harga_jual = jumlah_potongan_harga = None
        jumlah_uang_muka = jumlah_dpp = jumlah_ppn = jumlah_ppnbm = None

        awal_data = False
        barjas_nama = kode_barjas = ""

        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                l = line.lower()

                if "kode" in l and "nomor" in l and "seri" in l:
                    nomor_faktur = line.split(":")[-1].strip()

                if "referensi:" in l and "(" in line:
                    nomor_referensi = line.split(":")[1].replace(")", "").strip()

                if "nama" in l and "pengusaha" in l and ":" in line:
                    pengusaha_nama = line.split(":")[-1].strip()

                if "npwp" in l and pengusaha_nama and not pengusaha_npwp:
                    pengusaha_npwp = line.split(":")[-1].strip()

                if "pembeli" in l and "nama" in l and ":" in line:
                    pembeli_nama = line.split(":")[-1].strip()

                if "npwp" in l and pembeli_nama and not pembeli_npwp:
                    pembeli_npwp = line.split(":")[-1].strip()

                if "harga jual" in l and "rp" in line:
                    jumlah_harga_jual = float(
                        line.split()[-1].replace("Rp ", "").replace(".", "").replace(",", ".")
                    )

                if "dasar pengenaan pajak" in l:
                    jumlah_dpp = float(
                        line.split()[-1].replace("Rp ", "").replace(".", "").replace(",", ".")
                    )

                if "jumlah ppn" in l:
                    jumlah_ppn = float(
                        line.split()[-1].replace("Rp ", "").replace(".", "").replace(",", ".")
                    )

                if "jumlah ppnbm" in l:
                    jumlah_ppnbm = float(
                        line.split()[-1].replace("Rp ", "").replace(".", "").replace(",", ".")
                    )

                if "ditandatangani secara elektronik" in l:
                    try:
                        tanggal_faktur = convert_indonesian_date(
                            " ".join(line.split(",")[-1].split()[:3])
                        )
                    except Exception:
                        pass

                if awal_data:
                    if detect_price_format(line) and "x" in line:
                        harga, qty = line.split("x")
                        harga = float(
                            harga.split()[-1].replace("Rp ", "").replace(".", "").replace(",", ".")
                        )
                        qty = float(qty.strip().split()[0].replace(".", "").replace(",", "."))

                        rows.append(
                            {
                                "tanggal_faktur": tanggal_faktur,
                                "nama_pengusaha": pengusaha_nama,
                                "npwp_pengusaha": pengusaha_npwp,
                                "nama_pembeli": pembeli_nama,
                                "npwp_pembeli": pembeli_npwp,
                                "kode_nomor_seri_fp": nomor_faktur,
                                "referensi_fp": nomor_referensi,
                                "kode": kode_barjas,
                                "nama": barjas_nama.strip(),
                                "jumlah": qty,
                                "harga_jual": harga * qty,
                                "dasar_pengenaan_pajak": jumlah_dpp,
                                "jumlah_ppn": jumlah_ppn,
                                "jumlah_ppnbm": jumlah_ppnbm,
                            }
                        )
                        barjas_nama = kode_barjas = ""

                    elif detect_sequence_and_price_format(line):
                        kode = extract_integer_sequence(line)
                        if kode:
                            kode_barjas = kode
                        else:
                            barjas_nama += " " + line

                if "muka/termin" in l or "(rp)" in l:
                    awal_data = True

    return pd.DataFrame(rows)


# ==============================
# Public API
# ==============================


def convert_folder(pdf_dir: str, output_excel: str):
    all_df = []

    for pdf_file in glob.glob(os.path.join(pdf_dir, "*.pdf")):
        try:
            df = process_pdf(pdf_file)
            if not df.empty:
                all_df.append(df)
        except Exception as e:
            print(f"Gagal memproses {pdf_file}: {e}")

    if not all_df:
        raise RuntimeError("Tidak ada PDF yang berhasil diproses")

    df_all = pd.concat(all_df, ignore_index=True)
    df_all.to_excel(output_excel, index=False)
    return output_excel


if __name__ == "__main__":
    convert_folder("pdf", "hasil_faktur.xlsx")
