import pdfplumber
import pandas as pd
import re
from datetime import datetime

from money_utils import (
    has_two_monetary_amounts,
    has_monetary_amount_followed_by_db,
    get_first_monetary_amount,
    get_last_monetary_amount,
)


def parse_bca_pdf(pdf_path):
    """
    Parse satu PDF rekening koran BCA
    OUTPUT FORMAT TIDAK DIUBAH
    """

    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        awal_data = False
        trx_year = ""
        account_num = ""
        company_name = ""

        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            lines = text.split("\n")

            trx_date = None
            trx_desc = None
            trx_amount = None
            trx_balance = None
            trx_code = "K"

            for line in lines:

                # =========================
                # HEADER & METADATA
                # =========================
                lower_line = line.lower()

                if "no. rekening" in lower_line:
                    account_num = line.split()[-1].strip()
                    # Nama perusahaan selalu di kiri "NO. REKENING" pada baris yang sama
                    # Contoh: "ASAHI SUKSES INDUSTRI PT NO. REKENING : 8731657777"
                    if not company_name and not awal_data:
                        candidate = re.split(r'\s{2,}|\s+NO\.\s+REKENING', line, flags=re.IGNORECASE)[0].strip()
                        if len(candidate) >= 2:
                            company_name = candidate

                # penyebab time data '09/01/2' does not match format '%d/%m/%Y'
                # if "periode" in lower_line:
                #    trx_year = line.split()[-1][-4:]
                # diganti menjadi dibawah ini bugnya kata Periode di keterangan
                periode_match = re.search(r"^\s*periode\s*:\s*.*?(\d{4})\s*$", line, re.IGNORECASE)
                if periode_match:
                    trx_year = periode_match.group(1)

                # =========================
                # START DATA TABLE
                # =========================
                if "tanggal" in lower_line and "keterangan" in lower_line:
                    awal_data = True
                    continue

                if not awal_data:
                    continue

                # =========================
                # TRANSAKSI BARU
                # =========================
                match = re.search(
                    r"^(\d{2}/\d{2})\s+(.+?)\s+(-?\d{1,3}(?:,\d{3})*\.\d{2})",
                    line,
                )

                if match:
                    # simpan transaksi sebelumnya
                    if trx_date is not None:
                        rows.append(
                            {
                                "tanggal": trx_date,
                                "keterangan": trx_desc,
                                "kode": trx_code,
                                "mutasi": trx_amount,
                                "saldo": trx_balance,
                                "saldo_teks": trx_balance,
                                "no_rekening": account_num,
                                "company_name": company_name,
                            }
                        )

                    # reset transaksi
                    trx_date = datetime.strptime(match.group(1) + "/" + trx_year, "%d/%m/%Y").date()

                    trx_desc = match.group(2)
                    trx_amount = get_first_monetary_amount(line)
                    trx_balance = None
                    trx_code = "D" if has_monetary_amount_followed_by_db(line) else "K"

                    # =========================
                    # KHUSUS SALDO AWAL (LOCK)
                    # =========================
                    if "saldo awal" in lower_line:
                        trx_balance = trx_amount  # saldo tampil
                        trx_amount = 0.0  # mutasi = 0
                        trx_code = "K"
                    else:
                        # =========================
                        # TRANSAKSI NORMAL
                        # =========================
                        if has_two_monetary_amounts(line):
                            trx_balance = get_last_monetary_amount(line)

                #else:
                    # =========================
                    # LANJUTAN KETERANGAN
                    # =========================
                    #if trx_desc:
                    #    trx_desc += " " + line.strip()

                else:
                    # =========================
                    # LANJUTAN KETERANGAN
                    # =========================
                    if trx_desc:
                        # Skip baris summary rekening
                        skip_keywords = ["saldo awal", "mutasi cr", "mutasi db", "saldo akhir", "bersambung"]
                        if not any(kw in line.lower() for kw in skip_keywords):
                            trx_desc += " " + line.strip()

            # simpan transaksi terakhir di halaman
            if trx_date is not None:
                rows.append(
                    {
                        "tanggal": trx_date,
                        "keterangan": trx_desc,
                        "kode": trx_code,
                        "mutasi": trx_amount,
                        "saldo": trx_balance,
                        "saldo_teks": trx_balance,
                        "no_rekening": account_num,
                        "company_name": company_name,
                    }
                )

    df = pd.DataFrame(rows)

    # =========================
    # POST PROCESSING (AMAN)
    # =========================
    df["mutasi"] = df["mutasi"].astype(str).str.replace(",", "", regex=False).astype(float)

    # saldo boleh kosong
    df["saldo"] = (
        df["saldo"]
        .astype(str)
        .str.replace(",", "", regex=False)
        .replace({"None": None, "nan": None})
    )
    df["saldo"] = pd.to_numeric(df["saldo"], errors="coerce")

    df["sequence"] = range(1, len(df) + 1)

    # =========================
    # HITUNG ULANG SALDO (SMART)
    # =========================
    for i in range(len(df)):
        # baris pertama
        if i == 0:
            if pd.isna(df.loc[i, "saldo"]):
                df.loc[i, "saldo"] = 0
            continue

        # jika saldo tersedia di PDF → jadikan patokan
        if pd.notna(df.loc[i, "saldo"]):
            continue

        prev_saldo = df.loc[i - 1, "saldo"]

        if df.loc[i, "kode"] == "K":
            df.loc[i, "saldo"] = prev_saldo + df.loc[i, "mutasi"]
        else:
            df.loc[i, "saldo"] = prev_saldo - df.loc[i, "mutasi"]

    return df