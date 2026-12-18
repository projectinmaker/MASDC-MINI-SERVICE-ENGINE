import pdfplumber
import pandas as pd
import re
from datetime import datetime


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


def parse_float(value):
    return float(value.replace(".", "").replace(",", "."))


def extract_kode_objek(line):
    return re.search(r"^(\d{2}-\d{3}-\d{2})\s+.*", line.strip())


def build_jurnal_rows(row):
    """
    Dari satu baris data bukpot, hasilkan baris-baris jurnal akuntansi.

    Logika jurnal PPh Unifikasi (dari sisi WP yang dipotong):
    ─────────────────────────────────────────────────────────
    PPh 23 (Tidak Final):
        D  Piutang PPh 23          = PPh
        K  Hutang PPh 23           = PPh   ← sisi pemotong (untuk rekap)

    Untuk keperluan rekap jurnal masukan (dari sisi penerima):
        Kolom yang diisi mengikuti template:
        NO | NAMA LAWAN TRANSAKSI | NPWP | Masa | Status | KOP | DPP |
        Jenis Dok. Referensi | Nomor Dok. Referensi | No Bukpot |
        Tanggal Dok. Referensi | Tanggal Pemotongan | PPh 23
    """
    # Konversi tanggal ke serial Excel (angka) — pandas menggunakan date object
    # yang sudah kompatibel saat ditulis ke Excel
    tanggal_dok = row.get("tanggal_dokumen")
    tanggal_pot = row.get("tanggal")

    return {
        # ── Kolom Jurnal ──────────────────────────────────────────────
        "NO": None,  # diisi otomatis saat ekspor
        "NAMA LAWAN TRANSAKSI": row.get("nama_wp_pemotong"),  # dipotong buat keluaran
        "NPWP": row.get("npwp_wp_pemotong"),
        "Masa": row.get("masa_pajak"),
        "Status": row.get("status_bukti"),
        "KOP": row.get("kode_obyek_pajak"),
        "DPP": row.get("dpp"),
        "Jenis Dok. Referensi": row.get("jenis_dokumen"),
        "Nomor Dok. Referensi": row.get("nomor_dokumen"),
        "No Bukpot": row.get("nomor_bupot"),
        "Tanggal Dok. Referensi": tanggal_dok,
        "Tanggal Pemotongan": tanggal_pot,
        "PPh 23": row.get("pph"),
        "Objek Pajak": row.get("obyek_pajak"),
        "Jenis PPh": row.get("jenis_pph"),
    }


def process_bupot_pdf(pdf_path, include_jurnal=False):

    ls = []

    with pdfplumber.open(pdf_path) as pdf:

        # ================= INIT VARIABLES =================

        flags = {
            "awal_nomor": False,
            "awal_wp_dipotong": False,
            "awal_pemotongan": False,
            "awal_data": False,
            "awal_wp_pemotong": False,
        }

        nomor_bupot = masa_pajak = status_bukti = sifat_pemotongan = ""
        npwp_wp_dipotong = nama_wp_dipotong = nomor_wp_dipotong = ""
        npwp_wp_pemotong = nama_wp_pemotong = nomor_wp_pemotong = ""
        tanggal = nama_penandatangan = ""
        jenis_fasilitas = jenis_pph = ""
        jenis_dokumen = tanggal_dokumen = nomor_dokumen = ""
        jumlah_b = 0

        first_page = pdf.pages[0]
        fp_lines = first_page.extract_text().split("\n")

        for line in fp_lines:
            low = line.lower()

            if "pasal 21" in low and "final" in low:
                jenis_pph = "Pasal 21"

            if "identitas wajib pajak" in low:
                flags["awal_nomor"] = False

            if flags["awal_nomor"] and "pemungutan" not in low:
                parts = line.split()
                nomor_bupot = parts[0]
                masa_pajak = parts[1]
                status_bukti = parts[-1]
                sifat_pemotongan = " ".join(parts[2:-1])
                flags["awal_nomor"] = False

            if all(x in low for x in ["nomor", "sifat pemotongan", "status bukti"]):
                flags["awal_nomor"] = True

            if "identitas" in low and "penerima penghasilan" in low:
                flags["awal_wp_dipotong"] = True

            if "b. pemotongan dan" in low or "b. penghasilan yang" in low:
                flags["awal_wp_dipotong"] = False

            if flags["awal_wp_dipotong"]:
                if "a.1" in low and "npwp" in low:
                    npwp_wp_dipotong = line.split(":")[-1].strip()
                if "a.2" in low and "nama" in low:
                    nama_wp_dipotong = line.split(":")[-1].strip()
                if "a.3" in low and ":" in line:
                    nomor_wp_dipotong = line.split(":")[-1].strip()

        trx_kode_op = trx_desc = trx_bruto = None
        trx_dpp = trx_tarif = trx_pph = None

        for page in pdf.pages:

            lines = page.extract_text().split("\n")

            for line in lines:
                low = line.lower()

                if "b." in low and ("pemotongan dan" in low or "penghasilan yang" in low):
                    flags["awal_pemotongan"] = True

                if "c. identitas pemotong" in low and "pph" in low:
                    flags["awal_pemotongan"] = False

                if flags["awal_pemotongan"]:

                    if "jenis fasilitas" in low:
                        jenis_fasilitas = line.split(":")[-1].strip()

                    if "jenis pph" in low:
                        jenis_pph = line.split(":")[-1].strip()

                    if "nomor dokumen" in low:
                        nomor_dokumen = line.split(":")[-1].strip()

                    if "jenis dokumen" in low:
                        jenis_dokumen = line.split(":")[1].split("Tanggal")[0].strip()
                        tanggal_dokumen = line.split(":")[-1].strip()
                        flags["awal_data"] = False

                    if "b.3" in low and "b.4" in low:
                        flags["awal_data"] = True
                        jumlah_b = low.count("b.")

                    if flags["awal_data"]:

                        match = extract_kode_objek(line)

                        if match:
                            if trx_kode_op:
                                ls.append(
                                    {
                                        "kode_obyek_pajak": trx_kode_op,
                                        "obyek_pajak": trx_desc,
                                        "penghasilan_bruto": trx_bruto,
                                        "dpp": trx_dpp,
                                        "tarif": trx_tarif,
                                        "pph": trx_pph,
                                    }
                                )

                            trx_kode_op = match.group(1)
                            parts = line.split()

                            trx_dpp = parse_float(parts[-3])
                            trx_tarif = parse_float(parts[-2])
                            trx_pph = parse_float(parts[-1])
                            trx_desc = " ".join(parts[1:-3])

                            if jumlah_b == 6:
                                trx_bruto = parse_float(parts[-4])
                                trx_desc = " ".join(parts[1:-4])
                            else:
                                trx_bruto = None

                        elif trx_kode_op:
                            trx_desc += " " + line.strip()

                if "c." in low and "identitas pemotong" in low and "pph" in low:
                    flags["awal_wp_pemotong"] = True

                if "c." in low and "pernyataan" in low:
                    flags["awal_wp_pemotong"] = False

                if flags["awal_wp_pemotong"]:
                    if "c.1" in low:
                        npwp_wp_pemotong = line.split(":")[-1].strip()
                    if "c.2" in low:
                        nomor_wp_pemotong = line.split(":")[-1].strip()
                    if "c.3" in low:
                        nama_wp_pemotong = line.split(":")[-1].strip()
                    if "c.4" in low:
                        tanggal = line.split(":")[-1].strip()
                    if "c.5" in low:
                        nama_penandatangan = line.split(":")[-1].strip()

        if trx_kode_op:
            ls.append(
                {
                    "kode_obyek_pajak": trx_kode_op,
                    "obyek_pajak": trx_desc,
                    "penghasilan_bruto": trx_bruto,
                    "dpp": trx_dpp,
                    "tarif": trx_tarif,
                    "pph": trx_pph,
                }
            )

    if not ls:
        return pd.DataFrame(), pd.DataFrame()

    df = pd.DataFrame(ls)

    df["nomor_bupot"] = nomor_bupot
    df["masa_pajak"] = masa_pajak
    df["status_bukti"] = status_bukti
    df["sifat_pemotongan"] = sifat_pemotongan
    df["npwp_wp_dipotong"] = npwp_wp_dipotong
    df["nama_wp_dipotong"] = nama_wp_dipotong
    df["nomor_wp_dipotong"] = nomor_wp_dipotong
    df["npwp_wp_pemotong"] = npwp_wp_pemotong
    df["nomor_wp_pemotong"] = nomor_wp_pemotong
    df["nama_wp_pemotong"] = nama_wp_pemotong
    df["tanggal"] = convert_indonesian_date(tanggal)
    df["nama_penandatangan"] = nama_penandatangan
    df["jenis_fasilitas"] = jenis_fasilitas
    df["jenis_pph"] = jenis_pph
    df["jenis_dokumen"] = jenis_dokumen
    df["tanggal_dokumen"] = convert_indonesian_date(tanggal_dokumen)
    df["nomor_dokumen"] = nomor_dokumen

    # ── Bangun DataFrame Jurnal (opsional) ──────────────────────────────
    df_jurnal = pd.DataFrame()
    if include_jurnal:
        jurnal_rows = []
        for i, row in df.iterrows():
            jurnal_rows.append(build_jurnal_rows(row.to_dict()))

        df_jurnal = pd.DataFrame(jurnal_rows)
        # Isi nomor urut — akan diisi ulang saat concat di app.py
        df_jurnal["NO"] = range(1, len(df_jurnal) + 1)

    return df, df_jurnal


# =============================================================================
# FUNGSI KELUARAN — tambahan di bawah fungsi masukan yang sudah ada
# Perbedaan dari masukan: NAMA LAWAN TRANSAKSI & NPWP diambil dari
# wp_dipotong (vendor/pihak yang dipotong), bukan wp_pemotong.
# =============================================================================


def build_jurnal_rows_keluaran(row):
    """
    Jurnal PPh Unifikasi KELUARAN (dari sisi WP yang MEMOTONG).
    NAMA LAWAN TRANSAKSI = nama_wp_dipotong  ← vendor yang dipotong
    NPWP                 = npwp_wp_dipotong
    """
    return {
        "NO": None,
        "NAMA LAWAN TRANSAKSI": row.get("nama_wp_dipotong"),
        "NPWP": row.get("npwp_wp_dipotong"),
        "Masa": row.get("masa_pajak"),
        "Status": row.get("status_bukti"),
        "KOP": row.get("kode_obyek_pajak"),
        "DPP": row.get("dpp"),
        "Jenis Dok. Referensi": row.get("jenis_dokumen"),
        "Nomor Dok. Referensi": row.get("nomor_dokumen"),
        "No Bukpot": row.get("nomor_bupot"),
        "Tanggal Dok. Referensi": row.get("tanggal_dokumen"),
        "Tanggal Pemotongan": row.get("tanggal"),
        "PPh 23": row.get("pph"),
        "Objek Pajak": row.get("obyek_pajak"),
        "Jenis PPh": row.get("jenis_pph"),
    }


def process_bupot_pdf_keluaran(pdf_path, include_jurnal=False):
    """
    Entry point untuk bukpot KELUARAN.
    Algoritma parsing PDF identik dengan process_bupot_pdf,
    hanya build_jurnal_rows diganti ke versi keluaran.
    """
    df, _ = process_bupot_pdf(pdf_path, include_jurnal=False)

    if df.empty:
        return df, pd.DataFrame()

    df_jurnal = pd.DataFrame()
    if include_jurnal:
        jurnal_rows = []
        for i, row in df.iterrows():
            jurnal_rows.append(build_jurnal_rows_keluaran(row.to_dict()))

        df_jurnal = pd.DataFrame(jurnal_rows)
        df_jurnal["NO"] = range(1, len(df_jurnal) + 1)

    return df, df_jurnal
