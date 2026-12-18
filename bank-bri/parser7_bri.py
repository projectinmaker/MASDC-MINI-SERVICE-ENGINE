import pdfplumber
import re
from text_utils import clean_amount, format_date


def parse_bri(pdf_path: str) -> dict:

    entitas = ""
    saldo_awal = 0.0
    transactions = []

    trx_date_pattern = re.compile(r"\d{2}/\d{2}/\d{2}\s\d{2}:\d{2}:\d{2}")
    number_pattern = re.compile(r"[\d,]+\.\d{2}")

    # ==========================
    # TELLER ID PATTERN — strip dari AKHIR uraian
    # Format Teller ID BRI yang muncul setelah uraian:
    #   - 7 digit numerik : 0372851, 0372854, 0445052, 1129051, 8888505
    #   - Prefix BRI      : BRI0372
    #   - Prefix LN       : LN0063
    #
    # Pakai $ (akhir string) + strip berulang supaya bisa hapus
    # lebih dari satu Teller ID sekaligus, contoh:
    #   "2235856 0372851" → hapus 0372851 → "2235856"
    # ==========================
    teller_end_pattern = re.compile(r"\s+" r"(?:BRI\d{4}|LN\d{4}|\d{7})" r"$")

    # ==========================
    # BARIS HEADER/FOOTER PDF
    # ==========================
    header_words = [
        "TANGGAL TRANSAKSI",
        "TRANSACTION DATE",
        "URAIAN TRANSAKSI",
        "TRANSACTION DESCRIPTION",
        "LAPORAN TRANSAKSI",
        "STATEMENT OF FINANCIAL",
        "HALAMAN",
        "PAGE",
        "MELAYANI DENGAN",
        "09/04/2025",
    ]

    summary_words = [
        "SALDO AWAL",
        "TOTAL TRANSAKSI",
        "SALDO AKHIR",
        "TERBILANG",
        "IN WORDS",
        "BIAYA MATERAI",
    ]

    current_trx = None
    all_lines = []

    # ==========================
    # BACA SEMUA HALAMAN PDF
    # ==========================
    with pdfplumber.open(pdf_path) as pdf:

        for page in pdf.pages:

            text = page.extract_text()

            if not text:
                continue

            lines = [l.strip() for l in text.split("\n") if l.strip()]
            all_lines.extend(lines)

    # ==========================
    # PARSING BARIS
    # ==========================
    for i, line in enumerate(all_lines):

        upper_line = line.upper()

        # ==========================
        # ENTITAS
        # ==========================
        if "PERIODE TRANSAKSI" in line.upper() and not entitas:
            entitas = line.split("Periode Transaksi")[0].strip()

        # ==========================
        # SALDO AWAL
        # ==========================
        if "SALDO AWAL" in upper_line and saldo_awal == 0:

            for j in range(i, min(i + 15, len(all_lines))):

                candidate = all_lines[j]

                numbers = re.findall(r"[\d,]+\.\d{2}", candidate)

                if len(numbers) >= 4:
                    saldo_awal = clean_amount(numbers[0])
                    break

        # ==========================
        # STOP SAAT FOOTER SUMMARY
        # ==========================
        if any(word in upper_line for word in summary_words):

            if current_trx:
                transactions.append(current_trx)
                current_trx = None

            continue

        # ==========================
        # DETEKSI TRANSAKSI BARU
        # ==========================
        if trx_date_pattern.match(line):

            if current_trx:
                transactions.append(current_trx)

            tanggal_match = re.search(r"\d{2}/\d{2}/\d{2}", line)
            tanggal = tanggal_match.group() if tanggal_match else ""

            numbers = number_pattern.findall(line)

            debit = ""
            credit = ""
            saldo = ""

            if len(numbers) >= 3:
                debit = clean_amount(numbers[-3])
                credit = clean_amount(numbers[-2])
                saldo = clean_amount(numbers[-1])

            # ==========================
            # BERSIHKAN URAIAN
            # 1. Hapus timestamp di awal
            # 2. Potong mulai angka nominal pertama ke kanan
            # 3. Strip Teller ID dari akhir uraian (loop sampai bersih)
            # ==========================
            uraian = line

            # 1. Hapus timestamp
            uraian = trx_date_pattern.sub("", uraian).strip()

            # 2. Potong di angka nominal pertama
            first_number_match = number_pattern.search(uraian)
            if first_number_match:
                uraian = uraian[: first_number_match.start()].strip()

            # 3. Strip Teller ID dari akhir — loop karena bisa lebih dari satu
            #    contoh: "2235856 0372851" perlu 1x strip
            #    contoh: "ESB:INDS:... 0445052" perlu 1x strip
            while teller_end_pattern.search(uraian):
                uraian = teller_end_pattern.sub("", uraian).strip()

            uraian = re.sub(r"\s+", " ", uraian).strip()

            current_trx = {
                "tanggal": format_date(tanggal),
                "uraian_transaksi": uraian,
                "debit": debit,
                "credit": credit,
                "saldo": saldo,
            }

        else:

            # ==========================
            # MULTILINE URAIAN
            # ==========================
            if current_trx:

                # Skip baris header/footer PDF
                if any(word in upper_line for word in header_words):
                    continue

                # Skip baris yang mengandung angka nominal
                if number_pattern.search(line):
                    continue

                # Skip baris transaksi baru
                if trx_date_pattern.match(line):
                    continue

                # Strip Teller ID dari baris lanjutan
                extra = line.strip()
                while teller_end_pattern.search(extra):
                    extra = teller_end_pattern.sub("", extra).strip()

                extra = re.sub(r"\s+", " ", extra).strip()

                # Hanya tambahkan jika masih ada isi
                if extra:
                    current_trx["uraian_transaksi"] += " " + extra

    # ==========================
    # TAMBAHKAN TRANSAKSI TERAKHIR
    # ==========================
    if current_trx:
        transactions.append(current_trx)

    return {"entitas": entitas, "saldo_awal": saldo_awal, "transactions": transactions}
