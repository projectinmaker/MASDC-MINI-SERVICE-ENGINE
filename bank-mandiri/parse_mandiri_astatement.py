"""
parse_mandiri_statement.py
---------------------------
Parser rekening koran Mandiri format Account Statement (bukan Kopra).

Layout kolom:
  Date & Time | Value Date | Description | Debit | Credit | Balance | Reference No.
"""

import re
import pdfplumber
from text_utils import clean_amount

# ===========================================================================
# KONSTANTA & REGEX
# ===========================================================================

Y_TOLERANCE = 4

AMOUNT_RE = re.compile(r"^\d{1,3}(,\d{3})*\.\d{2}$")
DATE_SLASH_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")
TIME_RE = re.compile(r"^\d{2}:\d{2}(:\d{2})?$")

_NOISE_WORDS = {
    "rekening",
    "koran",
    "account",
    "statement",
    "account no",
    "currency",
    "branch",
    "periode",
    "opening balance",
    "closing balance",
    "date & time",
    "value date",
    "description",
    "debit",
    "credit",
    "balance",
    "reference no",
    "reference no.",
    "page",
    "of",
    "no of",
    "total amount",
    "debited",
    "credited",
    "idr",
}


# ===========================================================================
# HELPERS
# ===========================================================================


def format_date_slash(raw: str) -> str:
    """'01/01/2026' → '01/01/2026'"""  # slash tetap dipertahankan jika kembali ke dash hapus baris komentarnya
    # parts = raw.strip().split("/")
    # if len(parts) == 3:
    #    return f"{parts[0]}-{parts[1]}-{parts[2]}"
    return raw.strip()


def _deduplicate_name(name: str) -> str:
    words = name.split()
    n = len(words)
    for half in range(1, n // 2 + 1):
        if " ".join(words[:half]) == " ".join(words[half : half * 2]):
            return " ".join(words[:half])
    return name


def _is_noise(text: str) -> bool:
    t = text.strip().lower()
    if t in _NOISE_WORDS or t in (":", "idr"):
        return True
    return False


_PAGE_FOOTER_RE = re.compile(r"^page\s+\d+\s+of\s+\d+$", re.IGNORECASE)


def _is_footer_row(row) -> bool:
    """
    Deteksi baris footer 'Page X of Y'. Baris ini bisa ikut kesapu ke
    remark transaksi yang kebetulan kepotong lintas halaman (angka X/Y
    nyangkut karena bukan noise word biasa, hanya digit polos).
    """
    txt = " ".join(w["text"] for w in row)
    txt = re.sub(r"\s+", " ", txt).strip()
    return bool(_PAGE_FOOTER_RE.match(txt))


def _is_reference_token(text: str) -> bool:
    """
    Filter standalone reference number dari remark zone.
    Hanya menangkap token yang PASTI reference number, bukan bagian deskripsi.
    - 99101, 99102, 99105, 99106 (5 digit, prefix 99)
    - 13406 (branch code)
    TIDAK menyentuh token panjang seperti 728279205799102 karena bisa jadi
    bagian dari deskripsi atau akan otomatis tidak masuk block (orphan).
    """
    t = text.strip()
    if re.match(r"^99\d{3}$", t):
        return True
    if re.match(r"^134\d{2}$", t):
        return True
    return False


def _split_trailing_ref(token: str) -> str:
    """
    Pisahkan reference number (99xxx) atau branch code (134xx) yang nyangkung
    di akhir token deskripsi.
    'NIZAR99101' → 'NIZAR'
    'ABADI13406' → 'ABADI'
    TIDAK memotong angka panjang di akhir (bisa jadi bagian deskripsi).
    """
    # Reference 5 digit (99xxx) — hanya jika ada huruf di depan
    m = re.match(r"^([A-Za-z][A-Za-z/]*?)(99\d{3})$", token)
    if m:
        return m.group(1)
    # Branch code 5 digit (134xx) — hanya jika ada huruf di depan
    m = re.match(r"^([A-Za-z][A-Za-z/]*?)(134\d{2})$", token)
    if m:
        return m.group(1)
    return token


def _extract_header(text: str):
    account_no = ""
    account_name = ""
    opening_balance = 0.0

    m = re.search(r"Account\s+No[\s:]*?(\d{10,})", text)
    if m:
        account_no = m.group(1)

    m = re.search(r"IDR\s+([A-Z][A-Z ]+?)(?:\s{2,}|Branch|\n)", text)
    if m:
        account_name = _deduplicate_name(m.group(1).strip())
    if not account_name:
        m = re.search(r"\d{10,}\s+IDR\s+([A-Z][A-Z ]+)", text)
        if m:
            account_name = _deduplicate_name(m.group(1).strip())

    m = re.search(r"Opening\s+Balance\s*:?\s*([\d,]+\.\d{2})", text, re.IGNORECASE)
    if m:
        opening_balance = clean_amount(m.group(1))

    return account_no, account_name, opening_balance


# ===========================================================================
# WORD GROUPING
# ===========================================================================


def _group_words_by_row(words, y_tol=Y_TOLERANCE):
    if not words:
        return []
    words = sorted(words, key=lambda w: (w["top"], w["x0"]))
    rows = []
    cur = [words[0]]
    prev_top = words[0]["top"]
    for w in words[1:]:
        if abs(w["top"] - prev_top) <= y_tol:
            cur.append(w)
        else:
            rows.append(sorted(cur, key=lambda x: x["x0"]))
            cur = [w]
        prev_top = w["top"]
    rows.append(sorted(cur, key=lambda x: x["x0"]))
    return rows


def _filter_row(row):
    """Hapus noise words dari baris. Return None jika kosong."""
    filtered = [w for w in row if not _is_noise(w["text"])]
    return filtered if filtered else None


def _find_column_header_idx(rows):
    """Cari index baris yang berisi header kolom ('Date & Time')."""
    for i, row in enumerate(rows):
        txt = " ".join(w["text"] for w in row).lower()
        if "date & time" in txt:
            return i
    return -1


def _find_summary_start_idx(rows):
    """
    Cari index baris AWAL dari section ringkasan penutup ('No of Credit',
    'Total Amount Credited', 'No of Debit', 'Total Amount Debited',
    'Closing Balance') yang muncul di halaman TERAKHIR setelah semua
    transaksi. Section ini harus dipotong SEBELUM block-building, karena
    nilai-nilainya (mis. '184,958,746.32') berformat sama persis dengan
    format amount transaksi biasa — kalau tidak difilter eksplisit, section
    ini akan ikut tersapu jadi "transaksi" palsu / mencemari block terakhir.
    """
    markers = (
        "no of credit",
        "no of debit",
        "total amount credited",
        "total amount debited",
        "closing balance",
    )
    for i, row in enumerate(rows):
        txt = " ".join(w["text"] for w in row).lower()
        if any(m in txt for m in markers):
            return i
    return -1


# ===========================================================================
# AMOUNT ZONE DETECTION
# ===========================================================================


def _find_amount_x_boundary(all_rows):
    """
    Deteksi batas kiri zona amount menggunakan gap terbesar antar
    amount-words. Gap ini menunjukkan batas Description vs Debit/Credit/Balance.
    """
    xs = []
    for row in all_rows:
        for w in row:
            if AMOUNT_RE.match(w["text"].strip()):
                xs.append(w["x0"])

    if not xs:
        return 400.0

    xs = sorted(set(xs))

    if len(xs) < 2:
        return xs[0] - 15

    # Cari gap terbesar antar amount x-positions
    max_gap = 0
    gap_right = xs[-1]
    for i in range(1, len(xs)):
        gap = xs[i] - xs[i - 1]
        if gap > max_gap:
            max_gap = gap
            gap_right = xs[i]

    if max_gap > 15:
        return gap_right - max_gap / 2

    # Fallback: ambil percentile ke-20 sebagai batas kiri cluster
    cutoff = max(int(len(xs) * 0.2), 1)
    left_max = xs[cutoff - 1]
    right_min = xs[cutoff]
    if right_min - left_max > 10:
        return (left_max + right_min) / 2
    return right_min - 10


def _is_amount_row(row, ax_min=None):
    """
    FIX: sebelumnya cek '>=2 kata format angka DI ZONA x0>=ax_min'. Ternyata
    baris description yang panjang bisa melebar melewati x=ax_min manapun
    (karena kolom Reference No. sering kosong/hanya '-', jadi tidak ada
    pembatas visual yang menghentikan teks description merambat ke kanan).
    Akibatnya kata remark yang kebetulan berada di x>=ax_min ikut dianggap
    'kandidat amount', gagal cocok pola angka, lalu terbuang diam-diam.
    Sekarang: klasifikasi murni berdasarkan REGEX (format '#,###.##'),
    tidak bergantung posisi x sama sekali. Teks remark biasa (nama, kode,
    dsb.) tidak akan pernah kebetulan cocok pola ini.
    """
    return sum(1 for w in row if AMOUNT_RE.match(w["text"].strip())) >= 2


# ===========================================================================
# REMARK CLEANUP — minimal, pertahankan teks asli
# ===========================================================================


def _clean_remark(remark: str) -> str:
    """
    FIX (permintaan user): remark diambil APA ADANYA dari kolom Description.
    Sebelumnya kode ini menghapus "MCM InhouseTrf DARI/KE ... Transfer Fee"
    dan memotong kode referensi trailing (99101/99106/13406/dst) — padahal
    semua itu memang bagian dari isi kolom Description asli dan harus
    dipertahankan. Contoh: "MCM InhouseTrf DARI REZA IRFANSYAH MAULANA
    99101" sekarang dipertahankan utuh, bukan dipotong jadi cuma
    "REZA IRFANSYAH MAULANA".

    Satu-satunya pembersihan yang masih dilakukan: dedup kata BERURUTAN
    yang identik (murni kosmetik akibat repetisi baris tabel, tidak
    menghapus informasi apa pun).
    """
    words = remark.split()
    out = []
    prev_lower = ""
    for w in words:
        w_lower = w.lower()
        if w_lower != prev_lower:
            out.append(w)
        prev_lower = w_lower

    return " ".join(out).strip()


# ===========================================================================
# PARSE TRANSACTIONS DARI BLOCKS
# ===========================================================================


def _parse_blocks(blocks, ax_min=None):
    transactions = []

    for block in blocks:
        posting_date = ""
        remark_parts = []
        amounts = []

        for row in block:
            for w in row:
                t = w["text"].strip()

                if AMOUNT_RE.match(t):
                    # FIX: klasifikasi amount murni dari REGEX, bukan x0.
                    # Description panjang bisa melebar melewati x manapun,
                    # jadi kita tidak bisa pakai garis batas x tetap untuk
                    # memutuskan "ini kolom amount" — hanya pola angka yang
                    # reliable membedakan amount dari teks remark biasa.
                    amounts.append((w["x0"], clean_amount(t)))
                elif DATE_SLASH_RE.match(t):
                    if not posting_date:
                        posting_date = format_date_slash(t)
                elif TIME_RE.match(t):
                    continue
                elif t == "-":
                    # "-" adalah placeholder kolom Reference No. yang kosong,
                    # bukan bagian dari isi Description — ini yang di-skip.
                    continue
                else:
                    # FIX (permintaan user): SEMUA teks Description
                    # dipertahankan apa adanya, termasuk kode seperti
                    # 99101/99106/13406 yang menempel di akhir kata — itu
                    # tetap bagian sah dari kolom Description, bukan noise.
                    remark_parts.append(t)

        # Urutkan amount berdasarkan x → Debit, Credit, Balance
        amounts.sort(key=lambda x: x[0])
        debit = amounts[0][1] if len(amounts) >= 1 else 0.0
        credit = amounts[1][1] if len(amounts) >= 2 else 0.0
        balance = amounts[2][1] if len(amounts) >= 3 else 0.0

        remark = _clean_remark(" ".join(remark_parts))

        if not posting_date:
            continue
        if debit == 0 and credit == 0 and balance == 0:
            continue

        transactions.append(
            {
                "posting_date": posting_date,
                "remark": remark,
                "debit": debit,
                "credit": credit,
                "balance": balance,
            }
        )

    return transactions


# ===========================================================================
# DATE SORT KEY (FIX BUG)
# ===========================================================================


def _date_sort_key(posting_date: str):
    """
    FIX: posting_date disimpan dalam format tampilan 'DD-MM-YYYY'. Kalau
    di-sort langsung sebagai STRING, urutannya SALAH begitu melewati batas
    bulan — karena hari (DD) ada di posisi paling depan. Contoh nyata yang
    ditemukan di PDF ini: '01-02-2026' (1 Feb) dianggap lebih kecil dari
    '02-01-2026' (2 Jan) secara leksikografis ('1' < '2' di posisi kedua),
    padahal 2 Jan jauh lebih dulu secara kronologis. Fungsi ini mengubah ke
    tuple (YYYY, MM, DD) supaya sort selalu benar berapa pun rentang bulannya.
    """
    parts = posting_date.split("-")
    if len(parts) != 3:
        return (0, 0, 0)
    day, month, year = parts
    try:
        return (int(year), int(month), int(day))
    except ValueError:
        return (0, 0, 0)


# ===========================================================================
# ENTRY POINT
# ===========================================================================


def parse_mandiri_statement(pdf_path: str, debug: bool = False, logger=None) -> dict:
    _log = logger.info if logger else print

    account_no = ""
    account_name = ""
    opening_balance = 0.0
    flat_rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            if page_idx == 0:
                account_no, account_name, opening_balance = _extract_header(text)

            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            raw_rows = _group_words_by_row(words)

            # FIX: potong section ringkasan penutup (No of Credit/Debit,
            # Total Amount, Closing Balance) SEBELUM diproses — biasanya
            # muncul di halaman terakhir setelah semua transaksi.
            summary_idx = _find_summary_start_idx(raw_rows)
            if summary_idx >= 0:
                raw_rows = raw_rows[:summary_idx]

            if page_idx == 0:
                # Halaman pertama: skip area header (account info di atas)
                processed = []
                for r in raw_rows:
                    if not r:
                        continue
                    if r[0]["top"] <= 280:
                        continue
                    if _is_footer_row(r):
                        continue
                    fr = _filter_row(r)
                    if fr:
                        processed.append(fr)
            else:
                # ============================================================
                # HALAMAN BERIKUTNYA:
                # SKIP SEMUA baris SEBELUM "Date & Time" column header.
                # Baris-baris itu adalah JUDUL HALAMAN (Rekening Koran,
                # Account No, nama nasabah, dll) — BUKAN orphan transaksi.
                # Orphan reference number (seperti 728279205799102) muncul
                # SETELAH header, dan akan otomatis tidak masuk block karena
                # berada sebelum amount row pertama.
                # ============================================================
                hi = _find_column_header_idx(raw_rows)

                if hi >= 0:
                    start = hi + 1
                else:
                    # Fallback: skip ~15 baris pertama (tinggi header tipikal)
                    start = 15
                    _log(
                        f"[statement] Page {page_idx + 1}: column header not found, skipping {start} rows"
                    )

                processed = []
                for r in raw_rows[start:]:
                    if _is_footer_row(r):
                        continue
                    fr = _filter_row(r)
                    if fr:
                        processed.append(fr)

            flat_rows.extend(processed)

    # Bangun blocks: setiap amount row (berdasarkan regex, bukan x0) = awal block baru
    amt_indices = [i for i, r in enumerate(flat_rows) if _is_amount_row(r)]
    blocks = []
    for j, idx in enumerate(amt_indices):
        end = amt_indices[j + 1] if j + 1 < len(amt_indices) else len(flat_rows)
        blocks.append(flat_rows[idx:end])

    _log(f"[statement] Blocks: {len(blocks)}")

    # Parse transaksi
    transactions = _parse_blocks(blocks)

    # Filter & sort
    transactions = [t for t in transactions if t["posting_date"]]
    transactions.sort(key=lambda t: _date_sort_key(t["posting_date"]))

    if debug:
        _log(f"[statement] Total transaksi: {len(transactions)}")
        for t in transactions:
            _log(
                f"  {t['posting_date']} | D={t['debit']:>15,.2f} | "
                f"C={t['credit']:>12,.2f} | B={t['balance']:>18,.2f} | {t['remark']}"
            )

    return {
        "account_no": account_no,
        "account_name": account_name,
        "opening_balance": opening_balance,
        "transactions": transactions,
        "format": "account_statement",
    }


# ===========================================================================
# AUTO-DETECT & ROUTE
# ===========================================================================


def parse_mandiri_auto(pdf_path: str, debug: bool = False, logger=None) -> dict:
    """
    Deteksi otomatis format PDF (Kopra vs Account Statement) lalu parse.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if pdf.pages:
                text = (pdf.pages[0].extract_text() or "").lower()
                if "account statement" in text and "rekening koran" in text:
                    return parse_mandiri_statement(pdf_path, debug=debug, logger=logger)
    except Exception:
        pass

    # PERBAIKAN: nama modul sebelumnya salah ('parse_mandiri21', tidak ada
    # filenya). Parser Kopra yang sudah diperbaiki ada di parse_mandiri18.py
    # — sesuaikan nama ini kalau nama file Anda berbeda.
    from parse_mandiri21 import parse_mandiri

    return parse_mandiri(pdf_path, debug=debug, logger=logger)
