"""
parse_mandiri15.py
------------------
Parser rekening koran Mandiri (format Kopra / MCM InhouseTrf) — versi 15.

Perbaikan dari v9:
  1. X_REMARK_MAX diturunkan 320 → 235, karena kolom Reference No.
     pada format Kopra mulai di x≈239 (bukan 320).
  2. Deteksi baris waktu (HH:MM:SS) tidak lagi dibatasi zona Date;
     cukup cek ada/tidaknya token waktu di baris manapun.
  3. Strip token "REF nyangkut ke remark" lebih agresif:
     - Token yang diakhiri angka panjang (mis. "BNI99102") dipotong bagian angkanya.
     - Token standalone ≥5 digit dianggap reference number dan dibuang.
  4. Deteksi amount row diperluas: "-" boleh di zona Reference (x≈239)
     ATAU di zona Amount, karena beberapa transaksi sederhana
     (Biaya Adm, Bunga, Pajak) meletakkan "-" di x=239.
  5. Transaksi tanpa "-" di amount row (credit-only row) tetap ditangkap
     selama ada ≥2 angka desimal di zona Amount.
  6. Balance lookup diperluas sampai 6 baris ke depan (dari 4).

Strategi umum (sama dengan v9):
  1. Ekstrak semua kata dengan koordinat (x0, top) via pdfplumber.
  2. Kelompokkan kata per "baris y" (toleransi 4pt).
  3. Anchor = baris amount (ada tanda "-" DAN ≥2 angka desimal di zona amount,
     ATAU tidak ada "-" tapi ada ≥3 angka desimal di zona amount).
  4. Tiap anchor → cari tanggal + kumpulkan remark di rentang blok.
"""

import re
import pdfplumber
from text_utils import clean_amount, format_date

# ===========================================================================
# KONSTANTA KOLOM  (disesuaikan dengan koordinat aktual PDF Kopra)
# ===========================================================================
X_DATE_MAX = 115  # Posting Date  : x0 < 115
X_REMARK_MIN = 115  # Remark        : 115 <= x0 < 235
X_REMARK_MAX = 235  # ← FIX v11: turun dari 320 → 235
X_REF_MIN = 235  # Reference No. : 235 <= x0 < 330
X_AMOUNT_MIN = 330  # Amount cols   : x0 >= 330

Y_TOLERANCE = 4  # toleransi y untuk menganggap kata satu baris

# ===========================================================================
# REGEX
# ===========================================================================
_DATE_PATTERN = r"\d{2}\s(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s\d{4}"
_DATE_RE = re.compile(_DATE_PATTERN)
_AMOUNT_RE = re.compile(r"\b\d{1,3}(?:,\d{3})*\.\d{2}\b")
_TIME_RE = re.compile(r"^\d{2}:\d{2}:\d{2}")
_REF_LONG = re.compile(r"^[A-Z0-9]{10,}$")  # reference number panjang
_REF_SHORT = re.compile(r"^\d{4,}$")  # angka 4+ digit standalone
_TRAIL_NUM = re.compile(r"\d{4,}$")  # angka panjang di akhir token


def _strip_trailing_ref(token: str) -> str:
    """
    Buang angka referensi yang nyangkut di akhir token remark.
    Contoh: "BNI99102" → "BNI",  "FEE12345678" → "FEE"
    Hanya strip kalau bagian huruf di depan tidak kosong.
    """
    m = _TRAIL_NUM.search(token)
    if m and m.start() > 0:
        return token[: m.start()].rstrip()
    return token


def _is_ref_token(text: str) -> bool:
    t = text.strip()
    if _REF_LONG.match(t):
        return True
    if _REF_SHORT.match(t):
        return True
    if t in (".", ""):
        return True
    return False


def _is_noise_token(text: str) -> bool:
    noise = [
        "page",
        "kopra",
        "for further",
        "koprabymandiri",
        "mandiri help center",
        "reference no",
        "reference no.",
        "posting date",
        "remark",
        "opening balance",
        "closing balance",
        "account no",
        "period",
        "currency",
        "branch",
        "alias",
        "no. of",
        "total amount",
        "debit",
        "credit",
        "balance",
        "account statement",
        "created",
    ]
    return any(n in text.lower() for n in noise)


# ===========================================================================
# WORD GROUPING
# ===========================================================================


def _group_words_by_row(words, y_tol=Y_TOLERANCE):
    if not words:
        return []

    # FIX v18b (bug #1 - ROOT CAUSE): pdfplumber.extract_words() TIDAK menjamin
    # urutan top-to-bottom. Untuk tabel banyak kolom (Date | Remark | Reference |
    # Debit | Credit | Balance), kata sering diekstrak mengikuti urutan
    # content-stream PDF (kadang per-kolom: semua isi kolom Remark dulu, baru
    # Reference, dst — bukan per-baris-visual). Kalau tidak diurutkan ulang,
    # blok dengan banyak baris remark rawan "tercampur" ke transaksi lain,
    # karena index posisinya di list jadi salah relatif terhadap baris tanggal.
    words = sorted(words, key=lambda w: (w["top"], w["x0"]))

    # FIX v18b (bug #2): perbandingan sebelumnya pakai anchor tetap
    # `current_row[0]["top"]` (top kata PERTAMA di baris). Ini bisa membuat
    # "drift berantai": kalau ada beberapa baris nyata yang jaraknya renggang
    # tapi masih <= y_tol dari titik awal, semuanya ikut tergabung jadi satu
    # baris besar. Setelah words diurutkan berdasarkan top, cara yang benar
    # adalah membandingkan ke top KATA SEBELUMNYA (nearest neighbor), bukan ke
    # anchor tetap, supaya baris hanya digabung kalau benar-benar berdekatan
    # satu sama lain secara berurutan.
    rows = []
    current_row = [words[0]]
    prev_top = words[0]["top"]
    for w in words[1:]:
        if abs(w["top"] - prev_top) <= y_tol:
            current_row.append(w)
        else:
            rows.append(sorted(current_row, key=lambda x: x["x0"]))
            current_row = [w]
        prev_top = w["top"]
    rows.append(sorted(current_row, key=lambda x: x["x0"]))
    return rows


# ===========================================================================
# EKSTRAKSI HEADER
# ===========================================================================


def _deduplicate_name(name: str) -> str:
    words = name.split()
    n = len(words)
    for half in range(1, n // 2 + 1):
        first = " ".join(words[:half])
        rest = " ".join(words[half : half * 2])
        if first == rest:
            return first
    return name


def _extract_header(page0_text: str):
    account_no = ""
    account_name = ""
    opening_balance = 0.0

    for line in page0_text.split("\n"):
        m = re.search(r"(\d{10,})\s+([A-Z][A-Z ]+)", line)
        if m:
            account_no = m.group(1)
            account_name = _deduplicate_name(m.group(2).strip())
            break

    m = re.search(r"Opening\s+Balance.*?([\d,]+\.\d{2})", page0_text, re.DOTALL | re.IGNORECASE)
    if m:
        opening_balance = clean_amount(m.group(1))

    return account_no, account_name, opening_balance


# ===========================================================================
# PARSER TRANSAKSI
# ===========================================================================


# FIX v18c (ROOT CAUSE #2 — ditemukan dari PDF asli):
# Kolom "Posting Date" ternyata divertikal-TENGAHKAN relatif terhadap kolom
# Remark yang jauh lebih tinggi (remark bisa 6+ baris, date cuma 2 baris).
# Akibatnya teks tanggal baru muncul di baris ke-3/4 dari BLOK transaksi,
# bukan di baris pertama seperti asumsi lama. Karena kode lama memakai
# "baris yang mengandung tanggal" sebagai batas AWAL blok, 1-2 baris remark
# PALING AWAL selalu kepotong (jatuh sebelum baris tanggal), sementara baris
# remark PERTAMA milik transaksi BERIKUTNYA malah ikut tertelan ke transaksi
# sekarang (karena tanggal transaksi berikutnya juga baru muncul beberapa
# baris di bawah baris remark pertamanya). Cek empiris pada PDF asli:
# gap antar-baris DALAM remark yang sama selalu <= ~20pt, sedangkan gap
# ANTAR transaksi selalu >= ~31pt — ada celah bersih di antaranya.
GAP_THRESHOLD = 24  # pt; batas aman antara "baris dalam 1 transaksi" vs "transaksi baru"


def _split_into_blocks(rows: list, gap_threshold: float = GAP_THRESHOLD) -> list:
    """
    Pecah list of rows (1 halaman) menjadi blok-blok transaksi berdasarkan
    celah vertikal antar baris (paragraph gap), BUKAN berdasarkan posisi
    teks tanggal. Ini menghindari masalah kolom yang divertikal-tengahkan.
    """
    if not rows:
        return []
    blocks = []
    current_block = [rows[0]]
    prev_top = rows[0][0]["top"]
    for r in rows[1:]:
        top = r[0]["top"]
        if (top - prev_top) > gap_threshold:
            blocks.append(current_block)
            current_block = [r]
        else:
            current_block.append(r)
        prev_top = top
    blocks.append(current_block)
    return blocks


def _parse_transactions_words(all_blocks: list) -> list:

    def is_amount_row(row):
        has_dash = any(
            w["text"] == "-" and (225 <= w["x0"] <= 260 or w["x0"] >= X_AMOUNT_MIN) for w in row
        )
        amts = _AMOUNT_RE.findall(" ".join(w["text"] for w in row if w["x0"] >= X_AMOUNT_MIN))
        return (has_dash and len(amts) >= 2) or len(amts) >= 3

    def is_date_row(row):
        left_text = " ".join(w["text"] for w in row if w["x0"] < X_DATE_MAX)
        return bool(_DATE_RE.search(left_text))

    def remark_tokens_from_row(row):
        tokens = []
        for w in row:
            if w["x0"] < X_REMARK_MIN or w["x0"] >= X_REMARK_MAX:
                continue
            t = w["text"].strip()
            if not t or t == "-":
                continue
            if _is_noise_token(t):
                continue
            if _TIME_RE.match(t):
                continue
            if t == ".":
                continue
            tokens.append(t)
        return tokens

    def assign_amount(words):
        d, c, b = 0.0, 0.0, 0.0

        def get_val(w):
            t = w["text"].strip()
            m = _AMOUNT_RE.search(t)
            return clean_amount(m.group(0)) if m else 0.0

        if len(words) >= 3:
            d = get_val(words[0])
            c = get_val(words[1])
            b = get_val(words[-1])
            return d, c, b

        for w in words:
            val = get_val(w)
            if w["x0"] < 415:
                d = val
            elif w["x0"] < 505:
                c = val
            else:
                b = val
        return d, c, b

    transactions = []

    for block_rows in all_blocks:

        # FIX v18c: cari baris tanggal DI MANA SAJA dalam blok (bisa baris
        # ke-1, ke-3, dst — tergantung berapa banyak baris remark di atasnya),
        # bukan hanya asumsi baris pertama blok.
        posting_date = ""
        for r in block_rows:
            date_txt = " ".join(w["text"] for w in r if w["x0"] < X_DATE_MAX)
            m = _DATE_RE.search(date_txt)
            if m:
                posting_date = format_date(m.group(0))
                break
        if not posting_date:
            continue

        remark_parts = []
        for r in block_rows:
            tokens = remark_tokens_from_row(r)
            if tokens:
                remark_parts.append(" ".join(tokens))

        remark = " ".join(remark_parts).strip()
        remark = re.sub(r"^\d{1,2}\s+", "", remark).strip()
        remark = re.sub(r"(?<!\d)\s+\d{1,2}$", "", remark).strip()
        remark = re.sub(r"\s*For\b.*$", "", remark, flags=re.IGNORECASE).strip()
        remark = re.sub(r"\s+MCM InhouseTrf\s+(?:DARI|KE)(\s+\S+)?\s*$", "", remark).strip()

        amt_row = None
        for r in block_rows:
            if is_amount_row(r):
                amt_row = r
                break

        debit, credit, balance = 0.0, 0.0, 0.0
        if amt_row:
            amt_words = []
            for w in amt_row:
                if w["x0"] >= X_AMOUNT_MIN:
                    t = w["text"].strip()
                    if _AMOUNT_RE.search(t) or t == "-":
                        amt_words.append(w)

            amt_words.sort(key=lambda x: x["x0"])
            debit, credit, balance = assign_amount(amt_words)

        if balance == 0.0:
            for r in block_rows:
                if r == amt_row:
                    continue
                fwd_amt_words = [w for w in r if w["x0"] >= X_AMOUNT_MIN and (_AMOUNT_RE.search(w["text"]) or w["text"].strip() == "-")]
                if fwd_amt_words:
                    _, _, b = assign_amount(fwd_amt_words)
                    if b != 0.0:
                        balance = b

        if debit == 0.0 and credit == 0.0 and balance == 0.0:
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
# ENTRY POINT
# ===========================================================================


def parse_mandiri(pdf_path: str, debug: bool = False, logger=None) -> dict:
    """
    Parse rekening koran Mandiri (format Kopra) dari PDF.

    Returns:
        {
            "account_no":      str,
            "account_name":    str,
            "opening_balance": float,
            "transactions":    list[dict],
            "format":          "coord_v11",
        }
    """
    _log = logger.info if logger else print

    account_no = ""
    account_name = ""
    opening_balance = 0.0
    all_blocks = []  # FIX v18c: kumpulkan BLOK (bukan raw rows) per halaman

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            if page_idx == 0:
                text = page.extract_text() or ""
                account_no, account_name, opening_balance = _extract_header(text)

            words = page.extract_words(x_tolerance=3, y_tolerance=3)

            # Filter header/footer
            if page_idx == 0:
                words = [w for w in words if w["top"] > 280]
            else:
                # Buang header (top < 60: "Account Statement" + "Created 03 Apr 2026")
                # dan footer (top > 780)
                words = [w for w in words if 60 < w["top"] < 780]

            # Buang kata khas footer di semua halaman
            _footer_kw = {
                "koprabymandiri",
                "Page",
                "further",
                "questions,",
                "visit",
                "Center:koprabymandiri.com/help",
            }
            words = [w for w in words if not any(kw in w["text"] for kw in _footer_kw)]

            rows = _group_words_by_row(words, y_tol=Y_TOLERANCE)

            # FIX v18d: tangani remark yang KEPOTONG oleh page break.
            # Kalau di halaman lanjutan (page_idx > 0) ada teks yang muncul
            # SEBELUM baris header tabel ("Posting Date  Remark  Reference
            # No. ..."), teks itu adalah SISA remark dari transaksi TERAKHIR
            # di halaman sebelumnya (bukan bagian dari transaksi pertama di
            # halaman ini) — harus disambung ke blok terakhir yang sudah ada,
            # bukan dibiarkan jadi bagian dari blok baru di halaman ini.
            if page_idx > 0 and all_blocks:
                header_idx = None
                for ridx, r in enumerate(rows):
                    row_text_lower = " ".join(w["text"] for w in r).lower()
                    if "posting date" in row_text_lower and "remark" in row_text_lower:
                        header_idx = ridx
                        break
                if header_idx is not None and header_idx > 0:
                    orphan_rows = rows[:header_idx]
                    all_blocks[-1].extend(orphan_rows)  # sambung ke transaksi terakhir hal. sebelumnya
                    rows = rows[header_idx:]

            # FIX v18c: pecah jadi blok PER HALAMAN (bukan gabungkan dulu baru
            # dipecah nanti), supaya blok tidak pernah nyambung lintas halaman
            # (koordinat "top" reset di setiap halaman baru).
            page_blocks = _split_into_blocks(rows)
            all_blocks.extend(page_blocks)

    transactions = _parse_transactions_words(all_blocks)

    # Filter & sort
    transactions = [t for t in transactions if t["posting_date"]]
    transactions.sort(key=lambda t: t["posting_date"])

    if debug:
        _log(f"[parse_mandiri11] Total transaksi: {len(transactions)}")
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
        "format": "coord_v11",
    }