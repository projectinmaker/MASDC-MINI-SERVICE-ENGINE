import re


# =========================
# UTIL
# =========================
def clean_amount(value: str) -> float:
    try:
        return float(value.replace(",", "").strip())
    except Exception:
        return 0.0


def extract_account_full(text: str) -> str:
    """Ambil nomor rekening + nama dari baris 'Account : XXXXX / NAMA PT ( IDR )'"""
    match = re.search(r"Account\s*:\s*(\d+\s*/\s*.+?)\s*\(\s*IDR", text)
    if match:
        return match.group(1).strip()
    match = re.search(r"(\d{6,})\s*/\s*([A-Z][A-Z0-9\s\.\-&]+)", text)
    return f"{match.group(1)} / {match.group(2).strip()}" if match else ""


def extract_beginning_balance(text: str) -> float:
    match = re.search(r"Beginning Balance\s*:?\s*([\d,]+\.\d{2})", text, re.IGNORECASE)
    return clean_amount(match.group(1)) if match else 0.0


# =========================
# PATTERNS
# =========================

# Baris utama transaksi — format BNI:
# {No} {DD/MM/YYYY} {BRANCH_WORD} {JOURNAL_6digit} {DESC...} {AMOUNT} {D/C} {BALANCE}
MAIN_ROW_RE = re.compile(
    r"^(\d+)\s+"
    r"(\d{2}/\d{2}/\d{4})\s+"
    r"([A-Z][A-Z\s]*?)\s+"
    r"(\d{6})\s+"
    r"(.+?)\s+"
    r"([\d,]+\.\d{2})\s+"
    r"([DC])\s+"
    r"([\d,]+\.\d{2})\s*$"
)

# Baris continuation yang diawali waktu: "11.30.59 ..."
TIME_LINE_RE = re.compile(r"^(\d{2}\.\d{2}\.\d{2})\s*(.*)")

# Baris header/footer yang harus di-skip
SKIP_RE = re.compile(
    r"^(Account Information|TRANSACTION INQUIRY|Account\s*:|Period\s*:|"
    r"Beginning Balance\s*:|Total Debit\s*:|Total Credit\s*:|"
    r"No\.\s+Post Date)",
    re.IGNORECASE,
)

# Baris yang merupakan pure branch tail BNI — harus dibuang, jangan masuk description
# Contoh: "SERVICES (TBS)", "BANKING", "TRANSACTIONAL"
BRANCH_TAIL_RE = re.compile(
    r"^(SERVICES\s*\(TBS\)|BANKING|TRANSACTIONAL|DIVISI|OPERASIONAL)\s*$",
    re.IGNORECASE,
)

# Kata-kata yang secara EKSLUSIF hanya ada di nama branch BNI
# (tidak akan muncul sebagai konten description)
BRANCH_ONLY_WORDS = {"DIVISI", "TRANSACTIONAL", "INTERNET", "OPERASIONAL"}

# Kata yang bisa ada di branch DAN di continuation desc → perlu hati-hati
AMBIGUOUS_BRANCH_WORDS = {"BANKING", "SERVICES", "INTERNAL", "BRANCH"}

# Semua branch words
BRANCH_WORDS = BRANCH_ONLY_WORDS | AMBIGUOUS_BRANCH_WORDS


# =========================
# MAIN PARSER
# =========================
def parse_bni_text(text: str):

    rows = []

    account = extract_account_full(text)
    beginning_balance = extract_beginning_balance(text)

    rows.append(
        {
            "account": account,
            "posting_date": "",
            "branch": "",
            "journal_no": "",
            "description": "",
            "beginning_balance": beginning_balance,
            "debit": "",
            "credit": "",
            "balance": beginning_balance,
        }
    )

    lines = text.splitlines()
    current = None

    def flush(trx):
        if trx is None:
            return
        rows.append(
            {
                "account": account,
                "posting_date": trx["posting_date"],
                "branch": _normalize_branch(trx["branch"]),
                "journal_no": trx["journal_no"],
                "description": _clean_description(trx["description"]),
                "beginning_balance": "",
                "debit": trx["debit"],
                "credit": trx["credit"],
                "balance": trx["balance"],
            }
        )

    for line in lines:
        line = line.strip()
        if not line:
            continue

        if SKIP_RE.match(line):
            continue

        # ── Baris utama transaksi ──
        m = MAIN_ROW_RE.match(line)
        if m:
            flush(current)
            amount = clean_amount(m.group(6))
            dbcr = m.group(7)
            current = {
                "posting_date": m.group(2),
                "branch": m.group(3).strip(),
                "journal_no": m.group(4),
                "description": m.group(5).strip(),
                "debit": amount if dbcr == "D" else "",
                "credit": amount if dbcr == "C" else "",
                "balance": clean_amount(m.group(8)),
                "_branch_done": False,  # True setelah branch selesai dikumpulkan
            }
            continue

        if current is None:
            continue

        # ── Buang pure branch tail: "SERVICES (TBS)", "BANKING" sendirian ──
        if BRANCH_TAIL_RE.match(line):
            continue

        # ── "BANKING <konten>" → lanjutan description ──
        banking_m = re.match(r"^BANKING\s+(.+)$", line, re.IGNORECASE)
        if banking_m:
            current["description"] += " " + banking_m.group(1).strip()
            current["_branch_done"] = True
            continue

        # ── Baris continuation dimulai waktu ──
        tm = TIME_LINE_RE.match(line)
        if tm:
            rest = tm.group(2).strip()
            if rest:
                branch_part, desc_part = _split_branch_desc(rest)
                if branch_part:
                    current["branch"] += " " + branch_part
                if desc_part:
                    current["description"] += " " + desc_part
                    current["_branch_done"] = True
                elif not desc_part:
                    # Semua kata adalah branch → branch belum selesai
                    pass
            continue

        # ── Baris pure continuation lainnya ──
        # Jika branch belum done, coba pisahkan branch vs desc
        if not current["_branch_done"]:
            branch_part, desc_part = _split_branch_desc(line)
            if branch_part and not desc_part:
                # Seluruh baris adalah bagian branch
                current["branch"] += " " + branch_part
                continue
            elif branch_part and desc_part:
                current["branch"] += " " + branch_part
                current["description"] += " " + desc_part
                current["_branch_done"] = True
                continue
            else:
                # Bukan branch sama sekali → description
                current["_branch_done"] = True

        # Lanjutan description (branch sudah selesai)
        if not re.match(r"^\d+\s+\d{2}/\d{2}/\d{4}", line):
            current["description"] += " " + line

    flush(current)
    return rows


def _split_branch_desc(text: str):
    """
    Dari sebuah teks, pisahkan awalan yang merupakan branch word vs sisanya (desc).
    Hanya kata yang EXCLUSIVELY ada di BRANCH_ONLY_WORDS yang diterima sebagai branch.
    Kata ambigu (BANKING, SERVICES, dll) hanya diterima sebagai branch jika
    diikuti kata branch lain atau akhir string.

    Return: (branch_part, desc_part)
    """
    words = text.split()
    if not words:
        return "", ""

    branch_tokens = []
    i = 0
    while i < len(words):
        w = re.sub(r"[\(\)]", "", words[i]).upper()
        if w in BRANCH_ONLY_WORDS:
            branch_tokens.append(words[i])
            i += 1
        elif w in AMBIGUOUS_BRANCH_WORDS:
            # Terima sebagai branch hanya jika kata berikutnya juga branch word
            next_w = re.sub(r"[\(\)]", "", words[i + 1]).upper() if i + 1 < len(words) else ""
            if next_w in BRANCH_WORDS or (i + 1 >= len(words)):
                branch_tokens.append(words[i])
                i += 1
            else:
                # Bukan branch → semua sisanya adalah desc
                break
        else:
            break

    branch_part = " ".join(branch_tokens)
    desc_part = " ".join(words[i:])
    return branch_part, desc_part


def _normalize_branch(branch: str) -> str:
    b = re.sub(r"\s+", " ", branch).strip().upper()
    if "TRANSACTIONAL" in b or ("DIVISI" in b and "OPERASIONAL" not in b):
        return "DIVISI TRANSACTIONAL BANKING SERVICES (TBS)"
    if "INTERNET" in b:
        return "INTERNET BANKING"
    if "OPERASIONAL" in b:
        return "DIVISI OPERASIONAL"
    if "INTERNAL" in b:
        return "INTERNAL"
    return branch.strip()


def _clean_description(desc: str) -> str:
    desc = re.sub(r"\d{2}/\d{2}/\d{4}", "", desc)
    desc = re.sub(r"\d{2}\.\d{2}\.\d{2}", "", desc)
    desc = re.sub(r"\b[\d,]{4,}\.\d{2}\b", "", desc)
    desc = re.sub(r"\s+[DC]\s*$", "", desc)
    desc = re.sub(r"\s+", " ", desc)
    return desc.strip()
