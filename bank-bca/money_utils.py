import re


# =========================
# REGEX CHECKER
# =========================


def has_two_monetary_amounts(text):
    return len(re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}", text)) >= 2


def has_one_monetary_amount(text):
    return len(re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}", text)) == 1


def has_monetary_amount_followed_by_db(text):
    amounts = re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}", text)
    if not amounts:
        return False
    return bool(re.search(rf"{amounts[0]}\s*DB", text))


def get_first_monetary_amount(text):
    match = re.search(r"-?\d{1,3}(?:,\d{3})*\.\d{2}", text)
    return match.group(0) if match else None


def get_last_monetary_amount(text):
    matches = re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}", text)
    return matches[-1] if matches else None
