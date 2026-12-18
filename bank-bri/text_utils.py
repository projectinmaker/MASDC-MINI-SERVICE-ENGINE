import re
from datetime import datetime


def clean_amount(value):
    """
    Membersihkan angka uang dari format bank
    contoh:
    2,435,386,660.40 -> 2435386660.40
    """
    if not value:
        return 0

    value = str(value)

    value = value.replace(",", "")
    value = value.strip()

    try:
        return float(value)
    except:
        return 0


def format_date(date_str):
    """
    Mengubah tanggal BRI:
    13/01/25 -> 13/01/2025
    """

    if not date_str:
        return ""

    try:
        dt = datetime.strptime(date_str[:8], "%d/%m/%y")
        return dt.strftime("%d/%m/%Y")
    except:
        return date_str


def normalize_text(text):
    """
    Menghapus spasi berlebih
    """
    if not text:
        return ""

    text = re.sub(r"\s+", " ", text)

    return text.strip()
