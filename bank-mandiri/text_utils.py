import re

MONTH_MAP = {
    "Jan": "01",
    "Feb": "02",
    "Mar": "03",
    "Apr": "04",
    "May": "05",
    "Jun": "06",
    "Jul": "07",
    "Aug": "08",
    "Sep": "09",
    "Oct": "10",
    "Nov": "11",
    "Dec": "12",
}


def clean_amount(value: str) -> float:
    """
    Convert string amount like '7,360,000.00'
    into float 7360000.00
    """
    if not value:
        return 0.0
    value = value.replace(",", "").strip()
    return float(value)


def format_date(raw_date: str) -> str:
    """
    Convert '01 Mar 2025,' into '01-03-2025'
    """
    raw_date = raw_date.replace(",", "").strip()
    parts = raw_date.split()

    if len(parts) < 3:
        return raw_date

    day = parts[0]
    month = MONTH_MAP.get(parts[1], "01")
    year = parts[2]

    return f"{day}/{month}/{year}"  # default nya pakai dash


def clean_remark(text: str) -> str:
    """
    Merge multiline remark into single clean line
    """
    lines = text.split("\n")
    cleaned = [line.strip() for line in lines if line.strip()]
    return " ".join(cleaned)
