import re


def normalize_text(text):
    """
    Clean double spaces and normalize line breaks
    """
    text = re.sub(r"\r", "\n", text)
    text = re.sub(r"\n+", "\n", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def remove_repeated_headers(text):
    """
    Remove repeated BNI header block on each page
    """
    text = re.sub(
        r"TRANSACTION INQUIRY.*?No\. Post Date Branch Journal No\. Description Amount Db/Cr Balance",
        "",
        text,
        flags=re.DOTALL | re.IGNORECASE,
    )

    return text
