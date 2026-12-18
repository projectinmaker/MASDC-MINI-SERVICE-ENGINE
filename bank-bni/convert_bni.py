from pdf_utils import extract_text_from_pdf
from text_utils import normalize_text, remove_repeated_headers
from parse_bni import parse_bni_text


def process_bni_pdf(pdf_path):
    """
    Main processor BNI:
    PDF → Text → Clean → Parse → Return structured rows
    """

    # 1️⃣ Extract raw text
    raw_text = extract_text_from_pdf(pdf_path)

    # 2️⃣ Normalize text
    cleaned_text = normalize_text(raw_text)

    # 3️⃣ Remove repeated headers
    cleaned_text = remove_repeated_headers(cleaned_text)

    # 4️⃣ Parse structured data
    rows = parse_bni_text(cleaned_text)

    return rows
