import pdfplumber
import re


def extract_full_text(pdf_path: str) -> str:
    """
    Extract all text from all pages
    """
    full_text = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                full_text.append(text)

    return "\n".join(full_text)


def clean_pdf_text(text: str) -> str:
    """
    Remove unwanted repeated footer/header text
    """
    # Remove Page X of
    text = re.sub(r"Page \d+ of.*", "", text)

    # Remove Kopra link
    text = re.sub(r"https://koprabymandiri\.com/contact-us", "", text)

    # Remove Account Statement header repeats
    text = re.sub(r"Account Statement.*?Created.*?\n", "", text, flags=re.DOTALL)

    return text.strip()
