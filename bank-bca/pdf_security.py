import pikepdf


def is_pdf_password_protected(pdf_path: str) -> bool:
    try:
        with pikepdf.open(pdf_path):
            return False
    except pikepdf._qpdf.PasswordError:
        return True


def unlock_pdf(input_pdf: str, password: str, output_pdf: str):
    with pikepdf.open(input_pdf, password=password) as pdf:
        pdf.save(output_pdf)
