import os
import subprocess
from pikepdf import Pdf, PasswordError


# =========================
# PASSWORD CHECK
# =========================
def is_pdf_password_protected(pdf_path):
    try:
        Pdf.open(pdf_path)
        return False
    except PasswordError:
        return True


def unlock_pdf(pdf_path, password, output_path):
    pdf = Pdf.open(pdf_path, password=password)
    pdf.save(output_path)


# =========================
# GHOSTSCRIPT REPAIR
# =========================
def repair_pdf(pdf_path):
    """
    Repair PDF menggunakan Ghostscript
    hasil repair selalu masuk folder repaired/
    tidak overwrite file lama
    """

    repaired_dir = "repaired"
    os.makedirs(repaired_dir, exist_ok=True)

    repaired_path = os.path.join(repaired_dir, f"repaired_{os.path.basename(pdf_path)}")

    # kalau file sudah pernah direpair → pakai yang lama
    if os.path.exists(repaired_path):
        return repaired_path

    subprocess.run(
        [
            "gs",
            "-o",
            repaired_path,
            "-sDEVICE=pdfwrite",
            "-dPDFSETTINGS=/prepress",
            pdf_path,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    return repaired_path if os.path.exists(repaired_path) else pdf_path
