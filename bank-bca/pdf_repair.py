import subprocess
import os


def repair_pdf(pdf_path: str) -> str:
    repaired_path = pdf_path.replace(".pdf", "_repaired.pdf")

    subprocess.run(
        [
            "qpdf",
            "--linearize",
            pdf_path,
            repaired_path,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    return repaired_path if os.path.exists(repaired_path) else pdf_path
