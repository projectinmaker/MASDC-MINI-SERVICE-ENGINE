import pdfplumber


def extract_text_lines(pdf_path: str):

    lines = []

    with pdfplumber.open(pdf_path) as pdf:

        for page in pdf.pages:

            text = page.extract_text()

            if not text:
                continue

            page_lines = text.split("\n")

            for line in page_lines:

                line = line.strip()

                if line:
                    lines.append(line)

    return lines
