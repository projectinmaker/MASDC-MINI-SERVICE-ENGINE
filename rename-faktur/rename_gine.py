import os
import re
import pdfplumber
from datetime import datetime


def extract_faktur_data(pdf_path):
    text = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"

    # =========================
    # NO FAKTUR (RESMI DJP)
    # =========================
    no_faktur = "UNKNOWN"

    faktur_label = re.search(
        r"Kode\s+dan\s+Nomor\s+Seri\s+Faktur\s+Pajak\s*:\s*([0-9]+)",
        text,
        re.IGNORECASE,
    )

    if faktur_label:
        no_faktur = faktur_label.group(1)

    # =========================
    # TANGGAL
    # =========================
    tanggal = "00-00-00"

    # format angka - hanya ambil jika format DD/MM/YYYY atau DD-MM-YYYY yang valid
    date_numeric = re.search(r"\b(\d{2})[\/\-](\d{2})[\/\-](\d{4})\b", text)
    if date_numeric:
        d, m, y = date_numeric.groups()
        if 1 <= int(m) <= 12 and 1 <= int(d) <= 31 and int(y) >= 2000:
            tanggal = f"{d}{m}{y[2:]}"
            return tanggal, no_faktur

    # format teks (FAKTUR PAJAK)
    bulan_map = {
        "januari": "01",
        "februari": "02",
        "maret": "03",
        "april": "04",
        "mei": "05",
        "juni": "06",
        "juli": "07",
        "agustus": "08",
        "september": "09",
        "oktober": "10",
        "november": "11",
        "desember": "12",
    }

    # versi 5 - fix bug KAB. / prefix kota selain KOTA
    idx = text.lower().find("ditandatangani secara elektronik")
    if idx != -1:
        bottom = text[max(0, idx - 300) : idx]
        date_text = re.search(
            r"\b(\d{1,2})\s+(Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember)\s+(\d{4})\b",
            bottom,
            re.IGNORECASE,
        )
    else:
        date_text = None

    if date_text:
        d, bulan, y = date_text.groups()
        m = bulan_map[bulan.lower()]
        tanggal = f"{d}{m}{y[2:]}"

    return tanggal, no_faktur


def rename_faktur_pdf(input_folder, output_folder, jenis_faktur, perusahaan):
    os.makedirs(output_folder, exist_ok=True)

    hasil = []
    gagal = []

    for filename in os.listdir(input_folder):
        if not filename.lower().endswith(".pdf"):
            continue

        src = os.path.join(input_folder, filename)

        try:
            tanggal, no_faktur = extract_faktur_data(src)

            new_name = f"{tanggal}-{jenis_faktur}-" f"{no_faktur}_{perusahaan}.pdf"

            dst = os.path.join(output_folder, new_name)

            if os.path.exists(dst):
                base, ext = os.path.splitext(new_name)
                counter = 1
                while os.path.exists(dst):
                    new_name = f"{base}_dup{counter}{ext}"
                    dst = os.path.join(output_folder, new_name)
                    counter += 1
                gagal.append(f"Nomor faktur {no_faktur} terdeteksi duplikat (cek file dengan akhiran _dup{counter - 1} di hasil ZIP)")

            os.rename(src, dst)
            hasil.append(new_name)
        except Exception:
            gagal.append(filename)

    return hasil, gagal