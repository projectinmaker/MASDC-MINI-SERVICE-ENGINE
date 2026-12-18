# ============================================
# BUPOT PAJAK CONVERTER — Flask Mini Service
# Port 5002 | No auth (handled by Next.js proxy)
# ============================================

from flask import Flask, request, send_file, jsonify
import os
import uuid
import json
import time
import threading
import shutil
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from logging.handlers import RotatingFileHandler
import logging
from bupot_parser_injurnal import process_bupot_pdf, process_bupot_pdf_keluaran

# ============================================
# BASE DIRECTORY
# ============================================

BASE_DIR = os.path.abspath(os.path.dirname(__file__))

# ============================================
# KONFIGURASI FOLDER (ABSOLUTE PATH)
# ============================================

USERS_FOLDER = os.path.join(BASE_DIR, "users")
LOG_FOLDER = os.path.join(BASE_DIR, "logs")
JOBS_FOLDER = os.path.join(BASE_DIR, "jobs")

os.makedirs(USERS_FOLDER, exist_ok=True)
os.makedirs(LOG_FOLDER, exist_ok=True)
os.makedirs(JOBS_FOLDER, exist_ok=True)

LOG_FILE = os.path.join(LOG_FOLDER, "app.log")

# ============================================
# KONFIGURASI AUTO-CLEANUP
# ============================================

CLEANUP_UPLOAD_SECONDS = 10 * 60  # 10 menit
CLEANUP_OUTPUT_SECONDS = 60 * 60  # 1 jam
CLEANUP_JOB_SECONDS = 2 * 60 * 60  # 2 jam

# ============================================
# INISIALISASI FLASK APP
# ============================================

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024

# ============================================
# KONFIGURASI LOGGING
# ============================================

file_handler = RotatingFileHandler(LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=3)
file_handler.setLevel(logging.INFO)
file_handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
app.logger.addHandler(file_handler)
app.logger.setLevel(logging.INFO)

# ============================================
# COLUMN ORDER — Sheet 1: Data Bukpot (raw)
# ============================================

ORDERED_COLUMNS = [
    "nomor_bupot",
    "masa_pajak",
    "sifat_pemotongan",
    "status_bukti",
    "npwp_wp_dipotong",
    "nama_wp_dipotong",
    "nomor_wp_dipotong",
    "jenis_fasilitas",
    "jenis_pph",
    "kode_obyek_pajak",
    "obyek_pajak",
    "penghasilan_bruto",
    "dpp",
    "tarif",
    "pph",
    "jenis_dokumen",
    "tanggal_dokumen",
    "nomor_dokumen",
    "npwp_wp_pemotong",
    "nomor_wp_pemotong",
    "nama_wp_pemotong",
    "tanggal",
    "nama_penandatangan",
]

# ============================================
# COLUMN ORDER — Sheet 2: Jurnal
# ============================================

JURNAL_COLUMNS = [
    "NO",
    "NAMA LAWAN TRANSAKSI",
    "NPWP",
    "Masa",
    "Status",
    "KOP",
    "DPP",
    "Jenis Dok. Referensi",
    "Nomor Dok. Referensi",
    "No Bukpot",
    "Tanggal Dok. Referensi",
    "Tanggal Pemotongan",
    "PPh 23",
    "Objek Pajak",
    "Jenis PPh",
]

JURNAL_COLUMNS_KELUARAN = [
    "NO",
    "NAMA LAWAN TRANSAKSI",
    "NPWP",
    "Masa",
    "Status",
    "KOP",
    "DPP",
    "Jenis Dok. Referensi",
    "Nomor Dok. Referensi",
    "No Bukpot",
    "Tanggal Dok. Referensi",
    "Tanggal Pemotongan",
    "PPh 23",
    "Objek Pajak",
    "Jenis PPh",
]

# ============================================
# HELPER — styling sheets
# ============================================


def style_jurnal_keluaran_sheet(ws, nama_perusahaan: str = "", tahun: str = ""):
    HEADER_GRAY = "D0D0D0"
    BLACK = "000000"
    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.insert_rows(1, amount=3)

    c1 = ws.cell(row=1, column=1, value=nama_perusahaan)
    c1.font = Font(bold=True, size=11)

    c2 = ws.cell(row=2, column=1, value="REKAP PPh UNIFIKASI KELUARAN")
    c2.font = Font(bold=True, size=11)

    c3 = ws.cell(row=3, column=1, value=tahun)
    c3.font = Font(bold=True, size=11)

    for col_idx, col_name in enumerate(JURNAL_COLUMNS_KELUARAN, start=1):
        cell = ws.cell(row=4, column=col_idx, value=col_name)
        cell.font = Font(bold=True, color=BLACK, size=10)
        cell.fill = PatternFill("solid", fgColor=HEADER_GRAY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all

    ws.row_dimensions[4].height = 30

    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
        for cell in row:
            cell.border = border_all
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.font = Font(size=10)
            if cell.column in (7, 13):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if cell.value is not None:
                    cell.number_format = "#,##0"
            if cell.column == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[cell.row].height = 18  # type: ignore

    col_widths = {
        1: 5, 2: 30, 3: 20, 4: 10, 5: 10, 6: 12, 7: 18,
        8: 18, 9: 20, 10: 14, 11: 20, 12: 20, 13: 15,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A5"


def style_jurnal_sheet(ws, nama_perusahaan: str = "", tahun: str = ""):
    HEADER_LGIHT_GREEN = "D0D0D0"
    BLACK = "000000"

    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, col_name in enumerate(JURNAL_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = Font(bold=True, color=BLACK, size=10)
        cell.fill = PatternFill("solid", fgColor=HEADER_LGIHT_GREEN)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all

    ws.row_dimensions[4].height = 30

    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
        for cell in row:
            cell.border = border_all
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.font = Font(size=10)

            if cell.column in (7, 13):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if cell.value is not None:
                    cell.number_format = "#,##0"

            if cell.column == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[cell.row].height = 18  # type: ignore

    col_widths = {
        1: 5, 2: 30, 3: 20, 4: 10, 5: 10, 6: 12, 7: 18,
        8: 18, 9: 20, 10: 14, 11: 20, 12: 20, 13: 15,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"


def style_raw_sheet(ws):
    WHITE = "FFFFFF"
    DARK_GRAY = "404040"
    thin = Side(style="thin", color="CCCCCC")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.font = Font(bold=True, color=WHITE, size=10)
        cell.fill = PatternFill("solid", fgColor=DARK_GRAY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all

    ws.row_dimensions[1].height = 28

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = border_all
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.font = Font(size=10)
        ws.row_dimensions[cell.row].height = 16  # type: ignore

    for col in ws.columns:
        max_len = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    ws.freeze_panes = "A2"


# ============================================
# JOB STORE — berbasis file JSON
# ============================================


def job_path(job_id: str) -> str:
    return os.path.join(JOBS_FOLDER, f"{job_id}.json")


def job_write(job_id: str, data: dict):
    tmp = job_path(job_id) + ".tmp"
    with open(tmp, "w") as f:
        json.dump(data, f)
    os.replace(tmp, job_path(job_id))


def job_read(job_id: str) -> dict | None:
    path = job_path(job_id)
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r") as f:
            return json.load(f)
    except Exception:
        return None


# ============================================
# HELPER FUNCTIONS
# ============================================


def get_user_folders(user_id: str, job_id: str):
    user_root = os.path.join(USERS_FOLDER, user_id)
    upload_dir = os.path.join(user_root, "upload", job_id)
    output_dir = os.path.join(user_root, "output")
    os.makedirs(upload_dir, exist_ok=True)
    os.makedirs(output_dir, exist_ok=True)
    return upload_dir, output_dir


def short_uuid() -> str:
    return uuid.uuid4().hex[:8]


# ============================================
# AUTO-CLEANUP
# ============================================


def auto_cleanup():
    while True:
        time.sleep(15 * 60)
        now = time.time()

        try:
            for user_id in os.listdir(USERS_FOLDER):
                upload_root = os.path.join(USERS_FOLDER, user_id, "upload")
                if not os.path.isdir(upload_root):
                    continue
                for job_folder in os.listdir(upload_root):
                    job_upload_path = os.path.join(upload_root, job_folder)
                    if os.path.isdir(job_upload_path):
                        age = now - os.path.getmtime(job_upload_path)
                        if age > CLEANUP_UPLOAD_SECONDS:
                            shutil.rmtree(job_upload_path, ignore_errors=True)
                            app.logger.info(f"[cleanup] Folder upload dihapus: {job_upload_path}")
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup upload: {e}")

        try:
            for user_id in os.listdir(USERS_FOLDER):
                output_dir = os.path.join(USERS_FOLDER, user_id, "output")
                if not os.path.isdir(output_dir):
                    continue
                for filename in os.listdir(output_dir):
                    file_path = os.path.join(output_dir, filename)
                    if os.path.isfile(file_path):
                        age = now - os.path.getmtime(file_path)
                        if age > CLEANUP_OUTPUT_SECONDS:
                            os.remove(file_path)
                            app.logger.info(f"[cleanup] Output dihapus: {file_path}")
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup output: {e}")

        try:
            for filename in os.listdir(JOBS_FOLDER):
                if not filename.endswith(".json"):
                    continue
                file_path = os.path.join(JOBS_FOLDER, filename)
                age = now - os.path.getmtime(file_path)
                if age > CLEANUP_JOB_SECONDS:
                    os.remove(file_path)
                    app.logger.info(f"[cleanup] Job JSON dihapus: {filename}")
                elif age > CLEANUP_OUTPUT_SECONDS:
                    job = job_read(filename[:-5])
                    if job and job.get("status") == "done":
                        job["status"] = "expired"
                        job["message"] = "File sudah kedaluwarsa, silakan convert ulang."
                        job_write(filename[:-5], job)
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup jobs: {e}")


cleanup_thread = threading.Thread(target=auto_cleanup, daemon=True)
cleanup_thread.start()


# ============================================
# BACKGROUND WORKER
# ============================================


def run_conversion(job_id: str, upload_folder: str, output_folder: str, mode: str = "convert"):
    is_keluaran = mode in ("keluaran", "keluaran_jurnal")
    include_jurnal = mode in ("jurnal", "keluaran_jurnal")
    only_jurnal = mode in ("jurnal", "keluaran_jurnal")

    try:
        uid = short_uuid()
        suffix = {
            "jurnal": "_jurnal_masukan",
            "keluaran": "_kluar",
            "keluaran_jurnal": "_jurnal_keluaran",
        }.get(mode, "")
        filename = f"hasil_bukpot{suffix}_{uid}.xlsx"
        output_file = os.path.join(output_folder, filename)

        all_raw = []
        all_jurnal = []

        pdf_files = [f for f in os.listdir(upload_folder) if f.lower().endswith(".pdf")]
        app.logger.info(f"[{job_id}] Proses convert dimulai ({len(pdf_files)} file, mode={mode})")

        for pdf_filename in pdf_files:
            pdf_path = os.path.join(upload_folder, pdf_filename)
            try:
                parser = process_bupot_pdf_keluaran if is_keluaran else process_bupot_pdf
                df_raw, df_jrn = parser(pdf_path, include_jurnal=include_jurnal)
                if df_raw is not None and not df_raw.empty:
                    df_raw = df_raw.reindex(columns=ORDERED_COLUMNS)
                    all_raw.append(df_raw)
                if include_jurnal and df_jrn is not None and not df_jrn.empty:
                    all_jurnal.append(df_jrn)
            except Exception as e:
                app.logger.error(f"[{job_id}] Error processing {pdf_filename}: {e}")
                continue

        if not all_raw:
            job_write(job_id, {"status": "error", "message": "Tidak ada data berhasil diproses dari PDF yang diupload"})
            return

        # Gabung semua
        final_raw = pd.concat(all_raw, ignore_index=True)
        for col in final_raw.columns:
            if pd.api.types.is_datetime64_any_dtype(final_raw[col]):
                final_raw[col] = final_raw[col].dt.date

        # Tulis ke Excel
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            if not only_jurnal:
                final_raw.to_excel(writer, sheet_name="Data Bukpot", index=False)

            if include_jurnal and all_jurnal:
                final_jurnal = pd.concat(all_jurnal, ignore_index=True)
                final_jurnal["NO"] = range(1, len(final_jurnal) + 1)
                if is_keluaran:
                    final_jurnal = final_jurnal.reindex(columns=JURNAL_COLUMNS_KELUARAN)
                    sheet_jurnal = "Jurnal Perhit PPh 23 KLR"
                else:
                    final_jurnal = final_jurnal.reindex(columns=JURNAL_COLUMNS)
                    sheet_jurnal = "Jurnal Perhit PPh 23 MSK"
                for col in ["Tanggal Dok. Referensi", "Tanggal Pemotongan"]:
                    if col in final_jurnal.columns and pd.api.types.is_datetime64_any_dtype(
                        final_jurnal[col]
                    ):
                        final_jurnal[col] = final_jurnal[col].dt.date
                final_jurnal.to_excel(writer, sheet_name=sheet_jurnal, index=False)
                writer.book.properties.creator = "MAS-Digital"

        # Styling via openpyxl
        wb = load_workbook(output_file)
        if not only_jurnal:
            style_raw_sheet(wb["Data Bukpot"])
        if include_jurnal and all_jurnal:
            _nama = ""
            _tahun = ""
            if not final_jurnal.empty and "Masa" in final_jurnal.columns:
                _masa = str(final_jurnal["Masa"].iloc[0] or "")
                _tahun = _masa.split("-")[-1] if "-" in _masa else _masa
            if is_keluaran and "Jurnal Perhit PPh 23 KLR" in wb.sheetnames:
                if "nama_wp_pemotong" in final_raw.columns and not final_raw.empty:
                    _nama = str(final_raw["nama_wp_pemotong"].iloc[0] or "")
                style_jurnal_keluaran_sheet(
                    wb["Jurnal Perhit PPh 23 KLR"], nama_perusahaan=_nama, tahun=_tahun
                )
            elif not is_keluaran and "Jurnal Perhit PPh 23 MSK" in wb.sheetnames:
                style_jurnal_sheet(wb["Jurnal Perhit PPh 23 MSK"])
        wb.properties.creator = "MAS-Digital"
        wb.save(output_file)

        app.logger.info(f"[{job_id}] Proses convert selesai")

        time.sleep(0.3)
        try:
            os.sync()
        except AttributeError:
            pass

        if not os.path.exists(output_file):
            job_write(job_id, {"status": "error", "message": "File output tidak ditemukan"})
            return

        if os.path.getsize(output_file) == 0:
            job_write(job_id, {"status": "error", "message": "File output kosong / corrupt"})
            return

        app.logger.info(
            f"[{job_id}] File siap | Size: {os.path.getsize(output_file)} bytes | Nama: {filename}"
        )

        shutil.rmtree(upload_folder, ignore_errors=True)

        job_write(
            job_id,
            {
                "status": "done",
                "output_path": output_file,
                "download_name": filename,
                "message": "Konversi berhasil",
            },
        )

    except Exception as e:
        job_write(job_id, {"status": "error", "message": f"Kesalahan sistem: {str(e)}"})
        app.logger.error(f"[{job_id}] Error konversi: {str(e)}")


# ============================================
# ROUTE UPLOAD — menerima file PDF dan mode
# ============================================


@app.route("/upload", methods=["POST"])
def upload():
    client_ip = request.remote_addr
    app.logger.info(f"Upload request from IP: {client_ip}")

    user_id = request.form.get("user_id", short_uuid())
    job_id = short_uuid()
    upload_folder, output_folder = get_user_folders(user_id, job_id)

    mode = request.form.get("mode", "convert")
    if mode not in ("convert", "jurnal", "keluaran_jurnal"):
        mode = "convert"

    job_write(
        job_id,
        {
            "status": "processing",
            "output_path": None,
            "download_name": None,
            "message": "",
        },
    )

    files = request.files.getlist("pdf_files")
    if not files or files[0].filename == "":
        job_write(job_id, {"status": "error", "message": "File tidak ditemukan"})
        app.logger.warning(f"[{job_id}] Tidak ada file diupload")
        return jsonify({"data": {"job_id": job_id}}), 202

    # Validasi PDF
    for file in files:
        if file.filename and not file.filename.lower().endswith(".pdf"):
            return (
                jsonify(
                    {
                        "success": False,
                        "error": f"File '{file.filename}' ditolak. Hanya file .pdf yang diizinkan."
                    }
                ),
                400,
            )

    try:
        saved_files = 0
        for file in files:
            if file and file.filename.lower().endswith(".pdf"):
                save_path = os.path.join(upload_folder, f"{uuid.uuid4().hex}.pdf")
                file.save(save_path)
                saved_files += 1

        if saved_files == 0:
            job_write(job_id, {"status": "error", "message": "File harus PDF"})
            app.logger.warning(f"[{job_id}] Tidak ada PDF valid")
            return jsonify({"data": {"job_id": job_id}}), 202

        app.logger.info(f"[{job_id}] Total PDF diterima: {saved_files} | mode: {mode}")

        t = threading.Thread(
            target=run_conversion,
            args=(job_id, upload_folder, output_folder, mode),
            daemon=True,
        )
        t.start()

        return jsonify({"data": {"job_id": job_id}}), 202

    except Exception as e:
        job_write(job_id, {"status": "error", "message": f"Kesalahan sistem: {str(e)}"})
        app.logger.error(f"[{job_id}] Error upload: {str(e)}")
        return jsonify({"data": {"job_id": job_id}}), 202


# ============================================
# ROUTE STATUS — polling status job
# ============================================


@app.route("/status/<job_id>", methods=["GET"])
def job_status(job_id: str):
    job = job_read(job_id)
    if not job:
        return jsonify({"success": False, "error": "Job tidak ditemukan"}), 404
    return jsonify({
        "data": {
            "status": job["status"],
            "download_name": job.get("download_name"),
            "message": job.get("message", ""),
        }
    })


# ============================================
# ROUTE DOWNLOAD — download file hasil
# ============================================


@app.route("/download/<job_id>", methods=["GET"])
def download_file(job_id: str):
    job = job_read(job_id)

    if not job:
        return jsonify({"success": False, "error": "File tidak tersedia"}), 404

    if job["status"] == "expired":
        return jsonify({"success": False, "error": "File sudah kedaluwarsa, silakan convert ulang."}), 410

    if job["status"] != "done":
        return jsonify({"success": False, "error": "File tidak tersedia"}), 404

    output_file = job["output_path"]
    download_name = job["download_name"]

    if not os.path.exists(output_file):
        return jsonify({"success": False, "error": "File sudah kedaluwarsa, silakan convert ulang."}), 410

    return send_file(
        output_file,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        conditional=False,
        max_age=0,
    )


# ============================================
# DEVELOPMENT MODE
# ============================================

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5002, debug=True)