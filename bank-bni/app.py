# ============================================
# MUTASI BNI CONVERTER — Flask Mini Service
# Port 5006 | No auth (handled by Next.js proxy)
# ============================================

from flask import Flask, request, send_file, jsonify, render_template
import os
import uuid
import json
import time
import shutil
import logging
import threading
import pandas as pd
from logging.handlers import RotatingFileHandler
from werkzeug.utils import secure_filename

from pdf_utils import extract_text_from_pdf
from parse_bni2 import parse_bni_text

# ============================================
# BASE DIRECTORY
# ============================================

BASE_DIR = os.path.abspath(os.path.dirname(__file__))

# ============================================
# KONFIGURASI FOLDER
# ============================================

USERS_FOLDER = os.path.join(BASE_DIR, "users")
LOG_FOLDER = os.path.join(BASE_DIR, "logs")
JOBS_FOLDER = os.path.join(BASE_DIR, "jobs")

os.makedirs(USERS_FOLDER, exist_ok=True)
os.makedirs(LOG_FOLDER, exist_ok=True)
os.makedirs(JOBS_FOLDER, exist_ok=True)

LOG_FILE = os.path.join(LOG_FOLDER, "mutasi_bni.log")

# ============================================
# KONFIGURASI AUTO-CLEANUP
# ============================================

CLEANUP_UPLOAD_SECONDS = 10 * 60  # 10 menit
CLEANUP_OUTPUT_SECONDS = 60 * 60  # 1 jam
CLEANUP_JOB_SECONDS = 2 * 60 * 60  # 2 jam

ALLOWED_EXTENSIONS = {"pdf"}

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
# JOB STORE — berbasis file JSON
# ============================================


def job_path(job_id: str) -> str:
    return os.path.join(JOBS_FOLDER, f"{job_id}.json")


def job_write(job_id: str, data: dict):
    """Tulis status job ke file JSON (atomic via rename)."""
    tmp = job_path(job_id) + ".tmp"
    with open(tmp, "w") as f:
        json.dump(data, f)
    os.replace(tmp, job_path(job_id))


def job_read(job_id: str) -> dict | None:
    """Baca status job dari file JSON."""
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
    """Folder upload per job, output per user."""
    user_root = os.path.join(USERS_FOLDER, user_id)
    upload_dir = os.path.join(user_root, "upload", job_id)
    output_dir = os.path.join(user_root, "output")
    os.makedirs(upload_dir, exist_ok=True)
    os.makedirs(output_dir, exist_ok=True)
    return upload_dir, output_dir


def short_uuid() -> str:
    return uuid.uuid4().hex[:8]


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


# ============================================
# AUTO-CLEANUP — berjalan di background thread
# ============================================


def auto_cleanup():
    while True:
        time.sleep(15 * 60)  # jalankan setiap 15 menit
        now = time.time()

        # 1️⃣ Cleanup folder upload per job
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

        # 2️⃣ Cleanup file output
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

        # 3️⃣ Cleanup file job JSON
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
# BACKGROUND WORKER — konversi jalan di thread terpisah
# Logika parsing per-file dipertahankan persis dari versi lama:
# - File ke-1: ambil semua row termasuk header
# - File ke-2 dst: skip row pertama (header) agar tidak duplikat
# ============================================


def run_conversion(
    job_id: str, upload_folder: str, output_folder: str, saved_files: list, user_ip: str
):
    """Jalankan parsing & konversi mutasi BNI di background thread."""
    start_time = time.time()
    all_rows = []

    try:
        app.logger.info(
            f"[{job_id}] Proses convert dimulai ({len(saved_files)} file) | IP: {user_ip}"
        )

        for idx, pdf_path in enumerate(saved_files):
            try:
                text = extract_text_from_pdf(pdf_path)
                rows = parse_bni_text(text)

                if len(rows) > 1:
                    if idx == 0:
                        all_rows.extend(rows)  # file pertama: semua row + header
                    else:
                        all_rows.extend(rows[1:])  # file berikutnya: skip header
            except Exception as e:
                app.logger.error(f"[{job_id}] Error parsing {pdf_path}: {e}")
                continue

        if not all_rows:
            job_write(job_id, {"status": "error", "message": "Tidak ada transaksi ditemukan"})
            app.logger.warning(f"[{job_id}] Tidak ada transaksi ditemukan")
            return

        df = pd.DataFrame(all_rows)

        uid = short_uuid()
        filename = f"mutasi_bni_{uid}.xlsx"
        output_file = os.path.join(output_folder, filename)

        df.to_excel(output_file, index=False)

        # Flush filesystem
        time.sleep(0.3)
        try:
            os.sync()
        except AttributeError:
            pass

        # Validasi output
        if not os.path.exists(output_file):
            job_write(job_id, {"status": "error", "message": "File Excel gagal dibuat"})
            app.logger.error(f"[{job_id}] Output tidak ada setelah konversi")
            return

        if os.path.getsize(output_file) == 0:
            job_write(job_id, {"status": "error", "message": "File output kosong / corrupt"})
            app.logger.error(f"[{job_id}] Output kosong")
            return

        duration = time.time() - start_time
        app.logger.info(
            f"[{job_id}] SUCCESS | {len(all_rows)} transaksi | {duration:.2f}s | Nama: {filename}"
        )

        # Bersihkan folder upload job ini
        shutil.rmtree(upload_folder, ignore_errors=True)

        # Tandai job selesai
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
        job_write(job_id, {"status": "error", "message": "Terjadi kesalahan server"})
        app.logger.error(f"[{job_id}] ERROR - {str(e)}")


# ============================================
# ROUTE UTAMA — GET: tampilkan form | POST: proses
# ============================================


@app.route("/", methods=["GET", "POST"])
def mutasi_bni():
    if request.method == "GET":
        return render_template("index.html")

    user_ip = request.headers.get("X-Forwarded-For", request.remote_addr)

    if "files" not in request.files:
        app.logger.warning(f"{user_ip} - Tidak ada file dikirim")
        return jsonify({"error": "Tidak ada file dikirim"}), 400

    files = request.files.getlist("files")

    if not files or files[0].filename == "":
        app.logger.warning(f"{user_ip} - File kosong")
        return jsonify({"error": "File tidak boleh kosong"}), 400

    # Validasi format sebelum simpan
    for file in files:
        if not allowed_file(file.filename):
            app.logger.warning(f"{user_ip} - Format bukan PDF: {file.filename}")
            return jsonify({"error": "Format file harus PDF"}), 400

    user_id = request.form.get("user_id", short_uuid())

    job_id = short_uuid()
    upload_folder, output_folder = get_user_folders(user_id, job_id)

    job_write(
        job_id, {"status": "processing", "output_path": None, "download_name": None, "message": ""}
    )

    try:
        saved_files = []
        for file in files:
            filename = secure_filename(str(uuid.uuid4()) + ".pdf")
            pdf_path = os.path.join(upload_folder, filename)
            file.save(pdf_path)
            saved_files.append(pdf_path)

            file_size = os.path.getsize(pdf_path) / (1024 * 1024)
            app.logger.info(f"[{job_id}] File disimpan: {filename} ({file_size:.2f} MB)")

        app.logger.info(f"[{job_id}] Total {len(saved_files)} file diterima | IP: {user_ip}")

        # Jalankan konversi di background thread
        t = threading.Thread(
            target=run_conversion,
            args=(job_id, upload_folder, output_folder, saved_files, user_ip),
            daemon=True,
        )
        t.start()

        return jsonify({"job_id": job_id}), 202

    except Exception as e:
        job_write(job_id, {"status": "error", "message": f"Kesalahan sistem: {str(e)}"})
        app.logger.error(f"[{job_id}] Error upload: {str(e)}")
        return jsonify({"job_id": job_id}), 202


# ============================================
# ROUTE POLLING — cek status job
# ============================================


@app.route("/status/<job_id>", methods=["GET"])
def job_status(job_id: str):
    job = job_read(job_id)
    if not job:
        return jsonify({"status": "not_found"}), 404
    return jsonify(
        {
            "status": job["status"],
            "download_name": job.get("download_name"),
            "message": job.get("message", ""),
        }
    )


# ============================================
# ROUTE DOWNLOAD — ambil file hasil konversi
# ============================================


@app.route("/download/<job_id>", methods=["GET"])
def download_file(job_id: str):
    job = job_read(job_id)

    if not job:
        return "File tidak tersedia", 404

    if job["status"] == "expired":
        return "File sudah kedaluwarsa, silakan convert ulang.", 410

    if job["status"] != "done":
        return "File tidak tersedia", 404

    output_file = job["output_path"]
    download_name = job["download_name"]

    if not os.path.exists(output_file):
        return "File sudah kedaluwarsa, silakan convert ulang.", 410

    return send_file(
        output_file,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        conditional=False,
        max_age=0,
    )


# ============================================
# ERROR HANDLER
# ============================================


@app.errorhandler(413)
def too_large(e):
    app.logger.warning("Upload melebihi 200MB")
    return jsonify({"error": "Ukuran file melebihi 200MB"}), 413


# ============================================
# DEVELOPMENT MODE
# ============================================

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5006, debug=True)
