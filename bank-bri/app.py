# ============================================
# MUTASI BRI CONVERTER — Flask Mini Service
# Port 5007 | No auth (handled by Next.js proxy)
# ============================================

import os
import uuid
import json
import time
import shutil
import logging
import threading
from logging.handlers import RotatingFileHandler
from flask import Flask, render_template, request, send_file, jsonify

from convert_bri import convert_bri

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


def get_user_id():
    """Placeholder — user_id sekarang dikirim dari request.form."""
    return None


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
# convert_bri menerima list path PDF dan output dir,
# dikembalikan path file Excel hasil konversi
# ============================================


def run_conversion(job_id: str, upload_folder: str, output_folder: str, pdf_files: list):
    """Jalankan konversi mutasi BRI di background thread."""
    try:
        app.logger.info(f"[{job_id}] Proses convert dimulai ({len(pdf_files)} file)")

        excel_file = convert_bri(pdf_files, output_folder)

        app.logger.info(f"[{job_id}] Proses convert selesai")

        # Flush filesystem
        time.sleep(0.3)
        try:
            os.sync()
        except AttributeError:
            pass

        # Validasi output
        if not excel_file or not os.path.exists(excel_file):
            job_write(job_id, {"status": "error", "message": "File Excel gagal dibuat"})
            app.logger.error(f"[{job_id}] Output tidak ada setelah konversi")
            return

        if os.path.getsize(excel_file) == 0:
            job_write(job_id, {"status": "error", "message": "File output kosong / corrupt"})
            app.logger.error(f"[{job_id}] Output kosong")
            return

        filename = os.path.basename(excel_file)
        app.logger.info(
            f"[{job_id}] File siap | Size: {os.path.getsize(excel_file)} bytes | Nama: {filename}"
        )

        # Bersihkan folder upload job ini
        shutil.rmtree(upload_folder, ignore_errors=True)

        # Tandai job selesai
        job_write(
            job_id,
            {
                "status": "done",
                "output_path": excel_file,
                "download_name": filename,
                "message": "Konversi berhasil",
            },
        )

    except Exception as e:
        job_write(job_id, {"status": "error", "message": "Terjadi kesalahan saat convert"})
        app.logger.error(f"[{job_id}] Error konversi: {str(e)}")


# ============================================
# ROUTE UTAMA — GET: tampilkan form | POST: proses
# ============================================


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "GET":
        return render_template("index.html")

    if "files" not in request.files:
        return jsonify({"error": "File tidak ditemukan"}), 400

    files = request.files.getlist("files")

    if len(files) == 0:
        return jsonify({"error": "Tidak ada file"}), 400
    if len(files) > 200:
        return jsonify({"error": "Maksimal upload 200 file"}), 400

    user_id = request.form.get("user_id", short_uuid())

    job_id = short_uuid()
    upload_folder, output_folder = get_user_folders(user_id, job_id)

    job_write(
        job_id, {"status": "processing", "output_path": None, "download_name": None, "message": ""}
    )

    try:
        pdf_files = []
        for file in files:
            if file.filename == "":
                continue
            if not file.filename.lower().endswith(".pdf"):
                job_write(job_id, {"status": "error", "message": "Semua file harus PDF"})
                return jsonify({"error": "Semua file harus PDF"}), 400

            unique_name = f"{uuid.uuid4().hex[:8]}.pdf"
            file_path = os.path.join(upload_folder, unique_name)
            file.save(file_path)
            pdf_files.append(file_path)

        if not pdf_files:
            job_write(job_id, {"status": "error", "message": "Tidak ada file PDF valid"})
            return jsonify({"error": "Tidak ada file PDF valid"}), 400

        app.logger.info(f"[{job_id}] {len(pdf_files)} file disimpan")

        # Jalankan konversi di background thread
        t = threading.Thread(
            target=run_conversion,
            args=(job_id, upload_folder, output_folder, pdf_files),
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
def file_too_large(e):
    return jsonify({"error": "Ukuran total upload maksimal 200MB"}), 413


# ============================================
# DEVELOPMENT MODE
# ============================================

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5007, debug=True)
