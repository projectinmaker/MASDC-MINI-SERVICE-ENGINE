# ============================================
# FAKTUR PAJAK CONVERTER — Flask Mini Service
# Port 5003 | No auth (handled by Next.js proxy)
# ============================================

from flask import Flask, request, send_file, jsonify
import os
import uuid
import json
import time
import threading
import shutil
from logging.handlers import RotatingFileHandler
import logging
from konvpath4 import convert_folder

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


def run_conversion(
    job_id: str, upload_folder: str, output_folder: str, saved_files: int, mode: str
):
    """Jalankan konversi PDF di background thread."""
    try:
        uid = short_uuid()

        # Nama file output berbeda sesuai mode
        if mode == "jurnal_keluaran":
            filename = f"jurnal_akuntansi_f_keluaran_{uid}.xlsx"
        elif mode == "jurnal_masukan":
            filename = f"jurnal_akuntansi_f_masukan_{uid}.xlsx"
        else:
            filename = f"hasil_faktur_{uid}.xlsx"

        output_file = os.path.join(output_folder, filename)

        if os.path.exists(output_file):
            os.remove(output_file)

        app.logger.info(f"[{job_id}] Proses convert dimulai ({saved_files} file, mode={mode})")
        convert_folder(upload_folder, output_file, mode=mode)
        app.logger.info(f"[{job_id}] Proses convert selesai")

        time.sleep(0.3)
        try:
            os.sync()
        except AttributeError:
            pass

        if not os.path.exists(output_file):
            job_write(job_id, {"status": "error", "message": "File output tidak ditemukan"})
            app.logger.error(f"[{job_id}] File output tidak ada setelah konversi")
            return

        if os.path.getsize(output_file) == 0:
            job_write(job_id, {"status": "error", "message": "File output kosong / corrupt"})
            app.logger.error(f"[{job_id}] File output kosong")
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
                "mode": mode,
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

    # Mode: faktur, jurnal_masukan, jurnal_keluaran
    mode = request.form.get("mode", "faktur")
    if mode not in ("faktur", "jurnal_masukan", "jurnal_keluaran"):
        mode = "faktur"

    job_write(
        job_id,
        {
            "status": "processing",
            "output_path": None,
            "download_name": None,
            "message": "",
            "mode": mode,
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
            args=(job_id, upload_folder, output_folder, saved_files, mode),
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
            "mode": job.get("mode", "faktur"),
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
    app.run(host="0.0.0.0", port=5003, debug=True)