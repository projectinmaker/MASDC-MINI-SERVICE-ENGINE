# ============================================
# RENAME FAKTUR PAJAK — Flask API Service
# Adapted for v2 (no auth/template, API-only)
# ============================================

from flask import Flask, request, jsonify
import os
import uuid
import json
import time
import threading
import shutil
import zipfile
import logging
from logging.handlers import RotatingFileHandler
from rename_gine import rename_faktur_pdf

# ============================================
# BASE DIRECTORY & FOLDERS
# ============================================

BASE_DIR = os.path.abspath(os.path.dirname(__file__))

USERS_FOLDER = os.path.join(BASE_DIR, "users")
LOG_FOLDER = os.path.join(BASE_DIR, "logs")
JOBS_FOLDER = os.path.join(BASE_DIR, "jobs")

os.makedirs(USERS_FOLDER, exist_ok=True)
os.makedirs(LOG_FOLDER, exist_ok=True)
os.makedirs(JOBS_FOLDER, exist_ok=True)

LOG_FILE = os.path.join(LOG_FOLDER, "app.log")

# ============================================
# AUTO-CLEANUP TIMING
# ============================================

CLEANUP_UPLOAD_SECONDS = 10 * 60    # 10 menit
CLEANUP_OUTPUT_SECONDS = 60 * 60    # 1 jam
CLEANUP_JOB_SECONDS = 2 * 60 * 60   # 2 jam

# ============================================
# FLASK APP
# ============================================

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024

# ============================================
# LOGGING
# ============================================

file_handler = RotatingFileHandler(LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=3)
file_handler.setLevel(logging.INFO)
file_handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
app.logger.addHandler(file_handler)
app.logger.setLevel(logging.INFO)

# ============================================
# JOB STORE — file-based JSON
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
    renamed_dir = os.path.join(user_root, "renamed", job_id)
    zip_dir = os.path.join(user_root, "zip")
    os.makedirs(upload_dir, exist_ok=True)
    os.makedirs(renamed_dir, exist_ok=True)
    os.makedirs(zip_dir, exist_ok=True)
    return upload_dir, renamed_dir, zip_dir


def short_uuid() -> str:
    return uuid.uuid4().hex[:8]


def zip_folder(zip_path: str, source_folder: str):
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
        for filename in os.listdir(source_folder):
            full_path = os.path.join(source_folder, filename)
            if os.path.isfile(full_path):
                zipf.write(full_path, arcname=filename)


# ============================================
# AUTO-CLEANUP — background thread
# ============================================


def auto_cleanup():
    while True:
        time.sleep(15 * 60)
        now = time.time()

        # 1. Cleanup folder upload & renamed per job
        try:
            for user_id in os.listdir(USERS_FOLDER):
                for sub in ("upload", "renamed"):
                    sub_root = os.path.join(USERS_FOLDER, user_id, sub)
                    if not os.path.isdir(sub_root):
                        continue
                    for job_folder in os.listdir(sub_root):
                        job_dir_path = os.path.join(sub_root, job_folder)
                        if os.path.isdir(job_dir_path):
                            age = now - os.path.getmtime(job_dir_path)
                            if age > CLEANUP_UPLOAD_SECONDS:
                                shutil.rmtree(job_dir_path, ignore_errors=True)
                                app.logger.info(f"[cleanup] Folder {sub} dihapus: {job_dir_path}")
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup upload/renamed: {e}")

        # 2. Cleanup file ZIP output
        try:
            for user_id in os.listdir(USERS_FOLDER):
                zip_dir = os.path.join(USERS_FOLDER, user_id, "zip")
                if not os.path.isdir(zip_dir):
                    continue
                for filename in os.listdir(zip_dir):
                    file_path = os.path.join(zip_dir, filename)
                    if os.path.isfile(file_path):
                        age = now - os.path.getmtime(file_path)
                        if age > CLEANUP_OUTPUT_SECONDS:
                            os.remove(file_path)
                            app.logger.info(f"[cleanup] ZIP dihapus: {file_path}")
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup zip: {e}")

        # 3. Cleanup file job JSON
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
                        job["message"] = "File sudah kedaluwarsa, silakan proses ulang."
                        job_write(filename[:-5], job)
        except Exception as e:
            app.logger.error(f"[cleanup] Error cleanup jobs: {e}")


cleanup_thread = threading.Thread(target=auto_cleanup, daemon=True)
cleanup_thread.start()


# ============================================
# BACKGROUND WORKER
# ============================================


def run_rename(
    job_id: str,
    upload_folder: str,
    renamed_folder: str,
    zip_dir: str,
    jenis_faktur: str,
    perusahaan: str,
):
    try:
        app.logger.info(
            f"[{job_id}] Proses rename dimulai | jenis={jenis_faktur} perusahaan={perusahaan}"
        )

        renamed_files, failed_files = rename_faktur_pdf(
            upload_folder, renamed_folder, jenis_faktur, perusahaan
        )

        if not renamed_files:
            job_write(
                job_id, {"status": "error", "message": "Tidak ada file yang berhasil diproses"}
            )
            app.logger.error(f"[{job_id}] Tidak ada file berhasil di-rename")
            return

        app.logger.info(f"[{job_id}] Rename selesai: {len(renamed_files)} file")

        uid = short_uuid()
        zip_name = f"hasil_rename_faktur_{uid}.zip"
        zip_path = os.path.join(zip_dir, zip_name)
        zip_folder(zip_path, renamed_folder)

        time.sleep(0.3)
        try:
            os.sync()
        except AttributeError:
            pass

        if not os.path.exists(zip_path):
            job_write(job_id, {"status": "error", "message": "File ZIP tidak ditemukan"})
            app.logger.error(f"[{job_id}] ZIP tidak ada setelah dibuat")
            return

        if os.path.getsize(zip_path) == 0:
            job_write(job_id, {"status": "error", "message": "File ZIP kosong / corrupt"})
            app.logger.error(f"[{job_id}] ZIP kosong")
            return

        app.logger.info(
            f"[{job_id}] ZIP siap | Size: {os.path.getsize(zip_path)} bytes | Nama: {zip_name}"
        )

        shutil.rmtree(upload_folder, ignore_errors=True)
        shutil.rmtree(renamed_folder, ignore_errors=True)

        job_write(
            job_id,
            {
                "status": "done",
                "output_path": zip_path,
                "download_name": zip_name,
                "message": "Proses rename berhasil",
                "failed_files": failed_files,
                "total_renamed": len(renamed_files),
            },
        )

    except Exception as e:
        job_write(job_id, {"status": "error", "message": f"Kesalahan sistem: {str(e)}"})
        app.logger.error(f"[{job_id}] Error rename: {str(e)}")


# ============================================
# ROUTES
# ============================================


@app.route("/upload", methods=["POST"])
def upload():
    client_ip = request.remote_addr
    app.logger.info(f"Upload request from IP: {client_ip}")

    # Get user_id from header (set by Next.js proxy) or form
    user_id = request.headers.get("X-User-Id") or request.form.get("user_id", "").strip()
    if not user_id:
        return jsonify({"success": False, "error": "User ID diperlukan"}), 400

    jenis_faktur = request.form.get("jenis_faktur", "").strip()
    perusahaan = request.form.get("perusahaan", "").strip()

    if not jenis_faktur or not perusahaan:
        return jsonify({"success": False, "error": "Jenis faktur dan perusahaan wajib diisi"}), 400

    jenis_faktur = jenis_faktur.upper().replace(" ", "")
    perusahaan = perusahaan.upper().replace(" ", "")

    job_id = short_uuid()
    upload_folder, renamed_folder, zip_dir = get_user_folders(user_id, job_id)

    job_write(
        job_id,
        {"status": "processing", "output_path": None, "download_name": None, "message": ""},
    )

    files = request.files.getlist("pdf_files")
    if not files or files[0].filename == "":
        job_write(job_id, {"status": "error", "message": "File PDF wajib diupload"})
        app.logger.warning(f"[{job_id}] Tidak ada file diupload")
        return jsonify({"success": False, "error": "File PDF wajib diupload", "job_id": job_id}), 400

    # Reject non-PDF files
    for file in files:
        if file.filename and not file.filename.lower().endswith(".pdf"):
            return (
                jsonify(
                    {
                        "success": False,
                        "error": f"File '{file.filename}' ditolak. Hanya file .pdf yang diizinkan.",
                    }
                ),
                400,
            )

    try:
        saved_files = 0
        for file in files:
            if file and file.filename.lower().endswith(".pdf"):
                file.save(os.path.join(upload_folder, file.filename))
                saved_files += 1

        if saved_files == 0:
            job_write(job_id, {"status": "error", "message": "File harus PDF"})
            app.logger.warning(f"[{job_id}] Tidak ada PDF valid")
            return jsonify({"success": False, "error": "File harus PDF", "job_id": job_id}), 400

        app.logger.info(f"[{job_id}] Total PDF diterima: {saved_files}")

        t = threading.Thread(
            target=run_rename,
            args=(job_id, upload_folder, renamed_folder, zip_dir, jenis_faktur, perusahaan),
            daemon=True,
        )
        t.start()

        return jsonify({"success": True, "data": {"job_id": job_id}}), 202

    except Exception as e:
        job_write(job_id, {"status": "error", "message": f"Kesalahan sistem: {str(e)}"})
        app.logger.error(f"[{job_id}] Error upload: {str(e)}")
        return jsonify({"success": False, "error": f"Kesalahan sistem: {str(e)}", "job_id": job_id}), 500


@app.route("/status/<job_id>", methods=["GET"])
def job_status(job_id: str):
    job = job_read(job_id)
    if not job:
        return jsonify({"success": False, "error": "Job tidak ditemukan"}), 404
    return jsonify(
        {
            "success": True,
            "data": {
                "status": job["status"],
                "download_name": job.get("download_name"),
                "message": job.get("message", ""),
                "failed_files": job.get("failed_files", []),
                "total_renamed": job.get("total_renamed", 0),
            },
        }
    )


@app.route("/download/<job_id>", methods=["GET"])
def download_file(job_id: str):
    job = job_read(job_id)

    if not job:
        return jsonify({"success": False, "error": "File tidak tersedia"}), 404

    if job["status"] == "expired":
        return jsonify({"success": False, "error": "File sudah kedaluwarsa, silakan proses ulang."}), 410

    if job["status"] != "done":
        return jsonify({"success": False, "error": "File belum siap atau tidak tersedia"}), 404

    output_file = job["output_path"]
    download_name = job["download_name"]

    if not os.path.exists(output_file):
        return jsonify({"success": False, "error": "File sudah kedaluwarsa, silakan proses ulang."}), 410

    from flask import send_file as flask_send_file

    return flask_send_file(
        output_file,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/zip",
        conditional=False,
        max_age=0,
    )


# ============================================
# HEALTH CHECK
# ============================================


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "rename-faktur"})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)