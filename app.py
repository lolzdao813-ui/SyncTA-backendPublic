import os
import io
import re
import difflib
import subprocess
import tempfile
import shutil

import requests
import pdfplumber
import docx
from google import genai
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from dotenv import load_dotenv

load_dotenv()

CLOUD_NAME = os.getenv("CLOUDINARY_CLOUD_NAME", "")
FIREBASE_API_KEY = os.getenv("FIREBASE_API_KEY", "")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.8-flash")
ORIGINS = [o.strip() for o in os.getenv("ALLOWED_ORIGINS", "").split(",") if o.strip()]

MAX_BYTES = 25 * 1024 * 1024   # batas ukuran file yang diunduh
MAX_CONVERT_BYTES = 25 * 1024 * 1024
MAX_DIFF_LINES = 200           # batas baris diff yang disimpan ke Firestore
MAX_LINE_CHARS = 300

app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": ORIGINS or ["https://lolzdao813-ui.github.io", "http://localhost:5000", "http://127.0.0.1:5000"]}})


@app.get("/")
def health():
    # Endpoint pemeriksaan untuk hosting; tidak membocorkan nilai rahasia.
    return jsonify(
        status="ok",
        service="SyncTA API",
        firebase_configured=bool(FIREBASE_API_KEY),
        cloudinary_configured=bool(CLOUD_NAME),
        gemini_configured=bool(os.getenv("GEMINI_API_KEY")),
        converter_available=bool(shutil.which("libreoffice")),
    )


@app.post("/convert-to-pdf")
def convert_to_pdf():
    # Konversi hanya untuk pengguna yang memiliki sesi Firebase valid.
    if not verify_user():
        return jsonify(error="Sesi login tidak valid."), 401

    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return jsonify(error="Pilih dokumen Word terlebih dahulu."), 400

    original_name = uploaded.filename
    extension = os.path.splitext(original_name)[1].lower()
    if extension not in (".doc", ".docx"):
        return jsonify(error="Format tidak didukung. Gunakan file .doc atau .docx."), 422

    data = uploaded.read(MAX_CONVERT_BYTES + 1)
    if not data:
        return jsonify(error="File yang dipilih kosong."), 400
    if len(data) > MAX_CONVERT_BYTES:
        return jsonify(error="Ukuran file maksimal 25 MB."), 413

    if not shutil.which("libreoffice"):
        app.logger.error("LibreOffice tidak tersedia pada server.")
        return jsonify(error="Layanan konversi belum siap. Hubungi administrator."), 503

    safe_stem = os.path.splitext(os.path.basename(original_name))[0]
    safe_stem = re.sub(r"[^A-Za-z0-9._ -]", "_", safe_stem).strip(" .") or "dokumen"
    try:
        with tempfile.TemporaryDirectory(prefix="syncta-convert-") as workdir:
            input_path = os.path.join(workdir, safe_stem + extension)
            with open(input_path, "wb") as source:
                source.write(data)

            profile_dir = os.path.join(workdir, "lo-profile")
            command = [
                "libreoffice",
                "-env:UserInstallation=file://" + profile_dir,
                "--headless",
                "--convert-to", "pdf",
                "--outdir", workdir,
                input_path,
            ]
            result = subprocess.run(
                command, capture_output=True, text=True, timeout=90, check=False
            )
            output_path = os.path.join(workdir, safe_stem + ".pdf")
            if result.returncode != 0 or not os.path.isfile(output_path):
                app.logger.warning(
                    "Konversi Word gagal (code=%s): %s",
                    result.returncode, (result.stderr or result.stdout or "")[:1000]
                )
                return jsonify(error="Dokumen tidak dapat dikonversi. Pastikan file Word tidak rusak atau dilindungi kata sandi."), 422

            return send_file(
                output_path,
                mimetype="application/pdf",
                as_attachment=True,
                download_name=safe_stem + ".pdf",
                max_age=0,
            )
    except subprocess.TimeoutExpired:
        return jsonify(error="Proses konversi melebihi batas waktu. Coba dokumen yang lebih kecil."), 504
    except Exception:
        app.logger.exception("Kesalahan saat konversi Word ke PDF")
        return jsonify(error="Terjadi kesalahan saat mengonversi dokumen."), 500




# ---------- Verifikasi login Firebase ----------
def verify_user():
    auth = request.headers.get("Authorization", "")
    if not auth.startswith("Bearer "):
        return None
    try:
        r = requests.post(
            "https://identitytoolkit.googleapis.com/v1/accounts:lookup",
            params={"key": FIREBASE_API_KEY},
            json={"idToken": auth[7:]},
            timeout=10,
        )
        if r.status_code != 200:
            return None
        users = r.json().get("users", [])
        return users[0]["localId"] if users else None
    except requests.RequestException:
        return None


# ---------- Unduh file (hanya dari Cloudinary milikmu) ----------
def download(url):
    if not url.startswith(f"https://res.cloudinary.com/{CLOUD_NAME}/"):
        raise ValueError("URL file tidak diizinkan.")
    r = requests.get(url, timeout=60, stream=True)
    r.raise_for_status()
    buf, size = io.BytesIO(), 0
    for chunk in r.iter_content(65536):
        size += len(chunk)
        if size > MAX_BYTES:
            raise ValueError("File terlalu besar untuk dianalisis.")
        buf.write(chunk)
    return buf.getvalue()


# ---------- Ekstrak teks ----------
def extract_text(data, name):
    ext = os.path.splitext(name)[1].lower()
    if ext == ".pdf":
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            return "\n".join((p.extract_text() or "") for p in pdf.pages)
    if ext == ".docx":
        d = docx.Document(io.BytesIO(data))
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                parts.append(" | ".join(c.text for c in row.cells))
        return "\n".join(parts)
    if ext in (".txt", ".md"):
        return data.decode("utf-8", errors="ignore")
    raise ValueError(f"Format {ext or 'ini'} belum didukung untuk analisis (hanya PDF dan DOCX).")


# ---------- Diff per kalimat (lebih stabil daripada per baris, terutama untuk PDF) ----------
def to_units(text):
    text = re.sub(r"\s+", " ", text)
    parts = re.split(r"(?<=[.!?])\s+", text)
    return [p.strip() for p in parts if len(p.strip()) > 2]


def compute_diff(old_units, new_units):
    sm = difflib.SequenceMatcher(None, old_units, new_units, autojunk=False)
    lines, added, removed = [], 0, 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        for u in old_units[i1:i2]:
            removed += 1
            lines.append("- " + u)
        for u in new_units[j1:j2]:
            added += 1
            lines.append("+ " + u)
    return lines, added, removed


# ---------- Ringkasan AI ----------
def summarize(lines, prev_name, new_name):
    if not lines:
        return "Tidak ada perubahan teks dari versi sebelumnya."
    diff_text = "\n".join(lines)[:15000]
    prompt = (
        f"Berikut perubahan teks antara dua versi dokumen tugas akhir "
        f"('{prev_name}' menjadi '{new_name}'). Baris diawali '-' adalah kalimat "
        f"yang dihapus, baris diawali '+' adalah kalimat yang ditambahkan. "
        f"Teks diekstrak otomatis dari file, jadi abaikan noise seperti nomor "
        f"halaman atau header/footer.\n\n"
        f"Ringkas apa yang berubah dalam 3-6 poin singkat berbahasa Indonesia "
        f"(sebutkan bagian atau topik yang berubah jika terlihat). "
        f"Jangan menambahkan hal di luar diff.\n\n{diff_text}"
    )
    try:
        client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
        r = client.models.generate_content(model=GEMINI_MODEL, contents=prompt)
        return (r.text or "").strip()
    except Exception as e:
        app.logger.warning("Ringkasan AI gagal: %s", e)
        return ""

# ---------- Endpoint utama ----------
@app.post("/analyze")
def analyze():
    if not FIREBASE_API_KEY or not CLOUD_NAME:
        return jsonify(error="Konfigurasi backend belum lengkap. Periksa FIREBASE_API_KEY dan CLOUDINARY_CLOUD_NAME."), 503
    if not verify_user():
        return jsonify(error="Sesi login tidak valid."), 401

    body = request.get_json(silent=True) or {}
    try:
        new_text = extract_text(download(body["newUrl"]), body["newName"])
        old_text = extract_text(download(body["prevUrl"]), body["prevName"])
    except KeyError:
        return jsonify(error="Data permintaan tidak lengkap."), 400
    except ValueError as e:
        return jsonify(error=str(e)), 422
    except requests.RequestException:
        return jsonify(error="Gagal mengunduh file dari Cloudinary."), 502
    except Exception:
        app.logger.exception("Gagal membaca file")
        return jsonify(error="Gagal membaca isi file."), 500

    if not new_text.strip() or not old_text.strip():
        return jsonify(error="Teks tidak terbaca (mungkin PDF hasil scan)."), 422

    lines, added, removed = compute_diff(to_units(old_text), to_units(new_text))
    summary = summarize(lines, body["prevName"], body["newName"])

    return jsonify(
        summary=summary,
        stats={"added": added, "removed": removed},
        diff_lines=[l[:MAX_LINE_CHARS] for l in lines[:MAX_DIFF_LINES]],
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)