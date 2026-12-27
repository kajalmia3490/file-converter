"""
FileConvert — free online file converter (Flask).
Run locally:  python app.py   -> http://127.0.0.1:5000
Deploy: Render / Railway / PythonAnywhere / Docker (see README.md)
"""
import os
import tempfile
import uuid

from flask import (Flask, render_template, request, send_file, jsonify,
                   after_this_request)
from werkzeug.utils import secure_filename

import converters

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB max upload
app.config["UPLOAD_FOLDER"] = tempfile.mkdtemp(prefix="fileconvert_")

MIME = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "csv": "text/csv; charset=utf-8",
    "txt": "text/plain; charset=utf-8",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "png": "image/png",
    "webp": "image/webp",
    "bmp": "image/bmp",
    "gif": "image/gif",
    "tiff": "image/tiff",
    "zip": "application/zip",
}


@app.route("/")
def index():
    return render_template("index.html", allowed=converters.ALLOWED)


@app.route("/health")
def health():
    return jsonify(status="ok", conversions=len(converters.ALLOWED))


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files or not request.files["file"].filename:
        return jsonify(error="Please select a file first."), 400

    target = (request.form.get("target") or "").lower().strip().lstrip(".")
    upload = request.files["file"]
    original_name = secure_filename(upload.filename)
    source_ext = os.path.splitext(original_name)[1].lower().lstrip(".")

    if source_ext == "doc":
        return jsonify(error="The old .doc format is not supported. Save the file as .docx in Word and upload again."), 400
    if source_ext not in converters.ALLOWED:
        return jsonify(error=f"Format (. {source_ext}) is not supported. Supported: {', '.join(sorted(converters.ALLOWED))}"), 400
    if not target:
        target = converters.ALLOWED[source_ext][0]
    if target not in converters.ALLOWED[source_ext]:
        return jsonify(error=f"Cannot convert .{source_ext} to .{target}. Options: {', '.join(converters.ALLOWED[source_ext])}"), 400

    job_id = uuid.uuid4().hex[:8]
    stem = os.path.splitext(original_name)[0] or "file"
    in_path = os.path.join(app.config["UPLOAD_FOLDER"], f"{job_id}_{original_name}")
    out_base = os.path.join(app.config["UPLOAD_FOLDER"], f"{job_id}_{stem}")
    upload.save(in_path)

    try:
        actual_path = converters.convert(in_path, out_base, source_ext, target)
    except Exception as e:
        try:
            os.remove(in_path)
        except OSError:
            pass
        return jsonify(error=f"Conversion failed: {e}"), 500

    download_ext = os.path.splitext(actual_path)[1].lstrip(".").lower()
    download_name = f"{stem}-converted.{download_ext}"

    @after_this_request
    def cleanup(response):
        for p in (in_path, actual_path):
            try:
                os.remove(p)
            except OSError:
                pass
        return response

    return send_file(
        actual_path,
        mimetype=MIME.get(download_ext, "application/octet-stream"),
        as_attachment=True,
        download_name=download_name,
    )


@app.errorhandler(413)
def too_large(_):
    return jsonify(error="File is too large (max 100 MB). Please upload a smaller file."), 413


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    host = os.environ.get("HOST", "127.0.0.1")
    app.run(host=host, port=port, debug=os.environ.get("FLASK_DEBUG") == "1")
