"""
PDF Converter - Flask Web Server
Local web application that converts Word, PPT, HWP files to PDF
"""

import io
import os
import signal
import shutil
import sys
import tempfile
import threading
import uuid
import webbrowser

from flask import Flask, jsonify, render_template, request, send_file

from converter import ALLOWED_EXTENSIONS, ConversionError, convert_to_pdf, encrypt_pdf, safe_filename

# PyInstaller bundle path handling
if getattr(sys, "frozen", False):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

app = Flask(
    __name__,
    template_folder=os.path.join(BASE_DIR, "templates"),
    static_folder=os.path.join(BASE_DIR, "static"),
)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200MB limit

UPLOAD_FOLDER = os.path.join(tempfile.gettempdir(), "convertPDF_uploads")
OUTPUT_FOLDER = os.path.join(tempfile.gettempdir(), "convertPDF_outputs")


def _init_folders():
    """Initialize temp folders (clean up leftovers from previous runs)"""
    for folder in (UPLOAD_FOLDER, OUTPUT_FOLDER):
        if os.path.exists(folder):
            shutil.rmtree(folder, ignore_errors=True)
        os.makedirs(folder, exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/health")
def health():
    return jsonify(status="ok")


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify(error="No file was uploaded."), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify(error="No file selected."), 400

    original_name = file.filename
    ext = os.path.splitext(original_name)[1].lower()

    if ext not in ALLOWED_EXTENSIONS:
        return (
            jsonify(error=f"Unsupported file format: {ext}\nSupported: DOC, DOCX, PPT, PPTX, HWP"),
            400,
        )

    unique_id = uuid.uuid4().hex[:8]
    safe_name = safe_filename(original_name)
    input_filename = f"{unique_id}_{safe_name}"
    pdf_name = os.path.splitext(safe_name)[0] + ".pdf"
    output_filename = f"{unique_id}_{pdf_name}"

    input_path = os.path.join(UPLOAD_FOLDER, input_filename)
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)

    password = request.form.get("password", "").strip()

    try:
        file.save(input_path)

        convert_to_pdf(input_path, output_path)

        if password:
            encrypt_pdf(output_path, password)

        with open(output_path, "rb") as f:
            pdf_data = io.BytesIO(f.read())

        return send_file(
            pdf_data,
            as_attachment=True,
            download_name=pdf_name,
            mimetype="application/pdf",
        )

    except ConversionError as e:
        return jsonify(error=e.message), 500

    except Exception as e:
        return jsonify(error=f"Conversion failed: {str(e)}"), 500

    finally:
        for path in (input_path, output_path):
            try:
                if os.path.exists(path):
                    os.remove(path)
            except OSError:
                pass


@app.route("/shutdown", methods=["POST"])
def shutdown():
    threading.Thread(target=lambda: (os.kill(os.getpid(), signal.SIGTERM)), daemon=True).start()
    return jsonify(status="Server shutting down..."), 200


@app.errorhandler(413)
def too_large(e):
    return jsonify(error="File size exceeds 200MB limit."), 413


def open_browser():
    webbrowser.open("http://127.0.0.1:5000")


if __name__ == "__main__":
    _init_folders()
    threading.Timer(1.5, open_browser).start()
    print("PDF Converter running at http://127.0.0.1:5000")
    print("Press Ctrl+C to stop the server.")
    # COM automation is most stable on a single-threaded server loop.
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=False)
