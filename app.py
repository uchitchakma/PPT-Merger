import os
import shutil
import tempfile
from io import BytesIO
from typing import Iterable

from flask import Flask, flash, redirect, render_template, request, send_file, url_for
from werkzeug.utils import secure_filename

from pptx_merge import merge_pptx_files

ALLOWED_EXTENSIONS = {"pptx"}
MAX_FILE_COUNT = 20

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024  # 300 MB upload ceiling
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "ppt-joiner-demo-key")


def _is_allowed(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def _persist_uploads(files: Iterable[tuple[str, bytes]], root: str) -> list[str]:
    """Write uploaded PPTX binaries to `root` and return their absolute paths."""

    saved_paths: list[str] = []
    for original_name, blob in files:
        safe_name = secure_filename(original_name) or "upload.pptx"
        destination = os.path.join(root, safe_name)
        # keep filenames unique on disk to avoid overwrites
        counter = 1
        while os.path.exists(destination):
            name, ext = os.path.splitext(safe_name)
            destination = os.path.join(root, f"{name}_{counter}{ext}")
            counter += 1
        with open(destination, "wb") as handle:
            handle.write(blob)
        saved_paths.append(destination)
    return saved_paths


def _merge_presentations(paths: list[str]) -> BytesIO:
    """Merge PPTX files and return the in-memory result."""

    return merge_pptx_files(paths)


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/merge", methods=["POST"])
def merge():
    uploads = request.files.getlist("files")
    cleaned_uploads: list[tuple[str, bytes]] = []

    for storage in uploads:
        filename = storage.filename
        if not filename:
            continue
        if not _is_allowed(filename):
            flash("Only .pptx files are supported.")
            return redirect(url_for("index"))
        blob = storage.read()
        if not blob:
            flash(f"{filename} appears to be empty.")
            return redirect(url_for("index"))
        cleaned_uploads.append((filename, blob))

    if len(cleaned_uploads) < 2:
        flash("Please select at least two PPTX files to merge.")
        return redirect(url_for("index"))

    if len(cleaned_uploads) > MAX_FILE_COUNT:
        flash(f"Please limit the upload to {MAX_FILE_COUNT} files at a time.")
        return redirect(url_for("index"))

    scratch_dir = tempfile.mkdtemp(prefix="ppt-joiner-")
    try:
        saved_paths = _persist_uploads(cleaned_uploads, scratch_dir)
        buffer = _merge_presentations(saved_paths)
        return send_file(
            buffer,
            as_attachment=True,
            download_name="merged-presentation.pptx",
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
    except Exception:
        app.logger.exception("Failed to merge presentations")
        flash("Something went wrong while merging. Please try again.")
        return redirect(url_for("index"))
    finally:
        shutil.rmtree(scratch_dir, ignore_errors=True)


if __name__ == "__main__":
    app.run(debug=True)
