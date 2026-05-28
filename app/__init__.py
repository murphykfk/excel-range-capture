from __future__ import annotations

import time
import uuid
from pathlib import Path

from flask import Flask, render_template, request, send_file, url_for
from werkzeug.utils import secure_filename

from .renderer import render_range_to_png


ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}


def create_app() -> Flask:
    app = Flask(__name__, instance_relative_config=True)
    app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024

    upload_dir = Path(app.instance_path) / "uploads"
    output_dir = Path(app.instance_path) / "outputs"
    upload_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    @app.get("/")
    def index():
        _cleanup_old_files(upload_dir, max_age_seconds=24 * 60 * 60)
        _cleanup_old_files(output_dir, max_age_seconds=24 * 60 * 60)
        return render_template("index.html", result=None, error=None)

    @app.post("/capture")
    def capture():
        _cleanup_old_files(upload_dir, max_age_seconds=24 * 60 * 60)
        _cleanup_old_files(output_dir, max_age_seconds=24 * 60 * 60)
        uploaded = request.files.get("workbook")
        range_text = request.form.get("range_ref", "").strip()
        scale = _int_form_value("scale", default=4, minimum=1, maximum=5)
        show_gridlines = request.form.get("show_gridlines") == "on"

        if not uploaded or not uploaded.filename:
            return _page_with_error("请选择一个 Excel 文件。")

        suffix = Path(uploaded.filename).suffix.lower()
        if suffix not in ALLOWED_EXTENSIONS:
            return _page_with_error("目前支持 .xlsx 和 .xlsm 文件。")

        token = uuid.uuid4().hex
        safe_name = secure_filename(uploaded.filename) or f"workbook{suffix}"
        input_path = upload_dir / f"{token}_{safe_name}"
        output_path = output_dir / f"{token}_capture.png"

        try:
            uploaded.save(input_path)
            result = render_range_to_png(
                workbook_path=input_path,
                range_text=range_text,
                output_path=output_path,
                scale=scale,
                show_gridlines=show_gridlines,
            )
        except Exception as exc:
            return _page_with_error(str(exc))
        finally:
            input_path.unlink(missing_ok=True)

        image_url = url_for("output_file", filename=output_path.name)
        return render_template(
            "index.html",
            error=None,
            result={
                "image_url": image_url,
                "download_url": image_url,
                "sheet_name": result.sheet_name,
                "range_ref": result.range_ref,
                "width": result.width,
                "height": result.height,
            },
        )

    @app.get("/outputs/<path:filename>")
    def output_file(filename: str):
        safe_name = Path(filename).name
        path = output_dir / safe_name
        return send_file(path, mimetype="image/png", as_attachment=False, download_name=safe_name)

    @app.get("/health")
    def health():
        return {"ok": True}

    def _page_with_error(message: str):
        return render_template("index.html", result=None, error=message), 400

    return app


def _int_form_value(name: str, default: int, minimum: int, maximum: int) -> int:
    try:
        value = int(request.form.get(name, default))
    except (TypeError, ValueError):
        return default
    return max(minimum, min(maximum, value))


def _cleanup_old_files(directory: Path, max_age_seconds: int) -> None:
    cutoff = time.time() - max_age_seconds
    for path in directory.iterdir():
        if not path.is_file():
            continue
        try:
            if path.stat().st_mtime < cutoff:
                path.unlink(missing_ok=True)
        except OSError:
            continue
