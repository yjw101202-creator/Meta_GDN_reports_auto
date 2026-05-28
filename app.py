from __future__ import annotations

import threading
import uuid
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from flask import Flask, Response, abort, request, send_file

import report_site


ROOT = Path(__file__).resolve().parent
UPLOAD_DIR = ROOT / "uploads"
OUTPUT_DIR = ROOT / "outputs" / "site"
REPORT_LOCK = threading.Lock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024


def ensure_dirs() -> None:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def safe_filename(filename: str, fallback: str) -> str:
    return report_site.safe_filename(filename, fallback)


def page(*args, **kwargs) -> Response:
    return Response(report_site.render_page(*args, **kwargs), mimetype="text/html; charset=utf-8")


@app.get("/")
def index() -> Response:
    ensure_dirs()
    return page()


@app.get("/health")
def health() -> tuple[str, int]:
    return "ok", 200


@app.post("/generate")
def generate() -> Response:
    ensure_dirs()
    meta_file = request.files.get("meta_file")
    gdn_file = request.files.get("gdn_file")
    report_name = request.form.get("report_name", "Meta_GDN_월별_성과_리포트")
    if not meta_file or not meta_file.filename or not gdn_file or not gdn_file.filename:
        return page("error", "Meta 엑셀 파일과 GDN CSV 파일을 모두 업로드해 주세요."), 400

    request_id = uuid.uuid4().hex[:8]
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    upload_base = UPLOAD_DIR / f"{stamp}_{request_id}"
    upload_base.mkdir(parents=True, exist_ok=True)
    meta_path = upload_base / safe_filename(meta_file.filename, "meta.xlsx")
    gdn_path = upload_base / safe_filename(gdn_file.filename, "gdn.csv")
    meta_file.save(meta_path)
    gdn_file.save(gdn_path)

    output_name = safe_filename(report_name, "Meta_GDN_월별_성과_리포트")
    output_path = OUTPUT_DIR / f"{output_name}_{stamp}.xlsx"
    try:
        with REPORT_LOCK:
            report_site.generate_report(meta_path, gdn_path, output_path)
    except Exception as exc:
        return page("error", str(exc)), 400

    link = f"/download?id={quote(output_path.name)}"
    return page("success", link=link, preview_file=output_path)


@app.get("/preview")
def preview() -> Response:
    ensure_dirs()
    filename = safe_filename(request.args.get("id", ""), "")
    file_path = OUTPUT_DIR / filename
    if not filename or not file_path.exists() or file_path.suffix.lower() != ".xlsx":
        abort(404)
    return page(preview_file=file_path)


@app.get("/download")
def download() -> Response:
    ensure_dirs()
    filename = safe_filename(request.args.get("id", ""), "")
    file_path = OUTPUT_DIR / filename
    if not filename or not file_path.exists() or file_path.suffix.lower() != ".xlsx":
        abort(404)
    return send_file(
        file_path,
        as_attachment=True,
        download_name=file_path.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    ensure_dirs()
    app.run(host="0.0.0.0", port=10000)
