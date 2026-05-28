from __future__ import annotations

import html
import importlib
import shutil
import uuid
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import openpyxl

try:
    import cgi
except ModuleNotFoundError:
    cgi = None


ROOT = Path(__file__).resolve().parent
UPLOAD_DIR = ROOT / "uploads"
OUTPUT_DIR = ROOT / "outputs" / "site"
PYTHON_REPORT_MODULE = "build_monthly_meta_gdn_report"


INDEX_HTML = """<!doctype html>
<html lang="ko">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Meta/GDN 리포트 자동 생성</title>
  <style>
    :root {
      color-scheme: light;
      --ink: #172033;
      --muted: #657084;
      --line: #d7dde8;
      --soft: #f4f7fb;
      --panel: #ffffff;
      --blue: #3768b8;
      --blue-dark: #254f96;
      --green: #2e7d59;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: #eef2f6;
      color: var(--ink);
    }
    main {
      max-width: 980px;
      margin: 0 auto;
      padding: 28px 24px 44px;
    }
    header {
      display: flex;
      align-items: flex-end;
      justify-content: space-between;
      gap: 20px;
      margin-bottom: 18px;
    }
    h1 {
      margin: 0 0 6px;
      font-size: 28px;
      line-height: 1.2;
      letter-spacing: 0;
    }
    p { margin: 0; color: var(--muted); line-height: 1.55; }
    .shell {
      display: grid;
      grid-template-columns: minmax(0, 1.15fr) minmax(260px, .85fr);
      gap: 18px;
      align-items: start;
    }
    section {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 18px;
    }
    h2 {
      margin: 0 0 14px;
      font-size: 16px;
      line-height: 1.3;
    }
    label {
      display: block;
      margin: 14px 0 7px;
      font-size: 13px;
      font-weight: 700;
      color: var(--ink);
    }
    input[type="file"], input[type="text"] {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      background: #fff;
      padding: 10px;
      font-size: 14px;
      color: var(--ink);
    }
    input[type="file"]::file-selector-button {
      border: 0;
      border-radius: 5px;
      padding: 8px 12px;
      margin-right: 12px;
      background: var(--soft);
      color: var(--ink);
      font-weight: 700;
      cursor: pointer;
    }
    button {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      width: 100%;
      margin-top: 18px;
      border: 0;
      border-radius: 6px;
      background: var(--blue);
      color: #fff;
      font-size: 15px;
      font-weight: 800;
      padding: 13px 16px;
      cursor: pointer;
    }
    button:hover { background: var(--blue-dark); }
    .note-list {
      display: grid;
      gap: 10px;
      margin-top: 4px;
    }
    .note {
      border-left: 4px solid var(--blue);
      background: var(--soft);
      padding: 10px 12px;
      line-height: 1.5;
      font-size: 13px;
      color: #2a3446;
    }
    .result {
      margin-top: 16px;
      padding: 14px;
      border-radius: 8px;
      background: #edf7f1;
      border: 1px solid #c7e4d3;
    }
    .result strong { display: block; margin-bottom: 8px; color: var(--green); }
    .result a {
      display: inline-flex;
      text-decoration: none;
      color: #fff;
      background: var(--green);
      border-radius: 6px;
      padding: 10px 12px;
      font-weight: 800;
    }
    .error {
      margin-top: 16px;
      padding: 14px;
      border-radius: 8px;
      background: #fff1f1;
      border: 1px solid #f0c6c6;
      color: #953b3b;
      line-height: 1.5;
    }
    .history {
      display: grid;
      gap: 8px;
      margin-top: 4px;
      font-size: 13px;
    }
    .history a {
      color: var(--blue);
      text-decoration: none;
      word-break: break-all;
    }
    .preview {
      margin-top: 18px;
      display: grid;
      gap: 14px;
    }
    .preview section { overflow: hidden; }
    .preview-head {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      margin-bottom: 12px;
    }
    .preview-head h2 { margin: 0; }
    .preview-grid {
      display: grid;
      gap: 14px;
    }
    .table-wrap {
      overflow-x: auto;
      border: 1px solid var(--line);
      border-radius: 7px;
    }
    table.preview-table {
      width: 100%;
      min-width: 760px;
      border-collapse: collapse;
      font-size: 12px;
      background: #fff;
    }
    .preview-table th {
      background: var(--ink);
      color: #fff;
      font-weight: 800;
      padding: 8px 9px;
      text-align: center;
      white-space: nowrap;
    }
    .preview-table td {
      border-bottom: 1px solid var(--line);
      padding: 7px 9px;
      text-align: center;
      vertical-align: middle;
      white-space: nowrap;
    }
    .preview-table td.text {
      text-align: left;
      white-space: normal;
      min-width: 220px;
      line-height: 1.45;
    }
    .preview-table tr:nth-child(even) td { background: #f6f9fd; }
    .preview-actions {
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
    }
    .preview-actions a {
      display: inline-flex;
      text-decoration: none;
      color: #fff;
      background: var(--blue);
      border-radius: 6px;
      padding: 9px 11px;
      font-size: 13px;
      font-weight: 800;
    }
    @media (max-width: 760px) {
      main { padding: 20px 14px 32px; }
      header, .shell { display: block; }
      section { margin-top: 14px; }
    }
  </style>
</head>
<body>
  <main>
    <header>
      <div>
        <h1>Meta/GDN 리포트 자동 생성</h1>
        <p>Meta 원본 엑셀과 GDN CSV를 업로드하면 현재 양식 그대로 월별 성과 리포트를 생성합니다.</p>
      </div>
    </header>
    <div class="shell">
      <section>
        <h2>원본 파일 업로드</h2>
        <form method="post" action="/generate" enctype="multipart/form-data">
          <label for="meta_file">Meta 원본 엑셀 파일</label>
          <input id="meta_file" name="meta_file" type="file" accept=".xlsx,.xlsm" required />

          <label for="gdn_file">GDN 원본 CSV 파일</label>
          <input id="gdn_file" name="gdn_file" type="file" accept=".csv,.txt" required />

          <label for="report_name">리포트 파일명</label>
          <input id="report_name" name="report_name" type="text" value="Meta_GDN_월별_성과_리포트" />

          <button type="submit">리포트 생성</button>
        </form>
        {message}
      </section>
      <section>
        <h2>생성 기준</h2>
        <div class="note-list">
          <div class="note">시트 구성은 <b>요약, 월 분석, Meta, GDN, RAW</b> 순서로 유지합니다.</div>
          <div class="note">상품명, 캠페인명, 퍼센트/비용 서식, 표 필터, 좌상단 여백은 현재 승인한 양식을 따릅니다.</div>
          <div class="note">GDN 캠페인명은 상품명만 남기고, Meta 캠페인명은 <b>밀리의서재 B2BC</b>로 정리합니다.</div>
        </div>
        <h2 style="margin-top:22px;">최근 생성 파일</h2>
        <div class="history">
          {history}
        </div>
      </section>
    </div>
    {preview}
  </main>
</body>
</html>
"""


def safe_filename(filename: str, fallback: str) -> str:
    cleaned = "".join(ch for ch in filename if ch not in "\\/:*?\"<>|").strip()
    return cleaned or fallback


def render_message(kind: str | None = None, text: str = "", link: str = "") -> str:
    if kind == "success":
        filename = parse_qs(urlparse(link).query).get("id", [""])[0]
        preview_link = f"/preview?id={html.escape(filename)}" if filename else "#"
        return (
            '<div class="result"><strong>생성 완료</strong>'
            f'<div class="preview-actions"><a href="{html.escape(link)}">엑셀 다운로드</a>'
            f'<a href="{preview_link}">미리보기 크게 보기</a></div></div>'
        )
    if kind == "error":
        return f'<div class="error">{html.escape(text)}</div>'
    return ""


def render_history() -> str:
    files = sorted(OUTPUT_DIR.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)[:6]
    if not files:
        return '<p style="font-size:13px;">아직 생성된 파일이 없습니다.</p>'
    items = []
    for file in files:
        download = f"/download?id={html.escape(file.name)}"
        preview = f"/preview?id={html.escape(file.name)}"
        items.append(f'<span><a href="{download}">{html.escape(file.name)}</a> · <a href="{preview}">미리보기</a></span>')
    return "\n".join(items)


def render_page(kind: str | None = None, text: str = "", link: str = "", preview_file: Path | None = None) -> bytes:
    page = INDEX_HTML.replace("{message}", render_message(kind, text, link))
    page = page.replace("{history}", render_history())
    page = page.replace("{preview}", render_preview(preview_file) if preview_file else "")
    return page.encode("utf-8")


def value_to_text(value, header: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if any(token in header for token in ["CTR", "증감", "비중"]):
            return f"{value:.2%}"
        if "CPC" in header or "비용" in header:
            return f"₩{value:,.0f}"
        return f"{value:,.0f}" if abs(value) >= 100 else f"{value:.2f}"
    if isinstance(value, int):
        if "비용" in header or "CPC" in header:
            return f"₩{value:,.0f}"
        return f"{value:,}"
    return str(value)


def preview_table_rows(ws, title: str | None, header_row: int | None, max_rows: int) -> tuple[str, list[list[str]]]:
    if title:
        for row in range(1, ws.max_row + 1):
            for col in range(1, min(ws.max_column, 4) + 1):
                if ws.cell(row, col).value == title:
                    header_row = row + 1
                    break
            if header_row:
                break
    if not header_row:
        return title or ws.title, []
    start_col = next((col for col in range(1, ws.max_column + 1) if ws.cell(header_row, col).value), 1)
    end_col = start_col
    for col in range(start_col, ws.max_column + 1):
        if ws.cell(header_row, col).value in (None, "") and col > start_col:
            break
        end_col = col
    headers = [str(ws.cell(header_row, col).value or "") for col in range(start_col, end_col + 1)]
    rows = [headers]
    for row in range(header_row + 1, min(ws.max_row, header_row + max_rows) + 1):
        if all(ws.cell(row, col).value in (None, "") for col in range(start_col, end_col + 1)):
            break
        rows.append([value_to_text(ws.cell(row, col).value, headers[col - start_col]) for col in range(start_col, end_col + 1)])
    return title or ws.title, rows


def rows_to_html(title: str, rows: list[list[str]]) -> str:
    if not rows:
        return ""
    header, body = rows[0], rows[1:]
    head_html = "".join(f"<th>{html.escape(cell)}</th>" for cell in header)
    body_html = []
    for row in body:
        cells = []
        for cell in row:
            cls = "text" if len(cell) > 16 or any(token in cell for token in ["입니다", "검토", "유지", "조정"]) else ""
            cells.append(f'<td class="{cls}">{html.escape(cell)}</td>')
        body_html.append("<tr>" + "".join(cells) + "</tr>")
    return (
        "<section>"
        f"<h2>{html.escape(title)}</h2>"
        '<div class="table-wrap"><table class="preview-table">'
        f"<thead><tr>{head_html}</tr></thead><tbody>{''.join(body_html)}</tbody>"
        "</table></div></section>"
    )


def render_preview(file_path: Path | None) -> str:
    if not file_path or not file_path.exists():
        return ""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sections = [
        preview_table_rows(wb["요약"], "채널별 요약", 5, 2),
        preview_table_rows(wb["요약"], "상품별 요약", 11, 10),
        preview_table_rows(wb["월 분석"], "월별 효율 개선 인사이트", None, 5),
        preview_table_rows(wb["Meta"], "상품별 월간 성과", None, 8),
        preview_table_rows(wb["GDN"], "상품별 월간 성과", None, 8),
    ]
    cards = "".join(rows_to_html(title, rows) for title, rows in sections)
    download_link = f"/download?id={html.escape(file_path.name)}"
    return (
        '<div class="preview">'
        '<section><div class="preview-head">'
        '<div><h2>생성 리포트 미리보기</h2><p>핵심 표만 먼저 확인하고, 전체 RAW와 상세 표는 엑셀에서 볼 수 있습니다.</p></div>'
        f'<div class="preview-actions"><a href="{download_link}">엑셀 다운로드</a></div>'
        '</div></section>'
        f'<div class="preview-grid">{cards}</div>'
        '</div>'
    )


def save_upload(field, target: Path) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("wb") as out:
        shutil.copyfileobj(field.file, out)


def generate_report(meta_path: Path, gdn_path: Path, output_path: Path) -> None:
    report = importlib.import_module(PYTHON_REPORT_MODULE)
    report.META_PATH = meta_path
    report.GDN_PATH = gdn_path
    report.OUTPUT = output_path
    report.TABLE_COUNTER = 0
    report.main()


class ReportHandler(BaseHTTPRequestHandler):
    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            self.respond_html(render_page())
            return
        if parsed.path == "/download":
            query = parse_qs(parsed.query)
            filename = safe_filename(query.get("id", [""])[0], "")
            file_path = OUTPUT_DIR / filename
            if not filename or not file_path.exists() or file_path.suffix.lower() != ".xlsx":
                self.send_error(HTTPStatus.NOT_FOUND, "파일을 찾을 수 없습니다.")
                return
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="{file_path.name}"')
            self.send_header("Content-Length", str(file_path.stat().st_size))
            self.end_headers()
            with file_path.open("rb") as f:
                shutil.copyfileobj(f, self.wfile)
            return
        if parsed.path == "/preview":
            query = parse_qs(parsed.query)
            filename = safe_filename(query.get("id", [""])[0], "")
            file_path = OUTPUT_DIR / filename
            if not filename or not file_path.exists() or file_path.suffix.lower() != ".xlsx":
                self.send_error(HTTPStatus.NOT_FOUND, "파일을 찾을 수 없습니다.")
                return
            self.respond_html(render_page(preview_file=file_path))
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        if urlparse(self.path).path != "/generate":
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        try:
            if cgi is None:
                raise RuntimeError("이 로컬 서버 모드는 Python 3.14에서 지원되지 않습니다. Render에서는 app.py를 사용하세요.")
            form = cgi.FieldStorage(
                fp=self.rfile,
                headers=self.headers,
                environ={
                    "REQUEST_METHOD": "POST",
                    "CONTENT_TYPE": self.headers.get("Content-Type", ""),
                    "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
                },
            )
            meta_field = form["meta_file"]
            gdn_field = form["gdn_file"]
            report_name = form.getfirst("report_name", "Meta_GDN_월별_성과_리포트")
            if not getattr(meta_field, "filename", "") or not getattr(gdn_field, "filename", ""):
                raise ValueError("Meta 엑셀 파일과 GDN CSV 파일을 모두 업로드해 주세요.")

            request_id = uuid.uuid4().hex[:8]
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            upload_base = UPLOAD_DIR / f"{stamp}_{request_id}"
            meta_path = upload_base / safe_filename(meta_field.filename, "meta.xlsx")
            gdn_path = upload_base / safe_filename(gdn_field.filename, "gdn.csv")
            save_upload(meta_field, meta_path)
            save_upload(gdn_field, gdn_path)

            output_name = safe_filename(report_name, "Meta_GDN_월별_성과_리포트")
            output_path = OUTPUT_DIR / f"{output_name}_{stamp}.xlsx"
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            generate_report(meta_path, gdn_path, output_path)
            self.respond_html(
                render_page(
                    "success",
                    link=f"/download?id={html.escape(output_path.name)}",
                    preview_file=output_path,
                )
            )
        except Exception as exc:
            self.respond_html(render_page("error", str(exc)), status=HTTPStatus.BAD_REQUEST)

    def respond_html(self, body: bytes, status: HTTPStatus = HTTPStatus.OK) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format: str, *args) -> None:
        return


def main() -> None:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    server = None
    port = 8765
    for candidate in range(8765, 8775):
        try:
            server = ThreadingHTTPServer(("127.0.0.1", candidate), ReportHandler)
            port = candidate
            break
        except OSError:
            continue
    if server is None:
        raise RuntimeError("사용 가능한 로컬 포트를 찾지 못했습니다.")
    print(f"http://127.0.0.1:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
