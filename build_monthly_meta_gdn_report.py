from __future__ import annotations

import csv
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries


WORKDIR = Path("/Users/yunje-ung/Documents/Codex/2026-05-28/https-docs-google-com-spreadsheets-d")
META_PATH = Path("/Users/yunje-ung/Downloads/제목-없음-1월-1-20265월-28-2026.xlsx")
GDN_PATH = Path("/Users/yunje-ung/Downloads/B2B GDN 월간 리포트 (2).csv")
OUTPUT = WORKDIR / "outputs" / "Meta_GDN_월별_성과_리포트_2026-01_05.xlsx"
TABLE_COUNTER = 0

PRODUCT_RULES = [
    ("SKT T우주패스", ["skt", "t우주", "우주패스"]),
    ("KT장기고객", ["장기고객"]),
    ("KT VVIP/VIP", ["vvip", "vip", "초이스"]),
    ("한국경제", ["한경", "한국경제"]),
    ("KT 첫가입 이벤트", ["첫가입"]),
    ("제휴상품 전체홍보", ["제휴상품전체홍보", "제휴상품 전체홍보"]),
]

NAVY = "172033"
BLUE = "3768B8"
GREEN = "2E7D59"
RED = "B54747"
GRAY = "EEF2F6"
LIGHT_BLUE = "EAF1FB"


def parse_number(value):
    if value in (None, ""):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace(",", "").replace("%", "").strip()
    return float(text) if text else 0.0


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if value in (None, "", "All"):
        return None
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def product_from_text(text):
    compact = str(text or "").lower().replace(" ", "")
    for product, keywords in PRODUCT_RULES:
        if any(keyword.lower().replace(" ", "") in compact for keyword in keywords):
            return product
    return "기타"


def campaign_display_name(channel, campaign):
    if channel == "Meta":
        return "밀리의서재 B2BC"
    return str(campaign)


def gdn_campaign_display_name(campaign):
    return product_from_text(campaign)


def month_label(day):
    return f"{day.year}-{day.month:02d}"


def load_meta_rows():
    wb = openpyxl.load_workbook(META_PATH, data_only=True, read_only=True)
    ws = wb["Raw Data Report"]
    rows = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        adset, campaign, ad_name, day_raw = row[1], row[2], row[3], row[4]
        day = parse_date(day_raw)
        if not day or not adset or campaign == "All" or ad_name == "All":
            continue
        impressions = parse_number(row[7])
        clicks = parse_number(row[8])
        spend = parse_number(row[12]) if len(row) > 12 else 0.0
        if impressions == 0 and clicks == 0 and spend == 0:
            continue
        rows.append(
            {
                "channel": "Meta",
                "product": product_from_text(adset),
                "campaign": campaign_display_name("Meta", campaign),
                "creative": str(ad_name),
                "date": day,
                "month": month_label(day),
                "status": row[5] or "",
                "type": "Paid Social",
                "impressions": impressions,
                "clicks": clicks,
                "spend": spend,
            }
        )
    return rows


def load_gdn_rows():
    with GDN_PATH.open(encoding="utf-16", newline="") as f:
        rows = list(csv.reader(f, delimiter="\t"))
    output = []
    for row in rows[3:]:
        if len(row) < 7:
            continue
        day = parse_date(row[1])
        if not day:
            continue
        impressions = parse_number(row[4])
        clicks = parse_number(row[5])
        spend = parse_number(row[8]) if len(row) > 8 else 0.0
        output.append(
            {
                "channel": "GDN",
                "product": product_from_text(row[0]),
                "campaign": gdn_campaign_display_name(row[0]),
                "creative": gdn_campaign_display_name(row[0]),
                "date": day,
                "month": month_label(day),
                "status": row[2],
                "type": row[3],
                "impressions": impressions,
                "clicks": clicks,
                "spend": spend,
            }
        )
    return output


def aggregate(rows, keys):
    acc = defaultdict(lambda: {"impressions": 0.0, "clicks": 0.0, "spend": 0.0, "count": 0})
    for row in rows:
        key = tuple(row[k] for k in keys)
        acc[key]["impressions"] += row["impressions"]
        acc[key]["clicks"] += row["clicks"]
        acc[key]["spend"] += row["spend"]
        acc[key]["count"] += 1
    result = []
    for key, val in acc.items():
        rec = dict(zip(keys, key))
        rec.update(val)
        rec["ctr"] = val["clicks"] / val["impressions"] if val["impressions"] else 0.0
        rec["cpc"] = val["spend"] / val["clicks"] if val["clicks"] else 0.0
        result.append(rec)
    return result


def with_monthly_changes(rows, identity_keys):
    output = []
    previous = {}
    for row in sorted(rows, key=lambda r: tuple(r[k] for k in identity_keys) + (r["month"],)):
        key = tuple(row[k] for k in identity_keys)
        prev = previous.get(key)
        enriched = dict(row)
        if prev:
            enriched["impressions_change"] = pct_change(row["impressions"], prev["impressions"])
            enriched["clicks_change"] = pct_change(row["clicks"], prev["clicks"])
            enriched["ctr_change"] = row["ctr"] - prev["ctr"]
            enriched["spend_change"] = pct_change(row["spend"], prev["spend"])
            enriched["cpc_change"] = pct_change(row["cpc"], prev["cpc"])
        else:
            enriched["impressions_change"] = "신규"
            enriched["clicks_change"] = "신규"
            enriched["ctr_change"] = "신규"
            enriched["spend_change"] = "신규"
            enriched["cpc_change"] = "신규"
        previous[key] = row
        output.append(enriched)
    return sorted(output, key=lambda r: (r["month"], tuple(r[k] for k in identity_keys)))


def pct_change(curr, prev):
    if prev in (None, 0):
        return "-"
    return (curr - prev) / prev


def display_money(value, channel=None):
    return value


def display_cpc(value, channel=None):
    return value


def table(ws, start_row, start_col, headers, rows, widths=None, make_table=True):
    global TABLE_COUNTER
    header_fill = PatternFill("solid", fgColor=NAVY)
    thin = Side(style="thin", color="D8DEE9")
    for c, header in enumerate(headers, start=start_col):
        cell = ws.cell(start_row, c, header)
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, row in enumerate(rows, start=start_row + 1):
        for c_idx, value in enumerate(row, start=start_col):
            cell = ws.cell(r_idx, c_idx, value)
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical="center")
    if widths:
        for offset, width in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + offset)].width = width
    if make_table and rows:
        TABLE_COUNTER += 1
        end_row = start_row + len(rows)
        end_col = start_col + len(headers) - 1
        ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}"
        excel_table = Table(displayName=f"Table{TABLE_COUNTER}", ref=ref)
        excel_table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(excel_table)
    return start_row, start_row + len(rows), start_col, start_col + len(headers) - 1


def title(ws, cell, text):
    ws[cell] = text
    ws[cell].font = Font(bold=True, size=15, color=NAVY)
    ws[cell].alignment = Alignment(vertical="center", wrap_text=False)


def subtitle(ws, cell, text):
    ws[cell] = text
    ws[cell].font = Font(bold=True, size=12, color=NAVY)


def set_formats(ws):
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.sheet_view.showGridLines = False


def normalize_alignment(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in range(1, ws.max_row + 1):
            first = ws.cell(row, 1).value
            if first in [
                "Meta/GDN 월별 성과 요약",
                "월 분석",
                "Meta",
                "GDN",
                "RAW",
                "핵심 인사이트",
                "Meta 상품별 월간 CTR 비교",
                "GDN 상품별 월간 CTR 비교",
                "월별 효율 개선 인사이트",
                "일별 상품 성과",
                "상품별 월간 성과",
                "소재별 월별 증감 분석",
                "캠페인별 월별 증감 분석",
                "소재별 성과 상세",
                "캠페인별 성과 상세",
            ]:
                ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)


def force_percent_formats(wb):
    percent_headers = {"CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용 증감률", "CPC 증감률", "클릭 비중"}
    for ws in wb.worksheets:
        for excel_table in ws.tables.values():
            min_col, min_row, max_col, max_row = range_boundaries(excel_table.ref)
            for col in range(min_col, max_col + 1):
                if ws.cell(min_row, col).value not in percent_headers:
                    continue
                for row in range(min_row + 1, max_row + 1):
                    value = ws.cell(row, col).value
                    if isinstance(value, (int, float)):
                        ws.cell(row, col).number_format = "0.00%"


def format_col_range(ws, col, start_row, end_row, number_format):
    for row in range(start_row, end_row + 1):
        cell = ws.cell(row, col)
        if isinstance(cell.value, (int, float)):
            cell.number_format = number_format


def find_row(ws, text):
    for row in range(1, ws.max_row + 1):
        if any(ws.cell(row, col).value == text for col in range(1, min(ws.max_column, 3) + 1)):
            return row
    return None


def apply_report_number_formats(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "General"

    ws = wb["요약"]
    format_col_range(ws, 2, 5, 6, "#,##0")
    format_col_range(ws, 3, 5, 6, "#,##0")
    format_col_range(ws, 4, 5, 6, "0.00%")
    format_col_range(ws, 5, 5, 6, '₩#,##0')
    format_col_range(ws, 6, 5, 6, '₩#,##0')
    product_end = (find_row(ws, "핵심 인사이트") or 23) - 2
    format_col_range(ws, 3, 11, product_end, "#,##0")
    format_col_range(ws, 4, 11, product_end, "#,##0")
    format_col_range(ws, 5, 11, product_end, "0.00%")
    format_col_range(ws, 6, 11, product_end, "0.00%")

    ws = wb["월 분석"]
    monthly_end = 3
    for row in range(4, ws.max_row + 1):
        if ws.cell(row, 1).value in (None, ""):
            monthly_end = row - 1
            break
    for section in ["Meta 상품별 월간 CTR 비교", "GDN 상품별 월간 CTR 비교"]:
        header = (find_row(ws, section) or 2) + 1
        end = header
        for row in range(header + 1, ws.max_row + 1):
            if ws.cell(row, 1).value in (None, "", "GDN 상품별 월간 CTR 비교", "월별 효율 개선 인사이트"):
                end = row - 1
                break
        for col in range(2, ws.max_column + 1):
            format_col_range(ws, col, header + 1, end, "0.00%")
    insight_header = (find_row(ws, "월별 효율 개선 인사이트") or 0) + 1
    if insight_header > 1:
        format_col_range(ws, 2, insight_header + 1, ws.max_row, "#,##0")
        format_col_range(ws, 3, insight_header + 1, ws.max_row, "#,##0")
        format_col_range(ws, 4, insight_header + 1, ws.max_row, "0.00%")

    ws = wb["Meta"]
    daily_title = find_row(ws, "일별 상품 성과")
    product_title = find_row(ws, "상품별 월간 성과")
    change_title = find_row(ws, "소재별 월별 증감 분석")
    detail_title = find_row(ws, "소재별 성과 상세")
    summary_end = product_title - 2
    format_col_range(ws, 3, 4, summary_end, "#,##0")
    format_col_range(ws, 4, 4, summary_end, "#,##0")
    format_col_range(ws, 5, 4, summary_end, "0.00%")
    format_col_range(ws, 6, 4, summary_end, "0.00%")
    format_col_range(ws, 7, 4, summary_end, "0.00%")
    format_col_range(ws, 8, 4, summary_end, "0.00%")
    format_col_range(ws, 9, 4, summary_end, '₩#,##0')
    format_col_range(ws, 10, 4, summary_end, "0.00%")
    format_col_range(ws, 11, 4, summary_end, '₩#,##0')
    format_col_range(ws, 12, 4, summary_end, "0.00%")
    product_start = product_title + 2
    product_end = daily_title - 2
    format_col_range(ws, 3, product_start, product_end, "#,##0")
    format_col_range(ws, 4, product_start, product_end, "#,##0")
    for col in [5, 6, 7, 8]:
        format_col_range(ws, col, product_start, product_end, "0.00%")
    format_col_range(ws, 9, product_start, product_end, '₩#,##0')
    format_col_range(ws, 10, product_start, product_end, "0.00%")
    format_col_range(ws, 11, product_start, product_end, '₩#,##0')
    format_col_range(ws, 12, product_start, product_end, "0.00%")
    daily_start = daily_title + 2
    daily_end = change_title - 2
    format_col_range(ws, 4, daily_start, daily_end, "#,##0")
    format_col_range(ws, 5, daily_start, daily_end, "#,##0")
    format_col_range(ws, 6, daily_start, daily_end, "0.00%")
    format_col_range(ws, 7, daily_start, daily_end, '₩#,##0')
    format_col_range(ws, 8, daily_start, daily_end, '₩#,##0')
    change_start = change_title + 2
    change_end = detail_title - 2
    format_col_range(ws, 5, change_start, change_end, "#,##0")
    format_col_range(ws, 6, change_start, change_end, "#,##0")
    for col in [7, 8, 9, 10]:
        format_col_range(ws, col, change_start, change_end, "0.00%")
    format_col_range(ws, 11, change_start, change_end, '₩#,##0')
    format_col_range(ws, 12, change_start, change_end, "0.00%")
    format_col_range(ws, 13, change_start, change_end, '₩#,##0')
    format_col_range(ws, 14, change_start, change_end, "0.00%")
    detail_start = detail_title + 2
    format_col_range(ws, 5, detail_start, ws.max_row, "#,##0")
    format_col_range(ws, 6, detail_start, ws.max_row, "#,##0")
    format_col_range(ws, 7, detail_start, ws.max_row, "0.00%")
    format_col_range(ws, 8, detail_start, ws.max_row, '₩#,##0')
    format_col_range(ws, 9, detail_start, ws.max_row, '₩#,##0')

    ws = wb["GDN"]
    daily_title = find_row(ws, "일별 상품 성과")
    product_title = find_row(ws, "상품별 월간 성과")
    change_title = find_row(ws, "캠페인별 월별 증감 분석")
    detail_title = find_row(ws, "캠페인별 성과 상세")
    summary_end = product_title - 2
    format_col_range(ws, 3, 4, summary_end, "#,##0")
    format_col_range(ws, 4, 4, summary_end, "#,##0")
    format_col_range(ws, 5, 4, summary_end, "0.00%")
    format_col_range(ws, 6, 4, summary_end, "0.00%")
    format_col_range(ws, 7, 4, summary_end, "0.00%")
    format_col_range(ws, 8, 4, summary_end, "0.00%")
    format_col_range(ws, 9, 4, summary_end, '₩#,##0')
    format_col_range(ws, 10, 4, summary_end, "0.00%")
    format_col_range(ws, 11, 4, summary_end, '₩#,##0')
    format_col_range(ws, 12, 4, summary_end, "0.00%")
    product_start = product_title + 2
    product_end = daily_title - 2
    format_col_range(ws, 3, product_start, product_end, "#,##0")
    format_col_range(ws, 4, product_start, product_end, "#,##0")
    for col in [5, 6, 7, 8]:
        format_col_range(ws, col, product_start, product_end, "0.00%")
    format_col_range(ws, 9, product_start, product_end, '₩#,##0')
    format_col_range(ws, 10, product_start, product_end, "0.00%")
    format_col_range(ws, 11, product_start, product_end, '₩#,##0')
    format_col_range(ws, 12, product_start, product_end, "0.00%")
    daily_start = daily_title + 2
    daily_end = change_title - 2
    format_col_range(ws, 4, daily_start, daily_end, "#,##0")
    format_col_range(ws, 5, daily_start, daily_end, "#,##0")
    format_col_range(ws, 6, daily_start, daily_end, "0.00%")
    format_col_range(ws, 7, daily_start, daily_end, '₩#,##0')
    format_col_range(ws, 8, daily_start, daily_end, '₩#,##0')
    change_start = change_title + 2
    change_end = detail_title - 2
    format_col_range(ws, 4, change_start, change_end, "#,##0")
    format_col_range(ws, 5, change_start, change_end, "#,##0")
    for col in [6, 7, 8, 9]:
        format_col_range(ws, col, change_start, change_end, "0.00%")
    format_col_range(ws, 10, change_start, change_end, '₩#,##0')
    format_col_range(ws, 11, change_start, change_end, "0.00%")
    format_col_range(ws, 12, change_start, change_end, '₩#,##0')
    format_col_range(ws, 13, change_start, change_end, "0.00%")
    detail_start = detail_title + 2
    format_col_range(ws, 4, detail_start, ws.max_row, "#,##0")
    format_col_range(ws, 5, detail_start, ws.max_row, "#,##0")
    format_col_range(ws, 6, detail_start, ws.max_row, "0.00%")
    format_col_range(ws, 7, detail_start, ws.max_row, '₩#,##0')
    format_col_range(ws, 8, detail_start, ws.max_row, '₩#,##0')

    ws = wb["RAW"]
    format_col_range(ws, 9, 4, ws.max_row, "#,##0")
    format_col_range(ws, 10, 4, ws.max_row, "#,##0")
    format_col_range(ws, 11, 4, ws.max_row, "0.00%")
    format_col_range(ws, 12, 4, ws.max_row, '₩#,##0')
    format_col_range(ws, 13, 4, ws.max_row, '₩#,##0')


def apply_readability_layout(wb):
    ws = wb["요약"]
    ws.merge_cells("A1:F1")
    ws.merge_cells("A2:F2")
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 78
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 24
    ws["A1"].font = Font(bold=True, size=18, color=NAVY)
    ws["A1"].alignment = Alignment(vertical="center", wrap_text=False)
    ws["A2"].alignment = Alignment(vertical="center", wrap_text=False)
    for row in range(24, 28):
        for col in [1, 2]:
            cell = ws.cell(row, col)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            cell.border = Border(
                left=Side(style="thin", color="C8D7EE"),
                right=Side(style="thin", color="C8D7EE"),
                top=Side(style="thin", color="C8D7EE"),
                bottom=Side(style="thin", color="C8D7EE"),
            )
        ws.cell(row, 1).font = Font(bold=True, color=NAVY)
        ws.row_dimensions[row].height = 34
    ws.row_dimensions[23].height = 24

    ws = wb["월 분석"]
    ws.merge_cells("A1:M1")
    ws.column_dimensions["A"].width = 28
    ws.row_dimensions[1].height = 28
    ws["A1"].font = Font(bold=True, size=18, color=NAVY)
    ws["A1"].alignment = Alignment(vertical="center", wrap_text=False)
    for section in ["Meta 상품별 월간 CTR 비교", "GDN 상품별 월간 CTR 비교"]:
        product_header = (find_row(ws, section) or 2) + 1
        ws.row_dimensions[product_header - 1].height = 24
        ws.row_dimensions[product_header].height = 44
        for cell in ws[product_header]:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[col].width = 21
    ws.column_dimensions["H"].width = 46
    ws.column_dimensions["I"].width = 13
    ws.column_dimensions["J"].width = 13
    ws.column_dimensions["K"].width = 13
    ws.column_dimensions["L"].width = 13
    ws.column_dimensions["M"].width = 13
    # Monthly insight comments need room to read; keep them in wide text columns.
    for col, width in [("E", 24), ("F", 38), ("G", 48), ("H", 54)]:
        ws.column_dimensions[col].width = width
    insight_header = find_row(ws, "월별 효율 개선 인사이트")
    if insight_header:
        for row in range(insight_header + 2, ws.max_row + 1):
            ws.row_dimensions[row].height = 48

    for sheet_name in ["Meta", "GDN", "RAW"]:
        ws = wb[sheet_name]
        end_col = min(ws.max_column, 14)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        ws.column_dimensions["A"].width = 28
        ws["A1"].font = Font(bold=True, size=18, color=NAVY)
        ws["A1"].alignment = Alignment(wrap_text=False, vertical="center")
        ws.row_dimensions[1].height = 28
        for row in range(1, ws.max_row + 1):
            first = ws.cell(row, 1).value
            if first in ["일별 상품 성과", "상품별 월간 성과", "소재별 월별 증감 분석", "캠페인별 월별 증감 분석", "소재별 성과 상세", "캠페인별 성과 상세"]:
                ws.cell(row, 1).alignment = Alignment(wrap_text=False, vertical="center")
                ws.row_dimensions[row].height = 24


def add_line_chart(ws, title_text, min_row, max_row, min_col, max_col, anchor):
    chart = LineChart()
    chart.title = title_text
    chart.height = 8
    chart.width = 18
    chart.y_axis.title = "CTR"
    chart.x_axis.title = "월"
    data = Reference(ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.numFmt = "0.00%"
    chart.style = 13
    ws.add_chart(chart, anchor)


def add_metric_line_chart(ws, title_text, header_row, max_row, category_col, metric_cols, anchor, y_title=None):
    chart = LineChart()
    chart.title = title_text
    chart.height = 7
    chart.width = 15
    if y_title:
        chart.y_axis.title = y_title
    chart.x_axis.title = "기간"
    for col in metric_cols:
        data = Reference(ws, min_col=col, max_col=col, min_row=header_row, max_row=max_row)
        chart.add_data(data, titles_from_data=True)
    cats = Reference(ws, min_col=category_col, min_row=header_row + 1, max_row=max_row)
    chart.set_categories(cats)
    chart.style = 13
    ws.add_chart(chart, anchor)


def shifted_ref(ref, row_shift=1, col_shift=1):
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    return f"{get_column_letter(min_col + col_shift)}{min_row + row_shift}:{get_column_letter(max_col + col_shift)}{max_row + row_shift}"


def add_sheet_spacers(wb):
    for ws in wb.worksheets:
        old_table_refs = {name: ws.tables[name].ref for name in ws.tables}
        ws.insert_rows(1)
        ws.insert_cols(1)
        ws.column_dimensions["A"].width = 2.5
        ws.row_dimensions[1].height = 8
        ws.freeze_panes = "B4" if ws.max_row > 4 else None
        for name, ref in old_table_refs.items():
            ws.tables[name].ref = shifted_ref(ref)


def fix_title_merges_after_spacer(wb):
    for ws in wb.worksheets:
        for merged_range in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged_range))
    wb["요약"].merge_cells("B2:G2")
    wb["요약"].merge_cells("B3:G3")
    wb["요약"]["B2"] = "Meta/GDN 월별 성과 요약"
    wb["월 분석"].merge_cells("B2:N2")
    wb["Meta"].merge_cells("B2:O2")
    wb["GDN"].merge_cells("B2:N2")
    wb["RAW"].merge_cells("B2:N2")
    for ws in wb.worksheets:
        title_cell = ws["B2"]
        title_cell.font = Font(bold=True, size=18, color=NAVY)
        title_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        ws.row_dimensions[2].height = 28
    wb["요약"]["B3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)


def apply_final_layout_after_spacer(wb):
    ws = wb["요약"]
    for col, width in {
        "A": 2.5,
        "B": 11,
        "C": 28,
        "D": 14,
        "E": 12,
        "F": 12,
        "G": 14,
    }.items():
        ws.column_dimensions[col].width = width
    for row in range(5, 8):
        ws.row_dimensions[row].height = 22
    for row in range(11, 22):
        ws.row_dimensions[row].height = 24
    ws.row_dimensions[24].height = 24
    for row, height in [(25, 30), (26, 30), (27, 30), (28, 42)]:
        if f"C{row}:G{row}" not in [str(rng) for rng in ws.merged_cells.ranges]:
            ws.merge_cells(f"C{row}:G{row}")
        ws.row_dimensions[row].height = height
        ws[f"B{row}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
        ws[f"C{row}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for row in range(1, ws.max_row + 1):
        for col in range(2, 8):
            cell = ws.cell(row, col)
            if cell.value is not None:
                left_aligned = (row in [2, 3] and col == 2) or (row in [25, 26, 27, 28] and col == 3)
                cell.alignment = Alignment(
                    horizontal="left" if left_aligned else "center",
                    vertical="center",
                    wrap_text=row in [25, 26, 27, 28],
                )

    ws = wb["월 분석"]
    for col, width in {
        "A": 2.5,
        "B": 11,
        "C": 14,
        "D": 12,
        "E": 11,
        "F": 30,
        "G": 46,
        "H": 50,
        "I": 64,
    }.items():
        ws.column_dimensions[col].width = width
    insight_header = find_row(ws, "월별 효율 개선 인사이트")
    if insight_header:
        table_header = insight_header + 1
        ws.row_dimensions[insight_header].height = 24
        ws.row_dimensions[table_header].height = 28
        for row in range(table_header + 1, min(table_header + 7, ws.max_row + 1)):
            ws.row_dimensions[row].height = 54
            for col in range(2, 10):
                ws.cell(row, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col in [6, 7, 8, 9]:
                ws.cell(row, col).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for sheet_name in ["Meta", "GDN"]:
        ws = wb[sheet_name]
        for col, width in {
            "A": 2.5,
            "B": 11,
            "C": 20,
            "D": 14,
            "E": 12,
            "F": 11,
            "G": 13,
            "H": 13,
            "I": 12,
            "J": 14,
            "K": 13,
            "L": 12,
            "M": 13,
            "N": 13,
            "O": 16,
        }.items():
            ws.column_dimensions[col].width = width
        ws["J3"] = ws["M3"].value or "각 표의 헤더 필터에서 월/상품/소재를 선택해 보세요."
        ws["M3"] = None
        ws.merge_cells("J3:O3")
        ws["J3"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        ws["J3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        ws["J3"].font = Font(color=NAVY)
        ws.row_dimensions[3].height = 24
        for row in range(1, ws.max_row + 1):
            if ws.cell(row, 2).value in [
                "상품별 월간 성과",
                "일별 상품 성과",
                "소재별 월별 증감 분석",
                "캠페인별 월별 증감 분석",
                "소재별 성과 상세",
                "캠페인별 성과 상세",
            ]:
                ws.row_dimensions[row].height = 24


def add_report_charts(wb):
    ws = wb["월 분석"]
    meta_title = find_row(ws, "Meta 상품별 월간 CTR 비교")
    if meta_title:
        header = meta_title + 1
        end = header
        for row in range(header + 1, ws.max_row + 1):
            if ws.cell(row, 2).value in (None, "", "GDN 상품별 월간 CTR 비교"):
                end = row - 1
                break
        add_line_chart(ws, "Meta 상품별 월간 CTR 비교", header, end, 2, 8, "J4")
    gdn_title = find_row(ws, "GDN 상품별 월간 CTR 비교")
    if gdn_title:
        header = gdn_title + 1
        end = header
        for row in range(header + 1, ws.max_row + 1):
            if ws.cell(row, 2).value in (None, "", "월별 효율 개선 인사이트"):
                end = row - 1
                break
        add_line_chart(ws, "GDN 상품별 월간 CTR 비교", header, end, 2, 6, "J15")

    for sheet_name in ["Meta", "GDN"]:
        ws = wb[sheet_name]
        # Monthly cost and CPC comparison
        add_metric_line_chart(ws, f"{sheet_name} 월별 비용/CPC", 4, 7 if sheet_name == "Meta" else 9, 2, [10, 12], "P4", "비용 / CPC")
        daily_title = find_row(ws, "일별 상품 성과")
        if daily_title:
            header = daily_title + 1
            end = min(header + 45, ws.max_row)
            add_metric_line_chart(ws, f"{sheet_name} 일별 CTR 추이", header, end, 2, [7], "P22", "CTR")


def ctr_pivot_rows(months, product_monthly, channel):
    products = sorted({r["product"] for r in product_monthly if r["channel"] == channel})
    lookup = {(r["month"], r["product"]): r["ctr"] for r in product_monthly if r["channel"] == channel}
    headers = ["월"] + products
    rows = [[m] + [lookup.get((m, p), "-") for p in products] for m in months]
    return headers, rows


def add_bar_chart(ws, title_text, min_row, max_row, label_col, data_col, anchor):
    chart = BarChart()
    chart.title = title_text
    chart.height = 7
    chart.width = 14
    data = Reference(ws, min_col=data_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws, min_col=label_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.style = 10
    ws.add_chart(chart, anchor)


def insight_rows(monthly, product_monthly, campaign_monthly):
    rows = []
    months = sorted({r["month"] for r in monthly})
    for month in months:
        month_rows = [r for r in monthly if r["month"] == month]
        total_impr = sum(r["impressions"] for r in month_rows)
        total_click = sum(r["clicks"] for r in month_rows)
        ctr = total_click / total_impr if total_impr else 0
        prev_month = months[months.index(month) - 1] if months.index(month) > 0 else None
        prev_ctr = None
        if prev_month:
            prev_rows = [r for r in monthly if r["month"] == prev_month]
            prev_impr = sum(r["impressions"] for r in prev_rows)
            prev_click = sum(r["clicks"] for r in prev_rows)
            prev_ctr = prev_click / prev_impr if prev_impr else None
        delta = ctr - prev_ctr if prev_ctr is not None else None
        product_candidates = [r for r in product_monthly if r["month"] == month and r["impressions"] >= 10000]
        top_product = max(product_candidates, key=lambda x: x["ctr"]) if product_candidates else None
        low_product = min(product_candidates, key=lambda x: x["ctr"]) if product_candidates else None
        campaign_candidates = [r for r in campaign_monthly if r["month"] == month and r["impressions"] >= 10000]
        low_campaign = min(campaign_candidates, key=lambda x: x["ctr"]) if campaign_candidates else None
        if delta is None:
            trend = "기준월"
            action = "초기 기준선으로 설정하고, 상품별 CTR 편차가 큰 구간을 우선 모니터링"
        elif delta >= 0.001:
            trend = f"전월 대비 CTR +{delta:.2%}p 개선"
            action = "CTR 상위 상품/소재의 메시지와 타겟을 유지하고 유사 소재 확장 검토"
        elif delta <= -0.001:
            trend = f"전월 대비 CTR {delta:.2%}p 하락"
            action = "저효율 상품/캠페인의 소재 피로도와 게재 위치를 점검하고 교체 우선순위 설정"
        else:
            trend = "CTR 보합"
            action = "노출 확대보다 클릭 효율이 높은 상품 중심으로 예산 배분 미세 조정"
        product_note = ""
        if top_product and low_product:
            product_note = f"상위: {top_product['product']} {top_product['ctr']:.2%}, 하위: {low_product['product']} {low_product['ctr']:.2%}"
        campaign_note = ""
        if low_campaign:
            campaign_note = f"개선 후보: {low_campaign['channel']} / {low_campaign['campaign']} ({low_campaign['ctr']:.2%})"
        rows.append([month, total_impr, total_click, ctr, trend, product_note, campaign_note, action])
    return rows


def main():
    meta = load_meta_rows()
    gdn = load_gdn_rows()
    all_rows = meta + gdn
    monthly = sorted(aggregate(all_rows, ["month", "channel"]), key=lambda r: (r["month"], r["channel"]))
    monthly_total = sorted(aggregate(all_rows, ["month"]), key=lambda r: r["month"])
    product_monthly = sorted(aggregate(all_rows, ["month", "channel", "product"]), key=lambda r: (r["month"], r["channel"], r["product"]))
    campaign_monthly = sorted(aggregate(all_rows, ["month", "channel", "product", "campaign"]), key=lambda r: (r["month"], r["channel"], -r["clicks"]))
    meta_campaign = sorted(aggregate(meta, ["month", "product", "campaign", "creative"]), key=lambda r: (r["month"], r["product"], -r["clicks"]))
    gdn_campaign = sorted(aggregate(gdn, ["month", "product", "campaign"]), key=lambda r: (r["month"], r["product"], -r["clicks"]))
    meta_daily = sorted(aggregate(meta, ["date", "month", "product"]), key=lambda r: (r["date"], r["product"]))
    gdn_daily = sorted(aggregate(gdn, ["date", "month", "product"]), key=lambda r: (r["date"], r["product"]))

    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "요약"
    ws_month = wb.create_sheet("월 분석")
    ws_meta = wb.create_sheet("Meta")
    ws_gdn = wb.create_sheet("GDN")
    ws_raw = wb.create_sheet("RAW")

    months = sorted({r["month"] for r in all_rows})
    channels = ["Meta", "GDN"]
    products = sorted({r["product"] for r in all_rows if r["product"] != "기타"})

    # 요약
    title(ws_summary, "A1", "Meta/GDN 월별 성과 요약")
    ws_summary["A2"] = f"분석 기간: {months[0]} ~ {months[-1]} (원본 기준 2026-01-01 ~ 2026-05-28)"
    totals_by_channel = sorted(aggregate(all_rows, ["channel"]), key=lambda r: r["channel"])
    table(
        ws_summary,
        4,
        1,
        ["채널", "노출", "클릭", "CTR", "비용", "CPC"],
        [
            [
                r["channel"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                display_money(r["spend"], r["channel"]),
                display_cpc(r["cpc"], r["channel"]),
            ]
            for r in totals_by_channel
        ],
        [12, 14, 12, 12, 18, 12],
    )

    product_total = sorted(aggregate(all_rows, ["channel", "product"]), key=lambda r: -r["clicks"])
    table(
        ws_summary,
        10,
        1,
        ["채널", "상품", "노출", "클릭", "CTR", "클릭 비중"],
        [
            [
                r["channel"],
                r["product"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["clicks"] / sum(x["clicks"] for x in product_total) if product_total else 0,
            ]
            for r in product_total
        ],
        [12, 18, 14, 12, 12, 12],
    )
    subtitle(ws_summary, "A23", "핵심 인사이트")
    insights = insight_rows(monthly, product_monthly, campaign_monthly)
    best_channel = max(totals_by_channel, key=lambda r: r["ctr"])
    best_product = max([r for r in product_total if r["impressions"] >= 10000], key=lambda r: r["ctr"])
    most_click = max(product_total, key=lambda r: r["clicks"])
    summary_notes = [
        f"전체 기준 CTR 최고 채널은 {best_channel['channel']}({best_channel['ctr']:.2%})입니다.",
        f"노출 1만 이상 기준 CTR 최고 상품은 {best_product['channel']} / {best_product['product']}({best_product['ctr']:.2%})입니다.",
        f"클릭 기여가 가장 큰 상품은 {most_click['channel']} / {most_click['product']}({most_click['clicks']:,.0f} 클릭)입니다.",
        f"{months[-1]}은 5월 28일까지의 부분월 데이터라 1~4월과 총량 비교 시 기간 차이를 감안해야 합니다.",
    ]
    for idx, note in enumerate(summary_notes, start=24):
        ws_summary.cell(idx, 1, f"인사이트 {idx - 23}")
        ws_summary.cell(idx, 2, note)

    month_rows = []
    meta_month_enriched = with_monthly_changes(sorted(aggregate(meta, ["month", "channel"]), key=lambda r: r["month"]), ["channel"])
    prev_by_channel = {}
    for r in monthly:
        prev = prev_by_channel.get(r["channel"])
        month_rows.append(
            [
                r["month"],
                r["channel"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                pct_change(r["impressions"], prev["impressions"]) if prev else "신규",
                pct_change(r["clicks"], prev["clicks"]) if prev else "신규",
                (r["ctr"] - prev["ctr"]) if prev else "신규",
                display_money(r["spend"], r["channel"]),
                display_cpc(r["cpc"], r["channel"]),
            ]
        )
        prev_by_channel[r["channel"]] = r

    # 월 분석
    title(ws_month, "A1", "월 분석")
    subtitle(ws_month, "A3", "Meta 상품별 월간 CTR 비교")
    meta_pivot_header, meta_pivot_rows = ctr_pivot_rows(months, product_monthly, "Meta")
    _, meta_pivot_end, _, meta_pivot_last_col = table(
        ws_month,
        4,
        1,
        meta_pivot_header,
        meta_pivot_rows,
        [11] + [20] * (len(meta_pivot_header) - 1),
    )

    gdn_start = meta_pivot_end + 5
    subtitle(ws_month, f"A{gdn_start}", "GDN 상품별 월간 CTR 비교")
    gdn_pivot_header, gdn_pivot_rows = ctr_pivot_rows(months, product_monthly, "GDN")
    _, gdn_pivot_end, _, gdn_pivot_last_col = table(
        ws_month,
        gdn_start + 1,
        1,
        gdn_pivot_header,
        gdn_pivot_rows,
        [11] + [20] * (len(gdn_pivot_header) - 1),
    )

    insight_start = gdn_pivot_end + 4
    subtitle(ws_month, f"A{insight_start}", "월별 효율 개선 인사이트")
    table(
        ws_month,
        insight_start + 1,
        1,
        ["월", "노출", "클릭", "CTR", "흐름", "상품 포인트", "개선 후보", "권장 액션"],
        insights,
        [11, 14, 12, 11, 24, 38, 50, 52],
    )

    # Meta
    title(ws_meta, "A1", "Meta")
    ws_meta["L1"] = "필터 팁"
    ws_meta["L2"] = "각 표의 헤더 필터에서 월/상품/소재를 선택해 보세요."
    ws_meta.column_dimensions["L"].width = 36
    table(
        ws_meta,
        3,
        1,
        ["월", "채널", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["channel"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in meta_month_enriched
        ],
        [11, 10, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    meta_month_product = with_monthly_changes(
        sorted(aggregate(meta, ["month", "product"]), key=lambda r: (r["month"], r["product"])),
        ["product"],
    )
    meta_product_row = 3 + len(meta_month_enriched) + 3
    subtitle(ws_meta, f"A{meta_product_row}", "상품별 월간 성과")
    table(
        ws_meta,
        meta_product_row + 1,
        1,
        ["월", "상품", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["product"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in meta_month_product
        ],
        [11, 18, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    meta_daily_row = meta_product_row + 1 + len(meta_month_product) + 3
    subtitle(ws_meta, f"A{meta_daily_row}", "일별 상품 성과")
    table(
        ws_meta,
        meta_daily_row + 1,
        1,
        ["일자", "월", "상품", "노출", "클릭", "CTR", "비용", "CPC"],
        [[r["date"], r["month"], r["product"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]] for r in meta_daily],
        [13, 11, 18, 14, 12, 11, 14, 12],
    )
    meta_change = with_monthly_changes(meta_campaign, ["product", "campaign", "creative"])
    meta_change_row = meta_daily_row + 1 + len(meta_daily) + 3
    subtitle(ws_meta, f"A{meta_change_row}", "소재별 월별 증감 분석")
    table(
        ws_meta,
        meta_change_row + 1,
        1,
        ["월", "상품", "캠페인", "소재", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["product"],
                r["campaign"],
                r["creative"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in meta_change
        ],
        [11, 18, 34, 34, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    meta_detail_row = meta_change_row + 1 + len(meta_change) + 3
    subtitle(ws_meta, f"A{meta_detail_row}", "소재별 성과 상세")
    table(
        ws_meta,
        meta_detail_row + 1,
        1,
        ["월", "상품", "캠페인", "소재", "노출", "클릭", "CTR", "비용", "CPC"],
        [
            [r["month"], r["product"], r["campaign"], r["creative"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]]
            for r in meta_campaign
        ],
        [11, 18, 34, 34, 14, 12, 11, 14, 12],
    )

    # GDN
    title(ws_gdn, "A1", "GDN")
    ws_gdn["L1"] = "필터 팁"
    ws_gdn["L2"] = "각 표의 헤더 필터에서 월/상품/캠페인을 선택해 보세요."
    ws_gdn.column_dimensions["L"].width = 36
    table(
        ws_gdn,
        3,
        1,
        ["월", "채널", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["channel"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in with_monthly_changes(sorted(aggregate(gdn, ["month", "channel"]), key=lambda x: x["month"]), ["channel"])
        ],
        [11, 10, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    gdn_month_product = with_monthly_changes(
        sorted(aggregate(gdn, ["month", "product"]), key=lambda r: (r["month"], r["product"])),
        ["product"],
    )
    gdn_product_row = 3 + len([row for row in month_rows if row[1] == "GDN"]) + 3
    subtitle(ws_gdn, f"A{gdn_product_row}", "상품별 월간 성과")
    table(
        ws_gdn,
        gdn_product_row + 1,
        1,
        ["월", "상품", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["product"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in gdn_month_product
        ],
        [11, 18, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    gdn_daily_row = gdn_product_row + 1 + len(gdn_month_product) + 3
    subtitle(ws_gdn, f"A{gdn_daily_row}", "일별 상품 성과")
    table(
        ws_gdn,
        gdn_daily_row + 1,
        1,
        ["일자", "월", "상품", "노출", "클릭", "CTR", "비용", "CPC"],
        [[r["date"], r["month"], r["product"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]] for r in gdn_daily],
        [13, 11, 18, 14, 12, 11, 14, 12],
    )
    gdn_change = with_monthly_changes(gdn_campaign, ["product", "campaign"])
    gdn_change_row = gdn_daily_row + 1 + len(gdn_daily) + 3
    subtitle(ws_gdn, f"A{gdn_change_row}", "캠페인별 월별 증감 분석")
    table(
        ws_gdn,
        gdn_change_row + 1,
        1,
        ["월", "상품", "캠페인", "노출", "클릭", "CTR", "노출 증감률", "클릭 증감률", "CTR 증감", "비용", "비용 증감률", "CPC", "CPC 증감률"],
        [
            [
                r["month"],
                r["product"],
                r["campaign"],
                r["impressions"],
                r["clicks"],
                r["ctr"],
                r["impressions_change"],
                r["clicks_change"],
                r["ctr_change"],
                r["spend"],
                r["spend_change"],
                r["cpc"],
                r["cpc_change"],
            ]
            for r in gdn_change
        ],
        [11, 18, 34, 14, 12, 11, 13, 13, 12, 14, 13, 12, 13],
    )
    gdn_detail_row = gdn_change_row + 1 + len(gdn_change) + 3
    subtitle(ws_gdn, f"A{gdn_detail_row}", "캠페인별 성과 상세")
    table(
        ws_gdn,
        gdn_detail_row + 1,
        1,
        ["월", "상품", "캠페인", "노출", "클릭", "CTR", "비용", "CPC"],
        [[r["month"], r["product"], r["campaign"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]] for r in gdn_campaign],
        [11, 18, 34, 14, 12, 11, 14, 12],
    )

    # RAW
    title(ws_raw, "A1", "RAW")
    raw_rows = []
    for row in sorted(all_rows, key=lambda r: (r["channel"], r["date"], r["product"], r["campaign"], r["creative"])):
        raw_rows.append(
            [
                row["channel"],
                row["date"],
                row["month"],
                row["product"],
                row["campaign"],
                row["creative"],
                row["status"],
                row["type"],
                row["impressions"],
                row["clicks"],
                row["clicks"] / row["impressions"] if row["impressions"] else 0,
                display_money(row["spend"], row["channel"]),
                display_cpc(row["spend"] / row["clicks"] if row["clicks"] else 0, row["channel"]),
            ]
        )
    table(
        ws_raw,
        3,
        1,
        ["채널", "일자", "월", "상품", "캠페인", "소재/항목", "상태", "유형", "노출", "클릭", "CTR", "비용", "CPC"],
        raw_rows,
        [10, 13, 11, 18, 34, 34, 12, 14, 14, 12, 11, 18, 12],
    )

    for ws in wb.worksheets:
        set_formats(ws)
        ws.freeze_panes = "A3" if ws.max_row > 3 else None
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                if cell.row % 2 == 0 and cell.fill.fill_type is None:
                    cell.fill = PatternFill("solid", fgColor="FAFBFC")

    apply_report_number_formats(wb)
    apply_readability_layout(wb)
    force_percent_formats(wb)
    normalize_alignment(wb)
    add_sheet_spacers(wb)
    fix_title_merges_after_spacer(wb)
    force_percent_formats(wb)
    apply_final_layout_after_spacer(wb)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
