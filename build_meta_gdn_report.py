from __future__ import annotations

import csv
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


WORKDIR = Path("/Users/yunje-ung/Documents/Codex/2026-05-28/https-docs-google-com-spreadsheets-d")
META_PATH = Path("/Users/yunje-ung/Downloads/제목-없음-5월-1-20265월-28-2026.xlsx")
GDN_PATH = Path("/Users/yunje-ung/Downloads/B2B GDN 월간 리포트.csv")
OUTPUT_DIR = WORKDIR / "outputs"
OUTPUT_PATH = OUTPUT_DIR / "Meta_GDN_성과_리포트_2026-05.xlsx"


PRODUCT_RULES = [
    ("SKT T우주패스", ["skt", "t우주", "우주패스"]),
    ("KT장기고객", ["장기고객"]),
    ("VVIP/VIP", ["vvip", "vip", "초이스"]),
    ("한국경제", ["한경", "한국경제"]),
    ("KT 첫가입 이벤트", ["첫가입"]),
]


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
    lowered = str(text or "").lower().replace(" ", "")
    for product, keywords in PRODUCT_RULES:
        if any(keyword.lower().replace(" ", "") in lowered for keyword in keywords):
            return product
    return "기타"


def load_meta_rows():
    wb = openpyxl.load_workbook(META_PATH, data_only=True, read_only=True)
    ws = wb["Raw Data Report"]
    rows = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        adset = row[1]
        campaign = row[2]
        ad = row[3]
        day = parse_date(row[4])
        if not day or not adset or str(adset) == "광고 세트 이름":
            continue
        if campaign == "All" or ad == "All":
            continue
        impressions = parse_number(row[7])
        clicks = parse_number(row[8])
        spend = parse_number(row[12]) if len(row) > 12 else 0.0
        if impressions == 0 and clicks == 0:
            continue
        rows.append(
            {
                "source": "Meta",
                "product": product_from_text(adset),
                "campaign": campaign,
                "item": ad,
                "date": day,
                "status": row[5] or "",
                "type": "Paid Social",
                "impressions": impressions,
                "clicks": clicks,
                "ctr": clicks / impressions if impressions else 0,
                "spend": spend,
                "raw_product": adset,
            }
        )
    return rows


def load_gdn_rows():
    with GDN_PATH.open(encoding="utf-16", newline="") as f:
        rows = list(csv.reader(f, delimiter="\t"))
    data = []
    for row in rows[3:]:
        if len(row) < 7 or not row[0]:
            continue
        day = parse_date(row[1])
        impressions = parse_number(row[4])
        clicks = parse_number(row[5])
        data.append(
            {
                "source": "GDN",
                "product": product_from_text(row[0]),
                "campaign": row[0],
                "item": row[0],
                "date": day,
                "status": row[2],
                "type": row[3],
                "impressions": impressions,
                "clicks": clicks,
                "ctr": clicks / impressions if impressions else 0,
                "spend": 0.0,
                "raw_product": row[0],
            }
        )
    return data


def aggregate(rows, keys):
    agg = defaultdict(lambda: {"impressions": 0.0, "clicks": 0.0, "spend": 0.0, "count": 0})
    for row in rows:
        key = tuple(row[k] for k in keys)
        agg[key]["impressions"] += row["impressions"]
        agg[key]["clicks"] += row["clicks"]
        agg[key]["spend"] += row["spend"]
        agg[key]["count"] += 1
    output = []
    for key, val in agg.items():
        record = dict(zip(keys, key))
        record.update(val)
        record["ctr"] = val["clicks"] / val["impressions"] if val["impressions"] else 0
        record["cpc"] = val["spend"] / val["clicks"] if val["clicks"] else 0
        output.append(record)
    return output


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="172033")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D8DEE9")
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center")
            cell.border = Border(bottom=thin)
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = header_font
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def set_widths(ws, widths):
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def write_rows(ws, headers, rows):
    ws.append(headers)
    for row in rows:
        ws.append(row)
    style_sheet(ws)


def apply_formats(ws, pct_cols=(), number_cols=(), money_cols=()):
    for col in pct_cols:
        for cell in ws[col][1:]:
            cell.number_format = "0.00%"
    for col in number_cols:
        for cell in ws[col][1:]:
            cell.number_format = "#,##0"
    for col in money_cols:
        for cell in ws[col][1:]:
            cell.number_format = '₩#,##0'


def add_line_chart(ws, title, data_min_col, data_max_col, min_row, max_row, anchor):
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = "CTR"
    chart.x_axis.title = "일자"
    chart.height = 8
    chart.width = 18
    data = Reference(ws, min_col=data_min_col, max_col=data_max_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws, min_col=1, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.numFmt = "0.00%"
    chart.style = 13
    ws.add_chart(chart, anchor)


def add_bar_chart(ws, title, data_col, label_col, min_row, max_row, anchor):
    chart = BarChart()
    chart.type = "bar"
    chart.title = title
    chart.height = 7
    chart.width = 15
    data = Reference(ws, min_col=data_col, min_row=min_row, max_row=max_row)
    cats = Reference(ws, min_col=label_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.style = 10
    ws.add_chart(chart, anchor)


def main():
    meta_rows = load_meta_rows()
    gdn_rows = load_gdn_rows()
    all_rows = meta_rows + gdn_rows

    by_source = sorted(aggregate(all_rows, ["source"]), key=lambda x: x["source"])
    by_product = sorted(
        aggregate(all_rows, ["source", "product"]),
        key=lambda x: (x["source"], -x["clicks"], x["product"]),
    )
    by_campaign = sorted(
        aggregate(all_rows, ["source", "product", "campaign"]),
        key=lambda x: -x["clicks"],
    )
    by_daily_product = sorted(aggregate(all_rows, ["source", "product", "date"]), key=lambda x: (x["source"], x["product"], x["date"]))

    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"

    ws_summary = wb.create_sheet("성과 요약")
    summary_rows = [
        [
            r["source"],
            r["impressions"],
            r["clicks"],
            r["ctr"],
            r["spend"],
            r["cpc"],
        ]
        for r in by_source
    ]
    write_rows(ws_summary, ["채널", "노출", "클릭", "CTR", "비용", "CPC"], summary_rows)
    set_widths(ws_summary, [14, 14, 12, 12, 14, 12])
    apply_formats(ws_summary, pct_cols=["D"], number_cols=["B", "C"], money_cols=["E", "F"])

    product_rows = [
        [r["source"], r["product"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]]
        for r in by_product
    ]
    ws_product = wb.create_sheet("상품별 성과")
    write_rows(ws_product, ["채널", "상품", "노출", "클릭", "CTR", "비용", "CPC"], product_rows)
    set_widths(ws_product, [12, 18, 14, 12, 12, 14, 12])
    apply_formats(ws_product, pct_cols=["E"], number_cols=["C", "D"], money_cols=["F", "G"])
    add_bar_chart(ws_product, "상품별 클릭 수", 4, 2, 1, min(ws_product.max_row, 12), "I2")

    campaign_rows = [
        [r["source"], r["product"], r["campaign"], r["impressions"], r["clicks"], r["ctr"], r["spend"], r["cpc"]]
        for r in by_campaign
    ]
    ws_campaign = wb.create_sheet("캠페인별 성과")
    write_rows(ws_campaign, ["채널", "상품", "캠페인", "노출", "클릭", "CTR", "비용", "CPC"], campaign_rows)
    set_widths(ws_campaign, [12, 18, 42, 14, 12, 12, 14, 12])
    apply_formats(ws_campaign, pct_cols=["F"], number_cols=["D", "E"], money_cols=["G", "H"])

    ws_daily = wb.create_sheet("일자별 상품 CTR")
    daily_rows = [
        [r["source"], r["product"], r["date"], r["impressions"], r["clicks"], r["ctr"]]
        for r in by_daily_product
    ]
    write_rows(ws_daily, ["채널", "상품", "일자", "노출", "클릭", "CTR"], daily_rows)
    set_widths(ws_daily, [12, 18, 13, 14, 12, 12])
    apply_formats(ws_daily, pct_cols=["F"], number_cols=["D", "E"])

    products_by_source = defaultdict(list)
    dates_by_source = defaultdict(set)
    ctr_lookup = {}
    for row in by_daily_product:
        products_by_source[row["source"]].append(row["product"])
        dates_by_source[row["source"]].add(row["date"])
        ctr_lookup[(row["source"], row["product"], row["date"])] = row["ctr"]
    for source in products_by_source:
        products_by_source[source] = sorted(set(products_by_source[source]))

    ws_chart = wb.create_sheet("CTR 비교 그래프")
    start_row = 1
    chart_positions = {"Meta": "J2", "GDN": "J24"}
    for source in ["Meta", "GDN"]:
        products = products_by_source.get(source, [])
        dates = sorted(dates_by_source.get(source, []))
        if not products or not dates:
            continue
        ws_chart.cell(start_row, 1, f"{source} 상품별 일자 CTR")
        ws_chart.cell(start_row, 1).font = Font(bold=True, size=13)
        header_row = start_row + 1
        ws_chart.cell(header_row, 1, "일자")
        for idx, product in enumerate(products, start=2):
            ws_chart.cell(header_row, idx, product)
        for r_idx, day in enumerate(dates, start=header_row + 1):
            ws_chart.cell(r_idx, 1, day)
            ws_chart.cell(r_idx, 1).number_format = "yyyy-mm-dd"
            for c_idx, product in enumerate(products, start=2):
                value = ctr_lookup.get((source, product, day))
                ws_chart.cell(r_idx, c_idx, value if value is not None else None)
                ws_chart.cell(r_idx, c_idx).number_format = "0.00%"
        for c in range(1, len(products) + 2):
            cell = ws_chart.cell(header_row, c)
            cell.fill = PatternFill("solid", fgColor="172033")
            cell.font = Font(color="FFFFFF", bold=True)
        add_line_chart(
            ws_chart,
            f"{source} 상품별 CTR 일자 비교",
            2,
            len(products) + 1,
            header_row,
            header_row + len(dates),
            chart_positions[source],
        )
        start_row = header_row + len(dates) + 5
    set_widths(ws_chart, [13, 18, 18, 18, 18, 18, 18, 18])

    clean_headers = ["채널", "상품", "캠페인", "광고/항목", "일자", "상태", "유형", "노출", "클릭", "CTR", "비용", "원본 상품/캠페인명"]
    clean_rows = [
        [
            r["source"],
            r["product"],
            r["campaign"],
            r["item"],
            r["date"],
            r["status"],
            r["type"],
            r["impressions"],
            r["clicks"],
            r["ctr"],
            r["spend"],
            r["raw_product"],
        ]
        for r in sorted(all_rows, key=lambda x: (x["source"], x["product"], x["date"], x["item"]))
    ]
    ws_clean = wb.create_sheet("정리 Raw")
    write_rows(ws_clean, clean_headers, clean_rows)
    set_widths(ws_clean, [10, 18, 36, 36, 13, 12, 14, 14, 12, 12, 14, 28])
    apply_formats(ws_clean, pct_cols=["J"], number_cols=["H", "I"], money_cols=["K"])

    # Dashboard last, using linked summary values for a compact first view.
    ws_dash["A1"] = "Meta/GDN 성과 리포트"
    ws_dash["A1"].font = Font(bold=True, size=18, color="172033")
    ws_dash["A2"] = "기간: 2026-05-01 ~ 2026-05-28"
    ws_dash["A4"] = "채널"
    ws_dash["B4"] = "노출"
    ws_dash["C4"] = "클릭"
    ws_dash["D4"] = "CTR"
    ws_dash["E4"] = "비용"
    for col in range(1, 6):
        ws_dash.cell(4, col).fill = PatternFill("solid", fgColor="172033")
        ws_dash.cell(4, col).font = Font(color="FFFFFF", bold=True)
    for idx, r in enumerate(by_source, start=5):
        ws_dash.cell(idx, 1, r["source"])
        ws_dash.cell(idx, 2, r["impressions"])
        ws_dash.cell(idx, 3, r["clicks"])
        ws_dash.cell(idx, 4, r["ctr"])
        ws_dash.cell(idx, 5, r["spend"])
    ws_dash["A9"] = "핵심 인사이트"
    ws_dash["A9"].font = Font(bold=True, size=13)
    total_impressions = sum(r["impressions"] for r in all_rows)
    total_clicks = sum(r["clicks"] for r in all_rows)
    total_ctr = total_clicks / total_impressions if total_impressions else 0
    top_product = max(by_product, key=lambda x: x["clicks"])
    top_ctr = max([r for r in by_product if r["impressions"] >= 10000], key=lambda x: x["ctr"])
    insights = [
        f"전체 노출 {total_impressions:,.0f}, 클릭 {total_clicks:,.0f}, 가중 CTR {total_ctr:.2%}",
        f"클릭 기여가 가장 큰 상품: {top_product['source']} / {top_product['product']} ({top_product['clicks']:,.0f} 클릭)",
        f"노출 1만 이상 기준 CTR 최고 상품: {top_ctr['source']} / {top_ctr['product']} ({top_ctr['ctr']:.2%})",
    ]
    for idx, text in enumerate(insights, start=10):
        ws_dash.cell(idx, 1, text)
    apply_formats(ws_dash, pct_cols=["D"], number_cols=["B", "C"], money_cols=["E"])
    set_widths(ws_dash, [24, 16, 14, 12, 14, 14])
    for row in ws_dash.iter_rows(min_row=1, max_row=12, min_col=1, max_col=6):
        for cell in row:
            cell.alignment = Alignment(vertical="center")

    # Put a summary chart on dashboard.
    chart = BarChart()
    chart.title = "채널별 클릭 수"
    chart.height = 7
    chart.width = 12
    chart.add_data(Reference(ws_dash, min_col=3, min_row=4, max_row=4 + len(by_source)), titles_from_data=True)
    chart.set_categories(Reference(ws_dash, min_col=1, min_row=5, max_row=4 + len(by_source)))
    ws_dash.add_chart(chart, "G4")

    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(OUTPUT_PATH)


if __name__ == "__main__":
    main()
