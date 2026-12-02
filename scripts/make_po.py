"""F6. "견적확정" 품목으로 공급사별 한 장짜리 발주서를 만든다. BOM을 바꾸지 않는다.

사용법:
    python scripts/make_po.py --supplier 클로드정밀 --date 2026-12-09

결과: work/orders/PO-20261209-S02.xlsx
단가는 BOM, 납기는 work/extracted/의 최신 견적서, 발주처 정보는 samples/scenario.json에서 읽는다.
"""

import argparse
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

from common import (
    QUOTE_TYPES, ROOT, Bom, ToolError, add_common_args, find_supplier, item_label,
    load_document, load_suppliers, match_items, parse_date, print_table, print_warnings,
    read_json, run, show,
)

HEADER = ["No", "도면번호/형번", "품명", "재질", "후처리", "수량", "단위", "단가(원)", "금액(원)", "납기"]
WIDTHS = (6, 19, 18, 14, 18, 7, 7, 12, 13, 8)
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL = PatternFill("solid", fgColor="D9E1F2")
CENTER = Alignment(horizontal="center", vertical="center")


def po_number(day, supplier):
    return f"PO-{day:%Y%m%d}-{supplier['코드']}"


def latest_quote(work, supplier_name):
    """날짜가 가장 늦은 견적서. 같은 날이면 재견적서가 우선. 없으면 None."""
    quotes = []
    for path in sorted((work / "extracted").glob("*.json")):
        if path.name.endswith(".reconcile.json"):
            continue
        data = read_json(path)
        if data.get("문서종류") in QUOTE_TYPES and data.get("공급사") == supplier_name:
            doc, _ = load_document(path, QUOTE_TYPES)
            quotes.append(doc)
    return max(quotes, key=lambda d: (d["날짜"] or "", d["문서종류"] == "재견적서"), default=None)


def lead_times(quote, rows):
    """({엑셀 행: 납기 일수}, 경고 목록). 단가가 BOM과 다르면 반영된 견적이 아니므로 쓰지 않는다."""
    days, warnings = {}, []
    for item, row, _ in match_items(quote["품목"] if quote else [], rows):
        if row and item["단가"] == row["단가"]:
            days[row["행"]] = item["lead_time_days"]
        elif row:
            warnings.append(
                f"{item_label(row)}: 최신 견적서({quote['문서번호']})의 단가가 BOM과 달라 "
                "납기를 비워 둠"
            )
            days[row["행"]] = None
    for row in rows:
        if row["행"] not in days:
            warnings.append(f"{item_label(row)}: 견적서를 찾지 못해 납기를 비워 둠")
        elif days[row["행"]] is None and not any(item_label(row) in w for w in warnings):
            warnings.append(f"{item_label(row)}: 견적서에 납기가 없어 비워 둠")
    return days, warnings


def write_po(path, number, day, buyer, supplier, lines, totals):
    wb = Workbook()
    ws = wb.active
    ws.title = "발주서"
    ws.merge_cells("A1:J1")
    ws["A1"] = "발  주  서"
    ws["A1"].font = Font(bold=True, size=20)
    ws["A1"].alignment = CENTER
    ws.row_dimensions[1].height = 36

    ws["A3"], ws["C3"] = "발주번호", number
    ws["G3"], ws["H3"] = "발주일", day
    ws["H3"].number_format = "yyyy-mm-dd"
    ws["H3"].alignment = Alignment(horizontal="left")
    info = [
        ("발주처", buyer["회사"], "공급사", supplier["공급사"]),
        ("담당", f"{buyer['부서']} {buyer['담당자']}", "담당", supplier["담당자"]),
        ("이메일", buyer["이메일"], "이메일", supplier["이메일"]),
        ("주소", buyer["주소"], "코드", supplier["코드"]),
    ]
    for row, (label1, value1, label2, value2) in enumerate(info, 4):
        ws.cell(row, 1, label1)
        ws.cell(row, 3, value1)
        ws.cell(row, 7, label2)
        ws.cell(row, 8, value2)
    for row in range(3, 8):
        for cell in ws[f"A{row}:J{row}"][0]:
            cell.border = BOX
        for area in (f"A{row}:B{row}", f"C{row}:F{row}", f"H{row}:J{row}"):
            ws.merge_cells(area)
        for column in "AG":
            ws[f"{column}{row}"].font = Font(bold=True)
            ws[f"{column}{row}"].fill = FILL
            ws[f"{column}{row}"].alignment = CENTER

    ws["A9"] = "아래와 같이 발주합니다. (단가·금액은 부가세 별도)"
    for row, values in enumerate([HEADER, *lines], 10):
        for column, value in enumerate(values, 1):
            cell = ws.cell(row, column, value)
            cell.border = BOX
            if row == 10:
                cell.font, cell.fill, cell.alignment = Font(bold=True), FILL, CENTER
            elif column in (1, 6, 7, 10):
                cell.alignment = CENTER
            if row > 10 and column in (8, 9):
                cell.number_format = "#,##0"
            elif row > 10 and column == 10:
                cell.number_format = '0"일"'
    for label, amount in totals:
        row += 1
        ws.cell(row, 1, label).alignment = Alignment(horizontal="right")
        ws.cell(row, 9, amount).number_format = "#,##0"
        for cell in ws[f"A{row}:J{row}"][0]:
            cell.border = BOX
            cell.font = Font(bold=label == "합계")
        ws.merge_cells(f"A{row}:H{row}")
    ws.cell(row + 2, 1, "※ 납기는 발주일로부터의 일수이며, 견적서에 적힌 값입니다.")

    for column, width in zip("ABCDEFGHIJ", WIDTHS):
        ws.column_dimensions[column].width = width
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def make_po(args):
    day = parse_date(args.date)
    supplier = find_supplier(load_suppliers(args.data), args.supplier)
    rows = Bom(args.bom).of_supplier(supplier["공급사"])
    for row in rows:
        if row["상태"] != "견적확정":
            raise ToolError(
                f"견적확정 상태에서만 발주서를 만들 수 있습니다. "
                f"{item_label(row)}의 상태: {row['상태']}"
            )
        if row["단가"] is None:
            raise ToolError(f"단가가 없습니다: {item_label(row)}")
    buyer = read_json(args.scenario).get("발주처")
    if not buyer:
        raise ToolError(f"발주처 정보가 없습니다: {show(args.scenario)}")

    days, warnings = lead_times(latest_quote(args.work, supplier["공급사"]), rows)
    lines = [
        [n, row["도면번호/형번"], row["품명"], row["재질"], row["후처리"], row["수량"],
         row["단위"], row["단가"], row["수량"] * row["단가"], days.get(row["행"])]
        for n, row in enumerate(rows, 1)
    ]
    supply = sum(line[8] for line in lines)
    totals = [("공급가액", supply), ("부가세", supply // 10), ("합계", supply + supply // 10)]

    number = po_number(day, supplier)
    print(f"발주서 {number} / {supplier['공급사']} / 발주일 {day}")
    print_table(HEADER, lines)
    print(" / ".join(f"{label} {amount:,}" for label, amount in totals))
    print_warnings(warnings)
    path = args.work / "orders" / f"{number}.xlsx"
    if args.dry_run:
        print(f"[DRY-RUN] 저장하지 않았습니다: {show(path)}")
        return
    write_po(path, number, day, buyer, supplier, lines, totals)
    print(f"저장: {show(path)}")


def main(argv=None):
    parser = argparse.ArgumentParser(description="발주서 생성")
    add_common_args(parser)
    parser.add_argument("--supplier", required=True, help="공급사명 또는 코드")
    parser.add_argument("--date", required=True, help="발주일 YYYY-MM-DD")
    parser.add_argument(
        "--scenario", type=Path, default=ROOT / "samples" / "scenario.json",
        help="발주처 정보가 있는 파일",
    )
    return run(make_po, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
