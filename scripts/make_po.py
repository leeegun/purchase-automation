"""F6. "견적확정" 품목으로 공급사별 한 장짜리 발주서를 만든다. BOM을 바꾸지 않는다.

사용법:
    python scripts/make_po.py --supplier 클로드정밀 --date 2026-12-09
    python scripts/make_po.py --supplier 클로드정밀 --date 2026-12-09 --mail --note "운반비 별도"

결과: work/orders/PO-20261209-S02.xlsx
      --mail이면 work/mail/<날짜시각>_order_S02.md (status: 초안, 발주서 첨부)
단가는 BOM, 납기는 work/extracted/의 최신 견적서, 프로젝트·발주처 정보는 data/project.json에서 읽는다.
--dry-run은 확정 전("견적수신")에도 쓸 수 있고 아무것도 저장하지 않는다.
이미 발주 메일을 발송한 공급사는 다시 만들지 않는다.
"""

import argparse
import csv
import re
import sys
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

from common import (
    QUOTE_TYPES, Bom, ToolError, add_common_args, find_supplier, item_label, load_document,
    load_suppliers, match_items, parse_date, print_table, print_warnings, read_json,
    run, show, text_width,
)

HEADER = ["No", "도면번호/형번", "품명", "재질", "후처리", "수량", "단위", "단가(원)", "금액(원)", "납기"]
WIDTHS = (6, 19, 18, 14, 18, 7, 7, 12, 13, 8)
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL = PatternFill("solid", fgColor="D9E1F2")
CENTER = Alignment(horizontal="center", vertical="center")
WEEKDAYS = "월화수목금토일"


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


def load_project(data_dir):
    """data/project.json의 (프로젝트, 발주처)."""
    path = data_dir / "project.json"
    info = read_json(path)
    project, buyer = info.get("프로젝트") or {}, info.get("발주처") or {}
    missing = [key for key in ("회사", "부서", "담당자", "이메일", "주소") if not buyer.get(key)]
    if not project.get("이름"):
        missing.insert(0, "프로젝트 이름")
    if missing:
        raise ToolError(f"{show(path)}에 값이 없습니다: {', '.join(missing)}")
    return project, buyer


def sent_order_mails(work, code):
    """이 공급사에 이미 발송한 발주 메일 파일 이름 (메일 파일의 status와 발송 기록)."""
    folder, suffix = work / "mail", f"_order_{code}.md"
    names = set()
    for path in folder.glob(f"*{suffix}"):
        head = path.read_text(encoding="utf-8-sig").split("\n---", 1)[0]
        if re.search(r"(?m)^status[ \t]*:[ \t]*발송", head):
            names.add(path.name)
    log = folder / "sent_log.csv"
    if log.exists():
        with log.open(encoding="utf-8-sig", newline="") as f:
            names |= {
                row["메일 파일"] for row in csv.DictReader(f)
                if row.get("결과") == "성공" and (row.get("메일 파일") or "").endswith(suffix)
            }
    return sorted(names)


def due_text(day, days):
    due = day + timedelta(days=days)
    return f"{due} ({WEEKDAYS[due.weekday()]})"


def delivery_lines(day, rows, days):
    """메일의 납기 부분. 모든 품목의 납기가 같으면 한 줄, 다르면 품목별로 쓴다."""
    values = [days.get(row["행"]) for row in rows]
    if len(set(values)) == 1:
        if values[0] is None:
            return ["납기: 견적서에 납기가 없어 회신을 부탁드립니다."]
        return [f"납기: 발주일로부터 {values[0]}일 (납기 예정일 {due_text(day, values[0])})"]
    lines = ["납기 (발주일로부터의 일수와 납기 예정일)"]
    for n, (row, value) in enumerate(zip(rows, values), 1):
        text = "납기 회신 부탁드립니다" if value is None else f"{value}일, {due_text(day, value)}"
        lines.append(f"{n}. {row['품명']} ({row['도면번호/형번']}): {text}")
    return lines


def quote_reference(quote):
    if quote["문서번호"] and quote["날짜"]:
        return f"견적번호 {quote['문서번호']} (견적일 {quote['날짜']})"
    if quote["문서번호"]:
        return f"견적번호 {quote['문서번호']}"
    if quote["날짜"]:
        return f"견적일 {quote['날짜']} 견적서"
    raise ToolError("근거 견적에 견적번호와 견적일이 모두 없어 발주 메일을 만들 수 없습니다.")


def order_mail(number, day, project, buyer, supplier, quote, rows, days, totals, notes):
    """(제목, 본문). 정해진 문구에 스크립트가 계산한 값만 채운다."""
    body = [
        f"{supplier['공급사']} {supplier['담당자']}님, 안녕하세요.",
        f"{buyer['회사']} {buyer['부서']} {buyer['담당자']}입니다.",
        "",
        "아래와 같이 발주합니다.",
        "",
        f"- 발주번호: {number}",
        f"- 발주일: {day}",
        f"- 근거 견적: {quote_reference(quote)}",
        f"- 품목 수: {len(rows)}품목",
        *[f"- {label}: {amount:,}원" for label, amount in totals],
        "",
        *delivery_lines(day, rows, days),
        "",
    ]
    if notes:
        body += ["비고", *[f"- {note}" for note in notes], ""]
    body += [
        f"품목별 내용은 첨부한 발주서({number}.xlsx)를 확인해 주십시오.",
        "",
        "문의 사항이 있으시면 회신 주십시오.",
        "",
        "감사합니다.",
        "",
        f"{buyer['회사']} {buyer['부서']}",
        buyer["담당자"],
        buyer["이메일"],
    ]
    subject = f"[발주] {project['이름']} {supplier['구분']} {number}"
    return subject, "\n".join(body) + "\n"


def write_po(path, number, day, buyer, supplier, lines, totals, notes):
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
    if notes:
        row += 4
        ws.cell(row, 1, "비고").font = Font(bold=True)
        for note in notes:
            row += 1
            cell = ws.cell(row, 1, f"- {note}")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(f"A{row}:J{row}")
            # 병합한 셀은 높이가 자동으로 맞춰지지 않는다
            ws.row_dimensions[row].height = 17 * (1 + text_width(note) // 110)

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
    # 확정하기 전에 내용을 보여줄 수 있게, 저장하지 않을 때는 "견적수신"도 받는다
    allowed = ("견적수신", "견적확정") if args.dry_run else ("견적확정",)
    for row in rows:
        if row["상태"] not in allowed:
            raise ToolError(
                f"견적확정 상태에서만 발주서를 만들 수 있습니다. "
                f"{item_label(row)}의 상태: {row['상태']}"
            )
        if row["단가"] is None:
            raise ToolError(f"단가가 없습니다: {item_label(row)}")
    sent = sent_order_mails(args.work, supplier["코드"])
    if sent:
        raise ToolError(
            f"이미 발송한 발주 메일이 있어 다시 만들지 않습니다: {', '.join(sent)}\n"
            "BOM에 발주 기록이 없으면 update_bom.py order만 실행하세요."
        )
    project, buyer = load_project(args.data)
    notes = [text for text in (" ".join(note.split()) for note in args.note) if text]

    quote = latest_quote(args.work, supplier["공급사"])
    days, warnings = lead_times(quote, rows)
    lines = [
        [n, row["도면번호/형번"], row["품명"], row["재질"], row["후처리"], row["수량"],
         row["단위"], row["단가"], row["수량"] * row["단가"], days.get(row["행"])]
        for n, row in enumerate(rows, 1)
    ]
    supply = sum(line[8] for line in lines)
    totals = [("공급가액", supply), ("부가세", supply // 10), ("합계", supply + supply // 10)]
    number = po_number(day, supplier)

    mail = None
    if args.mail:
        if quote is None:
            raise ToolError("근거 견적 해석 결과가 없어 발주 메일을 만들 수 없습니다.")
        differs = [
            item_label(row) for item, row, _ in match_items(quote["품목"], rows)
            if row and item["단가"] != row["단가"]
        ]
        if differs:
            raise ToolError(
                f"최신 견적서({quote['문서번호']})의 단가가 BOM과 달라 발주 메일을 만들지 "
                f"않았습니다: {', '.join(differs)}"
            )
        mail = order_mail(
            number, day, project, buyer, supplier, quote, rows, days, totals, notes
        )

    print(f"발주서 {number} / {supplier['공급사']} / 발주일 {day}")
    print_table(HEADER, lines)
    print(" / ".join(f"{label} {amount:,}" for label, amount in totals))
    if quote:
        name = f"{Path(quote['원본파일명']).stem}.json"
        print(
            f"근거 견적: {show(args.work / 'extracted' / name)} / {quote['문서종류']} "
            f"{quote['문서번호']} / {quote['날짜']}"
        )
        print(f"견적 메모: {quote['메모'] or '(없음)'}")
        if "영업일" in str(quote["메모"]):
            warnings.append("견적 메모에 '영업일'이 있습니다. 납기 예정일은 달력 날짜로 계산합니다.")
    weekend = sorted({
        due_text(day, value) for value in days.values()
        if value is not None and (day + timedelta(days=value)).weekday() >= 5
    })
    if weekend:
        warnings.append(f"납기 예정일이 주말입니다: {', '.join(weekend)}")
    for note in notes:
        print(f"비고: {note}")
    print_warnings(warnings)

    path = args.work / "orders" / f"{number}.xlsx"
    mail_path = args.work / "mail" / f"{datetime.now():%Y%m%d-%H%M%S}_order_{supplier['코드']}.md"
    if args.dry_run:
        if mail:
            print(f"메일 제목: {mail[0]}\n메일 본문:\n{mail[1]}")
        print(f"[DRY-RUN] 저장하지 않았습니다: {show(path)}")
        return
    write_po(path, number, day, buyer, supplier, lines, totals, notes)
    print(f"저장: {show(path)}")
    if mail:
        head = [
            "---",
            f"to: {supplier['이메일']}",
            f"subject: {mail[0]}",
            # send_mail.py는 work 폴더의 상위 폴더를 기준으로 첨부를 찾는다
            f"attachments: {path.relative_to(args.work.parent).as_posix()}",
            "status: 초안",
            "---",
        ]
        mail_path.parent.mkdir(parents=True, exist_ok=True)
        mail_path.write_text("\n".join(head) + "\n" + mail[1], encoding="utf-8", newline="\n")
        print(f"메일 초안: {show(mail_path)}")


def main(argv=None):
    parser = argparse.ArgumentParser(description="발주서 생성")
    add_common_args(parser)
    parser.add_argument("--supplier", required=True, help="공급사명 또는 코드")
    parser.add_argument("--date", required=True, help="발주일 YYYY-MM-DD")
    parser.add_argument(
        "--note", action="append", default=[], help="발주서 비고에 넣을 전달 조건 (여러 번 가능)"
    )
    parser.add_argument("--mail", action="store_true", help="발주 메일 초안도 만든다")
    return run(make_po, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
