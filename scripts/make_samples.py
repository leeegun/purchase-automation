"""samples/scenario.json 하나로 샘플 BOM, 공급사 목록, 프로젝트 정보, 문서 7개, 정답표 7개를 만든다.

사용법:
    python scripts/make_samples.py

같은 scenario.json이면 언제 실행해도 같은 파일이 나온다 (현재 시각을 쓰지 않음).
"""

import csv
import io
import json
import re
import sys
import zipfile
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import Table, TableStyle

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
FONT_PATH = Path(r"C:\Windows\Fonts\malgun.ttf")
FONT = "Malgun"

BOM_COLUMNS = [
    "NO", "품명", "도면번호/형번", "수량", "단위", "재질", "후처리",
    "제조사", "공급사", "비고", "단가", "발주일", "입고일", "상태",
]
SUPPLIER_COLUMNS = ["코드", "공급사", "구분", "담당자", "이메일"]
TOTAL_KEYS = ("공급가액", "부가세", "합계")

LEFT, RIGHT = 18 * mm, A4[0] - 18 * mm
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")


class SampleError(Exception):
    """사용자가 고칠 수 있는 문제 (데이터 오류, 글꼴 없음 등)."""


# ---------- 데이터 ----------

def load_scenario(path):
    """문서마다 BOM·공급사 정보를 붙이고 금액을 검산해 돌려준다."""
    scenario = json.loads(path.read_text(encoding="utf-8"))
    bom = {row["NO"]: row for row in scenario["BOM"]}
    suppliers = {row["공급사"]: row for row in scenario["공급사"]}

    for doc in scenario["문서"]:
        doc["공급사정보"] = suppliers[doc["공급사"]]
        doc["일자"] = date.fromisoformat(doc["날짜"])
        for item in doc["품목"]:
            item.update(bom[item["NO"]])
            if item["공급사"] != doc["공급사"]:
                raise SampleError(f"{doc['ID']}: NO {item['NO']}의 공급사가 BOM과 다릅니다.")
            item["금액"] = item["수량"] * item["단가"]
            item["세액"] = item["금액"] // 10
        supply = sum(item["금액"] for item in doc["품목"])
        expected = (supply, supply // 10, supply + supply // 10)
        if tuple(doc[key] for key in TOTAL_KEYS) != expected:
            raise SampleError(f"{doc['ID']}: 금액이 품목 합계와 다릅니다. 계산값 {expected}")
    return scenario


def won(value):
    return f"{value:,}"


def answer_key(doc):
    item_keys = ("도면번호/형번", "품명", "수량", "단가", "lead_time_days")
    return {
        "문서종류": doc["문서종류"],
        "공급사": doc["공급사"],
        "문서번호": doc["문서번호"],
        "날짜": doc["날짜"],
        "원본파일명": doc["파일명"],
        "품목": [{key: item[key] for key in item_keys} for item in doc["품목"]],
        **{key: doc[key] for key in TOTAL_KEYS},
        "메모": doc["메모"],
    }


# ---------- 파일 저장 ----------

def write_text(path, text):
    with path.open("w", encoding="utf-8", newline="\n") as f:
        f.write(text)


def save_workbook(wb, path, day):
    """openpyxl이 넣는 저장 시각과 압축 시각을 고정해 항상 같은 파일을 만든다."""
    buffer = io.BytesIO()
    wb.save(buffer)
    stamp = f"{day.isoformat()}T09:00:00Z".encode()
    with zipfile.ZipFile(buffer) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "docProps/core.xml":
                data = re.sub(
                    rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*", rb"\g<1>" + stamp, data
                )
            info = zipfile.ZipInfo(name, (day.year, day.month, day.day, 9, 0, 0))
            dst.writestr(info, data, zipfile.ZIP_DEFLATED)


def set_widths(ws, widths):
    for column, width in enumerate(widths):
        ws.column_dimensions[chr(ord("A") + column)].width = width


def style_table(ws, first_row, last_row, last_col, money_cols):
    for row in ws.iter_rows(min_row=first_row, max_row=last_row, max_col=last_col):
        for cell in row:
            cell.border = BOX
            if cell.row == first_row:
                cell.font = Font(bold=True)
                cell.fill = HEADER_FILL
                cell.alignment = Alignment(horizontal="center")
            elif cell.column in money_cols:
                cell.number_format = "#,##0"


# ---------- BOM, 공급사 목록 ----------

def make_bom(scenario, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"
    ws.append(BOM_COLUMNS)
    for row in scenario["BOM"]:
        values = {**row, "상태": "대기"}
        ws.append([values.get(column) or None for column in BOM_COLUMNS])
    style_table(ws, 1, ws.max_row, len(BOM_COLUMNS), {11})
    for column in ("L", "M"):
        for cell in ws[column][1:]:
            cell.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    set_widths(ws, (6, 18, 19, 7, 7, 14, 17, 13, 13, 28, 11, 12, 12, 11))
    save_workbook(wb, path, min(doc["일자"] for doc in scenario["문서"]))


def make_suppliers(scenario, path):
    # utf-8-sig: Excel에서 바로 열어도 한글이 깨지지 않음
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f, SUPPLIER_COLUMNS, extrasaction="ignore", lineterminator="\n"
        )
        writer.writeheader()
        writer.writerows(scenario["공급사"])


def make_project(scenario, path):
    """명령과 스크립트가 읽는 프로젝트·발주처 정보. 견적 단가 같은 정답은 넣지 않는다."""
    data = {key: scenario[key] for key in ("프로젝트", "발주처")}
    write_text(path, json.dumps(data, ensure_ascii=False, indent=2) + "\n")


# ---------- GPT MRO: 메일(Q1), ERP 목록형 엑셀(I1) ----------

def make_q1(doc, scenario, path):
    buyer, supplier = scenario["발주처"], doc["공급사정보"]
    project = scenario["프로젝트"]["이름"]
    cylinder = next(i for i in doc["품목"] if i["품명"] == "에어실린더")
    stock = next(i for i in doc["품목"] if i is not cylinder)
    lines = [
        f"보낸사람: {supplier['공급사']} {supplier['담당자']} <{supplier['이메일']}>",
        f"받는사람: {buyer['회사']} {buyer['부서']} {buyer['담당자']} <{buyer['이메일']}>",
        f"날짜: {doc['날짜']} 14:20",
        f"제목: RE: [견적 요청] {project} 구매품 5종 - 견적 회신 ({doc['문서번호']})",
        "",
        f"{buyer['회사']} {buyer['담당자']}님, 안녕하세요.",
        f"{supplier['공급사']} {supplier['담당자']}입니다.",
        "",
        f"요청하신 품목의 견적을 아래와 같이 드립니다. 견적번호는 {doc['문서번호']}입니다.",
        "",
    ]
    for n, item in enumerate(doc["품목"], 1):
        lines.append(
            f"{n}) {item['품명']} / {item['문서 형번']} / "
            f"{item['수량']}{item['단위']} × {won(item['단가'])}원"
        )
    lines += [
        "",
        f"납기는 재고품은 {stock['lead_time_days']}일 이내, "
        f"에어실린더는 주문 후 {cylinder['lead_time_days']}일 걸립니다.",
        "",
        f"전부 진행하시면 합계 {won(doc['합계'])}원(부가세 포함)입니다.",
        "검토해 보시고 발주 주시면 바로 준비하겠습니다.",
        "",
        "감사합니다.",
        "",
        f"{supplier['담당자']} 드림",
        f"{supplier['공급사']} | {supplier['이메일']}",
    ]
    write_text(path, "\n".join(lines) + "\n")


def make_i1(doc, scenario, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "거래명세서"
    ws.append(["거래명세서"])
    ws.append(["전표번호", doc["문서번호"]])
    ws.append(["공급자", doc["공급사"]])
    ws.append(["거래처", scenario["발주처"]["회사"]])
    ws.append([])
    ws.append(["일자", "품목코드", "품명", "규격", "수량", "단가", "공급가", "세액"])
    for item in doc["품목"]:
        ws.append([
            doc["일자"], item["품목코드"], item["품명"], item["도면번호/형번"],
            item["수량"], item["단가"], item["금액"], item["세액"],
        ])
        ws.cell(ws.max_row, 1).number_format = "yyyy-mm-dd"
    count = sum(item["수량"] for item in doc["품목"])
    ws.append(["합계", None, None, None, count, None, doc["공급가액"], doc["부가세"]])
    style_table(ws, 6, ws.max_row, 8, {6, 7, 8})
    ws.append([None, None, None, None, None, None, "총합계", doc["합계"]])
    ws.cell(ws.max_row, 8).number_format = "#,##0"
    for row in (ws.max_row - 1, ws.max_row):
        for cell in ws[row]:
            cell.font = Font(bold=True)
    ws["A1"].font = Font(bold=True, size=14)
    set_widths(ws, (12, 20, 20, 18, 8, 12, 12, 12))
    save_workbook(wb, path, doc["일자"])


# ---------- 구글레이저: 병합 셀 엑셀(Q3), 간이 거래명세표(I3) ----------

def make_q3(doc, scenario, path):
    supplier = doc["공급사정보"]
    wb = Workbook()
    ws = wb.active
    ws.title = "견적서"
    center = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A1:H2")
    ws["A1"] = "견  적  서"
    ws["A1"].font = Font(bold=True, size=20)
    ws["A1"].alignment = center

    # 3행과 7행은 일부러 비워 둔다 (표 시작 위치를 찾기 어렵게)
    ws.merge_cells("A4:D4")
    ws["A4"] = f"{scenario['발주처']['회사']} 귀중"
    ws["A4"].font = Font(bold=True, size=12)
    ws.merge_cells("A5:D5")
    ws["A5"] = f"견적번호: {doc['문서번호']}"
    ws.merge_cells("A6:B6")
    ws["A6"] = "견적일자"
    ws.merge_cells("C6:D6")
    ws["C6"] = doc["일자"]
    ws["C6"].number_format = "yyyy-mm-dd"
    ws["C6"].alignment = Alignment(horizontal="left")
    for row, label, value in (
        (4, "공급자", doc["공급사"]),
        (5, "담당", supplier["담당자"]),
        (6, "주소", supplier["주소"]),
    ):
        ws[f"E{row}"] = label
        ws[f"E{row}"].alignment = center
        ws[f"F{row}"] = value
        for column in "EFGH":
            ws[f"{column}{row}"].border = BOX
        ws.merge_cells(f"F{row}:H{row}")

    row = 8
    header = ["No", "도면번호", "품명", "재질", "후처리", "수량", "단가(원)", "금액(원)"]
    rows = [header] + [
        [n, i["도면번호/형번"], i["품명"], i["재질"], i["후처리"] or "-",
         i["수량"], i["단가"], i["금액"]]
        for n, i in enumerate(doc["품목"], 1)
    ]
    for row, values in enumerate(rows, 8):
        for column, value in enumerate(values, 1):
            ws.cell(row, column, value)
    style_table(ws, 8, row, 8, {7, 8})

    row += 1  # 품목 표와 합계 사이의 빈 행
    for key in TOTAL_KEYS:
        row += 1
        ws.cell(row, 1, key).alignment = Alignment(horizontal="right")
        ws.cell(row, 8, doc[key]).number_format = "#,##0"
        for column in range(1, 9):
            ws.cell(row, column).border = BOX
            ws.cell(row, column).font = Font(bold=key == "합계")
        ws.merge_cells(f"A{row}:G{row}")
    lead_time = doc["품목"][0]["lead_time_days"]
    for text in (f"※ {doc['메모']}", f"※ 납기: 발주 후 {lead_time}일"):
        row += 1
        ws.cell(row, 1, text)
        ws.merge_cells(f"A{row}:H{row}")
    set_widths(ws, (6, 18, 16, 14, 16, 8, 12, 13))
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    save_workbook(wb, path, doc["일자"])


def make_i3(doc, scenario, path):
    supplier = doc["공급사정보"]
    c = new_canvas(path, doc)
    y = A4[1] - 25 * mm
    put(c, LEFT, y, doc["공급사"], 20)
    put(c, RIGHT, y, "거래명세표", 13, "right")
    put(c, LEFT, y - 7 * mm, f"{supplier['주소']} / {supplier['이메일']}", 9)
    put(c, RIGHT, y - 7 * mm, doc["문서번호"], 9, "right")
    put(c, LEFT, y - 20 * mm, f"{scenario['발주처']['회사']} 앞", 12)

    rows = [["도번", "품명", "수량", "단가", "금액"]]
    for item in doc["품목"]:
        rows.append([
            item["도면번호/형번"], item["품명"], item["수량"],
            won(item["단가"]), won(item["금액"]),
        ])
    y = put_table(c, rows, [48, 48, 18, 28, 32], y - 25 * mm, [
        ("LINEABOVE", (0, 0), (-1, 0), 1, colors.black),
        ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
        ("LINEBELOW", (0, -1), (-1, -1), 1, colors.black),
        ("ALIGN", (0, 0), (1, -1), "LEFT"),
        ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
    ], size=10)

    for key in TOTAL_KEYS:
        y -= 7 * mm
        put(c, RIGHT - 45 * mm, y, key, 10, "right")
        put(c, RIGHT - 2 * mm, y, won(doc[key]), 10, "right")

    y -= 20 * mm
    day = doc["일자"]
    put(c, LEFT, y, f"출고일  {day.year}년 {day.month}월 {day.day}일", 11)
    put(c, RIGHT, y, f"담당  {supplier['담당자']}", 11, "right")
    c.save()


# ---------- PDF 공통 ----------

def register_font():
    if not FONT_PATH.exists():
        raise SampleError(
            f"한글 글꼴이 없습니다: {FONT_PATH}\n"
            "PDF를 만들려면 맑은 고딕이 설치된 Windows에서 실행해 주세요."
        )
    pdfmetrics.registerFont(TTFont(FONT, str(FONT_PATH)))


def new_canvas(path, doc):
    # invariant: 생성 시각과 문서 ID를 고정
    canvas = Canvas(str(path), pagesize=A4, invariant=1)
    canvas.setTitle(f"{doc['문서종류']} {doc['문서번호']}")
    canvas.setAuthor(doc["공급사"])
    return canvas


def put(canvas, x, y, text, size=10, align="left"):
    canvas.setFont(FONT, size)
    draw = {
        "left": canvas.drawString,
        "center": canvas.drawCentredString,
        "right": canvas.drawRightString,
    }[align]
    draw(x, y, text)


def put_table(canvas, rows, widths, top, styles, size=9, row_height=8 * mm):
    """표를 그리고 아래쪽 y 좌표를 돌려준다. widths는 mm 단위."""
    table = Table(rows, colWidths=[w * mm for w in widths], rowHeights=row_height)
    table.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, -1), FONT, size),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        *styles,
    ]))
    _, height = table.wrapOn(canvas, RIGHT - LEFT, A4[1])
    table.drawOn(canvas, LEFT, top - height)
    return top - height


# ---------- 클로드정밀: 표준 견적서(Q2, Q2R), 표준 거래명세표(I2) ----------

def make_precision_quote(doc, scenario, path, notes, previous=None):
    """previous(1차 견적)를 주면 기존 단가와 조정 단가를 나란히 쓴다."""
    supplier, buyer = doc["공급사정보"], scenario["발주처"]
    navy = colors.HexColor("#1F3864")
    c = new_canvas(path, doc)
    y = A4[1] - 20 * mm

    c.setStrokeColor(colors.grey)
    c.setFillColor(colors.grey)
    c.setDash(3, 2)
    c.rect(LEFT, y - 14 * mm, 32 * mm, 14 * mm)
    c.setDash()
    put(c, LEFT + 16 * mm, y - 8.5 * mm, "LOGO", 11, "center")
    c.setFillColor(navy)
    title = "재 견 적 서" if previous else "견 적 서"
    put(c, A4[0] / 2, y - 10 * mm, title, 24, "center")
    c.setStrokeColor(navy)
    c.setLineWidth(1.5)
    c.line(LEFT, y - 19 * mm, RIGHT, y - 19 * mm)
    c.setFillColor(colors.black)

    y -= 28 * mm
    info = [
        (f"{buyer['회사']} 귀중", supplier["공급사"], 13),
        (f"{buyer['부서']} {buyer['담당자']}님", f"등록번호: {supplier['등록번호']}", 10),
        (f"견적번호: {doc['문서번호']}", f"주소: {supplier['주소']}", 10),
        (f"견적일: {doc['일자']:%Y. %m. %d}", f"담당: {supplier['담당자']}", 10),
        ("유효기간: 견적일로부터 30일", supplier["이메일"], 10),
    ]
    for left_text, right_text, size in info:
        put(c, LEFT, y, left_text, size)
        put(c, LEFT + 100 * mm, y, right_text, size)
        y -= 6.5 * mm
    put(c, LEFT, y - 4 * mm, "아래와 같이 견적합니다.")
    put(c, RIGHT, y - 4 * mm, "(단위: 원)", 9, "right")

    price_titles = ["기존 단가", "조정 단가"] if previous else ["단가"]
    old_prices = {i["NO"]: i["단가"] for i in previous["품목"]} if previous else {}
    rows = [["No", "도면번호", "Rev.", "품명", "재질", "수량", *price_titles, "금액"]]
    for n, item in enumerate(doc["품목"], 1):
        # BOM의 도면번호 끝자리(리비전)를 별도 칸으로 나눈다
        drawing, revision = item["도면번호/형번"].rsplit("-", 1)
        prices = [won(item["단가"])]
        if previous:
            prices.insert(0, won(old_prices[item["NO"]]))
        rows.append([
            n, drawing, f"Rev.{revision}", item["품명"], item["재질"], item["수량"],
            *prices, won(item["금액"]),
        ])
    count = len(doc["품목"])
    for key in TOTAL_KEYS:
        rows.append([key, *[""] * (len(rows[0]) - 2), won(doc[key])])
    if previous:
        widths = [9, 31, 14, 32, 18, 11, 19, 19, 21]
    else:
        widths = [10, 34, 15, 36, 22, 13, 21, 23]
    y = put_table(c, rows, widths, y - 7 * mm, [
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), navy),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ALIGN", (6, 1), (-1, -1), "RIGHT"),
        *[("SPAN", (0, r), (-2, r)) for r in range(count + 1, count + 4)],
        ("ALIGN", (0, count + 1), (0, -1), "RIGHT"),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E8EDF5")),
    ])

    y -= 10 * mm
    put(c, LEFT, y, "비고", 11)
    lead_time = doc["품목"][0]["lead_time_days"]
    for note in [*notes, f"납기: 발주 후 {lead_time}일"]:
        y -= 6.5 * mm
        put(c, LEFT + 3 * mm, y, f"- {note}")
    c.save()


def make_q2(doc, scenario, path):
    make_precision_quote(doc, scenario, path, ["후처리 포함 단가"])


def make_q2r(doc, scenario, path):
    previous = next(d for d in scenario["문서"] if d["ID"] == doc["기존 견적"])
    nego = scenario["네고"]
    notes = [
        f"요청하신 {nego['요청 인하율']}% 인하는 어려워 전 품목 {nego['수용 인하율']}% 조정",
        "후처리 포함 단가",
    ]
    make_precision_quote(doc, scenario, path, notes, previous)


def make_i2(doc, scenario, path):
    blue = colors.HexColor("#1F4E9E")
    grid = ("GRID", (0, 0), (-1, -1), 0.6, blue)
    c = new_canvas(path, doc)
    y = A4[1] - 22 * mm
    c.setFillColor(blue)
    put(c, A4[0] / 2, y, "거 래 명 세 표", 22, "center")
    put(c, A4[0] / 2, y - 7 * mm, "(공급받는자 보관용)", 10, "center")
    c.setFillColor(colors.black)
    put(c, LEFT, y - 15 * mm, f"거래일자: {doc['일자']:%Y.%m.%d}")
    put(c, RIGHT, y - 15 * mm, f"No. {doc['문서번호']}", 10, "right")

    supplier, buyer = doc["공급사정보"], scenario["발주처"]
    fields = [
        ("등록번호", supplier["등록번호"], buyer["등록번호"]),
        ("상호", supplier["공급사"], buyer["회사"]),
        ("주소", supplier["주소"], buyer["주소"]),
        ("담당", supplier["담당자"], buyer["담당자"]),
    ]
    rows = [["", label, ours, "", label, theirs] for label, ours, theirs in fields]
    rows[0][0] = "공\n급\n자"
    rows[0][3] = "공\n급\n받\n는\n자"
    y = put_table(c, rows, [8, 19, 60, 8, 19, 60], y - 19 * mm, [
        grid,
        ("SPAN", (0, 0), (0, -1)),
        ("SPAN", (3, 0), (3, -1)),
        ("ALIGN", (2, 0), (2, -1), "LEFT"),
        ("ALIGN", (5, 0), (5, -1), "LEFT"),
    ])

    rows = [["월", "일", "품목", "규격", "수량", "단가", "공급가액", "세액"]]
    for item in doc["품목"]:
        rows.append([
            doc["일자"].month, doc["일자"].day, item["품명"], item["도면번호/형번"],
            item["수량"], won(item["단가"]), won(item["금액"]), won(item["세액"]),
        ])
    rows += [[""] * 8 for _ in range(5)]  # 실제 양식처럼 남는 빈 줄
    rows.append(["합계", "", "", "", "", "", won(doc["공급가액"]), won(doc["부가세"])])
    y = put_table(c, rows, [9, 9, 39, 37, 13, 21, 25, 21], y - 4 * mm, [
        grid,
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCE6F5")),
        ("ALIGN", (5, 1), (-1, -1), "RIGHT"),
        ("SPAN", (0, -1), (5, -1)),
    ])
    rows = [["합계금액", f"{won(doc['합계'])} 원", "인수자", "(인)"]]
    put_table(c, rows, [26, 61, 26, 61], y - 4 * mm, [
        grid, ("ALIGN", (3, 0), (3, 0), "RIGHT"),
    ], row_height=10 * mm)
    c.save()


# ---------- 실행 ----------

MAKERS = {
    "Q1": ("quotes", make_q1),
    "Q2": ("quotes", make_q2),
    "Q2R": ("quotes", make_q2r),
    "Q3": ("quotes", make_q3),
    "I1": ("invoices", make_i1),
    "I2": ("invoices", make_i2),
    "I3": ("invoices", make_i3),
}


def make_all(scenario, out):
    register_font()
    for name in ("quotes", "invoices", "answer_key"):
        (out / name).mkdir(parents=True, exist_ok=True)
    created = [out / "BOM.xlsx", out / "suppliers.csv", out / "project.json"]
    make_bom(scenario, created[0])
    make_suppliers(scenario, created[1])
    make_project(scenario, created[2])
    for doc in scenario["문서"]:
        folder, maker = MAKERS[doc["ID"]]
        path = out / folder / doc["파일명"]
        maker(doc, scenario, path)
        key_path = out / "answer_key" / f"{doc['ID']}.json"
        write_text(key_path, json.dumps(answer_key(doc), ensure_ascii=False, indent=2) + "\n")
        created += [path, key_path]
    return created


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    try:
        created = make_all(load_scenario(SAMPLES / "scenario.json"), SAMPLES)
    except SampleError as exc:
        print(f"[오류] {exc}", file=sys.stderr)
        return 1
    except PermissionError as exc:
        print(f"[오류] 파일이 열려 있으면 닫고 다시 실행하세요: {exc.filename}", file=sys.stderr)
        return 1
    for path in created:
        print(f"생성: {path.relative_to(ROOT).as_posix()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
