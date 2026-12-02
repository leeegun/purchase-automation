"""정형 스크립트가 함께 쓰는 기능: 경로, BOM, 상태, 품목 연결, 해석 결과 검증, 표 출력."""

import csv
import json
import os
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent

BOM_COLUMNS = [
    "NO", "품명", "도면번호/형번", "수량", "단위", "재질", "후처리",
    "제조사", "공급사", "비고", "단가", "발주일", "입고일", "상태",
]
SUPPLIER_COLUMNS = ["코드", "공급사", "구분", "담당자", "이메일"]

# 상태별로 다음에 갈 수 있는 상태 (DESIGN.md 2절, 7.3절)
TRANSITIONS = {
    "대기": {"견적요청"},
    "견적요청": {"견적수신"},
    "견적수신": {"네고중", "견적확정"},
    "네고중": {"견적수신"},
    "견적확정": {"발주"},
    "발주": {"입고완료"},
    "입고완료": set(),
}

QUOTE_TYPES = ("견적서", "재견적서")
INVOICE_TYPE = "거래명세표"
DOC_KEYS = (
    "문서종류", "공급사", "문서번호", "날짜", "원본파일명", "품목",
    "공급가액", "부가세", "합계", "메모",
)
ITEM_KEYS = ("도면번호/형번", "품명", "수량", "단가", "lead_time_days")


class ToolError(Exception):
    """사용자가 고칠 수 있는 문제. 메시지를 그대로 보여준다."""


# ---------- 실행, 경로 ----------

def run(func, parser, argv=None):
    """인자를 읽어 func(args)를 실행하고, 예상한 오류는 메시지와 종료 코드 1로 바꾼다."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    args = parser.parse_args(argv)
    args.bom = args.bom or args.data / "BOM.xlsx"
    try:
        return func(args) or 0
    except ToolError as exc:
        print(f"[오류] {exc}", file=sys.stderr)
    except PermissionError as exc:
        print(f"[오류] 파일이 열려 있으면 닫고 다시 실행하세요: {exc.filename}", file=sys.stderr)
    return 1


def add_common_args(parser):
    parser.add_argument("--data", type=Path, default=ROOT / "data", help="data 폴더")
    parser.add_argument("--bom", type=Path, help="BOM 파일 (기본: <data>/BOM.xlsx)")
    parser.add_argument("--work", type=Path, default=ROOT / "work", help="work 폴더")
    parser.add_argument("--dry-run", action="store_true", help="저장·발송하지 않고 결과만 출력")


def show(path):
    path = Path(path).resolve()
    return path.relative_to(ROOT).as_posix() if path.is_relative_to(ROOT) else str(path)


def parse_date(text):
    """YYYY-MM-DD만 받는다."""
    if isinstance(text, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        try:
            return date.fromisoformat(text)
        except ValueError:
            pass
    raise ToolError(f"날짜는 YYYY-MM-DD 형식이어야 합니다: {text}")


# ---------- 표 출력 ----------

def format_value(value):
    if value is None or value == "":
        return "-"
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    return str(value)


def text_width(text):
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in text)


def print_table(headers, rows):
    """한글 폭을 맞춰 출력한다. 정수는 쉼표를 넣고 오른쪽 정렬한다."""
    cells = [[format_value(v) for v in row] for row in rows]
    widths = [max(map(text_width, column)) for column in zip(headers, *cells)]
    print("  ".join(h + " " * (w - text_width(h)) for h, w in zip(headers, widths)).rstrip())
    print("  ".join("-" * w for w in widths))
    for raw, row in zip(rows, cells):
        line = []
        for value, text, width in zip(raw, row, widths):
            pad = " " * (width - text_width(text))
            line.append(pad + text if isinstance(value, int) else text + pad)
        print("  ".join(line).rstrip())


def print_warnings(warnings):
    for warning in warnings:
        print(f"[경고] {warning}")


# ---------- 공급사 ----------

def load_suppliers(data_dir):
    path = data_dir / "suppliers.csv"
    if not path.exists():
        raise ToolError(f"공급사 목록이 없습니다: {show(path)} (reset.py로 복원할 수 있습니다)")
    try:
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            rows = list(reader)
    except UnicodeDecodeError:
        raise ToolError(f"UTF-8로 저장해 주세요: {show(path)}") from None
    missing = [c for c in SUPPLIER_COLUMNS if c not in (reader.fieldnames or [])]
    if missing:
        raise ToolError(f"{show(path)}에 열이 없습니다: {', '.join(missing)}")
    return [{c: (row[c] or "").strip() for c in SUPPLIER_COLUMNS} for row in rows]


def find_supplier(suppliers, name):
    """공급사명이나 코드로 찾는다."""
    for supplier in suppliers:
        if name and name.strip() in (supplier["공급사"], supplier["코드"]):
            return supplier
    names = ", ".join(s["공급사"] for s in suppliers)
    raise ToolError(f"suppliers.csv에 없는 공급사입니다: {name} (등록된 공급사: {names})")


# ---------- BOM ----------

class Bom:
    """BOM.xlsx. 서식을 유지하려고 원본을 연 채로 바뀐 셀만 고쳐 저장한다."""

    def __init__(self, path):
        self.path = path
        if not path.exists():
            raise ToolError(f"BOM이 없습니다: {show(path)} (reset.py로 복원할 수 있습니다)")
        try:
            self.workbook = load_workbook(path)
        except PermissionError:
            raise ToolError(f"{path.name}를 닫아 주세요. 다른 프로그램에서 열려 있습니다.") from None
        if "BOM" not in self.workbook.sheetnames:
            raise ToolError(f"{path.name}에 'BOM' 시트가 없습니다.")
        self.sheet = self.workbook["BOM"]

        header = [cell.value for cell in self.sheet[1]]
        while header and header[-1] is None:
            header.pop()
        if header != BOM_COLUMNS:
            missing = [c for c in BOM_COLUMNS if c not in header]
            detail = f"없는 열: {', '.join(missing)}" if missing else "열 순서나 이름이 다릅니다"
            raise ToolError(f"{path.name}의 열이 양식과 다릅니다. {detail}")

        self.rows = []
        for cells in self.sheet.iter_rows(min_row=2, max_col=len(BOM_COLUMNS)):
            values = [self._clean(cell.value) for cell in cells]
            if any(value is not None for value in values):
                self.rows.append({**dict(zip(BOM_COLUMNS, values)), "행": cells[0].row})

    @staticmethod
    def _clean(value):
        if isinstance(value, str):
            return value.strip() or None
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value

    def of_supplier(self, name):
        rows = [row for row in self.rows if row["공급사"] == name]
        if not rows:
            raise ToolError(f"BOM에 '{name}' 품목이 없습니다.")
        return rows

    def set(self, row, column, value):
        cell = self.sheet.cell(row["행"], BOM_COLUMNS.index(column) + 1)
        cell.value = value
        if isinstance(value, date):
            cell.number_format = "yyyy-mm-dd"
        row[column] = value

    def save(self):
        # 저장하다 실패해도 원본이 깨지지 않게 임시 파일에 쓴 뒤 바꾼다
        temp = self.path.with_name(f"{self.path.stem}.tmp.xlsx")
        try:
            self.workbook.save(temp)
            os.replace(temp, self.path)
        except PermissionError:
            raise ToolError(
                f"{self.path.name}를 닫아 주세요. Excel에서 열려 있어 저장하지 못했습니다. "
                "BOM은 바뀌지 않았습니다."
            ) from None
        finally:
            temp.unlink(missing_ok=True)


def check_transition(row, to):
    if to not in TRANSITIONS:
        raise ToolError(f"없는 상태입니다: {to} (가능한 값: {', '.join(TRANSITIONS)})")
    if to not in TRANSITIONS.get(row["상태"], set()):
        allowed = ", ".join(sorted(TRANSITIONS.get(row["상태"], set()))) or "없음"
        raise ToolError(
            f"NO {row['NO']} {row['품명']}: '{row['상태']}'에서 '{to}'(으)로 바꿀 수 없습니다. "
            f"다음에 가능한 상태: {allowed}"
        )


# ---------- 품목 연결 ----------

# "WTR-M01-0002 Rev.1", "WTR-M01-0002(Rev 1)", "WTR-M01-0002Rev.1"
REVISION = re.compile(r"(?:[\s\-_/(,]+rev\.?|rev\.)\s*(\d+|[a-z])\s*\)?\s*$", re.IGNORECASE)


def normalize_part_no(text, revision=None):
    """비교용 도면번호/형번. 별도 Rev. 칸은 revision으로 주면 "-리비전"으로 합친다."""
    if text is None:
        return ""
    text = str(text)
    if revision not in (None, ""):
        revision = re.sub(r"^\s*rev\.?\s*", "", str(revision), flags=re.IGNORECASE)
        text = f"{text.strip()}-{revision}"
    else:
        text = REVISION.sub(r"-\1", text)
    return re.sub(r"\s+", "", text).upper()


def match_items(items, rows):
    """문서 품목마다 (품목, BOM 행 또는 None, 연결 못 한 사유)를 돌려준다. rows는 한 공급사의 행."""
    keys = [normalize_part_no(item["도면번호/형번"]) for item in items]
    result = []
    for item, key in zip(items, keys):
        found = [row for row in rows if key and normalize_part_no(row["도면번호/형번"]) == key]
        if not key:
            result.append((item, None, "도면번호/형번이 비어 있음"))
        elif not found:
            result.append((item, None, "BOM에 없는 품목"))
        elif len(found) > 1:
            result.append((item, None, "BOM에 같은 도면번호/형번이 여러 개 있음"))
        elif keys.count(key) > 1:
            result.append((item, None, "문서에 같은 품목이 여러 번 나옴"))
        else:
            result.append((item, found[0], None))
    return result


def item_label(item):
    return f"{item['품명'] or '(품명 없음)'} ({item['도면번호/형번'] or '도면번호/형번 없음'})"


# ---------- 해석 결과 JSON ----------

def read_json(path):
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise ToolError(f"파일이 없습니다: {show(path)}") from None
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise ToolError(f"JSON을 읽을 수 없습니다: {show(path)} ({exc})") from None
    if not isinstance(data, dict):
        raise ToolError(f"JSON 형식이 다릅니다: {show(path)}")
    return data


def write_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
    path.write_text(text, encoding="utf-8", newline="\n")


def is_int(value, minimum=0):
    return isinstance(value, int) and not isinstance(value, bool) and value >= minimum


def validate_document(doc):
    """(오류 목록, 경고 목록). 오류가 있으면 반영하지 않는다. 빈 값(null)은 경고로 알린다."""
    errors = [f"필수 키 없음: {key}" for key in DOC_KEYS if key not in doc]
    if errors:
        return errors, []
    warnings = []

    if doc["문서종류"] not in (*QUOTE_TYPES, INVOICE_TYPE):
        errors.append(f"문서종류가 올바르지 않음: {doc['문서종류']}")
    for key in ("공급사", "원본파일명"):
        if not isinstance(doc[key], str) or not doc[key].strip():
            errors.append(f"{key}이(가) 비어 있거나 글자가 아님")
    if not doc["문서번호"]:
        warnings.append("문서번호가 비어 있음")
    if doc["날짜"] is None:
        warnings.append("날짜가 비어 있음")
    else:
        try:
            parse_date(doc["날짜"])
        except ToolError as exc:
            errors.append(str(exc))

    items = doc["품목"]
    if not isinstance(items, list) or not items:
        return [*errors, "품목이 없음"], warnings
    for n, item in enumerate(items, 1):
        if not isinstance(item, dict):
            errors.append(f"품목 {n}: 형식이 다름")
            continue
        missing = [key for key in ITEM_KEYS if key not in item]
        if missing:
            errors.append(f"품목 {n}: 필수 키 없음: {', '.join(missing)}")
            continue
        if not item["도면번호/형번"]:
            warnings.append(f"품목 {n}: 도면번호/형번이 비어 있음")
        for key, minimum in (("수량", 1), ("단가", 0), ("lead_time_days", 0)):
            if item[key] is None:
                if key != "lead_time_days" or doc["문서종류"] in QUOTE_TYPES:
                    warnings.append(f"품목 {n} {item_label(item)}: {key}이(가) 비어 있음")
            elif not is_int(item[key], minimum):
                errors.append(f"품목 {n}: {key}은(는) {minimum} 이상의 정수여야 함: {item[key]!r}")
    for key in ("공급가액", "부가세", "합계"):
        if doc[key] is None:
            warnings.append(f"{key}이(가) 비어 있어 검산하지 못함")
        elif not is_int(doc[key]):
            errors.append(f"{key}은(는) 정수여야 함: {doc[key]!r}")
    if errors:
        return errors, warnings

    supply, vat, total = doc["공급가액"], doc["부가세"], doc["합계"]
    if supply is not None and all(None not in (i["수량"], i["단가"]) for i in items):
        expected = sum(i["수량"] * i["단가"] for i in items)
        if supply != expected:
            errors.append(f"공급가액 {supply:,}이 수량×단가 합 {expected:,}과 다름")
    # 10%가 원 단위로 떨어지지 않을 때의 올림·버림 차이(1원 미만)만 허용
    if None not in (supply, vat) and abs(vat * 10 - supply) >= 10:
        errors.append(f"부가세 {vat:,}이 공급가액 {supply:,}의 10%가 아님")
    if None not in (supply, vat, total) and total != supply + vat:
        errors.append(f"합계 {total:,}이 공급가액+부가세 {supply + vat:,}과 다름")
    return errors, warnings


def load_document(path, types):
    """해석 결과를 읽고 검증한다. 오류가 있으면 ToolError, 없으면 (문서, 경고 목록)."""
    doc = read_json(path)
    errors, warnings = validate_document(doc)
    if not errors and doc["문서종류"] not in types:
        errors.append(f"문서종류가 {'/'.join(types)}이어야 함: {doc['문서종류']}")
    if errors:
        raise ToolError(f"{show(path)} 검증 실패\n" + "\n".join(f"  - {e}" for e in errors))
    return doc, warnings
