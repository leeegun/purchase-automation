"""엑셀 파일의 내용을 그대로 출력한다. 해석하지 않고, 파일을 바꾸지 않는다.

사용법:
    python scripts/dump_xlsx.py data/inbox/quotes/<파일>.xlsx

모든 시트에서 값이 있는 셀을 "셀주소: 값"으로, 병합 범위를 함께 출력한다.
- 수식 셀은 저장된 계산값과 수식을 함께 보여준다.
- 날짜는 YYYY-MM-DD(시각이 있으면 YYYY-MM-DD HH:MM:SS)로 보여준다.
- 셀 안의 줄바꿈은 \\n으로 보여준다.
"""

import argparse
import sys
import zipfile
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from common import ToolError, add_common_args, run, show


def text(value):
    if isinstance(value, datetime):
        return f"{value:%Y-%m-%d}" if value.time() == time() else f"{value:%Y-%m-%d %H:%M:%S}"
    if isinstance(value, date):
        return f"{value:%Y-%m-%d}"
    return str(value).replace("\r\n", "\n").replace("\n", "\\n")


def has_value(value):
    return value is not None and not (isinstance(value, str) and not value.strip())


def open_book(path, data_only):
    try:
        # read_only 모드는 병합 범위를 알려 주지 않으므로 일반 모드로 연다 (저장하지 않음)
        return load_workbook(path, data_only=data_only)
    except FileNotFoundError:
        raise ToolError(f"파일이 없습니다: {show(path)}") from None
    except (InvalidFileException, zipfile.BadZipFile, KeyError):
        raise ToolError(f"xlsx 파일로 읽을 수 없습니다: {show(path)}") from None


def dump(args):
    path = args.xlsx
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ToolError(f"xlsx 파일만 읽을 수 있습니다: {show(path)}")
    values = open_book(path, data_only=True)  # 수식 셀은 마지막으로 저장된 계산값
    formulas = open_book(path, data_only=False)

    print(f"파일: {show(path)}")
    sheets = values.worksheets
    for n, (sheet, source) in enumerate(zip(sheets, formulas.worksheets), 1):
        state = "" if sheet.sheet_state == "visible" else f", {sheet.sheet_state}"
        print(f"\n시트 {n}/{len(sheets)}: {sheet.title} (범위 {sheet.dimensions}{state})")
        merged = sorted(sheet.merged_cells.ranges, key=lambda r: (r.min_row, r.min_col))
        print(f"병합: {', '.join(r.coord for r in merged) if merged else '없음'}")

        count = 0
        for row in source.iter_rows():
            for cell in row:
                formula = cell.value if cell.data_type == "f" else None
                value = sheet[cell.coordinate].value
                if formula is not None:
                    shown = text(value) if has_value(value) else "(계산값 없음)"
                    print(f"{cell.coordinate}: {shown}  [수식 {formula}]")
                elif has_value(value):
                    print(f"{cell.coordinate}: {text(value)}")
                else:
                    continue
                count += 1
        print(f"값이 있는 셀: {count}개")


def main(argv=None):
    parser = argparse.ArgumentParser(description="엑셀 내용 출력 (읽기 전용, 해석하지 않음)")
    add_common_args(parser)
    parser.add_argument("xlsx", type=Path, help="엑셀 파일")
    return run(dump, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
