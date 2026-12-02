"""F1. BOM의 필수 값, 수량, 공급사, 중복, 상태를 확인한다. BOM을 바꾸지 않는다.

사용법:
    python scripts/check_bom.py

문제가 있으면 종료 코드 1.
"""

import argparse
import sys
from collections import defaultdict

from common import (
    TRANSITIONS, Bom, add_common_args, is_int, load_suppliers, normalize_part_no,
    print_table, run, show,
)

REQUIRED = ("NO", "품명", "도면번호/형번", "수량", "단위", "공급사")


def find_problems(rows, supplier_names):
    """(엑셀 행, NO, 품명, 문제) 목록."""
    problems = []

    def add(row, text):
        problems.append((row["행"], row["NO"], row["품명"], text))

    same_part = defaultdict(list)
    for row in rows:
        for column in REQUIRED:
            if row[column] is None:
                add(row, f"{column} 누락")
        if row["수량"] is not None and not is_int(row["수량"], 1):
            add(row, f"수량이 양의 정수가 아님: {row['수량']}")
        if row["공급사"] is not None and row["공급사"] not in supplier_names:
            add(row, f"suppliers.csv에 없는 공급사: {row['공급사']}")
        if row["상태"] not in TRANSITIONS:
            add(row, f"상태 값이 올바르지 않음: {row['상태'] or '(빈칸)'}")
        if row["공급사"] and row["도면번호/형번"]:
            same_part[row["공급사"], normalize_part_no(row["도면번호/형번"])].append(row)

    for group in same_part.values():
        for row in group[1:]:
            add(row, f"도면번호/형번 중복: {row['도면번호/형번']} (엑셀 {group[0]['행']}행과 같음)")
    return sorted(problems, key=lambda p: p[0])


def check(args):
    bom = Bom(args.bom)
    problems = find_problems(bom.rows, {s["공급사"] for s in load_suppliers(args.data)})
    print(f"{show(args.bom)}: {len(bom.rows)}품목")
    if not bom.rows:
        print("품목이 없습니다.")
        return 1
    if problems:
        print_table(["엑셀 행", "NO", "품명", "문제"], problems)
        print(f"문제 {len(problems)}건")
        return 1
    print("문제 없음")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description="BOM 필수 값 확인")
    add_common_args(parser)
    return run(check, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
