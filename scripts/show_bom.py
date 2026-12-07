"""BOM 현황을 표로 보여준다. BOM을 바꾸지 않는다.

사용법:
    python scripts/show_bom.py
    python scripts/show_bom.py --supplier "GPT MRO" --status 대기

해당하는 품목이 없어도 오류가 아니다 (종료 코드 0).
"""

import argparse
import sys
from collections import Counter

from common import (
    BOM_COLUMNS, TRANSITIONS, Bom, add_common_args, find_supplier, load_suppliers, print_table,
    run, show,
)


def one_line(value):
    """셀 안의 줄바꿈이 표를 깨뜨리지 않게 한다."""
    return " ".join(value.splitlines()) if isinstance(value, str) else value


def show_bom(args):
    supplier = None
    if args.supplier is not None:
        supplier = find_supplier(load_suppliers(args.data), args.supplier)["공급사"]
    bom = Bom(args.bom)
    rows = [
        row for row in bom.rows
        if supplier in (None, row["공급사"]) and args.status in (None, row["상태"])
    ]

    filters = [f"공급사 {supplier}"] if supplier else []
    filters += [f"상태 {args.status}"] if args.status else []
    suffix = f" ({', '.join(filters)})" if filters else ""
    print(f"{show(args.bom)}: 전체 {len(bom.rows)}품목 중 {len(rows)}품목{suffix}")
    if not rows:
        print("해당하는 품목이 없습니다.")
        return

    print_table(BOM_COLUMNS, [[one_line(row[column]) for column in BOM_COLUMNS] for row in rows])
    print()
    counts = Counter((row["공급사"], row["상태"]) for row in rows)
    print_table(["공급사", "상태", "품목 수"], [[*key, count] for key, count in counts.items()])


def main(argv=None):
    parser = argparse.ArgumentParser(description="BOM 현황 보기 (읽기 전용)")
    add_common_args(parser)
    parser.add_argument("--supplier", help="이 공급사만 (공급사명 또는 코드)")
    parser.add_argument("--status", choices=TRANSITIONS, help="이 상태만")
    return run(show_bom, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
