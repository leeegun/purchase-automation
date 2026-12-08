"""F8. 거래명세표 해석 결과를 BOM의 "발주" 품목과 대조한다. BOM을 바꾸지 않는다.

사용법:
    python scripts/reconcile.py work/extracted/<이름>.json

결과: work/extracted/<원본 파일명>.reconcile.json (update_bom.py receive의 입력)
"""

import argparse
import sys
from pathlib import Path

from common import (
    INVOICE_TYPE, Bom, ToolError, add_common_args, find_supplier, format_value,
    load_document, load_suppliers, match_items, normalize_part_no, print_table, print_warnings,
    run, show, write_json,
)


def compare(item, row):
    """불일치 사유 목록. 비어 있으면 일치."""
    if row["상태"] != "발주":
        return [f"발주 상태가 아님 ({row['상태']})"]
    reasons = []
    for key in ("수량", "단가"):
        if item[key] is None:
            reasons.append(f"명세표에 {key} 없음")
        elif item[key] != row[key]:
            ordered, invoiced = format_value(row[key]), format_value(item[key])
            reasons.append(f"{key} 불일치 (발주 {ordered}, 명세표 {invoiced})")
    return reasons


def reconcile_items(items, rows):
    def line(row, item, reasons):
        source = row or item
        return {
            "NO": row["NO"] if row else None,
            "도면번호/형번": source["도면번호/형번"],
            "품명": source["품명"],
            "발주 수량": row["수량"] if row else None,
            "명세표 수량": item["수량"] if item else None,
            "발주 단가": row["단가"] if row else None,
            "명세표 단가": item["단가"] if item else None,
            "판정": "불일치" if reasons else "일치",
            "사유": ", ".join(reasons),
        }

    lines, seen, unlinked = [], set(), {}
    for item, row, reason in match_items(items, rows):
        if row:
            seen.add(row["행"])
            lines.append(line(row, item, compare(item, row)))
        else:
            lines.append(line(None, item, [reason.replace("BOM에 없는", "발주에 없는")]))
            key = normalize_part_no(item["도면번호/형번"])
            if key:
                unlinked[key] = reason
    for row in rows:
        if row["상태"] == "발주" and row["행"] not in seen:
            # 명세표에 있는데 연결만 못 한 품목을 "명세표에 없음"이라고 하지 않는다
            reason = unlinked.get(normalize_part_no(row["도면번호/형번"]))
            text = f"명세표에 있지만 연결하지 못함: {reason}" if reason else "발주했지만 명세표에 없음"
            lines.append(line(row, None, [text]))
    return lines


def reconcile(args):
    doc, warnings = load_document(args.json, (INVOICE_TYPE,))
    if doc["날짜"] is None:
        raise ToolError("거래명세표 날짜가 없습니다. 입고일로 쓰이므로 문서를 확인해 주세요.")
    supplier = find_supplier(load_suppliers(args.data), doc["공급사"])
    rows = Bom(args.bom).of_supplier(supplier["공급사"])
    if not any(row["상태"] == "발주" for row in rows):
        raise ToolError(f"'{supplier['공급사']}'에 발주 상태인 품목이 없습니다.")

    lines = reconcile_items(doc["품목"], rows)
    print(f"거래명세표 {doc['문서번호']} / {doc['공급사']} / {doc['날짜']}")
    print_warnings(warnings)
    print_table(list(lines[0]), [list(line.values()) for line in lines])
    matched = sum(line["판정"] == "일치" for line in lines)
    print(f"일치 {matched}건, 불일치 {len(lines) - matched}건")

    path = args.work / "extracted" / f"{Path(doc['원본파일명']).stem}.reconcile.json"
    if args.dry_run:
        print(f"[DRY-RUN] 저장하지 않았습니다: {show(path)}")
        return
    write_json(path, {
        "공급사": supplier["공급사"],
        "문서번호": doc["문서번호"],
        "날짜": doc["날짜"],
        "원본파일명": doc["원본파일명"],
        "대조": lines,
    })
    print(f"저장: {show(path)}")


def main(argv=None):
    parser = argparse.ArgumentParser(description="발주 내역과 거래명세표 대조")
    add_common_args(parser)
    parser.add_argument("json", type=Path, help="거래명세표 해석 결과 JSON")
    return run(reconcile, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
