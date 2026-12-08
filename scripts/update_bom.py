"""F4·F8. BOM에 기록하는 유일한 스크립트. 바뀌는 값을 전후 표로 보여준다.

사용법:
    python scripts/update_bom.py status --supplier 클로드정밀 --to 네고중
    python scripts/update_bom.py apply-quote work/extracted/<이름>.json
    python scripts/update_bom.py confirm --supplier 클로드정밀
    python scripts/update_bom.py order --supplier 클로드정밀 --date 2026-12-09 --po PO-20261209-S02
    python scripts/update_bom.py receive work/extracted/<이름>.reconcile.json

모든 명령에 --dry-run을 붙이면 저장하지 않는다.
"""

import argparse
import sys
from datetime import date
from pathlib import Path

from common import (
    QUOTE_TYPES, TRANSITIONS, Bom, ToolError, add_common_args, check_transition, find_supplier,
    format_value, item_label, load_document, load_suppliers, match_items, normalize_part_no,
    parse_date, print_table, print_warnings, read_json, run, show,
)
from make_po import po_number

# 값 확인이나 날짜 기록이 함께 필요한 상태는 전용 명령으로만 바꾼다
DEDICATED = {"견적확정": "confirm", "발주": "order", "입고완료": "receive"}
# 문서종류별로 반영할 수 있는 현재 상태. 1차 견적서를 다시 반영해 네고한 단가를 되돌리는 실수를 막는다
QUOTE_STATES = {"견적서": ("견적요청",), "재견적서": ("네고중", "견적수신")}


def commit(bom, changes, dry_run):
    """changes: [(행, {열: 새 값})]. 전후 표를 출력하고 저장한다."""
    columns = list(changes[0][1])
    headers = ["NO", "품명", "도면번호/형번"]
    for column in columns:
        headers += [f"{column}(전)", f"{column}(후)"]
    table = []
    for row, values in changes:
        line = [row["NO"], row["품명"], row["도면번호/형번"]]
        for column in columns:
            line += [row[column], values[column]]
        table.append(line)
    print_table(headers, table)

    if dry_run:
        print(f"[DRY-RUN] {len(changes)}품목, 저장하지 않았습니다.")
        return
    for row, values in changes:
        for column, value in values.items():
            bom.set(row, column, value)
    bom.save()
    print(f"{len(changes)}품목 저장: {show(bom.path)}")


def rows_to_change(rows, to):
    """이미 그 상태인 품목은 빼고, 하나라도 허용되지 않는 전이면 전체를 거부한다."""
    targets = [row for row in rows if row["상태"] != to]
    if not targets:
        raise ToolError(f"모든 품목이 이미 '{to}' 상태입니다.")
    for row in targets:
        check_transition(row, to)
    return targets


def open_supplier(args):
    supplier = find_supplier(load_suppliers(args.data), args.supplier)
    bom = Bom(args.bom)
    return supplier, bom, bom.of_supplier(supplier["공급사"])


def change_status(args):
    if args.to in DEDICATED:
        raise ToolError(f"'{args.to}'은(는) '{DEDICATED[args.to]}' 명령으로만 바꿀 수 있습니다.")
    _, bom, rows = open_supplier(args)
    targets = rows_to_change(rows, args.to)
    if args.to == "견적수신" and any(row["상태"] == "견적요청" for row in targets):
        raise ToolError("견적요청 상태는 'apply-quote'로 견적을 반영해야 견적수신이 됩니다.")
    commit(bom, [(row, {"상태": args.to}) for row in targets], args.dry_run)


def apply_quote(args):
    doc, warnings = load_document(args.json, QUOTE_TYPES)
    supplier = find_supplier(load_suppliers(args.data), doc["공급사"])
    bom = Bom(args.bom)
    rows = bom.of_supplier(supplier["공급사"])
    print(f"{doc['문서종류']} {doc['문서번호']} / {doc['공급사']} / {doc['날짜']}")

    changes, quoted = [], set()
    for item, row, reason in match_items(doc["품목"], rows):
        if row:
            quoted.add(row["행"])
            if item["수량"] != row["수량"]:
                reason = f"수량이 다름 (BOM {row['수량']}, 문서 {item['수량']})"
            elif item["단가"] is None:
                reason = "단가가 비어 있음"
            elif row["상태"] not in QUOTE_STATES[doc["문서종류"]]:
                allowed = "/".join(QUOTE_STATES[doc["문서종류"]])
                reason = f"현재 상태가 '{row['상태']}' ({doc['문서종류']}는 {allowed}에서만 반영)"
        if reason:
            warnings.append(f"반영 안 함 - {item_label(item)}: {reason}")
        else:
            changes.append((row, {"단가": item["단가"], "상태": "견적수신"}))
    warnings += [
        f"문서에 없는 BOM 품목 - {item_label(row)}" for row in rows if row["행"] not in quoted
    ]

    print_warnings(warnings)
    if not changes:
        raise ToolError("반영할 수 있는 품목이 없습니다. BOM은 바뀌지 않았습니다.")
    commit(bom, changes, args.dry_run)


def confirm(args):
    _, bom, rows = open_supplier(args)
    no_price = [item_label(row) for row in rows if row["단가"] is None]
    if no_price:
        raise ToolError(f"단가가 없는 품목이 있어 확정할 수 없습니다: {', '.join(no_price)}")
    targets = rows_to_change(rows, "견적확정")
    commit(bom, [(row, {"상태": "견적확정"}) for row in targets], args.dry_run)


def order(args):
    supplier, bom, rows = open_supplier(args)
    day = parse_date(args.date)
    expected = po_number(day, supplier)
    if args.po != expected:
        raise ToolError(f"발주번호가 발주일·공급사와 맞지 않습니다: {args.po} (예상: {expected})")
    po_path = args.work / "orders" / f"{args.po}.xlsx"
    if not po_path.exists():
        raise ToolError(f"발주서가 없습니다: {show(po_path)} (make_po.py를 먼저 실행하세요)")
    targets = rows_to_change(rows, "발주")
    print(f"발주번호 {args.po} / {supplier['공급사']}")
    commit(bom, [(row, {"발주일": day, "상태": "발주"}) for row in targets], args.dry_run)


def receive(args):
    result = read_json(args.json)
    missing = [key for key in ("공급사", "문서번호", "날짜", "대조") if key not in result]
    if missing:
        raise ToolError(f"reconcile.py의 대조 결과가 아닙니다. 없는 키: {', '.join(missing)}")
    day = parse_date(result["날짜"])
    bom = Bom(args.bom)
    by_no = {row["NO"]: row for row in bom.of_supplier(result["공급사"])}
    print(f"거래명세표 {result['문서번호']} / {result['공급사']} / 입고일 {day}")

    changes, warnings = [], []
    for line in result["대조"]:
        reason = None
        row = by_no.get(line["NO"])
        if line["판정"] != "일치":
            reason = line["사유"]
        elif row is None or normalize_part_no(row["도면번호/형번"]) != normalize_part_no(
            line["도면번호/형번"]
        ):
            reason = "대조한 뒤 BOM 품목이 바뀜, reconcile.py를 다시 실행하세요"
        elif row["상태"] != "발주":
            reason = f"현재 상태가 '{row['상태']}'"
        elif (row["수량"], row["단가"]) != (line["명세표 수량"], line["명세표 단가"]):
            reason = "대조한 뒤 BOM의 수량이나 단가가 바뀜, reconcile.py를 다시 실행하세요"
        if reason:
            warnings.append(f"입고 보류 - {item_label(line)}: {reason}")
        else:
            changes.append((row, {"입고일": day, "상태": "입고완료"}))
            # 날짜가 이상해도 막지 않는다. 문서를 확인하고 정하는 것은 사람이다
            ordered = row["발주일"]
            if not isinstance(ordered, date):
                warnings.append(
                    f"발주일과 비교하지 못함 - {item_label(line)}: "
                    f"BOM 발주일이 날짜가 아님 ({format_value(ordered)})"
                )
            elif day < ordered:
                warnings.append(
                    f"입고일이 발주일보다 빠름 - {item_label(line)}: 입고일 {day}, 발주일 {ordered}"
                )

    print_warnings(warnings)
    if not changes:
        raise ToolError("입고 처리할 품목이 없습니다. BOM은 바뀌지 않았습니다.")
    commit(bom, changes, args.dry_run)


def main(argv=None):
    parser = argparse.ArgumentParser(description="BOM 기록")
    commands = parser.add_subparsers(dest="command", required=True)

    def add(name, func, help_text, *, supplier=False, json_help=None):
        sub = commands.add_parser(name, help=help_text)
        add_common_args(sub)
        sub.set_defaults(func=func)
        if supplier:
            sub.add_argument("--supplier", required=True, help="공급사명 또는 코드")
        if json_help:
            sub.add_argument("json", type=Path, help=json_help)
        return sub

    sub = add("status", change_status, "상태만 변경", supplier=True)
    sub.add_argument("--to", required=True, choices=TRANSITIONS, help="바꿀 상태")
    add("apply-quote", apply_quote, "견적서·재견적서 반영", json_help="해석 결과 JSON")
    add("confirm", confirm, "견적 확정", supplier=True)
    sub = add("order", order, "발주 기록", supplier=True)
    sub.add_argument("--date", required=True, help="발주일 YYYY-MM-DD")
    sub.add_argument("--po", required=True, help="발주번호 (예: PO-20261209-S01)")
    add("receive", receive, "입고 기록", json_help="reconcile.py가 만든 대조 결과 JSON")
    return run(lambda args: args.func(args), parser, argv)


if __name__ == "__main__":
    sys.exit(main())
