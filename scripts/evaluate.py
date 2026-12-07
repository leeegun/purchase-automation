"""해석 결과(work/extracted/)를 정답표와 비교해 정확도를 계산한다.

사용법:
    python scripts/evaluate.py                              # work/extracted/ (수정 후 해석)
    python scripts/evaluate.py --dir work/extracted/raw     # 최초 해석

채점: 문서번호, 날짜, 공급가액, 부가세, 합계, 품목별 도면번호/형번·수량·단가·lead_time_days
제외: 품명, 메모. 도면번호/형번은 정규화해서 같으면 정답이다.
"""

import argparse
import sys
from pathlib import Path

from common import (
    ROOT, ToolError, add_common_args, format_value, normalize_part_no, print_table,
    print_warnings, read_json, run, show,
)

DOC_FIELDS = ("문서번호", "날짜", "공급가액", "부가세", "합계")
PART = "도면번호/형번"
ITEM_FIELDS = (PART, "수량", "단가", "lead_time_days")


def same(field, expected, actual):
    if field == PART:
        return normalize_part_no(expected) == normalize_part_no(actual)
    return type(expected) is type(actual) and expected == actual


def pair_items(expected, actual):
    """정답 품목마다 해석 품목을 짝짓는다. 번호로 못 찾으면 품명, 그다음 남은 순서로 찾는다.

    번호만 틀린 품목에서 수량·단가까지 오답이 되지 않게 하기 위함이다.
    """
    pairs = [None] * len(expected)
    rest = list(actual)

    def take(test):
        for n, item in enumerate(expected):
            if pairs[n] is None:
                found = next((i for i, other in enumerate(rest) if test(item, other)), None)
                if found is not None:
                    pairs[n] = rest.pop(found)

    take(lambda a, b: same(PART, a[PART], b.get(PART)))
    take(lambda a, b: normalize_part_no(a["품명"]) == normalize_part_no(b.get("품명")))
    if pairs.count(None) == len(rest):
        take(lambda a, b: True)
    return pairs, rest


def grade(key, doc):
    """(채점 항목 수, 틀린 항목 [(항목, 정답, 해석)])"""
    total, wrong = 0, []

    def score(label, field, expected, actual):
        nonlocal total
        total += 1
        if not same(field, expected, actual):
            wrong.append((label, expected, actual))

    for field in DOC_FIELDS:
        score(field, field, key[field], doc.get(field))
    items = doc.get("품목")
    items = [i for i in items if isinstance(i, dict)] if isinstance(items, list) else []
    pairs, extra = pair_items(key["품목"], items)
    for expected, actual in zip(key["품목"], pairs):
        for field in ITEM_FIELDS:
            value = actual.get(field) if actual else "(품목 누락)"
            score(f"{expected['품명']} / {field}", field, expected[field], value)
    for item in extra:  # 문서에 없는 품목을 만들어 낸 경우도 오답
        total += 1
        wrong.append(("정답에 없는 품목", None, item.get(PART) or item.get("품명")))
    return total, wrong


def load_results(folder):
    """{원본파일명: 해석 결과}"""
    results, sources = {}, {}
    for path in sorted(folder.glob("*.json")):
        if path.name.endswith(".reconcile.json"):
            continue
        doc = read_json(path)
        name = doc.get("원본파일명")
        if name in results:
            raise ToolError(
                f"같은 문서의 해석 결과가 두 개입니다: {sources[name]}, {path.name} (원본 {name})"
            )
        results[name], sources[name] = doc, path.name
    return results


def percent(correct, total):
    # 반올림 때문에 틀린 항목이 있는데 100%로 보이지 않게 내림한다
    return f"{correct * 1000 // total / 10:.1f}%"


def evaluate(args):
    keys = [read_json(path) for path in sorted(args.answer_key.glob("*.json"))]
    if not keys:
        raise ToolError(f"정답표가 없습니다: {show(args.answer_key)}")
    folder = args.dir or args.work / "extracted"
    if not folder.is_dir():
        raise ToolError(f"채점할 폴더가 없습니다: {show(folder)}")
    print(f"채점 폴더: {show(folder)}")
    results = load_results(folder)

    table, mistakes = [], []
    all_total = all_correct = graded = 0
    for key in keys:
        name = key["원본파일명"]
        doc = results.pop(name, None)
        if doc is None:
            table.append([name, None, None, "해석 결과 없음"])
            continue
        total, wrong = grade(key, doc)
        correct = total - len(wrong)
        graded += 1
        all_total += total
        all_correct += correct
        table.append([name, correct, total, percent(correct, total)])
        mistakes += [[name, label, format_value(a), format_value(b)] for label, a, b in wrong]
    if not graded:
        raise ToolError(f"채점할 해석 결과가 없습니다: {show(folder)}")

    table.append(["전체", all_correct, all_total, percent(all_correct, all_total)])
    print_table(["문서", "정답", "항목", "정확도"], table)
    print(f"채점한 문서: {graded}/{len(keys)}개")
    print_warnings(f"정답표와 짝이 없는 해석 결과: 원본파일명 {name}" for name in results)
    if mistakes:
        print(f"\n틀린 항목 {len(mistakes)}개")
        print_table(["문서", "항목", "정답", "해석"], mistakes)
    else:
        print("틀린 항목 없음")


def main(argv=None):
    parser = argparse.ArgumentParser(description="해석 정확도 계산")
    add_common_args(parser)
    parser.add_argument(
        "--dir", type=Path, help="채점할 해석 결과 폴더 (기본: <work>/extracted)"
    )
    parser.add_argument(
        "--answer-key", type=Path, default=ROOT / "samples" / "answer_key", help="정답표 폴더"
    )
    return run(evaluate, parser, argv)


if __name__ == "__main__":
    sys.exit(main())
