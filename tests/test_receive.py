"""/receive가 쓰는 reconcile.py와 update_bom.py receive의 보완 부분 테스트 (6-5).

가상의 공급사와 품목을 임시 폴더에 만들어 쓴다. data/, work/, samples/는 건드리지 않는다.
"""

import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import date
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import reconcile  # noqa: E402
import update_bom  # noqa: E402
from common import BOM_COLUMNS, Bom  # noqa: E402

SUPPLIER = "시험상사"
ORDERED = date(2031, 3, 10)


def bom_row(no, part, ordered=ORDERED):
    values = {
        "NO": no, "품명": f"시험품{no}", "도면번호/형번": part, "수량": 2, "단위": "EA",
        "공급사": SUPPLIER, "단가": 1000, "발주일": ordered, "상태": "발주",
    }
    return [values.get(column) for column in BOM_COLUMNS]


def invoice_item(part, quantity=2, price=1000):
    return {
        "도면번호/형번": part, "품명": "시험품", "수량": quantity, "단가": price,
        "lead_time_days": None,
    }


class ReceiveTestCase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.data = Path(temp.name) / "data"
        self.work = Path(temp.name) / "work"
        self.data.mkdir()
        self.work.mkdir()
        (self.data / "suppliers.csv").write_text(
            "코드,공급사,구분,담당자,이메일\n"
            f"T01,{SUPPLIER},구매품,담당,test@example.com\n",
            encoding="utf-8",
        )

    def make_bom(self, *rows):
        book = Workbook()
        book.active.title = "BOM"
        for row in (BOM_COLUMNS, *rows):
            book.active.append(row)
        book.save(self.data / "BOM.xlsx")

    def call(self, main, *args):
        out = io.StringIO()
        with redirect_stdout(out), redirect_stderr(out):
            code = main([*args, "--data", str(self.data), "--work", str(self.work)])
        return code, out.getvalue()

    def reconcile(self, day, *items):
        """대조를 실행하고 대조 결과 파일 경로와 내용을 돌려준다."""
        supply = sum(item["수량"] * item["단가"] for item in items)
        path = self.work / "invoice.json"
        path.write_text(json.dumps({
            "문서종류": "거래명세표", "공급사": SUPPLIER, "문서번호": "T-1",
            "날짜": day.isoformat(), "원본파일명": "invoice.pdf", "품목": list(items),
            "공급가액": supply, "부가세": supply // 10, "합계": supply + supply // 10, "메모": "",
        }, ensure_ascii=False), encoding="utf-8")
        code, out = self.call(reconcile.main, str(path))
        self.assertEqual(code, 0, out)
        result = self.work / "extracted" / "invoice.reconcile.json"
        return result, json.loads(result.read_text(encoding="utf-8"))["대조"]

    def statuses(self):
        return [row["상태"] for row in Bom(self.data / "BOM.xlsx").rows]


class DateWarningTest(ReceiveTestCase):
    def receive(self, day, *extra):
        result, _ = self.reconcile(day, invoice_item("AA-1"), invoice_item("BB-2", quantity=1))
        return self.call(update_bom.main, "receive", str(result), *extra)

    def test_date_before_order_date_warns_but_does_not_block(self):
        self.make_bom(bom_row(1, "AA-1"), bom_row(2, "BB-2"))
        code, out = self.receive(date(2031, 3, 9))
        self.assertEqual(code, 0, out)
        warned = [line for line in out.splitlines() if "입고일이 발주일보다 빠름" in line]
        # 입고하는 품목에만 경고한다. 수량이 달라 보류한 품목은 발주 상태로 남는다
        self.assertEqual(len(warned), 1, out)
        self.assertIn("AA-1", warned[0])
        self.assertIn("입고일 2031-03-09, 발주일 2031-03-10", warned[0])
        self.assertEqual(self.statuses(), ["입고완료", "발주"])

    def test_dry_run_shows_warning_without_saving(self):
        self.make_bom(bom_row(1, "AA-1"), bom_row(2, "BB-2"))
        code, out = self.receive(date(2031, 3, 9), "--dry-run")
        self.assertEqual(code, 0, out)
        self.assertIn("입고일이 발주일보다 빠름", out)
        self.assertEqual(self.statuses(), ["발주", "발주"])

    def test_same_day_has_no_warning(self):
        self.make_bom(bom_row(1, "AA-1"), bom_row(2, "BB-2"))
        code, out = self.receive(ORDERED)
        self.assertEqual(code, 0, out)
        self.assertNotIn("발주일보다 빠름", out)
        self.assertNotIn("비교하지 못함", out)

    def test_missing_order_date_is_reported(self):
        self.make_bom(bom_row(1, "AA-1", ordered=None), bom_row(2, "BB-2"))
        code, out = self.receive(ORDERED)
        self.assertEqual(code, 0, out)
        self.assertIn("발주일과 비교하지 못함", out)


class UnlinkedReasonTest(ReceiveTestCase):
    def reasons(self, lines):
        return {line["NO"]: line["사유"] for line in lines if line["NO"] is not None}

    def test_item_listed_twice_is_not_reported_as_absent(self):
        self.make_bom(bom_row(1, "AA-1"), bom_row(2, "BB-2"))
        _, lines = self.reconcile(
            ORDERED, invoice_item("AA-1", quantity=1), invoice_item("aa - 1", quantity=1),
        )
        reasons = self.reasons(lines)
        self.assertEqual(reasons[1], "명세표에 있지만 연결하지 못함: 문서에 같은 품목이 여러 번 나옴")
        self.assertEqual(reasons[2], "발주했지만 명세표에 없음")

    def test_duplicate_part_number_in_bom_is_not_reported_as_absent(self):
        self.make_bom(bom_row(1, "AA-1"), bom_row(2, "AA-1"))
        _, lines = self.reconcile(ORDERED, invoice_item("AA-1"))
        expected = "명세표에 있지만 연결하지 못함: BOM에 같은 도면번호/형번이 여러 개 있음"
        self.assertEqual(self.reasons(lines), {1: expected, 2: expected})


if __name__ == "__main__":
    unittest.main()
