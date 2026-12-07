"""샘플 데이터 숫자 검증. 기댓값은 docs/SAMPLE_SCENARIO.md 3~5절에서 직접 옮겼다.

실행: python -m unittest discover tests
"""

import csv
import json
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

SAMPLES = Path(__file__).resolve().parent.parent / "samples"

BOM_COLUMNS = [
    "NO", "품명", "도면번호/형번", "수량", "단위", "재질", "후처리",
    "제조사", "공급사", "비고", "단가", "발주일", "입고일", "상태",
]
# 문서: (공급가액, 부가세, 합계)
TOTALS = {
    "Q1": (445000, 44500, 489500),
    "Q2": (489000, 48900, 537900),
    "Q2R": (440100, 44010, 484110),
    "Q3": (234000, 23400, 257400),
    "I1": (445000, 44500, 489500),
    "I2": (440100, 44010, 484110),
    "I3": (237000, 23700, 260700),
}
PRICES = {
    "Q1": [85000, 4500, 32000, 68000, 125000],
    "Q2": [48000, 62000, 185000, 54000, 38000],
    "Q2R": [43200, 55800, 166500, 48600, 34200],
    "Q3": [42000, 55000, 18000, 26000, 33000],
    "I1": [85000, 4500, 32000, 68000, 125000],
    "I2": [43200, 55800, 166500, 48600, 34200],
    "I3": [42000, 55000, 19500, 26000, 33000],  # 센서 브라켓 단가 함정
}
LEAD_TIME_DAYS = {
    "Q1": [2, 2, 2, 7, 2],  # 에어실린더만 7일
    "Q2": [14] * 5, "Q2R": [14] * 5, "Q3": [7] * 5,
    "I1": [None] * 5, "I2": [None] * 5, "I3": [None] * 5,
}
DATES = {
    "Q1": "2026-12-03", "Q2": "2026-12-04", "Q2R": "2026-12-08", "Q3": "2026-12-04",
    "I1": "2026-12-16", "I2": "2026-12-22", "I3": "2026-12-18",
}


def load_key(doc_id):
    path = SAMPLES / "answer_key" / f"{doc_id}.json"
    return json.loads(path.read_text(encoding="utf-8"))


def load_bom():
    rows = list(load_workbook(SAMPLES / "BOM.xlsx")["BOM"].iter_rows(values_only=True))
    return list(rows[0]), [dict(zip(rows[0], row)) for row in rows[1:]]


def find_row(ws, text, column=1):
    """지정한 열의 값이 text인 행 번호."""
    return next(c.row for c in ws[chr(64 + column)] if c.value == text)


class AnswerKeyTest(unittest.TestCase):
    def test_totals(self):
        for doc_id, expected in TOTALS.items():
            with self.subTest(doc_id):
                key = load_key(doc_id)
                supply = sum(i["수량"] * i["단가"] for i in key["품목"])
                self.assertEqual(key["공급가액"], supply)
                self.assertEqual(key["부가세"] * 10, key["공급가액"])
                self.assertEqual(key["합계"], key["공급가액"] + key["부가세"])
                self.assertEqual((key["공급가액"], key["부가세"], key["합계"]), expected)

    def test_prices_and_dates(self):
        for doc_id, prices in PRICES.items():
            with self.subTest(doc_id):
                key = load_key(doc_id)
                self.assertEqual([i["단가"] for i in key["품목"]], prices)
                self.assertEqual(key["날짜"], DATES[doc_id])

    def test_lead_time_days(self):
        for doc_id, expected in LEAD_TIME_DAYS.items():
            with self.subTest(doc_id):
                days = [i["lead_time_days"] for i in load_key(doc_id)["품목"]]
                self.assertEqual(days, expected)

    def test_items_match_bom(self):
        _, bom = load_bom()
        for doc_id in TOTALS:
            with self.subTest(doc_id):
                key = load_key(doc_id)
                fields = ("도면번호/형번", "품명", "수량")
                self.assertEqual(
                    [tuple(i[f] for f in fields) for i in key["품목"]],
                    [tuple(r[f] for f in fields) for r in bom if r["공급사"] == key["공급사"]],
                )

    def test_source_files_exist(self):
        for doc_id in TOTALS:
            folder = "quotes" if doc_id.startswith("Q") else "invoices"
            self.assertTrue((SAMPLES / folder / load_key(doc_id)["원본파일명"]).exists())


class ProjectTest(unittest.TestCase):
    def test_project_info_has_no_answers(self):
        info = json.loads((SAMPLES / "project.json").read_text(encoding="utf-8"))
        self.assertEqual(set(info), {"프로젝트", "발주처"})


class BomTest(unittest.TestCase):
    def test_initial_bom(self):
        header, rows = load_bom()
        self.assertEqual(header, BOM_COLUMNS)
        self.assertEqual([row["NO"] for row in rows], list(range(1, 16)))
        for row in rows:
            self.assertEqual(row["상태"], "대기")
            for column in ("단가", "발주일", "입고일"):
                self.assertIsNone(row[column])

    def test_suppliers(self):
        with (SAMPLES / "suppliers.csv").open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(list(rows[0]), ["코드", "공급사", "구분", "담당자", "이메일"])
        self.assertEqual({r["공급사"] for r in rows}, {r["공급사"] for r in load_bom()[1]})
        for row in rows:
            self.assertTrue(row["이메일"].endswith(".example.com"))


class ExcelDocumentTest(unittest.TestCase):
    """엑셀 문서의 금액이 수식이 아닌 값이고, 날짜가 날짜 셀인지 확인한다."""

    def open(self, doc_id, folder):
        ws = load_workbook(SAMPLES / folder / load_key(doc_id)["원본파일명"]).active
        for row in ws.iter_rows():
            for cell in row:
                self.assertNotEqual(cell.data_type, "f", cell.coordinate)
        return ws

    def test_q3(self):
        ws = self.open("Q3", "quotes")
        self.assertEqual(ws["G8"].value, "단가(원)")
        self.assertEqual([ws.cell(r, 7).value for r in range(9, 14)], PRICES["Q3"])
        self.assertEqual(
            tuple(ws.cell(find_row(ws, k), 8).value for k in ("공급가액", "부가세", "합계")),
            TOTALS["Q3"],
        )
        self.assertEqual(ws["C6"].value, datetime(2026, 12, 4))
        self.assertTrue(ws.merged_cells.ranges)

    def test_i1(self):
        ws = self.open("I1", "invoices")
        first = find_row(ws, "일자") + 1
        last = find_row(ws, "합계")
        self.assertEqual([ws.cell(r, 6).value for r in range(first, last)], PRICES["I1"])
        self.assertEqual(ws.cell(first, 1).value, datetime(2026, 12, 16))
        self.assertEqual(
            (ws.cell(last, 7).value, ws.cell(last, 8).value, ws.cell(last + 1, 8).value),
            TOTALS["I1"],
        )


if __name__ == "__main__":
    unittest.main()
