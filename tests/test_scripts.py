"""정형 스크립트 검증. 임시 폴더와 가짜 SMTP만 쓰고 실제 메일은 보내지 않는다.

실행: python -m unittest discover tests
"""

import contextlib
import csv
import io
import json
import shutil
import smtplib
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import check_bom  # noqa: E402
import common  # noqa: E402
import dump_xlsx  # noqa: E402
import evaluate  # noqa: E402
import make_po  # noqa: E402
import reconcile  # noqa: E402
import send_mail  # noqa: E402
import show_bom  # noqa: E402
import update_bom  # noqa: E402

SUPPLIERS = {"GPT MRO": "S01", "클로드정밀": "S02", "구글레이저": "S03"}
# SAMPLE_SCENARIO.md 4절의 최종 공급가액, 부가세, 합계
FINAL_TOTALS = {
    "GPT MRO": (445000, 44500, 489500),
    "클로드정밀": (440100, 44010, 484110),
    "구글레이저": (234000, 23400, 257400),
}
FINAL_PRICES = [
    85000, 4500, 32000, 68000, 125000, 43200, 55800, 166500, 48600, 34200,
    42000, 55000, 18000, 26000, 33000,
]
INVOICE_DATES = {
    "GPT MRO": date(2026, 12, 16),
    "클로드정밀": date(2026, 12, 22),
    "구글레이저": date(2026, 12, 18),
}
ORDER_DATE = "2026-12-09"


class TempCase(unittest.TestCase):
    """samples를 임시 폴더의 data로 복사해 쓴다."""

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.data, self.work = self.root / "data", self.root / "work"
        self.bom = self.data / "BOM.xlsx"
        self.extracted = self.work / "extracted"
        self.data.mkdir()
        self.extracted.mkdir(parents=True)
        for name in ("BOM.xlsx", "suppliers.csv", "project.json"):
            shutil.copyfile(ROOT / "samples" / name, self.data / name)
        # 실수로도 실제 서버에 접속하지 않게 모든 테스트에서 막는다
        patcher = mock.patch("smtplib.SMTP")
        self.smtp = patcher.start()
        self.addCleanup(patcher.stop)

    def call(self, module, *args, code=0):
        """스크립트를 실행하고 종료 코드를 확인한 뒤 전체 출력을 돌려준다."""
        out = io.StringIO()
        paths = ["--data", str(self.data), "--work", str(self.work)]
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
            result = module.main([*map(str, args), *paths])
        self.assertEqual(result, code, out.getvalue())
        return out.getvalue()

    def update(self, *args, code=0):
        return self.call(update_bom, *args, code=code)

    def extract(self, doc_id, change=None):
        """정답표를 "완벽한 해석 결과"로 저장한다. change로 일부를 바꿀 수 있다."""
        path = ROOT / "samples" / "answer_key" / f"{doc_id}.json"
        doc = json.loads(path.read_text(encoding="utf-8"))
        if change:
            change(doc)
        target = self.extracted / f"{Path(doc['원본파일명']).stem}.json"
        common.write_json(target, doc)
        return target

    def rows(self, supplier=None):
        return [r for r in common.Bom(self.bom).rows if supplier in (None, r["공급사"])]

    def edit_bom(self, no, column, value):
        bom = common.Bom(self.bom)
        bom.set(next(r for r in bom.rows if r["NO"] == no), column, value)
        bom.save()

    def quote(self, supplier, doc_id, change=None):
        self.update("status", "--supplier", supplier, "--to", "견적요청")
        return self.update("apply-quote", self.extract(doc_id, change))

    def place_order(self, supplier):
        """확정 → 발주서 → 발주 기록. 발주서 경로를 돌려준다."""
        number = f"PO-{ORDER_DATE.replace('-', '')}-{SUPPLIERS[supplier]}"
        self.update("confirm", "--supplier", supplier)
        self.call(make_po, "--supplier", supplier, "--date", ORDER_DATE)
        self.update("order", "--supplier", supplier, "--date", ORDER_DATE, "--po", number)
        return self.work / "orders" / f"{number}.xlsx"

    def receive(self, doc_id):
        path = self.extract(doc_id)
        self.call(reconcile, path)
        return self.update("receive", path.with_suffix(".reconcile.json"))


class FullFlowTest(TempCase):
    def test_full_flow(self):
        self.assertIn("문제 없음", self.call(check_bom))
        for supplier, doc_id in zip(SUPPLIERS, ("Q1", "Q2", "Q3")):
            self.quote(supplier, doc_id)
        self.assertEqual(
            [r["단가"] for r in self.rows("클로드정밀")], [48000, 62000, 185000, 54000, 38000]
        )

        # 네고 → 재견적으로 단가 덮어쓰기
        self.update("status", "--supplier", "클로드정밀", "--to", "네고중")
        self.update("apply-quote", self.extract("Q2R"))
        self.assertEqual([r["단가"] for r in self.rows()], FINAL_PRICES)
        self.assertEqual({r["상태"] for r in self.rows()}, {"견적수신"})
        self.assertEqual(sum(r["수량"] * r["단가"] for r in self.rows()), 1119100)

        for supplier, totals in FINAL_TOTALS.items():
            with self.subTest(supplier):
                self.check_po(self.place_order(supplier), supplier, totals)
        self.assertEqual(len(list((self.work / "orders").iterdir())), 3)
        self.assertEqual(
            {(r["상태"], r["발주일"]) for r in self.rows()}, {("발주", date(2026, 12, 9))}
        )

        for doc_id in ("I1", "I2"):
            self.assertNotIn("[경고]", self.receive(doc_id))
        self.assertIn("단가 불일치 (발주 18,000, 명세표 19,500)", self.receive("I3"))

        held = [r for r in self.rows() if r["상태"] != "입고완료"]
        self.assertEqual(
            [(r["품명"], r["상태"], r["입고일"]) for r in held], [("센서 브라켓", "발주", None)]
        )
        done = [r for r in self.rows() if r["상태"] == "입고완료"]
        self.assertEqual(len(done), 14)
        for row in done:
            self.assertEqual(row["입고일"], INVOICE_DATES[row["공급사"]])
        self.assertEqual([r["단가"] for r in self.rows()], FINAL_PRICES)

        # 같은 명세표를 다시 입고 처리하면 거부
        before = self.bom.read_bytes()
        name = "I3_google-laser_invoice.reconcile.json"
        self.update("receive", self.extracted / name, code=1)
        self.assertEqual(self.bom.read_bytes(), before)

    def check_po(self, path, supplier, totals):
        ws = load_workbook(path).active
        for row in ws.iter_rows():
            for cell in row:
                self.assertNotEqual(cell.data_type, "f", cell.coordinate)
        self.assertEqual((ws["C3"].value, ws["H3"].value), (path.stem, datetime(2026, 12, 9)))
        self.assertEqual((ws["C4"].value, ws["H4"].value), ("(주)샘플로보틱스", supplier))

        values = list(ws.iter_rows(values_only=True))
        bom_rows = self.rows(supplier)
        lines = values[10:10 + len(bom_rows)]
        self.assertEqual(
            [(v[1], v[5], v[7], v[8]) for v in lines],
            [(r["도면번호/형번"], r["수량"], r["단가"], r["수량"] * r["단가"]) for r in bom_rows],
        )
        days = {"GPT MRO": [2, 2, 2, 7, 2], "클로드정밀": [14] * 5, "구글레이저": [7] * 5}
        self.assertEqual([v[9] for v in lines], days[supplier])
        amounts = {v[0]: v[8] for v in values}
        self.assertEqual(tuple(amounts[k] for k in ("공급가액", "부가세", "합계")), totals)
        self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(ws.page_setup.fitToWidth, 1)


class UpdateBomTest(TempCase):
    def assert_rejected(self, text, *args, module=update_bom):
        """거부되고 BOM이 그대로인지 확인한다."""
        before = self.bom.read_bytes()
        self.assertIn(text, self.call(module, *args, code=1))
        self.assertEqual(self.bom.read_bytes(), before)

    def test_forbidden_transitions(self):
        supplier = ("--supplier", "클로드정밀")
        self.assert_rejected("바꿀 수 없습니다", "status", *supplier, "--to", "네고중")
        self.assert_rejected("confirm", "status", *supplier, "--to", "견적확정")
        self.assert_rejected("order", "status", *supplier, "--to", "발주")
        self.assert_rejected("receive", "status", *supplier, "--to", "입고완료")
        self.assert_rejected("현재 상태가 '대기'", "apply-quote", self.extract("Q2"))
        self.update("status", *supplier, "--to", "견적요청")
        self.assert_rejected("이미", "status", *supplier, "--to", "견적요청")
        self.assert_rejected("apply-quote", "status", *supplier, "--to", "견적수신")
        self.assert_rejected("바꿀 수 없습니다", "status", *supplier, "--to", "대기")

    def test_transition_table(self):
        allowed = {
            ("대기", "견적요청"), ("견적요청", "견적수신"), ("견적수신", "네고중"),
            ("네고중", "견적수신"), ("견적수신", "견적확정"), ("견적확정", "발주"),
            ("발주", "입고완료"),
        }
        for state in common.TRANSITIONS:
            for to in common.TRANSITIONS:
                row = {"NO": 1, "품명": "x", "상태": state}
                with self.subTest(f"{state}→{to}"):
                    if (state, to) in allowed:
                        common.check_transition(row, to)
                    else:
                        with self.assertRaises(common.ToolError):
                            common.check_transition(row, to)

    def test_confirm_needs_all_prices(self):
        self.quote("GPT MRO", "Q1")
        self.edit_bom(4, "단가", None)
        self.assert_rejected("에어실린더", "confirm", "--supplier", "GPT MRO")

    def test_old_quote_cannot_undo_negotiated_price(self):
        self.quote("클로드정밀", "Q2")
        self.update("status", "--supplier", "클로드정밀", "--to", "네고중")
        self.assert_rejected("반영할 수 있는 품목이 없습니다", "apply-quote", self.extract("Q2"))

    def test_quote_holds_problem_items(self):
        def change(doc):
            doc["품목"][0]["수량"] = 3
            doc["품목"][1]["도면번호/형번"] = "9999ZZ"
            doc["품목"][2]["단가"] = None
            doc["공급가액"] = doc["부가세"] = doc["합계"] = None

        output = self.quote("GPT MRO", "Q1", change)
        for text in (
            "수량이 다름 (BOM 2, 문서 3)", "BOM에 없는 품목", "단가가 비어 있음",
            "문서에 없는 BOM 품목 - 볼베어링",
        ):
            self.assertIn(text, output)
        rows = self.rows("GPT MRO")
        self.assertEqual([r["단가"] for r in rows], [None, None, None, 68000, 125000])
        self.assertEqual([r["상태"] for r in rows], ["견적요청"] * 3 + ["견적수신"] * 2)
        # 고친 해석 결과를 다시 반영하면 보류된 품목만 채워진다
        self.update("apply-quote", self.extract("Q1"))
        self.assertEqual([r["단가"] for r in self.rows("GPT MRO")], FINAL_PRICES[:5])

    def test_wrong_totals_are_rejected(self):
        self.update("status", "--supplier", "GPT MRO", "--to", "견적요청")
        for key in ("공급가액", "부가세", "합계"):
            with self.subTest(key):
                path = self.extract("Q1", lambda doc, k=key: doc.update({k: doc[k] + 1000}))
                self.assert_rejected("검증 실패", "apply-quote", path)

    def test_order_needs_matching_po(self):
        self.quote("GPT MRO", "Q1")
        self.update("confirm", "--supplier", "GPT MRO")
        args = ("order", "--supplier", "S01", "--date", ORDER_DATE, "--po")
        self.assert_rejected("맞지 않습니다", *args, "PO-20261209-S02")
        self.assert_rejected("발주서가 없습니다", *args, "PO-20261209-S01")

    def test_po_needs_confirmed_status(self):
        self.quote("GPT MRO", "Q1")
        args = ("--supplier", "GPT MRO", "--date", ORDER_DATE)
        self.assert_rejected("견적확정", *args, module=make_po)
        self.assertFalse((self.work / "orders").exists())

    def test_po_leaves_unknown_lead_time_blank(self):
        self.quote("클로드정밀", "Q2")
        self.extract("Q2R")  # 반영하지 않은 최신 견적서
        self.update("confirm", "--supplier", "클로드정밀")
        output = self.call(make_po, "--supplier", "클로드정밀", "--date", ORDER_DATE)
        self.assertEqual(output.count("납기를 비워 둠"), 5)

    def test_dry_run_changes_nothing(self):
        def assert_unchanged(*args, module=update_bom):
            before = self.bom.read_bytes()
            self.assertIn("DRY-RUN", self.call(module, *args, "--dry-run"))
            self.assertEqual(self.bom.read_bytes(), before)

        supplier = ("--supplier", "GPT MRO")
        order = (*supplier, "--date", ORDER_DATE)
        assert_unchanged("status", *supplier, "--to", "견적요청")
        self.update("status", *supplier, "--to", "견적요청")
        assert_unchanged("apply-quote", self.extract("Q1"))
        self.update("apply-quote", self.extract("Q1"))
        assert_unchanged("confirm", *supplier)
        self.update("confirm", *supplier)
        assert_unchanged(*order, module=make_po)
        self.assertFalse((self.work / "orders").exists())
        self.call(make_po, *order)
        assert_unchanged("order", *order, "--po", "PO-20261209-S01")
        self.update("order", *order, "--po", "PO-20261209-S01")
        path = self.extract("I1")
        result = path.with_suffix(".reconcile.json")
        assert_unchanged(path, module=reconcile)
        self.assertFalse(result.exists())
        self.call(reconcile, path)
        assert_unchanged("receive", result)

    def test_bom_open_in_excel(self):
        before = self.bom.read_bytes()
        with mock.patch("common.os.replace", side_effect=PermissionError):
            output = self.update("status", "--supplier", "S01", "--to", "견적요청", code=1)
        self.assertIn("BOM.xlsx를 닫아 주세요", output)
        self.assertEqual(self.bom.read_bytes(), before)
        self.assertEqual(
            sorted(p.name for p in self.data.iterdir()), ["BOM.xlsx", "project.json", "suppliers.csv"]
        )

    def test_reconcile_reports_missing_and_extra(self):
        def change(doc):
            doc["품목"][0]["수량"] = 1
            doc["품목"][1]["도면번호/형번"] = "9999ZZ"
            doc["공급가액"], doc["부가세"], doc["합계"] = 360000, 36000, 396000

        self.quote("GPT MRO", "Q1")
        self.place_order("GPT MRO")
        output = self.call(reconcile, self.extract("I1", change))
        for text in (
            "수량 불일치 (발주 2, 명세표 1)", "발주에 없는 품목", "발주했지만 명세표에 없음",
            "일치 3건, 불일치 3건",
        ):
            self.assertIn(text, output)

    def test_stale_reconcile_is_held(self):
        self.quote("GPT MRO", "Q1")
        self.place_order("GPT MRO")
        path = self.extract("I1")
        self.call(reconcile, path)
        self.edit_bom(1, "단가", 80000)
        output = self.update("receive", path.with_suffix(".reconcile.json"))
        self.assertIn("대조한 뒤 BOM의 수량이나 단가가 바뀜", output)
        self.assertEqual([r["상태"] for r in self.rows("GPT MRO")], ["발주"] + ["입고완료"] * 4)


class OrderMailTest(TempCase):
    NOTES = ("--note", "후처리 포함 단가", "--note", "운반비  별도")

    def args(self, supplier="클로드정밀", day=ORDER_DATE):
        return ("--supplier", supplier, "--date", day, "--mail")

    def confirmed(self, supplier="클로드정밀", doc_id="Q2", change=None):
        self.quote(supplier, doc_id, change)
        self.update("confirm", "--supplier", supplier)

    def mails(self):
        return sorted((self.work / "mail").glob("*_order_*.md"))

    def test_mail_draft(self):
        self.confirmed()
        self.call(make_po, *self.args(), *self.NOTES)
        [path] = self.mails()
        self.assertRegex(path.name, r"^\d{8}-\d{6}_order_S02\.md$")
        head, body = send_mail.read_mail(path)
        self.assertEqual(head["status"], "초안")
        self.assertEqual(head["to"], "quote@claude-precision.example.com")
        self.assertEqual(head["subject"], "[발주] 웨이퍼 트랜스퍼 로봇 머시닝 가공품 PO-20261209-S02")
        [attachment] = send_mail.find_attachments(head["attachments"], self.work)
        self.assertEqual(attachment.name, "PO-20261209-S02.xlsx")
        quote = common.read_json(self.extracted / "Q2_claude-precision_quote.json")
        supply = quote["공급가액"]
        for text in (
            "- 발주번호: PO-20261209-S02",
            f"견적번호 {quote['문서번호']} (견적일 {quote['날짜']})",
            "- 품목 수: 5품목",
            f"- 공급가액: {supply:,}원",
            f"- 합계: {supply + supply // 10:,}원",
            "납기: 발주일로부터 14일 (납기 예정일 2026-12-23 (수))",
            "비고\n- 후처리 포함 단가\n- 운반비 별도\n",
            "첨부한 발주서(PO-20261209-S02.xlsx)",
            "문의 사항이 있으시면 회신 주십시오.",
            "(주)샘플로보틱스 구매팀\n로버트리\npurchase@sample-robotics.example.com",
        ):
            self.assertIn(text, body)
        values = [row[0] for row in load_workbook(attachment).active.iter_rows(values_only=True)]
        start = values.index("비고")
        self.assertEqual(values[start + 1:start + 3], ["- 후처리 포함 단가", "- 운반비 별도"])

    def test_no_notes_and_different_lead_times(self):
        self.confirmed("GPT MRO", "Q1")
        self.call(make_po, *self.args("GPT MRO"))
        _, body = send_mail.read_mail(self.mails()[0])
        self.assertNotIn("비고", body)
        self.assertIn("1. LM 가이드 (LGB15-2-300): 2일, 2026-12-11 (금)", body)
        self.assertIn("4. 에어실린더 (ACQ32-100): 7일, 2026-12-16 (수)", body)

    def test_unknown_lead_time_and_weekend(self):
        def change(doc):
            doc["품목"][0]["lead_time_days"] = None
            doc["품목"][1]["lead_time_days"] = 3

        self.confirmed(change=change)
        output = self.call(make_po, *self.args())
        self.assertIn("납기 예정일이 주말입니다: 2026-12-12 (토)", output)
        _, body = send_mail.read_mail(self.mails()[0])
        self.assertIn("(WTR-M01-0001-0): 납기 회신 부탁드립니다", body)

    def test_preview_before_confirm_writes_nothing(self):
        self.quote("클로드정밀", "Q2")
        before = self.bom.read_bytes()
        output = self.call(make_po, *self.args(), "--dry-run")
        for text in ("근거 견적:", "견적 메모:", "메일 본문:", "DRY-RUN"):
            self.assertIn(text, output)
        self.assertEqual(self.bom.read_bytes(), before)
        self.assertFalse((self.work / "orders").exists())
        self.assertFalse((self.work / "mail").exists())
        self.assertIn("견적확정", self.call(make_po, *self.args(), code=1))

    def test_quote_must_match_bom(self):
        self.quote("클로드정밀", "Q2")
        self.extract("Q2R")  # 반영하지 않은 최신 견적서
        self.assertIn("단가가 BOM과 달라", self.call(make_po, *self.args(), "--dry-run", code=1))
        shutil.rmtree(self.extracted)
        self.assertIn("해석 결과가 없어", self.call(make_po, *self.args(), "--dry-run", code=1))

    def test_sent_order_is_not_made_again(self):
        self.confirmed()
        self.call(make_po, *self.args())
        [path] = self.mails()
        path.write_text(
            path.read_text(encoding="utf-8").replace("status: 초안", "status: 발송"),
            encoding="utf-8",
        )
        self.assertIn(path.name, self.call(make_po, *self.args(day="2026-12-10"), code=1))
        self.assertFalse((self.work / "orders" / "PO-20261210-S02.xlsx").exists())
        # 메일 파일이 없어도 발송 기록으로 막고, 실패한 발송은 막지 않는다
        path.unlink()
        log = self.work / "mail" / "sent_log.csv"
        for result, code in (("실패: SMTPException", 0), ("성공", 1)):
            with log.open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(send_mail.LOG_COLUMNS)
                writer.writerow(["2026-12-09 10:00:00", path.name, "a", "b", result])
            self.call(make_po, *self.args(), code=code)

    def test_project_info_is_required(self):
        self.confirmed()
        (self.data / "project.json").unlink()
        self.assertIn("project.json", self.call(make_po, *self.args(), code=1))
        self.assertFalse((self.work / "orders").exists())


class CheckBomTest(TempCase):
    def test_problems(self):
        for no, column, value in (
            (1, "품명", None), (2, "수량", 0), (3, "수량", 1.5), (4, "공급사", "없는업체"),
            (5, "상태", "보류"), (7, "도면번호/형번", "wtr-m01-0001 -0"), (8, "단위", None),
        ):
            self.edit_bom(no, column, value)
        output = self.call(check_bom, code=1)
        for text in (
            "품명 누락", "양의 정수가 아님: 0", "양의 정수가 아님: 1.5", "없는 공급사: 없는업체",
            "상태 값이 올바르지 않음: 보류", "중복", "단위 누락", "문제 7건",
        ):
            self.assertIn(text, output)

    def test_wrong_columns(self):
        wb = load_workbook(self.bom)
        wb["BOM"].delete_cols(5)
        wb.save(self.bom)
        self.assertIn("없는 열: 단위", self.call(check_bom, code=1))


class ShowBomTest(TempCase):
    def shown(self, *args):
        """출력된 품목 표의 NO 목록"""
        table = self.call(show_bom, *args).split("\n\n")[0]
        return [int(line.split()[0]) for line in table.splitlines()[3:]]

    def test_filters(self):
        self.update("status", "--supplier", "GPT MRO", "--to", "견적요청")
        self.edit_bom(7, "상태", "견적요청")
        for args, expected in (
            ([], list(range(1, 16))),
            (["--supplier", "GPT MRO"], [1, 2, 3, 4, 5]),
            (["--supplier", "S02"], [6, 7, 8, 9, 10]),
            (["--status", "견적요청"], [1, 2, 3, 4, 5, 7]),
            (["--supplier", "클로드정밀", "--status", "대기"], [6, 8, 9, 10]),
        ):
            with self.subTest(args):
                self.assertEqual(self.shown(*args), expected)

    def test_output(self):
        for column, value in (
            ("단가", 48000), ("발주일", date(2026, 12, 9)), ("비고", "첫 줄\n둘째 줄"),
        ):
            self.edit_bom(6, column, value)
        output = self.call(show_bom, "--supplier", "클로드정밀")
        self.assertIn("전체 15품목 중 5품목 (공급사 클로드정밀)", output)
        for text in (
            *common.BOM_COLUMNS, "WTR-M01-0001-0", "48,000", "2026-12-09", "첫 줄 둘째 줄",
        ):
            self.assertIn(text, output)
        self.assertRegex(output, r"클로드정밀 +대기 +5\n")

    def test_no_match_is_not_an_error(self):
        output = self.call(show_bom, "--supplier", "GPT MRO", "--status", "발주")
        self.assertIn("해당하는 품목이 없습니다", output)

    def test_unknown_supplier(self):
        for name in ("없는업체", ""):
            with self.subTest(name):
                output = self.call(show_bom, "--supplier", name, code=1)
                self.assertIn("suppliers.csv에 없는 공급사", output)

    def test_problem_rows_are_shown(self):
        # check_bom이 지적하는 행도 현황에서 빠지지 않아야 한다
        for column in ("품명", "공급사", "상태"):
            self.edit_bom(3, column, None)
        self.assertEqual(self.shown(), list(range(1, 16)))

    def test_read_only(self):
        before = self.bom.read_bytes()
        self.call(show_bom)
        self.assertEqual(self.bom.read_bytes(), before)
        self.assertEqual({p.name for p in self.data.iterdir()}, {"BOM.xlsx", "suppliers.csv", "project.json"})


class NormalizeTest(unittest.TestCase):
    def test_normalize(self):
        normalize = common.normalize_part_no
        for text in ("LGB 15-2-300", "lgb15-2-300", " LGB15-2-300 "):
            self.assertEqual(normalize(text), "LGB15-2-300")
        for text in ("WTR-M01-0002 Rev.1", "WTR-M01-0002(Rev 1)", "WTR-M01-0002Rev.1"):
            self.assertEqual(normalize(text), "WTR-M01-0002-1", text)
        for revision in ("Rev.1", "1", 1):
            self.assertEqual(normalize("WTR-M01-0002", revision), "WTR-M01-0002-1")
        self.assertEqual(normalize("WTR-M01-0001", 0), "WTR-M01-0001-0")
        self.assertEqual(normalize("ABC-REVERSE"), "ABC-REVERSE")
        self.assertEqual(normalize(None), "")


class EvaluateTest(TempCase):
    DOCS = ("Q1", "Q2", "Q2R", "Q3", "I1", "I2", "I3")

    def test_perfect(self):
        for doc_id in self.DOCS:
            self.extract(doc_id)
        output = self.call(evaluate)
        self.assertEqual(output.count("100.0%"), 8)
        self.assertIn("채점한 문서: 7/7개", output)
        self.assertIn("틀린 항목 없음", output)

    def test_mistakes_are_named(self):
        def change(doc):
            doc["날짜"] = "2026-12-05"
            doc["품목"][0]["도면번호/형번"] = "WTR-M01-0001-9"
            doc["품목"][1]["단가"] = 62001
            doc["품목"][2]["lead_time_days"] = None
            doc["품목"][3]["품명"] = doc["메모"] = "채점 제외"

        for doc_id in self.DOCS:
            self.extract(doc_id, change if doc_id == "Q2" else None)
        output = self.call(evaluate)
        self.assertIn("84.0%", output)  # 25항목 중 4개 오답
        self.assertIn("97.7%", output)  # 175항목 중 4개 오답
        mistakes = output.split("틀린 항목 4개\n")[1].splitlines()[2:]
        labels = (
            "날짜", "승강 샤프트 / 도면번호/형번", "모터 브라켓 / 단가",
            "베이스 플레이트 / lead_time_days",
        )
        self.assertEqual(len(mistakes), len(labels))
        for line, label in zip(mistakes, labels):
            self.assertIn("Q2_claude-precision_quote.pdf", line)
            self.assertIn(label, line)

    def test_missing_and_invented_items(self):
        def change(doc):
            doc["품목"][4] = {**doc["품목"][4], "도면번호/형번": "X-1", "품명": "없는 품목"}
            doc["품목"].append({**doc["품목"][4], "도면번호/형번": "X-2"})

        self.extract("Q2", change)
        output = self.call(evaluate)
        self.assertIn("품목 누락", output)
        self.assertEqual(output.count("정답에 없는 품목"), 2)
        self.assertIn("해석 결과 없음", output)
        self.assertIn("채점한 문서: 1/7개", output)

    def test_dir_option(self):
        # 수정 후 해석(extracted)은 정답, 최초 해석(raw)은 단가 하나가 틀림
        raw = self.extracted / "raw"
        for doc_id in self.DOCS:
            self.extract(doc_id)
        self.extract("Q1", lambda doc: doc["품목"][0].update({"단가": 1}))
        raw.mkdir()
        for path in self.extracted.glob("*.json"):
            shutil.copyfile(path, raw / path.name)
        self.extract("Q1")

        output = self.call(evaluate)
        self.assertIn("채점 폴더: ", output)
        self.assertIn("틀린 항목 없음", output)
        output = self.call(evaluate, "--dir", raw)
        self.assertIn(f"채점 폴더: {raw.resolve()}", output)
        self.assertIn("틀린 항목 1개", output)
        self.assertIn("LM 가이드 / 단가", output)
        self.assertIn("채점한 문서: 7/7개", output)

    def test_dir_must_exist(self):
        output = self.call(evaluate, "--dir", self.extracted / "raw", code=1)
        self.assertIn("채점할 폴더가 없습니다", output)
        self.extracted.joinpath("raw").mkdir()
        output = self.call(evaluate, "--dir", self.extracted / "raw", code=1)
        self.assertIn("채점할 해석 결과가 없습니다", output)


class DumpXlsxTest(TempCase):
    def make_book(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "견적서"
        ws["A1"] = "견 적 서"
        ws.merge_cells("A1:D1")
        ws["A3"], ws["B3"] = "견적일", datetime(2026, 12, 8)
        ws["A5"], ws["B5"], ws["C5"], ws["D5"] = "도면번호", "수량", "단가", "금액"
        ws["A6"], ws["B6"], ws["C6"] = "WTR-S01-0001\nRev.0", 2, 42000
        ws["D6"] = "=B6*C6"
        ws["A7"] = "   "  # 공백만 있는 셀은 값이 없는 셀로 본다
        notes = wb.create_sheet("비고")
        notes["B2"] = "유효기간 30일"
        notes.merge_cells("B2:C3")
        path = self.root / "quote.xlsx"
        wb.save(path)
        return path

    def test_output(self):
        path = self.make_book()
        before = path.read_bytes()
        output = self.call(dump_xlsx, path)
        for text in (
            "시트 1/2: 견적서 (범위 A1:D7)", "병합: A1:D1", "A1: 견 적 서", "B3: 2026-12-08",
            "A6: WTR-S01-0001\\nRev.0", "B6: 2", "C6: 42000",
            "D6: (계산값 없음)  [수식 =B6*C6]", "값이 있는 셀: 11개",
            "시트 2/2: 비고", "병합: B2:C3", "B2: 유효기간 30일", "값이 있는 셀: 1개",
        ):
            self.assertIn(text, output)
        self.assertNotIn("A7:", output)
        self.assertEqual(path.read_bytes(), before)

    def test_cached_formula_value(self):
        # Excel에서 저장한 파일처럼 계산값이 저장된 수식은 값과 수식을 함께 보여준다
        def opened(path, data_only):
            wb = load_workbook(path, data_only=data_only)
            if data_only:
                wb["견적서"]["D6"] = 84000
            return wb

        path = self.make_book()
        with mock.patch.object(dump_xlsx, "open_book", side_effect=opened):
            output = self.call(dump_xlsx, path)
        self.assertIn("D6: 84000  [수식 =B6*C6]", output)

    def test_bad_files(self):
        text_file = self.root / "quote.txt"
        text_file.write_text("견적서", encoding="utf-8")
        fake = self.root / "fake.xlsx"
        fake.write_text("엑셀 아님", encoding="utf-8")
        for path, message in (
            (self.root / "없음.xlsx", "파일이 없습니다"),
            (text_file, "xlsx 파일만"),
            (fake, "xlsx 파일로 읽을 수 없습니다"),
        ):
            with self.subTest(path.name):
                self.assertIn(message, self.call(dump_xlsx, path, code=1))


class SendMailTest(TempCase):
    PASSWORD = "abcdefghijklmnop"

    def setUp(self):
        super().setUp()
        self.env = self.root / "fake.env"
        self.write_env("true")
        self.mail = self.work / "mail" / "po.md"
        self.log = self.work / "mail" / "sent_log.csv"
        self.mail.parent.mkdir()
        (self.work / "orders").mkdir()
        (self.work / "orders" / "PO.xlsx").write_bytes(b"po")
        self.server = self.smtp.return_value.__enter__.return_value

    def write_env(self, test_mode):
        self.env.write_text(
            "GMAIL_ADDRESS=me@example.com\nGMAIL_APP_PASSWORD=abcd efgh ijkl mnop\n"
            f"TEST_MODE={test_mode}\nTEST_RECIPIENT=test@example.com\n",
            encoding="utf-8",
        )

    def send(self, status, *args, code=0, attachments="work/orders/PO.xlsx"):
        self.mail.write_text(
            "---\nto: sales@gpt-mro.example.com\nsubject: 발주서: 송부\n"
            f"attachments: {attachments}\nstatus: {status}\n---\n안녕하세요.\nstatus: 본문\n",
            encoding="utf-8",
        )
        output = self.call(send_mail, self.mail, "--env", self.env, *args, code=code)
        for text in (self.PASSWORD, "abcd efgh"):
            self.assertNotIn(text, output)
        return output

    def test_unapproved_is_refused(self):
        for status in ("초안", "발송", "아무거나"):
            with self.subTest(status):
                self.send(status, code=1)
                self.smtp.assert_not_called()
                self.assertFalse(self.log.exists())

    def test_approved_is_sent_once(self):
        self.send("승인")
        self.server.starttls.assert_called_once()
        self.server.login.assert_called_once_with("me@example.com", self.PASSWORD)
        msg = self.server.send_message.call_args.args[0]
        self.assertEqual(msg["To"], "test@example.com")
        self.assertEqual(msg["Subject"], "[TEST → sales@gpt-mro.example.com] 발주서: 송부")
        self.assertEqual([p.get_filename() for p in msg.iter_attachments()], ["PO.xlsx"])

        text = self.mail.read_text(encoding="utf-8")
        self.assertIn("status: 발송\n---", text)
        self.assertIn("status: 본문", text)
        with self.log.open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0], send_mail.LOG_COLUMNS)
        self.assertEqual(
            rows[1][1:], ["po.md", "sales@gpt-mro.example.com", "test@example.com", "성공"]
        )
        self.assertNotIn(self.PASSWORD, self.log.read_text(encoding="utf-8-sig"))

        # 같은 파일을 다시 실행하면 거부
        self.call(send_mail, self.mail, "--env", self.env, code=1)
        self.server.send_message.assert_called_once()

    def test_test_mode_off_only_when_false(self):
        for value, recipient in (
            ("flase", "test@example.com"),
            ("", "test@example.com"),
            ("false", "sales@gpt-mro.example.com"),
        ):
            with self.subTest(value):
                self.write_env(value)
                self.assertIn(f"수신자: {recipient} ", self.send("초안", "--dry-run"))

    def test_dry_run_does_not_send(self):
        self.assertIn("DRY-RUN", self.send("승인", "--dry-run"))
        self.smtp.assert_not_called()
        self.assertIn("status: 승인", self.mail.read_text(encoding="utf-8"))
        self.assertFalse(self.log.exists())

    def test_failure_keeps_status_and_hides_password(self):
        self.server.login.side_effect = smtplib.SMTPAuthenticationError(
            535, self.PASSWORD.encode()
        )
        self.assertIn("인증 실패 (코드 535)", self.send("승인", code=1))
        self.assertIn("status: 승인", self.mail.read_text(encoding="utf-8"))
        log = self.log.read_text(encoding="utf-8-sig")
        self.assertIn("실패", log)
        self.assertNotIn(self.PASSWORD, log)

    def test_attachment_outside_work_is_refused(self):
        for name in ("fake.env", "work/../fake.env", str(self.env)):
            with self.subTest(name):
                self.assertIn("work 폴더 밖", self.send("승인", code=1, attachments=name))
        self.smtp.assert_not_called()

    def test_old_log_format_stops_before_sending(self):
        old = "시각,원래 수신처,실제 수신처,제목,결과\n"
        self.log.write_text(old, encoding="utf-8-sig")
        self.assertIn("열이 다릅니다", self.send("승인", code=1))
        self.smtp.assert_not_called()
        self.assertEqual(self.log.read_text(encoding="utf-8-sig"), old)


if __name__ == "__main__":
    unittest.main()
