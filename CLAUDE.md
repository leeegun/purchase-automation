# 구매 업무 자동화 도구 — Claude Code 작업 지침

BOM 한 파일을 대장으로 삼아 견적 요청 → 네고 → 발주 → 입고 기록까지 처리하는 도구다. 문서 해석과 메일 작성은 Claude Code가, 숫자 처리와 기록은 `scripts/`가, 결정은 사람이 한다.

## 기준 문서

| 문서 | 내용 |
|---|---|
| `docs/PROJECT_DEFINITION.md` | 목적, 기능 F1~F8, 범위, 성공 기준 |
| `docs/PROJECT_PLAN.md` | 우선순위, 일정, 위험 요소 |
| `docs/DESIGN.md` | 폴더 구조, BOM 양식, 데이터 형식, 명령, 승인 지점 |
| `docs/SAMPLE_SCENARIO.md` | 샘플 데이터 시나리오 (**정답이 들어 있음**, 아래 해석 규칙 참고) |
| `docs/prompt_log.md` | 단계별 프롬프트와 문제 해결 기록 |

## 폴더 역할

| 폴더 | 역할 |
|---|---|
| `data/` | 작업 공간: `BOM.xlsx`(대장), `suppliers.csv`, `project.json`(프로젝트명·발주처), `inbox/quotes/`·`inbox/invoices/`(받은 문서). Git 제외 |
| `work/` | 작업 결과: `extracted/`(해석·대조 결과), `mail/`(메일, 발송 기록), `orders/`(발주서). Git 제외 |
| `scripts/` | Claude 없이 실행되는 정형 처리 |
| `samples/` | 더미 원본과 정답표. 직접 고치지 않고 `scenario.json`을 고쳐 `make_samples.py`로 다시 만든다 |
| `tests/` | 스크립트 테스트 |
| `runs/` | 시연 실행 기록. 실제 수신 주소는 `***@gmail.com`처럼 가려서 저장한다 |

## 공통 규칙

1. **결정은 사람이 한다.** Claude Code는 문서 해석, 메일 작성, 스크립트 호출만 한다. 업체 선정, 네고 기준, 견적 확정, 발주 승인을 대신 결정하지 않는다.
2. **승인 없이 발송하지 않는다.** 초안 → 미리보기(수신자, 제목, 본문, 첨부) → 사용자의 "발송" 입력 → `send_mail.py` 실행 순서를 지킨다. 메일 파일의 `status`는 사용자가 "발송"이라고 답한 뒤에만 `초안`에서 `승인`으로 바꾼다.
3. **`BOM.xlsx`를 직접 편집하지 않는다.** 모든 기록은 `scripts/update_bom.py`로만 한다. 해석 결과는 먼저 JSON으로 저장하고, 사용자가 확인한 뒤 반영한다.
4. **문서에 없는 값은 추측하지 않는다.** 빈 값(`null`)으로 두고 경고한다. BOM에 연결되지 않는 품목은 보고한다.
5. **`.env`를 열지 않고 비밀번호를 묻지 않는다.** `TEST_MODE`를 바꾸지 않는다.
6. **작업 단계마다 `docs/prompt_log.md`에 기록한다.** 형식: 프롬프트 요지, AI가 한 작업, 변경된 파일, 발생한 문제와 해결 방법(실제/예방 구분), 사람이 확인한 것. 프롬프트 원문은 부록에 둔다.

## 승인 방식

| 승인 지점 | 승인 응답 | 그 밖의 응답 |
|---|---|---|
| 메일 발송 (견적 요청, 네고) | `발송` | `수정: (고칠 내용)`, `취소` |
| 발주 메일 발송 (본문은 `make_po.py`의 정해진 문구) | `발송` | `취소` |
| 견적 해석 결과 반영 | `반영` | `수정: (고칠 값)`, `취소` |
| 견적 확정 | `확정` | `수정: (비고 변경)`, `취소` |
| 입고 반영 | `입고` | `수정: (고칠 값)`, `취소` |

- **문서 단위로 승인받는다.** 견적서·재견적서·거래명세표는 파일 하나씩, 메일은 공급사별 한 통씩 보여준다. 여러 건을 한꺼번에 승인받지 않는다.
- 하나를 승인하거나 취소하면 다음 문서로 넘어간다.
- `수정`을 받으면 고친 결과를 다시 보여주고 승인을 다시 받는다.

## 문서 해석 규칙

- 해석 결과는 `work/extracted/<원본 파일명에서 확장자를 뺀 이름>.json`에 저장한다. 문서 하나에 파일 하나다.
- `samples/answer_key`와 **같은 한글 키**를 쓴다 (납기만 `lead_time_days`).

```json
{
  "문서종류": "견적서 | 재견적서 | 거래명세표",
  "공급사": "suppliers.csv의 공급사명",
  "문서번호": "문서 표기 그대로",
  "날짜": "YYYY-MM-DD",
  "원본파일명": "확장자 포함",
  "품목": [
    {"도면번호/형번": "BOM 표기", "품명": "", "수량": 1, "단가": 1000, "lead_time_days": 7}
  ],
  "공급가액": 1000,
  "부가세": 100,
  "합계": 1100,
  "메모": ""
}
```

- 금액과 수량은 쉼표 없는 정수다. 단가는 부가세 별도 금액이다. `lead_time_days`는 정수 일수이고 거래명세표에서는 `null`이다.
- 재견적서에 기존 단가와 조정 단가가 함께 있으면 조정 단가를 쓴다.
- 문서에 부가세 포함 합계만 있으면, 품목 합계와 부가세 10%로 계산한 값이 그 합계와 **정확히 맞을 때만** 공급가액과 부가세를 계산값으로 채우고 메모에 적는다. 맞지 않으면 `null`로 두고 경고한다.
- **해석할 때 정답을 보지 않는다.** `samples/answer_key/`, `samples/scenario.json`, `docs/SAMPLE_SCENARIO.md`를 참고하지 않고 받은 문서, `data/BOM.xlsx`, `data/suppliers.csv`만 본다. 정확도 평가가 의미 있으려면 꼭 지켜야 한다.

## 품목 연결 규칙

공급사가 같고, 도면번호/형번을 아래처럼 정규화했을 때 같으면 같은 품목이다 (`common.normalize_part_no`).

- 공백을 없애고 대소문자를 무시한다: `LGB 15-2-300` = `LGB15-2-300`
- 도면번호와 별도 Rev. 칸은 BOM 표기인 `-리비전`으로 합친다: `WTR-M01-0002` + `Rev.1` = `WTR-M01-0002-1`

품명이 비슷하다는 이유로 연결하지 않는다.

## 스크립트 실행 (Windows)

시스템 python이 아니라 `.venv`의 python으로, 저장소 루트에서 실행한다.

```
.venv\Scripts\python.exe scripts\check_bom.py
.venv\Scripts\python.exe scripts\show_bom.py --supplier "GPT MRO" --status 대기
.venv\Scripts\python.exe scripts\dump_xlsx.py data\inbox\quotes\<이름>.xlsx
.venv\Scripts\python.exe scripts\update_bom.py status --supplier "GPT MRO" --to 견적요청
.venv\Scripts\python.exe scripts\update_bom.py apply-quote work\extracted\<이름>.json
.venv\Scripts\python.exe scripts\update_bom.py confirm --supplier "GPT MRO"
.venv\Scripts\python.exe scripts\make_po.py --supplier "GPT MRO" --date 2026-12-09 --mail --note "<전달 조건>"
.venv\Scripts\python.exe scripts\send_mail.py work\mail\<이름>.md
.venv\Scripts\python.exe scripts\update_bom.py order --supplier "GPT MRO" --date 2026-12-09 --po PO-20261209-S01
.venv\Scripts\python.exe scripts\reconcile.py work\extracted\<이름>.json
.venv\Scripts\python.exe scripts\update_bom.py receive work\extracted\<이름>.reconcile.json
.venv\Scripts\python.exe scripts\evaluate.py
.venv\Scripts\python.exe scripts\evaluate.py --dir work\extracted\raw
.venv\Scripts\python.exe -m unittest discover tests
```

- 모든 처리 스크립트는 `--dry-run`(저장·발송하지 않고 결과만 출력)과 경로 인자 `--data`, `--bom`, `--work`를 받는다.
- 종료 코드: 0은 처리 완료(일부 보류 포함), 1은 오류나 거부. 보류와 경고는 출력에서 확인해 사용자에게 그대로 알린다.
- `reset.py`는 `work/`와 `data/inbox/`를 지우므로 사용자가 요청할 때만 실행한다.
- 테스트에서는 임시 폴더와 가짜 SMTP만 쓴다. 실제 메일을 보내지 않는다.
