# 6-5단계 구현 기록: 거래명세표 입고 명령 /receive (2026-12-08)

`prompt_log.md`를 열지 않고 작업해야 해서 따로 적은 기록이다. 나중에 `prompt_log.md`로 옮긴다.

## 프롬프트 요지

- 거래명세표 입고 명령 `/receive [파일]`을 `/read-quote`와 같은 방식(정답 차단, `raw` 보존, 한 건씩 승인)으로 만든다.
- 필요하면 `reconcile.py`, `update_bom.py`를 보완하고 테스트를 추가한다.
- `DESIGN.md`를 실제 동작에 맞게 고치고, 점검 후 커밋·push한다. 명령은 실행하지 않는다.
- 작업 중에도 `samples/`, `tests/`, `docs/SAMPLE_SCENARIO.md`, `docs/prompt_log.md`는 열지 않는다 (정답을 아는 상태에서 해석 규칙을 쓰지 않기 위해).

## AI가 한 작업

- `CLAUDE.md`, `DESIGN.md`, `read-quote.md`, `place-order.md`, `reconcile.py`, `update_bom.py`, `common.py`, `show_bom.py`, `dump_xlsx.py`를 읽고 `/receive` 명령을 작성했다.
- `update_bom.py receive`: 입고일이 발주일보다 빠르면 경고한다. BOM 발주일이 날짜가 아니면 비교하지 못했다고 알린다. 둘 다 막지는 않는다.
- `reconcile.py`: 명세표에 있지만 연결하지 못한 발주 품목의 사유를 바로잡았다.
- 새 테스트 6개를 `tests/test_receive.py`에 추가했다 (가상의 공급사·품목, 임시 폴더). 전체 61개 통과. 실행 전후 `data/BOM.xlsx`가 바뀌지 않았음을 확인했다.
- `DESIGN.md`의 트리, 7.2절 `/receive` 행과 설명을 고쳤다. 2절의 입고완료 조건("수량이 일치" → 수량과 단가 일치 + 승인)과 7.4절 승인 표도 실제 동작에 맞췄다.
- `/receive` 명령은 실행하지 않았다.

## 변경된 파일

| 파일 | 내용 |
|---|---|
| `.claude/commands/receive.md` | 새로 만듦 |
| `scripts/update_bom.py` | `receive`에 발주일 비교 경고 |
| `scripts/reconcile.py` | 연결하지 못한 품목의 사유 |
| `tests/test_receive.py` | 새로 만듦 |
| `docs/DESIGN.md` | 트리, 2절, 7.2절, 7.4절 |
| `CLAUDE.md` | 승인 표의 입고 반영에 `수정: (고칠 값)` 추가 |
| `docs/prompt_6-5_impl.md` | 이 기록 |

## 문제와 해결

모두 실행 중에 생긴 문제가 아니라 코드와 문서를 읽으며 찾아 미리 막은 것(예방)이다.

| 구분 | 문제 | 해결 |
|---|---|---|
| 예방 | 입고일이 발주일보다 빨라도 알려 주는 곳이 없음 | `receive`에 경고 추가 (`--dry-run` 미리보기에도 나옴) |
| 예방 | 명세표에 같은 품목이 두 줄이거나 BOM에 같은 번호가 여러 개면, 대조표에 "발주했지만 명세표에 없음"이라는 틀린 사유가 붙음 | "명세표에 있지만 연결하지 못함: (이유)"로 바꿈 |
| 예방 | 대조가 실패하면 이전 `.reconcile.json`이 남아 옛 결과로 입고할 수 있음 | 명령에서 `reconcile.py` 종료 코드가 1이면 `receive`를 실행하지 않게 함 |
| 예방 | BOM에 발주 수량·단가가 이미 있어 해석이 그 값에 끌릴 수 있음 | "BOM은 품목 연결에만 쓴다" 규칙을 명령에 넣음 |
| 예방 | 요청한 응답은 `입고 / 수정 / 취소`인데 `CLAUDE.md`와 `DESIGN.md` 7.4절에는 `수정`이 없음 | 두 표를 함께 고침 |
| 예방 | 기존 테스트를 읽지 않고 테스트를 추가해야 함 | 별도 파일로 작성하고, 전체 테스트 출력은 파일로 돌려 통과·실패 요약만 확인 |

**남은 한계 (고치지 않음, 사람이 정할 것)**

- 운송비처럼 품목이 아닌 금액이 공급가액이나 합계에 들어 있는 명세표는 검산에 실패해 대조할 수 없다.
- `수정`으로 원본 문서와 다른 값(예: 발주 수량)을 넣으면 일치로 처리된다. 미리보기와 메모에 남기게 했지만 막지는 않는다.

## 사람이 확인한 것

- 아직 없음. `/receive`는 실행하지 않았다.

## 프롬프트 원문

```text
6-5단계: 거래명세표 입고 명령 /receive를 만든다. CLAUDE.md, docs/DESIGN.md 7절, 기존 .claude/commands/read-quote.md(특히 0절 정답 차단, raw 보존, 한 건씩 승인 구조)와 scripts/reconcile.py, scripts/update_bom.py의 receive를 읽고 같은 방식으로 만들어. 이 작업 중에도 samples/, tests/, docs/SAMPLE_SCENARIO.md, docs/prompt_log.md는 열지 마. 정답을 아는 상태에서 해석 규칙을 쓰지 않기 위해서다.

1. .claude/commands/receive.md (/receive [파일])
   - 0절: read-quote.md와 같은 정답 차단 규칙
   - 대상: data/inbox/invoices/의 파일 중 work/extracted/<원본에서 확장자 뺀 이름>.json이 없는 것. 인자가 있으면 그 파일만 (JSON이 이미 있으면 다시 해석하지 않고 대조부터)
   - 문서 한 건씩:
     · 읽기: .xlsx는 dump_xlsx.py, .pdf는 Read, .txt는 직접
     · 해석: CLAUDE.md JSON 형식. 문서종류는 거래명세표, lead_time_days는 null, 날짜는 문서의 거래일·출고일 등 거래 날짜(여러 날짜가 있으면 근거를 메모에), 품목은 품목 연결 규칙으로 BOM 표기에 맞춤, 단가·금액은 문서에 적힌 그대로. 문서에 없는 값은 null과 경고
     · 저장: work/extracted/<이름>.json과 raw에 한 번만 (read-quote.md와 같은 방법)
     · 대조: reconcile.py <json> → update_bom.py receive <대조결과> --dry-run
     · 미리보기(답변에 직접): 문서 요약(공급사, 문서번호, 날짜), 대조표(품목별 명세표 수량·단가 vs 발주 수량·단가, 결과 일치/불일치와 사유), 금액 검증, 입고일, BOM 변화 예정(입고완료가 될 품목, 반영하지 않을 품목과 사유), 마지막 줄 "입고 / 수정: (고칠 값) / 취소"
     · 입고 → update_bom.py receive 실행 → 다음 문서 / 수정 → work/extracted/<이름>.json만 고치고(raw는 그대로) 대조부터 다시 / 취소 → BOM 그대로
   - 불일치 품목은 반영하지 않고 "발주" 상태로 남긴다. 어떻게 처리할지(공급사 문의 등)는 사람이 정하며, 메일을 보내거나 값을 맞추지 않는다. 입고일이 발주일보다 빠르면 경고한다.
   - evaluate.py는 실행하지 않는다. 끝나면 문서별 결과 표(입고완료 품목 수, 보류 품목과 사유)와 show_bom.py 현황.

2. 필요하면 reconcile.py나 update_bom.py를 보완하되, 보완한 부분에 테스트를 추가하고 전체 테스트를 돌려. 테스트 파일을 열어야 하면 새로 추가하는 테스트만 작성하고 기존 테스트 내용은 읽지 마.

3. DESIGN.md(7.2절 /receive 행, 트리)를 실제 동작에 맞게 갱신하고, prompt_log.md는 열지 말고 이번 구현 기록을 docs/prompt_6-5_impl.md에 따로 써 (형식: 프롬프트 요지, AI가 한 작업, 변경된 파일, 문제와 해결, 이 프롬프트 원문). 나중에 prompt_log.md로 옮긴다.

4. "@gmail.com" 점검 후 "feat: /receive 명령 (6-5)"로 커밋·push하고 만든 파일을 보고해. 명령은 실행하지 마.
```
