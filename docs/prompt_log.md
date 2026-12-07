# 프롬프트 기록

## 3-1단계: Gmail SMTP 메일 발송 검증 (2026-12-02)

### 프롬프트 요지

1. 가상환경 `.venv`를 만들고 openpyxl 설치, `requirements.txt` 작성
2. `.gitignore`, `.env.example`, `scripts/mail_test.py` 작성
   - 가짜 발주서 엑셀을 만들어 첨부하고 Gmail SMTP(587, STARTTLS)로 발송
   - `TEST_MODE=true`면 수신자를 `TEST_RECIPIENT`로 바꾸고 제목에 원래 수신처 표시
   - `--dry-run` 지원, 발송 결과를 CSV에 기록, 비밀번호는 어디에도 출력 금지
3. `.env`는 사용자가 직접 작성 (AI는 비밀번호를 묻지 않고 파일도 열지 않음)
4. ".env 작성 완료" 후 dry-run, "발송" 승인 후 실제 발송
5. 작업 내용을 이 문서에 기록

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | `.venv` 생성(Python 3.14.2), openpyxl 3.1.5 설치 | 완료 |
| 2 | 설정 파일과 `scripts/mail_test.py` 작성 | 완료 |
| 2 | 가짜 설정과 가짜 SMTP로 점검 (수신자 변경, 제목, 첨부, 로그, 인증 실패 시 비밀번호 비노출) | 통과 |
| 3 | `.env` 작성 방법 안내 후 대기 | 사용자가 작성 |
| 4 | `--dry-run` 실행 | 수신자, 제목, 본문, 첨부 확인 |
| 4 | 사용자 승인 후 실제 발송 1회 | 성공 (18:58:35, SMTP 서버 접수 기준) |

### 발생한 문제와 해결 방법

실행 중 발생한 오류는 없었고, 첫 발송에서 성공했다.
아래는 실제로 발생한 문제가 아니라, 예상되는 문제를 코드에서 미리 막은 것이다.

| 예상한 문제 | 대응 |
|---|---|
| `TEST_MODE` 오타나 누락으로 실제 거래처에 발송 | 정확히 `false`일 때만 테스트 모드 해제 |
| 예외 메시지에 비밀번호가 섞여 출력 | 예외 원문 대신 오류 종류와 응답 코드만 출력 |
| 메모장이 `.env`에 붙이는 BOM 때문에 첫 키를 못 읽음 | `utf-8-sig`로 읽기 |
| PC 이름이 한글이면 SMTP 접속 중 인코딩 오류 | `local_hostname="localhost"` 지정 |
| Excel에서 로그 CSV의 한글이 깨짐 | 새 로그 파일에 BOM 추가 |
| 로그 파일이 Excel에 열려 있어 기록 실패 | 발송 결과와 로그 기록 실패를 구분해 안내 |

### 참고

- `--dry-run`은 실제 발송이 아니므로 `sent_log.csv`에 기록하지 않는다.
- 로그의 "성공"은 Gmail SMTP 서버가 메일을 접수했다는 뜻이다. 받은편지함 도착과 첨부 파일 열림은 수신자가 직접 확인해야 한다.
- 이번 발송은 사용자가 메일 도착, 한글 표시, 첨부 파일을 직접 확인했고 이상이 없었다.

## 4-1단계: 저장소 초기화와 첫 push (2026-12-02)

### 프롬프트 요지

1. 이 저장소에만 적용되는 Git 사용자 정보 설정 (전역 설정은 유지)
2. `DESIGN.md` 1절 트리를 기준으로 Git에 올릴 폴더 생성, 빈 폴더에 `.gitkeep`, `.gitignore` 보완
3. `git init`(main) 후 `.env`와 `.venv`가 커밋 대상에 없는지 확인
4. 커밋할 파일 전체에서 Gmail 주소 문자열 검색, 발견되면 중단하고 보고 (`.env`는 열지 않음)
5. 첫 커밋 후 GitHub 원격 저장소에 push

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | 기획 문서 3개를 읽고 `git init`(main), 저장소 전용 사용자 정보 설정 | 완료, 전역 설정은 전후 동일 |
| 2 | 폴더 생성, 빈 폴더 7개에 `.gitkeep` 추가, `.gitignore`에 `data/` 추가 | 완료 |
| 3 | `git status`와 `git check-ignore`로 제외 대상 확인 | `.env`, `.venv/`, `work/` 제외됨 |
| 4 | 커밋할 파일 16개에서 Gmail 주소 문자열 검색 | 0건 |
| 5 | 첫 커밋 `1098f2d` | 완료 |
| 6 | `origin` 추가 후 main push | 성공 |

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 추가 | `.claude/commands/`, `samples/quotes/`, `samples/invoices/`, `samples/answer_key/`, `runs/`, `tests/`, `docs/images/`의 `.gitkeep` |
| 수정 | `.gitignore` |
| 내용 변경 없이 첫 커밋에 포함 | `.env.example`, `requirements.txt`, `scripts/mail_test.py`, `docs/`의 문서 5개 |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | `git add` 때 줄바꿈(LF → CRLF) 변환 경고 | Windows용 Git 설정에 따른 안내이며 커밋에 영향이 없어 그대로 둠 |
| 예방 | 저장소가 없으면 저장소 전용 Git 설정을 저장할 수 없음 | 3번의 `git init`을 1번보다 먼저 실행 |

### 사람이 확인한 것

- 작성 시점에는 없음. GitHub 웹 화면의 파일 목록과 비공개 설정은 사용자 확인이 필요하다.

## 4-2단계: 프롬프트 기록 정리 (2026-12-02)

### 프롬프트 요지

1. 문서 끝에 부록을 만들어 `prompt_3-1.md` 내용을 옮기고 원본 파일 삭제
2. 4단계 기록 추가 ("변경된 파일", "사람이 확인한 것" 칸 포함), 프롬프트 원문을 부록에 추가
3. 커밋 후 push

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | 부록을 만들어 3-1단계 원문을 옮기고 `prompt_3-1.md` 삭제 | 완료, 원문과 일치 확인 |
| 2 | 4-1, 4-2 기록과 4단계 프롬프트 원문 추가 | 완료 |
| 3 | 개인정보 재점검 후 "docs: 4단계 기록"으로 커밋, push | 이 기록이 포함된 커밋 |

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 수정 | `docs/prompt_log.md` |
| 삭제 | `docs/prompt_3-1.md` (부록으로 이동) |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | 4단계 프롬프트 원문에 검색어인 Gmail 도메인 문자열이 들어 있어, 같은 검색을 하면 이 문서가 검색됨 | 실제 주소가 아니므로 원문을 유지하고, 재점검은 `@` 앞에 아이디가 붙은 주소 형태로 검색 |

### 사람이 확인한 것

- 작성 시점에는 없음. 기록 내용은 사용자 확인이 필요하다.

## 5-3단계: 샘플 데이터 생성 (2026-12-02)

### 프롬프트 요지

1. reportlab 설치, `requirements.txt`에 추가
2. `SAMPLE_SCENARIO.md` 1~7절을 `samples/scenario.json` 하나에 담기
3. `scripts/make_samples.py`로 BOM, 공급사 목록, 문서 7개, 정답표 7개 생성 (까다로운 요소 포함, 실행할 때마다 같은 결과)
4. `scripts/reset.py`, `scripts/simulate_reply.py` 작성
5. 금액, PDF, 엑셀을 스스로 검증하고 `tests/test_samples.py`로 남기기
6. 커밋하지 않고 멈춰서 사용자 검토 대기

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | reportlab 설치, `requirements.txt`에 추가 | 완료 |
| 2 | `samples/scenario.json` 작성 | 15품목, 문서 7개, 입고 예상 결과 |
| 3 | `scripts/make_samples.py` 작성과 실행 | 파일 16개 생성, 두 번 실행한 결과가 같음 |
| 4 | `scripts/reset.py`, `scripts/simulate_reply.py` 작성 | 임시 사본에서 시험 |
| 5 | 금액 검산, PDF 4개 열어 보기, 엑셀 3개 값 확인, 테스트 작성 | 테스트 8개 통과, 한글 깨짐 없음 |
| 6 | 검토할 점을 보고하고 대기 | 커밋하지 않음 |

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 추가 | `samples/scenario.json`, `samples/BOM.xlsx`, `samples/suppliers.csv`, `samples/quotes/` 4개, `samples/invoices/` 3개, `samples/answer_key/` 7개 |
| 추가 | `scripts/make_samples.py`, `scripts/reset.py`, `scripts/simulate_reply.py`, `tests/test_samples.py` |
| 수정 | `requirements.txt` |
| 사용자가 작성·수정 | `docs/SAMPLE_SCENARIO.md`, `docs/DESIGN.md`, `docs/PROJECT_DEFINITION.md` |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | 원본인 `SAMPLE_SCENARIO.md`가 폴더에 없었음 | 내용을 지어내지 않고 멈춤. 사용자가 파일을 넣은 뒤 시작 |
| 실제 | 긴 셸 명령으로 스크립트를 만들다가 따옴표 해석 오류 | 파일 쓰기 도구로 다시 작성 |
| 실제 | 시나리오에 없는 값이 필요함 (등록번호, 주소, 발주처 이메일, 유효기간, 일부 품목코드) | 가상 값으로 채우고 검토 항목으로 보고 |
| 예방 | `reset.py`가 `work/`의 3-1 발송 기록도 지움 | 실제 폴더에서는 실행하지 않고 사용자에게 알림 |
| 예방 | 엑셀과 PDF에 저장 시각이 들어가 실행할 때마다 파일이 달라짐 | 시각을 문서 날짜 등으로 고정 |

### 사람이 확인한 것

- 이 단계에서는 없음. 생성된 문서는 5-4에서 검토했다.

## 5-4단계: 샘플 문서 검토 (2026-12-02)

### 프롬프트 요지

- 별도 프롬프트 없음. 사용자가 문서를 검토하고, 결과를 5-5 프롬프트로 전달했다.

### AI가 한 작업

- 없음. 사람이 검토하는 단계다.

### 변경된 파일

- 없음

### 발생한 문제와 해결 방법

| 구분 | 검토에서 나온 수정 사항 | 대응 |
|---|---|---|
| 실제 | 정답표의 납기가 `"2일"` 같은 문자열임 | 5-5에서 정수 일수로 변경 |
| 실제 | 6.1절의 I2 설명이 실제 생성물과 다름 (연도만이 아니라 날짜 전체가 상단에 있음) | 5-5에서 문서 설명을 수정 |
| 확인 요청 | 발주처 이메일이 `@example.com` 도메인인지 | 5-5에서 확인 |

### 사람이 확인한 것

- 사용자가 문서 7개(Q1, Q2, Q2R, Q3, I1, I2, I3)를 직접 열어 검토했다.

## 5-5단계: 검토 결과 반영과 커밋 (2026-12-02)

### 프롬프트 요지

1. 정답표의 납기를 품목별 정수 일수(`lead_time_days`)로 바꾸고 다시 생성, 테스트 통과
2. 발주처 이메일 도메인 확인
3. `SAMPLE_SCENARIO.md` 6.1절 I2 설명 수정
4. `reset.py`는 유지, 3-1 발송 기록은 백업하지 않음
5. 5-3~5-5 기록 추가
6. 개인정보 점검 후 커밋, push

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | `scenario.json`, `make_samples.py`, 정답표의 `납기`를 `lead_time_days`로 변경, 납기 테스트 추가 | 테스트 9개 통과. 문서 7개는 재생성 전과 완전히 같음 |
| 2 | 발주처 이메일 확인 | `purchase@sample-robotics.example.com`. 공급사와 같은 `example.com` 하위 도메인이라 바꾸지 않음 |
| 3 | 6.1절 I2 설명 수정, 7절의 납기 항목에 `lead_time_days` 표기 | 완료 |
| 4 | `reset.py` 유지 | 변경 없음, 발송 기록 백업 안 함 |
| 5 | 이 기록과 프롬프트 원문 추가 | 완료 |
| 6 | 커밋할 파일 전체에서 Gmail 주소 검색 후 커밋, push | 이 기록이 포함된 커밋 |

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 수정 | `samples/scenario.json`, `samples/answer_key/` 7개, `scripts/make_samples.py`, `tests/test_samples.py` |
| 수정 | `docs/SAMPLE_SCENARIO.md`, `docs/prompt_log.md` |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 예방 | 납기 형식을 바꾸면서 검토가 끝난 문서 내용까지 달라질 수 있음 | 재생성 전후 파일의 해시를 비교해 정답표와 `scenario.json`만 바뀐 것을 확인 |
| 예방 | 프롬프트 원문에 검색어 `@gmail.com`이 들어 있어 이 문서가 검색됨 | 4-2와 같이 `@` 앞에 아이디가 붙은 실제 주소인지 구분해 확인 |

### 사람이 확인한 것

- 문서 7개는 5-4에서 사용자가 직접 열어 검토했고, 이후 문서 내용은 바뀌지 않았다.
- 바뀐 정답표와 이 기록은 작성 시점에 사용자 확인 전이다.

## 6-1단계: 기반 구축 (2026-12-02)

### 프롬프트 요지

1. `CLAUDE.md` 작성: 공통 규칙, 승인 방식, 해석 결과 형식, 품목 연결 규칙
2. `scripts/common.py` 작성: 경로, BOM 읽기·쓰기, 상태 전이, 정규화, 해석 결과 검증
3. 정형 스크립트 6개 작성 (모두 `--dry-run` 지원, 변경 전후 표 출력)
4. 테스트: 정답표를 해석 결과로 써서 전체 흐름 검증, 정확도 평가, 가짜 SMTP 발송, 거부되어야 하는 경우
5. `DESIGN.md` 1절 트리 갱신
6. 멈추고 결과 보고, "커밋"이라고 하면 기록·점검 후 커밋, push

새 라이브러리와 명령 파일(`.claude/commands/`)은 추가하지 않는다.

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | `CLAUDE.md` 작성 | 완료 |
| 2 | `scripts/common.py` 작성 | 완료 |
| 3 | `check_bom.py`, `update_bom.py`, `make_po.py`, `reconcile.py`, `send_mail.py`, `evaluate.py` 작성 | 완료 |
| 4 | `tests/test_scripts.py` 작성 | 전체 36개 통과 (기존 9개, 새로 27개) |
| 4 | 임시 폴더에서 실제 명령으로 전체 흐름 실행 | 최종 공급가액 1,119,100원, 14품목 입고완료, 센서 브라켓만 단가 불일치로 보류 |
| 4 | 실제 Excel로 확인 | 발주서 1장이 한 페이지에 들어감. BOM이 열려 있으면 안내가 나오고 파일은 그대로임 |
| 5 | `DESIGN.md` 1절 트리 갱신 | 완료, `common.py` 줄 추가 |
| 6 | 결과 보고 후 대기, "커밋" 승인 뒤 기록과 개인정보 점검 | 이 기록이 포함된 커밋 |

실제 메일은 보내지 않았고 `.env`도 열지 않았다.

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 추가 | `CLAUDE.md`, `scripts/common.py`, `scripts/check_bom.py`, `scripts/update_bom.py`, `scripts/make_po.py`, `scripts/reconcile.py`, `scripts/send_mail.py`, `scripts/evaluate.py`, `tests/test_scripts.py` |
| 수정 | `docs/DESIGN.md` (사용자가 미리 고친 내용 포함), `docs/prompt_log.md` |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | 긴 셸 명령으로 테스트 파일을 만들다가 따옴표 해석 오류 (5-3과 같음) | 파일 쓰기 도구로 다시 작성 |
| 실제 | Q1 메일에는 부가세 포함 합계만 있는데 정답표에는 공급가액과 부가세가 있어, "문서에 없는 값은 빈 값" 규칙과 부딪힘 | 계산값이 문서의 합계와 정확히 맞을 때만 채우고 메모에 적는 규칙을 `CLAUDE.md`에 추가 |
| 실제 | 3-1의 `sent_log.csv`는 열 구성이 설계와 다름 | 열이 다르면 발송 전에 멈추고 안내. 첫 발송 전에 `reset.py` 실행 필요 |
| 실제 | `data/`에 발주처 정보가 없음 | 발주서의 발주처 정보는 `samples/scenario.json`에서 읽음 |
| 예방 | 해석할 때 정답을 보면 정확도 평가가 의미 없음 | 정답표, `scenario.json`, `SAMPLE_SCENARIO.md`를 참고하지 않는 규칙을 `CLAUDE.md`에 추가 |
| 예방 | `status` 명령으로 단가 확인이나 날짜 기록을 건너뜀 | 견적확정, 발주, 입고완료는 전용 명령으로만 변경 |
| 예방 | 1차 견적서를 다시 반영해 네고한 단가가 되돌아감 | 1차 견적서는 "견적요청" 상태에서만 반영 |
| 예방 | 저장하다 실패해 BOM이 깨짐 | 임시 파일에 저장한 뒤 바꿈 |
| 예방 | `.env` 같은 파일이 메일에 첨부됨 | `work/` 안의 파일만 첨부 허용 |
| 예방 | 같은 메일을 두 번 발송함 | 발송 직후 status를 "발송"으로 바꾸고, "승인"이 아니면 거부 |

### 사람이 확인한 것

- 사용자가 결과 보고를 받은 뒤 "커밋"으로 승인했다.

## 6-2단계: /check-bom, /request-quote 명령 (작성 2026-12-02, 실행 2026-12-06~07)

### 프롬프트 요지

1. 명령 파일 2개 작성: `/check-bom`(BOM 문제 확인과 현황 보고, 읽기 전용), `/request-quote`(공급사별 견적 요청 메일을 한 통씩 승인받아 발송하고 BOM에 기록)
2. BOM 현황을 표로 보여주는 `scripts/show_bom.py` 추가와 테스트 보완
3. 실제 데이터로 `/check-bom`, `/request-quote` 실행
4. 실행 도중 `request-quote.md`의 맺음말에 "문의 사항이 있으시면 회신 주십시오." 문장 추가
5. 6-2 기록 후 "@gmail.com" 점검, 커밋, push

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | `.claude/commands/check-bom.md`, `.claude/commands/request-quote.md` 작성 | 완료 |
| 2 | `scripts/show_bom.py` 작성 (읽기 전용, `--supplier`·`--status` 필터, 공급사·상태별 품목 수) | 완료 |
| 2 | `tests/test_scripts.py`에 `show_bom.py` 테스트 6개 추가 | 전체 42개 통과 (기존 36개, 새로 6개) |
| 2 | `CLAUDE.md` 스크립트 실행 예에 `show_bom.py` 추가, `DESIGN.md` 1절 트리 갱신 | 완료 |
| 3 | `/check-bom` 실행 | 15품목, 문제 없음 |
| 3 | `/request-quote` 실행: 공급사별로 메일 작성 → `--dry-run` 미리보기 → "발송" 승인 → 발송 → BOM 기록 | 메일 3통 발송 (테스트 모드), BOM 15품목 "견적요청" |
| 4 | `request-quote.md` 맺음말 규칙에 문의 안내 문장 추가 (도면 언급 금지 규칙은 유지) | 완료 |
| 5 | 이 기록 추가, 개인정보 점검 후 커밋, push | 이 기록이 포함된 커밋 |

`/request-quote` 공급사별 결과:

| 공급사 | 품목 수 | 결과 | 맺음말 문의 안내 문장 |
|---|---:|---|---|
| GPT MRO | 5 | 발송 | 없음 (규칙 변경 전 발송) |
| 클로드정밀 | 5 | 발송 | 승인 단계에서 "수정:"으로 추가한 뒤 발송 |
| 구글레이저 | 5 | 발송 | 바뀐 규칙에 따라 처음 작성할 때 넣음 |

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 추가 | `.claude/commands/check-bom.md`, `.claude/commands/request-quote.md`, `scripts/show_bom.py` |
| 수정 | `tests/test_scripts.py`, `CLAUDE.md`, `docs/DESIGN.md`, `docs/prompt_log.md` |
| 실행 결과 (Git 제외, 커밋 안 됨) | `work/mail/`의 견적 요청 메일 3개와 발송 기록, `data/BOM.xlsx` |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | `/request-quote` 실행 도중 `request-quote.md`에 맺음말 문장을 추가했지만, 명령 내용은 실행을 시작할 때 읽히므로 진행 중인 실행에 자동으로 반영되지 않음. GPT MRO 메일은 이미 문장 없이 발송된 뒤였고, 클로드정밀 메일은 문장 없는 초안으로 승인을 기다리는 중이었음 | 클로드정밀 메일은 승인 단계에서 "수정:"으로 문장을 넣고 다시 미리보기한 뒤 발송. 구글레이저 메일은 처음 작성할 때부터 문장을 넣음. 같은 메일을 다시 보내지 않는 설계에 따라 GPT MRO 메일은 재발송하지 않음 |
| 실제 | 구글레이저 메일은 12월 6일에 작성하고(회신 기한 12월 9일, 3영업일) 12월 7일에 발송해, 발송일 기준으로는 회신 기한까지 2영업일만 남음 | 사용자가 미리보기에서 승인한 내용 그대로 발송하고 결과 보고에서 알림 |
| 예방 | 견적 요청 메일에 도면 첨부나 목표 단가처럼 사실이 아닌 내용이 들어감 | 첨부가 없으므로 도면·사양서 언급 금지, BOM과 공급사 목록에 없는 내용 금지 규칙을 명령에 둠 |
| 예방 | 메일 품목이 BOM과 다름 | 저장 후 품목 수, 도면번호/형번, 수량, 단위를 "대기" 품목 표와 다시 비교 |
| 예방 | 발송은 됐는데 BOM 기록이 실패해 재발송 | 발송 전에 `update_bom.py status --dry-run`으로 기록 가능 여부 확인, 발송 후 기록이 실패하면 재발송 없이 기록만 다시 실행 |
| 예방 | 회신 기한을 직접 세다가 틀림 | 스크립트로 주말을 뺀 3영업일 계산, 공휴일은 사용자 확인 안내 |

### 사람이 확인한 것

- 메일 3통을 한 통씩 미리보기로 확인하고 "발송"으로 승인했다. 클로드정밀 메일은 "수정:"으로 문장을 넣게 한 뒤 승인했다.
- 테스트 수신 Gmail 받은편지함에서 메일 3통의 도착, 제목 형식(`[TEST → 원래 수신처] [견적 요청] ...`), 본문 내용을 확인했다.

## 6-3-1단계: /read-quote, /negotiate 명령 (2026-12-07)

### 프롬프트 요지

1. `scripts/dump_xlsx.py` (읽기 전용): 엑셀의 모든 시트에서 값이 있는 셀을 "셀주소: 값"으로, 병합 범위와 함께 출력. 해석하지 않음. 테스트 추가
2. `scripts/evaluate.py`에 `--dir` 옵션 추가 (기본 `work/extracted`, 최초 해석 `raw` 폴더 채점용). 테스트 추가
3. `/read-quote [파일]`: 처리 안 된 견적서를 한 건씩 해석 → `work/extracted/`와 `raw/`(최초 해석, 이후 수정 금지)에 저장 → `apply-quote --dry-run` 검증 → 미리보기 → "반영 / 수정 / 취소". 정답 파일을 읽지 않는 규칙을 명령에 다시 적음. `evaluate.py`는 실행하지 않음
4. `/negotiate <공급사> <네고 기준>`: 모든 품목이 "견적수신"일 때만, 최신 견적 해석 결과의 단가로 요청 단가를 Python으로 계산해 네고 메일 작성 → 승인·발송 → "네고중". 데이터에 없는 근거는 쓰지 않음
5. `request-quote.md`, `negotiate.md` 공통: 작성일과 발송 날짜가 다르면 회신 기한을 다시 계산해 다시 미리보기
6. `docs/prompt_6-2_impl.md`를 부록의 6-2 원문 자리로 옮기고 삭제
7. 테스트, `DESIGN.md` 트리 갱신, 이 기록, "@gmail.com" 점검 후 커밋·push. 명령은 실행하지 않음

### AI가 한 작업

| 순서 | 작업 | 결과 |
|---|---|---|
| 1 | `scripts/dump_xlsx.py` 작성: 시트별 범위·숨김 여부, 병합 범위, 값이 있는 셀. 수식 셀은 저장된 계산값과 수식을 함께, 날짜는 `YYYY-MM-DD`, 셀 안 줄바꿈은 `\n`으로 표시 | 테스트 3개 추가. 샘플 엑셀 2개에서 오류 없이 실행 (출력 내용은 보지 않고 줄 수만 확인) |
| 2 | `evaluate.py`에 `--dir` 추가, 채점한 폴더를 출력, 폴더가 없으면 오류 | 테스트 2개 추가 |
| 3 | `.claude/commands/read-quote.md` 작성 | 완료 |
| 4 | `.claude/commands/negotiate.md` 작성. 최신 견적 찾기와 요청 단가 계산 명령을 임시 폴더의 가짜 JSON으로 시험 | 반올림 확인 (8.5 → 9, 52,702.55 → 52,703) |
| 5 | `request-quote.md` 4절에 날짜 확인 단계 추가, `negotiate.md`에도 같은 단계 | 완료 |
| 6 | 6-2 구현 프롬프트 원문을 부록으로 옮기고 `docs/prompt_6-2_impl.md` 삭제 | 원문과 일치 확인. 같은 파일의 수정 프롬프트 원문은 부록에 이미 있어 다시 넣지 않음 |
| 7 | 전체 테스트, `DESIGN.md` 1절 트리와 `CLAUDE.md` 실행 예 갱신, 이 기록 추가, 개인정보 점검 후 커밋·push | 전체 47개 통과 (기존 42개, 새로 5개). 이 기록이 포함된 커밋 |

명령은 실행하지 않았고, BOM과 `work/`는 바꾸지 않았다.

### 변경된 파일

| 구분 | 파일 |
|---|---|
| 추가 | `.claude/commands/read-quote.md`, `.claude/commands/negotiate.md`, `scripts/dump_xlsx.py` |
| 수정 | `.claude/commands/request-quote.md`, `scripts/evaluate.py`, `tests/test_scripts.py`, `CLAUDE.md`, `docs/DESIGN.md`, `docs/prompt_log.md` |
| 삭제 | `docs/prompt_6-2_impl.md` (부록으로 이동) |

### 발생한 문제와 해결 방법

| 구분 | 문제 | 대응 |
|---|---|---|
| 실제 | 이 작업 중 기존 테스트 파일을 읽어서, 이 대화에 정답 수치(최종 단가 등)가 들어옴. 같은 대화에서 `/read-quote`를 실행하면 정확도 평가가 오염됨 | `/read-quote`는 새 대화에서 실행하도록 사용자에게 안내. 명령에도 "정답이 담긴 파일을 이 대화에서 이미 봤으면 해석하지 말고 새 대화를 안내" 규칙을 넣음 |
| 실제 | 셸 heredoc 안의 Python 문자열에서 `\n`, `\r`이 실제 줄바꿈·캐리지리턴으로 바뀌어 테스트 코드와 `CLAUDE.md`의 경로 한 줄이 깨짐 | 파일 편집 도구로 고치고, 캐리지리턴이 남지 않았는지 확인 |
| 예방 | 정답이 `samples/answer_key/`, `scenario.json`, `SAMPLE_SCENARIO.md` 외에도 `tests/`, `docs/prompt_log.md`, `make_samples.py`, `samples/`의 원본 문서에 들어 있음 | `/read-quote`의 읽기 금지 목록에 모두 넣고, 해석에 쓰는 정보를 받은 문서·BOM·`suppliers.csv`로 한정 |
| 예방 | 최초 해석(`raw`)이 다시 실행이나 수정으로 덮어써짐 | 쓰기 전용 생성 모드(`xb`)로 복사해 이미 있으면 오류. JSON을 읽을 수 있는지 먼저 확인 |
| 예방 | Python `round()`는 0.5를 짝수 쪽으로 반올림함 (8.5 → 8) | `Decimal`의 `ROUND_HALF_UP`으로 원 미만 반올림, 규칙을 미리보기에 밝힘 |
| 예방 | BOM에 반영되지 않은 견적 JSON으로 네고 단가를 계산함 | 해석 결과의 품목·단가가 BOM과 모두 같을 때만 메일 작성 |
| 예방 | 공급사명에 공백이 있어 `/negotiate` 인자를 나누기 어려움 (`GPT MRO`) | 따옴표, 또는 `suppliers.csv`의 공급사명·코드 중 맨 앞과 일치하는 가장 긴 것을 공급사로 봄 |
| 예방 | 6-2처럼 작성일과 발송일이 달라 회신 기한이 짧아짐 | 발송 직전에 날짜를 확인해 다르면 회신 기한을 다시 계산하고 다시 승인받음 |
| 예방 | `openpyxl`의 읽기 전용 모드는 병합 범위를 알려 주지 않음 | 일반 모드로 열고 저장하지 않음. 테스트에서 파일이 바뀌지 않는지 확인 |

### 사람이 확인한 것

- 작성 시점에는 없음. 명령 파일 내용은 사용자 검토가 필요하고, 실제 실행은 6-3 이후 단계에서 한다.

## 부록: 프롬프트 원문

### 3-1단계 프롬프트 원문 (2026-12-02)

```
이 폴더는 인공지능특론 기말과제 "구매 업무 자동화 도구" 프로젝트야. 지금은 3-1단계로, Gmail SMTP 메일 발송이 되는지만 검증한다. 아래 순서대로 진행하고, 각 순서가 끝날 때마다 무엇을 했는지 짧게 알려줘.

1. Python 가상환경 .venv를 만들고 openpyxl을 설치해. requirements.txt에 openpyxl을 적어.

2. 아래 파일을 만들어.
   - .gitignore: .env, .venv/, __pycache__/, work/ 제외
   - .env.example: GMAIL_ADDRESS, GMAIL_APP_PASSWORD, TEST_MODE=true, TEST_RECIPIENT 네 개 키와 각 키의 설명 주석
   - scripts/mail_test.py
     · .env는 추가 라이브러리 없이 직접 파싱해서 읽음
     · openpyxl로 가짜 발주서 work/test/PO-TEST.xlsx 생성 (품목 2줄 정도)
     · 원래 수신처는 가상 주소 sales@machining.example.com
     · TEST_MODE=true면 실제 수신자를 TEST_RECIPIENT로 바꾸고 제목 앞에 "[TEST → 원래 수신 주소]"를 붙임
     · 제목 "[구매자동화] 메일 발송 테스트", 한글 본문, 엑셀 첨부
     · smtp.gmail.com, 포트 587, STARTTLS로 발송
     · --dry-run 옵션을 주면 발송하지 않고 수신자, 제목, 본문, 첨부 파일명만 출력
     · 발송 결과를 work/mail/sent_log.csv에 한 줄 추가 (시각, 원래 수신처, 실제 수신처, 제목, 결과)
     · 비밀번호는 어떤 경우에도 화면, 로그, 오류 메시지에 출력하지 않음

3. 여기까지 끝나면 멈추고, 내가 .env를 직접 만들도록 안내해. 비밀번호를 채팅으로 묻지 말고, 너도 .env 파일을 열어보지 마.

4. 내가 ".env 작성 완료"라고 하면 먼저 --dry-run으로 실행해 결과를 보여줘. 내가 "발송"이라고 승인하면 그때 실제로 발송해.

5. 마지막으로 docs/prompt_log.md를 만들어서 이번 단계의 프롬프트 요지, 네가 한 작업, 발생한 문제와 해결 방법을 기록해.
```

### 4단계 프롬프트 원문 (2026-12-02)

```
4단계: 저장소 초기화. docs/ 폴더에 PROJECT_DEFINITION.md, PROJECT_PLAN.md, DESIGN.md, prompt_3-1.md를 넣어 두었어. 먼저 세 기획 문서를 읽고, DESIGN.md 1절 트리를 기준으로 진행해. 각 순서가 끝날 때마다 짧게 알려줘.

1. 이 저장소에만 적용되는 Git 사용자 정보를 설정해 (전역 설정은 바꾸지 마).
   - user.name: <leeegun>
   - user.email: <39580462+leeegun@users.noreply.github.com>

2. 폴더 구조
   - DESIGN.md 1절 트리에 있는 폴더 중 Git에 올라갈 폴더(.claude/commands, scripts, samples와 그 하위 폴더, runs, tests, docs/images)를 만들고, 빈 폴더에는 .gitkeep을 넣어.
   - data/와 work/는 Git 제외 대상이니 만들지 않아도 돼.
   - 아직 만들 단계가 아닌 파일(README.md, CLAUDE.md, 명령 파일, 새 스크립트)은 만들지 마. 기존 scripts/mail_test.py는 그대로 둬.
   - .gitignore를 .env, .venv/, __pycache__/, data/, work/ 가 제외되도록 보완해.

3. git init (기본 브랜치 main) 후 git status를 보여주고, .env와 .venv가 목록에 없는지 확인해.

4. 커밋 전 개인정보 점검: 커밋할 파일 전체에서 "@gmail.com" 문자열을 검색해. 발견되면 커밋하지 말고 멈춰서 어느 파일인지 보고해. .env 파일은 열지 마.

5. 첫 커밋: "chore: 프로젝트 초기 구조와 기획 문서"

6. 원격 저장소 <https://github.com/leeegun/purchase-automation>을 origin으로 추가하고 main을 push해. 처음 push할 때 브라우저 로그인 창이 뜨면 내가 처리할게.

7. docs/prompt_log.md를 정리해.
   - 문서 끝에 "## 부록: 프롬프트 원문" 절을 만들고, docs/prompt_3-1.md의 내용을 옮긴 뒤 prompt_3-1.md 파일은 삭제해.
   - 이번 4단계 기록을 추가해. 형식은 기존 3-1 기록과 같게 하되 "변경된 파일"과 "사람이 확인한 것" 칸을 추가하고, 작업 번호는 4-1, 4-2처럼 나눠.
   - 이번 프롬프트 원문도 부록에 추가해.
   - 변경 사항을 커밋("docs: 4단계 기록")하고 push해.
```

### 5-3단계 프롬프트 원문 (2026-12-02)

```
5-3단계: 샘플 데이터 생성. docs/SAMPLE_SCENARIO.md가 원본이고, docs/DESIGN.md의 2절(BOM 양식)과 3절(데이터 형식)을 따른다. 두 문서를 먼저 읽고 진행해. 각 순서가 끝날 때마다 짧게 알려줘.

1. 의존성: PDF 생성에 reportlab을 .venv에 설치하고 requirements.txt에 추가해. 다른 라이브러리가 꼭 필요하면 먼저 이유를 말하고 물어봐.

2. samples/scenario.json: SAMPLE_SCENARIO.md 1~7절의 내용(발주처, 공급사, BOM 15품목, 견적·재견적 단가, 납기, 거래명세표, 문서 7개의 문서번호·날짜·파일명, 정답표 내용)을 모두 담아. 이후 모든 샘플은 이 파일 하나에서 만든다.

3. scripts/make_samples.py: scenario.json으로 아래를 생성해.
   - samples/BOM.xlsx: DESIGN.md 2절의 14개 열 순서 그대로, 상태는 모두 "대기", 단가·발주일·입고일은 빈칸
   - samples/suppliers.csv: 코드, 공급사, 구분, 담당자, 이메일
   - samples/quotes/ 에 Q1, Q2, Q2R, Q3 / samples/invoices/ 에 I1, I2, I3
   - samples/answer_key/ 에 Q1~I3 정답표 JSON 7개 (도면번호/형번은 BOM 표기 기준)
   - SAMPLE_SCENARIO.md 6.1절의 "까다로운 요소"를 문서마다 빠짐없이 넣어
   - 엑셀 금액은 수식이 아니라 값으로 저장
   - PDF 한글 글꼴은 C:\Windows\Fonts\malgun.ttf. 글꼴이 없으면 명확한 오류를 내
   - 실행할 때마다 같은 결과가 나오게 해 (오늘 날짜 같은 변하는 값 사용 금지)

4. scripts/reset.py: samples의 BOM.xlsx와 suppliers.csv를 data/로 복사하고, data/inbox/quotes, data/inbox/invoices를 비우고, work/를 비워. 실행 전에 무엇을 지우는지 출력해.
   scripts/simulate_reply.py: 인자 quotes / requote / invoices에 따라 SAMPLE_SCENARIO.md 6.2절대로 문서를 data/inbox로 복사해.

5. 검증 (스스로 확인하고 결과를 표로 보여줘)
   - 정답표의 공급가액이 수량×단가 합과 같고, 부가세가 공급가액의 10%인지
   - 공급사별 합계가 SAMPLE_SCENARIO.md 4·5절 표와 같은지: GPT MRO 445,000 / 클로드정밀 1차 489,000, 재견적 440,100 / 구글레이저 견적 234,000, 거래명세표 237,000
   - 생성된 PDF 3개를 직접 열어서(Read) 한글이 깨지지 않았는지, 6.1절의 까다로운 요소가 실제로 들어갔는지
   - 엑셀 3개는 openpyxl로 읽어서 값이 들어 있는지
   - tests/test_samples.py로 위 숫자 검증을 테스트로 남겨

6. 여기서 멈춰. 내가 문서를 직접 열어 보고 "검토 완료" 또는 수정 사항을 말할 거야. 아직 커밋하지 마.
```

5-4단계는 사람이 검토하는 단계라 별도 프롬프트가 없다.

### 5-5단계 프롬프트 원문 (2026-12-02)

```
검토 결과를 반영해줘.
1. 정답표의 납기를 품목별 정수 일수(lead_time_days)로 바꿔. Q1은 에어실린더 7, 나머지 4품목 2. Q2·Q2R은 14, Q3는 7. 거래명세표는 null 유지. scenario.json과 make_samples.py도 함께 고치고 다시 생성한 뒤 테스트를 통과시켜.
2. 발주처 이메일이 @example.com 도메인인지 확인하고, 아니면 바꿔.
3. docs/SAMPLE_SCENARIO.md 6.1절 I2 설명을 실제 생성물에 맞게 고쳐: "상단에 작성일 전체, 품목 행에는 월·일 칸".
4. reset.py는 그대로 두고, 3-1 발송 기록은 백업하지 마 (본인 메일 주소가 들어 있음).
5. prompt_log.md에 5-3~5-5 기록을 추가해 (형식은 기존과 같게, 프롬프트 원문은 부록). "사람이 확인한 것"에는 내가 문서 7개를 직접 열어 검토했다고 적어.
6. 커밋 전에 커밋할 파일 전체에서 "@gmail.com"을 검색해서 실제 주소가 없는지 확인한 뒤, "feat: 샘플 데이터 생성 (시나리오, 문서 7종, 정답표)"로 커밋하고 push해.
```

### 6-1단계 프롬프트 원문 (2026-12-02)

```
6-1단계: 기반 구축 (LLM 없이 동작하는 부분). docs/DESIGN.md(특히 2·3·5·7절)와 docs/SAMPLE_SCENARIO.md를 먼저 읽고 그 설계를 따라. 명령 파일(.claude/commands/)은 아직 만들지 마 (6-2부터). 새 라이브러리는 추가하지 말고 openpyxl, reportlab, 표준 라이브러리만 써. 각 순서가 끝날 때마다 짧게 알려줘.

1. CLAUDE.md (저장소 루트)
   - 프로젝트 한 줄 소개, 기준 문서 목록(docs/의 5개 문서), 폴더 역할 요약
   - DESIGN.md 7.1절 공통 규칙 전부: 결정은 사람이 함 / 승인 없이 발송 금지 / BOM.xlsx 직접 편집 금지, 기록은 scripts로만 / 문서에 없는 값은 추측하지 말고 빈 값과 경고 / .env 열지 않음, TEST_MODE 변경 금지 / prompt_log 형식
   - 7.4절 승인 방식: 문서 단위, 응답 단어(발송·반영·확정·입고·수정·취소)
   - 해석 결과 JSON은 samples/answer_key와 같은 한글 키를 쓴다는 규칙
   - 품목 연결 규칙: 공급사가 같고, 도면번호/형번을 정규화(공백 제거, 대소문자 무시, 도면번호와 별도 Rev. 칸은 BOM 표기 "-리비전"으로 합침)했을 때 같으면 같은 품목
   - Windows에서 스크립트는 .venv의 python으로 실행

2. scripts/common.py: 경로 기본값, BOM 읽기·쓰기(14개 열 순서 유지, Excel에서 열려 있어 저장 실패하면 "BOM.xlsx를 닫아 주세요" 안내), 상태 값과 허용 전이(DESIGN 2절), 도면번호/형번 정규화, 해석 결과 JSON 검증(필수 키, 공급가액=Σ수량×단가, 부가세=공급가액 10%, 합계=공급가액+부가세), suppliers.csv 읽기.
   모든 스크립트는 --bom, --data 같은 경로 인자를 받아서 테스트에서 임시 폴더를 쓸 수 있게 해.

3. 정형 스크립트 (모두 --dry-run 지원, 변경 전후를 표로 출력)
   - check_bom.py: 필수 열(NO, 품명, 도면번호/형번, 수량, 단위, 공급사) 누락, 수량이 양의 정수인지, 공급사가 suppliers.csv에 있는지, 같은 공급사 안의 도면번호/형번 중복, 상태 값이 올바른지
   - update_bom.py 하위 명령
     · status --supplier --to : 허용된 상태 전이만
     · apply-quote <해석JSON> : 검증 → 품목 연결 → 단가 기록(재견적이면 덮어씀) → 상태 견적수신. 연결 안 되는 품목, BOM과 수량이 다른 품목은 경고하고 반영하지 않음
     · confirm --supplier : 모든 품목에 단가가 있을 때만 견적확정
     · order --supplier --date --po : 발주일 기록, 상태 발주
     · receive <대조결과JSON> : 대조에서 "일치"인 품목만 입고일(=거래명세표 날짜) 기록, 상태 입고완료
   - make_po.py --supplier --date : work/orders/PO-날짜-공급사코드.xlsx 한 장짜리 발주서(발주번호, 발주일, 발주처, 공급사, 품목 표, 공급가액·부가세·합계, 납기는 최신 견적서의 납기 일수). 금액은 값으로 저장, 인쇄는 한 페이지 너비에 맞춤
   - reconcile.py <거래명세표 해석JSON> : 같은 공급사의 "발주" 상태 품목과 품목·수량·단가 대조. 결과를 work/extracted/<원본>.reconcile.json으로 저장하고 품목별 일치/불일치(사유)를 표로 출력. 발주했는데 명세표에 없는 품목, 발주에 없는 품목도 보고
   - send_mail.py <메일.md> : 3-1의 mail_test.py를 일반화. 메일 파일 머리말(--- 사이의 "키: 값": to, subject, attachments, status)을 읽어 status가 "승인"일 때만 발송, 발송 후 "발송"으로 바꾸고 sent_log.csv에 기록. TEST_MODE와 비밀번호 비노출 규칙은 mail_test.py와 같게. mail_test.py는 그대로 둬
   - evaluate.py : work/extracted/의 해석 결과를 samples/answer_key와 원본파일명으로 짝지어 비교. 채점 항목은 문서번호, 날짜, 공급가액, 부가세, 합계, 품목별 도면번호/형번·수량·단가·lead_time_days (품명과 메모는 채점 제외). 문서별·전체 정확도를 표로 출력하고 틀린 항목을 나열

4. 테스트 (기존 test_samples.py와 같은 방식, 실제 메일은 절대 보내지 않음)
   - samples를 임시 폴더로 복사하고, 정답표 JSON을 "완벽한 해석 결과"로 써서 전체 흐름을 검증:
     Q1·Q2·Q3 반영 → Q2R 재견적 반영(단가 덮어쓰기) → 3개 공급사 확정 → 발주(발주서 3장) → I1·I2·I3 대조·입고
   - 기대 결과: 최종 단가 합계가 SAMPLE_SCENARIO.md 4절과 같음, I3 센서 브라켓만 단가 불일치로 보류(상태 "발주"), 나머지 14품목 입고완료, 입고일이 각 거래명세표 날짜
   - evaluate.py: 정답표 그대로면 100%, 값을 일부러 틀리게 바꾼 사본은 100% 미만이고 틀린 항목을 정확히 지목
   - send_mail.py: 가짜 SMTP로 "승인" 아닌 메일은 발송 거부, 승인된 메일은 발송 후 상태가 "발송"으로 바뀌는지, 비밀번호가 출력되지 않는지
   - 허용되지 않는 상태 전이, 단가 없는 품목의 확정이 거부되는지

5. docs/DESIGN.md 1절 트리에서 이번에 만든 파일의 🔜를 ✅로 바꿔.

6. 여기서 멈추고 결과를 보고해: 만든 파일 목록, 테스트 결과, 전체 흐름 검증 결과 표(공급사별 최종 합계, 입고완료 수, 보류 품목). 내가 "커밋"이라고 하면 prompt_log.md에 6-1 기록(형식은 기존과 같게, 원문은 부록)을 추가하고, "@gmail.com" 점검 후 "feat: 정형 스크립트와 CLAUDE.md (6-1)"로 커밋·push해. 이때 docs/DESIGN.md의 기존 변경도 함께 커밋돼도 돼.
```

### 6-2단계 구현 프롬프트 원문 (2026-12-02)

```
6-2단계: 명령 파일 2개를 만든다. CLAUDE.md와 docs/DESIGN.md 7절을 따르고, Claude Code 사용자 정의 명령 형식(.claude/commands/<이름>.md, 머리말에 description과 argument-hint, 인자는 $ARGUMENTS)으로 작성해.

1. scripts/show_bom.py (읽기 전용): BOM을 표로 출력. --supplier, --status 필터. 명령들이 BOM 현황을 보여줄 때 이걸 쓴다. DESIGN.md 1절 트리에도 추가해.

2. .claude/commands/check-bom.md (/check-bom)
   - check_bom.py 실행 → 문제 목록과 show_bom.py 현황을 보여줌. BOM은 바꾸지 않음.

3. .claude/commands/request-quote.md (/request-quote [공급사])
   - 대상: 상태 "대기" 품목. 인자가 없으면 전체 공급사, 있으면 그 공급사만.
   - 먼저 check_bom.py를 돌려 문제가 있으면 멈추고 보고.
   - 공급사별로 견적 요청 메일을 한 통씩 작성해 work/mail/<날짜시각>_quote-request_<공급사코드>.md에 status: 초안으로 저장.
     · 받는 사람: suppliers.csv의 이메일 / 보내는 사람 서명: samples/scenario.json의 발주처 정보
     · 내용: 프로젝트명, 품목(번호 목록으로. 표는 메일 앱에서 정렬이 깨지므로 쓰지 않음) — 품명, 도면번호/형번, 수량·단위, 재질·후처리(있을 때), 제조사(구매품)
     · 회신 요청 사항: 부가세 별도 단가, 품목별 납기, 견적 유효기간, 회신 기한(작성일로부터 3영업일)
     · 공손하고 간결한 업무 메일. 사실이 아닌 내용(예: 첨부하지 않은 도면을 첨부했다는 말)을 쓰지 않음
   - 승인은 메일 한 통씩: send_mail.py --dry-run 결과와 본문 전체를 보여주고 "발송 / 수정: … / 취소" 중 하나를 받음.
     · 발송 → 머리말 status를 승인으로 바꾸고 send_mail.py 실행 → 성공하면 update_bom.py status --supplier <공급사> --to 견적요청 → 다음 공급사
     · 수정 → 고친 메일을 다시 보여주고 다시 승인받음
     · 취소 → 발송하지 않고 BOM도 바꾸지 않음 → 다음 공급사
     · 발송이 실패하면 BOM을 바꾸지 말고 멈춰서 보고
   - 끝나면 공급사별 결과(발송/취소/실패)와 show_bom.py 현황을 보여줌.

4. tests에 show_bom.py 테스트를 추가하고 전체 테스트를 돌려.

5. 여기서 멈추고 만든 파일을 보고해. 아직 명령을 실행하거나 커밋하지 마.
```

### 6-2단계 실행 중 입력 원문 (2026-12-06~07)

```
/check-bom
```

```
/request-quote
```

GPT MRO 메일 미리보기에 대한 응답:

```
발송
```

클로드정밀 메일 미리보기 중 명령 파일 수정 요청:

```
request-quote.md의 "본문에 넣을 내용" 5번 맺음말에 "문의 사항이 있으시면 회신 주십시오." 문장을 넣어. 도면에 대한 언급은 넣지 않는다는 기존 규칙은 그대로 둬. 고친 부분만 보여줘.
```

```
수정: 맺음말 "감사합니다." 앞에 "문의 사항이 있으시면 회신 주십시오." 문장을 넣어줘
```

클로드정밀(수정본), 구글레이저 메일 미리보기에 대한 응답:

```
발송
```

```
발송
```

기록과 커밋 프롬프트:

```
6-2 실행이 끝났어. prompt_log.md에 6-2 기록을 추가하고 커밋해줘.
- 프롬프트 요지, AI가 한 작업(명령 파일 2개, show_bom.py, 테스트 6개 추가, 맺음말 문구 반영), 변경된 파일
- 실행 결과: /check-bom 문제 없음, /request-quote로 메일 3통을 한 통씩 승인받아 발송, BOM 15품목 견적요청
- 실제 문제: 명령 실행 도중 request-quote.md에 맺음말 문구를 추가했지만, 이미 시작된 실행에는 반영되지 않았다 (명령 내용은 실행을 시작할 때 읽힘). 그래서 GPT MRO 메일은 문구 없이 발송됐고, 클로드정밀·구글레이저 메일은 승인 단계에서 "수정:"으로 문구를 넣은 뒤 발송했다. 같은 메일을 다시 보내지 않는 설계에 따라 GPT MRO 메일은 재발송하지 않았다.
- 사람이 확인한 것: Gmail 받은편지함에서 메일 3통의 도착과 제목 형식, 본문 내용을 확인함
- 메일 파일과 발송 기록은 work/에 있어 커밋되지 않는다. 기록에 실제 Gmail 주소를 적지 마.
- "@gmail.com" 점검 후 "feat: /check-bom, /request-quote 명령 (6-2)"로 커밋하고 push해.
```

### 6-3-1단계 프롬프트 원문 (2026-12-07)

```
6-3-1단계: 명령 파일 2개와 보조 스크립트를 만든다. CLAUDE.md, docs/DESIGN.md 7절, 기존 request-quote.md의 구조(한 건씩 미리보기 → 승인 → 처리, 실패 시 멈춤)를 따라. 해석 작업에서는 samples/answer_key, samples/scenario.json, docs/SAMPLE_SCENARIO.md를 절대 읽지 않는다는 CLAUDE.md 규칙을 명령 파일에 다시 분명히 적어.

1. scripts/dump_xlsx.py (읽기 전용): 엑셀 파일의 모든 시트, 값이 있는 셀을 "셀주소: 값" 형식으로, 병합 범위도 함께 출력. 해석은 하지 않는다. 테스트 추가.

2. scripts/evaluate.py에 --dir 옵션 추가 (기본 work/extracted). raw 폴더를 채점할 수 있게. 테스트 추가.

3. .claude/commands/read-quote.md (/read-quote [파일])
   - 대상: data/inbox/quotes/의 파일 중 work/extracted/<원본에서 확장자 뺀 이름>.json이 없는 것. 인자가 있으면 그 파일만.
   - 문서 한 건씩 처리한다.
     · 읽기: .txt는 직접, .pdf는 Read로 직접, .xlsx는 dump_xlsx.py 출력으로
     · 해석: CLAUDE.md의 JSON 형식과 해석 규칙, 품목 연결 규칙을 따른다. 문서종류(견적서/재견적서), 공급사(suppliers.csv 이름), 날짜(YYYY-MM-DD), 품목별 도면번호/형번은 data/BOM.xlsx 표기로 맞춘다. 문서에 없는 값은 null과 경고.
     · 저장: work/extracted/<이름>.json, 그리고 같은 내용을 work/extracted/raw/<이름>.json에 한 번만 저장 (raw는 이후 수정하지 않는다. 정확도 평가용 최초 해석)
     · 검증: update_bom.py apply-quote <json> --dry-run
     · 미리보기(답변에 직접): 문서 요약(공급사, 문서번호, 날짜), 품목 표(문서 표기 → BOM 표기, 수량, 단가, 납기), 공급가액·부가세·합계 검증 결과, 경고, 메모(예: 요청과 다른 조건으로 회신한 내용), BOM 변화 예정(단가 전→후, 상태), 마지막 줄 "반영 / 수정: (고칠 값) / 취소"
     · 반영 → apply-quote 실행 → 다음 문서 / 수정 → work/extracted/<이름>.json만 고치고(raw는 그대로) 다시 검증·미리보기 / 취소 → BOM 그대로, 다음 문서
   - 끝나면 문서별 결과 표와 show_bom.py 현황. evaluate.py는 실행하지 않는다 (채점은 사용자가 별도 창에서 한다).

4. .claude/commands/negotiate.md (/negotiate <공급사> <네고 기준>)
   - 대상 공급사의 품목이 모두 "견적수신"이어야 한다. 아니면 멈추고 보고.
   - 최신 견적 해석 결과(work/extracted/)에서 견적번호와 품목별 현재 단가를 읽고, 네고 기준(예: "단가 15% 인하 요청")에 따른 요청 단가를 python으로 계산(직접 계산 금지, 원 단위 반올림 규칙을 미리보기에 밝힘)
   - 네고 메일을 work/mail/<날짜시각>_negotiation_<공급사코드>.md에 초안으로 작성: 견적번호 인용, 품목별 현재 단가와 요청 단가(번호 목록), 재견적 회신 요청, 회신 기한(3영업일), "문의 사항이 있으시면 회신 주십시오.", 서명. 경쟁사 견적, 추가 발주 약속처럼 데이터에 없는 근거는 쓰지 않는다.
   - 승인·발송·실패 처리는 request-quote.md와 같다. 발송 성공 후 update_bom.py status --supplier <공급사> --to 네고중.

5. request-quote.md와 negotiate.md 공통 보완: 메일 작성일과 승인(발송) 날짜가 다르면 회신 기한을 다시 계산해 본문을 고치고 다시 미리보기로 확인받는다.

6. docs/prompt_6-2_impl.md의 내용을 prompt_log.md 부록의 6-2 원문 자리에 옮기고 파일을 삭제해 (부록에 "원문 없음"이라고 적은 부분을 대체).

7. 전체 테스트를 돌리고, DESIGN.md 1절 트리를 갱신하고, prompt_log.md에 6-3-1 기록(이 프롬프트 원문 포함)을 추가한 뒤 "@gmail.com" 점검 후 "feat: /read-quote, /negotiate 명령 (6-3-1)"로 커밋·push해. 그리고 만든 파일을 보고해. 명령은 실행하지 마.
```
