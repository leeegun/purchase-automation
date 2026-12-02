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
