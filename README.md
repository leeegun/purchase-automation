# BOM 기반 구매 업무 자동화 도구

**BOM 한 파일을 대장으로 삼아 견적 요청 → 네고 → 발주 → 입고 기록까지 처리하는 도구.**
Claude Code가 문서를 읽고 메일을 쓰고, 스크립트가 계산하고 기록하며, 결정은 사람이 한다.

| 항목 | 내용 |
|---|---|
| 과목 | 인공지능특론 기말과제 |
| 소속 | 한양사이버대학교 대학원 기계IT융합공학과 |
| 학번 | 2025302112 |
| 이름 | 이창수 |

모든 회사·인물·형번·단가는 가상이다.

## 목차

1. [프로젝트 개요](#1-프로젝트-개요)
2. [주요 기능](#2-주요-기능)
3. [시스템 구조](#3-시스템-구조)
4. [실행 환경 설정](#4-실행-환경-설정)
5. [구동 방법](#5-구동-방법)
6. [Claude Code 없이 확인하기](#6-claude-code-없이-확인하기)
7. [실행 결과 요약](#7-실행-결과-요약)
8. [LLM 코딩 에이전트 활용 과정](#8-llm-코딩-에이전트-활용-과정)
9. [문제 해결 과정](#9-문제-해결-과정)
10. [한계와 개선점](#10-한계와-개선점)
11. [문서 목록](#11-문서-목록)

## 1. 프로젝트 개요

### 해결하려는 문제

- 소규모 장비 제조사에서는 시제품을 만들 때 **엔지니어가 구매 업무를 직접** 맡는 경우가 많다.
- 공급사마다 **양식이 다른 견적서와 거래명세표**를 사람이 읽고 옮겨 적는다.
- 그 과정에서 단가 오기, 품목 누락, 입고 수량 착오, 진행 상태 파악 지연이 생긴다.

### LLM이 필요한 이유

| 구분 | 작업 | LLM이 필요한 이유 |
|---|---|---|
| 읽기 | 견적서 해석 | 공급사마다 양식(PDF, 엑셀, 메일 본문)이 달라 규칙으로 처리할 수 없다 |
| 읽기 | 거래명세표 해석 | 형태와 항목 배치가 제각각이다 |
| 쓰기 | 견적 요청 메일 | 공급사별 품목과 요청 사항을 담은 업무 메일 |
| 쓰기 | 네고 메일 | 견적과 사람이 정한 네고 기준을 근거로 한 메일 |

발주 메일은 정해진 문구에 발주서를 첨부하므로 LLM이 필요 없다.

### 사람과 도구의 역할

| 주체 | 하는 일 |
|---|---|
| 사람 | 네고 기준 결정, 메일 발송 승인, 해석 결과 확인, 견적 확정, 입고 승인 |
| Claude Code | 문서 해석, 메일 작성, 스크립트 호출. **결정하지 않는다** |
| 스크립트 | 검산, 대조, 발주서 생성, BOM 기록, 메일 발송 |

- 메일은 미리보기를 본 사람이 `발송`을 입력해야 나간다.
- 해석 결과는 사람이 `반영`이나 `입고`를 입력해야 BOM에 기록한다.

## 2. 주요 기능

| 명령 | 입력 | 사람 승인 | 결과 | BOM 변화 |
|---|---|---|---|---|
| `/check-bom` | `data/BOM.xlsx` | 없음 | 누락·오류와 현황 보고 | 없음 |
| `/request-quote [공급사]` | 상태 "대기" 품목 | `발송` (공급사별 한 통씩) | 견적 요청 메일 | → 견적요청 |
| `/read-quote [파일]` | `data/inbox/quotes/`의 견적서·재견적서 | `반영` (문서 한 건씩) | 해석 결과 JSON | 단가 기록, → 견적수신 |
| `/negotiate <공급사> <네고 기준>` | "견적수신" 품목, 사람이 정한 기준 | `발송` | 네고 메일 | → 네고중 |
| `/place-order [공급사]` | 모든 품목이 "견적수신"인 공급사 | `확정`, `발송` | 발주서(xlsx), 발주 메일 | → 견적확정 → 발주, 발주일 기록 |
| `/receive [파일]` | `data/inbox/invoices/`의 거래명세표 | `입고` (문서 한 건씩) | 해석 결과, 대조 결과 | 일치한 품목만 입고일 기록, → 입고완료 |

승인 대신 `취소`를 입력할 수 있다. `수정: (고칠 내용)`도 쓸 수 있다 (발주 메일 발송은 `발송`/`취소`만).

### BOM 상태 흐름

```
대기 → 견적요청 → 견적수신 ⇄ 네고중 → 견적확정 → 발주 → 입고완료
```

수량이나 단가가 발주와 다른 품목은 "발주" 상태로 남는다. 부분입고는 범위에서 제외했다.

## 3. 시스템 구조

```
purchase-automation/
├─ CLAUDE.md            Claude Code 작업 지침 (승인 규칙, 해석 규칙)
├─ .claude/commands/    명령 6개
├─ scripts/             Claude 없이 실행되는 정형 처리 (Python)
├─ samples/             더미 BOM, 견적서·재견적서·거래명세표 7개, 정답표
├─ tests/               스크립트 테스트
├─ runs/                실제 실행 결과 사본
├─ docs/                정의, 계획, 설계, 프롬프트 기록
├─ data/                (Git 제외) 작업 중인 BOM, 공급사 목록, 받은 문서
└─ work/                (Git 제외) 해석 결과, 메일, 발주서
```

| 담당 | 일 |
|---|---|
| Claude Code | 해석과 작문 |
| `scripts/` | 계산과 기록. `BOM.xlsx`는 `update_bom.py`로만 바꾼다 |
| 사람 | 승인 |

```mermaid
flowchart TD
    A["① check_bom.py<br/>BOM 필수 값 확인"]:::script --> B["② Claude Code<br/>견적 요청 메일 작성"]:::llm
    B --> C{"사람: 발송"}:::human
    C --> D["send_mail.py, update_bom.py<br/>견적요청"]:::script
    D --> E[/"견적서 도착<br/>PDF, 엑셀, 메일 본문"/]:::doc
    E --> F["③ Claude Code<br/>견적서 해석 → JSON"]:::llm
    F --> G{"사람: 반영"}:::human
    G --> H["update_bom.py<br/>단가 기록, 견적수신"]:::script
    H --> I{"사람: 네고할지 결정"}:::human
    I -- "네고" --> J["④ Claude Code<br/>네고 메일 작성"]:::llm
    J --> K{"사람: 발송"}:::human
    K --> K2["send_mail.py, update_bom.py<br/>네고중"]:::script
    K2 -- "재견적서 도착" --> F
    I -- "확정" --> L["⑤ make_po.py<br/>발주서와 발주 메일"]:::script
    L --> M{"사람: 발송"}:::human
    M --> M2["send_mail.py, update_bom.py<br/>발주"]:::script
    M2 --> N[/"거래명세표 도착"/]:::doc
    N --> O["⑥ Claude Code<br/>거래명세표 해석 → JSON"]:::llm
    O --> P["reconcile.py<br/>발주 내역과 대조"]:::script
    P --> Q{"사람: 입고"}:::human
    Q --> R["update_bom.py<br/>일치 품목만 입고완료"]:::script

    classDef llm fill:#e8f0fe,stroke:#1a73e8,color:#000
    classDef script fill:#e6f4ea,stroke:#188038,color:#000
    classDef human fill:#fef7e0,stroke:#f9ab00,color:#000
    classDef doc fill:#f1f3f4,stroke:#5f6368,color:#000
```

파랑은 Claude Code, 초록은 스크립트, 노랑은 사람, 회색은 받은 문서다.

## 4. 실행 환경 설정

Windows 기준이다. Python 3.14(개발 3.14.2)와 Git이 필요하다. 샘플 PDF를 만드는 데는 Windows 기본 글꼴인 맑은 고딕을 쓴다.

테스트한 환경: Windows / Python 3.14.2 (openpyxl 3.1.5, reportlab 5.1.3)에서 개발·실행했고, 검토 중 Linux / Python 3.10.12 (openpyxl 3.1.5, reportlab 5.1.0)에서 새로 clone해 테스트 통과와 저장된 결과 채점 100%를 확인했다.

### 4.1 저장소와 가상환경

```powershell
git clone https://github.com/leeegun/purchase-automation
cd purchase-automation
py -3.14 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

`py`가 없으면 `python -m venv .venv`를 쓴다. 이후 명령은 모두 저장소 폴더에서 실행한다.

여기까지만 하면 [6절](#6-claude-code-없이-확인하기)을 확인할 수 있다. 아래 4.2, 4.3은 명령을 직접 실행할 때 필요하다.

### 4.2 메일 설정 (`.env`)

```powershell
Copy-Item .env.example .env
notepad .env
```

| 키 | 값 |
|---|---|
| `GMAIL_ADDRESS` | 보내는 Gmail 주소 |
| `GMAIL_APP_PASSWORD` | Gmail 앱 비밀번호 16자리 (로그인 비밀번호가 아니다) |
| `TEST_MODE` | `true` 유지 권장. 정확히 `false`라고 적은 경우에만 해제된다 |
| `TEST_RECIPIENT` | 메일을 실제로 받을 주소 (본인 주소) |

- 앱 비밀번호는 Google 계정에서 **2단계 인증**을 켠 뒤 발급한다.
- `TEST_MODE=true`면 모든 메일이 `TEST_RECIPIENT`로 가고, 제목 앞에 `[TEST → 원래 수신 주소]`가 붙는다.

> **주의:** 비밀번호를 채팅(Claude Code 포함)이나 코드에 쓰지 않는다. `.env`에만 적는다. `.env`는 Git에서 제외되어 있다.

### 4.3 Claude Code

[공식 설치 안내](https://code.claude.com/docs/en/setup)를 따른다. Windows PowerShell 네이티브 설치 명령은 아래와 같다.

```powershell
irm https://claude.ai/install.ps1 | iex
```

- 이 명령은 받은 내용을 그대로 실행한다. **주소는 직접 입력하지 말고 복사해 붙여넣는다.**
- 새 터미널에서 `claude --version`을 확인한다. 명령을 못 찾으면 `%USERPROFILE%\.local\bin`을 사용자 PATH에 추가한다.
- 저장소 폴더에서 `claude`를 실행하고 브라우저에서 로그인한다. 이 프로젝트는 Pro 구독을 썼고 API 키는 필요 없다.

## 5. 구동 방법

공급사 회신은 실제로 오지 않는다. `simulate_reply.py`가 샘플 문서를 `data/inbox/`에 넣어 "도착"을 흉내 낸다.

> `reset.py`는 `work/`와 `data/inbox/`를 지운다. 이전 실행 결과와 발송 기록이 필요하면 먼저 복사해 둔다.

| 순서 | 어디서 | 입력 | 사람의 응답 |
|---:|---|---|---|
| 1 | PowerShell | `.venv\Scripts\python.exe scripts\reset.py` | |
| 2 | Claude Code | `/check-bom` | |
| 3 | Claude Code | `/request-quote` | `발송` 3번 |
| 4 | PowerShell | `.venv\Scripts\python.exe scripts\simulate_reply.py quotes` | |
| 5 | Claude Code | `/clear` 후 `/read-quote` | `반영` 3번 |
| 6 | Claude Code | `/negotiate 클로드정밀 단가 15% 인하 요청` | `발송` |
| 7 | PowerShell | `.venv\Scripts\python.exe scripts\simulate_reply.py requote` | |
| 8 | Claude Code | `/read-quote` | `반영` |
| 9 | Claude Code | `/place-order` | 공급사마다 `확정`, `발송` |
| 10 | PowerShell | `.venv\Scripts\python.exe scripts\simulate_reply.py invoices` | |
| 11 | Claude Code | `/clear` 후 `/receive` | `입고` 3번 |
| 12 | **별도 PowerShell 창** | `.venv\Scripts\python.exe scripts\evaluate.py --dir work\extracted\raw` | |

- 채점은 정답표를 읽으므로 Claude Code가 아닌 별도 창에서 한다.
- `BOM.xlsx`가 Excel에서 열려 있으면 저장할 수 없다. 닫고 다시 실행한다.
- 거래명세표 날짜는 2026-12-16 ~ 12-22로 고정되어 있다. 그 뒤에 실행하면 `/receive`에서 "입고일이 발주일보다 빠름" 경고가 나온다. 경고일 뿐 입고를 막지 않는다.
- 해석 결과와 메일 문구는 실행할 때마다 다를 수 있다.

## 6. Claude Code 없이 확인하기

4.1까지 하면 된다. `.env`도 필요 없다.

| 확인 | 명령 | 기대 결과 |
|---|---|---|
| 스크립트 테스트 | `.venv\Scripts\python.exe -m unittest discover tests` | `Ran 61 tests`, `OK` (실제 메일은 보내지 않는다) |
| 저장된 실행 결과 채점 | `.venv\Scripts\python.exe scripts\evaluate.py --dir runs\2026-12-08\extracted\raw` | 175항목 중 175 정답 (100.0%) |
| 최종 BOM 보기 | `.venv\Scripts\python.exe scripts\show_bom.py --bom runs\2026-12-08\BOM_final.xlsx` | 14품목 입고완료, 1품목 발주 |

채점은 저장해 둔 해석 결과를 정답표와 다시 비교하는 것이다. LLM 해석을 다시 실행하지는 않는다.

## 7. 실행 결과 요약

2026-12-06 ~ 12-08에 샘플 시나리오를 처음부터 끝까지 실행했다. 자세한 내용과 파일은 [`runs/2026-12-08/`](runs/2026-12-08/README.md)에 있다.

- BOM 15품목 중 **14품목 입고완료**.
- **1품목 보류:** 구글레이저 센서 브라켓. 발주 단가 18,000원, 거래명세표 단가 19,500원. 처리 방법은 정하지 않았다.
- 메일 7통 (견적 요청 3, 네고 1, 발주 3)을 테스트 모드로 발송했다.
- 네고: 클로드정밀에 15% 인하를 요청했고 10% 조정 회신을 반영했다.

| 공급가액 (원, 부가세 별도) | 발주서 | 거래명세표 |
|---|---:|---:|
| GPT MRO | 445,000 | 445,000 |
| 클로드정밀 | 440,100 | 440,100 |
| 구글레이저 | 234,000 | 237,000 |
| **합계** | **1,119,100** | **1,122,100** |

### 해석 정확도

**최초 해석 기준 문서 7건 175항목 100%.** 사람의 수정 없이 얻은 결과다.

| 문서 | 해석 모델 (커밋 기록 기준 추정) |
|---|---|
| 견적서·재견적서 4건 | Claude Opus 5.5 |
| 거래명세표 3건 | Claude Sonnet 5.5 |

- **샘플 7건에 대한 결과다.** 다른 양식에서도 같다는 뜻은 아니다.
- 두 모델의 결과를 합한 값이므로 한 모델의 성능으로 볼 수 없다.
- 품명과 메모는 채점하지 않는다.

## 8. LLM 코딩 에이전트 활용 과정

### 단계별 진행

| 단계 | 내용 | 결과물 |
|---|---|---|
| 1 정의 | 문제, 기능 F1~F8, 성공 기준 | `docs/PROJECT_DEFINITION.md` |
| 2 계획 | 우선순위, 일정, 위험 | `docs/PROJECT_PLAN.md` |
| 3 설계 | BOM 양식, 메일 발송 검증(3-1), 명령 구성 | `docs/DESIGN.md`, `scripts/mail_test.py` |
| 4 환경 | 저장소 초기화, 개인정보 점검 | `.gitignore` |
| 5 샘플 | 더미 문서 7개와 정답표 생성, 사람이 직접 검토 | `samples/` |
| 6-1 구현 | 정형 스크립트와 작업 지침 | `scripts/`, `CLAUDE.md` |
| 6-2 구현·실행 | `/check-bom`, `/request-quote` | 견적 요청 메일 |
| 6-3 구현·실행 | `/read-quote`, `/negotiate` | 해석 결과, 네고 메일 |
| 6-4 구현·실행 | `/place-order` | 발주서, 발주 메일 |
| 6-5 구현·실행 | `/receive` | 대조 결과, 입고 기록 |
| 7 실행 기록 | 결과 저장 | `runs/` |

### 핵심 프롬프트 발췌

전체 원문은 [`docs/prompt_log.md` 부록](docs/prompt_log.md#부록-프롬프트-원문)에 있다.

**① 3-1 메일 발송 검증: 안전 규칙부터 정함**

```
· TEST_MODE=true면 실제 수신자를 TEST_RECIPIENT로 바꾸고 제목 앞에 "[TEST → 원래 수신 주소]"를 붙임
· 비밀번호는 어떤 경우에도 화면, 로그, 오류 메시지에 출력하지 않음
3. 여기까지 끝나면 멈추고, 내가 .env를 직접 만들도록 안내해. 비밀번호를 채팅으로 묻지 말고, 너도 .env 파일을 열어보지 마.
4. 내가 ".env 작성 완료"라고 하면 먼저 --dry-run으로 실행해 결과를 보여줘. 내가 "발송"이라고 승인하면 그때 실제로 발송해.
```

**② 6-1 기반 구축: 공통 규칙을 작업 지침으로 고정**

```
- DESIGN.md 7.1절 공통 규칙 전부: 결정은 사람이 함 / 승인 없이 발송 금지 / BOM.xlsx 직접 편집 금지, 기록은 scripts로만 / 문서에 없는 값은 추측하지 말고 빈 값과 경고 / .env 열지 않음, TEST_MODE 변경 금지 / prompt_log 형식
```

**③ `/read-quote`: 정답 차단과 최초 해석 보존**

```
해석 작업에서는 samples/answer_key, samples/scenario.json, docs/SAMPLE_SCENARIO.md를 절대 읽지 않는다는 CLAUDE.md 규칙을 명령 파일에 다시 분명히 적어.
· 저장: work/extracted/<이름>.json, 그리고 같은 내용을 work/extracted/raw/<이름>.json에 한 번만 저장 (raw는 이후 수정하지 않는다. 정확도 평가용 최초 해석)
```

**④ `/negotiate`: 데이터에 없는 근거 금지**

```
경쟁사 견적, 추가 발주 약속처럼 데이터에 없는 근거는 쓰지 않는다.
```

**⑤ `/receive`: BOM은 연결에만 사용**

프롬프트에서는 "품목은 품목 연결 규칙으로 BOM 표기에 맞춤, 단가·금액은 문서에 적힌 그대로"라고 지시했다. 에이전트는 BOM의 발주 단가에 해석이 끌릴 위험을 짚고, [명령 파일](.claude/commands/receive.md)에 아래 규칙을 넣었다.

```
**BOM은 품목 연결에만 쓴다.** BOM에는 발주한 수량과 단가가 이미 있지만, 그 값으로 명세표 값을 채우거나 고치지 않는다.
```

## 9. 문제 해결 과정

**실제**는 겪은 문제, **예방**은 일어나기 전에 막은 것이다. 단계별 전체 기록은 [`docs/prompt_log.md`](docs/prompt_log.md)에 있다.

### 환경과 실행

| 구분 | 문제 | 해결 |
|---|---|---|
| 실제 | 설치 주소 오타(`cluade.ai`). 오타 도메인이 돌려준 "OK"를 PowerShell이 명령으로 실행함 | 올바른 주소로 재설치. `irm … \| iex`는 받은 내용을 그대로 실행하므로 주소는 복사해 입력 |
| 실제 | 설치 후 `claude`를 찾지 못함: 설치 폴더가 PATH에 없음 | 사용자 PATH에 추가하고 새 터미널에서 확인 |
| 실제 | 실행 도중 명령 파일을 고쳐도 **진행 중인 실행에는 반영되지 않음**. 첫 메일은 문구 없이 발송됨 | 두 번째는 `수정:`으로, 세 번째는 처음부터 넣음. 같은 메일은 재발송하지 않음 |
| 실제 | 12/6에 작성한 메일을 12/7에 보내 회신 기한이 2영업일로 줄어듦 | 발송 직전에 날짜를 확인해 다르면 기한을 다시 계산하고 다시 승인받게 함 |
| 실제 | `/clear`로 6-2 구현 프롬프트 원문이 세션에서 사라져 기록에 옮기지 못함 | 다음 단계에서 `docs/prompt_6-2_impl.md`의 원문을 부록에 채움. `/clear` 전에 기록하는 순서로 바꿈 |
| 실제 | 셸을 거친 편집에서 `\n`이 실제 줄바꿈으로 바뀌어 문법 오류. 이때 나온 "바이트 동일"은 생성이 실패해서 나온 값이었음 | 파일 편집 도구로 고친 뒤 다시 생성하고 다시 비교 |

### 정답 오염 방지

해석할 때 정답을 보면 정확도 평가가 의미를 잃는다.

| 구분 | 문제 | 해결 |
|---|---|---|
| 실제 | 구현 중에 테스트 파일을 읽어 정답 수치가 대화에 들어옴 (6-3-1, 6-4) | 해석은 새 대화에서 실행 |
| 실제 | 두 번째 `/read-quote`는 `/negotiate`와 같은 세션이었음. `/negotiate`가 서명용으로 정답 파일(`scenario.json`)의 프로젝트명·발주처를 읽음 | 읽은 항목에 단가나 정답이 없음을 알리고 진행. 이후 발주처 정보를 `project.json`으로 분리 |

| 장치 (예방) | 내용 |
|---|---|
| 새 세션 | `/clear` 후 해석 |
| 정답 파일 차단 | 명령에서 `samples/`, `tests/`, `docs/SAMPLE_SCENARIO.md`, `docs/prompt_log.md`, `make_samples.py`를 읽지 않게 함 |
| 최초 해석 보존 | `work/extracted/raw/`에 생성 전용 모드로 한 번만 저장 |
| 채점 분리 | `evaluate.py`는 Claude Code 밖에서 실행 |
| 정보 분리 | 발주처 정보를 정답 파일에서 `project.json`으로 분리 |

### 미리 막은 것

| 구분 | 예상한 문제 | 대응 |
|---|---|---|
| 예방 | 메모장이 `.env`에 붙이는 BOM 때문에 첫 키를 못 읽음 | `utf-8-sig`로 읽기 |
| 예방 | PC 이름이 한글이면 SMTP 접속 중 인코딩 오류 | `local_hostname="localhost"` 지정 |
| 예방 | `TEST_MODE` 오타나 누락으로 실제 거래처에 발송 | 정확히 `false`일 때만 테스트 모드 해제 |
| 예방 | `.env` 같은 파일이 메일에 첨부됨 | `work/` 안의 파일만 첨부 허용 |
| 예방 | 같은 메일을 두 번 발송 | 발송 직후 status를 "발송"으로 바꾸고 "승인"이 아니면 거부 |

### 사람의 지시도 사실과 대조

기록을 맡길 때 준 설명이 파일과 다르면, 에이전트는 파일에 맞춰 적었다.

| 단계 | 지시한 내용 | 확인된 사실 |
|---|---|---|
| 6-2 | 두 통 모두 `수정:`으로 문구를 넣어 발송 | `수정:`은 한 통뿐이고, 다른 한 통은 처음 작성 때 넣음 |
| 6-5 | 6-5 구현 커밋의 모델이 다른 단계와 다름 | 6-4 실행 결과 커밋도 같은 모델 |
| 7 | 발송한 메일 9개 | 메일 파일과 발송 기록 모두 7건 |

### 모델 변경

개발 중에 모델이 바뀌었다. 커밋 기록(`Co-Authored-By`) 기준으로 6-4 구현까지는 Claude Opus 5.5, 6-4 실행 결과 기록부터는 Claude Sonnet 5.5다.

## 10. 한계와 개선점

| 한계 | 개선 방향 |
|---|---|
| 구글레이저의 "운반비 별도" 조건이 **금액 없이 입고까지 진행됨** | 해결되지 않은 견적 조건을 추적하는 기능 |
| 대조는 품목의 수량과 단가만 본다. 운송비처럼 품목이 아닌 금액이 합계에 든 명세표는 검산에 실패해 대조할 수 없다 | 부대 비용 항목 지원 |
| 승인 확인이 명령의 규칙에 의존한다. 스크립트는 메일의 status만 확인하고, 사람의 입력을 직접 확인하지 않는다 | 승인 입력을 스크립트가 직접 받기 |
| `수정:`으로 원본 문서와 다른 값을 넣으면 일치로 처리될 수 있다 (미리보기와 메모에는 남는다) | 원본과 다른 값의 입고 차단 |
| 발주서의 납기 열 머리글에 단위가 없다 | `납기(일)`로 표기 |
| 부분입고 미지원 (범위에서 제외) | 품목별 입고 수량 관리 |
| 메일 수신 자동화가 없다 (`simulate_reply.py`로 대신) | 받은편지함에서 문서 가져오기 |
| 정확도는 샘플 7건의 결과다. 샘플 문서도 이 프로젝트에서 Claude Code가 만든 스크립트로 생성했다 | 실제 거래처 양식으로 평가 |

## 11. 문서 목록

| 문서 | 설명 |
|---|---|
| [`docs/PROJECT_DEFINITION.md`](docs/PROJECT_DEFINITION.md) | 목적, 기능 F1~F8, 범위, 성공 기준 |
| [`docs/PROJECT_PLAN.md`](docs/PROJECT_PLAN.md) | 우선순위, 일정, 위험 요소 |
| [`docs/DESIGN.md`](docs/DESIGN.md) | 저장소 구조, BOM 양식, 데이터 형식, 명령, 승인 지점 |
| [`docs/SAMPLE_SCENARIO.md`](docs/SAMPLE_SCENARIO.md) | 샘플 데이터 시나리오 (**정답 포함**) |
| [`docs/prompt_log.md`](docs/prompt_log.md) | 단계별 프롬프트와 문제 해결 기록, 프롬프트 원문 |
| [`runs/2026-12-08/README.md`](runs/2026-12-08/README.md) | 실제 실행 결과 설명 |
| [`docs/presentation.pdf`](docs/presentation.pdf), [`docs/presentation.pptx`](docs/presentation.pptx) | 발표자료 11장 (기획 의도, 시스템 구조, LLM 활용·디버깅, 실행 결과, 향후 확장 계획) |
