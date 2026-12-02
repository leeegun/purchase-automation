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
