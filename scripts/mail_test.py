"""Gmail SMTP 발송 검증 스크립트 (3-1단계).

사용법:
    python scripts/mail_test.py --dry-run   # 발송하지 않고 내용만 확인
    python scripts/mail_test.py             # 실제 발송
"""

import argparse
import csv
import smtplib
import ssl
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = Path(__file__).resolve().parent.parent
ENV_PATH = ROOT / ".env"
PO_PATH = ROOT / "work" / "test" / "PO-TEST.xlsx"
LOG_PATH = ROOT / "work" / "mail" / "sent_log.csv"

SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 587

ORIGINAL_RECIPIENT = "sales@machining.example.com"
SUBJECT = "[구매자동화] 메일 발송 테스트"
BODY = """안녕하세요.

구매 업무 자동화 도구의 메일 발송 기능을 확인하기 위한 테스트 메일입니다.
첨부된 발주서(PO-TEST.xlsx)는 가상의 데이터로 만든 것이며 실제 발주가 아닙니다.

감사합니다.
"""


class ConfigError(Exception):
    """.env 설정 문제. 메시지에 설정값을 넣지 않는다."""


def load_env(path):
    if not path.exists():
        raise ConfigError(".env 파일이 없습니다. .env.example을 복사해 만들어 주세요.")
    try:
        # utf-8-sig: 메모장이 붙이는 BOM도 처리
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        raise ConfigError(".env 파일을 UTF-8 인코딩으로 저장해 주세요.") from None

    env = {}
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        env[key.strip()] = value
    return env


def load_config(path):
    env = load_env(path)
    # 오타나 누락으로 실제 거래처에 발송되지 않도록 "false"일 때만 해제
    test_mode = env.get("TEST_MODE", "").lower() != "false"

    required = ["GMAIL_ADDRESS", "GMAIL_APP_PASSWORD"]
    if test_mode:
        required.append("TEST_RECIPIENT")
    missing = [key for key in required if not env.get(key)]
    if missing:
        raise ConfigError(".env에 값이 없습니다: " + ", ".join(missing))

    return {
        "address": env["GMAIL_ADDRESS"],
        # 앱 비밀번호는 "abcd efgh ..."처럼 공백이 포함되어 표시됨
        "password": "".join(env["GMAIL_APP_PASSWORD"].split()),
        "test_mode": test_mode,
        "test_recipient": env.get("TEST_RECIPIENT", ""),
    }


def create_test_po(path):
    items = [
        ("BRK-001", "알루미늄 브래킷", "AL6061, 100x50x10", 10, 15000),
        ("SFT-002", "가공 샤프트", "S45C, D20x150", 5, 22000),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "발주서"
    ws.append(["발주서 (테스트)"])
    ws.append(["발주번호", "PO-TEST"])
    ws.append(["발주일", datetime.now().strftime("%Y-%m-%d")])
    ws.append([])
    ws.append(["품번", "품명", "규격", "수량", "단가", "금액"])
    for item in items:
        ws.append([*item, item[3] * item[4]])
    ws.append(["합계", None, None, None, None, sum(i[3] * i[4] for i in items)])

    ws["A1"].font = Font(bold=True, size=14)
    for cell in ws[5]:
        cell.font = Font(bold=True)
    for row in ws.iter_rows(min_row=6, min_col=5, max_col=6):
        for cell in row:
            cell.number_format = "#,##0"
    for column, width in zip("ABCDEF", (12, 20, 22, 8, 12, 12)):
        ws.column_dimensions[column].width = width

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def build_message(config, attachment):
    recipient, subject = ORIGINAL_RECIPIENT, SUBJECT
    if config["test_mode"]:
        recipient = config["test_recipient"]
        subject = f"[TEST → {ORIGINAL_RECIPIENT}] {SUBJECT}"

    msg = EmailMessage()
    msg["From"] = config["address"]
    msg["To"] = recipient
    msg["Subject"] = subject
    msg.set_content(BODY)
    msg.add_attachment(
        attachment.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=attachment.name,
    )
    return msg


def send(config, msg):
    # local_hostname 지정: PC 이름이 한글이면 EHLO 단계에서 인코딩 오류가 남
    with smtplib.SMTP(
        SMTP_HOST, SMTP_PORT, local_hostname="localhost", timeout=30
    ) as smtp:
        smtp.starttls(context=ssl.create_default_context())
        smtp.login(config["address"], config["password"])
        smtp.send_message(msg)


def describe_error(exc):
    """예외 원문에는 인증 정보가 섞일 수 있어 종류와 응답 코드만 사용한다."""
    if isinstance(exc, smtplib.SMTPAuthenticationError):
        return f"인증 실패 (코드 {exc.smtp_code}) - Gmail 주소와 앱 비밀번호 확인 필요"
    if isinstance(exc, smtplib.SMTPResponseException):
        return f"SMTP 오류 {type(exc).__name__} (코드 {exc.smtp_code})"
    return f"오류 {type(exc).__name__}"


def append_log(path, recipient, subject, result):
    path.parent.mkdir(parents=True, exist_ok=True)
    is_new = not path.exists()
    # 새 파일에만 BOM을 넣어 Excel에서 한글이 깨지지 않게 함
    with path.open("a", newline="", encoding="utf-8-sig" if is_new else "utf-8") as f:
        writer = csv.writer(f)
        if is_new:
            writer.writerow(["시각", "원래 수신처", "실제 수신처", "제목", "결과"])
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        writer.writerow([now, ORIGINAL_RECIPIENT, recipient, subject, result])


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="Gmail SMTP 발송 테스트")
    parser.add_argument(
        "--dry-run", action="store_true", help="발송하지 않고 메일 내용만 출력"
    )
    args = parser.parse_args(argv)

    try:
        config = load_config(ENV_PATH)
        create_test_po(PO_PATH)
        msg = build_message(config, PO_PATH)
    except ConfigError as exc:
        print(f"[설정 오류] {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[준비 실패] {describe_error(exc)}", file=sys.stderr)
        return 1

    recipient, subject = str(msg["To"]), str(msg["Subject"])

    if args.dry_run:
        print("[DRY-RUN] 발송하지 않습니다.")
        print(f"테스트 모드: {'켜짐' if config['test_mode'] else '꺼짐'}")
        print(f"수신자: {recipient}")
        print(f"제목: {subject}")
        print(f"첨부: {PO_PATH.name}")
        print(f"본문:\n{BODY}")
        return 0

    try:
        send(config, msg)
        result = "성공"
    except Exception as exc:
        result = f"실패: {describe_error(exc)}"

    print(f"발송 결과: {result}")
    print(f"수신자: {recipient}")

    try:
        append_log(LOG_PATH, recipient, subject, result)
    except OSError as exc:
        print(
            f"[주의] 발송 결과는 위와 같지만 로그를 기록하지 못했습니다 "
            f"({type(exc).__name__}). sent_log.csv가 열려 있는지 확인하세요.",
            file=sys.stderr,
        )
        return 1
    return 0 if result == "성공" else 1


if __name__ == "__main__":
    sys.exit(main())
